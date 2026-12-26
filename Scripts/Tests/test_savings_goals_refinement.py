"""Focused hand-calculated regression tests for Feature 10 (Savings Goals & Approved Allocations).

Covers:
1. Competing goals shared-pool priority allocation, cent-exact largest-remainder reconciliation,
   unplanned surplus sharing (no double allocation), and partial final contribution.
2. Verified spendable cash (excluding held funds & uncertain reimbursements), unknown/unverified
   balances, spending-since-allocation underfunding gap review (preserving approved amounts),
   and deadlock-free reduction/release when underfunded.
3. Deadlines (expired, before next contribution opportunity, within horizon, beyond horizon),
   explicit forecast horizon limits, and fully funded legacy goals distinguishing current funding
   status from unverified completion dates.
4. Owner-approved update semantics (rename, deadline, target, quote, editing a funded goal)
   preserving stable goal_id, original_target_amount, and unrelated fields; lifecycle transitions,
   explicit release, and atomic same-currency reallocation.
5. Feature 4 quote validation (requiring verified date on save, preserving quote_date & history,
   excluding future & undated quotes on historical cutoffs), historical as_of_date isolation,
   and legacy uncertainty disclosure without fabricating dates or allocations.
6. Config write-path reliability: stale config SHA-256, stale canonical workbook snapshot,
   concurrent ExecutionLock serialization, duplicate/replayed writes & idempotency keys,
   interrupted atomic writes, unresolved-recovery blocking, and malformed/symlink guards.
7. Standalone CLI vs full-report parity for identical cutoff/currency/scope, compatible vs
   incompatible Feature 4/5/8 report reuse, JSON/offline HTML/derived Excel parity (zeros,
   unknowns, completed goals, shortfalls, horizon limits), read-only canonical workbook
   preservation, and static AST zero-float verification.
"""

from __future__ import annotations

import ast
import copy
import json
import os
import sys
import threading
from datetime import date, time
from decimal import Decimal
from pathlib import Path
from typing import Any, Dict, List, Optional

import openpyxl
import pytest

TESTS_DIR = Path(__file__).resolve().parent
SCRIPTS_DIR = TESTS_DIR.parent
if str(SCRIPTS_DIR) not in sys.path:
    sys.path.insert(0, str(SCRIPTS_DIR))

import Transaction as tx_module  # noqa: E402
from accounting_core.categories import CategoryCatalog  # noqa: E402
from accounting_core.html_proof import sha256_file  # noqa: E402
from accounting_core.intelligence import (  # noqa: E402
    TxEntry,
    analyze_personal_inflation,
    analyze_savings_goals,
    build_dataset_from_records,
    export_full_report_bundle,
    forecast_financial_position,
    generate_full_intelligence_report,
    load_intelligence_dataset,
    recommend_budgets,
    save_intelligence_config,
    upsert_savings_goal,
    validate_goal_allocations,
)
from accounting_core.intelligence.dataset import intelligence_config_path  # noqa: E402
from accounting_core.models import (  # noqa: E402
    AccountRecord,
    ObligationRecord,
    TransactionItem,
    TransactionRecord,
)
from accounting_core.paths import ProjectPaths  # noqa: E402
from accounting_core.registry import AccountRegistry  # noqa: E402


def _acc(
    aid: str,
    name: str,
    ccy: str,
    *,
    account_type: str = "Bank",
    opening_date: str = "2026-12-21",
    status: str = "Active",
) -> AccountRecord:
    return AccountRecord(
        account_id=aid,
        institution=name,
        account_name="Main",
        display_name=name,
        currency=ccy,
        account_type=account_type,
        status=status,
        date_added=opening_date,
        actual_opening_date=opening_date,
        relative_folder=f"Accounts/{name}",
    )


def _tx(
    tid: str,
    acc: AccountRecord,
    tx_type: str,
    d: date,
    cycle: str,
    amt: str,
    *,
    flow: str = "outgoing",
    cat: str = "Basic Needs",
    sub: str = "Groceries",
    bal_before: str = "0.00",
    bal_after: str = "0.00",
    obligations: Optional[List[ObligationRecord]] = None,
    country: str = "Malaysia",
) -> TxEntry:
    val = Decimal(amt)
    rec = TransactionRecord(
        transaction_id=tid,
        account_id=acc.account_id,
        account_display_name=acc.display_name,
        currency=acc.currency,
        transaction_type=tx_type,
        flow_direction=flow,
        title=f"{sub} {tid}",
        summary_description=f"{sub} {tid}",
        primary_category=cat,
        primary_subcategory=sub,
        merchant=sub,
        local_date=d,
        local_time=time(10, 0),
        country=country,
        income_cycle=cycle,
        items=[TransactionItem(sub, cat, sub, val, Decimal("0.00"), val, tax_mode="exempt")],
        verified_total=val,
        balance_before=Decimal(bal_before),
        balance_after=Decimal(bal_after),
        obligations=list(obligations or []),
    )
    return TxEntry(rec, acc, d.year, f"Accounts/{acc.display_name}/{d.year}/{d.year}.xlsx")


def _two_cycle_surplus_entries(
    acc: AccountRecord,
    *,
    allowance: str = "1000.00",
    spend: str = "900.00",
    starting_cash: str = "0.00",
) -> tuple[List[TxEntry], Decimal]:
    """Build two completed 30-day cycles + active cycle with exact per-cycle surplus = allowance - spend.

    Cycle 1: 2027-01-01..2027-01-30 (30d), Cycle 2: 2027-01-31..2027-03-01 (30d),
    Cycle 3 (active, as_of=2027-03-02): starts 2027-03-02, ends 2027-03-31 (30d).
    Wait: setting spending to match `spend` per cycle gives daily_var = spend / 30 -> exactly `spend`
    over a 30-day cycle and surplus = `allowance - spend` per full future cycle!
    """
    al = Decimal(allowance)
    sp = Decimal(spend)
    bal = Decimal(starting_cash)
    entries: List[TxEntry] = []
    specs = [
        ("01", date(2027, 1, 1), "income_regular_allowance", "incoming", "Income", "Regular Allowance", al, "Cycle 1"),
        ("02", date(2027, 1, 15), "purchase", "outgoing", "Basic Needs", "Groceries", sp, "Cycle 1"),
        ("03", date(2027, 1, 31), "income_regular_allowance", "incoming", "Income", "Regular Allowance", al, "Cycle 2"),
        ("04", date(2027, 2, 14), "purchase", "outgoing", "Basic Needs", "Groceries", sp, "Cycle 2"),
        ("05", date(2027, 3, 2), "income_regular_allowance", "incoming", "Income", "Regular Allowance", al, "Cycle 3"),
        ("06", date(2027, 3, 2), "purchase", "outgoing", "Basic Needs", "Groceries", sp, "Cycle 3"),
    ]
    for tid, d, tt, fd, cat, sub, amt, cyc in specs:
        bb = bal
        bal = bal + amt if fd == "incoming" else bal - amt
        entries.append(_tx(tid, acc, tt, d, cyc, str(amt), flow=fd, cat=cat, sub=sub, bal_before=str(bb), bal_after=str(bal)))
    return entries, bal


def _init_workspace(tmp_path: Path) -> tuple[ProjectPaths, AccountRegistry, CategoryCatalog]:
    from test_financial_intelligence import _init_isolated_workspace

    return _init_isolated_workspace(tmp_path)


def _commit_tx(paths: ProjectPaths, reg: AccountRegistry, cat: CategoryCatalog, payload: Dict[str, Any]) -> Dict[str, Any]:
    from test_financial_intelligence import _commit_payload

    return _commit_payload(paths, reg, cat, payload)


# ---------------------------------------------------------------------------
# 1. Competing goals, shared capacity pool, priority & partial final contribution
# ---------------------------------------------------------------------------


def test_f10_01_competing_goals_shared_pool_priority_and_partial_final_contribution(tmp_path: Path) -> None:
    acc = _acc("A006", "Maybank", "MYR")
    # Cycle 1 (2027-01-01..2027-01-30): +1000 - 900 = +100; Cycle 2 (2027-01-31..2027-03-01): +1000 - 900 = +100
    # Daily variable spend = 900 / 30 = 30.00/day.
    # Starting cash = 200.00, base_hold = 170.00 -> starting unallocated = 30.00 (1-day morning buffer).
    # Cycle 3 end (2027-03-31): EOD = 130.00; Cycle 4 day 1 (2027-04-01) conservative intraday low = 130 - 30 = 100.00!
    # Therefore safe capacity at Opp 1 (2027-03-31) is EXACTLY MYR 100.00, and at Opp 2 (2027-04-30) is MYR 230.00!
    entries = [
        _tx("01", acc, "income_regular_allowance", date(2027, 1, 1), "C1", "1000.00", flow="incoming", cat="Income", sub="Regular Allowance", bal_before="0.00", bal_after="1000.00"),
        _tx("02", acc, "purchase", date(2027, 1, 10), "C1", "900.00", bal_before="1000.00", bal_after="100.00"),
        _tx("03", acc, "income_regular_allowance", date(2027, 1, 31), "C2", "1000.00", flow="incoming", cat="Income", sub="Regular Allowance", bal_before="100.00", bal_after="1100.00"),
        _tx("04", acc, "purchase", date(2027, 2, 10), "C2", "900.00", bal_before="1100.00", bal_after="200.00"),
    ]
    base_cycles_cfg = [
        {"income_cycle": "C1", "start_date": "2027-01-01", "end_date": "2027-01-30", "is_complete": True},
        {"income_cycle": "C2", "start_date": "2027-01-31", "end_date": "2027-03-01", "is_complete": True},
    ]

    # Case A (Prompt exact example): Safe capacity at Opp 1 = RM 100.00; 2 equal-priority goals each request RM 80 -> RM 50 + RM 50 <= RM 100
    ds_a = build_dataset_from_records(
        project_root=tmp_path,
        accounts=[acc],
        entries=entries,
        account_balances={"A006": Decimal("200.00")},
        config={
            "income_cycles": base_cycles_cfg,
            "savings_goals": [
                {"goal_id": "base_hold", "name": "Base Reserve", "currency": "MYR", "target_amount": "170.00", "allocated_amount": "170.00", "allocated_on": "2027-02-20", "priority": 0},
                {"goal_id": "g_a", "name": "Goal A", "currency": "MYR", "target_amount": "400.00", "allocated_amount": "0.00", "planned_cycle_contribution": "80.00", "priority": 1},
                {"goal_id": "g_b", "name": "Goal B", "currency": "MYR", "target_amount": "400.00", "allocated_amount": "0.00", "planned_cycle_contribution": "80.00", "priority": 1},
            ],
        },
        as_of_date=date(2027, 3, 1),
    )
    rep_a = analyze_savings_goals(ds_a, horizon_cycles=2)
    myr_a = rep_a["currencies"]["MYR"]
    assert myr_a["reconciliation"]["all_invariants_reconciled"] is True
    assert myr_a["contribution_capacity"]["safe_horizon_capacity_confirmed"] == "230.00"
    assert myr_a["contribution_capacity"]["total_feasible_next_opportunity"] == "100.00"
    by_id_a = {g["goal_id"]: g for g in myr_a["goals"]}
    assert by_id_a["g_a"]["feasible_next_contribution"] == "50.00"
    assert by_id_a["g_b"]["feasible_next_contribution"] == "50.00"
    assert Decimal(by_id_a["g_a"]["feasible_next_contribution"]) + Decimal(by_id_a["g_b"]["feasible_next_contribution"]) == Decimal("100.00")
    # Opp 1: each gets 50 (unfunded 30); Opp 2 pool = 230 - 100 = 130 -> each gets 65 (unfunded 15); total unfunded = 45.00 each!
    assert by_id_a["g_a"]["unfunded_planned_in_horizon"] == "45.00"
    assert by_id_a["g_b"]["unfunded_planned_in_horizon"] == "45.00"

    # Case B: Priority order + partial final contribution (G1 needs only 30.00 of planned 80.00 -> G1 gets 30.00, G2 gets 70.00; sum = 100.00)
    ds_b = build_dataset_from_records(
        project_root=tmp_path,
        accounts=[acc],
        entries=entries,
        account_balances={"A006": Decimal("200.00")},
        config={
            "income_cycles": base_cycles_cfg,
            "savings_goals": [
                {"goal_id": "base_hold", "name": "Base Reserve", "currency": "MYR", "target_amount": "170.00", "allocated_amount": "170.00", "allocated_on": "2027-02-20", "priority": 0},
                {"goal_id": "g_p1", "name": "Near Done P1", "currency": "MYR", "target_amount": "30.00", "allocated_amount": "0.00", "planned_cycle_contribution": "80.00", "priority": 1},
                {"goal_id": "g_p2", "name": "Second P2", "currency": "MYR", "target_amount": "150.00", "allocated_amount": "0.00", "planned_cycle_contribution": "80.00", "priority": 2},
            ],
        },
        as_of_date=date(2027, 3, 1),
    )
    rep_b = analyze_savings_goals(ds_b, horizon_cycles=2)
    by_id_b = {g["goal_id"]: g for g in rep_b["currencies"]["MYR"]["goals"]}
    assert by_id_b["g_p1"]["feasible_next_contribution"] == "30.00"
    assert by_id_b["g_p1"]["partial_final_contribution"] is True
    assert by_id_b["g_p1"]["estimated_cycles_remaining"] == 1
    assert by_id_b["g_p1"]["estimated_completion_date"] == "2027-03-31"
    # Cycle 1: G2 gets 70.00 (remaining 80.00); Cycle 2: G2 gets 80.00 -> completes on 2027-04-30!
    assert by_id_b["g_p2"]["feasible_next_contribution"] == "70.00"
    assert by_id_b["g_p2"]["feasible_contribution_in_horizon"] == "150.00"
    assert by_id_b["g_p2"]["estimated_cycles_remaining"] == 2
    assert by_id_b["g_p2"]["estimated_completion_date"] == "2027-04-30"
    assert rep_b["currencies"]["MYR"]["reconciliation"]["all_invariants_reconciled"] is True

    # Case C: Unplanned goals share surplus (3 equal-priority unplanned goals sharing RM 100 -> 33.34 + 33.33 + 33.33 == 100.00, NEVER 100 each!)
    # With horizon_cycles=1 and base_hold=200 -> Opp 1 (only cycle) has EOD = 100.00 -> exact RM 100.00 pool!
    ds_c = build_dataset_from_records(
        project_root=tmp_path,
        accounts=[acc],
        entries=entries,
        account_balances={"A006": Decimal("200.00")},
        config={
            "income_cycles": base_cycles_cfg,
            "savings_goals": [
                {"goal_id": "base_hold", "name": "Base Reserve", "currency": "MYR", "target_amount": "200.00", "allocated_amount": "200.00", "allocated_on": "2027-02-20", "priority": 0},
                {"goal_id": "u1", "name": "Unplanned 1", "currency": "MYR", "target_amount": "200.00", "allocated_amount": "0.00", "priority": 1},
                {"goal_id": "u2", "name": "Unplanned 2", "currency": "MYR", "target_amount": "200.00", "allocated_amount": "0.00", "priority": 1},
                {"goal_id": "u3", "name": "Unplanned 3", "currency": "MYR", "target_amount": "200.00", "allocated_amount": "0.00", "priority": 1},
            ],
        },
        as_of_date=date(2027, 3, 1),
    )
    rep_c = analyze_savings_goals(ds_c, horizon_cycles=1)
    by_id_c = {g["goal_id"]: g for g in rep_c["currencies"]["MYR"]["goals"]}
    shares = [Decimal(by_id_c[k]["feasible_next_contribution"]) for k in ("u1", "u2", "u3")]
    assert sum(shares) == Decimal("100.00")
    assert sorted(shares) == [Decimal("33.33"), Decimal("33.33"), Decimal("33.34")]
    assert rep_c["currencies"]["MYR"]["reconciliation"]["all_invariants_reconciled"] is True


# ---------------------------------------------------------------------------
# 2. Insufficient verified cash, held funds, unverified balances & uncertain reimbursements
# ---------------------------------------------------------------------------


def test_f10_02_verified_cash_held_funds_unverified_balances_uncertain_reimbursements_and_gap(tmp_path: Path) -> None:
    acc = _acc("A006", "Maybank", "MYR")
    ob_held = ObligationRecord("OB-01-01", "advance_held", "Bilal", "MYR", Decimal("200.00"))
    ob_recv = ObligationRecord("OB-02-01", "receivable_shared", "Ali", "MYR", Decimal("300.00"), due_date="2027-03-15")
    entries = [
        _tx("01", acc, "shared_payment_advance_received", date(2027, 1, 5), "C1", "200.00", flow="incoming", cat="Shared Payments", sub="Advance", bal_before="450.00", bal_after="650.00", obligations=[ob_held]),
        _tx("02", acc, "shared_payment_i_paid", date(2027, 2, 5), "C1", "300.00", flow="outgoing", cat="Dining", sub="Dinner", bal_before="950.00", bal_after="650.00", obligations=[ob_recv]),
    ]
    # Active cash = 650.00, held = 200.00 -> verified spendable = 450.00.
    # Approved earmarked goals = 300.00 + 200.00 = 500.00 -> underfunded gap = 50.00!
    # Open receivable (300.00 due 2027-03-15) MUST NOT be counted as confirmed funding or confirmed safe capacity!
    cfg = {
        "savings_goals": [
            {"goal_id": "g1", "name": "Laptop", "currency": "MYR", "target_amount": "1000.00", "allocated_amount": "300.00", "planned_cycle_contribution": "100.00", "priority": 1},
            {"goal_id": "g2", "name": "Trip", "currency": "MYR", "target_amount": "500.00", "allocated_amount": "200.00", "planned_cycle_contribution": "100.00", "priority": 2},
        ]
    }
    ds = build_dataset_from_records(
        project_root=tmp_path,
        accounts=[acc],
        entries=entries,
        account_balances={"A006": Decimal("650.00")},
        config=cfg,
        as_of_date=date(2027, 3, 1),
    )
    rep = analyze_savings_goals(ds, horizon_cycles=2)
    myr = rep["currencies"]["MYR"]
    ai = myr["allocation_integrity"]
    assert rep["allocation_valid"] is False
    assert ai["valid"] is False
    assert ai["active_cash_balance"] == "650.00"
    assert ai["held_funds_excluded"] == "200.00"
    assert ai["available_spendable_balance"] == "450.00"
    assert ai["total_allocated_to_goals"] == "500.00"
    assert ai["unallocated_spendable_balance"] == "-50.00"
    assert ai["underfunded_gap"] == "50.00"
    assert ai["requires_owner_review"] is True
    assert ai["approved_amounts_preserved"] is True
    assert ai["uncertain_receivables_excluded"] == "300.00"
    # Approved amounts kept intact until owner authorizes a change!
    by_id = {g["goal_id"]: g for g in myr["goals"]}
    assert by_id["g1"]["allocated_amount"] == "300.00"
    assert by_id["g2"]["allocated_amount"] == "200.00"
    # Uncertain reimbursement excluded from confirmed safe capacity (0.00 confirmed, NOT 250.00!)
    assert myr["contribution_capacity"]["safe_horizon_capacity_confirmed"] == "0.00"
    assert myr["contribution_capacity"]["uncertain_reimbursements_excluded_from_capacity"] == "300.00"
    assert by_id["g1"]["feasible_next_contribution"] == "0.00"

    # Underfunded workspace write-path: increasing allocation fails closed, while reducing/releasing is NOT deadlocked!
    paths = ProjectPaths(tmp_path)
    save_intelligence_config(paths, cfg)
    with pytest.raises(ValueError, match="Over-allocation"):
        upsert_savings_goal(paths, ds, {"goal_id": "g1", "allocated_amount": "350.00"}, approved=True)
    # Pure metadata edit (rename) preserves approved amount and warns cleanly
    r_ren = upsert_savings_goal(paths, ds, {"goal_id": "g1", "name": "Laptop Pro"}, approved=True)
    assert r_ren["goal"]["allocated_amount"] == "300.00"
    assert r_ren["allocation_valid"] is False
    assert r_ren["underfunded_gaps_by_currency"]["MYR"] == "50.00"
    # Explicit reduction closes the gap cleanly
    r_red = upsert_savings_goal(paths, ds, {"goal_id": "g2", "allocated_amount": "150.00"}, approved=True)
    assert r_red["allocation_valid"] is True
    assert r_red["underfunded_gaps_by_currency"] == {}

    # Unverified/unknown account balance -> excluded from confirmed funding (None, NEVER 0.00!), blocks allocation
    ds_unk = build_dataset_from_records(
        project_root=tmp_path / "unk",
        accounts=[acc],
        entries=[],
        account_balances={"A006": None},
        config={"savings_goals": [{"goal_id": "g_u", "name": "Unverified", "currency": "MYR", "target_amount": "500.00", "allocated_amount": "100.00"}]},
        as_of_date=date(2027, 3, 1),
    )
    rep_unk = analyze_savings_goals(ds_unk)
    ai_u = rep_unk["currencies"]["MYR"]["allocation_integrity"]
    assert ai_u["balances_known"] is False
    assert ai_u["active_cash_balance"] is None
    assert ai_u["available_spendable_balance"] is None
    assert ai_u["valid"] is False
    assert ai_u["underfunded_gap"] == "100.00"
    assert rep_unk["currencies"]["MYR"]["contribution_capacity"]["safe_horizon_capacity_confirmed"] is None
    with pytest.raises(ValueError, match="Over-allocation"):
        upsert_savings_goal(
            ProjectPaths(tmp_path / "unk"),
            ds_unk,
            {"goal_id": "g_new", "name": "New", "currency": "MYR", "target_amount": "500.00", "allocated_amount": "10.00"},
            approved=True,
        )


# ---------------------------------------------------------------------------
# 3. Deadlines (expired, before next opportunity, horizon limit) & legacy funded goals
# ---------------------------------------------------------------------------


def test_f10_03_deadlines_expired_before_next_opp_horizon_limit_and_legacy_funded(tmp_path: Path) -> None:
    acc = _acc("A006", "Maybank", "MYR")
    entries, bal = _two_cycle_surplus_entries(acc, allowance="1000.00", spend="900.00", starting_cash="1500.00")
    # Active Cycle 3 starts 2027-03-02, ends 2027-03-31 -> next dated opportunity is 2027-03-31!
    # With as_of=2027-03-10 and horizon_cycles=2 -> horizon ends 2027-05-30.
    cfg = {
        "savings_goals": [
            # 1. Expired deadline (2027-03-01 < 2027-03-10)
            {"goal_id": "g_exp", "name": "Expired Goal", "currency": "MYR", "target_amount": "300.00", "allocated_amount": "100.00", "target_date": "2027-03-01", "planned_cycle_contribution": "50.00", "priority": 1},
            # 2. Deadline BEFORE next contribution opportunity (2027-03-20 < 2027-03-31)
            {"goal_id": "g_soon", "name": "Before Next Opp", "currency": "MYR", "target_amount": "200.00", "allocated_amount": "50.00", "target_date": "2027-03-20", "planned_cycle_contribution": "50.00", "priority": 2},
            # 3. Goal outside forecast horizon (needs 5000, deadline 2028-12-31 >> 2027-05-30)
            {"goal_id": "g_far", "name": "Beyond Horizon", "currency": "MYR", "target_amount": "5000.00", "allocated_amount": "0.00", "target_date": "2028-12-31", "planned_cycle_contribution": "100.00", "priority": 3},
            # 4. Fully funded LEGACY goal (no completed_on, no allocated_on, no allocation_history) with past deadline
            {"goal_id": "g_leg", "name": "Legacy Funded", "currency": "MYR", "target_amount": "100.00", "allocated_amount": "100.00", "target_date": "2027-02-01", "priority": 4},
            # 5. Fully funded DATED goal via allocation_history reaching target on 2027-02-15
            {
                "goal_id": "g_dated", "name": "Dated Funded", "currency": "MYR", "target_amount": "50.00", "allocated_amount": "50.00",
                "target_date": "2027-02-20", "priority": 5,
                "allocation_history": [
                    {"date": "2027-01-10", "amount": "20.00"},
                    {"date": "2027-02-15", "amount": "30.00"},
                ],
            },
        ]
    }
    ds = build_dataset_from_records(
        project_root=tmp_path,
        accounts=[acc],
        entries=entries,
        account_balances={"A006": bal},
        config=cfg,
        as_of_date=date(2027, 3, 10),
    )
    rep = analyze_savings_goals(ds, horizon_cycles=2)
    by_id = {g["goal_id"]: g for g in rep["currencies"]["MYR"]["goals"]}

    # Expired deadline
    assert by_id["g_exp"]["deadline_status"] == "expired"
    assert by_id["g_exp"]["cycles_until_target_date"] == 0
    assert by_id["g_exp"]["required_contribution_by_deadline"] == "200.00"
    assert by_id["g_exp"]["deadline_shortfall"] == "200.00"
    assert by_id["g_exp"]["on_track_for_target_date"] is False
    assert any("passed" in s.lower() for s in by_id["g_exp"]["shortfall_disclosures"])

    # Deadline before next contribution opportunity (2027-03-20 < 2027-03-31)
    assert by_id["g_soon"]["deadline_status"] == "before_next_contribution_opportunity"
    assert by_id["g_soon"]["cycles_until_target_date"] == 0
    assert by_id["g_soon"]["feasible_contribution_by_deadline"] == "0.00"
    assert by_id["g_soon"]["deadline_shortfall"] == "150.00"
    assert by_id["g_soon"]["on_track_for_target_date"] is False
    assert any("before the next available contribution opportunity" in s for s in by_id["g_soon"]["shortfall_disclosures"])

    # Goal outside forecast horizon
    assert by_id["g_far"]["exceeds_forecast_horizon"] is True
    assert by_id["g_far"]["deadline_status"] == "beyond_forecast_horizon"
    assert by_id["g_far"]["projection_status"] == "beyond_forecast_horizon"
    assert by_id["g_far"]["estimated_completion_date"] is None
    assert by_id["g_far"]["horizon_limit_disclosure"] is not None
    assert "horizon" in by_id["g_far"]["horizon_limit_disclosure"].lower()

    # Legacy fully funded goal: current funding status = fully_funded, completion date = None (NEVER fabricated as_of!)
    assert by_id["g_leg"]["funding_status"] == "fully_funded"
    assert by_id["g_leg"]["remaining_amount"] == "0.00"
    assert by_id["g_leg"]["verified_completion_date"] is None
    assert by_id["g_leg"]["estimated_completion_date"] is None
    assert by_id["g_leg"]["completion_date_basis"] == "unverified_legacy_unknown"
    assert by_id["g_leg"]["on_track_for_target_date"] is None  # Past deadline timeliness unverified!
    assert any("completion date" in n.lower() for n in by_id["g_leg"]["uncertainty_notes"])

    # Dated fully funded goal: verified completion date established from allocation_history!
    assert by_id["g_dated"]["funding_status"] == "fully_funded"
    assert by_id["g_dated"]["verified_completion_date"] == "2027-02-15"
    assert by_id["g_dated"]["estimated_completion_date"] == "2027-02-15"
    assert by_id["g_dated"]["completion_date_basis"] == "verified_allocation_history"
    assert by_id["g_dated"]["on_track_for_target_date"] is True


# ---------------------------------------------------------------------------
# 4. Update semantics, editing a funded goal, lifecycle, release & reallocation
# ---------------------------------------------------------------------------


def test_f10_04_update_semantics_editing_funded_goal_lifecycle_release_and_reallocation(tmp_path: Path) -> None:
    paths = ProjectPaths(tmp_path)
    acc_myr = _acc("A006", "Maybank", "MYR")
    acc_sar = _acc("A001", "D360", "SAR")
    ds = build_dataset_from_records(
        project_root=tmp_path,
        accounts=[acc_myr, acc_sar],
        entries=[],
        account_balances={"A006": Decimal("2000.00"), "A001": Decimal("1000.00")},
        as_of_date=date(2027, 2, 1),
    )

    # Unapproved write must fail closed
    with pytest.raises(PermissionError):
        upsert_savings_goal(paths, ds, {"goal_id": "lap", "name": "Laptop", "currency": "MYR", "target_amount": "500.00"}, approved=False)

    # Create funded goal with full metadata and verified quote date
    r1 = upsert_savings_goal(
        paths,
        ds,
        {
            "goal_id": "lap",
            "name": "Laptop",
            "currency": "MYR",
            "target_amount": "500.00",
            "allocated_amount": "500.00",
            "target_date": "2027-08-01",
            "planned_cycle_contribution": "100.00",
            "linked_product_key": "laptop_pro",
            "country": "Malaysia",
            "variant": "16gb_512gb",
            "current_quote_amount": "550.00",
            "current_quote_date": "2027-01-25",
            "priority": 1,
            "notes": "Keep this note",
        },
        approved=True,
        effective_date="2027-02-01",
    )
    assert r1["goal"]["current_quote_date"] == "2027-01-25"
    assert r1["goal"]["original_target_amount"] == "500.00"
    assert r1["goal"]["allocated_amount"] == "500.00"

    # Rename + deadline update on funded goal: MUST preserve goal_id, original_target, allocated, quote+date, notes, variant!
    r2 = upsert_savings_goal(
        paths,
        ds,
        {"goal_id": "lap", "name": "Work Laptop", "target_date": "2027-09-01"},
        approved=True,
        effective_date="2027-02-05",
    )
    g2 = r2["goal"]
    assert g2["goal_id"] == "lap"
    assert g2["name"] == "Work Laptop"
    assert g2["target_date"] == "2027-09-01"
    assert g2["target_amount"] == "500.00"
    assert g2["original_target_amount"] == "500.00"
    assert g2["allocated_amount"] == "500.00"
    assert g2["current_quote_amount"] == "550.00"
    assert g2["current_quote_date"] == "2027-01-25"
    assert g2["notes"] == "Keep this note"
    assert g2["country"] == "Malaysia"
    assert g2["variant"] == "16gb_512gb"

    # Editing funded goal: lowering target below allocation without releasing fails closed!
    with pytest.raises(ValueError, match="exceeds target_amount"):
        upsert_savings_goal(paths, ds, {"goal_id": "lap", "target_amount": "400.00"}, approved=True, effective_date="2027-02-06")

    # Raising target on funded goal reopens remaining target while preserving original_target_amount = 500.00!
    r3 = upsert_savings_goal(paths, ds, {"goal_id": "lap", "target_amount": "700.00"}, approved=True, effective_date="2027-02-06")
    assert r3["goal"]["target_amount"] == "700.00"
    assert r3["goal"]["original_target_amount"] == "500.00"
    assert r3["goal"]["allocated_amount"] == "500.00"

    # Pause goal: retains earmark, requests 0.00 new contribution
    r_pause = upsert_savings_goal(paths, ds, {"goal_id": "lap", "status": "paused"}, approved=True, effective_date="2027-02-07")
    assert r_pause["goal"]["status"] == "paused"
    assert r_pause["goal"]["allocated_amount"] == "500.00"

    # Create second MYR goal and SAR goal for reallocation tests
    upsert_savings_goal(paths, ds, {"goal_id": "emg", "name": "Emergency", "currency": "MYR", "target_amount": "1000.00", "allocated_amount": "100.00", "priority": 2}, approved=True, effective_date="2027-02-07")
    upsert_savings_goal(paths, ds, {"goal_id": "sar_g", "name": "SAR Goal", "currency": "SAR", "target_amount": "500.00", "allocated_amount": "0.00"}, approved=True, effective_date="2027-02-07")

    # Cross-currency reallocation forbidden
    with pytest.raises(ValueError, match="Cross-currency reallocation"):
        upsert_savings_goal(paths, ds, {"goal_id": "lap", "reallocate_to_goal_id": "sar_g", "reallocate_amount": "100.00"}, approved=True, effective_date="2027-02-08")

    # Cancelling with unreleased earmark forbidden unless released or reallocated
    with pytest.raises(ValueError, match="explicit release"):
        upsert_savings_goal(paths, ds, {"goal_id": "lap", "status": "cancelled"}, approved=True, effective_date="2027-02-08")

    # Atomic cancel + partial reallocation (300 -> emg) + explicit release of remaining 200!
    r_rel = upsert_savings_goal(
        paths,
        ds,
        {"goal_id": "lap", "status": "cancelled", "release_earmark": True, "reallocate_to_goal_id": "emg", "reallocate_amount": "300.00"},
        approved=True,
        effective_date="2027-02-08",
    )
    assert r_rel["goal"]["status"] == "cancelled"
    assert r_rel["goal"]["allocated_amount"] == "0.00"
    assert r_rel["reallocated_amount"] == "300.00"
    assert r_rel["reallocated_to_goal"]["allocated_amount"] == "400.00"
    assert r_rel["allocated_totals_by_currency"]["MYR"] == "400.00"


# ---------------------------------------------------------------------------
# 5. Future & undated quotes, Feature 4 quote validation & historical cutoffs
# ---------------------------------------------------------------------------


def test_f10_05_quotes_future_undated_and_historical_cutoff_isolation(tmp_path: Path) -> None:
    paths = ProjectPaths(tmp_path)
    acc = _acc("A006", "Maybank", "MYR")
    ds_base = build_dataset_from_records(
        project_root=tmp_path,
        accounts=[acc],
        entries=[],
        account_balances={"A006": Decimal("2000.00")},
        as_of_date=date(2027, 3, 15),
    )

    # New quote WITHOUT date MUST fail closed!
    with pytest.raises(ValueError, match="current_quote_date"):
        upsert_savings_goal(
            paths,
            ds_base,
            {"goal_id": "g_q", "name": "Phone", "currency": "MYR", "target_amount": "1000.00", "current_quote_amount": "1150.00"},
            approved=True,
            effective_date="2027-01-15",
        )
    # Future quote date (> effective_date) MUST fail closed!
    with pytest.raises(ValueError, match="future"):
        upsert_savings_goal(
            paths,
            ds_base,
            {"goal_id": "g_q", "name": "Phone", "currency": "MYR", "target_amount": "1000.00", "current_quote_amount": "1150.00", "current_quote_date": "2027-02-01"},
            approved=True,
            effective_date="2027-01-15",
        )

    # Save initial goal on 2027-01-15 with verified quote 1100.00 (dated 2027-01-10) & allocated 200.00
    upsert_savings_goal(
        paths,
        ds_base,
        {
            "goal_id": "g_q", "name": "Phone", "currency": "MYR", "target_amount": "1000.00",
            "allocated_amount": "200.00", "planned_cycle_contribution": "200.00",
            "current_quote_amount": "1100.00", "current_quote_date": "2027-01-10",
        },
        approved=True,
        effective_date="2027-01-15",
    )
    # Update on 2027-03-01: raise target to 1200.00, add allocation to 500.00, newer quote 1350.00 (dated 2027-03-01)
    upsert_savings_goal(
        paths,
        ds_base,
        {
            "goal_id": "g_q", "target_amount": "1200.00", "allocated_amount": "500.00",
            "current_quote_amount": "1350.00", "current_quote_date": "2027-03-01",
        },
        approved=True,
        effective_date="2027-03-01",
    )
    # Also create a future goal on 2027-03-10
    upsert_savings_goal(
        paths,
        ds_base,
        {"goal_id": "g_future", "name": "Future Goal", "currency": "MYR", "target_amount": "400.00", "allocated_amount": "100.00"},
        approved=True,
        effective_date="2027-03-10",
    )
    # Inject a legacy goal with undated inline quote and no confirmed_on to test historical exclusion & uncertainty disclosure
    cfg = json.loads(intelligence_config_path(paths).read_text(encoding="utf-8"))
    cfg["savings_goals"].append(
        {
            "goal_id": "g_legacy_undated",
            "name": "Legacy Undated",
            "currency": "MYR",
            "target_amount": "600.00",
            "allocated_amount": "150.00",
            "current_quote_amount": "750.00",  # undated legacy quote!
        }
    )

    ds_full = build_dataset_from_records(
        project_root=tmp_path,
        accounts=[acc],
        entries=[],
        account_balances={"A006": Decimal("2000.00")},
        config=cfg,
        as_of_date=date(2027, 3, 15),
    )

    # Historical report as of 2027-02-01 MUST exclude:
    # - g_future (confirmed_on 2027-03-10 > 2027-02-01)
    # - g_q's 2027-03-01 target change (1200 -> stays 1000!), allocation increase (500 -> stays 200!), and quote (1350 -> falls back to 2027-01-10 quote 1100!)
    # - g_legacy_undated's undated inline quote (750 -> excluded on historical cutoff, stays 600!) AND discloses legacy config uncertainty!
    rep_hist = analyze_savings_goals(ds_full, as_of_date=date(2027, 2, 1))
    myr_h = rep_hist["currencies"]["MYR"]
    by_id_h = {g["goal_id"]: g for g in myr_h["goals"]}
    assert "g_future" not in by_id_h
    assert myr_h["totals"]["excluded_future_goals_count"] == 1
    assert by_id_h["g_q"]["target_amount"] == "1000.00"
    assert by_id_h["g_q"]["original_target_amount"] == "1000.00"
    assert by_id_h["g_q"]["allocated_amount"] == "200.00"
    assert by_id_h["g_q"]["repriced_target_amount"] == "1100.00"
    assert by_id_h["g_q"]["repricing_verified_date"] == "2027-01-10"
    assert by_id_h["g_q"]["owner_approval_required_to_update_target"] is True
    assert by_id_h["g_legacy_undated"]["repriced_target_amount"] == "600.00"
    assert by_id_h["g_legacy_undated"]["repricing_source"] == "approved_target"
    assert any(rq["reason"] == "undated_inline_quote_excluded_for_historical_cutoff" for rq in by_id_h["g_legacy_undated"]["rejected_quotes"])
    assert by_id_h["g_legacy_undated"]["historical_config_uncertain"] is True

    # Current snapshot as of 2027-03-15 sees g_future, g_q target=1200/alloc=500/repriced=1350, original_target STILL 1000!
    rep_now = analyze_savings_goals(ds_full)
    by_id_n = {g["goal_id"]: g for g in rep_now["currencies"]["MYR"]["goals"]}
    assert "g_future" in by_id_n
    assert by_id_n["g_q"]["target_amount"] == "1200.00"
    assert by_id_n["g_q"]["original_target_amount"] == "1000.00"
    assert by_id_n["g_q"]["allocated_amount"] == "500.00"
    assert by_id_n["g_q"]["repriced_target_amount"] == "1350.00"
    assert by_id_n["g_q"]["repricing_verified_date"] == "2027-03-01"

    # Future requested as_of_date clamps cleanly
    rep_clamped = analyze_savings_goals(ds_full, as_of_date=date(2028, 1, 1))
    assert rep_clamped["as_of_date"] == "2027-03-15"
    assert rep_clamped["as_of_date_clamped"] is True


# ---------------------------------------------------------------------------
# 6. Write-path audit: stale snapshots, concurrency, duplicate/replay & interrupted writes
# ---------------------------------------------------------------------------


def test_f10_06_write_path_stale_snapshot_concurrency_duplicate_replay_and_interrupted_write(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    paths, reg, cat = _init_workspace(tmp_path / "ws_write")
    _commit_tx(
        paths,
        reg,
        cat,
        {
            "account_id": "A006",
            "transaction_type": "income_regular_allowance",
            "title": "Allowance",
            "local_date": "2027-01-01",
            "local_time": "09:00:00",
            "country": "Malaysia",
            "income_cycle": "Cycle 1",
            "opening_balance": "0.00",
            "items": [{"description": "Allowance", "category": "Income", "subcategory": "Regular Allowance", "pre_tax_price": "1000.00", "tax_mode": "not_applicable"}],
        },
    )
    ds_initial = load_intelligence_dataset(paths, reg, as_of_date=date(2027, 1, 10))

    # 1. Duplicate/idempotent writes (with and without request_id)
    r_first = upsert_savings_goal(
        paths,
        ds_initial,
        {"goal_id": "g1", "name": "Fund 1", "currency": "MYR", "target_amount": "600.00", "allocated_amount": "200.00"},
        approved=True,
        effective_date="2027-01-10",
        request_id="req-create-1",
    )
    sha1 = r_first["config_sha256"]
    assert r_first["changed"] is True
    assert r_first["idempotent_replay"] is False

    # Replay same request_id + payload -> no-op, zero duplicate history!
    r_replay = upsert_savings_goal(
        paths,
        ds_initial,
        {"goal_id": "g1", "name": "Fund 1", "currency": "MYR", "target_amount": "600.00", "allocated_amount": "200.00"},
        approved=True,
        effective_date="2027-01-10",
        request_id="req-create-1",
    )
    assert r_replay["changed"] is False
    assert r_replay["idempotent_replay"] is True
    assert r_replay["config_sha256"] == sha1
    assert len(r_replay["goal"]["allocation_history"]) == 1
    assert len(r_replay["goal"]["goal_history"]) == 1

    # Same request_id with DIFFERENT payload -> fails closed!
    with pytest.raises(ValueError, match="Conflicting replay"):
        upsert_savings_goal(
            paths,
            ds_initial,
            {"goal_id": "g1", "name": "Fund 1", "currency": "MYR", "target_amount": "700.00", "allocated_amount": "200.00"},
            approved=True,
            effective_date="2027-01-10",
            request_id="req-create-1",
        )

    # Identical semantic write WITHOUT request_id -> zero-delta idempotent no-op!
    r_dup = upsert_savings_goal(
        paths,
        ds_initial,
        {"goal_id": "g1", "name": "Fund 1", "target_amount": "600.00", "allocated_amount": "200.00"},
        approved=True,
        effective_date="2027-01-11",
    )
    assert r_dup["changed"] is False
    assert r_dup["idempotent_replay"] is True
    assert r_dup["config_sha256"] == sha1

    # 2. Stale config SHA-256 rejected
    with pytest.raises(ValueError, match="Stale intelligence config snapshot"):
        upsert_savings_goal(
            paths,
            ds_initial,
            {"goal_id": "g1", "name": "Renamed"},
            approved=True,
            expected_config_sha256="0" * 64,
        )

    # 3. Stale canonical workbook snapshot caught inside ExecutionLock!
    # Commit an RM 700 purchase on disk AFTER ds_initial was loaded (real balance drops 1000 -> 300!)
    _commit_tx(
        paths,
        reg,
        cat,
        {
            "account_id": "A006",
            "transaction_type": "purchase",
            "title": "Big Expense",
            "local_date": "2027-01-12",
            "local_time": "12:00:00",
            "country": "Malaysia",
            "income_cycle": "Cycle 1",
            "items": [{"description": "Rent", "category": "Housing", "subcategory": "Rent", "pre_tax_price": "700.00", "tax_mode": "exempt"}],
        },
    )
    # Using stale ds_initial (which still thinks balance is 1000.00!) to allocate 400.00 MUST FAIL!
    with pytest.raises(ValueError, match="Stale canonical snapshot"):
        upsert_savings_goal(
            paths,
            ds_initial,
            {"goal_id": "g2", "name": "Stale Alloc", "currency": "MYR", "target_amount": "500.00", "allocated_amount": "400.00"},
            approved=True,
        )

    # 4. Interrupted atomic write leaves prior config byte-exact intact with zero leftover temp files!
    ds_fresh = load_intelligence_dataset(paths, reg, as_of_date=date(2027, 1, 15))
    cfg_path = intelligence_config_path(paths)
    before_bytes = cfg_path.read_bytes()
    from accounting_core import paths as paths_mod

    def _boom_replace(src: Path, dst: Path) -> None:
        raise OSError("Simulated power loss during atomic replace")

    monkeypatch.setattr(paths_mod, "atomic_replace_file", _boom_replace)
    with pytest.raises(OSError, match="Simulated power loss"):
        upsert_savings_goal(paths, ds_fresh, {"goal_id": "g1", "notes": "Crash mid-write"}, approved=True)
    monkeypatch.undo()
    assert cfg_path.read_bytes() == before_bytes
    assert not list(cfg_path.parent.glob("*.tmp"))

    # 5. Concurrent threads writing under ExecutionLock -> serialized cleanly, zero lost updates, zero over-allocation!
    # Current balance = 300.00, g1 has 200.00 -> only 100.00 left!
    # Launch 2 threads trying to allocate 80.00 each concurrently -> EXACTLY ONE succeeds, ONE fails Over-allocation!
    results: List[Any] = []
    errors: List[Exception] = []
    barrier = threading.Barrier(2)

    def _worker(gid: str) -> None:
        barrier.wait()
        try:
            res = upsert_savings_goal(
                paths,
                ds_fresh,
                {"goal_id": gid, "name": gid, "currency": "MYR", "target_amount": "200.00", "allocated_amount": "80.00"},
                approved=True,
                effective_date="2027-01-15",
            )
            results.append(res)
        except Exception as exc:
            errors.append(exc)

    t1 = threading.Thread(target=_worker, args=("conc_a",))
    t2 = threading.Thread(target=_worker, args=("conc_b",))
    t1.start()
    t2.start()
    t1.join()
    t2.join()
    assert len(results) == 1
    assert len(errors) == 1
    assert "Over-allocation" in str(errors[0])
    # Final persisted config is valid JSON with total allocated == 280.00 <= 300.00
    final_cfg = json.loads(cfg_path.read_text(encoding="utf-8"))
    ok_final, errs_final, tot_final = validate_goal_allocations(final_cfg["savings_goals"], {"MYR": Decimal("300.00")})
    assert ok_final is True and not errs_final
    assert tot_final["MYR"] == Decimal("280.00")


# ---------------------------------------------------------------------------
# 7. Standalone CLI / full-report parity, HTML/Excel parity, read-only & AST zero-float audit
# ---------------------------------------------------------------------------


def test_f10_07_standalone_cli_full_report_html_excel_parity_and_ast_audit(tmp_path: Path) -> None:
    paths, reg, cat = _init_workspace(tmp_path / "ws_parity")
    _commit_tx(
        paths, reg, cat,
        {
            "account_id": "A006", "transaction_type": "income_regular_allowance", "title": "Allow C1",
            "local_date": "2027-01-01", "local_time": "09:00:00", "country": "Malaysia", "income_cycle": "Cycle 1",
            "opening_balance": "500.00",
            "items": [{"description": "Allowance", "category": "Income", "subcategory": "Regular Allowance", "pre_tax_price": "1000.00", "tax_mode": "not_applicable"}],
        },
    )
    _commit_tx(
        paths, reg, cat,
        {
            "account_id": "A006", "transaction_type": "purchase", "title": "Food C1",
            "local_date": "2027-01-10", "local_time": "12:00:00", "country": "Malaysia", "income_cycle": "Cycle 1",
            "items": [{"description": "Groceries", "category": "Basic Needs", "subcategory": "Groceries", "pre_tax_price": "800.00", "tax_mode": "exempt"}],
        },
    )
    _commit_tx(
        paths, reg, cat,
        {
            "account_id": "A006", "transaction_type": "income_regular_allowance", "title": "Allow C2",
            "local_date": "2027-01-31", "local_time": "09:00:00", "country": "Malaysia", "income_cycle": "Cycle 2",
            "items": [{"description": "Allowance", "category": "Income", "subcategory": "Regular Allowance", "pre_tax_price": "1000.00", "tax_mode": "not_applicable"}],
        },
    )
    _commit_tx(
        paths, reg, cat,
        {
            "account_id": "A006", "transaction_type": "purchase", "title": "Food C2",
            "local_date": "2027-02-10", "local_time": "12:00:00", "country": "Malaysia", "income_cycle": "Cycle 2",
            "items": [{"description": "Groceries", "category": "Basic Needs", "subcategory": "Groceries", "pre_tax_price": "800.00", "tax_mode": "exempt"}],
        },
    )
    # Also initialize SAR with 0 goals so Excel/HTML must render 0-goal verified currency cleanly (PKR stays unknown!)
    _commit_tx(
        paths, reg, cat,
        {
            "account_id": "A001", "transaction_type": "income_regular_allowance", "title": "SAR Allow",
            "local_date": "2027-01-01", "local_time": "09:00:00", "country": "Saudi Arabia", "income_cycle": "Cycle 1",
            "opening_balance": "0.00",
            "items": [{"description": "Allowance", "category": "Income", "subcategory": "Regular Allowance", "pre_tax_price": "500.00", "tax_mode": "not_applicable"}],
        },
    )

    # Save goals via CLI --command set-goal --payload ... --effective-date ... --approve
    p_file = tmp_path / "goal_payload.json"
    p_file.write_text(
        json.dumps(
            {
                "goal_id": "laptop",
                "name": "Laptop",
                "currency": "MYR",
                "target_amount": "1200.00",
                "allocated_amount": "400.00",
                "planned_cycle_contribution": "200.00",
                "target_date": "2027-02-20",
                "current_quote_amount": "1350.00",
                "current_quote_date": "2027-02-10",
                "priority": 1,
            }
        ),
        encoding="utf-8",
    )
    parser = tx_module.build_arg_parser()
    set_args = parser.parse_args(
        ["--root", str(paths.root), "--command", "set-goal", "--payload", str(p_file), "--effective-date", "2027-02-15", "--approve"]
    )
    set_res = tx_module.run_cli_command(set_args)
    assert set_res["ok"] is True
    assert set_res["goal"]["current_quote_date"] == "2027-02-10"

    # Add legacy funded goal & far-horizon goal to test all output states in HTML/Excel
    cfg = json.loads(intelligence_config_path(paths).read_text(encoding="utf-8"))
    cfg["savings_goals"].extend(
        [
            {"goal_id": "legacy_done", "name": "Legacy Emergency", "currency": "MYR", "target_amount": "300.00", "allocated_amount": "300.00", "priority": 2},
            {"goal_id": "house", "name": "House Downpayment", "currency": "MYR", "target_amount": "50000.00", "allocated_amount": "0.00", "planned_cycle_contribution": "200.00", "target_date": "2030-01-01", "priority": 3},
        ]
    )
    save_intelligence_config(paths, cfg)

    # Capture workbook hashes before read-only intelligence runs
    wb_hashes = {
        p: sha256_file(p)
        for p in sorted(paths.root.rglob("*.xlsx"))
        if "Z-Temporary" not in str(p) and "Reports" not in str(p)
    }

    # Standalone CLI vs Full Report CLI for identical cutoff, currency, and scope MUST AGREE 100%!
    for extra_flags in (
        ["--as-of-date", "2027-02-15", "--horizon-cycles", "3"],
        ["--as-of-date", "2027-02-15", "--currency", "MYR", "--horizon-cycles", "3"],
        ["--as-of-date", "2027-02-15", "--country", "Malaysia", "--horizon-cycles", "2"],
    ):
        args_sg = parser.parse_args(["--root", str(paths.root), "--command", "intelligence", "--intel-feature", "savings-goals", *extra_flags])
        args_all = parser.parse_args(["--root", str(paths.root), "--command", "intelligence", "--intel-feature", "all", *extra_flags])
        res_sg = tx_module.run_cli_command(args_sg)
        res_all = tx_module.run_cli_command(args_all)
        standalone_payload = {k: v for k, v in res_sg.items() if k != "ok"}
        full_payload = res_all["features"]["10_savings_goals"]
        assert standalone_payload == full_payload

    # Compatible vs incompatible Feature 4/5/8 report reuse
    ds = load_intelligence_dataset(paths, reg, as_of_date=date(2027, 2, 15))
    ds_cfg_before = copy.deepcopy(ds.config)
    full_rep = generate_full_intelligence_report(ds, horizon_cycles=3)
    assert full_rep["features"]["10_savings_goals"]["warnings"] == []
    # Passing a stale-cutoff inflation_report triggers rejection warning and recomputes accurately
    stale_inf = analyze_personal_inflation(ds, as_of_date=date(2027, 1, 15))
    recomp_sg = analyze_savings_goals(ds, inflation_report=stale_inf, horizon_cycles=3)
    assert any("Rejected caller-supplied inflation_report" in w for w in recomp_sg["warnings"])
    assert recomp_sg["currencies"] == full_rep["features"]["10_savings_goals"]["currencies"]
    assert ds.config == ds_cfg_before

    # Export JSON, offline HTML/SVG & derived Excel (`10 Savings Goals`) and verify parity!
    bundle = export_full_report_bundle(full_rep, paths.master_records_dir / "Reports_F10")
    html_text = Path(bundle["html_path"]).read_text(encoding="utf-8")
    cleaned_html = html_text.replace('xmlns="http://www.w3.org/2000/svg"', "")
    assert "http://" not in cleaned_html and "https://" not in cleaned_html
    assert "Laptop" in html_text
    assert "Funded (date unknown)" in html_text
    assert "Beyond Horizon" in html_text
    assert "No active savings goals configured in SAR" in html_text
    assert "PKR" in html_text and "Unknown" in html_text

    wb = openpyxl.load_workbook(bundle["xlsx_path"], data_only=False)
    try:
        ws = wb["10 Savings Goals"]
        assert len(ws._charts) >= 1
        rows_vals = [list(r) for r in ws.iter_rows(values_only=True)]
        # Verify Laptop row exact numeric parity + Legacy Emergency unverified completion date + House Beyond Horizon
        laptop_row = next(r for r in rows_vals if r[0] == "Laptop")
        assert Decimal(str(laptop_row[1])) == Decimal("400")
        assert Decimal(str(laptop_row[2])) == Decimal("800")
        assert Decimal(str(laptop_row[3])) == Decimal("1200")
        assert Decimal(str(laptop_row[4])) == Decimal("1350")
        assert laptop_row[17] == "2027-02-10"  # Repricing verified date!
        leg_row = next(r for r in rows_vals if r[0] == "Legacy Emergency")
        assert leg_row[6] == "Funded (date unknown)"
        house_row = next(r for r in rows_vals if r[0] == "House Downpayment")
        assert house_row[6] == "Beyond Horizon"
        # Verify PKR unknown verified cash is blank None (NOT 0.0!) in Excel
        pkr_hdr_idx = next(i for i, r in enumerate(rows_vals) if r[0] == "Allocation & Capacity Summary (PKR)")
        pkr_cash_row = next(r for r in rows_vals[pkr_hdr_idx : pkr_hdr_idx + 10] if r[0] == "Verified Active Cash")
        assert pkr_cash_row[1] is None
    finally:
        wb.close()

    # Zero canonical workbooks mutated!
    for p, h_before in wb_hashes.items():
        assert sha256_file(p) == h_before

    # Static AST audit on debt_goals.py: ZERO float literals, ZERO float() calls, ZERO import math!
    dg_src = (SCRIPTS_DIR / "accounting_core" / "intelligence" / "debt_goals.py").read_text(encoding="utf-8")
    tree = ast.parse(dg_src)
    for node in ast.walk(tree):
        if isinstance(node, ast.Constant) and isinstance(node.value, float):
            pytest.fail(f"Float literal {node.value!r} forbidden in debt_goals.py line {node.lineno}")
        if isinstance(node, ast.Call) and isinstance(node.func, ast.Name) and node.func.id == "float":
            pytest.fail(f"float() call forbidden in debt_goals.py line {node.lineno}")
        if isinstance(node, ast.Import) and any(a.name == "math" for a in node.names):
            pytest.fail(f"import math forbidden in debt_goals.py line {node.lineno}")


# ---------------------------------------------------------------------------
# 8. Reactivation, cross-currency unblocking, payload hardening & backdating guard
# ---------------------------------------------------------------------------


def test_f10_08_reactivation_cross_currency_unblock_and_payload_hardening(tmp_path: Path) -> None:
    paths, reg, cat = _init_workspace(tmp_path / "ws_cycle2_writes")
    # 2027-01-01: MYR starts with RM 200; SAR starts with SAR 500
    _commit_tx(
        paths, reg, cat,
        {
            "account_id": "A006", "transaction_type": "income_regular_allowance", "title": "MYR Init",
            "local_date": "2027-01-01", "local_time": "09:00:00", "country": "Malaysia", "income_cycle": "Cycle 1",
            "opening_balance": "0.00",
            "items": [{"description": "Init", "category": "Income", "subcategory": "Regular Allowance", "pre_tax_price": "200.00", "tax_mode": "not_applicable"}],
        },
    )
    _commit_tx(
        paths, reg, cat,
        {
            "account_id": "A001", "transaction_type": "income_regular_allowance", "title": "SAR Init",
            "local_date": "2027-01-01", "local_time": "09:00:00", "country": "Saudi Arabia", "income_cycle": "Cycle 1",
            "opening_balance": "0.00",
            "items": [{"description": "Init", "category": "Income", "subcategory": "Regular Allowance", "pre_tax_price": "500.00", "tax_mode": "not_applicable"}],
        },
    )
    # 2027-02-01: MYR receives RM 900 -> RM 1100; 2027-02-04: MYR receives RM 100 -> RM 1200 (as_of=2027-02-04)
    _commit_tx(
        paths, reg, cat,
        {
            "account_id": "A006", "transaction_type": "income_regular_allowance", "title": "MYR C2",
            "local_date": "2027-02-01", "local_time": "09:00:00", "country": "Malaysia", "income_cycle": "Cycle 2",
            "items": [{"description": "Allow", "category": "Income", "subcategory": "Regular Allowance", "pre_tax_price": "900.00", "tax_mode": "not_applicable"}],
        },
    )
    _commit_tx(
        paths, reg, cat,
        {
            "account_id": "A006", "transaction_type": "income_additional_allowance", "title": "MYR Topup",
            "local_date": "2027-02-04", "local_time": "09:00:00", "country": "Malaysia", "income_cycle": "Cycle 2",
            "items": [{"description": "Bonus", "category": "Income", "subcategory": "Additional Allowance", "pre_tax_price": "100.00", "tax_mode": "not_applicable"}],
        },
    )
    ds = load_intelligence_dataset(paths, reg)

    # 1. Backdating an allocation using future income MUST fail; backdating within historical cash MUST pass!
    with pytest.raises(ValueError, match="Cannot backdate savings allocation"):
        upsert_savings_goal(
            paths, ds,
            {"goal_id": "g_backdate", "name": "Backdate", "currency": "MYR", "target_amount": "800.00", "allocated_amount": "500.00"},
            approved=True, effective_date="2027-01-15",
        )
    r_ok_bd = upsert_savings_goal(
        paths, ds,
        {
            "goal_id": "g_life", "name": "Lifecycle Goal", "currency": "MYR",
            "target_amount": Decimal("600.00"), "allocated_amount": Decimal("150.00"),
            "planned_cycle_contribution": Decimal("100.00"), "target_date": date(2027, 6, 1),
        },
        approved=True, effective_date=date(2027, 1, 15), request_id="req-decimal-date-01",
    )
    assert r_ok_bd["ok"] is True and r_ok_bd["allocation_valid"] is True
    # Replaying Decimal/date request_id returns aligned schema keys
    r_rep = upsert_savings_goal(
        paths, ds,
        {
            "goal_id": "g_life", "name": "Lifecycle Goal", "currency": "MYR",
            "target_amount": Decimal("600.00"), "allocated_amount": Decimal("150.00"),
            "planned_cycle_contribution": Decimal("100.00"), "target_date": date(2027, 6, 1),
        },
        approved=True, effective_date=date(2027, 1, 15), request_id="req-decimal-date-01",
    )
    assert r_rep["idempotent_replay"] is True and r_rep["changed"] is False
    assert r_rep["allocation_valid"] is True and r_rep["underfunded_gaps_by_currency"] == {} and r_rep["warnings"] == []

    # 2. Payload hardening: reject system-managed keys, invalid date stamps, release+positive alloc, currency change
    for bad_key, bad_val in (
        ("allocation_history", [{"date": "2026-01-01", "amount": "600.00"}]),
        ("goal_history", []),
        ("quote_history", []),
        ("updated_on", "2027-01-01"),
    ):
        with pytest.raises(ValueError, match="system-managed"):
            upsert_savings_goal(paths, ds, {"goal_id": "g_life", bad_key: bad_val}, approved=True)
    with pytest.raises(ValueError, match="invalid completed_on"):
        upsert_savings_goal(paths, ds, {"goal_id": "g_life", "completed_on": "not-a-date"}, approved=True)
    with pytest.raises(ValueError, match="cannot combine 'release_earmark=True'"):
        upsert_savings_goal(
            paths, ds, {"goal_id": "g_life", "allocated_amount": "50.00"}, approved=True, release_earmark=True
        )
    # Create a zero-alloc goal and confirm currency is strictly immutable even at 0.00 allocated
    upsert_savings_goal(
        paths, ds, {"goal_id": "g_zero_ccy", "name": "Zero Alloc", "currency": "MYR", "target_amount": "300.00"},
        approved=True, effective_date="2027-02-01",
    )
    with pytest.raises(ValueError, match="Cannot change currency"):
        upsert_savings_goal(
            paths, ds, {"goal_id": "g_zero_ccy", "currency": "SAR"}, approved=True, effective_date="2027-02-01"
        )

    # 3. Partial reallocation + simultaneous release_earmark=True moves exact move_amt and releases exact remainder!
    r_combo = upsert_savings_goal(
        paths, ds, {"goal_id": "g_life", "status": "cancelled"},
        approved=True, effective_date="2027-02-01",
        reallocate_to_goal_id="g_zero_ccy", reallocate_amount="100.00", release_earmark=True,
    )
    assert r_combo["goal"]["allocated_amount"] == "0.00"
    assert r_combo["goal"]["cancelled_on"] == "2027-02-01"
    assert r_combo["reallocated_to_goal"]["allocated_amount"] == "100.00"
    events_life = [ev["event"] for ev in r_combo["goal"]["allocation_history"]]
    assert "reallocation_out" in events_life and "earmark_release" in events_life
    amts_life = [Decimal(ev["amount"]) for ev in r_combo["goal"]["allocation_history"]]
    assert sum(amts_life, Decimal("0.00")) == Decimal("0.00")

    # 4. Re-activating a cancelled goal clears stale cancelled_on across F5, F8, and F10!
    r_react = upsert_savings_goal(
        paths, ds, {"goal_id": "g_life", "status": "active", "allocated_amount": "600.00"},
        approved=True, effective_date="2027-02-01",
    )
    assert "cancelled_on" not in r_react["goal"]
    ds_after = load_intelligence_dataset(paths, reg)
    sg_after = analyze_savings_goals(ds_after, currency="MYR", as_of_date=date(2027, 2, 1))
    bud_after = recommend_budgets(ds_after, currency="MYR", as_of_date=date(2027, 2, 1))
    ff_after = forecast_financial_position(ds_after, currency="MYR", as_of_date=date(2027, 2, 1))
    assert any(g["goal_id"] == "g_life" and g["allocated_amount"] == "600.00" for g in sg_after["currencies"]["MYR"]["goals"])
    # Earmarked total in F5, F8, F10 MUST ALL agree: g_life (600) + g_zero_ccy (100) = 700.00!
    assert sg_after["currencies"]["MYR"]["allocation_integrity"]["total_allocated_to_goals"] == "700.00"
    assert bud_after["currencies"]["MYR"]["funding"]["existing_savings_allocations_earmarked"] == "700.00"
    assert ff_after["currencies"]["MYR"]["starting_position"]["allocated_savings_earmarked"] == "700.00"

    # Out-of-order update (earlier than latest recorded date 2027-02-01) MUST be rejected!
    with pytest.raises(ValueError, match="out-of-order"):
        upsert_savings_goal(
            paths, ds_after, {"goal_id": "g_life", "target_amount": "500.00"},
            approved=True, effective_date="2027-01-20",
        )
    # Out-of-order reallocation into destination with later date MUST be rejected!
    with pytest.raises(ValueError, match="out-of-order|earlier than destination"):
        upsert_savings_goal(
            paths, ds_after, {"goal_id": "g_life"},
            approved=True, effective_date="2027-01-20", reallocate_to_goal_id="g_zero_ccy", reallocate_amount="50.00",
        )

    # Complete on 2027-02-02, reopen on 2027-02-03, re-complete on 2027-02-04 -> monotonic & historical completion preserved!
    upsert_savings_goal(paths, ds_after, {"goal_id": "g_life", "status": "completed"}, approved=True, release_earmark=True, effective_date="2027-02-02")
    r_reopen = upsert_savings_goal(paths, ds_after, {"goal_id": "g_life", "status": "active", "allocated_amount": "200.00"}, approved=True, effective_date="2027-02-03")
    assert "completed_on" not in r_reopen["goal"]
    # Historical query at 2027-02-02 (after reactivation cleared top-level completed_on!) preserves verified_completion_date = 2027-02-02!
    ds_mid_comp = load_intelligence_dataset(paths, reg)
    sg_mid_comp = analyze_savings_goals(ds_mid_comp, currency="MYR", as_of_date=date(2027, 2, 2))
    closed_mid = {g["goal_id"]: g for g in sg_mid_comp["currencies"]["MYR"]["closed_goals"]}
    assert closed_mid["g_life"]["verified_completion_date"] == "2027-02-02"
    assert closed_mid["g_life"]["completion_date_basis"] == "verified_goal_history"

    r_recomp = upsert_savings_goal(paths, ds_after, {"goal_id": "g_life", "status": "completed"}, approved=True, release_earmark=True, effective_date="2027-02-04")
    assert r_recomp["goal"]["completed_on"] == "2027-02-04"

    # Inline quote lifecycle: changed quote MUST supply explicit date (never silently reuse stale date), and clear MUST take effect!
    upsert_savings_goal(
        paths, ds_after,
        {"goal_id": "g_zero_ccy", "current_quote_amount": "350.00", "current_quote_date": "2027-02-01"},
        approved=True, effective_date="2027-02-02",
    )
    with pytest.raises(ValueError, match="current_quote_date"):
        upsert_savings_goal(
            paths, ds_after,
            {"goal_id": "g_zero_ccy", "current_quote_amount": "420.00"},
            approved=True, effective_date="2027-02-03",
        )
    # Clear quote on 2027-02-04 -> cleared on 2027-02-04, preserved historically on 2027-02-02!
    upsert_savings_goal(
        paths, ds_after, {"goal_id": "g_zero_ccy", "current_quote_amount": None},
        approved=True, effective_date="2027-02-04",
    )
    ds_q = load_intelligence_dataset(paths, reg)
    sg_q_after = analyze_savings_goals(ds_q, currency="MYR", as_of_date=date(2027, 2, 4))
    g_q_after = next(g for g in sg_q_after["currencies"]["MYR"]["goals"] if g["goal_id"] == "g_zero_ccy")
    assert g_q_after["repriced_target_amount"] == "300.00"
    assert g_q_after["repricing_source"] == "approved_target"
    sg_q_before = analyze_savings_goals(ds_q, currency="MYR", as_of_date=date(2027, 2, 2))
    g_q_before = next(g for g in sg_q_before["currencies"]["MYR"]["goals"] if g["goal_id"] == "g_zero_ccy")
    assert g_q_before["repriced_target_amount"] == "350.00"
    assert g_q_before["repricing_verified_date"] == "2027-02-01"

    # 5. Cross-currency write unblocking: push MYR into underfunded gap, then allocate SAR cleanly!
    upsert_savings_goal(
        paths, ds_after, {"goal_id": "g_zero_ccy", "target_amount": "1000.00", "allocated_amount": "900.00"},
        approved=True, effective_date="2027-02-04",
    )
    # Spend RM 700 in MYR -> MYR spendable drops from 1200 to 500, leaving MYR underfunded by 400.00!
    _commit_tx(
        paths, reg, cat,
        {
            "account_id": "A006", "transaction_type": "purchase", "title": "MYR Shock",
            "local_date": "2027-02-05", "local_time": "12:00:00", "country": "Malaysia", "income_cycle": "Cycle 2",
            "items": [{"description": "Repair", "category": "Housing", "subcategory": "Maintenance", "pre_tax_price": "700.00", "tax_mode": "exempt"}],
        },
    )
    ds_under = load_intelligence_dataset(paths, reg)
    # Creating and allocating a SAR goal (SAR has 500.00 verified cash) MUST succeed despite MYR underfunding!
    r_sar = upsert_savings_goal(
        paths, ds_under,
        {"goal_id": "sar_trip", "name": "SAR Travel", "currency": "SAR", "target_amount": "400.00", "allocated_amount": "250.00"},
        approved=True, effective_date="2027-02-05",
    )
    assert r_sar["ok"] is True and r_sar["goal"]["allocated_amount"] == "250.00"
    assert r_sar["underfunded_gaps_by_currency"] == {"MYR": "400.00"}
    assert any("Over-allocation in MYR" in w for w in r_sar["warnings"])
    # Increasing MYR allocation while MYR is underfunded MUST STILL FAIL!
    with pytest.raises(ValueError, match="Over-allocation in MYR"):
        upsert_savings_goal(
            paths, ds_under, {"goal_id": "g_zero_ccy", "allocated_amount": "950.00"},
            approved=True, effective_date="2027-02-05",
        )


# ---------------------------------------------------------------------------
# 9. Historical CLI cutoff (canonical_snapshot_date > as_of_date) & target-lowering completion replay
# ---------------------------------------------------------------------------


def test_f10_09_historical_cli_cutoff_target_lowering_and_refill_completion(tmp_path: Path) -> None:
    paths, reg, cat = _init_workspace(tmp_path / "ws_hist_cli")
    _commit_tx(
        paths, reg, cat,
        {
            "account_id": "A006", "transaction_type": "income_regular_allowance", "title": "Allow C1",
            "local_date": "2027-01-01", "local_time": "09:00:00", "country": "Malaysia", "income_cycle": "Cycle 1",
            "opening_balance": "1000.00",
            "items": [{"description": "Allow", "category": "Income", "subcategory": "Regular Allowance", "pre_tax_price": "1000.00", "tax_mode": "not_applicable"}],
        },
    )
    _commit_tx(
        paths, reg, cat,
        {
            "account_id": "A006", "transaction_type": "income_regular_allowance", "title": "Allow C2",
            "local_date": "2027-02-01", "local_time": "09:00:00", "country": "Malaysia", "income_cycle": "Cycle 2",
            "items": [{"description": "Allow", "category": "Income", "subcategory": "Regular Allowance", "pre_tax_price": "1000.00", "tax_mode": "not_applicable"}],
        },
    )
    save_intelligence_config(
        paths,
        {
            "savings_goals": [
                # Goal with undated legacy inline quote: MUST be excluded on historical CLI --as-of-date!
                {
                    "goal_id": "undated_q",
                    "name": "Undated Inline Quote",
                    "currency": "MYR",
                    "confirmed_on": "2027-01-01",
                    "target_amount": "500.00",
                    "allocated_amount": "100.00",
                    "allocated_on": "2027-01-01",
                    "current_quote_amount": "750.00",
                    "priority": 1,
                },
                # Goal lowered from 1000 -> 600 AFTER deadline 2027-01-10: completion date MUST be 2027-01-20, NOT 2027-01-05!
                {
                    "goal_id": "lowered_tgt",
                    "name": "Lowered Target",
                    "currency": "MYR",
                    "confirmed_on": "2027-01-01",
                    "target_amount": "600.00",
                    "original_target_amount": "1000.00",
                    "allocated_amount": "600.00",
                    "target_date": "2027-01-10",
                    "priority": 2,
                    "allocation_history": [
                        {"date": "2027-01-05", "amount": "600.00", "event": "initial_allocation"},
                    ],
                    "goal_history": [
                        {"effective_date": "2027-01-01", "event": "created", "name": "Lowered Target", "target_amount": "1000.00", "target_date": "2027-01-10", "status": "active"},
                        {"effective_date": "2027-01-20", "event": "updated", "name": "Lowered Target", "target_amount": "600.00", "target_date": "2027-01-10", "status": "active"},
                    ],
                },
                # Goal reaches 1000 on 2027-01-05, dips to 800 on 2027-01-10, refills to 1000 on 2027-01-18!
                {
                    "goal_id": "dip_refill",
                    "name": "Dip & Refill",
                    "currency": "MYR",
                    "confirmed_on": "2027-01-01",
                    "target_amount": "1000.00",
                    "allocated_amount": "1000.00",
                    "priority": 3,
                    "allocation_history": [
                        {"date": "2027-01-05", "amount": "1000.00", "event": "initial_allocation"},
                        {"date": "2027-01-10", "amount": "-200.00", "event": "allocation_release"},
                        {"date": "2027-01-18", "amount": "200.00", "event": "allocation_increase"},
                    ],
                },
                # allocated_on (no allocation_history) with multi-step goal_history 500 -> 1000 -> 600: completes on 2027-01-20!
                {
                    "goal_id": "alloc_on_multistep",
                    "name": "AllocOn MultiStep",
                    "currency": "MYR",
                    "confirmed_on": "2027-01-01",
                    "target_amount": "600.00",
                    "allocated_amount": "600.00",
                    "allocated_on": "2027-01-10",
                    "priority": 4,
                    "goal_history": [
                        {"effective_date": "2027-01-01", "event": "created", "name": "AllocOn MultiStep", "target_amount": "500.00", "status": "active"},
                        {"effective_date": "2027-01-05", "event": "updated", "name": "AllocOn MultiStep", "target_amount": "1000.00", "status": "active"},
                        {"effective_date": "2027-01-20", "event": "updated", "name": "AllocOn MultiStep", "target_amount": "600.00", "status": "active"},
                    ],
                },
                # Future-only currency goal (USD, no USD account) MUST NOT leak into historical report or reject F8!
                {
                    "goal_id": "future_usd",
                    "name": "Future USD Goal",
                    "currency": "USD",
                    "confirmed_on": "2027-04-01",
                    "target_amount": "500.00",
                    "allocated_amount": "0.00",
                },
            ]
        },
    )

    # Load dataset via CLI historical path (as_of_date=2027-01-25 < canonical_snapshot_date=2027-02-01)!
    ds_hist = load_intelligence_dataset(paths, reg, as_of_date=date(2027, 1, 25))
    assert ds_hist.as_of_date == date(2027, 1, 25)
    assert ds_hist.canonical_snapshot_date == date(2027, 2, 1)

    full_hist = generate_full_intelligence_report(ds_hist)
    sg_hist_all = full_hist["features"]["10_savings_goals"]
    # Future-only USD currency MUST NOT appear in currencies or trigger F8 rejection warning!
    assert "USD" not in sg_hist_all["currencies"]
    assert sg_hist_all["warnings"] == []
    # Also verify full report with income_cycle="Cycle 1" emits zero spurious budget-rejection warnings!
    full_hist_cyc = generate_full_intelligence_report(ds_hist, income_cycle="Cycle 1")
    assert full_hist_cyc["features"]["10_savings_goals"]["warnings"] == []

    inf_hist = analyze_personal_inflation(ds_hist, currency="MYR")
    sg_hist = analyze_savings_goals(ds_hist, inflation_report=inf_hist, currency="MYR")
    goals = {g["goal_id"]: g for g in sg_hist["currencies"]["MYR"]["goals"]}

    # 1. Undated inline quote excluded on historical CLI cutoff (reverts to approved target 500.00!)
    assert goals["undated_q"]["repriced_target_amount"] == "500.00"
    assert goals["undated_q"]["repricing_source"] == "approved_target"
    assert any(
        rq["reason"] == "undated_inline_quote_excluded_for_historical_cutoff"
        for rq in goals["undated_q"]["rejected_quotes"]
    )

    # 2. Lowered target goal completed on 2027-01-20 (after deadline 2027-01-10), NEVER fabricated 2027-01-05!
    assert goals["lowered_tgt"]["verified_completion_date"] == "2027-01-20"
    assert goals["lowered_tgt"]["on_track_for_target_date"] is False
    assert goals["lowered_tgt"]["deadline_status"] == "funded_after_deadline"

    # 3. Dip & refill goal tracks final verified completion date 2027-01-18!
    assert goals["dip_refill"]["verified_completion_date"] == "2027-01-18"

    # 4. allocated_on multi-step goal_history (500 -> 1000 -> 600) completes on 2027-01-20, NOT 2027-01-10!
    assert goals["alloc_on_multistep"]["verified_completion_date"] == "2027-01-20"


# ---------------------------------------------------------------------------
# 10. Write-path recovery checkpoint, malformed config JSON & symlink guards
# ---------------------------------------------------------------------------


def test_f10_10_write_path_recovery_checkpoint_malformed_json_and_symlink_guards(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    paths, reg, cat = _init_workspace(tmp_path / "ws_guards")
    _commit_tx(
        paths, reg, cat,
        {
            "account_id": "A006", "transaction_type": "income_regular_allowance", "title": "Init",
            "local_date": "2027-01-01", "local_time": "09:00:00", "country": "Malaysia", "income_cycle": "Cycle 1",
            "opening_balance": "1000.00",
            "items": [{"description": "Allow", "category": "Income", "subcategory": "Regular Allowance", "pre_tax_price": "100.00", "tax_mode": "not_applicable"}],
        },
    )
    ds = load_intelligence_dataset(paths, reg)
    cfg_path = intelligence_config_path(paths)

    # 1. Unresolved recovery checkpoint blocks upsert_savings_goal!
    ckpt = paths.temporary_dir / "checkpoint_commit_recovery_test.json"
    ckpt.parent.mkdir(parents=True, exist_ok=True)
    ckpt.write_text(
        json.dumps({"operation_type": "commit_transaction", "session_id": "s_test", "stage": "UPDATING_ACCOUNT_WB"}),
        encoding="utf-8",
    )
    with pytest.raises(RuntimeError, match="UNRESOLVED RECOVERY STATE"):
        upsert_savings_goal(
            paths, ds, {"goal_id": "g_rec", "name": "Blocked", "currency": "MYR", "target_amount": "100.00"}, approved=True
        )
    ckpt.unlink()

    # 2. Malformed intelligence_config.json variants fail cleanly without corrupting disk
    cfg_path.parent.mkdir(parents=True, exist_ok=True)
    for bad_content, exc_type in (
        ("{not valid json", json.JSONDecodeError),
        ("[]", ValueError),
        ('{"savings_goals": "not-a-list"}', ValueError),
        ('{"savings_goals": [123]}', ValueError),
    ):
        cfg_path.write_text(bad_content, encoding="utf-8")
        with pytest.raises(exc_type):
            upsert_savings_goal(
                paths, ds, {"goal_id": "g_bad", "name": "Bad", "currency": "MYR", "target_amount": "100.00"}, approved=True
            )
    cfg_path.unlink()

    # 3. Symlink/junction guard on config path AND parent directory blocks both read & write
    from accounting_core.intelligence import dataset as ds_mod
    from accounting_core.intelligence import debt_goals as dg_mod

    monkeypatch.setattr(ds_mod, "is_symlink_or_junction", lambda p: p == cfg_path.parent)
    monkeypatch.setattr(dg_mod, "is_symlink_or_junction", lambda p: p == cfg_path.parent)
    with pytest.raises(ValueError, match="symlink/junction"):
        ds_mod.load_intelligence_config(paths)
    with pytest.raises(ValueError, match="symlink/junction"):
        upsert_savings_goal(
            paths, ds, {"goal_id": "g_sym", "name": "Symlink", "currency": "MYR", "target_amount": "100.00"}, approved=True
        )
    monkeypatch.undo()


# ---------------------------------------------------------------------------
# 11. Duplicate goal_ids, scoped/horizon-mismatched caller reports, & deadline/shortfall edge cases
# ---------------------------------------------------------------------------


def test_f10_11_duplicate_goal_ids_scope_mismatch_and_deadline_edge_cases(tmp_path: Path) -> None:
    acc_myr = _acc("A006", "Maybank MYR", "MYR", opening_date="2027-01-01")
    acc_sar = _acc("A001", "D360 SAR", "SAR", opening_date="2027-01-01")
    # Held funds (RM 500) exceed MYR cash (RM 300) -> signed spendable = -200.00, available = 0.00!
    held_ob = ObligationRecord("OB-HELD-NEG", "advance_held", "Ali", "MYR", Decimal("500.00"))
    entries = [
        _tx("TX-M1", acc_myr, "income_regular_allowance", date(2027, 1, 1), "Cycle 1", "300.00", flow="incoming", cat="Income", sub="Regular Allowance", bal_before="0.00", bal_after="300.00", country="Malaysia", obligations=[held_ob]),
        _tx("TX-S1", acc_sar, "income_regular_allowance", date(2027, 1, 1), "Cycle 1", "1000.00", flow="incoming", cat="Income", sub="Regular Allowance", bal_before="0.00", bal_after="1000.00", country="Saudi Arabia"),
        _tx("TX-S2", acc_sar, "purchase", date(2027, 1, 5), "Cycle 1", "100.00", flow="outgoing", bal_before="1000.00", bal_after="900.00", country="Saudi Arabia"),
        _tx("TX-S3", acc_sar, "income_regular_allowance", date(2027, 1, 31), "Cycle 2", "1000.00", flow="incoming", cat="Income", sub="Regular Allowance", bal_before="900.00", bal_after="1900.00", country="Saudi Arabia"),
        _tx("TX-S4", acc_sar, "purchase", date(2027, 2, 5), "Cycle 2", "100.00", flow="outgoing", bal_before="1900.00", bal_after="1800.00", country="Saudi Arabia"),
    ]
    ds = build_dataset_from_records(
        project_root=tmp_path,
        accounts=[acc_myr, acc_sar],
        entries=entries,
        config={
            "savings_goals": [
                # Duplicate goal_id in hand-edited config!
                {"goal_id": "dup_g", "name": "Dup First", "currency": "SAR", "confirmed_on": "2027-01-01", "target_amount": "500.00", "allocated_amount": "100.00", "target_date": "2027-02-05"},
                {"goal_id": "dup_g", "name": "Dup Second", "currency": "SAR", "confirmed_on": "2027-01-01", "target_amount": "500.00", "allocated_amount": "200.00"},
                # Funded under approved target (400 == 400), but repriced to 700 -> reopened repriced shortfall!
                {
                    "goal_id": "reopened_repr",
                    "name": "Reopened By Repricing",
                    "currency": "SAR",
                    "confirmed_on": "2027-01-01",
                    "target_amount": "400.00",
                    "allocated_amount": "400.00",
                    "allocated_on": "2027-01-10",
                    "target_date": "2027-02-15",
                    "current_quote_amount": "700.00",
                    "current_quote_date": "2027-02-01",
                },
            ]
        },
        as_of_date=date(2027, 2, 5),
    )

    # Scoped/mismatched Feature 4/5/8 caller reports MUST be rejected and recomputed cleanly!
    wrong_inf = analyze_personal_inflation(ds, country="Malaysia")
    wrong_bud = recommend_budgets(ds, target_cycle="Cycle 1")
    wrong_ff = forecast_financial_position(ds, horizon_cycles=2)
    sg = analyze_savings_goals(
        ds,
        inflation_report=wrong_inf,
        budget_report=wrong_bud,
        financial_forecast_report=wrong_ff,
        horizon_cycles=4,
    )
    assert any("country-scoped inflation_report" in w for w in sg["warnings"])
    assert any("scope-filtered budget_report (target_cycle)" in w for w in sg["warnings"])
    assert any("mismatched horizon_cycles" in w for w in sg["warnings"])

    # Duplicate goal_id detected and flagged invalid; F5/F8/F10 all deduplicate consistently (first-wins: 100 + 400 = 500.00!)
    assert sg["allocation_valid"] is False
    assert any(iss["reason"] == "duplicate_goal_id" and iss["goal_id"] == "dup_g" for iss in sg["goal_validation_issues"])
    assert sg["currencies"]["SAR"]["allocation_integrity"]["valid"] is False
    assert sg["currencies"]["SAR"]["allocation_integrity"]["total_allocated_to_goals"] == "500.00"
    assert len(sg["currencies"]["SAR"]["goals"]) == 2  # duplicate excluded from pool!
    bud_dup = recommend_budgets(ds, currency="SAR")
    ff_dup = forecast_financial_position(ds, currency="SAR")
    assert bud_dup["currencies"]["SAR"]["funding"]["existing_savings_allocations_earmarked"] == "500.00"
    assert ff_dup["currencies"]["SAR"]["starting_position"]["allocated_savings_earmarked"] == "500.00"

    # Negative signed spendable cash (held 500 > cash 300 -> signed -200.00, available 0.00)
    myr_ai = sg["currencies"]["MYR"]["allocation_integrity"]
    assert myr_ai["available_spendable_balance"] == "0.00"
    assert myr_ai["signed_spendable_balance"] == "-200.00"

    # due_today_unfunded (dup_g has target_date == as_of_date 2027-02-05)
    sar_goals = {g["goal_id"]: g for g in sg["currencies"]["SAR"]["goals"]}
    assert sar_goals["dup_g"]["deadline_status"] == "due_today_unfunded"
    assert sar_goals["dup_g"]["deadline_shortfall"] == "400.00"
    assert sar_goals["dup_g"]["on_track_for_target_date"] is False

    # Funded under approved target, reopened by repricing with deadline before next cycle (2027-02-15 < ~2027-03-01)
    rr = sar_goals["reopened_repr"]
    assert rr["remaining_amount"] == "0.00"
    assert rr["remaining_amount_if_repriced"] == "300.00"
    assert rr["deadline_shortfall"] == "0.00"
    assert rr["deadline_shortfall_if_repriced"] == "300.00"

    # Conservative-only shortfall (uncertain receivable covers expected, fails in conservative!) triggers forecast_shortfall_warning!
    reimb_ob = ObligationRecord("OB-UNC-SF", "receivable_shared", "Bob", "SAR", Decimal("2000.00"), due_date="2027-02-10")
    ds_cons_sf = build_dataset_from_records(
        project_root=tmp_path,
        accounts=[acc_sar],
        entries=[
            _tx("TX-S1", acc_sar, "income_regular_allowance", date(2027, 1, 1), "Cycle 1", "500.00", flow="incoming", cat="Income", sub="Regular Allowance", bal_before="0.00", bal_after="500.00", country="Saudi Arabia"),
            _tx("TX-S-REIMB", acc_sar, "shared_payment_i_paid", date(2027, 1, 20), "Cycle 1", "400.00", flow="outgoing", bal_before="500.00", bal_after="100.00", country="Saudi Arabia", obligations=[reimb_ob]),
        ],
        config={
            "future_commitments": [{"commitment_id": "cm1", "name": "Big Bill", "currency": "SAR", "amount": "800.00", "expected_date": "2027-02-15", "confirmed": True}],
            "savings_goals": [{"goal_id": "g_sf", "name": "SF Goal", "currency": "SAR", "confirmed_on": "2027-01-01", "target_amount": "300.00", "allocated_amount": "0.00"}],
        },
        as_of_date=date(2027, 2, 1),
    )
    ff_sf = forecast_financial_position(ds_cons_sf, currency="SAR", horizon_cycles=2)
    assert ff_sf["currencies"]["SAR"]["scenarios"]["expected"]["shortfall_date"] is None
    assert ff_sf["currencies"]["SAR"]["advisory_savings_schedule"]["conservative_shortfall_date"] is not None
    sg_sf = analyze_savings_goals(ds_cons_sf, financial_forecast_report=ff_sf, currency="SAR", horizon_cycles=2)
    assert sg_sf["currencies"]["SAR"]["contribution_capacity"]["forecast_shortfall_warning"] is True
    assert sg_sf["currencies"]["SAR"]["goals"][0]["forecast_shortfall_warning"] is True


# ---------------------------------------------------------------------------
# 12. HTML/Excel display precedence (unknown balance, paused, no feasible contrib, closed goals)
# ---------------------------------------------------------------------------


def test_f10_12_html_excel_display_precedence_and_closed_goals_rendering(tmp_path: Path) -> None:
    acc_pkr = _acc("A007", "Physical Cash PKR", "PKR", account_type="Physical Cash", opening_date="2027-01-01")
    acc_myr = _acc("A006", "Maybank MYR", "MYR", opening_date="2027-01-01")
    # MYR has tiny cash (RM 50) and high spending (RM 900/cycle vs RM 500 allowance) -> zero feasible capacity!
    entries = [
        _tx("TX-M1", acc_myr, "income_regular_allowance", date(2027, 1, 1), "Cycle 1", "500.00", flow="incoming", cat="Income", sub="Regular Allowance", bal_before="500.00", bal_after="1000.00", country="Malaysia"),
        _tx("TX-M2", acc_myr, "purchase", date(2027, 1, 15), "Cycle 1", "900.00", flow="outgoing", bal_before="1000.00", bal_after="100.00", country="Malaysia"),
        _tx("TX-M3", acc_myr, "income_regular_allowance", date(2027, 1, 31), "Cycle 2", "500.00", flow="incoming", cat="Income", sub="Regular Allowance", bal_before="100.00", bal_after="600.00", country="Malaysia"),
        _tx("TX-M4", acc_myr, "purchase", date(2027, 2, 10), "Cycle 2", "550.00", flow="outgoing", bal_before="600.00", bal_after="50.00", country="Malaysia"),
    ]
    ds = build_dataset_from_records(
        project_root=tmp_path,
        accounts=[acc_pkr, acc_myr],
        entries=entries,
        account_balances={"A007": None, "A006": Decimal("50.00")},
        config={
            "savings_goals": [
                # PKR unknown starting balance with FAR deadline (> horizon_end) MUST stay unknown_starting_balance!
                {"goal_id": "pkr_unk", "name": "PKR Unknown Goal", "currency": "PKR", "confirmed_on": "2027-01-01", "target_amount": "1000.00", "allocated_amount": "0.00", "target_date": "2030-01-01"},
                # MYR paused goal with far deadline
                {"goal_id": "myr_paused", "name": "MYR Paused Goal", "currency": "MYR", "confirmed_on": "2027-01-01", "status": "paused", "paused_on": "2027-02-01", "target_amount": "5000.00", "allocated_amount": "20.00", "target_date": "2030-01-01"},
                # MYR active goal with 0 feasible contribution in horizon
                {"goal_id": "myr_nofeas", "name": "MYR Zero Capacity Goal", "currency": "MYR", "confirmed_on": "2027-01-01", "target_amount": "500.00", "allocated_amount": "0.00", "planned_cycle_contribution": "100.00"},
                # MYR closed completed goal with verified completion date
                {"goal_id": "myr_done", "name": "MYR Completed Closed", "currency": "MYR", "confirmed_on": "2027-01-01", "status": "completed", "completed_on": "2027-01-20", "target_amount": "200.00", "allocated_amount": "0.00"},
                # MYR closed cancelled goal
                {"goal_id": "myr_canc", "name": "MYR Cancelled Closed", "currency": "MYR", "confirmed_on": "2027-01-01", "status": "cancelled", "cancelled_on": "2027-01-25", "target_amount": "300.00", "allocated_amount": "0.00"},
            ]
        },
        as_of_date=date(2027, 2, 15),
    )

    full = generate_full_intelligence_report(ds, horizon_cycles=3)
    sg = full["features"]["10_savings_goals"]

    pkr_g = sg["currencies"]["PKR"]["goals"][0]
    assert pkr_g["projection_status"] == "unknown_starting_balance"
    assert pkr_g["exceeds_forecast_horizon"] is False
    assert pkr_g["deadline_status"] == "unknown_starting_balance"
    assert "unverified" in (pkr_g["horizon_limit_disclosure"] or "").lower()

    myr_goals = {g["goal_id"]: g for g in sg["currencies"]["MYR"]["goals"]}
    assert myr_goals["myr_paused"]["projection_status"] == "paused"
    assert myr_goals["myr_paused"]["exceeds_forecast_horizon"] is False
    assert myr_goals["myr_nofeas"]["projection_status"] == "no_feasible_contribution_in_horizon"
    assert len(sg["currencies"]["MYR"]["closed_goals"]) == 2

    bundle = export_full_report_bundle(full, tmp_path / "out_disp")
    html_text = Path(bundle["html_path"]).read_text(encoding="utf-8")
    assert "Unknown (balance unverified)" in html_text
    assert "No Feasible Contrib." in html_text
    assert "MYR Paused Goal" in html_text and "Paused" in html_text
    assert "MYR Completed Closed" in html_text and "2027-01-20" in html_text
    assert "MYR Cancelled Closed" in html_text

    wb = openpyxl.load_workbook(bundle["xlsx_path"], data_only=False)
    try:
        ws = wb["10 Savings Goals"]
        rows = [list(r) for r in ws.iter_rows(values_only=True)]
        assert next(r for r in rows if r[0] == "PKR Unknown Goal")[6] == "Unknown (balance unverified)"
        assert next(r for r in rows if r[0] == "MYR Paused Goal")[6] == "Paused"
        assert next(r for r in rows if r[0] == "MYR Zero Capacity Goal")[6] == "No Feasible Contrib."
        assert next(r for r in rows if r[0] == "MYR Completed Closed")[3] == "2027-01-20"
        assert next(r for r in rows if r[0] == "MYR Cancelled Closed")[1] == "cancelled"
    finally:
        wb.close()

