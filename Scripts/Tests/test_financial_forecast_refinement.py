from __future__ import annotations

import ast
import copy
import json
import sys
from datetime import date, datetime, time
from decimal import Decimal
from pathlib import Path
from typing import Any, Dict, List, Optional

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))

import openpyxl
import pytest

import Transaction as tx_cli
from accounting_core.intelligence.actual_forecast_primitives import (
    CashFlowEvent,
    DailyBalancePoint,
    TrackingBudgetPeriod,
    calculate_lowest_balance,
    project_dated_cashflow,
    project_tracking_budget_forecast,
)
from accounting_core.intelligence.budgeting import forecast_financial_position
from accounting_core.intelligence.dataset import IntelligenceDataset, TxEntry
from accounting_core.intelligence.reporting import (
    export_full_report_bundle,
    generate_full_intelligence_report,
)
from accounting_core.intelligence.spending import forecast_spending
from accounting_core.intelligence.subscriptions import analyze_subscriptions
from accounting_core.intelligence.travel_analysis import analyze_travel_expenditure
from accounting_core.models import (
    AccountRecord,
    DueDateAmendmentRecord,
    ObligationRecord,
    SettlementPaymentRecord,
    TransactionRecord,
)


# ---------------------------------------------------------------------------
# Minimal synthetic dataset builder for independently hand-calculated tests
# ---------------------------------------------------------------------------

def _acct(
    aid: str,
    ccy: str,
    *,
    account_type: str = "Bank",
    status: str = "Active",
    display_name: Optional[str] = None,
    opening_date: str = "2026-12-21",
    closing_date: Optional[str] = None,
) -> AccountRecord:
    return AccountRecord(
        account_id=aid,
        institution="TestBank" if account_type != "Physical Cash" else "Physical Cash",
        account_name=aid,
        display_name=display_name or aid,
        currency=ccy,
        account_type=account_type,
        status=status,
        date_added="2026-12-21",
        actual_opening_date=opening_date,
        closing_date=closing_date,
        relative_folder=f"Accounts/{aid}",
    )


def _entry(
    acc: AccountRecord,
    tx_id: str,
    local_date: date,
    tx_type: str,
    amount: str,
    *,
    balance_before: str = "0.00",
    balance_after: str = "0.00",
    income_cycle: str = "2027-01",
    category: str = "Food",
    merchant: str = "Merchant",
    country: str = "Malaysia",
    flow: str = "outgoing",
    obligations: Optional[List[ObligationRecord]] = None,
    related_ids: Optional[List[str]] = None,
) -> TxEntry:
    tx = TransactionRecord(
        transaction_id=tx_id,
        account_id=acc.account_id,
        account_display_name=acc.display_name,
        currency=acc.currency,
        transaction_type=tx_type,
        title=merchant,
        summary_description=merchant,
        primary_category=category,
        primary_subcategory="General",
        local_date=local_date,
        local_time=time(12, 0, 0),
        country=country,
        income_cycle=income_cycle,
        items=[],
        verified_total=Decimal(amount),
        balance_before=Decimal(balance_before),
        balance_after=Decimal(balance_after),
        merchant=merchant,
        flow_direction=flow,
        obligations=obligations or [],
        related_transaction_ids=related_ids or [],
    )
    return TxEntry(tx=tx, account=acc, year=local_date.year, workbook_rel=f"{acc.relative_folder}/{local_date.year}/{local_date.year}.xlsx")


def _ds(
    *,
    as_of: date,
    accounts: List[AccountRecord],
    entries: List[TxEntry],
    balances: Dict[str, Optional[Decimal]],
    config: Optional[Dict[str, Any]] = None,
    travel_timeline: Optional[Dict[str, Any]] = None,
) -> IntelligenceDataset:
    ordered = sorted(entries, key=lambda e: (e.tx.local_date, e.tx.local_time, e.tx.transaction_id))
    return IntelligenceDataset(
        project_root=Path("."),
        as_of_date=as_of,
        accounts=accounts,
        accounts_by_id={a.account_id: a for a in accounts},
        canonical_entries=ordered,
        historical_entries=[],
        account_balances=balances,
        refunds_by_original_tx={},
        unlinked_refunds=[],
        config=config or {},
        travel_timeline=travel_timeline or {},
    )


def _ob(
    oid: str,
    otype: str,
    ccy: str,
    orig: str,
    *,
    counterparty: str = "Friend A",
    due_date: Optional[str] = None,
    due_date_history: Optional[List[DueDateAmendmentRecord]] = None,
    settlements: Optional[List[SettlementPaymentRecord]] = None,
    forfeited: str = "0.00",
    written_off: str = "0.00",
    status: str = "UNRESOLVED",
) -> ObligationRecord:
    return ObligationRecord(
        obligation_id=oid,
        obligation_type=otype,
        counterparty=counterparty,
        currency=ccy,
        original_amount=Decimal(orig),
        status=status,
        settlements=settlements or [],
        forfeited_amount=Decimal(forfeited),
        written_off_amount=Decimal(written_off),
        due_date=due_date,
        due_date_history=due_date_history or [],
    )


# ---------------------------------------------------------------------------
# 1. Actual Budget adapted primitives (independently hand-calculated)
# ---------------------------------------------------------------------------

def test_actual_budget_adapted_primitives_exact_decimal_and_intraday_ordering() -> None:
    # calculate_lowest_balance tie-breaks to earliest date
    lo = calculate_lowest_balance(
        [
            DailyBalancePoint(date(2027, 1, 1), Decimal("50.00"), Decimal("0.00"), Decimal("0.00"), Decimal("0.00"), Decimal("50.00"), Decimal("50.00"), ()),
            DailyBalancePoint(date(2027, 1, 2), Decimal("50.00"), Decimal("0.00"), Decimal("40.00"), Decimal("-40.00"), Decimal("10.00"), Decimal("10.00"), ()),
            DailyBalancePoint(date(2027, 1, 3), Decimal("10.00"), Decimal("0.00"), Decimal("0.00"), Decimal("0.00"), Decimal("10.00"), Decimal("10.00"), ()),
        ],
        fallback_date=date(2027, 1, 1),
        fallback_balance=Decimal("50.00"),
    )
    assert lo.balance == Decimal("10.00")
    assert lo.low_date == date(2027, 1, 2)

    # project_dated_cashflow: unrounded daily variable accumulation + conservative intraday ordering
    # Opening 100.00; 3 days at 10.0033/day -> exact cumulative round(30.0099) == 30.01 (NOT 3 * 10.00 = 30.00!)
    # Day 2 has outflow -150.00 AND inflow +200.00:
    #   End Day 1: 100.00 - 10.00 = 90.00
    #   Day 2 intraday (outflows first): 90.00 - 150.00 - 10.01 = -70.01 (< 0!)
    #   Day 2 end of day: 90.00 - 150.00 - 10.01 + 200.00 = 129.99
    #   Day 3 end of day: 129.99 - 10.00 = 119.99 (total var = 10.00 + 10.01 + 10.00 = 30.01)
    res = project_dated_cashflow(
        starting_balance=Decimal("100.00"),
        start_date=date(2027, 2, 1),
        end_date=date(2027, 2, 3),
        events=[
            CashFlowEvent(date(2027, 2, 2), Decimal("-150.00"), "MYR", "essential_commitment", "Rent", "test"),
            CashFlowEvent(date(2027, 2, 2), Decimal("200.00"), "MYR", "regular_allowance", "Allowance", "test"),
        ],
        daily_variable_by_day=lambda d: (Decimal("10.0033"), "variable_spending", "test"),
        currency="MYR",
    )
    assert res.ending_balance == Decimal("119.99")
    assert res.first_shortfall_date is None
    assert res.first_intraday_shortfall_date == date(2027, 2, 2)
    assert res.lowest_intraday.balance == Decimal("-70.01")
    assert res.lowest_intraday.low_date == date(2027, 2, 2)
    assert res.max_intraday_shortfall == Decimal("70.01")

    # project_tracking_budget_forecast mirrors forecast-tracking-budget.ts
    pts, tb_lo = project_tracking_budget_forecast(
        starting_balance=Decimal("500.00"),
        start_date=date(2027, 1, 31),
        periods=[
            TrackingBudgetPeriod("Feb", date(2027, 2, 28), Decimal("300.00"), Decimal("900.00")),  # 500 - 600 = -100
            TrackingBudgetPeriod("Mar", date(2027, 3, 31), Decimal("800.00"), Decimal("400.00")),  # -100 + 400 = +300
        ],
    )
    assert [p[2] for p in pts] == [Decimal("-100.00"), Decimal("300.00")]
    assert tb_lo.balance == Decimal("-100.00")
    assert tb_lo.low_date == date(2027, 2, 28)


# ---------------------------------------------------------------------------
# 2. Starting liquidity reconciliation, held funds, unknown balances & read-only
# ---------------------------------------------------------------------------

def test_starting_liquidity_reconciliation_held_funds_and_no_double_subtraction() -> None:
    bank = _acct("MYR_BANK", "MYR", account_type="Bank")
    cash = _acct("MYR_CASH", "MYR", account_type="Physical Cash")
    closed = _acct("MYR_CLOSED", "MYR", account_type="Bank", status="Closed")

    ob_adv = _ob("OB-ADV", "advance_held", "MYR", "150.00", counterparty="Ali", due_date="2027-02-10")
    ob_rdep = _ob("OB-RDEP", "deposit_repayable", "MYR", "100.00", counterparty="Tenant", due_date="2027-02-15")
    ob_pdep = _ob("OB-PDEP", "deposit_recoverable", "MYR", "400.00", counterparty="Landlord", due_date=None)
    ob_recv = _ob("OB-RECV", "receivable_shared", "MYR", "200.00", counterparty="Bilal", due_date=None)
    ob_pay = _ob("OB-PAY", "payable_shared", "MYR", "120.00", counterparty="Omar", due_date="2027-02-20")

    entries = [
        _entry(bank, "TX-1", date(2027, 1, 1), "shared_payment_advance_received", "150.00", balance_after="1000.00", flow="incoming", obligations=[ob_adv, ob_rdep, ob_pdep, ob_recv, ob_pay]),
        _entry(cash, "TX-2", date(2027, 1, 2), "income_regular_allowance", "250.00", balance_after="250.00", flow="incoming"),
    ]
    ds = _ds(
        as_of=date(2027, 1, 31),
        accounts=[bank, cash, closed],
        entries=entries,
        balances={"MYR_BANK": Decimal("1000.00"), "MYR_CASH": Decimal("250.00"), "MYR_CLOSED": Decimal("999.00")},
        config={
            "savings_goals": [
                {"goal_id": "g_emg", "name": "Emergency", "currency": "MYR", "target_amount": "1000.00", "allocated_amount": "300.00", "planned_cycle_contribution": "0.00", "priority": 1},
            ],
        },
    )

    rep = forecast_financial_position(ds, horizon_cycles=1)
    myr = rep["currencies"]["MYR"]
    sp = myr["starting_position"]

    # Independently hand-calculated reconciliation
    assert sp["total_active_cash_balance"] == "1250.00"  # 1000 + 250 (closed 999 excluded)
    assert sp["physical_cash_balance"] == "250.00"
    assert sp["bank_and_ewallet_balance"] == "1000.00"
    assert sp["held_advances_for_others"] == "150.00"
    assert sp["received_refundable_deposits"] == "100.00"
    assert sp["held_funds_for_others_excluded"] == "250.00"
    assert sp["starting_spendable_balance"] == "1000.00"  # 1250 - 250
    assert sp["allocated_savings_earmarked"] == "300.00"
    assert sp["unallocated_spendable_liquidity"] == "700.00"  # 1000 - 300 (receivables 600 NOT added!)
    assert sp["refundable_deposits_paid_to_others"] == "400.00"
    assert sp["outstanding_receivables_non_deposit"] == "200.00"
    assert sp["outstanding_payables_total"] == "120.00"

    # Held funds due inside horizon (150 + 100) MUST NOT be subtracted a second time; only payable 120 reduces cash:
    # 700.00 - 120.00 = 580.00
    exp = myr["scenarios"]["expected"]
    assert exp["final_projected_unallocated_liquidity"] == "580.00"
    assert exp["final_projected_earmarked_savings"] == "300.00"
    assert exp["final_projected_spendable_cash"] == "880.00"
    assert myr["reconciliation"]["all_invariants_reconciled"] is True


def test_unknown_and_partial_unknown_account_balances_never_coerced_to_zero() -> None:
    pkr_unk = _acct("PKR_UNK", "PKR")
    myr_known = _acct("MYR_K", "MYR")
    myr_unk = _acct("MYR_U", "MYR")
    ds = _ds(
        as_of=date(2027, 1, 31),
        accounts=[pkr_unk, myr_known, myr_unk],
        entries=[_entry(myr_known, "TX-1", date(2027, 1, 10), "income_regular_allowance", "500.00", balance_after="500.00", flow="incoming")],
        balances={"PKR_UNK": None, "MYR_K": Decimal("500.00"), "MYR_U": None},
    )

    rep_pkr = forecast_financial_position(ds, currency="PKR", horizon_cycles=1)
    pkr = rep_pkr["currencies"]["PKR"]
    assert pkr["status"] == "unknown_starting_balance"
    assert pkr["starting_position"]["balances_known"] is False
    assert pkr["starting_position"]["total_active_cash_balance"] is None
    assert pkr["starting_position"]["starting_spendable_balance"] is None
    assert pkr["starting_position"]["unallocated_spendable_liquidity"] is None
    assert pkr["scenarios"] == {}

    rep_myr = forecast_financial_position(ds, currency="MYR", horizon_cycles=1)
    myr = rep_myr["currencies"]["MYR"]
    assert myr["status"] == "ok"
    assert myr["starting_position"]["balances_known"] is True
    assert myr["starting_position"]["all_active_balances_known"] is False
    assert myr["starting_position"]["total_active_cash_balance"] == "500.00"
    assert [a["account_id"] for a in myr["starting_position"]["unknown_balance_accounts"]] == ["MYR_U"]
    assert any("unknown/uninitialized" in n.lower() for n in myr["assumptions"]["uncertainty_notes"])


def test_read_only_guarantee_zero_obligation_mutation_and_static_ast_audit() -> None:
    bank = _acct("MYR_B", "MYR")
    # Deliberately stale in-memory status/remaining_amount — forecast & held_funds MUST NOT mutate them!
    stale_ob = _ob(
        "OB-STALE", "advance_held", "MYR", "200.00",
        settlements=[SettlementPaymentRecord("TX-S1", Decimal("50.00"), "2027-01-10", "10:00:00", "Malaysia")],
        status="UNRESOLVED",
    )
    before_ob = copy.deepcopy(stale_ob)
    cfg = {"savings_goals": [{"goal_id": "g1", "name": "Laptop", "currency": "MYR", "target_amount": "500.00", "allocated_amount": "100.00", "planned_cycle_contribution": "100.00"}]}
    before_cfg = copy.deepcopy(cfg)

    ds = _ds(
        as_of=date(2027, 1, 31),
        accounts=[bank],
        entries=[_entry(bank, "TX-1", date(2027, 1, 1), "shared_payment_advance_received", "200.00", balance_after="500.00", flow="incoming", obligations=[stale_ob])],
        balances={"MYR_B": Decimal("500.00")},
        config=cfg,
    )
    held = ds.held_funds_by_currency()
    assert held["MYR"] == Decimal("150.00")  # 200 - 50 evaluated read-only
    rep = forecast_financial_position(ds, horizon_cycles=2)
    assert rep["currencies"]["MYR"]["starting_position"]["held_funds_for_others_excluded"] == "150.00"
    assert stale_ob == before_ob  # Zero mutation of ObligationRecord!
    assert ds.config == before_cfg  # Zero mutation of savings goals config!

    # Static AST audit: zero float(), zero refresh_status(), zero workbook writes in Feature 8 core modules
    intel_dir = Path("Scripts/accounting_core/intelligence")
    for fname in ("actual_forecast_primitives.py", "budgeting.py", "dataset.py"):
        tree = ast.parse((intel_dir / fname).read_text(encoding="utf-8"))
        for node in ast.walk(tree):
            if isinstance(node, ast.Call):
                if isinstance(node.func, ast.Name) and node.func.id == "float":
                    raise AssertionError(f"Disallowed float() in {fname}:{node.lineno}")
                if isinstance(node.func, ast.Attribute) and node.func.attr in ("refresh_status", "save"):
                    raise AssertionError(f"Disallowed mutating call .{node.func.attr}() in {fname}:{node.lineno}")


# ---------------------------------------------------------------------------
# 3. Remaining current cycle, income intelligence, delayed income & same-day risk
# ---------------------------------------------------------------------------

def test_dated_projection_starts_from_remaining_current_cycle_and_never_reprojects_as_of() -> None:
    bank = _acct("MYR_B", "MYR")
    entries = [
        _entry(bank, "TX-1", date(2027, 1, 1), "income_regular_allowance", "1000.00", balance_after="1000.00", income_cycle="2027-01", flow="incoming"),
        _entry(bank, "TX-2", date(2027, 1, 15), "purchase_regular", "310.00", balance_after="690.00", income_cycle="2027-01"),
        _entry(bank, "TX-3", date(2027, 2, 1), "income_regular_allowance", "1000.00", balance_after="1690.00", income_cycle="2027-02", flow="incoming"),
        _entry(bank, "TX-4", date(2027, 2, 18), "purchase_regular", "180.00", balance_after="1510.00", income_cycle="2027-02"),
    ]
    ds = _ds(
        as_of=date(2027, 2, 18),
        accounts=[bank],
        entries=entries,
        balances={"MYR_B": Decimal("1510.00")},
        config={
            "income_cycles": [
                {"income_cycle": "2027-01", "start_date": "2027-01-01", "end_date": "2027-01-31", "is_complete": True},
                {"income_cycle": "2027-02", "start_date": "2027-02-01", "end_date": "2027-02-28"},
            ],
            "future_commitments": [
                {"name": "Already Happened Cutoff Day", "currency": "MYR", "amount": "500.00", "expected_date": "2027-02-18"},
                {"name": "Upcoming Rent", "currency": "MYR", "amount": "200.00", "expected_date": "2027-02-25", "category": "Rent"},
            ],
        },
    )
    rep = forecast_financial_position(ds, horizon_cycles=1)
    myr = rep["currencies"]["MYR"]
    proj = myr["scenarios"]["expected"]["projection"]

    assert proj[0]["date"] == "2027-02-18"
    assert proj[0]["ending_balance"] == "1510.00"
    # Cycle 1 is remaining 10 days of 2027-02 (Feb 19..Feb 28), confirmed boundary!
    assert proj[1]["is_current_cycle_remainder"] is True
    assert proj[1]["start_date"] == "2027-02-19"
    assert proj[1]["date"] == "2027-02-28"
    assert proj[1]["boundary_is_confirmed"] is True
    assert proj[1]["expected_income"] == "0.00"  # 2027-02 allowance already received on Feb 1
    assert proj[1]["known_commitments"] == "200.00"  # Feb 18 commitment NOT re-projected!
    # Cycle 2 is Projected Cycle +1 (starts Mar 1, estimated boundary)
    assert proj[2]["start_date"] == "2027-03-01"
    assert proj[2]["boundary_is_confirmed"] is False
    assert proj[2]["expected_income"] == "1000.00"


def test_income_intelligence_all_8_inflow_buckets_step_change_partial_and_unknown() -> None:
    bank = _acct("MYR_B", "MYR")
    sar_b = _acct("SAR_B", "SAR")
    # 4 completed cycles: 2027-01 (200+300=500 multiple!), 2027-02 (500), 2027-03 (800), 2027-04 (800) -> step change to 800!
    # Active cycle 2027-05 has partial allowance 300 (< 95% of 800) + non-recurring inflows of every bucket
    entries = [
        _entry(bank, "T1a", date(2027, 1, 1), "income_regular_allowance", "200.00", balance_after="200.00", income_cycle="2027-01", flow="incoming"),
        _entry(bank, "T1b", date(2027, 1, 15), "income_regular_allowance", "300.00", balance_after="500.00", income_cycle="2027-01", flow="incoming"),
        _entry(bank, "T2", date(2027, 2, 1), "income_regular_allowance", "500.00", balance_after="1000.00", income_cycle="2027-02", flow="incoming"),
        _entry(bank, "T3", date(2027, 3, 1), "income_regular_allowance", "800.00", balance_after="1800.00", income_cycle="2027-03", flow="incoming"),
        _entry(bank, "T4", date(2027, 4, 1), "income_regular_allowance", "800.00", balance_after="2600.00", income_cycle="2027-04", flow="incoming"),
        _entry(bank, "T5_reg", date(2027, 5, 1), "income_regular_allowance", "300.00", balance_after="2900.00", income_cycle="2027-05", flow="incoming"),
        _entry(bank, "T5_add", date(2027, 5, 2), "income_additional_allowance", "400.00", balance_after="3300.00", income_cycle="2027-05", flow="incoming"),
        _entry(bank, "T5_gft", date(2027, 5, 3), "gift_monetary_received", "150.00", balance_after="3450.00", income_cycle="2027-05", flow="incoming"),
        _entry(bank, "T5_rmb", date(2027, 5, 4), "shared_payment_reimbursement", "75.00", balance_after="3525.00", income_cycle="2027-05", flow="incoming"),
        _entry(bank, "T5_ln", date(2027, 5, 5), "loan_borrowed", "250.00", balance_after="3775.00", income_cycle="2027-05", flow="incoming"),
        _entry(bank, "T5_trf", date(2027, 5, 6), "internal_transfer", "100.00", balance_after="3875.00", income_cycle="2027-05", flow="incoming"),
        _entry(bank, "T5_ref", date(2027, 5, 7), "refund_full", "30.00", balance_after="3905.00", income_cycle="2027-05", flow="incoming"),
        _entry(bank, "T5_hld", date(2027, 5, 8), "deposit_received", "60.00", balance_after="3965.00", income_cycle="2027-05", flow="incoming"),
        # SAR has ONLY a gift received (NO regular allowance history!) -> must remain unknown!
        _entry(sar_b, "S1", date(2027, 5, 1), "gift_monetary_received", "900.00", balance_after="900.00", income_cycle="2027-05", flow="incoming"),
    ]
    ds = _ds(
        as_of=date(2027, 5, 15),
        accounts=[bank, sar_b],
        entries=entries,
        balances={"MYR_B": Decimal("3965.00"), "SAR_B": Decimal("900.00")},
    )
    rep = forecast_financial_position(ds, horizon_cycles=2)

    mi = rep["currencies"]["MYR"]["income_intelligence"]
    assert mi["expected_regular_allowance_per_cycle"] == "800.00"
    assert mi["allowance_change_detected"] is True
    assert mi["previous_allowance_level"] == "500.00"
    assert mi["multi_allowance_completed_cycles"] == 1
    assert mi["current_cycle_partial_allowance_detected"] is True
    assert mi["historical_inflows_separated"] == {
        "regular_allowance": "2900.00",
        "additional_income": "400.00",
        "monetary_gifts": "150.00",
        "reimbursements": "75.00",
        "loans_received": "250.00",
        "internal_transfers": "100.00",
        "refunds": "30.00",
        "held_funds_received": "60.00",
    }

    si = rep["currencies"]["SAR"]["income_intelligence"]
    assert si["income_known"] is False
    assert si["expected_regular_allowance_per_cycle"] is None
    assert rep["currencies"]["SAR"]["scenarios"]["expected"]["projection"][1]["expected_income"] == "0.00"


def test_delayed_income_crosses_cycle_boundary_and_beyond_horizon_and_same_day_risk() -> None:
    bank = _acct("MYR_B", "MYR")
    ds = _ds(
        as_of=date(2027, 1, 31),
        accounts=[bank],
        entries=[_entry(bank, "T1", date(2027, 1, 1), "income_regular_allowance", "1000.00", balance_after="50.00", income_cycle="2027-01", flow="incoming")],
        balances={"MYR_B": Decimal("50.00")},
        config={
            "income_cycles": [{"income_cycle": "2027-01", "start_date": "2027-01-01", "end_date": "2027-01-31", "is_complete": True}],
            "future_commitments": [{"name": "Rent", "currency": "MYR", "amount": "200.00", "expected_date": "2027-02-01", "category": "Rent"}],
        },
    )
    # No delay: Feb 1 has -200.00 rent AND +1000.00 allowance -> EOD +850.00 (no EOD shortfall),
    # BUT intraday outflows-before-inflows drops to 50 - 200 = -150.00!
    rep0 = forecast_financial_position(ds, horizon_cycles=2, expected_income_override={"MYR": "1000.00"})
    e0 = rep0["currencies"]["MYR"]["scenarios"]["expected"]
    assert e0["shortfall_date"] is None
    assert e0["has_same_day_ordering_shortfall_risk"] is True
    assert e0["first_intraday_shortfall_date"] == "2027-02-01"
    assert e0["intraday_lowest_balance"] == "-150.00"

    # Delay 35 days: Feb 1 allowance moves to Mar 8 (inside Cycle 2: Mar 3..Apr 1) — Cycle 1 gets 0.00 income!
    rep35 = forecast_financial_position(ds, horizon_cycles=2, delayed_income_days=35, expected_income_override={"MYR": "1000.00"})
    e35 = rep35["currencies"]["MYR"]["scenarios"]["expected"]
    assert e35["projection"][1]["expected_income"] == "0.00"
    assert e35["projection"][2]["expected_income"] == "1000.00"  # Mar 3 allowance moved to Apr 7 (> Apr 1 horizon)
    assert e35["shortfall_date"] == "2027-02-01"
    assert len(e35["income_delayed_beyond_horizon"]) == 1

    # Delay 70 days on 60-day horizon: BOTH allowances pushed beyond horizon -> 0.00 income in horizon!
    rep70 = forecast_financial_position(ds, horizon_cycles=2, delayed_income_days=70, expected_income_override={"MYR": "1000.00"})
    e70 = rep70["currencies"]["MYR"]["scenarios"]["expected"]
    assert e70["projection"][1]["expected_income"] == "0.00"
    assert e70["projection"][2]["expected_income"] == "0.00"
    assert len(e70["income_delayed_beyond_horizon"]) == 2


# ---------------------------------------------------------------------------
# 4. Exact floored runway, shortfall date, non-sustainability, zero vs insufficient
# ---------------------------------------------------------------------------

def test_exact_floored_runway_first_shortfall_and_zero_vs_insufficient_history() -> None:
    bank = _acct("MYR_B", "MYR")
    # 1 completed 30-day cycle spending exactly 900.00 -> daily_var_rate == 30.0000/day
    entries = [
        _entry(bank, "T1", date(2027, 1, 1), "income_regular_allowance", "1000.00", balance_after="1000.00", income_cycle="2027-01", flow="incoming"),
        _entry(bank, "T2", date(2027, 1, 10), "purchase_regular", "900.00", balance_after="100.00", income_cycle="2027-01"),
    ]
    base_cfg = {"income_cycles": [{"income_cycle": "2027-01", "start_date": "2027-01-01", "end_date": "2027-01-30", "is_complete": True}]}
    ds_100 = _ds(as_of=date(2027, 1, 30), accounts=[bank], entries=entries, balances={"MYR_B": Decimal("100.00")}, config=base_cfg)
    rep100 = forecast_financial_position(ds_100, horizon_cycles=1, expected_income_override={"MYR": "0.00"})
    exp100 = rep100["currencies"]["MYR"]["scenarios"]["expected"]
    # 100 / 30 = 3.333 -> Jan 31: 70, Feb 1: 40, Feb 2: 10, Feb 3: -20 -> shortfall Feb 3 (4d), floored runway == 3 days!
    assert exp100["shortfall_date"] == "2027-02-03"
    assert exp100["days_until_first_shortfall"] == 4
    assert exp100["runway_days_without_new_income"] == 3

    # Sub-day boundary: 25.00 / 30.00 = 0.833 -> MUST floor to 0 days (never round up to 1!)
    ds_25 = _ds(as_of=date(2027, 1, 30), accounts=[bank], entries=entries, balances={"MYR_B": Decimal("25.00")}, config=base_cfg)
    rep25 = forecast_financial_position(ds_25, horizon_cycles=1, expected_income_override={"MYR": "0.00"})
    assert rep25["currencies"]["MYR"]["scenarios"]["expected"]["runway_days_without_new_income"] == 0
    assert rep25["currencies"]["MYR"]["scenarios"]["expected"]["shortfall_date"] == "2027-01-31"

    # Surplus over finite horizon MUST NOT claim indefinite sustainability
    ds_rich = _ds(as_of=date(2027, 1, 30), accounts=[bank], entries=entries, balances={"MYR_B": Decimal("5000.00")}, config=base_cfg)
    rep_rich = forecast_financial_position(ds_rich, horizon_cycles=1)
    er = rep_rich["currencies"]["MYR"]["scenarios"]["expected"]
    assert er["shortfall_status"] == "no_shortfall_within_horizon"
    assert "does not guarantee indefinite sustainability" in er["horizon_statement"].lower()

    # Genuine zero expenditure vs insufficient spending history
    z_acc = _acct("SAR_Z", "SAR")
    u_acc = _acct("PKR_U", "PKR")
    ds_zu = _ds(
        as_of=date(2027, 2, 10),
        accounts=[z_acc, u_acc],
        entries=[
            _entry(z_acc, "Z1", date(2027, 1, 1), "income_regular_allowance", "500.00", balance_after="500.00", income_cycle="2027-01", flow="incoming"),
            _entry(z_acc, "Z2", date(2027, 2, 1), "income_regular_allowance", "500.00", balance_after="1000.00", income_cycle="2027-02", flow="incoming"),
        ],
        balances={"SAR_Z": Decimal("1000.00"), "PKR_U": Decimal("1000.00")},
    )
    rep_zu = forecast_financial_position(ds_zu, horizon_cycles=1)
    assert rep_zu["currencies"]["SAR"]["assumptions"]["spending_history_status"] == "verified_zero_spending"
    assert rep_zu["currencies"]["SAR"]["runway_summary"]["runway_basis_without_additional_income"] == "verified_zero_expenditure_no_burn"
    assert rep_zu["currencies"]["PKR"]["assumptions"]["spending_history_status"] == "insufficient_spending_history"
    assert rep_zu["currencies"]["PKR"]["runway_summary"]["runway_basis_without_additional_income"] == "insufficient_spending_history"


# ---------------------------------------------------------------------------
# 5. Recurring schedules, leap-year anchor, dedup, gross vs personal cash flow
# ---------------------------------------------------------------------------

def test_recurring_dedup_leap_year_and_gross_vs_personal_shared_cashflows() -> None:
    bank = _acct("MYR_B", "MYR")
    # Owner-paid shared subscription (gross 60.00, personal 30.00 via 30.00 receivable_shared) on 31st of Nov/Dec/Jan
    ob_sub_jan = _ob("OB-SJ", "subscription_shared", "MYR", "30.00", counterparty="Friend", due_date=None)
    ob_open = _ob("OB-OPEN", "payable_shared", "MYR", "70.00", counterparty="Vendor", due_date="2028-02-15")
    entries = [
        _entry(bank, "S-NOV", date(2027, 11, 30), "subscription_shared", "60.00", balance_after="940.00", income_cycle="2027-11", category="Subscriptions", merchant="FamilyCloud", obligations=[_ob("OB-SN", "subscription_shared", "MYR", "30.00", status="RESOLVED")]),
        _entry(bank, "S-DEC", date(2027, 12, 31), "subscription_shared", "60.00", balance_after="880.00", income_cycle="2027-12", category="Subscriptions", merchant="FamilyCloud", obligations=[_ob("OB-SD", "subscription_shared", "MYR", "30.00", status="RESOLVED")]),
        _entry(bank, "S-JAN", date(2028, 1, 31), "subscription_shared", "60.00", balance_after="820.00", income_cycle="2028-01", category="Subscriptions", merchant="FamilyCloud", obligations=[ob_sub_jan, ob_open]),
        _entry(bank, "PAID-CM", date(2028, 1, 20), "purchase_regular", "40.00", balance_after="1000.00", income_cycle="2028-01", merchant="AlreadyPaid"),
    ]
    ds = _ds(
        as_of=date(2028, 1, 31),
        accounts=[bank],
        entries=entries,
        balances={"MYR_B": Decimal("1000.00")},
        config={
            "income_cycles": [{"income_cycle": "2028-01", "start_date": "2028-01-01", "end_date": "2028-01-31", "is_complete": True}],
            "recurring_schedules": [
                # Shared recurring schedule: gross 100.00, personal 50.00 -> cash outflow MUST be -100.00!
                {"schedule_id": "rent_shared", "name": "Shared Rent", "currency": "MYR", "amount": "100.00", "reimbursable_amount": "50.00", "category": "Rent", "recurrence": {"frequency": "monthly", "start": "2028-01-31", "day_of_month": 31}},
                # Irregular confirmed schedule
                {"schedule_id": "exam_fee", "name": "Exam Fee", "currency": "MYR", "amount": "80.00", "irregular_dates": ["2028-02-12"]},
            ],
            "future_commitments": [
                # Shared purchase WITHOUT reimbursement date -> gross -100.00 on Feb 10, NO invented repayment!
                {"commitment_id": "cm_shared_no_date", "name": "Group Dinner", "currency": "MYR", "amount": "100.00", "reimbursable_amount": "50.00", "expected_date": "2028-02-10"},
                # Shared purchase WITH explicit reimbursement date -> gross -100.00 on Feb 11, +50.00 on Feb 20!
                {"commitment_id": "cm_shared_dated", "name": "Concert Tickets", "currency": "MYR", "amount": "100.00", "reimbursable_amount": "50.00", "expected_date": "2028-02-11", "expected_reimbursement_date": "2028-02-20"},
                # Duplicates / already paid / already tracked as obligation -> ALL skipped!
                {"name": "Already Paid", "currency": "MYR", "amount": "40.00", "expected_date": "2028-02-05", "paid_transaction_id": "PAID-CM"},
                {"name": "Dup Of Open Ob", "currency": "MYR", "amount": "70.00", "expected_date": "2028-02-15", "obligation_id": "OB-OPEN"},
            ],
        },
    )
    rep = forecast_financial_position(ds, horizon_cycles=1, horizon_days=30, expected_income_override={"MYR": "0.00"})
    myr = rep["currencies"]["MYR"]
    evs = myr["upcoming_events"]

    # Leap-year anchor clamping: 2028-01-31 monthly -> 2028-02-29!
    rent_evs = [e for e in evs if e["name"] == "Shared Rent"]
    assert len(rent_evs) == 1
    assert rent_evs[0]["date"] == "2028-02-29"
    assert rent_evs[0]["amount"] == "-100.00"  # GROSS cash outflow, NOT -50.00!
    assert rent_evs[0]["personal_amount"] == "50.00"

    sub_evs = [e for e in evs if e["classification"] == "subscription"]
    assert len(sub_evs) == 1
    assert sub_evs[0]["date"] == "2028-02-29"
    assert sub_evs[0]["amount"] == "-60.00"  # GROSS debit, NOT -30.00!
    assert sub_evs[0]["personal_amount"] == "30.00"

    dinner = [e for e in evs if e["name"] == "Group Dinner"][0]
    assert dinner["amount"] == "-100.00" and dinner["personal_amount"] == "50.00"
    assert not any("Group Dinner" in e["name"] and e["classification"] == "expected_reimbursement" for e in evs)
    assert len(myr["obligations_disclosure"]["unscheduled_shared_reimbursements"]) == 1

    concert_reimb = [e for e in evs if "Concert Tickets" in e["name"] and e["classification"] == "expected_reimbursement"]
    assert len(concert_reimb) == 1 and concert_reimb[0]["date"] == "2028-02-20" and concert_reimb[0]["amount"] == "50.00"

    assert any(e["name"] == "Exam Fee" and e["date"] == "2028-02-12" and e["amount"] == "-80.00" for e in evs)
    assert len(myr["deduplication_summary"]["skipped_or_paid_commitments"]) == 2


# ---------------------------------------------------------------------------
# 6. Debt & settlements, uncertain reimbursements, savings priority & guard
# ---------------------------------------------------------------------------

def test_debt_settlements_overdue_payables_uncertain_receipts_and_deferred_writeoff() -> None:
    """Verified origination due dates schedule as overdue/dated on historical as_of=2027-01-31,
    while legacy undated due dates (empty due_date_history) are NOT asserted overdue historically
    (Stage 3A reconciliation with Feature 9's evaluate_obligation_state_as_of).

    Historical note: prior to Stage 3A this test omitted `due_date_history` on OB-OVP/OB-OVR/OB-FREC
    and relied on Feature 8's legacy `ob.due_date` fallback even on historical as_of < dataset.as_of.
    That fallback leaked post-cutoff agreements into historical cash forecasts. Both verified dated
    agreements AND legacy undated uncertainty are now asserted explicitly below.
    """
    bank = _acct("MYR_B", "MYR")
    ob_overdue_pay = _ob(
        "OB-OVP", "loan_payable", "MYR", "100.00", counterparty="Lender", due_date="2027-01-10",
        due_date_history=[DueDateAmendmentRecord("2027-01-05", "2027-01-10")],
        settlements=[SettlementPaymentRecord("S1", Decimal("40.00"), "2027-01-15", "10:00:00", "Malaysia")],
    )  # 60.00 remaining overdue -> immediate on first forecast day 2027-02-01
    ob_overdue_rec = _ob(
        "OB-OVR", "receivable_shared", "MYR", "90.00", counterparty="LateFriend", due_date="2027-01-10",
        due_date_history=[DueDateAmendmentRecord("2027-01-05", "2027-01-10")],
    )
    ob_future_rec = _ob(
        "OB-FREC", "receivable_shared", "MYR", "200.00", counterparty="FriendB", due_date="2027-02-15",
        due_date_history=[DueDateAmendmentRecord("2027-01-05", "2027-02-15")],
    )
    ob_undated_pay = _ob("OB-UPAY", "payable_shared", "MYR", "45.00", counterparty="FriendC", due_date=None)
    ob_woff = _ob("OB-WOFF", "loan_receivable", "MYR", "100.00", counterparty="Forgiven", written_off="100.00", status="WRITTEN OFF")

    ds = _ds(
        as_of=date(2027, 2, 10),
        accounts=[bank],
        entries=[_entry(bank, "T1", date(2027, 1, 5), "income_regular_allowance", "500.00", balance_after="500.00", flow="incoming", obligations=[ob_overdue_pay, ob_overdue_rec, ob_future_rec, ob_undated_pay, ob_woff])],
        balances={"MYR_B": Decimal("500.00")},
    )
    # Historical as_of=2027-01-31 triggers deferred Feature 9 undated write-off disclosure!
    rep = forecast_financial_position(ds, as_of_date=date(2027, 1, 31), horizon_cycles=1, expected_income_override={"MYR": "0.00"})
    myr = rep["currencies"]["MYR"]
    # Expected (with uncertain receivable +200, overdue payable -60): 500 - 60 + 200 = 640.00
    assert myr["scenarios"]["expected"]["final_projected_balance"] == "640.00"
    # Conservative failed_reimbursement drops uncertain +200 -> 500 - 60 = 440.00
    assert myr["what_if_scenarios"]["failed_reimbursement"]["final_projected_balance"] == "440.00"
    assert len(myr["obligations_disclosure"]["overdue_payables_scheduled_immediately"]) == 1
    assert len(myr["obligations_disclosure"]["overdue_receivables_excluded_from_projection"]) == 1
    assert len(myr["obligations_disclosure"]["undated_payables"]) == 1
    assert len(myr["obligations_disclosure"]["historical_obligation_limitations"]) == 1

    # Legacy record WITHOUT due_date_history MUST NOT assert historical overdue/dated cashflow as of 2027-01-31
    ob_legacy = _ob("OB-LEG", "loan_payable", "MYR", "60.00", counterparty="LegacyLender", due_date="2027-01-10")
    ds_leg = _ds(
        as_of=date(2027, 2, 10),
        accounts=[bank],
        entries=[_entry(bank, "T1", date(2027, 1, 5), "income_regular_allowance", "500.00", balance_after="500.00", flow="incoming", obligations=[ob_legacy])],
        balances={"MYR_B": Decimal("500.00")},
    )
    rep_leg_hist = forecast_financial_position(ds_leg, as_of_date=date(2027, 1, 31), horizon_cycles=1, expected_income_override={"MYR": "0.00"})
    myr_lh = rep_leg_hist["currencies"]["MYR"]
    assert myr_lh["scenarios"]["expected"]["final_projected_balance"] == "500.00"
    assert myr_lh["obligations_disclosure"]["overdue_payables_scheduled_immediately"] == []
    assert myr_lh["obligations_disclosure"]["undated_payables"][0]["due_status"] == "due_date_unverified_historically"
    assert len(myr_lh["obligations_disclosure"]["historical_obligation_limitations"]) == 1
    # Current snapshot (as_of=2027-02-10 == ds.as_of_date) preserves valid current handling for legacy records!
    rep_leg_cur = forecast_financial_position(ds_leg, as_of_date=date(2027, 2, 10), horizon_cycles=1, expected_income_override={"MYR": "0.00"})
    assert rep_leg_cur["currencies"]["MYR"]["scenarios"]["expected"]["final_projected_balance"] == "440.00"


def test_savings_priority_target_cap_cancelled_skip_and_essential_shortfall_guard() -> None:
    bank = _acct("MYR_B", "MYR")
    entries = [_entry(bank, "T1", date(2027, 1, 1), "income_regular_allowance", "1000.00", balance_after="1000.00", income_cycle="2027-01", flow="incoming")]
    base_cfg = {"income_cycles": [{"income_cycle": "2027-01", "start_date": "2027-01-01", "end_date": "2027-01-30", "is_complete": True}]}

    # Case A: Target cap, priority ordering, cancelled skipped, fully funded skipped, non-double-counted capacity
    ds_cap = _ds(
        as_of=date(2027, 1, 30),
        accounts=[bank],
        entries=entries,
        balances={"MYR_B": Decimal("1000.00")},
        config={
            **base_cfg,
            "savings_goals": [
                {"goal_id": "g_p1", "name": "Emergency", "currency": "MYR", "target_amount": "500.00", "allocated_amount": "300.00", "planned_cycle_contribution": "150.00", "priority": 1},
                {"goal_id": "g_p2", "name": "Laptop", "currency": "MYR", "target_amount": "400.00", "allocated_amount": "0.00", "planned_cycle_contribution": "100.00", "priority": 2},
                {"goal_id": "g_full", "name": "Done", "currency": "MYR", "target_amount": "100.00", "allocated_amount": "100.00", "planned_cycle_contribution": "50.00", "priority": 1},
                {"goal_id": "g_canc", "name": "Cancelled", "currency": "MYR", "target_amount": "500.00", "allocated_amount": "50.00", "planned_cycle_contribution": "100.00", "status": "cancelled"},
            ],
        },
    )
    # Starting cash = 1000; active earmarked = 300 + 100 = 400 (cancelled 50 excluded!); starting unallocated = 600
    # Over 3 flat cycles with 0 income/0 spend:
    #   Total non-double-counted savings capacity == 600.00 (NOT 1800!)
    #   g_p1 remaining = 200 -> gets 150 (cyc 1) + 50 (cyc 2) + 0 (cyc 3) = 200.00 (capped at remaining!)
    #   g_p2 remaining = 400 -> gets 100 * 3 = 300.00
    #   g_full remaining = 0 -> gets 0.00
    #   Total allocated = 500.00; ending unallocated = 100.00; ending earmarked = 900.00; ending spendable = 1000.00
    rep_cap = forecast_financial_position(ds_cap, horizon_cycles=3, expected_income_override={"MYR": "0.00"})
    exp = rep_cap["currencies"]["MYR"]["scenarios"]["expected"]
    assert exp["projected_savings_contribution_capacity"] == "600.00"
    assert exp["total_advisory_savings_allocated"] == "500.00"
    assert exp["final_projected_unallocated_liquidity"] == "100.00"
    assert exp["final_projected_earmarked_savings"] == "900.00"
    assert exp["final_projected_spendable_cash"] == "1000.00"
    by_gid = {g["goal_id"]: g for g in exp["savings_goal_projections"]}
    assert set(by_gid) == {"g_p1", "g_p2", "g_full"}
    assert by_gid["g_p1"]["projected_contributions"] == "200.00"
    assert by_gid["g_p1"]["remaining_target_at_horizon_end"] == "0.00"
    assert by_gid["g_full"]["projected_contributions"] == "0.00"

    # Case B: Essential shortfall guard — Cycle 2 has 550.00 essential Rent payable, leaving only 50.00 safe headroom!
    ds_guard = _ds(
        as_of=date(2027, 1, 30),
        accounts=[bank],
        entries=entries,
        balances={"MYR_B": Decimal("600.00")},
        config={
            **base_cfg,
            "savings_goals": [{"goal_id": "g1", "name": "Trip", "currency": "MYR", "target_amount": "500.00", "allocated_amount": "0.00", "planned_cycle_contribution": "300.00", "priority": 1}],
            "future_commitments": [{"name": "Rent", "currency": "MYR", "amount": "550.00", "expected_date": "2027-03-10", "category": "Rent"}],
        },
    )
    rep_g = forecast_financial_position(ds_guard, horizon_cycles=2, expected_income_override={"MYR": "0.00"})
    eg = rep_g["currencies"]["MYR"]["scenarios"]["expected"]
    # Cycle 1 MUST NOT allocate 300.00 (which would cause a -250 essential shortfall on Mar 10); max safe is 50.00!
    assert eg["total_advisory_savings_allocated"] == "50.00"
    assert eg["shortfall_date"] is None
    assert eg["lowest_projected_balance"] == "0.00"


# ---------------------------------------------------------------------------
# 7. Inflation without double-counting, Geography (Feature 7) & Multi-Currency FX
# ---------------------------------------------------------------------------

def test_inflation_separation_category_scope_no_double_count_and_geography() -> None:
    bank = _acct("MYR_B", "MYR")
    # 1 completed 30-day cycle: 600 Food + 600 Shopping = 1200 -> 40.00/day (50% Food, 50% Shopping)
    entries = [
        _entry(bank, "T1", date(2027, 1, 1), "income_regular_allowance", "2000.00", balance_after="2000.00", income_cycle="2027-01", flow="incoming", country="Malaysia"),
        _entry(bank, "T2", date(2027, 1, 10), "purchase", "600.00", balance_after="1400.00", income_cycle="2027-01", category="Food", merchant="GroceryA", country="Malaysia"),
        _entry(bank, "T3", date(2027, 1, 20), "purchase", "600.00", balance_after="800.00", income_cycle="2027-01", category="Shopping", merchant="MallB", country="Malaysia"),
        # Verified 5-day stay in Bulgaria spending 500 MYR -> 100.00 MYR/day verified living cost
        _entry(bank, "T4", date(2027, 2, 2), "purchase", "500.00", balance_after="300.00", income_cycle="2027-02", category="Food", merchant="SofiaCafe", country="Bulgaria"),
    ]
    ds = _ds(
        as_of=date(2027, 2, 5),
        accounts=[bank],
        entries=entries,
        balances={"MYR_B": Decimal("5000.00")},
        config={"income_cycles": [{"income_cycle": "2027-01", "start_date": "2027-01-01", "end_date": "2027-01-30", "is_complete": True}, {"income_cycle": "2027-02", "start_date": "2027-01-31", "end_date": "2027-02-05", "is_complete": True}]},
        travel_timeline={"LocationPeriods": [{"Country": "Bulgaria", "From": "2027-02-01", "Until": "2027-02-05", "ConfirmedOn": "2027-01-25"}]},
    )

    # Historical observed inflation alone MUST NOT inflate future spending
    fake_inf = {"feature": "personal_inflation", "status": "ok", "as_of_date": "2027-02-05", "effective_comparison_cutoff": "2027-02-05", "markets": {"MYR (Malaysia)": {"currency": "MYR", "country": "Malaysia", "coverage": {"status": "ok"}, "fixed_basket": {"personal_inflation_pct": "15.00"}}}, "goal_repricing_impacts": []}
    rep_plain = forecast_financial_position(ds, inflation_report=fake_inf, horizon_cycles=2, expected_income_override={"MYR": "0.00"})
    rep_no_inf = forecast_financial_position(ds, horizon_cycles=2, expected_income_override={"MYR": "0.00"})
    assert rep_plain["currencies"]["MYR"]["scenarios"]["expected"]["final_projected_balance"] == rep_no_inf["currencies"]["MYR"]["scenarios"]["expected"]["final_projected_balance"]
    assert rep_plain["currencies"]["MYR"]["inflation_and_geography"]["observed_historical_inflation_pct"] == "15.00"

    # Category-scoped owner future inflation (Food only = 50% share) < currency-wide 20% inflation!
    rep_cat = forecast_financial_position(ds, horizon_cycles=3, expected_income_override={"MYR": "0.00"}, future_inflation_assumptions={"MYR": {"annual_pct": "20", "categories": ["Food"]}})
    rep_all = forecast_financial_position(ds, horizon_cycles=3, expected_income_override={"MYR": "0.00"}, future_inflation_assumptions={"MYR": "20"}, inflation_shock_pct="20")
    end_cat = Decimal(rep_cat["currencies"]["MYR"]["scenarios"]["expected"]["final_projected_balance"])
    end_all = Decimal(rep_all["currencies"]["MYR"]["scenarios"]["expected"]["final_projected_balance"])
    assert end_cat > end_all
    # No double-counting: inflation_shock_pct=20 on top of owner_future_inflation=20 produces IDENTICAL ending balance!
    assert rep_all["currencies"]["MYR"]["what_if_scenarios"]["inflation_shock"]["final_projected_balance"] == rep_all["currencies"]["MYR"]["scenarios"]["expected"]["final_projected_balance"]

    # Geography: Bulgaria daily living cost (100/day) applied ONLY when explicitly selected via scenario_country or confirmed future_location_schedule
    tr = analyze_travel_expenditure(ds, as_of_date=date(2027, 2, 5))
    rep_bg = forecast_financial_position(ds, travel_report=tr, horizon_cycles=1, horizon_days=10, expected_income_override={"MYR": "0.00"}, scenario_country="Bulgaria")
    # 10 days in Bulgaria @ 100.00/day = 1000.00 -> 5000.00 - 1000.00 = 4000.00
    assert rep_bg["currencies"]["MYR"]["scenarios"]["expected"]["final_projected_balance"] == "4000.00"


def test_multi_currency_isolation_and_optional_fx_consolidation() -> None:
    myr_a = _acct("MYR_B", "MYR")
    sar_a = _acct("SAR_B", "SAR")
    ds = _ds(
        as_of=date(2027, 1, 31),
        accounts=[myr_a, sar_a],
        entries=[
            _entry(myr_a, "M1", date(2027, 1, 1), "income_regular_allowance", "100.00", balance_after="100.00", flow="incoming"),
            _entry(sar_a, "S1", date(2027, 1, 1), "income_regular_allowance", "5000.00", balance_after="5000.00", flow="incoming"),
        ],
        balances={"MYR_B": Decimal("100.00"), "SAR_B": Decimal("5000.00")},
        config={"future_commitments": [{"name": "MYR Bill", "currency": "MYR", "amount": "300.00", "expected_date": "2027-02-10"}]},
    )
    # MYR shortfall (-200.00) MUST NOT be covered by SAR (+5000.00)!
    rep = forecast_financial_position(
        ds, horizon_cycles=1, expected_income_override={"MYR": "0.00", "SAR": "0.00"},
        consolidation_currency="MYR",
        fx_rates_override={"SAR->MYR": {"rate": "1.20", "as_of": "2027-01-31"}},
        fx_transfer_fee_pct="2",
    )
    assert rep["currencies"]["MYR"]["scenarios"]["expected"]["shortfall_date"] == "2027-02-10"
    assert rep["currencies"]["MYR"]["scenarios"]["expected"]["final_projected_balance"] == "-200.00"
    assert rep["currencies"]["SAR"]["scenarios"]["expected"]["final_projected_balance"] == "5000.00"
    # Optional consolidated FX view: MYR 100.00 + SAR 5000 * 1.20 * (1 - 0.02) = 100 + 5880 = 5980.00
    cv = rep["optional_consolidated_view"]
    assert cv["all_currencies_converted"] is True
    assert cv["consolidated_starting_unallocated"] == "5980.00"
    assert cv["consolidated_expected_ending_unallocated"] == "5680.00"  # -200 + 5880

    # Missing FX rate refuses automatic conversion
    rep_nofx = forecast_financial_position(ds, horizon_cycles=1, consolidation_currency="MYR")
    assert rep_nofx["optional_consolidated_view"]["all_currencies_converted"] is False
    assert rep_nofx["optional_consolidated_view"]["consolidated_starting_unallocated"] is None


# ---------------------------------------------------------------------------
# 8. Historical as_of_date isolation (all 8 vectors), report rejection, backtest & invalid inputs
# ---------------------------------------------------------------------------

def test_historical_as_of_isolation_report_rejection_and_backtesting() -> None:
    bank = _acct("MYR_B", "MYR")
    # 3 completed cycles (Jan, Feb, Mar) + future April records after cutoff 2027-03-31
    ob_loan = _ob(
        "OB-L", "payable_shared", "MYR", "100.00", counterparty="Friend", due_date="2027-04-05",
        settlements=[SettlementPaymentRecord("S-FUT", Decimal("100.00"), "2027-04-04", "10:00:00", "Malaysia")],
    )
    base_entries = [
        _entry(bank, "J1", date(2027, 1, 1), "income_regular_allowance", "1000.00", balance_before="0.00", balance_after="1000.00", income_cycle="2027-01", flow="incoming"),
        _entry(bank, "J2", date(2027, 1, 15), "purchase_regular", "600.00", balance_before="1000.00", balance_after="400.00", income_cycle="2027-01"),
        _entry(bank, "F1", date(2027, 2, 1), "income_regular_allowance", "1000.00", balance_before="400.00", balance_after="1400.00", income_cycle="2027-02", flow="incoming"),
        _entry(bank, "F2", date(2027, 2, 15), "purchase_regular", "700.00", balance_before="1400.00", balance_after="700.00", income_cycle="2027-02"),
        _entry(bank, "M1", date(2027, 3, 1), "income_regular_allowance", "1000.00", balance_before="700.00", balance_after="1700.00", income_cycle="2027-03", flow="incoming"),
        _entry(bank, "M2", date(2027, 3, 15), "purchase_regular", "600.00", balance_before="1700.00", balance_after="1100.00", income_cycle="2027-03", obligations=[ob_loan]),
    ]
    future_entries = [
        _entry(bank, "A1", date(2027, 4, 1), "income_regular_allowance", "5000.00", balance_before="1100.00", balance_after="6100.00", income_cycle="2027-04", flow="incoming"),
        _entry(bank, "A2", date(2027, 4, 10), "purchase_regular", "4000.00", balance_before="6100.00", balance_after="2100.00", income_cycle="2027-04"),
    ]
    clean_cfg = {"income_cycles": [{"income_cycle": "2027-01", "start_date": "2027-01-01", "end_date": "2027-01-31", "is_complete": True}, {"income_cycle": "2027-02", "start_date": "2027-02-01", "end_date": "2027-02-28", "is_complete": True}, {"income_cycle": "2027-03", "start_date": "2027-03-01", "end_date": "2027-03-31", "is_complete": True}]}
    polluted_cfg = {
        "income_cycles": [*clean_cfg["income_cycles"], {"income_cycle": "2027-04", "start_date": "2027-04-01", "end_date": "2027-04-30", "is_complete": True, "confirmed_on": "2027-04-30"}],
        "savings_goals": [{"goal_id": "g_fut", "name": "Future Goal", "currency": "MYR", "target_amount": "500.00", "allocated_amount": "400.00", "confirmed_on": "2027-04-05"}],
        "future_commitments": [{"name": "Later Confirmed", "currency": "MYR", "amount": "300.00", "expected_date": "2027-04-15", "confirmed_on": "2027-04-02"}],
        "income_schedules": [{"name": "Later Allowance", "currency": "MYR", "amount": "9000.00", "confirmed_on": "2027-04-02", "recurrence": {"frequency": "monthly", "start": "2027-04-01"}}],
        "future_locations": [{"country": "Japan", "start_date": "2027-04-01", "end_date": "2027-04-30", "daily_budget_override": "999.00", "confirmed_on": "2027-04-02"}],
    }
    ds_clean = _ds(as_of=date(2027, 3, 31), accounts=[bank], entries=base_entries, balances={"MYR_B": Decimal("1100.00")}, config=clean_cfg)
    ds_full = _ds(as_of=date(2027, 4, 30), accounts=[bank], entries=base_entries + future_entries, balances={"MYR_B": Decimal("2100.00")}, config=polluted_cfg)

    r_clean = forecast_financial_position(ds_clean, as_of_date=date(2027, 3, 31), horizon_cycles=2)
    r_hist = forecast_financial_position(ds_full, as_of_date=date(2027, 3, 31), horizon_cycles=2)
    # Exact historical isolation: starting position, payable (100 unsettled as of Mar 31!), and expected ending balance match identically!
    assert r_hist["currencies"]["MYR"]["starting_position"] == r_clean["currencies"]["MYR"]["starting_position"]
    assert r_hist["currencies"]["MYR"]["scenarios"]["expected"]["final_projected_balance"] == r_clean["currencies"]["MYR"]["scenarios"]["expected"]["final_projected_balance"]

    # Out-of-sample backtest over completed cycles (Feb vs Jan prior, Mar vs Jan+Feb prior):
    #   Feb: start 400 + pred_inc 1000 - pred_sp 600 = 800 vs actual 700 -> err = -100.00
    #   Mar: start 700 + pred_inc 1000 - pred_sp 650 = 1050 vs actual 1100 -> err = +50.00
    #   MAE = (100 + 50) / 2 = 75.00!
    bt = r_clean["currencies"]["MYR"]["historical_backtest"]
    assert bt["cycles_evaluated"] == 2
    assert bt["balance_mae"] == "75.00"

    # Incompatible caller reports (wrong as_of_date, target-cycle-scoped SF, account-filtered subs) MUST be rejected!
    wrong_sf = forecast_spending(ds_full)  # as_of 2027-04-30 != 2027-03-31
    scoped_sf = forecast_spending(ds_clean, target_cycle="2027-01")  # historical target_cycle scope mismatch!
    acct_subs = {"feature": "subscription_intelligence", "as_of_date": "2027-03-31", "filters": {"account_id": "MYR_B"}, "currencies": {}}
    r_rej = forecast_financial_position(ds_full, as_of_date=date(2027, 3, 31), spending_forecast_report=wrong_sf, subscription_report=acct_subs, horizon_cycles=2)
    assert len(r_rej["warnings"]) >= 2
    assert r_rej["currencies"]["MYR"]["scenarios"]["expected"]["final_projected_balance"] == r_clean["currencies"]["MYR"]["scenarios"]["expected"]["final_projected_balance"]
    r_rej_scope = forecast_financial_position(ds_clean, as_of_date=date(2027, 3, 31), spending_forecast_report=scoped_sf, horizon_cycles=2)
    assert any("target-cycle-scoped" in w for w in r_rej_scope["warnings"])
    assert r_rej_scope["currencies"]["MYR"]["scenarios"]["expected"]["final_projected_balance"] == r_clean["currencies"]["MYR"]["scenarios"]["expected"]["final_projected_balance"]


def test_invalid_inputs_fail_closed() -> None:
    bank = _acct("MYR_B", "MYR")
    ds = _ds(as_of=date(2027, 1, 31), accounts=[bank], entries=[], balances={"MYR_B": Decimal("100.00")})
    bad_kwargs_list: List[Dict[str, Any]] = [
        {"horizon_cycles": 0},
        {"horizon_cycles": True},
        {"horizon_cycles": 999},
        {"horizon_days": 0},
        {"delayed_income_days": -1},
        {"unexpected_expenditure": {"MYR": "-5.00"}},
        {"unexpected_expenditure_date": "not-a-date"},
        {"inflation_shock_pct": "NaN"},
        {"consolidation_currency": "12"},
        {"fx_transfer_fee_pct": "-1"},
    ]
    for bad in bad_kwargs_list:
        with pytest.raises(ValueError):
            forecast_financial_position(ds, **bad)


# ---------------------------------------------------------------------------
# 9. JSON, HTML/SVG (with zero-balance line), Excel native chart parity & CLI
# ---------------------------------------------------------------------------

def test_json_html_excel_parity_and_unknown_balance_export(tmp_path: Path) -> None:
    myr_a = _acct("MYR_B", "MYR")
    pkr_u = _acct("PKR_U", "PKR")
    ds = _ds(
        as_of=date(2027, 1, 31),
        accounts=[myr_a, pkr_u],
        entries=[
            _entry(myr_a, "T1", date(2027, 1, 1), "income_regular_allowance", "1000.00", balance_after="1000.00", income_cycle="2027-01", flow="incoming"),
            _entry(myr_a, "T2", date(2027, 1, 15), "purchase_regular", "450.00", balance_after="550.00", income_cycle="2027-01"),
        ],
        balances={"MYR_B": Decimal("550.00"), "PKR_U": None},
        config={
            "income_cycles": [{"income_cycle": "2027-01", "start_date": "2027-01-01", "end_date": "2027-01-31", "is_complete": True}],
            "savings_goals": [{"goal_id": "g1", "name": "Laptop", "currency": "MYR", "target_amount": "500.00", "allocated_amount": "150.00", "planned_cycle_contribution": "100.00", "priority": 1}],
            "future_commitments": [{"name": "Tuition", "currency": "MYR", "amount": "800.00", "expected_date": "2027-02-20", "category": "Education"}],
        },
    )
    rep = generate_full_intelligence_report(ds, horizon_cycles=2, delayed_income_days=14, unexpected_expenditure={"MYR": "200.00"})
    bundle = export_full_report_bundle(rep, tmp_path)

    js = json.loads(Path(bundle["json_path"]).read_text(encoding="utf-8"))
    html_txt = Path(bundle["html_path"]).read_text(encoding="utf-8")
    wb = openpyxl.load_workbook(bundle["xlsx_path"])
    assert "8 Financial Forecast" in wb.sheetnames
    ws = wb["8 Financial Forecast"]

    ff = js["features"]["8_financial_forecasting"]
    myr = ff["currencies"]["MYR"]
    assert ff["currencies"]["PKR"]["status"] == "unknown_starting_balance"
    assert ff["currencies"]["PKR"]["starting_position"]["total_active_cash_balance"] is None
    # JSON <-> HTML parity (starting position, runway, 0.00 zero-balance reference line, what-if comparisons, unknown PKR)
    assert "0.00 Zero Reference" in html_txt
    assert "UNKNOWN BALANCE" in html_txt
    assert myr["starting_position"]["unallocated_spendable_liquidity"] in html_txt
    assert myr["scenarios"]["expected"]["final_projected_balance"] in html_txt
    assert "delayed_allowance" in html_txt
    assert "Tuition" in html_txt

    # JSON <-> Excel parity (native LineChart present + exact reconciled numbers + unknown PKR left blank None!)
    assert len(ws._charts) >= 1
    pkr_hdr_row = next(r for r in range(1, ws.max_row + 1) if ws.cell(r, 1).value == "Starting Financial Position (PKR) — ACTUAL")
    assert ws.cell(pkr_hdr_row + 2, 1).value == "Total Verified Active Cash"
    assert ws.cell(pkr_hdr_row + 2, 2).value is None  # Unknown balance MUST remain blank in Excel, never 0.0!
    myr_hdr_row = next(r for r in range(1, ws.max_row + 1) if ws.cell(r, 1).value == "Starting Financial Position (MYR) — ACTUAL")
    myr_sp_cells = {ws.cell(r, 1).value: ws.cell(r, 2).value for r in range(myr_hdr_row + 2, myr_hdr_row + 15)}
    assert Decimal(str(myr_sp_cells["Unallocated Spendable Liquidity"])).quantize(Decimal("0.01")) == Decimal(myr["starting_position"]["unallocated_spendable_liquidity"])
    rw_cells = {ws.cell(r, 1).value: ws.cell(r, 2).value for r in range(1, ws.max_row + 1) if ws.cell(r, 1).value == "Ending Unallocated Liquidity (Expected)"}
    assert Decimal(str(rw_cells["Ending Unallocated Liquidity (Expected)"])).quantize(Decimal("0.01")) == Decimal(myr["runway_summary"]["ending_unallocated_balance_expected"])
    wb.close()

    # CLI parser smoke check for new Feature 8 flags
    parser = tx_cli.build_arg_parser()
    parsed = parser.parse_args([
        "--command", "intelligence", "--intel-feature", "financial-forecast",
        "--horizon-cycles", "3", "--horizon-days", "90", "--delayed-income-days", "14",
        "--unexpected-expenditure", "MYR:250.00", "--unexpected-expenditure-date", "2027-02-15",
        "--inflation-shock-pct", "10", "--scenario-country", "Malaysia",
    ])
    assert parsed.horizon_days == 90
    assert parsed.unexpected_expenditure == "MYR:250.00"
    assert parsed.scenario_country == "Malaysia"


def test_all_8_what_ifs_explicit_shock_date_owner_income_schedule_multi_cadence_and_goal_repricing() -> None:
    bank = _acct("MYR_B", "MYR")
    entries = [
        _entry(bank, "T1", date(2027, 1, 1), "income_regular_allowance", "1000.00", balance_after="1000.00", income_cycle="2027-01", flow="incoming", country="Malaysia"),
        _entry(bank, "T2", date(2027, 1, 10), "purchase", "300.00", balance_after="700.00", income_cycle="2027-01", category="Basic Needs", merchant="Grocer", country="Malaysia"),
        _entry(bank, "T3", date(2027, 1, 20), "purchase", "300.00", balance_after="400.00", income_cycle="2027-01", category="Entertainment", merchant="Cinema", country="Malaysia"),
    ]
    ob_rec = _ob("OB-R1", "receivable_shared", "MYR", "150.00", counterparty="Friend", due_date="2027-02-20")
    entries[0].tx.obligations.append(ob_rec)
    ds = _ds(
        as_of=date(2027, 1, 31),
        accounts=[bank],
        entries=entries,
        balances={"MYR_B": Decimal("1200.00")},
        config={
            "income_cycles": [{"income_cycle": "2027-01", "start_date": "2027-01-01", "end_date": "2027-01-31", "is_complete": True}],
            "income_schedules": [{"schedule_id": "inc_1", "name": "Monthly Stipend", "currency": "MYR", "amount": "1000.00", "recurrence": {"frequency": "monthly", "start": "2027-02-05", "day_of_month": 5}}],
            "recurring_schedules": [
                {"schedule_id": "wk1", "name": "Weekly Gym", "currency": "MYR", "amount": "10.00", "recurrence": {"frequency": "weekly", "start": "2027-02-07"}},
                {"schedule_id": "qt1", "name": "Quarterly Water", "currency": "MYR", "amount": "60.00", "category": "Housing", "recurrence": {"frequency": "monthly", "interval": 3, "start": "2027-03-01"}},
                {"schedule_id": "sa1", "name": "Semiannual Insurance", "currency": "MYR", "amount": "120.00", "category": "Health", "recurrence": {"frequency": "monthly", "interval": 6, "start": "2027-05-01"}},
                {"schedule_id": "an1", "name": "Annual Domain", "currency": "MYR", "amount": "50.00", "recurrence": {"frequency": "yearly", "start": "2027-11-15"}},
            ],
            "savings_goals": [{"goal_id": "g_phone", "name": "Phone", "currency": "MYR", "target_amount": "1000.00", "allocated_amount": "200.00", "planned_cycle_contribution": "100.00", "priority": 1}],
            "future_commitments": [{"name": "Flight", "currency": "MYR", "amount": "400.00", "expected_date": "2027-02-18", "category": "Travel"}],
        },
    )
    fake_inf = {
        "feature": "personal_inflation", "status": "ok", "as_of_date": "2027-01-31", "effective_comparison_cutoff": "2027-01-31",
        "markets": {},
        "goal_repricing_impacts": [
            {"goal_id": "g_phone", "currency": "MYR", "revised_target": "1150.00", "price_difference": "150.00", "cycles_needed_original": 8, "cycles_needed_revised": 10, "contribution_required_to_maintain_timeline": "118.75"}
        ],
    }
    rep = forecast_financial_position(
        ds, inflation_report=fake_inf, horizon_cycles=12, horizon_days=365,
        unexpected_expenditure={"MYR": "250.00"}, unexpected_expenditure_date="2027-02-12",
        future_location_schedule=[
            {"country": "Bulgaria", "start_date": "2027-03-01", "end_date": "2027-03-05", "daily_budget_override": "80.00", "confirmed_on": "2027-01-20"},
            {"country": "Japan", "start_date": "2027-04-01", "end_date": "2027-04-05", "daily_budget_override": "500.00", "confirmed_on": "2027-02-10"},  # post-cutoff -> MUST be ignored!
        ],
    )
    myr = rep["currencies"]["MYR"]
    assert myr["income_intelligence"]["income_source"] == "owner_confirmed_income_schedule"
    assert myr["income_intelligence"]["income_confirmed"] is True
    assert myr["assumptions"]["unexpected_expenditure_date"] == "2027-02-12"
    # Verify multi-cadence schedules all projected
    ev_names = {e["name"] for e in myr["upcoming_events"]}
    assert {"Monthly Stipend", "Weekly Gym", "Quarterly Water", "Semiannual Insurance", "Annual Domain", "Flight"} <= ev_names
    # Confirmed Bulgaria applied, post-cutoff Japan excluded!
    locs = myr["inflation_and_geography"]["confirmed_future_location_periods"]
    assert len(locs) == 1 and locs[0]["country"] == "Bulgaria"
    # Goal repricing attached cleanly without altering approved target
    gp = myr["scenarios"]["expected"]["savings_goal_projections"][0]
    assert gp["repricing_scenario"]["revised_target"] == "1150.00"
    assert gp["repricing_scenario"]["requires_owner_approval_to_update_target"] is True
    # All 8 what-if scenarios present
    wi = myr["what_if_scenarios"]
    assert set(wi.keys()) == {
        "no_additional_income", "delayed_allowance", "reduced_allowance", "unexpected_expenditure",
        "increased_travel_costs", "increased_essential_expenditure", "failed_reimbursement", "inflation_shock",
    }
    assert Decimal(wi["reduced_allowance"]["final_projected_balance"]) < Decimal(wi["unexpected_expenditure"]["final_projected_balance"]) or Decimal(wi["no_additional_income"]["final_projected_balance"]) < Decimal(myr["scenarios"]["expected"]["final_projected_balance"])


def test_historical_isolation_allocation_history_post_cutoff_paid_and_future_opened_account() -> None:
    bank = _acct("MYR_B", "MYR", opening_date="2026-12-21")
    future_acct = _acct("MYR_NEW", "MYR", opening_date="2027-03-01")  # Did not exist on 2027-01-31!
    entries = [
        _entry(bank, "T1", date(2027, 1, 1), "income_regular_allowance", "1000.00", balance_after="1000.00", income_cycle="2027-01", flow="incoming"),
        _entry(future_acct, "T2", date(2027, 3, 5), "income_regular_allowance", "500.00", balance_before="0.00", balance_after="500.00", income_cycle="2027-03", flow="incoming"),
    ]
    ds = _ds(
        as_of=date(2027, 3, 15),
        accounts=[bank, future_acct],
        entries=entries,
        balances={"MYR_B": Decimal("1000.00"), "MYR_NEW": Decimal("500.00")},
        config={
            "savings_goals": [
                {
                    "goal_id": "g_hist", "name": "Car", "currency": "MYR", "target_amount": "1000.00",
                    "allocated_amount": "600.00", "planned_cycle_contribution": "0.00",
                    "allocation_history": [
                        {"date": "2027-01-15", "amount": "200.00"},
                        {"date": "2027-02-20", "amount": "400.00"},  # post-cutoff!
                    ],
                }
            ],
            "future_commitments": [
                # Paid AFTER 2027-01-31 -> as of 2027-01-31 it MUST still appear as an upcoming commitment!
                {"name": "Feb Bill", "currency": "MYR", "amount": "150.00", "expected_date": "2027-02-10", "status": "paid", "paid_date": "2027-02-10"},
            ],
        },
    )
    rep = forecast_financial_position(ds, as_of_date=date(2027, 1, 31), horizon_cycles=1, expected_income_override={"MYR": "0.00"})
    myr = rep["currencies"]["MYR"]
    sp = myr["starting_position"]
    # Future-opened account MYR_NEW MUST NOT appear as an unknown account on 2027-01-31!
    assert sp["all_active_balances_known"] is True
    assert sp["unknown_balance_accounts"] == []
    assert sp["total_active_cash_balance"] == "1000.00"
    # Only the 2027-01-15 allocation (200.00) existed as of 2027-01-31 (NOT 600.00!)
    assert sp["allocated_savings_earmarked"] == "200.00"
    assert sp["unallocated_spendable_liquidity"] == "800.00"
    # Feb Bill (paid 2027-02-10 > 2027-01-31) MUST still be projected as -150.00 -> 800 - 150 = 650.00!
    assert myr["scenarios"]["expected"]["final_projected_balance"] == "650.00"


def test_horizon_days_exceeding_horizon_cycles_generates_complete_reconciled_windows() -> None:
    bank = _acct("MYR_B", "MYR")
    entries = [
        _entry(bank, "T1", date(2027, 1, 1), "income_regular_allowance", "1000.00", balance_after="1000.00", income_cycle="2027-01", flow="incoming"),
        _entry(bank, "T2", date(2027, 1, 10), "purchase", "300.00", balance_after="700.00", income_cycle="2027-01", merchant="Grocer"),
    ]
    ds = _ds(
        as_of=date(2027, 1, 30),
        accounts=[bank],
        entries=entries,
        balances={"MYR_B": Decimal("700.00")},
        config={"income_cycles": [{"income_cycle": "2027-01", "start_date": "2027-01-01", "end_date": "2027-01-30", "is_complete": True}]},
    )
    # Explicit horizon_days=90 with horizon_cycles=1 MUST generate 3 full 30-day cycle windows and reconcile exactly!
    rep = forecast_financial_position(ds, horizon_cycles=1, horizon_days=90)
    myr = rep["currencies"]["MYR"]
    exp = myr["scenarios"]["expected"]
    assert myr["horizon_days"] == 90
    assert myr["horizon_end_date"] == "2027-04-30"
    assert len(exp["projection"]) == 4  # Starting Position + 3 x 30-day cycles
    assert exp["projection"][-1]["date"] == "2027-04-30"
    assert exp["reconciled"] is True
    assert myr["reconciliation"]["all_invariants_reconciled"] is True
    # Hand calculation: start 700 + 3 * 1000 allowance - 90 * 10.00/day = 700 + 3000 - 900 = 2800.00
    assert exp["final_projected_balance"] == "2800.00"


# ---------------------------------------------------------------------------
# 10. Cycle 5 deep reliability & edge-case regressions
# ---------------------------------------------------------------------------

def test_confirmed_additional_income_alone_and_shared_subscription_billing_roles() -> None:
    bank = _acct("MYR_B", "MYR")
    ds = _ds(
        as_of=date(2027, 1, 31),
        accounts=[bank],
        entries=[
            _entry(bank, "T1", date(2027, 1, 1), "income_regular_allowance", "1000.00", balance_after="1000.00", income_cycle="2027-01", flow="incoming"),
        ],
        balances={"MYR_B": Decimal("1000.00")},
        config={
            "income_cycles": [{"income_cycle": "2027-01", "start_date": "2027-01-01", "end_date": "2027-01-31", "is_complete": True}],
            # Only confirmed_additional_income configured (no future_income key) — previously raised TypeError!
            "confirmed_additional_income": [{"name": "Freelance Bonus", "currency": "MYR", "amount": "200.00", "expected_date": "2027-02-10"}],
        },
    )
    fake_subs = {
        "feature": "subscription_intelligence", "status": "ok", "as_of_date": "2027-01-31",
        "filters": {"currency": None, "account_id": None},
        "currencies": {
            "MYR": {
                "subscriptions": [
                    {
                        "service": "Friend Plan", "service_key": "friend_plan", "status": "active",
                        "cadence": "monthly", "cadence_days": 30, "latest_amount": "100.00",
                        "personal_net_cost_per_cycle": "25.00", "shared_billing_role": "owner_reimburses_payer",
                        "recurrence_rule": {"frequency": "monthly", "start": "2027-01-15", "day_of_month": 15},
                    },
                    {
                        "service": "Family Proxy", "service_key": "family_proxy", "status": "active",
                        "cadence": "monthly", "cadence_days": 30, "latest_amount": "80.00",
                        "personal_net_cost_per_cycle": "0.00", "shared_billing_role": "owner_pays_all",
                        "last_charge_date": "2027-01-15", "expected_next_renewal_date": "2027-02-14",
                        "observed_intervals_days": [30],
                    },
                ],
                "recurring_non_subscriptions": [],
            }
        },
    }
    # Hand calculation over 30 days (Feb 1..Mar 2):
    #   Start 1000.00 + Bonus 200.00 - Friend Plan (owner share 25.00, NOT 100.00!) - Family Proxy (full gross 80.00, inferred interval!)
    #   = 1000 + 200 - 25 - 80 = 1095.00!
    rep = forecast_financial_position(ds, subscription_report=fake_subs, horizon_cycles=1, horizon_days=30, expected_income_override={"MYR": "0.00"})
    myr = rep["currencies"]["MYR"]
    assert myr["scenarios"]["expected"]["final_projected_balance"] == "1095.00"
    by_name = {e["name"]: e for e in myr["upcoming_events"]}
    assert by_name["Freelance Bonus"]["amount"] == "200.00"
    assert by_name["Friend Plan"]["amount"] == "-25.00"
    assert by_name["Family Proxy"]["amount"] == "-80.00"


def test_long_horizon_days_3660_reconciles_and_post_cutoff_config_isolation() -> None:
    bank = _acct("MYR_B", "MYR")
    ds = _ds(
        as_of=date(2027, 1, 31),
        accounts=[bank],
        entries=[
            _entry(bank, "T1", date(2027, 1, 1), "income_regular_allowance", "1000.00", balance_after="1000.00", income_cycle="2027-01", flow="incoming"),
            _entry(bank, "S1", date(2026, 12, 15), "subscription_individual", "50.00", balance_after="950.00", income_cycle="2026-12", category="Subscriptions", merchant="Netflix"),
            _entry(bank, "S2", date(2027, 1, 15), "subscription_individual", "50.00", balance_after="900.00", income_cycle="2027-01", category="Subscriptions", merchant="Netflix"),
        ],
        balances={"MYR_B": Decimal("900.00")},
        config={
            "income_cycles": [{"income_cycle": "2027-01", "start_date": "2027-01-01", "end_date": "2027-01-31", "is_complete": True}],
            # Post-cutoff recurring_schedule for Netflix MUST NOT suppress pre-cutoff canonical Netflix subscription!
            "recurring_schedules": [
                {"schedule_id": "fut_nf", "service_key": "netflix", "name": "Netflix", "currency": "MYR", "amount": "999.00", "confirmed_on": "2027-02-10", "recurrence": {"frequency": "monthly", "start": "2027-02-15"}},
                # Completed AFTER cutoff -> MUST still be active as of 2027-01-31!
                {"schedule_id": "gym_old", "name": "Old Gym", "currency": "MYR", "amount": "40.00", "completed": True, "completed_on": "2027-03-01", "recurrence": {"frequency": "monthly", "start": "2027-01-10", "day_of_month": 10}},
            ],
            "income_schedules": [
                # Completed AFTER cutoff -> MUST still be active as of 2027-01-31!
                {"schedule_id": "inc_old", "name": "Stipend", "currency": "MYR", "amount": "500.00", "completed": True, "completed_on": "2027-03-01", "recurrence": {"frequency": "monthly", "start": "2027-01-05", "day_of_month": 5}},
            ],
        },
    )
    rep_30 = forecast_financial_position(ds, as_of_date=date(2027, 1, 31), horizon_cycles=1, horizon_days=30)
    myr30 = rep_30["currencies"]["MYR"]
    evs = {e["name"]: e["amount"] for e in myr30["upcoming_events"]}
    assert evs.get("Netflix") == "-50.00"
    assert evs.get("Old Gym") == "-40.00"
    assert evs.get("Stipend") == "500.00"
    # Hand calculation over 30 days (Feb 1..Mar 2): 900 + 500 - 50 - 40 = 1310.00
    assert myr30["scenarios"]["expected"]["final_projected_balance"] == "1310.00"

    # Full 10-year horizon (3660 days > 60 cycles) MUST generate complete cycle windows and reconcile!
    rep_10y = forecast_financial_position(ds, horizon_cycles=1, horizon_days=3660, expected_income_override={"MYR": "0.00"})
    exp_10y = rep_10y["currencies"]["MYR"]["scenarios"]["expected"]
    assert exp_10y["projection"][-1]["date"] == rep_10y["currencies"]["MYR"]["horizon_end_date"]
    assert exp_10y["reconciled"] is True
    assert rep_10y["currencies"]["MYR"]["reconciliation"]["all_invariants_reconciled"] is True


def test_real_scoped_caller_reports_rejected_and_auto_goal_repricing_triggered() -> None:
    myr_a = _acct("MYR_A", "MYR")
    myr_b = _acct("MYR_B", "MYR")
    sar_a = _acct("SAR_A", "SAR")
    entries = [
        _entry(myr_a, "M1", date(2027, 1, 1), "income_regular_allowance", "1000.00", balance_after="1000.00", income_cycle="2027-01", flow="incoming", country="Malaysia"),
        _entry(myr_b, "M2", date(2027, 1, 5), "subscription_individual", "30.00", balance_after="470.00", income_cycle="2027-01", category="Subscriptions", merchant="Spotify", country="Malaysia"),
        _entry(myr_b, "M3", date(2026, 12, 5), "subscription_individual", "30.00", balance_after="500.00", income_cycle="2026-12", category="Subscriptions", merchant="Spotify", country="Malaysia"),
        _entry(sar_a, "S1", date(2027, 1, 1), "income_regular_allowance", "2000.00", balance_after="2000.00", income_cycle="2027-01", flow="incoming", country="Saudi Arabia"),
        _entry(myr_a, "BG1", date(2027, 1, 20), "purchase", "400.00", balance_after="600.00", income_cycle="2027-01", category="Food", merchant="SofiaShop", country="Bulgaria"),
    ]
    ds = _ds(
        as_of=date(2027, 1, 31),
        accounts=[myr_a, myr_b, sar_a],
        entries=entries,
        balances={"MYR_A": Decimal("600.00"), "MYR_B": Decimal("470.00"), "SAR_A": Decimal("2000.00")},
        config={
            "income_cycles": [{"income_cycle": "2027-01", "start_date": "2027-01-01", "end_date": "2027-01-31", "is_complete": True}],
            "savings_goals": [
                {
                    "goal_id": "g_laptop", "name": "Laptop", "currency": "MYR",
                    "target_amount": "1000.00", "allocated_amount": "200.00", "planned_cycle_contribution": "200.00",
                    "current_quote_amount": "1200.00", "quote_date": "2027-01-20",
                }
            ],
        },
        travel_timeline={"LocationPeriods": [{"Country": "Bulgaria", "From": "2027-01-19", "Until": "2027-01-22", "ConfirmedOn": "2027-01-10"}]},
    )
    # Build REAL scoped reports from Features 2, 3, and 7 and pass them into currency-wide Feature 8!
    subs_acct = analyze_subscriptions(ds, account_id="MYR_A")  # misses Spotify on MYR_B!
    sf_myr_only = forecast_spending(ds, currency="MYR")  # misses SAR!
    tr_my_only = analyze_travel_expenditure(ds, country="Malaysia")  # misses Bulgaria!

    rep = forecast_financial_position(
        ds,
        subscription_report=subs_acct,
        spending_forecast_report=sf_myr_only,
        travel_report=tr_my_only,
        scenario_country="Bulgaria",
        horizon_cycles=1,
        horizon_days=10,
        expected_income_override={"MYR": "0.00", "SAR": "0.00"},
    )
    assert any("subscription_report" in w for w in rep["warnings"])
    assert any("spending_forecast_report" in w for w in rep["warnings"])
    assert any("travel_report" in w for w in rep["warnings"])
    # Recomputed subscriptions MUST find Spotify on MYR_B (-30.00 on Feb 5) AND recomputed travel MUST find Bulgaria 100.00/day!
    myr = rep["currencies"]["MYR"]
    assert any(e["name"] == "Spotify" for e in myr["upcoming_events"])
    assert myr["inflation_and_geography"]["confirmed_future_location_periods"][0]["daily_rate"] == "100.00"
    # Auto-triggered Feature 4 goal repricing MUST attach revised_target = 1200.00 even with inflation_report=None!
    gp = myr["scenarios"]["expected"]["savings_goal_projections"][0]
    assert gp["repricing_scenario"] is not None
    assert gp["repricing_scenario"]["revised_target"] == "1200.00"


def test_closed_after_cutoff_account_and_backtest_untouched_account_parity() -> None:
    main_b = _acct("MYR_MAIN", "MYR", opening_date="2026-12-21")
    closed_later = _acct("MYR_OLD", "MYR", status="Closed", opening_date="2026-12-21", closing_date="2027-04-15")
    untouched = _acct("MYR_SAV", "MYR", opening_date="2026-12-21")  # Pre-existing 500.00, first tx in March!
    entries = [
        _entry(main_b, "J1", date(2027, 1, 1), "income_regular_allowance", "1000.00", balance_before="0.00", balance_after="1000.00", income_cycle="2027-01", flow="incoming"),
        _entry(main_b, "J2", date(2027, 1, 15), "purchase", "400.00", balance_before="1000.00", balance_after="600.00", income_cycle="2027-01"),
        _entry(closed_later, "C1", date(2027, 1, 2), "income_additional_allowance", "300.00", balance_before="0.00", balance_after="300.00", income_cycle="2027-01", flow="incoming"),
        _entry(main_b, "F1", date(2027, 2, 1), "income_regular_allowance", "1000.00", balance_before="600.00", balance_after="1600.00", income_cycle="2027-02", flow="incoming"),
        _entry(main_b, "F2", date(2027, 2, 15), "purchase", "400.00", balance_before="1600.00", balance_after="1200.00", income_cycle="2027-02"),
        _entry(main_b, "M1", date(2027, 3, 1), "income_regular_allowance", "1000.00", balance_before="1200.00", balance_after="2200.00", income_cycle="2027-03", flow="incoming"),
        _entry(main_b, "M2", date(2027, 3, 15), "purchase", "400.00", balance_before="2200.00", balance_after="1800.00", income_cycle="2027-03"),
        _entry(untouched, "U1", date(2027, 3, 20), "purchase", "100.00", balance_before="500.00", balance_after="400.00", income_cycle="2027-03"),
    ]
    ds = _ds(
        as_of=date(2027, 4, 30),
        accounts=[main_b, closed_later, untouched],
        entries=entries,
        balances={"MYR_MAIN": Decimal("1800.00"), "MYR_OLD": Decimal("300.00"), "MYR_SAV": Decimal("400.00")},
        config={
            "income_cycles": [
                {"income_cycle": "2027-01", "start_date": "2027-01-01", "end_date": "2027-01-31", "is_complete": True},
                {"income_cycle": "2027-02", "start_date": "2027-02-01", "end_date": "2027-02-28", "is_complete": True},
                {"income_cycle": "2027-03", "start_date": "2027-03-01", "end_date": "2027-03-31", "is_complete": True},
            ],
        },
    )
    # As of 2027-03-31: MYR_OLD (closed 2027-04-15 > Mar 31) IS active! Total = 1800 + 300 + 400 = 2500.00
    rep_mar = forecast_financial_position(ds, as_of_date=date(2027, 3, 31), horizon_cycles=1)
    assert rep_mar["currencies"]["MYR"]["starting_position"]["total_active_cash_balance"] == "2500.00"
    # Backtest MUST include untouched MYR_SAV's 500.00 opening balance in Jan & Feb -> zero phantom +500 jump in Mar!
    #   Jan end: 600 + 300 + 500 = 1400; Feb end: 1200 + 300 + 500 = 2000 (pred 1400+1000-400=2000, err=0.00)
    #   Mar end: 1800 + 300 + 400 = 2500 (pred 2000+1000-400=2600, err=-100.00 because U1 spent 100 in Mar)
    #   MAE = (0 + 100) / 2 = 50.00!
    bt = rep_mar["currencies"]["MYR"]["historical_backtest"]
    assert bt["comparisons"][0]["balance_error"] == "0.00"
    assert bt["comparisons"][1]["balance_error"] == "-100.00"
    assert bt["balance_mae"] == "50.00"

    # As of 2027-04-30: MYR_OLD (closed 2027-04-15 <= Apr 30) is excluded! Total = 1800 + 400 = 2200.00
    rep_apr = forecast_financial_position(ds, as_of_date=date(2027, 4, 30), horizon_cycles=1)
    assert rep_apr["currencies"]["MYR"]["starting_position"]["total_active_cash_balance"] == "2200.00"


def test_zero_goal_capacity_debt_essential_guard_floored_cycles_and_scenario_country_runway() -> None:
    bank = _acct("MYR_B", "MYR")
    ob_loan = _ob("OB-LOAN", "loan_payable", "MYR", "200.00", counterparty="Friend", due_date="2027-02-10")
    entries = [
        _entry(bank, "T1", date(2027, 1, 1), "income_regular_allowance", "1000.00", balance_after="1000.00", income_cycle="2027-01", flow="incoming", country="Malaysia", obligations=[ob_loan]),
        # Verified 30-day cycle spending 300.00 -> 10.00/day (300/30)
        _entry(bank, "T2", date(2027, 1, 10), "purchase", "300.00", balance_after="700.00", income_cycle="2027-01", category="Food", merchant="Grocer", country="Malaysia"),
        # Bulgaria 5-day verified stay spending 500.00 -> 100.00/day
        _entry(bank, "T3", date(2027, 1, 22), "purchase", "500.00", balance_after="200.00", income_cycle="2027-01", category="Food", merchant="Sofia", country="Bulgaria"),
    ]
    # 1. Zero goals still computes true safe savings contribution capacity!
    ds_zero_goal = _ds(
        as_of=date(2027, 1, 30),
        accounts=[bank],
        entries=[_entry(bank, "A1", date(2027, 1, 1), "income_regular_allowance", "1000.00", balance_after="1000.00", income_cycle="2027-01", flow="incoming")],
        balances={"MYR_B": Decimal("1000.00")},
        config={
            "income_cycles": [{"income_cycle": "2027-01", "start_date": "2027-01-01", "end_date": "2027-01-30", "is_complete": True}],
            "future_commitments": [{"name": "Bill", "currency": "MYR", "amount": "200.00", "expected_date": "2027-02-10"}],
        },
    )
    rep_zg = forecast_financial_position(ds_zero_goal, horizon_cycles=1, expected_income_override={"MYR": "0.00"})
    assert rep_zg["currencies"]["MYR"]["runway_summary"]["projected_savings_contribution_capacity"] == "800.00"

    # 2. increased_essential_expenditure MUST NOT inflate fixed loan_payable principal (200.00)!
    ds_debt = _ds(
        as_of=date(2027, 1, 30),
        accounts=[bank],
        entries=[_entry(bank, "A1", date(2027, 1, 1), "income_regular_allowance", "1000.00", balance_after="1000.00", income_cycle="2027-01", flow="incoming", obligations=[ob_loan])],
        balances={"MYR_B": Decimal("500.00")},
        config={"income_cycles": [{"income_cycle": "2027-01", "start_date": "2027-01-01", "end_date": "2027-01-30", "is_complete": True}]},
    )
    rep_debt = forecast_financial_position(ds_debt, horizon_cycles=1, expected_income_override={"MYR": "0.00"}, essential_cost_increase_pct="50")
    # Debt principal stays 200.00 (500 - 200 = 300.00, NOT 500 - 300 = 200.00!)
    assert rep_debt["currencies"]["MYR"]["what_if_scenarios"]["increased_essential_expenditure"]["final_projected_balance"] == "300.00"

    # 3. Floored runway_cycles_without_new_income (29 / 30 = 0.9666... MUST floor to "0.96", never "0.97"!)
    ds_floor = _ds(
        as_of=date(2027, 1, 30),
        accounts=[bank],
        entries=[
            _entry(bank, "F1", date(2027, 1, 1), "income_regular_allowance", "1000.00", balance_after="1000.00", income_cycle="2027-01", flow="incoming"),
            _entry(bank, "F2", date(2027, 1, 10), "purchase", "300.00", balance_after="700.00", income_cycle="2027-01", merchant="Grocer"),
        ],
        balances={"MYR_B": Decimal("290.00")},  # 290 / 10/day = 29 exact days (day 30 hits -10.00 -> runway 29 days)
        config={"income_cycles": [{"income_cycle": "2027-01", "start_date": "2027-01-01", "end_date": "2027-01-30", "is_complete": True}]},
    )
    rep_fl = forecast_financial_position(ds_floor, horizon_cycles=2, expected_income_override={"MYR": "0.00"})
    myr_fl = rep_fl["currencies"]["MYR"]
    assert myr_fl["scenarios"]["expected"]["runway_days_without_new_income"] == 29
    assert myr_fl["scenarios"]["expected"]["runway_cycles_without_new_income"] == "0.96"

    # Reported inflation_shock pct matches effective simulated rate max(25, 10) = 25!
    rep_inf_meta = forecast_financial_position(ds_floor, horizon_cycles=2, expected_income_override={"MYR": "0.00"}, future_inflation_assumptions={"MYR": "25"}, inflation_shock_pct="10")
    myr_im = rep_inf_meta["currencies"]["MYR"]
    assert myr_im["inflation_and_geography"]["inflation_shock_scenario_pct"] == "25"
    assert myr_im["what_if_scenarios"]["inflation_shock"]["annual_inflation_shock_pct"] == "25"

    # 4. scenario_country runway MUST be consistent across horizon_days=5 vs horizon_days=30!
    ds_geo = _ds(
        as_of=date(2027, 1, 30),
        accounts=[bank],
        entries=entries,
        balances={"MYR_B": Decimal("1000.00")},
        config={"income_cycles": [{"income_cycle": "2027-01", "start_date": "2027-01-01", "end_date": "2027-01-30", "is_complete": True}]},
        travel_timeline={"LocationPeriods": [{"Country": "Bulgaria", "From": "2027-01-21", "Until": "2027-01-25", "ConfirmedOn": "2027-01-15"}]},
    )
    r_geo_5 = forecast_financial_position(ds_geo, horizon_cycles=1, horizon_days=5, expected_income_override={"MYR": "0.00"}, scenario_country="Bulgaria")
    r_geo_30 = forecast_financial_position(ds_geo, horizon_cycles=1, horizon_days=30, expected_income_override={"MYR": "0.00"}, scenario_country="Bulgaria")
    assert r_geo_5["currencies"]["MYR"]["runway_summary"]["runway_days_without_additional_income"] == 10
    assert r_geo_30["currencies"]["MYR"]["runway_summary"]["runway_days_without_additional_income"] == 10


# ---------------------------------------------------------------------------
# 11. Cycle 6/7 independent audit regressions (isolation, scoping, malformed configs)
# ---------------------------------------------------------------------------

def test_cycle6_location_isolation_cancelled_invalid_end_and_precedence() -> None:
    myr_a = _acct("MYR_B", "MYR")
    pkr_a = _acct("PKR_B", "PKR")
    ds = _ds(
        as_of=date(2027, 1, 31),
        accounts=[myr_a, pkr_a],
        entries=[
            _entry(myr_a, "M1", date(2027, 1, 1), "income_regular_allowance", "1000.00", balance_after="1000.00", income_cycle="2027-01", flow="incoming"),
            _entry(pkr_a, "P1", date(2027, 1, 1), "income_regular_allowance", "100000.00", balance_after="100000.00", income_cycle="2027-01", flow="incoming"),
        ],
        balances={"MYR_B": Decimal("1000.00"), "PKR_B": Decimal("100000.00")},
        config={
            "future_locations": [
                {"country": "Japan", "currency": "MYR", "start_date": "2027-02-01", "end_date": "2027-02-10", "daily_budget_override": "100.00"},
                {"country": "France", "currency": "MYR", "start_date": "2027-02-11", "end_date": "2027-02-15", "daily_budget_override": "200.00", "status": "cancelled"},
                {"country": "Italy", "currency": "MYR", "start_date": "2027-02-11", "end_date": "bad-date", "daily_budget_override": "50.00"},
            ],
            "travel_trips": [
                {"country": "Japan", "currency": "MYR", "start_date": "2027-02-01", "end_date": "2027-02-10", "daily_budget_override": "999.00"},
            ],
        },
    )
    # 1. MYR currency-scoped future_locations (100/day x 10d = 1000) MUST NOT leak to PKR,
    #    cancelled France & invalid-date Italy MUST be ignored, and future_locations beats travel_trips!
    rep = forecast_financial_position(ds, horizon_cycles=1, horizon_days=20, expected_income_override={"MYR": "0.00", "PKR": "0.00"})
    assert rep["currencies"]["PKR"]["scenarios"]["expected"]["final_projected_balance"] == "100000.00"
    assert rep["currencies"]["MYR"]["scenarios"]["expected"]["final_projected_balance"] == "0.00"
    assert any("invalid end_date" in n for n in rep["currencies"]["MYR"]["assumptions"]["uncertainty_notes"])

    # 2. Explicit caller future_location_schedule beats cfg["future_locations"] on overlapping dates!
    rep_ov = forecast_financial_position(
        ds, horizon_cycles=1, horizon_days=20, expected_income_override={"MYR": "0.00", "PKR": "0.00"},
        future_location_schedule=[{"country": "Japan", "currency": "MYR", "start_date": "2027-02-01", "end_date": "2027-02-10", "daily_budget_override": "40.00"}],
    )
    assert rep_ov["currencies"]["MYR"]["scenarios"]["expected"]["final_projected_balance"] == "600.00"
    assert rep_ov["currencies"]["PKR"]["scenarios"]["expected"]["final_projected_balance"] == "100000.00"


def test_cycle6_scoped_spending_forecast_and_dict_allowance_cross_feature() -> None:
    myr_a = _acct("MYR_B", "MYR")
    sar_a = _acct("SAR_B", "SAR")
    entries = [
        _entry(myr_a, "M1", date(2027, 1, 1), "income_regular_allowance", "1000.00", balance_after="1000.00", income_cycle="2027-01", flow="incoming"),
        _entry(myr_a, "M2", date(2027, 1, 15), "purchase", "310.00", balance_after="690.00", income_cycle="2027-01"),
        _entry(myr_a, "M3", date(2027, 2, 1), "income_regular_allowance", "1000.00", balance_after="1690.00", income_cycle="2027-02", flow="incoming"),
        _entry(myr_a, "M4", date(2027, 2, 14), "purchase", "280.00", balance_after="1410.00", income_cycle="2027-02"),
        _entry(sar_a, "S1", date(2027, 2, 1), "income_regular_allowance", "2000.00", balance_after="2000.00", income_cycle="2027-02", flow="incoming", country="Saudi Arabia"),
        _entry(sar_a, "S2", date(2027, 2, 10), "purchase", "560.00", balance_after="1440.00", income_cycle="2027-02", country="Saudi Arabia"),
    ]
    ds = _ds(
        as_of=date(2027, 2, 28),
        accounts=[myr_a, sar_a],
        entries=entries,
        balances={"MYR_B": Decimal("1410.00"), "SAR_B": Decimal("1440.00")},
        config={
            "income_cycles": [
                {"income_cycle": "2027-01", "start_date": "2027-01-01", "end_date": "2027-01-31", "is_complete": True},
                {"income_cycle": "2027-02", "start_date": "2027-02-01", "end_date": "2027-02-28", "is_complete": True},
            ],
            # Feature 8 dict-shaped expected_regular_allowance MUST NOT crash Feature 5 inside generate_full_intelligence_report!
            "expected_regular_allowance": {"MYR": {"amount": "1200.00", "confirmed_on": "2027-01-15"}},
        },
    )
    # 1. income_cycle="2027-01" (SAR absent in 2027-01) MUST NOT zero SAR daily spending (20.0000/day)!
    full_cyc = generate_full_intelligence_report(ds, income_cycle="2027-01")
    ff_cyc = full_cyc["features"]["8_financial_forecasting"]
    assert ff_cyc["currencies"]["SAR"]["scenarios"]["expected"]["daily_variable_rate"] == "20.0000"

    # 2. forecast_days_override=90 MUST NOT stretch Feature 8's MYR cycle_days to 90,
    #    and generate_full_intelligence_report avoids passing scoped Feature 2 report (clean parity with standalone)!
    full_ov = generate_full_intelligence_report(ds, forecast_days_override=90)
    ff_ov = full_ov["features"]["8_financial_forecasting"]
    assert ff_ov["currencies"]["MYR"]["cycle_days"] < 40
    assert ff_ov["warnings"] == []
    # Direct caller passing a forecast_days_override-scoped spending_forecast_report is still safely rejected with warning!
    scoped_sf = forecast_spending(ds, forecast_days_override=90)
    ff_direct_scoped = forecast_financial_position(ds, spending_forecast_report=scoped_sf)
    assert ff_direct_scoped["currencies"]["MYR"]["cycle_days"] < 40
    assert any("forecast_days_override" in w for w in ff_direct_scoped["warnings"])


def test_cycle6_historical_cfg_ccys_cancelled_goal_and_cross_currency_obligation_filter() -> None:
    myr_a = _acct("MYR_B", "MYR")
    usd_a = _acct("USD_B", "USD")
    ob_usd = _ob(
        "OB-USD-1", "loan_payable", "USD", "200.00", counterparty="Friend US", due_date="2027-02-10",
        due_date_history=[DueDateAmendmentRecord("2027-01-10", "2027-02-10")],
    )
    ds = _ds(
        as_of=date(2027, 4, 30),
        accounts=[myr_a, usd_a],
        entries=[
            _entry(myr_a, "M1", date(2027, 1, 10), "income_regular_allowance", "1000.00", balance_after="1000.00", income_cycle="2027-01", flow="incoming", obligations=[ob_usd]),
            _entry(usd_a, "U1", date(2027, 1, 10), "income_additional_allowance", "500.00", balance_after="500.00", income_cycle="2027-01", flow="incoming"),
        ],
        balances={"MYR_B": Decimal("1000.00"), "USD_B": Decimal("500.00")},
        config={
            "future_commitments": [
                {"name": "Later EUR Trip", "currency": "EUR", "amount": "500.00", "expected_date": "2027-05-10", "confirmed_on": "2027-04-05"},
            ],
            "savings_goals": [
                {"goal_id": "g_canc", "name": "Old Goal", "currency": "MYR", "target_amount": "500.00", "allocated_amount": "200.00", "status": "cancelled", "cancelled_on": "2027-04-10"},
            ],
        },
    )
    # Historical as_of 2027-03-31: EUR MUST NOT leak; g_canc (cancelled Apr 10) MUST still be earmarked (200.00)!
    r_mar = forecast_financial_position(ds, as_of_date=date(2027, 3, 31), horizon_cycles=1)
    assert "EUR" not in r_mar["currencies"]
    assert r_mar["currencies"]["MYR"]["starting_position"]["allocated_savings_earmarked"] == "200.00"
    # Current as_of 2027-04-30: g_canc IS cancelled (0.00 earmarked)!
    r_apr = forecast_financial_position(ds, as_of_date=date(2027, 4, 30), horizon_cycles=1)
    assert r_apr["currencies"]["MYR"]["starting_position"]["allocated_savings_earmarked"] == "0.00"

    # Cross-currency obligation under currency="USD" MUST match unfiltered USD ending balance (500 - 200 = 300.00)!
    r_all = forecast_financial_position(ds, as_of_date=date(2027, 1, 31), horizon_cycles=1, expected_income_override={"USD": "0.00", "MYR": "0.00"})
    r_usd = forecast_financial_position(ds, as_of_date=date(2027, 1, 31), currency="USD", horizon_cycles=1, expected_income_override={"USD": "0.00"})
    assert r_all["currencies"]["USD"]["scenarios"]["expected"]["final_projected_balance"] == "300.00"
    assert r_usd["currencies"]["USD"]["scenarios"]["expected"]["final_projected_balance"] == "300.00"
    assert r_usd["currencies"]["USD"]["starting_position"]["outstanding_payables_total"] == "200.00"


def test_cycle6_irregular_dedup_malformed_configs_reimb_clamp_datetime_and_essential_no_id() -> None:
    bank = _acct("MYR_B", "MYR")
    ds = _ds(
        as_of=date(2027, 1, 31),
        accounts=[bank],
        entries=[
            _entry(bank, "T1", date(2027, 1, 1), "income_regular_allowance", "1000.00", balance_after="1000.00", income_cycle="2027-01", flow="incoming"),
            _entry(bank, "PAID-EARLY", date(2027, 1, 31), "purchase", "80.00", balance_after="920.00", income_cycle="2027-01", category="Entertainment", merchant="Exam Board"),
        ],
        balances={"MYR_B": Decimal("1000.00")},
        config={
            "income_cycles": [{"income_cycle": "2027-01", "start_date": "2027-01-01", "end_date": "2027-01-31", "is_complete": True}],
            "savings_goals": 123,  # Malformed non-list container -> must not crash!
            "confirmed_additional_income": [{"name": "Bad", "currency": "MYR", "amount": "NaN", "expected_date": "2027-02-05"}],
            "future_commitments": [
                {"name": "BadAmt", "currency": "MYR", "amount": "TBD", "expected_date": "2027-02-05"},
                {"name": "OverReimb", "currency": "MYR", "amount": "100.00", "reimbursable_amount": "150.00", "expected_date": "2027-02-10", "expected_reimbursement_date": "2027-02-15"},
            ],
            "recurring_schedules": [
                {"name": "BadRec", "currency": "MYR", "amount": "oops", "recurrence": {"frequency": "monthly", "start": "2027-02-05"}},
                # Early-paid irregular date (Feb 2 paid Jan 31 within 2-day lookback) + duplicate dates -> ONLY one Feb 20 charge!
                {"schedule_id": "exam", "name": "Exam Fee", "currency": "MYR", "amount": "80.00", "irregular_dates": ["2027-02-02", "2027-02-02", "2027-02-20", "2027-02-20"], "posted_transaction_ids": ["PAID-EARLY"]},
                # Essential recurring schedule WITHOUT explicit schedule_id -> MUST scale under increased_essential_expenditure!
                {"name": "Tuition Installment", "currency": "MYR", "amount": "200.00", "essential": True, "recurrence": {"frequency": "monthly", "start": "2027-02-12"}},
            ],
        },
    )
    rep = forecast_financial_position(ds, horizon_cycles=1, horizon_days=28, expected_income_override={"MYR": "0.00"}, essential_cost_increase_pct="50")
    myr = rep["currencies"]["MYR"]
    # Hand calculation over 28 days:
    #   Variable spend = 28 * (80/31 = 2.5806) = 72.26 (Education is non-essential -> ess_var_share = 0)
    #   OverReimb clamped to 100.00 (net 0.00); Exam Fee skips Feb 2 (paid Jan 31) and hits ONCE on Feb 20 (-80.00); Tuition (-200.00)
    #   Expected ending = 1000.00 - 72.26 - 80.00 - 200.00 = 647.74
    assert myr["scenarios"]["expected"]["final_projected_balance"] == "647.74"
    assert any(s["schedule_id"] == "exam" and s["occurrence_date"] == "2027-02-02" for s in myr["deduplication_summary"]["skipped_already_posted_schedules"])
    exam_evs = [e for e in myr["upcoming_events"] if e["name"] == "Exam Fee"]
    assert len(exam_evs) == 1 and exam_evs[0]["date"] == "2027-02-20"
    reimbs = [e for e in myr["upcoming_events"] if e["classification"] == "expected_reimbursement"]
    assert len(reimbs) == 1 and reimbs[0]["amount"] == "100.00"
    # Tuition Installment (essential=True, no schedule_id) scales +50% -> -300.00 -> 647.74 - 100.00 = 547.74!
    assert myr["what_if_scenarios"]["increased_essential_expenditure"]["final_projected_balance"] == "547.74"

    # datetime passed as unexpected_expenditure_date MUST fail closed with ValueError!
    with pytest.raises(ValueError):
        forecast_financial_position(ds, unexpected_expenditure_date=datetime(2027, 2, 15, 10, 0))


# ---------------------------------------------------------------------------
# 12. Cycle 8/9 audit regressions (savings capacity, cancelled_on, undated quotes, irreg dedup)
# ---------------------------------------------------------------------------

def test_cycle8_savings_capacity_not_throttled_by_pre_income_intraday_low() -> None:
    bank = _acct("MYR_B", "MYR")
    ds = _ds(
        as_of=date(2027, 1, 31),
        accounts=[bank],
        entries=[
            _entry(bank, "T1", date(2027, 1, 1), "income_regular_allowance", "1000.00", balance_after="1000.00", income_cycle="2027-01", flow="incoming"),
            _entry(bank, "T2", date(2027, 1, 10), "purchase", "310.00", balance_after="690.00", income_cycle="2027-01", merchant="Grocer"),
        ],
        balances={"MYR_B": Decimal("100.00")},
        config={
            "income_cycles": [{"income_cycle": "2027-01", "start_date": "2027-01-01", "end_date": "2027-01-31", "is_complete": True}],
            "savings_goals": [{"goal_id": "g1", "name": "Buffer", "currency": "MYR", "target_amount": "1000.00", "allocated_amount": "0.00", "planned_cycle_contribution": "500.00", "priority": 1}],
        },
    )
    # 1 cycle (31 days): start 100.00 + Day-1 allowance 1000.00 - 31 * 10.00/day = 790.00 ending surplus.
    # Day-1 pre-income intraday low (90.00) MUST NOT throttle end-of-cycle savings capacity (790.00) or 500.00 contribution!
    rep = forecast_financial_position(ds, horizon_cycles=1)
    exp = rep["currencies"]["MYR"]["scenarios"]["expected"]
    assert exp["projected_savings_contribution_capacity"] == "790.00"
    assert exp["total_advisory_savings_allocated"] == "500.00"
    assert exp["final_projected_unallocated_liquidity"] == "290.00"
    assert exp["shortfall_date"] is None


def test_cycle8_historical_cancelled_on_undated_quote_and_input_validation() -> None:
    bank = _acct("MYR_B", "MYR")
    ds = _ds(
        as_of=date(2027, 4, 30),
        accounts=[bank],
        entries=[
            _entry(bank, "T1", date(2027, 1, 1), "income_regular_allowance", "1000.00", balance_after="1000.00", income_cycle="2027-01", flow="incoming"),
        ],
        balances={"MYR_B": Decimal("1000.00")},
        config={
            "income_cycles": [{"income_cycle": "2027-01", "start_date": "2027-01-01", "end_date": "2027-01-31", "is_complete": True}],
            "future_commitments": [
                {"name": "LaterCancelledTrip", "currency": "MYR", "amount": "200.00", "expected_date": "2027-02-15", "status": "cancelled", "cancelled_on": "2027-04-10"},
                {"name": "BlankCcy", "currency": "   ", "amount": "10.00", "expected_date": "2027-02-10"},
            ],
            "income_schedules": [
                {"schedule_id": "inc_c", "name": "LaterCancelledStipend", "currency": "MYR", "amount": "800.00", "status": "cancelled", "cancelled_on": "2027-04-10", "recurrence": {"frequency": "monthly", "start": "2027-02-05", "day_of_month": 5}},
            ],
            "future_locations": [
                {"country": "Japan", "currency": "MYR", "start_date": "2027-02-01", "end_date": "2027-02-05", "daily_budget_override": "50.00", "status": "cancelled", "cancelled_on": "2027-04-10"},
            ],
            "savings_goals": [
                # Undated inline quote MUST be rejected on historical as_of_date < dataset.as_of_date!
                {"goal_id": "g_q", "name": "Laptop", "currency": "MYR", "target_amount": "1000.00", "allocated_amount": "0.00", "planned_cycle_contribution": "100.00", "current_quote_amount": "1500.00"},
            ],
        },
    )
    rep = forecast_financial_position(ds, as_of_date=date(2027, 1, 31), horizon_cycles=1, horizon_days=28)
    # Whitespace-only currency MUST NOT emit phantom "" currency key!
    assert list(rep["currencies"].keys()) == ["MYR"]
    myr = rep["currencies"]["MYR"]
    ev_names = {e["name"] for e in myr["upcoming_events"]}
    # Items cancelled on 2027-04-10 MUST remain active as of 2027-01-31!
    assert "LaterCancelledTrip" in ev_names
    assert "LaterCancelledStipend" in ev_names
    assert any(p["country"] == "Japan" for p in myr["inflation_and_geography"]["confirmed_future_location_periods"])
    # Hand calculation: start 1000 + stipend 800 - trip 200 - Japan (5 * 50 = 250) - advisory savings 100 = 1250.00
    assert myr["scenarios"]["expected"]["final_projected_unallocated_liquidity"] == "1250.00"
    # Auto-triggered Feature 4 MUST reject undated inline quote for historical as_of < dataset.as_of!
    gp = myr["scenarios"]["expected"]["savings_goal_projections"][0]
    assert gp["repricing_scenario"] is None or gp["repricing_scenario"]["revised_target"] == "1000.00"

    # datetime passed as as_of_date MUST fail closed with ValueError!
    with pytest.raises(ValueError):
        forecast_financial_position(ds, as_of_date=datetime(2027, 1, 31, 12, 0))


def test_cycle8_malformed_negative_recurring_and_irregular_commitment_dedup() -> None:
    bank = _acct("MYR_B", "MYR")
    ds = _ds(
        as_of=date(2027, 1, 31),
        accounts=[bank],
        entries=[
            _entry(bank, "T1", date(2027, 1, 1), "income_regular_allowance", "1000.00", balance_after="1000.00", income_cycle="2027-01", flow="incoming"),
            _entry(bank, "S1", date(2026, 12, 15), "subscription_individual", "50.00", balance_after="950.00", income_cycle="2026-12", category="Subscriptions", merchant="Netflix"),
            _entry(bank, "S2", date(2027, 1, 15), "subscription_individual", "50.00", balance_after="900.00", income_cycle="2027-01", category="Subscriptions", merchant="Netflix"),
            _entry(bank, "PAID-EXAM", date(2027, 1, 31), "purchase", "80.00", balance_after="820.00", income_cycle="2027-01", category="Subscriptions", merchant="Exam"),
        ],
        balances={"MYR_B": Decimal("1000.00")},
        config={
            "income_cycles": [{"income_cycle": "2027-01", "start_date": "2027-01-01", "end_date": "2027-01-31", "is_complete": True}],
            "recurring_schedules": [
                # Malformed negative amount with positive personal_amount -> NEVER becomes +50.00 phantom inflow; reconciles cleanly!
                {"schedule_id": "bad_neg", "name": "BadNeg", "currency": "MYR", "amount": "-50.00", "personal_amount": "50.00", "recurrence": {"frequency": "monthly", "start": "2027-02-05"}},
                # Malformed negative amount alone -> completely skipped (zero events)
                {"schedule_id": "bad_neg_only", "name": "BadNegOnly", "currency": "MYR", "amount": "-30.00", "recurrence": {"frequency": "monthly", "start": "2027-02-06"}},
                # Malformed unparseable amount for Netflix -> MUST NOT suppress canonical Netflix subscription (-50.00)!
                {"name": "Netflix", "currency": "MYR", "amount": "oops", "recurrence": {"frequency": "monthly", "start": "2027-02-15"}},
                # Irregular schedule: Feb 2 paid early on Jan 31; Feb 20 superseded by linked commitment below!
                {"schedule_id": "exam1", "name": "Exam Fee", "currency": "MYR", "amount": "80.00", "irregular_dates": ["2027-02-02", "2027-02-20"], "posted_transaction_ids": ["PAID-EXAM"]},
            ],
            "future_commitments": [
                # Linked to early-paid irregular date Feb 2 -> MUST be skipped as schedule_already_posted_exam1!
                {"name": "Exam Feb 2 Confirmed", "currency": "MYR", "amount": "80.00", "expected_date": "2027-02-02", "schedule_id": "exam1"},
                # Linked to upcoming irregular date Feb 20 -> supersedes irregular -80.00 with confirmed -85.00!
                {"name": "Exam Feb 20 Confirmed", "currency": "MYR", "amount": "85.00", "expected_date": "2027-02-20", "schedule_id": "exam1"},
            ],
        },
    )
    rep = forecast_financial_position(ds, horizon_cycles=1, horizon_days=28, expected_income_override={"MYR": "0.00"})
    myr = rep["currencies"]["MYR"]
    ev_pairs = [(e["name"], e["amount"]) for e in myr["upcoming_events"]]
    # Canonical Netflix (-50.00) preserved; BadNeg is strictly outflow (-50.00, NEVER +50.00); BadNegOnly excluded; Exam deduped!
    assert ("Netflix", "-50.00") in ev_pairs
    assert ("BadNeg", "-50.00") in ev_pairs
    assert not any(n == "BadNeg" and Decimal(a) > 0 for n, a in ev_pairs)
    assert not any(n == "BadNegOnly" for n, _ in ev_pairs)
    assert not any(n == "Exam Fee" for n, _ in ev_pairs)
    assert ("Exam Feb 20 Confirmed", "-85.00") in ev_pairs
    assert not any(n == "Exam Feb 2 Confirmed" for n, _ in ev_pairs)
    assert any(s["reason"] == "schedule_already_posted_exam1" for s in myr["deduplication_summary"]["skipped_or_paid_commitments"])
    assert any(s["schedule_id"] == "exam1" and s["occurrence_date"] == "2027-02-20" for s in myr["deduplication_summary"]["suppressed_duplicate_recurring"])
    assert myr["reconciliation"]["all_invariants_reconciled"] is True
    # Hand calculation: 1000.00 - 50.00 (Netflix) - 50.00 (BadNeg personal_amount) - 85.00 (Exam Feb 20) = 815.00
    assert myr["scenarios"]["expected"]["final_projected_balance"] == "815.00"


# ---------------------------------------------------------------------------
# 13. Cycle 10/11 audit regressions (ended/stopped/paid schedule alignment & settled obligation dedup)
# ---------------------------------------------------------------------------

def test_cycle10_ended_stopped_paid_schedules_and_settled_obligation_commitment_dedup() -> None:
    bank = _acct("MYR_B", "MYR")
    ob_paid = _ob(
        "OB-PAID-1", "payable_shared", "MYR", "100.00", counterparty="Ali", due_date="2027-02-15",
        due_date_history=[DueDateAmendmentRecord("2027-01-01", "2027-02-15")],
        settlements=[SettlementPaymentRecord("S-PAY-1", Decimal("100.00"), "2027-01-20", "12:00:00", "Malaysia")],
        status="RESOLVED",
    )
    entries = [
        _entry(bank, "T1", date(2027, 1, 1), "income_regular_allowance", "1000.00", balance_before="0.00", balance_after="1000.00", income_cycle="2027-01", flow="incoming", obligations=[ob_paid]),
        _entry(bank, "T2", date(2027, 1, 20), "shared_payment_repayment_paid", "100.00", balance_before="1000.00", balance_after="900.00", income_cycle="2027-01"),
    ]
    ds = _ds(
        as_of=date(2027, 1, 31),
        accounts=[bank],
        entries=entries,
        balances={"MYR_B": Decimal("900.00")},
        config={
            "income_cycles": [{"income_cycle": "2027-01", "start_date": "2027-01-01", "end_date": "2027-01-31", "is_complete": True}],
            "recurring_schedules": [
                {"name": "EndedPlan", "currency": "MYR", "amount": "60.00", "status": "ended", "ended_on": "2027-01-10", "recurrence": {"frequency": "monthly", "start": "2027-02-05"}},
                {"name": "StoppedPlan", "currency": "MYR", "amount": "70.00", "status": "stopped", "recurrence": {"frequency": "monthly", "start": "2027-02-05"}},
                {"name": "InactivePlan", "currency": "MYR", "amount": "80.00", "status": "inactive", "recurrence": {"frequency": "monthly", "start": "2027-02-05"}},
                {"name": "PaidSched", "currency": "MYR", "amount": "50.00", "status": "paid", "paid_date": "2027-01-20", "recurrence": {"frequency": "monthly", "start": "2027-02-05"}},
                {"name": "SettledSched", "currency": "MYR", "amount": "40.00", "status": "settled", "settled_on": "2027-01-20", "recurrence": {"frequency": "monthly", "start": "2027-02-06"}},
                # Cancelled with post-cutoff ended_on -> MUST remain active as of 2027-01-31!
                {"name": "FutureEndedPlan", "currency": "MYR", "amount": "50.00", "status": "cancelled", "ended_on": "2027-03-15", "recurrence": {"frequency": "monthly", "start": "2027-02-10"}},
            ],
            "future_commitments": [
                # References already-settled canonical obligation OB-PAID-1 -> MUST NOT double-deduct as of Jan 31!
                {"name": "Repay Ali", "currency": "MYR", "amount": "100.00", "expected_date": "2027-02-15", "obligation_id": "OB-PAID-1"},
            ],
        },
    )
    # As of 2027-01-31: ONLY FutureEndedPlan (-50.00) fires; all ended/stopped/inactive/paid/settled schedules
    # AND the already-settled OB-PAID-1 commitment are excluded! Hand calc: 900.00 - 50.00 = 850.00
    rep_jan31 = forecast_financial_position(ds, as_of_date=date(2027, 1, 31), horizon_cycles=1, horizon_days=28, expected_income_override={"MYR": "0.00"})
    myr31 = rep_jan31["currencies"]["MYR"]
    assert [(e["name"], e["amount"]) for e in myr31["upcoming_events"]] == [("FutureEndedPlan", "-50.00")]
    assert myr31["scenarios"]["expected"]["final_projected_balance"] == "850.00"
    assert any(s["reason"] == "already_settled_obligation_OB-PAID-1" for s in myr31["deduplication_summary"]["skipped_or_paid_commitments"])

    # Historical as of 2027-01-15 (BEFORE OB-PAID-1 was settled on Jan 20):
    #   Starting balance = 1000.00; OB-PAID-1 IS open (-100.00 on Feb 15); Repay Ali skipped via open_ob_ids;
    #   PaidSched/SettledSched/FutureEndedPlan (completed/ended AFTER Jan 15!) remain active!
    #   Hand calc (Jan 16..Feb 15, 31d): 1000 - 50 (PaidSched Feb 5) - 40 (SettledSched Feb 6) - 50 (FutureEndedPlan Feb 10) - 100 (OB-PAID-1 Feb 15) = 760.00
    rep_jan15 = forecast_financial_position(ds, as_of_date=date(2027, 1, 15), horizon_cycles=1, horizon_days=31, expected_income_override={"MYR": "0.00"})
    assert rep_jan15["currencies"]["MYR"]["scenarios"]["expected"]["final_projected_balance"] == "760.00"


def test_cycle12_currency_filter_invariance_and_bad_neg_commitment_dedup() -> None:
    myr_a = _acct("MYR_B", "MYR")
    pkr_a = _acct("PKR_B", "PKR")
    ds = _ds(
        as_of=date(2027, 1, 31),
        accounts=[myr_a, pkr_a],
        entries=[
            _entry(myr_a, "M1", date(2027, 1, 1), "income_regular_allowance", "1000.00", balance_after="1000.00", income_cycle="2027-01", flow="incoming"),
            _entry(pkr_a, "P1", date(2027, 1, 1), "income_regular_allowance", "100000.00", balance_after="100000.00", income_cycle="2027-01", flow="incoming"),
        ],
        balances={"MYR_B": Decimal("1000.00"), "PKR_B": Decimal("100000.00")},
        config={
            # Currency-ambiguous scalar future_location override on a multi-currency dataset MUST be rejected even under currency="PKR"!
            "future_locations": [
                {"country": "Japan", "start_date": "2027-02-01", "end_date": "2027-02-10", "daily_budget_override": "100.00"},
            ],
            "recurring_schedules": [
                # Negative gross with explicit positive personal_amount MUST stay keyed as schedule_id="bad_neg" so linked commitment supersedes it!
                {"schedule_id": "bad_neg", "name": "BadNeg", "currency": "MYR", "amount": "-50.00", "personal_amount": "50.00", "recurrence": {"frequency": "monthly", "start": "2027-02-05"}},
            ],
            "future_commitments": [
                {"name": "BadNeg Confirmed", "currency": "MYR", "amount": "55.00", "expected_date": "2027-02-05", "schedule_id": "bad_neg"},
            ],
        },
    )
    r_all = forecast_financial_position(ds, horizon_cycles=1, horizon_days=20, expected_income_override={"MYR": "0.00", "PKR": "0.00"})
    r_pkr = forecast_financial_position(ds, currency="PKR", horizon_cycles=1, horizon_days=20, expected_income_override={"PKR": "0.00"})
    # Currency-filter invariance: PKR stays 100000.00 in BOTH unfiltered and currency="PKR" calls!
    assert r_all["currencies"]["PKR"]["scenarios"]["expected"]["final_projected_balance"] == "100000.00"
    assert r_pkr["currencies"]["PKR"]["scenarios"]["expected"]["final_projected_balance"] == "100000.00"
    # Commitment linked to bad_neg supersedes it ONCE (1000 - 55 = 945.00, NOT double-counted 895.00!)
    assert r_all["currencies"]["MYR"]["scenarios"]["expected"]["final_projected_balance"] == "945.00"


# ---------------------------------------------------------------------------
# 14. Cycle 14/15 audit regressions (cross-feature status alignment, cross-ccy invariance, transit)
# ---------------------------------------------------------------------------

def test_cycle14_cross_feature_historical_schedule_alignment_cross_ccy_invariance_and_transit() -> None:
    bank = _acct("MYR_B", "MYR")
    ob_usd = _ob("OB-USD-X", "loan_payable", "USD", "200.00", counterparty="Friend US", due_date="2027-02-10")
    entries = [
        _entry(bank, "T_INC", date(2027, 1, 1), "income_regular_allowance", "1000.00", balance_before="0.00", balance_after="1000.00", income_cycle="2027-01", flow="incoming", obligations=[ob_usd]),
        _entry(bank, "T_RENT", date(2027, 1, 5), "purchase", "600.00", balance_before="1000.00", balance_after="400.00", income_cycle="2027-01", category="Housing", merchant="Landlord"),
        _entry(bank, "S1", date(2026, 12, 15), "subscription_individual", "50.00", balance_before="450.00", balance_after="400.00", income_cycle="2026-12", category="Subscriptions", merchant="Netflix"),
        _entry(bank, "S2", date(2027, 1, 15), "subscription_individual", "50.00", balance_before="400.00", balance_after="350.00", income_cycle="2027-01", category="Subscriptions", merchant="Netflix"),
    ]
    ds = _ds(
        as_of=date(2027, 4, 30),
        accounts=[bank],
        entries=entries,
        balances={"MYR_B": Decimal("1000.00")},
        config={
            "income_cycles": [{"income_cycle": "2027-01", "start_date": "2027-01-01", "end_date": "2027-01-30", "is_complete": True}],
            "recurring_schedules": [
                # Marked completed AFTER historical cutoff (2027-03-15 > 2027-01-30) -> T_RENT MUST NOT leak into daily_variable_rate!
                {"schedule_id": "rent1", "name": "Rent", "currency": "MYR", "amount": "600.00", "category": "Housing", "completed": True, "completed_on": "2027-03-15", "posted_transaction_ids": ["T_RENT"], "recurrence": {"frequency": "monthly", "start": "2027-01-05", "day_of_month": 5}},
            ],
            "subscriptions": [
                # American spelling `canceled_on` AFTER historical cutoff -> Netflix MUST remain active as of 2027-01-30!
                {"service_key": "netflix", "currency": "MYR", "status": "canceled", "canceled_on": "2027-03-15"},
            ],
            # Currency-ambiguous scalar future_location on a dataset with a cross-currency USD obligation MUST stay rejected even under currency="MYR"!
            "future_locations": [
                {"country": "Japan", "start_date": "2027-02-01", "end_date": "2027-02-05", "daily_budget_override": "100.00"},
            ],
            # Feature 7 transit trip_type / "In Transit" status MUST NOT deduct full destination living-cost days!
            "travel_trips": [
                {"trip_id": "TR-LAY", "country": "Bulgaria", "currency": "MYR", "trip_type": "transit", "start_date": "2027-02-06", "end_date": "2027-02-06", "daily_budget_override": "100.00"},
                {"trip_id": "TR-FLY", "country": "In Transit", "currency": "MYR", "status": "In Transit", "start_date": "2027-02-07", "end_date": "2027-02-07", "daily_budget_override": "100.00"},
            ],
        },
    )
    r_all = forecast_financial_position(ds, as_of_date=date(2027, 1, 30), horizon_cycles=1, horizon_days=30, expected_income_override={"MYR": "0.00"})
    r_myr = forecast_financial_position(ds, as_of_date=date(2027, 1, 30), currency="MYR", horizon_cycles=1, horizon_days=30, expected_income_override={"MYR": "0.00"})
    # Starting balance as of 2027-01-30 = 350.00 (T_RENT=600 excluded from variable spend -> daily_var=0.0000!)
    # Upcoming outflows: Rent (-600.00 on Feb 5) + Netflix (-50.00 on Feb 15); ZERO Japan leak & ZERO transit layover deduction!
    # Hand calc: 350.00 - 600.00 - 50.00 = -300.00 (NOT -900.00 double-counted Rent, NOT -800.00 leaked Japan!)
    for rep in (r_all, r_myr):
        myr = rep["currencies"]["MYR"]
        assert myr["scenarios"]["expected"]["daily_variable_rate"] == "0.0000"
        assert myr["inflation_and_geography"]["confirmed_future_location_periods"] == []
        assert myr["scenarios"]["expected"]["final_projected_balance"] == "-300.00"


def test_cycle16_date_first_cancellations_insufficient_data_reuse_padded_ccy_and_location_shortfall_rollup() -> None:
    bank = _acct("MYR_B", "MYR")
    # 1. Zero-transaction dataset: valid `insufficient_data` spending_forecast_report MUST be accepted without warning!
    ds_empty = _ds(
        as_of=date(2027, 1, 31),
        accounts=[bank],
        entries=[],
        balances={"MYR_B": Decimal("1000.00")},
        config={
            # Date-only cancellations/completions (NO status key!) MUST all be respected as of 2027-01-31:
            "recurring_schedules": [
                {"schedule_id": "old_gym", "name": "Old Gym", "currency": " myr ", "amount": "50.00", "cancelled_on": "2027-01-10", "recurrence": {"frequency": "monthly", "start": "2027-01-05"}},
            ],
            "future_commitments": [
                {"name": "AlreadyPaid", "currency": " myr ", "amount": "200.00", "expected_date": "2027-02-10", "paid_date": "2027-01-25"},
                {"name": "BigRent", "currency": " myr ", "amount": "300.00", "expected_date": "2027-02-15", "category": "Rent"},
            ],
            "income_schedules": [
                {"schedule_id": "inc_end", "name": "EndedStipend", "currency": " myr ", "amount": "400.00", "ended_on": "2027-01-15", "recurrence": {"frequency": "monthly", "start": "2027-01-05"}},
            ],
            "savings_goals": [
                {"goal_id": "g_old", "name": "OldGoal", "currency": " myr ", "target_amount": "500.00", "allocated_amount": "100.00", "cancelled_on": "2027-01-20"},
            ],
            "future_locations": [
                {"country": "CancelledTrip", "currency": " myr ", "start_date": "2027-02-01", "end_date": "2027-02-05", "daily_budget_override": "100.00", "cancelled_on": "2027-01-20"},
                {"country": "TokyoStay", "currency": " myr ", "start_date": "2027-02-01", "end_date": "2027-02-20", "daily_budget_override": "100.00"},
            ],
        },
    )
    sf_empty = forecast_spending(ds_empty)
    assert sf_empty["status"] == "insufficient_data"
    rep = forecast_financial_position(ds_empty, spending_forecast_report=sf_empty, horizon_cycles=1, horizon_days=20)
    assert rep["warnings"] == []
    myr = rep["currencies"]["MYR"]
    # Date-only cancellations skipped: OldGoal NOT earmarked (0.00); Old Gym, AlreadyPaid, EndedStipend, CancelledTrip all skipped!
    assert myr["starting_position"]["allocated_savings_earmarked"] == "0.00"
    assert [(e["name"], e["amount"]) for e in myr["upcoming_events"]] == [("BigRent", "-300.00")]
    # Padded currency " myr " honored for TokyoStay (100/day) and BigRent (-300):
    #   Day 11 (2027-02-11): 1000 - 11*100 = -100.00 -> first shortfall = 2027-02-11!
    #   shortfall_contributors MUST aggregate daily TokyoStay into ONE single row ("1100.00", date="through_2027-02-11")!
    exp = myr["scenarios"]["expected"]
    assert exp["shortfall_date"] == "2027-02-11"
    assert exp["final_projected_balance"] == "-1300.00"  # 1000 - 20*100 - 300
    assert len(exp["shortfall_contributors"]) == 1
    assert exp["shortfall_contributors"][0]["amount"] == "1100.00"
    assert exp["shortfall_contributors"][0]["date"] == "through_2027-02-11"

    # 2. Fixed-term `status="ended"` schedules with `recurrence.end_mode=="on_date"` and `end_date > as_of`
    #    MUST remain active historically as of 2027-01-31 (matching Feature 3 subscriptions.py)!
    ds_term = _ds(
        as_of=date(2027, 4, 30),
        accounts=[bank],
        entries=[_entry(bank, "T1", date(2027, 1, 1), "income_regular_allowance", "1000.00", balance_after="1000.00", income_cycle="2027-01", flow="incoming")],
        balances={"MYR_B": Decimal("1000.00")},
        config={
            "income_cycles": [{"income_cycle": "2027-01", "start_date": "2027-01-01", "end_date": "2027-01-31", "is_complete": True}],
            "recurring_schedules": [
                {"schedule_id": "lease_term", "service_key": "lease_term", "name": "Term Lease", "currency": "MYR", "amount": "200.00", "status": "ended", "recurrence": {"frequency": "monthly", "start": "2027-02-10", "day_of_month": 10, "end_mode": "on_date", "end_date": "2027-03-31"}},
            ],
            "income_schedules": [
                {"schedule_id": "grant_term", "name": "Term Grant", "currency": "MYR", "amount": "500.00", "status": "ended", "recurrence": {"frequency": "monthly", "start": "2027-02-05", "day_of_month": 5, "end_mode": "on_date", "end_date": "2027-03-31"}},
            ],
        },
    )
    rep_term = forecast_financial_position(ds_term, as_of_date=date(2027, 1, 31), horizon_cycles=2, horizon_days=60)
    # 2 occurrences each (Feb & Mar): 1000 + 2*500 - 2*200 = 1600.00!
    assert rep_term["currencies"]["MYR"]["scenarios"]["expected"]["final_projected_balance"] == "1600.00"










