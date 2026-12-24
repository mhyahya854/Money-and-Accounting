"""Feature 5 (Budget Recommendations — Actual Budget Integration) focused regression suite.

Verifies:
1. Actual Budget adapted primitives (`weekly-average.ts`, `schedule-template.ts`,
   `category-template-context.ts`, `goal-template.ts`).
2. Required synthetic reconciliations (RM 2,000 constrained discretionary example + essential deficit).
3. Historical `as_of_date` isolation, unknown target cycles, irregular/cross-year/overrun cycles.
4. Strict income & available funding separation (regular vs additional, gifts, transfers, loans,
   reimbursements, held funds, earmarked savings, missing history, no opening-balance double-count).
5. Historical spending baselines (pre-existence exclusion vs genuine zero spend, cycle-length
   normalization, new categories, shared/refunds, one-time outlier resistance).
6. Confirmed recurring commitments, already-paid deduplication, annual/quarterly schedules,
   cancelled & uncertain renewals, non-essential subscription classification.
7. Guarded category- and country-specific Feature 4 inflation integration without double-counting.
8. Debts, refundable deposits, held funds, undated obligations, historical limitations,
   savings goal caps/priorities/fully-funded/repricing, owner-approved zero budgets, overspending.
9. JSON, self-contained HTML/SVG, derived Excel + native chart parity, CLI, and read-only workbooks.
"""

from __future__ import annotations

import copy
import hashlib
import json
import sys
from datetime import date, time
from decimal import Decimal
from pathlib import Path

import openpyxl
import pytest

SCRIPTS_DIR = Path(__file__).resolve().parents[1]
if str(SCRIPTS_DIR) not in sys.path:
    sys.path.insert(0, str(SCRIPTS_DIR))

from accounting_core.intelligence import (
    BudgetAllocationRequest,
    PostedScheduleTransaction,
    RecurConfig,
    ScheduleOccurrenceLookup,
    ScheduleSpec,
    TxEntry,
    allocate_cent_exact,
    analyze_debts,
    analyze_personal_inflation,
    analyze_subscriptions,
    build_dataset_from_records,
    compute_priority_budget_allocations,
    evaluate_cycle_schedule_outflow,
    export_full_report_bundle,
    find_settled_occurrences,
    generate_full_intelligence_report,
    get_weekly_average_window,
    load_intelligence_dataset,
    recommend_budgets,
    save_intelligence_config,
    select_category_history_cycles,
    trim_weekly_average_window,
)
from accounting_core.models import AccountRecord, ObligationRecord, SettlementPaymentRecord, TransactionItem, TransactionRecord


def _acc(
    aid: str = "A006",
    name: str = "Maybank",
    ccy: str = "MYR",
    opened: str = "2026-12-21",
) -> AccountRecord:
    return AccountRecord(
        account_id=aid,
        institution=name,
        account_name="Main",
        display_name=name,
        currency=ccy,
        account_type="Bank",
        status="Active",
        date_added=opened,
        actual_opening_date=opened,
        relative_folder=f"Accounts/{name}",
    )


def _tx(
    tx_id: str,
    acc: AccountRecord,
    ttype: str,
    dt: date,
    cyc: str,
    amt: str,
    *,
    cat: str = "Basic Needs",
    sub: str = "Groceries",
    desc: str = "Item",
    merchant: str | None = None,
    country: str = "Malaysia",
    bal_before: str = "5000.00",
    bal_after: str | None = None,
    flow: str = "",
    items: list[TransactionItem] | None = None,
    obligations: list[ObligationRecord] | None = None,
    related_ids: list[str] | None = None,
    product_key: str | None = None,
    unit_qty: str | None = None,
    unit_uom: str | None = None,
    brand: str | None = None,
    metadata_provenance: dict | None = None,
    item_note: str | None = None,
) -> TxEntry:
    v_amt = Decimal(amt)
    b0 = Decimal(bal_before)
    if bal_after is not None:
        b1 = Decimal(bal_after)
    else:
        is_in = ttype.startswith("income_") or ttype in (
            "gift_monetary_received",
            "loan_borrowed",
            "shared_payment_reimbursement",
            "shared_payment_advance_received",
            "loan_repayment_received",
            "deposit_returned",
            "deposit_received",
            "refund_full",
            "refund_partial",
        ) or flow == "incoming"
        b1 = b0 + v_amt if is_in else (b0 if flow == "non_monetary" else b0 - v_amt)
    if items is None:
        items = [
            TransactionItem(
                description=desc,
                category=cat,
                subcategory=sub,
                pre_tax_price=v_amt,
                tax_amount=Decimal("0.00"),
                final_price=v_amt,
                tax_mode="exempt",
                product_key=product_key,
                unit_quantity=Decimal(unit_qty) if unit_qty else None,
                unit_of_measure=unit_uom,
                brand=brand,
                note=item_note,
            )
        ]
    rec = TransactionRecord(
        transaction_id=tx_id,
        account_id=acc.account_id,
        account_display_name=acc.display_name,
        currency=acc.currency,
        transaction_type=ttype,
        flow_direction=flow,
        title=desc,
        summary_description=desc,
        primary_category=cat,
        primary_subcategory=sub,
        merchant=merchant or desc,
        local_date=dt,
        local_time=time(10, 0),
        country=country,
        income_cycle=cyc,
        items=items,
        verified_total=v_amt,
        balance_before=b0,
        balance_after=b1,
        obligations=obligations or [],
        related_transaction_ids=related_ids or [],
        metadata_provenance=metadata_provenance or {},
    )
    return TxEntry(rec, acc, dt.year, f"Accounts/{acc.institution}/{dt.year}/{dt.year}.xlsx")


# =============================================================================
# 1. Actual Budget Adapted Primitives
# =============================================================================


def test_actual_budget_budgeting_primitives() -> None:
    """Verify weekly-average trimming, schedule settledOccurrences, and cent-exact priority allocation."""
    # weekly-average.ts: getWeeklyAverageWindow + trimWeeklyAverageWindow
    w_past = get_weekly_average_window(date(2027, 4, 1), 4, date(2027, 4, 15))
    assert w_past.start == date(2027, 3, 4)
    assert w_past.end == date(2027, 3, 31)
    assert w_past.num_weeks == 4

    # Budgeting ahead (period_start > today) caps at yesterday, excluding today/future
    w_ahead = get_weekly_average_window(date(2027, 5, 1), 3, date(2027, 4, 15))
    assert w_ahead.end == date(2027, 4, 14)
    assert w_ahead.start == date(2027, 3, 25)
    assert w_ahead.num_weeks == 3

    # Trimming before category existed keeps the week containing first_activity_date
    trimmed = trim_weekly_average_window(w_past, date(2027, 3, 20))
    assert trimmed is not None
    assert trimmed.num_weeks == 2  # 12 days -> ceil(12/7) = 2 weeks
    assert trimmed.start == date(2027, 3, 18)
    assert trimmed.end == date(2027, 3, 31)
    assert trim_weekly_average_window(w_past, None) is None
    assert trim_weekly_average_window(w_past, date(2027, 4, 1)) is None

    # Irregular income cycles trimming
    cycles = [
        {"income_cycle": "C1", "start_date": date(2027, 1, 1), "end_date": date(2027, 1, 30)},
        {"income_cycle": "C2", "start_date": date(2027, 1, 31), "end_date": date(2027, 2, 27)},
        {"income_cycle": "C3", "start_date": date(2027, 2, 28), "end_date": date(2027, 3, 30)},
    ]
    kept = select_category_history_cycles(cycles, date(2027, 2, 10))
    assert [c["income_cycle"] for c in kept] == ["C2", "C3"]
    assert select_category_history_cycles(cycles, None) == []

    # schedule-template.ts: ScheduleOccurrenceLookup, find_settled_occurrences, evaluate_cycle_schedule_outflow
    rent = ScheduleSpec(
        schedule_id="sched_rent",
        name="Apartment Rent",
        currency="MYR",
        amount=Decimal("1000.00"),
        date_rule=RecurConfig(frequency="monthly", start=date(2027, 1, 25), interval=1, day_of_month=25),
        cadence="monthly",
        category="Housing",
    )
    lookup = ScheduleOccurrenceLookup(rent, [(date(2027, 1, 1), date(2027, 6, 30))])
    assert lookup.between(date(2027, 2, 1), date(2027, 4, 30)) == [date(2027, 2, 25), date(2027, 3, 25), date(2027, 4, 25)]

    # Early payment on Feb 18 settles Feb 25 inside cycle [Feb 20, Mar 19] -> NOT due again
    ev_early = evaluate_cycle_schedule_outflow(
        rent,
        cycle_start=date(2027, 2, 20),
        cycle_end=date(2027, 3, 19),
        as_of_date=date(2027, 2, 22),
        posted_transactions=[PostedScheduleTransaction("sched_rent", date(2027, 2, 18), "T1", Decimal("1000.00"))],
    )
    assert ev_early.settled_early_dates == (date(2027, 2, 25),)
    assert ev_early.unpaid_dates == ()
    assert ev_early.upcoming_expected_amount == Decimal("0.00")
    assert ev_early.total_cycle_requirement == Decimal("0.00")

    # Late payment of Jan 25 rent paid on Feb 22 (inside Feb 20..Mar 19) is nearer Feb 25? Wait: Feb 22 is 3d from Feb 25 vs 28d from Jan 25.
    # A late payment of Jan 25 paid on Feb 2 (8d from Jan 25 vs 23d from Feb 25) does NOT settle Feb 25!
    ev_late_prior = evaluate_cycle_schedule_outflow(
        rent,
        cycle_start=date(2027, 2, 1),
        cycle_end=date(2027, 2, 28),
        as_of_date=date(2027, 2, 15),
        posted_transactions=[PostedScheduleTransaction("sched_rent", date(2027, 2, 2), "T_LATE", Decimal("1000.00"))],
    )
    assert ev_late_prior.settled_in_cycle_dates == ()
    assert ev_late_prior.unpaid_dates == (date(2027, 2, 25),)
    assert ev_late_prior.upcoming_expected_amount == Decimal("1000.00")

    # Partial payments near same biweekly occurrence settle it ONCE (other occurrence remains unpaid)
    biwk = ScheduleSpec(
        schedule_id="sched_biwk",
        name="Biweekly Bill",
        currency="MYR",
        amount=Decimal("100.00"),
        date_rule=RecurConfig(frequency="weekly", start=date(2027, 1, 1), interval=2),
        cadence="biweekly",
        category="Housing",
    )
    settled_biwk, _ = find_settled_occurrences(
        biwk,
        [
            PostedScheduleTransaction("sched_biwk", date(2027, 1, 14), "P1", Decimal("50.00")),
            PostedScheduleTransaction("sched_biwk", date(2027, 1, 16), "P2", Decimal("50.00")),
        ],
        date(2027, 1, 10),
        date(2027, 1, 31),
    )
    assert settled_biwk == {date(2027, 1, 15)}  # Jan 29 still unpaid!

    # Cent-exact largest-remainder allocation (100.00 split 3 ways -> 33.34 + 33.33 + 33.33 == 100.00)
    parts = allocate_cent_exact(Decimal("100.00"), [Decimal("1"), Decimal("1"), Decimal("1")])
    assert parts == [Decimal("33.34"), Decimal("33.33"), Decimal("33.33")]
    assert sum(parts, Decimal("0.00")) == Decimal("100.00")

    # Priority allocation + dryRun separation + bounded remainder with limit & termination guard
    reqs = [
        BudgetAllocationRequest("ess", priority=0, requested_amount=Decimal("600.00")),
        BudgetAllocationRequest("disc_a", priority=1, requested_amount=Decimal("300.00"), remainder_weight=Decimal("1"), limit_amount=Decimal("350.00")),
        BudgetAllocationRequest("disc_b", priority=1, requested_amount=Decimal("300.00"), remainder_weight=Decimal("1")),
    ]
    dry = compute_priority_budget_allocations(reqs, Decimal("800.00"), dry_run=True)
    assert dry.total_unconstrained_need == Decimal("1200.00")
    assert dry.total_funded == Decimal("1200.00")

    constrained = compute_priority_budget_allocations(reqs, Decimal("800.00"), dry_run=False)
    assert constrained.total_funded == Decimal("800.00")
    assert constrained.total_unfunded_shortfall == Decimal("400.00")
    by_id = {x.item_id: x for x in constrained.items}
    assert by_id["ess"].funded_amount == Decimal("600.00")
    assert by_id["disc_a"].funded_amount == Decimal("100.00")
    assert by_id["disc_b"].funded_amount == Decimal("100.00")

    # Surplus distributed by remainder_weight respecting disc_a's 350.00 limit (excess overflows to disc_b)
    surplus = compute_priority_budget_allocations(reqs, Decimal("1400.00"), dry_run=False)
    s_id = {x.item_id: x for x in surplus.items}
    assert s_id["disc_a"].total_allocated == Decimal("350.00")  # capped at limit!
    assert s_id["disc_b"].total_allocated == Decimal("450.00")  # absorbed remaining 150.00!
    assert surplus.total_allocated == Decimal("1400.00")
    assert surplus.unallocated_funds == Decimal("0.00")


# =============================================================================
# 2. Required Synthetic Reconciliation & Deficit Scenarios (Section 15)
# =============================================================================


def test_required_synthetic_reconciliation_and_deficit_scenarios(tmp_path: Path) -> None:
    """Verify exact Section 15 RM 2,000 example AND essential-deficit scenario with cent-exact reconciliation."""
    acc = _acc("A006", "Maybank", "MYR")
    # Build 2 prior completed 30-day cycles with exact stable spending:
    # Basic Needs 500 + Housing 800 = 1300 essentials; Dining 300 + Entertainment 200 = 500 discretionary
    entries: list[TxEntry] = []
    tx_n = 1
    for cyc_i, c_start in enumerate((date(2027, 1, 1), date(2027, 1, 31)), start=1):
        cname = f"Cycle {cyc_i}"
        entries.append(_tx(f"{tx_n:02d}", acc, "income_regular_allowance", c_start, cname, "2000.00", cat="Income", sub="Regular Allowance")); tx_n += 1
        entries.append(_tx(f"{tx_n:02d}", acc, "purchase", c_start + (date(2027, 1, 5) - date(2027, 1, 1)), cname, "800.00", cat="Housing", sub="Rent", desc="Monthly Rent")); tx_n += 1
        entries.append(_tx(f"{tx_n:02d}", acc, "purchase", c_start + (date(2027, 1, 10) - date(2027, 1, 1)), cname, "500.00", cat="Basic Needs", sub="Groceries", desc="Groceries")); tx_n += 1
        entries.append(_tx(f"{tx_n:02d}", acc, "purchase", c_start + (date(2027, 1, 12) - date(2027, 1, 1)), cname, "300.00", cat="Dining", sub="Restaurants", desc="Dining")); tx_n += 1
        entries.append(_tx(f"{tx_n:02d}", acc, "purchase", c_start + (date(2027, 1, 15) - date(2027, 1, 1)), cname, "200.00", cat="Entertainment", sub="Movies", desc="Movies")); tx_n += 1

    # Add a RM 100 debt payable by owner due in Cycle 3 (Mar 15)
    ob_debt = ObligationRecord("OB-DEBT-1", "loan_payable", "Tariq", "MYR", Decimal("100.00"), due_date="2027-03-15")
    entries.append(_tx(f"{tx_n:02d}", acc, "loan_borrowed", date(2027, 2, 20), "Cycle 2", "100.00", cat="Loans", sub="Loan Borrowed", obligations=[ob_debt])); tx_n += 1

    # Active Cycle 3 starts Mar 2 with verified RM 2,000 regular allowance
    entries.append(_tx(f"{tx_n:02d}", acc, "income_regular_allowance", date(2027, 3, 2), "Cycle 3", "2000.00", cat="Income", sub="Regular Allowance")); tx_n += 1
    entries.append(_tx(f"{tx_n:02d}", acc, "purchase", date(2027, 3, 5), "Cycle 3", "250.00", cat="Basic Needs", sub="Groceries", desc="Groceries")); tx_n += 1

    cfg = {
        "savings_goals": [
            {
                "goal_id": "g_laptop",
                "name": "Laptop",
                "currency": "MYR",
                "target_amount": "3000.00",
                "allocated_amount": "600.00",
                "planned_cycle_contribution": "300.00",
                "priority": 1,
            }
        ]
    }
    ds = build_dataset_from_records(
        project_root=tmp_path,
        accounts=[acc],
        entries=entries,
        account_balances={"A006": Decimal("2500.00")},
        config=cfg,
        as_of_date=date(2027, 3, 10),
    )
    rep = recommend_budgets(ds)
    myr = rep["currencies"]["MYR"]
    als = myr["allocation_summary"]

    assert myr["verified_cycle_income"] == "2000.00"
    assert als["available_funding"] == "2000.00"
    assert als["unconstrained_essential_need"] == "1300.00"
    assert als["unconstrained_debt_due"] == "100.00"
    assert als["unconstrained_savings_planned"] == "300.00"
    assert als["unconstrained_discretionary_need"] == "500.00"
    assert als["total_unconstrained_demand"] == "2200.00"

    # Exact priority funding & RM 200 shortfall disclosure
    assert als["feasible_essential_allocation"] == "1300.00"
    assert als["feasible_debt_allocation"] == "100.00"
    assert als["feasible_savings_allocation"] == "300.00"
    assert als["feasible_discretionary_allocation"] == "300.00"
    assert als["unfunded_discretionary_shortfall"] == "200.00"
    assert als["total_unfunded_shortfall"] == "200.00"
    assert als["total_feasible_allocated"] == "2000.00"
    assert als["unallocated_cycle_funds"] == "0.00"
    assert als["essential_deficit"] == "0.00"
    assert als["funding_status"] == "constrained_shortfall"

    cats = {c["category"]: c for c in myr["categories"]}
    assert cats["Housing"]["recommended_budget"] == "800.00"
    assert cats["Basic Needs"]["recommended_budget"] == "500.00"
    assert cats["Dining"]["recommended_budget"] == "180.00"
    assert cats["Dining"]["unfunded_shortfall"] == "120.00"
    assert cats["Entertainment"]["recommended_budget"] == "120.00"
    assert cats["Entertainment"]["unfunded_shortfall"] == "80.00"
    assert all(myr["reconciliation"].values())

    # Example 2: Essential commitments (1300) ALONE exceed available funds (1000)
    rep_def = recommend_budgets(ds, available_funding_override={"MYR": Decimal("1000.00")})
    myr_def = rep_def["currencies"]["MYR"]
    als_def = myr_def["allocation_summary"]
    assert als_def["funding_status"] == "essential_deficit"
    assert als_def["essential_deficit"] == "300.00"
    assert als_def["feasible_essential_allocation"] == "1000.00"
    assert als_def["unfunded_essential_shortfall"] == "300.00"
    assert als_def["feasible_debt_allocation"] == "0.00"
    assert als_def["unfunded_debt_shortfall"] == "100.00"
    assert als_def["feasible_savings_allocation"] == "0.00"
    assert als_def["unfunded_savings_shortfall"] == "300.00"
    assert als_def["feasible_discretionary_allocation"] == "0.00"  # NEVER arbitrary 50%!
    assert als_def["unfunded_discretionary_shortfall"] == "500.00"
    assert als_def["total_unfunded_shortfall"] == "1200.00"
    assert als_def["total_feasible_allocated"] == "1000.00"
    assert als_def["unallocated_cycle_funds"] == "0.00"
    # Basic needs are NOT silently reduced in recommended_budget
    cats_def = {c["category"]: c for c in myr_def["categories"]}
    assert cats_def["Housing"]["recommended_budget"] == "800.00"
    assert cats_def["Basic Needs"]["recommended_budget"] == "500.00"
    assert cats_def["Dining"]["recommended_budget"] == "0.00"
    assert cats_def["Entertainment"]["recommended_budget"] == "0.00"
    assert als_def["unfunded_commitments"]
    assert als_def["alternatives"]
    assert als_def["decisions_requiring_owner_approval"]
    assert all(myr_def["reconciliation"].values())


# =============================================================================
# 3. Historical Leakage, Unknown Target Cycle & Irregular Cycles
# =============================================================================


def test_historical_isolation_unknown_cycle_and_irregular_cycles(tmp_path: Path) -> None:
    """Verify zero historical leakage, explicit unknown-cycle errors, incomplete first & overrun cycles."""
    acc = _acc("A006", "Maybank", "MYR")
    # Cycle 0 (incomplete first cycle, Dec 22-25, NO regular allowance) -> must be excluded from prior full baseline
    # Cycle 1 (cross-year: Dec 26 2026 - Jan 24 2027, 30 days)
    # Cycle 2 (irregular short: Jan 25 - Feb 18, 25 days) -> huge future Cycle 3/4 spikes must NOT leak into Cycle 2!
    # Cycle 3 (Feb 19 - Mar 28, 38 days, with massive 5000 spend & 4000 allowance)
    entries = [
        _tx("01", acc, "purchase", date(2026, 12, 22), "Cycle 0", "90.00", cat="Basic Needs", bal_before="1000.00", bal_after="910.00"),
        _tx("02", acc, "income_regular_allowance", date(2026, 12, 26), "Cycle 1", "2000.00", cat="Income", bal_before="910.00", bal_after="2910.00"),
        _tx("03", acc, "purchase", date(2027, 1, 5), "Cycle 1", "600.00", cat="Basic Needs", bal_before="2910.00", bal_after="2310.00"),
        _tx("04", acc, "income_regular_allowance", date(2027, 1, 25), "Cycle 2", "2000.00", cat="Income", bal_before="2310.00", bal_after="4310.00"),
        _tx("05", acc, "purchase", date(2027, 2, 1), "Cycle 2", "400.00", cat="Basic Needs", bal_before="4310.00", bal_after="3910.00"),
        _tx("06", acc, "income_additional_allowance", date(2027, 2, 5), "Cycle 2", "300.00", cat="Income", sub="Additional Allowance", bal_before="3910.00", bal_after="4210.00"),
        # Future Cycle 3 & refund occurring in March (must NOT leak into Cycle 2!)
        _tx("07", acc, "income_regular_allowance", date(2027, 2, 19), "Cycle 3", "9000.00", cat="Income", bal_before="4210.00", bal_after="13210.00"),
        _tx("08", acc, "purchase", date(2027, 3, 1), "Cycle 3", "5000.00", cat="Basic Needs", bal_before="13210.00", bal_after="8210.00"),
        _tx("09", acc, "refund_partial", date(2027, 3, 5), "Cycle 3", "100.00", cat="Refunds", related_ids=["05"], bal_before="8210.00", bal_after="8310.00"),
    ]
    cfg = {
        "future_commitments": [
            {
                "commitment_id": "cm_future",
                "name": "Late Confirmed Trip",
                "currency": "MYR",
                "category": "Travel",
                "expected_date": "2027-02-15",
                "amount": "500.00",
                "confirmed_on": "2027-02-20",  # confirmed AFTER Cycle 2 ended!
            }
        ]
    }
    ds = build_dataset_from_records(
        project_root=tmp_path, accounts=[acc], entries=entries, account_balances={"A006": Decimal("8310.00")}, config=cfg, as_of_date=date(2027, 4, 5)
    )

    # 1. Unknown & blank target cycles must fail explicitly (no silent fallback)
    unk = recommend_budgets(ds, target_cycle="Nonexistent Cycle 99")
    assert unk["status"] == "target_cycle_not_found"
    assert unk["currencies"]["MYR"]["status"] == "target_cycle_not_found"
    assert "Cycle 2" in unk["currencies"]["MYR"]["available_cycles"]
    blank = recommend_budgets(ds, target_cycle="   ")
    assert blank["status"] == "target_cycle_not_found"

    # 2. Historical completed target_cycle='Cycle 2' must NOT see Cycle 3 income, spend, refund, balance, or future-confirmed commitment
    # Pass a future-dated subscription_report to verify cutoff guard rejects it!
    future_subs = analyze_subscriptions(ds)  # as_of_date = 2027-04-05
    h2 = recommend_budgets(ds, target_cycle="Cycle 2", subscription_report=future_subs)
    m2 = h2["currencies"]["MYR"]
    assert m2["cycle_boundaries"]["is_completed_cycle"] is True
    assert m2["cycle_boundaries"]["boundary_is_confirmed"] is True
    assert m2["cycle_boundaries"]["start_date"] == "2027-01-25"
    assert m2["cycle_boundaries"]["end_date"] == "2027-02-18"
    assert m2["income_cycle_days"] == 25
    assert m2["cycle_boundaries"]["excluded_incomplete_first_cycle"] is True
    assert m2["cycle_boundaries"]["prior_completed_full_cycles_used"] == 1  # Cycle 1 only (Cycle 0 excluded, Cycle 3 excluded!)
    assert m2["funding"]["actual_regular_allowance_received"] == "2000.00"
    assert m2["funding"]["actual_additional_income_received"] == "300.00"
    assert m2["funding"]["actual_verified_cycle_income"] == "2300.00"
    assert m2["funding"]["current_active_cash_balance"] == "4210.00"  # NOT 8310.00 from Cycle 3!
    bn2 = next(c for c in m2["categories"] if c["category"] == "Basic Needs")
    assert bn2["actual_spend"] == "400.00"  # Future March 5 refund did NOT leak back to Cycle 2!
    # Cycle 1 was 600 over 30d -> normalized to 25d = 500.00 (Cycle 3's 5000 did NOT leak!)
    assert bn2["historical_baseline_spend"] == "500.00"
    assert all(c["category"] != "Travel" for c in m2["categories"])  # confirmed_on 2027-02-20 excluded!

    # 3. Historical mid-cycle as_of_date=2027-02-10: Cycle 2 is ACTIVE (not prematurely completed by future Cycle 3!)
    h_mid = recommend_budgets(ds, target_cycle="Cycle 2", as_of_date=date(2027, 2, 10), subscription_report=future_subs)
    assert any("exceeds effective cutoff" in w for w in h_mid["warnings"])
    m_mid = h_mid["currencies"]["MYR"]
    assert m_mid["cycle_boundaries"]["is_completed_cycle"] is False
    assert m_mid["cycle_boundaries"]["boundary_is_confirmed"] is False
    assert m_mid["income_cycle_days"] == 30  # estimated from Cycle 1 (30d), NOT leaked 25d from future Cycle 3!

    # 4. Active Cycle 3 overrun (as_of_date=2027-04-05 is 46 days after Feb 19, exceeding estimated ~28d!)
    act3 = recommend_budgets(ds)
    m3 = act3["currencies"]["MYR"]
    assert m3["target_cycle"] == "Cycle 3"
    assert m3["cycle_boundaries"]["cycle_overrun"] is True
    assert m3["cycle_boundaries"]["overrun_days"] > 0


# =============================================================================
# 4. Income, Available Funds & Missing History (Section 7)
# =============================================================================


def test_income_available_funds_separation_and_missing_history(tmp_path: Path) -> None:
    """Verify strict separation of inflows, projected vs actual allowance, no opening-bal double count, unknown state."""
    acc = _acc("A006", "Maybank", "MYR")
    acc2 = _acc("A007", "Touch 'n Go", "MYR")
    entries = [
        # Cycle 1: regular allowance 2000 + spend 500
        _tx("01", acc, "income_regular_allowance", date(2027, 1, 1), "Cycle 1", "2000.00", cat="Income", bal_before="1000.00", bal_after="3000.00"),
        _tx("02", acc, "purchase", date(2027, 1, 10), "Cycle 1", "500.00", cat="Basic Needs", bal_before="3000.00", bal_after="2500.00"),
        # Cycle 2 (active, allowance DELAYED — none received yet!):
        # Receives monetary gift (200), internal transfer (100), borrowed loan (400), reimbursement (80), held advance (150), refund (30)
        _tx("03", acc, "gift_monetary_received", date(2027, 2, 1), "Cycle 2", "200.00", cat="Gifts", bal_before="2500.00", bal_after="2700.00"),
        _tx("04", acc2, "internal_transfer", date(2027, 2, 2), "Cycle 2", "100.00", cat="Transfers", flow="incoming", bal_before="0.00", bal_after="100.00"),
        _tx("05", acc, "loan_borrowed", date(2027, 2, 3), "Cycle 2", "400.00", cat="Loans", bal_before="2700.00", bal_after="3100.00",
            obligations=[ObligationRecord("OB-L1", "loan_payable", "Sami", "MYR", Decimal("400.00"))]),
        _tx("06", acc, "shared_payment_reimbursement", date(2027, 2, 4), "Cycle 2", "80.00", cat="Shared Payments", bal_before="3100.00", bal_after="3180.00"),
        _tx("07", acc, "shared_payment_advance_received", date(2027, 2, 5), "Cycle 2", "150.00", cat="Shared Payments", bal_before="3180.00", bal_after="3330.00",
            obligations=[ObligationRecord("OB-H1", "advance_held", "Bilal", "MYR", Decimal("150.00"))]),
        _tx("08", acc, "refund_partial", date(2027, 2, 6), "Cycle 2", "30.00", cat="Refunds", bal_before="3330.00", bal_after="3360.00"),
    ]
    ds = build_dataset_from_records(
        project_root=tmp_path,
        accounts=[acc, acc2],
        entries=entries,
        account_balances={"A006": Decimal("3360.00"), "A007": Decimal("100.00")},
        config={"savings_goals": [{"goal_id": "g1", "name": "Goal", "currency": "MYR", "target_amount": "1000.00", "allocated_amount": "500.00"}]},
        as_of_date=date(2027, 2, 10),
    )
    rep = recommend_budgets(ds)
    m = rep["currencies"]["MYR"]
    fnd = m["funding"]

    # NONE of gift/transfer/loan/reimbursement/advance/refund counted as verified cycle income!
    assert m["verified_cycle_income"] is None  # NEVER conflates historical median with verified actual income!
    assert fnd["actual_verified_cycle_income"] == "0.00"
    assert fnd["actual_regular_allowance_received"] == "0.00"
    assert fnd["actual_monetary_gifts_received"] == "200.00"
    assert fnd["excluded_non_income_inflows"]["internal_transfers"] == "100.00"
    assert fnd["excluded_non_income_inflows"]["borrowed_money"] == "400.00"
    assert fnd["excluded_non_income_inflows"]["reimbursements_and_recoveries"] == "80.00"
    assert fnd["excluded_non_income_inflows"]["held_third_party_funds_received"] == "150.00"
    assert fnd["excluded_non_income_inflows"]["refunds"] == "30.00"

    # Expected regular allowance clearly marked projected!
    assert fnd["funding_is_projected"] is True
    assert fnd["expected_regular_allowance_pending"] == "2000.00"
    assert fnd["projected_cycle_income"] == "2000.00"

    # Balances strictly exclude held funds (150) and earmarked savings (500), and cycle_start_unallocated does NOT double-count cycle inflows
    assert fnd["current_active_cash_balance"] == "3460.00"
    assert fnd["held_third_party_funds_excluded"] == "150.00"
    assert fnd["current_spendable_cash"] == "3310.00"
    assert fnd["existing_savings_allocations_earmarked"] == "500.00"
    assert fnd["existing_unallocated_funds"] == "2810.00"
    assert fnd["cycle_start_unallocated_funds"] == "2000.00"  # 2500 before Cycle 2 - 500 earmarked = 2000

    # Unknown income & unknown balances stay None (NEVER fabricated as verified 0.00)
    acc_unk = _acc("A009", "Cash SAR", "SAR")
    e_unk = _tx("10", acc_unk, "purchase", date(2027, 1, 5), "Cycle 1", "50.00", cat="Basic Needs", country="Saudi Arabia", bal_before="0.00", bal_after="0.00")
    ds_unk = build_dataset_from_records(
        project_root=tmp_path,
        accounts=[acc_unk],
        entries=[e_unk],
        account_balances={"A009": None},
        as_of_date=date(2027, 1, 10),
    )
    # Remove balance_after lookup by testing uninitialized account with no tx in SAR
    acc_empty = _acc("A010", "Cash PKR", "PKR")
    ds_missing_inc = build_dataset_from_records(
        project_root=tmp_path,
        accounts=[acc_unk, acc_empty],
        entries=[e_unk],
        account_balances={"A009": None, "A010": None},
        as_of_date=date(2027, 1, 10),
    )
    r_unk = recommend_budgets(ds_missing_inc)["currencies"]["SAR"]
    assert r_unk["income_known"] is False
    assert r_unk["verified_cycle_income"] is None
    assert r_unk["funding"]["funding_status"] == "unknown"
    assert r_unk["funding"]["available_funding_for_budget"] is None


# =============================================================================
# 5. Historical Baselines: Pre-Existence vs Zero Spend, Cycle Lengths, Shared & Outliers
# =============================================================================


def test_historical_baselines_zero_obs_new_cats_shared_and_outliers(tmp_path: Path) -> None:
    """Verify pre-existence trimming, genuine zero spend, cycle-length scaling, shared/refunds & outlier guards."""
    acc = _acc("A006", "Maybank", "MYR")
    # 4 prior completed cycles:
    # C1: Jan 1-30 (30d), C2: Jan 31-Mar 1 (30d), C3: Mar 2-Mar 31 (30d), C4: Apr 1-Apr 30 (30d)
    # Active C5: May 1-May 30 (30d)
    # - Fitness ONLY existed starting in C3 (100 in C3, 0 genuine zero in C4) -> C1 & C2 excluded (absent != 0!), median([100, 0]) = 50.00!
    # - Basic Needs has 4 normal RM 100 grocery runs per cycle (400/cycle) + ONE massive RM 2000 one-time bulk spike in C2 -> outlier excluded!
    # - Dining has a shared payment (gross 100, friend 50 -> net 50) & linked refund (10 -> net 40)
    # - Clothing appears for the VERY FIRST time in active C5 -> new category, historical_baseline_spend is None!
    entries = [
        _tx("01", acc, "income_regular_allowance", date(2027, 1, 1), "C1", "3000.00", cat="Income"),
        _tx("02", acc, "purchase", date(2027, 1, 5), "C1", "100.00", cat="Basic Needs"),
        _tx("03", acc, "purchase", date(2027, 1, 10), "C1", "100.00", cat="Basic Needs"),
        _tx("04", acc, "shared_payment_i_paid", date(2027, 1, 15), "C1", "100.00", cat="Dining",
            obligations=[ObligationRecord("OB-S1", "receivable_shared", "Ali", "MYR", Decimal("50.00"))]),
        _tx("05", acc, "refund_partial", date(2027, 1, 16), "C1", "10.00", cat="Refunds", related_ids=["04"]),

        _tx("06", acc, "income_regular_allowance", date(2027, 1, 31), "C2", "3000.00", cat="Income"),
        _tx("07", acc, "purchase", date(2027, 2, 5), "C2", "100.00", cat="Basic Needs"),
        _tx("08", acc, "purchase", date(2027, 2, 10), "C2", "100.00", cat="Basic Needs"),
        _tx("09", acc, "purchase", date(2027, 2, 15), "C2", "2000.00", cat="Basic Needs", desc="Emergency Bulk Appliance"),
        _tx("10", acc, "purchase", date(2027, 2, 18), "C2", "40.00", cat="Dining"),

        _tx("11", acc, "income_regular_allowance", date(2027, 3, 2), "C3", "3000.00", cat="Income"),
        _tx("12", acc, "purchase", date(2027, 3, 5), "C3", "100.00", cat="Basic Needs"),
        _tx("13", acc, "purchase", date(2027, 3, 10), "C3", "100.00", cat="Basic Needs"),
        _tx("14", acc, "purchase", date(2027, 3, 12), "C3", "100.00", cat="Fitness", sub="Gym"),
        _tx("15", acc, "purchase", date(2027, 3, 15), "C3", "40.00", cat="Dining"),

        _tx("16", acc, "income_regular_allowance", date(2027, 4, 1), "C4", "3000.00", cat="Income"),
        _tx("17", acc, "purchase", date(2027, 4, 5), "C4", "100.00", cat="Basic Needs"),
        _tx("18", acc, "purchase", date(2027, 4, 10), "C4", "100.00", cat="Basic Needs"),
        # C4 has ZERO Fitness spending (genuine zero after category existed in C3!)
        _tx("19", acc, "purchase", date(2027, 4, 15), "C4", "40.00", cat="Dining"),

        # Active C5
        _tx("20", acc, "income_regular_allowance", date(2027, 5, 1), "C5", "3000.00", cat="Income"),
        _tx("21", acc, "purchase", date(2027, 5, 3), "C5", "150.00", cat="Clothing", sub="Shoes"),
    ]
    ds = build_dataset_from_records(project_root=tmp_path, accounts=[acc], entries=entries, as_of_date=date(2027, 5, 10))
    rep = recommend_budgets(ds)
    myr = rep["currencies"]["MYR"]
    cats = {c["category"]: c for c in myr["categories"]}

    # Pre-existence cycles C1 & C2 excluded from Fitness; genuine zero C4 included -> median([100, 0]) = 50.00!
    assert cats["Fitness"]["historical_observation_cycles"] == 2
    assert cats["Fitness"]["absent_prior_cycles_excluded"] == 2
    assert cats["Fitness"]["zero_spending_cycles_observed"] == 1
    assert cats["Fitness"]["historical_baseline_spend"] == "50.00"

    # Shared + refund personal net spend = 40.00 consistently
    assert cats["Dining"]["historical_baseline_spend"] == "40.00"

    # RM 2,000 one-time outlier excluded from Basic Needs ordinary baseline (remains 200.00!)
    assert cats["Basic Needs"]["historical_baseline_spend"] == "200.00"
    assert any(o["transaction_id"] == "09" for o in myr["excluded_one_time_outliers"])

    # Brand-new Clothing category in active cycle has absent history (None), NOT fabricated 0 baseline
    assert cats["Clothing"]["historical_baseline_spend"] is None
    assert cats["Clothing"]["historical_observation_cycles"] == 0


# =============================================================================
# 6. Recurring Commitments, Deduplication & Subscription Statuses (Section 9)
# =============================================================================


def test_recurring_commitments_dedup_and_subscription_statuses(tmp_path: Path) -> None:
    """Verify exact occurrence-date accounting (no days/30), paid dedup, cancelled & uncertain renewals."""
    acc = _acc("A006", "Maybank", "MYR")
    entries = [
        # Prior Cycles 1 & 2: Rent (monthly 25th, 1000), Netflix (monthly 5th, 60 — non-essential!), CancelledSub (monthly 10th, 40)
        _tx("01", acc, "income_regular_allowance", date(2027, 1, 1), "C1", "3000.00", cat="Income"),
        _tx("02", acc, "purchase", date(2027, 1, 25), "C1", "1000.00", cat="Housing", sub="Rent", desc="Landlord Rent", merchant="Landlord Rent"),
        _tx("03", acc, "subscription_individual", date(2027, 1, 5), "C1", "60.00", cat="Subscriptions", sub="Streaming", desc="Netflix", merchant="Netflix"),
        _tx("04", acc, "subscription_individual", date(2027, 1, 10), "C1", "40.00", cat="Subscriptions", sub="Music", desc="OldMusic", merchant="OldMusic"),
        # Missing renewal subscription: charged Dec 26 & Jan 26, then NEVER charged in Feb or Mar (overdue/missing!)
        _tx("05", acc, "subscription_individual", date(2026, 12, 26), "C1", "55.00", cat="Subscriptions", sub="Apps", desc="LapsedApp", merchant="LapsedApp"),
        _tx("06", acc, "subscription_individual", date(2027, 1, 26), "C1", "55.00", cat="Subscriptions", sub="Apps", desc="LapsedApp", merchant="LapsedApp"),

        _tx("07", acc, "income_regular_allowance", date(2027, 2, 1), "C2", "3000.00", cat="Income"),
        _tx("08", acc, "purchase", date(2027, 2, 25), "C2", "1000.00", cat="Housing", sub="Rent", desc="Landlord Rent", merchant="Landlord Rent"),
        _tx("09", acc, "subscription_individual", date(2027, 2, 5), "C2", "60.00", cat="Subscriptions", sub="Streaming", desc="Netflix", merchant="Netflix"),
        _tx("10", acc, "subscription_individual", date(2027, 2, 10), "C2", "40.00", cat="Subscriptions", sub="Music", desc="OldMusic", merchant="OldMusic"),

        # Active Cycle 3 (Mar 1 - Mar 30, as_of Mar 10):
        # Netflix ALREADY PAID on Mar 5; Rent NOT YET PAID (due Mar 25); Flight commitment ALREADY PAID on Mar 3!
        _tx("11", acc, "income_regular_allowance", date(2027, 3, 1), "C3", "3000.00", cat="Income"),
        _tx("12", acc, "subscription_individual", date(2027, 3, 5), "C3", "60.00", cat="Subscriptions", sub="Streaming", desc="Netflix", merchant="Netflix"),
        _tx("13", acc, "purchase", date(2027, 3, 3), "C3", "400.00", cat="Travel", sub="Flights", desc="KL-Penang Flight"),
    ]
    cfg = {
        "subscriptions": [
            {"service_key": "oldmusic", "service": "OldMusic", "currency": "MYR", "status": "cancelled", "cancelled_on": "2027-02-20"},
        ],
        "recurring_schedules": [
            {
                "schedule_id": "sched_rent",
                "name": "Landlord Rent",
                "service_key": "landlord_rent",
                "currency": "MYR",
                "category": "Housing",
                "amount": "1000.00",
                "posted_transaction_ids": ["02", "08"],
                "recurrence": {"frequency": "monthly", "start": "2027-01-25", "interval": 1, "day_of_month": 25},
            },
            {
                # Annual domain renewal due in DECEMBER (outside March cycle -> 0.00 in Cycle 3, NOT 1200/12=100!)
                "schedule_id": "sched_annual_dec",
                "name": "Annual Insurance",
                "currency": "MYR",
                "category": "Transportation",
                "amount": "1200.00",
                "recurrence": {"frequency": "yearly", "start": "2027-12-15", "interval": 1},
            },
            {
                # Quarterly renewal falling INSIDE March cycle (Mar 20 -> full 300.00 accounted in Cycle 3!)
                "schedule_id": "sched_quarterly_mar",
                "name": "Quarterly Water Filter",
                "currency": "MYR",
                "category": "Housing",
                "amount": "300.00",
                "recurrence": {"frequency": "monthly", "start": "2027-03-20", "interval": 3, "day_of_month": 20},
            },
        ],
        "future_commitments": [
            # Already paid via Tx 13 -> must NOT appear in upcoming_commitments!
            {"commitment_id": "cm_flight", "name": "KL-Penang Flight", "currency": "MYR", "category": "Travel", "expected_date": "2027-03-03", "amount": "400.00", "paid_transaction_id": "13"},
            # Unpaid confirmed commitment due Mar 22 -> included in upcoming!
            {"commitment_id": "cm_hotel", "name": "Penang Hotel", "currency": "MYR", "category": "Travel", "expected_date": "2027-03-22", "amount": "250.00"},
            # Duplicate explicit commitment targeting sched_rent on Mar 25 -> must supersede without double-counting!
            {"commitment_id": "cm_rent_dup", "name": "Rent Confirmed", "currency": "MYR", "category": "Housing", "expected_date": "2027-03-25", "amount": "1000.00", "schedule_id": "sched_rent"},
        ],
    }
    ds = build_dataset_from_records(project_root=tmp_path, accounts=[acc], entries=entries, config=cfg, as_of_date=date(2027, 3, 10))
    rep = recommend_budgets(ds)
    myr = rep["currencies"]["MYR"]
    cats = {c["category"]: c for c in myr["categories"]}
    csum = myr["commitments_summary"]

    # Annual Dec renewal is 0.00 in March cycle (NOT 100.00 via monthly_eq * days/30!)
    assert "Transportation" not in cats

    # Housing = 1000 Rent (deduplicated once!) + 300 Quarterly Water Filter = 1300 (NOT 2300 double-counted, NOT doubled with C1/C2 rent!)
    assert cats["Housing"]["recommended_budget"] == "1300.00"
    assert cats["Housing"]["upcoming_commitments"] == "1300.00"
    assert cats["Housing"]["historical_baseline_spend"] == "0.00" or cats["Housing"]["historical_baseline_spend"] is None

    # Netflix (60) is already paid on Mar 5 -> upcoming = 0.00, NOT essential, OldMusic cancelled excluded, LapsedApp reported in uncertain_renewals!
    assert cats["Subscriptions"]["recommended_budget"] == "60.00"
    assert cats["Subscriptions"]["actual_spend"] == "60.00"
    assert cats["Subscriptions"]["upcoming_commitments"] == "0.00"
    assert cats["Subscriptions"]["is_essential"] is False
    assert any(u["service_key"] == "lapsedapp" for u in csum["uncertain_renewals"])
    assert any(x["service_key"] == "oldmusic" for x in csum["excluded_cancelled_subscriptions"])

    # Travel: paid flight (400) + unpaid hotel (250) = 650 budget, actual 400, upcoming 250, uncommitted remaining = 0.00!
    assert cats["Travel"]["recommended_budget"] == "650.00"
    assert cats["Travel"]["actual_spend"] == "400.00"
    assert cats["Travel"]["upcoming_commitments"] == "250.00"
    assert cats["Travel"]["uncommitted_remaining"] == "0.00"


# =============================================================================
# 7. Feature 4 Inflation Integration (Category/Country/Stale/No Double-Count)
# =============================================================================


def test_category_country_inflation_and_no_double_counting(tmp_path: Path) -> None:
    """Verify category- and country-specific inflation, no Rent/Sub bleed, stale rejection, and no double-count."""
    acc_myr = _acc("A006", "Maybank", "MYR")
    acc_sar = _acc("A001", "D360 Daily", "SAR")
    # 3 prior completed cycles in Malaysia (MYR) where Rice rose +20% ONLY in Cycle 4 (active) or Cycle 3:
    # Scenario A: C1=100, C2=100, C3=100 (median=100), active C4 price rose to 120 (+20% fresh exact inflation on Basic Needs!)
    # Housing (Rent 800) had NO inflation -> must stay 800.00 (NOT inflated by 20% grocery inflation!)
    entries = [
        _tx("01", acc_myr, "income_regular_allowance", date(2027, 1, 1), "C1", "3000.00", cat="Income"),
        _tx("02", acc_myr, "purchase", date(2027, 1, 5), "C1", "100.00", cat="Basic Needs", sub="Rice", desc="Faiza Rice 10 kg", product_key="faiza_rice", brand="Faiza", unit_qty="10", unit_uom="kg"),
        _tx("03", acc_myr, "purchase", date(2027, 1, 10), "C1", "800.00", cat="Housing", sub="Rent", desc="Apartment Rent"),

        _tx("04", acc_myr, "income_regular_allowance", date(2027, 2, 1), "C2", "3000.00", cat="Income"),
        _tx("05", acc_myr, "purchase", date(2027, 2, 5), "C2", "100.00", cat="Basic Needs", sub="Rice", desc="Faiza Rice 10 kg", product_key="faiza_rice", brand="Faiza", unit_qty="10", unit_uom="kg"),
        _tx("06", acc_myr, "purchase", date(2027, 2, 10), "C2", "800.00", cat="Housing", sub="Rent", desc="Apartment Rent"),

        _tx("07", acc_myr, "income_regular_allowance", date(2027, 3, 1), "C3", "3000.00", cat="Income"),
        _tx("08", acc_myr, "purchase", date(2027, 3, 5), "C3", "100.00", cat="Basic Needs", sub="Rice", desc="Faiza Rice 10 kg", product_key="faiza_rice", brand="Faiza", unit_qty="10", unit_uom="kg"),
        _tx("09", acc_myr, "purchase", date(2027, 3, 10), "C3", "800.00", cat="Housing", sub="Rent", desc="Apartment Rent"),

        # Active C4: Rice jumped +20% (120.00 for 10 kg!)
        _tx("10", acc_myr, "income_regular_allowance", date(2027, 4, 1), "C4", "3000.00", cat="Income"),
        _tx("11", acc_myr, "purchase", date(2027, 4, 5), "C4", "120.00", cat="Basic Needs", sub="Rice", desc="Faiza Rice 10 kg", product_key="faiza_rice", brand="Faiza", unit_qty="10", unit_uom="kg"),

        # Saudi Arabia (SAR) had +50% inflation on Coffee -> must NEVER cross into Malaysia MYR!
        _tx("12", acc_sar, "income_regular_allowance", date(2027, 1, 1), "C1", "3000.00", cat="Income", country="Saudi Arabia"),
        _tx("13", acc_sar, "purchase", date(2027, 1, 5), "C1", "100.00", cat="Basic Needs", sub="Coffee", desc="Saudi Coffee 1 kg", product_key="saudi_coffee", brand="Roast", unit_qty="1", unit_uom="kg", country="Saudi Arabia"),
        _tx("14", acc_sar, "income_regular_allowance", date(2027, 4, 1), "C4", "3000.00", cat="Income", country="Saudi Arabia"),
        _tx("15", acc_sar, "purchase", date(2027, 4, 5), "C4", "150.00", cat="Basic Needs", sub="Coffee", desc="Saudi Coffee 1 kg", product_key="saudi_coffee", brand="Roast", unit_qty="1", unit_uom="kg", country="Saudi Arabia"),
    ]
    ds = build_dataset_from_records(project_root=tmp_path, accounts=[acc_myr, acc_sar], entries=entries, as_of_date=date(2027, 4, 10))
    inf = analyze_personal_inflation(ds)
    rep = recommend_budgets(ds, inflation_report=inf)
    myr_cats = {c["category"]: c for c in rep["currencies"]["MYR"]["categories"]}

    # Basic Needs gets exact +20% Malaysia MYR inflation (100 -> 120); Housing gets 0% (stays 800!)
    assert myr_cats["Basic Needs"]["inflation_adjustment"]["applied"] is True
    assert myr_cats["Basic Needs"]["inflation_adjustment"]["applied_pct"] == "20.00"
    assert myr_cats["Basic Needs"]["inflation_adjustment"]["source_market"] == "Malaysia (MYR)"
    assert myr_cats["Basic Needs"]["recommended_budget"] == "120.00"
    assert myr_cats["Housing"]["inflation_adjustment"]["applied"] is False
    assert myr_cats["Housing"]["recommended_budget"] == "800.00"

    # Scenario B: Historical baseline ALREADY reflects updated price (C1=100, C2=120, C3=120 -> median is ALREADY 120!)
    entries_b = [
        _tx("01", acc_myr, "income_regular_allowance", date(2027, 1, 1), "C1", "3000.00", cat="Income"),
        _tx("02", acc_myr, "purchase", date(2027, 1, 5), "C1", "100.00", cat="Basic Needs", sub="Rice", desc="Faiza Rice 10 kg", product_key="faiza_rice", brand="Faiza", unit_qty="10", unit_uom="kg"),
        _tx("03", acc_myr, "income_regular_allowance", date(2027, 2, 1), "C2", "3000.00", cat="Income"),
        _tx("04", acc_myr, "purchase", date(2027, 2, 5), "C2", "120.00", cat="Basic Needs", sub="Rice", desc="Faiza Rice 10 kg", product_key="faiza_rice", brand="Faiza", unit_qty="10", unit_uom="kg"),
        _tx("05", acc_myr, "income_regular_allowance", date(2027, 3, 1), "C3", "3000.00", cat="Income"),
        _tx("06", acc_myr, "purchase", date(2027, 3, 5), "C3", "120.00", cat="Basic Needs", sub="Rice", desc="Faiza Rice 10 kg", product_key="faiza_rice", brand="Faiza", unit_qty="10", unit_uom="kg"),
        _tx("07", acc_myr, "income_regular_allowance", date(2027, 4, 1), "C4", "3000.00", cat="Income"),
    ]
    ds_b = build_dataset_from_records(project_root=tmp_path, accounts=[acc_myr], entries=entries_b, as_of_date=date(2027, 4, 10))
    inf_b = analyze_personal_inflation(ds_b, baseline_cycle="C1", comparison_cycle="C2")
    rep_b = recommend_budgets(ds_b, inflation_report=inf_b)
    bn_b = next(c for c in rep_b["currencies"]["MYR"]["categories"] if c["category"] == "Basic Needs")
    # Must NOT multiply 120 * 1.20 = 144! Baseline already reflects updated C2/C3 price of 120.00!
    assert bn_b["inflation_adjustment"]["applied"] is False
    assert bn_b["inflation_adjustment"]["reason"] == "already_reflected_in_historical_baseline"
    assert bn_b["recommended_budget"] == "120.00"

    # Scenario C: Stale prices (>90d old) must omit inflation adjustment with explicit reason
    ds_stale = build_dataset_from_records(project_root=tmp_path, accounts=[acc_myr], entries=entries_b, as_of_date=date(2027, 9, 1))
    inf_stale = analyze_personal_inflation(ds_stale, stale_price_days=90)
    rep_stale = recommend_budgets(ds_stale, inflation_report=inf_stale)
    bn_s = next(c for c in rep_stale["currencies"]["MYR"]["categories"] if c["category"] == "Basic Needs")
    assert bn_s["inflation_adjustment"]["applied"] is False
    assert "stale" in bn_s["inflation_adjustment"]["reason"]


# =============================================================================
# 8. Debts, Held Funds, Savings Goals, Zero Approved Budget & Overspending
# =============================================================================


def test_debts_held_funds_savings_goals_zero_approved_and_overspending(tmp_path: Path) -> None:
    """Verify obligations, undated debt, historical write-off note, goal caps, zero approved budget & overspending."""
    acc = _acc("A006", "Maybank", "MYR")
    ob_due = ObligationRecord("OB-DUE", "loan_payable", "Omar", "MYR", Decimal("150.00"), due_date="2027-02-20")
    ob_undated = ObligationRecord("OB-UND", "payable_shared", "Zaid", "MYR", Decimal("90.00"), due_date=None)
    ob_recv = ObligationRecord("OB-REC", "receivable_shared", "Ali", "MYR", Decimal("200.00"), due_date="2027-02-15")
    ob_dep = ObligationRecord("OB-DEP", "deposit_recoverable", "Landlord", "MYR", Decimal("500.00"))
    ob_held = ObligationRecord("OB-HLD", "advance_held", "Bilal", "MYR", Decimal("300.00"), due_date="2027-02-18")
    # Undated write-off on historical obligation -> must disclose Feature 9 limitation when viewed historically!
    ob_woff = ObligationRecord("OB-WOF", "loan_payable", "Hassan", "MYR", Decimal("80.00"), written_off_amount=Decimal("80.00"), due_date="2027-01-20")

    entries = [
        _tx("01", acc, "income_regular_allowance", date(2027, 1, 1), "C1", "2000.00", cat="Income", bal_before="1000.00", bal_after="3000.00"),
        _tx("02", acc, "purchase", date(2027, 1, 5), "C1", "400.00", cat="Basic Needs", bal_before="3000.00", bal_after="2600.00"),
        _tx("03", acc, "purchase", date(2027, 1, 8), "C1", "200.00", cat="Dining", bal_before="2600.00", bal_after="2400.00"),
        _tx("04", acc, "loan_borrowed", date(2027, 1, 10), "C1", "150.00", cat="Loans", obligations=[ob_due, ob_undated, ob_woff]),
        _tx("05", acc, "shared_payment_i_paid", date(2027, 1, 11), "C1", "200.00", cat="Dining", obligations=[ob_recv]),
        _tx("06", acc, "deposit_paid", date(2027, 1, 12), "C1", "500.00", cat="Refundable Deposits", obligations=[ob_dep]),
        _tx("07", acc, "shared_payment_advance_received", date(2027, 1, 13), "C1", "300.00", cat="Shared Payments", obligations=[ob_held]),

        # Active Cycle 2
        _tx("08", acc, "income_regular_allowance", date(2027, 2, 1), "C2", "2000.00", cat="Income", bal_before="2400.00", bal_after="4400.00"),
        _tx("09", acc, "purchase", date(2027, 2, 4), "C2", "50.00", cat="Basic Needs", bal_before="4400.00", bal_after="4350.00"),
        # Overspending Dining (350 vs ~200) and spending 25 on Entertainment which has owner-approved ZERO budget!
        _tx("10", acc, "purchase", date(2027, 2, 6), "C2", "350.00", cat="Dining", bal_before="4350.00", bal_after="4000.00"),
        _tx("11", acc, "purchase", date(2027, 2, 7), "C2", "25.00", cat="Entertainment", bal_before="4000.00", bal_after="3975.00"),
    ]
    cfg = {
        "approved_budgets": {
            "MYR": {
                "Entertainment": "0.00",  # Genuine zero approved budget WITH overspend
                "Personal Care": "0.00",  # Genuine zero approved budget WITH zero spend (must NOT be dropped!)
            }
        },
        "savings_goals": [
            # Fully funded -> must recommend 0.00!
            {"goal_id": "g_done", "name": "Done Goal", "currency": "MYR", "target_amount": "500.00", "allocated_amount": "500.00", "planned_cycle_contribution": "100.00", "priority": 1},
            # Remaining is only 80.00 while planned is 250.00 -> must cap at 80.00!
            {"goal_id": "g_near", "name": "Almost Done", "currency": "MYR", "target_amount": "500.00", "allocated_amount": "420.00", "planned_cycle_contribution": "250.00", "priority": 2},
            # Active goal with Feature 4 repricing quote (3000 -> 3300)
            {"goal_id": "g_lap", "name": "Laptop", "currency": "MYR", "target_amount": "3000.00", "allocated_amount": "600.00", "planned_cycle_contribution": "300.00", "current_quote_amount": "3300.00", "priority": 3},
        ],
    }
    ds = build_dataset_from_records(project_root=tmp_path, accounts=[acc], entries=entries, account_balances={"A006": Decimal("3975.00")}, config=cfg, as_of_date=date(2027, 2, 10))
    cfg_snapshot = copy.deepcopy(ds.config)
    inf = analyze_personal_inflation(ds)
    rep = recommend_budgets(ds, inflation_report=inf)
    myr = rep["currencies"]["MYR"]

    # Zero config mutation
    assert ds.config == cfg_snapshot

    # Obligations strictly separated: only OB-DUE (150) is due in cycle; OB-UND (90) stays undated; OB-HLD (300) excluded from debt due!
    obs = myr["obligations_summary"]
    assert obs["owner_owes_due_unpaid"] == "150.00"
    assert obs["owner_owes_undated"] == "90.00"
    assert obs["owed_to_owner_shared_payments"] == "200.00"
    assert obs["owed_to_owner_refundable_deposits"] == "500.00"
    assert obs["held_funds_for_others_total"] == "300.00"
    assert myr["debt_repayments_due_in_cycle"] == "150.00"

    # Historical query discloses undated write-off limitation for Feature 9 without mutating ob_woff
    rep_hist = recommend_budgets(ds, target_cycle="C1")
    assert rep_hist["currencies"]["MYR"]["obligations_summary"]["historical_obligation_limitations"]

    # Savings goals: g_done=0.00, g_near capped 250 -> 80.00, g_lap=300.00 (total 380.00) + advisory repricing preserved!
    sg = myr["savings_goals_summary"]
    goals_by_id = {g["goal_id"]: g for g in sg["goals"]}
    assert goals_by_id["g_done"]["is_fully_funded"] is True
    assert goals_by_id["g_done"]["recommended_cycle_contribution"] == "0.00"
    assert goals_by_id["g_near"]["requested_cycle_contribution"] == "80.00"
    assert goals_by_id["g_near"]["recommended_cycle_contribution"] == "80.00"
    assert goals_by_id["g_lap"]["repricing_scenario"]["revised_target"] == "3300.00"
    assert sg["planned_contributions_requested"] == "380.00"

    # Owner-approved ZERO budgets preserved; undefined utilization_pct (None); overspending never masked by other unused budgets!
    cats = {c["category"]: c for c in myr["categories"]}
    assert "Personal Care" in cats
    assert cats["Personal Care"]["has_owner_approved_budget"] is True
    assert cats["Personal Care"]["owner_approved_budget"] == "0.00"
    assert cats["Personal Care"]["effective_budget_source"] == "owner_approved"
    assert cats["Personal Care"]["utilization_pct"] is None
    assert cats["Personal Care"]["utilization_status"] == "undefined_zero_budget"

    assert cats["Entertainment"]["has_owner_approved_budget"] is True
    assert cats["Entertainment"]["effective_budget"] == "0.00"
    assert cats["Entertainment"]["overspent_amount"] == "25.00"
    assert cats["Entertainment"]["status"] == "overspent"
    assert cats["Entertainment"]["utilization_pct"] is None  # NEVER fabricated 100.00%!

    # Dining is visibly overspent even though Basic Needs has 350.00 unused!
    assert cats["Dining"]["status"] == "overspent"
    assert Decimal(cats["Dining"]["overspent_amount"]) > Decimal("0.00")
    tot = myr["totals"]
    assert Decimal(tot["aggregate_net_budget_balance"]) > Decimal("0.00")  # aggregate positive
    assert Decimal(tot["sum_category_overspent"]) > Decimal("0.00")  # individual shortfalls NOT masked!
    assert all(myr["reconciliation"].values())


# =============================================================================
# 9. JSON / HTML / Excel Chart Parity, CLI & Read-Only Workbooks
# =============================================================================


def test_reports_html_excel_cli_parity_and_readonly_workbooks(tmp_path: Path) -> None:
    """Verify full JSON/HTML/Excel parity, native charts, CLI flags, and byte-exact read-only canonical workbooks."""
    import Transaction as tx_cli
    from test_financial_intelligence import _commit_payload, _init_isolated_workspace

    paths, reg, cat = _init_isolated_workspace(tmp_path)
    # Lightweight real-workbook fixture (MYR with verified allowance & overspend + SAR with unknown funding)
    txs = [
        {"account_id": "A006", "transaction_type": "income_regular_allowance", "title": "Allowance C1", "local_date": "2027-01-01", "local_time": "09:00:00", "country": "Malaysia", "income_cycle": "Cycle 1", "opening_balance": "1000.00", "items": [{"description": "Monthly Allowance", "category": "Income", "subcategory": "Regular Allowance", "pre_tax_price": "2000.00", "tax_mode": "not_applicable"}]},
        {"account_id": "A006", "transaction_type": "purchase", "title": "Groceries C1", "local_date": "2027-01-10", "local_time": "12:00:00", "country": "Malaysia", "income_cycle": "Cycle 1", "items": [{"description": "Rice 5 kg", "product_key": "rice", "unit_quantity": "5", "unit_of_measure": "kg", "category": "Basic Needs", "subcategory": "Rice", "pre_tax_price": "400.00", "tax_mode": "exempt"}]},
        {"account_id": "A006", "transaction_type": "income_regular_allowance", "title": "Allowance C2", "local_date": "2027-02-01", "local_time": "09:00:00", "country": "Malaysia", "income_cycle": "Cycle 2", "items": [{"description": "Monthly Allowance", "category": "Income", "subcategory": "Regular Allowance", "pre_tax_price": "2000.00", "tax_mode": "not_applicable"}]},
        {"account_id": "A006", "transaction_type": "purchase", "title": "Groceries C2", "local_date": "2027-02-05", "local_time": "12:00:00", "country": "Malaysia", "income_cycle": "Cycle 2", "items": [{"description": "Rice 5 kg", "product_key": "rice", "unit_quantity": "5", "unit_of_measure": "kg", "category": "Basic Needs", "subcategory": "Rice", "pre_tax_price": "150.00", "tax_mode": "exempt"}]},
        {"account_id": "A006", "transaction_type": "purchase", "title": "Movie Night", "local_date": "2027-02-08", "local_time": "20:00:00", "country": "Malaysia", "income_cycle": "Cycle 2", "items": [{"description": "Cinema Ticket", "category": "Entertainment", "subcategory": "Cinema", "pre_tax_price": "30.00", "tax_mode": "exempt"}]},
        {"account_id": "A001", "transaction_type": "purchase", "title": "Riyadh Coffee", "local_date": "2027-02-06", "local_time": "16:00:00", "country": "Saudi Arabia", "income_cycle": "Cycle 2", "opening_balance": "500.00", "items": [{"description": "Coffee", "category": "Dining", "subcategory": "Restaurants", "pre_tax_price": "20.00", "tax_mode": "exempt"}]},
    ]
    for payload in txs:
        _commit_payload(paths, reg, cat, payload)

    save_intelligence_config(
        paths,
        {"approved_budgets": {"MYR": {"Entertainment": "0.00", "Basic Needs": "450.00"}}},
    )
    wb_hashes_before = {p: hashlib.sha256(p.read_bytes()).hexdigest() for p in paths.root.rglob("*.xlsx")}

    ds = load_intelligence_dataset(paths, reg, as_of_date=date(2027, 2, 15))
    full = generate_full_intelligence_report(ds)
    out_dir = tmp_path / "export_f5"
    exported = export_full_report_bundle(full, out_dir)

    json_rep = json.loads(Path(exported["json_path"]).read_text(encoding="utf-8"))
    html_txt = Path(exported["html_path"]).read_text(encoding="utf-8")
    wb = openpyxl.load_workbook(exported["xlsx_path"], data_only=False)
    try:
        bud_myr = json_rep["features"]["5_budget_recommendations"]["currencies"]["MYR"]
        bud_sar = json_rep["features"]["5_budget_recommendations"]["currencies"]["SAR"]
        assert bud_myr["advisory_only"] is True
        assert all(bud_myr["reconciliation"].values())
        assert bud_sar["funding"]["funding_status"] == "unknown"

        # HTML checks: actual funding badge (MYR), unknown funding badge (SAR), category table, N/A utilization for zero budget
        assert "ACTUAL FUNDING" in html_txt
        assert "FUNDING UNKNOWN" in html_txt
        assert "Actual Verified Cycle Income" in html_txt
        assert "Entertainment" in html_txt
        assert "(N/A)" in html_txt

        # Excel `5 Budgets` sheet & chart value parity
        ws = wb["5 Budgets"]
        assert len(ws._charts) >= 1
        rows_by_cat: dict[str, list] = {}
        in_myr_table = False
        for row in ws.iter_rows(values_only=True):
            if row and row[0] == "Advisory Budgets vs Actual (MYR)":
                in_myr_table = True
                continue
            if in_myr_table:
                if row and row[0] == "Category":
                    continue
                if not row or row[0] is None or str(row[0]).startswith("Advisory Budget"):
                    break
                rows_by_cat[str(row[0])] = list(row)
        for c in bud_myr["categories"]:
            erow = rows_by_cat[c["category"]]
            assert Decimal(str(erow[1])).quantize(Decimal("0.01")) == Decimal(c["effective_budget"])
            assert Decimal(str(erow[2])).quantize(Decimal("0.01")) == Decimal(c["actual_spend"])
            assert Decimal(str(erow[3])).quantize(Decimal("0.01")) == Decimal(c["recommended_budget"])
            if c["has_owner_approved_budget"]:
                assert Decimal(str(erow[4])).quantize(Decimal("0.01")) == Decimal(c["owner_approved_budget"])
            else:
                assert erow[4] is None
            if c["utilization_pct"] is None:
                assert erow[9] is None  # Blank cell, NOT 0.0!
            else:
                assert Decimal(str(erow[9])).quantize(Decimal("0.01")) == Decimal(c["utilization_pct"])
    finally:
        wb.close()

    # CLI checks: normal budgets run & unknown cycle returns ok=False
    parser = tx_cli.build_arg_parser()
    args_ok = parser.parse_args(["--root", str(paths.root), "--command", "intelligence", "--intel-feature", "budgets", "--as-of-date", "2027-02-15"])
    cli_ok = tx_cli.run_cli_command(args_ok)
    assert cli_ok["ok"] is True
    assert cli_ok["currencies"]["MYR"]["verified_cycle_income"] == "2000.00"

    args_bad = parser.parse_args(["--root", str(paths.root), "--command", "intelligence", "--intel-feature", "budgets", "--income-cycle", "MissingCycle"])
    cli_bad = tx_cli.run_cli_command(args_bad)
    assert cli_bad["ok"] is False
    assert cli_bad["status"] == "target_cycle_not_found"

    # Canonical workbooks strictly byte-for-byte unchanged!
    wb_hashes_after = {p: hashlib.sha256(p.read_bytes()).hexdigest() for p in paths.root.rglob("*.xlsx")}
    assert wb_hashes_before == wb_hashes_after


# =============================================================================
# 10. Priorities, Limits, Remainder, Cross-Country, Scope Guards & Edge Cases
# =============================================================================


def test_priorities_limits_remainder_cross_country_scope_guards_and_edge_cases(tmp_path: Path) -> None:
    """Verify owner priorities/limits/remainder, 3-way cent squeeze, cross-country isolation,
    quote/equivalent inflation disclosure, early-paid schedules, paid debt, invalid configs & scope guards."""
    acc_myr = _acc("A006", "Maybank", "MYR")
    acc_sar = _acc("A001", "D360 Daily", "SAR")

    # 1. Owner priorities, category limits, remainder weights & 3-way cent-exact squeeze
    e_sq = [
        _tx("01", acc_myr, "income_regular_allowance", date(2027, 1, 1), "C1", "1000.00", cat="Income"),
        _tx("02", acc_myr, "purchase", date(2027, 1, 5), "C1", "900.00", cat="Basic Needs"),
        _tx("03", acc_myr, "purchase", date(2027, 1, 6), "C1", "100.00", cat="Dining"),
        _tx("04", acc_myr, "purchase", date(2027, 1, 7), "C1", "100.00", cat="Entertainment"),
        _tx("05", acc_myr, "purchase", date(2027, 1, 8), "C1", "100.00", cat="Hobbies"),
        _tx("06", acc_myr, "income_regular_allowance", date(2027, 1, 31), "C2", "1000.00", cat="Income"),
    ]
    ds_sq = build_dataset_from_records(
        project_root=tmp_path,
        accounts=[acc_myr],
        entries=e_sq,
        config={
            "approved_budgets": {"MYR": {"Dining": "-50.00", "BadCat": "not_a_number"}},
            "budget_category_limits": {"MYR": {"Hobbies": "80.00", "BadLim": "-10.00"}},
            "budget_remainder_weights": {"MYR": {"BadW": "-1"}},
        },
        as_of_date=date(2027, 2, 5),
    )
    rep_sq = recommend_budgets(ds_sq)
    assert any("negative owner-approved budget" in w.lower() for w in rep_sq["warnings"])
    assert any("invalid owner-approved budget" in w.lower() for w in rep_sq["warnings"])
    m_sq = rep_sq["currencies"]["MYR"]
    assert all(m_sq["reconciliation"].values())
    # 1000 funding - 900 Basic Needs = 100.00 split proportionally across Dining(100), Entertainment(100), Hobbies(capped to 80)!
    # Total discretionary demand = 280.00 (NOT 300.00 because Hobbies is capped at 80.00!)
    assert m_sq["allocation_summary"]["unconstrained_discretionary_need"] == "280.00"
    assert m_sq["allocation_summary"]["feasible_discretionary_allocation"] == "100.00"
    assert m_sq["allocation_summary"]["unfunded_discretionary_shortfall"] == "180.00"
    cats_sq = {c["category"]: c for c in m_sq["categories"]}
    assert cats_sq["Dining"]["has_owner_approved_budget"] is False  # negative value safely ignored!
    disc_sum = sum(Decimal(cats_sq[k]["feasible_funded_allocation"]) for k in ("Dining", "Entertainment", "Hobbies"))
    assert disc_sum == Decimal("100.00")

    # Equal 3-way cent-exact squeeze (no limit cap): 100.00 across 3 equal 100.00 demands -> 33.34 + 33.33 + 33.33
    ds_eq3 = build_dataset_from_records(project_root=tmp_path, accounts=[acc_myr], entries=e_sq, as_of_date=date(2027, 2, 5))
    m_eq3 = recommend_budgets(ds_eq3)["currencies"]["MYR"]
    cats_eq3 = {c["category"]: c for c in m_eq3["categories"]}
    shares = sorted(Decimal(cats_eq3[k]["feasible_funded_allocation"]) for k in ("Dining", "Entertainment", "Hobbies"))
    assert shares == [Decimal("33.33"), Decimal("33.33"), Decimal("33.34")]
    assert all(m_eq3["reconciliation"].values())

    # Owner priorities + remainder distribution under surplus funding
    ds_surp = build_dataset_from_records(
        project_root=tmp_path,
        accounts=[acc_myr],
        entries=e_sq,
        config={
            "category_priorities": {"MYR": {"Hobbies": 1, "Dining": 2, "Entertainment": 3}},
            "budget_remainder_weights": {"MYR": {"Dining": "1", "Hobbies": "1"}},
            "budget_category_limits": {"MYR": {"Hobbies": "150.00"}},
        },
        as_of_date=date(2027, 2, 5),
    )
    # With 1050 funding: Basic Needs=900, Hobbies (prio 1) gets 100 fully, Dining (prio 2) gets 50, Entertainment (prio 3) gets 0!
    m_prio = recommend_budgets(ds_surp, available_funding_override={"MYR": "1050.00"})["currencies"]["MYR"]
    c_prio = {c["category"]: c for c in m_prio["categories"]}
    assert c_prio["Hobbies"]["feasible_funded_allocation"] == "100.00"
    assert c_prio["Dining"]["feasible_funded_allocation"] == "50.00"
    assert c_prio["Entertainment"]["feasible_funded_allocation"] == "0.00"
    assert all(m_prio["reconciliation"].values())

    # With 1400 funding (200 surplus): Hobbies capped at 150 (+50 rem), Dining takes remaining +150 -> total 1400 exact!
    m_rem = recommend_budgets(ds_surp, available_funding_override={"MYR": "1400.00"})["currencies"]["MYR"]
    c_rem = {c["category"]: c for c in m_rem["categories"]}
    assert c_rem["Hobbies"]["recommended_budget"] == "150.00"
    assert c_rem["Dining"]["recommended_budget"] == "250.00"
    assert m_rem["allocation_summary"]["unallocated_cycle_funds"] == "0.00"
    assert all(m_rem["reconciliation"].values())

    # 2. Cross-country MYR spending while traveling in Saudi Arabia + quote-backed inflation disclosure
    e_trv = [
        _tx("10", acc_myr, "income_regular_allowance", date(2027, 1, 1), "C1", "3000.00", cat="Income", country="Malaysia"),
        _tx("11", acc_myr, "purchase", date(2027, 1, 5), "C1", "100.00", cat="Basic Needs", sub="Rice", desc="Rice 10 kg", product_key="rice_std", unit_qty="10", unit_uom="kg", country="Malaysia"),
        _tx("11b", acc_myr, "purchase", date(2027, 1, 6), "C1", "10.00", cat="Transportation", sub="Parking", desc="Airport Parking 1 day", product_key="airport_park", unit_qty="1", unit_uom="day", country="Malaysia"),
        _tx("12", acc_myr, "income_regular_allowance", date(2027, 1, 31), "C2", "3000.00", cat="Income", country="Malaysia"),
        _tx("13", acc_myr, "purchase", date(2027, 2, 5), "C2", "100.00", cat="Basic Needs", sub="Rice", desc="Rice 10 kg", product_key="rice_std", unit_qty="10", unit_uom="kg", country="Malaysia"),
        _tx("13b", acc_myr, "purchase", date(2027, 2, 6), "C2", "10.00", cat="Transportation", sub="Parking", desc="Airport Parking 1 day", product_key="airport_park", unit_qty="1", unit_uom="day", country="Malaysia"),
        # Active C3: owner spends RM 10 in Malaysia then travels to Saudi Arabia and spends RM 80 on MYR card!
        _tx("14", acc_myr, "income_regular_allowance", date(2027, 3, 2), "C3", "3000.00", cat="Income", country="Malaysia"),
        _tx("14b", acc_myr, "purchase", date(2027, 3, 3), "C3", "10.00", cat="Transportation", sub="Parking", desc="Airport Parking 1 day", product_key="airport_park", unit_qty="1", unit_uom="day", country="Malaysia"),
        _tx("15", acc_myr, "purchase", date(2027, 3, 5), "C3", "80.00", cat="Dining", desc="Riyadh Meal on MYR card", country="Saudi Arabia"),
        # Separate SAR transaction so scope-mismatch test has a SAR market/subscription
        _tx("16", acc_sar, "subscription_individual", date(2027, 1, 5), "C1", "50.00", cat="Subscriptions", desc="CloudSAR", merchant="CloudSAR", country="Saudi Arabia"),
        _tx("17", acc_sar, "subscription_individual", date(2027, 2, 5), "C2", "50.00", cat="Subscriptions", desc="CloudSAR", merchant="CloudSAR", country="Saudi Arabia"),
    ]
    cfg_quote = {
        "product_quotes": [
            {
                "quote_id": "q_rice_mar",
                "product_key": "rice_std",
                "country": "Malaysia",
                "currency": "MYR",
                "price": "125.00",
                "unit_quantity": "10",
                "unit_of_measure": "kg",
                "quote_date": "2027-03-04",
            }
        ],
        "recurring_schedules": [
            # Rent due Mar 2 ALREADY PAID EARLY on Feb 28!
            {
                "schedule_id": "sched_early_rent",
                "name": "Early Paid Rent",
                "currency": "MYR",
                "category": "Housing",
                "amount": "700.00",
                "posted_transaction_ids": ["18"],
                "recurrence": {"frequency": "monthly", "start": "2027-02-02", "interval": 1, "day_of_month": 2},
            }
        ],
    }
    e_trv.append(_tx("18", acc_myr, "purchase", date(2027, 2, 28), "C2", "700.00", cat="Housing", sub="Rent", desc="Early Paid Rent", country="Malaysia"))
    # Debt already partially repaid inside Cycle 3 + remaining unpaid due in Cycle 3
    ob_mix = ObligationRecord(
        "OB-MIX", "loan_payable", "Faisal", "MYR", Decimal("300.00"), due_date="2027-03-20",
        settlements=[SettlementPaymentRecord(settlement_tx_id="19", amount=Decimal("100.00"), local_date="2027-03-06", local_time="10:00:00", country="Malaysia")],
    )
    e_trv.append(_tx("19", acc_myr, "loan_borrowed", date(2027, 1, 15), "C1", "300.00", cat="Loans", country="Malaysia", obligations=[ob_mix]))

    ds_trv = build_dataset_from_records(project_root=tmp_path, accounts=[acc_myr, acc_sar], entries=e_trv, config=cfg_quote, as_of_date=date(2027, 3, 10))

    # A. Traveling in Saudi Arabia with MYR -> active_country is Saudi Arabia -> Malaysia MYR inflation MUST NOT apply!
    rep_sa_myr = recommend_budgets(ds_trv, currency="MYR")
    m_sa = rep_sa_myr["currencies"]["MYR"]
    assert m_sa["active_country"] == "Saudi Arabia"
    bn_sa = next(c for c in m_sa["categories"] if c["category"] == "Basic Needs")
    assert bn_sa["inflation_adjustment"]["applied"] is False
    assert bn_sa["recommended_budget"] == "100.00"
    # Early-paid rent on Feb 28 settled the Mar 2 occurrence -> 0.00 upcoming in Cycle 3!
    early_row = next(s for s in m_sa["commitments_summary"]["recurring_schedules"] if s["schedule_id"] == "sched_early_rent")
    assert early_row["settled_early_dates"] == ["2027-03-02"]
    assert early_row["unpaid_dates"] == []
    assert early_row["upcoming_expected_amount"] == "0.00"
    # Debt: 100 paid in cycle + 200 unpaid due in cycle = 300 cycle debt commitment!
    assert m_sa["obligations_summary"]["owner_owes_paid_in_cycle"] == "100.00"
    assert m_sa["obligations_summary"]["owner_owes_due_unpaid"] == "200.00"
    assert m_sa["obligations_summary"]["owner_owes_cycle_commitment_total"] == "300.00"

    # B. Explicitly targeting country="Malaysia" -> quote-backed +25% inflation IS applied & source disclosed!
    rep_my_quote = recommend_budgets(ds_trv, currency="MYR", country="Malaysia")
    bn_my = next(c for c in rep_my_quote["currencies"]["MYR"]["categories"] if c["category"] == "Basic Needs")
    assert bn_my["inflation_adjustment"]["applied"] is True
    assert bn_my["inflation_adjustment"]["applied_pct"] == "25.00"
    assert bn_my["inflation_adjustment"]["price_source_kind"] == "quote_backed_only"
    assert "quote_backed_only" in bn_my["rationale"]
    assert bn_my["recommended_budget"] == "125.00"

    # C. Scope-mismatched caller reports (MYR-only subscription & inflation reports passed to SAR budget) caught & recomputed!
    myr_only_subs = analyze_subscriptions(ds_trv, currency="MYR")
    myr_only_inf = analyze_personal_inflation(ds_trv, currency="MYR", country="Malaysia")
    rep_scope = recommend_budgets(ds_trv, currency="SAR", subscription_report=myr_only_subs, inflation_report=myr_only_inf)
    assert any("omitted SAR" in w for w in rep_scope["warnings"])
    assert any("omitted market Saudi Arabia (SAR)" in w for w in rep_scope["warnings"])
    assert "Subscriptions" in {c["category"] for c in rep_scope["currencies"]["SAR"]["categories"]}
