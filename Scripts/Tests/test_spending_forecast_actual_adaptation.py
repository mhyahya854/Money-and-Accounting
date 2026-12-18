"""Focused Feature 2 (Spending Forecasts) & Actual Budget Adaptation Verification Suite.

Independently verifies:
- Actual Budget MIT-adapted primitives (`RecurConfig`, `get_schedule_dates`,
  `get_future_occurrence_dates`, `get_schedule_occurrence_match_start_date`,
  `index_posted_schedule_transactions`, `is_schedule_occurrence_posted`,
  `build_future_schedule_occurrences`, `build_forecast_date_context`,
  `index_schedule_occurrences`)
- Strict point-in-time historical isolation (zero future-cycle, future-refund,
  future-subscription, future-commitment, or future-seasonal leakage)
- Irregular, early, delayed, cross-month, cross-year, incomplete-first, completed,
  overrun, zero-spending-day, multi-currency, and caller-override income cycles
- Explicit rejection of unknown / blank target cycles (no silent fallback)
- Bounded recurring expansion beyond 12 occurrences with runaway safety cap
- Explicit zero personal subscription cost preservation (never falsy fallback to gross)
- Already-paid recurring occurrence suppression via schedule identity & clamped lookback
- Duplicate, paid, shared, and schedule-overlapping future commitment deduplication
- Month-end, February, leap-year, and year-transition calendar recurrence without
  inventing calendar rules for uncertain inferred cadences
- Financial policy enforcement (transfers, cash withdrawals, FX exchanges, loans,
  deposits, reimbursements, shared payments, advances, gifts, income, refunds)
- Exact Decimal reconciliation, uncertainty ordering, heuristic vs CI honesty, and
  genuinely out-of-sample forecast-model vs median-baseline accuracy
- JSON, offline HTML+SVG, and derived Excel+LineChart consistency while keeping
  canonical Excel workbooks 100% byte-for-byte read-only.
"""

from __future__ import annotations

import json
import sys
from datetime import date, time, timedelta
from decimal import Decimal
from pathlib import Path
from typing import Any, Dict, List

import openpyxl
import pytest

SCRIPTS_DIR = Path(__file__).resolve().parent.parent
if str(SCRIPTS_DIR) not in sys.path:
    sys.path.insert(0, str(SCRIPTS_DIR))

import Transaction as tx_module  # noqa: E402
from accounting_core.html_proof import sha256_file  # noqa: E402
from accounting_core.intelligence import (  # noqa: E402
    PostedScheduleTransaction,
    RecurConfig,
    ScheduleSpec,
    TxEntry,
    analyze_spending,
    build_dataset_from_records,
    build_forecast_date_context,
    build_future_schedule_occurrences,
    export_full_report_bundle,
    forecast_spending,
    generate_full_intelligence_report,
    get_future_occurrence_dates,
    get_schedule_dates,
    get_schedule_occurrence_match_start_date,
    index_posted_schedule_transactions,
    index_schedule_occurrences,
    is_schedule_occurrence_posted,
    load_intelligence_dataset,
)
from accounting_core.models import (  # noqa: E402
    AccountRecord,
    ObligationRecord,
    TransactionItem,
    TransactionRecord,
)
from test_financial_intelligence import _commit_payload, _init_isolated_workspace  # noqa: E402


def _acc(account_id: str, display: str, currency: str) -> AccountRecord:
    return AccountRecord(
        account_id=account_id,
        institution=display.split()[0],
        account_name=display,
        display_name=display,
        currency=currency,
        account_type="Physical Cash" if "Cash" in display else "Bank",
        status="Active",
        date_added="2026-12-21",
        actual_opening_date="2026-12-21",
        relative_folder=f"Accounts/{account_id}",
    )


def _entry(
    acc: AccountRecord,
    tx_id: str,
    tx_type: str,
    d: date,
    amount: str,
    *,
    category: str = "Basic Needs",
    subcategory: str = "Groceries",
    flow: str = "outgoing",
    country: str = "Malaysia",
    cycle: str = "Cycle 1",
    merchant: str = "Local Market",
    title: str | None = None,
    items: List[TransactionItem] | None = None,
    obligations: List[ObligationRecord] | None = None,
    related_ids: List[str] | None = None,
    t: time = time(12, 0),
) -> TxEntry:
    amt = Decimal(amount)
    lbl = title or merchant
    if items is None:
        items = [
            TransactionItem(
                description=lbl,
                category=category,
                subcategory=subcategory,
                pre_tax_price=amt,
                tax_amount=Decimal("0.00"),
                final_price=amt,
                tax_mode="exempt",
            )
        ]
    tx = TransactionRecord(
        transaction_id=tx_id,
        account_id=acc.account_id,
        account_display_name=acc.display_name,
        currency=acc.currency,
        transaction_type=tx_type,
        flow_direction=flow,
        title=lbl,
        summary_description=lbl,
        primary_category=category,
        primary_subcategory=subcategory,
        merchant=merchant,
        local_date=d,
        local_time=t,
        country=country,
        income_cycle=cycle,
        items=items,
        verified_total=amt,
        balance_before=Decimal("5000.00"),
        balance_after=Decimal("5000.00") + amt if flow == "incoming" else Decimal("5000.00") - amt,
        obligations=obligations or [],
        related_transaction_ids=related_ids or [],
    )
    return TxEntry(tx, acc, d.year, f"{acc.relative_folder}/{d.year}/{d.year}.xlsx")


def test_actual_budget_schedule_and_projection_primitives() -> None:
    """Verify adapted Actual Budget occurrence expansion, clamping, posted matching, and indexing."""
    # 1. Single date inside/outside window and count=0
    assert get_schedule_dates(date(2027, 1, 15), start=date(2027, 1, 1), end=date(2027, 1, 31)) == [date(2027, 1, 15)]
    assert get_schedule_dates(date(2027, 2, 15), start=date(2027, 1, 1), end=date(2027, 1, 31)) == []
    assert get_schedule_dates(date(2027, 1, 15), start=date(2027, 1, 1), count=0) == []

    # 2. Invalid requests rejected fail-closed (Actual Budget occurrences.test.ts parity)
    with pytest.raises(ValueError, match="needs an `end` date or a `count`"):
        get_schedule_dates(RecurConfig("daily", start=date(2027, 1, 1)), start=date(2027, 1, 1))
    with pytest.raises(ValueError, match="weekend_solve_mode"):
        RecurConfig("daily", start=date(2027, 1, 1), skip_weekend=True)

    # 3. Month-end clamping: 31st, 30th (no overshoot to 31), 29th, -1, leap year & non-leap year
    r31_leap = RecurConfig("monthly", start=date(2028, 1, 31), day_of_month=31)
    assert get_schedule_dates(r31_leap, start=date(2028, 1, 1), count=7) == [
        date(2028, 1, 31),
        date(2028, 2, 29),
        date(2028, 3, 31),
        date(2028, 4, 30),
        date(2028, 5, 31),
        date(2028, 6, 30),
        date(2028, 7, 31),
    ]
    r31_nonleap = RecurConfig("monthly", start=date(2027, 1, 31), day_of_month=31)
    assert get_schedule_dates(r31_nonleap, start=date(2027, 1, 1), count=3) == [
        date(2027, 1, 31),
        date(2027, 2, 28),
        date(2027, 3, 31),
    ]
    r30 = RecurConfig("monthly", start=date(2028, 1, 30), day_of_month=30)
    assert get_schedule_dates(r30, start=date(2028, 1, 1), count=3) == [
        date(2028, 1, 30),
        date(2028, 2, 29),
        date(2028, 3, 30),
    ]
    r_last = RecurConfig("monthly", start=date(2028, 1, 1), day_of_month=-1)
    assert get_schedule_dates(r_last, start=date(2028, 1, 1), end=date(2028, 4, 30)) == [
        date(2028, 1, 31),
        date(2028, 2, 29),
        date(2028, 3, 31),
        date(2028, 4, 30),
    ]

    # 4. Quarterly (interval=3) on 31st across year transition & annual Feb 29 across leap cycle
    rq = RecurConfig("monthly", start=date(2027, 1, 31), interval=3, day_of_month=31)
    assert get_schedule_dates(rq, start=date(2027, 1, 1), count=5) == [
        date(2027, 1, 31),
        date(2027, 4, 30),
        date(2027, 7, 31),
        date(2027, 10, 31),
        date(2028, 1, 31),
    ]
    ry_leap = RecurConfig("yearly", start=date(2028, 2, 29))
    assert get_schedule_dates(ry_leap, start=date(2028, 1, 1), count=5) == [
        date(2028, 2, 29),
        date(2029, 2, 28),
        date(2030, 2, 28),
        date(2031, 2, 28),
        date(2032, 2, 29),
    ]

    # 5. End modes (`on_date`, `after_n_occurrences`) and past end_date < start
    r_cnt = RecurConfig("monthly", start=date(2027, 1, 10), end_mode="after_n_occurrences", end_occurrences=3)
    assert get_schedule_dates(r_cnt, start=date(2027, 1, 1)) == [
        date(2027, 1, 10),
        date(2027, 2, 10),
        date(2027, 3, 10),
    ]
    r_end = RecurConfig("weekly", start=date(2027, 1, 1), end_mode="on_date", end_date=date(2027, 1, 20))
    assert get_schedule_dates(r_end, start=date(2027, 1, 1)) == [
        date(2027, 1, 1),
        date(2027, 1, 8),
        date(2027, 1, 15),
    ]
    r_past = RecurConfig("monthly", start=date(2027, 3, 10), end_mode="on_date", end_date=date(2027, 1, 10))
    assert get_schedule_dates(r_past, start=date(2027, 1, 1), end=date(2027, 12, 31)) == []

    # 6. Weekend shifting and duplicate collapse (Sat + Sun both moving to Mon emitted once)
    r_wknd = RecurConfig("daily", start=date(2024, 6, 1), skip_weekend=True, weekend_solve_mode="after")
    assert get_schedule_dates(r_wknd, start=date(2024, 6, 1), count=3) == [
        date(2024, 6, 3),
        date(2024, 6, 4),
        date(2024, 6, 5),
    ]
    r_before = RecurConfig("monthly", start=date(2024, 6, 1), skip_weekend=True, weekend_solve_mode="before")
    assert get_schedule_dates(r_before, start=date(2024, 5, 1), end=date(2024, 5, 31)) == [date(2024, 5, 31)]
    assert get_schedule_dates(r_before, start=date(2024, 6, 1), end=date(2024, 6, 30)) == []

    # 7. Posted occurrence matching & Actual Budget #8558 daily lookback clamping
    daily_sched = ScheduleSpec(
        schedule_id="daily-1", name="Transit", currency="MYR", amount=Decimal("5.00"),
        date_rule=RecurConfig("daily", start=date(2027, 3, 1)), cadence="daily", exact_date=False,
    )
    assert get_schedule_occurrence_match_start_date(daily_sched, date(2027, 3, 10)) == date(2027, 3, 10)
    posted_daily = index_posted_schedule_transactions(
        [PostedScheduleTransaction("daily-1", date(2027, 3, 9), "01", Decimal("5.00"))]
    )
    assert is_schedule_occurrence_posted(daily_sched, date(2027, 3, 10), posted_daily["daily-1"]) is False
    assert is_schedule_occurrence_posted(daily_sched, date(2027, 3, 9), posted_daily["daily-1"]) is True

    monthly_sched = ScheduleSpec(
        schedule_id="monthly-1", name="Internet", currency="SAR", amount=Decimal("100.00"),
        date_rule=RecurConfig("monthly", start=date(2027, 1, 15)), cadence="monthly", exact_date=False,
    )
    assert get_schedule_occurrence_match_start_date(monthly_sched, date(2027, 3, 15)) == date(2027, 3, 13)
    posted_early = index_posted_schedule_transactions(
        [PostedScheduleTransaction("monthly-1", date(2027, 3, 13), "02", Decimal("100.00"))]
    )
    occs, skipped = build_future_schedule_occurrences(
        [monthly_sched],
        window_start=date(2027, 3, 14),
        window_end=date(2027, 4, 30),
        posted_by_schedule_id=posted_early,
    )
    assert [o.occurrence_date for o in occs] == [date(2027, 4, 15)]
    assert len(skipped) == 1 and skipped[0]["occurrence_date"] == "2027-03-15"

    # 8. ForecastDateContext and index_schedule_occurrences boundaries
    ctx = build_forecast_date_context(
        cycle_start_date=date(2027, 3, 1),
        actual_as_of_date=date(2027, 3, 14),
        cycle_last_tx_date=date(2027, 3, 13),
        is_completed_cycle=False,
        verified_cycle_end_date=None,
        estimated_cycle_days=31,
        boundary_status="estimated_from_history",
    )
    assert ctx.first_forecast_date == date(2027, 3, 15)
    assert ctx.forecast_end_date == date(2027, 3, 31)
    idx_map = index_schedule_occurrences(occs, first_forecast_date=ctx.first_forecast_date, forecast_end_date=ctx.forecast_end_date)
    assert idx_map == {}  # 2027-04-15 is outside [2027-03-15, 2027-03-31]


def test_historical_leakage_completed_boundaries_and_unknown_cycle(tmp_path: Path) -> None:
    """Verify zero future leakage for historical targets, exact completed boundaries, and unknown-cycle error."""
    acc = _acc("A006", "Maybank", "MYR")
    entries_c1_c2 = [
        _entry(acc, "01", "income_regular_allowance", date(2027, 1, 1), "2000.00", category="Income", subcategory="Regular Allowance", flow="incoming", cycle="Cycle 1", merchant="Family"),
        _entry(acc, "02", "purchase", date(2027, 1, 5), "300.00", cycle="Cycle 1", merchant="Grocery"),
        _entry(acc, "03", "subscription_individual", date(2027, 1, 10), "50.00", category="Subscriptions", subcategory="Streaming", cycle="Cycle 1", merchant="StreamA"),
        _entry(acc, "04", "income_regular_allowance", date(2027, 1, 26), "2000.00", category="Income", subcategory="Regular Allowance", flow="incoming", cycle="Cycle 2", merchant="Family"),
        _entry(acc, "05", "purchase", date(2027, 2, 1), "250.00", cycle="Cycle 2", merchant="Grocery"),
        _entry(acc, "06", "subscription_individual", date(2027, 2, 10), "50.00", category="Subscriptions", subcategory="Streaming", cycle="Cycle 2", merchant="StreamA"),
        # Cycle 3 starts on 2027-02-20 -> confirms Cycle 2 ended 2027-02-19 (25 days, NOT 30!)
        _entry(acc, "07", "income_regular_allowance", date(2027, 2, 20), "2000.00", category="Income", subcategory="Regular Allowance", flow="incoming", cycle="Cycle 3", merchant="Family"),
    ]
    # Future cycles C3..C5 with massive spending, a linked refund back to Cycle 1, and a new expensive subscription
    future_entries = [
        _entry(acc, "08", "purchase", date(2027, 2, 25), "9000.00", cycle="Cycle 3", merchant="Luxury"),
        _entry(acc, "09", "refund_partial", date(2027, 3, 5), "100.00", category="Refunds", subcategory="Partial Refund", flow="incoming", cycle="Cycle 3", merchant="Grocery", related_ids=["02"]),
        _entry(acc, "10", "subscription_individual", date(2027, 3, 10), "200.00", category="Subscriptions", subcategory="Streaming", cycle="Cycle 3", merchant="StreamA"),  # 4x price hike in future!
        _entry(acc, "11", "income_regular_allowance", date(2027, 3, 25), "2000.00", category="Income", subcategory="Regular Allowance", flow="incoming", cycle="Cycle 4", merchant="Family"),
        _entry(acc, "12", "purchase", date(2027, 4, 2), "8000.00", cycle="Cycle 4", merchant="Luxury"),
        _entry(acc, "13", "subscription_individual", date(2027, 4, 10), "200.00", category="Subscriptions", subcategory="Streaming", cycle="Cycle 4", merchant="StreamA"),
        _entry(acc, "14", "subscription_individual", date(2027, 4, 12), "500.00", category="Subscriptions", subcategory="Cloud", cycle="Cycle 4", merchant="FutureCloud"),
        _entry(acc, "15", "income_regular_allowance", date(2027, 4, 25), "2000.00", category="Income", subcategory="Regular Allowance", flow="incoming", cycle="Cycle 5", merchant="Family"),
        _entry(acc, "16", "purchase", date(2027, 4, 28), "500.00", cycle="Cycle 5", merchant="Grocery"),
    ]
    cfg = {
        "future_commitments": [
            {"commitment_id": "cm-future", "name": "Late Confirmed Fee", "currency": "MYR", "amount": "777.00", "expected_date": "2027-02-28", "confirmed_on": "2027-02-22"},
        ]
    }

    ds_early = build_dataset_from_records(
        project_root=tmp_path, accounts=[acc], entries=entries_c1_c2, config=cfg, as_of_date=date(2027, 2, 20)
    )
    ds_full = build_dataset_from_records(
        project_root=tmp_path, accounts=[acc], entries=entries_c1_c2 + future_entries, config=cfg, as_of_date=date(2027, 5, 1)
    )

    sf_early = forecast_spending(ds_early, target_cycle="Cycle 2")["currencies"]["MYR"]
    sf_full = forecast_spending(ds_full, target_cycle="Cycle 2")["currencies"]["MYR"]

    # 1. Exact completed cycle boundaries (2027-01-26 .. 2027-02-19 = 25 days, NOT estimated 30d!)
    assert sf_full["is_completed_cycle"] is True
    assert sf_full["cycle_boundary_status"] == "confirmed_completed_cycle"
    assert sf_full["cycle_start_date"] == "2027-01-26"
    assert sf_full["projected_cycle_end_date"] == "2027-02-19"
    assert sf_full["estimated_cycle_days"] == 25
    assert sf_full["remaining_days"] == 0
    assert sf_full["actual_to_date"] == "300.00"
    assert sf_full["predicted_remaining"]["expected"] == "0.00"

    # 2. ZERO historical information leakage: full-history forecast for Cycle 2 MUST match early-cutoff snapshot identically!
    assert sf_full["uncertainty"]["completed_cycles_used"] == 1  # ONLY Cycle 1, NEVER Cycles 3 or 4!
    assert sf_full["actual_to_date"] == sf_early["actual_to_date"]
    assert sf_full["next_full_cycle_forecast"]["expected"] == sf_early["next_full_cycle_forecast"]["expected"]
    assert sf_full["next_full_cycle_forecast"]["recurring_expenses_expected"] == "50.00"  # NOT 200.00 price hike or 500.00 FutureCloud!
    assert sf_full["next_full_cycle_forecast"]["known_commitments_expected"] == "0.00"  # cm-future confirmed on 2027-02-22 > 2027-02-19!
    assert sf_full["historical_accuracy"] == sf_early["historical_accuracy"]

    # 3. Unknown & blank target cycles must return explicit error (never silently forecast Cycle 5!)
    bad = forecast_spending(ds_full, target_cycle="Cycle 999")
    assert bad["status"] == "target_cycle_not_found"
    assert "error" in bad
    assert bad["currencies"]["MYR"]["status"] == "target_cycle_not_found"
    assert "Cycle 5" in bad["currencies"]["MYR"]["available_cycles"]

    blank = forecast_spending(ds_full, target_cycle="   ")
    assert blank["status"] == "target_cycle_not_found"


def test_recurring_over_12_zero_personal_cost_already_paid_and_dedup_commitments(tmp_path: Path) -> None:
    """Verify >12 recurring occurrences, zero personal cost preservation, already-paid skip, and commitment dedup."""
    acc = _acc("A002", "D360 Online Subscriptions", "SAR")
    entries = [
        # Weekly coaching SAR 25 every Monday (3 prior charges to confirm weekly cadence)
        _entry(acc, "01", "subscription_individual", date(2027, 1, 4), "25.00", category="Subscriptions", subcategory="Education", cycle="Cycle 1", merchant="WeeklyTutor"),
        _entry(acc, "02", "subscription_individual", date(2027, 1, 11), "25.00", category="Subscriptions", subcategory="Education", cycle="Cycle 1", merchant="WeeklyTutor"),
        _entry(acc, "03", "subscription_individual", date(2027, 1, 18), "25.00", category="Subscriptions", subcategory="Education", cycle="Cycle 1", merchant="WeeklyTutor"),
        # Fully reimbursed shared subscription: owner pays SAR 60, friend owes SAR 60 -> personal cost MUST remain 0.00!
        _entry(
            acc, "04", "subscription_shared", date(2027, 1, 5), "60.00",
            category="Subscriptions", subcategory="Cloud", cycle="Cycle 1", merchant="FriendOnlyCloud",
            obligations=[ObligationRecord("OB-04-01", "subscription_shared", "Omar", "SAR", Decimal("60.00"))],
        ),
        _entry(
            acc, "05", "subscription_shared", date(2027, 2, 5), "60.00",
            category="Subscriptions", subcategory="Cloud", cycle="Cycle 2", merchant="FriendOnlyCloud",
            obligations=[ObligationRecord("OB-05-01", "subscription_shared", "Omar", "SAR", Decimal("60.00"))],
        ),
        # Monthly streaming billed on 15th (Jan 15, Feb 15); March bill already paid 2 days early on Mar 13 (linked via configured schedule)
        _entry(acc, "06", "subscription_individual", date(2027, 1, 15), "40.00", category="Subscriptions", subcategory="Streaming", cycle="Cycle 1", merchant="StreamPro"),
        _entry(acc, "07", "subscription_individual", date(2027, 2, 15), "40.00", category="Subscriptions", subcategory="Streaming", cycle="Cycle 2", merchant="StreamPro"),
        _entry(acc, "08", "subscription_individual", date(2027, 3, 13), "40.00", category="Subscriptions", subcategory="Streaming", cycle="Cycle 3", merchant="StreamPro"),
        # Already-paid exam fee transaction in Cycle 3
        _entry(acc, "09", "purchase", date(2027, 3, 12), "120.00", category="Education", subcategory="Exams", cycle="Cycle 3", merchant="UniExam"),
        # Keep WeeklyTutor active into March
        _entry(acc, "10", "subscription_individual", date(2027, 3, 8), "25.00", category="Subscriptions", subcategory="Education", cycle="Cycle 3", merchant="WeeklyTutor"),
    ]
    config = {
        "recurring_schedules": [
            {
                "schedule_id": "sched-streampro",
                "service_key": "streampro",
                "name": "StreamPro",
                "currency": "SAR",
                "amount": "40.00",
                "recurrence": {"frequency": "monthly", "start": "2027-01-15", "day_of_month": 15},
                "posted_transaction_ids": ["06", "07", "08"],
            }
        ],
        "future_commitments": [
            # Duplicate entries -> must count ONCE (SAR 200 personal out of 300 gross, 100 reimbursable)
            {"commitment_id": "cm-trip", "name": "Conference Ticket", "currency": "SAR", "amount": "300.00", "reimbursable_amount": "100.00", "expected_date": "2027-03-20", "category": "Education"},
            {"commitment_id": "cm-trip", "name": "Conference Ticket", "currency": "SAR", "amount": "300.00", "reimbursable_amount": "100.00", "expected_date": "2027-03-20", "category": "Education"},
            # Distinct commitment on SAME date -> must ALSO be kept!
            {"commitment_id": "cm-lab", "name": "Lab Deposit Fee", "currency": "SAR", "amount": "50.00", "expected_date": "2027-03-20", "category": "Education"},
            # Already-paid commitment linked by paid_transaction_id -> must be skipped!
            {"commitment_id": "cm-exam", "name": "Uni Exam", "currency": "SAR", "amount": "120.00", "expected_date": "2027-03-22", "paid_transaction_id": "09"},
            # Commitment with explicit 0 personal_amount -> must stay 0, NOT fall back to 900!
            {"commitment_id": "cm-zero", "name": "Friend Paid Ticket", "currency": "SAR", "amount": "900.00", "personal_amount": Decimal("0.00"), "expected_date": "2027-03-25"},
            # Commitment explicitly linked by schedule_id overriding Apr 15 StreamPro to 45.00 -> must NOT double-count with StreamPro recurring!
            {"commitment_id": "cm-stream-apr", "name": "StreamPro Confirmed Renewal", "currency": "SAR", "amount": "45.00", "expected_date": "2027-04-15", "schedule_id": "sched-streampro"},
        ],
    }

    ds = build_dataset_from_records(
        project_root=tmp_path, accounts=[acc], entries=entries, config=config, as_of_date=date(2027, 3, 14)
    )

    # 1. Explicit 180-day forecast override -> WeeklyTutor must emit > 12 occurrences (25 Mondays!)
    sf = forecast_spending(ds, forecast_days_override=180)["currencies"]["SAR"]
    weekly_occs = [u for u in sf["upcoming_recurring_expenses"] if u["service"] == "WeeklyTutor"]
    assert len(weekly_occs) > 12  # Proves arbitrary 12-iteration cap is eliminated!

    # 2. Zero personal subscription cost: FriendOnlyCloud NEVER projected as SAR 60.00!
    assert all(u["service"] != "FriendOnlyCloud" for u in sf["upcoming_recurring_expenses"])
    # Also test custom subscription_report with numeric 0 / Decimal('0.00')
    custom_subs = {
        "as_of_date": "2027-03-14",
        "currencies": {
            "SAR": {
                "subscriptions": [
                    {
                        "service_key": "zero_sub",
                        "service": "ZeroSub",
                        "cadence": "monthly",
                        "cadence_days": 30,
                        "status": "active",
                        "latest_amount": "99.00",
                        "personal_net_cost_per_cycle": Decimal("0.00"),
                        "expected_next_renewal_date": "2027-03-20",
                        "transaction_ids": [],
                    }
                ]
            }
        },
    }
    sf_zero = forecast_spending(ds, subscription_report=custom_subs, forecast_days_override=30)["currencies"]["SAR"]
    assert all(u["service"] != "ZeroSub" for u in sf_zero["upcoming_recurring_expenses"])

    # 3. Already-paid March 15 StreamPro (paid 2 days early on Mar 13) skipped via Actual Budget posted check!
    stream_dates = [u["expected_date"] for u in sf["upcoming_recurring_expenses"] if u["schedule_id"] == "sched-streampro"]
    assert "2027-03-15" not in stream_dates
    assert any(s["occurrence_date"] == "2027-03-15" for s in sf["deduplication_summary"]["skipped_already_paid_occurrences"])

    # 4. April 15 StreamPro superseded by owner-confirmed commitment (45.00), NOT double-counted!
    assert "2027-04-15" not in stream_dates
    assert any(s["occurrence_date"] == "2027-04-15" for s in sf["deduplication_summary"]["suppressed_overlapping_recurring"])

    # 5. Commitments total = 200.00 (Conference personal share, deduplicated) + 50.00 (Lab) + 45.00 (StreamPro Apr) = 295.00!
    assert sf["predicted_remaining"]["known_commitments_included"] == "295.00"
    assert len(sf["upcoming_known_commitments"]) == 3


def test_calendar_recurrence_month_end_leap_year_and_uncertain_cadence(tmp_path: Path) -> None:
    """Verify month-end, Feb/leap-year, year-transition calendar rules AND no invented calendar rules on uncertain cadence."""
    acc = _acc("A001", "D360 Daily Purchases", "SAR")
    entries = [
        # Confirmed month-end (31st -> Feb 28) subscription: must project Mar 31, Apr 30, ..., Feb 29 (2028 leap!), Mar 31
        _entry(acc, "01", "subscription_individual", date(2027, 1, 31), "100.00", category="Subscriptions", subcategory="Housing", cycle="Cycle 1", merchant="MonthEndRent"),
        _entry(acc, "02", "subscription_individual", date(2027, 2, 28), "100.00", category="Subscriptions", subcategory="Housing", cycle="Cycle 2", merchant="MonthEndRent"),
        # Uncertain inferred recurring merchant with drifting calendar days (Jan 5, Feb 2, Mar 7 -> intervals 28, 33)
        _entry(acc, "03", "purchase", date(2027, 1, 5), "80.00", category="Personal Care", subcategory="Barber", cycle="Cycle 1", merchant="DriftingBarber"),
        _entry(acc, "04", "purchase", date(2027, 2, 2), "80.00", category="Personal Care", subcategory="Barber", cycle="Cycle 2", merchant="DriftingBarber"),
        _entry(acc, "05", "purchase", date(2027, 3, 7), "80.00", category="Personal Care", subcategory="Barber", cycle="Cycle 3", merchant="DriftingBarber"),
    ]
    ds = build_dataset_from_records(
        project_root=tmp_path, accounts=[acc], entries=entries, as_of_date=date(2027, 3, 10)
    )
    # 400-day horizon from Cycle 3 start (2027-03-07) covers 2027-03-31 .. 2028-04-09 (crosses year + Feb 29, 2028!)
    sf = forecast_spending(ds, forecast_days_override=400)["currencies"]["SAR"]
    rent_occs = [u for u in sf["upcoming_recurring_expenses"] if u["service"] == "MonthEndRent"]
    rent_dates = [u["expected_date"] for u in rent_occs]
    assert all(u["rule_kind"] == "confirmed_calendar_rule" for u in rent_occs)
    assert "2027-03-31" in rent_dates
    assert "2027-04-30" in rent_dates
    assert "2027-12-31" in rent_dates
    assert "2028-01-31" in rent_dates
    assert "2028-02-29" in rent_dates  # Exact leap-year February 29!
    assert "2028-03-31" in rent_dates

    barber_occs = [u for u in sf["upcoming_recurring_expenses"] if u["service"] == "DriftingBarber"]
    assert barber_occs
    assert all(u["rule_kind"] == "inferred_interval_days" for u in barber_occs)  # Did NOT invent a calendar anchor day!


def test_income_cycles_irregular_incomplete_first_overrun_multicurrency_and_accounting_rules(tmp_path: Path) -> None:
    """Verify irregular/early/delayed/overrun/incomplete-first cycles, zero-spend days, multi-currency, and accounting exclusions."""
    acc_sar = _acc("A001", "D360 Daily", "SAR")
    acc_myr = _acc("A006", "Maybank", "MYR")
    acc_pkr = _acc("A005", "Wise PKR", "PKR")

    entries = [
        # Incomplete first cycle (5-day pre-allowance stub Dec 21..Dec 25) -> MUST be excluded from full-cycle duration median!
        _entry(acc_myr, "01", "purchase", date(2026, 12, 21), "50.00", cycle="Cycle 0", merchant="StubCafe"),
        # Cycle 1: 2026-12-26 .. 2027-01-24 (30 days, cross-year!)
        _entry(acc_myr, "02", "income_regular_allowance", date(2026, 12, 26), "3000.00", category="Income", subcategory="Regular Allowance", flow="incoming", cycle="Cycle 1", merchant="Allowance"),
        _entry(acc_myr, "03", "purchase", date(2027, 1, 2), "600.00", cycle="Cycle 1", merchant="Market"),
        # Additional allowance & gift received in Cycle 1 MUST NOT initiate a new cycle or count as spending
        _entry(acc_myr, "04", "income_additional_allowance", date(2027, 1, 10), "500.00", category="Income", subcategory="Additional Allowance", flow="incoming", cycle="Cycle 1", merchant="Bonus"),
        _entry(acc_myr, "05", "gift_monetary_received", date(2027, 1, 12), "200.00", category="Gifts", subcategory="Received", flow="incoming", cycle="Cycle 1", merchant="Uncle"),
        # Non-expenditure items in Cycle 1: transfer, cash withdrawal, FX exchange, loan, deposit, advance, reimbursement
        _entry(acc_myr, "06", "internal_transfer", date(2027, 1, 13), "400.00", category="Transfers", subcategory="Own Account", cycle="Cycle 1", merchant="Transfer"),
        _entry(acc_myr, "07", "cash_withdrawal", date(2027, 1, 14), "300.00", category="Transfers", subcategory="ATM", cycle="Cycle 1", merchant="ATM"),
        _entry(acc_myr, "08", "currency_exchange", date(2027, 1, 15), "250.00", category="Transfers", subcategory="FX", cycle="Cycle 1", merchant="WiseFX"),
        _entry(acc_sar, "08", "currency_exchange", date(2027, 1, 15), "220.00", category="Transfers", subcategory="FX", flow="incoming", cycle="Cycle 1", merchant="WiseFX"),
        _entry(acc_myr, "09", "loan_lent", date(2027, 1, 16), "500.00", category="Loans", subcategory="Lent", cycle="Cycle 1", merchant="FriendLoan"),
        _entry(acc_myr, "10", "deposit_paid", date(2027, 1, 17), "1000.00", category="Refundable Deposits", subcategory="Room", cycle="Cycle 1", merchant="Landlord"),
        _entry(acc_myr, "11", "shared_payment_advance_received", date(2027, 1, 18), "150.00", category="Shared Payments", subcategory="Advance", flow="incoming", cycle="Cycle 1", merchant="FriendAdv"),
        # Cycle 2: early regular allowance after 30 days (2027-01-25 .. 2027-02-15 = 22 days early cycle!)
        _entry(acc_myr, "12", "income_regular_allowance", date(2027, 1, 25), "3000.00", category="Income", subcategory="Regular Allowance", flow="incoming", cycle="Cycle 2", merchant="Allowance"),
        # Shared payment (100 gross, 40 friend share -> 60 personal) + unlinked refund (10) -> net Cycle 2 MYR = 50.00
        _entry(
            acc_myr, "13", "shared_payment_i_paid", date(2027, 1, 28), "100.00",
            category="Dining", subcategory="Restaurants", cycle="Cycle 2", merchant="Bistro",
            obligations=[ObligationRecord("OB-13-01", "receivable_shared", "Ali", "MYR", Decimal("40.00"))],
        ),
        _entry(acc_myr, "14", "shared_payment_reimbursement", date(2027, 2, 1), "40.00", category="Shared Payments", subcategory="Reimbursement", flow="incoming", cycle="Cycle 2", merchant="Ali"),
        _entry(acc_myr, "15", "refund_partial", date(2027, 2, 3), "10.00", category="Refunds", subcategory="Partial", flow="incoming", cycle="Cycle 2", merchant="StoreCredit"),
        # SAR spending in Cycle 2 (no SAR regular allowance, aligns with global Cycle 2!)
        _entry(acc_sar, "16", "purchase", date(2027, 2, 4), "110.00", country="Saudi Arabia", cycle="Cycle 2", merchant="AlBaik"),
        # Cycle 3: starts 2027-02-16; active cycle OVERRUNS median (26 days -> est end 2027-03-13) at as_of 2027-03-20!
        _entry(acc_myr, "17", "income_regular_allowance", date(2027, 2, 16), "3000.00", category="Income", subcategory="Regular Allowance", flow="incoming", cycle="Cycle 3", merchant="Allowance"),
        _entry(acc_myr, "18", "purchase", date(2027, 2, 20), "100.00", cycle="Cycle 3", merchant="Market"),
        _entry(acc_myr, "19", "purchase", date(2027, 3, 18), "75.00", cycle="Cycle 3", merchant="LateOverrunShop"),
        # PKR first appears only in Cycle 3 (no prior PKR history!)
        _entry(acc_pkr, "20", "purchase", date(2027, 3, 1), "1500.00", country="Pakistan", cycle="Cycle 3", merchant="KarachiMart"),
    ]
    ds = build_dataset_from_records(
        project_root=tmp_path, accounts=[acc_sar, acc_myr, acc_pkr], entries=entries, as_of_date=date(2027, 3, 20)
    )

    sf = forecast_spending(ds)
    assert set(sf["currencies"].keys()) == {"MYR", "PKR", "SAR"}

    myr = sf["currencies"]["MYR"]
    # Incomplete Cycle 0 (5d) excluded -> completed prior full cycles are Cycle 1 (30d) & Cycle 2 (22d), median = 26d!
    assert myr["data_completeness"]["incomplete_first_cycle_excluded"] is True
    assert myr["uncertainty"]["completed_cycles_used"] == 2
    assert myr["estimated_cycle_days"] == 26
    assert myr["cycle_overrun"] is True
    assert myr["overrun_days"] == 7  # 2027-03-20 vs raw est end 2027-03-13
    assert myr["actual_to_date"] == "175.00"  # Includes overrun spend on Mar 18!
    assert myr["remaining_days"] == 0
    assert myr["data_completeness"]["zero_spending_days_in_active_cycle"] == 31  # 33 elapsed - 2 spend days
    assert myr["uncertainty"]["is_statistically_validated_ci"] is False

    # Reconcile Cycle 2 actual_to_date with Feature 1 analyze_spending() (includes shared exclusion & unlinked refund!)
    sp_c2 = analyze_spending(ds, income_cycle="Cycle 2", currency="MYR")["currencies"]["MYR"]["totals"]["personal_net_spend"]
    sf_c2 = forecast_spending(ds, target_cycle="Cycle 2", currency="MYR")["currencies"]["MYR"]
    assert sf_c2["actual_to_date"] == sp_c2 == "50.00"

    # Targeting the 5-day incomplete first cycle directly uses its verified 5-day actual length
    # while never extrapolating a 5-day stub as the next FULL cycle duration (uses 30d default)!
    sf_c0 = forecast_spending(ds, target_cycle="Cycle 0", currency="MYR")["currencies"]["MYR"]
    assert sf_c0["is_completed_cycle"] is True
    assert sf_c0["estimated_cycle_days"] == 5
    assert sf_c0["next_full_cycle_forecast"]["estimated_days"] == 30

    # PKR has no completed prior PKR cycles -> minimal completeness, does NOT blend MYR or SAR
    pkr = sf["currencies"]["PKR"]
    assert pkr["uncertainty"]["completed_cycles_used"] == 0
    assert pkr["data_completeness"]["status"] == "minimal"
    assert pkr["actual_to_date"] == "1500.00"

    # Invalid forecast_days_override rejected fail-closed
    with pytest.raises(ValueError):
        forecast_spending(ds, forecast_days_override=0)
    with pytest.raises(ValueError):
        forecast_spending(ds, forecast_days_override=5000)


def test_out_of_sample_model_vs_baseline_and_reports_readonly_parity(tmp_path: Path) -> None:
    """Verify out-of-sample model vs median baseline, JSON/HTML/Excel parity, CLI error handling, and read-only workbooks."""
    paths, reg, cat = _init_isolated_workspace(tmp_path)

    # Seed 4 real canonical cycles in Excel so we verify canonical readback + zero workbook mutation + full reports
    # Cycle 1 (Jan, 31d): variable 310 + sub 100 = 410
    # Cycle 2 (Feb, 28d): variable 280 + sub 100 = 380
    # Cycle 3 (Mar, 31d): variable 310 + sub 100 = 410
    # Cycle 4 (Apr, active as of Apr 10): variable 100 + sub 100 = 200; commitment 150 on Apr 20
    _commit_payload(paths, reg, cat, {
        "account_id": "A006", "transaction_type": "income_regular_allowance", "title": "Allow Jan",
        "local_date": "2027-01-01", "local_time": "09:00:00", "country": "Malaysia", "income_cycle": "Cycle 2027-01",
        "opening_balance": "5000.00",
        "items": [{"description": "Allowance", "category": "Income", "subcategory": "Regular Allowance", "pre_tax_price": "2000.00", "tax_amount": "0.00", "tax_mode": "not_applicable"}],
    })
    _commit_payload(paths, reg, cat, {
        "account_id": "A006", "transaction_type": "purchase", "title": "Jan Groceries", "merchant": "Grocer",
        "local_date": "2027-01-10", "local_time": "12:00:00", "country": "Malaysia", "income_cycle": "Cycle 2027-01",
        "items": [{"description": "Groceries", "category": "Basic Needs", "subcategory": "Groceries", "pre_tax_price": "310.00", "tax_amount": "0.00", "tax_mode": "exempt"}],
    })
    _commit_payload(paths, reg, cat, {
        "account_id": "A006", "transaction_type": "subscription_individual", "title": "FiberNet", "merchant": "FiberNet",
        "local_date": "2027-01-15", "local_time": "10:00:00", "country": "Malaysia", "income_cycle": "Cycle 2027-01",
        "items": [{"description": "FiberNet", "category": "Subscriptions", "subcategory": "Cloud Storage", "pre_tax_price": "100.00", "tax_amount": "0.00", "tax_mode": "exempt"}],
    })
    _commit_payload(paths, reg, cat, {
        "account_id": "A006", "transaction_type": "income_regular_allowance", "title": "Allow Feb",
        "local_date": "2027-02-01", "local_time": "09:00:00", "country": "Malaysia", "income_cycle": "Cycle 2027-02",
        "items": [{"description": "Allowance", "category": "Income", "subcategory": "Regular Allowance", "pre_tax_price": "2000.00", "tax_amount": "0.00", "tax_mode": "not_applicable"}],
    })
    _commit_payload(paths, reg, cat, {
        "account_id": "A006", "transaction_type": "purchase", "title": "Feb Groceries", "merchant": "Grocer",
        "local_date": "2027-02-10", "local_time": "12:00:00", "country": "Malaysia", "income_cycle": "Cycle 2027-02",
        "items": [{"description": "Groceries", "category": "Basic Needs", "subcategory": "Groceries", "pre_tax_price": "280.00", "tax_amount": "0.00", "tax_mode": "exempt"}],
    })
    _commit_payload(paths, reg, cat, {
        "account_id": "A006", "transaction_type": "subscription_individual", "title": "FiberNet", "merchant": "FiberNet",
        "local_date": "2027-02-15", "local_time": "10:00:00", "country": "Malaysia", "income_cycle": "Cycle 2027-02",
        "items": [{"description": "FiberNet", "category": "Subscriptions", "subcategory": "Cloud Storage", "pre_tax_price": "100.00", "tax_amount": "0.00", "tax_mode": "exempt"}],
    })
    _commit_payload(paths, reg, cat, {
        "account_id": "A006", "transaction_type": "income_regular_allowance", "title": "Allow Mar",
        "local_date": "2027-03-01", "local_time": "09:00:00", "country": "Malaysia", "income_cycle": "Cycle 2027-03",
        "items": [{"description": "Allowance", "category": "Income", "subcategory": "Regular Allowance", "pre_tax_price": "2000.00", "tax_amount": "0.00", "tax_mode": "not_applicable"}],
    })
    _commit_payload(paths, reg, cat, {
        "account_id": "A006", "transaction_type": "purchase", "title": "Mar Groceries", "merchant": "Grocer",
        "local_date": "2027-03-10", "local_time": "12:00:00", "country": "Malaysia", "income_cycle": "Cycle 2027-03",
        "items": [{"description": "Groceries", "category": "Basic Needs", "subcategory": "Groceries", "pre_tax_price": "310.00", "tax_amount": "0.00", "tax_mode": "exempt"}],
    })
    _commit_payload(paths, reg, cat, {
        "account_id": "A006", "transaction_type": "subscription_individual", "title": "FiberNet", "merchant": "FiberNet",
        "local_date": "2027-03-15", "local_time": "10:00:00", "country": "Malaysia", "income_cycle": "Cycle 2027-03",
        "items": [{"description": "FiberNet", "category": "Subscriptions", "subcategory": "Cloud Storage", "pre_tax_price": "100.00", "tax_amount": "0.00", "tax_mode": "exempt"}],
    })
    _commit_payload(paths, reg, cat, {
        "account_id": "A006", "transaction_type": "income_regular_allowance", "title": "Allow Apr",
        "local_date": "2027-04-01", "local_time": "09:00:00", "country": "Malaysia", "income_cycle": "Cycle 2027-04",
        "items": [{"description": "Allowance", "category": "Income", "subcategory": "Regular Allowance", "pre_tax_price": "2000.00", "tax_amount": "0.00", "tax_mode": "not_applicable"}],
    })
    _commit_payload(paths, reg, cat, {
        "account_id": "A006", "transaction_type": "purchase", "title": "Apr Groceries", "merchant": "Grocer",
        "local_date": "2027-04-05", "local_time": "12:00:00", "country": "Malaysia", "income_cycle": "Cycle 2027-04",
        "items": [{"description": "Groceries", "category": "Basic Needs", "subcategory": "Groceries", "pre_tax_price": "100.00", "tax_amount": "0.00", "tax_mode": "exempt"}],
    })

    wb_hashes_before = {p: sha256_file(p) for p in paths.root.rglob("*.xlsx")}

    ds = load_intelligence_dataset(
        paths, reg, as_of_date=date(2027, 4, 10),
        config_override={
            "future_commitments": [
                {"name": "Annual Visa Renewal", "currency": "MYR", "amount": "150.00", "expected_date": "2027-04-20", "category": "Education"}
            ]
        },
    )
    rep = generate_full_intelligence_report(ds)
    sf_myr = rep["features"]["2_spending_forecasts"]["currencies"]["MYR"]
    pr = sf_myr["predicted_remaining"]
    ft = sf_myr["forecast_cycle_total"]

    # 1. Exact cent-for-cent decomposition & ordering
    assert sf_myr["actual_to_date"] == "100.00"
    assert pr["recurring_subscriptions_included"] == "100.00"  # FiberNet on Apr 15
    assert pr["known_commitments_included"] == "150.00"  # Annual Visa Renewal on Apr 20
    assert Decimal(pr["variable_expenses_expected"]) + Decimal(pr["recurring_subscriptions_included"]) + Decimal(pr["known_commitments_included"]) == Decimal(pr["expected"])
    assert Decimal(sf_myr["actual_to_date"]) + Decimal(pr["expected"]) == Decimal(ft["expected"])
    assert Decimal(ft["lower_bound"]) <= Decimal(ft["expected"]) <= Decimal(ft["upper_bound"])

    # Every daily point satisfies lower <= expected <= upper and reconciles with chart series
    ch = rep["features"]["2_spending_forecasts"]["charts"]["MYR"]["cumulative_actual_vs_forecast"]
    series = sf_myr["cumulative_daily_series"]
    assert ch["actual_to_forecast_transition_date"] == "2027-04-10"
    assert ch["dates"] == [pt["date"] for pt in series]
    assert ch["actual_series"] == [pt["actual_cumulative"] for pt in series]
    assert ch["forecast_expected_series"] == [pt["forecast_expected_cumulative"] for pt in series]
    assert ch["forecast_expected_series"][-1] == ft["expected"]
    for pt in series:
        if pt["data_kind"] == "forecast":
            assert Decimal(pt["forecast_lower_cumulative"]) <= Decimal(pt["forecast_expected_cumulative"]) <= Decimal(pt["forecast_upper_cumulative"])

    # 2. Out-of-sample model vs simple median baseline both explicitly reported
    ha = sf_myr["historical_accuracy"]
    assert ha["evaluation_method"] == "out_of_sample_expanding_window"
    assert ha["cycles_evaluated"] == 2  # Cycle 2027-02 and Cycle 2027-03 evaluated out-of-sample
    assert ha["forecast_model"]["mae"] is not None
    assert ha["median_baseline"]["mae"] is not None
    assert ha["comparisons"][0]["forecast_date_cutoff"] == "2027-01-31"
    assert ha["comparisons"][1]["forecast_date_cutoff"] == "2027-02-28"

    # 3. Export JSON, offline HTML, and derived Excel -> verify all required Section 10 fields & chart parity
    out_dir = paths.master_records_dir / "Reports_F2"
    bundle = export_full_report_bundle(rep, out_dir)
    json_loaded = json.loads(Path(bundle["json_path"]).read_text(encoding="utf-8"))
    assert json_loaded["features"]["2_spending_forecasts"]["currencies"]["MYR"]["forecast_cycle_total"]["expected"] == ft["expected"]

    html_text = Path(bundle["html_path"]).read_text(encoding="utf-8")
    assert "Actual-to-Forecast Transition:" in html_text
    assert "2027-04-10" in html_text
    assert "FiberNet" in html_text
    assert "Annual Visa Renewal" in html_text
    assert "Median Baseline MAE" in html_text
    assert "Data Completeness:" in html_text
    assert "<svg" in html_text

    wb = openpyxl.load_workbook(bundle["xlsx_path"])
    try:
        ws = wb["2 Spending Forecast"]
        assert len(ws._charts) >= 1
        # Verify summary metrics and final daily cumulative forecast value match JSON exactly
        sheet_vals = [
            [ws.cell(r_i, c_i).value for c_i in range(1, 7)]
            for r_i in range(1, ws.max_row + 1)
        ]
        summary_map = {row[0]: row[1] for row in sheet_vals if row[0]}
        assert Decimal(str(summary_map["Actual Expenditure to Date"])).quantize(Decimal("0.01")) == Decimal(sf_myr["actual_to_date"])
        assert Decimal(str(summary_map["Expected Cycle Total"])).quantize(Decimal("0.01")) == Decimal(ft["expected"])
        assert summary_map["Actual-to-Forecast Transition Date"] == "2027-04-10"
        last_fc_rows = [row for row in sheet_vals if row[1] == "forecast"]
        assert last_fc_rows
        assert Decimal(str(last_fc_rows[-1][3])).quantize(Decimal("0.01")) == Decimal(ft["expected"])
    finally:
        wb.close()

    # 4. CLI unknown target cycle returns non-zero exit code with ok=False
    rc_bad = tx_module.main([
        "--root", str(paths.root),
        "--command", "intelligence",
        "--intel-feature", "spending-forecast",
        "--income-cycle", "NonExistentCycle",
        "--as-of-date", "2027-04-10",
    ])
    assert rc_bad == 1

    # 5. Missing history & malformed config inputs handled safely without crashes
    ds_empty = build_dataset_from_records(
        project_root=tmp_path,
        accounts=[_acc("A006", "Maybank", "MYR")],
        entries=[],
        config={
            "future_commitments": [
                {"name": "BadDate", "currency": "MYR", "amount": "50.00", "expected_date": "not-a-date"},
                {"name": "BadAmt", "currency": "MYR", "amount": "NaN", "expected_date": "2027-04-20"},
            ],
            "recurring_schedules": [
                {"schedule_id": "bad-sched", "currency": "MYR", "amount": "10.00", "recurrence": {"frequency": "bogus", "start": "2027-01-01"}},
                {"schedule_id": "bad-iv", "currency": "MYR", "amount": "10.00", "lookback_days": "bad", "recurrence": {"frequency": "monthly", "start": "2027-01-01", "interval": "abc"}},
            ],
        },
        as_of_date=date(2027, 4, 10),
    )
    sf_empty = forecast_spending(ds_empty)
    assert sf_empty["status"] == "insufficient_data"
    assert sf_empty["currencies"] == {}

    # 6. Canonical Excel workbooks remain 100% byte-for-byte unchanged!
    wb_hashes_after = {p: sha256_file(p) for p in wb_hashes_before}
    assert wb_hashes_after == wb_hashes_before
