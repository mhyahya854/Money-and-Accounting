"""Focused Feature 3 (Subscription Intelligence) & Actual Budget Adaptation Verification Suite.

Independently verifies:
- Actual Budget MIT-adapted recurring-schedule discovery primitives (`approx_amount_threshold`,
  `amounts_match_approx`, `date_distance_rank`, `match_schedule_pattern`,
  `discover_best_schedule_pattern`, `find_pattern_start_date`)
- Regular & irregular cadences (weekly, biweekly, monthly, quarterly, semiannual, annual,
  irregular, unknown) with missed, delayed, and duplicate payment resilience
- Strict historical `as_of_date` isolation across future payments, price changes, cancellations,
  schedule confirmations, shared settlements, and refunds + cutoff clamping + zero in-memory mutation
- Calendar renewal anchors without fixed 91d/182d offsets, month-end & leap-year Feb-29 clamping,
  and distinction between confirmed calendar anchors vs drifting inferred intervals
- Subscription identity: same merchant with distinct subscriptions/plans/periods/cohorts,
  sequential plan upgrades, ambiguous interleaved price tiers flagged for review, text-inferred
  plans never labeled verified, account migrations without splitting, one-off purchases on
  dedicated subscription accounts, non-subscription recurring expenses, and multi-currency isolation
- Shared subscriptions: owner pays all, friends reimburse later (point-in-time settlements +
  explicit undated write-off limitation), advances applied without double-subtraction,
  friend-paid with owner reimbursement, participant departures, treats, refunds, and zero personal cost
- Price-change attribution: merchant increase/decrease, promo ending, trial-to-paid, FX vs constant-FX
  price rise vs missing-FX unknown, tax/fee changes, plan changes, billing-frequency non-like-for-like,
  and unknown breakdown
- Overlaps & duplicate payments, statuses & separated recurring totals, owner-confirmed schedules,
  Feature 2 spending-forecast compatibility, malformed config safety, JSON/HTML/Excel chart parity,
  CLI execution, and 100% read-only canonical Excel workbooks.
"""

from __future__ import annotations

import sys
from datetime import date, time
from decimal import Decimal
from pathlib import Path
from typing import Any, Dict, List, Optional

import openpyxl

SCRIPTS_DIR = Path(__file__).resolve().parent.parent
if str(SCRIPTS_DIR) not in sys.path:
    sys.path.insert(0, str(SCRIPTS_DIR))

import Transaction as tx_module  # noqa: E402
from accounting_core.html_proof import sha256_file  # noqa: E402
from accounting_core.intelligence import (  # noqa: E402
    RecurConfig,
    ScheduleObservation,
    TxEntry,
    amounts_match_approx,
    analyze_subscriptions,
    approx_amount_threshold,
    build_dataset_from_records,
    date_distance_rank,
    discover_best_schedule_pattern,
    export_full_report_bundle,
    find_pattern_start_date,
    forecast_spending,
    generate_full_intelligence_report,
    load_intelligence_dataset,
    match_schedule_pattern,
    parse_recur_config_dict,
)
from accounting_core.intelligence.subscriptions import _next_renewal_date  # noqa: E402
from accounting_core.models import (  # noqa: E402
    AccountRecord,
    ObligationRecord,
    SettlementPaymentRecord,
    TransactionItem,
    TransactionRecord,
)
from test_financial_intelligence import _commit_payload, _init_isolated_workspace  # noqa: E402


def _acc(account_id: str, institution: str, name: str, display: str, currency: str) -> AccountRecord:
    return AccountRecord(
        account_id=account_id,
        institution=institution,
        account_name=name,
        display_name=display,
        currency=currency,
        account_type="E-Wallet" if "Touch" in institution else "Bank",
        status="Active",
        date_added="2026-12-21",
        actual_opening_date="2026-12-21",
        relative_folder=f"Accounts/{account_id}",
    )


def _tx_entry(
    acc: AccountRecord,
    tx_id: str,
    tx_type: str,
    d: date,
    amount: str,
    *,
    category: str = "Subscriptions",
    subcategory: str = "Software",
    flow: str = "outgoing",
    merchant: str = "ServiceA",
    title: Optional[str] = None,
    item_desc: Optional[str] = None,
    items: Optional[List[TransactionItem]] = None,
    obligations: Optional[List[ObligationRecord]] = None,
    related_ids: Optional[List[str]] = None,
    purchase_currency: Optional[str] = None,
    purchase_amount: Optional[str] = None,
    exchange_rate: Optional[str] = None,
    receipt_subtotal: Optional[str] = None,
    receipt_tax_total: Optional[str] = None,
    receipt_discount_total: str = "0.00",
    receipt_service_charge: str = "0.00",
    tax_mode: str = "exempt",
    pre_tax_unknown: bool = False,
    product_key: Optional[str] = None,
    cycle: str = "Cycle 1",
    t: time = time(9, 0),
) -> TxEntry:
    amt = Decimal(amount)
    lbl_title = title if title is not None else merchant
    lbl_item = item_desc if item_desc is not None else lbl_title
    if items is None:
        items = [
            TransactionItem(
                description=lbl_item,
                category=category,
                subcategory=subcategory,
                pre_tax_price=None if pre_tax_unknown else (Decimal(receipt_subtotal) if receipt_subtotal is not None else amt),
                tax_amount=None if (pre_tax_unknown or tax_mode == "unknown") else (Decimal(receipt_tax_total) if receipt_tax_total is not None else Decimal("0.00")),
                final_price=amt,
                tax_mode=tax_mode,
                product_key=product_key,
            )
        ]
    tx = TransactionRecord(
        transaction_id=tx_id,
        account_id=acc.account_id,
        account_display_name=acc.display_name,
        currency=acc.currency,
        transaction_type=tx_type,
        flow_direction=flow,
        title=lbl_title,
        summary_description=lbl_title,
        primary_category=category,
        primary_subcategory=subcategory,
        merchant=merchant,
        local_date=d,
        local_time=t,
        country="Malaysia",
        income_cycle=cycle,
        items=items,
        verified_total=amt,
        balance_before=Decimal("5000.00"),
        balance_after=Decimal("5000.00") if flow == "non_monetary" else (Decimal("5000.00") + amt if flow == "incoming" else Decimal("5000.00") - amt),
        obligations=obligations or [],
        related_transaction_ids=related_ids or [],
        purchase_currency=purchase_currency,
        purchase_amount=Decimal(purchase_amount) if purchase_amount is not None else None,
        exchange_rate=Decimal(exchange_rate) if exchange_rate is not None else None,
        receipt_subtotal=Decimal(receipt_subtotal) if receipt_subtotal is not None else None,
        receipt_tax_total=Decimal(receipt_tax_total) if receipt_tax_total is not None else None,
        receipt_discount_total=Decimal(receipt_discount_total),
        receipt_service_charge=Decimal(receipt_service_charge),
    )
    return TxEntry(tx, acc, d.year, f"{acc.relative_folder}/{d.year}/{d.year}.xlsx")


def test_actual_budget_find_schedules_primitives_and_resilience() -> None:
    """Verify Actual Budget find-schedules adaptations: thresholds, ranks, cadences, start-date, and resilience."""
    # 1. Exact Decimal 7.5% approximate threshold & date distance rank
    assert approx_amount_threshold(Decimal("100.00")) == Decimal("7.50")
    assert approx_amount_threshold(Decimal("0.00")) == Decimal("0.00")
    assert amounts_match_approx(Decimal("100.00"), Decimal("107.50")) is True
    assert amounts_match_approx(Decimal("100.00"), Decimal("107.51")) is False
    assert date_distance_rank(date(2027, 3, 15), date(2027, 3, 15)) == Decimal("1.0000")
    assert date_distance_rank(date(2027, 3, 15), date(2027, 3, 16)) == Decimal("0.5000")
    assert date_distance_rank(date(2027, 3, 15), date(2027, 3, 13)) == Decimal("0.3333")

    # 2. All approved cadences discovered with exact calendar anchors
    weekly_obs = [
        ScheduleObservation("01", date(2027, 1, 4), Decimal("20.00")),
        ScheduleObservation("02", date(2027, 1, 11), Decimal("20.00")),
        ScheduleObservation("03", date(2027, 1, 18), Decimal("20.00")),
    ]
    p_w = discover_best_schedule_pattern(weekly_obs)
    assert p_w is not None and p_w.cadence == "weekly" and p_w.exact_date and p_w.exact_amount

    biweekly_obs = [
        ScheduleObservation("01", date(2027, 1, 1), Decimal("45.00")),
        ScheduleObservation("02", date(2027, 1, 15), Decimal("45.00")),
        ScheduleObservation("03", date(2027, 1, 29), Decimal("45.00")),
    ]
    p_bw = discover_best_schedule_pattern(biweekly_obs)
    assert p_bw is not None and p_bw.cadence == "biweekly" and p_bw.exact_date

    # Monthly last day (31 -> Feb 28 -> Mar 31 -> Apr 30)
    last_dom_obs = [
        ScheduleObservation("01", date(2027, 1, 31), Decimal("30.00")),
        ScheduleObservation("02", date(2027, 2, 28), Decimal("30.00")),
        ScheduleObservation("03", date(2027, 3, 31), Decimal("30.00")),
        ScheduleObservation("04", date(2027, 4, 30), Decimal("30.00")),
    ]
    p_mld = discover_best_schedule_pattern(last_dom_obs)
    assert p_mld is not None and p_mld.cadence == "monthly" and p_mld.is_confirmed_calendar_anchor
    assert p_mld.calendar_anchor_day in (31, -1)

    # Quarterly anchored on 31st: Jan 31 -> Apr 30 -> Jul 31
    q_obs = [
        ScheduleObservation("01", date(2027, 1, 31), Decimal("120.00")),
        ScheduleObservation("02", date(2027, 4, 30), Decimal("120.00")),
        ScheduleObservation("03", date(2027, 7, 31), Decimal("120.00")),
    ]
    p_q = discover_best_schedule_pattern(q_obs)
    assert p_q is not None and p_q.cadence == "quarterly" and p_q.is_confirmed_calendar_anchor
    assert p_q.calendar_anchor_day in (31, -1)

    # Semiannual anchored on 31st: Jan 31 -> Jul 31 -> Jan 31
    sa_obs = [
        ScheduleObservation("01", date(2027, 1, 31), Decimal("250.00")),
        ScheduleObservation("02", date(2027, 7, 31), Decimal("250.00")),
        ScheduleObservation("03", date(2028, 1, 31), Decimal("250.00")),
    ]
    p_sa = discover_best_schedule_pattern(sa_obs)
    assert p_sa is not None and p_sa.cadence == "semiannual" and p_sa.is_confirmed_calendar_anchor

    # Annual on Feb 29 across non-leap year: 2028-02-29 -> 2029-02-28
    ann_obs = [
        ScheduleObservation("01", date(2028, 2, 29), Decimal("300.00")),
        ScheduleObservation("02", date(2029, 2, 28), Decimal("300.00")),
    ]
    p_ann = discover_best_schedule_pattern(ann_obs)
    assert p_ann is not None and p_ann.cadence == "annual" and p_ann.is_confirmed_calendar_anchor
    assert p_ann.calendar_anchor_day == 29

    # 3. Resilience to one missed, one delayed, and one duplicate payment + start date discovery
    resilient_obs = [
        ScheduleObservation("01", date(2027, 1, 10), Decimal("50.00")),
        ScheduleObservation("02", date(2027, 2, 10), Decimal("50.00")),
        # Missed March!
        ScheduleObservation("03", date(2027, 4, 15), Decimal("50.00")),  # 5 days delayed!
        ScheduleObservation("04", date(2027, 5, 10), Decimal("50.00")),
        ScheduleObservation("05", date(2027, 5, 11), Decimal("50.00")),  # Duplicate in same slot!
        ScheduleObservation("06", date(2027, 6, 10), Decimal("50.00")),
    ]
    p_res = discover_best_schedule_pattern(resilient_obs)
    assert p_res is not None
    assert p_res.cadence == "monthly"
    assert p_res.start_date == date(2027, 1, 10)
    assert "05" in p_res.duplicate_slot_tx_ids

    # Direct find_pattern_start_date walks backward from June to January across a 1-month gap
    found_start = find_pattern_start_date(
        RecurConfig("monthly", start=date(2027, 6, 10), day_of_month=10),
        resilient_obs,
        date_tolerance_days=5,
        allow_single_gap=True,
    )
    assert found_start == date(2027, 1, 10)

    # 4. Irregular / random dates must NOT produce a false cadence
    irreg_obs = [
        ScheduleObservation("01", date(2027, 1, 2), Decimal("40.00")),
        ScheduleObservation("02", date(2027, 1, 19), Decimal("40.00")),
        ScheduleObservation("03", date(2027, 3, 27), Decimal("40.00")),
        ScheduleObservation("04", date(2027, 5, 4), Decimal("40.00")),
    ]
    assert discover_best_schedule_pattern(irreg_obs) is None

    # 5. Direct match_schedule_pattern distinguishes exact vs approximate dates & amounts
    rc_m15 = RecurConfig("monthly", start=date(2027, 1, 15), day_of_month=15)
    approx_obs = [
        ScheduleObservation("01", date(2027, 1, 15), Decimal("100.00")),
        ScheduleObservation("02", date(2027, 2, 16), Decimal("105.00")),
        ScheduleObservation("03", date(2027, 3, 14), Decimal("100.00")),
    ]
    pm = match_schedule_pattern(approx_obs, "monthly", rc_m15)
    assert pm is not None
    assert pm.exact_date is False
    assert pm.exact_amount is False
    assert pm.approx_amount is True


def test_calendar_renewal_anchors_month_end_leap_year_and_inferred_intervals(tmp_path: Path) -> None:
    """Verify _next_renewal_date & analyze_subscriptions preserve calendar anchors without 91d/182d drift."""
    # Direct _next_renewal_date checks
    assert _next_renewal_date(date(2027, 1, 31), "monthly", anchor_day=31) == date(2027, 2, 28)
    assert _next_renewal_date(date(2027, 2, 28), "monthly", anchor_day=31, start_date=date(2027, 1, 31)) == date(2027, 3, 31)
    assert _next_renewal_date(date(2028, 1, 31), "monthly", anchor_day=31) == date(2028, 2, 29)
    # Quarterly anchored on Jan 31 -> Apr 30 -> Jul 31 (NOT +91d May 2!)
    assert _next_renewal_date(date(2027, 1, 31), "quarterly", anchor_day=31, start_date=date(2027, 1, 31)) == date(2027, 4, 30)
    assert _next_renewal_date(date(2027, 4, 30), "quarterly", anchor_day=31, start_date=date(2027, 1, 31)) == date(2027, 7, 31)
    # Semiannual anchored on Jan 31 -> Jul 31 (NOT +182d Aug 1!)
    assert _next_renewal_date(date(2027, 1, 31), "semiannual", anchor_day=31, start_date=date(2027, 1, 31)) == date(2027, 7, 31)
    # Annual Feb 29 across non-leap years -> Feb 28 -> ... -> 2032-02-29
    rc_feb29 = RecurConfig("yearly", start=date(2028, 2, 29), day_of_month=29)
    assert _next_renewal_date(date(2028, 2, 29), "annual", recur_config=rc_feb29) == date(2029, 2, 28)
    assert _next_renewal_date(date(2029, 2, 28), "annual", recur_config=rc_feb29) == date(2030, 2, 28)
    assert _next_renewal_date(date(2031, 2, 28), "annual", recur_config=rc_feb29) == date(2032, 2, 29)
    # Unknown / irregular never invents a date
    assert _next_renewal_date(date(2027, 1, 15), "unknown") is None
    assert _next_renewal_date(date(2027, 1, 15), "irregular") is None

    # End-to-end analyze_subscriptions check for confirmed anchor vs inferred interval vs insufficient evidence
    acc = _acc("A002", "D360", "Online Subscriptions", "D360 Online Subscriptions", "SAR")
    entries = [
        # Confirmed quarterly anchored on 31st: Jan 31, Apr 30 -> next MUST be Jul 31
        _tx_entry(acc, "01", "subscription_individual", date(2027, 1, 31), "90.00", merchant="QuarterCloud"),
        _tx_entry(acc, "02", "subscription_individual", date(2027, 4, 30), "90.00", merchant="QuarterCloud"),
        # Confirmed annual Feb 29 -> 2028-02-29, 2029-02-28 -> next MUST be 2030-02-28 (and 2032-02-29 later!)
        _tx_entry(acc, "03", "subscription_individual", date(2028, 2, 29), "240.00", merchant="LeapBackup"),
        _tx_entry(acc, "04", "subscription_individual", date(2029, 2, 28), "240.00", merchant="LeapBackup"),
        # Drifting inferred monthly dates (5th, 2nd, 7th) -> schedule_basis == inferred_interval_days
        _tx_entry(acc, "05", "subscription_individual", date(2029, 1, 5), "30.00", merchant="DriftVPN"),
        _tx_entry(acc, "06", "subscription_individual", date(2029, 2, 2), "30.00", merchant="DriftVPN"),
        _tx_entry(acc, "07", "subscription_individual", date(2029, 3, 7), "30.00", merchant="DriftVPN"),
        # Single-charge new subscription -> insufficient_evidence, NO invented renewal date or monthly eq!
        _tx_entry(acc, "08", "subscription_individual", date(2029, 3, 1), "45.00", merchant="BrandNewAI"),
    ]
    ds = build_dataset_from_records(project_root=tmp_path, accounts=[acc], entries=entries, as_of_date=date(2029, 3, 15))
    rep = analyze_subscriptions(ds)
    by_name = {s["service"]: s for s in rep["currencies"]["SAR"]["subscriptions"]}

    assert by_name["QuarterCloud"]["cadence"] == "quarterly"
    assert by_name["QuarterCloud"]["schedule_basis"] == "confirmed_calendar_anchor"
    assert by_name["QuarterCloud"]["expected_next_renewal_date"] == "2027-07-31"
    assert by_name["QuarterCloud"]["personal_monthly_equivalent"] == "30.00"
    assert by_name["QuarterCloud"]["personal_annual_equivalent"] == "360.00"

    assert by_name["LeapBackup"]["cadence"] == "annual"
    assert by_name["LeapBackup"]["schedule_basis"] == "confirmed_calendar_anchor"
    assert by_name["LeapBackup"]["calendar_anchor_day"] == 29
    assert by_name["LeapBackup"]["expected_next_renewal_date"] == "2030-02-28"

    assert by_name["DriftVPN"]["cadence"] == "monthly"
    assert by_name["DriftVPN"]["schedule_basis"] == "inferred_interval_days"
    assert by_name["DriftVPN"]["exact_date_match"] is False

    assert by_name["BrandNewAI"]["status"] == "insufficient_evidence"
    assert by_name["BrandNewAI"]["expected_next_renewal_date"] is None
    assert by_name["BrandNewAI"]["personal_monthly_equivalent"] is None
    assert by_name["BrandNewAI"]["personal_annual_equivalent"] is None


def test_as_of_date_isolation_cutoff_validation_and_zero_mutation(tmp_path: Path) -> None:
    """Verify strict point-in-time historical isolation across payments, hikes, cancellations, refunds,
    settlements, and confirmations + zero in-memory mutation + beyond-cutoff clamping."""
    acc = _acc("A002", "D360", "Online Subscriptions", "D360 Online Subscriptions", "SAR")
    # Shared sub with an obligation settled on 2027-03-05 (AFTER early cutoff 2027-02-15!)
    ob_jan = ObligationRecord(
        "OB-01-01",
        "subscription_shared",
        "Zaid",
        "SAR",
        Decimal("30.00"),
        status="UNRESOLVED",  # Deliberately leave stale to assert analyze_subscriptions NEVER mutates ob.status!
        settlements=[SettlementPaymentRecord("06", Decimal("30.00"), "2027-03-05", "10:00:00", "Malaysia")],
    )
    ob_feb = ObligationRecord(
        "OB-02-01",
        "subscription_shared",
        "Zaid",
        "SAR",
        Decimal("30.00"),
        written_off_amount=Decimal("10.00"),  # Undated write-off -> historical report must flag limitation!
    )
    entries = [
        _tx_entry(acc, "01", "subscription_shared", date(2027, 1, 1), "60.00", merchant="StreamX", obligations=[ob_jan]),
        _tx_entry(acc, "02", "subscription_shared", date(2027, 2, 1), "60.00", merchant="StreamX", obligations=[ob_feb]),
        # Future events occurring AFTER 2027-02-15:
        # - Future price increase (60 -> 90 on Mar 1)
        _tx_entry(acc, "03", "subscription_shared", date(2027, 3, 1), "90.00", merchant="StreamX", obligations=[ObligationRecord("OB-03-01", "subscription_shared", "Zaid", "SAR", Decimal("45.00"))]),
        # - Future linked partial refund on Mar 10 back to Feb 1 Tx 02!
        _tx_entry(acc, "04", "refund_partial", date(2027, 3, 10), "15.00", category="Refunds", subcategory="Partial Refund", flow="incoming", merchant="StreamX", related_ids=["02"]),
        # - Future brand-new subscription starting Mar 5
        _tx_entry(acc, "05", "subscription_individual", date(2027, 3, 5), "100.00", merchant="FutureOnlyApp"),
    ]
    cfg = {
        "subscriptions": [
            {
                "subscription_id": "sub_streamx",
                "service_key": "streamx",
                "name": "StreamX",
                "currency": "SAR",
                "verified_plan": "Family 4K",
                "status": "cancelled",
                "cancelled_on": "2027-03-15",  # Future cancellation relative to Feb 15!
                "confirmed_on": "2027-01-01",
                "transaction_ids": ["01", "02", "03"],
            },
            {
                "subscription_id": "sub_future_cfg",
                "service_key": "future_confirmed_only",
                "name": "Future Confirmed Sub",
                "currency": "SAR",
                "amount": "50.00",
                "recurrence": {"frequency": "monthly", "start": "2027-03-20"},
                "confirmed_on": "2027-03-01",  # Confirmed AFTER Feb 15!
            },
        ]
    }
    ds = build_dataset_from_records(project_root=tmp_path, accounts=[acc], entries=entries, config=cfg, as_of_date=date(2027, 3, 20))

    # Run historical report as of 2027-02-15
    rep_early_1 = analyze_subscriptions(ds, as_of_date=date(2027, 2, 15))
    # Verify ZERO in-memory mutation of ob_jan.status!
    assert ob_jan.status == "UNRESOLVED"

    sar_early = rep_early_1["currencies"]["SAR"]
    names_early = [s["service"] for s in sar_early["subscriptions"]]
    assert names_early == ["StreamX"]  # FutureOnlyApp & Future Confirmed Sub MUST NOT leak!
    sx_early = sar_early["subscriptions"][0]
    assert sx_early["status"] == "active"  # Future cancellation on 2027-03-15 MUST NOT leak!
    assert sx_early["latest_amount"] == "60.00"  # Future Mar 1 hike to 90.00 MUST NOT leak!
    assert sx_early["personal_net_cost_per_cycle"] == "30.00"  # Future Mar 10 refund MUST NOT leak!
    assert sx_early["total_refunded_historical"] == "0.00"
    assert sx_early["shared_contributions_received"] == "0.00"  # Future Mar 5 settlement MUST NOT leak!
    assert sx_early["outstanding_reimbursements"] == "60.00"  # 30 (Jan) + 30 (Feb, undated write-off NOT fabricated!)
    assert len(sar_early["price_changes"]) == 0
    assert len(sar_early["historical_settlement_limitations"]) == 1

    # Run latest report as of 2027-03-20
    rep_late = analyze_subscriptions(ds, as_of_date=date(2027, 3, 20))
    sar_late = rep_late["currencies"]["SAR"]
    late_by_name = {s["service"]: s for s in sar_late["subscriptions"]}
    assert set(late_by_name.keys()) == {"StreamX", "FutureOnlyApp", "Future Confirmed Sub"}
    sx_late = late_by_name["StreamX"]
    assert sx_late["status"] == "cancelled_confirmed"
    assert sx_late["cancelled_on"] == "2027-03-15"
    assert sx_late["total_refunded_historical"] == "15.00"
    assert sx_late["shared_contributions_received"] == "30.00"  # Mar 5 settlement now visible!
    assert sx_late["outstanding_reimbursements"] == "65.00"  # 0 (Jan settled) + 20 (Feb after 10 write-off) + 45 (Mar)
    assert sx_late["total_billed_historical"] == "210.00"  # Historical payments preserved even after cancellation!
    assert sx_late["personal_monthly_equivalent"] is None  # Cancelled -> excluded from future recurring eq!

    # Repeated call at 2027-02-15 MUST be 100% deterministic & identical to first run!
    rep_early_2 = analyze_subscriptions(ds, as_of_date=date(2027, 2, 15))
    assert rep_early_2 == rep_early_1

    # Requesting as_of_date beyond dataset cutoff MUST clamp cleanly with warning (no false missing renewals!)
    rep_beyond = analyze_subscriptions(ds, as_of_date=date(2027, 8, 1))
    assert rep_beyond["as_of_date_exceeds_dataset_cutoff"] is True
    assert rep_beyond["requested_as_of_date"] == "2027-08-01"
    assert rep_beyond["as_of_date"] == "2027-03-20"
    assert rep_beyond["warnings"]
    assert rep_beyond["currencies"]["SAR"]["missing_expected_renewals"] == rep_late["currencies"]["SAR"]["missing_expected_renewals"]


def test_identity_same_merchant_migration_one_off_non_subs_and_currencies(tmp_path: Path) -> None:
    """Verify same-merchant distinct plans, sequential upgrade, ambiguous generic tiers,
    account migration, D360 one-off exclusion, non-sub groceries/dining, and currency isolation."""
    acc_d360_sub = _acc("A002", "D360", "Online Subscriptions", "D360 Online Subscriptions", "SAR")
    acc_stc = _acc("A008", "STC Bank", "Main", "STC Bank", "SAR")
    acc_maybank = _acc("A006", "Maybank", "Main", "Maybank", "MYR")
    acc_wise_myr = _acc("A004", "Wise", "MYR", "Wise MYR", "MYR")
    acc_tng = _acc("A007", "Touch 'n Go", "Main", "Touch 'n Go", "MYR")

    entries = [
        # 1. Same merchant "Apple": iCloud+ 50GB -> upgraded sequentially to iCloud+ 200GB, PLUS concurrent Apple Music Student!
        _tx_entry(acc_d360_sub, "01", "subscription_individual", date(2027, 1, 5), "5.00", merchant="Apple", title="Apple iCloud+ 50GB", item_desc="iCloud+ 50GB"),
        _tx_entry(acc_d360_sub, "02", "subscription_individual", date(2027, 2, 5), "5.00", merchant="Apple", title="Apple iCloud+ 50GB", item_desc="iCloud+ 50GB"),
        _tx_entry(acc_d360_sub, "03", "subscription_individual", date(2027, 3, 5), "15.00", merchant="Apple", title="Apple iCloud+ 200GB", item_desc="iCloud+ 200GB"),
        _tx_entry(acc_d360_sub, "04", "subscription_individual", date(2027, 4, 5), "15.00", merchant="Apple", title="Apple iCloud+ 200GB", item_desc="iCloud+ 200GB"),
        _tx_entry(acc_d360_sub, "05", "subscription_individual", date(2027, 1, 10), "20.00", merchant="Apple", title="Apple Music Student", item_desc="Apple Music Student"),
        _tx_entry(acc_d360_sub, "06", "subscription_individual", date(2027, 2, 10), "20.00", merchant="Apple", title="Apple Music Student", item_desc="Apple Music Student"),
        _tx_entry(acc_d360_sub, "07", "subscription_individual", date(2027, 3, 10), "20.00", merchant="Apple", title="Apple Music Student", item_desc="Apple Music Student"),
        _tx_entry(acc_d360_sub, "08", "subscription_individual", date(2027, 4, 10), "20.00", merchant="Apple", title="Apple Music Student", item_desc="Apple Music Student"),
        # 2. Ambiguous identical merchant label "GenericCloud" with concurrent interleaved SAR 12 (3rd) and SAR 55 (18th)!
        _tx_entry(acc_stc, "09", "subscription_individual", date(2027, 1, 3), "12.00", merchant="GenericCloud", title="GenericCloud", item_desc="GenericCloud"),
        _tx_entry(acc_stc, "10", "subscription_individual", date(2027, 1, 18), "55.00", merchant="GenericCloud", title="GenericCloud", item_desc="GenericCloud"),
        _tx_entry(acc_stc, "11", "subscription_individual", date(2027, 2, 3), "12.00", merchant="GenericCloud", title="GenericCloud", item_desc="GenericCloud"),
        _tx_entry(acc_stc, "12", "subscription_individual", date(2027, 2, 18), "55.00", merchant="GenericCloud", title="GenericCloud", item_desc="GenericCloud"),
        _tx_entry(acc_stc, "13", "subscription_individual", date(2027, 3, 3), "12.00", merchant="GenericCloud", title="GenericCloud", item_desc="GenericCloud"),
        _tx_entry(acc_stc, "14", "subscription_individual", date(2027, 3, 18), "55.00", merchant="GenericCloud", title="GenericCloud", item_desc="GenericCloud"),
        # 3. One-off non-subscription purchase made on dedicated D360 Online Subscriptions account -> NOT a subscription!
        _tx_entry(acc_d360_sub, "15", "purchase", date(2027, 3, 12), "199.00", category="Technology", subcategory="Hardware", merchant="OneOffDomainReg"),
        # 4. Subscription migrated from Maybank MYR -> Wise MYR -> stays ONE subscription, NOT split!
        _tx_entry(acc_maybank, "16", "subscription_individual", date(2027, 1, 15), "45.00", merchant="CloudDrive", title="CloudDrive Pro"),
        _tx_entry(acc_maybank, "17", "subscription_individual", date(2027, 2, 15), "45.00", merchant="CloudDrive", title="CloudDrive Pro"),
        _tx_entry(acc_wise_myr, "18", "subscription_individual", date(2027, 3, 15), "45.00", merchant="CloudDrive", title="CloudDrive Pro"),
        _tx_entry(acc_wise_myr, "19", "subscription_individual", date(2027, 4, 15), "45.00", merchant="CloudDrive", title="CloudDrive Pro"),
        # 5. Same provider "CloudDrive" also billed in SAR (different billing currency -> strictly separated + cross-currency noted!)
        _tx_entry(acc_d360_sub, "20", "subscription_individual", date(2027, 3, 15), "35.00", merchant="CloudDrive", title="CloudDrive Basic"),
        _tx_entry(acc_d360_sub, "21", "subscription_individual", date(2027, 4, 15), "35.00", merchant="CloudDrive", title="CloudDrive Basic"),
        # 6. Regular weekly groceries & monthly dining -> NEVER classified as confirmed subscriptions!
        _tx_entry(acc_tng, "22", "purchase", date(2027, 3, 1), "50.00", category="Basic Needs", subcategory="Groceries", merchant="WeeklyMarket"),
        _tx_entry(acc_tng, "23", "purchase", date(2027, 3, 8), "50.00", category="Basic Needs", subcategory="Groceries", merchant="WeeklyMarket"),
        _tx_entry(acc_tng, "24", "purchase", date(2027, 3, 15), "50.00", category="Basic Needs", subcategory="Groceries", merchant="WeeklyMarket"),
        _tx_entry(acc_tng, "25", "purchase", date(2027, 3, 22), "50.00", category="Basic Needs", subcategory="Groceries", merchant="WeeklyMarket"),
    ]
    ds = build_dataset_from_records(
        project_root=tmp_path,
        accounts=[acc_d360_sub, acc_stc, acc_maybank, acc_wise_myr, acc_tng],
        entries=entries,
        as_of_date=date(2027, 4, 20),
    )
    rep = analyze_subscriptions(ds)
    sar = rep["currencies"]["SAR"]
    myr = rep["currencies"]["MYR"]

    # Apple split into iCloud+ (merged sequential 50GB->200GB!) and Apple Music Student (2 Apple subs, NOT 1 and NOT 3!)
    apple_subs = [s for s in sar["subscriptions"] if s["service_provider"] == "Apple"]
    assert len(apple_subs) == 2
    music_sub = next(s for s in apple_subs if "music" in s["service"].lower())
    icloud_sub = next(s for s in apple_subs if "icloud" in s["service"].lower())
    assert music_sub["verified_plan"] is None
    assert music_sub["inferred_plan"] == "Student"
    assert music_sub["plan_verification_status"] == "inferred_from_text"  # NEVER verified from text!
    assert icloud_sub["charge_count"] == 4
    assert icloud_sub["price_change"] is not None

    # GenericCloud split into 2 interleaved price streams, both flagged for identity review!
    gc_subs = [s for s in sar["subscriptions"] if s["service_provider"] == "GenericCloud"]
    assert len(gc_subs) == 2
    assert sorted(s["latest_amount"] for s in gc_subs) == ["12.00", "55.00"]
    assert all(s["identity_review_required"] is True for s in gc_subs)

    # One-off purchase on D360 Subscriptions excluded from subscriptions and tracked in one_off_on_subscription_account!
    assert all(s["service"] != "OneOffDomainReg" for s in sar["subscriptions"])
    assert len(sar["one_off_on_subscription_account"]) == 1
    assert sar["one_off_on_subscription_account"][0]["service"] == "OneOffDomainReg"

    # Account migration: CloudDrive MYR stayed ONE subscription across Maybank -> Wise MYR!
    myr_cd = [s for s in myr["subscriptions"] if s["service_provider"] == "CloudDrive"]
    assert len(myr_cd) == 1
    assert myr_cd[0]["charge_count"] == 4
    assert myr_cd[0]["account_migrated"] is True
    assert myr_cd[0]["all_account_ids"] == ["A006", "A004"]
    assert myr_cd[0]["account_id"] == "A004"
    assert len(myr_cd[0]["account_migration_history"]) == 1
    assert myr_cd[0]["account_migration_history"][0]["migration_date"] == "2027-03-15"

    # WeeklyMarket groceries separated into recurring_non_subscriptions (NOT in subscriptions, NOT projected!)
    assert all(s["service"] != "WeeklyMarket" for s in myr["subscriptions"])
    assert any(r["service"] == "WeeklyMarket" and r["project_in_forecast"] is False for r in myr["recurring_non_subscriptions"])

    # Cross-currency awareness for CloudDrive (MYR & SAR) without ever mixing currencies
    assert any(c["provider_key"] == "clouddrive" and c["currencies"] == ["MYR", "SAR"] for c in rep["cross_currency_services"])


def test_shared_subscriptions_zero_cost_advances_friend_paid_and_refunds(tmp_path: Path) -> None:
    """Verify every shared subscription accounting mode without double-counting or double-subtraction."""
    acc = _acc("A006", "Maybank", "Main", "Maybank", "MYR")

    # 1. Advance received from Nadia (20.00), applied to Tx 02 (CloudFam, 60.00 gross: Owner 20, Nadia 20 advance, Zain 20 unpaid)
    adv_ob = ObligationRecord(
        "OB-01-01",
        "advance_held",
        "Nadia",
        "MYR",
        Decimal("20.00"),
        settlements=[SettlementPaymentRecord("02", Decimal("20.00"), "2027-01-10", "09:00:00", "Malaysia")],
    )
    tx_adv = _tx_entry(acc, "01", "shared_payment_advance_received", date(2027, 1, 5), "20.00", category="Shared Payments", subcategory="Advance", flow="incoming", merchant="Nadia", obligations=[adv_ob])

    # Shared sub WITH Shared Payments item rows (Nadia advance MUST NOT be subtracted twice!)
    tx_sh1 = _tx_entry(
        acc, "02", "subscription_shared", date(2027, 1, 10), "60.00",
        merchant="CloudFam",
        items=[
            TransactionItem("CloudFam (My Share)", "Subscriptions", "Cloud Storage", Decimal("20.00"), Decimal("0.00"), Decimal("20.00"), tax_mode="exempt"),
            TransactionItem("CloudFam (Nadia's Share)", "Shared Payments", "Advance", Decimal("20.00"), Decimal("0.00"), Decimal("20.00"), tax_mode="exempt"),
            TransactionItem("CloudFam (Zain's Share)", "Shared Payments", "Advance", Decimal("20.00"), Decimal("0.00"), Decimal("20.00"), tax_mode="exempt"),
        ],
        obligations=[ObligationRecord("OB-02-01", "subscription_shared", "Zain", "MYR", Decimal("20.00"))],
        related_ids=["01"],
    )
    # Month 2: Zain stops contributing -> only Nadia pays 20 via linked advance (NO Shared Payments item row this time!), owner personal cost rises 20 -> 40!
    adv_ob2 = ObligationRecord(
        "OB-03-01",
        "advance_held",
        "Nadia",
        "MYR",
        Decimal("20.00"),
        settlements=[SettlementPaymentRecord("04", Decimal("20.00"), "2027-02-10", "09:00:00", "Malaysia")],
    )
    tx_adv2 = _tx_entry(acc, "03", "shared_payment_advance_received", date(2027, 2, 5), "20.00", category="Shared Payments", subcategory="Advance", flow="incoming", merchant="Nadia", obligations=[adv_ob2])
    tx_sh2 = _tx_entry(acc, "04", "subscription_shared", date(2027, 2, 10), "60.00", merchant="CloudFam", related_ids=["03"])

    # 2. Someone else (Omar) pays subscription and owner reimburses them (non-monetary purchase + separate repayment)
    pay_ob1 = ObligationRecord(
        "OB-05-01", "payable_shared", "Omar", "MYR", Decimal("15.00"),
        settlements=[SettlementPaymentRecord("06", Decimal("15.00"), "2027-01-12", "10:00:00", "Malaysia")],
    )
    tx_fp1 = _tx_entry(acc, "05", "shared_payment_friend_paid", date(2027, 1, 10), "15.00", flow="non_monetary", merchant="FamilyMusic", obligations=[pay_ob1])
    tx_repay1 = _tx_entry(acc, "06", "shared_payment_repayment_paid", date(2027, 1, 12), "15.00", category="Shared Payments", subcategory="Settlement", merchant="Omar")
    pay_ob2 = ObligationRecord("OB-07-01", "payable_shared", "Omar", "MYR", Decimal("15.00"))
    tx_fp2 = _tx_entry(acc, "07", "shared_payment_friend_paid", date(2027, 2, 10), "15.00", flow="non_monetary", merchant="FamilyMusic", obligations=[pay_ob2])

    # 3. Genuine zero personal cost (owner pays 50, Ali owes 50 -> personal cost MUST stay 0.00!)
    tx_z1 = _tx_entry(acc, "08", "subscription_shared", date(2027, 1, 15), "50.00", merchant="AliOnlySub", obligations=[ObligationRecord("OB-08-01", "subscription_shared", "Ali", "MYR", Decimal("50.00"))])
    tx_z2 = _tx_entry(acc, "09", "subscription_shared", date(2027, 2, 15), "50.00", merchant="AliOnlySub", obligations=[ObligationRecord("OB-09-01", "subscription_shared", "Ali", "MYR", Decimal("50.00"))])

    # 4. Owner intentionally covers friend's portion (treat obligation -> personal cost = full 40, zero receivable!)
    tx_tr1 = _tx_entry(acc, "10", "subscription_shared", date(2027, 1, 20), "40.00", merchant="GiftStream", obligations=[ObligationRecord("OB-10-01", "treat", "Brother", "MYR", Decimal("20.00"), status="TREAT")])
    tx_tr2 = _tx_entry(acc, "11", "subscription_shared", date(2027, 2, 20), "40.00", merchant="GiftStream", obligations=[ObligationRecord("OB-11-01", "treat", "Brother", "MYR", Decimal("20.00"), status="TREAT")])

    # 5. Linked partial refund on an individual subscription (must NOT be mislabeled as shared contribution change!)
    tx_rf1 = _tx_entry(acc, "12", "subscription_individual", date(2027, 1, 25), "30.00", merchant="RefundedApp")
    tx_rf2 = _tx_entry(acc, "13", "subscription_individual", date(2027, 2, 25), "30.00", merchant="RefundedApp")
    tx_rf_credit = _tx_entry(acc, "14", "refund_partial", date(2027, 2, 26), "10.00", category="Refunds", subcategory="Partial Refund", flow="incoming", merchant="RefundedApp", related_ids=["13"])

    ds = build_dataset_from_records(
        project_root=tmp_path,
        accounts=[acc],
        entries=[tx_adv, tx_sh1, tx_adv2, tx_sh2, tx_fp1, tx_repay1, tx_fp2, tx_z1, tx_z2, tx_tr1, tx_tr2, tx_rf1, tx_rf2, tx_rf_credit],
        as_of_date=date(2027, 2, 28),
    )
    rep = analyze_subscriptions(ds)
    myr = rep["currencies"]["MYR"]
    by_name = {s["service"]: s for s in myr["subscriptions"]}

    # CloudFam: Tx02 personal=20 (NOT 0 from double-subtracting Nadia's advance!), Tx04 personal=40 -> total personal=60!
    cf = by_name["CloudFam"]
    assert cf["total_billed_historical"] == "120.00"
    assert cf["total_personal_net_historical"] == "60.00"
    assert cf["personal_net_cost_per_cycle"] == "40.00"
    assert cf["shared_contributions_advance_applied"] == "40.00"
    assert cf["shared_contributions_expected"] == "60.00"
    assert cf["shared_contributions_received"] == "40.00"
    assert cf["outstanding_reimbursements"] == "20.00"  # Zain's unpaid 20 from Jan!
    assert any(sc["service"] == "CloudFam" and sc["personal_change_amount"] == "20.00" for sc in myr["shared_contribution_changes"])

    # FamilyMusic (friend paid): economic personal cost = 15/cycle (30 total), cash paid on billing = 0, owed = 15, repaid = 15, NO double-count!
    fm = by_name["FamilyMusic"]
    assert fm["shared_billing_role"] == "owner_reimburses_payer"
    assert fm["charge_count"] == 2  # Tx 06 repayment NOT counted as a 3rd subscription charge!
    assert fm["total_cash_paid_historical"] == "0.00"
    assert fm["total_personal_net_historical"] == "30.00"
    assert fm["personal_net_cost_per_cycle"] == "15.00"
    assert fm["repayments_paid_to_payer"] == "15.00"
    assert fm["outstanding_payables"] == "15.00"

    # AliOnlySub: genuine zero personal cost preserved everywhere + Feature 2 never projects gross 50!
    ao = by_name["AliOnlySub"]
    assert ao["personal_net_cost_per_cycle"] == "0.00"
    assert ao["personal_monthly_equivalent"] == "0.00"
    assert ao["personal_annual_equivalent"] == "0.00"
    assert ao["gross_monthly_equivalent"] == "50.00"
    sf = forecast_spending(ds, subscription_report=rep, forecast_days_override=30)["currencies"]["MYR"]
    assert all(u["service"] != "AliOnlySub" for u in sf["upcoming_recurring_expenses"])

    # GiftStream (treat): full 40 is owner personal cost, zero outstanding receivable
    gs = by_name["GiftStream"]
    assert gs["shared_billing_role"] == "owner_treats_others"
    assert gs["personal_net_cost_per_cycle"] == "40.00"
    assert gs["outstanding_reimbursements"] == "0.00"

    # RefundedApp: linked refund reduced personal cost 30 -> 20, MUST NOT appear in shared_contribution_changes!
    ra = by_name["RefundedApp"]
    assert ra["total_refunded_historical"] == "10.00"
    assert ra["personal_net_cost_per_cycle"] == "20.00"
    assert all(sc["service"] != "RefundedApp" for sc in myr["shared_contribution_changes"])


def test_price_changes_overlaps_statuses_owner_config_reports_and_f2_compatibility(tmp_path: Path) -> None:
    """Verify every price-change attribution, overlap classification, separated active vs missing totals,
    owner-confirmed schedules, malformed config resilience, F2 forecast compatibility, HTML/Excel parity, and read-only Excel."""
    acc1 = _acc("A002", "D360", "Online Subscriptions", "D360 Online Subscriptions", "SAR")
    acc2 = _acc("A008", "STC Bank", "Main", "STC Bank", "SAR")

    entries = [
        # 1. FX rate moved with unchanged USD price -> exchange_rate_effect
        _tx_entry(acc1, "01", "subscription_individual", date(2027, 1, 2), "37.50", merchant="FxMoveApp", purchase_currency="USD", purchase_amount="10.00", exchange_rate="3.75"),
        _tx_entry(acc1, "02", "subscription_individual", date(2027, 2, 2), "39.00", merchant="FxMoveApp", purchase_currency="USD", purchase_amount="10.00", exchange_rate="3.90"),
        # 2. Foreign USD price increased at CONSTANT FX rate -> merchant_price_change (NOT FX!)
        _tx_entry(acc1, "03", "subscription_individual", date(2027, 1, 3), "37.50", merchant="UsdHikeConstFx", purchase_currency="USD", purchase_amount="10.00", exchange_rate="3.75"),
        _tx_entry(acc1, "04", "subscription_individual", date(2027, 2, 3), "45.00", merchant="UsdHikeConstFx", purchase_currency="USD", purchase_amount="12.00", exchange_rate="3.75"),
        # 3. Missing FX purchase_amount -> unknown (NEVER attribute to FX merely because purchase_currency exists!)
        _tx_entry(acc1, "05", "subscription_individual", date(2027, 1, 4), "40.00", merchant="IncompleteFxApp", purchase_currency="USD", purchase_amount=None),
        _tx_entry(acc1, "06", "subscription_individual", date(2027, 2, 4), "44.00", merchant="IncompleteFxApp", purchase_currency="USD", purchase_amount=None),
        # 4. Tax change with unchanged pre-tax subtotal -> tax_change
        _tx_entry(acc1, "07", "subscription_individual", date(2027, 1, 5), "100.00", merchant="TaxedSaaS", receipt_subtotal="100.00", receipt_tax_total="0.00"),
        _tx_entry(acc1, "08", "subscription_individual", date(2027, 2, 5), "115.00", merchant="TaxedSaaS", receipt_subtotal="100.00", receipt_tax_total="15.00", tax_mode="exclusive"),
        # 5. Promotional pricing ending -> promotional_pricing_ended
        _tx_entry(acc1, "09", "subscription_individual", date(2027, 1, 6), "20.00", merchant="PromoApp", title="PromoApp Intro", receipt_subtotal="40.00", receipt_tax_total="0.00", receipt_discount_total="20.00"),
        _tx_entry(acc1, "10", "subscription_individual", date(2027, 2, 6), "40.00", merchant="PromoApp", title="PromoApp", receipt_subtotal="40.00", receipt_tax_total="0.00", receipt_discount_total="0.00"),
        # 6. Trial to paid -> trial_to_paid
        _tx_entry(acc1, "11", "subscription_individual", date(2027, 1, 7), "1.00", merchant="TrialApp", title="TrialApp Free Trial"),
        _tx_entry(acc1, "12", "subscription_individual", date(2027, 2, 7), "30.00", merchant="TrialApp", title="TrialApp"),
        # 7. Billing frequency switch (monthly -> annual) -> billing_frequency_change, like_for_like == False!
        _tx_entry(acc1, "13", "subscription_individual", date(2027, 1, 8), "20.00", merchant="SwitchPeriod", title="SwitchPeriod Monthly"),
        _tx_entry(acc1, "14", "subscription_individual", date(2027, 2, 8), "200.00", merchant="SwitchPeriod", title="SwitchPeriod Annual"),
        # 8. Unknown breakdown (pre_tax unknown & tax unknown) -> attribution == unknown!
        _tx_entry(acc1, "15", "subscription_individual", date(2027, 1, 9), "50.00", merchant="OpaqueBill", pre_tax_unknown=True, tax_mode="unknown"),
        _tx_entry(acc1, "16", "subscription_individual", date(2027, 2, 9), "55.00", merchant="OpaqueBill", pre_tax_unknown=True, tax_mode="unknown"),
        # 9. Missing expected renewal (Jan 1, Feb 1; as_of = Mar 15 -> 14d past Mar 1, > 6d grace!)
        _tx_entry(acc1, "17", "subscription_individual", date(2027, 1, 1), "25.00", merchant="LapsedMusic", subcategory="Entertainment"),
        _tx_entry(acc1, "18", "subscription_individual", date(2027, 2, 1), "25.00", merchant="LapsedMusic", subcategory="Entertainment"),
        # 10. Upcoming renewal within 7 days (Feb 18 -> next Mar 18; as_of = Mar 15 -> 3 days away!)
        _tx_entry(acc1, "19", "subscription_individual", date(2027, 1, 18), "60.00", merchant="UpcomingAI", subcategory="AI", cycle="Cycle 1"),
        _tx_entry(acc1, "20", "subscription_individual", date(2027, 2, 18), "60.00", merchant="UpcomingAI", subcategory="AI", cycle="Cycle 2"),
        # 11. Equivalent service on second account (for verified_equivalent_services overlap review)
        _tx_entry(acc2, "21", "subscription_individual", date(2027, 1, 20), "60.00", merchant="SecondAI", subcategory="AI", cycle="Cycle 1"),
        _tx_entry(acc2, "22", "subscription_individual", date(2027, 2, 20), "60.00", merchant="SecondAI", subcategory="AI", cycle="Cycle 2"),
        # Active Cycle 3 anchor transaction so Feature 2 forecast window covers Mar 16..Mar 30 cleanly
        _tx_entry(acc1, "23", "income_regular_allowance", date(2027, 3, 1), "3000.00", category="Income", subcategory="Regular Allowance", flow="incoming", merchant="Allowance", cycle="Cycle 3"),
    ]
    cfg = {
        "subscriptions": [
            {"subscription_id": "eq1", "service_key": "upcomingai", "name": "UpcomingAI", "currency": "SAR", "verified_plan": "Pro", "equivalent_service_group": "AI Assistants", "transaction_ids": ["19", "20"]},
            {"subscription_id": "eq2", "service_key": "secondai", "name": "SecondAI", "currency": "SAR", "verified_plan": "Plus", "equivalent_service_group": "AI Assistants", "transaction_ids": ["21", "22"]},
            # Malformed entries must be safely ignored without crashing!
            "not-a-dict",
            {"currency": "SAR", "name": "BrokenDate", "recurrence": {"frequency": "monthly", "start": "not-a-date"}},
            {"currency": "", "name": "MissingCurrency"},
        ]
    }
    ds = build_dataset_from_records(project_root=tmp_path, accounts=[acc1, acc2], entries=entries, config=cfg, as_of_date=date(2027, 3, 15))
    rep = analyze_subscriptions(ds)
    sar = rep["currencies"]["SAR"]
    pc_by_svc = {p["service"]: p for p in sar["price_changes"]}

    assert pc_by_svc["FxMoveApp"]["attribution"] == "exchange_rate_effect"
    assert pc_by_svc["UsdHikeConstFx"]["attribution"] == "merchant_price_change"  # Constant FX -> NOT FX!
    assert pc_by_svc["IncompleteFxApp"]["attribution"] == "unknown"  # Missing purchase_amount -> NOT FX!
    assert pc_by_svc["TaxedSaaS"]["attribution"] == "tax_change"
    assert pc_by_svc["PromoApp"]["attribution"] == "promotional_pricing_ended"
    assert pc_by_svc["TrialApp"]["attribution"] == "trial_to_paid"
    assert pc_by_svc["SwitchPeriod"]["attribution"] == "billing_frequency_change"
    assert pc_by_svc["SwitchPeriod"]["like_for_like"] is False
    assert pc_by_svc["SwitchPeriod"]["normalized_monthly_change"] is not None
    assert pc_by_svc["OpaqueBill"]["attribution"] == "unknown"

    # Verified equivalent services overlap detected & marked requires_owner_review (never confirmed duplicate)
    assert any(o["overlap_type"] == "verified_equivalent_services" and o["requires_owner_review"] is True and o["is_confirmed_duplicate"] is False for o in sar["possible_overlaps"])

    # Statuses & totals reconciliation: active + missing_renewal == combined totals AND chart sums reconcile!
    by_name = {s["service"]: s for s in sar["subscriptions"]}
    assert by_name["LapsedMusic"]["status"] == "missing_expected_renewal"
    assert by_name["UpcomingAI"]["status"] == "upcoming_renewal"
    assert by_name["UpcomingAI"]["verified_plan"] == "Pro"
    assert by_name["UpcomingAI"]["plan_verification_status"] == "verified"
    assert any(u["service"] == "UpcomingAI" and u["days_until_renewal"] == 3 for u in sar["upcoming_renewals"])

    t = sar["totals"]
    assert Decimal(t["active_personal_monthly_equivalent"]) + Decimal(t["missing_renewal_personal_monthly_equivalent"]) == Decimal(t["personal_monthly_equivalent"])
    assert Decimal(t["active_gross_monthly_equivalent"]) + Decimal(t["missing_renewal_gross_monthly_equivalent"]) == Decimal(t["gross_monthly_equivalent"])
    ch = rep["charts"]["SAR"]["recurring_subscription_costs"]
    assert sum((Decimal(v) for v in ch["personal_monthly_values"]), Decimal("0.00")) == Decimal(t["personal_monthly_equivalent"])
    assert sum((Decimal(v) for v in ch["active_personal_monthly_values"]), Decimal("0.00")) == Decimal(t["active_personal_monthly_equivalent"])

    # Feature 2 compatibility: UpcomingAI projected on Mar 18; LapsedMusic excluded!
    sf = forecast_spending(ds, subscription_report=rep, forecast_days_override=30)["currencies"]["SAR"]
    up_svcs = {u["service"] for u in sf["upcoming_recurring_expenses"]}
    assert "UpcomingAI" in up_svcs
    assert "LapsedMusic" not in up_svcs

    # Real canonical Excel commit + JSON/HTML/Excel report bundle reconciliation + CLI + read-only SHA-256!
    paths, reg, cat = _init_isolated_workspace(tmp_path / "real_excel_ws")
    _commit_payload(paths, reg, cat, {
        "account_id": "A002", "transaction_type": "subscription_individual", "title": "CloudPro",
        "merchant": "CloudPro", "local_date": "2027-01-31", "local_time": "09:00:00",
        "country": "Saudi Arabia", "income_cycle": "Cycle 1", "opening_balance": "1000.00",
        "items": [{"description": "CloudPro Monthly", "category": "Subscriptions", "subcategory": "Cloud Storage", "pre_tax_price": "50.00", "tax_amount": "0.00", "tax_mode": "exempt"}],
    })
    _commit_payload(paths, reg, cat, {
        "account_id": "A002", "transaction_type": "subscription_individual", "title": "CloudPro",
        "merchant": "CloudPro", "local_date": "2027-02-28", "local_time": "09:00:00",
        "country": "Saudi Arabia", "income_cycle": "Cycle 2",
        "items": [{"description": "CloudPro Monthly", "category": "Subscriptions", "subcategory": "Cloud Storage", "pre_tax_price": "50.00", "tax_amount": "0.00", "tax_mode": "exempt"}],
    })
    wb_hashes_before = {p: sha256_file(p) for p in paths.root.rglob("*.xlsx")}

    ds_real = load_intelligence_dataset(paths, reg, as_of_date=date(2027, 3, 25), use_cache=False)
    full = generate_full_intelligence_report(ds_real)
    sub_real = full["features"]["3_subscription_intelligence"]["currencies"]["SAR"]
    assert sub_real["subscriptions"][0]["expected_next_renewal_date"] == "2027-03-31"
    assert sub_real["subscriptions"][0]["status"] == "upcoming_renewal"

    bundle = export_full_report_bundle(full, paths.master_records_dir / "SubReport")
    html_txt = Path(bundle["html_path"]).read_text(encoding="utf-8")
    assert "CloudPro" in html_txt
    assert "Upcoming Expected Renewals" in html_txt
    assert "Active Personal Monthly Eq" in html_txt

    wb_rep = openpyxl.load_workbook(bundle["xlsx_path"], data_only=False)
    try:
        ws_sub = wb_rep["3 Subscriptions"]
        assert len(ws_sub._charts) >= 1
        vals = [row for row in ws_sub.iter_rows(values_only=True) if any(v is not None for v in row)]
        assert any(row[0] == "CloudPro" and row[9] == "2027-03-31" and row[11] == "upcoming_renewal" for row in vals)
    finally:
        wb_rep.close()

    # CLI check with --as-of-date
    parser = tx_module.build_arg_parser()
    args = parser.parse_args(["--root", str(paths.root), "--command", "intelligence", "--intel-feature", "subscriptions", "--as-of-date", "2027-02-15"])
    cli_res = tx_module.run_cli_command(args)
    assert cli_res["ok"] is True
    assert cli_res["as_of_date"] == "2027-02-15"
    assert cli_res["currencies"]["SAR"]["subscriptions"][0]["charge_count"] == 1  # Feb 28 excluded!

    # Canonical Excel workbooks 100% byte-for-byte unchanged!
    for p, h_before in wb_hashes_before.items():
        assert sha256_file(p) == h_before


def test_cross_account_duplicates_duplicate_delayed_payments_schedule_changes_and_excel_reconciliation(
    tmp_path: Path,
) -> None:
    """Verify cross-account concurrent duplicates, duplicate/delayed payments end-to-end,
    owner-confirmed schedule changes & custom Feature 2 RecurConfig cadences, and exact
    Excel/HTML/JSON/chart numeric reconciliation (including blank unknown vs genuine 0.00)."""
    # 1. Shared parse_recur_config_dict validation (including bool rejection & custom Feature 2 intervals)
    rc_bi, cad_bi = parse_recur_config_dict({"frequency": "monthly", "interval": 2, "start": "2027-01-15"})
    assert rc_bi is not None and cad_bi == "every_2_months"
    rc_bad, cad_bad = parse_recur_config_dict({"frequency": "monthly", "interval": True, "start": "2027-01-15"})
    assert rc_bad is None and cad_bad is None

    acc_d360 = _acc("A002", "D360", "Online Subscriptions", "D360 Online Subscriptions", "SAR")
    acc_stc = _acc("A008", "STC Bank", "Main", "STC Bank", "SAR")

    entries = [
        # Concurrent duplicate subscription across TWO accounts (Jan, Feb, Mar on BOTH D360 and STC Bank)
        _tx_entry(acc_d360, "01", "subscription_individual", date(2027, 1, 10), "40.00", merchant="DupStream"),
        _tx_entry(acc_d360, "02", "subscription_individual", date(2027, 2, 10), "40.00", merchant="DupStream"),
        _tx_entry(acc_d360, "03", "subscription_individual", date(2027, 3, 10), "40.00", merchant="DupStream"),
        _tx_entry(acc_stc, "04", "subscription_individual", date(2027, 1, 12), "40.00", merchant="DupStream"),
        _tx_entry(acc_stc, "05", "subscription_individual", date(2027, 2, 12), "40.00", merchant="DupStream"),
        _tx_entry(acc_stc, "06", "subscription_individual", date(2027, 3, 12), "40.00", merchant="DupStream"),
        # Duplicate + delayed payment inside one monthly subscription (Jan 10, Feb 15 delayed, Mar 10 + Mar 11 dup)
        _tx_entry(acc_d360, "07", "subscription_individual", date(2027, 1, 10), "25.00", merchant="ResilientVPN"),
        _tx_entry(acc_d360, "08", "subscription_individual", date(2027, 2, 15), "25.00", merchant="ResilientVPN"),
        _tx_entry(acc_d360, "09", "subscription_individual", date(2027, 3, 10), "25.00", merchant="ResilientVPN"),
        _tx_entry(acc_d360, "10", "subscription_individual", date(2027, 3, 11), "25.00", merchant="ResilientVPN"),
        # Subscription whose schedule is changed by owner on 2027-02-10 (from 5th -> 20th with skip_weekend=after)
        _tx_entry(acc_d360, "11", "subscription_individual", date(2027, 1, 5), "30.00", merchant="FlexCloud", cycle="Cycle 1"),
        _tx_entry(acc_d360, "12", "subscription_individual", date(2027, 2, 5), "30.00", merchant="FlexCloud", cycle="Cycle 2"),
        # Active Cycle 3 anchor for Feature 2 compatibility check
        _tx_entry(acc_d360, "13", "income_regular_allowance", date(2027, 3, 1), "2000.00", category="Income", subcategory="Regular Allowance", flow="incoming", merchant="Allowance", cycle="Cycle 3"),
    ]
    cfg = {
        "subscriptions": [
            {
                "subscription_id": "sub_flex_change",
                "service_key": "flexcloud",
                "name": "FlexCloud",
                "currency": "SAR",
                "confirmed_on": "2027-02-10",
                "recurrence": {
                    "frequency": "monthly",
                    "start": "2027-02-20",
                    "day_of_month": 20,
                    "skip_weekend": True,
                    "weekend_solve_mode": "after",
                },
                "transaction_ids": ["11", "12"],
            },
            {
                "subscription_id": "sub_bimonthly",
                "service_key": "bimonthly_box",
                "name": "BimonthlyBox",
                "currency": "SAR",
                "account_id": "A002",
                "amount": "120.00",
                "confirmed_on": "2027-01-01",
                "recurrence": {"frequency": "monthly", "interval": 2, "start": "2027-03-20"},
            },
        ]
    }
    ds = build_dataset_from_records(
        project_root=tmp_path, accounts=[acc_d360, acc_stc], entries=entries, config=cfg, as_of_date=date(2027, 3, 15)
    )

    # Historical as_of BEFORE owner schedule confirmation (2027-02-08) -> historical Mar 5 renewal, no future leak!
    rep_before = analyze_subscriptions(ds, as_of_date=date(2027, 2, 8))
    flex_before = next(s for s in rep_before["currencies"]["SAR"]["subscriptions"] if s["service"] == "FlexCloud")
    assert flex_before["expected_next_renewal_date"] == "2027-03-05"
    assert flex_before["schedule_basis"] == "confirmed_calendar_anchor"

    # As of 2027-02-15 AFTER schedule confirmation -> 2027-02-20 is Saturday, shifted to Monday 2027-02-22!
    rep_after_chg = analyze_subscriptions(ds, as_of_date=date(2027, 2, 15))
    flex_after = next(s for s in rep_after_chg["currencies"]["SAR"]["subscriptions"] if s["service"] == "FlexCloud")
    assert flex_after["schedule_basis"] == "owner_confirmed_schedule"
    assert flex_after["expected_next_renewal_date"] == "2027-02-22"

    # Full run as of 2027-03-15
    rep = analyze_subscriptions(ds)
    sar = rep["currencies"]["SAR"]

    # DupStream split across A002 & A008 AND flagged as potential_duplicate_subscription requiring owner review!
    dup_subs = [s for s in sar["subscriptions"] if s["service_provider"] == "DupStream"]
    assert len(dup_subs) == 2
    assert {s["account_id"] for s in dup_subs} == {"A002", "A008"}
    assert any(
        o["overlap_classification"] == "potential_duplicate_subscription"
        and o["provider"] == "DupStream"
        and o["requires_owner_review"] is True
        and o["is_confirmed_duplicate"] is False
        and len(o["source_refs"]) == 2
        for o in sar["possible_overlaps"]
    )

    # ResilientVPN kept monthly cadence despite delayed Feb 15 AND flagged Mar 11 duplicate payment!
    rvpn = next(s for s in sar["subscriptions"] if s["service"] == "ResilientVPN")
    assert rvpn["cadence"] == "monthly"
    dup_alerts = [u for u in sar["unexpected_charges"] if u["service"] == "ResilientVPN"]
    assert len(dup_alerts) == 1
    assert dup_alerts[0]["transaction_id"] == "10"
    assert dup_alerts[0]["charge_classification"] == "potential_duplicate_payment"
    assert dup_alerts[0]["requires_owner_review"] is True

    # Custom Feature 2 bimonthly RecurConfig supported in Feature 3 AND projected in Feature 2!
    bm = next(s for s in sar["subscriptions"] if s["service"] == "BimonthlyBox")
    assert bm["cadence"] == "every_2_months"
    assert bm["personal_monthly_equivalent"] == "60.00"
    assert bm["personal_annual_equivalent"] == "720.00"
    assert bm["expected_next_renewal_date"] == "2027-03-20"
    assert bm["status"] == "upcoming_renewal"
    assert bm["project_in_forecast"] is True
    sf = forecast_spending(ds, subscription_report=rep, forecast_days_override=30)["currencies"]["SAR"]
    assert any(u["service"] == "BimonthlyBox" and u["expected_date"] == "2027-03-20" for u in sf["upcoming_recurring_expenses"])

    # 2. Real Excel 3 Subscriptions reconciliation: blank unknown vs genuine 0.00 + exact totals/chart parity!
    paths, reg, cat = _init_isolated_workspace(tmp_path / "excel_reconcile_ws")
    # Commit chronologically (canonical ledger enforces monotonic timestamps per account!)
    _commit_payload(paths, reg, cat, {
        "account_id": "A002", "transaction_type": "subscription_shared", "title": "FriendOnly",
        "merchant": "FriendOnly", "local_date": "2027-01-15", "local_time": "09:00:00",
        "country": "Saudi Arabia", "income_cycle": "Cycle 1", "opening_balance": "1000.00",
        "items": [{"description": "FriendOnly (Ali's Share)", "category": "Shared Payments", "subcategory": "Advance", "pre_tax_price": "40.00", "tax_amount": "0.00", "tax_mode": "exempt"}],
        "obligations": [{"obligation_type": "subscription_shared", "counterparty": "Ali", "original_amount": "40.00"}],
    })
    _commit_payload(paths, reg, cat, {
        "account_id": "A002", "transaction_type": "subscription_individual", "title": "CloudPro",
        "merchant": "CloudPro", "local_date": "2027-01-31", "local_time": "09:00:00",
        "country": "Saudi Arabia", "income_cycle": "Cycle 1",
        "items": [{"description": "CloudPro Monthly", "category": "Subscriptions", "subcategory": "Cloud Storage", "pre_tax_price": "50.00", "tax_amount": "0.00", "tax_mode": "exempt"}],
    })
    _commit_payload(paths, reg, cat, {
        "account_id": "A002", "transaction_type": "subscription_shared", "title": "FriendOnly",
        "merchant": "FriendOnly", "local_date": "2027-02-15", "local_time": "09:00:00",
        "country": "Saudi Arabia", "income_cycle": "Cycle 2",
        "items": [{"description": "FriendOnly (Ali's Share)", "category": "Shared Payments", "subcategory": "Advance", "pre_tax_price": "40.00", "tax_amount": "0.00", "tax_mode": "exempt"}],
        "obligations": [{"obligation_type": "subscription_shared", "counterparty": "Ali", "original_amount": "40.00"}],
    })
    _commit_payload(paths, reg, cat, {
        "account_id": "A002", "transaction_type": "subscription_individual", "title": "CloudPro",
        "merchant": "CloudPro", "local_date": "2027-02-28", "local_time": "09:00:00",
        "country": "Saudi Arabia", "income_cycle": "Cycle 2",
        "items": [{"description": "CloudPro Monthly", "category": "Subscriptions", "subcategory": "Cloud Storage", "pre_tax_price": "50.00", "tax_amount": "0.00", "tax_mode": "exempt"}],
    })
    _commit_payload(paths, reg, cat, {
        "account_id": "A002", "transaction_type": "subscription_individual", "title": "OneChargeAI",
        "merchant": "OneChargeAI", "local_date": "2027-03-01", "local_time": "09:00:00",
        "country": "Saudi Arabia", "income_cycle": "Cycle 2",
        "items": [{"description": "OneChargeAI", "category": "Subscriptions", "subcategory": "AI", "pre_tax_price": "80.00", "tax_amount": "0.00", "tax_mode": "exempt"}],
    })
    hashes_before = {p: sha256_file(p) for p in paths.root.rglob("*.xlsx")}

    ds_r = load_intelligence_dataset(paths, reg, as_of_date=date(2027, 3, 25), use_cache=False)
    full = generate_full_intelligence_report(ds_r)
    sub_sar = full["features"]["3_subscription_intelligence"]["currencies"]["SAR"]
    ch_sar = full["features"]["3_subscription_intelligence"]["charts"]["SAR"]["recurring_subscription_costs"]

    bundle = export_full_report_bundle(full, paths.master_records_dir / "SubReconcileReport")
    html_txt = Path(bundle["html_path"]).read_text(encoding="utf-8")
    assert "Outstanding Shared Contributions" in html_txt

    wb_r = openpyxl.load_workbook(bundle["xlsx_path"], data_only=False)
    try:
        ws = wb_r["3 Subscriptions"]
        rows = [row for row in ws.iter_rows(values_only=True) if any(v is not None for v in row)]
        row_by_svc = {row[0]: row for row in rows if row[0] in ("CloudPro", "FriendOnly", "OneChargeAI")}
        assert row_by_svc["CloudPro"][7] == 50.0 and row_by_svc["CloudPro"][8] == 600.0 and row_by_svc["CloudPro"][9] == "2027-03-31"
        assert row_by_svc["FriendOnly"][7] == 0.0 and row_by_svc["FriendOnly"][8] == 0.0 and row_by_svc["FriendOnly"][10] == 80.0
        assert row_by_svc["OneChargeAI"][7] is None and row_by_svc["OneChargeAI"][8] is None and row_by_svc["OneChargeAI"][9] == "Unknown"

        excel_mo_sum = sum((Decimal(str(r[7])) for r in row_by_svc.values() if r[7] is not None), Decimal("0.00"))
        assert excel_mo_sum == Decimal(sub_sar["totals"]["personal_monthly_equivalent"])
        assert excel_mo_sum == Decimal(ch_sar["reconciled_combined_personal_monthly_total"])
        summary_combined = next(row[1] for row in rows if row[0] == "Combined Known-Cadence Monthly Personal Eq")
        assert Decimal(str(summary_combined)) == excel_mo_sum
        assert any(row[0] == "Outstanding Shared" and row[1] == "FriendOnly" for row in rows)
    finally:
        wb_r.close()

    for p, h_before in hashes_before.items():
        assert sha256_file(p) == h_before
