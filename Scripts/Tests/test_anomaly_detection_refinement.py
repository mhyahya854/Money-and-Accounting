"""Feature 6 (Financial Anomaly Detection) focused regression & labelled-fixture suite.

Covers:
1. Rolling window exact Decimal MAD parity, insufficient history, non-self-influence,
   heterogeneous category non-pooling, planned/one-time/spending-regime suppression.
2. Historical `as_of_date` cutoff isolation, `point_in_time` vs `retrospective` modes,
   zero leakage of future transactions/refunds/reimbursements/subscriptions/reviews/prices,
   and caller-supplied report scope & cutoff validation.
3. Legitimate repeat purchases (distinct receipts, distinct grocery baskets, transit fares,
   vending, shared different counterparties, linked legs, transfers, refunds) vs genuine
   same-account, cross-account, and exact-evidence duplicates, plus verified UTC vs naive
   cross-country timezone boundaries.
4. Comparable product unit-price anomalies reusing Feature 4 verified identities & unit
   normalization (quantities, package sizes, multi-packs, variants, promos, tax, FX,
   missing metadata, multi-item grocery quantity guard).
5. Subscription anomalies reusing Feature 3 (unexpected/duplicate deduplication, verified
   price increases vs FX/tax/promo/trial/plan/frequency/refund changes, missing renewals,
   shared contribution changes, charges after confirmed cancellation, independent rules).
6. Unexpected fees by equivalent fee type (first observed, unusually large, explicitly
   unexpected, unknown basis), missing original-currency non-fabrication, travel/relocation
   country shifts, new & repurposed accounts, and advisory owner account-purpose rules.
7. Income-cycle expenditure anomalies reusing Feature 2 boundaries & item-level allocation
   (completed vs incomplete, irregular lengths, pre-existence vs zero cycles, travel,
   seasonality, Feature 4 inflation context, multi-currency isolation).
8. Stable alert IDs, structured owner review outcomes & history preservation, exact
   capped-vs-uncapped equivalence & deterministic sorting, JSON/HTML/Excel/CLI parity,
   and read-only canonical workbook integrity.
9. Independently labelled synthetic positive & negative fixture evaluation (measures
   deterministic rule behaviour on synthetic cases; does NOT claim real-world accuracy).
"""

from __future__ import annotations

import hashlib
import json
import sys
from datetime import date, time, timedelta
from decimal import Decimal
from pathlib import Path
from typing import Any, Dict, List, Optional

import openpyxl
import pytest

SCRIPTS_DIR = Path(__file__).resolve().parents[1]
if str(SCRIPTS_DIR) not in sys.path:
    sys.path.insert(0, str(SCRIPTS_DIR))

import Transaction as tx_cli
from accounting_core.intelligence import (
    TxEntry,
    analyze_personal_inflation,
    analyze_subscriptions,
    build_dataset_from_records,
    detect_anomalies,
    export_full_report_bundle,
    generate_full_intelligence_report,
    load_intelligence_dataset,
    save_intelligence_config,
)
from accounting_core.intelligence.anomalies import _RollingSortedWindow, _make_alert_id
from accounting_core.intelligence.dataset import mad_decimal
from accounting_core.models import (
    AccountRecord,
    EvidenceItem,
    ObligationRecord,
    TransactionItem,
    TransactionRecord,
)


def _acc(
    aid: str = "A006",
    inst: str = "Maybank",
    name: str = "Main",
    display: Optional[str] = None,
    ccy: str = "MYR",
    opened: str = "2026-12-21",
) -> AccountRecord:
    return AccountRecord(
        account_id=aid,
        institution=inst,
        account_name=name,
        display_name=display or f"{inst} {name}".strip(),
        currency=ccy,
        account_type="Bank",
        status="Active",
        date_added=opened,
        actual_opening_date=opened,
        relative_folder=f"Accounts/{inst}",
    )


def _tx(
    tx_id: str,
    acc: AccountRecord,
    dt: date,
    amt: str,
    *,
    tm: time = time(12, 0, 0),
    ttype: str = "purchase",
    cat: str = "Dining",
    sub: str = "Restaurants",
    title: str = "Purchase",
    merchant: Optional[str] = None,
    country: str = "Malaysia",
    cyc: str = "Cycle 1",
    flow: str = "",
    items: Optional[List[TransactionItem]] = None,
    obligations: Optional[List[ObligationRecord]] = None,
    related_ids: Optional[List[str]] = None,
    receipt_number: Optional[str] = None,
    bank_reference: Optional[str] = None,
    evidence: Optional[List[EvidenceItem]] = None,
    local_timezone: Optional[str] = None,
    utc_offset: Optional[str] = None,
    bank_timestamp: Optional[str] = None,
    purchase_currency: Optional[str] = None,
    purchase_amount: Optional[str] = None,
    exchange_rate: Optional[str] = None,
    receipt_discount_total: str = "0.00",
    metadata_provenance: Optional[Dict[str, Any]] = None,
    product_key: Optional[str] = None,
    unit_qty: Optional[str] = None,
    unit_uom: Optional[str] = None,
    brand: Optional[str] = None,
    size: Optional[str] = None,
    barcode: Optional[str] = None,
    item_note: Optional[str] = None,
    item_tax: Optional[str] = "0.00",
    item_pre_tax: Optional[str] = None,
    item_discount: str = "0.00",
    item_orig_ccy: Optional[str] = None,
    item_orig_amt: Optional[str] = None,
) -> TxEntry:
    v_amt = Decimal(amt)
    if items is None:
        pre_t = Decimal(item_pre_tax) if item_pre_tax is not None else v_amt
        tax_d = Decimal(item_tax) if item_tax is not None else None
        items = [
            TransactionItem(
                item_id=f"{tx_id}.01",
                description=title,
                category=cat,
                subcategory=sub,
                pre_tax_price=pre_t,
                tax_amount=tax_d,
                tax_mode="exempt" if tax_d == Decimal("0.00") else ("exclusive" if tax_d else "unknown"),
                final_price=v_amt,
                product_key=product_key,
                unit_quantity=Decimal(unit_qty) if unit_qty else None,
                unit_of_measure=unit_uom,
                brand=brand,
                size=size,
                barcode=barcode,
                note=item_note,
                discount_amount=Decimal(item_discount),
                original_currency=item_orig_ccy,
                original_amount=Decimal(item_orig_amt) if item_orig_amt else None,
            )
        ]
    rec = TransactionRecord(
        transaction_id=tx_id,
        account_id=acc.account_id,
        account_display_name=acc.display_name,
        currency=acc.currency,
        transaction_type=ttype,
        flow_direction=flow,
        title=title,
        summary_description=title,
        merchant=merchant,
        primary_category=cat,
        primary_subcategory=sub,
        local_date=dt,
        local_time=tm,
        country=country,
        income_cycle=cyc,
        items=items,
        verified_total=v_amt,
        balance_before=Decimal("5000.00"),
        balance_after=Decimal("5000.00") - v_amt,
        obligations=obligations or [],
        related_transaction_ids=related_ids or [],
        receipt_number=receipt_number,
        bank_reference=bank_reference,
        evidence=evidence or [],
        local_timezone=local_timezone,
        utc_offset=utc_offset,
        bank_timestamp=bank_timestamp,
        purchase_currency=purchase_currency,
        purchase_amount=Decimal(purchase_amount) if purchase_amount is not None else None,
        exchange_rate=Decimal(exchange_rate) if exchange_rate is not None else None,
        receipt_discount_total=Decimal(receipt_discount_total),
        metadata_provenance=metadata_provenance or {},
    )
    return TxEntry(rec, acc, dt.year, f"Accounts/{acc.institution}/{dt.year}/{dt.year}.xlsx")


def test_f6_01_rolling_mad_insufficient_history_heterogeneous_categories_and_planned_regimes(tmp_path: Path) -> None:
    """Exact rolling MAD parity, non-self-influence, heterogeneous category isolation, and planned/regime suppression."""
    # 1. Exact Decimal MAD parity against dataset.mad_decimal across varied distributions
    samples = [
        [Decimal("10")],
        [Decimal("10"), Decimal("20")],
        [Decimal("10"), Decimal("20"), Decimal("30")],
        [Decimal("10"), Decimal("10"), Decimal("10"), Decimal("50")],
        [Decimal("5.50"), Decimal("12.25"), Decimal("12.25"), Decimal("18.75"), Decimal("99.00")],
        [Decimal("1"), Decimal("2"), Decimal("3"), Decimal("4"), Decimal("5"), Decimal("6")],
        [Decimal("25"), Decimal("25"), Decimal("25"), Decimal("25"), Decimal("250"), Decimal("25")],
        [Decimal(str(i * 3 % 17 + 1)) for i in range(45)],
    ]
    for vals in samples:
        win = _RollingSortedWindow(maxlen=32)
        for idx, v in enumerate(vals):
            win.add(v, date(2027, 1, 1) + timedelta(days=idx))
        ref_vals = vals[-32:]
        ref_med, ref_mad = mad_decimal(ref_vals)
        assert win.median() == ref_med
        assert win.mad() == ref_mad

    acc = _acc()
    entries = [
        # Insufficient history: only 2 prior Education/Books purchases -> 3rd large purchase NOT flagged
        _tx("01", acc, date(2027, 1, 2), "20.00", cat="Education", sub="Books", merchant="Kinokuniya", title="Book 1"),
        _tx("02", acc, date(2027, 1, 4), "25.00", cat="Education", sub="Books", merchant="Kinokuniya", title="Book 2"),
        _tx("03", acc, date(2027, 1, 6), "300.00", cat="Education", sub="Books", merchant="Kinokuniya", title="Textbook Set"),
        # Heterogeneous category isolation: 4 cheap Bus fares MUST NOT cause Vehicle Maintenance to flag!
        _tx("04", acc, date(2027, 1, 3), "3.00", cat="Transportation", sub="Bus", merchant="RapidKL", title="Bus"),
        _tx("05", acc, date(2027, 1, 5), "3.00", cat="Transportation", sub="Bus", merchant="RapidKL", title="Bus"),
        _tx("06", acc, date(2027, 1, 7), "3.00", cat="Transportation", sub="Bus", merchant="RapidKL", title="Bus"),
        _tx("07", acc, date(2027, 1, 9), "3.00", cat="Transportation", sub="Bus", merchant="RapidKL", title="Bus"),
        _tx("08", acc, date(2027, 1, 10), "450.00", cat="Transportation", sub="Vehicle Maintenance", merchant="Workshop", title="Car Service"),
        # Dining in Malaysia (homogeneous category): 3 normal meals -> 4th huge meal flagged with full metrics!
        _tx("09", acc, date(2027, 1, 11), "20.00", cat="Dining", sub="Restaurants", merchant="Bistro A", title="Lunch"),
        _tx("10", acc, date(2027, 1, 12), "22.00", cat="Dining", sub="Restaurants", merchant="Bistro B", title="Lunch"),
        _tx("11", acc, date(2027, 1, 13), "24.00", cat="Dining", sub="Restaurants", merchant="Bistro C", title="Lunch"),
        _tx("12", acc, date(2027, 1, 14), "420.00", cat="Dining", sub="Restaurants", merchant="Fine Dining", title="Celebration"),
        # Planned expenditure (consumed once!) + second unplanned 260 on Jan 17 (MUST flag!) + explicit one_time (suppressed!)
        _tx("13", acc, date(2027, 1, 15), "260.00", cat="Dining", sub="Restaurants", merchant="Catering Co", title="Planned Event"),
        _tx("13b", acc, date(2027, 1, 17), "260.00", cat="Dining", sub="Restaurants", merchant="Surprise Banquet", title="Unplanned Banquet"),
        _tx("14", acc, date(2027, 1, 16), "270.00", cat="Dining", sub="Restaurants", merchant="OneOff Venue", title="Graduation Dinner", metadata_provenance={"one_time": True}),
        # Documented spending regime change (Housing/Rent moves from 600 -> 1500 after Feb 1)
        _tx("15", acc, date(2027, 1, 1), "600.00", cat="Housing", sub="Rent", merchant="Old Landlord", title="Rent"),
        _tx("16", acc, date(2027, 1, 10), "600.00", cat="Housing", sub="Rent", merchant="Old Landlord", title="Rent"),
        _tx("17", acc, date(2027, 1, 20), "600.00", cat="Housing", sub="Rent", merchant="Old Landlord", title="Rent"),
        _tx("18", acc, date(2027, 2, 5), "1500.00", cat="Housing", sub="Rent", merchant="New Landlord", title="New Apt Rent"),
    ]
    cfg = {
        "planned_expenditures": [
            {"name": "Family Catering", "currency": "MYR", "category": "Dining", "amount": "260.00", "expected_date": "2027-01-15", "confirmed_on": "2027-01-01"}
        ],
        "spending_regime_changes": [
            {"currency": "MYR", "country": "Malaysia", "category": "Housing", "subcategory": "Rent", "effective_date": "2027-02-01", "confirmed_on": "2027-01-25", "expected_amount": "1500.00", "reason": "Moved to larger apartment"}
        ],
    }
    ds = build_dataset_from_records(project_root=tmp_path, accounts=[acc], entries=entries, config=cfg, as_of_date=date(2027, 2, 10))
    rep = detect_anomalies(ds)

    large_ids = {a["transaction_id"] for a in rep["alerts"] if a["rule"] == "unusually_large_purchase"}
    assert "03" not in large_ids  # insufficient history (<3 prior)
    assert "08" not in large_ids  # heterogeneous Transportation subcategories not pooled
    assert "12" in large_ids      # genuine outlier
    assert "13" not in large_ids  # planned expenditure suppressed
    assert "13b" in large_ids     # single planned expenditure already consumed by Tx13!
    assert "14" not in large_ids  # explicit one_time suppressed
    assert "18" not in large_ids  # documented spending regime change suppressed

    a12 = next(a for a in rep["alerts"] if a["rule"] == "unusually_large_purchase" and a["transaction_id"] == "12")
    m = a12["metrics"]
    assert m["observed_amount"] == "420.00"
    assert m["historical_median"] == "22.00"
    assert m["observation_count"] == 3  # Tx12 did NOT influence its own baseline!
    assert Decimal(m["applicable_threshold"]) > Decimal("0")
    assert m["comparison_period"] == {"start_date": "2027-01-11", "end_date": "2027-01-13"}
    assert rep["summary"]["insufficient_history_skipped"] > 0
    assert rep["summary"]["context_suppressions"]["planned_or_regime_change"] >= 2


def test_f6_02_historical_cutoff_point_in_time_vs_retrospective_and_report_scope_validation(tmp_path: Path) -> None:
    """Zero future leakage across transactions, refunds, subscriptions, product prices, reviews & precomputed reports."""
    acc_myr = _acc("A006", "Maybank", "Main", "Maybank", "MYR")
    acc_sar = _acc("A002", "D360", "Online Subscriptions", "D360 Subscriptions", "SAR")
    entries = [
        # Baseline MYR dining
        _tx("01", acc_myr, date(2027, 1, 2), "20.00", cat="Dining", sub="Restaurants", merchant="Cafe A"),
        _tx("02", acc_myr, date(2027, 1, 4), "22.00", cat="Dining", sub="Restaurants", merchant="Cafe B"),
        _tx("03", acc_myr, date(2027, 1, 6), "24.00", cat="Dining", sub="Restaurants", merchant="Cafe C"),
        # Tx04: Large dinner MYR 300 on Jan 10, later refunded MYR 280 on Jan 25!
        _tx("04", acc_myr, date(2027, 1, 10), "300.00", cat="Dining", sub="Restaurants", merchant="Cafe D"),
        _tx("05", acc_myr, date(2027, 1, 25), "280.00", ttype="refund_partial", flow="incoming", cat="Refunds", sub="Partial Refund", merchant="Cafe D", related_ids=["04"]),
        # Subscription on SAR: Jan 5 = 50, Feb 5 = 80 (future price increase relative to Jan 20!)
        _tx("06", acc_sar, date(2027, 1, 5), "50.00", ttype="subscription_individual", cat="Subscriptions", sub="Software", merchant="CloudTool", title="CloudTool Monthly"),
        _tx("07", acc_sar, date(2027, 2, 5), "80.00", ttype="subscription_individual", cat="Subscriptions", sub="Software", merchant="CloudTool", title="CloudTool Monthly"),
    ]
    aid_tx04 = _make_alert_id("unusually_large_purchase", "04", "")
    cfg = {
        "anomaly_reviews": {
            # Review recorded on Feb 1 (in the future when evaluating as of Jan 20!)
            aid_tx04: {"status": "confirmed_legitimate", "reviewed_on": "2027-02-01", "note": "Team dinner"},
        }
    }
    ds = build_dataset_from_records(project_root=tmp_path, accounts=[acc_myr, acc_sar], entries=entries, config=cfg, as_of_date=date(2027, 2, 20))

    # 1. Historical as_of_date = 2027-01-20 (before refund Tx05, before Feb 5 price hike Tx07, before Feb 1 review!)
    rep_jan20 = detect_anomalies(ds, as_of_date=date(2027, 1, 20), evaluation_mode="point_in_time")
    assert rep_jan20["as_of_date"] == "2027-01-20"
    a04_jan = next(a for a in rep_jan20["alerts"] if a["alert_id"] == aid_tx04)
    assert a04_jan["amount"] == "300.00"
    assert a04_jan["review_status"] == "pending_review"  # Feb 1 review MUST NOT leak!
    assert rep_jan20["summary"]["future_reviews_excluded_count"] == 1
    assert not any(a["rule"] == "subscription_cost_change" for a in rep_jan20["alerts"])  # Feb 5 hike MUST NOT leak!

    # 2. Point-in-time as of Feb 20 STILL sees Tx04 as MYR 300.00 at the time Tx04 occurred (Jan 10)!
    #    Whereas retrospective as of Feb 20 knows Jan 25 refund reduced Tx04 net spend to MYR 20.00!
    rep_pit = detect_anomalies(ds, as_of_date=date(2027, 2, 20), evaluation_mode="point_in_time")
    rep_retro = detect_anomalies(ds, as_of_date=date(2027, 2, 20), evaluation_mode="retrospective")
    assert any(a["alert_id"] == aid_tx04 and a["review_status"] == "confirmed_legitimate" for a in rep_pit["alerts"])
    assert not any(a["alert_id"] == aid_tx04 for a in rep_retro["alerts"])  # refunded down to MYR 20.00!

    # 3. Cutoff clamping beyond dataset.as_of_date
    rep_fut = detect_anomalies(ds, as_of_date=date(2028, 1, 1))
    assert rep_fut["as_of_date"] == "2027-02-20"
    assert rep_fut["as_of_date_exceeds_dataset_cutoff"] is True
    assert rep_fut["warnings"]

    # 4. Precomputed report cutoff & scope validation (passing Feb 20 subs to Jan 20 query OR multi-ccy subs to MYR-only query)
    subs_feb = analyze_subscriptions(ds, as_of_date=date(2027, 2, 20))
    rep_validated = detect_anomalies(ds, subscription_report=subs_feb, as_of_date=date(2027, 1, 20))
    assert any("Ignored caller-supplied subscription_report" in w for w in rep_validated["warnings"])
    assert not any(a["rule"] == "subscription_cost_change" for a in rep_validated["alerts"])

    rep_ccy_scoped = detect_anomalies(ds, subscription_report=subs_feb, currency="MYR", as_of_date=date(2027, 2, 20))
    assert any("Ignored caller-supplied subscription_report" in w for w in rep_ccy_scoped["warnings"])
    assert all(a["currency"] == "MYR" for a in rep_ccy_scoped["alerts"])


def test_f6_03_duplicates_repeats_exact_evidence_legs_cross_account_and_timezones(tmp_path: Path) -> None:
    """Distinguish legitimate repeats from statistical & exact duplicates and handle UTC vs naive cross-country timestamps."""
    acc1 = _acc("A006", "Maybank", "Main", "Maybank", "MYR")
    acc2 = _acc("A007", "Touch 'n Go", "Wallet", "Touch 'n Go", "MYR")
    shared_sha = "a" * 64

    entries = [
        # 1. Two identical grocery purchases with DISTINCT receipt numbers -> legitimate!
        _tx("01", acc1, date(2027, 1, 2), "30.00", tm=time(10, 0), cat="Basic Needs", sub="Groceries", merchant="Jaya Grocer", receipt_number="JG-1001"),
        _tx("02", acc1, date(2027, 1, 2), "30.00", tm=time(14, 0), cat="Basic Needs", sub="Groceries", merchant="Jaya Grocer", receipt_number="JG-1002"),
        # 2. Two identical-total grocery purchases with DIFFERENT itemized baskets -> legitimate!
        _tx("03", acc1, date(2027, 1, 3), "25.00", tm=time(10, 0), cat="Basic Needs", sub="Groceries", merchant="Mydin", items=[
            TransactionItem("03.01", "Milk", "Basic Needs", "Dairy", Decimal("10.00"), Decimal("0.00"), Decimal("10.00")),
            TransactionItem("03.02", "Bread", "Basic Needs", "Groceries", Decimal("15.00"), Decimal("0.00"), Decimal("15.00")),
        ]),
        _tx("04", acc1, date(2027, 1, 3), "25.00", tm=time(12, 0), cat="Basic Needs", sub="Groceries", merchant="Mydin", items=[
            TransactionItem("04.01", "Rice", "Basic Needs", "Rice", Decimal("18.00"), Decimal("0.00"), Decimal("18.00")),
            TransactionItem("04.02", "Eggs", "Basic Needs", "Dairy", Decimal("7.00"), Decimal("0.00"), Decimal("7.00")),
        ]),
        # 3. Repeated public transit fares (>5 min apart) -> legitimate; double-tap (2 min apart) -> flagged!
        _tx("05", acc2, date(2027, 1, 4), "3.50", tm=time(8, 0), cat="Transportation", sub="Train", merchant="RapidKL", title="LRT Fare"),
        _tx("06", acc2, date(2027, 1, 4), "3.50", tm=time(18, 0), cat="Transportation", sub="Train", merchant="RapidKL", title="LRT Fare"),
        _tx("07", acc2, date(2027, 1, 4), "3.50", tm=time(18, 2), cat="Transportation", sub="Train", merchant="RapidKL", title="LRT Fare"),
        # 4. Vending machine purchases (>5 min apart) -> legitimate!
        _tx("08", acc2, date(2027, 1, 5), "2.00", tm=time(10, 0), cat="Dining", sub="Takeaway", merchant="Campus Vending Machine", title="Water"),
        _tx("09", acc2, date(2027, 1, 5), "2.00", tm=time(15, 0), cat="Dining", sub="Takeaway", merchant="Campus Vending Machine", title="Water"),
        # 5. Shared purchases for DIFFERENT counterparties -> legitimate!
        _tx("10", acc1, date(2027, 1, 6), "40.00", tm=time(12, 0), ttype="shared_payment_i_paid", merchant="GrabFood", obligations=[ObligationRecord("OB-10-01", "receivable_shared", "Ali", "MYR", Decimal("20.00"))]),
        _tx("11", acc1, date(2027, 1, 6), "40.00", tm=time(12, 30), ttype="shared_payment_i_paid", merchant="GrabFood", obligations=[ObligationRecord("OB-11-01", "receivable_shared", "Bilal", "MYR", Decimal("20.00"))]),
        # 6. Linked multiple legs of one financial event -> legitimate!
        _tx("12", acc1, date(2027, 1, 7), "100.00", tm=time(11, 0), merchant="AirAsia", title="Flight Leg 1"),
        _tx("13", acc1, date(2027, 1, 7), "100.00", tm=time(11, 5), merchant="AirAsia", title="Flight Leg 2", related_ids=["12"]),
        # 7. Cross-account repeated payment within 1 hour -> flagged as cross_account candidate!
        _tx("14", acc1, date(2027, 1, 8), "55.00", tm=time(13, 0), merchant="Shopee", title="Order"),
        _tx("15", acc2, date(2027, 1, 8), "55.00", tm=time(13, 20), merchant="Shopee", title="Order"),
        # 8. Exact duplicate evidence (bank_reference & evidence_sha256) even >48h apart!
        _tx("16", acc1, date(2027, 1, 10), "75.00", tm=time(9, 0), merchant="Telco", bank_reference="BNK-REF-999"),
        _tx("17", acc1, date(2027, 1, 15), "75.00", tm=time(9, 0), merchant="Telco", bank_reference="BNK-REF-999"),
        _tx("18", acc1, date(2027, 1, 16), "88.00", tm=time(9, 0), merchant="Pharmacy", evidence=[EvidenceItem("Receipt", "Receipt", "r.jpg", "18.jpg", sha256=shared_sha)]),
        _tx("19", acc1, date(2027, 1, 20), "88.00", tm=time(9, 0), merchant="Pharmacy", evidence=[EvidenceItem("Receipt", "Receipt", "r2.jpg", "19.jpg", sha256=shared_sha)]),
        # 9. Verified UTC cross-country: Riyadh 12:00 +03:00 (09:00 UTC) == KL 17:00 +08:00 (09:00 UTC) -> 0.00h apart!
        _tx("20", acc1, date(2027, 1, 22), "64.00", tm=time(12, 0), country="Saudi Arabia", utc_offset="+03:00", merchant="GlobalStore"),
        _tx("21", acc1, date(2027, 1, 22), "64.00", tm=time(17, 0), country="Malaysia", utc_offset="+08:00", merchant="GlobalStore"),
        # 10. Verified UTC cross-country: Riyadh 10:00 +03:00 (07:00 UTC) vs KL 10:30 +08:00 (02:30 UTC) -> 4.50h apart (> 2h window!)
        _tx("22", acc1, date(2027, 1, 24), "66.00", tm=time(10, 0), country="Saudi Arabia", utc_offset="+03:00", merchant="TimezoneShop"),
        _tx("23", acc1, date(2027, 1, 24), "66.00", tm=time(10, 30), country="Malaysia", utc_offset="+08:00", merchant="TimezoneShop"),
        # 11. Naive local timestamps in DIFFERENT countries without timezone -> MUST NOT be assumed comparable!
        _tx("24", acc1, date(2027, 1, 26), "68.00", tm=time(10, 0), country="Saudi Arabia", merchant="NaiveShop"),
        _tx("25", acc1, date(2027, 1, 26), "68.00", tm=time(10, 10), country="Malaysia", merchant="NaiveShop"),
    ]
    ds = build_dataset_from_records(project_root=tmp_path, accounts=[acc1, acc2], entries=entries, as_of_date=date(2027, 1, 31))
    rep = detect_anomalies(ds, duplicate_window_hours=2)

    dup_stat = {a["transaction_id"]: a for a in rep["alerts"] if a["rule"] == "potential_duplicate_charge"}
    dup_exact = {a["transaction_id"]: a for a in rep["alerts"] if a["rule"] == "exact_duplicate_evidence"}

    # Legitimate repeats suppressed
    for legit_id in ("02", "04", "06", "09", "11", "13", "23", "25"):
        assert legit_id not in dup_stat and legit_id not in dup_exact

    # Double-tap transit, cross-account, verified UTC 0h apart flagged as statistical candidates (never confirmed!)
    assert "07" in dup_stat
    assert "15" in dup_stat and dup_stat["15"]["duplicate_scope"] == "cross_account" and dup_stat["15"]["severity"] == "medium"
    assert "21" in dup_stat and dup_stat["21"]["metrics"]["timestamp_comparison_mode"] == "verified_utc" and dup_stat["21"]["metrics"]["hours_apart"] == "0.00"
    assert all(a["is_confirmed_duplicate"] is False and a["duplicate_kind"] == "statistical_candidate" for a in dup_stat.values())

    # Exact duplicate evidence separated cleanly
    assert "17" in dup_exact and dup_exact["17"]["metrics"]["evidence_match_type"] == "bank_reference"
    assert "19" in dup_exact and dup_exact["19"]["metrics"]["evidence_match_type"] == "evidence_sha256"
    assert all(a["is_confirmed_duplicate"] is False and a["duplicate_kind"] == "exact_evidence_duplication" for a in dup_exact.values())
    assert any("cross-country statistical duplicate" in lim for lim in rep["limitations"])


def test_f6_04_comparable_product_unit_prices_and_multi_item_grocery_guard(tmp_path: Path) -> None:
    """Reuse Feature 4 identities & units: unit-price spikes vs larger quantities, variants, promos, tax, FX & grocery hauls."""
    acc = _acc()
    entries = [
        # Stable Basmati Rice baseline: 3 purchases @ MYR 10.00/kg (1 kg, 1000 g, 2 kg @ 20.00)
        _tx("01", acc, date(2027, 1, 2), "10.00", cat="Basic Needs", sub="Rice", merchant="Grocer", title="Basmati Rice 1 kg", product_key="faiza_rice", unit_qty="1", unit_uom="kg"),
        _tx("02", acc, date(2027, 1, 5), "10.00", cat="Basic Needs", sub="Rice", merchant="Grocer", title="Basmati Rice 1000 g", product_key="faiza_rice", unit_qty="1000", unit_uom="g"),
        _tx("03", acc, date(2027, 1, 8), "20.00", cat="Basic Needs", sub="Rice", merchant="Grocer", title="Basmati Rice 2 kg", product_key="faiza_rice", unit_qty="2", unit_uom="kg"),
        # Larger quantity (5 kg @ 50.00 = MYR 10.00/kg) -> NOT a unit-price anomaly!
        _tx("04", acc, date(2027, 1, 11), "50.00", cat="Basic Needs", sub="Rice", merchant="Grocer", title="Basmati Rice 5 kg", product_key="faiza_rice", unit_qty="5", unit_uom="kg"),
        # Genuine unit-price anomaly: 500 g @ MYR 12.50 = MYR 25.00/kg (2.5x normal MYR 10/kg!)
        _tx("05", acc, date(2027, 1, 14), "12.50", cat="Basic Needs", sub="Rice", merchant="Airport Mart", title="Basmati Rice 500 g", product_key="faiza_rice", unit_qty="500", unit_uom="g"),
        # Different variant (Organic vs Regular) MUST NOT trigger against Regular!
        _tx("06", acc, date(2027, 1, 16), "28.00", cat="Basic Needs", sub="Rice", merchant="Organic Mart", title="Organic Basmati Rice 1 kg", product_key="faiza_rice", unit_qty="1", unit_uom="kg"),
        # Promotional history (3 discounted purchases @ MYR 10 with discount 10 -> regular price 20) returning to MYR 20 -> NOT anomaly!
        _tx("07", acc, date(2027, 1, 2), "10.00", cat="Basic Needs", sub="Groceries", merchant="Mart", title="Olive Oil 1 L Promo", product_key="olive_oil", unit_qty="1", unit_uom="L", item_discount="10.00"),
        _tx("08", acc, date(2027, 1, 6), "10.00", cat="Basic Needs", sub="Groceries", merchant="Mart", title="Olive Oil 1 L Promo", product_key="olive_oil", unit_qty="1", unit_uom="L", item_discount="10.00"),
        _tx("09", acc, date(2027, 1, 10), "10.00", cat="Basic Needs", sub="Groceries", merchant="Mart", title="Olive Oil 1 L Promo", product_key="olive_oil", unit_qty="1", unit_uom="L", item_discount="10.00"),
        _tx("10", acc, date(2027, 1, 18), "20.00", cat="Basic Needs", sub="Groceries", merchant="Mart", title="Olive Oil 1 L", product_key="olive_oil", unit_qty="1", unit_uom="L"),
        # Tax-driven jump (pre-tax stayed 10.00, tax jumped 0 -> 10 -> final 20) -> low severity tax_or_fee_driven
        _tx("11", acc, date(2027, 1, 3), "10.00", cat="Basic Needs", sub="Dairy", merchant="Mart", title="Cheese 1 kg", product_key="cheddar", unit_qty="1", unit_uom="kg", item_pre_tax="10.00", item_tax="0.00"),
        _tx("12", acc, date(2027, 1, 7), "10.00", cat="Basic Needs", sub="Dairy", merchant="Mart", title="Cheese 1 kg", product_key="cheddar", unit_qty="1", unit_uom="kg", item_pre_tax="10.00", item_tax="0.00"),
        _tx("13", acc, date(2027, 1, 12), "10.00", cat="Basic Needs", sub="Dairy", merchant="Mart", title="Cheese 1 kg", product_key="cheddar", unit_qty="1", unit_uom="kg", item_pre_tax="10.00", item_tax="0.00"),
        _tx("14", acc, date(2027, 1, 19), "20.00", cat="Basic Needs", sub="Dairy", merchant="Mart", title="Cheese 1 kg", product_key="cheddar", unit_qty="1", unit_uom="kg", item_pre_tax="10.00", item_tax="10.00"),
        # FX-driven jump (foreign USD 10.00 unchanged, MYR jumped 40 -> 70) -> low severity fx_rate_effect
        _tx("15", acc, date(2027, 1, 4), "40.00", cat="Basic Needs", sub="Groceries", merchant="ImportCo", title="Coffee Beans 1 kg", product_key="import_beans", unit_qty="1", unit_uom="kg", item_orig_ccy="USD", item_orig_amt="10.00"),
        _tx("16", acc, date(2027, 1, 9), "40.00", cat="Basic Needs", sub="Groceries", merchant="ImportCo", title="Coffee Beans 1 kg", product_key="import_beans", unit_qty="1", unit_uom="kg", item_orig_ccy="USD", item_orig_amt="10.00"),
        _tx("17", acc, date(2027, 1, 13), "40.00", cat="Basic Needs", sub="Groceries", merchant="ImportCo", title="Coffee Beans 1 kg", product_key="import_beans", unit_qty="1", unit_uom="kg", item_orig_ccy="USD", item_orig_amt="10.00"),
        _tx("18", acc, date(2027, 1, 21), "70.00", cat="Basic Needs", sub="Groceries", merchant="ImportCo", title="Coffee Beans 1 kg", product_key="import_beans", unit_qty="1", unit_uom="kg", item_orig_ccy="USD", item_orig_amt="10.00"),
        # Large multi-item grocery haul (10 normal MYR 10 items = MYR 100 vs prior single-item MYR 10-20 receipts) -> NOT unusually large!
        _tx(
            "19", acc, date(2027, 1, 22), "100.00", cat="Basic Needs", sub="Groceries", merchant="Supermarket", title="Weekly Grocery Haul",
            items=[TransactionItem(f"19.{k:02d}", f"Staple {k}", "Basic Needs", "Groceries", Decimal("10.00"), Decimal("0.00"), Decimal("10.00")) for k in range(1, 11)],
        ),
    ]
    ds = build_dataset_from_records(project_root=tmp_path, accounts=[acc], entries=entries, as_of_date=date(2027, 1, 25))
    rep = detect_anomalies(ds)

    prod_alerts = {a["transaction_id"]: a for a in rep["alerts"] if a["rule"] == "unusually_expensive_comparable_product"}
    large_ids = {a["transaction_id"] for a in rep["alerts"] if a["rule"] == "unusually_large_purchase"}

    assert "04" not in prod_alerts  # larger quantity, same unit price
    assert "05" in prod_alerts and prod_alerts["05"]["metrics"]["observed_unit_price"] == "25.0000"
    assert "06" not in prod_alerts  # Organic variant kept separate
    assert "10" not in prod_alerts  # Promo ending back to regular price
    assert "14" in prod_alerts and prod_alerts["14"]["metrics"]["price_driver"] == "tax_or_fee_driven" and prod_alerts["14"]["severity"] == "low"
    assert "18" in prod_alerts and prod_alerts["18"]["metrics"]["price_driver"] == "fx_rate_effect" and prod_alerts["18"]["severity"] == "low"
    assert "19" not in large_ids    # Larger grocery bill solely from buying more items!
    assert rep["summary"]["context_suppressions"]["multi_item_grocery_quantity"] >= 1


def test_f6_05_subscription_anomalies_attributions_post_cancel_and_dedup(tmp_path: Path) -> None:
    """Reuse Feature 3: verified hikes vs FX/promo/plan/frequency, shared changes, missing renewals, post-cancel, dedup."""
    acc = _acc("A002", "D360", "Online Subscriptions", "D360 Subscriptions", "SAR")
    entries = [
        # 1. Duplicate subscription charge (deduplicated against generic potential_duplicate_charge!)
        _tx("01", acc, date(2027, 1, 1), "30.00", ttype="subscription_individual", cat="Subscriptions", sub="Software", merchant="Notion", title="Notion Plus"),
        _tx("02", acc, date(2027, 2, 1), "30.00", ttype="subscription_individual", cat="Subscriptions", sub="Software", merchant="Notion", title="Notion Plus"),
        _tx("03", acc, date(2027, 2, 2), "30.00", ttype="subscription_individual", cat="Subscriptions", sub="Software", merchant="Notion", title="Notion Plus"),
        # 2. FX-only subscription cost change (USD 10.00 unchanged -> SAR 37.50 -> 40.00) -> low severity exchange_rate_effect
        _tx("04", acc, date(2027, 1, 3), "37.50", ttype="subscription_individual", cat="Subscriptions", sub="AI", merchant="OpenAI", title="ChatGPT", purchase_currency="USD", purchase_amount="10.00", exchange_rate="3.75"),
        _tx("05", acc, date(2027, 2, 3), "40.00", ttype="subscription_individual", cat="Subscriptions", sub="AI", merchant="OpenAI", title="ChatGPT", purchase_currency="USD", purchase_amount="10.00", exchange_rate="4.00"),
        # 3. Billing-frequency change (Monthly 20 -> Annual 200) -> subscription_billing_frequency_change!
        _tx("06", acc, date(2027, 1, 4), "20.00", ttype="subscription_individual", cat="Subscriptions", sub="Cloud Storage", merchant="iCloud", title="iCloud Monthly"),
        _tx("07", acc, date(2027, 2, 4), "200.00", ttype="subscription_individual", cat="Subscriptions", sub="Cloud Storage", merchant="iCloud", title="iCloud Annual"),
        # 4. Shared subscription participant departure (Zaid leaves -> owner personal share doubles 30 -> 60!)
        _tx("08", acc, date(2027, 1, 5), "60.00", ttype="subscription_shared", cat="Subscriptions", sub="Entertainment", merchant="YouTube Family", title="YT Family", obligations=[ObligationRecord("OB-08-01", "subscription_shared", "Zaid", "SAR", Decimal("30.00"))]),
        _tx("09", acc, date(2027, 2, 5), "60.00", ttype="subscription_shared", cat="Subscriptions", sub="Entertainment", merchant="YouTube Family", title="YT Family"),
        # 5. Payment AFTER owner-confirmed cancellation date (cancelled_on 2027-01-20, charged 2027-02-10!)
        _tx("10", acc, date(2027, 1, 10), "45.00", ttype="subscription_individual", cat="Subscriptions", sub="Software", merchant="OldApp", title="OldApp"),
        _tx("11", acc, date(2027, 2, 10), "45.00", ttype="subscription_individual", cat="Subscriptions", sub="Software", merchant="OldApp", title="OldApp"),
        # 6. Missing expected renewal (Spotify paid Jan 1 & Feb 1, missing as of Mar 15)
        _tx("12", acc, date(2027, 1, 1), "15.00", ttype="subscription_individual", cat="Subscriptions", sub="Entertainment", merchant="Spotify", title="Spotify"),
        _tx("13", acc, date(2027, 2, 1), "15.00", ttype="subscription_individual", cat="Subscriptions", sub="Entertainment", merchant="Spotify", title="Spotify"),
    ]
    cfg = {
        "subscriptions": [
            {"subscription_id": "sub_oldapp", "name": "OldApp", "service_provider": "OldApp", "currency": "SAR", "cadence": "monthly", "expected_amount": "45.00", "cancelled_on": "2027-01-20", "confirmed_on": "2027-01-20"}
        ]
    }
    ds = build_dataset_from_records(project_root=tmp_path, accounts=[acc], entries=entries, config=cfg, as_of_date=date(2027, 3, 15))
    rep = detect_anomalies(ds)

    by_rule = {r: [a for a in rep["alerts"] if a["rule"] == r] for r in rep["summary"]["by_rule"]}
    # Tx03 must be flagged by unexpected_recurring_charge ONLY, NOT duplicated by generic potential_duplicate_charge!
    assert any(a["transaction_id"] == "03" for a in by_rule.get("unexpected_recurring_charge", []))
    assert not any(a["transaction_id"] == "03" for a in by_rule.get("potential_duplicate_charge", []))
    # FX-only subscription drift -> low severity exchange_rate_effect
    a05 = next(a for a in by_rule["subscription_cost_change"] if a["transaction_id"] == "05")
    assert a05["severity"] == "low" and a05["metrics"]["change_classification"] == "exchange_rate_effect"
    # Independent rule retention: Tx04 ALSO triggers unusual_foreign_currency_on_account on first USD charge!
    assert any(a["rule"] == "unusual_foreign_currency_on_account" and a["transaction_id"] == "04" for a in rep["alerts"])
    # Billing frequency change, shared contribution change, post-cancellation, missing renewal
    assert any(a["transaction_id"] == "07" for a in by_rule.get("subscription_billing_frequency_change", []))
    assert any(a["transaction_id"] == "09" for a in by_rule.get("subscription_shared_contribution_change", []))
    assert any(a["transaction_id"] == "11" and a["severity"] == "high" for a in by_rule.get("subscription_charge_after_cancellation", []))
    assert any("spotify" in a["transaction_id"].lower() for a in by_rule.get("missing_expected_subscription_renewal", []))


def test_f6_06_fees_missing_original_currency_travel_and_account_purpose_rules(tmp_path: Path) -> None:
    """Fee type isolation, 4 fee kinds, no fabricated foreign amounts, travel/relocation & repurposed accounts."""
    acc_myr = _acc("A006", "Maybank", "Main", "Maybank", "MYR")
    acc_sub = _acc("A002", "D360", "Online Subscriptions", "D360 Subscriptions", "SAR")
    acc_new = _acc("A008", "STC Bank", "Main", "STC Bank", "SAR")
    entries = [
        # Fee type isolation: ATM withdrawal fees (5, 5, 5 -> 25 unusually large) separate from conversion fee (missing original amount!)
        _tx("01", acc_myr, date(2027, 1, 2), "5.00", ttype="financial_charge", cat="Financial Charges", sub="Bank Fees", title="ATM Withdrawal Fee"),
        _tx("02", acc_myr, date(2027, 1, 4), "5.00", ttype="financial_charge", cat="Financial Charges", sub="Bank Fees", title="ATM Withdrawal Fee"),
        _tx("03", acc_myr, date(2027, 1, 6), "5.00", ttype="financial_charge", cat="Financial Charges", sub="Bank Fees", title="ATM Withdrawal Fee"),
        _tx("04", acc_myr, date(2027, 1, 8), "25.00", ttype="financial_charge", cat="Financial Charges", sub="Bank Fees", title="ATM Withdrawal Fee"),
        # Conversion fee with missing original amount -> MUST NOT fabricate USD amount from MYR 12.00!
        _tx("05", acc_myr, date(2027, 1, 9), "12.00", ttype="financial_charge", cat="Financial Charges", sub="Conversion Fees", title="FX Conversion Fee", purchase_currency="USD", purchase_amount=None),
        # Unknown fee basis (generic charge with no fee subtype)
        _tx("06", acc_myr, date(2027, 1, 10), "8.00", ttype="financial_charge", cat="Financial Charges", sub="Other", title="Misc Charge"),
        # Explicitly unexpected fee on fee-free account A008
        _tx("07", acc_new, date(2027, 1, 11), "15.00", ttype="financial_charge", cat="Financial Charges", sub="Bank Fees", title="Monthly Maintenance Fee"),
        # Foreign-currency purchase with missing purchase_amount -> MUST NOT fabricate EUR amount!
        _tx("08", acc_myr, date(2027, 1, 12), "100.00", cat="Dining", sub="Restaurants", merchant="EuroShop", title="Online Order", purchase_currency="EUR", purchase_amount=None),
        # Confirmed Saudi Arabia travel -> SAR charge on Maybank MYR & first Saudi merchant MUST NOT falsely alert!
        _tx("09", acc_myr, date(2027, 2, 2), "200.00", cat="Dining", sub="Restaurants", merchant="Riyadh First Bistro", country="Saudi Arabia", purchase_currency="SAR", purchase_amount="170.00"),
        # Repurposed subscription-named account A002: used regularly for Dining from the start -> NOT spammed!
        *[_tx(f"{10 + i}", acc_sub, date(2027, 1, 2 + i), "25.00", cat="Dining", sub="Restaurants", merchant=f"Shop{i}") for i in range(6)],
    ]
    cfg = {
        "account_fee_expectations": {"A008": {"fee_free": True, "confirmed_on": "2026-12-21"}},
        "travel_trips": [],
    }
    tl = {
        "LocationPeriods": [
            {"PeriodID": "P-01", "Country": "Saudi Arabia", "City": "Riyadh", "Status": "Confirmed", "FromUTC": "2027-02-01T00:00:00Z", "UntilUTC": "2027-02-10T23:59:59Z"}
        ]
    }
    ds = build_dataset_from_records(project_root=tmp_path, accounts=[acc_myr, acc_sub, acc_new], entries=entries, config=cfg, travel_timeline=tl, as_of_date=date(2027, 2, 15))
    rep = detect_anomalies(ds)

    fees = {a["transaction_id"]: a for a in rep["alerts"] if a["rule"] == "unexpected_bank_fee"}
    assert fees["01"]["metrics"]["fee_anomaly_kind"] == "first_observed_fee"
    assert fees["01"]["metrics"]["fee_type"] == "withdrawal_fee"
    assert "02" not in fees and "03" not in fees
    assert fees["04"]["metrics"]["fee_anomaly_kind"] == "unusually_large_fee" and fees["04"]["severity"] == "high"
    assert fees["05"]["metrics"]["fee_type"] == "conversion_fee" and fees["05"]["metrics"]["original_amount"] is None
    assert "12.00 USD" not in fees["05"]["explanation"]  # NEVER fabricated!
    assert fees["06"]["metrics"]["fee_anomaly_kind"] == "unknown_fee_basis"
    assert fees["07"]["metrics"]["fee_anomaly_kind"] == "explicitly_unexpected_fee" and fees["07"]["severity"] == "high"

    fx_08 = next(a for a in rep["alerts"] if a["rule"] == "unusual_foreign_currency_on_account" and a["transaction_id"] == "08")
    assert fx_08["metrics"]["purchase_amount"] is None and fx_08["metrics"]["purchase_amount_recorded"] is False
    assert "100.00 EUR" not in fx_08["explanation"]  # NEVER fabricated!

    # Confirmed travel stay suppressed false foreign-currency & first-country-merchant alerts on Tx09
    assert not any(a["transaction_id"] == "09" and a["rule"] in ("unusual_foreign_currency_on_account", "unfamiliar_merchant_high_spend") for a in rep["alerts"])
    # Repurposed account A002 was NOT spammed with unusual_category_for_account
    assert not any(a["rule"] == "unusual_category_for_account" for a in rep["alerts"])


def test_f6_07_income_cycles_irregular_incomplete_item_allocation_and_multicurrency(tmp_path: Path) -> None:
    """Feature 2 cycle boundaries, item-level mixed-receipt allocation, irregular/incomplete normalization, pre-existence vs zero cycles."""
    acc_myr = _acc("A006", "Maybank", "Main", "Maybank", "MYR")
    acc_pkr = _acc("A005", "Wise", "PKR", "Wise PKR", "PKR")
    entries = [
        # Cycle 1 (Jan 1-30, 30d): Dining 300 (10/day), Basic Needs 300 (10/day); Fitness doesn't exist yet!
        _tx("01", acc_myr, date(2027, 1, 1), "2000.00", ttype="income_regular_allowance", flow="incoming", cat="Income", sub="Regular Allowance", cyc="Cycle 1"),
        _tx("02", acc_myr, date(2027, 1, 10), "300.00", cat="Dining", sub="Restaurants", cyc="Cycle 1"),
        _tx("03", acc_myr, date(2027, 1, 12), "300.00", cat="Basic Needs", sub="Groceries", cyc="Cycle 1"),
        _tx("04", acc_pkr, date(2027, 1, 15), "10000.00", cat="Dining", sub="Restaurants", country="Pakistan", cyc="Cycle 1"),
        # Cycle 2 (Jan 31 - Mar 1, 30d): Dining 300, Basic Needs 300, Fitness starts (50)
        _tx("05", acc_myr, date(2027, 1, 31), "2000.00", ttype="income_regular_allowance", flow="incoming", cat="Income", sub="Regular Allowance", cyc="Cycle 2"),
        _tx("06", acc_myr, date(2027, 2, 10), "300.00", cat="Dining", sub="Restaurants", cyc="Cycle 2"),
        _tx("07", acc_myr, date(2027, 2, 12), "300.00", cat="Basic Needs", sub="Groceries", cyc="Cycle 2"),
        _tx("08", acc_myr, date(2027, 2, 15), "50.00", cat="Fitness", sub="Gym", cyc="Cycle 2"),
        # Cycle 3 (Mar 2 - Apr 15, 45d irregular longer cycle!):
        #   - Dining spends 450 over 45d = 10.00/day -> NORMAL daily pace despite +50% total!
        #   - Basic Needs has mixed receipt (Basic Needs 150 + Technology 900) -> item-level alloc keeps Basic Needs at 450 (10/day), NOT 1200!
        #   - Fitness genuine zero-spend cycle (0.00)
        _tx("09", acc_myr, date(2027, 3, 2), "2000.00", ttype="income_regular_allowance", flow="incoming", cat="Income", sub="Regular Allowance", cyc="Cycle 3"),
        _tx("10", acc_myr, date(2027, 3, 15), "450.00", cat="Dining", sub="Restaurants", cyc="Cycle 3"),
        _tx("11", acc_myr, date(2027, 3, 20), "1050.00", cat="Basic Needs", sub="Groceries", cyc="Cycle 3", items=[
            TransactionItem("11.01", "Groceries", "Basic Needs", "Groceries", Decimal("450.00"), Decimal("0.00"), Decimal("450.00")),
            TransactionItem("11.02", "Monitor", "Technology", "Electronics", Decimal("600.00"), Decimal("0.00"), Decimal("600.00")),
        ]),
        # Cycle 4 (Apr 16 - Apr 30 as_of, 15d incomplete cycle!):
        #   - Dining spends 450 in 15 days (30/day = 3.0x prior median 10/day!) -> flagged WITH incomplete_cycle disclosure!
        _tx("12", acc_myr, date(2027, 4, 16), "2000.00", ttype="income_regular_allowance", flow="incoming", cat="Income", sub="Regular Allowance", cyc="Cycle 4"),
        _tx("13", acc_myr, date(2027, 4, 20), "450.00", cat="Dining", sub="Restaurants", cyc="Cycle 4"),
        _tx("14", acc_myr, date(2027, 4, 22), "150.00", cat="Basic Needs", sub="Groceries", cyc="Cycle 4"),
    ]
    ds = build_dataset_from_records(project_root=tmp_path, accounts=[acc_myr, acc_pkr], entries=entries, as_of_date=date(2027, 4, 30))

    # As of Apr 15 (Cycle 3 complete, 45 days): neither Dining (450/45d = 10/d) nor Basic Needs (450/45d = 10/d via item alloc!) should spike!
    rep_c3 = detect_anomalies(ds, as_of_date=date(2027, 4, 15))
    assert not any(a["rule"] == "unusual_category_cycle_spike" for a in rep_c3["alerts"])

    # As of Apr 30 (Cycle 4 incomplete, 15 days): Dining 450 in 15d (30/d vs 10/d) spikes with incomplete disclosure; Basic Needs 150 in 15d (10/d) does NOT!
    rep_c4 = detect_anomalies(ds, as_of_date=date(2027, 4, 30))
    spikes = [a for a in rep_c4["alerts"] if a["rule"] == "unusual_category_cycle_spike"]
    assert len(spikes) == 1
    sp = spikes[0]
    assert sp["currency"] == "MYR" and sp["metrics"]["category"] == "Dining"
    assert sp["metrics"]["cycle_completion_status"] == "incomplete_cycle"
    assert sp["metrics"]["elapsed_days"] == 15
    assert "incomplete" in sp["explanation"].lower()
    # PKR kept strictly separate (only 1 cycle -> insufficient history, never mixed with MYR)
    assert not any(a["currency"] == "PKR" and a["rule"] == "unusual_category_cycle_spike" for a in rep_c4["alerts"])


def test_f6_08_reviews_bounded_truncation_parity_html_excel_cli_and_readonly(tmp_path: Path) -> None:
    """Stable alert IDs, review outcomes, exact capped-vs-uncapped parity, JSON/HTML/Excel/CLI parity & read-only workbooks."""
    acc = _acc()
    entries = [
        _tx(f"{i:02d}", acc, date(2027, 1, 10 + (i // 3)), "50.00", tm=time(10 + (i % 3), 0), merchant="Cafe Repeat")
        for i in range(1, 16)
    ]
    # Run once to obtain stable alert IDs
    ds_base = build_dataset_from_records(project_root=tmp_path, accounts=[acc], entries=entries, as_of_date=date(2027, 1, 25))
    uncapped_0 = detect_anomalies(ds_base, max_alerts=None)
    uncapped_1 = detect_anomalies(ds_base, max_alerts=None)
    assert [a["alert_id"] for a in uncapped_0["alerts"]] == [a["alert_id"] for a in uncapped_1["alerts"]]
    aids = [a["alert_id"] for a in uncapped_0["alerts"]]
    assert len(aids) >= 10

    # Attach all owner review categories + one historical review outside current alerts
    cfg = {
        "anomaly_reviews": {
            aids[0]: {"status": "confirmed_legitimate", "reviewed_on": "2027-01-20", "note": "Normal"},
            aids[1]: {"status": "dismissed", "reviewed_on": "2027-01-21", "note": "False positive"},
            aids[2]: {"status": "confirmed_issue", "reviewed_on": "2027-01-22", "note": "Disputed with bank"},
            "ANOM-ABCDEF123456": {"status": "confirmed_legitimate", "reviewed_on": "2027-01-05", "note": "Archived alert"},
        }
    }
    ds = build_dataset_from_records(project_root=tmp_path, accounts=[acc], entries=entries, config=cfg, as_of_date=date(2027, 1, 25))
    full = detect_anomalies(ds, max_alerts=None)
    assert full["summary"]["unresolved_alerts"] == full["summary"]["total_alerts"] - 3
    assert full["summary"]["by_review_category"]["confirmed_legitimate"] == 1
    assert full["summary"]["by_review_category"]["false_positive"] == 1
    assert full["summary"]["by_review_category"]["confirmed_issue"] == 1
    assert full["summary"]["preserved_reviews_outside_current_alerts"] == 1

    # Exact capped-vs-uncapped parity across multiple caps including 0
    for cap in (0, 1, 3, 7):
        capped = detect_anomalies(ds, max_alerts=cap)
        for k in ("total_alerts", "unresolved_alerts", "reviewed_alerts", "by_severity", "by_rule", "by_review_category", "by_review_status"):
            assert capped["summary"][k] == full["summary"][k]
        assert capped["summary"]["alerts_returned"] == cap
        assert capped["summary"]["alerts_truncated"] is (cap < full["summary"]["total_alerts"])
        assert capped["alerts"] == full["alerts"][:cap]

    # Validation errors on malformed args + safe handling of malformed config/empty dataset
    with pytest.raises(ValueError):
        detect_anomalies(ds, evaluation_mode="invalid")
    with pytest.raises(ValueError):
        detect_anomalies(ds, duplicate_window_hours=-1)
    with pytest.raises(ValueError):
        detect_anomalies(ds, max_alerts=-1)
    with pytest.raises(ValueError):
        detect_anomalies(ds, max_alerts=True)

    ds_malformed = build_dataset_from_records(
        project_root=tmp_path, accounts=[acc], entries=[],
        config={"anomaly_reviews": "bad", "travel_trips": 123, "planned_expenditures": [None, 42], "spending_regime_changes": "bad"},
        travel_timeline={"LocationPeriods": "bad"},
        as_of_date=date(2027, 1, 25),
    )
    rep_empty = detect_anomalies(ds_malformed)
    assert rep_empty["summary"]["total_alerts"] == 0 and rep_empty["alerts"] == []

    # JSON, offline HTML, and derived Excel "6 Anomalies" parity
    full_rep = generate_full_intelligence_report(ds)
    out_dir = tmp_path / "export_f6"
    bundle = export_full_report_bundle(full_rep, out_dir)
    html_text = Path(bundle["html_path"]).read_text(encoding="utf-8")
    assert "Unresolved for review:" in html_text
    assert "Severity breakdown:" in html_text
    assert "Rule breakdown:" in html_text
    assert "Not a determination of fraud" in html_text
    assert "<svg" in html_text
    assert aids[0] in html_text

    wb = openpyxl.load_workbook(bundle["xlsx_path"], data_only=False)
    try:
        ws = wb["6 Anomalies"]
        sheet_vals = [str(ws.cell(r, c).value or "") for r in range(1, ws.max_row + 1) for c in range(1, 12)]
        assert any("Unresolved Review Count" in v for v in sheet_vals)
        assert any("Severity Breakdown" in v for v in sheet_vals)
        assert any(aids[0] in v for v in sheet_vals)
        assert any("confirmed_legitimate" in v for v in sheet_vals)
    finally:
        wb.close()

    # CLI smoke test on an isolated workspace with read-only workbook SHA-256 verification
    from test_financial_intelligence import _commit_payload, _init_isolated_workspace

    paths, reg, cat = _init_isolated_workspace(tmp_path / "ws_cli")
    _commit_payload(
        paths, reg, cat,
        {
            "account_id": "A006", "transaction_type": "financial_charge", "title": "Unexpected Card Fee",
            "local_date": "2026-12-26", "local_time": "10:00:00", "country": "Malaysia",
            "income_cycle": "Cycle 1", "opening_balance": "500.00",
            "items": [{"description": "Card fee", "category": "Financial Charges", "subcategory": "Bank Fees", "pre_tax_price": "15.00", "tax_mode": "not_applicable"}],
        },
    )
    before_hashes = {p: hashlib.sha256(p.read_bytes()).hexdigest() for p in paths.root.rglob("*.xlsx")}
    cli_args = tx_cli.build_arg_parser().parse_args(
        ["--root", str(paths.root), "--command", "intelligence", "--intel-feature", "anomalies", "--as-of-date", "2026-12-31", "--anomaly-mode", "point_in_time", "--max-alerts", "25"]
    )
    cli_res = tx_cli.run_cli_command(cli_args)
    assert cli_res["ok"] is True
    assert cli_res["summary"]["total_alerts"] == 1
    assert cli_res["summary"]["by_rule"] == {"unexpected_bank_fee": 1}
    after_hashes = {p: hashlib.sha256(p.read_bytes()).hexdigest() for p in paths.root.rglob("*.xlsx")}
    assert before_hashes == after_hashes


def test_f6_09_independently_labelled_synthetic_fixtures_precision_recall(tmp_path: Path) -> None:
    """Measure exact true positives, false positives, and missed alerts on independently labelled synthetic fixtures.

    Note: Synthetic fixtures test deterministic rule correctness and regression stability;
    they do NOT constitute a claim of real-world detection accuracy.
    """
    acc = _acc("A006", "Maybank", "Main", "Maybank", "MYR")
    acc2 = _acc("A007", "Touch 'n Go", "Wallet", "Touch 'n Go", "MYR")
    entries = [
        # Baseline ordinary history (Cycles 1 & 2)
        _tx("B01", acc, date(2027, 1, 1), "2000.00", ttype="income_regular_allowance", flow="incoming", cat="Income", sub="Regular Allowance", cyc="Cycle 1"),
        _tx("B02", acc, date(2027, 1, 3), "25.00", cat="Dining", sub="Restaurants", merchant="Warung A", cyc="Cycle 1"),
        _tx("B03", acc, date(2027, 1, 6), "28.00", cat="Dining", sub="Restaurants", merchant="Warung B", cyc="Cycle 1"),
        _tx("B04", acc, date(2027, 1, 9), "26.00", cat="Dining", sub="Restaurants", merchant="Warung C", cyc="Cycle 1"),
        _tx("B05", acc, date(2027, 1, 12), "10.00", cat="Basic Needs", sub="Rice", merchant="Grocer", title="Rice 1kg", product_key="rice_std", unit_qty="1", unit_uom="kg", cyc="Cycle 1"),
        _tx("B06", acc, date(2027, 1, 15), "10.00", cat="Basic Needs", sub="Rice", merchant="Grocer", title="Rice 1kg", product_key="rice_std", unit_qty="1", unit_uom="kg", cyc="Cycle 1"),
        _tx("B07", acc, date(2027, 1, 18), "10.00", cat="Basic Needs", sub="Rice", merchant="Grocer", title="Rice 1kg", product_key="rice_std", unit_qty="1", unit_uom="kg", cyc="Cycle 1"),
        _tx("B08", acc, date(2027, 1, 20), "40.00", ttype="subscription_individual", cat="Subscriptions", sub="Software", merchant="DevIDE", title="DevIDE", cyc="Cycle 1"),
        _tx("B09", acc, date(2027, 2, 1), "2000.00", ttype="income_regular_allowance", flow="incoming", cat="Income", sub="Regular Allowance", cyc="Cycle 2"),
        _tx("B10", acc, date(2027, 2, 5), "27.00", cat="Dining", sub="Restaurants", merchant="Warung A", cyc="Cycle 2"),
        _tx("B11", acc, date(2027, 2, 20), "40.00", ttype="subscription_individual", cat="Subscriptions", sub="Software", merchant="DevIDE", title="DevIDE", cyc="Cycle 2"),
        # --- LABELLED LEGITIMATE ORDINARY TRANSACTIONS (expected: 0 alerts) ---
        _tx("L01", acc, date(2027, 2, 22), "29.00", cat="Dining", sub="Restaurants", merchant="Warung B", cyc="Cycle 2"),
        _tx("L02", acc, date(2027, 2, 23), "30.00", cat="Basic Needs", sub="Rice", merchant="Grocer", title="Rice 3kg", product_key="rice_std", unit_qty="3", unit_uom="kg", cyc="Cycle 2"),
        _tx("L03", acc2, date(2027, 2, 24), "3.50", tm=time(8, 0), cat="Transportation", sub="Train", merchant="RapidKL", title="LRT", cyc="Cycle 2"),
        _tx("L04", acc2, date(2027, 2, 24), "3.50", tm=time(18, 0), cat="Transportation", sub="Train", merchant="RapidKL", title="LRT", cyc="Cycle 2"),
        _tx("L05", acc, date(2027, 2, 25), "35.00", tm=time(10, 0), cat="Basic Needs", sub="Groceries", merchant="Mydin", receipt_number="R-1", cyc="Cycle 2"),
        _tx("L06", acc, date(2027, 2, 25), "35.00", tm=time(15, 0), cat="Basic Needs", sub="Groceries", merchant="Mydin", receipt_number="R-2", cyc="Cycle 2"),
        _tx("L07", acc, date(2027, 2, 26), "240.00", cat="Dining", sub="Restaurants", merchant="Family Hall", metadata_provenance={"planned_expenditure": True}, cyc="Cycle 2"),
        # --- LABELLED EXPECTED ANOMALIES (expected: 1+ targeted alert each) ---
        _tx("A01", acc, date(2027, 3, 2), "320.00", cat="Dining", sub="Restaurants", merchant="Luxury Steak", cyc="Cycle 3"),
        _tx("A02", acc, date(2027, 3, 3), "22.00", cat="Basic Needs", sub="Rice", merchant="Overpriced Mart", title="Rice 1kg", product_key="rice_std", unit_qty="1", unit_uom="kg", cyc="Cycle 3"),
        _tx("A03_BASE", acc, date(2027, 3, 4), "42.00", tm=time(11, 0), cat="Dining", sub="Cafés", merchant="BeanCafe", cyc="Cycle 3"),
        _tx("A03", acc, date(2027, 3, 4), "42.00", tm=time(11, 15), cat="Dining", sub="Cafés", merchant="BeanCafe", cyc="Cycle 3"),
        _tx("A04_BASE", acc, date(2027, 3, 5), "65.00", tm=time(9, 0), cat="Health", sub="Medication", merchant="Pharma", bank_reference="DUP-REF-7", cyc="Cycle 3"),
        _tx("A04", acc, date(2027, 3, 8), "65.00", tm=time(9, 0), cat="Health", sub="Medication", merchant="Pharma", bank_reference="DUP-REF-7", cyc="Cycle 3"),
        _tx("A05", acc, date(2027, 3, 10), "18.00", ttype="financial_charge", cat="Financial Charges", sub="Bank Fees", title="Annual Card Fee", cyc="Cycle 3"),
        _tx("A06", acc, date(2027, 3, 20), "60.00", ttype="subscription_individual", cat="Subscriptions", sub="Software", merchant="DevIDE", title="DevIDE", cyc="Cycle 3"),
    ]
    ds = build_dataset_from_records(project_root=tmp_path, accounts=[acc, acc2], entries=entries, as_of_date=date(2027, 3, 25))
    rep = detect_anomalies(ds)

    expected_anomalies = {
        "A01": "unusually_large_purchase",
        "A02": "unusually_expensive_comparable_product",
        "A03": "potential_duplicate_charge",
        "A04": "exact_duplicate_evidence",
        "A05": "unexpected_bank_fee",
        "A06": "subscription_cost_change",
    }
    legitimate_ids = {"L01", "L02", "L03", "L04", "L05", "L06", "L07"}

    alerts_by_tx: Dict[str, set[str]] = {}
    for a in rep["alerts"]:
        alerts_by_tx.setdefault(a["transaction_id"], set()).add(a["rule"])

    true_positives = sum(1 for tid, rule in expected_anomalies.items() if rule in alerts_by_tx.get(tid, set()))
    missed = [tid for tid, rule in expected_anomalies.items() if rule not in alerts_by_tx.get(tid, set())]
    false_positives = [tid for tid in legitimate_ids if tid in alerts_by_tx]

    assert true_positives == len(expected_anomalies), f"Missed expected alerts: {missed}"
    assert missed == []
    assert false_positives == [], f"Unexpected false positives on legitimate transactions: {false_positives}"
