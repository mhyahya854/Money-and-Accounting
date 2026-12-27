"""Focused Feature 7 (Travel Expenditure Analysis) regression test suite.

Covers all requirements from Sections 3–13 using strictly isolated synthetic fixtures:
- Verified vs inferred travel periods, open-ended stays, canonical start date clipping, reversed/invalid ranges.
- Physical country & time-zone accuracy, Maybank MYR-in-Saudi-Arabia midnight crossings, owner country aliases.
- International Date Line (IDL) eastward crossings, multi-country same-day transitions, and transit transactions.
- Duplicate trip IDs and overlapping period detection (never arbitrarily assigning to the first matching trip).
- Unknown locations, bounded drilldown truncation disclosures, and filter-independent trip identities.
- Strict historical as-of-date isolation across transactions, refunds, periods, links, aliases, and FX rates.
- Feature 1 canonical spending parity: shared payments, friend-paid, treats, gifts, deposits, transfers, cash,
  loans, advances, fees, linked/unlinked refunds, and cross-country refunds/reimbursements.
- Prepaid external travel attribution (e.g. flight bought in Malaysia for future Bulgaria trip) with zero guessing
  and zero double-counting.
- Verified stay daily denominators vs transaction-active-day denominators and arrival/departure/partial limitations.
- Multi-currency strict isolation and Feature 4 validated FX conversion rejecting invalid/future/missing rates.
- JSON, standalone offline HTML/SVG, derived Excel `7 Travel` native chart parity, CLI flags, Feature 4/6/8
  integration hooks, malformed config resilience, and read-only canonical workbook SHA-256 verification.
"""

from __future__ import annotations

import ast
import hashlib
import json
import subprocess
import sys
from datetime import date, time
from decimal import Decimal
from pathlib import Path
from typing import Dict, List, Optional

import openpyxl
import pytest

SCRIPTS_DIR = Path(__file__).resolve().parents[1]
if str(SCRIPTS_DIR) not in sys.path:
    sys.path.insert(0, str(SCRIPTS_DIR))

from accounting_core.intelligence import (
    TxEntry,
    analyze_personal_inflation,
    analyze_spending,
    analyze_travel_expenditure,
    build_dataset_from_records,
    detect_anomalies,
    export_full_report_bundle,
    generate_full_intelligence_report,
    load_intelligence_dataset,
)
from accounting_core.intelligence.fava_primitives import InvalidDateRangeError
from accounting_core.models import (
    AccountRecord,
    ObligationRecord,
    TransactionItem,
    TransactionRecord,
)
from accounting_core.travel import lookup_travel_location_verified
from test_financial_intelligence import _commit_payload, _init_isolated_workspace


def _acc(acc_id: str, inst: str, name: str, ccy: str, acct_type: str = "Bank") -> AccountRecord:
    return AccountRecord(
        account_id=acc_id,
        institution=inst,
        account_name=name,
        display_name=f"{inst} {name}".strip(),
        currency=ccy,
        account_type=acct_type,
        status="Active",
        date_added="2026-12-21",
        relative_folder=f"Accounts/{inst}/{name}".rstrip("/"),
    )


def _mk_tx(
    tx_id: str,
    acc: AccountRecord,
    d: date,
    t: time,
    country: str,
    amt: str,
    *,
    tx_type: str = "purchase",
    category: str = "Dining",
    subcategory: str = "Restaurants",
    title: str = "Expense",
    income_cycle: str = "Cycle 2027-01",
    local_timezone: Optional[str] = None,
    utc_offset: Optional[str] = None,
    bank_timestamp: Optional[str] = None,
    bank_timezone: Optional[str] = None,
    purchase_currency: Optional[str] = None,
    purchase_amount: Optional[str] = None,
    items: Optional[List[TransactionItem]] = None,
    obligations: Optional[List[ObligationRecord]] = None,
    related_tx_ids: Optional[List[str]] = None,
    flow_direction: str = "",
    metadata_provenance: Optional[Dict[str, str]] = None,
) -> TxEntry:
    dec_amt = Decimal(amt)
    tx_items = items if items is not None else [
        TransactionItem(
            description=title,
            category=category,
            subcategory=subcategory,
            pre_tax_price=dec_amt,
            tax_amount=Decimal("0.00"),
            tax_mode="exempt",
            final_price=dec_amt,
        )
    ]
    tx = TransactionRecord(
        transaction_id=tx_id,
        account_id=acc.account_id,
        account_display_name=acc.display_name,
        currency=acc.currency,
        transaction_type=tx_type,
        title=title,
        summary_description=title,
        primary_category=category,
        primary_subcategory=subcategory,
        local_date=d,
        local_time=t,
        country=country,
        income_cycle=income_cycle,
        items=tx_items,
        verified_total=dec_amt,
        balance_before=Decimal("5000.00"),
        balance_after=Decimal("5000.00") - dec_amt,
        local_timezone=local_timezone,
        utc_offset=utc_offset,
        bank_timestamp=bank_timestamp,
        bank_timezone=bank_timezone,
        purchase_currency=purchase_currency,
        purchase_amount=Decimal(purchase_amount) if purchase_amount else None,
        related_transaction_ids=list(related_tx_ids or []),
        obligations=list(obligations or []),
        flow_direction=flow_direction,
        metadata_provenance=dict(metadata_provenance or {}),
    )
    return TxEntry(tx=tx, account=acc, year=d.year, workbook_rel=f"{acc.relative_folder}/{d.year}/{d.year}.xlsx")


# =============================================================================
# 1. Verified vs Inferred Periods, Reversed Ranges, Canonical Cutoff & Aliases
# =============================================================================


def test_f7_01_verified_vs_inferred_periods_aliases_and_invalid_ranges(tmp_path: Path) -> None:
    acc_myr = _acc("A006", "Maybank", "Main", "MYR")
    acc_sar = _acc("A001", "D360", "Daily", "SAR")

    entries = [
        # Pre-canonical historical tx (< 2026-12-21) must stay excluded
        _mk_tx("01", acc_myr, date(2026, 12, 15), time(12, 0), "Malaysia", "999.00", income_cycle="Historical"),
        # Confirmed stay in Saudi Arabia using owner-confirmed alias "KSA"
        _mk_tx("02", acc_myr, date(2027, 1, 5), time(23, 30), "KSA", "120.00",
               local_timezone="Asia/Riyadh", utc_offset="+03:00",
               bank_timestamp="2027-01-06T04:30:00+08:00", bank_timezone="Asia/Kuala_Lumpur",
               purchase_currency="SAR", purchase_amount="100.00", title="Maybank in Riyadh"),
        # Second purchase in Saudi Arabia (canonical name)
        _mk_tx("03", acc_sar, date(2027, 1, 8), time(14, 0), "Saudi Arabia", "80.00",
               category="Transportation", subcategory="Taxi", title="Uber Riyadh"),
        # Purchases in Pakistan with NO confirmed stay -> inferred location period ONLY!
        _mk_tx("04", acc_myr, date(2027, 2, 1), time(10, 0), "Pakistan", "50.00",
               category="Transportation", subcategory="Bus", title="Metro Bus"),
        _mk_tx("05", acc_myr, date(2027, 2, 4), time(15, 0), "Pakistan", "70.00",
               category="Basic Needs", subcategory="Groceries", title="Groceries"),
    ]

    timeline = {
        "LocationPeriods": [
            # Pre-canonical stay that ends before 2026-12-21 -> excluded
            {"PeriodID": "P-HIST", "Country": "Malaysia", "From": "2026-01-01", "Until": "2026-12-10"},
            # Valid confirmed stay clipped at canonical start if earlier, or normal
            {"PeriodID": "P-KSA", "Country": "Saudi Arabia", "City": "Riyadh",
             "From": "2027-01-01T10:00:00+03:00", "Until": "2027-01-10T18:00:00+03:00",
             "Timezone": "Asia/Riyadh", "UTCOffset": "+03:00"},
            # Reversed invalid date range -> MUST be rejected & reported (never clamped!)
            {"PeriodID": "P-REV", "Country": "Bulgaria", "From": "2027-01-20", "Until": "2027-01-15"},
        ]
    }
    cfg = {
        "country_aliases": {"KSA": "Saudi Arabia", "bad_cycle_a": "bad_cycle_b", "bad_cycle_b": "bad_cycle_a"},
        "travel_trips": [
            {"trip_id": "CFG-REV", "country": "Japan", "start_date": "2027-02-10", "end_date": "2027-02-05"},
        ],
    }
    ds = build_dataset_from_records(
        project_root=tmp_path, accounts=[acc_myr, acc_sar], entries=entries,
        config=cfg, travel_timeline=timeline, as_of_date=date(2027, 2, 15),
        canonical_start_date=date(2026, 12, 21),
    )

    # Reversed query range raises InvalidDateRangeError (subclass of ValueError)
    with pytest.raises(InvalidDateRangeError):
        analyze_travel_expenditure(ds, start_date=date(2027, 2, 10), end_date=date(2027, 1, 1))

    res = analyze_travel_expenditure(ds)
    assert res["status"] == "ok"
    # Pre-canonical 999.00 excluded; alias "KSA" merged cleanly into "Saudi Arabia"
    assert "KSA" not in res["countries"]
    assert res["countries"]["Saudi Arabia"]["verified_confirmed_stay_days"] == 10
    assert res["countries"]["Saudi Arabia"]["currencies"]["MYR"]["personal_net_spend"] == "120.00"
    assert res["countries"]["Saudi Arabia"]["currencies"]["MYR"]["verified_daily_average_spend"] == "12.00"
    assert res["countries"]["Saudi Arabia"]["currencies"]["SAR"]["personal_net_spend"] == "80.00"
    assert res["countries"]["Saudi Arabia"]["currencies"]["SAR"]["verified_daily_average_spend"] == "8.00"
    # Bank-vs-local midnight crossing detected without shifting local date (2027-01-05, NOT 2027-01-06)
    assert res["period_diagnostics"]["bank_vs_local_date_shift_count"] == 1
    assert res["period_diagnostics"]["country_aliases_applied_count"] == 1
    assert any(d["date"] == "2027-01-05" for d in res["by_day"]["currencies"]["MYR"])
    assert not any(d["date"] == "2027-01-06" for d in res["by_day"]["currencies"]["MYR"])

    # Pakistan has NO confirmed stay -> NEVER presented as verified travel history!
    assert res["countries"]["Pakistan"]["verified_confirmed_stay_days"] is None
    assert res["countries"]["Pakistan"]["verified_trip_days"] is None
    pk_myr = res["countries"]["Pakistan"]["currencies"]["MYR"]
    assert pk_myr["verified_daily_average_spend"] is None
    assert pk_myr["daily_average_spend"] is None
    assert pk_myr["spend_per_transaction_active_day"] == "60.00"  # 120 / 2 active days
    assert len(res["trips"]) == 1  # ONLY P-KSA in confirmed trips!
    assert len(res["inferred_location_periods"]) == 1
    inf_pk = res["inferred_location_periods"][0]
    assert inf_pk["country"] == "Pakistan"
    assert inf_pk["is_verified_travel_history"] is False
    assert inf_pk["verified_stay_days"] is None
    assert inf_pk["observed_span_days"] == 4
    assert inf_pk["currencies"]["MYR"]["verified_daily_average_spend"] is None
    assert inf_pk["currencies"]["MYR"]["spend_per_transaction_active_day"] == "60.00"

    # Reversed periods rejected & explicitly reported; pre-canonical period excluded
    reasons = [iss["reason"] for iss in res["period_diagnostics"]["period_issues"]]
    assert reasons.count("reversed_date_range") == 2
    assert res["period_diagnostics"]["historical_periods_excluded_count"] == 1
    assert any(iss["reason"] == "cyclic_country_alias" for iss in res["period_diagnostics"]["country_alias_issues"])

    # Partial arrival & departure days flagged on P-KSA (10:00 arrival, 18:00 departure)
    dur = res["trips"][0]["duration_details"]
    assert dur["arrival_day_partial"] is True
    assert dur["departure_day_partial"] is True
    assert dur["full_calendar_days"] == 8
    assert dur["partial_day_count"] == 2
    assert dur["verified_utc_duration_hours"] == "224.00"  # 9d + 8h = 224h

    # Exact granular travel category buckets (public_transportation vs taxis_and_ride_hailing)
    assert res["countries"]["Saudi Arabia"]["currencies"]["SAR"]["travel_category_breakdown"]["taxis_and_ride_hailing"] == "80.00"
    assert res["countries"]["Pakistan"]["currencies"]["MYR"]["travel_category_breakdown"]["public_transportation"] == "50.00"
    assert res["countries"]["Pakistan"]["currencies"]["MYR"]["travel_category_breakdown"]["food_and_groceries"] == "70.00"


# =============================================================================
# 2. IDL Crossings, Multi-Country Same Day, Transit & travel.py UTC Accuracy
# =============================================================================


def test_f7_02_idl_crossings_same_day_multi_country_and_transit(tmp_path: Path) -> None:
    acc = _acc("A006", "Maybank", "Main", "MYR")
    entries = [
        # Same calendar day 2027-01-10: morning in Saudi Arabia (+03:00), evening in Malaysia (+08:00)
        _mk_tx("01", acc, date(2027, 1, 10), time(7, 30), "Saudi Arabia", "30.00",
               local_timezone="Asia/Riyadh", utc_offset="+03:00", title="Morning Coffee KSA"),
        # In-flight transaction during transit UTC (2027-01-10T09:00:00Z) with blank country -> matched to TR-1
        _mk_tx("02", acc, date(2027, 1, 10), time(9, 0), "", "25.00",
               local_timezone="UTC", utc_offset="+00:00", title="In-flight WiFi"),
        _mk_tx("03", acc, date(2027, 1, 10), time(21, 0), "Malaysia", "45.00",
               local_timezone="Asia/Kuala_Lumpur", utc_offset="+08:00", title="Dinner KL"),
        # Explicit "In Transit (...)" label
        _mk_tx("04", acc, date(2027, 3, 10), time(15, 0), "In Transit (Fiji -> USA)", "40.00",
               local_timezone="UTC", utc_offset="+00:00", title="Duty Free In Flight"),
        # Eastward International Date Line crossing:
        # Fiji (+12:00) local 2027-03-11 00:15 (+12:00) = 2027-03-10T12:15:00Z
        _mk_tx("05", acc, date(2027, 3, 11), time(0, 15), "Fiji", "60.00",
               local_timezone="Pacific/Fiji", utc_offset="+12:00", title="Fiji Airport Snack"),
        # Honolulu (-10:00) local 2027-03-10 10:00 (-10:00) = 2027-03-10T20:00:00Z (EARLIER local date, LATER UTC!)
        _mk_tx("06", acc, date(2027, 3, 10), time(10, 0), "USA", "90.00",
               local_timezone="Pacific/Honolulu", utc_offset="-10:00", title="Honolulu Lunch"),
        # Truly unknown location (no transit match)
        _mk_tx("07", acc, date(2027, 3, 14), time(12, 0), "Unknown", "15.00", title="Unknown Location Item"),
    ]

    timeline = {
        "LocationPeriods": [
            {"PeriodID": "P-KSA", "Country": "Saudi Arabia", "Timezone": "Asia/Riyadh", "UTCOffset": "+03:00",
             "From": "2027-01-05T00:00:00+03:00", "Until": "2027-01-10T09:00:00+03:00",
             "FromUTC": "2027-01-04T21:00:00Z", "UntilUTC": "2027-01-10T06:00:00Z"},
            {"PeriodID": "P-MY", "Country": "Malaysia", "Timezone": "Asia/Kuala_Lumpur", "UTCOffset": "+08:00",
             "From": "2027-01-10T20:00:00+08:00", "Until": "2027-01-15T23:59:59+08:00",
             "FromUTC": "2027-01-10T12:00:00Z", "UntilUTC": "2027-01-15T15:59:59Z"},
            {"PeriodID": "P-FIJI", "Country": "Fiji", "Timezone": "Pacific/Fiji", "UTCOffset": "+12:00",
             "From": "2027-03-08T09:00:00+12:00", "Until": "2027-03-11T00:30:00+12:00",
             "FromUTC": "2027-03-07T21:00:00Z", "UntilUTC": "2027-03-10T12:30:00Z"},
            {"PeriodID": "P-USA", "Country": "USA", "Timezone": "Pacific/Honolulu", "UTCOffset": "-10:00",
             "From": "2027-03-10T08:30:00-10:00", "Until": "2027-03-15T18:00:00-10:00",
             "FromUTC": "2027-03-10T18:30:00Z", "UntilUTC": "2027-03-16T04:00:00Z"},
        ],
        "TransitPeriods": [
            {"TransitID": "TR-1", "Status": "Transit",
             "Departure": {"Country": "Saudi Arabia", "Time": "2027-01-10T09:00:00+03:00", "TimeUTC": "2027-01-10T06:00:00Z"},
             "Arrival": {"Country": "Malaysia", "Time": "2027-01-10T20:00:00+08:00", "TimeUTC": "2027-01-10T12:00:00Z"}},
            {"TransitID": "TR-IDL", "Status": "Transit",
             "Departure": {"Country": "Fiji", "Time": "2027-03-11T00:30:00+12:00", "TimeUTC": "2027-03-10T12:30:00Z", "UTCOffset": "+12:00"},
             "Arrival": {"Country": "USA", "Time": "2027-03-10T08:30:00-10:00", "TimeUTC": "2027-03-10T18:30:00Z", "UTCOffset": "-10:00"}},
        ],
    }
    ds = build_dataset_from_records(
        project_root=tmp_path, accounts=[acc], entries=entries,
        travel_timeline=timeline, as_of_date=date(2027, 3, 20),
    )
    res = analyze_travel_expenditure(ds)

    # Zero false overlapping conflicts (both same-day & IDL transitions are cleanly UTC-separated!)
    assert res["period_diagnostics"]["overlapping_periods"] == []
    assert len(res["period_diagnostics"]["same_day_multi_country_transitions"]) == 1
    assert res["period_diagnostics"]["same_day_multi_country_transitions"][0]["utc_disambiguated"] is True
    assert len(res["period_diagnostics"]["date_line_crossings"]) == 1
    assert res["period_diagnostics"]["date_line_crossings"][0]["from_country"] == "Fiji"
    assert res["period_diagnostics"]["date_line_crossings"][0]["to_country"] == "USA"
    assert res["period_diagnostics"]["date_line_crossings"][0]["verified_utc_gap_minutes"] == 360

    # Transit transactions strictly separated from countries & unknown locations
    assert res["transit_expenditure"]["by_currency"]["MYR"]["personal_net_spend"] == "65.00"  # 25 + 40
    assert res["transit_expenditure"]["total_count"] == 2
    assert len(res["transit_periods"]) == 2
    tr_idl = next(t for t in res["transit_periods"] if t["transit_id"] == "TR-IDL")
    assert tr_idl["verified_utc_duration_hours"] == "6.00"
    assert tr_idl["currencies"]["MYR"]["personal_net_spend"] == "40.00"

    # Unknown location has ONLY tx 07 (MYR 15.00), NOT tx 02 (which UTC-matched TR-1!)
    assert res["unknown_location_disclosure"]["by_currency"]["MYR"]["personal_net_spend"] == "15.00"
    assert res["unknown_location_disclosure"]["total_count"] == 1

    # Multi-country day 2027-01-10 flagged in by_day with both Saudi Arabia & Malaysia
    day_jan10 = next(d for d in res["by_day"]["currencies"]["MYR"] if d["date"] == "2027-01-10")
    assert day_jan10["multi_country_day"] is True
    assert day_jan10["personal_net_spend"] == "100.00"  # 30 KSA + 25 Transit + 45 MY
    assert day_jan10["by_location"]["Saudi Arabia"] == "30.00"
    assert day_jan10["by_location"]["Malaysia"] == "45.00"
    assert day_jan10["by_location"]["Transit"] == "25.00"

    # IDL trips matched their exact transactions via UTC
    fiji_t = next(t for t in res["trips"] if t["trip_id"] == "P-FIJI")
    usa_t = next(t for t in res["trips"] if t["trip_id"] == "P-USA")
    assert fiji_t["currencies"]["MYR"]["in_trip_personal_net_spend"] == "60.00"
    assert usa_t["currencies"]["MYR"]["in_trip_personal_net_spend"] == "90.00"
    assert res["reconciliation"]["MYR"]["all_invariants_reconciled"] is True

    # travel.py direct verification across UTC-overlap conflict & IDL lookup
    tl_file = tmp_path / "Location-Timeline.json"
    tl_file.write_text(json.dumps(timeline), encoding="utf-8")
    h_fiji = lookup_travel_location_verified(tl_file, local_date_val=date(2027, 3, 11), local_time_val=time(0, 15), utc_offset="+12:00")
    assert h_fiji is not None and h_fiji.country == "Fiji" and h_fiji.ambiguous is False
    h_usa = lookup_travel_location_verified(tl_file, local_date_val=date(2027, 3, 10), local_time_val=time(10, 0), utc_offset="-10:00")
    assert h_usa is not None and h_usa.country == "USA" and h_usa.ambiguous is False
    h_tr = lookup_travel_location_verified(tl_file, utc_timestamp="2027-03-10T15:00:00Z")
    assert h_tr is not None and h_tr.is_transit is True

    # Schema resilience: InTransit LocationPeriod with blank Country + top-level From/Until on TransitPeriod
    tl_var = {
        "LocationPeriods": [
            {"PeriodID": "P-IN-TR", "Country": None, "Status": "InTransit", "From": "2027-04-01", "Until": "2027-04-01"},
        ],
        "TransitPeriods": [
            {"TransitID": "TR-TOP", "FromCountry": "Malaysia", "ToCountry": "Bulgaria",
             "From": "2027-04-02T01:00:00+08:00", "Until": "2027-04-02T14:00:00+02:00"},
        ],
    }
    ds_var = build_dataset_from_records(project_root=tmp_path, accounts=[acc], entries=[], travel_timeline=tl_var, as_of_date=date(2027, 4, 5))
    res_var = analyze_travel_expenditure(ds_var)
    assert res_var["period_diagnostics"]["period_issues"] == []
    assert len(res_var["transit_periods"]) == 2
    assert res_var["trips"] == []


# =============================================================================
# 3. Duplicate IDs, Overlapping Periods, Filter-Independent Identities & As-Of
# =============================================================================


def test_f7_03_duplicates_overlaps_filter_invariance_and_as_of_isolation(tmp_path: Path) -> None:
    acc_myr = _acc("A006", "Maybank", "Main", "MYR")
    acc_sar = _acc("A001", "D360", "Daily", "SAR")

    entries = [
        _mk_tx("01", acc_myr, date(2027, 1, 3), time(12, 0), "Malaysia", "100.00"),
        # Falls inside overlapping MY trips (T-MY-A & T-MY-B) -> MUST be ambiguous, NOT assigned to T-MY-A!
        _mk_tx("02", acc_myr, date(2027, 1, 7), time(12, 0), "Malaysia", "50.00"),
        # Falls inside duplicate trip ID (DUP-1) -> MUST be ambiguous, NOT overwritten or double-counted!
        _mk_tx("03", acc_sar, date(2027, 1, 22), time(12, 0), "Saudi Arabia", "75.00"),
        # Future transaction & future refund relative to historical as_of_date=2027-01-15
        _mk_tx("04", acc_myr, date(2027, 2, 10), time(12, 0), "Malaysia", "200.00"),
        _mk_tx("05", acc_myr, date(2027, 2, 12), time(12, 0), "Malaysia", "40.00",
               tx_type="refund_partial", category="Refunds", subcategory="Partial Refund",
               related_tx_ids=["01"], flow_direction="incoming"),
    ]
    cfg = {
        "travel_trips": [
            {"trip_id": "T-MY-A", "country": "Malaysia", "start_date": "2027-01-01", "end_date": "2027-01-10", "confirmed_on": "2027-01-01"},
            {"trip_id": "T-MY-B", "country": "Malaysia", "start_date": "2027-01-05", "end_date": "2027-01-12", "confirmed_on": "2027-01-05"},
            {"trip_id": "DUP-1", "country": "Saudi Arabia", "start_date": "2027-01-20", "end_date": "2027-01-25", "confirmed_on": "2027-01-10"},
            {"trip_id": "DUP-1", "country": "Pakistan", "start_date": "2027-01-26", "end_date": "2027-01-30", "confirmed_on": "2027-01-10"},
            # Confirmed AFTER 2027-01-15 -> must be invisible in historical as_of_date=2027-01-15 report
            {"trip_id": "T-LATE-CONF", "country": "Bulgaria", "start_date": "2027-01-02", "end_date": "2027-01-04", "confirmed_on": "2027-02-01"},
            # Ongoing stay ending 2027-02-20 -> as of 2027-01-15 must appear OPEN-ENDED without leaking Feb 20!
            {"trip_id": "T-LONG", "country": "Singapore", "start_date": "2027-01-10", "end_date": "2027-02-20", "confirmed_on": "2027-01-10"},
        ]
    }
    ds = build_dataset_from_records(
        project_root=tmp_path, accounts=[acc_myr, acc_sar], entries=entries,
        config=cfg, as_of_date=date(2027, 2, 25),
    )

    full = analyze_travel_expenditure(ds)
    assert full["period_diagnostics"]["duplicate_trip_ids"] == ["DUP-1"]
    assert any(ov["overlap_type"] == "same_country_overlapping_stays" for ov in full["period_diagnostics"]["overlapping_periods"])
    # Tx 02 (50 MYR) was in overlap -> NOT arbitrarily placed in T-MY-A or T-MY-B!
    t_my_a = next(t for t in full["trips"] if t["trip_id"] == "T-MY-A")
    t_my_b = next(t for t in full["trips"] if t["trip_id"] == "T-MY-B")
    assert t_my_a["currencies"]["MYR"]["in_trip_personal_net_spend"] == "60.00"  # Tx 01 (100 - 40 linked refund) ONLY!
    assert "MYR" not in t_my_b["currencies"]
    assert full["ambiguous_trip_expenditure"]["by_currency"]["MYR"]["personal_net_spend"] == "50.00"
    assert full["ambiguous_trip_expenditure"]["by_currency"]["SAR"]["personal_net_spend"] == "75.00"
    assert full["reconciliation"]["MYR"]["all_invariants_reconciled"] is True
    assert full["reconciliation"]["SAR"]["all_invariants_reconciled"] is True

    # Filter-independent trip identities & boundaries across account, currency, and country filters!
    by_acc = analyze_travel_expenditure(ds, account_id="A001")
    by_ccy = analyze_travel_expenditure(ds, currency="SAR")
    by_ctry = analyze_travel_expenditure(ds, country="Malaysia")
    for filtered_rep in (by_acc, by_ccy):
        f_my_a = next(t for t in filtered_rep["trips"] if t["trip_id"] == "T-MY-A")
        assert f_my_a["canonical_start_date"] == t_my_a["canonical_start_date"]
        assert f_my_a["canonical_end_date"] == t_my_a["canonical_end_date"]
        assert f_my_a["duration_days"] == t_my_a["duration_days"]
    f_my_a_c = next(t for t in by_ctry["trips"] if t["trip_id"] == "T-MY-A")
    assert (f_my_a_c["canonical_start_date"], f_my_a_c["canonical_end_date"], f_my_a_c["duration_days"]) == (
        t_my_a["canonical_start_date"], t_my_a["canonical_end_date"], t_my_a["duration_days"]
    )

    # Historical as-of-date isolation (as_of_date = 2027-01-15)
    hist = analyze_travel_expenditure(ds, as_of_date=date(2027, 1, 15))
    assert hist["as_of_date"] == "2027-01-15"
    # Future refund (Feb 12) MUST NOT reduce Jan 3 spend (stays 100.00, NOT 60.00!)
    h_my_a = next(t for t in hist["trips"] if t["trip_id"] == "T-MY-A")
    assert h_my_a["currencies"]["MYR"]["in_trip_personal_net_spend"] == "100.00"
    # Future-confirmed T-LATE-CONF and future-starting DUP-1 excluded
    hist_ids = {t["trip_id"] for t in hist["trips"]}
    assert "T-LATE-CONF" not in hist_ids
    assert "DUP-1" not in hist_ids
    # T-LONG must be open-ended at 2027-01-15 without leaking future end_date 2027-02-20!
    h_long = next(t for t in hist["trips"] if t["trip_id"] == "T-LONG")
    assert h_long["end_date_open"] is True
    assert h_long["raw_end_date"] is None
    assert h_long["end_date"] == "2027-01-15"
    assert h_long["period_status"] == "open_ended"
    assert h_long["duration_days"] == 6

    # Requesting future as_of_date > dataset.as_of_date clamps safely with warning
    clamped = analyze_travel_expenditure(ds, as_of_date=date(2028, 1, 1))
    assert clamped["as_of_date"] == "2027-02-25"
    assert any("clamped" in w for w in clamped["warnings"])


# =============================================================================
# 4. Shared, Friend-Paid, Deposits, Transfers, Loans, Cross-Country Refunds/Reimb
# =============================================================================


def test_f7_04_financial_accuracy_and_cross_country_refunds_reimbursements(tmp_path: Path) -> None:
    acc_myr = _acc("A006", "Maybank", "Main", "MYR")
    acc_cash = _acc("A010", "Physical Cash", "MYR", "MYR", "Physical Cash")
    acc_sar = _acc("A001", "D360", "Daily", "SAR")

    entries = [
        # 1. Shared dinner in Saudi Arabia: paid MYR 200 (MYR 100 friend share owed by Ali) -> net = 100
        _mk_tx("01", acc_myr, date(2027, 1, 2), time(20, 0), "Saudi Arabia", "200.00",
               tx_type="shared_payment_i_paid", category="Dining", subcategory="Restaurants", title="Shared Dinner",
               items=[
                   TransactionItem("My Meal", "Dining", "Restaurants", Decimal("100.00"), Decimal("0.00"), Decimal("100.00"), tax_mode="exempt"),
                   TransactionItem("Ali Meal", "Shared Payments", "Advance", Decimal("100.00"), Decimal("0.00"), Decimal("100.00"), tax_mode="exempt"),
               ],
               obligations=[ObligationRecord("OB-01-01", "receivable_shared", "Ali", "MYR", Decimal("100.00"))]),
        # 2. Friend-paid taxi in Saudi Arabia (non-monetary): Ali paid MYR 60 for owner -> net = 60, gross = 0
        _mk_tx("02", acc_myr, date(2027, 1, 3), time(11, 0), "Saudi Arabia", "60.00",
               tx_type="shared_payment_friend_paid", category="Transportation", subcategory="Taxi", title="Friend Paid Taxi",
               flow_direction="non_monetary",
               obligations=[ObligationRecord("OB-02-01", "payable_shared", "Ali", "MYR", Decimal("60.00"))]),
        # 3. Hotel in Saudi Arabia MYR 500 -> later partially refunded MYR 150 while in Malaysia! -> net = 350
        _mk_tx("03", acc_myr, date(2027, 1, 4), time(15, 0), "Saudi Arabia", "500.00",
               category="Travel", subcategory="Hotels", title="Riyadh Hotel"),
        # 4. Non-expenditure movements during trip (MUST NOT count as travel expenditure!)
        _mk_tx("04", acc_myr, date(2027, 1, 4), time(16, 0), "Saudi Arabia", "300.00",
               tx_type="cash_withdrawal", category="Transfers", subcategory="Cash Withdrawal", flow_direction="outgoing"),
        _mk_tx("04", acc_cash, date(2027, 1, 4), time(16, 0), "Saudi Arabia", "300.00",
               tx_type="cash_withdrawal", category="Transfers", subcategory="Cash Withdrawal", flow_direction="incoming"),
        _mk_tx("05", acc_myr, date(2027, 1, 4), time(17, 0), "Saudi Arabia", "400.00",
               tx_type="deposit_paid", category="Refundable Deposits", subcategory="Deposit Paid", flow_direction="outgoing"),
        _mk_tx("06", acc_myr, date(2027, 1, 4), time(18, 0), "Saudi Arabia", "250.00",
               tx_type="loan_lent", category="Loans", subcategory="Lent", flow_direction="outgoing"),
        _mk_tx("07", acc_myr, date(2027, 1, 4), time(19, 0), "Saudi Arabia", "120.00",
               tx_type="shared_payment_advance_received", category="Shared Payments", subcategory="Advance", flow_direction="incoming"),
        # 5. Deposit forfeited (realized loss = MYR 50 net, 0 gross) + FX conversion fee (MYR 12) + Gift given (MYR 35)
        _mk_tx("08", acc_myr, date(2027, 1, 5), time(10, 0), "Saudi Arabia", "50.00",
               tx_type="deposit_forfeited", category="Refundable Deposits", subcategory="Deposit Forfeited", flow_direction="non_monetary"),
        _mk_tx("09", acc_myr, date(2027, 1, 5), time(10, 5), "Saudi Arabia", "12.00",
               tx_type="financial_charge", category="Financial Charges", subcategory="Conversion Fees"),
        _mk_tx("10", acc_myr, date(2027, 1, 5), time(11, 0), "Saudi Arabia", "35.00",
               tx_type="gift_monetary_given", category="Gifts", subcategory="Monetary Gift"),
        # 6. Cross-country reimbursement, repayment & partial refund back in Malaysia!
        _mk_tx("11", acc_myr, date(2027, 1, 12), time(9, 0), "Malaysia", "100.00",
               tx_type="shared_payment_reimbursement", category="Shared Payments", subcategory="Reimbursement",
               related_tx_ids=["01"], flow_direction="incoming"),
        _mk_tx("12", acc_myr, date(2027, 1, 12), time(9, 10), "Malaysia", "60.00",
               tx_type="shared_payment_repayment_paid", category="Shared Payments", subcategory="Settlement",
               related_tx_ids=["02"], flow_direction="outgoing"),
        _mk_tx("13", acc_myr, date(2027, 1, 12), time(10, 0), "Malaysia", "150.00",
               tx_type="refund_partial", category="Refunds", subcategory="Partial Refund",
               related_tx_ids=["03"], flow_direction="incoming"),
        # 7. Ordinary purchase in Malaysia (MYR 80) + unlinked refund in Malaysia (MYR 10) -> net MY = 70
        _mk_tx("14", acc_myr, date(2027, 1, 13), time(12, 0), "Malaysia", "80.00",
               category="Basic Needs", subcategory="Groceries"),
        _mk_tx("15", acc_myr, date(2027, 1, 14), time(12, 0), "Malaysia", "10.00",
               tx_type="refund_partial", category="Refunds", subcategory="Partial Refund", flow_direction="incoming"),
        # 8. Cross-currency paired FX exchange (MYR 100 -> SAR 83) must NOT count as spending in either currency!
        _mk_tx("16", acc_myr, date(2027, 1, 14), time(14, 0), "Malaysia", "100.00",
               tx_type="currency_exchange", category="Transfers", subcategory="Currency Exchange", flow_direction="outgoing"),
        _mk_tx("16", acc_sar, date(2027, 1, 14), time(14, 0), "Malaysia", "83.00",
               tx_type="currency_exchange", category="Transfers", subcategory="Currency Exchange", flow_direction="incoming"),
    ]

    ds = build_dataset_from_records(
        project_root=tmp_path, accounts=[acc_myr, acc_cash, acc_sar], entries=entries, as_of_date=date(2027, 1, 20)
    )
    tr = analyze_travel_expenditure(ds)
    sp = analyze_spending(ds)

    # Exact cent-for-cent parity with Feature 1 analyze_spending!
    # Saudi Arabia net = 100 (shared) + 60 (friend-paid) + 350 (hotel 500-150 refund) + 50 (forfeit) + 12 (FX fee) + 35 (gift) = 607.00
    assert tr["countries"]["Saudi Arabia"]["currencies"]["MYR"]["personal_net_spend"] == "607.00"
    assert tr["countries"]["Saudi Arabia"]["currencies"]["MYR"]["gross_outflow"] == "747.00"  # 200 + 500 + 12 + 35
    assert tr["countries"]["Saudi Arabia"]["currencies"]["MYR"]["friend_shares_fronted"] == "100.00"
    assert tr["countries"]["Saudi Arabia"]["currencies"]["MYR"]["friend_paid_personal_spend"] == "60.00"
    assert tr["countries"]["Saudi Arabia"]["currencies"]["MYR"]["deposit_forfeitures_spend"] == "50.00"
    assert tr["countries"]["Saudi Arabia"]["currencies"]["MYR"]["gifts_given_spend"] == "35.00"
    assert tr["countries"]["Saudi Arabia"]["currencies"]["MYR"]["travel_category_breakdown"]["currency_conversion_fees"] == "12.00"

    # Malaysia net = 80 - 10 (unlinked refund) = 70.00 (cross-country refund & repayments did NOT distort Malaysia!)
    assert tr["countries"]["Malaysia"]["currencies"]["MYR"]["personal_net_spend"] == "70.00"
    assert tr["countries"]["Malaysia"]["currencies"]["MYR"]["unlinked_refunds_deducted"] == "10.00"

    # Total MYR net matches Feature 1 identically (607 + 70 = 677.00); SAR has 0 spending (FX exchange excluded!)
    assert tr["by_currency"]["MYR"]["personal_net_spend"] == sp["currencies"]["MYR"]["totals"]["personal_net_spend"] == "677.00"
    assert "SAR" not in tr["by_currency"]
    assert tr["excluded_movements"]["MYR"]["cash_withdrawals"]["amount"] == "300.00"
    assert tr["excluded_movements"]["MYR"]["refundable_deposits"]["amount"] == "400.00"
    assert tr["excluded_movements"]["MYR"]["loan_principal"]["amount"] == "250.00"
    assert tr["excluded_movements"]["MYR"]["currency_exchanges"]["amount"] == "100.00"
    assert tr["excluded_movements"]["SAR"]["currency_exchanges"]["amount"] == "83.00"
    assert len(tr["cross_country_refunds_and_reimbursements"]) == 3
    assert tr["reconciliation"]["MYR"]["all_invariants_reconciled"] is True


# =============================================================================
# 5. Prepaid Travel Expenses, Denominator Population Matching & Validated FX
# =============================================================================


def test_f7_05_prepaid_trip_attribution_denominators_and_fx_validation(tmp_path: Path) -> None:
    acc_myr = _acc("A006", "Maybank", "Main", "MYR")
    acc_sar = _acc("A001", "D360", "Daily", "SAR")
    acc_bgn = _acc("A012", "Wise", "BGN", "BGN")

    entries = [
        # Malaysia confirmed stay (Jan 1..10 = 10 days): MYR 1,000 local living spend -> 100.00/day verified!
        _mk_tx("01", acc_myr, date(2027, 1, 5), time(12, 0), "Malaysia", "1000.00",
               category="Basic Needs", subcategory="Groceries", title="KL Groceries"),
        # Malaysia UNCONFIRMED period (Feb 5, outside stay): MYR 2,000 -> MUST NOT inflate Jan 1..10 verified daily avg!
        _mk_tx("02", acc_myr, date(2027, 2, 5), time(12, 0), "Malaysia", "2000.00",
               category="Housing", subcategory="Rent", title="Feb Rent"),
        # Flight bought physically in Malaysia on Feb 10 for future Bulgaria trip (April 10..19)
        _mk_tx("03", acc_myr, date(2027, 2, 10), time(14, 0), "Malaysia", "2500.00",
               category="Travel", subcategory="Flights", title="Flight KUL-SOF"),
        # Unlinked flight bought in Malaysia mentioning "Sofia" -> MUST NOT be guessed onto Bulgaria!
        _mk_tx("04", acc_myr, date(2027, 2, 11), time(14, 0), "Malaysia", "300.00",
               category="Travel", subcategory="Flights", title="Sofia Domestic Hop (Unlinked)"),
        # Local expenses inside Bulgaria trip (April 10..19 = 10 days) in BGN & SAR
        _mk_tx("05", acc_bgn, date(2027, 4, 12), time(13, 0), "Bulgaria", "400.00",
               category="Travel", subcategory="Hotels", title="Sofia Hotel"),
        _mk_tx("06", acc_sar, date(2027, 4, 15), time(19, 0), "Bulgaria", "200.00",
               category="Dining", subcategory="Restaurants", title="Sofia Dinner"),
    ]
    cfg = {
        "travel_trips": [
            {"trip_id": "TRIP-MY-JAN", "country": "Malaysia", "start_date": "2027-01-01", "end_date": "2027-01-10", "confirmed_on": "2027-01-01"},
            {"trip_id": "TRIP-BG-APR", "country": "Bulgaria", "start_date": "2027-04-10", "end_date": "2027-04-19", "confirmed_on": "2027-02-01"},
        ],
        "trip_expense_links": [
            {"transaction_id": "03", "trip_id": "TRIP-BG-APR", "confirmed_on": "2027-02-10", "reason": "Verified flight for Sofia trip"},
        ],
        "fx_rates": {
            "SAR->MYR": {"rate": "1.20", "as_of": "2027-04-01"},
            "BGN->MYR": {"rate": "2.50", "as_of": "2027-04-01"},
            # Invalid / future rates that MUST all be rejected!
            "PKR->MYR": {"rate": "-0.02", "as_of": "2027-04-01"},
            "USD->MYR": {"rate": "0", "as_of": "2027-04-01"},
            "EUR->MYR": {"rate": "4.80"},  # missing as_of
            "GBP->MYR": {"rate": "5.50", "as_of": "2027-06-01"},  # future-dated!
            "MYR->MYR": {"rate": "1.05", "as_of": "2027-04-01"},  # invalid identity rate
        },
    }
    ds = build_dataset_from_records(
        project_root=tmp_path, accounts=[acc_myr, acc_sar, acc_bgn], entries=entries,
        config=cfg, as_of_date=date(2027, 4, 25),
    )

    # A. Historical as_of_date = 2027-02-15 (BEFORE Bulgaria trip happens!)
    pre_trip = analyze_travel_expenditure(ds, as_of_date=date(2027, 2, 15))
    assert len(pre_trip["trips"]) == 1  # ONLY TRIP-MY-JAN active/past
    assert len(pre_trip["future_trips_with_prepaid_expenses"]) == 1
    fut_bg = pre_trip["future_trips_with_prepaid_expenses"][0]
    assert fut_bg["trip_id"] == "TRIP-BG-APR"
    assert fut_bg["verified_stay_days"] == 0
    assert fut_bg["currencies"]["MYR"]["prepaid_attributed_spend"] == "2500.00"
    assert fut_bg["currencies"]["MYR"]["in_trip_personal_net_spend"] == "0.00"
    # Tx 04 (300 MYR unlinked) was NOT guessed onto Bulgaria!
    assert pre_trip["countries"]["Malaysia"]["currencies"]["MYR"]["prepaid_for_other_trips_spend"] == "2500.00"
    assert pre_trip["countries"]["Malaysia"]["currencies"]["MYR"]["verified_stay_local_personal_net_spend"] == "1000.00"
    assert pre_trip["countries"]["Malaysia"]["currencies"]["MYR"]["unconfirmed_period_personal_net_spend"] == "2300.00"  # 2000 + 300
    # Population-matched verified daily average for Malaysia = 1000 / 10 = 100.00/day (NOT 5800 / 10 = 580!)
    assert pre_trip["countries"]["Malaysia"]["currencies"]["MYR"]["verified_daily_average_spend"] == "100.00"
    assert pre_trip["countries"]["Malaysia"]["currencies"]["MYR"]["verified_daily_average_covers_all_country_spend"] is False
    assert pre_trip["reconciliation"]["MYR"]["all_invariants_reconciled"] is True

    # B. After Bulgaria trip completes (as_of_date = 2027-04-25), default strict currency isolation
    post = analyze_travel_expenditure(ds)
    assert post["optional_fx_converted_comparison"] is None  # Strictly None unless comparison_currency selected!
    assert len(post["fx_validation_issues"]) == 5  # All 5 invalid/future FX entries rejected!
    bg_trip = next(t for t in post["trips"] if t["trip_id"] == "TRIP-BG-APR")
    assert bg_trip["currencies"]["BGN"]["in_trip_personal_net_spend"] == "400.00"
    assert bg_trip["currencies"]["BGN"]["verified_daily_average_spend"] == "40.00"
    assert bg_trip["currencies"]["SAR"]["in_trip_personal_net_spend"] == "200.00"
    assert bg_trip["currencies"]["MYR"]["in_trip_personal_net_spend"] == "0.00"
    assert bg_trip["currencies"]["MYR"]["prepaid_attributed_spend"] == "2500.00"
    assert bg_trip["currencies"]["MYR"]["total_attributed_trip_spend"] == "2500.00"
    # Zero double-counting across country and trip partitions!
    assert all(r["all_invariants_reconciled"] is True for r in post["reconciliation"].values())

    # C. Validated FX comparison with explicit comparison_currency="MYR"
    fx_myr = analyze_travel_expenditure(ds, comparison_currency="MYR")
    cmp = fx_myr["optional_fx_converted_comparison"]
    assert cmp is not None and cmp["target_currency"] == "MYR"
    bg_row = next(r for r in cmp["countries"] if r["country"] == "Bulgaria")
    # Original currencies preserved alongside converted: BGN 400*2.50=1000 + SAR 200*1.20=240 = MYR 1240.00!
    assert bg_row["original_currency_totals"] == {"BGN": "400.00", "SAR": "200.00"}
    assert bg_row["converted_personal_net_spend"] == "1240.00"
    assert bg_row["converted_verified_daily_average"] == "124.00"
    bg_trip_cmp = next(r for r in cmp["trips"] if r["trip_id"] == "TRIP-BG-APR")
    assert bg_trip_cmp["converted_in_trip_spend"] == "1240.00"
    assert bg_trip_cmp["converted_total_attributed_spend"] == "3740.00"  # 1240 + 2500 prepaid!

    # D. Wrong direction (requesting "SAR" when only "SAR->MYR" exists — MUST NOT silently invert!)
    fx_sar = analyze_travel_expenditure(ds, comparison_currency="SAR")
    cmp_sar = fx_sar["optional_fx_converted_comparison"]
    assert "MYR->SAR" in cmp_sar["missing_fx_pairs"]
    my_row_sar = next(r for r in cmp_sar["countries"] if r["country"] == "Malaysia")
    assert my_row_sar["converted_personal_net_spend"] is None  # Never partially or inverted-rate converted!

    # E. Cycle 4 edge-case regressions: prepaid bought DURING confirmed stay never creates bogus inferred period,
    #    and trip_id filter scopes verified_confirmed_stay_days strictly to that trip!
    entries_e = [
        _mk_tx("01", acc_myr, date(2027, 1, 5), time(10, 0), "Malaysia", "100.00", title="KL Food"),
        _mk_tx("02", acc_myr, date(2027, 1, 6), time(12, 0), "Malaysia", "500.00",
               category="Travel", subcategory="Flights", title="Flight to Sofia bought during MY stay"),
        _mk_tx("03", acc_myr, date(2027, 3, 5), time(10, 0), "Malaysia", "200.00", title="March KL Food"),
    ]
    cfg_e = {
        "travel_trips": [
            {"trip_id": "MY-1", "country": "Malaysia", "start_date": "2027-01-01", "end_date": "2027-01-10"},
            {"trip_id": "MY-2", "country": "Malaysia", "start_date": "2027-03-01", "end_date": "2027-03-10"},
            {"trip_id": "BG-1", "country": "Bulgaria", "start_date": "2027-04-01", "end_date": "2027-04-05"},
        ],
        "trip_expense_links": [{"transaction_id": "02", "trip_id": "BG-1"}],
    }
    ds_e = build_dataset_from_records(
        project_root=tmp_path, accounts=[acc_myr], entries=entries_e, config=cfg_e, as_of_date=date(2027, 4, 10)
    )
    res_e = analyze_travel_expenditure(ds_e)
    assert res_e["inferred_location_periods"] == []  # Prepaid tx inside MY-1 must NOT spawn bogus inferred MY period!
    res_e_my1 = analyze_travel_expenditure(ds_e, trip_id="MY-1")
    assert res_e_my1["countries"]["Malaysia"]["verified_confirmed_stay_days"] == 10  # Strictly MY-1 (10d), NOT MY-1+MY-2 (20d)!
    assert res_e_my1["countries"]["Malaysia"]["currencies"]["MYR"]["verified_daily_average_spend"] == "10.00"


# =============================================================================
# 6. JSON/HTML/Excel Reporting Parity, CLI, Feature 4/6/8 Integration & Read-Only
# =============================================================================


def test_f7_06_reporting_parity_cli_integration_malformed_and_readonly(tmp_path: Path) -> None:
    paths, reg, cat = _init_isolated_workspace(tmp_path / "ws_f7")
    _commit_payload(
        paths, reg, cat,
        {
            "account_id": "A006", "transaction_type": "purchase", "title": "KL Groceries",
            "local_date": "2027-01-05", "local_time": "10:00:00", "country": "Malaysia",
            "income_cycle": "Cycle 2027-01", "opening_balance": "1000.00",
            "items": [{
                "description": "Rice 1kg", "category": "Basic Needs", "subcategory": "Groceries",
                "pre_tax_price": "25.00", "tax_amount": "0.00", "tax_mode": "exempt",
                "product_key": "rice_1kg", "unit_quantity": "1", "unit_of_measure": "kg",
            }],
        },
    )
    _commit_payload(
        paths, reg, cat,
        {
            "account_id": "A006", "transaction_type": "purchase", "title": "Riyadh Taxi",
            "local_date": "2027-01-12", "local_time": "15:00:00", "country": "Saudi Arabia",
            "income_cycle": "Cycle 2027-01",
            "items": [{
                "description": "Uber Ride", "category": "Transportation", "subcategory": "Taxi",
                "pre_tax_price": "40.00", "tax_amount": "0.00", "tax_mode": "exempt",
            }],
        },
    )
    _commit_payload(
        paths, reg, cat,
        {
            "account_id": "A006", "transaction_type": "purchase", "title": "No Country Snack",
            "local_date": "2027-01-14", "local_time": "16:00:00", "country": "Unknown",
            "income_cycle": "Cycle 2027-01",
            "items": [{
                "description": "Snack", "category": "Dining", "subcategory": "Cafés",
                "pre_tax_price": "10.00", "tax_amount": "0.00", "tax_mode": "exempt",
            }],
        },
    )

    # Snapshot SHA-256 of ALL canonical Excel workbooks before running analytics/exports/CLI
    wb_files = sorted(p for p in paths.root.rglob("*.xlsx") if "Reports" not in str(p))
    before_hashes = {str(p): hashlib.sha256(p.read_bytes()).hexdigest() for p in wb_files}

    tl = {
        "LocationPeriods": [
            {"PeriodID": "P-KSA", "Country": "Saudi Arabia", "City": "Riyadh", "From": "2027-01-11", "Until": "2027-01-15"},
        ]
    }
    ds = load_intelligence_dataset(paths, reg, as_of_date=date(2027, 1, 20), travel_timeline_override=tl)

    # Full 10-feature report (verifying Features 4, 6, 7, 8 integration simultaneously)
    rep = generate_full_intelligence_report(ds, max_drilldown_refs=1)
    tr = rep["features"]["7_travel_expenditure_analysis"]
    assert tr["reconciliation"]["MYR"]["all_invariants_reconciled"] is True
    assert tr["integration"]["country_expenditure_patterns"]["Saudi Arabia"]["MYR"]["verified_daily_living_cost"] == "8.00"
    assert tr["integration"]["country_expenditure_patterns"]["Malaysia"]["MYR"]["verified_daily_living_cost"] is None
    assert tr["integration"]["inflation_geographic_context"]["feature_4_cross_reference"]["attached"] is True
    # Feature 6 still consumes travel_timeline cleanly
    an = detect_anomalies(ds)
    assert an["feature"] == "anomaly_detection"

    # Export JSON, offline HTML/SVG, and derived Excel bundle & verify exact parity
    out_dir = paths.master_records_dir / "Reports_F7"
    bundle = export_full_report_bundle(rep, out_dir)
    html_text = Path(bundle["html_path"]).read_text(encoding="utf-8")
    assert "7. Travel Expenditure Analysis" in html_text
    assert "Saudi Arabia" in html_text and "40.00" in html_text
    assert "Malaysia" in html_text and "25.00" in html_text
    assert "INFERRED — NOT VERIFIED TRAVEL HISTORY" in html_text
    assert "Unknown-Location Expenditure" in html_text
    assert "<svg" in html_text

    wb = openpyxl.load_workbook(bundle["xlsx_path"])
    assert "7 Travel" in wb.sheetnames
    ws_tr = wb["7 Travel"]
    assert len(ws_tr._charts) >= 3  # Country BarChart + Cumulative Trip LineChart + Category/Daily BarCharts
    # Verify Malaysia's unknown verified_daily_average is BLANK (None), NOT fabricated 0.0!
    my_row = next(
        row for row in ws_tr.iter_rows(values_only=True)
        if row and row[0] == "Malaysia" and row[1] == 25.0
    )
    assert my_row[3] is None  # Confirmed Stay Days is blank
    assert my_row[4] is None  # Verified Daily Avg is blank (never 0.0!)
    assert my_row[6] == 25.0  # Spend / Active Day separately populated
    ksa_row = next(
        row for row in ws_tr.iter_rows(values_only=True)
        if row and row[0] == "Saudi Arabia" and row[1] == 40.0
    )
    assert ksa_row[3] == 5
    assert ksa_row[4] == 8.0
    wb.close()

    # CLI check: travel feature + unknown --trip-id returns non-zero exit with ok=False
    cmd_ok = [
        sys.executable, str(SCRIPTS_DIR / "Transaction.py"),
        "--root", str(paths.root), "--command", "intelligence",
        "--intel-feature", "travel", "--as-of-date", "2027-01-20",
    ]
    proc_ok = subprocess.run(cmd_ok, capture_output=True, text=True, check=False)
    assert proc_ok.returncode == 0, proc_ok.stderr
    cli_payload = json.loads(proc_ok.stdout)
    assert cli_payload["ok"] is True
    assert cli_payload["by_currency"]["MYR"]["personal_net_spend"] == "75.00"

    cmd_bad_trip = cmd_ok + ["--trip-id", "NONEXISTENT-TRIP"]
    proc_bad = subprocess.run(cmd_bad_trip, capture_output=True, text=True, check=False)
    assert proc_bad.returncode == 1
    bad_payload = json.loads(proc_bad.stdout)
    assert bad_payload["ok"] is False and bad_payload["status"] == "trip_not_found"

    # Malformed configs / timeline resilience (zero crashes)
    ds_mal = build_dataset_from_records(
        project_root=tmp_path,
        accounts=ds.accounts,
        entries=ds.canonical_entries,
        config={"travel_trips": "bad", "country_aliases": 123, "trip_expense_links": "bad", "fx_rates": "bad"},
        travel_timeline={"LocationPeriods": "bad", "TransitPeriods": 42},
        as_of_date=date(2027, 1, 20),
    )
    res_mal = analyze_travel_expenditure(ds_mal)
    assert res_mal["status"] == "ok"
    assert len(res_mal["period_diagnostics"]["period_issues"]) >= 3
    assert len(res_mal["fx_validation_issues"]) >= 1

    # Read-only guarantee: ALL canonical Excel workbooks byte-for-byte SHA-256 unchanged!
    after_hashes = {str(p): hashlib.sha256(p.read_bytes()).hexdigest() for p in wb_files}
    assert after_hashes == before_hashes

    # Static AST check: zero floats and zero file writes in travel_analysis.py & travel.py
    for mod_rel in ("accounting_core/intelligence/travel_analysis.py", "accounting_core/travel.py"):
        tree = ast.parse((SCRIPTS_DIR / mod_rel).read_text(encoding="utf-8"))
        for node in ast.walk(tree):
            assert not (isinstance(node, ast.Constant) and isinstance(node.value, float)), f"Float literal in {mod_rel}"
            if isinstance(node, ast.Call):
                assert not (isinstance(node.func, ast.Name) and node.func.id == "float"), f"float() call in {mod_rel}"
                assert not (isinstance(node.func, ast.Name) and node.func.id == "open"), f"open() call in {mod_rel}"
                assert not (isinstance(node.func, ast.Attribute) and node.func.attr in ("write_text", "write_bytes", "save", "unlink")), f"Write in {mod_rel}"
