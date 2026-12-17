"""Feature 7 — Travel Expenditure Analysis (`travel_analysis.py`).

Analyzes expenditure strictly by actual verified physical transaction location
(`tx.country`) and local transaction date/time — NEVER substituting bank registration
country and NEVER mixing currencies without explicit owner-supplied dated FX rates.

Supports Saudi Arabia, Malaysia, Pakistan, and any future country dynamically.
Uses confirmed Journal travel periods (`Location-Timeline.json`) when available.
"""

from __future__ import annotations

import bisect
from collections import defaultdict
from datetime import date
from decimal import Decimal
from typing import Any, Dict, List, Optional, Sequence, Tuple

from ..constants import CANONICAL_START_DATE
from ..money import money_str, to_decimal
from .dataset import (
    D_ZERO,
    IntelligenceDataset,
    TxEntry,
    personal_item_weights,
    q2,
)

_FOOD_BASIC_SUBCATEGORIES = frozenset(
    {
        "Groceries",
        "Fruit",
        "Vegetables",
        "Rice",
        "Grains",
        "Wheat",
        "Spices",
        "Meat",
        "Dairy",
        "Drinking Water",
    }
)


def _classify_travel_bucket(category: str, subcategory: str, tx_type: str) -> str:
    cat = (category or "").strip()
    sub = (subcategory or "").strip()
    if cat == "Travel":
        if sub == "Flights":
            return "flights"
        if sub == "Hotels":
            return "accommodation"
        return "travel_charges"  # Visas, Travel Insurance, Baggage
    if cat == "Housing":
        return "accommodation"
    if cat == "Dining" or (cat == "Basic Needs" and sub in _FOOD_BASIC_SUBCATEGORIES):
        return "food"
    if cat == "Transportation":
        return "transportation"
    if cat == "Financial Charges" or tx_type == "financial_charge":
        return "currency_conversion_and_bank_charges"
    return "other"


def _parse_iso_date_prefix(val: Optional[str]) -> Optional[date]:
    if not val:
        return None
    text = str(val).strip()
    if len(text) < 10:
        return None
    try:
        return date.fromisoformat(text[:10])
    except ValueError:
        return None


def _extract_confirmed_trips(
    dataset: IntelligenceDataset,
    entries: Sequence[TxEntry],
    *,
    start_date: Optional[date] = None,
    end_date: Optional[date] = None,
) -> List[Dict[str, Any]]:
    """Build confirmed trip list from Journal Location-Timeline, owner config, or contiguous stays.

    Confirmed intervals are clipped to the canonical/query window `[win_start, win_end]`
    so pre-2026-12-21 history or out-of-window stay days never dilute daily spending averages.
    """
    win_start = max(CANONICAL_START_DATE, start_date) if start_date else CANONICAL_START_DATE
    win_end = min(dataset.as_of_date, end_date) if end_date else dataset.as_of_date
    trips: List[Dict[str, Any]] = []

    # 1. Read-only Journal Travel Location-Timeline.json periods (excluding Transit rows)
    tl = dataset.travel_timeline or {}
    for idx, p in enumerate(tl.get("LocationPeriods") or [], start=1):
        if str(p.get("Status") or "").strip().lower() == "transit":
            continue
        ctry = str(p.get("Country") or "").strip()
        d_start = _parse_iso_date_prefix(p.get("From") or p.get("FromUTC"))
        d_end = _parse_iso_date_prefix(p.get("Until") or p.get("UntilUTC"))
        if not ctry or d_start is None:
            continue
        effective_end = d_end or dataset.as_of_date
        if effective_end < d_start:
            effective_end = d_start
        clipped_start = max(d_start, win_start)
        clipped_end = min(effective_end, win_end)
        if clipped_end < clipped_start:
            continue
        trips.append(
            {
                "trip_id": str(p.get("PeriodID") or f"JTL-{idx:03d}"),
                "name": f"{ctry}" + (f" ({p.get('City')})" if p.get("City") else ""),
                "country": ctry,
                "city": p.get("City"),
                "start_date": clipped_start,
                "end_date": clipped_end,
                "end_date_open": d_end is None,
                "boundary_source": "journal_travel_timeline",
            }
        )

    # 2. Explicit owner-configured trips in intelligence_config.json
    for idx, cfg_t in enumerate(dataset.config.get("travel_trips") or [], start=1):
        ctry = str(cfg_t.get("country") or "").strip()
        d_start = _parse_iso_date_prefix(cfg_t.get("start_date"))
        d_end = _parse_iso_date_prefix(cfg_t.get("end_date"))
        if not ctry or d_start is None:
            continue
        effective_end = max(d_start, d_end or dataset.as_of_date)
        clipped_start = max(d_start, win_start)
        clipped_end = min(effective_end, win_end)
        if clipped_end < clipped_start:
            continue
        trips.append(
            {
                "trip_id": str(cfg_t.get("trip_id") or f"TRIP-{idx:03d}"),
                "name": str(cfg_t.get("name") or f"{ctry} Trip ({d_start.isoformat()})"),
                "country": ctry,
                "city": cfg_t.get("city"),
                "start_date": clipped_start,
                "end_date": clipped_end,
                "end_date_open": d_end is None,
                "boundary_source": "owner_config",
            }
        )

    if trips:
        return sorted(trips, key=lambda t: (t["start_date"], t["trip_id"]))

    # 3. Fallback: derive contiguous country stays strictly from verified transaction countries & local dates
    valid = [e for e in entries if (e.tx.country or "").strip()]
    if not valid:
        return []
    valid_sorted = sorted(valid, key=lambda e: (e.tx.local_date, e.tx.local_time))
    stays: List[Dict[str, Any]] = []
    cur_ctry = valid_sorted[0].tx.country.strip()
    cur_start = valid_sorted[0].tx.local_date
    cur_end = cur_start
    for e in valid_sorted[1:]:
        c = e.tx.country.strip()
        d = e.tx.local_date
        if c.lower() == cur_ctry.lower():
            if d > cur_end:
                cur_end = d
        else:
            stays.append(
                {
                    "trip_id": f"STAY-{len(stays) + 1:03d}",
                    "name": f"{cur_ctry} ({cur_start.isoformat()} to {cur_end.isoformat()})",
                    "country": cur_ctry,
                    "city": None,
                    "start_date": cur_start,
                    "end_date": cur_end,
                    "end_date_open": False,
                    "boundary_source": "inferred_from_verified_tx_dates",
                }
            )
            cur_ctry = c
            cur_start = d
            cur_end = d
    stays.append(
        {
            "trip_id": f"STAY-{len(stays) + 1:03d}",
            "name": f"{cur_ctry} ({cur_start.isoformat()} to {cur_end.isoformat()})",
            "country": cur_ctry,
            "city": None,
            "start_date": cur_start,
            "end_date": cur_end,
            "end_date_open": False,
            "boundary_source": "inferred_from_verified_tx_dates",
        }
    )
    return stays


def _empty_bucket_totals() -> Dict[str, Decimal]:
    return {
        "food": D_ZERO,
        "transportation": D_ZERO,
        "accommodation": D_ZERO,
        "flights": D_ZERO,
        "travel_charges": D_ZERO,
        "currency_conversion_and_bank_charges": D_ZERO,
        "other": D_ZERO,
    }


def analyze_travel_expenditure(
    dataset: IntelligenceDataset,
    *,
    country: Optional[str] = None,
    currency: Optional[str] = None,
    start_date: Optional[date] = None,
    end_date: Optional[date] = None,
    fx_rates_override: Optional[Dict[str, Any]] = None,
) -> Dict[str, Any]:
    """Feature 7 — Travel & Multi-Country Expenditure Analysis."""
    from .spending import _allocate_item_amounts

    entries = dataset.filter_entries(
        country=country,
        currency=currency,
        start_date=start_date,
        end_date=end_date,
        include_historical=False,
    )
    trips = _extract_confirmed_trips(dataset, entries, start_date=start_date, end_date=end_date)

    # Accumulate strictly by (physical_country, currency)
    by_country_ccy: Dict[Tuple[str, str], Dict[str, Any]] = {}
    unknown_country_txs: List[Dict[str, Any]] = []

    def _accumulate_entry(target: Dict[str, Any], entry: TxEntry, eff_net: Decimal, eff_gross: Decimal) -> None:
        tx = entry.tx
        target["personal_net_spend"] = q2(target["personal_net_spend"] + eff_net)
        target["gross_outflow"] = q2(target["gross_outflow"] + eff_gross)
        target["tx_count"] += 1
        target["active_dates"].add(tx.local_date)
        if tx.purchase_currency and tx.purchase_currency.upper() != tx.currency.upper():
            target["fx_tx_count"] += 1
        if tx.items:
            allocs = _allocate_item_amounts(eff_net, personal_item_weights(tx))
            for it, amt in zip(tx.items, allocs):
                if amt == D_ZERO:
                    continue
                b = _classify_travel_bucket(it.category or tx.primary_category, it.subcategory or tx.primary_subcategory, tx.transaction_type)
                target["buckets"][b] = q2(target["buckets"][b] + amt)
        else:
            b = _classify_travel_bucket(tx.primary_category, tx.primary_subcategory, tx.transaction_type)
            target["buckets"][b] = q2(target["buckets"][b] + eff_net)
        if len(target["transaction_ids"]) < 500:
            target["transaction_ids"].append(tx.transaction_id)

    # Pre-initialize trip accumulators & O(log T) per-country sorted trip index
    trip_stats: Dict[str, Dict[str, Dict[str, Any]]] = {t["trip_id"]: {} for t in trips}
    trips_by_country: Dict[str, List[Dict[str, Any]]] = defaultdict(list)
    trip_starts_by_country: Dict[str, List[date]] = {}
    trip_max_end_prefix: Dict[str, List[date]] = {}
    for t in trips:
        trips_by_country[t["country"].lower()].append(t)
    for ck, tlist in trips_by_country.items():
        tlist.sort(key=lambda x: x["start_date"])
        trip_starts_by_country[ck] = [x["start_date"] for x in tlist]
        running_max: List[date] = []
        cur_max = tlist[0]["end_date"]
        for x in tlist:
            if x["end_date"] > cur_max:
                cur_max = x["end_date"]
            running_max.append(cur_max)
        trip_max_end_prefix[ck] = running_max

    def _new_slot() -> Dict[str, Any]:
        return {
            "personal_net_spend": D_ZERO,
            "gross_outflow": D_ZERO,
            "tx_count": 0,
            "fx_tx_count": 0,
            "active_dates": set(),
            "buckets": _empty_bucket_totals(),
            "transaction_ids": [],
        }

    for e in entries:
        eff = dataset.spending_effect(e)
        if eff.movement_class != "spending":
            continue
        tx = e.tx
        phys_country = (tx.country or "").strip()
        ccy = tx.currency.upper()
        if not phys_country:
            unknown_country_txs.append(
                {
                    "transaction_id": tx.transaction_id,
                    "local_date": tx.local_date.isoformat(),
                    "currency": ccy,
                    "personal_net_spend": money_str(eff.personal_net_spend),
                    "note": "Physical country is blank/unknown; excluded from country totals rather than guessing bank country.",
                }
            )
            continue

        key = (phys_country, ccy)
        if key not in by_country_ccy:
            by_country_ccy[key] = _new_slot()
        _accumulate_entry(by_country_ccy[key], e, eff.personal_net_spend, eff.gross_outflow)

        # Match to confirmed trip in O(log T) using actual physical country and local date
        ck = phys_country.lower()
        ct_trips = trips_by_country.get(ck)
        if ct_trips:
            starts = trip_starts_by_country[ck]
            max_ends = trip_max_end_prefix[ck]
            idx = bisect.bisect_right(starts, tx.local_date) - 1
            while idx >= 0 and max_ends[idx] >= tx.local_date:
                t = ct_trips[idx]
                if t["start_date"] <= tx.local_date <= t["end_date"]:
                    t_ccy_map = trip_stats[t["trip_id"]]
                    if ccy not in t_ccy_map:
                        t_ccy_map[ccy] = _new_slot()
                    _accumulate_entry(t_ccy_map[ccy], e, eff.personal_net_spend, eff.gross_outflow)
                    break
                idx -= 1

    # Serialize country summaries strictly separated by currency
    countries_out: Dict[str, Any] = {}
    per_currency_country_charts: Dict[str, Dict[str, Any]] = {}

    all_countries = sorted({ct for ct, _ in by_country_ccy})
    for ct in all_countries:
        ct_trips = sorted(
            (t for t in trips if t["country"].lower() == ct.lower()),
            key=lambda x: (x["start_date"], x["end_date"]),
        )
        # Merge overlapping trip intervals so nested trips never double-count stay days
        merged_days = 0
        if ct_trips:
            m_start, m_end = ct_trips[0]["start_date"], ct_trips[0]["end_date"]
            for t in ct_trips[1:]:
                if t["start_date"] <= m_end:
                    if t["end_date"] > m_end:
                        m_end = t["end_date"]
                else:
                    merged_days += (m_end - m_start).days + 1
                    m_start, m_end = t["start_date"], t["end_date"]
            merged_days += (m_end - m_start).days + 1
        verified_days = merged_days
        ccy_breakdown: Dict[str, Any] = {}
        for (c_name, ccy_code), slot in sorted(by_country_ccy.items()):
            if c_name != ct:
                continue
            active_days = len(slot["active_dates"])
            eff_days = verified_days if verified_days > 0 else max(1, active_days)
            daily_avg = q2(slot["personal_net_spend"] / Decimal(eff_days))
            ccy_breakdown[ccy_code] = {
                "currency": ccy_code,
                "personal_net_spend": money_str(slot["personal_net_spend"]),
                "gross_outflow": money_str(slot["gross_outflow"]),
                "tx_count": slot["tx_count"],
                "foreign_currency_tx_count": slot["fx_tx_count"],
                "active_spending_days": active_days,
                "duration_days_used": eff_days,
                "daily_average_spend": money_str(daily_avg),
                "breakdown": {k: money_str(v) for k, v in slot["buckets"].items()},
                "transaction_ids": slot["transaction_ids"],
            }
            chart_slot = per_currency_country_charts.setdefault(
                ccy_code,
                {
                    "chart_type": "bar",
                    "title": f"Spending by Physical Country ({ccy_code} — Currency Isolated)",
                    "currency": ccy_code,
                    "countries": [],
                    "personal_net_values": [],
                    "daily_average_values": [],
                },
            )
            chart_slot["countries"].append(ct)
            chart_slot["personal_net_values"].append(money_str(slot["personal_net_spend"]))
            chart_slot["daily_average_values"].append(money_str(daily_avg))

        countries_out[ct] = {
            "country": ct,
            "verified_trip_days": verified_days if verified_days > 0 else None,
            "currencies": ccy_breakdown,
        }

    # Serialize trip summaries
    trips_out: List[Dict[str, Any]] = []
    for t in trips:
        dur_days = max(1, (t["end_date"] - t["start_date"]).days + 1)
        t_ccys: Dict[str, Any] = {}
        for ccy_code, slot in sorted(trip_stats[t["trip_id"]].items()):
            daily_avg = q2(slot["personal_net_spend"] / Decimal(dur_days))
            t_ccys[ccy_code] = {
                "currency": ccy_code,
                "personal_net_spend": money_str(slot["personal_net_spend"]),
                "gross_outflow": money_str(slot["gross_outflow"]),
                "daily_spend": money_str(daily_avg),
                "tx_count": slot["tx_count"],
                "breakdown": {k: money_str(v) for k, v in slot["buckets"].items()},
                "transaction_ids": slot["transaction_ids"],
            }
        trips_out.append(
            {
                "trip_id": t["trip_id"],
                "name": t["name"],
                "country": t["country"],
                "city": t["city"],
                "start_date": t["start_date"].isoformat(),
                "end_date": t["end_date"].isoformat(),
                "end_date_open": t["end_date_open"],
                "duration_days": dur_days,
                "boundary_source": t["boundary_source"],
                "currencies": t_ccys,
            }
        )

    # Optional disclosed FX-converted daily cost-of-living comparison ONLY if owner provided explicit rates
    fx_rates = fx_rates_override if fx_rates_override is not None else (dataset.config.get("fx_rates") or {})
    optional_col_comparison: Optional[Dict[str, Any]] = None
    if fx_rates and countries_out:
        # Find any target currency where every country has a direct or identity rate
        candidate_targets = sorted({k.split("->")[1] for k in fx_rates if "->" in k})
        for tgt in candidate_targets:
            rows = []
            ok_all = True
            for ct, cdata in countries_out.items():
                conv_daily_total = D_ZERO
                disclosed = []
                for ccy_code, bdata in cdata["currencies"].items():
                    d_amt = q2(bdata["daily_average_spend"])
                    if ccy_code == tgt:
                        conv_daily_total = q2(conv_daily_total + d_amt)
                        disclosed.append({"from": ccy_code, "rate": "1", "as_of": dataset.as_of_date.isoformat()})
                    else:
                        ri = fx_rates.get(f"{ccy_code}->{tgt}")
                        if isinstance(ri, dict) and ri.get("rate"):
                            rate_d = to_decimal(ri["rate"])
                            conv_daily_total = q2(conv_daily_total + q2(d_amt * rate_d))
                            disclosed.append(
                                {"from": ccy_code, "rate": str(rate_d), "as_of": str(ri.get("as_of") or "unspecified")}
                            )
                        else:
                            ok_all = False
                if ok_all:
                    rows.append(
                        {
                            "country": ct,
                            "converted_daily_average": money_str(conv_daily_total),
                            "target_currency": tgt,
                            "fx_rates_applied": disclosed,
                        }
                    )
            if ok_all and rows:
                optional_col_comparison = {
                    "target_currency": tgt,
                    "disclosed_basis": "explicit_owner_supplied_dated_fx_rates",
                    "countries": rows,
                }
                break

    return {
        "feature": "travel_expenditure_analysis",
        "as_of_date": dataset.as_of_date.isoformat(),
        "location_authority": "verified_physical_transaction_country_never_bank_country",
        "currency_isolation": "strict_per_currency_no_mixed_currency_sums",
        "countries": countries_out,
        "trips": trips_out,
        "unknown_country_transactions": unknown_country_txs,
        "optional_fx_converted_cost_of_living": optional_col_comparison,
        "charts": {
            "country_comparison_by_currency": per_currency_country_charts,
        },
    }
