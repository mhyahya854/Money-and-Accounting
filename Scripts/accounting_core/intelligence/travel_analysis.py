"""Feature 7 — Travel Expenditure Analysis (`travel_analysis.py`).

Analyzes expenditure strictly by verified physical transaction location (`tx.country`)
and verified local date/timestamp — NEVER substituting bank registration country, bank
displayed timezone, account currency, or merchant billing currency.

Reuses MIT-licensed Fava primitives (`fava_primitives.py`, upstream beancount/fava
`80e87ed`), Feature 1 canonical spending classification (`dataset.spending_effect`,
`personal_item_weights`, `spending._allocate_item_amounts`), Feature 2 point-in-time
slicing (`spending._slice_dataset_as_of`), Feature 4 validated FX handling
(`inflation._parse_validated_fx_rates`), and timezone/country helpers (`travel.py`).

Operates 100% read-only and offline with exact `Decimal` arithmetic (zero floats).
"""

from __future__ import annotations

import bisect
from collections import defaultdict
from dataclasses import dataclass, field
from datetime import date, datetime, time, timedelta, timezone
from decimal import Decimal
from typing import Any, Dict, List, Mapping, Optional, Sequence, Tuple

from ..money import money_str, to_decimal
from ..travel import (
    _extract_period_date,
    is_transit_country_label,
    is_transit_status,
    normalize_country_name,
    parse_country_aliases,
    parse_period_bound,
    resolve_tzinfo,
)
from .dataset import (
    D_ZERO,
    IntelligenceDataset,
    TxEntry,
    pct,
    personal_item_weights,
    q2,
    safe_div,
)
from .fava_primitives import (
    ONE_DAY,
    DatedSpendingEvent,
    Day,
    InvalidDateRangeError,
    SimpleCounterInventory,
    Tree,
    compute_cumulative_linechart,
    compute_interval_totals,
    dateranges,
    join_category_path,
    slice_entry_dates,
)
from .inflation import _parse_validated_fx_rates

_FOOD_BASIC_SUBCATEGORIES = frozenset(
    {"Groceries", "Fruit", "Vegetables", "Rice", "Grains", "Wheat", "Spices", "Meat", "Dairy", "Drinking Water"}
)
_PUBLIC_TRANSIT_SUBCATEGORIES = frozenset({"Bus", "Train"})
_LEGACY_BUCKET_KEYS = (
    "food", "transportation", "accommodation", "flights",
    "travel_charges", "currency_conversion_and_bank_charges", "other",
)
_TRAVEL_CATEGORY_KEYS = (
    "flights", "accommodation", "public_transportation", "taxis_and_ride_hailing",
    "other_transportation", "food_and_groceries", "travel_fees",
    "currency_conversion_fees", "other_bank_fees", "other_expenses",
)
_TRAVEL_TO_LEGACY_BUCKET: Dict[str, str] = {
    "flights": "flights",
    "accommodation": "accommodation",
    "public_transportation": "transportation",
    "taxis_and_ride_hailing": "transportation",
    "other_transportation": "transportation",
    "food_and_groceries": "food",
    "travel_fees": "travel_charges",
    "currency_conversion_fees": "currency_conversion_and_bank_charges",
    "other_bank_fees": "currency_conversion_and_bank_charges",
    "other_expenses": "other",
}


def _classify_granular_travel_bucket(category: str, subcategory: str, tx_type: str) -> str:
    """Map an approved catalog `(category, subcategory, tx_type)` into a travel bucket."""
    cat = (category or "").strip()
    sub = (subcategory or "").strip()
    if cat == "Travel":
        return "flights" if sub == "Flights" else ("accommodation" if sub == "Hotels" else "travel_fees")
    if cat == "Housing":
        return "accommodation"
    if cat == "Dining" or (cat == "Basic Needs" and sub in _FOOD_BASIC_SUBCATEGORIES):
        return "food_and_groceries"
    if cat == "Transportation":
        if sub in _PUBLIC_TRANSIT_SUBCATEGORIES:
            return "public_transportation"
        return "taxis_and_ride_hailing" if sub == "Taxi" else "other_transportation"
    if cat == "Financial Charges":
        return "currency_conversion_fees" if sub == "Conversion Fees" else "other_bank_fees"
    return "other_bank_fees" if tx_type == "financial_charge" else "other_expenses"


def _empty_travel_buckets() -> Dict[str, Decimal]:
    return {k: D_ZERO for k in _TRAVEL_CATEGORY_KEYS}


def _serialize_slot_buckets(travel_buckets: Mapping[str, Decimal]) -> Tuple[Dict[str, str], Dict[str, str]]:
    legacy = {k: D_ZERO for k in _LEGACY_BUCKET_KEYS}
    for gk, val in travel_buckets.items():
        if val != D_ZERO:
            legacy[_TRAVEL_TO_LEGACY_BUCKET[gk]] += val
    return (
        {k: money_str(legacy[k]) for k in _LEGACY_BUCKET_KEYS},
        {k: money_str(travel_buckets[k]) for k in _TRAVEL_CATEGORY_KEYS},
    )


@dataclass(slots=True)
class _TravelPeriod:
    """Validated, filter-independent travel stay, transit, or scheduled future trip."""

    internal_key: str
    trip_id: str
    name: str
    country: str
    city: Optional[str]
    period_kind: str  # confirmed_stay | transit | future_scheduled
    period_status: str  # confirmed_completed | open_ended | transit | scheduled_future
    boundary_source: str  # journal_travel_timeline | owner_config | journal_transit_timeline
    raw_start_date: date
    raw_end_date: Optional[date]
    canon_start: date
    canon_end: date
    win_start: date
    win_end: date
    in_query_window: bool
    start_utc: Optional[datetime]
    end_utc: Optional[datetime]
    end_date_open: bool
    clipped_by_canonical_start: bool
    clipped_by_query_window: bool
    arrival_day_partial: bool
    departure_day_partial: bool
    used_utc_date_fallback: bool
    timezone: Optional[str] = None
    utc_offset: Optional[str] = None
    from_country: Optional[str] = None
    to_country: Optional[str] = None
    has_duplicate_id_conflict: bool = False
    overlapping_trip_ids: List[str] = field(default_factory=list)
    date_history: List[Dict[str, Any]] = field(default_factory=list)


@dataclass(slots=True)
class _InferredPeriod:
    """Contiguous location period inferred solely from uncovered tx dates (never verified stay)."""

    period_id: str
    country: str
    start_date: date
    end_date: date
    in_query_window: bool


@dataclass(slots=True)
class _SpendSlot:
    """Single-currency exact-Decimal expenditure accumulator."""

    personal_net: Decimal = D_ZERO
    gross_outflow: Decimal = D_ZERO
    friend_shares_fronted: Decimal = D_ZERO
    refunds_applied: Decimal = D_ZERO
    unlinked_refunds_deducted: Decimal = D_ZERO
    friend_paid_personal_spend: Decimal = D_ZERO
    gifts_given_spend: Decimal = D_ZERO
    deposit_forfeitures_spend: Decimal = D_ZERO
    verified_stay_local_net: Decimal = D_ZERO
    unconfirmed_period_net: Decimal = D_ZERO
    prepaid_for_other_trips_net: Decimal = D_ZERO
    tx_count: int = 0
    fx_tx_count: int = 0
    active_dates: set[date] = field(default_factory=set)
    travel_buckets: Dict[str, Decimal] = field(default_factory=_empty_travel_buckets)
    tx_ids: List[str] = field(default_factory=list)
    tx_ids_total: int = 0


@dataclass(slots=True)
class _IntervalIndex:
    """O(log P + k) date/UTC interval lookup shared by confirmed stays and transit periods."""

    periods: List[_TravelPeriod]
    starts: List[date]
    max_ends: List[date]
    has_utc_bounds: bool

    @classmethod
    def build(cls, periods: Sequence[_TravelPeriod]) -> "_IntervalIndex":
        ordered = sorted(periods, key=lambda x: (x.canon_start, x.canon_end, x.internal_key))
        starts: List[date] = []
        max_ends: List[date] = []
        cur_max = date.min
        has_utc = False
        for p in ordered:
            starts.append(p.canon_start)
            if p.canon_end > cur_max:
                cur_max = p.canon_end
            max_ends.append(cur_max)
            if p.start_utc is not None:
                has_utc = True
        return cls(periods=ordered, starts=starts, max_ends=max_ends, has_utc_bounds=has_utc)

    def match(self, tx_date: date, tx_utc: Optional[datetime]) -> List[_TravelPeriod]:
        if not self.periods:
            return []
        use_utc = tx_utc is not None and self.has_utc_bounds
        search_d = tx_date + ONE_DAY if (use_utc and tx_date < date.max) else tx_date
        min_end = tx_date - ONE_DAY if (use_utc and tx_date > date.min) else tx_date
        idx = bisect.bisect_right(self.starts, search_d) - 1
        matches: List[_TravelPeriod] = []
        while idx >= 0 and self.max_ends[idx] >= min_end:
            p = self.periods[idx]
            if _period_contains_tx(p, tx_date, tx_utc):
                matches.append(p)
            idx -= 1
        return matches


def _period_contains_tx(p: _TravelPeriod, tx_date: date, tx_utc: Optional[datetime]) -> bool:
    """Check whether `(tx_date, tx_utc)` falls inside `p` using UTC when both are verified."""
    if tx_utc is not None and p.start_utc is not None and (p.end_utc is not None or p.end_date_open):
        return tx_utc >= p.start_utc and (p.end_utc is None or tx_utc <= p.end_utc) and (
            p.end_utc is not None or tx_date <= p.canon_end
        )
    return p.canon_start <= tx_date <= p.canon_end


def _can_append(buf: List[Any], cap: Optional[int]) -> bool:
    return cap is None or len(buf) < cap


def _merge_date_intervals_days(intervals: Sequence[Tuple[date, date]]) -> Tuple[int, List[Tuple[date, date]]]:
    """Merge closed `[start, end]` calendar intervals and return `(total_unique_days, merged)`."""
    if not intervals:
        return 0, []
    ordered = sorted(intervals)
    merged: List[Tuple[date, date]] = []
    cur_s, cur_e = ordered[0]
    total_days = 0
    for s, e in ordered[1:]:
        if s <= cur_e + ONE_DAY:
            if e > cur_e:
                cur_e = e
        else:
            merged.append((cur_s, cur_e))
            total_days += (cur_e - cur_s).days + 1
            cur_s, cur_e = s, e
    merged.append((cur_s, cur_e))
    total_days += (cur_e - cur_s).days + 1
    return total_days, merged


class _LocalResolvers:
    """Call-scoped caches eliminating repeated string, offset, and category parsing."""

    __slots__ = ("_aliases", "_canon", "_country_cache", "_tz_cache", "_cat_cache")

    def __init__(self, aliases: Mapping[str, str], canonical_display: Dict[str, str]) -> None:
        self._aliases = aliases
        self._canon = canonical_display
        self._country_cache: Dict[str, Tuple[str, bool]] = {}
        # Maps (utc_offset, local_timezone) -> (tzinfo, fixed_offset_timedelta_or_None)
        self._tz_cache: Dict[Tuple[Optional[str], Optional[str]], Tuple[Optional[Any], Optional[timedelta]]] = {}
        self._cat_cache: Dict[Tuple[str, str, str], Tuple[str, str]] = {}

    def resolve_country(self, raw: Optional[str]) -> Tuple[str, bool]:
        key = raw or ""
        cached = self._country_cache.get(key)
        if cached is not None:
            return cached
        is_tr = is_transit_country_label(key)
        norm = "" if is_tr else normalize_country_name(key, aliases=self._aliases, canonical_display=self._canon)
        res = (norm, is_tr)
        if len(self._country_cache) < 2048:
            self._country_cache[key] = res
        return res

    def resolve_tx_utc(self, tx: Any) -> Optional[datetime]:
        if tx.local_time is None:
            return None
        off = tx.utc_offset
        tzn = tx.local_timezone
        if not off and not tzn:
            return None
        tk = (off, tzn)
        cached = self._tz_cache.get(tk)
        if cached is None:
            tzinfo = resolve_tzinfo(tzn, off)
            fixed_td = tzinfo.utcoffset(None) if isinstance(tzinfo, timezone) else None
            cached = (tzinfo, fixed_td)
            if len(self._tz_cache) < 256:
                self._tz_cache[tk] = cached
        tzinfo, fixed_td = cached
        if tzinfo is None:
            return None
        if fixed_td is not None:
            # Fast exact UTC construction for fixed offsets (avoids double datetime allocation)
            return datetime.combine(tx.local_date, tx.local_time, tzinfo=timezone.utc) - fixed_td
        return datetime.combine(tx.local_date, tx.local_time, tzinfo=tzinfo).astimezone(timezone.utc)

    def resolve_cat(self, cat: str, sub: str, tx_type: str) -> Tuple[str, str]:
        ck = (cat, sub, tx_type)
        cached = self._cat_cache.get(ck)
        if cached is not None:
            return cached
        res = (join_category_path(cat, sub), _classify_granular_travel_bucket(cat, sub, tx_type))
        if len(self._cat_cache) < 1024:
            self._cat_cache[ck] = res
        return res


# =============================================================================
# Job 1: Filter-Independent Period Extraction, Validation & Overlap Detection
# =============================================================================


def _extract_periods_and_overlaps(
    dataset: IntelligenceDataset,
    *,
    effective_as_of: date,
    win_start: date,
    win_end: date,
    resolvers: _LocalResolvers,
) -> Tuple[
    List[_TravelPeriod],
    List[_TravelPeriod],
    List[_TravelPeriod],
    List[Dict[str, Any]],
    List[Dict[str, Any]],
    List[str],
    List[Dict[str, Any]],
    List[Dict[str, Any]],
    int,
]:
    """Extract & validate all confirmed stays, transits, and scheduled future trips."""
    confirmed_stays: List[_TravelPeriod] = []
    transit_periods: List[_TravelPeriod] = []
    future_trips: List[_TravelPeriod] = []
    period_issues: List[Dict[str, Any]] = []
    historical_excluded = 0

    def _add_record(
        *,
        source: str,
        raw_id: str,
        name: str,
        raw_country: Optional[str],
        city: Optional[str],
        raw_start_local: Optional[str],
        raw_start_utc: Optional[str],
        raw_end_local: Optional[str],
        raw_end_utc: Optional[str],
        tz_name: Optional[str],
        utc_offset: Optional[str],
        end_tz_name: Optional[str] = None,
        end_utc_offset: Optional[str] = None,
        is_transit: bool,
        confirmed_on_raw: Any,
        from_ctry: Optional[str] = None,
        to_ctry: Optional[str] = None,
        date_history: Optional[Sequence[Dict[str, Any]]] = None,
    ) -> None:
        nonlocal historical_excluded
        if confirmed_on_raw not in (None, ""):
            cd = _extract_period_date(str(confirmed_on_raw))
            if cd is None:
                period_issues.append({"source": source, "period_id": raw_id, "reason": "invalid_confirmed_on_date", "value": str(confirmed_on_raw)})
                return
            if cd > effective_as_of:
                return

        if is_transit:
            ctry = raw_country or "Transit"
        else:
            ctry, c_is_tr = resolvers.resolve_country(raw_country)
            if not ctry or c_is_tr:
                period_issues.append({"source": source, "period_id": raw_id, "reason": "missing_or_invalid_country"})
                return

        s_date, s_time, s_utc, s_has_time, s_utc_fb = parse_period_bound(
            raw_start_local, raw_start_utc, tz_name=tz_name, utc_offset=utc_offset
        )
        if s_date is None:
            period_issues.append({"source": source, "period_id": raw_id, "reason": "missing_or_invalid_start_date"})
            return

        has_raw_end = bool((raw_end_local not in (None, "") and str(raw_end_local).strip()) or (raw_end_utc not in (None, "") and str(raw_end_utc).strip()))
        e_date: Optional[date] = None
        e_time: Optional[time] = None
        e_utc: Optional[datetime] = None
        e_has_time = e_utc_fb = False
        if has_raw_end:
            e_date, e_time, e_utc, e_has_time, e_utc_fb = parse_period_bound(
                raw_end_local,
                raw_end_utc,
                tz_name=end_tz_name if end_tz_name is not None else tz_name,
                utc_offset=end_utc_offset if end_utc_offset is not None else utc_offset,
            )
            if e_date is None:
                period_issues.append({"source": source, "period_id": raw_id, "reason": "invalid_end_date"})
                return
            if (s_utc is not None and e_utc is not None and e_utc < s_utc) or (
                (s_utc is None or e_utc is None) and e_date < s_date
            ):
                period_issues.append({
                    "source": source, "period_id": raw_id, "country": ctry,
                    "start_date": s_date.isoformat(), "end_date": e_date.isoformat(),
                    "reason": "reversed_date_range",
                })
                return
            # Valid eastward International Date Line transit: UTC advances while local date steps back
            if is_transit and s_utc is not None and e_utc is not None and e_utc >= s_utc and e_date < s_date:
                s_date, e_date = e_date, s_date

        arr_partial = bool(s_has_time and s_time and s_time > time(0, 0, 0))
        if s_date > effective_as_of:
            if not is_transit:
                eff_fe = e_date if (e_date is not None and e_date >= s_date) else s_date
                future_trips.append(_TravelPeriod(
                    internal_key="", trip_id=raw_id, name=name, country=ctry, city=city,
                    period_kind="future_scheduled", period_status="scheduled_future", boundary_source=source,
                    raw_start_date=s_date, raw_end_date=e_date, canon_start=s_date, canon_end=eff_fe,
                    win_start=s_date, win_end=eff_fe, in_query_window=False,
                    start_utc=s_utc, end_utc=e_utc, end_date_open=e_date is None,
                    clipped_by_canonical_start=False, clipped_by_query_window=False,
                    arrival_day_partial=arr_partial,
                    departure_day_partial=bool(e_has_time and e_time and e_time < time(23, 59, 0)),
                    used_utc_date_fallback=s_utc_fb or e_utc_fb, timezone=tz_name, utc_offset=utc_offset,
                    date_history=list(date_history or ()),
                ))
            return

        if e_date is None or e_date > effective_as_of:
            end_open, vis_end, eff_end, eff_e_utc, dep_partial = True, None, effective_as_of, None, False
            p_status = "transit" if is_transit else "open_ended"
        else:
            end_open, vis_end, eff_end, eff_e_utc = False, e_date, e_date, e_utc
            dep_partial = bool(e_has_time and e_time and e_time < time(23, 59, 0))
            p_status = "transit" if is_transit else "confirmed_completed"

        cutoff_d = dataset.canonical_start_date
        if cutoff_d is not None and eff_end < cutoff_d:
            historical_excluded += 1
            return
        canon_s, canon_e = (max(s_date, cutoff_d) if cutoff_d is not None else s_date), eff_end
        if canon_e < canon_s:
            historical_excluded += 1
            return
        q_s, q_e = max(canon_s, win_start), min(canon_e, win_end)
        in_win = q_s <= q_e

        rec = _TravelPeriod(
            internal_key="", trip_id=raw_id, name=name, country=ctry, city=city,
            period_kind="transit" if is_transit else "confirmed_stay",
            period_status=p_status, boundary_source=source,
            raw_start_date=s_date, raw_end_date=vis_end, canon_start=canon_s, canon_end=canon_e,
            win_start=q_s if in_win else canon_s, win_end=q_e if in_win else canon_e,
            in_query_window=in_win, start_utc=s_utc, end_utc=eff_e_utc, end_date_open=end_open,
            clipped_by_canonical_start=bool(cutoff_d is not None and s_date < cutoff_d),
            clipped_by_query_window=in_win and (q_s > canon_s or q_e < canon_e),
            arrival_day_partial=arr_partial, departure_day_partial=dep_partial,
            used_utc_date_fallback=s_utc_fb or e_utc_fb, timezone=tz_name, utc_offset=utc_offset,
            from_country=from_ctry, to_country=to_ctry,
            date_history=list(date_history or ()),
        )
        (transit_periods if is_transit else confirmed_stays).append(rec)

    # 1. Journal LocationPeriods & TransitPeriods
    tl = dataset.travel_timeline if isinstance(dataset.travel_timeline, dict) else {}
    raw_lps = tl.get("LocationPeriods")
    if raw_lps is not None and not isinstance(raw_lps, list):
        period_issues.append({"source": "journal_travel_timeline", "reason": "malformed_location_periods_container"})
        raw_lps = []
    for idx, p in enumerate(raw_lps or [], start=1):
        if not isinstance(p, dict):
            period_issues.append({"source": "journal_travel_timeline", "index": idx, "reason": "malformed_period_entry"})
            continue
        is_tr = is_transit_status(p.get("Status")) or is_transit_status(p.get("PeriodType")) or is_transit_status(p.get("Type"))
        tid = str(p.get("PeriodID") or f"JTL-{idx:03d}").strip()
        raw_c = str(p.get("Country") or "").strip()
        norm_c, _ = resolvers.resolve_country(raw_c)
        city_v = str(p.get("City")).strip() if p.get("City") else None
        _add_record(
            source="journal_travel_timeline", raw_id=tid,
            name=f"{norm_c or raw_c}" + (f" ({city_v})" if city_v else "") if not is_tr else (f"In Transit ({raw_c})" if raw_c else f"In Transit ({tid})"),
            raw_country=f"In Transit ({raw_c})" if (is_tr and raw_c and not is_transit_country_label(raw_c)) else (raw_c or "Transit"),
            city=city_v, raw_start_local=p.get("From"), raw_start_utc=p.get("FromUTC"),
            raw_end_local=p.get("Until"), raw_end_utc=p.get("UntilUTC"),
            tz_name=p.get("Timezone") or p.get("CandidateFallbackTimezone"), utc_offset=p.get("UTCOffset"),
            is_transit=is_tr, confirmed_on_raw=p.get("ConfirmedOn") or p.get("RecordedAt") or p.get("confirmed_on"),
        )

    raw_tps = tl.get("TransitPeriods")
    if raw_tps is not None and not isinstance(raw_tps, list):
        period_issues.append({"source": "journal_transit_timeline", "reason": "malformed_transit_periods_container"})
        raw_tps = []
    for idx, tr in enumerate(raw_tps or [], start=1):
        if not isinstance(tr, dict):
            period_issues.append({"source": "journal_transit_timeline", "index": idx, "reason": "malformed_transit_entry"})
            continue
        dep = tr.get("Departure") if isinstance(tr.get("Departure"), dict) else {}
        arr = tr.get("Arrival") if isinstance(tr.get("Arrival"), dict) else {}
        dep_c = resolvers.resolve_country(dep.get("Country") or tr.get("FromCountry"))[0] or "?"
        arr_c = resolvers.resolve_country(arr.get("Country") or tr.get("ToCountry"))[0] or "?"
        tid = str(tr.get("TransitID") or f"TR-{idx:03d}").strip()
        lbl = f"In Transit ({dep_c} -> {arr_c})"
        _add_record(
            source="journal_transit_timeline", raw_id=tid, name=lbl, raw_country=lbl, city=None,
            raw_start_local=dep.get("Time") or dep.get("LocalTime") or dep.get("TimeLocal") or tr.get("From"),
            raw_start_utc=dep.get("TimeUTC") or tr.get("FromUTC"),
            raw_end_local=arr.get("Time") or arr.get("LocalTime") or arr.get("TimeLocal") or tr.get("Until"),
            raw_end_utc=arr.get("TimeUTC") or tr.get("UntilUTC"),
            tz_name=dep.get("Timezone"), utc_offset=dep.get("UTCOffset"),
            end_tz_name=arr.get("Timezone"), end_utc_offset=arr.get("UTCOffset"),
            is_transit=True, confirmed_on_raw=tr.get("ConfirmedOn") or tr.get("RecordedAt") or tr.get("confirmed_on"),
            from_ctry=dep_c if dep_c != "?" else None, to_ctry=arr_c if arr_c != "?" else None,
        )

    # 2. Owner-confirmed travel_trips
    cfg = dataset.config if isinstance(dataset.config, dict) else {}
    raw_cfg = cfg.get("travel_trips")
    if raw_cfg is not None and not isinstance(raw_cfg, list):
        period_issues.append({"source": "owner_config", "reason": "malformed_travel_trips_container"})
        raw_cfg = []
    for idx, cfg_t in enumerate(raw_cfg or [], start=1):
        if not isinstance(cfg_t, dict):
            period_issues.append({"source": "owner_config", "index": idx, "reason": "malformed_trip_entry"})
            continue
        is_tr = is_transit_status(cfg_t.get("status")) or is_transit_status(cfg_t.get("trip_type"))
        tid = str(cfg_t.get("trip_id") or f"TRIP-{idx:03d}").strip()
        raw_c = str(cfg_t.get("country") or "").strip()
        norm_c = resolvers.resolve_country(raw_c)[0] or raw_c
        city_v = str(cfg_t.get("city")).strip() if cfg_t.get("city") else None
        _add_record(
            source="owner_config", raw_id=tid,
            name=str(cfg_t.get("name") or f"{norm_c} Trip ({cfg_t.get('start_date') or ''})").strip(),
            raw_country=raw_c if is_tr else norm_c, city=city_v,
            raw_start_local=cfg_t.get("start_date") or cfg_t.get("start_datetime"), raw_start_utc=cfg_t.get("start_utc"),
            raw_end_local=cfg_t.get("end_date") or cfg_t.get("end_datetime"), raw_end_utc=cfg_t.get("end_utc"),
            tz_name=cfg_t.get("timezone"), utc_offset=cfg_t.get("utc_offset"),
            is_transit=is_tr, confirmed_on_raw=cfg_t.get("confirmed_on") or cfg_t.get("added_date"),
            date_history=[dict(dh) for dh in (cfg_t.get("date_history") or ()) if isinstance(dh, dict)],
        )

    # 3. Deterministic sort, duplicate ID detection & sweep-line overlap/IDL analysis
    confirmed_stays.sort(key=lambda p: (p.canon_start, p.canon_end, p.trip_id, p.boundary_source))
    transit_periods.sort(key=lambda p: (p.canon_start, p.canon_end, p.trip_id))
    future_trips.sort(key=lambda p: (p.raw_start_date, p.trip_id))

    id_counts: Dict[str, int] = defaultdict(int)
    for p in (*confirmed_stays, *future_trips):
        id_counts[p.trip_id] += 1
    duplicate_trip_ids = sorted(tid for tid, cnt in id_counts.items() if cnt > 1)
    dup_set = set(duplicate_trip_ids)
    for tid in duplicate_trip_ids:
        period_issues.append({"trip_id": tid, "count": id_counts[tid], "reason": "duplicate_trip_identifier"})

    seen_occ: Dict[str, int] = defaultdict(int)
    for p in confirmed_stays:
        seen_occ[p.trip_id] += 1
        p.internal_key = f"{p.trip_id}#{seen_occ[p.trip_id]}" if p.trip_id in dup_set else p.trip_id
        p.has_duplicate_id_conflict = p.trip_id in dup_set
    for p in future_trips:
        seen_occ[p.trip_id] += 1
        p.internal_key = f"FUT::{p.trip_id}#{seen_occ[p.trip_id]}"
        p.has_duplicate_id_conflict = p.trip_id in dup_set
    for idx, tr in enumerate(transit_periods, start=1):
        tr.internal_key = f"TR::{tr.trip_id}#{idx}"

    overlapping_periods: List[Dict[str, Any]] = []
    same_day_transitions: List[Dict[str, Any]] = []
    date_line_crossings: List[Dict[str, Any]] = []
    active: List[_TravelPeriod] = []

    for cur in confirmed_stays:
        active = [a for a in active if a.canon_end >= cur.canon_start - ONE_DAY]
        for prev in active:
            same_country = prev.country.lower() == cur.country.lower()
            both_utc = (
                prev.start_utc is not None and cur.start_utc is not None
                and (prev.end_utc is not None or prev.end_date_open)
                and (cur.end_utc is not None or cur.end_date_open)
            )
            if both_utc:
                prev_before = prev.end_utc is not None and (prev.end_utc <= cur.start_utc if not same_country else prev.end_utc < cur.start_utc)
                cur_before = cur.end_utc is not None and (cur.end_utc <= prev.start_utc if not same_country else cur.end_utc < prev.start_utc)
                if prev_before or cur_before:
                    earlier, later = (prev, cur) if prev_before else (cur, prev)
                    if not same_country:
                        if later.canon_start < earlier.canon_end:
                            date_line_crossings.append({
                                "from_trip_id": earlier.trip_id, "from_country": earlier.country,
                                "from_local_end": earlier.canon_end.isoformat(),
                                "to_trip_id": later.trip_id, "to_country": later.country,
                                "to_local_start": later.canon_start.isoformat(),
                                "verified_utc_gap_minutes": int((later.start_utc - earlier.end_utc).total_seconds() // 60)
                                if (later.start_utc and earlier.end_utc) else None,
                            })
                        elif earlier.canon_end == later.canon_start:
                            same_day_transitions.append({
                                "date": earlier.canon_end.isoformat(), "from_country": earlier.country,
                                "to_country": later.country, "from_trip_id": earlier.trip_id,
                                "to_trip_id": later.trip_id, "utc_disambiguated": True,
                            })
                    continue

            ov_s, ov_e = max(prev.canon_start, cur.canon_start), min(prev.canon_end, cur.canon_end)
            if ov_s > ov_e:
                continue
            if not same_country and not both_utc and ov_s == ov_e and (prev.canon_end == cur.canon_start or cur.canon_end == prev.canon_start):
                same_day_transitions.append({
                    "date": ov_s.isoformat(), "from_country": prev.country, "to_country": cur.country,
                    "from_trip_id": prev.trip_id, "to_trip_id": cur.trip_id, "utc_disambiguated": False,
                })
                continue

            prev.overlapping_trip_ids.append(cur.trip_id)
            cur.overlapping_trip_ids.append(prev.trip_id)
            overlapping_periods.append({
                "trip_id_a": prev.trip_id, "country_a": prev.country,
                "trip_id_b": cur.trip_id, "country_b": cur.country,
                "overlap_start": ov_s.isoformat(), "overlap_end": ov_e.isoformat(),
                "overlap_days": (ov_e - ov_s).days + 1,
                "overlap_type": "same_country_overlapping_stays" if same_country else "conflicting_multi_country_overlap",
            })
        active.append(cur)

    return (
        confirmed_stays, transit_periods, future_trips, period_issues,
        overlapping_periods, duplicate_trip_ids, same_day_transitions,
        date_line_crossings, historical_excluded,
    )


# =============================================================================
# Job 2: Verified Config Trip Attribution Links & Inferred Period Grouping
# =============================================================================


def _parse_config_trip_links(
    cfg: Mapping[str, Any],
    trips_by_id: Mapping[str, _TravelPeriod],
    dup_set: set[str],
    effective_as_of: date,
) -> Tuple[Dict[str, Tuple[_TravelPeriod, str, str]], set[str], List[Dict[str, Any]]]:
    """Validate explicit config-level `transaction_id -> (trip, source, reason)` links."""
    raw_links: List[Tuple[str, str, Optional[str], str, str]] = []
    issues: List[Dict[str, Any]] = []

    for key_name in ("trip_expense_links", "trip_attributions"):
        raw_list = cfg.get(key_name)
        if raw_list is not None and not isinstance(raw_list, list):
            issues.append({"source": key_name, "reason": "malformed_trip_links_container"})
            continue
        for idx, item in enumerate(raw_list or [], start=1):
            if not isinstance(item, dict):
                issues.append({"source": key_name, "index": idx, "reason": "malformed_trip_link_entry"})
                continue
            tx_id = str(item.get("transaction_id") or "").strip()
            t_id = str(item.get("trip_id") or "").strip()
            conf = item.get("confirmed_on") or item.get("added_date")
            if not tx_id or not t_id:
                issues.append({"source": key_name, "index": idx, "reason": "missing_transaction_or_trip_id"})
                continue
            raw_links.append((tx_id, t_id, str(conf) if conf not in (None, "") else None, key_name, str(item.get("reason") or "owner_confirmed_trip_link").strip()))

    raw_cfg_trips = cfg.get("travel_trips")
    if isinstance(raw_cfg_trips, list):
        for idx, cfg_t in enumerate(raw_cfg_trips, start=1):
            if not isinstance(cfg_t, dict) or not isinstance(cfg_t.get("attributed_transaction_ids"), list):
                continue
            t_id = str(cfg_t.get("trip_id") or f"TRIP-{idx:03d}").strip()
            conf = cfg_t.get("confirmed_on") or cfg_t.get("added_date")
            for raw_tid in cfg_t["attributed_transaction_ids"]:
                tx_id = str(raw_tid or "").strip()
                if tx_id:
                    raw_links.append((tx_id, t_id, str(conf) if conf not in (None, "") else None, "travel_trips_config", "owner_confirmed_trip_attribution"))

    resolved: Dict[str, Tuple[_TravelPeriod, str, str]] = {}
    conflicted: set[str] = set()
    for tx_id, t_id, conf_raw, src, reason in raw_links:
        if conf_raw is not None:
            cd = _extract_period_date(conf_raw)
            if cd is None:
                issues.append({"transaction_id": tx_id, "trip_id": t_id, "source": src, "reason": "invalid_link_confirmed_on"})
                continue
            if cd > effective_as_of:
                continue
        if t_id in dup_set:
            issues.append({"transaction_id": tx_id, "trip_id": t_id, "source": src, "reason": "ambiguous_duplicate_target_trip_id"})
            continue
        target = trips_by_id.get(t_id)
        if target is None:
            issues.append({"transaction_id": tx_id, "trip_id": t_id, "source": src, "reason": "unknown_target_trip_id"})
            continue
        if tx_id in conflicted:
            continue
        existing = resolved.get(tx_id)
        if existing is not None and existing[0].internal_key != target.internal_key:
            issues.append({"transaction_id": tx_id, "trip_ids": [existing[0].trip_id, target.trip_id], "reason": "conflicting_trip_attribution"})
            resolved.pop(tx_id, None)
            conflicted.add(tx_id)
            continue
        resolved[tx_id] = (target, src, reason)
    return resolved, conflicted, issues


def _resolve_tx_verified_link(
    tx: Any,
    config_links: Mapping[str, Tuple[_TravelPeriod, str, str]],
    conflicted_tx_ids: set[str],
    trips_by_id: Mapping[str, _TravelPeriod],
    dup_set: set[str],
    issues: List[Dict[str, Any]],
) -> Optional[Tuple[_TravelPeriod, str, str]]:
    """Combine config trip links with verified per-tx metadata without an extra dataset scan."""
    tx_id = tx.transaction_id
    if tx_id in conflicted_tx_ids:
        return None
    cfg_link = config_links.get(tx_id)
    prov_tid = None
    if tx.owner_approval and isinstance(tx.owner_approval, dict):
        prov_tid = tx.owner_approval.get("trip_id")
    if not prov_tid and tx.metadata_provenance and isinstance(tx.metadata_provenance, dict):
        prov_tid = tx.metadata_provenance.get("trip_id")
    if not prov_tid:
        return cfg_link

    t_id = str(prov_tid).strip()
    if t_id in dup_set:
        issues.append({"transaction_id": tx_id, "trip_id": t_id, "source": "verified_tx_metadata", "reason": "ambiguous_duplicate_target_trip_id"})
        return cfg_link
    target = trips_by_id.get(t_id)
    if target is None:
        issues.append({"transaction_id": tx_id, "trip_id": t_id, "source": "verified_tx_metadata", "reason": "unknown_target_trip_id"})
        return cfg_link
    if cfg_link is not None and cfg_link[0].internal_key != target.internal_key:
        issues.append({"transaction_id": tx_id, "trip_ids": [cfg_link[0].trip_id, target.trip_id], "reason": "conflicting_trip_attribution"})
        conflicted_tx_ids.add(tx_id)
        return None
    return (target, "verified_tx_metadata", "verified_transaction_trip_metadata")


def _build_inferred_periods_from_uncovered(
    uncovered: List[Tuple[date, time, str, str]],
    win_start: date,
    win_end: date,
) -> List[_InferredPeriod]:
    """Group uncovered `(date, time, tx_id, country)` records into filter-independent inferred stays."""
    if not uncovered:
        return []
    uncovered.sort(key=lambda x: (x[0], x[1], x[2]))
    periods: List[_InferredPeriod] = []
    cur_c, cur_s, cur_e = uncovered[0][3], uncovered[0][0], uncovered[0][0]
    for d, _t, _tid, c in uncovered[1:]:
        if c.lower() == cur_c.lower():
            if d > cur_e:
                cur_e = d
        else:
            periods.append(_InferredPeriod(
                period_id=f"INFERRED-{len(periods) + 1:03d}", country=cur_c,
                start_date=cur_s, end_date=cur_e, in_query_window=not (cur_e < win_start or cur_s > win_end),
            ))
            cur_c, cur_s, cur_e = c, d, d
    periods.append(_InferredPeriod(
        period_id=f"INFERRED-{len(periods) + 1:03d}", country=cur_c,
        start_date=cur_s, end_date=cur_e, in_query_window=not (cur_e < win_start or cur_s > win_end),
    ))
    return periods


# =============================================================================
# Job 3: Single-Pass Transaction Scanner (Zero Redundant Scans or Eager Dicts)
# =============================================================================


def _apply_slot(
    s: _SpendSlot,
    tx: Any,
    eff: Any,
    is_fx_tx: bool,
    line_specs: Sequence[Tuple[str, str, Decimal]],
    cap: Optional[int],
) -> None:
    net = eff.personal_net_spend
    s.personal_net += net
    s.gross_outflow += eff.gross_outflow
    s.friend_shares_fronted += eff.friend_share
    s.refunds_applied += eff.refunded_amount
    tt = tx.transaction_type
    if tt == "shared_payment_friend_paid":
        s.friend_paid_personal_spend += net
    elif tt in ("gift_monetary_given", "gift_physical_given"):
        s.gifts_given_spend += net
    elif tt == "deposit_forfeited":
        s.deposit_forfeitures_spend += net
    s.tx_count += 1
    if is_fx_tx:
        s.fx_tx_count += 1
    s.active_dates.add(tx.local_date)
    buckets = s.travel_buckets
    for _leaf_path, g_bucket, it_net in line_specs:
        if it_net != D_ZERO:
            buckets[g_bucket] += it_net
    s.tx_ids_total += 1
    if _can_append(s.tx_ids, cap):
        s.tx_ids.append(tx.transaction_id)


@dataclass(slots=True)
class _ScanState:
    """Compact container holding all single-pass Feature 7 accumulators."""

    by_currency: Dict[str, _SpendSlot]
    by_country_ccy: Dict[Tuple[str, str], _SpendSlot]
    by_country_tree: Dict[str, Dict[str, SimpleCounterInventory]]
    overall_leaf_net: Dict[str, SimpleCounterInventory]
    by_cycle: Dict[str, Dict[str, Dict[str, Any]]]
    by_year: Dict[str, Dict[int, Dict[str, Any]]]
    by_account: Dict[str, Dict[str, Dict[str, Any]]]
    trip_in_stats: Dict[str, Dict[str, _SpendSlot]]
    trip_prepaid_stats: Dict[str, Dict[str, _SpendSlot]]
    trip_day_totals: Dict[str, Dict[Tuple[date, str], List[Decimal]]]
    trip_prepaid_refs: Dict[str, List[Dict[str, Any]]]
    trip_prepaid_counts: Dict[str, int]
    trip_leaf_net: Dict[str, Dict[str, SimpleCounterInventory]]
    transit_period_stats: Dict[str, Dict[str, _SpendSlot]]
    transit_totals: Dict[str, _SpendSlot]
    unknown_totals: Dict[str, _SpendSlot]
    ambiguous_totals: Dict[str, _SpendSlot]
    unassigned_totals: Dict[str, _SpendSlot]
    unknown_txs: List[Dict[str, Any]]
    transit_txs: List[Dict[str, Any]]
    ambiguous_txs: List[Dict[str, Any]]
    unassigned_txs: List[Dict[str, Any]]
    unknown_tot: int
    transit_tot: int
    ambiguous_tot: int
    unassigned_tot: int
    excluded_movements: Dict[str, Dict[str, Dict[str, Any]]]
    cross_country_events: List[Dict[str, Any]]
    cross_currency_refunds: List[Dict[str, Any]]
    timestamp_notices: List[Dict[str, Any]]
    bank_date_shifts: int
    aliases_applied: int
    daily_ccy_totals: Dict[Tuple[date, str], List[Decimal]]
    day_countries: Dict[date, set[str]]
    day_country_net: Dict[Tuple[date, str, str], Decimal]
    inferred_periods: List[_InferredPeriod]
    inferred_stats: Dict[str, Dict[str, _SpendSlot]]


def _scan_travel_entries(
    *,
    effective_ds: IntelligenceDataset,
    filtered_entries: Sequence[TxEntry],
    effective_as_of: date,
    win_start: date,
    win_end: date,
    is_unfiltered_canon: bool,
    resolvers: _LocalResolvers,
    confirmed_stays: Sequence[_TravelPeriod],
    future_trips: Sequence[_TravelPeriod],
    transit_periods: Sequence[_TravelPeriod],
    confirmed_by_ctry: Mapping[str, _IntervalIndex],
    transit_index: _IntervalIndex,
    trips_by_id: Mapping[str, _TravelPeriod],
    dup_set: set[str],
    config_links: Mapping[str, Tuple[_TravelPeriod, str, str]],
    conflicted_link_txs: set[str],
    attribution_issues: List[Dict[str, Any]],
    target_trip_filter_key: Optional[str],
    max_drilldown_refs: Optional[int],
    allocate_fn: Any,
) -> _ScanState:
    """Scan filtered canonical transactions once into pre-aggregated exact-Decimal accumulators."""
    unlinked_refund_ids = {e.tx.transaction_id for e in effective_ds.unlinked_refunds}
    tx_by_id_cache: Optional[Dict[str, TxEntry]] = None

    def _lookup_tx(tid: str) -> Optional[TxEntry]:
        nonlocal tx_by_id_cache
        if tx_by_id_cache is None:
            tx_by_id_cache = {e.tx.transaction_id: e for e in effective_ds.canonical_entries}
        return tx_by_id_cache.get(tid)

    by_currency: Dict[str, _SpendSlot] = {}
    by_country_ccy: Dict[Tuple[str, str], _SpendSlot] = {}
    by_country_tree: Dict[str, Dict[str, SimpleCounterInventory]] = defaultdict(lambda: defaultdict(SimpleCounterInventory))
    overall_leaf_net: Dict[str, SimpleCounterInventory] = defaultdict(SimpleCounterInventory)
    by_cycle: Dict[str, Dict[str, Dict[str, Any]]] = defaultdict(dict)
    by_year: Dict[str, Dict[int, Dict[str, Any]]] = defaultdict(dict)
    by_account: Dict[str, Dict[str, Dict[str, Any]]] = defaultdict(dict)

    trip_in_stats: Dict[str, Dict[str, _SpendSlot]] = {p.internal_key: {} for p in confirmed_stays}
    trip_prepaid_stats: Dict[str, Dict[str, _SpendSlot]] = {p.internal_key: {} for p in (*confirmed_stays, *future_trips)}
    trip_day_totals: Dict[str, Dict[Tuple[date, str], List[Decimal]]] = defaultdict(dict)
    trip_prepaid_refs: Dict[str, List[Dict[str, Any]]] = defaultdict(list)
    trip_prepaid_counts: Dict[str, int] = defaultdict(int)
    trip_leaf_net: Dict[str, Dict[str, SimpleCounterInventory]] = defaultdict(lambda: defaultdict(SimpleCounterInventory))
    transit_period_stats: Dict[str, Dict[str, _SpendSlot]] = {p.internal_key: {} for p in transit_periods}

    transit_totals: Dict[str, _SpendSlot] = {}
    unknown_totals: Dict[str, _SpendSlot] = {}
    ambiguous_totals: Dict[str, _SpendSlot] = {}
    unassigned_totals: Dict[str, _SpendSlot] = {}

    unknown_txs: List[Dict[str, Any]] = []
    transit_txs: List[Dict[str, Any]] = []
    ambiguous_txs: List[Dict[str, Any]] = []
    unassigned_txs: List[Dict[str, Any]] = []
    unknown_tot = transit_tot = ambiguous_tot = unassigned_tot = 0

    excluded_movements: Dict[str, Dict[str, Dict[str, Any]]] = defaultdict(dict)
    seen_transfer_ccys: set[Tuple[str, str]] = set()
    cross_country_events: List[Dict[str, Any]] = []
    seen_cross_country_pairs: set[Tuple[str, str]] = set()
    cross_currency_refunds: List[Dict[str, Any]] = []
    timestamp_notices: List[Dict[str, Any]] = []
    bank_date_shifts = aliases_applied = 0

    daily_ccy_totals: Dict[Tuple[date, str], List[Decimal]] = {}
    day_countries: Dict[date, set[str]] = defaultdict(set)
    day_country_net: Dict[Tuple[date, str, str], Decimal] = defaultdict(lambda: D_ZERO)
    uncovered_records: List[Tuple[date, Any, str, str]] = []
    unassigned_country_spends: List[Tuple[str, Any, Any, bool, List[Tuple[str, str, Decimal]]]] = []

    def _slot(mapping: Dict[Any, _SpendSlot], key: Any) -> _SpendSlot:
        s = mapping.get(key)
        if s is None:
            s = _SpendSlot()
            mapping[key] = s
        return s

    def _add_excl(ccy: str, bucket: str, amount: Decimal, tx_id: str) -> None:
        b = excluded_movements[ccy].get(bucket)
        if b is None:
            b = {"amount": D_ZERO, "tx_count": 0, "tx_ids": []}
            excluded_movements[ccy][bucket] = b
        b["amount"] += amount
        b["tx_count"] += 1
        if _can_append(b["tx_ids"], max_drilldown_refs):
            b["tx_ids"].append(tx_id)

    def _dim(store: Dict[Any, Dict[str, Any]], key: Any, init: Dict[str, Any]) -> Dict[str, Any]:
        rec = store.get(key)
        if rec is None:
            rec = {**init, "personal_net": D_ZERO, "gross_outflow": D_ZERO, "tx_count": 0, "countries": set()}
            store[key] = rec
        return rec

    def _add_day_pair(store: Dict[Tuple[date, str], List[Decimal]], d_val: date, ccy_code: str, net_v: Decimal, gross_v: Decimal) -> None:
        pair = store.get((d_val, ccy_code))
        if pair is None:
            store[(d_val, ccy_code)] = [net_v, gross_v]
        else:
            pair[0] += net_v
            pair[1] += gross_v

    def _record_cross_country_refund(ref_tx: Any, orig_tx: Any, ref_ctry: str, orig_ctry: str, ccy_code: str, amount: Decimal) -> None:
        pair = (ref_tx.transaction_id, orig_tx.transaction_id)
        if pair in seen_cross_country_pairs:
            return
        seen_cross_country_pairs.add(pair)
        if _can_append(cross_country_events, max_drilldown_refs):
            cross_country_events.append({
                "event_type": ref_tx.transaction_type, "refund_tx_id": ref_tx.transaction_id,
                "refund_date": ref_tx.local_date.isoformat(), "refund_country": ref_ctry,
                "original_tx_id": orig_tx.transaction_id, "original_country": orig_ctry,
                "currency": ccy_code, "amount": money_str(amount),
                "accounting_effect": "Linked refund reduced original_country net consumption via canonical spending classification; refund_country consumption unaffected.",
            })

    has_any_transit = bool(transit_periods)
    excl_bucket_map = {
        "income": "income",
        "loan": "loan_principal",
        "deposit": "refundable_deposits",
        "gift_received": "gifts_received",
        "in_transit": "in_transit_transfers",
        "pending_refund": "pending_refunds",
    }

    for entry in filtered_entries:
        tx = entry.tx
        ccy = tx.currency.upper()
        eff = effective_ds.spending_effect(entry)
        mc = eff.movement_class

        if is_unfiltered_canon and mc != "spending" and tx.country:
            nc, n_tr = resolvers.resolve_country(tx.country)
            if nc and not n_tr:
                c_idx = confirmed_by_ctry.get(nc.lower())
                tu = resolvers.resolve_tx_utc(tx) if ((c_idx and c_idx.has_utc_bounds) or transit_index.has_utc_bounds) else None
                if not (c_idx and c_idx.match(tx.local_date, tu)) and not (tu is not None and has_any_transit and transit_index.match(tx.local_date, tu)):
                    uncovered_records.append((tx.local_date, tx.ordering_time_key(), tx.transaction_id, nc))

        if mc == "transfer":
            tk = (tx.transaction_id, ccy)
            if tk not in seen_transfer_ccys:
                seen_transfer_ccys.add(tk)
                b_name = "cash_withdrawals" if tx.transaction_type == "cash_withdrawal" else (
                    "currency_exchanges" if tx.transaction_type == "currency_exchange" else "internal_transfers"
                )
                _add_excl(ccy, b_name, eff.non_expenditure_amount, tx.transaction_id)
            continue
        if mc in excl_bucket_map:
            _add_excl(ccy, excl_bucket_map[mc], eff.non_expenditure_amount, tx.transaction_id)
            continue
        if mc == "reimbursement":
            _add_excl(ccy, "reimbursements_and_advances", eff.non_expenditure_amount, tx.transaction_id)
            if tx.related_transaction_ids and _can_append(cross_country_events, max_drilldown_refs):
                rep_c = resolvers.resolve_country(tx.country)[0] or "Unknown"
                for rid in tx.related_transaction_ids:
                    orig_e = _lookup_tx(rid)
                    if orig_e is not None:
                        orig_c = resolvers.resolve_country(orig_e.tx.country)[0] or "Unknown"
                        if orig_c.lower() != rep_c.lower():
                            cross_country_events.append({
                                "event_type": tx.transaction_type, "settlement_tx_id": tx.transaction_id,
                                "settlement_date": tx.local_date.isoformat(), "settlement_country": rep_c,
                                "original_tx_id": orig_e.tx.transaction_id, "original_country": orig_c,
                                "currency": ccy, "amount": money_str(eff.non_expenditure_amount),
                                "accounting_effect": "Consumption remained in original_country; cash settlement excluded from settlement_country expenditure.",
                            })
                        break
            continue
        if mc == "refund":
            _add_excl(ccy, "refunds_received", eff.refunded_amount, tx.transaction_id)
            if tx.transaction_id not in unlinked_refund_ids:
                ref_c = resolvers.resolve_country(tx.country)[0] or "Unknown"
                for rid in tx.related_transaction_ids:
                    orig_e = _lookup_tx(rid)
                    if orig_e is not None:
                        orig_c = resolvers.resolve_country(orig_e.tx.country)[0] or "Unknown"
                        if orig_e.tx.currency.upper() != ccy:
                            if _can_append(cross_currency_refunds, max_drilldown_refs):
                                cross_currency_refunds.append({
                                    "refund_tx_id": tx.transaction_id, "refund_currency": ccy,
                                    "refund_amount": money_str(eff.refunded_amount),
                                    "original_tx_id": orig_e.tx.transaction_id, "original_currency": orig_e.tx.currency.upper(),
                                    "note": "Linked refund currency differs from original purchase currency; not subtracted across currencies.",
                                })
                        elif orig_c.lower() != ref_c.lower():
                            _record_cross_country_refund(tx, orig_e.tx, ref_c, orig_c, ccy, eff.refunded_amount)
                        break
                continue
            if target_trip_filter_key is not None:
                continue
            ref_c, ref_is_tr = resolvers.resolve_country(tx.country)
            _slot(by_currency, ccy).unlinked_refunds_deducted += eff.refunded_amount
            by_currency[ccy].personal_net -= eff.refunded_amount
            _slot(unassigned_totals, ccy).unlinked_refunds_deducted += eff.refunded_amount
            unassigned_totals[ccy].personal_net -= eff.refunded_amount
            if ref_is_tr:
                _slot(transit_totals, ccy).unlinked_refunds_deducted += eff.refunded_amount
                transit_totals[ccy].personal_net -= eff.refunded_amount
            elif not ref_c:
                _slot(unknown_totals, ccy).unlinked_refunds_deducted += eff.refunded_amount
                unknown_totals[ccy].personal_net -= eff.refunded_amount
            else:
                cs = _slot(by_country_ccy, (ref_c, ccy))
                cs.unlinked_refunds_deducted += eff.refunded_amount
                cs.personal_net -= eff.refunded_amount
                day_countries[tx.local_date].add(ref_c)
                day_country_net[(tx.local_date, ref_c, ccy)] -= eff.refunded_amount
            cyc_key = tx.income_cycle.strip() or "Unspecified Cycle"
            _dim(by_cycle[ccy], cyc_key, {"income_cycle": cyc_key})["personal_net"] -= eff.refunded_amount
            _dim(by_year[ccy], tx.local_date.year, {"year": tx.local_date.year})["personal_net"] -= eff.refunded_amount
            _dim(by_account[ccy], tx.account_id, {"account_id": tx.account_id, "account_display": tx.account_display_name})["personal_net"] -= eff.refunded_amount
            _add_day_pair(daily_ccy_totals, tx.local_date, ccy, -eff.refunded_amount, D_ZERO)
            continue

        # --- Spending transaction ---
        raw_country = (tx.country or "").strip()
        phys_country, explicit_is_transit = resolvers.resolve_country(raw_country)
        if phys_country and raw_country and phys_country.lower() != raw_country.lower():
            aliases_applied += 1
        if tx.bank_timestamp:
            b_d = _extract_period_date(tx.bank_timestamp)
            if b_d is not None and b_d != tx.local_date:
                bank_date_shifts += 1

        c_idx = confirmed_by_ctry.get(phys_country.lower()) if phys_country else None
        need_utc = has_any_transit or (c_idx is not None and c_idx.has_utc_bounds)
        tx_utc = resolvers.resolve_tx_utc(tx) if need_utc else None

        if eff.refunded_amount > D_ZERO and phys_country:
            for ref_e in effective_ds.refunds_by_original_tx.get(tx.transaction_id, ()):
                if ref_e.tx.local_date <= effective_as_of and ref_e.tx.currency.upper() == ccy:
                    rc = resolvers.resolve_country(ref_e.tx.country)[0] or "Unknown"
                    if rc.lower() != phys_country.lower():
                        _record_cross_country_refund(ref_e.tx, tx, rc, phys_country, ccy, q2(ref_e.tx.verified_total))

        matched_transit: Optional[_TravelPeriod] = None
        if explicit_is_transit:
            tr_m = transit_index.match(tx.local_date, tx_utc)
            matched_transit = tr_m[0] if len(tr_m) == 1 else None
            loc_kind = "transit"
        elif not phys_country:
            if tx_utc is not None and has_any_transit:
                tr_m = transit_index.match(tx.local_date, tx_utc)
                matched_transit = tr_m[0] if len(tr_m) == 1 else None
            loc_kind = "transit" if matched_transit is not None else "unknown"
        else:
            loc_kind = "country"
            if tx_utc is not None and has_any_transit:
                tr_m = transit_index.match(tx.local_date, tx_utc)
                if len(tr_m) == 1 and _can_append(timestamp_notices, max_drilldown_refs):
                    timestamp_notices.append({
                        "transaction_id": tx.transaction_id, "local_date": tx.local_date.isoformat(),
                        "verified_country": phys_country, "overlapping_transit_id": tr_m[0].trip_id,
                        "note": "Verified transaction country preserved over overlapping TransitPeriod.",
                    })

        trip_mode = "unassigned"
        assigned_trip: Optional[_TravelPeriod] = None
        ambig_cands: List[_TravelPeriod] = []
        prepaid_info: Optional[Tuple[str, str]] = None
        in_confirmed_stay = False

        link_rec = _resolve_tx_verified_link(tx, config_links, conflicted_link_txs, trips_by_id, dup_set, attribution_issues)
        if link_rec is not None:
            linked_trip, l_src, l_reason = link_rec
            l_utc = tx_utc if tx_utc is not None else (resolvers.resolve_tx_utc(tx) if linked_trip.start_utc is not None else None)
            is_inside = (
                loc_kind == "country"
                and phys_country.lower() == linked_trip.country.lower()
                and linked_trip.period_kind == "confirmed_stay"
                and _period_contains_tx(linked_trip, tx.local_date, l_utc)
            )
            assigned_trip = linked_trip
            if is_inside:
                trip_mode, in_confirmed_stay = "in_trip", True
            else:
                trip_mode, prepaid_info = "prepaid", (l_src, l_reason)
        elif loc_kind == "country" and c_idx is not None:
            matches = c_idx.match(tx.local_date, tx_utc)
            if len(matches) == 1:
                in_confirmed_stay = True
                if matches[0].has_duplicate_id_conflict:
                    trip_mode, ambig_cands = "ambiguous", matches
                else:
                    trip_mode, assigned_trip = "in_trip", matches[0]
            elif len(matches) > 1:
                in_confirmed_stay = True
                trip_mode, ambig_cands = "ambiguous", matches

        if is_unfiltered_canon and loc_kind == "country":
            covered_by_confirmed = in_confirmed_stay or (c_idx is not None and bool(c_idx.match(tx.local_date, tx_utc)))
            if not covered_by_confirmed and not (tx_utc is not None and has_any_transit and transit_index.match(tx.local_date, tx_utc)):
                uncovered_records.append((tx.local_date, tx.ordering_time_key(), tx.transaction_id, phys_country))

        if target_trip_filter_key is not None and (assigned_trip is None or assigned_trip.trip_id != target_trip_filter_key):
            continue

        items = tx.items
        if len(items) == 1:
            it0 = items[0]
            lp0, gb0 = resolvers.resolve_cat(
                (it0.category or tx.primary_category or "Uncategorized").strip(),
                (it0.subcategory or tx.primary_subcategory or "Uncategorized").strip(),
                tx.transaction_type,
            )
            line_specs: List[Tuple[str, str, Decimal]] = [(lp0, gb0, eff.personal_net_spend)]
        elif items:
            net_allocs = allocate_fn(eff.personal_net_spend, personal_item_weights(tx))
            line_specs = [
                (*resolvers.resolve_cat(
                    (it.category or tx.primary_category or "Uncategorized").strip(),
                    (it.subcategory or tx.primary_subcategory or "Uncategorized").strip(),
                    tx.transaction_type,
                ), it_net)
                for it, it_net in zip(items, net_allocs)
            ]
        else:
            lp0, gb0 = resolvers.resolve_cat(
                (tx.primary_category or "Uncategorized").strip(),
                (tx.primary_subcategory or "Uncategorized").strip(),
                tx.transaction_type,
            )
            line_specs = [(lp0, gb0, eff.personal_net_spend)]

        is_fx_tx = bool(tx.purchase_currency and tx.purchase_currency.upper() != ccy)
        _apply_slot(_slot(by_currency, ccy), tx, eff, is_fx_tx, line_specs, max_drilldown_refs)
        for lp, _gb, it_net in line_specs:
            if it_net != D_ZERO:
                overall_leaf_net[lp].add(ccy, it_net)

        _add_day_pair(daily_ccy_totals, tx.local_date, ccy, eff.personal_net_spend, eff.gross_outflow)
        loc_lbl = phys_country if loc_kind == "country" else ("Transit" if loc_kind == "transit" else "Unknown")
        day_countries[tx.local_date].add(loc_lbl)
        day_country_net[(tx.local_date, loc_lbl, ccy)] += eff.personal_net_spend

        cyc_key = tx.income_cycle.strip() or "Unspecified Cycle"
        for store, dkey, init in (
            (by_cycle[ccy], cyc_key, {"income_cycle": cyc_key}),
            (by_year[ccy], tx.local_date.year, {"year": tx.local_date.year}),
            (by_account[ccy], tx.account_id, {"account_id": tx.account_id, "account_display": tx.account_display_name}),
        ):
            rec = _dim(store, dkey, init)
            rec["personal_net"] += eff.personal_net_spend
            rec["gross_outflow"] += eff.gross_outflow
            rec["tx_count"] += 1
            rec["countries"].add(loc_lbl)

        if loc_kind == "country":
            c_slot = _slot(by_country_ccy, (phys_country, ccy))
            _apply_slot(c_slot, tx, eff, is_fx_tx, line_specs, max_drilldown_refs)
            if trip_mode == "prepaid":
                c_slot.prepaid_for_other_trips_net += eff.personal_net_spend
            elif in_confirmed_stay:
                c_slot.verified_stay_local_net += eff.personal_net_spend
            else:
                c_slot.unconfirmed_period_net += eff.personal_net_spend
            c_tree_map = by_country_tree[phys_country]
            for lp, _gb, it_net in line_specs:
                if it_net != D_ZERO:
                    c_tree_map[lp].add(ccy, it_net)
        elif loc_kind == "transit":
            _apply_slot(_slot(transit_totals, ccy), tx, eff, is_fx_tx, line_specs, max_drilldown_refs)
            if matched_transit is not None:
                _apply_slot(_slot(transit_period_stats[matched_transit.internal_key], ccy), tx, eff, is_fx_tx, line_specs, max_drilldown_refs)
            transit_tot += 1
            if _can_append(transit_txs, max_drilldown_refs):
                transit_txs.append({
                    "transaction_id": tx.transaction_id, "local_date": tx.local_date.isoformat(),
                    "local_time": tx.observed_time_iso(), "time_precision": tx.time_precision, "currency": ccy,
                    "personal_net_spend": money_str(eff.personal_net_spend),
                    "raw_country_label": raw_country or None,
                    "matched_transit_id": matched_transit.trip_id if matched_transit else None,
                    "source_ref": entry.source_ref(),
                })
        else:
            _apply_slot(_slot(unknown_totals, ccy), tx, eff, is_fx_tx, line_specs, max_drilldown_refs)
            unknown_tot += 1
            if _can_append(unknown_txs, max_drilldown_refs):
                unknown_txs.append({
                    "transaction_id": tx.transaction_id, "local_date": tx.local_date.isoformat(),
                    "currency": ccy, "personal_net_spend": money_str(eff.personal_net_spend),
                    "bank_timezone": tx.bank_timezone,
                    "note": "Physical country is blank/unknown; excluded from country totals rather than guessing bank country.",
                    "source_ref": entry.source_ref(),
                })

        if trip_mode == "in_trip" and assigned_trip is not None:
            t_key = assigned_trip.internal_key
            _apply_slot(_slot(trip_in_stats[t_key], ccy), tx, eff, is_fx_tx, line_specs, max_drilldown_refs)
            _add_day_pair(trip_day_totals[t_key], tx.local_date, ccy, eff.personal_net_spend, eff.gross_outflow)
            t_tree = trip_leaf_net[t_key]
            for lp, _gb, it_net in line_specs:
                if it_net != D_ZERO:
                    t_tree[lp].add(ccy, it_net)
        elif trip_mode == "prepaid" and assigned_trip is not None:
            t_key = assigned_trip.internal_key
            _apply_slot(_slot(trip_prepaid_stats[t_key], ccy), tx, eff, is_fx_tx, line_specs, max_drilldown_refs)
            trip_prepaid_counts[t_key] += 1
            if _can_append(trip_prepaid_refs[t_key], max_drilldown_refs):
                trip_prepaid_refs[t_key].append({
                    "transaction_id": tx.transaction_id, "local_date": tx.local_date.isoformat(),
                    "physical_purchase_country": loc_lbl, "target_trip_id": assigned_trip.trip_id,
                    "target_trip_country": assigned_trip.country, "currency": ccy,
                    "personal_net_spend": money_str(eff.personal_net_spend),
                    "link_source": prepaid_info[0] if prepaid_info else "verified_link",
                    "reason": prepaid_info[1] if prepaid_info else "",
                })
        elif trip_mode == "ambiguous":
            _apply_slot(_slot(ambiguous_totals, ccy), tx, eff, is_fx_tx, line_specs, max_drilldown_refs)
            ambiguous_tot += 1
            if _can_append(ambiguous_txs, max_drilldown_refs):
                ambiguous_txs.append({
                    "transaction_id": tx.transaction_id, "local_date": tx.local_date.isoformat(),
                    "country": phys_country, "currency": ccy,
                    "personal_net_spend": money_str(eff.personal_net_spend),
                    "candidate_trip_ids": sorted(p.trip_id for p in ambig_cands),
                    "reason": "duplicate_trip_id_conflict" if len(ambig_cands) == 1 else "overlapping_confirmed_periods",
                })
        else:
            _apply_slot(_slot(unassigned_totals, ccy), tx, eff, is_fx_tx, line_specs, max_drilldown_refs)
            unassigned_tot += 1
            if _can_append(unassigned_txs, max_drilldown_refs):
                unassigned_txs.append({
                    "transaction_id": tx.transaction_id, "local_date": tx.local_date.isoformat(),
                    "location": loc_lbl, "currency": ccy,
                    "personal_net_spend": money_str(eff.personal_net_spend),
                    "reason": "no_confirmed_trip_period" if loc_kind == "country" else f"location_is_{loc_kind}",
                })
            if loc_kind == "country":
                unassigned_country_spends.append((phys_country.lower(), tx, eff, is_fx_tx, line_specs))

    if not is_unfiltered_canon:
        for e in effective_ds.canonical_entries:
            tx = e.tx
            if not tx.country:
                continue
            nc, n_tr = resolvers.resolve_country(tx.country)
            if not nc or n_tr:
                continue
            c_idx = confirmed_by_ctry.get(nc.lower())
            tu = resolvers.resolve_tx_utc(tx) if ((c_idx and c_idx.has_utc_bounds) or transit_index.has_utc_bounds) else None
            if not (c_idx and c_idx.match(tx.local_date, tu)) and not (tu is not None and has_any_transit and transit_index.match(tx.local_date, tu)):
                uncovered_records.append((tx.local_date, tx.ordering_time_key(), tx.transaction_id, nc))

    inferred_periods = _build_inferred_periods_from_uncovered(uncovered_records, win_start, win_end)
    inferred_stats: Dict[str, Dict[str, _SpendSlot]] = {ip.period_id: {} for ip in inferred_periods}
    if inferred_periods and unassigned_country_spends:
        inf_by_c: Dict[str, List[_InferredPeriod]] = defaultdict(list)
        inf_s: Dict[str, List[date]] = {}
        for ip in inferred_periods:
            inf_by_c[ip.country.lower()].append(ip)
        for ck, plist in inf_by_c.items():
            plist.sort(key=lambda x: (x.start_date, x.end_date))
            inf_s[ck] = [x.start_date for x in plist]
        for ck, u_tx, u_eff, u_fx, lspecs in unassigned_country_spends:
            plist = inf_by_c.get(ck)
            if plist:
                i_idx = bisect.bisect_right(inf_s[ck], u_tx.local_date) - 1
                if i_idx >= 0 and plist[i_idx].start_date <= u_tx.local_date <= plist[i_idx].end_date:
                    _apply_slot(_slot(inferred_stats[plist[i_idx].period_id], u_tx.currency.upper()), u_tx, u_eff, u_fx, lspecs, max_drilldown_refs)

    return _ScanState(
        by_currency=by_currency, by_country_ccy=by_country_ccy, by_country_tree=by_country_tree,
        overall_leaf_net=overall_leaf_net, by_cycle=by_cycle, by_year=by_year, by_account=by_account,
        trip_in_stats=trip_in_stats, trip_prepaid_stats=trip_prepaid_stats, trip_day_totals=trip_day_totals,
        trip_prepaid_refs=trip_prepaid_refs, trip_prepaid_counts=trip_prepaid_counts, trip_leaf_net=trip_leaf_net,
        transit_period_stats=transit_period_stats, transit_totals=transit_totals, unknown_totals=unknown_totals,
        ambiguous_totals=ambiguous_totals, unassigned_totals=unassigned_totals,
        unknown_txs=unknown_txs, transit_txs=transit_txs, ambiguous_txs=ambiguous_txs, unassigned_txs=unassigned_txs,
        unknown_tot=unknown_tot, transit_tot=transit_tot, ambiguous_tot=ambiguous_tot, unassigned_tot=unassigned_tot,
        excluded_movements=excluded_movements, cross_country_events=cross_country_events,
        cross_currency_refunds=cross_currency_refunds, timestamp_notices=timestamp_notices,
        bank_date_shifts=bank_date_shifts, aliases_applied=aliases_applied,
        daily_ccy_totals=daily_ccy_totals, day_countries=day_countries, day_country_net=day_country_net,
        inferred_periods=inferred_periods, inferred_stats=inferred_stats,
    )


# =============================================================================
# Job 4: Duration Limitations, Optional FX Comparison & Feature 4 Cross-Ref
# =============================================================================


def _compute_period_duration_details(
    p: _TravelPeriod,
    multi_country_dates: set[date],
    transit_dates: set[date],
) -> Dict[str, Any]:
    """Compute verified stay days and transparent partial/incomplete-period limitations."""
    eff_s = p.win_start if p.in_query_window else p.canon_start
    eff_e = p.win_end if p.in_query_window else p.canon_end
    stay_days = max(1, (eff_e - eff_s).days + 1)
    shared_days = sorted(d.isoformat() for d in (multi_country_dates | transit_dates) if eff_s <= d <= eff_e)
    arr_partial = p.arrival_day_partial or (eff_s in multi_country_dates) or (eff_s in transit_dates)
    dep_partial = p.departure_day_partial or (eff_e in multi_country_dates) or (eff_e in transit_dates)

    partial_dates: set[date] = {date.fromisoformat(ds) for ds in shared_days}
    if arr_partial and not p.clipped_by_canonical_start and not p.clipped_by_query_window:
        partial_dates.add(eff_s)
    if dep_partial and not p.end_date_open and not p.clipped_by_query_window:
        partial_dates.add(eff_e)

    is_incomplete = p.end_date_open or p.clipped_by_canonical_start or p.clipped_by_query_window
    utc_hours: Optional[str] = None
    if not is_incomplete and p.start_utc is not None and p.end_utc is not None:
        utc_hours = str(safe_div(Decimal(str(int((p.end_utc - p.start_utc).total_seconds()))), Decimal("3600"), scale="0.01"))

    lims: List[str] = []
    if p.end_date_open:
        lims.append("Open-ended / ongoing stay as of report date; final stay duration is incomplete.")
    if p.clipped_by_canonical_start:
        lims.append(f"Stay started on {p.raw_start_date.isoformat()} before canonical start date {p.canon_start.isoformat()}; clipped to canonical window.")
    if p.clipped_by_query_window:
        lims.append("Stay clipped to requested query date range; full stay extends outside filter window.")
    if arr_partial:
        lims.append("Arrival day may be a partial calendar day.")
    if dep_partial:
        lims.append("Departure day may be a partial calendar day.")
    if shared_days:
        lims.append(f"Shares {len(shared_days)} calendar day(s) with another country or transit period.")
    if p.used_utc_date_fallback:
        lims.append("Period boundary date fell back to UTC because no local timestamp or timezone was provided.")
    if p.overlapping_trip_ids:
        lims.append(f"Overlaps with period(s): {', '.join(sorted(set(p.overlapping_trip_ids)))}; overlapping transactions are excluded from arbitrary single-trip assignment.")
    if p.has_duplicate_id_conflict:
        lims.append("Duplicate trip identifier detected; transactions are excluded from arbitrary assignment.")

    return {
        "verified_stay_days": stay_days,
        "full_calendar_days": max(0, stay_days - len(partial_dates)),
        "partial_day_count": len(partial_dates),
        "arrival_day_partial": arr_partial,
        "departure_day_partial": dep_partial,
        "multi_country_transition_days": shared_days,
        "is_incomplete_period": is_incomplete,
        "verified_utc_duration_hours": utc_hours,
        "limitations": lims,
    }


def _build_fx_comparison(
    target_currency: str,
    validated_fx: Mapping[str, Tuple[Decimal, date]],
    countries_out: Mapping[str, Any],
    trips_out: Sequence[Dict[str, Any]],
    effective_as_of: date,
) -> Dict[str, Any]:
    """Build explicit currency-normalized comparison preserving original currency totals."""
    tgt = target_currency.upper().strip()

    def _convert(ccy_vals: Mapping[str, Optional[Decimal]]) -> Tuple[Optional[str], List[Dict[str, Any]], List[str]]:
        total, applied, missing, has_any = D_ZERO, [], [], False
        for ccy, amt in sorted(ccy_vals.items()):
            if amt is None:
                return None, applied, missing
            has_any = True
            if ccy == tgt:
                total += amt
                applied.append({"pair": f"{tgt}->{tgt}", "from": tgt, "to": tgt, "rate": "1", "as_of": effective_as_of.isoformat()})
            else:
                pair = f"{ccy}->{tgt}"
                fx_info = validated_fx.get(pair)
                if fx_info is None:
                    missing.append(pair)
                else:
                    rate_d, fx_dt = fx_info
                    total += q2(amt * rate_d)
                    applied.append({"pair": pair, "from": ccy, "to": tgt, "rate": str(rate_d), "as_of": fx_dt.isoformat()})
        return (money_str(total), applied, []) if (has_any and not missing) else (None, applied, sorted(set(missing)))

    country_rows: List[Dict[str, Any]] = []
    all_missing: set[str] = set()
    for ct, cdata in sorted(countries_out.items()):
        ccy_map = cdata["currencies"]
        orig_totals = {c: b["personal_net_spend"] for c, b in sorted(ccy_map.items())}
        conv_tot, applied_tot, miss_tot = _convert({c: to_decimal(v) for c, v in orig_totals.items()})
        ver_in = {c: (to_decimal(b["verified_daily_average_spend"]) if b["verified_daily_average_spend"] is not None else None) for c, b in sorted(ccy_map.items())}
        conv_vd, applied_vd, miss_vd = _convert(ver_in) if all(v is not None for v in ver_in.values()) else (None, [], [])
        act_in = {c: (to_decimal(b["spend_per_transaction_active_day"]) if b["spend_per_transaction_active_day"] is not None else None) for c, b in sorted(ccy_map.items())}
        conv_ad, _, _ = _convert(act_in) if all(v is not None for v in act_in.values()) else (None, [], [])
        all_missing.update(miss_tot)
        all_missing.update(miss_vd)
        country_rows.append({
            "country": ct, "target_currency": tgt, "original_currency_totals": orig_totals,
            "converted_personal_net_spend": conv_tot, "converted_verified_daily_average": conv_vd,
            "converted_daily_average": conv_vd, "converted_active_day_average": conv_ad,
            "fx_rates_applied": applied_tot or applied_vd, "missing_fx_pairs": sorted(set(miss_tot) | set(miss_vd)),
        })

    trip_rows: List[Dict[str, Any]] = []
    for t in trips_out:
        ccy_map = t["currencies"]
        if not ccy_map:
            continue
        orig_in = {c: b["in_trip_personal_net_spend"] for c, b in sorted(ccy_map.items())}
        orig_attr = {c: b["total_attributed_trip_spend"] for c, b in sorted(ccy_map.items())}
        conv_in, applied_t, miss_t = _convert({c: to_decimal(v) for c, v in orig_in.items()})
        conv_attr, _, miss_a = _convert({c: to_decimal(v) for c, v in orig_attr.items()})
        all_missing.update(miss_t)
        all_missing.update(miss_a)
        trip_rows.append({
            "trip_id": t["trip_id"], "name": t["name"], "country": t["country"], "target_currency": tgt,
            "original_in_trip_totals": orig_in, "original_total_attributed": orig_attr,
            "converted_in_trip_spend": conv_in, "converted_total_attributed_spend": conv_attr,
            "fx_rates_applied": applied_t, "missing_fx_pairs": sorted(set(miss_t) | set(miss_a)),
        })

    return {
        "target_currency": tgt,
        "disclosed_basis": "explicit_owner_supplied_validated_dated_fx_rates",
        "assumptions": [
            "Strictly offline owner-supplied FX rates validated via Feature 4 rules (positive, valid ISO date <= as-of date).",
            "Explicit conversion direction (SRC->TGT) required; inverse pairs are never silently fabricated.",
            "Original currency totals are preserved alongside converted comparisons; entries with any missing FX pair remain None.",
        ],
        "missing_fx_pairs": sorted(all_missing),
        "countries": country_rows,
        "trips": trip_rows,
    }


def _extract_inflation_cross_reference(
    inflation_report: Optional[Dict[str, Any]],
    effective_as_of: date,
    countries_out: Mapping[str, Any],
) -> Optional[Dict[str, Any]]:
    """Attach read-only Feature 4 geographic & market references (validating cutoff; zero duplication)."""
    if not isinstance(inflation_report, dict):
        return None
    rep_as_of = _extract_period_date(str(inflation_report.get("as_of_date") or ""))
    if rep_as_of is not None and rep_as_of > effective_as_of:
        return {
            "attached": False, "reason": "inflation_report_exceeds_effective_as_of",
            "report_as_of_date": rep_as_of.isoformat(), "effective_as_of": effective_as_of.isoformat(),
        }
    markets_in = inflation_report.get("markets")
    matched: Dict[str, Any] = {}
    if isinstance(markets_in, dict):
        for ct, cdata in countries_out.items():
            for ccy in cdata["currencies"]:
                mkt_key = f"{ct} ({ccy})"
                mdata = markets_in.get(mkt_key)
                if isinstance(mdata, dict):
                    fb, cov = mdata.get("fixed_basket") or {}, mdata.get("coverage") or {}
                    matched[mkt_key] = {
                        "country": ct, "currency": ccy,
                        "personal_inflation_pct": fb.get("personal_inflation_pct"),
                        "purchasing_power_change_pct": fb.get("purchasing_power_change_pct"),
                        "coverage_status": cov.get("status"), "spend_coverage_pct": cov.get("spend_coverage_pct"),
                    }
    geo_diffs = inflation_report.get("geographic_price_differences") or []
    return {
        "attached": True, "source_feature": "4_personal_inflation",
        "matched_country_currency_markets": matched,
        "geographic_price_comparison_products": len(geo_diffs) if isinstance(geo_diffs, list) else 0,
        "note": "Distinguishes within-country personal inflation over time from cross-country geographic price differences.",
    }


# =============================================================================
# Job 5: Serializers (Countries, Trips/Periods, Daily Series & Reconciliation)
# =============================================================================


def _serialize_countries(
    scan: _ScanState,
    confirmed_by_ctry: Mapping[str, _IntervalIndex],
    multi_country_dates: set[date],
    transit_dates: set[date],
    target_trip_filter_key: Optional[str] = None,
) -> Tuple[Dict[str, Any], Dict[str, Dict[str, Any]], Dict[str, Dict[str, Any]], Dict[str, Dict[str, Any]]]:
    """Serialize country totals, currency-isolated bar charts, and Feature 4/8 integration hooks."""
    countries_out: Dict[str, Any] = {}
    charts: Dict[str, Dict[str, Any]] = {}
    patterns: Dict[str, Dict[str, Any]] = {}
    geo_ctx: Dict[str, Dict[str, Any]] = {}

    grouped: Dict[str, List[Tuple[str, _SpendSlot]]] = defaultdict(list)
    for (ct, ccy_code), slot in sorted(scan.by_country_ccy.items()):
        grouped[ct].append((ccy_code, slot))

    for ct in sorted(grouped):
        idx_obj = confirmed_by_ctry.get(ct.lower())
        ct_stays_win = [
            p for p in (idx_obj.periods if idx_obj else ())
            if p.in_query_window and (target_trip_filter_key is None or p.trip_id == target_trip_filter_key)
        ]
        verified_days, merged_iv = _merge_date_intervals_days([(p.win_start, p.win_end) for p in ct_stays_win])
        has_open = any(p.end_date_open for p in ct_stays_win)
        has_part = any(p.arrival_day_partial or p.departure_day_partial for p in ct_stays_win)
        has_clip = any(p.clipped_by_canonical_start or p.clipped_by_query_window for p in ct_stays_win)
        shared_days = sorted(d.isoformat() for s, e in merged_iv for d in (multi_country_dates | transit_dates) if s <= d <= e)
        ct_tree = Tree(scan.by_country_tree.get(ct) or {})

        ccy_out: Dict[str, Any] = {}
        pat_ccys: Dict[str, Any] = {}
        geo_ccys: Dict[str, Any] = {}
        for ccy_code, slot in grouped[ct]:
            active_days = len(slot.active_dates)
            ver_daily = q2(slot.verified_stay_local_net / Decimal(verified_days)) if verified_days > 0 else None
            act_daily = q2(slot.personal_net / Decimal(active_days)) if active_days > 0 else None
            all_cov = verified_days > 0 and slot.unconfirmed_period_net == D_ZERO and slot.prepaid_for_other_trips_net == D_ZERO
            leg_b, gran_b = _serialize_slot_buckets(slot.travel_buckets)

            lims: List[str] = []
            if verified_days == 0:
                lims.append("No confirmed stay duration available; verified daily average is None (see spend_per_transaction_active_day).")
            else:
                if slot.unconfirmed_period_net != D_ZERO:
                    lims.append(f"{money_str(slot.unconfirmed_period_net)} {ccy_code} occurred outside confirmed stay periods and is excluded from verified_daily_average_spend numerator.")
                if slot.prepaid_for_other_trips_net != D_ZERO:
                    lims.append(f"{money_str(slot.prepaid_for_other_trips_net)} {ccy_code} was physically purchased here for other verified trip(s) and is excluded from local verified_daily_average_spend.")
            if has_open:
                lims.append("Includes an open-ended stay ongoing as of report date.")
            if has_part or shared_days:
                lims.append("Includes arrival, departure, or multi-country transition partial day(s).")
            if has_clip:
                lims.append("Includes stay period clipped to canonical start or query date window.")
            if slot.unlinked_refunds_deducted != D_ZERO:
                lims.append(f"Includes {money_str(slot.unlinked_refunds_deducted)} {ccy_code} in unlinked refund(s) without verified original purchase link.")

            ver_s = money_str(ver_daily) if ver_daily is not None else None
            act_s = money_str(act_daily) if act_daily is not None else None
            ccy_out[ccy_code] = {
                "currency": ccy_code,
                "personal_net_spend": money_str(slot.personal_net),
                "gross_outflow": money_str(slot.gross_outflow),
                "friend_shares_fronted": money_str(slot.friend_shares_fronted),
                "refunds_applied": money_str(slot.refunds_applied),
                "unlinked_refunds_deducted": money_str(slot.unlinked_refunds_deducted),
                "friend_paid_personal_spend": money_str(slot.friend_paid_personal_spend),
                "gifts_given_spend": money_str(slot.gifts_given_spend),
                "deposit_forfeitures_spend": money_str(slot.deposit_forfeitures_spend),
                "verified_stay_local_personal_net_spend": money_str(slot.verified_stay_local_net),
                "unconfirmed_period_personal_net_spend": money_str(slot.unconfirmed_period_net),
                "prepaid_for_other_trips_spend": money_str(slot.prepaid_for_other_trips_net),
                "tx_count": slot.tx_count,
                "foreign_currency_tx_count": slot.fx_tx_count,
                "active_spending_days": active_days,
                "verified_confirmed_stay_days": verified_days if verified_days > 0 else None,
                "duration_days_used": verified_days if verified_days > 0 else None,
                "verified_daily_average_spend": ver_s,
                "daily_average_spend": ver_s,
                "verified_daily_average_covers_all_country_spend": all_cov,
                "spend_per_transaction_active_day": act_s,
                "active_day_metric_note": "Expenditure per recorded transaction-active day only; not verified daily living cost.",
                "breakdown": leg_b,
                "travel_category_breakdown": gran_b,
                "category_hierarchy": ct_tree.hierarchy(currency=ccy_code).to_dict(),
                "duration_limitations": lims,
                "transaction_ids": slot.tx_ids,
                "transaction_ids_total": slot.tx_ids_total,
                "transaction_ids_displayed": len(slot.tx_ids),
                "transaction_ids_truncated": slot.tx_ids_total > len(slot.tx_ids),
            }

            ch = charts.setdefault(ccy_code, {
                "chart_type": "bar", "title": f"Spending by Physical Country ({ccy_code} — Currency Isolated)",
                "currency": ccy_code, "countries": [], "personal_net_values": [],
                "verified_daily_average_values": [], "daily_average_values": [], "active_day_average_values": [],
            })
            ch["countries"].append(ct)
            ch["personal_net_values"].append(money_str(slot.personal_net))
            ch["verified_daily_average_values"].append(ver_s)
            ch["daily_average_values"].append(ver_s)
            ch["active_day_average_values"].append(act_s)

            mix_base = slot.personal_net if slot.personal_net > D_ZERO else D_ZERO
            pat_ccys[ccy_code] = {
                "currency": ccy_code,
                "verified_confirmed_stay_days": verified_days if verified_days > 0 else None,
                "verified_daily_living_cost": ver_s,
                "spend_per_transaction_active_day": act_s,
                "pattern_reliability": "verified_confirmed_stay" if all_cov else ("partial_confirmed_stay_coverage" if verified_days > 0 else "unverified_active_days_only"),
                "has_partial_or_incomplete_caveats": bool(has_open or has_part or has_clip or shared_days),
                "category_mix_pct": {
                    k: (str(pct(slot.travel_buckets[k], mix_base)) if mix_base > D_ZERO else None)
                    for k in _TRAVEL_CATEGORY_KEYS if slot.travel_buckets[k] != D_ZERO
                },
            }
            geo_ccys[ccy_code] = {
                "tx_count": slot.tx_count,
                "foreign_currency_tx_share_pct": str(pct(Decimal(slot.fx_tx_count), Decimal(slot.tx_count))) if slot.tx_count > 0 else None,
                "first_tx_date": min(slot.active_dates).isoformat() if slot.active_dates else None,
                "last_tx_date": max(slot.active_dates).isoformat() if slot.active_dates else None,
            }

        iv_ser = [{"start_date": s.isoformat(), "end_date": e.isoformat()} for s, e in merged_iv]
        countries_out[ct] = {
            "country": ct,
            "verified_trip_days": verified_days if verified_days > 0 else None,
            "verified_confirmed_stay_days": verified_days if verified_days > 0 else None,
            "confirmed_stay_intervals": iv_ser,
            "has_open_ended_stay": has_open,
            "multi_country_transition_days": shared_days,
            "currencies": ccy_out,
        }
        patterns[ct] = pat_ccys
        geo_ctx[ct] = {"country": ct, "confirmed_stay_intervals": iv_ser, "currencies": geo_ccys}

    return countries_out, charts, patterns, geo_ctx


def _serialize_trips_and_periods(
    *,
    scan: _ScanState,
    confirmed_stays: Sequence[_TravelPeriod],
    future_trips: Sequence[_TravelPeriod],
    transit_periods: Sequence[_TravelPeriod],
    multi_country_dates: set[date],
    transit_dates: set[date],
    ctry_filter_norm: Optional[str],
    target_trip_filter_key: Optional[str],
) -> Tuple[List[Dict[str, Any]], Dict[str, Dict[str, Any]], List[Dict[str, Any]], List[Dict[str, Any]], List[Dict[str, Any]]]:
    """Serialize confirmed trips (+ Fava cumulative charts), future prepaid, inferred, and transit periods."""
    trips_out: List[Dict[str, Any]] = []
    cum_charts: Dict[str, Dict[str, Any]] = {}

    for p in confirmed_stays:
        if not p.in_query_window:
            continue
        if ctry_filter_norm is not None and p.country.lower() != ctry_filter_norm:
            continue
        if target_trip_filter_key is not None and p.trip_id != target_trip_filter_key:
            continue
        dur_details = _compute_period_duration_details(p, multi_country_dates, transit_dates)
        dur_days = dur_details["verified_stay_days"]
        in_map, pre_map = scan.trip_in_stats[p.internal_key], scan.trip_prepaid_stats[p.internal_key]
        t_tree = Tree(scan.trip_leaf_net.get(p.internal_key) or {})

        # Pre-aggregated (date, currency) -> DatedSpendingEvent for O(days) Fava cumulative curve
        t_day_map = scan.trip_day_totals.get(p.internal_key)
        t_cum_by_ccy: Dict[str, List[Dict[str, str]]] = defaultdict(list)
        if t_day_map:
            t_ev_list = [
                DatedSpendingEvent(date=dv, currency=cc, personal_net=pair[0], gross_outflow=pair[1], category_totals=())
                for (dv, cc), pair in sorted(t_day_map.items())
            ]
            for pt in compute_cumulative_linechart(t_ev_list):
                d_iso = pt.date.isoformat()
                for c_code, bal_dec in pt.personal_net.items():
                    t_cum_by_ccy[c_code].append({"date": d_iso, "cumulative_personal_net_spend": money_str(bal_dec)})

        t_ccys: Dict[str, Any] = {}
        for ccy_code in sorted(set(in_map) | set(pre_map)):
            in_slot = in_map.get(ccy_code) or _SpendSlot()
            pre_slot = pre_map.get(ccy_code) or _SpendSlot()
            tot_attr_net = in_slot.personal_net + pre_slot.personal_net
            ver_daily = q2(in_slot.personal_net / Decimal(dur_days)) if dur_days > 0 else None
            act_days = len(in_slot.active_dates)
            act_daily = q2(in_slot.personal_net / Decimal(act_days)) if act_days > 0 else None
            tot_attr_day = q2(tot_attr_net / Decimal(dur_days)) if (pre_slot.personal_net != D_ZERO and dur_days > 0) else None
            leg_b, gran_b = _serialize_slot_buckets(in_slot.travel_buckets)
            pre_leg_b, pre_gran_b = _serialize_slot_buckets(pre_slot.travel_buckets)
            cum_series = t_cum_by_ccy.get(ccy_code, [])
            ver_s = money_str(ver_daily) if ver_daily is not None else None
            t_ccys[ccy_code] = {
                "currency": ccy_code,
                "personal_net_spend": money_str(in_slot.personal_net),
                "in_trip_personal_net_spend": money_str(in_slot.personal_net),
                "prepaid_attributed_spend": money_str(pre_slot.personal_net),
                "total_attributed_trip_spend": money_str(tot_attr_net),
                "gross_outflow": money_str(in_slot.gross_outflow),
                "total_attributed_gross_outflow": money_str(in_slot.gross_outflow + pre_slot.gross_outflow),
                "daily_spend": ver_s,
                "verified_daily_average_spend": ver_s,
                "total_attributed_per_trip_day": money_str(tot_attr_day) if tot_attr_day is not None else None,
                "active_spending_days": act_days,
                "spend_per_transaction_active_day": money_str(act_daily) if act_daily is not None else None,
                "tx_count": in_slot.tx_count,
                "prepaid_tx_count": pre_slot.tx_count,
                "breakdown": leg_b,
                "travel_category_breakdown": gran_b,
                "prepaid_breakdown": pre_leg_b,
                "prepaid_travel_category_breakdown": pre_gran_b,
                "category_hierarchy": t_tree.hierarchy(currency=ccy_code).to_dict(),
                "cumulative_in_trip_series": cum_series,
                "transaction_ids": in_slot.tx_ids,
                "transaction_ids_total": in_slot.tx_ids_total,
                "transaction_ids_displayed": len(in_slot.tx_ids),
                "transaction_ids_truncated": in_slot.tx_ids_total > len(in_slot.tx_ids),
            }
            if cum_series:
                cum_charts.setdefault(ccy_code, {})[p.trip_id] = {
                    "chart_type": "line", "trip_id": p.trip_id, "trip_name": p.name,
                    "country": p.country, "currency": ccy_code,
                    "title": f"Cumulative Trip Spend — {p.name} ({ccy_code})",
                    "dates": [pt["date"] for pt in cum_series],
                    "cumulative_values": [pt["cumulative_personal_net_spend"] for pt in cum_series],
                }

        p_refs = scan.trip_prepaid_refs.get(p.internal_key, [])
        p_tot = scan.trip_prepaid_counts.get(p.internal_key, 0)
        trips_out.append({
            "trip_id": p.trip_id, "name": p.name, "country": p.country, "city": p.city,
            "period_kind": p.period_kind, "period_status": p.period_status, "is_verified_travel_history": True,
            "start_date": p.win_start.isoformat(), "end_date": p.win_end.isoformat(),
            "canonical_start_date": p.canon_start.isoformat(), "canonical_end_date": p.canon_end.isoformat(),
            "raw_start_date": p.raw_start_date.isoformat(), "raw_end_date": p.raw_end_date.isoformat() if p.raw_end_date else None,
            "end_date_open": p.end_date_open, "duration_days": dur_days, "verified_stay_days": dur_days,
            "duration_details": dur_details, "boundary_source": p.boundary_source,
            "timezone": p.timezone, "utc_offset": p.utc_offset,
            "has_duplicate_id_conflict": p.has_duplicate_id_conflict,
            "overlapping_trip_ids": sorted(set(p.overlapping_trip_ids)),
            "date_history": list(p.date_history),
            "currencies": t_ccys,
            "prepaid_attributed_transactions": p_refs,
            "prepaid_attributed_total_count": p_tot,
            "prepaid_attributed_truncated": p_tot > len(p_refs),
        })

    future_prepaid_out: List[Dict[str, Any]] = []
    for fp in future_trips:
        pre_map = scan.trip_prepaid_stats.get(fp.internal_key) or {}
        if (not pre_map and target_trip_filter_key != fp.trip_id) or (target_trip_filter_key is not None and fp.trip_id != target_trip_filter_key):
            continue
        fp_ccys = {}
        for ccy_code, pre_slot in sorted(pre_map.items()):
            leg_b, gran_b = _serialize_slot_buckets(pre_slot.travel_buckets)
            fp_ccys[ccy_code] = {
                "currency": ccy_code, "in_trip_personal_net_spend": "0.00",
                "prepaid_attributed_spend": money_str(pre_slot.personal_net),
                "total_attributed_trip_spend": money_str(pre_slot.personal_net),
                "verified_daily_average_spend": None, "prepaid_tx_count": pre_slot.tx_count,
                "prepaid_breakdown": leg_b, "prepaid_travel_category_breakdown": gran_b,
            }
        p_refs = scan.trip_prepaid_refs.get(fp.internal_key, [])
        p_tot = scan.trip_prepaid_counts.get(fp.internal_key, 0)
        future_prepaid_out.append({
            "trip_id": fp.trip_id, "name": fp.name, "country": fp.country, "city": fp.city,
            "period_kind": "future_scheduled", "period_status": "scheduled_future", "is_verified_travel_history": False,
            "scheduled_start_date": fp.raw_start_date.isoformat(),
            "scheduled_end_date": fp.raw_end_date.isoformat() if fp.raw_end_date else None,
            "date_history": list(fp.date_history),
            "verified_stay_days": 0, "boundary_source": fp.boundary_source, "currencies": fp_ccys,
            "prepaid_attributed_transactions": p_refs, "prepaid_attributed_total_count": p_tot,
            "prepaid_attributed_truncated": p_tot > len(p_refs),
        })

    inferred_out: List[Dict[str, Any]] = []
    for ip in scan.inferred_periods:
        if not ip.in_query_window or (ctry_filter_norm is not None and ip.country.lower() != ctry_filter_norm):
            continue
        ip_map = scan.inferred_stats.get(ip.period_id) or {}
        if not ip_map:
            continue
        ip_ccys = {}
        for ccy_code, slot in sorted(ip_map.items()):
            act_days = len(slot.active_dates)
            act_daily = q2(slot.personal_net / Decimal(act_days)) if act_days > 0 else None
            leg_b, gran_b = _serialize_slot_buckets(slot.travel_buckets)
            ip_ccys[ccy_code] = {
                "currency": ccy_code, "personal_net_spend": money_str(slot.personal_net),
                "gross_outflow": money_str(slot.gross_outflow), "tx_count": slot.tx_count,
                "active_spending_days": act_days, "verified_daily_average_spend": None,
                "spend_per_transaction_active_day": money_str(act_daily) if act_daily is not None else None,
                "breakdown": leg_b, "travel_category_breakdown": gran_b,
            }
        inferred_out.append({
            "period_id": ip.period_id, "country": ip.country, "period_kind": "inferred_location_period",
            "boundary_source": "inferred_from_verified_tx_dates", "is_verified_travel_history": False,
            "observed_start_date": ip.start_date.isoformat(), "observed_end_date": ip.end_date.isoformat(),
            "observed_span_days": (ip.end_date - ip.start_date).days + 1, "verified_stay_days": None,
            "note": "Inferred solely from transaction dates outside confirmed travel periods; not verified travel duration.",
            "currencies": ip_ccys,
        })

    transit_out: List[Dict[str, Any]] = []
    for tr_p in transit_periods:
        if not tr_p.in_query_window:
            continue
        utc_hrs = (
            str(safe_div(Decimal(str(int((tr_p.end_utc - tr_p.start_utc).total_seconds()))), Decimal("3600"), scale="0.01"))
            if (tr_p.start_utc is not None and tr_p.end_utc is not None) else None
        )
        transit_out.append({
            "transit_id": tr_p.trip_id, "name": tr_p.name, "period_kind": "transit",
            "from_country": tr_p.from_country, "to_country": tr_p.to_country,
            "start_date": tr_p.win_start.isoformat(), "end_date": tr_p.win_end.isoformat(),
            "transit_days": (tr_p.win_end - tr_p.win_start).days + 1, "verified_stay_days": None,
            "verified_utc_duration_hours": utc_hrs, "boundary_source": tr_p.boundary_source,
            "currencies": {
                c: {"currency": c, "personal_net_spend": money_str(s.personal_net), "gross_outflow": money_str(s.gross_outflow), "tx_count": s.tx_count}
                for c, s in sorted((scan.transit_period_stats.get(tr_p.internal_key) or {}).items())
            },
        })

    return trips_out, cum_charts, future_prepaid_out, inferred_out, transit_out


def _serialize_daily_and_reconciliation(
    scan: _ScanState,
    max_daily_intervals: Optional[int],
) -> Tuple[Dict[str, Any], Dict[str, Dict[str, Any]], Dict[str, Any], Dict[str, Dict[str, Any]], Dict[str, Any], Dict[str, Any], Dict[str, Any], Dict[str, Any]]:
    """Build Fava daily interval tables/charts, currency rollups, and exact reconciliation."""
    by_day_out: Dict[str, Any] = {"interval": "day", "total_calendar_days_in_span": 0, "displayed_days": 0, "truncated": False, "currencies": {}}
    daily_charts: Dict[str, Dict[str, Any]] = {}
    if scan.daily_ccy_totals:
        ordered_days = sorted(scan.daily_ccy_totals.items())
        d_first, d_last = ordered_days[0][0][0], ordered_days[-1][0][0]
        total_cal = (d_last - d_first).days + 1
        trunc = bool(max_daily_intervals is not None and total_cal > max_daily_intervals)
        slice_begin = d_last - timedelta(days=max_daily_intervals - 1) if (trunc and max_daily_intervals) else d_first
        day_events = [
            DatedSpendingEvent(date=dv, currency=cc, personal_net=pair[0], gross_outflow=pair[1], category_totals=())
            for (dv, cc), pair in ordered_days if dv >= slice_begin
        ]
        day_ranges = dateranges(slice_begin, d_last + ONE_DAY, Day, complete=False)
        day_totals, _, _ = compute_interval_totals(day_events, day_ranges, max_intervals=None)
        by_day_out.update({"total_calendar_days_in_span": total_cal, "displayed_days": len(day_totals), "truncated": trunc})
        for ccy_code in sorted(scan.by_currency):
            rows_d: List[Dict[str, Any]] = []
            for dt_iv in day_totals:
                d_val = dt_iv.date_range.begin
                net_v, gross_v = dt_iv.personal_net.get(ccy_code, D_ZERO), dt_iv.gross_outflow.get(ccy_code, D_ZERO)
                c_list = sorted(scan.day_countries.get(d_val, ()))
                if net_v == D_ZERO and gross_v == D_ZERO and not c_list:
                    continue
                rows_d.append({
                    "date": d_val.isoformat(),
                    "personal_net_spend": money_str(net_v),
                    "gross_outflow": money_str(gross_v),
                    "locations_active": c_list,
                    "multi_country_day": len({x for x in c_list if x not in ("Unknown", "Transit")}) > 1,
                    "by_location": {loc: money_str(scan.day_country_net[(d_val, loc, ccy_code)]) for loc in c_list if scan.day_country_net.get((d_val, loc, ccy_code), D_ZERO) != D_ZERO},
                })
            by_day_out["currencies"][ccy_code] = rows_d
            if rows_d:
                daily_charts[ccy_code] = {
                    "chart_type": "bar",
                    "title": f"Daily Expenditure ({ccy_code})" + (f" — latest {len(rows_d)} active day(s)" if trunc else ""),
                    "currency": ccy_code, "dates": [r["date"] for r in rows_d],
                    "personal_net_values": [r["personal_net_spend"] for r in rows_d],
                    "truncated": trunc, "total_calendar_days_in_span": total_cal,
                }

    overall_tree = Tree(scan.overall_leaf_net)
    by_currency_out: Dict[str, Any] = {}
    cat_charts: Dict[str, Dict[str, Any]] = {}
    by_cycle_out: Dict[str, List[Dict[str, Any]]] = {}
    by_year_out: Dict[str, List[Dict[str, Any]]] = {}
    by_account_out: Dict[str, List[Dict[str, Any]]] = {}
    reconciliation: Dict[str, Any] = {}

    for ccy_code, c_slot in sorted(scan.by_currency.items()):
        leg_b, gran_b = _serialize_slot_buckets(c_slot.travel_buckets)
        by_currency_out[ccy_code] = {
            "currency": ccy_code, "personal_net_spend": money_str(c_slot.personal_net),
            "gross_outflow": money_str(c_slot.gross_outflow),
            "friend_shares_fronted": money_str(c_slot.friend_shares_fronted),
            "refunds_applied": money_str(c_slot.refunds_applied),
            "unlinked_refunds_deducted": money_str(c_slot.unlinked_refunds_deducted),
            "friend_paid_personal_spend": money_str(c_slot.friend_paid_personal_spend),
            "gifts_given_spend": money_str(c_slot.gifts_given_spend),
            "deposit_forfeitures_spend": money_str(c_slot.deposit_forfeitures_spend),
            "tx_count": c_slot.tx_count, "active_spending_days": len(c_slot.active_dates),
            "breakdown": leg_b, "travel_category_breakdown": gran_b,
            "category_hierarchy": overall_tree.hierarchy(currency=ccy_code).to_dict(),
        }
        nz_cats = [(k, gran_b[k]) for k in _TRAVEL_CATEGORY_KEYS if c_slot.travel_buckets[k] != D_ZERO]
        if nz_cats:
            cat_charts[ccy_code] = {
                "chart_type": "bar", "title": f"Travel & Location Expenditure by Category ({ccy_code})",
                "currency": ccy_code, "categories": [k for k, _ in nz_cats], "values": [v for _, v in nz_cats],
            }
        by_cycle_out[ccy_code] = [
            {"income_cycle": rec["income_cycle"], "personal_net_spend": money_str(rec["personal_net"]), "gross_outflow": money_str(rec["gross_outflow"]), "tx_count": rec["tx_count"], "countries": sorted(rec["countries"])}
            for _, rec in sorted(scan.by_cycle[ccy_code].items())
        ]
        by_year_out[ccy_code] = [
            {"year": rec["year"], "personal_net_spend": money_str(rec["personal_net"]), "gross_outflow": money_str(rec["gross_outflow"]), "tx_count": rec["tx_count"], "countries": sorted(rec["countries"])}
            for _, rec in sorted(scan.by_year[ccy_code].items())
        ]
        by_account_out[ccy_code] = [
            {"account_id": rec["account_id"], "account_display": rec["account_display"], "personal_net_spend": money_str(rec["personal_net"]), "gross_outflow": money_str(rec["gross_outflow"]), "tx_count": rec["tx_count"], "countries": sorted(rec["countries"])}
            for _, rec in sorted(scan.by_account[ccy_code].items())
        ]

        total_net = q2(c_slot.personal_net)
        sum_ctry = q2(sum((s.personal_net for (_, cc), s in scan.by_country_ccy.items() if cc == ccy_code), D_ZERO))
        sum_tr = q2(scan.transit_totals[ccy_code].personal_net) if ccy_code in scan.transit_totals else D_ZERO
        sum_unk = q2(scan.unknown_totals[ccy_code].personal_net) if ccy_code in scan.unknown_totals else D_ZERO
        loc_ok = q2(sum_ctry + sum_tr + sum_unk) == total_net

        sum_in = q2(sum((m[ccy_code].personal_net for m in scan.trip_in_stats.values() if ccy_code in m), D_ZERO))
        sum_pre = q2(sum((m[ccy_code].personal_net for m in scan.trip_prepaid_stats.values() if ccy_code in m), D_ZERO))
        sum_amb = q2(scan.ambiguous_totals[ccy_code].personal_net) if ccy_code in scan.ambiguous_totals else D_ZERO
        sum_una = q2(scan.unassigned_totals[ccy_code].personal_net) if ccy_code in scan.unassigned_totals else D_ZERO
        trip_ok = q2(sum_in + sum_pre + sum_amb + sum_una) == total_net

        sum_b = q2(sum(c_slot.travel_buckets.values(), D_ZERO))
        tree_root = q2(overall_tree.get("").balance_children.get(ccy_code, D_ZERO))
        cat_ok = q2(sum_b - c_slot.unlinked_refunds_deducted) == total_net and q2(tree_root - c_slot.unlinked_refunds_deducted) == total_net

        reconciliation[ccy_code] = {
            "total_personal_net_spend": money_str(total_net),
            "countries_plus_transit_plus_unknown": money_str(q2(sum_ctry + sum_tr + sum_unk)),
            "location_partition_reconciled": loc_ok,
            "trips_plus_prepaid_plus_ambiguous_plus_unassigned": money_str(q2(sum_in + sum_pre + sum_amb + sum_una)),
            "trip_partition_reconciled": trip_ok,
            "category_hierarchy_reconciled": cat_ok,
            "all_invariants_reconciled": loc_ok and trip_ok and cat_ok,
            "non_additive_views_note": "Country summaries (by physical purchase location) and Trip summaries (by trip attribution) are two distinct partitions of the same expenditure and must not be summed together.",
        }

    return by_day_out, daily_charts, by_currency_out, cat_charts, by_cycle_out, by_year_out, by_account_out, reconciliation


# =============================================================================
# Public Entry Point — Feature 7 Orchestrator
# =============================================================================


def reconcile_trip_date_change(
    trip_cfg: Mapping[str, Any],
    future_commitments: Sequence[Mapping[str, Any]],
    posted_entries: Sequence[TxEntry] = (),
) -> Dict[str, Any]:
    """Reconcile a rescheduled trip's prepaid vs payable-on-arrival bookings (Scenario 108).

    Updates future pay-on-arrival cash needs to the revised trip dates while keeping
    already-prepaid bookings attributed to the trip with `future_cash_needed = 0` so
    prepaid spending is NEVER duplicated.
    """
    trip_id = str(trip_cfg.get("trip_id") or "").strip()
    trip_name = str(trip_cfg.get("name") or trip_id or "Trip").strip()
    new_start = _extract_period_date(str(trip_cfg.get("start_date") or "")) if trip_cfg.get("start_date") else None
    new_end = _extract_period_date(str(trip_cfg.get("end_date") or "")) if trip_cfg.get("end_date") else None

    date_history = [dict(dh) for dh in (trip_cfg.get("date_history") or ()) if isinstance(dh, dict)]
    prev_start_raw = trip_cfg.get("previous_start_date")
    prev_end_raw = trip_cfg.get("previous_end_date")
    if not prev_start_raw and date_history:
        prev_start_raw = date_history[-1].get("previous_start_date") or date_history[-1].get("start_date")
    if not prev_end_raw and date_history:
        prev_end_raw = date_history[-1].get("previous_end_date") or date_history[-1].get("end_date")
    prev_start = _extract_period_date(str(prev_start_raw)) if prev_start_raw else None
    prev_end = _extract_period_date(str(prev_end_raw)) if prev_end_raw else None
    shift_days = (new_start - prev_start).days if (new_start is not None and prev_start is not None) else 0

    posted_by_id = {e.tx.transaction_id: e for e in posted_entries}
    prepaid_bookings: List[Dict[str, Any]] = []
    payable_bookings: List[Dict[str, Any]] = []
    updated_commitments: List[Dict[str, Any]] = []
    prepaid_by_ccy: Dict[str, Decimal] = defaultdict(lambda: D_ZERO)
    future_by_ccy: Dict[str, Decimal] = defaultdict(lambda: D_ZERO)

    for raw_cm in future_commitments:
        if not isinstance(raw_cm, Mapping):
            continue
        cm_tid = str(raw_cm.get("trip_id") or "").strip()
        if trip_id and cm_tid and cm_tid != trip_id:
            continue
        ccy = str(raw_cm.get("currency") or "").strip().upper()
        ccy_opt = ccy or None
        raw_amt = raw_cm.get("amount")
        amt = q2(raw_amt, currency=ccy_opt) if raw_amt not in (None, "") else D_ZERO
        paid_tid = str(raw_cm.get("paid_transaction_id") or raw_cm.get("transaction_id") or "").strip()
        status_lo = str(raw_cm.get("status") or "").strip().lower()
        timing = str(
            raw_cm.get("payment_timing")
            or ("prepaid" if (paid_tid or status_lo == "paid") else "pay_on_arrival")
        ).strip().lower()
        name = str(raw_cm.get("name") or "Trip Booking").strip()

        is_prepaid = timing == "prepaid" or status_lo == "paid" or (bool(paid_tid) and paid_tid in posted_by_id)
        if is_prepaid:
            if paid_tid and paid_tid in posted_by_id:
                spent_amt = q2(posted_by_id[paid_tid].tx.verified_total, currency=ccy_opt)
            else:
                spent_amt = amt
            if ccy:
                prepaid_by_ccy[ccy] += spent_amt
            prepaid_bookings.append(
                {
                    "name": name,
                    "trip_id": trip_id or cm_tid,
                    "currency": ccy,
                    "payment_timing": "prepaid",
                    "already_paid": True,
                    "paid_transaction_id": paid_tid or None,
                    "prepaid_amount": money_str(spent_amt, currency=ccy_opt),
                    "future_cash_needed": money_str(D_ZERO, currency=ccy_opt),
                    "duplicated_prepaid_spending": False,
                }
            )
            continue

        old_exp = _extract_period_date(str(raw_cm.get("expected_date") or "")) if raw_cm.get("expected_date") else None
        if raw_cm.get("revised_expected_date"):
            revised_d = _extract_period_date(str(raw_cm["revised_expected_date"]))
        elif old_exp is not None and shift_days != 0:
            revised_d = old_exp + timedelta(days=shift_days)
        elif new_start is not None:
            revised_d = new_start
        else:
            revised_d = old_exp

        if ccy:
            future_by_ccy[ccy] += amt
        updated_cm = dict(raw_cm)
        if revised_d is not None:
            updated_cm["expected_date"] = revised_d.isoformat()
        updated_cm["previous_expected_date"] = old_exp.isoformat() if old_exp else None
        updated_cm["payment_timing"] = timing or "pay_on_arrival"
        updated_commitments.append(updated_cm)
        payable_bookings.append(
            {
                "name": name,
                "trip_id": trip_id or cm_tid,
                "currency": ccy,
                "payment_timing": timing or "pay_on_arrival",
                "already_paid": False,
                "previous_expected_date": old_exp.isoformat() if old_exp else None,
                "revised_expected_date": revised_d.isoformat() if revised_d else None,
                "future_cash_needed": money_str(amt, currency=ccy_opt),
            }
        )

    return {
        "trip_id": trip_id,
        "name": trip_name,
        "date_changed": bool(shift_days != 0 or date_history),
        "previous_start_date": prev_start.isoformat() if prev_start else None,
        "previous_end_date": prev_end.isoformat() if prev_end else None,
        "revised_start_date": new_start.isoformat() if new_start else None,
        "revised_end_date": new_end.isoformat() if new_end else None,
        "shift_days": shift_days,
        "date_history": date_history,
        "prepaid_bookings": prepaid_bookings,
        "payable_on_arrival_bookings": payable_bookings,
        "updated_commitments": updated_commitments,
        "total_prepaid_by_currency": {
            c: money_str(q2(v, currency=c), currency=c) for c, v in sorted(prepaid_by_ccy.items())
        },
        "total_future_cash_needed_by_currency": {
            c: money_str(q2(v, currency=c), currency=c) for c, v in sorted(future_by_ccy.items())
        },
    }


def analyze_travel_expenditure(
    dataset: IntelligenceDataset,
    *,
    country: Optional[str] = None,
    currency: Optional[str] = None,
    account_id: Optional[str] = None,
    income_cycle: Optional[str] = None,
    year: Optional[int] = None,
    start_date: Optional[date] = None,
    end_date: Optional[date] = None,
    as_of_date: Optional[date] = None,
    trip_id: Optional[str] = None,
    fx_rates_override: Optional[Dict[str, Any]] = None,
    comparison_currency: Optional[str] = None,
    max_drilldown_refs: Optional[int] = 500,
    max_daily_intervals: Optional[int] = 100,
    inflation_report: Optional[Dict[str, Any]] = None,
) -> Dict[str, Any]:
    """Feature 7 — Travel & Multi-Country Expenditure Analysis (read-only, exact Decimal)."""
    from .spending import _allocate_item_amounts, _slice_dataset_as_of

    if start_date is not None and end_date is not None and start_date > end_date:
        raise InvalidDateRangeError()
    if max_drilldown_refs is not None and max_drilldown_refs < 0:
        raise ValueError("max_drilldown_refs must be >= 0 or None.")
    if max_daily_intervals is not None and max_daily_intervals <= 0:
        raise ValueError("max_daily_intervals must be > 0 or None.")

    comp_ccy: Optional[str] = None
    if comparison_currency is not None and str(comparison_currency).strip():
        cc_clean = str(comparison_currency).strip().upper()
        if not (cc_clean.isascii() and cc_clean.isalpha() and len(cc_clean) >= 3):
            raise ValueError(f"Invalid comparison_currency {comparison_currency!r}. Expected ISO currency code (e.g. 'USD').")
        comp_ccy = cc_clean

    warnings: List[str] = []
    limitations: List[str] = []
    if as_of_date is not None and as_of_date > dataset.as_of_date:
        warnings.append(f"Requested as_of_date {as_of_date.isoformat()} exceeds dataset cutoff {dataset.as_of_date.isoformat()}; clamped to {dataset.as_of_date.isoformat()}.")
        effective_as_of = dataset.as_of_date
    else:
        effective_as_of = as_of_date if as_of_date is not None else dataset.as_of_date

    effective_ds = _slice_dataset_as_of(dataset, effective_as_of) if effective_as_of < dataset.as_of_date else dataset
    cutoff_d = effective_ds.canonical_start_date
    if start_date is not None and cutoff_d is not None:
        win_start = max(cutoff_d, start_date)
    elif start_date is not None:
        win_start = start_date
    elif cutoff_d is not None:
        win_start = cutoff_d
    else:
        win_start = date.min
    win_end = min(effective_as_of, end_date) if end_date is not None else effective_as_of
    if year is not None:
        win_start, win_end = max(win_start, date(year, 1, 1)), min(win_end, date(year, 12, 31))

    cfg = effective_ds.config if isinstance(effective_ds.config, dict) else {}
    aliases, alias_issues = parse_country_aliases(cfg.get("country_aliases"), effective_as_of=effective_as_of)
    resolvers = _LocalResolvers(aliases, {v.lower(): v for v in aliases.values()})

    (
        confirmed_stays, transit_periods, future_trips, period_issues,
        overlapping_periods, duplicate_trip_ids, same_day_transitions,
        date_line_crossings, historical_periods_excluded,
    ) = _extract_periods_and_overlaps(
        effective_ds, effective_as_of=effective_as_of, win_start=win_start, win_end=win_end, resolvers=resolvers
    )

    dup_set = set(duplicate_trip_ids)
    trips_by_id = {p.trip_id: p for p in (*confirmed_stays, *future_trips) if p.trip_id not in dup_set}
    confirmed_groups: Dict[str, List[_TravelPeriod]] = defaultdict(list)
    for p in confirmed_stays:
        confirmed_groups[p.country.lower()].append(p)
    confirmed_by_ctry = {ck: _IntervalIndex.build(plist) for ck, plist in confirmed_groups.items()}
    transit_index = _IntervalIndex.build(transit_periods)

    target_trip_filter_key: Optional[str] = None
    if trip_id is not None:
        tid_clean = str(trip_id).strip()
        all_known_ids = sorted({p.trip_id for p in (*confirmed_stays, *future_trips)})
        if not tid_clean or tid_clean not in all_known_ids:
            return {
                "feature": "travel_expenditure_analysis", "status": "trip_not_found",
                "error": f"Requested trip_id {trip_id!r} was not found among confirmed travel periods as of {effective_as_of.isoformat()}.",
                "available_trip_ids": all_known_ids, "as_of_date": effective_as_of.isoformat(),
                "countries": {}, "trips": [], "unknown_country_transactions": [],
                "optional_fx_converted_cost_of_living": None, "charts": {"country_comparison_by_currency": {}},
            }
        if tid_clean in dup_set:
            return {
                "feature": "travel_expenditure_analysis", "status": "ambiguous_duplicate_trip_id",
                "error": f"Requested trip_id {trip_id!r} has duplicate conflicting definitions.",
                "available_trip_ids": all_known_ids, "as_of_date": effective_as_of.isoformat(),
                "countries": {}, "trips": [], "unknown_country_transactions": [],
                "optional_fx_converted_cost_of_living": None, "charts": {"country_comparison_by_currency": {}},
            }
        target_trip_filter_key = tid_clean

    config_links, conflicted_link_txs, attribution_issues = _parse_config_trip_links(cfg, trips_by_id, dup_set, effective_as_of)
    raw_fx = fx_rates_override if fx_rates_override is not None else (cfg.get("fx_rates") or {})
    validated_fx, fx_validation_issues = _parse_validated_fx_rates(raw_fx, effective_as_of)

    ccy_filter = currency.strip().upper() if currency else None
    ctry_filter_norm = resolvers.resolve_country(country)[0].lower() if country else None
    cyc_filter_lo = income_cycle.strip().lower() if income_cycle else None
    is_unfiltered_canon = (
        account_id is None and ccy_filter is None and ctry_filter_norm is None
        and cyc_filter_lo is None and target_trip_filter_key is None
        and start_date is None and end_date is None and year is None
    )

    if win_start > win_end:
        filtered_entries: Sequence[TxEntry] = ()
    else:
        end_excl = win_end + ONE_DAY if win_end < date.max else None
        window_slice = slice_entry_dates(effective_ds.canonical_entries, win_start, end_excl)
        if account_id is None and ccy_filter is None and ctry_filter_norm is None and cyc_filter_lo is None:
            filtered_entries = window_slice
        else:
            filtered_entries = [
                e for e in window_slice
                if (account_id is None or e.tx.account_id == account_id)
                and (ccy_filter is None or e.tx.currency.upper() == ccy_filter)
                and (cyc_filter_lo is None or e.tx.income_cycle.strip().lower() == cyc_filter_lo)
                and (ctry_filter_norm is None or resolvers.resolve_country(e.tx.country)[0].lower() == ctry_filter_norm)
            ]

    scan = _scan_travel_entries(
        effective_ds=effective_ds, filtered_entries=filtered_entries, effective_as_of=effective_as_of,
        win_start=win_start, win_end=win_end, is_unfiltered_canon=is_unfiltered_canon, resolvers=resolvers,
        confirmed_stays=confirmed_stays, future_trips=future_trips, transit_periods=transit_periods,
        confirmed_by_ctry=confirmed_by_ctry, transit_index=transit_index, trips_by_id=trips_by_id,
        dup_set=dup_set, config_links=config_links, conflicted_link_txs=conflicted_link_txs,
        attribution_issues=attribution_issues, target_trip_filter_key=target_trip_filter_key,
        max_drilldown_refs=max_drilldown_refs, allocate_fn=_allocate_item_amounts,
    )

    multi_country_dates = {d for d, locs in scan.day_countries.items() if len({x for x in locs if x not in ("Unknown", "Transit")}) > 1}
    multi_country_dates.update(date.fromisoformat(tr_ev["date"]) for tr_ev in same_day_transitions)
    transit_dates: set[date] = set()
    for tr_p in transit_periods:
        if tr_p.in_query_window:
            d_cur = tr_p.win_start
            while d_cur <= tr_p.win_end:
                transit_dates.add(d_cur)
                d_cur += ONE_DAY

    countries_out, country_charts, country_patterns, geo_countries = _serialize_countries(
        scan, confirmed_by_ctry, multi_country_dates, transit_dates, target_trip_filter_key
    )
    trips_out, cum_charts, future_prepaid_out, inferred_out, transit_periods_out = _serialize_trips_and_periods(
        scan=scan, confirmed_stays=confirmed_stays, future_trips=future_trips, transit_periods=transit_periods,
        multi_country_dates=multi_country_dates, transit_dates=transit_dates,
        ctry_filter_norm=ctry_filter_norm, target_trip_filter_key=target_trip_filter_key,
    )
    by_day_out, daily_charts, by_currency_out, cat_charts, by_cycle_out, by_year_out, by_account_out, reconciliation = _serialize_daily_and_reconciliation(
        scan, max_daily_intervals
    )

    optional_fx = _build_fx_comparison(comp_ccy, validated_fx, countries_out, trips_out, effective_as_of) if comp_ccy is not None else None

    raw_cfg_trips = cfg.get("travel_trips") if isinstance(cfg.get("travel_trips"), list) else []
    raw_cfg_commitments = cfg.get("future_commitments") if isinstance(cfg.get("future_commitments"), list) else []
    future_trip_cash_needs: List[Dict[str, Any]] = []
    if raw_cfg_trips and raw_cfg_commitments:
        for cfg_t in raw_cfg_trips:
            if not isinstance(cfg_t, dict):
                continue
            tid_c = str(cfg_t.get("trip_id") or "").strip()
            if not tid_c:
                continue
            if target_trip_filter_key is not None and tid_c != target_trip_filter_key:
                continue
            linked_cms = [c for c in raw_cfg_commitments if isinstance(c, dict) and str(c.get("trip_id") or "").strip() == tid_c]
            if linked_cms or cfg_t.get("date_history"):
                future_trip_cash_needs.append(
                    reconcile_trip_date_change(cfg_t, linked_cms, effective_ds.canonical_entries)
                )

    if period_issues:
        warnings.append(f"{len(period_issues)} travel period issue(s) detected (see period_issues).")
    if overlapping_periods:
        warnings.append(f"{len(overlapping_periods)} overlapping travel period pair(s) detected; overlapping transactions were NOT arbitrarily assigned to a single trip.")
    if duplicate_trip_ids:
        warnings.append(f"Duplicate trip identifier(s) detected: {', '.join(duplicate_trip_ids)}.")
    if attribution_issues:
        warnings.append(f"{len(attribution_issues)} prepaid/trip attribution issue(s) detected (see attribution_issues).")
    if fx_validation_issues:
        warnings.append(f"{len(fx_validation_issues)} invalid/excluded FX rate entry(s) rejected (see fx_validation_issues).")
    if scan.unknown_tot > 0:
        limitations.append(f"{scan.unknown_tot} spending transaction(s) have blank/unknown physical country and are excluded from country totals.")
    if inferred_out:
        limitations.append(f"{len(inferred_out)} inferred location period(s) were derived from transaction dates without confirmed stay boundaries; verified daily living costs are unavailable for them.")
    if scan.bank_date_shifts > 0:
        limitations.append(f"{scan.bank_date_shifts} transaction(s) showed a different bank-displayed calendar date than verified local transaction date; local date was used.")

    def _ser_summary(smap: Mapping[str, _SpendSlot]) -> Dict[str, Any]:
        return {
            c: {"currency": c, "personal_net_spend": money_str(s.personal_net), "gross_outflow": money_str(s.gross_outflow), "tx_count": s.tx_count, "active_spending_days": len(s.active_dates)}
            for c, s in sorted(smap.items())
        }

    excluded_out = {
        ccy: {
            bn: {"amount": money_str(bv["amount"]), "tx_count": bv["tx_count"], "tx_ids": bv["tx_ids"], "tx_ids_displayed": len(bv["tx_ids"]), "tx_ids_truncated": bv["tx_count"] > len(bv["tx_ids"])}
            for bn, bv in sorted(bm.items())
        }
        for ccy, bm in sorted(scan.excluded_movements.items())
    }

    return {
        "feature": "travel_expenditure_analysis",
        "status": "ok",
        "as_of_date": effective_as_of.isoformat(),
        "canonical_start_date": cutoff_d.isoformat() if cutoff_d is not None else None,
        "filters_applied": {
            "country": country, "currency": ccy_filter, "account_id": account_id,
            "income_cycle": income_cycle, "year": year,
            "start_date": start_date.isoformat() if start_date else None,
            "end_date": end_date.isoformat() if end_date else None,
            "trip_id": trip_id, "comparison_currency": comp_ccy,
        },
        "location_authority": "verified_physical_transaction_country_never_bank_country",
        "currency_isolation": "strict_per_currency_no_mixed_currency_sums",
        "by_currency": by_currency_out,
        "countries": countries_out,
        "trips": trips_out,
        "future_trips_with_prepaid_expenses": future_prepaid_out,
        "future_trip_cash_needs": future_trip_cash_needs,
        "inferred_location_periods": inferred_out,
        "transit_periods": transit_periods_out,
        "by_day": by_day_out,
        "by_income_cycle": by_cycle_out,
        "by_year": by_year_out,
        "by_account": by_account_out,
        "transit_expenditure": {"by_currency": _ser_summary(scan.transit_totals), "total_count": scan.transit_tot, "displayed_count": len(scan.transit_txs), "truncated": scan.transit_tot > len(scan.transit_txs), "transactions": scan.transit_txs},
        "unknown_country_transactions": scan.unknown_txs,
        "unknown_location_disclosure": {"by_currency": _ser_summary(scan.unknown_totals), "total_count": scan.unknown_tot, "displayed_count": len(scan.unknown_txs), "truncated": scan.unknown_tot > len(scan.unknown_txs)},
        "ambiguous_trip_expenditure": {"by_currency": _ser_summary(scan.ambiguous_totals), "total_count": scan.ambiguous_tot, "displayed_count": len(scan.ambiguous_txs), "truncated": scan.ambiguous_tot > len(scan.ambiguous_txs), "transactions": scan.ambiguous_txs},
        "unassigned_trip_expenditure": {"by_currency": _ser_summary(scan.unassigned_totals), "total_count": scan.unassigned_tot, "displayed_count": len(scan.unassigned_txs), "truncated": scan.unassigned_tot > len(scan.unassigned_txs), "transactions": scan.unassigned_txs},
        "excluded_movements": excluded_out,
        "cross_country_refunds_and_reimbursements": scan.cross_country_events,
        "cross_currency_refund_notices": scan.cross_currency_refunds,
        "period_diagnostics": {
            "historical_periods_excluded_count": historical_periods_excluded,
            "duplicate_trip_ids": duplicate_trip_ids,
            "overlapping_periods": overlapping_periods,
            "same_day_multi_country_transitions": same_day_transitions,
            "date_line_crossings": date_line_crossings,
            "bank_vs_local_date_shift_count": scan.bank_date_shifts,
            "country_aliases_configured": dict(aliases),
            "country_aliases_applied_count": scan.aliases_applied,
            "country_alias_issues": alias_issues,
            "period_issues": period_issues,
            "attribution_issues": attribution_issues,
            "timestamp_and_location_notices": scan.timestamp_notices,
        },
        "fx_validation_issues": fx_validation_issues,
        "optional_fx_converted_comparison": optional_fx,
        "optional_fx_converted_cost_of_living": optional_fx,
        "reconciliation": reconciliation,
        "integration": {
            "country_expenditure_patterns": country_patterns,
            "inflation_geographic_context": {
                "countries": geo_countries,
                "feature_4_cross_reference": _extract_inflation_cross_reference(inflation_report, effective_as_of, countries_out),
            },
        },
        "warnings": warnings,
        "limitations": limitations,
        "charts": {
            "country_comparison_by_currency": country_charts,
            "daily_expenditure_by_currency": daily_charts,
            "cumulative_trip_expenditure": cum_charts,
            "travel_category_by_currency": cat_charts,
        },
    }
