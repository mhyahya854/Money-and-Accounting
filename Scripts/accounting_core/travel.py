"""Read-only Journal travel-timeline helper for physical country/timezone assistance.

Audit Round 1 fix (Section 5 — Timezone Handling):
- NEVER treats a naive local transaction timestamp as UTC.
- Only performs exact UTC interval matching when given an explicit timezone-aware
  timestamp (explicit UTC offset or valid IANA ZoneInfo).
- When given only a local calendar date without a verified timezone/offset, uses
  calendar-date boundary matching and explicitly marks `ambiguous=True` whenever
  multiple countries or transit occurred on that calendar date.
- Verified transaction-specific evidence always overrides travel-history inference.
"""

from __future__ import annotations

import json
from dataclasses import dataclass, field
from datetime import date, datetime, time, timedelta, timezone
from functools import lru_cache
from pathlib import Path
from typing import Any, Dict, List, Mapping, Optional, Tuple
from zoneinfo import ZoneInfo, ZoneInfoNotFoundError


_UNKNOWN_COUNTRY_TOKENS = frozenset({"", "unknown", "unspecified", "n/a", "na", "none", "null", "?"})


def is_transit_status(status: Optional[str]) -> bool:
    """Return True when a period status designates transit (`Transit`, `InTransit`, `In Transit`)."""
    if not status:
        return False
    compact = str(status).strip().lower().replace("_", "").replace("-", "").replace(" ", "")
    return compact in ("transit", "intransit")


def is_transit_country_label(country: Optional[str]) -> bool:
    """Return True when a location label explicitly designates transit rather than a country stay."""
    if not country:
        return False
    low = " ".join(str(country).strip().lower().split())
    return low == "transit" or low == "in transit" or low == "in-transit" or low.startswith("in transit (") or low.startswith("transit (")


def parse_country_aliases(
    raw_aliases: Any,
    *,
    effective_as_of: Optional[date] = None,
) -> Tuple[Dict[str, str], List[Dict[str, Any]]]:
    """Validate owner-confirmed country aliases (`alias_lower -> canonical_country`).

    Supports either plain string mappings (`{"UK": "United Kingdom"}`) or dated entries
    (`{"UK": {"canonical": "United Kingdom", "confirmed_on": "2027-01-01"}}`). Entries
    confirmed strictly after `effective_as_of` are excluded for historical isolation.
    """
    aliases: Dict[str, str] = {}
    issues: List[Dict[str, Any]] = []
    if raw_aliases is None:
        return aliases, issues
    if not isinstance(raw_aliases, dict):
        issues.append({"reason": "malformed_country_aliases_container"})
        return aliases, issues

    raw_pairs: List[Tuple[str, str]] = []
    for raw_k, raw_v in sorted(raw_aliases.items()):
        k_clean = " ".join(str(raw_k or "").strip().split())
        if not k_clean or k_clean.lower() in _UNKNOWN_COUNTRY_TOKENS:
            issues.append({"alias": str(raw_k), "reason": "invalid_country_alias_key"})
            continue
        if isinstance(raw_v, dict):
            conf_raw = raw_v.get("confirmed_on") or raw_v.get("added_date")
            if conf_raw not in (None, ""):
                conf_d = _extract_period_date(str(conf_raw))
                if conf_d is None:
                    issues.append({"alias": k_clean, "confirmed_on": str(conf_raw), "reason": "invalid_alias_confirmed_on"})
                    continue
                if effective_as_of is not None and conf_d > effective_as_of:
                    continue
            v_raw = raw_v.get("canonical") or raw_v.get("country") or raw_v.get("target")
        elif isinstance(raw_v, str):
            v_raw = raw_v
        else:
            issues.append({"alias": k_clean, "reason": "invalid_country_alias_target"})
            continue
        v_clean = " ".join(str(v_raw or "").strip().split())
        if not v_clean or v_clean.lower() in _UNKNOWN_COUNTRY_TOKENS or is_transit_country_label(v_clean):
            issues.append({"alias": k_clean, "target": str(v_raw), "reason": "invalid_country_alias_target"})
            continue
        k_lo = k_clean.lower()
        if k_lo in aliases and aliases[k_lo].lower() != v_clean.lower():
            issues.append({"alias": k_clean, "reason": "conflicting_country_alias"})
            continue
        aliases[k_lo] = v_clean
        raw_pairs.append((k_lo, v_clean))

    # Resolve short alias chains safely while rejecting cycles
    resolved: Dict[str, str] = {}
    for k_lo, target in raw_pairs:
        cur = target
        seen = {k_lo}
        cyclic = False
        while cur.lower() in aliases:
            nxt_lo = cur.lower()
            if nxt_lo in seen:
                cyclic = True
                break
            seen.add(nxt_lo)
            cur = aliases[nxt_lo]
        if cyclic:
            issues.append({"alias": k_lo, "reason": "cyclic_country_alias"})
            continue
        resolved[k_lo] = cur
    return resolved, issues


def normalize_country_name(
    country: Optional[str],
    *,
    aliases: Optional[Mapping[str, str]] = None,
    canonical_display: Optional[Dict[str, str]] = None,
) -> str:
    """Normalize whitespace, unknown placeholders, and owner-confirmed country aliases.

    Returns `""` when the country is blank or an explicit unknown placeholder.
    Preserves transit labels verbatim (caller checks `is_transit_country_label`).
    """
    if not country:
        return ""
    cleaned = " ".join(str(country).strip().split())
    lo = cleaned.lower()
    if lo in _UNKNOWN_COUNTRY_TOKENS:
        return ""
    if is_transit_country_label(cleaned):
        return cleaned
    if aliases:
        mapped = aliases.get(lo)
        if mapped:
            cleaned = mapped
            lo = cleaned.lower()
    if canonical_display is not None:
        existing = canonical_display.get(lo)
        if existing is not None:
            return existing
        canonical_display[lo] = cleaned
    return cleaned


def resolve_tzinfo(tz_name: Optional[str] = None, utc_offset: Optional[str] = None) -> Optional[Any]:
    """Resolve an explicit UTC offset or valid IANA ZoneInfo (never guessing local host tz)."""
    if utc_offset:
        off = _parse_offset(str(utc_offset))
        if off is not None:
            return off
    if tz_name:
        try:
            return ZoneInfo(str(tz_name).strip())
        except (ZoneInfoNotFoundError, KeyError, ValueError):
            return None
    return None


def parse_period_bound(
    local_val: Optional[str],
    utc_val: Optional[str],
    *,
    tz_name: Optional[str] = None,
    utc_offset: Optional[str] = None,
) -> Tuple[Optional[date], Optional[time], Optional[datetime], bool, bool]:
    """Parse a period boundary into `(local_date, local_time, utc_dt, has_explicit_time, used_utc_date_fallback)`.

    Preserves local date/time when present; if only `utc_val` is supplied, converts to the
    period's explicit `utc_offset` or `tz_name` before taking local date/time (accurate across
    midnight and International Date Line transitions). Returns `(None, None, None, False, False)`
    if neither value is a valid ISO date/datetime.
    """
    tzinfo = resolve_tzinfo(tz_name, utc_offset)
    utc_dt = _parse_iso_aware_to_utc(utc_val) if utc_val else None

    if local_val is not None and str(local_val).strip():
        text = str(local_val).strip()
        iso_text = text[:-1] + "+00:00" if text.endswith("Z") else text
        if len(text) == 10:
            try:
                d_only = date.fromisoformat(text)
            except ValueError:
                return None, None, None, False, False
            return d_only, None, utc_dt, False, False
        try:
            dt_val = datetime.fromisoformat(iso_text)
        except ValueError:
            return None, None, None, False, False
        if dt_val.tzinfo is not None:
            if utc_dt is None:
                utc_dt = dt_val.astimezone(timezone.utc)
            if tzinfo is not None and text.endswith("Z"):
                dt_local = dt_val.astimezone(tzinfo)
                return dt_local.date(), dt_local.time().replace(tzinfo=None), utc_dt, True, False
            return dt_val.date(), dt_val.time().replace(tzinfo=None), utc_dt, True, False
        # Naive local datetime: pair with period tzinfo if verified
        if utc_dt is None and tzinfo is not None:
            utc_dt = dt_val.replace(tzinfo=tzinfo).astimezone(timezone.utc)
        return dt_val.date(), dt_val.time(), utc_dt, True, False

    if utc_dt is not None:
        if tzinfo is not None:
            dt_local = utc_dt.astimezone(tzinfo)
            return dt_local.date(), dt_local.time().replace(tzinfo=None), utc_dt, True, False
        return utc_dt.date(), utc_dt.time().replace(tzinfo=None), utc_dt, True, True

    if utc_val is not None and str(utc_val).strip():
        d_only = _extract_period_date(str(utc_val))
        if d_only is not None and len(str(utc_val).strip()) == 10:
            return d_only, None, None, False, True
    return None, None, None, False, False


def resolve_tx_verified_utc(tx: Any) -> Optional[datetime]:
    """Return verified UTC instant from a transaction's verified local timestamp + timezone/offset.

    Never substitutes an unverified bank timezone for the physical local time zone.
    """
    if not (getattr(tx, "local_timezone", None) or getattr(tx, "utc_offset", None)):
        return None
    return _resolve_verified_utc(
        local_date_val=tx.local_date,
        local_time_val=tx.local_time,
        local_timezone=tx.local_timezone,
        utc_offset=tx.utc_offset,
    )


@dataclass
class TravelLocationHint:
    country: Optional[str]
    city: Optional[str]
    timezone: Optional[str]
    utc_offset: Optional[str]
    period_id: Optional[str]
    status: Optional[str]
    is_transit: bool = False
    ambiguous: bool = False
    resolution_mode: str = "exact_utc"  # exact_utc | date_only_calendar | ambiguous_boundary
    candidate_countries: List[str] = field(default_factory=list)
    source_note: str = "Journal Travel Location-Timeline.json (advisory only)"


@lru_cache(maxsize=64)
def _parse_offset(offset_str: str) -> Optional[timezone]:
    """Parse an explicit UTC offset in valid real-world range [-12:00, +14:00], or return None."""
    text = offset_str.strip().upper()
    if text in ("Z", "UTC", "GMT"):
        return timezone.utc
    if len(text) in (5, 6) and text[0] in ("+", "-"):
        sign = 1 if text[0] == "+" else -1
        body = text[1:]
        if len(body) == 5:
            if body[2] != ":":
                return None
            hh_s, mm_s = body[:2], body[3:]
        elif len(body) == 4:
            hh_s, mm_s = body[:2], body[2:]
        else:
            return None
        if not (hh_s.isascii() and mm_s.isascii() and hh_s.isdigit() and mm_s.isdigit()):
            return None
        hh = int(hh_s)
        mm = int(mm_s)
        if mm > 59:
            return None
        total_minutes = sign * (hh * 60 + mm)
        if total_minutes < -12 * 60 or total_minutes > 14 * 60:
            return None
        return timezone(timedelta(minutes=total_minutes))
    return None


def validate_utc_offset(offset_str: Optional[str]) -> Optional[str]:
    """Validate and normalize an optional UTC offset string (`+HH:MM`/`-HH:MM`), raising ValueError if invalid."""
    if offset_str is None or not str(offset_str).strip():
        return None
    tz = _parse_offset(str(offset_str))
    if tz is None:
        raise ValueError(
            f"Invalid UTC offset {offset_str!r}. Expected format '+HH:MM' or '-HH:MM' within [-12:00, +14:00]."
        )
    off = tz.utcoffset(None)
    assert off is not None
    total_mins = int(off.total_seconds() // 60)
    sign = "+" if total_mins >= 0 else "-"
    abs_mins = abs(total_mins)
    return f"{sign}{abs_mins // 60:02d}:{abs_mins % 60:02d}"


def _parse_iso_aware_to_utc(ts: Optional[str]) -> Optional[datetime]:
    """Parse an ISO timestamp ONLY if it carries an explicit timezone/offset.

    Refuses to assume naive timestamps are UTC.
    """
    if not ts:
        return None
    text = str(ts).strip()
    if text.endswith("Z"):
        text = text[:-1] + "+00:00"
    try:
        dt = datetime.fromisoformat(text)
    except ValueError:
        return None
    if dt.tzinfo is None:
        return None  # Naive timestamp is NOT UTC!
    return dt.astimezone(timezone.utc)


def _extract_period_date(value: Optional[str]) -> Optional[date]:
    if not value:
        return None
    text = str(value).strip()
    if len(text) >= 10:
        try:
            return date.fromisoformat(text[:10])
        except ValueError:
            return None
    return None


def _format_timedelta_offset(off: Optional[timedelta]) -> Optional[str]:
    if off is None:
        return None
    total_mins = int(off.total_seconds() // 60)
    sign = "+" if total_mins >= 0 else "-"
    abs_mins = abs(total_mins)
    return f"{sign}{abs_mins // 60:02d}:{abs_mins % 60:02d}"


def check_local_timestamp_dst_status(
    local_date_val: Optional[date],
    local_time_val: Optional[time],
    local_timezone: Optional[str],
    utc_offset: Optional[str] = None,
) -> Dict[str, Any]:
    """Detect DST fall-back ambiguous wall-clock times and spring-forward nonexistent gaps (Scenario 100).

    When a local wall-clock time occurs TWICE during a DST fall-back transition and no explicit
    `utc_offset` is supplied, this returns `status='ambiguous_fallback'` with both `candidate_offsets`
    rather than silently guessing `fold=0`.
    """
    if local_date_val is None or local_time_val is None or not local_timezone:
        return {"status": "unverified", "ambiguous": False, "nonexistent": False, "candidate_offsets": []}
    try:
        zi = ZoneInfo(str(local_timezone).strip())
    except (ZoneInfoNotFoundError, KeyError, ValueError):
        return {"status": "invalid_timezone", "ambiguous": False, "nonexistent": False, "candidate_offsets": []}

    dt0 = datetime.combine(local_date_val, local_time_val, tzinfo=zi).replace(fold=0)
    dt1 = datetime.combine(local_date_val, local_time_val, tzinfo=zi).replace(fold=1)
    off0 = dt0.utcoffset()
    off1 = dt1.utcoffset()
    off0_s = _format_timedelta_offset(off0)
    off1_s = _format_timedelta_offset(off1)

    # Check spring-forward gap: round-tripping through UTC changes the wall-clock time
    rt0 = dt0.astimezone(timezone.utc).astimezone(zi)
    if (rt0.date(), rt0.time()) != (local_date_val, local_time_val):
        return {
            "status": "nonexistent_spring_forward_gap",
            "ambiguous": False,
            "nonexistent": True,
            "candidate_offsets": [o for o in [off0_s, off1_s] if o],
            "warning": (
                f"Local time {local_date_val.isoformat()} {local_time_val.strftime('%H:%M:%S')} "
                f"does not exist in {local_timezone} (DST spring-forward gap)."
            ),
        }

    # Check fall-back overlap: fold=0 and fold=1 yield different UTC offsets
    if off0 != off1:
        candidates = [o for o in [off0_s, off1_s] if o]
        if utc_offset:
            try:
                norm_off = validate_utc_offset(utc_offset)
            except ValueError:
                norm_off = None
            if norm_off in candidates:
                return {
                    "status": "resolved_by_observed_offset",
                    "ambiguous": False,
                    "nonexistent": False,
                    "observed_offset": norm_off,
                    "candidate_offsets": candidates,
                }
            return {
                "status": "offset_mismatch",
                "ambiguous": True,
                "nonexistent": False,
                "observed_offset": utc_offset,
                "candidate_offsets": candidates,
                "warning": (
                    f"Observed utc_offset {utc_offset!r} does not match DST fallback offsets {candidates} "
                    f"for {local_date_val.isoformat()} {local_time_val.strftime('%H:%M:%S')} in {local_timezone}."
                ),
            }
        return {
            "status": "ambiguous_fallback",
            "ambiguous": True,
            "nonexistent": False,
            "candidate_offsets": candidates,
            "warning": (
                f"Ambiguous DST fall-back timestamp {local_date_val.isoformat()} {local_time_val.strftime('%H:%M:%S')} "
                f"in {local_timezone}: could be {candidates[0]} or {candidates[1]}. "
                "Preserving ambiguity without guessing fold=0 or reordering balances."
            ),
        }

    return {
        "status": "unambiguous",
        "ambiguous": False,
        "nonexistent": False,
        "observed_offset": off0_s,
        "candidate_offsets": [off0_s] if off0_s else [],
    }


def _resolve_verified_utc(
    *,
    utc_timestamp: Optional[str] = None,
    local_date_val: Optional[date] = None,
    local_time_val: Optional[time] = None,
    local_timezone: Optional[str] = None,
    utc_offset: Optional[str] = None,
) -> Optional[datetime]:
    if utc_timestamp:
        aware = _parse_iso_aware_to_utc(utc_timestamp)
        if aware is not None:
            return aware
    if local_date_val is not None and local_time_val is not None:
        tzinfo = None
        if utc_offset:
            tzinfo = _parse_offset(utc_offset)
        if tzinfo is None and local_timezone:
            dst_chk = check_local_timestamp_dst_status(
                local_date_val, local_time_val, local_timezone, utc_offset=None
            )
            if dst_chk["ambiguous"] or dst_chk["nonexistent"]:
                # Never guess fold=0 on an ambiguous DST fall-back or nonexistent spring-forward time!
                return None
            try:
                tzinfo = ZoneInfo(local_timezone)
            except (ZoneInfoNotFoundError, KeyError, ValueError):
                tzinfo = None
        if tzinfo is not None:
            return datetime.combine(local_date_val, local_time_val, tzinfo=tzinfo).astimezone(
                timezone.utc
            )
    return None


def lookup_travel_location_verified(
    timeline_path: Path,
    *,
    utc_timestamp: Optional[str] = None,
    local_date_val: Optional[date] = None,
    local_time_val: Optional[time] = None,
    local_timezone: Optional[str] = None,
    utc_offset: Optional[str] = None,
) -> Optional[TravelLocationHint]:
    """Return advisory physical location hint using strict timezone-safe semantics."""
    if not timeline_path.exists():
        return None
    try:
        data: Dict[str, Any] = json.loads(timeline_path.read_text(encoding="utf-8"))
    except Exception:
        return None

    periods: List[Dict[str, Any]] = list(data.get("LocationPeriods") or [])
    scheduled = data.get("ScheduledFutureTravel")
    if isinstance(scheduled, dict):
        periods.extend(scheduled.get("LocationPeriods") or [])

    transits: List[Dict[str, Any]] = list(data.get("TransitPeriods") or [])
    if isinstance(scheduled, dict):
        transits.extend(scheduled.get("TransitPeriods") or [])

    # 1. Preferred exact UTC matching when caller supplies genuine timezone-aware time
    query_utc = _resolve_verified_utc(
        utc_timestamp=utc_timestamp,
        local_date_val=local_date_val,
        local_time_val=local_time_val,
        local_timezone=local_timezone,
        utc_offset=utc_offset,
    )
    if query_utc is not None:
        matched_utc: List[Dict[str, Any]] = []
        for period in periods:
            if not isinstance(period, dict):
                continue
            start = _parse_iso_aware_to_utc(period.get("FromUTC") or period.get("From"))
            end = _parse_iso_aware_to_utc(period.get("UntilUTC") or period.get("Until"))
            if start is None:
                continue
            if end is not None and end < start:
                continue  # Reject reversed invalid interval
            if (end is None and query_utc >= start) or (end is not None and start <= query_utc <= end):
                matched_utc.append(period)
        if matched_utc:
            non_transit = [
                p for p in matched_utc if not is_transit_status(p.get("Status"))
            ]
            pool = non_transit or matched_utc
            distinct_ctry = sorted({str(p.get("Country")).strip() for p in pool if p.get("Country")})
            if len(distinct_ctry) > 1:
                return TravelLocationHint(
                    country=None,
                    city=None,
                    timezone=None,
                    utc_offset=None,
                    period_id=",".join(str(p.get("PeriodID") or "") for p in pool),
                    status="AmbiguousTravelBoundary",
                    ambiguous=True,
                    resolution_mode="ambiguous_boundary",
                    candidate_countries=distinct_ctry,
                    source_note=(
                        "Multiple countries overlap this exact UTC timestamp in Location-Timeline.json. "
                        "Explicit owner confirmation required."
                    ),
                )
            p0 = pool[0]
            return TravelLocationHint(
                country=p0.get("Country"),
                city=p0.get("City"),
                timezone=p0.get("Timezone") or p0.get("CandidateFallbackTimezone"),
                utc_offset=p0.get("UTCOffset"),
                period_id=p0.get("PeriodID"),
                status=p0.get("Status"),
                is_transit=is_transit_status(p0.get("Status")),
                resolution_mode="exact_utc",
            )
        for tr in transits:
            if not isinstance(tr, dict):
                continue
            dep = tr.get("Departure") if isinstance(tr.get("Departure"), dict) else {}
            arr = tr.get("Arrival") if isinstance(tr.get("Arrival"), dict) else {}
            start = _parse_iso_aware_to_utc(dep.get("TimeUTC") or dep.get("Time") or tr.get("FromUTC") or tr.get("From"))
            end = _parse_iso_aware_to_utc(arr.get("TimeUTC") or arr.get("Time") or tr.get("UntilUTC") or tr.get("Until"))
            if start and end and end >= start and start <= query_utc <= end:
                return TravelLocationHint(
                    country=f"In Transit ({dep.get('Country', '?')} -> {arr.get('Country', '?')})",
                    city=None,
                    timezone=tr.get("TimezoneRule"),
                    utc_offset=None,
                    period_id=tr.get("TransitID"),
                    status=tr.get("Status"),
                    is_transit=True,
                    resolution_mode="exact_utc",
                )
        return None

    # 2. Calendar-date fallback when timezone/offset is NOT yet verified (never pretends local==UTC!)
    query_date = local_date_val
    if query_date is None and utc_timestamp:
        query_date = _extract_period_date(utc_timestamp)
    if query_date is None:
        return None

    matched_periods: List[Dict[str, Any]] = []
    for period in periods:
        if not isinstance(period, dict):
            continue
        p_tz = period.get("Timezone") or period.get("CandidateFallbackTimezone")
        p_off = period.get("UTCOffset")
        d_start, _, _, _, _ = parse_period_bound(period.get("From"), period.get("FromUTC"), tz_name=p_tz, utc_offset=p_off)
        d_end, _, _, _, _ = parse_period_bound(period.get("Until"), period.get("UntilUTC"), tz_name=p_tz, utc_offset=p_off)
        if d_start is None:
            continue
        if d_end is not None and d_end < d_start:
            continue  # Reject reversed invalid interval
        if (d_end is None and query_date >= d_start) or (d_end is not None and d_start <= query_date <= d_end):
            matched_periods.append(period)

    if not matched_periods:
        return None

    distinct_countries = sorted(
        {str(p.get("Country")) for p in matched_periods if p.get("Country")}
    )
    if len(distinct_countries) > 1:
        return TravelLocationHint(
            country=None,
            city=None,
            timezone=None,
            utc_offset=None,
            period_id=",".join(str(p.get("PeriodID") or "") for p in matched_periods),
            status="AmbiguousTravelBoundary",
            ambiguous=True,
            resolution_mode="ambiguous_boundary",
            candidate_countries=distinct_countries,
            source_note=(
                "Multiple countries overlap this calendar date and no verified timezone/UTC offset "
                "was provided. Explicit owner confirmation required."
            ),
        )

    p0 = matched_periods[0]
    return TravelLocationHint(
        country=p0.get("Country"),
        city=p0.get("City"),
        timezone=p0.get("Timezone") or p0.get("CandidateFallbackTimezone"),
        utc_offset=p0.get("UTCOffset"),
        period_id=p0.get("PeriodID"),
        status=p0.get("Status"),
        ambiguous=False,
        resolution_mode="date_only_calendar",
        candidate_countries=distinct_countries,
    )
