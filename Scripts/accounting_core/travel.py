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
from pathlib import Path
from typing import Any, Dict, List, Optional
from zoneinfo import ZoneInfo, ZoneInfoNotFoundError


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
        for period in periods:
            start = _parse_iso_aware_to_utc(period.get("FromUTC") or period.get("From"))
            end = _parse_iso_aware_to_utc(period.get("UntilUTC") or period.get("Until"))
            if start is None:
                continue
            if (end is None and query_utc >= start) or (end is not None and start <= query_utc <= end):
                return TravelLocationHint(
                    country=period.get("Country"),
                    city=period.get("City"),
                    timezone=period.get("Timezone") or period.get("CandidateFallbackTimezone"),
                    utc_offset=period.get("UTCOffset"),
                    period_id=period.get("PeriodID"),
                    status=period.get("Status"),
                    resolution_mode="exact_utc",
                )
        for tr in transits:
            dep = tr.get("Departure") if isinstance(tr.get("Departure"), dict) else {}
            arr = tr.get("Arrival") if isinstance(tr.get("Arrival"), dict) else {}
            start = _parse_iso_aware_to_utc(dep.get("TimeUTC") or dep.get("Time"))
            end = _parse_iso_aware_to_utc(arr.get("TimeUTC") or arr.get("Time"))
            if start and end and start <= query_utc <= end:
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
        d_start = _extract_period_date(period.get("From") or period.get("FromUTC"))
        d_end = _extract_period_date(period.get("Until") or period.get("UntilUTC"))
        if d_start is None:
            continue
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
