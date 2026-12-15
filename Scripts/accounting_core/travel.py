"""Read-only Journal travel-timeline helper for physical country/timezone assistance.

Reads `../Travel/Location-Timeline.json` if present alongside Money and Accounting
inside Digital Brain. If relocated outside Digital Brain (or file is absent),
returns None cleanly without raising errors. Verified transaction-specific evidence
always takes priority over travel-timeline inference.
"""

from __future__ import annotations

import json
from dataclasses import dataclass
from datetime import datetime, timezone
from pathlib import Path
from typing import Any, Dict, List, Optional


@dataclass
class TravelLocationHint:
    country: Optional[str]
    city: Optional[str]
    timezone: Optional[str]
    utc_offset: Optional[str]
    period_id: Optional[str]
    status: Optional[str]
    is_transit: bool = False
    source_note: str = "Journal Travel Location-Timeline.json (advisory only)"


def _parse_iso(ts: Optional[str]) -> Optional[datetime]:
    if not ts:
        return None
    text = str(ts).strip()
    if text.endswith("Z"):
        text = text[:-1] + "+00:00"
    try:
        dt = datetime.fromisoformat(text)
    except ValueError:
        try:
            dt = datetime.strptime(text[:10], "%Y-%m-%d").replace(tzinfo=timezone.utc)
        except ValueError:
            return None
    if dt.tzinfo is None:
        dt = dt.replace(tzinfo=timezone.utc)
    return dt.astimezone(timezone.utc)


def lookup_travel_location(
    timeline_path: Path, query_timestamp_iso: str
) -> Optional[TravelLocationHint]:
    """Return advisory physical country/timezone hint for an ISO timestamp, or None."""
    if not timeline_path.exists():
        return None
    query_dt = _parse_iso(query_timestamp_iso)
    if query_dt is None:
        return None

    try:
        data: Dict[str, Any] = json.loads(timeline_path.read_text(encoding="utf-8"))
    except Exception:
        return None

    # Check both confirmed LocationPeriods and ScheduledFutureTravel.LocationPeriods
    periods: List[Dict[str, Any]] = list(data.get("LocationPeriods") or [])
    scheduled = data.get("ScheduledFutureTravel")
    if isinstance(scheduled, dict):
        periods.extend(scheduled.get("LocationPeriods") or [])

    for period in periods:
        start = _parse_iso(period.get("FromUTC") or period.get("From"))
        end = _parse_iso(period.get("UntilUTC") or period.get("Until"))
        if start is None:
            continue
        if end is None:
            if query_dt >= start:
                return TravelLocationHint(
                    country=period.get("Country"),
                    city=period.get("City"),
                    timezone=period.get("Timezone") or period.get("CandidateFallbackTimezone"),
                    utc_offset=period.get("UTCOffset"),
                    period_id=period.get("PeriodID"),
                    status=period.get("Status"),
                )
        elif start <= query_dt <= end:
            return TravelLocationHint(
                country=period.get("Country"),
                city=period.get("City"),
                timezone=period.get("Timezone") or period.get("CandidateFallbackTimezone"),
                utc_offset=period.get("UTCOffset"),
                period_id=period.get("PeriodID"),
                status=period.get("Status"),
            )

    # Fallback check TransitPeriods if timestamp fell during transit
    transits: List[Dict[str, Any]] = list(data.get("TransitPeriods") or [])
    if isinstance(scheduled, dict):
        transits.extend(scheduled.get("TransitPeriods") or [])
    for tr in transits:
        dep = tr.get("Departure") if isinstance(tr.get("Departure"), dict) else {}
        arr = tr.get("Arrival") if isinstance(tr.get("Arrival"), dict) else {}
        start = _parse_iso(dep.get("TimeUTC") or dep.get("Time"))
        end = _parse_iso(arr.get("TimeUTC") or arr.get("Time"))
        if start and end and start <= query_dt <= end:
            return TravelLocationHint(
                country=f"In Transit ({dep.get('Country', '?')} -> {arr.get('Country', '?')})",
                city=None,
                timezone=tr.get("TimezoneRule"),
                utc_offset=None,
                period_id=tr.get("TransitID"),
                status=tr.get("Status"),
                is_transit=True,
            )

    return None
