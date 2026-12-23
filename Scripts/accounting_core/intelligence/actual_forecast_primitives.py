"""Bounded schedule recurrence expansion, posted-transaction occurrence matching,
recurring-schedule pattern discovery, and forecast date-boundary/indexing primitives
adapted from official Actual Budget source code.

Upstream provenance:
- Repository: https://github.com/actualbudget/actual
- Commit: 9f48aa39b69ba1c28b1b2124dfa689f04613e4df (2026-12-18)
- Tag/Describe: v26.4.0-1266-g9f48aa39b
- License: MIT
- Local archive: C:\\Users\\mhyah\\Desktop\\Finance Scripts Test\\Actual Budget
  (preserved under owner-authorized local path because external drive E: was not
  mounted during Feature 2 implementation; reused untouched in Feature 3)
- Adapted source files:
  - packages/loot-core/src/server/schedules/occurrences.ts (`getScheduleDates`)
  - packages/loot-core/src/shared/schedules.ts (`recurConfigToRSchedule` short-month
    and Feb-29 calendar clamping, `getDateWithSkippedWeekend`,
    `getScheduleOccurrenceMatchStartDate`, `indexPostedScheduleTransactions`,
    `isScheduleOccurrencePosted`)
  - packages/loot-core/src/server/forecast/forecast-schedules.ts
    (`getFutureOccurrenceDates`, `buildFutureScheduleOccurrences`)
  - packages/loot-core/src/server/forecast/forecast-projection.ts
    (`buildForecastDateContext`, `indexScheduleOccurrences`)
  - packages/loot-core/src/server/schedules/find-schedules.ts
    (`getRank`, `matchSchedules`, `schedulesForPattern`, `weekly`, `every2weeks`,
    `monthly`, `monthlyLastDay`, `findStartDate`, `findSchedules`)
  - packages/loot-core/src/shared/rules.ts (`getApproxNumberThreshold`)

Upstream license notice (preserved verbatim per MIT License, LICENSE.txt
SHA-256 7DC7DF36807F0EE3AFCECADA87084A7E119C8AD74BB633A0190CADA67B6A871F):
--------------------------------------------------------------------------------
Copyright James Long

Permission is hereby granted, free of charge, to any person obtaining a copy of
this software and associated documentation files (the "Software"), to deal in
the Software without restriction, including without limitation the rights to
use, copy, modify, merge, publish, distribute, sublicense, and/or sell copies
of the Software, and to permit persons to whom the Software is furnished to do
so, subject to the following conditions:

The above copyright notice and this permission notice shall be included in all
copies or substantial portions of the Software.

THE SOFTWARE IS PROVIDED "AS IS", WITHOUT WARRANTY OF ANY KIND, EXPRESS OR
IMPLIED, INCLUDING BUT NOT LIMITED TO THE WARRANTIES OF MERCHANTABILITY,
FITNESS FOR A PARTICULAR PURPOSE AND NONINFRINGEMENT. IN NO EVENT SHALL THE
AUTHORS OR COPYRIGHT HOLDERS BE LIABLE FOR ANY CLAIM, DAMAGES OR OTHER
LIABILITY, WHETHER IN AN ACTION OF CONTRACT, TORT OR OTHERWISE, ARISING FROM,
OUT OF OR IN CONNECTION WITH THE SOFTWARE OR THE USE OR OTHER DEALINGS IN THE
SOFTWARE.
--------------------------------------------------------------------------------

Adaptations for Money and Accounting:
- Zero third-party dependencies: implemented purely with Python 3.11 stdlib
  (`bisect`, `collections`, `dataclasses`, `datetime`, `decimal`, `typing`) instead of
  `date-fns`, `@rschedule/core`, or Actual Budget's SQLite/AQL runtime.
- Preserves exact `Decimal` monetary arithmetic and strict per-currency isolation
  (SAR, MYR, PKR never blended).
- Extends Actual Budget `find-schedules.ts` discovery beyond single-payee/single-account
  buckets (supports quarterly, semiannual, and annual cadences; preserves distinct
  subscriptions from the same merchant; tolerates missed, delayed, or duplicate
  observations without breaking a valid recurring pattern).
- Omits Actual Budget balance-projection and rule-engine layers that belong outside
  Features 2 and 3.
"""

from __future__ import annotations

import bisect
from collections import Counter
from dataclasses import dataclass
from datetime import date, datetime, timedelta
from decimal import Decimal, ROUND_HALF_UP
from typing import Any, Dict, Iterable, List, Optional, Sequence, Tuple

from .fava_primitives import ONE_DAY

_DAYS_IN_MONTH = (0, 31, 28, 31, 30, 31, 30, 31, 31, 30, 31, 30, 31)


def _days_in_month(year: int, month: int) -> int:
    """Exact Gregorian days-in-month without `calendar.monthrange` weekday overhead."""
    if month == 2:
        return 29 if (year % 4 == 0 and (year % 100 != 0 or year % 400 == 0)) else 28
    return _DAYS_IN_MONTH[month]

MAX_SCHEDULE_OCCURRENCES = 10_000  # Matches Actual Budget getFutureOccurrenceDates maxIterations safety cap
DEFAULT_POSTED_LOOKBACK_DAYS = 2  # Matches Actual Budget getScheduleOccurrenceMatchStartDate 2-day early-pay lookback
APPROX_AMOUNT_TOLERANCE_RATIO = Decimal("0.075")  # Matches Actual Budget getApproxNumberThreshold (7.5%)

_VALID_FREQUENCIES = frozenset({"daily", "weekly", "monthly", "yearly"})
_VALID_END_MODES = frozenset({"never", "on_date", "after_n_occurrences"})
_VALID_WEEKEND_MODES = frozenset({"before", "after"})


@dataclass(frozen=True, slots=True)
class RecurConfig:
    """Calendar recurrence configuration (adapted from Actual Budget `RecurConfig`).

    Supports exact calendar stepping for `daily`, `weekly`, `monthly` (including
    quarterly `interval=3` and semiannual `interval=6`), and `yearly` schedules
    with short-month and leap-year Feb-29 clamping, explicit end conditions, and
    optional weekend shifting.
    """

    frequency: str  # daily | weekly | monthly | yearly
    start: date
    interval: int = 1
    day_of_month: Optional[int] = None  # 1..31 or -1 (last day of month); monthly/yearly only
    end_mode: str = "never"  # never | on_date | after_n_occurrences
    end_date: Optional[date] = None
    end_occurrences: Optional[int] = None
    skip_weekend: bool = False
    weekend_solve_mode: Optional[str] = None  # before | after

    def __post_init__(self) -> None:
        freq = (self.frequency or "").strip().lower()
        if freq not in _VALID_FREQUENCIES:
            raise ValueError(f"Unsupported recurrence frequency: {self.frequency!r}")
        object.__setattr__(self, "frequency", freq)

        if not isinstance(self.interval, int) or self.interval <= 0:
            raise ValueError(f"Recurrence interval must be a positive integer, got {self.interval!r}")

        em = (self.end_mode or "never").strip().lower()
        if em not in _VALID_END_MODES:
            raise ValueError(f"Unsupported recurrence end_mode: {self.end_mode!r}")
        object.__setattr__(self, "end_mode", em)

        if self.day_of_month is not None:
            if not isinstance(self.day_of_month, int) or (
                self.day_of_month != -1 and not (1 <= self.day_of_month <= 31)
            ):
                raise ValueError(f"day_of_month must be 1..31 or -1, got {self.day_of_month!r}")

        if em == "on_date" and self.end_date is None:
            raise ValueError("`end_date` is required when `end_mode == 'on_date'`")
        if em == "after_n_occurrences":
            if self.end_occurrences is None or not isinstance(self.end_occurrences, int) or self.end_occurrences < 0:
                raise ValueError("`end_occurrences` must be a non-negative integer when `end_mode == 'after_n_occurrences'`")

        if self.skip_weekend:
            wm = (self.weekend_solve_mode or "").strip().lower()
            if wm not in _VALID_WEEKEND_MODES:
                raise ValueError("`weekend_solve_mode` ('before' or 'after') is required when `skip_weekend` is set")
            object.__setattr__(self, "weekend_solve_mode", wm)


def _parse_iso_date_strict(raw: Any) -> Optional[date]:
    if raw is None or isinstance(raw, bool):
        return None
    if isinstance(raw, datetime):
        return raw.date()
    if isinstance(raw, date):
        return raw
    text = str(raw).strip()
    if not text:
        return None
    try:
        return date.fromisoformat(text)
    except ValueError:
        return None


def _parse_strict_int(raw: Any) -> Optional[int]:
    if isinstance(raw, bool):
        raise TypeError("Boolean is not a valid integer")
    if raw in (None, ""):
        return None
    return int(raw)


def _cadence_name_for_recur(rc: RecurConfig) -> str:
    if rc.frequency == "daily":
        return "daily" if rc.interval == 1 else f"every_{rc.interval}_days"
    if rc.frequency == "weekly":
        if rc.interval == 1:
            return "weekly"
        if rc.interval == 2:
            return "biweekly"
        return f"every_{rc.interval}_weeks"
    if rc.frequency == "monthly":
        if rc.interval == 1:
            return "monthly"
        if rc.interval == 3:
            return "quarterly"
        if rc.interval == 6:
            return "semiannual"
        if rc.interval == 12:
            return "annual"
        return f"every_{rc.interval}_months"
    if rc.frequency == "yearly":
        return "annual" if rc.interval == 1 else f"every_{rc.interval}_years"
    return rc.frequency


def parse_recur_config_dict(raw: Any) -> Tuple[Optional[RecurConfig], Optional[str]]:
    """Safely parse a recurrence dictionary into `(RecurConfig, normalized_cadence)`.

    Shared by Feature 2 (`spending.py`) and Feature 3 (`subscriptions.py`) so owner-confirmed
    recurrence rules and serialized schedule specs obey a single strict validation path.
    """
    if not isinstance(raw, dict):
        return None, None
    freq_raw = str(raw.get("frequency") or raw.get("cadence") or "").strip().lower()
    if freq_raw == "quarterly":
        freq, default_iv = "monthly", 3
    elif freq_raw in ("semiannual", "semi-annual", "semi_annual"):
        freq, default_iv = "monthly", 6
    elif freq_raw == "biweekly":
        freq, default_iv = "weekly", 2
    elif freq_raw in ("annual", "yearly"):
        freq, default_iv = "yearly", 1
    elif freq_raw in _VALID_FREQUENCIES:
        freq, default_iv = freq_raw, 1
    else:
        return None, None

    start_d = _parse_iso_date_strict(raw.get("start"))
    if start_d is None:
        return None, None
    try:
        iv_parsed = _parse_strict_int(raw.get("interval"))
        iv = iv_parsed if iv_parsed is not None else default_iv
        dom = _parse_strict_int(raw.get("day_of_month"))
        end_mode = str(raw.get("end_mode") or "never").strip().lower()
        end_d = _parse_iso_date_strict(raw.get("end_date"))
        end_occ = _parse_strict_int(raw.get("end_occurrences"))
        skip_wknd = bool(raw.get("skip_weekend", False))
        wknd_mode = raw.get("weekend_solve_mode")
        rc = RecurConfig(
            frequency=freq,
            start=start_d,
            interval=iv,
            day_of_month=dom,
            end_mode=end_mode,
            end_date=end_d,
            end_occurrences=end_occ,
            skip_weekend=skip_wknd,
            weekend_solve_mode=str(wknd_mode).strip().lower() if wknd_mode else None,
        )
    except (ValueError, TypeError):
        return None, None
    return rc, _cadence_name_for_recur(rc)


@dataclass(frozen=True, slots=True)
class ScheduleSpec:
    """Normalized currency-scoped recurring or one-time spending schedule."""

    schedule_id: str
    name: str
    currency: str
    amount: Decimal
    date_rule: RecurConfig | date
    cadence: str
    exact_date: bool = False  # True for exact-date / one-time rules; False allows clamped lookback
    lookback_days: int = DEFAULT_POSTED_LOOKBACK_DAYS
    service_key: Optional[str] = None
    rule_kind: str = "confirmed_calendar_rule"  # confirmed_calendar_rule | inferred_interval_days | explicit_one_time
    category: Optional[str] = None
    source: str = "subscription"  # subscription | configured_schedule | future_commitment


@dataclass(frozen=True, slots=True)
class PostedScheduleTransaction:
    """Posted canonical transaction linked to a schedule identity."""

    schedule_id: str
    tx_date: date
    transaction_id: str
    amount: Decimal


@dataclass(frozen=True, slots=True)
class ForecastScheduleOccurrence:
    """Unposted future scheduled spending occurrence ready for date-indexed projection."""

    schedule_id: str
    schedule_name: str
    currency: str
    occurrence_date: date
    amount: Decimal
    cadence: str
    rule_kind: str
    source: str
    service_key: Optional[str] = None
    category: Optional[str] = None


@dataclass(frozen=True, slots=True)
class ForecastDateContext:
    """Explicit actual-vs-forecast date boundaries (adapted from Actual Budget `ForecastDateContext`)."""

    cycle_start_date: date
    actual_end_date: date
    first_forecast_date: Optional[date]
    forecast_end_date: date
    elapsed_days: int
    remaining_days: int
    is_completed_cycle: bool
    boundary_status: str  # confirmed_completed_cycle | confirmed_config_end | owner_override | estimated_from_history | estimated_default_30d
    cycle_overrun: bool = False
    overrun_days: int = 0


def adjust_for_weekend(d: date, solve_mode: str) -> date:
    """Move a Saturday/Sunday occurrence to Friday (`before`) or Monday (`after`).

    Adapted from Actual Budget `getDateWithSkippedWeekend` (`shared/schedules.ts`).
    """
    wd = d.weekday()  # Mon=0 .. Fri=4, Sat=5, Sun=6
    if wd < 5:
        return d
    if solve_mode == "after":
        shift = 7 - wd  # Sat(+2)->Mon, Sun(+1)->Mon
        return d + timedelta(days=shift) if d <= date.max - timedelta(days=shift) else date.max
    if solve_mode == "before":
        shift = wd - 4  # Sat(-1)->Fri, Sun(-2)->Fri
        return d - timedelta(days=shift) if d >= date.min + timedelta(days=shift) else date.min
    raise ValueError(f"Unknown weekend_solve_mode: {solve_mode!r}")


def _raw_occurrence_at_step(config: RecurConfig, step_index: int) -> Optional[date]:
    """Compute the raw (pre-weekend-shift) calendar occurrence at 0-based `step_index`.

    Honors Actual Budget's short-month and leap-year Feb-29 clamping rules:
    - `monthly` (`interval=1`, `3`, `6`, ...): anchors on `day_of_month` (or `start.day`),
      clamping days 29–31 to the target month's last calendar day (`-1` always uses last day).
    - `yearly`: anchors on `(start.month, day_of_month or start.day)`, clamping Feb 29 to
      Feb 28 in non-leap years and returning to Feb 29 in leap years.
    - `daily` / `weekly`: exact calendar day offset `step_index * interval` (or `* 7`).
    Returns `None` if date overflows `datetime.date.max`.
    """
    if step_index < 0:
        return None
    freq = config.frequency
    iv = config.interval

    if freq == "daily":
        delta_days = step_index * iv
        if delta_days > (date.max - config.start).days:
            return None
        return config.start + timedelta(days=delta_days)

    if freq == "weekly":
        delta_days = step_index * iv * 7
        if delta_days > (date.max - config.start).days:
            return None
        return config.start + timedelta(days=delta_days)

    if freq == "monthly":
        total_months = (config.start.year * 12 + (config.start.month - 1)) + step_index * iv
        yr, mo0 = divmod(total_months, 12)
        if yr > date.max.year:
            return None
        mo = mo0 + 1
        last_dom = _days_in_month(yr, mo)
        anchor = config.day_of_month if config.day_of_month is not None else config.start.day
        dom = last_dom if anchor == -1 else min(anchor, last_dom)
        return date(yr, mo, dom)

    if freq == "yearly":
        yr = config.start.year + step_index * iv
        if yr > date.max.year:
            return None
        mo = config.start.month
        last_dom = _days_in_month(yr, mo)
        anchor = config.day_of_month if config.day_of_month is not None else config.start.day
        dom = last_dom if anchor == -1 else min(anchor, last_dom)
        return date(yr, mo, dom)

    raise ValueError(f"Unsupported recurrence frequency: {freq!r}")


def _initial_step_near(config: RecurConfig, target_date: date) -> int:
    """Return a conservative lower-bound step index close to `target_date` (O(1) fast-forward).

    Pads backwards by enough steps to cover weekend-shift adjustment (up to 3 days) and
    short-month clamping so no valid occurrence near `target_date` can ever be skipped.
    """
    if target_date <= config.start:
        return 0
    padded_target = target_date - timedelta(days=4) if target_date > date.min + timedelta(days=4) else date.min
    if padded_target <= config.start:
        return 0
    iv = config.interval
    if config.frequency == "daily":
        return max(0, (padded_target - config.start).days // iv)
    if config.frequency == "weekly":
        return max(0, (padded_target - config.start).days // (7 * iv))
    if config.frequency == "monthly":
        month_diff = (padded_target.year - config.start.year) * 12 + (padded_target.month - config.start.month)
        return max(0, (month_diff - 1) // iv)
    if config.frequency == "yearly":
        year_diff = padded_target.year - config.start.year
        return max(0, (year_diff - 1) // iv)
    return 0


def get_schedule_dates(
    date_rule: RecurConfig | date,
    *,
    start: date,
    end: Optional[date] = None,
    count: Optional[int] = None,
    max_occurrences: int = MAX_SCHEDULE_OCCURRENCES,
) -> List[date]:
    """Expand a single date or `RecurConfig` into strictly ascending deduplicated dates.

    Adapted from Actual Budget `getScheduleDates` (`server/schedules/occurrences.ts`):
    - At least one of `end`, `count`, or an ending recurrence (`on_date` / `after_n_occurrences`)
      must bound expansion; an unbounded request raises `ValueError`.
    - Weekend shifting is applied before window filtering and deduplication so multiple
      occurrences moved onto the same weekday (e.g., Saturday and Sunday -> Monday) are
      emitted once.
    - Respects `max_occurrences` safeguard against runaway workloads.
    """
    if count is not None:
        if count < 0:
            raise ValueError(f"`count` must be non-negative, got {count!r}")
        if count == 0:
            return []
    if max_occurrences <= 0:
        raise ValueError(f"`max_occurrences` must be positive, got {max_occurrences!r}")
    if end is not None and end < start:
        return []

    if isinstance(date_rule, date):
        if date_rule >= start and (end is None or date_rule <= end):
            return [date_rule]
        return []

    is_open_ended = date_rule.end_mode == "never"
    if end is None and count is None and is_open_ended:
        raise ValueError("An open-ended recurrence needs an `end` date or a `count` to be expanded.")

    if date_rule.end_mode == "on_date" and date_rule.end_date is not None and date_rule.end_date < date_rule.start:
        return []
    if date_rule.end_mode == "after_n_occurrences" and (date_rule.end_occurrences or 0) == 0:
        return []

    # When end_mode == 'after_n_occurrences' AND skip_weekend is enabled (or day_of_month
    # precedes start.day on step 0), distinct valid occurrences must be counted from step 0.
    step0_raw = _raw_occurrence_at_step(date_rule, 0)
    needs_count_from_start = date_rule.end_mode == "after_n_occurrences" and (
        date_rule.skip_weekend or (step0_raw is not None and step0_raw < date_rule.start)
    )
    step = 0 if needs_count_from_start else _initial_step_near(date_rule, start)

    # Effective upper raw bound: pad by +2 days when skip_weekend='before' because a Saturday/Sunday
    # slightly after `end` can shift backwards into `[start, end]`.
    end_limit = end
    if date_rule.end_mode == "on_date" and date_rule.end_date is not None:
        # Actual Budget bounds raw occurrences at config.endDate (inclusive), then applies window `end`.
        raw_stop_date = date_rule.end_date
    else:
        raw_stop_date = None

    results: List[date] = []
    seen_output: set[date] = set()
    seen_total_count = 0
    last_total_date: Optional[date] = None
    needed_steps = (date_rule.end_occurrences or 0) * 4 + 32 if needs_count_from_start else 0
    max_raw_steps = min(MAX_SCHEDULE_OCCURRENCES * 8, max(max_occurrences * 4 + 32, needed_steps))
    steps_taken = 0

    while steps_taken < max_raw_steps:
        steps_taken += 1
        if date_rule.end_mode == "after_n_occurrences" and not needs_count_from_start:
            assert date_rule.end_occurrences is not None
            if step >= date_rule.end_occurrences:
                break

        raw_d = _raw_occurrence_at_step(date_rule, step)
        step += 1
        if raw_d is None:
            break
        if raw_d < date_rule.start:
            continue
        if raw_stop_date is not None and raw_d > raw_stop_date:
            break

        eff_d = adjust_for_weekend(raw_d, date_rule.weekend_solve_mode) if (date_rule.skip_weekend and date_rule.weekend_solve_mode) else raw_d

        if needs_count_from_start:
            if eff_d == last_total_date:
                continue
            last_total_date = eff_d
            seen_total_count += 1
            assert date_rule.end_occurrences is not None
            if seen_total_count > date_rule.end_occurrences:
                break

        # Stop once even a 'before'-shifted date cannot fall inside `end_limit`
        if end_limit is not None:
            if eff_d > end_limit:
                # For weekend solve 'before', raw_d could be 2 days ahead; if raw_d > end_limit + 2d, all future raw_d are strictly past end_limit
                pad_check = raw_d - timedelta(days=2) if raw_d > date.min + timedelta(days=2) else date.min
                if not date_rule.skip_weekend or pad_check > end_limit:
                    break
                continue

        if eff_d < start:
            continue

        if eff_d in seen_output:
            continue

        seen_output.add(eff_d)
        results.append(eff_d)
        if count is not None and len(results) >= count:
            break
        if len(results) >= max_occurrences:
            break

    return results


def get_future_occurrence_dates(
    schedule: ScheduleSpec,
    *,
    window_start: date,
    window_end: date,
    max_occurrences: int = MAX_SCHEDULE_OCCURRENCES,
) -> List[date]:
    """Expand a schedule's bounded occurrence dates inside `[window_start, window_end]`.

    Adapted from Actual Budget `getFutureOccurrenceDates` (`server/forecast/forecast-schedules.ts`),
    backed by `get_schedule_dates` so all calendar clamping, end conditions, and duplicate
    prevention are guaranteed without arbitrary small iteration caps.
    """
    if window_end < window_start:
        return []
    return get_schedule_dates(
        schedule.date_rule,
        start=window_start,
        end=window_end,
        max_occurrences=max_occurrences,
    )


def index_posted_schedule_transactions(
    transactions: Iterable[PostedScheduleTransaction],
) -> Dict[str, List[PostedScheduleTransaction]]:
    """Group posted schedule-linked transactions by `schedule_id`.

    Adapted from Actual Budget `indexPostedScheduleTransactions` (`shared/schedules.ts`).
    """
    by_schedule_id: Dict[str, List[PostedScheduleTransaction]] = {}
    for tx in transactions:
        if not tx.schedule_id:
            continue
        by_schedule_id.setdefault(tx.schedule_id, []).append(tx)
    return by_schedule_id


def get_schedule_occurrence_match_start_date(
    schedule: ScheduleSpec,
    occurrence_date: date,
) -> date:
    """Compute the inclusive lower bound for matching a posted transaction to `occurrence_date`.

    Adapted from Actual Budget `getScheduleOccurrenceMatchStartDate` (`shared/schedules.ts`):
    - Exact-date schedules (`exact_date=True` or single-date rules) require exact match on `occurrence_date`.
    - Approximate/recurring schedules allow `schedule.lookback_days` (default 2 days) to catch
      slightly early payments, clamped strictly after the previous occurrence (`prev + 1 day`)
      so a prior posted occurrence on a daily or every-2-days schedule can never hide the next
      due occurrence (Actual Budget #8558).
    """
    if schedule.exact_date or isinstance(schedule.date_rule, date) or schedule.lookback_days <= 0:
        return occurrence_date

    lookback = timedelta(days=schedule.lookback_days)
    lookback_start = occurrence_date - lookback if occurrence_date > date.min + lookback else date.min

    # Clamp strictly after any prior occurrence inside [lookback_start, occurrence_date - 1]
    prev_end = occurrence_date - ONE_DAY
    if prev_end >= lookback_start:
        prev_dates = get_schedule_dates(
            schedule.date_rule,
            start=lookback_start,
            end=prev_end,
            max_occurrences=16,
        )
        if prev_dates:
            floor = prev_dates[-1] + ONE_DAY
            if floor > lookback_start:
                return min(floor, occurrence_date)

    return lookback_start


def is_schedule_occurrence_posted(
    schedule: ScheduleSpec,
    occurrence_date: date,
    posted_transactions: Sequence[PostedScheduleTransaction],
) -> bool:
    """Check whether `occurrence_date` for `schedule` has already been posted.

    Adapted from Actual Budget `isScheduleOccurrencePosted` (`shared/schedules.ts`).
    Matches strictly on `schedule_id` within `[match_start_date, occurrence_date]` so
    earlier or later cycles and unrelated payees never interfere.
    """
    if not posted_transactions:
        return False
    match_start = get_schedule_occurrence_match_start_date(schedule, occurrence_date)
    sid = schedule.schedule_id
    for tx in posted_transactions:
        if tx.schedule_id == sid and match_start <= tx.tx_date <= occurrence_date:
            return True
    return False


def build_future_schedule_occurrences(
    schedules: Sequence[ScheduleSpec],
    *,
    window_start: date,
    window_end: date,
    posted_by_schedule_id: Dict[str, List[PostedScheduleTransaction]],
    max_occurrences_per_schedule: int = MAX_SCHEDULE_OCCURRENCES,
) -> Tuple[List[ForecastScheduleOccurrence], List[Dict[str, str]]]:
    """Build all unposted future schedule occurrences inside `[window_start, window_end]`.

    Adapted from Actual Budget `buildFutureScheduleOccurrences` (`server/forecast/forecast-schedules.ts`).
    Returns `(occurrences, skipped_already_posted)` so callers can project unposted items
    while transparently auditing already-completed occurrences that were excluded.
    """
    if window_end < window_start:
        return [], []

    occurrences: List[ForecastScheduleOccurrence] = []
    skipped_posted: List[Dict[str, str]] = []

    for sched in schedules:
        if sched.amount <= Decimal("0"):
            continue
        posted = posted_by_schedule_id.get(sched.schedule_id, ())
        occ_dates = get_future_occurrence_dates(
            sched,
            window_start=window_start,
            window_end=window_end,
            max_occurrences=max_occurrences_per_schedule,
        )
        for occ_d in occ_dates:
            if is_schedule_occurrence_posted(sched, occ_d, posted):
                skipped_posted.append(
                    {
                        "schedule_id": sched.schedule_id,
                        "service": sched.name,
                        "occurrence_date": occ_d.isoformat(),
                        "reason": "already_posted_in_match_window",
                    }
                )
                continue
            occurrences.append(
                ForecastScheduleOccurrence(
                    schedule_id=sched.schedule_id,
                    schedule_name=sched.name,
                    currency=sched.currency,
                    occurrence_date=occ_d,
                    amount=sched.amount,
                    cadence=sched.cadence,
                    rule_kind=sched.rule_kind,
                    source=sched.source,
                    service_key=sched.service_key,
                    category=sched.category,
                )
            )

    occurrences.sort(key=lambda o: (o.occurrence_date, o.schedule_id))
    return occurrences, skipped_posted


def build_forecast_date_context(
    *,
    cycle_start_date: date,
    actual_as_of_date: date,
    cycle_last_tx_date: date,
    is_completed_cycle: bool,
    verified_cycle_end_date: Optional[date],
    estimated_cycle_days: int,
    boundary_status: str,
    allow_override_on_active: bool = False,
) -> ForecastDateContext:
    """Build exact actual-vs-forecast date boundaries for an income cycle.

    Adapted from Actual Budget `buildForecastDateContext` (`server/forecast/forecast-projection.ts`),
    extended for Money and Accounting's irregular owner-confirmed income cycles:
    - Completed cycles ALWAYS honor their verified actual ending date (`remaining_days = 0`).
    - Active cycles strictly partition `[cycle_start_date, actual_end_date]` (ACTUAL) and
      `[actual_end_date + 1 day, forecast_end_date]` (FORECAST) with zero overlap.
    - Active cycles exceeding their estimated duration never drop actual overrun days and
      never invent a synthetic future allowance date unless caller provided an explicit override.
    """
    if is_completed_cycle and verified_cycle_end_date is not None:
        end_d = max(cycle_start_date, verified_cycle_end_date)
        eff_as_of = min(max(actual_as_of_date, cycle_last_tx_date), end_d)
        # A completed cycle's verified boundary ends at `end_d`; clamp actual window to end_d
        if actual_as_of_date >= end_d:
            eff_as_of = end_d
        elapsed = max(1, (eff_as_of - cycle_start_date).days + 1)
        remaining = max(0, (end_d - eff_as_of).days)
        first_fc = eff_as_of + ONE_DAY if remaining > 0 else None
        return ForecastDateContext(
            cycle_start_date=cycle_start_date,
            actual_end_date=eff_as_of,
            first_forecast_date=first_fc,
            forecast_end_date=end_d,
            elapsed_days=elapsed,
            remaining_days=remaining,
            is_completed_cycle=True,
            boundary_status=boundary_status,
            cycle_overrun=False,
            overrun_days=0,
        )

    # Active (incomplete) cycle or explicit owner-configured end date
    if verified_cycle_end_date is not None and not allow_override_on_active:
        raw_end = max(cycle_start_date, verified_cycle_end_date)
    else:
        raw_end = cycle_start_date + timedelta(days=max(1, estimated_cycle_days) - 1)

    eff_as_of = max(cycle_start_date, actual_as_of_date, cycle_last_tx_date)
    overrun_days = max(0, (eff_as_of - raw_end).days)
    cycle_overrun = overrun_days > 0
    forecast_end = max(raw_end, eff_as_of)
    elapsed = max(1, (eff_as_of - cycle_start_date).days + 1)
    remaining = max(0, (forecast_end - eff_as_of).days)
    first_fc = eff_as_of + ONE_DAY if remaining > 0 else None

    return ForecastDateContext(
        cycle_start_date=cycle_start_date,
        actual_end_date=eff_as_of,
        first_forecast_date=first_fc,
        forecast_end_date=forecast_end,
        elapsed_days=elapsed,
        remaining_days=remaining,
        is_completed_cycle=False,
        boundary_status=boundary_status,
        cycle_overrun=cycle_overrun,
        overrun_days=overrun_days,
    )


def index_schedule_occurrences(
    future_occurrences: Sequence[ForecastScheduleOccurrence],
    *,
    first_forecast_date: Optional[date],
    forecast_end_date: date,
) -> Dict[date, List[ForecastScheduleOccurrence]]:
    """Index future schedule occurrences by calendar date strictly inside `[first_forecast_date, forecast_end_date]`.

    Adapted from Actual Budget `indexScheduleOccurrences` (`server/forecast/forecast-projection.ts`)
    for O(1) per-day lookup during cumulative forecast projection.
    """
    if first_forecast_date is None or forecast_end_date < first_forecast_date:
        return {}
    by_date: Dict[date, List[ForecastScheduleOccurrence]] = {}
    for occ in future_occurrences:
        if occ.occurrence_date < first_forecast_date or occ.occurrence_date > forecast_end_date:
            continue
        by_date.setdefault(occ.occurrence_date, []).append(occ)
    return by_date


# =============================================================================
# Recurring-Payment Pattern Discovery (adapted from Actual Budget find-schedules.ts
# and shared/rules.ts `getApproxNumberThreshold`)
# =============================================================================

_D_ZERO = Decimal("0")
_D_ONE = Decimal("1")
_D_Q2 = Decimal("0.01")
_D_Q4 = Decimal("0.0001")

# Supported billing cadences mapped to `(name, frequency, interval, nominal_days, primary_tol, delayed_tol, band_min, band_max, rank_order)`
_DISCOVERY_CADENCE_SPECS: Tuple[Tuple[str, str, int, int, int, int, int, int, int], ...] = (
    ("weekly", "weekly", 1, 7, 2, 2, 5, 9, 1),
    ("biweekly", "weekly", 2, 14, 2, 4, 12, 17, 2),
    ("monthly", "monthly", 1, 30, 3, 7, 25, 35, 3),
    ("quarterly", "monthly", 3, 91, 5, 10, 80, 102, 4),
    ("semiannual", "monthly", 6, 182, 7, 14, 165, 200, 5),
    ("annual", "yearly", 1, 365, 7, 15, 345, 385, 6),
)


@dataclass(frozen=True, slots=True)
class ScheduleObservation:
    """Single dated monetary observation supplied to recurring schedule discovery."""

    tx_id: str
    tx_date: date
    amount: Decimal


@dataclass(frozen=True, slots=True)
class MatchedOccurrence:
    """Pairing between an expected schedule date and an observed transaction."""

    expected_date: date
    tx_id: str
    tx_date: date
    amount: Decimal
    day_diff: int
    date_rank: Decimal
    exact_date: bool
    exact_amount: bool
    approx_amount: bool
    is_delayed: bool


@dataclass(frozen=True, slots=True)
class DiscoveredSchedulePattern:
    """Ranked candidate schedule pattern (adapted from Actual Budget `find-schedules.ts`)."""

    cadence: str
    recur_config: RecurConfig
    start_date: date
    rank: Decimal
    normalized_rank: Decimal
    matched_occurrences: Tuple[MatchedOccurrence, ...]
    expected_slot_count: int
    matched_slot_count: int
    total_unique_dates: int
    slot_hit_ratio: Decimal
    observation_coverage: Decimal
    exact_date: bool
    exact_amount: bool
    approx_amount: bool
    is_confirmed_calendar_anchor: bool
    calendar_anchor_day: Optional[int]
    uses_month_last_day: bool
    anchor_amount: Decimal
    unmatched_tx_ids: Tuple[str, ...]
    duplicate_slot_tx_ids: Tuple[str, ...]


def approx_amount_threshold(amount: Decimal) -> Decimal:
    """Return Actual Budget's 7.5% approximate-amount tolerance in exact `Decimal`.

    Adapted from `getApproxNumberThreshold` (`packages/loot-core/src/shared/rules.ts`).
    """
    return (abs(amount) * APPROX_AMOUNT_TOLERANCE_RATIO).quantize(_D_Q2, rounding=ROUND_HALF_UP)


def amounts_match_approx(amount_a: Decimal, amount_b: Decimal) -> bool:
    """Return True when `amount_b` falls within `amount_a ± approx_amount_threshold(amount_a)`."""
    thresh = approx_amount_threshold(amount_a)
    return (amount_a - thresh) <= amount_b <= (amount_a + thresh)


_DATE_RANK_TABLE: Tuple[Decimal, ...] = tuple(
    (_D_ONE / Decimal(k + 1)).quantize(_D_Q4, rounding=ROUND_HALF_UP) for k in range(32)
)


def date_distance_rank(expected_date: date, actual_date: date) -> Decimal:
    """Compute Actual Budget's date-proximity rank `1 / (|dayDiff| + 1)`.

    Adapted from `getRank` (`packages/loot-core/src/server/schedules/find-schedules.ts`):
    exact same day -> `1.0000`, 1 day off -> `0.5000`, 2 days off -> `0.3333`, etc.
    """
    day_diff = abs((expected_date - actual_date).days)
    if day_diff < len(_DATE_RANK_TABLE):
        return _DATE_RANK_TABLE[day_diff]
    return (_D_ONE / Decimal(day_diff + 1)).quantize(_D_Q4, rounding=ROUND_HALF_UP)


def _step_back_date(config: RecurConfig, current_start: date) -> Optional[date]:
    """Step one recurrence interval backward from `current_start`, preserving calendar anchor."""
    freq = config.frequency
    iv = config.interval
    if freq == "daily":
        delta = timedelta(days=iv)
        return current_start - delta if current_start >= date.min + delta else None
    if freq == "weekly":
        delta = timedelta(days=7 * iv)
        return current_start - delta if current_start >= date.min + delta else None
    if freq == "monthly":
        total_months = (current_start.year * 12 + (current_start.month - 1)) - iv
        if total_months < 0:
            return None
        yr, mo0 = divmod(total_months, 12)
        if yr < date.min.year:
            return None
        mo = mo0 + 1
        last_dom = _days_in_month(yr, mo)
        anchor = config.day_of_month if config.day_of_month is not None else current_start.day
        dom = last_dom if anchor == -1 else min(anchor, last_dom)
        return date(yr, mo, dom)
    if freq == "yearly":
        yr = current_start.year - iv
        if yr < date.min.year:
            return None
        mo = current_start.month
        last_dom = _days_in_month(yr, mo)
        anchor = config.day_of_month if config.day_of_month is not None else current_start.day
        dom = last_dom if anchor == -1 else min(anchor, last_dom)
        return date(yr, mo, dom)
    return None


def find_pattern_start_date(
    config: RecurConfig,
    observations: Sequence[ScheduleObservation],
    *,
    date_tolerance_days: int = 3,
    allow_single_gap: bool = True,
) -> date:
    """Walk backward from `config.start` to identify the likely schedule commencement date.

    Adapted from Actual Budget `findStartDate` (`server/schedules/find-schedules.ts`),
    operating on pre-loaded in-memory observations without SQL queries and tolerating an
    isolated missed billing cycle when earlier contiguous occurrences exist.
    """
    if not observations:
        return config.start
    obs_dates = sorted(o.tx_date for o in observations)
    earliest_obs_date = obs_dates[0]
    current = config.start
    best_start = current
    consecutive_misses = 0
    max_misses = 1 if allow_single_gap else 0
    steps = 0

    while steps < MAX_SCHEDULE_OCCURRENCES:
        steps += 1
        prev_d = _step_back_date(config, current)
        if prev_d is None or prev_d < earliest_obs_date - timedelta(days=date_tolerance_days):
            break
        lo_d = prev_d - timedelta(days=date_tolerance_days) if prev_d > date.min + timedelta(days=date_tolerance_days) else date.min
        hi_d = prev_d + timedelta(days=date_tolerance_days) if prev_d < date.max - timedelta(days=date_tolerance_days) else date.max
        pos = bisect.bisect_left(obs_dates, lo_d)
        hit = pos < len(obs_dates) and obs_dates[pos] <= hi_d
        if hit:
            best_start = prev_d
            consecutive_misses = 0
            current = prev_d
        else:
            consecutive_misses += 1
            if consecutive_misses > max_misses:
                break
            current = prev_d
    return best_start


def match_schedule_pattern(
    observations: Sequence[ScheduleObservation],
    cadence: str,
    config: RecurConfig,
    *,
    primary_tolerance_days: int = 3,
    delayed_tolerance_days: int = 7,
    anchor_amount: Optional[Decimal] = None,
    uses_month_last_day: bool = False,
    compute_start_date: bool = True,
) -> Optional[DiscoveredSchedulePattern]:
    """Match dated observations against expected occurrences of `config` and score the fit.

    Adapted from Actual Budget `matchSchedules` & `schedulesForPattern` (`find-schedules.ts`):
    - Reuses `get_schedule_dates` for month-end and leap-year calendar expansion.
    - Scores date proximity via `date_distance_rank` (`1 / (|dayDiff| + 1)`).
    - Evaluates exact vs approximate amount matching via `approx_amount_threshold` (7.5%).
    - Tolerates an isolated missed, delayed, or duplicate billing event without discarding
      an otherwise consistent schedule, while rejecting patterns whose expected slots mostly go empty.
    """
    if len(observations) < 2:
        return None

    ordered = sorted(observations, key=lambda o: (o.tx_date, o.tx_id))
    first_d = ordered[0].tx_date
    last_d = ordered[-1].tx_date
    if first_d == last_d:
        return None

    pad = timedelta(days=max(primary_tolerance_days, delayed_tolerance_days))
    win_start = first_d - pad if first_d > date.min + pad else date.min
    win_end = last_d + pad if last_d < date.max - pad else date.max

    # Ensure config.start covers window start without shifting calendar anchor
    cfg_start = config.start
    while cfg_start > first_d:
        prev_s = _step_back_date(config, cfg_start)
        if prev_s is None:
            break
        cfg_start = prev_s
    eval_cfg = RecurConfig(
        frequency=config.frequency,
        start=cfg_start,
        interval=config.interval,
        day_of_month=config.day_of_month,
        end_mode=config.end_mode,
        end_date=config.end_date,
        end_occurrences=config.end_occurrences,
        skip_weekend=config.skip_weekend,
        weekend_solve_mode=config.weekend_solve_mode,
    )

    expected_dates = get_schedule_dates(
        eval_cfg,
        start=win_start,
        end=win_end,
        max_occurrences=MAX_SCHEDULE_OCCURRENCES,
    )
    if not expected_dates:
        return None

    # Keep expected slots spanning the observed active range (first matched .. last matched)
    ref_amount = anchor_amount if anchor_amount is not None else ordered[-1].amount
    max_tol = max(primary_tolerance_days, delayed_tolerance_days)
    obs_dates = [o.tx_date for o in ordered]
    max_tol_delta = timedelta(days=max_tol)
    pri_tol_delta = timedelta(days=primary_tolerance_days)

    used_indices: set[int] = set()
    slot_matches: List[Tuple[int, MatchedOccurrence]] = []
    duplicate_slot_ids: List[str] = []

    for s_idx, exp_d in enumerate(expected_dates):
        lo_d = exp_d - max_tol_delta if exp_d > date.min + max_tol_delta else date.min
        hi_d = exp_d + max_tol_delta if exp_d < date.max - max_tol_delta else date.max
        lo_i = bisect.bisect_left(obs_dates, lo_d)
        hi_i = bisect.bisect_right(obs_dates, hi_d)

        best_i: Optional[int] = None
        best_key: Optional[Tuple[int, int, Decimal, str]] = None
        for i in range(lo_i, hi_i):
            if i in used_indices:
                continue
            obs = ordered[i]
            diff = abs((obs.tx_date - exp_d).days)
            amt_delta = abs(obs.amount - ref_amount)
            is_delayed_flag = 1 if diff > primary_tolerance_days else 0
            cand_key = (is_delayed_flag, diff, amt_delta, obs.tx_id)
            if best_key is None or cand_key < best_key:
                best_key = cand_key
                best_i = i
        if best_i is None:
            continue

        obs = ordered[best_i]
        used_indices.add(best_i)
        diff = abs((obs.tx_date - exp_d).days)
        rank = date_distance_rank(exp_d, obs.tx_date)
        slot_matches.append(
            (
                s_idx,
                MatchedOccurrence(
                    expected_date=exp_d,
                    tx_id=obs.tx_id,
                    tx_date=obs.tx_date,
                    amount=obs.amount,
                    day_diff=diff,
                    date_rank=rank,
                    exact_date=(diff == 0),
                    exact_amount=(obs.amount == ref_amount),
                    approx_amount=amounts_match_approx(ref_amount, obs.amount),
                    is_delayed=(diff > primary_tolerance_days),
                ),
            )
        )
        # Identify duplicate extra observations landing inside the same slot tolerance window
        p_lo = exp_d - pri_tol_delta if exp_d > date.min + pri_tol_delta else date.min
        p_hi = exp_d + pri_tol_delta if exp_d < date.max - pri_tol_delta else date.max
        p_lo_i = bisect.bisect_left(obs_dates, p_lo)
        p_hi_i = bisect.bisect_right(obs_dates, p_hi)
        for j in range(p_lo_i, p_hi_i):
            if j in used_indices:
                continue
            used_indices.add(j)
            duplicate_slot_ids.append(ordered[j].tx_id)

    if len(slot_matches) < 2:
        return None

    first_slot_idx = slot_matches[0][0]
    last_slot_idx = slot_matches[-1][0]
    active_slot_count = (last_slot_idx - first_slot_idx) + 1
    matched_occs = tuple(m for _, m in slot_matches)
    matched_slots = len(matched_occs)

    unique_dates = len({o.tx_date for o in ordered})
    matched_unique_dates = len({m.tx_date for m in matched_occs})

    slot_hit_ratio = (Decimal(matched_slots) / Decimal(active_slot_count)).quantize(_D_Q4, rounding=ROUND_HALF_UP)
    obs_cov = (Decimal(matched_unique_dates) / Decimal(max(1, unique_dates))).quantize(_D_Q4, rounding=ROUND_HALF_UP)

    rank_sum = sum((m.date_rank for m in matched_occs), _D_ZERO).quantize(_D_Q4, rounding=ROUND_HALF_UP)
    norm_rank = (rank_sum / Decimal(active_slot_count)).quantize(_D_Q4, rounding=ROUND_HALF_UP)

    exact_date = all(m.exact_date for m in matched_occs)
    exact_amount = all(m.exact_amount for m in matched_occs)
    approx_amount = all(m.approx_amount for m in matched_occs)
    all_primary = all(not m.is_delayed for m in matched_occs)

    # Confirm calendar anchor ONLY when every matched occurrence hits the exact calendar date
    # (or every matched occurrence on weekly/biweekly hits the exact weekday step) and no
    # non-duplicate observations escaped the pattern.
    unmatched_ids = tuple(ordered[i].tx_id for i in range(len(ordered)) if i not in used_indices)
    is_confirmed_anchor = exact_date and all_primary and len(unmatched_ids) == 0

    latest_matched_exp = matched_occs[-1].expected_date
    first_matched_exp = matched_occs[0].expected_date
    if compute_start_date:
        commenced = find_pattern_start_date(
            RecurConfig(
                frequency=eval_cfg.frequency,
                start=latest_matched_exp,
                interval=eval_cfg.interval,
                day_of_month=eval_cfg.day_of_month,
            ),
            ordered,
            date_tolerance_days=max_tol,
            allow_single_gap=True,
        )
    else:
        commenced = first_matched_exp
    final_cfg = RecurConfig(
        frequency=eval_cfg.frequency,
        start=commenced,
        interval=eval_cfg.interval,
        day_of_month=eval_cfg.day_of_month,
    )

    return DiscoveredSchedulePattern(
        cadence=cadence,
        recur_config=final_cfg,
        start_date=commenced,
        rank=rank_sum,
        normalized_rank=norm_rank,
        matched_occurrences=matched_occs,
        expected_slot_count=active_slot_count,
        matched_slot_count=matched_slots,
        total_unique_dates=unique_dates,
        slot_hit_ratio=slot_hit_ratio,
        observation_coverage=obs_cov,
        exact_date=exact_date,
        exact_amount=exact_amount,
        approx_amount=approx_amount,
        is_confirmed_calendar_anchor=is_confirmed_anchor,
        calendar_anchor_day=eval_cfg.day_of_month,
        uses_month_last_day=uses_month_last_day,
        anchor_amount=ref_amount,
        unmatched_tx_ids=unmatched_ids,
        duplicate_slot_tx_ids=tuple(duplicate_slot_ids),
    )


def _is_month_last_day(d: date) -> bool:
    return d.day == _days_in_month(d.year, d.month)


def discover_best_schedule_pattern(
    observations: Sequence[ScheduleObservation],
    *,
    min_slot_hit_ratio: Decimal = Decimal("0.60"),
    min_observation_coverage: Decimal = Decimal("0.65"),
    min_normalized_rank: Decimal = Decimal("0.45"),
) -> Optional[DiscoveredSchedulePattern]:
    """Discover and rank competing recurring patterns for an observation series.

    Adapted from Actual Budget `weekly`, `every2weeks`, `monthly`, `monthlyLastDay`,
    and `findSchedules` (`server/schedules/find-schedules.ts`), extended cleanly to:
    - Cover weekly, biweekly, monthly (fixed day and month-last-day `-1`), quarterly,
      semiannual, and annual cadences using Feature 2's `get_schedule_dates`.
    - Rank cadences by empirical interval fit first and short-circuit immediately on a
      100% exact confirmed calendar anchor, capping candidate anchors to the top-3
      most frequent observed dates/days for bounded speed at 50k+ scale.
    - Reject irregular low-alignment series while tolerating isolated missed, delayed,
      or duplicate payments.
    - Never collapse distinct subscriptions solely by payee.
    """
    if len(observations) < 2:
        return None
    ordered = sorted(observations, key=lambda o: (o.tx_date, o.tx_id))
    unique_dates = sorted({o.tx_date for o in ordered})
    n_unique = len(unique_dates)
    if n_unique < 2:
        return None

    total_span_days = (unique_dates[-1] - unique_dates[0]).days
    if total_span_days <= 0:
        return None

    consec_ivs = [(unique_dates[k] - unique_dates[k - 1]).days for k in range(1, n_unique)]
    any_last_dom = any(_is_month_last_day(d) for d in unique_dates)
    all_last_dom = all(_is_month_last_day(d) for d in unique_dates)
    max_dom = max(d.day for d in unique_dates)
    dom_counts = Counter(d.day for d in unique_dates)
    top_doms = sorted(
        {dom for dom, _ in dom_counts.most_common(3)}
        | ({max_dom} if max_dom >= 29 else set())
    )

    # Order cadences by empirical consecutive-interval match count descending so the winning
    # cadence is evaluated first (enabling exact-anchor short-circuiting).
    scored_specs = []
    for spec in _DISCOVERY_CADENCE_SPECS:
        band_lo, band_hi = spec[6], spec[7]
        if total_span_days < band_lo:
            continue
        in_band = sum(1 for iv_d in consec_ivs if band_lo <= iv_d <= band_hi)
        scored_specs.append((in_band, -spec[8], spec))
    scored_specs.sort(reverse=True)

    candidates: List[Tuple[Tuple[Any, ...], DiscoveredSchedulePattern, int]] = []
    found_perfect_anchor = False

    for in_band, _, (cad_name, freq, iv, nom_days, pri_tol, del_tol, band_lo, band_hi, order_rank) in scored_specs:
        if found_perfect_anchor:
            break

        # O(1) mathematical slot-bound pruning before expanding any dates
        approx_slots = max(2, (total_span_days // nom_days) + 1)
        paused_resumed_eligible = len(consec_ivs) >= 2 and in_band * 3 >= len(consec_ivs) * 2
        max_possible_hit = Decimal(n_unique + 1) / Decimal(max(1, approx_slots - 1))
        max_possible_cov = Decimal(approx_slots + 2) / Decimal(n_unique)
        if max_possible_cov < min_observation_coverage:
            continue
        if max_possible_hit < min_slot_hit_ratio and not paused_resumed_eligible:
            continue

        configs_to_try: List[Tuple[RecurConfig, bool]] = []
        seen_cfg_keys: set[Tuple[Any, ...]] = set()

        def _add_cfg(rc: RecurConfig, is_last_day: bool = False) -> None:
            if rc.frequency == "weekly":
                key: Tuple[Any, ...] = (rc.frequency, rc.interval, rc.start.toordinal() % (7 * rc.interval), is_last_day)
            else:
                key = (
                    rc.frequency,
                    rc.interval,
                    rc.start.month % rc.interval if rc.frequency == "monthly" else rc.start.month,
                    rc.day_of_month,
                    is_last_day,
                )
            if key not in seen_cfg_keys:
                seen_cfg_keys.add(key)
                configs_to_try.append((rc, is_last_day))

        if freq == "weekly":
            mod = 7 * iv
            phase_counts = Counter(d.toordinal() % mod for d in unique_dates)
            top_phases = {p for p, _ in phase_counts.most_common(3)}
            phase_rep: Dict[int, date] = {}
            for d in unique_dates:
                ph = d.toordinal() % mod
                if ph in top_phases and ph not in phase_rep:
                    phase_rep[ph] = d
            for ad in phase_rep.values():
                _add_cfg(RecurConfig("weekly", start=ad, interval=iv), False)
        elif freq == "monthly":
            if iv == 1:
                phase_reps = [unique_dates[0]]
            else:
                ph_counts = Counter(d.month % iv for d in unique_dates)
                top_phs = {p for p, _ in ph_counts.most_common(2)}
                ph_map: Dict[int, date] = {}
                for d in unique_dates:
                    ph = d.month % iv
                    if ph in top_phs and ph not in ph_map:
                        ph_map[ph] = d
                phase_reps = list(ph_map.values())
            for base_d in phase_reps:
                m_days = _days_in_month(base_d.year, base_d.month)
                for dom in top_doms:
                    _add_cfg(
                        RecurConfig("monthly", start=date(base_d.year, base_d.month, min(dom, m_days)), interval=iv, day_of_month=dom),
                        False,
                    )
                if any_last_dom:
                    _add_cfg(
                        RecurConfig("monthly", start=date(base_d.year, base_d.month, m_days), interval=iv, day_of_month=-1),
                        True,
                    )
        elif freq == "yearly":
            md_counts = Counter((d.month, d.day) for d in unique_dates)
            top_mds = {md for md, _ in md_counts.most_common(3)}
            has_feb29 = any(d.month == 2 and d.day == 29 for d in unique_dates)
            seen_md: set[Tuple[int, int]] = set()
            for ad in unique_dates:
                md = (ad.month, ad.day)
                if md not in top_mds or md in seen_md:
                    continue
                seen_md.add(md)
                dom = 29 if (ad.month == 2 and has_feb29) else ad.day
                clamped_dom = min(dom, _days_in_month(ad.year, ad.month))
                _add_cfg(RecurConfig("yearly", start=date(ad.year, ad.month, clamped_dom), interval=iv, day_of_month=dom), False)

        for rc, is_last_day in configs_to_try:
            pat = match_schedule_pattern(
                ordered,
                cad_name,
                rc,
                primary_tolerance_days=pri_tol,
                delayed_tolerance_days=del_tol,
                uses_month_last_day=is_last_day,
                compute_start_date=False,
            )
            if pat is None or pat.observation_coverage < min_observation_coverage:
                continue

            avg_match_rank = (pat.rank / Decimal(max(1, pat.matched_slot_count))).quantize(_D_Q4, rounding=ROUND_HALF_UP)
            paused_resumed_ok = (
                paused_resumed_eligible
                and pat.observation_coverage >= Decimal("0.80")
                and avg_match_rank >= Decimal("0.60")
                and all(not m.is_delayed for m in pat.matched_occurrences)
            )
            if pat.slot_hit_ratio < min_slot_hit_ratio:
                if not paused_resumed_ok:
                    continue
            elif pat.normalized_rank < min_normalized_rank:
                if not paused_resumed_ok:
                    continue

            primary_hits = sum(1 for m in pat.matched_occurrences if not m.is_delayed)
            if primary_hits * 2 < pat.matched_slot_count:
                continue

            if not paused_resumed_ok and pat.expected_slot_count > pat.matched_slot_count + 1:
                exp_matched = [m.expected_date for m in pat.matched_occurrences]
                max_gap_days = max((exp_matched[k] - exp_matched[k - 1]).days for k in range(1, len(exp_matched)))
                if max_gap_days > (nom_days * 2 + del_tol):
                    continue

            last_day_pref = 1 if (is_last_day and all_last_dom and max_dom < 31) else (0 if is_last_day else 1)
            score_key = (
                1 if pat.is_confirmed_calendar_anchor else 0,
                pat.observation_coverage,
                pat.slot_hit_ratio,
                pat.normalized_rank,
                pat.rank,
                1 if pat.exact_date else 0,
                last_day_pref,
                -order_rank,
            )
            candidates.append((score_key, pat, max(pri_tol, del_tol)))
            if (
                pat.is_confirmed_calendar_anchor
                and pat.slot_hit_ratio == _D_ONE
                and pat.observation_coverage == _D_ONE
            ):
                found_perfect_anchor = True

    if not candidates:
        return None
    candidates.sort(key=lambda item: item[0], reverse=True)
    _, winner, win_tol = candidates[0]

    latest_matched_exp = winner.matched_occurrences[-1].expected_date
    commenced = find_pattern_start_date(
        RecurConfig(
            frequency=winner.recur_config.frequency,
            start=latest_matched_exp,
            interval=winner.recur_config.interval,
            day_of_month=winner.recur_config.day_of_month,
        ),
        ordered,
        date_tolerance_days=win_tol,
        allow_single_gap=True,
    )
    if commenced == winner.start_date:
        return winner
    final_cfg = RecurConfig(
        frequency=winner.recur_config.frequency,
        start=commenced,
        interval=winner.recur_config.interval,
        day_of_month=winner.recur_config.day_of_month,
    )
    return DiscoveredSchedulePattern(
        cadence=winner.cadence,
        recur_config=final_cfg,
        start_date=commenced,
        rank=winner.rank,
        normalized_rank=winner.normalized_rank,
        matched_occurrences=winner.matched_occurrences,
        expected_slot_count=winner.expected_slot_count,
        matched_slot_count=winner.matched_slot_count,
        total_unique_dates=winner.total_unique_dates,
        slot_hit_ratio=winner.slot_hit_ratio,
        observation_coverage=winner.observation_coverage,
        exact_date=winner.exact_date,
        exact_amount=winner.exact_amount,
        approx_amount=winner.approx_amount,
        is_confirmed_calendar_anchor=winner.is_confirmed_calendar_anchor,
        calendar_anchor_day=winner.calendar_anchor_day,
        uses_month_last_day=winner.uses_month_last_day,
        anchor_amount=winner.anchor_amount,
        unmatched_tx_ids=winner.unmatched_tx_ids,
        duplicate_slot_tx_ids=winner.duplicate_slot_tx_ids,
    )
