"""Bounded schedule recurrence expansion, posted-transaction occurrence matching,
and forecast date-boundary/indexing primitives adapted from official Actual Budget
source code.

Upstream provenance:
- Repository: https://github.com/actualbudget/actual
- Commit: 9f48aa39b69ba1c28b1b2124dfa689f04613e4df (2026-12-18)
- Tag/Describe: v26.4.0-1266-g9f48aa39b
- License: MIT
- Local archive: C:\\Users\\mhyah\\Desktop\\Finance Scripts Test\\Actual Budget
  (preserved under owner-authorized local path because external drive E: was not
  mounted during Feature 2 implementation)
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
  (`calendar`, `dataclasses`, `datetime`, `decimal`, `typing`) instead of
  `date-fns`, `@rschedule/core`, or Actual Budget's SQLite/AQL runtime.
- Preserves exact `Decimal` monetary arithmetic and strict per-currency isolation
  (SAR, MYR, PKR never blended).
- Omits Actual Budget balance-projection and rule-engine layers that belong outside
  Feature 2 (Spending Forecasts).
"""

from __future__ import annotations

import calendar
from dataclasses import dataclass
from datetime import date, timedelta
from decimal import Decimal
from typing import Dict, Iterable, List, Optional, Sequence, Tuple

from .fava_primitives import ONE_DAY

MAX_SCHEDULE_OCCURRENCES = 10_000  # Matches Actual Budget getFutureOccurrenceDates maxIterations safety cap
DEFAULT_POSTED_LOOKBACK_DAYS = 2  # Matches Actual Budget getScheduleOccurrenceMatchStartDate 2-day early-pay lookback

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
        last_dom = calendar.monthrange(yr, mo)[1]
        anchor = config.day_of_month if config.day_of_month is not None else config.start.day
        dom = last_dom if anchor == -1 else min(anchor, last_dom)
        return date(yr, mo, dom)

    if freq == "yearly":
        yr = config.start.year + step_index * iv
        if yr > date.max.year:
            return None
        mo = config.start.month
        last_dom = calendar.monthrange(yr, mo)[1]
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
