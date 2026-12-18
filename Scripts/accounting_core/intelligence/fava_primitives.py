"""Currency-separated aggregation, hierarchical trees, date intervals, binary-search
date slicing, and chart-series builders adapted from official Fava source code.

Upstream provenance:
- Repository: https://github.com/beancount/fava
- Commit: 80e87ed98eb4e0491a061c9f35fc936a4fc0c55f (2026-12-13)
- License: MIT
- Local archive: E:\\Source Codes\\Fava
- Adapted source files:
  - src/fava/core/inventory.py (`SimpleCounterInventory`, `CounterInventory.add_inventory`)
  - src/fava/beans/account.py (`parent`, `account_tester`)
  - src/fava/core/tree.py (`TreeNode`, `Tree`, `SerialisedTreeNode`)
  - src/fava/beans/helpers.py (`slice_entry_dates`)
  - src/fava/util/date.py (`DateRange`, `Interval`, `Year`, `Quarter`, `Month`,
    `Week`, `Day`, `get_interval`, `interval_ends`, `dateranges`,
    `InvalidDateRangeError`, `ONE_DAY`)
  - src/fava/core/charts.py (`ChartModule.hierarchy`, `ChartModule.interval_totals`,
    `ChartModule.linechart`, `DateAndBalance`)

Upstream license notice (preserved verbatim per MIT License):
--------------------------------------------------------------------------------
The MIT License (MIT)

Copyright (c) 2015-2016 Dominik Aumayr <dominik@aumayr.name>

Permission is hereby granted, free of charge, to any person obtaining a copy
of this software and associated documentation files (the "Software"), to deal
in the Software without restriction, including without limitation the rights
to use, copy, modify, merge, publish, distribute, sublicense, and/or sell
copies of the Software, and to permit persons to whom the Software is
furnished to do so, subject to the following conditions:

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
- Zero third-party dependencies: replaced `msgspec.Struct`, Flask, and Beancount
  imports with Python 3.11 stdlib (`dataclasses`, `bisect`, `decimal`, `datetime`).
- Preserves strict currency isolation (`Decimal` per ISO currency key; never blends
  SAR, MYR, PKR, or other currencies).
"""

from __future__ import annotations

import datetime as dt
from abc import ABC, abstractmethod
from bisect import bisect_left
from collections import defaultdict
from dataclasses import dataclass
from datetime import timedelta
from decimal import Decimal
from itertools import pairwise
from operator import attrgetter
from typing import Any, Callable, Dict, Iterable, Iterator, List, Mapping, Optional, Sequence, Tuple, TypeVar

from ..money import ZERO as D_ZERO, money_str

ONE_DAY = timedelta(1)
_T = TypeVar("_T")
_get_date = attrgetter("date")


# =============================================================================
# Currency-separated Decimal inventory (from fava/core/inventory.py)
# =============================================================================


class SimpleCounterInventory(dict[str, Decimal]):
    """A lightweight currency-separated Decimal inventory (`currency -> Decimal`).

    Adapted from Fava `SimpleCounterInventory` and `CounterInventory.add_inventory`.
    Maintains exact `Decimal` totals per currency and automatically prunes zero
    entries so `is_empty()` is exact without mixing currencies.
    """

    def is_empty(self) -> bool:
        """Check if the inventory has no non-zero currency balances."""
        return not bool(self)

    def add(self, key: str, number: Decimal) -> None:
        """Add `number` to currency `key`, pruning exact zero balances."""
        new_num = number + self.get(key, D_ZERO)
        if new_num == D_ZERO:
            self.pop(key, None)
        else:
            self[key] = new_num

    def add_inventory(self, counter: SimpleCounterInventory) -> None:
        """Merge another currency-separated `SimpleCounterInventory` into `self`."""
        if not counter:
            return
        if not self:
            self.update(counter)
            return
        self_get = self.get
        for key, num in counter.items():
            new_num = num + self_get(key, D_ZERO)
            if new_num == D_ZERO:
                self.pop(key, None)
            else:
                self[key] = new_num

    def __neg__(self) -> SimpleCounterInventory:
        return SimpleCounterInventory({key: -num for key, num in self.items()})

    def __add__(self, other: SimpleCounterInventory) -> SimpleCounterInventory:
        counter = SimpleCounterInventory(self)
        counter.add_inventory(other)
        return counter

    def to_money_dict(self, *, currency: Optional[str] = None) -> Dict[str, str]:
        """Serialize as `{currency: '0.00'}` without mixing currencies."""
        if currency is not None:
            val = self.get(currency)
            return {currency: money_str(val)} if val is not None else {}
        return {ccy: money_str(self[ccy]) for ccy in sorted(self)}


# =============================================================================
# Hierarchical path helpers (from fava/beans/account.py)
# =============================================================================


def parent_path(name: str, sep: str = ":") -> Optional[str]:
    """Return parent path of a colon-delimited hierarchy name, or `None` at top level."""
    parts = name.rsplit(sep, maxsplit=1)
    return parts[0] if len(parts) == 2 else None


def join_category_path(*parts: str, sep: str = ":") -> str:
    """Build an unambiguous colon-delimited category hierarchy path."""
    cleaned = [p.strip().replace(sep, " / ") for p in parts if p and p.strip()]
    return sep.join(cleaned)


def path_tester(
    target: str | Tuple[str, ...],
    *,
    with_children: bool = True,
    sep: str = ":",
) -> Callable[[str], bool]:
    """Return a predicate matching exact hierarchy paths (and optionally children).

    Adapted from Fava `account_tester`: guards against sibling prefix collisions
    (e.g., `"Other"` will never match `"Others"`).
    """
    if isinstance(target, str):
        if with_children:
            as_parent = target + sep

            def is_match(other: str) -> bool:
                return other == target or other.startswith(as_parent)
        else:

            def is_match(other: str) -> bool:
                return other == target
    else:
        exact = frozenset(target)
        if with_children:
            as_parents = tuple(t + sep for t in target)

            def is_match(other: str) -> bool:
                return other in exact or other.startswith(as_parents)
        else:

            def is_match(other: str) -> bool:
                return other in exact

    return is_match


# =============================================================================
# Hierarchical balance tree (from fava/core/tree.py + ChartModule.hierarchy)
# =============================================================================


@dataclass(frozen=True, slots=True)
class SerialisedTreeNode:
    """Serialised hierarchical spending node (adapted from Fava `SerialisedTreeNode`)."""

    name: str
    balance: Dict[str, str]
    balance_children: Dict[str, str]
    children: Tuple[SerialisedTreeNode, ...]
    has_txns: bool

    def to_dict(self) -> Dict[str, Any]:
        return {
            "name": self.name,
            "balance": dict(self.balance),
            "balance_children": dict(self.balance_children),
            "children": [child.to_dict() for child in self.children],
            "has_txns": self.has_txns,
        }


class TreeNode:
    """A node in a hierarchical category/account tree (adapted from Fava `TreeNode`)."""

    __slots__ = ("balance", "balance_children", "children", "has_txns", "name")

    def __init__(self, name: str) -> None:
        self.name: str = name
        self.children: List[TreeNode] = []
        self.balance_children = SimpleCounterInventory()
        self.balance = SimpleCounterInventory()
        self.has_txns: bool = False

    def serialise(self, *, currency: Optional[str] = None) -> SerialisedTreeNode:
        """Recursively serialise node and its children deterministically by name."""
        children = tuple(
            child.serialise(currency=currency)
            for child in sorted(self.children, key=attrgetter("name"))
            if currency is None or currency in child.balance_children or currency in child.balance
        )
        return SerialisedTreeNode(
            name=self.name,
            balance=self.balance.to_money_dict(currency=currency),
            balance_children=self.balance_children.to_money_dict(currency=currency),
            children=children,
            has_txns=self.has_txns,
        )


class Tree(dict[str, TreeNode]):
    """Hierarchical balance tree guaranteeing exact parent-child reconciliation.

    Adapted from Fava `Tree` (`src/fava/core/tree.py`). Every `insert()` updates
    the target node's `balance` and rolls up `balance_children` across all ancestors
    up to root `""`, guaranteeing `root.balance_children == sum(children)` per currency.
    """

    def __init__(
        self,
        leaf_balances: Optional[Mapping[str, SimpleCounterInventory]] = None,
        create_nodes: Optional[Iterable[str]] = None,
    ) -> None:
        super().__init__()
        self.get("", insert=True)
        if create_nodes:
            for name in create_nodes:
                self.get(name, insert=True)
        if leaf_balances:
            for name, balance in sorted(leaf_balances.items()):
                self.insert(name, balance)

    @property
    def paths(self) -> List[str]:
        """Sorted node paths contained in this tree."""
        return sorted(self.keys())

    def ancestors(self, name: str) -> Iterator[TreeNode]:
        """Yield ancestors of `name` from immediate parent up to root `""`."""
        while name:
            name = parent_path(name) or ""
            yield self.get(name)

    def insert(self, name: str, balance: SimpleCounterInventory) -> None:
        """Insert a leaf/branch balance and roll it up through all ancestors."""
        node = self.get(name, insert=True)
        node.balance.add_inventory(balance)
        node.balance_children.add_inventory(balance)
        node.has_txns = True
        for ancestor in self.ancestors(name):
            ancestor.balance_children.add_inventory(balance)

    def get(self, name: str, *, insert: bool = False) -> TreeNode:  # type: ignore[override]
        """Fetch node `name`, optionally creating missing ancestors down from root."""
        try:
            return self[name]
        except KeyError:
            node = TreeNode(name)
            if insert:
                if name:
                    parent = self.get(parent_path(name) or "", insert=True)
                    parent.children.append(node)
                self[name] = node
            return node

    def hierarchy(
        self,
        root_name: str = "",
        *,
        currency: Optional[str] = None,
    ) -> SerialisedTreeNode:
        """Render hierarchical subtree (adapted from Fava `ChartModule.hierarchy`)."""
        return self.get(root_name).serialise(currency=currency)


# =============================================================================
# Binary-search date slicing (from fava/beans/helpers.py)
# =============================================================================


def slice_entry_dates(
    entries: Sequence[_T],
    begin: Optional[dt.date],
    end: Optional[dt.date],
    *,
    key: Callable[[_T], dt.date] = _get_date,
) -> Sequence[_T]:
    """Slice a date-sorted sequence to half-open window `[begin, end)` in O(log N).

    Adapted from Fava `slice_entry_dates` (`src/fava/beans/helpers.py`):
    - `begin`: inclusive start date (`None` = start of sequence).
    - `end`: exclusive end date, i.e. one day beyond `end_inclusive` (`None` = end of sequence).
    """
    if begin is not None and end is not None and begin >= end:
        return entries[0:0]
    index_begin = 0 if begin is None else bisect_left(entries, begin, key=key)
    index_end = len(entries) if end is None else bisect_left(entries, end, key=key)
    if index_begin >= index_end:
        return entries[0:0]
    return entries[index_begin:index_end]


# =============================================================================
# Date ranges & intervals (from fava/util/date.py)
# =============================================================================


class InvalidDateRangeError(ValueError):
    """End date needs to be strictly after begin date."""

    def __init__(self) -> None:
        super().__init__("End date needs to be after begin date.")


class Interval(ABC):
    """Calendar reporting interval (adapted from Fava `Interval`)."""

    key: str

    @abstractmethod
    def get_prev(self, d: dt.date) -> dt.date:
        """Start date of the interval containing `d`."""

    @abstractmethod
    def get_next(self, d: dt.date) -> dt.date:
        """Start date of the next interval after `d`."""

    def number_of_days(self, d: dt.date) -> int:
        start = self.get_prev(d)
        end = self.get_next(start)
        return (end - start).days


class _IntervalYear(Interval):
    key = "year"

    def get_prev(self, d: dt.date) -> dt.date:
        return dt.date(d.year, 1, 1)

    def get_next(self, d: dt.date) -> dt.date:
        try:
            return dt.date(d.year + 1, 1, 1)
        except ValueError:
            return dt.date.max


class _IntervalQuarter(Interval):
    key = "quarter"

    def get_prev(self, d: dt.date) -> dt.date:
        return dt.date(d.year, (d.month - 1) // 3 * 3 + 1, 1)

    def get_next(self, d: dt.date) -> dt.date:
        year_delta, month0 = divmod((d.month - 1) // 3 * 3 + 3, 12)
        try:
            return dt.date(d.year + year_delta, month0 + 1, 1)
        except ValueError:
            return dt.date.max


class _IntervalMonth(Interval):
    key = "month"

    def get_prev(self, d: dt.date) -> dt.date:
        return dt.date(d.year, d.month, 1)

    def get_next(self, d: dt.date) -> dt.date:
        year_delta, month0 = divmod(d.month, 12)
        try:
            return dt.date(d.year + year_delta, month0 + 1, 1)
        except ValueError:
            return dt.date.max


class _IntervalWeek(Interval):
    key = "week"

    def get_prev(self, d: dt.date) -> dt.date:
        return d - timedelta(d.weekday())

    def get_next(self, d: dt.date) -> dt.date:
        try:
            return d + timedelta(7 - d.weekday())
        except OverflowError:
            return dt.date.max

    def number_of_days(self, d: dt.date) -> int:
        return 7


class _IntervalDay(Interval):
    key = "day"

    def get_prev(self, d: dt.date) -> dt.date:
        return d

    def get_next(self, d: dt.date) -> dt.date:
        try:
            return d + ONE_DAY
        except OverflowError:
            return dt.date.max

    def number_of_days(self, d: dt.date) -> int:
        return 1


Year = _IntervalYear()
Quarter = _IntervalQuarter()
Month = _IntervalMonth()
Week = _IntervalWeek()
Day = _IntervalDay()

_INTERVALS: Dict[str, Interval] = {
    "year": Year,
    "yearly": Year,
    "quarter": Quarter,
    "quarterly": Quarter,
    "month": Month,
    "monthly": Month,
    "week": Week,
    "weekly": Week,
    "day": Day,
    "daily": Day,
}


def get_interval(value: str) -> Optional[Interval]:
    """Resolve an interval name/alias (`day`, `week`, `month`, `quarter`, `year`)."""
    return _INTERVALS.get((value or "").strip().lower())


def interval_ends(
    begin: dt.date,
    end: dt.date,
    interval: Interval,
    *,
    complete: bool,
) -> Iterator[dt.date]:
    """Yield consecutive half-open interval boundary dates (from Fava `interval_ends`)."""
    if begin >= end:
        raise InvalidDateRangeError
    current = interval.get_prev(begin) if complete else begin
    while current < end:
        yield current
        nxt = interval.get_next(current)
        if nxt <= current:
            break
        current = nxt
    yield current if complete else end


@dataclass(frozen=True, slots=True)
class DateRange:
    """Half-open `[begin, end)` date interval (adapted from Fava `DateRange`)."""

    begin: dt.date
    end: dt.date

    def __post_init__(self) -> None:
        if self.begin >= self.end:
            raise InvalidDateRangeError

    @property
    def end_inclusive(self) -> dt.date:
        """The inclusive final calendar date of this range."""
        return self.end - ONE_DAY

    def label(self, interval: Interval) -> str:
        """Human-readable deterministic period label for charts & tables."""
        if interval.key == "year":
            return f"{self.begin.year}"
        if interval.key == "quarter":
            q = (self.begin.month - 1) // 3 + 1
            return f"{self.begin.year}-Q{q}"
        if interval.key == "month":
            return f"{self.begin.year}-{self.begin.month:02d}"
        if interval.key == "week":
            iso = self.begin.isocalendar()
            return f"{iso.year}-W{iso.week:02d}"
        return self.begin.isoformat()


def dateranges(
    begin: dt.date,
    end: dt.date,
    interval: Interval,
    *,
    complete: bool,
) -> List[DateRange]:
    """Generate consecutive `DateRange` buckets covering `[begin, end)`."""
    ends = interval_ends(begin, end, interval, complete=complete)
    return [DateRange(b, e) for b, e in pairwise(ends)]


# =============================================================================
# Chart data builders (from fava/core/charts.py)
# =============================================================================


@dataclass(frozen=True, slots=True)
class DatedSpendingEvent:
    """Lightweight date-sorted event used by `compute_interval_totals` and `compute_cumulative_linechart`."""

    date: dt.date
    currency: str
    personal_net: Decimal
    gross_outflow: Decimal
    category_totals: Tuple[Tuple[str, Decimal, Decimal], ...]  # (category_path, net, gross)


@dataclass(frozen=True, slots=True)
class DateAndBalance:
    """Cumulative balance snapshot at a date (adapted from Fava `DateAndBalance`)."""

    date: dt.date
    personal_net: SimpleCounterInventory
    gross_outflow: SimpleCounterInventory


@dataclass(frozen=True, slots=True)
class DateAndIntervalTotals:
    """Interval spending totals & per-category breakdown (adapted from Fava `interval_totals`)."""

    date_range: DateRange
    personal_net: SimpleCounterInventory
    gross_outflow: SimpleCounterInventory
    category_net_totals: Dict[str, SimpleCounterInventory]


def compute_interval_totals(
    events: Sequence[DatedSpendingEvent],
    ranges: Sequence[DateRange],
    *,
    category_filter: Optional[str | Tuple[str, ...]] = None,
    max_intervals: Optional[int] = 100,
) -> Tuple[List[DateAndIntervalTotals], int, bool]:
    """Compute currency-separated interval totals using Fava's `interval_totals()` algorithm.

    Slices `events` per interval with O(log N) `slice_entry_dates()` and accumulates
    strictly currency-isolated `SimpleCounterInventory` totals. Caps chart intervals to
    the latest `max_intervals` (matching Fava's `[-100:]` cap) while reporting total count.
    """
    total_intervals = len(ranges)
    truncated = False
    active_ranges = ranges
    if max_intervals is not None and max_intervals > 0 and total_intervals > max_intervals:
        active_ranges = ranges[-max_intervals:]
        truncated = True

    matches_cat = path_tester(category_filter, with_children=True) if category_filter else None
    out: List[DateAndIntervalTotals] = []

    for dr in active_ranges:
        sliced = slice_entry_dates(events, dr.begin, dr.end)
        net_inv = SimpleCounterInventory()
        gross_inv = SimpleCounterInventory()
        cat_invs: Dict[str, SimpleCounterInventory] = defaultdict(SimpleCounterInventory)

        for ev in sliced:
            ccy = ev.currency
            if matches_cat is None:
                if ev.personal_net != D_ZERO:
                    net_inv.add(ccy, ev.personal_net)
                if ev.gross_outflow != D_ZERO:
                    gross_inv.add(ccy, ev.gross_outflow)
                for cat_path, cat_net, _cat_gross in ev.category_totals:
                    if cat_net != D_ZERO:
                        cat_invs[cat_path].add(ccy, cat_net)
            else:
                for cat_path, cat_net, cat_gross in ev.category_totals:
                    if matches_cat(cat_path):
                        if cat_net != D_ZERO:
                            cat_invs[cat_path].add(ccy, cat_net)
                            net_inv.add(ccy, cat_net)
                        if cat_gross != D_ZERO:
                            gross_inv.add(ccy, cat_gross)

        out.append(
            DateAndIntervalTotals(
                date_range=dr,
                personal_net=net_inv,
                gross_outflow=gross_inv,
                category_net_totals=dict(cat_invs),
            )
        )

    return out, total_intervals, truncated


def compute_cumulative_linechart(
    events: Sequence[DatedSpendingEvent],
) -> List[DateAndBalance]:
    """Compute cumulative date-stepped spending line chart (adapted from Fava `ChartModule.linechart`).

    Yields one point per distinct date on which spending changed, and explicitly emits
    `Decimal('0.00')` whenever a currency transitions to zero (e.g., via a refund) so
    line charts visibly drop back to zero rather than omitting the date.
    """
    def _running_by_date() -> Iterator[Tuple[dt.date, SimpleCounterInventory, SimpleCounterInventory]]:
        last_date: Optional[dt.date] = None
        running_net = SimpleCounterInventory()
        running_gross = SimpleCounterInventory()

        for ev in events:
            if ev.personal_net == D_ZERO and ev.gross_outflow == D_ZERO:
                continue
            new_date = ev.date
            if last_date is not None and new_date > last_date:
                yield last_date, SimpleCounterInventory(running_net), SimpleCounterInventory(running_gross)
            if ev.personal_net != D_ZERO:
                running_net.add(ev.currency, ev.personal_net)
            if ev.gross_outflow != D_ZERO:
                running_gross.add(ev.currency, ev.gross_outflow)
            last_date = new_date

        if last_date is not None:
            yield last_date, SimpleCounterInventory(running_net), SimpleCounterInventory(running_gross)

    # Fava zero-transition tracking: retain explicit 0.00 when a currency drops to zero
    last_net_currencies: Optional[set[str]] = None
    last_gross_currencies: Optional[set[str]] = None
    points: List[DateAndBalance] = []

    for d, net_bal, gross_bal in _running_by_date():
        net_ccys = set(net_bal.keys())
        if last_net_currencies:
            for ccy in last_net_currencies - net_ccys:
                net_bal[ccy] = D_ZERO
        last_net_currencies = net_ccys

        gross_ccys = set(gross_bal.keys())
        if last_gross_currencies:
            for ccy in last_gross_currencies - gross_ccys:
                gross_bal[ccy] = D_ZERO
        last_gross_currencies = gross_ccys

        points.append(DateAndBalance(date=d, personal_net=net_bal, gross_outflow=gross_bal))

    return points
