"""Feature 6 — Financial Anomaly Detection (`anomalies.py`).

Accurate, explainable, low-resource financial anomaly detection — NOT automated fraud
detection. Never mutates, deletes, merges, or restricts canonical accounting records.

Reuses existing Features 1–5 primitives directly (zero new dependencies, exact Decimal):
- Rolling bounded median / MAD / IQR statistics (with honest O(W) list-shift complexity)
- Feature 4 verified product identities & unit-price normalization (`inflation.py`)
- Feature 3 recurring subscription intelligence (`subscriptions.py`)
- Feature 2 verified income-cycle boundaries (`spending.py`) & Feature 5 cycle trimming
- Timezone-verified UTC comparison (`travel.py`) and bounded-memory top-K alert selection
"""

from __future__ import annotations

import bisect
import hashlib
import heapq
import re
from collections import OrderedDict, defaultdict, deque
from dataclasses import dataclass
from datetime import date, datetime, timedelta
from decimal import Decimal, ROUND_HALF_UP
from typing import Any, Deque, Dict, List, Optional, Sequence, Tuple

from ..constants import TRANSFER_TRANSACTION_TYPES
from ..money import money_str, to_decimal
from ..travel import _extract_period_date, _resolve_verified_utc
from .actual_forecast_primitives import select_category_history_cycles
from .budgeting import _extract_tx_category_amounts, _is_explicit_one_time
from .dataset import (
    D_HUNDRED,
    D_ZERO,
    IntelligenceDataset,
    TxEntry,
    classify_tx_spending,
    mad_decimal,
    median_decimal,
    normalize_key,
    percentile_decimal,
    q2,
    safe_div,
)
from .inflation import _build_equivalent_product_map, _extract_item_observation
from .subscriptions import _q2_fast

_D_ONE = Decimal("1")
_D_TWO = Decimal("2")
_D_Q4 = Decimal("0.0001")
_D_25 = Decimal("25")
_D_75 = Decimal("75")
_D_1_5 = Decimal("1.5")
_D_2_5 = Decimal("2.5")
_D_3_5 = Decimal("3.5")
_D_4_0 = Decimal("4.0")
_MAD_SCALE = Decimal("1.4826")
_SECONDS_PER_HOUR = Decimal("3600")

_ROLLING_WINDOW = 512
_FEE_WINDOW = 256
_PRODUCT_WINDOW = 256
_MERCHANT_WINDOW = 128
_MAX_MERCHANT_WINDOWS = 4096  # shortcut: cap active repeat-merchant windows per (ccy, country) at 4096 LRU entries (evictions and returning merchants disclosed in detection_coverage & limitations), raise if single-person repeat merchants exceed 4k
_CACHE_LIMIT = 4096

_DISCLAIMER = (
    "Explainable statistical/rule anomaly for owner review only. "
    "Not a determination of fraud; canonical financial records are unchanged."
)
_SEV_RANK: Dict[str, int] = {"high": 0, "medium": 1, "low": 2}

# Broad categories whose subcategories have structurally incomparable price scales
_HETEROGENEOUS_CATEGORIES = frozenset(
    {
        "Basic Needs", "Housing", "Travel", "Education", "Technology",
        "Transportation", "Health", "Clothing", "Fitness", "Entertainment", "Personal Care",
    }
)
_TRANSIT_SUBCATS = frozenset({"bus", "train", "parking", "public_transport", "metro", "toll", "transit"})
_TRANSIT_RE = re.compile(
    r"\b(?:lrt|mrt|monorail|bus\s*fare|train\s*fare|metro|subway|tram|transit|"
    r"toll|parking|commuter|shuttle)\b",
    re.IGNORECASE,
)
_VENDING_RE = re.compile(r"\b(?:vending|vending\s*machine|kiosk|coin\s*op|laundromat|water\s*dispenser)\b", re.IGNORECASE)

_FEE_PATTERNS: Tuple[Tuple[str, re.Pattern[str]], ...] = (
    ("conversion_fee", re.compile(r"\b(?:conversion|fx|foreign|currency|cross[- ]?border|exchange\s*fee|markup)\b", re.IGNORECASE)),
    ("withdrawal_fee", re.compile(r"\b(?:atm|withdrawal|cash\s*advance|cash\s*out)\b", re.IGNORECASE)),
    ("transfer_fee", re.compile(r"\b(?:transfer|wire|remittance|swift|interbank|sepa|ach|instant\s*transfer)\b", re.IGNORECASE)),
    ("account_fee", re.compile(r"\b(?:maintenance|monthly\s*fee|annual\s*fee|account\s*fee|card\s*fee|fall[- ]?below|dormant|overdraft|statement\s*fee|bank\s*fee)\b", re.IGNORECASE)),
    ("payment_service_fee", re.compile(r"\b(?:payment|processing|merchant\s*fee|surcharge|convenience\s*fee|gateway|service\s*charge|service\s*fee|top[- ]?up\s*fee|reload\s*fee|platform\s*fee)\b", re.IGNORECASE)),
)

_COUNTRY_CURRENCIES: Dict[str, frozenset[str]] = {
    "united states": frozenset({"USD"}), "usa": frozenset({"USD"}),
    "united kingdom": frozenset({"GBP"}), "uk": frozenset({"GBP"}),
    "canada": frozenset({"CAD"}), "australia": frozenset({"AUD"}),
    "new zealand": frozenset({"NZD"}), "switzerland": frozenset({"CHF"}),
    "germany": frozenset({"EUR"}), "france": frozenset({"EUR"}),
    "italy": frozenset({"EUR"}), "spain": frozenset({"EUR"}),
    "netherlands": frozenset({"EUR"}), "ireland": frozenset({"EUR"}),
    "japan": frozenset({"JPY"}), "south korea": frozenset({"KRW"}),
    "china": frozenset({"CNY"}), "hong kong": frozenset({"HKD"}),
    "singapore": frozenset({"SGD"}), "india": frozenset({"INR"}),
    "malaysia": frozenset({"MYR"}), "saudi arabia": frozenset({"SAR"}),
    "pakistan": frozenset({"PKR"}), "united arab emirates": frozenset({"AED"}),
    "uae": frozenset({"AED"}), "qatar": frozenset({"QAR"}),
    "kuwait": frozenset({"KWD"}), "bahrain": frozenset({"BHD"}),
    "oman": frozenset({"OMR"}), "indonesia": frozenset({"IDR"}),
    "thailand": frozenset({"THB"}), "turkey": frozenset({"TRY"}),
}

_REV_LEGIT = frozenset({"confirmed_legitimate", "legitimate", "expected", "accepted", "resolved_legitimate"})
_REV_FP = frozenset({"false_positive", "dismissed", "ignored"})
_REV_ISSUE = frozenset({"confirmed_issue", "confirmed_duplicate", "confirmed_overcharge", "disputed", "action_required"})


def _norm_cached(text: Optional[str], cache: Dict[str, str]) -> str:
    if not text:
        return ""
    hit = cache.get(text)
    if hit is not None:
        return hit
    res = normalize_key(text)
    if len(cache) < _CACHE_LIMIT:
        cache[text] = res
    return res


def _parse_iso_opt(raw: Any) -> Optional[date]:
    if raw is None or isinstance(raw, bool):
        return None
    if isinstance(raw, date) and not isinstance(raw, datetime):
        return raw
    return _extract_period_date(str(raw))


def _parse_money_opt(raw: Any) -> Optional[Decimal]:
    if raw is None or isinstance(raw, bool) or str(raw).strip() == "":
        return None
    try:
        return q2(to_decimal(raw))
    except Exception:
        return None


def _make_alert_id(rule: str, tx_id: str, extra: str = "") -> str:
    return f"ANOM-{hashlib.sha256(f'{rule}|{tx_id}|{extra}'.encode('utf-8')).hexdigest()[:12].upper()}"


class _RollingSortedWindow:
    """Bounded sorted sliding window (W <= maxlen) for exact Decimal robust statistics.

    Measured complexity on bounded Python list (W <= 512):
    - `bisect` lookup: O(log W); list `del`/`insort`: O(W) C memmove (fast for W <= 512)
    - `median()` / `percentile()`: O(1) indexing
    - `mad()`: O(W) two-pointer merge over sorted halves, O(1) extra memory (zero allocation)
    """

    __slots__ = ("maxlen", "ring", "sorted_vals")

    def __init__(self, maxlen: int = _ROLLING_WINDOW) -> None:
        self.maxlen = maxlen
        self.ring: Deque[Tuple[Decimal, date]] = deque()
        self.sorted_vals: List[Decimal] = []

    def __len__(self) -> int:
        return len(self.sorted_vals)

    def add(self, val: Decimal, obs_date: date) -> None:
        if len(self.ring) >= self.maxlen:
            old_val, _ = self.ring.popleft()
            idx = bisect.bisect_left(self.sorted_vals, old_val)
            if idx < len(self.sorted_vals) and self.sorted_vals[idx] == old_val:
                del self.sorted_vals[idx]
        self.ring.append((val, obs_date))
        bisect.insort(self.sorted_vals, val)

    def period_bounds(self) -> Tuple[Optional[str], Optional[str]]:
        return (self.ring[0][1].isoformat(), self.ring[-1][1].isoformat()) if self.ring else (None, None)

    def median(self) -> Decimal:
        s = self.sorted_vals
        n = len(s)
        mid = n // 2
        if n & 1:
            return s[mid]
        return ((s[mid - 1] + s[mid]) / _D_TWO).quantize(_D_Q4, rounding=ROUND_HALF_UP)

    def percentile(self, p: Decimal) -> Decimal:
        s = self.sorted_vals
        n = len(s)
        if n == 1:
            return s[0]
        rank = (p * Decimal(n - 1)) / D_HUNDRED
        lo = int(rank)
        hi = lo + 1 if lo + 1 < n else lo
        if lo == hi:
            return s[lo]
        return (s[lo] + (s[hi] - s[lo]) * (rank - Decimal(lo))).quantize(_D_Q4, rounding=ROUND_HALF_UP)

    def mad(self, med: Optional[Decimal] = None) -> Decimal:
        """Exact MAD in O(W) time and O(1) extra memory directly on sorted_vals."""
        s = self.sorted_vals
        n = len(s)
        if n <= 1:
            return D_ZERO
        m = self.median() if med is None else med
        target_lo, target_hi = (n - 1) // 2, n // 2
        split = bisect.bisect_right(s, m)
        li, ri = split - 1, split
        lo_dev = hi_dev = D_ZERO
        for step in range(target_hi + 1):
            if li >= 0 and ri < n:
                dl, dr = m - s[li], s[ri] - m
                if dl <= dr:
                    cur = dl; li -= 1
                else:
                    cur = dr; ri += 1
            elif li >= 0:
                cur = m - s[li]; li -= 1
            else:
                cur = s[ri] - m; ri += 1
            if step == target_lo:
                lo_dev = cur
            if step == target_hi:
                hi_dev = cur
        return lo_dev if target_lo == target_hi else ((lo_dev + hi_dev) / _D_TWO).quantize(_D_Q4, rounding=ROUND_HALF_UP)


@dataclass(slots=True)
class _ProductPriceState:
    all_win: _RollingSortedWindow
    regular_win: _RollingSortedWindow
    pre_tax_win: _RollingSortedWindow
    pkg_qty_win: _RollingSortedWindow
    tot_qty_win: _RollingSortedWindow
    foreign_win: Optional[_RollingSortedWindow] = None
    foreign_ccy: Optional[str] = None
    promo_count: int = 0
    total_count: int = 0


@dataclass(slots=True)
class _DupCandidate:
    order_dt: datetime
    utc_dt: Optional[datetime]
    entry: TxEntry
    counterparties: Tuple[str, ...]
    item_sig: Tuple[Tuple[str, Decimal], ...]
    is_routine_repeat: bool
    receipt_num: str
    bank_ref: str
    evidence_hashes: Tuple[str, ...]
    refunded_full: bool


@dataclass(slots=True)
class _ReviewInfo:
    alert_id: str
    raw_status: str
    category: str
    is_unresolved: bool
    reviewed_on: Optional[str]
    note: Optional[str]


class _MaxHeapItem:
    """Reverses comparison so Python's min-heap keeps the smallest K sort keys."""

    __slots__ = ("sort_key", "payload")

    def __init__(self, sort_key: Tuple[int, str, int], payload: Dict[str, Any]) -> None:
        self.sort_key = sort_key
        self.payload = payload

    def __lt__(self, other: "_MaxHeapItem") -> bool:
        return self.sort_key > other.sort_key


class _BoundedAlertCollector:
    """Tracks exact summary counts & deduplication in O(max_alerts) payload memory.

    Two-step `accept()` / `store()` keeps payload construction, explanation formatting,
    and `entry.source_ref()` strictly lazy for alerts outside the retained top-K.
    """

    __slots__ = (
        "max_alerts", "review_by_int", "seen_ids", "matched_review_ints",
        "total_alerts", "unresolved_alerts", "by_severity", "by_rule",
        "unresolved_by_severity", "unresolved_by_rule", "by_review_category",
        "by_review_status", "_heap", "_uncapped",
    )

    def __init__(self, max_alerts: Optional[int], review_by_int: Dict[int, _ReviewInfo]) -> None:
        self.max_alerts = max_alerts
        self.review_by_int = review_by_int
        self.seen_ids: set[int] = set()
        self.matched_review_ints: set[int] = set()
        self.total_alerts = 0
        self.unresolved_alerts = 0
        self.by_severity: Dict[str, int] = defaultdict(int)
        self.by_rule: Dict[str, int] = defaultdict(int)
        self.unresolved_by_severity: Dict[str, int] = defaultdict(int)
        self.unresolved_by_rule: Dict[str, int] = defaultdict(int)
        self.by_review_category: Dict[str, int] = {
            "unresolved": 0, "confirmed_legitimate": 0, "false_positive": 0, "confirmed_issue": 0,
        }
        self.by_review_status: Dict[str, int] = defaultdict(int)
        self._heap: List[_MaxHeapItem] = []
        self._uncapped: List[Tuple[Tuple[int, str, int], Dict[str, Any]]] = []

    def accept(
        self,
        *,
        rule: str,
        severity: str,
        tx_id: str,
        local_date_str: str,
        extra_key: str = "",
    ) -> Tuple[Optional[Tuple[str, _ReviewInfo, Tuple[int, str, int]]], Optional[_ReviewInfo]]:
        """Deduplicate and count alert; return `(aid, rev, sort_key)` ONLY if payload must be retained."""
        digest12 = hashlib.sha256(f"{rule}|{tx_id}|{extra_key}".encode("utf-8")).hexdigest()[:12]
        aid_int = int(digest12, 16)
        if aid_int in self.seen_ids:
            return None, None
        self.seen_ids.add(aid_int)

        rev = self.review_by_int.get(aid_int) if self.review_by_int else None
        if rev is not None:
            self.matched_review_ints.add(aid_int)
            rev_status, rev_cat, is_unres = rev.raw_status, rev.category, rev.is_unresolved
        else:
            rev_status, rev_cat, is_unres = "pending_review", "unresolved", True

        self.total_alerts += 1
        self.by_severity[severity] += 1
        self.by_rule[rule] += 1
        self.by_review_category[rev_cat] = self.by_review_category.get(rev_cat, 0) + 1
        self.by_review_status[rev_status] += 1
        if is_unres:
            self.unresolved_alerts += 1
            self.unresolved_by_severity[severity] += 1
            self.unresolved_by_rule[rule] += 1

        cap = self.max_alerts
        if cap == 0:
            return None, rev

        # Fixed-width 12-hex uppercase IDs sort identically to their 48-bit unsigned integer values.
        sort_key = (_SEV_RANK.get(severity, 9), local_date_str, aid_int)
        if cap is not None and len(self._heap) >= cap and not (sort_key < self._heap[0].sort_key):
            return None, rev

        aid = f"ANOM-{digest12.upper()}"
        eff_rev = rev if rev is not None else _ReviewInfo(aid, "pending_review", "unresolved", True, None, None)
        return (aid, eff_rev, sort_key), rev

    def store(self, sort_key: Tuple[int, str, int], payload: Dict[str, Any]) -> None:
        cap = self.max_alerts
        if cap is None:
            self._uncapped.append((sort_key, payload))
        elif len(self._heap) < cap:
            heapq.heappush(self._heap, _MaxHeapItem(sort_key, payload))
        else:
            heapq.heapreplace(self._heap, _MaxHeapItem(sort_key, payload))

    def finalize(self) -> List[Dict[str, Any]]:
        if self.max_alerts == 0:
            return []
        if self.max_alerts is None:
            self._uncapped.sort(key=lambda item: item[0])
            return [p for _, p in self._uncapped]
        return [item.payload for item in sorted(self._heap, key=lambda item: item.sort_key)]


def _build_alert(
    *,
    aid: str,
    rev: _ReviewInfo,
    rule: str,
    severity: str,
    entry: Optional[TxEntry],
    tx_id: str,
    ccy: str,
    amount: Decimal,
    local_date_str: str,
    explanation: str,
    metrics: Dict[str, Any],
    supporting_refs: Optional[List[Dict[str, Any]]] = None,
    aggregate_ref: Optional[Dict[str, Any]] = None,
    extra_fields: Optional[Dict[str, Any]] = None,
) -> Dict[str, Any]:
    ev_ref = entry.source_ref() if entry is not None else None
    # Keep supporting_evidence_refs strictly for additional linked refs (never duplicating evidence_ref)
    refs = list(supporting_refs) if supporting_refs is not None else []
    out: Dict[str, Any] = {
        "alert_id": aid, "rule": rule, "severity": severity, "transaction_id": tx_id,
        "aggregate_ref": aggregate_ref,
        "account_id": entry.account.account_id if entry is not None else None,
        "account_display": entry.account.display_name if entry is not None else None,
        "currency": ccy, "amount": money_str(amount), "local_date": local_date_str,
        "explanation": explanation, "metrics": metrics, "evidence_ref": ev_ref,
        "supporting_evidence_refs": refs, "is_fraud_determination": False, "disclaimer": _DISCLAIMER,
        "review_status": rev.raw_status, "review_category": rev.category, "is_unresolved": rev.is_unresolved,
        "reviewed_on": rev.reviewed_on, "review_note": rev.note,
    }
    if extra_fields:
        out.update(extra_fields)
    return out


def _normalize_review_map(raw_reviews: Any, effective_as_of: date, warnings: List[str]) -> Tuple[Dict[int, _ReviewInfo], int, int]:
    """Parse owner review outcomes strictly enforcing `reviewed_on <= effective_as_of`."""
    if not isinstance(raw_reviews, dict):
        return {}, 0, 0
    by_int: Dict[int, _ReviewInfo] = {}
    future_excluded = total_valid = 0
    for raw_aid, raw_val in raw_reviews.items():
        aid = str(raw_aid or "").strip().upper()
        if not aid.startswith("ANOM-") or len(aid) != 17:
            continue
        try:
            aid_int = int(aid[5:], 16)
        except ValueError:
            continue
        reviewed_on_str = note = None
        if isinstance(raw_val, str):
            raw_status = raw_val.strip().lower() or "pending_review"
        elif isinstance(raw_val, dict):
            raw_status = str(raw_val.get("status") or "pending_review").strip().lower() or "pending_review"
            raw_d = raw_val.get("reviewed_on") or raw_val.get("updated_on") or raw_val.get("date")
            if raw_d not in (None, ""):
                pd = _parse_iso_opt(raw_d)
                if pd is None:
                    warnings.append(f"Ignored invalid reviewed_on date {raw_d!r} on review {aid}; kept review without date.")
                elif pd > effective_as_of:
                    future_excluded += 1
                    continue
                else:
                    reviewed_on_str = pd.isoformat()
            raw_note = raw_val.get("note") or raw_val.get("reason")
            note = str(raw_note).strip() if raw_note not in (None, "") else None
        else:
            continue
        if raw_status in _REV_LEGIT:
            cat, is_unres = "confirmed_legitimate", False
        elif raw_status in _REV_FP:
            cat, is_unres = "false_positive", False
        elif raw_status in _REV_ISSUE:
            cat, is_unres = "confirmed_issue", False
        else:
            cat, is_unres = "unresolved", True
        by_int[aid_int] = _ReviewInfo(aid, raw_status, cat, is_unres, reviewed_on_str, note)
        total_valid += 1
    return by_int, future_excluded, total_valid


def _classify_fee_type(tx: Any) -> Tuple[str, bool]:
    sub = (tx.primary_subcategory or "").strip()
    sub_lo = sub.lower()
    if sub_lo == "conversion fees":
        return "conversion_fee", True
    blob = " ".join(
        [sub, tx.title or "", tx.summary_description or ""]
        + [f"{it.subcategory or ''} {it.description or ''}" for it in tx.items]
    )
    for fee_kind, pat in _FEE_PATTERNS:
        if pat.search(blob):
            return fee_kind, True
    if sub_lo == "bank fees":
        return "account_fee", True
    return "unknown_fee_basis", False


def _is_routine_repeat(tx: Any, norm_cache: Dict[str, str], routine_cache: Dict[Tuple[str, str, str, str], bool]) -> bool:
    ck = (tx.primary_category or "", tx.primary_subcategory or "", tx.merchant or "", tx.title or "")
    hit = routine_cache.get(ck)
    if hit is not None and len(tx.items) <= 1:
        return hit
    cat_lo = ck[0].strip().lower()
    res = False
    if cat_lo == "transportation" and _norm_cached(ck[1], norm_cache) in _TRANSIT_SUBCATS:
        res = True
    else:
        blob = f"{ck[2]} {ck[3]} {tx.summary_description or ''}" + (
            " " + " ".join(f"{it.subcategory or ''} {it.description or ''}" for it in tx.items) if tx.items else ""
        )
        res = bool((cat_lo == "transportation" and _TRANSIT_RE.search(blob)) or _VENDING_RE.search(blob))
    if len(tx.items) <= 1 and len(routine_cache) < _CACHE_LIMIT:
        routine_cache[ck] = res
    return res


def _tx_verified_utc(tx: Any) -> Optional[datetime]:
    if not (tx.local_timezone or tx.utc_offset or tx.bank_timestamp):
        return None
    utc_dt = _resolve_verified_utc(
        local_date_val=tx.local_date, local_time_val=tx.local_time,
        local_timezone=tx.local_timezone, utc_offset=tx.utc_offset,
    )
    return utc_dt if utc_dt is not None else (_resolve_verified_utc(utc_timestamp=tx.bank_timestamp) if tx.bank_timestamp else None)


def _extract_travel_periods(dataset: IntelligenceDataset, effective_as_of: date) -> List[Tuple[str, date, date, Optional[date]]]:
    periods: List[Tuple[str, date, date, Optional[date]]] = []
    tl = dataset.travel_timeline if isinstance(dataset.travel_timeline, dict) else {}
    raw_lps = tl.get("LocationPeriods")
    for p in (raw_lps if isinstance(raw_lps, list) else ()):
        if not isinstance(p, dict) or str(p.get("Status") or "").strip().lower() == "transit":
            continue
        ctry = str(p.get("Country") or "").strip().lower()
        ds = _parse_iso_opt(p.get("From") or p.get("FromUTC"))
        de = _parse_iso_opt(p.get("Until") or p.get("UntilUTC"))
        if ctry and ds is not None and ds <= effective_as_of:
            eff_end = min(de, effective_as_of) if de is not None else effective_as_of
            if eff_end >= ds:
                periods.append((ctry, ds, eff_end, ds))
    raw_trips = dataset.config.get("travel_trips") if isinstance(dataset.config, dict) else None
    for cfg_t in (raw_trips if isinstance(raw_trips, list) else ()):
        if not isinstance(cfg_t, dict):
            continue
        conf_d = _parse_iso_opt(cfg_t.get("confirmed_on") or cfg_t.get("added_date"))
        if conf_d is not None and conf_d > effective_as_of:
            continue
        ctry = str(cfg_t.get("country") or "").strip().lower()
        ds = _parse_iso_opt(cfg_t.get("start_date"))
        de = _parse_iso_opt(cfg_t.get("end_date"))
        if ctry and ds is not None and ds <= effective_as_of:
            eff_end = min(de, effective_as_of) if de is not None else effective_as_of
            if eff_end >= ds:
                periods.append((ctry, ds, eff_end, conf_d or ds))
    return periods


def _parse_context_configs(
    cfg: Dict[str, Any], effective_as_of: date
) -> Tuple[List[Dict[str, Any]], List[Dict[str, Any]], Dict[str, Dict[str, Any]], Dict[str, Dict[str, Any]]]:
    if not isinstance(cfg, dict):
        return [], [], {}, {}
    planned: List[Dict[str, Any]] = []
    for key_p in ("future_commitments", "planned_expenditures"):
        src = cfg.get(key_p)
        for it in (src if isinstance(src, list) else ()):
            if not isinstance(it, dict):
                continue
            conf_d = _parse_iso_opt(it.get("confirmed_on") or it.get("added_date"))
            if conf_d is not None and conf_d > effective_as_of:
                continue
            amt = _parse_money_opt(it.get("amount"))
            ccy = str(it.get("currency") or "").strip().upper()
            paid_id = str(it.get("paid_transaction_id") or "").strip() or None
            if paid_id or (ccy and amt is not None and amt > D_ZERO):
                planned.append({
                    "currency": ccy, "category": str(it.get("category") or "").strip(),
                    "subcategory": str(it.get("subcategory") or "").strip(), "amount": amt,
                    "expected_date": _parse_iso_opt(it.get("expected_date") or it.get("date")),
                    "paid_transaction_id": paid_id, "confirmed_on": conf_d,
                    "name": str(it.get("name") or "Planned expenditure").strip(),
                })

    regimes: List[Dict[str, Any]] = []
    raw_reg = cfg.get("spending_regime_changes")
    for rc in (raw_reg if isinstance(raw_reg, list) else ()):
        if not isinstance(rc, dict):
            continue
        conf_d = _parse_iso_opt(rc.get("confirmed_on") or rc.get("added_date"))
        eff_d = _parse_iso_opt(rc.get("effective_date") or rc.get("start_date"))
        if eff_d is None or eff_d > effective_as_of or (conf_d is not None and conf_d > effective_as_of):
            continue
        regimes.append({
            "currency": str(rc.get("currency") or "").strip().upper() or None,
            "country": str(rc.get("country") or "").strip().lower() or None,
            "category": str(rc.get("category") or "").strip(),
            "subcategory": str(rc.get("subcategory") or "").strip() or None,
            "effective_date": eff_d, "confirmed_on": conf_d,
            "expected_amount": _parse_money_opt(rc.get("expected_amount")),
            "reason": str(rc.get("reason") or "Documented change in spending behaviour").strip(),
        })

    purpose_rules: Dict[str, Dict[str, Any]] = {}
    if isinstance(cfg.get("account_purpose_rules"), dict):
        for aid, rule in cfg["account_purpose_rules"].items():
            if not isinstance(rule, dict):
                continue
            conf_d = _parse_iso_opt(rule.get("confirmed_on") or rule.get("effective_date"))
            if conf_d is not None and conf_d > effective_as_of:
                continue
            purpose_rules[str(aid).strip()] = {
                "allowed_categories": {str(c).strip() for c in (rule.get("allowed_categories") or ()) if str(c).strip()},
                "allowed_foreign_currencies": {str(c).strip().upper() for c in (rule.get("allowed_foreign_currencies") or ()) if str(c).strip()},
                "is_travel_or_multicurrency": bool(rule.get("is_travel_or_multicurrency", False)),
                "confirmed_on": conf_d,
            }

    fee_rules: Dict[str, Dict[str, Any]] = {}
    if isinstance(cfg.get("account_fee_expectations"), dict):
        for aid, rule in cfg["account_fee_expectations"].items():
            if not isinstance(rule, dict):
                continue
            conf_d = _parse_iso_opt(rule.get("confirmed_on") or rule.get("effective_date"))
            if conf_d is not None and conf_d > effective_as_of:
                continue
            by_ft = {
                str(k).strip().lower(): mv
                for k, v in (rule.get("expected_max_by_fee_type") or {}).items()
                if (mv := _parse_money_opt(v)) is not None and mv >= D_ZERO
            }
            fee_rules[str(aid).strip()] = {
                "fee_free": bool(rule.get("fee_free", False)),
                "unexpected_fee_types": {str(x).strip().lower() for x in (rule.get("unexpected_fee_types") or ()) if str(x).strip()},
                "expected_max_fee": _parse_money_opt(rule.get("expected_max_fee")),
                "expected_max_by_fee_type": by_ft, "confirmed_on": conf_d,
            }
    return planned, regimes, purpose_rules, fee_rules


def _matches_planned_or_regime(
    tx: Any,
    net_amt: Decimal,
    planned: Sequence[Dict[str, Any]],
    regimes: Sequence[Dict[str, Any]],
    point_in_time: bool,
    consumed_planned: set[int],
) -> Optional[str]:
    if _is_explicit_one_time(tx):
        return "explicit_one_time_transaction"
    mp = tx.metadata_provenance
    if mp and (mp.get("planned_expenditure") is True or mp.get("expected_exceptional") is True):
        return "explicit_planned_or_exceptional_purchase"
    if not planned and not regimes:
        return None
    ccy, cat, sub, ctry_lo, tx_d = tx.currency.upper(), tx.primary_category, tx.primary_subcategory, (tx.country or "").strip().lower(), tx.local_date
    for idx, p in enumerate(planned):
        if idx in consumed_planned or (point_in_time and p["confirmed_on"] is not None and p["confirmed_on"] > tx_d):
            continue
        if p["paid_transaction_id"] and p["paid_transaction_id"] == tx.transaction_id:
            consumed_planned.add(idx)
            return f"planned_expenditure:{p['name']}"
    for idx, p in enumerate(planned):
        if idx in consumed_planned or p["paid_transaction_id"] or (point_in_time and p["confirmed_on"] is not None and p["confirmed_on"] > tx_d):
            continue
        if p["currency"] == ccy and p["amount"] is not None:
            if (p["category"] and p["category"] != cat) or (p["subcategory"] and p["subcategory"] != sub):
                continue
            if p["expected_date"] is not None and abs((tx_d - p["expected_date"]).days) > 7:
                continue
            if _q2_fast(p["amount"] * Decimal("0.90")) <= net_amt <= _q2_fast(p["amount"] * Decimal("1.10")):
                consumed_planned.add(idx)
                return f"planned_expenditure:{p['name']}"
    for r in regimes:
        if tx_d < r["effective_date"] or (point_in_time and r["confirmed_on"] is not None and r["confirmed_on"] > tx_d):
            continue
        if (r["currency"] and r["currency"] != ccy) or (r["country"] and r["country"] != ctry_lo):
            continue
        if (r["category"] and r["category"] != cat) or (r["subcategory"] and r["subcategory"] != sub):
            continue
        if r["expected_amount"] is None or net_amt <= _q2_fast(r["expected_amount"] * _D_1_5):
            return f"documented_spending_regime_change:{r['reason']}"
    return None


def _active_regime_start(
    regimes: Sequence[Dict[str, Any]], ccy: str, ctry_lo: str, cat: str, sub: str, tx_date: date, point_in_time: bool
) -> Optional[date]:
    if not regimes:
        return None
    latest: Optional[date] = None
    for r in regimes:
        if tx_date < r["effective_date"] or (point_in_time and r["confirmed_on"] is not None and r["confirmed_on"] > tx_date):
            continue
        if (r["currency"] and r["currency"] != ccy) or (r["country"] and r["country"] != ctry_lo):
            continue
        if (r["category"] and r["category"] != cat) or (r["subcategory"] and r["subcategory"] != sub):
            continue
        if latest is None or r["effective_date"] > latest:
            latest = r["effective_date"]
    return latest


def _validate_and_load_subscriptions(
    work_ds: IntelligenceDataset,
    *,
    subscription_report: Optional[Dict[str, Any]],
    currency: Optional[str],
    account_id: Optional[str],
    effective_as_of: date,
    warnings: List[str],
) -> Dict[str, Any]:
    from .subscriptions import analyze_subscriptions

    if subscription_report is None:
        return analyze_subscriptions(work_ds, currency=currency, account_id=account_id, as_of_date=effective_as_of)

    sub_feat = subscription_report.get("feature")
    sub_date = _parse_iso_opt(subscription_report.get("as_of_date"))
    reason: Optional[str] = None
    if sub_feat is not None and sub_feat != "subscription_intelligence":
        reason = f"unexpected feature={sub_feat!r}"
    elif sub_date is None:
        reason = "missing or invalid as_of_date"
    elif sub_date != effective_as_of:
        reason = f"as_of_date={sub_date.isoformat()} does not match cutoff {effective_as_of.isoformat()}"

    if reason is None:
        ccys_map = subscription_report.get("currencies") or {}
        if currency is not None and any(c.upper() != currency.strip().upper() for c in ccys_map):
            reason = f"contains currencies outside currency={currency}"
        if reason is None and account_id is not None:
            for cdata in ccys_map.values():
                for s in cdata.get("subscriptions") or ():
                    all_aids = s.get("all_account_ids") or ([s.get("account_id")] if s.get("account_id") else [])
                    if any(aid and aid != account_id for aid in all_aids):
                        reason = f"contains subscriptions outside account_id={account_id}"
                        break
                if reason:
                    break

    if reason is not None:
        warnings.append(f"Ignored caller-supplied subscription_report ({reason}); recomputed strictly for anomaly scope.")
        return analyze_subscriptions(work_ds, currency=currency, account_id=account_id, as_of_date=effective_as_of)
    return subscription_report


def _validate_inflation_context(
    inflation_report: Optional[Dict[str, Any]], effective_as_of: date, warnings: List[str]
) -> Dict[Tuple[str, str], Decimal]:
    if not isinstance(inflation_report, dict):
        return {}
    if inflation_report.get("feature") not in (None, "personal_inflation"):
        warnings.append("Ignored caller-supplied inflation_report with unexpected feature.")
        return {}
    inf_d = _parse_iso_opt(inflation_report.get("effective_comparison_cutoff") or inflation_report.get("as_of_date"))
    if inf_d is None or inf_d > effective_as_of:
        warnings.append("Ignored caller-supplied inflation_report with missing or post-cutoff date to prevent leakage.")
        return {}
    rates: Dict[Tuple[str, str], List[Decimal]] = defaultdict(list)
    for mkt in (inflation_report.get("markets") or {}).values():
        if not isinstance(mkt, dict) or (mkt.get("coverage") or {}).get("status") == "insufficient_data":
            continue
        ccy = str(mkt.get("currency") or "").strip().upper()
        for crow in mkt.get("by_category") or ():
            if not isinstance(crow, dict) or crow.get("inflation_pct") is None:
                continue
            cat = str(crow.get("category") or "").strip()
            cov_p = _parse_money_opt(crow.get("category_spend_coverage_pct")) or D_ZERO
            if ccy and cat and cov_p >= Decimal("50"):
                val = _parse_money_opt(crow.get("inflation_pct"))
                if val is not None:
                    rates[(ccy, cat)].append(val)
    return {k: (median_decimal(v) or D_ZERO) for k, v in rates.items() if v}


def _evaluate_subscription_anomalies(
    *,
    subs_data: Dict[str, Any],
    entry_by_tx_id: Dict[str, TxEntry],
    collector: _BoundedAlertCollector,
    effective_as_of: date,
    country_filter_lo: Optional[str],
    refunded_tx_ids: set[str],
    sub_dup_pairs: set[Tuple[str, str]],
) -> None:
    """Reuse Feature 3 alerts with verified price-hike attribution and zero indistinguishable duplicates."""
    for ccy, sdata in sorted((subs_data.get("currencies") or {}).items()):
        for uc in sdata.get("unexpected_charges") or ():
            tid, ptid = str(uc["transaction_id"]), str(uc.get("prior_transaction_id") or "")
            ent = entry_by_tx_id.get(tid)
            if country_filter_lo and (ent is None or (ent.tx.country or "").strip().lower() != country_filter_lo):
                continue
            if ptid:
                sub_dup_pairs.add((tid, ptid))
                sub_dup_pairs.add((ptid, tid))
            sev = "low" if tid in refunded_tx_ids else "high"
            chg_dt = str(uc["charge_date"])
            slot, _ = collector.accept(
                rule="unexpected_recurring_charge", severity=sev, tx_id=tid,
                local_date_str=chg_dt, extra_key=str(uc.get("service_key") or ""),
            )
            if slot is not None:
                aid, rev, sk = slot
                prior_ent = entry_by_tx_id.get(ptid) if ptid else None
                prior_ref = uc.get("prior_source_ref") or (prior_ent.source_ref() if prior_ent else None)
                refs = [r for r in ([uc.get("source_ref")] if ent is None else []) + [prior_ref] if r]
                cls = str(uc.get("charge_classification") or "unexpected_off_cadence_charge")
                lbl = "Duplicate-looking subscription charge" if cls == "potential_duplicate_payment" else "Unexpected early recurring charge"
                collector.store(sk, _build_alert(
                    aid=aid, rev=rev, rule="unexpected_recurring_charge", severity=sev, entry=ent,
                    tx_id=tid, ccy=ccy, amount=q2(uc["amount"]), local_date_str=chg_dt,
                    explanation=f"{lbl} for '{uc['service']}': {uc['reason']}" + (" (Offsetting refund recorded.)" if tid in refunded_tx_ids else ""),
                    metrics={**uc, "offsetting_refund_recorded": tid in refunded_tx_ids}, supporting_refs=refs,
                ))

        for pc in sdata.get("price_changes") or ():
            tid = str(pc["latest_tx_id"])
            ent = entry_by_tx_id.get(tid)
            if country_filter_lo and (ent is None or (ent.tx.country or "").strip().lower() != country_filter_lo):
                continue
            attr, direction, chg_dt, skey = str(pc.get("attribution") or "unknown"), str(pc.get("direction") or "increase"), str(pc["latest_date"]), str(pc.get("service_key") or "")
            if attr == "billing_frequency_change":
                slot, _ = collector.accept(rule="subscription_billing_frequency_change", severity="medium", tx_id=tid, local_date_str=chg_dt, extra_key=skey)
                if slot is not None:
                    aid, rev, sk = slot
                    nm = pc.get("normalized_monthly_change")
                    mo_note = f" Normalized monthly equivalent: {nm['previous_monthly_equivalent']} -> {nm['latest_monthly_equivalent']} {ccy}." if isinstance(nm, dict) else ""
                    collector.store(sk, _build_alert(
                        aid=aid, rev=rev, rule="subscription_billing_frequency_change", severity="medium", entry=ent,
                        tx_id=tid, ccy=ccy, amount=q2(pc["latest_amount"]), local_date_str=chg_dt,
                        explanation=f"Subscription '{pc['service']}' billing frequency changed ({pc['previous_amount']} -> {pc['latest_amount']} {ccy}; not like-for-like).{mo_note}",
                        metrics={**pc, "change_classification": "billing_frequency_change"},
                        supporting_refs=[r for r in (([pc.get("latest_source_ref")] if ent is None else []) + [pc.get("previous_source_ref")]) if r],
                    ))
                continue

            chg_pct = _parse_money_opt(pc.get("change_pct"))
            if attr in ("merchant_price_change", "merchant_price_and_fx_change"):
                cls = "verified_price_increase" if direction == "increase" else "verified_price_decrease"
                sev = ("high" if (chg_pct is not None and chg_pct >= Decimal("30")) else "medium") if direction == "increase" else "low"
            elif attr in ("exchange_rate_effect", "tax_change", "fee_change", "tax_and_fee_change", "promotional_pricing_ended", "trial_to_paid", "plan_change", "refund_or_adjustment"):
                cls, sev = attr, "low"
            else:
                cls, sev = "unattributed_cost_change", ("medium" if direction == "increase" else "low")

            slot, _ = collector.accept(rule="subscription_cost_change", severity=sev, tx_id=tid, local_date_str=chg_dt, extra_key=skey)
            if slot is not None:
                aid, rev, sk = slot
                collector.store(sk, _build_alert(
                    aid=aid, rev=rev, rule="subscription_cost_change", severity=sev, entry=ent,
                    tx_id=tid, ccy=ccy, amount=q2(pc["latest_amount"]), local_date_str=chg_dt,
                    explanation=f"Subscription '{pc['service']}' changed from {pc['previous_amount']} to {pc['latest_amount']} {ccy} ({pc['change_pct']}%, classification: {cls}; {pc.get('attribution_reason') or attr}).",
                    metrics={**pc, "change_classification": cls},
                    supporting_refs=[r for r in (([pc.get("latest_source_ref")] if ent is None else []) + [pc.get("previous_source_ref")]) if r],
                ))

        for mr in sdata.get("missing_expected_renewals") or ():
            skey = str(mr.get("service_key") or "")
            ref = mr.get("latest_source_ref")
            if country_filter_lo and (not isinstance(ref, dict) or str(ref.get("country") or "").strip().lower() != country_filter_lo):
                continue
            exp_dt = str(mr.get("expected_next_renewal_date") or effective_as_of.isoformat())
            slot, _ = collector.accept(rule="missing_expected_subscription_renewal", severity="medium", tx_id=f"SUB-MISSING-{skey}", local_date_str=exp_dt, extra_key=f"{ccy}:{exp_dt}")
            if slot is not None:
                aid, rev, sk = slot
                collector.store(sk, _build_alert(
                    aid=aid, rev=rev, rule="missing_expected_subscription_renewal", severity="medium", entry=None,
                    tx_id=f"SUB-MISSING-{skey}", ccy=ccy, amount=_parse_money_opt(mr.get("last_amount")) or D_ZERO,
                    local_date_str=exp_dt,
                    explanation=f"Expected renewal for '{mr['service']}' on {exp_dt} not observed ({mr.get('days_past_expected')} day(s) past expected; last charge {mr.get('last_amount')} {ccy} on {mr.get('last_charge_date')}). Overdue renewal does not prove cancellation.",
                    metrics=dict(mr), supporting_refs=[ref] if isinstance(ref, dict) else [],
                    aggregate_ref={"kind": "subscription", "service_key": skey, "service": mr.get("service"), "currency": ccy},
                ))

        for sc in sdata.get("shared_contribution_changes") or ():
            tid = str(sc["latest_tx_id"])
            ent = entry_by_tx_id.get(tid)
            if country_filter_lo and (ent is None or (ent.tx.country or "").strip().lower() != country_filter_lo):
                continue
            sev = "medium" if (_parse_money_opt(sc.get("personal_change_amount")) or D_ZERO) > D_ZERO else "low"
            chg_dt = str(sc["latest_date"])
            slot, _ = collector.accept(rule="subscription_shared_contribution_change", severity=sev, tx_id=tid, local_date_str=chg_dt, extra_key=str(sc.get("service_key") or ""))
            if slot is not None:
                aid, rev, sk = slot
                collector.store(sk, _build_alert(
                    aid=aid, rev=rev, rule="subscription_shared_contribution_change", severity=sev, entry=ent,
                    tx_id=tid, ccy=ccy, amount=q2(sc["latest_personal_amount"]), local_date_str=chg_dt,
                    explanation=f"Shared subscription '{sc['service']}' personal cost changed from {sc['previous_personal_amount']} to {sc['latest_personal_amount']} {ccy} (participants: {sc.get('previous_participants')} -> {sc.get('latest_participants')}).",
                    metrics=dict(sc), supporting_refs=[sc["latest_source_ref"]] if (ent is None and sc.get("latest_source_ref")) else [],
                ))

        for sub_rec in sdata.get("subscriptions") or ():
            if sub_rec.get("status") != "cancelled_confirmed" or not sub_rec.get("cancelled_on"):
                continue
            cancel_d = _parse_iso_opt(sub_rec.get("cancelled_on"))
            if cancel_d is None or cancel_d > effective_as_of:
                continue
            skey, svc = str(sub_rec.get("service_key") or ""), str(sub_rec.get("service") or sub_rec.get("service_key") or "")
            for tid_raw in sub_rec.get("transaction_ids") or ():
                tid = str(tid_raw)
                ent = entry_by_tx_id.get(tid)
                if ent is None or ent.tx.local_date <= cancel_d:
                    continue
                if country_filter_lo and (ent.tx.country or "").strip().lower() != country_filter_lo:
                    continue
                sev = "low" if tid in refunded_tx_ids else "high"
                slot, _ = collector.accept(rule="subscription_charge_after_cancellation", severity=sev, tx_id=tid, local_date_str=ent.tx.local_date.isoformat(), extra_key=skey)
                if slot is not None:
                    aid, rev, sk = slot
                    amt_d = _q2_fast(ent.tx.verified_total)
                    da = (ent.tx.local_date - cancel_d).days
                    collector.store(sk, _build_alert(
                        aid=aid, rev=rev, rule="subscription_charge_after_cancellation", severity=sev, entry=ent,
                        tx_id=tid, ccy=ccy, amount=amt_d, local_date_str=ent.tx.local_date.isoformat(),
                        explanation=f"Charge of {money_str(amt_d)} {ccy} for '{svc}' occurred {da} day(s) after owner-confirmed cancellation date {cancel_d.isoformat()}." + (" (Offsetting refund recorded.)" if tid in refunded_tx_ids else ""),
                        metrics={"service": svc, "service_key": skey, "cancelled_on": cancel_d.isoformat(), "days_after_cancellation": da, "offsetting_refund_recorded": tid in refunded_tx_ids},
                    ))


def _check_comparable_product_prices(
    *,
    e: TxEntry,
    net_amt: Decimal,
    gross_amt: Decimal,
    refunded_amt: Decimal,
    ccy: str,
    ctry_lo: str,
    point_in_time: bool,
    equivalent_map: Dict[str, str],
    product_states: Dict[Tuple[str, str, str, str, str, str], _ProductPriceState],
    item_caches: Tuple[Dict[Any, Any], Dict[Any, Any], Dict[Any, Any]],
    norm_cache: Dict[str, str],
    collector: _BoundedAlertCollector,
) -> Tuple[bool, bool]:
    """Detect comparable product unit-price anomalies reusing Feature 4 verified identities & units."""
    tx = e.tx
    if not tx.items or (not point_in_time and refunded_amt > D_ZERO):
        return False, False
    non_shared = [it for it in tx.items if (it.category or "").strip() != "Shared Payments"]
    if not non_shared:
        return False, False

    share_ratio = safe_div(net_amt, gross_amt, scale="0.000001") if (gross_amt > D_ZERO and net_amt < gross_amt) else _D_ONE
    if share_ratio is None or share_ratio <= D_ZERO:
        share_ratio = _D_ONE
    tx_disc_share = (
        safe_div(_q2_fast(tx.receipt_discount_total), Decimal(len(non_shared)), scale="0.01")
        if tx.receipt_discount_total > D_ZERO else D_ZERO
    ) or D_ZERO

    flagged = False
    verified_normal_items = 0
    larger_qty_normal_price = False
    for it in non_shared:
        if it.product_key is None and it.barcode is None and it.brand is None and it.unit_quantity is None and it.unit_of_measure is None and it.size is None:
            continue
        obs = _extract_item_observation(
            e, it, share_ratio, equivalent_map=equivalent_map,
            refund_adjusted=refunded_amt > D_ZERO, tx_discount_share=tx_disc_share, _caches=item_caches,
        )
        if (
            obs.unit_price_exact is None or obs.unit_price_exact <= D_ZERO
            or obs.dimension is None or obs.base_unit is None
            or obs.identity_confidence not in ("verified_exact", "strongly_supported_inferred", "owner_confirmed_equivalent")
        ):
            continue
        match_key = obs.group_key if (obs.identity_confidence == "owner_confirmed_equivalent" and obs.group_key) else obs.product_key
        if not match_key:
            continue
        if obs.identity_confidence == "strongly_supported_inferred":
            match_key = f"{_norm_cached(obs.brand, norm_cache)}::{match_key}"
        pkey = (obs.currency, ctry_lo, match_key, obs.dimension, obs.base_unit, _norm_cached(obs.variant, norm_cache))
        pstate = product_states.get(pkey)
        if pstate is None:
            pstate = _ProductPriceState(
                _RollingSortedWindow(_PRODUCT_WINDOW), _RollingSortedWindow(_PRODUCT_WINDOW),
                _RollingSortedWindow(128), _RollingSortedWindow(128), _RollingSortedWindow(128),
            )
            product_states[pkey] = pstate

        cur_u = obs.unit_price_exact
        use_reg = not obs.is_promotional and len(pstate.regular_win) >= 3
        hist_win = pstate.regular_win if use_reg else pstate.all_win
        promo_only = not obs.is_promotional and len(pstate.regular_win) < 3 and pstate.total_count >= 3 and pstate.promo_count * 2 >= pstate.total_count

        item_flagged = False
        if len(hist_win) >= 3 and not promo_only:
            p_med = hist_win.median()
            p_q3 = hist_win.percentile(_D_75)
            if p_med > D_ZERO and cur_u > p_q3 and cur_u > p_med * Decimal("1.45"):
                p_q1, p_mad = hist_win.percentile(_D_25), hist_win.mad(p_med)
                p_thresh = max(p_q3 + _D_1_5 * (p_q3 - p_q1), p_med + _D_3_5 * p_mad * _MAD_SCALE, p_med * _D_1_5)
                prior_pkg = pstate.pkg_qty_win.median() if len(pstate.pkg_qty_win) >= 1 else None
                cur_pkg = obs.per_package_base_qty
                smaller_pkg = bool(prior_pkg and cur_pkg and cur_pkg > D_ZERO and prior_pkg >= cur_pkg * _D_TWO)
                eff_thresh = max(p_thresh, p_med * _D_TWO) if smaller_pkg else p_thresh
                if cur_u > eff_thresh and eff_thresh > D_ZERO:
                    tax_driven = False
                    if it.pre_tax_price is not None and it.tax_amount is not None and obs.total_package_base_qty and obs.total_package_base_qty > D_ZERO and len(pstate.pre_tax_win) >= 3:
                        pt_med = pstate.pre_tax_win.median()
                        if pt_med > D_ZERO and (_q2_fast(it.pre_tax_price) / obs.total_package_base_qty) <= pt_med * Decimal("1.10"):
                            tax_driven = True
                    fx_driven = False
                    if (
                        obs.original_currency and obs.line_original_amount is not None and obs.total_package_base_qty
                        and obs.total_package_base_qty > D_ZERO and pstate.foreign_win is not None
                        and pstate.foreign_ccy == obs.original_currency and len(pstate.foreign_win) >= 3
                    ):
                        fx_med = pstate.foreign_win.median()
                        if fx_med > D_ZERO and (obs.line_original_amount / obs.total_package_base_qty) <= fx_med * Decimal("1.05"):
                            fx_driven = True
                    driver = "fx_rate_effect" if fx_driven else ("tax_or_fee_driven" if tax_driven else ("smaller_package_higher_unit_price" if smaller_pkg else "higher_unit_price"))
                    mult_u = safe_div(cur_u, p_med, scale="0.01")
                    sev_u = "low" if (fx_driven or tax_driven) else ("high" if (mult_u and mult_u >= _D_2_5) else "medium")
                    flagged = item_flagged = True
                    slot, _ = collector.accept(
                        rule="unusually_expensive_comparable_product", severity=sev_u, tx_id=tx.transaction_id,
                        local_date_str=tx.local_date.isoformat(), extra_key=f"{match_key}:{it.item_id or obs.base_unit}",
                    )
                    if slot is not None:
                        aid, rev, sk = slot
                        ps_u, pe_u = hist_win.period_bounds()
                        collector.store(sk, _build_alert(
                            aid=aid, rev=rev, rule="unusually_expensive_comparable_product", severity=sev_u,
                            entry=e, tx_id=tx.transaction_id, ccy=ccy, amount=obs.line_shelf_price,
                            local_date_str=tx.local_date.isoformat(),
                            explanation=f"Comparable product '{obs.display_name}' unit price {money_str(q2(cur_u))} {ccy}/{obs.base_unit} is {mult_u}x prior median ({money_str(q2(p_med))} {ccy}/{obs.base_unit} across {len(hist_win)} purchase(s); threshold {money_str(q2(eff_thresh))}, driver: {driver}).",
                            metrics={
                                "product_key": obs.product_key, "display_name": obs.display_name,
                                "identity_confidence": obs.identity_confidence, "variant": obs.variant,
                                "base_unit": obs.base_unit, "observed_unit_price": str(cur_u.quantize(_D_Q4, rounding=ROUND_HALF_UP)),
                                "historical_median_unit_price": str(p_med), "observation_count": len(hist_win),
                                "applicable_threshold": str(eff_thresh.quantize(_D_Q4, rounding=ROUND_HALF_UP)),
                                "median_multiplier": str(mult_u) if mult_u else None,
                                "comparison_period": {"start_date": ps_u, "end_date": pe_u}, "price_driver": driver,
                                "package_size_changed": bool(prior_pkg and cur_pkg and cur_pkg != prior_pkg),
                                "per_package_base_qty": str(cur_pkg) if cur_pkg else None,
                                "prior_median_package_qty": str(prior_pkg) if prior_pkg else None,
                                "packages_purchased": str(obs.packages_purchased), "is_multipack": obs.is_multipack,
                                "is_promotional": obs.is_promotional,
                                "foreign_price_unverified": bool(obs.original_currency and obs.line_original_amount is None),
                            },
                        ))
            if not item_flagged:
                verified_normal_items += 1
                if obs.total_package_base_qty and len(pstate.tot_qty_win) >= 3:
                    prior_tot_med = pstate.tot_qty_win.median()
                    if prior_tot_med > D_ZERO and obs.total_package_base_qty >= prior_tot_med * _D_1_5:
                        larger_qty_normal_price = True

        # Record observation strictly AFTER evaluation
        pstate.all_win.add(cur_u, tx.local_date)
        pstate.total_count += 1
        if obs.is_promotional:
            pstate.promo_count += 1
            if obs.discount_amount > D_ZERO and obs.total_package_base_qty and obs.total_package_base_qty > D_ZERO:
                pstate.regular_win.add((obs.line_shelf_price + obs.discount_amount) / obs.total_package_base_qty, tx.local_date)
        else:
            pstate.regular_win.add(cur_u, tx.local_date)
        if it.pre_tax_price is not None and it.tax_amount is not None and obs.total_package_base_qty and obs.total_package_base_qty > D_ZERO:
            pstate.pre_tax_win.add(_q2_fast(it.pre_tax_price) / obs.total_package_base_qty, tx.local_date)
        if obs.per_package_base_qty is not None and obs.per_package_base_qty > D_ZERO:
            pstate.pkg_qty_win.add(obs.per_package_base_qty, tx.local_date)
        if obs.total_package_base_qty is not None and obs.total_package_base_qty > D_ZERO:
            pstate.tot_qty_win.add(obs.total_package_base_qty, tx.local_date)
        if obs.original_currency and obs.line_original_amount is not None and obs.total_package_base_qty and obs.total_package_base_qty > D_ZERO:
            if pstate.foreign_win is None:
                pstate.foreign_win, pstate.foreign_ccy = _RollingSortedWindow(128), obs.original_currency
            if pstate.foreign_ccy == obs.original_currency:
                pstate.foreign_win.add(obs.line_original_amount / obs.total_package_base_qty, tx.local_date)
    qty_explained = bool(not flagged and larger_qty_normal_price and verified_normal_items == len(non_shared))
    return flagged, qty_explained


def _check_duplicate_transaction(
    *,
    entry_idx: int,
    e: TxEntry,
    entries: Sequence[TxEntry],
    ccy: str,
    ctry_lo: str,
    dt_full: datetime,
    gross_amt: Decimal,
    sig_label: str,
    dup_window_hours: int,
    dup_window_seconds: int,
    dup_evict_delta: timedelta,
    recent_charges: Dict[Tuple[str, Decimal, str], Deque[_DupCandidate]],
    dup_expiry_q: Deque[Tuple[datetime, Tuple[str, Decimal, str]]],
    seen_bank_refs: Dict[str, int],
    seen_receipt_nums: Dict[str, int],
    seen_ev_hashes: Dict[str, int],
    entry_by_tx_id: Dict[str, TxEntry],
    refunded_tx_ids: set[str],
    sub_dup_pairs: set[Tuple[str, str]],
    norm_cache: Dict[str, str],
    routine_cache: Dict[Tuple[str, str, str, str], bool],
    collector: _BoundedAlertCollector,
) -> int:
    """Check exact evidence duplication & statistical duplicate candidates; return skipped cross-country tz count."""
    tx = e.tx
    tid = tx.transaction_id
    # Evict stale buckets in O(1) amortized to keep duplicate-charge memory bounded over 100-year histories
    evict_before = dt_full - dup_evict_delta
    while dup_expiry_q and dup_expiry_q[0][0] < evict_before:
        _, old_k = dup_expiry_q.popleft()
        old_dq = recent_charges.get(old_k)
        if old_dq:
            old_dq.popleft()
            if not old_dq:
                del recent_charges[old_k]

    bref = (tx.bank_reference or "").strip().lower()
    rnum = (tx.receipt_number or "").strip().lower()
    ev_hashes = tuple(sorted({ev.sha256.strip().lower() for ev in tx.evidence if ev.sha256 and ev.sha256.strip()})) if tx.evidence else ()
    cur_rel = set(tx.related_transaction_ids) if tx.related_transaction_ids else set()

    def _is_linked(other_id: str) -> bool:
        if other_id == tid or other_id in cur_rel:
            return True
        pe = entry_by_tx_id.get(other_id)
        if pe is None:
            return False
        ptx = pe.tx
        return tid in ptx.related_transaction_ids or bool(cur_rel and ptx.related_transaction_ids and (cur_rel & set(ptx.related_transaction_ids)))

    # 1. Exact evidence duplication (unbounded flat str -> entry_idx maps; zero silent capacity misses)
    exact_hit: Optional[Tuple[str, int, str]] = None
    if bref:
        bkey = f"{tx.account_id}\x00{ccy}\x00{bref}"
        pb_idx = seen_bank_refs.get(bkey)
        if pb_idx is not None:
            if not _is_linked(entries[pb_idx].tx.transaction_id):
                exact_hit = ("bank_reference", pb_idx, tx.bank_reference or bref)
        else:
            seen_bank_refs[bkey] = entry_idx
    if exact_hit is None and rnum and sig_label:
        rkey = f"{ccy}\x00{sig_label}\x00{gross_amt}\x00{rnum}"
        pr_idx = seen_receipt_nums.get(rkey)
        if pr_idx is not None:
            if not _is_linked(entries[pr_idx].tx.transaction_id):
                exact_hit = ("receipt_number", pr_idx, tx.receipt_number or rnum)
        else:
            seen_receipt_nums[rkey] = entry_idx
    if exact_hit is None and ev_hashes:
        for eh in ev_hashes:
            ph_idx = seen_ev_hashes.get(eh)
            if ph_idx is not None and not _is_linked(entries[ph_idx].tx.transaction_id):
                exact_hit = ("evidence_sha256", ph_idx, eh[:16])
                break
        for eh in ev_hashes:
            if eh not in seen_ev_hashes:
                seen_ev_hashes[eh] = entry_idx

    if exact_hit is not None:
        m_type, pidx, m_val = exact_hit
        pe = entries[pidx]
        ptid = pe.tx.transaction_id
        slot, _ = collector.accept(rule="exact_duplicate_evidence", severity="high", tx_id=tid, local_date_str=tx.local_date.isoformat(), extra_key=f"{m_type}:{ptid}")
        if slot is not None:
            aid, rev, sk = slot
            collector.store(sk, _build_alert(
                aid=aid, rev=rev, rule="exact_duplicate_evidence", severity="high", entry=e,
                tx_id=tid, ccy=ccy, amount=gross_amt, local_date_str=tx.local_date.isoformat(),
                explanation=f"Exact duplicate evidence ({m_type} '{m_val}') shared between Transaction {tid} and Transaction {ptid} ({money_str(gross_amt)} {ccy}). Owner review required; never auto-deleted.",
                metrics={"evidence_match_type": m_type, "matched_value": m_val, "prior_transaction_id": ptid},
                supporting_refs=[pe.source_ref()],
                extra_fields={"is_confirmed_duplicate": False, "duplicate_kind": "exact_evidence_duplication"},
            ))

    # 2. Statistical duplicate-charge candidate (same-account & cross-account, timezone- & repeat-aware)
    cur_utc = _tx_verified_utc(tx)
    cur_cps = tuple(sorted({ob.counterparty.strip().lower() for ob in tx.obligations if ob.counterparty})) if tx.obligations else ()
    cur_isig = tuple(sorted((_norm_cached(it.product_key or it.description, norm_cache), _q2_fast(it.final_price)) for it in tx.items)) if len(tx.items) >= 2 else ()
    cur_routine = _is_routine_repeat(tx, norm_cache, routine_cache)
    cur_ref_full = tid in refunded_tx_ids
    dup_key = (ccy, gross_amt, sig_label)
    dq = recent_charges.get(dup_key)
    unverified_tz = 0

    if dq and exact_hit is None:
        for cand in dq:
            ptx = cand.entry.tx
            ptid = ptx.transaction_id
            if _is_linked(ptid) or (tid, ptid) in sub_dup_pairs:
                continue
            if rnum and cand.receipt_num and rnum != cand.receipt_num:
                continue  # Distinct verified receipt numbers prove separate purchases
            if cur_isig and cand.item_sig and cur_isig != cand.item_sig:
                continue  # Different itemized baskets with same total
            if cur_cps and cand.counterparties and cur_cps != cand.counterparties:
                continue  # Shared purchases for different people

            same_acct = ptx.account_id == tx.account_id
            if cur_utc is not None and cand.utc_dt is not None:
                delta_secs, tz_mode = abs(int((cur_utc - cand.utc_dt).total_seconds())), "verified_utc"
            elif tx.local_time is None or ptx.local_time is None:
                unverified_tz += 1
                continue  # Never fabricate an hour distance from an unobserved/internal ordering clock!
            else:
                prev_ctry_lo = (ptx.country or "").strip().lower()
                if ctry_lo == prev_ctry_lo and ctry_lo not in ("", "unknown"):
                    delta_secs, tz_mode = abs(int((dt_full - cand.order_dt).total_seconds())), "same_country_local_naive"
                else:
                    unverified_tz += 1
                    continue  # Never compare naive local clocks across countries!

            eff_win_secs = dup_window_seconds if same_acct else min(dup_window_seconds, 24 * 3600)
            if delta_secs > eff_win_secs:
                continue
            if (cur_routine or cand.is_routine_repeat) and delta_secs > 300:
                continue  # Legitimate repeated public transit / vending purchases (>5 min apart)
            if bref and cand.bank_ref and bref != cand.bank_ref and ev_hashes and cand.evidence_hashes and ev_hashes != cand.evidence_hashes and delta_secs >= 7200:
                continue

            offset_ref = cur_ref_full or cand.refunded_full
            dup_scope = "same_account" if same_acct else "cross_account"
            sev_d = "low" if offset_ref else ("high" if same_acct else "medium")
            slot, _ = collector.accept(rule="potential_duplicate_charge", severity=sev_d, tx_id=tid, local_date_str=tx.local_date.isoformat(), extra_key=ptid)
            if slot is not None:
                aid, rev, sk = slot
                hours_dec = safe_div(Decimal(delta_secs), _SECONDS_PER_HOUR, scale="0.01") or D_ZERO
                collector.store(sk, _build_alert(
                    aid=aid, rev=rev, rule="potential_duplicate_charge", severity=sev_d, entry=e,
                    tx_id=tid, ccy=ccy, amount=gross_amt, local_date_str=tx.local_date.isoformat(),
                    explanation=(
                        f"Potential duplicate charge ({dup_scope.replace('_', ' ')}) of {money_str(gross_amt)} {ccy} "
                        f"at '{tx.merchant or tx.title}' on {tx.account_display_name} matches Transaction {ptid} "
                        f"({ptx.account_display_name}) recorded {hours_dec} hour(s) earlier ({tz_mode}). "
                        "Statistical candidate only — not a confirmed duplicate."
                        + (" Offsetting refund recorded." if offset_ref else "")
                    ),
                    metrics={
                        "prior_transaction_id": ptid, "prior_account_id": cand.entry.account.account_id,
                        "hours_apart": str(hours_dec), "window_hours": dup_window_hours,
                        "timestamp_comparison_mode": tz_mode, "duplicate_scope": dup_scope,
                        "offsetting_refund_recorded": offset_ref,
                    },
                    supporting_refs=[cand.entry.source_ref()],
                    extra_fields={"is_confirmed_duplicate": False, "duplicate_kind": "statistical_candidate", "duplicate_scope": dup_scope},
                ))
            break

    cand_obj = _DupCandidate(dt_full, cur_utc, e, cur_cps, cur_isig, cur_routine, rnum, bref, ev_hashes, cur_ref_full)
    if dq is None:
        dq = deque()
        recent_charges[dup_key] = dq
    dq.append(cand_obj)
    dup_expiry_q.append((dt_full, dup_key))
    return unverified_tz


def _check_financial_fee(
    *,
    e: TxEntry,
    ccy: str,
    subcat: str,
    gross_amt: Decimal,
    point_in_time: bool,
    fee_rules: Dict[str, Dict[str, Any]],
    fee_windows: Dict[Tuple[str, str, str], _RollingSortedWindow],
    collector: _BoundedAlertCollector,
) -> int:
    """Compare equivalent fee types & currencies without fabricating missing foreign amounts."""
    tx = e.tx
    fee_type, has_basis = _classify_fee_type(tx)
    f_rule = fee_rules.get(tx.account_id)
    f_active = bool(f_rule and (not point_in_time or f_rule["confirmed_on"] is None or f_rule["confirmed_on"] <= tx.local_date))
    exp_max: Optional[Decimal] = None
    explicitly_unexp = False
    if f_active and f_rule is not None:
        if fee_type in f_rule["unexpected_fee_types"]:
            explicitly_unexp = True
        elif fee_type in f_rule["expected_max_by_fee_type"]:
            exp_max = f_rule["expected_max_by_fee_type"][fee_type]
            explicitly_unexp = exp_max == D_ZERO
        elif f_rule["fee_free"]:
            explicitly_unexp = True
        elif f_rule["expected_max_fee"] is not None:
            exp_max = f_rule["expected_max_fee"]

    fkey = (tx.account_id, ccy, fee_type)
    fhist = fee_windows.get(fkey)
    if fhist is None:
        fhist = _RollingSortedWindow(_FEE_WINDOW)
        fee_windows[fkey] = fhist

    missing_orig = int(bool(fee_type == "conversion_fee" and tx.purchase_currency and tx.purchase_currency.upper() != ccy and tx.purchase_amount is None))
    fee_kind: Optional[str] = None
    fee_sev = "medium"
    extra_m: Dict[str, Any] = {}
    fee_expl = ""

    if explicitly_unexp or (exp_max is not None and gross_amt > exp_max):
        fee_kind, fee_sev = "explicitly_unexpected_fee", "high"
        extra_m["expected_max_fee"] = money_str(exp_max) if exp_max is not None else "0.00"
        fee_expl = f"Explicitly unexpected {fee_type.replace('_', ' ')} of {money_str(gross_amt)} {ccy} on {tx.account_display_name} (owner expectation max: {extra_m['expected_max_fee']} {ccy})."
    elif not has_basis:
        fee_kind = "unknown_fee_basis"
        fee_expl = f"Financial charge of {money_str(gross_amt)} {ccy} on {tx.account_display_name} has an unspecified/unknown fee basis; verify fee type rather than comparing with unrelated charges."
    elif len(fhist) == 0:
        if exp_max is None or gross_amt > exp_max:
            fee_kind = "first_observed_fee"
            fee_expl = f"First observed {fee_type.replace('_', ' ')} ({subcat}) of {money_str(gross_amt)} {ccy} on {tx.account_display_name}."
            if missing_orig:
                fee_expl += f" Original {tx.purchase_currency.upper()} amount is unrecorded (not fabricated)."
    else:
        med_f = fhist.median()
        if len(fhist) >= 3:
            q3_f, q1_f, mad_f = fhist.percentile(_D_75), fhist.percentile(_D_25), fhist.mad(med_f)
            thresh_f, lim_hist = max(med_f * _D_1_5, q3_f + _D_1_5 * (q3_f - q1_f), med_f + _D_3_5 * mad_f * _MAD_SCALE), False
        else:
            thresh_f, lim_hist = med_f * _D_1_5, True
        if gross_amt > thresh_f and thresh_f > D_ZERO:
            fee_kind, fee_sev = "unusually_large_fee", "high"
            ps_f, pe_f = fhist.period_bounds()
            extra_m.update({"prior_median_fee": money_str(q2(med_f)), "threshold": money_str(q2(thresh_f)), "limited_history": lim_hist, "comparison_period": {"start_date": ps_f, "end_date": pe_f}})
            fee_expl = f"Unusually large {fee_type.replace('_', ' ')} ({subcat}) of {money_str(gross_amt)} {ccy} on {tx.account_display_name} exceeds prior {fee_type.replace('_', ' ')} median {money_str(q2(med_f))} {ccy} (threshold {money_str(q2(thresh_f))} {ccy})."

    if fee_kind is not None:
        slot, _ = collector.accept(rule="unexpected_bank_fee", severity=fee_sev, tx_id=tx.transaction_id, local_date_str=tx.local_date.isoformat(), extra_key=fee_type if fee_kind == "unknown_fee_basis" else "")
        if slot is not None:
            aid, rev, sk = slot
            collector.store(sk, _build_alert(
                aid=aid, rev=rev, rule="unexpected_bank_fee", severity=fee_sev, entry=e,
                tx_id=tx.transaction_id, ccy=ccy, amount=gross_amt, local_date_str=tx.local_date.isoformat(),
                explanation=fee_expl,
                metrics={
                    "fee_type": fee_type, "fee_anomaly_kind": fee_kind, "subcategory": subcat,
                    "prior_fee_count": len(fhist), "related_transaction_ids": list(tx.related_transaction_ids),
                    "original_currency": tx.purchase_currency.upper() if tx.purchase_currency else None,
                    "original_amount": money_str(_q2_fast(tx.purchase_amount)) if tx.purchase_amount is not None else None,
                    **extra_m,
                },
            ))
    fhist.add(gross_amt, tx.local_date)
    return missing_orig


def _evaluate_income_cycle_anomalies(
    *,
    global_cycles: Sequence[Dict[str, Any]],
    cycle_cat_totals: Dict[Tuple[str, str], Dict[str, Decimal]],
    cycle_cat_first_date: Dict[Tuple[str, str], date],
    cycle_cat_top_entries: Dict[Tuple[str, str, str], List[Tuple[Decimal, TxEntry]]],
    cycle_countries: Dict[Tuple[str, str], Dict[str, Decimal]],
    inflation_context: Dict[Tuple[str, str], Decimal],
    effective_as_of: date,
    collector: _BoundedAlertCollector,
) -> int:
    """Evaluate Feature 2-aligned income-cycle category expenditure spikes with duration normalization."""
    if not global_cycles:
        return 0
    insufficient = 0
    for (ccy, cat), cyc_map in sorted(cycle_cat_totals.items()):
        if cat == "Financial Charges":
            continue
        target_idx = next((i for i in range(len(global_cycles) - 1, -1, -1) if cyc_map.get(global_cycles[i]["income_cycle"], D_ZERO) > D_ZERO), None)
        if target_idx is None:
            continue
        target_c = global_cycles[target_idx]
        target_name, target_spend = target_c["income_cycle"], cyc_map[target_c["income_cycle"]]
        completed_prior = [c for c in global_cycles[:target_idx] if c.get("is_complete") and not c.get("is_incomplete_first_cycle")]
        typical_days = median_decimal([Decimal(max(1, (c["end_date"] - c["start_date"]).days + 1)) for c in completed_prior]) or Decimal("30")
        if typical_days <= D_ZERO:
            typical_days = Decimal("30")
        eligible = select_category_history_cycles(completed_prior, cycle_cat_first_date.get((ccy, cat)))
        pre_exist_excl = len(completed_prior) - len(eligible)
        if len(eligible) < 2:
            insufficient += 1
            continue

        prior_totals: List[Decimal] = []
        prior_rates: List[Decimal] = []
        same_mo_rates: List[Decimal] = []
        prior_ctrys: Dict[str, int] = defaultdict(int)
        zero_cycs = 0
        t_mo = target_c["start_date"].month
        for pc in eligible:
            pn = pc["income_cycle"]
            tot = cyc_map.get(pn, D_ZERO)
            rate = safe_div(tot, Decimal(max(1, (pc["end_date"] - pc["start_date"]).days + 1)), scale="0.0001") or D_ZERO
            prior_totals.append(tot)
            prior_rates.append(rate)
            if tot == D_ZERO:
                zero_cycs += 1
            if pc["start_date"].month == t_mo and rate > D_ZERO:
                same_mo_rates.append(rate)
            if cs := cycle_countries.get((ccy, pn)):
                prior_ctrys[max(cs.items(), key=lambda kv: (kv[1], kv[0]))[0]] += 1

        med_tot, med_rate = median_decimal(prior_totals) or D_ZERO, median_decimal(prior_rates) or D_ZERO
        if med_rate <= D_ZERO and med_tot <= D_ZERO:
            insufficient += 1
            continue

        is_complete = bool(target_c.get("is_complete"))
        elapsed = max(1, ((target_c["end_date"] if is_complete else min(effective_as_of, max(target_c["end_date"], effective_as_of))) - target_c["start_date"]).days + 1)
        comp_status = "completed_cycle" if is_complete else "incomplete_cycle"
        target_rate = safe_div(target_spend, Decimal(elapsed), scale="0.0001") or D_ZERO

        _, mad_r = mad_decimal(prior_rates)
        q1_r, q3_r = percentile_decimal(prior_rates, _D_25) or med_rate, percentile_decimal(prior_rates, _D_75) or med_rate
        rate_thresh = max(med_rate * _D_TWO, q3_r + _D_1_5 * (q3_r - q1_r), med_rate + _D_3_5 * (mad_r or D_ZERO) * _MAD_SCALE)
        _, mad_t = mad_decimal(prior_totals)
        q1_t, q3_t = percentile_decimal(prior_totals, _D_25) or med_tot, percentile_decimal(prior_totals, _D_75) or med_tot
        tot_thresh = max(med_tot * _D_TWO, q3_t + _D_1_5 * (q3_t - q1_t), med_tot + _D_3_5 * (mad_t or D_ZERO) * _MAD_SCALE)

        min_inc_days = max(7, int((typical_days * Decimal("0.25")).quantize(_D_ONE, rounding=ROUND_HALF_UP)))
        rate_hit = rate_thresh > D_ZERO and target_rate > rate_thresh and (is_complete or elapsed >= min_inc_days)
        abs_hit = tot_thresh > D_ZERO and target_spend >= tot_thresh
        if not (rate_hit if is_complete else (abs_hit or rate_hit)):
            continue

        cur_cs = cycle_countries.get((ccy, target_name)) or {}
        cur_ctry = max(cur_cs.items(), key=lambda kv: (kv[1], kv[0]))[0] if cur_cs else None
        usual_ctry = max(prior_ctrys.items(), key=lambda kv: (kv[1], kv[0]))[0] if prior_ctrys else None
        travel_shift = bool(cur_ctry and usual_ctry and cur_ctry != usual_ctry)
        sm_med = median_decimal(same_mo_rates) if same_mo_rates else None
        seasonal = bool(sm_med and sm_med > D_ZERO and target_rate <= sm_med * Decimal("1.25"))
        infl_pct = inflation_context.get((ccy, cat))
        rate_mult = safe_div(target_rate, med_rate, scale="0.01") if med_rate > D_ZERO else None
        sev = "low" if seasonal else ("high" if (rate_mult and rate_mult >= _D_3_5) else "medium")
        local_dt_s = (min(effective_as_of, target_c["end_date"]) if is_complete else effective_as_of).isoformat()

        slot, _ = collector.accept(rule="unusual_category_cycle_spike", severity=sev, tx_id=f"CYCLE-{target_name}", local_date_str=local_dt_s, extra_key=f"{ccy}:{cat}")
        if slot is not None:
            aid, rev, sk = slot
            notes = []
            if not is_complete:
                notes.append(f"Incomplete cycle ({elapsed} elapsed day(s) vs typical {typical_days} days; normalized daily rate compared).")
            if travel_shift:
                notes.append(f"Country shift detected ({usual_ctry} -> {cur_ctry}).")
            if seasonal:
                notes.append("Comparable elevation observed in prior same-month cycle (possible seasonality).")
            if infl_pct is not None and infl_pct > D_ZERO:
                notes.append(f"Verified Feature 4 category inflation context: +{infl_pct}%.")
            top_refs = [ent.source_ref() for _, ent in sorted(cycle_cat_top_entries.get((ccy, cat, target_name), ()), key=lambda x: x[0], reverse=True)[:5]]
            tot_mult = safe_div(target_spend, med_tot, scale="0.01") if med_tot > D_ZERO else None
            collector.store(sk, _build_alert(
                aid=aid, rev=rev, rule="unusual_category_cycle_spike", severity=sev, entry=None,
                tx_id=f"CYCLE-{target_name}", ccy=ccy, amount=target_spend, local_date_str=local_dt_s,
                explanation=f"Category '{cat}' in {target_name} ({comp_status}, {elapsed} day(s)) reached {money_str(target_spend)} {ccy} ({money_str(q2(target_rate))}/day vs prior completed-cycle median {money_str(q2(med_rate))}/day across {len(eligible)} cycle(s), threshold {money_str(q2(rate_thresh))}/day)." + (f" {' '.join(notes)}" if notes else ""),
                metrics={
                    "category": cat, "income_cycle": target_name, "cycle_completion_status": comp_status,
                    "elapsed_days": elapsed, "typical_cycle_days": str(typical_days),
                    "observed_amount": money_str(target_spend), "observed_daily_rate": str(target_rate),
                    "prior_cycles_count": len(eligible), "prior_zero_spending_cycles": zero_cycs,
                    "pre_existence_cycles_excluded": pre_exist_excl, "prior_cycles_median": money_str(q2(med_tot)),
                    "prior_daily_rate_median": str(med_rate), "applicable_daily_rate_threshold": str(q2(rate_thresh)),
                    "applicable_total_threshold": money_str(q2(tot_thresh)),
                    "daily_rate_multiplier": str(rate_mult) if rate_mult is not None else None,
                    "total_multiplier": str(tot_mult) if tot_mult is not None else None,
                    "comparison_period": {"start_date": eligible[0]["start_date"].isoformat(), "end_date": eligible[-1]["end_date"].isoformat()},
                    "travel_context_detected": travel_shift, "possible_seasonal_pattern": seasonal,
                    "verified_category_inflation_pct": str(infl_pct) if infl_pct is not None else None,
                },
                supporting_refs=top_refs,
                aggregate_ref={"kind": "income_cycle_category", "income_cycle": target_name, "category": cat, "currency": ccy},
            ))
    return insufficient


def detect_anomalies(
    dataset: IntelligenceDataset,
    *,
    subscription_report: Optional[Dict[str, Any]] = None,
    inflation_report: Optional[Dict[str, Any]] = None,
    currency: Optional[str] = None,
    account_id: Optional[str] = None,
    country: Optional[str] = None,
    as_of_date: Optional[date] = None,
    evaluation_mode: str = "point_in_time",
    duplicate_window_hours: int = 48,
    max_alerts: Optional[int] = 10_000,
) -> Dict[str, Any]:
    """Feature 6 — Deterministic, explainable, bounded-memory financial anomaly detection."""
    from .spending import _allocate_item_amounts, _resolve_global_income_cycles, _slice_dataset_as_of

    if evaluation_mode not in ("point_in_time", "retrospective"):
        raise ValueError(f"Unsupported evaluation_mode {evaluation_mode!r}; expected 'point_in_time' or 'retrospective'.")
    if isinstance(duplicate_window_hours, bool) or not isinstance(duplicate_window_hours, int) or duplicate_window_hours < 0:
        raise ValueError(f"duplicate_window_hours must be a non-negative integer, got {duplicate_window_hours!r}.")
    if max_alerts is not None and (isinstance(max_alerts, bool) or not isinstance(max_alerts, int) or max_alerts < 0):
        raise ValueError(f"max_alerts must be None or a non-negative integer, got {max_alerts!r}.")

    requested_as_of = as_of_date if as_of_date is not None else dataset.as_of_date
    warnings: List[str] = []
    limitations: List[str] = []
    exceeds_cutoff = requested_as_of > dataset.as_of_date
    effective_as_of = dataset.as_of_date if exceeds_cutoff else requested_as_of
    if exceeds_cutoff:
        warnings.append(f"Requested as_of_date ({requested_as_of.isoformat()}) exceeds dataset verified cutoff ({dataset.as_of_date.isoformat()}); clamped evaluation to verified cutoff.")

    point_in_time = evaluation_mode == "point_in_time"
    work_ds = _slice_dataset_as_of(dataset, effective_as_of) if effective_as_of < dataset.as_of_date else dataset
    country_filter_lo = country.strip().lower() if country and country.strip() else None

    review_by_int, future_reviews_excl, valid_reviews_total = _normalize_review_map(work_ds.config.get("anomaly_reviews"), effective_as_of, warnings)
    if future_reviews_excl:
        limitations.append(f"Excluded {future_reviews_excl} owner review outcome(s) dated after {effective_as_of.isoformat()} to prevent future leakage.")

    collector = _BoundedAlertCollector(max_alerts, review_by_int)
    subs_data = _validate_and_load_subscriptions(work_ds, subscription_report=subscription_report, currency=currency, account_id=account_id, effective_as_of=effective_as_of, warnings=warnings)
    inflation_context = _validate_inflation_context(inflation_report, effective_as_of, warnings)

    entries = work_ds.filter_entries(currency=currency, account_id=account_id, country=country, end_date=effective_as_of, include_historical=False)
    global_cycles = _resolve_global_income_cycles(work_ds)
    travel_periods = _extract_travel_periods(work_ds, effective_as_of)
    planned_cfg, regimes_cfg, purpose_rules, fee_rules = _parse_context_configs(work_ds.config, effective_as_of)
    equivalent_map = _build_equivalent_product_map(work_ds.config)
    essential_cats = work_ds.essential_categories()
    refunds_map = work_ds.refunds_by_original_tx

    sub_tx_ids = {str(tid) for cd in (subs_data.get("currencies") or {}).values() for sr in cd.get("subscriptions") or () for tid in sr.get("transaction_ids") or ()}

    entry_by_tx_id: Dict[str, TxEntry] = {}
    spending_entries: List[Tuple[int, TxEntry, Decimal, Decimal]] = []
    refunded_tx_ids: set[str] = set()
    for entry_idx, e in enumerate(entries):
        tid = e.tx.transaction_id
        entry_by_tx_id[tid] = e
        if point_in_time and tid in refunds_map:
            # Strict point-in-time: exclude refunds recorded after this transaction
            prior_refs = [
                r for r in refunds_map[tid]
                if (r.tx.local_date, r.tx.ordering_time_key(), r.tx.transaction_id) < (e.tx.local_date, e.tx.ordering_time_key(), tid)
            ]
            eff = classify_tx_spending(e.tx, refunds_by_original_tx={tid: prior_refs} if prior_refs else None, essential_cats=essential_cats, as_of_date=e.tx.local_date)
        else:
            eff = work_ds.spending_effect(e)
        if eff.refunded_amount > D_ZERO and eff.refunded_amount >= _q2_fast(e.tx.verified_total):
            refunded_tx_ids.add(tid)
        if eff.movement_class == "spending" and eff.personal_net_spend > D_ZERO:
            spending_entries.append((entry_idx, e, eff.personal_net_spend, eff.refunded_amount))

    sub_dup_pairs: set[Tuple[str, str]] = set()
    _evaluate_subscription_anomalies(
        subs_data=subs_data, entry_by_tx_id=entry_by_tx_id, collector=collector,
        effective_as_of=effective_as_of, country_filter_lo=country_filter_lo,
        refunded_tx_ids=refunded_tx_ids, sub_dup_pairs=sub_dup_pairs,
    )

    # Bounded state & local caches (freed automatically on return)
    peer_windows: Dict[Tuple[Any, ...], _RollingSortedWindow] = {}
    peer_regime_reset: Dict[Tuple[Any, ...], Optional[date]] = {}
    basket_cnt_wins: Dict[Tuple[str, str, str], _RollingSortedWindow] = {}
    basket_pi_wins: Dict[Tuple[str, str, str], _RollingSortedWindow] = {}
    merchant_wins: Dict[Tuple[str, str], OrderedDict[Tuple[str, str, str], _RollingSortedWindow]] = defaultdict(OrderedDict)
    merchant_first_obs: OrderedDict[Tuple[str, str, str, str, str], Tuple[Decimal, date]] = OrderedDict()
    product_states: Dict[Tuple[str, str, str, str, str, str], _ProductPriceState] = {}
    fee_windows: Dict[Tuple[str, str, str], _RollingSortedWindow] = {}

    seen_fx_by_acct: Dict[str, set[str]] = defaultdict(set)
    seen_merchants: Dict[Tuple[str, str], set[str]] = defaultdict(set)
    seen_scope_txs: Dict[Tuple[str, str], int] = defaultdict(int)
    seen_countries: Dict[str, int] = defaultdict(int)
    acct_total_txs: Dict[str, int] = defaultdict(int)
    acct_cat_counts: Dict[Tuple[str, str], int] = defaultdict(int)
    acct_cat_flagged: set[Tuple[str, str]] = set()
    acct_cat_accepted: set[Tuple[str, str]] = set()

    recent_charges: Dict[Tuple[str, Decimal, str], Deque[_DupCandidate]] = {}
    dup_expiry_q: Deque[Tuple[datetime, Tuple[str, Decimal, str]]] = deque()
    dup_window_seconds = duplicate_window_hours * 3600
    dup_evict_delta = timedelta(hours=duplicate_window_hours + 26)
    seen_bank_refs: Dict[str, int] = {}
    seen_receipt_nums: Dict[str, int] = {}
    seen_ev_hashes: Dict[str, int] = {}

    merchant_window_evictions = 0
    first_obs_evictions = 0
    peak_merchant_windows_in_scope = 0
    scopes_at_merchant_cap: set[Tuple[str, str]] = set()
    evicted_merchant_keys: Dict[Tuple[str, str], set[Tuple[str, str, str]]] = defaultdict(set)
    evicted_merchant_return_txs = 0
    evicted_merchants_returned_set: set[Tuple[str, str, str, str, str]] = set()

    cycle_cat_totals: Dict[Tuple[str, str], Dict[str, Decimal]] = defaultdict(lambda: defaultdict(lambda: D_ZERO))
    cycle_cat_first_date: Dict[Tuple[str, str], date] = {}
    cycle_cat_top_entries: Dict[Tuple[str, str, str], List[Tuple[Decimal, TxEntry]]] = defaultdict(list)
    cycle_countries: Dict[Tuple[str, str], Dict[str, Decimal]] = defaultdict(lambda: defaultdict(lambda: D_ZERO))

    item_caches: Tuple[Dict[Any, Any], Dict[Any, Any], Dict[Any, Any]] = ({}, {}, {})
    norm_cache: Dict[str, str] = {}
    routine_cache: Dict[Tuple[str, str, str, str], bool] = {}
    consumed_planned: set[int] = set()

    insufficient_history = suppressed_planned = suppressed_grocery_qty = missing_orig_ccy = unverified_tz = 0

    def _get_peer_win(key: Tuple[Any, ...], regime_d: Optional[date]) -> _RollingSortedWindow:
        win = peer_windows.get(key)
        if win is None or (regime_d is not None and regime_d != peer_regime_reset.get(key)):
            win = _RollingSortedWindow(_ROLLING_WINDOW)
            peer_windows[key] = win
            peer_regime_reset[key] = regime_d
        return win

    def _get_mwin(scope: Tuple[str, str], msub: Tuple[str, str, str], *, create: bool) -> Optional[_RollingSortedWindow]:
        nonlocal merchant_window_evictions, peak_merchant_windows_in_scope
        lru = merchant_wins[scope]
        win = lru.get(msub)
        if win is not None:
            lru.move_to_end(msub)
            return win
        if not create:
            return None
        win = _RollingSortedWindow(_MERCHANT_WINDOW)
        lru[msub] = win
        if len(lru) > _MAX_MERCHANT_WINDOWS:
            evicted_msub, _ = lru.popitem(last=False)
            merchant_window_evictions += 1
            scopes_at_merchant_cap.add(scope)
            evicted_merchant_keys[scope].add(evicted_msub)
        if len(lru) > peak_merchant_windows_in_scope:
            peak_merchant_windows_in_scope = len(lru)
        return win

    # Exact duplicate bank reference check across non-spending outgoing transfers (never comparing paired same-ID legs)
    for entry_idx, e in enumerate(entries):
        tx = e.tx
        if tx.transaction_type in TRANSFER_TRANSACTION_TYPES and tx.flow_direction == "outgoing" and tx.bank_reference:
            bref = tx.bank_reference.strip().lower()
            bkey = f"{tx.account_id}\x00{tx.currency.upper()}\x00{bref}"
            pb_idx = seen_bank_refs.get(bkey)
            if pb_idx is not None:
                pe = entries[pb_idx]
                ptid = pe.tx.transaction_id
                if ptid != tx.transaction_id and ptid not in tx.related_transaction_ids and tx.transaction_id not in pe.tx.related_transaction_ids:
                    slot, _ = collector.accept(rule="exact_duplicate_evidence", severity="high", tx_id=tx.transaction_id, local_date_str=tx.local_date.isoformat(), extra_key=f"bank_ref:{ptid}")
                    if slot is not None:
                        aid, rev, sk = slot
                        collector.store(sk, _build_alert(
                            aid=aid, rev=rev, rule="exact_duplicate_evidence", severity="high", entry=e,
                            tx_id=tx.transaction_id, ccy=tx.currency.upper(), amount=_q2_fast(tx.verified_total),
                            local_date_str=tx.local_date.isoformat(),
                            explanation=f"Transfer Transaction {tx.transaction_id} shares identical bank reference '{tx.bank_reference}' with distinct Transaction {ptid} ({pe.tx.local_date.isoformat()}).",
                            metrics={"evidence_match_type": "bank_reference", "prior_transaction_id": ptid, "bank_reference": tx.bank_reference},
                            supporting_refs=[pe.source_ref()],
                            extra_fields={"is_confirmed_duplicate": False, "duplicate_kind": "exact_evidence_duplication"},
                        ))
            else:
                seen_bank_refs[bkey] = entry_idx

    # Single chronological pass over canonical spending entries
    has_travel_periods = bool(travel_periods)
    travel_periods_by_ctry: Dict[str, List[Tuple[date, date, Optional[date]]]] = defaultdict(list)
    for pc, ps, pe, cd in travel_periods:
        travel_periods_by_ctry[pc].append((ps, pe, cd))
    in_stay_cache: Dict[Tuple[str, date], bool] = {}
    for entry_idx, e, net_amt, refunded_amt in spending_entries:
        tx = e.tx
        tid = tx.transaction_id
        ccy = (tx.currency or "").strip().upper()
        cat = (tx.primary_category or "Uncategorized").strip()
        subcat = (tx.primary_subcategory or "General").strip()
        ctry_raw = (tx.country or "").strip() or "Unknown"
        ctry_lo = ctry_raw.lower()
        tt = tx.transaction_type
        tx_ctx = "gift_or_treat" if tt in ("gift_monetary_given", "gift_physical_given", "shared_payment_treat") else ("deposit_forfeited" if tt == "deposit_forfeited" else "consumption")
        dt_full = datetime.combine(tx.local_date, tx.ordering_time_key()[0])
        gross_amt = _q2_fast(tx.verified_total)
        m_key = _norm_cached(tx.merchant, norm_cache) if tx.merchant else ""
        if has_travel_periods and ctry_lo != "unknown":
            isk = (ctry_lo, tx.local_date)
            cached_stay = in_stay_cache.get(isk)
            if cached_stay is None:
                c_periods = travel_periods_by_ctry.get(ctry_lo)
                cached_stay = bool(
                    c_periods and any(
                        ps <= tx.local_date <= pe and (not point_in_time or cd is None or cd <= tx.local_date)
                        for ps, pe, cd in c_periods
                    )
                )
                if len(in_stay_cache) < _CACHE_LIMIT:
                    in_stay_cache[isk] = cached_stay
            in_stay = cached_stay
        else:
            in_stay = False

        # 0. Cycle-category item-level allocation (exact 2-dp Decimal sum)
        cyc = (tx.income_cycle or "").strip()
        if cyc:
            cycle_countries[(ccy, cyc)][ctry_raw] += net_amt
            for it_cat, it_amt in _extract_tx_category_amounts(tx, net_amt, _allocate_item_amounts):
                cycle_cat_totals[(ccy, it_cat)][cyc] += it_amt
                if (ccy, it_cat) not in cycle_cat_first_date:
                    cycle_cat_first_date[(ccy, it_cat)] = tx.local_date
                top_list = cycle_cat_top_entries[(ccy, it_cat, cyc)]
                if len(top_list) < 5:
                    top_list.append((it_amt, e))
                else:
                    min_i = min(range(5), key=lambda idx: top_list[idx][0])
                    if it_amt > top_list[min_i][0]:
                        top_list[min_i] = (it_amt, e)

        # 1. Comparable product unit-price anomalies (Feature 4 reuse)
        prod_flagged, qty_explained = (
            _check_comparable_product_prices(
                e=e, net_amt=net_amt, gross_amt=gross_amt, refunded_amt=refunded_amt,
                ccy=ccy, ctry_lo=ctry_lo, point_in_time=point_in_time, equivalent_map=equivalent_map,
                product_states=product_states, item_caches=item_caches, norm_cache=norm_cache, collector=collector,
            )
            if cat != "Financial Charges" else (False, False)
        )

        # 2. Context-aware unusually large purchases
        regime_d = _active_regime_start(regimes_cfg, ccy, ctry_lo, cat, subcat, tx.local_date, point_in_time)
        sub_win = _get_peer_win(("sub", ccy, ctry_lo, cat, subcat, tx_ctx), regime_d)
        cat_win = _get_peer_win(("cat", ccy, ctry_lo, cat, tx_ctx), regime_d) if cat not in _HETEROGENEOUS_CATEGORIES else None
        m_scope = (ccy, ctry_lo)
        m_sub = (m_key, cat, subcat) if m_key else None
        m_win = _get_mwin(m_scope, m_sub, create=False) if m_sub else None

        if m_win is not None and len(m_win) >= 3:
            chosen_win, chosen_scope = m_win, "currency+country+merchant+category+subcategory"
            if evicted_merchant_keys:
                ev_set = evicted_merchant_keys.get(m_scope)
                if ev_set and m_sub is not None:
                    ev_set.discard(m_sub)
        else:
            if m_sub is not None and evicted_merchant_keys and cat != "Financial Charges" and tid not in sub_tx_ids:
                ev_set = evicted_merchant_keys.get(m_scope)
                if ev_set and m_sub in ev_set:
                    evicted_merchant_return_txs += 1
                    evicted_merchants_returned_set.add((ccy, ctry_lo, m_sub[0], m_sub[1], m_sub[2]))
            if len(sub_win) >= 3:
                chosen_win, chosen_scope = sub_win, "currency+country+category+subcategory"
            elif cat_win is not None and len(cat_win) >= 3:
                chosen_win, chosen_scope = cat_win, "currency+country+category"
            else:
                chosen_win, chosen_scope = None, ""

        non_shared_cnt = max(1, sum(1 for it in tx.items if (it.category or "").strip() != "Shared Payments")) if len(tx.items) > 1 else 1
        basket_key = (ccy, ctry_lo, cat)
        cnt_win = basket_cnt_wins.get(basket_key) if cat == "Basic Needs" else None
        pi_win = basket_pi_wins.get(basket_key) if cat == "Basic Needs" else None
        multi_item_ok = False
        if cat == "Basic Needs" and non_shared_cnt >= 3 and not prod_flagged and cnt_win is not None and pi_win is not None and len(cnt_win) >= 3 and len(pi_win) >= 3:
            med_pi, q3_pi, q1_pi = pi_win.median(), pi_win.percentile(_D_75), pi_win.percentile(_D_25)
            cur_pi = safe_div(net_amt, Decimal(non_shared_cnt), scale="0.01") or net_amt
            if Decimal(non_shared_cnt) >= cnt_win.median() * _D_TWO and cur_pi <= max(med_pi * _D_TWO, q3_pi + _D_1_5 * (q3_pi - q1_pi)):
                multi_item_ok = True

        planned_checked = False
        planned_reason: Optional[str] = None
        prior_med: Optional[Decimal] = None
        hist_cap_amt: Optional[Decimal] = None

        if cat != "Financial Charges" and tid not in sub_tx_ids:
            if chosen_win is None:
                insufficient_history += 1
            else:
                prior_med = chosen_win.median()
                q3 = chosen_win.percentile(_D_75)
                if net_amt > q3 and net_amt > prior_med * _D_2_5:
                    planned_reason = _matches_planned_or_regime(tx, net_amt, planned_cfg, regimes_cfg, point_in_time, consumed_planned)
                    planned_checked = True
                    if planned_reason is not None:
                        suppressed_planned += 1
                    elif multi_item_ok or qty_explained:
                        suppressed_grocery_qty += 1
                    else:
                        q1, mad = chosen_win.percentile(_D_25), chosen_win.mad(prior_med)
                        iqr = q3 - q1
                        threshold = max(q3 + _D_1_5 * iqr, prior_med + _D_3_5 * mad * _MAD_SCALE, prior_med * _D_2_5)
                        if net_amt > threshold and threshold > D_ZERO:
                            mult = safe_div(net_amt, prior_med, scale="0.01") if prior_med > D_ZERO else None
                            sev = "high" if (mult and mult >= _D_4_0) else "medium"
                            slot, rev_hit_lg = collector.accept(rule="unusually_large_purchase", severity=sev, tx_id=tid, local_date_str=tx.local_date.isoformat())
                            if rev_hit_lg is None or rev_hit_lg.category != "confirmed_legitimate":
                                # Winsorize unconfirmed extreme outlier at threshold so one spike cannot mask subsequent spikes in small windows.
                                hist_cap_amt = q2(threshold)
                            if slot is not None:
                                aid, rev, sk = slot
                                ps, pe = chosen_win.period_bounds()
                                cnt = len(chosen_win)
                                collector.store(sk, _build_alert(
                                    aid=aid, rev=rev, rule="unusually_large_purchase", severity=sev, entry=e,
                                    tx_id=tid, ccy=ccy, amount=net_amt, local_date_str=tx.local_date.isoformat(),
                                    explanation=f"{cat} ({subcat}) purchase of {money_str(net_amt)} {ccy} in {ctry_raw} is {mult}x prior median ({money_str(q2(prior_med))} {ccy} across {cnt} comparable purchase(s) from {ps} to {pe}; robust threshold {money_str(q2(threshold))} {ccy}). Review candidate only — not proof of an accounting error.",
                                    metrics={
                                        "category": cat, "subcategory": subcat, "country": ctry_raw, "merchant": tx.merchant,
                                        "transaction_type": tt, "comparison_scope": chosen_scope,
                                        "comparison_period": {"start_date": ps, "end_date": pe},
                                        "observed_amount": money_str(net_amt), "historical_median": money_str(q2(prior_med)),
                                        "observation_count": cnt, "applicable_threshold": money_str(q2(threshold)),
                                        "prior_mad": money_str(q2(mad)), "prior_iqr": money_str(q2(iqr)),
                                        "median_multiplier": str(mult) if mult else None,
                                    },
                                ))

        # 3. Unfamiliar merchant + high spend (country-, travel-, planned- & peer-group-aware)
        if m_key and cat != "Financial Charges":
            new_ctry = (seen_countries[ctry_lo] == 0 and bool(seen_countries)) or (in_stay and seen_countries[ctry_lo] < 3)
            if (
                not new_ctry and not multi_item_ok and not qty_explained and seen_scope_txs[m_scope] >= 5
                and m_key not in seen_merchants[m_scope] and chosen_win is not None and len(chosen_win) >= 3
            ):
                med_m = prior_med if prior_med is not None else chosen_win.median()
                if med_m > D_ZERO and net_amt >= med_m * _D_TWO:
                    if not planned_checked:
                        planned_reason = _matches_planned_or_regime(tx, net_amt, planned_cfg, regimes_cfg, point_in_time, consumed_planned)
                        planned_checked = True
                    if planned_reason is None:
                        slot, _ = collector.accept(rule="unfamiliar_merchant_high_spend", severity="medium", tx_id=tid, local_date_str=tx.local_date.isoformat(), extra_key=m_key)
                        if slot is not None:
                            aid, rev, sk = slot
                            ps_m, pe_m = chosen_win.period_bounds()
                            collector.store(sk, _build_alert(
                                aid=aid, rev=rev, rule="unfamiliar_merchant_high_spend", severity="medium", entry=e,
                                tx_id=tid, ccy=ccy, amount=net_amt, local_date_str=tx.local_date.isoformat(),
                                explanation=f"First-time merchant '{tx.merchant}' in {cat} ({subcat}, {ctry_raw}) with spend {money_str(net_amt)} {ccy} (>= 2.0x prior comparable median {money_str(q2(med_m))} {ccy}).",
                                metrics={
                                    "merchant": tx.merchant, "category": cat, "subcategory": subcat, "country": ctry_raw,
                                    "comparison_scope": chosen_scope, "comparison_period": {"start_date": ps_m, "end_date": pe_m},
                                    "observation_count": len(chosen_win), "prior_median": money_str(q2(med_m)),
                                },
                            ))
            seen_merchants[m_scope].add(m_key)
        seen_scope_txs[m_scope] += 1
        seen_countries[ctry_lo] += 1

        # Update rolling purchase histories strictly AFTER evaluating current transaction
        if cat != "Financial Charges":
            if not planned_checked and (planned_cfg or regimes_cfg or tx.metadata_provenance or any(it.note for it in tx.items)):
                planned_reason = _matches_planned_or_regime(tx, net_amt, planned_cfg, regimes_cfg, point_in_time, consumed_planned)
            if planned_reason is None:
                hist_val = hist_cap_amt if hist_cap_amt is not None else net_amt
                sub_win.add(hist_val, tx.local_date)
                if cat_win is not None:
                    cat_win.add(hist_val, tx.local_date)
                if m_sub is not None:
                    mfk = (ccy, ctry_lo, m_key, cat, subcat)
                    if m_win is not None:
                        m_win.add(net_amt, tx.local_date)
                    elif mfk in merchant_first_obs:
                        fv, fd = merchant_first_obs.pop(mfk)
                        mw = _get_mwin(m_scope, m_sub, create=True)
                        assert mw is not None
                        mw.add(fv, fd)
                        mw.add(net_amt, tx.local_date)
                    else:
                        merchant_first_obs[mfk] = (net_amt, tx.local_date)
                        if len(merchant_first_obs) > _MAX_MERCHANT_WINDOWS * 4:
                            merchant_first_obs.popitem(last=False)
                            first_obs_evictions += 1
                if cat == "Basic Needs":
                    if cnt_win is None:
                        cnt_win = _RollingSortedWindow(256)
                        basket_cnt_wins[basket_key] = cnt_win
                    if pi_win is None:
                        pi_win = _RollingSortedWindow(256)
                        basket_pi_wins[basket_key] = pi_win
                    cnt_win.add(Decimal(non_shared_cnt), tx.local_date)
                    pi_win.add(safe_div(net_amt, Decimal(non_shared_cnt), scale="0.01") or net_amt, tx.local_date)

        # 4. Exact duplicate evidence & statistical duplicate-charge detection
        if gross_amt > D_ZERO and tx.flow_direction == "outgoing":
            sig_label = m_key or _norm_cached(tx.items[0].description if tx.items else tx.title, norm_cache)
            unverified_tz += _check_duplicate_transaction(
                entry_idx=entry_idx, e=e, entries=entries, ccy=ccy, ctry_lo=ctry_lo, dt_full=dt_full, gross_amt=gross_amt, sig_label=sig_label,
                dup_window_hours=duplicate_window_hours, dup_window_seconds=dup_window_seconds, dup_evict_delta=dup_evict_delta,
                recent_charges=recent_charges, dup_expiry_q=dup_expiry_q,
                seen_bank_refs=seen_bank_refs, seen_receipt_nums=seen_receipt_nums, seen_ev_hashes=seen_ev_hashes,
                entry_by_tx_id=entry_by_tx_id, refunded_tx_ids=refunded_tx_ids, sub_dup_pairs=sub_dup_pairs,
                norm_cache=norm_cache, routine_cache=routine_cache, collector=collector,
            )

        # 5. Unexpected bank, transfer, withdrawal, payment-service, and conversion fees
        if tt == "financial_charge" or cat == "Financial Charges":
            missing_orig_ccy += _check_financial_fee(
                e=e, ccy=ccy, subcat=subcat, gross_amt=gross_amt, point_in_time=point_in_time,
                fee_rules=fee_rules, fee_windows=fee_windows, collector=collector,
            )

        # 6. Unusual foreign currency on account (travel- & missing-original-amount-safe)
        p_rule = purpose_rules.get(tx.account_id)
        p_active = bool(p_rule and (not point_in_time or p_rule["confirmed_on"] is None or p_rule["confirmed_on"] <= tx.local_date))
        if tx.purchase_currency and tx.purchase_currency.strip().upper() != ccy:
            p_ccy = tx.purchase_currency.strip().upper()
            if p_ccy not in seen_fx_by_acct[tx.account_id]:
                seen_fx_by_acct[tx.account_id].add(p_ccy)
                exp_travel = in_stay and p_ccy in _COUNTRY_CURRENCIES.get(ctry_lo, frozenset())
                allowed_fx = bool(p_active and p_rule is not None and (p_rule["is_travel_or_multicurrency"] or p_ccy in p_rule["allowed_foreign_currencies"]))
                if not exp_travel and not allowed_fx:
                    orig_s = money_str(_q2_fast(tx.purchase_amount)) if tx.purchase_amount is not None else None
                    if orig_s is None:
                        missing_orig_ccy += 1
                    slot, _ = collector.accept(rule="unusual_foreign_currency_on_account", severity="low", tx_id=tid, local_date_str=tx.local_date.isoformat(), extra_key=p_ccy)
                    if slot is not None:
                        aid, rev, sk = slot
                        oc = f"{orig_s} {p_ccy} -> {money_str(gross_amt)} {ccy}" if orig_s is not None else f"original {p_ccy} amount unrecorded (debited {money_str(gross_amt)} {ccy})"
                        collector.store(sk, _build_alert(
                            aid=aid, rev=rev, rule="unusual_foreign_currency_on_account", severity="low", entry=e,
                            tx_id=tid, ccy=ccy, amount=gross_amt, local_date_str=tx.local_date.isoformat(),
                            explanation=f"First-time {p_ccy} foreign-currency purchase billed to {ccy} account {tx.account_display_name} ({oc}; physical country: {ctry_raw}).",
                            metrics={"purchase_currency": p_ccy, "purchase_amount": orig_s, "purchase_amount_recorded": orig_s is not None, "account_currency": ccy, "account_deduction": money_str(gross_amt), "country": ctry_raw},
                        ))

        # 7. Unusual category for account (respects new accounts, repurposed routines, & owner purpose rules)
        ac_key = (tx.account_id, cat)
        prior_acct_txs, prior_ac_cnt = acct_total_txs[tx.account_id], acct_cat_counts[ac_key]
        if p_active and p_rule is not None and p_rule["allowed_categories"]:
            if cat not in p_rule["allowed_categories"] and ac_key not in acct_cat_accepted and prior_ac_cnt < 3:
                slot, rev_hit = collector.accept(rule="unusual_category_for_account", severity="medium", tx_id=tid, local_date_str=tx.local_date.isoformat(), extra_key=cat)
                if slot is not None:
                    aid, rev, sk = slot
                    allowed = sorted(p_rule["allowed_categories"])
                    collector.store(sk, _build_alert(
                        aid=aid, rev=rev, rule="unusual_category_for_account", severity="medium", entry=e,
                        tx_id=tid, ccy=ccy, amount=gross_amt, local_date_str=tx.local_date.isoformat(),
                        explanation=f"Category '{cat}' recorded on {tx.account_display_name} differs from owner-confirmed purpose categories ({', '.join(allowed)}). Advisory review only — not an accounting restriction.",
                        metrics={"category": cat, "account_display": tx.account_display_name, "rule_basis": "owner_confirmed_account_purpose", "allowed_categories": allowed, "is_accounting_restriction": False},
                    ))
                if rev_hit is not None and rev_hit.category in ("confirmed_legitimate", "false_positive"):
                    acct_cat_accepted.add(ac_key)
        elif (
            "subscription" in f"{e.account.account_name} {e.account.display_name}".lower()
            and cat not in ("Subscriptions", "Financial Charges")
            and prior_acct_txs >= 5
            and acct_cat_counts[(tx.account_id, "Subscriptions")] * 5 >= prior_acct_txs * 4
            and prior_ac_cnt == 0
            and ac_key not in acct_cat_flagged
        ):
            acct_cat_flagged.add(ac_key)
            slot, _ = collector.accept(rule="unusual_category_for_account", severity="medium", tx_id=tid, local_date_str=tx.local_date.isoformat(), extra_key=cat)
            if slot is not None:
                aid, rev, sk = slot
                collector.store(sk, _build_alert(
                    aid=aid, rev=rev, rule="unusual_category_for_account", severity="medium", entry=e,
                    tx_id=tid, ccy=ccy, amount=gross_amt, local_date_str=tx.local_date.isoformat(),
                    explanation=f"First non-subscription category '{cat}' recorded on {tx.account_display_name} after {prior_acct_txs} subscription-focused transactions. Will not repeat if accepted as routine use.",
                    metrics={"category": cat, "account_display": tx.account_display_name, "rule_basis": "established_account_pattern", "prior_account_tx_count": prior_acct_txs, "is_accounting_restriction": False},
                ))
        acct_total_txs[tx.account_id] = prior_acct_txs + 1
        acct_cat_counts[ac_key] = prior_ac_cnt + 1

    # 8. Feature 2-aligned Income-Cycle Category Expenditure Anomalies
    cycle_insuff = _evaluate_income_cycle_anomalies(
        global_cycles=global_cycles, cycle_cat_totals=cycle_cat_totals, cycle_cat_first_date=cycle_cat_first_date,
        cycle_cat_top_entries=cycle_cat_top_entries, cycle_countries=cycle_countries,
        inflation_context=inflation_context, effective_as_of=effective_as_of, collector=collector,
    )

    if insufficient_history or cycle_insuff:
        limitations.append(f"Insufficient historical baseline skipped evaluation on {insufficient_history} purchase(s) and {cycle_insuff} category-cycle series (< required comparable observations).")
    if missing_orig_ccy:
        limitations.append(f"{missing_orig_ccy} foreign-currency record(s) lacked verified original merchant amounts; amounts were kept unrecorded rather than fabricated from account deductions.")
    if unverified_tz:
        limitations.append(f"Skipped {unverified_tz} cross-country statistical duplicate comparison(s) lacking verified timezone/UTC offsets (naive local clocks across countries are not directly comparable).")
    if merchant_window_evictions:
        limitations.append(
            f"Per-merchant rolling baseline heuristic reached its bounded LRU capacity "
            f"({_MAX_MERCHANT_WINDOWS:,} active repeat merchants per currency+country scope) across "
            f"{len(scopes_at_merchant_cap)} scope(s), evicting {merchant_window_evictions:,} merchant window(s) "
            f"({evicted_merchant_return_txs:,} subsequent transaction(s) from {len(evicted_merchants_returned_set):,} "
            f"previously evicted merchant(s) fell back to subcategory/category peer windows)."
        )
    if first_obs_evictions:
        limitations.append(
            f"Bounded single-visit merchant tracking cache ({_MAX_MERCHANT_WINDOWS * 4:,} entries) "
            f"evicted {first_obs_evictions:,} oldest single-visit merchant observation(s); "
            f"revisiting an evicted single-visit merchant requires at least 4 visits instead of 3 to establish a merchant-specific baseline."
        )

    returned = collector.finalize()
    total = collector.total_alerts
    return {
        "feature": "anomaly_detection",
        "as_of_date": effective_as_of.isoformat(),
        "requested_as_of_date": requested_as_of.isoformat(),
        "dataset_verified_cutoff": dataset.as_of_date.isoformat(),
        "as_of_date_exceeds_dataset_cutoff": exceeds_cutoff,
        "evaluation_mode": evaluation_mode,
        "method": "explainable_rules_and_robust_median_mad_iqr",
        "disclaimer": _DISCLAIMER,
        "warnings": warnings,
        "limitations": limitations,
        "summary": {
            "total_alerts": total,
            "unresolved_alerts": collector.unresolved_alerts,
            "reviewed_alerts": total - collector.unresolved_alerts,
            "alerts_returned": len(returned),
            "alerts_truncated": len(returned) < total,
            "max_alerts": max_alerts,
            "by_severity": dict(sorted(collector.by_severity.items())),
            "by_rule": dict(sorted(collector.by_rule.items())),
            "unresolved_by_severity": dict(sorted(collector.unresolved_by_severity.items())),
            "unresolved_by_rule": dict(sorted(collector.unresolved_by_rule.items())),
            "by_review_category": dict(sorted(collector.by_review_category.items())),
            "by_review_status": dict(sorted(collector.by_review_status.items())),
            "review_history_preserved": True,
            "future_reviews_excluded_count": future_reviews_excl,
            "preserved_reviews_outside_current_alerts": max(0, valid_reviews_total - len(collector.matched_review_ints)),
            "insufficient_history_skipped": insufficient_history,
            "context_suppressions": {"planned_or_regime_change": suppressed_planned, "multi_item_grocery_quantity": suppressed_grocery_qty},
            "detection_coverage": {
                "exact_evidence_detection": {
                    "bounded": False,
                    "unique_bank_references_tracked": len(seen_bank_refs),
                    "unique_receipt_numbers_tracked": len(seen_receipt_nums),
                    "unique_evidence_hashes_tracked": len(seen_ev_hashes),
                    "capacity_evictions": 0,
                },
                "merchant_window_heuristic": {
                    "bounded": True,
                    "max_active_windows_per_scope": _MAX_MERCHANT_WINDOWS,
                    "max_first_observation_entries": _MAX_MERCHANT_WINDOWS * 4,
                    "active_windows_total": sum(len(v) for v in merchant_wins.values()),
                    "peak_active_windows_in_single_scope": peak_merchant_windows_in_scope,
                    "scopes_reaching_capacity": sorted(f"{sc_ccy}/{sc_ctry}" for sc_ccy, sc_ctry in scopes_at_merchant_cap),
                    "evicted_merchant_windows": merchant_window_evictions,
                    "evicted_merchant_returns": evicted_merchant_return_txs,
                    "evicted_merchants_returned_unique": len(evicted_merchants_returned_set),
                    "first_observation_evictions": first_obs_evictions,
                    "fallback_behavior": (
                        "Evicted repeat-merchant windows fall back to currency+country+category+subcategory "
                        "(or category) rolling peer windows until 3 new observations rebuild a merchant baseline."
                    ),
                },
                "report_display_cap": {
                    "max_alerts": max_alerts,
                    "total_alerts_detected": total,
                    "alerts_returned": len(returned),
                    "alerts_truncated": len(returned) < total,
                    "summary_counts_complete": True,
                },
            },
        },
        "alerts": returned,
    }
