"""Feature 3 — Subscription Intelligence (`subscriptions.py`).

Detects and analyzes recurring subscriptions across ALL registered and future accounts
(bank accounts, e-wallets, cards, and multi-currency accounts) strictly read-only from canonical
Excel workbooks using exact `Decimal` arithmetic.

Adapts Actual Budget recurring-schedule detection primitives (`actual_forecast_primitives.py`,
MIT-licensed from https://github.com/actualbudget/actual commit `9f48aa39b69ba1c28b1b2124dfa689f04613e4df`)
while avoiding single-payee/single-account merging limitations:
- Distinguishes explicitly recorded subscriptions, owner-confirmed recurring schedules,
  inferred recurring subscriptions, recurring non-subscription expenses, and one-off purchases.
- Preserves distinct subscriptions from the same provider and tracks account migrations
  without splitting a moved subscription.
- Enforces strict point-in-time `as_of_date` isolation (zero leakage of future payments,
  price changes, cancellations, confirmations, refunds, or settlements) without mutating
  canonical transactions or in-memory `ObligationRecord` state.
- Preserves calendar anchors across short months and leap years via Feature 2's `RecurConfig`
  and `get_schedule_dates`, separates active vs potentially lapsed recurring totals from
  historical actual expenditure, and reconciles shared participant splits, advances,
  reimbursements, zero personal costs, price-change attributions, and reviewable overlaps.
"""

from __future__ import annotations

import re
from collections import Counter, defaultdict
from datetime import date, timedelta
from decimal import Decimal, ROUND_HALF_UP
from typing import Any, Callable, Dict, List, Optional, Sequence, Tuple

from ..models import TransactionRecord
from ..money import money_str
from .actual_forecast_primitives import (
    DEFAULT_POSTED_LOOKBACK_DAYS,
    DiscoveredSchedulePattern,
    PostedScheduleTransaction,
    RecurConfig,
    ScheduleObservation,
    ScheduleSpec,
    amounts_match_approx,
    discover_best_schedule_pattern,
    get_schedule_dates,
    is_schedule_occurrence_posted,
    parse_recur_config_dict,
)
from ..numbering import normalize_tx_id
from .dataset import (
    D_ZERO,
    IntelligenceDataset,
    TxEntry,
    TxSpendingEffect,
    classify_tx_spending,
    evaluate_obligation_as_of as _evaluate_obligation_as_of,
    median_decimal,
    normalize_key,
    pct,
    q2,
    q2_fast as _q2_fast,
)
from .fava_primitives import ONE_DAY

# Cadence definitions: (name, nominal_days, min_days, max_days, monthly_multiplier, annual_multiplier)
_CADENCE_SPECS: List[Tuple[str, int, int, int, Decimal, Decimal]] = [
    ("weekly", 7, 5, 9, Decimal("52") / Decimal("12"), Decimal("52")),
    ("biweekly", 14, 12, 17, Decimal("26") / Decimal("12"), Decimal("26")),
    ("monthly", 30, 25, 35, Decimal("1"), Decimal("12")),
    ("quarterly", 91, 80, 102, Decimal("1") / Decimal("3"), Decimal("4")),
    ("semiannual", 182, 165, 200, Decimal("1") / Decimal("6"), Decimal("2")),
    ("annual", 365, 345, 385, Decimal("1") / Decimal("12"), Decimal("1")),
]
_CADENCE_BY_NAME = {spec[0]: spec for spec in _CADENCE_SPECS}

_CADENCE_TO_RECUR: Dict[str, Tuple[str, int]] = {
    "weekly": ("weekly", 1),
    "biweekly": ("weekly", 2),
    "monthly": ("monthly", 1),
    "quarterly": ("monthly", 3),
    "semiannual": ("monthly", 6),
    "annual": ("yearly", 1),
}

# Categories never inferred as confirmed subscriptions when recorded as generic `purchase`
_NON_SUBSCRIPTION_PURCHASE_CATEGORIES = frozenset(
    {
        "Basic Needs", "Dining", "Housing", "Transportation", "Travel", "Health",
        "Fitness", "Clothing", "Personal Care", "Gifts", "Financial Charges",
        "Refundable Deposits", "Transfers", "Loans", "Income", "Refunds", "Shared Payments",
    }
)
# Variable-spend categories excluded from auto-projecting as fixed recurring bills in Feature 2
_VARIABLE_ONLY_CATEGORIES = frozenset({"Basic Needs", "Dining", "Gifts", "Clothing", "Travel"})
_COMPLETED_STATUSES = frozenset({"cancelled", "canceled", "ended", "completed", "inactive", "stopped", "paid", "settled"})

_DEFAULT_UPCOMING_DAYS = 7  # Matches Actual Budget DEFAULT_UPCOMING_SCHEDULE_DAYS
_MAX_PAYMENT_HISTORY = 240  # Bounded per-subscription payment history in JSON export
_MAX_EVIDENCE_REFS = 24

_PERIOD_TAG_RE = re.compile(
    r"\s*[-–(]\s*(?:jan|feb|mar|apr|may|jun|jul|aug|sep|oct|nov|dec)[a-z]*\s+\d{4}\s*\)?$",
    re.IGNORECASE,
)
_ISO_TAG_RE = re.compile(r"\s*#?\d{4}-\d{2}(?:-\d{2})?$")
_SHARE_TAG_RE = re.compile(r"\s*\((?:my share|[^()]{1,40}'s share)\)\s*$", re.IGNORECASE)
_PLAN_SCOPE_RE = re.compile(r"\b(individual|family|student|duo|shared|team|enterprise)\b", re.IGNORECASE)
_PLAN_TIER_RE = re.compile(
    r"\b(individual|family|student|duo|shared|pro|plus|premium|basic|standard|team|enterprise|ultra|max|starter|\d+(?:gb|tb))\b",
    re.IGNORECASE,
)
_PERIOD_HINT_RE = re.compile(r"\b(weekly|biweekly|monthly|quarterly|semiannual|semi-annual|annual|yearly)\b", re.IGNORECASE)
_PROMO_HINT_RE = re.compile(r"\b(promo|promotional|intro|introductory|discount|offer|coupon)\b", re.IGNORECASE)
_TRIAL_HINT_RE = re.compile(r"\b(trial|free trial)\b", re.IGNORECASE)

_GENERIC_NAME_STOPWORDS = frozenset(
    {
        "plan", "subscription", "monthly", "annual", "yearly", "weekly", "quarterly",
        "inc", "com", "the", "and", "of", "for", "my", "ltd", "llc", "sdn", "bhd", "co",
        "service", "services", "app", "online", "billing", "payment", "pay", "charge",
        "individual", "family", "student", "shared", "duo", "pro", "plus", "premium",
        "basic", "standard", "team", "enterprise", "store", "digital", "membership",
        "intro", "introductory", "promo", "promotional", "trial", "free", "discount",
        "offer", "coupon", "renewal", "renew", "upgrade",
    }
)


def _is_subscription_account(account_name: str, display_name: str) -> bool:
    return "subscription" in f"{account_name} {display_name}".lower()


def _parse_optional_iso_date(raw: Any) -> Optional[date]:
    if raw is None:
        return None
    if isinstance(raw, date):
        return raw
    text = str(raw).strip()
    if not text:
        return None
    try:
        return date.fromisoformat(text)
    except ValueError:
        return None


def _parse_optional_money(raw: Any) -> Optional[Decimal]:
    if raw is None or isinstance(raw, bool):
        return None
    if isinstance(raw, str) and not raw.strip():
        return None
    try:
        return q2(raw)
    except Exception:
        return None


def _recur_config_cadence_metrics(rc: RecurConfig) -> Tuple[int, Decimal, Decimal]:
    """Return `(nominal_days, monthly_multiplier, annual_multiplier)` for any Feature 2 `RecurConfig`."""
    iv = Decimal(rc.interval)
    if rc.frequency == "daily":
        ann = Decimal("365") / iv
        return rc.interval, ann / Decimal("12"), ann
    if rc.frequency == "weekly":
        ann = Decimal("52") / iv
        return 7 * rc.interval, ann / Decimal("12"), ann
    if rc.frequency == "monthly":
        nom = 91 if rc.interval == 3 else (182 if rc.interval == 6 else (365 if rc.interval == 12 else 30 * rc.interval))
        return nom, Decimal("1") / iv, Decimal("12") / iv
    return 365 * rc.interval, Decimal("1") / (Decimal("12") * iv), Decimal("1") / iv


def _serialize_recur_config(rc: RecurConfig) -> Dict[str, Any]:
    return {
        "frequency": rc.frequency,
        "start": rc.start.isoformat(),
        "interval": rc.interval,
        "day_of_month": rc.day_of_month,
        "end_mode": rc.end_mode,
        "end_date": rc.end_date.isoformat() if rc.end_date else None,
        "end_occurrences": rc.end_occurrences,
        "skip_weekend": rc.skip_weekend,
        "weekend_solve_mode": rc.weekend_solve_mode,
        "holidays": [h.isoformat() for h in rc.holidays],
    }


def match_renewal_payments_to_invoices(
    invoices: Sequence[Dict[str, Any]],
    payments: Sequence[Dict[str, Any]],
    *,
    currency: Optional[str] = None,
) -> Dict[str, Any]:
    """Match renewal payments (including late retries after next invoice generation) to their actual
    billing-period invoices and flag duplicate invoices for the same renewal period (Scenarios 077, 079).

    Adapted conceptually from Kill Bill's invoice/payment allocation lifecycle (Apache-2.0 reference;
    independently implemented offline with exact Decimal arithmetic).
    """
    parsed_invs: List[Dict[str, Any]] = []
    for idx, raw_inv in enumerate(invoices):
        if not isinstance(raw_inv, dict):
            continue
        inv_id = str(raw_inv.get("invoice_id") or f"INV-{idx + 1:03d}").strip()
        inv_ccy = str(raw_inv.get("currency") or currency or "").strip().upper() or None
        ps = _parse_optional_iso_date(raw_inv.get("billing_period_start") or raw_inv.get("period_start"))
        pe = _parse_optional_iso_date(raw_inv.get("billing_period_end") or raw_inv.get("period_end"))
        due = _parse_optional_iso_date(raw_inv.get("due_date") or raw_inv.get("issued_date"))
        amt = q2(raw_inv.get("amount") or D_ZERO, currency=inv_ccy)
        parsed_invs.append(
            {
                "invoice_id": inv_id,
                "currency": inv_ccy,
                "billing_period_start": ps,
                "billing_period_end": pe,
                "due_date": due,
                "amount": amt,
                "paid_amount": D_ZERO,
                "matched_payment_ids": [],
                "failed_payment_ids": [],
                "status": "open",
            }
        )

    parsed_invs.sort(
        key=lambda x: (
            x["billing_period_start"] or x["due_date"] or date.max,
            x["billing_period_end"] or date.max,
            x["invoice_id"],
        )
    )

    # Scenario 079: Detect duplicate invoices targeting the same renewal billing period
    by_period_key: Dict[Tuple[Optional[date], Optional[date]], List[Dict[str, Any]]] = defaultdict(list)
    for inv in parsed_invs:
        if inv["billing_period_start"] is not None or inv["billing_period_end"] is not None:
            by_period_key[(inv["billing_period_start"], inv["billing_period_end"])].append(inv)

    duplicate_invoice_groups: List[Dict[str, Any]] = []
    duplicate_inv_ids: set[str] = set()
    for (ps, pe), grp in sorted(by_period_key.items(), key=lambda kv: (kv[0][0] or date.max, kv[0][1] or date.max)):
        if len(grp) >= 2:
            ids = [g["invoice_id"] for g in grp]
            duplicate_inv_ids.update(ids)
            duplicate_invoice_groups.append(
                {
                    "billing_period_start": ps.isoformat() if ps else None,
                    "billing_period_end": pe.isoformat() if pe else None,
                    "invoice_ids": ids,
                    "amounts": [money_str(g["amount"], currency=g["currency"]) for g in grp],
                    "requires_owner_review": True,
                    "reason": (
                        f"{len(grp)} invoices ({', '.join(ids)}) cover the same renewal billing period "
                        f"{ps.isoformat() if ps else '?'}..{pe.isoformat() if pe else '?'}; "
                        "flagged as ambiguous and deduplicated in recurring forecasts."
                    ),
                }
            )

    failed_attempts: List[Dict[str, Any]] = []
    unmatched_payments: List[Dict[str, Any]] = []
    inv_by_id = {inv["invoice_id"]: inv for inv in parsed_invs}

    def _pay_sort_key(p: Dict[str, Any]) -> Tuple[date, str]:
        pd = _parse_optional_iso_date(p.get("date") or p.get("local_date")) or date.max
        pid = str(p.get("transaction_id") or p.get("payment_id") or "")
        return (pd, pid)

    for raw_pay in sorted((p for p in payments if isinstance(p, dict)), key=_pay_sort_key):
        pid = str(raw_pay.get("transaction_id") or raw_pay.get("payment_id") or "").strip() or "PAY"
        p_ccy = str(raw_pay.get("currency") or currency or "").strip().upper() or None
        p_date = _parse_optional_iso_date(raw_pay.get("date") or raw_pay.get("local_date"))
        p_amt = q2(raw_pay.get("amount") or D_ZERO, currency=p_ccy)
        p_status = str(raw_pay.get("status") or "posted").strip().lower()
        target_inv_id = str(raw_pay.get("invoice_id") or "").strip() or None
        p_ps = _parse_optional_iso_date(raw_pay.get("billing_period_start") or raw_pay.get("period_start"))
        p_pe = _parse_optional_iso_date(raw_pay.get("billing_period_end") or raw_pay.get("period_end"))

        if p_status in ("failed", "declined", "rejected", "returned", "reversed"):
            failed_attempts.append(
                {
                    "payment_id": pid,
                    "date": p_date.isoformat() if p_date else None,
                    "amount": money_str(p_amt, currency=p_ccy),
                    "status": p_status,
                    "invoice_id": target_inv_id,
                }
            )
            if target_inv_id and target_inv_id in inv_by_id:
                inv_by_id[target_inv_id]["failed_payment_ids"].append(pid)
            continue

        # Scenario 077: Match successful payment/retry to its exact billing-period invoice
        chosen: Optional[Dict[str, Any]] = None
        if target_inv_id and target_inv_id in inv_by_id:
            chosen = inv_by_id[target_inv_id]
        elif p_ps is not None or p_pe is not None:
            for inv in parsed_invs:
                if inv["status"] != "paid" and inv["billing_period_start"] == p_ps and inv["billing_period_end"] == p_pe:
                    chosen = inv
                    break
        if chosen is None:
            # FIFO oldest unpaid invoice whose remaining balance matches payment amount
            for inv in parsed_invs:
                rem = q2(inv["amount"] - inv["paid_amount"], currency=inv["currency"])
                if rem > D_ZERO and rem == p_amt:
                    chosen = inv
                    break
        if chosen is None:
            for inv in parsed_invs:
                rem = q2(inv["amount"] - inv["paid_amount"], currency=inv["currency"])
                if rem > D_ZERO:
                    chosen = inv
                    break

        if chosen is None:
            unmatched_payments.append(
                {
                    "payment_id": pid,
                    "date": p_date.isoformat() if p_date else None,
                    "amount": money_str(p_amt, currency=p_ccy),
                    "reason": "no_open_invoice_found",
                }
            )
            continue

        chosen["paid_amount"] = q2(chosen["paid_amount"] + p_amt, currency=chosen["currency"])
        chosen["matched_payment_ids"].append(pid)
        chosen["status"] = "paid" if chosen["paid_amount"] >= chosen["amount"] else "partial"

    serialized_invs = [
        {
            "invoice_id": inv["invoice_id"],
            "currency": inv["currency"],
            "billing_period_start": inv["billing_period_start"].isoformat() if inv["billing_period_start"] else None,
            "billing_period_end": inv["billing_period_end"].isoformat() if inv["billing_period_end"] else None,
            "due_date": inv["due_date"].isoformat() if inv["due_date"] else None,
            "amount": money_str(inv["amount"], currency=inv["currency"]),
            "paid_amount": money_str(inv["paid_amount"], currency=inv["currency"]),
            "remaining_amount": money_str(max(D_ZERO, q2(inv["amount"] - inv["paid_amount"], currency=inv["currency"])), currency=inv["currency"]),
            "status": inv["status"],
            "matched_payment_ids": list(inv["matched_payment_ids"]),
            "failed_payment_ids": list(inv["failed_payment_ids"]),
            "is_duplicate_period_invoice": inv["invoice_id"] in duplicate_inv_ids,
        }
        for inv in parsed_invs
    ]

    unique_period_count = len(by_period_key) if by_period_key else len(parsed_invs)
    return {
        "invoices": serialized_invs,
        "failed_attempts": failed_attempts,
        "unmatched_payments": unmatched_payments,
        "duplicate_invoice_ambiguity": bool(duplicate_invoice_groups),
        "duplicate_invoice_groups": duplicate_invoice_groups,
        "requires_owner_review": bool(duplicate_invoice_groups or unmatched_payments),
        "deduplicated_renewal_period_count": unique_period_count,
    }


def _clean_text_cached(raw: str, cache: Dict[str, Tuple[str, str]]) -> Tuple[str, str]:
    hit = cache.get(raw)
    if hit is not None:
        return hit
    s = raw.strip()
    if s:
        s = _SHARE_TAG_RE.sub("", s).strip()
        s = _PERIOD_TAG_RE.sub("", s).strip()
        s = _ISO_TAG_RE.sub("", s).strip() or raw.strip()
    key = normalize_key(s) or normalize_key(raw)
    res = (key, s)
    cache[raw] = res
    return res


def _primary_item_description(tx: TransactionRecord) -> Tuple[str, Optional[str]]:
    if not tx.items:
        return "", None
    for it in tx.items:
        if (it.category or "").strip() == "Subscriptions":
            return (it.description or "").strip(), (it.product_key.strip() if it.product_key else None)
    for it in tx.items:
        if (it.category or "").strip() != "Shared Payments":
            return (it.description or "").strip(), (it.product_key.strip() if it.product_key else None)
    it0 = tx.items[0]
    return (it0.description or "").strip(), (it0.product_key.strip() if it0.product_key else None)


def _extract_plan_and_period_hints(text: str) -> Tuple[Optional[str], Optional[str], Optional[str], frozenset[str]]:
    """Extract `(inferred_plan, plan_scope, period_hint, plan_tier_token_set)` strictly as unverified text hints."""
    if not text:
        return None, None, None, frozenset()
    m_scope = _PLAN_SCOPE_RE.search(text)
    tier_matches = [m.group(1) for m in _PLAN_TIER_RE.finditer(text)]
    m_per = _PERIOD_HINT_RE.search(text)
    scope = m_scope.group(1).lower() if m_scope else None
    tier = tier_matches[0].title() if tier_matches else None
    tier_set = frozenset(t.lower() for t in tier_matches)
    per = m_per.group(1).lower().replace("-", "") if m_per else None
    if per == "yearly":
        per = "annual"
    return tier, scope, per, tier_set


def _next_renewal_date(
    last_date: date,
    cadence: str,
    *,
    anchor_day: Optional[int] = None,
    start_date: Optional[date] = None,
    recur_config: Optional[RecurConfig] = None,
    observed_interval_days: Optional[int] = None,
) -> Optional[date]:
    """Compute the next expected renewal date strictly after `last_date`.

    Reuses Feature 2's `RecurConfig` and `get_schedule_dates()` (Actual Budget adaptation):
    - Never uses fixed 91-day or 182-day offsets for calendar quarterly/semiannual schedules.
    - Preserves calendar anchors across short months (Jan 31 -> Feb 28 -> Mar 31;
      Jan 31 -> Apr 30 -> Jul 31) and leap years (Feb 29 -> Feb 28 -> ... -> Feb 29).
    - Honors explicit `end_mode` (`on_date` / `after_n_occurrences`) and weekend shifting.
    - Returns `None` for unknown/irregular cadences or ended schedules.
    """
    next_window_start = last_date + ONE_DAY if last_date < date.max else None
    if next_window_start is None:
        return None

    if recur_config is not None:
        dates = get_schedule_dates(recur_config, start=next_window_start, count=1)
        return dates[0] if dates else None

    if observed_interval_days is not None and observed_interval_days > 0:
        if last_date > date.max - timedelta(days=observed_interval_days):
            return None
        return last_date + timedelta(days=observed_interval_days)

    recur_spec = _CADENCE_TO_RECUR.get(cadence)
    if recur_spec is None:
        return None
    freq, iv = recur_spec
    base_start = start_date or last_date
    dom: Optional[int] = (anchor_day if anchor_day is not None else base_start.day) if freq in ("monthly", "yearly") else None
    rc = RecurConfig(frequency=freq, start=base_start, interval=iv, day_of_month=dom)
    dates = get_schedule_dates(rc, start=next_window_start, count=1)
    return dates[0] if dates else None


def _meaningful_tokens(key: str) -> set[str]:
    return {t for t in key.split("_") if len(t) >= 3 and t not in _GENERIC_NAME_STOPWORDS}


def _index_advance_settlements(
    entries: Sequence[TxEntry],
    as_of: date,
) -> Dict[str, List[Tuple[str, Decimal]]]:
    adv_by_tx: Dict[str, List[Tuple[str, Decimal]]] = {}
    for e in entries:
        obs = e.tx.obligations
        if not obs:
            continue
        for ob in obs:
            if ob.obligation_type != "advance_held" or not ob.settlements:
                continue
            seen_s: set[str] = set()
            for s in ob.settlements:
                sd = _parse_optional_iso_date(s.local_date)
                if sd is not None and sd <= as_of and s.settlement_tx_id:
                    k = normalize_tx_id(str(s.settlement_tx_id))
                    if k in seen_s:
                        continue
                    seen_s.add(k)
                    adv_by_tx.setdefault(k, []).append((ob.counterparty, q2(s.amount)))
    return adv_by_tx


def _extract_tx_participants(
    tx: TransactionRecord,
    adv_links: Sequence[Tuple[str, Decimal]],
) -> Tuple[str, ...]:
    names: set[str] = set()
    tx_ccy = tx.currency.upper()
    for ob in tx.obligations:
        if ob.obligation_type in ("subscription_shared", "receivable_shared", "payable_shared") and ob.currency.upper() == tx_ccy:
            cp = ob.counterparty.strip()
            if cp:
                names.add(cp)
    for cp, _ in adv_links:
        cp_c = cp.strip()
        if cp_c:
            names.add(cp_c)
    return tuple(sorted(names))


def _verified_pre_tax_and_tax(tx: TransactionRecord) -> Tuple[Optional[Decimal], Optional[Decimal], Decimal, Decimal]:
    disc = q2(tx.receipt_discount_total)
    fee = q2(tx.receipt_service_charge)
    if tx.items:
        item_disc = sum((q2(it.discount_amount) for it in tx.items), D_ZERO)
        item_fee = sum((q2(it.service_charge_amount) for it in tx.items), D_ZERO)
        if disc == D_ZERO and item_disc > D_ZERO:
            disc = q2(item_disc)
        if fee == D_ZERO and item_fee > D_ZERO:
            fee = q2(item_fee)

    sub = q2(tx.receipt_subtotal) if tx.receipt_subtotal is not None else None
    tax = q2(tx.receipt_tax_total) if tx.receipt_tax_total is not None else None
    if (sub is None or tax is None) and tx.items:
        all_pre = all(it.pre_tax_price is not None for it in tx.items)
        all_tax = all(it.tax_amount is not None and it.tax_mode != "unknown" for it in tx.items)
        if sub is None and all_pre:
            sub = q2(sum((q2(it.pre_tax_price) for it in tx.items if it.pre_tax_price is not None), D_ZERO))
        if tax is None and all_tax:
            tax = q2(sum((q2(it.tax_amount) for it in tx.items if it.tax_amount is not None), D_ZERO))
    return sub, tax, disc, fee


def _effective_fx_rate(tx: TransactionRecord, gross: Decimal) -> Optional[Decimal]:
    if not tx.purchase_currency or tx.purchase_currency.strip().upper() == tx.currency.strip().upper():
        return None
    if tx.purchase_amount is not None and q2(tx.purchase_amount) > D_ZERO:
        if tx.exchange_rate is not None and tx.exchange_rate > D_ZERO:
            return tx.exchange_rate.quantize(Decimal("0.0001"), rounding=ROUND_HALF_UP)
        return (gross / q2(tx.purchase_amount)).quantize(Decimal("0.0001"), rounding=ROUND_HALF_UP)
    return None


def _date_ranges_overlap(dates_a: Sequence[date], dates_b: Sequence[date]) -> bool:
    if not dates_a or not dates_b:
        return False
    return not (max(dates_a) < min(dates_b) or max(dates_b) < min(dates_a))


def _split_provider_bucket(
    provider_key: str,
    provider_display: str,
    bucket: List[TxEntry],
    adv_by_tx: Dict[str, List[Tuple[str, Decimal]]],
    text_cache: Dict[str, Tuple[str, str]],
    *,
    allow_tier_split: bool = True,
    has_product_keys: Optional[bool] = None,
    has_obligations_or_adv: Optional[bool] = None,
) -> List[Tuple[str, str, List[TxEntry], bool, List[str]]]:
    """Separate distinct subscriptions sharing one merchant/provider without merging unrelated plans.

    Merges sequential plan upgrades (e.g., iCloud+ 50GB -> 200GB) via connected-component
    token/time checks while splitting concurrent plans, disjoint products, distinct concurrent
    participant cohorts, and interleaved price tiers under ambiguous generic merchant labels.
    """
    if len(bucket) <= 1:
        return [(provider_key, provider_display, bucket, False, [])]

    # Step 1: Partition by explicit canonical `product_key` if populated on any entry
    if has_product_keys is None:
        has_product_keys = any(it.product_key for e in bucket for it in e.tx.items)
    if has_product_keys:
        prod_groups: Dict[str, List[TxEntry]] = defaultdict(list)
        explicit_pkeys: set[str] = set()
        for e in bucket:
            _, pk = _primary_item_description(e.tx)
            if pk:
                n_pk = normalize_key(pk)
                explicit_pkeys.add(n_pk)
                prod_groups[n_pk].append(e)
            else:
                prod_groups[""].append(e)
        stage1: List[Tuple[str, str, List[TxEntry]]] = []
        if len(explicit_pkeys) >= 2 or (explicit_pkeys and "" in prod_groups):
            for pk_key, ents in sorted(prod_groups.items()):
                if pk_key:
                    item_desc, _ = _primary_item_description(ents[-1].tx)
                    _, clean_desc = _clean_text_cached(item_desc or ents[-1].tx.title or provider_display, text_cache)
                    disp = clean_desc if provider_display.lower() in clean_desc.lower() else f"{provider_display} — {clean_desc}"
                    stage1.append((f"{provider_key}__{pk_key}" if pk_key != provider_key else pk_key, disp, ents))
                else:
                    stage1.append((provider_key, provider_display, ents))
        else:
            stage1.append((provider_key, provider_display, bucket))
    else:
        stage1 = [(provider_key, provider_display, bucket)]

    # Step 2: Partition distinct product descriptors / scopes / periods, merging sequential upgrades
    # on the same product root (non-disjoint or empty-subset tokens & non-overlapping dates).
    stage2: List[Tuple[str, str, List[TxEntry]]] = []
    prov_toks = _meaningful_tokens(provider_key)
    for base_key, base_disp, ents in stage1:
        if len(ents) <= 1:
            stage2.append((base_key, base_disp, ents))
            continue

        # Fast-path: if every entry shares identical (title, first item description), skip regex parsing
        first_tx = ents[0].tx
        first_sig = (first_tx.title, first_tx.items[0].description if first_tx.items else "")
        if all(
            e.tx.title == first_sig[0]
            and (e.tx.items[0].description if e.tx.items else "") == first_sig[1]
            and len(e.tx.items) <= 1
            for e in ents
        ):
            stage2.append((base_key, base_disp, ents))
            continue

        by_variant: Dict[str, List[TxEntry]] = defaultdict(list)
        variant_disp: Dict[str, str] = {}
        variant_tokens: Dict[str, set[str]] = {}
        for e in ents:
            tx = e.tx
            item_desc, _ = _primary_item_description(tx)
            spec_raw = item_desc or tx.title or tx.merchant or ""
            s_key, s_clean = _clean_text_cached(spec_raw, text_cache)
            _, scope, per_hint, _ = _extract_plan_and_period_hints(f"{tx.title or ''} {item_desc}")
            core_toks = _meaningful_tokens(s_key) - prov_toks
            sig_parts = sorted(core_toks)
            if scope:
                sig_parts.append(f"scope_{scope}")
            if per_hint:
                sig_parts.append(f"per_{per_hint}")
            v_sig = "_".join(sig_parts) if sig_parts else base_key
            by_variant[v_sig].append(e)
            variant_disp[v_sig] = s_clean or base_disp
            variant_tokens[v_sig] = core_toks

        if len(by_variant) <= 1:
            stage2.append((base_key, base_disp, ents))
            continue

        var_keys = sorted(by_variant.keys())
        parent = list(range(len(var_keys)))

        def _find(x: int) -> int:
            while parent[x] != x:
                parent[x] = parent[parent[x]]
                x = parent[x]
            return x

        for i in range(len(var_keys)):
            di = [x.tx.local_date for x in by_variant[var_keys[i]]]
            ti = variant_tokens[var_keys[i]]
            for j in range(i + 1, len(var_keys)):
                dj = [x.tx.local_date for x in by_variant[var_keys[j]]]
                tj = variant_tokens[var_keys[j]]
                # Merge non-overlapping sequential transitions (e.g. Promo->Regular, Monthly->Annual,
                # iCloud+ 50GB->200GB), while keeping disjoint products (iCloud+ vs Music) separate!
                same_root = (not ti or not tj) or bool(ti & tj)
                if same_root and not _date_ranges_overlap(di, dj):
                    ri, rj = _find(i), _find(j)
                    if ri != rj:
                        parent[rj] = ri

        comps: Dict[int, List[str]] = defaultdict(list)
        for idx_v, vk in enumerate(var_keys):
            comps[_find(idx_v)].append(vk)

        if len(comps) <= 1:
            stage2.append((base_key, base_disp, ents))
        else:
            for comp_vks in comps.values():
                c_ents: List[TxEntry] = []
                for vk in comp_vks:
                    c_ents.extend(by_variant[vk])
                c_ents.sort(key=lambda x: (x.tx.local_date, x.tx.ordering_time_key(), x.tx.transaction_id))
                latest_vk = max(comp_vks, key=lambda vk: by_variant[vk][-1].tx.local_date)
                v_clean = variant_disp[latest_vk]
                disp = v_clean if base_disp.lower() in v_clean.lower() else f"{base_disp} — {v_clean}"
                skey = f"{base_key}__{latest_vk}" if latest_vk != base_key else base_key
                stage2.append((skey, disp, c_ents))

    # Step 3: Split concurrent distinct shared-participant cohorts (keep sequential participant changes intact!)
    stage3: List[Tuple[str, str, List[TxEntry]]] = []
    for skey, disp, ents in stage2:
        if len(ents) <= 1 or has_obligations_or_adv is False or (
            has_obligations_or_adv is None and not any(e.tx.obligations or normalize_tx_id(e.tx.transaction_id) in adv_by_tx for e in ents)
        ):
            stage3.append((skey, disp, ents))
            continue
        by_cohort: Dict[Tuple[str, ...], List[TxEntry]] = defaultdict(list)
        for e in ents:
            by_cohort[_extract_tx_participants(e.tx, adv_by_tx.get(normalize_tx_id(e.tx.transaction_id), ()))].append(e)
        if len(by_cohort) <= 1:
            stage3.append((skey, disp, ents))
            continue
        cohorts = sorted(by_cohort.keys())
        cohorts_overlap = any(
            _date_ranges_overlap(
                [x.tx.local_date for x in by_cohort[cohorts[i]]],
                [x.tx.local_date for x in by_cohort[cohorts[j]]],
            )
            for i in range(len(cohorts))
            for j in range(i + 1, len(cohorts))
        )
        if not cohorts_overlap:
            stage3.append((skey, disp, ents))
        else:
            for coh in cohorts:
                c_ents = by_cohort[coh]
                if coh:
                    c_key = f"{skey}__shared_{normalize_key('_'.join(coh))}"
                    c_disp = f"{disp} (Shared: {', '.join(coh)})"
                else:
                    c_key = f"{skey}__individual"
                    c_disp = f"{disp} (Individual)"
                stage3.append((c_key, c_disp, c_ents))

    # Step 3b: Distinguish concurrent multi-account duplicate subscriptions from genuine account migrations!
    # Non-overlapping account ranges (e.g., Bank A Jan-Feb -> Bank B Mar-Apr) stay ONE migrated subscription;
    # overlapping multi-account streams (>= 2 charges each) split so duplicates across accounts are detected!
    stage3b: List[Tuple[str, str, List[TxEntry]]] = []
    for skey, disp, ents in stage3:
        if not allow_tier_split or len(ents) < 4:
            stage3b.append((skey, disp, ents))
            continue
        first_aid = ents[0].account.account_id
        if all(e.account.account_id == first_aid for e in ents):
            stage3b.append((skey, disp, ents))
            continue
        by_acct: Dict[str, List[TxEntry]] = defaultdict(list)
        for e in ents:
            by_acct[e.account.account_id].append(e)
        multi_accts = [aid for aid, a_ents in by_acct.items() if len(a_ents) >= 2]
        accts_overlap = len(multi_accts) >= 2 and any(
            _date_ranges_overlap(
                [x.tx.local_date for x in by_acct[multi_accts[i]]],
                [x.tx.local_date for x in by_acct[multi_accts[j]]],
            )
            for i in range(len(multi_accts))
            for j in range(i + 1, len(multi_accts))
        )
        if not accts_overlap:
            stage3b.append((skey, disp, ents))
        else:
            for aid in sorted(by_acct):
                a_ents = by_acct[aid]
                a_disp = a_ents[-1].account.display_name
                stage3b.append((f"{skey}__{normalize_key(aid)}", f"{disp} [{a_disp}]", a_ents))

    # Step 4: Detect concurrent interleaved amount tiers under an identical ambiguous merchant label
    final_groups: List[Tuple[str, str, List[TxEntry], bool, List[str]]] = []
    for skey, disp, ents in stage3b:
        if not allow_tier_split or len(ents) < 4:
            final_groups.append((skey, disp, ents, False, []))
            continue
        amt_counts = Counter(_q2_fast(e.tx.verified_total) for e in ents)
        if sum(1 for c in amt_counts.values() if c >= 2) < 2 and len(amt_counts) > 6:
            final_groups.append((skey, disp, ents, False, []))
            continue

        clusters: List[Tuple[Decimal, List[TxEntry]]] = []
        too_many = False
        for e in ents:
            amt = _q2_fast(e.tx.verified_total)
            placed = False
            for rep_amt, c_list in clusters:
                tol = max(q2(rep_amt * Decimal("0.25")), Decimal("1.00"))
                if abs(amt - rep_amt) <= tol or amounts_match_approx(rep_amt, amt):
                    c_list.append(e)
                    placed = True
                    break
            if not placed:
                clusters.append((amt, [e]))
                if len(clusters) > 6:
                    too_many = True
                    break
        if too_many or len(clusters) <= 1:
            final_groups.append((skey, disp, ents, False, []))
            continue

        multi_clusters = [(a, cl) for a, cl in clusters if len(cl) >= 2]
        interleaved = len(multi_clusters) >= 2 and any(
            _date_ranges_overlap(
                [x.tx.local_date for x in multi_clusters[i][1]],
                [x.tx.local_date for x in multi_clusters[j][1]],
            )
            for i in range(len(multi_clusters))
            for j in range(i + 1, len(multi_clusters))
        )
        if not interleaved:
            final_groups.append((skey, disp, ents, False, []))
        else:
            clusters.sort(key=lambda item: item[0])
            for tier_idx, (rep_amt, cl) in enumerate(clusters, start=1):
                t_key = f"{skey}__tier_{tier_idx}_{normalize_key(money_str(rep_amt))}"
                t_disp = f"{disp} (~{money_str(rep_amt)} {cl[-1].tx.currency.upper()})"
                final_groups.append(
                    (
                        t_key,
                        t_disp,
                        cl,
                        True,
                        [
                            f"Ambiguous merchant label '{disp}' had {len(clusters)} concurrent interleaved "
                            "amount streams; split into separate review candidates rather than merging."
                        ],
                    )
                )

    return final_groups


def _collect_owner_configured_entries(
    dataset: IntelligenceDataset,
    *,
    currency: Optional[str],
    effective_as_of: date,
) -> List[Dict[str, Any]]:
    """Load owner-confirmed subscriptions & recurring schedules valid as of `effective_as_of`."""
    raw_items: List[Tuple[str, Any]] = []
    for item in dataset.config.get("subscriptions") or ():
        raw_items.append(("subscription_config", item))
    for item in dataset.config.get("recurring_schedules") or ():
        raw_items.append(("recurring_schedule", item))
    for item in dataset.config.get("future_commitments") or ():
        if isinstance(item, dict) and isinstance(item.get("recurrence"), dict):
            raw_items.append(("recurring_schedule", item))

    ccy_filter = currency.upper().strip() if currency else None
    parsed: List[Dict[str, Any]] = []
    seen_ids: set[Tuple[str, str]] = set()

    for idx, (src_kind, raw) in enumerate(raw_items):
        if not isinstance(raw, dict):
            continue
        ccy = str(raw.get("currency") or "").strip().upper()
        if not ccy or (ccy_filter and ccy != ccy_filter):
            continue
        confirmed_on = _parse_optional_iso_date(raw.get("confirmed_on") or raw.get("added_date"))
        if confirmed_on is not None and confirmed_on > effective_as_of:
            continue

        cfg_id = str(raw.get("subscription_id") or raw.get("schedule_id") or raw.get("service_key") or f"cfg_{idx + 1}").strip()
        skey = normalize_key(raw.get("service_key") or raw.get("subscription_id") or raw.get("name") or raw.get("service") or cfg_id)
        if not skey:
            continue
        dedup_k = (ccy, cfg_id.lower())
        if dedup_k in seen_ids:
            continue
        seen_ids.add(dedup_k)

        # Scenario 075: Effective-dated schedule_rule_history
        schedule_rule_history: List[Dict[str, Any]] = []
        eff_rc_source = raw.get("recurrence") or raw
        eff_cad_raw = raw.get("cadence")
        raw_srh = raw.get("schedule_rule_history")
        if isinstance(raw_srh, (list, tuple)):
            best_sr_d: Optional[date] = None
            for sr in raw_srh:
                if not isinstance(sr, dict):
                    continue
                eff_d = _parse_optional_iso_date(sr.get("effective_date"))
                sr_rc, sr_cad = parse_recur_config_dict(sr.get("recurrence") or sr)
                if eff_d is not None and eff_d <= effective_as_of:
                    schedule_rule_history.append(
                        {
                            "effective_date": eff_d.isoformat(),
                            "cadence": str(sr.get("cadence") or sr_cad or (sr_rc.frequency if sr_rc else "")).strip().lower() or None,
                            "recurrence_rule": _serialize_recur_config(sr_rc) if sr_rc is not None else None,
                        }
                    )
                    if best_sr_d is None or eff_d >= best_sr_d:
                        best_sr_d = eff_d
                        eff_rc_source = sr.get("recurrence") or sr
                        if sr.get("cadence"):
                            eff_cad_raw = sr.get("cadence")
            schedule_rule_history.sort(key=lambda x: x["effective_date"])

        rc, cad_from_rc = parse_recur_config_dict(eff_rc_source)
        cad_explicit = str(eff_cad_raw or cad_from_rc or "").strip().lower() or None
        if cad_from_rc is not None and (not cad_explicit or cad_explicit not in _CADENCE_BY_NAME):
            cad_explicit = cad_from_rc
        elif cad_explicit and cad_explicit not in _CADENCE_BY_NAME and cad_explicit != "daily":
            cad_explicit = cad_from_rc

        cancelled_on = _parse_optional_iso_date(
            raw.get("cancelled_on")
            or raw.get("canceled_on")
            or raw.get("ended_on")
            or raw.get("completed_on")
            or raw.get("paid_date")
            or raw.get("settled_on")
        )
        # Scenario 073: Distinguish cancellation date vs service end date (active until end of paid term)
        service_end_date = _parse_optional_iso_date(raw.get("service_end_date") or raw.get("term_end_date"))
        raw_status = str(raw.get("status") or "").strip().lower()
        if cancelled_on is not None:
            is_cancelled_as_of = cancelled_on <= effective_as_of
        elif raw.get("completed") is True or raw_status in _COMPLETED_STATUSES:
            is_cancelled_as_of = (
                rc.end_date <= effective_as_of
                if (rc is not None and rc.end_mode == "on_date" and rc.end_date is not None)
                else True
            )
        elif rc is not None and rc.end_mode == "on_date" and rc.end_date is not None and rc.end_date < effective_as_of:
            is_cancelled_as_of = True
        else:
            is_cancelled_as_of = False

        # Scenario 074: Pause periods and effective-dated price history
        pause_periods_parsed: List[Dict[str, Any]] = []
        active_pause_period: Optional[Dict[str, Any]] = None
        for pp in (raw.get("pause_periods") or ()):
            if not isinstance(pp, dict):
                continue
            ps = _parse_optional_iso_date(pp.get("start") or pp.get("start_date") or pp.get("paused_on"))
            pe = _parse_optional_iso_date(pp.get("end") or pp.get("end_date") or pp.get("resumed_on"))
            if ps is not None and ps <= effective_as_of:
                rec_pp = {"start": ps.isoformat(), "end": pe.isoformat() if pe else None}
                pause_periods_parsed.append(rec_pp)
                if pe is None or effective_as_of <= pe:
                    active_pause_period = rec_pp
        is_paused_as_of = (active_pause_period is not None) or (raw_status == "paused" and not pause_periods_parsed)

        # Scenario 074 / 080: Price history (effective as of cutoff vs upcoming future price steps)
        effective_price_entry: Optional[Dict[str, Any]] = None
        upcoming_price_changes: List[Dict[str, Any]] = []
        best_ph_d: Optional[date] = None
        for ph in (raw.get("price_history") or ()):
            if not isinstance(ph, dict):
                continue
            phd = _parse_optional_iso_date(ph.get("effective_date"))
            if phd is None:
                continue
            ph_amt = _parse_optional_money(ph.get("amount") if ph.get("amount") is not None else ph.get("expected_amount"))
            ph_pers = _parse_optional_money(ph.get("personal_amount"))
            ph_row = {
                "effective_date": phd.isoformat(),
                "amount": money_str(ph_amt, currency=ccy) if ph_amt is not None else None,
                "personal_amount": money_str(ph_pers, currency=ccy) if ph_pers is not None else None,
                "note": str(ph.get("note") or "").strip() or None,
                "_amount_dec": ph_amt,
                "_personal_dec": ph_pers,
                "_date": phd,
            }
            if phd <= effective_as_of:
                if best_ph_d is None or phd >= best_ph_d:
                    best_ph_d = phd
                    effective_price_entry = ph_row
            else:
                upcoming_price_changes.append(
                    {k: v for k, v in ph_row.items() if not k.startswith("_")}
                )
        upcoming_price_changes.sort(key=lambda x: x["effective_date"])

        # Scenario 078: Effective-dated payer & participant share history
        active_payer_entry: Optional[Dict[str, Any]] = None
        payer_history_parsed: List[Dict[str, Any]] = []
        best_py_d: Optional[date] = None
        for py in (raw.get("payer_history") or ()):
            if not isinstance(py, dict):
                continue
            pyd = _parse_optional_iso_date(py.get("effective_date"))
            if pyd is not None and pyd <= effective_as_of:
                py_row = {
                    "effective_date": pyd.isoformat(),
                    "payer": str(py.get("payer") or "owner").strip(),
                    "billing_role": str(py.get("billing_role") or "").strip() or None,
                }
                payer_history_parsed.append(py_row)
                if best_py_d is None or pyd >= best_py_d:
                    best_py_d = pyd
                    active_payer_entry = py_row
        payer_history_parsed.sort(key=lambda x: x["effective_date"])

        active_share_entry: Optional[Dict[str, Any]] = None
        share_history_parsed: List[Dict[str, Any]] = []
        best_sh_d: Optional[date] = None
        for sh in (raw.get("participant_share_history") or ()):
            if not isinstance(sh, dict):
                continue
            shd = _parse_optional_iso_date(sh.get("effective_date"))
            if shd is not None and shd <= effective_as_of:
                o_sh = _parse_optional_money(sh.get("owner_share"))
                raw_ps = sh.get("participant_shares") if isinstance(sh.get("participant_shares"), dict) else {}
                clean_ps = {
                    str(k).strip(): money_str(q2(v, currency=ccy), currency=ccy)
                    for k, v in sorted(raw_ps.items())
                    if str(k).strip() and v is not None
                }
                sh_row = {
                    "effective_date": shd.isoformat(),
                    "owner_share": money_str(o_sh, currency=ccy) if o_sh is not None else None,
                    "participant_shares": clean_ps,
                    "_owner_share_dec": o_sh,
                }
                share_history_parsed.append({k: v for k, v in sh_row.items() if not k.startswith("_")})
                if best_sh_d is None or shd >= best_sh_d:
                    best_sh_d = shd
                    active_share_entry = sh_row
        share_history_parsed.sort(key=lambda x: x["effective_date"])

        # Scenario 076: Processor/merchant aliases
        merchant_aliases_raw = [str(a).strip() for a in (raw.get("merchant_aliases") or ()) if str(a).strip()]
        merchant_alias_keys = {normalize_key(a) for a in merchant_aliases_raw if normalize_key(a)}

        # Scenario 071, 072, 077, 079, 080: Trial, contract, invoices, grace period & rent terms
        trial_end_date = _parse_optional_iso_date(raw.get("trial_end_date"))
        billing_timezone = str(raw.get("billing_timezone") or "").strip() or None
        contract_id = str(raw.get("contract_id") or "").strip() or None
        raw_invoices = [dict(inv) for inv in (raw.get("invoices") or ()) if isinstance(inv, dict)]
        raw_failed_pays = [dict(fp) for fp in (raw.get("failed_payments") or raw.get("payment_attempts") or ()) if isinstance(fp, dict)]
        raw_grace_days = raw.get("grace_period_days")
        grace_period_days = int(raw_grace_days) if (isinstance(raw_grace_days, int) and not isinstance(raw_grace_days, bool) and raw_grace_days >= 0) else None
        explicit_due_date = _parse_optional_iso_date(raw.get("due_date"))
        explicit_grace_date = _parse_optional_iso_date(raw.get("grace_date"))
        next_cycle_amount = _parse_optional_money(raw.get("next_cycle_amount"))
        service_period_raw = raw.get("service_period") if isinstance(raw.get("service_period"), dict) else None
        late_fee_tx_ids = {str(t).strip() for t in (raw.get("late_fee_transaction_ids") or ()) if str(t).strip()}

        tx_ids = {str(t).strip() for t in (raw.get("transaction_ids") or raw.get("posted_transaction_ids") or ()) if str(t).strip()}
        raw_lb = raw.get("lookback_days", DEFAULT_POSTED_LOOKBACK_DAYS)
        lb_days = max(0, min(30, raw_lb)) if (isinstance(raw_lb, int) and not isinstance(raw_lb, bool)) else DEFAULT_POSTED_LOOKBACK_DAYS

        eff_exp_amt = (
            effective_price_entry["_amount_dec"]
            if (effective_price_entry is not None and effective_price_entry["_amount_dec"] is not None)
            else _parse_optional_money(raw.get("expected_amount") if raw.get("expected_amount") is not None else raw.get("amount"))
        )
        eff_pers_amt = (
            active_share_entry["_owner_share_dec"]
            if (active_share_entry is not None and active_share_entry["_owner_share_dec"] is not None)
            else (
                effective_price_entry["_personal_dec"]
                if (effective_price_entry is not None and effective_price_entry["_personal_dec"] is not None)
                else _parse_optional_money(raw.get("personal_amount"))
            )
        )
        participants_all = {str(p).strip() for p in (raw.get("participants") or ()) if str(p).strip()}
        if active_share_entry is not None:
            participants_all.update(active_share_entry["participant_shares"].keys())

        parsed.append(
            {
                "source_kind": src_kind,
                "config_id": cfg_id,
                "contract_id": contract_id,
                "service_key": skey,
                "name": str(raw.get("name") or raw.get("service") or cfg_id).strip(),
                "service_provider": str(raw.get("service_provider") or raw.get("merchant") or raw.get("name") or raw.get("service") or "").strip() or None,
                "verified_plan": str(raw.get("verified_plan") or "").strip() or None,
                "plan_scope": str(raw.get("plan_scope") or raw.get("plan_tier") or "").strip().lower() or None,
                "currency": ccy,
                "account_id": str(raw.get("account_id") or "").strip() or None,
                "category": str(raw.get("category") or "Subscriptions").strip() or "Subscriptions",
                "subcategory": str(raw.get("subcategory") or "Software").strip() or "Software",
                "recur_config": rc,
                "schedule_rule_history": schedule_rule_history,
                "cadence": cad_explicit,
                "expected_amount": eff_exp_amt,
                "personal_amount": eff_pers_amt,
                "reimbursable_amount": _parse_optional_money(raw.get("reimbursable_amount") or raw.get("friend_share")),
                "effective_price_date": effective_price_entry["_date"] if effective_price_entry is not None else None,
                "upcoming_price_changes": upcoming_price_changes,
                "exact_date": bool(raw.get("exact_date", False)),
                "lookback_days": lb_days,
                "is_cancelled_as_of": is_cancelled_as_of,
                "cancelled_on": cancelled_on.isoformat() if (cancelled_on is not None and is_cancelled_as_of) else None,
                "service_end_date": service_end_date,
                "is_paused_as_of": is_paused_as_of,
                "pause_periods": pause_periods_parsed,
                "active_pause_period": active_pause_period,
                "confirmed_on": confirmed_on.isoformat() if confirmed_on is not None else None,
                "transaction_ids": tx_ids,
                "match_merchant": normalize_key(raw.get("match_merchant") or raw.get("service_provider")),
                "match_description": normalize_key(raw.get("match_description") or raw.get("product_key")),
                "merchant_aliases": merchant_aliases_raw,
                "merchant_alias_keys": merchant_alias_keys,
                "equivalent_service_group": str(raw.get("equivalent_service_group") or "").strip() or None,
                "participants": sorted(participants_all),
                "payer_history": payer_history_parsed,
                "active_payer_entry": active_payer_entry,
                "participant_share_history": share_history_parsed,
                "active_share_entry": active_share_entry,
                "trial_end_date": trial_end_date,
                "billing_timezone": billing_timezone,
                "invoices": raw_invoices,
                "failed_payments": raw_failed_pays,
                "grace_period_days": grace_period_days,
                "due_date": explicit_due_date,
                "grace_date": explicit_grace_date,
                "next_cycle_amount": next_cycle_amount,
                "service_period": service_period_raw,
                "late_fee_transaction_ids": late_fee_tx_ids,
            }
        )
    return parsed


def _build_price_change_record(
    *,
    service: str,
    service_key: str,
    prev: TxEntry,
    curr: TxEntry,
    prev_gross: Decimal,
    curr_gross: Decimal,
    prev_personal: Decimal,
    curr_personal: Decimal,
    prev_refund: Decimal,
    curr_refund: Decimal,
    cadence: str,
    prev_plan_tokens: frozenset[str],
    curr_plan_tokens: frozenset[str],
    prev_period_hint: Optional[str],
    curr_period_hint: Optional[str],
) -> Dict[str, Any]:
    """Compare two consecutive billing charges like-for-like and attribute any verified cause."""
    diff = q2(curr_gross - prev_gross)
    chg_pct = pct(diff, prev_gross) if prev_gross > D_ZERO else None
    personal_diff = q2(curr_personal - prev_personal)
    gap_days = (curr.tx.local_date - prev.tx.local_date).days

    prev_txt = f"{prev.tx.title or ''} {prev.tx.summary_description or ''} " + " ".join(f"{it.description} {it.note or ''}" for it in prev.tx.items)
    curr_txt = f"{curr.tx.title or ''} {curr.tx.summary_description or ''} " + " ".join(f"{it.description} {it.note or ''}" for it in curr.tx.items)

    prev_sub, prev_tax, prev_disc, prev_fee = _verified_pre_tax_and_tax(prev.tx)
    curr_sub, curr_tax, curr_disc, curr_fee = _verified_pre_tax_and_tax(curr.tx)

    prev_rate = _effective_fx_rate(prev.tx, prev_gross)
    curr_rate = _effective_fx_rate(curr.tx, curr_gross)
    ccy = curr.tx.currency.strip().upper()
    prev_pccy = prev.tx.purchase_currency.strip().upper() if prev.tx.purchase_currency else None
    curr_pccy = curr.tx.purchase_currency.strip().upper() if curr.tx.purchase_currency else None
    same_foreign_ccy = bool(prev_pccy and curr_pccy and prev_pccy == curr_pccy and curr_pccy != ccy)
    missing_fx_evidence = bool(
        (prev_pccy and prev_pccy != ccy and prev.tx.purchase_amount is None)
        or (curr_pccy and curr_pccy != ccy and curr.tx.purchase_amount is None)
        or (bool(prev_pccy and prev_pccy != ccy) != bool(curr_pccy and curr_pccy != ccy))
    )

    like_for_like = True
    attribution = "unknown"
    attribution_reason = "Insufficient verified breakdown (pre-tax/tax/FX/plan) to confirm cause."
    normalized_monthly_change: Optional[Dict[str, Any]] = None

    freq_changed = bool(prev_period_hint and curr_period_hint and prev_period_hint != curr_period_hint) or (
        prev_gross > D_ZERO
        and (
            (gap_days >= 300 and curr_gross >= prev_gross * Decimal("8"))
            or (gap_days <= 40 and prev_gross >= curr_gross * Decimal("8") and cadence == "monthly")
        )
    )
    plan_changed = bool(prev_plan_tokens and curr_plan_tokens and prev_plan_tokens != curr_plan_tokens)

    if freq_changed:
        like_for_like = False
        attribution = "billing_frequency_change"
        attribution_reason = (
            f"Billing frequency changed ({prev_period_hint or 'prior period'} -> {curr_period_hint or 'new period'}); "
            "direct raw-amount comparison is not like-for-like."
        )
        p_spec = _CADENCE_BY_NAME.get(prev_period_hint or "")
        c_spec = _CADENCE_BY_NAME.get(curr_period_hint or "")
        if p_spec and c_spec:
            p_mo = q2(prev_gross * p_spec[4])
            c_mo = q2(curr_gross * c_spec[4])
            mo_diff = q2(c_mo - p_mo)
            normalized_monthly_change = {
                "previous_monthly_equivalent": money_str(p_mo),
                "latest_monthly_equivalent": money_str(c_mo),
                "monthly_change_amount": money_str(mo_diff),
                "monthly_change_pct": str(pct(mo_diff, p_mo)) if pct(mo_diff, p_mo) is not None else None,
            }
    elif (prev_gross == D_ZERO or _TRIAL_HINT_RE.search(prev_txt)) and curr_gross > prev_gross:
        attribution = "trial_to_paid"
        attribution_reason = "Prior billing record indicates a trial period converting to paid billing."
    elif diff > D_ZERO and (
        (prev_disc > D_ZERO and curr_disc < prev_disc and (prev_sub is None or curr_sub is None or prev_sub == curr_sub))
        or (_PROMO_HINT_RE.search(prev_txt) and not _PROMO_HINT_RE.search(curr_txt))
    ):
        attribution = "promotional_pricing_ended"
        attribution_reason = "Promotional discount or introductory pricing ended between billing cycles."
    elif plan_changed:
        attribution = "plan_change"
        attribution_reason = f"Subscription plan tokens changed ({sorted(prev_plan_tokens)} -> {sorted(curr_plan_tokens)})."
    elif same_foreign_ccy and prev.tx.purchase_amount is not None and curr.tx.purchase_amount is not None:
        p_orig = q2(prev.tx.purchase_amount)
        c_orig = q2(curr.tx.purchase_amount)
        rate_changed = prev_rate is not None and curr_rate is not None and prev_rate != curr_rate
        if c_orig == p_orig:
            if curr_fee != prev_fee and (curr_fee - prev_fee) == diff:
                attribution = "fee_change"
                attribution_reason = f"Foreign price unchanged ({money_str(c_orig)} {curr_pccy}); difference matches fee change."
            elif rate_changed:
                attribution = "exchange_rate_effect"
                attribution_reason = f"Merchant foreign price unchanged ({money_str(c_orig)} {curr_pccy}); effective FX rate moved {prev_rate} -> {curr_rate}."
            else:
                attribution = "unknown"
                attribution_reason = "Foreign price matched, but FX rate/fee breakdown is insufficient to verify difference."
        elif rate_changed:
            attribution = "merchant_price_and_fx_change"
            attribution_reason = f"Merchant foreign price changed ({money_str(p_orig)} -> {money_str(c_orig)} {curr_pccy}) and FX rate moved ({prev_rate} -> {curr_rate})."
        else:
            attribution = "merchant_price_change"
            attribution_reason = f"Merchant foreign price changed ({money_str(p_orig)} -> {money_str(c_orig)} {curr_pccy}) at an unchanged exchange rate."
    elif not missing_fx_evidence and prev_sub is not None and curr_sub is not None and prev_sub == curr_sub:
        tax_diff = q2(curr_tax - prev_tax) if (prev_tax is not None and curr_tax is not None) else None
        fee_diff = q2(curr_fee - prev_fee)
        disc_diff = q2(prev_disc - curr_disc)
        if tax_diff is not None and tax_diff != D_ZERO and fee_diff == D_ZERO and tax_diff == diff:
            attribution = "tax_change"
            attribution_reason = f"Pre-tax subtotal unchanged ({money_str(curr_sub)}); tax changed by {money_str(tax_diff)}."
        elif fee_diff != D_ZERO and (tax_diff is None or tax_diff == D_ZERO) and fee_diff == diff:
            attribution = "fee_change"
            attribution_reason = f"Pre-tax subtotal unchanged ({money_str(curr_sub)}); fees changed by {money_str(fee_diff)}."
        elif tax_diff is not None and tax_diff != D_ZERO and fee_diff != D_ZERO and q2(tax_diff + fee_diff) == diff:
            attribution = "tax_and_fee_change"
            attribution_reason = f"Pre-tax subtotal unchanged ({money_str(curr_sub)}); tax ({money_str(tax_diff)}) and fees ({money_str(fee_diff)}) explain the change."
        elif disc_diff != D_ZERO and disc_diff == diff:
            attribution = "refund_or_adjustment"
            attribution_reason = f"Discount/adjustment changed by {money_str(disc_diff)} while base subtotal remained unchanged."
        elif q2(curr.tx.receipt_rounding_adjustment - prev.tx.receipt_rounding_adjustment) == diff:
            attribution = "refund_or_adjustment"
            attribution_reason = "Rounding adjustment explains the billing difference."
    elif (
        not missing_fx_evidence
        and prev_sub is not None
        and curr_sub is not None
        and prev_tax is not None
        and curr_tax is not None
        and prev_sub != curr_sub
    ):
        attribution = "merchant_price_change"
        attribution_reason = f"Verified pre-tax price moved from {money_str(prev_sub)} to {money_str(curr_sub)} {ccy}."
    elif missing_fx_evidence:
        attribution = "unknown"
        attribution_reason = "Foreign-currency metadata is incomplete; cannot verify whether change came from merchant price or FX."

    return {
        "service": service,
        "service_key": service_key,
        "previous_date": prev.tx.local_date.isoformat(),
        "latest_date": curr.tx.local_date.isoformat(),
        "previous_amount": money_str(prev_gross),
        "latest_amount": money_str(curr_gross),
        "change_amount": money_str(diff),
        "change_pct": str(chg_pct) if chg_pct is not None else None,
        "previous_personal_amount": money_str(prev_personal),
        "latest_personal_amount": money_str(curr_personal),
        "personal_change_amount": money_str(personal_diff),
        "direction": "increase" if diff > D_ZERO else "decrease",
        "like_for_like": like_for_like,
        "normalized_monthly_change": normalized_monthly_change,
        "attribution": attribution,
        "attribution_reason": attribution_reason,
        "refund_applied_on_cycle": bool(prev_refund > D_ZERO or curr_refund > D_ZERO),
        "previous_tx_id": prev.tx.transaction_id,
        "latest_tx_id": curr.tx.transaction_id,
        "previous_source_ref": prev.source_ref(),
        "latest_source_ref": curr.source_ref(),
    }


def _compute_detection_confidence(
    *,
    is_explicit: bool,
    has_owner_config: bool,
    is_dedicated_acct: bool,
    pattern: Optional[DiscoveredSchedulePattern],
    charge_count: int,
    cadence: str,
) -> Tuple[str, Decimal, List[str]]:
    reasons: List[str] = []
    score = Decimal("0.00")

    if has_owner_config:
        score += Decimal("0.45")
        reasons.append("Owner-confirmed recurring schedule or subscription definition.")
    elif is_explicit:
        score += Decimal("0.35")
        reasons.append("Explicitly recorded as a subscription transaction/category.")
    if is_dedicated_acct:
        score += Decimal("0.10")
        reasons.append("Paid via dedicated subscription account (supporting evidence only).")

    if pattern is not None:
        if pattern.exact_date and pattern.is_confirmed_calendar_anchor:
            score += Decimal("0.30")
            reasons.append(f"Exact calendar anchor matched ({pattern.matched_slot_count}/{pattern.expected_slot_count} expected {cadence} slots).")
        elif pattern.slot_hit_ratio >= Decimal("0.75"):
            score += Decimal("0.22")
            reasons.append(f"Approximate {cadence} dates matched ({pattern.matched_slot_count}/{pattern.expected_slot_count} slots, rank {pattern.normalized_rank}).")
        else:
            score += Decimal("0.12")
            reasons.append(f"Partial {cadence} pattern matched ({pattern.matched_slot_count}/{pattern.expected_slot_count} slots).")

        if pattern.exact_amount:
            score += Decimal("0.15")
            reasons.append("Exact amount consistency across matched occurrences.")
        elif pattern.approx_amount:
            score += Decimal("0.10")
            reasons.append("Approximate amount consistency within Actual Budget 7.5% threshold.")
        else:
            score += Decimal("0.04")
            reasons.append("Amounts varied beyond 7.5% tolerance (e.g., price/FX/plan change).")

        if pattern.matched_slot_count >= 3:
            score += Decimal("0.10")
            reasons.append(f"Repeated occurrence validation satisfied ({pattern.matched_slot_count} matched charges).")
    elif has_owner_config and cadence not in ("unknown", "irregular"):
        score += Decimal("0.40")
        reasons.append(f"Cadence '{cadence}' supplied by owner-confirmed recurrence rule.")
    elif charge_count <= 1:
        reasons.append("Only 1 payment observed so far; insufficient observations to verify recurring cadence.")
    else:
        reasons.append("Observed payment dates did not fit a verified regular billing cadence.")

    capped = min(Decimal("1.00"), score).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
    if capped >= Decimal("0.75") and (has_owner_config or (pattern is not None and (pattern.matched_slot_count >= 3 or (is_explicit and pattern.exact_date)))):
        label = "high"
    elif capped >= Decimal("0.45") and (has_owner_config or pattern is not None):
        label = "medium"
    else:
        label = "low"
    return label, capped, reasons


def _check_amount_stability_for_inferred(entries: Sequence[TxEntry]) -> bool:
    amts = [_q2_fast(e.tx.verified_total) for e in entries]
    med = median_decimal(amts)
    if med is None or med <= D_ZERO:
        return False
    tol = max(q2(med * Decimal("0.25")), Decimal("0.01"))
    stable_cnt = sum(1 for a in amts if abs(a - med) <= tol)
    return stable_cnt * 3 >= len(amts) * 2


def _reconstruct_series_charges(
    g_sorted: Sequence[TxEntry],
    *,
    entry_effect_fn: Callable[[TxEntry], TxSpendingEffect],
    adv_by_tx: Dict[str, List[Tuple[str, Decimal]]],
    effective_as_of: date,
    dataset_as_of: date,
    snapshot_as_of: Optional[date] = None,
    initial_participants: Sequence[str] = (),
) -> Dict[str, Any]:
    """Reconstruct per-charge & aggregate historical financials read-only as of `effective_as_of`."""
    tot_billed = tot_cash = tot_pers = tot_ref = D_ZERO
    tot_sh_exp = tot_sh_rec = tot_sh_adv = tot_sh_out = D_ZERO
    tot_pay_out = tot_pay_repaid = D_ZERO
    participants: set[str] = set(initial_participants)
    part_breakdown: Dict[str, Dict[str, Decimal]] = defaultdict(
        lambda: {"expected": D_ZERO, "advance_or_upfront": D_ZERO, "reimbursed_as_of": D_ZERO, "outstanding_as_of": D_ZERO, "owner_owes_as_of": D_ZERO}
    )
    has_undated_lim = False
    per_charge: List[Dict[str, Any]] = []

    for x in g_sorted:
        tx = x.tx
        eff = entry_effect_fn(x)
        gross = q2(tx.verified_total)
        cash_paid = gross if tx.flow_direction == "outgoing" else D_ZERO
        linked_ref = eff.refunded_amount

        ob_recv_exp = ob_recv_set = ob_recv_rem = D_ZERO
        ob_pay_set = ob_pay_rem = D_ZERO
        has_treat_ob = tx.transaction_type == "shared_payment_treat"

        tx_ccy = tx.currency.upper()
        for ob in tx.obligations:
            if ob.obligation_type == "treat" or ob.status in ("TREAT", "NO REPAYMENT REQUIRED"):
                has_treat_ob = True
                continue
            if ob.currency.upper() != tx_ccy:
                continue
            s_amt, r_amt, _, lim = _evaluate_obligation_as_of(
                ob, effective_as_of, dataset_as_of, snapshot_as_of=snapshot_as_of
            )
            if lim:
                has_undated_lim = True
            cp = ob.counterparty.strip() or "Unknown Participant"
            if ob.obligation_type in ("subscription_shared", "receivable_shared"):
                participants.add(cp)
                o_orig = q2(ob.original_amount)
                ob_recv_exp += o_orig
                ob_recv_set += s_amt
                ob_recv_rem += r_amt
                part_breakdown[cp]["expected"] += o_orig
                part_breakdown[cp]["reimbursed_as_of"] += s_amt
                part_breakdown[cp]["outstanding_as_of"] += r_amt
            elif ob.obligation_type == "payable_shared":
                participants.add(cp)
                ob_pay_set += s_amt
                ob_pay_rem += r_amt
                part_breakdown[cp]["owner_owes_as_of"] += r_amt

        adv_links = adv_by_tx.get(normalize_tx_id(tx.transaction_id), ())
        adv_linked_total = D_ZERO
        for cp, a_amt in adv_links:
            participants.add(cp.strip() or "Unknown Participant")
            adv_linked_total += a_amt

        if tx.transaction_type == "shared_payment_friend_paid":
            tx_friend_share = upfront_or_adv = D_ZERO
            tx_personal = eff.personal_net_spend
        else:
            # Never double-subtract advance_held settlements already represented in Shared Payments items
            tx_friend_share = min(gross, max(eff.friend_share, q2(ob_recv_exp + adv_linked_total)))
            tx_personal = max(D_ZERO, q2(gross - tx_friend_share - linked_ref))
            upfront_or_adv = max(D_ZERO, q2(tx_friend_share - ob_recv_exp))

        if upfront_or_adv > D_ZERO:
            adv_attributed = D_ZERO
            for cp, a_amt in adv_links:
                cp_c = cp.strip() or "Unknown Participant"
                take = min(a_amt, max(D_ZERO, q2(upfront_or_adv - adv_attributed)))
                if take > D_ZERO:
                    part_breakdown[cp_c]["expected"] += take
                    part_breakdown[cp_c]["advance_or_upfront"] += take
                    adv_attributed = q2(adv_attributed + take)
            rem_up = max(D_ZERO, q2(upfront_or_adv - adv_attributed))
            if rem_up > D_ZERO:
                part_breakdown["Advance/Upfront Participants"]["expected"] += rem_up
                part_breakdown["Advance/Upfront Participants"]["advance_or_upfront"] += rem_up

        tot_billed += gross
        tot_cash += cash_paid
        tot_pers += tx_personal
        tot_ref += linked_ref
        tot_sh_exp += q2(ob_recv_exp + upfront_or_adv)
        tot_sh_rec += q2(ob_recv_set + upfront_or_adv)
        tot_sh_adv += upfront_or_adv
        tot_sh_out += ob_recv_rem
        tot_pay_out += ob_pay_rem
        tot_pay_repaid += ob_pay_set

        sub_tx, tax_tx, _, _ = _verified_pre_tax_and_tax(tx)
        per_charge.append(
            {
                "entry": x,
                "gross": gross,
                "cash_paid": cash_paid,
                "personal": tx_personal,
                "friend_share": tx_friend_share,
                "refunded": linked_ref,
                "participants": _extract_tx_participants(tx, adv_links),
                "subtotal": sub_tx,
                "tax": tax_tx,
                "has_treat": has_treat_ob,
            }
        )

    return {
        "per_charge": per_charge,
        "total_billed": q2(tot_billed),
        "total_cash_paid": q2(tot_cash),
        "total_personal_net": q2(tot_pers),
        "total_refunded": q2(tot_ref),
        "shared_expected": q2(tot_sh_exp),
        "shared_received": q2(tot_sh_rec),
        "shared_advance_applied": q2(tot_sh_adv),
        "shared_outstanding": q2(tot_sh_out),
        "payable_outstanding": q2(tot_pay_out),
        "payable_repaid": q2(tot_pay_repaid),
        "participants": participants,
        "participant_breakdown": {
            cp: {k: money_str(q2(v)) for k, v in vals.items()}
            for cp, vals in sorted(part_breakdown.items())
        },
        "has_undated_limitation": has_undated_lim,
    }


def _detect_overlaps_for_currency(ccy: str, subs_list: Sequence[Dict[str, Any]]) -> List[Dict[str, Any]]:
    """O(S) hash-indexed overlap and potential-duplicate detection requiring owner review."""
    overlaps: List[Dict[str, Any]] = []
    review_pool = [s for s in subs_list if s["status"] != "cancelled_confirmed"]
    seen_pairs: set[Tuple[str, str, str]] = set()

    # 1. Owner-configured equivalent service groups
    by_equiv: Dict[str, List[Dict[str, Any]]] = defaultdict(list)
    for s in review_pool:
        if s.get("equivalent_service_group"):
            by_equiv[str(s["equivalent_service_group"]).lower()].append(s)
    for _, slist in sorted(by_equiv.items()):
        if len(slist) >= 2:
            eg_name = slist[0]["equivalent_service_group"]
            overlaps.append(
                {
                    "overlap_type": "verified_equivalent_services",
                    "overlap_classification": "potential_duplicate_or_equivalent",
                    "equivalent_service_group": eg_name,
                    "services": [s["service"] for s in slist],
                    "service_keys": [s["service_key"] for s in slist],
                    "accounts": [s["account_display"] for s in slist],
                    "is_confirmed_duplicate": False,
                    "requires_owner_review": True,
                    "reasons": [f"Owner marked these subscriptions in equivalent service group '{eg_name}'."],
                    "source_refs": [s["latest_source_ref"] for s in slist if s["latest_source_ref"]],
                    "note": "Owner-configured equivalent services active concurrently; review required.",
                }
            )

    # 2. Same provider across multiple distinct subscriptions
    by_provider: Dict[str, List[Dict[str, Any]]] = defaultdict(list)
    for s in review_pool:
        pk = normalize_key(s["service_provider"])
        if pk:
            by_provider[pk].append(s)
    for _, slist in sorted(by_provider.items()):
        if len(slist) < 2 or len(slist) > 15:
            continue
        for i in range(len(slist)):
            for j in range(i + 1, len(slist)):
                a, b = slist[i], slist[j]
                pair_id = ("provider", min(a["service_key"], b["service_key"]), max(a["service_key"], b["service_key"]))
                if pair_id in seen_pairs:
                    continue
                seen_pairs.add(pair_id)
                same_scope = a["plan_scope"] == b["plan_scope"]
                similar_amt = amounts_match_approx(q2(a["latest_amount"]), q2(b["latest_amount"]))
                diff_accts = a["account_id"] != b["account_id"]
                if a["is_shared"] != b["is_shared"]:
                    cls_lbl = "shared_vs_individual_plan"
                    reason = "Same provider has both a shared plan and an individual plan."
                elif same_scope and similar_amt and (diff_accts or a["cadence"] == b["cadence"]):
                    cls_lbl = "potential_duplicate_subscription"
                    reason = (
                        f"Same provider '{a['service_provider']}' billed similar amounts "
                        f"({a['latest_amount']} vs {b['latest_amount']} {ccy}) with matching scope '{a['plan_scope']}'"
                        + (" across different accounts." if diff_accts else " on separate dates.")
                    )
                else:
                    cls_lbl = "multiple_separate_subscriptions"
                    reason = (
                        f"Multiple distinct plans/products from provider '{a['service_provider']}' "
                        f"({a['service']} vs {b['service']}); may be intentionally separate."
                    )
                overlaps.append(
                    {
                        "overlap_type": "same_provider_multiple_subscriptions",
                        "overlap_classification": cls_lbl,
                        "provider": a["service_provider"],
                        "services": [a["service"], b["service"]],
                        "service_keys": [a["service_key"], b["service_key"]],
                        "accounts": [a["account_display"], b["account_display"]],
                        "is_confirmed_duplicate": False,
                        "requires_owner_review": True,
                        "reasons": [reason],
                        "source_refs": [ref for ref in (a["latest_source_ref"], b["latest_source_ref"]) if ref],
                        "note": reason + " Owner review required.",
                    }
                )

    # 3. Similar services in the same Subscriptions subcategory (explicitly NOT claimed as duplicates)
    by_subcat: Dict[str, List[Dict[str, Any]]] = defaultdict(list)
    for s in review_pool:
        if s["category"] == "Subscriptions":
            by_subcat[s["subcategory"]].append(s)
    for subcat, slist in sorted(by_subcat.items()):
        if len(slist) >= 2:
            overlaps.append(
                {
                    "overlap_type": "same_subscription_subcategory",
                    "overlap_classification": "similar_services_may_overlap",
                    "subcategory": subcat,
                    "services": [s["service"] for s in slist],
                    "service_keys": [s["service_key"] for s in slist],
                    "combined_personal_monthly_equivalent": money_str(
                        q2(sum((q2(s["personal_monthly_equivalent"]) for s in slist if s["personal_monthly_equivalent"] is not None), D_ZERO))
                    ),
                    "is_confirmed_duplicate": False,
                    "requires_owner_review": True,
                    "reasons": [f"Multiple subscriptions share category Subscriptions/{subcat}; similar services may overlap but are not assumed duplicates."],
                    "source_refs": [s["latest_source_ref"] for s in slist[:10] if s["latest_source_ref"]],
                    "note": f"Multiple active/observed subscriptions in Subscriptions/{subcat}; similar services that may overlap — review required (not proven duplicate).",
                }
            )

    # 4. Bounded inverted token index across different providers in the same category
    tok_to_idxs: Dict[str, List[int]] = defaultdict(list)
    sub_tokens = [_meaningful_tokens(s["service_key"]) for s in review_pool]
    for idx, toks in enumerate(sub_tokens):
        for tok in toks:
            tok_to_idxs[tok].append(idx)

    seen_idx_pairs: set[Tuple[int, int]] = set()
    for _, idxs in sorted(tok_to_idxs.items()):
        if len(idxs) < 2 or len(idxs) > 10:
            continue
        for p_i in range(len(idxs)):
            for p_j in range(p_i + 1, len(idxs)):
                i, j = idxs[p_i], idxs[p_j]
                if (i, j) in seen_idx_pairs:
                    continue
                seen_idx_pairs.add((i, j))
                a, b = review_pool[i], review_pool[j]
                if normalize_key(a["service_provider"]) == normalize_key(b["service_provider"]) or a["category"] != b["category"]:
                    continue
                shared_toks = sub_tokens[i] & sub_tokens[j]
                union_len = len(sub_tokens[i] | sub_tokens[j])
                if len(shared_toks) < 2 and (union_len == 0 or len(shared_toks) * 2 < union_len):
                    continue
                overlaps.append(
                    {
                        "overlap_type": "similar_service_name",
                        "overlap_classification": "similar_services_may_overlap",
                        "shared_tokens": sorted(shared_toks),
                        "services": [a["service"], b["service"]],
                        "service_keys": [a["service_key"], b["service_key"]],
                        "accounts": [a["account_display"], b["account_display"]],
                        "is_confirmed_duplicate": False,
                        "requires_owner_review": True,
                        "reasons": [f"Service names share specific token(s) {sorted(shared_toks)} within category '{a['category']}'; may overlap (not assumed duplicate)."],
                        "source_refs": [ref for ref in (a["latest_source_ref"], b["latest_source_ref"]) if ref],
                        "note": "Similar subscription names within same category; review required (not confirmed duplicate).",
                    }
                )
    return overlaps


def _group_subscription_candidates(
    dataset: IntelligenceDataset,
    *,
    entries: Sequence[TxEntry],
    entry_effect_fn: Callable[[TxEntry], TxSpendingEffect],
    currency: Optional[str],
    account_id: Optional[str],
    effective_as_of: date,
) -> Tuple[
    Dict[str, List[Tuple[str, str, List[TxEntry], Optional[Dict[str, Any]], bool, List[str], str]]],
    set[str],
    set[str],
    Dict[str, List[Tuple[str, Decimal]]],
]:
    """Group canonical spending entries as of `effective_as_of` into per-currency subscription candidates."""
    all_entries_as_of = (
        entries
        if account_id is None
        else dataset.filter_entries(currency=currency, end_date=effective_as_of, include_historical=False)
    )
    adv_by_tx = _index_advance_settlements(all_entries_as_of, effective_as_of)

    owner_configs = _collect_owner_configured_entries(
        dataset,
        currency=currency,
        effective_as_of=effective_as_of,
    )
    cfg_by_tx_id: Dict[str, Dict[str, Any]] = {}
    for cfg in owner_configs:
        for tid in cfg["transaction_ids"]:
            cfg_by_tx_id.setdefault(tid, cfg)

    text_cache: Dict[str, Tuple[str, str]] = {}
    configured_buckets: Dict[Tuple[str, str], List[TxEntry]] = defaultdict(list)
    provider_buckets: Dict[Tuple[str, str], List[TxEntry]] = defaultdict(list)
    provider_display_map: Dict[Tuple[str, str], str] = {}
    explicit_tx_ids: set[str] = set()
    sub_account_tx_ids: set[str] = set()
    bucket_has_explicit: set[Tuple[str, str]] = set()
    bucket_has_sub_acct: set[Tuple[str, str]] = set()
    bucket_has_prod_key: set[Tuple[str, str]] = set()
    bucket_has_obs_or_adv: set[Tuple[str, str]] = set()
    bucket_multi_sig: set[Tuple[str, str]] = set()
    bucket_first_sig: Dict[Tuple[str, str], Tuple[str, str]] = {}

    sub_acct_ids = {
        a.account_id
        for a in dataset.accounts
        if _is_subscription_account(a.account_name, a.display_name)
    }
    acct_ccy_map = {a.account_id: a.currency.strip().upper() for a in dataset.accounts}
    has_owner_configs = bool(owner_configs)
    has_adv = bool(adv_by_tx)

    for e in entries:
        if entry_effect_fn(e).movement_class != "spending":
            continue
        tx = e.tx
        tid = tx.transaction_id
        aid = e.account.account_id
        ccy = acct_ccy_map.get(aid) or tx.currency.strip().upper()
        is_exp = tx.transaction_type in ("subscription_individual", "subscription_shared") or tx.primary_category == "Subscriptions"
        is_sub_a = aid in sub_acct_ids
        if is_exp:
            explicit_tx_ids.add(tid)
        if is_sub_a:
            sub_account_tx_ids.add(tid)

        matched_cfg = cfg_by_tx_id.get(tid) if cfg_by_tx_id else None
        if matched_cfg is None and has_owner_configs:
            item_desc, prod_key = _primary_item_description(tx)
            m_key, _ = _clean_text_cached((tx.merchant or item_desc or tx.title or ""), text_cache)
            d_key, _ = _clean_text_cached((prod_key or item_desc or tx.title or ""), text_cache)
            norm_tid = normalize_tx_id(tid)
            for cfg in owner_configs:
                if cfg["currency"] != ccy:
                    continue
                # Scenario 080: Keep separate late fees / financial charges distinct from contract base billing charges
                lf_ids = cfg.get("late_fee_transaction_ids") or ()
                if tid in lf_ids or (lf_ids and norm_tid in {normalize_tx_id(x) for x in lf_ids}):
                    continue
                if (
                    tx.primary_category == "Financial Charges" or tx.transaction_type == "financial_charge"
                ) and cfg["category"] != "Financial Charges":
                    continue
                if cfg["match_description"] and cfg["match_description"] == d_key:
                    matched_cfg = cfg
                    break
                # Scenario 076: Processor-rename merchant aliases resolve to ONE subscription identity
                alias_keys = cfg.get("merchant_alias_keys") or ()
                if alias_keys and (m_key in alias_keys or d_key in alias_keys or normalize_key(tx.merchant or "") in alias_keys):
                    matched_cfg = cfg
                    break
                if not cfg["match_description"] and (
                    (cfg["match_merchant"] and cfg["match_merchant"] == m_key) or cfg["service_key"] == m_key
                ):
                    matched_cfg = cfg
                    break

        if matched_cfg is not None:
            configured_buckets[(ccy, matched_cfg["config_id"])].append(e)
            continue

        raw_provider = tx.merchant.strip() if tx.merchant else ""
        if not raw_provider:
            item_desc, _ = _primary_item_description(tx)
            raw_provider = (item_desc or tx.title or f"tx_{tid}").strip()
        p_key, p_disp = _clean_text_cached(raw_provider, text_cache)
        pkey = (ccy, p_key or f"tx_{tid}")
        provider_buckets[pkey].append(e)
        if is_exp:
            bucket_has_explicit.add(pkey)
        if is_sub_a:
            bucket_has_sub_acct.add(pkey)
        items = tx.items
        if items:
            if len(items) > 1:
                bucket_multi_sig.add(pkey)
                if any(it.product_key for it in items):
                    bucket_has_prod_key.add(pkey)
            else:
                it0 = items[0]
                if it0.product_key:
                    bucket_has_prod_key.add(pkey)
                if pkey not in bucket_multi_sig:
                    sig = (tx.title, it0.description)
                    first_s = bucket_first_sig.get(pkey)
                    if first_s is None:
                        bucket_first_sig[pkey] = sig
                    elif first_s != sig:
                        bucket_multi_sig.add(pkey)
        elif pkey not in bucket_multi_sig:
            sig = (tx.title, "")
            first_s = bucket_first_sig.get(pkey)
            if first_s is None:
                bucket_first_sig[pkey] = sig
            elif first_s != sig:
                bucket_multi_sig.add(pkey)
        if tx.obligations or (has_adv and normalize_tx_id(tid) in adv_by_tx):
            bucket_has_obs_or_adv.add(pkey)
        if pkey not in provider_display_map:
            provider_display_map[pkey] = p_disp or raw_provider

    candidates_by_ccy: Dict[str, List[Tuple[str, str, List[TxEntry], Optional[Dict[str, Any]], bool, List[str], str]]] = defaultdict(list)

    for cfg in owner_configs:
        ccy = cfg["currency"]
        if account_id is not None and cfg["account_id"] and cfg["account_id"] != account_id:
            continue
        ents = configured_buckets.get((ccy, cfg["config_id"]), [])
        if account_id is not None and not cfg["account_id"] and not ents:
            continue
        candidates_by_ccy[ccy].append((cfg["service_key"], cfg["name"], ents, cfg, False, [], cfg["service_provider"] or cfg["name"]))

    for pkey, b_entries in provider_buckets.items():
        ccy, p_key = pkey
        has_explicit = pkey in bucket_has_explicit
        has_sub_acct = pkey in bucket_has_sub_acct
        if not has_explicit and not has_sub_acct and len(b_entries) < 3:
            continue
        p_disp = provider_display_map[pkey]
        has_pk = pkey in bucket_has_prod_key
        has_ob = pkey in bucket_has_obs_or_adv
        if not has_explicit and not has_pk and not has_ob and pkey not in bucket_multi_sig:
            # Uniform single-product non-explicit bucket: zero split possible; skip _split_provider_bucket completely
            candidates_by_ccy[ccy].append((p_key, p_disp, b_entries, None, False, [], p_disp))
            continue
        split_groups = _split_provider_bucket(
            p_key,
            p_disp,
            b_entries,
            adv_by_tx,
            text_cache,
            allow_tier_split=has_explicit,
            has_product_keys=has_pk,
            has_obligations_or_adv=has_ob,
        )
        for skey, disp, g_ents, rev_flag, rev_reasons in split_groups:
            candidates_by_ccy[ccy].append((skey, disp, g_ents, None, rev_flag, rev_reasons, p_disp))

    return candidates_by_ccy, explicit_tx_ids, sub_account_tx_ids, adv_by_tx


def _evaluate_subscription_series(
    dataset: IntelligenceDataset,
    *,
    ccy: str,
    s_key: str,
    disp_name: str,
    g_entries: List[TxEntry],
    owner_cfg: Optional[Dict[str, Any]],
    id_rev_flag: bool,
    id_rev_reasons: Sequence[str],
    provider_disp: str,
    explicit_tx_ids: set[str],
    sub_account_tx_ids: set[str],
    adv_by_tx: Dict[str, List[Tuple[str, Decimal]]],
    entry_effect_fn: Callable[[TxEntry], TxSpendingEffect],
    effective_as_of: date,
    upcoming_window_days: int,
) -> Optional[Dict[str, Any]]:
    """Evaluate one candidate recurring/subscription series into its classified intelligence outcome."""
    is_explicit = bool(explicit_tx_ids) and any(x.tx.transaction_id in explicit_tx_ids for x in g_entries)
    is_dedicated_acct = bool(sub_account_tx_ids) and any(x.tx.transaction_id in sub_account_tx_ids for x in g_entries)
    has_owner_cfg = owner_cfg is not None

    def _one_off_or_none(sorted_list: Sequence[TxEntry]) -> Optional[Dict[str, Any]]:
        if not is_dedicated_acct or not sorted_list:
            return None
        last_e = sorted_list[-1]
        return {
            "kind": "one_off",
            "record": {
                "service_key": s_key,
                "service": disp_name,
                "classification": "one_off_purchase",
                "category": last_e.tx.primary_category,
                "subcategory": last_e.tx.primary_subcategory,
                "account_id": last_e.account.account_id,
                "account_display": last_e.account.display_name,
                "currency": ccy,
                "charge_count": len(sorted_list),
                "last_charge_date": last_e.tx.local_date.isoformat(),
                "latest_amount": money_str(q2(last_e.tx.verified_total)),
                "transaction_ids": [x.tx.transaction_id for x in sorted_list],
                "latest_source_ref": last_e.source_ref(),
                "note": (
                    "Charged on a dedicated subscription account without explicit subscription "
                    "classification or recurring billing evidence; treated as non-recurring/one-off."
                ),
            },
        }

    # Fast pre-filter for non-explicit purchases before sorting or running Actual Budget schedule discovery
    pattern: Optional[DiscoveredSchedulePattern] = None
    if not has_owner_cfg and not is_explicit:
        min_obs_needed = 2 if is_dedicated_acct else 3
        if len(g_entries) < min_obs_needed or not _check_amount_stability_for_inferred(g_entries):
            if not is_dedicated_acct:
                return None
            return _one_off_or_none(sorted(g_entries, key=lambda x: (x.tx.local_date, x.tx.ordering_time_key(), x.tx.transaction_id)))

    if len(g_entries) >= 2 and any(
        (g_entries[k].tx.local_date, g_entries[k].tx.ordering_time_key(), g_entries[k].tx.transaction_id)
        < (g_entries[k - 1].tx.local_date, g_entries[k - 1].tx.ordering_time_key(), g_entries[k - 1].tx.transaction_id)
        for k in range(1, len(g_entries))
    ):
        g_sorted = sorted(g_entries, key=lambda x: (x.tx.local_date, x.tx.ordering_time_key(), x.tx.transaction_id))
    else:
        g_sorted = g_entries

    latest = g_sorted[-1] if g_sorted else None
    primary_cat = latest.tx.primary_category if latest is not None else (owner_cfg["category"] if owner_cfg else "Subscriptions")
    primary_subcat = latest.tx.primary_subcategory if latest is not None else (owner_cfg["subcategory"] if owner_cfg else "Software")

    if not has_owner_cfg and not is_explicit:
        min_obs_needed = 2 if is_dedicated_acct else 3
        obs_list = [ScheduleObservation(x.tx.transaction_id, x.tx.local_date, _q2_fast(x.tx.verified_total)) for x in g_sorted]
        pattern = discover_best_schedule_pattern(obs_list)
        if pattern is None or pattern.matched_slot_count < min_obs_needed:
            return _one_off_or_none(g_sorted)
        classification = "recurring_non_subscription" if primary_cat in _NON_SUBSCRIPTION_PURCHASE_CATEGORIES else "inferred_recurring_subscription"
        detection_source = "inferred_recurring"
    else:
        if len(g_sorted) >= 2:
            obs_list = [ScheduleObservation(x.tx.transaction_id, x.tx.local_date, _q2_fast(x.tx.verified_total)) for x in g_sorted]
            pattern = discover_best_schedule_pattern(obs_list)
        classification = "owner_confirmed_schedule" if (has_owner_cfg and not is_explicit) else "confirmed_subscription"
        detection_source = "owner_confirmed_schedule" if (has_owner_cfg and not is_explicit) else "explicit_subscription"

    # Resolve cadence, schedule basis, calendar anchor, multipliers, and pattern start date
    unique_dates = sorted({x.tx.local_date for x in g_sorted})
    intervals = [(unique_dates[i] - unique_dates[i - 1]).days for i in range(1, len(unique_dates)) if (unique_dates[i] - unique_dates[i - 1]).days > 0]

    cfg_rc: Optional[RecurConfig] = owner_cfg["recur_config"] if owner_cfg else None
    mo_mult: Optional[Decimal] = None
    yr_mult: Optional[Decimal] = None
    cad_spec = None
    if cfg_rc is not None:
        cadence = owner_cfg["cadence"] or cfg_rc.frequency
        cad_spec = _CADENCE_BY_NAME.get(cadence)
        if cad_spec is not None:
            cadence_days, mo_mult, yr_mult = cad_spec[1], cad_spec[4], cad_spec[5]
        else:
            cadence_days, mo_mult, yr_mult = _recur_config_cadence_metrics(cfg_rc)
        schedule_basis = "owner_confirmed_schedule"
        active_rc: Optional[RecurConfig] = cfg_rc
        cal_anchor_day = cfg_rc.day_of_month if cfg_rc.day_of_month is not None else cfg_rc.start.day
        pattern_start_d: Optional[date] = cfg_rc.start
        exact_date_match = pattern.exact_date if pattern else True
        exact_amount_match = pattern.exact_amount if pattern else True
    elif pattern is not None:
        cadence = pattern.cadence
        cad_spec = _CADENCE_BY_NAME.get(cadence)
        cadence_days = cad_spec[1] if cad_spec else None
        mo_mult = cad_spec[4] if cad_spec else None
        yr_mult = cad_spec[5] if cad_spec else None
        if pattern.is_confirmed_calendar_anchor:
            schedule_basis = "confirmed_calendar_anchor"
            active_rc = pattern.recur_config
            cal_anchor_day = pattern.calendar_anchor_day
        else:
            schedule_basis = "inferred_interval_days"
            active_rc = None
            cal_anchor_day = None
        pattern_start_d = pattern.start_date
        exact_date_match = pattern.exact_date
        exact_amount_match = pattern.exact_amount
    elif owner_cfg and owner_cfg["cadence"] in _CADENCE_BY_NAME:
        cadence = owner_cfg["cadence"]
        cad_spec = _CADENCE_BY_NAME[cadence]
        cadence_days, mo_mult, yr_mult = cad_spec[1], cad_spec[4], cad_spec[5]
        schedule_basis = "owner_confirmed_schedule"
        active_rc = None
        cal_anchor_day = latest.tx.local_date.day if latest else None
        pattern_start_d = g_sorted[0].tx.local_date if g_sorted else None
        exact_date_match = exact_amount_match = False
    else:
        cadence = "unknown" if len(unique_dates) < 2 else "irregular"
        cadence_days = None
        schedule_basis = "insufficient_evidence"
        active_rc = None
        cal_anchor_day = None
        pattern_start_d = g_sorted[0].tx.local_date if g_sorted else None
        exact_date_match = exact_amount_match = False

    conf_label, conf_score, conf_reasons = _compute_detection_confidence(
        is_explicit=is_explicit,
        has_owner_config=has_owner_cfg,
        is_dedicated_acct=is_dedicated_acct,
        pattern=pattern,
        charge_count=len(g_sorted),
        cadence=cadence,
    )

    verified_plan = owner_cfg["verified_plan"] if owner_cfg else None
    inferred_plan: Optional[str] = None
    plan_scope: Optional[str] = owner_cfg["plan_scope"] if owner_cfg else None
    if latest is not None:
        l_item_desc, _ = _primary_item_description(latest.tx)
        inf_p, inf_sc, _, _ = _extract_plan_and_period_hints(f"{latest.tx.merchant or ''} {latest.tx.title or ''} {l_item_desc}")
        inferred_plan = inf_p if verified_plan is None else None
        if plan_scope is None:
            plan_scope = inf_sc
    plan_verif_status = "verified" if verified_plan is not None else ("inferred_from_text" if inferred_plan is not None else "unknown")

    # Account migration tracking (never split a moved subscription)
    all_acc_ids: List[str] = []
    all_acc_displays: List[str] = []
    migration_history: List[Dict[str, Any]] = []
    prev_acc_id: Optional[str] = None
    for x in g_sorted:
        aid = x.account.account_id
        if aid not in all_acc_ids:
            all_acc_ids.append(aid)
            all_acc_displays.append(x.account.display_name)
        if prev_acc_id is not None and aid != prev_acc_id:
            migration_history.append(
                {
                    "from_account_id": prev_acc_id,
                    "to_account_id": aid,
                    "to_account_display": x.account.display_name,
                    "migration_date": x.tx.local_date.isoformat(),
                    "transaction_id": x.tx.transaction_id,
                }
            )
        prev_acc_id = aid

    # Point-in-time read-only financial & shared settlement reconstruction
    recon = _reconstruct_series_charges(
        g_sorted,
        entry_effect_fn=entry_effect_fn,
        adv_by_tx=adv_by_tx,
        effective_as_of=effective_as_of,
        dataset_as_of=dataset.as_of_date,
        snapshot_as_of=dataset.canonical_snapshot_date,
        initial_participants=owner_cfg["participants"] if owner_cfg else (),
    )
    per_charge_metrics = recon["per_charge"]
    limitation_note: Optional[str] = (
        f"{disp_name} ({ccy}): obligation contains legacy undated forfeited/written-off amount(s); "
        f"point-in-time reconstruction as of {effective_as_of.isoformat()} reflects dated events only."
        if recon["has_undated_limitation"]
        else None
    )

    if per_charge_metrics:
        latest_gross = per_charge_metrics[-1]["gross"]
        latest_personal = per_charge_metrics[-1]["personal"]
        latest_is_friend_paid = latest.tx.transaction_type == "shared_payment_friend_paid" if latest else False
        latest_is_treat = per_charge_metrics[-1]["has_treat"]
        # Scenario 074 / 072: If an effective-dated price change takes effect after last observed charge
        # (e.g., resuming from pause at a new price) or latest charge is a mid-cycle proration, anchor
        # forward recurring expected amount to the effective configured plan price.
        if owner_cfg is not None:
            eff_pd = owner_cfg.get("effective_price_date")
            latest_is_proration = bool(
                latest is not None
                and (
                    "prorat" in f"{latest.tx.title or ''} {latest.tx.summary_description or ''}".lower()
                    or any(
                        "prorat" in f"{it.description} {it.note or ''}".lower()
                        or (it.component_type or "").lower() in ("proration", "prorated_debit", "prorated_credit")
                        for it in latest.tx.items
                    )
                )
            )
            if (eff_pd is not None and latest is not None and eff_pd > latest.tx.local_date) or (
                latest_is_proration and owner_cfg["expected_amount"] is not None
            ):
                if owner_cfg["expected_amount"] is not None:
                    latest_gross = owner_cfg["expected_amount"]
                    if owner_cfg["personal_amount"] is not None:
                        latest_personal = owner_cfg["personal_amount"]
                    elif owner_cfg["reimbursable_amount"] is not None:
                        latest_personal = max(D_ZERO, q2(latest_gross - owner_cfg["reimbursable_amount"], currency=ccy))
                    else:
                        latest_personal = latest_gross
            if owner_cfg.get("active_share_entry") is not None and owner_cfg["active_share_entry"]["_owner_share_dec"] is not None:
                latest_personal = owner_cfg["active_share_entry"]["_owner_share_dec"]
    elif owner_cfg is not None:
        latest_gross = owner_cfg["expected_amount"] if owner_cfg["expected_amount"] is not None else D_ZERO
        if owner_cfg["personal_amount"] is not None:
            latest_personal = owner_cfg["personal_amount"]
        elif owner_cfg["reimbursable_amount"] is not None:
            latest_personal = max(D_ZERO, q2(latest_gross - owner_cfg["reimbursable_amount"], currency=ccy))
        else:
            latest_personal = latest_gross
        latest_is_friend_paid = latest_is_treat = False
    else:
        latest_gross = latest_personal = D_ZERO
        latest_is_friend_paid = latest_is_treat = False

    participants = recon["participants"]
    is_shared_sub = (
        bool(participants)
        or (latest is not None and latest.tx.transaction_type in ("subscription_shared", "shared_payment_friend_paid"))
        or any(m["friend_share"] > D_ZERO for m in per_charge_metrics)
    )
    billing_role = (
        "owner_reimburses_payer" if latest_is_friend_paid
        else "owner_treats_others" if (latest_is_treat and not participants)
        else "owner_pays_all" if is_shared_sub
        else "individual"
    )
    # Scenario 078: Apply effective-dated mid-month payer & participant share changes without duplicating identity
    if owner_cfg is not None and owner_cfg.get("active_payer_entry") is not None:
        ap = owner_cfg["active_payer_entry"]
        if ap.get("billing_role"):
            billing_role = ap["billing_role"]
        elif ap.get("payer", "").lower() != "owner":
            billing_role = "owner_reimburses_payer"
        else:
            billing_role = "owner_pays_all" if is_shared_sub else "individual"

    is_cancelled = bool(owner_cfg and owner_cfg["is_cancelled_as_of"]) or (
        active_rc is not None
        and active_rc.end_mode == "after_n_occurrences"
        and active_rc.end_occurrences is not None
        and len(g_sorted) >= active_rc.end_occurrences
    )
    service_end_d: Optional[date] = owner_cfg.get("service_end_date") if owner_cfg else None
    is_paused = bool(owner_cfg and owner_cfg.get("is_paused_as_of") and not is_cancelled)

    obs_med_interval: Optional[int] = None
    if intervals and schedule_basis == "inferred_interval_days":
        mi = median_decimal([Decimal(iv) for iv in intervals])
        if mi is not None and mi > D_ZERO:
            obs_med_interval = max(1, int(mi.quantize(Decimal("1"), rounding=ROUND_HALF_UP)))

    expected_next: Optional[date] = None
    has_valid_cadence = cadence in _CADENCE_BY_NAME or active_rc is not None
    if not is_cancelled and not is_paused and has_valid_cadence:
        if latest is not None:
            # If resumed after a pause period, advance next renewal past pause end date!
            base_anchor_date = latest.tx.local_date
            if owner_cfg and owner_cfg.get("pause_periods"):
                for pp in owner_cfg["pause_periods"]:
                    pe_d = _parse_optional_iso_date(pp.get("end"))
                    if pe_d is not None and pe_d > base_anchor_date:
                        base_anchor_date = pe_d
            expected_next = _next_renewal_date(
                base_anchor_date,
                cadence,
                anchor_day=cal_anchor_day,
                start_date=pattern_start_d,
                recur_config=active_rc,
                observed_interval_days=obs_med_interval,
            )
            if expected_next is not None and active_rc is not None:
                sid_chk = f"sub:{ccy}:{s_key}"
                spec_chk = ScheduleSpec(
                    schedule_id=sid_chk, name=disp_name, currency=ccy, amount=latest_gross,
                    date_rule=active_rc, cadence=cadence,
                    exact_date=bool(owner_cfg["exact_date"]) if owner_cfg else False,
                    lookback_days=owner_cfg["lookback_days"] if owner_cfg else DEFAULT_POSTED_LOOKBACK_DAYS,
                )
                posted_chk = [PostedScheduleTransaction(sid_chk, x.tx.local_date, x.tx.transaction_id, q2(x.tx.verified_total, currency=ccy)) for x in g_sorted[-3:]]
                if is_schedule_occurrence_posted(spec_chk, expected_next, posted_chk):
                    expected_next = _next_renewal_date(
                        expected_next, cadence, anchor_day=cal_anchor_day, start_date=pattern_start_d,
                        recur_config=active_rc, observed_interval_days=obs_med_interval,
                    )
        elif active_rc is not None:
            fut = get_schedule_dates(active_rc, start=active_rc.start, count=1)
            expected_next = fut[0] if fut else None

    # Scenario 080: Honor explicit contract grace_period_days when configured
    grace_days = (
        owner_cfg["grace_period_days"]
        if (owner_cfg is not None and owner_cfg.get("grace_period_days") is not None)
        else max(5, (cadence_days or 30) // 5)
    )
    if is_cancelled:
        if service_end_d is not None and service_end_d > effective_as_of:
            status, renewal_state, expected_next = "cancelled_active_until_term_end", "cancelled_active_until_service_end", None
        else:
            status, renewal_state, expected_next = "cancelled_confirmed", "ended_by_owner_confirmation", None
    elif is_paused:
        status, renewal_state, expected_next = "paused", "paused_by_owner", None
    elif cadence == "unknown" and len(g_sorted) <= 1 and not has_owner_cfg:
        status, renewal_state, expected_next = "insufficient_evidence", "insufficient_observations", None
    elif cadence in ("unknown", "irregular"):
        status, renewal_state, expected_next = "cadence_unverified", "unverified_cadence", None
    elif expected_next is None:
        status = "cancelled_confirmed" if (active_rc is not None and active_rc.end_mode != "never") else "cadence_unverified"
        renewal_state = "no_future_occurrence"
    elif effective_as_of > expected_next + timedelta(days=grace_days):
        status, renewal_state = "missing_expected_renewal", "overdue_unobserved"
    elif effective_as_of <= expected_next <= effective_as_of + timedelta(days=upcoming_window_days):
        status, renewal_state = "upcoming_renewal", "upcoming_within_window"
    elif effective_as_of > expected_next:
        status, renewal_state = "active", "due_within_grace_window"
    else:
        status, renewal_state = "active", "scheduled_future"

    has_established_cost = (
        mo_mult is not None
        and yr_mult is not None
        and status not in ("cancelled_confirmed", "cancelled_active_until_term_end", "paused", "insufficient_evidence", "cadence_unverified")
        and (bool(per_charge_metrics) or (owner_cfg is not None and owner_cfg["expected_amount"] is not None))
    )
    if has_established_cost:
        assert mo_mult is not None and yr_mult is not None
        gross_monthly: Optional[Decimal] = q2(latest_gross * mo_mult)
        gross_annual: Optional[Decimal] = q2(latest_gross * yr_mult)
        personal_monthly: Optional[Decimal] = q2(latest_personal * mo_mult)
        personal_annual: Optional[Decimal] = q2(latest_personal * yr_mult)
        exp_next_gross: Optional[Decimal] = latest_gross if expected_next is not None else None
        exp_next_personal: Optional[Decimal] = latest_personal if expected_next is not None else None
    else:
        gross_monthly = gross_annual = personal_monthly = personal_annual = None
        exp_next_gross = exp_next_personal = None

    # Price changes, shared contribution changes, refund adjustments & unexpected/duplicate charges
    service_price_changes: List[Dict[str, Any]] = []
    series_shared_changes: List[Dict[str, Any]] = []
    series_refund_adjs: List[Dict[str, Any]] = []
    series_unexpected: List[Dict[str, Any]] = []
    if len(per_charge_metrics) >= 2:
        for i in range(1, len(per_charge_metrics)):
            pm, cm = per_charge_metrics[i - 1], per_charge_metrics[i]
            prev_e, curr_e = pm["entry"], cm["entry"]
            p_gross, c_gross = pm["gross"], cm["gross"]
            p_pers, c_pers = pm["personal"], cm["personal"]

            if c_gross != p_gross:
                p_item_d, _ = _primary_item_description(prev_e.tx)
                c_item_d, _ = _primary_item_description(curr_e.tx)
                _, _, p_per, p_tier_toks = _extract_plan_and_period_hints(f"{prev_e.tx.title} {p_item_d}")
                _, _, c_per, c_tier_toks = _extract_plan_and_period_hints(f"{curr_e.tx.title} {c_item_d}")
                pc_item = _build_price_change_record(
                    service=disp_name, service_key=s_key, prev=prev_e, curr=curr_e,
                    prev_gross=p_gross, curr_gross=c_gross, prev_personal=p_pers, curr_personal=c_pers,
                    prev_refund=pm["refunded"], curr_refund=cm["refunded"], cadence=cadence,
                    prev_plan_tokens=p_tier_toks, curr_plan_tokens=c_tier_toks,
                    prev_period_hint=p_per, curr_period_hint=c_per,
                )
                service_price_changes.append(pc_item)
            elif pm["friend_share"] != cm["friend_share"] or pm["participants"] != cm["participants"]:
                if classification != "recurring_non_subscription":
                    series_shared_changes.append(
                        {
                            "service": disp_name,
                            "service_key": s_key,
                            "previous_date": prev_e.tx.local_date.isoformat(),
                            "latest_date": curr_e.tx.local_date.isoformat(),
                            "gross_amount": money_str(c_gross),
                            "previous_personal_amount": money_str(p_pers),
                            "latest_personal_amount": money_str(c_pers),
                            "personal_change_amount": money_str(q2(c_pers - p_pers)),
                            "previous_participants": list(pm["participants"]),
                            "latest_participants": list(cm["participants"]),
                            "attribution": "shared_contribution_change",
                            "previous_tx_id": prev_e.tx.transaction_id,
                            "latest_tx_id": curr_e.tx.transaction_id,
                            "latest_source_ref": curr_e.source_ref(),
                        }
                    )
            elif cm["refunded"] != pm["refunded"] and classification != "recurring_non_subscription":
                series_refund_adjs.append(
                    {
                        "service": disp_name,
                        "service_key": s_key,
                        "previous_date": prev_e.tx.local_date.isoformat(),
                        "latest_date": curr_e.tx.local_date.isoformat(),
                        "gross_amount": money_str(c_gross),
                        "previous_personal_amount": money_str(p_pers),
                        "latest_personal_amount": money_str(c_pers),
                        "refunded_amount": money_str(cm["refunded"]),
                        "attribution": "refund_or_adjustment",
                        "latest_tx_id": curr_e.tx.transaction_id,
                        "latest_source_ref": curr_e.source_ref(),
                    }
                )

        dup_ids = set(pattern.duplicate_slot_tx_ids) if pattern else set()
        short_gap_cut = max(2, cad_spec[2] // 2) if cad_spec is not None else (max(2, cadence_days // 2) if cadence_days else None)
        if short_gap_cut is not None and classification != "recurring_non_subscription":
            for i in range(1, len(g_sorted)):
                prev_e, curr_e = g_sorted[i - 1], g_sorted[i]
                gap = (curr_e.tx.local_date - prev_e.tx.local_date).days
                is_dup_slot = curr_e.tx.transaction_id in dup_ids
                if gap < short_gap_cut or is_dup_slot:
                    same_amt = q2(curr_e.tx.verified_total) == q2(prev_e.tx.verified_total)
                    series_unexpected.append(
                        {
                            "service": disp_name,
                            "service_key": s_key,
                            "charge_classification": "potential_duplicate_payment" if (same_amt and (gap <= 3 or is_dup_slot)) else "unexpected_off_cadence_charge",
                            "transaction_id": curr_e.tx.transaction_id,
                            "prior_transaction_id": prev_e.tx.transaction_id,
                            "charge_date": curr_e.tx.local_date.isoformat(),
                            "days_since_previous": gap,
                            "expected_cadence": cadence,
                            "amount": money_str(q2(curr_e.tx.verified_total)),
                            "requires_owner_review": True,
                            "source_ref": curr_e.source_ref(),
                            "prior_source_ref": prev_e.source_ref(),
                            "reason": f"Billed {gap} day(s) after prior charge despite {cadence} cadence.",
                        }
                    )

    payment_history = [
        {
            "transaction_id": m["entry"].tx.transaction_id,
            "date": m["entry"].tx.local_date.isoformat(),
            "account_id": m["entry"].account.account_id,
            "account_display": m["entry"].account.display_name,
            "gross_amount": money_str(m["gross"]),
            "cash_paid": money_str(m["cash_paid"]),
            "personal_net_cost": money_str(m["personal"]),
            "friend_share": money_str(m["friend_share"]),
            "refunded_amount": money_str(m["refunded"]),
            "purchase_currency": m["entry"].tx.purchase_currency,
            "purchase_amount": money_str(q2(m["entry"].tx.purchase_amount)) if m["entry"].tx.purchase_amount is not None else None,
            "subtotal": money_str(m["subtotal"]) if m["subtotal"] is not None else None,
            "tax_amount": money_str(m["tax"]) if m["tax"] is not None else None,
        }
        for m in per_charge_metrics[-_MAX_PAYMENT_HISTORY:]
    ]

    id_review_reasons = list(id_rev_reasons)
    if classification == "inferred_recurring_subscription":
        id_review_reasons.append("Inferred from recurring non-explicit purchases; owner confirmation recommended.")
    if not disp_name or disp_name.lower().startswith("tx_"):
        id_review_reasons.append("Merchant/service name is missing or generic; owner review required.")

    # Scenario 071: Early free-trial conversion due to billing timezone
    trial_info: Optional[Dict[str, Any]] = None
    if owner_cfg is not None and owner_cfg.get("trial_end_date") is not None:
        ted = owner_cfg["trial_end_date"]
        first_paid = next((x for x in g_sorted if q2(x.tx.verified_total, currency=ccy) > D_ZERO), None)
        early_flag = bool(first_paid is not None and first_paid.tx.local_date < ted)
        diff_days = (ted - first_paid.tx.local_date).days if (early_flag and first_paid is not None) else 0
        trial_info = {
            "trial_end_date": ted.isoformat(),
            "billing_timezone": owner_cfg.get("billing_timezone"),
            "first_paid_charge_date": first_paid.tx.local_date.isoformat() if first_paid else None,
            "early_trial_conversion_flag": early_flag,
            "timing_difference_days": diff_days,
            "note": (
                f"Paid charge posted {diff_days} day(s) before local trial end ({ted.isoformat()}) "
                f"under billing timezone {owner_cfg.get('billing_timezone') or 'unspecified'}; "
                "only the posted charge is recognized."
                if early_flag
                else "No early trial-to-paid billing timing discrepancy observed."
            ),
        }

    # Scenario 072: Mid-cycle upgrade prorated debit + linked prorated credit under ONE contract
    proration_adjustments: List[Dict[str, Any]] = []
    proration_net = D_ZERO
    seen_pror_ids: set[str] = set()
    for m_item in per_charge_metrics:
        tx_p = m_item["entry"].tx
        txt_p = f"{tx_p.title or ''} {tx_p.summary_description or ''} " + " ".join(
            f"{it.description} {it.note or ''} {it.component_type or ''}" for it in tx_p.items
        )
        if "prorat" in txt_p.lower():
            seen_pror_ids.add(tx_p.transaction_id)
            proration_net += m_item["gross"]
            proration_adjustments.append(
                {
                    "transaction_id": tx_p.transaction_id,
                    "date": tx_p.local_date.isoformat(),
                    "direction": "debit",
                    "amount": money_str(m_item["gross"], currency=ccy),
                    "description": tx_p.title,
                }
            )
        for ref_e in dataset.refunds_by_original_tx.get(tx_p.transaction_id, ()):
            if ref_e.tx.local_date <= effective_as_of and ref_e.tx.transaction_id not in seen_pror_ids:
                r_txt = f"{ref_e.tx.title or ''} {ref_e.tx.summary_description or ''} " + " ".join(
                    f"{it.description} {it.note or ''} {it.component_type or ''}" for it in ref_e.tx.items
                )
                if "prorat" in r_txt.lower() or "upgrade" in r_txt.lower() or "credit" in r_txt.lower():
                    seen_pror_ids.add(ref_e.tx.transaction_id)
                    r_amt = q2(ref_e.tx.verified_total, currency=ccy)
                    proration_net -= r_amt
                    proration_adjustments.append(
                        {
                            "transaction_id": ref_e.tx.transaction_id,
                            "date": ref_e.tx.local_date.isoformat(),
                            "direction": "credit",
                            "amount": money_str(r_amt, currency=ccy),
                            "linked_to_tx_id": tx_p.transaction_id,
                            "description": ref_e.tx.title,
                        }
                    )

    # Scenario 076: Processor-rename history across observed merchant descriptors
    merchant_descriptors_observed: List[str] = []
    processor_rename_history: List[Dict[str, Any]] = []
    prev_merch: Optional[str] = None
    for x in g_sorted:
        m_raw = (x.tx.merchant or "").strip()
        if not m_raw:
            continue
        if m_raw not in merchant_descriptors_observed:
            merchant_descriptors_observed.append(m_raw)
        if prev_merch is not None and m_raw.lower() != prev_merch.lower():
            processor_rename_history.append(
                {
                    "from_merchant": prev_merch,
                    "to_merchant": m_raw,
                    "effective_date": x.tx.local_date.isoformat(),
                    "transaction_id": x.tx.transaction_id,
                }
            )
        prev_merch = m_raw

    # Scenarios 077 & 079: Invoice-to-payment matching (retries & duplicate annual invoices)
    invoice_reconciliation: Optional[Dict[str, Any]] = None
    if owner_cfg is not None and owner_cfg.get("invoices"):
        pay_rows: List[Dict[str, Any]] = []
        for x in g_sorted:
            p_inv_id = (x.tx.metadata_provenance or {}).get("invoice_id") if isinstance(x.tx.metadata_provenance, dict) else None
            pay_rows.append(
                {
                    "transaction_id": x.tx.transaction_id,
                    "date": x.tx.local_date.isoformat(),
                    "amount": money_str(q2(x.tx.verified_total, currency=ccy), currency=ccy),
                    "currency": ccy,
                    "status": x.tx.payment_status or "posted",
                    "invoice_id": p_inv_id,
                }
            )
        for fp in owner_cfg.get("failed_payments") or ():
            fp_d = _parse_optional_iso_date(fp.get("date") or fp.get("local_date"))
            if fp_d is None or fp_d <= effective_as_of:
                pay_rows.append(fp)
        invoice_reconciliation = match_renewal_payments_to_invoices(
            owner_cfg["invoices"], pay_rows, currency=ccy
        )
        if invoice_reconciliation["duplicate_invoice_ambiguity"]:
            id_review_reasons.append(
                "Duplicate renewal invoices detected for the same billing period; "
                "flagged for owner review and deduplicated so forecasts do not project two plans."
            )

    # Scenario 080: Separate amount, service period, due date, grace date, overdue flag, and late fees
    contract_billing_terms: Optional[Dict[str, Any]] = None
    if owner_cfg is not None and (
        owner_cfg.get("grace_period_days") is not None
        or owner_cfg.get("due_date") is not None
        or owner_cfg.get("grace_date") is not None
        or owner_cfg.get("service_period") is not None
        or owner_cfg.get("next_cycle_amount") is not None
        or owner_cfg.get("upcoming_price_changes")
        or owner_cfg.get("late_fee_transaction_ids")
    ):
        eff_due_d = owner_cfg.get("due_date") or expected_next
        eff_grace_d = owner_cfg.get("grace_date") or (
            eff_due_d + timedelta(days=grace_days) if eff_due_d is not None else None
        )
        paid_for_due = bool(
            eff_due_d is not None
            and any(
                abs((x.tx.local_date - eff_due_d).days) <= max(grace_days, DEFAULT_POSTED_LOOKBACK_DAYS)
                and x.tx.local_date >= eff_due_d - timedelta(days=DEFAULT_POSTED_LOOKBACK_DAYS)
                for x in g_sorted
            )
        )
        is_past_due_d = bool(eff_due_d is not None and not paid_for_due and effective_as_of > eff_due_d)
        is_overdue_d = bool(eff_grace_d is not None and not paid_for_due and effective_as_of > eff_grace_d)
        upc_next_amt = owner_cfg.get("next_cycle_amount")
        upc_next_date: Optional[str] = None
        if upc_next_amt is None and owner_cfg.get("upcoming_price_changes"):
            upc0 = owner_cfg["upcoming_price_changes"][0]
            upc_next_amt = _parse_optional_money(upc0.get("amount"))
            upc_next_date = upc0.get("effective_date")
        elif owner_cfg.get("upcoming_price_changes"):
            upc_next_date = owner_cfg["upcoming_price_changes"][0].get("effective_date")

        late_fee_ids = owner_cfg.get("late_fee_transaction_ids") or set()
        late_fees_obs: List[Dict[str, Any]] = []
        if late_fee_ids:
            for e_all in dataset.canonical_entries:
                if e_all.tx.local_date <= effective_as_of and e_all.tx.transaction_id in late_fee_ids:
                    late_fees_obs.append(
                        {
                            "transaction_id": e_all.tx.transaction_id,
                            "date": e_all.tx.local_date.isoformat(),
                            "amount": money_str(q2(e_all.tx.verified_total, currency=ccy), currency=ccy),
                            "description": e_all.tx.title,
                        }
                    )
        contract_billing_terms = {
            "current_amount": money_str(latest_gross, currency=ccy),
            "next_cycle_amount": money_str(upc_next_amt, currency=ccy) if upc_next_amt is not None else None,
            "next_cycle_effective_date": upc_next_date,
            "service_period": owner_cfg.get("service_period"),
            "due_date": eff_due_d.isoformat() if eff_due_d else None,
            "grace_period_days": grace_days,
            "grace_date": eff_grace_d.isoformat() if eff_grace_d else None,
            "is_past_due_date": is_past_due_d,
            "is_overdue": is_overdue_d,
            "late_fees_observed": late_fees_obs,
        }

    latest_acct_id = latest.account.account_id if latest is not None else (owner_cfg["account_id"] or "unassigned")
    latest_acct_disp = (
        latest.account.display_name if latest is not None
        else (
            dataset.accounts_by_id[owner_cfg["account_id"]].display_name
            if (owner_cfg and owner_cfg["account_id"] in dataset.accounts_by_id)
            else (owner_cfg["account_id"] or "Owner-Confirmed Schedule")
        )
    )

    record: Dict[str, Any] = {
        "service_key": s_key,
        "service": disp_name,
        "service_provider": provider_disp,
        "plan": verified_plan or inferred_plan,
        "verified_plan": verified_plan,
        "inferred_plan": inferred_plan,
        "plan_verification_status": plan_verif_status,
        "plan_scope": plan_scope or "unknown",
        "category": primary_cat,
        "subcategory": primary_subcat,
        "account_id": latest_acct_id,
        "account_display": latest_acct_disp,
        "all_account_ids": all_acc_ids if all_acc_ids else ([latest_acct_id] if latest_acct_id != "unassigned" else []),
        "all_accounts": all_acc_displays if all_acc_displays else [latest_acct_disp],
        "account_migrated": bool(migration_history),
        "account_migration_history": migration_history,
        "dedicated_subscription_account": is_dedicated_acct,
        "classification": classification,
        "detection_source": detection_source,
        "is_confirmed_subscription": classification in ("confirmed_subscription", "owner_confirmed_schedule"),
        "currency": ccy,
        "cadence": cadence,
        "cadence_days": cadence_days,
        "schedule_basis": schedule_basis,
        "calendar_anchor_day": cal_anchor_day,
        "pattern_start_date": pattern_start_d.isoformat() if pattern_start_d else None,
        "recurrence_rule": _serialize_recur_config(active_rc) if (active_rc is not None and schedule_basis in ("owner_confirmed_schedule", "confirmed_calendar_anchor")) else None,
        "exact_date_match": exact_date_match,
        "exact_amount_match": exact_amount_match,
        "cadence_confidence": conf_label,
        "detection_confidence": conf_label,
        "detection_confidence_score": str(conf_score),
        "detection_confidence_reasons": conf_reasons,
        "observed_intervals_days": intervals,
        "charge_count": len(g_sorted),
        "first_charge_date": g_sorted[0].tx.local_date.isoformat() if g_sorted else None,
        "last_charge_date": latest.tx.local_date.isoformat() if latest else None,
        "expected_next_renewal_date": expected_next.isoformat() if expected_next else None,
        "expected_next_amount_gross": money_str(exp_next_gross) if exp_next_gross is not None else None,
        "expected_next_amount_personal": money_str(exp_next_personal) if exp_next_personal is not None else None,
        "latest_amount": money_str(latest_gross),
        "personal_net_cost_per_cycle": money_str(latest_personal),
        "gross_monthly_equivalent": money_str(gross_monthly) if gross_monthly is not None else None,
        "gross_annual_equivalent": money_str(gross_annual) if gross_annual is not None else None,
        "personal_monthly_equivalent": money_str(personal_monthly) if personal_monthly is not None else None,
        "personal_annual_equivalent": money_str(personal_annual) if personal_annual is not None else None,
        "is_shared": is_shared_sub,
        "shared_billing_role": billing_role,
        "shared_participants": sorted(participants),
        "shared_participant_breakdown": recon["participant_breakdown"],
        "total_billed_historical": money_str(recon["total_billed"]),
        "total_cash_paid_historical": money_str(recon["total_cash_paid"]),
        "total_personal_net_historical": money_str(recon["total_personal_net"]),
        "total_refunded_historical": money_str(recon["total_refunded"]),
        "shared_contributions_expected": money_str(recon["shared_expected"]),
        "shared_contributions_received": money_str(recon["shared_received"]),
        "shared_contributions_advance_applied": money_str(recon["shared_advance_applied"]),
        "outstanding_reimbursements": money_str(recon["shared_outstanding"]),
        "outstanding_payables": money_str(recon["payable_outstanding"]),
        "repayments_paid_to_payer": money_str(recon["payable_repaid"]),
        "status": status,
        "renewal_state": renewal_state,
        "cancelled_on": owner_cfg["cancelled_on"] if (owner_cfg and is_cancelled) else None,
        "service_end_date": service_end_d.isoformat() if service_end_d is not None else None,
        "is_paused": is_paused,
        "active_pause_period": owner_cfg["active_pause_period"] if owner_cfg else None,
        "pause_periods": owner_cfg["pause_periods"] if owner_cfg else [],
        "contract_id": owner_cfg["contract_id"] if owner_cfg else None,
        "upcoming_price_changes": owner_cfg["upcoming_price_changes"] if owner_cfg else [],
        "schedule_rule_history": owner_cfg["schedule_rule_history"] if owner_cfg else [],
        "merchant_descriptors_observed": merchant_descriptors_observed,
        "processor_rename_history": processor_rename_history,
        "trial_conversion": trial_info,
        "proration_adjustments": proration_adjustments,
        "net_proration_adjustment": money_str(q2(proration_net, currency=ccy), currency=ccy) if proration_adjustments else None,
        "payer_history": owner_cfg["payer_history"] if owner_cfg else [],
        "active_payer": owner_cfg["active_payer_entry"]["payer"] if (owner_cfg and owner_cfg.get("active_payer_entry")) else None,
        "participant_share_history": owner_cfg["participant_share_history"] if owner_cfg else [],
        "active_participant_shares": (
            owner_cfg["active_share_entry"]["participant_shares"]
            if (owner_cfg and owner_cfg.get("active_share_entry"))
            else None
        ),
        "invoice_reconciliation": invoice_reconciliation,
        "duplicate_invoice_ambiguity": bool(invoice_reconciliation and invoice_reconciliation["duplicate_invoice_ambiguity"]),
        "contract_billing_terms": contract_billing_terms,
        "equivalent_service_group": owner_cfg["equivalent_service_group"] if owner_cfg else None,
        "identity_review_required": bool(id_rev_flag or id_review_reasons),
        "identity_review_reasons": id_review_reasons,
        "price_change": service_price_changes[-1] if service_price_changes else None,
        "price_change_count": len(service_price_changes),
        "payment_history": payment_history,
        "payment_history_truncated": len(per_charge_metrics) > _MAX_PAYMENT_HISTORY,
        "transaction_ids": [x.tx.transaction_id for x in g_sorted],
        "latest_source_ref": latest.source_ref() if latest else None,
        "supporting_evidence_refs": [x.source_ref() for x in g_sorted[-_MAX_EVIDENCE_REFS:]],
        "project_in_forecast": (
            status in ("active", "upcoming_renewal")
            and primary_cat not in _VARIABLE_ONLY_CATEGORIES
            and has_valid_cadence
        ),
    }

    if classification == "recurring_non_subscription":
        return {"kind": "recurring_non_subscription", "record": record}

    upcoming_item: Optional[Dict[str, Any]] = None
    missing_item: Optional[Dict[str, Any]] = None
    if status == "upcoming_renewal" and expected_next is not None:
        upcoming_item = {
            "service": disp_name,
            "service_key": s_key,
            "account_id": latest_acct_id,
            "account_display": latest_acct_disp,
            "expected_next_renewal_date": expected_next.isoformat(),
            "days_until_renewal": (expected_next - effective_as_of).days,
            "expected_gross_amount": money_str(latest_gross),
            "expected_personal_amount": money_str(latest_personal),
            "cadence": cadence,
            "schedule_basis": schedule_basis,
            "note": "Predicted renewal based on verified history/schedule; does not prove payment occurred.",
        }
    elif status == "missing_expected_renewal" and expected_next is not None:
        missing_item = {
            "service": disp_name,
            "service_key": s_key,
            "last_charge_date": latest.tx.local_date.isoformat() if latest else None,
            "expected_next_renewal_date": expected_next.isoformat(),
            "days_past_expected": (effective_as_of - expected_next).days,
            "last_amount": money_str(latest_gross),
            "latest_source_ref": latest.source_ref() if latest else None,
            "note": "Expected renewal not observed; an overdue charge does not prove cancellation. Verify whether cancelled, delayed, or billed on another account.",
        }

    return {
        "kind": "subscription",
        "record": record,
        "recon": recon,
        "gross_monthly": gross_monthly,
        "gross_annual": gross_annual,
        "personal_monthly": personal_monthly,
        "personal_annual": personal_annual,
        "price_changes": service_price_changes,
        "shared_contrib_changes": series_shared_changes,
        "refund_adjustments": series_refund_adjs,
        "unexpected_charges": series_unexpected,
        "upcoming_renewal": upcoming_item,
        "missing_renewal": missing_item,
        "limitation": limitation_note,
        "provider_key": normalize_key(provider_disp) or s_key,
    }


def analyze_subscriptions(
    dataset: IntelligenceDataset,
    *,
    currency: Optional[str] = None,
    account_id: Optional[str] = None,
    as_of_date: Optional[date] = None,
    upcoming_window_days: int = _DEFAULT_UPCOMING_DAYS,
) -> Dict[str, Any]:
    """Feature 3 — Full Subscription Intelligence across all accounts.

    Strictly read-only: never mutates canonical transactions or in-memory `ObligationRecord`s,
    enforces exact point-in-time `as_of_date` isolation, and separates currencies strictly.
    """
    requested_as_of = as_of_date if as_of_date is not None else dataset.as_of_date
    warnings: List[str] = []
    exceeds_cutoff = requested_as_of > dataset.as_of_date
    if exceeds_cutoff:
        effective_as_of = dataset.as_of_date
        warnings.append(
            f"Requested as_of_date ({requested_as_of.isoformat()}) is beyond the dataset's verified cutoff "
            f"({dataset.as_of_date.isoformat()}); clamped evaluation to verified cutoff."
        )
    else:
        effective_as_of = requested_as_of

    if isinstance(upcoming_window_days, bool) or not isinstance(upcoming_window_days, int) or upcoming_window_days < 0:
        upcoming_window_days = _DEFAULT_UPCOMING_DAYS

    entries = dataset.filter_entries(
        currency=currency,
        account_id=account_id,
        end_date=effective_as_of,
        include_historical=False,
    )

    use_fast_effect = effective_as_of == dataset.as_of_date
    essential_cats = dataset.essential_categories()

    def _entry_effect(ent: TxEntry) -> TxSpendingEffect:
        if use_fast_effect:
            return dataset.spending_effect(ent)
        return classify_tx_spending(
            ent.tx,
            refunds_by_original_tx=dataset.refunds_by_original_tx,
            essential_cats=essential_cats,
            as_of_date=effective_as_of,
        )

    candidates_by_ccy, explicit_tx_ids, sub_account_tx_ids, adv_by_tx = _group_subscription_candidates(
        dataset,
        entries=entries,
        entry_effect_fn=_entry_effect,
        currency=currency,
        account_id=account_id,
        effective_as_of=effective_as_of,
    )

    currencies_out: Dict[str, Any] = {}
    charts_out: Dict[str, Any] = {}
    cross_currency_index: Dict[str, List[Tuple[str, str, str]]] = defaultdict(list)

    for ccy in sorted(candidates_by_ccy):
        subs_list: List[Dict[str, Any]] = []
        recurring_non_subs: List[Dict[str, Any]] = []
        one_off_sub_acct: List[Dict[str, Any]] = []
        price_changes: List[Dict[str, Any]] = []
        shared_contrib_changes: List[Dict[str, Any]] = []
        refund_adjustments: List[Dict[str, Any]] = []
        upcoming_renewals: List[Dict[str, Any]] = []
        missing_renewals: List[Dict[str, Any]] = []
        unexpected_charges: List[Dict[str, Any]] = []
        ccy_limitations: List[str] = []

        active_gross_mo = active_gross_yr = active_pers_mo = active_pers_yr = D_ZERO
        missing_gross_mo = missing_gross_yr = missing_pers_mo = missing_pers_yr = D_ZERO
        hist_gross_billed = hist_cash_paid = hist_pers_net = hist_refunded = D_ZERO
        tot_shared_expected = tot_shared_received = tot_outstanding_reimb = tot_outstanding_payables = D_ZERO
        active_count = upcoming_count = missing_count = cancelled_count = insufficient_count = unknown_cadence_count = 0

        for s_key, disp_name, g_entries, owner_cfg, id_rev_flag, id_rev_reasons, provider_disp in sorted(
            candidates_by_ccy[ccy], key=lambda x: x[0]
        ):
            outcome = _evaluate_subscription_series(
                dataset,
                ccy=ccy,
                s_key=s_key,
                disp_name=disp_name,
                g_entries=g_entries,
                owner_cfg=owner_cfg,
                id_rev_flag=id_rev_flag,
                id_rev_reasons=id_rev_reasons,
                provider_disp=provider_disp,
                explicit_tx_ids=explicit_tx_ids,
                sub_account_tx_ids=sub_account_tx_ids,
                adv_by_tx=adv_by_tx,
                entry_effect_fn=_entry_effect,
                effective_as_of=effective_as_of,
                upcoming_window_days=upcoming_window_days,
            )
            if outcome is None:
                continue
            if outcome["kind"] == "one_off":
                one_off_sub_acct.append(outcome["record"])
                continue
            if outcome["kind"] == "recurring_non_subscription":
                recurring_non_subs.append(outcome["record"])
                continue

            record = outcome["record"]
            recon = outcome["recon"]
            status = record["status"]
            if outcome["limitation"]:
                ccy_limitations.append(outcome["limitation"])
            price_changes.extend(outcome["price_changes"])
            shared_contrib_changes.extend(outcome["shared_contrib_changes"])
            refund_adjustments.extend(outcome["refund_adjustments"])
            unexpected_charges.extend(outcome["unexpected_charges"])

            hist_gross_billed += recon["total_billed"]
            hist_cash_paid += recon["total_cash_paid"]
            hist_pers_net += recon["total_personal_net"]
            hist_refunded += recon["total_refunded"]
            tot_shared_expected += recon["shared_expected"]
            tot_shared_received += recon["shared_received"]
            tot_outstanding_reimb += recon["shared_outstanding"]
            tot_outstanding_payables += recon["payable_outstanding"]

            gm, gy, pm_val, py_val = outcome["gross_monthly"], outcome["gross_annual"], outcome["personal_monthly"], outcome["personal_annual"]
            if status in ("active", "upcoming_renewal"):
                active_count += 1
                if outcome["upcoming_renewal"] is not None:
                    upcoming_count += 1
                    upcoming_renewals.append(outcome["upcoming_renewal"])
                if gm is not None and gy is not None and pm_val is not None and py_val is not None:
                    active_gross_mo += gm
                    active_gross_yr += gy
                    active_pers_mo += pm_val
                    active_pers_yr += py_val
            elif status == "missing_expected_renewal":
                missing_count += 1
                if gm is not None and gy is not None and pm_val is not None and py_val is not None:
                    missing_gross_mo += gm
                    missing_gross_yr += gy
                    missing_pers_mo += pm_val
                    missing_pers_yr += py_val
                if outcome["missing_renewal"] is not None:
                    missing_renewals.append(outcome["missing_renewal"])
            elif status in ("cancelled_confirmed", "cancelled_active_until_term_end"):
                cancelled_count += 1
            elif status == "paused":
                pass
            elif status == "insufficient_evidence":
                insufficient_count += 1
                unknown_cadence_count += 1
            else:
                unknown_cadence_count += 1

            subs_list.append(record)
            cross_currency_index[outcome["provider_key"]].append((ccy, disp_name, s_key))

        overlaps = _detect_overlaps_for_currency(ccy, subs_list)
        subs_sorted = sorted(
            subs_list,
            key=lambda s: (
                0 if s["status"] in ("active", "upcoming_renewal") else 1,
                -(q2(s["personal_monthly_equivalent"]) if s["personal_monthly_equivalent"] is not None else q2(s["personal_net_cost_per_cycle"])),
                s["service"],
                s["service_key"],
            ),
        )
        recurring_non_subs.sort(key=lambda s: (s["category"], s["service"], s["service_key"]))
        upcoming_renewals.sort(key=lambda u: (u["expected_next_renewal_date"], u["service"]))

        active_gross_mo, active_gross_yr = q2(active_gross_mo), q2(active_gross_yr)
        active_pers_mo, active_pers_yr = q2(active_pers_mo), q2(active_pers_yr)
        missing_gross_mo, missing_gross_yr = q2(missing_gross_mo), q2(missing_gross_yr)
        missing_pers_mo, missing_pers_yr = q2(missing_pers_mo), q2(missing_pers_yr)
        tot_gross_monthly, tot_gross_annual = q2(active_gross_mo + missing_gross_mo), q2(active_gross_yr + missing_gross_yr)
        tot_personal_monthly, tot_personal_annual = q2(active_pers_mo + missing_pers_mo), q2(active_pers_yr + missing_pers_yr)

        outstanding_shared_items = [
            {
                "service": s["service"],
                "service_key": s["service_key"],
                "shared_billing_role": s["shared_billing_role"],
                "participants": s["shared_participants"],
                "outstanding_reimbursements": s["outstanding_reimbursements"],
                "outstanding_payables": s["outstanding_payables"],
                "latest_source_ref": s["latest_source_ref"],
            }
            for s in subs_sorted
            if q2(s["outstanding_reimbursements"]) > D_ZERO or q2(s["outstanding_payables"]) > D_ZERO
        ]

        currencies_out[ccy] = {
            "currency": ccy,
            "totals": {
                "subscription_count": len(subs_sorted),
                "active_subscription_count": active_count,
                "upcoming_renewal_count": upcoming_count,
                "missing_renewal_count": missing_count,
                "cancelled_count": cancelled_count,
                "insufficient_evidence_count": insufficient_count,
                "known_cadence_count": active_count + missing_count,
                "unknown_cadence_count": unknown_cadence_count,
                "recurring_non_subscription_count": len(recurring_non_subs),
                "one_off_on_subscription_account_count": len(one_off_sub_acct),
                "active_gross_monthly_equivalent": money_str(active_gross_mo),
                "active_gross_annual_equivalent": money_str(active_gross_yr),
                "active_personal_monthly_equivalent": money_str(active_pers_mo),
                "active_personal_annual_equivalent": money_str(active_pers_yr),
                "missing_renewal_gross_monthly_equivalent": money_str(missing_gross_mo),
                "missing_renewal_gross_annual_equivalent": money_str(missing_gross_yr),
                "missing_renewal_personal_monthly_equivalent": money_str(missing_pers_mo),
                "missing_renewal_personal_annual_equivalent": money_str(missing_pers_yr),
                "gross_monthly_equivalent": money_str(tot_gross_monthly),
                "gross_annual_equivalent": money_str(tot_gross_annual),
                "personal_monthly_equivalent": money_str(tot_personal_monthly),
                "personal_annual_equivalent": money_str(tot_personal_annual),
                "historical_gross_billed": money_str(q2(hist_gross_billed)),
                "historical_cash_paid": money_str(q2(hist_cash_paid)),
                "historical_personal_net_spend": money_str(q2(hist_pers_net)),
                "historical_refunded": money_str(q2(hist_refunded)),
                "shared_contributions_expected_total": money_str(q2(tot_shared_expected)),
                "shared_contributions_received_total": money_str(q2(tot_shared_received)),
                "outstanding_shared_reimbursements": money_str(q2(tot_outstanding_reimb)),
                "outstanding_shared_payables": money_str(q2(tot_outstanding_payables)),
            },
            "subscriptions": subs_sorted,
            "recurring_non_subscriptions": recurring_non_subs,
            "one_off_on_subscription_account": one_off_sub_acct,
            "upcoming_renewals": upcoming_renewals,
            "price_changes": price_changes,
            "shared_contribution_changes": shared_contrib_changes,
            "refund_adjustments": refund_adjustments,
            "possible_overlaps": overlaps,
            "missing_expected_renewals": missing_renewals,
            "unexpected_charges": unexpected_charges,
            "outstanding_shared_contributions": outstanding_shared_items,
            "historical_settlement_limitations": ccy_limitations,
        }

        chart_subs = [s for s in subs_sorted if s["personal_monthly_equivalent"] is not None]
        charts_out[ccy] = {
            "recurring_subscription_costs": {
                "chart_type": "bar",
                "title": f"Recurring Subscription Equivalent Cost ({ccy})",
                "currency": ccy,
                "data_kind": "estimated_from_verified_charges",
                "labels": [s["service"] for s in chart_subs],
                "statuses": [s["status"] for s in chart_subs],
                "personal_monthly_values": [s["personal_monthly_equivalent"] for s in chart_subs],
                "active_personal_monthly_values": [
                    s["personal_monthly_equivalent"] if s["status"] in ("active", "upcoming_renewal") else "0.00"
                    for s in chart_subs
                ],
                "gross_monthly_values": [s["gross_monthly_equivalent"] for s in chart_subs],
                "personal_annual_values": [s["personal_annual_equivalent"] for s in chart_subs],
                "reconciled_active_personal_monthly_total": money_str(active_pers_mo),
                "reconciled_missing_renewal_personal_monthly_total": money_str(missing_pers_mo),
                "reconciled_combined_personal_monthly_total": money_str(tot_personal_monthly),
            }
        }

    cross_currency_services = [
        {
            "provider_key": pkey,
            "currencies": sorted({c for c, _, _ in items}),
            "services": [{"currency": c, "service": d, "service_key": k} for c, d, k in items],
            "note": "Same provider appears in multiple billing currencies; kept strictly separate (may reflect currency change or separate regional plans).",
        }
        for pkey, items in sorted(cross_currency_index.items())
        if len({c for c, _, _ in items}) >= 2
    ]

    return {
        "feature": "subscription_intelligence",
        "method": "actual_budget_schedule_discovery_plus_canonical_ledger_reconciliation",
        "as_of_date": effective_as_of.isoformat(),
        "requested_as_of_date": requested_as_of.isoformat(),
        "dataset_verified_cutoff": dataset.as_of_date.isoformat(),
        "as_of_date_exceeds_dataset_cutoff": exceeds_cutoff,
        "filters": {
            "currency": currency.strip().upper() if currency else None,
            "account_id": account_id,
        },
        "warnings": warnings,
        "currencies": currencies_out,
        "cross_currency_services": cross_currency_services,
        "charts": charts_out,
    }
