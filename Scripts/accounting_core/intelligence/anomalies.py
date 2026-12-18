"""Feature 6 — Financial Anomaly Detection (`anomalies.py`).

Explainable, deterministic rules + robust statistics (median, MAD, IQR) flagging:
- Unusually large purchases
- Potential duplicate charges
- Unexpected recurring charges
- Changes in subscription costs
- Unexpected bank or conversion fees
- Unusual merchant, currency, or category spending patterns

Never automatically declares a transaction fraudulent and never mutates or deletes records.
Deduplicates repeated alerts and preserves optional owner review outcomes.
"""

from __future__ import annotations

import bisect
import hashlib
from collections import defaultdict, deque
from datetime import datetime, timedelta
from decimal import Decimal, ROUND_HALF_UP
from typing import Any, Deque, Dict, List, Optional, Tuple

from ..money import money_str
from .dataset import (
    D_HUNDRED,
    D_ZERO,
    IntelligenceDataset,
    TxEntry,
    mad_decimal,
    normalize_key,
    q2,
    safe_div,
)

_ROLLING_WINDOW = 512  # Bounded sorted window keeps anomaly stats O(N log W) over 100-year histories & tracks recent price regimes


class _RollingSortedWindow:
    """Exact sorted sliding window (size <= maxlen) for O(log W) percentile/median/MAD lookup."""

    __slots__ = ("maxlen", "ring", "sorted_vals")

    def __init__(self, maxlen: int = _ROLLING_WINDOW) -> None:
        self.maxlen = maxlen
        self.ring: Deque[Decimal] = deque()
        self.sorted_vals: List[Decimal] = []

    def __len__(self) -> int:
        return len(self.sorted_vals)

    def add(self, val: Decimal) -> None:
        if len(self.ring) >= self.maxlen:
            old = self.ring.popleft()
            idx = bisect.bisect_left(self.sorted_vals, old)
            if idx < len(self.sorted_vals) and self.sorted_vals[idx] == old:
                del self.sorted_vals[idx]
        self.ring.append(val)
        bisect.insort(self.sorted_vals, val)

    def median(self) -> Decimal:
        s = self.sorted_vals
        n = len(s)
        mid = n // 2
        if n % 2 == 1:
            return s[mid]
        return ((s[mid - 1] + s[mid]) / Decimal("2")).quantize(Decimal("0.0001"), rounding=ROUND_HALF_UP)

    def percentile(self, p: Decimal) -> Decimal:
        s = self.sorted_vals
        if len(s) == 1:
            return s[0]
        rank = (p / D_HUNDRED) * Decimal(len(s) - 1)
        lo = int(rank)
        hi = min(lo + 1, len(s) - 1)
        frac = rank - Decimal(lo)
        return (s[lo] + (s[hi] - s[lo]) * frac).quantize(Decimal("0.0001"), rounding=ROUND_HALF_UP)

_DISCLAIMER = (
    "Explainable statistical/rule anomaly for owner review only. "
    "Not a determination of fraud; canonical financial records are unchanged."
)


def _make_alert_id(rule: str, tx_id: str, extra: str = "") -> str:
    digest = hashlib.sha256(f"{rule}|{tx_id}|{extra}".encode("utf-8")).hexdigest()[:12]
    return f"ANOM-{digest.upper()}"


def detect_anomalies(
    dataset: IntelligenceDataset,
    *,
    subscription_report: Optional[Dict[str, Any]] = None,
    currency: Optional[str] = None,
    account_id: Optional[str] = None,
    duplicate_window_hours: int = 48,
    max_alerts: Optional[int] = 10_000,
) -> Dict[str, Any]:
    """Feature 6 — Deterministic, explainable financial anomaly detection."""
    from .subscriptions import analyze_subscriptions

    entries = dataset.filter_entries(currency=currency, account_id=account_id, include_historical=False)
    subs_data = subscription_report or analyze_subscriptions(dataset, currency=currency, account_id=account_id)
    review_map: Dict[str, Any] = dataset.config.get("anomaly_reviews") or {}

    alerts_by_id: Dict[str, Dict[str, Any]] = {}

    def _register(
        *,
        rule: str,
        severity: str,
        entry: Optional[TxEntry],
        tx_id: str,
        ccy: str,
        amount: Decimal,
        local_date_str: str,
        explanation: str,
        metrics: Dict[str, Any],
        extra_key: str = "",
    ) -> None:
        aid = _make_alert_id(rule, tx_id, extra_key)
        if aid in alerts_by_id:
            return
        rev = review_map.get(aid)
        alerts_by_id[aid] = {
            "alert_id": aid,
            "rule": rule,
            "severity": severity,
            "transaction_id": tx_id,
            "account_id": entry.account.account_id if entry else None,
            "account_display": entry.account.display_name if entry else None,
            "currency": ccy,
            "amount": money_str(amount),
            "local_date": local_date_str,
            "explanation": explanation,
            "metrics": metrics,
            "evidence_ref": entry.source_ref() if entry else None,
            "is_fraud_determination": False,
            "disclaimer": _DISCLAIMER,
            "review_status": rev if isinstance(rev, str) else (rev.get("status") if isinstance(rev, dict) else "pending_review"),
        }

    # Index canonical spending entries chronologically
    spending_entries: List[Tuple[TxEntry, Decimal]] = []
    entry_by_tx_id: Dict[str, TxEntry] = {}
    for e in entries:
        entry_by_tx_id[e.tx.transaction_id] = e
        eff = dataset.spending_effect(e)
        if eff.movement_class == "spending" and eff.personal_net_spend > D_ZERO:
            spending_entries.append((e, eff.personal_net_spend))

    # 1. Unusually large purchases (bounded sorted window O(N log W) per (currency, category))
    hist_by_cat: Dict[Tuple[str, str], _RollingSortedWindow] = defaultdict(lambda: _RollingSortedWindow(_ROLLING_WINDOW))
    hist_by_fee_acct: Dict[Tuple[str, str], _RollingSortedWindow] = defaultdict(lambda: _RollingSortedWindow(256))
    seen_fx_by_acct: Dict[str, set[str]] = defaultdict(set)
    seen_merchants_by_ccy: Dict[str, Dict[str, int]] = defaultdict(lambda: defaultdict(int))
    seen_merchants_total_by_ccy: Dict[str, int] = defaultdict(int)
    recent_charges: Dict[Tuple[str, str, str, str], Deque[Tuple[datetime, TxEntry]]] = defaultdict(deque)
    dup_cutoff_delta = timedelta(hours=duplicate_window_hours)
    cycle_cat_totals: Dict[Tuple[str, str], Dict[str, Decimal]] = defaultdict(lambda: defaultdict(lambda: D_ZERO))
    cycle_order: Dict[str, List[str]] = defaultdict(list)
    cycle_seen: Dict[str, set[str]] = defaultdict(set)

    for e, net_amt in spending_entries:
        tx = e.tx
        ccy = tx.currency.upper()
        cat = tx.primary_category
        dt_full = datetime.combine(tx.local_date, tx.local_time)

        # Track cycle order & cycle-category spend
        cyc = tx.income_cycle.strip()
        if cyc:
            if cyc not in cycle_seen[ccy]:
                cycle_seen[ccy].add(cyc)
                cycle_order[ccy].append(cyc)
            cycle_cat_totals[(ccy, cat)][cyc] = q2(cycle_cat_totals[(ccy, cat)][cyc] + net_amt)

        # Rule 1: Unusually large purchase (requires >= 3 prior observations in same currency & category)
        cat_hist = hist_by_cat[(ccy, cat)]
        prior_med: Optional[Decimal] = None
        if len(cat_hist) >= 3 and cat != "Financial Charges":
            prior_med = cat_hist.median()
            q3 = cat_hist.percentile(Decimal("75"))
            # Fast-path: net_amt cannot exceed max(iqr_fence, mad_fence, 2.5*med) unless > q3 and > 2.5*med
            if net_amt > q3 and net_amt > prior_med * Decimal("2.5"):
                q1 = cat_hist.percentile(Decimal("25"))
                _, mad = mad_decimal(cat_hist.sorted_vals)
                assert mad is not None
                iqr = q3 - q1
                scaled_mad = mad * Decimal("1.4826")
                iqr_fence = q3 + Decimal("1.5") * iqr
                mad_fence = prior_med + Decimal("3.5") * scaled_mad
                floor_fence = prior_med * Decimal("2.5")
                threshold = max(iqr_fence, mad_fence, floor_fence)
                if net_amt > threshold and threshold > D_ZERO:
                    mult = safe_div(net_amt, prior_med, scale="0.01") if prior_med > D_ZERO else None
                    _register(
                        rule="unusually_large_purchase",
                        severity="high" if (mult and mult >= Decimal("4.0")) else "medium",
                        entry=e,
                        tx_id=tx.transaction_id,
                        ccy=ccy,
                        amount=net_amt,
                        local_date_str=tx.local_date.isoformat(),
                        explanation=(
                            f"{cat} purchase of {money_str(net_amt)} {ccy} is {mult}x the prior median "
                            f"({money_str(q2(prior_med))} {ccy} across {len(cat_hist)} prior purchases; "
                            f"robust threshold {money_str(q2(threshold))} {ccy})."
                        ),
                        metrics={
                            "category": cat,
                            "prior_count": len(cat_hist),
                            "prior_median": money_str(q2(prior_med)),
                            "prior_mad": money_str(q2(mad)),
                            "prior_iqr": money_str(q2(iqr)),
                            "threshold": money_str(q2(threshold)),
                            "median_multiplier": str(mult) if mult else None,
                        },
                    )
        # Rule 6b (checked BEFORE adding current net_amt to cat_hist): unfamiliar merchant + high spend
        m_key = normalize_key(tx.merchant)
        if m_key:
            total_merch_txs = seen_merchants_total_by_ccy[ccy]
            if total_merch_txs >= 5 and seen_merchants_by_ccy[ccy][m_key] == 0 and len(cat_hist) >= 3:
                med_m = prior_med if prior_med is not None else cat_hist.median()
                if med_m > D_ZERO and net_amt >= med_m * Decimal("2.0"):
                    _register(
                        rule="unfamiliar_merchant_high_spend",
                        severity="medium",
                        entry=e,
                        tx_id=tx.transaction_id,
                        ccy=ccy,
                        amount=net_amt,
                        local_date_str=tx.local_date.isoformat(),
                        explanation=(
                            f"First-time merchant '{tx.merchant}' in {cat} with spend {money_str(net_amt)} {ccy} "
                            f"(>= 2.0x prior category median {money_str(q2(med_m))} {ccy})."
                        ),
                        metrics={"merchant": tx.merchant, "category": cat, "prior_median": money_str(q2(med_m))},
                        extra_key=m_key,
                    )
            seen_merchants_by_ccy[ccy][m_key] += 1
            seen_merchants_total_by_ccy[ccy] += 1

        cat_hist.add(net_amt)

        # Rule 2: Potential duplicate charge (prune stale entries outside window -> strictly O(1) amortized)
        gross_amt = q2(tx.verified_total)
        if gross_amt > D_ZERO and tx.flow_direction == "outgoing":
            sig_label = normalize_key(tx.merchant or (tx.items[0].description if tx.items else tx.title))
            dup_key = (tx.account_id, ccy, money_str(gross_amt), sig_label)
            dq = recent_charges[dup_key]
            cutoff_dt = dt_full - dup_cutoff_delta
            while dq and dq[0][0] < cutoff_dt:
                dq.popleft()
            for prev_dt, prev_e in dq:
                delta_hrs = abs((dt_full - prev_dt).total_seconds()) / 3600.0
                if prev_e.tx.transaction_id != tx.transaction_id and delta_hrs <= duplicate_window_hours:
                    _register(
                        rule="potential_duplicate_charge",
                        severity="high",
                        entry=e,
                        tx_id=tx.transaction_id,
                        ccy=ccy,
                        amount=gross_amt,
                        local_date_str=tx.local_date.isoformat(),
                        explanation=(
                            f"Charge of {money_str(gross_amt)} {ccy} at '{tx.merchant or tx.title}' on "
                            f"{tx.account_display_name} matches Transaction {prev_e.tx.transaction_id} "
                            f"recorded {delta_hrs:.1f} hour(s) earlier."
                        ),
                        metrics={
                            "prior_transaction_id": prev_e.tx.transaction_id,
                            "hours_apart": round(delta_hrs, 2),
                            "window_hours": duplicate_window_hours,
                        },
                        extra_key=prev_e.tx.transaction_id,
                    )
                    break
            dq.append((dt_full, e))

        # Rule 5: Unexpected bank / conversion fee
        if tx.transaction_type == "financial_charge" or cat == "Financial Charges":
            fee_hist = hist_by_fee_acct[(tx.account_id, ccy)]
            if len(fee_hist) == 0:
                _register(
                    rule="unexpected_bank_fee",
                    severity="medium",
                    entry=e,
                    tx_id=tx.transaction_id,
                    ccy=ccy,
                    amount=gross_amt,
                    local_date_str=tx.local_date.isoformat(),
                    explanation=(
                        f"First observed Financial Charge ({tx.primary_subcategory}) of "
                        f"{money_str(gross_amt)} {ccy} on {tx.account_display_name}."
                    ),
                    metrics={"subcategory": tx.primary_subcategory, "prior_fee_count": 0},
                )
            else:
                med_f = fee_hist.median()
                q3_f = fee_hist.percentile(Decimal("75"))
                q1_f = fee_hist.percentile(Decimal("25"))
                thresh_f = max(med_f * Decimal("1.5"), q3_f + Decimal("1.5") * (q3_f - q1_f))
                if gross_amt > thresh_f and thresh_f > D_ZERO:
                    _register(
                        rule="unexpected_bank_fee",
                        severity="high",
                        entry=e,
                        tx_id=tx.transaction_id,
                        ccy=ccy,
                        amount=gross_amt,
                        local_date_str=tx.local_date.isoformat(),
                        explanation=(
                            f"Financial Charge ({tx.primary_subcategory}) of {money_str(gross_amt)} {ccy} "
                            f"on {tx.account_display_name} exceeds prior fee median {money_str(q2(med_f))} {ccy} "
                            f"(threshold {money_str(q2(thresh_f))} {ccy})."
                        ),
                        metrics={
                            "subcategory": tx.primary_subcategory,
                            "prior_fee_count": len(fee_hist),
                            "prior_median_fee": money_str(q2(med_f)),
                            "threshold": money_str(q2(thresh_f)),
                        },
                    )
            fee_hist.add(gross_amt)

        # Rule 6a: Unusual foreign purchase currency on an account (first-time foreign currency)
        if tx.purchase_currency and tx.purchase_currency.upper() != ccy:
            p_ccy = tx.purchase_currency.upper()
            if p_ccy not in seen_fx_by_acct[tx.account_id]:
                _register(
                    rule="unusual_foreign_currency_on_account",
                    severity="low",
                    entry=e,
                    tx_id=tx.transaction_id,
                    ccy=ccy,
                    amount=gross_amt,
                    local_date_str=tx.local_date.isoformat(),
                    explanation=(
                        f"First-time {p_ccy} foreign-currency purchase billed to {ccy} account "
                        f"{tx.account_display_name} ({money_str(tx.purchase_amount or gross_amt)} {p_ccy} -> "
                        f"{money_str(gross_amt)} {ccy})."
                    ),
                    metrics={"purchase_currency": p_ccy, "account_currency": ccy},
                    extra_key=p_ccy,
                )
                seen_fx_by_acct[tx.account_id].add(p_ccy)

        # Rule 6c: First-time category on a dedicated subscription account (e.g., non-subscription purchase on D360 Subscriptions)
        if "subscription" in f"{e.account.account_name} {e.account.display_name}".lower():
            if cat not in ("Subscriptions", "Financial Charges"):
                _register(
                    rule="unusual_category_for_account",
                    severity="medium",
                    entry=e,
                    tx_id=tx.transaction_id,
                    ccy=ccy,
                    amount=gross_amt,
                    local_date_str=tx.local_date.isoformat(),
                    explanation=(
                        f"Non-subscription category '{cat}' recorded on dedicated subscription account "
                        f"{tx.account_display_name}."
                    ),
                    metrics={"category": cat, "account_display": tx.account_display_name},
                    extra_key=cat,
                )

    # Rule 3 & Rule 4: Integrate Subscription Intelligence unexpected charges & cost changes
    for ccy, sdata in (subs_data.get("currencies") or {}).items():
        for uc in sdata.get("unexpected_charges") or []:
            tid = str(uc["transaction_id"])
            _register(
                rule="unexpected_recurring_charge",
                severity="high",
                entry=entry_by_tx_id.get(tid),
                tx_id=tid,
                ccy=ccy,
                amount=q2(uc["amount"]),
                local_date_str=str(uc["charge_date"]),
                explanation=(
                    f"Unexpected early recurring charge for '{uc['service']}': {uc['reason']}"
                ),
                metrics=uc,
                extra_key=str(uc.get("service_key") or ""),
            )
        for pc in sdata.get("price_changes") or []:
            tid = str(pc["latest_tx_id"])
            sev = "medium" if pc.get("direction") == "increase" else "low"
            _register(
                rule="subscription_cost_change",
                severity=sev,
                entry=entry_by_tx_id.get(tid),
                tx_id=tid,
                ccy=ccy,
                amount=q2(pc["latest_amount"]),
                local_date_str=str(pc["latest_date"]),
                explanation=(
                    f"Subscription '{pc['service']}' changed from {pc['previous_amount']} to "
                    f"{pc['latest_amount']} {ccy} ({pc['change_pct']}%, attribution: {pc['attribution']})."
                ),
                metrics=pc,
                extra_key=str(pc.get("service_key") or ""),
            )

    # Rule 6d: Unusual category spending spike in a cycle vs >= 2 prior cycles
    from .dataset import median_decimal as _med_dec

    for (ccy, cat), cyc_map in cycle_cat_totals.items():
        ordered_cycs = [c for c in cycle_order[ccy] if c in cyc_map]
        if len(ordered_cycs) < 3:
            continue
        prior_vals = [cyc_map[c] for c in ordered_cycs[:-1]]
        latest_cyc = ordered_cycs[-1]
        latest_val = cyc_map[latest_cyc]
        med_c = _med_dec(prior_vals) or D_ZERO
        if med_c > D_ZERO and latest_val >= med_c * Decimal("2.0"):
            _register(
                rule="unusual_category_cycle_spike",
                severity="medium",
                entry=None,
                tx_id=f"CYCLE-{latest_cyc}",
                ccy=ccy,
                amount=latest_val,
                local_date_str=dataset.as_of_date.isoformat(),
                explanation=(
                    f"Category '{cat}' spending in {latest_cyc} reached {money_str(latest_val)} {ccy}, "
                    f"which is {safe_div(latest_val, med_c, scale='0.01')}x the prior-cycles median "
                    f"({money_str(q2(med_c))} {ccy})."
                ),
                metrics={
                    "category": cat,
                    "income_cycle": latest_cyc,
                    "prior_cycles_count": len(prior_vals),
                    "prior_cycles_median": money_str(q2(med_c)),
                },
                extra_key=f"{ccy}:{cat}",
            )

    sev_rank = {"high": 0, "medium": 1, "low": 2}
    alerts_sorted = sorted(
        alerts_by_id.values(),
        key=lambda a: (sev_rank.get(a["severity"], 9), a["local_date"], a["alert_id"]),
    )

    by_rule: Dict[str, int] = defaultdict(int)
    by_severity: Dict[str, int] = defaultdict(int)
    for a in alerts_sorted:
        by_rule[a["rule"]] += 1
        by_severity[a["severity"]] += 1

    total_alerts = len(alerts_sorted)
    returned_alerts = alerts_sorted[:max_alerts] if (max_alerts is not None and total_alerts > max_alerts) else alerts_sorted

    return {
        "feature": "anomaly_detection",
        "as_of_date": dataset.as_of_date.isoformat(),
        "method": "explainable_rules_and_robust_median_mad_iqr",
        "disclaimer": _DISCLAIMER,
        "summary": {
            "total_alerts": total_alerts,
            "alerts_returned": len(returned_alerts),
            "alerts_truncated": len(returned_alerts) < total_alerts,
            "by_severity": dict(sorted(by_severity.items())),
            "by_rule": dict(sorted(by_rule.items())),
        },
        "alerts": returned_alerts,
    }
