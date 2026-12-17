"""Feature 3 — Subscription Intelligence (`subscriptions.py`).

Detects recurring subscriptions across ALL accounts (including dedicated subscription
accounts such as D360 / Online Subscriptions), infers billing cadence with explainable
confidence, projects next expected renewal dates, computes Wallos-style monthly/annual
equivalents ONLY when cadence is verified, detects price increases (separating FX & tax
when evidenced), identifies duplicate/overlapping services, flags unexpected or missed
renewals without fabricating cancellation, and tracks shared contributions, outstanding
reimbursements, and actual personal subscription cost.
"""

from __future__ import annotations

import re
from collections import defaultdict
from datetime import date, timedelta
from decimal import Decimal, ROUND_HALF_UP
from typing import Any, Dict, List, Optional, Sequence, Tuple

from ..constants import CLOSED_OBLIGATION_STATUSES
from ..money import money_str
from .dataset import (
    D_ZERO,
    IntelligenceDataset,
    TxEntry,
    median_decimal,
    normalize_key,
    pct,
    q2,
)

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
_PLAN_HINT_RE = re.compile(
    r"\b(individual|family|student|duo|pro|plus|premium|basic|standard|team|enterprise|annual|monthly)\b",
    re.IGNORECASE,
)


def _is_subscription_account(account_name: str, display_name: str) -> bool:
    joined = f"{account_name} {display_name}".lower()
    return "subscription" in joined


def _service_identity(entry: TxEntry) -> Tuple[str, str, Optional[str]]:
    """Derive stable `(service_key, display_name, plan_if_verified)` for a subscription/recurring charge."""
    tx = entry.tx
    raw_name = (tx.merchant or (tx.items[0].description if tx.items else "") or tx.title).strip()
    # Strip trailing cycle/date tags like "- Dec 2026" or "(Jan 2027)" for clean grouping
    cleaned = re.sub(
        r"\s*[-–(]\s*(?:jan|feb|mar|apr|may|jun|jul|aug|sep|oct|nov|dec)[a-z]*\s+\d{4}\s*\)?$",
        "",
        raw_name,
        flags=re.IGNORECASE,
    ).strip()
    cleaned = re.sub(r"\s*#?\d{4}-\d{2}(?:-\d{2})?$", "", cleaned).strip() or raw_name
    m_plan = _PLAN_HINT_RE.search(raw_name)
    plan = m_plan.group(1).title() if m_plan else None
    key = normalize_key(cleaned) or normalize_key(raw_name) or f"tx_{tx.transaction_id}"
    return key, cleaned, plan


def _infer_cadence(dates: Sequence[date]) -> Tuple[str, Optional[int], str, List[int]]:
    """Infer `(cadence_name, nominal_days, confidence, observed_intervals)` from sorted charge dates."""
    if len(dates) < 2:
        return "unknown", None, "low", []
    intervals = [(dates[i] - dates[i - 1]).days for i in range(1, len(dates)) if (dates[i] - dates[i - 1]).days > 0]
    if not intervals:
        return "unknown", None, "low", []
    med_int = median_decimal([Decimal(x) for x in intervals])
    assert med_int is not None
    med_days = int(med_int.quantize(Decimal("1"), rounding=ROUND_HALF_UP))

    matched_spec = None
    for spec in _CADENCE_SPECS:
        if spec[2] <= med_days <= spec[3]:
            matched_spec = spec
            break
    if matched_spec is None:
        return "irregular", None, "low", intervals

    # Check consistency across intervals
    in_band = sum(1 for iv in intervals if matched_spec[2] <= iv <= matched_spec[3])
    ratio = in_band / len(intervals)
    if len(intervals) >= 3 and ratio >= 0.8:
        conf = "high"
    elif len(intervals) >= 2 and ratio >= 0.65:
        conf = "medium"
    elif len(intervals) == 1:
        conf = "medium"
    else:
        return "irregular", None, "low", intervals
    return matched_spec[0], matched_spec[1], conf, intervals


def _next_renewal_date(last_date: date, cadence: str) -> Optional[date]:
    spec = _CADENCE_BY_NAME.get(cadence)
    if spec is None:
        return None
    if cadence == "monthly":
        yr = last_date.year + (1 if last_date.month == 12 else 0)
        mo = 1 if last_date.month == 12 else last_date.month + 1
        # Clamp day to end of target month (e.g. Jan 31 -> Feb 28/29)
        import calendar

        last_dom = calendar.monthrange(yr, mo)[1]
        return date(yr, mo, min(last_date.day, last_dom))
    if cadence == "annual":
        import calendar

        yr = last_date.year + 1
        last_dom = calendar.monthrange(yr, last_date.month)[1]
        return date(yr, last_date.month, min(last_date.day, last_dom))
    return last_date + timedelta(days=spec[1])


def analyze_subscriptions(
    dataset: IntelligenceDataset,
    *,
    currency: Optional[str] = None,
    account_id: Optional[str] = None,
    as_of_date: Optional[date] = None,
) -> Dict[str, Any]:
    """Feature 3 — Full Subscription Intelligence across all accounts."""
    entries = dataset.filter_entries(currency=currency, account_id=account_id, include_historical=False)
    as_of = as_of_date or dataset.as_of_date

    # Group spending transactions by (currency, service_key)
    groups: Dict[Tuple[str, str], List[TxEntry]] = defaultdict(list)
    explicit_keys: set[Tuple[str, str]] = set()
    sub_account_keys: set[Tuple[str, str]] = set()

    for e in entries:
        eff = dataset.spending_effect(e)
        if eff.movement_class != "spending":
            continue
        tx = e.tx
        ccy = tx.currency.upper()
        s_key, _, _ = _service_identity(e)
        gkey = (ccy, s_key)
        groups[gkey].append(e)
        if tx.transaction_type in ("subscription_individual", "subscription_shared") or tx.primary_category == "Subscriptions":
            explicit_keys.add(gkey)
        if _is_subscription_account(e.account.account_name, e.account.display_name):
            sub_account_keys.add(gkey)

    currencies_out: Dict[str, Any] = {}
    charts_out: Dict[str, Any] = {}

    by_ccy_groups: Dict[str, List[Tuple[str, List[TxEntry]]]] = defaultdict(list)
    for (ccy, s_key), g_entries in groups.items():
        # Include if explicit subscription OR on dedicated subscription account OR recurring pattern
        # (>= 3 charges on a regular cadence with stable amounts within +/-25% of median for >= 2/3 of charges)
        g_sorted = sorted(g_entries, key=lambda x: (x.tx.local_date, x.tx.local_time, x.tx.transaction_id))
        is_explicit = (ccy, s_key) in explicit_keys or (ccy, s_key) in sub_account_keys
        if not is_explicit:
            if len(g_sorted) < 3:
                continue
            cad, _, _, _ = _infer_cadence([x.tx.local_date for x in g_sorted])
            if cad in ("unknown", "irregular"):
                continue
            amts = [q2(x.tx.verified_total) for x in g_sorted]
            med_a = median_decimal(amts) or D_ZERO
            if med_a <= D_ZERO:
                continue
            tol = med_a * Decimal("0.25")
            stable_cnt = sum(1 for a in amts if abs(a - med_a) <= tol)
            if stable_cnt * 3 < len(amts) * 2:
                continue
        by_ccy_groups[ccy].append((s_key, g_sorted))

    for ccy in sorted(by_ccy_groups):
        subs_list: List[Dict[str, Any]] = []
        price_changes: List[Dict[str, Any]] = []
        missing_renewals: List[Dict[str, Any]] = []
        unexpected_charges: List[Dict[str, Any]] = []

        tot_gross_monthly = D_ZERO
        tot_gross_annual = D_ZERO
        tot_personal_monthly = D_ZERO
        tot_personal_annual = D_ZERO
        tot_outstanding_reimb = D_ZERO
        unknown_cadence_count = 0

        for s_key, g_sorted in sorted(by_ccy_groups[ccy], key=lambda item: item[0]):
            latest = g_sorted[-1]
            _, disp_name, plan = _service_identity(latest)
            dates = [x.tx.local_date for x in g_sorted]
            cadence, cadence_days, confidence, intervals = _infer_cadence(dates)
            is_dedicated_acct = any(_is_subscription_account(x.account.account_name, x.account.display_name) for x in g_sorted)
            is_explicit = (ccy, s_key) in explicit_keys

            latest_gross = q2(latest.tx.verified_total)
            latest_eff = dataset.spending_effect(latest)
            latest_personal = latest_eff.personal_net_spend

            # Aggregate shared contributions & outstanding reimbursements across ALL billing cycles of this service
            total_billed_all = D_ZERO
            total_shared_contrib_expected = D_ZERO
            total_shared_contrib_received = D_ZERO
            total_shared_outstanding = D_ZERO
            participants: set[str] = set()
            for x in g_sorted:
                total_billed_all = q2(total_billed_all + q2(x.tx.verified_total))
                for ob in x.tx.obligations:
                    ob.refresh_status()
                    if ob.obligation_type in ("subscription_shared", "receivable_shared"):
                        participants.add(ob.counterparty)
                        total_shared_contrib_expected = q2(total_shared_contrib_expected + q2(ob.original_amount))
                        total_shared_contrib_received = q2(total_shared_contrib_received + q2(ob.settled_amount))
                        if ob.status not in CLOSED_OBLIGATION_STATUSES:
                            total_shared_outstanding = q2(total_shared_outstanding + q2(ob.remaining_amount))

            tot_outstanding_reimb = q2(tot_outstanding_reimb + total_shared_outstanding)

            # Monthly & annual equivalent costs ONLY when cadence is known
            spec = _CADENCE_BY_NAME.get(cadence)
            if spec is not None:
                gross_monthly = q2(latest_gross * spec[4])
                gross_annual = q2(latest_gross * spec[5])
                personal_monthly = q2(latest_personal * spec[4])
                personal_annual = q2(latest_personal * spec[5])
                tot_gross_monthly = q2(tot_gross_monthly + gross_monthly)
                tot_gross_annual = q2(tot_gross_annual + gross_annual)
                tot_personal_monthly = q2(tot_personal_monthly + personal_monthly)
                tot_personal_annual = q2(tot_personal_annual + personal_annual)
            else:
                gross_monthly = gross_annual = personal_monthly = personal_annual = None
                unknown_cadence_count += 1

            expected_next = _next_renewal_date(latest.tx.local_date, cadence)
            grace_days = max(5, int((cadence_days or 30) * 0.20))

            # Status determination (never claim cancelled without evidence!)
            status = "active"
            if expected_next is not None and as_of > expected_next + timedelta(days=grace_days):
                status = "missing_expected_renewal"
                missing_renewals.append(
                    {
                        "service": disp_name,
                        "service_key": s_key,
                        "last_charge_date": latest.tx.local_date.isoformat(),
                        "expected_next_renewal_date": expected_next.isoformat(),
                        "days_past_expected": (as_of - expected_next).days,
                        "last_amount": money_str(latest_gross),
                        "note": "Expected renewal not observed; verify whether cancelled, delayed, or billed on another account.",
                    }
                )
            elif cadence in ("unknown", "irregular"):
                status = "cadence_unverified"

            # Detect ALL price changes across billing history (separating FX / tax attribution)
            service_price_changes: List[Dict[str, Any]] = []
            if len(g_sorted) >= 2:
                for i in range(1, len(g_sorted)):
                    prev = g_sorted[i - 1]
                    curr = g_sorted[i]
                    prev_gross = q2(prev.tx.verified_total)
                    curr_gross = q2(curr.tx.verified_total)
                    diff = q2(curr_gross - prev_gross)
                    if diff == D_ZERO:
                        continue
                    chg_pct = pct(diff, prev_gross)
                    attribution = "merchant_price_change"
                    if (
                        curr.tx.purchase_currency
                        and prev.tx.purchase_currency
                        and curr.tx.purchase_currency == prev.tx.purchase_currency
                        and curr.tx.purchase_amount is not None
                        and prev.tx.purchase_amount is not None
                    ):
                        if q2(curr.tx.purchase_amount) == q2(prev.tx.purchase_amount):
                            attribution = "exchange_rate_effect"
                        else:
                            attribution = "merchant_price_and_fx_change"
                    elif (
                        curr.tx.receipt_subtotal is not None
                        and prev.tx.receipt_subtotal is not None
                        and curr.tx.receipt_tax_total is not None
                        and prev.tx.receipt_tax_total is not None
                        and q2(curr.tx.receipt_subtotal) == q2(prev.tx.receipt_subtotal)
                        and q2(curr.tx.receipt_tax_total) != q2(prev.tx.receipt_tax_total)
                    ):
                        attribution = "tax_change"

                    pc_item = {
                        "service": disp_name,
                        "service_key": s_key,
                        "previous_date": prev.tx.local_date.isoformat(),
                        "latest_date": curr.tx.local_date.isoformat(),
                        "previous_amount": money_str(prev_gross),
                        "latest_amount": money_str(curr_gross),
                        "change_amount": money_str(diff),
                        "change_pct": str(chg_pct) if chg_pct is not None else None,
                        "direction": "increase" if diff > D_ZERO else "decrease",
                        "attribution": attribution,
                        "previous_tx_id": prev.tx.transaction_id,
                        "latest_tx_id": curr.tx.transaction_id,
                    }
                    service_price_changes.append(pc_item)
                    price_changes.append(pc_item)

                # Detect unexpected off-cadence / early duplicate charge
                if spec is not None:
                    min_gap = spec[2]
                    for i in range(1, len(g_sorted)):
                        gap = (g_sorted[i].tx.local_date - g_sorted[i - 1].tx.local_date).days
                        if gap < max(2, min_gap // 2):
                            unexpected_charges.append(
                                {
                                    "service": disp_name,
                                    "service_key": s_key,
                                    "transaction_id": g_sorted[i].tx.transaction_id,
                                    "prior_transaction_id": g_sorted[i - 1].tx.transaction_id,
                                    "charge_date": g_sorted[i].tx.local_date.isoformat(),
                                    "days_since_previous": gap,
                                    "expected_cadence": cadence,
                                    "amount": money_str(g_sorted[i].tx.verified_total),
                                    "reason": f"Billed {gap} day(s) after prior charge despite {cadence} cadence.",
                                }
                            )
            price_change_info = service_price_changes[-1] if service_price_changes else None

            subs_list.append(
                {
                    "service_key": s_key,
                    "service": disp_name,
                    "plan": plan,
                    "category": latest.tx.primary_category,
                    "subcategory": latest.tx.primary_subcategory,
                    "account_id": latest.account.account_id,
                    "account_display": latest.account.display_name,
                    "dedicated_subscription_account": is_dedicated_acct,
                    "detection_source": "explicit_subscription" if is_explicit else "inferred_recurring",
                    "currency": ccy,
                    "cadence": cadence,
                    "cadence_days": cadence_days,
                    "cadence_confidence": confidence,
                    "observed_intervals_days": intervals,
                    "charge_count": len(g_sorted),
                    "first_charge_date": g_sorted[0].tx.local_date.isoformat(),
                    "last_charge_date": latest.tx.local_date.isoformat(),
                    "expected_next_renewal_date": expected_next.isoformat() if expected_next else None,
                    "latest_amount": money_str(latest_gross),
                    "personal_net_cost_per_cycle": money_str(latest_personal),
                    "gross_monthly_equivalent": money_str(gross_monthly) if gross_monthly is not None else None,
                    "gross_annual_equivalent": money_str(gross_annual) if gross_annual is not None else None,
                    "personal_monthly_equivalent": money_str(personal_monthly) if personal_monthly is not None else None,
                    "personal_annual_equivalent": money_str(personal_annual) if personal_annual is not None else None,
                    "is_shared": bool(participants) or latest.tx.transaction_type == "subscription_shared",
                    "shared_participants": sorted(participants),
                    "total_billed_historical": money_str(total_billed_all),
                    "shared_contributions_expected": money_str(total_shared_contrib_expected),
                    "shared_contributions_received": money_str(total_shared_contrib_received),
                    "outstanding_reimbursements": money_str(total_shared_outstanding),
                    "status": status,
                    "price_change": price_change_info,
                    "transaction_ids": [x.tx.transaction_id for x in g_sorted],
                    "latest_source_ref": latest.source_ref(),
                }
            )

        # Detect possible duplicate or overlapping subscriptions (for owner review, never assumed wasteful
        # or cancelled just because a renewal is overdue/missing)
        overlaps: List[Dict[str, Any]] = []
        active_subs = list(subs_list)
        by_subcat: Dict[str, List[Dict[str, Any]]] = defaultdict(list)
        for s in active_subs:
            if s["category"] == "Subscriptions":
                by_subcat[s["subcategory"]].append(s)
        for subcat, slist in sorted(by_subcat.items()):
            if len(slist) >= 2:
                overlaps.append(
                    {
                        "overlap_type": "same_subscription_subcategory",
                        "subcategory": subcat,
                        "services": [s["service"] for s in slist],
                        "service_keys": [s["service_key"] for s in slist],
                        "combined_personal_monthly_equivalent": money_str(
                            q2(
                                sum(
                                    (q2(s["personal_monthly_equivalent"]) for s in slist if s["personal_monthly_equivalent"]),
                                    D_ZERO,
                                )
                            )
                        ),
                        "note": (
                            f"Multiple active subscriptions in Subscriptions/{subcat}; "
                            "flagged for owner review (may be intentional)."
                        ),
                    }
                )
        # Also detect similar/duplicate service names via O(S * avg_tokens) inverted token index
        _name_stopwords = {
            "plan", "subscription", "monthly", "annual", "inc", "com",
            "the", "and", "of", "for", "my", "ltd", "llc", "sdn", "bhd", "co", "service", "app", "online",
        }
        tok_to_idxs: Dict[str, List[int]] = defaultdict(list)
        for idx, s in enumerate(active_subs):
            toks = {t for t in s["service_key"].split("_") if len(t) >= 3 and t not in _name_stopwords}
            for tok in toks:
                tok_to_idxs[tok].append(idx)
        seen_pairs: set[Tuple[int, int]] = set()
        for tok, idxs in sorted(tok_to_idxs.items()):
            if len(idxs) < 2:
                continue
            if len(idxs) <= 10:
                for p_i in range(len(idxs)):
                    for p_j in range(p_i + 1, len(idxs)):
                        i, j = idxs[p_i], idxs[p_j]
                        if (i, j) in seen_pairs:
                            continue
                        seen_pairs.add((i, j))
                        a, b = active_subs[i], active_subs[j]
                        overlaps.append(
                            {
                                "overlap_type": "similar_service_name",
                                "services": [a["service"], b["service"]],
                                "service_keys": [a["service_key"], b["service_key"]],
                                "accounts": [a["account_display"], b["account_display"]],
                                "note": "Potentially duplicate or overlapping subscription names; review required.",
                            }
                        )
            else:
                overlaps.append(
                    {
                        "overlap_type": "similar_service_name_group",
                        "shared_token": tok,
                        "services": [active_subs[k]["service"] for k in idxs[:25]],
                        "service_keys": [active_subs[k]["service_key"] for k in idxs[:25]],
                        "total_matching_services": len(idxs),
                        "note": f"Multiple services share token '{tok}'; grouped for review.",
                    }
                )

        subs_sorted = sorted(
            subs_list,
            key=lambda s: (
                -(q2(s["personal_monthly_equivalent"]) if s["personal_monthly_equivalent"] else q2(s["personal_net_cost_per_cycle"])),
                s["service"],
            ),
        )

        currencies_out[ccy] = {
            "currency": ccy,
            "totals": {
                "subscription_count": len(subs_sorted),
                "known_cadence_count": len(subs_sorted) - unknown_cadence_count,
                "unknown_cadence_count": unknown_cadence_count,
                "gross_monthly_equivalent": money_str(tot_gross_monthly),
                "gross_annual_equivalent": money_str(tot_gross_annual),
                "personal_monthly_equivalent": money_str(tot_personal_monthly),
                "personal_annual_equivalent": money_str(tot_personal_annual),
                "outstanding_shared_reimbursements": money_str(tot_outstanding_reimb),
            },
            "subscriptions": subs_sorted,
            "price_changes": price_changes,
            "possible_overlaps": overlaps,
            "missing_expected_renewals": missing_renewals,
            "unexpected_charges": unexpected_charges,
        }

        charts_out[ccy] = {
            "recurring_subscription_costs": {
                "chart_type": "bar",
                "title": f"Recurring Subscription Equivalent Cost ({ccy})",
                "currency": ccy,
                "data_kind": "estimated_from_verified_charges",
                "labels": [s["service"] for s in subs_sorted if s["personal_monthly_equivalent"] is not None],
                "personal_monthly_values": [
                    s["personal_monthly_equivalent"] for s in subs_sorted if s["personal_monthly_equivalent"] is not None
                ],
                "gross_monthly_values": [
                    s["gross_monthly_equivalent"] for s in subs_sorted if s["gross_monthly_equivalent"] is not None
                ],
                "personal_annual_values": [
                    s["personal_annual_equivalent"] for s in subs_sorted if s["personal_annual_equivalent"] is not None
                ],
            }
        }

    return {
        "feature": "subscription_intelligence",
        "as_of_date": as_of.isoformat(),
        "currencies": currencies_out,
        "charts": charts_out,
    }
