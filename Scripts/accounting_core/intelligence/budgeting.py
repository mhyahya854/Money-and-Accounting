"""Feature 5 (Budget Recommendations) and Feature 8 (Financial Forecasting & Cash Runway).

Budget Recommendations:
- Generates advisory income-cycle budgets per currency from verified income, historical
  personal expenditure, cycle duration, essential commitments, recurring subscriptions,
  travel context, personal inflation, debt obligations due, and savings goals.
- Adapts Actual Budget's observation-window trimming (`weekly-average.ts`), settled-occurrence
  schedule accounting (`schedule-template.ts`), and priority/remainder allocation
  (`category-template-context.ts`, `goal-template.ts`) while reusing Features 1–4 directly.
- Never automatically enforces limits or mutates canonical ledgers.

Financial Forecasting & Cash Runway:
- Explicitly distinct from Spending Forecasting: projects future cash balances,
  spendable liquidity (excluding held funds), earmarked savings, financial runway,
  and potential shortfalls across expected, lower-spending, and higher-spending
  scenarios plus delayed-income and unexpected-expenditure stress tests.
"""

from __future__ import annotations

from collections import Counter, defaultdict
from datetime import date, timedelta
from decimal import Decimal, ROUND_HALF_UP
from typing import Any, Dict, List, Optional, Sequence, Tuple

from ..constants import CLOSED_OBLIGATION_STATUSES, TRANSFER_TRANSACTION_TYPES
from ..money import money_str, to_decimal
from .actual_forecast_primitives import (
    BudgetAllocationRequest,
    ForecastDateContext,
    ForecastScheduleOccurrence,
    PostedScheduleTransaction,
    ScheduleSpec,
    build_forecast_date_context,
    compute_priority_budget_allocations,
    evaluate_cycle_schedule_outflow,
    select_category_history_cycles,
)
from .dataset import (
    D_HUNDRED,
    D_ZERO,
    HELD_FUNDS_OBLIGATION_TYPES,
    INCOME_TRANSACTION_TYPES,
    IntelligenceDataset,
    PAYABLE_OBLIGATION_TYPES,
    RECEIVABLE_OBLIGATION_TYPES,
    REFUND_TRANSACTION_TYPES,
    TxEntry,
    classify_tx_spending,
    infer_income_cycles,
    median_decimal,
    normalize_key,
    pct,
    personal_item_weights,
    q2,
    safe_div,
)
from .fava_primitives import ONE_DAY, slice_entry_dates

_D_ONE = Decimal("1")
_D_TWO = Decimal("2")
_D_THREE = Decimal("3")
_D_FIVE = Decimal("5")
_D_FIFTY = Decimal("50")
_D_EIGHTY_FIVE = Decimal("85")
_D_Q4 = Decimal("0.0001")
_PRIORITY_ESSENTIAL = 0
_PRIORITY_DEBT_DUE = 100
_PRIORITY_SAVINGS_BASE = 200
_PRIORITY_NON_ESSENTIAL_COMMITTED = 300
_PRIORITY_DISCRETIONARY_BASE = 400
_UNCERTAIN_SUB_STATUSES = frozenset({"missing_expected_renewal", "insufficient_evidence", "cadence_unverified"})
_CANCELLED_SUB_STATUSES = frozenset({"cancelled_confirmed", "ended_confirmed"})
_EXCLUDED_INFLOW_BUCKETS: Dict[str, str] = {
    "gift_physical_received": "physical_gifts_non_monetary",
    "loan_borrowed": "borrowed_money",
    "shared_payment_reimbursement": "reimbursements_and_recoveries",
    "loan_repayment_received": "reimbursements_and_recoveries",
    "deposit_returned": "reimbursements_and_recoveries",
    "shared_payment_advance_received": "held_third_party_funds_received",
    "deposit_received": "held_third_party_funds_received",
    **{t: "refunds" for t in REFUND_TRANSACTION_TYPES},
}


def _is_explicit_one_time(tx: Any) -> bool:
    if tx.metadata_provenance and tx.metadata_provenance.get("one_time"):
        return True
    for it in tx.items:
        if it.note is not None:
            nl = it.note.lower()
            if "one_time" in nl or "one-time" in nl:
                return True
    return False


def _extract_tx_category_amounts(tx: Any, net: Decimal, allocate_fn) -> Sequence[Tuple[str, Decimal]]:
    """Return `(category, net_amount)` pairs with single-item fast path."""
    items = tx.items
    if not items or (len(items) == 1 and (items[0].category or "").strip() != "Shared Payments"):
        cat = ((items[0].category or tx.primary_category) if items else tx.primary_category).strip()
        return ((cat, net),) if cat else ()
    allocs = allocate_fn(net, personal_item_weights(tx))
    by_cat: Dict[str, Decimal] = {}
    for it, amt in zip(items, allocs):
        if amt > D_ZERO:
            cat = (it.category or tx.primary_category).strip()
            if cat:
                by_cat[cat] = by_cat.get(cat, D_ZERO) + amt
    return tuple(by_cat.items())


def _extract_currency_inflation_pct(inflation_report: Optional[Dict[str, Any]], ccy: str) -> Optional[Decimal]:
    """Return latest measured personal inflation % for currency `ccy` ONLY if coverage is not insufficient.

    Retained for Feature 8 (`forecast_financial_position`); Feature 5 uses category- and
    country-specific `_resolve_category_inflation()`.
    """
    if not inflation_report:
        return None
    rates: List[Decimal] = []
    for mkt in (inflation_report.get("markets") or {}).values():
        if str(mkt.get("currency") or "").upper() != ccy:
            continue
        if (mkt.get("coverage") or {}).get("status") == "insufficient_data":
            continue
        raw_p = (mkt.get("fixed_basket") or {}).get("personal_inflation_pct")
        if raw_p is not None:
            rates.append(to_decimal(raw_p))
    return median_decimal(rates) if rates else None


def _parse_iso_opt(raw: Any) -> Optional[date]:
    if not raw:
        return None
    try:
        return date.fromisoformat(str(raw).strip())
    except ValueError:
        return None


def _weighted_median(sorted_pairs: Sequence[Tuple[Decimal, int]], total_n: int) -> Optional[Decimal]:
    """Exact unweighted median over a `(value, count)` frequency table in O(unique values)."""
    if total_n <= 0 or not sorted_pairs:
        return None
    target_lo = (total_n - 1) // 2
    target_hi = total_n // 2
    cum = 0
    lo_val = hi_val = sorted_pairs[0][0]
    got_lo = False
    for val, cnt in sorted_pairs:
        cum += cnt
        if not got_lo and cum > target_lo:
            lo_val = val
            got_lo = True
        if cum > target_hi:
            hi_val = val
            break
    if target_lo == target_hi:
        return lo_val
    return ((lo_val + hi_val) / _D_TWO).quantize(_D_Q4, rounding=ROUND_HALF_UP)


def _weighted_median_mad(counts: Counter[Decimal]) -> Tuple[Optional[Decimal], Optional[Decimal]]:
    """Exact `(median, MAD)` from a frequency Counter — mathematically identical to `mad_decimal` in O(U log U)."""
    total_n = sum(counts.values())
    if total_n < 4:
        return None, None
    sorted_pairs = sorted(counts.items())
    med = _weighted_median(sorted_pairs, total_n)
    if med is None:
        return None, None
    devs: Counter[Decimal] = Counter()
    for val, cnt in sorted_pairs:
        devs[abs(val - med)] += cnt
    return med, _weighted_median(sorted(devs.items()), total_n)


def _select_market_for_budget(
    inflation_report: Optional[Dict[str, Any]], *, ccy: str, target_country: Optional[str]
) -> Tuple[Optional[str], Optional[Dict[str, Any]], str]:
    """Match the exact `(country, currency)` Feature 4 market without blending countries."""
    if not inflation_report or inflation_report.get("status") != "ok":
        return None, None, "no_valid_inflation_report"
    ccy_markets = [
        (lbl, mkt)
        for lbl, mkt in sorted((inflation_report.get("markets") or {}).items())
        if str(mkt.get("currency") or "").upper() == ccy
    ]
    if not ccy_markets:
        return None, None, "no_inflation_market_for_currency"
    if target_country:
        tc_lo = target_country.strip().lower()
        exact = [(lbl, mkt) for lbl, mkt in ccy_markets if str(mkt.get("country") or "").strip().lower() == tc_lo]
        return (exact[0][0], exact[0][1], "matched_country_currency_market") if exact else (None, None, f"no_inflation_market_for_country_{target_country}")
    if len(ccy_markets) == 1:
        return ccy_markets[0][0], ccy_markets[0][1], "single_currency_market"
    return None, None, "ambiguous_multiple_countries_without_active_country"


def _resolve_category_inflation(
    market_label: Optional[str],
    market_data: Optional[Dict[str, Any]],
    market_reason: str,
    *,
    category: str,
    effective_as_of: date,
    hist_cycle_names: Sequence[str],
    hist_var_base: Decimal,
    ord_var_by_cyc: Dict[str, Decimal],
    active_cycle_name: str,
) -> Tuple[Optional[Decimal], Dict[str, Any]]:
    """Return guarded category- and country-specific Feature 4 inflation adjustment (no stale or double-counted rates)."""
    info: Dict[str, Any] = {
        "applied": False, "inflation_pct": None, "applied_pct": None,
        "source_market": market_label, "source_periods": None,
        "category_coverage_pct": None, "match_basis": None,
        "price_source_kind": None, "reason": market_reason,
    }
    if market_data is None:
        return None, info
    cov = market_data.get("coverage") or {}
    if cov.get("status") == "insufficient_data":
        info["reason"] = "market_insufficient_data"
        return None, info

    base_p = str(market_data.get("baseline_period") or "").strip()
    comp_p = str(market_data.get("comparison_period") or "").strip()
    info["source_periods"] = f"{base_p} -> {comp_p}" if (base_p or comp_p) else None

    cat_row = next((c for c in (market_data.get("by_category") or ()) if str(c.get("category") or "").strip() == category), None)
    if cat_row is None or cat_row.get("inflation_pct") is None:
        info["reason"] = "no_category_specific_inflation_measurement"
        return None, info

    raw_infl = to_decimal(cat_row["inflation_pct"])
    cat_cov = to_decimal(cat_row.get("category_spend_coverage_pct") or D_ZERO)
    info["inflation_pct"] = str(raw_infl)
    info["category_coverage_pct"] = str(cat_cov)
    if cat_cov < _D_FIFTY:
        info["reason"] = f"insufficient_category_coverage_{cat_cov}pct_below_50pct"
        return None, info

    stale_days = int(cov.get("stale_threshold_days") or 90)
    cat_items = [it for it in (market_data.get("comparable_items") or ()) if str(it.get("category") or "").strip() == category]
    if cat_items:
        stale_cnt = 0
        quote_cnt = equiv_cnt = exact_cnt = 0
        for it in cat_items:
            obs_d = _parse_iso_opt(it.get("observed_price_date"))
            if it.get("is_stale_price") or (obs_d is not None and (effective_as_of - obs_d).days > stale_days):
                stale_cnt += 1
            if it.get("current_price_source") == "owner_supplied_quote":
                quote_cnt += 1
            mc = it.get("match_classification")
            if mc == "owner_confirmed_equivalent":
                equiv_cnt += 1
            elif mc in ("verified_exact", "strongly_supported_inferred"):
                exact_cnt += 1
        info["price_source_kind"] = "quote_backed_only" if quote_cnt == len(cat_items) else ("mixed_receipts_and_quotes" if quote_cnt > 0 else "verified_receipts")
        info["match_basis"] = "exact_only" if equiv_cnt == 0 else ("equivalent_only" if exact_cnt == 0 else "exact_and_equivalent")
        if stale_cnt == len(cat_items):
            info["reason"] = "all_category_price_observations_stale"
            return None, info
        if stale_cnt * 2 >= len(cat_items):
            info["reason"] = "majority_category_price_observations_stale"
            return None, info
    else:
        if int(cov.get("stale_observation_count") or 0) > 0:
            info["reason"] = "market_contains_stale_prices"
            return None, info
        info["price_source_kind"] = "verified_receipts"
        info["match_basis"] = "market_category_summary"

    if raw_infl <= D_ZERO:
        info["reason"] = "non_positive_inflation_no_upward_adjustment"
        return None, info

    # Avoid double-counting when historical baseline already reflects comparison-period prices
    if hist_cycle_names and comp_p and comp_p != active_cycle_name:
        cyc_by_lo = {cn.strip().lower(): cn for cn in hist_cycle_names}
        comp_key = cyc_by_lo.get(comp_p.lower())
        if comp_key is not None:
            comp_spend = ord_var_by_cyc.get(comp_key, D_ZERO)
            base_key = cyc_by_lo.get(base_p.lower()) if base_p else None
            base_spend = ord_var_by_cyc.get(base_key, D_ZERO) if base_key is not None else D_ZERO
            target_updated = q2(base_spend * (_D_ONE + raw_infl / D_HUNDRED)) if base_spend > D_ZERO else comp_spend
            if (comp_spend > D_ZERO and hist_var_base >= comp_spend) or (target_updated > D_ZERO and hist_var_base >= target_updated):
                info["reason"] = "already_reflected_in_historical_baseline"
                return None, info
            if base_spend > D_ZERO and hist_var_base > base_spend and target_updated > hist_var_base:
                residual_pct = pct(q2(target_updated - hist_var_base), hist_var_base)
                if residual_pct is not None and residual_pct > D_ZERO:
                    info["applied"] = True
                    info["applied_pct"] = str(residual_pct)
                    info["reason"] = "applied_residual_to_avoid_double_counting_recent_cycle_prices"
                    return residual_pct, info

    info["applied"] = True
    info["applied_pct"] = str(raw_infl)
    info["reason"] = "applied_category_specific_inflation"
    return raw_infl, info


def _evaluate_savings_goals_for_budget(
    goals_cfg: Sequence[Any], inflation_report: Optional[Dict[str, Any]], ccy: str
) -> Tuple[List[Dict[str, Any]], Decimal, Decimal]:
    """Return `(goal_plans, total_existing_allocations, total_requested_contributions)` for `ccy`."""
    repricing_by_gid = {
        str(gi["goal_id"]): gi
        for gi in ((inflation_report or {}).get("goal_repricing_impacts") or ())
        if str(gi.get("currency") or "").upper() == ccy
    }
    plans: List[Dict[str, Any]] = []
    tot_alloc = tot_req = D_ZERO

    for idx, g in enumerate(goals_cfg):
        if not isinstance(g, dict) or str(g.get("currency") or "").upper() != ccy:
            continue
        gid = str(g.get("goal_id") or normalize_key(g.get("name")) or f"goal_{idx + 1}").strip()
        try:
            target = q2(g["target_amount"])
            alloc = q2(g.get("allocated_amount") or D_ZERO)
        except Exception:
            continue
        if target <= D_ZERO:
            continue
        tot_alloc += max(D_ZERO, alloc)
        remaining = max(D_ZERO, q2(target - alloc))
        is_fully_funded = remaining == D_ZERO

        raw_planned: Optional[Decimal] = None
        if g.get("planned_cycle_contribution") not in (None, ""):
            try:
                raw_planned = max(D_ZERO, q2(g["planned_cycle_contribution"]))
            except Exception:
                raw_planned = None

        capped_reason: Optional[str] = None
        if is_fully_funded and not bool(g.get("allow_overfunding", False)):
            req_contrib = D_ZERO
            if raw_planned is not None and raw_planned > D_ZERO:
                capped_reason = "fully_funded_no_additional_contribution_recommended"
        elif not raw_planned:
            req_contrib = D_ZERO
        elif not bool(g.get("allow_exceed_remaining", False)) and raw_planned > remaining:
            req_contrib = remaining
            capped_reason = f"capped_from_{money_str(raw_planned)}_to_remaining_target_{money_str(remaining)}"
        else:
            req_contrib = raw_planned

        tot_req += req_contrib
        prio_raw = g.get("priority")
        prio = int(prio_raw) if isinstance(prio_raw, int) and not isinstance(prio_raw, bool) and prio_raw >= 0 else 1
        ri = repricing_by_gid.get(gid)
        repr_adv = (
            {
                "revised_target": ri.get("revised_target"),
                "price_difference": ri.get("price_difference"),
                "remaining_amount_revised": ri.get("remaining_amount_revised"),
                "cycles_needed_original": ri.get("cycles_needed_original"),
                "cycles_needed_revised": ri.get("cycles_needed_revised"),
                "additional_cycles_needed": ri.get("additional_cycles_needed"),
                "contribution_required_to_maintain_timeline": ri.get("contribution_required_to_maintain_timeline"),
                "repricing_source": ri.get("repricing_source"),
                "requires_owner_approval_to_update_target": True,
            }
            if ri is not None
            else None
        )
        plans.append(
            {
                "goal_id": gid, "name": str(g.get("name") or gid), "priority": prio,
                "approved_target": money_str(target), "existing_allocation": money_str(alloc),
                "remaining_target": money_str(remaining), "is_fully_funded": is_fully_funded,
                "planned_cycle_contribution": money_str(raw_planned) if raw_planned is not None else None,
                "requested_cycle_contribution": money_str(req_contrib),
                "recommended_cycle_contribution": money_str(req_contrib),
                "unfunded_contribution": "0.00", "cap_note": capped_reason,
                "repricing_scenario": repr_adv,
            }
        )

    plans.sort(key=lambda p: (p["priority"], p["name"], p["goal_id"]))
    return plans, q2(tot_alloc), q2(tot_req)


def _resolve_cycle_and_boundaries(
    ccy: str,
    ccy_entries: Sequence[TxEntry],
    global_cycles: Sequence[Dict[str, Any]],
    target_cycle_clean: Optional[str],
    clamped_as_of: date,
) -> Tuple[Optional[Dict[str, Any]], Optional[Dict[str, Any]]]:
    """Align currency cycles with verified Feature 2 boundaries and resolve target cycle.

    Returns `(resolved_ctx, error_or_insufficient_payload)`.
    """
    cyc_tx_meta: Dict[str, Tuple[int, date]] = {}
    for e in ccy_entries:
        ck = e.tx.income_cycle.strip()
        if not ck:
            continue
        prev = cyc_tx_meta.get(ck)
        dt = e.tx.local_date
        cyc_tx_meta[ck] = (1, dt) if prev is None else (prev[0] + 1, dt if dt > prev[1] else prev[1])

    if global_cycles:
        first_idx = next((i for i, gc in enumerate(global_cycles) if gc["income_cycle"] in cyc_tx_meta), None)
        ccy_cycles = [dict(gc) for gc in global_cycles[first_idx:]] if first_idx is not None else []
        for c in ccy_cycles:
            cnt, last_d = cyc_tx_meta.get(c["income_cycle"], (0, c["start_date"]))
            c["ccy_tx_count"] = cnt
            c["ccy_last_date"] = last_d
    else:
        ccy_cycles = infer_income_cycles(ccy_entries)
        for c in ccy_cycles:
            c["confirmed_config_end_date"] = None
            c["is_incomplete_first_cycle"] = False
            c["ccy_tx_count"] = c["tx_count"]
            c["ccy_last_date"] = c["last_date"]

    if not ccy_cycles:
        return None, {"currency": ccy, "status": "insufficient_data", "message": "No canonical income cycles found in this currency."}

    if target_cycle_clean is not None:
        active_idx = next((i for i, c in enumerate(ccy_cycles) if c["income_cycle"].lower() == target_cycle_clean.lower()), None)
        if active_idx is None:
            return None, {
                "currency": ccy, "status": "target_cycle_not_found", "target_cycle": target_cycle_clean,
                "available_cycles": [c["income_cycle"] for c in ccy_cycles],
                "message": f"Target income cycle '{target_cycle_clean}' was not found in {ccy} canonical history.",
            }
    else:
        active_idx = len(ccy_cycles) - 1

    active_meta = ccy_cycles[active_idx]
    prior_all = [c for c in ccy_cycles[:active_idx] if c["is_complete"]]
    prior_full = [c for c in prior_all if not c.get("is_incomplete_first_cycle")]
    is_completed = bool(active_meta["is_complete"])
    cfg_end: Optional[date] = active_meta.get("confirmed_config_end_date")

    if is_completed:
        est_days, dur_src, b_stat, ver_end = active_meta["observed_days"], "verified_completed_cycle_boundary", "confirmed_completed_cycle", active_meta["end_date"]
    elif cfg_end is not None:
        est_days = max(1, (cfg_end - active_meta["start_date"]).days + 1)
        dur_src, b_stat, ver_end = "owner_confirmed_cycle_config", "confirmed_config_end", cfg_end
    elif prior_full:
        med_d = median_decimal([Decimal(c["observed_days"]) for c in prior_full])
        est_days = max(1, int(med_d.quantize(_D_ONE, rounding=ROUND_HALF_UP))) if med_d else 30
        dur_src, b_stat, ver_end = f"median_of_{len(prior_full)}_completed_cycles", "estimated_from_history", None
    else:
        est_days = max(30, (max(clamped_as_of, active_meta["last_date"]) - active_meta["start_date"]).days + 1)
        dur_src, b_stat, ver_end = "default_30d_no_completed_prior_cycle", "estimated_default_30d", None

    date_ctx: ForecastDateContext = build_forecast_date_context(
        cycle_start_date=active_meta["start_date"],
        actual_as_of_date=clamped_as_of,
        cycle_last_tx_date=active_meta["ccy_last_date"],
        is_completed_cycle=is_completed,
        verified_cycle_end_date=ver_end,
        estimated_cycle_days=est_days,
        boundary_status=b_stat,
    )
    return {
        "active_name": active_meta["income_cycle"],
        "prior_full": prior_full,
        "excluded_incomplete_first": len(prior_all) > len(prior_full),
        "is_completed": is_completed,
        "boundary_is_confirmed": bool(date_ctx.is_completed_cycle or cfg_end is not None),
        "boundary_status": b_stat,
        "duration_source": dur_src,
        "date_ctx": date_ctx,
        "cycle_days": max(1, (date_ctx.forecast_end_date - date_ctx.cycle_start_date).days + 1),
    }, None


def _collect_commitments_and_schedules(
    *,
    ccy: str,
    cycle_start: date,
    cycle_end: date,
    effective_as_of: date,
    ccy_entries_as_of: Sequence[TxEntry],
    subs_ccy_block: Dict[str, Any],
    configured_schedules: Sequence[Dict[str, Any]],
    commitments_cfg: Sequence[Any],
    essential_cats: frozenset[str],
    essential_sub_keys: set[str],
    essential_sched_ids: set[str],
    entry_effect_fn,
) -> Dict[str, Any]:
    """Evaluate verified recurring schedules (`settledOccurrences`) and deduplicated commitments."""
    from .spending import _build_recurring_schedules_for_currency, _collect_commitments_for_window, _parse_optional_iso_date

    raw_subs = list(subs_ccy_block.get("subscriptions") or ())
    proj_non_subs = [r for r in (subs_ccy_block.get("recurring_non_subscriptions") or ()) if r.get("project_in_forecast")]

    # Deduplicate configured `recurring_schedules` mirrored by Feature 3 into `subscriptions`
    cfg_sched_identity_keys: set[str] = set()
    for sc in configured_schedules:
        if isinstance(sc, dict) and str(sc.get("currency") or "").upper() == ccy:
            for fld in ("service_key", "subscription_id", "schedule_id", "name", "service"):
                nk = normalize_key(sc.get(fld))
                if nk:
                    cfg_sched_identity_keys.add(nk)

    all_sub_cands = [
        s for s in (raw_subs + proj_non_subs)
        if normalize_key(s.get("service_key") or s.get("service")) not in cfg_sched_identity_keys
    ]

    uncertain_renewals: List[Dict[str, Any]] = []
    excluded_cancelled: List[Dict[str, Any]] = []
    for s in raw_subs:
        st_lo = str(s.get("status") or "").strip().lower()
        cad_lo = str(s.get("cadence") or "unknown").strip().lower()
        if st_lo in _CANCELLED_SUB_STATUSES:
            excluded_cancelled.append({"service": s.get("service"), "service_key": s.get("service_key"), "status": s.get("status")})
        elif st_lo in _UNCERTAIN_SUB_STATUSES or cad_lo in ("unknown", "irregular"):
            uncertain_renewals.append(
                {
                    "service": s.get("service"), "service_key": s.get("service_key"),
                    "category": s.get("category") or "Subscriptions", "status": s.get("status"),
                    "cadence": s.get("cadence"), "last_charge_date": s.get("last_charge_date"),
                    "expected_next_renewal_date": s.get("expected_next_renewal_date"),
                    "last_personal_amount": s.get("personal_net_cost_per_cycle") or s.get("latest_amount"),
                    "reason": "excluded_from_firm_commitments_due_to_uncertain_or_missing_renewal",
                }
            )

    needed_tx_ids: set[str] = set()
    for sub in all_sub_cands:
        for tid in sub.get("transaction_ids") or ():
            needed_tx_ids.add(str(tid))
    for sc in configured_schedules:
        if isinstance(sc, dict) and str(sc.get("currency") or "").upper() == ccy:
            for tid in sc.get("posted_transaction_ids") or sc.get("transaction_ids") or ():
                needed_tx_ids.add(str(tid))
    for cm in commitments_cfg:
        if isinstance(cm, dict) and str(cm.get("currency") or "").upper() == ccy:
            pid = str(cm.get("paid_transaction_id") or cm.get("transaction_id") or "").strip()
            if pid:
                needed_tx_ids.add(pid)
    needed_tx_by_id = {e.tx.transaction_id: e for e in ccy_entries_as_of if e.tx.transaction_id in needed_tx_ids} if needed_tx_ids else {}

    schedules, posted_raw, _, cfg_rec_tx_ids = _build_recurring_schedules_for_currency(
        ccy, all_sub_cands, needed_tx_by_id, configured_schedules, effective_as_of
    )
    # Use verified personal net spend on posted schedule transactions (never gross for shared payments)
    posted_by_sid: Dict[str, List[PostedScheduleTransaction]] = {}
    for sid, ptxs in posted_raw.items():
        adj: List[PostedScheduleTransaction] = []
        for ptx in ptxs:
            ent = needed_tx_by_id.get(ptx.transaction_id)
            if ent is not None:
                eff_p = entry_effect_fn(ent)
                p_amt = eff_p.personal_net_spend if eff_p.movement_class == "spending" else ptx.amount
            else:
                p_amt = ptx.amount
            adj.append(PostedScheduleTransaction(ptx.schedule_id, ptx.tx_date, ptx.transaction_id, p_amt))
        posted_by_sid[sid] = adj

    sched_evals = [
        evaluate_cycle_schedule_outflow(
            sched, cycle_start=cycle_start, cycle_end=cycle_end, as_of_date=effective_as_of,
            posted_transactions=posted_by_sid.get(sched.schedule_id, ()),
        )
        for sched in schedules
    ]
    unpaid_occs = [
        ForecastScheduleOccurrence(
            sched.schedule_id, sched.name, ccy, u_d, ev.per_occurrence_amount,
            sched.cadence, sched.rule_kind, sched.source, sched.service_key, ev.category,
        )
        for sched, ev in zip(schedules, sched_evals)
        for u_d in ev.unpaid_dates
    ]

    kept_cm, _, _, skipped_cm, suppressed_rec = _collect_commitments_for_window(
        commitments_cfg, ccy=ccy, window_start=cycle_start, window_end=cycle_end,
        effective_as_of=effective_as_of, canonical_tx_ids_as_of=set(needed_tx_by_id),
        posted_by_schedule_id=posted_by_sid,
        schedules_by_id={s.schedule_id: s for s in schedules},
        schedule_id_by_service_key={s.service_key: s.schedule_id for s in schedules if s.service_key},
        recurring_occurrences=unpaid_occs,
    )
    suppressed_keys = {(s["schedule_id"], s["occurrence_date"]) for s in suppressed_rec}

    managed_recurring_tx_ids: set[str] = set(cfg_rec_tx_ids)
    for sc in configured_schedules:
        if isinstance(sc, dict) and str(sc.get("currency") or "").upper() == ccy:
            conf_d = _parse_optional_iso_date(sc.get("confirmed_on") or sc.get("added_date"))
            if conf_d is None or conf_d <= effective_as_of:
                managed_recurring_tx_ids.update(
                    str(tid) for tid in (sc.get("posted_transaction_ids") or sc.get("transaction_ids") or ())
                )
    for sub in raw_subs + proj_non_subs:
        managed_recurring_tx_ids.update(str(tid) for tid in (sub.get("transaction_ids") or ()))

    sched_ess_by_cat: Dict[str, Decimal] = defaultdict(lambda: D_ZERO)
    sched_non_ess_by_cat: Dict[str, Decimal] = defaultdict(lambda: D_ZERO)
    upcoming_by_cat: Dict[str, Decimal] = defaultdict(lambda: D_ZERO)
    paid_sched_tot = upcoming_sched_tot = D_ZERO
    recurring_items_out: List[Dict[str, Any]] = []

    for ev in sched_evals:
        if not ev.occurrences_in_cycle:
            continue
        kept_unpaid = [d for d in ev.unpaid_dates if (ev.schedule_id, d.isoformat()) not in suppressed_keys]
        up_amt = q2(Decimal(len(kept_unpaid)) * ev.per_occurrence_amount)
        cat_req = q2(max(q2(Decimal(len(ev.settled_in_cycle_dates)) * ev.per_occurrence_amount), ev.paid_in_cycle_actual) + up_amt)
        is_ess = (
            ev.category in essential_cats
            or ev.schedule_id in essential_sched_ids
            or (ev.service_key is not None and normalize_key(ev.service_key) in essential_sub_keys)
        )
        if is_ess:
            sched_ess_by_cat[ev.category] += cat_req
        else:
            sched_non_ess_by_cat[ev.category] += cat_req
        upcoming_by_cat[ev.category] += up_amt
        paid_sched_tot += ev.paid_in_cycle_actual
        upcoming_sched_tot += up_amt
        recurring_items_out.append(
            {
                "schedule_id": ev.schedule_id, "service": ev.schedule_name, "category": ev.category,
                "is_essential": is_ess, "cadence": ev.cadence, "rule_kind": ev.rule_kind,
                "per_occurrence_amount": money_str(ev.per_occurrence_amount),
                "occurrences_in_cycle": [d.isoformat() for d in ev.occurrences_in_cycle],
                "settled_early_dates": [d.isoformat() for d in ev.settled_early_dates],
                "paid_in_cycle_dates": [d.isoformat() for d in ev.settled_in_cycle_dates],
                "unpaid_dates": [d.isoformat() for d in kept_unpaid],
                "paid_in_cycle_actual": money_str(ev.paid_in_cycle_actual),
                "upcoming_expected_amount": money_str(up_amt),
                "cycle_requirement": money_str(cat_req),
            }
        )

    commit_ess_by_cat: Dict[str, Decimal] = defaultdict(lambda: D_ZERO)
    commit_non_ess_by_cat: Dict[str, Decimal] = defaultdict(lambda: D_ZERO)
    upcoming_cm_tot = paid_cm_tot = D_ZERO
    for cm_row in kept_cm:
        c_cat = str(cm_row.get("category") or "Travel").strip() or "Travel"
        c_amt = q2(cm_row["amount"])
        upcoming_by_cat[c_cat] += c_amt
        upcoming_cm_tot += c_amt
        if c_cat in essential_cats:
            commit_ess_by_cat[c_cat] += c_amt
        else:
            commit_non_ess_by_cat[c_cat] += c_amt

    # Already-paid explicit commitments inside [cycle_start, effective_as_of]
    paid_cm_ids: set[str] = set()
    for cm in commitments_cfg:
        if not isinstance(cm, dict) or str(cm.get("currency") or "").upper() != ccy or isinstance(cm.get("recurrence"), dict):
            continue
        conf_d = _parse_optional_iso_date(cm.get("confirmed_on") or cm.get("added_date"))
        if conf_d is not None and conf_d > effective_as_of:
            continue
        pid = str(cm.get("paid_transaction_id") or cm.get("transaction_id") or "").strip()
        if not pid or pid in paid_cm_ids:
            continue
        ent = needed_tx_by_id.get(pid)
        if ent is None or not (cycle_start <= ent.tx.local_date <= effective_as_of):
            continue
        eff_cm = entry_effect_fn(ent)
        if eff_cm.movement_class != "spending" or eff_cm.personal_net_spend <= D_ZERO:
            continue
        paid_cm_ids.add(pid)
        managed_recurring_tx_ids.add(pid)
        c_cat = str(cm.get("category") or ent.tx.primary_category or "Travel").strip() or "Travel"
        c_amt = eff_cm.personal_net_spend
        paid_cm_tot += c_amt
        if c_cat in essential_cats or cm.get("essential") is True:
            commit_ess_by_cat[c_cat] += c_amt
        else:
            commit_non_ess_by_cat[c_cat] += c_amt

    return {
        "recurring_tx_ids": managed_recurring_tx_ids,
        "ess_commit_by_cat": {c: q2(sched_ess_by_cat[c] + commit_ess_by_cat[c]) for c in set(sched_ess_by_cat) | set(commit_ess_by_cat)},
        "non_ess_commit_by_cat": {c: q2(sched_non_ess_by_cat[c] + commit_non_ess_by_cat[c]) for c in set(sched_non_ess_by_cat) | set(commit_non_ess_by_cat)},
        "upcoming_by_cat": {c: q2(v) for c, v in upcoming_by_cat.items()},
        "paid_sched_tot": q2(paid_sched_tot),
        "upcoming_sched_tot": q2(upcoming_sched_tot),
        "paid_cm_tot": q2(paid_cm_tot),
        "upcoming_cm_tot": q2(upcoming_cm_tot),
        "recurring_items_out": recurring_items_out,
        "kept_cm": kept_cm,
        "skipped_cm": skipped_cm,
        "suppressed_rec": suppressed_rec,
        "uncertain_renewals": uncertain_renewals,
        "excluded_cancelled": excluded_cancelled,
    }


def _scan_currency_state(
    *,
    dataset: IntelligenceDataset,
    ccy: str,
    ccy_entries_as_of: Sequence[TxEntry],
    active_name: str,
    prior_full_set: set[str],
    cycle_start: date,
    cycle_end: date,
    effective_as_of: date,
    recurring_tx_ids: set[str],
    entry_effect_fn,
) -> Dict[str, Any]:
    """Single O(N) pass collecting income, spending, outlier counters, balances, and read-only obligations."""
    from .spending import _allocate_item_amounts
    from .subscriptions import _evaluate_obligation_as_of

    pre_cycle_cutoff = cycle_start - ONE_DAY if cycle_start > date.min else date.min
    reg_allow_by_cyc: Dict[str, Decimal] = defaultdict(lambda: D_ZERO)
    add_inc_by_cyc: Dict[str, Decimal] = defaultdict(lambda: D_ZERO)
    gifts_by_cyc: Dict[str, Decimal] = defaultdict(lambda: D_ZERO)
    excluded_inflows: Dict[str, Decimal] = {
        "internal_transfers": D_ZERO, "borrowed_money": D_ZERO,
        "reimbursements_and_recoveries": D_ZERO, "held_third_party_funds_received": D_ZERO,
        "refunds": D_ZERO, "physical_gifts_non_monetary": D_ZERO,
    }
    cat_actual_by_cyc: Dict[str, Dict[str, Decimal]] = defaultdict(lambda: defaultdict(lambda: D_ZERO))
    cat_var_by_cyc: Dict[str, Dict[str, Decimal]] = defaultdict(lambda: defaultdict(lambda: D_ZERO))
    prior_amt_counts: Dict[str, Counter[Decimal]] = defaultdict(Counter)
    prior_max_amt: Dict[str, Decimal] = defaultdict(lambda: D_ZERO)
    tagged_outlier_deduct: Dict[str, Dict[str, Decimal]] = defaultdict(lambda: defaultdict(lambda: D_ZERO))
    excluded_outliers: List[Dict[str, Any]] = []
    first_activity: Dict[str, date] = {}
    all_cats_seen: set[str] = set()
    active_country_spend: Dict[str, Decimal] = defaultdict(lambda: D_ZERO)
    latest_country: Optional[str] = None

    # Balance tracking (point-in-time as_of and strictly before cycle_start)
    last_as_of: Dict[str, Decimal] = {}
    last_before_cyc: Dict[str, Decimal] = {}
    first_in_cyc_before: Dict[str, Decimal] = {}

    # Read-only obligation accumulators
    ob_due_unpaid = ob_paid_cyc = ob_future = ob_undated = D_ZERO
    ob_owed_shared = ob_owed_loans = ob_owed_dep = D_ZERO
    ob_held_adv = ob_held_dep = ob_held_pre = D_ZERO
    due_items: List[Dict[str, Any]] = []
    undated_items: List[Dict[str, Any]] = []
    ob_limitations: List[str] = []

    for e in ccy_entries_as_of:
        tx = e.tx
        dt = tx.local_date
        aid = e.account.account_id
        last_as_of[aid] = tx.balance_after
        if dt < cycle_start:
            last_before_cyc[aid] = tx.balance_after
        elif aid not in first_in_cyc_before:
            first_in_cyc_before[aid] = tx.balance_before

        # Read-only point-in-time obligation evaluation (zero mutation!)
        if tx.obligations:
            for ob in tx.obligations:
                if ob.currency.upper() != ccy:
                    continue
                _, rem, st, has_lim = _evaluate_obligation_as_of(ob, effective_as_of, dataset.as_of_date)
                if has_lim:
                    ob_limitations.append(
                        f"Obligation {ob.obligation_id} ({ob.counterparty}, {ccy}) has undated write-off/forfeiture "
                        f"amounts; point-in-time state as of {effective_as_of.isoformat()} reflects dated settlements "
                        "only (dated write-off tracking belongs to Feature 9)."
                    )
                otype = ob.obligation_type
                if otype in HELD_FUNDS_OBLIGATION_TYPES and dt < cycle_start:
                    _, pre_rem, pre_st, _ = _evaluate_obligation_as_of(ob, pre_cycle_cutoff, dataset.as_of_date)
                    if pre_st not in CLOSED_OBLIGATION_STATUSES and pre_rem > D_ZERO:
                        ob_held_pre += pre_rem
                if otype in PAYABLE_OBLIGATION_TYPES and otype not in HELD_FUNDS_OBLIGATION_TYPES and ob.settlements:
                    for sp in ob.settlements:
                        sd = _parse_iso_opt(sp.local_date)
                        if sd is not None and cycle_start <= sd <= effective_as_of:
                            ob_paid_cyc += sp.amount
                if st in CLOSED_OBLIGATION_STATUSES or rem <= D_ZERO:
                    continue
                if otype in HELD_FUNDS_OBLIGATION_TYPES:
                    if otype == "advance_held":
                        ob_held_adv += rem
                    else:
                        ob_held_dep += rem
                elif otype in PAYABLE_OBLIGATION_TYPES:
                    due_d = _parse_iso_opt(ob.due_date)
                    if due_d is None:
                        ob_undated += rem
                        undated_items.append({"obligation_id": ob.obligation_id, "obligation_type": otype, "counterparty": ob.counterparty, "remaining_amount": money_str(rem), "due_date": None, "due_status": "due_date_unknown"})
                    elif due_d <= cycle_end:
                        ob_due_unpaid += rem
                        due_items.append({"obligation_id": ob.obligation_id, "obligation_type": otype, "counterparty": ob.counterparty, "remaining_amount": money_str(rem), "due_date": due_d.isoformat(), "due_status": "overdue" if due_d < effective_as_of else ("due_today" if due_d == effective_as_of else "due_in_cycle")})
                    else:
                        ob_future += rem
                elif otype in RECEIVABLE_OBLIGATION_TYPES:
                    if otype == "deposit_recoverable":
                        ob_owed_dep += rem
                    elif otype == "loan_receivable":
                        ob_owed_loans += rem
                    else:
                        ob_owed_shared += rem

        cyc = tx.income_cycle.strip()
        tt = tx.transaction_type
        in_active = cyc == active_name
        if tx.country:
            ctry_s = tx.country.strip()
            if ctry_s:
                latest_country = ctry_s

        if tt == "income_regular_allowance":
            reg_allow_by_cyc[cyc] += tx.verified_total
            continue
        if tt in ("income_additional_allowance", "income_salary"):
            add_inc_by_cyc[cyc] += tx.verified_total
            continue
        if tt == "gift_monetary_received":
            gifts_by_cyc[cyc] += tx.verified_total
            continue
        if tt in TRANSFER_TRANSACTION_TYPES:
            if in_active and tx.flow_direction == "incoming":
                excluded_inflows["internal_transfers"] += tx.verified_total
            continue
        ex_bucket = _EXCLUDED_INFLOW_BUCKETS.get(tt)
        if ex_bucket is not None:
            if in_active:
                excluded_inflows[ex_bucket] += tx.verified_total
            continue

        eff = entry_effect_fn(e)
        if eff.movement_class != "spending" or eff.personal_net_spend <= D_ZERO:
            continue

        net = eff.personal_net_spend
        if in_active and tx.country:
            ctry_s = tx.country.strip()
            if ctry_s:
                active_country_spend[ctry_s] += net

        is_rec = tx.transaction_id in recurring_tx_ids
        in_prior_var = (not is_rec) and (cyc in prior_full_set)
        is_tagged = in_prior_var and _is_explicit_one_time(tx)

        for cat, cat_amt in _extract_tx_category_amounts(tx, net, _allocate_item_amounts):
            all_cats_seen.add(cat)
            cat_actual_by_cyc[cyc][cat] += cat_amt
            prev_f = first_activity.get(cat)
            if prev_f is None or dt < prev_f:
                first_activity[cat] = dt
            if not is_rec:
                cat_var_by_cyc[cyc][cat] += cat_amt
                if in_prior_var:
                    if is_tagged:
                        tagged_outlier_deduct[cat][cyc] += cat_amt
                        excluded_outliers.append({"category": cat, "transaction_id": tx.transaction_id, "income_cycle": cyc, "local_date": dt.isoformat(), "amount": money_str(cat_amt), "reason": "explicit_one_time_tag"})
                    else:
                        prior_amt_counts[cat][cat_amt] += 1
                        if cat_amt > prior_max_amt[cat]:
                            prior_max_amt[cat] = cat_amt

    # Detect statistical MAD outliers ONLY for categories whose max exceeds threshold (O(1) skip for normal cats!)
    stat_outlier_thresh: Dict[str, Decimal] = {}
    for cat, counts in prior_amt_counts.items():
        med, mad = _weighted_median_mad(counts)
        if med is not None and med > D_ZERO:
            thresh = max(q2(med * _D_THREE), q2(med + (mad or D_ZERO) * _D_FIVE))
            if prior_max_amt[cat] > thresh:
                stat_outlier_thresh[cat] = thresh

    if stat_outlier_thresh:
        for e in ccy_entries_as_of:
            tx = e.tx
            cyc = tx.income_cycle.strip()
            if cyc not in prior_full_set or tx.transaction_id in recurring_tx_ids or _is_explicit_one_time(tx):
                continue
            eff = entry_effect_fn(e)
            if eff.movement_class != "spending" or eff.personal_net_spend <= D_ZERO:
                continue
            for cat, amt in _extract_tx_category_amounts(tx, eff.personal_net_spend, _allocate_item_amounts):
                th = stat_outlier_thresh.get(cat)
                if th is not None and amt > th:
                    tagged_outlier_deduct[cat][cyc] += amt
                    excluded_outliers.append({"category": cat, "transaction_id": tx.transaction_id, "income_cycle": cyc, "local_date": tx.local_date.isoformat(), "amount": money_str(amt), "reason": f"exceeds_robust_threshold_{money_str(th)}"})

    # Reconcile point-in-time active balances (handle accounts whose only entries are after effective_as_of)
    first_future_before: Dict[str, Decimal] = {}
    if effective_as_of < dataset.as_of_date:
        start_fut = effective_as_of + ONE_DAY if effective_as_of < date.max else date.max
        for e in slice_entry_dates(dataset.canonical_entries, start_fut, None):
            if e.tx.currency.upper() == ccy and e.account.account_id not in first_future_before:
                first_future_before[e.account.account_id] = q2(e.tx.balance_before)

    cash_as_of = cash_before_cyc = D_ZERO
    known_as_of = known_before_cyc = False
    for acc in dataset.accounts:
        if acc.status != "Active" or acc.currency.upper() != ccy:
            continue
        aid = acc.account_id
        open_d = _parse_iso_opt(acc.actual_opening_date)
        bal_now: Optional[Decimal] = None
        if aid in last_as_of:
            bal_now = q2(last_as_of[aid])
        elif aid in first_future_before:
            if open_d is not None and open_d <= effective_as_of:
                bal_now = first_future_before[aid]
        else:
            raw_b = dataset.account_balances.get(aid)
            if raw_b is not None and (open_d is None or open_d <= effective_as_of):
                bal_now = q2(raw_b)
        if bal_now is not None:
            cash_as_of += bal_now
            known_as_of = True
        bal_pre = q2(last_before_cyc[aid]) if aid in last_before_cyc else (q2(first_in_cyc_before[aid]) if aid in first_in_cyc_before else (bal_now if (bal_now is not None and (open_d is None or open_d <= cycle_start)) else None))
        if bal_pre is not None:
            cash_before_cyc += bal_pre
            known_before_cyc = True

    due_items.sort(key=lambda x: (x["due_date"] or "9999-12-31", x["obligation_id"]))
    undated_items.sort(key=lambda x: x["obligation_id"])
    return {
        "reg_allow_by_cyc": reg_allow_by_cyc, "add_inc_by_cyc": add_inc_by_cyc, "gifts_by_cyc": gifts_by_cyc,
        "excluded_inflows": {k: q2(v) for k, v in excluded_inflows.items()},
        "cat_actual_by_cyc": cat_actual_by_cyc, "cat_var_by_cyc": cat_var_by_cyc,
        "outlier_deduct": tagged_outlier_deduct, "excluded_outliers": excluded_outliers,
        "first_activity": first_activity, "all_cats_seen": all_cats_seen,
        "active_country_spend": active_country_spend, "latest_country": latest_country,
        "cash_as_of": q2(cash_as_of) if known_as_of else None,
        "cash_before_cyc": q2(cash_before_cyc) if known_before_cyc else None,
        "balances_known": known_as_of, "start_balances_known": known_before_cyc,
        "obligations": {
            "owner_owes_due_unpaid": q2(ob_due_unpaid),
            "owner_owes_paid_in_cycle": q2(ob_paid_cyc),
            "owner_owes_cycle_commitment_total": q2(ob_due_unpaid + ob_paid_cyc),
            "owner_owes_future_dated": q2(ob_future),
            "owner_owes_undated": q2(ob_undated),
            "owed_to_owner_total": q2(ob_owed_shared + ob_owed_loans + ob_owed_dep),
            "owed_to_owner_shared_payments": q2(ob_owed_shared),
            "owed_to_owner_loans": q2(ob_owed_loans),
            "owed_to_owner_refundable_deposits": q2(ob_owed_dep),
            "held_funds_total": q2(ob_held_adv + ob_held_dep),
            "held_advances_for_others": q2(ob_held_adv),
            "held_refundable_deposits": q2(ob_held_dep),
            "held_funds_before_cycle": q2(ob_held_pre),
            "due_items": due_items, "undated_owner_owes_items": undated_items,
            "historical_limitations": ob_limitations,
        },
    }


def _build_currency_budget(
    *,
    ccy: str,
    cyc_ctx: Dict[str, Any],
    commit_info: Dict[str, Any],
    state: Dict[str, Any],
    infl_rep_eff: Optional[Dict[str, Any]],
    active_country: Optional[str],
    work_ds: IntelligenceDataset,
    essential_cats: frozenset[str],
    funding_override: Optional[Decimal],
    warnings: List[str],
) -> Tuple[Dict[str, Any], Dict[str, Any]]:
    """Compute historical baselines, priority allocations, shortfalls, progress, and charts for one currency."""
    active_name = cyc_ctx["active_name"]
    prior_full = cyc_ctx["prior_full"]
    date_ctx: ForecastDateContext = cyc_ctx["date_ctx"]
    cycle_days = cyc_ctx["cycle_days"]
    effective_as_of = date_ctx.actual_end_date
    ob_info = state["obligations"]

    cfg = work_ds.config
    approved_cfg = cfg.get("approved_budgets") or {}
    raw_ccy_approved = approved_cfg.get(ccy) if isinstance(approved_cfg.get(ccy), dict) else {}
    ccy_approved: Dict[str, Decimal] = {}
    for raw_k, raw_v in raw_ccy_approved.items():
        k_clean = str(raw_k).strip()
        if not k_clean or raw_v is None:
            continue
        try:
            v_q = q2(raw_v)
        except Exception:
            warnings.append(f"Ignored invalid owner-approved budget for {ccy}/{k_clean}: {raw_v!r}.")
            continue
        if v_q < D_ZERO:
            warnings.append(f"Ignored negative owner-approved budget for {ccy}/{k_clean}: {money_str(v_q)}.")
            continue
        ccy_approved[k_clean] = v_q
    cat_prio_cfg = cfg.get("category_priorities") or {}
    ccy_prios = cat_prio_cfg.get(ccy) if isinstance(cat_prio_cfg.get(ccy), dict) else (cat_prio_cfg if isinstance(cat_prio_cfg, dict) and all(isinstance(v, int) for v in cat_prio_cfg.values()) else {})
    ccy_rem_w = (cfg.get("budget_remainder_weights") or {}).get(ccy) or {}
    ccy_limits = (cfg.get("budget_category_limits") or {}).get(ccy) or {}
    exp_allow_cfg = cfg.get("expected_regular_allowance") or {}

    all_cats = set(state["all_cats_seen"]) | set(commit_info["ess_commit_by_cat"]) | set(commit_info["non_ess_commit_by_cat"]) | set(ccy_approved)

    # Funding & liquidity (never double-counts opening balance + cycle income; never fabricates unknown as 0.00)
    goal_plans, existing_sav_alloc, req_sav_contrib = _evaluate_savings_goals_for_budget(cfg.get("savings_goals") or [], infl_rep_eff, ccy)
    cur_spendable = q2(state["cash_as_of"] - ob_info["held_funds_total"]) if state["cash_as_of"] is not None else None
    pre_spendable = q2(state["cash_before_cyc"] - ob_info["held_funds_before_cycle"]) if state["cash_before_cyc"] is not None else None
    unalloc_signed = q2(cur_spendable - existing_sav_alloc) if cur_spendable is not None else None
    unalloc_pos = max(D_ZERO, unalloc_signed) if unalloc_signed is not None else None
    cyc_start_unalloc = max(D_ZERO, q2(pre_spendable - existing_sav_alloc)) if pre_spendable is not None else None

    actual_reg = q2(state["reg_allow_by_cyc"][active_name])
    actual_add = q2(state["add_inc_by_cyc"][active_name])
    actual_inc = q2(actual_reg + actual_add)
    actual_gifts = q2(state["gifts_by_cyc"][active_name])

    prior_regs = [q2(state["reg_allow_by_cyc"][c["income_cycle"]]) for c in prior_full if state["reg_allow_by_cyc"][c["income_cycle"]] > D_ZERO]
    exp_reg_pending: Optional[Decimal] = None
    exp_allow_src = "not_needed_already_received"
    if actual_reg == D_ZERO:
        if cyc_ctx["is_completed"]:
            exp_reg_pending, exp_allow_src = D_ZERO, "completed_cycle_no_regular_allowance"
        elif ccy in exp_allow_cfg and exp_allow_cfg[ccy] not in (None, ""):
            exp_reg_pending, exp_allow_src = max(D_ZERO, q2(exp_allow_cfg[ccy])), "owner_configured_expected_allowance"
        elif prior_regs:
            exp_reg_pending, exp_allow_src = q2(median_decimal(prior_regs) or D_ZERO), f"median_of_{len(prior_regs)}_prior_regular_allowances"
        else:
            exp_reg_pending, exp_allow_src = None, "unknown_no_regular_allowance_history"

    proj_inc: Optional[Decimal] = (
        actual_inc if actual_reg > D_ZERO
        else (q2(actual_inc + exp_reg_pending) if (exp_reg_pending is not None and actual_inc + exp_reg_pending > D_ZERO) else (actual_inc if actual_inc > D_ZERO else None))
    )
    if funding_override is not None:
        budget_funding, funding_basis, funding_proj, income_known = funding_override, "caller_override", False, True
    elif actual_reg > D_ZERO:
        budget_funding, funding_basis, funding_proj, income_known = actual_inc, "verified_actual_cycle_income", False, True
    elif exp_reg_pending is not None and exp_reg_pending > D_ZERO:
        budget_funding, funding_basis, funding_proj, income_known = proj_inc, "projected_expected_regular_allowance", True, True
    elif actual_inc > D_ZERO:
        budget_funding, funding_basis, funding_proj, income_known = actual_inc, "verified_actual_additional_income_only", False, True
    else:
        budget_funding, funding_basis, funding_proj, income_known = None, "unknown_no_verified_or_expected_income", False, False

    mkt_label, mkt_data, mkt_reason = _select_market_for_budget(infl_rep_eff, ccy=ccy, target_country=active_country)

    # Category baselines (Actual Budget pre-existence trimming + cycle normalization + guarded Feature 4 inflation)
    cat_meta: Dict[str, Dict[str, Any]] = {}
    alloc_reqs: List[BudgetAllocationRequest] = []
    for cat in sorted(all_cats):
        obs_cycles = select_category_history_cycles(prior_full, state["first_activity"].get(cat))
        obs_names = [c["income_cycle"] for c in obs_cycles]
        norm_vals: List[Decimal] = []
        ord_var_by_cyc: Dict[str, Decimal] = {}
        zero_obs = 0
        deduct_map = state["outlier_deduct"].get(cat) or {}
        for c in obs_cycles:
            cn = c["income_cycle"]
            ord_v = max(D_ZERO, q2(state["cat_var_by_cyc"][cn].get(cat, D_ZERO) - deduct_map.get(cn, D_ZERO)))
            ord_var_by_cyc[cn] = ord_v
            if ord_v == D_ZERO:
                zero_obs += 1
            c_days = max(1, int(c["observed_days"]))
            norm_vals.append(ord_v if c_days == cycle_days else q2((ord_v * Decimal(cycle_days)) / Decimal(c_days)))

        is_new_cat = len(prior_full) > 0 and len(obs_cycles) == 0
        if norm_vals:
            med_v = q2(median_decimal(norm_vals) or D_ZERO)
            if med_v == D_ZERO and any(v > D_ZERO for v in norm_vals):
                hist_base: Optional[Decimal] = q2(sum(norm_vals, D_ZERO) / Decimal(len(norm_vals)))
                base_method = "irregular_amortized_average"
            else:
                hist_base, base_method = med_v, "cycle_length_normalized_median"
            var_calc = hist_base
        elif len(prior_full) == 0 and state["cat_var_by_cyc"][active_name].get(cat, D_ZERO) > D_ZERO:
            hist_base, var_calc, base_method = None, q2(state["cat_var_by_cyc"][active_name][cat]), "tentative_active_cycle_no_prior_history"
        else:
            hist_base, var_calc = None, D_ZERO
            base_method = "new_category_no_prior_history" if is_new_cat else "no_variable_spending_history"

        if var_calc > D_ZERO:
            infl_pct, infl_info = _resolve_category_inflation(
                mkt_label, mkt_data, mkt_reason, category=cat, effective_as_of=effective_as_of,
                hist_cycle_names=obs_names, hist_var_base=var_calc, ord_var_by_cyc=ord_var_by_cyc, active_cycle_name=active_name,
            )
        else:
            infl_pct, infl_info = None, {"applied": False, "inflation_pct": None, "applied_pct": None, "source_market": mkt_label, "source_periods": None, "category_coverage_pct": None, "match_basis": None, "price_source_kind": None, "reason": "no_variable_baseline_to_adjust"}
        var_after_infl = q2(var_calc * (_D_ONE + infl_pct / D_HUNDRED)) if infl_pct is not None else var_calc

        ess_cm = commit_info["ess_commit_by_cat"].get(cat, D_ZERO)
        non_ess_cm = commit_info["non_ess_commit_by_cat"].get(cat, D_ZERO)
        is_ess = cat in essential_cats
        unconstrained = q2(var_after_infl + ess_cm + non_ess_cm)
        owner_p = ccy_prios.get(cat) if isinstance(ccy_prios, dict) else None
        tier = "essential" if is_ess else ("committed_non_essential" if (non_ess_cm > D_ZERO and var_after_infl == D_ZERO) else "discretionary")
        var_prio = _PRIORITY_ESSENTIAL if is_ess else (_PRIORITY_NON_ESSENTIAL_COMMITTED if tier == "committed_non_essential" else (_PRIORITY_DISCRETIONARY_BASE + int(owner_p) if isinstance(owner_p, int) and not isinstance(owner_p, bool) else _PRIORITY_DISCRETIONARY_BASE))
        rem_w = D_ZERO
        if isinstance(ccy_rem_w, dict) and cat in ccy_rem_w and ccy_rem_w[cat] not in (None, ""):
            try:
                rw_q = q2(ccy_rem_w[cat])
                if rw_q >= D_ZERO:
                    rem_w = rw_q
                else:
                    warnings.append(f"Ignored negative budget_remainder_weights for {ccy}/{cat}: {money_str(rw_q)}.")
            except Exception:
                warnings.append(f"Ignored invalid budget_remainder_weights for {ccy}/{cat}: {ccy_rem_w[cat]!r}.")
        lim_a: Optional[Decimal] = None
        if isinstance(ccy_limits, dict) and cat in ccy_limits and ccy_limits[cat] not in (None, ""):
            try:
                la_q = q2(ccy_limits[cat])
                if la_q >= D_ZERO:
                    lim_a = la_q
                else:
                    warnings.append(f"Ignored negative budget_category_limits for {ccy}/{cat}: {money_str(la_q)}.")
            except Exception:
                warnings.append(f"Ignored invalid budget_category_limits for {ccy}/{cat}: {ccy_limits[cat]!r}.")

        cat_meta[cat] = {
            "is_ess": is_ess, "tier": tier, "hist_base": hist_base, "var_after_infl": var_after_infl,
            "ess_cm": ess_cm, "non_ess_cm": non_ess_cm, "unconstrained": unconstrained,
            "obs_cnt": len(obs_cycles), "absent_excl": len(prior_full) - len(obs_cycles),
            "zero_obs": zero_obs, "is_new": is_new_cat, "base_method": base_method, "infl": infl_info,
        }
        if is_ess:
            if unconstrained > D_ZERO or rem_w > D_ZERO:
                alloc_reqs.append(BudgetAllocationRequest(f"cat_ess:{cat}", _PRIORITY_ESSENTIAL, unconstrained, rem_w, lim_a))
        else:
            if ess_cm > D_ZERO:
                alloc_reqs.append(BudgetAllocationRequest(f"cat_ess_commit:{cat}", _PRIORITY_ESSENTIAL, ess_cm))
            if non_ess_cm > D_ZERO:
                alloc_reqs.append(BudgetAllocationRequest(f"cat_non_ess_commit:{cat}", _PRIORITY_NON_ESSENTIAL_COMMITTED, non_ess_cm))
            if var_after_infl > D_ZERO or rem_w > D_ZERO:
                alloc_reqs.append(BudgetAllocationRequest(f"cat_disc:{cat}", var_prio, var_after_infl, rem_w, lim_a))

    debt_req = ob_info["owner_owes_cycle_commitment_total"]
    if debt_req > D_ZERO:
        alloc_reqs.append(BudgetAllocationRequest("debt:due_in_cycle", _PRIORITY_DEBT_DUE, debt_req))
    for gp in goal_plans:
        g_req = q2(gp["requested_cycle_contribution"])
        if g_req > D_ZERO:
            alloc_reqs.append(BudgetAllocationRequest(f"goal:{gp['goal_id']}", _PRIORITY_SAVINGS_BASE + int(gp["priority"]), g_req))

    alloc_res = compute_priority_budget_allocations(alloc_reqs, budget_funding, dry_run=(budget_funding is None))
    a_by_id = {it.item_id: it for it in alloc_res.items}

    debt_res = a_by_id.get("debt:due_in_cycle")
    debt_funded = debt_res.funded_amount if debt_res else D_ZERO
    debt_unfunded = debt_res.unfunded_shortfall if debt_res else D_ZERO

    sav_funded = sav_unfunded = D_ZERO
    for gp in goal_plans:
        g_res = a_by_id.get(f"goal:{gp['goal_id']}")
        if g_res is not None:
            gp["recommended_cycle_contribution"] = money_str(g_res.total_allocated)
            gp["unfunded_contribution"] = money_str(g_res.unfunded_shortfall)
            sav_funded += g_res.total_allocated
            sav_unfunded += g_res.unfunded_shortfall
    sav_funded, sav_unfunded = q2(sav_funded), q2(sav_unfunded)

    # Per-category progress, rationale, and exact totals
    categories_out: List[Dict[str, Any]] = []
    unfunded_commitments: List[Dict[str, Any]] = []
    tot_unc_cats = tot_ess_need = tot_ess_fnd = tot_ess_unf = D_ZERO
    tot_disc_need = tot_disc_fnd = tot_disc_unf = D_ZERO
    tot_rec = tot_feas_cats = tot_eff = tot_act = tot_up_cats = sum_rem = sum_over = D_ZERO

    for cat in sorted(all_cats):
        m = cat_meta[cat]
        app_amt = ccy_approved.get(cat)
        has_app = app_amt is not None
        act_amt = q2(state["cat_actual_by_cyc"][active_name].get(cat, D_ZERO))
        up_amt = commit_info["upcoming_by_cat"].get(cat, D_ZERO)
        unc_amt = m["unconstrained"]

        if m["is_ess"]:
            r = a_by_id.get(f"cat_ess:{cat}")
            unc_eff = r.unconstrained_need if r else unc_amt
            feas_amt = r.total_allocated if r else D_ZERO
            unf_amt = r.unfunded_shortfall if r else D_ZERO
            rec_amt = q2(unc_eff + (r.remainder_added if r else D_ZERO))
            unc_amt = unc_eff
            tot_ess_need += unc_eff; tot_ess_fnd += feas_amt; tot_ess_unf += unf_amt
            if unf_amt > D_ZERO:
                unfunded_commitments.append({"kind": "essential_category", "name": cat, "requested": money_str(unc_eff), "funded": money_str(feas_amt), "unfunded": money_str(unf_amt)})
        else:
            r_ess, r_nec, r_var = a_by_id.get(f"cat_ess_commit:{cat}"), a_by_id.get(f"cat_non_ess_commit:{cat}"), a_by_id.get(f"cat_disc:{cat}")
            parts = [x for x in (r_ess, r_nec, r_var) if x is not None]
            unc_amt = q2(sum((x.unconstrained_need for x in parts), D_ZERO))
            feas_amt = q2(sum((x.total_allocated for x in parts), D_ZERO))
            unf_amt = q2(sum((x.unfunded_shortfall for x in parts), D_ZERO))
            non_ess_fnd = q2((r_nec.total_allocated if r_nec else D_ZERO) + (r_var.total_allocated if r_var else D_ZERO))
            rec_amt = q2((r_ess.unconstrained_need if r_ess else m["ess_cm"]) + non_ess_fnd)
            if m["ess_cm"] > D_ZERO:
                e_need = r_ess.unconstrained_need if r_ess else m["ess_cm"]
                ef = r_ess.total_allocated if r_ess else D_ZERO
                eu = r_ess.unfunded_shortfall if r_ess else D_ZERO
                tot_ess_need += e_need; tot_ess_fnd += ef; tot_ess_unf += eu
                if eu > D_ZERO:
                    unfunded_commitments.append({"kind": "essential_commitment", "name": cat, "requested": money_str(e_need), "funded": money_str(ef), "unfunded": money_str(eu)})
            d_need = q2((r_nec.unconstrained_need if r_nec else D_ZERO) + (r_var.unconstrained_need if r_var else D_ZERO))
            d_unf = q2((r_nec.unfunded_shortfall if r_nec else D_ZERO) + (r_var.unfunded_shortfall if r_var else D_ZERO))
            tot_disc_need += d_need; tot_disc_fnd += non_ess_fnd; tot_disc_unf += d_unf
            if r_nec and r_nec.unfunded_shortfall > D_ZERO:
                unfunded_commitments.append({"kind": "non_essential_commitment", "name": cat, "requested": money_str(r_nec.unconstrained_need), "funded": money_str(r_nec.total_allocated), "unfunded": money_str(r_nec.unfunded_shortfall)})

        eff_b = app_amt if app_amt is not None else rec_amt
        if not has_app and eff_b == D_ZERO and act_amt == D_ZERO and up_amt == D_ZERO and unc_amt == D_ZERO:
            continue

        net_var = q2(eff_b - act_amt)
        rem_amt = max(D_ZERO, net_var)
        over_amt = max(D_ZERO, q2(act_amt - eff_b))
        uncomm_rem = q2(eff_b - act_amt - up_amt)
        util_pct = pct(act_amt, eff_b) if eff_b > D_ZERO else None
        st = "overspent" if over_amt > D_ZERO else ("projected_overspend" if uncomm_rem < D_ZERO else ("near_limit" if (util_pct is not None and util_pct >= _D_EIGHTY_FIVE) else "on_track"))

        rat = [
            f"Baseline {money_str(m['hist_base'])} ({m['base_method']}, {m['obs_cnt']} prior cycle(s))"
            if m["hist_base"] is not None else ("New category with no prior completed cycle history" if m["is_new"] else f"Variable baseline {m['base_method']}")
        ]
        if m["infl"]["applied"]:
            src_bits = ", ".join(x for x in (m["infl"]["source_market"], m["infl"]["price_source_kind"], m["infl"]["match_basis"]) if x)
            rat.append(f"+{m['infl']['applied_pct']}% inflation ({src_bits})")
        if m["ess_cm"] + m["non_ess_cm"] > D_ZERO:
            rat.append(f"commitments/schedules {money_str(q2(m['ess_cm'] + m['non_ess_cm']))}")
        if unf_amt > D_ZERO:
            rat.append(f"unfunded shortfall {money_str(unf_amt)}")
        if has_app:
            rat.append(f"using owner-approved budget {money_str(app_amt)}")

        tot_unc_cats += unc_amt; tot_rec += rec_amt; tot_feas_cats += feas_amt
        tot_eff += eff_b; tot_act += act_amt; tot_up_cats += up_amt
        sum_rem += rem_amt; sum_over += over_amt
        categories_out.append(
            {
                "category": cat, "priority_tier": m["tier"], "is_essential": m["is_ess"],
                "historical_baseline_spend": money_str(m["hist_base"]) if m["hist_base"] is not None else None,
                "historical_observation_cycles": m["obs_cnt"],
                "absent_prior_cycles_excluded": m["absent_excl"],
                "zero_spending_cycles_observed": m["zero_obs"],
                "baseline_method": m["base_method"], "inflation_adjustment": m["infl"],
                "unconstrained_need": money_str(unc_amt), "feasible_funded_allocation": money_str(feas_amt),
                "unfunded_shortfall": money_str(unf_amt), "recommended_budget": money_str(rec_amt),
                "has_owner_approved_budget": has_app,
                "owner_approved_budget": money_str(app_amt) if app_amt is not None else None,
                "effective_budget": money_str(eff_b),
                "effective_budget_source": "owner_approved" if has_app else "recommended",
                "actual_spend": money_str(act_amt), "remaining_budget": money_str(rem_amt),
                "net_budget_variance": money_str(net_var), "upcoming_commitments": money_str(up_amt),
                "uncommitted_remaining": money_str(uncomm_rem), "overspent_amount": money_str(over_amt),
                "utilization_pct": str(util_pct) if util_pct is not None else None,
                "utilization_status": "defined" if util_pct is not None else "undefined_zero_budget",
                "status": st, "rationale": "; ".join(rat) + ".",
            }
        )

    categories_out.sort(key=lambda c: (-q2(c["effective_budget"]), -q2(c["actual_spend"]), c["category"]))
    tot_unc_cats, tot_ess_need, tot_ess_fnd, tot_ess_unf = q2(tot_unc_cats), q2(tot_ess_need), q2(tot_ess_fnd), q2(tot_ess_unf)
    tot_disc_need, tot_disc_fnd, tot_disc_unf = q2(tot_disc_need), q2(tot_disc_fnd), q2(tot_disc_unf)
    tot_rec, tot_feas_cats, tot_eff, tot_act, tot_up_cats, sum_rem, sum_over = q2(tot_rec), q2(tot_feas_cats), q2(tot_eff), q2(tot_act), q2(tot_up_cats), q2(sum_rem), q2(sum_over)

    if debt_unfunded > D_ZERO:
        unfunded_commitments.append({"kind": "debt_due_in_cycle", "name": "Confirmed debt repayments due in cycle", "requested": money_str(debt_req), "funded": money_str(debt_funded), "unfunded": money_str(debt_unfunded)})
    for gp in goal_plans:
        if q2(gp["unfunded_contribution"]) > D_ZERO:
            unfunded_commitments.append({"kind": "savings_goal", "name": gp["name"], "requested": gp["requested_cycle_contribution"], "funded": gp["recommended_cycle_contribution"], "unfunded": gp["unfunded_contribution"]})

    ess_deficit = max(D_ZERO, q2(tot_ess_need - budget_funding)) if budget_funding is not None else D_ZERO
    ess_debt_def = max(D_ZERO, q2(tot_ess_need + debt_req - budget_funding)) if budget_funding is not None else D_ZERO
    tot_shortfall = alloc_res.total_unfunded_shortfall
    unalloc_cyc = alloc_res.unallocated_funds
    funding_status = "unknown" if budget_funding is None else ("essential_deficit" if ess_deficit > D_ZERO else ("debt_and_essential_deficit" if ess_debt_def > D_ZERO else ("constrained_shortfall" if tot_shortfall > D_ZERO else "sufficient")))

    alternatives: List[str] = []
    decisions: List[str] = []
    tradeoff_note: Optional[str] = None
    if budget_funding is None:
        tradeoff_note = f"No verified or expected income history exists in {ccy} for {active_name}; unconstrained needs are shown without fabricating available funding."
        decisions.append(f"Confirm expected cycle funding or approved budgets for {ccy}.")
    elif ess_deficit > D_ZERO:
        tradeoff_note = f"Essential expenditure ({money_str(tot_ess_need)} {ccy}) exceeds available cycle funding ({money_str(budget_funding)} {ccy}) by {money_str(ess_deficit)} {ccy}. Total unfunded shortfall: {money_str(tot_shortfall)} {ccy}; basic needs are not automatically reduced and feasible discretionary allocation is 0.00."
        if unalloc_pos is not None and unalloc_pos > D_ZERO:
            alternatives.append(f"Draw up to {money_str(min(unalloc_pos, ess_debt_def))} {ccy} from existing unallocated spendable funds ({money_str(unalloc_pos)} {ccy} available, excluding held funds and earmarked savings).")
        alternatives.append("Defer non-urgent savings contributions and pause discretionary / non-essential subscriptions.")
        alternatives.append("Review additional income, support, or payment-schedule adjustments to cover the essential deficit.")
        decisions.append(f"Approve how to cover the {money_str(ess_deficit)} {ccy} essential funding deficit.")
        if debt_unfunded > D_ZERO:
            decisions.append(f"Approve funding source or rescheduled deadline for {money_str(debt_unfunded)} {ccy} in unfunded debt due.")
    elif tot_shortfall > D_ZERO:
        tradeoff_note = f"Desired allocations ({money_str(alloc_res.total_unconstrained_need)} {ccy}) exceed available cycle funding ({money_str(budget_funding)} {ccy}) by {money_str(tot_shortfall)} {ccy}. Essentials ({money_str(tot_ess_fnd)}), debt due ({money_str(debt_funded)}), and savings ({money_str(sav_funded)}) are prioritized; feasible discretionary allocation is {money_str(tot_disc_fnd)} {ccy} (unfunded difference: {money_str(tot_disc_unf)} {ccy})."
        if unalloc_pos is not None and unalloc_pos > D_ZERO:
            alternatives.append(f"Optionally allocate {money_str(min(unalloc_pos, tot_shortfall))} {ccy} from existing unallocated funds ({money_str(unalloc_pos)} {ccy}) to cover the gap.")
        if sav_funded > D_ZERO and tot_disc_unf > D_ZERO:
            alternatives.append(f"Temporarily reduce planned savings ({money_str(sav_funded)} {ccy}) only with owner approval to expand discretionary room.")
        alternatives.append(f"Keep discretionary spending within the feasible {money_str(tot_disc_fnd)} {ccy} ceiling.")
        decisions.append("Confirm discretionary trade-offs or explicitly approve any budget override.")

    if any(gp["repricing_scenario"] is not None for gp in goal_plans):
        decisions.append("Review repriced savings-goal scenarios; approved targets and contributions remain unchanged unless approved.")
    if commit_info["uncertain_renewals"]:
        decisions.append(f"Review {len(commit_info['uncertain_renewals'])} uncertain/missing-renewal subscription(s) excluded from firm commitments.")

    tot_sav_cap = max(D_ZERO, q2(budget_funding - tot_ess_need - debt_req)) if budget_funding is not None else None
    proj_sav_cap = max(D_ZERO, q2(budget_funding - tot_eff - debt_req)) if budget_funding is not None else None
    rem_unalloc_sav_cap = max(D_ZERO, q2(budget_funding - tot_feas_cats - debt_funded - sav_funded)) if budget_funding is not None else None
    agg_net = q2(tot_eff - tot_act)
    agg_uncomm = q2(agg_net - tot_up_cats)
    applied_infl = [{"category": c["category"], "applied_pct": c["inflation_adjustment"]["applied_pct"], "source_market": c["inflation_adjustment"]["source_market"]} for c in categories_out if c["inflation_adjustment"]["applied"]]
    comp_stat = "sufficient_history" if len(prior_full) >= 2 and income_known else ("limited_history" if (len(prior_full) == 1 or income_known) else "insufficient_history")
    actual_gap = max(D_ZERO, q2(tot_ess_need + debt_req - actual_inc)) if funding_proj else None

    ccy_out = {
        "currency": ccy, "status": "ok", "advisory_only": True, "target_cycle": active_name,
        "cycle_boundaries": {
            "start_date": date_ctx.cycle_start_date.isoformat(), "end_date": date_ctx.forecast_end_date.isoformat(),
            "effective_as_of_date": effective_as_of.isoformat(), "cycle_days": cycle_days,
            "elapsed_days": date_ctx.elapsed_days, "remaining_days": date_ctx.remaining_days,
            "is_completed_cycle": date_ctx.is_completed_cycle, "boundary_is_confirmed": cyc_ctx["boundary_is_confirmed"],
            "boundary_status": cyc_ctx["boundary_status"], "duration_source": cyc_ctx["duration_source"],
            "cycle_overrun": date_ctx.cycle_overrun, "overrun_days": date_ctx.overrun_days,
            "prior_completed_full_cycles_used": len(prior_full),
            "excluded_incomplete_first_cycle": cyc_ctx["excluded_incomplete_first"],
        },
        "income_cycle_days": cycle_days, "active_country": active_country,
        "verified_cycle_income": money_str(actual_inc) if actual_inc > D_ZERO else None,
        "income_known": income_known,
        "personal_inflation_applied_pct": applied_infl[0]["applied_pct"] if len(applied_infl) == 1 else None,
        "debt_repayments_due_in_cycle": money_str(ob_info["owner_owes_due_unpaid"]),
        "planned_savings_goal_contributions": money_str(req_sav_contrib),
        "projected_savings_capacity": money_str(proj_sav_cap) if proj_sav_cap is not None else None,
        "tradeoff_note": tradeoff_note,
        "funding": {
            "funding_status": funding_status, "funding_basis": funding_basis, "funding_is_projected": funding_proj,
            "available_funding_for_budget": money_str(budget_funding) if budget_funding is not None else None,
            "actual_regular_allowance_received": money_str(actual_reg),
            "actual_additional_income_received": money_str(actual_add),
            "actual_verified_cycle_income": money_str(actual_inc),
            "actual_monetary_gifts_received": money_str(actual_gifts),
            "expected_regular_allowance_pending": money_str(exp_reg_pending) if exp_reg_pending is not None else None,
            "expected_regular_allowance_source": exp_allow_src,
            "projected_cycle_income": money_str(proj_inc) if proj_inc is not None else None,
            "actual_funding_gap_before_expected_allowance": money_str(actual_gap) if actual_gap is not None else None,
            "balances_known": state["balances_known"],
            "current_active_cash_balance": money_str(state["cash_as_of"]) if state["cash_as_of"] is not None else None,
            "held_third_party_funds_excluded": money_str(ob_info["held_funds_total"]),
            "current_spendable_cash": money_str(cur_spendable) if cur_spendable is not None else None,
            "existing_savings_allocations_earmarked": money_str(existing_sav_alloc),
            "existing_unallocated_funds": money_str(unalloc_pos) if unalloc_pos is not None else None,
            "existing_unallocated_funds_signed": money_str(unalloc_signed) if unalloc_signed is not None else None,
            "cycle_start_balances_known": state["start_balances_known"],
            "cycle_start_unallocated_funds": money_str(cyc_start_unalloc) if cyc_start_unalloc is not None else None,
            "excluded_non_income_inflows": {k: money_str(v) for k, v in state["excluded_inflows"].items()},
        },
        "allocation_summary": {
            "funding_status": funding_status,
            "available_funding": money_str(budget_funding) if budget_funding is not None else None,
            "unconstrained_essential_need": money_str(tot_ess_need), "unconstrained_debt_due": money_str(debt_req),
            "unconstrained_savings_planned": money_str(req_sav_contrib), "unconstrained_discretionary_need": money_str(tot_disc_need),
            "total_unconstrained_demand": money_str(alloc_res.total_unconstrained_need),
            "feasible_essential_allocation": money_str(tot_ess_fnd), "feasible_debt_allocation": money_str(debt_funded),
            "feasible_savings_allocation": money_str(sav_funded), "feasible_discretionary_allocation": money_str(tot_disc_fnd),
            "total_feasible_allocated": money_str(alloc_res.total_allocated) if budget_funding is not None else None,
            "unallocated_cycle_funds": money_str(unalloc_cyc) if unalloc_cyc is not None else None,
            "essential_deficit": money_str(ess_deficit), "unfunded_essential_shortfall": money_str(tot_ess_unf),
            "unfunded_debt_shortfall": money_str(debt_unfunded), "unfunded_savings_shortfall": money_str(sav_unfunded),
            "unfunded_discretionary_shortfall": money_str(tot_disc_unf), "total_unfunded_shortfall": money_str(tot_shortfall),
            "unfunded_commitments": unfunded_commitments, "alternatives": alternatives,
            "decisions_requiring_owner_approval": decisions,
        },
        "savings_goals_summary": {
            "existing_allocated_total": money_str(existing_sav_alloc),
            "total_savings_capacity": money_str(tot_sav_cap) if tot_sav_cap is not None else None,
            "planned_contributions_requested": money_str(req_sav_contrib),
            "recommended_contributions": money_str(sav_funded), "unfunded_contributions": money_str(sav_unfunded),
            "remaining_unallocated_savings_capacity": money_str(rem_unalloc_sav_cap) if rem_unalloc_sav_cap is not None else None,
            "goals": goal_plans,
        },
        "obligations_summary": {
            "owner_owes_due_unpaid": money_str(ob_info["owner_owes_due_unpaid"]),
            "owner_owes_paid_in_cycle": money_str(ob_info["owner_owes_paid_in_cycle"]),
            "owner_owes_cycle_commitment_total": money_str(ob_info["owner_owes_cycle_commitment_total"]),
            "owner_owes_future_dated": money_str(ob_info["owner_owes_future_dated"]),
            "owner_owes_undated": money_str(ob_info["owner_owes_undated"]),
            "owed_to_owner_total": money_str(ob_info["owed_to_owner_total"]),
            "owed_to_owner_shared_payments": money_str(ob_info["owed_to_owner_shared_payments"]),
            "owed_to_owner_loans": money_str(ob_info["owed_to_owner_loans"]),
            "owed_to_owner_refundable_deposits": money_str(ob_info["owed_to_owner_refundable_deposits"]),
            "held_funds_for_others_total": money_str(ob_info["held_funds_total"]),
            "held_advances_for_others": money_str(ob_info["held_advances_for_others"]),
            "held_refundable_deposits": money_str(ob_info["held_refundable_deposits"]),
            "due_in_cycle_items": ob_info["due_items"],
            "undated_owner_owes_items": ob_info["undated_owner_owes_items"],
            "historical_obligation_limitations": ob_info["historical_limitations"],
        },
        "commitments_summary": {
            "paid_recurring_in_cycle": money_str(commit_info["paid_sched_tot"]),
            "upcoming_recurring_in_cycle": money_str(commit_info["upcoming_sched_tot"]),
            "paid_explicit_commitments_in_cycle": money_str(commit_info["paid_cm_tot"]),
            "upcoming_explicit_commitments_in_cycle": money_str(commit_info["upcoming_cm_tot"]),
            "total_upcoming_commitments": money_str(tot_up_cats),
            "recurring_schedules": commit_info["recurring_items_out"],
            "upcoming_explicit_commitments": commit_info["kept_cm"],
            "skipped_or_already_paid_commitments": commit_info["skipped_cm"],
            "suppressed_duplicate_recurring": commit_info["suppressed_rec"],
            "uncertain_renewals": commit_info["uncertain_renewals"],
            "excluded_cancelled_subscriptions": commit_info["excluded_cancelled"],
        },
        "inflation_summary": {"matched_market": mkt_label, "market_selection_reason": mkt_reason, "categories_adjusted": applied_infl},
        "excluded_one_time_outliers": state["excluded_outliers"],
        "data_completeness": {
            "status": comp_stat, "prior_completed_full_cycles": len(prior_full),
            "excluded_incomplete_first_cycle": cyc_ctx["excluded_incomplete_first"],
            "income_known": income_known, "funding_is_projected": funding_proj,
            "balances_known": state["balances_known"],
            "historical_obligation_limitations_count": len(ob_info["historical_limitations"]),
        },
        "totals": {
            "total_unconstrained_category_need": money_str(tot_unc_cats),
            "total_recommended_budget": money_str(tot_rec),
            "total_feasible_category_allocation": money_str(tot_feas_cats),
            "total_effective_budget": money_str(tot_eff), "total_actual_spend": money_str(tot_act),
            "total_upcoming_commitments": money_str(tot_up_cats),
            "aggregate_net_budget_balance": money_str(agg_net),
            "aggregate_uncommitted_balance": money_str(agg_uncomm),
            "sum_category_remaining_budgets": money_str(sum_rem),
            "sum_category_overspent": money_str(sum_over),
            "total_remaining_budget": money_str(max(D_ZERO, agg_net)),
            "total_overspent": money_str(sum_over),
        },
        "reconciliation": {
            "funding_reconciled": budget_funding is None or q2(alloc_res.total_allocated + (unalloc_cyc or D_ZERO)) == budget_funding,
            "demand_shortfall_reconciled": budget_funding is None or q2(alloc_res.total_funded + tot_shortfall) == alloc_res.total_unconstrained_need,
            "component_allocations_reconciled": budget_funding is None or (
                q2(tot_ess_fnd + debt_funded + sav_funded + tot_disc_fnd) == alloc_res.total_allocated
                and q2(tot_ess_unf + debt_unfunded + sav_unfunded + tot_disc_unf) == tot_shortfall
                and q2(tot_ess_need + debt_req + req_sav_contrib + tot_disc_need) == alloc_res.total_unconstrained_need
            ),
            "category_balance_reconciled": q2(sum_rem - sum_over) == agg_net,
            "uncommitted_balance_reconciled": q2(agg_net - tot_up_cats) == agg_uncomm,
        },
        "categories": categories_out,
    }
    chart_out = {
        "budget_progress": {
            "chart_type": "progress_bars", "title": f"Budget Progress — {active_name} ({ccy})",
            "currency": ccy, "advisory_only": True,
            "labels": [c["category"] for c in categories_out],
            "actual_values": [c["actual_spend"] for c in categories_out],
            "budget_values": [c["effective_budget"] for c in categories_out],
            "recommended_values": [c["recommended_budget"] for c in categories_out],
            "owner_approved_values": [c["owner_approved_budget"] for c in categories_out],
            "upcoming_commitment_values": [c["upcoming_commitments"] for c in categories_out],
            "remaining_values": [c["remaining_budget"] for c in categories_out],
            "overspent_values": [c["overspent_amount"] for c in categories_out],
            "utilization_pcts": [c["utilization_pct"] for c in categories_out],
            "statuses": [c["status"] for c in categories_out],
        }
    }
    return ccy_out, chart_out


def recommend_budgets(
    dataset: IntelligenceDataset,
    *,
    subscription_report: Optional[Dict[str, Any]] = None,
    inflation_report: Optional[Dict[str, Any]] = None,
    debt_report: Optional[Dict[str, Any]] = None,
    currency: Optional[str] = None,
    country: Optional[str] = None,
    target_cycle: Optional[str] = None,
    as_of_date: Optional[date] = None,
    available_funding_override: Optional[Dict[str, Decimal | str]] = None,
) -> Dict[str, Any]:
    """Feature 5 — Advisory Income-Cycle Budget Recommendations per currency and category."""
    from .inflation import analyze_personal_inflation
    from .spending import _resolve_global_income_cycles, _slice_dataset_as_of
    from .subscriptions import analyze_subscriptions

    requested_as_of = as_of_date or dataset.as_of_date
    warnings: List[str] = []
    exceeds_cutoff = requested_as_of > dataset.as_of_date
    clamped_as_of = dataset.as_of_date if exceeds_cutoff else requested_as_of
    if exceeds_cutoff:
        warnings.append(f"Requested as_of_date {requested_as_of.isoformat()} exceeds verified dataset cutoff {dataset.as_of_date.isoformat()}; clamped to {clamped_as_of.isoformat()}.")

    def _envelope(status: str, ccys: Dict[str, Any], charts: Dict[str, Any], error: Optional[str] = None) -> Dict[str, Any]:
        out: Dict[str, Any] = {
            "feature": "budget_recommendations", "status": status,
            "as_of_date": clamped_as_of.isoformat(), "requested_as_of_date": requested_as_of.isoformat(),
            "dataset_verified_cutoff": dataset.as_of_date.isoformat(),
            "as_of_date_exceeds_dataset_cutoff": exceeds_cutoff, "advisory_only": True,
            "warnings": warnings,
            "note": "Recommendations are advisory proposals only and never impose limits or modify accounting records.",
            "currencies": ccys, "charts": charts,
        }
        if error is not None:
            out["error"] = error
        return out

    target_cycle_clean: Optional[str] = None
    if target_cycle is not None:
        target_cycle_clean = str(target_cycle).strip()
        if not target_cycle_clean:
            return _envelope("target_cycle_not_found", {}, {}, error="Target income cycle cannot be blank.")

    work_ds = _slice_dataset_as_of(dataset, clamped_as_of) if clamped_as_of < dataset.as_of_date else dataset
    entries = work_ds.filter_entries(currency=currency, include_historical=False)
    global_cycles = _resolve_global_income_cycles(work_ds)

    cfg = work_ds.config
    commitments_cfg = cfg.get("future_commitments") or []
    configured_schedules = list(cfg.get("recurring_schedules") or []) + [
        cm for cm in commitments_cfg if isinstance(cm, dict) and isinstance(cm.get("recurrence"), dict)
    ]
    essential_cats = work_ds.essential_categories()
    essential_sub_keys = {
        normalize_key(sc.get("service_key") or sc.get("service") or sc.get("name"))
        for sc in (cfg.get("subscriptions") or [])
        if isinstance(sc, dict) and sc.get("essential") is True
    }
    essential_sched_ids = {
        str(sc.get("schedule_id")).strip()
        for sc in configured_schedules
        if isinstance(sc, dict) and sc.get("essential") is True and sc.get("schedule_id")
    }
    funding_override_map = {k.upper(): q2(v) for k, v in (available_funding_override or {}).items()}

    # Validate externally supplied reports against cutoff and scope (reuse directly without duplicating datasets)
    subs_cache: Dict[date, Dict[str, Any]] = {}
    infl_cache: Dict[date, Dict[str, Any]] = {}
    supplied_sub_dates: set[date] = set()
    supplied_infl_dates: set[date] = set()

    if subscription_report is not None:
        sub_feat = subscription_report.get("feature")
        sd = _parse_iso_opt(subscription_report.get("as_of_date"))
        if sub_feat is not None and sub_feat != "subscription_intelligence":
            warnings.append(f"Ignored caller-supplied subscription_report with unexpected feature={sub_feat!r}.")
        elif sd is None:
            warnings.append("Ignored caller-supplied subscription_report with missing/invalid as_of_date.")
        elif sd > clamped_as_of:
            warnings.append(f"Caller-supplied subscription_report (as_of_date={sd.isoformat()}) exceeds effective cutoff {clamped_as_of.isoformat()}; recomputing strictly as of cutoff.")
        else:
            subs_cache[sd] = subscription_report
            supplied_sub_dates.add(sd)

    if inflation_report is not None:
        inf_feat = inflation_report.get("feature")
        inf_d = _parse_iso_opt(inflation_report.get("effective_comparison_cutoff") or inflation_report.get("as_of_date"))
        if inf_feat is not None and inf_feat != "personal_inflation":
            warnings.append(f"Ignored caller-supplied inflation_report with unexpected feature={inf_feat!r}.")
        elif inf_d is None:
            warnings.append("Ignored caller-supplied inflation_report with missing/invalid cutoff date.")
        elif inf_d > clamped_as_of:
            warnings.append(f"Caller-supplied inflation_report (cutoff={inf_d.isoformat()}) exceeds effective cutoff {clamped_as_of.isoformat()}; recomputing strictly as of cutoff.")
        else:
            infl_cache[inf_d] = inflation_report
            supplied_infl_dates.add(inf_d)

    if debt_report is not None:
        d_feat = debt_report.get("feature")
        dd = _parse_iso_opt(debt_report.get("as_of_date"))
        if d_feat is not None and d_feat != "debt_intelligence":
            warnings.append(f"Ignored caller-supplied debt_report with unexpected feature={d_feat!r}.")
        elif dd is not None and dd > clamped_as_of:
            warnings.append(f"Caller-supplied debt_report (as_of_date={dd.isoformat()}) exceeds effective cutoff {clamped_as_of.isoformat()}; obligations evaluated read-only strictly as of cutoff.")

    def _get_subs(cutoff: date, *, target_ccy: Optional[str] = None, expect_ccy_subs: bool = False) -> Dict[str, Any]:
        cached = subs_cache.get(cutoff)
        if cached is not None and cutoff in supplied_sub_dates and expect_ccy_subs and target_ccy and target_ccy not in (cached.get("currencies") or {}):
            warnings.append(f"Caller-supplied subscription_report omitted {target_ccy} despite active/configured subscriptions; recomputing strictly for scope.")
            cached = None
        if cached is None:
            cached = analyze_subscriptions(work_ds, currency=currency, as_of_date=cutoff)
            subs_cache[cutoff] = cached
            supplied_sub_dates.discard(cutoff)
        return cached

    def _get_infl(cutoff: date, *, target_ccy: Optional[str] = None, target_ctry: Optional[str] = None, has_ctry_spend: bool = False) -> Dict[str, Any]:
        cached = infl_cache.get(cutoff)
        if cached is not None and cutoff in supplied_infl_dates and has_ctry_spend and target_ccy and target_ctry:
            mkts = cached.get("markets") or {}
            if mkts and not any(
                str(m.get("currency") or "").upper() == target_ccy and str(m.get("country") or "").strip().lower() == target_ctry.lower()
                for m in mkts.values()
            ):
                warnings.append(f"Caller-supplied inflation_report omitted market {target_ctry} ({target_ccy}); recomputing strictly for scope.")
                cached = None
        if cached is None:
            cached = analyze_personal_inflation(work_ds, country=country, currency=currency, as_of_date=cutoff, subscription_report=_get_subs(cutoff))
            infl_cache[cutoff] = cached
            supplied_infl_dates.discard(cutoff)
        return cached

    by_ccy: Dict[str, List[TxEntry]] = defaultdict(list)
    for e in entries:
        by_ccy[e.tx.currency.upper()].append(e)

    currencies_out: Dict[str, Any] = {}
    charts_out: Dict[str, Any] = {}
    matched_any = False

    for ccy in sorted(by_ccy):
        ccy_entries = by_ccy[ccy]
        cyc_ctx, err_payload = _resolve_cycle_and_boundaries(ccy, ccy_entries, global_cycles, target_cycle_clean, clamped_as_of)
        if err_payload is not None or cyc_ctx is None:
            currencies_out[ccy] = err_payload
            continue

        matched_any = True
        date_ctx: ForecastDateContext = cyc_ctx["date_ctx"]
        eff_as_of = date_ctx.actual_end_date
        use_fast = eff_as_of == work_ds.as_of_date
        ccy_entries_as_of: Sequence[TxEntry] = (
            ccy_entries if use_fast else slice_entry_dates(ccy_entries, None, eff_as_of + ONE_DAY if eff_as_of < date.max else None)
        )

        def _eff_fn(ent: TxEntry):
            return work_ds.spending_effect(ent) if use_fast else classify_tx_spending(
                ent.tx, refunds_by_original_tx=work_ds.refunds_by_original_tx, essential_cats=essential_cats, as_of_date=eff_as_of
            )

        expect_subs = any(
            isinstance(x, dict) and str(x.get("currency") or "").upper() == ccy
            for x in (list(cfg.get("subscriptions") or ()) + configured_schedules)
        ) or any(
            e.tx.transaction_type in ("subscription_individual", "subscription_shared") or e.account.account_type == "Subscriptions"
            for e in ccy_entries_as_of
        )
        subs_block = (_get_subs(eff_as_of, target_ccy=ccy, expect_ccy_subs=expect_subs).get("currencies") or {}).get(ccy) or {}
        commit_info = _collect_commitments_and_schedules(
            ccy=ccy, cycle_start=date_ctx.cycle_start_date, cycle_end=date_ctx.forecast_end_date,
            effective_as_of=eff_as_of, ccy_entries_as_of=ccy_entries_as_of, subs_ccy_block=subs_block,
            configured_schedules=configured_schedules, commitments_cfg=commitments_cfg,
            essential_cats=essential_cats, essential_sub_keys=essential_sub_keys,
            essential_sched_ids=essential_sched_ids, entry_effect_fn=_eff_fn,
        )
        state = _scan_currency_state(
            dataset=dataset, ccy=ccy, ccy_entries_as_of=ccy_entries_as_of,
            active_name=cyc_ctx["active_name"], prior_full_set={c["income_cycle"] for c in cyc_ctx["prior_full"]},
            cycle_start=date_ctx.cycle_start_date, cycle_end=date_ctx.forecast_end_date,
            effective_as_of=eff_as_of, recurring_tx_ids=commit_info["recurring_tx_ids"], entry_effect_fn=_eff_fn,
        )
        active_country = (
            country.strip() if country
            else (max(sorted(state["active_country_spend"].items()), key=lambda kv: kv[1])[0] if state["active_country_spend"] else state["latest_country"])
        )
        has_ctry_spend = bool(
            active_country
            and (active_country in state["active_country_spend"] or any((e.tx.country or "").strip().lower() == active_country.lower() for e in ccy_entries_as_of))
        )
        infl_rep_eff = (
            _get_infl(eff_as_of, target_ccy=ccy, target_ctry=active_country, has_ctry_spend=has_ctry_spend)
            if (inflation_report is not None or active_country is not None)
            else None
        )
        ccy_out, chart_out = _build_currency_budget(
            ccy=ccy, cyc_ctx=cyc_ctx, commit_info=commit_info, state=state,
            infl_rep_eff=infl_rep_eff, active_country=active_country,
            work_ds=work_ds, essential_cats=essential_cats, funding_override=funding_override_map.get(ccy),
            warnings=warnings,
        )
        currencies_out[ccy] = ccy_out
        charts_out[ccy] = chart_out

    return _envelope("target_cycle_not_found" if (target_cycle_clean is not None and not matched_any) else "ok", currencies_out, charts_out)


def forecast_financial_position(
    dataset: IntelligenceDataset,
    *,
    spending_forecast_report: Optional[Dict[str, Any]] = None,
    subscription_report: Optional[Dict[str, Any]] = None,
    inflation_report: Optional[Dict[str, Any]] = None,
    debt_report: Optional[Dict[str, Any]] = None,
    currency: Optional[str] = None,
    horizon_cycles: int = 6,
    delayed_income_days: int = 0,
    unexpected_expenditure: Optional[Dict[str, Decimal | str]] = None,
    inflation_shock_pct: Optional[Decimal] = None,
    expected_income_override: Optional[Dict[str, Decimal | str]] = None,
) -> Dict[str, Any]:
    """Feature 8 — Future Financial-Position Forecasting & Cash Runway.

    Explicitly distinct from Spending Forecasting: models future spendable cash
    balances, financial runway, shortfalls, delayed-income troughs, unexpected
    expenditure shocks, recurring payments, due obligations, savings contributions,
    and personal inflation across expected, lower-spending, and higher-spending scenarios.
    """
    from .debt_goals import analyze_debts
    from .spending import forecast_spending
    from .subscriptions import analyze_subscriptions

    as_of = dataset.as_of_date
    subs_data = subscription_report or analyze_subscriptions(dataset, currency=currency)
    sf_data = spending_forecast_report or forecast_spending(dataset, subscription_report=subs_data, currency=currency)
    debt_data = debt_report or analyze_debts(dataset, currency=currency)

    cash_map = dataset.currency_cash_balances(active_only=True)
    held_map = dataset.held_funds_by_currency()
    spendable_map = dataset.spendable_cash_by_currency()
    goals_cfg = dataset.config.get("savings_goals") or []
    commitments_cfg = dataset.config.get("future_commitments") or []
    shocks_map = {k.upper(): q2(v) for k, v in (unexpected_expenditure or {}).items()}
    inc_override_map = {k.upper(): q2(v) for k, v in (expected_income_override or {}).items()}

    # Historical cycle verified income per currency
    income_by_ccy_cyc: Dict[str, Dict[str, Decimal]] = defaultdict(lambda: defaultdict(lambda: D_ZERO))
    for e in dataset.filter_entries(currency=currency, include_historical=False):
        if e.tx.transaction_type in INCOME_TRANSACTION_TYPES:
            ccy_i = e.tx.currency.upper()
            cyc_i = e.tx.income_cycle.strip()
            income_by_ccy_cyc[ccy_i][cyc_i] = q2(income_by_ccy_cyc[ccy_i][cyc_i] + q2(e.tx.verified_total))

    all_ccys = sorted(set(cash_map) | set(sf_data.get("currencies") or {}))
    if currency:
        all_ccys = [c for c in all_ccys if c == currency.upper()]

    currencies_out: Dict[str, Any] = {}
    charts_out: Dict[str, Any] = {}

    for ccy in all_ccys:
        total_cash = q2(cash_map.get(ccy, D_ZERO))
        held_funds = q2(held_map.get(ccy, D_ZERO))
        starting_spendable = q2(spendable_map.get(ccy, D_ZERO))
        allocated_savings = q2(
            sum((q2(g.get("allocated_amount") or D_ZERO) for g in goals_cfg if str(g.get("currency") or "").upper() == ccy), D_ZERO)
        )
        planned_savings_contrib = q2(
            sum(
                (
                    q2(g["planned_cycle_contribution"])
                    for g in goals_cfg
                    if str(g.get("currency") or "").upper() == ccy
                    and g.get("planned_cycle_contribution") not in (None, "")
                ),
                D_ZERO,
            )
        )
        unallocated_liquidity = q2(starting_spendable - allocated_savings)

        sf_ccy = (sf_data.get("currencies") or {}).get(ccy) or {}
        if sf_ccy.get("status") == "ok":
            nf = sf_ccy["next_full_cycle_forecast"]
            cycle_days = int(nf["estimated_days"])
            base_cycle_spend = q2(nf["expected"])
            low_cycle_spend = q2(nf["lower_bound"])
            high_cycle_spend = q2(nf["upper_bound"])
            spend_source = "spending_forecast_next_full_cycle"
        else:
            cycle_days = 30
            base_cycle_spend = low_cycle_spend = high_cycle_spend = D_ZERO
            spend_source = "no_spending_history"

        # Expected verified income per cycle
        if ccy in inc_override_map:
            exp_income_per_cycle = inc_override_map[ccy]
            income_source = "caller_override"
        else:
            inc_vals = [v for v in income_by_ccy_cyc.get(ccy, {}).values() if v > D_ZERO]
            if inc_vals:
                exp_income_per_cycle = q2(median_decimal(inc_vals) or D_ZERO)
                income_source = f"median_of_{len(inc_vals)}_verified_cycles"
            else:
                exp_income_per_cycle = D_ZERO
                income_source = "unknown_no_verified_income_history"

        # Personal inflation per cycle compounding factor
        measured_infl_pct = _extract_currency_inflation_pct(inflation_report, ccy)
        extra_shock = to_decimal(inflation_shock_pct) if inflation_shock_pct is not None else D_ZERO
        total_annual_infl_pct = (measured_infl_pct or D_ZERO) + extra_shock
        cycles_per_year = Decimal("365") / Decimal(max(1, cycle_days))
        cycle_infl_rate = (total_annual_infl_pct / D_HUNDRED) / cycles_per_year if total_annual_infl_pct > D_ZERO else D_ZERO

        # Index scheduled obligations with explicit due dates & known future commitments
        ccy_obs = (debt_data.get("currencies") or {}).get(ccy, {}).get("obligations") or []
        scheduled_payables: List[Tuple[date, Decimal, str]] = []
        scheduled_receivables: List[Tuple[date, Decimal, str]] = []
        for ob in ccy_obs:
            if ob["due_status"] in ("closed", "due_date_unknown") or not ob["due_date"]:
                continue
            dd = date.fromisoformat(ob["due_date"])
            amt = q2(ob["remaining_amount"])
            if amt <= D_ZERO:
                continue
            # Exclude `held_for_others` here because `starting_spendable` ALREADY excluded held funds
            if ob["direction"] == "owner_owes":
                scheduled_payables.append((dd, amt, ob["obligation_id"]))
            elif ob["direction"] == "owed_to_owner":
                scheduled_receivables.append((dd, amt, ob["obligation_id"]))

        ccy_commitments: List[Tuple[date, Decimal, str]] = []
        for cm in commitments_cfg:
            if str(cm.get("currency") or "").upper() != ccy or not cm.get("expected_date"):
                continue
            try:
                ccy_commitments.append((date.fromisoformat(str(cm["expected_date"])), q2(cm["amount"]), str(cm.get("name") or "Commitment")))
            except Exception:
                continue

        shock_amt = shocks_map.get(ccy, D_ZERO)

        def _simulate_scenario(scenario_name: str, cycle_spend_base: Decimal, *, apply_delay: int, apply_shock: Decimal) -> Dict[str, Any]:
            bal = starting_spendable
            points: List[Dict[str, Any]] = [
                {
                    "cycle_index": 0,
                    "date": as_of.isoformat(),
                    "data_kind": "actual_starting_balance",
                    "starting_balance": money_str(bal),
                    "expected_income": "0.00",
                    "expected_spending": "0.00",
                    "scheduled_obligation_outflows": "0.00",
                    "scheduled_obligation_inflows": "0.00",
                    "known_commitments": "0.00",
                    "unexpected_shock": "0.00",
                    "planned_savings_contribution": "0.00",
                    "ending_balance": money_str(bal),
                    "intra_cycle_delayed_income_trough": money_str(bal),
                    "shortfall": "0.00" if bal >= D_ZERO else money_str(abs(bal)),
                }
            ]
            first_shortfall_date: Optional[str] = None
            max_shortfall = D_ZERO if bal >= D_ZERO else abs(bal)
            if bal < D_ZERO:
                first_shortfall_date = as_of.isoformat()

            for k in range(1, max(1, horizon_cycles) + 1):
                win_start = as_of + timedelta(days=(k - 1) * cycle_days)
                win_end = as_of + timedelta(days=k * cycle_days)
                infl_factor = (Decimal("1") + cycle_infl_rate) ** k
                cycle_spend = q2(cycle_spend_base * infl_factor)

                # Obligations & commitments due in window (cycle 1 includes today == win_start plus already-overdue payables)
                if k == 1:
                    ob_out = q2(sum((amt for dd, amt, _ in scheduled_payables if dd <= win_end), D_ZERO))
                    ob_in = q2(sum((amt for dd, amt, _ in scheduled_receivables if win_start <= dd <= win_end), D_ZERO))
                    cm_out = q2(sum((amt for dd, amt, _ in ccy_commitments if win_start <= dd <= win_end), D_ZERO))
                else:
                    ob_out = q2(sum((amt for dd, amt, _ in scheduled_payables if win_start < dd <= win_end), D_ZERO))
                    ob_in = q2(sum((amt for dd, amt, _ in scheduled_receivables if win_start < dd <= win_end), D_ZERO))
                    cm_out = q2(sum((amt for dd, amt, _ in ccy_commitments if win_start < dd <= win_end), D_ZERO))
                sh_out = apply_shock if k == 1 else D_ZERO

                # Delayed income trough: if income arrives `apply_delay` days late in cycle 1,
                # spending during those delay days drains balance BEFORE income arrives!
                daily_burn = safe_div(cycle_spend, Decimal(cycle_days), scale="0.0001") or D_ZERO
                if k == 1 and apply_delay > 0:
                    delay_drain = q2(daily_burn * Decimal(apply_delay))
                    trough = q2(bal - delay_drain - ob_out - cm_out - sh_out)
                else:
                    trough = q2(bal - cycle_spend - ob_out - cm_out - sh_out + exp_income_per_cycle + ob_in)

                end_bal = q2(bal + exp_income_per_cycle + ob_in - cycle_spend - ob_out - cm_out - sh_out)
                worst_pt = min(trough, end_bal)
                shortfall = max(D_ZERO, q2(-worst_pt))
                if shortfall > D_ZERO:
                    if first_shortfall_date is None:
                        first_shortfall_date = (
                            (win_start + timedelta(days=apply_delay)).isoformat()
                            if (k == 1 and apply_delay > 0 and trough < D_ZERO)
                            else win_end.isoformat()
                        )
                    max_shortfall = max(max_shortfall, shortfall)

                # Potential savings contribution feasible in this cycle without dipping below 0
                feasible_savings = min(planned_savings_contrib, max(D_ZERO, end_bal))

                points.append(
                    {
                        "cycle_index": k,
                        "date": win_end.isoformat(),
                        "data_kind": "forecast",
                        "starting_balance": money_str(bal),
                        "expected_income": money_str(exp_income_per_cycle),
                        "expected_spending": money_str(cycle_spend),
                        "scheduled_obligation_outflows": money_str(ob_out),
                        "scheduled_obligation_inflows": money_str(ob_in),
                        "known_commitments": money_str(cm_out),
                        "unexpected_shock": money_str(sh_out),
                        "planned_savings_contribution": money_str(feasible_savings),
                        "ending_balance": money_str(end_bal),
                        "intra_cycle_delayed_income_trough": money_str(trough),
                        "shortfall": money_str(shortfall),
                    }
                )
                bal = end_bal

            # Runway without any new income
            daily_rate = safe_div(cycle_spend_base, Decimal(cycle_days), scale="0.0001")
            if starting_spendable <= D_ZERO:
                runway_days_zero_inc: Optional[int] = 0
                runway_cycles_zero_inc: Optional[str] = "0.00"
            elif daily_rate and daily_rate > D_ZERO:
                runway_days_zero_inc = int((starting_spendable / daily_rate).to_integral_value(rounding=ROUND_HALF_UP))
                runway_cycles_zero_inc = str(safe_div(starting_spendable, cycle_spend_base, scale="0.01"))
            else:
                runway_days_zero_inc = None
                runway_cycles_zero_inc = None

            # Runway WITH expected income
            net_burn_per_cycle = q2(cycle_spend_base - exp_income_per_cycle)
            if net_burn_per_cycle <= D_ZERO and first_shortfall_date is None:
                runway_with_inc = "sustainable_positive_cashflow"
            elif net_burn_per_cycle > D_ZERO and starting_spendable > D_ZERO:
                runway_with_inc = f"{safe_div(starting_spendable, net_burn_per_cycle, scale='0.01')} cycles"
            elif starting_spendable <= D_ZERO:
                runway_with_inc = "0.00 cycles (already in deficit)"
            else:
                runway_with_inc = "shortfall_in_horizon"

            return {
                "scenario": scenario_name,
                "cycle_spending_baseline": money_str(cycle_spend_base),
                "final_projected_balance": money_str(bal),
                "runway_days_without_new_income": runway_days_zero_inc,
                "runway_cycles_without_new_income": runway_cycles_zero_inc,
                "runway_with_expected_income": runway_with_inc,
                "shortfall_date": first_shortfall_date,
                "max_shortfall_amount": money_str(max_shortfall),
                "projection": points,
            }

        sc_expected = _simulate_scenario("expected", base_cycle_spend, apply_delay=delayed_income_days, apply_shock=shock_amt)
        sc_lower = _simulate_scenario("lower_spending", low_cycle_spend, apply_delay=delayed_income_days, apply_shock=shock_amt)
        sc_higher = _simulate_scenario("higher_spending", high_cycle_spend, apply_delay=delayed_income_days, apply_shock=shock_amt)

        # Dedicated stress what-if comparisons (if caller didn't already supply delay/shock, show +14d delay & +25% shock impact!)
        what_if_delay_days = delayed_income_days if delayed_income_days > 0 else 14
        what_if_delay = _simulate_scenario(
            f"what_if_delayed_income_{what_if_delay_days}d",
            base_cycle_spend,
            apply_delay=what_if_delay_days,
            apply_shock=D_ZERO,
        )
        what_if_shock_amt = shock_amt if shock_amt > D_ZERO else q2(base_cycle_spend * Decimal("0.25"))
        what_if_shock = _simulate_scenario(
            "what_if_unexpected_expenditure",
            base_cycle_spend,
            apply_delay=0,
            apply_shock=what_if_shock_amt,
        )

        uncertainty_notes: List[str] = []
        if income_source == "unknown_no_verified_income_history":
            uncertainty_notes.append(
                "No verified recurring income found in this currency; expected future income set conservatively to 0.00."
            )
        if spend_source == "no_spending_history":
            uncertainty_notes.append("No spending history found in this currency; projected expenses are 0.00.")
        if scheduled_receivables:
            uncertainty_notes.append(
                f"{len(scheduled_receivables)} receivable(s) with explicit due dates are included; actual collection timing may vary."
            )

        currencies_out[ccy] = {
            "currency": ccy,
            "status": "ok",
            "forecast_kind": "financial_position_and_runway",
            "horizon_cycles": horizon_cycles,
            "cycle_days": cycle_days,
            "starting_position": {
                "data_kind": "actual",
                "total_active_cash_balance": money_str(total_cash),
                "held_funds_for_others_excluded": money_str(held_funds),
                "starting_spendable_balance": money_str(starting_spendable),
                "allocated_savings_earmarked": money_str(allocated_savings),
                "unallocated_spendable_liquidity": money_str(unallocated_liquidity),
            },
            "assumptions": {
                "expected_income_per_cycle": money_str(exp_income_per_cycle),
                "income_source": income_source,
                "spending_source": spend_source,
                "measured_personal_inflation_pct": str(measured_infl_pct) if measured_infl_pct is not None else None,
                "extra_inflation_shock_pct": str(extra_shock) if extra_shock != D_ZERO else None,
                "planned_savings_contribution_per_cycle": money_str(planned_savings_contrib),
                "delayed_income_days_applied": delayed_income_days,
                "unexpected_expenditure_applied": money_str(shock_amt),
                "uncertainty_notes": uncertainty_notes,
            },
            "scenarios": {
                "expected": sc_expected,
                "lower_spending": sc_lower,
                "higher_spending": sc_higher,
            },
            "stress_tests": {
                "delayed_income": {
                    "delay_days": what_if_delay_days,
                    "cycle1_trough_balance": what_if_delay["projection"][1]["intra_cycle_delayed_income_trough"]
                    if len(what_if_delay["projection"]) > 1
                    else money_str(starting_spendable),
                    "shortfall_date": what_if_delay["shortfall_date"],
                    "max_shortfall_amount": what_if_delay["max_shortfall_amount"],
                },
                "unexpected_expenditure": {
                    "shock_amount": money_str(what_if_shock_amt),
                    "final_projected_balance": what_if_shock["final_projected_balance"],
                    "shortfall_date": what_if_shock["shortfall_date"],
                    "max_shortfall_amount": what_if_shock["max_shortfall_amount"],
                },
            },
        }

        charts_out[ccy] = {
            "balance_projection_runway": {
                "chart_type": "line",
                "title": f"Projected Spendable Balance & Runway ({ccy})",
                "currency": ccy,
                "dates": [pt["date"] for pt in sc_expected["projection"]],
                "expected_balances": [pt["ending_balance"] for pt in sc_expected["projection"]],
                "lower_spending_balances": [pt["ending_balance"] for pt in sc_lower["projection"]],
                "higher_spending_balances": [pt["ending_balance"] for pt in sc_higher["projection"]],
            }
        }

    return {
        "feature": "financial_forecasting",
        "as_of_date": as_of.isoformat(),
        "distinction": "Projects future spendable cash balance and financial runway (distinct from expense-only spending forecasts).",
        "currencies": currencies_out,
        "charts": charts_out,
    }
