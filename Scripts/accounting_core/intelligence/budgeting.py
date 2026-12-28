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
from datetime import date, datetime, timedelta
from decimal import Decimal, ROUND_FLOOR, ROUND_HALF_UP
from typing import Any, Dict, List, Optional, Sequence, Tuple

from ..constants import CLOSED_OBLIGATION_STATUSES, TRANSFER_TRANSACTION_TYPES
from ..money import money_str, to_decimal
from ..travel import is_transit_country_label, is_transit_status
from .actual_forecast_primitives import (
    BudgetAllocationRequest,
    CashFlowEvent,
    CashFlowProjectionResult,
    DEFAULT_POSTED_LOOKBACK_DAYS,
    ForecastDateContext,
    ForecastScheduleOccurrence,
    PostedScheduleTransaction,
    ScheduleSpec,
    TrackingBudgetPeriod,
    build_forecast_date_context,
    build_future_schedule_occurrences,
    compute_priority_budget_allocations,
    evaluate_cycle_schedule_outflow,
    index_posted_schedule_transactions,
    is_schedule_occurrence_posted,
    parse_recur_config_dict,
    project_dated_cashflow,
    project_tracking_budget_forecast,
    select_category_history_cycles,
)
from .dataset import (
    D_HUNDRED,
    D_ZERO,
    HELD_FUNDS_OBLIGATION_TYPES,
    IntelligenceDataset,
    PAYABLE_OBLIGATION_TYPES,
    RECEIVABLE_OBLIGATION_TYPES,
    REFUND_TRANSACTION_TYPES,
    TxEntry,
    _parse_iso_date_opt as _parse_iso_opt,
    classify_tx_spending,
    evaluate_obligation_as_of,
    evaluate_obligation_state_as_of,
    infer_income_cycles,
    median_decimal,
    normalize_key,
    pct,
    personal_item_weights,
    q2,
    resolve_savings_goal_as_of,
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
_CANCELLED_SUB_STATUSES = frozenset(
    {"cancelled_confirmed", "ended_confirmed", "cancelled_active_until_term_end", "paused"}
)
_EXCLUDED_INFLOW_BUCKETS: Dict[str, str] = {
    "gift_physical_received": "physical_gifts_non_monetary",
    "loan_borrowed": "borrowed_money",
    "shared_payment_reimbursement": "reimbursements_and_recoveries",
    "loan_repayment_received": "reimbursements_and_recoveries",
    "deposit_returned": "reimbursements_and_recoveries",
    "money_in_transit_received": "internal_transfers",
    "shared_payment_advance_received": "held_third_party_funds_received",
    "deposit_received": "held_third_party_funds_received",
    "refund_pending": "refunds",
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
    goals_cfg: Sequence[Any],
    inflation_report: Optional[Dict[str, Any]],
    ccy: str,
    *,
    effective_as_of: Optional[date] = None,
    snapshot_as_of: Optional[date] = None,
) -> Tuple[List[Dict[str, Any]], Decimal, Decimal]:
    """Return `(goal_plans, total_existing_allocations, total_requested_contributions)` for `ccy`."""
    repricing_by_gid: Dict[str, Dict[str, Any]] = {}
    for gi in ((inflation_report or {}).get("goal_repricing_impacts") or ()):
        if isinstance(gi, dict) and gi.get("goal_id") and str(gi.get("currency") or "").strip().upper() == ccy:
            repricing_by_gid.setdefault(str(gi["goal_id"]), gi)
    plans: List[Dict[str, Any]] = []
    seen_gids: set[str] = set()
    tot_alloc = tot_req = D_ZERO
    eff_d = effective_as_of or date.max
    snap_d = snapshot_as_of or eff_d

    for idx, g in enumerate(goals_cfg):
        if not isinstance(g, dict) or str(g.get("currency") or "").strip().upper() != ccy:
            continue
        st, skip_reason, issue = resolve_savings_goal_as_of(g, idx=idx, eff_as_of=eff_d, snapshot_as_of=snap_d)
        if skip_reason is not None or issue is not None or st is None:
            continue
        if st.goal_id in seen_gids:
            continue
        seen_gids.add(st.goal_id)
        if not st.earmark_active:
            continue

        gid, target, alloc, remaining = st.goal_id, st.target_amount, st.allocated_amount, st.remaining_amount
        tot_alloc += max(D_ZERO, alloc)
        is_fully_funded = remaining == D_ZERO
        raw_planned = st.planned_cycle_contribution

        capped_reason: Optional[str] = None
        if st.lifecycle_status == "paused":
            req_contrib = D_ZERO
            if raw_planned is not None and raw_planned > D_ZERO:
                capped_reason = "goal_paused_no_new_contribution"
        elif is_fully_funded and not st.allow_overfunding:
            req_contrib = D_ZERO
            if raw_planned is not None and raw_planned > D_ZERO:
                capped_reason = "fully_funded_no_additional_contribution_recommended"
        elif not raw_planned:
            req_contrib = D_ZERO
        elif not st.allow_exceed_remaining and raw_planned > remaining:
            req_contrib = remaining
            capped_reason = f"capped_from_{money_str(raw_planned)}_to_remaining_target_{money_str(remaining)}"
        else:
            req_contrib = raw_planned

        tot_req += req_contrib
        prio = st.priority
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
                "goal_id": gid, "name": st.name, "priority": prio,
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
        "active_meta": active_meta,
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


def _historical_legacy_due_label(ob_state: Any) -> Optional[str]:
    """Return the pre-cutoff legacy undated due date without leaking post-cutoff amendments/clears."""
    for dh in ob_state.due_date_history:
        if dh.effective_date is None and dh.due_date:
            return dh.due_date
    return ob_state.recorded_due_date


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
    cross_ccy_obs: Sequence[Tuple[date, Any]] = (),
) -> Dict[str, Any]:
    """Single O(N) pass collecting income, spending, outlier counters, balances, and read-only obligations."""
    from .spending import _allocate_item_amounts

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

    def _accumulate_ob(dt: date, ob: Any) -> None:
        nonlocal ob_due_unpaid, ob_paid_cyc, ob_future, ob_undated
        nonlocal ob_owed_shared, ob_owed_loans, ob_owed_dep
        nonlocal ob_held_adv, ob_held_dep, ob_held_pre
        ob_state = evaluate_obligation_state_as_of(
            ob, effective_as_of, dataset.as_of_date, snapshot_as_of=dataset.canonical_snapshot_date
        )
        rem, st, has_lim = ob_state.remaining_amount, ob_state.status, ob_state.has_historical_adjustment_uncertainty
        if has_lim:
            ob_limitations.append(
                f"Obligation {ob.obligation_id} ({ob.counterparty}, {ccy}) has legacy undated write-off/forfeiture "
                f"amounts; point-in-time state as of {effective_as_of.isoformat()} reflects dated events only."
            )
        if ob_state.has_historical_due_date_uncertainty:
            leg_due = _historical_legacy_due_label(ob_state)
            ob_limitations.append(
                f"Obligation {ob.obligation_id} ({ob.counterparty}, {ccy}) has recorded due date "
                f"{leg_due} without a verified agreement/amendment date; "
                f"treated as historically undated as of {effective_as_of.isoformat()} (not asserted overdue or due in cycle)."
            )
        otype = ob.obligation_type
        if otype in HELD_FUNDS_OBLIGATION_TYPES and dt < cycle_start:
            _, pre_rem, pre_st, _ = evaluate_obligation_as_of(
                ob, pre_cycle_cutoff, dataset.as_of_date, snapshot_as_of=dataset.canonical_snapshot_date
            )
            if pre_st not in CLOSED_OBLIGATION_STATUSES and pre_rem > D_ZERO:
                ob_held_pre += pre_rem
        if otype in PAYABLE_OBLIGATION_TYPES and otype not in HELD_FUNDS_OBLIGATION_TYPES and ob_state.settlements:
            for sp in ob_state.settlements:
                sd = _parse_iso_opt(sp.local_date)
                if sd is not None and cycle_start <= sd <= effective_as_of:
                    ob_paid_cyc += sp.amount
        if st in CLOSED_OBLIGATION_STATUSES or rem <= D_ZERO:
            return
        if otype in HELD_FUNDS_OBLIGATION_TYPES:
            if otype == "advance_held":
                ob_held_adv += rem
            else:
                ob_held_dep += rem
        elif otype in PAYABLE_OBLIGATION_TYPES:
            due_d = _parse_iso_opt(ob_state.effective_due_date)
            if due_d is None:
                ob_undated += rem
                undated_items.append(
                    {
                        "obligation_id": ob.obligation_id,
                        "obligation_type": otype,
                        "counterparty": ob.counterparty,
                        "remaining_amount": money_str(rem),
                        "due_date": None,
                        "due_status": ob_state.due_status,
                    }
                )
            elif due_d <= cycle_end:
                ob_due_unpaid += rem
                due_items.append(
                    {
                        "obligation_id": ob.obligation_id,
                        "obligation_type": otype,
                        "counterparty": ob.counterparty,
                        "remaining_amount": money_str(rem),
                        "due_date": due_d.isoformat(),
                        "due_status": "overdue" if due_d < effective_as_of else ("due_today" if due_d == effective_as_of else "due_in_cycle"),
                    }
                )
            else:
                ob_future += rem
        elif otype in RECEIVABLE_OBLIGATION_TYPES:
            if otype == "deposit_recoverable":
                ob_owed_dep += rem
            elif otype == "loan_receivable":
                ob_owed_loans += rem
            else:
                ob_owed_shared += rem

    for ob_dt, ob in cross_ccy_obs:
        if ob_dt <= effective_as_of:
            _accumulate_ob(ob_dt, ob)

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
                _accumulate_ob(dt, ob)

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
            eff_tr = entry_effect_fn(e)
            if eff_tr.movement_class != "spending" or eff_tr.personal_net_spend <= D_ZERO:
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

    all_cats = set(state["all_cats_seen"]) | set(commit_info["ess_commit_by_cat"]) | set(commit_info["non_ess_commit_by_cat"]) | set(ccy_approved)

    # Funding & liquidity (never double-counts opening balance + cycle income; never fabricates unknown as 0.00)
    goal_plans, existing_sav_alloc, req_sav_contrib = _evaluate_savings_goals_for_budget(
        cfg.get("savings_goals") or [],
        infl_rep_eff,
        ccy,
        effective_as_of=effective_as_of,
        snapshot_as_of=work_ds.canonical_snapshot_date or work_ds.as_of_date,
    )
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
        cfg_exp_allow = _parse_expected_regular_allowance(cfg, ccy, effective_as_of)
        if cyc_ctx["is_completed"]:
            exp_reg_pending, exp_allow_src = D_ZERO, "completed_cycle_no_regular_allowance"
        elif cfg_exp_allow is not None:
            exp_reg_pending, exp_allow_src = cfg_exp_allow, "owner_configured_expected_allowance"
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

    if as_of_date is not None and (isinstance(as_of_date, datetime) or not isinstance(as_of_date, date)):
        raise ValueError(f"as_of_date must be a datetime.date (not datetime), got {as_of_date!r}.")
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
            "filters": {
                "currency": (currency or "").strip().upper() or None,
                "country": country.strip() if country else None,
                "target_cycle": target_cycle.strip() if (target_cycle and target_cycle.strip()) else None,
            },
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
            rep_filters = cached.get("filters") if isinstance(cached.get("filters"), dict) else {}
            f_ccy = str(rep_filters.get("currency") or "").strip().upper() or None
            f_ctry = str(rep_filters.get("country") or "").strip().lower() or None
            filter_excludes_target = (f_ccy is not None and f_ccy != target_ccy) or (
                f_ctry is not None and f_ctry != target_ctry.lower()
            )
            mkts = cached.get("markets") or {}
            has_target_mkt = any(
                str(m.get("currency") or "").upper() == target_ccy and str(m.get("country") or "").strip().lower() == target_ctry.lower()
                for m in mkts.values()
            )
            if not has_target_mkt and (filter_excludes_target or (not rep_filters and bool(mkts))):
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

    # Collect cross-currency obligations denominated in a currency different from their parent tx
    cross_ccy_obs_by_ccy: Dict[str, List[Tuple[date, Any]]] = defaultdict(list)
    for e in work_ds.canonical_entries:
        if not e.tx.obligations:
            continue
        p_ccy = e.tx.currency.upper()
        for ob in e.tx.obligations:
            o_ccy = ob.currency.upper()
            if o_ccy != p_ccy:
                cross_ccy_obs_by_ccy[o_ccy].append((e.tx.local_date, ob))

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
            cross_ccy_obs=cross_ccy_obs_by_ccy.get(ccy, ()),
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


_MAX_HORIZON_CYCLES = 120
_MAX_FORECAST_DAYS = 3_660
_DAILY_RATE_EVENT_SOURCES = ("feature2_daily_variable_rate", "confirmed_future_location", "explicit_scenario_country")
_D_365 = Decimal("365")


def _parse_strict_nonneg_money_map(raw: Optional[Dict[str, Any]], field_name: str) -> Dict[str, Decimal]:
    if raw is None:
        return {}
    if not isinstance(raw, dict):
        raise ValueError(f"{field_name} must be a mapping of currency -> monetary amount.")
    out: Dict[str, Decimal] = {}
    for k, v in raw.items():
        if isinstance(v, bool) or v is None or (isinstance(v, str) and not v.strip()):
            raise ValueError(f"{field_name}[{k!r}] must be a non-negative monetary amount, got {v!r}.")
        ccy = str(k).strip().upper()
        if not ccy:
            raise ValueError(f"{field_name} contains a blank currency key.")
        amt = q2(v)
        if amt < D_ZERO:
            raise ValueError(f"{field_name}[{ccy}] cannot be negative, got {amt}.")
        out[ccy] = amt
    return out


def _cfg_seq(cfg: Dict[str, Any], key: str) -> Sequence[Any]:
    val = cfg.get(key)
    return val if isinstance(val, (list, tuple)) else ()


def _norm_ccy(val: Any) -> str:
    return str(val or "").strip().upper()


def _safe_opt_money(val: Any) -> Optional[Decimal]:
    from .spending import _parse_optional_money

    if isinstance(val, bool):
        return None
    try:
        return _parse_optional_money(val)
    except Exception:
        return None


def _safe_personal_amount(item: Dict[str, Any]) -> Optional[Decimal]:
    from .spending import _resolve_personal_amount

    if isinstance(item.get("personal_amount"), bool) or isinstance(item.get("amount"), bool):
        return None
    try:
        return _resolve_personal_amount(item)
    except Exception:
        return None


def _parse_expected_regular_allowance(cfg: Dict[str, Any], ccy: str, effective_as_of: date) -> Optional[Decimal]:
    """Parse scalar or point-in-time dict `expected_regular_allowance[ccy]` safely (shared by Features 5 & 8)."""
    exp_map = cfg.get("expected_regular_allowance")
    if not isinstance(exp_map, dict):
        return None
    raw_ea = exp_map.get(ccy)
    if raw_ea in (None, "") or isinstance(raw_ea, bool):
        return None
    if isinstance(raw_ea, dict):
        ea_conf = _parse_iso_opt(raw_ea.get("confirmed_on") or raw_ea.get("effective_from"))
        if ea_conf is not None and ea_conf > effective_as_of:
            return None
        amt_raw = raw_ea.get("amount")
        if amt_raw in (None, "") or isinstance(amt_raw, bool):
            return None
        try:
            return max(D_ZERO, q2(amt_raw))
        except Exception:
            return None
    try:
        return max(D_ZERO, q2(raw_ea))
    except Exception:
        return None


def _parse_strict_pct(raw: Any, field_name: str, *, lo: Decimal, hi: Decimal) -> Decimal:
    if isinstance(raw, bool) or raw is None or (isinstance(raw, str) and not raw.strip()):
        raise ValueError(f"{field_name} must be a finite percentage, got {raw!r}.")
    val = to_decimal(raw)
    if val < lo or val > hi:
        raise ValueError(f"{field_name} must be between {lo} and {hi}, got {val}.")
    return val


def _validate_forecast_inputs(
    *,
    horizon_cycles: int,
    horizon_days: Optional[int],
    delayed_income_days: int,
    unexpected_expenditure: Optional[Dict[str, Any]],
    unexpected_expenditure_date: Optional[date | str],
    expected_income_override: Optional[Dict[str, Any]],
    inflation_shock_pct: Optional[Decimal | str],
    future_inflation_assumptions: Optional[Dict[str, Any]],
    allowance_reduction_pct: Decimal | str,
    travel_cost_increase_pct: Decimal | str,
    essential_cost_increase_pct: Decimal | str,
    consolidation_currency: Optional[str],
    fx_transfer_fee_pct: Decimal | str,
) -> Dict[str, Any]:
    """Fail-closed validation of Feature 8 parameters (rejects booleans, negatives, NaN/Inf, extremes)."""
    if isinstance(horizon_cycles, bool) or not isinstance(horizon_cycles, int) or not (1 <= horizon_cycles <= _MAX_HORIZON_CYCLES):
        raise ValueError(f"horizon_cycles must be an integer between 1 and {_MAX_HORIZON_CYCLES}, got {horizon_cycles!r}.")
    if horizon_days is not None and (isinstance(horizon_days, bool) or not isinstance(horizon_days, int) or not (1 <= horizon_days <= _MAX_FORECAST_DAYS)):
        raise ValueError(f"horizon_days must be an integer between 1 and {_MAX_FORECAST_DAYS}, got {horizon_days!r}.")
    if isinstance(delayed_income_days, bool) or not isinstance(delayed_income_days, int) or not (0 <= delayed_income_days <= _MAX_FORECAST_DAYS):
        raise ValueError(f"delayed_income_days must be an integer between 0 and {_MAX_FORECAST_DAYS}, got {delayed_income_days!r}.")

    shock_d: Optional[date] = None
    if unexpected_expenditure_date is not None:
        shock_d = (
            unexpected_expenditure_date
            if (isinstance(unexpected_expenditure_date, date) and not isinstance(unexpected_expenditure_date, datetime))
            else (None if isinstance(unexpected_expenditure_date, datetime) else _parse_iso_opt(unexpected_expenditure_date))
        )
        if shock_d is None:
            raise ValueError(f"Invalid unexpected_expenditure_date: {unexpected_expenditure_date!r}. Expected ISO YYYY-MM-DD.")

    cons_ccy: Optional[str] = None
    if consolidation_currency is not None and str(consolidation_currency).strip():
        cc = str(consolidation_currency).strip().upper()
        if not (cc.isascii() and cc.isalpha() and len(cc) >= 3):
            raise ValueError(f"Invalid consolidation_currency {consolidation_currency!r}. Expected ISO code (e.g. 'USD').")
        cons_ccy = cc

    owner_infl: Dict[str, Tuple[Decimal, Optional[frozenset[str]]]] = {}
    if future_inflation_assumptions is not None:
        if not isinstance(future_inflation_assumptions, dict):
            raise ValueError("future_inflation_assumptions must be a mapping of currency -> annual % or {annual_pct, categories}.")
        for k, v in future_inflation_assumptions.items():
            cc = str(k).strip().upper()
            if not cc:
                raise ValueError("future_inflation_assumptions contains a blank currency key.")
            if isinstance(v, dict):
                rate = _parse_strict_pct(v.get("annual_pct"), f"future_inflation_assumptions[{cc}].annual_pct", lo=Decimal("-99.99"), hi=Decimal("1000"))
                raw_cats = v.get("categories")
                cats = frozenset(str(c).strip() for c in raw_cats if str(c).strip()) if isinstance(raw_cats, list) and raw_cats else None
                owner_infl[cc] = (rate, cats)
            else:
                owner_infl[cc] = (_parse_strict_pct(v, f"future_inflation_assumptions[{cc}]", lo=Decimal("-99.99"), hi=Decimal("1000")), None)

    return {
        "shocks_map": _parse_strict_nonneg_money_map(unexpected_expenditure, "unexpected_expenditure"),
        "shock_date": shock_d,
        "inc_override_map": _parse_strict_nonneg_money_map(expected_income_override, "expected_income_override"),
        "inflation_shock_pct": _parse_strict_pct(inflation_shock_pct, "inflation_shock_pct", lo=Decimal("-99.99"), hi=Decimal("1000")) if inflation_shock_pct is not None else None,
        "owner_infl": owner_infl,
        "allowance_reduction_pct": _parse_strict_pct(allowance_reduction_pct, "allowance_reduction_pct", lo=D_ZERO, hi=D_HUNDRED),
        "travel_cost_increase_pct": _parse_strict_pct(travel_cost_increase_pct, "travel_cost_increase_pct", lo=Decimal("-100"), hi=Decimal("1000")),
        "essential_cost_increase_pct": _parse_strict_pct(essential_cost_increase_pct, "essential_cost_increase_pct", lo=Decimal("-100"), hi=Decimal("1000")),
        "consolidation_currency": cons_ccy,
        "fx_transfer_fee_pct": _parse_strict_pct(fx_transfer_fee_pct, "fx_transfer_fee_pct", lo=D_ZERO, hi=Decimal("99.99")),
    }


def _empty_hist_slot() -> Dict[str, Any]:
    return {
        "entries": [],
        "inflows_all": {k: D_ZERO for k in ("regular_allowance", "additional_income", "monetary_gifts", "reimbursements", "loans_received", "internal_transfers", "refunds", "held_funds_received")},
        "reg_allow_by_cyc": defaultdict(lambda: D_ZERO),
        "reg_allow_count_by_cyc": defaultdict(int),
        "cyc_spend": defaultdict(lambda: D_ZERO),
        "acct_bal_by_day": {},  # local_date -> {account_id: balance_after} (<= ~365 days instead of O(N) tuples!)
        "first_tx_before": {},  # account_id -> balance_before on first canonical tx in work_ds
        "held_obs": [],
        "var_total_spend": D_ZERO,
        "var_essential_spend": D_ZERO,
        "var_cat_spend": defaultdict(lambda: D_ZERO),
        "spending_tx_count": 0,
        "country_spend": defaultdict(lambda: D_ZERO),
        "latest_country": None,
        "held_advances": D_ZERO,
        "received_deposits": D_ZERO,
        "deposits_paid_to_others": D_ZERO,
        "receivables_non_deposit": D_ZERO,
        "overdue_payables": [],
        "dated_payables": [],
        "undated_payables": [],
        "overdue_receivables": [],
        "dated_receivables": [],
        "undated_receivables": [],
        "ob_limitations": [],
        "open_ob_ids": set(),
        "closed_ob_ids": set(),
    }


def _scan_forecast_history(
    work_ds: IntelligenceDataset,
    *,
    effective_as_of: date,
    dataset_as_of: date,
    target_ccy_filter: Optional[str],
) -> Tuple[Dict[str, Dict[str, Any]], set[str]]:
    """Single O(N) read-only scan across all currencies collecting inflows, obligations, spend shares, and backtest snapshots."""
    essential_cats = work_ds.essential_categories()
    by_ccy: Dict[str, Dict[str, Any]] = {}
    seen_all_ccys: set[str] = set()

    for e in work_ds.canonical_entries:
        tx = e.tx
        ccy = tx.currency.upper()
        seen_all_ccys.add(ccy)
        # Read-only point-in-time obligation evaluation BEFORE currency skip so cross-currency obligations are never lost
        if tx.obligations:
            for ob in tx.obligations:
                ob_ccy = ob.currency.upper()
                seen_all_ccys.add(ob_ccy)
                if target_ccy_filter and ob_ccy != target_ccy_filter:
                    continue
                oslot = by_ccy.get(ob_ccy)
                if oslot is None:
                    oslot = _empty_hist_slot()
                    by_ccy[ob_ccy] = oslot
                if ob.obligation_type in HELD_FUNDS_OBLIGATION_TYPES:
                    oslot["held_obs"].append((tx.local_date, ob))
                ob_state = evaluate_obligation_state_as_of(
                    ob, effective_as_of, dataset_as_of, snapshot_as_of=work_ds.canonical_snapshot_date
                )
                rem, st, has_lim = ob_state.remaining_amount, ob_state.status, ob_state.has_historical_adjustment_uncertainty
                if has_lim:
                    oslot["ob_limitations"].append(
                        f"Obligation {ob.obligation_id} ({ob.counterparty}, {ob_ccy}) has legacy undated write-off/forfeiture "
                        f"amounts; point-in-time state as of {effective_as_of.isoformat()} reflects dated events only."
                    )
                if ob_state.has_historical_due_date_uncertainty:
                    leg_due = _historical_legacy_due_label(ob_state)
                    oslot["ob_limitations"].append(
                        f"Obligation {ob.obligation_id} ({ob.counterparty}, {ob_ccy}) has recorded due date "
                        f"{leg_due} without a verified agreement/amendment date; "
                        f"treated as historically undated as of {effective_as_of.isoformat()} (not asserted overdue or scheduled)."
                    )
                if st in CLOSED_OBLIGATION_STATUSES or rem <= D_ZERO:
                    oslot["closed_ob_ids"].add(ob.obligation_id)
                    continue
                oslot["open_ob_ids"].add(ob.obligation_id)
                due_d = _parse_iso_opt(ob_state.effective_due_date)
                ob_rec = {
                    "obligation_id": ob.obligation_id,
                    "obligation_type": ob.obligation_type,
                    "counterparty": ob.counterparty,
                    "remaining_amount": rem,
                    "due_date": due_d,
                    "due_status": ob_state.due_status,
                    "status": st,
                }
                if ob.obligation_type in HELD_FUNDS_OBLIGATION_TYPES:
                    oslot["held_advances" if ob.obligation_type == "advance_held" else "received_deposits"] += rem
                elif ob.obligation_type in PAYABLE_OBLIGATION_TYPES:
                    bucket = "undated_payables" if due_d is None else ("overdue_payables" if due_d <= effective_as_of else "dated_payables")
                    oslot[bucket].append(ob_rec)
                elif ob.obligation_type in RECEIVABLE_OBLIGATION_TYPES:
                    oslot["deposits_paid_to_others" if ob.obligation_type == "deposit_recoverable" else "receivables_non_deposit"] += rem
                    bucket = "undated_receivables" if due_d is None else ("overdue_receivables" if due_d <= effective_as_of else "dated_receivables")
                    oslot[bucket].append(ob_rec)

        if target_ccy_filter and ccy != target_ccy_filter:
            continue
        s = by_ccy.get(ccy)
        if s is None:
            s = _empty_hist_slot()
            by_ccy[ccy] = s
        s["entries"].append(e)
        aid = e.account.account_id
        if aid not in s["first_tx_before"]:
            s["first_tx_before"][aid] = tx.balance_before
        day_map = s["acct_bal_by_day"].get(tx.local_date)
        if day_map is None:
            s["acct_bal_by_day"][tx.local_date] = {aid: tx.balance_after}
        else:
            day_map[aid] = tx.balance_after
        tt = tx.transaction_type
        if tx.country:
            s["latest_country"] = tx.country

        # Separated historical inflow accounting (all 8 buckets distinct; avoid per-row q2 on spending txs!)
        inf = s["inflows_all"]
        if tt == "income_regular_allowance":
            amt = tx.verified_total
            inf["regular_allowance"] += amt
            cyc = tx.income_cycle.strip()
            if cyc:
                s["reg_allow_by_cyc"][cyc] += amt
                s["reg_allow_count_by_cyc"][cyc] += 1
        elif tt in ("income_additional_allowance", "income_salary"):
            reimb_part = q2(
                sum(
                    (
                        q2(it.final_price)
                        for it in tx.items
                        if (it.category or "").strip() == "Shared Payments"
                        or (it.component_type or "").strip().lower() == "reimbursement"
                    ),
                    D_ZERO,
                )
            )
            inc_part = max(D_ZERO, q2(tx.verified_total - reimb_part))
            inf["additional_income"] += inc_part
            if reimb_part > D_ZERO:
                inf["reimbursements"] += reimb_part
            eff = work_ds.spending_effect(e)
            if eff.movement_class == "spending" and eff.personal_net_spend > D_ZERO:
                pns = eff.personal_net_spend
                s["spending_tx_count"] += 1
                s["var_total_spend"] += pns
                s["var_cat_spend"]["Financial Charges"] += pns
        elif tt == "income_reversal":
            inf["additional_income"] -= tx.verified_total
        elif tt == "cashback_reward":
            inf["additional_income"] += tx.verified_total
        elif tt == "gift_monetary_received":
            inf["monetary_gifts"] += tx.verified_total
        elif tt in ("shared_payment_reimbursement", "loan_repayment_received", "deposit_returned"):
            inf["reimbursements"] += tx.verified_total
        elif tt == "loan_borrowed":
            inf["loans_received"] += tx.verified_total
        elif tt in TRANSFER_TRANSACTION_TYPES:
            if tx.flow_direction == "incoming":
                inf["internal_transfers"] += tx.verified_total
            else:
                eff = work_ds.spending_effect(e)
                if eff.movement_class == "spending" and eff.personal_net_spend > D_ZERO:
                    pns = eff.personal_net_spend
                    s["spending_tx_count"] += 1
                    cyc = tx.income_cycle.strip()
                    if cyc:
                        s["cyc_spend"][cyc] += pns
                    if tx.country:
                        s["country_spend"][tx.country] += pns
                    s["var_total_spend"] += pns
                    s["var_cat_spend"]["Financial Charges"] += pns
        elif tt == "money_in_transit_received":
            inf["internal_transfers"] += tx.verified_total
        elif tt == "money_in_transit_sent":
            pass
        elif tt in REFUND_TRANSACTION_TYPES:
            inf["refunds"] += tx.verified_total
        elif tt in ("shared_payment_advance_received", "deposit_received"):
            inf["held_funds_received"] += tx.verified_total
        else:
            eff = work_ds.spending_effect(e)
            if eff.movement_class == "spending" and eff.personal_net_spend > D_ZERO:
                pns = eff.personal_net_spend
                s["spending_tx_count"] += 1
                cyc = tx.income_cycle.strip()
                if cyc:
                    s["cyc_spend"][cyc] += pns
                if tx.country:
                    s["country_spend"][tx.country] += pns
                if tt not in ("subscription_individual", "subscription_shared") and tx.primary_category != "Subscriptions":
                    s["var_total_spend"] += pns
                    s["var_cat_spend"][tx.primary_category] += pns
                    if eff.is_essential or tx.primary_category in essential_cats:
                        s["var_essential_spend"] += pns

    # Normalize country keys once per currency (outside O(N) loop)
    for s in by_ccy.values():
        if s["latest_country"]:
            s["latest_country"] = s["latest_country"].strip() or None
        if s["country_spend"]:
            norm_cs: Dict[str, Decimal] = defaultdict(lambda: D_ZERO)
            for k, v in s["country_spend"].items():
                ks = k.strip()
                if ks:
                    norm_cs[ks] += v
            s["country_spend"] = norm_cs
    return by_ccy, seen_all_ccys


def _evaluate_active_goals(
    goals_cfg: Sequence[Any],
    *,
    ccy: str,
    effective_as_of: date,
    infl_valid: Optional[Dict[str, Any]],
    snapshot_as_of: Optional[date] = None,
) -> Tuple[List[Dict[str, Any]], Decimal, Decimal]:
    """Evaluate active/paused savings goals strictly as of `effective_as_of` (+ Feature 4 repricing)."""
    repricing_by_gid: Dict[str, Dict[str, Any]] = {}
    for gi in ((infl_valid or {}).get("goal_repricing_impacts") or ()):
        if isinstance(gi, dict) and gi.get("goal_id") and str(gi.get("currency") or "").strip().upper() == ccy:
            repricing_by_gid.setdefault(str(gi["goal_id"]), gi)
    active: List[Dict[str, Any]] = []
    seen_gids: set[str] = set()
    tot_earm = tot_plan = D_ZERO
    snap_d = snapshot_as_of or effective_as_of
    for idx_g, g in enumerate(goals_cfg):
        if not isinstance(g, dict) or _norm_ccy(g.get("currency")) != ccy:
            continue
        st, skip_reason, issue = resolve_savings_goal_as_of(g, idx=idx_g, eff_as_of=effective_as_of, snapshot_as_of=snap_d)
        if skip_reason is not None or issue is not None or st is None:
            continue
        if st.goal_id in seen_gids:
            continue
        seen_gids.add(st.goal_id)
        if not st.earmark_active:
            continue

        tgt_g, alloc_g, rem_g = st.target_amount, st.allocated_amount, st.remaining_amount
        tot_earm += alloc_g
        plan_g = D_ZERO if st.lifecycle_status == "paused" else (st.planned_cycle_contribution or D_ZERO)
        plan_g = D_ZERO if (rem_g == D_ZERO and not st.allow_overfunding) else (min(plan_g, rem_g) if not st.allow_exceed_remaining else plan_g)
        tot_plan += plan_g
        gid, prio = st.goal_id, st.priority
        ri = repricing_by_gid.get(gid)
        active.append({
            "goal_id": gid, "name": st.name, "priority": prio,
            "approved_target": tgt_g, "existing_allocation": alloc_g, "remaining_target": rem_g,
            "planned_cycle_contribution": plan_g,
            "repricing_scenario": {
                "revised_target": ri.get("revised_target"), "price_difference": ri.get("price_difference"),
                "cycles_needed_original": ri.get("cycles_needed_original"), "cycles_needed_revised": ri.get("cycles_needed_revised"),
                "contribution_required_to_maintain_timeline": ri.get("contribution_required_to_maintain_timeline"),
                "requires_owner_approval_to_update_target": True,
            } if ri is not None else None,
        })
    active.sort(key=lambda x: (x["priority"], x["name"], x["goal_id"]))
    return active, q2(tot_earm), q2(tot_plan)


def _build_cycle_windows(
    *,
    cyc_ctx: Optional[Dict[str, Any]],
    prior_full: Sequence[Dict[str, Any]],
    cfg: Dict[str, Any],
    effective_as_of: date,
    cycle_days: int,
    horizon_cycles: int,
    horizon_days: Optional[int],
) -> Tuple[date, date, List[Dict[str, Any]], List[Dict[str, Any]]]:
    """Build dated forecast windows starting from the remaining portion of the active income cycle."""
    first_fc = effective_as_of + ONE_DAY if effective_as_of < date.max else date.max
    cap_end: Optional[date] = None
    if horizon_days is not None:
        max_add = (date.max - effective_as_of).days
        cap_end = effective_as_of + timedelta(days=min(horizon_days, max_add))
    windows: List[Dict[str, Any]] = []
    future_cycles: List[Dict[str, Any]] = []
    next_start = first_fc

    if cyc_ctx is not None:
        dctx: ForecastDateContext = cyc_ctx["date_ctx"]
        if dctx.remaining_days > 0 and dctx.first_forecast_date is not None:
            windows.append({
                "cycle_index": 1, "label": f"{cyc_ctx['active_name']} (Remaining)",
                "start_date": dctx.first_forecast_date, "end_date": dctx.forecast_end_date,
                "is_current_cycle_remainder": True, "boundary_is_confirmed": cyc_ctx["boundary_is_confirmed"],
                "boundary_status": cyc_ctx["boundary_status"],
            })
            next_start = dctx.forecast_end_date + ONE_DAY if dctx.forecast_end_date < date.max else date.max

    future_cfg = sorted(
        [
            (s_d, e_d, str(item.get("income_cycle") or f"Cycle {s_d.isoformat()}"))
            for item in _cfg_seq(cfg, "income_cycles")
            if isinstance(item, dict)
            and ((_parse_iso_opt(item.get("confirmed_on") or item.get("added_date")) or effective_as_of) <= effective_as_of)
            for s_d, e_d in [(_parse_iso_opt(item.get("start_date")), _parse_iso_opt(item.get("end_date")))]
            if s_d is not None and e_d is not None and e_d >= s_d and s_d >= next_start
        ],
        key=lambda x: x[0],
    )
    cfg_i = 0
    next_idx = len(windows) + 1
    k = 0
    # When horizon_days is explicit, generate enough cycles to cover cap_end completely (never leave gaps!)
    max_iters = (_MAX_FORECAST_DAYS + 1) if cap_end is not None else horizon_cycles
    while k < max_iters:
        if cap_end is not None and next_start > cap_end:
            break
        k += 1
        while cfg_i < len(future_cfg) and future_cfg[cfg_i][0] < next_start:
            cfg_i += 1
        if cfg_i < len(future_cfg) and future_cfg[cfg_i][0] == next_start:
            fs, fe, flbl = future_cfg[cfg_i]
            cfg_i += 1
            w = {"cycle_index": next_idx, "label": flbl, "start_date": fs, "end_date": fe, "is_current_cycle_remainder": False, "boundary_is_confirmed": True, "boundary_status": "owner_confirmed_cycle_config"}
        else:
            fs = next_start
            fe = fs + timedelta(days=cycle_days - 1) if fs <= date.max - timedelta(days=cycle_days - 1) else date.max
            w = {"cycle_index": next_idx, "label": f"Projected Cycle +{k}", "start_date": fs, "end_date": fe, "is_current_cycle_remainder": False, "boundary_is_confirmed": False, "boundary_status": "estimated_from_history" if prior_full else "estimated_default_30d"}
        windows.append(w)
        future_cycles.append(w)
        next_idx += 1
        if fe == date.max:
            break
        next_start = fe + ONE_DAY

    if cap_end is not None:
        windows = [dict(w, end_date=min(w["end_date"], cap_end)) for w in windows if w["start_date"] <= cap_end]
        future_cycles = [w for w in windows if not w["is_current_cycle_remainder"]]
        return first_fc, cap_end, windows, future_cycles
    return first_fc, (windows[-1]["end_date"] if windows else first_fc), windows, future_cycles


def _build_confirmed_location_map(
    *,
    cfg: Dict[str, Any],
    future_location_schedule: Optional[Sequence[Dict[str, Any]]],
    travel_patterns: Dict[str, Dict[str, Any]],
    ccy: str,
    first_forecast_date: date,
    horizon_end_date: date,
    effective_as_of: date,
    scenario_country: Optional[str],
    warnings: List[str],
    single_currency: bool = True,
) -> Tuple[Dict[date, Tuple[Decimal, str, str]], List[Dict[str, Any]]]:
    """Map future dates to verified Feature 7 country daily rates ONLY for owner-confirmed locations or explicit scenario."""
    day_rates: Dict[date, Tuple[Decimal, str, str]] = {}
    applied: List[Dict[str, Any]] = []
    pat_by_lo = {k.strip().lower(): (k, v) for k, v in travel_patterns.items()}
    _unconfirmed_loc_statuses = frozenset({"unconfirmed", "tentative", "draft", "transit", "planned_unconfirmed"})
    _cancelled_loc_statuses = frozenset({"cancelled", "canceled"})

    def _lookup(ctry_raw: str, override_daily: Any = None) -> Tuple[Optional[Decimal], str, str]:
        if override_daily not in (None, "") and not isinstance(override_daily, bool):
            try:
                ov = q2(override_daily)
                if ov >= D_ZERO:
                    return ov, "owner_confirmed_location_daily_override", ctry_raw
            except Exception:
                pass
        hit = pat_by_lo.get(ctry_raw.strip().lower())
        if hit is None:
            return None, "no_verified_country_pattern", ctry_raw
        canon_c, ccy_map = hit
        c_pat = ccy_map.get(ccy) if isinstance(ccy_map, dict) else None
        if not isinstance(c_pat, dict):
            return None, f"no_{ccy}_pattern_for_{canon_c}", canon_c
        ver_d, rel = c_pat.get("verified_daily_living_cost"), str(c_pat.get("pattern_reliability") or "")
        if ver_d is not None and rel in ("verified_confirmed_stay", "partial_confirmed_stay_coverage"):
            return q2(ver_d), f"feature7_{rel}", canon_c
        return None, f"unverified_pattern_{rel or 'active_days_only'}", canon_c

    def _fill(win_s: date, win_e: date, rate: Decimal, cname: str, src: str, confirmed: bool) -> None:
        d_cur = win_s
        while d_cur <= win_e:
            day_rates[d_cur] = (rate, cname, src)
            if d_cur == date.max:
                break
            d_cur += ONE_DAY
        applied.append({"country": cname, "start_date": win_s.isoformat(), "end_date": win_e.isoformat(), "daily_rate": money_str(rate), "source": src, "is_confirmed": confirmed})

    if scenario_country and scenario_country.strip():
        rate, src, cname = _lookup(scenario_country.strip())
        if rate is not None:
            _fill(first_forecast_date, horizon_end_date, rate, cname, f"explicit_scenario_country:{cname}:{src}", False)
        else:
            warnings.append(f"Scenario country '{scenario_country}' has no verified {ccy} daily living cost pattern in Feature 7 ({src}); retained baseline daily rate.")
        return day_rates, applied

    caller_sched = future_location_schedule if isinstance(future_location_schedule, (list, tuple)) else ()
    # Lowest-to-highest precedence so explicit caller `future_location_schedule` wins on overlapping dates
    for src_list in (_cfg_seq(cfg, "travel_trips"), _cfg_seq(cfg, "future_locations"), caller_sched):
        for item in src_list:
            if not isinstance(item, dict):
                continue
            loc_st = str(item.get("status") or "").strip().lower()
            if (
                item.get("confirmed") is False
                or loc_st in _unconfirmed_loc_statuses
                or is_transit_status(item.get("status"))
                or is_transit_status(item.get("trip_type"))
                or is_transit_status(item.get("period_type"))
            ):
                continue
            canc_d = _parse_iso_opt(item.get("cancelled_on") or item.get("canceled_on"))
            if canc_d is not None:
                if canc_d <= effective_as_of:
                    continue
            elif loc_st in _cancelled_loc_statuses:
                continue
            conf_d = _parse_iso_opt(item.get("confirmed_on") or item.get("added_date") or item.get("recorded_at"))
            if conf_d is not None and conf_d > effective_as_of:
                continue
            item_ccy = str(item.get("currency") or "").strip().upper()
            if item_ccy and item_ccy != ccy:
                continue
            ctry_s = str(item.get("country") or "").strip()
            if not ctry_s or is_transit_country_label(ctry_s):
                continue
            s_d = _parse_iso_opt(item.get("start_date") or item.get("from"))
            raw_end = item.get("end_date") if item.get("end_date") not in (None, "") else item.get("until")
            if raw_end not in (None, ""):
                e_d = _parse_iso_opt(raw_end)
                if e_d is None:
                    warnings.append(f"Ignored future location '{ctry_s or 'unknown'}' with invalid end_date {raw_end!r}.")
                    continue
            else:
                e_d = horizon_end_date
            if not ctry_s or s_d is None or e_d < s_d:
                continue
            win_s, win_e = max(first_forecast_date, s_d), min(horizon_end_date, e_d)
            if win_e < win_s:
                continue
            raw_ov = item.get("daily_budget_override") if item.get("daily_budget_override") not in (None, "") else item.get("expected_daily_spend")
            eff_ov: Any = None
            if isinstance(raw_ov, dict):
                eff_ov = next((v for k, v in raw_ov.items() if str(k).strip().upper() == ccy), None)
            elif raw_ov not in (None, ""):
                if item_ccy == ccy or single_currency:
                    eff_ov = raw_ov
                else:
                    warnings.append(f"Ignored currency-ambiguous daily_budget_override for '{ctry_s}' in multi-currency forecast; specify 'currency' or a per-currency map.")
            rate, src, cname = _lookup(ctry_s, eff_ov)
            if rate is not None:
                _fill(win_s, win_e, rate, cname, f"confirmed_future_location:{cname}:{src}", True)
            else:
                warnings.append(f"Confirmed future location {cname} ({win_s.isoformat()}..{win_e.isoformat()}) lacks a verified {ccy} daily pattern ({src}); baseline variable rate kept.")
    return day_rates, applied


def _resolve_regular_allowance(
    *,
    ccy: str,
    prior_full_cycles: Sequence[Dict[str, Any]],
    active_cycle_name: Optional[str],
    reg_allow_by_cyc: Dict[str, Decimal],
    reg_allow_count_by_cyc: Dict[str, int],
    inc_override_map: Dict[str, Decimal],
    cfg: Dict[str, Any],
    effective_as_of: date,
    ccy_entries: Sequence[TxEntry],
    future_cycles: Sequence[Dict[str, Any]],
    first_forecast_date: date,
    horizon_end_date: date,
) -> Dict[str, Any]:
    """Resolve regular allowance events strictly from completed cycles or owner schedules/overrides."""
    from .spending import _is_schedule_completed_as_of

    multi_cycles = sum(1 for c in prior_full_cycles if reg_allow_count_by_cyc.get(c["income_cycle"], 0) > 1)
    active_reg = q2(reg_allow_by_cyc.get(active_cycle_name or "", D_ZERO))
    inc_events: List[CashFlowEvent] = []

    cfg_inc_scheds = [
        sc for sc in _cfg_seq(cfg, "income_schedules")
        if isinstance(sc, dict) and _norm_ccy(sc.get("currency")) == ccy
        and not _is_schedule_completed_as_of(sc, effective_as_of)
    ]
    if ccy not in inc_override_map and cfg_inc_scheds:
        needed = {str(t) for sc in cfg_inc_scheds for t in (sc.get("posted_transaction_ids") or sc.get("transaction_ids") or ())}
        tx_by_id = {e.tx.transaction_id: e for e in ccy_entries if e.tx.transaction_id in needed} if needed else {}
        specs: List[ScheduleSpec] = []
        posted: List[PostedScheduleTransaction] = []
        for idx, sc in enumerate(cfg_inc_scheds):
            conf_d = _parse_iso_opt(sc.get("confirmed_on") or sc.get("added_date"))
            if conf_d is not None and conf_d > effective_as_of:
                continue
            rc, cad = parse_recur_config_dict(sc.get("recurrence") or sc)
            if rc is None or sc.get("amount") in (None, ""):
                continue
            try:
                amt = q2(sc["amount"])
            except Exception:
                continue
            if amt <= D_ZERO:
                continue
            sid = str(sc.get("schedule_id") or f"inc:{ccy}:{idx + 1}").strip()
            for tid in sc.get("posted_transaction_ids") or sc.get("transaction_ids") or ():
                if str(tid) in tx_by_id:
                    ent = tx_by_id[str(tid)]
                    posted.append(PostedScheduleTransaction(sid, ent.tx.local_date, ent.tx.transaction_id, q2(ent.tx.verified_total)))
            specs.append(ScheduleSpec(sid, str(sc.get("name") or "Regular Allowance"), ccy, amt, rc, cad or rc.frequency, bool(sc.get("exact_date", False)), DEFAULT_POSTED_LOOKBACK_DAYS, category="Income", source="owner_confirmed_income_schedule"))
        if specs:
            occs, _ = build_future_schedule_occurrences(specs, window_start=first_forecast_date, window_end=horizon_end_date, posted_by_schedule_id=index_posted_schedule_transactions(posted))
            for o in occs:
                inc_events.append(CashFlowEvent(o.occurrence_date, o.amount, ccy, "regular_allowance", o.schedule_name, "owner_confirmed_income_schedule", is_confirmed=True, schedule_id=o.schedule_id, category="Income"))
            return {
                "events": inc_events, "expected_per_cycle": q2(sum((s.amount for s in specs), D_ZERO)),
                "income_known": True, "income_confirmed": True, "income_source": "owner_confirmed_income_schedule",
                "allowance_change_detected": False, "previous_allowance_level": None,
                "partial_current_cycle_allowance": False, "missing_current_cycle_allowance": False,
                "active_cycle_regular_allowance_received": active_reg, "multi_allowance_cycles": multi_cycles,
                "income_stability_status": "regular",
                "allowance_variability_ratio": None,
                "zero_allowance_completed_cycles": [],
            }

    prior_reg_vals = [q2(reg_allow_by_cyc[c["income_cycle"]]) for c in prior_full_cycles if reg_allow_by_cyc.get(c["income_cycle"], D_ZERO) > D_ZERO]
    zero_allow_cycles = [c["income_cycle"] for c in prior_full_cycles if reg_allow_by_cyc.get(c["income_cycle"], D_ZERO) == D_ZERO]
    change_detected, prev_level = False, None
    cfg_allow_val = _parse_expected_regular_allowance(cfg, ccy, effective_as_of)

    # Scenario 102: Detect irregular or stopped allowance from completed-cycle variance & zero-allowance cycles
    variability_ratio: Optional[Decimal] = None
    if len(prior_reg_vals) >= 2:
        med_all_p = median_decimal(prior_reg_vals) or D_ZERO
        if med_all_p > D_ZERO:
            variability_ratio = ((max(prior_reg_vals) - min(prior_reg_vals)) / med_all_p).quantize(_D_Q4, rounding=ROUND_HALF_UP)

    tail_zero_cycles = 0
    for c_rev in reversed(prior_full_cycles):
        if reg_allow_by_cyc.get(c_rev["income_cycle"], D_ZERO) == D_ZERO:
            tail_zero_cycles += 1
        else:
            break

    if ccy in inc_override_map:
        exp_amt, inc_known, inc_conf, inc_src = inc_override_map[ccy], True, True, "caller_override"
        income_stability_status = "stopped" if exp_amt == D_ZERO else "regular"
    elif cfg_allow_val is not None:
        exp_amt, inc_known, inc_conf, inc_src = cfg_allow_val, True, True, "owner_configured_expected_allowance"
        income_stability_status = "stopped" if exp_amt == D_ZERO else "regular"
    elif prior_reg_vals:
        exp_amt = q2(median_decimal(prior_reg_vals) or D_ZERO)
        inc_known, inc_conf, inc_src = True, False, f"median_of_{len(prior_reg_vals)}_completed_regular_allowance_cycles"
        if len(prior_reg_vals) >= 3:
            tail, head_med = prior_reg_vals[-2:], q2(median_decimal(prior_reg_vals[:-2]) or D_ZERO)
            tail_med = q2(median_decimal(tail) or D_ZERO)
            if tail_med > D_ZERO and head_med > D_ZERO and abs(tail[1] - tail[0]) <= q2(tail_med * Decimal("0.05")) and abs(tail_med - head_med) > q2(head_med * Decimal("0.05")):
                exp_amt, change_detected, prev_level = tail_med, True, head_med
                inc_src = f"recent_allowance_level_change_from_{money_str(head_med)}_to_{money_str(tail_med)}"
        if tail_zero_cycles >= 2 or (tail_zero_cycles >= 1 and active_cycle_name and active_reg == D_ZERO):
            income_stability_status = "stopped"
            inc_src = f"allowance_stopped_after_{len(prior_reg_vals)}_prior_cycles_{tail_zero_cycles}_zero_tail"
        elif zero_allow_cycles or (variability_ratio is not None and variability_ratio > Decimal("0.25") and not change_detected):
            income_stability_status = "irregular"
        else:
            income_stability_status = "regular"
    else:
        exp_amt, inc_known, inc_conf, inc_src = None, False, False, "unknown_no_verified_regular_allowance_history"
        income_stability_status = "stopped" if zero_allow_cycles else "unknown"

    if exp_amt is not None and exp_amt > D_ZERO:
        for w in future_cycles:
            if first_forecast_date <= w["start_date"] <= horizon_end_date:
                inc_events.append(CashFlowEvent(w["start_date"], exp_amt, ccy, "regular_allowance", f"Expected Regular Allowance ({w['label']})", inc_src, is_confirmed=inc_conf, category="Income"))

    has_exp = exp_amt is not None and exp_amt > D_ZERO
    return {
        "events": inc_events, "expected_per_cycle": exp_amt, "income_known": inc_known, "income_confirmed": inc_conf,
        "income_source": inc_src, "allowance_change_detected": change_detected, "previous_allowance_level": prev_level,
        "partial_current_cycle_allowance": bool(has_exp and D_ZERO < active_reg < q2(exp_amt * Decimal("0.95"))),
        "missing_current_cycle_allowance": bool(has_exp and active_cycle_name and active_reg == D_ZERO and bool(prior_reg_vals)),
        "active_cycle_regular_allowance_received": active_reg, "multi_allowance_cycles": multi_cycles,
        "income_stability_status": income_stability_status,
        "allowance_variability_ratio": str(variability_ratio) if variability_ratio is not None else None,
        "zero_allowance_completed_cycles": zero_allow_cycles,
    }


def _is_irregular_date_posted(
    target_d: date,
    parsed_dates: Sequence[date],
    posted_dates: Sequence[date],
    exact_d: bool,
    lb_d: int,
) -> bool:
    """Check early-pay lookback for an irregular confirmed schedule date clamped after any prior date."""
    if not posted_dates:
        return False
    prev_floor = date.min
    for d in parsed_dates:
        if d < target_d:
            prev_floor = (d + ONE_DAY) if d < date.max else date.max
        else:
            break
    lb_td = timedelta(days=lb_d)
    match_start = target_d if (exact_d or lb_d <= 0) else max(prev_floor, target_d - lb_td if target_d > date.min + lb_td else date.min)
    return any(match_start <= pd <= target_d for pd in posted_dates)


def _collect_commitment_events(
    *,
    ccy: str,
    commitments_cfg: Sequence[Any],
    effective_as_of: date,
    first_forecast_date: date,
    horizon_end_date: date,
    tx_by_id: Dict[str, TxEntry],
    schedules_by_id: Dict[str, ScheduleSpec],
    sid_by_skey: Dict[str, str],
    posted_by_sid: Dict[str, List[PostedScheduleTransaction]],
    irreg_meta_by_sid: Dict[str, Tuple[List[date], List[date], bool, int]],
    open_ob_ids: set[str],
    closed_ob_ids: set[str],
    essential_cats: frozenset[str],
) -> Tuple[List[CashFlowEvent], List[CashFlowEvent], List[Tuple[str, date]], List[Dict[str, Any]], List[Dict[str, str]]]:
    """Collect deduplicated owner-confirmed future commitments and explicitly dated reimbursements."""
    from .spending import _is_schedule_completed_as_of

    cm_events: List[CashFlowEvent] = []
    reimb_events: List[CashFlowEvent] = []
    confirmed_sched_dates: List[Tuple[str, date]] = []
    unscheduled_reimbs: List[Dict[str, Any]] = []
    skipped_cm: List[Dict[str, str]] = []
    seen_cm_ids: set[str] = set()
    seen_cm_fps: set[Tuple[str, date, str, Decimal]] = set()

    for idx, cm in enumerate(commitments_cfg):
        if not isinstance(cm, dict) or _norm_ccy(cm.get("currency")) != ccy or isinstance(cm.get("recurrence"), dict):
            continue
        conf_d = _parse_iso_opt(cm.get("confirmed_on") or cm.get("added_date"))
        exp_d = _parse_iso_opt(cm.get("expected_date"))
        if (conf_d is not None and conf_d > effective_as_of) or exp_d is None or not (first_forecast_date <= exp_d <= horizon_end_date):
            continue
        cm_name = str(cm.get("name") or "Commitment").strip() or "Commitment"
        cm_id = str(cm.get("commitment_id") or "").strip() or None
        paid_tid = str(cm.get("paid_transaction_id") or cm.get("transaction_id") or "").strip()
        linked_ob = str(cm.get("obligation_id") or "").strip() or None
        if _is_schedule_completed_as_of(cm, effective_as_of):
            skipped_cm.append({"name": cm_name, "expected_date": exp_d.isoformat(), "reason": f"status_{str(cm.get('status') or 'completed').lower()}"})
            continue
        if paid_tid and paid_tid in tx_by_id:
            skipped_cm.append({"name": cm_name, "expected_date": exp_d.isoformat(), "reason": f"already_paid_transaction_{paid_tid}"})
            continue
        if linked_ob and linked_ob in open_ob_ids:
            skipped_cm.append({"name": cm_name, "expected_date": exp_d.isoformat(), "reason": f"already_tracked_obligation_{linked_ob}"})
            continue
        if linked_ob and linked_ob in closed_ob_ids:
            skipped_cm.append({"name": cm_name, "expected_date": exp_d.isoformat(), "reason": f"already_settled_obligation_{linked_ob}"})
            continue

        raw_gross, pers_amt = _safe_opt_money(cm.get("amount")), _safe_personal_amount(cm)
        reimb_amt = _safe_opt_money(cm.get("reimbursable_amount") or cm.get("friend_share")) or D_ZERO
        if raw_gross is not None:
            cash_out = raw_gross
            reimb_amt = min(cash_out, max(D_ZERO, reimb_amt)) if cash_out > D_ZERO else D_ZERO
            eff_pers = min(cash_out, max(D_ZERO, pers_amt)) if pers_amt is not None else max(D_ZERO, q2(cash_out - reimb_amt))
            if reimb_amt == D_ZERO and eff_pers < cash_out:
                reimb_amt = q2(cash_out - eff_pers)
        elif pers_amt is not None:
            cash_out = eff_pers = pers_amt
            reimb_amt = D_ZERO
        else:
            continue
        if cash_out <= D_ZERO:
            continue

        linked_sid = str(cm.get("schedule_id") or "").strip() or None
        if linked_sid is None and cm.get("service_key"):
            skey_c = normalize_key(cm.get("service_key"))
            linked_sid = sid_by_skey.get(skey_c) or f"sub:{ccy}:{skey_c}"
        if linked_sid and linked_sid in irreg_meta_by_sid:
            if _is_irregular_date_posted(exp_d, *irreg_meta_by_sid[linked_sid]):
                skipped_cm.append({"name": cm_name, "expected_date": exp_d.isoformat(), "reason": f"schedule_already_posted_{linked_sid}"})
                continue
        elif linked_sid and linked_sid in posted_by_sid:
            sobj = schedules_by_id.get(linked_sid) or ScheduleSpec(linked_sid, cm_name, ccy, cash_out, exp_d, "one_time", False, DEFAULT_POSTED_LOOKBACK_DAYS)
            if is_schedule_occurrence_posted(sobj, exp_d, posted_by_sid[linked_sid]):
                skipped_cm.append({"name": cm_name, "expected_date": exp_d.isoformat(), "reason": f"schedule_already_posted_{linked_sid}"})
                continue
        fp = (ccy, exp_d, normalize_key(cm_name), cash_out)
        if (cm_id and cm_id in seen_cm_ids) or fp in seen_cm_fps:
            skipped_cm.append({"name": cm_name, "expected_date": exp_d.isoformat(), "reason": "duplicate_commitment"})
            continue
        if cm_id:
            seen_cm_ids.add(cm_id)
        seen_cm_fps.add(fp)
        if linked_sid:
            confirmed_sched_dates.append((linked_sid, exp_d))

        cat = str(cm.get("category") or "Other").strip() or "Other"
        is_ess = cat in essential_cats or cm.get("essential") is True
        cls_name = "travel_expenditure" if (cat == "Travel" or bool(cm.get("trip_id"))) else ("essential_commitment" if is_ess else "planned_purchase")
        cm_events.append(CashFlowEvent(exp_d, -cash_out, ccy, cls_name, cm_name, "owner_confirmed_future_commitment", is_confirmed=True, is_essential=is_ess, schedule_id=linked_sid, reference_id=cm_id or f"cm_{ccy.lower()}_{idx + 1}", category=cat, personal_amount=eff_pers))
        if reimb_amt > D_ZERO:
            r_date = _parse_iso_opt(cm.get("expected_reimbursement_date") or cm.get("reimbursement_due_date"))
            if r_date is not None and first_forecast_date <= r_date <= horizon_end_date:
                reimb_events.append(CashFlowEvent(r_date, reimb_amt, ccy, "expected_reimbursement", f"Expected Reimbursement ({cm_name})", "shared_commitment_reimbursement_date", is_confirmed=bool(cm.get("reimbursement_confirmed", False)), reference_id=cm_id))
            elif r_date is None:
                unscheduled_reimbs.append({"name": cm_name, "expected_purchase_date": exp_d.isoformat(), "gross_cash_outflow": money_str(cash_out), "personal_expenditure": money_str(eff_pers), "reimbursable_amount": money_str(reimb_amt), "note": "Reimbursement date unknown; full gross outflow applied on purchase date without inventing a repayment date."})
    return cm_events, reimb_events, confirmed_sched_dates, unscheduled_reimbs, skipped_cm


def _collect_additional_income_and_obligation_events(
    *,
    ccy: str,
    cfg: Dict[str, Any],
    hist_state: Dict[str, Any],
    tx_by_id: Dict[str, TxEntry],
    effective_as_of: date,
    first_forecast_date: date,
    horizon_end_date: date,
) -> List[CashFlowEvent]:
    """Collect confirmed additional income plus overdue/dated payables and dated receivables (excluding held funds)."""
    from .spending import _is_schedule_completed_as_of

    out: List[CashFlowEvent] = []
    extra_incomes = (*_cfg_seq(cfg, "confirmed_additional_income"), *_cfg_seq(cfg, "future_income"))
    for idx, fi in enumerate(extra_incomes):
        if not isinstance(fi, dict) or _norm_ccy(fi.get("currency")) != ccy or _is_schedule_completed_as_of(fi, effective_as_of):
            continue
        conf_d = _parse_iso_opt(fi.get("confirmed_on") or fi.get("added_date"))
        pid = str(fi.get("received_transaction_id") or fi.get("paid_transaction_id") or fi.get("transaction_id") or "").strip()
        exp_d, amt = _parse_iso_opt(fi.get("expected_date") or fi.get("date")), _safe_opt_money(fi.get("amount"))
        if (conf_d is not None and conf_d > effective_as_of) or (pid and pid in tx_by_id) or exp_d is None or amt is None or amt <= D_ZERO or not (first_forecast_date <= exp_d <= horizon_end_date):
            continue
        out.append(CashFlowEvent(exp_d, amt, ccy, "confirmed_additional_income", str(fi.get("name") or f"Confirmed Additional Income {idx + 1}"), "owner_confirmed_additional_income", is_confirmed=bool(fi.get("confirmed", True)), category="Income"))

    confirmed_receipt_ids = {str(x).strip() for x in _cfg_seq(cfg, "confirmed_receipts") if str(x).strip()}
    for ob in hist_state["overdue_payables"]:
        out.append(CashFlowEvent(first_forecast_date, -ob["remaining_amount"], ccy, "overdue_payable_immediate", f"Overdue Payable — {ob['counterparty']} (due {ob['due_date'].isoformat()})", f"overdue_obligation:{ob['obligation_type']}", is_confirmed=True, is_essential=True, reference_id=ob["obligation_id"]))
    for ob in hist_state["dated_payables"]:
        if first_forecast_date <= ob["due_date"] <= horizon_end_date:
            out.append(CashFlowEvent(ob["due_date"], -ob["remaining_amount"], ccy, "obligation_payable", f"Payable — {ob['counterparty']}", f"dated_obligation:{ob['obligation_type']}", is_confirmed=True, is_essential=True, reference_id=ob["obligation_id"]))
    for ob in hist_state["dated_receivables"]:
        if first_forecast_date <= ob["due_date"] <= horizon_end_date:
            is_dep = ob["obligation_type"] == "deposit_recoverable"
            out.append(CashFlowEvent(ob["due_date"], ob["remaining_amount"], ccy, "refundable_deposit_return" if is_dep else "expected_reimbursement", f"{'Deposit Return' if is_dep else 'Expected Receipt'} — {ob['counterparty']}", f"dated_obligation:{ob['obligation_type']}", is_confirmed=(ob["obligation_id"] in confirmed_receipt_ids), reference_id=ob["obligation_id"]))
    return out


def _collect_forecast_events_for_currency(
    *,
    ccy: str,
    effective_as_of: date,
    first_forecast_date: date,
    horizon_end_date: date,
    ccy_entries: Sequence[TxEntry],
    subs_ccy_block: Dict[str, Any],
    hist_state: Dict[str, Any],
    cfg: Dict[str, Any],
    essential_cats: frozenset[str],
) -> Dict[str, Any]:
    """Expand recurring schedules, subscriptions, irregular schedules, commitments, and obligations ONCE per currency."""
    from .spending import _build_cadence_recur_config, _build_recurring_schedules_for_currency, _is_schedule_completed_as_of

    commitments_cfg = list(_cfg_seq(cfg, "future_commitments"))
    raw_configured = [
        *_cfg_seq(cfg, "recurring_schedules"),
        *(cm for cm in commitments_cfg if isinstance(cm, dict) and isinstance(cm.get("recurrence"), dict)),
    ]
    configured_schedules: List[Dict[str, Any]] = []
    completed_cfg_keys: set[str] = set()
    for sc in raw_configured:
        if not isinstance(sc, dict):
            continue
        conf_d = _parse_iso_opt(sc.get("confirmed_on") or sc.get("added_date"))
        if conf_d is not None and conf_d > effective_as_of:
            continue
        if _is_schedule_completed_as_of(sc, effective_as_of):
            if _norm_ccy(sc.get("currency")) == ccy:
                for fld in ("service_key", "subscription_id", "schedule_id", "name", "service"):
                    nk = normalize_key(sc.get(fld))
                    if nk:
                        completed_cfg_keys.add(nk)
            continue
        # Validate positive amount & schedule rule before suppressing canonical subscriptions or expanding
        g_chk, p_chk = _safe_opt_money(sc.get("amount")), _safe_personal_amount(sc)
        raw_p_chk = _safe_opt_money(sc.get("personal_amount"))
        if g_chk is not None and g_chk < D_ZERO and not (raw_p_chk is not None and raw_p_chk > D_ZERO):
            continue
        eff_chk = g_chk if (g_chk is not None and g_chk > D_ZERO) else p_chk
        if eff_chk is None or eff_chk <= D_ZERO:
            continue
        has_recur = parse_recur_config_dict(sc.get("recurrence") or sc)[0] is not None
        raw_ir_chk = sc.get("irregular_dates") or sc.get("confirmed_dates")
        has_irreg = isinstance(raw_ir_chk, (list, tuple)) and any(_parse_iso_opt(x) is not None for x in raw_ir_chk)
        if not (has_recur or has_irreg):
            continue
        configured_schedules.append(sc)

    raw_subs = list(subs_ccy_block.get("subscriptions") or ())
    proj_non_subs = [r for r in (subs_ccy_block.get("recurring_non_subscriptions") or ()) if r.get("project_in_forecast")]
    essential_sub_keys = {normalize_key(sc.get("service_key") or sc.get("service") or sc.get("name")) for sc in _cfg_seq(cfg, "subscriptions") if isinstance(sc, dict) and sc.get("essential") is True}
    essential_sched_ids = {
        str(sc.get("schedule_id") or f"cfg:{ccy}:{idx + 1}").strip()
        for idx, sc in enumerate(configured_schedules)
        if _norm_ccy(sc.get("currency")) == ccy and sc.get("essential") is True
    }
    cfg_sched_keys = {
        normalize_key(sc.get(fld))
        for sc in configured_schedules if _norm_ccy(sc.get("currency")) == ccy
        for fld in ("service_key", "subscription_id", "schedule_id", "name", "service") if normalize_key(sc.get(fld))
    }
    all_sub_cands = [
        s for s in (raw_subs + proj_non_subs)
        if normalize_key(s.get("service_key") or s.get("service")) not in cfg_sched_keys
        and not (
            s.get("detection_source") == "owner_confirmed_schedule"
            and normalize_key(s.get("service_key") or s.get("service")) in completed_cfg_keys
        )
    ]

    sub_cash_info: Dict[str, Tuple[Decimal, Decimal, str]] = {}
    for s in all_sub_cands:
        skey = str(s.get("service_key") or normalize_key(s.get("service")) or "").strip()
        smode = str(s.get("shared_billing_role") or s.get("shared_mode") or "individual").strip().lower()
        p_amt, g_amt = _safe_opt_money(s.get("personal_net_cost_per_cycle")), _safe_opt_money(s.get("latest_amount"))
        eff_p = p_amt if p_amt is not None else (g_amt or D_ZERO)
        eff_g = g_amt if g_amt is not None else eff_p
        if skey:
            sub_cash_info[skey] = (eff_p if smode == "owner_reimburses_payer" else max(eff_g, eff_p), eff_p, smode)

    cfg_sched_cash_info: Dict[str, Tuple[Decimal, Decimal]] = {}
    needed_ids: set[str] = set()
    for sub in all_sub_cands:
        needed_ids.update(str(t) for t in (sub.get("transaction_ids") or ()))
    for idx, sc in enumerate(configured_schedules):
        if _norm_ccy(sc.get("currency")) == ccy:
            sid = str(sc.get("schedule_id") or f"cfg:{ccy}:{idx + 1}").strip()
            g_a, p_a = _safe_opt_money(sc.get("amount")), _safe_personal_amount(sc)
            eff_g = g_a if (g_a is not None and g_a > D_ZERO) else p_a
            if eff_g is not None and eff_g > D_ZERO:
                eff_p = min(eff_g, max(D_ZERO, p_a)) if p_a is not None else eff_g
                cfg_sched_cash_info[sid] = (eff_g, eff_p)
            needed_ids.update(str(t) for t in (sc.get("posted_transaction_ids") or sc.get("transaction_ids") or ()))
    extra_inc_cfg = (*_cfg_seq(cfg, "confirmed_additional_income"), *_cfg_seq(cfg, "future_income"))
    for item in (*commitments_cfg, *extra_inc_cfg):
        if isinstance(item, dict) and _norm_ccy(item.get("currency")) == ccy:
            pid = str(item.get("received_transaction_id") or item.get("paid_transaction_id") or item.get("transaction_id") or "").strip()
            if pid:
                needed_ids.add(pid)
    tx_by_id = {e.tx.transaction_id: e for e in ccy_entries if e.tx.transaction_id in needed_ids} if needed_ids else {}

    schedules, posted_by_sid, _, _ = _build_recurring_schedules_for_currency(ccy, all_sub_cands, tx_by_id, configured_schedules, effective_as_of)
    existing_sids, existing_skeys = {s.schedule_id for s in schedules}, {s.service_key for s in schedules if s.service_key}
    for s in all_sub_cands:
        skey = str(s.get("service_key") or normalize_key(s.get("service")) or "").strip()
        cadence_s = str(s.get("cadence") or "unknown").strip().lower()
        if (
            not skey or skey in existing_skeys or s.get("project_in_forecast") is False
            or cadence_s in ("unknown", "irregular")
            or str(s.get("status") or "").strip().lower() in (
                "missing_expected_renewal",
                "cancelled_confirmed",
                "ended_confirmed",
                "cancelled_active_until_term_end",
                "paused",
                "insufficient_evidence",
                "cadence_unverified",
            )
        ):
            continue
        cash_out, eff_p, smode = sub_cash_info.get(skey, (D_ZERO, D_ZERO, "individual"))
        if not (cash_out > D_ZERO and eff_p == D_ZERO and smode != "owner_reimburses_payer"):
            continue
        rc, rkind = (None, "unverified")
        if isinstance(s.get("recurrence_rule"), dict):
            parsed_r, _ = parse_recur_config_dict(s["recurrence_rule"])
            if parsed_r is not None:
                rc, rkind = parsed_r, "confirmed_calendar_rule"
        if rc is None:
            charge_ds = sorted(
                tx_by_id[str(t)].tx.local_date
                for t in (s.get("transaction_ids") or ())
                if str(t) in tx_by_id and tx_by_id[str(t)].tx.local_date <= effective_as_of
            )
            last_d = charge_ds[-1] if charge_ds else _parse_iso_opt(s.get("last_charge_date"))
            nxt_d = _parse_iso_opt(s.get("expected_next_renewal_date"))
            cad_days_v = int(s["cadence_days"]) if s.get("cadence_days") else None
            rc, rkind = _build_cadence_recur_config(
                cadence_s, charge_ds, cadence_days=cad_days_v,
                observed_intervals=s.get("observed_intervals_days") or (), fallback_anchor=nxt_d or last_d,
            )
        if rc is not None:
            schedules.append(ScheduleSpec(f"sub:{ccy}:{skey}", str(s.get("service") or skey), ccy, cash_out, rc, cadence_s, service_key=skey, rule_kind=rkind, category=s.get("category") or "Subscriptions", source="subscription"))
    for idx, sc in enumerate(configured_schedules):
        if _norm_ccy(sc.get("currency")) != ccy:
            continue
        sid = str(sc.get("schedule_id") or f"cfg:{ccy}:{idx + 1}").strip()
        if sid in existing_sids:
            continue
        g_a, _ = cfg_sched_cash_info.get(sid, (D_ZERO, D_ZERO))
        rc, cad = parse_recur_config_dict(sc.get("recurrence") or sc)
        if g_a > D_ZERO and rc is not None:
            try:
                raw_lb = sc.get("lookback_days", DEFAULT_POSTED_LOOKBACK_DAYS)
                lb_d = max(0, min(30, int(raw_lb))) if raw_lb is not None else DEFAULT_POSTED_LOOKBACK_DAYS
            except (TypeError, ValueError):
                lb_d = DEFAULT_POSTED_LOOKBACK_DAYS
            skey_c = normalize_key(sc.get("service_key")) if sc.get("service_key") else None
            schedules.append(ScheduleSpec(sid, str(sc.get("name") or sid), ccy, g_a, rc, str(sc.get("cadence") or cad or rc.frequency), bool(sc.get("exact_date", False)), lb_d, service_key=skey_c, category=sc.get("category") or "Other", source="configured_schedule"))

    raw_occs, skipped_posted = build_future_schedule_occurrences(schedules, window_start=first_forecast_date, window_end=horizon_end_date, posted_by_schedule_id=posted_by_sid)

    irregular_events: List[CashFlowEvent] = []
    irreg_meta_by_sid: Dict[str, Tuple[List[date], List[date], bool, int]] = {}
    skipped_posted = list(skipped_posted)
    for idx, sc in enumerate(configured_schedules):
        if _norm_ccy(sc.get("currency")) != ccy or isinstance(sc.get("recurrence"), dict):
            continue
        raw_irreg = sc.get("irregular_dates") or sc.get("confirmed_dates")
        if not isinstance(raw_irreg, (list, tuple)) or not raw_irreg:
            continue
        gross_a, pers_a = _safe_opt_money(sc.get("amount")), _safe_personal_amount(sc)
        cash_a = gross_a if (gross_a is not None and gross_a > D_ZERO) else pers_a
        if cash_a is None or cash_a <= D_ZERO:
            continue
        sid = str(sc.get("schedule_id") or f"irreg:{ccy}:{idx + 1}").strip()
        try:
            raw_lb = sc.get("lookback_days", DEFAULT_POSTED_LOOKBACK_DAYS)
            lb_d = max(0, min(30, int(raw_lb))) if raw_lb is not None else DEFAULT_POSTED_LOOKBACK_DAYS
        except (TypeError, ValueError):
            lb_d = DEFAULT_POSTED_LOOKBACK_DAYS
        posted_dates = [tx_by_id[str(t)].tx.local_date for t in (sc.get("posted_transaction_ids") or sc.get("transaction_ids") or ()) if str(t) in tx_by_id]
        cat = str(sc.get("category") or "Other").strip()
        is_ess = cat in essential_cats or sc.get("essential") is True
        exact_d = bool(sc.get("exact_date", False))
        sname = str(sc.get("name") or sid)
        parsed_dates = sorted({dt_v for raw_d in raw_irreg for dt_v in [_parse_iso_opt(raw_d)] if dt_v is not None})
        irreg_meta_by_sid[sid] = (parsed_dates, posted_dates, exact_d, lb_d)
        for dt_v in parsed_dates:
            if not (first_forecast_date <= dt_v <= horizon_end_date):
                continue
            if _is_irregular_date_posted(dt_v, parsed_dates, posted_dates, exact_d, lb_d):
                skipped_posted.append({"schedule_id": sid, "service": sname, "occurrence_date": dt_v.isoformat(), "reason": "already_posted_within_lookback"})
                continue
            eff_pers_a = min(cash_a, max(D_ZERO, pers_a)) if pers_a is not None else cash_a
            irregular_events.append(CashFlowEvent(dt_v, -cash_a, ccy, "irregular_confirmed_schedule", sname, "owner_confirmed_irregular_schedule", is_confirmed=True, is_essential=is_ess, schedule_id=sid, category=cat, personal_amount=eff_pers_a))

    cm_events, reimb_events, confirmed_sched_dates, unscheduled_reimbs, skipped_cm = _collect_commitment_events(
        ccy=ccy, commitments_cfg=commitments_cfg, effective_as_of=effective_as_of,
        first_forecast_date=first_forecast_date, horizon_end_date=horizon_end_date,
        tx_by_id=tx_by_id, schedules_by_id={s.schedule_id: s for s in schedules},
        sid_by_skey={s.service_key: s.schedule_id for s in schedules if s.service_key},
        posted_by_sid=posted_by_sid, irreg_meta_by_sid=irreg_meta_by_sid,
        open_ob_ids=hist_state["open_ob_ids"], closed_ob_ids=hist_state["closed_ob_ids"],
        essential_cats=essential_cats,
    )

    rec_events, suppressed_rec, shared_sub_notes = [], [], []
    seen_shared_notes: set[str] = set()
    kept_irregular: List[CashFlowEvent] = []
    for iev in irregular_events:
        if iev.schedule_id and any(sid == iev.schedule_id and abs((cm_d - iev.event_date).days) <= DEFAULT_POSTED_LOOKBACK_DAYS for sid, cm_d in confirmed_sched_dates):
            suppressed_rec.append({"schedule_id": iev.schedule_id, "service": iev.name, "occurrence_date": iev.event_date.isoformat(), "reason": "superseded_by_owner_confirmed_commitment"})
            continue
        kept_irregular.append(iev)
    for occ in raw_occs:
        if any(sid == occ.schedule_id and abs((cm_d - occ.occurrence_date).days) <= DEFAULT_POSTED_LOOKBACK_DAYS for sid, cm_d in confirmed_sched_dates):
            suppressed_rec.append({"schedule_id": occ.schedule_id, "service": occ.schedule_name, "occurrence_date": occ.occurrence_date.isoformat(), "reason": "superseded_by_owner_confirmed_commitment"})
            continue
        cash_amt = pers_amt = occ.amount
        if occ.source == "subscription" and occ.service_key and occ.service_key in sub_cash_info:
            cash_amt, pers_amt, smode = sub_cash_info[occ.service_key]
            if cash_amt > pers_amt and occ.service_key not in seen_shared_notes:
                seen_shared_notes.add(occ.service_key)
                shared_sub_notes.append(f"Shared subscription '{occ.schedule_name}' ({smode}): projected cash outflow uses gross debit {money_str(cash_amt)} {ccy} (personal net {money_str(pers_amt)} {ccy}); unscheduled friend reimbursements are not invented.")
        elif occ.source == "configured_schedule" and occ.schedule_id in cfg_sched_cash_info:
            cash_amt, pers_amt = cfg_sched_cash_info[occ.schedule_id]
        cat = (occ.category or "Subscriptions").strip() or "Subscriptions"
        is_ess = cat in essential_cats or occ.schedule_id in essential_sched_ids or (occ.service_key is not None and normalize_key(occ.service_key) in essential_sub_keys)
        cls_name = "subscription" if occ.source == "subscription" else ("essential_commitment" if is_ess else "recurring_commitment")
        rec_events.append(CashFlowEvent(occ.occurrence_date, -cash_amt, ccy, cls_name, occ.schedule_name, f"{occ.source}:{occ.rule_kind}", is_confirmed=(occ.source == "configured_schedule"), is_essential=is_ess, schedule_id=occ.schedule_id, category=cat, personal_amount=pers_amt))

    inc_ob_events = _collect_additional_income_and_obligation_events(
        ccy=ccy, cfg=cfg, hist_state=hist_state, tx_by_id=tx_by_id,
        effective_as_of=effective_as_of, first_forecast_date=first_forecast_date, horizon_end_date=horizon_end_date,
    )
    return {"events": rec_events + kept_irregular + cm_events + reimb_events + inc_ob_events, "skipped_posted": skipped_posted, "skipped_commitments": skipped_cm, "suppressed_recurring": suppressed_rec, "unscheduled_reimbursements": unscheduled_reimbs, "shared_sub_notes": shared_sub_notes}


def _allocate_advisory_savings(
    *,
    ccy: str,
    proj_pre: CashFlowProjectionResult,
    cycle_windows: Sequence[Dict[str, Any]],
    active_goals: Sequence[Dict[str, Any]],
) -> Tuple[List[CashFlowEvent], Dict[str, Decimal], Dict[str, Decimal], Dict[str, Decimal], Decimal, List[Dict[str, Any]]]:
    """O(D) priority-bounded advisory savings allocation that never causes a shortfall or double-counts capacity."""
    rem_map = {g["goal_id"]: g["remaining_target"] for g in active_goals}
    add_map = {g["goal_id"]: D_ZERO for g in active_goals}
    def_map = {g["goal_id"]: D_ZERO for g in active_goals}
    pts = proj_pre.data_points
    if not pts:
        return [], rem_map, add_map, def_map, D_ZERO, []

    n = len(pts)
    suf_min = [D_ZERO] * n
    cur = min(pts[-1].ending_balance, pts[-1].intraday_low_balance)
    suf_min[-1] = cur
    for i in range(n - 2, -1, -1):
        v = min(pts[i].ending_balance, pts[i].intraday_low_balance)
        if v < cur:
            cur = v
        suf_min[i] = cur
    idx_by_date = {pt.point_date: i for i, pt in enumerate(pts)}

    sav_events: List[CashFlowEvent] = []
    opp_schedule: List[Dict[str, Any]] = []
    cum_sav = cum_cap_claimed = D_ZERO
    for w in cycle_windows:
        e_idx = idx_by_date.get(w["end_date"])
        if e_idx is None:
            continue
        safe_floor = suf_min[e_idx]
        inc_cap = max(D_ZERO, q2(safe_floor - cum_cap_claimed))
        cum_cap_claimed = q2(cum_cap_claimed + inc_cap)
        safe_cap = max(D_ZERO, q2(safe_floor - cum_sav))
        win_alloc = D_ZERO
        reqs = [BudgetAllocationRequest(g["goal_id"], g["priority"], min(g["planned_cycle_contribution"], rem_map[g["goal_id"]])) for g in active_goals if rem_map[g["goal_id"]] > D_ZERO and g["planned_cycle_contribution"] > D_ZERO]
        if reqs:
            ares = compute_priority_budget_allocations(reqs, safe_cap)
            for it in ares.items:
                if it.total_allocated > D_ZERO:
                    rem_map[it.item_id] = max(D_ZERO, q2(rem_map[it.item_id] - it.total_allocated))
                    add_map[it.item_id] = q2(add_map[it.item_id] + it.total_allocated)
                    cum_sav = q2(cum_sav + it.total_allocated)
                    win_alloc = q2(win_alloc + it.total_allocated)
                    sav_events.append(CashFlowEvent(w["end_date"], -it.total_allocated, ccy, "savings_contribution", f"Advisory Savings Allocation ({it.item_id})", "advisory_priority_savings_allocation", is_confirmed=False, reference_id=it.item_id))
                if it.unfunded_shortfall > D_ZERO:
                    def_map[it.item_id] = q2(def_map[it.item_id] + it.unfunded_shortfall)
        opp_schedule.append(
            {
                "cycle_index": int(w["cycle_index"]),
                "label": str(w["label"]),
                "start_date": w["start_date"].isoformat(),
                "contribution_date": w["end_date"].isoformat(),
                "is_current_cycle_remainder": bool(w.get("is_current_cycle_remainder", False)),
                "boundary_is_confirmed": bool(w.get("boundary_is_confirmed", False)),
                "safe_capacity_floor": money_str(max(D_ZERO, q2(safe_floor))),
                "incremental_safe_capacity": money_str(inc_cap),
                "planned_allocated": money_str(win_alloc),
            }
        )
    return sav_events, rem_map, add_map, def_map, cum_cap_claimed, opp_schedule


def _simulate_cashflow_scenario(
    *,
    scenario_name: str,
    ccy: str,
    as_of: date,
    starting_unallocated: Decimal,
    starting_earmarked_savings: Decimal,
    cycle_windows: Sequence[Dict[str, Any]],
    first_forecast_date: date,
    horizon_end_date: date,
    base_events: Sequence[CashFlowEvent],
    daily_var_rate: Decimal,
    scenario_ratio: Decimal,
    essential_var_share: Decimal,
    location_day_rates: Dict[date, Tuple[Decimal, str, str]],
    spending_history_status: str,
    active_goals: Sequence[Dict[str, Any]],
    delay_allowance_days: int = 0,
    allowance_scale: Decimal = _D_ONE,
    drop_all_future_income: bool = False,
    drop_uncertain_receipts: bool = False,
    shock_amount: Decimal = D_ZERO,
    shock_date: Optional[date] = None,
    travel_scale: Decimal = _D_ONE,
    essential_scale: Decimal = _D_ONE,
    annual_inflation_rate: Decimal = D_ZERO,
    inflation_var_share: Decimal = _D_ONE,
    rent_increase_amount: Decimal = D_ZERO,
    fx_decline_pct: Decimal = D_ZERO,
    fx_decline_affects: str = "income",
    extra_events: Sequence[CashFlowEvent] = (),
    allocate_savings: bool = True,
    post_horizon_daily_burn: Decimal = D_ZERO,
    cycle_days_nominal: int = 30,
    detailed: bool = True,
) -> Dict[str, Any]:
    """Single shared event-driven dated simulation engine for ALL primary and what-if scenarios."""
    transformed: List[CashFlowEvent] = []
    delayed_beyond: List[Dict[str, Any]] = []
    dropped_unc = D_ZERO
    fx_income_scale = max(D_ZERO, _D_ONE - fx_decline_pct / D_HUNDRED) if (fx_decline_pct > D_ZERO and fx_decline_affects == "income") else _D_ONE
    fx_expense_scale = (_D_ONE + fx_decline_pct / D_HUNDRED) if (fx_decline_pct > D_ZERO and fx_decline_affects == "expenses") else _D_ONE

    for ev in (*base_events, *extra_events):
        amt, ev_d, cls = ev.amount, ev.event_date, ev.classification
        if cls in ("regular_allowance", "confirmed_additional_income"):
            if drop_all_future_income:
                continue
            if cls == "regular_allowance":
                if allowance_scale != _D_ONE:
                    amt = q2(amt * allowance_scale)
                if fx_income_scale != _D_ONE:
                    amt = q2(amt * fx_income_scale)
                if delay_allowance_days > 0:
                    shifted = ev_d + timedelta(days=delay_allowance_days)
                    if shifted > horizon_end_date:
                        delayed_beyond.append({"name": ev.name, "original_date": ev_d.isoformat(), "projected_arrival_date": shifted.isoformat(), "amount": money_str(amt)})
                        continue
                    ev_d = shifted
                if amt <= D_ZERO:
                    continue
        elif cls in ("expected_reimbursement", "refundable_deposit_return") and amt > D_ZERO:
            if drop_uncertain_receipts and not ev.is_confirmed:
                dropped_unc += amt
                continue
        elif amt < D_ZERO:
            if rent_increase_amount > D_ZERO and (
                (ev.category or "").strip().lower() == "housing" or "rent" in ev.name.lower()
            ):
                amt = -q2((-amt) + rent_increase_amount)
            if cls == "travel_expenditure" and travel_scale != _D_ONE:
                amt = -q2((-amt) * travel_scale)
            elif ev.is_essential and cls not in ("overdue_payable_immediate", "obligation_payable") and essential_scale != _D_ONE:
                amt = -q2((-amt) * essential_scale)
            if fx_expense_scale != _D_ONE:
                amt = -q2((-amt) * fx_expense_scale)
        transformed.append(
            ev if (ev_d == ev.event_date and amt == ev.amount) else CashFlowEvent(ev_d, amt, ev.currency, ev.classification, ev.name, ev.source, ev.is_confirmed, ev.is_essential, ev.schedule_id, ev.reference_id, ev.category, ev.personal_amount)
        )

    shock_in_window = shock_date is not None and first_forecast_date <= shock_date <= horizon_end_date
    eff_shock_d = shock_date if shock_in_window else first_forecast_date
    if shock_amount > D_ZERO:
        shock_src = (
            "explicit_shock_date" if shock_in_window
            else ("clamped_to_first_forecast_day_outside_horizon" if shock_date is not None else "disclosed_default_first_forecast_day")
        )
        transformed.append(CashFlowEvent(eff_shock_d, -shock_amount, ccy, "unexpected_expenditure", "Unexpected Expenditure Scenario", shock_src, is_confirmed=False))

    ess_var_mult = _D_ONE + (essential_scale - _D_ONE) * essential_var_share
    eff_annual_infl = annual_inflation_rate * inflation_var_share
    has_infl = eff_annual_infl != D_ZERO

    def _daily_var(d: date) -> Tuple[Decimal, str, str]:
        loc = location_day_rates.get(d)
        if loc is not None:
            rate, cls, src = (loc[0] * scenario_ratio * travel_scale).quantize(_D_Q4, rounding=ROUND_HALF_UP), "travel_expenditure", loc[2]
        else:
            rate, cls, src = (daily_var_rate * ess_var_mult).quantize(_D_Q4, rounding=ROUND_HALF_UP), "variable_spending", "feature2_daily_variable_rate"
        if has_infl and rate > D_ZERO:
            infl_mult = max(D_ZERO, _D_ONE + (eff_annual_infl * Decimal(max(0, (d - as_of).days))) / _D_365)
            rate = (rate * infl_mult).quantize(_D_Q4, rounding=ROUND_HALF_UP)
            src = f"{src}+inflation"
        if fx_expense_scale != _D_ONE and rate > D_ZERO:
            rate = (rate * fx_expense_scale).quantize(_D_Q4, rounding=ROUND_HALF_UP)
            src = f"{src}+fx_decline"
        return rate, cls, src

    proj_pre = project_dated_cashflow(starting_balance=starting_unallocated, start_date=first_forecast_date, end_date=horizon_end_date, events=transformed, daily_variable_by_day=_daily_var, currency=ccy, record_variable_events=detailed)
    sav_events, goal_rem, goal_add, goal_def, tot_sav_cap, opp_schedule = (
        _allocate_advisory_savings(ccy=ccy, proj_pre=proj_pre, cycle_windows=cycle_windows, active_goals=active_goals)
        if allocate_savings else ([], {g["goal_id"]: g["remaining_target"] for g in active_goals}, {g["goal_id"]: D_ZERO for g in active_goals}, {g["goal_id"]: D_ZERO for g in active_goals}, D_ZERO, [])
    )
    proj = project_dated_cashflow(starting_balance=starting_unallocated, start_date=first_forecast_date, end_date=horizon_end_date, events=[*transformed, *sav_events], daily_variable_by_day=_daily_var, currency=ccy, record_variable_events=detailed) if sav_events else proj_pre

    first_sf = as_of if starting_unallocated < D_ZERO else proj.first_shortfall_date
    first_intra_sf = as_of if starting_unallocated < D_ZERO else proj.first_intraday_shortfall_date
    max_sf = max(abs(starting_unallocated) if starting_unallocated < D_ZERO else D_ZERO, proj.max_shortfall)
    max_intra_sf = max(abs(starting_unallocated) if starting_unallocated < D_ZERO else D_ZERO, proj.max_intraday_shortfall)
    low_eod_bal, low_eod_d = (starting_unallocated, as_of) if starting_unallocated <= proj.lowest_end_of_day.balance else (proj.lowest_end_of_day.balance, proj.lowest_end_of_day.low_date)
    low_intra_bal, low_intra_d = (starting_unallocated, as_of) if starting_unallocated <= proj.lowest_intraday.balance else (proj.lowest_intraday.balance, proj.lowest_intraday.low_date)
    same_day_risks = [pt.point_date.isoformat() for pt in proj.data_points if pt.intraday_low_balance < D_ZERO and pt.ending_balance >= D_ZERO]
    days_until_sf = (first_sf - as_of).days if first_sf is not None else None
    total_sav_added = q2(sum(goal_add.values(), D_ZERO))
    final_earmarked = q2(starting_earmarked_savings + total_sav_added)
    final_spendable = q2(proj.ending_balance + final_earmarked)
    horizon_days_actual = (horizon_end_date - as_of).days

    runway_days: Optional[int] = None
    runway_basis = "see_no_additional_income_scenario"
    if drop_all_future_income:
        if starting_unallocated <= D_ZERO:
            runway_days, runway_basis = 0, "already_at_or_below_zero"
        elif first_sf is not None:
            runway_days, runway_basis = max(0, (first_sf - as_of).days - 1), "exact_dated_cashflow_shortfall"
        elif post_horizon_daily_burn > D_ZERO:
            extra_d = int((proj.ending_balance / post_horizon_daily_burn).to_integral_value(rounding=ROUND_FLOOR))
            runway_days, runway_basis = horizon_days_actual + max(0, extra_d), "dated_horizon_plus_floored_burn_rate"
        else:
            runway_basis = "verified_zero_expenditure_no_burn" if spending_history_status == "verified_zero_spending" else "insufficient_spending_history"

    if starting_unallocated < D_ZERO:
        runway_with_inc, sf_status = "0 days (unallocated liquidity already in deficit)", "already_in_deficit"
    elif first_sf is not None:
        runway_with_inc, sf_status = f"{days_until_sf} days until first projected shortfall ({first_sf.isoformat()})", "shortfall_projected_within_horizon"
    elif same_day_risks:
        runway_with_inc, sf_status = f"no_end_of_day_shortfall_within_{horizon_days_actual}d_horizon (intraday ordering risk on {same_day_risks[0]})", "intraday_ordering_risk_within_horizon"
    else:
        runway_with_inc, sf_status = f"no_shortfall_within_{horizon_days_actual}d_horizon", "no_shortfall_within_horizon"

    # Fast summary-only path for what-if / auxiliary runway scenarios (skips discarded daily/cycle serialization!)
    if not detailed:
        return {
            "scenario": scenario_name,
            "final_projected_balance": money_str(proj.ending_balance),
            "final_projected_spendable_cash": money_str(final_spendable),
            "lowest_projected_balance": money_str(low_eod_bal),
            "lowest_projected_balance_date": low_eod_d.isoformat(),
            "shortfall_status": sf_status,
            "shortfall_date": first_sf.isoformat() if first_sf is not None else None,
            "days_until_first_shortfall": days_until_sf,
            "max_shortfall_amount": money_str(max_sf),
            "runway_days_without_new_income": runway_days,
            "runway_cycles_without_new_income": str((Decimal(runway_days) / Decimal(max(1, cycle_days_nominal))).quantize(Decimal("0.01"), rounding=ROUND_FLOOR)) if runway_days is not None else None,
            "runway_basis": runway_basis,
            "income_delayed_beyond_horizon": delayed_beyond,
            "uncertain_receipts_excluded_total": money_str(q2(dropped_unc)),
            "projected_savings_contribution_capacity": money_str(q2(tot_sav_cap)),
            "advisory_savings_opportunities": opp_schedule,
        }

    shortfall_contributors: List[Dict[str, Any]] = []
    if first_sf is not None and first_sf > as_of:
        c_by_k: Dict[Tuple[str, str, str], Decimal] = defaultdict(lambda: D_ZERO)
        for pt in proj.data_points:
            if pt.point_date > first_sf:
                break
            for ev in pt.events:
                if ev.amount < D_ZERO:
                    c_by_k[(ev.classification, ev.name, f"through_{first_sf.isoformat()}" if ev.source.startswith(_DAILY_RATE_EVENT_SOURCES) else ev.event_date.isoformat())] += -ev.amount
        shortfall_contributors = [{"classification": k[0], "name": k[1], "date": k[2], "amount": money_str(q2(v))} for k, v in sorted(c_by_k.items(), key=lambda kv: (-kv[1], kv[0][2], kv[0][1]))[:25]]

    points_out: List[Dict[str, Any]] = [{
        "cycle_index": 0, "label": "Starting Position", "start_date": as_of.isoformat(), "date": as_of.isoformat(),
        "data_kind": "actual_starting_balance", "boundary_is_confirmed": True,
        "starting_balance": money_str(starting_unallocated), "expected_income": "0.00", "expected_spending": "0.00",
        "scheduled_obligation_outflows": "0.00", "scheduled_obligation_inflows": "0.00", "known_commitments": "0.00",
        "unexpected_shock": "0.00", "planned_savings_contribution": "0.00",
        "ending_balance": money_str(starting_unallocated), "projected_spendable_cash": money_str(q2(starting_unallocated + starting_earmarked_savings)),
        "projected_earmarked_savings": money_str(starting_earmarked_savings), "lowest_balance_in_cycle": money_str(starting_unallocated),
        "lowest_balance_date": as_of.isoformat(), "intra_cycle_delayed_income_trough": money_str(starting_unallocated),
        "shortfall": "0.00" if starting_unallocated >= D_ZERO else money_str(abs(starting_unallocated)),
    }]
    tracking_periods: List[TrackingBudgetPeriod] = []
    tot_in_all = tot_out_ex_sav = D_ZERO
    running_earm = starting_earmarked_savings
    pt_i, n_pts = 0, len(proj.data_points)
    for w in cycle_windows:
        while pt_i < n_pts and proj.data_points[pt_i].point_date < w["start_date"]:
            pt_i += 1
        c_pts = []
        while pt_i < n_pts and proj.data_points[pt_i].point_date <= w["end_date"]:
            c_pts.append(proj.data_points[pt_i])
            pt_i += 1
        if not c_pts:
            continue
        c_low_pt = min(c_pts, key=lambda p: p.ending_balance)
        c_intra_low = min(p.intraday_low_balance for p in c_pts)
        c_inc = c_sp = c_ob_out = c_ob_in = c_cm = c_sh = c_sav = D_ZERO
        for pt in c_pts:
            for ev in pt.events:
                a, cl = ev.amount, ev.classification
                if cl in ("regular_allowance", "confirmed_additional_income"):
                    c_inc += a
                elif cl in ("expected_reimbursement", "refundable_deposit_return"):
                    c_ob_in += a
                elif cl in ("overdue_payable_immediate", "obligation_payable"):
                    c_ob_out += -a
                elif cl in ("planned_purchase", "essential_commitment", "travel_expenditure", "irregular_confirmed_schedule") and not ev.source.startswith(_DAILY_RATE_EVENT_SOURCES):
                    c_cm += -a
                elif cl == "unexpected_expenditure":
                    c_sh += -a
                elif cl == "savings_contribution":
                    c_sav += -a
                elif a < D_ZERO:
                    c_sp += -a
        c_inc, c_sp, c_ob_out, c_ob_in, c_cm, c_sh, c_sav = q2(c_inc), q2(c_sp), q2(c_ob_out), q2(c_ob_in), q2(c_cm), q2(c_sh), q2(c_sav)
        tot_in_all += c_inc + c_ob_in
        tot_out_ex_sav += c_sp + c_ob_out + c_cm + c_sh
        running_earm = q2(running_earm + c_sav)
        points_out.append({
            "cycle_index": w["cycle_index"], "label": w["label"], "start_date": w["start_date"].isoformat(), "date": w["end_date"].isoformat(),
            "data_kind": "forecast", "is_current_cycle_remainder": w["is_current_cycle_remainder"],
            "boundary_is_confirmed": w["boundary_is_confirmed"], "boundary_status": w["boundary_status"],
            "starting_balance": money_str(c_pts[0].opening_balance), "expected_income": money_str(c_inc), "expected_spending": money_str(c_sp),
            "scheduled_obligation_outflows": money_str(c_ob_out), "scheduled_obligation_inflows": money_str(c_ob_in),
            "known_commitments": money_str(c_cm), "unexpected_shock": money_str(c_sh), "planned_savings_contribution": money_str(c_sav),
            "ending_balance": money_str(c_pts[-1].ending_balance), "projected_spendable_cash": money_str(q2(c_pts[-1].ending_balance + running_earm)),
            "projected_earmarked_savings": money_str(running_earm), "lowest_balance_in_cycle": money_str(c_low_pt.ending_balance),
            "lowest_balance_date": c_low_pt.point_date.isoformat(), "intra_cycle_delayed_income_trough": money_str(min(c_low_pt.ending_balance, c_intra_low)),
            "shortfall": money_str(max(D_ZERO, q2(-c_low_pt.ending_balance))),
        })
        tracking_periods.append(TrackingBudgetPeriod(w["label"], w["end_date"], q2(c_inc + c_ob_in), q2(c_sp + c_ob_out + c_cm + c_sh + c_sav)))

    _, tb_low = project_tracking_budget_forecast(starting_balance=starting_unallocated, start_date=as_of, periods=tracking_periods)

    earm_by_d: Dict[date, Decimal] = {}
    for se in sav_events:
        earm_by_d[se.event_date] = q2(earm_by_d.get(se.event_date, D_ZERO) + (-se.amount))
    step = max(1, n_pts // 366) if n_pts > 400 else 1
    key_dates = {w["end_date"] for w in cycle_windows} | {low_eod_d, low_intra_d, horizon_end_date} | ({first_sf} if first_sf else set()) | ({first_intra_sf} if first_intra_sf else set())
    daily_ser: List[Dict[str, Any]] = [{"date": as_of.isoformat(), "data_kind": "actual_starting_balance", "unallocated_balance": money_str(starting_unallocated), "spendable_cash": money_str(q2(starting_unallocated + starting_earmarked_savings)), "earmarked_savings": money_str(starting_earmarked_savings), "intraday_low_balance": money_str(starting_unallocated)}]
    run_earm_d = starting_earmarked_savings
    for i_p, pt in enumerate(proj.data_points):
        if pt.point_date in earm_by_d:
            run_earm_d = q2(run_earm_d + earm_by_d[pt.point_date])
        if step == 1 or (i_p % step == 0) or (pt.point_date in key_dates):
            daily_ser.append({"date": pt.point_date.isoformat(), "data_kind": "forecast", "unallocated_balance": money_str(pt.ending_balance), "spendable_cash": money_str(q2(pt.ending_balance + run_earm_d)), "earmarked_savings": money_str(run_earm_d), "intraday_low_balance": money_str(pt.intraday_low_balance)})

    reconciled_end = q2(starting_unallocated + tot_in_all - tot_out_ex_sav - total_sav_added) == proj.ending_balance and q2(proj.ending_balance + final_earmarked) == final_spendable
    return {
        "scenario": scenario_name, "daily_variable_rate": str(daily_var_rate),
        "cycle_spending_baseline": money_str(q2(daily_var_rate * Decimal(cycle_days_nominal))),
        "final_projected_balance": money_str(proj.ending_balance), "final_projected_unallocated_liquidity": money_str(proj.ending_balance),
        "final_projected_spendable_cash": money_str(final_spendable), "final_projected_earmarked_savings": money_str(final_earmarked),
        "lowest_projected_balance": money_str(low_eod_bal), "lowest_projected_balance_date": low_eod_d.isoformat(),
        "intraday_lowest_balance": money_str(low_intra_bal), "intraday_lowest_balance_date": low_intra_d.isoformat(),
        "intraday_ordering_assumption": "outflows_before_inflows_conservative_check",
        "has_same_day_ordering_shortfall_risk": bool(same_day_risks), "same_day_ordering_risk_dates": same_day_risks[:50],
        "shortfall_status": sf_status, "shortfall_date": first_sf.isoformat() if first_sf is not None else None,
        "days_until_first_shortfall": days_until_sf,
        "first_intraday_shortfall_date": first_intra_sf.isoformat() if first_intra_sf is not None else None,
        "days_until_first_intraday_shortfall": (first_intra_sf - as_of).days if first_intra_sf is not None else None,
        "max_shortfall_amount": money_str(max_sf), "max_intraday_shortfall_amount": money_str(max_intra_sf),
        "runway_days_without_new_income": runway_days,
        "runway_cycles_without_new_income": str((Decimal(runway_days) / Decimal(max(1, cycle_days_nominal))).quantize(Decimal("0.01"), rounding=ROUND_FLOOR)) if runway_days is not None else None,
        "runway_basis": runway_basis, "runway_with_expected_income": runway_with_inc,
        "horizon_statement": (
            f"No shortfall is projected within the evaluated {horizon_days_actual}-day horizon (estimate only; does not guarantee indefinite sustainability)."
            if first_sf is None
            else f"First projected shortfall occurs on {first_sf.isoformat()} (in {days_until_sf} day(s)); maximum shortfall {money_str(max_sf)} {ccy}."
        ),
        "shortfall_contributors": shortfall_contributors, "projected_savings_contribution_capacity": money_str(q2(tot_sav_cap)),
        "total_advisory_savings_allocated": money_str(total_sav_added),
        "advisory_savings_opportunities": opp_schedule,
        "savings_goal_projections": [
            {
                "goal_id": g["goal_id"], "name": g["name"], "priority": g["priority"],
                "starting_allocation": money_str(g["existing_allocation"]), "projected_contributions": money_str(goal_add[g["goal_id"]]),
                "deferred_contributions": money_str(goal_def[g["goal_id"]]), "projected_ending_allocation": money_str(q2(g["existing_allocation"] + goal_add[g["goal_id"]])),
                "remaining_target_at_horizon_end": money_str(goal_rem[g["goal_id"]]), "repricing_scenario": g["repricing_scenario"], "advisory_only": True,
            }
            for g in active_goals
        ],
        "income_delayed_beyond_horizon": delayed_beyond, "uncertain_receipts_excluded_total": money_str(q2(dropped_unc)),
        "tracking_budget_lowest_balance": money_str(tb_low.balance), "tracking_budget_lowest_date": tb_low.low_date.isoformat(),
        "reconciled": reconciled_end, "projection": points_out, "daily_timeline": daily_ser, "daily_timeline_truncated": step > 1,
    }


def _run_financial_position_backtest(
    *,
    work_ds: IntelligenceDataset,
    ccy: str,
    completed_full: Sequence[Dict[str, Any]],
    acct_bal_by_day: Dict[date, Dict[str, Decimal]],
    first_tx_before: Dict[str, Decimal],
    held_obs: Sequence[Tuple[date, Any]],
    cyc_spend: Dict[str, Decimal],
    reg_allow_by_cyc: Dict[str, Decimal],
    dataset_as_of: date,
) -> Dict[str, Any]:
    """Strictly out-of-sample expanding-window financial-position backtest reusing the single history scan (read-only)."""
    if len(completed_full) < 2:
        return {"evaluation_method": "out_of_sample_expanding_window", "cycles_evaluated": 0, "balance_mae": None, "comparisons": []}
    ccy_accts = [
        (acc.account_id, acc.status, _parse_iso_opt(acc.actual_opening_date), _parse_iso_opt(acc.closing_date))
        for acc in work_ds.accounts
        if acc.currency.upper() == ccy
    ]
    acct_bal: Dict[str, Decimal] = {}
    cyc_end_sp: Dict[str, Decimal] = {}
    sorted_days = sorted(acct_bal_by_day.items())
    b_idx, n_b = 0, len(sorted_days)
    h_idx, n_h = 0, len(held_obs)
    active_held: List[Any] = []

    for c in completed_full:
        cname, c_end = c["income_cycle"], c["end_date"]
        while b_idx < n_b and sorted_days[b_idx][0] <= c_end:
            acct_bal.update(sorted_days[b_idx][1])
            b_idx += 1
        while h_idx < n_h and held_obs[h_idx][0] <= c_end:
            active_held.append(held_obs[h_idx][1])
            h_idx += 1
        cash_sum = D_ZERO
        for aid, status, open_d, close_d in ccy_accts:
            if open_d is not None and open_d > c_end:
                continue
            if not (status == "Active" or (status == "Closed" and close_d is not None and c_end < close_d)):
                continue
            if aid in acct_bal:
                cash_sum += acct_bal[aid]
            elif aid in first_tx_before:
                if open_d is not None and open_d <= c_end:
                    cash_sum += first_tx_before[aid]
            else:
                raw_b = work_ds.account_balances.get(aid)
                if raw_b is not None and (open_d is None or open_d <= c_end):
                    cash_sum += raw_b
        h_sum = sum((rem for ob in active_held for _, rem, st, _ in [evaluate_obligation_as_of(ob, c_end, dataset_as_of, snapshot_as_of=work_ds.canonical_snapshot_date)] if st not in CLOSED_OBLIGATION_STATUSES and rem > D_ZERO), D_ZERO)
        cyc_end_sp[cname] = q2(cash_sum - h_sum)

    comparisons, abs_errs = [], []
    for idx in range(1, len(completed_full)):
        prev_c, cur_c, prior_slice = completed_full[idx - 1], completed_full[idx], completed_full[:idx]
        start_sp, actual_end_sp = cyc_end_sp[prev_c["income_cycle"]], cyc_end_sp[cur_c["income_cycle"]]
        p_incs = [q2(reg_allow_by_cyc[p["income_cycle"]]) for p in prior_slice if reg_allow_by_cyc.get(p["income_cycle"], D_ZERO) > D_ZERO]
        pred_inc = q2(median_decimal(p_incs) or D_ZERO) if p_incs else D_ZERO
        pred_sp = q2(median_decimal([q2(cyc_spend[p["income_cycle"]]) for p in prior_slice]) or D_ZERO)
        pred_end_sp = q2(start_sp + pred_inc - pred_sp)
        err = q2(actual_end_sp - pred_end_sp)
        abs_errs.append(abs(err))
        comparisons.append({
            "income_cycle": cur_c["income_cycle"], "assumptions_cutoff_date": (cur_c["start_date"] - ONE_DAY).isoformat(),
            "starting_actual_spendable": money_str(start_sp), "forecast_income": money_str(pred_inc),
            "forecast_spending": money_str(pred_sp), "forecast_ending_spendable": money_str(pred_end_sp),
            "actual_ending_spendable": money_str(actual_end_sp), "balance_error": money_str(err),
        })
    mae = q2(sum(abs_errs, D_ZERO) / Decimal(len(abs_errs))) if abs_errs else None
    return {"evaluation_method": "out_of_sample_expanding_window", "cycles_evaluated": len(comparisons), "balance_mae": money_str(mae) if mae is not None else None, "comparisons": comparisons}


def _build_optional_consolidated_view(
    *,
    target_ccy: str,
    currencies_out: Dict[str, Any],
    raw_fx: Any,
    effective_as_of: date,
    fx_transfer_fee_pct: Decimal,
) -> Dict[str, Any]:
    """Optional FX-consolidated view reusing Feature 4's validated offline FX rates (never automatic)."""
    from .inflation import _parse_validated_fx_rates

    validated_fx, fx_issues = _parse_validated_fx_rates(raw_fx, effective_as_of)
    fee_mult = _D_ONE - (fx_transfer_fee_pct / D_HUNDRED)
    native_rows, missing_pairs = [], []
    tot_start = tot_end = D_ZERO
    all_ok = True

    for ccy, cdata in sorted(currencies_out.items()):
        u_raw = (cdata.get("starting_position") or {}).get("unallocated_spendable_liquidity")
        e_raw = ((cdata.get("scenarios") or {}).get("expected") or {}).get("final_projected_unallocated_liquidity")
        pk = f"{ccy}->{target_ccy}"
        if ccy == target_ccy:
            rate_d, as_of_s, fee_app = _D_ONE, effective_as_of.isoformat(), D_ZERO
        elif pk in validated_fx:
            rate_d, r_d = validated_fx[pk]
            as_of_s, fee_app = r_d.isoformat(), fx_transfer_fee_pct
        else:
            missing_pairs.append(pk)
            all_ok = False
            native_rows.append({"currency": ccy, "native_unallocated_starting": u_raw, "native_expected_ending": e_raw, "fx_pair": pk, "fx_rate_used": None, "fx_as_of": None, "converted_starting": None, "converted_ending": None})
            continue
        if u_raw is None or e_raw is None:
            all_ok = False
            native_rows.append({"currency": ccy, "native_unallocated_starting": u_raw, "native_expected_ending": e_raw, "fx_pair": pk, "fx_rate_used": str(rate_d), "fx_as_of": as_of_s, "converted_starting": None, "converted_ending": None})
            continue
        u_dec, e_dec = to_decimal(u_raw), to_decimal(e_raw)
        conv_u = q2(u_dec * rate_d * (fee_mult if ccy != target_ccy and u_dec > D_ZERO else _D_ONE))
        conv_e = q2(e_dec * rate_d * (fee_mult if ccy != target_ccy and e_dec > D_ZERO else _D_ONE))
        tot_start, tot_end = tot_start + conv_u, tot_end + conv_e
        native_rows.append({"currency": ccy, "native_unallocated_starting": u_raw, "native_expected_ending": e_raw, "fx_pair": pk, "fx_rate_used": str(rate_d), "fx_as_of": as_of_s, "transfer_fee_pct_applied": str(fee_app), "converted_starting": money_str(conv_u), "converted_ending": money_str(conv_e)})

    return {
        "target_currency": target_ccy, "is_hypothetical_consolidated_view": True, "does_not_execute_currency_exchange": True,
        "transfer_fee_pct_assumption": str(fx_transfer_fee_pct), "all_currencies_converted": all_ok and bool(native_rows),
        "consolidated_starting_unallocated": money_str(q2(tot_start)) if (all_ok and native_rows) else None,
        "consolidated_expected_ending_unallocated": money_str(q2(tot_end)) if (all_ok and native_rows) else None,
        "missing_fx_pairs": missing_pairs, "fx_validation_issues": fx_issues, "native_currencies": native_rows,
        "disclaimer": "Hypothetical consolidated view using explicit owner-supplied offline FX rates; native currencies remain isolated and funds in another currency are NOT automatically assumed available to cover shortfalls.",
    }


def _wi_summary(sc: Dict[str, Any], extra: Dict[str, Any], *, include_runway: bool = False) -> Dict[str, Any]:
    return {
        **extra,
        "final_projected_balance": sc["final_projected_balance"],
        "final_projected_spendable_cash": sc["final_projected_spendable_cash"],
        "lowest_projected_balance": sc["lowest_projected_balance"],
        "lowest_projected_balance_date": sc["lowest_projected_balance_date"],
        "shortfall_date": sc["shortfall_date"],
        "days_until_first_shortfall": sc["days_until_first_shortfall"],
        "max_shortfall_amount": sc["max_shortfall_amount"],
        "runway_days_without_new_income": sc["runway_days_without_new_income"] if include_runway else None,
        "shortfall_status": sc["shortfall_status"],
    }


def forecast_financial_position(
    dataset: IntelligenceDataset,
    *,
    spending_forecast_report: Optional[Dict[str, Any]] = None,
    subscription_report: Optional[Dict[str, Any]] = None,
    inflation_report: Optional[Dict[str, Any]] = None,
    debt_report: Optional[Dict[str, Any]] = None,
    travel_report: Optional[Dict[str, Any]] = None,
    currency: Optional[str] = None,
    country: Optional[str] = None,
    as_of_date: Optional[date] = None,
    horizon_cycles: int = 6,
    horizon_days: Optional[int] = None,
    delayed_income_days: int = 0,
    unexpected_expenditure: Optional[Dict[str, Decimal | str]] = None,
    unexpected_expenditure_date: Optional[date | str] = None,
    inflation_shock_pct: Optional[Decimal | str] = None,
    future_inflation_assumptions: Optional[Dict[str, Any]] = None,
    expected_income_override: Optional[Dict[str, Decimal | str]] = None,
    allowance_reduction_pct: Decimal | str = Decimal("20"),
    travel_cost_increase_pct: Decimal | str = Decimal("25"),
    essential_cost_increase_pct: Decimal | str = Decimal("15"),
    future_location_schedule: Optional[Sequence[Dict[str, Any]]] = None,
    scenario_country: Optional[str] = None,
    include_uncertain_receivables: bool = True,
    consolidation_currency: Optional[str] = None,
    fx_rates_override: Optional[Dict[str, Any]] = None,
    fx_transfer_fee_pct: Decimal | str = D_ZERO,
    combined_scenario: Optional[Dict[str, Any]] = None,
    hypothetical_deposit_returns: Optional[Sequence[Dict[str, Any]]] = None,
) -> Dict[str, Any]:
    """Feature 8 — Dated Financial-Position Forecasting & Cash Runway (read-only, exact Decimal).

    Distinct from Feature 2 (Spending Forecasting): models verified starting liquidity (net of
    held funds and earmarked savings, without double-subtracting or fabricating unknown balances),
    dated cash flows starting from the remaining portion of the current income cycle, gross vs
    personal shared cash outflows, conservative intraday ordering, priority advisory savings
    allocations, Feature 4 personal inflation separation, Feature 7 confirmed-location expenditure
    patterns, exact floored cash runway, out-of-sample backtesting, and configurable stress tests
    using one shared event-driven engine adapted from Actual Budget (`forecast-projection.ts`).
    """
    from .inflation import analyze_personal_inflation
    from .spending import _resolve_global_income_cycles, _slice_dataset_as_of, forecast_spending
    from .subscriptions import analyze_subscriptions
    from .travel_analysis import analyze_travel_expenditure

    val = _validate_forecast_inputs(
        horizon_cycles=horizon_cycles, horizon_days=horizon_days, delayed_income_days=delayed_income_days,
        unexpected_expenditure=unexpected_expenditure, unexpected_expenditure_date=unexpected_expenditure_date,
        expected_income_override=expected_income_override, inflation_shock_pct=inflation_shock_pct,
        future_inflation_assumptions=future_inflation_assumptions, allowance_reduction_pct=allowance_reduction_pct,
        travel_cost_increase_pct=travel_cost_increase_pct, essential_cost_increase_pct=essential_cost_increase_pct,
        consolidation_currency=consolidation_currency, fx_transfer_fee_pct=fx_transfer_fee_pct,
    )

    if as_of_date is not None and (isinstance(as_of_date, datetime) or not isinstance(as_of_date, date)):
        raise ValueError(f"as_of_date must be a datetime.date (not datetime), got {as_of_date!r}.")
    requested_as_of = as_of_date or dataset.as_of_date
    warnings: List[str] = []
    exceeds_cutoff = requested_as_of > dataset.as_of_date
    effective_as_of = dataset.as_of_date if exceeds_cutoff else requested_as_of
    if exceeds_cutoff:
        warnings.append(f"Requested as_of_date {requested_as_of.isoformat()} exceeds verified dataset cutoff {dataset.as_of_date.isoformat()}; clamped to {effective_as_of.isoformat()}.")

    work_ds = _slice_dataset_as_of(dataset, effective_as_of) if effective_as_of < dataset.as_of_date else dataset
    ccy_filter = currency.strip().upper() if currency else None
    cfg = work_ds.config if isinstance(work_ds.config, dict) else {}
    essential_cats = work_ds.essential_categories()

    def _accept_report(
        rep: Optional[Dict[str, Any]],
        expected_feat: str,
        name: str,
        *,
        date_field: str = "as_of_date",
        reject_scope_keys: Tuple[str, ...] = (),
        allowed_statuses: Tuple[Optional[str], ...] = (None, "ok"),
    ) -> Optional[Dict[str, Any]]:
        if rep is None:
            return None
        if not isinstance(rep, dict) or rep.get("feature") != expected_feat or rep.get("status") not in allowed_statuses:
            warnings.append(f"Rejected caller-supplied {name} with incompatible feature/status metadata; recomputing.")
            return None
        rd = _parse_iso_opt(rep.get(date_field) or rep.get("as_of_date"))
        if rd is None or rd != effective_as_of:
            warnings.append(f"Rejected caller-supplied {name} (as_of={rd.isoformat() if rd else 'missing'} != {effective_as_of.isoformat()}); recomputing strictly as of cutoff.")
            return None
        filt = rep.get("filters") or rep.get("filters_applied") or {}
        if reject_scope_keys:
            matched_keys = [k for k in reject_scope_keys if filt.get(k) not in (None, "")]
            if matched_keys:
                tag = "target-cycle-scoped; " if "target_cycle" in matched_keys else ""
                warnings.append(f"Rejected scope-filtered {name} ({tag}{', '.join(matched_keys)}) for currency-wide cash forecasting; recomputing.")
                return None
        rep_ccy_filt = str(filt.get("currency") or "").strip().upper() or None
        if rep_ccy_filt is not None and (ccy_filter is None or rep_ccy_filt != ccy_filter):
            warnings.append(f"Rejected currency-scoped {name} (currency={rep_ccy_filt}, requested={ccy_filter or 'all'}); recomputing.")
            return None
        if ccy_filter and expected_feat in ("subscription_intelligence", "spending_forecasts"):
            rep_ccys = rep.get("currencies") or {}
            if rep_ccys and ccy_filter not in rep_ccys:
                warnings.append(f"Caller-supplied {name} omitted requested currency {ccy_filter}; recomputing.")
                return None
        return rep

    subs_valid = _accept_report(subscription_report, "subscription_intelligence", "subscription_report", reject_scope_keys=("account_id",))
    sf_valid = _accept_report(spending_forecast_report, "spending_forecasts", "spending_forecast_report", reject_scope_keys=("target_cycle", "forecast_days_override"), allowed_statuses=(None, "ok", "insufficient_data"))
    infl_valid = _accept_report(inflation_report, "personal_inflation", "inflation_report", date_field="effective_comparison_cutoff")
    _ = debt_report  # Obligations are evaluated directly from canonical records via read-only evaluate_obligation_as_of

    subs_data = subs_valid if subs_valid is not None else analyze_subscriptions(dataset, currency=ccy_filter, as_of_date=effective_as_of)
    sf_data = sf_valid if sf_valid is not None else forecast_spending(work_ds, subscription_report=subs_data, currency=ccy_filter)

    goals_cfg = _cfg_seq(cfg, "savings_goals")
    if infl_valid is None and (
        cfg.get("product_quotes")
        or any(isinstance(g, dict) and (g.get("current_quote_amount") not in (None, "") or g.get("linked_product_key")) for g in goals_cfg)
    ):
        infl_valid = analyze_personal_inflation(dataset, country=country, currency=ccy_filter, as_of_date=effective_as_of, subscription_report=subs_data)

    hist_by_ccy, seen_all_ccys = _scan_forecast_history(work_ds, effective_as_of=effective_as_of, dataset_as_of=dataset.as_of_date, target_ccy_filter=ccy_filter)
    bal_snap_by_ccy = work_ds.currency_balance_snapshot(active_only=True)
    global_cycles = _resolve_global_income_cycles(work_ds)

    cfg_ccys = {
        ccy_s
        for k in ("savings_goals", "future_commitments", "recurring_schedules", "income_schedules", "confirmed_additional_income", "future_income")
        for item in _cfg_seq(cfg, k)
        if isinstance(item, dict)
        and ((_parse_iso_opt(item.get("confirmed_on") or item.get("created_on") or item.get("added_date")) or effective_as_of) <= effective_as_of)
        for ccy_s in [str(item.get("currency") or "").strip().upper()]
        if ccy_s
    }
    all_ccys = sorted(set(bal_snap_by_ccy) | set(hist_by_ccy) | set((sf_data.get("currencies") or {})) | cfg_ccys | set(val["inc_override_map"]) | set(val["shocks_map"]))
    is_single_currency = len(set(all_ccys) | seen_all_ccys | {acc.currency.upper() for acc in work_ds.accounts}) <= 1
    if ccy_filter:
        all_ccys = [ccy_filter] if ccy_filter in all_ccys else []

    travel_patterns: Dict[str, Dict[str, Any]] = {}
    if scenario_country or future_location_schedule or _cfg_seq(cfg, "future_locations") or _cfg_seq(cfg, "travel_trips"):
        tr_valid = _accept_report(travel_report, "travel_expenditure_analysis", "travel_report", reject_scope_keys=("account_id", "country", "income_cycle", "year", "start_date", "end_date", "trip_id"))
        tr_eff = tr_valid if tr_valid is not None else analyze_travel_expenditure(dataset, currency=ccy_filter, as_of_date=effective_as_of)
        travel_patterns = (tr_eff.get("integration") or {}).get("country_expenditure_patterns") or {}

    currencies_out: Dict[str, Any] = {}
    charts_out: Dict[str, Any] = {}

    for ccy in all_ccys:
        ccy_warnings: List[str] = []
        hist = hist_by_ccy.get(ccy) or _empty_hist_slot()
        bal_snap = bal_snap_by_ccy.get(ccy) or {"total_verified_cash": None, "physical_cash_balance": None, "bank_and_ewallet_balance": None, "balances_known": False, "all_active_balances_known": False, "known_accounts": [], "unknown_balance_accounts": []}

        held_adv, rec_dep = q2(hist["held_advances"]), q2(hist["received_deposits"])
        held_tot = q2(held_adv + rec_dep)
        dep_paid, recv_non_dep = q2(hist["deposits_paid_to_others"]), q2(hist["receivables_non_deposit"])
        pay_overdue = q2(sum((o["remaining_amount"] for o in hist["overdue_payables"]), D_ZERO))
        pay_dated = q2(sum((o["remaining_amount"] for o in hist["dated_payables"]), D_ZERO))
        pay_undated = q2(sum((o["remaining_amount"] for o in hist["undated_payables"]), D_ZERO))
        active_goals, tot_earmarked, tot_planned_sav = _evaluate_active_goals(
            goals_cfg,
            ccy=ccy,
            effective_as_of=effective_as_of,
            infl_valid=infl_valid,
            snapshot_as_of=dataset.canonical_snapshot_date or dataset.as_of_date,
        )

        total_cash: Optional[Decimal] = bal_snap["total_verified_cash"]
        start_spendable = q2(total_cash - held_tot) if total_cash is not None else None
        start_unallocated = q2(start_spendable - tot_earmarked) if start_spendable is not None else None
        if not bal_snap["balances_known"]:
            ccy_warnings.append(f"All active {ccy} accounts have unknown/uninitialized balances; starting cash is explicitly unknown (not assumed 0.00).")
        elif not bal_snap["all_active_balances_known"]:
            ccy_warnings.append(f"{len(bal_snap['unknown_balance_accounts'])} active {ccy} account(s) have unknown/uninitialized balances ({', '.join(a['display_name'] for a in bal_snap['unknown_balance_accounts'])}) and are excluded from verified starting cash.")
        if start_spendable is not None and start_unallocated is not None and start_unallocated < D_ZERO and tot_earmarked > D_ZERO:
            ccy_warnings.append(f"Existing earmarked savings ({money_str(tot_earmarked)} {ccy}) exceed spendable cash ({money_str(start_spendable)} {ccy}).")

        starting_position = {
            "data_kind": "actual", "balances_known": bal_snap["balances_known"], "all_active_balances_known": bal_snap["all_active_balances_known"],
            "total_active_cash_balance": money_str(total_cash) if total_cash is not None else None,
            "physical_cash_balance": money_str(bal_snap["physical_cash_balance"]) if bal_snap["physical_cash_balance"] is not None else None,
            "bank_and_ewallet_balance": money_str(bal_snap["bank_and_ewallet_balance"]) if bal_snap["bank_and_ewallet_balance"] is not None else None,
            "held_advances_for_others": money_str(held_adv), "received_refundable_deposits": money_str(rec_dep),
            "held_funds_for_others_excluded": money_str(held_tot),
            "starting_spendable_balance": money_str(start_spendable) if start_spendable is not None else None,
            "allocated_savings_earmarked": money_str(tot_earmarked),
            "unallocated_spendable_liquidity": money_str(start_unallocated) if start_unallocated is not None else None,
            "refundable_deposits_paid_to_others": money_str(dep_paid),
            "outstanding_receivables_non_deposit": money_str(recv_non_dep), "outstanding_receivables_total": money_str(q2(recv_non_dep + dep_paid)),
            "outstanding_payables_total": money_str(q2(pay_overdue + pay_dated + pay_undated)),
            "overdue_payables_total": money_str(pay_overdue), "dated_upcoming_payables_total": money_str(pay_dated), "undated_payables_total": money_str(pay_undated),
            "unknown_balance_accounts": bal_snap["unknown_balance_accounts"],
        }

        ccy_entries = hist["entries"]
        cyc_ctx, _ = _resolve_cycle_and_boundaries(ccy, ccy_entries, global_cycles, None, effective_as_of) if ccy_entries else (None, None)
        prior_full: List[Dict[str, Any]] = list(cyc_ctx["prior_full"]) if cyc_ctx else []
        active_is_complete = bool(cyc_ctx and cyc_ctx["active_meta"].get("is_complete") and cyc_ctx["active_meta"]["end_date"] <= effective_as_of)
        completed_full_all = (
            [*prior_full, cyc_ctx["active_meta"]]
            if (active_is_complete and not cyc_ctx["active_meta"].get("is_incomplete_first_cycle"))
            else prior_full
        )
        sf_ccy = (sf_data.get("currencies") or {}).get(ccy) or {}
        if sf_valid is not None and cyc_ctx is not None and (
            sf_ccy.get("status") == "target_cycle_not_found"
            or (sf_ccy.get("status") == "ok" and sf_ccy.get("target_cycle") not in (None, cyc_ctx["active_name"]))
        ):
            warnings.append(f"Rejected target-cycle-scoped spending_forecast_report for {ccy} ({sf_ccy.get('target_cycle') or sf_ccy.get('status')} != {cyc_ctx['active_name']}); recomputing.")
            sf_ccy = ((forecast_spending(work_ds, subscription_report=subs_data, currency=ccy).get("currencies") or {}).get(ccy)) or {}
        if sf_ccy.get("status") == "ok":
            nf = sf_ccy["next_full_cycle_forecast"]
            cycle_days = max(1, int(nf["estimated_days"]))
            base_dvar, low_dvar, high_dvar = to_decimal(nf.get("daily_variable_rate_expected") or D_ZERO), to_decimal(nf.get("daily_variable_rate_lower") or D_ZERO), to_decimal(nf.get("daily_variable_rate_upper") or D_ZERO)
            spend_source = "feature2_daily_variable_rate_plus_dated_schedules"
        else:
            cycle_days, base_dvar, low_dvar, high_dvar, spend_source = (cyc_ctx["cycle_days"] if cyc_ctx else 30), D_ZERO, D_ZERO, D_ZERO, "no_spending_history"

        spend_hist_status = "observed_spending_history" if hist["spending_tx_count"] > 0 else ("verified_zero_spending" if completed_full_all else "insufficient_spending_history")
        first_fc, horizon_end, cycle_windows, future_cycles = _build_cycle_windows(cyc_ctx=cyc_ctx, prior_full=completed_full_all, cfg=cfg, effective_as_of=effective_as_of, cycle_days=cycle_days, horizon_cycles=horizon_cycles, horizon_days=horizon_days)
        horizon_days_span = max(1, (horizon_end - effective_as_of).days)

        allow_info = _resolve_regular_allowance(ccy=ccy, prior_full_cycles=completed_full_all, active_cycle_name=None if active_is_complete else (cyc_ctx["active_name"] if cyc_ctx else None), reg_allow_by_cyc=hist["reg_allow_by_cyc"], reg_allow_count_by_cyc=hist["reg_allow_count_by_cyc"], inc_override_map=val["inc_override_map"], cfg=cfg, effective_as_of=effective_as_of, ccy_entries=ccy_entries, future_cycles=future_cycles, first_forecast_date=first_fc, horizon_end_date=horizon_end)
        ev_bundle = _collect_forecast_events_for_currency(ccy=ccy, effective_as_of=effective_as_of, first_forecast_date=first_fc, horizon_end_date=horizon_end, ccy_entries=ccy_entries, subs_ccy_block=(subs_data.get("currencies") or {}).get(ccy) or {}, hist_state=hist, cfg=cfg, essential_cats=essential_cats)
        all_base_events = sorted([*allow_info["events"], *ev_bundle["events"]], key=lambda e: (e.event_date, 0 if e.amount > D_ZERO else 1, e.classification, e.name))

        active_ctry = country.strip() if country else (max(sorted(hist["country_spend"].items()), key=lambda kv: kv[1])[0] if hist["country_spend"] else hist["latest_country"])
        mkt_lbl, mkt_data, _ = _select_market_for_budget(infl_valid, ccy=ccy, target_country=active_ctry)
        obs_infl_pct = (mkt_data.get("fixed_basket") or {}).get("personal_inflation_pct") if (mkt_data is not None and (mkt_data.get("coverage") or {}).get("status") != "insufficient_data") else None
        owner_infl_entry = val["owner_infl"].get(ccy)
        owner_infl_pct, owner_infl_cats = owner_infl_entry if owner_infl_entry is not None else (None, None)
        base_annual_infl = (owner_infl_pct / D_HUNDRED) if owner_infl_pct is not None else D_ZERO
        if owner_infl_cats is not None and hist["var_total_spend"] > D_ZERO:
            matched_cat_spend = sum((v for k, v in hist["var_cat_spend"].items() if k in owner_infl_cats), D_ZERO)
            owner_infl_var_share = min(_D_ONE, max(D_ZERO, safe_div(matched_cat_spend, hist["var_total_spend"], scale="0.0001") or D_ZERO))
        else:
            owner_infl_var_share = _D_ONE if owner_infl_cats is None else D_ZERO

        loc_day_rates, applied_loc_periods = _build_confirmed_location_map(cfg=cfg, future_location_schedule=future_location_schedule, travel_patterns=travel_patterns, ccy=ccy, first_forecast_date=first_fc, horizon_end_date=horizon_end, effective_as_of=effective_as_of, scenario_country=scenario_country, warnings=ccy_warnings, single_currency=is_single_currency)
        raw_ess_share = safe_div(hist["var_essential_spend"], hist["var_total_spend"], scale="0.0001") if hist["var_total_spend"] > D_ZERO else None
        ess_var_share = raw_ess_share if raw_ess_share is not None else Decimal("0.5000")
        rec_daily_burn = safe_div(sum((-e.amount for e in ev_bundle["events"] if e.classification in ("subscription", "recurring_commitment", "essential_commitment") and e.schedule_id), D_ZERO), Decimal(horizon_days_span), scale="0.0001") or D_ZERO

        uncertainty_notes = list(ccy_warnings)
        if not allow_info["income_known"]:
            uncertainty_notes.append("No verified regular allowance history or schedule in this currency; expected regular allowance is explicitly unknown (conservatively projected as 0.00).")
        if allow_info["partial_current_cycle_allowance"]:
            uncertainty_notes.append("Current cycle regular allowance received so far is below the historical regular level; no unconfirmed remainder payment was invented.")
        if allow_info["missing_current_cycle_allowance"]:
            uncertainty_notes.append("No regular allowance has been recorded in the active cycle yet; arrival date is not invented.")
        inc_stab = allow_info.get("income_stability_status", "regular")
        if inc_stab == "stopped":
            uncertainty_notes.append(
                "Regular allowance appears to have stopped across recent completed cycles; "
                "review 'no_additional_income' / 'allowance_stopped' downside scenarios before relying on future allowance."
            )
        elif inc_stab == "irregular":
            uncertainty_notes.append(
                "Regular allowance history shows irregular amounts or zero-allowance cycles; "
                "review 'reduced_allowance_50pct' and 'no_additional_income' downside scenarios."
            )
        if spend_hist_status == "insufficient_spending_history":
            uncertainty_notes.append("Insufficient spending history in this currency; variable spending is projected as 0.00.")
        elif spend_hist_status == "verified_zero_spending":
            uncertainty_notes.append("Completed cycles show verified zero personal spending; variable spending is 0.00.")
        if hist["dated_receivables"]:
            uncertainty_notes.append(f"{len(hist['dated_receivables'])} dated receivable(s) are included as uncertain expected receipts; see 'failed_reimbursement' scenario for conservative view without them.")
        if hist["overdue_receivables"]:
            uncertainty_notes.append(f"{len(hist['overdue_receivables'])} overdue receivable(s) were NOT assumed collected in future projections.")
        if hist["undated_payables"] or hist["undated_receivables"]:
            uncertainty_notes.append(f"Undated obligations disclosed separately (payables: {len(hist['undated_payables'])}, receivables: {len(hist['undated_receivables'])}); no payment dates were invented.")
        uncertainty_notes.extend(ev_bundle["shared_sub_notes"])
        uncertainty_notes.extend(hist["ob_limitations"])

        upcoming_ser = [{"date": ev.event_date.isoformat(), "amount": money_str(ev.amount), "currency": ev.currency, "classification": ev.classification, "name": ev.name, "source": ev.source, "is_confirmed": ev.is_confirmed, "is_essential": ev.is_essential, "personal_amount": money_str(ev.personal_amount) if ev.personal_amount is not None else None} for ev in all_base_events[:250]]

        if start_unallocated is None or start_spendable is None:
            net_ev_flow = q2(sum((e.amount for e in all_base_events), D_ZERO) - q2(base_dvar * Decimal(horizon_days_span)))
            currencies_out[ccy] = {
                "currency": ccy, "status": "unknown_starting_balance", "forecast_kind": "financial_position_and_runway",
                "horizon_cycles": horizon_cycles, "horizon_days": horizon_days_span, "cycle_days": cycle_days,
                "starting_position": starting_position, "expected_net_cashflow_over_horizon": money_str(net_ev_flow),
                "assumptions": {"expected_income_per_cycle": money_str(allow_info["expected_per_cycle"]) if allow_info["expected_per_cycle"] is not None else None, "income_known": allow_info["income_known"], "income_confirmed": allow_info["income_confirmed"], "income_source": allow_info["income_source"], "spending_source": spend_source, "spending_history_status": spend_hist_status, "uncertainty_notes": uncertainty_notes},
                "advisory_savings_schedule": {
                    "horizon_start_date": first_fc.isoformat(),
                    "horizon_end_date": horizon_end.isoformat(),
                    "cycle_days": cycle_days,
                    "uncertain_receipts_excluded_in_conservative": "0.00",
                    "conservative_total_safe_capacity": None,
                    "expected_total_safe_capacity": None,
                    "conservative_opportunities": [
                        {
                            "cycle_index": int(w["cycle_index"]),
                            "label": str(w["label"]),
                            "start_date": w["start_date"].isoformat(),
                            "contribution_date": w["end_date"].isoformat(),
                            "is_current_cycle_remainder": bool(w.get("is_current_cycle_remainder", False)),
                            "boundary_is_confirmed": bool(w.get("boundary_is_confirmed", False)),
                            "safe_capacity_floor": None,
                            "incremental_safe_capacity": None,
                            "planned_allocated": "0.00",
                        }
                        for w in cycle_windows
                    ],
                    "expected_opportunities": [],
                },
                "upcoming_events": upcoming_ser, "upcoming_events_total_count": len(all_base_events), "scenarios": {}, "what_if_scenarios": {}, "stress_tests": {},
            }
            continue

        shock_amt = val["shocks_map"].get(ccy, D_ZERO)
        eff_shock_date_disp = (
            val["shock_date"]
            if (val["shock_date"] is not None and first_fc <= val["shock_date"] <= horizon_end)
            else first_fc
        )
        if shock_amt > D_ZERO and val["shock_date"] is not None and val["shock_date"] != eff_shock_date_disp:
            uncertainty_notes.append(
                f"Specified unexpected_expenditure_date ({val['shock_date'].isoformat()}) lies outside forecast window "
                f"[{first_fc.isoformat()}, {horizon_end.isoformat()}]; applied on {eff_shock_date_disp.isoformat()}."
            )
        raw_low_r = safe_div(low_dvar, base_dvar, scale="0.0001") if base_dvar > D_ZERO else None
        raw_high_r = safe_div(high_dvar, base_dvar, scale="0.0001") if base_dvar > D_ZERO else None
        low_ratio = raw_low_r if raw_low_r is not None else Decimal("0.85")
        high_ratio = raw_high_r if raw_high_r is not None else Decimal("1.15")

        scen_ctry_rates = [to_decimal(p["daily_rate"]) for p in applied_loc_periods if not p.get("is_confirmed")]
        scen_ctry_base = scen_ctry_rates[0] if scen_ctry_rates else None

        def _sim(name: str, dvar: Decimal, ratio: Decimal, **kw: Any) -> Dict[str, Any]:
            eff_post_var = (scen_ctry_base * ratio).quantize(_D_Q4, rounding=ROUND_HALF_UP) if scen_ctry_base is not None else dvar
            return _simulate_cashflow_scenario(
                scenario_name=name, ccy=ccy, as_of=effective_as_of, starting_unallocated=start_unallocated,
                starting_earmarked_savings=tot_earmarked, cycle_windows=cycle_windows, first_forecast_date=first_fc,
                horizon_end_date=horizon_end, base_events=all_base_events, daily_var_rate=dvar, scenario_ratio=ratio,
                essential_var_share=ess_var_share, location_day_rates=loc_day_rates, spending_history_status=spend_hist_status,
                active_goals=active_goals, post_horizon_daily_burn=eff_post_var + rec_daily_burn, cycle_days_nominal=cycle_days, **kw,
            )

        base_drop_unc = not include_uncertain_receivables
        sc_expected = _sim("expected", base_dvar, _D_ONE, delay_allowance_days=delayed_income_days, shock_amount=shock_amt, shock_date=val["shock_date"], annual_inflation_rate=base_annual_infl, inflation_var_share=owner_infl_var_share, drop_uncertain_receipts=base_drop_unc)
        sc_lower = _sim("lower_spending", low_dvar, low_ratio, delay_allowance_days=delayed_income_days, shock_amount=shock_amt, shock_date=val["shock_date"], annual_inflation_rate=base_annual_infl, inflation_var_share=owner_infl_var_share, drop_uncertain_receipts=base_drop_unc)
        sc_higher = _sim("higher_spending", high_dvar, high_ratio, delay_allowance_days=delayed_income_days, shock_amount=shock_amt, shock_date=val["shock_date"], annual_inflation_rate=base_annual_infl, inflation_var_share=owner_infl_var_share, drop_uncertain_receipts=base_drop_unc)

        clean_base = delayed_income_days == 0 and shock_amt == D_ZERO
        has_unc_rec = any(e.classification in ("expected_reimbursement", "refundable_deposit_return") and e.amount > D_ZERO and not e.is_confirmed for e in all_base_events)
        has_travel = bool(loc_day_rates) or any(e.classification == "travel_expenditure" for e in all_base_events)

        wi_no_inc = _sim("no_additional_income", base_dvar, _D_ONE, drop_all_future_income=True, drop_uncertain_receipts=True, annual_inflation_rate=base_annual_infl, inflation_var_share=owner_infl_var_share, allocate_savings=False, detailed=False)
        wi_delay_days = delayed_income_days if delayed_income_days > 0 else 14
        wi_delay = sc_expected if (delayed_income_days > 0 and shock_amt == D_ZERO) else _sim(f"delayed_allowance_{wi_delay_days}d", base_dvar, _D_ONE, delay_allowance_days=wi_delay_days, annual_inflation_rate=base_annual_infl, inflation_var_share=owner_infl_var_share, drop_uncertain_receipts=base_drop_unc, detailed=False)
        wi_reduced = _sim("reduced_allowance", base_dvar, _D_ONE, allowance_scale=_D_ONE - val["allowance_reduction_pct"] / D_HUNDRED, annual_inflation_rate=base_annual_infl, inflation_var_share=owner_infl_var_share, drop_uncertain_receipts=base_drop_unc, detailed=False)
        wi_shock_amt = shock_amt if shock_amt > D_ZERO else q2(max(base_dvar * Decimal(cycle_days), D_ZERO) * Decimal("0.25"))
        wi_shock = sc_expected if (shock_amt > D_ZERO and delayed_income_days == 0) else _sim("unexpected_expenditure", base_dvar, _D_ONE, shock_amount=wi_shock_amt, shock_date=val["shock_date"], annual_inflation_rate=base_annual_infl, inflation_var_share=owner_infl_var_share, drop_uncertain_receipts=base_drop_unc, detailed=False)
        wi_travel = sc_expected if (clean_base and not has_travel) else _sim("increased_travel_costs", base_dvar, _D_ONE, travel_scale=_D_ONE + val["travel_cost_increase_pct"] / D_HUNDRED, annual_inflation_rate=base_annual_infl, inflation_var_share=owner_infl_var_share, drop_uncertain_receipts=base_drop_unc, detailed=False)
        wi_essential = _sim("increased_essential_expenditure", base_dvar, _D_ONE, essential_scale=_D_ONE + val["essential_cost_increase_pct"] / D_HUNDRED, annual_inflation_rate=base_annual_infl, inflation_var_share=owner_infl_var_share, drop_uncertain_receipts=base_drop_unc, detailed=False)
        wi_failed_reimb = sc_expected if (clean_base and (base_drop_unc or not has_unc_rec)) else _sim("failed_reimbursement", base_dvar, _D_ONE, drop_uncertain_receipts=True, annual_inflation_rate=base_annual_infl, inflation_var_share=owner_infl_var_share, detailed=False)
        sc_cons_sav = (
            sc_expected
            if (base_drop_unc or not has_unc_rec)
            else (
                wi_failed_reimb
                if clean_base
                else _sim(
                    "expected_without_uncertain_receipts",
                    base_dvar,
                    _D_ONE,
                    delay_allowance_days=delayed_income_days,
                    shock_amount=shock_amt,
                    shock_date=val["shock_date"],
                    annual_inflation_rate=base_annual_infl,
                    inflation_var_share=owner_infl_var_share,
                    drop_uncertain_receipts=True,
                    detailed=False,
                )
            )
        )
        shock_infl_pct = val["inflation_shock_pct"] if val["inflation_shock_pct"] is not None else Decimal("10")
        eff_shock_infl_pct = max(owner_infl_pct, shock_infl_pct) if owner_infl_pct is not None else shock_infl_pct
        eff_shock_infl = eff_shock_infl_pct / D_HUNDRED
        wi_reduced_50 = _sim("reduced_allowance_50pct", base_dvar, _D_ONE, allowance_scale=Decimal("0.50"), annual_inflation_rate=base_annual_infl, inflation_var_share=owner_infl_var_share, drop_uncertain_receipts=base_drop_unc, detailed=False)
        wi_infl = sc_expected if (clean_base and eff_shock_infl == base_annual_infl and owner_infl_var_share == _D_ONE) else _sim("inflation_shock", base_dvar, _D_ONE, annual_inflation_rate=eff_shock_infl, inflation_var_share=_D_ONE, drop_uncertain_receipts=base_drop_unc, detailed=False)

        # Scenario 106: Combined multi-factor stress test (rent increase + FX decline + late income) with ranked trough drivers
        combined_scenario_out: Optional[Dict[str, Any]] = None
        if isinstance(combined_scenario, dict) and combined_scenario:
            cs_rent = q2(combined_scenario.get("rent_increase_amount") or D_ZERO)
            cs_ess_pct = to_decimal(combined_scenario.get("essential_increase_pct") or D_ZERO)
            cs_fx_pct = to_decimal(combined_scenario.get("fx_decline_pct") or D_ZERO)
            cs_fx_affects = str(combined_scenario.get("fx_decline_affects") or "income").strip().lower()
            cs_delay_d = int(combined_scenario.get("delayed_income_days") or 0)
            cs_base = _sim("combined_baseline", base_dvar, _D_ONE, annual_inflation_rate=base_annual_infl, inflation_var_share=owner_infl_var_share, drop_uncertain_receipts=base_drop_unc, detailed=False)
            cs_rent_only = _sim("rent_increase_only", base_dvar, _D_ONE, rent_increase_amount=cs_rent, essential_scale=_D_ONE + cs_ess_pct / D_HUNDRED, annual_inflation_rate=base_annual_infl, inflation_var_share=owner_infl_var_share, drop_uncertain_receipts=base_drop_unc, detailed=False)
            cs_fx_only = _sim("fx_decline_only", base_dvar, _D_ONE, fx_decline_pct=cs_fx_pct, fx_decline_affects=cs_fx_affects, annual_inflation_rate=base_annual_infl, inflation_var_share=owner_infl_var_share, drop_uncertain_receipts=base_drop_unc, detailed=False)
            cs_delay_only = _sim("delayed_income_only", base_dvar, _D_ONE, delay_allowance_days=cs_delay_d, annual_inflation_rate=base_annual_infl, inflation_var_share=owner_infl_var_share, drop_uncertain_receipts=base_drop_unc, detailed=False)
            cs_joint = _sim("combined_stress", base_dvar, _D_ONE, rent_increase_amount=cs_rent, essential_scale=_D_ONE + cs_ess_pct / D_HUNDRED, fx_decline_pct=cs_fx_pct, fx_decline_affects=cs_fx_affects, delay_allowance_days=cs_delay_d, annual_inflation_rate=base_annual_infl, inflation_var_share=owner_infl_var_share, drop_uncertain_receipts=base_drop_unc, detailed=False)
            base_low = to_decimal(cs_base["lowest_projected_balance"])
            joint_low = to_decimal(cs_joint["lowest_projected_balance"])
            rent_imp = q2(base_low - to_decimal(cs_rent_only["lowest_projected_balance"]))
            fx_imp = q2(base_low - to_decimal(cs_fx_only["lowest_projected_balance"]))
            delay_imp = q2(base_low - to_decimal(cs_delay_only["lowest_projected_balance"]))
            total_trough_drop = q2(base_low - joint_low)
            interaction_imp = q2(total_trough_drop - (rent_imp + fx_imp + delay_imp))
            drivers = [
                {"driver": "rent_or_essential_increase", "lowest_balance_solo": cs_rent_only["lowest_projected_balance"], "trough_impact": money_str(rent_imp)},
                {"driver": "currency_decline", "lowest_balance_solo": cs_fx_only["lowest_projected_balance"], "trough_impact": money_str(fx_imp)},
                {"driver": "delayed_income", "lowest_balance_solo": cs_delay_only["lowest_projected_balance"], "trough_impact": money_str(delay_imp)},
            ]
            drivers.sort(key=lambda d: (-to_decimal(d["trough_impact"]), d["driver"]))
            combined_scenario_out = {
                "inputs": {
                    "rent_increase_amount": money_str(cs_rent),
                    "essential_increase_pct": str(cs_ess_pct),
                    "fx_decline_pct": str(cs_fx_pct),
                    "fx_decline_affects": cs_fx_affects,
                    "delayed_income_days": cs_delay_d,
                },
                "baseline_lowest_projected_balance": cs_base["lowest_projected_balance"],
                "combined_lowest_projected_balance": cs_joint["lowest_projected_balance"],
                "combined_lowest_balance_date": cs_joint["lowest_projected_balance_date"],
                "combined_shortfall_date": cs_joint["shortfall_date"],
                "combined_max_shortfall_amount": cs_joint["max_shortfall_amount"],
                "total_trough_impact": money_str(total_trough_drop),
                "interaction_effect": money_str(interaction_imp),
                "primary_trough_driver": drivers[0]["driver"] if drivers else None,
                "trough_drivers": drivers,
                "combined_summary": _wi_summary(cs_joint, {"scenario_kind": "combined_multi_factor"}),
            }

        # Scenario 107: Separate confirmed liquidity strictly from hypothetical uncertain deposit return
        hyp_dep_events: List[CashFlowEvent] = []
        if hypothetical_deposit_returns:
            for idx_hd, hd in enumerate(hypothetical_deposit_returns):
                if not isinstance(hd, dict):
                    continue
                hd_ccy = _norm_ccy(hd.get("currency") or ccy)
                if hd_ccy != ccy:
                    continue
                hd_d = _parse_iso_opt(hd.get("assumed_date") or hd.get("expected_date"))
                hd_amt = _safe_opt_money(hd.get("amount"))
                if hd_d is not None and hd_amt is not None and hd_amt > D_ZERO and first_fc <= hd_d <= horizon_end:
                    hyp_dep_events.append(
                        CashFlowEvent(
                            hd_d, hd_amt, ccy, "refundable_deposit_return",
                            str(hd.get("name") or f"Hypothetical Deposit Return {idx_hd + 1}"),
                            "hypothetical_deposit_return_scenario",
                            is_confirmed=True,
                            reference_id=str(hd.get("obligation_id") or f"hyp_dep_{idx_hd + 1}"),
                        )
                    )
        uncertain_dated_dep_tot = q2(
            sum(
                (e.amount for e in all_base_events if e.classification == "refundable_deposit_return" and not e.is_confirmed),
                D_ZERO,
            )
        )
        undated_dep_tot = q2(
            sum(
                (o["remaining_amount"] for o in hist["undated_receivables"] if o.get("obligation_type") == "deposit_recoverable"),
                D_ZERO,
            )
        )
        sc_hyp_dep = (
            _sim(
                "hypothetical_with_deposit_return",
                base_dvar,
                _D_ONE,
                delay_allowance_days=delayed_income_days,
                shock_amount=shock_amt,
                shock_date=val["shock_date"],
                annual_inflation_rate=base_annual_infl,
                inflation_var_share=owner_infl_var_share,
                drop_uncertain_receipts=False,
                extra_events=hyp_dep_events,
                detailed=False,
            )
            if (hyp_dep_events or uncertain_dated_dep_tot > D_ZERO)
            else None
        )
        deposit_return_comparison = {
            "confirmed_liquidity_excludes_uncertain_deposits": True,
            "uncertain_dated_deposit_returns_total": money_str(uncertain_dated_dep_tot),
            "undated_deposit_returns_total": money_str(undated_dep_tot),
            "confirmed_liquidity_only": _wi_summary(
                sc_cons_sav,
                {
                    "is_hypothetical": False,
                    "uncertain_receipts_excluded_total": sc_cons_sav["uncertain_receipts_excluded_total"],
                },
            ),
            "hypothetical_with_deposit_return": (
                _wi_summary(
                    sc_hyp_dep,
                    {
                        "is_hypothetical": True,
                        "assumed_deposit_events": [
                            {"date": e.event_date.isoformat(), "amount": money_str(e.amount), "name": e.name}
                            for e in hyp_dep_events
                        ],
                    },
                )
                if sc_hyp_dep is not None
                else None
            ),
        }

        wi_no_inc_low = _sim("no_additional_income_lower", low_dvar, low_ratio, drop_all_future_income=True, drop_uncertain_receipts=True, annual_inflation_rate=base_annual_infl, inflation_var_share=owner_infl_var_share, allocate_savings=False, detailed=False)
        wi_no_inc_high = _sim("no_additional_income_higher", high_dvar, high_ratio, drop_all_future_income=True, drop_uncertain_receipts=True, annual_inflation_rate=base_annual_infl, inflation_var_share=owner_infl_var_share, allocate_savings=False, detailed=False)
        for sc_obj, ni_obj in ((sc_expected, wi_no_inc), (sc_lower, wi_no_inc_low), (sc_higher, wi_no_inc_high)):
            sc_obj["runway_days_without_new_income"] = ni_obj["runway_days_without_new_income"]
            sc_obj["runway_cycles_without_new_income"] = ni_obj["runway_cycles_without_new_income"]
            sc_obj["runway_basis"] = ni_obj["runway_basis"]

        backtest = _run_financial_position_backtest(work_ds=work_ds, ccy=ccy, completed_full=completed_full_all, acct_bal_by_day=hist["acct_bal_by_day"], first_tx_before=hist["first_tx_before"], held_obs=hist["held_obs"], cyc_spend=hist["cyc_spend"], reg_allow_by_cyc=hist["reg_allow_by_cyc"], dataset_as_of=dataset.as_of_date)
        reconciliation = {
            "starting_spendable_reconciled": q2(total_cash - held_tot) == start_spendable,
            "unallocated_liquidity_reconciled": q2(start_spendable - tot_earmarked) == start_unallocated,
            "expected_ending_balance_reconciled": bool(sc_expected["reconciled"]),
            "all_invariants_reconciled": q2(total_cash - held_tot) == start_spendable and q2(start_spendable - tot_earmarked) == start_unallocated and bool(sc_expected["reconciled"]),
        }

        currencies_out[ccy] = {
            "currency": ccy, "status": "ok", "forecast_kind": "financial_position_and_runway",
            "horizon_cycles": horizon_cycles, "horizon_days": horizon_days_span, "horizon_start_date": first_fc.isoformat(), "horizon_end_date": horizon_end.isoformat(), "cycle_days": cycle_days,
            "starting_position": starting_position,
            "income_intelligence": {
                "expected_regular_allowance_per_cycle": money_str(allow_info["expected_per_cycle"]) if allow_info["expected_per_cycle"] is not None else None,
                "income_known": allow_info["income_known"], "income_confirmed": allow_info["income_confirmed"], "income_source": allow_info["income_source"],
                "allowance_change_detected": allow_info["allowance_change_detected"],
                "previous_allowance_level": money_str(allow_info["previous_allowance_level"]) if allow_info["previous_allowance_level"] is not None else None,
                "current_cycle_regular_allowance_received": money_str(allow_info["active_cycle_regular_allowance_received"]),
                "current_cycle_partial_allowance_detected": allow_info["partial_current_cycle_allowance"],
                "current_cycle_missing_allowance_detected": allow_info["missing_current_cycle_allowance"],
                "multi_allowance_completed_cycles": allow_info["multi_allowance_cycles"],
                "income_stability_status": allow_info.get("income_stability_status", "regular"),
                "allowance_variability_ratio": allow_info.get("allowance_variability_ratio"),
                "zero_allowance_completed_cycles": allow_info.get("zero_allowance_completed_cycles", []),
                "historical_inflows_separated": {k: money_str(q2(v)) for k, v in hist["inflows_all"].items()},
            },
            "obligations_disclosure": {
                "held_funds_excluded_from_future_outflows": money_str(held_tot),
                "overdue_payables_scheduled_immediately": [{"obligation_id": o["obligation_id"], "counterparty": o["counterparty"], "due_date": o["due_date"].isoformat(), "due_status": o["due_status"], "remaining_amount": money_str(o["remaining_amount"])} for o in hist["overdue_payables"]],
                "overdue_receivables_excluded_from_projection": [{"obligation_id": o["obligation_id"], "counterparty": o["counterparty"], "due_date": o["due_date"].isoformat(), "due_status": o["due_status"], "remaining_amount": money_str(o["remaining_amount"])} for o in hist["overdue_receivables"]],
                "undated_payables": [{"obligation_id": o["obligation_id"], "counterparty": o["counterparty"], "due_status": o["due_status"], "remaining_amount": money_str(o["remaining_amount"])} for o in hist["undated_payables"]],
                "undated_receivables": [{"obligation_id": o["obligation_id"], "counterparty": o["counterparty"], "due_status": o["due_status"], "remaining_amount": money_str(o["remaining_amount"])} for o in hist["undated_receivables"]],
                "unscheduled_shared_reimbursements": ev_bundle["unscheduled_reimbursements"],
                "historical_obligation_limitations": hist["ob_limitations"],
            },
            "inflation_and_geography": {
                "observed_historical_inflation_pct": obs_infl_pct, "observed_inflation_market": mkt_lbl,
                "observed_inflation_note": "Historical observed price change only; not automatically extrapolated as guaranteed future inflation.",
                "owner_future_inflation_assumption_pct": str(owner_infl_pct) if owner_infl_pct is not None else None,
                "owner_future_inflation_categories": sorted(owner_infl_cats) if owner_infl_cats is not None else None,
                "owner_future_inflation_variable_share": str(owner_infl_var_share),
                "inflation_shock_scenario_pct": str(eff_shock_infl_pct),
                "confirmed_future_location_periods": applied_loc_periods,
            },
            "runway_summary": {
                "current_unallocated_spendable_cash": money_str(start_unallocated),
                "current_spendable_cash_including_savings": money_str(start_spendable),
                "days_until_first_shortfall_expected": sc_expected["days_until_first_shortfall"],
                "first_shortfall_date_expected": sc_expected["shortfall_date"],
                "lowest_projected_balance_expected": sc_expected["lowest_projected_balance"],
                "lowest_projected_balance_date_expected": sc_expected["lowest_projected_balance_date"],
                "max_funding_shortfall_expected": sc_expected["max_shortfall_amount"],
                "runway_days_without_additional_income": wi_no_inc["runway_days_without_new_income"],
                "runway_basis_without_additional_income": wi_no_inc["runway_basis"],
                "runway_with_expected_income": sc_expected["runway_with_expected_income"],
                "projected_savings_contribution_capacity": sc_expected["projected_savings_contribution_capacity"],
                "ending_unallocated_balance_expected": sc_expected["final_projected_unallocated_liquidity"],
                "ending_spendable_cash_expected": sc_expected["final_projected_spendable_cash"],
                "ending_earmarked_savings_expected": sc_expected["final_projected_earmarked_savings"],
                "shortfall_contributors": sc_expected["shortfall_contributors"],
            },
            "assumptions": {
                "expected_income_per_cycle": money_str(allow_info["expected_per_cycle"]) if allow_info["expected_per_cycle"] is not None else None,
                "income_known": allow_info["income_known"], "income_source": allow_info["income_source"],
                "spending_source": spend_source, "spending_history_status": spend_hist_status,
                "measured_personal_inflation_pct": obs_infl_pct,
                "owner_future_inflation_pct": str(owner_infl_pct) if owner_infl_pct is not None else None,
                "extra_inflation_shock_pct": str(val["inflation_shock_pct"]) if val["inflation_shock_pct"] is not None else None,
                "planned_savings_contribution_per_cycle": money_str(tot_planned_sav),
                "delayed_income_days_applied": delayed_income_days,
                "unexpected_expenditure_applied": money_str(shock_amt),
                "unexpected_expenditure_date": eff_shock_date_disp.isoformat() if shock_amt > D_ZERO else None,
                "include_uncertain_receivables_in_expected": include_uncertain_receivables,
                "intraday_ordering_assumption": "outflows_before_inflows_conservative_check",
                "uncertainty_notes": uncertainty_notes,
            },
            "data_completeness": {
                "balances_known": bal_snap["balances_known"], "all_active_balances_known": bal_snap["all_active_balances_known"],
                "unknown_balance_account_count": len(bal_snap["unknown_balance_accounts"]), "completed_prior_full_cycles": len(completed_full_all),
                "income_known": allow_info["income_known"], "spending_history_status": spend_hist_status,
                "historical_obligation_limitations_count": len(hist["ob_limitations"]),
            },
            "deduplication_summary": {
                "skipped_already_posted_schedules": ev_bundle["skipped_posted"],
                "skipped_or_paid_commitments": ev_bundle["skipped_commitments"],
                "suppressed_duplicate_recurring": ev_bundle["suppressed_recurring"],
            },
            "upcoming_events": upcoming_ser, "upcoming_events_total_count": len(all_base_events), "upcoming_events_truncated": len(all_base_events) > len(upcoming_ser),
            "advisory_savings_schedule": {
                "horizon_start_date": first_fc.isoformat(),
                "horizon_end_date": horizon_end.isoformat(),
                "cycle_days": cycle_days,
                "uncertain_receipts_excluded_in_conservative": sc_cons_sav["uncertain_receipts_excluded_total"],
                "conservative_shortfall_date": sc_cons_sav["shortfall_date"],
                "conservative_total_safe_capacity": sc_cons_sav["projected_savings_contribution_capacity"],
                "expected_total_safe_capacity": sc_expected["projected_savings_contribution_capacity"],
                "conservative_opportunities": sc_cons_sav["advisory_savings_opportunities"],
                "expected_opportunities": sc_expected["advisory_savings_opportunities"],
            },
            "scenarios": {"expected": sc_expected, "lower_spending": sc_lower, "higher_spending": sc_higher},
            "what_if_scenarios": {
                "no_additional_income": _wi_summary(wi_no_inc, {"assumption": "zero_future_income_conservative"}, include_runway=True),
                "delayed_allowance": _wi_summary(wi_delay, {"delay_days": wi_delay_days, "income_delayed_beyond_horizon": wi_delay["income_delayed_beyond_horizon"]}),
                "reduced_allowance": _wi_summary(wi_reduced, {"reduction_pct": str(val["allowance_reduction_pct"])}),
                "unexpected_expenditure": _wi_summary(wi_shock, {"shock_amount": money_str(wi_shock_amt), "assumption_date": eff_shock_date_disp.isoformat()}),
                "increased_travel_costs": _wi_summary(wi_travel, {"increase_pct": str(val["travel_cost_increase_pct"])}),
                "increased_essential_expenditure": _wi_summary(wi_essential, {"increase_pct": str(val["essential_cost_increase_pct"])}),
                "failed_reimbursement": _wi_summary(wi_failed_reimb, {"uncertain_receipts_excluded_total": wi_failed_reimb["uncertain_receipts_excluded_total"]}),
                "inflation_shock": _wi_summary(wi_infl, {"annual_inflation_shock_pct": str(eff_shock_infl_pct)}),
                **(
                    {
                        "allowance_stopped": _wi_summary(wi_no_inc, {"assumption": "allowance_stopped_zero_future_income"}, include_runway=True),
                        "reduced_allowance_50pct": _wi_summary(wi_reduced_50, {"reduction_pct": "50"}),
                    }
                    if inc_stab in ("irregular", "stopped")
                    else {}
                ),
            },
            "combined_scenario": combined_scenario_out,
            "deposit_return_liquidity_comparison": deposit_return_comparison,
            "stress_tests": {
                "delayed_income": {
                    "delay_days": wi_delay_days, "cycle1_trough_balance": wi_delay["lowest_projected_balance"],
                    "lowest_balance_date": wi_delay["lowest_projected_balance_date"], "shortfall_date": wi_delay["shortfall_date"],
                    "max_shortfall_amount": wi_delay["max_shortfall_amount"], "income_delayed_beyond_horizon": wi_delay["income_delayed_beyond_horizon"],
                },
                "unexpected_expenditure": {
                    "shock_amount": money_str(wi_shock_amt), "assumption_date": eff_shock_date_disp.isoformat(),
                    "final_projected_balance": wi_shock["final_projected_balance"], "lowest_projected_balance": wi_shock["lowest_projected_balance"],
                    "shortfall_date": wi_shock["shortfall_date"], "max_shortfall_amount": wi_shock["max_shortfall_amount"],
                },
            },
            "historical_backtest": backtest, "reconciliation": reconciliation,
        }

        charts_out[ccy] = {
            "balance_projection_runway": {
                "chart_type": "line", "title": f"Projected Unallocated Cash Balance & Runway ({ccy})", "currency": ccy,
                "zero_reference_line": "0.00", "dates": [pt["date"] for pt in sc_expected["projection"]],
                "expected_balances": [pt["ending_balance"] for pt in sc_expected["projection"]],
                "lower_spending_balances": [pt["ending_balance"] for pt in sc_lower["projection"]],
                "higher_spending_balances": [pt["ending_balance"] for pt in sc_higher["projection"]],
                "expected_spendable_cash": [pt["projected_spendable_cash"] for pt in sc_expected["projection"]],
                "expected_earmarked_savings": [pt["projected_earmarked_savings"] for pt in sc_expected["projection"]],
            }
        }

    optional_consolidated = (
        _build_optional_consolidated_view(
            target_ccy=val["consolidation_currency"], currencies_out=currencies_out,
            raw_fx=fx_rates_override if fx_rates_override is not None else (cfg.get("fx_rates") or {}),
            effective_as_of=effective_as_of, fx_transfer_fee_pct=val["fx_transfer_fee_pct"],
        )
        if val["consolidation_currency"] is not None else None
    )

    return {
        "feature": "financial_forecasting", "status": "ok",
        "as_of_date": effective_as_of.isoformat(), "requested_as_of_date": requested_as_of.isoformat(),
        "dataset_verified_cutoff": dataset.as_of_date.isoformat(), "as_of_date_exceeds_dataset_cutoff": exceeds_cutoff,
        "filters": {
            "currency": ccy_filter,
            "country": country.strip() if country else None,
            "horizon_cycles": horizon_cycles,
            "horizon_days": horizon_days,
        },
        "distinction": "Projects future spendable & unallocated cash balance, dated cash flows, and financial runway (distinct from expense-only spending forecasts).",
        "estimate_disclaimer": "All financial forecasts, runway durations, and scenario projections are deterministic estimates based on verified canonical history and stated assumptions, not guarantees.",
        "currency_isolation": "strict_per_currency_no_automatic_cross_currency_offset",
        "warnings": warnings, "currencies": currencies_out,
        "optional_consolidated_view": optional_consolidated, "charts": charts_out,
    }
