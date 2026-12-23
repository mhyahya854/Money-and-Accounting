"""Feature 5 (Budget Recommendations) and Feature 8 (Financial Forecasting & Cash Runway).

Budget Recommendations:
- Generates advisory income-cycle budgets per currency from verified income, historical
  personal expenditure, cycle duration, essential commitments, recurring subscriptions,
  travel context, personal inflation, debt obligations due, and savings goals.
- Never automatically enforces limits or mutates canonical ledgers.

Financial Forecasting & Cash Runway:
- Explicitly distinct from Spending Forecasting: projects future cash balances,
  spendable liquidity (excluding held funds), earmarked savings, financial runway,
  and potential shortfalls across expected, lower-spending, and higher-spending
  scenarios plus delayed-income and unexpected-expenditure stress tests.
"""

from __future__ import annotations

from collections import defaultdict
from datetime import date, timedelta
from decimal import Decimal, ROUND_HALF_UP
from typing import Any, Dict, List, Optional

from ..money import money_str, to_decimal
from .dataset import (
    D_HUNDRED,
    D_ZERO,
    INCOME_TRANSACTION_TYPES,
    IntelligenceDataset,
    infer_income_cycles,
    median_decimal,
    pct,
    personal_item_weights,
    q2,
    safe_div,
)


def _extract_currency_inflation_pct(inflation_report: Optional[Dict[str, Any]], ccy: str) -> Optional[Decimal]:
    """Return latest measured personal inflation % for currency `ccy` ONLY if coverage is not insufficient."""
    if not inflation_report:
        return None
    rates: List[Decimal] = []
    for mkt in (inflation_report.get("markets") or {}).values():
        if str(mkt.get("currency") or "").upper() != ccy:
            continue
        cov_status = (mkt.get("coverage") or {}).get("status")
        if cov_status == "insufficient_data":
            continue
        raw_p = (mkt.get("fixed_basket") or {}).get("personal_inflation_pct")
        if raw_p is not None:
            rates.append(to_decimal(raw_p))
    if not rates:
        return None
    return median_decimal(rates)


def recommend_budgets(
    dataset: IntelligenceDataset,
    *,
    subscription_report: Optional[Dict[str, Any]] = None,
    inflation_report: Optional[Dict[str, Any]] = None,
    debt_report: Optional[Dict[str, Any]] = None,
    currency: Optional[str] = None,
    target_cycle: Optional[str] = None,
) -> Dict[str, Any]:
    """Feature 5 — Advisory Budget Recommendations per currency and category."""
    from .debt_goals import analyze_debts
    from .spending import _allocate_item_amounts
    from .subscriptions import analyze_subscriptions

    entries = dataset.filter_entries(currency=currency, include_historical=False)
    subs_data = subscription_report or analyze_subscriptions(dataset, currency=currency)
    debt_data = debt_report or analyze_debts(dataset, currency=currency)
    approved_cfg = dataset.config.get("approved_budgets") or {}
    goals_cfg = dataset.config.get("savings_goals") or []
    commitments_cfg = dataset.config.get("future_commitments") or []
    essential_cats = dataset.essential_categories()

    by_ccy_entries: Dict[str, List[Any]] = defaultdict(list)
    for e in entries:
        by_ccy_entries[e.tx.currency.upper()].append(e)

    currencies_out: Dict[str, Any] = {}
    charts_out: Dict[str, Any] = {}

    for ccy in sorted(by_ccy_entries):
        ccy_entries = by_ccy_entries[ccy]
        cycles = infer_income_cycles(ccy_entries)
        if not cycles:
            currencies_out[ccy] = {"currency": ccy, "status": "insufficient_data"}
            continue

        # Target active cycle
        active_cyc = cycles[-1]
        if target_cycle:
            m = [c for c in cycles if c["income_cycle"].lower() == target_cycle.strip().lower()]
            if m:
                active_cyc = m[0]
        active_name = active_cyc["income_cycle"]

        prior_completed = [c for c in cycles if c["is_complete"] and c["income_cycle"] != active_name]
        if prior_completed:
            med_days = median_decimal([Decimal(c["observed_days"]) for c in prior_completed])
            cycle_days = max(1, int(med_days.quantize(Decimal("1"), rounding=ROUND_HALF_UP))) if med_days else 30
        else:
            cycle_days = max(30, active_cyc["observed_days"])

        # Per-cycle verified income & per-cycle category personal net spending
        income_by_cyc: Dict[str, Decimal] = defaultdict(lambda: D_ZERO)
        cat_spend_by_cyc: Dict[str, Dict[str, Decimal]] = defaultdict(lambda: defaultdict(lambda: D_ZERO))
        all_cats_seen: set[str] = set()

        for e in ccy_entries:
            cyc = e.tx.income_cycle.strip()
            if e.tx.transaction_type in INCOME_TRANSACTION_TYPES:
                income_by_cyc[cyc] = q2(income_by_cyc[cyc] + q2(e.tx.verified_total))
                continue
            eff = dataset.spending_effect(e)
            if eff.movement_class != "spending":
                continue
            if e.tx.items:
                allocs = _allocate_item_amounts(eff.personal_net_spend, personal_item_weights(e.tx))
                for it, amt in zip(e.tx.items, allocs):
                    if amt == D_ZERO:
                        continue
                    cat = (it.category or e.tx.primary_category).strip()
                    cat_spend_by_cyc[cyc][cat] = q2(cat_spend_by_cyc[cyc][cat] + amt)
                    all_cats_seen.add(cat)
            else:
                cat = e.tx.primary_category.strip()
                cat_spend_by_cyc[cyc][cat] = q2(cat_spend_by_cyc[cyc][cat] + eff.personal_net_spend)
                all_cats_seen.add(cat)

        # Verified cycle income baseline (median across cycles with income, or active cycle income)
        inc_vals = [v for v in income_by_cyc.values() if v > D_ZERO]
        verified_cycle_income = q2(median_decimal(inc_vals)) if inc_vals else D_ZERO
        income_known = verified_cycle_income > D_ZERO

        # Measured personal inflation adjustment (only applied upward when > 0 and verified coverage exists)
        infl_pct = _extract_currency_inflation_pct(inflation_report, ccy)
        infl_mult = Decimal("1")
        if infl_pct is not None and infl_pct > D_ZERO:
            infl_mult = Decimal("1") + (infl_pct / D_HUNDRED)

        # Active recurring equivalents mapped to each subscription's actual category (prevents
        # double-counting non-Subscriptions recurring expenses like Rent/Gym under "Subscriptions")
        recurring_cycle_req_by_cat: Dict[str, Decimal] = defaultdict(lambda: D_ZERO)
        ccy_subs_list = ((subs_data.get("currencies") or {}).get(ccy, {}) or {}).get("subscriptions") or []
        for s in ccy_subs_list:
            if s.get("status") in (
                "missing_expected_renewal",
                "cancelled_confirmed",
                "ended_confirmed",
                "insufficient_evidence",
                "cadence_unverified",
            ):
                continue
            p_mo = s.get("personal_monthly_equivalent")
            if p_mo is None:
                continue
            s_cat = str(s.get("category") or "Subscriptions").strip() or "Subscriptions"
            s_cyc = q2(q2(p_mo) * Decimal(cycle_days) / Decimal("30"))
            if s_cyc > D_ZERO:
                recurring_cycle_req_by_cat[s_cat] = q2(recurring_cycle_req_by_cat[s_cat] + s_cyc)
                all_cats_seen.add(s_cat)

        # Debt repayments owed by owner due within next cycle_days (explicit due_date only;
        # held_for_others uses segregated third-party cash rather than new cycle income!)
        as_of = dataset.as_of_date
        due_horizon = as_of + timedelta(days=cycle_days)
        debt_repayment_due = D_ZERO
        ccy_debts = (debt_data.get("currencies") or {}).get(ccy, {}).get("obligations") or []
        for ob in ccy_debts:
            if ob["direction"] == "owner_owes" and ob["due_status"] in ("overdue", "due_today", "approaching_due", "scheduled"):
                if ob["due_date"] and date.fromisoformat(ob["due_date"]) <= due_horizon:
                    debt_repayment_due = q2(debt_repayment_due + q2(ob["remaining_amount"]))

        # Planned savings goal contributions in this currency
        savings_goal_target_contrib = D_ZERO
        for g in goals_cfg:
            if str(g.get("currency") or "").upper() != ccy:
                continue
            if g.get("planned_cycle_contribution") not in (None, ""):
                savings_goal_target_contrib = q2(savings_goal_target_contrib + q2(g["planned_cycle_contribution"]))

        # Known travel / future commitments falling inside current/next cycle window
        commit_by_cat: Dict[str, Decimal] = defaultdict(lambda: D_ZERO)
        for cm in commitments_cfg:
            if str(cm.get("currency") or "").upper() != ccy:
                continue
            try:
                exp_d = date.fromisoformat(str(cm["expected_date"]))
                amt = q2(cm["amount"])
            except Exception:
                continue
            if active_cyc["start_date"] <= exp_d <= due_horizon and amt > D_ZERO:
                c_cat = str(cm.get("category") or "Travel").strip()
                commit_by_cat[c_cat] = q2(commit_by_cat[c_cat] + amt)
                all_cats_seen.add(c_cat)

        # Include any categories present in owner-approved budgets
        ccy_approved_map: Dict[str, Any] = (
            approved_cfg.get(ccy) if isinstance(approved_cfg.get(ccy), dict) else {}
        )
        for k in ccy_approved_map:
            all_cats_seen.add(str(k).strip())

        # Compute baseline historical median per category across completed prior cycles (or active if none)
        hist_cycle_names = [c["income_cycle"] for c in prior_completed] if prior_completed else [active_name]
        raw_ess_recs: Dict[str, Decimal] = {}
        raw_disc_recs: Dict[str, Decimal] = {}

        for cat in sorted(all_cats_seen):
            vals = [cat_spend_by_cyc[cn].get(cat, D_ZERO) for cn in hist_cycle_names]
            non_zero = [v for v in vals if v > D_ZERO]
            med_cat = q2(median_decimal(vals) or D_ZERO)
            # If category appeared sporadically (e.g. Travel), use median across cycles or known commitment
            if med_cat == D_ZERO and non_zero:
                med_cat = q2(sum(non_zero, D_ZERO) / Decimal(len(hist_cycle_names)))

            rec_floor = recurring_cycle_req_by_cat.get(cat, D_ZERO)
            if cat == "Subscriptions":
                rec_val = max(med_cat, rec_floor)
                rec_val = q2(rec_val + commit_by_cat.get(cat, D_ZERO))
                raw_ess_recs[cat] = rec_val  # Recurring commitments prioritized before discretionary
            elif cat in essential_cats:
                rec_val = max(q2(med_cat * infl_mult), rec_floor) + commit_by_cat.get(cat, D_ZERO)
                raw_ess_recs[cat] = q2(rec_val)
            else:
                rec_val = q2(max(med_cat, rec_floor) + commit_by_cat.get(cat, D_ZERO))
                raw_disc_recs[cat] = rec_val

        # Fit discretionary recommendations gently within income after essentials + debt + savings goals
        ess_total = q2(sum(raw_ess_recs.values(), D_ZERO))
        disc_raw_total = q2(sum(raw_disc_recs.values(), D_ZERO))
        reserved_non_spend = q2(debt_repayment_due + savings_goal_target_contrib)
        discretionary_scale = Decimal("1")
        income_tradeoff_note: Optional[str] = None

        if income_known:
            available_for_disc = q2(verified_cycle_income - ess_total - reserved_non_spend)
            if available_for_disc < D_ZERO:
                discretionary_scale = Decimal("0.50")
                income_tradeoff_note = (
                    f"Essential commitments ({money_str(ess_total)}), debt due ({money_str(debt_repayment_due)}), "
                    f"and planned savings ({money_str(savings_goal_target_contrib)}) exceed verified cycle income "
                    f"({money_str(verified_cycle_income)} {ccy}); discretionary recommendations reduced by 50% for review."
                )
            elif disc_raw_total > available_for_disc and disc_raw_total > D_ZERO:
                discretionary_scale = (available_for_disc / disc_raw_total).quantize(
                    Decimal("0.0001"), rounding=ROUND_HALF_UP
                )
                income_tradeoff_note = (
                    f"Discretionary proposals scaled to {pct(available_for_disc, disc_raw_total)}% of historical "
                    f"spending to stay within verified cycle income ({money_str(verified_cycle_income)} {ccy}) "
                    "while protecting essentials, debts due, and savings goals."
                )

        categories_out: List[Dict[str, Any]] = []
        tot_recommended = D_ZERO
        tot_effective = D_ZERO
        tot_actual = D_ZERO
        tot_overspent = D_ZERO

        for cat in sorted(all_cats_seen):
            if cat in raw_ess_recs:
                rec_amt = raw_ess_recs[cat]
                tier = "committed_subscription" if cat == "Subscriptions" else "essential"
            else:
                rec_amt = q2(raw_disc_recs.get(cat, D_ZERO) * discretionary_scale)
                tier = "discretionary"

            approved_amt = q2(ccy_approved_map[cat]) if cat in ccy_approved_map and ccy_approved_map[cat] is not None else None
            eff_budget = approved_amt if approved_amt is not None else rec_amt
            actual_amt = q2(cat_spend_by_cyc[active_name].get(cat, D_ZERO))
            remaining_amt = max(D_ZERO, q2(eff_budget - actual_amt))
            overspent_amt = max(D_ZERO, q2(actual_amt - eff_budget))
            util_pct = pct(actual_amt, eff_budget) if eff_budget > D_ZERO else (Decimal("100.00") if actual_amt > D_ZERO else D_ZERO)

            if eff_budget == D_ZERO and actual_amt == D_ZERO:
                continue
            if overspent_amt > D_ZERO:
                st = "overspent"
            elif util_pct is not None and util_pct >= Decimal("85"):
                st = "near_limit"
            else:
                st = "on_track"

            tot_recommended = q2(tot_recommended + rec_amt)
            tot_effective = q2(tot_effective + eff_budget)
            tot_actual = q2(tot_actual + actual_amt)
            tot_overspent = q2(tot_overspent + overspent_amt)

            categories_out.append(
                {
                    "category": cat,
                    "priority_tier": tier,
                    "recommended_budget": money_str(rec_amt),
                    "owner_approved_budget": money_str(approved_amt) if approved_amt is not None else None,
                    "effective_budget": money_str(eff_budget),
                    "actual_spend": money_str(actual_amt),
                    "remaining_budget": money_str(remaining_amt),
                    "overspent_amount": money_str(overspent_amt),
                    "utilization_pct": str(util_pct) if util_pct is not None else None,
                    "status": st,
                }
            )

        categories_out.sort(key=lambda c: (-q2(c["effective_budget"]), c["category"]))
        proj_savings_cap = max(D_ZERO, q2(verified_cycle_income - tot_effective - debt_repayment_due)) if income_known else None

        currencies_out[ccy] = {
            "currency": ccy,
            "status": "ok",
            "advisory_only": True,
            "target_cycle": active_name,
            "income_cycle_days": cycle_days,
            "verified_cycle_income": money_str(verified_cycle_income) if income_known else None,
            "income_known": income_known,
            "personal_inflation_applied_pct": str(infl_pct) if (infl_pct is not None and infl_pct > D_ZERO) else None,
            "debt_repayments_due_in_cycle": money_str(debt_repayment_due),
            "planned_savings_goal_contributions": money_str(savings_goal_target_contrib),
            "projected_savings_capacity": money_str(proj_savings_cap) if proj_savings_cap is not None else None,
            "tradeoff_note": income_tradeoff_note,
            "totals": {
                "total_recommended_budget": money_str(tot_recommended),
                "total_effective_budget": money_str(tot_effective),
                "total_actual_spend": money_str(tot_actual),
                "total_remaining_budget": money_str(max(D_ZERO, q2(tot_effective - tot_actual))),
                "total_overspent": money_str(tot_overspent),
            },
            "categories": categories_out,
        }

        charts_out[ccy] = {
            "budget_progress": {
                "chart_type": "progress_bars",
                "title": f"Budget Progress — {active_name} ({ccy})",
                "currency": ccy,
                "advisory_only": True,
                "labels": [c["category"] for c in categories_out],
                "actual_values": [c["actual_spend"] for c in categories_out],
                "budget_values": [c["effective_budget"] for c in categories_out],
                "recommended_values": [c["recommended_budget"] for c in categories_out],
                "remaining_values": [c["remaining_budget"] for c in categories_out],
                "overspent_values": [c["overspent_amount"] for c in categories_out],
                "statuses": [c["status"] for c in categories_out],
            }
        }

    return {
        "feature": "budget_recommendations",
        "as_of_date": dataset.as_of_date.isoformat(),
        "advisory_only": True,
        "note": "Recommendations are advisory proposals only and never impose limits or modify accounting records.",
        "currencies": currencies_out,
        "charts": charts_out,
    }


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
