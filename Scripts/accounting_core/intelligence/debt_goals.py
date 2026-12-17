"""Feature 9 (Debt Intelligence) and Feature 10 (Savings Goals).

Debt Intelligence extends canonical `ObligationRecord` tracking across:
- Money owed to owner vs owed by owner
- Loans, advances held, reimbursements, shared subscriptions, refundable deposits
- Partial repayments, written-off, forfeited, and treats
- Explicit optional due dates: NEVER marks an obligation overdue when due_date is unknown!

Savings Goals manages owner-defined targets in prospective config (`intelligence_config.json`),
enforces strict non-double-allocation against spendable cash (excluding funds held for others),
and links goal repricing and budget/forecast feasibility cleanly.
"""

from __future__ import annotations

import math
from collections import defaultdict
from datetime import date, timedelta
from decimal import Decimal
from typing import Any, Dict, List, Optional, Tuple

from ..constants import CLOSED_OBLIGATION_STATUSES
from ..money import money_str
from ..paths import ProjectPaths
from .dataset import (
    D_ZERO,
    HELD_FUNDS_OBLIGATION_TYPES,
    IntelligenceDataset,
    PAYABLE_OBLIGATION_TYPES,
    RECEIVABLE_OBLIGATION_TYPES,
    load_intelligence_config,
    normalize_key,
    pct,
    q2,
    save_intelligence_config,
)

_OBLIGATION_CATEGORY_LABEL = {
    "receivable_shared": "reimbursement_receivable",
    "subscription_shared": "shared_subscription_receivable",
    "loan_receivable": "loan_lent",
    "deposit_recoverable": "refundable_deposit_paid",
    "payable_shared": "reimbursement_payable",
    "loan_payable": "loan_borrowed",
    "advance_held": "advance_held_for_others",
    "deposit_repayable": "refundable_deposit_held",
    "treat": "treat_no_repayment",
}


def _evaluate_due_status(
    status: str, due_date_str: Optional[str], as_of: date, approaching_days: int
) -> Tuple[str, Optional[int]]:
    """Return `(due_status, days_delta)` where overdue is ONLY set when a verified due_date exists."""
    if status in CLOSED_OBLIGATION_STATUSES:
        return "closed", None
    if not due_date_str:
        return "due_date_unknown", None
    due_d = date.fromisoformat(due_date_str)
    delta = (due_d - as_of).days
    if delta < 0:
        return "overdue", abs(delta)
    if delta == 0:
        return "due_today", 0
    if delta <= approaching_days:
        return "approaching_due", delta
    return "scheduled", delta


def analyze_debts(
    dataset: IntelligenceDataset,
    *,
    currency: Optional[str] = None,
    counterparty: Optional[str] = None,
    as_of_date: Optional[date] = None,
    approaching_days: int = 7,
    include_closed: bool = True,
) -> Dict[str, Any]:
    """Feature 9 — Comprehensive Debt & Obligation Intelligence strictly separated by currency."""
    as_of = as_of_date or dataset.as_of_date
    entries = dataset.filter_entries(currency=currency, include_historical=False)
    cp_filter = counterparty.strip().lower() if counterparty else None

    by_ccy: Dict[str, Dict[str, Any]] = {}

    def _ensure_ccy(ccy: str) -> Dict[str, Any]:
        if ccy not in by_ccy:
            by_ccy[ccy] = {
                "currency": ccy,
                "owed_to_owner_open": D_ZERO,
                "owner_owes_open": D_ZERO,
                "held_funds_for_others_open": D_ZERO,
                "overdue_receivables": D_ZERO,
                "overdue_payables": D_ZERO,
                "settled_total": D_ZERO,
                "forfeited_total": D_ZERO,
                "written_off_total": D_ZERO,
                "by_category": defaultdict(
                    lambda: {
                        "original_total": D_ZERO,
                        "settled_total": D_ZERO,
                        "remaining_total": D_ZERO,
                        "forfeited_total": D_ZERO,
                        "written_off_total": D_ZERO,
                        "open_count": 0,
                        "closed_count": 0,
                        "overdue_count": 0,
                    }
                ),
                "by_counterparty": defaultdict(
                    lambda: {
                        "owed_to_owner": D_ZERO,
                        "owner_owes": D_ZERO,
                        "held_for_counterparty": D_ZERO,
                        "overdue_to_owner": D_ZERO,
                        "overdue_by_owner": D_ZERO,
                        "obligation_ids": [],
                    }
                ),
                "obligations": [],
            }
        return by_ccy[ccy]

    for e in entries:
        tx = e.tx
        for ob in tx.obligations:
            ob.refresh_status()
            if cp_filter and ob.counterparty.strip().lower() != cp_filter:
                continue
            ccy = ob.currency.upper()
            if currency and ccy != currency.upper():
                continue

            is_closed = ob.status in CLOSED_OBLIGATION_STATUSES
            if not include_closed and is_closed:
                continue

            slot = _ensure_ccy(ccy)
            due_status, days_delta = _evaluate_due_status(ob.status, ob.due_date, as_of, approaching_days)
            cat_label = _OBLIGATION_CATEGORY_LABEL.get(ob.obligation_type, ob.obligation_type)

            if ob.obligation_type in RECEIVABLE_OBLIGATION_TYPES:
                direction = "owed_to_owner"
            elif ob.obligation_type in HELD_FUNDS_OBLIGATION_TYPES:
                direction = "held_for_others"
            elif ob.obligation_type in PAYABLE_OBLIGATION_TYPES:
                direction = "owner_owes"
            else:
                direction = "no_repayment"

            rem = ob.remaining_amount
            slot["settled_total"] = q2(slot["settled_total"] + ob.settled_amount)
            slot["forfeited_total"] = q2(slot["forfeited_total"] + ob.forfeited_amount)
            slot["written_off_total"] = q2(slot["written_off_total"] + ob.written_off_amount)

            cat_slot = slot["by_category"][cat_label]
            cat_slot["original_total"] = q2(cat_slot["original_total"] + ob.original_amount)
            cat_slot["settled_total"] = q2(cat_slot["settled_total"] + ob.settled_amount)
            cat_slot["remaining_total"] = q2(cat_slot["remaining_total"] + rem)
            cat_slot["forfeited_total"] = q2(cat_slot["forfeited_total"] + ob.forfeited_amount)
            cat_slot["written_off_total"] = q2(cat_slot["written_off_total"] + ob.written_off_amount)
            if is_closed:
                cat_slot["closed_count"] += 1
            else:
                cat_slot["open_count"] += 1
            if due_status == "overdue":
                cat_slot["overdue_count"] += 1

            cp_slot = slot["by_counterparty"][ob.counterparty]
            cp_slot["obligation_ids"].append(ob.obligation_id)

            if not is_closed and rem > D_ZERO:
                if direction == "owed_to_owner":
                    slot["owed_to_owner_open"] = q2(slot["owed_to_owner_open"] + rem)
                    cp_slot["owed_to_owner"] = q2(cp_slot["owed_to_owner"] + rem)
                    if due_status == "overdue":
                        slot["overdue_receivables"] = q2(slot["overdue_receivables"] + rem)
                        cp_slot["overdue_to_owner"] = q2(cp_slot["overdue_to_owner"] + rem)
                elif direction == "owner_owes":
                    slot["owner_owes_open"] = q2(slot["owner_owes_open"] + rem)
                    cp_slot["owner_owes"] = q2(cp_slot["owner_owes"] + rem)
                    if due_status == "overdue":
                        slot["overdue_payables"] = q2(slot["overdue_payables"] + rem)
                        cp_slot["overdue_by_owner"] = q2(cp_slot["overdue_by_owner"] + rem)
                elif direction == "held_for_others":
                    slot["held_funds_for_others_open"] = q2(slot["held_funds_for_others_open"] + rem)
                    cp_slot["held_for_counterparty"] = q2(cp_slot["held_for_counterparty"] + rem)
                    if due_status == "overdue":
                        slot["overdue_payables"] = q2(slot["overdue_payables"] + rem)
                        cp_slot["overdue_by_owner"] = q2(cp_slot["overdue_by_owner"] + rem)

            slot["obligations"].append(
                {
                    "obligation_id": ob.obligation_id,
                    "obligation_type": ob.obligation_type,
                    "debt_category": cat_label,
                    "direction": direction,
                    "counterparty": ob.counterparty,
                    "currency": ccy,
                    "original_amount": money_str(ob.original_amount),
                    "settled_amount": money_str(ob.settled_amount),
                    "forfeited_amount": money_str(ob.forfeited_amount),
                    "written_off_amount": money_str(ob.written_off_amount),
                    "remaining_amount": money_str(rem),
                    "status": ob.status,
                    "due_date": ob.due_date,
                    "due_status": due_status,
                    "days_overdue": days_delta if due_status == "overdue" else None,
                    "days_until_due": days_delta if due_status in ("due_today", "approaching_due", "scheduled") else None,
                    "original_transaction": e.source_ref(),
                    "repayment_history": [s.to_dict() for s in ob.settlements],
                    "summary_text": ob.render_status_text(),
                }
            )

    currencies_out: Dict[str, Any] = {}
    charts_out: Dict[str, Any] = {}

    for ccy in sorted(by_ccy):
        slot = by_ccy[ccy]
        net_debt_pos = q2(slot["owed_to_owner_open"] - slot["owner_owes_open"] - slot["held_funds_for_others_open"])
        cat_ser = {
            k: {
                "original_total": money_str(v["original_total"]),
                "settled_total": money_str(v["settled_total"]),
                "remaining_total": money_str(v["remaining_total"]),
                "forfeited_total": money_str(v["forfeited_total"]),
                "written_off_total": money_str(v["written_off_total"]),
                "open_count": v["open_count"],
                "closed_count": v["closed_count"],
                "overdue_count": v["overdue_count"],
            }
            for k, v in sorted(slot["by_category"].items())
        }
        cp_ser = [
            {
                "counterparty": cp_name,
                "owed_to_owner": money_str(v["owed_to_owner"]),
                "owner_owes": money_str(v["owner_owes"]),
                "held_for_counterparty": money_str(v["held_for_counterparty"]),
                "net_for_owner": money_str(q2(v["owed_to_owner"] - v["owner_owes"] - v["held_for_counterparty"])),
                "overdue_to_owner": money_str(v["overdue_to_owner"]),
                "overdue_by_owner": money_str(v["overdue_by_owner"]),
                "obligation_ids": v["obligation_ids"],
            }
            for cp_name, v in sorted(slot["by_counterparty"].items())
        ]
        due_rank = {"overdue": 0, "due_today": 1, "approaching_due": 2, "scheduled": 3, "due_date_unknown": 4, "closed": 5}
        obs_sorted = sorted(
            slot["obligations"],
            key=lambda o: (due_rank.get(o["due_status"], 9), o["due_date"] or "9999-12-31", o["obligation_id"]),
        )
        overdue_list = [o for o in obs_sorted if o["due_status"] == "overdue"]
        approaching_list = [o for o in obs_sorted if o["due_status"] in ("due_today", "approaching_due")]

        currencies_out[ccy] = {
            "currency": ccy,
            "summary": {
                "owed_to_owner_open": money_str(slot["owed_to_owner_open"]),
                "owner_owes_open": money_str(slot["owner_owes_open"]),
                "held_funds_for_others_open": money_str(slot["held_funds_for_others_open"]),
                "net_position_for_owner": money_str(net_debt_pos),
                "overdue_receivables": money_str(slot["overdue_receivables"]),
                "overdue_payables": money_str(slot["overdue_payables"]),
                "settled_total": money_str(slot["settled_total"]),
                "forfeited_total": money_str(slot["forfeited_total"]),
                "written_off_total": money_str(slot["written_off_total"]),
                "overdue_count": len(overdue_list),
                "approaching_or_due_today_count": len(approaching_list),
            },
            "by_category": cat_ser,
            "by_counterparty": cp_ser,
            "overdue_obligations": overdue_list,
            "approaching_obligations": approaching_list,
            "obligations": obs_sorted,
        }

        charts_out[ccy] = {
            "debt_position_summary": {
                "chart_type": "bar",
                "title": f"Debt & Obligation Position ({ccy})",
                "currency": ccy,
                "labels": ["Owed to Owner", "Owner Owes", "Held Funds (Others)", "Overdue Receivables", "Overdue Payables"],
                "values": [
                    money_str(slot["owed_to_owner_open"]),
                    money_str(slot["owner_owes_open"]),
                    money_str(slot["held_funds_for_others_open"]),
                    money_str(slot["overdue_receivables"]),
                    money_str(slot["overdue_payables"]),
                ],
            }
        }

    return {
        "feature": "debt_intelligence",
        "as_of_date": as_of.isoformat(),
        "approaching_window_days": approaching_days,
        "overdue_rule": "Only obligations with an explicit verified due_date < as_of_date are marked overdue; unknown due dates are never overdue.",
        "currencies": currencies_out,
        "charts": charts_out,
    }


def validate_goal_allocations(
    goals: List[Dict[str, Any]], spendable_cash_by_ccy: Dict[str, Decimal]
) -> Tuple[bool, List[str], Dict[str, Decimal]]:
    """Enforce that allocated savings across goals in any currency NEVER exceed spendable cash."""
    alloc_by_ccy: Dict[str, Decimal] = defaultdict(lambda: D_ZERO)
    seen_ids: set[str] = set()
    errors: List[str] = []
    for g in goals:
        gid = str(g.get("goal_id") or normalize_key(g.get("name"))).strip()
        if not gid:
            errors.append("Savings goal missing 'goal_id' / 'name'.")
            continue
        if gid in seen_ids:
            errors.append(f"Duplicate savings goal_id '{gid}'.")
        seen_ids.add(gid)
        ccy = str(g.get("currency") or "").upper().strip()
        if not ccy:
            errors.append(f"Savings goal '{gid}' missing currency.")
            continue
        target = q2(g["target_amount"])
        alloc = q2(g.get("allocated_amount") or D_ZERO)
        if target <= D_ZERO:
            errors.append(f"Savings goal '{gid}' target_amount must be positive, got {target}.")
        if alloc < D_ZERO:
            errors.append(f"Savings goal '{gid}' allocated_amount cannot be negative, got {alloc}.")
        if alloc > target:
            errors.append(f"Savings goal '{gid}' allocated_amount ({alloc}) exceeds target_amount ({target}).")
        alloc_by_ccy[ccy] = q2(alloc_by_ccy[ccy] + alloc)

    for ccy, total_alloc in sorted(alloc_by_ccy.items()):
        avail = max(D_ZERO, q2(spendable_cash_by_ccy.get(ccy, D_ZERO)))
        if total_alloc > avail:
            errors.append(
                f"Over-allocation in {ccy}: total allocated savings ({money_str(total_alloc)} {ccy}) "
                f"exceeds available spendable balance ({money_str(avail)} {ccy}, excluding held funds). "
                "The same funds cannot be allocated to multiple goals."
            )
    return len(errors) == 0, errors, dict(alloc_by_ccy)


def upsert_savings_goal(
    paths: ProjectPaths,
    dataset: IntelligenceDataset,
    goal: Dict[str, Any],
    *,
    approved: bool = False,
) -> Dict[str, Any]:
    """Create or update an owner-defined savings goal in prospective config with strict
    non-double-allocation validation against canonical spendable cash.
    """
    if not approved:
        raise PermissionError("Saving or allocating a savings goal requires explicit owner approval (`approved=True`).")
    cfg = load_intelligence_config(paths)
    goals = [dict(g) for g in (cfg.get("savings_goals") or [])]

    gid = str(goal.get("goal_id") or normalize_key(goal.get("name"))).strip()
    if not gid:
        raise ValueError("Savings goal requires a non-empty 'name' or 'goal_id'.")
    ccy = str(goal["currency"]).upper().strip()
    target = q2(goal["target_amount"])
    alloc = q2(goal.get("allocated_amount") or D_ZERO)
    target_date_str = str(goal["target_date"]).strip() if goal.get("target_date") else None
    if target_date_str:
        target_date_str = date.fromisoformat(target_date_str).isoformat()

    planned_contrib_val: Optional[Decimal] = None
    if goal.get("planned_cycle_contribution") not in (None, ""):
        planned_contrib_val = q2(goal["planned_cycle_contribution"])
        if planned_contrib_val <= D_ZERO:
            raise ValueError(f"Savings goal '{gid}' planned_cycle_contribution must be positive, got {planned_contrib_val}.")

    current_quote_val: Optional[Decimal] = None
    if goal.get("current_quote_amount") not in (None, ""):
        current_quote_val = q2(goal["current_quote_amount"])
        if current_quote_val <= D_ZERO:
            raise ValueError(f"Savings goal '{gid}' current_quote_amount must be positive, got {current_quote_val}.")

    normalized_goal: Dict[str, Any] = {
        "goal_id": gid,
        "name": str(goal.get("name") or gid),
        "currency": ccy,
        "target_amount": money_str(target),
        "original_target_amount": money_str(q2(goal.get("original_target_amount") or target)),
        "allocated_amount": money_str(alloc),
        "target_date": target_date_str,
        "planned_cycle_contribution": money_str(planned_contrib_val) if planned_contrib_val is not None else None,
        "linked_product_key": goal.get("linked_product_key") or None,
        "current_quote_amount": money_str(current_quote_val) if current_quote_val is not None else None,
        "priority": int(goal.get("priority") or 1),
        "notes": str(goal.get("notes") or ""),
    }

    replaced = False
    for idx, existing in enumerate(goals):
        if str(existing.get("goal_id") or normalize_key(existing.get("name"))) == gid:
            goals[idx] = normalized_goal
            replaced = True
            break
    if not replaced:
        goals.append(normalized_goal)

    ok, errs, alloc_map = validate_goal_allocations(goals, dataset.spendable_cash_by_currency())
    if not ok:
        raise ValueError("Savings goal validation failed: " + "; ".join(errs))

    cfg["savings_goals"] = goals
    cfg_path = save_intelligence_config(paths, cfg)
    return {
        "ok": True,
        "goal": normalized_goal,
        "allocated_totals_by_currency": {k: money_str(v) for k, v in alloc_map.items()},
        "config_path": paths.to_relative_posix(cfg_path),
    }


def analyze_savings_goals(
    dataset: IntelligenceDataset,
    *,
    inflation_report: Optional[Dict[str, Any]] = None,
    budget_report: Optional[Dict[str, Any]] = None,
    financial_forecast_report: Optional[Dict[str, Any]] = None,
    currency: Optional[str] = None,
    cycle_days_default: int = 30,
) -> Dict[str, Any]:
    """Feature 10 — Savings Goals progress, strict allocation integrity, repricing & completion projection."""
    as_of = dataset.as_of_date
    raw_goals = [dict(g) for g in (dataset.config.get("savings_goals") or [])]
    if currency:
        raw_goals = [g for g in raw_goals if str(g.get("currency") or "").upper() == currency.upper()]

    spendable_map = dataset.spendable_cash_by_currency()
    cash_map = dataset.currency_cash_balances(active_only=True)
    held_map = dataset.held_funds_by_currency()

    # Index goal repricing impacts from inflation report if provided
    repricing_by_gid: Dict[str, Dict[str, Any]] = {}
    if inflation_report:
        for gi in inflation_report.get("goal_repricing_impacts") or []:
            repricing_by_gid[str(gi["goal_id"])] = gi

    alloc_ok, alloc_errors, alloc_totals = validate_goal_allocations(raw_goals, spendable_map)

    by_ccy_goals: Dict[str, List[Dict[str, Any]]] = defaultdict(list)
    for g in raw_goals:
        ccy = str(g.get("currency") or "").upper()
        if not ccy:
            continue
        gid = str(g.get("goal_id") or normalize_key(g.get("name")))
        name = str(g.get("name") or gid)
        target = q2(g["target_amount"])
        orig_target = q2(g.get("original_target_amount") or target)
        allocated = q2(g.get("allocated_amount") or D_ZERO)
        target_date_str = g.get("target_date") or None
        planned_contrib = (
            q2(g["planned_cycle_contribution"])
            if g.get("planned_cycle_contribution") not in (None, "")
            else None
        )

        # Effective repriced target (informational only — never silently alters owner's approved target)
        repr_info = repricing_by_gid.get(gid)
        if repr_info:
            repriced_target = q2(repr_info["revised_target"])
            repricing_source = repr_info["repricing_source"]
        elif g.get("current_quote_amount") not in (None, ""):
            repriced_target = q2(g["current_quote_amount"])
            repricing_source = "owner_supplied_quote"
        else:
            repriced_target = target
            repricing_source = "approved_target"

        remaining = max(D_ZERO, q2(target - allocated))
        remaining_repriced = max(D_ZERO, q2(repriced_target - allocated))
        progress = pct(allocated, target) if target > D_ZERO else D_ZERO

        # Cycle duration from budget or forecast if available
        cyc_days = cycle_days_default
        budget_surplus: Optional[Decimal] = None
        if budget_report:
            b_ccy = (budget_report.get("currencies") or {}).get(ccy)
            if b_ccy and b_ccy.get("status") == "ok":
                cyc_days = int(b_ccy.get("income_cycle_days") or cyc_days)
                if b_ccy.get("projected_savings_capacity") is not None:
                    budget_surplus = q2(b_ccy["projected_savings_capacity"])
        forecast_shortfall = False
        if financial_forecast_report:
            ff_ccy = (financial_forecast_report.get("currencies") or {}).get(ccy)
            if ff_ccy and ff_ccy.get("status") == "ok":
                exp_sc = (ff_ccy.get("scenarios") or {}).get("expected") or {}
                forecast_shortfall = bool(exp_sc.get("shortfall_date"))

        # Required contribution per cycle if target_date is defined
        req_contrib_per_cycle: Optional[Decimal] = None
        req_contrib_repriced: Optional[Decimal] = None
        cycles_until_deadline: Optional[int] = None
        if target_date_str:
            td = date.fromisoformat(target_date_str)
            days_left = (td - as_of).days
            if days_left > 0:
                cycles_until_deadline = max(1, days_left // cyc_days)
                req_contrib_per_cycle = q2(remaining / Decimal(cycles_until_deadline))
                req_contrib_repriced = q2(remaining_repriced / Decimal(cycles_until_deadline))
            else:
                cycles_until_deadline = 0
                req_contrib_per_cycle = remaining
                req_contrib_repriced = remaining_repriced

        # Estimated completion using planned contribution (or budget surplus as fallback labeled clearly)
        eff_contrib = planned_contrib
        contrib_basis = "owner_planned_contribution"
        if eff_contrib is None and budget_surplus is not None and budget_surplus > D_ZERO:
            eff_contrib = budget_surplus
            contrib_basis = "projected_budget_surplus"

        est_cycles: Optional[int] = None
        est_completion_date: Optional[str] = None
        est_cycles_repriced: Optional[int] = None
        est_completion_repriced: Optional[str] = None
        on_track: Optional[bool] = None

        if remaining == D_ZERO:
            est_cycles = 0
            est_completion_date = as_of.isoformat()
            on_track = True
        elif eff_contrib is not None and eff_contrib > D_ZERO:
            est_cycles = int(math.ceil(remaining / eff_contrib))
            est_date_obj = as_of + timedelta(days=est_cycles * cyc_days)
            est_completion_date = est_date_obj.isoformat()
            if target_date_str:
                on_track = est_date_obj <= date.fromisoformat(target_date_str)

        if remaining_repriced == D_ZERO:
            est_cycles_repriced = 0
            est_completion_repriced = as_of.isoformat()
        elif eff_contrib is not None and eff_contrib > D_ZERO:
            est_cycles_repriced = int(math.ceil(remaining_repriced / eff_contrib))
            est_completion_repriced = (as_of + timedelta(days=est_cycles_repriced * cyc_days)).isoformat()

        by_ccy_goals[ccy].append(
            {
                "goal_id": gid,
                "name": name,
                "currency": ccy,
                "priority": int(g.get("priority") or 1),
                "target_amount": money_str(target),
                "original_target_amount": money_str(orig_target),
                "repriced_target_amount": money_str(repriced_target),
                "repricing_source": repricing_source,
                "repricing_delta": money_str(q2(repriced_target - target)),
                "allocated_amount": money_str(allocated),
                "remaining_amount": money_str(remaining),
                "remaining_amount_if_repriced": money_str(remaining_repriced),
                "progress_pct": str(progress),
                "target_date": target_date_str,
                "cycles_until_target_date": cycles_until_deadline,
                "planned_cycle_contribution": money_str(planned_contrib) if planned_contrib is not None else None,
                "contribution_basis_used": contrib_basis if eff_contrib is not None else "none_specified",
                "required_contribution_per_cycle": (
                    money_str(req_contrib_per_cycle) if req_contrib_per_cycle is not None else None
                ),
                "required_contribution_per_cycle_if_repriced": (
                    money_str(req_contrib_repriced) if req_contrib_repriced is not None else None
                ),
                "estimated_cycles_remaining": est_cycles,
                "estimated_completion_date": est_completion_date,
                "estimated_cycles_remaining_if_repriced": est_cycles_repriced,
                "estimated_completion_date_if_repriced": est_completion_repriced,
                "on_track_for_target_date": on_track,
                "budget_projected_surplus_per_cycle": money_str(budget_surplus) if budget_surplus is not None else None,
                "forecast_shortfall_warning": forecast_shortfall,
                "notes": str(g.get("notes") or ""),
            }
        )

    currencies_out: Dict[str, Any] = {}
    charts_out: Dict[str, Any] = {}
    all_ccys = sorted(set(by_ccy_goals) | set(spendable_map))
    if currency:
        all_ccys = [c for c in all_ccys if c == currency.upper()]

    for ccy in all_ccys:
        glist = sorted(by_ccy_goals.get(ccy, []), key=lambda x: (x["priority"], x["name"]))
        tot_target = q2(sum((q2(g["target_amount"]) for g in glist), D_ZERO))
        tot_alloc = q2(alloc_totals.get(ccy, D_ZERO))
        tot_rem = q2(sum((q2(g["remaining_amount"]) for g in glist), D_ZERO))
        cash = q2(cash_map.get(ccy, D_ZERO))
        held = q2(held_map.get(ccy, D_ZERO))
        spendable = max(D_ZERO, q2(spendable_map.get(ccy, D_ZERO)))
        unallocated_spendable = q2(spendable - tot_alloc)
        over_alloc = max(D_ZERO, q2(tot_alloc - spendable))

        currencies_out[ccy] = {
            "currency": ccy,
            "allocation_integrity": {
                "valid": over_alloc == D_ZERO,
                "active_cash_balance": money_str(cash),
                "held_funds_excluded": money_str(held),
                "available_spendable_balance": money_str(spendable),
                "total_allocated_to_goals": money_str(tot_alloc),
                "unallocated_spendable_balance": money_str(unallocated_spendable),
                "over_allocated_amount": money_str(over_alloc),
            },
            "totals": {
                "goal_count": len(glist),
                "total_target": money_str(tot_target),
                "total_allocated": money_str(tot_alloc),
                "total_remaining": money_str(tot_rem),
                "overall_progress_pct": str(pct(tot_alloc, tot_target)) if tot_target > D_ZERO else None,
            },
            "goals": glist,
        }

        charts_out[ccy] = {
            "savings_goal_progress": {
                "chart_type": "progress_bars",
                "title": f"Savings Goals Progress ({ccy})",
                "currency": ccy,
                "labels": [g["name"] for g in glist],
                "allocated_values": [g["allocated_amount"] for g in glist],
                "remaining_values": [g["remaining_amount"] for g in glist],
                "target_values": [g["target_amount"] for g in glist],
                "repriced_target_values": [g["repriced_target_amount"] for g in glist],
                "progress_pcts": [g["progress_pct"] for g in glist],
            }
        }

    return {
        "feature": "savings_goals",
        "as_of_date": as_of.isoformat(),
        "allocation_valid": alloc_ok,
        "allocation_errors": alloc_errors,
        "currencies": currencies_out,
        "charts": charts_out,
    }
