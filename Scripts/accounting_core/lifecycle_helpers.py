"""Shared exact-Decimal lifecycle helpers for loans, shared expenses, prepayments, and restricted value.

Independently implemented with zero external runtime dependencies and exact `Decimal` arithmetic:
- Shared-expense solvers inspired by I Hate Money (`ebe09497`, BSD-3-Clause)
- Loan term variation & early-payoff projections inspired by Apache Fineract (`e79106f3`, Apache-2.0)
- Discounted restricted-credit & loyalty-points splits inspired by GnuCash (`78dc26fd`, study-only)
"""

from __future__ import annotations

from datetime import date, timedelta
from decimal import Decimal, ROUND_HALF_UP
from typing import Any, Dict, List, Optional, Sequence, Tuple

from .money import ZERO, allocate_proportional, money_str, quantize_money, to_decimal


def prorate_shared_period_by_occupancy(
    total_amount: Decimal | str,
    period_start: date,
    period_end: date,
    occupancies: Sequence[Dict[str, Any]],
) -> Dict[str, Any]:
    """Prorate a periodic shared bill (e.g. rent/utilities) when a roommate joins or leaves mid-period (061).

    Each occupancy dict has: `{"participant": str, "start_date": date|str, "end_date": date|str, "weight": Decimal|str = 1}`.
    Computes exact day-by-day active shares and reconciles rounding to the exact minor unit.
    """
    if period_end < period_start:
        raise ValueError("period_end cannot precede period_start.")
    if not occupancies:
        raise ValueError("At least one occupancy record is required.")

    total_q = quantize_money(total_amount)
    total_days = (period_end - period_start).days + 1
    normalized: List[Tuple[str, date, date, Decimal]] = []
    for entry in occupancies:
        name = str(entry.get("participant") or "").strip()
        if not name:
            raise ValueError("Occupancy participant name is required.")
        sd = entry["start_date"] if isinstance(entry["start_date"], date) else date.fromisoformat(str(entry["start_date"]))
        ed = entry["end_date"] if isinstance(entry["end_date"], date) else date.fromisoformat(str(entry["end_date"]))
        sd = max(sd, period_start)
        ed = min(ed, period_end)
        wt = to_decimal(entry.get("weight", Decimal("1")))
        if wt <= ZERO:
            raise ValueError(f"Occupancy weight for {name} must be positive.")
        if ed >= sd:
            normalized.append((name, sd, ed, wt))

    # Accumulate exact fractional day-weights per participant across every calendar day in period
    participant_order: List[str] = []
    exact_weights: Dict[str, Decimal] = {}
    days_present: Dict[str, int] = {}
    for name, _, _, _ in normalized:
        if name not in exact_weights:
            participant_order.append(name)
            exact_weights[name] = Decimal("0")
            days_present[name] = 0

    for offset in range(total_days):
        day = period_start + timedelta(days=offset)
        active = [(name, wt) for name, sd, ed, wt in normalized if sd <= day <= ed]
        if not active:
            continue
        day_weight_sum = sum((wt for _, wt in active), Decimal("0"))
        for name, wt in active:
            exact_weights[name] += wt / day_weight_sum
            days_present[name] += 1

    if not participant_order or sum(exact_weights.values(), Decimal("0")) <= ZERO:
        raise ValueError("No active occupants found within the billing period.")

    allocated = allocate_proportional(total_q, [exact_weights[p] for p in participant_order])
    shares = {p: amt for p, amt in zip(participant_order, allocated)}
    return {
        "period_start": period_start.isoformat(),
        "period_end": period_end.isoformat(),
        "total_days": total_days,
        "total_amount": money_str(total_q),
        "days_present": days_present,
        "shares": {p: money_str(amt) for p, amt in shares.items()},
        "shares_decimal": shares,
    }


def solve_weighted_item_splits(
    items: Sequence[Dict[str, Any]],
    *,
    currency: Optional[str] = None,
) -> Dict[str, Any]:
    """Allocate a receipt by item with per-item participant weights, reconciling rounding to the cent (062).

    Each item dict has: `{"description": str, "amount": Decimal|str, "weights": {participant: Decimal|str}}`.
    """
    if not items:
        raise ValueError("At least one item is required for weighted item splitting.")

    per_item_allocations: List[Dict[str, Any]] = []
    totals_by_participant: Dict[str, Decimal] = {}
    grand_total = ZERO

    for idx, item in enumerate(items, start=1):
        desc = str(item.get("description") or f"Item {idx}").strip()
        amt = quantize_money(item["amount"], currency=currency)
        weights_map = item.get("weights") or {}
        if not weights_map:
            raise ValueError(f"Item '{desc}' must specify participant weights.")
        participants = sorted(weights_map.keys())
        weights = [to_decimal(weights_map[p]) for p in participants]
        allocs = allocate_proportional(amt, weights, currency=currency)
        item_shares = {p: a for p, a in zip(participants, allocs)}
        for p, a in item_shares.items():
            totals_by_participant[p] = quantize_money(totals_by_participant.get(p, ZERO) + a, currency=currency)
        grand_total = quantize_money(grand_total + amt, currency=currency)
        per_item_allocations.append(
            {
                "description": desc,
                "amount": money_str(amt, currency=currency),
                "shares": {p: money_str(a, currency=currency) for p, a in item_shares.items()},
            }
        )

    assert quantize_money(sum(totals_by_participant.values(), ZERO), currency=currency) == grand_total
    return {
        "grand_total": money_str(grand_total, currency=currency),
        "per_item": per_item_allocations,
        "totals_by_participant": {p: money_str(v, currency=currency) for p, v in sorted(totals_by_participant.items())},
        "totals_decimal": totals_by_participant,
    }


def solve_multi_payer_receipt(
    paid_by: Dict[str, Decimal | str],
    owed_shares: Dict[str, Decimal | str],
    *,
    currency: Optional[str] = None,
) -> Dict[str, Any]:
    """Preserve multiple payers on one receipt and compute exact net who-owes-whom settlements (063)."""
    paid_dec = {p: quantize_money(v, currency=currency) for p, v in paid_by.items()}
    owed_dec = {p: quantize_money(v, currency=currency) for p, v in owed_shares.items()}
    total_paid = quantize_money(sum(paid_dec.values(), ZERO), currency=currency)
    total_owed = quantize_money(sum(owed_dec.values(), ZERO), currency=currency)
    if total_paid != total_owed:
        raise ValueError(
            f"Multi-payer receipt mismatch: total paid ({total_paid:.2f}) != total owed shares ({total_owed:.2f})."
        )

    participants = sorted(set(paid_dec.keys()) | set(owed_dec.keys()))
    net_balances: Dict[str, Decimal] = {}
    creditors: List[List[Any]] = []
    debtors: List[List[Any]] = []
    for p in participants:
        net = quantize_money(paid_dec.get(p, ZERO) - owed_dec.get(p, ZERO), currency=currency)
        net_balances[p] = net
        if net > ZERO:
            creditors.append([p, net])
        elif net < ZERO:
            debtors.append([p, -net])

    transfers: List[Dict[str, str]] = []
    ci = 0
    di = 0
    while ci < len(creditors) and di < len(debtors):
        cred_name, cred_rem = creditors[ci]
        debt_name, debt_rem = debtors[di]
        settle_amt = quantize_money(min(cred_rem, debt_rem), currency=currency)
        if settle_amt > ZERO:
            transfers.append({"from": debt_name, "to": cred_name, "amount": money_str(settle_amt, currency=currency) or "0.00"})
        creditors[ci][1] = quantize_money(cred_rem - settle_amt, currency=currency)
        debtors[di][1] = quantize_money(debt_rem - settle_amt, currency=currency)
        if creditors[ci][1] == ZERO:
            ci += 1
        if debtors[di][1] == ZERO:
            di += 1

    return {
        "total_amount": money_str(total_paid, currency=currency),
        "payers": {p: money_str(v, currency=currency) for p, v in sorted(paid_dec.items())},
        "owed_shares": {p: money_str(v, currency=currency) for p, v in sorted(owed_dec.items())},
        "net_balances": {p: money_str(v, currency=currency) for p, v in sorted(net_balances.items())},
        "settlements_required": transfers,
    }


def classify_shared_overpayment(
    amount_received: Decimal | str,
    obligation_remaining: Decimal | str,
    excess_disposition: Optional[str],
    *,
    owner_confirmed: bool = False,
) -> Dict[str, Any]:
    """Explicitly classify overpayment on a shared expense (065).

    `excess_disposition` MUST be one of `'advance_held'`, `'return_to_sender'`, or `'confirmed_gift'`
    when `amount_received > obligation_remaining`. Never silently converts excess into spendable income/gift.
    """
    recv = quantize_money(amount_received)
    rem = quantize_money(obligation_remaining)
    if recv <= ZERO:
        raise ValueError("amount_received must be positive.")
    applied = min(recv, rem)
    excess = max(ZERO, quantize_money(recv - rem))
    if excess == ZERO:
        return {
            "applied_to_obligation": money_str(applied),
            "excess_amount": "0.00",
            "disposition": "none",
            "creates_held_obligation": False,
        }

    valid = {"advance_held", "return_to_sender", "confirmed_gift"}
    disp = str(excess_disposition or "").strip().lower()
    if disp not in valid:
        raise ValueError(
            f"Overpayment of {excess:.2f} requires explicit excess_disposition in {sorted(valid)}, got {excess_disposition!r}."
        )
    if disp == "confirmed_gift" and not owner_confirmed:
        raise PermissionError("Reclassifying shared overpayment as a gift requires explicit owner_confirmed=True.")

    return {
        "applied_to_obligation": money_str(applied),
        "excess_amount": money_str(excess),
        "disposition": disp,
        "creates_held_obligation": disp in ("advance_held", "return_to_sender"),
        "obligation_type": "advance_held" if disp in ("advance_held", "return_to_sender") else None,
        "income_or_gift_type": "gift_monetary_received" if disp == "confirmed_gift" else None,
    }


def compute_variable_rate_loan_projection(
    principal_remaining: Decimal | str,
    remaining_months: int,
    rate_history: Sequence[Dict[str, Any]],
    *,
    projection_start: date,
    schedule_amendments: Sequence[Dict[str, Any]] = (),
) -> Dict[str, Any]:
    """Project future monthly interest & installments under effective-dated variable loan rates & amendments (053, 055)."""
    if remaining_months <= 0:
        raise ValueError("remaining_months must be positive.")
    principal = quantize_money(principal_remaining)
    if principal <= ZERO:
        return {"remaining_principal": "0.00", "schedule": [], "total_projected_interest": "0.00"}

    sorted_rates = sorted(
        [
            (
                date.fromisoformat(str(r["effective_date"])),
                to_decimal(r["annual_rate_pct"]),
            )
            for r in rate_history
        ],
        key=lambda x: x[0],
    )
    if not sorted_rates:
        raise ValueError("rate_history must contain at least one effective-dated annual_rate_pct entry.")

    eff_months = remaining_months
    maturity_override: Optional[date] = None
    for amend in sorted(schedule_amendments, key=lambda a: str(a.get("effective_date") or "")):
        if amend.get("new_remaining_months") is not None:
            eff_months = int(amend["new_remaining_months"])
        if amend.get("new_maturity_date"):
            maturity_override = date.fromisoformat(str(amend["new_maturity_date"]))

    def _rate_as_of(d: date) -> Decimal:
        cur = sorted_rates[0][1]
        for eff_d, rt in sorted_rates:
            if eff_d <= d:
                cur = rt
            else:
                break
        return cur

    # Straight-line equal-principal amortization with period-accurate variable monthly interest (exact Decimal)
    bal = principal
    schedule: List[Dict[str, Any]] = []
    tot_interest = ZERO
    cur_date = projection_start

    for m_idx in range(1, eff_months + 1):
        # Advance roughly 1 month keeping calendar day clamped
        y = cur_date.year + (cur_date.month // 12)
        m = (cur_date.month % 12) + 1
        d = min(cur_date.day, 28)
        pay_date = date(y, m, d)
        cur_date = pay_date
        ann_rate = _rate_as_of(pay_date)
        monthly_interest = (bal * ann_rate / Decimal("1200")).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
        if m_idx == eff_months:
            princ_part = bal
        else:
            princ_part = (bal / Decimal(eff_months - m_idx + 1)).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
        bal = quantize_money(bal - princ_part)
        tot_interest = quantize_money(tot_interest + monthly_interest)
        schedule.append(
            {
                "installment_no": m_idx,
                "payment_date": pay_date.isoformat(),
                "annual_rate_pct": str(ann_rate),
                "principal": money_str(princ_part),
                "interest": money_str(monthly_interest),
                "total_payment": money_str(quantize_money(princ_part + monthly_interest)),
                "ending_balance": money_str(bal),
            }
        )

    return {
        "starting_principal": money_str(principal),
        "installments_count": eff_months,
        "maturity_date": (maturity_override.isoformat() if maturity_override else schedule[-1]["payment_date"]),
        "rate_history": [
            {"effective_date": d.isoformat(), "annual_rate_pct": str(r)} for d, r in sorted_rates
        ],
        "schedule_amendments": list(schedule_amendments),
        "total_projected_interest": money_str(tot_interest),
        "schedule": schedule,
    }


def compute_early_payoff_waiver(
    confirmed_remaining_principal: Decimal | str,
    accrued_interest_due: Decimal | str,
    unearned_forecast_interest: Decimal | str,
    *,
    currency: Optional[str] = None,
) -> Dict[str, str]:
    """Close confirmed liability on early installment payoff and remove ONLY unearned forecast interest (048)."""
    princ = quantize_money(confirmed_remaining_principal, currency=currency)
    accrued = quantize_money(accrued_interest_due, currency=currency)
    unearned = quantize_money(unearned_forecast_interest, currency=currency)
    if princ < ZERO or accrued < ZERO or unearned < ZERO:
        raise ValueError("Early payoff amounts must be non-negative.")
    payoff_total = quantize_money(princ + accrued, currency=currency)
    return {
        "confirmed_principal_closed": money_str(princ, currency=currency) or "0.00",
        "accrued_interest_paid": money_str(accrued, currency=currency) or "0.00",
        "total_cash_payoff": money_str(payoff_total, currency=currency) or "0.00",
        "unearned_forecast_interest_waived": money_str(unearned, currency=currency) or "0.00",
    }


def compute_prepayment_cancellation(
    prepaid_amount: Decimal | str,
    earned_amount: Decimal | str,
    returned_cash: Decimal | str,
    *,
    cancellation_policy: str,
    currency: Optional[str] = None,
) -> Dict[str, Any]:
    """Reconcile customer prepayment cancellation under an EXPLICIT owner-supplied policy (086)."""
    policy = str(cancellation_policy or "").strip()
    if not policy:
        raise ValueError(
            "Prepayment cancellation requires an explicit owner-supplied cancellation_policy "
            "(accounting recognition cannot be guessed)."
        )
    prepaid = quantize_money(prepaid_amount, currency=currency)
    earned = quantize_money(earned_amount, currency=currency)
    returned = quantize_money(returned_cash, currency=currency)
    if prepaid <= ZERO or earned < ZERO or returned < ZERO:
        raise ValueError("Prepayment amounts must be valid non-negative figures.")
    if quantize_money(earned + returned, currency=currency) > prepaid:
        raise ValueError(
            f"Earned ({earned:.2f}) + returned ({returned:.2f}) exceeds prepaid amount ({prepaid:.2f})."
        )
    remaining_held = quantize_money(prepaid - earned - returned, currency=currency)
    return {
        "cancellation_policy": policy,
        "original_prepaid_held": money_str(prepaid, currency=currency),
        "earned_revenue": money_str(earned, currency=currency),
        "returned_cash": money_str(returned, currency=currency),
        "remaining_held_funds": money_str(remaining_held, currency=currency),
    }


def compute_discounted_gift_card_redemption(
    face_value: Decimal | str,
    cash_cost_basis: Decimal | str,
    redemptions: Sequence[Decimal | str],
    *,
    expired: bool = False,
) -> Dict[str, Any]:
    """Track discounted gift card face value, cash cost basis, proportional redemptions, and expiry/breakage (089)."""
    face = quantize_money(face_value)
    cost = quantize_money(cash_cost_basis)
    if face <= ZERO or cost < ZERO or cost > face:
        raise ValueError("Gift card requires positive face_value and 0 <= cash_cost_basis <= face_value.")
    red_decs = [quantize_money(r) for r in redemptions]
    total_redeemed_face = quantize_money(sum(red_decs, ZERO))
    if total_redeemed_face > face:
        raise ValueError(f"Redemptions ({total_redeemed_face:.2f}) exceed gift card face value ({face:.2f}).")

    remaining_face = quantize_money(face - total_redeemed_face)
    weights = [*red_decs, remaining_face]
    cost_allocs = allocate_proportional(cost, weights)
    redemption_costs = cost_allocs[:-1]
    remaining_cost_basis = cost_allocs[-1]

    expired_face = remaining_face if expired else ZERO
    expired_cost_breakage = remaining_cost_basis if expired else ZERO
    active_face = ZERO if expired else remaining_face
    active_cost_basis = ZERO if expired else remaining_cost_basis

    return {
        "face_value": money_str(face),
        "cash_cost_basis": money_str(cost),
        "discount_received": money_str(quantize_money(face - cost)),
        "total_redeemed_face": money_str(total_redeemed_face),
        "total_redeemed_cash_cost": money_str(quantize_money(sum(redemption_costs, ZERO))),
        "per_redemption": [
            {"face_redeemed": money_str(rf), "proportional_cash_cost": money_str(rc)}
            for rf, rc in zip(red_decs, redemption_costs)
        ],
        "active_face_remaining": money_str(active_face),
        "active_cost_basis_remaining": money_str(active_cost_basis),
        "expired_face_value": money_str(expired_face),
        "expired_cash_cost_loss": money_str(expired_cost_breakage),
    }


def compute_points_and_cash_return(
    original_cash_paid: Decimal | str,
    original_points_value: Decimal | str,
    returned_cash: Decimal | str,
    returned_points_value: Decimal | str,
) -> Dict[str, str]:
    """Separate non-cash loyalty points redemption from actual cash cost on purchase and partial return (090)."""
    orig_cash = quantize_money(original_cash_paid)
    orig_pts = quantize_money(original_points_value)
    ret_cash = quantize_money(returned_cash)
    ret_pts = quantize_money(returned_points_value)
    if ret_cash > orig_cash or ret_pts > orig_pts:
        raise ValueError("Returned cash or points value cannot exceed the original basket component.")
    return {
        "original_basket_total": money_str(quantize_money(orig_cash + orig_pts)) or "0.00",
        "original_cash_paid": money_str(orig_cash) or "0.00",
        "original_non_cash_points": money_str(orig_pts) or "0.00",
        "returned_cash": money_str(ret_cash) or "0.00",
        "returned_points": money_str(ret_pts) or "0.00",
        "net_cash_spend": money_str(quantize_money(orig_cash - ret_cash)) or "0.00",
        "net_points_redeemed": money_str(quantize_money(orig_pts - ret_pts)) or "0.00",
    }
