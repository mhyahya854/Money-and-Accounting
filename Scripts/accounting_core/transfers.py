"""Strict transfer & currency-conversion pair validation and Master consolidation (`transfers.py`).

Audit Round 2 fix (Section 4 — Strengthen Transfer Validation):
- Mandatory counterparty leg for all owned-account movement types:
  `internal_transfer`, `cash_withdrawal`, `cash_deposit`, `currency_exchange`.
- Enforces distinct accounts, exact opposite directions (outgoing + incoming),
  account-type compatibility (bank <-> Physical Cash), currency rules, conservation
  of money for same-currency transfers, verified exchange-rate math for currency
  exchanges, cross-reference consistency, and balance continuity on both accounts.
- Prevents Master synchronization from consolidating unrelated transactions merely
  because they share an ID and one happens to be classified as a transfer.
"""

from __future__ import annotations

from decimal import Decimal
from typing import Dict, List, Optional

from .constants import SAME_CURRENCY_TRANSFER_TYPES, TRANSFER_TRANSACTION_TYPES
from .models import VALID_EVENT_LEG_ROLES, AccountRecord, TransactionItem, TransactionRecord
from .money import ZERO, quantize_money
from .numbering import tx_ids_equivalent


def validate_transfer_pair(
    leg_a: TransactionRecord,
    leg_b: Optional[TransactionRecord],
    *,
    account_a: Optional[AccountRecord] = None,
    account_b: Optional[AccountRecord] = None,
    require_active_accounts: bool = True,
    require_exchange_rate: bool = True,
    require_counterparty_links: bool = True,
) -> List[str]:
    """Validate a transfer / cash-movement / currency-exchange pair comprehensively.

    Returns a list of error strings (empty list means valid).
    """
    errors: List[str] = []

    if leg_a.transaction_type not in TRANSFER_TRANSACTION_TYPES:
        if leg_b is not None:
            errors.append(
                f"Non-transfer transaction type '{leg_a.transaction_type}' must not carry a "
                f"counterparty transfer leg ({leg_b.account_id})."
            )
        return errors

    if leg_b is None:
        errors.append(
            f"Transaction type '{leg_a.transaction_type}' represents movement between owned accounts "
            "and REQUIRES a mandatory counterparty transaction leg."
        )
        return errors

    # 1. Identical Transaction ID and Transaction Type
    if not tx_ids_equivalent(leg_a.transaction_id, leg_b.transaction_id):
        errors.append(
            f"Transfer legs must share the identical Transaction ID "
            f"('{leg_a.transaction_id}' vs '{leg_b.transaction_id}')."
        )
    if leg_a.transaction_type != leg_b.transaction_type:
        errors.append(
            f"Transfer legs must have the same transaction_type "
            f"('{leg_a.transaction_type}' vs '{leg_b.transaction_type}')."
        )

    # 2. Both account identities valid, distinct, and active (when committing)
    if not leg_a.account_id or not leg_b.account_id:
        errors.append("Both transfer legs must specify valid account IDs.")
    elif leg_a.account_id.upper() == leg_b.account_id.upper():
        errors.append(
            f"Source and destination accounts must be different (both set to '{leg_a.account_id}')."
        )

    if account_a is not None:
        if require_active_accounts and account_a.status.lower() != "active":
            errors.append(
                f"Account '{account_a.account_id}' ({account_a.display_name}) is {account_a.status}; "
                "cannot commit transfer leg."
            )
        if account_a.currency.upper() != leg_a.currency.upper():
            errors.append(
                f"Currency mismatch on leg {account_a.account_id}: tx={leg_a.currency} vs account={account_a.currency}."
            )
    if account_b is not None:
        if require_active_accounts and account_b.status.lower() != "active":
            errors.append(
                f"Counterparty account '{account_b.account_id}' ({account_b.display_name}) is "
                f"{account_b.status}; cannot commit transfer leg."
            )
        if account_b.currency.upper() != leg_b.currency.upper():
            errors.append(
                f"Currency mismatch on leg {account_b.account_id}: tx={leg_b.currency} vs account={account_b.currency}."
            )

    # 3. Exact opposite directions (one outgoing, one incoming)
    flows = {leg_a.flow_direction, leg_b.flow_direction}
    if flows != {"outgoing", "incoming"}:
        errors.append(
            f"Transfer pair must contain exactly one 'outgoing' leg and one 'incoming' leg "
            f"(got '{leg_a.flow_direction}' and '{leg_b.flow_direction}')."
        )
        return errors

    if leg_a.flow_direction == "outgoing":
        out_leg, in_leg = leg_a, leg_b
        out_acc, in_acc = account_a, account_b
    else:
        out_leg, in_leg = leg_b, leg_a
        out_acc, in_acc = account_b, account_a

    # 4. Valid positive amounts
    out_amt = quantize_money(out_leg.verified_total)
    in_amt = quantize_money(in_leg.verified_total)
    if out_amt <= ZERO:
        errors.append(f"Outgoing transfer leg amount must be positive, got {out_amt:.2f} {out_leg.currency}.")
    if in_amt <= ZERO:
        errors.append(f"Incoming transfer leg amount must be positive, got {in_amt:.2f} {in_leg.currency}.")

    # 5. Account-type & currency rules + Conservation of Money + FX Rate Verification
    tx_type = out_leg.transaction_type
    out_ccy = out_leg.currency.upper()
    in_ccy = in_leg.currency.upper()

    if tx_type in SAME_CURRENCY_TRANSFER_TYPES:
        if out_ccy != in_ccy:
            errors.append(
                f"Transaction type '{tx_type}' requires matching source and destination currencies "
                f"(got {out_ccy} -> {in_ccy}). Use 'currency_exchange' for cross-currency conversions."
            )
        if out_amt != in_amt:
            errors.append(
                f"CONSERVATION OF MONEY VIOLATION: Same-currency '{tx_type}' deducts "
                f"{out_amt:.2f} {out_ccy} from {out_leg.account_display_name} but credits "
                f"{in_amt:.2f} {in_ccy} to {in_leg.account_display_name}. Both legs must match "
                "exactly; record any transfer/ATM fee separately as a 'financial_charge' expense."
            )
        if tx_type == "cash_withdrawal":
            if out_acc is not None and out_acc.account_type == "Physical Cash":
                errors.append(
                    f"Cash withdrawal source account '{out_acc.account_id}' must be a Bank/E-Wallet, "
                    "not Physical Cash."
                )
            if in_acc is not None and in_acc.account_type != "Physical Cash":
                errors.append(
                    f"Cash withdrawal destination account '{in_acc.account_id}' ({in_acc.display_name}) "
                    "must be a Physical Cash account."
                )
        elif tx_type == "cash_deposit":
            if out_acc is not None and out_acc.account_type != "Physical Cash":
                errors.append(
                    f"Cash deposit source account '{out_acc.account_id}' ({out_acc.display_name}) "
                    "must be a Physical Cash account."
                )
            if in_acc is not None and in_acc.account_type == "Physical Cash":
                errors.append(
                    f"Cash deposit destination account '{in_acc.account_id}' must be a Bank/E-Wallet, "
                    "not Physical Cash."
                )
    elif tx_type == "currency_exchange":
        if out_ccy == in_ccy:
            errors.append(
                f"Currency exchange requires DIFFERENT source and destination currencies "
                f"(both are {out_ccy}). Use 'internal_transfer' for same-currency transfers."
            )
        rate = out_leg.exchange_rate if out_leg.exchange_rate is not None else in_leg.exchange_rate
        unknown_fee_split = (
            (out_leg.fee_breakdown_status or "").strip().lower() == "unknown"
            or (in_leg.fee_breakdown_status or "").strip().lower() == "unknown"
        )
        if rate is None or not rate.is_finite() or rate <= ZERO:
            if not unknown_fee_split and (require_exchange_rate or (rate is not None and not rate.is_finite())):
                errors.append(
                    "Currency exchange requires a verified finite positive exchange_rate "
                    f"(destination {in_ccy} per 1 unit of source {out_ccy})."
                )
        else:
            if in_leg.exchange_rate is not None and out_leg.exchange_rate is not None:
                if out_leg.exchange_rate != in_leg.exchange_rate:
                    errors.append(
                        f"Exchange rate mismatch between transfer legs "
                        f"({out_leg.exchange_rate} vs {in_leg.exchange_rate})."
                    )
            if not unknown_fee_split:
                expected_in = quantize_money(out_amt * rate)
                # Allow modest rounding tolerance for 4-6 decimal quoted bank FX rates
                tolerance = max(Decimal("0.05"), quantize_money(in_amt * Decimal("0.002")))
                if abs(in_amt - expected_in) > tolerance:
                    errors.append(
                        f"Exchange rate inconsistency: {out_amt:.2f} {out_ccy} * {rate} = "
                        f"{expected_in:.2f} {in_ccy}, which differs from credited amount "
                        f"{in_amt:.2f} {in_ccy} by more than allowed rounding tolerance ({tolerance:.2f})."
                    )

    # 6. Date, year & cycle consistency (allow adjacent-day midnight sweep when explicitly flagged: Scenario 036)
    if out_leg.local_date != in_leg.local_date:
        is_valid_sweep = (
            bool(out_leg.cross_date_sweep or in_leg.cross_date_sweep)
            and abs((out_leg.local_date - in_leg.local_date).days) == 1
            and out_leg.local_date.year == in_leg.local_date.year
            and out_leg.income_cycle == in_leg.income_cycle
        )
        if not is_valid_sweep:
            errors.append(
                f"Transfer legs must share the same local transaction date "
                f"({out_leg.local_date} vs {in_leg.local_date})."
            )
    if out_leg.income_cycle != in_leg.income_cycle:
        errors.append(
            f"Transfer legs must belong to the same income cycle "
            f"('{out_leg.income_cycle}' vs '{in_leg.income_cycle}')."
        )

    # 7. Cross-reference metadata checks
    if require_counterparty_links:
        if out_leg.counterparty_account_id and out_leg.counterparty_account_id.upper() != in_leg.account_id.upper():
            errors.append(
                f"Outgoing leg counterparty_account_id '{out_leg.counterparty_account_id}' != "
                f"incoming account '{in_leg.account_id}'."
            )
        if in_leg.counterparty_account_id and in_leg.counterparty_account_id.upper() != out_leg.account_id.upper():
            errors.append(
                f"Incoming leg counterparty_account_id '{in_leg.counterparty_account_id}' != "
                f"outgoing account '{out_leg.account_id}'."
            )
        if out_leg.counterparty_amount is not None and quantize_money(out_leg.counterparty_amount) != in_amt:
            errors.append(
                f"Outgoing leg counterparty_amount ({out_leg.counterparty_amount}) != incoming amount ({in_amt})."
            )
        if in_leg.counterparty_amount is not None and quantize_money(in_leg.counterparty_amount) != out_amt:
            errors.append(
                f"Incoming leg counterparty_amount ({in_leg.counterparty_amount}) != outgoing amount ({out_amt})."
            )
        if out_leg.counterparty_currency and out_leg.counterparty_currency.upper() != in_ccy:
            errors.append(
                f"Outgoing leg counterparty_currency ({out_leg.counterparty_currency}) != incoming currency ({in_ccy})."
            )
        if in_leg.counterparty_currency and in_leg.counterparty_currency.upper() != out_ccy:
            errors.append(
                f"Incoming leg counterparty_currency ({in_leg.counterparty_currency}) != outgoing currency ({out_ccy})."
            )

    # 8. Balance math continuity on both legs
    exp_out_after = quantize_money(out_leg.balance_before - out_amt)
    if quantize_money(out_leg.balance_after) != exp_out_after:
        errors.append(
            f"Outgoing leg balance_after ({out_leg.balance_after:.2f}) != "
            f"balance_before ({out_leg.balance_before:.2f}) - {out_amt:.2f} ({exp_out_after:.2f})."
        )
    exp_in_after = quantize_money(in_leg.balance_before + in_amt)
    if quantize_money(in_leg.balance_after) != exp_in_after:
        errors.append(
            f"Incoming leg balance_after ({in_leg.balance_after:.2f}) != "
            f"balance_before ({in_leg.balance_before:.2f}) + {in_amt:.2f} ({exp_in_after:.2f})."
        )

    return errors


def validate_multi_leg_event(
    legs: List[TransactionRecord],
    *,
    accounts_by_id: Optional[Dict[str, AccountRecord]] = None,
    require_active_accounts: bool = True,
    require_exchange_rate: bool = True,
) -> List[str]:
    """Validate an explicit multi-leg event sharing one canonical Transaction ID.

    Enforces explicit symmetric multi-leg metadata (`event_leg_count`, `event_leg_role`,
    `event_account_ids`), distinct accounts, native currencies & amounts, balance continuity,
    separately evidenced fees (`Financial Charges`), verified FX relationships per funding leg,
    and exact conservation of principal into the destination leg(s). Rejects unrelated records
    sharing an ID.
    """
    errors: List[str] = []
    if len(legs) < 2:
        errors.append(
            f"Multi-leg event requires at least 2 postings sharing a Transaction ID, got {len(legs)}."
        )
        return errors

    ref = legs[0]
    seen_acc_ids: List[str] = []
    seen_acc_up: set[str] = set()
    sources: List[TransactionRecord] = []
    dests: List[TransactionRecord] = []
    fee_legs: List[TransactionRecord] = []
    payment_legs: List[TransactionRecord] = []
    refund_legs: List[TransactionRecord] = []
    income_legs: List[TransactionRecord] = []

    expected_acc_set = sorted(str(l.account_id or "").strip().upper() for l in legs)

    for idx, leg in enumerate(legs, start=1):
        label = f"Leg {idx} ({leg.account_id or '?'})"
        if not tx_ids_equivalent(ref.transaction_id, leg.transaction_id):
            errors.append(
                f"{label}: Transaction ID '{leg.transaction_id}' does not match '{ref.transaction_id}'."
            )
        if leg.local_date != ref.local_date:
            is_valid_sweep = (
                bool(leg.cross_date_sweep or ref.cross_date_sweep)
                and abs((leg.local_date - ref.local_date).days) == 1
                and leg.local_date.year == ref.local_date.year
                and leg.income_cycle == ref.income_cycle
            )
            if not is_valid_sweep:
                errors.append(
                    f"{label}: local_date ({leg.local_date}) does not match primary date ({ref.local_date})."
                )
        if leg.income_cycle != ref.income_cycle:
            errors.append(
                f"{label}: income_cycle ('{leg.income_cycle}') does not match ('{ref.income_cycle}')."
            )
        acc_id = str(leg.account_id or "").strip()
        if not acc_id:
            errors.append(f"{label}: missing account_id.")
        else:
            acc_up = acc_id.upper()
            if acc_up in seen_acc_up:
                errors.append(
                    f"Duplicate account '{acc_id}' within multi-leg event '{ref.transaction_id}'."
                )
            seen_acc_up.add(acc_up)
            seen_acc_ids.append(acc_id)

        if leg.event_leg_count != len(legs):
            errors.append(
                f"{label}: explicit multi-leg event_leg_count ({leg.event_leg_count}) != actual leg count ({len(legs)})."
            )
        role = (leg.event_leg_role or "").strip().lower()
        if role not in VALID_EVENT_LEG_ROLES:
            errors.append(
                f"{label}: invalid or missing event_leg_role {leg.event_leg_role!r} "
                f"(expected one of {sorted(VALID_EVENT_LEG_ROLES)})."
            )
        leg_ev_accs = sorted(str(a or "").strip().upper() for a in (leg.event_account_ids or []) if str(a or "").strip())
        if leg_ev_accs != expected_acc_set:
            errors.append(
                f"{label}: event_account_ids {leg_ev_accs} does not match participating accounts {expected_acc_set}."
            )

        if accounts_by_id is not None and acc_id:
            acc_obj = accounts_by_id.get(acc_id)
            if acc_obj is None:
                errors.append(f"{label}: account '{acc_id}' not found in Account Registry.")
            else:
                if require_active_accounts and acc_obj.status.lower() != "active":
                    errors.append(
                        f"{label}: account '{acc_obj.account_id}' ({acc_obj.display_name}) is {acc_obj.status}; "
                        "cannot commit multi-leg posting."
                    )
                if acc_obj.currency.upper() != leg.currency.upper():
                    errors.append(
                        f"{label}: currency mismatch tx={leg.currency} vs account={acc_obj.currency}."
                    )

        amt = quantize_money(leg.verified_total)
        if amt <= ZERO:
            errors.append(f"{label}: verified_total must be positive, got {amt:.2f} {leg.currency}.")

        if role == "source":
            if leg.transaction_type not in TRANSFER_TRANSACTION_TYPES:
                errors.append(
                    f"{label}: source leg transaction_type '{leg.transaction_type}' must be a transfer type."
                )
            if leg.flow_direction != "outgoing":
                errors.append(f"{label}: source leg must have flow_direction='outgoing', got '{leg.flow_direction}'.")
            exp_after = quantize_money(leg.balance_before - amt)
            if quantize_money(leg.balance_after) != exp_after:
                errors.append(
                    f"{label}: balance_after ({leg.balance_after:.2f}) != "
                    f"balance_before ({leg.balance_before:.2f}) - {amt:.2f} ({exp_after:.2f})."
                )
            sources.append(leg)
        elif role == "destination":
            if leg.transaction_type not in TRANSFER_TRANSACTION_TYPES:
                errors.append(
                    f"{label}: destination leg transaction_type '{leg.transaction_type}' must be a transfer type."
                )
            if leg.flow_direction != "incoming":
                errors.append(
                    f"{label}: destination leg must have flow_direction='incoming', got '{leg.flow_direction}'."
                )
            exp_after = quantize_money(leg.balance_before + amt)
            if quantize_money(leg.balance_after) != exp_after:
                errors.append(
                    f"{label}: balance_after ({leg.balance_after:.2f}) != "
                    f"balance_before ({leg.balance_before:.2f}) + {amt:.2f} ({exp_after:.2f})."
                )
            dests.append(leg)
        elif role == "fee":
            if leg.transaction_type != "financial_charge" and leg.transaction_type not in TRANSFER_TRANSACTION_TYPES:
                errors.append(
                    f"{label}: fee leg transaction_type '{leg.transaction_type}' must be 'financial_charge'."
                )
            if leg.flow_direction != "outgoing":
                errors.append(f"{label}: fee leg must have flow_direction='outgoing', got '{leg.flow_direction}'.")
            if not leg.items or any((it.category or "").strip() != "Financial Charges" for it in leg.items):
                errors.append(f"{label}: fee leg items must all belong to category 'Financial Charges'.")
            exp_after = quantize_money(leg.balance_before - amt)
            if quantize_money(leg.balance_after) != exp_after:
                errors.append(
                    f"{label}: balance_after ({leg.balance_after:.2f}) != "
                    f"balance_before ({leg.balance_before:.2f}) - {amt:.2f} ({exp_after:.2f})."
                )
            fee_legs.append(leg)
        elif role == "payment":
            if leg.flow_direction != "outgoing":
                errors.append(f"{label}: split-tender payment leg must have flow_direction='outgoing', got '{leg.flow_direction}'.")
            exp_after = quantize_money(leg.balance_before - amt)
            if quantize_money(leg.balance_after) != exp_after:
                errors.append(
                    f"{label}: balance_after ({leg.balance_after:.2f}) != "
                    f"balance_before ({leg.balance_before:.2f}) - {amt:.2f} ({exp_after:.2f})."
                )
            payment_legs.append(leg)
        elif role == "refund":
            if leg.transaction_type not in ("refund_full", "refund_partial"):
                errors.append(
                    f"{label}: split-tender refund leg must use 'refund_full' or 'refund_partial', got '{leg.transaction_type}'."
                )
            if leg.flow_direction != "incoming":
                errors.append(f"{label}: split-tender refund leg must have flow_direction='incoming', got '{leg.flow_direction}'.")
            exp_after = quantize_money(leg.balance_before + amt)
            if quantize_money(leg.balance_after) != exp_after:
                errors.append(
                    f"{label}: balance_after ({leg.balance_after:.2f}) != "
                    f"balance_before ({leg.balance_before:.2f}) + {amt:.2f} ({exp_after:.2f})."
                )
            refund_legs.append(leg)
        elif role == "income":
            if leg.flow_direction != "incoming":
                errors.append(f"{label}: split income leg must have flow_direction='incoming', got '{leg.flow_direction}'.")
            exp_after = quantize_money(leg.balance_before + amt)
            if quantize_money(leg.balance_after) != exp_after:
                errors.append(
                    f"{label}: balance_after ({leg.balance_after:.2f}) != "
                    f"balance_before ({leg.balance_before:.2f}) + {amt:.2f} ({exp_after:.2f})."
                )
            income_legs.append(leg)

    # Split-tender purchase (role="payment"), split-tender refund (role="refund"), or split salary (role="income") (026, 084)
    if payment_legs:
        if sources or dests or refund_legs or income_legs:
            errors.append(f"Multi-leg event '{ref.transaction_id}' cannot mix 'payment' legs with transfer/refund/income legs.")
        if len(payment_legs) < 2:
            errors.append(f"Split-tender purchase '{ref.transaction_id}' requires at least 2 payment legs.")
        return errors
    if refund_legs:
        if sources or dests or payment_legs or fee_legs or income_legs:
            errors.append(f"Multi-leg event '{ref.transaction_id}' cannot mix 'refund' legs with transfer/payment/income legs.")
        if len(refund_legs) < 2:
            errors.append(f"Split-tender refund '{ref.transaction_id}' requires at least 2 refund legs.")
        return errors
    if income_legs:
        if sources or dests or payment_legs or refund_legs or fee_legs:
            errors.append(f"Multi-leg event '{ref.transaction_id}' cannot mix 'income' legs with transfer/payment/refund legs.")
        if len(income_legs) < 2:
            errors.append(f"Split income event '{ref.transaction_id}' requires at least 2 income legs.")
        return errors

    if not sources:
        errors.append(f"Multi-leg event '{ref.transaction_id}' requires at least one 'source' (outgoing) leg.")
    if not dests:
        errors.append(f"Multi-leg event '{ref.transaction_id}' requires at least one 'destination' (incoming) leg.")
    if errors:
        return errors

    dest_ccys = {d.currency.upper() for d in dests}
    # Scenario 035: One FX instruction delivering funds into 2+ destination currencies
    if len(dest_ccys) > 1:
        if len(sources) != 1:
            errors.append(
                f"Multi-leg event '{ref.transaction_id}' with multiple destination currencies ({sorted(dest_ccys)}) "
                f"requires exactly 1 funding source leg (got {len(sources)})."
            )
            return errors
        src = sources[0]
        src_ccy = src.currency.upper()
        src_amt = quantize_money(src.verified_total)
        fee_sum = ZERO
        transfer_sum = ZERO
        for it in src.items:
            cat = (it.category or "").strip()
            fp = quantize_money(it.final_price)
            if cat == "Financial Charges":
                fee_sum = quantize_money(fee_sum + fp)
            elif cat == "Transfers":
                transfer_sum = quantize_money(transfer_sum + fp)
            else:
                errors.append(
                    f"Source leg ({src.account_id}): item '{it.description}' uses unsupported category '{cat}'."
                )
        if quantize_money(transfer_sum + fee_sum) != src_amt:
            errors.append(
                f"Source leg ({src.account_id}): item totals ({transfer_sum + fee_sum:.2f} {src_ccy}) != verified_total ({src_amt:.2f} {src_ccy})."
            )
        alloc_src_total = ZERO
        for d in dests:
            d_ccy = d.currency.upper()
            d_amt = quantize_money(d.verified_total)
            if any((it.category or "").strip() != "Transfers" for it in d.items):
                errors.append(f"Destination leg ({d.account_id}): all items must belong to category 'Transfers'.")
            if d.counterparty_amount is None or quantize_money(d.counterparty_amount) <= ZERO:
                errors.append(
                    f"Destination leg ({d.account_id}): multi-currency FX destination requires explicit positive "
                    f"source principal allocation in counterparty_amount ({src_ccy})."
                )
                continue
            alloc_src = quantize_money(d.counterparty_amount)
            alloc_src_total = quantize_money(alloc_src_total + alloc_src)
            if d_ccy != src_ccy:
                if d.transaction_type != "currency_exchange":
                    errors.append(
                        f"Destination leg ({d.account_id}): cross-currency delivery ({src_ccy} -> {d_ccy}) requires 'currency_exchange'."
                    )
                rate = d.exchange_rate
                if rate is None or not rate.is_finite() or rate <= ZERO:
                    if require_exchange_rate or (rate is not None and not rate.is_finite()):
                        errors.append(
                            f"Destination leg ({d.account_id}): requires finite positive exchange_rate ({d_ccy} per 1 {src_ccy})."
                        )
                elif (d.fee_breakdown_status or "").strip().lower() != "unknown":
                    exp_d = quantize_money(alloc_src * rate)
                    tol = max(Decimal("0.05"), quantize_money(d_amt * Decimal("0.002")))
                    if abs(d_amt - exp_d) > tol:
                        errors.append(
                            f"Destination leg ({d.account_id}) FX inconsistency: {alloc_src:.2f} {src_ccy} * {rate} = "
                            f"{exp_d:.2f} {d_ccy} vs credited {d_amt:.2f} {d_ccy}."
                        )
            elif alloc_src != d_amt:
                errors.append(
                    f"Destination leg ({d.account_id}): same-currency allocation ({alloc_src:.2f}) != credited ({d_amt:.2f})."
                )
        if not errors and alloc_src_total != transfer_sum:
            errors.append(
                f"CONSERVATION OF PRINCIPAL VIOLATION in multi-currency FX event '{ref.transaction_id}': "
                f"allocated source principal ({alloc_src_total:.2f} {src_ccy}) != source transfer principal ({transfer_sum:.2f} {src_ccy})."
            )
        return errors

    dest_ccy = next(iter(dest_ccys))
    dest_total = quantize_money(sum((quantize_money(d.verified_total) for d in dests), ZERO))
    for d in dests:
        if any((it.category or "").strip() != "Transfers" for it in d.items):
            errors.append(
                f"Destination leg ({d.account_id}): all destination items must belong to category 'Transfers'."
            )

    total_converted_principal = ZERO
    any_fx_source = False
    for src in sources:
        src_ccy = src.currency.upper()
        src_amt = quantize_money(src.verified_total)
        fee_sum = ZERO
        transfer_sum = ZERO
        for it in src.items:
            cat = (it.category or "").strip()
            fp = quantize_money(it.final_price)
            if cat == "Financial Charges":
                fee_sum = quantize_money(fee_sum + fp)
            elif cat == "Transfers":
                transfer_sum = quantize_money(transfer_sum + fp)
            else:
                errors.append(
                    f"Source leg ({src.account_id}): item '{it.description}' uses unsupported category '{cat}' "
                    "(only 'Transfers' principal and separately evidenced 'Financial Charges' fees are permitted)."
                )
        if quantize_money(transfer_sum + fee_sum) != src_amt:
            errors.append(
                f"Source leg ({src.account_id}): item totals ({transfer_sum + fee_sum:.2f} {src_ccy}) != "
                f"verified_total ({src_amt:.2f} {src_ccy})."
            )
        if transfer_sum <= ZERO:
            errors.append(
                f"Source leg ({src.account_id}): transfer principal must be positive "
                f"(got {transfer_sum:.2f} {src_ccy}, fees={fee_sum:.2f} {src_ccy})."
            )

        if src_ccy == dest_ccy:
            if src.exchange_rate is not None and src.exchange_rate != Decimal("1"):
                errors.append(
                    f"Source leg ({src.account_id}): same-currency leg ({src_ccy}) cannot specify exchange_rate {src.exchange_rate}."
                )
            conv_amt = transfer_sum
            if src.counterparty_amount is not None and quantize_money(src.counterparty_amount) != transfer_sum:
                errors.append(
                    f"Source leg ({src.account_id}): counterparty_amount ({src.counterparty_amount}) != "
                    f"transfer principal ({transfer_sum:.2f} {src_ccy})."
                )
            total_converted_principal = quantize_money(total_converted_principal + conv_amt)
        else:
            any_fx_source = True
            if src.transaction_type != "currency_exchange":
                errors.append(
                    f"Source leg ({src.account_id}): cross-currency funding ({src_ccy} -> {dest_ccy}) "
                    f"requires transaction_type='currency_exchange', got '{src.transaction_type}'."
                )
            if src.counterparty_currency and src.counterparty_currency.upper() != dest_ccy:
                errors.append(
                    f"Source leg ({src.account_id}): counterparty_currency '{src.counterparty_currency}' != destination currency '{dest_ccy}'."
                )
            conv_raw = src.counterparty_amount
            if conv_raw is None or quantize_money(conv_raw) <= ZERO:
                errors.append(
                    f"Source leg ({src.account_id}): cross-currency funding ({src_ccy} -> {dest_ccy}) "
                    "requires an explicit positive converted destination contribution (`counterparty_amount`)."
                )
                continue
            conv_amt = quantize_money(conv_raw)
            rate = src.exchange_rate
            if rate is None or not rate.is_finite() or rate <= ZERO:
                if require_exchange_rate or (rate is not None and not rate.is_finite()):
                    errors.append(
                        f"Source leg ({src.account_id}): cross-currency funding ({src_ccy} -> {dest_ccy}) "
                        f"requires a verified finite positive exchange_rate ({dest_ccy} per 1 {src_ccy})."
                    )
            else:
                expected_conv = quantize_money(transfer_sum * rate)
                tolerance = max(Decimal("0.05"), quantize_money(conv_amt * Decimal("0.002")))
                if abs(conv_amt - expected_conv) > tolerance:
                    errors.append(
                        f"Source leg ({src.account_id}) FX inconsistency: principal {transfer_sum:.2f} {src_ccy} * {rate} = "
                        f"{expected_conv:.2f} {dest_ccy}, differing from credited contribution {conv_amt:.2f} {dest_ccy} "
                        f"by more than tolerance ({tolerance:.2f})."
                    )
            total_converted_principal = quantize_money(total_converted_principal + conv_amt)

    if not any_fx_source and any(d.transaction_type == "currency_exchange" for d in dests):
        errors.append(
            f"Multi-leg event '{ref.transaction_id}' uses 'currency_exchange' without any cross-currency funding leg."
        )

    if not errors and total_converted_principal != dest_total:
        errors.append(
            f"CONSERVATION OF PRINCIPAL VIOLATION in multi-leg event '{ref.transaction_id}': "
            f"sum of source principal contributions ({total_converted_principal:.2f} {dest_ccy}) != "
            f"destination credited total ({dest_total:.2f} {dest_ccy})."
        )
    return errors


def _consolidate_multi_leg_for_master(legs: List[TransactionRecord]) -> TransactionRecord:
    """Consolidate a validated multi-leg event into one canonical Master record."""
    payment_legs = sorted((l for l in legs if l.event_leg_role == "payment"), key=lambda x: x.account_id)
    refund_legs = sorted((l for l in legs if l.event_leg_role == "refund"), key=lambda x: x.account_id)
    income_legs = sorted((l for l in legs if l.event_leg_role == "income"), key=lambda x: x.account_id)
    if payment_legs or refund_legs or income_legs:
        active = payment_legs or refund_legs or income_legs
        anchor = active[0]
        role_lbl = "Split Payment" if payment_legs else ("Split Refund" if refund_legs else "Split Income")
        sign = "-" if payment_legs else "+"
        parts = [f"{l.account_display_name} ({sign}{quantize_money(l.verified_total):.2f} {l.currency})" for l in active]
        other_notes = [
            f"{l.account_display_name}: {sign}{quantize_money(l.verified_total):.2f} {l.currency} "
            f"(Bal: {quantize_money(l.balance_after):.2f} {l.currency})"
            for l in active[1:]
        ]
        detail_note = " | ".join(other_notes)
        items: List[TransactionItem] = []
        for idx, it in enumerate(anchor.items):
            cloned = TransactionItem.from_dict(it.to_dict())
            if idx == 0 and detail_note:
                cloned.note = f"{cloned.note} | {detail_note}".strip(" |") if cloned.note else detail_note
            items.append(cloned)
        all_related = sorted({rid for l in active for rid in l.related_transaction_ids})
        all_obs = [ob for l in active for ob in l.obligations]
        proof_leg = next((l for l in active if l.html_proof_relative_path), anchor)
        return TransactionRecord(
            transaction_id=anchor.transaction_id,
            account_id=anchor.account_id,
            account_display_name=" + ".join(l.account_display_name for l in active),
            currency=anchor.currency,
            transaction_type=anchor.transaction_type,
            title=anchor.title,
            summary_description=f"{role_lbl}: {' + '.join(parts)}",
            primary_category=anchor.primary_category,
            primary_subcategory=anchor.primary_subcategory,
            local_date=anchor.local_date,
            local_time=anchor.local_time,
            time_precision=anchor.time_precision,
            local_time_range_start=anchor.local_time_range_start,
            local_time_range_end=anchor.local_time_range_end,
            country=anchor.country,
            income_cycle=anchor.income_cycle,
            items=items,
            verified_total=anchor.verified_total,
            balance_before=anchor.balance_before,
            balance_after=anchor.balance_after,
            local_timezone=anchor.local_timezone,
            utc_offset=anchor.utc_offset,
            bank_timestamp=anchor.bank_timestamp,
            bank_timezone=anchor.bank_timezone,
            merchant=anchor.merchant,
            receipt_number=anchor.receipt_number,
            bank_reference=anchor.bank_reference,
            flow_direction=anchor.flow_direction,
            event_leg_count=len(active),
            event_leg_role=anchor.event_leg_role,
            event_account_ids=sorted(l.account_id for l in active),
            related_transaction_ids=all_related,
            obligations=all_obs,
            evidence=proof_leg.evidence,
            html_proof_relative_path=proof_leg.html_proof_relative_path,
            html_proof_sha256=proof_leg.html_proof_sha256,
            canonical_evidence_account_id=proof_leg.canonical_evidence_account_id or proof_leg.account_id,
            is_canonical=anchor.is_canonical,
        )

    sources = sorted((l for l in legs if l.event_leg_role == "source"), key=lambda x: x.account_id)
    dests = sorted((l for l in legs if l.event_leg_role == "destination"), key=lambda x: x.account_id)
    fee_legs = sorted((l for l in legs if l.event_leg_role == "fee"), key=lambda x: x.account_id)
    anchor = dests[0]

    src_labels = " + ".join(s.account_display_name for s in sources)
    dst_labels = " + ".join(d.account_display_name for d in dests)
    src_parts = [
        f"{s.account_display_name} (-{quantize_money(s.verified_total):.2f} {s.currency})"
        for s in sources
    ]
    fee_parts = [
        f"Fee {f.account_display_name} (-{quantize_money(f.verified_total):.2f} {f.currency})"
        for f in fee_legs
    ]
    dst_parts = [
        f"{d.account_display_name} (+{quantize_money(d.verified_total):.2f} {d.currency})"
        for d in dests
    ]
    summary_text = f"Multi-leg: {' + '.join(src_parts + fee_parts)} → {' + '.join(dst_parts)}"

    leg_details: List[str] = []
    for s in sources:
        fee_s = quantize_money(
            sum((quantize_money(it.final_price) for it in s.items if (it.category or "").strip() == "Financial Charges"), ZERO)
        )
        princ_s = quantize_money(s.verified_total - fee_s)
        fx_s = f" @{s.exchange_rate}->{quantize_money(s.counterparty_amount):.2f} {anchor.currency}" if (s.currency.upper() != anchor.currency.upper() and s.counterparty_amount is not None) else ""
        fee_tag = f" +fee {fee_s:.2f} {s.currency}" if fee_s > ZERO else ""
        leg_details.append(
            f"{s.account_display_name}: -{princ_s:.2f} {s.currency}{fee_tag}{fx_s} (Bal: {quantize_money(s.balance_after):.2f} {s.currency})"
        )
    for f in fee_legs:
        leg_details.append(
            f"Fee {f.account_display_name}: -{quantize_money(f.verified_total):.2f} {f.currency} (Bal: {quantize_money(f.balance_after):.2f} {f.currency})"
        )
    detail_note = " | ".join(leg_details)

    items: List[TransactionItem] = []
    for idx, it in enumerate(anchor.items):
        cloned = TransactionItem.from_dict(it.to_dict())
        if idx == 0 and detail_note:
            cloned.note = f"{cloned.note} | {detail_note}".strip(" |") if cloned.note else detail_note
        items.append(cloned)

    all_related = sorted({rid for l in legs for rid in l.related_transaction_ids})
    all_obs = [ob for l in legs for ob in l.obligations]
    proof_leg = next((l for l in legs if l.html_proof_relative_path), anchor)

    return TransactionRecord(
        transaction_id=anchor.transaction_id,
        account_id=anchor.account_id,
        account_display_name=f"{src_labels} → {dst_labels}",
        currency=anchor.currency,
        transaction_type=anchor.transaction_type,
        title=anchor.title,
        summary_description=summary_text,
        primary_category=anchor.primary_category,
        primary_subcategory=anchor.primary_subcategory,
        local_date=anchor.local_date,
        local_time=anchor.local_time,
        time_precision=anchor.time_precision,
        local_time_range_start=anchor.local_time_range_start,
        local_time_range_end=anchor.local_time_range_end,
        country=anchor.country,
        income_cycle=anchor.income_cycle,
        items=items,
        verified_total=anchor.verified_total,
        balance_before=anchor.balance_before,
        balance_after=anchor.balance_after,
        local_timezone=anchor.local_timezone,
        utc_offset=anchor.utc_offset,
        bank_timestamp=anchor.bank_timestamp,
        bank_timezone=anchor.bank_timezone,
        gps_coordinates=anchor.gps_coordinates,
        location_name=anchor.location_name,
        merchant=anchor.merchant,
        receipt_number=anchor.receipt_number,
        bank_reference=anchor.bank_reference,
        flow_direction=anchor.flow_direction,
        event_leg_count=len(legs),
        event_leg_role="destination",
        event_account_ids=sorted(l.account_id for l in legs),
        related_transaction_ids=all_related,
        obligations=all_obs,
        evidence=proof_leg.evidence,
        html_proof_relative_path=proof_leg.html_proof_relative_path,
        html_proof_sha256=proof_leg.html_proof_sha256,
        canonical_evidence_account_id=proof_leg.canonical_evidence_account_id or proof_leg.account_id,
        is_canonical=anchor.is_canonical,
    )


def validate_and_consolidate_same_id_legs(
    tx_id: str,
    legs: List[TransactionRecord],
    accounts_by_id: Optional[Dict[str, AccountRecord]] = None,
) -> TransactionRecord:
    """Strictly validate that multiple canonical records sharing `tx_id` form either a legitimate
    paired 2-leg transfer/conversion OR an explicit multi-leg event BEFORE consolidating into Master.

    NEVER consolidates unrelated transactions merely because they share an ID!
    """
    if len(legs) == 1:
        if legs[0].event_leg_count is not None:
            raise ValueError(
                f"INCOMPLETE MULTI-LEG EVENT FOR TX '{tx_id}': Account '{legs[0].account_id}' declares "
                f"event_leg_count={legs[0].event_leg_count} ({legs[0].event_account_ids}), "
                "but only 1 canonical posting was found in this cycle."
            )
        if legs[0].transaction_type in TRANSFER_TRANSACTION_TYPES:
            raise ValueError(
                f"MISSING COUNTERPARTY LEG FOR TRANSFER TX '{tx_id}': "
                f"Account '{legs[0].account_id}' has a '{legs[0].transaction_type}' record "
                "with no matching counterparty leg in the same cycle."
            )
        return legs[0]

    has_multi_leg_meta = any(l.event_leg_count is not None for l in legs)
    if len(legs) > 2 or has_multi_leg_meta:
        if not all(l.event_leg_count is not None for l in legs):
            desc = ", ".join(f"{l.account_id}({l.transaction_type}/{l.flow_direction})" for l in legs)
            raise ValueError(
                f"DUPLICATE TRANSACTION ID '{tx_id}': Found {len(legs)} canonical records ({desc}) "
                "without consistent explicit multi-leg event metadata. Unrelated records cannot share a Transaction ID."
            )
        errs = validate_multi_leg_event(
            legs,
            accounts_by_id=accounts_by_id,
            require_active_accounts=False,
            require_exchange_rate=False,
        )
        if errs:
            raise ValueError(f"INVALID MULTI-LEG EVENT FOR TX '{tx_id}': {'; '.join(errs)}")
        return _consolidate_multi_leg_for_master(legs)

    leg_a, leg_b = legs[0], legs[1]
    acc_a = accounts_by_id.get(leg_a.account_id) if accounts_by_id else None
    acc_b = accounts_by_id.get(leg_b.account_id) if accounts_by_id else None

    if leg_a.transaction_type not in TRANSFER_TRANSACTION_TYPES or leg_b.transaction_type not in TRANSFER_TRANSACTION_TYPES:
        raise ValueError(
            f"DUPLICATE TRANSACTION ID '{tx_id}': Unrelated transactions cannot share an ID "
            f"({leg_a.account_id}:{leg_a.transaction_type} vs {leg_b.account_id}:{leg_b.transaction_type})."
        )

    errs = validate_transfer_pair(
        leg_a,
        leg_b,
        account_a=acc_a,
        account_b=acc_b,
        require_active_accounts=False,
        require_exchange_rate=False,
        require_counterparty_links=True,
    )
    if errs:
        raise ValueError(f"INVALID TRANSFER PAIR FOR TX '{tx_id}': {'; '.join(errs)}")

    outgoing = leg_a if leg_a.flow_direction == "outgoing" else leg_b
    incoming = leg_b if leg_a.flow_direction == "outgoing" else leg_a

    note_leg = (
        f"Transfer: {outgoing.account_display_name} (-{quantize_money(outgoing.verified_total):.2f} {outgoing.currency}) "
        f"→ {incoming.account_display_name} (+{quantize_money(incoming.verified_total):.2f} {incoming.currency})"
    )
    items: List[TransactionItem] = []
    for idx, it in enumerate(outgoing.items):
        cloned = TransactionItem.from_dict(it.to_dict())
        if idx == 0:
            extra = (
                f"To {incoming.account_display_name}: +{quantize_money(incoming.verified_total):.2f} "
                f"{incoming.currency} (Bal after: {quantize_money(incoming.balance_after):.2f} {incoming.currency})"
            )
            cloned.note = f"{cloned.note} | {extra}".strip(" |") if cloned.note else extra
        items.append(cloned)

    return TransactionRecord(
        transaction_id=outgoing.transaction_id,
        account_id=outgoing.account_id,
        account_display_name=f"{outgoing.account_display_name} → {incoming.account_display_name}",
        currency=outgoing.currency,
        transaction_type=outgoing.transaction_type,
        title=outgoing.title,
        summary_description=note_leg,
        primary_category=outgoing.primary_category,
        primary_subcategory=outgoing.primary_subcategory,
        local_date=outgoing.local_date,
        local_time=outgoing.local_time,
        time_precision=outgoing.time_precision,
        local_time_range_start=outgoing.local_time_range_start,
        local_time_range_end=outgoing.local_time_range_end,
        country=outgoing.country,
        income_cycle=outgoing.income_cycle,
        items=items,
        verified_total=outgoing.verified_total,
        balance_before=outgoing.balance_before,
        balance_after=outgoing.balance_after,
        local_timezone=outgoing.local_timezone,
        utc_offset=outgoing.utc_offset,
        bank_timestamp=outgoing.bank_timestamp,
        bank_timezone=outgoing.bank_timezone,
        gps_coordinates=outgoing.gps_coordinates,
        location_name=outgoing.location_name,
        merchant=outgoing.merchant,
        receipt_number=outgoing.receipt_number,
        bank_reference=outgoing.bank_reference,
        purchase_currency=incoming.currency if incoming.currency != outgoing.currency else None,
        purchase_amount=incoming.verified_total if incoming.currency != outgoing.currency else None,
        exchange_rate=outgoing.exchange_rate or incoming.exchange_rate,
        flow_direction="outgoing",
        counterparty_account_id=incoming.account_id,
        counterparty_account_display=incoming.account_display_name,
        counterparty_currency=incoming.currency,
        counterparty_amount=incoming.verified_total,
        related_transaction_ids=sorted(
            set(outgoing.related_transaction_ids) | set(incoming.related_transaction_ids)
        ),
        obligations=list(outgoing.obligations) + list(incoming.obligations),
        evidence=outgoing.evidence or incoming.evidence,
        html_proof_relative_path=outgoing.html_proof_relative_path or incoming.html_proof_relative_path,
        html_proof_sha256=outgoing.html_proof_sha256 or incoming.html_proof_sha256,
        canonical_evidence_account_id=outgoing.canonical_evidence_account_id or outgoing.account_id,
        is_canonical=outgoing.is_canonical,
    )
