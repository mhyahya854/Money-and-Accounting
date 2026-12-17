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
from .models import AccountRecord, TransactionItem, TransactionRecord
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
        if rate is None or not rate.is_finite() or rate <= ZERO:
            if require_exchange_rate or (rate is not None and not rate.is_finite()):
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
            expected_in = quantize_money(out_amt * rate)
            # Allow modest rounding tolerance for 4-6 decimal quoted bank FX rates
            tolerance = max(Decimal("0.05"), quantize_money(in_amt * Decimal("0.002")))
            if abs(in_amt - expected_in) > tolerance:
                errors.append(
                    f"Exchange rate inconsistency: {out_amt:.2f} {out_ccy} * {rate} = "
                    f"{expected_in:.2f} {in_ccy}, which differs from credited amount "
                    f"{in_amt:.2f} {in_ccy} by more than allowed rounding tolerance ({tolerance:.2f})."
                )

    # 6. Date, year & cycle consistency
    if out_leg.local_date != in_leg.local_date:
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


def validate_and_consolidate_same_id_legs(
    tx_id: str,
    legs: List[TransactionRecord],
    accounts_by_id: Optional[Dict[str, AccountRecord]] = None,
) -> TransactionRecord:
    """Strictly validate that multiple canonical records sharing `tx_id` form a legitimate
    paired transfer/conversion BEFORE consolidating them into one Master record.

    NEVER consolidates unrelated transactions or >2 legs merely because one is a transfer!
    """
    if len(legs) == 1:
        if legs[0].transaction_type in TRANSFER_TRANSACTION_TYPES:
            raise ValueError(
                f"MISSING COUNTERPARTY LEG FOR TRANSFER TX '{tx_id}': "
                f"Account '{legs[0].account_id}' has a '{legs[0].transaction_type}' record "
                "with no matching counterparty leg in the same cycle."
            )
        return legs[0]
    if len(legs) != 2:
        desc = ", ".join(f"{l.account_id}({l.transaction_type}/{l.flow_direction})" for l in legs)
        raise ValueError(
            f"DUPLICATE TRANSACTION ID '{tx_id}': Found {len(legs)} canonical records ({desc}). "
            "Only a valid 2-leg owned-account transfer/conversion pair may share a Transaction ID."
        )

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
