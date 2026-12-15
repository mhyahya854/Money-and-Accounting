"""Deterministic exact monetary arithmetic, currency formatting, and rounding allocation.

Never uses IEEE-754 binary floats for accounting calculations.
"""

from __future__ import annotations

from decimal import Decimal, InvalidOperation, ROUND_HALF_UP
from typing import Iterable, List, Optional, Sequence, Tuple

TWO_PLACES = Decimal("0.01")
ZERO = Decimal("0.00")


def to_decimal(value: object, default: Optional[Decimal] = None) -> Decimal:
    """Convert string, int, Decimal, or float into a clean quantized Decimal."""
    if value is None or value == "":
        if default is not None:
            return default
        raise ValueError("Monetary value is missing.")
    if isinstance(value, Decimal):
        return value
    if isinstance(value, bool):
        raise ValueError("Boolean is not a valid monetary value.")
    text = str(value).strip().replace(",", "")
    # Strip leading currency symbols if accidentally passed
    for prefix in ("RM", "MYR", "SAR", "PKR", "USD", "EUR", "GBP", "RS.", "RS", "$", "£", "€"):
        if text.upper().startswith(prefix) and len(text) > len(prefix):
            candidate = text[len(prefix) :].strip()
            try:
                return Decimal(candidate)
            except InvalidOperation:
                pass
    try:
        return Decimal(text)
    except InvalidOperation as exc:
        raise ValueError(f"Invalid monetary amount: {value!r}") from exc


def quantize_money(amount: Decimal | str | int | float, places: Decimal = TWO_PLACES) -> Decimal:
    """Round deterministically using ROUND_HALF_UP to minor currency units."""
    return to_decimal(amount).quantize(places, rounding=ROUND_HALF_UP)


def money_str(amount: Optional[Decimal | str | int | float]) -> Optional[str]:
    """Return canonical decimal string with 2 decimal places (or None)."""
    if amount is None:
        return None
    return f"{quantize_money(amount):.2f}"


def currency_number_format(currency: str) -> str:
    """Return Excel / LibreOffice Calc compatible numeric currency format string."""
    code = (currency or "").strip().upper()
    if not code:
        return "#,##0.00"
    # Escape any quotes just in case
    safe_code = code.replace('"', "")
    return f'#,##0.00 "{safe_code}"'


def allocate_proportional(total: Decimal, weights: Sequence[Decimal]) -> List[Decimal]:
    """Deterministically allocate `total` across `weights` using largest-remainder method.

    Guarantees that sum(allocated) == quantize_money(total) exactly to 0.01,
    breaking ties deterministically by index order.
    """
    target = quantize_money(total)
    n = len(weights)
    if n == 0:
        return []
    dec_weights = [to_decimal(w) for w in weights]
    weight_sum = sum(dec_weights, Decimal("0"))
    if weight_sum == 0:
        # Equal split fallback when all weights are zero
        dec_weights = [Decimal("1")] * n
        weight_sum = Decimal(n)

    unit = TWO_PLACES
    raw_shares = [(target * w) / weight_sum for w in dec_weights]
    # Floor toward zero at 0.01 granularity
    floored: List[Decimal] = []
    remainders: List[Tuple[Decimal, int]] = []
    sign = Decimal("1") if target >= 0 else Decimal("-1")

    for idx, share in enumerate(raw_shares):
        abs_share = abs(share)
        units = int((abs_share / unit).to_integral_value(rounding="ROUND_FLOOR"))
        floor_val = sign * Decimal(units) * unit
        rem = abs_share - (Decimal(units) * unit)
        floored.append(floor_val)
        remainders.append((rem, idx))

    allocated_sum = sum(floored, ZERO)
    diff_units = int(round(abs((target - allocated_sum) / unit)))
    step = unit if target >= allocated_sum else -unit

    # Sort descending by remainder, ascending by index for total determinism
    remainders.sort(key=lambda item: (-item[0], item[1]))
    result = list(floored)
    for k in range(diff_units):
        _, target_idx = remainders[k % n]
        result[target_idx] = quantize_money(result[target_idx] + step)

    assert sum(result, ZERO) == target, f"Allocation mismatch: {sum(result, ZERO)} != {target}"
    return result


def compute_tax_inclusive_split(
    final_price: Decimal, tax_rate_percent: Decimal
) -> Tuple[Decimal, Decimal]:
    """Split a tax-inclusive final price into (pre_tax_price, tax_amount) reconciling exactly."""
    final_q = quantize_money(final_price)
    rate = to_decimal(tax_rate_percent) / Decimal("100")
    if rate <= 0:
        return final_q, ZERO
    pre_tax = quantize_money(final_q / (Decimal("1") + rate))
    tax_amt = quantize_money(final_q - pre_tax)
    return pre_tax, tax_amt


def compute_tax_exclusive(
    pre_tax_price: Decimal, tax_rate_percent: Decimal
) -> Tuple[Decimal, Decimal]:
    """Calculate (tax_amount, final_price) from a tax-exclusive base price."""
    base = quantize_money(pre_tax_price)
    rate = to_decimal(tax_rate_percent) / Decimal("100")
    tax_amt = quantize_money(base * rate)
    return tax_amt, quantize_money(base + tax_amt)


def sum_money(values: Iterable[Optional[Decimal | str | int | float]]) -> Decimal:
    total = ZERO
    for v in values:
        if v is not None and v != "":
            total += quantize_money(v)
    return quantize_money(total)
