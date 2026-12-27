"""Deterministic exact monetary arithmetic, currency formatting, and rounding allocation.

Never uses IEEE-754 binary floats for accounting calculations.
"""

from __future__ import annotations

from decimal import Decimal, InvalidOperation, ROUND_HALF_UP
import math
import re
from typing import List, Optional, Sequence, Tuple

TWO_PLACES = Decimal("0.01")
ZERO = Decimal("0.00")

# Accept commas ONLY when unambiguous English thousands grouping:
# either with an explicit decimal dot (e.g. 1,234.50) OR 2+ 3-digit groups (e.g. 1,234,567).
# Rejects decimal commas (1,50), European format (1.234,56), and ambiguous single-comma (1,234).
_UNAMBIGUOUS_COMMA_NUMBER_RE = re.compile(
    r"^[+-]?(?:\d{1,3}(?:,\d{3})+\.\d+|\d{1,3}(?:,\d{3}){2,})$"
)
_CURRENCY_PREFIXES = (
    "USD", "EUR", "GBP", "JPY", "CAD", "AUD", "CHF", "CNY", "HKD", "SGD",
    "NZD", "INR", "KRW", "AED", "SAR", "MYR", "PKR", "QAR", "KWD", "BHD",
    "OMR", "THB", "IDR", "TRY", "SEK", "NOK", "DKK", "RM", "RS.", "RS",
    "$", "€", "£", "¥",
)


def _parse_strict_decimal_text(text: str, original: object) -> Decimal:
    s = text.strip()
    if "," in s:
        if not _UNAMBIGUOUS_COMMA_NUMBER_RE.fullmatch(s):
            raise ValueError(
                f"Ambiguous or unsupported comma separator in monetary amount: {original!r}. "
                "Use dot decimal format (e.g. '1234.50' or '1,234.50')."
            )
        s = s.replace(",", "")
    try:
        dec = Decimal(s)
    except InvalidOperation as exc:
        raise ValueError(f"Invalid monetary amount: {original!r}") from exc
    if not dec.is_finite():
        raise ValueError(f"Non-finite monetary value is not allowed: {original!r}")
    return dec


def to_decimal(value: object, default: Optional[Decimal] = None) -> Decimal:
    """Convert string, int, Decimal, or float into a finite exact Decimal."""
    if value is None or value == "":
        if default is not None:
            if not default.is_finite():
                raise ValueError(f"Non-finite monetary default is not allowed: {default!r}")
            return default
        raise ValueError("Monetary value is missing.")
    if isinstance(value, bool):
        raise ValueError("Boolean is not a valid monetary value.")
    if isinstance(value, Decimal):
        if not value.is_finite():
            raise ValueError(f"Non-finite monetary value is not allowed: {value!r}")
        return value
    if isinstance(value, float):
        if not math.isfinite(value):
            raise ValueError(f"Non-finite monetary value is not allowed: {value!r}")
        return Decimal(str(value))
    if isinstance(value, int):
        return Decimal(value)

    text = str(value).strip()
    if not text:
        if default is not None:
            if not default.is_finite():
                raise ValueError(f"Non-finite monetary default is not allowed: {default!r}")
            return default
        raise ValueError("Monetary value is missing.")

    upper = text.upper()
    for prefix in _CURRENCY_PREFIXES:
        if upper.startswith(prefix) and len(text) > len(prefix):
            candidate = text[len(prefix) :].strip()
            if candidate:
                return _parse_strict_decimal_text(candidate, value)

    return _parse_strict_decimal_text(text, value)


def quantize_money(amount: Decimal | str | int | float, places: Decimal = TWO_PLACES) -> Decimal:
    """Round deterministically using ROUND_HALF_UP to minor currency units."""
    return to_decimal(amount).quantize(places, rounding=ROUND_HALF_UP)


def decimal_to_excel_number(
    amount: Decimal | str | int | float, places: Decimal = TWO_PLACES
) -> float:
    """Convert a monetary Decimal to an Excel IEEE-754 float, failing if precision is lost."""
    q = quantize_money(amount, places=places)
    as_float = float(q)
    if not math.isfinite(as_float) or Decimal(str(as_float)).quantize(places, rounding=ROUND_HALF_UP) != q:
        raise OverflowError(
            f"Monetary value {q} exceeds exact IEEE-754 Excel numeric precision at granularity {places}."
        )
    return as_float


def money_str(amount: Optional[Decimal | str | int | float]) -> Optional[str]:
    """Return canonical decimal string with 2 decimal places (or None)."""
    if amount is None:
        return None
    return f"{quantize_money(amount):.2f}"


def currency_number_format(currency: str) -> str:
    """Return Excel / LibreOffice Calc compatible numeric currency format string."""
    code = (currency or "").strip().upper()
    if not code or code.startswith("["):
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
    if any(w < 0 for w in dec_weights):
        raise ValueError("Allocation weights must be non-negative.")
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
