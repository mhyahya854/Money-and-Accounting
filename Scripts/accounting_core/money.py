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

# ISO-4217 non-2-decimal minor unit currencies (0-decimal and 3-decimal; all others default to 2).
ISO4217_MINOR_UNITS: dict[str, int] = {
    # 0 minor units
    "BIF": 0, "CLP": 0, "DJF": 0, "GNF": 0, "HUF": 0, "ISK": 0,
    "JPY": 0, "KMF": 0, "KRW": 0, "PYG": 0, "RWF": 0, "UGX": 0,
    "VND": 0, "VUV": 0, "XAF": 0, "XOF": 0, "XPF": 0,
    # 3 minor units
    "BHD": 3, "IQD": 3, "JOD": 3, "KWD": 3, "LYD": 3, "OMR": 3, "TND": 3,
}
_QUANTUM_BY_MINOR_UNITS: dict[int, Decimal] = {
    0: Decimal("1"),
    2: TWO_PLACES,
    3: Decimal("0.001"),
}


def currency_minor_units(currency: Optional[str] = None) -> int:
    """Return ISO-4217 minor unit count (0, 2, or 3) for `currency` (defaults to 2)."""
    if not currency:
        return 2
    return ISO4217_MINOR_UNITS.get(str(currency).strip().upper(), 2)


def currency_quantum(currency: Optional[str] = None) -> Decimal:
    """Return the exact Decimal quantization unit (`1`, `0.01`, or `0.001`) for `currency`."""
    return _QUANTUM_BY_MINOR_UNITS[currency_minor_units(currency)]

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


def quantize_money(
    amount: Decimal | str | int | float,
    places: Optional[Decimal] = None,
    *,
    currency: Optional[str] = None,
) -> Decimal:
    """Round deterministically using ROUND_HALF_UP to minor currency units."""
    quantum = places if places is not None else currency_quantum(currency)
    return to_decimal(amount).quantize(quantum, rounding=ROUND_HALF_UP)


def decimal_to_excel_number(
    amount: Decimal | str | int | float,
    places: Optional[Decimal] = None,
    *,
    currency: Optional[str] = None,
) -> float:
    """Convert a monetary Decimal to an Excel IEEE-754 float, failing if precision is lost."""
    quantum = places if places is not None else currency_quantum(currency)
    q = quantize_money(amount, places=quantum)
    as_float = float(q)
    if not math.isfinite(as_float) or Decimal(str(as_float)).quantize(quantum, rounding=ROUND_HALF_UP) != q:
        raise OverflowError(
            f"Monetary value {q} exceeds exact IEEE-754 Excel numeric precision at granularity {quantum}."
        )
    return as_float


def money_str(
    amount: Optional[Decimal | str | int | float],
    *,
    currency: Optional[str] = None,
) -> Optional[str]:
    """Return canonical decimal string with the currency's ISO-4217 minor units (or None)."""
    if amount is None:
        return None
    dp = currency_minor_units(currency)
    q = quantize_money(amount, currency=currency)
    return f"{q:.{dp}f}"


def currency_number_format(currency: str) -> str:
    """Return Excel / LibreOffice Calc compatible numeric currency format string."""
    code = (currency or "").strip().upper()
    dp = currency_minor_units(code)
    num_pat = "#,##0" if dp == 0 else f"#,##0.{'0' * dp}"
    if not code or code.startswith("["):
        return num_pat
    # Escape any quotes just in case
    safe_code = code.replace('"', "")
    return f'{num_pat} "{safe_code}"'


def allocate_proportional(
    total: Decimal,
    weights: Sequence[Decimal],
    *,
    currency: Optional[str] = None,
) -> List[Decimal]:
    """Deterministically allocate `total` across `weights` using largest-remainder method.

    Guarantees that sum(allocated) == quantize_money(total, currency=currency) exactly
    to the currency's minor unit (`1`, `0.01`, or `0.001`), breaking ties deterministically
    by index order.
    """
    unit = currency_quantum(currency)
    zero_u = Decimal("0").quantize(unit)
    target = quantize_money(total, places=unit)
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

    raw_shares = [(target * w) / weight_sum for w in dec_weights]
    # Floor toward zero at minor-unit granularity
    floored: List[Decimal] = []
    remainders: List[Tuple[Decimal, int]] = []
    sign = Decimal("1") if target >= 0 else Decimal("-1")

    for idx, share in enumerate(raw_shares):
        abs_share = abs(share)
        units = int((abs_share / unit).to_integral_value(rounding="ROUND_FLOOR"))
        floor_val = (sign * Decimal(units) * unit).quantize(unit)
        rem = abs_share - (Decimal(units) * unit)
        floored.append(floor_val)
        remainders.append((rem, idx))

    allocated_sum = sum(floored, zero_u)
    diff_units = int(round(abs((target - allocated_sum) / unit)))
    step = unit if target >= allocated_sum else -unit

    # Sort descending by remainder, ascending by index for total determinism
    remainders.sort(key=lambda item: (-item[0], item[1]))
    result = list(floored)
    for k in range(diff_units):
        _, target_idx = remainders[k % n]
        result[target_idx] = quantize_money(result[target_idx] + step, places=unit)

    assert sum(result, zero_u) == target, f"Allocation mismatch: {sum(result, zero_u)} != {target}"
    return result


def compute_tax_inclusive_split(
    final_price: Decimal,
    tax_rate_percent: Decimal,
    *,
    currency: Optional[str] = None,
) -> Tuple[Decimal, Decimal]:
    """Split a tax-inclusive final price into (pre_tax_price, tax_amount) reconciling exactly."""
    final_q = quantize_money(final_price, currency=currency)
    rate = to_decimal(tax_rate_percent) / Decimal("100")
    if rate <= 0:
        return final_q, quantize_money(ZERO, currency=currency)
    pre_tax = quantize_money(final_q / (Decimal("1") + rate), currency=currency)
    tax_amt = quantize_money(final_q - pre_tax, currency=currency)
    return pre_tax, tax_amt


def compute_tax_exclusive(
    pre_tax_price: Decimal,
    tax_rate_percent: Decimal,
    *,
    currency: Optional[str] = None,
) -> Tuple[Decimal, Decimal]:
    """Calculate (tax_amount, final_price) from a tax-exclusive base price."""
    base = quantize_money(pre_tax_price, currency=currency)
    rate = to_decimal(tax_rate_percent) / Decimal("100")
    tax_amt = quantize_money(base * rate, currency=currency)
    return tax_amt, quantize_money(base + tax_amt, currency=currency)
