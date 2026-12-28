"""Feature 4 — Personal Inflation, Purchasing Power, and Goal Repricing (`inflation.py`).

NOT a general product-price tracker, shopping engine, web scraper, or national CPI dashboard.
Compares verified historical purchases with comparable later verified purchases (and explicitly
dated, separated owner-supplied quotes where appropriate) to quantify changes in the owner's
actual cost of living, purchasing power, shrinkflation, geographic price differences,
exact bill-change reconciliation (price vs quantity vs interaction + overlapping tax/discount/FX
drivers), and savings-goal repricing impact.

Never invents prices, products, package sizes, quote dates, or exchange rates.
"""

from __future__ import annotations

import re
from collections import defaultdict
from dataclasses import dataclass
from datetime import date, datetime
from decimal import Decimal, ROUND_CEILING, ROUND_HALF_UP
from typing import Any, Dict, List, Optional, Sequence, Tuple

from ..money import money_str, to_decimal
from .dataset import (
    D_HUNDRED,
    D_ZERO,
    INCOME_TRANSACTION_TYPES,
    IntelligenceDataset,
    TxEntry,
    TxSpendingEffect,
    _parse_iso_date_opt as _parse_iso_date_strict,
    classify_tx_spending,
    infer_income_cycles,
    normalize_key,
    pct,
    q2,
    q2_fast as _q2_fast,
    q4,
    resolve_savings_goal_as_of,
    safe_div,
)
from .fava_primitives import ONE_DAY, slice_entry_dates

_D_ONE = Decimal("1")
_D_Q6 = Decimal("0.000001")
_D_Q4 = Decimal("0.0001")
_D_Q2 = Decimal("0.01")
_MAX_TIMELINE_POINTS = 120
_LOCAL_CACHE_LIMIT = 4096

# Compact exact Decimal unit table -> (dimension, canonical_base_unit, factor_to_base)
_UNIT_SPECS: Tuple[Tuple[str, str, Decimal, Tuple[str, ...]], ...] = (
    ("mass", "kg", _D_ONE, ("kg", "kilogram", "kilograms")),
    ("mass", "kg", Decimal("0.001"), ("g", "gm", "gms", "gram", "grams")),
    ("mass", "kg", Decimal("0.000001"), ("mg", "milligram", "milligrams")),
    ("mass", "kg", Decimal("0.45359237"), ("lb", "lbs", "pound", "pounds")),
    ("mass", "kg", Decimal("0.028349523125"), ("oz", "ounce", "ounces")),
    ("volume", "L", _D_ONE, ("l", "lt", "ltr", "ltrs", "liter", "liters", "litre", "litres")),
    ("volume", "L", Decimal("0.001"), ("ml", "milliliter", "milliliters", "millilitre", "millilitres")),
    ("volume", "L", Decimal("0.01"), ("cl",)),
    ("volume", "L", Decimal("0.1"), ("dl",)),
    ("volume", "L", Decimal("0.0295735295625"), ("fl_oz", "floz")),
    ("volume", "L", Decimal("1000"), ("m3", "cbm", "cubic_meter", "cubic_meters", "cubic_metre", "cubic_metres")),
    (
        "count",
        "pcs",
        _D_ONE,
        (
            "pc", "pcs", "piece", "pieces", "unit", "units", "ea", "each",
            "pack", "packs", "pkt", "pkts", "packet", "packets",
            "box", "boxes", "bag", "bags", "sachet", "sachets",
            "egg", "eggs", "bottle", "bottles", "can", "cans",
            "roll", "rolls", "bar", "bars", "sheet", "sheets",
            "tablet", "tablets", "capsule", "capsules",
        ),
    ),
    ("length", "m", _D_ONE, ("m", "meter", "meters", "metre", "metres")),
    ("length", "m", Decimal("0.01"), ("cm", "centimeter", "centimeters", "centimetre", "centimetres")),
    ("length", "m", Decimal("0.001"), ("mm", "millimeter", "millimeters", "millimetre", "millimetres")),
    ("length", "m", Decimal("1000"), ("km", "kilometer", "kilometers", "kilometre", "kilometres")),
    ("energy", "kWh", _D_ONE, ("kwh", "kilowatt_hour", "kilowatt_hours")),
    ("energy", "kWh", Decimal("1000"), ("mwh",)),
    ("energy", "kWh", Decimal("0.001"), ("wh",)),
    ("billing_period", "month", _D_ONE, ("month", "months", "mo", "billing_month")),
    ("billing_period", "month", Decimal("3"), ("quarter", "quarters")),
    ("billing_period", "month", Decimal("6"), ("semiannual",)),
    ("billing_period", "month", Decimal("12"), ("year", "years", "yr", "yrs")),
    ("billing_week", "week", _D_ONE, ("week", "weeks", "wk", "wks")),
    ("stay_night", "night", _D_ONE, ("night", "nights")),
    ("stay_day", "day", _D_ONE, ("day", "days")),
    ("trip", "trip", _D_ONE, ("trip", "trips", "ride", "rides", "journey", "journeys", "fare", "fares", "ticket", "tickets", "pass", "passes")),
    ("service_unit", "service", _D_ONE, ("service", "services", "session", "sessions", "visit", "visits", "serving", "servings", "meal", "meals", "cup", "cups", "haircut", "haircuts")),
)

_UNIT_TABLE: Dict[str, Tuple[str, str, Decimal]] = {
    alias: (dim, base_u, factor)
    for dim, base_u, factor, aliases in _UNIT_SPECS
    for alias in aliases
}

_CONTAINER_COUNT_UNITS = frozenset(
    {
        "pc", "pcs", "piece", "pieces", "unit", "units", "ea", "each",
        "pack", "packs", "pkt", "pkts", "packet", "packets",
        "box", "boxes", "bag", "bags", "sachet", "sachets",
        "bottle", "bottles", "can", "cans", "roll", "rolls",
    }
)
_SERVICE_ONLY_DIMS = frozenset({"billing_period", "billing_week", "stay_night", "stay_day", "trip", "service_unit"})

_WORD_NUMBERS: Dict[str, Decimal] = {
    "one": _D_ONE, "two": Decimal("2"), "three": Decimal("3"), "four": Decimal("4"),
    "five": Decimal("5"), "six": Decimal("6"), "seven": Decimal("7"), "eight": Decimal("8"),
    "nine": Decimal("9"), "ten": Decimal("10"), "twelve": Decimal("12"),
}

_CELLULAR_UPPER_TOKENS = frozenset({"2G", "3G", "4G", "5G", "6G"})
_TELECOM_TECH_CONTEXT_RE = re.compile(
    r"\b(?:lte|wifi|wi-fi|router|modem|sim|esim|mobile|phone|smartphone|iphone|samsung|galaxy|pixel|"
    r"redmi|xiaomi|oppo|vivo|huawei|oneplus|macbook|laptop|ipad|tablet|monitor|screen|display|"
    r"watch|smartwatch|lens|camera|canon|nikon|sony|jack|aux|audio|headphone|earphone|earbuds|"
    r"ssd|nvme|hdd|ram|ddr\d*|gpu|rtx|gtx|cpu|ghz|mhz|mbps|gbps|mah|prepaid|postpaid|hotspot|"
    r"network|case|cover|strap|charger|adapter|hub|powerbank|radiator|cooler|fan|usb|hdmi)\b",
    re.IGNORECASE,
)
_LENGTH_PRODUCT_CONTEXT_RE = re.compile(
    r"\b(?:cable|cord|wire|hose|ribbon|rope|string|fabric|cloth|tape|foil|wrap|cling|parchment|"
    r"aluminium|aluminum|paper|roll|extension|lead|tube|pipe|chain|belt|trim)\b",
    re.IGNORECASE,
)
_PROMO_HINT_RE = re.compile(
    r"\b(?:promo|promotional|discount|sale|offer|intro|introductory|coupon|voucher|deal|clearance)\b",
    re.IGNORECASE,
)
_VARIANT_HINT_RE = re.compile(
    r"\b(full\s+cream|low\s+fat|non[- ]?fat|skim|skimmed|semi[- ]?skimmed|lactose[- ]?free|organic|"
    r"sugar[- ]?free|zero\s+sugar|unsweetened|sweetened|diet|light|lite|decaf|regular|original|"
    r"spicy|mild|unsalted|salted|wholemeal|whole\s+wheat|white|brown|basmati|jasmine|parboiled|"
    r"arabica|robusta|pro|ultra|max|plus|mini|standard|basic|premium|deluxe|family|individual|student|"
    r"\d+\s*(?:gb|tb))\b",
    re.IGNORECASE,
)
_MULTIPACK_HINT_RE = re.compile(
    r"(?:[x×]|\b(?:of|bottles?|cans?|packs?|pkts?|packets?|boxes?|bags?|rolls?|pcs?|pieces?|units?)\b)",
    re.IGNORECASE,
)
_CLEAN_KEY_RE = re.compile(r"^[a-z0-9]+(?:_[a-z0-9]+)*$")
_WORD_NUM_PREFIX_RE = re.compile(r"^(?:one|two|three|four|five|six|seven|eight|nine|ten|twelve)\b", re.IGNORECASE)

_NUM_OR_WORD = r"(?:\d+(?:\.\d+)?|one|two|three|four|five|six|seven|eight|nine|ten|twelve)"
_SIZE_UNIT_PATTERN = (
    r"kg|kilograms?|g|gm|gms|grams?|mg|milligrams?|lbs?|pounds?|oz|ounces?|"
    r"ml|millilitres?|milliliters?|cl|dl|fl_?oz|litres?|liters?|ltrs?|ltr|lt|l|m3|cbm|"
    r"pcs?|pieces?|units?|packs?|pkts?|packets?|boxes?|bags?|sachets?|eggs?|bottles?|cans?|rolls?|bars?|sheets?|tablets?|capsules?|"
    r"metres?|meters?|cm|centimetres?|centimeters?|mm|millimetres?|millimeters?|km|kilometres?|kilometers?|"
    r"kwh|mwh|months?|quarters?|years?|weeks?|nights?"
)
_CONTAINER_WORD = r"bottles?|cans?|packs?|pkts?|packets?|boxes?|bags?|rolls?|pcs?|pieces?|units?|jars?|tins?|sachets?|bars?"

_MULTIPACK_PREFIX_RE = re.compile(
    rf"(?<![A-Za-z0-9])(?P<mult>{_NUM_OR_WORD})\s*"
    rf"(?:(?:{_CONTAINER_WORD})\s+(?:of\s+)?|[x×]\s*|(?:{_CONTAINER_WORD})\s*[x×]\s*)"
    rf"(?P<qty>{_NUM_OR_WORD})[\s-]*(?P<unit>{_SIZE_UNIT_PATTERN})\b",
    re.IGNORECASE,
)
_MULTIPACK_SUFFIX_RE = re.compile(
    rf"(?<![A-Za-z0-9])(?P<qty>\d+(?:\.\d+)?)[\s-]*(?P<unit>{_SIZE_UNIT_PATTERN})\s*[x×]\s*(?P<mult>\d+)\b",
    re.IGNORECASE,
)
_SINGLE_SIZE_RE = re.compile(
    rf"(?<![A-Za-z0-9])(?P<qty>{_NUM_OR_WORD})[\s-]*(?P<unit>{_SIZE_UNIT_PATTERN}|m)\b",
    re.IGNORECASE,
)

_SUB_CADENCE_TO_UNIT: Dict[str, Tuple[str, str, Decimal]] = {
    "monthly": ("billing_period", "month", _D_ONE),
    "quarterly": ("billing_period", "month", Decimal("3")),
    "semiannual": ("billing_period", "month", Decimal("6")),
    "annual": ("billing_period", "month", Decimal("12")),
    "weekly": ("billing_week", "week", _D_ONE),
    "biweekly": ("billing_week", "week", Decimal("2")),
}


@dataclass(slots=True)
class _ParsedMeasurement:
    dimension: str
    base_unit: str
    per_package_base_qty: Decimal
    packages_purchased: Decimal
    total_base_qty: Decimal
    raw_total_qty: Decimal
    raw_unit: str
    is_multipack: bool


@dataclass(slots=True)
class _ItemObs:
    product_key: str
    group_key: Optional[str]
    display_name: str
    brand: Optional[str]
    variant: Optional[str]
    barcode: Optional[str]
    category: str
    subcategory: str
    comparison_tier: str
    identity_confidence: str
    identity_reason: str
    country: str
    currency: str
    merchant_currency: str
    local_date: date
    income_cycle: str
    transaction_id: str
    item_id: str
    workbook_rel: str
    paid_price: Decimal
    package_shelf_price: Decimal
    line_shelf_price: Decimal
    per_package_base_qty: Optional[Decimal] = None
    packages_purchased: Decimal = _D_ONE
    is_multipack: bool = False
    dimension: Optional[str] = None
    base_unit: Optional[str] = None
    total_package_base_qty: Optional[Decimal] = None
    base_quantity: Optional[Decimal] = None
    unit_price: Optional[Decimal] = None
    unit_price_exact: Optional[Decimal] = None
    tax_amount: Optional[Decimal] = None
    tax_unit_price: Optional[Decimal] = None
    discount_amount: Decimal = D_ZERO
    service_charge_amount: Decimal = D_ZERO
    is_promotional: bool = False
    original_currency: Optional[str] = None
    original_amount: Optional[Decimal] = None
    line_original_amount: Optional[Decimal] = None
    share_ratio: Decimal = _D_ONE
    refund_adjusted: bool = False
    source: str = "verified_receipt"


@dataclass(slots=True)
class _OwnerQuote:
    quote_id: str
    product_key: str
    group_key: Optional[str]
    country: str
    currency: str
    brand: Optional[str]
    variant: Optional[str]
    barcode: Optional[str]
    comparison_tier: str
    price: Decimal
    per_package_base_qty: Decimal
    packages_purchased: Decimal
    is_multipack: bool
    dimension: str
    base_unit: str
    base_quantity: Decimal
    unit_price: Decimal
    unit_price_exact: Decimal
    quote_date: date
    merchant: str
    note: str
    includes_delivery: Optional[bool] = None
    delivery_fee: Optional[Decimal] = None
    included_components: Tuple[str, ...] = ()


def _parse_num_token(tok: str) -> Optional[Decimal]:
    s = tok.strip().lower()
    if s in _WORD_NUMBERS:
        return _WORD_NUMBERS[s]
    try:
        val = to_decimal(s)
        return val if val > D_ZERO else None
    except Exception:
        return None


def validate_goal_inline_quote(
    amount_raw: Any,
    date_raw: Any,
    *,
    effective_cutoff: date,
    require_date: bool = True,
) -> Tuple[Optional[Decimal], Optional[date], Optional[str]]:
    """Validate an owner-supplied goal price quote strictly using Feature 4's date & Decimal rules.

    Returns `(validated_amount, validated_date, error_reason)`.
    Never fabricates a missing quote date and excludes quotes dated after `effective_cutoff`.
    """
    if isinstance(amount_raw, bool) or amount_raw in (None, ""):
        return None, None, "non_positive_or_invalid_amount"
    try:
        cq_amt = q2(amount_raw)
    except Exception:
        return None, None, "non_positive_or_invalid_amount"
    if cq_amt <= D_ZERO:
        return None, None, "non_positive_or_invalid_amount"

    if date_raw in (None, ""):
        if require_date:
            return None, None, "missing_quote_date"
        return cq_amt, None, None

    cq_date = _parse_iso_date_strict(date_raw)
    if cq_date is None:
        return None, None, "invalid_quote_date"
    if cq_date > effective_cutoff:
        return None, cq_date, "future_dated_quote_excluded"
    return cq_amt, cq_date, None


def _ceil_cycles(remaining: Decimal, per_cycle: Decimal) -> int:
    """Exact integer ceiling division for positive Decimal amounts (zero float drift)."""
    if remaining <= D_ZERO:
        return 0
    q_int, rem = divmod(remaining, per_cycle)
    return int(q_int) + (1 if rem > D_ZERO else 0)


def _ceil_money(num: Decimal, den: Decimal) -> Decimal:
    """Exact Decimal division rounded UP to 0.01 so `cycles * contribution >= remaining`."""
    return (num / den).quantize(_D_Q2, rounding=ROUND_CEILING)


def _norm_key_fast(text: Optional[str]) -> str:
    if not text:
        return ""
    s = str(text)
    return s if _CLEAN_KEY_RE.match(s) else normalize_key(s)


def _normalize_unit_key(unit_of_measure: str) -> str:
    s = str(unit_of_measure).strip().lower()
    return s if s in _UNIT_TABLE else re.sub(r"[\s.-]+", "_", s).strip("_")


def normalize_measurement(
    quantity: Optional[Decimal], unit_of_measure: Optional[str]
) -> Optional[Tuple[str, str, Decimal]]:
    """Convert `(quantity, unit_of_measure)` into `(dimension, base_unit, base_quantity)`.

    Returns `None` if quantity is missing/non-positive/invalid or unit is unrecognized.
    Never converts across incompatible dimensions.
    """
    if quantity is None or isinstance(quantity, bool) or not unit_of_measure:
        return None
    if isinstance(quantity, Decimal):
        if not quantity.is_finite():
            return None
        qty = quantity
    else:
        try:
            qty = to_decimal(quantity)
        except Exception:
            return None
    if qty <= D_ZERO:
        return None
    spec = _UNIT_TABLE.get(_normalize_unit_key(unit_of_measure))
    if spec is None:
        return None
    dim, base_unit, factor = spec
    base_val = qty if factor == _D_ONE else (qty * factor)
    return dim, base_unit, base_val.quantize(_D_Q6, rounding=ROUND_HALF_UP)


def _is_false_positive_size_match(text: str, raw_span: str, unit: str, end: int) -> bool:
    """Reject telecom labels (2G-6G), model numbers (3M), storage specs, and hardware dimensions."""
    span_stripped = raw_span.strip()
    unit_lo = unit.strip().lower()
    if span_stripped in _CELLULAR_UPPER_TOKENS:
        return True
    tail = text[end : end + 4].lower()
    if tail and re.match(r"^(?:b|hz|ah|bps|px)\b", tail):
        return True
    has_tech_ctx = bool(_TELECOM_TECH_CONTEXT_RE.search(text))
    if unit_lo == "g" and re.fullmatch(r"[2-6]g", span_stripped, re.IGNORECASE):
        if span_stripped[-1] == "G" or has_tech_ctx:
            return True
    if unit_lo == "m":
        if re.fullmatch(r"3\s*m", span_stripped, re.IGNORECASE) or not re.search(r"\s", span_stripped):
            return True
        if not _LENGTH_PRODUCT_CONTEXT_RE.search(text):
            return True
    if unit_lo in ("mm", "cm") and has_tech_ctx and not _LENGTH_PRODUCT_CONTEXT_RE.search(text):
        return True
    if unit_lo in _CONTAINER_COUNT_UNITS and _WORD_NUM_PREFIX_RE.match(span_stripped):
        return True
    if unit_lo == "l" and has_tech_ctx and not re.search(r"\b(?:water|milk|juice|oil|drink|bottle|fuel|petrol|detergent|soap)\b", text, re.IGNORECASE):
        return True
    if unit_lo in ("month", "months", "quarter", "quarters", "year", "years", "week", "weeks", "night", "nights") and _WORD_NUM_PREFIX_RE.match(span_stripped):
        return True
    return False


def _parse_measurement_details(text: Optional[str], *, allow_billing_units: bool = False) -> Optional[_ParsedMeasurement]:
    """Parse package size AND package count without confusing single-package size with total quantity."""
    if not text:
        return None
    raw_text = str(text)

    if _MULTIPACK_HINT_RE.search(raw_text):
        patterns = (_MULTIPACK_PREFIX_RE, _MULTIPACK_SUFFIX_RE) if ("x" in raw_text.lower() or "×" in raw_text) else (_MULTIPACK_PREFIX_RE,)
        for pat in patterns:
            for m in pat.finditer(raw_text):
                unit = m.group("unit")
                if _is_false_positive_size_match(raw_text, m.group(0), unit, m.end()):
                    continue
                mult = _parse_num_token(m.group("mult"))
                qty = _parse_num_token(m.group("qty"))
                if mult is None or qty is None:
                    continue
                norm_pkg = normalize_measurement(qty, unit)
                if norm_pkg is None or (not allow_billing_units and norm_pkg[0] in _SERVICE_ONLY_DIMS):
                    continue
                tot_raw = qty * mult
                norm_tot = normalize_measurement(tot_raw, unit)
                if norm_tot is not None:
                    return _ParsedMeasurement(
                        dimension=norm_pkg[0],
                        base_unit=norm_pkg[1],
                        per_package_base_qty=norm_pkg[2],
                        packages_purchased=mult,
                        total_base_qty=norm_tot[2],
                        raw_total_qty=tot_raw,
                        raw_unit=unit,
                        is_multipack=mult != _D_ONE,
                    )

    for m in _SINGLE_SIZE_RE.finditer(raw_text):
        unit = m.group("unit")
        if _is_false_positive_size_match(raw_text, m.group(0), unit, m.end()):
            continue
        qty = _parse_num_token(m.group("qty"))
        if qty is None:
            continue
        norm = normalize_measurement(qty, unit)
        if norm is None or (not allow_billing_units and norm[0] in _SERVICE_ONLY_DIMS):
            continue
        return _ParsedMeasurement(
            dimension=norm[0],
            base_unit=norm[1],
            per_package_base_qty=norm[2],
            packages_purchased=_D_ONE,
            total_base_qty=norm[2],
            raw_total_qty=qty,
            raw_unit=unit,
            is_multipack=False,
        )
    return None


def parse_verified_size_text(text: Optional[str]) -> Optional[Tuple[Decimal, str]]:
    """Parse an unambiguous package size (e.g. '1 kg', '500 g', '6x330 ml', '6 bottles of 330 ml', 'two-litre') if present."""
    parsed = _parse_measurement_details(text, allow_billing_units=False)
    return (parsed.raw_total_qty, parsed.raw_unit) if parsed is not None else None


def _strip_verified_sizes(text: str) -> str:
    """Strip verified package-size tokens while preserving telecom/model/storage tokens."""
    out = text
    for pat in (_MULTIPACK_PREFIX_RE, _MULTIPACK_SUFFIX_RE, _SINGLE_SIZE_RE):
        out = pat.sub(
            lambda m, src=out: m.group(0) if _is_false_positive_size_match(src, m.group(0), m.group("unit"), m.end()) else "",
            out,
        )
    return out


def _extract_variant_tag(item: Any) -> Optional[str]:
    explicit = getattr(item, "variant", None)
    if explicit and str(explicit).strip():
        return _norm_key_fast(str(explicit))
    note = getattr(item, "note", None)
    if note and "variant=" in str(note).lower():
        for seg in str(note).split("|"):
            s = seg.strip()
            if s.lower().startswith("variant=") and s[8:].strip():
                return _norm_key_fast(s[8:].strip())
    desc = getattr(item, "description", None)
    if not desc:
        return None
    desc_s = str(desc)
    if _VARIANT_HINT_RE.search(desc_s) is None:
        return None
    found = {_norm_key_fast(m.group(1)) for m in _VARIANT_HINT_RE.finditer(desc_s)}
    return "__".join(sorted(found)) if found else None


def _derive_product_identity(item: Any) -> Tuple[str, str, str]:
    """Return `(product_key, display_name, match_tier)` without inventing missing metadata."""
    raw_tier = getattr(item, "comparison_tier", None)
    tier = "equivalent" if (raw_tier and raw_tier.strip().lower() == "equivalent") else "exact"
    raw_pk = getattr(item, "product_key", None)
    if raw_pk:
        pk = _norm_key_fast(raw_pk)
        if pk:
            return pk, item.description, tier
    barcode = (getattr(item, "barcode", None) or "").strip()
    if barcode:
        return f"barcode_{_norm_key_fast(barcode)}", item.description, tier
    desc_clean = re.sub(r"\s+", " ", _strip_verified_sizes(item.description or "").strip(" ,;-–()[]")).strip()
    brand = (getattr(item, "brand", None) or "").strip()
    raw_key = f"{brand} {desc_clean}" if (brand and brand.lower() not in desc_clean.lower()) else (desc_clean or (item.description or ""))
    return _norm_key_fast(raw_key), (desc_clean or item.description or ""), tier


def _classify_item_identity(
    item: Any, equivalent_map: Dict[str, str]
) -> Tuple[str, Optional[str], str, str, str, str, Optional[str], Optional[str]]:
    """Return `(product_key, group_key, display_name, tier, confidence, reason, brand, variant)`."""
    raw_tier = getattr(item, "comparison_tier", None)
    tier = "equivalent" if (raw_tier and raw_tier.strip().lower() == "equivalent") else "exact"
    raw_pk = getattr(item, "product_key", None)
    explicit_pk = _norm_key_fast(raw_pk) if raw_pk else ""
    brand = (getattr(item, "brand", None) or "").strip() or None
    barcode = (getattr(item, "barcode", None) or "").strip() or None
    raw_group = getattr(item, "product_group_key", None)
    group_key = _norm_key_fast(raw_group) if raw_group else None
    variant = _extract_variant_tag(item)

    if explicit_pk:
        pk, disp = explicit_pk, item.description
    elif barcode:
        pk, disp = f"barcode_{_norm_key_fast(barcode)}", item.description
    else:
        pk, disp, tier = _derive_product_identity(item)

    if not group_key and equivalent_map:
        group_key = equivalent_map.get(pk) or (equivalent_map.get(explicit_pk) if explicit_pk else None)

    if tier == "equivalent":
        return pk, (group_key or pk), disp, tier, "owner_confirmed_equivalent", "Explicitly marked equivalent tier on item.", brand, variant
    if barcode and explicit_pk:
        return pk, group_key, disp, tier, "verified_exact", "Canonical product_key and verified barcode recorded.", brand, variant
    if barcode:
        return pk, group_key, disp, tier, "verified_exact", "Verified product barcode recorded.", brand, variant
    if explicit_pk:
        return pk, group_key, disp, tier, "verified_exact", "Canonical product_key recorded.", brand, variant
    if brand and pk:
        return pk, group_key, disp, tier, "strongly_supported_inferred", "Verified brand with product description (inferred without product_key).", brand, variant
    return pk, group_key, disp, tier, "unverified", "Ambiguous description without product_key, barcode, or verified brand; excluded from verified exact inflation.", brand, variant


def _extract_item_measurement(item: Any) -> Optional[_ParsedMeasurement]:
    """Resolve package size and package count cleanly without confusing package size with total quantity."""
    raw_qty = getattr(item, "unit_quantity", None)
    raw_unit = getattr(item, "unit_of_measure", None)
    size_text = getattr(item, "size", None)
    desc_text = getattr(item, "description", None)
    note_text = getattr(item, "note", None)

    explicit_pkg_count: Optional[Decimal] = None
    for attr in ("package_count", "packages_purchased", "pack_count"):
        val = getattr(item, attr, None)
        if val is not None and not isinstance(val, bool):
            try:
                d = to_decimal(val)
                if d > D_ZERO:
                    explicit_pkg_count = d
                    break
            except Exception:
                pass
    if explicit_pkg_count is None and note_text and "=" in str(note_text):
        m_pc = re.search(r"\b(?:packs|packages|pkg_count)\s*=\s*(\d+(?:\.\d+)?)\b", str(note_text), re.IGNORECASE)
        if m_pc:
            explicit_pkg_count = _parse_num_token(m_pc.group(1))

    if raw_qty is not None and raw_unit:
        norm = normalize_measurement(raw_qty, raw_unit)
        if norm is not None:
            dim, base_u, base_qty = norm
            uk = _normalize_unit_key(str(raw_unit))
            qty_dec = raw_qty if isinstance(raw_qty, Decimal) else to_decimal(raw_qty)
            if (
                dim != "count"
                and not size_text
                and explicit_pkg_count is None
                and (not desc_text or not _MULTIPACK_HINT_RE.search(str(desc_text)))
            ):
                return _ParsedMeasurement(dim, base_u, base_qty, _D_ONE, base_qty, qty_dec, str(raw_unit), False)

            size_parsed = _parse_measurement_details(size_text, allow_billing_units=True) if size_text else None
            desc_parsed = _parse_measurement_details(desc_text, allow_billing_units=False) if desc_text else None

            # Container count ("2 packs", "6 bottles") + physical package size ("500 g", "330 ml")
            if dim == "count" and uk in _CONTAINER_COUNT_UNITS:
                phys = size_parsed if (size_parsed and size_parsed.dimension != "count") else (
                    desc_parsed if (desc_parsed and desc_parsed.dimension != "count") else None
                )
                if phys is not None:
                    per_pkg = phys.per_package_base_qty
                    tot_base = (per_pkg * qty_dec).quantize(_D_Q6, rounding=ROUND_HALF_UP)
                    return _ParsedMeasurement(phys.dimension, phys.base_unit, per_pkg, qty_dec, tot_base, tot_base, phys.base_unit, qty_dec != _D_ONE or phys.is_multipack)

            if explicit_pkg_count is not None and explicit_pkg_count != _D_ONE:
                if size_parsed and size_parsed.dimension == dim and size_parsed.base_unit == base_u and size_parsed.total_base_qty == base_qty:
                    per_pkg = (base_qty / explicit_pkg_count).quantize(_D_Q6, rounding=ROUND_HALF_UP)
                    tot_base = base_qty
                else:
                    per_pkg = base_qty
                    tot_base = (base_qty * explicit_pkg_count).quantize(_D_Q6, rounding=ROUND_HALF_UP)
                return _ParsedMeasurement(dim, base_u, per_pkg, explicit_pkg_count, tot_base, tot_base, base_u, True)

            for hint in (size_parsed, desc_parsed):
                if hint is not None and hint.dimension == dim and hint.base_unit == base_u:
                    if hint.is_multipack and hint.total_base_qty == base_qty:
                        return _ParsedMeasurement(dim, base_u, hint.per_package_base_qty, hint.packages_purchased, base_qty, qty_dec, str(raw_unit), True)
                    if D_ZERO < hint.per_package_base_qty < base_qty:
                        ratio = base_qty / hint.per_package_base_qty
                        if ratio == ratio.to_integral_value() and ratio >= Decimal("2"):
                            return _ParsedMeasurement(dim, base_u, hint.per_package_base_qty, ratio, base_qty, qty_dec, str(raw_unit), True)
            return _ParsedMeasurement(dim, base_u, base_qty, _D_ONE, base_qty, qty_dec, str(raw_unit), False)

    if size_text:
        size_parsed = _parse_measurement_details(size_text, allow_billing_units=True)
        if size_parsed is not None:
            return size_parsed
    return _parse_measurement_details(desc_text, allow_billing_units=False) if desc_text else None


def _extract_item_observation(
    entry: TxEntry,
    item: Any,
    share_ratio: Decimal,
    *,
    equivalent_map: Optional[Dict[str, str]] = None,
    refund_adjusted: bool = False,
    tx_discount_share: Decimal = D_ZERO,
    sub_override: Optional[Tuple[str, str, str, str, Decimal, Optional[str]]] = None,
    _caches: Optional[Tuple[Dict[Any, Any], Dict[Any, Any], Dict[Any, Any]]] = None,
) -> _ItemObs:
    """Extract normalized shelf unit-price observation from a canonical item without fabricating size."""
    tx = entry.tx
    if _caches is not None:
        meas_cache, id_cache, promo_cache = _caches
        mk = (
            item.unit_quantity, item.unit_of_measure, item.size, item.description, item.note,
            getattr(item, "package_count", None), getattr(item, "packages_purchased", None), getattr(item, "pack_count", None),
        )
        meas = meas_cache.get(mk, _UNSET)
        if meas is _UNSET:
            meas = _extract_item_measurement(item)
            if len(meas_cache) < _LOCAL_CACHE_LIMIT:
                meas_cache[mk] = meas
    else:
        meas_cache = id_cache = promo_cache = None
        meas = _extract_item_measurement(item)

    is_full_share = share_ratio == _D_ONE
    line_shelf_price = _q2_fast(item.final_price)
    eff_paid = line_shelf_price if is_full_share else _q2_fast(line_shelf_price * share_ratio)
    acct_ccy = tx.currency.upper().strip()
    ctry = (tx.country or "").strip() or "Unknown"
    cat = (item.category or tx.primary_category or "Uncategorized").strip()
    subcat = (item.subcategory or tx.primary_subcategory or "General").strip()

    if meas is None and sub_override is None:
        return _ItemObs(
            product_key="", group_key=None, display_name=item.description or "", brand=item.brand,
            variant=None, barcode=item.barcode, category=cat, subcategory=subcat,
            comparison_tier="exact", identity_confidence="unverified",
            identity_reason="Comparable quantity/unit of measure not recorded.",
            country=ctry, currency=acct_ccy,
            merchant_currency=(item.original_currency.upper().strip() if item.original_currency else acct_ccy),
            local_date=tx.local_date, income_cycle=tx.income_cycle.strip(),
            transaction_id=tx.transaction_id, item_id=item.item_id, workbook_rel=entry.workbook_rel,
            paid_price=eff_paid, package_shelf_price=line_shelf_price, line_shelf_price=line_shelf_price,
            share_ratio=share_ratio, refund_adjusted=refund_adjusted,
        )

    eq_map = equivalent_map or {}
    if id_cache is not None:
        ik = (
            item.product_key, item.brand, item.barcode, item.comparison_tier, item.product_group_key,
            item.description, item.note, getattr(item, "variant", None),
        )
        id_res = id_cache.get(ik)
        if id_res is None:
            id_res = _classify_item_identity(item, eq_map)
            if len(id_cache) < _LOCAL_CACHE_LIMIT:
                id_cache[ik] = id_res
    else:
        id_res = _classify_item_identity(item, eq_map)
    pk, group_key, disp, tier, id_conf, id_reason, brand, variant = id_res
    barcode = (item.barcode or "").strip() or None

    source = "verified_receipt"
    if meas is None and sub_override is not None:
        sub_key, sub_disp, sub_dim, sub_base_u, sub_units, sub_plan_tag = sub_override
        pk, disp = sub_key, sub_disp
        if sub_plan_tag:
            variant = sub_plan_tag
        id_conf = "verified_exact"
        id_reason = "Verified recurring subscription schedule reused from Feature 3."
        source = "verified_subscription_schedule"
        meas = _ParsedMeasurement(sub_dim, sub_base_u, sub_units, _D_ONE, sub_units, sub_units, sub_base_u, False)

    assert meas is not None
    orig_ccy = item.original_currency.upper().strip() if item.original_currency else None
    line_orig_amt = _q2_fast(item.original_amount) if item.original_amount is not None else None
    if (not orig_ccy or line_orig_amt is None) and len(tx.items) == 1 and tx.purchase_currency and tx.purchase_amount is not None:
        orig_ccy = tx.purchase_currency.upper().strip()
        line_orig_amt = _q2_fast(tx.purchase_amount)
    merchant_ccy = orig_ccy if orig_ccy else acct_ccy

    raw_disc = _q2_fast(item.discount_amount) if item.discount_amount else D_ZERO
    if raw_disc == D_ZERO and tx_discount_share > D_ZERO:
        raw_disc = tx_discount_share
    eff_disc = raw_disc if (is_full_share or raw_disc == D_ZERO) else _q2_fast(raw_disc * share_ratio)
    raw_svc_val = getattr(item, "service_charge_amount", D_ZERO)
    raw_svc = _q2_fast(raw_svc_val) if raw_svc_val else D_ZERO
    eff_svc = raw_svc if (is_full_share or raw_svc == D_ZERO) else _q2_fast(raw_svc * share_ratio)
    eff_tax = (
        None if item.tax_amount is None
        else (_q2_fast(item.tax_amount) if is_full_share else _q2_fast(_q2_fast(item.tax_amount) * share_ratio))
    )
    eff_orig = None if line_orig_amt is None else (line_orig_amt if is_full_share else _q2_fast(line_orig_amt * share_ratio))

    if raw_disc > D_ZERO:
        is_promo = True
    elif promo_cache is not None:
        pk_p = (item.description, item.note, tx.title)
        is_promo = promo_cache.get(pk_p)
        if is_promo is None:
            is_promo = bool(_PROMO_HINT_RE.search(f"{item.description or ''} {item.note or ''} {tx.title or ''}"))
            if len(promo_cache) < _LOCAL_CACHE_LIMIT:
                promo_cache[pk_p] = is_promo
    else:
        is_promo = bool(_PROMO_HINT_RE.search(f"{item.description or ''} {item.note or ''} {tx.title or ''}"))

    tot_pkg_qty = meas.total_base_qty
    pkgs_bought = meas.packages_purchased
    single_pkg_price = line_shelf_price if pkgs_bought == _D_ONE else _q2_fast(line_shelf_price / pkgs_bought)
    unit_price_exact = (line_shelf_price / tot_pkg_qty) if tot_pkg_qty > D_ZERO else None
    unit_price = unit_price_exact.quantize(_D_Q4, rounding=ROUND_HALF_UP) if unit_price_exact is not None else None
    basket_qty = tot_pkg_qty if is_full_share else (tot_pkg_qty * share_ratio).quantize(_D_Q6, rounding=ROUND_HALF_UP)
    tax_unit = (
        (_q2_fast(item.tax_amount) / tot_pkg_qty).quantize(_D_Q4, rounding=ROUND_HALF_UP)
        if (item.tax_amount is not None and tot_pkg_qty > D_ZERO)
        else None
    )

    return _ItemObs(
        product_key=pk, group_key=group_key, display_name=disp, brand=brand, variant=variant, barcode=barcode,
        category=cat, subcategory=subcat, comparison_tier=tier, identity_confidence=id_conf, identity_reason=id_reason,
        country=ctry, currency=acct_ccy, merchant_currency=merchant_ccy,
        local_date=tx.local_date, income_cycle=tx.income_cycle.strip(),
        transaction_id=tx.transaction_id, item_id=item.item_id, workbook_rel=entry.workbook_rel,
        paid_price=eff_paid, package_shelf_price=single_pkg_price, line_shelf_price=line_shelf_price,
        per_package_base_qty=meas.per_package_base_qty, packages_purchased=pkgs_bought, is_multipack=meas.is_multipack,
        dimension=meas.dimension, base_unit=meas.base_unit, total_package_base_qty=tot_pkg_qty,
        base_quantity=basket_qty, unit_price=unit_price, unit_price_exact=unit_price_exact,
        tax_amount=eff_tax, tax_unit_price=tax_unit, discount_amount=eff_disc, service_charge_amount=eff_svc,
        is_promotional=is_promo,
        original_currency=orig_ccy if (orig_ccy and orig_ccy != acct_ccy) else None,
        original_amount=eff_orig if (orig_ccy and orig_ccy != acct_ccy) else None,
        line_original_amount=line_orig_amt if (orig_ccy and orig_ccy != acct_ccy) else None,
        share_ratio=share_ratio, refund_adjusted=refund_adjusted, source=source,
    )


_UNSET = object()


def _compute_weighted_avg_unit(obs_list: Sequence[_ItemObs]) -> Tuple[Decimal, Decimal, Decimal, Decimal]:
    """Return `(total_paid, total_base_qty, weighted_unit_price_q4, weighted_unit_price_exact)`.

    Uses unscaled shelf unit prices weighted by personal basket quantity so rounding on
    multi-way shared splits never introduces phantom unit-price drift.
    """
    tot_paid = q2(sum((o.paid_price for o in obs_list), D_ZERO))
    tot_qty = sum((o.base_quantity for o in obs_list if o.base_quantity is not None), D_ZERO)
    if tot_qty <= D_ZERO:
        return tot_paid, D_ZERO, D_ZERO, D_ZERO
    weighted_num = sum(
        (o.unit_price_exact * o.base_quantity for o in obs_list if o.unit_price_exact is not None and o.base_quantity is not None),
        D_ZERO,
    )
    exact_u = weighted_num / tot_qty
    return tot_paid, tot_qty, exact_u.quantize(_D_Q4, rounding=ROUND_HALF_UP), exact_u


def _build_equivalent_product_map(config: Dict[str, Any]) -> Dict[str, str]:
    raw = config.get("equivalent_products")
    eq_map: Dict[str, str] = {}
    if isinstance(raw, dict):
        for k, v in raw.items():
            pk, gk = _norm_key_fast(str(k)), _norm_key_fast(str(v))
            if pk and gk:
                eq_map[pk] = gk
    elif isinstance(raw, list):
        for idx, entry in enumerate(raw):
            if not isinstance(entry, dict):
                continue
            gk = _norm_key_fast(entry.get("group_key") or entry.get("name") or f"equiv_group_{idx}")
            pks = entry.get("product_keys") or []
            if gk and isinstance(pks, list):
                for raw_pk in pks:
                    pk = _norm_key_fast(str(raw_pk))
                    if pk:
                        eq_map[pk] = gk
    return eq_map


def _parse_owner_quotes(
    raw_quotes: Sequence[Any], effective_cutoff: date, equivalent_map: Dict[str, str]
) -> Tuple[List[_OwnerQuote], List[Dict[str, Any]]]:
    """Validate owner-supplied product quotes strictly without fabricating missing dates."""
    valid_quotes: List[_OwnerQuote] = []
    issues: List[Dict[str, Any]] = []
    dedup_seen: set[Tuple[str, str, str, str, str, str, Decimal, Decimal]] = set()

    for idx, q_cfg in enumerate(raw_quotes):
        if not isinstance(q_cfg, dict):
            issues.append({"index": idx, "reason": "malformed_quote_entry"})
            continue
        pk = _norm_key_fast(q_cfg.get("product_key"))
        ccy_q = str(q_cfg.get("currency") or "").upper().strip()
        ctry_q = str(q_cfg.get("country") or "").strip()
        if not pk:
            issues.append({"index": idx, "reason": "missing_product_key"})
            continue
        if not ccy_q:
            issues.append({"index": idx, "product_key": pk, "reason": "missing_currency"})
            continue

        raw_qdate = q_cfg.get("quote_date")
        if raw_qdate in (None, ""):
            issues.append({"index": idx, "product_key": pk, "currency": ccy_q, "reason": "missing_quote_date"})
            continue
        q_date = _parse_iso_date_strict(raw_qdate)
        if q_date is None:
            issues.append({"index": idx, "product_key": pk, "currency": ccy_q, "quote_date": str(raw_qdate), "reason": "invalid_quote_date"})
            continue
        if q_date > effective_cutoff:
            issues.append({"index": idx, "product_key": pk, "currency": ccy_q, "quote_date": q_date.isoformat(), "effective_cutoff": effective_cutoff.isoformat(), "reason": "future_dated_quote_excluded"})
            continue

        try:
            q_price = q2(q_cfg["price"])
        except Exception:
            issues.append({"index": idx, "product_key": pk, "currency": ccy_q, "reason": "invalid_quote_price"})
            continue
        if q_price <= D_ZERO:
            issues.append({"index": idx, "product_key": pk, "currency": ccy_q, "price": str(q_price), "reason": "non_positive_quote_price"})
            continue

        meas: Optional[_ParsedMeasurement] = None
        if q_cfg.get("unit_quantity") not in (None, "") and q_cfg.get("unit_of_measure"):
            norm_q = normalize_measurement(q_cfg.get("unit_quantity"), str(q_cfg.get("unit_of_measure")))
            if norm_q is not None:
                dim_q, base_u_q, base_q_val = norm_q
                pkg_cnt = _D_ONE
                pkg_cnt_raw = q_cfg.get("packages_purchased") or q_cfg.get("package_count")
                if pkg_cnt_raw not in (None, ""):
                    try:
                        pc_d = to_decimal(pkg_cnt_raw)
                        if pc_d > D_ZERO:
                            pkg_cnt = pc_d
                    except Exception:
                        pass
                tot_base = (base_q_val * pkg_cnt).quantize(_D_Q6, rounding=ROUND_HALF_UP)
                meas = _ParsedMeasurement(dim_q, base_u_q, base_q_val, pkg_cnt, tot_base, tot_base, base_u_q, pkg_cnt != _D_ONE)
        elif q_cfg.get("size"):
            meas = _parse_measurement_details(str(q_cfg["size"]), allow_billing_units=True)

        if meas is None or meas.total_base_qty <= D_ZERO:
            issues.append({"index": idx, "product_key": pk, "currency": ccy_q, "reason": "missing_or_invalid_quote_measurement"})
            continue

        brand_q = str(q_cfg.get("brand") or "").strip() or None
        variant_raw = q_cfg.get("variant") or q_cfg.get("product_variant")
        variant_q = _norm_key_fast(str(variant_raw)) if variant_raw else None
        barcode_q = str(q_cfg.get("barcode") or "").strip() or None
        tier_q = "equivalent" if str(q_cfg.get("comparison_tier") or "").strip().lower() == "equivalent" else "exact"
        gk_q = _norm_key_fast(q_cfg.get("product_group_key")) if q_cfg.get("product_group_key") else equivalent_map.get(pk)
        unit_exact = q_price / meas.total_base_qty
        quote_id = str(q_cfg.get("quote_id") or f"quote:{idx + 1}:{pk}:{q_date.isoformat()}")

        dedup_key = (ctry_q.lower(), ccy_q, pk, variant_q or "", meas.base_unit, q_date.isoformat(), q_price, meas.total_base_qty)
        if dedup_key in dedup_seen:
            continue
        dedup_seen.add(dedup_key)

        raw_inc_del = q_cfg.get("includes_delivery")
        inc_del = bool(raw_inc_del) if isinstance(raw_inc_del, bool) else None
        del_fee: Optional[Decimal] = None
        if q_cfg.get("delivery_fee") not in (None, ""):
            try:
                del_fee = q2(q_cfg["delivery_fee"], currency=ccy_q)
            except Exception:
                del_fee = None
        inc_comps = tuple(
            sorted({str(c).strip().lower() for c in (q_cfg.get("included_components") or ()) if str(c).strip()})
        )
        valid_quotes.append(
            _OwnerQuote(
                quote_id=quote_id, product_key=pk, group_key=gk_q, country=ctry_q, currency=ccy_q,
                brand=brand_q, variant=variant_q, barcode=barcode_q, comparison_tier=tier_q,
                price=q_price, per_package_base_qty=meas.per_package_base_qty, packages_purchased=meas.packages_purchased,
                is_multipack=meas.is_multipack, dimension=meas.dimension, base_unit=meas.base_unit,
                base_quantity=meas.total_base_qty, unit_price=unit_exact.quantize(_D_Q4, rounding=ROUND_HALF_UP),
                unit_price_exact=unit_exact, quote_date=q_date,
                merchant=str(q_cfg.get("merchant") or q_cfg.get("vendor") or "").strip(),
                note=str(q_cfg.get("note") or "").strip(),
                includes_delivery=inc_del,
                delivery_fee=del_fee,
                included_components=inc_comps,
            )
        )

    valid_quotes.sort(key=lambda q: (q.quote_date, q.quote_id))
    return valid_quotes, issues


def compare_owner_quotes(
    old_quote: Dict[str, Any],
    new_quote: Dict[str, Any],
) -> Dict[str, Any]:
    """Compare two owner-supplied purchase quotes strictly on full landed comparable cost (Scenario 105).

    Refuses misleading raw price comparisons when one quote includes delivery (or another bundle
    component) and the other excludes it without an explicit verified add-on fee.
    """
    ccy_old = str(old_quote.get("currency") or "").strip().upper()
    ccy_new = str(new_quote.get("currency") or "").strip().upper()
    if not ccy_old or ccy_old != ccy_new:
        return {
            "comparable": False,
            "reason": "currency_mismatch_or_missing",
            "old_currency": ccy_old or None,
            "new_currency": ccy_new or None,
        }
    old_price = q2(old_quote["price"], currency=ccy_old)
    new_price = q2(new_quote["price"], currency=ccy_new)
    raw_diff = q2(new_price - old_price, currency=ccy_old)

    old_inc_del = old_quote.get("includes_delivery") if isinstance(old_quote.get("includes_delivery"), bool) else None
    new_inc_del = new_quote.get("includes_delivery") if isinstance(new_quote.get("includes_delivery"), bool) else None
    old_del_fee = q2(old_quote["delivery_fee"], currency=ccy_old) if old_quote.get("delivery_fee") not in (None, "") else None
    new_del_fee = q2(new_quote["delivery_fee"], currency=ccy_new) if new_quote.get("delivery_fee") not in (None, "") else None

    old_comps = {str(c).strip().lower() for c in (old_quote.get("included_components") or ()) if str(c).strip()}
    new_comps = {str(c).strip().lower() for c in (new_quote.get("included_components") or ()) if str(c).strip()}
    if old_inc_del is True:
        old_comps.add("delivery")
    if new_inc_del is True:
        new_comps.add("delivery")

    # Normalize delivery if explicitly provided on the delivery-excluded quote
    old_landed = old_price
    new_landed = new_price
    if old_inc_del is False and old_del_fee is not None:
        old_landed = q2(old_landed + old_del_fee, currency=ccy_old)
        old_comps.add("delivery")
    if new_inc_del is False and new_del_fee is not None:
        new_landed = q2(new_landed + new_del_fee, currency=ccy_new)
        new_comps.add("delivery")

    if old_inc_del != new_inc_del:
        if (old_inc_del is True and new_inc_del is False and new_del_fee is None) or (
            new_inc_del is True and old_inc_del is False and old_del_fee is None
        ):
            return {
                "comparable": False,
                "reason": "delivery_inclusion_mismatch_without_explicit_delivery_fee",
                "currency": ccy_old,
                "old_quoted_price": money_str(old_price, currency=ccy_old),
                "new_quoted_price": money_str(new_price, currency=ccy_new),
                "raw_quoted_difference": money_str(raw_diff, currency=ccy_old),
                "old_includes_delivery": old_inc_del,
                "new_includes_delivery": new_inc_del,
                "missing_component": "delivery_fee",
                "note": "Old and new quotes differ on whether delivery is included; supply explicit delivery_fee before comparing total cost.",
            }
    if old_comps != new_comps:
        return {
            "comparable": False,
            "reason": "included_components_mismatch",
            "currency": ccy_old,
            "old_components": sorted(old_comps),
            "new_components": sorted(new_comps),
            "old_quoted_price": money_str(old_price, currency=ccy_old),
            "new_quoted_price": money_str(new_price, currency=ccy_new),
            "raw_quoted_difference": money_str(raw_diff, currency=ccy_old),
        }

    landed_diff = q2(new_landed - old_landed, currency=ccy_old)
    landed_pct = pct(landed_diff, old_landed) if old_landed > D_ZERO else None
    return {
        "comparable": True,
        "reason": "comparable_full_landed_cost",
        "currency": ccy_old,
        "old_quoted_price": money_str(old_price, currency=ccy_old),
        "new_quoted_price": money_str(new_price, currency=ccy_new),
        "old_landed_cost": money_str(old_landed, currency=ccy_old),
        "new_landed_cost": money_str(new_landed, currency=ccy_new),
        "raw_quoted_difference": money_str(raw_diff, currency=ccy_old),
        "landed_cost_difference": money_str(landed_diff, currency=ccy_old),
        "landed_cost_change_pct": str(landed_pct) if landed_pct is not None else None,
        "compared_components": sorted(old_comps),
        "is_actually_cheaper": landed_diff < D_ZERO,
    }


def _select_latest_non_conflicting_quote(
    candidates: Sequence[_OwnerQuote], *, issues_out: List[Dict[str, Any]], context_label: str
) -> Optional[_OwnerQuote]:
    """Select chronologically latest quote; fail closed if multiple distinct unit prices conflict on the same latest date."""
    if not candidates:
        return None
    ordered = sorted(candidates, key=lambda q: (q.quote_date, q.quote_id))
    latest_date = ordered[-1].quote_date
    same_day = [q for q in ordered if q.quote_date == latest_date]
    distinct_unit_prices = {q.unit_price for q in same_day}
    if len(distinct_unit_prices) > 1:
        issues_out.append(
            {
                "context": context_label,
                "quote_date": latest_date.isoformat(),
                "quote_ids": [q.quote_id for q in same_day],
                "conflicting_unit_prices": [str(p) for p in sorted(distinct_unit_prices)],
                "reason": "conflicting_same_date_quotes",
            }
        )
        return None
    return same_day[-1]


def _validate_period_request(
    *,
    effective_as_of: date,
    baseline_cycle: Optional[str],
    comparison_cycle: Optional[str],
    baseline_start: Optional[date],
    baseline_end: Optional[date],
    comparison_start: Optional[date],
    comparison_end: Optional[date],
    baseline_year: Optional[int],
    comparison_year: Optional[int],
) -> Tuple[str, Optional[date], List[str]]:
    """Validate period selection arguments strictly and return `(mode, global_cutoff, warnings)`."""
    date_args = (baseline_start, baseline_end, comparison_start, comparison_end)
    any_date = any(x is not None for x in date_args)
    any_cycle = (baseline_cycle is not None) or (comparison_cycle is not None)
    any_year = (baseline_year is not None) or (comparison_year is not None)

    if int(any_date) + int(any_cycle) + int(any_year) > 1:
        raise ValueError("Specify only one comparison mode: explicit dates, income cycles, or annual years.")

    warnings: List[str] = []
    if any_date:
        if not all(x is not None for x in date_args):
            raise ValueError("Explicit date comparison requires all four dates: baseline_start, baseline_end, comparison_start, comparison_end.")
        assert baseline_start is not None and baseline_end is not None and comparison_start is not None and comparison_end is not None
        if baseline_start > baseline_end:
            raise ValueError(f"Reversed baseline date range: {baseline_start.isoformat()} > {baseline_end.isoformat()}.")
        if comparison_start > comparison_end:
            raise ValueError(f"Reversed comparison date range: {comparison_start.isoformat()} > {comparison_end.isoformat()}.")
        if baseline_start <= comparison_end and comparison_start <= baseline_end:
            raise ValueError("Baseline and comparison date ranges must not overlap.")
        if comparison_start < baseline_start:
            raise ValueError("Comparison date range cannot precede baseline date range.")
        if baseline_start > effective_as_of or comparison_start > effective_as_of:
            raise ValueError(f"Requested period starts after effective as_of_date ({effective_as_of.isoformat()}).")
        eff_comp_end = min(comparison_end, effective_as_of)
        if comparison_end > effective_as_of:
            warnings.append(
                f"Comparison end date {comparison_end.isoformat()} exceeds effective as_of_date {effective_as_of.isoformat()}; "
                f"clamped to {eff_comp_end.isoformat()} so no future data is included."
            )
        return "explicit_dates", eff_comp_end, warnings

    if any_cycle:
        if not baseline_cycle or not comparison_cycle:
            raise ValueError("Income-cycle comparison requires both baseline_cycle and comparison_cycle.")
        if baseline_cycle.strip().lower() == comparison_cycle.strip().lower():
            raise ValueError(f"Baseline and comparison cycles must be distinct (both set to '{baseline_cycle}').")
        return "income_cycles", None, warnings

    if any_year:
        if baseline_year is None or comparison_year is None:
            raise ValueError("Annual comparison requires both baseline_year and comparison_year.")
        if isinstance(baseline_year, bool) or isinstance(comparison_year, bool):
            raise ValueError("Annual comparison years must be integers.")
        if baseline_year >= comparison_year:
            raise ValueError(f"baseline_year ({baseline_year}) must be strictly earlier than comparison_year ({comparison_year}).")
        if comparison_year > effective_as_of.year:
            raise ValueError(f"comparison_year ({comparison_year}) exceeds effective as_of_date year ({effective_as_of.year}).")
        eff_comp_end = min(date(comparison_year, 12, 31), effective_as_of)
        if eff_comp_end < date(comparison_year, 12, 31):
            warnings.append(
                f"Annual comparison year {comparison_year} is partial (through {eff_comp_end.isoformat()}); "
                "compare carefully against full baseline year."
            )
        return "annual", eff_comp_end, warnings

    return "auto", effective_as_of, warnings


def _cost_of_living_group(category: str, subcategory: str, essential_cats: frozenset[str]) -> str:
    cat, sub = category.strip(), subcategory.strip()
    if cat == "Basic Needs":
        if sub in ("Groceries", "Fruit", "Vegetables", "Rice", "Grains", "Wheat", "Spices", "Meat", "Dairy", "Drinking Water"):
            return "groceries"
        return "other_essential"
    if cat == "Dining":
        return "food_and_beverages"
    if cat == "Housing":
        return "utilities" if sub in ("Electricity", "Water", "Gas") else "accommodation_and_rent"
    if cat == "Transportation":
        return "transportation"
    if cat == "Subscriptions":
        return "subscriptions"
    return "other_essential" if cat in essential_cats else "other_discretionary"


def _build_subscription_tx_overrides(
    dataset: IntelligenceDataset,
    entries: Sequence[TxEntry],
    *,
    currency: Optional[str],
    effective_as_of: date,
    subscription_report: Optional[Dict[str, Any]],
) -> Dict[str, Tuple[str, str, str, str, Decimal, Optional[str]]]:
    """Reuse Feature 3 subscription intelligence for comparable billing-period observations without duplicating logic."""
    has_sub_tx = any(
        e.tx.transaction_type in ("subscription_individual", "subscription_shared")
        or (e.tx.primary_category or "").strip() == "Subscriptions"
        for e in entries
    )
    if not has_sub_tx and subscription_report is None:
        return {}

    sub_rep = subscription_report
    if sub_rep is not None and sub_rep.get("as_of_date") != effective_as_of.isoformat():
        sub_rep = None
    if sub_rep is None:
        from .subscriptions import analyze_subscriptions

        sub_rep = analyze_subscriptions(dataset, currency=currency, as_of_date=effective_as_of)

    tx_overrides: Dict[str, Tuple[str, str, str, str, Decimal, Optional[str]]] = {}
    for ccy_data in (sub_rep.get("currencies") or {}).values():
        non_lfl_txs: set[str] = set()
        plan_change_txs: set[str] = set()
        for pc in ccy_data.get("price_changes") or []:
            tx_id = str(pc.get("latest_tx_id") or pc.get("transaction_id") or "")
            if not tx_id:
                continue
            if pc.get("like_for_like") is False:
                non_lfl_txs.add(tx_id)
            if pc.get("attribution") == "plan_change" or pc.get("cause") == "plan_change":
                plan_change_txs.add(tx_id)

        for sub in ccy_data.get("subscriptions") or []:
            unit_spec = _SUB_CADENCE_TO_UNIT.get(str(sub.get("cadence") or "").strip().lower())
            if unit_spec is None:
                continue
            s_key = _norm_key_fast(sub.get("service_key") or sub.get("service"))
            s_name = str(sub.get("service") or s_key)
            if not s_key:
                continue
            dim, base_u, units_per_charge = unit_spec
            tx_ids_seq = sub.get("transaction_ids") or [
                str(pay.get("transaction_id") or "") for pay in (sub.get("payment_history") or [])
            ]
            sub_has_plan_change = any(str(t) in plan_change_txs for t in tx_ids_seq)
            plan_epoch = 0
            for raw_tid in tx_ids_seq:
                tid = str(raw_tid or "")
                if not tid or tid in non_lfl_txs:
                    continue
                if tid in plan_change_txs:
                    plan_epoch += 1
                tx_overrides[tid] = (s_key, s_name, dim, base_u, units_per_charge, f"plan_epoch_{plan_epoch}" if sub_has_plan_change else None)
    return tx_overrides


def _check_pair_compatibility(b_list: Sequence[_ItemObs], c_list: Sequence[_ItemObs]) -> Tuple[bool, str, str]:
    b0, c0 = b_list[-1], c_list[-1]
    if b0.dimension != c0.dimension or b0.base_unit != c0.base_unit:
        return False, "incompatible_products", f"Incompatible measurement dimensions ({b0.dimension}/{b0.base_unit} vs {c0.dimension}/{c0.base_unit})."
    if (
        b0.comparison_tier == "equivalent"
        or c0.comparison_tier == "equivalent"
        or (b0.product_key != c0.product_key and b0.group_key and b0.group_key == c0.group_key)
    ):
        return True, "owner_confirmed_equivalent", "Owner-confirmed equivalent product replacement."

    b_brands = {o.brand.lower() for o in b_list if o.brand}
    c_brands = {o.brand.lower() for o in c_list if o.brand}
    if b_brands and c_brands and not (b_brands & c_brands):
        return False, "incompatible_products", f"Different brands ({sorted(b_brands)} vs {sorted(c_brands)}) without owner-confirmed equivalence."

    b_vars = {o.variant for o in b_list if o.variant}
    c_vars = {o.variant for o in c_list if o.variant}
    if b_vars and c_vars and not (b_vars & c_vars):
        return False, "incompatible_products", f"Different product variants ({sorted(b_vars)} vs {sorted(c_vars)}) without owner-confirmed equivalence."

    if b0.identity_confidence == "unverified" or c0.identity_confidence == "unverified":
        return False, "unverified_comparison", "Ambiguous description without canonical product_key, barcode, or verified brand."
    if ((b_brands and not c_brands) or (c_brands and not b_brands)) and (
        b0.identity_confidence != "verified_exact" or c0.identity_confidence != "verified_exact"
    ):
        return False, "unverified_comparison", "Brand missing on one side of comparison without verified barcode/product_key."

    if b0.identity_confidence == "verified_exact" and c0.identity_confidence == "verified_exact":
        return True, "verified_exact", "Verified exact product match."
    return True, "strongly_supported_inferred", "Strongly supported inferred match (verified brand + specific product identity)."


def _detect_shrinkflation(
    b_list: Sequence[_ItemObs],
    c_list: Sequence[_ItemObs],
    *,
    match_classification: str,
    b_unit_p: Decimal,
    c_unit_p: Decimal,
    quote_match: Optional[_OwnerQuote],
) -> Optional[Dict[str, Any]]:
    """Detect plausible shrinkflation on comparable single packages without confusing pack tiers or multi-packs."""
    if match_classification == "owner_confirmed_equivalent":
        return None
    b_pkgs = [o for o in b_list if o.per_package_base_qty is not None and o.per_package_base_qty > D_ZERO]
    if not b_pkgs:
        return None
    b_rep = b_pkgs[0]
    b_pack_qty, b_pack_price = b_rep.per_package_base_qty, b_rep.package_shelf_price
    assert b_pack_qty is not None

    if quote_match is not None:
        c_pack_qty = quote_match.per_package_base_qty
        c_pack_price = _q2_fast(quote_match.price / quote_match.packages_purchased) if quote_match.packages_purchased > D_ZERO else quote_match.price
        c_is_mp, c_tx_id, c_item_id, c_date, c_wb, c_quote_id = quote_match.is_multipack, None, None, quote_match.quote_date.isoformat(), None, quote_match.quote_id
    else:
        c_rep = c_list[-1]
        if c_rep.per_package_base_qty is None or c_rep.per_package_base_qty <= D_ZERO:
            return None
        c_pack_qty, c_pack_price = c_rep.per_package_base_qty, c_rep.package_shelf_price
        c_is_mp, c_tx_id, c_item_id, c_date, c_wb, c_quote_id = c_rep.is_multipack, c_rep.transaction_id, c_rep.item_id, c_rep.local_date.isoformat(), c_rep.workbook_rel, None

    if b_rep.is_multipack != c_is_mp:
        return None
    if c_pack_qty in {o.per_package_base_qty for o in b_pkgs if o.per_package_base_qty is not None}:
        return None
    if not (c_pack_qty < b_pack_qty and c_unit_p > b_unit_p):
        return None

    size_red = (b_pack_qty - c_pack_qty) / b_pack_qty
    if size_red >= Decimal("0.50") and c_pack_price < q2(b_pack_price * Decimal("0.95")):
        return None
    if not (
        c_pack_price >= q2(b_pack_price * Decimal("0.95"))
        or (size_red <= Decimal("0.40") and c_pack_price >= q2(b_pack_price * Decimal("0.90")))
    ):
        return None

    return {
        "product_key": b_rep.product_key,
        "display_name": b_rep.display_name,
        "brand": b_rep.brand,
        "country": b_rep.country,
        "currency": b_rep.currency,
        "base_unit": b_rep.base_unit,
        "classification": "possible_shrinkflation_observed_size_reduction",
        "is_confirmed_manufacturer_change": False,
        "note": "Observed smaller package size with higher effective unit price; distinct from confirmed manufacturer-wide downsizing.",
        "baseline_package_qty": str(b_pack_qty.normalize()),
        "current_package_qty": str(c_pack_qty.normalize()),
        "size_change_pct": str(pct(c_pack_qty - b_pack_qty, b_pack_qty)),
        "baseline_package_price": money_str(b_pack_price),
        "current_package_price": money_str(c_pack_price),
        "baseline_unit_price": str(b_unit_p),
        "current_unit_price": str(c_unit_p),
        "unit_price_increase_pct": str(pct(q4(c_unit_p - b_unit_p), b_unit_p)),
        "current_price_source": "owner_supplied_quote" if quote_match is not None else "verified_receipt",
        "baseline_tx_id": b_rep.transaction_id,
        "baseline_item_id": b_rep.item_id,
        "baseline_date": b_rep.local_date.isoformat(),
        "baseline_workbook_rel": b_rep.workbook_rel,
        "current_tx_id": c_tx_id,
        "current_item_id": c_item_id,
        "current_date": c_date,
        "current_workbook_rel": c_wb,
        "current_quote_id": c_quote_id,
    }


def _build_basket_timeline(
    m_obs_comparable: Sequence[_ItemObs],
    cycles_info: Sequence[Dict[str, Any]],
    matched_keys: Dict[Tuple[str, str], Decimal],
    matched_base_cost: Decimal,
    *,
    effective_cutoff: date,
    stale_price_days: int,
) -> Tuple[List[Dict[str, Any]], bool]:
    """Build multi-period fixed-basket timeline with explicit carried-forward price age & staleness disclosure."""
    if not matched_keys or not cycles_info:
        return [], False

    obs_by_cycle: Dict[str, List[_ItemObs]] = defaultdict(list)
    for o in m_obs_comparable:
        if o.local_date <= effective_cutoff and o.base_unit and (o.product_key, o.base_unit) in matched_keys:
            obs_by_cycle[o.income_cycle].append(o)

    last_known_unit_price: Dict[Tuple[str, str], Decimal] = {}
    last_observed_date: Dict[Tuple[str, str], date] = {}
    timeline: List[Dict[str, Any]] = []

    for cyc in cycles_info:
        if cyc["start_date"] > effective_cutoff:
            continue
        cyc_name = cyc["income_cycle"]
        cyc_end = min(cyc["end_date"], effective_cutoff)
        cyc_by_ku: Dict[Tuple[str, str], List[_ItemObs]] = defaultdict(list)
        for o in obs_by_cycle.get(cyc_name, ()):
            assert o.base_unit is not None
            cyc_by_ku[(o.product_key, o.base_unit)].append(o)

        fresh_here = 0
        for ku, olist in cyc_by_ku.items():
            _, _, _, wp_exact = _compute_weighted_avg_unit(olist)
            last_known_unit_price[ku] = wp_exact
            last_observed_date[ku] = max(o.local_date for o in olist)
            fresh_here += 1

        if len(last_known_unit_price) == len(matched_keys):
            cost = q2(sum((last_known_unit_price[ku] * qty for ku, qty in matched_keys.items()), D_ZERO))
            idx_val = ((cost / matched_base_cost) * D_HUNDRED).quantize(_D_Q2, rounding=ROUND_HALF_UP) if matched_base_cost > D_ZERO else None
            carried_ages = [max(0, (cyc_end - last_observed_date[ku]).days) for ku in matched_keys if ku not in cyc_by_ku]
            carried_count = len(carried_ages)
            stale_cf_count = sum(1 for a in carried_ages if a > stale_price_days)
            freshness = (
                "fresh_verified" if carried_count == 0
                else ("contains_stale_prices" if stale_cf_count > 0 else "includes_carried_forward_prices")
            )
            timeline.append(
                {
                    "period": cyc_name,
                    "period_start": cyc["start_date"].isoformat(),
                    "period_end": cyc_end.isoformat(),
                    "is_complete_cycle": bool(cyc.get("is_complete")),
                    "basket_cost": money_str(cost),
                    "index_base_100": str(idx_val) if idx_val is not None else None,
                    "fresh_items_observed": fresh_here,
                    "carried_forward_items": carried_count,
                    "max_carried_forward_age_days": max(carried_ages, default=0),
                    "stale_carried_forward_items": stale_cf_count,
                    "freshness_status": freshness,
                    "total_basket_items": len(matched_keys),
                }
            )

    if len(timeline) > _MAX_TIMELINE_POINTS:
        return timeline[-_MAX_TIMELINE_POINTS:], True
    return timeline, False


def _select_market_periods(
    mkt_label: str,
    all_mkt_obs: Sequence[_ItemObs],
    missing_mkt_rows: Sequence[Tuple[date, str, str, str, Decimal]],
    mkt_entries: Sequence[TxEntry],
    *,
    period_mode: str,
    baseline_cycle: Optional[str],
    comparison_cycle: Optional[str],
    baseline_start: Optional[date],
    baseline_end: Optional[date],
    comparison_start: Optional[date],
    comparison_end: Optional[date],
    baseline_year: Optional[int],
    comparison_year: Optional[int],
    effective_as_of: date,
) -> Dict[str, Any]:
    """Resolve baseline & comparison observation slices, effective cutoff, and duration comparability for one market."""
    all_cycles_info = infer_income_cycles(mkt_entries)
    cycle_by_lo = {c["income_cycle"].lower(): c for c in all_cycles_info}
    cyc_order = {c["income_cycle"]: idx for idx, c in enumerate(all_cycles_info)}

    comp_capable_obs = [o for o in all_mkt_obs if o.unit_price_exact is not None and not o.refund_adjusted]
    seen_cc: set[str] = set()
    cycles_with_comparable = []
    for o in comp_capable_obs:
        if o.income_cycle and o.income_cycle not in seen_cc:
            cycles_with_comparable.append(o.income_cycle)
            seen_cc.add(o.income_cycle)
    cycles_with_comparable.sort(key=lambda cn: cyc_order.get(cn, 999999))

    def _slice_by_dates(s_d: date, e_d: date) -> Tuple[List[_ItemObs], List[Tuple[date, str, str, str, Decimal]], List[TxEntry]]:
        return (
            [o for o in all_mkt_obs if s_d <= o.local_date <= e_d],
            [m for m in missing_mkt_rows if s_d <= m[0] <= e_d],
            [e for e in mkt_entries if s_d <= e.tx.local_date <= e_d],
        )

    def _slice_by_cycle(cyc_name: str, *, case_insensitive: bool = False) -> Tuple[List[_ItemObs], List[Tuple[date, str, str, str, Decimal]], List[TxEntry]]:
        if case_insensitive:
            lo = cyc_name.strip().lower()
            return (
                [o for o in all_mkt_obs if o.income_cycle.lower() == lo],
                [m for m in missing_mkt_rows if m[1].lower() == lo],
                [e for e in mkt_entries if e.tx.income_cycle.strip().lower() == lo],
            )
        return (
            [o for o in all_mkt_obs if o.income_cycle == cyc_name],
            [m for m in missing_mkt_rows if m[1] == cyc_name],
            [e for e in mkt_entries if e.tx.income_cycle.strip() == cyc_name],
        )

    period_warnings: List[str] = []
    b_start_d = b_end_d = c_start_d = c_end_d = None
    b_complete = c_complete = None
    effective_mode = period_mode

    if period_mode == "explicit_dates":
        assert baseline_start is not None and baseline_end is not None and comparison_start is not None and comparison_end is not None
        b_start_d, b_end_d = baseline_start, baseline_end
        c_start_d, c_end_d = comparison_start, min(comparison_end, effective_as_of)
        base_all, base_miss, base_txs = _slice_by_dates(b_start_d, b_end_d)
        comp_all, comp_miss, comp_txs = _slice_by_dates(c_start_d, c_end_d)
        base_label, comp_label = f"{b_start_d.isoformat()}..{b_end_d.isoformat()}", f"{c_start_d.isoformat()}..{c_end_d.isoformat()}"
        b_complete, c_complete = b_end_d <= effective_as_of, comparison_end <= effective_as_of
    elif period_mode == "annual":
        assert baseline_year is not None and comparison_year is not None
        b_start_d, b_end_d = date(baseline_year, 1, 1), date(baseline_year, 12, 31)
        c_start_d, c_end_d = date(comparison_year, 1, 1), min(date(comparison_year, 12, 31), effective_as_of)
        base_all, base_miss, base_txs = _slice_by_dates(b_start_d, b_end_d)
        comp_all, comp_miss, comp_txs = _slice_by_dates(c_start_d, c_end_d)
        base_label = str(baseline_year)
        comp_label = str(comparison_year) if c_end_d == date(comparison_year, 12, 31) else f"{comparison_year} (YTD to {c_end_d.isoformat()})"
        b_complete, c_complete = True, c_end_d == date(comparison_year, 12, 31)
    elif period_mode == "income_cycles":
        assert baseline_cycle is not None and comparison_cycle is not None
        base_label, comp_label = baseline_cycle, comparison_cycle
        base_all, base_miss, base_txs = _slice_by_cycle(baseline_cycle, case_insensitive=True)
        comp_all, comp_miss, comp_txs = _slice_by_cycle(comparison_cycle, case_insensitive=True)
        bi, ci = cycle_by_lo.get(baseline_cycle.strip().lower()), cycle_by_lo.get(comparison_cycle.strip().lower())
        if bi:
            b_start_d, b_end_d, b_complete = bi["start_date"], bi["end_date"], bool(bi["is_complete"])
        if ci:
            c_start_d, c_end_d, c_complete = ci["start_date"], min(ci["end_date"], effective_as_of), bool(ci["is_complete"])
        if not bi or not ci:
            period_warnings.append(f"Selected cycle(s) missing observations in {mkt_label}; no substitute default period used.")
    elif len(cycles_with_comparable) >= 2 or len(all_cycles_info) >= 2:
        effective_mode = "latest_verified_comparable_cycle"
        if len(cycles_with_comparable) >= 2:
            base_label, comp_label = cycles_with_comparable[0], cycles_with_comparable[-1]
            if all_cycles_info and all_cycles_info[-1]["income_cycle"] != comp_label:
                skipped = [c["income_cycle"] for c in all_cycles_info if cyc_order[c["income_cycle"]] > cyc_order.get(comp_label, -1)]
                if skipped:
                    period_warnings.append(
                        f"Newer cycle(s) {', '.join(skipped)} have no verified comparable unit-priced items; "
                        f"using latest verified comparable cycle '{comp_label}'."
                    )
        else:
            base_label, comp_label = all_cycles_info[0]["income_cycle"], all_cycles_info[-1]["income_cycle"]
        base_all, base_miss, base_txs = _slice_by_cycle(base_label)
        comp_all, comp_miss, comp_txs = _slice_by_cycle(comp_label)
        bi, ci = cycle_by_lo.get(base_label.lower()), cycle_by_lo.get(comp_label.lower())
        if bi:
            b_start_d, b_end_d, b_complete = bi["start_date"], bi["end_date"], bool(bi["is_complete"])
        if ci:
            c_start_d, c_end_d, c_complete = ci["start_date"], min(ci["end_date"], effective_as_of), bool(ci["is_complete"])
    else:
        distinct_dates = sorted({o.local_date for o in comp_capable_obs})
        if len(distinct_dates) >= 2:
            effective_mode = "intra_cycle_date_split"
            mid = len(distinct_dates) // 2
            b_start_d, b_end_d = distinct_dates[0], distinct_dates[mid - 1]
            c_start_d, c_end_d = distinct_dates[mid], distinct_dates[-1]
            base_all, base_miss, base_txs = _slice_by_dates(b_start_d, b_end_d)
            comp_all, comp_miss, comp_txs = _slice_by_dates(c_start_d, c_end_d)
            base_label, comp_label = f"{b_start_d.isoformat()}..{b_end_d.isoformat()}", f"{c_start_d.isoformat()}..{c_end_d.isoformat()}"
            b_complete = c_complete = False
            period_warnings.append("Only one income cycle exists in this market; split chronologically within the cycle (not a full multi-cycle comparison).")
        else:
            effective_mode = "single_period"
            base_all, base_miss, base_txs = list(all_mkt_obs), list(missing_mkt_rows), list(mkt_entries)
            comp_all, comp_miss, comp_txs = [], [], []
            base_label = all_cycles_info[0]["income_cycle"] if all_cycles_info else "single_period"
            comp_label = "unavailable"
            if all_cycles_info:
                b_start_d, b_end_d, b_complete = all_cycles_info[0]["start_date"], all_cycles_info[0]["end_date"], bool(all_cycles_info[0]["is_complete"])

    comp_ref_date = min(effective_as_of, c_end_d) if c_end_d is not None else effective_as_of
    if c_end_d is not None and (effective_mode in ("explicit_dates", "annual") or (effective_mode == "income_cycles" and c_complete)):
        market_cutoff = min(effective_as_of, c_end_d)
    else:
        market_cutoff = effective_as_of

    base_days = max(1, (b_end_d - b_start_d).days + 1) if (b_start_d and b_end_d) else None
    comp_days = max(1, (c_end_d - c_start_d).days + 1) if (c_start_d and c_end_d) else None
    dur_ratio = safe_div(Decimal(comp_days), Decimal(base_days), scale="0.01") if (base_days and comp_days) else None
    is_comp_dur = bool(
        effective_mode not in ("intra_cycle_date_split", "single_period")
        and dur_ratio is not None
        and Decimal("0.70") <= dur_ratio <= Decimal("1.35")
    )
    if c_complete is False and effective_mode not in ("intra_cycle_date_split", "single_period"):
        period_warnings.append(f"Comparison period '{comp_label}' is incomplete as of {effective_as_of.isoformat()}.")
    if dur_ratio is not None and not is_comp_dur and effective_mode not in ("intra_cycle_date_split", "single_period"):
        period_warnings.append(
            f"Unequal observation lengths (baseline {base_days}d vs comparison {comp_days}d); "
            "fixed-basket unit prices remain valid, but total actual spending is not directly duration-equivalent."
        )

    return {
        "all_cycles_info": all_cycles_info,
        "comp_capable_obs": comp_capable_obs,
        "base_all": base_all, "comp_all": comp_all,
        "base_miss": base_miss, "comp_miss": comp_miss,
        "base_txs": base_txs, "comp_txs": comp_txs,
        "base_label": base_label, "comp_label": comp_label,
        "b_start_d": b_start_d, "b_end_d": b_end_d, "c_start_d": c_start_d, "c_end_d": c_end_d,
        "comp_ref_date": comp_ref_date, "market_cutoff": market_cutoff,
        "comparability": {
            "mode": effective_mode,
            "baseline_start": b_start_d.isoformat() if b_start_d else None,
            "baseline_end": b_end_d.isoformat() if b_end_d else None,
            "comparison_start": c_start_d.isoformat() if c_start_d else None,
            "comparison_end": c_end_d.isoformat() if c_end_d else None,
            "baseline_days": base_days,
            "comparison_days": comp_days,
            "duration_ratio": str(dur_ratio) if dur_ratio is not None else None,
            "baseline_is_complete": b_complete,
            "comparison_is_complete": c_complete,
            "is_comparable_duration": is_comp_dur,
            "warnings": period_warnings,
        },
    }


def _basket_metrics(b_cost: Decimal, c_cost: Decimal) -> Tuple[Optional[Decimal], Optional[Decimal], Optional[Decimal]]:
    if b_cost <= D_ZERO:
        return None, None, None
    delta = q2(c_cost - b_cost)
    infl = pct(delta, b_cost)
    pp = (((b_cost / c_cost) - _D_ONE) * D_HUNDRED).quantize(_D_Q2, rounding=ROUND_HALF_UP) if c_cost > D_ZERO else None
    return delta, infl, pp


def _evaluate_market_inflation(
    mkt_country: str,
    mkt_ccy: str,
    all_mkt_obs: Sequence[_ItemObs],
    missing_mkt_rows: Sequence[Tuple[date, str, str, str, Decimal]],
    mkt_entries: Sequence[TxEntry],
    mkt_effects: Dict[int, TxSpendingEffect],
    *,
    period_mode: str,
    baseline_cycle: Optional[str],
    comparison_cycle: Optional[str],
    baseline_start: Optional[date],
    baseline_end: Optional[date],
    comparison_start: Optional[date],
    comparison_end: Optional[date],
    baseline_year: Optional[int],
    comparison_year: Optional[int],
    effective_as_of: date,
    valid_quotes: Sequence[_OwnerQuote],
    quote_issues: List[Dict[str, Any]],
    essential_cats: frozenset[str],
    stale_price_days: int,
    max_detail_items: Optional[int],
) -> Tuple[Dict[str, Any], Dict[str, Any], List[Dict[str, Any]]]:
    """Compute fixed-basket inflation, exact spend reconciliation, shrinkflation, coverage, and timeline for one market."""
    mkt_label = f"{mkt_country} ({mkt_ccy})"
    ps = _select_market_periods(
        mkt_label, all_mkt_obs, missing_mkt_rows, mkt_entries,
        period_mode=period_mode, baseline_cycle=baseline_cycle, comparison_cycle=comparison_cycle,
        baseline_start=baseline_start, baseline_end=baseline_end,
        comparison_start=comparison_start, comparison_end=comparison_end,
        baseline_year=baseline_year, comparison_year=comparison_year,
        effective_as_of=effective_as_of,
    )
    base_all, comp_all = ps["base_all"], ps["comp_all"]
    base_miss, comp_miss = ps["base_miss"], ps["comp_miss"]
    base_label, comp_label = ps["base_label"], ps["comp_label"]
    b_end_d, c_end_d = ps["b_end_d"], ps["c_end_d"]
    comp_ref_date, market_cutoff = ps["comp_ref_date"], ps["market_cutoff"]

    def _period_tx_summary(tx_list: Sequence[TxEntry]) -> Dict[str, Decimal]:
        cons_net = bank_fees = refunds = friend_shares = reg_allowance = D_ZERO
        for e in tx_list:
            eff = mkt_effects[id(e)]
            if e.tx.transaction_type == "income_regular_allowance":
                reg_allowance = _q2_fast(reg_allowance + _q2_fast(e.tx.verified_total))
            elif eff.movement_class == "spending":
                if eff.is_financial_charge:
                    bank_fees = _q2_fast(bank_fees + eff.personal_net_spend)
                else:
                    cons_net = _q2_fast(cons_net + eff.personal_net_spend)
                refunds = _q2_fast(refunds + eff.refunded_amount)
                friend_shares = _q2_fast(friend_shares + eff.friend_share)
        return {"consumption_net": cons_net, "bank_fees": bank_fees, "refunds": refunds, "friend_shares": friend_shares, "regular_allowance": reg_allowance}

    base_tx_sum = _period_tx_summary(ps["base_txs"])
    comp_tx_sum = _period_tx_summary(ps["comp_txs"])

    missing_meta_base_spend = q2(sum((m[4] for m in base_miss), D_ZERO))
    missing_meta_comp_spend = q2(sum((m[4] for m in comp_miss), D_ZERO))
    total_relevant_base_spend = max(base_tx_sum["consumption_net"], q2(sum((o.paid_price for o in base_all), missing_meta_base_spend)))
    total_relevant_comp_spend = max(comp_tx_sum["consumption_net"], q2(sum((o.paid_price for o in comp_all), missing_meta_comp_spend)))

    refund_adj_base_spend = D_ZERO
    unverified_base_obs: List[_ItemObs] = []
    verifiable_base_obs: List[_ItemObs] = []
    for o in base_all:
        if o.refund_adjusted:
            refund_adj_base_spend = _q2_fast(refund_adj_base_spend + o.paid_price)
        elif o.identity_confidence == "unverified":
            unverified_base_obs.append(o)
        else:
            verifiable_base_obs.append(o)

    verifiable_comp_obs = [o for o in comp_all if not o.refund_adjusted and o.identity_confidence != "unverified"]
    unverified_comp_obs = [o for o in comp_all if not o.refund_adjusted and o.identity_confidence == "unverified"]

    def _group_by_prod(olist: Sequence[_ItemObs]) -> Dict[Tuple[str, str, str], List[_ItemObs]]:
        g: Dict[Tuple[str, str, str], List[_ItemObs]] = defaultdict(list)
        for o in olist:
            assert o.dimension is not None and o.base_unit is not None
            g[(o.product_key, o.dimension, o.base_unit)].append(o)
        return g

    base_groups = _group_by_prod(verifiable_base_obs)
    comp_groups = _group_by_prod(verifiable_comp_obs)
    comp_by_pk_any_dim: Dict[str, List[_ItemObs]] = defaultdict(list)
    comp_by_group_dim: Dict[Tuple[str, str, str], List[_ItemObs]] = defaultdict(list)
    for o in verifiable_comp_obs:
        comp_by_pk_any_dim[o.product_key].append(o)
        if o.group_key and o.dimension and o.base_unit:
            comp_by_group_dim[(o.group_key, o.dimension, o.base_unit)].append(o)

    mkt_quotes_by_pk: Dict[str, List[_OwnerQuote]] = defaultdict(list)
    mkt_quotes_by_group: Dict[str, List[_OwnerQuote]] = defaultdict(list)
    for q in valid_quotes:
        if q.currency != mkt_ccy or (q.country and q.country.lower() != mkt_country.lower()):
            continue
        if q.quote_date > market_cutoff or (b_end_d is not None and q.quote_date <= b_end_d):
            continue
        mkt_quotes_by_pk[q.product_key].append(q)
        if q.group_key:
            mkt_quotes_by_group[q.group_key].append(q)

    unverified_comparisons: List[Dict[str, Any]] = []
    unverified_comparisons_total = 0
    unverified_base_spend = q2(sum((o.paid_price for o in unverified_base_obs), D_ZERO))
    unv_base_by_k, unv_comp_by_k = _group_by_prod(unverified_base_obs), _group_by_prod(unverified_comp_obs)
    for uk in sorted(unv_base_by_k):
        if uk in unv_comp_by_k:
            unverified_comparisons_total += 1
            if max_detail_items is None or len(unverified_comparisons) < max_detail_items:
                b_u, c_u = unv_base_by_k[uk], unv_comp_by_k[uk]
                unverified_comparisons.append(
                    {
                        "product_key": uk[0], "display_name": b_u[-1].display_name, "base_unit": uk[2],
                        "classification": "unverified_comparison", "reason": b_u[-1].identity_reason,
                        "baseline_spend": money_str(q2(sum((o.paid_price for o in b_u), D_ZERO))),
                        "baseline_tx_ids": [o.transaction_id for o in b_u[:10]],
                        "comparison_tx_ids": [o.transaction_id for o in c_u[:10]],
                    }
                )

    incompatible_comparisons: List[Dict[str, Any]] = []
    incompatible_comparisons_total = 0
    matched_items: List[Dict[str, Any]] = []
    matched_actual_keys_qty: Dict[Tuple[str, str], Decimal] = {}
    mkt_shrinkflation: List[Dict[str, Any]] = []
    mkt_shrinkflation_total = 0

    matched_base_cost = matched_comp_cost = actual_only_base_cost = actual_only_comp_cost = D_ZERO
    exact_only_base_cost = exact_only_comp_cost = equiv_base_cost = equiv_comp_cost = D_ZERO
    inferred_base_cost = inferred_comp_cost = quote_base_cost = quote_comp_cost = D_ZERO
    stale_base_cost = unmatched_verifiable_base_spend = D_ZERO
    total_actual_comp_spend_matched = total_actual_base_spend_actual_matched = D_ZERO
    total_price_effect_actual = total_consumption_effect = total_interaction_effect = D_ZERO
    total_tax_effect = total_discount_effect = total_service_charge_effect = total_fx_effect = D_ZERO
    tax_effect_available_count = fx_effect_available_count = promo_items_count = 0
    quote_item_count = actual_item_count = exact_item_count = inferred_item_count = equiv_item_count = stale_item_count = 0
    max_price_age_days = 0

    cat_basket: Dict[str, Dict[str, Any]] = {}
    col_group_basket: Dict[str, Dict[str, Any]] = {}
    cat_total_base_spend: Dict[str, Decimal] = defaultdict(lambda: D_ZERO)
    col_total_base_spend: Dict[str, Decimal] = defaultdict(lambda: D_ZERO)
    for o in base_all:
        cat_total_base_spend[o.category] = _q2_fast(cat_total_base_spend[o.category] + o.paid_price)
        grp = _cost_of_living_group(o.category, o.subcategory, essential_cats)
        col_total_base_spend[grp] = _q2_fast(col_total_base_spend[grp] + o.paid_price)
    for m_row in base_miss:
        cat_total_base_spend[m_row[2]] = _q2_fast(cat_total_base_spend[m_row[2]] + m_row[4])
        grp = _cost_of_living_group(m_row[2], m_row[3], essential_cats)
        col_total_base_spend[grp] = _q2_fast(col_total_base_spend[grp] + m_row[4])

    for gkey in sorted(base_groups):
        pk, dim, base_unit = gkey
        b_list = base_groups[gkey]
        b_paid, b_qty, b_unit_p, b_unit_exact = _compute_weighted_avg_unit(b_list)
        b_latest = b_list[-1]

        c_list = comp_groups.get(gkey)
        quote_match: Optional[_OwnerQuote] = None
        match_cls: Optional[str] = None
        match_reason = ""

        if c_list:
            ok, cls, reason = _check_pair_compatibility(b_list, c_list)
            if ok:
                match_cls, match_reason = cls, reason
            else:
                if cls == "incompatible_products":
                    incompatible_comparisons_total += 1
                    target_list = incompatible_comparisons
                else:
                    unverified_comparisons_total += 1
                    target_list = unverified_comparisons
                if max_detail_items is None or len(target_list) < max_detail_items:
                    target_list.append(
                        {
                            "product_key": pk, "display_name": b_latest.display_name, "classification": cls, "reason": reason,
                            "baseline_spend": money_str(b_paid),
                            "baseline_tx_ids": [o.transaction_id for o in b_list[:10]],
                            "comparison_tx_ids": [o.transaction_id for o in c_list[:10]],
                        }
                    )
                c_list = None

        if not c_list and b_latest.group_key:
            grp_cands = [o for o in comp_by_group_dim.get((b_latest.group_key, dim, base_unit), ()) if o.product_key != pk]
            if grp_cands:
                c_list = grp_cands
                match_cls = "owner_confirmed_equivalent"
                match_reason = f"Matched via owner-confirmed equivalent group '{b_latest.group_key}'."

        if not c_list and pk in comp_by_pk_any_dim:
            diff_dim = [o for o in comp_by_pk_any_dim[pk] if o.dimension != dim or o.base_unit != base_unit]
            if diff_dim:
                incompatible_comparisons_total += 1
                if max_detail_items is None or len(incompatible_comparisons) < max_detail_items:
                    incompatible_comparisons.append(
                        {
                            "product_key": pk, "display_name": b_latest.display_name, "classification": "incompatible_products",
                            "reason": f"Incompatible measurement dimensions ({dim}/{base_unit} vs {diff_dim[-1].dimension}/{diff_dim[-1].base_unit}).",
                            "baseline_spend": money_str(b_paid),
                            "baseline_tx_ids": [o.transaction_id for o in b_list[:10]],
                            "comparison_tx_ids": [o.transaction_id for o in diff_dim[:10]],
                        }
                    )

        if not c_list:
            q_cands = [
                q for q in mkt_quotes_by_pk.get(pk, ())
                if q.dimension == dim and q.base_unit == base_unit
                and (not b_latest.variant or not q.variant or b_latest.variant == q.variant)
                and (q.comparison_tier == "equivalent" or b_latest.comparison_tier == "equivalent" or not b_latest.brand or not q.brand or b_latest.brand.lower() == q.brand.lower())
            ]
            if not q_cands and b_latest.group_key:
                q_cands = [q for q in mkt_quotes_by_group.get(b_latest.group_key, ()) if q.dimension == dim and q.base_unit == base_unit]
            q_sel = _select_latest_non_conflicting_quote(q_cands, issues_out=quote_issues, context_label=f"basket:{mkt_label}:{pk}")
            if q_sel is not None:
                quote_match = q_sel
                if q_sel.comparison_tier == "equivalent" or b_latest.comparison_tier == "equivalent" or q_sel.product_key != pk:
                    match_cls, match_reason = "owner_confirmed_equivalent", "Owner-supplied quote for equivalent product."
                elif b_latest.identity_confidence == "verified_exact":
                    match_cls, match_reason = "verified_exact", "Owner-supplied quote matched to verified exact product."
                else:
                    match_cls, match_reason = "strongly_supported_inferred", "Owner-supplied quote matched to strongly supported product."

        if not c_list and quote_match is None:
            unmatched_verifiable_base_spend = _q2_fast(unmatched_verifiable_base_spend + b_paid)
            continue

        assert match_cls is not None
        quote_used = quote_match is not None
        if quote_used:
            assert quote_match is not None
            c_unit_p, c_unit_exact = quote_match.unit_price, quote_match.unit_price_exact
            c_paid, c_qty, c_obs_date, c_merchant_ccy = None, None, quote_match.quote_date, quote_match.currency
        else:
            assert c_list is not None
            c_paid, c_qty, c_unit_p, c_unit_exact = _compute_weighted_avg_unit(c_list)
            c_obs_date, c_merchant_ccy = max(o.local_date for o in c_list), c_list[-1].merchant_currency

        fixed_base = q2(b_unit_exact * b_qty)
        fixed_comp = q2(c_unit_exact * b_qty)
        fixed_delta = q2(fixed_comp - fixed_base)
        unit_delta = q4(c_unit_p - b_unit_p)
        unit_chg_pct = pct(unit_delta, b_unit_p)

        matched_base_cost = _q2_fast(matched_base_cost + fixed_base)
        matched_comp_cost = _q2_fast(matched_comp_cost + fixed_comp)
        if match_cls == "verified_exact":
            exact_item_count += 1
            exact_only_base_cost = _q2_fast(exact_only_base_cost + fixed_base)
            exact_only_comp_cost = _q2_fast(exact_only_comp_cost + fixed_comp)
        elif match_cls == "strongly_supported_inferred":
            inferred_item_count += 1
            inferred_base_cost = _q2_fast(inferred_base_cost + fixed_base)
            inferred_comp_cost = _q2_fast(inferred_comp_cost + fixed_comp)
        else:
            equiv_item_count += 1
            equiv_base_cost = _q2_fast(equiv_base_cost + fixed_base)
            equiv_comp_cost = _q2_fast(equiv_comp_cost + fixed_comp)

        price_eff = fixed_delta
        consumption_eff = interaction_eff = actual_spend_diff = tax_eff = disc_eff = svc_eff = fx_eff = merchant_local_inflation_pct = None
        item_promo_flag = any(o.is_promotional for o in b_list)

        if quote_used:
            quote_item_count += 1
            quote_base_cost = _q2_fast(quote_base_cost + fixed_base)
            quote_comp_cost = _q2_fast(quote_comp_cost + fixed_comp)
        else:
            assert c_list is not None and c_paid is not None and c_qty is not None
            actual_item_count += 1
            matched_actual_keys_qty[(pk, base_unit)] = b_qty
            actual_only_base_cost = _q2_fast(actual_only_base_cost + fixed_base)
            actual_only_comp_cost = _q2_fast(actual_only_comp_cost + fixed_comp)
            total_actual_base_spend_actual_matched = _q2_fast(total_actual_base_spend_actual_matched + b_paid)
            total_actual_comp_spend_matched = _q2_fast(total_actual_comp_spend_matched + c_paid)

            # Exact 3-term additive reconciliation: (c_paid - b_paid) == price + quantity + interaction
            actual_spend_diff = q2(c_paid - b_paid)
            consumption_eff = q2((c_qty - b_qty) * b_unit_exact)
            interaction_eff = q2(actual_spend_diff - price_eff - consumption_eff)
            total_price_effect_actual = _q2_fast(total_price_effect_actual + price_eff)
            total_consumption_effect = _q2_fast(total_consumption_effect + consumption_eff)
            total_interaction_effect = _q2_fast(total_interaction_effect + interaction_eff)

            item_promo_flag = item_promo_flag or any(o.is_promotional for o in c_list)
            if item_promo_flag:
                promo_items_count += 1

            if all(o.tax_amount is not None for o in b_list) and all(o.tax_amount is not None for o in c_list):
                b_tax_u = sum((o.tax_amount for o in b_list if o.tax_amount is not None), D_ZERO) / b_qty if b_qty > D_ZERO else D_ZERO
                c_tax_u = sum((o.tax_amount for o in c_list if o.tax_amount is not None), D_ZERO) / c_qty if c_qty > D_ZERO else D_ZERO
                tax_eff = q2((c_tax_u - b_tax_u) * b_qty)
                total_tax_effect = _q2_fast(total_tax_effect + tax_eff)
                tax_effect_available_count += 1

            b_disc_u = sum((o.discount_amount for o in b_list), D_ZERO) / b_qty if b_qty > D_ZERO else D_ZERO
            c_disc_u = sum((o.discount_amount for o in c_list), D_ZERO) / c_qty if c_qty > D_ZERO else D_ZERO
            disc_eff = q2(-(c_disc_u - b_disc_u) * b_qty)
            total_discount_effect = _q2_fast(total_discount_effect + disc_eff)

            b_svc_u = sum((o.service_charge_amount for o in b_list), D_ZERO) / b_qty if b_qty > D_ZERO else D_ZERO
            c_svc_u = sum((o.service_charge_amount for o in c_list), D_ZERO) / c_qty if c_qty > D_ZERO else D_ZERO
            svc_eff = q2((c_svc_u - b_svc_u) * b_qty)
            total_service_charge_effect = _q2_fast(total_service_charge_effect + svc_eff)

            c_latest = c_list[-1]
            if (
                b_latest.original_currency
                and b_latest.original_currency == c_latest.original_currency
                and b_latest.original_currency != mkt_ccy
                and all(o.original_amount is not None for o in b_list)
                and all(o.original_amount is not None for o in c_list)
            ):
                b_orig_tot = sum((o.original_amount for o in b_list if o.original_amount is not None), D_ZERO)
                c_orig_tot = sum((o.original_amount for o in c_list if o.original_amount is not None), D_ZERO)
                if b_orig_tot > D_ZERO and c_orig_tot > D_ZERO and b_qty > D_ZERO and c_qty > D_ZERO:
                    b_orig_u, c_orig_u = b_orig_tot / b_qty, c_orig_tot / c_qty
                    fx_eff = q2(((c_paid / c_orig_tot) - (b_paid / b_orig_tot)) * c_orig_u * b_qty)
                    total_fx_effect = _q2_fast(total_fx_effect + fx_eff)
                    fx_effect_available_count += 1
                    merchant_local_inflation_pct = pct(q4(c_orig_u - b_orig_u), q4(b_orig_u))

        sf_entry = _detect_shrinkflation(
            b_list, c_list or (), match_classification=match_cls, b_unit_p=b_unit_p, c_unit_p=c_unit_p, quote_match=quote_match
        )
        if sf_entry is not None:
            mkt_shrinkflation_total += 1
            if max_detail_items is None or len(mkt_shrinkflation) < max_detail_items:
                mkt_shrinkflation.append(sf_entry)

        age_days = max(0, (comp_ref_date - c_obs_date).days)
        max_price_age_days = max(max_price_age_days, age_days)
        is_stale = age_days > stale_price_days
        if is_stale:
            stale_item_count += 1
            stale_base_cost = _q2_fast(stale_base_cost + fixed_base)

        cat_name = b_latest.category
        cb = cat_basket.setdefault(cat_name, {"category": cat_name, "baseline_cost": D_ZERO, "current_cost": D_ZERO, "item_count": 0, "subcategories": defaultdict(lambda: {"baseline": D_ZERO, "current": D_ZERO, "count": 0})})
        cb["baseline_cost"] = _q2_fast(cb["baseline_cost"] + fixed_base)
        cb["current_cost"] = _q2_fast(cb["current_cost"] + fixed_comp)
        cb["item_count"] += 1
        sub_slot = cb["subcategories"][b_latest.subcategory]
        sub_slot["baseline"] = _q2_fast(sub_slot["baseline"] + fixed_base)
        sub_slot["current"] = _q2_fast(sub_slot["current"] + fixed_comp)
        sub_slot["count"] += 1

        col_grp = _cost_of_living_group(cat_name, b_latest.subcategory, essential_cats)
        gb = col_group_basket.setdefault(col_grp, {"group": col_grp, "baseline_cost": D_ZERO, "current_cost": D_ZERO, "item_count": 0})
        gb["baseline_cost"] = _q2_fast(gb["baseline_cost"] + fixed_base)
        gb["current_cost"] = _q2_fast(gb["current_cost"] + fixed_comp)
        gb["item_count"] += 1

        if max_detail_items is None or len(matched_items) < max_detail_items:
            matched_items.append(
                {
                    "product_key": pk, "display_name": b_latest.display_name, "brand": b_latest.brand,
                    "variant": b_latest.variant, "barcode": b_latest.barcode,
                    "category": cat_name, "subcategory": b_latest.subcategory, "cost_of_living_group": col_grp,
                    "comparison_kind": "equivalent_replacement" if match_cls == "owner_confirmed_equivalent" else "exact_product",
                    "match_classification": match_cls, "match_reason": match_reason,
                    "current_price_source": "owner_supplied_quote" if quote_used else (c_list[-1].source if c_list else "verified_receipt"),
                    "merchant_billing_currency": c_merchant_ccy, "account_deduction_currency": mkt_ccy,
                    "base_unit": base_unit, "dimension": dim,
                    "baseline_quantity": str(b_qty.normalize()),
                    "comparison_quantity": str(c_qty.normalize()) if c_qty is not None else None,
                    "baseline_unit_price": str(b_unit_p), "current_unit_price": str(c_unit_p),
                    "unit_price_change": str(unit_delta),
                    "unit_price_change_pct": str(unit_chg_pct) if unit_chg_pct is not None else None,
                    "fixed_basket_baseline_cost": money_str(fixed_base),
                    "fixed_basket_current_cost": money_str(fixed_comp),
                    "fixed_basket_monetary_change": money_str(fixed_delta),
                    "actual_baseline_spend": money_str(b_paid),
                    "actual_comparison_spend": money_str(c_paid) if c_paid is not None else None,
                    "actual_spend_change": money_str(actual_spend_diff) if actual_spend_diff is not None else None,
                    "attribution": {
                        "price_effect": money_str(price_eff),
                        "consumption_quantity_effect": money_str(consumption_eff) if consumption_eff is not None else None,
                        "price_quantity_interaction_effect": money_str(interaction_eff) if interaction_eff is not None else None,
                        "tax_effect": money_str(tax_eff) if tax_eff is not None else None,
                        "discount_effect": money_str(disc_eff) if disc_eff is not None else None,
                        "service_charge_effect": money_str(svc_eff) if svc_eff is not None else None,
                        "fx_effect": money_str(fx_eff) if fx_eff is not None else None,
                        "merchant_local_price_change_pct": str(merchant_local_inflation_pct) if merchant_local_inflation_pct is not None else None,
                        "promotional_price_involved": item_promo_flag,
                    },
                    "shrinkflation_detected": sf_entry is not None,
                    "observed_price_date": c_obs_date.isoformat(),
                    "price_age_days": age_days, "is_stale_price": is_stale,
                    "baseline_tx_ids": [o.transaction_id for o in (b_list[:max_detail_items] if max_detail_items else b_list)],
                    "comparison_tx_ids": [] if quote_used else [o.transaction_id for o in ((c_list or ())[:max_detail_items] if max_detail_items else (c_list or ()))],
                    "comparison_quote_id": quote_match.quote_id if quote_match is not None else None,
                    "comparison_quote_date": quote_match.quote_date.isoformat() if quote_match is not None else None,
                    "comparison_quote_merchant": quote_match.merchant if quote_match is not None else None,
                }
            )

    matched_count = actual_item_count + quote_item_count
    total_base_comparable_groups = len(base_groups)
    total_base_items_all = total_base_comparable_groups + len(base_miss) + sum(1 for o in base_all if o.refund_adjusted) + len(unv_base_by_k)
    verified_comparable_base_spend = q2(sum((o.paid_price for o in verifiable_base_obs), D_ZERO))
    excluded_missing_or_ambig_spend = q2(missing_meta_base_spend + unverified_base_spend + refund_adj_base_spend)

    coverage_spend_pct = pct(matched_base_cost, total_relevant_base_spend) if total_relevant_base_spend > D_ZERO else D_ZERO
    comparable_spend_cov_pct = pct(matched_base_cost, verified_comparable_base_spend) if verified_comparable_base_spend > D_ZERO else D_ZERO
    coverage_item_pct = pct(Decimal(matched_count), Decimal(total_base_items_all)) if total_base_items_all > 0 else D_ZERO
    comparable_item_cov_pct = pct(Decimal(matched_count), Decimal(total_base_comparable_groups)) if total_base_comparable_groups > 0 else D_ZERO
    quote_basket_share_pct = pct(quote_comp_cost, matched_comp_cost) if matched_comp_cost > D_ZERO else D_ZERO

    if matched_count == 0 or matched_base_cost <= D_ZERO:
        coverage_status, basket_delta, basket_infl_pct, purchasing_power_pct, equiv_pp_budget, is_broad_col = "insufficient_data", None, None, None, None, False
    else:
        coverage_status = "sufficient" if (coverage_spend_pct or D_ZERO) >= Decimal("50") else "partial_coverage"
        basket_delta, basket_infl_pct, purchasing_power_pct = _basket_metrics(matched_base_cost, matched_comp_cost)
        equiv_pp_budget = q2((matched_base_cost * matched_base_cost) / matched_comp_cost) if matched_comp_cost > D_ZERO else None
        is_broad_col = bool(coverage_status == "sufficient" and actual_item_count > 0 and (quote_basket_share_pct or D_ZERO) < Decimal("50") and stale_item_count == 0)

    actual_delta, actual_infl_pct, actual_pp_pct = _basket_metrics(actual_only_base_cost, actual_only_comp_cost)
    exact_delta, exact_infl_pct, exact_pp_pct = _basket_metrics(exact_only_base_cost, exact_only_comp_cost)

    allowance_pp: Optional[Dict[str, Any]] = None
    if base_tx_sum["regular_allowance"] > D_ZERO and comp_tx_sum["regular_allowance"] > D_ZERO and matched_base_cost > D_ZERO and matched_comp_cost > D_ZERO:
        b_allow, c_allow = base_tx_sum["regular_allowance"], comp_tx_sum["regular_allowance"]
        basket_mult = matched_comp_cost / matched_base_cost
        real_pp_chg = (((c_allow / b_allow) / basket_mult - _D_ONE) * D_HUNDRED).quantize(_D_Q2, rounding=ROUND_HALF_UP)
        allowance_pp = {
            "baseline_verified_regular_allowance": money_str(b_allow),
            "comparison_verified_regular_allowance": money_str(c_allow),
            "nominal_allowance_change_pct": str(pct(q2(c_allow - b_allow), b_allow)),
            "real_allowance_purchasing_power_change_pct": str(real_pp_chg),
            "allowance_needed_for_comparable_matched_basket": money_str(q2(b_allow * basket_mult)),
            "basis_note": "Computed using matched fixed-basket inflation; reflects matched basket rather than unmeasured expenditure.",
        }

    timeline_cutoff = min(market_cutoff, c_end_d) if c_end_d is not None else market_cutoff
    period_timeline, timeline_truncated = _build_basket_timeline(
        ps["comp_capable_obs"], ps["all_cycles_info"], matched_actual_keys_qty, actual_only_base_cost,
        effective_cutoff=timeline_cutoff, stale_price_days=stale_price_days,
    )

    cat_basket_ser = []
    for cb in sorted(cat_basket.values(), key=lambda x: x["category"]):
        c_delta, c_infl, c_pp = _basket_metrics(cb["baseline_cost"], cb["current_cost"])
        c_tot_base = cat_total_base_spend.get(cb["category"], cb["baseline_cost"])
        cat_basket_ser.append(
            {
                "category": cb["category"],
                "baseline_cost": money_str(cb["baseline_cost"]),
                "current_cost": money_str(cb["current_cost"]),
                "monetary_change": money_str(c_delta) if c_delta is not None else "0.00",
                "inflation_pct": str(c_infl) if c_infl is not None else None,
                "purchasing_power_change_pct": str(c_pp) if c_pp is not None else None,
                "matched_item_count": cb["item_count"],
                "total_category_baseline_spend": money_str(c_tot_base),
                "category_spend_coverage_pct": str(pct(cb["baseline_cost"], c_tot_base)) if c_tot_base > D_ZERO else "0.00",
                "by_subcategory": [
                    {
                        "subcategory": sname,
                        "baseline_cost": money_str(sval["baseline"]),
                        "current_cost": money_str(sval["current"]),
                        "monetary_change": money_str(q2(sval["current"] - sval["baseline"])),
                        "inflation_pct": str(pct(q2(sval["current"] - sval["baseline"]), sval["baseline"])) if sval["baseline"] > D_ZERO else None,
                        "matched_item_count": sval["count"],
                    }
                    for sname, sval in sorted(cb["subcategories"].items())
                ],
            }
        )

    col_groups_ser = []
    for grp_name in sorted(set(col_group_basket) | set(col_total_base_spend)):
        gb, g_tot_base = col_group_basket.get(grp_name), col_total_base_spend.get(grp_name, D_ZERO)
        if gb:
            g_delta, g_infl, g_pp = _basket_metrics(gb["baseline_cost"], gb["current_cost"])
            col_groups_ser.append(
                {
                    "group": grp_name, "total_baseline_spend": money_str(g_tot_base),
                    "matched_baseline_cost": money_str(gb["baseline_cost"]), "matched_current_cost": money_str(gb["current_cost"]),
                    "monetary_change": money_str(g_delta) if g_delta is not None else None,
                    "inflation_pct": str(g_infl) if g_infl is not None else None,
                    "purchasing_power_change_pct": str(g_pp) if g_pp is not None else None,
                    "spend_coverage_pct": str(pct(gb["baseline_cost"], g_tot_base)) if g_tot_base > D_ZERO else "0.00",
                    "matched_item_count": gb["item_count"],
                }
            )
        elif g_tot_base > D_ZERO:
            col_groups_ser.append(
                {
                    "group": grp_name, "total_baseline_spend": money_str(g_tot_base),
                    "matched_baseline_cost": "0.00", "matched_current_cost": "0.00",
                    "monetary_change": None, "inflation_pct": None, "purchasing_power_change_pct": None,
                    "spend_coverage_pct": "0.00", "matched_item_count": 0,
                }
            )

    actual_spend_change_matched = q2(total_actual_comp_spend_matched - total_actual_base_spend_actual_matched)
    reconciled_sum = q2(total_price_effect_actual + total_consumption_effect + total_interaction_effect)

    market_out: Dict[str, Any] = {
        "country": mkt_country,
        "country_unverified": mkt_country == "Unknown",
        "currency": mkt_ccy,
        "account_deduction_currency": mkt_ccy,
        "merchant_billing_currencies_observed": sorted({o.merchant_currency for o in all_mkt_obs} | ({mkt_ccy} if missing_mkt_rows else set())),
        "baseline_period": base_label,
        "comparison_period": comp_label,
        "effective_comparison_cutoff": market_cutoff.isoformat(),
        "period_comparability": ps["comparability"],
        "coverage": {
            "status": coverage_status,
            "represents_complete_cost_of_living": is_broad_col,
            "matched_items": matched_count,
            "total_baseline_items": total_base_items_all,
            "comparable_baseline_items": total_base_comparable_groups,
            "item_coverage_pct": str(coverage_item_pct),
            "comparable_item_coverage_pct": str(comparable_item_cov_pct),
            "spend_coverage_pct": str(coverage_spend_pct),
            "comparable_spend_coverage_pct": str(comparable_spend_cov_pct),
            "total_relevant_baseline_expenditure": money_str(total_relevant_base_spend),
            "verified_comparable_baseline_expenditure": money_str(verified_comparable_base_spend),
            "matched_baseline_expenditure": money_str(matched_base_cost),
            "excluded_missing_metadata_expenditure": money_str(excluded_missing_or_ambig_spend),
            "excluded_missing_size_expenditure": money_str(missing_meta_base_spend),
            "excluded_unverified_identity_expenditure": money_str(unverified_base_spend),
            "excluded_refund_adjusted_expenditure": money_str(refund_adj_base_spend),
            "excluded_unmatched_baseline_expenditure": money_str(unmatched_verifiable_base_spend),
            "actual_receipt_items": actual_item_count,
            "quoted_items": quote_item_count,
            "quote_derived_baseline_spend": money_str(quote_base_cost),
            "quote_derived_current_basket_cost": money_str(quote_comp_cost),
            "quote_share_of_matched_basket_pct": str(quote_basket_share_pct),
            "stale_threshold_days": stale_price_days,
            "stale_observation_count": stale_item_count,
            "stale_baseline_expenditure": money_str(stale_base_cost),
            "exact_match_items": exact_item_count,
            "exact_match_baseline_expenditure": money_str(exact_only_base_cost),
            "inferred_match_items": inferred_item_count,
            "inferred_match_baseline_expenditure": money_str(inferred_base_cost),
            "equivalent_match_items": equiv_item_count,
            "equivalent_match_baseline_expenditure": money_str(equiv_base_cost),
            "max_price_age_days": max_price_age_days if matched_count else None,
        },
        "fixed_basket": {
            "scope": "matched_fixed_basket_only" if not is_broad_col else "broad_matched_fixed_basket",
            "is_broad_cost_of_living_index": is_broad_col,
            "basket_scope_note": (
                "Measures price change on matched comparable items only; distinct from complete cost of living."
                if not is_broad_col
                else "Covers at least 50% of relevant baseline expenditure with fresh actual purchases; still reflects matched basket items."
            ),
            "baseline_cost": money_str(matched_base_cost),
            "current_cost": money_str(matched_comp_cost),
            "monetary_change": money_str(basket_delta) if basket_delta is not None else None,
            "personal_inflation_pct": str(basket_infl_pct) if basket_infl_pct is not None else None,
            "overall_cost_of_living_inflation_pct": str(basket_infl_pct) if is_broad_col and basket_infl_pct is not None else None,
            "purchasing_power_change_pct": str(purchasing_power_pct) if purchasing_power_pct is not None else None,
            "equivalent_purchasing_power_of_baseline_budget": money_str(equiv_pp_budget) if equiv_pp_budget is not None else None,
            "lifestyle_cost_multiplier": str(safe_div(matched_comp_cost, matched_base_cost, scale="0.0001")) if (matched_count and matched_base_cost > D_ZERO) else None,
            "actual_comparison_spend_on_basket_items": money_str(total_actual_comp_spend_matched),
            "actual_purchases_only": {
                "item_count": actual_item_count, "baseline_cost": money_str(actual_only_base_cost),
                "current_cost": money_str(actual_only_comp_cost),
                "monetary_change": money_str(actual_delta) if actual_delta is not None else None,
                "personal_inflation_pct": str(actual_infl_pct) if actual_infl_pct is not None else None,
                "purchasing_power_change_pct": str(actual_pp_pct) if actual_pp_pct is not None else None,
            },
            "exact_products_only": {
                "item_count": exact_item_count, "baseline_cost": money_str(exact_only_base_cost),
                "current_cost": money_str(exact_only_comp_cost),
                "monetary_change": money_str(exact_delta) if exact_delta is not None else None,
                "personal_inflation_pct": str(exact_infl_pct) if exact_infl_pct is not None else None,
                "purchasing_power_change_pct": str(exact_pp_pct) if exact_pp_pct is not None else None,
            },
            "equivalent_replacements_only": {
                "item_count": equiv_item_count, "baseline_cost": money_str(equiv_base_cost), "current_cost": money_str(equiv_comp_cost),
            },
        },
        "actual_expenditure_summary": {
            "baseline_consumption_expenditure": money_str(total_relevant_base_spend),
            "comparison_consumption_expenditure": money_str(total_relevant_comp_spend),
            "consumption_expenditure_change": money_str(q2(total_relevant_comp_spend - total_relevant_base_spend)),
            "baseline_bank_fees": money_str(base_tx_sum["bank_fees"]),
            "comparison_bank_fees": money_str(comp_tx_sum["bank_fees"]),
            "bank_fees_change": money_str(q2(comp_tx_sum["bank_fees"] - base_tx_sum["bank_fees"])),
            "baseline_total_personal_net_spend": money_str(q2(total_relevant_base_spend + base_tx_sum["bank_fees"])),
            "comparison_total_personal_net_spend": money_str(q2(total_relevant_comp_spend + comp_tx_sum["bank_fees"])),
            "baseline_refunds_applied": money_str(base_tx_sum["refunds"]),
            "comparison_refunds_applied": money_str(comp_tx_sum["refunds"]),
            "baseline_shared_friend_shares_excluded": money_str(base_tx_sum["friend_shares"]),
            "comparison_shared_friend_shares_excluded": money_str(comp_tx_sum["friend_shares"]),
        },
        "allowance_purchasing_power": allowance_pp,
        "attribution_summary": {
            "actual_matched_baseline_spend": money_str(total_actual_base_spend_actual_matched),
            "actual_matched_comparison_spend": money_str(total_actual_comp_spend_matched),
            "actual_matched_spend_change": money_str(actual_spend_change_matched),
            "pure_price_effect": money_str(total_price_effect_actual),
            "consumption_quantity_effect": money_str(total_consumption_effect),
            "price_quantity_interaction_effect": money_str(total_interaction_effect),
            "expenditure_decomposition_reconciled": reconciled_sum == actual_spend_change_matched,
            "fixed_basket_price_change_including_quotes": money_str(basket_delta) if basket_delta is not None else None,
            "exact_product_price_change": money_str(exact_delta) if exact_delta is not None else None,
            "equivalent_substitution_price_change": money_str(q2(equiv_comp_cost - equiv_base_cost)) if equiv_item_count > 0 else None,
            "drivers_are_overlapping_not_additive": True,
            "tax_effect": money_str(total_tax_effect) if tax_effect_available_count > 0 else None,
            "tax_verified_items": tax_effect_available_count,
            "discount_effect": money_str(total_discount_effect),
            "service_charge_effect": money_str(total_service_charge_effect),
            "promotional_items_count": promo_items_count,
            "fx_effect": money_str(total_fx_effect) if fx_effect_available_count > 0 else None,
            "fx_verified_items": fx_effect_available_count,
            "causation_note": (
                "Price, quantity, and price-quantity interaction effects are additive and reconcile exactly "
                "to actual matched expenditure change (quotes excluded). Sub-drivers (tax, discounts, "
                "promotions, service charges, FX) can overlap and are not independently additive."
            ),
        },
        "by_category": cat_basket_ser,
        "by_cost_of_living_group": col_groups_ser,
        "comparable_items": matched_items,
        "comparable_items_truncated": bool(max_detail_items is not None and matched_count > len(matched_items)),
        "unverified_comparisons": unverified_comparisons,
        "unverified_comparisons_total": unverified_comparisons_total,
        "unverified_comparisons_truncated": unverified_comparisons_total > len(unverified_comparisons),
        "incompatible_comparisons": incompatible_comparisons,
        "incompatible_comparisons_total": incompatible_comparisons_total,
        "incompatible_comparisons_truncated": incompatible_comparisons_total > len(incompatible_comparisons),
        "shrinkflation_alerts": mkt_shrinkflation,
        "shrinkflation_alerts_total": mkt_shrinkflation_total,
        "shrinkflation_alerts_truncated": mkt_shrinkflation_total > len(mkt_shrinkflation),
        "basket_timeline": period_timeline,
        "basket_timeline_truncated": timeline_truncated,
    }

    chart_out: Dict[str, Any] = {
        "comparable_basket_comparison": {
            "chart_type": "bar_and_line",
            "title": f"Personal Fixed-Basket Cost of Living — {mkt_label}",
            "country": mkt_country,
            "currency": mkt_ccy,
            "periods": [pt["period"] for pt in period_timeline] or [base_label, comp_label],
            "basket_costs": (
                [pt["basket_cost"] for pt in period_timeline]
                if period_timeline
                else ([money_str(matched_base_cost), money_str(matched_comp_cost)] if matched_count else [])
            ),
            "period_freshness_statuses": [pt["freshness_status"] for pt in period_timeline],
            "carried_forward_counts": [pt["carried_forward_items"] for pt in period_timeline],
            "max_carried_forward_age_days": [pt["max_carried_forward_age_days"] for pt in period_timeline],
            "stale_item_counts": [pt["stale_carried_forward_items"] for pt in period_timeline],
            "category_labels": [c["category"] for c in cat_basket_ser],
            "category_baseline_costs": [c["baseline_cost"] for c in cat_basket_ser],
            "category_current_costs": [c["current_cost"] for c in cat_basket_ser],
            "coverage_status": coverage_status,
            "spend_coverage_pct": str(coverage_spend_pct),
            "quote_share_pct": str(quote_basket_share_pct),
        }
    }
    return market_out, chart_out, mkt_shrinkflation


def _parse_validated_fx_rates(
    raw_fx: Any, effective_cutoff: date
) -> Tuple[Dict[str, Tuple[Decimal, date]], List[Dict[str, Any]]]:
    """Validate explicit FX rates: strictly positive finite Decimal, valid ISO as_of date <= effective_cutoff."""
    validated: Dict[str, Tuple[Decimal, date]] = {}
    issues: List[Dict[str, Any]] = []
    if not isinstance(raw_fx, dict):
        if raw_fx is not None:
            issues.append({"reason": "malformed_fx_rates_container"})
        return validated, issues

    for pair_key, info in sorted(raw_fx.items()):
        pk = str(pair_key).strip().upper()
        parts = [p.strip() for p in pk.split("->")] if "->" in pk else []
        if len(parts) != 2 or not parts[0] or not parts[1] or not parts[0].isalpha() or not parts[1].isalpha() or not isinstance(info, dict):
            issues.append({"pair": pk, "reason": "malformed_fx_entry"})
            continue
        pk = f"{parts[0]}->{parts[1]}"
        raw_rate = info.get("rate")
        if raw_rate in (None, "") or isinstance(raw_rate, bool):
            issues.append({"pair": pk, "reason": "missing_or_invalid_fx_rate"})
            continue
        try:
            rate_d = to_decimal(raw_rate)
        except Exception:
            issues.append({"pair": pk, "rate": str(raw_rate), "reason": "invalid_fx_rate_format"})
            continue
        if rate_d <= D_ZERO:
            issues.append({"pair": pk, "rate": str(rate_d), "reason": "non_positive_fx_rate"})
            continue
        if parts[0] == parts[1] and rate_d != _D_ONE:
            issues.append({"pair": pk, "rate": str(rate_d), "reason": "invalid_identity_fx_rate"})
            continue
        raw_as_of = info.get("as_of")
        if raw_as_of in (None, ""):
            issues.append({"pair": pk, "reason": "missing_fx_as_of_date"})
            continue
        as_of_d = _parse_iso_date_strict(raw_as_of)
        if as_of_d is None:
            issues.append({"pair": pk, "as_of": str(raw_as_of), "reason": "invalid_fx_as_of_date"})
            continue
        if as_of_d > effective_cutoff:
            issues.append({"pair": pk, "as_of": as_of_d.isoformat(), "effective_cutoff": effective_cutoff.isoformat(), "reason": "future_fx_rate_excluded"})
            continue
        validated[pk] = (rate_d, as_of_d)
    return validated, issues


def _build_geographic_comparisons(
    latest_by_prod_country: Dict[Tuple[str, str], Dict[Tuple[str, str], _ItemObs]],
    validated_fx: Dict[str, Tuple[Decimal, date]],
) -> List[Dict[str, Any]]:
    """Compare verified product prices across distinct physical purchase countries without mixing currencies."""
    geo_comparisons: List[Dict[str, Any]] = []
    for (pk, base_unit), country_map in sorted(latest_by_prod_country.items()):
        if len({c for c, _ in country_map if c != "Unknown"}) < 2:
            continue
        entries_geo = []
        for (ctry, ccy_m), o in sorted(country_map.items()):
            if ctry == "Unknown":
                continue
            merch_unit_p = (
                str(safe_div(o.line_original_amount, o.total_package_base_qty, scale="0.0001"))
                if (o.original_currency and o.line_original_amount is not None and o.total_package_base_qty)
                else str(o.unit_price)
            )
            entries_geo.append(
                {
                    "country": ctry, "currency": ccy_m, "account_deduction_currency": ccy_m,
                    "merchant_billing_currency": o.merchant_currency, "merchant_local_unit_price": merch_unit_p,
                    "latest_unit_price": str(o.unit_price), "base_unit": base_unit,
                    "observed_date": o.local_date.isoformat(), "transaction_id": o.transaction_id,
                    "paid_via_foreign_account": bool(o.original_currency and o.original_currency != ccy_m),
                }
            )
        if len({e["country"] for e in entries_geo}) < 2:
            continue

        base_e = entries_geo[0]
        conv_list, all_converted = [], True
        for e_geo in entries_geo:
            if e_geo["currency"] == base_e["currency"]:
                conv_list.append({"country": e_geo["country"], "converted_unit_price": e_geo["latest_unit_price"], "target_currency": base_e["currency"], "fx_rate_used": "1", "fx_as_of": e_geo["observed_date"]})
            else:
                fx_pair = validated_fx.get(f"{e_geo['currency']}->{base_e['currency']}")
                if fx_pair is not None:
                    rate_d, fx_dt = fx_pair
                    conv_list.append({"country": e_geo["country"], "converted_unit_price": str(q4(to_decimal(e_geo["latest_unit_price"]) * rate_d)), "target_currency": base_e["currency"], "fx_rate_used": str(rate_d), "fx_as_of": fx_dt.isoformat()})
                else:
                    all_converted = False
        geo_comparisons.append(
            {
                "product_key": pk,
                "display_name": next(iter(country_map.values())).display_name,
                "base_unit": base_unit,
                "native_currency_prices": entries_geo,
                "optional_converted_comparison": (
                    {"target_currency": base_e["currency"], "disclosed_fx_basis": "owner_supplied_validated_dated_rates", "entries": conv_list}
                    if (all_converted and conv_list)
                    else None
                ),
            }
        )
    return geo_comparisons


def _evaluate_goal_repricing(
    raw_goals: Sequence[Any],
    valid_quotes: Sequence[_OwnerQuote],
    latest_receipts_by_ccy_pk: Dict[Tuple[str, str], List[_ItemObs]],
    *,
    effective_cutoff: date,
    dataset_as_of: date,
    quote_issues: List[Dict[str, Any]],
) -> Tuple[List[Dict[str, Any]], List[Dict[str, Any]]]:
    """Evaluate savings-goal repricing impact using strict variant/quantity/size/market/currency/date matching."""
    goal_impacts: List[Dict[str, Any]] = []
    goal_issues: List[Dict[str, Any]] = []
    seen_goal_ids: set[str] = set()

    for idx, g in enumerate(raw_goals):
        st, skip_reason, issue = resolve_savings_goal_as_of(
            g, idx=idx, eff_as_of=effective_cutoff, snapshot_as_of=dataset_as_of
        )
        if skip_reason == "future_goal":
            continue
        if issue is not None:
            goal_issues.append(issue)
            continue
        assert st is not None
        if st.goal_id in seen_goal_ids:
            goal_issues.append({"goal_id": st.goal_id, "reason": "duplicate_goal_id"})
            continue
        seen_goal_ids.add(st.goal_id)
        g_name, g_id, g_ccy = st.name, st.goal_id, st.currency
        cur_target, orig_target, allocated = st.target_amount, st.original_target_amount, st.allocated_amount
        planned_contrib = st.planned_cycle_contribution
        if st.planned_contribution_issue is not None:
            goal_issues.append({"goal_id": g_id, "reason": st.planned_contribution_issue})

        g_country = str(g.get("country") or "").strip() or None
        g_variant_raw = g.get("variant") or g.get("product_variant")
        g_variant = _norm_key_fast(str(g_variant_raw)) if g_variant_raw else None
        g_req_qty = _D_ONE
        if g.get("required_quantity") not in (None, ""):
            try:
                rq = to_decimal(g["required_quantity"])
                if rq > D_ZERO:
                    g_req_qty = rq
            except Exception:
                goal_issues.append({"goal_id": g_id, "reason": "invalid_required_quantity"})

        g_meas: Optional[_ParsedMeasurement] = None
        if g.get("unit_quantity") not in (None, "") and g.get("unit_of_measure"):
            nm = normalize_measurement(g["unit_quantity"], str(g["unit_of_measure"]))
            if nm is not None:
                g_meas = _ParsedMeasurement(nm[0], nm[1], nm[2], _D_ONE, nm[2], to_decimal(g["unit_quantity"]), str(g["unit_of_measure"]), False)
        elif g.get("size"):
            g_meas = _parse_measurement_details(str(g["size"]), allow_billing_units=True)

        revised_target = cur_target
        repricing_source = "owner_target"
        selected_quote_id = selected_quote_date = selected_receipt_tx_id = None
        repricing_warnings: List[str] = []
        rejected_candidates: List[Dict[str, Any]] = []

        inline_resolved = False
        if g.get("current_quote_amount") not in (None, ""):
            raw_cq_date = g.get("current_quote_date")
            cq_amt, cq_date, cq_err = validate_goal_inline_quote(
                g["current_quote_amount"],
                raw_cq_date,
                effective_cutoff=effective_cutoff,
                require_date=(effective_cutoff < dataset_as_of),
            )
            if cq_err is not None:
                rej: Dict[str, Any] = {"source": "inline_goal_quote"}
                if cq_date is not None:
                    rej["quote_date"] = cq_date.isoformat()
                rej["reason"] = (
                    "undated_inline_quote_excluded_for_historical_cutoff"
                    if cq_err == "missing_quote_date"
                    else cq_err
                )
                rejected_candidates.append(rej)
            elif cq_amt is not None:
                if cq_date is None:
                    repricing_warnings.append(
                        "Inline goal quote has no current_quote_date; timing could not be independently verified."
                    )
                revised_target, repricing_source = cq_amt, "owner_supplied_quote"
                selected_quote_date = cq_date.isoformat() if cq_date else None
                inline_resolved = True

        # Fall back to dated inline quote_history strictly <= effective_cutoff (respecting quote_cleared tombstones!)
        if not inline_resolved and isinstance(g.get("quote_history"), list):
            hist_cands: List[Tuple[date, int, Optional[Decimal]]] = []
            for qh_idx, qh in enumerate(g["quote_history"]):
                if not isinstance(qh, dict):
                    continue
                if str(qh.get("event") or "").strip().lower() == "quote_cleared" or qh.get("amount") in (None, ""):
                    clr_d = _parse_iso_date_strict(qh.get("quote_date") or qh.get("date"))
                    if clr_d is not None and clr_d <= effective_cutoff:
                        hist_cands.append((clr_d, qh_idx, None))
                    continue
                qa, qd, qerr = validate_goal_inline_quote(
                    qh.get("amount"),
                    qh.get("quote_date") or qh.get("date"),
                    effective_cutoff=effective_cutoff,
                    require_date=True,
                )
                if qerr is not None:
                    if qerr == "future_dated_quote_excluded" and qd is not None:
                        rejected_candidates.append({"source": "goal_quote_history", "quote_date": qd.isoformat(), "reason": qerr})
                    continue
                if qa is not None and qd is not None:
                    hist_cands.append((qd, qh_idx, qa))
            if hist_cands:
                latest_qdate = max(d for d, _, _ in hist_cands)
                same_day_ordered = sorted((idx_q, amt_q) for d, idx_q, amt_q in hist_cands if d == latest_qdate)
                # If the latest event on latest_qdate cleared the quote, inline quote is cleared as of cutoff
                if same_day_ordered[-1][1] is not None:
                    last_clr_pos = max((p for p, (_, amt_q) in enumerate(same_day_ordered) if amt_q is None), default=-1)
                    active_same_day = {amt_q for _, amt_q in same_day_ordered[last_clr_pos + 1 :] if amt_q is not None}
                    if len(active_same_day) == 1:
                        revised_target = next(iter(active_same_day))
                        repricing_source = "owner_supplied_quote"
                        selected_quote_date = latest_qdate.isoformat()
                        inline_resolved = True
                    elif len(active_same_day) > 1:
                        quote_issues.append(
                            {
                                "context": f"goal:{g_id}:quote_history",
                                "quote_date": latest_qdate.isoformat(),
                                "reason": "conflicting_same_day_quotes",
                            }
                        )

        if not inline_resolved and g.get("linked_product_key"):
            lpk = _norm_key_fast(g["linked_product_key"])
            eligible_quotes: List[_OwnerQuote] = []
            for q in valid_quotes:
                if q.product_key != lpk:
                    continue
                if q.currency != g_ccy:
                    rejected_candidates.append({"quote_id": q.quote_id, "reason": f"currency_mismatch ({q.currency} != {g_ccy})"})
                elif q.quote_date > effective_cutoff:
                    rejected_candidates.append({"quote_id": q.quote_id, "quote_date": q.quote_date.isoformat(), "reason": "future_dated_quote_excluded"})
                elif g_country and (not q.country or q.country.lower() != g_country.lower()):
                    rejected_candidates.append({"quote_id": q.quote_id, "reason": f"country_mismatch ({q.country or 'unspecified'} != {g_country})"})
                elif g_variant and (not q.variant or q.variant != g_variant):
                    rejected_candidates.append({"quote_id": q.quote_id, "reason": f"variant_mismatch ({q.variant or 'unspecified'} != {g_variant})"})
                elif g_meas is not None and (q.dimension != g_meas.dimension or q.base_unit != g_meas.base_unit):
                    rejected_candidates.append({"quote_id": q.quote_id, "reason": f"dimension_mismatch ({q.dimension}/{q.base_unit} != {g_meas.dimension}/{g_meas.base_unit})"})
                else:
                    eligible_quotes.append(q)

            chosen_q = _select_latest_non_conflicting_quote(eligible_quotes, issues_out=quote_issues, context_label=f"goal:{g_id}:{lpk}")
            if chosen_q is not None:
                revised_target = q2(chosen_q.unit_price_exact * (g_meas.total_base_qty * g_req_qty)) if g_meas is not None else q2(chosen_q.price * g_req_qty)
                repricing_source, selected_quote_id, selected_quote_date = "linked_product_quote", chosen_q.quote_id, chosen_q.quote_date.isoformat()
            else:
                rec_cands = [
                    o for o in latest_receipts_by_ccy_pk.get((g_ccy, lpk), ())
                    if (not g_country or o.country.lower() == g_country.lower())
                    and (not g_variant or o.variant == g_variant)
                    and (g_meas is None or (o.dimension == g_meas.dimension and o.base_unit == g_meas.base_unit))
                ]
                if rec_cands:
                    latest_rec = max(rec_cands, key=lambda o: (o.local_date, o.transaction_id))
                    revised_target = (
                        q2(latest_rec.unit_price_exact * (g_meas.total_base_qty * g_req_qty))
                        if (g_meas is not None and latest_rec.unit_price_exact is not None)
                        else q2(latest_rec.package_shelf_price * g_req_qty)
                    )
                    repricing_source, selected_receipt_tx_id, selected_quote_date = "linked_verified_receipt", latest_rec.transaction_id, latest_rec.local_date.isoformat()

        price_diff = q2(revised_target - orig_target)
        price_diff_pct = pct(price_diff, orig_target) if orig_target > D_ZERO else None
        orig_rem = max(D_ZERO, q2(orig_target - allocated))
        rev_rem = max(D_ZERO, q2(revised_target - allocated))

        orig_cycles = rev_cycles = extra_cycles = None
        req_contrib_same_timeline = extra_contrib_same_timeline = None
        if orig_rem == D_ZERO and rev_rem == D_ZERO:
            funding_status, orig_cycles, rev_cycles, extra_cycles = "fully_funded", 0, 0, 0
            req_contrib_same_timeline = extra_contrib_same_timeline = D_ZERO
        elif planned_contrib is not None and planned_contrib > D_ZERO:
            orig_cycles, rev_cycles = _ceil_cycles(orig_rem, planned_contrib), _ceil_cycles(rev_rem, planned_contrib)
            extra_cycles = rev_cycles - orig_cycles
            if orig_cycles > 0:
                req_contrib_same_timeline = _ceil_money(rev_rem, Decimal(orig_cycles))
                extra_contrib_same_timeline = max(D_ZERO, q2(req_contrib_same_timeline - planned_contrib))
                funding_status = "on_track_or_repriceable"
            else:
                req_contrib_same_timeline = rev_rem
                extra_contrib_same_timeline = max(D_ZERO, q2(rev_rem - planned_contrib))
                funding_status = "reopened_by_price_increase"
        else:
            funding_status = "contribution_not_specified"
            orig_cycles = 0 if orig_rem == D_ZERO else None
            rev_cycles = 0 if rev_rem == D_ZERO else None

        goal_impacts.append(
            {
                "goal_id": g_id, "name": g_name, "currency": g_ccy, "country": g_country, "variant": g_variant,
                "required_quantity": str(g_req_qty.normalize()), "funding_status": funding_status,
                "allocated_savings": money_str(allocated),
                "original_target": money_str(orig_target), "revised_target": money_str(revised_target),
                "remaining_amount_original": money_str(orig_rem), "remaining_amount_revised": money_str(rev_rem),
                "repricing_source": repricing_source, "selected_quote_id": selected_quote_id,
                "selected_receipt_tx_id": selected_receipt_tx_id, "verified_price_date": selected_quote_date,
                "price_difference": money_str(price_diff),
                "price_difference_pct": str(price_diff_pct) if price_diff_pct is not None else None,
                "planned_contribution_per_cycle": money_str(planned_contrib) if planned_contrib is not None else None,
                "cycles_needed_original": orig_cycles, "cycles_needed_revised": rev_cycles,
                "additional_cycles_needed": extra_cycles,
                "contribution_required_to_maintain_timeline": money_str(req_contrib_same_timeline) if req_contrib_same_timeline is not None else None,
                "extra_contribution_per_cycle_to_keep_timeline": money_str(extra_contrib_same_timeline) if extra_contrib_same_timeline is not None else None,
                "owner_approval_required_to_update_target": revised_target != cur_target,
                "rejected_quotes": rejected_candidates, "warnings": repricing_warnings,
            }
        )
    return goal_impacts, goal_issues


def analyze_personal_inflation(
    dataset: IntelligenceDataset,
    *,
    country: Optional[str] = None,
    currency: Optional[str] = None,
    as_of_date: Optional[date] = None,
    baseline_cycle: Optional[str] = None,
    comparison_cycle: Optional[str] = None,
    baseline_start: Optional[date] = None,
    baseline_end: Optional[date] = None,
    comparison_start: Optional[date] = None,
    comparison_end: Optional[date] = None,
    baseline_year: Optional[int] = None,
    comparison_year: Optional[int] = None,
    fx_rates_override: Optional[Dict[str, Any]] = None,
    subscription_report: Optional[Dict[str, Any]] = None,
    stale_price_days: int = 90,
    max_detail_items: Optional[int] = 500,
) -> Dict[str, Any]:
    """Feature 4 — Personal Inflation, Fixed-Basket Cost of Living, Shrinkflation,
    Geographic Price Differences, Exact Bill-Change Reconciliation, and Goal Repricing.
    """
    if stale_price_days < 0:
        raise ValueError("stale_price_days cannot be negative.")

    requested_as_of = as_of_date or dataset.as_of_date
    warnings: List[str] = []
    exceeds_cutoff = requested_as_of > dataset.as_of_date
    effective_as_of = dataset.as_of_date if exceeds_cutoff else requested_as_of
    if exceeds_cutoff:
        warnings.append(
            f"Requested as_of_date {requested_as_of.isoformat()} exceeds verified dataset cutoff "
            f"{dataset.as_of_date.isoformat()}; clamped to {effective_as_of.isoformat()}."
        )

    period_mode, explicit_cutoff, period_val_warnings = _validate_period_request(
        effective_as_of=effective_as_of, baseline_cycle=baseline_cycle, comparison_cycle=comparison_cycle,
        baseline_start=baseline_start, baseline_end=baseline_end,
        comparison_start=comparison_start, comparison_end=comparison_end,
        baseline_year=baseline_year, comparison_year=comparison_year,
    )
    warnings.extend(period_val_warnings)

    analysis_upper = explicit_cutoff if explicit_cutoff is not None else effective_as_of
    entries = dataset.filter_entries(country=country, currency=currency, end_date=analysis_upper, include_historical=False)

    def _envelope(status: str, **payload: Any) -> Dict[str, Any]:
        base = {
            "feature": "personal_inflation",
            "status": status,
            "as_of_date": effective_as_of.isoformat(),
            "requested_as_of_date": requested_as_of.isoformat(),
            "dataset_verified_cutoff": dataset.as_of_date.isoformat(),
            "as_of_date_exceeds_dataset_cutoff": exceeds_cutoff,
            "effective_comparison_cutoff": analysis_upper.isoformat(),
            "filters": {
                "currency": (currency or "").strip().upper() or None,
                "country": country.strip() if country else None,
            },
            "methodology": "personal_fixed_basket_laspeyres_verified_unit_prices",
            "warnings": warnings,
            "markets": {},
            "geographic_price_differences": [],
            "shrinkflation_alerts": [],
            "goal_repricing_impacts": [],
            "quote_validation_issues": [],
            "fx_validation_issues": [],
            "goal_validation_issues": [],
            "missing_unit_size_count": 0,
            "missing_unit_size_items": [],
            "missing_unit_size_truncated": False,
            "charts": {},
        }
        base.update(payload)
        return base

    if period_mode == "income_cycles":
        assert baseline_cycle is not None and comparison_cycle is not None
        all_cycles = infer_income_cycles(entries)
        cyc_map = {c["income_cycle"].lower(): c for c in all_cycles}
        b_info, c_info = cyc_map.get(baseline_cycle.strip().lower()), cyc_map.get(comparison_cycle.strip().lower())
        missing_cycs = [c for c, info in ((baseline_cycle, b_info), (comparison_cycle, c_info)) if info is None]
        if missing_cycs:
            warnings.append(
                f"Requested income cycle(s) not found: {', '.join(missing_cycs)}. "
                f"Available cycles: {', '.join(c['income_cycle'] for c in all_cycles) or 'none'}."
            )
            return _envelope("period_not_found")
        assert b_info is not None and c_info is not None
        if b_info["first_date"] > c_info["first_date"]:
            raise ValueError(
                f"Baseline cycle '{baseline_cycle}' ({b_info['first_date'].isoformat()}) "
                f"starts after comparison cycle '{comparison_cycle}' ({c_info['first_date'].isoformat()})."
            )
        if c_info["is_complete"]:
            analysis_upper = min(effective_as_of, c_info["end_date"])
            end_excl = analysis_upper + ONE_DAY if analysis_upper < date.max else None
            entries = list(slice_entry_dates(entries, None, end_excl))

    use_fast_effect = analysis_upper == dataset.as_of_date
    essential_cats = dataset.essential_categories()
    equivalent_map = _build_equivalent_product_map(dataset.config)
    sub_tx_overrides = _build_subscription_tx_overrides(
        dataset, entries, currency=currency, effective_as_of=analysis_upper, subscription_report=subscription_report
    )

    by_market_obs: Dict[Tuple[str, str], List[_ItemObs]] = defaultdict(list)
    by_market_missing: Dict[Tuple[str, str], List[Tuple[date, str, str, str, Decimal]]] = defaultdict(list)
    by_market_entries: Dict[Tuple[str, str], List[TxEntry]] = defaultdict(list)
    entry_effects: Dict[int, TxSpendingEffect] = {}
    latest_by_prod_country: Dict[Tuple[str, str], Dict[Tuple[str, str], _ItemObs]] = defaultdict(dict)
    latest_receipt_by_goal_key: Dict[Tuple[str, str, str, Optional[str], Optional[str], Optional[str]], _ItemObs] = {}
    missing_size_items: List[Dict[str, Any]] = []
    missing_size_count = 0
    local_caches: Tuple[Dict[Any, Any], Dict[Any, Any], Dict[Any, Any]] = ({}, {}, {})

    for e in entries:
        eff = (
            dataset.spending_effect(e)
            if use_fast_effect
            else classify_tx_spending(
                e.tx, refunds_by_original_tx=dataset.refunds_by_original_tx, essential_cats=essential_cats, as_of_date=analysis_upper
            )
        )
        entry_effects[id(e)] = eff
        tx = e.tx
        mkt_key = ((tx.country or "").strip() or "Unknown", tx.currency.upper().strip())

        if tx.transaction_type in INCOME_TRANSACTION_TYPES:
            by_market_entries[mkt_key].append(e)
            continue
        if eff.movement_class != "spending":
            continue
        by_market_entries[mkt_key].append(e)
        if eff.personal_net_spend <= D_ZERO or not tx.items or eff.is_financial_charge:
            continue

        is_shared_tx = tx.transaction_type in ("shared_payment_i_paid", "subscription_shared")
        has_shared_rows = is_shared_tx and any((it.category or "").strip() == "Shared Payments" for it in tx.items)
        refund_adj = eff.refunded_amount > D_ZERO

        if has_shared_rows:
            share_ratio = _D_ONE
        elif eff.gross_outflow > D_ZERO and eff.friend_share > D_ZERO:
            share_ratio = (max(D_ZERO, _q2_fast(eff.gross_outflow - eff.friend_share)) / eff.gross_outflow).quantize(_D_Q6, rounding=ROUND_HALF_UP)
        elif tx.transaction_type == "shared_payment_friend_paid":
            item_sum = _q2_fast(sum((_q2_fast(it.final_price) for it in tx.items), D_ZERO))
            share_ratio = (eff.personal_net_spend / item_sum).quantize(_D_Q6, rounding=ROUND_HALF_UP) if (item_sum > D_ZERO and eff.personal_net_spend < item_sum) else _D_ONE
        else:
            share_ratio = _D_ONE

        if refund_adj and eff.gross_outflow > D_ZERO:
            owner_gross = max(D_ZERO, _q2_fast(eff.gross_outflow - eff.friend_share))
            eff_ratio = (share_ratio * (eff.personal_net_spend / owner_gross)).quantize(_D_Q6, rounding=ROUND_HALF_UP) if (owner_gross > D_ZERO and eff.personal_net_spend < owner_gross) else share_ratio
        else:
            eff_ratio = share_ratio

        non_shared_items = [it for it in tx.items if (it.category or "").strip() != "Shared Payments"] if has_shared_rows else tx.items
        sub_ov = sub_tx_overrides.get(tx.transaction_id) if (sub_tx_overrides and len(non_shared_items) == 1) else None
        tx_disc_per_item: Optional[List[Decimal]] = None
        if tx.receipt_discount_total > D_ZERO and non_shared_items and all(_q2_fast(it.discount_amount) == D_ZERO for it in non_shared_items):
            item_tot = sum((_q2_fast(it.final_price) for it in non_shared_items), D_ZERO)
            if item_tot > D_ZERO:
                tx_disc_per_item = [_q2_fast(tx.receipt_discount_total * (_q2_fast(it.final_price) / item_tot)) for it in non_shared_items]

        for idx_it, it in enumerate(non_shared_items):
            if (it.category or tx.primary_category or "").strip() == "Financial Charges":
                continue
            obs = _extract_item_observation(
                e, it, eff_ratio, equivalent_map=equivalent_map, refund_adjusted=refund_adj,
                tx_discount_share=tx_disc_per_item[idx_it] if tx_disc_per_item is not None else D_ZERO,
                sub_override=sub_ov, _caches=local_caches,
            )
            if obs.unit_price_exact is None:
                by_market_missing[mkt_key].append((obs.local_date, obs.income_cycle, obs.category, obs.subcategory, obs.paid_price))
                missing_size_count += 1
                if max_detail_items is None or len(missing_size_items) < max_detail_items:
                    missing_size_items.append(
                        {
                            "transaction_id": obs.transaction_id, "item_id": obs.item_id, "description": it.description,
                            "country": obs.country, "currency": obs.currency, "paid_price": money_str(obs.paid_price),
                            "reason": "Comparable quantity/unit of measure not recorded; never fabricated.",
                        }
                    )
            else:
                by_market_obs[mkt_key].append(obs)
                if not obs.refund_adjusted and obs.identity_confidence != "unverified":
                    if obs.base_unit:
                        latest_by_prod_country[(obs.product_key, obs.base_unit)][mkt_key] = obs
                    latest_receipt_by_goal_key[(obs.currency, obs.product_key, obs.country.lower(), obs.variant, obs.dimension, obs.base_unit)] = obs

    valid_quotes, quote_issues = _parse_owner_quotes(dataset.config.get("product_quotes") or (), analysis_upper, equivalent_map)
    raw_fx = fx_rates_override if fx_rates_override is not None else (dataset.config.get("fx_rates") or {})
    validated_fx, fx_issues = _parse_validated_fx_rates(raw_fx, analysis_upper)

    markets_out: Dict[str, Any] = {}
    charts_out: Dict[str, Any] = {}
    all_shrinkflation: List[Dict[str, Any]] = []

    all_market_keys = sorted(
        set(by_market_obs)
        | set(by_market_missing)
        | {k for k, elist in by_market_entries.items() if any(entry_effects[id(x)].movement_class == "spending" for x in elist)}
    )
    for mkt_country, mkt_ccy in all_market_keys:
        mkt_label = f"{mkt_country} ({mkt_ccy})"
        mkt_data, mkt_chart, mkt_sf = _evaluate_market_inflation(
            mkt_country, mkt_ccy,
            by_market_obs.get((mkt_country, mkt_ccy), ()),
            by_market_missing.get((mkt_country, mkt_ccy), ()),
            by_market_entries.get((mkt_country, mkt_ccy), ()),
            entry_effects,
            period_mode=period_mode, baseline_cycle=baseline_cycle, comparison_cycle=comparison_cycle,
            baseline_start=baseline_start, baseline_end=baseline_end,
            comparison_start=comparison_start, comparison_end=comparison_end,
            baseline_year=baseline_year, comparison_year=comparison_year,
            effective_as_of=analysis_upper, valid_quotes=valid_quotes, quote_issues=quote_issues,
            essential_cats=essential_cats, stale_price_days=stale_price_days, max_detail_items=max_detail_items,
        )
        markets_out[mkt_label] = mkt_data
        charts_out[mkt_label] = mkt_chart
        all_shrinkflation.extend(mkt_sf)

    geo_comparisons = _build_geographic_comparisons(latest_by_prod_country, validated_fx)
    latest_receipts_by_ccy_pk: Dict[Tuple[str, str], List[_ItemObs]] = defaultdict(list)
    for o in latest_receipt_by_goal_key.values():
        latest_receipts_by_ccy_pk[(o.currency, o.product_key)].append(o)
    goal_impacts, goal_issues = _evaluate_goal_repricing(
        dataset.config.get("savings_goals") or (), valid_quotes, latest_receipts_by_ccy_pk,
        effective_cutoff=analysis_upper, dataset_as_of=dataset.canonical_snapshot_date or dataset.as_of_date, quote_issues=quote_issues,
    )

    return _envelope(
        "ok",
        markets=markets_out,
        geographic_price_differences=geo_comparisons,
        shrinkflation_alerts=all_shrinkflation,
        goal_repricing_impacts=goal_impacts,
        quote_validation_issues=quote_issues,
        fx_validation_issues=fx_issues,
        goal_validation_issues=goal_issues,
        missing_unit_size_count=missing_size_count,
        missing_unit_size_items=missing_size_items,
        missing_unit_size_truncated=bool(max_detail_items is not None and missing_size_count > len(missing_size_items)),
        charts=charts_out,
    )
