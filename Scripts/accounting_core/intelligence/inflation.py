"""Feature 4 — Personal Inflation and Purchasing Power Analysis (`inflation.py`).

NOT a general product-price tracker or web scraper. Compares actual verified prior
purchases with verified equivalent current purchases (and optional owner-supplied
quotes for prospective savings goals) to quantify changes in the owner's actual cost
of living, shrinkflation, purchasing power, geographic price differences, bill-change
attribution (price vs quantity vs tax vs discount vs FX), and goal affordability.

Never fabricates missing prices, quantities, package sizes, or currency conversions.
"""

from __future__ import annotations

import math
import re
from collections import defaultdict
from datetime import date
from decimal import Decimal, ROUND_HALF_UP
from typing import Any, Dict, List, Optional, Sequence, Tuple

from ..money import money_str, to_decimal
from .dataset import (
    D_HUNDRED,
    D_ZERO,
    IntelligenceDataset,
    TxEntry,
    normalize_key,
    pct,
    q2,
    q4,
    safe_div,
)

# Exact Decimal unit conversions -> (dimension, canonical_base_unit, factor_to_base)
_UNIT_TABLE: Dict[str, Tuple[str, str, Decimal]] = {
    # Mass -> kg
    "kg": ("mass", "kg", Decimal("1")),
    "kilogram": ("mass", "kg", Decimal("1")),
    "kilograms": ("mass", "kg", Decimal("1")),
    "g": ("mass", "kg", Decimal("0.001")),
    "gm": ("mass", "kg", Decimal("0.001")),
    "gram": ("mass", "kg", Decimal("0.001")),
    "grams": ("mass", "kg", Decimal("0.001")),
    "mg": ("mass", "kg", Decimal("0.000001")),
    "lb": ("mass", "kg", Decimal("0.45359237")),
    "lbs": ("mass", "kg", Decimal("0.45359237")),
    "oz": ("mass", "kg", Decimal("0.028349523125")),
    # Volume -> L
    "l": ("volume", "L", Decimal("1")),
    "lt": ("volume", "L", Decimal("1")),
    "ltr": ("volume", "L", Decimal("1")),
    "liter": ("volume", "L", Decimal("1")),
    "liters": ("volume", "L", Decimal("1")),
    "litre": ("volume", "L", Decimal("1")),
    "litres": ("volume", "L", Decimal("1")),
    "ml": ("volume", "L", Decimal("0.001")),
    "cl": ("volume", "L", Decimal("0.01")),
    "dl": ("volume", "L", Decimal("0.1")),
    "fl_oz": ("volume", "L", Decimal("0.0295735295625")),
    "floz": ("volume", "L", Decimal("0.0295735295625")),
    # Count -> pcs
    "pc": ("count", "pcs", Decimal("1")),
    "pcs": ("count", "pcs", Decimal("1")),
    "piece": ("count", "pcs", Decimal("1")),
    "pieces": ("count", "pcs", Decimal("1")),
    "unit": ("count", "pcs", Decimal("1")),
    "units": ("count", "pcs", Decimal("1")),
    "ea": ("count", "pcs", Decimal("1")),
    "each": ("count", "pcs", Decimal("1")),
    "pack": ("count", "pcs", Decimal("1")),
    "packs": ("count", "pcs", Decimal("1")),
    "egg": ("count", "pcs", Decimal("1")),
    "eggs": ("count", "pcs", Decimal("1")),
    "bottle": ("count", "pcs", Decimal("1")),
    "bottles": ("count", "pcs", Decimal("1")),
    "can": ("count", "pcs", Decimal("1")),
    "cans": ("count", "pcs", Decimal("1")),
    "roll": ("count", "pcs", Decimal("1")),
    "rolls": ("count", "pcs", Decimal("1")),
    # Length -> m
    "m": ("length", "m", Decimal("1")),
    "cm": ("length", "m", Decimal("0.01")),
    "mm": ("length", "m", Decimal("0.001")),
}

_CELLULAR_TOKENS = frozenset({"2G", "3G", "4G", "5G", "6G"})

_SIZE_EXTRACT_RE = re.compile(
    r"(?<![A-Za-z0-9])(?:(?P<mult>\d+)\s*[x×]\s*)?(?P<qty>\d+(?:\.\d+)?)\s*"
    r"(?P<unit>kg|kilograms?|g|gm|grams?|mg|lbs?|oz|ml|cl|dl|fl_?oz|litres?|liters?|ltr|lt|l|pcs?|pieces?|units?|packs?|eggs?|bottles?|cans?|rolls?|cm|mm)\b",
    re.IGNORECASE,
)


def normalize_measurement(
    quantity: Optional[Decimal], unit_of_measure: Optional[str]
) -> Optional[Tuple[str, str, Decimal]]:
    """Convert `(quantity, unit_of_measure)` into `(dimension, base_unit, base_quantity)`.

    Returns `None` if quantity is missing/non-positive or unit is unrecognized.
    Never converts across incompatible dimensions.
    """
    if quantity is None or not unit_of_measure:
        return None
    qty = to_decimal(quantity)
    if qty <= D_ZERO:
        return None
    uk = re.sub(r"[\s.-]+", "_", str(unit_of_measure).strip().lower()).strip("_")
    spec = _UNIT_TABLE.get(uk)
    if spec is None:
        return None
    dim, base_unit, factor = spec
    return dim, base_unit, (qty * factor).quantize(Decimal("0.000001"), rounding=ROUND_HALF_UP)


def parse_verified_size_text(text: Optional[str]) -> Optional[Tuple[Decimal, str]]:
    """Parse an unambiguous package size (e.g. '1 kg', '500 g', '6x330 ml', '1.5 L') if present."""
    if not text:
        return None
    for m in _SIZE_EXTRACT_RE.finditer(str(text)):
        if m.group(0).strip() in _CELLULAR_TOKENS:
            continue
        qty = to_decimal(m.group("qty"))
        if m.group("mult"):
            qty = qty * Decimal(m.group("mult"))
        if qty <= D_ZERO:
            continue
        unit = m.group("unit")
        if normalize_measurement(qty, unit) is not None:
            return qty, unit
    return None


def _strip_non_cellular_sizes(text: str) -> str:
    return _SIZE_EXTRACT_RE.sub(
        lambda m: m.group(0) if m.group(0).strip() in _CELLULAR_TOKENS else "",
        text,
    )


def _derive_product_identity(item: Any) -> Tuple[str, str, str]:
    """Return `(product_key, display_name, match_tier)` without inventing missing metadata."""
    tier = (getattr(item, "comparison_tier", None) or "exact").strip().lower()
    if getattr(item, "product_key", None):
        pk = normalize_key(item.product_key)
        return pk, item.description, tier
    # Strip trailing size expression from description for clean product matching when brand/name match
    desc_clean = _strip_non_cellular_sizes(item.description or "").strip(" ,;-–()[]")
    brand = (item.brand or "").strip()
    if brand and brand.lower() not in desc_clean.lower():
        raw_key = f"{brand} {desc_clean}"
    else:
        raw_key = desc_clean or item.description
    pk = normalize_key(raw_key)
    return pk, (desc_clean or item.description), tier


def _extract_item_observation(entry: TxEntry, item: Any, share_ratio: Decimal) -> Dict[str, Any]:
    """Extract normalized shelf unit-price observation from a canonical item without fabricating size.

    Shelf unit price always uses the verified receipt item price divided by full package size;
    for shared purchases (`0 < share_ratio < 1`), only the basket quantity weight is scaled so
    shared receipts never corrupt shelf unit prices or trigger false inflation spikes.
    """
    tx = entry.tx
    pk, disp, tier = _derive_product_identity(item)

    raw_qty = getattr(item, "unit_quantity", None)
    raw_unit = getattr(item, "unit_of_measure", None)
    if raw_qty is None or not raw_unit:
        parsed = parse_verified_size_text(getattr(item, "size", None))
        if parsed is not None:
            raw_qty, raw_unit = parsed
        else:
            parsed_desc = parse_verified_size_text(item.description)
            if parsed_desc is not None:
                raw_qty, raw_unit = parsed_desc

    shelf_price = q2(item.final_price)
    eff_paid = q2(shelf_price * share_ratio) if share_ratio != Decimal("1") else shelf_price

    norm = normalize_measurement(raw_qty, raw_unit)
    if norm is not None:
        dim, base_unit, pkg_qty = norm
        unit_price = safe_div(shelf_price, pkg_qty, scale="0.0001")
        basket_qty = (
            (pkg_qty * share_ratio).quantize(Decimal("0.000001"), rounding=ROUND_HALF_UP)
            if share_ratio != Decimal("1")
            else pkg_qty
        )
        tax_unit = (
            safe_div(q2(item.tax_amount), pkg_qty, scale="0.0001")
            if item.tax_amount is not None
            else None
        )
        eff_tax = (
            q2(q2(item.tax_amount) * share_ratio) if (item.tax_amount is not None and share_ratio != Decimal("1"))
            else (q2(item.tax_amount) if item.tax_amount is not None else None)
        )
        eff_disc = (
            q2(q2(item.discount_amount) * share_ratio) if share_ratio != Decimal("1") else q2(item.discount_amount)
        )
        eff_orig = (
            q2(q2(item.original_amount) * share_ratio)
            if (item.original_amount is not None and share_ratio != Decimal("1"))
            else (q2(item.original_amount) if item.original_amount is not None else None)
        )
    else:
        dim = base_unit = None
        pkg_qty = basket_qty = unit_price = tax_unit = eff_tax = eff_orig = None
        eff_disc = D_ZERO

    return {
        "product_key": pk,
        "display_name": disp,
        "brand": item.brand,
        "category": item.category or tx.primary_category,
        "subcategory": item.subcategory or tx.primary_subcategory,
        "comparison_tier": tier,
        "country": (tx.country or "Unknown").strip() or "Unknown",
        "currency": tx.currency.upper(),
        "local_date": tx.local_date,
        "income_cycle": tx.income_cycle.strip(),
        "transaction_id": tx.transaction_id,
        "item_id": item.item_id,
        "paid_price": eff_paid,
        "package_shelf_price": shelf_price,
        "package_base_qty": pkg_qty,
        "tax_amount": eff_tax,
        "discount_amount": eff_disc,
        "original_currency": item.original_currency.upper() if item.original_currency else None,
        "original_amount": eff_orig,
        "dimension": dim,
        "base_unit": base_unit,
        "base_quantity": basket_qty,
        "unit_price": unit_price,
        "tax_unit_price": tax_unit,
        "source": "verified_receipt",
    }


def _compute_weighted_avg_unit(obs_list: Sequence[Dict[str, Any]]) -> Tuple[Decimal, Decimal, Decimal]:
    """Return `(total_paid, total_base_qty, weighted_avg_unit_price)`."""
    tot_paid = q2(sum((o["paid_price"] for o in obs_list), D_ZERO))
    tot_qty = sum((o["base_quantity"] for o in obs_list), D_ZERO)
    w_price = safe_div(tot_paid, tot_qty, scale="0.0001") or D_ZERO
    return tot_paid, tot_qty, w_price


def analyze_personal_inflation(
    dataset: IntelligenceDataset,
    *,
    country: Optional[str] = None,
    currency: Optional[str] = None,
    baseline_cycle: Optional[str] = None,
    comparison_cycle: Optional[str] = None,
    baseline_start: Optional[date] = None,
    baseline_end: Optional[date] = None,
    comparison_start: Optional[date] = None,
    comparison_end: Optional[date] = None,
    fx_rates_override: Optional[Dict[str, Any]] = None,
    max_detail_items: Optional[int] = 500,
) -> Dict[str, Any]:
    """Feature 4 — Personal Inflation, Fixed-Basket Cost of Living, Shrinkflation,
    Geographic Price Differences, Attribution Decomposition, and Goal Repricing.
    """
    entries = dataset.filter_entries(country=country, currency=currency, include_historical=False)
    as_of = dataset.as_of_date

    # Collect canonical spending item observations (entries are already chronologically ordered)
    by_market: Dict[Tuple[str, str], List[Dict[str, Any]]] = defaultdict(list)
    latest_by_prod_country: Dict[Tuple[str, str], Dict[Tuple[str, str], Dict[str, Any]]] = defaultdict(dict)
    latest_by_ccy_prod: Dict[Tuple[str, str], Decimal] = {}
    missing_size_items: List[Dict[str, Any]] = []
    missing_size_count = 0

    for e in entries:
        eff = dataset.spending_effect(e)
        if eff.movement_class != "spending" or eff.personal_net_spend <= D_ZERO or not e.tx.items:
            continue
        is_shared_tx = e.tx.transaction_type in ("shared_payment_i_paid", "subscription_shared")
        has_shared_rows = is_shared_tx and any((it.category or "").strip() == "Shared Payments" for it in e.tx.items)
        if has_shared_rows:
            # Pass-through Shared Payments rows are skipped; remaining items are 100% owner's items
            share_ratio = Decimal("1")
        elif eff.gross_outflow > D_ZERO and eff.personal_net_spend < eff.gross_outflow:
            share_ratio = (eff.personal_net_spend / eff.gross_outflow).quantize(
                Decimal("0.000001"), rounding=ROUND_HALF_UP
            )
        else:
            share_ratio = Decimal("1")

        for it in e.tx.items:
            if has_shared_rows and (it.category or "").strip() == "Shared Payments":
                continue
            obs = _extract_item_observation(e, it, share_ratio)
            if obs["unit_price"] is None:
                missing_size_count += 1
                if max_detail_items is None or len(missing_size_items) < max_detail_items:
                    missing_size_items.append(
                        {
                            "transaction_id": obs["transaction_id"],
                            "item_id": obs["item_id"],
                            "description": it.description,
                            "country": obs["country"],
                            "currency": obs["currency"],
                            "paid_price": money_str(obs["paid_price"]),
                            "reason": "Package quantity/unit of measure not recorded; never fabricated.",
                        }
                    )
                continue
            by_market[(obs["country"], obs["currency"])].append(obs)
            latest_by_prod_country[(obs["product_key"], obs["base_unit"])][(obs["country"], obs["currency"])] = obs
            latest_by_ccy_prod[(obs["currency"], obs["product_key"])] = obs["package_shelf_price"]

    # Also index optional owner-supplied current comparable quotes (strictly labeled!)
    quotes_by_key: Dict[Tuple[str, str, str], Dict[str, Any]] = {}
    for q_cfg in dataset.config.get("product_quotes") or []:
        pk = normalize_key(q_cfg.get("product_key"))
        ccy_q = str(q_cfg.get("currency") or "").upper()
        ctry_q = str(q_cfg.get("country") or "").strip()
        if not pk or not ccy_q:
            continue
        try:
            q_price = q2(q_cfg["price"])
            q_qty = to_decimal(q_cfg["unit_quantity"])
            q_unit = str(q_cfg["unit_of_measure"])
        except Exception:
            continue
        norm_q = normalize_measurement(q_qty, q_unit)
        if norm_q is None:
            continue
        dim_q, base_u_q, base_q_val = norm_q
        quotes_by_key[(ctry_q, ccy_q, pk)] = {
            "product_key": pk,
            "country": ctry_q,
            "currency": ccy_q,
            "paid_price": q_price,
            "dimension": dim_q,
            "base_unit": base_u_q,
            "base_quantity": base_q_val,
            "unit_price": safe_div(q_price, base_q_val, scale="0.0001"),
            "quote_date": str(q_cfg.get("quote_date") or as_of.isoformat()),
            "source": "owner_supplied_quote",
            "note": str(q_cfg.get("note") or ""),
        }

    markets_out: Dict[str, Any] = {}
    charts_out: Dict[str, Any] = {}
    all_shrinkflation: List[Dict[str, Any]] = []

    for (mkt_country, mkt_ccy), m_obs_sorted in sorted(by_market.items()):
        mkt_label = f"{mkt_country} ({mkt_ccy})"

        # Determine baseline vs comparison windows
        cycles_seen = []
        seen_c = set()
        for o in m_obs_sorted:
            if o["income_cycle"] and o["income_cycle"] not in seen_c:
                cycles_seen.append(o["income_cycle"])
                seen_c.add(o["income_cycle"])

        if baseline_start and baseline_end and comparison_start and comparison_end:
            base_obs = [o for o in m_obs_sorted if baseline_start <= o["local_date"] <= baseline_end]
            comp_obs = [o for o in m_obs_sorted if comparison_start <= o["local_date"] <= comparison_end]
            base_label = f"{baseline_start.isoformat()}..{baseline_end.isoformat()}"
            comp_label = f"{comparison_start.isoformat()}..{comparison_end.isoformat()}"
        elif baseline_cycle and comparison_cycle:
            base_obs = [o for o in m_obs_sorted if o["income_cycle"].lower() == baseline_cycle.strip().lower()]
            comp_obs = [o for o in m_obs_sorted if o["income_cycle"].lower() == comparison_cycle.strip().lower()]
            base_label = baseline_cycle
            comp_label = comparison_cycle
        elif len(cycles_seen) >= 2:
            base_label = cycles_seen[0]
            comp_label = cycles_seen[-1]
            base_obs = [o for o in m_obs_sorted if o["income_cycle"] == base_label]
            comp_obs = [o for o in m_obs_sorted if o["income_cycle"] == comp_label]
        else:
            # Split by distinct dates (earliest vs latest) when inside one cycle
            distinct_dates = sorted({o["local_date"] for o in m_obs_sorted})
            if len(distinct_dates) >= 2:
                mid = len(distinct_dates) // 2
                base_dates = set(distinct_dates[:mid])
                comp_dates = set(distinct_dates[mid:])
                base_obs = [o for o in m_obs_sorted if o["local_date"] in base_dates]
                comp_obs = [o for o in m_obs_sorted if o["local_date"] in comp_dates]
                base_label = f"{min(base_dates).isoformat()}..{max(base_dates).isoformat()}"
                comp_label = f"{min(comp_dates).isoformat()}..{max(comp_dates).isoformat()}"
            else:
                base_obs = list(m_obs_sorted)
                comp_obs = []
                base_label = cycles_seen[0] if cycles_seen else "single_period"
                comp_label = "unavailable"

        # Group by (product_key, dimension, base_unit)
        def _group_obs(olist: Sequence[Dict[str, Any]]) -> Dict[Tuple[str, str, str], List[Dict[str, Any]]]:
            g: Dict[Tuple[str, str, str], List[Dict[str, Any]]] = defaultdict(list)
            for o in olist:
                g[(o["product_key"], o["dimension"], o["base_unit"])].append(o)
            return g

        base_groups = _group_obs(base_obs)
        comp_groups = _group_obs(comp_obs)

        total_base_items = len(base_groups)
        total_base_spend = q2(sum((o["paid_price"] for o in base_obs), D_ZERO))

        matched_items: List[Dict[str, Any]] = []
        matched_base_cost = D_ZERO
        matched_comp_cost = D_ZERO
        total_actual_comp_spend_matched = D_ZERO
        total_price_effect = D_ZERO
        total_consumption_effect = D_ZERO
        total_tax_effect = D_ZERO
        total_discount_effect = D_ZERO
        total_fx_effect = D_ZERO
        tax_effect_available_count = 0
        fx_effect_available_count = 0
        max_price_age_days = 0
        cat_basket: Dict[str, Dict[str, Any]] = {}
        mkt_shrinkflation: List[Dict[str, Any]] = []

        for gkey in sorted(base_groups):
            pk, dim, base_unit = gkey
            b_list = base_groups[gkey]
            b_paid, b_qty, b_unit_p = _compute_weighted_avg_unit(b_list)
            b_latest = b_list[-1]

            c_list = comp_groups.get(gkey)
            quote_used = False
            if not c_list:
                q_match = quotes_by_key.get((mkt_country, mkt_ccy, pk))
                if q_match and q_match["dimension"] == dim and q_match["base_unit"] == base_unit:
                    c_list = [
                        {
                            **b_latest,
                            "paid_price": q_match["paid_price"],
                            "package_shelf_price": q_match["paid_price"],
                            "package_base_qty": q_match["base_quantity"],
                            "base_quantity": q_match["base_quantity"],
                            "unit_price": q_match["unit_price"],
                            "local_date": date.fromisoformat(q_match["quote_date"]),
                            "source": "owner_supplied_quote",
                            "tax_amount": None,
                            "tax_unit_price": None,
                            "discount_amount": D_ZERO,
                            "original_currency": None,
                            "original_amount": None,
                        }
                    ]
                    quote_used = True
                else:
                    continue

            c_paid, c_qty, c_unit_p = _compute_weighted_avg_unit(c_list)
            c_latest = c_list[-1]

            # Fixed-basket Laspeyres evaluation using baseline quantity `b_qty`
            fixed_base = q2(b_unit_p * b_qty)
            fixed_comp = q2(c_unit_p * b_qty)
            fixed_delta = q2(fixed_comp - fixed_base)
            unit_delta = q4(c_unit_p - b_unit_p)
            unit_chg_pct = pct(unit_delta, b_unit_p)

            matched_base_cost = q2(matched_base_cost + fixed_base)
            matched_comp_cost = q2(matched_comp_cost + fixed_comp)
            total_actual_comp_spend_matched = q2(total_actual_comp_spend_matched + c_paid)

            # Decompose actual bill difference (c_paid - b_paid) into price vs consumption volume
            consumption_eff = q2((c_qty - b_qty) * b_unit_p)
            price_eff = fixed_delta
            total_price_effect = q2(total_price_effect + price_eff)
            total_consumption_effect = q2(total_consumption_effect + consumption_eff)

            # Tax attribution (ONLY when both baseline & comparison have verified tax_amount)
            tax_eff: Optional[Decimal] = None
            if all(o["tax_unit_price"] is not None for o in b_list) and all(o["tax_unit_price"] is not None for o in c_list):
                b_tax_tot = sum((o["tax_amount"] for o in b_list), D_ZERO)
                c_tax_tot = sum((o["tax_amount"] for o in c_list), D_ZERO)
                b_tax_u = safe_div(b_tax_tot, b_qty, scale="0.0001") or D_ZERO
                c_tax_u = safe_div(c_tax_tot, c_qty, scale="0.0001") or D_ZERO
                tax_eff = q2((c_tax_u - b_tax_u) * b_qty)
                total_tax_effect = q2(total_tax_effect + tax_eff)
                tax_effect_available_count += 1

            # Discount attribution
            b_disc_u = safe_div(sum((o["discount_amount"] for o in b_list), D_ZERO), b_qty, scale="0.0001") or D_ZERO
            c_disc_u = safe_div(sum((o["discount_amount"] for o in c_list), D_ZERO), c_qty, scale="0.0001") or D_ZERO
            disc_eff = q2(-(c_disc_u - b_disc_u) * b_qty)
            total_discount_effect = q2(total_discount_effect + disc_eff)

            # FX attribution (when both periods purchased in the same foreign merchant currency)
            fx_eff: Optional[Decimal] = None
            merchant_local_inflation_pct: Optional[Decimal] = None
            if (
                b_latest["original_currency"]
                and b_latest["original_currency"] == c_latest["original_currency"]
                and b_latest["original_currency"] != mkt_ccy
                and all(o["original_amount"] is not None for o in b_list)
                and all(o["original_amount"] is not None for o in c_list)
            ):
                b_orig_tot = sum((o["original_amount"] for o in b_list), D_ZERO)
                c_orig_tot = sum((o["original_amount"] for o in c_list), D_ZERO)
                b_orig_u = safe_div(b_orig_tot, b_qty, scale="0.0001") or D_ZERO
                c_orig_u = safe_div(c_orig_tot, c_qty, scale="0.0001") or D_ZERO
                if b_orig_tot > D_ZERO and c_orig_tot > D_ZERO:
                    b_eff_rate = b_paid / b_orig_tot
                    c_eff_rate = c_paid / c_orig_tot
                    # FX contribution to fixed-basket cost = (c_rate - b_rate) * c_orig_u * b_qty
                    fx_eff = q2((c_eff_rate - b_eff_rate) * c_orig_u * b_qty)
                    total_fx_effect = q2(total_fx_effect + fx_eff)
                    fx_effect_available_count += 1
                    merchant_local_inflation_pct = pct(c_orig_u - b_orig_u, b_orig_u)

            # Shrinkflation check on unscaled per-package size vs shelf price
            b_pack_qty = b_list[0]["package_base_qty"]
            c_pack_qty = c_latest["package_base_qty"]
            b_pack_price = b_list[0]["package_shelf_price"]
            c_pack_price = c_latest["package_shelf_price"]
            is_shrinkflation = bool(
                c_pack_qty < b_pack_qty
                and c_unit_p > b_unit_p
                and c_pack_price >= q2(b_pack_price * Decimal("0.98"))
            )
            if is_shrinkflation:
                sf_entry = {
                    "product_key": pk,
                    "display_name": b_latest["display_name"],
                    "brand": b_latest["brand"],
                    "country": mkt_country,
                    "currency": mkt_ccy,
                    "base_unit": base_unit,
                    "baseline_package_qty": str(b_pack_qty.normalize()),
                    "current_package_qty": str(c_pack_qty.normalize()),
                    "size_change_pct": str(pct(c_pack_qty - b_pack_qty, b_pack_qty)),
                    "baseline_package_price": money_str(b_pack_price),
                    "current_package_price": money_str(c_pack_price),
                    "baseline_unit_price": str(b_unit_p),
                    "current_unit_price": str(c_unit_p),
                    "unit_price_increase_pct": str(unit_chg_pct),
                    "baseline_tx_id": b_list[0]["transaction_id"],
                    "current_tx_id": c_latest["transaction_id"],
                }
                mkt_shrinkflation.append(sf_entry)
                all_shrinkflation.append(sf_entry)

            age_days = max(0, (as_of - c_latest["local_date"]).days)
            max_price_age_days = max(max_price_age_days, age_days)

            comparison_kind = (
                "equivalent_replacement"
                if (b_latest["comparison_tier"] == "equivalent" or c_latest["comparison_tier"] == "equivalent")
                else "exact_product"
            )

            cat_name = b_latest["category"]
            cb = cat_basket.setdefault(
                cat_name, {"category": cat_name, "baseline_cost": D_ZERO, "current_cost": D_ZERO, "item_count": 0}
            )
            cb["baseline_cost"] = q2(cb["baseline_cost"] + fixed_base)
            cb["current_cost"] = q2(cb["current_cost"] + fixed_comp)
            cb["item_count"] += 1

            matched_items.append(
                {
                    "product_key": pk,
                    "display_name": b_latest["display_name"],
                    "brand": b_latest["brand"],
                    "category": cat_name,
                    "subcategory": b_latest["subcategory"],
                    "comparison_kind": comparison_kind,
                    "current_price_source": "owner_supplied_quote" if quote_used else "verified_receipt",
                    "base_unit": base_unit,
                    "baseline_quantity": str(b_qty.normalize()),
                    "comparison_quantity": str(c_qty.normalize()),
                    "baseline_unit_price": str(b_unit_p),
                    "current_unit_price": str(c_unit_p),
                    "unit_price_change": str(unit_delta),
                    "unit_price_change_pct": str(unit_chg_pct) if unit_chg_pct is not None else None,
                    "fixed_basket_baseline_cost": money_str(fixed_base),
                    "fixed_basket_current_cost": money_str(fixed_comp),
                    "fixed_basket_monetary_change": money_str(fixed_delta),
                    "actual_baseline_spend": money_str(b_paid),
                    "actual_comparison_spend": money_str(c_paid),
                    "attribution": {
                        "price_effect": money_str(price_eff),
                        "consumption_quantity_effect": money_str(consumption_eff),
                        "tax_effect": money_str(tax_eff) if tax_eff is not None else None,
                        "discount_effect": money_str(disc_eff),
                        "fx_effect": money_str(fx_eff) if fx_eff is not None else None,
                        "merchant_local_price_change_pct": (
                            str(merchant_local_inflation_pct) if merchant_local_inflation_pct is not None else None
                        ),
                    },
                    "shrinkflation_detected": is_shrinkflation,
                    "price_age_days": age_days,
                    "baseline_tx_ids": [o["transaction_id"] for o in (b_list[:max_detail_items] if max_detail_items else b_list)],
                    "comparison_tx_ids": [o["transaction_id"] for o in (c_list[:max_detail_items] if max_detail_items else c_list)],
                }
            )

        # Basket headline metrics & strict coverage honesty
        coverage_item_pct = pct(Decimal(len(matched_items)), Decimal(total_base_items)) if total_base_items > 0 else D_ZERO
        coverage_spend_pct = pct(matched_base_cost, total_base_spend) if total_base_spend > D_ZERO else D_ZERO
        if not matched_items:
            coverage_status = "insufficient_data"
            basket_infl_pct = None
            purchasing_power_pct = None
            basket_delta = None
        else:
            coverage_status = "sufficient" if (coverage_spend_pct or D_ZERO) >= Decimal("50") else "partial_coverage"
            basket_delta = q2(matched_comp_cost - matched_base_cost)
            basket_infl_pct = pct(basket_delta, matched_base_cost) if matched_base_cost > D_ZERO else None
            # Purchasing power change = (baseline / current - 1) * 100
            if matched_comp_cost > D_ZERO:
                pp_ratio = (matched_base_cost / matched_comp_cost) - Decimal("1")
                purchasing_power_pct = (pp_ratio * D_HUNDRED).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
            else:
                purchasing_power_pct = None

        # Multi-period comparable basket timeline across observed income cycles (single O(N) pre-group!)
        matched_keys = {(m["product_key"], m["base_unit"]): to_decimal(m["baseline_quantity"]) for m in matched_items}
        period_timeline: List[Dict[str, Any]] = []
        if matched_keys and cycles_seen:
            obs_by_cycle: Dict[str, List[Dict[str, Any]]] = defaultdict(list)
            for o in m_obs_sorted:
                if (o["product_key"], o["base_unit"]) in matched_keys:
                    obs_by_cycle[o["income_cycle"]].append(o)
            last_known_unit_price: Dict[Tuple[str, str], Decimal] = {}
            for cyc_name in cycles_seen:
                cyc_obs = obs_by_cycle.get(cyc_name, ())
                cyc_by_ku: Dict[Tuple[str, str], List[Dict[str, Any]]] = defaultdict(list)
                for o in cyc_obs:
                    cyc_by_ku[(o["product_key"], o["base_unit"])].append(o)
                observed_here = 0
                for ku, olist in cyc_by_ku.items():
                    _, _, wp = _compute_weighted_avg_unit(olist)
                    last_known_unit_price[ku] = wp
                    observed_here += 1
                if len(last_known_unit_price) == len(matched_keys):
                    cost = q2(sum((last_known_unit_price[ku] * qty for ku, qty in matched_keys.items()), D_ZERO))
                    idx_val = (
                        ((cost / matched_base_cost) * D_HUNDRED).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
                        if matched_base_cost > D_ZERO
                        else None
                    )
                    period_timeline.append(
                        {
                            "period": cyc_name,
                            "basket_cost": money_str(cost),
                            "index_base_100": str(idx_val) if idx_val is not None else None,
                            "fresh_items_observed": observed_here,
                            "total_basket_items": len(matched_keys),
                        }
                    )

        cat_basket_ser = [
            {
                "category": cb["category"],
                "baseline_cost": money_str(cb["baseline_cost"]),
                "current_cost": money_str(cb["current_cost"]),
                "monetary_change": money_str(q2(cb["current_cost"] - cb["baseline_cost"])),
                "inflation_pct": (
                    str(pct(q2(cb["current_cost"] - cb["baseline_cost"]), cb["baseline_cost"]))
                    if cb["baseline_cost"] > D_ZERO
                    else None
                ),
                "matched_item_count": cb["item_count"],
            }
            for cb in sorted(cat_basket.values(), key=lambda x: x["category"])
        ]

        markets_out[mkt_label] = {
            "country": mkt_country,
            "currency": mkt_ccy,
            "baseline_period": base_label,
            "comparison_period": comp_label,
            "coverage": {
                "status": coverage_status,
                "matched_items": len(matched_items),
                "total_baseline_items": total_base_items,
                "item_coverage_pct": str(coverage_item_pct),
                "spend_coverage_pct": str(coverage_spend_pct),
                "max_price_age_days": max_price_age_days if matched_items else None,
            },
            "fixed_basket": {
                "baseline_cost": money_str(matched_base_cost),
                "current_cost": money_str(matched_comp_cost),
                "monetary_change": money_str(basket_delta) if basket_delta is not None else None,
                "personal_inflation_pct": str(basket_infl_pct) if basket_infl_pct is not None else None,
                "purchasing_power_change_pct": str(purchasing_power_pct) if purchasing_power_pct is not None else None,
                "lifestyle_cost_multiplier": (
                    str(safe_div(matched_comp_cost, matched_base_cost, scale="0.0001"))
                    if (matched_items and matched_base_cost > D_ZERO)
                    else None
                ),
                "actual_comparison_spend_on_basket_items": money_str(total_actual_comp_spend_matched),
            },
            "attribution_summary": {
                "pure_price_effect": money_str(total_price_effect),
                "consumption_quantity_effect": money_str(total_consumption_effect),
                "tax_effect": money_str(total_tax_effect) if tax_effect_available_count > 0 else None,
                "tax_verified_items": tax_effect_available_count,
                "discount_effect": money_str(total_discount_effect),
                "fx_effect": money_str(total_fx_effect) if fx_effect_available_count > 0 else None,
                "fx_verified_items": fx_effect_available_count,
            },
            "by_category": cat_basket_ser,
            "comparable_items": matched_items,
            "shrinkflation_alerts": mkt_shrinkflation,
            "basket_timeline": period_timeline,
        }

        charts_out[mkt_label] = {
            "comparable_basket_comparison": {
                "chart_type": "bar_and_line",
                "title": f"Personal Fixed-Basket Cost of Living — {mkt_label}",
                "country": mkt_country,
                "currency": mkt_ccy,
                "periods": [pt["period"] for pt in period_timeline] or [base_label, comp_label],
                "basket_costs": (
                    [pt["basket_cost"] for pt in period_timeline]
                    if period_timeline
                    else ([money_str(matched_base_cost), money_str(matched_comp_cost)] if matched_items else [])
                ),
                "category_labels": [c["category"] for c in cat_basket_ser],
                "category_baseline_costs": [c["baseline_cost"] for c in cat_basket_ser],
                "category_current_costs": [c["current_cost"] for c in cat_basket_ser],
            }
        }

    # Geographic price comparison across countries (same product_key & base_unit, currencies kept separate!)
    fx_rates = fx_rates_override if fx_rates_override is not None else (dataset.config.get("fx_rates") or {})

    geo_comparisons: List[Dict[str, Any]] = []
    for (pk, base_unit), country_map in sorted(latest_by_prod_country.items()):
        distinct_countries = {c for c, _ in country_map}
        if len(distinct_countries) < 2:
            continue
        entries_geo = []
        for (ctry, ccy_m), o in sorted(country_map.items()):
            entries_geo.append(
                {
                    "country": ctry,
                    "currency": ccy_m,
                    "latest_unit_price": str(o["unit_price"]),
                    "base_unit": base_unit,
                    "observed_date": o["local_date"].isoformat(),
                    "transaction_id": o["transaction_id"],
                }
            )
        # Optional disclosed FX comparison ONLY if owner provided explicit dated conversion rate
        converted_comparison = None
        if len(entries_geo) >= 2:
            base_e = entries_geo[0]
            conv_list = []
            all_converted = True
            for e_geo in entries_geo:
                if e_geo["currency"] == base_e["currency"]:
                    conv_list.append(
                        {
                            "country": e_geo["country"],
                            "converted_unit_price": e_geo["latest_unit_price"],
                            "target_currency": base_e["currency"],
                            "fx_rate_used": "1",
                            "fx_as_of": e_geo["observed_date"],
                        }
                    )
                else:
                    rk = f"{e_geo['currency']}->{base_e['currency']}"
                    r_info = fx_rates.get(rk)
                    if isinstance(r_info, dict) and r_info.get("rate"):
                        rate_d = to_decimal(r_info["rate"])
                        conv_u = q4(to_decimal(e_geo["latest_unit_price"]) * rate_d)
                        conv_list.append(
                            {
                                "country": e_geo["country"],
                                "converted_unit_price": str(conv_u),
                                "target_currency": base_e["currency"],
                                "fx_rate_used": str(rate_d),
                                "fx_as_of": str(r_info.get("as_of") or "unspecified"),
                            }
                        )
                    else:
                        all_converted = False
            if all_converted and conv_list:
                converted_comparison = {
                    "target_currency": base_e["currency"],
                    "disclosed_fx_basis": "owner_supplied_dated_rates",
                    "entries": conv_list,
                }
        geo_comparisons.append(
            {
                "product_key": pk,
                "display_name": next(iter(country_map.values()))["display_name"],
                "base_unit": base_unit,
                "native_currency_prices": entries_geo,
                "optional_converted_comparison": converted_comparison,
            }
        )

    # Goal affordability & repricing impact (never mutates owner goal without approval!)
    goal_impacts: List[Dict[str, Any]] = []
    for g in dataset.config.get("savings_goals") or []:
        g_name = str(g.get("name") or g.get("goal_id") or "Goal")
        g_ccy = str(g.get("currency") or "").upper()
        try:
            orig_target = q2(g.get("original_target_amount") or g["target_amount"])
            cur_target = q2(g["target_amount"])
            allocated = q2(g.get("allocated_amount") or D_ZERO)
            planned_contrib = (
                q2(g["planned_cycle_contribution"])
                if g.get("planned_cycle_contribution") not in (None, "")
                else None
            )
        except Exception:
            continue

        revised_target = cur_target
        repricing_source = "owner_target"
        if g.get("current_quote_amount") not in (None, ""):
            revised_target = q2(g["current_quote_amount"])
            repricing_source = "owner_supplied_quote"
        elif g.get("linked_product_key"):
            lpk = normalize_key(g["linked_product_key"])
            # Check latest verified quote or receipt in same currency
            matching_quotes = [q for (_, qccy, qpk), q in quotes_by_key.items() if qccy == g_ccy and qpk == lpk]
            if matching_quotes:
                revised_target = q2(matching_quotes[-1]["paid_price"])
                repricing_source = "linked_product_quote"
            elif (g_ccy, lpk) in latest_by_ccy_prod:
                revised_target = q2(latest_by_ccy_prod[(g_ccy, lpk)])
                repricing_source = "linked_verified_receipt"

        price_diff = q2(revised_target - orig_target)
        price_diff_pct = pct(price_diff, orig_target) if orig_target > D_ZERO else None
        orig_rem = max(D_ZERO, q2(orig_target - allocated))
        rev_rem = max(D_ZERO, q2(revised_target - allocated))

        orig_cycles: Optional[int] = None
        rev_cycles: Optional[int] = None
        extra_cycles: Optional[int] = None
        extra_contrib_same_timeline: Optional[Decimal] = None
        if planned_contrib and planned_contrib > D_ZERO:
            orig_cycles = int(math.ceil(orig_rem / planned_contrib)) if orig_rem > D_ZERO else 0
            rev_cycles = int(math.ceil(rev_rem / planned_contrib)) if rev_rem > D_ZERO else 0
            extra_cycles = rev_cycles - orig_cycles
            if orig_cycles > 0:
                needed_per_cycle = q2(rev_rem / Decimal(orig_cycles))
                extra_contrib_same_timeline = max(D_ZERO, q2(needed_per_cycle - planned_contrib))

        goal_impacts.append(
            {
                "goal_id": g.get("goal_id") or normalize_key(g_name),
                "name": g_name,
                "currency": g_ccy,
                "allocated_savings": money_str(allocated),
                "original_target": money_str(orig_target),
                "revised_target": money_str(revised_target),
                "repricing_source": repricing_source,
                "price_difference": money_str(price_diff),
                "price_difference_pct": str(price_diff_pct) if price_diff_pct is not None else None,
                "planned_contribution_per_cycle": money_str(planned_contrib) if planned_contrib is not None else None,
                "cycles_needed_original": orig_cycles,
                "cycles_needed_revised": rev_cycles,
                "additional_cycles_needed": extra_cycles,
                "extra_contribution_per_cycle_to_keep_timeline": (
                    money_str(extra_contrib_same_timeline) if extra_contrib_same_timeline is not None else None
                ),
                "owner_approval_required_to_update_target": revised_target != cur_target,
            }
        )

    return {
        "feature": "personal_inflation",
        "as_of_date": as_of.isoformat(),
        "methodology": "personal_fixed_basket_laspeyres_verified_unit_prices",
        "markets": markets_out,
        "geographic_price_differences": geo_comparisons,
        "shrinkflation_alerts": all_shrinkflation,
        "goal_repricing_impacts": goal_impacts,
        "missing_unit_size_count": missing_size_count,
        "missing_unit_size_items": missing_size_items,
        "charts": charts_out,
    }
