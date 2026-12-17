"""Feature 1 (Spending Analysis) and Feature 2 (Spending Forecasts).

Reads strictly from canonical `IntelligenceDataset` records using exact `Decimal`.
Never counts item rows and transaction totals twice, never blends distinct currencies,
and separates actual expenditure from predicted expenditure.
"""

from __future__ import annotations

from collections import defaultdict
from datetime import date, timedelta
from decimal import Decimal, ROUND_HALF_UP
from typing import Any, Dict, List, Optional, Sequence, Tuple

from ..money import allocate_proportional, money_str
from .dataset import (
    D_ZERO,
    IntelligenceDataset,
    TxEntry,
    infer_income_cycles,
    median_decimal,
    normalize_key,
    pct,
    percentile_decimal,
    personal_item_weights,
    q2,
    safe_div,
)


def _allocate_item_amounts(total_amt: Decimal, weights: Sequence[Decimal]) -> List[Decimal]:
    if not weights:
        return []
    if total_amt == D_ZERO:
        return [D_ZERO for _ in weights]
    pos_weights = [w if w > D_ZERO else D_ZERO for w in weights]
    if sum(pos_weights, D_ZERO) == D_ZERO:
        pos_weights = [Decimal("1") for _ in weights]
    return allocate_proportional(total_amt, pos_weights)


def _append_ref(target_list: List[Dict[str, Any]], ref: Dict[str, Any], max_refs: Optional[int]) -> None:
    if max_refs is not None and len(target_list) >= max_refs:
        return
    target_list.append(ref)


def analyze_spending(
    dataset: IntelligenceDataset,
    *,
    income_cycle: Optional[str] = None,
    year: Optional[int] = None,
    start_date: Optional[date] = None,
    end_date: Optional[date] = None,
    account_id: Optional[str] = None,
    currency: Optional[str] = None,
    country: Optional[str] = None,
    include_historical: bool = False,
    max_drilldown_refs: Optional[int] = 500,
) -> Dict[str, Any]:
    """Comprehensive Feature 1 Spending Analysis strictly isolated by currency.

    Breaks down personal net spending vs gross cash outflow across:
    categories, subcategories, individual products, income cycles, calendar years,
    accounts, countries, currencies, essential vs discretionary, and period trends.
    Separately reports excluded non-expenditure movements (transfers, loans, deposits,
    reimbursements, advances, income, refunds, gifts received) and historical records.
    """
    entries = dataset.filter_entries(
        income_cycle=income_cycle,
        year=year,
        start_date=start_date,
        end_date=end_date,
        account_id=account_id,
        currency=currency,
        country=country,
        include_historical=include_historical,
    )
    essential_cats = dataset.essential_categories()

    # Per-currency accumulators
    by_ccy: Dict[str, Dict[str, Any]] = {}
    seen_transfers: Dict[str, Dict[str, Any]] = {}
    excluded_summary: Dict[str, Dict[str, Dict[str, Any]]] = defaultdict(dict)

    def _ensure_ccy(ccy: str) -> Dict[str, Any]:
        if ccy not in by_ccy:
            by_ccy[ccy] = {
                "currency": ccy,
                "gross_outflow": D_ZERO,
                "personal_net_spend": D_ZERO,
                "friend_shares_fronted": D_ZERO,
                "refunds_applied": D_ZERO,
                "unlinked_refunds_deducted": D_ZERO,
                "essential_net_spend": D_ZERO,
                "discretionary_net_spend": D_ZERO,
                "financial_charges_net_spend": D_ZERO,
                "spending_tx_count": 0,
                "spending_item_count": 0,
                "income_total": D_ZERO,
                "by_category": {},
                "by_product": {},
                "by_income_cycle": {},
                "by_year": {},
                "by_account": {},
                "by_country": {},
            }
        return by_ccy[ccy]

    def _add_excluded(ccy: str, bucket: str, amount: Decimal, tx_id: str) -> None:
        b = excluded_summary[ccy].setdefault(bucket, {"amount": D_ZERO, "tx_count": 0, "tx_ids": []})
        b["amount"] = q2(b["amount"] + amount)
        b["tx_count"] += 1
        if max_drilldown_refs is None or len(b["tx_ids"]) < max_drilldown_refs:
            b["tx_ids"].append(tx_id)

    unlinked_refund_ids = {e.tx.transaction_id for e in dataset.unlinked_refunds}

    for entry in entries:
        tx = entry.tx
        ccy = tx.currency.upper()
        slot = _ensure_ccy(ccy)
        eff = dataset.spending_effect(entry)

        if eff.movement_class == "transfer":
            # Consolidate both legs of a transfer under shared transaction_id without double-counting
            if tx.transaction_id not in seen_transfers:
                seen_transfers[tx.transaction_id] = {
                    "transaction_id": tx.transaction_id,
                    "transaction_type": tx.transaction_type,
                    "local_date": tx.local_date.isoformat(),
                    "legs": [],
                }
                _add_excluded(ccy, "internal_transfers", eff.non_expenditure_amount, tx.transaction_id)
            seen_transfers[tx.transaction_id]["legs"].append(
                {
                    "account_id": tx.account_id,
                    "account_display": tx.account_display_name,
                    "currency": ccy,
                    "flow": tx.flow_direction,
                    "amount": money_str(tx.verified_total),
                }
            )
            continue

        if eff.movement_class == "income":
            slot["income_total"] = q2(slot["income_total"] + eff.non_expenditure_amount)
            _add_excluded(ccy, "income", eff.non_expenditure_amount, tx.transaction_id)
            continue
        if eff.movement_class == "loan":
            _add_excluded(ccy, "loan_principal", eff.non_expenditure_amount, tx.transaction_id)
            continue
        if eff.movement_class == "deposit":
            _add_excluded(ccy, "refundable_deposits", eff.non_expenditure_amount, tx.transaction_id)
            continue
        if eff.movement_class == "reimbursement":
            _add_excluded(ccy, "reimbursements_and_advances", eff.non_expenditure_amount, tx.transaction_id)
            continue
        if eff.movement_class == "gift_received":
            _add_excluded(ccy, "gifts_received", eff.non_expenditure_amount, tx.transaction_id)
            continue
        if eff.movement_class == "refund":
            _add_excluded(ccy, "refunds_received", eff.refunded_amount, tx.transaction_id)
            if tx.transaction_id in unlinked_refund_ids:
                slot["unlinked_refunds_deducted"] = q2(slot["unlinked_refunds_deducted"] + eff.refunded_amount)
                slot["personal_net_spend"] = q2(slot["personal_net_spend"] - eff.refunded_amount)
                # Keep cycle / year / account / country breakdowns reconciled with personal_net_spend
                cyc_key_r = tx.income_cycle.strip() or "Unspecified Cycle"
                cyc_r = slot["by_income_cycle"].setdefault(
                    cyc_key_r,
                    {
                        "income_cycle": cyc_key_r,
                        "first_date": tx.local_date,
                        "last_date": tx.local_date,
                        "gross_outflow": D_ZERO,
                        "personal_net_spend": D_ZERO,
                        "essential_net_spend": D_ZERO,
                        "discretionary_net_spend": D_ZERO,
                        "financial_charges_net_spend": D_ZERO,
                        "tx_count": 0,
                    },
                )
                cyc_r["first_date"] = min(cyc_r["first_date"], tx.local_date)
                cyc_r["last_date"] = max(cyc_r["last_date"], tx.local_date)
                cyc_r["personal_net_spend"] = q2(cyc_r["personal_net_spend"] - eff.refunded_amount)
                yr_r = slot["by_year"].setdefault(
                    str(tx.local_date.year),
                    {"year": tx.local_date.year, "gross_outflow": D_ZERO, "personal_net_spend": D_ZERO, "tx_count": 0},
                )
                yr_r["personal_net_spend"] = q2(yr_r["personal_net_spend"] - eff.refunded_amount)
                acc_r = slot["by_account"].setdefault(
                    tx.account_id,
                    {
                        "account_id": tx.account_id,
                        "account_display": tx.account_display_name,
                        "gross_outflow": D_ZERO,
                        "personal_net_spend": D_ZERO,
                        "tx_count": 0,
                    },
                )
                acc_r["personal_net_spend"] = q2(acc_r["personal_net_spend"] - eff.refunded_amount)
                ctry_key_r = tx.country.strip() or "Unknown"
                ctry_r = slot["by_country"].setdefault(
                    ctry_key_r,
                    {"country": ctry_key_r, "gross_outflow": D_ZERO, "personal_net_spend": D_ZERO, "tx_count": 0},
                )
                ctry_r["personal_net_spend"] = q2(ctry_r["personal_net_spend"] - eff.refunded_amount)
            continue

        # Genuine spending transaction (gross cash outflow and/or net personal consumption)
        slot["gross_outflow"] = q2(slot["gross_outflow"] + eff.gross_outflow)
        slot["personal_net_spend"] = q2(slot["personal_net_spend"] + eff.personal_net_spend)
        slot["friend_shares_fronted"] = q2(slot["friend_shares_fronted"] + eff.friend_share)
        slot["refunds_applied"] = q2(slot["refunds_applied"] + eff.refunded_amount)
        slot["spending_tx_count"] += 1

        ref = entry.source_ref()

        # Cycle / Year / Account / Country totals (exact transaction-level, zero double-count)
        cyc_key = tx.income_cycle.strip() or "Unspecified Cycle"
        cyc_rec = slot["by_income_cycle"].setdefault(
            cyc_key,
            {
                "income_cycle": cyc_key,
                "first_date": tx.local_date,
                "last_date": tx.local_date,
                "gross_outflow": D_ZERO,
                "personal_net_spend": D_ZERO,
                "essential_net_spend": D_ZERO,
                "discretionary_net_spend": D_ZERO,
                "financial_charges_net_spend": D_ZERO,
                "tx_count": 0,
            },
        )
        cyc_rec["first_date"] = min(cyc_rec["first_date"], tx.local_date)
        cyc_rec["last_date"] = max(cyc_rec["last_date"], tx.local_date)
        cyc_rec["gross_outflow"] = q2(cyc_rec["gross_outflow"] + eff.gross_outflow)
        cyc_rec["personal_net_spend"] = q2(cyc_rec["personal_net_spend"] + eff.personal_net_spend)
        cyc_rec["tx_count"] += 1

        yr_key = str(tx.local_date.year)
        yr_rec = slot["by_year"].setdefault(
            yr_key, {"year": tx.local_date.year, "gross_outflow": D_ZERO, "personal_net_spend": D_ZERO, "tx_count": 0}
        )
        yr_rec["gross_outflow"] = q2(yr_rec["gross_outflow"] + eff.gross_outflow)
        yr_rec["personal_net_spend"] = q2(yr_rec["personal_net_spend"] + eff.personal_net_spend)
        yr_rec["tx_count"] += 1

        acc_rec = slot["by_account"].setdefault(
            tx.account_id,
            {
                "account_id": tx.account_id,
                "account_display": tx.account_display_name,
                "gross_outflow": D_ZERO,
                "personal_net_spend": D_ZERO,
                "tx_count": 0,
            },
        )
        acc_rec["gross_outflow"] = q2(acc_rec["gross_outflow"] + eff.gross_outflow)
        acc_rec["personal_net_spend"] = q2(acc_rec["personal_net_spend"] + eff.personal_net_spend)
        acc_rec["tx_count"] += 1

        ctry_key = tx.country.strip() or "Unknown"
        ctry_rec = slot["by_country"].setdefault(
            ctry_key, {"country": ctry_key, "gross_outflow": D_ZERO, "personal_net_spend": D_ZERO, "tx_count": 0}
        )
        ctry_rec["gross_outflow"] = q2(ctry_rec["gross_outflow"] + eff.gross_outflow)
        ctry_rec["personal_net_spend"] = q2(ctry_rec["personal_net_spend"] + eff.personal_net_spend)
        ctry_rec["tx_count"] += 1

        # Item-level exact allocation (guarantees sum(categories) == tx.personal_net_spend to 0.01)
        items = tx.items
        if items:
            gross_weights = [q2(it.final_price) for it in items]
            net_weights = personal_item_weights(tx)
            net_allocs = _allocate_item_amounts(eff.personal_net_spend, net_weights)
            gross_allocs = _allocate_item_amounts(eff.gross_outflow, gross_weights)
            seen_cats_in_tx = set()
            for it, it_net, it_gross in zip(items, net_allocs, gross_allocs):
                slot["spending_item_count"] += 1
                cat = (it.category or tx.primary_category or "Uncategorized").strip()
                sub = (it.subcategory or tx.primary_subcategory or "Uncategorized").strip()
                is_fc = cat == "Financial Charges" or tx.transaction_type == "financial_charge"
                is_ess = (cat in essential_cats) and not is_fc

                if is_fc:
                    slot["financial_charges_net_spend"] = q2(slot["financial_charges_net_spend"] + it_net)
                    cyc_rec["financial_charges_net_spend"] = q2(cyc_rec["financial_charges_net_spend"] + it_net)
                elif is_ess:
                    slot["essential_net_spend"] = q2(slot["essential_net_spend"] + it_net)
                    cyc_rec["essential_net_spend"] = q2(cyc_rec["essential_net_spend"] + it_net)
                else:
                    slot["discretionary_net_spend"] = q2(slot["discretionary_net_spend"] + it_net)
                    cyc_rec["discretionary_net_spend"] = q2(cyc_rec["discretionary_net_spend"] + it_net)

                cat_rec = slot["by_category"].setdefault(
                    cat,
                    {
                        "category": cat,
                        "classification": "financial_charge" if is_fc else ("essential" if is_ess else "discretionary"),
                        "gross_outflow": D_ZERO,
                        "personal_net_spend": D_ZERO,
                        "item_count": 0,
                        "tx_count": 0,
                        "subcategories": {},
                        "transactions": [],
                    },
                )
                cat_rec["gross_outflow"] = q2(cat_rec["gross_outflow"] + it_gross)
                cat_rec["personal_net_spend"] = q2(cat_rec["personal_net_spend"] + it_net)
                cat_rec["item_count"] += 1
                if cat not in seen_cats_in_tx:
                    cat_rec["tx_count"] += 1
                    _append_ref(cat_rec["transactions"], ref, max_drilldown_refs)
                    seen_cats_in_tx.add(cat)

                sub_rec = cat_rec["subcategories"].setdefault(
                    sub,
                    {
                        "subcategory": sub,
                        "gross_outflow": D_ZERO,
                        "personal_net_spend": D_ZERO,
                        "item_count": 0,
                    },
                )
                sub_rec["gross_outflow"] = q2(sub_rec["gross_outflow"] + it_gross)
                sub_rec["personal_net_spend"] = q2(sub_rec["personal_net_spend"] + it_net)
                sub_rec["item_count"] += 1

                prod_key = it.product_key or normalize_key(it.description) or "unnamed_item"
                prod_rec = slot["by_product"].setdefault(
                    prod_key,
                    {
                        "product_key": prod_key,
                        "display_name": it.description,
                        "category": cat,
                        "subcategory": sub,
                        "unit_count": 0,
                        "gross_outflow": D_ZERO,
                        "personal_net_spend": D_ZERO,
                        "min_unit_paid": it_net,
                        "max_unit_paid": it_net,
                        "transaction_ids": [],
                    },
                )
                prod_rec["unit_count"] += 1
                prod_rec["gross_outflow"] = q2(prod_rec["gross_outflow"] + it_gross)
                prod_rec["personal_net_spend"] = q2(prod_rec["personal_net_spend"] + it_net)
                prod_rec["min_unit_paid"] = min(prod_rec["min_unit_paid"], it_net)
                prod_rec["max_unit_paid"] = max(prod_rec["max_unit_paid"], it_net)
                if (max_drilldown_refs is None or len(prod_rec["transaction_ids"]) < max_drilldown_refs) and (
                    not prod_rec["transaction_ids"] or prod_rec["transaction_ids"][-1] != tx.transaction_id
                ):
                    prod_rec["transaction_ids"].append(tx.transaction_id)
        else:
            # Fallback for transaction blocks without itemized lines (preserves category reconciliation)
            cat = (tx.primary_category or "Uncategorized").strip()
            sub = (tx.primary_subcategory or "Uncategorized").strip()
            is_fc = cat == "Financial Charges" or tx.transaction_type == "financial_charge"
            is_ess = (cat in essential_cats) and not is_fc
            if is_fc:
                slot["financial_charges_net_spend"] = q2(slot["financial_charges_net_spend"] + eff.personal_net_spend)
                cyc_rec["financial_charges_net_spend"] = q2(cyc_rec["financial_charges_net_spend"] + eff.personal_net_spend)
            elif is_ess:
                slot["essential_net_spend"] = q2(slot["essential_net_spend"] + eff.personal_net_spend)
                cyc_rec["essential_net_spend"] = q2(cyc_rec["essential_net_spend"] + eff.personal_net_spend)
            else:
                slot["discretionary_net_spend"] = q2(slot["discretionary_net_spend"] + eff.personal_net_spend)
                cyc_rec["discretionary_net_spend"] = q2(cyc_rec["discretionary_net_spend"] + eff.personal_net_spend)
            cat_rec = slot["by_category"].setdefault(
                cat,
                {
                    "category": cat,
                    "classification": "financial_charge" if is_fc else ("essential" if is_ess else "discretionary"),
                    "gross_outflow": D_ZERO,
                    "personal_net_spend": D_ZERO,
                    "item_count": 0,
                    "tx_count": 0,
                    "subcategories": {},
                    "transactions": [],
                },
            )
            cat_rec["gross_outflow"] = q2(cat_rec["gross_outflow"] + eff.gross_outflow)
            cat_rec["personal_net_spend"] = q2(cat_rec["personal_net_spend"] + eff.personal_net_spend)
            cat_rec["tx_count"] += 1
            _append_ref(cat_rec["transactions"], ref, max_drilldown_refs)
            sub_rec = cat_rec["subcategories"].setdefault(
                sub,
                {"subcategory": sub, "gross_outflow": D_ZERO, "personal_net_spend": D_ZERO, "item_count": 0},
            )
            sub_rec["gross_outflow"] = q2(sub_rec["gross_outflow"] + eff.gross_outflow)
            sub_rec["personal_net_spend"] = q2(sub_rec["personal_net_spend"] + eff.personal_net_spend)

    # Finalize serialized currency reports + trends + approved chart series
    currencies_out: Dict[str, Any] = {}
    charts_out: Dict[str, Any] = {}

    for ccy in sorted(by_ccy):
        slot = by_ccy[ccy]
        cat_denom = q2(
            slot["essential_net_spend"] + slot["discretionary_net_spend"] + slot["financial_charges_net_spend"]
        )

        # Categories sorted descending by personal net spend
        cats_sorted = sorted(
            slot["by_category"].values(),
            key=lambda c: (-c["personal_net_spend"], c["category"]),
        )
        cats_ser: List[Dict[str, Any]] = []
        for c in cats_sorted:
            subs_sorted = sorted(
                c["subcategories"].values(),
                key=lambda s: (-s["personal_net_spend"], s["subcategory"]),
            )
            cats_ser.append(
                {
                    "category": c["category"],
                    "classification": c["classification"],
                    "gross_outflow": money_str(c["gross_outflow"]),
                    "personal_net_spend": money_str(c["personal_net_spend"]),
                    "share_pct": str(pct(c["personal_net_spend"], cat_denom)) if cat_denom > D_ZERO else None,
                    "item_count": c["item_count"],
                    "tx_count": c["tx_count"],
                    "subcategories": [
                        {
                            "subcategory": s["subcategory"],
                            "gross_outflow": money_str(s["gross_outflow"]),
                            "personal_net_spend": money_str(s["personal_net_spend"]),
                            "share_of_category_pct": (
                                str(pct(s["personal_net_spend"], c["personal_net_spend"]))
                                if c["personal_net_spend"] > D_ZERO
                                else None
                            ),
                            "item_count": s["item_count"],
                        }
                        for s in subs_sorted
                    ],
                    "transactions": c["transactions"],
                }
            )

        # Products sorted descending by personal net spend
        prods_sorted = sorted(
            slot["by_product"].values(),
            key=lambda p: (-p["personal_net_spend"], p["product_key"]),
        )
        prods_ser = [
            {
                "product_key": p["product_key"],
                "display_name": p["display_name"],
                "category": p["category"],
                "subcategory": p["subcategory"],
                "unit_count": p["unit_count"],
                "gross_outflow": money_str(p["gross_outflow"]),
                "personal_net_spend": money_str(p["personal_net_spend"]),
                "avg_unit_paid": money_str(q2(p["personal_net_spend"] / Decimal(p["unit_count"]))),
                "min_unit_paid": money_str(p["min_unit_paid"]),
                "max_unit_paid": money_str(p["max_unit_paid"]),
                "transaction_ids": p["transaction_ids"],
            }
            for p in prods_sorted
        ]

        # Income cycles chronological with cycle-over-cycle spending trends
        cycs_sorted = sorted(
            slot["by_income_cycle"].values(),
            key=lambda c: (c["first_date"], c["income_cycle"]),
        )
        cycs_ser: List[Dict[str, Any]] = []
        prev_net: Optional[Decimal] = None
        for c in cycs_sorted:
            delta = q2(c["personal_net_spend"] - prev_net) if prev_net is not None else None
            delta_pct = pct(delta, prev_net) if (delta is not None and prev_net and prev_net > D_ZERO) else None
            cycs_ser.append(
                {
                    "income_cycle": c["income_cycle"],
                    "first_date": c["first_date"].isoformat(),
                    "last_date": c["last_date"].isoformat(),
                    "gross_outflow": money_str(c["gross_outflow"]),
                    "personal_net_spend": money_str(c["personal_net_spend"]),
                    "essential_net_spend": money_str(c["essential_net_spend"]),
                    "discretionary_net_spend": money_str(c["discretionary_net_spend"]),
                    "financial_charges_net_spend": money_str(c["financial_charges_net_spend"]),
                    "tx_count": c["tx_count"],
                    "change_vs_previous_cycle": money_str(delta) if delta is not None else None,
                    "change_vs_previous_cycle_pct": str(delta_pct) if delta_pct is not None else None,
                }
            )
            prev_net = c["personal_net_spend"]

        # Trend direction summary across cycles
        trend_summary: Dict[str, Any]
        if len(cycs_sorted) < 2:
            trend_summary = {
                "direction": "insufficient_data",
                "cycles_compared": len(cycs_sorted),
                "note": "At least 2 income cycles are required to compute a spending trend.",
            }
        else:
            first_v = cycs_sorted[0]["personal_net_spend"]
            last_v = cycs_sorted[-1]["personal_net_spend"]
            diff_v = q2(last_v - first_v)
            chg_pct = pct(diff_v, first_v) if first_v > D_ZERO else None
            direction = "increasing" if diff_v > D_ZERO else ("decreasing" if diff_v < D_ZERO else "flat")
            trend_summary = {
                "direction": direction,
                "cycles_compared": len(cycs_sorted),
                "first_cycle": cycs_sorted[0]["income_cycle"],
                "latest_cycle": cycs_sorted[-1]["income_cycle"],
                "net_change": money_str(diff_v),
                "net_change_pct": str(chg_pct) if chg_pct is not None else None,
            }

        years_ser = [
            {
                "year": y["year"],
                "gross_outflow": money_str(y["gross_outflow"]),
                "personal_net_spend": money_str(y["personal_net_spend"]),
                "tx_count": y["tx_count"],
            }
            for y in sorted(slot["by_year"].values(), key=lambda x: x["year"])
        ]
        accounts_ser = [
            {
                "account_id": a["account_id"],
                "account_display": a["account_display"],
                "gross_outflow": money_str(a["gross_outflow"]),
                "personal_net_spend": money_str(a["personal_net_spend"]),
                "tx_count": a["tx_count"],
            }
            for a in sorted(slot["by_account"].values(), key=lambda x: (-x["personal_net_spend"], x["account_id"]))
        ]
        countries_ser = [
            {
                "country": ct["country"],
                "gross_outflow": money_str(ct["gross_outflow"]),
                "personal_net_spend": money_str(ct["personal_net_spend"]),
                "tx_count": ct["tx_count"],
            }
            for ct in sorted(slot["by_country"].values(), key=lambda x: (-x["personal_net_spend"], x["country"]))
        ]

        excl_ccy = {
            k: {
                "amount": money_str(v["amount"]),
                "tx_count": v["tx_count"],
                "tx_ids": v["tx_ids"],
            }
            for k, v in sorted(excluded_summary.get(ccy, {}).items())
        }

        currencies_out[ccy] = {
            "currency": ccy,
            "data_kind": "actual",
            "totals": {
                "gross_outflow": money_str(slot["gross_outflow"]),
                "personal_net_spend": money_str(slot["personal_net_spend"]),
                "friend_shares_fronted": money_str(slot["friend_shares_fronted"]),
                "refunds_applied": money_str(slot["refunds_applied"]),
                "unlinked_refunds_deducted": money_str(slot["unlinked_refunds_deducted"]),
                "essential_net_spend": money_str(slot["essential_net_spend"]),
                "discretionary_net_spend": money_str(slot["discretionary_net_spend"]),
                "financial_charges_net_spend": money_str(slot["financial_charges_net_spend"]),
                "essential_share_pct": (
                    str(pct(slot["essential_net_spend"], cat_denom)) if cat_denom > D_ZERO else None
                ),
                "discretionary_share_pct": (
                    str(pct(slot["discretionary_net_spend"], cat_denom)) if cat_denom > D_ZERO else None
                ),
                "verified_income_total": money_str(slot["income_total"]),
                "spending_tx_count": slot["spending_tx_count"],
                "spending_item_count": slot["spending_item_count"],
            },
            "by_category": cats_ser,
            "by_product": prods_ser,
            "by_income_cycle": cycs_ser,
            "by_year": years_ser,
            "by_account": accounts_ser,
            "by_country": countries_ser,
            "trend": trend_summary,
            "non_expenditure_movements": excl_ccy,
        }

        charts_out[ccy] = {
            "category_breakdown": {
                "chart_type": "pie_and_bar",
                "title": f"Personal Spending by Category ({ccy})",
                "currency": ccy,
                "data_kind": "actual",
                "labels": [c["category"] for c in cats_ser],
                "personal_net_values": [c["personal_net_spend"] for c in cats_ser],
                "gross_outflow_values": [c["gross_outflow"] for c in cats_ser],
            },
            "income_cycle_comparison": {
                "chart_type": "bar",
                "title": f"Income-Cycle Spending Comparison ({ccy})",
                "currency": ccy,
                "data_kind": "actual",
                "labels": [c["income_cycle"] for c in cycs_ser],
                "personal_net_values": [c["personal_net_spend"] for c in cycs_ser],
                "gross_outflow_values": [c["gross_outflow"] for c in cycs_ser],
                "essential_values": [c["essential_net_spend"] for c in cycs_ser],
                "discretionary_values": [c["discretionary_net_spend"] for c in cycs_ser],
            },
        }

    return {
        "feature": "spending_analysis",
        "as_of_date": dataset.as_of_date.isoformat(),
        "data_kind": "actual",
        "currency_isolation": "strict_per_currency",
        "filters": {
            "income_cycle": income_cycle,
            "year": year,
            "start_date": start_date.isoformat() if start_date else None,
            "end_date": end_date.isoformat() if end_date else None,
            "account_id": account_id,
            "currency": currency.upper() if currency else None,
            "country": country,
            "include_historical": include_historical,
        },
        "historical_excluded_count": 0 if include_historical else len(dataset.historical_entries),
        "consolidated_transfers_total_count": len(seen_transfers),
        "consolidated_transfers": (
            list(seen_transfers.values())[:max_drilldown_refs]
            if max_drilldown_refs is not None
            else list(seen_transfers.values())
        ),
        "currencies": currencies_out,
        "charts": charts_out,
    }


def forecast_spending(
    dataset: IntelligenceDataset,
    *,
    subscription_report: Optional[Dict[str, Any]] = None,
    currency: Optional[str] = None,
    target_cycle: Optional[str] = None,
    forecast_days_override: Optional[int] = None,
) -> Dict[str, Any]:
    """Feature 2 — Explainable, deterministic Spending Forecasts separated by currency.

    Strictly separates `actual_to_date` from `predicted_remaining`, incorporates
    previous income cycles, recurring expenses, optional seasonal factors (only with
    adequate multi-year data), known future commitments, explicit uncertainty bounds,
    and historical forecast-vs-actual accuracy backtesting.
    """
    from .subscriptions import analyze_subscriptions

    entries = dataset.filter_entries(currency=currency, include_historical=False)
    subs_data = subscription_report or analyze_subscriptions(dataset, currency=currency)
    commitments = dataset.config.get("future_commitments") or []
    as_of = dataset.as_of_date

    # Group canonical spending transactions by currency
    by_ccy_entries: Dict[str, List[TxEntry]] = defaultdict(list)
    for e in entries:
        by_ccy_entries[e.tx.currency.upper()].append(e)

    forecasts_out: Dict[str, Any] = {}
    charts_out: Dict[str, Any] = {}

    for ccy in sorted(by_ccy_entries):
        ccy_entries = by_ccy_entries[ccy]
        cycles = infer_income_cycles(ccy_entries)
        if not cycles:
            forecasts_out[ccy] = {
                "currency": ccy,
                "status": "insufficient_data",
                "message": "No canonical income cycles found in this currency.",
            }
            continue

        # Build exact partition of recurring/subscription tx_ids so neither explicit nor inferred
        # recurring expenses are ever double-counted across variable_net_spend + recurring projections.
        ccy_subs = (subs_data.get("currencies") or {}).get(ccy, {}).get("subscriptions") or []
        recurring_tx_ids: set[str] = set()
        for sub in ccy_subs:
            if sub.get("personal_monthly_equivalent") is not None:
                recurring_tx_ids.update(str(tid) for tid in (sub.get("transaction_ids") or ()))

        def _is_recurring_entry(e: TxEntry) -> bool:
            return (
                e.tx.transaction_id in recurring_tx_ids
                or e.tx.transaction_type in ("subscription_individual", "subscription_shared")
                or e.tx.primary_category == "Subscriptions"
            )

        # Aggregate per-cycle personal net spend, variable spend (non-recurring), daily spend
        cycle_stats: List[Dict[str, Any]] = []
        month_totals: Dict[Tuple[int, int], Decimal] = defaultdict(lambda: D_ZERO)  # (year, month) -> spend
        by_cyc_entries: Dict[str, List[TxEntry]] = defaultdict(list)
        for e in ccy_entries:
            by_cyc_entries[e.tx.income_cycle.strip()].append(e)

        for c in cycles:
            cname = c["income_cycle"]
            c_entries = by_cyc_entries.get(cname, [])
            tot_net = D_ZERO
            sub_net = D_ZERO
            var_net = D_ZERO
            daily_map: Dict[date, Decimal] = defaultdict(lambda: D_ZERO)
            for e in c_entries:
                eff = dataset.spending_effect(e)
                if eff.movement_class != "spending":
                    continue
                net = eff.personal_net_spend
                tot_net = q2(tot_net + net)
                daily_map[e.tx.local_date] = q2(daily_map[e.tx.local_date] + net)
                month_totals[(e.tx.local_date.year, e.tx.local_date.month)] = q2(
                    month_totals[(e.tx.local_date.year, e.tx.local_date.month)] + net
                )
                if _is_recurring_entry(e):
                    sub_net = q2(sub_net + net)
                else:
                    var_net = q2(var_net + net)

            obs_days = c["observed_days"]
            daily_var = safe_div(var_net, Decimal(obs_days), scale="0.0001") or D_ZERO
            daily_tot = safe_div(tot_net, Decimal(obs_days), scale="0.0001") or D_ZERO
            cycle_stats.append(
                {
                    **c,
                    "total_net_spend": tot_net,
                    "subscription_net_spend": sub_net,
                    "variable_net_spend": var_net,
                    "daily_variable_rate": daily_var,
                    "daily_total_rate": daily_tot,
                    "daily_map": daily_map,
                }
            )

        # Pick active/target cycle (defaults to latest cycle)
        active = cycle_stats[-1]
        if target_cycle:
            matched = [c for c in cycle_stats if c["income_cycle"].lower() == target_cycle.strip().lower()]
            if matched:
                active = matched[0]

        completed_prior = [c for c in cycle_stats if c["is_complete"] and c["income_cycle"] != active["income_cycle"]]

        # Estimate full cycle length
        if forecast_days_override is not None and forecast_days_override > 0:
            est_cycle_days = int(forecast_days_override)
            duration_source = "caller_override"
        elif completed_prior:
            med_days = median_decimal([Decimal(c["observed_days"]) for c in completed_prior])
            est_cycle_days = max(1, int(med_days.quantize(Decimal("1"), rounding=ROUND_HALF_UP))) if med_days else 30
            duration_source = f"median_of_{len(completed_prior)}_completed_cycles"
        else:
            est_cycle_days = max(30, active["observed_days"])
            duration_source = "default_30d_no_completed_prior_cycle"

        cycle_start: date = active["start_date"]
        raw_projected_end: date = cycle_start + timedelta(days=est_cycle_days - 1)
        projected_end: date = max(raw_projected_end, active["last_date"])
        if not active["is_complete"]:
            projected_end = max(projected_end, as_of)
        effective_as_of: date = min(max(as_of, active["last_date"]), projected_end)
        elapsed_days = max(1, (effective_as_of - cycle_start).days + 1)
        remaining_days = max(0, (projected_end - effective_as_of).days)

        # Actual spending through effective_as_of (strictly ACTUAL)
        actual_to_date = D_ZERO
        for d_key, amt in active["daily_map"].items():
            if cycle_start <= d_key <= effective_as_of:
                actual_to_date = q2(actual_to_date + amt)

        # Seasonal factor: ONLY apply if >= 2 distinct years exist for target month
        target_month = effective_as_of.month
        same_month_vals = [v for (yr, mo), v in month_totals.items() if mo == target_month and v > D_ZERO]
        all_month_vals = [v for v in month_totals.values() if v > D_ZERO]
        seasonal_factor = Decimal("1.0000")
        seasonal_info: Dict[str, Any] = {
            "applied": False,
            "factor": "1.0000",
            "reason": "Insufficient multi-year observations for target calendar month (requires >= 2 years).",
        }
        if len(same_month_vals) >= 2 and len(all_month_vals) >= 6:
            sm_med = median_decimal(same_month_vals)
            all_med = median_decimal(all_month_vals)
            if sm_med and all_med and all_med > D_ZERO:
                raw_ratio = (sm_med / all_med).quantize(Decimal("0.0001"), rounding=ROUND_HALF_UP)
                # Clamp conservatively to [0.70, 1.40] so outliers never destabilize forecasts
                seasonal_factor = min(Decimal("1.4000"), max(Decimal("0.7000"), raw_ratio))
                seasonal_info = {
                    "applied": True,
                    "factor": str(seasonal_factor),
                    "observations_in_month": len(same_month_vals),
                    "reason": f"Empirical median ratio across {len(same_month_vals)} years for month {target_month:02d}.",
                }

        # Robust daily variable spending rate & uncertainty spread
        uncertainty_notes: List[str] = []
        if completed_prior:
            var_rates = [c["daily_variable_rate"] for c in completed_prior]
            base_daily_var = median_decimal(var_rates) or D_ZERO
            if len(var_rates) >= 3:
                q1_rate = percentile_decimal(var_rates, Decimal("25")) or base_daily_var
                q3_rate = percentile_decimal(var_rates, Decimal("75")) or base_daily_var
                low_daily_var = min(base_daily_var, q1_rate)
                high_daily_var = max(base_daily_var, q3_rate)
                uncertainty_source = f"empirical_IQR_of_{len(var_rates)}_completed_cycles"
            else:
                low_daily_var = (base_daily_var * Decimal("0.85")).quantize(Decimal("0.0001"), rounding=ROUND_HALF_UP)
                high_daily_var = (base_daily_var * Decimal("1.15")).quantize(Decimal("0.0001"), rounding=ROUND_HALF_UP)
                uncertainty_source = "symmetric_15pct_band_limited_history"
                uncertainty_notes.append(
                    f"Only {len(completed_prior)} completed prior cycle(s); using +/-15% uncertainty band."
                )
            confidence = "high" if len(completed_prior) >= 4 else ("medium" if len(completed_prior) >= 2 else "low")
        else:
            # No completed prior cycles: use current cycle observed variable rate with wide uncertainty
            obs_var_to_date = D_ZERO
            for e in by_cyc_entries.get(active["income_cycle"], []):
                if e.tx.local_date > effective_as_of:
                    continue
                eff = dataset.spending_effect(e)
                if eff.movement_class == "spending" and not _is_recurring_entry(e):
                    obs_var_to_date = q2(obs_var_to_date + eff.personal_net_spend)
            base_daily_var = safe_div(obs_var_to_date, Decimal(elapsed_days), scale="0.0001") or D_ZERO
            low_daily_var = (base_daily_var * Decimal("0.75")).quantize(Decimal("0.0001"), rounding=ROUND_HALF_UP)
            high_daily_var = (base_daily_var * Decimal("1.25")).quantize(Decimal("0.0001"), rounding=ROUND_HALF_UP)
            uncertainty_source = "current_cycle_run_rate_plus_minus_25pct"
            confidence = "low"
            uncertainty_notes.append(
                "No completed prior income cycles in this currency; forecast uses current-cycle run-rate with +/-25% uncertainty."
            )

        adj_base_daily = (base_daily_var * seasonal_factor).quantize(Decimal("0.0001"), rounding=ROUND_HALF_UP)
        adj_low_daily = (low_daily_var * seasonal_factor).quantize(Decimal("0.0001"), rounding=ROUND_HALF_UP)
        adj_high_daily = (high_daily_var * seasonal_factor).quantize(Decimal("0.0001"), rounding=ROUND_HALF_UP)

        # Upcoming recurring subscription charges within (effective_as_of, projected_end]
        # Skip lapsed (`missing_expected_renewal`) subscriptions so phantom renewals are never projected.
        upcoming_recurring: List[Dict[str, Any]] = []
        recurring_by_date: Dict[date, Decimal] = defaultdict(lambda: D_ZERO)
        active_monthly_subs_eq = D_ZERO
        for sub in ccy_subs:
            if sub.get("status") == "missing_expected_renewal":
                continue
            if sub.get("personal_monthly_equivalent") is not None:
                active_monthly_subs_eq = q2(active_monthly_subs_eq + q2(sub["personal_monthly_equivalent"]))
            nxt_str = sub.get("expected_next_renewal_date")
            if not nxt_str:
                continue
            nxt_d = date.fromisoformat(nxt_str)
            # Project all expected occurrences inside the remaining window
            cadence_days = sub.get("cadence_days")
            personal_amt = q2(sub.get("personal_net_cost_per_cycle") or sub.get("latest_amount") or D_ZERO)
            if personal_amt <= D_ZERO:
                continue
            cur_d = nxt_d
            guard = 0
            while cur_d <= projected_end and guard < 12:
                if cur_d > effective_as_of:
                    recurring_by_date[cur_d] = q2(recurring_by_date[cur_d] + personal_amt)
                    upcoming_recurring.append(
                        {
                            "service": sub["service"],
                            "expected_date": cur_d.isoformat(),
                            "amount": money_str(personal_amt),
                            "cadence": sub.get("cadence"),
                        }
                    )
                if not cadence_days or int(cadence_days) <= 0:
                    break
                cur_d = cur_d + timedelta(days=int(cadence_days))
                guard += 1

        # Known future commitments from owner config falling inside (effective_as_of, projected_end]
        upcoming_commitments: List[Dict[str, Any]] = []
        commitments_by_date: Dict[date, Decimal] = defaultdict(lambda: D_ZERO)
        for cm in commitments:
            if str(cm.get("currency") or "").upper() != ccy:
                continue
            exp_s = cm.get("expected_date")
            if not exp_s:
                continue
            try:
                exp_d = date.fromisoformat(str(exp_s))
                amt = q2(cm["amount"])
            except Exception:
                continue
            if effective_as_of < exp_d <= projected_end and amt > D_ZERO:
                commitments_by_date[exp_d] = q2(commitments_by_date[exp_d] + amt)
                upcoming_commitments.append(
                    {
                        "name": str(cm.get("name") or "Commitment"),
                        "expected_date": exp_d.isoformat(),
                        "amount": money_str(amt),
                        "category": cm.get("category"),
                    }
                )

        # Build cumulative daily curve strictly separating ACTUAL vs FORECAST
        daily_series: List[Dict[str, Any]] = []
        cum_actual = D_ZERO
        for day_idx in range(elapsed_days):
            d = cycle_start + timedelta(days=day_idx)
            cum_actual = q2(cum_actual + active["daily_map"].get(d, D_ZERO))
            daily_series.append(
                {
                    "date": d.isoformat(),
                    "day_of_cycle": day_idx + 1,
                    "data_kind": "actual",
                    "actual_cumulative": money_str(cum_actual),
                    "forecast_expected_cumulative": None,
                    "forecast_lower_cumulative": None,
                    "forecast_upper_cumulative": None,
                }
            )

        cum_exp = cum_actual
        cum_low = cum_actual
        cum_high = cum_actual
        pred_recurring_total = D_ZERO
        pred_commitments_total = D_ZERO
        for rem_idx in range(1, remaining_days + 1):
            d = effective_as_of + timedelta(days=rem_idx)
            rec_amt = recurring_by_date.get(d, D_ZERO)
            cm_amt = commitments_by_date.get(d, D_ZERO)
            pred_recurring_total = q2(pred_recurring_total + rec_amt)
            pred_commitments_total = q2(pred_commitments_total + cm_amt)
            cum_exp = q2(cum_exp + adj_base_daily + rec_amt + cm_amt)
            cum_low = q2(cum_low + adj_low_daily + rec_amt + cm_amt)
            cum_high = q2(cum_high + adj_high_daily + rec_amt + cm_amt)
            daily_series.append(
                {
                    "date": d.isoformat(),
                    "day_of_cycle": elapsed_days + rem_idx,
                    "data_kind": "forecast",
                    "actual_cumulative": None,
                    "forecast_expected_cumulative": money_str(cum_exp),
                    "forecast_lower_cumulative": money_str(cum_low),
                    "forecast_upper_cumulative": money_str(cum_high),
                }
            )

        predicted_remaining_expected = q2(cum_exp - actual_to_date)
        predicted_remaining_low = q2(cum_low - actual_to_date)
        predicted_remaining_high = q2(cum_high - actual_to_date)

        # Next full income cycle forecast (for planning & financial forecasting reuse)
        cycle_subs_est = q2(active_monthly_subs_eq * Decimal(est_cycle_days) / Decimal("30"))
        next_cycle_expected = q2(adj_base_daily * Decimal(est_cycle_days) + cycle_subs_est)
        next_cycle_low = q2(adj_low_daily * Decimal(est_cycle_days) + cycle_subs_est)
        next_cycle_high = q2(adj_high_daily * Decimal(est_cycle_days) + cycle_subs_est)

        # Historical forecast-vs-actual backtest on completed cycles
        backtest: List[Dict[str, Any]] = []
        abs_errors: List[Decimal] = []
        pct_errors: List[Decimal] = []
        for idx in range(1, len(completed_prior)):
            prior_vals = [c["total_net_spend"] for c in completed_prior[:idx]]
            pred_v = q2(median_decimal(prior_vals) or D_ZERO)
            act_v = completed_prior[idx]["total_net_spend"]
            err = q2(act_v - pred_v)
            abs_err = abs(err)
            abs_errors.append(abs_err)
            ape = pct(abs_err, act_v) if act_v > D_ZERO else None
            if ape is not None:
                pct_errors.append(ape)
            backtest.append(
                {
                    "income_cycle": completed_prior[idx]["income_cycle"],
                    "forecast_amount": money_str(pred_v),
                    "actual_amount": money_str(act_v),
                    "error": money_str(err),
                    "abs_error_pct": str(ape) if ape is not None else None,
                }
            )

        mae = q2(sum(abs_errors, D_ZERO) / Decimal(len(abs_errors))) if abs_errors else None
        mape = q2(sum(pct_errors, D_ZERO) / Decimal(len(pct_errors))) if pct_errors else None

        forecasts_out[ccy] = {
            "currency": ccy,
            "status": "ok",
            "target_cycle": active["income_cycle"],
            "cycle_start_date": cycle_start.isoformat(),
            "as_of_date": effective_as_of.isoformat(),
            "projected_cycle_end_date": projected_end.isoformat(),
            "estimated_cycle_days": est_cycle_days,
            "duration_source": duration_source,
            "elapsed_days": elapsed_days,
            "remaining_days": remaining_days,
            "actual_to_date": money_str(actual_to_date),
            "predicted_remaining": {
                "data_kind": "forecast",
                "expected": money_str(predicted_remaining_expected),
                "lower_bound": money_str(predicted_remaining_low),
                "upper_bound": money_str(predicted_remaining_high),
                "recurring_subscriptions_included": money_str(pred_recurring_total),
                "known_commitments_included": money_str(pred_commitments_total),
            },
            "forecast_cycle_total": {
                "data_kind": "actual_plus_forecast",
                "expected": money_str(cum_exp),
                "lower_bound": money_str(cum_low),
                "upper_bound": money_str(cum_high),
            },
            "next_full_cycle_forecast": {
                "data_kind": "forecast",
                "estimated_days": est_cycle_days,
                "expected": money_str(next_cycle_expected),
                "lower_bound": money_str(next_cycle_low),
                "upper_bound": money_str(next_cycle_high),
                "daily_variable_rate_expected": str(adj_base_daily),
                "daily_variable_rate_lower": str(adj_low_daily),
                "daily_variable_rate_upper": str(adj_high_daily),
            },
            "seasonal_adjustment": seasonal_info,
            "uncertainty": {
                "confidence": confidence,
                "method": uncertainty_source,
                "completed_cycles_used": len(completed_prior),
                "notes": uncertainty_notes,
            },
            "upcoming_recurring_expenses": upcoming_recurring,
            "upcoming_known_commitments": upcoming_commitments,
            "historical_accuracy": {
                "cycles_evaluated": len(backtest),
                "mae": money_str(mae) if mae is not None else None,
                "mape_pct": str(mape) if mape is not None else None,
                "comparisons": backtest,
            },
            "cumulative_daily_series": daily_series,
        }

        charts_out[ccy] = {
            "cumulative_actual_vs_forecast": {
                "chart_type": "line",
                "title": f"Cumulative Actual vs Forecast Spending — {active['income_cycle']} ({ccy})",
                "currency": ccy,
                "dates": [pt["date"] for pt in daily_series],
                "actual_series": [pt["actual_cumulative"] for pt in daily_series],
                "forecast_expected_series": [pt["forecast_expected_cumulative"] for pt in daily_series],
                "forecast_lower_series": [pt["forecast_lower_cumulative"] for pt in daily_series],
                "forecast_upper_series": [pt["forecast_upper_cumulative"] for pt in daily_series],
            }
        }

    return {
        "feature": "spending_forecasts",
        "as_of_date": dataset.as_of_date.isoformat(),
        "method": "robust_median_daily_variable_plus_recurring_and_commitments",
        "currencies": forecasts_out,
        "charts": charts_out,
    }
