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
from .fava_primitives import (
    ONE_DAY,
    DatedSpendingEvent,
    SimpleCounterInventory,
    Tree,
    compute_cumulative_linechart,
    compute_interval_totals,
    dateranges,
    get_interval,
    join_category_path,
)


def _allocate_item_amounts(total_amt: Decimal, weights: Sequence[Decimal]) -> List[Decimal]:
    if not weights:
        return []
    if total_amt == D_ZERO:
        return [D_ZERO for _ in weights]
    if len(weights) == 1:
        return [total_amt]
    pos_weights = [w if w > D_ZERO else D_ZERO for w in weights]
    w_sum = sum(pos_weights, D_ZERO)
    if w_sum == total_amt:
        return pos_weights
    if w_sum == D_ZERO:
        pos_weights = [Decimal("1") for _ in weights]
    return allocate_proportional(total_amt, pos_weights)


def _resolve_spending_interval_ranges(
    dated_events: Sequence[DatedSpendingEvent],
    *,
    interval_obj,
    as_of_date: date,
    year: Optional[int],
    start_date: Optional[date],
    end_date: Optional[date],
):
    """Compute Fava-style half-open `DateRange` intervals for spending interval totals."""
    if not dated_events:
        return []
    has_explicit_window = year is not None or start_date is not None or end_date is not None
    if has_explicit_window:
        eff_start = start_date
        eff_end = min(end_date, as_of_date) if end_date is not None else dated_events[-1].date
        if year is not None:
            yr_start = date(year, 1, 1)
            yr_end = min(date(year, 12, 31), as_of_date)
            eff_start = max(eff_start, yr_start) if eff_start is not None else yr_start
            eff_end = min(eff_end, yr_end) if end_date is not None else yr_end
        if eff_start is None:
            eff_start = dated_events[0].date
        eff_end = max(eff_end, dated_events[-1].date)
        if eff_start > eff_end:
            return []
        end_excl = eff_end + ONE_DAY if eff_end < date.max else date.max
        if eff_start >= end_excl:
            return []
        return dateranges(eff_start, end_excl, interval_obj, complete=False)

    begin_d = dated_events[0].date
    last_d = dated_events[-1].date
    end_excl = last_d + ONE_DAY if last_d < date.max else date.max
    if begin_d >= end_excl:
        return []
    return dateranges(begin_d, end_excl, interval_obj, complete=True)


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
    interval: str = "month",
    max_intervals: Optional[int] = 100,
) -> Dict[str, Any]:
    """Comprehensive Feature 1 Spending Analysis strictly isolated by currency.

    Breaks down personal net spending vs gross cash outflow across:
    hierarchical categories & subcategories (Fava `Tree` / `hierarchy()`),
    individual products, owner-confirmed income cycles, calendar intervals
    (Fava `interval_totals()`), calendar years, accounts, countries, currencies,
    essential vs discretionary, cumulative spending curve (Fava `linechart()`),
    and cycle-over-cycle trends.

    Separately reports excluded non-expenditure movements (transfers including
    both legs of paired foreign-currency exchanges, loans, deposits,
    reimbursements, advances, income, refunds, gifts received) and historical
    records. Strictly enforces `dataset.as_of_date`.
    """
    interval_obj = get_interval(interval)
    if interval_obj is None:
        raise ValueError(
            f"Unsupported interval {interval!r}. Expected one of: day, week, month, quarter, year."
        )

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

    # Currency-separated accumulators (Fava SimpleCounterInventory + Tree for hierarchical categories)
    by_ccy: Dict[str, Dict[str, Any]] = {}
    seen_transfers: Dict[str, Dict[str, Any]] = {}
    seen_transfer_ccys: set[Tuple[str, str]] = set()
    excluded_summary: Dict[str, Dict[str, Dict[str, Any]]] = defaultdict(dict)
    leaf_net_inventories: Dict[str, SimpleCounterInventory] = defaultdict(SimpleCounterInventory)
    leaf_gross_inventories: Dict[str, SimpleCounterInventory] = defaultdict(SimpleCounterInventory)
    dated_events: List[DatedSpendingEvent] = []

    def _ensure_ccy(ccy: str) -> Dict[str, Any]:
        slot = by_ccy.get(ccy)
        if slot is None:
            slot = {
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
            by_ccy[ccy] = slot
        return slot

    def _add_excluded(ccy: str, bucket: str, amount: Decimal, tx_id: str) -> None:
        b = excluded_summary[ccy].get(bucket)
        if b is None:
            b = {"amount": D_ZERO, "tx_count": 0, "tx_ids": []}
            excluded_summary[ccy][bucket] = b
        b["amount"] += amount
        b["tx_count"] += 1
        if max_drilldown_refs is None or len(b["tx_ids"]) < max_drilldown_refs:
            b["tx_ids"].append(tx_id)

    def _get_cycle_rec(slot: Dict[str, Any], cyc_key: str, tx_date: date) -> Dict[str, Any]:
        rec = slot["by_income_cycle"].get(cyc_key)
        if rec is None:
            rec = {
                "income_cycle": cyc_key,
                "first_date": tx_date,
                "last_date": tx_date,
                "gross_outflow": D_ZERO,
                "personal_net_spend": D_ZERO,
                "essential_net_spend": D_ZERO,
                "discretionary_net_spend": D_ZERO,
                "financial_charges_net_spend": D_ZERO,
                "tx_count": 0,
            }
            slot["by_income_cycle"][cyc_key] = rec
        else:
            if tx_date < rec["first_date"]:
                rec["first_date"] = tx_date
            if tx_date > rec["last_date"]:
                rec["last_date"] = tx_date
        return rec

    def _get_year_rec(slot: Dict[str, Any], yr: int) -> Dict[str, Any]:
        yr_key = str(yr)
        rec = slot["by_year"].get(yr_key)
        if rec is None:
            rec = {"year": yr, "gross_outflow": D_ZERO, "personal_net_spend": D_ZERO, "tx_count": 0}
            slot["by_year"][yr_key] = rec
        return rec

    def _get_account_rec(slot: Dict[str, Any], acc_id: str, acc_disp: str) -> Dict[str, Any]:
        rec = slot["by_account"].get(acc_id)
        if rec is None:
            rec = {
                "account_id": acc_id,
                "account_display": acc_disp,
                "gross_outflow": D_ZERO,
                "personal_net_spend": D_ZERO,
                "tx_count": 0,
            }
            slot["by_account"][acc_id] = rec
        return rec

    def _get_country_rec(slot: Dict[str, Any], ctry_key: str) -> Dict[str, Any]:
        rec = slot["by_country"].get(ctry_key)
        if rec is None:
            rec = {"country": ctry_key, "gross_outflow": D_ZERO, "personal_net_spend": D_ZERO, "tx_count": 0}
            slot["by_country"][ctry_key] = rec
        return rec

    unlinked_refund_ids = {e.tx.transaction_id for e in dataset.unlinked_refunds}

    for entry in entries:
        tx = entry.tx
        ccy = tx.currency.upper()
        slot = _ensure_ccy(ccy)
        eff = dataset.spending_effect(entry)

        if eff.movement_class == "transfer":
            # Consolidate both legs under one shared transaction_id without double-counting,
            # while recording each distinct currency leg in its own currency's excluded summary.
            tr_rec = seen_transfers.get(tx.transaction_id)
            if tr_rec is None:
                tr_rec = {
                    "transaction_id": tx.transaction_id,
                    "transaction_type": tx.transaction_type,
                    "local_date": tx.local_date.isoformat(),
                    "legs": [],
                }
                seen_transfers[tx.transaction_id] = tr_rec
            tr_ccy_key = (tx.transaction_id, ccy)
            if tr_ccy_key not in seen_transfer_ccys:
                seen_transfer_ccys.add(tr_ccy_key)
                _add_excluded(ccy, "internal_transfers", eff.non_expenditure_amount, tx.transaction_id)
            tr_rec["legs"].append(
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
            slot["income_total"] += eff.non_expenditure_amount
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
                slot["unlinked_refunds_deducted"] += eff.refunded_amount
                slot["personal_net_spend"] -= eff.refunded_amount
                # Keep cycle / year / account / country / interval / cumulative views reconciled
                cyc_r = _get_cycle_rec(slot, tx.income_cycle.strip() or "Unspecified Cycle", tx.local_date)
                cyc_r["personal_net_spend"] -= eff.refunded_amount
                _get_year_rec(slot, tx.local_date.year)["personal_net_spend"] -= eff.refunded_amount
                _get_account_rec(slot, tx.account_id, tx.account_display_name)["personal_net_spend"] -= eff.refunded_amount
                _get_country_rec(slot, tx.country.strip() or "Unknown")["personal_net_spend"] -= eff.refunded_amount
                dated_events.append(
                    DatedSpendingEvent(
                        date=tx.local_date,
                        currency=ccy,
                        personal_net=-eff.refunded_amount,
                        gross_outflow=D_ZERO,
                        category_totals=(),
                    )
                )
            continue

        # Genuine spending transaction (gross cash outflow and/or net personal consumption)
        slot["gross_outflow"] += eff.gross_outflow
        slot["personal_net_spend"] += eff.personal_net_spend
        slot["friend_shares_fronted"] += eff.friend_share
        slot["refunds_applied"] += eff.refunded_amount
        slot["spending_tx_count"] += 1

        # Cycle / Year / Account / Country totals (exact transaction-level, zero double-count)
        cyc_rec = _get_cycle_rec(slot, tx.income_cycle.strip() or "Unspecified Cycle", tx.local_date)
        cyc_rec["gross_outflow"] += eff.gross_outflow
        cyc_rec["personal_net_spend"] += eff.personal_net_spend
        cyc_rec["tx_count"] += 1

        yr_rec = _get_year_rec(slot, tx.local_date.year)
        yr_rec["gross_outflow"] += eff.gross_outflow
        yr_rec["personal_net_spend"] += eff.personal_net_spend
        yr_rec["tx_count"] += 1

        acc_rec = _get_account_rec(slot, tx.account_id, tx.account_display_name)
        acc_rec["gross_outflow"] += eff.gross_outflow
        acc_rec["personal_net_spend"] += eff.personal_net_spend
        acc_rec["tx_count"] += 1

        ctry_rec = _get_country_rec(slot, tx.country.strip() or "Unknown")
        ctry_rec["gross_outflow"] += eff.gross_outflow
        ctry_rec["personal_net_spend"] += eff.personal_net_spend
        ctry_rec["tx_count"] += 1

        # Unified item-line allocation (eliminates duplicate item vs fallback branches;
        # guarantees sum(categories) == tx.personal_net_spend to 0.01)
        items = tx.items
        if items:
            gross_weights = [q2(it.final_price) for it in items]
            net_weights = personal_item_weights(tx)
            net_allocs = _allocate_item_amounts(eff.personal_net_spend, net_weights)
            gross_allocs = _allocate_item_amounts(eff.gross_outflow, gross_weights)
            line_specs = [
                (
                    (it.category or tx.primary_category or "Uncategorized").strip(),
                    (it.subcategory or tx.primary_subcategory or "Uncategorized").strip(),
                    it_net,
                    it_gross,
                    it,
                )
                for it, it_net, it_gross in zip(items, net_allocs, gross_allocs)
            ]
        else:
            line_specs = [
                (
                    (tx.primary_category or "Uncategorized").strip(),
                    (tx.primary_subcategory or "Uncategorized").strip(),
                    eff.personal_net_spend,
                    eff.gross_outflow,
                    None,
                )
            ]

        seen_cats_in_tx: set[str] = set()
        tx_cat_totals: Dict[str, List[Decimal]] = {}
        ref_cache: Optional[Dict[str, Any]] = None

        for cat, sub, it_net, it_gross, it in line_specs:
            if it is not None:
                slot["spending_item_count"] += 1
            is_fc = cat == "Financial Charges" or tx.transaction_type == "financial_charge"
            is_ess = (cat in essential_cats) and not is_fc

            if is_fc:
                slot["financial_charges_net_spend"] += it_net
                cyc_rec["financial_charges_net_spend"] += it_net
            elif is_ess:
                slot["essential_net_spend"] += it_net
                cyc_rec["essential_net_spend"] += it_net
            else:
                slot["discretionary_net_spend"] += it_net
                cyc_rec["discretionary_net_spend"] += it_net

            # Feed Fava hierarchical leaf inventories (exact parent-child rollup via Tree)
            leaf_path = join_category_path(cat, sub)
            if it_net != D_ZERO:
                leaf_net_inventories[leaf_path].add(ccy, it_net)
            if it_gross != D_ZERO:
                leaf_gross_inventories[leaf_path].add(ccy, it_gross)
            if it_net != D_ZERO or it_gross != D_ZERO:
                ct_pair = tx_cat_totals.get(cat)
                if ct_pair is None:
                    tx_cat_totals[cat] = [it_net, it_gross]
                else:
                    ct_pair[0] += it_net
                    ct_pair[1] += it_gross

            cat_rec = slot["by_category"].get(cat)
            if cat_rec is None:
                cat_rec = {
                    "category": cat,
                    "classification": "financial_charge" if is_fc else ("essential" if is_ess else "discretionary"),
                    "item_count": 0,
                    "tx_count": 0,
                    "subcategories": {},
                    "transactions": [],
                }
                slot["by_category"][cat] = cat_rec
            if it is not None:
                cat_rec["item_count"] += 1
            if cat not in seen_cats_in_tx:
                cat_rec["tx_count"] += 1
                if max_drilldown_refs is None or len(cat_rec["transactions"]) < max_drilldown_refs:
                    if ref_cache is None:
                        ref_cache = entry.source_ref()
                    cat_rec["transactions"].append(ref_cache)
                seen_cats_in_tx.add(cat)

            sub_count = cat_rec["subcategories"].get(sub)
            if sub_count is None:
                cat_rec["subcategories"][sub] = 1 if it is not None else 0
            elif it is not None:
                cat_rec["subcategories"][sub] = sub_count + 1

            if it is not None:
                prod_key = it.product_key or normalize_key(it.description) or "unnamed_item"
                prod_rec = slot["by_product"].get(prod_key)
                if prod_rec is None:
                    prod_rec = {
                        "product_key": prod_key,
                        "display_name": it.description,
                        "category": cat,
                        "subcategory": sub,
                        "unit_count": 1,
                        "gross_outflow": it_gross,
                        "personal_net_spend": it_net,
                        "min_unit_paid": it_net,
                        "max_unit_paid": it_net,
                        "transaction_ids": [tx.transaction_id] if (max_drilldown_refs is None or max_drilldown_refs > 0) else [],
                    }
                    slot["by_product"][prod_key] = prod_rec
                else:
                    prod_rec["unit_count"] += 1
                    prod_rec["gross_outflow"] += it_gross
                    prod_rec["personal_net_spend"] += it_net
                    if it_net < prod_rec["min_unit_paid"]:
                        prod_rec["min_unit_paid"] = it_net
                    if it_net > prod_rec["max_unit_paid"]:
                        prod_rec["max_unit_paid"] = it_net
                    if (max_drilldown_refs is None or len(prod_rec["transaction_ids"]) < max_drilldown_refs) and (
                        not prod_rec["transaction_ids"] or prod_rec["transaction_ids"][-1] != tx.transaction_id
                    ):
                        prod_rec["transaction_ids"].append(tx.transaction_id)

        dated_events.append(
            DatedSpendingEvent(
                date=tx.local_date,
                currency=ccy,
                personal_net=eff.personal_net_spend,
                gross_outflow=eff.gross_outflow,
                category_totals=tuple((k, pair[0], pair[1]) for k, pair in tx_cat_totals.items()),
            )
        )

    # Build Fava hierarchical category trees (guarantees exact parent == sum(children) per currency)
    net_tree = Tree(leaf_net_inventories)
    gross_tree = Tree(leaf_gross_inventories)

    # Compute Fava interval_totals() and linechart() cumulative series once across all currencies
    interval_ranges = _resolve_spending_interval_ranges(
        dated_events,
        interval_obj=interval_obj,
        as_of_date=dataset.as_of_date,
        year=year,
        start_date=start_date,
        end_date=end_date,
    )
    interval_totals_all, intervals_total_count, intervals_truncated = compute_interval_totals(
        dated_events,
        interval_ranges,
        max_intervals=max_intervals,
    )
    cumulative_points_all = compute_cumulative_linechart(dated_events)

    # Annotate consolidated transfers with cross-currency metadata without double-counting
    for tr_rec in seen_transfers.values():
        tr_rec["is_cross_currency"] = len({leg["currency"] for leg in tr_rec["legs"]}) > 1

    # Finalize serialized currency reports + Fava hierarchies + intervals + cumulative charts
    currencies_out: Dict[str, Any] = {}
    charts_out: Dict[str, Any] = {}

    for ccy in sorted(by_ccy):
        slot = by_ccy[ccy]
        cat_denom = q2(
            slot["essential_net_spend"] + slot["discretionary_net_spend"] + slot["financial_charges_net_spend"]
        )

        # Derive exact hierarchical category & subcategory totals directly from Fava Tree
        cat_rows_raw: List[Tuple[Decimal, str, Dict[str, Any], Decimal]] = []
        for cat_name, cat_meta in slot["by_category"].items():
            cat_path = join_category_path(cat_name)
            cat_net = q2(net_tree.get(cat_path).balance_children.get(ccy, D_ZERO))
            cat_gross = q2(gross_tree.get(cat_path).balance_children.get(ccy, D_ZERO))
            cat_rows_raw.append((cat_net, cat_name, cat_meta, cat_gross))
        cat_rows_raw.sort(key=lambda item: (-item[0], item[1]))

        cats_ser: List[Dict[str, Any]] = []
        for cat_net, cat_name, cat_meta, cat_gross in cat_rows_raw:
            sub_rows_raw: List[Tuple[Decimal, str, int, Decimal]] = []
            for sub_name, sub_item_count in cat_meta["subcategories"].items():
                sub_path = join_category_path(cat_name, sub_name)
                sub_net = q2(net_tree.get(sub_path).balance_children.get(ccy, D_ZERO))
                sub_gross = q2(gross_tree.get(sub_path).balance_children.get(ccy, D_ZERO))
                sub_rows_raw.append((sub_net, sub_name, sub_item_count, sub_gross))
            sub_rows_raw.sort(key=lambda item: (-item[0], item[1]))

            cats_ser.append(
                {
                    "category": cat_name,
                    "classification": cat_meta["classification"],
                    "gross_outflow": money_str(cat_gross),
                    "personal_net_spend": money_str(cat_net),
                    "share_pct": str(pct(cat_net, cat_denom)) if cat_denom > D_ZERO else None,
                    "item_count": cat_meta["item_count"],
                    "tx_count": cat_meta["tx_count"],
                    "subcategories": [
                        {
                            "subcategory": sub_name,
                            "gross_outflow": money_str(sub_gross),
                            "personal_net_spend": money_str(sub_net),
                            "share_of_category_pct": (
                                str(pct(sub_net, cat_net)) if cat_net > D_ZERO else None
                            ),
                            "item_count": sub_item_count,
                        }
                        for sub_net, sub_name, sub_item_count, sub_gross in sub_rows_raw
                    ],
                    "transactions": cat_meta["transactions"],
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

        # Income cycles chronological with cycle-over-cycle spending trends (retained domain logic)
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

        # Fava-adapted hierarchy(), interval_totals(), and linechart() views for this currency
        ccy_hierarchy = net_tree.hierarchy("", currency=ccy).to_dict()

        ccy_intervals: List[Dict[str, Any]] = []
        for row in interval_totals_all:
            iv_net = row.personal_net.get(ccy, D_ZERO)
            iv_gross = row.gross_outflow.get(ccy, D_ZERO)
            iv_cats = {
                cat_k: money_str(cat_inv[ccy])
                for cat_k, cat_inv in sorted(row.category_net_totals.items())
                if ccy in cat_inv
            }
            ccy_intervals.append(
                {
                    "label": row.date_range.label(interval_obj),
                    "begin": row.date_range.begin.isoformat(),
                    "end_inclusive": row.date_range.end_inclusive.isoformat(),
                    "personal_net_spend": money_str(iv_net),
                    "gross_outflow": money_str(iv_gross),
                    "by_category": iv_cats,
                }
            )

        cum_dates: List[str] = []
        cum_net_vals: List[str] = []
        cum_gross_vals: List[str] = []
        prev_cum_net: Optional[Decimal] = None
        prev_cum_gross: Optional[Decimal] = None
        for pt in cumulative_points_all:
            has_net = ccy in pt.personal_net
            has_gross = ccy in pt.gross_outflow
            if not has_net and not has_gross:
                continue
            cur_net = pt.personal_net.get(ccy, D_ZERO)
            cur_gross = pt.gross_outflow.get(ccy, D_ZERO)
            if prev_cum_net is None or cur_net != prev_cum_net or cur_gross != prev_cum_gross:
                cum_dates.append(pt.date.isoformat())
                cum_net_vals.append(money_str(cur_net))
                cum_gross_vals.append(money_str(cur_gross))
                prev_cum_net = cur_net
                prev_cum_gross = cur_gross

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
            "category_hierarchy": ccy_hierarchy,
            "by_product": prods_ser,
            "by_income_cycle": cycs_ser,
            "by_interval": ccy_intervals,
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
            "category_hierarchy": {
                "chart_type": "hierarchy",
                "title": f"Hierarchical Spending Breakdown ({ccy})",
                "currency": ccy,
                "data_kind": "actual",
                "root": ccy_hierarchy,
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
            "interval_totals": {
                "chart_type": "bar",
                "title": f"Interval Spending Totals ({interval_obj.key}, {ccy})",
                "currency": ccy,
                "data_kind": "actual",
                "interval": interval_obj.key,
                "intervals_total_count": intervals_total_count,
                "intervals_truncated": intervals_truncated,
                "labels": [iv["label"] for iv in ccy_intervals],
                "dates": [iv["end_inclusive"] for iv in ccy_intervals],
                "personal_net_values": [iv["personal_net_spend"] for iv in ccy_intervals],
                "gross_outflow_values": [iv["gross_outflow"] for iv in ccy_intervals],
                "by_category_values": [iv["by_category"] for iv in ccy_intervals],
            },
            "cumulative_spending": {
                "chart_type": "line",
                "title": f"Cumulative Actual Spending ({ccy})",
                "currency": ccy,
                "data_kind": "actual",
                "dates": cum_dates,
                "personal_net_cumulative": cum_net_vals,
                "gross_outflow_cumulative": cum_gross_vals,
            },
        }

    return {
        "feature": "spending_analysis",
        "as_of_date": dataset.as_of_date.isoformat(),
        "data_kind": "actual",
        "currency_isolation": "strict_per_currency",
        "interval": interval_obj.key,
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
        "future_excluded_count": dataset.future_excluded_count,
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
