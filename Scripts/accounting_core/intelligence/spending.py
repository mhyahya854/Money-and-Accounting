"""Feature 1 (Spending Analysis) and Feature 2 (Spending Forecasts).

Reads strictly from canonical `IntelligenceDataset` records using exact `Decimal`.
Never counts item rows and transaction totals twice, never blends distinct currencies,
and separates actual expenditure from predicted expenditure.
"""

from __future__ import annotations

from bisect import bisect_right
import calendar
from collections import defaultdict
from datetime import date, timedelta
from decimal import Decimal, ROUND_HALF_UP
from typing import Any, Dict, List, Optional, Sequence, Tuple

from ..constants import TRANSFER_TRANSACTION_TYPES
from ..money import allocate_proportional, money_str
from .actual_forecast_primitives import (
    DEFAULT_POSTED_LOOKBACK_DAYS,
    MAX_SCHEDULE_OCCURRENCES,
    ForecastDateContext,
    ForecastScheduleOccurrence,
    PostedScheduleTransaction,
    RecurConfig,
    ScheduleSpec,
    build_forecast_date_context,
    build_future_schedule_occurrences,
    get_schedule_dates,
    index_posted_schedule_transactions,
    index_schedule_occurrences,
    is_schedule_occurrence_posted,
    parse_recur_config_dict,
)
from .dataset import (
    D_ZERO,
    INCOME_TRANSACTION_TYPES,
    LOAN_TRANSACTION_TYPES,
    REFUND_TRANSACTION_TYPES,
    IntelligenceDataset,
    TxEntry,
    classify_tx_spending,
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
    slice_entry_dates,
)


def _allocate_item_amounts(
    total_amt: Decimal, weights: Sequence[Decimal], *, currency: Optional[str] = None
) -> List[Decimal]:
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
    return allocate_proportional(total_amt, pos_weights, currency=currency)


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
                "excess_refunds_disclosed": D_ZERO,
                "fx_refund_difference_total": D_ZERO,
                "unlinked_refunds_deducted": D_ZERO,
                "essential_net_spend": D_ZERO,
                "discretionary_net_spend": D_ZERO,
                "financial_charges_net_spend": D_ZERO,
                "spending_tx_count": 0,
                "spending_item_count": 0,
                "income_total": D_ZERO,
                "cashback_rewards_total": D_ZERO,
                "cash_discrepancies_total": D_ZERO,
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

        if eff.movement_class == "transfer" or (
            tx.transaction_type in TRANSFER_TRANSACTION_TYPES and eff.non_expenditure_amount > D_ZERO
        ):
            # Consolidate multi-leg & 2-leg transfer principal under one shared transaction_id
            # without double-counting, while recording each distinct currency leg in its own
            # currency's excluded summary. If this leg ALSO carries an evidenced FX fee
            # (`eff.movement_class == "spending"`), fall through below to count ONLY the fee!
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
            if tx.event_leg_count is not None and tx.event_leg_role == "source":
                seen_transfer_ccys.add(tr_ccy_key)
                _add_excluded(ccy, "internal_transfers", eff.non_expenditure_amount, tx.transaction_id)
            elif tr_ccy_key not in seen_transfer_ccys:
                seen_transfer_ccys.add(tr_ccy_key)
                _add_excluded(ccy, "internal_transfers", eff.non_expenditure_amount, tx.transaction_id)
            tr_rec["legs"].append(
                {
                    "account_id": tx.account_id,
                    "account_display": tx.account_display_name,
                    "currency": ccy,
                    "flow": tx.flow_direction,
                    "amount": money_str(eff.non_expenditure_amount, currency=ccy),
                }
            )
            if eff.movement_class == "transfer":
                continue

        if eff.movement_class == "in_transit":
            _add_excluded(ccy, "in_transit_transfers", eff.non_expenditure_amount, tx.transaction_id)
            continue
        if eff.movement_class == "income" or (
            tx.transaction_type in INCOME_TRANSACTION_TYPES and eff.movement_class == "spending"
        ):
            # Scenario 082: Exclude Shared Payments / reimbursement items bundled into a salary bank credit!
            reimb_part = q2(
                sum(
                    (
                        q2(it.final_price)
                        for it in tx.items
                        if (it.category or "").strip() == "Shared Payments"
                        or (it.component_type or "").strip().lower() == "reimbursement"
                    ),
                    D_ZERO,
                )
            )
            inc_amt = max(D_ZERO, q2(eff.non_expenditure_amount - reimb_part))
            slot["income_total"] += inc_amt
            _add_excluded(ccy, "income", inc_amt, tx.transaction_id)
            if reimb_part > D_ZERO:
                _add_excluded(ccy, "reimbursements_and_advances", reimb_part, tx.transaction_id)
            if eff.movement_class == "income":
                continue
        if eff.movement_class == "income_reversal":
            slot["income_total"] = q2(slot["income_total"] - eff.non_expenditure_amount)
            _add_excluded(ccy, "income_reversals", eff.non_expenditure_amount, tx.transaction_id)
            continue
        if eff.movement_class == "cashback_reward":
            slot["cashback_rewards_total"] = q2(slot["cashback_rewards_total"] + eff.non_expenditure_amount)
            _add_excluded(ccy, "cashback_rewards", eff.non_expenditure_amount, tx.transaction_id)
            continue
        if eff.movement_class == "cash_reconciliation":
            signed_disc = eff.non_expenditure_amount if tx.flow_direction == "incoming" else -eff.non_expenditure_amount
            slot["cash_discrepancies_total"] = q2(slot["cash_discrepancies_total"] + signed_disc)
            _add_excluded(ccy, "cash_reconciliation", eff.non_expenditure_amount, tx.transaction_id)
            continue
        if eff.movement_class in ("opening_obligation", "obligation_adjustment"):
            _add_excluded(ccy, eff.movement_class, eff.non_expenditure_amount, tx.transaction_id)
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
        if eff.movement_class == "pending_refund":
            _add_excluded(ccy, "pending_refunds", eff.non_expenditure_amount, tx.transaction_id)
            continue
        if eff.movement_class == "reversal":
            _add_excluded(ccy, "payment_reversals", eff.non_expenditure_amount, tx.transaction_id)
            continue
        if eff.movement_class == "refund":
            _add_excluded(ccy, "refunds_received", eff.refunded_amount, tx.transaction_id)
            if eff.fx_difference_amount is not None:
                slot["fx_refund_difference_total"] += eff.fx_difference_amount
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
        if tx.transaction_type in LOAN_TRANSACTION_TYPES and eff.non_expenditure_amount > D_ZERO:
            _add_excluded(ccy, "loan_principal", eff.non_expenditure_amount, tx.transaction_id)
        elif (
            tx.transaction_type not in TRANSFER_TRANSACTION_TYPES
            and tx.transaction_type not in INCOME_TRANSACTION_TYPES
            and eff.non_expenditure_amount > D_ZERO
        ):
            _add_excluded(ccy, "refundable_deposits", eff.non_expenditure_amount, tx.transaction_id)
        slot["gross_outflow"] += eff.gross_outflow
        slot["personal_net_spend"] += eff.personal_net_spend
        slot["friend_shares_fronted"] += eff.friend_share
        slot["refunds_applied"] += eff.refunded_amount
        slot["excess_refunds_disclosed"] += eff.excess_refund_amount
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
            net_weights = personal_item_weights(
                tx,
                refunds_by_original_tx=dataset.refunds_by_original_tx,
                as_of_date=dataset.as_of_date,
            )
            gross_weights = (
                net_weights
                if tx.transaction_type in TRANSFER_TRANSACTION_TYPES
                else [q2(it.final_price, currency=ccy) for it in items]
            )
            net_allocs = _allocate_item_amounts(eff.personal_net_spend, net_weights, currency=ccy)
            gross_allocs = _allocate_item_amounts(eff.gross_outflow, gross_weights, currency=ccy)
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
            # Skip zero-net pass-through transfer principal or bundled refundable deposit paid items
            if tx.transaction_type in TRANSFER_TRANSACTION_TYPES and cat == "Transfers" and it_net == D_ZERO:
                continue
            if cat == "Refundable Deposits" and sub == "Deposit Paid" and it_net == D_ZERO:
                continue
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
            slot["essential_net_spend"] + slot["discretionary_net_spend"] + slot["financial_charges_net_spend"],
            currency=ccy,
        )

        # Derive exact hierarchical category & subcategory totals directly from Fava Tree
        cat_rows_raw: List[Tuple[Decimal, str, Dict[str, Any], Decimal]] = []
        for cat_name, cat_meta in slot["by_category"].items():
            cat_path = join_category_path(cat_name)
            cat_net = q2(net_tree.get(cat_path).balance_children.get(ccy, D_ZERO), currency=ccy)
            cat_gross = q2(gross_tree.get(cat_path).balance_children.get(ccy, D_ZERO), currency=ccy)
            cat_rows_raw.append((cat_net, cat_name, cat_meta, cat_gross))
        cat_rows_raw.sort(key=lambda item: (-item[0], item[1]))

        cats_ser: List[Dict[str, Any]] = []
        for cat_net, cat_name, cat_meta, cat_gross in cat_rows_raw:
            sub_rows_raw: List[Tuple[Decimal, str, int, Decimal]] = []
            for sub_name, sub_item_count in cat_meta["subcategories"].items():
                sub_path = join_category_path(cat_name, sub_name)
                sub_net = q2(net_tree.get(sub_path).balance_children.get(ccy, D_ZERO), currency=ccy)
                sub_gross = q2(gross_tree.get(sub_path).balance_children.get(ccy, D_ZERO), currency=ccy)
                sub_rows_raw.append((sub_net, sub_name, sub_item_count, sub_gross))
            sub_rows_raw.sort(key=lambda item: (-item[0], item[1]))

            cats_ser.append(
                {
                    "category": cat_name,
                    "classification": cat_meta["classification"],
                    "gross_outflow": money_str(cat_gross, currency=ccy),
                    "personal_net_spend": money_str(cat_net, currency=ccy),
                    "share_pct": str(pct(cat_net, cat_denom)) if cat_denom > D_ZERO else None,
                    "item_count": cat_meta["item_count"],
                    "tx_count": cat_meta["tx_count"],
                    "subcategories": [
                        {
                            "subcategory": sub_name,
                            "gross_outflow": money_str(sub_gross, currency=ccy),
                            "personal_net_spend": money_str(sub_net, currency=ccy),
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
                "gross_outflow": money_str(p["gross_outflow"], currency=ccy),
                "personal_net_spend": money_str(p["personal_net_spend"], currency=ccy),
                "avg_unit_paid": money_str(q2(p["personal_net_spend"] / Decimal(p["unit_count"]), currency=ccy), currency=ccy),
                "min_unit_paid": money_str(p["min_unit_paid"], currency=ccy),
                "max_unit_paid": money_str(p["max_unit_paid"], currency=ccy),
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
            delta = q2(c["personal_net_spend"] - prev_net, currency=ccy) if prev_net is not None else None
            delta_pct = pct(delta, prev_net) if (delta is not None and prev_net and prev_net > D_ZERO) else None
            cycs_ser.append(
                {
                    "income_cycle": c["income_cycle"],
                    "first_date": c["first_date"].isoformat(),
                    "last_date": c["last_date"].isoformat(),
                    "gross_outflow": money_str(c["gross_outflow"], currency=ccy),
                    "personal_net_spend": money_str(c["personal_net_spend"], currency=ccy),
                    "essential_net_spend": money_str(c["essential_net_spend"], currency=ccy),
                    "discretionary_net_spend": money_str(c["discretionary_net_spend"], currency=ccy),
                    "financial_charges_net_spend": money_str(c["financial_charges_net_spend"], currency=ccy),
                    "tx_count": c["tx_count"],
                    "change_vs_previous_cycle": money_str(delta, currency=ccy) if delta is not None else None,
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
            diff_v = q2(last_v - first_v, currency=ccy)
            chg_pct = pct(diff_v, first_v) if first_v > D_ZERO else None
            direction = "increasing" if diff_v > D_ZERO else ("decreasing" if diff_v < D_ZERO else "flat")
            trend_summary = {
                "direction": direction,
                "cycles_compared": len(cycs_sorted),
                "first_cycle": cycs_sorted[0]["income_cycle"],
                "latest_cycle": cycs_sorted[-1]["income_cycle"],
                "net_change": money_str(diff_v, currency=ccy),
                "net_change_pct": str(chg_pct) if chg_pct is not None else None,
            }

        years_ser = [
            {
                "year": y["year"],
                "gross_outflow": money_str(y["gross_outflow"], currency=ccy),
                "personal_net_spend": money_str(y["personal_net_spend"], currency=ccy),
                "tx_count": y["tx_count"],
            }
            for y in sorted(slot["by_year"].values(), key=lambda x: x["year"])
        ]
        accounts_ser = [
            {
                "account_id": a["account_id"],
                "account_display": a["account_display"],
                "gross_outflow": money_str(a["gross_outflow"], currency=ccy),
                "personal_net_spend": money_str(a["personal_net_spend"], currency=ccy),
                "tx_count": a["tx_count"],
            }
            for a in sorted(slot["by_account"].values(), key=lambda x: (-x["personal_net_spend"], x["account_id"]))
        ]
        countries_ser = [
            {
                "country": ct["country"],
                "gross_outflow": money_str(ct["gross_outflow"], currency=ccy),
                "personal_net_spend": money_str(ct["personal_net_spend"], currency=ccy),
                "tx_count": ct["tx_count"],
            }
            for ct in sorted(slot["by_country"].values(), key=lambda x: (-x["personal_net_spend"], x["country"]))
        ]

        excl_ccy = {
            k: {
                "amount": money_str(v["amount"], currency=ccy),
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
                cat_k: money_str(cat_inv[ccy], currency=ccy)
                for cat_k, cat_inv in sorted(row.category_net_totals.items())
                if ccy in cat_inv
            }
            ccy_intervals.append(
                {
                    "label": row.date_range.label(interval_obj),
                    "begin": row.date_range.begin.isoformat(),
                    "end_inclusive": row.date_range.end_inclusive.isoformat(),
                    "personal_net_spend": money_str(iv_net, currency=ccy),
                    "gross_outflow": money_str(iv_gross, currency=ccy),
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
                cum_net_vals.append(money_str(cur_net, currency=ccy))
                cum_gross_vals.append(money_str(cur_gross, currency=ccy))
                prev_cum_net = cur_net
                prev_cum_gross = cur_gross

        currencies_out[ccy] = {
            "currency": ccy,
            "data_kind": "actual",
            "totals": {
                "gross_outflow": money_str(slot["gross_outflow"], currency=ccy),
                "personal_net_spend": money_str(slot["personal_net_spend"], currency=ccy),
                "friend_shares_fronted": money_str(slot["friend_shares_fronted"], currency=ccy),
                "refunds_applied": money_str(slot["refunds_applied"], currency=ccy),
                **(
                    {"excess_refunds_disclosed": money_str(slot["excess_refunds_disclosed"], currency=ccy)}
                    if slot["excess_refunds_disclosed"] > D_ZERO
                    else {}
                ),
                **(
                    {"fx_refund_difference_total": money_str(slot["fx_refund_difference_total"], currency=ccy)}
                    if slot["fx_refund_difference_total"] != D_ZERO
                    else {}
                ),
                "unlinked_refunds_deducted": money_str(slot["unlinked_refunds_deducted"], currency=ccy),
                "essential_net_spend": money_str(slot["essential_net_spend"], currency=ccy),
                "discretionary_net_spend": money_str(slot["discretionary_net_spend"], currency=ccy),
                "financial_charges_net_spend": money_str(slot["financial_charges_net_spend"], currency=ccy),
                "essential_share_pct": (
                    str(pct(slot["essential_net_spend"], cat_denom)) if cat_denom > D_ZERO else None
                ),
                "discretionary_share_pct": (
                    str(pct(slot["discretionary_net_spend"], cat_denom)) if cat_denom > D_ZERO else None
                ),
                "verified_income_total": money_str(slot["income_total"], currency=ccy),
                **(
                    {"cashback_rewards_total": money_str(slot["cashback_rewards_total"], currency=ccy)}
                    if slot["cashback_rewards_total"] != D_ZERO
                    else {}
                ),
                **(
                    {"cash_discrepancies_total": money_str(slot["cash_discrepancies_total"], currency=ccy)}
                    if slot["cash_discrepancies_total"] != D_ZERO
                    else {}
                ),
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


MAX_FORECAST_HORIZON_DAYS = 3_660  # ~10 years; prevents runaway forecast workloads on extreme overrides
_CADENCE_MONTH_STEPS: Dict[str, Tuple[str, int]] = {
    "monthly": ("monthly", 1),
    "quarterly": ("monthly", 3),
    "semiannual": ("monthly", 6),
    "annual": ("yearly", 1),
}
_COMPLETED_COMMITMENT_STATUSES = frozenset({"paid", "completed", "cancelled", "canceled", "settled", "received", "ended", "inactive", "stopped", "paused"})


def _is_schedule_completed_as_of(item: Dict[str, Any], effective_as_of: date) -> bool:
    done_d = _parse_optional_iso_date(
        item.get("paid_date")
        or item.get("received_date")
        or item.get("completed_on")
        or item.get("settled_on")
        or item.get("ended_on")
        or item.get("cancelled_on")
        or item.get("canceled_on")
    )
    if done_d is not None:
        return done_d <= effective_as_of
    # Scenario 074: Suppress forecasts while inside an explicit pause window; resume after pause end
    raw_pauses = item.get("pause_periods")
    if isinstance(raw_pauses, (list, tuple)):
        for pp in raw_pauses:
            if not isinstance(pp, dict):
                continue
            p_start = _parse_optional_iso_date(pp.get("start") or pp.get("start_date") or pp.get("paused_on"))
            p_end = _parse_optional_iso_date(pp.get("end") or pp.get("end_date") or pp.get("resumed_on"))
            if p_start is not None and p_start <= effective_as_of and (p_end is None or effective_as_of <= p_end):
                return True
    if item.get("completed") is True or str(item.get("status") or "").strip().lower() in _COMPLETED_COMMITMENT_STATUSES:
        rec = item.get("recurrence") if isinstance(item.get("recurrence"), dict) else item
        if str(rec.get("end_mode") or "").strip().lower() == "on_date":
            rec_end = _parse_optional_iso_date(rec.get("end_date"))
            if rec_end is not None:
                return rec_end <= effective_as_of
        return True
    return False


def _parse_optional_money(value: Any) -> Optional[Decimal]:
    """Parse an optional monetary amount, preserving genuine zero while treating None/blank as missing."""
    if value is None:
        return None
    if isinstance(value, str) and not value.strip():
        return None
    return q2(value)


def _resolve_personal_amount(item: Dict[str, Any]) -> Optional[Decimal]:
    """Resolve owner's personal share from a config schedule/commitment, preserving genuine zero."""
    raw_personal = _parse_optional_money(item.get("personal_amount"))
    if raw_personal is not None:
        return raw_personal
    raw_gross = _parse_optional_money(item.get("amount"))
    if raw_gross is None:
        return None
    reimb = _parse_optional_money(item.get("reimbursable_amount") or item.get("friend_share")) or D_ZERO
    return max(D_ZERO, q2(raw_gross - reimb))


def _serialize_schedule_occurrence(occ: ForecastScheduleOccurrence) -> Dict[str, Any]:
    return {
        "schedule_id": occ.schedule_id,
        "service": occ.schedule_name,
        "expected_date": occ.occurrence_date.isoformat(),
        "amount": money_str(occ.amount),
        "cadence": occ.cadence,
        "rule_kind": occ.rule_kind,
        "source": occ.source,
    }


def _parse_optional_iso_date(value: Any) -> Optional[date]:
    if value is None:
        return None
    if isinstance(value, date):
        return value
    raw = str(value).strip()
    if not raw:
        return None
    try:
        return date.fromisoformat(raw)
    except ValueError:
        return None


def _slice_dataset_as_of(dataset: IntelligenceDataset, cutoff: date) -> IntelligenceDataset:
    """Create a fast read-only point-in-time view of `dataset` restricted strictly to `<= cutoff`."""
    if cutoff >= dataset.as_of_date:
        return dataset
    end_excl = cutoff + ONE_DAY if cutoff < date.max else None
    canon = list(slice_entry_dates(dataset.canonical_entries, None, end_excl))
    hist = list(slice_entry_dates(dataset.historical_entries, None, end_excl))
    canon_ids = {e.tx.transaction_id for e in canon}
    refunds_by_orig: Dict[str, List[TxEntry]] = {}
    unlinked_refunds: List[TxEntry] = []
    for e in canon:
        if e.tx.transaction_type in REFUND_TRANSACTION_TYPES:
            linked = [rid for rid in e.tx.related_transaction_ids if rid in canon_ids and rid != e.tx.transaction_id]
            if linked:
                refunds_by_orig.setdefault(linked[0], []).append(e)
            else:
                unlinked_refunds.append(e)
    sliced_balances = dataset.balances_as_of(cutoff)
    return IntelligenceDataset(
        project_root=dataset.project_root,
        as_of_date=cutoff,
        accounts=dataset.accounts,
        accounts_by_id=dataset.accounts_by_id,
        canonical_entries=canon,
        historical_entries=hist,
        account_balances=sliced_balances,
        refunds_by_original_tx=refunds_by_orig,
        unlinked_refunds=unlinked_refunds,
        config=dataset.config,
        travel_timeline=dataset.travel_timeline,
        scan_errors=dataset.scan_errors,
        future_excluded_count=dataset.future_excluded_count + (len(dataset.canonical_entries) - len(canon)),
        canonical_snapshot_date=dataset.canonical_snapshot_date or dataset.as_of_date,
        canonical_start_date=dataset.canonical_start_date,
    )


def _compute_seasonal_factor(
    month_totals: Dict[Tuple[int, int], Decimal],
    target_month: int,
) -> Tuple[Decimal, Dict[str, Any]]:
    """Compute conservative multi-year seasonal multiplier strictly from observed `month_totals`."""
    same_month_vals = [v for (_yr, mo), v in month_totals.items() if mo == target_month and v > D_ZERO]
    all_month_vals = [v for v in month_totals.values() if v > D_ZERO]
    if len(same_month_vals) >= 2 and len(all_month_vals) >= 6:
        sm_med = median_decimal(same_month_vals)
        all_med = median_decimal(all_month_vals)
        if sm_med and all_med and all_med > D_ZERO:
            raw_ratio = (sm_med / all_med).quantize(Decimal("0.0001"), rounding=ROUND_HALF_UP)
            factor = min(Decimal("1.4000"), max(Decimal("0.7000"), raw_ratio))
            return factor, {
                "applied": True,
                "factor": str(factor),
                "observations_in_month": len(same_month_vals),
                "reason": f"Empirical median ratio across {len(same_month_vals)} years for month {target_month:02d}.",
            }
    return Decimal("1.0000"), {
        "applied": False,
        "factor": "1.0000",
        "reason": "Insufficient multi-year observations for target calendar month (requires >= 2 years).",
    }


def _detect_confirmed_calendar_anchor(dates: Sequence[date], cadence: str) -> Optional[Tuple[str, int, int]]:
    """Verify whether observed charge dates genuinely follow a consistent calendar anchor day.

    Returns `(frequency, interval, anchor_day)` ONLY when all observed dates match the
    exact calendar month/year step and day-of-month clamping (`min(anchor_day, last_dom)`).
    Returns `None` for uncertain/drifting inferred cadences so calendar rules are never invented.
    """
    spec = _CADENCE_MONTH_STEPS.get(cadence)
    if spec is None or len(dates) < 2:
        return None
    freq, interval = spec
    expected_month_step = 12 if freq == "yearly" else interval

    for idx in range(1, len(dates)):
        m_diff = (dates[idx].year - dates[idx - 1].year) * 12 + (dates[idx].month - dates[idx - 1].month)
        if m_diff <= 0 or m_diff % expected_month_step != 0:
            return None

    candidate_anchor = max(d.day for d in dates)
    for d in dates:
        last_dom = calendar.monthrange(d.year, d.month)[1]
        if d.day != min(candidate_anchor, last_dom):
            return None
    return freq, interval, candidate_anchor


def _build_cadence_recur_config(
    cadence: str,
    charge_dates: Sequence[date],
    *,
    cadence_days: Optional[int] = None,
    observed_intervals: Sequence[int] = (),
    fallback_anchor: Optional[date] = None,
) -> Tuple[Optional[RecurConfig], str]:
    """Resolve `(RecurConfig, rule_kind)` for a recurring series without inventing calendar rules.

    Shared by both live forecast projection and out-of-sample backtesting so both paths
    execute identical recurrence logic.
    """
    last_d = charge_dates[-1] if charge_dates else None
    anchor_start = last_d or fallback_anchor
    if cadence == "weekly":
        return (RecurConfig("weekly", start=anchor_start, interval=1), "confirmed_calendar_rule") if anchor_start else (None, "unverified")
    if cadence == "biweekly":
        return (RecurConfig("weekly", start=anchor_start, interval=2), "confirmed_calendar_rule") if anchor_start else (None, "unverified")
    if cadence == "daily":
        return (RecurConfig("daily", start=anchor_start, interval=1), "confirmed_calendar_rule") if anchor_start else (None, "unverified")
    if cadence in _CADENCE_MONTH_STEPS:
        confirmed = _detect_confirmed_calendar_anchor(charge_dates, cadence)
        if confirmed is not None:
            freq, iv, anchor_day = confirmed
            return RecurConfig(freq, start=charge_dates[0], interval=iv, day_of_month=anchor_day), "confirmed_calendar_rule"
        obs_ivs = [int(x) for x in observed_intervals if int(x) > 0]
        if obs_ivs:
            med_iv = median_decimal([Decimal(x) for x in obs_ivs])
            step_days = max(1, int(med_iv.quantize(Decimal("1"), rounding=ROUND_HALF_UP))) if med_iv else 0
        else:
            step_days = int(cadence_days or 0)
        start_for_iv = fallback_anchor or last_d
        if step_days > 0 and start_for_iv is not None:
            return RecurConfig("daily", start=start_for_iv, interval=step_days), "inferred_interval_days"
        return None, "unverified"
    step_days = int(cadence_days or 0)
    start_for_iv = fallback_anchor or last_d
    if step_days > 0 and start_for_iv is not None:
        return RecurConfig("daily", start=start_for_iv, interval=step_days), "inferred_interval_days"
    return None, "unverified"


def _variable_rate_scenarios(rates: Sequence[Decimal]) -> Tuple[Decimal, Decimal, Decimal]:
    """Compute `(base, lower_scenario, higher_scenario)` daily variable spending rates."""
    base = median_decimal(rates) or D_ZERO
    if len(rates) >= 3:
        q1 = percentile_decimal(rates, Decimal("25")) or base
        q3 = percentile_decimal(rates, Decimal("75")) or base
        return base, min(base, q1), max(base, q3)
    return (
        base,
        (base * Decimal("0.85")).quantize(Decimal("0.0001"), rounding=ROUND_HALF_UP),
        (base * Decimal("1.15")).quantize(Decimal("0.0001"), rounding=ROUND_HALF_UP),
    )


def _resolve_global_income_cycles(dataset: IntelligenceDataset) -> List[Dict[str, Any]]:
    """Build verified chronological income cycles across all accounts with optional config boundaries."""
    base_cycles = infer_income_cycles(dataset.canonical_entries)
    if not base_cycles:
        return []

    cfg_by_name: Dict[str, Dict[str, Any]] = {}
    for item in dataset.config.get("income_cycles") or []:
        if isinstance(item, dict) and str(item.get("income_cycle") or "").strip():
            conf_d = _parse_optional_iso_date(item.get("confirmed_on") or item.get("added_date"))
            if conf_d is not None and conf_d > dataset.as_of_date:
                continue
            cfg_by_name[str(item["income_cycle"]).strip().lower()] = item

    any_regular_after_first = any(c["has_regular_allowance"] for c in base_cycles[1:])
    enriched: List[Dict[str, Any]] = []
    for idx, c in enumerate(base_cycles):
        rec = dict(c)
        cfg = cfg_by_name.get(c["income_cycle"].strip().lower())
        cfg_start = _parse_optional_iso_date(cfg.get("start_date")) if cfg else None
        cfg_end = _parse_optional_iso_date(cfg.get("end_date")) if cfg else None
        if cfg_start is not None:
            rec["start_date"] = min(cfg_start, rec["first_date"])
        rec["confirmed_config_end_date"] = cfg_end
        if cfg_end is not None and not rec["is_complete"] and cfg_end <= dataset.as_of_date:
            if cfg and cfg.get("is_complete") is True:
                rec["is_complete"] = True
                rec["end_date"] = max(rec["last_date"], cfg_end)
                rec["observed_days"] = max(1, (rec["end_date"] - rec["start_date"]).days + 1)
        if cfg and "is_partial" in cfg:
            is_incomplete_first = bool(cfg["is_partial"])
        else:
            is_incomplete_first = (
                idx == 0
                and len(base_cycles) > 1
                and not rec["has_regular_allowance"]
                and any_regular_after_first
            )
        rec["is_incomplete_first_cycle"] = is_incomplete_first
        enriched.append(rec)
    return enriched


def _build_recurring_schedules_for_currency(
    ccy: str,
    ccy_subs: Sequence[Dict[str, Any]],
    tx_by_id: Dict[str, TxEntry],
    configured_schedules: Sequence[Dict[str, Any]],
    effective_as_of: date,
) -> Tuple[List[ScheduleSpec], Dict[str, List[PostedScheduleTransaction]], Dict[str, int], set[str]]:
    """Convert point-in-time subscriptions and optional configured schedules into `ScheduleSpec`s.

    Returns `(schedules, posted_by_schedule_id, rule_counts, extra_recurring_tx_ids)`.
    Preserves genuine zero personal costs without falling back to gross amounts, distinguishes
    confirmed calendar rules from interval-inferred cadences, and builds Actual Budget style
    posted-transaction indices by stable schedule identity.
    """
    schedules: List[ScheduleSpec] = []
    posted_txs: List[PostedScheduleTransaction] = []
    extra_recurring_tx_ids: set[str] = set()
    configured_service_keys: set[str] = set()
    rule_counts = {
        "confirmed_calendar_schedules": 0,
        "inferred_interval_schedules": 0,
        "unverified_cadence_subscriptions": 0,
    }

    # 1. Owner-configured explicit recurring schedules (take precedence over inferred series for same service_key)
    for idx, cfg in enumerate(configured_schedules):
        if not isinstance(cfg, dict) or str(cfg.get("currency") or "").strip().upper() != ccy:
            continue
        if _is_schedule_completed_as_of(cfg, effective_as_of):
            continue
        added_d = _parse_optional_iso_date(cfg.get("confirmed_on") or cfg.get("added_date"))
        if added_d is not None and added_d > effective_as_of:
            continue

        # Scenario 075: Support effective-dated schedule_rule_history
        eff_rec_src = cfg.get("recurrence") or cfg
        eff_cad_override = cfg.get("cadence")
        raw_srh = cfg.get("schedule_rule_history")
        if isinstance(raw_srh, (list, tuple)):
            best_sr_d: Optional[date] = None
            for sr in raw_srh:
                if not isinstance(sr, dict):
                    continue
                sd = _parse_optional_iso_date(sr.get("effective_date"))
                if sd is not None and sd <= effective_as_of and (best_sr_d is None or sd >= best_sr_d):
                    best_sr_d = sd
                    eff_rec_src = sr.get("recurrence") or sr
                    if sr.get("cadence"):
                        eff_cad_override = sr.get("cadence")
        recur, recur_cadence = parse_recur_config_dict(eff_rec_src)
        if recur is None:
            continue

        try:
            # Scenario 074 / 080: Apply effective-dated price_history as of effective_as_of
            eff_price_cfg = cfg
            raw_ph = cfg.get("price_history")
            if isinstance(raw_ph, (list, tuple)):
                best_ph_d: Optional[date] = None
                for ph in raw_ph:
                    if not isinstance(ph, dict):
                        continue
                    pd_v = _parse_optional_iso_date(ph.get("effective_date"))
                    if pd_v is not None and pd_v <= effective_as_of and (best_ph_d is None or pd_v >= best_ph_d):
                        best_ph_d = pd_v
                        eff_price_cfg = ph
            amt = _resolve_personal_amount(eff_price_cfg)
            if amt is None:
                amt = _resolve_personal_amount(cfg)
            if amt is None:
                continue
        except Exception:
            continue

        try:
            raw_lb = cfg.get("lookback_days", DEFAULT_POSTED_LOOKBACK_DAYS)
            lb_days = max(0, min(30, int(raw_lb))) if raw_lb is not None else DEFAULT_POSTED_LOOKBACK_DAYS
        except (TypeError, ValueError):
            lb_days = DEFAULT_POSTED_LOOKBACK_DAYS

        sid = str(cfg.get("schedule_id") or f"cfg:{ccy}:{idx + 1}").strip()
        skey = normalize_key(cfg.get("service_key")) if cfg.get("service_key") else None
        if skey:
            configured_service_keys.add(skey)
        for tid in cfg.get("posted_transaction_ids") or cfg.get("transaction_ids") or ():
            tid_s = str(tid)
            ent = tx_by_id.get(tid_s)
            if ent is not None:
                extra_recurring_tx_ids.add(tid_s)
                posted_txs.append(
                    PostedScheduleTransaction(
                        schedule_id=sid,
                        tx_date=ent.tx.local_date,
                        transaction_id=tid_s,
                        amount=q2(ent.tx.verified_total),
                    )
                )

        if amt > D_ZERO:
            schedules.append(
                ScheduleSpec(
                    schedule_id=sid,
                    name=str(cfg.get("name") or cfg.get("service") or sid),
                    currency=ccy,
                    amount=amt,
                    date_rule=recur,
                    cadence=str(eff_cad_override or recur_cadence or recur.frequency),
                    exact_date=bool(cfg.get("exact_date", False)),
                    lookback_days=lb_days,
                    service_key=skey,
                    rule_kind="confirmed_calendar_rule",
                    category=cfg.get("category"),
                    source="configured_schedule",
                )
            )
            rule_counts["confirmed_calendar_schedules"] += 1

    # 2. Canonical detected subscriptions & projectable recurring expenses as of `effective_as_of`
    for sub in ccy_subs:
        skey = str(sub.get("service_key") or normalize_key(sub.get("service")) or "").strip()
        if skey and skey in configured_service_keys:
            continue
        sub_status = str(sub.get("status") or "").strip().lower()
        if sub_status in (
            "missing_expected_renewal",
            "cancelled_confirmed",
            "ended_confirmed",
            "cancelled_active_until_term_end",
            "paused",
        ):
            continue
        if sub_status in ("insufficient_evidence", "cadence_unverified"):
            rule_counts["unverified_cadence_subscriptions"] += 1
            continue
        if sub.get("project_in_forecast") is False:
            continue

        cadence = str(sub.get("cadence") or "unknown").strip().lower()
        if cadence in ("unknown", "irregular"):
            rule_counts["unverified_cadence_subscriptions"] += 1
            continue

        # Preserve genuine 0.00 personal cost; fall back to latest_amount ONLY when personal cost is genuinely missing
        try:
            raw_personal = _parse_optional_money(sub.get("personal_net_cost_per_cycle"))
            if raw_personal is not None:
                personal_amt = raw_personal
            else:
                raw_latest = _parse_optional_money(sub.get("latest_amount"))
                personal_amt = raw_latest if raw_latest is not None else D_ZERO
        except Exception:
            continue

        sid = f"sub:{ccy}:{skey or normalize_key(sub.get('service')) or 'unnamed'}"
        charge_dates: List[date] = []
        for tid in sub.get("transaction_ids") or ():
            ent = tx_by_id.get(str(tid))
            if ent is not None and ent.tx.local_date <= effective_as_of:
                charge_dates.append(ent.tx.local_date)
                posted_txs.append(
                    PostedScheduleTransaction(
                        schedule_id=sid,
                        tx_date=ent.tx.local_date,
                        transaction_id=ent.tx.transaction_id,
                        amount=personal_amt,
                    )
                )
        charge_dates.sort()
        last_d = charge_dates[-1] if charge_dates else _parse_optional_iso_date(sub.get("last_charge_date"))
        nxt_d = _parse_optional_iso_date(sub.get("expected_next_renewal_date"))

        if personal_amt <= D_ZERO:
            continue

        cad_days_val = int(sub["cadence_days"]) if sub.get("cadence_days") else None
        date_rule: Optional[RecurConfig] = None
        rule_kind = "unverified"
        if isinstance(sub.get("recurrence_rule"), dict):
            parsed_rule, _ = parse_recur_config_dict(sub["recurrence_rule"])
            if parsed_rule is not None:
                date_rule = parsed_rule
                rule_kind = "confirmed_calendar_rule"
        if date_rule is None:
            date_rule, rule_kind = _build_cadence_recur_config(
                cadence,
                charge_dates,
                cadence_days=cad_days_val,
                observed_intervals=sub.get("observed_intervals_days") or (),
                fallback_anchor=nxt_d or last_d,
            )
        if date_rule is None:
            rule_counts["unverified_cadence_subscriptions"] += 1
            continue

        if rule_kind == "confirmed_calendar_rule":
            rule_counts["confirmed_calendar_schedules"] += 1
        else:
            rule_counts["inferred_interval_schedules"] += 1

        schedules.append(
            ScheduleSpec(
                schedule_id=sid,
                name=str(sub.get("service") or skey or sid),
                currency=ccy,
                amount=personal_amt,
                date_rule=date_rule,
                cadence=cadence,
                exact_date=False,
                lookback_days=DEFAULT_POSTED_LOOKBACK_DAYS,
                service_key=skey or None,
                rule_kind=rule_kind,
                category=sub.get("category"),
                source="subscription",
            )
        )

    return schedules, index_posted_schedule_transactions(posted_txs), rule_counts, extra_recurring_tx_ids


def _collect_commitments_for_window(
    commitments: Sequence[Any],
    *,
    ccy: str,
    window_start: Optional[date],
    window_end: date,
    effective_as_of: date,
    canonical_tx_ids_as_of: set[str],
    posted_by_schedule_id: Dict[str, List[PostedScheduleTransaction]],
    schedules_by_id: Dict[str, ScheduleSpec],
    schedule_id_by_service_key: Dict[str, str],
    recurring_occurrences: List[ForecastScheduleOccurrence],
) -> Tuple[List[Dict[str, Any]], Dict[date, Decimal], List[ForecastScheduleOccurrence], List[Dict[str, str]], List[Dict[str, str]]]:
    """Collect deduplicated, unposted owner-confirmed future commitments inside `[window_start, window_end]`.

    Resolves identity-based overlap with projected recurring occurrences (via `schedule_id` or
    `service_key`, never fragile merchant-name guessing), preserves explicit zero personal cost,
    and excludes reimbursable portions and already-paid commitments.
    """
    if window_start is None or window_end < window_start:
        return [], {}, list(recurring_occurrences), [], []

    kept_commitments: List[Dict[str, Any]] = []
    commitments_by_date: Dict[date, Decimal] = defaultdict(lambda: D_ZERO)
    skipped_commitments: List[Dict[str, str]] = []
    seen_commitment_ids: set[str] = set()
    seen_fingerprints: set[Tuple[str, date, str, Decimal]] = set()
    confirmed_schedule_dates: List[Tuple[str, date]] = []

    for idx, cm in enumerate(commitments):
        if not isinstance(cm, dict) or str(cm.get("currency") or "").strip().upper() != ccy:
            continue
        # Skip recurring entries handled via configured_schedules
        if isinstance(cm.get("recurrence"), dict):
            continue

        cm_name = str(cm.get("name") or "Commitment").strip() or "Commitment"
        cm_id = str(cm.get("commitment_id") or "").strip() or None
        confirmed_on = _parse_optional_iso_date(cm.get("confirmed_on") or cm.get("added_date"))
        if confirmed_on is not None and confirmed_on > effective_as_of:
            continue

        exp_d = _parse_optional_iso_date(cm.get("expected_date"))
        if exp_d is None:
            continue

        # Parse personal share cleanly (preserving genuine zero and deducting reimbursable share)
        try:
            amt = _resolve_personal_amount(cm)
            if amt is None:
                continue
        except Exception:
            continue

        if not (window_start <= exp_d <= window_end) or amt <= D_ZERO:
            continue

        # Check explicit completion / already-paid transaction identity
        status_lo = str(cm.get("status") or "").strip().lower()
        paid_tid = str(cm.get("paid_transaction_id") or cm.get("transaction_id") or "").strip()
        if _is_schedule_completed_as_of(cm, effective_as_of):
            skipped_commitments.append(
                {"name": cm_name, "expected_date": exp_d.isoformat(), "reason": f"status_{status_lo or 'completed'}"}
            )
            continue
        if paid_tid and paid_tid in canonical_tx_ids_as_of:
            skipped_commitments.append(
                {
                    "name": cm_name,
                    "expected_date": exp_d.isoformat(),
                    "reason": f"already_paid_transaction_{paid_tid}",
                }
            )
            continue

        # Resolve optional explicit schedule identity
        linked_sid = str(cm.get("schedule_id") or "").strip() or None
        cm_skey = normalize_key(cm.get("service_key")) if cm.get("service_key") else None
        if linked_sid is None and cm_skey:
            linked_sid = schedule_id_by_service_key.get(cm_skey) or f"sub:{ccy}:{cm_skey}"

        if linked_sid and linked_sid in posted_by_schedule_id:
            sched_obj = schedules_by_id.get(linked_sid) or ScheduleSpec(
                schedule_id=linked_sid,
                name=cm_name,
                currency=ccy,
                amount=amt,
                date_rule=exp_d,
                cadence="one_time",
                exact_date=False,
                lookback_days=DEFAULT_POSTED_LOOKBACK_DAYS,
            )
            if is_schedule_occurrence_posted(sched_obj, exp_d, posted_by_schedule_id[linked_sid]):
                skipped_commitments.append(
                    {
                        "name": cm_name,
                        "expected_date": exp_d.isoformat(),
                        "reason": f"schedule_already_posted_{linked_sid}",
                    }
                )
                continue

        # Deduplicate duplicate commitment entries by explicit commitment_id or exact tuple
        fp = (ccy, exp_d, normalize_key(cm_name), amt)
        if cm_id and cm_id in seen_commitment_ids:
            skipped_commitments.append(
                {"name": cm_name, "expected_date": exp_d.isoformat(), "reason": f"duplicate_commitment_id_{cm_id}"}
            )
            continue
        if fp in seen_fingerprints:
            skipped_commitments.append(
                {"name": cm_name, "expected_date": exp_d.isoformat(), "reason": "duplicate_commitment_entry"}
            )
            continue
        if cm_id:
            seen_commitment_ids.add(cm_id)
        seen_fingerprints.add(fp)

        commitments_by_date[exp_d] += amt
        kept_commitments.append(
            {
                "commitment_id": cm_id or f"cm_{ccy.lower()}_{idx + 1}",
                "name": cm_name,
                "expected_date": exp_d.isoformat(),
                "amount": money_str(amt),
                "category": cm.get("category"),
                "schedule_id": linked_sid,
            }
        )
        if linked_sid:
            confirmed_schedule_dates.append((linked_sid, exp_d))

    # Suppress recurring projections that collide by explicit schedule_id with an owner-confirmed commitment
    filtered_recurring: List[ForecastScheduleOccurrence] = []
    suppressed_recurring: List[Dict[str, str]] = []
    for occ in recurring_occurrences:
        overlaps = any(
            sid == occ.schedule_id and abs((cm_d - occ.occurrence_date).days) <= DEFAULT_POSTED_LOOKBACK_DAYS
            for sid, cm_d in confirmed_schedule_dates
        )
        if overlaps:
            suppressed_recurring.append(
                {
                    "schedule_id": occ.schedule_id,
                    "service": occ.schedule_name,
                    "occurrence_date": occ.occurrence_date.isoformat(),
                    "reason": "superseded_by_owner_confirmed_commitment",
                }
            )
            continue
        filtered_recurring.append(occ)

    kept_commitments.sort(key=lambda c: (c["expected_date"], c["name"]))
    return kept_commitments, commitments_by_date, filtered_recurring, skipped_commitments, suppressed_recurring


def _run_out_of_sample_backtest(
    completed_prior_full: Sequence[Dict[str, Any]],
    *,
    series_histories: Sequence[Tuple[str, Optional[int], int, List[date], List[Decimal]]],
    cross_cycle_refund_events: Sequence[Tuple[date, str, Decimal, bool]],
    monthly_totals_by_cycle: Dict[str, Dict[Tuple[int, int], Decimal]],
) -> Dict[str, Any]:
    """Expanding-window strictly out-of-sample evaluation of BOTH the actual forecast model
    and the simple historical median baseline over `completed_prior_full`.

    At step `idx`, predictions for cycle `completed_prior_full[idx]` strictly use ONLY data
    available on or before `cutoff = cycle.start_date - 1 day` (zero future-cycle, future-refund,
    future-subscription, or future-seasonal leakage).
    """
    comparisons: List[Dict[str, Any]] = []
    model_abs_errors: List[Decimal] = []
    model_pct_errors: List[Decimal] = []
    base_abs_errors: List[Decimal] = []
    base_pct_errors: List[Decimal] = []

    running_month_totals: Dict[Tuple[int, int], Decimal] = defaultdict(lambda: D_ZERO)

    for idx in range(len(completed_prior_full)):
        cur_c = completed_prior_full[idx]
        if idx == 0:
            for ym, amt in monthly_totals_by_cycle.get(cur_c["income_cycle"], {}).items():
                running_month_totals[ym] += amt
            continue

        cutoff = cur_c["start_date"] - ONE_DAY
        prior_slice = completed_prior_full[:idx]

        # Reconstruct prior cycles' exact totals as known at `cutoff` (adding back cross-cycle refund impact > cutoff)
        refund_addback_tot: Dict[str, Decimal] = defaultdict(lambda: D_ZERO)
        refund_addback_var: Dict[str, Decimal] = defaultdict(lambda: D_ZERO)
        if cross_cycle_refund_events:
            for ref_d, orig_cyc, ref_impact, is_rec in cross_cycle_refund_events:
                if ref_d > cutoff:
                    refund_addback_tot[orig_cyc] += ref_impact
                    if not is_rec:
                        refund_addback_var[orig_cyc] += ref_impact

        prior_totals: List[Decimal] = []
        prior_days: List[Decimal] = []
        prior_var_rates: List[Decimal] = []
        for p in prior_slice:
            p_name = p["income_cycle"]
            p_tot = q2(p["total_net_spend"] + refund_addback_tot.get(p_name, D_ZERO))
            p_var = max(D_ZERO, q2(p["variable_net_spend"] + refund_addback_var.get(p_name, D_ZERO)))
            obs_d = p["observed_days"]
            prior_totals.append(p_tot)
            prior_days.append(Decimal(obs_d))
            prior_var_rates.append(safe_div(p_var, Decimal(obs_d), scale="0.0001") or D_ZERO)

        # Model 2: Simple historical median baseline (out-of-sample)
        base_pred = q2(median_decimal(prior_totals) or D_ZERO)

        # Model 1: Actual forecast model (out-of-sample variable rate * seasonal * predicted days + recurring)
        med_d = median_decimal(prior_days)
        pred_days = max(1, int(med_d.quantize(Decimal("1"), rounding=ROUND_HALF_UP))) if med_d else 30
        pred_var_rate = median_decimal(prior_var_rates) or D_ZERO
        seas_factor, _ = _compute_seasonal_factor(running_month_totals, cur_c["start_date"].month)
        adj_var_rate = (pred_var_rate * seas_factor).quantize(Decimal("0.0001"), rounding=ROUND_HALF_UP)

        # Point-in-time recurring projection for [cur_c.start_date, cur_c.start_date + pred_days - 1] strictly <= cutoff
        win_start = cur_c["start_date"]
        win_end = win_start + timedelta(days=pred_days - 1)
        pred_rec = D_ZERO
        for cadence_name, cad_days, min_obs, ch_dates, ch_amts in series_histories:
            pos = bisect_right(ch_dates, cutoff)
            if pos < min_obs:
                continue
            hist_dates = ch_dates[:pos]
            last_amt = ch_amts[pos - 1]
            if last_amt <= D_ZERO:
                continue
            last_ch = hist_dates[-1]
            grace = max(5, int((cad_days or 30) * 0.20))
            rule, _ = _build_cadence_recur_config(cadence_name, hist_dates, cadence_days=cad_days, fallback_anchor=last_ch)
            if rule is None:
                continue
            nxt_after_last = get_schedule_dates(rule, start=last_ch + ONE_DAY, count=1)
            if nxt_after_last and cutoff > nxt_after_last[0] + timedelta(days=grace):
                continue
            occ_dates = get_schedule_dates(rule, start=win_start, end=win_end)
            if occ_dates:
                pred_rec += last_amt * Decimal(len(occ_dates))

        model_pred = q2(adj_var_rate * Decimal(pred_days) + pred_rec)
        act_v = q2(cur_c["total_net_spend"])

        m_err = q2(act_v - model_pred)
        m_abs = abs(m_err)
        m_ape = pct(m_abs, act_v) if act_v > D_ZERO else None
        model_abs_errors.append(m_abs)
        if m_ape is not None:
            model_pct_errors.append(m_ape)

        b_err = q2(act_v - base_pred)
        b_abs = abs(b_err)
        b_ape = pct(b_abs, act_v) if act_v > D_ZERO else None
        base_abs_errors.append(b_abs)
        if b_ape is not None:
            base_pct_errors.append(b_ape)

        comparisons.append(
            {
                "income_cycle": cur_c["income_cycle"],
                "forecast_date_cutoff": cutoff.isoformat(),
                "forecast_amount": money_str(model_pred),
                "baseline_median_amount": money_str(base_pred),
                "actual_amount": money_str(act_v),
                "error": money_str(m_err),
                "abs_error_pct": str(m_ape) if m_ape is not None else None,
                "baseline_error": money_str(b_err),
                "baseline_abs_error_pct": str(b_ape) if b_ape is not None else None,
            }
        )

        # Incorporate current cycle's months AFTER evaluating it (strictly out-of-sample)
        for ym, amt in monthly_totals_by_cycle.get(cur_c["income_cycle"], {}).items():
            running_month_totals[ym] += amt

    n_eval = len(comparisons)
    m_mae = q2(sum(model_abs_errors, D_ZERO) / Decimal(n_eval)) if n_eval else None
    m_mape = q2(sum(model_pct_errors, D_ZERO) / Decimal(len(model_pct_errors))) if model_pct_errors else None
    b_mae = q2(sum(base_abs_errors, D_ZERO) / Decimal(n_eval)) if n_eval else None
    b_mape = q2(sum(base_pct_errors, D_ZERO) / Decimal(len(base_pct_errors))) if base_pct_errors else None

    return {
        "evaluation_method": "out_of_sample_expanding_window",
        "cycles_evaluated": n_eval,
        "mae": money_str(m_mae) if m_mae is not None else None,
        "mape_pct": str(m_mape) if m_mape is not None else None,
        "forecast_model": {
            "method": "out_of_sample_variable_rate_plus_recurring_and_seasonality",
            "cycles_evaluated": n_eval,
            "mae": money_str(m_mae) if m_mae is not None else None,
            "mape_pct": str(m_mape) if m_mape is not None else None,
        },
        "median_baseline": {
            "method": "out_of_sample_prior_completed_cycle_median",
            "cycles_evaluated": n_eval,
            "mae": money_str(b_mae) if b_mae is not None else None,
            "mape_pct": str(b_mape) if b_mape is not None else None,
        },
        "comparisons": comparisons,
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

    Adapts Actual Budget's bounded recurrence expansion (`get_schedule_dates`),
    posted-occurrence deduplication (`is_schedule_occurrence_posted`), and date-indexed
    actual-vs-forecast boundary projection (`build_forecast_date_context`,
    `index_schedule_occurrences`) to Money and Accounting's irregular income cycles and
    exact `Decimal` multi-currency ledger.

    Strictly enforces point-in-time historical isolation (zero future-cycle, future-refund,
    future-subscription, or future-seasonal leakage), honors verified completed-cycle
    ending dates, rejects unknown target cycles explicitly, preserves zero personal
    subscription costs, prevents duplicate projections, and evaluates genuinely
    out-of-sample forecast-model vs median-baseline accuracy.
    """
    from .subscriptions import analyze_subscriptions

    if forecast_days_override is not None:
        if isinstance(forecast_days_override, bool) or not isinstance(forecast_days_override, int) or forecast_days_override <= 0:
            raise ValueError(f"forecast_days_override must be a positive integer, got {forecast_days_override!r}.")
        if forecast_days_override > MAX_FORECAST_HORIZON_DAYS:
            raise ValueError(
                f"forecast_days_override ({forecast_days_override}) exceeds maximum supported horizon of "
                f"{MAX_FORECAST_HORIZON_DAYS} days."
            )

    entries = dataset.filter_entries(currency=currency, include_historical=False)
    global_cycles = _resolve_global_income_cycles(dataset)
    commitments = dataset.config.get("future_commitments") or []
    configured_schedules = list(dataset.config.get("recurring_schedules") or []) + [
        cm for cm in commitments if isinstance(cm, dict) and isinstance(cm.get("recurrence"), dict)
    ]
    as_of = dataset.as_of_date
    essential_cats = dataset.essential_categories()
    unlinked_refund_ids_global = {e.tx.transaction_id for e in dataset.unlinked_refunds}

    # Group canonical entries by currency in a single pass
    by_ccy_entries: Dict[str, List[TxEntry]] = defaultdict(list)
    for e in entries:
        by_ccy_entries[e.tx.currency.upper()].append(e)

    # Validate explicit whitespace-only target_cycle
    target_cycle_clean: Optional[str] = None
    if target_cycle is not None:
        target_cycle_clean = str(target_cycle).strip()
        if not target_cycle_clean:
            return {
                "feature": "spending_forecasts",
                "status": "target_cycle_not_found",
                "error": "Target income cycle cannot be blank.",
                "as_of_date": as_of.isoformat(),
                "method": "actual_budget_schedule_projection_plus_robust_variable_rate",
                "currencies": {},
                "charts": {},
            }

    # Lazy point-in-time dataset & subscription caches keyed by cutoff date (never slice/scan twice)
    sliced_ds_by_cutoff: Dict[date, IntelligenceDataset] = {as_of: dataset}
    subs_by_cutoff: Dict[date, Dict[str, Any]] = {}
    if subscription_report is not None and subscription_report.get("as_of_date") == as_of.isoformat():
        subs_by_cutoff[as_of] = subscription_report

    def _get_dataset_as_of(cutoff: date) -> IntelligenceDataset:
        ds_view = sliced_ds_by_cutoff.get(cutoff)
        if ds_view is None:
            ds_view = _slice_dataset_as_of(dataset, cutoff)
            sliced_ds_by_cutoff[cutoff] = ds_view
        return ds_view

    def _get_subs_as_of(cutoff: date, ccy_code: str) -> List[Dict[str, Any]]:
        rep = subs_by_cutoff.get(cutoff)
        if rep is None:
            rep = analyze_subscriptions(_get_dataset_as_of(cutoff), currency=currency, as_of_date=cutoff)
            subs_by_cutoff[cutoff] = rep
        ccy_block = (rep.get("currencies") or {}).get(ccy_code) or {}
        subs = list(ccy_block.get("subscriptions") or ())
        # Include regular non-grocery/non-dining recurring expenses (e.g. rent, gym, barber)
        # that Feature 3 deliberately separates from confirmed subscriptions.
        for rec_non_sub in ccy_block.get("recurring_non_subscriptions") or ():
            if rec_non_sub.get("project_in_forecast"):
                subs.append(rec_non_sub)
        return subs

    forecasts_out: Dict[str, Any] = {}
    charts_out: Dict[str, Any] = {}
    matched_any_currency = False

    for ccy in sorted(by_ccy_entries):
        ccy_entries = by_ccy_entries[ccy]
        by_cyc_entries: Dict[str, List[TxEntry]] = defaultdict(list)
        for e in ccy_entries:
            cyc_key = e.tx.income_cycle.strip()
            if cyc_key:
                by_cyc_entries[cyc_key].append(e)

        # Align this currency's cycles with verified global boundaries from its first active cycle onward
        if global_cycles:
            first_idx = next(
                (i for i, gc in enumerate(global_cycles) if gc["income_cycle"] in by_cyc_entries),
                None,
            )
            if first_idx is None:
                ccy_cycles: List[Dict[str, Any]] = []
            else:
                ccy_cycles = [dict(gc) for gc in global_cycles[first_idx:]]
                for c in ccy_cycles:
                    c_ents = by_cyc_entries.get(c["income_cycle"], [])
                    c["ccy_tx_count"] = len(c_ents)
                    c["ccy_last_date"] = max((e.tx.local_date for e in c_ents), default=c["start_date"])
        else:
            ccy_cycles = infer_income_cycles(ccy_entries)
            for c in ccy_cycles:
                c["confirmed_config_end_date"] = None
                c["is_incomplete_first_cycle"] = False
                c["ccy_tx_count"] = c["tx_count"]
                c["ccy_last_date"] = c["last_date"]

        if not ccy_cycles:
            forecasts_out[ccy] = {
                "currency": ccy,
                "status": "insufficient_data",
                "message": "No canonical income cycles found in this currency.",
            }
            continue

        # Target cycle selection: unknown target cycle returns explicit error instead of silent fallback
        if target_cycle_clean is not None:
            active_idx = next(
                (i for i, c in enumerate(ccy_cycles) if c["income_cycle"].lower() == target_cycle_clean.lower()),
                None,
            )
            if active_idx is None:
                forecasts_out[ccy] = {
                    "currency": ccy,
                    "status": "target_cycle_not_found",
                    "target_cycle": target_cycle_clean,
                    "available_cycles": [c["income_cycle"] for c in ccy_cycles],
                    "message": (
                        f"Target income cycle '{target_cycle_clean}' was not found in {ccy} canonical history."
                    ),
                }
                continue
        else:
            active_idx = len(ccy_cycles) - 1

        matched_any_currency = True
        active_meta = ccy_cycles[active_idx]

        # Strictly prior completed cycles (NEVER includes cycles occurring after `active_idx`)
        prior_completed_all = [c for c in ccy_cycles[:active_idx] if c["is_complete"]]
        prior_completed_full = [c for c in prior_completed_all if not c.get("is_incomplete_first_cycle")]
        excluded_incomplete_first = len(prior_completed_all) > len(prior_completed_full)

        # Resolve target cycle duration & actual-vs-forecast boundaries (Actual Budget ForecastDateContext)
        is_completed = bool(active_meta["is_complete"])
        confirmed_cfg_end: Optional[date] = active_meta.get("confirmed_config_end_date")
        if is_completed:
            est_cycle_days = active_meta["observed_days"]
            duration_source = "verified_completed_cycle_boundary"
            boundary_status = "confirmed_completed_cycle"
            verified_end_for_ctx: Optional[date] = active_meta["end_date"]
        elif forecast_days_override is not None:
            est_cycle_days = int(forecast_days_override)
            duration_source = "caller_override"
            boundary_status = "owner_override"
            verified_end_for_ctx = None
        elif confirmed_cfg_end is not None:
            est_cycle_days = max(1, (confirmed_cfg_end - active_meta["start_date"]).days + 1)
            duration_source = "owner_confirmed_cycle_config"
            boundary_status = "confirmed_config_end"
            verified_end_for_ctx = confirmed_cfg_end
        elif prior_completed_full:
            med_days = median_decimal([Decimal(c["observed_days"]) for c in prior_completed_full])
            est_cycle_days = max(1, int(med_days.quantize(Decimal("1"), rounding=ROUND_HALF_UP))) if med_days else 30
            duration_source = f"median_of_{len(prior_completed_full)}_completed_cycles"
            boundary_status = "estimated_from_history"
            verified_end_for_ctx = None
        else:
            active_elapsed_now = max(1, (max(as_of, active_meta["last_date"]) - active_meta["start_date"]).days + 1)
            est_cycle_days = max(30, active_elapsed_now)
            duration_source = "default_30d_no_completed_prior_cycle"
            boundary_status = "estimated_default_30d"
            verified_end_for_ctx = None

        date_ctx: ForecastDateContext = build_forecast_date_context(
            cycle_start_date=active_meta["start_date"],
            actual_as_of_date=as_of,
            cycle_last_tx_date=active_meta["ccy_last_date"],
            is_completed_cycle=is_completed,
            verified_cycle_end_date=verified_end_for_ctx,
            estimated_cycle_days=est_cycle_days,
            boundary_status=boundary_status,
            allow_override_on_active=forecast_days_override is not None,
        )
        effective_as_of = date_ctx.actual_end_date
        cycle_start = date_ctx.cycle_start_date
        projected_end = date_ctx.forecast_end_date
        elapsed_days = date_ctx.elapsed_days
        remaining_days = date_ctx.remaining_days

        # Point-in-time entries & subscriptions strictly <= effective_as_of (zero future leakage)
        use_fast_effect = effective_as_of == as_of
        if use_fast_effect:
            ccy_entries_as_of: Sequence[TxEntry] = ccy_entries
        else:
            end_excl = effective_as_of + ONE_DAY if effective_as_of < date.max else None
            ccy_entries_as_of = slice_entry_dates(ccy_entries, None, end_excl)
        ccy_subs = _get_subs_as_of(effective_as_of, ccy)

        # Index ONLY the transaction IDs actually referenced by subscriptions, schedules, or commitments
        # (avoids building full 50k-entry hash tables multiple times per currency).
        needed_tx_ids: set[str] = set()
        for sub in ccy_subs:
            for tid in sub.get("transaction_ids") or ():
                needed_tx_ids.add(str(tid))
        for cfg in configured_schedules:
            if isinstance(cfg, dict) and str(cfg.get("currency") or "").upper() == ccy:
                for tid in cfg.get("posted_transaction_ids") or cfg.get("transaction_ids") or ():
                    needed_tx_ids.add(str(tid))
        for cm in commitments:
            if isinstance(cm, dict) and str(cm.get("currency") or "").upper() == ccy:
                pid = str(cm.get("paid_transaction_id") or cm.get("transaction_id") or "").strip()
                if pid:
                    needed_tx_ids.add(pid)
        needed_tx_by_id: Dict[str, TxEntry] = (
            {e.tx.transaction_id: e for e in ccy_entries_as_of if e.tx.transaction_id in needed_tx_ids}
            if needed_tx_ids
            else {}
        )
        canonical_tx_ids_as_of = set(needed_tx_by_id.keys())

        # Build recurring schedules & posted-transaction index as of effective_as_of
        schedules, posted_by_sid, rule_counts, cfg_recurring_tx_ids = _build_recurring_schedules_for_currency(
            ccy,
            ccy_subs,
            needed_tx_by_id,
            configured_schedules,
            effective_as_of,
        )
        schedules_by_id = {s.schedule_id: s for s in schedules}
        schedule_id_by_skey = {s.service_key: s.schedule_id for s in schedules if s.service_key}

        recurring_tx_ids: set[str] = set(cfg_recurring_tx_ids)
        for sub in ccy_subs:
            if sub.get("personal_monthly_equivalent") is not None:
                recurring_tx_ids.update(str(tid) for tid in (sub.get("transaction_ids") or ()))

        def _is_recurring_entry(ent: TxEntry) -> bool:
            return (
                ent.tx.transaction_id in recurring_tx_ids
                or ent.tx.transaction_type in ("subscription_individual", "subscription_shared")
                or ent.tx.primary_category == "Subscriptions"
            )

        def _entry_effect(ent: TxEntry):
            if use_fast_effect:
                return dataset.spending_effect(ent)
            return classify_tx_spending(
                ent.tx,
                refunds_by_original_tx=dataset.refunds_by_original_tx,
                essential_cats=essential_cats,
                as_of_date=effective_as_of,
            )

        # Aggregate strictly up to `active_idx` and `effective_as_of` (fast exact Decimal accumulation; no per-tx q2)
        unlinked_refund_ids_as_of = (
            unlinked_refund_ids_global
            if use_fast_effect
            else {e.tx.transaction_id for e in _get_dataset_as_of(effective_as_of).unlinked_refunds}
        )
        cycle_stats: List[Dict[str, Any]] = []
        month_totals: Dict[Tuple[int, int], Decimal] = defaultdict(lambda: D_ZERO)
        monthly_totals_by_cycle: Dict[str, Dict[Tuple[int, int], Decimal]] = {}
        cross_cycle_refund_events: List[Tuple[date, str, Decimal, bool]] = []

        for c_meta in ccy_cycles[: active_idx + 1]:
            cname = c_meta["income_cycle"]
            c_entries = by_cyc_entries.get(cname, [])
            tot_net = D_ZERO
            sub_net = D_ZERO
            var_net = D_ZERO
            daily_map: Dict[date, Decimal] = defaultdict(lambda: D_ZERO)
            cyc_months: Dict[Tuple[int, int], Decimal] = defaultdict(lambda: D_ZERO)

            for e in c_entries:
                if e.tx.local_date > effective_as_of:
                    continue
                eff = _entry_effect(e)
                if eff.movement_class == "refund":
                    # Reconcile unlinked refunds identically with Feature 1 analyze_spending()
                    if e.tx.transaction_id in unlinked_refund_ids_as_of:
                        ref_amt = eff.refunded_amount
                        tot_net -= ref_amt
                        var_net -= ref_amt
                        daily_map[e.tx.local_date] -= ref_amt
                        ym = (e.tx.local_date.year, e.tx.local_date.month)
                        month_totals[ym] -= ref_amt
                        cyc_months[ym] -= ref_amt
                    continue
                if eff.movement_class != "spending":
                    continue

                net = eff.personal_net_spend
                is_rec = _is_recurring_entry(e)
                tot_net += net
                daily_map[e.tx.local_date] += net
                ym = (e.tx.local_date.year, e.tx.local_date.month)
                month_totals[ym] += net
                cyc_months[ym] += net
                if is_rec:
                    sub_net += net
                else:
                    var_net += net

                # Record exact personal-net impact of cross-cycle linked refunds for zero-leakage backtesting
                if e.tx.transaction_id in dataset.refunds_by_original_tx:
                    late_refs = [
                        ref_ent
                        for ref_ent in dataset.refunds_by_original_tx[e.tx.transaction_id]
                        if ref_ent.tx.local_date <= effective_as_of
                        and ref_ent.tx.currency.upper() == ccy
                        and ref_ent.tx.local_date > c_meta["end_date"]
                    ]
                    if late_refs:
                        # Compute exact pre-late-refund personal net impact (never over-restoring on shared tx!)
                        net_at_cycle_end = classify_tx_spending(
                            e.tx,
                            refunds_by_original_tx=dataset.refunds_by_original_tx,
                            essential_cats=essential_cats,
                            as_of_date=c_meta["end_date"],
                        ).personal_net_spend
                        remaining_impact = max(D_ZERO, q2(net_at_cycle_end - net))
                        for ref_ent in sorted(late_refs, key=lambda r: r.tx.local_date):
                            if remaining_impact <= D_ZERO:
                                break
                            chunk = min(remaining_impact, q2(ref_ent.tx.verified_total))
                            cross_cycle_refund_events.append((ref_ent.tx.local_date, cname, chunk, is_rec))
                            remaining_impact = q2(remaining_impact - chunk)

            tot_net = q2(tot_net)
            sub_net = q2(sub_net)
            var_net = q2(var_net)
            obs_days = c_meta["observed_days"]
            nonneg_var = max(D_ZERO, var_net)
            daily_var = safe_div(nonneg_var, Decimal(obs_days), scale="0.0001") or D_ZERO
            daily_tot = safe_div(max(D_ZERO, tot_net), Decimal(obs_days), scale="0.0001") or D_ZERO
            monthly_totals_by_cycle[cname] = {k: q2(v) for k, v in cyc_months.items()}
            cycle_stats.append(
                {
                    **c_meta,
                    "total_net_spend": tot_net,
                    "subscription_net_spend": sub_net,
                    "variable_net_spend": var_net,
                    "daily_variable_rate": daily_var,
                    "daily_total_rate": daily_tot,
                    "daily_map": {k: q2(v) for k, v in daily_map.items()},
                }
            )

        active = cycle_stats[-1]
        completed_prior = [c for c in cycle_stats[:-1] if c["is_complete"]]
        completed_prior_full = [c for c in completed_prior if not c.get("is_incomplete_first_cycle")]
        # For next-cycle forecasting after a completed target cycle, include the completed target itself
        completed_through_target = (
            [*completed_prior_full, active]
            if (is_completed and not active.get("is_incomplete_first_cycle"))
            else list(completed_prior_full)
        )

        # Actual spending through effective_as_of (strictly ACTUAL)
        actual_to_date = q2(
            sum(
                (amt for d_key, amt in active["daily_map"].items() if cycle_start <= d_key <= effective_as_of),
                D_ZERO,
            )
        )

        # Multi-year seasonal adjustment strictly from months <= effective_as_of
        seasonal_factor, seasonal_info = _compute_seasonal_factor(month_totals, effective_as_of.month)

        # Robust daily variable spending rate & lower/higher spending scenario spreads
        uncertainty_notes: List[str] = []
        assumptions: List[str] = []
        if excluded_incomplete_first:
            assumptions.append(
                "Excluded incomplete initial cycle (preceding first confirmed regular allowance) from full-cycle duration and spending-rate history."
            )
        if is_completed:
            assumptions.append(
                f"Target cycle '{active['income_cycle']}' is completed; verified actual ending date {projected_end.isoformat()} ({elapsed_days} days) is used."
            )
        elif date_ctx.cycle_overrun:
            note_over = (
                f"Active cycle exceeded its estimated {est_cycle_days}-day duration by {date_ctx.overrun_days} day(s); "
                "all overrun actuals are retained and no synthetic future allowance date is invented."
            )
            uncertainty_notes.append(note_over)
            assumptions.append(note_over)
        elif boundary_status == "owner_override":
            assumptions.append(
                f"Cycle duration uses explicit caller/owner override of {est_cycle_days} days (projected end {projected_end.isoformat()})."
            )
        elif boundary_status == "confirmed_config_end":
            assumptions.append(
                f"Cycle end date {projected_end.isoformat()} comes from owner-confirmed cycle configuration."
            )
        else:
            assumptions.append(
                f"Cycle end date {projected_end.isoformat()} is estimated ({duration_source}); actual cycle ends upon owner-confirmed regular allowance."
            )

        if completed_prior_full:
            var_rates = [c["daily_variable_rate"] for c in completed_prior_full]
            base_daily_var, low_daily_var, high_daily_var = _variable_rate_scenarios(var_rates)
            if len(var_rates) >= 3:
                uncertainty_source = f"empirical_IQR_of_{len(var_rates)}_completed_cycles"
                scenario_note = (
                    "Lower-spending and higher-spending scenarios reflect empirical 25th/75th percentile "
                    "variable spending rates across completed prior cycles (not a statistically validated confidence interval)."
                )
            else:
                uncertainty_source = "heuristic_plus_minus_15pct_scenario_band"
                scenario_note = (
                    "Heuristic +/-15% lower/higher-spending scenario band due to limited completed history "
                    "(not a statistically validated confidence interval)."
                )
                uncertainty_notes.append(
                    f"Only {len(completed_prior_full)} completed prior full cycle(s); using heuristic +/-15% scenario spread (not a validated confidence interval)."
                )
            confidence = "high" if len(completed_prior_full) >= 4 else ("medium" if len(completed_prior_full) >= 2 else "low")
        else:
            obs_var_to_date = max(D_ZERO, active["variable_net_spend"])
            base_daily_var = safe_div(obs_var_to_date, Decimal(elapsed_days), scale="0.0001") or D_ZERO
            low_daily_var = (base_daily_var * Decimal("0.75")).quantize(Decimal("0.0001"), rounding=ROUND_HALF_UP)
            high_daily_var = (base_daily_var * Decimal("1.25")).quantize(Decimal("0.0001"), rounding=ROUND_HALF_UP)
            uncertainty_source = "heuristic_current_cycle_run_rate_plus_minus_25pct"
            scenario_note = (
                "Heuristic +/-25% lower/higher-spending scenario band derived from current-cycle run-rate "
                "(not a statistically validated confidence interval)."
            )
            confidence = "low"
            uncertainty_notes.append(
                "No completed prior full income cycles in this currency; forecast uses current-cycle variable run-rate with heuristic +/-25% scenario band (not a validated confidence interval)."
            )

        if rule_counts["inferred_interval_schedules"] > 0:
            assumptions.append(
                f"{rule_counts['inferred_interval_schedules']} recurring series lacked a confirmed calendar anchor day and uses empirical median interval days."
            )
        if rule_counts["unverified_cadence_subscriptions"] > 0:
            assumptions.append(
                f"{rule_counts['unverified_cadence_subscriptions']} subscription(s) with unverified/irregular cadence were excluded from recurring date projections."
            )

        adj_base_daily = (base_daily_var * seasonal_factor).quantize(Decimal("0.0001"), rounding=ROUND_HALF_UP)
        adj_low_daily = (low_daily_var * seasonal_factor).quantize(Decimal("0.0001"), rounding=ROUND_HALF_UP)
        adj_high_daily = (high_daily_var * seasonal_factor).quantize(Decimal("0.0001"), rounding=ROUND_HALF_UP)

        def _project_window(win_start: Optional[date], win_end: date):
            if win_start is None or win_end < win_start:
                return [], {}, [], [], [], []
            raw_occs, skipped_p = build_future_schedule_occurrences(
                schedules,
                window_start=win_start,
                window_end=win_end,
                posted_by_schedule_id=posted_by_sid,
                max_occurrences_per_schedule=MAX_SCHEDULE_OCCURRENCES,
            )
            cms, cm_by_d, final_occs, skipped_cm, suppressed_rec = _collect_commitments_for_window(
                commitments,
                ccy=ccy,
                window_start=win_start,
                window_end=win_end,
                effective_as_of=effective_as_of,
                canonical_tx_ids_as_of=canonical_tx_ids_as_of,
                posted_by_schedule_id=posted_by_sid,
                schedules_by_id=schedules_by_id,
                schedule_id_by_service_key=schedule_id_by_skey,
                recurring_occurrences=raw_occs,
            )
            return cms, cm_by_d, final_occs, skipped_p, skipped_cm, suppressed_rec

        # Project unposted future recurring occurrences & deduplicated commitments in [first_forecast_date, projected_end]
        (
            upcoming_commitments,
            commitments_by_date,
            final_recurring_occs,
            skipped_posted,
            skipped_commitments,
            suppressed_recurring,
        ) = _project_window(date_ctx.first_forecast_date if remaining_days > 0 else None, projected_end)
        occ_by_date = index_schedule_occurrences(
            final_recurring_occs,
            first_forecast_date=date_ctx.first_forecast_date,
            forecast_end_date=projected_end,
        )
        upcoming_recurring = [_serialize_schedule_occurrence(occ) for occ in final_recurring_occs]

        # Build cumulative daily curve strictly separating ACTUAL vs FORECAST with zero quantization drift
        daily_series: List[Dict[str, Any]] = []
        cum_actual = D_ZERO
        zero_spend_days = 0
        for day_idx in range(elapsed_days):
            d = cycle_start + timedelta(days=day_idx)
            day_amt = active["daily_map"].get(d, D_ZERO)
            if day_amt == D_ZERO:
                zero_spend_days += 1
            cum_actual += day_amt
            daily_series.append(
                {
                    "date": d.isoformat(),
                    "day_of_cycle": day_idx + 1,
                    "data_kind": "actual",
                    "actual_cumulative": money_str(q2(cum_actual)),
                    "forecast_expected_cumulative": None,
                    "forecast_lower_cumulative": None,
                    "forecast_upper_cumulative": None,
                }
            )
        cum_actual = q2(cum_actual)

        raw_var_exp = D_ZERO
        raw_var_low = D_ZERO
        raw_var_high = D_ZERO
        pred_recurring_total = D_ZERO
        pred_commitments_total = D_ZERO
        cum_exp = cum_actual
        cum_low = cum_actual
        cum_high = cum_actual

        for rem_idx in range(1, remaining_days + 1):
            d = effective_as_of + timedelta(days=rem_idx)
            day_occs = occ_by_date.get(d)
            rec_amt = sum((o.amount for o in day_occs), D_ZERO) if day_occs else D_ZERO
            cm_amt = commitments_by_date.get(d, D_ZERO)
            pred_recurring_total += rec_amt
            pred_commitments_total += cm_amt
            raw_var_exp += adj_base_daily
            raw_var_low += adj_low_daily
            raw_var_high += adj_high_daily

            cum_exp = q2(cum_actual + raw_var_exp + pred_recurring_total + pred_commitments_total)
            cum_low = q2(cum_actual + raw_var_low + pred_recurring_total + pred_commitments_total)
            cum_high = q2(cum_actual + raw_var_high + pred_recurring_total + pred_commitments_total)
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

        pred_recurring_total = q2(pred_recurring_total)
        pred_commitments_total = q2(pred_commitments_total)
        pred_var_expected = q2(raw_var_exp)
        pred_var_low = q2(raw_var_low)
        pred_var_high = q2(raw_var_high)
        predicted_remaining_expected = q2(cum_exp - actual_to_date)
        predicted_remaining_low = q2(cum_low - actual_to_date)
        predicted_remaining_high = q2(cum_high - actual_to_date)

        # Next complete income cycle forecast (projected_end + 1 .. + next_cycle_days)
        if forecast_days_override is not None:
            next_cycle_days = int(forecast_days_override)
        elif completed_through_target:
            med_next = median_decimal([Decimal(c["observed_days"]) for c in completed_through_target])
            next_cycle_days = max(1, int(med_next.quantize(Decimal("1"), rounding=ROUND_HALF_UP))) if med_next else est_cycle_days
        elif active.get("is_incomplete_first_cycle"):
            next_cycle_days = max(30, est_cycle_days)
        else:
            next_cycle_days = est_cycle_days

        next_cycle_start = projected_end + ONE_DAY if projected_end < date.max else date.max
        next_cycle_end = (
            next_cycle_start + timedelta(days=next_cycle_days - 1)
            if next_cycle_start <= date.max - timedelta(days=next_cycle_days - 1)
            else date.max
        )
        next_seas_factor, _ = _compute_seasonal_factor(month_totals, next_cycle_start.month)
        if is_completed and completed_through_target:
            n_base_var, n_low_var, n_high_var = _variable_rate_scenarios(
                [c["daily_variable_rate"] for c in completed_through_target]
            )
        else:
            n_base_var, n_low_var, n_high_var = base_daily_var, low_daily_var, high_daily_var

        next_adj_base = (n_base_var * next_seas_factor).quantize(Decimal("0.0001"), rounding=ROUND_HALF_UP)
        next_adj_low = (n_low_var * next_seas_factor).quantize(Decimal("0.0001"), rounding=ROUND_HALF_UP)
        next_adj_high = (n_high_var * next_seas_factor).quantize(Decimal("0.0001"), rounding=ROUND_HALF_UP)

        next_commitments, next_cm_by_date, next_final_occs, _, _, _ = _project_window(
            next_cycle_start, next_cycle_end
        )
        next_rec_total = q2(sum((o.amount for o in next_final_occs), D_ZERO))
        next_cm_total = q2(sum(next_cm_by_date.values(), D_ZERO))
        next_var_exp = q2(next_adj_base * Decimal(next_cycle_days))
        next_var_low = q2(next_adj_low * Decimal(next_cycle_days))
        next_var_high = q2(next_adj_high * Decimal(next_cycle_days))
        # Baseline next-cycle expected excludes one-off commitments so Feature 8 never double-counts them;
        # commitments are surfaced explicitly alongside expected_including_commitments.
        next_cycle_expected = q2(next_var_exp + next_rec_total)
        next_cycle_low = q2(next_var_low + next_rec_total)
        next_cycle_high = q2(next_var_high + next_rec_total)

        # Build lightweight per-series historical arrays for O(C + S*log C) strictly out-of-sample backtest
        series_histories: List[Tuple[str, Optional[int], int, List[date], List[Decimal]]] = []
        for sub in ccy_subs:
            cad_name = str(sub.get("cadence") or "unknown").strip().lower()
            if cad_name in ("unknown", "irregular"):
                continue
            cad_days = int(sub["cadence_days"]) if sub.get("cadence_days") else None
            min_obs = 2 if sub.get("detection_source") == "explicit_subscription" else 3
            pairs: List[Tuple[date, Decimal]] = []
            for tid in sub.get("transaction_ids") or ():
                ent = needed_tx_by_id.get(str(tid))
                if ent is None or ent.tx.local_date > effective_as_of:
                    continue
                pairs.append((ent.tx.local_date, _entry_effect(ent).personal_net_spend))
            if len(pairs) >= min_obs:
                pairs.sort(key=lambda x: x[0])
                series_histories.append(
                    (
                        cad_name,
                        cad_days,
                        min_obs,
                        [p[0] for p in pairs],
                        [p[1] for p in pairs],
                    )
                )

        historical_accuracy = _run_out_of_sample_backtest(
            completed_prior_full,
            series_histories=series_histories,
            cross_cycle_refund_events=cross_cycle_refund_events,
            monthly_totals_by_cycle=monthly_totals_by_cycle,
        )

        completeness_status = (
            "adequate"
            if len(completed_prior_full) >= 3
            else ("limited" if len(completed_prior_full) >= 1 else "minimal")
        )

        forecasts_out[ccy] = {
            "currency": ccy,
            "status": "ok",
            "target_cycle": active["income_cycle"],
            "cycle_start_date": cycle_start.isoformat(),
            "as_of_date": effective_as_of.isoformat(),
            "actual_to_forecast_transition_date": effective_as_of.isoformat(),
            "first_forecast_date": date_ctx.first_forecast_date.isoformat() if date_ctx.first_forecast_date else None,
            "projected_cycle_end_date": projected_end.isoformat(),
            "cycle_boundary_status": date_ctx.boundary_status,
            "is_completed_cycle": date_ctx.is_completed_cycle,
            "cycle_overrun": date_ctx.cycle_overrun,
            "overrun_days": date_ctx.overrun_days,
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
                "variable_expenses_expected": money_str(pred_var_expected),
                "variable_expenses_lower": money_str(pred_var_low),
                "variable_expenses_upper": money_str(pred_var_high),
                "recurring_subscriptions_included": money_str(pred_recurring_total),
                "known_commitments_included": money_str(pred_commitments_total),
            },
            "forecast_cycle_total": {
                "data_kind": "actual" if (is_completed and remaining_days == 0) else "actual_plus_forecast",
                "expected": money_str(cum_exp),
                "lower_bound": money_str(cum_low),
                "upper_bound": money_str(cum_high),
            },
            "next_full_cycle_forecast": {
                "data_kind": "forecast",
                "estimated_days": next_cycle_days,
                "estimated_start_date": next_cycle_start.isoformat(),
                "estimated_end_date": next_cycle_end.isoformat(),
                "expected": money_str(next_cycle_expected),
                "lower_bound": money_str(next_cycle_low),
                "upper_bound": money_str(next_cycle_high),
                "variable_expenses_expected": money_str(next_var_exp),
                "recurring_expenses_expected": money_str(next_rec_total),
                "known_commitments_expected": money_str(next_cm_total),
                "expected_including_commitments": money_str(q2(next_cycle_expected + next_cm_total)),
                "lower_including_commitments": money_str(q2(next_cycle_low + next_cm_total)),
                "upper_including_commitments": money_str(q2(next_cycle_high + next_cm_total)),
                "daily_variable_rate_expected": str(next_adj_base),
                "daily_variable_rate_lower": str(next_adj_low),
                "daily_variable_rate_upper": str(next_adj_high),
                "upcoming_recurring_expenses": [_serialize_schedule_occurrence(o) for o in next_final_occs],
                "upcoming_known_commitments": next_commitments,
            },
            "seasonal_adjustment": seasonal_info,
            "uncertainty": {
                "confidence": confidence,
                "method": uncertainty_source,
                "is_statistically_validated_ci": False,
                "scenario_note": scenario_note,
                "completed_cycles_used": len(completed_prior_full),
                "notes": uncertainty_notes,
            },
            "assumptions": assumptions,
            "data_completeness": {
                "status": completeness_status,
                "completed_full_cycles_prior": len(completed_prior_full),
                "incomplete_first_cycle_excluded": excluded_incomplete_first,
                "zero_spending_days_in_active_cycle": zero_spend_days,
                "confirmed_calendar_schedules": rule_counts["confirmed_calendar_schedules"],
                "inferred_interval_schedules": rule_counts["inferred_interval_schedules"],
                "unverified_cadence_subscriptions": rule_counts["unverified_cadence_subscriptions"],
            },
            "upcoming_recurring_expenses": upcoming_recurring,
            "upcoming_known_commitments": upcoming_commitments,
            "deduplication_summary": {
                "skipped_already_paid_occurrences": skipped_posted,
                "skipped_duplicate_or_paid_commitments": skipped_commitments,
                "suppressed_overlapping_recurring": suppressed_recurring,
            },
            "historical_accuracy": historical_accuracy,
            "cumulative_daily_series": daily_series,
        }

        charts_out[ccy] = {
            "cumulative_actual_vs_forecast": {
                "chart_type": "line",
                "title": f"Cumulative Actual vs Forecast Spending — {active['income_cycle']} ({ccy})",
                "currency": ccy,
                "actual_to_forecast_transition_date": effective_as_of.isoformat(),
                "first_forecast_date": date_ctx.first_forecast_date.isoformat() if date_ctx.first_forecast_date else None,
                "projected_cycle_end_date": projected_end.isoformat(),
                "boundary_status": date_ctx.boundary_status,
                "dates": [pt["date"] for pt in daily_series],
                "actual_series": [pt["actual_cumulative"] for pt in daily_series],
                "forecast_expected_series": [pt["forecast_expected_cumulative"] for pt in daily_series],
                "forecast_lower_series": [pt["forecast_lower_cumulative"] for pt in daily_series],
                "forecast_upper_series": [pt["forecast_upper_cumulative"] for pt in daily_series],
            }
        }

    if target_cycle_clean is not None and not matched_any_currency:
        top_status = "target_cycle_not_found"
        top_error: Optional[str] = f"Unknown target income cycle: '{target_cycle_clean}'."
    elif not by_ccy_entries or not matched_any_currency:
        top_status = "insufficient_data"
        top_error = None
    else:
        top_status = "ok"
        top_error = None

    result: Dict[str, Any] = {
        "feature": "spending_forecasts",
        "status": top_status,
        "as_of_date": dataset.as_of_date.isoformat(),
        "method": "actual_budget_schedule_projection_plus_robust_variable_rate",
        "filters": {
            "currency": currency.strip().upper() if currency else None,
            "target_cycle": target_cycle_clean,
            "forecast_days_override": forecast_days_override,
        },
        "currencies": forecasts_out,
        "charts": charts_out,
    }
    if top_error is not None:
        result["error"] = top_error
    return result
