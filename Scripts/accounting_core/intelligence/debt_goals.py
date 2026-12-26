"""Feature 9 (Debt Intelligence & Settlement History) and Feature 10 (Savings Goals).

Debt Intelligence evaluates canonical `ObligationRecord` tracking strictly read-only via
the shared point-in-time evaluator (`evaluate_obligation_state_as_of`) across:
- Money owed to owner vs owed by owner vs funds held for others (strictly separated by currency)
- Loans, shared purchases, shared subscriptions, advances, refundable deposits, and treats
- Partial repayments, dated forfeitures/write-offs, legacy undated adjustments, and replayed event detection
- Explicit optional due dates and dated due-date amendments: NEVER marks an obligation overdue
  when the due date is unknown or historically unverified!

Reference concept provenance (no code copied; zero new runtime dependencies):
- I Hate Money (`https://github.com/spiral-project/ihatemoney`, commit
  `ebe09497bc4c202ffcfae93b51263a8e70f1c77c`, BSD-3-Clause with optional beerware clause,
  Copyright (c) 2011 Alexis Métaireau and contributors): `ihatemoney/models.py::full_balance()`
  and `ihatemoney/tests/budget_test.py::test_reimbursement_bill()` referenced for separating
  who paid, who owes, who transferred repayment, and who received repayment without treating
  reimbursements as income or expenditure. Implemented natively with exact `Decimal` arithmetic,
  canonical obligation identities, strict currency isolation, and preserved gross balances.

Savings Goals manages owner-defined targets in prospective config (`intelligence_config.json`),
enforces strict non-double-allocation against spendable cash (excluding funds held for others),
and links goal repricing and budget/forecast feasibility cleanly.
"""

from __future__ import annotations

import heapq
import math
from collections import defaultdict
from datetime import date, datetime, timedelta
from decimal import Decimal
from typing import Any, Dict, List, Optional, Tuple

from ..constants import CLOSED_OBLIGATION_STATUSES
from ..models import ObligationRecord, format_obligation_status_text
from ..money import money_str
from ..paths import ProjectPaths
from .dataset import (
    D_ZERO,
    HELD_FUNDS_OBLIGATION_TYPES,
    IntelligenceDataset,
    ObligationPointInTimeState,
    PAYABLE_OBLIGATION_TYPES,
    RECEIVABLE_OBLIGATION_TYPES,
    TxEntry,
    evaluate_obligation_state_as_of,
    load_intelligence_config,
    normalize_key,
    pct,
    q2,
    save_intelligence_config,
)
from .fava_primitives import ONE_DAY, slice_entry_dates

_OBLIGATION_CATEGORY_LABEL = {
    "receivable_shared": "reimbursement_receivable",
    "subscription_shared": "shared_subscription_receivable",
    "loan_receivable": "loan_lent",
    "deposit_recoverable": "refundable_deposit_paid",
    "payable_shared": "reimbursement_payable",
    "loan_payable": "loan_borrowed",
    "advance_held": "advance_held_for_others",
    "deposit_repayable": "refundable_deposit_held",
    "treat": "treat_no_repayment",
}

_DUE_STATUS_RANK = {
    "overdue": 0,
    "due_today": 1,
    "approaching_due": 2,
    "scheduled": 3,
    "due_date_unverified_historically": 4,
    "due_date_unknown": 5,
    "closed": 6,
}

_MAX_DISCLOSURE_ITEMS = 200


def _coerce_as_of_date(as_of_date: Optional[date | datetime | str], default_as_of: date) -> date:
    if as_of_date is None:
        return default_as_of
    if isinstance(as_of_date, datetime):
        return as_of_date.date()
    if isinstance(as_of_date, date):
        return as_of_date
    if isinstance(as_of_date, str):
        return date.fromisoformat(as_of_date.strip())
    raise TypeError(f"Unsupported as_of_date type: {type(as_of_date).__name__}")


class _MaxHeapEntry:
    """Bounded max-heap wrapper retaining only the smallest `max_obligations` sort keys."""

    __slots__ = ("sort_key", "payload")

    def __init__(self, sort_key: Tuple[Any, ...], payload: Tuple[Any, ...]) -> None:
        self.sort_key = sort_key
        self.payload = payload

    def __lt__(self, other: "_MaxHeapEntry") -> bool:
        return self.sort_key > other.sort_key


def _serialize_obligation_item(
    entry: TxEntry,
    ob: ObligationRecord,
    st: ObligationPointInTimeState,
    ccy: str,
    cat_label: str,
    direction: str,
) -> Dict[str, Any]:
    parent_ccy = entry.tx.currency.upper()
    has_unc = (
        st.has_historical_adjustment_uncertainty
        or st.has_historical_due_date_uncertainty
        or st.has_legacy_undated_adjustments
    )
    return {
        "obligation_id": ob.obligation_id,
        "obligation_type": ob.obligation_type,
        "debt_category": cat_label,
        "direction": direction,
        "counterparty": ob.counterparty.strip() or "Unknown",
        "currency": ccy,
        "parent_transaction_currency": parent_ccy,
        "is_cross_currency": ccy != parent_ccy,
        "original_amount": money_str(st.original_amount),
        "settled_amount": money_str(st.settled_amount),
        "forfeited_amount": money_str(st.forfeited_amount),
        "written_off_amount": money_str(st.written_off_amount),
        "dated_forfeited_amount": money_str(st.dated_forfeited_amount),
        "dated_written_off_amount": money_str(st.dated_written_off_amount),
        "legacy_undated_forfeited_amount": money_str(st.legacy_undated_forfeited_amount),
        "legacy_undated_written_off_amount": money_str(st.legacy_undated_written_off_amount),
        "remaining_amount": money_str(st.remaining_amount),
        "status": st.status,
        "due_date": st.effective_due_date,
        "recorded_due_date": st.recorded_due_date,
        "due_status": st.due_status,
        "days_overdue": st.days_overdue,
        "days_until_due": st.days_until_due,
        "original_transaction": entry.source_ref(),
        "repayment_history": [s.to_dict() for s in st.settlements],
        "adjustment_history": [a.to_dict() for a in st.adjustments],
        "due_date_history": [d.to_dict() for d in st.due_date_history],
        "replayed_events": list(st.replayed_events),
        "has_historical_uncertainty": has_unc,
        "uncertainty_notes": list(st.uncertainty_notes),
        "summary_text": format_obligation_status_text(
            obligation_type=ob.obligation_type,
            counterparty=ob.counterparty.strip() or "Unknown",
            currency=ccy,
            original_amount=st.original_amount,
            settled_amount=st.settled_amount,
            forfeited_amount=st.forfeited_amount,
            written_off_amount=st.written_off_amount,
            remaining_amount=st.remaining_amount,
            status=st.status,
            due_date=st.effective_due_date,
            settlements=st.settlements,
            summary_text="",
        ),
    }


def analyze_debts(
    dataset: IntelligenceDataset,
    *,
    currency: Optional[str] = None,
    counterparty: Optional[str] = None,
    as_of_date: Optional[date] = None,
    approaching_days: int = 7,
    include_closed: bool = True,
    max_obligations: Optional[int] = None,
) -> Dict[str, Any]:
    """Feature 9 — Read-only point-in-time Debt Intelligence & Settlement History separated by currency."""
    if approaching_days < 0:
        raise ValueError(f"approaching_days must be non-negative, got {approaching_days}.")
    if max_obligations is not None and max_obligations < 0:
        raise ValueError(f"max_obligations must be non-negative or None, got {max_obligations}.")

    req_as_of = _coerce_as_of_date(as_of_date, dataset.as_of_date)
    eff_as_of = min(req_as_of, dataset.as_of_date)
    as_of_clamped = req_as_of > dataset.as_of_date

    ccy_filter = (currency or "").strip().upper() or None
    cp_display_filter = (counterparty or "").strip() or None
    cp_filter = cp_display_filter.casefold() if cp_display_filter else None

    # Slice canonical entries strictly <= eff_as_of WITHOUT parent-tx currency filter
    # so cross-currency obligations are evaluated in their own currency identically to unfiltered runs.
    if eff_as_of >= dataset.as_of_date:
        entries = dataset.canonical_entries
    else:
        end_excl = eff_as_of + ONE_DAY if eff_as_of < date.max else None
        entries = slice_entry_dates(dataset.canonical_entries, None, end_excl)

    top_warnings: List[str] = []
    if as_of_clamped:
        top_warnings.append(
            f"Requested as_of_date ({req_as_of.isoformat()}) exceeds dataset snapshot "
            f"({dataset.as_of_date.isoformat()}); clamped to {eff_as_of.isoformat()}."
        )

    by_ccy: Dict[str, Dict[str, Any]] = {}

    def _ensure_ccy(ccy: str) -> Dict[str, Any]:
        slot = by_ccy.get(ccy)
        if slot is None:
            slot = {
                "currency": ccy,
                "owed_to_owner_open": D_ZERO,
                "owner_owes_open": D_ZERO,
                "held_funds_for_others_open": D_ZERO,
                "overdue_receivables": D_ZERO,
                "overdue_payables": D_ZERO,
                "overdue_payables_direct": D_ZERO,
                "overdue_held_funds": D_ZERO,
                "undated_open_receivables": D_ZERO,
                "undated_open_payables": D_ZERO,
                "undated_open_held_funds": D_ZERO,
                "original_owed_to_owner_total": D_ZERO,
                "original_owner_owes_total": D_ZERO,
                "original_held_funds_total": D_ZERO,
                "repayments_received_total": D_ZERO,
                "repayments_paid_total": D_ZERO,
                "held_funds_settled_total": D_ZERO,
                "settled_total": D_ZERO,
                "forfeited_total": D_ZERO,
                "written_off_total": D_ZERO,
                "legacy_undated_forfeited_total": D_ZERO,
                "legacy_undated_written_off_total": D_ZERO,
                "treat_total": D_ZERO,
                "treat_count": 0,
                "open_count": 0,
                "closed_count": 0,
                "total_count": 0,
                "overdue_count": 0,
                "due_today_count": 0,
                "approaching_due_count": 0,
                "due_date_unknown_open_count": 0,
                "due_date_unverified_historically_count": 0,
                "historical_uncertainty_count": 0,
                "replayed_events_count": 0,
                "uncertainty_disclosures": [],
                "replayed_events_detected": [],
                "by_category": defaultdict(
                    lambda: {
                        "original_total": D_ZERO,
                        "settled_total": D_ZERO,
                        "remaining_total": D_ZERO,
                        "forfeited_total": D_ZERO,
                        "written_off_total": D_ZERO,
                        "open_count": 0,
                        "closed_count": 0,
                        "overdue_count": 0,
                    }
                ),
                "by_counterparty": defaultdict(
                    lambda: {
                        "display_name": "",
                        "owed_to_owner": D_ZERO,
                        "owner_owes": D_ZERO,
                        "held_for_counterparty": D_ZERO,
                        "original_owed_to_owner": D_ZERO,
                        "repayments_received": D_ZERO,
                        "original_owner_owes": D_ZERO,
                        "repayments_paid": D_ZERO,
                        "original_held_for_counterparty": D_ZERO,
                        "held_funds_settled": D_ZERO,
                        "forfeited_total": D_ZERO,
                        "written_off_total": D_ZERO,
                        "overdue_to_owner": D_ZERO,
                        "overdue_by_owner": D_ZERO,
                        "overdue_held_for_counterparty": D_ZERO,
                        "treats_count": 0,
                        "treats_total": D_ZERO,
                        "obligation_ids": [],
                    }
                ),
                "ob_candidates": [],
                "ob_heap": [],
            }
            by_ccy[ccy] = slot
        return slot

    seq_counter = 0
    for e in entries:
        obs = e.tx.obligations
        if not obs:
            continue
        for ob in obs:
            ccy = ob.currency.upper()
            if ccy_filter and ccy != ccy_filter:
                continue
            cp_clean = ob.counterparty.strip() or "Unknown"
            cp_key = cp_clean.casefold()
            if cp_filter and cp_key != cp_filter:
                continue

            st = evaluate_obligation_state_as_of(
                ob,
                eff_as_of,
                dataset.as_of_date,
                approaching_days=approaching_days,
                snapshot_as_of=dataset.canonical_snapshot_date,
            )
            is_closed = st.status in CLOSED_OBLIGATION_STATUSES
            if not include_closed and is_closed:
                continue

            slot = _ensure_ccy(ccy)
            cat_label = _OBLIGATION_CATEGORY_LABEL.get(ob.obligation_type, ob.obligation_type)
            if ob.obligation_type == "treat" or st.status == "TREAT":
                direction = "no_repayment"
            elif ob.obligation_type in RECEIVABLE_OBLIGATION_TYPES:
                direction = "owed_to_owner"
            elif ob.obligation_type in HELD_FUNDS_OBLIGATION_TYPES:
                direction = "held_for_others"
            elif ob.obligation_type in PAYABLE_OBLIGATION_TYPES:
                direction = "owner_owes"
            else:
                direction = "no_repayment"

            rem = st.remaining_amount
            due_status = st.due_status

            slot["total_count"] += 1
            if is_closed:
                slot["closed_count"] += 1
            else:
                slot["open_count"] += 1
            if due_status == "overdue":
                slot["overdue_count"] += 1
            elif due_status == "due_today":
                slot["due_today_count"] += 1
            elif due_status == "approaching_due":
                slot["approaching_due_count"] += 1
            elif due_status == "due_date_unknown":
                slot["due_date_unknown_open_count"] += 1
            elif due_status == "due_date_unverified_historically":
                slot["due_date_unverified_historically_count"] += 1

            slot["settled_total"] += st.settled_amount
            slot["forfeited_total"] += st.forfeited_amount
            slot["written_off_total"] += st.written_off_amount
            slot["legacy_undated_forfeited_total"] += st.legacy_undated_forfeited_amount
            slot["legacy_undated_written_off_total"] += st.legacy_undated_written_off_amount

            cat_slot = slot["by_category"][cat_label]
            cat_slot["original_total"] += st.original_amount
            cat_slot["settled_total"] += st.settled_amount
            cat_slot["remaining_total"] += rem
            cat_slot["forfeited_total"] += st.forfeited_amount
            cat_slot["written_off_total"] += st.written_off_amount
            if is_closed:
                cat_slot["closed_count"] += 1
            else:
                cat_slot["open_count"] += 1
            if due_status == "overdue":
                cat_slot["overdue_count"] += 1

            cp_slot = slot["by_counterparty"][cp_key]
            if not cp_slot["display_name"]:
                cp_slot["display_name"] = cp_clean
            cp_slot["obligation_ids"].append(ob.obligation_id)
            cp_slot["forfeited_total"] += st.forfeited_amount
            cp_slot["written_off_total"] += st.written_off_amount

            if direction == "owed_to_owner":
                slot["original_owed_to_owner_total"] += st.original_amount
                slot["repayments_received_total"] += st.settled_amount
                cp_slot["original_owed_to_owner"] += st.original_amount
                cp_slot["repayments_received"] += st.settled_amount
            elif direction == "owner_owes":
                slot["original_owner_owes_total"] += st.original_amount
                slot["repayments_paid_total"] += st.settled_amount
                cp_slot["original_owner_owes"] += st.original_amount
                cp_slot["repayments_paid"] += st.settled_amount
            elif direction == "held_for_others":
                slot["original_held_funds_total"] += st.original_amount
                slot["held_funds_settled_total"] += st.settled_amount
                cp_slot["original_held_for_counterparty"] += st.original_amount
                cp_slot["held_funds_settled"] += st.settled_amount
            elif ob.obligation_type == "treat" or st.status == "TREAT":
                slot["treat_count"] += 1
                slot["treat_total"] += st.original_amount
                cp_slot["treats_count"] += 1
                cp_slot["treats_total"] += st.original_amount

            if not is_closed and rem > D_ZERO:
                is_undated_open = due_status in ("due_date_unknown", "due_date_unverified_historically")
                if direction == "owed_to_owner":
                    slot["owed_to_owner_open"] += rem
                    cp_slot["owed_to_owner"] += rem
                    if due_status == "overdue":
                        slot["overdue_receivables"] += rem
                        cp_slot["overdue_to_owner"] += rem
                    elif is_undated_open:
                        slot["undated_open_receivables"] += rem
                elif direction == "owner_owes":
                    slot["owner_owes_open"] += rem
                    cp_slot["owner_owes"] += rem
                    if due_status == "overdue":
                        slot["overdue_payables"] += rem
                        slot["overdue_payables_direct"] += rem
                        cp_slot["overdue_by_owner"] += rem
                    elif is_undated_open:
                        slot["undated_open_payables"] += rem
                elif direction == "held_for_others":
                    slot["held_funds_for_others_open"] += rem
                    cp_slot["held_for_counterparty"] += rem
                    if due_status == "overdue":
                        slot["overdue_payables"] += rem
                        slot["overdue_held_funds"] += rem
                        cp_slot["overdue_by_owner"] += rem
                        cp_slot["overdue_held_for_counterparty"] += rem
                    elif is_undated_open:
                        slot["undated_open_held_funds"] += rem

            if (
                st.has_historical_adjustment_uncertainty
                or st.has_historical_due_date_uncertainty
                or st.has_legacy_undated_adjustments
            ):
                slot["historical_uncertainty_count"] += 1
                if len(slot["uncertainty_disclosures"]) < _MAX_DISCLOSURE_ITEMS:
                    slot["uncertainty_disclosures"].append(
                        {
                            "obligation_id": ob.obligation_id,
                            "counterparty": cp_clean,
                            "currency": ccy,
                            "notes": list(st.uncertainty_notes),
                        }
                    )

            if st.replayed_events:
                slot["replayed_events_count"] += len(st.replayed_events)
                for r_ev in st.replayed_events:
                    if len(slot["replayed_events_detected"]) < _MAX_DISCLOSURE_ITEMS:
                        slot["replayed_events_detected"].append(
                            {
                                "obligation_id": ob.obligation_id,
                                "counterparty": cp_clean,
                                "currency": ccy,
                                **r_ev,
                            }
                        )

            if max_obligations is None:
                sort_key = (_DUE_STATUS_RANK.get(due_status, 9), st.effective_due_date or "9999-12-31", ob.obligation_id, seq_counter)
                seq_counter += 1
                slot["ob_candidates"].append((sort_key, e, ob, st, cat_label, direction))
            elif max_obligations > 0:
                sort_key = (_DUE_STATUS_RANK.get(due_status, 9), st.effective_due_date or "9999-12-31", ob.obligation_id, seq_counter)
                seq_counter += 1
                ob_heap = slot["ob_heap"]
                if len(ob_heap) < max_obligations:
                    heapq.heappush(ob_heap, _MaxHeapEntry(sort_key, (e, ob, st, cat_label, direction)))
                elif sort_key < ob_heap[0].sort_key:
                    heapq.heapreplace(ob_heap, _MaxHeapEntry(sort_key, (e, ob, st, cat_label, direction)))

    currencies_out: Dict[str, Any] = {}
    charts_out: Dict[str, Any] = {}
    all_uncertainty_disclosures: List[Dict[str, Any]] = []
    all_replayed_events: List[Dict[str, Any]] = []

    for ccy in sorted(by_ccy):
        slot = by_ccy[ccy]
        owed_open = q2(slot["owed_to_owner_open"])
        owes_open = q2(slot["owner_owes_open"])
        held_open = q2(slot["held_funds_for_others_open"])
        net_debt_pos = q2(owed_open - owes_open - held_open)

        cat_ser = {
            k: {
                "original_total": money_str(q2(v["original_total"])),
                "settled_total": money_str(q2(v["settled_total"])),
                "remaining_total": money_str(q2(v["remaining_total"])),
                "forfeited_total": money_str(q2(v["forfeited_total"])),
                "written_off_total": money_str(q2(v["written_off_total"])),
                "open_count": v["open_count"],
                "closed_count": v["closed_count"],
                "overdue_count": v["overdue_count"],
            }
            for k, v in sorted(slot["by_category"].items())
        }
        cp_ser = [
            {
                "counterparty": v["display_name"],
                "owed_to_owner": money_str(q2(v["owed_to_owner"])),
                "owner_owes": money_str(q2(v["owner_owes"])),
                "held_for_counterparty": money_str(q2(v["held_for_counterparty"])),
                "original_owed_to_owner": money_str(q2(v["original_owed_to_owner"])),
                "repayments_received": money_str(q2(v["repayments_received"])),
                "original_owner_owes": money_str(q2(v["original_owner_owes"])),
                "repayments_paid": money_str(q2(v["repayments_paid"])),
                "original_held_for_counterparty": money_str(q2(v["original_held_for_counterparty"])),
                "held_funds_settled": money_str(q2(v["held_funds_settled"])),
                "forfeited_total": money_str(q2(v["forfeited_total"])),
                "written_off_total": money_str(q2(v["written_off_total"])),
                "net_for_owner": money_str(q2(v["owed_to_owner"] - v["owner_owes"] - v["held_for_counterparty"])),
                "net_is_informational": True,
                "overdue_to_owner": money_str(q2(v["overdue_to_owner"])),
                "overdue_by_owner": money_str(q2(v["overdue_by_owner"])),
                "overdue_held_for_counterparty": money_str(q2(v["overdue_held_for_counterparty"])),
                "treats_count": v["treats_count"],
                "treats_total": money_str(q2(v["treats_total"])),
                "obligation_count": len(v["obligation_ids"]),
                "obligation_ids": v["obligation_ids"],
            }
            for _cp_k, v in sorted(slot["by_counterparty"].items(), key=lambda kv: (kv[0], kv[1]["display_name"]))
        ]

        total_matching = slot["total_count"]
        obs_sorted: List[Dict[str, Any]] = []
        if max_obligations is None:
            candidates = slot["ob_candidates"]
            candidates.sort(key=lambda x: x[0], reverse=True)
            while candidates:
                _, e_item, ob_item, st_item, cat_l, dir_l = candidates.pop()
                obs_sorted.append(_serialize_obligation_item(e_item, ob_item, st_item, ccy, cat_l, dir_l))
            truncated = False
        elif max_obligations == 0:
            truncated = total_matching > 0
        else:
            ob_heap = slot["ob_heap"]
            ob_heap.sort(key=lambda h: h.sort_key, reverse=True)
            while ob_heap:
                e_item, ob_item, st_item, cat_l, dir_l = ob_heap.pop().payload
                obs_sorted.append(_serialize_obligation_item(e_item, ob_item, st_item, ccy, cat_l, dir_l))
            truncated = total_matching > max_obligations
        overdue_list = [o for o in obs_sorted if o["due_status"] == "overdue"]
        approaching_list = [o for o in obs_sorted if o["due_status"] in ("due_today", "approaching_due")]

        all_uncertainty_disclosures.extend(slot["uncertainty_disclosures"])
        all_replayed_events.extend(slot["replayed_events_detected"])

        currencies_out[ccy] = {
            "currency": ccy,
            "summary": {
                "owed_to_owner_open": money_str(owed_open),
                "owner_owes_open": money_str(owes_open),
                "held_funds_for_others_open": money_str(held_open),
                "net_position_for_owner": money_str(net_debt_pos),
                "net_position_is_informational": True,
                "overdue_receivables": money_str(q2(slot["overdue_receivables"])),
                "overdue_payables": money_str(q2(slot["overdue_payables"])),
                "overdue_payables_direct": money_str(q2(slot["overdue_payables_direct"])),
                "overdue_held_funds": money_str(q2(slot["overdue_held_funds"])),
                "undated_open_receivables": money_str(q2(slot["undated_open_receivables"])),
                "undated_open_payables": money_str(q2(slot["undated_open_payables"])),
                "undated_open_held_funds": money_str(q2(slot["undated_open_held_funds"])),
                "original_owed_to_owner_total": money_str(q2(slot["original_owed_to_owner_total"])),
                "original_owner_owes_total": money_str(q2(slot["original_owner_owes_total"])),
                "original_held_funds_total": money_str(q2(slot["original_held_funds_total"])),
                "repayments_received_total": money_str(q2(slot["repayments_received_total"])),
                "repayments_paid_total": money_str(q2(slot["repayments_paid_total"])),
                "held_funds_settled_total": money_str(q2(slot["held_funds_settled_total"])),
                "settled_total": money_str(q2(slot["settled_total"])),
                "forfeited_total": money_str(q2(slot["forfeited_total"])),
                "written_off_total": money_str(q2(slot["written_off_total"])),
                "legacy_undated_forfeited_total": money_str(q2(slot["legacy_undated_forfeited_total"])),
                "legacy_undated_written_off_total": money_str(q2(slot["legacy_undated_written_off_total"])),
                "treat_total": money_str(q2(slot["treat_total"])),
                "treat_count": slot["treat_count"],
                "open_obligation_count": slot["open_count"],
                "closed_obligation_count": slot["closed_count"],
                "total_obligation_count": slot["total_count"],
                "overdue_count": slot["overdue_count"],
                "due_today_count": slot["due_today_count"],
                "approaching_due_count": slot["approaching_due_count"],
                "approaching_or_due_today_count": slot["due_today_count"] + slot["approaching_due_count"],
                "due_date_unknown_open_count": slot["due_date_unknown_open_count"],
                "due_date_unverified_historically_count": slot["due_date_unverified_historically_count"],
                "historical_uncertainty_count": slot["historical_uncertainty_count"],
                "replayed_events_count": slot["replayed_events_count"],
            },
            "drilldown_truncation": {
                "truncated": truncated,
                "max_obligations": max_obligations,
                "displayed_count": len(obs_sorted),
                "total_matching_count": total_matching,
                "omitted_count": total_matching - len(obs_sorted),
                "overdue_displayed_count": len(overdue_list),
                "overdue_total_count": slot["overdue_count"],
                "approaching_displayed_count": len(approaching_list),
                "approaching_total_count": slot["due_today_count"] + slot["approaching_due_count"],
                "note": (
                    "Summary, category, and counterparty totals include ALL matching obligations; "
                    f"displayed obligation drilldowns capped at {max_obligations}."
                    if truncated
                    else "All matching obligations included."
                ),
            },
            "by_category": cat_ser,
            "by_counterparty": cp_ser,
            "overdue_obligations": overdue_list,
            "approaching_obligations": approaching_list,
            "obligations": obs_sorted,
            "uncertainty_disclosures": slot["uncertainty_disclosures"],
            "uncertainty_disclosures_truncated": slot["historical_uncertainty_count"] > len(slot["uncertainty_disclosures"]),
            "replayed_events_detected": slot["replayed_events_detected"],
            "replayed_events_truncated": slot["replayed_events_count"] > len(slot["replayed_events_detected"]),
        }

        charts_out[ccy] = {
            "debt_position_summary": {
                "chart_type": "bar",
                "title": f"Debt & Obligation Position ({ccy})",
                "currency": ccy,
                "labels": ["Owed to Owner", "Owner Owes", "Held Funds (Others)", "Overdue Receivables", "Overdue Payables"],
                "values": [
                    money_str(owed_open),
                    money_str(owes_open),
                    money_str(held_open),
                    money_str(q2(slot["overdue_receivables"])),
                    money_str(q2(slot["overdue_payables"])),
                ],
            }
        }

    total_unc_count = sum(c["summary"]["historical_uncertainty_count"] for c in currencies_out.values())
    total_rep_count = sum(c["summary"]["replayed_events_count"] for c in currencies_out.values())
    top_unc = all_uncertainty_disclosures[:_MAX_DISCLOSURE_ITEMS]
    top_rep = all_replayed_events[:_MAX_DISCLOSURE_ITEMS]
    if total_unc_count > len(top_unc):
        top_warnings.append(
            f"Uncertainty disclosures list capped at {len(top_unc)} of {total_unc_count} affected obligations."
        )
    if total_rep_count > len(top_rep):
        top_warnings.append(
            f"Replayed-event disclosures list capped at {len(top_rep)} of {total_rep_count} detected events."
        )

    return {
        "feature": "debt_intelligence",
        "as_of_date": eff_as_of.isoformat(),
        "requested_as_of_date": req_as_of.isoformat(),
        "as_of_date_clamped": as_of_clamped,
        "approaching_window_days": approaching_days,
        "filters": {
            "currency": ccy_filter,
            "counterparty": cp_display_filter,
            "include_closed": include_closed,
            "max_obligations": max_obligations,
        },
        "overdue_rule": (
            "Only obligations with an explicit verified due_date < as_of_date are marked overdue; "
            "unknown or historically unverified due dates are never marked overdue."
        ),
        "net_position_disclaimer": (
            "Net position is informational only; gross balances, directions, held third-party funds, "
            "and individual obligations remain intact."
        ),
        "warnings": top_warnings,
        "uncertainty_disclosures": top_unc,
        "uncertainty_disclosures_total": total_unc_count,
        "replayed_events_detected": top_rep,
        "replayed_events_total": total_rep_count,
        "currencies": currencies_out,
        "charts": charts_out,
    }


def validate_goal_allocations(
    goals: List[Dict[str, Any]], spendable_cash_by_ccy: Dict[str, Decimal]
) -> Tuple[bool, List[str], Dict[str, Decimal]]:
    """Enforce that allocated savings across goals in any currency NEVER exceed spendable cash."""
    alloc_by_ccy: Dict[str, Decimal] = defaultdict(lambda: D_ZERO)
    seen_ids: set[str] = set()
    errors: List[str] = []
    for g in goals:
        gid = str(g.get("goal_id") or normalize_key(g.get("name"))).strip()
        if not gid:
            errors.append("Savings goal missing 'goal_id' / 'name'.")
            continue
        if gid in seen_ids:
            errors.append(f"Duplicate savings goal_id '{gid}'.")
        seen_ids.add(gid)
        ccy = str(g.get("currency") or "").upper().strip()
        if not ccy:
            errors.append(f"Savings goal '{gid}' missing currency.")
            continue
        target = q2(g["target_amount"])
        alloc = q2(g.get("allocated_amount") or D_ZERO)
        if target <= D_ZERO:
            errors.append(f"Savings goal '{gid}' target_amount must be positive, got {target}.")
        if alloc < D_ZERO:
            errors.append(f"Savings goal '{gid}' allocated_amount cannot be negative, got {alloc}.")
        if alloc > target:
            errors.append(f"Savings goal '{gid}' allocated_amount ({alloc}) exceeds target_amount ({target}).")
        alloc_by_ccy[ccy] = q2(alloc_by_ccy[ccy] + alloc)

    for ccy, total_alloc in sorted(alloc_by_ccy.items()):
        avail = max(D_ZERO, q2(spendable_cash_by_ccy.get(ccy, D_ZERO)))
        if total_alloc > avail:
            errors.append(
                f"Over-allocation in {ccy}: total allocated savings ({money_str(total_alloc)} {ccy}) "
                f"exceeds available spendable balance ({money_str(avail)} {ccy}, excluding held funds). "
                "The same funds cannot be allocated to multiple goals."
            )
    return len(errors) == 0, errors, dict(alloc_by_ccy)


def upsert_savings_goal(
    paths: ProjectPaths,
    dataset: IntelligenceDataset,
    goal: Dict[str, Any],
    *,
    approved: bool = False,
) -> Dict[str, Any]:
    """Create or update an owner-defined savings goal in prospective config with strict
    non-double-allocation validation against canonical spendable cash.
    """
    if not approved:
        raise PermissionError("Saving or allocating a savings goal requires explicit owner approval (`approved=True`).")
    cfg = load_intelligence_config(paths)
    goals = [dict(g) for g in (cfg.get("savings_goals") or [])]

    gid = str(goal.get("goal_id") or normalize_key(goal.get("name"))).strip()
    if not gid:
        raise ValueError("Savings goal requires a non-empty 'name' or 'goal_id'.")
    ccy = str(goal["currency"]).upper().strip()
    target = q2(goal["target_amount"])
    alloc = q2(goal.get("allocated_amount") or D_ZERO)
    target_date_str = str(goal["target_date"]).strip() if goal.get("target_date") else None
    if target_date_str:
        target_date_str = date.fromisoformat(target_date_str).isoformat()

    planned_contrib_val: Optional[Decimal] = None
    if goal.get("planned_cycle_contribution") not in (None, ""):
        planned_contrib_val = q2(goal["planned_cycle_contribution"])
        if planned_contrib_val <= D_ZERO:
            raise ValueError(f"Savings goal '{gid}' planned_cycle_contribution must be positive, got {planned_contrib_val}.")

    current_quote_val: Optional[Decimal] = None
    if goal.get("current_quote_amount") not in (None, ""):
        current_quote_val = q2(goal["current_quote_amount"])
        if current_quote_val <= D_ZERO:
            raise ValueError(f"Savings goal '{gid}' current_quote_amount must be positive, got {current_quote_val}.")

    normalized_goal: Dict[str, Any] = {
        "goal_id": gid,
        "name": str(goal.get("name") or gid),
        "currency": ccy,
        "target_amount": money_str(target),
        "original_target_amount": money_str(q2(goal.get("original_target_amount") or target)),
        "allocated_amount": money_str(alloc),
        "target_date": target_date_str,
        "planned_cycle_contribution": money_str(planned_contrib_val) if planned_contrib_val is not None else None,
        "linked_product_key": goal.get("linked_product_key") or None,
        "current_quote_amount": money_str(current_quote_val) if current_quote_val is not None else None,
        "priority": int(goal.get("priority") or 1),
        "notes": str(goal.get("notes") or ""),
    }

    replaced = False
    for idx, existing in enumerate(goals):
        if str(existing.get("goal_id") or normalize_key(existing.get("name"))) == gid:
            goals[idx] = normalized_goal
            replaced = True
            break
    if not replaced:
        goals.append(normalized_goal)

    ok, errs, alloc_map = validate_goal_allocations(goals, dataset.spendable_cash_by_currency())
    if not ok:
        raise ValueError("Savings goal validation failed: " + "; ".join(errs))

    cfg["savings_goals"] = goals
    cfg_path = save_intelligence_config(paths, cfg)
    return {
        "ok": True,
        "goal": normalized_goal,
        "allocated_totals_by_currency": {k: money_str(v) for k, v in alloc_map.items()},
        "config_path": paths.to_relative_posix(cfg_path),
    }


def analyze_savings_goals(
    dataset: IntelligenceDataset,
    *,
    inflation_report: Optional[Dict[str, Any]] = None,
    budget_report: Optional[Dict[str, Any]] = None,
    financial_forecast_report: Optional[Dict[str, Any]] = None,
    currency: Optional[str] = None,
    cycle_days_default: int = 30,
) -> Dict[str, Any]:
    """Feature 10 — Savings Goals progress, strict allocation integrity, repricing & completion projection."""
    as_of = dataset.as_of_date
    raw_goals = [dict(g) for g in (dataset.config.get("savings_goals") or [])]
    if currency:
        raw_goals = [g for g in raw_goals if str(g.get("currency") or "").upper() == currency.upper()]

    spendable_map = dataset.spendable_cash_by_currency()
    cash_map = dataset.currency_cash_balances(active_only=True)
    held_map = dataset.held_funds_by_currency()

    # Index goal repricing impacts from inflation report if provided
    repricing_by_gid: Dict[str, Dict[str, Any]] = {}
    if inflation_report:
        for gi in inflation_report.get("goal_repricing_impacts") or []:
            repricing_by_gid[str(gi["goal_id"])] = gi

    alloc_ok, alloc_errors, alloc_totals = validate_goal_allocations(raw_goals, spendable_map)

    by_ccy_goals: Dict[str, List[Dict[str, Any]]] = defaultdict(list)
    for g in raw_goals:
        ccy = str(g.get("currency") or "").upper()
        if not ccy:
            continue
        gid = str(g.get("goal_id") or normalize_key(g.get("name")))
        name = str(g.get("name") or gid)
        target = q2(g["target_amount"])
        orig_target = q2(g.get("original_target_amount") or target)
        allocated = q2(g.get("allocated_amount") or D_ZERO)
        target_date_str = g.get("target_date") or None
        planned_contrib = (
            q2(g["planned_cycle_contribution"])
            if g.get("planned_cycle_contribution") not in (None, "")
            else None
        )

        # Effective repriced target (informational only — never silently alters owner's approved target)
        repr_info = repricing_by_gid.get(gid)
        if repr_info:
            repriced_target = q2(repr_info["revised_target"])
            repricing_source = repr_info["repricing_source"]
        elif g.get("current_quote_amount") not in (None, ""):
            repriced_target = q2(g["current_quote_amount"])
            repricing_source = "owner_supplied_quote"
        else:
            repriced_target = target
            repricing_source = "approved_target"

        remaining = max(D_ZERO, q2(target - allocated))
        remaining_repriced = max(D_ZERO, q2(repriced_target - allocated))
        progress = pct(allocated, target) if target > D_ZERO else D_ZERO

        # Cycle duration from budget or forecast if available
        cyc_days = cycle_days_default
        budget_surplus: Optional[Decimal] = None
        if budget_report:
            b_ccy = (budget_report.get("currencies") or {}).get(ccy)
            if b_ccy and b_ccy.get("status") == "ok":
                cyc_days = int(b_ccy.get("income_cycle_days") or cyc_days)
                if b_ccy.get("projected_savings_capacity") is not None:
                    budget_surplus = q2(b_ccy["projected_savings_capacity"])
        forecast_shortfall = False
        if financial_forecast_report:
            ff_ccy = (financial_forecast_report.get("currencies") or {}).get(ccy)
            if ff_ccy and ff_ccy.get("status") == "ok":
                exp_sc = (ff_ccy.get("scenarios") or {}).get("expected") or {}
                forecast_shortfall = bool(exp_sc.get("shortfall_date"))

        # Required contribution per cycle if target_date is defined
        req_contrib_per_cycle: Optional[Decimal] = None
        req_contrib_repriced: Optional[Decimal] = None
        cycles_until_deadline: Optional[int] = None
        if target_date_str:
            td = date.fromisoformat(target_date_str)
            days_left = (td - as_of).days
            if days_left > 0:
                cycles_until_deadline = max(1, days_left // cyc_days)
                req_contrib_per_cycle = q2(remaining / Decimal(cycles_until_deadline))
                req_contrib_repriced = q2(remaining_repriced / Decimal(cycles_until_deadline))
            else:
                cycles_until_deadline = 0
                req_contrib_per_cycle = remaining
                req_contrib_repriced = remaining_repriced

        # Estimated completion using planned contribution (or budget surplus as fallback labeled clearly)
        eff_contrib = planned_contrib
        contrib_basis = "owner_planned_contribution"
        if eff_contrib is None and budget_surplus is not None and budget_surplus > D_ZERO:
            eff_contrib = budget_surplus
            contrib_basis = "projected_budget_surplus"

        est_cycles: Optional[int] = None
        est_completion_date: Optional[str] = None
        est_cycles_repriced: Optional[int] = None
        est_completion_repriced: Optional[str] = None
        on_track: Optional[bool] = None

        if remaining == D_ZERO:
            est_cycles = 0
            est_completion_date = as_of.isoformat()
            on_track = True
        elif eff_contrib is not None and eff_contrib > D_ZERO:
            est_cycles = int(math.ceil(remaining / eff_contrib))
            est_date_obj = as_of + timedelta(days=est_cycles * cyc_days)
            est_completion_date = est_date_obj.isoformat()
            if target_date_str:
                on_track = est_date_obj <= date.fromisoformat(target_date_str)

        if remaining_repriced == D_ZERO:
            est_cycles_repriced = 0
            est_completion_repriced = as_of.isoformat()
        elif eff_contrib is not None and eff_contrib > D_ZERO:
            est_cycles_repriced = int(math.ceil(remaining_repriced / eff_contrib))
            est_completion_repriced = (as_of + timedelta(days=est_cycles_repriced * cyc_days)).isoformat()

        by_ccy_goals[ccy].append(
            {
                "goal_id": gid,
                "name": name,
                "currency": ccy,
                "priority": int(g.get("priority") or 1),
                "target_amount": money_str(target),
                "original_target_amount": money_str(orig_target),
                "repriced_target_amount": money_str(repriced_target),
                "repricing_source": repricing_source,
                "repricing_delta": money_str(q2(repriced_target - target)),
                "allocated_amount": money_str(allocated),
                "remaining_amount": money_str(remaining),
                "remaining_amount_if_repriced": money_str(remaining_repriced),
                "progress_pct": str(progress),
                "target_date": target_date_str,
                "cycles_until_target_date": cycles_until_deadline,
                "planned_cycle_contribution": money_str(planned_contrib) if planned_contrib is not None else None,
                "contribution_basis_used": contrib_basis if eff_contrib is not None else "none_specified",
                "required_contribution_per_cycle": (
                    money_str(req_contrib_per_cycle) if req_contrib_per_cycle is not None else None
                ),
                "required_contribution_per_cycle_if_repriced": (
                    money_str(req_contrib_repriced) if req_contrib_repriced is not None else None
                ),
                "estimated_cycles_remaining": est_cycles,
                "estimated_completion_date": est_completion_date,
                "estimated_cycles_remaining_if_repriced": est_cycles_repriced,
                "estimated_completion_date_if_repriced": est_completion_repriced,
                "on_track_for_target_date": on_track,
                "budget_projected_surplus_per_cycle": money_str(budget_surplus) if budget_surplus is not None else None,
                "forecast_shortfall_warning": forecast_shortfall,
                "notes": str(g.get("notes") or ""),
            }
        )

    currencies_out: Dict[str, Any] = {}
    charts_out: Dict[str, Any] = {}
    all_ccys = sorted(set(by_ccy_goals) | set(spendable_map))
    if currency:
        all_ccys = [c for c in all_ccys if c == currency.upper()]

    for ccy in all_ccys:
        glist = sorted(by_ccy_goals.get(ccy, []), key=lambda x: (x["priority"], x["name"]))
        tot_target = q2(sum((q2(g["target_amount"]) for g in glist), D_ZERO))
        tot_alloc = q2(alloc_totals.get(ccy, D_ZERO))
        tot_rem = q2(sum((q2(g["remaining_amount"]) for g in glist), D_ZERO))
        cash = q2(cash_map.get(ccy, D_ZERO))
        held = q2(held_map.get(ccy, D_ZERO))
        spendable = max(D_ZERO, q2(spendable_map.get(ccy, D_ZERO)))
        unallocated_spendable = q2(spendable - tot_alloc)
        over_alloc = max(D_ZERO, q2(tot_alloc - spendable))

        currencies_out[ccy] = {
            "currency": ccy,
            "allocation_integrity": {
                "valid": over_alloc == D_ZERO,
                "active_cash_balance": money_str(cash),
                "held_funds_excluded": money_str(held),
                "available_spendable_balance": money_str(spendable),
                "total_allocated_to_goals": money_str(tot_alloc),
                "unallocated_spendable_balance": money_str(unallocated_spendable),
                "over_allocated_amount": money_str(over_alloc),
            },
            "totals": {
                "goal_count": len(glist),
                "total_target": money_str(tot_target),
                "total_allocated": money_str(tot_alloc),
                "total_remaining": money_str(tot_rem),
                "overall_progress_pct": str(pct(tot_alloc, tot_target)) if tot_target > D_ZERO else None,
            },
            "goals": glist,
        }

        charts_out[ccy] = {
            "savings_goal_progress": {
                "chart_type": "progress_bars",
                "title": f"Savings Goals Progress ({ccy})",
                "currency": ccy,
                "labels": [g["name"] for g in glist],
                "allocated_values": [g["allocated_amount"] for g in glist],
                "remaining_values": [g["remaining_amount"] for g in glist],
                "target_values": [g["target_amount"] for g in glist],
                "repriced_target_values": [g["repriced_target_amount"] for g in glist],
                "progress_pcts": [g["progress_pct"] for g in glist],
            }
        }

    return {
        "feature": "savings_goals",
        "as_of_date": as_of.isoformat(),
        "allocation_valid": alloc_ok,
        "allocation_errors": alloc_errors,
        "currencies": currencies_out,
        "charts": charts_out,
    }
