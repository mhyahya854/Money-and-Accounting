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
enforces strict non-double-allocation against verified spendable cash (excluding held funds,
unverified balances, and uncertain reimbursements), shares forecast-supported contribution
capacity across competing goals with cent-exact reconciliation, preserves stable identity and
unrelated fields on owner-approved updates under `ExecutionLock` + atomic writes, and validates
dated price quotes via Feature 4 without silently altering approved targets.

Upstream savings-goal / priority-allocation provenance (zero new runtime dependencies; zero floats):
- Reuses `compute_priority_budget_allocations()` and `BudgetAllocationRequest` already adapted in
  `actual_forecast_primitives.py` from Actual Budget (`https://github.com/actualbudget/actual`,
  commit `9f48aa39b69ba1c28b1b2124dfa689f04613e4df`, tag `v26.4.0-1266-g9f48aa39b`, MIT License,
  `Copyright James Long`, `LICENSE.txt` SHA-256
  `7DC7DF36807F0EE3AFCECADA87084A7E119C8AD74BB633A0190CADA67B6A871F` preserved verbatim in
  `actual_forecast_primitives.py`), alongside Feature 8's suffix-minimum dated advisory savings
  schedule (`budgeting.py::_allocate_advisory_savings`).
- Consulted Actual Budget's `packages/loot-core/src/server/budget/goal-template.ts`
  (`computeTemplates`, `distributeRemainder`, `dryRunCategoryTemplate`, expired-template handling)
  and `packages/loot-core/src/server/budget/category-template-context.ts`
  (`runTemplatesForPriority`, `runRemainder`, `runBy` deadline spacing, headroom limit caps).
  Actual Budget's binary floating-point rounding (`Math.round`), SQLite/AQL layer, and envelope
  spreadsheet state are intentionally omitted in favor of exact `Decimal` arithmetic, strict
  per-currency isolation, explicit owner approval, and verified offline config persistence.
"""

from __future__ import annotations

import copy
import heapq
from collections import defaultdict
from datetime import date, datetime
from decimal import Decimal
from typing import Any, Dict, List, Optional, Sequence, Tuple

from ..approvals import canonical_payload_digest
from ..constants import CLOSED_OBLIGATION_STATUSES
from ..html_proof import sha256_file
from ..models import ObligationRecord, format_obligation_status_text
from ..money import money_str
from ..paths import ProjectPaths, is_symlink_or_junction
from .actual_forecast_primitives import BudgetAllocationRequest, compute_priority_budget_allocations
from .dataset import (
    CLOSED_GOAL_STATUSES,
    D_ZERO,
    HELD_FUNDS_OBLIGATION_TYPES,
    IntelligenceDataset,
    ObligationPointInTimeState,
    PAYABLE_OBLIGATION_TYPES,
    RECEIVABLE_OBLIGATION_TYPES,
    SavingsGoalPointInTimeState,
    TxEntry,
    VALID_GOAL_STATUSES,
    evaluate_obligation_state_as_of,
    intelligence_config_path,
    load_intelligence_config,
    load_intelligence_dataset,
    normalize_goal_status,
    normalize_key,
    pct,
    q2,
    resolve_savings_goal_as_of,
    save_intelligence_config,
)
from .fava_primitives import ONE_DAY, slice_entry_dates
from .inflation import _ceil_money, _parse_iso_date_strict, validate_goal_inline_quote

_OBLIGATION_CATEGORY_LABEL = {
    "receivable_shared": "reimbursement_receivable",
    "subscription_shared": "shared_subscription_receivable",
    "loan_receivable": "loan_lent",
    "deposit_recoverable": "refundable_deposit_paid",
    "money_in_transit": "money_in_transit",
    "refund_pending": "pending_refund",
    "recovery_claim": "recovery_claim",
    "chargeback_claim": "chargeback_dispute",
    "insurance_claim_receivable": "insurance_claim",
    "payable_shared": "reimbursement_payable",
    "loan_payable": "loan_borrowed",
    "installment_payable": "installment_plan",
    "advance_held": "advance_held_for_others",
    "deposit_repayable": "refundable_deposit_held",
    "provisional_credit": "provisional_credit_held",
    "customer_prepayment": "customer_prepayment_held",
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
        **(
            {"capitalized_interest_amount": money_str(st.capitalized_interest_amount)}
            if st.capitalized_interest_amount > D_ZERO
            else {}
        ),
        **(
            {"non_cash_settled_amount": money_str(st.non_cash_settled_amount)}
            if st.non_cash_settled_amount > D_ZERO
            else {}
        ),
        **(
            {"overpayment_due_back": money_str(st.overpayment_due_back)}
            if st.overpayment_due_back > D_ZERO
            else {}
        ),
        **(
            {
                "disputed_amount": money_str(st.disputed_amount),
                "undisputed_remaining": money_str(max(D_ZERO, q2(st.remaining_amount - st.disputed_amount))),
                "disputed_item_ids": list(ob.disputed_item_ids),
            }
            if st.disputed_amount > D_ZERO
            else {}
        ),
        **({"rate_history": list(ob.rate_history)} if ob.rate_history else {}),
        **({"schedule_amendments": list(ob.schedule_amendments)} if ob.schedule_amendments else {}),
        **(
            {"unearned_forecast_interest": money_str(ob.unearned_forecast_interest)}
            if ob.unearned_forecast_interest is not None
            else {}
        ),
        **(
            {"revised_original_amount": money_str(ob.revised_original_amount)}
            if ob.revised_original_amount is not None
            else {}
        ),
        **({"policy_terms": ob.policy_terms} if ob.policy_terms else {}),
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

    # Surface Credit Card liabilities/credit balances & Bank overdrafts distinctly per currency (041-046, 049)
    acct_snap = dataset.currency_balance_snapshot(active_only=True, as_of_date=eff_as_of)
    for s_ccy, s_info in acct_snap.items():
        if ccy_filter and s_ccy != ccy_filter:
            continue
        if (
            s_info.get("credit_card_liability", D_ZERO) > D_ZERO
            or s_info.get("credit_card_credit_balance", D_ZERO) > D_ZERO
            or s_info.get("bank_overdraft_liability", D_ZERO) > D_ZERO
        ):
            _ensure_ccy(s_ccy)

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

        cc_liab = q2((acct_snap.get(ccy) or {}).get("credit_card_liability", D_ZERO))
        cc_cred = q2((acct_snap.get(ccy) or {}).get("credit_card_credit_balance", D_ZERO))
        od_liab = q2((acct_snap.get(ccy) or {}).get("bank_overdraft_liability", D_ZERO))

        currencies_out[ccy] = {
            "currency": ccy,
            "summary": {
                "owed_to_owner_open": money_str(owed_open),
                "owner_owes_open": money_str(owes_open),
                "held_funds_for_others_open": money_str(held_open),
                "credit_card_liabilities_open": money_str(cc_liab),
                "credit_card_credit_balance": money_str(cc_cred),
                "bank_overdraft_open": money_str(od_liab),
                "total_owner_liabilities_incl_accounts": money_str(q2(owes_open + cc_liab + od_liab)),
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


_MAX_GOAL_MUTATION_LOG = 500
_CLOSED_TIMESTAMP_KEYS = ("completed_on", "cancelled_on", "canceled_on", "archived_on", "ended_on")
_SYSTEM_MANAGED_GOAL_KEYS = frozenset(
    {
        "allocation_history",
        "goal_history",
        "quote_history",
        "updated_on",
        "allocated_on",
        "released_on",
        "fulfilled_allocated_amount",
    }
)
_GOAL_DATE_STAMP_KEYS = frozenset(
    {
        "confirmed_on",
        "created_on",
        "added_date",
        "completed_on",
        "cancelled_on",
        "canceled_on",
        "archived_on",
        "ended_on",
        "paused_on",
    }
)


def _json_safe_for_digest(val: Any) -> Any:
    """Normalize Decimal/date/datetime values deterministically for canonical digest hashing."""
    if isinstance(val, Decimal):
        return str(val)
    if isinstance(val, (date, datetime)):
        return val.isoformat()
    if isinstance(val, dict):
        return {str(k): _json_safe_for_digest(v) for k, v in val.items()}
    if isinstance(val, (list, tuple)):
        return [_json_safe_for_digest(v) for v in val]
    return val


def _parse_goal_priority(raw: Any, *, strict: bool = False) -> int:
    if raw is None or raw == "":
        return 1
    if isinstance(raw, bool):
        if strict:
            raise ValueError(f"Savings goal priority must be a non-negative integer, got {raw!r}.")
        return 1
    try:
        val = int(raw)
    except (TypeError, ValueError) as exc:
        if strict:
            raise ValueError(f"Savings goal priority must be a non-negative integer, got {raw!r}.") from exc
        return 1
    if val < 0:
        if strict:
            raise ValueError(f"Savings goal priority must be non-negative, got {val}.")
        return 1
    return val


def _parse_money_strict(raw: Any, field_name: str, gid: str) -> Decimal:
    if isinstance(raw, bool) or raw is None or (isinstance(raw, str) and not raw.strip()):
        raise ValueError(f"Savings goal '{gid}' {field_name} must be a valid monetary amount, got {raw!r}.")
    try:
        return q2(raw)
    except Exception as exc:
        raise ValueError(f"Savings goal '{gid}' {field_name} must be a valid monetary amount, got {raw!r}.") from exc


def validate_goal_allocations(
    goals: Sequence[Any],
    spendable_cash_by_ccy: Dict[str, Optional[Decimal]],
    *,
    balances_known_by_ccy: Optional[Dict[str, bool]] = None,
) -> Tuple[bool, List[str], Dict[str, Decimal]]:
    """Enforce that active earmarked savings across goals in any currency NEVER exceed verified spendable cash."""
    alloc_by_ccy: Dict[str, Decimal] = defaultdict(lambda: D_ZERO)
    seen_ids: set[str] = set()
    errors: List[str] = []

    for idx, g in enumerate(goals):
        if not isinstance(g, dict):
            errors.append(f"Savings goal entry at index {idx} must be a JSON object.")
            continue
        gid = str(g.get("goal_id") or normalize_key(g.get("name"))).strip()
        if not gid:
            errors.append("Savings goal missing 'goal_id' / 'name'.")
            continue
        if gid in seen_ids:
            errors.append(f"Duplicate savings goal_id '{gid}'.")
        seen_ids.add(gid)

        ccy = str(g.get("currency") or "").upper().strip()
        if not ccy or not (ccy.isascii() and ccy.isalpha() and len(ccy) >= 3):
            errors.append(f"Savings goal '{gid}' missing or invalid currency '{ccy}'.")
            continue

        status = normalize_goal_status(g.get("status"))
        if status not in VALID_GOAL_STATUSES:
            errors.append(f"Savings goal '{gid}' has invalid status '{status}'.")

        try:
            target = _parse_money_strict(g.get("target_amount"), "target_amount", gid)
            alloc = (
                _parse_money_strict(g.get("allocated_amount"), "allocated_amount", gid)
                if g.get("allocated_amount") not in (None, "")
                else D_ZERO
            )
        except ValueError as exc:
            errors.append(str(exc))
            continue

        if target <= D_ZERO:
            errors.append(f"Savings goal '{gid}' target_amount must be positive, got {target}.")
        if alloc < D_ZERO:
            errors.append(f"Savings goal '{gid}' allocated_amount cannot be negative, got {alloc}.")
        if alloc > target and not bool(g.get("allow_overfunding", False)):
            errors.append(f"Savings goal '{gid}' allocated_amount ({alloc}) exceeds target_amount ({target}).")

        if g.get("target_date") not in (None, "") and _parse_iso_date_strict(g.get("target_date")) is None:
            errors.append(f"Savings goal '{gid}' has invalid target_date {g.get('target_date')!r}.")

        try:
            _parse_goal_priority(g.get("priority"), strict=True)
        except ValueError as exc:
            errors.append(str(exc))

        if status in CLOSED_GOAL_STATUSES:
            if alloc > D_ZERO:
                errors.append(
                    f"Closed ({status}) savings goal '{gid}' still has unreleased allocated_amount "
                    f"({money_str(alloc)} {ccy}); explicitly release or reallocate earmarked funds."
                )
            continue

        alloc_by_ccy[ccy] = q2(alloc_by_ccy[ccy] + alloc)

    for ccy, total_alloc in sorted(alloc_by_ccy.items()):
        if total_alloc <= D_ZERO:
            continue
        raw_avail = spendable_cash_by_ccy.get(ccy)
        bal_known = (
            balances_known_by_ccy.get(ccy, raw_avail is not None)
            if balances_known_by_ccy is not None
            else (raw_avail is not None)
        )
        if not bal_known or raw_avail is None:
            errors.append(
                f"Over-allocation in {ccy}: total allocated savings ({money_str(total_alloc)} {ccy}) "
                f"cannot be confirmed because active {ccy} account balances are unknown/unverified "
                "(available verified spendable balance: 0.00)."
            )
            continue
        avail = max(D_ZERO, q2(raw_avail))
        if total_alloc > avail:
            errors.append(
                f"Over-allocation in {ccy}: total allocated savings ({money_str(total_alloc)} {ccy}) "
                f"exceeds available spendable balance ({money_str(avail)} {ccy}, excluding held funds). "
                "The same funds cannot be allocated to multiple goals."
            )
    return len(errors) == 0, errors, dict(alloc_by_ccy)


def _spendable_from_dataset(
    ds: Optional[IntelligenceDataset],
    *,
    as_of_date: Optional[date] = None,
    extra_ccys: Sequence[str] = (),
) -> Tuple[Dict[str, Optional[Decimal]], Dict[str, bool], Dict[str, Any], Dict[str, Decimal]]:
    if ds is None:
        return {c: None for c in extra_ccys}, {c: False for c in extra_ccys}, {}, {}
    bal_snap = ds.currency_balance_snapshot(active_only=True, as_of_date=as_of_date)
    held = ds.held_funds_by_currency(as_of_date=as_of_date)
    spendable: Dict[str, Optional[Decimal]] = {}
    bal_known: Dict[str, bool] = {}
    for c_k in sorted(set(bal_snap) | set(held) | set(extra_ccys)):
        snap = bal_snap.get(c_k)
        if snap and snap["balances_known"] and snap["total_verified_cash"] is not None:
            bal_known[c_k] = True
            spendable[c_k] = q2(snap["total_verified_cash"] - held.get(c_k, D_ZERO))
        else:
            bal_known[c_k] = False
            spendable[c_k] = None
    return spendable, bal_known, bal_snap, held


def _underfunded_gaps(
    alloc_map: Dict[str, Decimal],
    spendable: Dict[str, Optional[Decimal]],
    bal_known: Dict[str, bool],
) -> Dict[str, str]:
    gaps_out: Dict[str, str] = {}
    for c_k, tot_a in sorted(alloc_map.items()):
        if tot_a <= D_ZERO:
            continue
        f_sp = spendable.get(c_k)
        avail_c = max(D_ZERO, f_sp) if (bal_known.get(c_k) and f_sp is not None) else D_ZERO
        gap = max(D_ZERO, q2(tot_a - avail_c))
        if gap > D_ZERO:
            gaps_out[c_k] = money_str(gap)
    return gaps_out


def _latest_goal_event_date(g: Dict[str, Any]) -> Optional[date]:
    """Return the latest verified ISO date recorded across a goal's metadata and histories."""
    found: List[date] = []
    for k in (
        "confirmed_on",
        "created_on",
        "added_date",
        "allocated_on",
        "updated_on",
        "completed_on",
        "cancelled_on",
        "canceled_on",
        "archived_on",
        "ended_on",
        "paused_on",
        "released_on",
    ):
        d = _parse_iso_date_strict(g.get(k))
        if d is not None:
            found.append(d)
    for hist_key, date_keys in (
        ("goal_history", ("effective_date", "date")),
        ("allocation_history", ("date", "allocated_on")),
    ):
        raw_h = g.get(hist_key)
        if isinstance(raw_h, list):
            for item in raw_h:
                if not isinstance(item, dict):
                    continue
                for dk in date_keys:
                    d = _parse_iso_date_strict(item.get(dk))
                    if d is not None:
                        found.append(d)
                        break
    return max(found) if found else None


def _goal_state_snapshot(g: Dict[str, Any], *, effective_date: Optional[str], event: str) -> Dict[str, Any]:
    return {
        "effective_date": effective_date,
        "event": event,
        "name": g.get("name"),
        "target_amount": g.get("target_amount"),
        "target_date": g.get("target_date"),
        "planned_cycle_contribution": g.get("planned_cycle_contribution"),
        "priority": g.get("priority"),
        "status": g.get("status", "active"),
    }


def _goal_semantic_view(g: Dict[str, Any]) -> Dict[str, Any]:
    """Compare goal fields excluding append-only audit logs for idempotency detection."""
    return {
        k: v
        for k, v in g.items()
        if k not in ("allocation_history", "goal_history", "quote_history", "updated_on")
    }


def upsert_savings_goal(
    paths: ProjectPaths,
    dataset: Optional[IntelligenceDataset],
    goal: Dict[str, Any],
    *,
    approved: bool = False,
    expected_config_sha256: Optional[str] = None,
    effective_date: Optional[date | str] = None,
    release_earmark: bool = False,
    reallocate_to_goal_id: Optional[str] = None,
    reallocate_amount: Optional[Decimal | str] = None,
    request_id: Optional[str] = None,
) -> Dict[str, Any]:
    """Create or update an owner-defined savings goal in prospective config.

    Guarantees:
    - Explicit owner approval (`approved=True`).
    - Serialized under `ExecutionLock` + unresolved-recovery guard + atomic config write.
    - Fresh canonical balance verification & optional `expected_config_sha256` stale-snapshot guard.
    - Idempotent duplicate/replay protection (`request_id` + zero-delta no-op detection).
    - Preserves stable `goal_id`, immutable `currency`, `original_target_amount`, and all unrelated fields on update.
    - Validates new/changed price quotes via Feature 4 (requiring a verified date and preserving it).
    - Supports lifecycle transitions (`active`, `paused`, `completed`, `cancelled`, `archived`) and
      explicit release or same-currency atomic reallocation of earmarked funds.
    """
    if not approved:
        raise PermissionError("Saving or allocating a savings goal requires explicit owner approval (`approved=True`).")
    if not isinstance(goal, dict):
        raise ValueError("Savings goal payload must be a JSON object.")

    # Extract optional workflow control fields from kwargs or payload without leaking them into saved goal dict
    eff_expected_sha = expected_config_sha256 if expected_config_sha256 is not None else goal.get("expected_config_sha256")
    eff_release = bool(release_earmark or goal.get("release_earmark", False))
    eff_realloc_to = reallocate_to_goal_id if reallocate_to_goal_id is not None else goal.get("reallocate_to_goal_id")
    if eff_realloc_to is not None:
        eff_realloc_to = str(eff_realloc_to).strip() or None
    eff_realloc_amt_raw = reallocate_amount if reallocate_amount is not None else goal.get("reallocate_amount")
    eff_req_id = request_id if request_id is not None else goal.get("request_id")
    if eff_req_id is not None:
        eff_req_id = str(eff_req_id).strip() or None
    raw_eff_date = effective_date if effective_date is not None else goal.get("effective_date")
    parsed_raw_eff_d: Optional[date] = None
    if raw_eff_date not in (None, ""):
        parsed_raw_eff_d = _parse_iso_date_strict(raw_eff_date)
        if parsed_raw_eff_d is None:
            raise ValueError(f"Invalid effective_date {raw_eff_date!r}: expected ISO YYYY-MM-DD.")

    raw_gid = goal.get("goal_id")
    gid = str(raw_gid).strip() if raw_gid not in (None, "") else normalize_key(goal.get("name"))
    if not gid:
        raise ValueError("Savings goal requires a non-empty 'name' or 'goal_id'.")
    if any(ord(ch) < 32 for ch in gid):
        raise ValueError(f"Invalid savings goal_id {gid!r}: control characters are not allowed.")

    forbidden_sys_keys = sorted(k for k in goal.keys() if k in _SYSTEM_MANAGED_GOAL_KEYS)
    if forbidden_sys_keys:
        raise ValueError(
            f"Savings goal '{gid}' payload cannot directly overwrite system-managed audit fields: "
            f"{', '.join(forbidden_sys_keys)}."
        )

    explicit_date_stamps: Dict[str, Optional[str]] = {}
    for dk in _GOAL_DATE_STAMP_KEYS:
        if dk in goal:
            raw_dv = goal[dk]
            if raw_dv in (None, ""):
                explicit_date_stamps[dk] = None
            else:
                parsed_dv = _parse_iso_date_strict(raw_dv)
                if parsed_dv is None:
                    raise ValueError(f"Savings goal '{gid}' has invalid {dk} {raw_dv!r}: expected ISO YYYY-MM-DD.")
                explicit_date_stamps[dk] = parsed_dv.isoformat()

    req_digest: Optional[str] = None
    if eff_req_id is not None:
        req_digest = canonical_payload_digest(
            _json_safe_for_digest(
                {
                    "goal": {k: v for k, v in goal.items() if k not in ("expected_config_sha256", "request_id")},
                    "effective_date": parsed_raw_eff_d.isoformat() if parsed_raw_eff_d is not None else None,
                    "release_earmark": eff_release,
                    "reallocate_to_goal_id": eff_realloc_to,
                    "reallocate_amount": eff_realloc_amt_raw,
                }
            )
        )

    from ..recovery import ExecutionLock, assert_no_unresolved_recovery_state

    with ExecutionLock(paths.temporary_dir, owner_script="upsert_savings_goal", wait_timeout=5):
        assert_no_unresolved_recovery_state(paths, operation="upsert_savings_goal")

        cfg_path = intelligence_config_path(paths)
        if is_symlink_or_junction(cfg_path) or is_symlink_or_junction(cfg_path.parent):
            raise ValueError(f"Refusing to access intelligence config through symlink/junction: {cfg_path}")

        on_disk_sha = sha256_file(cfg_path) if cfg_path.exists() else None
        cfg = load_intelligence_config(paths)
        raw_goals_cfg = cfg.get("savings_goals")
        if raw_goals_cfg is None:
            raw_goals_cfg = []
        if not isinstance(raw_goals_cfg, list):
            raise ValueError("Malformed intelligence config: 'savings_goals' must be a list.")
        goals: List[Dict[str, Any]] = [copy.deepcopy(g) for g in raw_goals_cfg if isinstance(g, dict)]
        if len(goals) != len(raw_goals_cfg):
            raise ValueError("Malformed intelligence config: 'savings_goals' contains non-object entries.")

        # Idempotent replay detection by explicit request_id BEFORE stale-SHA rejection so an exact
        # retry after a post-commit crash (carrying the pre-commit expected_config_sha256) succeeds cleanly.
        mut_log = cfg.get("goal_mutation_log")
        mut_log_list: List[Dict[str, Any]] = list(mut_log) if isinstance(mut_log, list) else []
        matched_replay_entry: Optional[Dict[str, Any]] = None
        if eff_req_id is not None:
            for entry in reversed(mut_log_list):
                if isinstance(entry, dict) and entry.get("request_id") == eff_req_id:
                    if entry.get("digest") != req_digest:
                        raise ValueError(
                            f"Conflicting replay for request_id '{eff_req_id}': payload differs from the previously committed write."
                        )
                    matched_replay_entry = entry
                    break

        if matched_replay_entry is not None:
            if eff_expected_sha is not None:
                exp_s = str(eff_expected_sha).strip()
                has_prev_sha = "prev_config_sha256" in matched_replay_entry
                prev_s = str(matched_replay_entry.get("prev_config_sha256") or "").strip()
                if exp_s != (on_disk_sha or "") and (not has_prev_sha or exp_s != prev_s):
                    raise ValueError(
                        f"Stale intelligence config snapshot: expected SHA-256 '{eff_expected_sha}', "
                        f"found '{on_disk_sha or 'missing'}'. Reload config before saving."
                    )
        elif eff_expected_sha is not None and str(eff_expected_sha).strip() != (on_disk_sha or ""):
            raise ValueError(
                f"Stale intelligence config snapshot: expected SHA-256 '{eff_expected_sha}', "
                f"found '{on_disk_sha or 'missing'}'. Reload config before saving."
            )

        # Load fresh canonical dataset ONCE inside ExecutionLock when canonical registry exists
        fresh_ds: Optional[IntelligenceDataset] = None
        if paths.account_registry.exists():
            fresh_ds = load_intelligence_dataset(paths, as_of_date=None)
            if fresh_ds.scan_errors:
                raise ValueError(
                    "Cannot verify canonical spendable cash due to workbook errors: " + "; ".join(fresh_ds.scan_errors[:5])
                )
        eval_ds = fresh_ds if fresh_ds is not None else dataset

        if parsed_raw_eff_d is not None:
            eff_d = parsed_raw_eff_d
        elif fresh_ds is not None and fresh_ds.canonical_entries:
            eff_d = max(fresh_ds.as_of_date, dataset.as_of_date) if dataset is not None else fresh_ds.as_of_date
        elif dataset is not None:
            eff_d = dataset.as_of_date
        elif fresh_ds is not None:
            eff_d = fresh_ds.as_of_date
        else:
            eff_d = date.today()
        eff_date_str = eff_d.isoformat()

        if matched_replay_entry is not None:
            entry = matched_replay_entry
            matched_g = next(
                (
                    g
                    for g in goals
                    if str(g.get("goal_id") or normalize_key(g.get("name"))).strip() == gid
                ),
                None,
            )
            rep_sp, rep_bk, _, _ = _spendable_from_dataset(eval_ds)
            rep_ok, rep_errs, replay_allocs = validate_goal_allocations(
                goals, rep_sp, balances_known_by_ccy=rep_bk
            )
            rep_gaps = _underfunded_gaps(replay_allocs, rep_sp, rep_bk)
            rep_res: Dict[str, Any] = {
                "ok": True,
                "changed": False,
                "idempotent_replay": True,
                "goal": matched_g,
                "allocated_totals_by_currency": {k: money_str(v) for k, v in sorted(replay_allocs.items())},
                "allocation_valid": rep_ok and len(rep_gaps) == 0,
                "underfunded_gaps_by_currency": rep_gaps,
                "warnings": rep_errs if not rep_ok else [],
                "config_sha256": on_disk_sha,
                "config_path": paths.to_relative_posix(cfg_path),
            }
            rep_dest_id = entry.get("reallocate_to_goal_id")
            rep_move_amt = entry.get("reallocated_amount")
            if rep_dest_id and rep_move_amt:
                rep_res["reallocated_to_goal"] = next(
                    (
                        g
                        for g in goals
                        if str(g.get("goal_id") or normalize_key(g.get("name"))).strip() == rep_dest_id
                    ),
                    None,
                )
                rep_res["reallocated_amount"] = rep_move_amt
            return rep_res

        # Locate existing goal stably by goal_id
        existing_idx: Optional[int] = None
        for idx, g_item in enumerate(goals):
            cand_id = str(g_item.get("goal_id") or normalize_key(g_item.get("name"))).strip()
            if cand_id == gid:
                existing_idx = idx
                break
        existing: Optional[Dict[str, Any]] = copy.deepcopy(goals[existing_idx]) if existing_idx is not None else None
        is_update = existing is not None

        if is_update:
            assert existing is not None
            latest_src_d = _latest_goal_event_date(existing)
            if latest_src_d is not None and eff_d < latest_src_d:
                raise ValueError(
                    f"Cannot apply out-of-order update to savings goal '{gid}' with effective_date {eff_date_str} "
                    f"earlier than its latest recorded date ({latest_src_d.isoformat()})."
                )

        # Merge / preserve unrelated fields cleanly
        _control_keys = frozenset(
            {
                "expected_config_sha256",
                "release_earmark",
                "reallocate_to_goal_id",
                "reallocate_amount",
                "request_id",
                "effective_date",
            }
        )
        updated: Dict[str, Any] = copy.deepcopy(existing) if existing is not None else {}
        updated["goal_id"] = gid

        if is_update:
            assert existing is not None
            prev_ccy = str(existing.get("currency") or "").upper().strip()
            prev_target = _parse_money_strict(existing.get("target_amount"), "target_amount", gid)
            prev_orig_target = (
                _parse_money_strict(existing["original_target_amount"], "original_target_amount", gid)
                if existing.get("original_target_amount") not in (None, "")
                else prev_target
            )
            prev_alloc = (
                _parse_money_strict(existing.get("allocated_amount"), "allocated_amount", gid)
                if existing.get("allocated_amount") not in (None, "")
                else D_ZERO
            )
            prev_status = normalize_goal_status(existing.get("status"))
            prev_quote_amt = existing.get("current_quote_amount")
        else:
            prev_ccy = ""
            prev_target = D_ZERO
            prev_orig_target = D_ZERO
            prev_alloc = D_ZERO
            prev_status = "active"
            prev_quote_amt = None

        # Currency validation & strict immutability for any existing goal_id
        if "currency" in goal and goal["currency"] not in (None, ""):
            ccy = str(goal["currency"]).upper().strip()
        elif is_update and prev_ccy:
            ccy = prev_ccy
        else:
            raise ValueError(f"Savings goal '{gid}' requires a valid ISO 'currency'.")
        if not (ccy.isascii() and ccy.isalpha() and len(ccy) >= 3):
            raise ValueError(f"Savings goal '{gid}' has invalid currency {ccy!r}.")
        if is_update and prev_ccy and ccy != prev_ccy:
            raise ValueError(
                f"Cannot change currency of existing savings goal '{gid}' from {prev_ccy} to {ccy}; "
                "close this goal and create a new goal in the target currency instead."
            )
        updated["currency"] = ccy

        # Name (rename preserves goal_id and unrelated fields)
        if "name" in goal and goal["name"] not in (None, ""):
            updated["name"] = str(goal["name"]).strip()
        elif not updated.get("name"):
            updated["name"] = gid

        # Target amount (preserves original_target_amount on update)
        if "target_amount" in goal and goal["target_amount"] not in (None, ""):
            target = _parse_money_strict(goal["target_amount"], "target_amount", gid)
        elif is_update:
            target = prev_target
        else:
            raise ValueError(f"Savings goal '{gid}' requires a positive 'target_amount'.")
        if target <= D_ZERO:
            raise ValueError(f"Savings goal '{gid}' target_amount must be positive, got {target}.")
        updated["target_amount"] = money_str(target)

        if is_update:
            updated["original_target_amount"] = money_str(prev_orig_target)
        else:
            if goal.get("original_target_amount") not in (None, ""):
                ot = _parse_money_strict(goal["original_target_amount"], "original_target_amount", gid)
                if ot <= D_ZERO:
                    raise ValueError(f"Savings goal '{gid}' original_target_amount must be positive, got {ot}.")
                updated["original_target_amount"] = money_str(ot)
            else:
                updated["original_target_amount"] = money_str(target)

        # Target date (omitted -> preserve; None/"" -> clear)
        if "target_date" in goal:
            raw_td = goal["target_date"]
            if raw_td in (None, ""):
                updated["target_date"] = None
            else:
                td_p = _parse_iso_date_strict(raw_td)
                if td_p is None:
                    raise ValueError(f"Savings goal '{gid}' has invalid target_date {raw_td!r}: expected ISO YYYY-MM-DD.")
                updated["target_date"] = td_p.isoformat()
        elif not is_update:
            updated["target_date"] = None

        # Planned cycle contribution (omitted -> preserve; None/"" -> clear)
        if "planned_cycle_contribution" in goal:
            raw_pc = goal["planned_cycle_contribution"]
            if raw_pc in (None, ""):
                updated["planned_cycle_contribution"] = None
            else:
                pc_val = _parse_money_strict(raw_pc, "planned_cycle_contribution", gid)
                if pc_val <= D_ZERO:
                    raise ValueError(
                        f"Savings goal '{gid}' planned_cycle_contribution must be positive, got {pc_val}."
                    )
                updated["planned_cycle_contribution"] = money_str(pc_val)
        elif not is_update:
            updated["planned_cycle_contribution"] = None

        # Priority
        if "priority" in goal:
            updated["priority"] = _parse_goal_priority(goal["priority"], strict=True)
        elif not is_update:
            updated["priority"] = 1

        # Linked product key & notes
        if "linked_product_key" in goal:
            lpk = goal["linked_product_key"]
            updated["linked_product_key"] = str(lpk).strip() if lpk not in (None, "") else None
        elif not is_update:
            updated["linked_product_key"] = None

        if "notes" in goal:
            updated["notes"] = str(goal["notes"] or "")
        elif not is_update:
            updated["notes"] = ""

        # Apply validated creation-date metadata stamps if caller supplied them (must not post-date eff_d!)
        for ck in ("confirmed_on", "created_on", "added_date"):
            if ck in explicit_date_stamps:
                if explicit_date_stamps[ck] is None:
                    updated.pop(ck, None)
                else:
                    ck_d = date.fromisoformat(explicit_date_stamps[ck])
                    if ck_d > eff_d:
                        raise ValueError(
                            f"Savings goal '{gid}' {ck} ({explicit_date_stamps[ck]}) cannot be after effective_date ({eff_date_str})."
                        )
                    updated[ck] = explicit_date_stamps[ck]

        # Preserve any additional supported metadata fields provided in payload (country, variant, size, etc.)
        _handled_keys = (
            {
                "goal_id",
                "name",
                "currency",
                "target_amount",
                "original_target_amount",
                "allocated_amount",
                "target_date",
                "planned_cycle_contribution",
                "linked_product_key",
                "current_quote_amount",
                "current_quote_date",
                "quote_date",
                "priority",
                "notes",
                "status",
            }
            | _control_keys
            | _SYSTEM_MANAGED_GOAL_KEYS
            | _GOAL_DATE_STAMP_KEYS
        )
        for extra_k, extra_v in goal.items():
            if extra_k not in _handled_keys:
                updated[extra_k] = copy.deepcopy(extra_v)

        # Quote validation (Feature 4 strict rules: require verified date for new/changed quote and preserve it!)
        quote_touched = ("current_quote_amount" in goal) or ("current_quote_date" in goal) or ("quote_date" in goal)
        if quote_touched:
            raw_qa = goal["current_quote_amount"] if "current_quote_amount" in goal else updated.get("current_quote_amount")
            date_supplied = ("current_quote_date" in goal) or ("quote_date" in goal)
            if "current_quote_amount" in goal and raw_qa in (None, ""):
                updated["current_quote_amount"] = None
                updated["current_quote_date"] = None
                if is_update and prev_quote_amt not in (None, ""):
                    q_hist = list(updated.get("quote_history") or []) if isinstance(updated.get("quote_history"), list) else []
                    if not (
                        q_hist
                        and isinstance(q_hist[-1], dict)
                        and q_hist[-1].get("event") == "quote_cleared"
                        and q_hist[-1].get("quote_date") == eff_date_str
                    ):
                        q_hist.append({"quote_date": eff_date_str, "amount": None, "event": "quote_cleared"})
                    updated["quote_history"] = q_hist
            elif raw_qa not in (None, ""):
                qa_num = _parse_money_strict(raw_qa, "current_quote_amount", gid)
                if qa_num <= D_ZERO:
                    raise ValueError(
                        f"Savings goal '{gid}' current_quote_amount must be positive, got {qa_num}."
                    )
                amount_changed = (not is_update) or (
                    money_str(qa_num) != (str(prev_quote_amt) if prev_quote_amt not in (None, "") else None)
                )
                if date_supplied:
                    raw_qd = goal["current_quote_date"] if "current_quote_date" in goal else goal["quote_date"]
                elif amount_changed:
                    # Changed quote amount MUST provide an explicit verified date (never silently reuse stale prior date!)
                    raw_qd = None
                else:
                    raw_qd = updated.get("current_quote_date")
                quote_changed = amount_changed or date_supplied
                q_amt, q_dt, q_err = validate_goal_inline_quote(
                    qa_num,
                    raw_qd,
                    effective_cutoff=eff_d,
                    require_date=quote_changed,
                )
                if q_err == "missing_quote_date":
                    raise ValueError(
                        f"Savings goal '{gid}' requires a verified ISO 'current_quote_date' for new or updated price quotes."
                    )
                if q_err == "invalid_quote_date":
                    raise ValueError(
                        f"Savings goal '{gid}' has invalid current_quote_date {raw_qd!r}: expected ISO YYYY-MM-DD."
                    )
                if q_err == "future_dated_quote_excluded":
                    raise ValueError(
                        f"Savings goal '{gid}' current_quote_date ({q_dt.isoformat() if q_dt else raw_qd}) "
                        f"cannot be in the future beyond {eff_date_str}."
                    )
                assert q_amt is not None
                updated["current_quote_amount"] = money_str(q_amt)
                updated["current_quote_date"] = q_dt.isoformat() if q_dt is not None else None
                if q_dt is not None:
                    q_hist = list(updated.get("quote_history") or []) if isinstance(updated.get("quote_history"), list) else []
                    q_entry = {"quote_date": q_dt.isoformat(), "amount": money_str(q_amt), "source": "owner_supplied_quote"}
                    if not (
                        q_hist
                        and isinstance(q_hist[-1], dict)
                        and q_hist[-1].get("quote_date") == q_entry["quote_date"]
                        and q_hist[-1].get("amount") == q_entry["amount"]
                    ):
                        q_hist.append(q_entry)
                    updated["quote_history"] = q_hist
        elif not is_update:
            updated["current_quote_amount"] = None
            updated["current_quote_date"] = None

        # Lifecycle status & explicit release / reallocation handling
        if "status" in goal and goal["status"] not in (None, ""):
            new_status = normalize_goal_status(goal["status"])
        elif is_update:
            new_status = prev_status
        else:
            new_status = "active"
        if new_status not in VALID_GOAL_STATUSES:
            raise ValueError(
                f"Savings goal '{gid}' invalid status {new_status!r}; expected one of {sorted(VALID_GOAL_STATUSES)}."
            )
        updated["status"] = new_status

        # Determine requested allocation before/after reallocation & release
        explicit_alloc_passed = "allocated_amount" in goal and goal["allocated_amount"] not in (None, "")
        if explicit_alloc_passed:
            new_alloc = _parse_money_strict(goal["allocated_amount"], "allocated_amount", gid)
        elif is_update:
            new_alloc = prev_alloc
        else:
            new_alloc = D_ZERO
        if new_alloc < D_ZERO:
            raise ValueError(f"Savings goal '{gid}' allocated_amount cannot be negative, got {new_alloc}.")
        if eff_release and explicit_alloc_passed and new_alloc > D_ZERO:
            raise ValueError(
                f"Savings goal '{gid}' cannot combine 'release_earmark=True' with a positive 'allocated_amount' ({money_str(new_alloc)})."
            )

        realloc_dest_idx: Optional[int] = None
        realloc_dest_updated: Optional[Dict[str, Any]] = None
        move_amt = D_ZERO

        if eff_realloc_to is not None:
            if not is_update:
                raise ValueError(f"Cannot reallocate earmarked funds from non-existent savings goal '{gid}'.")
            if eff_realloc_to == gid:
                raise ValueError(f"Cannot reallocate savings goal '{gid}' to itself.")
            if explicit_alloc_passed:
                raise ValueError("Specify either explicit 'allocated_amount' or 'reallocate_to_goal_id', not both.")
            for d_i, d_item in enumerate(goals):
                if str(d_item.get("goal_id") or normalize_key(d_item.get("name"))).strip() == eff_realloc_to:
                    realloc_dest_idx = d_i
                    break
            if realloc_dest_idx is None:
                raise ValueError(f"Reallocation destination savings goal '{eff_realloc_to}' not found.")
            dest_orig = copy.deepcopy(goals[realloc_dest_idx])
            dest_ccy = str(dest_orig.get("currency") or "").upper().strip()
            if dest_ccy != ccy:
                raise ValueError(
                    f"Cross-currency reallocation forbidden: '{gid}' ({ccy}) cannot reallocate into '{eff_realloc_to}' ({dest_ccy})."
                )
            dest_status = normalize_goal_status(dest_orig.get("status"))
            if dest_status in CLOSED_GOAL_STATUSES:
                raise ValueError(
                    f"Cannot reallocate funds into closed ({dest_status}) savings goal '{eff_realloc_to}'."
                )
            latest_dest_d = _latest_goal_event_date(dest_orig)
            if latest_dest_d is not None and eff_d < latest_dest_d:
                raise ValueError(
                    f"Cannot reallocate into savings goal '{eff_realloc_to}' with effective_date {eff_date_str} "
                    f"earlier than destination's latest recorded date ({latest_dest_d.isoformat()})."
                )
            if eff_realloc_amt_raw not in (None, ""):
                move_amt = _parse_money_strict(eff_realloc_amt_raw, "reallocate_amount", gid)
            else:
                move_amt = prev_alloc
            if move_amt <= D_ZERO:
                raise ValueError(f"Reallocation amount must be positive, got {move_amt}.")
            if move_amt > prev_alloc:
                raise ValueError(
                    f"Cannot reallocate {money_str(move_amt)} {ccy} from '{gid}': "
                    f"only {money_str(prev_alloc)} {ccy} is currently earmarked."
                )
            dest_target = _parse_money_strict(dest_orig.get("target_amount"), "target_amount", eff_realloc_to)
            dest_prev_alloc = (
                _parse_money_strict(dest_orig.get("allocated_amount"), "allocated_amount", eff_realloc_to)
                if dest_orig.get("allocated_amount") not in (None, "")
                else D_ZERO
            )
            dest_new_alloc = q2(dest_prev_alloc + move_amt)
            if dest_new_alloc > dest_target and not bool(dest_orig.get("allow_overfunding", False)):
                raise ValueError(
                    f"Reallocating {money_str(move_amt)} {ccy} into '{eff_realloc_to}' would exceed "
                    f"destination target ({money_str(dest_new_alloc)} > {money_str(dest_target)})."
                )
            new_alloc = q2(prev_alloc - move_amt)
            dest_hist = list(dest_orig.get("allocation_history") or []) if isinstance(dest_orig.get("allocation_history"), list) else []
            if not dest_hist and dest_prev_alloc > D_ZERO:
                dest_hist.append(
                    {
                        "date": dest_orig.get("allocated_on"),
                        "amount": money_str(dest_prev_alloc),
                        "event": "legacy_prior_allocation",
                        "date_verified": dest_orig.get("allocated_on") is not None,
                    }
                )
            dest_hist.append(
                {
                    "date": eff_date_str,
                    "amount": money_str(move_amt),
                    "event": "reallocation_in",
                    "from_goal_id": gid,
                    "date_verified": True,
                }
            )
            dest_orig["allocated_amount"] = money_str(dest_new_alloc)
            dest_orig["allocated_on"] = eff_date_str
            dest_orig["allocation_history"] = dest_hist
            dest_orig["updated_on"] = eff_date_str
            realloc_dest_updated = dest_orig

        released_amt = D_ZERO
        if eff_release:
            released_amt = max(D_ZERO, q2(prev_alloc - move_amt))
            new_alloc = D_ZERO
            if released_amt > D_ZERO:
                updated["released_on"] = eff_date_str

        if new_status in CLOSED_GOAL_STATUSES and new_alloc > D_ZERO:
            raise ValueError(
                f"Transitioning savings goal '{gid}' to '{new_status}' while {money_str(new_alloc)} {ccy} "
                "remains earmarked requires explicit release (`release_earmark=True` or `allocated_amount='0.00'`) "
                "or full reallocation (`reallocate_to_goal_id`)."
            )

        # Lifecycle timestamp management: clear stale terminal/paused timestamps on transitions!
        if new_status == "active":
            for k in _CLOSED_TIMESTAMP_KEYS:
                updated.pop(k, None)
            updated.pop("paused_on", None)
            updated.pop("fulfilled_allocated_amount", None)
        elif new_status == "paused":
            for k in _CLOSED_TIMESTAMP_KEYS:
                updated.pop(k, None)
            updated.pop("fulfilled_allocated_amount", None)
            if "paused_on" in explicit_date_stamps and explicit_date_stamps["paused_on"] is not None:
                updated["paused_on"] = explicit_date_stamps["paused_on"]
            elif not is_update or prev_status != "paused":
                updated["paused_on"] = eff_date_str
        elif new_status == "completed":
            for k in ("cancelled_on", "canceled_on", "archived_on", "ended_on", "paused_on"):
                updated.pop(k, None)
            if "completed_on" in explicit_date_stamps and explicit_date_stamps["completed_on"] is not None:
                updated["completed_on"] = explicit_date_stamps["completed_on"]
            elif not is_update or prev_status != "completed":
                updated["completed_on"] = eff_date_str
            if (not is_update or prev_status != "completed") and prev_alloc > D_ZERO:
                updated["fulfilled_allocated_amount"] = money_str(prev_alloc)
        elif new_status == "cancelled":
            for k in ("completed_on", "canceled_on", "archived_on", "ended_on", "paused_on", "fulfilled_allocated_amount"):
                updated.pop(k, None)
            exp_canc = explicit_date_stamps.get("cancelled_on") or explicit_date_stamps.get("canceled_on")
            if exp_canc is not None:
                updated["cancelled_on"] = exp_canc
            elif not is_update or prev_status != "cancelled":
                updated["cancelled_on"] = eff_date_str
        elif new_status == "archived":
            for k in ("completed_on", "cancelled_on", "canceled_on", "ended_on", "paused_on", "fulfilled_allocated_amount"):
                updated.pop(k, None)
            exp_arch = explicit_date_stamps.get("archived_on") or explicit_date_stamps.get("ended_on")
            if exp_arch is not None:
                updated["archived_on"] = exp_arch
            elif not is_update or prev_status != "archived":
                updated["archived_on"] = eff_date_str

        updated["allocated_amount"] = money_str(new_alloc)

        # Idempotent zero-change detection on updates (avoids duplicate history entries and redundant disk writes)
        if is_update and realloc_dest_updated is None and _goal_semantic_view(updated) == _goal_semantic_view(existing):
            cur_sp, cur_bk, _, _ = _spendable_from_dataset(eval_ds, extra_ccys=(ccy,))
            cur_ok, cur_errs, cur_allocs = validate_goal_allocations(goals, cur_sp, balances_known_by_ccy=cur_bk)
            cur_gaps = _underfunded_gaps(cur_allocs, cur_sp, cur_bk)
            return {
                "ok": True,
                "changed": False,
                "idempotent_replay": True,
                "goal": existing,
                "allocated_totals_by_currency": {k: money_str(v) for k, v in sorted(cur_allocs.items())},
                "allocation_valid": cur_ok and len(cur_gaps) == 0,
                "underfunded_gaps_by_currency": cur_gaps,
                "warnings": cur_errs if not cur_ok else [],
                "config_sha256": on_disk_sha,
                "config_path": paths.to_relative_posix(cfg_path),
            }

        # Record dated allocation_history & goal_history (preserving legacy undated prior state honestly!)
        if not is_update:
            init_created_str = (
                updated.get("confirmed_on") or updated.get("created_on") or updated.get("added_date") or eff_date_str
            )
            updated["confirmed_on"] = updated.get("confirmed_on") or init_created_str
            if new_alloc > D_ZERO:
                updated["allocated_on"] = eff_date_str
                updated["allocation_history"] = [
                    {
                        "date": eff_date_str,
                        "amount": money_str(new_alloc),
                        "event": "initial_allocation",
                        "date_verified": True,
                    }
                ]
            else:
                updated["allocation_history"] = []
            updated["goal_history"] = [_goal_state_snapshot(updated, effective_date=init_created_str, event="created")]
        else:
            assert existing is not None
            if new_alloc != prev_alloc or move_amt > D_ZERO or released_amt > D_ZERO:
                a_hist = list(existing.get("allocation_history") or []) if isinstance(existing.get("allocation_history"), list) else []
                if not a_hist and prev_alloc > D_ZERO:
                    a_hist.append(
                        {
                            "date": existing.get("allocated_on"),
                            "amount": money_str(prev_alloc),
                            "event": "legacy_prior_allocation",
                            "date_verified": existing.get("allocated_on") is not None,
                        }
                    )
                if move_amt > D_ZERO:
                    a_hist.append(
                        {
                            "date": eff_date_str,
                            "amount": money_str(-move_amt),
                            "event": "reallocation_out",
                            "to_goal_id": eff_realloc_to,
                            "date_verified": True,
                        }
                    )
                if released_amt > D_ZERO:
                    a_hist.append(
                        {
                            "date": eff_date_str,
                            "amount": money_str(-released_amt),
                            "event": "completed_release" if new_status == "completed" else "earmark_release",
                            "date_verified": True,
                        }
                    )
                elif move_amt == D_ZERO:
                    delta = q2(new_alloc - prev_alloc)
                    if delta != D_ZERO:
                        a_hist.append(
                            {
                                "date": eff_date_str,
                                "amount": money_str(delta),
                                "event": "allocation_increase" if delta > D_ZERO else "allocation_release",
                                "date_verified": True,
                            }
                        )
                updated["allocation_history"] = a_hist
                updated["allocated_on"] = eff_date_str

            tracked_term_keys = ("name", "target_amount", "target_date", "planned_cycle_contribution", "priority", "status")
            if any(updated.get(k) != existing.get(k) for k in tracked_term_keys):
                g_hist = list(existing.get("goal_history") or []) if isinstance(existing.get("goal_history"), list) else []
                if not g_hist:
                    prior_d = existing.get("confirmed_on") or existing.get("created_on") or existing.get("added_date")
                    g_hist.append(
                        _goal_state_snapshot(
                            existing,
                            effective_date=str(prior_d) if prior_d else None,
                            event="legacy_prior_state" if not prior_d else "initial_state",
                        )
                    )
                g_hist.append(_goal_state_snapshot(updated, effective_date=eff_date_str, event="updated"))
                updated["goal_history"] = g_hist

        updated["updated_on"] = eff_date_str

        # Compute previous per-currency totals BEFORE mutation
        _, _, prev_alloc_by_ccy = validate_goal_allocations(goals, {})
        candidate_goals = list(goals)
        if existing_idx is not None:
            candidate_goals[existing_idx] = updated
        else:
            candidate_goals.append(updated)
        if realloc_dest_idx is not None and realloc_dest_updated is not None:
            candidate_goals[realloc_dest_idx] = realloc_dest_updated

        # Fresh canonical spendable cash verification INSIDE ExecutionLock!
        fresh_spendable, fresh_bal_known, _, _ = _spendable_from_dataset(eval_ds, extra_ccys=(ccy,))

        # Detect stale caller dataset when allocation increases in affected currency
        alloc_increased_any = (new_alloc > prev_alloc) or (move_amt > D_ZERO)
        if fresh_ds is not None and dataset is not None and alloc_increased_any:
            caller_sp_map, caller_bk_map, _, _ = _spendable_from_dataset(dataset, extra_ccys=(ccy,))
            c_sp = caller_sp_map.get(ccy) if caller_bk_map.get(ccy) else None
            f_sp = fresh_spendable.get(ccy)
            if c_sp != f_sp and (f_sp is None or (c_sp is not None and f_sp < c_sp)):
                _, cand_errs, _ = validate_goal_allocations(
                    candidate_goals, fresh_spendable, balances_known_by_ccy=fresh_bal_known
                )
                extra = f" ({'; '.join(cand_errs)})" if cand_errs else ""
                raise ValueError(
                    f"Stale canonical snapshot for {ccy}: dataset spendable was "
                    f"{money_str(c_sp) if c_sp is not None else 'Unknown'}, current canonical spendable is "
                    f"{money_str(f_sp) if f_sp is not None else 'Unknown'}.{extra} Reload dataset before allocating."
                )

        # Prevent backdating an allocation increase using cash that only arrived AFTER eff_d
        if eval_ds is not None and alloc_increased_any and eff_d < eval_ds.as_of_date:
            bd_sp, bd_bk, _, _ = _spendable_from_dataset(eval_ds, as_of_date=eff_d, extra_ccys=(ccy,))
            bd_active_dicts: List[Dict[str, Any]] = []
            for cg_i, cg in enumerate(candidate_goals):
                st_bd, sk_bd, iss_bd = resolve_savings_goal_as_of(
                    cg, idx=cg_i, eff_as_of=eff_d, snapshot_as_of=eval_ds.as_of_date
                )
                if sk_bd is None and iss_bd is None and st_bd is not None and st_bd.earmark_active:
                    bd_active_dicts.append(
                        {
                            "goal_id": st_bd.goal_id,
                            "name": st_bd.name,
                            "currency": st_bd.currency,
                            "target_amount": money_str(st_bd.target_amount),
                            "allocated_amount": money_str(st_bd.allocated_amount),
                            "target_date": st_bd.target_date,
                            "priority": st_bd.priority,
                            "status": st_bd.lifecycle_status,
                            "allow_overfunding": st_bd.allow_overfunding,
                        }
                    )
            bd_ok, bd_errs, _ = validate_goal_allocations(bd_active_dicts, bd_sp, balances_known_by_ccy=bd_bk)
            if not bd_ok:
                ccy_bd_errs = [e for e in bd_errs if f"Over-allocation in {ccy}:" in e]
                if ccy_bd_errs:
                    raise ValueError(
                        f"Cannot backdate savings allocation to {eff_date_str}: " + "; ".join(ccy_bd_errs)
                    )

        ok, errs, alloc_map = validate_goal_allocations(
            candidate_goals, fresh_spendable, balances_known_by_ccy=fresh_bal_known
        )
        # Allow strict earmark reductions/releases, metadata edits, or writes in OTHER currencies
        # when a currency is already underfunded so the owner is never deadlocked out of reviewing/fixing gaps.
        write_warnings: List[str] = []
        if not ok:
            fatal_errs: List[str] = []
            for err in errs:
                if err.startswith("Over-allocation in "):
                    err_ccy = err[len("Over-allocation in ") :].split(":", 1)[0].strip()
                    prev_tot = prev_alloc_by_ccy.get(err_ccy, D_ZERO)
                    new_tot = alloc_map.get(err_ccy, D_ZERO)
                    ccy_increased = (err_ccy == ccy) and alloc_increased_any
                    if (not ccy_increased) and (new_tot < prev_tot or (new_tot == prev_tot and prev_tot > D_ZERO)):
                        write_warnings.append(err)
                        continue
                fatal_errs.append(err)
            if fatal_errs:
                raise ValueError("Savings goal validation failed: " + "; ".join(fatal_errs))

        cfg["savings_goals"] = candidate_goals
        if eff_req_id is not None:
            mut_log_list.append(
                {
                    "request_id": eff_req_id,
                    "digest": req_digest,
                    "goal_id": gid,
                    "effective_date": eff_date_str,
                    "prev_config_sha256": on_disk_sha,
                    "reallocate_to_goal_id": eff_realloc_to if realloc_dest_updated is not None else None,
                    "reallocated_amount": money_str(move_amt) if realloc_dest_updated is not None else None,
                }
            )
            cfg["goal_mutation_log"] = mut_log_list[-_MAX_GOAL_MUTATION_LOG:]

        cfg_path = save_intelligence_config(paths, cfg)
        new_sha = sha256_file(cfg_path)
        gaps_out = _underfunded_gaps(alloc_map, fresh_spendable, fresh_bal_known)

        res: Dict[str, Any] = {
            "ok": True,
            "changed": True,
            "idempotent_replay": False,
            "goal": updated,
            "allocated_totals_by_currency": {k: money_str(v) for k, v in sorted(alloc_map.items())},
            "allocation_valid": len(gaps_out) == 0,
            "underfunded_gaps_by_currency": gaps_out,
            "warnings": write_warnings,
            "config_sha256": new_sha,
            "config_path": paths.to_relative_posix(cfg_path),
        }
        if realloc_dest_updated is not None:
            res["reallocated_to_goal"] = realloc_dest_updated
            res["reallocated_amount"] = money_str(move_amt)
        return res


def _accept_feature_report(
    rep: Optional[Dict[str, Any]],
    *,
    expected_feature: str,
    name: str,
    eff_as_of: date,
    ccy_filter: Optional[str],
    warnings: List[str],
    date_field: str = "as_of_date",
    allowed_statuses: Tuple[Optional[str], ...] = (None, "ok"),
    reject_scope_keys: Tuple[str, ...] = (),
    expected_country: Optional[str] = None,
    expected_horizon_cycles: Optional[int] = None,
    expected_horizon_days: Optional[int] = None,
    required_ccys: Optional[set[str]] = None,
) -> Optional[Dict[str, Any]]:
    """Validate caller-supplied Feature 4/5/8 report for cutoff, status, scope, and horizon compatibility."""
    if rep is None:
        return None
    if not isinstance(rep, dict) or rep.get("feature") != expected_feature or rep.get("status") not in allowed_statuses:
        warnings.append(f"Rejected caller-supplied {name} with incompatible feature/status; recomputing.")
        return None
    rd = _parse_iso_date_strict(rep.get(date_field) or rep.get("as_of_date"))
    if rd is None or rd != eff_as_of:
        warnings.append(
            f"Rejected caller-supplied {name} (as_of={rd.isoformat() if rd else 'missing'} != {eff_as_of.isoformat()}); "
            "recomputing strictly as of cutoff."
        )
        return None
    filt = rep.get("filters") or rep.get("filters_applied") or {}
    if isinstance(filt, dict):
        if reject_scope_keys:
            matched = [k for k in reject_scope_keys if filt.get(k) not in (None, "")]
            if matched:
                warnings.append(f"Rejected scope-filtered {name} ({', '.join(matched)}); recomputing.")
                return None
        rep_ccy = str(filt.get("currency") or "").strip().upper() or None
        if rep_ccy is not None and (ccy_filter is None or rep_ccy != ccy_filter):
            warnings.append(
                f"Rejected currency-scoped {name} (currency={rep_ccy}, requested={ccy_filter or 'all'}); recomputing."
            )
            return None
        if "country" in filt:
            rep_ctry = str(filt.get("country") or "").strip().lower() or None
            req_ctry = str(expected_country or "").strip().lower() or None
            if rep_ctry != req_ctry:
                warnings.append(
                    f"Rejected country-scoped {name} (country={filt.get('country')!r}, requested={expected_country!r}); recomputing."
                )
                return None
        if expected_feature == "financial_forecasting":
            if expected_horizon_cycles is not None and "horizon_cycles" in filt and filt.get("horizon_cycles") != expected_horizon_cycles:
                warnings.append(
                    f"Rejected {name} with mismatched horizon_cycles ({filt.get('horizon_cycles')} != {expected_horizon_cycles}); recomputing."
                )
                return None
            if "horizon_days" in filt and filt.get("horizon_days") != expected_horizon_days:
                warnings.append(
                    f"Rejected {name} with mismatched horizon_days ({filt.get('horizon_days')} != {expected_horizon_days}); recomputing."
                )
                return None
    if required_ccys and expected_feature == "financial_forecasting":
        rep_ccys = set((rep.get("currencies") or {}).keys())
        missing = required_ccys - rep_ccys
        if missing:
            warnings.append(
                f"Rejected {name} missing requested currency/currencies ({', '.join(sorted(missing))}); recomputing."
            )
            return None
    return rep


def _held_and_uncertain_receivables_as_of(
    dataset: IntelligenceDataset, eff_as_of: date
) -> Tuple[Dict[str, Decimal], Dict[str, Tuple[Decimal, int]]]:
    """Single-pass read-only aggregation of held third-party funds AND open uncertain receivables <= eff_as_of."""
    entries = (
        dataset.canonical_entries
        if eff_as_of >= dataset.as_of_date
        else slice_entry_dates(dataset.canonical_entries, None, eff_as_of + ONE_DAY if eff_as_of < date.max else None)
    )
    held_totals: Dict[str, Decimal] = defaultdict(lambda: D_ZERO)
    recv_totals: Dict[str, Decimal] = defaultdict(lambda: D_ZERO)
    recv_counts: Dict[str, int] = defaultdict(int)
    for e in entries:
        if not e.tx.obligations:
            continue
        for ob in e.tx.obligations:
            is_held = ob.obligation_type in HELD_FUNDS_OBLIGATION_TYPES
            is_recv = ob.obligation_type in RECEIVABLE_OBLIGATION_TYPES
            if not (is_held or is_recv):
                continue
            st = evaluate_obligation_state_as_of(
                ob, eff_as_of, dataset.as_of_date, snapshot_as_of=dataset.canonical_snapshot_date
            )
            if st.status not in CLOSED_OBLIGATION_STATUSES and st.remaining_amount > D_ZERO:
                c = ob.currency.upper()
                if is_held:
                    held_totals[c] = q2(held_totals[c] + st.remaining_amount)
                else:
                    recv_totals[c] = q2(recv_totals[c] + st.remaining_amount)
                    recv_counts[c] += 1
    return (
        {c: q2(v) for c, v in held_totals.items()},
        {c: (q2(recv_totals[c]), recv_counts[c]) for c in recv_totals},
    )


def _extract_dated_opportunities(
    ff_ccy: Optional[Dict[str, Any]],
) -> Tuple[List[Dict[str, Any]], Optional[date], Optional[Decimal], Optional[Decimal], Decimal, bool]:
    """Extract conservative dated contribution opportunities from Feature 8 (excluding uncertain reimbursements).

    Returns `(opportunities, horizon_end_date, conservative_total_cap, expected_total_cap,
    uncertain_reimb_excluded, forecast_shortfall)`.
    """
    if not isinstance(ff_ccy, dict):
        return [], None, None, None, D_ZERO, False

    ff_status = ff_ccy.get("status")
    sched = ff_ccy.get("advisory_savings_schedule")
    if isinstance(sched, dict):
        h_end = _parse_iso_date_strict(sched.get("horizon_end_date"))
        cons_opps = list(sched.get("conservative_opportunities") or [])
        unc_excl = q2(sched.get("uncertain_receipts_excluded_in_conservative") or D_ZERO)
        cons_tot = (
            q2(sched["conservative_total_safe_capacity"])
            if sched.get("conservative_total_safe_capacity") not in (None, "")
            else None
        )
        exp_tot = (
            q2(sched["expected_total_safe_capacity"])
            if sched.get("expected_total_safe_capacity") not in (None, "")
            else None
        )
        exp_sc = (ff_ccy.get("scenarios") or {}).get("expected") or {}
        fc_shortfall = bool(exp_sc.get("shortfall_date")) or bool(sched.get("conservative_shortfall_date"))
        return cons_opps, h_end, cons_tot, exp_tot, unc_excl, fc_shortfall

    # Backwards-compatible extraction for caller-mocked Feature 8 reports lacking advisory_savings_schedule
    if ff_status != "ok":
        return [], None, None, None, D_ZERO, False
    exp_sc = (ff_ccy.get("scenarios") or {}).get("expected") or {}
    h_end = _parse_iso_date_strict(ff_ccy.get("horizon_end_date"))
    proj_pts = [p for p in (exp_sc.get("projection") or []) if p.get("data_kind") == "forecast"]
    opps: List[Dict[str, Any]] = []
    if proj_pts:
        floors: List[Decimal] = [D_ZERO] * len(proj_pts)
        cur = min(
            q2(proj_pts[-1].get("ending_balance") or D_ZERO),
            q2(proj_pts[-1].get("intra_cycle_delayed_income_trough") or proj_pts[-1].get("ending_balance") or D_ZERO),
        )
        floors[-1] = max(D_ZERO, cur)
        for i in range(len(proj_pts) - 2, -1, -1):
            v = min(
                q2(proj_pts[i].get("ending_balance") or D_ZERO),
                q2(proj_pts[i].get("intra_cycle_delayed_income_trough") or proj_pts[i].get("ending_balance") or D_ZERO),
            )
            if v < cur:
                cur = v
            floors[i] = max(D_ZERO, cur)
        prev_f = D_ZERO
        for i, pt in enumerate(proj_pts):
            inc = max(D_ZERO, q2(floors[i] - prev_f))
            prev_f = q2(prev_f + inc)
            opps.append(
                {
                    "cycle_index": int(pt.get("cycle_index") or (i + 1)),
                    "label": str(pt.get("label") or f"Cycle {i + 1}"),
                    "start_date": pt.get("start_date"),
                    "contribution_date": pt.get("date"),
                    "boundary_is_confirmed": bool(pt.get("boundary_is_confirmed", False)),
                    "safe_capacity_floor": money_str(floors[i]),
                    "incremental_safe_capacity": money_str(inc),
                }
            )
        if h_end is None:
            h_end = _parse_iso_date_strict(proj_pts[-1].get("date"))
    tot_cap = (
        q2(exp_sc["projected_savings_contribution_capacity"])
        if exp_sc.get("projected_savings_contribution_capacity") not in (None, "")
        else (q2(opps[-1]["safe_capacity_floor"]) if opps else D_ZERO)
    )
    return opps, h_end, tot_cap, tot_cap, D_ZERO, bool(exp_sc.get("shortfall_date"))


def _sum_contributions_by_date(events: Sequence[Dict[str, Any]], deadline: date) -> Decimal:
    return q2(sum((q2(ev["amount"]) for ev in events if date.fromisoformat(ev["date"]) <= deadline), D_ZERO))


def _build_sim_pool_result(
    *,
    sim_rem: Dict[str, Decimal],
    tot_feas: Dict[str, Decimal],
    tot_unfunded: Dict[str, Decimal],
    next_feas: Dict[str, Optional[Decimal]],
    comp_date: Dict[str, Optional[date]],
    comp_cycles: Dict[str, Optional[int]],
    partial_final: Dict[str, bool],
    contrib_events: Dict[str, List[Dict[str, Any]]],
    basis_used: Dict[str, str],
    opp_dates: List[date],
    opp_ledger: List[Dict[str, Any]],
    tot_alloc_all: Decimal,
    final_safe_cap: Optional[Decimal],
    all_opp_ok: bool,
    horizon_ok: bool,
    per_goal_ok: bool,
) -> Dict[str, Any]:
    return {
        "remaining_at_horizon_end": sim_rem,
        "feasible_in_horizon": tot_feas,
        "unfunded_planned_in_horizon": tot_unfunded,
        "feasible_next_contribution": next_feas,
        "projected_completion_date": comp_date,
        "projected_completion_cycles": comp_cycles,
        "partial_final_contribution": partial_final,
        "contribution_events": contrib_events,
        "contribution_basis_used": basis_used,
        "opportunity_dates": opp_dates,
        "opportunity_ledger": opp_ledger,
        "total_feasible_allocated": tot_alloc_all,
        "total_safe_capacity": final_safe_cap,
        "per_opportunity_within_capacity": all_opp_ok,
        "horizon_total_within_safe_capacity": horizon_ok,
        "per_goal_reconciled": per_goal_ok,
    }


def _simulate_shared_goal_pool(
    *,
    eligible_goals: Sequence[SavingsGoalPointInTimeState],
    remaining_by_gid: Dict[str, Decimal],
    opportunities: Sequence[Dict[str, Any]],
    balances_known: bool,
) -> Dict[str, Any]:
    """Share dated safe capacity across eligible active goals via `compute_priority_budget_allocations`.

    Stage 1 funds explicit `planned_cycle_contribution` requests in priority order.
    Stage 2 shares ONLY leftover capacity across unplanned active goals in priority order.
    Guarantees cent-exact reconciliation at every opportunity and across the whole horizon.
    """
    ordered = sorted(eligible_goals, key=lambda g: (g.priority, g.name, g.goal_id))
    sim_rem: Dict[str, Decimal] = {g.goal_id: max(D_ZERO, q2(remaining_by_gid.get(g.goal_id, D_ZERO))) for g in ordered}
    tot_feas: Dict[str, Decimal] = {g.goal_id: D_ZERO for g in ordered}
    tot_unfunded: Dict[str, Decimal] = {g.goal_id: D_ZERO for g in ordered}
    next_feas: Dict[str, Optional[Decimal]] = {g.goal_id: (D_ZERO if balances_known else None) for g in ordered}
    comp_date: Dict[str, Optional[date]] = {g.goal_id: None for g in ordered}
    comp_cycles: Dict[str, Optional[int]] = {g.goal_id: None for g in ordered}
    partial_final: Dict[str, bool] = {g.goal_id: False for g in ordered}
    contrib_events: Dict[str, List[Dict[str, Any]]] = {g.goal_id: [] for g in ordered}
    basis_used: Dict[str, str] = {}
    for g in ordered:
        if g.planned_cycle_contribution is not None and g.planned_cycle_contribution > D_ZERO:
            basis_used[g.goal_id] = "forecast_shared_planned_priority" if balances_known else "owner_planned_unverified_balance"
        else:
            basis_used[g.goal_id] = "forecast_shared_unplanned_surplus" if balances_known else "none_specified"

    parsed_opps: List[Tuple[date, Optional[Decimal], Dict[str, Any]]] = []
    for opp in opportunities:
        od = _parse_iso_date_strict(opp.get("contribution_date") or opp.get("date"))
        if od is None:
            continue
        raw_fl = opp.get("safe_capacity_floor")
        fl_val = max(D_ZERO, q2(raw_fl)) if (balances_known and raw_fl not in (None, "")) else None
        parsed_opps.append((od, fl_val, opp))

    if not balances_known or not parsed_opps or all(fl is None for _, fl, _ in parsed_opps):
        return _build_sim_pool_result(
            sim_rem=sim_rem, tot_feas=tot_feas, tot_unfunded=tot_unfunded, next_feas=next_feas,
            comp_date=comp_date, comp_cycles=comp_cycles, partial_final=partial_final,
            contrib_events=contrib_events, basis_used=basis_used,
            opp_dates=[od for od, _, _ in parsed_opps], opp_ledger=[],
            tot_alloc_all=D_ZERO, final_safe_cap=None, all_opp_ok=True, horizon_ok=True, per_goal_ok=True,
        )

    cum_used = D_ZERO
    opp_ledger: List[Dict[str, Any]] = []
    all_opp_ok = True

    for opp_idx, (opp_d, fl_val, opp_meta) in enumerate(parsed_opps):
        floor_k = fl_val if fl_val is not None else D_ZERO
        pool_k = max(D_ZERO, q2(floor_k - cum_used))
        step_alloc_by_gid: Dict[str, Decimal] = {}

        # Stage 1: Explicitly planned contributions (priority-ordered, capped by remaining target)
        planned_reqs: List[BudgetAllocationRequest] = [
            BudgetAllocationRequest(
                item_id=g.goal_id,
                priority=g.priority,
                requested_amount=min(g.planned_cycle_contribution, sim_rem[g.goal_id]),
                limit_amount=sim_rem[g.goal_id],
            )
            for g in ordered
            if sim_rem[g.goal_id] > D_ZERO
            and g.planned_cycle_contribution is not None
            and g.planned_cycle_contribution > D_ZERO
        ]
        if planned_reqs:
            res1 = compute_priority_budget_allocations(planned_reqs, pool_k)
            for it in res1.items:
                if it.total_allocated > D_ZERO:
                    step_alloc_by_gid[it.item_id] = it.total_allocated
                    sim_rem[it.item_id] = max(D_ZERO, q2(sim_rem[it.item_id] - it.total_allocated))
                    tot_feas[it.item_id] = q2(tot_feas[it.item_id] + it.total_allocated)
                if it.unfunded_shortfall > D_ZERO:
                    tot_unfunded[it.item_id] = q2(tot_unfunded[it.item_id] + it.unfunded_shortfall)
            stage1_used = res1.total_allocated
        else:
            stage1_used = D_ZERO

        # Stage 2: Leftover capacity shared across unplanned active goals (priority-ordered, zero double allocation!)
        leftover_k = max(D_ZERO, q2(pool_k - stage1_used))
        unplanned_reqs: List[BudgetAllocationRequest] = [
            BudgetAllocationRequest(
                item_id=g.goal_id,
                priority=g.priority,
                requested_amount=sim_rem[g.goal_id],
                limit_amount=sim_rem[g.goal_id],
            )
            for g in ordered
            if sim_rem[g.goal_id] > D_ZERO and g.planned_cycle_contribution is None
        ]
        if leftover_k > D_ZERO and unplanned_reqs:
            res2 = compute_priority_budget_allocations(unplanned_reqs, leftover_k)
            for it in res2.items:
                if it.total_allocated > D_ZERO:
                    step_alloc_by_gid[it.item_id] = it.total_allocated
                    sim_rem[it.item_id] = max(D_ZERO, q2(sim_rem[it.item_id] - it.total_allocated))
                    tot_feas[it.item_id] = q2(tot_feas[it.item_id] + it.total_allocated)
            stage2_used = res2.total_allocated
        else:
            stage2_used = D_ZERO

        win_used = q2(stage1_used + stage2_used)
        cum_used = q2(cum_used + win_used)
        if win_used > pool_k:
            all_opp_ok = False

        if opp_idx == 0:
            for g in ordered:
                next_feas[g.goal_id] = step_alloc_by_gid.get(g.goal_id, D_ZERO)

        for g in ordered:
            got = step_alloc_by_gid.get(g.goal_id, D_ZERO)
            if got > D_ZERO:
                is_partial = bool(
                    sim_rem[g.goal_id] == D_ZERO
                    and g.planned_cycle_contribution is not None
                    and got < g.planned_cycle_contribution
                )
                contrib_events[g.goal_id].append(
                    {
                        "cycle_index": int(opp_meta.get("cycle_index") or (opp_idx + 1)),
                        "date": opp_d.isoformat(),
                        "amount": money_str(got),
                        "remaining_after": money_str(sim_rem[g.goal_id]),
                        "is_partial_final": is_partial,
                    }
                )
                if sim_rem[g.goal_id] == D_ZERO and comp_date[g.goal_id] is None:
                    comp_date[g.goal_id] = opp_d
                    comp_cycles[g.goal_id] = opp_idx + 1
                    partial_final[g.goal_id] = is_partial

        opp_ledger.append(
            {
                "cycle_index": int(opp_meta.get("cycle_index") or (opp_idx + 1)),
                "label": str(opp_meta.get("label") or f"Cycle {opp_idx + 1}"),
                "date": opp_d.isoformat(),
                "safe_capacity_floor": money_str(floor_k),
                "available_pool": money_str(pool_k),
                "allocated_total": money_str(win_used),
                "unused_pool": money_str(max(D_ZERO, q2(pool_k - win_used))),
                "reconciled": win_used <= pool_k,
            }
        )

    final_safe_cap = max((fl for _, fl, _ in parsed_opps if fl is not None), default=D_ZERO)
    tot_alloc_all = q2(sum(tot_feas.values(), D_ZERO))
    per_goal_ok = all(
        q2(tot_feas[g.goal_id] + sim_rem[g.goal_id]) == max(D_ZERO, q2(remaining_by_gid.get(g.goal_id, D_ZERO)))
        for g in ordered
    )
    return _build_sim_pool_result(
        sim_rem=sim_rem, tot_feas=tot_feas, tot_unfunded=tot_unfunded, next_feas=next_feas,
        comp_date=comp_date, comp_cycles=comp_cycles, partial_final=partial_final,
        contrib_events=contrib_events, basis_used=basis_used,
        opp_dates=[od for od, _, _ in parsed_opps], opp_ledger=opp_ledger,
        tot_alloc_all=tot_alloc_all, final_safe_cap=final_safe_cap,
        all_opp_ok=all_opp_ok,
        horizon_ok=(tot_alloc_all <= final_safe_cap and tot_alloc_all == cum_used),
        per_goal_ok=per_goal_ok,
    )


def analyze_savings_goals(
    dataset: IntelligenceDataset,
    *,
    inflation_report: Optional[Dict[str, Any]] = None,
    budget_report: Optional[Dict[str, Any]] = None,
    financial_forecast_report: Optional[Dict[str, Any]] = None,
    currency: Optional[str] = None,
    country: Optional[str] = None,
    as_of_date: Optional[date | datetime | str] = None,
    horizon_cycles: int = 6,
    horizon_days: Optional[int] = None,
    cycle_days_default: int = 30,
) -> Dict[str, Any]:
    """Feature 10 — Savings Goals progress, verified spendable allocation integrity, shared
    priority-bounded contribution capacity, dated deadlines/horizon limits, and Feature 4 repricing.
    """
    req_as_of = _coerce_as_of_date(as_of_date, dataset.as_of_date)
    eff_as_of = min(req_as_of, dataset.as_of_date)
    as_of_clamped = req_as_of > dataset.as_of_date
    snapshot_as_of = dataset.canonical_snapshot_date or dataset.as_of_date
    is_historical_view = eff_as_of < snapshot_as_of
    ccy_filter = (currency or "").strip().upper() or None

    top_warnings: List[str] = []
    if as_of_clamped:
        top_warnings.append(
            f"Requested as_of_date ({req_as_of.isoformat()}) exceeds dataset snapshot "
            f"({dataset.as_of_date.isoformat()}); clamped to {eff_as_of.isoformat()}."
        )

    raw_cfg_goals = dataset.config.get("savings_goals") if isinstance(dataset.config, dict) else []
    if raw_cfg_goals is None:
        raw_cfg_goals = []
    if not isinstance(raw_cfg_goals, (list, tuple)):
        top_warnings.append("Malformed 'savings_goals' container in intelligence config; treated as empty.")
        raw_cfg_goals = []

    # 1. Resolve all goals point-in-time strictly as of eff_as_of (deduplicating duplicate goal_ids)
    resolved_goals: List[SavingsGoalPointInTimeState] = []
    goal_validation_issues: List[Dict[str, Any]] = []
    duplicate_goal_errors: List[str] = []
    duplicate_ccys: set[str] = set()
    seen_goal_ids: set[str] = set()
    excluded_future_by_ccy: Dict[str, int] = defaultdict(int)
    for idx, g in enumerate(raw_cfg_goals):
        g_ccy_raw = str(g.get("currency") or "").upper().strip() if isinstance(g, dict) else ""
        if ccy_filter and g_ccy_raw and g_ccy_raw != ccy_filter:
            continue
        state, skip_reason, issue = resolve_savings_goal_as_of(
            g, idx=idx, eff_as_of=eff_as_of, snapshot_as_of=snapshot_as_of
        )
        if skip_reason == "future_goal":
            if g_ccy_raw:
                excluded_future_by_ccy[g_ccy_raw] += 1
            continue
        if issue is not None:
            goal_validation_issues.append(issue)
            continue
        assert state is not None
        if ccy_filter and state.currency != ccy_filter:
            continue
        if state.goal_id in seen_goal_ids:
            goal_validation_issues.append({"index": idx, "goal_id": state.goal_id, "reason": "duplicate_goal_id"})
            duplicate_goal_errors.append(
                f"Duplicate savings goal_id '{state.goal_id}' in intelligence config; duplicate entry excluded from capacity simulation."
            )
            duplicate_ccys.add(state.currency)
            continue
        seen_goal_ids.add(state.goal_id)
        resolved_goals.append(state)

    # 2. Verified spendable cash snapshot as of eff_as_of (single obligation pass; NEVER coerces unknown balances!)
    bal_snaps = dataset.currency_balance_snapshot(active_only=True, as_of_date=eff_as_of)
    held_map, unc_recv_map = _held_and_uncertain_receivables_as_of(dataset, eff_as_of)

    all_ccys = sorted(set(bal_snaps) | set(held_map) | {g.currency for g in resolved_goals})
    if ccy_filter:
        all_ccys = [c for c in all_ccys if c == ccy_filter]

    # 3. Validate & reuse compatible Feature 4, 5, and 8 reports; compute missing/incompatible ones cleanly
    req_ff_ccys = set(all_ccys)
    infl_eff = _accept_feature_report(
        inflation_report,
        expected_feature="personal_inflation",
        name="inflation_report",
        eff_as_of=eff_as_of,
        ccy_filter=ccy_filter,
        warnings=top_warnings,
        date_field="effective_comparison_cutoff",
        expected_country=country,
    )
    bud_eff = _accept_feature_report(
        budget_report,
        expected_feature="budget_recommendations",
        name="budget_report",
        eff_as_of=eff_as_of,
        ccy_filter=ccy_filter,
        warnings=top_warnings,
        allowed_statuses=(None, "ok", "insufficient_data"),
        reject_scope_keys=("target_cycle",),
        expected_country=country,
    )
    ff_eff = _accept_feature_report(
        financial_forecast_report,
        expected_feature="financial_forecasting",
        name="financial_forecast_report",
        eff_as_of=eff_as_of,
        ccy_filter=ccy_filter,
        warnings=top_warnings,
        expected_country=country,
        expected_horizon_cycles=horizon_cycles,
        expected_horizon_days=horizon_days,
        required_ccys=req_ff_ccys,
    )

    if infl_eff is None or bud_eff is None or ff_eff is None:
        from .budgeting import forecast_financial_position, recommend_budgets
        from .inflation import analyze_personal_inflation
        from .spending import forecast_spending
        from .subscriptions import analyze_subscriptions

        subs_auto = analyze_subscriptions(dataset, currency=ccy_filter, as_of_date=eff_as_of)
        if infl_eff is None:
            infl_eff = analyze_personal_inflation(
                dataset,
                country=country,
                currency=ccy_filter,
                as_of_date=eff_as_of,
                subscription_report=subs_auto,
            )
        if bud_eff is None:
            bud_eff = recommend_budgets(
                dataset,
                subscription_report=subs_auto,
                inflation_report=infl_eff,
                currency=ccy_filter,
                country=country,
                as_of_date=eff_as_of,
            )
        if ff_eff is None:
            sf_auto = (
                forecast_spending(dataset, subscription_report=subs_auto, currency=ccy_filter)
                if eff_as_of >= dataset.as_of_date
                else None
            )
            tr_auto = None
            cfg_dict = dataset.config if isinstance(dataset.config, dict) else {}
            if cfg_dict.get("future_locations") or cfg_dict.get("travel_trips"):
                from .travel_analysis import analyze_travel_expenditure

                tr_auto = analyze_travel_expenditure(
                    dataset, currency=ccy_filter, as_of_date=eff_as_of, inflation_report=infl_eff
                )
            ff_eff = forecast_financial_position(
                dataset,
                spending_forecast_report=sf_auto,
                subscription_report=subs_auto,
                inflation_report=infl_eff,
                travel_report=tr_auto,
                currency=ccy_filter,
                country=country,
                as_of_date=eff_as_of,
                horizon_cycles=horizon_cycles,
                horizon_days=horizon_days,
            )

    repricing_by_gid: Dict[str, Dict[str, Any]] = {}
    for gi in (infl_eff.get("goal_repricing_impacts") or []):
        if isinstance(gi, dict) and gi.get("goal_id"):
            repricing_by_gid.setdefault(str(gi["goal_id"]), gi)

    # 4. Validate active allocations against verified spendable cash as of eff_as_of
    spendable_signed_map: Dict[str, Optional[Decimal]] = {}
    bal_known_map: Dict[str, bool] = {}
    for ccy in all_ccys:
        snap = bal_snaps.get(ccy)
        held_c = held_map.get(ccy, D_ZERO)
        if snap and snap["balances_known"] and snap["total_verified_cash"] is not None:
            bal_known_map[ccy] = True
            spendable_signed_map[ccy] = q2(snap["total_verified_cash"] - held_c)
        else:
            bal_known_map[ccy] = False
            spendable_signed_map[ccy] = None

    active_goal_dicts_for_val = [
        {
            "goal_id": g.goal_id,
            "name": g.name,
            "currency": g.currency,
            "target_amount": money_str(g.target_amount),
            "allocated_amount": money_str(g.allocated_amount),
            "target_date": g.target_date,
            "priority": g.priority,
            "status": g.lifecycle_status,
            "allow_overfunding": g.allow_overfunding,
        }
        for g in resolved_goals
        if g.earmark_active
    ]
    alloc_ok, alloc_errors, alloc_totals = validate_goal_allocations(
        active_goal_dicts_for_val, spendable_signed_map, balances_known_by_ccy=bal_known_map
    )
    if duplicate_goal_errors:
        alloc_errors = duplicate_goal_errors + alloc_errors
        alloc_ok = False

    goals_by_ccy: Dict[str, List[SavingsGoalPointInTimeState]] = defaultdict(list)
    for g in resolved_goals:
        goals_by_ccy[g.currency].append(g)

    # Surface Credit Card liabilities/credit balances & Bank overdrafts distinctly per currency (041-046, 049)
    acct_snap = dataset.currency_balance_snapshot(active_only=True, as_of_date=eff_as_of)
    for s_ccy, s_info in acct_snap.items():
        if ccy_filter and s_ccy != ccy_filter:
            continue
        if (
            s_info.get("credit_card_liability", D_ZERO) > D_ZERO
            or s_info.get("credit_card_credit_balance", D_ZERO) > D_ZERO
            or s_info.get("bank_overdraft_liability", D_ZERO) > D_ZERO
        ):
            _ensure_ccy(s_ccy)

    currencies_out: Dict[str, Any] = {}
    charts_out: Dict[str, Any] = {}

    for ccy in all_ccys:
        ccy_all_goals = sorted(goals_by_ccy.get(ccy, []), key=lambda x: (x.priority, x.name, x.goal_id))
        ccy_active_paused = [g for g in ccy_all_goals if g.earmark_active]
        ccy_closed = [g for g in ccy_all_goals if not g.earmark_active]
        ccy_eligible = [g for g in ccy_active_paused if g.lifecycle_status == "active" and g.remaining_amount > D_ZERO]

        snap = bal_snaps.get(ccy)
        bal_known = bal_known_map[ccy]
        all_known = bool(snap and snap["all_active_balances_known"])
        unk_accts = list(snap["unknown_balance_accounts"]) if snap else []
        verified_cash: Optional[Decimal] = snap["total_verified_cash"] if (snap and bal_known) else None
        held = held_map.get(ccy, D_ZERO)
        spendable_signed = spendable_signed_map[ccy]
        spendable_avail: Optional[Decimal] = max(D_ZERO, spendable_signed) if spendable_signed is not None else None
        tot_alloc = q2(alloc_totals.get(ccy, D_ZERO))
        unalloc_signed: Optional[Decimal] = q2(spendable_signed - tot_alloc) if spendable_signed is not None else None
        if spendable_avail is not None:
            underfunded_gap = max(D_ZERO, q2(tot_alloc - spendable_avail))
        else:
            underfunded_gap = tot_alloc
        unc_recv_amt, unc_recv_cnt = unc_recv_map.get(ccy, (D_ZERO, 0))

        # Budget & Forecast context for this currency
        b_ccy = (bud_eff.get("currencies") or {}).get(ccy) if isinstance(bud_eff, dict) else None
        b_ok = isinstance(b_ccy, dict) and b_ccy.get("status") == "ok"
        cyc_days = int(b_ccy.get("income_cycle_days") or cycle_days_default) if b_ok else cycle_days_default
        budget_surplus: Optional[Decimal] = (
            q2(b_ccy["projected_savings_capacity"])
            if (b_ok and b_ccy.get("projected_savings_capacity") not in (None, ""))
            else None
        )
        bud_goal_by_id: Dict[str, Dict[str, Any]] = {
            str(gp["goal_id"]): gp
            for gp in (((b_ccy or {}).get("savings_goals_summary") or {}).get("goals") or [])
            if isinstance(gp, dict) and gp.get("goal_id")
        }

        ff_ccy = (ff_eff.get("currencies") or {}).get(ccy) if isinstance(ff_eff, dict) else None
        if isinstance(ff_ccy, dict) and ff_ccy.get("cycle_days"):
            cyc_days = max(1, int(ff_ccy["cycle_days"]))
        opps, horizon_end, cons_tot_cap, exp_tot_cap, unc_excl_fc, fc_shortfall = _extract_dated_opportunities(ff_ccy)

        # Resolve repriced target per goal strictly via Feature 4 (never silently mutating approved target)
        repriced_info_by_gid: Dict[str, Dict[str, Any]] = {}
        rem_approved_map: Dict[str, Decimal] = {}
        rem_repriced_map: Dict[str, Decimal] = {}
        ccy_quote_issues: List[Dict[str, Any]] = []

        for g in ccy_active_paused:
            ri = repricing_by_gid.get(g.goal_id)
            rejected_q: List[Dict[str, Any]] = []
            repr_warns: List[str] = []
            if ri is not None:
                repr_tgt = q2(ri["revised_target"])
                raw_src = str(ri.get("repricing_source") or "owner_target")
                repr_src = "approved_target" if raw_src == "owner_target" else raw_src
                repr_q_id = ri.get("selected_quote_id")
                repr_rec_id = ri.get("selected_receipt_tx_id")
                repr_date = ri.get("verified_price_date")
                rejected_q = list(ri.get("rejected_quotes") or [])
                repr_warns = list(ri.get("warnings") or [])
            elif g.raw_goal.get("current_quote_amount") not in (None, ""):
                # Defensive Feature 4 validation fallback if inflation_report omitted goal
                qa, qd, qerr = validate_goal_inline_quote(
                    g.raw_goal.get("current_quote_amount"),
                    g.raw_goal.get("current_quote_date"),
                    effective_cutoff=eff_as_of,
                    require_date=is_historical_view,
                )
                if qerr is None and qa is not None:
                    repr_tgt, repr_src = qa, "owner_supplied_quote"
                    repr_q_id, repr_rec_id = None, None
                    repr_date = qd.isoformat() if qd is not None else None
                    if qd is None:
                        repr_warns.append(
                            "Inline goal quote has no current_quote_date; timing could not be independently verified."
                        )
                else:
                    repr_tgt, repr_src = g.target_amount, "approved_target"
                    repr_q_id, repr_rec_id, repr_date = None, None, None
                    rejected_q.append({"source": "inline_goal_quote", "reason": qerr or "invalid_quote"})
            else:
                repr_tgt, repr_src = g.target_amount, "approved_target"
                repr_q_id, repr_rec_id, repr_date = None, None, None

            if rejected_q:
                for rq in rejected_q:
                    ccy_quote_issues.append({"goal_id": g.goal_id, "name": g.name, **rq})

            rem_app = g.remaining_amount
            rem_rep = max(D_ZERO, q2(repr_tgt - g.allocated_amount))
            rem_approved_map[g.goal_id] = rem_app
            rem_repriced_map[g.goal_id] = rem_rep
            repriced_info_by_gid[g.goal_id] = {
                "repriced_target": repr_tgt,
                "repricing_source": repr_src,
                "repricing_quote_id": repr_q_id,
                "repricing_receipt_tx_id": repr_rec_id,
                "repricing_verified_date": repr_date,
                "rejected_quotes": rejected_q,
                "repricing_warnings": repr_warns,
                "remaining_repriced": rem_rep,
            }

        # Run shared priority-bounded multi-opportunity pool simulation (approved AND repriced!)
        sim_app = _simulate_shared_goal_pool(
            eligible_goals=ccy_eligible,
            remaining_by_gid=rem_approved_map,
            opportunities=opps,
            balances_known=bal_known,
        )
        ccy_eligible_repr = [
            g for g in ccy_active_paused if g.lifecycle_status == "active" and rem_repriced_map[g.goal_id] > D_ZERO
        ]
        sim_repr = _simulate_shared_goal_pool(
            eligible_goals=ccy_eligible_repr,
            remaining_by_gid=rem_repriced_map,
            opportunities=opps,
            balances_known=bal_known,
        )
        opp_dates: List[date] = sim_app["opportunity_dates"]
        first_opp_date: Optional[date] = opp_dates[0] if opp_dates else None

        ccy_disclosures: List[str] = []
        if not bal_known:
            ccy_disclosures.append(
                f"All active {ccy} accounts have unknown/uninitialized balances; unverified balances are excluded from confirmed goal funding."
            )
        elif not all_known:
            ccy_disclosures.append(
                f"{len(unk_accts)} active {ccy} account(s) have unknown balances ({', '.join(a['display_name'] for a in unk_accts)}) "
                "and are excluded from confirmed spendable cash."
            )
        if unc_recv_amt > D_ZERO:
            ccy_disclosures.append(
                f"{unc_recv_cnt} open receivable(s) totaling {money_str(unc_recv_amt)} {ccy} are kept out of confirmed goal funding."
            )
        if unc_excl_fc > D_ZERO:
            ccy_disclosures.append(
                f"Uncertain expected reimbursements ({money_str(unc_excl_fc)} {ccy}) are excluded from confirmed safe contribution capacity."
            )
        if underfunded_gap > D_ZERO:
            ccy_disclosures.append(
                f"Underfunded earmarks: approved allocated savings ({money_str(tot_alloc)} {ccy}) exceed verified spendable cash "
                f"({money_str(spendable_avail) if spendable_avail is not None else '0.00 (unverified)'} {ccy}) by "
                f"{money_str(underfunded_gap)} {ccy}. Approved amounts are retained unchanged for owner review."
            )

        goals_serialized: List[Dict[str, Any]] = []
        for g in ccy_active_paused:
            ri_d = repriced_info_by_gid[g.goal_id]
            repr_tgt: Decimal = ri_d["repriced_target"]
            rem = g.remaining_amount
            rem_repr: Decimal = ri_d["remaining_repriced"]
            progress = pct(g.allocated_amount, g.target_amount) if g.target_amount > D_ZERO else D_ZERO
            bud_gp = bud_goal_by_id.get(g.goal_id)

            is_funded = rem == D_ZERO
            if g.lifecycle_status == "paused":
                funding_status = "paused_fully_funded" if is_funded else ("paused_partially_funded" if g.allocated_amount > D_ZERO else "paused_unfunded")
            else:
                funding_status = "fully_funded" if is_funded else ("partially_funded" if g.allocated_amount > D_ZERO else "unfunded")

            feas_next: Optional[Decimal] = D_ZERO if (is_funded or g.lifecycle_status == "paused") else sim_app["feasible_next_contribution"].get(g.goal_id)
            feas_horizon = D_ZERO if (is_funded or g.lifecycle_status == "paused") else sim_app["feasible_in_horizon"].get(g.goal_id, D_ZERO)
            unf_horizon = D_ZERO if (is_funded or g.lifecycle_status == "paused") else sim_app["unfunded_planned_in_horizon"].get(g.goal_id, D_ZERO)
            rem_horizon_end = D_ZERO if is_funded else (rem if g.lifecycle_status == "paused" else sim_app["remaining_at_horizon_end"].get(g.goal_id, rem))
            proj_comp_d: Optional[date] = None if (is_funded or g.lifecycle_status == "paused") else sim_app["projected_completion_date"].get(g.goal_id)
            proj_comp_cyc: Optional[int] = (0 if is_funded else None) if (is_funded or g.lifecycle_status == "paused") else sim_app["projected_completion_cycles"].get(g.goal_id)
            is_partial_final = False if (is_funded or g.lifecycle_status == "paused") else bool(sim_app["partial_final_contribution"].get(g.goal_id, False))
            g_events = [] if (is_funded or g.lifecycle_status == "paused") else list(sim_app["contribution_events"].get(g.goal_id, []))
            contrib_basis = (
                "already_fully_funded"
                if is_funded
                else ("goal_paused" if g.lifecycle_status == "paused" else sim_app["contribution_basis_used"].get(g.goal_id, "none_specified"))
            )

            # Repriced projection
            is_funded_repr = rem_repr == D_ZERO
            feas_horizon_repr = D_ZERO if (is_funded_repr or g.lifecycle_status == "paused") else sim_repr["feasible_in_horizon"].get(g.goal_id, D_ZERO)
            rem_horizon_end_repr = D_ZERO if is_funded_repr else (rem_repr if g.lifecycle_status == "paused" else sim_repr["remaining_at_horizon_end"].get(g.goal_id, rem_repr))
            proj_comp_repr_d: Optional[date] = None if (is_funded_repr or g.lifecycle_status == "paused") else sim_repr["projected_completion_date"].get(g.goal_id)
            proj_comp_repr_cyc: Optional[int] = (0 if is_funded_repr else None) if (is_funded_repr or g.lifecycle_status == "paused") else sim_repr["projected_completion_cycles"].get(g.goal_id)

            # Completion date & projection status (NEVER fabricate completion date for legacy funded goals!)
            est_comp_str: Optional[str] = None
            est_comp_repr_str: Optional[str] = None
            exceeds_horizon = False
            exceeds_horizon_repr = False
            horizon_disclosure: Optional[str] = None
            shortfall_disclosures: List[str] = []
            goal_unc_notes = list(g.uncertainty_notes) + list(ri_d["repricing_warnings"])

            if is_funded:
                est_comp_str = g.verified_completion_date  # None for unverified legacy funded goals!
                projection_status = (
                    "completed_verified_date"
                    if g.verified_completion_date is not None
                    else "fully_funded_completion_date_unverified"
                )
            elif g.lifecycle_status == "paused":
                projection_status = "paused"
            elif not bal_known:
                projection_status = "unknown_starting_balance"
                horizon_disclosure = (
                    f"Starting {ccy} cash balance is unverified; projected completion cannot be established."
                )
            elif proj_comp_d is not None:
                est_comp_str = proj_comp_d.isoformat()
                projection_status = "projected_within_horizon"
            else:
                exceeds_horizon = True
                if feas_horizon == D_ZERO:
                    projection_status = "no_feasible_contribution_in_horizon"
                else:
                    projection_status = "beyond_forecast_horizon"
                h_lbl = horizon_end.isoformat() if horizon_end is not None else "unavailable"
                horizon_disclosure = (
                    f"Goal '{g.name}' does not complete within the evaluated forecast horizon ending {h_lbl} "
                    f"({money_str(rem_horizon_end)} {ccy} remaining at horizon end)."
                )

            if is_funded_repr:
                est_comp_repr_str = g.verified_completion_date if is_funded else None
            elif g.lifecycle_status == "active" and bal_known and proj_comp_repr_d is not None:
                est_comp_repr_str = proj_comp_repr_d.isoformat()
            elif not is_funded_repr and g.lifecycle_status == "active" and bal_known:
                exceeds_horizon_repr = True

            # Deadline & shortfall evaluation using dated contribution opportunities
            cycles_until_dl: Optional[int] = None
            req_by_dl: Optional[Decimal] = None
            req_per_cyc: Optional[Decimal] = None
            req_per_cyc_repr: Optional[Decimal] = None
            feas_by_dl: Optional[Decimal] = None
            dl_shortfall: Optional[Decimal] = None
            dl_shortfall_repr: Optional[Decimal] = None
            on_track: Optional[bool] = None
            deadline_status = "no_deadline"

            if g.target_date is not None:
                td = date.fromisoformat(g.target_date)
                req_by_dl = rem
                if is_funded:
                    if td <= eff_as_of:
                        cycles_until_dl = 0
                    elif horizon_end is not None and td > horizon_end:
                        extra_cycs = max(0, (td - horizon_end).days // max(1, cyc_days))
                        cycles_until_dl = len([od for od in opp_dates if od <= td]) + extra_cycs
                    else:
                        cycles_until_dl = len([od for od in opp_dates if od <= td])
                    req_per_cyc = D_ZERO
                    feas_by_dl = D_ZERO
                    dl_shortfall = D_ZERO
                    if is_funded_repr:
                        req_per_cyc_repr = D_ZERO
                        dl_shortfall_repr = D_ZERO
                    else:
                        req_per_cyc_repr = (
                            _ceil_money(rem_repr, Decimal(cycles_until_dl)) if cycles_until_dl > 0 else rem_repr
                        )
                        if td <= eff_as_of:
                            dl_shortfall_repr = rem_repr
                        elif horizon_end is not None and td > horizon_end:
                            dl_shortfall_repr = (
                                D_ZERO if (proj_comp_repr_d is not None and proj_comp_repr_d <= td) else None
                            )
                        elif not bal_known or first_opp_date is None:
                            dl_shortfall_repr = None
                        elif cycles_until_dl == 0:
                            dl_shortfall_repr = rem_repr
                        else:
                            feas_by_dl_repr = _sum_contributions_by_date(
                                sim_repr["contribution_events"].get(g.goal_id, ()), td
                            )
                            dl_shortfall_repr = max(D_ZERO, q2(rem_repr - feas_by_dl_repr))
                    if td >= eff_as_of:
                        on_track = True
                        deadline_status = "funded_by_deadline"
                    elif g.verified_completion_date is not None:
                        on_track = date.fromisoformat(g.verified_completion_date) <= td
                        deadline_status = "funded_by_deadline" if on_track else "funded_after_deadline"
                    else:
                        on_track = None
                        deadline_status = "funded_legacy_deadline_unverified"
                        goal_unc_notes.append(
                            f"Goal is currently funded, but past target_date ({td.isoformat()}) timeliness cannot be verified without a completion date."
                        )
                elif td < eff_as_of:
                    cycles_until_dl = 0
                    req_per_cyc = rem
                    req_per_cyc_repr = rem_repr
                    feas_by_dl = D_ZERO
                    dl_shortfall = rem
                    dl_shortfall_repr = rem_repr
                    on_track = False
                    deadline_status = "expired"
                    shortfall_disclosures.append(
                        f"Deadline {td.isoformat()} has already passed as of {eff_as_of.isoformat()}; "
                        f"unfunded shortfall is {money_str(rem)} {ccy}."
                    )
                elif td == eff_as_of:
                    cycles_until_dl = 0
                    req_per_cyc = rem
                    req_per_cyc_repr = rem_repr
                    feas_by_dl = D_ZERO
                    dl_shortfall = rem
                    dl_shortfall_repr = rem_repr
                    on_track = False
                    deadline_status = "due_today_unfunded"
                    shortfall_disclosures.append(
                        f"Deadline is today ({td.isoformat()}) with {money_str(rem)} {ccy} still unfunded."
                    )
                else:
                    opps_before_dl = [od for od in opp_dates if od <= td]
                    n_opps_before = len(opps_before_dl)
                    if horizon_end is not None and td > horizon_end:
                        extra_cycs = max(0, (td - horizon_end).days // max(1, cyc_days))
                        cycles_until_dl = n_opps_before + extra_cycs
                        req_per_cyc = _ceil_money(rem, Decimal(cycles_until_dl)) if cycles_until_dl > 0 else rem
                        req_per_cyc_repr = _ceil_money(rem_repr, Decimal(cycles_until_dl)) if cycles_until_dl > 0 else rem_repr
                        if not bal_known:
                            feas_by_dl = None
                            dl_shortfall = None
                            dl_shortfall_repr = D_ZERO if is_funded_repr else None
                            on_track = None
                            deadline_status = "unknown_starting_balance"
                        elif proj_comp_d is not None and proj_comp_d <= td:
                            feas_by_dl = rem
                            dl_shortfall = D_ZERO
                            dl_shortfall_repr = (
                                D_ZERO
                                if (is_funded_repr or (proj_comp_repr_d is not None and proj_comp_repr_d <= td))
                                else None
                            )
                            on_track = True
                            deadline_status = "on_track"
                        else:
                            feas_by_dl = feas_horizon
                            dl_shortfall = None
                            dl_shortfall_repr = D_ZERO if is_funded_repr else None
                            on_track = None
                            deadline_status = "beyond_forecast_horizon"
                            if g.lifecycle_status == "active":
                                exceeds_horizon = True
                            horizon_disclosure = (
                                f"Target date {td.isoformat()} lies beyond the evaluated forecast horizon ending "
                                f"{horizon_end.isoformat()}; {money_str(rem_horizon_end)} {ccy} remains unfunded at horizon end."
                            )
                    elif n_opps_before == 0:
                        if not bal_known:
                            cycles_until_dl = None if first_opp_date is None else 0
                            req_per_cyc = None if first_opp_date is None else rem
                            req_per_cyc_repr = (
                                D_ZERO
                                if is_funded_repr
                                else (None if first_opp_date is None else rem_repr)
                            )
                            feas_by_dl = None
                            dl_shortfall = None
                            dl_shortfall_repr = D_ZERO if is_funded_repr else None
                            on_track = None
                            deadline_status = "unknown_starting_balance"
                        elif first_opp_date is None:
                            cycles_until_dl = None
                            req_per_cyc = None
                            req_per_cyc_repr = D_ZERO if is_funded_repr else None
                            feas_by_dl = None
                            dl_shortfall = None
                            dl_shortfall_repr = D_ZERO if is_funded_repr else None
                            on_track = None
                            deadline_status = "no_dated_opportunities_available"
                            shortfall_disclosures.append(
                                f"No dated forecast contribution opportunities are available before deadline {td.isoformat()}."
                            )
                        else:
                            cycles_until_dl = 0
                            req_per_cyc = rem
                            req_per_cyc_repr = rem_repr
                            feas_by_dl = D_ZERO
                            dl_shortfall = rem
                            dl_shortfall_repr = rem_repr
                            on_track = False
                            deadline_status = "before_next_contribution_opportunity"
                            shortfall_disclosures.append(
                                f"Deadline {td.isoformat()} occurs before the next available contribution opportunity "
                                f"({first_opp_date.isoformat()}); projected shortfall by deadline is {money_str(rem)} {ccy}."
                            )
                    else:
                        cycles_until_dl = n_opps_before
                        req_per_cyc = _ceil_money(rem, Decimal(n_opps_before))
                        req_per_cyc_repr = _ceil_money(rem_repr, Decimal(n_opps_before))
                        if not bal_known:
                            feas_by_dl = None
                            dl_shortfall = None
                            dl_shortfall_repr = D_ZERO if is_funded_repr else None
                            on_track = None
                            deadline_status = "unknown_starting_balance"
                        else:
                            feas_by_dl = _sum_contributions_by_date(g_events, td)
                            dl_shortfall = max(D_ZERO, q2(rem - feas_by_dl))
                            feas_by_dl_repr = _sum_contributions_by_date(
                                sim_repr["contribution_events"].get(g.goal_id, ()), td
                            )
                            dl_shortfall_repr = max(D_ZERO, q2(rem_repr - feas_by_dl_repr))
                            on_track = dl_shortfall == D_ZERO
                            deadline_status = "on_track" if on_track else "shortfall_projected"
                            if dl_shortfall > D_ZERO:
                                shortfall_disclosures.append(
                                    f"Projected feasible contributions by {td.isoformat()} ({money_str(feas_by_dl)} {ccy}) "
                                    f"fall short of remaining target ({money_str(rem)} {ccy}) by {money_str(dl_shortfall)} {ccy}."
                                )

            goals_serialized.append(
                {
                    "goal_id": g.goal_id,
                    "name": g.name,
                    "currency": ccy,
                    "priority": g.priority,
                    "lifecycle_status": g.lifecycle_status,
                    "funding_status": funding_status,
                    "earmark_active": g.earmark_active,
                    "target_amount": money_str(g.target_amount),
                    "original_target_amount": money_str(g.original_target_amount),
                    "repriced_target_amount": money_str(repr_tgt),
                    "repricing_source": ri_d["repricing_source"],
                    "repricing_quote_id": ri_d["repricing_quote_id"],
                    "repricing_receipt_tx_id": ri_d["repricing_receipt_tx_id"],
                    "repricing_verified_date": ri_d["repricing_verified_date"],
                    "repricing_delta": money_str(q2(repr_tgt - g.target_amount)),
                    "owner_approval_required_to_update_target": repr_tgt != g.target_amount,
                    "rejected_quotes": ri_d["rejected_quotes"],
                    "allocated_amount": money_str(g.allocated_amount),
                    "remaining_amount": money_str(rem),
                    "remaining_amount_if_repriced": money_str(rem_repr),
                    "progress_pct": str(progress),
                    "target_date": g.target_date,
                    "deadline_status": deadline_status,
                    "cycles_until_target_date": cycles_until_dl,
                    "planned_cycle_contribution": (
                        money_str(g.planned_cycle_contribution) if g.planned_cycle_contribution is not None else None
                    ),
                    "budget_recommended_cycle_contribution": (
                        bud_gp.get("recommended_cycle_contribution") if bud_gp is not None else None
                    ),
                    "feasible_next_contribution": money_str(feas_next) if feas_next is not None else None,
                    "feasible_contribution_in_horizon": money_str(feas_horizon) if bal_known else None,
                    "feasible_contribution_in_horizon_if_repriced": money_str(feas_horizon_repr) if bal_known else None,
                    "feasible_contribution_by_deadline": money_str(feas_by_dl) if feas_by_dl is not None else None,
                    "unfunded_planned_in_horizon": money_str(unf_horizon) if bal_known else None,
                    "remaining_at_horizon_end": money_str(rem_horizon_end),
                    "remaining_at_horizon_end_if_repriced": money_str(rem_horizon_end_repr),
                    "contribution_basis_used": contrib_basis,
                    "required_contribution_by_deadline": money_str(req_by_dl) if req_by_dl is not None else None,
                    "required_contribution_per_cycle": money_str(req_per_cyc) if req_per_cyc is not None else None,
                    "required_contribution_per_cycle_if_repriced": (
                        money_str(req_per_cyc_repr) if req_per_cyc_repr is not None else None
                    ),
                    "deadline_shortfall": money_str(dl_shortfall) if dl_shortfall is not None else None,
                    "deadline_shortfall_if_repriced": (
                        money_str(dl_shortfall_repr) if dl_shortfall_repr is not None else None
                    ),
                    "verified_completion_date": g.verified_completion_date,
                    "completion_date_basis": g.completion_date_basis,
                    "projection_status": projection_status,
                    "exceeds_forecast_horizon": exceeds_horizon,
                    "exceeds_forecast_horizon_if_repriced": exceeds_horizon_repr,
                    "horizon_limit_disclosure": horizon_disclosure,
                    "estimated_cycles_remaining": proj_comp_cyc,
                    "estimated_completion_date": est_comp_str,
                    "estimated_cycles_remaining_if_repriced": proj_comp_repr_cyc,
                    "estimated_completion_date_if_repriced": est_comp_repr_str,
                    "partial_final_contribution": is_partial_final,
                    "on_track_for_target_date": on_track,
                    "shortfall_disclosures": shortfall_disclosures,
                    "opportunity_contributions": g_events,
                    "budget_projected_surplus_per_cycle": (
                        money_str(budget_surplus) if budget_surplus is not None else None
                    ),
                    "forecast_shortfall_warning": fc_shortfall,
                    "historical_config_uncertain": g.historical_config_uncertain,
                    "allocation_historically_verified": g.allocation_historically_verified,
                    "uncertainty_notes": goal_unc_notes,
                    "notes": g.notes,
                }
            )

        closed_serialized = [
            {
                "goal_id": g.goal_id,
                "name": g.name,
                "currency": ccy,
                "lifecycle_status": g.lifecycle_status,
                "target_amount": money_str(g.target_amount),
                "original_target_amount": money_str(g.original_target_amount),
                "allocated_amount": money_str(g.allocated_amount),
                "verified_completion_date": g.verified_completion_date,
                "completion_date_basis": g.completion_date_basis,
                "uncertainty_notes": list(g.uncertainty_notes),
                "notes": g.notes,
            }
            for g in ccy_closed
        ]

        tot_target = q2(sum((g.target_amount for g in ccy_active_paused), D_ZERO))
        tot_rem = q2(sum((g.remaining_amount for g in ccy_active_paused), D_ZERO))
        tot_planned_per_cyc = q2(
            sum(
                (
                    min(g.planned_cycle_contribution, g.remaining_amount)
                    for g in ccy_active_paused
                    if g.lifecycle_status == "active"
                    and g.planned_cycle_contribution is not None
                    and g.remaining_amount > D_ZERO
                ),
                D_ZERO,
            )
        )
        tot_feas_next = (
            q2(sum((q2(g["feasible_next_contribution"]) for g in goals_serialized if g["feasible_next_contribution"] is not None), D_ZERO))
            if bal_known
            else None
        )
        tot_feas_horizon = sim_app["total_feasible_allocated"] if bal_known else None

        spendable_reconciled = (
            q2(verified_cash - held) == spendable_signed if (bal_known and verified_cash is not None and spendable_signed is not None) else True
        )
        unalloc_reconciled = (
            q2(spendable_signed - tot_alloc) == unalloc_signed
            if (bal_known and spendable_signed is not None and unalloc_signed is not None)
            else True
        )
        all_reconciled = (
            spendable_reconciled
            and unalloc_reconciled
            and sim_app["per_opportunity_within_capacity"]
            and sim_app["horizon_total_within_safe_capacity"]
            and sim_app["per_goal_reconciled"]
        )

        currencies_out[ccy] = {
            "currency": ccy,
            "allocation_integrity": {
                "valid": underfunded_gap == D_ZERO and (bal_known or tot_alloc == D_ZERO) and (ccy not in duplicate_ccys),
                "balances_known": bal_known,
                "all_active_balances_known": all_known,
                "unknown_balance_accounts": unk_accts,
                "active_cash_balance": money_str(verified_cash) if verified_cash is not None else None,
                "held_funds_excluded": money_str(held),
                "available_spendable_balance": money_str(spendable_avail) if spendable_avail is not None else None,
                "signed_spendable_balance": money_str(spendable_signed) if spendable_signed is not None else None,
                "total_allocated_to_goals": money_str(tot_alloc),
                "unallocated_spendable_balance": money_str(unalloc_signed) if unalloc_signed is not None else None,
                "over_allocated_amount": money_str(underfunded_gap),
                "underfunded_gap": money_str(underfunded_gap),
                "requires_owner_review": underfunded_gap > D_ZERO,
                "approved_amounts_preserved": True,
                "uncertain_receivables_excluded": money_str(unc_recv_amt),
                "uncertain_receivables_count": unc_recv_cnt,
            },
            "contribution_capacity": {
                "horizon_end_date": horizon_end.isoformat() if horizon_end is not None else None,
                "income_cycle_days": cyc_days,
                "opportunity_count": len(opp_dates),
                "next_opportunity_date": first_opp_date.isoformat() if first_opp_date is not None else None,
                "safe_horizon_capacity_confirmed": money_str(cons_tot_cap) if (bal_known and cons_tot_cap is not None) else None,
                "safe_horizon_capacity_expected_with_uncertain_receipts": (
                    money_str(exp_tot_cap) if (bal_known and exp_tot_cap is not None) else None
                ),
                "uncertain_reimbursements_excluded_from_capacity": money_str(unc_excl_fc),
                "total_planned_per_cycle": money_str(tot_planned_per_cyc),
                "total_feasible_next_opportunity": money_str(tot_feas_next) if tot_feas_next is not None else None,
                "total_feasible_in_horizon": money_str(tot_feas_horizon) if tot_feas_horizon is not None else None,
                "budget_projected_surplus_per_cycle": money_str(budget_surplus) if budget_surplus is not None else None,
                "forecast_shortfall_warning": fc_shortfall,
                "opportunities": sim_app["opportunity_ledger"],
            },
            "reconciliation": {
                "spendable_cash_reconciled": spendable_reconciled,
                "unallocated_cash_reconciled": unalloc_reconciled,
                "per_opportunity_within_capacity": sim_app["per_opportunity_within_capacity"],
                "horizon_total_within_safe_capacity": sim_app["horizon_total_within_safe_capacity"],
                "per_goal_target_reconciled": sim_app["per_goal_reconciled"],
                "all_invariants_reconciled": all_reconciled,
            },
            "totals": {
                "goal_count": len(goals_serialized),
                "closed_goal_count": len(closed_serialized),
                "excluded_future_goals_count": excluded_future_by_ccy.get(ccy, 0),
                "total_target": money_str(tot_target),
                "total_allocated": money_str(tot_alloc),
                "total_remaining": money_str(tot_rem),
                "overall_progress_pct": str(pct(tot_alloc, tot_target)) if tot_target > D_ZERO else None,
            },
            "disclosures": ccy_disclosures,
            "quote_validation_issues": ccy_quote_issues,
            "goals": goals_serialized,
            "closed_goals": closed_serialized,
        }

        charts_out[ccy] = {
            "savings_goal_progress": {
                "chart_type": "progress_bars",
                "title": f"Savings Goals Progress ({ccy})",
                "currency": ccy,
                "labels": [g["name"] for g in goals_serialized],
                "allocated_values": [g["allocated_amount"] for g in goals_serialized],
                "remaining_values": [g["remaining_amount"] for g in goals_serialized],
                "target_values": [g["target_amount"] for g in goals_serialized],
                "repriced_target_values": [g["repriced_target_amount"] for g in goals_serialized],
                "progress_pcts": [g["progress_pct"] for g in goals_serialized],
            }
        }

    return {
        "feature": "savings_goals",
        "as_of_date": eff_as_of.isoformat(),
        "requested_as_of_date": req_as_of.isoformat(),
        "as_of_date_clamped": as_of_clamped,
        "filters": {
            "currency": ccy_filter,
            "country": country.strip() if country else None,
            "horizon_cycles": horizon_cycles,
            "horizon_days": horizon_days,
        },
        "allocation_valid": alloc_ok,
        "allocation_errors": alloc_errors,
        "goal_validation_issues": goal_validation_issues,
        "warnings": top_warnings,
        "currencies": currencies_out,
        "charts": charts_out,
    }
