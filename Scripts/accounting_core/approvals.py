"""Genuine owner approval workflow separation & complete operation binding (`approvals.py`).

Audit Round 2 upgrades (Section 3 & Section 8):
- Binds every commit approval via SHA-256 to the COMPLETE normalized transaction operation
  (account identity, transaction ID, transaction type, all items/categories/quantities/prices/taxes,
  independent receipt subtotal/tax/total, bank deduction, purchase & account currency, exchange rate,
  balance before & after, local date/time/country/timezone/UTC offset, original bank timestamp/timezone,
  GPS coordinates & location name, counterparty account & full transfer leg, obligations, settlement
  targets, income-cycle changes, and original evidence paths + SHA-256 hashes).
- Captures a canonical state snapshot at review time (account balance, counterparty balance,
  account active status, target obligation remaining amounts, active income cycle) and re-verifies
  BOTH the operation binding AND canonical state freshness INSIDE `ExecutionLock` immediately
  before performing any mutations!
- Detects and blocks approval replay even if execution crashed after commitment and before
  persisting `"used": True`.
- Adds explicit owner-approved resolution records for overwriting manually edited Master workbooks.

Security Boundary Note (Transparent Limitation):
This local approval mechanism prevents routine AI automation workflows from self-approving via
CLI Boolean flags and cryptographically binds owner approval to exact reviewed operations,
canonical state, and file hashes. Because the system runs locally without an external KMS or
separate OS privilege account, a process running with unrestricted write access under the owner's
own OS account cannot be fully sandboxed merely through local Python approval records.
"""

from __future__ import annotations

import hashlib
import json
import uuid
from datetime import datetime
from decimal import Decimal
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple

from .excel_engine import get_latest_account_balance
from .html_proof import sha256_file
from .models import EvidenceItem, TransactionRecord
from .money import money_str, quantize_money
from .numbering import normalize_tx_id, tx_ids_equivalent
from .paths import ProjectPaths, atomic_write_json, validate_safe_id_token
from .registry import AccountRegistry


def canonical_payload_digest(payload: Dict[str, Any]) -> str:
    """Compute a deterministic SHA-256 digest of a normalized dictionary."""
    serialized = json.dumps(payload, sort_keys=True, separators=(",", ":"), ensure_ascii=False)
    return hashlib.sha256(serialized.encode("utf-8")).hexdigest()


def approval_file_path(paths: ProjectPaths, approval_id: str) -> Path:
    safe_id = validate_safe_id_token("approval_id", approval_id)
    return paths.temporary_dir / "approvals" / f"{safe_id}.json"


def proposal_file_path(paths: ProjectPaths, proposal_id: str) -> Path:
    safe_id = validate_safe_id_token("proposal_id", proposal_id)
    return paths.temporary_dir / "proposals" / f"{safe_id}.json"


def _require_interactive_phrase(
    interactive_confirmed: bool,
    owner_confirmation_text: str,
    expected_phrase: str,
    *,
    non_interactive_msg: str,
    mismatch_label: str,
) -> None:
    if not interactive_confirmed:
        raise PermissionError(non_interactive_msg)
    if owner_confirmation_text.strip().upper() != expected_phrase:
        raise PermissionError(
            f"{mismatch_label} mismatch. Expected '{expected_phrase}', "
            f"got '{owner_confirmation_text.strip()}'."
        )


def _load_typed_approval(
    paths: ProjectPaths,
    approval_id: str,
    expected_action_type: str,
    *,
    missing_msg: str,
    wrong_type_msg: str,
    consumed_msg: str,
    allow_consumed: bool = False,
) -> Dict[str, Any]:
    target = approval_file_path(paths, approval_id)
    if not target.exists():
        raise PermissionError(missing_msg)
    try:
        approval = json.loads(target.read_text(encoding="utf-8"))
    except Exception as exc:
        raise PermissionError(f"Corrupted approval record '{approval_id}': {exc}") from exc
    if not isinstance(approval, dict):
        raise PermissionError(f"Malformed approval record '{approval_id}': expected JSON object.")
    if approval.get("action_type") != expected_action_type:
        raise PermissionError(wrong_type_msg)
    if approval.get("used") and not allow_consumed:
        raise PermissionError(consumed_msg)
    return approval


def _normalize_payload_evidence_paths(
    paths: ProjectPaths, payload: Dict[str, Any]
) -> Tuple[Dict[str, Any], Dict[str, str]]:
    """Normalize evidence paths in a raw payload to portable project-relative POSIX paths and compute SHA-256."""
    cloned = json.loads(json.dumps(payload))
    ev_hashes: Dict[str, str] = {}
    for ev in cloned.get("evidence_files") or []:
        abs_p = paths.resolve_relative(str(ev["path"]))
        if not abs_p.exists():
            raise FileNotFoundError(f"Evidence file not found for proposal: {ev['path']}")
        rel_p = paths.to_relative_posix(abs_p)
        ev["path"] = rel_p
        ev_hashes[rel_p] = sha256_file(abs_p)
    return cloned, ev_hashes


def _serialize_leg_for_approval(tx: TransactionRecord) -> Dict[str, Any]:
    """Serialize EVERY financial and metadata field of a TransactionRecord for approval binding."""
    ccy = tx.currency
    p_ccy = tx.purchase_currency or ccy
    cp_ccy = tx.counterparty_currency or ccy
    fxd_ccy = tx.fx_difference_currency or ccy
    running = quantize_money(tx.balance_before, currency=ccy)
    norm_items: List[Dict[str, Any]] = []
    for it in tx.items:
        final_p = quantize_money(it.final_price, currency=ccy)
        if tx.flow_direction == "outgoing":
            running = quantize_money(running - final_p, currency=ccy)
        elif tx.flow_direction == "incoming":
            running = quantize_money(running + final_p, currency=ccy)
        it_dict = it.to_dict(currency=ccy)
        it_dict["running_balance"] = money_str(running, currency=ccy)
        norm_items.append(it_dict)

    return {
        "transaction_id": normalize_tx_id(tx.transaction_id),
        "account_id": tx.account_id,
        "account_display_name": tx.account_display_name,
        "currency": tx.currency.upper(),
        "transaction_type": tx.transaction_type,
        "flow_direction": tx.flow_direction,
        "is_canonical": bool(tx.is_canonical),
        "title": tx.title,
        "summary_description": tx.summary_description,
        "primary_category": tx.primary_category,
        "primary_subcategory": tx.primary_subcategory,
        "income_cycle": tx.income_cycle,
        "local_date": tx.local_date.isoformat(),
        "local_time": tx.observed_time_iso(),
        **(
            {
                "time_precision": tx.time_precision,
                **(
                    {
                        "local_time_range_start": tx.local_time_range_start.strftime("%H:%M:%S"),
                        "local_time_range_end": tx.local_time_range_end.strftime("%H:%M:%S"),
                    }
                    if (
                        tx.time_precision == "time_range"
                        and tx.local_time_range_start is not None
                        and tx.local_time_range_end is not None
                    )
                    else {}
                ),
            }
            if tx.time_precision != "exact"
            else {}
        ),
        "country": tx.country,
        "local_timezone": tx.local_timezone,
        "utc_offset": tx.utc_offset,
        "bank_timestamp": tx.bank_timestamp,
        "bank_timezone": tx.bank_timezone,
        **({"posting_date": tx.posting_date.isoformat()} if tx.posting_date is not None else {}),
        **({"dst_ambiguity_status": tx.dst_ambiguity_status} if tx.dst_ambiguity_status else {}),
        "gps_coordinates": tx.gps_coordinates,
        "location_name": tx.location_name,
        "merchant": tx.merchant,
        "receipt_number": tx.receipt_number,
        "bank_reference": tx.bank_reference,
        **({"bank_recipient_name": tx.bank_recipient_name} if tx.bank_recipient_name else {}),
        **({"attribution_confirmed": True} if tx.attribution_confirmed else {}),
        **({"pending_hold_id": tx.pending_hold_id} if tx.pending_hold_id else {}),
        **(
            {"pending_hold_final_capture": bool(tx.pending_hold_final_capture)}
            if tx.pending_hold_id or any("hold_id=" in str(item.note or "") for item in tx.items)
            else {}
        ),
        **({"late_capture_flag": True} if tx.late_capture_flag else {}),
        **({"instruction_reference": tx.instruction_reference} if tx.instruction_reference else {}),
        **({"cross_date_sweep": True} if tx.cross_date_sweep else {}),
        "purchase_currency": tx.purchase_currency.upper() if tx.purchase_currency else None,
        "purchase_amount": money_str(tx.purchase_amount, currency=p_ccy) if tx.purchase_amount is not None else None,
        "exchange_rate": str(tx.exchange_rate) if tx.exchange_rate is not None else None,
        **({"quoted_exchange_rate": str(tx.quoted_exchange_rate)} if tx.quoted_exchange_rate is not None else {}),
        **({"fee_breakdown_status": tx.fee_breakdown_status} if tx.fee_breakdown_status else {}),
        **(
            {
                "fx_difference_amount": money_str(tx.fx_difference_amount, currency=fxd_ccy),
                "fx_difference_currency": tx.fx_difference_currency or tx.currency,
            }
            if tx.fx_difference_amount is not None
            else {}
        ),
        "receipt_subtotal": money_str(tx.receipt_subtotal, currency=p_ccy) if tx.receipt_subtotal is not None else None,
        "receipt_tax_total": money_str(tx.receipt_tax_total, currency=p_ccy) if tx.receipt_tax_total is not None else None,
        "receipt_final_total": money_str(tx.receipt_final_total, currency=p_ccy) if tx.receipt_final_total is not None else None,
        "receipt_discount_total": money_str(tx.receipt_discount_total, currency=ccy),
        "receipt_service_charge": money_str(tx.receipt_service_charge, currency=ccy),
        "receipt_rounding_adjustment": money_str(tx.receipt_rounding_adjustment, currency=ccy),
        "bank_deduction": money_str(tx.bank_deduction, currency=ccy) if tx.bank_deduction is not None else None,
        **({"tip_amount": money_str(tx.tip_amount, currency=ccy)} if tx.tip_amount is not None else {}),
        **({"excess_refund_reason": tx.excess_refund_reason} if tx.excess_refund_reason else {}),
        **({"excess_refund_classification": tx.excess_refund_classification} if tx.excess_refund_classification else {}),
        **({"refund_allocations": list(tx.refund_allocations)} if tx.refund_allocations else {}),
        **({"cancellation_policy": tx.cancellation_policy} if tx.cancellation_policy else {}),
        **({"gift_card_cost_basis": money_str(tx.gift_card_cost_basis, currency=ccy)} if tx.gift_card_cost_basis is not None else {}),
        **({"gift_card_face_value": money_str(tx.gift_card_face_value, currency=ccy)} if tx.gift_card_face_value is not None else {}),
        **({"shared_split_details": dict(tx.shared_split_details)} if tx.shared_split_details else {}),
        "verified_total": money_str(tx.verified_total, currency=ccy),
        "balance_before": money_str(tx.balance_before, currency=ccy),
        "balance_after": money_str(tx.balance_after, currency=ccy),
        "counterparty_account_id": tx.counterparty_account_id,
        "counterparty_account_display": tx.counterparty_account_display,
        "counterparty_currency": tx.counterparty_currency,
        "counterparty_amount": money_str(tx.counterparty_amount, currency=cp_ccy) if tx.counterparty_amount is not None else None,
        **(
            {
                "event_leg_count": tx.event_leg_count,
                "event_leg_role": tx.event_leg_role,
                "event_account_ids": sorted(str(a) for a in tx.event_account_ids),
            }
            if tx.event_leg_count is not None
            else {}
        ),
        "related_transaction_ids": sorted(set(str(x) for x in tx.related_transaction_ids)),
        "item_count": len(tx.items),
        "items": norm_items,
        "obligations": [ob.to_dict() for ob in tx.obligations],
    }


def build_canonical_approval_document(
    paths: ProjectPaths,
    tx: TransactionRecord,
    source_evidence_files: Optional[List[Tuple[EvidenceItem, Path]]] = None,
    *,
    counterparty_tx: Optional[TransactionRecord] = None,
    additional_legs: Optional[List[TransactionRecord]] = None,
    settlement_targets: Optional[List[Dict[str, Any]]] = None,
    opening_balance_if_uninitialized: Optional[Decimal] = None,
    counterparty_opening_balance: Optional[Decimal] = None,
    additional_opening_balances: Optional[Dict[str, Decimal]] = None,
    start_new_income_cycle: bool = False,
    previous_income_cycle: Optional[str] = None,
) -> Tuple[Dict[str, Any], Dict[str, str]]:
    """Build the complete, deterministic, normalized operation document bound to owner approval."""
    ev_entries: List[Dict[str, Any]] = []
    ev_hashes: Dict[str, str] = {}
    for ev, src_path in source_evidence_files or []:
        abs_p = paths.resolve_relative(src_path)
        if not abs_p.exists():
            raise FileNotFoundError(f"Evidence file not found for approval binding: {src_path}")
        rel_p = paths.to_relative_posix(abs_p)
        h = sha256_file(abs_p)
        ev_hashes[rel_p] = h
        ev_entries.append(
            {
                "relative_path": rel_p,
                "sha256": h,
                "evidence_type": ev.evidence_type,
                "original_filename": ev.original_filename,
            }
        )
    ev_entries.sort(key=lambda e: (e["relative_path"], e["sha256"]))

    norm_settlements: List[Dict[str, Any]] = []
    for st in settlement_targets or []:
        rec: Dict[str, Any] = {
            "original_tx_id": normalize_tx_id(str(st["original_tx_id"])),
            "obligation_id": str(st["obligation_id"]),
            "amount": money_str(st["amount"]),
            "is_forfeiture": bool(st.get("is_forfeiture", False)),
            "is_write_off": bool(st.get("is_write_off", False)),
            "note": str(st.get("note") or ""),
        }
        if st.get("is_reversal"):
            rec["is_reversal"] = True
        if st.get("is_denial"):
            rec["is_denial"] = True
        if st.get("allow_cross_currency"):
            rec["allow_cross_currency"] = True
        if st.get("event_type") and st.get("event_type") != "settlement":
            rec["event_type"] = str(st["event_type"]).strip().lower()
        if st.get("rejected_claim_personal_cost"):
            rec["rejected_claim_personal_cost"] = True
        norm_settlements.append(rec)
    norm_settlements.sort(
        key=lambda s: (
            s["original_tx_id"],
            s["obligation_id"],
            s["amount"] or "",
            s["is_forfeiture"],
            s["is_write_off"],
            bool(s.get("is_reversal", False)),
            bool(s.get("is_denial", False)),
            bool(s.get("allow_cross_currency", False)),
            s["note"],
        )
    )

    doc = {
        "approval_schema_version": "2.0.0",
        "primary_transaction": _serialize_leg_for_approval(tx),
        "counterparty_transaction": (
            _serialize_leg_for_approval(counterparty_tx) if counterparty_tx is not None else None
        ),
        **(
            {
                "additional_transactions": [
                    _serialize_leg_for_approval(leg)
                    for leg in sorted(additional_legs, key=lambda l: (l.account_id, l.event_leg_role or ""))
                ]
            }
            if additional_legs
            else {}
        ),
        "settlement_targets": norm_settlements,
        "income_cycle_changes": {
            "income_cycle": tx.income_cycle,
            "start_new_income_cycle": bool(start_new_income_cycle),
            "previous_income_cycle": previous_income_cycle or None,
        },
        "opening_balances": {
            "primary_opening_balance": (
                money_str(opening_balance_if_uninitialized, currency=tx.currency)
                if opening_balance_if_uninitialized is not None
                else None
            ),
            "counterparty_opening_balance": (
                money_str(
                    counterparty_opening_balance,
                    currency=counterparty_tx.currency if counterparty_tx is not None else None,
                )
                if counterparty_opening_balance is not None
                else None
            ),
            **(
                {
                    "additional_opening_balances": {
                        k: money_str(
                            v,
                            currency=next((l.currency for l in (additional_legs or []) if l.account_id == k), None),
                        )
                        for k, v in sorted(additional_opening_balances.items())
                        if v is not None
                    }
                }
                if additional_opening_balances
                else {}
            ),
        },
        "evidence": ev_entries,
    }
    return doc, ev_hashes


def capture_canonical_state_snapshot(
    paths: ProjectPaths,
    registry: AccountRegistry,
    tx: TransactionRecord,
    *,
    counterparty_tx: Optional[TransactionRecord] = None,
    additional_legs: Optional[List[TransactionRecord]] = None,
    settlement_targets: Optional[List[Dict[str, Any]]] = None,
    _pre_scanned_workbooks: Optional[Dict[str, Any]] = None,
) -> Dict[str, Any]:
    """Capture relevant canonical state at review/approval time to detect stale approvals before commit."""
    acc = registry.get_account(tx.account_id)
    if acc is None:
        raise ValueError(f"Unknown account_id: {tx.account_id}")
    wb_path = paths.account_workbook(acc.relative_folder, tx.year)
    primary_bal, primary_sheet, _ = get_latest_account_balance(
        wb_path, tx.income_cycle, _pre_scanned_workbooks=_pre_scanned_workbooks
    )

    cp_state: Optional[Dict[str, Any]] = None
    if counterparty_tx is not None:
        cp_acc = registry.get_account(counterparty_tx.account_id)
        if cp_acc is None:
            raise ValueError(f"Unknown counterparty_account_id: {counterparty_tx.account_id}")
        cp_wb = paths.account_workbook(cp_acc.relative_folder, counterparty_tx.year)
        cp_bal, cp_sheet, _ = get_latest_account_balance(
            cp_wb, counterparty_tx.income_cycle, _pre_scanned_workbooks=_pre_scanned_workbooks
        )
        cp_state = {
            "account_id": cp_acc.account_id,
            "status": cp_acc.status,
            "currency": cp_acc.currency,
            "latest_balance": money_str(cp_bal, currency=cp_acc.currency) if cp_bal is not None else None,
            "sheet": cp_sheet,
            "workbook_sha256": sha256_file(cp_wb) if cp_wb.exists() else None,
        }

    additional_accounts_state: List[Dict[str, Any]] = []
    for add_leg in sorted(additional_legs or [], key=lambda l: l.account_id):
        add_acc = registry.get_account(add_leg.account_id)
        if add_acc is None:
            raise ValueError(f"Unknown additional leg account_id: {add_leg.account_id}")
        add_wb = paths.account_workbook(add_acc.relative_folder, add_leg.year)
        add_bal, add_sheet, _ = get_latest_account_balance(
            add_wb, add_leg.income_cycle, _pre_scanned_workbooks=_pre_scanned_workbooks
        )
        additional_accounts_state.append(
            {
                "account_id": add_acc.account_id,
                "status": add_acc.status,
                "currency": add_acc.currency,
                "latest_balance": money_str(add_bal, currency=add_acc.currency) if add_bal is not None else None,
                "sheet": add_sheet,
                "workbook_sha256": sha256_file(add_wb) if add_wb.exists() else None,
            }
        )

    obligations_state: List[Dict[str, Any]] = []
    if settlement_targets:
        from .settlements import find_all_obligations

        all_obs = find_all_obligations(
            paths, registry, only_open=False, _pre_scanned_workbooks=_pre_scanned_workbooks
        )
        for st in settlement_targets:
            orig_tid = normalize_tx_id(str(st["original_tx_id"]))
            ob_id = str(st["obligation_id"])
            matched = next(
                (
                    o
                    for o in all_obs
                    if tx_ids_equivalent(o["transaction_id"], orig_tid)
                    and o["obligation"].obligation_id == ob_id
                ),
                None,
            )
            obligations_state.append(
                {
                    "original_tx_id": orig_tid,
                    "obligation_id": ob_id,
                    "exists": matched is not None,
                    "status": matched["obligation"].status if matched else None,
                    "remaining_amount": (
                        money_str(matched["obligation"].remaining_amount) if matched else None
                    ),
                    "settled_amount": (
                        money_str(matched["obligation"].settled_amount) if matched else None
                    ),
                    "forfeited_amount": (
                        money_str(matched["obligation"].forfeited_amount) if matched else None
                    ),
                    "written_off_amount": (
                        money_str(matched["obligation"].written_off_amount) if matched else None
                    ),
                    "adjustments_count": len(matched["obligation"].adjustments) if matched else None,
                }
            )
        obligations_state.sort(key=lambda o: (o["original_tx_id"], o["obligation_id"]))

    from .pending_events import snapshot_pending_hold_state

    pending_hold_state = snapshot_pending_hold_state(paths, registry, tx)

    return {
        "primary_account": {
            "account_id": acc.account_id,
            "status": acc.status,
            "currency": acc.currency,
            "latest_balance": money_str(primary_bal) if primary_bal is not None else None,
            "sheet": primary_sheet,
            "workbook_sha256": sha256_file(wb_path) if wb_path.exists() else None,
        },
        "counterparty_account": cp_state,
        **({"additional_accounts": additional_accounts_state} if additional_accounts_state else {}),
        "settlement_obligations": obligations_state,
        "pending_holds": pending_hold_state,
        "active_income_cycle": registry.get_state("Current Active Income Cycle") or "",
    }


def create_commit_proposal(
    paths: ProjectPaths,
    payload: Dict[str, Any],
    preview: Dict[str, Any],
    prepared_by: str = "ai_assisted",
    *,
    canonical_operation: Optional[Dict[str, Any]] = None,
    evidence_hashes: Optional[Dict[str, str]] = None,
    state_snapshot: Optional[Dict[str, Any]] = None,
) -> Dict[str, Any]:
    """Step 1 (Prepare): Persist a reviewable proposal bound to complete normalized operation,
    evidence SHA-256 hashes, and canonical account state snapshot.
    """
    if not preview.get("validation", {}).get("ok", False):
        raise ValueError(
            f"Cannot create commit proposal while validation errors exist: "
            f"{preview.get('validation', {}).get('errors')}"
        )

    norm_payload, ev_hashes_from_payload = _normalize_payload_evidence_paths(paths, payload)
    raw_payload_sha = canonical_payload_digest(norm_payload)
    ev_hashes = dict(evidence_hashes) if evidence_hashes is not None else ev_hashes_from_payload

    if canonical_operation is not None:
        operation_sha = canonical_payload_digest(canonical_operation)
        primary_op = canonical_operation.get("primary_transaction") or {}
        tx_id = str(primary_op.get("transaction_id") or payload.get("transaction_id") or "")
        account_id = str(primary_op.get("account_id") or payload.get("account_id") or "")
    else:
        operation_sha = raw_payload_sha
        tx_id = str(payload.get("transaction_id") or preview.get("transaction_id") or "")
        account_id = str(payload.get("account_id") or "")

    proposal_id = f"PROP-{datetime.now().strftime('%Y%m%d%H%M%S')}-{uuid.uuid4().hex[:6]}"

    record = {
        "proposal_id": proposal_id,
        "status": "PENDING_OWNER_APPROVAL",
        "created_at": datetime.now().isoformat(timespec="seconds"),
        "prepared_by": prepared_by,
        "transaction_id": tx_id,
        "account_id": account_id,
        "payload_sha256": operation_sha,
        "operation_sha256": operation_sha,
        "raw_payload_sha256": raw_payload_sha,
        "evidence_hashes": ev_hashes,
        "state_snapshot": state_snapshot,
        "canonical_operation": canonical_operation,
        "payload": norm_payload,
        "preview": preview,
    }
    target = proposal_file_path(paths, proposal_id)
    atomic_write_json(target, record)
    return record


def load_proposal(paths: ProjectPaths, proposal_id: str) -> Dict[str, Any]:
    target = proposal_file_path(paths, proposal_id)
    if not target.exists():
        raise FileNotFoundError(f"Commit proposal not found: {proposal_id}")
    try:
        data = json.loads(target.read_text(encoding="utf-8"))
    except Exception as exc:
        raise ValueError(f"Corrupted commit proposal '{proposal_id}': {exc}") from exc
    if not isinstance(data, dict):
        raise ValueError(f"Malformed commit proposal '{proposal_id}': expected JSON object.")
    return data


def record_owner_commit_approval(
    paths: ProjectPaths,
    proposal_id: str,
    *,
    owner_confirmation_text: str,
    interactive_confirmed: bool = False,
) -> Dict[str, Any]:
    """Step 3 (Owner Approval for Commit): Persists a cryptographic approval binding to the
    COMPLETE normalized transaction, evidence hashes, and canonical state snapshot.
    """
    proposal = load_proposal(paths, proposal_id)
    expected_phrase = f"APPROVE {proposal['payload_sha256'][:8].upper()}"
    _require_interactive_phrase(
        interactive_confirmed,
        owner_confirmation_text,
        expected_phrase,
        non_interactive_msg="Commit approval MUST be performed interactively by the owner after reviewing the proposal.",
        mismatch_label="Owner confirmation",
    )

    for rel_p, recorded_sha in (proposal.get("evidence_hashes") or {}).items():
        abs_p = paths.resolve_relative(rel_p)
        if not abs_p.exists():
            raise FileNotFoundError(f"Evidence file disappeared before approval: {rel_p}")
        if sha256_file(abs_p) != recorded_sha:
            raise ValueError(
                f"Evidence file '{rel_p}' changed since proposal creation; regenerate proposal before approving."
            )

    approval_id = f"APPR-COMMIT-{datetime.now().strftime('%Y%m%d%H%M%S')}-{uuid.uuid4().hex[:6]}"
    approval = {
        "approval_id": approval_id,
        "action_type": "commit",
        "proposal_id": proposal_id,
        "transaction_id": proposal.get("transaction_id"),
        "account_id": proposal.get("account_id"),
        "payload_sha256": proposal["payload_sha256"],
        "operation_sha256": proposal.get("operation_sha256") or proposal["payload_sha256"],
        "raw_payload_sha256": proposal.get("raw_payload_sha256") or proposal["payload_sha256"],
        "evidence_hashes": dict(proposal.get("evidence_hashes") or {}),
        "state_snapshot": proposal.get("state_snapshot"),
        "approved_at": datetime.now().isoformat(timespec="seconds"),
        "approved_by_mode": "interactive_owner",
        "confirmation_token": expected_phrase,
        "used": False,
        "invalidated": False,
        "invalidation_reason": None,
    }
    atomic_write_json(approval_file_path(paths, approval_id), approval)
    return approval


def _invalidate_approval_file(paths: ProjectPaths, approval_id: str, reason: str) -> Optional[str]:
    target = approval_file_path(paths, approval_id)
    if target.exists():
        try:
            data = json.loads(target.read_text(encoding="utf-8"))
            data["invalidated"] = True
            data["invalidation_reason"] = reason
            data["invalidated_at"] = datetime.now().isoformat(timespec="seconds")
            atomic_write_json(target, data)
        except Exception as exc:
            return f"Warning: could not persist invalidation to '{target.name}': {exc}"
    return None


def verify_commit_approval(
    paths: ProjectPaths,
    approval_id: str,
    payload: Optional[Dict[str, Any]] = None,
    *,
    registry: Optional[AccountRegistry] = None,
    tx: Optional[TransactionRecord] = None,
    source_evidence_files: Optional[List[Tuple[EvidenceItem, Path]]] = None,
    counterparty_tx: Optional[TransactionRecord] = None,
    additional_legs: Optional[List[TransactionRecord]] = None,
    settlement_targets: Optional[List[Dict[str, Any]]] = None,
    opening_balance_if_uninitialized: Optional[Decimal] = None,
    counterparty_opening_balance: Optional[Decimal] = None,
    additional_opening_balances: Optional[Dict[str, Decimal]] = None,
    start_new_income_cycle: bool = False,
    previous_income_cycle: Optional[str] = None,
    check_state_freshness: bool = True,
    check_canonical_replay: bool = True,
    canonical_txs: Optional[List[Dict[str, Any]]] = None,
    _pre_scanned_workbooks: Optional[Dict[str, Any]] = None,
) -> Dict[str, Any]:
    """Step 4 Guard: Independently verify persisted commit approval against:
    1. Exact complete normalized operation (`operation_sha256`) and/or raw payload (`raw_payload_sha256`)
    2. Exact current SHA-256 of EVERY source evidence file on disk
    3. Replay prevention (not already consumed AND transaction not already committed in canonical Excel)
    4. Canonical state freshness (balances, account statuses, target obligations, active cycle unchanged).
    """
    if not approval_id or not str(approval_id).strip():
        raise PermissionError(
            "Valid persisted owner commit approval ID is required. "
            "An unverified Boolean flag cannot substitute for a persisted approval record."
        )
    approval = _load_typed_approval(
        paths,
        approval_id,
        "commit",
        missing_msg=(
            f"Valid persisted owner commit approval '{approval_id}' not found. "
            "Run owner approval interactively before committing."
        ),
        wrong_type_msg=f"Approval '{approval_id}' is not a commit approval.",
        consumed_msg=f"Commit approval '{approval_id}' has already been consumed (replay blocked).",
    )
    if approval.get("invalidated"):
        raise PermissionError(
            f"APPROVAL INVALIDATED: Approval '{approval_id}' was previously invalidated: "
            f"{approval.get('invalidation_reason')}. Review and approve an updated proposal."
        )

    approved_tx_id = str(approval.get("transaction_id") or "").strip()
    if check_canonical_replay and registry is not None and approved_tx_id:
        tx_list = canonical_txs if canonical_txs is not None else registry.scan_all_canonical_transactions()
        for occ in tx_list:
            if tx_ids_equivalent(occ["tx_id"], approved_tx_id):
                mark_approval_consumed(paths, approval_id, committed_tx_id=approved_tx_id)
                raise PermissionError(
                    f"APPROVAL REPLAY BLOCKED: Transaction '{approved_tx_id}' is already committed in "
                    f"canonical Excel ({occ['workbook_rel']}); approval '{approval_id}' marked consumed."
                )

    approved_ev = approval.get("evidence_hashes") or {}

    if tx is not None:
        canonical_op, current_ev_hashes = build_canonical_approval_document(
            paths=paths,
            tx=tx,
            source_evidence_files=source_evidence_files,
            counterparty_tx=counterparty_tx,
            additional_legs=additional_legs,
            settlement_targets=settlement_targets,
            opening_balance_if_uninitialized=opening_balance_if_uninitialized,
            counterparty_opening_balance=counterparty_opening_balance,
            additional_opening_balances=additional_opening_balances,
            start_new_income_cycle=start_new_income_cycle,
            previous_income_cycle=previous_income_cycle,
        )
        current_op_sha = canonical_payload_digest(canonical_op)
        expected_op_sha = approval.get("operation_sha256") or approval.get("payload_sha256")
        if current_op_sha != expected_op_sha:
            raise PermissionError(
                f"APPROVAL INVALIDATED: Normalized transaction operation differs from owner-approved "
                f"operation (approved {str(expected_op_sha)[:12]}... != current {current_op_sha[:12]}...). "
                "Obtain fresh owner approval for the modified transaction."
            )
        if current_ev_hashes != approved_ev:
            raise PermissionError(
                "APPROVAL INVALIDATED: One or more evidence files changed or were substituted after owner approval."
            )

        saved_state = approval.get("state_snapshot")
        if check_state_freshness and registry is not None and saved_state is not None:
            current_state = capture_canonical_state_snapshot(
                paths,
                registry,
                tx,
                counterparty_tx=counterparty_tx,
                additional_legs=additional_legs,
                settlement_targets=settlement_targets,
                _pre_scanned_workbooks=_pre_scanned_workbooks,
            )
            if current_state != saved_state:
                reason = (
                    "Canonical account balances, workbook state, target obligations, or active income "
                    "cycle changed since owner preview/approval."
                )
                inv_warn = _invalidate_approval_file(paths, approval_id, reason)
                suffix = f" ({inv_warn})" if inv_warn else ""
                raise PermissionError(
                    f"APPROVAL INVALIDATED: {reason} Regenerate preview and obtain fresh owner approval.{suffix}"
                )

    if payload is not None:
        norm_payload, current_ev_hashes_raw = _normalize_payload_evidence_paths(paths, payload)
        current_raw_digest = canonical_payload_digest(norm_payload)
        expected_raw = approval.get("raw_payload_sha256") or approval.get("payload_sha256")
        if current_raw_digest != expected_raw:
            raise PermissionError(
                f"APPROVAL INVALIDATED: Transaction payload changed after owner approval "
                f"(approved digest {str(expected_raw)[:12]}... != current {current_raw_digest[:12]}...). "
                "Obtain fresh owner approval for the modified transaction."
            )
        if current_ev_hashes_raw != approved_ev:
            raise PermissionError(
                "APPROVAL INVALIDATED: One or more evidence files changed or were substituted after owner approval."
            )

    if tx is None and payload is None:
        raise ValueError("verify_commit_approval requires either `tx` or `payload`.")

    return approval


def mark_approval_consumed(
    paths: ProjectPaths,
    approval_id: str,
    committed_tx_id: Optional[str] = None,
) -> None:
    target = approval_file_path(paths, approval_id)
    if target.exists():
        try:
            data = json.loads(target.read_text(encoding="utf-8"))
        except Exception as exc:
            raise PermissionError(f"Corrupted approval record '{approval_id}': {exc}") from exc
        if not isinstance(data, dict):
            raise PermissionError(f"Malformed approval record '{approval_id}': expected JSON object.")
        data["used"] = True
        data["consumed_at"] = datetime.now().isoformat(timespec="seconds")
        if committed_tx_id:
            data["committed_tx_id"] = committed_tx_id
        atomic_write_json(target, data)


def record_owner_deletion_approval(
    paths: ProjectPaths,
    *,
    transaction_id: str,
    account_id: str,
    html_proof_relative_path: str,
    html_proof_sha256: str,
    raw_file_hashes: Dict[str, str],
    owner_confirmation_text: str,
    interactive_confirmed: bool = False,
) -> Dict[str, Any]:
    """Step 5 (Separate Owner Approval for Raw Evidence Deletion):
    Bound specifically to transaction_id, account_id, finalized html_proof_relative_path,
    html_proof_sha256, and every raw file's exact project-relative path and current SHA-256 hash.
    """
    if not raw_file_hashes:
        raise ValueError("Cannot create deletion approval for zero raw files.")

    expected_phrase = f"DELETE {html_proof_sha256[:8].upper()}"
    _require_interactive_phrase(
        interactive_confirmed,
        owner_confirmation_text,
        expected_phrase,
        non_interactive_msg="Raw evidence deletion approval MUST be granted interactively by the owner after inspecting HTML proof.",
        mismatch_label="Deletion confirmation",
    )

    approval_id = f"APPR-DELETE-{datetime.now().strftime('%Y%m%d%H%M%S')}-{uuid.uuid4().hex[:6]}"
    approval = {
        "approval_id": approval_id,
        "action_type": "delete_raw",
        "transaction_id": normalize_tx_id(transaction_id),
        "account_id": account_id,
        "html_proof_relative_path": html_proof_relative_path,
        "html_proof_sha256": html_proof_sha256,
        "raw_file_hashes": dict(raw_file_hashes),
        "approved_at": datetime.now().isoformat(timespec="seconds"),
        "approved_by_mode": "interactive_owner",
        "confirmation_token": expected_phrase,
        "used": False,
    }
    atomic_write_json(approval_file_path(paths, approval_id), approval)
    return approval


def load_deletion_approval(
    paths: ProjectPaths,
    approval_id: str,
    *,
    allow_consumed: bool = False,
) -> Dict[str, Any]:
    return _load_typed_approval(
        paths,
        approval_id,
        "delete_raw",
        missing_msg=f"Valid persisted owner deletion approval '{approval_id}' not found.",
        wrong_type_msg=f"Approval '{approval_id}' is not a raw-evidence deletion approval.",
        consumed_msg=f"Deletion approval '{approval_id}' has already been consumed.",
        allow_consumed=allow_consumed,
    )


def record_owner_master_overwrite_approval(
    paths: ProjectPaths,
    *,
    year: int,
    current_master_sha256: str,
    expected_master_sha256: str,
    owner_confirmation_text: str,
    interactive_confirmed: bool = False,
) -> Dict[str, Any]:
    """Explicit owner-approved resolution for overwriting a manually edited Master workbook (Section 8)."""
    expected_phrase = f"OVERWRITE MASTER {year} {current_master_sha256[:8].upper()}"
    _require_interactive_phrase(
        interactive_confirmed,
        owner_confirmation_text,
        expected_phrase,
        non_interactive_msg="Master overwrite resolution approval MUST be granted interactively by the owner.",
        mismatch_label="Master overwrite confirmation",
    )
    approval_id = f"APPR-MASTER-{year}-{datetime.now().strftime('%Y%m%d%H%M%S')}-{uuid.uuid4().hex[:6]}"
    approval = {
        "approval_id": approval_id,
        "action_type": "master_overwrite",
        "year": int(year),
        "current_master_sha256": current_master_sha256,
        "expected_master_sha256": expected_master_sha256,
        "approved_at": datetime.now().isoformat(timespec="seconds"),
        "approved_by_mode": "interactive_owner",
        "confirmation_token": expected_phrase,
        "used": False,
    }
    atomic_write_json(approval_file_path(paths, approval_id), approval)
    return approval


def verify_master_overwrite_approval(
    paths: ProjectPaths,
    approval_id: str,
    *,
    year: int,
    current_master_sha256: str,
) -> Dict[str, Any]:
    approval = _load_typed_approval(
        paths,
        approval_id,
        "master_overwrite",
        missing_msg=f"Master overwrite approval '{approval_id}' not found.",
        wrong_type_msg=f"Approval '{approval_id}' is not a master_overwrite approval.",
        consumed_msg=f"Master overwrite approval '{approval_id}' was already consumed.",
    )
    if int(approval.get("year") or 0) != int(year):
        raise PermissionError(
            f"Master overwrite approval '{approval_id}' is for year {approval.get('year')}, not {year}."
        )
    if approval.get("current_master_sha256") != current_master_sha256:
        raise PermissionError(
            "APPROVAL INVALIDATED: Master workbook changed again after overwrite approval was granted."
        )
    return approval


def record_owner_statement_reconciliation_approval(
    paths: ProjectPaths,
    *,
    account_id: str,
    statement_id: str,
    reconciliation_plan: Dict[str, Any],
    owner_confirmation_text: str,
    interactive_confirmed: bool = False,
) -> Dict[str, Any]:
    """Persist explicit owner approval bound via SHA-256 to a statement reconciliation plan."""
    plan_sha = str(reconciliation_plan.get("plan_sha256") or canonical_payload_digest(reconciliation_plan))
    expected_phrase = f"RECONCILE {plan_sha[:8].upper()}"
    _require_interactive_phrase(
        interactive_confirmed,
        owner_confirmation_text,
        expected_phrase,
        non_interactive_msg="Statement reconciliation approval MUST be granted interactively by the owner.",
        mismatch_label="Statement reconciliation confirmation",
    )
    approval_id = f"APPR-RECON-{datetime.now().strftime('%Y%m%d%H%M%S')}-{uuid.uuid4().hex[:6]}"
    approval = {
        "approval_id": approval_id,
        "action_type": "statement_reconciliation",
        "account_id": str(account_id).strip().upper(),
        "statement_id": str(statement_id).strip(),
        "plan_sha256": plan_sha,
        "approved_at": datetime.now().isoformat(timespec="seconds"),
        "approved_by_mode": "interactive_owner",
        "confirmation_token": expected_phrase,
        "used": False,
    }
    atomic_write_json(approval_file_path(paths, approval_id), approval)
    return approval


def verify_statement_reconciliation_approval(
    paths: ProjectPaths,
    approval_id: str,
    *,
    account_id: str,
    statement_id: str,
    reconciliation_plan: Dict[str, Any],
) -> Dict[str, Any]:
    """Verify persisted owner approval matches the exact statement reconciliation plan."""
    approval = _load_typed_approval(
        paths,
        approval_id,
        "statement_reconciliation",
        missing_msg=f"Statement reconciliation approval '{approval_id}' not found.",
        wrong_type_msg=f"Approval '{approval_id}' is not a statement_reconciliation approval.",
        consumed_msg=f"Statement reconciliation approval '{approval_id}' has already been consumed.",
    )
    if str(approval.get("account_id") or "").upper() != str(account_id).strip().upper():
        raise PermissionError(
            f"Approval '{approval_id}' is bound to account '{approval.get('account_id')}', not '{account_id}'."
        )
    if str(approval.get("statement_id") or "") != str(statement_id).strip():
        raise PermissionError(
            f"Approval '{approval_id}' is bound to statement '{approval.get('statement_id')}', not '{statement_id}'."
        )
    plan_sha = str(reconciliation_plan.get("plan_sha256") or canonical_payload_digest(reconciliation_plan))
    if approval.get("plan_sha256") != plan_sha:
        raise PermissionError(
            "APPROVAL INVALIDATED: Statement reconciliation plan or canonical ledger state changed after owner approval."
        )
    return approval


def cleanup_proposal_and_approval(
    paths: ProjectPaths,
    proposal_id: Optional[str] = None,
    approval_id: Optional[str] = None,
) -> None:
    if proposal_id:
        proposal_file_path(paths, proposal_id).unlink(missing_ok=True)
    if approval_id:
        approval_file_path(paths, approval_id).unlink(missing_ok=True)
