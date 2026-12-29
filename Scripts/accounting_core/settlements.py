"""Cross-account, cross-cycle, and cross-year settlement & obligation manager.

Audit Round 1 fix (Section 2 — Make Excel Genuinely Canonical):
- Discovers ALL obligations and reloads cycle transactions directly from canonical
  account Excel workbooks (`parse_canonical_workbook`), NEVER relying on JSON to
  discover transactions or obligations.
- Rebuilds affected original Excel cycle worksheets atomically, validates formulas
  (including LibreOffice Calc when present), and synchronizes JSON sidecars from Excel.
"""

from __future__ import annotations

from decimal import Decimal
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple

import openpyxl

from .constants import CLOSED_OBLIGATION_STATUSES
from .excel_engine import (
    _EXCEL_MAX_CELL_CHARS,
    _OB_DUE_DATE_RE,
    _OB_DUE_LOG_RE,
    _format_due_log_tag,
    atomic_save_workbook,
    parse_canonical_workbook,
    rebuild_sheet_with_transactions,
    resolve_cycle_sheet_name,
    sanitize_sheet_title,
)
from .formula_eval import validate_workbook_formulas
from .json_records import (
    find_json_for_tx_id,
    index_transaction_jsons_in_dir,
    merge_and_sync_json_from_excel,
    transaction_json_path,
    write_transaction_json,
)
from .models import (
    AccountRecord,
    DueDateAmendmentRecord,
    ObligationRecord,
    SettlementPaymentRecord,
    TransactionRecord,
)
from .money import ZERO, quantize_money
from .numbering import normalize_tx_id, tx_ids_equivalent
from .paths import ProjectPaths, discover_account_workbooks, format_unreadable_wb_error
from .registry import AccountRegistry, CanonicalIntegrityError


def find_all_obligations_detailed(
    paths: ProjectPaths,
    registry: AccountRegistry,
    only_open: bool = False,
    *,
    _pre_scanned_workbooks: Optional[Dict[str, Any]] = None,
) -> Tuple[List[Dict[str, Any]], List[str]]:
    """Scan ALL canonical account Excel workbooks (active & closed, all years) for obligations,
    recording every unreadable/corrupted canonical workbook instead of silently skipping it.
    """
    results: List[Dict[str, Any]] = []
    errors: List[str] = []
    if _pre_scanned_workbooks is not None:
        errors.extend(_pre_scanned_workbooks.get("errors") or [])
        wb_entries = _pre_scanned_workbooks.get("workbooks") or []
    else:
        wb_entries = []
        canonical_start_date = None
        try:
            canonical_start_date = registry.get_canonical_start_date()
        except Exception as exc:
            errors.append(str(exc))
        accounts = registry.list_accounts(include_closed=True)
        discovered_wbs, missing_errs = discover_account_workbooks(paths, accounts)
        errors.extend(missing_errs)
        for acc, year_num, y_dir, wb_path in discovered_wbs:
            wb_rel = paths.to_relative_posix(wb_path)
            try:
                txs, _ = parse_canonical_workbook(
                    wb_path,
                    acc,
                    project_root=paths.root,
                    canonical_start_date=canonical_start_date,
                )
            except Exception as exc:
                errors.append(format_unreadable_wb_error(wb_rel, acc, y_dir.name, exc))
                continue
            wb_entries.append(
                {
                    "account": acc,
                    "year": year_num,
                    "workbook_path": wb_path,
                    "evidence_dir": y_dir / "Transaction Evidence",
                    "txs": txs,
                }
            )

    for entry in wb_entries:
        acc = entry["account"]
        year_num = entry["year"]
        wb_path = entry["workbook_path"]
        ev_dir = entry["evidence_dir"]
        json_idx: Optional[Dict[str, Path]] = None
        for tx in entry["txs"]:
            for ob in tx.obligations:
                ob.refresh_status()
                if only_open and ob.status in CLOSED_OBLIGATION_STATUSES:
                    continue
                if json_idx is None:
                    json_idx = index_transaction_jsons_in_dir(ev_dir)
                jp = json_idx.get(tx.transaction_id)
                results.append(
                    {
                        "account_id": acc.account_id,
                        "account_display": acc.display_name,
                        "year": year_num,
                        "income_cycle": tx.income_cycle,
                        "transaction_id": tx.transaction_id,
                        "source_transaction": tx,
                        "json_path": jp,
                        "evidence_dir": ev_dir,
                        "workbook_path": wb_path,
                        "obligation": ob,
                    }
                )
    return results, errors


def find_all_obligations(
    paths: ProjectPaths,
    registry: AccountRegistry,
    only_open: bool = False,
    *,
    _pre_scanned_workbooks: Optional[Dict[str, Any]] = None,
) -> List[Dict[str, Any]]:
    """Scan ALL canonical account Excel workbooks (active & closed, all years) for obligations."""
    results, errors = find_all_obligations_detailed(
        paths, registry, only_open=only_open, _pre_scanned_workbooks=_pre_scanned_workbooks
    )
    if errors:
        raise CanonicalIntegrityError(
            f"Incomplete canonical obligation scan ({len(errors)} unreadable workbook(s)): "
            + "; ".join(errors),
            errors=errors,
        )
    return results


def _reload_cycle_transactions_from_excel(
    paths: ProjectPaths,
    account: AccountRecord,
    year: int,
    income_cycle: str,
    *,
    canonical_start_date: Optional[Any] = None,
) -> Tuple[List[TransactionRecord], Dict[str, Optional[str]]]:
    """Read cycle transactions strictly from canonical Excel (merging non-financial JSON metadata if valid)."""
    wb_path = paths.account_workbook(account.relative_folder, year)
    ev_dir = paths.account_evidence_dir(account.relative_folder, year)
    target_cycle = income_cycle.strip()
    target_sheet = sanitize_sheet_title(target_cycle)

    all_txs, _ = parse_canonical_workbook(
        wb_path, account, project_root=paths.root, canonical_start_date=canonical_start_date
    )
    json_idx = index_transaction_jsons_in_dir(ev_dir)
    cycle_txs: List[TransactionRecord] = []
    links: Dict[str, Optional[str]] = {}

    for tx in all_txs:
        tx_cycle = tx.income_cycle.strip()
        if tx_cycle == target_cycle or (
            tx_cycle != target_cycle
            and sanitize_sheet_title(tx_cycle) == target_sheet
            and not any(t.income_cycle.strip() == target_cycle for t in all_txs)
        ):
            merged, _ = merge_and_sync_json_from_excel(
                paths, ev_dir, tx, write_updated_json=False, _json_index=json_idx
            )
            cycle_txs.append(merged)
            if merged.html_proof_relative_path:
                proof_abs = paths.resolve_relative(merged.html_proof_relative_path)
                links[merged.transaction_id] = paths.relative_hyperlink(wb_path, proof_abs)
            else:
                links[merged.transaction_id] = None

    # Preserve exact canonical worksheet order rather than silently reordering transactions
    return cycle_txs, links


def _save_rebuilt_cycle_and_json(
    orig_wb_path: Path,
    orig_ev_dir: Path,
    orig_acc: AccountRecord,
    orig_tx: TransactionRecord,
    cycle_txs: List[TransactionRecord],
    links: Dict[str, Optional[str]],
    *,
    context_label: str,
) -> None:
    """Rebuild canonical Excel cycle sheet atomically, validate formulas, and update derived JSON."""
    wb = openpyxl.load_workbook(orig_wb_path, data_only=False)
    try:
        orig_sheet_name = resolve_cycle_sheet_name(wb, orig_tx.income_cycle) or sanitize_sheet_title(
            orig_tx.income_cycle
        )
        existing_h4 = wb[orig_sheet_name]["H4"].value if orig_sheet_name in wb.sheetnames else None
        carry_sheet: Optional[str] = None
        opening_val: Optional[Decimal] = None
        if isinstance(existing_h4, str) and existing_h4.startswith("=") and "!" in existing_h4:
            raw_sheet = existing_h4[1:].split("!", 1)[0]
            if raw_sheet.startswith("'") and raw_sheet.endswith("'"):
                raw_sheet = raw_sheet[1:-1].replace("''", "'")
            carry_sheet = raw_sheet
        elif existing_h4 is not None:
            opening_val = quantize_money(existing_h4)

        rebuild_sheet_with_transactions(
            wb=wb,
            year=orig_tx.year,
            cycle_title=orig_tx.income_cycle,
            account_display=orig_acc.display_name,
            currency=orig_acc.currency,
            transactions=cycle_txs,
            proof_hyperlinks=links,
            opening_balance=opening_val,
            carry_from_sheet=carry_sheet,
            is_master=False,
        )
        atomic_save_workbook(wb, orig_wb_path)
    finally:
        wb.close()

    formula_check = validate_workbook_formulas(orig_wb_path)
    if not formula_check.ok:
        raise RuntimeError(
            f"Formula validation failed after {context_label} on {orig_wb_path}: {formula_check.errors}"
        )
    write_transaction_json(orig_ev_dir, orig_tx)


def _locate_obligation_context(
    paths: ProjectPaths,
    registry: AccountRegistry,
    original_tx_id: str,
    obligation_id: str,
) -> Tuple[Dict[str, Any], AccountRecord, List[TransactionRecord], Dict[str, Optional[str]], TransactionRecord, ObligationRecord]:
    """Locate an obligation in canonical Excel and reload its full cycle transactions."""
    matches = [
        item
        for item in find_all_obligations(paths, registry, only_open=False)
        if tx_ids_equivalent(str(item["transaction_id"]), str(original_tx_id))
        and item["obligation"].obligation_id == obligation_id
    ]
    if not matches:
        raise KeyError(
            f"Obligation '{obligation_id}' on Transaction '{original_tx_id}' not found in canonical workbooks."
        )
    entry = matches[0]
    orig_acc = registry.get_account(entry["account_id"])
    assert orig_acc is not None
    canonical_start_date = registry.get_canonical_start_date()
    cycle_txs, links = _reload_cycle_transactions_from_excel(
        paths, orig_acc, entry["year"], entry["income_cycle"], canonical_start_date=canonical_start_date
    )
    orig_tx = next((t for t in cycle_txs if tx_ids_equivalent(t.transaction_id, str(original_tx_id))), None)
    if orig_tx is None:
        raise KeyError(f"Original transaction '{original_tx_id}' not found in {entry['workbook_path']}.")
    target_ob = next((ob for ob in orig_tx.obligations if ob.obligation_id == obligation_id), None)
    assert target_ob is not None
    return entry, orig_acc, cycle_txs, links, orig_tx, target_ob


def apply_settlement_to_obligation(
    paths: ProjectPaths,
    registry: AccountRegistry,
    original_tx_id: str,
    obligation_id: str,
    settlement_tx: TransactionRecord,
    settled_amount: Decimal,
    is_forfeiture: bool = False,
    is_write_off: bool = False,
    is_reversal: bool = False,
    is_denial: bool = False,
    allow_cross_currency: bool = False,
    note: str = "",
    event_type: Optional[str] = None,
    rejected_claim_personal_cost: bool = False,
    revised_original_amount: Optional[Decimal] = None,
    unearned_forecast_interest: Optional[Decimal] = None,
) -> Dict[str, Any]:
    """Apply a settlement, forfeiture, write-off, reversal, denial, capitalized interest, novation,
    bilateral offset, direct third-party settlement, deposit application, waiver, or split revision
    directly to canonical Excel and synchronize the paired JSON sidecar without touching HTML proofs.
    """
    entry, orig_acc, cycle_txs, links, orig_tx, target_ob = _locate_obligation_context(
        paths, registry, original_tx_id, obligation_id
    )
    orig_wb_path: Path = entry["workbook_path"]
    orig_ev_dir: Path = entry["evidence_dir"]

    if not allow_cross_currency and target_ob.currency.upper() != settlement_tx.currency.upper():
        raise ValueError(
            f"Settlement currency mismatch for {obligation_id}: obligation is {target_ob.currency}, "
            f"settlement transaction is {settlement_tx.currency}."
        )

    if is_forfeiture and is_write_off:
        raise ValueError(
            f"Settlement target for {obligation_id} cannot set both is_forfeiture=True and is_write_off=True."
        )
    flags_set = sum(1 for f in (is_forfeiture, is_write_off, is_reversal, is_denial) if f)
    if flags_set > 1:
        raise ValueError(
            f"Settlement target for {obligation_id} must set at most one of "
            "is_forfeiture, is_write_off, is_reversal, or is_denial."
        )

    resolved_ev = (event_type or "").strip().lower()
    if not resolved_ev:
        if is_forfeiture:
            resolved_ev = "forfeiture"
        elif is_write_off:
            resolved_ev = "write_off"
        elif is_reversal:
            resolved_ev = "reversal"
        elif is_denial:
            resolved_ev = "denial"
        else:
            resolved_ev = "settlement"

    amt = quantize_money(settled_amount)
    if resolved_ev not in ("waiver", "revision") and amt <= ZERO:
        raise ValueError(f"Settlement amount must be positive, got {amt}")
    if resolved_ev == "reversal":
        if amt > target_ob.settled_amount:
            raise ValueError(
                f"Reversal amount ({amt}) exceeds settled amount ({target_ob.settled_amount}) "
                f"on {obligation_id}."
            )
    elif resolved_ev not in ("denial", "capitalized_interest", "waiver", "revision") and amt > target_ob.remaining_amount:
        raise ValueError(
            f"Settlement amount ({amt}) exceeds remaining obligation ({target_ob.remaining_amount}) "
            f"on {obligation_id}."
        )

    settle_acc = registry.get_account(settlement_tx.account_id)
    target_wb_rel: Optional[str] = None
    target_sheet: Optional[str] = sanitize_sheet_title(settlement_tx.income_cycle)

    if settle_acc is not None:
        settle_wb = paths.account_workbook(settle_acc.relative_folder, settlement_tx.year)
        if settle_wb.resolve() != orig_wb_path.resolve():
            target_wb_rel = paths.relative_hyperlink(orig_wb_path, settle_wb)
        if settle_wb.exists():
            swb = openpyxl.load_workbook(settle_wb, data_only=False, read_only=True)
            try:
                resolved_sh = resolve_cycle_sheet_name(swb, settlement_tx.income_cycle)
                if resolved_sh:
                    target_sheet = resolved_sh
            finally:
                swb.close()

    default_note_map = {
        "forfeiture": "Forfeited",
        "write_off": "Written off",
        "reversal": "Reversed",
        "denial": "Denied",
        "capitalized_interest": "Capitalized interest",
        "novation": "Novated",
        "offset": "Offset",
        "direct_third_party": "Directly settled by third party",
        "deposit_applied": "Deposit applied",
        "waiver": "Unearned charge waived",
        "revision": "Estimated obligation revised",
        "settlement": "Settled",
    }
    event_type_eff = resolved_ev
    default_note_verb = default_note_map.get(event_type_eff, "Adjusted")

    norm_settle_tx_id = normalize_tx_id(settlement_tx.transaction_id)
    if event_type_eff == "settlement":
        if any(normalize_tx_id(s.settlement_tx_id) == norm_settle_tx_id for s in target_ob.settlements):
            raise ValueError(
                f"Duplicate/replayed settlement event: Transaction '{settlement_tx.transaction_id}' "
                f"was already applied to obligation '{obligation_id}'."
            )
    else:
        if any(
            a.event_type == event_type_eff and normalize_tx_id(a.settlement_tx_id) == norm_settle_tx_id
            for a in target_ob.adjustments
        ):
            raise ValueError(
                f"Duplicate/replayed {event_type_eff} event: Transaction '{settlement_tx.transaction_id}' "
                f"was already applied to obligation '{obligation_id}'."
            )

    ev_amt = ZERO if event_type_eff in ("waiver", "denial") else amt
    if event_type_eff == "revision" and revised_original_amount is not None:
        ev_amt = abs(quantize_money(target_ob.original_amount - quantize_money(revised_original_amount)))
    ev_rec = SettlementPaymentRecord(
        settlement_tx_id=settlement_tx.transaction_id,
        amount=ev_amt,
        local_date=settlement_tx.local_date.isoformat(),
        local_time=settlement_tx.observed_time_display(),
        country=settlement_tx.country,
        target_sheet=target_sheet,
        target_workbook_rel=target_wb_rel,
        note=note or f"{default_note_verb} via Transaction {settlement_tx.transaction_id}",
        event_type=event_type_eff,
    )
    if event_type_eff == "forfeiture":
        target_ob.adjustments.append(ev_rec)
        target_ob.forfeited_amount = quantize_money(target_ob.forfeited_amount + amt)
    elif event_type_eff == "write_off":
        target_ob.adjustments.append(ev_rec)
        target_ob.written_off_amount = quantize_money(target_ob.written_off_amount + amt)
        if rejected_claim_personal_cost:
            target_ob.rejected_claim_personal_cost = True
    elif event_type_eff == "settlement":
        target_ob.settlements.append(ev_rec)
    else:
        target_ob.adjustments.append(ev_rec)
        if event_type_eff == "revision" and revised_original_amount is not None:
            target_ob.revised_original_amount = quantize_money(revised_original_amount)
        if event_type_eff == "waiver" and unearned_forecast_interest is not None:
            target_ob.unearned_forecast_interest = quantize_money(unearned_forecast_interest)

    if settlement_tx.transaction_id not in orig_tx.related_transaction_ids:
        orig_tx.related_transaction_ids.append(settlement_tx.transaction_id)
    target_ob.refresh_status()

    _save_rebuilt_cycle_and_json(
        orig_wb_path, orig_ev_dir, orig_acc, orig_tx, cycle_txs, links, context_label="settlement update"
    )

    return {
        "original_tx_id": orig_tx.transaction_id,
        "obligation_id": obligation_id,
        "new_status": target_ob.status,
        "settled_amount": str(target_ob.settled_amount),
        "forfeited_amount": str(target_ob.forfeited_amount),
        "written_off_amount": str(target_ob.written_off_amount),
        "remaining_amount": str(target_ob.remaining_amount),
        "overpayment_due_back": str(target_ob.overpayment_due_back),
        "original_workbook": paths.to_relative_posix(orig_wb_path),
    }


def update_obligation_terms(
    paths: ProjectPaths,
    registry: AccountRegistry,
    original_tx_id: str,
    obligation_id: str,
    *,
    approved: bool = False,
    rate_change: Optional[Dict[str, Any]] = None,
    schedule_amendment: Optional[Dict[str, Any]] = None,
    disputed_amount: Optional[Decimal] = None,
    disputed_item_ids: Optional[List[str]] = None,
    new_due_date: Optional[str] = None,
    effective_date: Optional[str] = None,
    sync_master: bool = True,
) -> Dict[str, Any]:
    """Update effective-dated variable loan rate history (053), maturity/installment rescheduling (055),
    or disputed amount/items (068) on an existing canonical obligation while retaining prior terms.
    """
    if not approved:
        raise PermissionError("Updating obligation terms requires explicit owner approval (`approved=True`).")

    from .recovery import ExecutionLock, assert_no_unresolved_recovery_state
    from .sync_master import synchronize_master_workbook

    with ExecutionLock(paths.temporary_dir, owner_script="update_obligation_terms"):
        assert_no_unresolved_recovery_state(paths, operation="update_obligation_terms")
        registry.assert_ledger_compatible(operation="update_obligation_terms")

        entry, orig_acc, cycle_txs, links, orig_tx, target_ob = _locate_obligation_context(
            paths, registry, original_tx_id, obligation_id
        )
        orig_wb_path: Path = entry["workbook_path"]
        orig_ev_dir: Path = entry["evidence_dir"]

        if rate_change is not None:
            eff = str(rate_change.get("effective_date") or effective_date or "").strip()
            if not eff:
                raise ValueError("rate_change requires an explicit effective_date (YYYY-MM-DD).")
            target_ob.rate_history.append(
                {
                    "effective_date": eff,
                    "annual_rate_pct": str(rate_change["annual_rate_pct"]),
                    **({"note": str(rate_change["note"])} if rate_change.get("note") else {}),
                }
            )
        if schedule_amendment is not None:
            eff = str(schedule_amendment.get("effective_date") or effective_date or "").strip()
            if not eff:
                raise ValueError("schedule_amendment requires an explicit effective_date (YYYY-MM-DD).")
            amend_rec = dict(schedule_amendment)
            amend_rec["effective_date"] = eff
            target_ob.schedule_amendments.append(amend_rec)
            if amend_rec.get("new_maturity_date") and new_due_date is None:
                new_due_date = str(amend_rec["new_maturity_date"])
        if disputed_amount is not None:
            disp_q = quantize_money(disputed_amount)
            if disp_q < ZERO or disp_q > target_ob.remaining_amount:
                raise ValueError(
                    f"disputed_amount ({disp_q:.2f}) must be between 0.00 and remaining ({target_ob.remaining_amount:.2f})."
                )
            target_ob.disputed_amount = disp_q
        if disputed_item_ids is not None:
            target_ob.disputed_item_ids = list(disputed_item_ids)
        if new_due_date is not None:
            old_due = target_ob.due_date
            if not target_ob.due_date_history and old_due is not None:
                target_ob.due_date_history.append(DueDateAmendmentRecord(effective_date=None, due_date=old_due))
            eff_d = effective_date or orig_tx.local_date.isoformat()
            target_ob.due_date_history.append(DueDateAmendmentRecord(effective_date=eff_d, due_date=new_due_date))
            target_ob.due_date = new_due_date

        target_ob.refresh_status()
        _save_rebuilt_cycle_and_json(
            orig_wb_path, orig_ev_dir, orig_acc, orig_tx, cycle_txs, links, context_label="obligation terms update"
        )
        if sync_master:
            synchronize_master_workbook(paths, registry, entry["year"], regenerate_json_from_excel=False)

        return {
            "ok": True,
            "original_tx_id": orig_tx.transaction_id,
            "obligation_id": obligation_id,
            "status": target_ob.status,
            "due_date": target_ob.due_date,
            "disputed_amount": str(target_ob.disputed_amount),
            "undisputed_remaining": str(max(ZERO, quantize_money(target_ob.remaining_amount - target_ob.disputed_amount))),
            "rate_history": list(target_ob.rate_history),
            "schedule_amendments": list(target_ob.schedule_amendments),
        }


def update_obligation_due_date(
    paths: ProjectPaths,
    registry: AccountRegistry,
    original_tx_id: str,
    obligation_id: str,
    due_date: Optional[str],
    *,
    approved: bool = False,
    effective_date: Optional[str] = None,
    sync_master: bool = True,
) -> Dict[str, Any]:
    """Amend or clear an explicitly agreed due date on an existing canonical obligation
    without altering the original transaction amounts, balances, or immutable HTML proof.
    """
    if not approved:
        raise PermissionError("Updating an obligation due date requires explicit owner approval (`approved=True`).")
    from datetime import date as _date

    normalized_due: Optional[str] = None
    if due_date is not None and str(due_date).strip():
        normalized_due = _date.fromisoformat(str(due_date).strip()).isoformat()
    explicit_eff_date: Optional[_date] = None
    if effective_date is not None and str(effective_date).strip():
        explicit_eff_date = _date.fromisoformat(str(effective_date).strip())

    from .recovery import (
        ExecutionLock,
        TemporaryRollbackSession,
        assert_no_unresolved_recovery_state,
    )
    from .sync_master import synchronize_master_workbook

    with ExecutionLock(paths.temporary_dir, owner_script="update_obligation_due_date"):
        assert_no_unresolved_recovery_state(paths, operation="update_obligation_due_date")
        registry.assert_ledger_compatible(operation="update_obligation_due_date")

        entry, orig_acc, cycle_txs, links, orig_tx, target_ob = _locate_obligation_context(
            paths, registry, original_tx_id, obligation_id
        )
        orig_wb_path: Path = entry["workbook_path"]
        orig_ev_dir: Path = entry["evidence_dir"]

        if (target_ob.obligation_type == "treat" or target_ob.status in ("TREAT", "NO REPAYMENT REQUIRED")) and normalized_due is not None:
            raise ValueError(
                f"Obligation '{obligation_id}' is a treat (no repayment expected) and cannot have a due date."
            )

        existing_dated_effs = [
            _date.fromisoformat(d.effective_date)
            for d in target_ob.due_date_history
            if d.effective_date
        ]
        min_allowed_eff = max(existing_dated_effs) if existing_dated_effs else orig_tx.local_date
        if explicit_eff_date is not None:
            if explicit_eff_date < orig_tx.local_date:
                raise ValueError(
                    f"Due-date amendment effective_date ({explicit_eff_date.isoformat()}) cannot precede "
                    f"originating transaction local_date ({orig_tx.local_date.isoformat()})."
                )
            if existing_dated_effs and explicit_eff_date < min_allowed_eff:
                raise ValueError(
                    f"Due-date amendment effective_date ({explicit_eff_date.isoformat()}) cannot precede "
                    f"existing recorded amendment date ({min_allowed_eff.isoformat()})."
                )
            eff_iso = explicit_eff_date.isoformat()
        else:
            eff_iso = max(_date.today(), min_allowed_eff).isoformat()

        old_due = target_ob.due_date
        # Idempotent no-op guard: do not bloat due_date_history on repeated identical updates
        if old_due == normalized_due and (
            target_ob.due_date_history or old_due is None or explicit_eff_date is None
        ):
            return {
                "original_tx_id": orig_tx.transaction_id,
                "obligation_id": obligation_id,
                "previous_due_date": old_due,
                "due_date": normalized_due,
                "effective_date": (
                    target_ob.due_date_history[-1].effective_date if target_ob.due_date_history else None
                ),
                "unchanged": True,
                "original_workbook": paths.to_relative_posix(orig_wb_path),
            }

        target_ob.summary_text = _OB_DUE_LOG_RE.sub("", target_ob.summary_text).strip()
        target_ob.summary_text = _OB_DUE_DATE_RE.sub("", target_ob.summary_text).strip()
        if not target_ob.due_date_history and old_due is not None and not (
            old_due == normalized_due and eff_iso == orig_tx.local_date.isoformat()
        ):
            target_ob.due_date_history.append(
                DueDateAmendmentRecord(effective_date=None, due_date=old_due)
            )
        target_ob.due_date_history.append(
            DueDateAmendmentRecord(effective_date=eff_iso, due_date=normalized_due)
        )
        target_ob.due_date = normalized_due
        target_ob.refresh_status()

        projected_cell_txt = f"{target_ob.render_status_text()}{_format_due_log_tag(target_ob.due_date_history)}"
        if len(projected_cell_txt) > _EXCEL_MAX_CELL_CHARS:
            raise ValueError(
                f"Obligation '{obligation_id}' summary + due-date log ({len(projected_cell_txt)} chars) "
                f"exceeds Excel's {_EXCEL_MAX_CELL_CHARS:,}-character cell limit."
            )

        existing_json = find_json_for_tx_id(orig_ev_dir, orig_tx.transaction_id)
        master_wb_path = paths.master_workbook(entry["year"])

        session = TemporaryRollbackSession(
            paths,
            tx_id=orig_tx.transaction_id,
            account_id=orig_acc.account_id,
            checkpoint_filename=f"checkpoint_duedate_{orig_tx.transaction_id}_{obligation_id}.json",
            session_prefix=f"duedate_{orig_tx.transaction_id}",
        )
        session.operation_type = "obligation_due_date_update"
        session.start({"obligation_id": obligation_id, "year": entry["year"]})
        try:
            session.snapshot_existing_file(orig_wb_path)
            if not orig_ev_dir.exists():
                session.register_planned_created_dir(orig_ev_dir)
            target_json = transaction_json_path(orig_ev_dir, orig_tx)
            if existing_json is not None:
                session.snapshot_existing_file(existing_json)
            if target_json.exists():
                if existing_json is None or target_json.resolve() != existing_json.resolve():
                    session.snapshot_existing_file(target_json)
            else:
                session.register_planned_created_file(target_json)
            if sync_master:
                session.snapshot_existing_file(paths.account_registry)
                if master_wb_path.exists():
                    session.snapshot_existing_file(master_wb_path)
                else:
                    if not master_wb_path.parent.exists():
                        session.register_planned_created_dir(master_wb_path.parent)
                    session.register_planned_created_file(master_wb_path)
            session.update_stage("STAGED")
            _save_rebuilt_cycle_and_json(
                orig_wb_path, orig_ev_dir, orig_acc, orig_tx, cycle_txs, links, context_label="due-date update"
            )
            if sync_master:
                synchronize_master_workbook(
                    paths,
                    registry,
                    entry["year"],
                    regenerate_json_from_excel=False,
                    active_session=session,
                )
            session.update_stage("COMPLETED")
            session.cleanup()
        except InterruptedError:
            raise
        except Exception:
            session.rollback()
            raise

        return {
            "original_tx_id": orig_tx.transaction_id,
            "obligation_id": obligation_id,
            "previous_due_date": old_due,
            "due_date": normalized_due,
            "effective_date": eff_iso,
            "original_workbook": paths.to_relative_posix(orig_wb_path),
        }
