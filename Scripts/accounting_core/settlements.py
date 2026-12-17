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
from .models import AccountRecord, ObligationRecord, SettlementPaymentRecord, TransactionRecord
from .money import ZERO, quantize_money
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
        accounts = registry.list_accounts(include_closed=True)
        discovered_wbs, missing_errs = discover_account_workbooks(paths, accounts)
        errors.extend(missing_errs)
        for acc, year_num, y_dir, wb_path in discovered_wbs:
            wb_rel = paths.to_relative_posix(wb_path)
            try:
                txs, _ = parse_canonical_workbook(wb_path, acc, project_root=paths.root)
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
) -> Tuple[List[TransactionRecord], Dict[str, Optional[str]]]:
    """Read cycle transactions strictly from canonical Excel (merging non-financial JSON metadata if valid)."""
    wb_path = paths.account_workbook(account.relative_folder, year)
    ev_dir = paths.account_evidence_dir(account.relative_folder, year)
    target_cycle = income_cycle.strip()
    target_sheet = sanitize_sheet_title(target_cycle)

    all_txs, _ = parse_canonical_workbook(wb_path, account, project_root=paths.root)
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


def apply_settlement_to_obligation(
    paths: ProjectPaths,
    registry: AccountRegistry,
    original_tx_id: str,
    obligation_id: str,
    settlement_tx: TransactionRecord,
    settled_amount: Decimal,
    is_forfeiture: bool = False,
    is_write_off: bool = False,
    note: str = "",
) -> Dict[str, Any]:
    """Apply a full/partial settlement, deposit return, or forfeiture directly to canonical Excel
    and synchronize the paired JSON sidecar without ever touching finalized HTML proofs.
    """
    matches = [
        item
        for item in find_all_obligations(paths, registry, only_open=False)
        if item["transaction_id"] == original_tx_id
        and item["obligation"].obligation_id == obligation_id
    ]
    if not matches:
        raise KeyError(
            f"Obligation '{obligation_id}' on Transaction '{original_tx_id}' not found in canonical workbooks."
        )

    entry = matches[0]
    orig_wb_path: Path = entry["workbook_path"]
    orig_ev_dir: Path = entry["evidence_dir"]
    orig_acc = registry.get_account(entry["account_id"])
    assert orig_acc is not None

    cycle_txs, links = _reload_cycle_transactions_from_excel(
        paths, orig_acc, entry["year"], entry["income_cycle"]
    )
    orig_tx = next((t for t in cycle_txs if t.transaction_id == original_tx_id), None)
    if orig_tx is None:
        raise KeyError(f"Original transaction '{original_tx_id}' not found in {orig_wb_path}.")

    target_ob: Optional[ObligationRecord] = None
    for ob in orig_tx.obligations:
        if ob.obligation_id == obligation_id:
            target_ob = ob
            break
    assert target_ob is not None

    if is_forfeiture and is_write_off:
        raise ValueError(
            f"Settlement target for {obligation_id} cannot set both is_forfeiture=True and is_write_off=True. "
            "Record forfeiture and write-off as separate settlement entries."
        )

    amt = quantize_money(settled_amount)
    if amt <= ZERO:
        raise ValueError(f"Settlement amount must be positive, got {amt}")
    if amt > target_ob.remaining_amount:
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

    if is_forfeiture:
        target_ob.forfeited_amount = quantize_money(target_ob.forfeited_amount + amt)
    elif is_write_off:
        target_ob.written_off_amount = quantize_money(target_ob.written_off_amount + amt)
    else:
        target_ob.settlements.append(
            SettlementPaymentRecord(
                settlement_tx_id=settlement_tx.transaction_id,
                amount=amt,
                local_date=settlement_tx.local_date.isoformat(),
                local_time=settlement_tx.local_time.strftime("%H:%M:%S"),
                country=settlement_tx.country,
                target_sheet=target_sheet,
                target_workbook_rel=target_wb_rel,
                note=note or f"Settled via Transaction {settlement_tx.transaction_id}",
            )
        )

    if settlement_tx.transaction_id not in orig_tx.related_transaction_ids:
        orig_tx.related_transaction_ids.append(settlement_tx.transaction_id)
    target_ob.refresh_status()

    _save_rebuilt_cycle_and_json(
        orig_wb_path, orig_ev_dir, orig_acc, orig_tx, cycle_txs, links, context_label="settlement update"
    )

    return {
        "original_tx_id": original_tx_id,
        "obligation_id": obligation_id,
        "new_status": target_ob.status,
        "settled_amount": str(target_ob.settled_amount),
        "remaining_amount": str(target_ob.remaining_amount),
        "original_workbook": paths.to_relative_posix(orig_wb_path),
    }


def update_obligation_due_date(
    paths: ProjectPaths,
    registry: AccountRegistry,
    original_tx_id: str,
    obligation_id: str,
    due_date: Optional[str],
    *,
    approved: bool = False,
) -> Dict[str, Any]:
    """Amend or clear an explicitly agreed due date on an existing canonical obligation
    without altering the original transaction amounts, balances, or immutable HTML proof.
    """
    if not approved:
        raise PermissionError("Updating an obligation due date requires explicit owner approval (`approved=True`).")
    normalized_due: Optional[str] = None
    if due_date is not None and str(due_date).strip():
        from datetime import date as _date

        normalized_due = _date.fromisoformat(str(due_date).strip()).isoformat()

    from .recovery import (
        ExecutionLock,
        TemporaryRollbackSession,
        assert_no_unresolved_recovery_state,
    )

    with ExecutionLock(paths.temporary_dir, owner_script="update_obligation_due_date"):
        assert_no_unresolved_recovery_state(paths, operation="update_obligation_due_date")

        matches = [
            item
            for item in find_all_obligations(paths, registry, only_open=False)
            if item["transaction_id"] == original_tx_id
            and item["obligation"].obligation_id == obligation_id
        ]
        if not matches:
            raise KeyError(
                f"Obligation '{obligation_id}' on Transaction '{original_tx_id}' not found in canonical workbooks."
            )

        entry = matches[0]
        orig_wb_path: Path = entry["workbook_path"]
        orig_ev_dir: Path = entry["evidence_dir"]
        orig_acc = registry.get_account(entry["account_id"])
        assert orig_acc is not None

        cycle_txs, links = _reload_cycle_transactions_from_excel(
            paths, orig_acc, entry["year"], entry["income_cycle"]
        )
        orig_tx = next((t for t in cycle_txs if t.transaction_id == original_tx_id), None)
        if orig_tx is None:
            raise KeyError(f"Original transaction '{original_tx_id}' not found in {orig_wb_path}.")
        target_ob = next((ob for ob in orig_tx.obligations if ob.obligation_id == obligation_id), None)
        assert target_ob is not None

        import re as _re

        old_due = target_ob.due_date
        target_ob.summary_text = _re.sub(r"\s*\[Due:\s*\d{4}-\d{2}-\d{2}\]", "", target_ob.summary_text).strip()
        target_ob.due_date = normalized_due
        target_ob.refresh_status()

        existing_json = find_json_for_tx_id(orig_ev_dir, original_tx_id)

        session = TemporaryRollbackSession(
            paths,
            tx_id=original_tx_id,
            account_id=orig_acc.account_id,
            checkpoint_filename=f"checkpoint_duedate_{original_tx_id}_{obligation_id}.json",
            session_prefix=f"duedate_{original_tx_id}",
        )
        session.operation_type = "obligation_due_date_update"
        session.start({"obligation_id": obligation_id})
        try:
            session.snapshot_existing_file(orig_wb_path)
            if existing_json is not None:
                session.snapshot_existing_file(existing_json)
            else:
                session.register_planned_created_file(transaction_json_path(orig_ev_dir, orig_tx))
            session.update_stage("STAGED")
            _save_rebuilt_cycle_and_json(
                orig_wb_path, orig_ev_dir, orig_acc, orig_tx, cycle_txs, links, context_label="due-date update"
            )
            session.update_stage("COMPLETED")
            session.cleanup()
        except Exception:
            session.rollback()
            raise

        return {
            "original_tx_id": original_tx_id,
            "obligation_id": obligation_id,
            "previous_due_date": old_due,
            "due_date": normalized_due,
            "original_workbook": paths.to_relative_posix(orig_wb_path),
        }
