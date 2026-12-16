"""Unified Deterministic Accounting Workflow Engine (`workflow_engine.py`).

Audit Round 1 updates (Sections 2, 4, 5, 6, 7, 8, 13):
- Excel-canonical duplicate evidence discovery (reads canonical Excel + HTML manifests even if JSON missing).
- Rejects all unsafe defaults (missing country, missing income_cycle, uninitialized opening balances).
- Timezone-safe travel timeline lookup (`lookup_travel_location_verified`).
- Zero direct raw-file `unlink()` calls — all raw evidence deletion delegates strictly to
  `evidence_cleanup.delete_approved_raw_evidence()` with persisted deletion approval.
- Fine-grained crash checkpoints across EVERY mutating boundary (`STAGED`, `HTML_GENERATED`,
  `PRIMARY_COMMITTED`, `COUNTERPARTY_COMMITTED`, `SETTLEMENTS_UPDATED`, `JSON_WRITTEN`,
  `SYNCHRONIZED`, `EVIDENCE_APPROVED`, `DELETING_RAW`, `CLEANING_TEMP`, `COMPLETED`).
- Runs final read-only verification BEFORE deleting temporary rollback copies & checkpoints!
- All rollback & checkpoint paths stored as portable project-relative POSIX paths.
"""

from __future__ import annotations

import os
import shutil
from datetime import datetime
from decimal import Decimal
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple

import openpyxl

from .categories import CategoryCatalog
from .constants import CANONICAL_START_DATE
from .evidence_cleanup import delete_approved_raw_evidence
from .excel_engine import (
    append_transaction_to_sheet,
    atomic_save_workbook,
    create_blank_account_workbook,
    draw_visual_connections,
    ensure_cycle_worksheet,
    get_latest_account_balance,
    parse_canonical_workbook,
    sanitize_sheet_title,
    verify_transaction_math,
)
from .formula_eval import validate_workbook_formulas
from .html_proof import (
    build_html_proof,
    extract_embedded_files,
    html_proof_path,
    sha256_file,
    verify_html_proof,
)
from .json_records import write_transaction_json
from .models import EvidenceItem, TransactionRecord, ValidationReport
from .money import ZERO, quantize_money
from .numbering import assign_item_ids, parse_canonical_tx_number
from .paths import ProjectPaths
from .recovery import (
    ExecutionLock,
    TemporaryRollbackSession,
    verify_transaction_integrity,
)
from .registry import AccountRegistry
from .settlements import apply_settlement_to_obligation, find_all_obligations
from .sync_master import synchronize_master_workbook
from .travel import lookup_travel_location_verified


def collect_existing_evidence_hashes(
    paths: ProjectPaths, registry: AccountRegistry
) -> Dict[str, str]:
    """Discover all committed evidence SHA-256 hashes anchored directly to canonical Excel
    workbooks + finalized HTML proof manifests (never depends solely on JSON!).
    """
    known: Dict[str, str] = {}
    for acc in registry.list_accounts(include_closed=True):
        acc_dir = paths.account_folder(acc.relative_folder)
        if not acc_dir.exists():
            continue
        for y_dir in sorted(p for p in acc_dir.iterdir() if p.is_dir() and p.name.isdigit()):
            wb_path = y_dir / f"{y_dir.name}.xlsx"
            if wb_path.exists():
                try:
                    txs, _ = parse_canonical_workbook(wb_path, acc, project_root=paths.root)
                except Exception:
                    txs = []
                for tx in txs:
                    if tx.html_proof_relative_path:
                        hp = paths.resolve_relative(tx.html_proof_relative_path)
                        if hp.exists():
                            try:
                                for item in extract_embedded_files(hp):
                                    known[item["actual_sha256"]] = (
                                        f"Tx {tx.transaction_id} ({acc.display_name})"
                                    )
                            except Exception:
                                pass
            # Also scan any finalized HTML proofs directly in Transaction Evidence/
            ev_dir = y_dir / "Transaction Evidence"
            if ev_dir.exists():
                for hp in ev_dir.glob("*_Proof.html"):
                    try:
                        for item in extract_embedded_files(hp):
                            known.setdefault(
                                item["actual_sha256"],
                                f"{hp.name} ({acc.display_name})",
                            )
                    except Exception:
                        continue
    return known


def check_duplicate_evidence(
    paths: ProjectPaths,
    registry: AccountRegistry,
    source_evidence_files: List[Tuple[EvidenceItem, Path]],
) -> List[str]:
    duplicates: List[str] = []
    known = collect_existing_evidence_hashes(paths, registry)
    seen_in_batch: Dict[str, str] = {}

    for _, src_path in source_evidence_files:
        if not src_path.exists():
            continue
        h = sha256_file(src_path)
        if h in seen_in_batch:
            duplicates.append(
                f"Duplicate file inside current transaction: '{src_path.name}' identical to "
                f"'{seen_in_batch[h]}' (SHA-256 {h[:12]}...)"
            )
        else:
            seen_in_batch[h] = src_path.name
        if h in known:
            duplicates.append(
                f"Duplicate evidence already committed: '{src_path.name}' matches {known[h]} "
                f"(SHA-256 {h[:12]}...)"
            )
    return duplicates


def build_accounting_preview(
    paths: ProjectPaths,
    registry: AccountRegistry,
    catalog: CategoryCatalog,
    tx: TransactionRecord,
    source_evidence_files: Optional[List[Tuple[EvidenceItem, Path]]] = None,
    opening_balance_if_uninitialized: Optional[Decimal] = None,
) -> Dict[str, Any]:
    """Validate everything strictly (zero unsafe defaults!) and build Stage 8 Accounting Preview."""
    report = ValidationReport()
    acc = registry.get_account(tx.account_id)
    if acc is None:
        report.add_error(f"Account '{tx.account_id}' not found in Account Registry.")
        return {"validation": report.to_dict()}

    if acc.status.lower() != "active":
        report.add_error(
            f"Account '{acc.account_id}' ({acc.display_name}) is {acc.status}. "
            "Cannot commit new transactions to a closed account."
        )
    if acc.currency.upper() != tx.currency.upper():
        report.add_error(
            f"Currency mismatch: transaction uses '{tx.currency}', but account "
            f"{acc.display_name} is denominated in '{acc.currency}'."
        )

    # Audit #5: Reject missing/unsafe defaults for country, income_cycle, date, time
    if not tx.country or not tx.country.strip():
        report.add_error("Physical transaction country is unknown/blank. Explicit verification required.")
    if not tx.income_cycle or not tx.income_cycle.strip() or "Uninitialized" in tx.income_cycle:
        report.add_error("Income cycle is unknown/uninitialized. Confirm an explicit income cycle.")
    if tx.local_date is None:
        report.add_error("Local transaction date is unknown. Explicit verification required.")
    if tx.local_time is None:
        report.add_error("Local transaction time is unknown. Explicit verification required.")

    if tx.local_date is not None:
        if tx.local_date < CANONICAL_START_DATE:
            tx.is_canonical = False
            if parse_canonical_tx_number(tx.transaction_id) is not None:
                report.add_error(
                    f"Historical transaction dated {tx.local_date} (< {CANONICAL_START_DATE}) "
                    f"must NOT consume canonical transaction number '{tx.transaction_id}'."
                )
        else:
            tx.is_canonical = True

    ok_cat, msg_cat = catalog.validate(tx.primary_category, tx.primary_subcategory)
    if not ok_cat:
        report.add_error(f"Primary classification error: {msg_cat}")
    for item in tx.items:
        ok_i, msg_i = catalog.validate(item.category, item.subcategory)
        if not ok_i:
            report.add_error(f"Item '{item.description}' classification error: {msg_i}")

    wb_path = paths.account_workbook(acc.relative_folder, tx.year)
    if wb_path.exists():
        latest_bal, _, _ = get_latest_account_balance(wb_path, tx.income_cycle)
        if latest_bal is not None and quantize_money(latest_bal) != quantize_money(tx.balance_before):
            report.add_error(
                f"Balance continuity error for {acc.display_name}: canonical workbook latest balance is "
                f"{quantize_money(latest_bal):.2f} {acc.currency}, but transaction balance_before is "
                f"{quantize_money(tx.balance_before):.2f} {acc.currency}."
            )
        elif latest_bal is None and opening_balance_if_uninitialized is None:
            report.add_error(
                f"Account {acc.display_name} ({acc.account_id}) opening balance is uninitialized. "
                "Never default to 0.00 — provide an explicit verified opening balance."
            )
    elif opening_balance_if_uninitialized is None:
        report.add_error(
            f"Yearly workbook {wb_path.name} is uninitialized and no explicit opening balance was provided."
        )

    math_report = verify_transaction_math(tx)
    for err in math_report.errors:
        report.add_error(err)
    for warn in math_report.warnings:
        report.add_warning(warn)

    if source_evidence_files:
        for dup in check_duplicate_evidence(paths, registry, source_evidence_files):
            report.add_error(dup)

    # Timezone-safe Journal Travel advisory check (Audit #5: NEVER assumes local == UTC!)
    travel_hint = lookup_travel_location_verified(
        paths.journal_travel_timeline,
        local_date_val=tx.local_date,
        local_time_val=tx.local_time,
        local_timezone=tx.local_timezone,
        utc_offset=tx.utc_offset,
    )
    if travel_hint:
        if travel_hint.ambiguous:
            report.add_warning(
                f"Travel boundary date: multiple countries ({', '.join(travel_hint.candidate_countries)}) "
                f"overlap {tx.local_date} and no verified timezone/UTC offset was supplied. "
                f"Verify physical country '{tx.country}' manually."
            )
        elif (
            travel_hint.country
            and tx.country
            and not travel_hint.is_transit
            and travel_hint.country.lower() != tx.country.lower()
        ):
            report.add_warning(
                f"Location check: Transaction country is '{tx.country}', whereas Journal Travel timeline "
                f"suggests '{travel_hint.country}' ({travel_hint.period_id}, mode={travel_hint.resolution_mode}). "
                "Verified transaction-specific evidence takes priority."
            )

    open_obs = find_all_obligations(paths, registry, only_open=True)
    outstanding_summary = [
        {
            "tx_id": o["transaction_id"],
            "obligation_id": o["obligation"].obligation_id,
            "type": o["obligation"].obligation_type,
            "counterparty": o["obligation"].counterparty,
            "remaining": f"{o['obligation'].remaining_amount:.2f} {o['obligation'].currency}",
            "status": o["obligation"].status,
        }
        for o in open_obs
    ]

    item_preview = []
    for it in tx.items:
        tax_disp = (
            "Unknown"
            if it.tax_amount is None
            else (
                f"0.00 {tx.currency} ({it.tax_mode})"
                if quantize_money(it.tax_amount) == ZERO
                else f"{quantize_money(it.tax_amount):.2f} {tx.currency}"
            )
        )
        item_preview.append(
            {
                "item_id": it.item_id,
                "description": it.description,
                "category": it.category,
                "subcategory": it.subcategory,
                "pre_tax_price": f"{quantize_money(it.pre_tax_price):.2f} {tx.currency}"
                if it.pre_tax_price is not None
                else "Unknown",
                "tax_amount": tax_disp,
                "final_price": f"{quantize_money(it.final_price):.2f} {tx.currency}",
                "running_balance": f"{quantize_money(it.running_balance):.2f} {tx.currency}"
                if it.running_balance is not None
                else "N/A",
            }
        )

    return {
        "transaction_id": tx.transaction_id,
        "account": f"{acc.account_id} — {acc.display_name} ({acc.currency})",
        "income_cycle": tx.income_cycle,
        "flow_direction": tx.flow_direction,
        "balance_before": f"{quantize_money(tx.balance_before):.2f} {tx.currency}",
        "items": item_preview,
        "independent_verification": math_report.checks,
        "total_receipt_amount": (
            f"{quantize_money(tx.receipt_final_total):.2f} {tx.purchase_currency or tx.currency}"
            if tx.receipt_final_total is not None
            else "Not provided"
        ),
        "total_bank_deduction": (
            f"{quantize_money(tx.bank_deduction):.2f} {tx.currency}"
            if tx.bank_deduction is not None
            else ("0.00 (Non-Monetary)" if tx.flow_direction == "non_monetary" else "Not provided")
        ),
        "actual_account_movement": f"{quantize_money(tx.verified_total):.2f} {tx.currency}",
        "total_tax": math_report.checks.get("calculated_tax"),
        "balance_after": f"{quantize_money(tx.balance_after):.2f} {tx.currency}",
        "new_obligations": [o.to_dict() for o in tx.obligations],
        "existing_open_obligations": outstanding_summary,
        "travel_hint": (
            {
                "country": travel_hint.country,
                "city": travel_hint.city,
                "timezone": travel_hint.timezone,
                "period_id": travel_hint.period_id,
                "ambiguous": travel_hint.ambiguous,
                "resolution_mode": travel_hint.resolution_mode,
                "candidate_countries": travel_hint.candidate_countries,
            }
            if travel_hint
            else None
        ),
        "validation": report.to_dict(),
    }


def commit_transaction(
    paths: ProjectPaths,
    registry: AccountRegistry,
    catalog: CategoryCatalog,
    tx: TransactionRecord,
    source_evidence_files: Optional[List[Tuple[EvidenceItem, Path]]] = None,
    *,
    commit_approved: bool = False,
    commit_approval_id: Optional[str] = None,
    deletion_approval_id: Optional[str] = None,
    counterparty_tx: Optional[TransactionRecord] = None,
    settlement_targets: Optional[List[Dict[str, Any]]] = None,
    opening_balance_if_uninitialized: Optional[Decimal] = None,
    counterparty_opening_balance: Optional[Decimal] = None,
    start_new_income_cycle: bool = False,
    previous_income_cycle: Optional[str] = None,
    operator_mode: str = "manual",
    sync_master: bool = True,
    simulate_interrupt_at_stage: Optional[str] = None,
) -> Dict[str, Any]:
    """Commit an owner-approved transaction atomically with fine-grained crash recovery.

    - NEVER performs raw-file deletion directly without a persisted `deletion_approval_id`
      routed through centralized `evidence_cleanup.delete_approved_raw_evidence()`.
    - Runs final read-only verification BEFORE removing temporary rollback snapshots!
    """
    if not commit_approved:
        raise PermissionError(
            "Explicit owner approval is required before committing any financial transaction."
        )

    source_evidence_files = source_evidence_files or []
    assign_item_ids(tx.transaction_id, tx.items)
    if counterparty_tx is not None:
        if counterparty_tx.transaction_id != tx.transaction_id:
            raise ValueError(
                f"Internal transfer / conversion legs must share the same Transaction ID "
                f"({tx.transaction_id} vs {counterparty_tx.transaction_id})."
            )
        assign_item_ids(counterparty_tx.transaction_id, counterparty_tx.items)

    if start_new_income_cycle and tx.transaction_type != "income_regular_allowance":
        raise ValueError(
            f"Only Regular Allowance may start a new income cycle; transaction type is '{tx.transaction_type}'."
        )

    preview = build_accounting_preview(
        paths,
        registry,
        catalog,
        tx,
        source_evidence_files=source_evidence_files,
        opening_balance_if_uninitialized=opening_balance_if_uninitialized,
    )
    if not preview["validation"]["ok"]:
        raise ValueError(f"Transaction validation failed: {preview['validation']['errors']}")

    if counterparty_tx is not None:
        cp_preview = build_accounting_preview(
            paths,
            registry,
            catalog,
            counterparty_tx,
            source_evidence_files=[],
            opening_balance_if_uninitialized=counterparty_opening_balance,
        )
        if not cp_preview["validation"]["ok"]:
            raise ValueError(
                f"Counterparty transfer leg validation failed: {cp_preview['validation']['errors']}"
            )

    acc = registry.get_account(tx.account_id)
    assert acc is not None
    cp_acc = registry.get_account(counterparty_tx.account_id) if counterparty_tx else None

    wb_path = paths.account_workbook(acc.relative_folder, tx.year)
    ev_dir = paths.account_evidence_dir(acc.relative_folder, tx.year)
    master_path = paths.master_workbook(tx.year)

    cp_wb_path = (
        paths.account_workbook(cp_acc.relative_folder, counterparty_tx.year)
        if (cp_acc and counterparty_tx)
        else None
    )
    cp_ev_dir = (
        paths.account_evidence_dir(cp_acc.relative_folder, counterparty_tx.year)
        if (cp_acc and counterparty_tx)
        else None
    )

    with ExecutionLock(paths.temporary_dir, owner_script="Transaction.py"):
        session = TemporaryRollbackSession(paths, tx.transaction_id, tx.account_id)
        session.start(
            extra_meta={
                "account_id": tx.account_id,
                "year": tx.year,
                "income_cycle": tx.income_cycle,
                "raw_files_rel": [paths.to_relative_posix(p) for _, p in source_evidence_files],
            }
        )

        try:
            # 1. Snapshot every existing file about to be modified
            session.snapshot_existing_file(paths.account_registry)
            session.snapshot_existing_file(wb_path)
            session.snapshot_existing_file(master_path)
            if cp_wb_path is not None:
                session.snapshot_existing_file(cp_wb_path)

            if settlement_targets:
                all_obs = find_all_obligations(paths, registry, only_open=False)
                for st in settlement_targets:
                    for ob_entry in all_obs:
                        if (
                            ob_entry["transaction_id"] == st["original_tx_id"]
                            and ob_entry["obligation"].obligation_id == st["obligation_id"]
                        ):
                            session.snapshot_existing_file(ob_entry["workbook_path"])
                            if ob_entry.get("json_path"):
                                session.snapshot_existing_file(ob_entry["json_path"])

            session.update_stage("STAGED")
            if simulate_interrupt_at_stage == "STAGED":
                raise InterruptedError("Simulated interruption at STAGED.")

            # 2. Build & verify immutable self-contained HTML proof
            final_html_path: Optional[Path] = None
            proof_link_primary: Optional[str] = None
            proof_link_cp: Optional[str] = None

            if source_evidence_files:
                final_html_path = html_proof_path(ev_dir, tx)
                if final_html_path.exists():
                    raise FileExistsError(
                        f"Finalized HTML proof already exists (immutable): {final_html_path}"
                    )

                staged_html = session.session_dir / final_html_path.name
                _, staged_sha, updated_ev = build_html_proof(
                    tx,
                    source_evidence_files,
                    staged_html,
                    allow_staging_overwrite=True,
                )
                expected_hashes = {ev.standardized_filename: ev.sha256 for ev in updated_ev}
                verify_res = verify_html_proof(
                    staged_html,
                    expected_source_hashes=expected_hashes,
                    expected_html_sha256=staged_sha,
                )
                if not verify_res["ok"]:
                    raise RuntimeError(f"HTML proof verification failed: {verify_res['errors']}")

                ev_dir.mkdir(parents=True, exist_ok=True)
                os.replace(str(staged_html), str(final_html_path))
                session.register_created_file(final_html_path, is_html_proof=True)

                tx.evidence = updated_ev
                tx.html_proof_relative_path = paths.to_relative_posix(final_html_path)
                tx.html_proof_sha256 = staged_sha
                tx.canonical_evidence_account_id = tx.account_id
                proof_link_primary = paths.relative_hyperlink(wb_path, final_html_path)

                if counterparty_tx is not None and cp_wb_path is not None:
                    counterparty_tx.evidence = updated_ev
                    counterparty_tx.html_proof_relative_path = tx.html_proof_relative_path
                    counterparty_tx.html_proof_sha256 = staged_sha
                    counterparty_tx.canonical_evidence_account_id = tx.account_id
                    proof_link_cp = paths.relative_hyperlink(cp_wb_path, final_html_path)

                session.update_stage("HTML_GENERATED")
                if simulate_interrupt_at_stage == "HTML_GENERATED":
                    raise InterruptedError("Simulated interruption at HTML_GENERATED.")

            now_iso = datetime.now().isoformat(timespec="seconds")
            tx.owner_approval = {
                "commit_approved": True,
                "commit_approved_at": now_iso,
                "commit_approval_id": commit_approval_id,
                "raw_deletion_approved": False,
                "raw_deletion_approved_at": None,
                "raw_deletion_approval_id": None,
                "operator_mode": operator_mode,
            }
            if counterparty_tx is not None:
                counterparty_tx.owner_approval = dict(tx.owner_approval)

            # 3. Update canonical primary account Excel workbook atomically
            if not wb_path.exists():
                create_blank_account_workbook(
                    wb_path,
                    year=tx.year,
                    account_display=acc.display_name,
                    currency=acc.currency,
                    cycle_title=tx.income_cycle,
                    opening_balance=opening_balance_if_uninitialized
                    if opening_balance_if_uninitialized is not None
                    else tx.balance_before,
                )
            wb = openpyxl.load_workbook(wb_path, data_only=False)
            carry_sheet = (
                sanitize_sheet_title(previous_income_cycle)
                if (start_new_income_cycle and previous_income_cycle)
                else None
            )
            ws = ensure_cycle_worksheet(
                wb,
                year=tx.year,
                cycle_title=tx.income_cycle,
                account_display=acc.display_name,
                currency=acc.currency,
                opening_balance=opening_balance_if_uninitialized
                if opening_balance_if_uninitialized is not None
                else tx.balance_before,
                carry_from_sheet=carry_sheet,
                is_master=False,
            )
            append_transaction_to_sheet(ws, tx, proof_hyperlink=proof_link_primary)
            if tx.related_transaction_ids:
                draw_visual_connections(ws, [[tx.transaction_id, *tx.related_transaction_ids]])
            atomic_save_workbook(wb, wb_path)

            f_check = validate_workbook_formulas(wb_path)
            if not f_check.ok:
                raise RuntimeError(f"Primary Excel formula validation failed: {f_check.errors}")

            if tx.is_canonical:
                registry.ensure_tx_id_registered(tx.transaction_id, tx.account_id, status="COMMITTED")
            if start_new_income_cycle:
                registry.set_state("Current Active Income Cycle", tx.income_cycle)

            session.update_stage("PRIMARY_COMMITTED")
            if simulate_interrupt_at_stage in ("PRIMARY_COMMITTED", "COMMITTED"):
                raise InterruptedError(f"Simulated interruption at {simulate_interrupt_at_stage}.")

            # 4. Update counterparty canonical workbook if transfer/FX
            if counterparty_tx is not None and cp_acc is not None and cp_wb_path is not None:
                if not cp_wb_path.exists():
                    create_blank_account_workbook(
                        cp_wb_path,
                        year=counterparty_tx.year,
                        account_display=cp_acc.display_name,
                        currency=cp_acc.currency,
                        cycle_title=counterparty_tx.income_cycle,
                        opening_balance=counterparty_opening_balance
                        if counterparty_opening_balance is not None
                        else counterparty_tx.balance_before,
                    )
                cp_wb = openpyxl.load_workbook(cp_wb_path, data_only=False)
                cp_ws = ensure_cycle_worksheet(
                    cp_wb,
                    year=counterparty_tx.year,
                    cycle_title=counterparty_tx.income_cycle,
                    account_display=cp_acc.display_name,
                    currency=cp_acc.currency,
                    opening_balance=counterparty_opening_balance
                    if counterparty_opening_balance is not None
                    else counterparty_tx.balance_before,
                    carry_from_sheet=carry_sheet,
                    is_master=False,
                )
                append_transaction_to_sheet(cp_ws, counterparty_tx, proof_hyperlink=proof_link_cp)
                atomic_save_workbook(cp_wb, cp_wb_path)

                cp_f_check = validate_workbook_formulas(cp_wb_path)
                if not cp_f_check.ok:
                    raise RuntimeError(
                        f"Counterparty Excel formula validation failed: {cp_f_check.errors}"
                    )
                session.update_stage("COUNTERPARTY_COMMITTED")
                if simulate_interrupt_at_stage == "COUNTERPARTY_COMMITTED":
                    raise InterruptedError("Simulated interruption at COUNTERPARTY_COMMITTED.")

            # 5. Apply settlement/obligation updates on original canonical Excel workbooks
            settlement_results: List[Dict[str, Any]] = []
            if settlement_targets:
                for st in settlement_targets:
                    res = apply_settlement_to_obligation(
                        paths=paths,
                        registry=registry,
                        original_tx_id=str(st["original_tx_id"]),
                        obligation_id=str(st["obligation_id"]),
                        settlement_tx=tx,
                        settled_amount=quantize_money(st["amount"]),
                        is_forfeiture=bool(st.get("is_forfeiture", False)),
                        is_write_off=bool(st.get("is_write_off", False)),
                        note=str(st.get("note") or ""),
                    )
                    settlement_results.append(res)
                session.update_stage("SETTLEMENTS_UPDATED")
                if simulate_interrupt_at_stage == "SETTLEMENTS_UPDATED":
                    raise InterruptedError("Simulated interruption at SETTLEMENTS_UPDATED.")

            # 6. Write derived JSON sidecars atomically beside HTML proofs
            json_path = write_transaction_json(ev_dir, tx)
            session.register_created_file(json_path)
            cp_json_path: Optional[Path] = None
            if counterparty_tx is not None and cp_ev_dir is not None:
                cp_json_path = write_transaction_json(cp_ev_dir, counterparty_tx)
                session.register_created_file(cp_json_path)

            session.update_stage("JSON_WRITTEN")
            if simulate_interrupt_at_stage == "JSON_WRITTEN":
                raise InterruptedError("Simulated interruption at JSON_WRITTEN.")

            # 7. One-way Master Synchronization (Excel-canonical!)
            master_sync_res: Optional[Dict[str, Any]] = None
            if sync_master:
                master_sync_res = synchronize_master_workbook(
                    paths, registry, tx.year, regenerate_json_from_excel=False
                )
                if settlement_targets:
                    affected_years = {tx.year}
                    for s_res in settlement_results:
                        orig_wb = paths.resolve_relative(s_res["original_workbook"])
                        orig_y = orig_wb.parent.name
                        if orig_y.isdigit() and int(orig_y) not in affected_years:
                            synchronize_master_workbook(
                                paths, registry, int(orig_y), regenerate_json_from_excel=False
                            )
                            affected_years.add(int(orig_y))

            session.update_stage("SYNCHRONIZED")
            if simulate_interrupt_at_stage == "SYNCHRONIZED":
                raise InterruptedError("Simulated interruption at SYNCHRONIZED.")

            # 8. Optional centralized raw evidence deletion ONLY if a persisted deletion approval exists
            deleted_raw_files: List[str] = []
            retained_raw_files: List[str] = []

            if source_evidence_files:
                if deletion_approval_id:
                    session.update_stage("EVIDENCE_APPROVED")
                    if simulate_interrupt_at_stage == "EVIDENCE_APPROVED":
                        raise InterruptedError("Simulated interruption at EVIDENCE_APPROVED.")
                    del_res = delete_approved_raw_evidence(
                        paths,
                        registry,
                        transaction_id=tx.transaction_id,
                        account_id=tx.account_id,
                        approval_id=deletion_approval_id,
                        active_session=session,
                        check_master=sync_master,
                    )
                    deleted_raw_files = list(del_res["deleted_raw_files"])
                    if simulate_interrupt_at_stage == "DELETING_RAW":
                        raise InterruptedError("Simulated interruption at DELETING_RAW.")
                else:
                    retained_raw_files = [
                        paths.to_relative_posix(p) for _, p in source_evidence_files if p.exists()
                    ]

            # 9. CRITICAL (Audit #8): Run FINAL READ-ONLY VERIFICATION *BEFORE* deleting temporary rollback!
            final_verify = verify_transaction_integrity(
                paths, registry, tx.transaction_id, check_master=sync_master
            )
            if not final_verify["ok"]:
                raise RuntimeError(
                    f"Final read-only verification failed (temporary rollback retained): "
                    f"{final_verify['errors']}"
                )

            session.update_stage("CLEANING_TEMP")
            if simulate_interrupt_at_stage == "CLEANING_TEMP":
                raise InterruptedError("Simulated interruption at CLEANING_TEMP.")

            session.update_stage("COMPLETED")
            session.cleanup()

            return {
                "ok": True,
                "transaction_id": tx.transaction_id,
                "account_id": tx.account_id,
                "workbook": paths.to_relative_posix(wb_path),
                "json_record": paths.to_relative_posix(json_path),
                "html_proof": paths.to_relative_posix(final_html_path) if final_html_path else None,
                "html_proof_sha256": tx.html_proof_sha256,
                "counterparty_workbook": paths.to_relative_posix(cp_wb_path) if cp_wb_path else None,
                "counterparty_json": paths.to_relative_posix(cp_json_path) if cp_json_path else None,
                "settlement_updates": settlement_results,
                "master_sync": master_sync_res,
                "deleted_raw_files": deleted_raw_files,
                "retained_raw_files": retained_raw_files,
                "final_verification": final_verify,
            }

        except InterruptedError:
            # Preserve temporary rollback copies & checkpoint for crash-recovery testing!
            raise
        except Exception:
            session.rollback()
            raise
