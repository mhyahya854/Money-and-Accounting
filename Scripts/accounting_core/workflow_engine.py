"""Unified Deterministic Accounting Workflow Engine (`workflow_engine.py`).

Single accounting engine shared identically by:
- Interactive human CLI (`Transaction.py`)
- Structured AI/automation CLI (`Transaction.py --command ...`)
- Direct Python scripts and automated test suites.

Enforces all approval gates, category validation, Excel-canonical updates,
immutable HTML proofs, JSON sidecars, settlement updates, one-way Master sync,
temporary rollback, crash recovery, and raw-file deletion safeguards.
"""

from __future__ import annotations

import shutil
from datetime import datetime
from decimal import Decimal
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple

import openpyxl

from .categories import CategoryCatalog
from .constants import CANONICAL_START_DATE
from .excel_engine import (
    append_transaction_to_sheet,
    create_blank_account_workbook,
    draw_visual_connections,
    ensure_cycle_worksheet,
    find_transaction_blocks,
    get_latest_account_balance,
    sanitize_sheet_title,
    verify_transaction_math,
)
from .formula_eval import validate_workbook_formulas
from .html_proof import (
    build_html_proof,
    html_proof_path,
    sha256_file,
    verify_html_proof,
)
from .json_records import (
    list_account_transaction_jsons,
    read_transaction_json,
    write_transaction_json,
)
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
from .travel import lookup_travel_location


def collect_existing_evidence_hashes(
    paths: ProjectPaths, registry: AccountRegistry
) -> Dict[str, str]:
    """Return map of `sha256 -> 'Tx <id> (<account>)'` across all committed transactions."""
    known: Dict[str, str] = {}
    for acc in registry.list_accounts(include_closed=True):
        acc_dir = paths.account_folder(acc.relative_folder)
        if not acc_dir.exists():
            continue
        for y_dir in acc_dir.iterdir():
            if not (y_dir.is_dir() and y_dir.name.isdigit()):
                continue
            ev_dir = y_dir / "Transaction Evidence"
            for jp in list_account_transaction_jsons(ev_dir):
                try:
                    tx = read_transaction_json(jp)
                    for ev in tx.evidence:
                        if ev.sha256:
                            known[ev.sha256] = f"Tx {tx.transaction_id} ({acc.display_name})"
                except Exception:
                    continue
    return known


def check_duplicate_evidence(
    paths: ProjectPaths,
    registry: AccountRegistry,
    source_evidence_files: List[Tuple[EvidenceItem, Path]],
) -> List[str]:
    """Detect exact duplicate evidence files (within batch or against committed history)."""
    duplicates: List[str] = []
    known = collect_existing_evidence_hashes(paths, registry)
    seen_in_batch: Dict[str, str] = {}

    for ev_item, src_path in source_evidence_files:
        if not src_path.exists():
            continue
        h = sha256_file(src_path)
        if h in seen_in_batch:
            duplicates.append(
                f"Duplicate file inside current transaction: '{src_path.name}' identical to '{seen_in_batch[h]}' (SHA-256 {h[:12]}...)"
            )
        else:
            seen_in_batch[h] = src_path.name
        if h in known:
            duplicates.append(
                f"Duplicate evidence already committed: '{src_path.name}' matches {known[h]} (SHA-256 {h[:12]}...)"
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
    """Validate everything and build the complete Section 14 Stage 8 Accounting Preview."""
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

    # Historical vs Canonical check (Section 7 & 9)
    if tx.local_date < CANONICAL_START_DATE:
        tx.is_canonical = False
        if parse_canonical_tx_number(tx.transaction_id) is not None:
            report.add_error(
                f"Historical transaction dated {tx.local_date} (< {CANONICAL_START_DATE}) "
                f"must NOT consume canonical transaction number '{tx.transaction_id}'. "
                "Use a non-canonical historical identifier once the historical convention is approved."
            )
    else:
        tx.is_canonical = True

    # Validate categories & subcategories dynamically against Markdown file (Section 16)
    ok_cat, msg_cat = catalog.validate(tx.primary_category, tx.primary_subcategory)
    if not ok_cat:
        report.add_error(f"Primary classification error: {msg_cat}")
    for item in tx.items:
        ok_i, msg_i = catalog.validate(item.category, item.subcategory)
        if not ok_i:
            report.add_error(f"Item '{item.description}' classification error: {msg_i}")

    # Check canonical workbook balance continuity
    wb_path = paths.account_workbook(acc.relative_folder, tx.year)
    if wb_path.exists():
        latest_bal, _, _ = get_latest_account_balance(wb_path, tx.income_cycle)
        if latest_bal is not None and quantize_money(latest_bal) != quantize_money(tx.balance_before):
            report.add_error(
                f"Balance continuity error for {acc.display_name}: canonical workbook latest balance is "
                f"{quantize_money(latest_bal):.2f} {acc.currency}, but transaction balance_before is "
                f"{quantize_money(tx.balance_before):.2f} {acc.currency}."
            )
    elif opening_balance_if_uninitialized is None:
        report.add_warning(
            f"Yearly workbook {wb_path.name} does not yet exist; it will be initialized on commit."
        )

    # Independent 6-point math validation
    math_report = verify_transaction_math(tx)
    for err in math_report.errors:
        report.add_error(err)
    for warn in math_report.warnings:
        report.add_warning(warn)

    # Duplicate evidence check
    if source_evidence_files:
        for dup in check_duplicate_evidence(paths, registry, source_evidence_files):
            report.add_error(dup)

    # Advisory Journal Travel timeline check (Section 15)
    iso_query = f"{tx.local_date.isoformat()}T{tx.local_time.strftime('%H:%M:%S')}{tx.utc_offset or '+00:00'}"
    travel_hint = lookup_travel_location(paths.journal_travel_timeline, iso_query)
    if (
        travel_hint
        and travel_hint.country
        and tx.country
        and not travel_hint.is_transit
        and travel_hint.country.lower() != tx.country.lower()
    ):
        report.add_warning(
            f"Location check: Transaction country is '{tx.country}', whereas Journal Travel timeline "
            f"suggests '{travel_hint.country}' ({travel_hint.period_id}). "
            "Verified transaction-specific evidence takes priority."
        )

    # Collect existing open shared payments / loans / deposits for preview visibility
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
        item_preview.append(
            {
                "item_id": it.item_id,
                "description": it.description,
                "category": it.category,
                "subcategory": it.subcategory,
                "pre_tax_price": f"{quantize_money(it.pre_tax_price):.2f} {tx.currency}"
                if it.pre_tax_price is not None
                else "N/A",
                "tax_amount": f"{quantize_money(it.tax_amount):.2f} {tx.currency}"
                if it.tax_amount is not None
                else "Unknown",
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
        "total_receipt_amount": f"{quantize_money(tx.verified_total):.2f} {tx.currency}",
        "total_bank_deduction": (
            f"{quantize_money(tx.bank_deduction):.2f} {tx.currency}"
            if tx.bank_deduction is not None
            else "0.00 (Non-Monetary)"
        ),
        "total_tax": math_report.checks.get("calculated_tax_sum"),
        "balance_after": f"{quantize_money(tx.balance_after):.2f} {tx.currency}",
        "new_obligations": [o.to_dict() for o in tx.obligations],
        "existing_open_obligations": outstanding_summary,
        "travel_hint": (
            {
                "country": travel_hint.country,
                "city": travel_hint.city,
                "timezone": travel_hint.timezone,
                "period_id": travel_hint.period_id,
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
    raw_deletion_approved: bool = False,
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
    """Commit an approved transaction atomically with rollback protection & full verification.

    `settlement_targets` entries look like:
      {"original_tx_id": "05", "obligation_id": "OB-05-01", "amount": Decimal("53.00"),
       "is_forfeiture": False, "is_write_off": False, "note": "..."}
    """
    if not commit_approved:
        raise PermissionError("Explicit owner approval (`commit_approved=True`) is required before committing.")

    source_evidence_files = source_evidence_files or []
    assign_item_ids(tx.transaction_id, tx.items)
    if counterparty_tx is not None:
        if counterparty_tx.transaction_id != tx.transaction_id:
            raise ValueError(
                f"Internal transfer / conversion legs must share the same Transaction ID "
                f"({tx.transaction_id} vs {counterparty_tx.transaction_id})."
            )
        assign_item_ids(counterparty_tx.transaction_id, counterparty_tx.items)

    # Validate Income Cycle rule (Section 22): only Regular Allowance may open a new cycle
    if start_new_income_cycle and tx.transaction_type != "income_regular_allowance":
        raise ValueError(
            f"Only Regular Allowance may start a new income cycle; transaction type is '{tx.transaction_type}'."
        )

    # Run full pre-commit accounting preview & validation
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
                "raw_files": [str(p) for _, p in source_evidence_files],
            }
        )

        try:
            # 1. Prepare temporary rollback snapshots of every file about to be touched
            session.snapshot_existing_file(paths.account_registry)
            session.snapshot_existing_file(wb_path)
            session.snapshot_existing_file(master_path)
            if cp_wb_path is not None:
                session.snapshot_existing_file(cp_wb_path)

            # Snapshot any original workbooks/JSONs whose obligations will be settled
            if settlement_targets:
                all_obs = find_all_obligations(paths, registry, only_open=False)
                for st in settlement_targets:
                    for ob_entry in all_obs:
                        if (
                            ob_entry["transaction_id"] == st["original_tx_id"]
                            and ob_entry["obligation"].obligation_id == st["obligation_id"]
                        ):
                            session.snapshot_existing_file(ob_entry["workbook_path"])
                            session.snapshot_existing_file(ob_entry["json_path"])

            session.update_stage("STAGED")
            if simulate_interrupt_at_stage == "STAGED":
                raise InterruptedError("Simulated crash at STAGED stage for recovery verification.")

            # 2. Generate & verify immutable self-contained HTML proof (if evidence exists)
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
                # Verify byte-exact extraction & SHA-256 against original files BEFORE publishing!
                expected_hashes = {ev.standardized_filename: ev.sha256 for ev in updated_ev}
                verify_res = verify_html_proof(
                    staged_html,
                    expected_source_hashes=expected_hashes,
                    expected_html_sha256=staged_sha,
                )
                if not verify_res["ok"]:
                    raise RuntimeError(f"HTML proof verification failed: {verify_res['errors']}")

                ev_dir.mkdir(parents=True, exist_ok=True)
                shutil.move(str(staged_html), str(final_html_path))
                session.register_created_file(final_html_path)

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

            # Record approval metadata
            now_iso = datetime.now().isoformat(timespec="seconds")
            tx.owner_approval = {
                "commit_approved": True,
                "commit_approved_at": now_iso,
                "raw_deletion_approved": False,
                "raw_deletion_approved_at": None,
                "operator_mode": operator_mode,
            }
            if counterparty_tx is not None:
                counterparty_tx.owner_approval = dict(tx.owner_approval)

            # 3. Update canonical primary account Excel workbook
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
            wb.save(wb_path)

            # 4. Validate Excel formulas on canonical primary workbook
            f_check = validate_workbook_formulas(wb_path)
            if not f_check.ok:
                raise RuntimeError(f"Primary Excel formula validation failed: {f_check.errors}")

            # 5. Write primary JSON sidecar
            json_path = write_transaction_json(ev_dir, tx)
            session.register_created_file(json_path)

            # 6. If internal transfer / FX conversion, update counterparty canonical workbook & JSON too
            cp_json_path: Optional[Path] = None
            if counterparty_tx is not None and cp_acc is not None and cp_wb_path is not None and cp_ev_dir is not None:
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
                cp_wb.save(cp_wb_path)

                cp_f_check = validate_workbook_formulas(cp_wb_path)
                if not cp_f_check.ok:
                    raise RuntimeError(
                        f"Counterparty Excel formula validation failed: {cp_f_check.errors}"
                    )
                cp_json_path = write_transaction_json(cp_ev_dir, counterparty_tx)
                session.register_created_file(cp_json_path)

            # 7. Update Account Registry numbering & active cycle if starting new cycle
            if tx.is_canonical:
                registry.ensure_tx_id_registered(tx.transaction_id, tx.account_id, status="COMMITTED")
            if start_new_income_cycle:
                registry.set_state("Current Active Income Cycle", tx.income_cycle)

            # 8. Apply any settlement/obligation updates on prior transactions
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

            session.update_stage("COMMITTED")
            if simulate_interrupt_at_stage == "COMMITTED":
                raise InterruptedError("Simulated crash at COMMITTED stage for recovery verification.")

            # 9. One-way Master Synchronization
            master_sync_res: Optional[Dict[str, Any]] = None
            if sync_master:
                master_sync_res = synchronize_master_workbook(paths, registry, tx.year)
                # Also sync any prior years affected by cross-year settlements
                if settlement_targets:
                    affected_years = {tx.year}
                    for s_res in settlement_results:
                        orig_y = Path(s_res["original_workbook"]).parent.name
                        if orig_y.isdigit() and int(orig_y) not in affected_years:
                            synchronize_master_workbook(paths, registry, int(orig_y))
                            affected_years.add(int(orig_y))

            session.update_stage("SYNCHRONIZED")
            if simulate_interrupt_at_stage == "SYNCHRONIZED":
                raise InterruptedError("Simulated crash at SYNCHRONIZED stage for recovery verification.")

            # 10. Pre-deletion read-only verification of everything committed
            integrity = verify_transaction_integrity(
                paths, registry, tx.transaction_id, check_master=sync_master
            )
            if not integrity["ok"]:
                raise RuntimeError(f"Post-commit integrity verification failed: {integrity['errors']}")

            # 11. Stage 10/11: Raw evidence deletion ONLY with explicit owner approval
            deleted_raw_files: List[str] = []
            retained_raw_files: List[str] = []

            if source_evidence_files:
                if raw_deletion_approved:
                    session.update_stage("EVIDENCE_APPROVED")
                    tx.owner_approval["raw_deletion_approved"] = True
                    tx.owner_approval["raw_deletion_approved_at"] = datetime.now().isoformat(timespec="seconds")
                    write_transaction_json(ev_dir, tx)
                    if counterparty_tx is not None and cp_ev_dir is not None:
                        counterparty_tx.owner_approval = dict(tx.owner_approval)
                        write_transaction_json(cp_ev_dir, counterparty_tx)

                    for _, raw_path in source_evidence_files:
                        if raw_path.exists():
                            raw_path.unlink()
                            deleted_raw_files.append(str(raw_path))
                else:
                    retained_raw_files = [str(p) for _, p in source_evidence_files if p.exists()]

            # 12. Final completion & automatic cleanup of temporary rollback snapshots
            session.update_stage("COMPLETED")
            session.cleanup()

            final_verify = verify_transaction_integrity(
                paths, registry, tx.transaction_id, check_master=sync_master
            )

            return {
                "ok": final_verify["ok"],
                "transaction_id": tx.transaction_id,
                "account_id": tx.account_id,
                "workbook": str(wb_path),
                "json_record": str(json_path),
                "html_proof": str(final_html_path) if final_html_path else None,
                "counterparty_workbook": str(cp_wb_path) if cp_wb_path else None,
                "counterparty_json": str(cp_json_path) if cp_json_path else None,
                "settlement_updates": settlement_results,
                "master_sync": master_sync_res,
                "deleted_raw_files": deleted_raw_files,
                "retained_raw_files": retained_raw_files,
                "final_verification": final_verify,
            }

        except InterruptedError:
            # Deliberately preserve temporary rollback & checkpoint so interruption recovery can be verified!
            raise
        except Exception:
            session.rollback()
            raise
