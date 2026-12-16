"""Crash-safe temporary rollback, complete pre-mutation checkpoints, forward recovery,
and comprehensive read-only end-to-end integrity verification (`recovery.py`).

Audit Round 2 upgrades (Sections 1, 3, 5, 6, 7, 8):
- Re-exports atomic OS/thread-safe `ExecutionLock` & `ConcurrencyLockError` from `locking.py`.
- Supports complete pre-mutation plans: every affected existing file is snapshotted before
  mutation AND every planned newly created file is registered in the checkpoint BEFORE publication!
- Atomic per-file rollback restoration (`copy -> fsync -> SHA-256 verify -> os.replace`) with
  independent post-rollback SHA-256 verification before removing temporary rollback artifacts.
- Survives failures during rollback AND a second interruption while recovering the first!
- Once irreversible raw evidence deletion has begun, REFUSES automatic rollback of financial
  records (never leaving an orphaned HTML proof), preferring safe forward-recovery or halting
  with all remaining records & recovery artifacts preserved.
- Complete read-only `verify_transaction_integrity()` comparing canonical Excel, formula
  semantics + LibreOffice recalculation, balance continuity, transfer pairs, derived JSON
  sidecar fields, proof hyperlinks & manifest ownership, and full Master workbook consolidation.
"""

from __future__ import annotations

import json
import os
import shutil
import tempfile
import uuid
from datetime import datetime
from decimal import Decimal
from pathlib import Path
from typing import Any, Callable, Dict, List, Optional, Tuple

from .approvals import mark_approval_consumed
from .constants import TRANSFER_TRANSACTION_TYPES
from .excel_engine import (
    parse_canonical_workbook,
    parse_master_workbook,
    read_canonical_workbook_summary,
    sanitize_sheet_title,
    verify_transaction_math,
    verify_workbook_block_formula_semantics,
)
from .formula_eval import validate_workbook_formulas
from .html_proof import sha256_file, verify_html_proof
from .json_records import atomic_write_text, find_json_for_tx_id, read_transaction_json
from .locking import ConcurrencyLockError, ExecutionLock
from .models import AccountRecord, TransactionRecord
from .money import ZERO, quantize_money
from .numbering import normalize_tx_id, parse_canonical_tx_number, tx_ids_equivalent
from .paths import ProjectPaths
from .registry import AccountRegistry
from .transfers import validate_and_consolidate_same_id_legs, validate_transfer_pair

CHECKPOINT_STAGES = [
    "RENAMING",
    "RESERVED",
    "DISCOVERED",
    "STAGED",
    "HTML_GENERATED",
    "PRIMARY_COMMITTED",
    "COUNTERPARTY_COMMITTED",
    "CYCLE_PROVISIONED",
    "SETTLEMENTS_UPDATED",
    "JSON_WRITTEN",
    "SYNCHRONIZED",
    "APPROVAL_CONSUMED",
    "EVIDENCE_APPROVED",
    "DELETING_RAW",
    "CLEANING_TEMP",
    "COMPLETED",
]


def _atomic_copy_file(src: Path, dst: Path) -> None:
    """Copy `src` to `dst` atomically via sibling temp file + fsync + `os.replace()`."""
    dst.parent.mkdir(parents=True, exist_ok=True)
    fd, tmp_name = tempfile.mkstemp(
        prefix=f".restore_{dst.name}_", suffix=".tmp", dir=str(dst.parent)
    )
    tmp_path = Path(tmp_name)
    try:
        with src.open("rb") as f_in, os.fdopen(fd, "wb") as f_out:
            shutil.copyfileobj(f_in, f_out, length=65536)
            f_out.flush()
            os.fsync(f_out.fileno())
        os.replace(str(tmp_path), str(dst))
    except Exception:
        tmp_path.unlink(missing_ok=True)
        raise


class TemporaryRollbackSession:
    """Crash-surviving temporary rollback copies & atomic JSON checkpoints in `Scripts/Z-Temporary/`."""

    def __init__(
        self,
        paths: ProjectPaths,
        tx_id: str,
        account_id: str,
        *,
        checkpoint_filename: Optional[str] = None,
        session_prefix: Optional[str] = None,
    ):
        self.paths = paths
        self.tx_id = tx_id
        self.account_id = account_id
        prefix = session_prefix or f"tx_{tx_id}"
        self.session_id = f"{prefix}_{uuid.uuid4().hex[:8]}"
        self.session_dir = paths.temporary_dir / f"rollback_{self.session_id}"
        self.checkpoint_path = paths.temporary_dir / (
            checkpoint_filename or f"checkpoint_{tx_id}.json"
        )
        self.manifest_files: List[Dict[str, Any]] = []
        self.planned_created_paths: List[str] = []  # Registered BEFORE creation/publication!
        self.created_paths: List[str] = []  # Portable relative POSIX paths
        self.deleted_raw_files: List[str] = []  # Portable relative POSIX paths
        self.html_proof_rel_path: Optional[str] = None
        self.stage: str = "DISCOVERED"
        self.operation_type: str = "transaction_commit"

    def start(self, extra_meta: Optional[Dict[str, Any]] = None) -> None:
        self.paths.temporary_dir.mkdir(parents=True, exist_ok=True)
        self.session_dir.mkdir(parents=True, exist_ok=True)
        self.update_stage("DISCOVERED", extra_meta=extra_meta)

    def snapshot_existing_file(self, target_path: Path) -> None:
        rel_target = self.paths.to_relative_posix(target_path)
        for entry in self.manifest_files:
            if entry["target_rel"] == rel_target:
                return
        abs_target = target_path.resolve()
        if abs_target.exists():
            backup_name = f"{len(self.manifest_files):03d}_{abs_target.name}"
            backup_path = self.session_dir / backup_name
            _atomic_copy_file(abs_target, backup_path)
            orig_sha = sha256_file(abs_target)
            if sha256_file(backup_path) != orig_sha:
                raise RuntimeError(f"Snapshot integrity verification failed for {rel_target}")
            self.manifest_files.append(
                {
                    "target_rel": rel_target,
                    "backup_rel": self.paths.to_relative_posix(backup_path),
                    "existed": True,
                    "original_sha256": orig_sha,
                }
            )
        else:
            self.manifest_files.append(
                {
                    "target_rel": rel_target,
                    "backup_rel": None,
                    "existed": False,
                    "original_sha256": None,
                }
            )
        self._write_checkpoint()

    def register_planned_created_file(self, path: Path, is_html_proof: bool = False) -> None:
        """Register a planned newly created file BEFORE writing or publishing it on disk
        so there is ZERO interruption window between file creation and checkpoint registration!
        """
        rel = self.paths.to_relative_posix(path)
        if rel not in self.planned_created_paths:
            self.planned_created_paths.append(rel)
        if rel not in self.created_paths:
            self.created_paths.append(rel)
        if is_html_proof:
            self.html_proof_rel_path = rel
        self._write_checkpoint()

    def register_created_file(self, path: Path, is_html_proof: bool = False) -> None:
        self.register_planned_created_file(path, is_html_proof=is_html_proof)

    def record_deleted_raw_file(self, rel_path: str) -> None:
        if rel_path not in self.deleted_raw_files:
            self.deleted_raw_files.append(rel_path)
            self._write_checkpoint()

    def update_stage(self, stage: str, extra_meta: Optional[Dict[str, Any]] = None) -> None:
        if stage not in CHECKPOINT_STAGES:
            raise ValueError(f"Unknown checkpoint stage: {stage}")
        self.stage = stage
        self._write_checkpoint(extra_meta=extra_meta)

    def _write_checkpoint(self, extra_meta: Optional[Dict[str, Any]] = None) -> None:
        existing: Dict[str, Any] = {}
        if self.checkpoint_path.exists():
            try:
                existing = json.loads(self.checkpoint_path.read_text(encoding="utf-8"))
            except Exception:
                existing = {}
        data = {
            **existing,
            "operation_type": self.operation_type,
            "session_id": self.session_id,
            "transaction_id": self.tx_id,
            "account_id": self.account_id,
            "stage": self.stage,
            "updated_at": datetime.now().isoformat(timespec="seconds"),
            "session_dir_rel": self.paths.to_relative_posix(self.session_dir),
            "snapshots": self.manifest_files,
            "planned_created_paths": self.planned_created_paths,
            "created_paths": self.created_paths,
            "html_proof_rel_path": self.html_proof_rel_path,
            "deleted_raw_files": self.deleted_raw_files,
        }
        if extra_meta:
            data["meta"] = {**(existing.get("meta") or {}), **extra_meta}
        atomic_write_text(self.checkpoint_path, json.dumps(data, indent=2) + "\n")

    def rollback(
        self, on_restore_step: Optional[Callable[[str], None]] = None
    ) -> Dict[str, Any]:
        return rollback_from_checkpoint(
            self.paths, self.checkpoint_path, on_restore_step=on_restore_step
        )

    def cleanup(self) -> None:
        """Delete temporary rollback copies & checkpoint ONLY after verified completion."""
        if self.session_dir.exists():
            shutil.rmtree(self.session_dir, ignore_errors=True)
        try:
            self.checkpoint_path.unlink(missing_ok=True)
        except OSError:
            pass


def _resolve_checkpoint_path(paths: ProjectPaths, entry_rel_or_abs: str) -> Path:
    p = Path(entry_rel_or_abs)
    return p if p.is_absolute() else paths.resolve_relative(entry_rel_or_abs)


def _has_any_deleted_raw_evidence(paths: ProjectPaths, data: Dict[str, Any]) -> bool:
    """Return True if irreversible raw evidence deletion has already started or removed any raw file."""
    if data.get("deleted_raw_files"):
        return True
    stage = str(data.get("stage") or "")
    tx_id = str(data.get("transaction_id") or "")
    # Check any active cleanup journals for this tx_id
    if tx_id and paths.temporary_dir.exists():
        for jp in paths.temporary_dir.glob(f"cleanup_journal_{tx_id}_*.json"):
            try:
                jdata = json.loads(jp.read_text(encoding="utf-8"))
                for f_entry in jdata.get("files") or []:
                    if f_entry.get("status") in ("DELETING", "DELETED"):
                        return True
            except Exception:
                pass
    raw_meta_files = list((data.get("meta") or {}).get("raw_files_rel") or [])
    if raw_meta_files and stage in ("EVIDENCE_APPROVED", "DELETING_RAW", "CLEANING_TEMP"):
        for r_rel in raw_meta_files:
            if not _resolve_checkpoint_path(paths, r_rel).exists():
                return True
    return False


def rollback_from_checkpoint(
    paths: ProjectPaths,
    checkpoint_path: Path,
    *,
    on_restore_step: Optional[Callable[[str], None]] = None,
) -> Dict[str, Any]:
    """Atomically restore pre-transaction state cleanly from a persisted crash checkpoint.

    CRITICAL SAFETY INVARIANTS (Audit Round 1 #8 & Audit Round 2 Section 5):
    1. If ANY original raw file was ALREADY deleted, REFUSE automatic rollback of financial
       records (never leave an orphaned HTML proof with rolled-back financial records!) and
       preserve HTML proof + all recovery artifacts for safe forward-recovery!
    2. Restore every file atomically (`copy -> fsync -> os.replace`) and persist rollback
       progress so a second interruption during rollback can safely resume!
    3. Independently verify EVERY restored file's SHA-256 and EVERY removed file's absence
       BEFORE deleting temporary rollback snapshots & checkpoint!
    4. If ANY restore or verification error occurs, RETAIN all snapshots & checkpoint intact!
    """
    data = json.loads(checkpoint_path.read_text(encoding="utf-8"))
    restored: List[str] = []
    removed: List[str] = []
    preserved_html: List[str] = []
    errors: List[str] = []

    html_rel = data.get("html_proof_rel_path")
    raw_already_gone = _has_any_deleted_raw_evidence(paths, data)

    # CRITICAL (Audit Round 2 Section 5): Once irreversible raw deletion has begun,
    # NEVER automatically roll back financial records while leaving an orphaned HTML proof!
    if raw_already_gone:
        if html_rel:
            preserved_html.append(html_rel)
        msg = (
            "ROLLBACK REFUSED (POST-DELETION PHASE): One or more original raw evidence files "
            "have already been deleted. Refusing to roll back financial records while leaving "
            "an orphaned HTML proof; use safe forward-recovery instead."
        )
        data["rollback_refused_post_deletion"] = True
        data["rollback_attempted_at"] = datetime.now().isoformat(timespec="seconds")
        atomic_write_text(checkpoint_path, json.dumps(data, indent=2) + "\n")
        return {
            "ok": False,
            "rollback_refused_post_deletion": True,
            "forward_recovery_required": True,
            "restored": [],
            "removed": [],
            "preserved_html": preserved_html,
            "errors": [msg],
            "recovery_files_retained": True,
        }

    # Persist rollback-in-progress state so a second crash during rollback resumes cleanly
    data["rollback_in_progress"] = True
    data["rollback_started_at"] = data.get("rollback_started_at") or datetime.now().isoformat(
        timespec="seconds"
    )
    atomic_write_text(checkpoint_path, json.dumps(data, indent=2) + "\n")

    snapshots = list(data.get("snapshots") or [])
    for entry in reversed(snapshots):
        t_key = entry.get("target_rel") or entry.get("target")
        b_key = entry.get("backup_rel") or entry.get("backup")
        target = _resolve_checkpoint_path(paths, t_key)
        try:
            if on_restore_step is not None:
                on_restore_step(f"BEFORE_RESTORE:{t_key}")
            if entry.get("existed"):
                if not b_key:
                    raise FileNotFoundError(f"Snapshot backup path missing for {t_key}")
                backup = _resolve_checkpoint_path(paths, b_key)
                if not backup.exists():
                    raise FileNotFoundError(f"Snapshot backup file missing: {b_key}")
                exp_sha = entry.get("original_sha256")
                if exp_sha and sha256_file(backup) != exp_sha:
                    raise RuntimeError(f"Snapshot backup corrupted for {t_key}")
                _atomic_copy_file(backup, target)
                restored.append(paths.to_relative_posix(target))
            elif target.exists():
                target.unlink()
                removed.append(paths.to_relative_posix(target))
            if on_restore_step is not None:
                on_restore_step(f"AFTER_RESTORE:{t_key}")
        except InterruptedError:
            # Second interruption during rollback: preserve ALL snapshots & checkpoint for safe resume!
            data["rollback_interrupted_at"] = datetime.now().isoformat(timespec="seconds")
            atomic_write_text(checkpoint_path, json.dumps(data, indent=2) + "\n")
            raise
        except Exception as exc:
            errors.append(f"Failed restoring {t_key}: {exc}")

    # Remove all newly created / planned-created files (only if not snapshotted as existed=True)
    existed_targets = {
        (e.get("target_rel") or e.get("target"))
        for e in snapshots
        if e.get("existed")
    }
    all_created = list(
        dict.fromkeys(
            list(data.get("planned_created_paths") or [])
            + list(data.get("created_paths") or [])
        )
    )
    if not errors:
        for cp_rel in reversed(all_created):
            if cp_rel in existed_targets:
                continue
            p = _resolve_checkpoint_path(paths, cp_rel)
            try:
                if on_restore_step is not None:
                    on_restore_step(f"BEFORE_REMOVE_CREATED:{cp_rel}")
                if p.exists():
                    p.unlink()
                    removed.append(cp_rel)
                if on_restore_step is not None:
                    on_restore_step(f"AFTER_REMOVE_CREATED:{cp_rel}")
            except InterruptedError:
                data["rollback_interrupted_at"] = datetime.now().isoformat(timespec="seconds")
                atomic_write_text(checkpoint_path, json.dumps(data, indent=2) + "\n")
                raise
            except Exception as exc:
                errors.append(f"Failed removing created file {cp_rel}: {exc}")

    # INDEPENDENT POST-ROLLBACK VERIFICATION before touching temporary rollback artifacts!
    if not errors:
        for entry in snapshots:
            t_key = entry.get("target_rel") or entry.get("target")
            target = _resolve_checkpoint_path(paths, t_key)
            if entry.get("existed"):
                if not target.exists():
                    errors.append(f"Post-rollback verification failed: restored file missing ({t_key})")
                else:
                    exp_sha = entry.get("original_sha256")
                    if exp_sha and sha256_file(target) != exp_sha:
                        errors.append(
                            f"Post-rollback verification failed: SHA-256 mismatch on restored file ({t_key})"
                        )
            else:
                if target.exists():
                    errors.append(
                        f"Post-rollback verification failed: newly created file still exists ({t_key})"
                    )
        for cp_rel in all_created:
            if cp_rel in existed_targets:
                continue
            p = _resolve_checkpoint_path(paths, cp_rel)
            if p.exists():
                errors.append(
                    f"Post-rollback verification failed: created artifact still exists ({cp_rel})"
                )

    if errors:
        data["rollback_failed"] = True
        data["rollback_errors"] = errors
        data["rollback_attempted_at"] = datetime.now().isoformat(timespec="seconds")
        atomic_write_text(checkpoint_path, json.dumps(data, indent=2) + "\n")
        return {
            "ok": False,
            "restored": restored,
            "removed": removed,
            "preserved_html": preserved_html,
            "errors": errors,
            "recovery_files_retained": True,
        }

    # ONLY remove temporary rollback snapshots & checkpoint after 100% independent verification!
    session_dir_key = data.get("session_dir_rel") or data.get("session_dir")
    if session_dir_key:
        sdir = _resolve_checkpoint_path(paths, session_dir_key)
        if sdir.exists():
            shutil.rmtree(sdir, ignore_errors=True)
    try:
        checkpoint_path.unlink(missing_ok=True)
    except OSError:
        pass

    return {
        "ok": True,
        "restored": restored,
        "removed": removed,
        "preserved_html": preserved_html,
        "errors": [],
        "recovery_files_retained": False,
        "restored_state_verified": True,
    }


def _find_all_committed_transactions(
    paths: ProjectPaths, registry: AccountRegistry
) -> Dict[str, List[Dict[str, Any]]]:
    """Discover ALL committed transactions DIRECTLY from canonical account Excel workbooks (read-only)."""
    found: Dict[str, List[Dict[str, Any]]] = {}
    for acc in registry.list_accounts(include_closed=True):
        acc_dir = paths.account_folder(acc.relative_folder)
        if not acc_dir.exists():
            continue
        for y_dir in sorted(p for p in acc_dir.iterdir() if p.is_dir() and p.name.isdigit()):
            wb_path = y_dir / f"{y_dir.name}.xlsx"
            if not wb_path.exists():
                continue
            ev_dir = y_dir / "Transaction Evidence"
            try:
                txs, _ = parse_canonical_workbook(wb_path, acc, project_root=paths.root)
            except Exception:
                continue
            for tx in txs:
                norm_id = normalize_tx_id(tx.transaction_id)
                jp = find_json_for_tx_id(ev_dir, tx.transaction_id)
                found.setdefault(norm_id, []).append(
                    {
                        "tx": tx,
                        "account": acc,
                        "year": int(y_dir.name),
                        "json_path": jp,
                        "workbook_path": wb_path,
                    }
                )
    return found


def _compare_canonical_vs_json_full(
    excel_tx: TransactionRecord, json_tx: TransactionRecord
) -> List[str]:
    """Complete record-level financial comparison between canonical Excel and derived JSON sidecar."""
    diffs: List[str] = []
    if not tx_ids_equivalent(excel_tx.transaction_id, json_tx.transaction_id):
        diffs.append(f"transaction_id: Excel={excel_tx.transaction_id} vs JSON={json_tx.transaction_id}")
    if excel_tx.account_id != json_tx.account_id:
        diffs.append(f"account_id: Excel={excel_tx.account_id} vs JSON={json_tx.account_id}")
    if excel_tx.currency.upper() != json_tx.currency.upper():
        diffs.append(f"currency: Excel={excel_tx.currency} vs JSON={json_tx.currency}")
    if excel_tx.flow_direction != json_tx.flow_direction:
        diffs.append(f"flow_direction: Excel={excel_tx.flow_direction} vs JSON={json_tx.flow_direction}")
    if excel_tx.local_date != json_tx.local_date:
        diffs.append(f"local_date: Excel={excel_tx.local_date} vs JSON={json_tx.local_date}")
    if excel_tx.local_time.replace(second=0) != json_tx.local_time.replace(second=0):
        diffs.append(f"local_time: Excel={excel_tx.local_time} vs JSON={json_tx.local_time}")
    if excel_tx.country != json_tx.country:
        diffs.append(f"country: Excel={excel_tx.country!r} vs JSON={json_tx.country!r}")
    if excel_tx.primary_category != json_tx.primary_category or excel_tx.primary_subcategory != json_tx.primary_subcategory:
        diffs.append(
            f"primary_category: Excel=({excel_tx.primary_category}/{excel_tx.primary_subcategory}) "
            f"vs JSON=({json_tx.primary_category}/{json_tx.primary_subcategory})"
        )
    if quantize_money(excel_tx.verified_total) != quantize_money(json_tx.verified_total):
        diffs.append(
            f"verified_total: Excel={quantize_money(excel_tx.verified_total):.2f} "
            f"vs JSON={quantize_money(json_tx.verified_total):.2f}"
        )
    if quantize_money(excel_tx.balance_before) != quantize_money(json_tx.balance_before):
        diffs.append(
            f"balance_before: Excel={quantize_money(excel_tx.balance_before):.2f} "
            f"vs JSON={quantize_money(json_tx.balance_before):.2f}"
        )
    if quantize_money(excel_tx.balance_after) != quantize_money(json_tx.balance_after):
        diffs.append(
            f"balance_after: Excel={quantize_money(excel_tx.balance_after):.2f} "
            f"vs JSON={quantize_money(json_tx.balance_after):.2f}"
        )

    # Independent receipt & bank totals (when recorded in canonical Excel META)
    for field_name in ("receipt_subtotal", "receipt_tax_total", "receipt_final_total", "bank_deduction"):
        ev = getattr(excel_tx, field_name)
        jv = getattr(json_tx, field_name)
        if ev is not None and (jv is None or quantize_money(ev) != quantize_money(jv)):
            diffs.append(f"{field_name}: Excel={ev} vs JSON={jv}")

    # Related transactions & counterparty transfer links
    if sorted(set(excel_tx.related_transaction_ids)) != sorted(set(json_tx.related_transaction_ids)):
        diffs.append(
            f"related_transaction_ids: Excel={excel_tx.related_transaction_ids} "
            f"vs JSON={json_tx.related_transaction_ids}"
        )
    if (excel_tx.counterparty_account_id or None) != (json_tx.counterparty_account_id or None):
        diffs.append(
            f"counterparty_account_id: Excel={excel_tx.counterparty_account_id} "
            f"vs JSON={json_tx.counterparty_account_id}"
        )

    # Evidence hyperlink destination consistency
    if (excel_tx.html_proof_relative_path or None) != (json_tx.html_proof_relative_path or None):
        diffs.append(
            f"html_proof_relative_path: Excel={excel_tx.html_proof_relative_path} "
            f"vs JSON={json_tx.html_proof_relative_path}"
        )

    # Item-by-item complete comparison (including running balance!)
    if len(excel_tx.items) != len(json_tx.items):
        diffs.append(f"item_count: Excel={len(excel_tx.items)} vs JSON={len(json_tx.items)}")
    else:
        for ei, ji in zip(excel_tx.items, json_tx.items):
            if ei.item_id != ji.item_id:
                diffs.append(f"item_id: Excel={ei.item_id} vs JSON={ji.item_id}")
            if ei.description != ji.description:
                diffs.append(f"item {ei.item_id} description: Excel={ei.description!r} vs JSON={ji.description!r}")
            if ei.category != ji.category or ei.subcategory != ji.subcategory:
                diffs.append(
                    f"item {ei.item_id} category: Excel=({ei.category}/{ei.subcategory}) "
                    f"vs JSON=({ji.category}/{ji.subcategory})"
                )
            if quantize_money(ei.final_price) != quantize_money(ji.final_price):
                diffs.append(f"item {ei.item_id} final_price: Excel={ei.final_price} vs JSON={ji.final_price}")
            if (ei.pre_tax_price is not None) != (ji.pre_tax_price is not None) or (
                ei.pre_tax_price is not None and quantize_money(ei.pre_tax_price) != quantize_money(ji.pre_tax_price)
            ):
                diffs.append(f"item {ei.item_id} pre_tax_price: Excel={ei.pre_tax_price} vs JSON={ji.pre_tax_price}")
            if (ei.tax_amount is not None) != (ji.tax_amount is not None) or (
                ei.tax_amount is not None and quantize_money(ei.tax_amount) != quantize_money(ji.tax_amount)
            ):
                diffs.append(f"item {ei.item_id} tax_amount: Excel={ei.tax_amount} vs JSON={ji.tax_amount}")
            if (ei.running_balance is not None and ji.running_balance is not None) and (
                quantize_money(ei.running_balance) != quantize_money(ji.running_balance)
            ):
                diffs.append(
                    f"item {ei.item_id} running_balance: Excel={ei.running_balance} vs JSON={ji.running_balance}"
                )

    # Obligations & settlements comparison
    if len(excel_tx.obligations) != len(json_tx.obligations):
        diffs.append(f"obligations_count: Excel={len(excel_tx.obligations)} vs JSON={len(json_tx.obligations)}")
    else:
        for eo, jo in zip(excel_tx.obligations, json_tx.obligations):
            eo.refresh_status()
            jo.refresh_status()
            if eo.obligation_id != jo.obligation_id:
                diffs.append(f"obligation_id: Excel={eo.obligation_id} vs JSON={jo.obligation_id}")
            if eo.status != jo.status:
                diffs.append(f"obligation {eo.obligation_id} status: Excel={eo.status} vs JSON={jo.status}")
            if quantize_money(eo.original_amount) != quantize_money(jo.original_amount):
                diffs.append(f"obligation {eo.obligation_id} original_amount: Excel={eo.original_amount} vs JSON={jo.original_amount}")
            if quantize_money(eo.settled_amount) != quantize_money(jo.settled_amount):
                diffs.append(f"obligation {eo.obligation_id} settled_amount: Excel={eo.settled_amount} vs JSON={jo.settled_amount}")
            if quantize_money(eo.remaining_amount) != quantize_money(jo.remaining_amount):
                diffs.append(f"obligation {eo.obligation_id} remaining_amount: Excel={eo.remaining_amount} vs JSON={jo.remaining_amount}")
            e_set = [(s.settlement_tx_id, str(quantize_money(s.amount))) for s in eo.settlements]
            j_set = [(s.settlement_tx_id, str(quantize_money(s.amount))) for s in jo.settlements]
            if e_set != j_set:
                diffs.append(f"obligation {eo.obligation_id} settlements: Excel={e_set} vs JSON={j_set}")

    return diffs


def _compare_expected_vs_master_record(
    expected: TransactionRecord, master_rec: Dict[str, Any]
) -> List[str]:
    """Compare expected canonical consolidation against actual Master workbook block record."""
    diffs: List[str] = []
    if sanitize_sheet_title(expected.income_cycle) != master_rec["sheet_name"]:
        diffs.append(
            f"Master sheet mismatch: expected '{sanitize_sheet_title(expected.income_cycle)}', "
            f"found '{master_rec['sheet_name']}'."
        )
    if expected.account_display_name != master_rec["account_display_name"]:
        diffs.append(
            f"Master account_display mismatch: expected '{expected.account_display_name}', "
            f"found '{master_rec['account_display_name']}'."
        )
    if expected.currency.upper() != (master_rec["currency"] or "").upper():
        diffs.append(
            f"Master currency mismatch: expected '{expected.currency}', found '{master_rec['currency']}'."
        )
    if expected.flow_direction != master_rec["flow_direction"]:
        diffs.append(
            f"Master flow_direction mismatch: expected '{expected.flow_direction}', "
            f"found '{master_rec['flow_direction']}'."
        )
    if expected.local_date.isoformat() != master_rec["local_date"]:
        diffs.append(
            f"Master date mismatch: expected '{expected.local_date.isoformat()}', found '{master_rec['local_date']}'."
        )
    if expected.local_time.strftime("%H:%M") != (master_rec["local_time"] or "")[:5]:
        diffs.append(
            f"Master time mismatch: expected '{expected.local_time.strftime('%H:%M:%S')}', found '{master_rec['local_time']}'."
        )
    if expected.country != master_rec["country"]:
        diffs.append(
            f"Master country mismatch: expected '{expected.country}', found '{master_rec['country']}'."
        )
    if expected.primary_category != master_rec["primary_category"] or expected.primary_subcategory != master_rec["primary_subcategory"]:
        diffs.append(
            f"Master category mismatch: expected ({expected.primary_category}/{expected.primary_subcategory}), "
            f"found ({master_rec['primary_category']}/{master_rec['primary_subcategory']})."
        )
    if f"{quantize_money(expected.verified_total):.2f}" != master_rec["verified_total"]:
        diffs.append(
            f"Master verified_total mismatch: expected {quantize_money(expected.verified_total):.2f}, "
            f"found {master_rec['verified_total']}."
        )
    if f"{quantize_money(expected.balance_before):.2f}" != master_rec["balance_before"]:
        diffs.append(
            f"Master balance_before mismatch: expected {quantize_money(expected.balance_before):.2f}, "
            f"found {master_rec['balance_before']}."
        )
    if f"{quantize_money(expected.balance_after):.2f}" != master_rec["balance_after"]:
        diffs.append(
            f"Master balance_after mismatch: expected {quantize_money(expected.balance_after):.2f}, "
            f"found {master_rec['balance_after']}."
        )
    if master_rec["total_row_balance"] != f"{quantize_money(expected.balance_after):.2f}":
        diffs.append(
            f"Master total_row_balance ({master_rec['total_row_balance']}) != "
            f"expected balance_after ({quantize_money(expected.balance_after):.2f})."
        )
    if (expected.html_proof_relative_path or None) != (master_rec["html_proof_relative_path"] or None):
        diffs.append(
            f"Master proof hyperlink mismatch: expected '{expected.html_proof_relative_path}', "
            f"found '{master_rec['html_proof_relative_path']}'."
        )

    # Compare every item in Master
    m_items = master_rec.get("items") or []
    if len(expected.items) != len(m_items):
        diffs.append(f"Master item count mismatch: expected {len(expected.items)}, found {len(m_items)}.")
    else:
        for ei, mi in zip(expected.items, m_items):
            if ei.item_id != mi["item_id"]:
                diffs.append(f"Master item_id mismatch: expected {ei.item_id}, found {mi['item_id']}.")
            if ei.description != mi["description"]:
                diffs.append(
                    f"Master item {ei.item_id} description mismatch: expected {ei.description!r}, found {mi['description']!r}."
                )
            if ei.category != mi["category"] or ei.subcategory != mi["subcategory"]:
                diffs.append(
                    f"Master item {ei.item_id} category mismatch: expected ({ei.category}/{ei.subcategory}), "
                    f"found ({mi['category']}/{mi['subcategory']})."
                )
            if f"{quantize_money(ei.final_price):.2f}" != mi["final_price"]:
                diffs.append(
                    f"Master item {ei.item_id} final_price mismatch: expected {quantize_money(ei.final_price):.2f}, "
                    f"found {mi['final_price']}."
                )
            exp_pre = f"{quantize_money(ei.pre_tax_price):.2f}" if ei.pre_tax_price is not None else None
            if exp_pre != mi["pre_tax_price"]:
                diffs.append(
                    f"Master item {ei.item_id} pre_tax_price mismatch: expected {exp_pre}, found {mi['pre_tax_price']}."
                )
            exp_tax = f"{quantize_money(ei.tax_amount):.2f}" if ei.tax_amount is not None else None
            if exp_tax != mi["tax_amount"]:
                diffs.append(
                    f"Master item {ei.item_id} tax_amount mismatch: expected {exp_tax}, found {mi['tax_amount']}."
                )
            if ei.running_balance is not None and f"{quantize_money(ei.running_balance):.2f}" != mi["running_balance"]:
                diffs.append(
                    f"Master item {ei.item_id} running_balance mismatch: "
                    f"expected {quantize_money(ei.running_balance):.2f}, found {mi['running_balance']}."
                )

    # Compare every obligation & settlement in Master
    m_obs = master_rec.get("obligations") or []
    if len(expected.obligations) != len(m_obs):
        diffs.append(f"Master obligations count mismatch: expected {len(expected.obligations)}, found {len(m_obs)}.")
    else:
        for eo, mo in zip(expected.obligations, m_obs):
            eo.refresh_status()
            if eo.obligation_id != mo["obligation_id"]:
                diffs.append(f"Master obligation_id mismatch: expected {eo.obligation_id}, found {mo['obligation_id']}.")
            if eo.status != mo["status"]:
                diffs.append(f"Master obligation {eo.obligation_id} status mismatch: expected {eo.status}, found {mo['status']}.")
            if f"{quantize_money(eo.original_amount):.2f}" != mo["original_amount"]:
                diffs.append(f"Master obligation {eo.obligation_id} original_amount mismatch.")
            if f"{quantize_money(eo.settled_amount):.2f}" != mo["settled_amount"]:
                diffs.append(
                    f"Master obligation {eo.obligation_id} settled_amount mismatch: "
                    f"expected {quantize_money(eo.settled_amount):.2f}, found {mo['settled_amount']}."
                )
            if f"{quantize_money(eo.remaining_amount):.2f}" != mo["remaining_amount"]:
                diffs.append(
                    f"Master obligation {eo.obligation_id} remaining_amount mismatch: "
                    f"expected {quantize_money(eo.remaining_amount):.2f}, found {mo['remaining_amount']}."
                )

    return diffs


def verify_transaction_integrity(
    paths: ProjectPaths,
    registry: AccountRegistry,
    tx_id: str,
    check_master: bool = True,
) -> Dict[str, Any]:
    """Complete read-only record-level verification anchored to canonical Excel (Audit Round 2 Section 7)."""
    errors: List[str] = []
    warnings: List[str] = []
    norm_id = normalize_tx_id(tx_id)
    all_txs = _find_all_committed_transactions(paths, registry)
    entries = all_txs.get(norm_id)

    if not entries:
        return {
            "ok": False,
            "tx_id": norm_id,
            "errors": [f"Transaction '{norm_id}' not found in any canonical Excel workbook."],
            "warnings": [],
        }

    accounts_by_id = {a.account_id: a for a in registry.list_accounts(include_closed=True)}

    # 1. Verify transfer pairing & global uniqueness of this tx_id across all canonical workbooks
    if len(entries) > 1:
        legs = [e["tx"] for e in entries]
        try:
            expected_master_tx = validate_and_consolidate_same_id_legs(
                norm_id, legs, accounts_by_id=accounts_by_id
            )
        except ValueError as exc:
            errors.append(str(exc))
            expected_master_tx = legs[0]
    else:
        only_tx = entries[0]["tx"]
        if only_tx.transaction_type in TRANSFER_TRANSACTION_TYPES:
            errors.append(
                f"Tx {norm_id} ({entries[0]['account'].display_name}) is a transfer type "
                f"'{only_tx.transaction_type}' but is MISSING its mandatory counterparty leg!"
            )
        expected_master_tx = only_tx

    checked_accounts: List[str] = []
    checked_years: set[int] = set()
    allowed_evidence_acc_ids = [e["account"].account_id for e in entries]
    allowed_evidence_dirs = [
        paths.account_evidence_dir(e["account"].relative_folder, e["year"]).resolve()
        for e in entries
    ]

    for entry in entries:
        tx: TransactionRecord = entry["tx"]
        acc: AccountRecord = entry["account"]
        year: int = entry["year"]
        wb_path: Path = entry["workbook_path"]
        jp: Optional[Path] = entry["json_path"]
        checked_accounts.append(acc.account_id)
        checked_years.add(year)

        if not wb_path.exists():
            errors.append(f"Canonical workbook missing for {acc.display_name}: {wb_path}")
            continue

        # 2. Formula syntax + LibreOffice Calc recalculation + semantic accounting checks
        formula_res = validate_workbook_formulas(wb_path)
        if not formula_res.ok:
            errors.append(f"Formula error in {wb_path.name} ({acc.display_name}): {formula_res.errors}")

        sem_res = verify_workbook_block_formula_semantics(wb_path, is_master=False)
        for sem_err in sem_res["by_tx_id"].get(tx.transaction_id, []):
            errors.append(f"[{acc.display_name}] {sem_err}")
        # Also detect continuity errors caused on subsequent transactions in the same sheet
        for sem_err in sem_res["errors"]:
            if "Balance continuity broken" in sem_err and sem_err not in errors:
                if f"Tx {tx.transaction_id} " in sem_err:
                    continue
                # Check if sheet continuity overall is broken
                errors.append(f"[{acc.display_name}] {sem_err}")

        # 3. Independent transaction math check (receipt totals, bank deduction, item math, running balances)
        math_rep = verify_transaction_math(tx)
        for m_err in math_rep.errors:
            errors.append(f"Tx {norm_id} ({acc.display_name}) math error: {m_err}")

        # 4. Complete record-level comparison against derived JSON sidecar (read-only!)
        json_tx: Optional[TransactionRecord] = None
        if jp is not None and jp.exists():
            try:
                json_tx = read_transaction_json(jp)
                json_diffs = _compare_canonical_vs_json_full(tx, json_tx)
                for d in json_diffs:
                    errors.append(f"Tx {norm_id} ({acc.display_name}) Excel vs JSON mismatch — {d}")
            except Exception as exc:
                errors.append(f"Tx {norm_id} ({acc.display_name}) corrupted JSON sidecar '{jp.name}': {exc}")
        else:
            warnings.append(
                f"Tx {norm_id} ({acc.display_name}) has no JSON sidecar (canonical Excel intact; "
                "non-financial evidence metadata cannot be cross-checked from JSON)."
            )

        # 5. Verify ALL Excel proof hyperlinks (total row AND every item row) & HTML proof ownership/hashes
        wb_open = __import__("openpyxl").load_workbook(wb_path, data_only=False)
        sheet_key = sanitize_sheet_title(tx.income_cycle)
        excel_links: List[str] = []
        if sheet_key in wb_open.sheetnames:
            ws = wb_open[sheet_key]
            from .excel_engine import find_transaction_blocks

            for blk in find_transaction_blocks(ws):
                if tx_ids_equivalent(blk["tx_id"], norm_id):
                    for rr in range(blk["header_row"] + 1, blk["end_row"] + 1):
                        b_v = str(ws.cell(rr, 2).value or "").strip()
                        if b_v == "META" or b_v.startswith("OB-") or b_v.startswith("↳"):
                            break
                        c10 = ws.cell(rr, 10)
                        if c10.hyperlink and c10.hyperlink.target:
                            excel_links.append(c10.hyperlink.target)

        html_rel = tx.html_proof_relative_path or (json_tx.html_proof_relative_path if json_tx else None)
        if html_rel:
            proof_path = paths.resolve_relative(html_rel)
            # Verify placement inside expected account Transaction Evidence directory
            resolved_proof = proof_path.resolve()
            if not any(resolved_proof.parent == d for d in allowed_evidence_dirs):
                errors.append(
                    f"Tx {norm_id} ({acc.display_name}) proof hyperlink points OUTSIDE authorized "
                    f"Transaction Evidence directory: '{html_rel}'."
                )

            expected_html_sha = json_tx.html_proof_sha256 if json_tx else None
            expected_hashes = (
                {ev.standardized_filename: ev.sha256 for ev in json_tx.evidence if ev.sha256}
                if json_tx
                else None
            )
            if json_tx is not None and not expected_html_sha:
                prov = json_tx.metadata_provenance or {}
                if prov.get("evidence_metadata_available") is not False:
                    errors.append(
                        f"Tx {norm_id} ({acc.display_name}) JSON is missing required evidence metadata "
                        "(evidence.html_proof_sha256 is empty/missing despite finalized HTML proof)."
                    )
                else:
                    warnings.append(
                        f"Tx {norm_id} ({acc.display_name}) HTML proof SHA-256 baseline metadata missing in JSON "
                        "(reconstructed from canonical Excel; hash baseline unavailable)."
                    )

            proof_res = verify_html_proof(
                proof_path,
                expected_source_hashes=expected_hashes or None,
                expected_html_sha256=expected_html_sha,
                expected_tx_id=norm_id,
                expected_account_ids=allowed_evidence_acc_ids,
            )
            if not proof_res["ok"]:
                errors.extend([f"HTML proof ({proof_path.name}): {e}" for e in proof_res["errors"]])

            if not excel_links:
                errors.append(f"Tx {norm_id} ({acc.display_name}) has HTML proof but Excel has no proof hyperlink.")
            else:
                for lnk in excel_links:
                    linked_target = (wb_path.parent / lnk).resolve()
                    if not linked_target.exists():
                        errors.append(
                            f"Broken Excel proof hyperlink in {wb_path.name} for Tx {norm_id}: {lnk}"
                        )
                    elif linked_target != resolved_proof:
                        errors.append(
                            f"Excel proof hyperlink mismatch in {wb_path.name} for Tx {norm_id}: "
                            f"hyperlink points to '{lnk}' instead of canonical '{html_rel}'."
                        )

    # 6. Complete Master Workbook Consolidation Verification (read-only!)
    if check_master:
        for year in sorted(checked_years):
            master_path = paths.master_workbook(year)
            if not master_path.exists():
                errors.append(f"Master workbook missing for year {year}: {master_path}")
                continue
            m_formula = validate_workbook_formulas(master_path)
            if not m_formula.ok:
                errors.append(f"Formula error in Master workbook {master_path.name}: {m_formula.errors}")

            m_sem = verify_workbook_block_formula_semantics(master_path, is_master=True)
            for m_err in m_sem["by_tx_id"].get(expected_master_tx.transaction_id, []):
                errors.append(f"[Master {year}] {m_err}")

            m_records, _ = parse_master_workbook(master_path, project_root=paths.root)
            matching_master = [r for r in m_records if tx_ids_equivalent(r["tx_id"], norm_id)]
            if not matching_master:
                errors.append(f"Tx {norm_id} is missing from Master workbook {master_path.name}.")
            elif len(matching_master) > 1:
                errors.append(
                    f"Tx {norm_id} appears {len(matching_master)} times in Master workbook {master_path.name} "
                    "(duplicate consolidation error)."
                )
            else:
                m_rec = matching_master[0]
                m_diffs = _compare_expected_vs_master_record(expected_master_tx, m_rec)
                for md in m_diffs:
                    errors.append(f"Tx {norm_id} Master {year} verification failed — {md}")

                # Verify Master hyperlink resolves to the exact canonical HTML proof
                if expected_master_tx.html_proof_relative_path:
                    if not m_rec["proof_hyperlink"]:
                        errors.append(f"Tx {norm_id} missing proof hyperlink in Master workbook {master_path.name}.")
                    else:
                        m_target = (master_path.parent / m_rec["proof_hyperlink"]).resolve()
                        exp_target = paths.resolve_relative(expected_master_tx.html_proof_relative_path).resolve()
                        if not m_target.exists():
                            errors.append(f"Broken Master proof hyperlink for Tx {norm_id}: {m_rec['proof_hyperlink']}")
                        elif m_target != exp_target:
                            errors.append(
                                f"Master proof hyperlink for Tx {norm_id} points to wrong proof "
                                f"('{m_rec['proof_hyperlink']}' != '{expected_master_tx.html_proof_relative_path}')."
                            )

    return {
        "ok": len(errors) == 0,
        "tx_id": norm_id,
        "accounts": checked_accounts,
        "errors": errors,
        "warnings": warnings,
    }


def list_pending_checkpoints(paths: ProjectPaths) -> List[Dict[str, Any]]:
    if not paths.temporary_dir.exists():
        return []
    pending: List[Dict[str, Any]] = []
    for cp in sorted(paths.temporary_dir.glob("checkpoint_*.json")):
        try:
            data = json.loads(cp.read_text(encoding="utf-8"))
            if data.get("stage") != "COMPLETED":
                data["_checkpoint_file_rel"] = paths.to_relative_posix(cp)
                pending.append(data)
        except Exception as exc:
            pending.append(
                {
                    "_checkpoint_file_rel": paths.to_relative_posix(cp),
                    "stage": "CORRUPTED",
                    "error": f"Unreadable checkpoint JSON: {exc}",
                }
            )
    return pending


def inspect_and_recover_interruption(
    paths: ProjectPaths,
    registry: AccountRegistry,
    auto_rollback_incomplete: bool = False,
    *,
    allow_forward_recovery: bool = True,
) -> Dict[str, Any]:
    """Execute Section 28 & Audit Round 2 Section 5/6/8 Interruption Recovery Protocol:

    1. Verify immediately preceding transaction N-1 FIRST.
    2. If N-1 fails verification, investigate earlier transactions to map the full
       corrupted sequence AND HALT (`halt_required=True`, `ok=False`).
    3. Handle standalone `sync_master` checkpoints safely via rollback.
    4. For transaction commits interrupted AFTER commitment or once irreversible raw
       evidence deletion has begun:
       - NEVER roll back financial records while leaving an orphaned HTML proof!
       - Prefer safe forward-recovery (reconciling approval consumption, Master sync,
         or resuming cleanup journal, verifying full integrity before removing temp).
       - If forward recovery is impossible, HALT and preserve every remaining record
         and recovery artifact!
    5. For pre-deletion incomplete commits, roll back atomically, verify restored state
       before deleting temp files, and retire the interrupted Transaction ID permanently!
    """
    with ExecutionLock(paths.temporary_dir, owner_script="recovery.py", wait_timeout=5.0):
        pending = list_pending_checkpoints(paths)
        if not pending:
            return {"ok": True, "interrupted_found": False, "halt_required": False, "reports": []}

        all_committed = _find_all_committed_transactions(paths, registry)
        committed_nums = sorted(
            (parse_canonical_tx_number(tid), tid)
            for tid in all_committed
            if parse_canonical_tx_number(tid) is not None
        )

        reports: List[Dict[str, Any]] = []
        overall_ok = True
        halt_required = False

        for cp in pending:
            op_type = str(cp.get("operation_type") or "transaction_commit")
            tx_id = str(cp.get("transaction_id") or "")
            stage = str(cp.get("stage") or "UNKNOWN")
            cp_file = paths.resolve_relative(cp["_checkpoint_file_rel"])

            # Standalone Master synchronization checkpoint recovery (Section 8)
            if op_type == "sync_master" or cp_file.name.startswith("checkpoint_sync_master_"):
                rec_action = (
                    f"Interrupted standalone Master synchronization at stage '{stage}'. "
                    "Safe to roll back partial JSON/Master/Registry changes atomically."
                )
                act_res = None
                if auto_rollback_incomplete:
                    act_res = rollback_from_checkpoint(paths, cp_file)
                    if not act_res["ok"]:
                        overall_ok = False
                        halt_required = True
                reports.append(
                    {
                        "operation_type": "sync_master",
                        "interrupted_tx_id": tx_id,
                        "stage": stage,
                        "checkpoint_file_rel": cp["_checkpoint_file_rel"],
                        "recommended_action": rec_action,
                        "action_result": act_res,
                    }
                )
                continue

            interrupted_num = parse_canonical_tx_number(tx_id)
            prior_checks: List[Dict[str, Any]] = []
            corrupted_prior: List[str] = []
            verified_anchor: Optional[str] = None

            if interrupted_num is not None:
                earlier = [tid for num, tid in committed_nums if num is not None and num < interrupted_num]
                for prev_tid in reversed(earlier):
                    res = verify_transaction_integrity(paths, registry, prev_tid, check_master=True)
                    prior_checks.append(res)
                    if res["ok"]:
                        verified_anchor = prev_tid
                        break
                    corrupted_prior.append(prev_tid)

            tx_check = (
                verify_transaction_integrity(paths, registry, tx_id, check_master=True)
                if tx_id
                else {"ok": False, "errors": ["Missing transaction_id in checkpoint."]}
            )
            raw_already_gone = _has_any_deleted_raw_evidence(paths, cp)
            deleted_raws = list(cp.get("deleted_raw_files") or [])
            approval_id = (cp.get("meta") or {}).get("commit_approval_id")

            recommended_action = ""
            action_result: Optional[Dict[str, Any]] = None

            if corrupted_prior:
                overall_ok = False
                halt_required = True
                recommended_action = (
                    f"HALT: Preceding transaction(s) {corrupted_prior} failed integrity verification "
                    f"(earliest healthy anchor below corruption: {verified_anchor or 'NONE'}). "
                    f"Resolve corruption in {corrupted_prior} before recovering interrupted Tx '{tx_id}'."
                )
            elif raw_already_gone or stage in ("DELETING_RAW", "CLEANING_TEMP", "APPROVAL_CONSUMED"):
                # Irreversible deletion phase or post-commit finalization -> FORWARD RECOVERY ONLY!
                recommended_action = (
                    f"Interrupted at post-commit/deletion stage '{stage}' (deleted raw files: {deleted_raws}). "
                    "Refusing rollback of financial records; safe forward-recovery required while preserving "
                    "finalized HTML proof unconditionally."
                )
                if allow_forward_recovery and auto_rollback_incomplete:
                    if approval_id and tx_check["ok"]:
                        mark_approval_consumed(paths, approval_id, committed_tx_id=tx_id)
                    if tx_check["ok"]:
                        session_dir_key = cp.get("session_dir_rel") or cp.get("session_dir")
                        if session_dir_key:
                            shutil.rmtree(_resolve_checkpoint_path(paths, session_dir_key), ignore_errors=True)
                        cp_file.unlink(missing_ok=True)
                        action_result = {
                            "ok": True,
                            "action": "forward_recovery_completed_preserving_finalized_evidence",
                            "tx_verified": True,
                            "approval_replay_blocked": bool(approval_id),
                        }
                    else:
                        # Forward recovery impossible -> HALT and preserve EVERY record & recovery artifact!
                        overall_ok = False
                        halt_required = True
                        recommended_action = (
                            f"HALT: Forward recovery impossible for Tx '{tx_id}' after raw evidence "
                            f"deletion began (errors: {tx_check.get('errors')}). Preserving all remaining "
                            "records, finalized HTML proof, snapshots, and checkpoint for manual inspection."
                        )
                        action_result = {
                            "ok": False,
                            "action": "halted_forward_recovery_impossible",
                            "recovery_files_retained": True,
                            "errors": tx_check.get("errors") or [],
                        }
                elif not tx_check["ok"]:
                    overall_ok = False
                    halt_required = True
            elif stage in ("SYNCHRONIZED", "EVIDENCE_APPROVED"):
                if tx_check["ok"]:
                    recommended_action = (
                        f"Transaction '{tx_id}' is already committed, synchronized, and verified. "
                        "Forward-recover by consuming approval (preventing replay) and cleaning temp without recommitting."
                    )
                    if allow_forward_recovery and auto_rollback_incomplete:
                        if approval_id:
                            mark_approval_consumed(paths, approval_id, committed_tx_id=tx_id)
                        session_dir_key = cp.get("session_dir_rel") or cp.get("session_dir")
                        if session_dir_key:
                            shutil.rmtree(_resolve_checkpoint_path(paths, session_dir_key), ignore_errors=True)
                        cp_file.unlink(missing_ok=True)
                        action_result = {
                            "ok": True,
                            "action": "forward_recovery_consumed_approval_and_cleaned_temp",
                            "tx_verified": True,
                        }
                else:
                    recommended_action = (
                        f"Transaction '{tx_id}' reached '{stage}' but failed verification: "
                        f"{tx_check.get('errors')}. Safe rollback required."
                    )
                    if auto_rollback_incomplete:
                        action_result = rollback_from_checkpoint(paths, cp_file)
                        if not action_result["ok"]:
                            overall_ok = False
                            halt_required = True
                        elif tx_id:
                            registry.mark_reservation_status(tx_id, "ROLLED_BACK_ID_RETIRED")
            elif stage in (
                "RENAMING",
                "RESERVED",
                "DISCOVERED",
                "STAGED",
                "HTML_GENERATED",
                "PRIMARY_COMMITTED",
                "COUNTERPARTY_COMMITTED",
                "CYCLE_PROVISIONED",
                "SETTLEMENTS_UPDATED",
                "JSON_WRITTEN",
            ):
                recommended_action = (
                    f"Interrupted at stage '{stage}'. Safe to roll back partial state atomically using "
                    f"temporary snapshots (retiring ID '{tx_id}' permanently without reuse)."
                )
                if auto_rollback_incomplete:
                    action_result = rollback_from_checkpoint(paths, cp_file)
                    if not action_result["ok"]:
                        overall_ok = False
                        halt_required = True
                    elif tx_id:
                        registry.mark_reservation_status(tx_id, "ROLLED_BACK_ID_RETIRED")
            else:
                recommended_action = f"Corrupted or unrecognized checkpoint stage '{stage}'; manual inspection required."
                overall_ok = False
                halt_required = True

            reports.append(
                {
                    "operation_type": op_type,
                    "interrupted_tx_id": tx_id,
                    "stage": stage,
                    "checkpoint_file_rel": cp["_checkpoint_file_rel"],
                    "verified_prior_anchor": verified_anchor,
                    "corrupted_prior_transactions": corrupted_prior,
                    "prior_verification_checks": prior_checks,
                    "interrupted_tx_integrity": tx_check,
                    "recommended_action": recommended_action,
                    "action_result": action_result,
                }
            )

        return {
            "ok": overall_ok,
            "interrupted_found": True,
            "halt_required": halt_required,
            "reports": reports,
        }
