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
import uuid
from datetime import date, datetime
from decimal import Decimal
from pathlib import Path
from typing import Any, Callable, Dict, List, Optional, Tuple

import openpyxl

from .approvals import mark_approval_consumed
from .constants import CLOSED_OBLIGATION_STATUSES, TRANSFER_TRANSACTION_TYPES, is_date_canonical
from .excel_engine import (
    _wb_has_content_or_formulas,
    collect_workbook_proof_hyperlinks,
    find_transaction_blocks,
    parse_canonical_workbook,
    parse_master_workbook,
    sanitize_sheet_title,
    tx_record_to_canonical_occurrence,
    verify_transaction_math,
    verify_workbook_block_formula_semantics,
)
from .fast_xlsx import load_fast_canonical_workbook
from .formula_eval import (
    FormulaValidationResult,
    WorkbookFormulaEvaluator,
    validate_workbook_formulas,
)
from .html_proof import extract_embedded_files, read_html_proof_manifest, sha256_file, verify_html_proof
from .json_records import (
    compare_excel_vs_json,
    deserialize_transaction,
    index_transaction_jsons_in_dir,
    read_transaction_json,
)
from .locking import ConcurrencyLockError, ExecutionLock
from .models import AccountRecord, ObligationRecord, TransactionRecord, strip_inflight_obligation_events
from .money import money_str, quantize_money
from .numbering import (
    is_retired_reservation_status,
    normalize_tx_id,
    parse_canonical_tx_number,
    tx_ids_equivalent,
)
from .paths import (
    ProjectPaths,
    _fsync_directory,
    atomic_copy_file,
    atomic_write_json,
    discover_account_workbooks,
    format_unreadable_wb_error,
    is_year_dir,
)
from .registry import AccountRegistry, CanonicalIntegrityError, LedgerSetupError
from .transfers import validate_and_consolidate_same_id_legs


class UnresolvedRecoveryStateError(RuntimeError):
    """Raised when a financial mutation is attempted while a prior interruption remains unresolved."""

    def __init__(self, message: str, recovery_state: Optional[Dict[str, Any]] = None):
        super().__init__(message)
        self.recovery_state: Dict[str, Any] = recovery_state or {}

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


_DERIVED_CACHE_FILENAME = ".canonical_index_cache.json"
_DERIVED_CACHE_VERSION = 3


def load_derived_index_cache(paths: ProjectPaths) -> Dict[str, Any]:
    """Load rebuildable, non-authoritative derived scan cache from `Scripts/Z-Temporary/`.

    Never relied upon by read-only integrity audits or recovery; silently ignored if missing/corrupt.
    """
    cache_path = paths.temporary_dir / _DERIVED_CACHE_FILENAME
    if not cache_path.exists():
        return {"version": _DERIVED_CACHE_VERSION, "workbooks": {}, "html_proofs": {}}
    try:
        data = json.loads(cache_path.read_text(encoding="utf-8"))
        if (
            isinstance(data, dict)
            and data.get("version") == _DERIVED_CACHE_VERSION
            and isinstance(data.get("workbooks"), dict)
            and isinstance(data.get("html_proofs"), dict)
        ):
            return data
    except Exception:
        pass
    return {"version": _DERIVED_CACHE_VERSION, "workbooks": {}, "html_proofs": {}}


def save_derived_index_cache(paths: ProjectPaths, cache: Dict[str, Any]) -> None:
    """Persist rebuildable derived index cache atomically (best-effort; never fatal if read-only)."""
    try:
        paths.temporary_dir.mkdir(parents=True, exist_ok=True)
        cache["version"] = _DERIVED_CACHE_VERSION
        atomic_write_json(paths.temporary_dir / _DERIVED_CACHE_FILENAME, cache)
    except OSError:
        pass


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
        self.planned_created_dirs: List[str] = []  # Newly created directories registered BEFORE mkdir!
        self.created_paths: List[str] = []  # Portable relative POSIX paths
        self.deleted_raw_files: List[str] = []  # Portable relative POSIX paths
        self.html_proof_rel_path: Optional[str] = None
        self.stage: str = "DISCOVERED"
        self.operation_type: str = "transaction_commit"
        self._meta: Dict[str, Any] = {}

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
            atomic_copy_file(abs_target, backup_path)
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

    def register_planned_created_dir(self, path: Path) -> None:
        """Register a planned newly created directory BEFORE creating it on disk."""
        rel = self.paths.to_relative_posix(path)
        if rel not in self.planned_created_dirs:
            self.planned_created_dirs.append(rel)
        self._write_checkpoint()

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
        if extra_meta:
            self._meta.update(extra_meta)
        data: Dict[str, Any] = {
            "operation_type": self.operation_type,
            "session_id": self.session_id,
            "transaction_id": self.tx_id,
            "account_id": self.account_id,
            "stage": self.stage,
            "updated_at": datetime.now().isoformat(timespec="seconds"),
            "session_dir_rel": self.paths.to_relative_posix(self.session_dir),
            "snapshots": self.manifest_files,
            "planned_created_paths": self.planned_created_paths,
            "planned_created_dirs": self.planned_created_dirs,
            "created_paths": self.created_paths,
            "html_proof_rel_path": self.html_proof_rel_path,
            "deleted_raw_files": self.deleted_raw_files,
        }
        if self._meta:
            data["meta"] = dict(self._meta)
        atomic_write_json(self.checkpoint_path, data)

    def rollback(
        self, on_restore_step: Optional[Callable[[str], None]] = None
    ) -> Dict[str, Any]:
        return rollback_from_checkpoint(
            self.paths, self.checkpoint_path, on_restore_step=on_restore_step
        )

    def cleanup(self) -> None:
        """Delete checkpoint FIRST, then temporary rollback copies, ONLY after verified completion.

        Unlinking the checkpoint before removing backup snapshots guarantees that an interruption
        or unlink failure never leaves an active pending checkpoint whose backups were already deleted.
        """
        try:
            self.checkpoint_path.unlink(missing_ok=True)
            _fsync_directory(self.checkpoint_path.parent)
        except OSError:
            return
        if self.session_dir.exists():
            shutil.rmtree(self.session_dir, ignore_errors=True)


def _resolve_checkpoint_path(paths: ProjectPaths, entry_rel_or_abs: str) -> Path:
    return paths.resolve_relative(entry_rel_or_abs)


def _has_any_deleted_raw_evidence(paths: ProjectPaths, data: Dict[str, Any]) -> bool:
    """Return True if irreversible raw evidence deletion has already started or removed any raw file,
    or if a matching cleanup journal is unreadable/corrupted (fail-closed to protect finalized HTML!).
    """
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
                # Fail-closed: unreadable cleanup journal could mean raw deletion already occurred!
                return True
    raw_meta_files = list((data.get("meta") or {}).get("raw_files_rel") or [])
    if raw_meta_files and stage in ("EVIDENCE_APPROVED", "DELETING_RAW", "CLEANING_TEMP"):
        for r_rel in raw_meta_files:
            if not _resolve_checkpoint_path(paths, r_rel).exists():
                return True
    return False


def _cleanup_checkpoint_dir_and_file(
    paths: ProjectPaths, cp_data: Dict[str, Any], cp_file: Path
) -> None:
    """Unlink checkpoint BEFORE deleting its backup snapshot directory so any unlink error
    leaves snapshots intact for retry recovery."""
    cp_file.unlink(missing_ok=True)
    _fsync_directory(cp_file.parent)
    session_dir_key = cp_data.get("session_dir_rel") or cp_data.get("session_dir")
    if session_dir_key:
        sdir = _resolve_checkpoint_path(paths, session_dir_key)
        if sdir.exists():
            shutil.rmtree(sdir, ignore_errors=True)


def _verify_post_rollback_state(
    paths: ProjectPaths,
    snapshots: List[Dict[str, Any]],
    all_created: List[str],
    existed_targets: set[Any],
    planned_created_dirs: List[str],
) -> List[str]:
    """Independently verify EVERY restored file's SHA-256 and EVERY removed artifact's absence."""
    errors: List[str] = []
    for entry in snapshots:
        t_key = entry.get("target_rel") or entry.get("target")
        try:
            target = _resolve_checkpoint_path(paths, t_key)
        except Exception as exc:
            errors.append(f"Post-rollback verification failed: unsafe path ({t_key}): {exc}")
            continue
        if entry.get("existed"):
            if not target.exists():
                errors.append(f"Post-rollback verification failed: restored file missing ({t_key})")
            else:
                exp_sha = entry.get("original_sha256")
                if exp_sha and sha256_file(target) != exp_sha:
                    errors.append(
                        f"Post-rollback verification failed: SHA-256 mismatch on restored file ({t_key})"
                    )
        elif target.exists():
            errors.append(
                f"Post-rollback verification failed: newly created file still exists ({t_key})"
            )
    for cp_rel in all_created:
        if cp_rel not in existed_targets:
            try:
                p_chk = _resolve_checkpoint_path(paths, cp_rel)
            except Exception as exc:
                errors.append(f"Post-rollback verification failed: unsafe created path ({cp_rel}): {exc}")
                continue
            if p_chk.exists():
                errors.append(
                    f"Post-rollback verification failed: created artifact still exists ({cp_rel})"
                )
    for dir_rel in planned_created_dirs:
        try:
            d_chk = _resolve_checkpoint_path(paths, dir_rel)
        except Exception as exc:
            errors.append(f"Post-rollback verification failed: unsafe dir path ({dir_rel}): {exc}")
            continue
        if d_chk.exists():
            errors.append(
                f"Post-rollback verification failed: created directory still exists ({dir_rel})"
            )
    return errors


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
    if _has_any_deleted_raw_evidence(paths, data):
        if html_rel:
            preserved_html.append(html_rel)
        msg = (
            "ROLLBACK REFUSED (POST-DELETION PHASE): One or more original raw evidence files "
            "have already been deleted. Refusing to roll back financial records while leaving "
            "an orphaned HTML proof; use safe forward-recovery instead."
        )
        data["rollback_refused_post_deletion"] = True
        data["rollback_attempted_at"] = datetime.now().isoformat(timespec="seconds")
        atomic_write_json(checkpoint_path, data)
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

    data["rollback_in_progress"] = True
    data["rollback_started_at"] = data.get("rollback_started_at") or datetime.now().isoformat(
        timespec="seconds"
    )
    atomic_write_json(checkpoint_path, data)

    def _record_interrupted() -> None:
        data["rollback_interrupted_at"] = datetime.now().isoformat(timespec="seconds")
        atomic_write_json(checkpoint_path, data)

    snapshots = list(data.get("snapshots") or [])
    for entry in reversed(snapshots):
        t_key = entry.get("target_rel") or entry.get("target")
        b_key = entry.get("backup_rel") or entry.get("backup")
        try:
            target = _resolve_checkpoint_path(paths, t_key)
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
                if exp_sha and target.exists() and sha256_file(target) == exp_sha:
                    # Target was never modified (e.g. an open/locked workbook that aborted pre-write): skip overwrite!
                    restored.append(paths.to_relative_posix(target))
                else:
                    atomic_copy_file(backup, target)
                    restored.append(paths.to_relative_posix(target))
            elif target.exists():
                target.unlink()
                removed.append(paths.to_relative_posix(target))
            if on_restore_step is not None:
                on_restore_step(f"AFTER_RESTORE:{t_key}")
        except InterruptedError:
            _record_interrupted()
            raise
        except Exception as exc:
            errors.append(f"Failed restoring {t_key}: {exc}")

    existed_targets = {
        (e.get("target_rel") or e.get("target")) for e in snapshots if e.get("existed")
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
            try:
                p = _resolve_checkpoint_path(paths, cp_rel)
                if on_restore_step is not None:
                    on_restore_step(f"BEFORE_REMOVE_CREATED:{cp_rel}")
                if p.exists():
                    p.unlink()
                    removed.append(cp_rel)
                if on_restore_step is not None:
                    on_restore_step(f"AFTER_REMOVE_CREATED:{cp_rel}")
            except InterruptedError:
                _record_interrupted()
                raise
            except Exception as exc:
                errors.append(f"Failed removing created file {cp_rel}: {exc}")

    planned_created_dirs = list(dict.fromkeys(list(data.get("planned_created_dirs") or [])))
    if not errors and planned_created_dirs:
        for dir_rel in sorted(planned_created_dirs, key=lambda s: len(Path(s).parts), reverse=True):
            try:
                d_path = _resolve_checkpoint_path(paths, dir_rel)
                if on_restore_step is not None:
                    on_restore_step(f"BEFORE_REMOVE_DIR:{dir_rel}")
                if d_path.exists():
                    d_path.rmdir()
                    removed.append(dir_rel)
                if on_restore_step is not None:
                    on_restore_step(f"AFTER_REMOVE_DIR:{dir_rel}")
            except InterruptedError:
                _record_interrupted()
                raise
            except Exception as exc:
                errors.append(f"Failed removing created directory {dir_rel}: {exc}")

    if not errors:
        errors.extend(
            _verify_post_rollback_state(
                paths, snapshots, all_created, existed_targets, planned_created_dirs
            )
        )

    if errors:
        data["rollback_failed"] = True
        data["rollback_errors"] = errors
        data["rollback_attempted_at"] = datetime.now().isoformat(timespec="seconds")
        atomic_write_json(checkpoint_path, data)
        return {
            "ok": False,
            "restored": restored,
            "removed": removed,
            "preserved_html": preserved_html,
            "errors": errors,
            "recovery_files_retained": True,
        }

    try:
        _cleanup_checkpoint_dir_and_file(paths, data, checkpoint_path)
    except OSError as exc:
        return {
            "ok": False,
            "restored": restored,
            "removed": removed,
            "preserved_html": preserved_html,
            "errors": [f"Restored state verified, but failed removing checkpoint {checkpoint_path.name}: {exc}"],
            "recovery_files_retained": True,
            "restored_state_verified": True,
        }

    return {
        "ok": True,
        "restored": restored,
        "removed": removed,
        "preserved_html": preserved_html,
        "errors": [],
        "recovery_files_retained": False,
        "restored_state_verified": True,
    }


def scan_canonical_workbooks(
    paths: ProjectPaths,
    registry: AccountRegistry,
    *,
    validate_semantics_for_year: Optional[int] = None,
    unchanged_scan: Optional[Dict[str, Any]] = None,
    verify_tx_id: Optional[str] = None,
    skip_libreoffice_shas: Optional[set[Tuple[Path, str]]] = None,
    use_derived_cache: bool = False,
    active_year: Optional[int] = None,
    ignore_missing_year_dirs: Optional[set[Path]] = None,
) -> Dict[str, Any]:
    """Single-pass read-only scan of ALL canonical account workbooks across all accounts and years.

    When `use_derived_cache=True` (used strictly for routine transaction processing, NEVER for
    read-only audits or recovery), unchanged historical workbooks from unaffected prior years
    that carry no open obligations reuse their SHA-256-verified derived summary without re-opening
    via OpenPyXL.
    """
    accounts = registry.list_accounts(include_closed=True)
    workbooks: List[Dict[str, Any]] = []
    wb_by_path: Dict[Path, Dict[str, Any]] = {}
    by_account: Dict[str, List[Dict[str, Any]]] = {}
    occurrences: List[Dict[str, Any]] = []
    occurrences_by_wb: Dict[Path, List[Dict[str, Any]]] = {}
    wb_shas: Dict[Path, str] = {}
    empty_wb_shas: Dict[Path, str] = {}
    latest_balances: Dict[Path, Dict[str, Any]] = {}
    wb_verified: Dict[Path, Dict[str, Any]] = {}
    found_wbs, missing_wb_errors = discover_account_workbooks(
        paths, accounts, ignore_missing_year_dirs=ignore_missing_year_dirs
    )
    unreadable_errors: List[str] = list(missing_wb_errors)
    formula_errors: List[str] = []

    unch_shas = (unchanged_scan or {}).get("wb_shas") or {}
    unch_empty = (unchanged_scan or {}).get("empty_wb_shas") or {}
    unch_by_path = (unchanged_scan or {}).get("wb_by_path") or {}
    unch_occs = (unchanged_scan or {}).get("occurrences_by_wb") or {}
    unch_lbs = (unchanged_scan or {}).get("latest_balances") or {}

    derived_cache: Optional[Dict[str, Any]] = load_derived_index_cache(paths) if use_derived_cache else None
    cache_dirty = False
    cache_hits = 0

    canonical_start_date: Optional[date] = None
    try:
        canonical_start_date = registry.get_canonical_start_date()
    except LedgerSetupError as exc:
        unreadable_errors.append(str(exc))

    for acc, year_num, y_dir, wb_path in found_wbs:
        ev_dir = y_dir / "Transaction Evidence"
        wb_rel = paths.to_relative_posix(wb_path)
        wb_key = wb_path.resolve()
        sem_res: Optional[Dict[str, Any]] = None
        cached_summary: Optional[Dict[str, Any]] = None
        try:
            wb_sha = sha256_file(wb_path)
        except Exception as exc:
            unreadable_errors.append(format_unreadable_wb_error(wb_rel, acc, y_dir.name, exc))
            continue

        reused_entry: Optional[Dict[str, Any]] = None
        if wb_key in unch_shas and wb_sha == unch_shas[wb_key]:
            if wb_key in unch_empty:
                reused_entry = unch_by_path.get(wb_key)
                empty_wb_shas[wb_key] = wb_sha
            else:
                cand = unch_by_path.get(wb_key)
                if cand is not None and (
                    verify_tx_id is None
                    or not any(normalize_tx_id(t.transaction_id) == verify_tx_id for t in cand["txs"])
                ):
                    reused_entry = cand

        # Optional rebuildable cache hit ONLY for unaffected historical years with no open obligations
        if (
            reused_entry is None
            and derived_cache is not None
            and verify_tx_id is None
            and validate_semantics_for_year != year_num
            and (active_year is None or year_num < active_year)
        ):
            c_rec = (derived_cache.get("workbooks") or {}).get(wb_rel)
            if (
                isinstance(c_rec, dict)
                and c_rec.get("sha256") == wb_sha
                and c_rec.get("formula_ok") is True
                and not c_rec.get("has_open_obligations", True)
            ):
                cached_summary = c_rec
                cache_hits += 1

        if reused_entry is not None:
            txs = reused_entry["txs"]
            formula_res = reused_entry["formula_res"]
            sem_res = reused_entry.get("sem_res")
            if wb_key in unch_lbs:
                latest_balances[wb_key] = unch_lbs[wb_key]
            wb_occs = unch_occs.get(wb_key, [])
        elif cached_summary is not None:
            txs = []
            formula_res = FormulaValidationResult(
                ok=True, formula_count=int(cached_summary.get("formula_count") or 0)
            )
            if cached_summary.get("is_empty"):
                empty_wb_shas[wb_key] = wb_sha
            lb_raw = cached_summary.get("latest_balances")
            if isinstance(lb_raw, dict):
                latest_balances[wb_key] = {
                    "sheets": list(lb_raw.get("sheets") or []),
                    "by_cycle": dict(lb_raw.get("by_cycle") or {}),
                    "by_sheet": {
                        sn: (quantize_money(pair[0], currency=acc.currency) if pair[0] is not None else None, int(pair[1]))
                        for sn, pair in (lb_raw.get("by_sheet") or {}).items()
                    },
                }
            wb_occs = list(cached_summary.get("occurrences") or [])
        else:
            try:
                wb = load_fast_canonical_workbook(wb_path, data_only=False)
                try:
                    has_content = _wb_has_content_or_formulas(wb)
                    if not has_content:
                        txs = []
                        formula_res = FormulaValidationResult(ok=True, formula_count=0)
                        empty_wb_shas[wb_key] = wb_sha
                        lb_info: Dict[str, Any] = {}
                    else:
                        ev = WorkbookFormulaEvaluator(wb)
                        formula_res = ev.evaluate_all()
                        preloaded = (wb, ev, formula_res)
                        lb_info = {}
                        txs, _ = parse_canonical_workbook(
                            wb_path,
                            acc,
                            project_root=paths.root,
                            canonical_start_date=canonical_start_date,
                            _preloaded=preloaded,
                            out_latest_balances=lb_info,
                        )
                        latest_balances[wb_key] = lb_info
                        if validate_semantics_for_year == year_num:
                            sem_res = verify_workbook_block_formula_semantics(
                                wb_path, is_master=False, _preloaded=preloaded
                            )
                        if verify_tx_id is not None and any(
                            normalize_tx_id(t.transaction_id) == verify_tx_id for t in txs
                        ):
                            skip_lo = bool(
                                skip_libreoffice_shas and (wb_key, wb_sha) in skip_libreoffice_shas
                            )
                            cycle_to_sheet = {
                                str(wb[sn]["B2"].value or "").strip(): sn
                                for sn in wb.sheetnames
                                if str(wb[sn]["B2"].value or "").strip()
                            }
                            wb_verified[wb_key] = {
                                "eval_res": formula_res,
                                "formula_res": validate_workbook_formulas(
                                    wb_path,
                                    use_libreoffice_if_available=not skip_lo,
                                    pre_evaluated=formula_res,
                                ),
                                "sem_res": sem_res
                                if sem_res is not None
                                else verify_workbook_block_formula_semantics(
                                    wb_path, is_master=False, _preloaded=preloaded
                                ),
                                "proof_links": collect_workbook_proof_hyperlinks(wb),
                                "cycle_to_sheet": cycle_to_sheet,
                                "txs": txs,
                            }
                finally:
                    wb.close()
            except Exception as exc:
                unreadable_errors.append(format_unreadable_wb_error(wb_rel, acc, y_dir.name, exc))
                continue
            wb_occs = [tx_record_to_canonical_occurrence(tx, acc, year_num, wb_rel) for tx in txs]

            if derived_cache is not None and formula_res.ok:
                has_open_ob = any(
                    ob.status not in CLOSED_OBLIGATION_STATUSES
                    for t in txs
                    for ob in t.obligations
                )
                ser_lb = None
                if lb_info:
                    ser_lb = {
                        "sheets": list(lb_info.get("sheets") or []),
                        "by_cycle": dict(lb_info.get("by_cycle") or {}),
                        "by_sheet": {
                            sn: [str(pair[0]) if pair[0] is not None else None, int(pair[1])]
                            for sn, pair in (lb_info.get("by_sheet") or {}).items()
                        },
                    }
                latest_tx_meta = None
                if txs:
                    lt = txs[-1]
                    latest_tx_meta = {
                        "transaction_id": lt.transaction_id,
                        "local_date": lt.local_date.isoformat(),
                        "local_time": lt.observed_time_iso(),
                        "time_precision": lt.time_precision,
                        "local_time_range_start": (
                            lt.local_time_range_start.strftime("%H:%M:%S")
                            if lt.local_time_range_start is not None
                            else None
                        ),
                        "local_time_range_end": (
                            lt.local_time_range_end.strftime("%H:%M:%S")
                            if lt.local_time_range_end is not None
                            else None
                        ),
                        "local_timezone": lt.local_timezone,
                        "utc_offset": lt.utc_offset,
                        "income_cycle": lt.income_cycle,
                        "balance_before": str(quantize_money(lt.balance_before, currency=acc.currency)),
                        "balance_after": str(quantize_money(lt.balance_after, currency=acc.currency)),
                    }
                derived_cache.setdefault("workbooks", {})[wb_rel] = {
                    "sha256": wb_sha,
                    "is_empty": not has_content,
                    "formula_ok": True,
                    "formula_count": formula_res.formula_count,
                    "has_open_obligations": has_open_ob,
                    "occurrences": wb_occs,
                    "latest_balances": ser_lb,
                    "latest_tx": latest_tx_meta,
                    "html_proof_refs": [
                        [t.transaction_id, t.html_proof_relative_path]
                        for t in txs
                        if t.html_proof_relative_path
                    ],
                }
                cache_dirty = True

        wb_shas[wb_key] = wb_sha
        if not formula_res.ok:
            formula_errors.append(
                f"Formula error(s) in canonical workbook '{wb_rel}' "
                f"({acc.account_id} {acc.display_name}): {formula_res.errors}"
            )
        entry = {
            "account": acc,
            "year": year_num,
            "workbook_path": wb_path,
            "workbook_rel": wb_rel,
            "evidence_dir": ev_dir,
            "txs": txs,
            "cached_summary": cached_summary,
            "formula_res": formula_res,
            "sem_res": sem_res,
            "wb_sha": wb_sha,
        }
        workbooks.append(entry)
        wb_by_path[wb_key] = entry
        by_account.setdefault(acc.account_id, []).append(entry)
        occurrences_by_wb[wb_key] = wb_occs
        occurrences.extend(wb_occs)

    if derived_cache is not None and cache_dirty:
        save_derived_index_cache(paths, derived_cache)

    return {
        "accounts": accounts,
        "workbooks": workbooks,
        "wb_by_path": wb_by_path,
        "by_account": by_account,
        "occurrences": occurrences,
        "occurrences_by_wb": occurrences_by_wb,
        "wb_shas": wb_shas,
        "empty_wb_shas": empty_wb_shas,
        "latest_balances": latest_balances,
        "wb_verified": wb_verified,
        "errors": unreadable_errors,
        "missing_workbooks": missing_wb_errors,
        "formula_errors": formula_errors,
        "cache_hits": cache_hits,
    }


def scan_all_committed_transactions_detailed(
    paths: ProjectPaths,
    registry: AccountRegistry,
    *,
    ignore_missing_year_dirs: Optional[set[Path]] = None,
) -> Tuple[Dict[str, List[Dict[str, Any]]], List[str]]:
    """Discover ALL committed transactions DIRECTLY from canonical account Excel workbooks (read-only),
    recording EVERY unreadable/corrupted canonical workbook instead of silently skipping it.
    """
    scan = scan_canonical_workbooks(
        paths, registry, ignore_missing_year_dirs=ignore_missing_year_dirs
    )
    found: Dict[str, List[Dict[str, Any]]] = {}
    scan_errors: List[str] = list(scan["errors"]) + list(scan["formula_errors"])
    for wb_entry in scan["workbooks"]:
        acc = wb_entry["account"]
        year_num = wb_entry["year"]
        wb_path = wb_entry["workbook_path"]
        txs = wb_entry["txs"]
        if not txs:
            continue
        json_idx = index_transaction_jsons_in_dir(wb_entry["evidence_dir"])
        for tx in txs:
            norm_id = normalize_tx_id(tx.transaction_id)
            found.setdefault(norm_id, []).append(
                {
                    "tx": tx,
                    "account": acc,
                    "year": year_num,
                    "json_path": json_idx.get(tx.transaction_id),
                    "workbook_path": wb_path,
                }
            )
    return found, scan_errors


def _find_all_committed_transactions(
    paths: ProjectPaths, registry: AccountRegistry
) -> Dict[str, List[Dict[str, Any]]]:
    """Discover ALL committed transactions DIRECTLY from canonical account Excel workbooks (read-only).

    Raises `CanonicalIntegrityError` if ANY canonical workbook cannot be read so an incomplete
    scan is never silently mistaken for a complete scan.
    """
    found, scan_errors = scan_all_committed_transactions_detailed(paths, registry)
    if scan_errors:
        raise CanonicalIntegrityError(
            f"Incomplete committed-transaction scan ({len(scan_errors)} workbook error(s)): "
            + "; ".join(scan_errors),
            errors=scan_errors,
        )
    return found


def _diff_single_obligation_vs_master(eo: ObligationRecord, mo: Dict[str, Any]) -> List[str]:
    ccy = eo.currency
    zero_s = money_str(Decimal("0"), currency=ccy)
    ob_checks: List[Tuple[str, Any, Any]] = [
        ("obligation_id", eo.obligation_id, mo["obligation_id"]),
        ("original_amount", money_str(eo.original_amount, currency=ccy), mo["original_amount"]),
        ("status", eo.status, mo["status"]),
        ("settled_amount", money_str(eo.settled_amount, currency=ccy), mo["settled_amount"]),
        ("forfeited_amount", money_str(eo.forfeited_amount, currency=ccy), mo.get("forfeited_amount", zero_s)),
        ("written_off_amount", money_str(eo.written_off_amount, currency=ccy), mo.get("written_off_amount", zero_s)),
        ("remaining_amount", money_str(eo.remaining_amount, currency=ccy), mo["remaining_amount"]),
    ]
    if "currency" in mo and mo["currency"]:
        ob_checks.append(("currency", eo.currency.upper(), str(mo["currency"]).upper()))
    if "due_date" in mo:
        ob_checks.append(("due_date", eo.due_date or None, mo.get("due_date") or None))
    if "due_date_history" in mo:
        exp_dh = [(d.effective_date, d.due_date) for d in eo.due_date_history]
        got_dh = [(d.get("effective_date"), d.get("due_date")) for d in (mo.get("due_date_history") or [])]
        ob_checks.append(("due_date_history", exp_dh, got_dh))
    if "settlements" in mo:
        m_setts = mo.get("settlements") or []
        if any("local_date" in s for s in m_setts):
            exp_s = [(s.settlement_tx_id, s.local_date, money_str(s.amount, currency=ccy)) for s in eo.settlements]
            got_s = [(s.get("settlement_tx_id"), s.get("local_date"), s.get("amount")) for s in m_setts]
        else:
            exp_s = [(s.settlement_tx_id, money_str(s.amount, currency=ccy)) for s in eo.settlements]
            got_s = [(s.get("settlement_tx_id"), s.get("amount")) for s in m_setts]
        ob_checks.append(("settlements", exp_s, got_s))
    if "adjustments" in mo:
        exp_adj = [(a.settlement_tx_id, a.event_type, a.local_date, money_str(a.amount, currency=ccy)) for a in eo.adjustments]
        got_adj = [(a.get("settlement_tx_id"), a.get("event_type"), a.get("local_date"), a.get("amount")) for a in (mo.get("adjustments") or [])]
        ob_checks.append(("adjustments", exp_adj, got_adj))
    return [
        f"Master obligation {eo.obligation_id} {label} mismatch: expected {exp_v!r}, found {got_v!r}."
        for label, exp_v, got_v in ob_checks
        if exp_v != got_v
    ]


def _compare_expected_vs_master_record(
    expected: TransactionRecord,
    master_rec: Dict[str, Any],
    *,
    exempt_obligation_ids: Optional[set[str]] = None,
    inflight_tx_id: Optional[str] = None,
) -> List[str]:
    """Compare expected canonical consolidation against actual Master workbook block record."""
    diffs: List[str] = []
    ccy = expected.currency
    exp_bal_after = money_str(expected.balance_after, currency=ccy)
    header_checks = [
        ("income_cycle", expected.income_cycle.strip(), (master_rec.get("income_cycle") or master_rec["sheet_name"]).strip()),
        ("account_display", expected.account_display_name, master_rec["account_display_name"]),
        ("currency", expected.currency.upper(), (master_rec["currency"] or "").upper()),
        ("flow_direction", expected.flow_direction, master_rec["flow_direction"]),
        ("date", expected.local_date.isoformat(), master_rec["local_date"]),
        ("country", expected.country, master_rec["country"]),
        ("verified_total", money_str(expected.verified_total, currency=ccy), master_rec["verified_total"]),
        ("balance_before", money_str(expected.balance_before, currency=ccy), master_rec["balance_before"]),
        ("balance_after", exp_bal_after, master_rec["balance_after"]),
        ("total_row_balance", exp_bal_after, master_rec["total_row_balance"]),
        ("proof hyperlink", expected.html_proof_relative_path or None, master_rec["html_proof_relative_path"] or None),
    ]
    for label, exp_v, got_v in header_checks:
        if exp_v != got_v:
            diffs.append(f"Master {label} mismatch: expected {exp_v!r}, found {got_v!r}.")
    master_tp = str(master_rec.get("time_precision") or "exact")
    if expected.time_precision != master_tp:
        diffs.append(
            f"Master time_precision mismatch: expected '{expected.time_precision}', found '{master_tp}'."
        )
    elif expected.time_precision == "exact" and expected.local_time is not None:
        if expected.local_time.strftime("%H:%M") != (master_rec["local_time"] or "")[:5]:
            diffs.append(
                f"Master time mismatch: expected '{expected.local_time.strftime('%H:%M:%S')}', found '{master_rec['local_time']}'."
            )
    elif expected.time_precision == "time_range":
        exp_s = expected.local_time_range_start.strftime("%H:%M:%S") if expected.local_time_range_start else None
        exp_e = expected.local_time_range_end.strftime("%H:%M:%S") if expected.local_time_range_end else None
        if exp_s != master_rec.get("local_time_range_start") or exp_e != master_rec.get("local_time_range_end"):
            diffs.append(
                f"Master time range mismatch: expected {exp_s}-{exp_e}, "
                f"found {master_rec.get('local_time_range_start')}-{master_rec.get('local_time_range_end')}."
            )
    if (expected.primary_category, expected.primary_subcategory) != (
        master_rec["primary_category"],
        master_rec["primary_subcategory"],
    ):
        diffs.append(
            f"Master category mismatch: expected ({expected.primary_category}/{expected.primary_subcategory}), "
            f"found ({master_rec['primary_category']}/{master_rec['primary_subcategory']})."
        )

    m_items = master_rec.get("items") or []
    if len(expected.items) != len(m_items):
        diffs.append(f"Master item count mismatch: expected {len(expected.items)}, found {len(m_items)}.")
    else:
        for ei, mi in zip(expected.items, m_items):
            item_checks = [
                ("item_id", ei.item_id, mi["item_id"]),
                ("description", ei.description, mi["description"]),
                ("category", (ei.category, ei.subcategory), (mi["category"], mi["subcategory"])),
                ("final_price", money_str(ei.final_price, currency=ccy), mi["final_price"]),
                ("pre_tax_price", money_str(ei.pre_tax_price, currency=ccy) if ei.pre_tax_price is not None else None, mi["pre_tax_price"]),
                ("tax_amount", money_str(ei.tax_amount, currency=ccy) if ei.tax_amount is not None else None, mi["tax_amount"]),
            ]
            if ei.running_balance is not None:
                item_checks.append(("running_balance", money_str(ei.running_balance, currency=ccy), mi["running_balance"]))
            for label, exp_v, got_v in item_checks:
                if exp_v != got_v:
                    diffs.append(f"Master item {ei.item_id} {label} mismatch: expected {exp_v!r}, found {got_v!r}.")

    m_obs = master_rec.get("obligations") or []
    if len(expected.obligations) != len(m_obs):
        diffs.append(f"Master obligations count mismatch: expected {len(expected.obligations)}, found {len(m_obs)}.")
    else:
        for eo, mo in zip(expected.obligations, m_obs):
            eo.refresh_status()
            ob_diffs = _diff_single_obligation_vs_master(eo, mo)
            if ob_diffs and inflight_tx_id and exempt_obligation_ids and eo.obligation_id in exempt_obligation_ids:
                stripped_eo = strip_inflight_obligation_events(eo, inflight_tx_id)
                if not _diff_single_obligation_vs_master(stripped_eo, mo):
                    ob_diffs = []
            diffs.extend(ob_diffs)

    return diffs


def _verify_single_account_wb(
    wb_path: Path,
    account: Optional[AccountRecord] = None,
    project_root: Optional[Path] = None,
    *,
    parse_txs: bool = False,
    canonical_start_date: Optional[date] = None,
    skip_libreoffice_shas: Optional[set[Tuple[Path, str]]] = None,
    _open_wb: Optional[Any] = None,
) -> Dict[str, Any]:
    """Open an account workbook ONCE to run formula evaluation, LibreOffice check,
    semantic validation, hyperlink extraction, and optional canonical parsing.
    """
    skip_lo = bool(
        skip_libreoffice_shas
        and (wb_path.resolve(), sha256_file(wb_path)) in skip_libreoffice_shas
    )
    wb = _open_wb if _open_wb is not None else load_fast_canonical_workbook(wb_path, data_only=False)
    try:
        ev = WorkbookFormulaEvaluator(wb)
        eval_res = ev.evaluate_all()
        preloaded = (wb, ev, eval_res)
        formula_res = validate_workbook_formulas(
            wb_path,
            use_libreoffice_if_available=not skip_lo,
            pre_evaluated=eval_res,
        )
        sem_res = verify_workbook_block_formula_semantics(
            wb_path, is_master=False, _preloaded=preloaded
        )
        proof_links = collect_workbook_proof_hyperlinks(wb)
        cycle_to_sheet = {
            str(wb[sn]["B2"].value or "").strip(): sn
            for sn in wb.sheetnames
            if str(wb[sn]["B2"].value or "").strip()
        }
        opening_closing: Tuple[Optional[Decimal], Optional[Decimal]] = (None, None)
        first_open: Optional[Decimal] = None
        last_close: Optional[Decimal] = None
        acc_ccy = account.currency if account is not None else None
        for sn in wb.sheetnames:
            ws = wb[sn]
            h4_v = ev.get_cell_value(sn, "H4")
            if first_open is None and h4_v is not None:
                first_open = quantize_money(h4_v, currency=acc_ccy)
            blks = find_transaction_blocks(ws)
            if blks:
                v_last = ev.get_cell_value(sn, f"H{blks[-1]['bal_after_row']}")
                if v_last is not None:
                    last_close = quantize_money(v_last, currency=acc_ccy)
            elif h4_v is not None:
                last_close = quantize_money(h4_v, currency=acc_ccy)
        opening_closing = (first_open, last_close)
        txs: List[TransactionRecord] = []
        if parse_txs and account is not None:
            txs, _ = parse_canonical_workbook(
                wb_path,
                account,
                project_root=project_root,
                canonical_start_date=canonical_start_date,
                _preloaded=preloaded,
            )
    finally:
        if _open_wb is None:
            wb.close()
    return {
        "eval_res": eval_res,
        "formula_res": formula_res,
        "sem_res": sem_res,
        "proof_links": proof_links,
        "cycle_to_sheet": cycle_to_sheet,
        "opening_balance": opening_closing[0],
        "closing_balance": opening_closing[1],
        "txs": txs,
    }


def _verify_single_master_wb(
    master_path: Path,
    project_root: Path,
    *,
    skip_libreoffice_shas: Optional[set[Tuple[Path, str]]] = None,
) -> Dict[str, Any]:
    """Open a Master workbook ONCE for formula validation, semantic checks, and full parsing."""
    skip_lo = bool(
        skip_libreoffice_shas
        and (master_path.resolve(), sha256_file(master_path)) in skip_libreoffice_shas
    )
    wb = load_fast_canonical_workbook(master_path, data_only=False)
    try:
        ev = WorkbookFormulaEvaluator(wb)
        eval_res = ev.evaluate_all()
        preloaded = (wb, ev, eval_res)
        m_formula = validate_workbook_formulas(
            master_path,
            use_libreoffice_if_available=not skip_lo,
            pre_evaluated=eval_res,
        )
        m_sem = verify_workbook_block_formula_semantics(
            master_path, is_master=True, _preloaded=preloaded
        )
        m_records, _ = parse_master_workbook(
            master_path, project_root=project_root, _preloaded=preloaded
        )
    finally:
        wb.close()
    by_norm_id: Dict[str, List[Dict[str, Any]]] = {}
    for rec in m_records:
        by_norm_id.setdefault(normalize_tx_id(rec["tx_id"]), []).append(rec)
    return {
        "formula_res": m_formula,
        "sem_res": m_sem,
        "by_norm_id": by_norm_id,
    }


def verify_transaction_integrity(
    paths: ProjectPaths,
    registry: AccountRegistry,
    tx_id: str,
    check_master: bool = True,
    *,
    _preloaded_context: Optional[Dict[str, Any]] = None,
    _skip_libreoffice_shas: Optional[set[Tuple[Path, str]]] = None,
    _unchanged_scan: Optional[Dict[str, Any]] = None,
    _ignore_missing_year_dirs: Optional[set[Path]] = None,
    _inflight_settlement_ob_ids: Optional[set[str]] = None,
    _inflight_settlement_tx_id: Optional[str] = None,
) -> Dict[str, Any]:
    """Complete read-only record-level verification anchored to canonical Excel (Audit Round 2 Section 7)."""
    errors: List[str] = []
    warnings: List[str] = []
    norm_id = normalize_tx_id(tx_id)
    if _preloaded_context is not None:
        all_txs = _preloaded_context["all_txs"]
        scan_errors = _preloaded_context["scan_errors"]
        accounts_by_id = _preloaded_context["accounts_by_id"]
        wb_verified_map = _preloaded_context["wb_verified"]
        master_verified_map = _preloaded_context["master_verified"]
        ledger_compat = _preloaded_context.get("ledger_compatibility") or registry.check_ledger_compatibility()
    else:
        ledger_compat = registry.check_ledger_compatibility()
        scan = scan_canonical_workbooks(
            paths,
            registry,
            unchanged_scan=_unchanged_scan,
            verify_tx_id=norm_id,
            skip_libreoffice_shas=_skip_libreoffice_shas,
            ignore_missing_year_dirs=_ignore_missing_year_dirs,
        )
        accounts_by_id = {a.account_id: a for a in scan["accounts"]}
        scan_errors = list(scan["errors"]) + list(scan["formula_errors"])
        wb_verified_map = scan["wb_verified"]
        all_txs: Dict[str, List[Dict[str, Any]]] = {}
        for wb_entry in scan["workbooks"]:
            matching = [t for t in wb_entry["txs"] if normalize_tx_id(t.transaction_id) == norm_id]
            if not matching:
                continue
            json_idx = index_transaction_jsons_in_dir(wb_entry["evidence_dir"])
            for tx in matching:
                all_txs.setdefault(norm_id, []).append(
                    {
                        "tx": tx,
                        "account": wb_entry["account"],
                        "year": wb_entry["year"],
                        "json_path": json_idx.get(tx.transaction_id),
                        "workbook_path": wb_entry["workbook_path"],
                    }
                )
        master_verified_map = {}

    if not ledger_compat["ok"]:
        for c_err in ledger_compat["errors"]:
            if c_err not in errors:
                errors.append(f"Ledger compatibility error: {c_err}")
    cutoff_date: Optional[date] = (
        date.fromisoformat(ledger_compat["canonical_start_date"])
        if ledger_compat.get("canonical_start_date")
        else None
    )

    if scan_errors:
        errors.extend([f"Incomplete canonical scan: {e}" for e in scan_errors])
    entries = all_txs.get(norm_id)

    if not entries:
        not_found_msg = (
            f"Transaction '{norm_id}' could not be verified because canonical workbook scan was incomplete."
            if scan_errors
            else f"Transaction '{norm_id}' not found in any canonical Excel workbook."
        )
        return {
            "ok": False,
            "tx_id": norm_id,
            "errors": errors + [not_found_msg],
            "warnings": [],
        }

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
        if only_tx.event_leg_count is not None:
            errors.append(
                f"Tx {norm_id} ({entries[0]['account'].display_name}) declares multi-leg "
                f"event_leg_count={only_tx.event_leg_count} ({only_tx.event_account_ids}) "
                "but only 1 posting was found in canonical workbooks!"
            )
        elif only_tx.transaction_type in TRANSFER_TRANSACTION_TYPES:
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

        # 2. Formula syntax + LibreOffice Calc recalculation + semantic checks + hyperlinks (single open!)
        wb_key = wb_path.resolve()
        wb_info = wb_verified_map.get(wb_key)
        if wb_info is None:
            wb_info = _verify_single_account_wb(
                wb_path, skip_libreoffice_shas=_skip_libreoffice_shas
            )
            wb_verified_map[wb_key] = wb_info

        formula_res = wb_info["formula_res"]
        if not formula_res.ok:
            errors.append(f"Formula error in {wb_path.name} ({acc.display_name}): {formula_res.errors}")

        sem_res = wb_info["sem_res"]
        for sem_err in sem_res["by_tx_id"].get(tx.transaction_id, []):
            errors.append(f"[{acc.display_name}] {sem_err}")
        for sem_err in sem_res["errors"]:
            if "Balance continuity broken" in sem_err and sem_err not in errors:
                if f"Tx {tx.transaction_id} " in sem_err:
                    continue
                errors.append(f"[{acc.display_name}] {sem_err}")

        # 3. Independent transaction math check & authoritative per-ledger cutoff check
        math_rep = verify_transaction_math(tx)
        for m_err in math_rep.errors:
            errors.append(f"Tx {norm_id} ({acc.display_name}) math error: {m_err}")

        if cutoff_date is not None:
            tx_num = parse_canonical_tx_number(tx.transaction_id)
            if tx_num is not None and not is_date_canonical(tx.local_date, cutoff_date):
                errors.append(
                    f"Tx {norm_id} ({acc.display_name}) carries canonical numeric ID on historical local date "
                    f"{tx.local_date.isoformat()} (< {cutoff_date.isoformat()})."
                )
            elif tx.is_canonical is False and tx_num is not None:
                errors.append(
                    f"Tx {norm_id} ({acc.display_name}) is marked historical (non-canonical) but carries a numeric canonical ID."
                )
            elif tx.is_canonical is False and is_date_canonical(tx.local_date, cutoff_date):
                errors.append(
                    f"Tx {norm_id} ({acc.display_name}) is marked historical (non-canonical) on local date "
                    f"{tx.local_date.isoformat()} (>= {cutoff_date.isoformat()})."
                )

        # 4. Complete record-level comparison against derived JSON sidecar (read-only!)
        json_tx: Optional[TransactionRecord] = None
        if jp is not None and jp.exists():
            try:
                json_tx = read_transaction_json(jp)
                for d in compare_excel_vs_json(
                    tx,
                    json_tx,
                    full=True,
                    exempt_obligation_ids=_inflight_settlement_ob_ids,
                    inflight_tx_id=_inflight_settlement_tx_id,
                ):
                    errors.append(f"Tx {norm_id} ({acc.display_name}) Excel vs JSON mismatch — {d}")
            except Exception as exc:
                errors.append(f"Tx {norm_id} ({acc.display_name}) corrupted JSON sidecar '{jp.name}': {exc}")
        else:
            warnings.append(
                f"Tx {norm_id} ({acc.display_name}) has no JSON sidecar (canonical Excel intact; "
                "non-financial evidence metadata cannot be cross-checked from JSON)."
            )

        # 5. Verify ALL Excel proof hyperlinks (total row AND every item row) & HTML proof ownership/hashes
        sheet_key = (
            (wb_info.get("cycle_to_sheet") or {}).get(tx.income_cycle.strip())
            or sanitize_sheet_title(tx.income_cycle)
        )
        excel_links = wb_info["proof_links"].get((sheet_key, norm_id), [])

        html_rel = tx.html_proof_relative_path or (json_tx.html_proof_relative_path if json_tx else None)
        if not html_rel and (
            tx.evidence
            or (json_tx is not None and (json_tx.evidence or json_tx.html_proof_sha256))
        ):
            errors.append(
                f"Tx {norm_id} ({acc.display_name}) records evidence but is missing its finalized HTML proof path/hyperlink."
            )
        if html_rel:
            try:
                proof_path = paths.resolve_relative(html_rel)
            except ValueError as exc:
                errors.append(f"Tx {norm_id} ({acc.display_name}) invalid HTML proof path '{html_rel}': {exc}")
                continue
            resolved_proof = proof_path.resolve()
            if not any(resolved_proof.parent == d for d in allowed_evidence_dirs):
                errors.append(
                    f"Tx {norm_id} ({acc.display_name}) proof hyperlink points OUTSIDE authorized "
                    f"Transaction Evidence directory: '{html_rel}'."
                )

            json_html_sha = json_tx.html_proof_sha256 if json_tx else None
            excel_html_sha = tx.html_proof_sha256
            if json_html_sha and excel_html_sha and json_html_sha != excel_html_sha:
                errors.append(
                    f"Tx {norm_id} ({acc.display_name}) HTML proof SHA-256 mismatch between canonical Excel META "
                    f"({excel_html_sha[:12]}...) and JSON sidecar ({json_html_sha[:12]}...)."
                )
            expected_html_sha = excel_html_sha or json_html_sha
            expected_hashes = (
                {ev.standardized_filename: ev.sha256 for ev in json_tx.evidence if ev.sha256}
                if json_tx
                else None
            )
            if json_tx is not None and not json_html_sha:
                prov = json_tx.metadata_provenance or {}
                if prov.get("evidence_metadata_available") is not False:
                    errors.append(
                        f"Tx {norm_id} ({acc.display_name}) JSON is missing required evidence metadata "
                        "(evidence.html_proof_sha256 is empty/missing despite finalized HTML proof)."
                    )
                elif not excel_html_sha:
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

    # 6. Complete Master Workbook Consolidation Verification (read-only, single open!)
    if check_master:
        for year in sorted(checked_years):
            master_path = paths.master_workbook(year)
            if not master_path.exists():
                errors.append(f"Master workbook missing for year {year}: {master_path}")
                continue
            m_info = master_verified_map.get(year)
            if m_info is None:
                try:
                    m_info = _verify_single_master_wb(
                        master_path, paths.root, skip_libreoffice_shas=_skip_libreoffice_shas
                    )
                except Exception as exc:
                    m_info = {
                        "load_error": (
                            f"Unreadable/corrupted Master workbook '{paths.to_relative_posix(master_path)}' "
                            f"(year {year}): {type(exc).__name__}: {exc}"
                        )
                    }
                master_verified_map[year] = m_info
            if m_info.get("load_error"):
                errors.append(m_info["load_error"])
                continue

            m_formula = m_info["formula_res"]
            if not m_formula.ok:
                errors.append(f"Formula error in Master workbook {master_path.name}: {m_formula.errors}")

            m_sem = m_info["sem_res"]
            for m_err in m_sem["by_tx_id"].get(expected_master_tx.transaction_id, []):
                errors.append(f"[Master {year}] {m_err}")

            matching_master = m_info["by_norm_id"].get(norm_id, [])
            if not matching_master:
                errors.append(f"Tx {norm_id} is missing from Master workbook {master_path.name}.")
            elif len(matching_master) > 1:
                errors.append(
                    f"Tx {norm_id} appears {len(matching_master)} times in Master workbook {master_path.name} "
                    "(duplicate consolidation error)."
                )
            else:
                m_rec = matching_master[0]
                for md in _compare_expected_vs_master_record(
                    expected_master_tx,
                    m_rec,
                    exempt_obligation_ids=_inflight_settlement_ob_ids,
                    inflight_tx_id=_inflight_settlement_tx_id,
                ):
                    errors.append(f"Tx {norm_id} Master {year} verification failed — {md}")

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


def verify_all_canonical_records(paths: ProjectPaths, registry: AccountRegistry) -> Dict[str, Any]:
    """Single-pass read-only complete reconciliation of ALL canonical account workbooks,
    reservations (active + archived), Master workbooks, JSON sidecars, HTML proofs,
    Transaction Evidence directories, cross-year balance continuity, and finalized bank statements.
    """
    from .bank_statements import verify_finalized_bank_statements
    from .html_proof import extract_embedded_files

    base_compat = registry.check_ledger_compatibility()
    canonical_start_date: Optional[date] = (
        date.fromisoformat(base_compat["canonical_start_date"])
        if base_compat.get("canonical_start_date")
        else None
    )
    try:
        accounts = registry.list_accounts(include_closed=True)
    except Exception as exc:
        err_list = list(base_compat["errors"]) or [str(exc)]
        return {
            "ok": False,
            "transactions_verified": 0,
            "ledger_compatibility": base_compat,
            "workbook_errors": err_list,
            "reservation_errors": [],
            "extra_master_transactions": [],
            "evidence_errors": [],
            "cross_year_errors": [],
            "global_duplicate_id_conflicts": [],
            "results": [],
            "bank_statements_verification": {"ok": True, "errors": []},
        }
    accounts_by_id = {a.account_id: a for a in accounts}
    all_txs: Dict[str, List[Dict[str, Any]]] = {}
    ordered_unique_ids: List[str] = []
    seen_ids: set[str] = set()
    canonical_occurrences: List[Dict[str, Any]] = []
    found_wbs, missing_wb_errors = discover_account_workbooks(paths, accounts)
    workbook_errors: List[str] = list(missing_wb_errors)
    scan_errors: List[str] = list(missing_wb_errors)
    wb_verified: Dict[Path, Dict[str, Any]] = {}
    years_needed: set[int] = set()
    expected_ids_by_year: Dict[int, set[str]] = {}
    account_year_balances: Dict[str, List[Tuple[int, Optional[Decimal], Optional[Decimal], str]]] = {}
    expected_json_paths: set[Path] = set()
    expected_html_paths: set[Path] = set()
    all_ok = len(missing_wb_errors) == 0

    for acc, year_num, y_dir, wb_path in found_wbs:
        wb_rel = paths.to_relative_posix(wb_path)
        ev_dir = y_dir / "Transaction Evidence"
        wb_loaded = None
        try:
            wb_loaded = load_fast_canonical_workbook(wb_path, data_only=False)
            has_content = _wb_has_content_or_formulas(wb_loaded)
            if not has_content:
                # Still inspect H4 opening balance on empty sheets for cross-year continuity
                ev_e = WorkbookFormulaEvaluator(wb_loaded)
                open_b: Optional[Decimal] = None
                close_b: Optional[Decimal] = None
                prev_sn_empty: Optional[str] = None
                for sn in wb_loaded.sheetnames:
                    h4_v = ev_e.get_cell_value(sn, "H4")
                    cur_b = quantize_money(h4_v) if h4_v is not None else None
                    if open_b is None and cur_b is not None:
                        open_b = cur_b
                    if close_b is not None and cur_b is not None and cur_b != close_b:
                        workbook_errors.append(
                            f"[{acc.display_name}] Balance continuity broken across sheets in {wb_path.name}: "
                            f"sheet '{prev_sn_empty}' closed at {close_b:.2f}, but sheet '{sn}' opens at {cur_b:.2f}."
                        )
                        all_ok = False
                    if cur_b is not None:
                        close_b = cur_b
                        prev_sn_empty = sn
                account_year_balances.setdefault(acc.account_id, []).append(
                    (year_num, open_b, close_b, acc.display_name)
                )
                continue

            wb_info = _verify_single_account_wb(
                wb_path,
                account=acc,
                project_root=paths.root,
                parse_txs=True,
                canonical_start_date=canonical_start_date,
                _open_wb=wb_loaded,
            )
        except Exception as exc:
            err_msg = format_unreadable_wb_error(wb_rel, acc, y_dir.name, exc)
            workbook_errors.append(err_msg)
            scan_errors.append(err_msg)
            all_ok = False
            continue
        finally:
            if wb_loaded is not None:
                wb_loaded.close()

        wb_verified[wb_path.resolve()] = wb_info
        account_year_balances.setdefault(acc.account_id, []).append(
            (year_num, wb_info.get("opening_balance"), wb_info.get("closing_balance"), acc.display_name)
        )
        if not wb_info["eval_res"].ok:
            f_err = (
                f"Formula error(s) in canonical workbook '{wb_rel}' "
                f"({acc.account_id} {acc.display_name}): {wb_info['eval_res'].errors}"
            )
            workbook_errors.append(f_err)
            scan_errors.append(f_err)
            all_ok = False
        elif not wb_info["formula_res"].ok:
            workbook_errors.append(
                f"Formula error(s) in canonical workbook '{wb_rel}' "
                f"({acc.account_id} {acc.display_name}): {wb_info['formula_res'].errors}"
            )
            all_ok = False
        for sem_err in wb_info["sem_res"]["errors"]:
            if "Balance continuity broken across sheets" in sem_err:
                workbook_errors.append(f"[{acc.display_name}] {sem_err}")
                all_ok = False

        txs = wb_info["txs"]
        if not txs:
            continue

        # Detect duplicate JSON sidecars for the same tx_id in this evidence directory
        json_idx: Dict[str, Path] = {}
        if ev_dir.exists():
            by_tid_jsons: Dict[str, List[Path]] = {}
            for jp in sorted(ev_dir.glob("*.json")):
                if jp.name.startswith(".") or "_Transaction" not in jp.name:
                    continue
                tid_tok = jp.name.split("_Transaction", 1)[1][:-5]
                if tid_tok and jp.name.startswith(f"{tid_tok}_"):
                    by_tid_jsons.setdefault(normalize_tx_id(tid_tok), []).append(jp)
                    json_idx.setdefault(tid_tok, jp)
            for tid_k, jp_list in by_tid_jsons.items():
                if len(jp_list) > 1:
                    workbook_errors.append(
                        f"Duplicate JSON sidecars for Tx '{tid_k}' in '{paths.to_relative_posix(ev_dir)}': "
                        f"{[p.name for p in jp_list]}."
                    )
                    all_ok = False

        for tx in txs:
            norm_id = normalize_tx_id(tx.transaction_id)
            canonical_occurrences.append(tx_record_to_canonical_occurrence(tx, acc, year_num, wb_rel))
            jp = json_idx.get(tx.transaction_id) or json_idx.get(norm_id)
            if jp is not None:
                expected_json_paths.add(jp.resolve())
            if tx.html_proof_relative_path:
                try:
                    expected_html_paths.add(paths.resolve_relative(tx.html_proof_relative_path).resolve())
                except ValueError:
                    pass
            all_txs.setdefault(norm_id, []).append(
                {
                    "tx": tx,
                    "account": acc,
                    "year": year_num,
                    "json_path": jp,
                    "workbook_path": wb_path,
                }
            )
            years_needed.add(year_num)
            expected_ids_by_year.setdefault(year_num, set()).add(norm_id)
            if norm_id not in seen_ids:
                seen_ids.add(norm_id)
                ordered_unique_ids.append(norm_id)

    # Cross-year balance continuity reconciliation per account
    cross_year_errors: List[str] = []
    for acc_id, yr_list in sorted(account_year_balances.items()):
        yr_list.sort(key=lambda item: item[0])
        prev_yr: Optional[int] = None
        prev_close: Optional[Decimal] = None
        for yr, open_b, close_b, disp in yr_list:
            if prev_close is not None and open_b is not None and open_b != prev_close:
                msg = (
                    f"Cross-year balance continuity broken for {acc_id} ({disp}): "
                    f"year {prev_yr} closed at {prev_close:.2f}, but year {yr} opens at {open_b:.2f}."
                )
                cross_year_errors.append(msg)
                workbook_errors.append(msg)
                all_ok = False
            if close_b is not None:
                prev_yr, prev_close = yr, close_b

    # Reservation reconciliation (active + archived): detect vanished COMMITTED txs & retired ID reuse!
    reservation_errors: List[str] = []
    try:
        active_reservations = registry.list_reservations(include_archives=False)
        archived_reservations, archive_errors = registry.list_archived_reservations_detailed()
        reservation_errors.extend(archive_errors)
        all_reservations = archived_reservations + active_reservations
    except Exception as exc:
        all_reservations = []
        reservation_errors.append(f"Failed to read Account Registry reservations: {type(exc).__name__}: {exc}")

    retired_norm_ids: Dict[str, str] = {}
    for res in all_reservations:
        r_norm = res["normalized_tx_id"]
        r_status = res["status"].upper()
        if is_retired_reservation_status(r_status):
            retired_norm_ids[r_norm] = res["status"]
        elif r_status == "COMMITTED":
            found_legs = all_txs.get(r_norm)
            if not found_legs:
                reservation_errors.append(
                    f"Missing committed transaction '{r_norm}' (registered COMMITTED for account "
                    f"'{res['account_id']}' on {res['local_date'] or '?'}) — absent from all canonical Excel workbooks!"
                )
            elif res["account_id"] and not any(
                leg["account"].account_id.upper() == res["account_id"].upper() for leg in found_legs
            ):
                reservation_errors.append(
                    f"Committed transaction '{r_norm}' is registered for account '{res['account_id']}', "
                    f"but canonical Excel only contains account(s) {[l['account'].account_id for l in found_legs]}."
                )

    for norm_id, legs in all_txs.items():
        if norm_id in retired_norm_ids:
            reservation_errors.append(
                f"RETIRED ID VIOLATION: Canonical Excel contains transaction '{norm_id}' "
                f"in {[l['account'].account_id for l in legs]}, but Account Registry marks it '{retired_norm_ids[norm_id]}'."
            )

    stale_registry_errors = registry.detect_stale_registry_vs_workbooks(canonical_txs=canonical_occurrences)
    if stale_registry_errors:
        reservation_errors.extend(stale_registry_errors)

    if reservation_errors:
        workbook_errors.extend(reservation_errors)
        all_ok = False

    dup_conflicts = registry.find_canonical_duplicate_id_conflicts(occurrences=canonical_occurrences)
    if dup_conflicts:
        all_ok = False

    # Discover ALL Master workbooks on disk (not only years_needed!) to catch extra/phantom Master txs & corrupted files
    master_years_to_check: set[int] = set(years_needed)
    if paths.master_records_dir.exists():
        for y_dir in sorted(p for p in paths.master_records_dir.iterdir() if is_year_dir(p)):
            mp = y_dir / f"{y_dir.name}.xlsx"
            if mp.exists():
                master_years_to_check.add(int(y_dir.name))

    master_verified: Dict[int, Dict[str, Any]] = {}
    extra_master_transactions: List[str] = []
    for year in sorted(master_years_to_check):
        master_path = paths.master_workbook(year)
        if not master_path.exists():
            continue
        try:
            m_info = _verify_single_master_wb(master_path, paths.root)
        except Exception as exc:
            err_msg = (
                f"Unreadable/corrupted Master workbook '{paths.to_relative_posix(master_path)}' "
                f"(year {year}): {type(exc).__name__}: {exc}"
            )
            m_info = {"load_error": err_msg}
            workbook_errors.append(err_msg)
            all_ok = False
        else:
            if not m_info["formula_res"].ok:
                workbook_errors.append(
                    f"Formula error in Master workbook {master_path.name}: {m_info['formula_res'].errors}"
                )
                all_ok = False
            if not m_info["sem_res"]["ok"]:
                for m_err in m_info["sem_res"]["errors"]:
                    workbook_errors.append(f"[Master {year}] {m_err}")
                all_ok = False
            exp_ids = expected_ids_by_year.get(year, set())
            for m_norm_id in sorted(m_info["by_norm_id"].keys()):
                if m_norm_id not in exp_ids:
                    msg = (
                        f"Extra/phantom transaction '{m_norm_id}' exists in Master workbook "
                        f"'{paths.to_relative_posix(master_path)}' but does NOT exist in canonical account workbooks for {year}."
                    )
                    extra_master_transactions.append(msg)
                    workbook_errors.append(msg)
                    all_ok = False
        master_verified[year] = m_info

    # Evidence directory reconciliation: detect orphaned JSONs, orphaned HTML proofs, unexpected files,
    # evidence revision tampering/orphans, and duplicate embedded raw evidence across distinct transactions.
    evidence_errors: List[str] = []
    seen_embedded_sha: Dict[str, str] = {}
    expected_revision_hashes: Dict[Path, str] = {}
    for jp_res in sorted(expected_json_paths):
        if not jp_res.exists():
            continue
        try:
            j_data = json.loads(jp_res.read_text(encoding="utf-8"))
        except Exception:
            continue
        ev_blk = j_data.get("evidence") if isinstance(j_data, dict) else None
        revs = ev_blk.get("revisions") if isinstance(ev_blk, dict) else None
        if isinstance(revs, list):
            for rev in revs:
                if not isinstance(rev, dict):
                    continue
                rel_p = rev.get("archived_relative_path") or rev.get("stored_relative_path")
                rev_sha = str(rev.get("sha256") or "")
                if rel_p:
                    try:
                        rp = paths.resolve_relative(str(rel_p)).resolve()
                        expected_revision_hashes[rp] = rev_sha
                    except ValueError:
                        evidence_errors.append(
                            f"Invalid evidence revision relative path '{rel_p}' in '{paths.to_relative_posix(jp_res)}'."
                        )

    seen_revision_paths: set[Path] = set()
    for acc in accounts:
        try:
            acc_dir = paths.account_folder(acc.relative_folder)
        except ValueError:
            continue
        if not acc_dir.exists():
            continue
        for y_dir in sorted(p for p in acc_dir.iterdir() if is_year_dir(p)):
            ev_dir = y_dir / "Transaction Evidence"
            if not ev_dir.exists():
                continue
            for fp in sorted(ev_dir.iterdir()):
                if fp.name.startswith("."):
                    continue
                if not fp.is_file():
                    if fp.is_dir() and fp.name == "Revisions":
                        for rfp in sorted(fp.iterdir()):
                            if rfp.name.startswith("."):
                                continue
                            rfp_rel = paths.to_relative_posix(rfp)
                            if not rfp.is_file():
                                evidence_errors.append(
                                    f"Unexpected nested subdirectory '{rfp_rel}' inside Transaction Evidence/Revisions."
                                )
                                continue
                            rfp_res = rfp.resolve()
                            seen_revision_paths.add(rfp_res)
                            if rfp_res not in expected_revision_hashes:
                                evidence_errors.append(
                                    f"Orphaned/unreferenced evidence revision '{rfp_rel}' is not referenced by any committed transaction."
                                )
                            else:
                                exp_sha = expected_revision_hashes[rfp_res]
                                act_sha = sha256_file(rfp)
                                if exp_sha and act_sha != exp_sha:
                                    evidence_errors.append(
                                        f"Evidence revision SHA-256 mismatch on '{rfp_rel}': expected {exp_sha[:12]}, got {act_sha[:12]}."
                                    )
                        continue
                    evidence_errors.append(
                        f"Unexpected subdirectory '{paths.to_relative_posix(fp)}' inside Transaction Evidence."
                    )
                    continue
                fp_res = fp.resolve()
                fp_rel = paths.to_relative_posix(fp)
                if fp.suffix.lower() == ".json":
                    if fp_res not in expected_json_paths:
                        evidence_errors.append(
                            f"Orphaned/unreferenced JSON transaction record '{fp_rel}' has no matching canonical Excel transaction."
                        )
                elif fp.name.endswith("_Proof.html"):
                    if fp_res not in expected_html_paths:
                        evidence_errors.append(
                            f"Orphaned/unreferenced HTML proof '{fp_rel}' is not linked by any canonical Excel transaction."
                        )
                else:
                    evidence_errors.append(
                        f"Unexpected non-evidence file '{fp_rel}' found inside Transaction Evidence directory."
                    )

    for exp_rev_p in sorted(expected_revision_hashes.keys()):
        if exp_rev_p not in seen_revision_paths and not exp_rev_p.exists():
            evidence_errors.append(
                f"Missing referenced evidence revision file '{paths.to_relative_posix(exp_rev_p)}'."
            )

    for html_res in sorted(expected_html_paths):
        if not html_res.exists():
            continue
        try:
            from .html_proof import read_html_proof_manifest

            man = read_html_proof_manifest(html_res)
            owner_tid = normalize_tx_id(str(man.get("transaction_id") or ""))
            for item in extract_embedded_files(html_res):
                emb_sha = item["actual_sha256"]
                prev_owner = seen_embedded_sha.get(emb_sha)
                if prev_owner is not None and prev_owner != owner_tid:
                    evidence_errors.append(
                        f"Duplicate embedded raw evidence (SHA-256 {emb_sha[:12]}...) appears in distinct "
                        f"transactions Tx '{prev_owner}' and Tx '{owner_tid}' ('{html_res.name}')."
                    )
                else:
                    seen_embedded_sha[emb_sha] = owner_tid
        except Exception:
            pass  # Per-transaction HTML verification reports corrupt HTML errors cleanly

    if evidence_errors:
        workbook_errors.extend(evidence_errors)
        all_ok = False

    ledger_compat = registry.check_ledger_compatibility(
        check_records=True, canonical_txs=canonical_occurrences
    )
    if not ledger_compat["ok"]:
        for c_err in ledger_compat["errors"]:
            if c_err not in workbook_errors:
                workbook_errors.append(c_err)
        all_ok = False

    preloaded_ctx = {
        "all_txs": all_txs,
        "scan_errors": scan_errors,
        "accounts_by_id": accounts_by_id,
        "wb_verified": wb_verified,
        "master_verified": master_verified,
        "ledger_compatibility": ledger_compat,
    }

    results: List[Dict[str, Any]] = []
    for norm_id in ordered_unique_ids:
        res = verify_transaction_integrity(
            paths, registry, norm_id, check_master=True, _preloaded_context=preloaded_ctx
        )
        results.append(res)
        if not res["ok"]:
            all_ok = False

    stmt_res = verify_finalized_bank_statements(paths, registry)
    if not stmt_res["ok"]:
        all_ok = False

    from .pending_events import verify_pending_authorizations

    pending_res = verify_pending_authorizations(paths, registry)
    if not pending_res["ok"]:
        all_ok = False

    return {
        "ok": all_ok,
        "transactions_verified": len(results),
        "ledger_compatibility": ledger_compat,
        "workbook_errors": workbook_errors,
        "reservation_errors": reservation_errors,
        "extra_master_transactions": extra_master_transactions,
        "evidence_errors": evidence_errors,
        "cross_year_errors": cross_year_errors,
        "global_duplicate_id_conflicts": dup_conflicts,
        "results": results,
        "bank_statements_verification": stmt_res,
        "pending_authorizations_verification": pending_res,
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


def inspect_unresolved_recovery_state(
    paths: ProjectPaths,
    *,
    ignore_checkpoint_paths: Optional[set[Path]] = None,
    ignore_cleanup_journal_paths: Optional[set[Path]] = None,
) -> Dict[str, Any]:
    """Detect ALL unresolved interruption/recovery states in `Scripts/Z-Temporary/` across:
    - Pending or corrupted checkpoints (`checkpoint_*.json`: transaction commits, Master sync,
      account management, bank statements, raw renaming)
    - Pending or corrupted raw-evidence cleanup journals (`cleanup_journal_*.json`)
    - Orphaned legacy rollback snapshots (`.rollback_registry_*.xlsx`).
    """
    from .evidence_cleanup import list_pending_cleanup_journals

    ignore_cp_res = {p.resolve() for p in (ignore_checkpoint_paths or set())}
    ignore_cj_res = {p.resolve() for p in (ignore_cleanup_journal_paths or set())}

    pending_checkpoints = [
        cp
        for cp in list_pending_checkpoints(paths)
        if paths.resolve_relative(cp["_checkpoint_file_rel"]).resolve() not in ignore_cp_res
    ]
    pending_cleanup_journals = [
        cj
        for cj in list_pending_cleanup_journals(paths)
        if paths.resolve_relative(cj["_journal_rel"]).resolve() not in ignore_cj_res
    ]
    pending_authorization_journals = (
        [paths.to_relative_posix(fp) for fp in sorted(paths.temporary_dir.glob("pending_authorizations_*.journal.json"))]
        if paths.temporary_dir.exists()
        else []
    )
    orphaned_rollbacks: List[str] = []
    if paths.temporary_dir.exists():
        for fp in sorted(paths.temporary_dir.glob(".rollback_registry_*.xlsx")):
            orphaned_rollbacks.append(paths.to_relative_posix(fp))

    parts: List[str] = []
    for cp in pending_checkpoints:
        op = cp.get("operation_type") or "transaction_commit"
        tid = cp.get("transaction_id") or "?"
        st = cp.get("stage") or "UNKNOWN"
        parts.append(f"checkpoint({op}, id={tid}, stage={st}, file={cp['_checkpoint_file_rel']})")
    for cj in pending_cleanup_journals:
        tid = cj.get("transaction_id") or "?"
        st = cj.get("stage") or "UNKNOWN"
        parts.append(f"cleanup_journal(tx={tid}, stage={st}, file={cj['_journal_rel']})")
    for auth_journal in pending_authorization_journals:
        parts.append(f"pending_authorization_journal(file={auth_journal})")
    for orb in orphaned_rollbacks:
        parts.append(f"orphaned_rollback({orb})")

    return {
        "has_unresolved": bool(
            pending_checkpoints or pending_cleanup_journals or pending_authorization_journals or orphaned_rollbacks
        ),
        "pending_checkpoints": pending_checkpoints,
        "pending_cleanup_journals": pending_cleanup_journals,
        "pending_authorization_journals": pending_authorization_journals,
        "orphaned_rollback_files": orphaned_rollbacks,
        "summary": "; ".join(parts),
    }


def assert_no_unresolved_recovery_state(
    paths: ProjectPaths,
    *,
    operation: str = "financial mutation",
    ignore_checkpoint_paths: Optional[set[Path]] = None,
    ignore_cleanup_journal_paths: Optional[set[Path]] = None,
) -> None:
    """Block ANY new financial mutation while a prior interruption remains unresolved."""
    state = inspect_unresolved_recovery_state(
        paths,
        ignore_checkpoint_paths=ignore_checkpoint_paths,
        ignore_cleanup_journal_paths=ignore_cleanup_journal_paths,
    )
    if state["has_unresolved"]:
        raise UnresolvedRecoveryStateError(
            f"UNRESOLVED RECOVERY STATE: Cannot {operation} while prior interrupted operation(s) "
            f"remain unresolved: {state['summary']}. "
            "Run recovery (`Transaction.py --command recover` / `--command resume-cleanup`) first.",
            recovery_state=state,
        )


def _recover_bank_statement_checkpoint(
    paths: ProjectPaths,
    registry: AccountRegistry,
    cp: Dict[str, Any],
    cp_file: Path,
    *,
    auto_rollback_incomplete: bool,
    allow_forward_recovery: bool,
) -> Tuple[Dict[str, Any], bool]:
    """Recover an interrupted bank-statement checkpoint. Returns `(report, halted)`."""
    tx_id = str(cp.get("transaction_id") or "")
    stage = str(cp.get("stage") or "UNKNOWN")
    raw_gone = _has_any_deleted_raw_evidence(paths, cp)
    act_res = None
    halted = False
    if raw_gone:
        rec_action = (
            f"Interrupted bank statement finalization ('{tx_id}') after source removal. "
            "Refusing rollback so sole finalized statement copy is preserved; forward-verify instead."
        )
        if allow_forward_recovery and auto_rollback_incomplete:
            from .bank_statements import verify_finalized_bank_statements

            st_chk = verify_finalized_bank_statements(paths, registry)
            if st_chk["ok"]:
                try:
                    _cleanup_checkpoint_dir_and_file(paths, cp, cp_file)
                except OSError as exc:
                    halted = True
                    act_res = {
                        "ok": False,
                        "errors": [f"Bank statement verified, but failed removing checkpoint {cp_file.name}: {exc}"],
                        "recovery_files_retained": True,
                    }
                else:
                    act_res = {"ok": True, "action": "forward_recovery_bank_statement_verified"}
            else:
                halted = True
                act_res = {"ok": False, "errors": st_chk["errors"], "recovery_files_retained": True}
    else:
        rec_action = (
            f"Interrupted bank statement finalization ('{tx_id}') at stage '{stage}'. "
            "Safe to roll back partial destination file and statement registry atomically."
        )
        if auto_rollback_incomplete:
            act_res = rollback_from_checkpoint(paths, cp_file)
            if not act_res["ok"]:
                halted = True
    return (
        {
            "operation_type": "bank_statement",
            "interrupted_tx_id": tx_id,
            "stage": stage,
            "checkpoint_file_rel": cp["_checkpoint_file_rel"],
            "recommended_action": rec_action,
            "action_result": act_res,
        },
        halted,
    )


def _recover_transaction_checkpoint(
    paths: ProjectPaths,
    registry: AccountRegistry,
    cp: Dict[str, Any],
    cp_file: Path,
    *,
    committed_nums: List[Tuple[Optional[int], str]],
    pending_journals: List[Dict[str, Any]],
    handled_journal_rels: set[str],
    auto_rollback_incomplete: bool,
    allow_forward_recovery: bool,
    resume_cleanup_fn: Callable[..., Any],
    ignore_missing_year_dirs: Optional[set[Path]] = None,
    external_backup_root: Optional[str | Path] = None,
) -> Tuple[Dict[str, Any], bool]:
    """Recover an interrupted transaction-commit checkpoint. Returns `(report, halted)`."""
    op_type = str(cp.get("operation_type") or "transaction_commit")
    tx_id = str(cp.get("transaction_id") or "")
    stage = str(cp.get("stage") or "UNKNOWN")
    interrupted_num = parse_canonical_tx_number(tx_id)
    prior_checks: List[Dict[str, Any]] = []
    corrupted_prior: List[str] = []
    verified_anchor: Optional[str] = None
    halted = False

    in_flight_ob_ids_by_tx: Dict[str, set[str]] = {}
    late_rewrite_acc_ids: set[str] = set()
    if stage in (
        "PRIMARY_COMMITTED",
        "COUNTERPARTY_COMMITTED",
        "CYCLE_PROVISIONED",
        "SETTLEMENTS_UPDATED",
        "JSON_WRITTEN",
    ) and cp.get("snapshots"):
        raw_st_obs = (cp.get("meta") or {}).get("settlement_target_obligations") or []
        for item in raw_st_obs:
            if isinstance(item, dict) and item.get("tx_id") and item.get("obligation_id"):
                in_flight_ob_ids_by_tx.setdefault(normalize_tx_id(str(item["tx_id"])), set()).add(
                    str(item["obligation_id"])
                )
        raw_lra = (cp.get("meta") or {}).get("late_reconciliation_rewrites_account_id")
        if raw_lra:
            late_rewrite_acc_ids.add(str(raw_lra))
        for raw_a in (cp.get("meta") or {}).get("late_reconciliation_rewrites_account_ids") or []:
            if raw_a:
                late_rewrite_acc_ids.add(str(raw_a))

    deferred_late_rewrite_prior_tids: List[str] = []
    if interrupted_num is not None:
        earlier = [tid for num, tid in committed_nums if num is not None and num < interrupted_num]
        for prev_tid in reversed(earlier):
            # Always keep check_master=True so Master existence, formulas, balances, totals, items,
            # and untargeted obligations stay strictly verified; only exempt targeted obligation
            # settlement-state diffs updated in Stage 5 before Stage 7 Master sync ran.
            exempt_obs = in_flight_ob_ids_by_tx.get(normalize_tx_id(prev_tid))
            res = verify_transaction_integrity(
                paths,
                registry,
                prev_tid,
                check_master=True,
                _ignore_missing_year_dirs=ignore_missing_year_dirs,
                _inflight_settlement_ob_ids=exempt_obs,
                _inflight_settlement_tx_id=tx_id if exempt_obs else None,
            )
            prior_checks.append(res)
            if res["ok"]:
                verified_anchor = prev_tid
                break
            if late_rewrite_acc_ids and any(aid in late_rewrite_acc_ids for aid in (res.get("accounts") or [])):
                deferred_late_rewrite_prior_tids.append(prev_tid)
                continue
            corrupted_prior.append(prev_tid)

    tx_check = (
        verify_transaction_integrity(
            paths,
            registry,
            tx_id,
            check_master=True,
            _ignore_missing_year_dirs=ignore_missing_year_dirs,
        )
        if tx_id
        else {"ok": False, "errors": ["Missing transaction_id in checkpoint."]}
    )
    raw_already_gone = _has_any_deleted_raw_evidence(paths, cp)
    deleted_raws = list(cp.get("deleted_raw_files") or [])
    approval_id = (cp.get("meta") or {}).get("commit_approval_id")
    matching_journals = [
        pj
        for pj in pending_journals
        if pj.get("stage") != "CORRUPTED"
        and tx_id
        and tx_ids_equivalent(str(pj.get("transaction_id") or ""), tx_id)
    ]

    recommended_action = ""
    action_result: Optional[Dict[str, Any]] = None

    if corrupted_prior:
        halted = True
        recommended_action = (
            f"HALT: Preceding transaction(s) {corrupted_prior} failed integrity verification "
            f"(earliest healthy anchor below corruption: {verified_anchor or 'NONE'}). "
            f"Resolve corruption in {corrupted_prior} before recovering interrupted Tx '{tx_id}'."
        )
    elif raw_already_gone or stage in ("DELETING_RAW", "CLEANING_TEMP", "APPROVAL_CONSUMED"):
        recommended_action = (
            f"Interrupted at post-commit/deletion stage '{stage}' (deleted raw files: {deleted_raws}). "
            "Refusing rollback of financial records; safe forward-recovery required while preserving "
            "finalized HTML proof unconditionally."
        )
        if allow_forward_recovery and auto_rollback_incomplete:
            cleanup_errors: List[str] = []
            for pj in matching_journals:
                jp = paths.resolve_relative(pj["_journal_rel"])
                handled_journal_rels.add(pj["_journal_rel"])
                try:
                    resume_cleanup_fn(paths, registry, jp, external_backup_root=external_backup_root)
                except Exception as exc:
                    cleanup_errors.append(str(exc))
            if cleanup_errors:
                halted = True
                recommended_action = (
                    f"HALT: Interrupted cleanup journal for Tx '{tx_id}' could not resume safely: "
                    f"{'; '.join(cleanup_errors)}. Preserving all records & artifacts."
                )
                action_result = {
                    "ok": False,
                    "action": "halted_cleanup_resume_failed",
                    "recovery_files_retained": True,
                    "errors": cleanup_errors,
                }
            else:
                if matching_journals:
                    tx_check = verify_transaction_integrity(paths, registry, tx_id, check_master=True)
                if approval_id and tx_check["ok"]:
                    mark_approval_consumed(paths, approval_id, committed_tx_id=tx_id)
                if tx_check["ok"]:
                    try:
                        _cleanup_checkpoint_dir_and_file(paths, cp, cp_file)
                    except OSError as exc:
                        halted = True
                        action_result = {
                            "ok": False,
                            "action": "halted_checkpoint_cleanup_failed",
                            "tx_verified": True,
                            "recovery_files_retained": True,
                            "errors": [f"Verified forward recovery, but failed removing checkpoint {cp_file.name}: {exc}"],
                        }
                    else:
                        action_result = {
                            "ok": True,
                            "action": "forward_recovery_completed_preserving_finalized_evidence",
                            "tx_verified": True,
                            "approval_replay_blocked": bool(approval_id),
                        }
                else:
                    halted = True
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
            halted = True
    elif stage in ("SYNCHRONIZED", "EVIDENCE_APPROVED"):
        if tx_check["ok"]:
            recommended_action = (
                f"Transaction '{tx_id}' is already committed, synchronized, and verified. "
                "Forward-recover by consuming approval (preventing replay) and cleaning temp without recommitting."
            )
            if allow_forward_recovery and auto_rollback_incomplete:
                if approval_id:
                    mark_approval_consumed(paths, approval_id, committed_tx_id=tx_id)
                try:
                    _cleanup_checkpoint_dir_and_file(paths, cp, cp_file)
                except OSError as exc:
                    halted = True
                    action_result = {
                        "ok": False,
                        "action": "halted_checkpoint_cleanup_failed",
                        "tx_verified": True,
                        "recovery_files_retained": True,
                        "errors": [f"Verified forward recovery, but failed removing checkpoint {cp_file.name}: {exc}"],
                    }
                else:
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
                    halted = True
                elif tx_id and op_type != "posted_correction":
                    registry.mark_reservation_status(tx_id, "ROLLED_BACK_ID_RETIRED")
    elif stage in (
        "RENAMING", "RESERVED", "DISCOVERED", "STAGED", "HTML_GENERATED",
        "PRIMARY_COMMITTED", "COUNTERPARTY_COMMITTED", "CYCLE_PROVISIONED",
        "SETTLEMENTS_UPDATED", "JSON_WRITTEN",
    ):
        recommended_action = (
            f"Interrupted at stage '{stage}'. Safe to roll back partial state atomically using "
            f"temporary snapshots (retiring ID '{tx_id}' permanently without reuse)."
        )
        if auto_rollback_incomplete:
            action_result = rollback_from_checkpoint(paths, cp_file)
            if not action_result["ok"]:
                halted = True
            else:
                if tx_id and op_type != "posted_correction":
                    registry.mark_reservation_status(tx_id, "ROLLED_BACK_ID_RETIRED")
                for d_tid in deferred_late_rewrite_prior_tids:
                    post_chk = verify_transaction_integrity(
                        paths,
                        registry,
                        d_tid,
                        check_master=True,
                        _ignore_missing_year_dirs=ignore_missing_year_dirs,
                    )
                    if not post_chk["ok"]:
                        corrupted_prior.append(d_tid)
                        halted = True
    else:
        recommended_action = f"Corrupted or unrecognized checkpoint stage '{stage}'; manual inspection required."
        halted = True

    return (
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
        },
        halted,
    )


def inspect_and_recover_interruption(
    paths: ProjectPaths,
    registry: AccountRegistry,
    auto_rollback_incomplete: bool = False,
    *,
    allow_forward_recovery: bool = True,
    external_backup_root: Optional[str | Path] = None,
) -> Dict[str, Any]:
    """Execute Section 28 & Audit Round 2/3 Interruption Recovery Protocol consistently across
    pending transaction commits, Master sync, account management, bank statements, raw renaming,
    and raw-evidence cleanup journals.
    """
    from .evidence_cleanup import (
        inspect_cleanup_journal_state,
        list_pending_cleanup_journals,
        resume_evidence_cleanup,
    )
    from .pending_events import PENDING_AUTH_JOURNAL_PREFIX, recover_pending_authorization_journals

    with ExecutionLock(paths.temporary_dir, owner_script="recovery.py", wait_timeout=5.0):
        pending = list_pending_checkpoints(paths)
        pending_journals = list_pending_cleanup_journals(paths)
        pending_authorization_journals = (
            sorted(paths.temporary_dir.glob(f"{PENDING_AUTH_JOURNAL_PREFIX}*.journal.json"))
            if paths.temporary_dir.exists()
            else []
        )
        orphaned_rollbacks = (
            [
                paths.to_relative_posix(fp)
                for fp in sorted(paths.temporary_dir.glob(".rollback_registry_*.xlsx"))
            ]
            if paths.temporary_dir.exists()
            else []
        )
        if not pending and not pending_journals and not pending_authorization_journals and not orphaned_rollbacks:
            return {"ok": True, "interrupted_found": False, "halt_required": False, "reports": []}

        planned_in_flight_dirs: set[Path] = set()
        for cp in pending:
            if cp.get("stage") == "CORRUPTED":
                continue
            for d_rel in cp.get("planned_created_dirs") or []:
                try:
                    planned_in_flight_dirs.add(_resolve_checkpoint_path(paths, d_rel).resolve())
                except Exception:
                    pass

        _non_commit_ops = {"sync_master", "account_management", "obligation_due_date_update", "bank_statement"}
        needs_commit_scan = any(
            str(cp.get("stage") or "") != "CORRUPTED"
            and str(cp.get("operation_type") or "transaction_commit") not in _non_commit_ops
            and not Path(str(cp.get("_checkpoint_file_rel") or "")).name.startswith(
                ("checkpoint_sync_master_", "checkpoint_account_", "checkpoint_duedate_", "checkpoint_bank_statement_")
            )
            for cp in pending
        )
        if needs_commit_scan:
            all_committed, scan_errors = scan_all_committed_transactions_detailed(
                paths, registry, ignore_missing_year_dirs=planned_in_flight_dirs
            )
            committed_nums = sorted(
                (parse_canonical_tx_number(tid), tid)
                for tid in all_committed
                if parse_canonical_tx_number(tid) is not None
            )
        else:
            all_committed, scan_errors = set(), []
            committed_nums = []

        reports: List[Dict[str, Any]] = []
        overall_ok = True
        halt_required = False
        handled_journal_rels: set[str] = set()

        for cp in pending:
            op_type = str(cp.get("operation_type") or "transaction_commit")
            tx_id = str(cp.get("transaction_id") or "")
            stage = str(cp.get("stage") or "UNKNOWN")
            cp_file = paths.resolve_relative(cp["_checkpoint_file_rel"])

            if stage == "CORRUPTED":
                overall_ok = False
                halt_required = True
                reports.append(
                    {
                        "operation_type": op_type,
                        "interrupted_tx_id": tx_id,
                        "stage": "CORRUPTED",
                        "checkpoint_file_rel": cp["_checkpoint_file_rel"],
                        "recommended_action": (
                            f"HALT: Corrupted checkpoint file '{cp['_checkpoint_file_rel']}': "
                            f"{cp.get('error', 'unreadable JSON')}. Manual inspection required."
                        ),
                        "action_result": None,
                    }
                )
                continue

            if op_type == "sync_master" or cp_file.name.startswith("checkpoint_sync_master_"):
                act_res = rollback_from_checkpoint(paths, cp_file) if auto_rollback_incomplete else None
                if act_res is not None and not act_res["ok"]:
                    overall_ok = False
                    halt_required = True
                reports.append(
                    {
                        "operation_type": "sync_master",
                        "interrupted_tx_id": tx_id,
                        "stage": stage,
                        "checkpoint_file_rel": cp["_checkpoint_file_rel"],
                        "recommended_action": (
                            f"Interrupted standalone Master synchronization at stage '{stage}'. "
                            "Safe to roll back partial JSON/Master/Registry changes atomically."
                        ),
                        "action_result": act_res,
                    }
                )
                continue

            if op_type == "account_management" or cp_file.name.startswith("checkpoint_account_"):
                acc_action = str((cp.get("meta") or {}).get("account_action") or "manage")
                act_res = rollback_from_checkpoint(paths, cp_file) if auto_rollback_incomplete else None
                if act_res is not None and not act_res["ok"]:
                    overall_ok = False
                    halt_required = True
                reports.append(
                    {
                        "operation_type": "account_management",
                        "interrupted_tx_id": tx_id,
                        "account_action": acc_action,
                        "stage": stage,
                        "checkpoint_file_rel": cp["_checkpoint_file_rel"],
                        "recommended_action": (
                            f"Interrupted account management operation ('{acc_action}', id='{tx_id}') at stage '{stage}'. "
                            "Safe to roll back Account Registry and any newly provisioned folder/workbook atomically."
                        ),
                        "action_result": act_res,
                    }
                )
                continue

            if op_type == "obligation_due_date_update" or cp_file.name.startswith("checkpoint_duedate_"):
                act_res = rollback_from_checkpoint(paths, cp_file) if auto_rollback_incomplete else None
                if act_res is not None and not act_res["ok"]:
                    overall_ok = False
                    halt_required = True
                reports.append(
                    {
                        "operation_type": "obligation_due_date_update",
                        "interrupted_tx_id": tx_id,
                        "stage": stage,
                        "checkpoint_file_rel": cp["_checkpoint_file_rel"],
                        "recommended_action": (
                            f"Interrupted obligation due-date update on Tx '{tx_id}' at stage '{stage}'. "
                            "Safe to roll back affected account workbook, JSON sidecar, Account Registry, and Master workbook atomically."
                        ),
                        "action_result": act_res,
                    }
                )
                continue

            if op_type == "bank_statement" or cp_file.name.startswith("checkpoint_bank_statement_"):
                rep, halted = _recover_bank_statement_checkpoint(
                    paths,
                    registry,
                    cp,
                    cp_file,
                    auto_rollback_incomplete=auto_rollback_incomplete,
                    allow_forward_recovery=allow_forward_recovery,
                )
                if halted:
                    overall_ok = False
                    halt_required = True
                reports.append(rep)
                continue

            if scan_errors:
                overall_ok = False
                halt_required = True
                reports.append(
                    {
                        "operation_type": op_type,
                        "interrupted_tx_id": tx_id,
                        "stage": stage,
                        "checkpoint_file_rel": cp["_checkpoint_file_rel"],
                        "scan_errors": list(scan_errors),
                        "recommended_action": (
                            f"HALT: Cannot verify preceding transactions before recovering Tx '{tx_id}' "
                            f"because canonical workbook scan was incomplete: {'; '.join(scan_errors)}"
                        ),
                        "action_result": None,
                    }
                )
                continue

            rep, halted = _recover_transaction_checkpoint(
                paths,
                registry,
                cp,
                cp_file,
                committed_nums=committed_nums,
                pending_journals=pending_journals,
                handled_journal_rels=handled_journal_rels,
                auto_rollback_incomplete=auto_rollback_incomplete,
                allow_forward_recovery=allow_forward_recovery,
                resume_cleanup_fn=resume_evidence_cleanup,
                ignore_missing_year_dirs=planned_in_flight_dirs,
                external_backup_root=external_backup_root,
            )
            if halted:
                overall_ok = False
                halt_required = True
            reports.append(rep)

        for pj in pending_journals:
            j_rel = pj["_journal_rel"]
            if j_rel in handled_journal_rels:
                continue
            jp = paths.resolve_relative(j_rel)
            if pj.get("stage") == "CORRUPTED":
                overall_ok = False
                halt_required = True
                reports.append(
                    {
                        "operation_type": "evidence_cleanup",
                        "interrupted_tx_id": "",
                        "stage": "CORRUPTED",
                        "journal_file_rel": j_rel,
                        "recommended_action": f"HALT: Corrupted evidence cleanup journal '{j_rel}': {pj.get('error')}",
                        "action_result": None,
                    }
                )
                continue

            j_state = inspect_cleanup_journal_state(paths, registry, jp)
            act_res = None
            if not j_state["can_resume_safely"]:
                overall_ok = False
                halt_required = True
                rec_action = (
                    f"HALT: Interrupted evidence cleanup for Tx '{j_state['transaction_id']}' cannot resume "
                    f"safely ({'; '.join(j_state['reasons'])}). Preserving journal, HTML proof, and raw files."
                )
            else:
                rec_action = (
                    f"Interrupted evidence cleanup for Tx '{j_state['transaction_id']}' ({j_state['account_id']}) "
                    f"at stage '{j_state['stage']}'. Safe to resume idempotently without recommitting."
                )
                if allow_forward_recovery and auto_rollback_incomplete:
                    try:
                        act_res = resume_evidence_cleanup(
                            paths, registry, jp, external_backup_root=external_backup_root
                        )
                    except Exception as exc:
                        overall_ok = False
                        halt_required = True
                        act_res = {"ok": False, "error": str(exc), "recovery_files_retained": True}
            reports.append(
                {
                    "operation_type": "evidence_cleanup",
                    "interrupted_tx_id": j_state["transaction_id"],
                    "account_id": j_state["account_id"],
                    "stage": j_state["stage"],
                    "journal_file_rel": j_rel,
                    "cleanup_state": j_state,
                    "recommended_action": rec_action,
                    "action_result": act_res,
                }
            )

        if pending_authorization_journals:
            if halt_required:
                overall_ok = False
                reports.append(
                    {
                        "operation_type": "pending_authorization_write",
                        "interrupted_tx_id": "",
                        "stage": "WAITING_FOR_OTHER_RECOVERY",
                        "journal_files_rel": [paths.to_relative_posix(p) for p in pending_authorization_journals],
                        "recommended_action": "Resolve the other halted recovery items before replaying pending authorization writes.",
                        "action_result": None,
                    }
                )
            elif auto_rollback_incomplete:
                # Transaction checkpoints own their pending-store snapshot and are processed first.
                # Any journal left afterward belongs to a standalone hold mutation and is safe to roll forward.
                auth_recovery = recover_pending_authorization_journals(paths, registry)
                reports.append(
                    {
                        "operation_type": "pending_authorization_write",
                        "interrupted_tx_id": "",
                        "stage": "RECOVERED" if auth_recovery.get("ok") else "RECOVERY_FAILED",
                        "journal_files_rel": [paths.to_relative_posix(p) for p in pending_authorization_journals],
                        "recommended_action": "Replay the journaled pending-store contents and refresh the Account Registry SHA-256 anchor idempotently.",
                        "action_result": auth_recovery,
                    }
                )
                if not auth_recovery.get("ok"):
                    overall_ok = False
                    halt_required = True
            else:
                reports.append(
                    {
                        "operation_type": "pending_authorization_write",
                        "interrupted_tx_id": "",
                        "stage": "PENDING_RECOVERY",
                        "journal_files_rel": [paths.to_relative_posix(p) for p in pending_authorization_journals],
                        "recommended_action": "Replay the journaled pending-store contents and refresh the Account Registry SHA-256 anchor idempotently.",
                        "action_result": None,
                    }
                )

        for orb in orphaned_rollbacks:
            overall_ok = False
            halt_required = True
            reports.append(
                {
                    "operation_type": "orphaned_rollback",
                    "interrupted_tx_id": "",
                    "stage": "ORPHANED",
                    "checkpoint_file_rel": orb,
                    "recommended_action": (
                        f"HALT: Orphaned registry rollback file '{orb}' found in Z-Temporary. "
                        "Inspect Account Registry.xlsx consistency and remove the orphaned file manually before continuing."
                    ),
                    "action_result": None,
                }
            )

        return {
            "ok": overall_ok,
            "interrupted_found": True,
            "halt_required": halt_required,
            "reports": reports,
        }


def _is_absolute_or_uri_link(target: str) -> bool:
    t = str(target or "").strip()
    if not t:
        return False
    low = t.lower()
    if low.startswith(("file://", "http://", "https://", "\\\\")):
        return True
    if len(t) >= 2 and t[0].isalpha() and t[1] == ":":
        return True
    if t.startswith("/"):
        return True
    return False


def audit_and_repair_proof_links(
    paths: ProjectPaths,
    registry: AccountRegistry,
    *,
    repair: bool = False,
    approved: bool = False,
) -> Dict[str, Any]:
    """Audit and optionally repair moved/absolute proof hyperlinks across canonical workbooks (Scenario 118).

    - Detects absolute Windows (`C:\\...`, `\\\\...`), POSIX (`/Users/...`, `/home/...`), `file://` URIs,
      and broken relative proof links across every canonical workbook and derived JSON sidecar.
    - When `repair=True` (requires `approved=True`), relocates proof HTML files inside the moved
      ledger's `Transaction Evidence/` tree by filename / transaction ID, rewrites workbook hyperlinks
      atomically to portable relative POSIX paths, updates JSON sidecars, and discloses every proof
      that still cannot be opened.
    """
    from .excel_engine import atomic_save_workbook

    if repair and not approved:
        raise PermissionError(
            "Repairing proof hyperlinks in canonical workbooks requires explicit owner approval (`approved=True`)."
        )

    accounts = registry.list_accounts(include_closed=True)
    found_wbs, discover_errors = discover_account_workbooks(paths, accounts)

    # Index all existing HTML proof files inside the moved ledger by lowercase filename and by tx_id
    proof_by_name: Dict[str, List[Path]] = {}
    proof_by_tx_id: Dict[str, List[Path]] = {}
    for acc in accounts:
        try:
            acc_dir = paths.account_folder(acc.relative_folder)
        except ValueError:
            continue
        if not acc_dir.exists():
            continue
        for y_dir in sorted(p for p in acc_dir.iterdir() if is_year_dir(p)):
            ev_dir = y_dir / "Transaction Evidence"
            if not ev_dir.exists():
                continue
            for hp in sorted(ev_dir.glob("*_Proof.html")):
                if hp.is_file():
                    proof_by_name.setdefault(hp.name.lower(), []).append(hp.resolve())
                    try:
                        man = read_html_proof_manifest(hp)
                        tid = normalize_tx_id(str(man.get("transaction_id") or ""))
                        if tid:
                            proof_by_tx_id.setdefault(tid, []).append(hp.resolve())
                    except Exception:
                        pass

    findings: List[Dict[str, Any]] = []
    repaired: List[Dict[str, Any]] = []
    unopenable_proofs: List[Dict[str, Any]] = []
    verified_ok_count = 0

    for acc, year_num, y_dir, wb_path in found_wbs:
        wb_rel = paths.to_relative_posix(wb_path)
        wb = openpyxl.load_workbook(wb_path, data_only=False)
        wb_modified = False
        try:
            for sn in wb.sheetnames:
                ws = wb[sn]
                for blk in find_transaction_blocks(ws):
                    norm_tid = normalize_tx_id(blk["tx_id"])
                    link_cells: List[Any] = []
                    for rr in range(blk["header_row"] + 1, blk["end_row"] + 1):
                        b_val = str(ws.cell(rr, 2).value or "").strip()
                        if b_val == "META" or b_val.startswith("OB-") or b_val.startswith("↳"):
                            break
                        c_j = ws.cell(rr, 10)
                        if c_j.hyperlink and c_j.hyperlink.target:
                            link_cells.append(c_j)
                    if not link_cells:
                        continue
                    targets = sorted({str(c.hyperlink.target) for c in link_cells})
                    for raw_tgt in targets:
                        is_abs = _is_absolute_or_uri_link(raw_tgt)
                        resolved_ok = False
                        if not is_abs:
                            cand_p = (wb_path.parent / raw_tgt).resolve()
                            if cand_p.exists() and cand_p.is_file():
                                resolved_ok = True
                        if resolved_ok and not is_abs:
                            verified_ok_count += 1
                            continue

                        # Broken or non-portable absolute link -> try to locate matching proof in moved ledger
                        from urllib.parse import unquote

                        clean_name = Path(unquote(raw_tgt).replace("\\", "/").split("#", 1)[0]).name.lower()
                        candidates = list(proof_by_name.get(clean_name, ()))
                        if not candidates and norm_tid in proof_by_tx_id:
                            candidates = list(proof_by_tx_id[norm_tid])
                        # Prefer proof under the same account/year when multiple candidates exist
                        chosen: Optional[Path] = None
                        if len(candidates) == 1:
                            chosen = candidates[0]
                        elif len(candidates) > 1:
                            same_dir = [p for p in candidates if p.parent == (y_dir / "Transaction Evidence").resolve()]
                            if len(same_dir) == 1:
                                chosen = same_dir[0]

                        finding = {
                            "account_id": acc.account_id,
                            "workbook_rel": wb_rel,
                            "sheet_name": sn,
                            "transaction_id": norm_tid,
                            "original_link": raw_tgt,
                            "is_absolute_path": is_abs,
                            "reason": "non_portable_absolute_link" if is_abs else "broken_relative_link",
                            "relocated_target": paths.to_relative_posix(chosen) if chosen is not None else None,
                        }
                        findings.append(finding)

                        if repair and chosen is not None:
                            new_rel_link = paths.relative_hyperlink(wb_path, chosen)
                            for c_j in link_cells:
                                if str(c_j.hyperlink.target) == raw_tgt:
                                    c_j.hyperlink = new_rel_link
                                    wb_modified = True
                            repaired.append(
                                {
                                    "account_id": acc.account_id,
                                    "workbook_rel": wb_rel,
                                    "transaction_id": norm_tid,
                                    "old_link": raw_tgt,
                                    "new_link": new_rel_link,
                                    "resolved_proof": paths.to_relative_posix(chosen),
                                }
                            )
                        else:
                            unopenable_proofs.append(
                                {
                                    "account_id": acc.account_id,
                                    "workbook_rel": wb_rel,
                                    "sheet_name": sn,
                                    "transaction_id": norm_tid,
                                    "broken_link": raw_tgt,
                                    "reason": (
                                        "target_proof_missing_after_move"
                                        if chosen is None
                                        else "requires_approved_repair_to_rewrite_absolute_link"
                                    ),
                                }
                            )
            if wb_modified and repair:
                atomic_save_workbook(wb, wb_path)
                val_res = validate_workbook_formulas(wb_path)
                if not val_res.ok:
                    raise RuntimeError(f"Repaired workbook failed formula validation: {val_res.errors}")
        finally:
            wb.close()

        # Also update JSON sidecars when repair=True and a link was repaired
        if repair and repaired:
            ev_dir = y_dir / "Transaction Evidence"
            if ev_dir.exists():
                repaired_by_tid = {
                    r["transaction_id"]: r["resolved_proof"]
                    for r in repaired
                    if r["workbook_rel"] == wb_rel
                }
                for jp in sorted(ev_dir.glob("*.json")):
                    if jp.name.startswith("."):
                        continue
                    try:
                        jdata = json.loads(jp.read_text(encoding="utf-8"))
                    except Exception:
                        continue
                    jtid = normalize_tx_id(str(jdata.get("transaction_id") or ""))
                    if jtid in repaired_by_tid:
                        ev_blk = jdata.get("evidence")
                        if isinstance(ev_blk, dict):
                            ev_blk["html_proof_relative_path"] = repaired_by_tid[jtid]
                            atomic_write_json(jp, jdata)

    return {
        "ok": len(unopenable_proofs) == 0 and len(discover_errors) == 0,
        "repair_requested": repair,
        "verified_links_ok": verified_ok_count,
        "findings_count": len(findings),
        "repaired_count": len(repaired),
        "unopenable_count": len(unopenable_proofs),
        "findings": findings,
        "repaired": repaired,
        "unopenable_proofs": unopenable_proofs,
        "discover_errors": discover_errors,
    }


def recover_from_proof_and_json(
    paths: ProjectPaths,
    html_proof_path: Path,
    json_path: Optional[Path] = None,
    *,
    output_dir: Optional[Path] = None,
) -> Dict[str, Any]:
    """Verify offline extraction & restoration when only embedded HTML proof + derived JSON survive (Scenario 120).

    Explicitly verifies every embedded binary against its SHA-256 manifest and derived JSON hashes,
    optionally writes byte-exact restored original files into `output_dir`, reconstructs the
    transaction record from the derived JSON (if provided), and discloses BOTH what IS recoverable
    offline and what CANNOT be recovered without the canonical workbook / Account Registry.
    """
    proof_p = paths.resolve_relative(html_proof_path) if not html_proof_path.is_absolute() else html_proof_path
    proof_verify = verify_html_proof(proof_p)
    if not proof_verify["ok"]:
        return {
            "ok": False,
            "errors": list(proof_verify["errors"]),
            "html_proof": str(proof_p),
            "extracted_files": [],
            "reconstructed_transaction": None,
            "recovery_disclosure": {
                "recoverable": [],
                "not_recoverable_without_workbook": [
                    "HTML proof integrity check failed; embedded originals cannot be trusted."
                ],
            },
        }

    manifest = read_html_proof_manifest(proof_p)
    embedded = extract_embedded_files(proof_p)
    errors: List[str] = []
    extracted_summary: List[Dict[str, Any]] = []

    if output_dir is not None:
        output_dir.mkdir(parents=True, exist_ok=True)

    for item in embedded:
        restored_path: Optional[str] = None
        if output_dir is not None:
            safe_name = Path(item["standardized_filename"] or item["original_filename"]).name
            out_file = output_dir / safe_name
            out_file.write_bytes(item["bytes"])
            if sha256_file(out_file) != item["actual_sha256"]:
                errors.append(f"Extracted file '{safe_name}' failed post-write SHA-256 verification.")
            restored_path = str(out_file)
        extracted_summary.append(
            {
                "sequence": item["sequence"],
                "evidence_type": item["evidence_type"],
                "original_filename": item["original_filename"],
                "standardized_filename": item["standardized_filename"],
                "mime_type": item["mime_type"],
                "size_bytes": len(item["bytes"]),
                "sha256": item["actual_sha256"],
                "sha256_verified": item["actual_sha256"] == item["expected_sha256"],
                "restored_file_path": restored_path,
            }
        )

    reconstructed_tx: Optional[Dict[str, Any]] = None
    json_cross_check_ok: Optional[bool] = None
    if json_path is not None:
        jp = paths.resolve_relative(json_path) if not json_path.is_absolute() else json_path
        if not jp.exists():
            errors.append(f"Derived JSON sidecar missing: {jp}")
        else:
            raw_j = json.loads(jp.read_text(encoding="utf-8"))
            tx_rec = deserialize_transaction(raw_j)
            reconstructed_tx = {
                "transaction_id": tx_rec.transaction_id,
                "account_id": tx_rec.account_id,
                "account_display_name": tx_rec.account_display_name,
                "currency": tx_rec.currency,
                "transaction_type": tx_rec.transaction_type,
                "local_date": tx_rec.local_date.isoformat(),
                "local_time": tx_rec.observed_time_iso(),
                "verified_total": money_str(tx_rec.verified_total, currency=tx_rec.currency),
                "balance_before": money_str(tx_rec.balance_before, currency=tx_rec.currency),
                "balance_after": money_str(tx_rec.balance_after, currency=tx_rec.currency),
                "item_count": len(tx_rec.items),
                "obligation_count": len(tx_rec.obligations),
            }
            # Cross-check manifest against derived JSON
            if not tx_ids_equivalent(str(manifest.get("transaction_id") or ""), tx_rec.transaction_id):
                errors.append(
                    f"Transaction ID mismatch between HTML proof ({manifest.get('transaction_id')}) "
                    f"and derived JSON ({tx_rec.transaction_id})."
                )
            if tx_rec.html_proof_sha256 and tx_rec.html_proof_sha256 != proof_verify["html_sha256"]:
                errors.append(
                    f"HTML proof SHA-256 mismatch vs derived JSON: "
                    f"JSON={tx_rec.html_proof_sha256[:12]}..., actual={proof_verify['html_sha256'][:12]}..."
                )
            emb_by_std = {it["standardized_filename"]: it["actual_sha256"] for it in embedded}
            for ev in tx_rec.evidence:
                if ev.standardized_filename not in emb_by_std:
                    errors.append(f"JSON evidence file '{ev.standardized_filename}' missing from HTML proof.")
                elif ev.sha256 and emb_by_std[ev.standardized_filename] != ev.sha256:
                    errors.append(
                        f"Evidence SHA-256 mismatch for '{ev.standardized_filename}': "
                        f"JSON={ev.sha256[:12]}..., HTML={emb_by_std[ev.standardized_filename][:12]}..."
                    )
            json_cross_check_ok = len(errors) == 0

    recoverable_items = [
        f"Byte-exact original evidence files ({len(extracted_summary)} file(s)) verified offline via SHA-256.",
        "Embedded HTML proof manifest metadata (transaction_id, account_id, date, time, country, currency, verified_total).",
    ]
    if reconstructed_tx is not None:
        recoverable_items.append(
            "Derived JSON financial details (items, categories, taxes, balances, obligations, OCR verification, approval metadata)."
        )

    not_recoverable = [
        "Other transactions, running-balance chain, and Excel formulas across the rest of the account workbook (requires canonical .xlsx or full backup).",
        "Global Account Registry number reservations, retired IDs, and other accounts' balances (requires Account Registry.xlsx).",
        "Unembedded external files or manual Excel-only edits never synced to the derived JSON sidecar.",
    ]
    if reconstructed_tx is None:
        not_recoverable.insert(
            0,
            "Line-item breakdown, categories, taxes, obligations, and balance before/after (no derived JSON sidecar provided).",
        )

    return {
        "ok": len(errors) == 0,
        "offline_verified": True,
        "html_proof": str(proof_p),
        "html_sha256": proof_verify["html_sha256"],
        "manifest_transaction_id": manifest.get("transaction_id"),
        "manifest_account_id": manifest.get("account_id"),
        "json_cross_check_ok": json_cross_check_ok,
        "extracted_files": extracted_summary,
        "reconstructed_transaction": reconstructed_tx,
        "recovery_disclosure": {
            "recoverable": recoverable_items,
            "not_recoverable_without_workbook": not_recoverable,
        },
        "errors": errors,
    }
