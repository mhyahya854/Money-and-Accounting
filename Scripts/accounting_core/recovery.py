"""Crash-safe temporary rollback, concurrency locking, atomic checkpoints, and recovery.

Audit Round 1 fixes (Sections 2, 8, 13):
- All checkpoint & rollback paths stored as portable PROJECT-RELATIVE POSIX paths (zero
  unnecessary absolute paths!).
- Atomic checkpoint writes (`os.replace`) so checkpoints themselves survive power loss.
- Fine-grained stages covering EVERY mutating boundary:
  RENAMING, RESERVED, DISCOVERED, STAGED, HTML_GENERATED, PRIMARY_COMMITTED,
  COUNTERPARTY_COMMITTED, SETTLEMENTS_UPDATED, JSON_WRITTEN, SYNCHRONIZED,
  EVIDENCE_APPROVED, DELETING_RAW, CLEANING_TEMP, COMPLETED.
- NEVER deletes temporary rollback copies or checkpoints when rollback encounters ANY error!
- NEVER rolls back / deletes a finalized HTML proof if any original raw file was ALREADY deleted!
- Discovers committed transactions directly from CANONICAL EXCEL workbooks (not JSON!).
- Strict N-1 corruption handling: if preceding transaction N-1 fails verification, investigates
  the full corrupted sequence and HALTS recovery (`ok=False, halt_required=True`) instead of
  proceeding past known corruption!
"""

from __future__ import annotations

import json
import os
import shutil
import uuid
from datetime import datetime
from pathlib import Path
from typing import Any, Dict, List, Optional

from .excel_engine import (
    parse_canonical_workbook,
    read_canonical_workbook_summary,
    sanitize_sheet_title,
)
from .formula_eval import validate_workbook_formulas
from .html_proof import sha256_file, verify_html_proof
from .json_records import atomic_write_text, find_json_for_tx_id, read_transaction_json
from .money import quantize_money
from .numbering import parse_canonical_tx_number
from .paths import ProjectPaths
from .registry import AccountRegistry

CHECKPOINT_STAGES = [
    "RENAMING",
    "RESERVED",
    "DISCOVERED",
    "STAGED",
    "HTML_GENERATED",
    "PRIMARY_COMMITTED",
    "COUNTERPARTY_COMMITTED",
    "SETTLEMENTS_UPDATED",
    "JSON_WRITTEN",
    "SYNCHRONIZED",
    "EVIDENCE_APPROVED",
    "DELETING_RAW",
    "CLEANING_TEMP",
    "COMPLETED",
]


class ConcurrencyLockError(RuntimeError):
    """Raised when another instance of Raw.py or Transaction.py holds the execution lock."""


class ExecutionLock:
    """File-based mutual exclusion lock in `Scripts/Z-Temporary/.execution.lock`."""

    def __init__(self, temp_dir: Path, owner_script: str):
        self.temp_dir = temp_dir
        self.lock_path = temp_dir / ".execution.lock"
        self.owner_script = owner_script
        self._acquired = False

    @staticmethod
    def _is_pid_running(pid: int) -> bool:
        if pid <= 0:
            return False
        try:
            os.kill(pid, 0)
            return True
        except PermissionError:
            return True
        except OSError:
            return False

    def acquire(self) -> None:
        self.temp_dir.mkdir(parents=True, exist_ok=True)
        if self.lock_path.exists():
            try:
                info = json.loads(self.lock_path.read_text(encoding="utf-8"))
                old_pid = int(info.get("pid", 0))
                if old_pid and old_pid != os.getpid() and self._is_pid_running(old_pid):
                    raise ConcurrencyLockError(
                        f"Another process ({info.get('script')} PID {old_pid}) is currently modifying "
                        f"Money and Accounting records (lock: {self.lock_path})."
                    )
            except ConcurrencyLockError:
                raise
            except Exception:
                pass

        payload = {
            "pid": os.getpid(),
            "script": self.owner_script,
            "acquired_at": datetime.now().isoformat(timespec="seconds"),
        }
        atomic_write_text(self.lock_path, json.dumps(payload, indent=2) + "\n")
        self._acquired = True

    def release(self) -> None:
        if self._acquired:
            try:
                self.lock_path.unlink(missing_ok=True)
            except OSError:
                pass
            self._acquired = False

    def __enter__(self) -> "ExecutionLock":
        self.acquire()
        return self

    def __exit__(self, exc_type, exc, tb) -> None:
        self.release()


class TemporaryRollbackSession:
    """Crash-surviving temporary rollback copies & atomic JSON checkpoints in `Scripts/Z-Temporary/`."""

    def __init__(self, paths: ProjectPaths, tx_id: str, account_id: str):
        self.paths = paths
        self.tx_id = tx_id
        self.account_id = account_id
        self.session_id = f"tx_{tx_id}_{uuid.uuid4().hex[:8]}"
        self.session_dir = paths.temporary_dir / f"rollback_{self.session_id}"
        self.checkpoint_path = paths.temporary_dir / f"checkpoint_{tx_id}.json"
        self.manifest_files: List[Dict[str, Any]] = []
        self.created_paths: List[str] = []  # portable relative POSIX paths
        self.deleted_raw_files: List[str] = []  # portable relative POSIX paths
        self.html_proof_rel_path: Optional[str] = None
        self.stage: str = "DISCOVERED"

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
            backup_name = f"{len(self.manifest_files):02d}_{abs_target.name}"
            backup_path = self.session_dir / backup_name
            shutil.copy2(abs_target, backup_path)
            self.manifest_files.append(
                {
                    "target_rel": rel_target,
                    "backup_rel": self.paths.to_relative_posix(backup_path),
                    "existed": True,
                    "original_sha256": sha256_file(abs_target),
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

    def register_created_file(self, path: Path, is_html_proof: bool = False) -> None:
        rel = self.paths.to_relative_posix(path)
        if rel not in self.created_paths:
            self.created_paths.append(rel)
        if is_html_proof:
            self.html_proof_rel_path = rel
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
        existing: Dict[str, Any] = {}
        if self.checkpoint_path.exists():
            try:
                existing = json.loads(self.checkpoint_path.read_text(encoding="utf-8"))
            except Exception:
                existing = {}
        data = {
            **existing,
            "session_id": self.session_id,
            "transaction_id": self.tx_id,
            "account_id": self.account_id,
            "stage": self.stage,
            "updated_at": datetime.now().isoformat(timespec="seconds"),
            "session_dir_rel": self.paths.to_relative_posix(self.session_dir),
            "snapshots": self.manifest_files,
            "created_paths": self.created_paths,
            "html_proof_rel_path": self.html_proof_rel_path,
            "deleted_raw_files": self.deleted_raw_files,
        }
        if extra_meta:
            data["meta"] = {**(existing.get("meta") or {}), **extra_meta}
        atomic_write_text(self.checkpoint_path, json.dumps(data, indent=2) + "\n")

    def rollback(self) -> Dict[str, Any]:
        """Restore snapshotted files cleanly.

        CRITICAL SAFETY INVARIANTS (Audit #8):
        1. If ANY original raw file was already deleted, NEVER delete its finalized HTML proof!
        2. If ANY rollback error occurs, RETAIN all remaining rollback copies and checkpoints
           intact so recovery information is NEVER destroyed!
        """
        result = rollback_from_checkpoint(self.paths, self.checkpoint_path)
        return result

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


def rollback_from_checkpoint(paths: ProjectPaths, checkpoint_path: Path) -> Dict[str, Any]:
    """Restore pre-transaction state cleanly from a persisted crash checkpoint.

    - NEVER destroys the only verified HTML proof if raw source files were already deleted!
    - NEVER cleans up rollback snapshots or checkpoint if ANY restore/remove error occurred!
    """
    data = json.loads(checkpoint_path.read_text(encoding="utf-8"))
    restored: List[str] = []
    removed: List[str] = []
    preserved_html: List[str] = []
    errors: List[str] = []

    deleted_raws = list(data.get("deleted_raw_files") or [])
    raw_meta_files = list((data.get("meta") or {}).get("raw_files_rel") or [])
    html_rel = data.get("html_proof_rel_path")

    # Determine whether ANY original raw file is already gone (either recorded deleted or missing on disk)
    raw_already_gone = bool(deleted_raws)
    if not raw_already_gone and raw_meta_files:
        for r_rel in raw_meta_files:
            if not _resolve_checkpoint_path(paths, r_rel).exists():
                raw_already_gone = True
                break

    for entry in reversed(data.get("snapshots") or []):
        t_key = entry.get("target_rel") or entry.get("target")
        b_key = entry.get("backup_rel") or entry.get("backup")
        target = _resolve_checkpoint_path(paths, t_key)
        try:
            if entry.get("existed"):
                if not b_key:
                    raise FileNotFoundError(f"Snapshot backup path missing for {t_key}")
                backup = _resolve_checkpoint_path(paths, b_key)
                if not backup.exists():
                    raise FileNotFoundError(f"Snapshot backup file missing: {b_key}")
                target.parent.mkdir(parents=True, exist_ok=True)
                shutil.copy2(backup, target)
                restored.append(paths.to_relative_posix(target))
            elif target.exists():
                target.unlink()
                removed.append(paths.to_relative_posix(target))
        except Exception as exc:
            errors.append(f"Failed restoring {t_key}: {exc}")

    if not errors:
        for cp_rel in reversed(data.get("created_paths") or []):
            p = _resolve_checkpoint_path(paths, cp_rel)
            # CRITICAL: Never delete finalized HTML proof if raw source evidence is already deleted!
            if html_rel and cp_rel == html_rel and raw_already_gone:
                preserved_html.append(cp_rel)
                continue
            try:
                if p.exists():
                    p.unlink()
                    removed.append(cp_rel)
            except Exception as exc:
                errors.append(f"Failed removing created file {cp_rel}: {exc}")

    if errors:
        # CRITICAL (Audit #8): NEVER destroy recovery files or checkpoint when rollback failed!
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

    # Only delete temporary rollback copies & checkpoint if rollback succeeded 100% cleanly!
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
    }


def _find_all_committed_transactions(
    paths: ProjectPaths, registry: AccountRegistry
) -> Dict[str, List[Dict[str, Any]]]:
    """Discover ALL committed transactions DIRECTLY from canonical account Excel workbooks (Audit #2)."""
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
                jp = find_json_for_tx_id(ev_dir, tx.transaction_id)
                found.setdefault(tx.transaction_id, []).append(
                    {
                        "tx": tx,
                        "account": acc,
                        "year": int(y_dir.name),
                        "json_path": jp,
                        "workbook_path": wb_path,
                    }
                )
    return found


def verify_transaction_integrity(
    paths: ProjectPaths,
    registry: AccountRegistry,
    tx_id: str,
    check_master: bool = True,
) -> Dict[str, Any]:
    """Read-only end-to-end verification anchored to canonical Excel."""
    errors: List[str] = []
    warnings: List[str] = []
    all_txs = _find_all_committed_transactions(paths, registry)
    entries = all_txs.get(tx_id)

    if not entries:
        return {
            "ok": False,
            "tx_id": tx_id,
            "errors": [f"Transaction '{tx_id}' not found in any canonical Excel workbook."],
            "warnings": [],
        }

    checked_accounts: List[str] = []
    for entry in entries:
        tx = entry["tx"]
        acc = entry["account"]
        year = entry["year"]
        wb_path: Path = entry["workbook_path"]
        jp: Optional[Path] = entry["json_path"]
        checked_accounts.append(acc.account_id)

        if not wb_path.exists():
            errors.append(f"Canonical workbook missing for {acc.display_name}: {wb_path}")
            continue

        formula_res = validate_workbook_formulas(wb_path)
        if not formula_res.ok:
            errors.append(f"Formula error in {wb_path.name}: {formula_res.errors}")

        summary = read_canonical_workbook_summary(wb_path)
        sheet_key = sanitize_sheet_title(tx.income_cycle)
        excel_rec = None
        for sh in summary["sheets"]:
            if sh["sheet_name"] == sheet_key:
                for rec in sh["transactions"]:
                    if rec["tx_id"] == tx_id:
                        excel_rec = rec
                        break

        if excel_rec is None:
            errors.append(
                f"Tx {tx_id} missing from canonical Excel {wb_path.name} sheet '{sheet_key}'."
            )
            continue

        if excel_rec["calculated_total"] != excel_rec["verified_total"]:
            errors.append(
                f"Tx {tx_id} ({acc.display_name}) Excel calculated_total ({excel_rec['calculated_total']}) "
                f"!= heading verified_total ({excel_rec['verified_total']})."
            )

        # Cross-check optional JSON sidecar against canonical Excel
        json_tx = None
        if jp is not None and jp.exists():
            try:
                json_tx = read_transaction_json(jp)
                if excel_rec["verified_total"] != f"{quantize_money(json_tx.verified_total):.2f}":
                    errors.append(
                        f"Tx {tx_id} ({acc.display_name}) verified_total mismatch: "
                        f"Excel={excel_rec['verified_total']} vs JSON={quantize_money(json_tx.verified_total):.2f}"
                    )
                if excel_rec["balance_after"] != f"{quantize_money(json_tx.balance_after):.2f}":
                    errors.append(
                        f"Tx {tx_id} ({acc.display_name}) balance_after mismatch: "
                        f"Excel={excel_rec['balance_after']} vs JSON={quantize_money(json_tx.balance_after):.2f}"
                    )
            except Exception as exc:
                errors.append(f"Tx {tx_id} ({acc.display_name}) corrupted JSON sidecar '{jp.name}': {exc}")
        else:
            warnings.append(
                f"Tx {tx_id} ({acc.display_name}) has no JSON sidecar (canonical Excel intact; run sync-master to regenerate JSON)."
            )

        # Verify finalized HTML proof & hyperlink if linked in Excel or JSON
        html_rel = tx.html_proof_relative_path or (json_tx.html_proof_relative_path if json_tx else None)
        expected_html_sha = json_tx.html_proof_sha256 if json_tx else None
        expected_hashes = (
            {ev.standardized_filename: ev.sha256 for ev in json_tx.evidence if ev.sha256}
            if json_tx
            else None
        )
        if html_rel:
            proof_path = paths.resolve_relative(html_rel)
            proof_res = verify_html_proof(
                proof_path,
                expected_source_hashes=expected_hashes or None,
                expected_html_sha256=expected_html_sha,
            )
            if not proof_res["ok"]:
                errors.extend([f"HTML proof ({proof_path.name}): {e}" for e in proof_res["errors"]])

            if excel_rec["proof_hyperlink"]:
                linked_target = (wb_path.parent / excel_rec["proof_hyperlink"]).resolve()
                if not linked_target.exists():
                    errors.append(
                        f"Broken Excel proof hyperlink in {wb_path.name} for Tx {tx_id}: "
                        f"{excel_rec['proof_hyperlink']}"
                    )
            else:
                errors.append(f"Tx {tx_id} has HTML proof but Excel proof cell has no hyperlink.")

        if check_master:
            master_path = paths.master_workbook(year)
            if not master_path.exists():
                errors.append(f"Master workbook missing for year {year}: {master_path}")
            else:
                m_summary = read_canonical_workbook_summary(master_path)
                found_in_master = any(
                    rec["tx_id"] == tx_id
                    for sh in m_summary["sheets"]
                    for rec in sh["transactions"]
                )
                if not found_in_master:
                    errors.append(f"Tx {tx_id} is missing from Master workbook {master_path.name}.")

    return {
        "ok": len(errors) == 0,
        "tx_id": tx_id,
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
) -> Dict[str, Any]:
    """Execute strict Section 28 & Audit #8 Interruption Recovery Protocol:

    1. Verify immediately preceding transaction N-1 FIRST.
    2. If N-1 fails verification, investigate earlier transactions to identify the full
       corrupted sequence AND HALT (`halt_required=True`, `ok=False`) — NEVER proceed
       with recovering N while known corruption in N-1 remains unresolved!
    3. Inspect exact stage across all mutating boundaries (`RENAMING` .. `CLEANING_TEMP`).
    4. If interrupted during `DELETING_RAW` (or after any raw file was deleted), NEVER
       roll back/destroy the verified HTML proof; instead complete cleanup/verification safely!
    5. Never duplicate committed transactions and never reuse permanent transaction IDs!
    """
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
        tx_id = str(cp.get("transaction_id") or "")
        stage = str(cp.get("stage") or "UNKNOWN")
        cp_file = paths.resolve_relative(cp["_checkpoint_file_rel"])
        interrupted_num = parse_canonical_tx_number(tx_id)

        # Step 1: Verify preceding completed transaction N-1 first; if invalid, map entire corrupted sequence!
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

        tx_check = verify_transaction_integrity(paths, registry, tx_id, check_master=True) if tx_id else {"ok": False}
        deleted_raws = list(cp.get("deleted_raw_files") or [])

        recommended_action = ""
        action_result: Optional[Dict[str, Any]] = None

        if corrupted_prior:
            # AUDIT #8: NEVER proceed past known corruption in N-1 just because N-2 was healthy!
            overall_ok = False
            halt_required = True
            recommended_action = (
                f"HALT: Preceding transaction(s) {corrupted_prior} failed integrity verification "
                f"(earliest healthy anchor below corruption: {verified_anchor or 'NONE'}). "
                f"Resolve corruption in {corrupted_prior} before recovering interrupted Tx '{tx_id}'."
            )
        elif stage in ("DELETING_RAW", "CLEANING_TEMP") or deleted_raws:
            # CRITICAL: Raw evidence already partially/fully deleted -> NEVER roll back HTML proof!
            recommended_action = (
                f"Interrupted at post-deletion stage '{stage}' (deleted raw files: {deleted_raws}). "
                "Preserving finalized HTML proof unconditionally; verify committed transaction and clean temp files only."
            )
            if auto_rollback_incomplete and tx_check["ok"]:
                session_dir_key = cp.get("session_dir_rel") or cp.get("session_dir")
                if session_dir_key:
                    shutil.rmtree(_resolve_checkpoint_path(paths, session_dir_key), ignore_errors=True)
                cp_file.unlink(missing_ok=True)
                action_result = {
                    "ok": True,
                    "action": "completed_cleanup_preserving_finalized_evidence",
                    "tx_verified": True,
                }
            elif not tx_check["ok"]:
                overall_ok = False
                halt_required = True
        elif stage in (
            "RENAMING",
            "RESERVED",
            "DISCOVERED",
            "STAGED",
            "HTML_GENERATED",
            "PRIMARY_COMMITTED",
            "COUNTERPARTY_COMMITTED",
            "SETTLEMENTS_UPDATED",
            "JSON_WRITTEN",
        ):
            recommended_action = (
                f"Interrupted at stage '{stage}'. Safe to roll back partial state using temporary "
                f"snapshots (retiring ID '{tx_id}' without reuse) and re-stage cleanly."
            )
            if auto_rollback_incomplete:
                action_result = rollback_from_checkpoint(paths, cp_file)
                if not action_result["ok"]:
                    overall_ok = False
                    halt_required = True
                elif tx_id:
                    registry.mark_reservation_status(tx_id, "ROLLED_BACK_ID_RETIRED")
        elif stage in ("SYNCHRONIZED", "EVIDENCE_APPROVED"):
            if tx_check["ok"]:
                recommended_action = (
                    f"Transaction '{tx_id}' is already committed, synchronized, and verified. "
                    "Do NOT re-commit (prevents duplicates). Finalize pending evidence approval or temp cleanup."
                )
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
        else:
            recommended_action = f"Corrupted or unrecognized checkpoint stage '{stage}'; manual inspection required."
            overall_ok = False
            halt_required = True

        reports.append(
            {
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
