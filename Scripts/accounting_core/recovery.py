"""Crash-safe temporary rollback, concurrency locking, JSON checkpoints, and recovery.

Implements Sections 28 & 29:
- Zero permanent internal backups (Digital Brain has external backup strategy).
- Only temporary rollback copies and JSON checkpoints inside `Scripts/Z-Temporary/` during execution.
- Temporary rollback copies survive unexpected shutdowns / power loss and are automatically deleted
  only after successful completion and final read-only verification.
- Interruption Recovery: When recovering interrupted Transaction N, ALWAYS verifies Transaction N-1
  first (and walks backward if N-1 is invalid) before inspecting/recovering Transaction N.
"""

from __future__ import annotations

import json
import os
import shutil
import uuid
from datetime import datetime
from pathlib import Path
from typing import Any, Dict, List, Optional

from .excel_engine import read_canonical_workbook_summary, sanitize_sheet_title
from .formula_eval import validate_workbook_formulas
from .html_proof import sha256_file, verify_html_proof
from .json_records import list_account_transaction_jsons, read_transaction_json
from .money import quantize_money
from .numbering import parse_canonical_tx_number
from .paths import ProjectPaths
from .registry import AccountRegistry

CHECKPOINT_STAGES = [
    "DISCOVERED",
    "STAGED",
    "COMMITTED",
    "SYNCHRONIZED",
    "EVIDENCE_APPROVED",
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
                # Stale/corrupted lock file from power loss; clean up safely
                pass

        payload = {
            "pid": os.getpid(),
            "script": self.owner_script,
            "acquired_at": datetime.now().isoformat(timespec="seconds"),
        }
        self.lock_path.write_text(json.dumps(payload, indent=2), encoding="utf-8")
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
    """Manages temporary pre-mutation rollback copies & JSON checkpoints in `Scripts/Z-Temporary/`."""

    def __init__(self, paths: ProjectPaths, tx_id: str, account_id: str):
        self.paths = paths
        self.tx_id = tx_id
        self.account_id = account_id
        self.session_id = f"tx_{tx_id}_{uuid.uuid4().hex[:8]}"
        self.session_dir = paths.temporary_dir / f"rollback_{self.session_id}"
        self.checkpoint_path = paths.temporary_dir / f"checkpoint_{tx_id}.json"
        self.manifest_files: List[Dict[str, Any]] = []
        self.created_paths: List[str] = []
        self.stage: str = "DISCOVERED"

    def start(self, extra_meta: Optional[Dict[str, Any]] = None) -> None:
        self.paths.temporary_dir.mkdir(parents=True, exist_ok=True)
        self.session_dir.mkdir(parents=True, exist_ok=True)
        self.update_stage("DISCOVERED", extra_meta=extra_meta)

    def snapshot_existing_file(self, target_path: Path) -> None:
        """Create a temporary rollback copy of a file before modifying it."""
        abs_target = target_path.resolve()
        # Avoid duplicate snapshots of same target in one session
        for entry in self.manifest_files:
            if entry["target"] == str(abs_target):
                return
        if abs_target.exists():
            backup_name = f"{len(self.manifest_files):02d}_{abs_target.name}"
            backup_path = self.session_dir / backup_name
            shutil.copy2(abs_target, backup_path)
            self.manifest_files.append(
                {
                    "target": str(abs_target),
                    "backup": str(backup_path),
                    "existed": True,
                    "original_sha256": sha256_file(abs_target),
                }
            )
        else:
            self.manifest_files.append(
                {
                    "target": str(abs_target),
                    "backup": None,
                    "existed": False,
                    "original_sha256": None,
                }
            )
        self._write_checkpoint()

    def register_created_file(self, path: Path) -> None:
        s = str(path.resolve())
        if s not in self.created_paths:
            self.created_paths.append(s)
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
            "session_dir": str(self.session_dir),
            "snapshots": self.manifest_files,
            "created_paths": self.created_paths,
        }
        if extra_meta:
            data["meta"] = {**(existing.get("meta") or {}), **extra_meta}
        self.checkpoint_path.write_text(json.dumps(data, indent=2), encoding="utf-8")

    def rollback(self) -> Dict[str, Any]:
        """Restore all snapshotted files and remove newly created staging artifacts."""
        restored: List[str] = []
        removed: List[str] = []
        errors: List[str] = []

        # Restore pre-existing modified files
        for entry in reversed(self.manifest_files):
            target = Path(entry["target"])
            try:
                if entry["existed"] and entry["backup"] and Path(entry["backup"]).exists():
                    target.parent.mkdir(parents=True, exist_ok=True)
                    shutil.copy2(entry["backup"], target)
                    restored.append(str(target))
                elif not entry["existed"] and target.exists():
                    target.unlink()
                    removed.append(str(target))
            except Exception as exc:
                errors.append(f"Rollback error for {target}: {exc}")

        # Remove newly created files that were not finalized prior to rollback
        for cp in reversed(self.created_paths):
            p = Path(cp)
            try:
                if p.exists():
                    p.unlink()
                    removed.append(cp)
            except Exception as exc:
                errors.append(f"Rollback remove error for {cp}: {exc}")

        self.cleanup()
        return {"ok": len(errors) == 0, "restored": restored, "removed": removed, "errors": errors}

    def cleanup(self) -> None:
        """Delete temporary rollback copies and checkpoint after verified completion or rollback."""
        if self.session_dir.exists():
            shutil.rmtree(self.session_dir, ignore_errors=True)
        try:
            self.checkpoint_path.unlink(missing_ok=True)
        except OSError:
            pass


def _find_all_committed_transactions(
    paths: ProjectPaths, registry: AccountRegistry
) -> Dict[str, List[Dict[str, Any]]]:
    """Return map of tx_id -> list of committed account/json/workbook records."""
    found: Dict[str, List[Dict[str, Any]]] = {}
    for acc in registry.list_accounts(include_closed=True):
        acc_dir = paths.account_folder(acc.relative_folder)
        if not acc_dir.exists():
            continue
        for y_dir in sorted(p for p in acc_dir.iterdir() if p.is_dir() and p.name.isdigit()):
            ev_dir = y_dir / "Transaction Evidence"
            wb_path = y_dir / f"{y_dir.name}.xlsx"
            for jp in list_account_transaction_jsons(ev_dir):
                tx = read_transaction_json(jp)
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
    """Read-only end-to-end verification of a completed transaction (Section 28).

    Checks:
    1. Canonical Excel record exists & formulas evaluate cleanly with zero errors.
    2. Account balance continuity & exact match between Excel and JSON sidecar.
    3. HTML proof exists in expected account/year/Transaction Evidence folder,
       matches stored SHA-256 (immutability), passes offline self-containment &
       byte-exact extraction checksums.
    4. Excel hyperlink resolves cleanly to the finalized HTML proof.
    5. Master workbook contains the transaction cleanly (when `check_master=True`).
    """
    errors: List[str] = []
    warnings: List[str] = []
    all_txs = _find_all_committed_transactions(paths, registry)
    entries = all_txs.get(tx_id)

    if not entries:
        return {
            "ok": False,
            "tx_id": tx_id,
            "errors": [f"Transaction '{tx_id}' not found in any canonical account folder."],
            "warnings": [],
        }

    checked_accounts: List[str] = []
    for entry in entries:
        tx = entry["tx"]
        acc = entry["account"]
        year = entry["year"]
        wb_path: Path = entry["workbook_path"]
        checked_accounts.append(acc.account_id)

        # 1. Canonical workbook & formulas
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

        # 2. Excel vs JSON balance & total consistency
        if excel_rec["verified_total"] != f"{quantize_money(tx.verified_total):.2f}":
            errors.append(
                f"Tx {tx_id} ({acc.display_name}) verified_total mismatch: "
                f"Excel={excel_rec['verified_total']} vs JSON={quantize_money(tx.verified_total):.2f}"
            )
        if excel_rec["calculated_total"] != excel_rec["verified_total"]:
            errors.append(
                f"Tx {tx_id} ({acc.display_name}) Excel calculated_total ({excel_rec['calculated_total']}) "
                f"!= heading verified_total ({excel_rec['verified_total']})."
            )
        if excel_rec["balance_after"] != f"{quantize_money(tx.balance_after):.2f}":
            errors.append(
                f"Tx {tx_id} ({acc.display_name}) balance_after mismatch: "
                f"Excel={excel_rec['balance_after']} vs JSON={quantize_money(tx.balance_after):.2f}"
            )

        # 3. HTML Proof placement, immutability, offline extraction, & Excel hyperlink
        if tx.html_proof_relative_path:
            proof_path = paths.resolve_relative(tx.html_proof_relative_path)
            expected_hashes = {
                ev.standardized_filename: ev.sha256 for ev in tx.evidence if ev.sha256
            }
            proof_res = verify_html_proof(
                proof_path,
                expected_source_hashes=expected_hashes or None,
                expected_html_sha256=tx.html_proof_sha256,
            )
            if not proof_res["ok"]:
                errors.extend([f"HTML proof ({proof_path.name}): {e}" for e in proof_res["errors"]])

            # Verify hyperlink in Excel resolves cleanly
            if excel_rec["proof_hyperlink"]:
                linked_target = (wb_path.parent / excel_rec["proof_hyperlink"]).resolve()
                if not linked_target.exists():
                    errors.append(
                        f"Broken Excel proof hyperlink in {wb_path.name} for Tx {tx_id}: "
                        f"{excel_rec['proof_hyperlink']}"
                    )
            else:
                errors.append(f"Tx {tx_id} has HTML proof but Excel proof cell has no hyperlink.")

        # 4. Master workbook verification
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
    """Return all incomplete transaction checkpoints currently in `Scripts/Z-Temporary/`."""
    if not paths.temporary_dir.exists():
        return []
    pending: List[Dict[str, Any]] = []
    for cp in sorted(paths.temporary_dir.glob("checkpoint_*.json")):
        try:
            data = json.loads(cp.read_text(encoding="utf-8"))
            if data.get("stage") != "COMPLETED":
                data["_checkpoint_file"] = str(cp)
                pending.append(data)
        except Exception as exc:
            pending.append(
                {
                    "_checkpoint_file": str(cp),
                    "stage": "CORRUPTED",
                    "error": f"Unreadable checkpoint JSON: {exc}",
                }
            )
    return pending


def rollback_from_checkpoint(checkpoint_path: Path) -> Dict[str, Any]:
    """Restore pre-transaction state cleanly from a persisted crash checkpoint."""
    data = json.loads(checkpoint_path.read_text(encoding="utf-8"))
    restored: List[str] = []
    removed: List[str] = []
    errors: List[str] = []

    for entry in reversed(data.get("snapshots") or []):
        target = Path(entry["target"])
        try:
            if entry.get("existed") and entry.get("backup") and Path(entry["backup"]).exists():
                target.parent.mkdir(parents=True, exist_ok=True)
                shutil.copy2(entry["backup"], target)
                restored.append(str(target))
            elif not entry.get("existed") and target.exists():
                target.unlink()
                removed.append(str(target))
        except Exception as exc:
            errors.append(f"Failed restoring {target}: {exc}")

    for cp_file in reversed(data.get("created_paths") or []):
        p = Path(cp_file)
        try:
            if p.exists():
                p.unlink()
                removed.append(cp_file)
        except Exception as exc:
            errors.append(f"Failed removing created file {cp_file}: {exc}")

    session_dir = data.get("session_dir")
    if session_dir and Path(session_dir).exists():
        shutil.rmtree(session_dir, ignore_errors=True)
    try:
        checkpoint_path.unlink(missing_ok=True)
    except OSError:
        pass

    return {"ok": len(errors) == 0, "restored": restored, "removed": removed, "errors": errors}


def inspect_and_recover_interruption(
    paths: ProjectPaths,
    registry: AccountRegistry,
    auto_rollback_incomplete: bool = False,
) -> Dict[str, Any]:
    """Execute exact Section 28 Interruption Recovery protocol:

    1. Locate interrupted Transaction N in `Scripts/Z-Temporary/`.
    2. Do NOT immediately trust N. First verify Transaction N-1 (and walk backward to N-2, ...
       if N-1 fails) until a valid recovery anchor is proven.
    3. Inspect N's exact checkpoint stage (`DISCOVERED`, `STAGED`, `COMMITTED`, `SYNCHRONIZED`,
       `EVIDENCE_APPROVED`) and determine safe recovery or rollback without duplicating records
       or reusing transaction numbers.
    """
    pending = list_pending_checkpoints(paths)
    if not pending:
        return {"ok": True, "interrupted_found": False, "reports": []}

    all_committed = _find_all_committed_transactions(paths, registry)
    committed_nums = sorted(
        (parse_canonical_tx_number(tid), tid)
        for tid in all_committed
        if parse_canonical_tx_number(tid) is not None
    )

    reports: List[Dict[str, Any]] = []
    overall_ok = True

    for cp in pending:
        tx_id = str(cp.get("transaction_id") or "")
        stage = str(cp.get("stage") or "UNKNOWN")
        cp_file = Path(cp["_checkpoint_file"])
        interrupted_num = parse_canonical_tx_number(tx_id)

        # Step 1: Verify preceding completed transaction N-1 first (walk backward if invalid!)
        prior_checks: List[Dict[str, Any]] = []
        verified_anchor: Optional[str] = None
        if interrupted_num is not None:
            earlier = [tid for num, tid in committed_nums if num is not None and num < interrupted_num]
            for prev_tid in reversed(earlier):
                res = verify_transaction_integrity(paths, registry, prev_tid, check_master=True)
                prior_checks.append(res)
                if res["ok"]:
                    verified_anchor = prev_tid
                    break
                else:
                    overall_ok = False

        # Step 2: Inspect interrupted transaction N
        tx_check = verify_transaction_integrity(paths, registry, tx_id, check_master=True) if tx_id else {"ok": False}

        recommended_action = ""
        action_result: Optional[Dict[str, Any]] = None

        if verified_anchor is None and prior_checks:
            recommended_action = (
                "HALT: Preceding completed transactions failed integrity verification. "
                "Investigate earlier records before recovering this transaction."
            )
            overall_ok = False
        elif stage in ("DISCOVERED", "STAGED", "COMMITTED"):
            recommended_action = (
                f"Interrupted at stage '{stage}'. Safe to roll back partial state using temporary "
                f"snapshots (retiring/preserving ID '{tx_id}' without reuse) and re-stage cleanly."
            )
            if auto_rollback_incomplete:
                action_result = rollback_from_checkpoint(cp_file)
                if tx_id:
                    registry.mark_reservation_status(tx_id, "ROLLED_BACK_ID_RETIRED")
        elif stage in ("SYNCHRONIZED", "EVIDENCE_APPROVED"):
            if tx_check["ok"]:
                recommended_action = (
                    f"Transaction '{tx_id}' is already fully committed, synchronized, and verified. "
                    "Only final evidence approval / raw-file cleanup remains (do NOT re-commit)."
                )
            else:
                recommended_action = (
                    f"Transaction '{tx_id}' reached '{stage}' but failed integrity checks: "
                    f"{tx_check.get('errors')}. Safe rollback or manual inspection required."
                )
                if auto_rollback_incomplete:
                    action_result = rollback_from_checkpoint(cp_file)
        else:
            recommended_action = f"Corrupted or unrecognized checkpoint stage '{stage}'; inspect manually."
            overall_ok = False

        reports.append(
            {
                "interrupted_tx_id": tx_id,
                "stage": stage,
                "checkpoint_file": str(cp_file),
                "verified_prior_anchor": verified_anchor,
                "prior_verification_checks": prior_checks,
                "interrupted_tx_integrity": tx_check,
                "recommended_action": recommended_action,
                "action_result": action_result,
            }
        )

    return {
        "ok": overall_ok,
        "interrupted_found": True,
        "reports": reports,
    }
