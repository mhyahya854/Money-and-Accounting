"""Single Centralized, Journaled 13-Step Validated Raw Evidence Deletion & Delayed Cleanup (`evidence_cleanup.py`).

Audit Round 2 upgrades (Section 6 — Correct Delayed Evidence Deletion Recovery):
- Dedicated persistent cleanup journal (`Z-Temporary/cleanup_journal_<tx>_<acc>_<appr>.json`)
  persisted atomically BEFORE deleting any approved raw file and updated per file (`PENDING` ->
  `DELETING` -> `DELETED`).
- Performs ALL accounting, canonical HTML ownership, JSON reconciliation, and file-hash checks
  INSIDE `ExecutionLock` (eliminating TOCTOU concurrency windows).
- Verifies finalized HTML proof belongs to the EXACT canonical transaction and account in
  canonical Excel (never accepts an independently supplied HTML path merely because bytes match).
- Reconciles missing or corrupted transaction JSON from canonical Excel + immutable HTML proof
  BEFORE destructive cleanup.
- Safe idempotent crash recovery (`resume_evidence_cleanup` & `inspect_cleanup_journal_state`)
  distinguishing:
  - `already_deleted`
  - `present_unchanged`
  - `present_changed`
  - `unexpectedly_missing`
  - `html_changed`
  - `awaiting_renewed_approval`
- Never recommits the accounting transaction, never modifies or deletes finalized HTML, and
  never discards approval or journal records until final cleanup verification succeeds!
"""

from __future__ import annotations

import json
import os
from datetime import datetime
from pathlib import Path
from typing import Any, Callable, Dict, List, Optional, Tuple

from .approvals import load_deletion_approval, mark_approval_consumed
from .excel_engine import parse_canonical_workbook
from .html_proof import extract_embedded_files, sha256_file, verify_html_proof
from .json_records import (
    find_json_for_tx_id,
    merge_and_sync_json_from_excel,
    read_transaction_json,
    write_transaction_json,
)
from .locking import ExecutionLock
from .numbering import normalize_tx_id, tx_ids_equivalent
from .paths import (
    ProjectPaths,
    atomic_write_json,
    discover_account_workbooks,
    is_symlink_or_junction,
    validate_safe_id_token,
)
from .recovery import (
    TemporaryRollbackSession,
    assert_no_unresolved_recovery_state,
    scan_canonical_workbooks,
    verify_transaction_integrity,
)
from .registry import AccountRegistry, CanonicalIntegrityError


class UnsafeDeletionPathError(PermissionError):
    """Raised when a target deletion path escapes Z-Raw or uses symlinks/junctions/traversal."""


class CleanupRecoveryAnomalyError(RuntimeError):
    """Raised when cleanup or resume detects changed files, changed HTML, or unexpectedly missing files."""

    def __init__(self, message: str, classification: Dict[str, Any]):
        super().__init__(message)
        self.classification = classification


class ExternalBackupPrerequisiteError(PermissionError):
    """Raised when irreversible raw evidence deletion lacks a verified external backup copy."""


def resolve_external_backup_root(
    paths: ProjectPaths,
    registry: AccountRegistry,
    explicit_backup_root: Optional[str | Path] = None,
) -> Optional[Path]:
    """Resolve the configured external backup root (CLI arg > env var > Account Registry state)."""
    raw: Optional[str] = None
    if explicit_backup_root is not None and str(explicit_backup_root).strip():
        raw = str(explicit_backup_root).strip()
    elif os.environ.get("MONEY_ACCOUNTING_EXTERNAL_BACKUP_ROOT", "").strip():
        raw = os.environ["MONEY_ACCOUNTING_EXTERNAL_BACKUP_ROOT"].strip()
    else:
        reg_val = registry.get_state("External Backup Root", "").strip()
        if reg_val:
            raw = reg_val
    if not raw:
        return None
    if "\x00" in raw:
        raise ExternalBackupPrerequisiteError("Invalid NUL byte in external backup root path.")
    return Path(raw).expanduser()


def verify_external_backup_copy(
    paths: ProjectPaths,
    html_rel: str,
    expected_html_sha256: str,
    backup_root: Path,
    *,
    expected_tx_id: Optional[str] = None,
    expected_account_ids: Optional[List[str]] = None,
) -> Dict[str, Any]:
    """Verify an independent, readable, hash-matched copy of the finalized HTML proof exists
    outside the project directory before irreversible raw-evidence deletion is permitted.
    """
    if not backup_root.exists() or not backup_root.is_dir():
        raise ExternalBackupPrerequisiteError(
            f"EXTERNAL BACKUP UNAVAILABLE: Configured backup root '{backup_root}' does not exist "
            "or is disconnected. Reconnect external backup media and sync before deleting raw evidence."
        )
    if is_symlink_or_junction(backup_root):
        raise ExternalBackupPrerequisiteError(
            f"EXTERNAL BACKUP INVALID: Backup root '{backup_root}' must be a real directory, not a symlink/junction."
        )

    root_res = paths.root.resolve()
    backup_res = backup_root.resolve()
    if backup_res == root_res or backup_res.is_relative_to(root_res) or root_res.is_relative_to(backup_res):
        raise ExternalBackupPrerequisiteError(
            f"EXTERNAL BACKUP INVALID: Backup root '{backup_res}' overlaps project root '{root_res}'. "
            "Backup copy must live outside the project directory."
        )

    rel_norm = Path(str(html_rel).replace("\\", "/"))
    if rel_norm.is_absolute() or ".." in rel_norm.parts:
        raise ExternalBackupPrerequisiteError(
            f"EXTERNAL BACKUP INVALID: Finalized HTML relative path '{html_rel}' must be relative with no '..' traversal."
        )
    candidates = [backup_res / rel_norm, backup_res / root_res.name / rel_norm]
    backup_html: Optional[Path] = None
    for cand in candidates:
        if cand.exists() or is_symlink_or_junction(cand):
            backup_html = cand
            break

    if backup_html is None:
        raise ExternalBackupPrerequisiteError(
            f"EXTERNAL BACKUP MISSING PROOF: Finalized HTML proof '{html_rel}' was not found inside "
            f"external backup root '{backup_res}'. Synchronize external backup before deleting raw evidence."
        )
    if is_symlink_or_junction(backup_html):
        raise ExternalBackupPrerequisiteError(
            f"EXTERNAL BACKUP INVALID: Mirrored proof '{backup_html}' is a symlink/junction rather than an independent copy."
        )
    backup_html_res = backup_html.resolve()
    if not backup_html_res.is_relative_to(backup_res) or backup_html_res.is_relative_to(root_res):
        raise ExternalBackupPrerequisiteError(
            f"EXTERNAL BACKUP INVALID: Mirrored proof '{backup_html}' escapes external backup root '{backup_res}'."
        )

    verify_res = verify_html_proof(
        backup_html_res,
        expected_html_sha256=expected_html_sha256,
        expected_tx_id=expected_tx_id,
        expected_account_ids=expected_account_ids,
    )
    if not verify_res["ok"]:
        raise ExternalBackupPrerequisiteError(
            f"EXTERNAL BACKUP VERIFICATION FAILED for '{backup_html_res}': {verify_res['errors']}"
        )

    same_device_warning: Optional[str] = None
    try:
        if os.stat(backup_res).st_dev == os.stat(root_res).st_dev:
            same_device_warning = (
                "External backup root resides on the same filesystem device as the project root; "
                "an independent external drive or off-device mirror is recommended against local disk failure."
            )
    except OSError:
        pass

    return {
        "ok": True,
        "backup_root": str(backup_res),
        "backup_html_path": str(backup_html_res),
        "backup_html_sha256": verify_res["html_sha256"],
        "same_device_warning": same_device_warning,
    }


def assert_safe_z_raw_target(
    paths: ProjectPaths,
    registry: AccountRegistry,
    target_path: Path,
    expected_account_id: Optional[str] = None,
) -> Path:
    """Strictly verify `target_path` is a regular file directly inside a registered account's `Z-Raw/`
    with ZERO symlinks, ZERO NTFS junctions, and ZERO `..` traversal escapes.
    """
    raw_str = str(target_path)
    if ".." in Path(raw_str).parts:
        raise UnsafeDeletionPathError(f"Path traversal ('..') prohibited in deletion target: {raw_str}")

    if not target_path.exists() and not is_symlink_or_junction(target_path):
        raise FileNotFoundError(f"Raw evidence file does not exist: {target_path}")

    if is_symlink_or_junction(target_path):
        raise UnsafeDeletionPathError(f"Refusing to delete symlink or NTFS junction: {target_path}")

    root_resolved = paths.root.resolve()
    curr = target_path.parent
    while True:
        if is_symlink_or_junction(curr):
            raise UnsafeDeletionPathError(
                f"Refusing deletion through symlink/junction ancestor directory: {curr}"
            )
        if curr.resolve() == root_resolved or curr.parent == curr:
            break
        curr = curr.parent

    if not target_path.is_file():
        raise UnsafeDeletionPathError(f"Deletion target is not a regular file: {target_path}")
    if target_path.name.startswith("."):
        raise UnsafeDeletionPathError(f"Refusing to delete hidden/system file: {target_path.name}")

    resolved_target = target_path.resolve()
    accounts = registry.list_accounts(include_closed=True)
    if expected_account_id:
        accounts = [a for a in accounts if a.account_id.upper() == expected_account_id.strip().upper()]

    for acc in accounts:
        z_raw = paths.account_raw_dir(acc.relative_folder).resolve()
        if resolved_target.parent == z_raw:
            return resolved_target

    raise UnsafeDeletionPathError(
        f"Refusing deletion: '{target_path}' is NOT inside an approved registered account's Z-Raw folder."
    )


def discover_retained_raw_evidence_detailed(
    paths: ProjectPaths,
    registry: AccountRegistry,
) -> Tuple[List[Dict[str, Any]], List[str]]:
    """Discover already-committed raw evidence files still sitting in `Z-Raw/` for delayed cleanup,
    recording EVERY unreadable canonical workbook, missing HTML proof, or corrupted HTML proof
    instead of silently skipping them.
    """
    committed_by_hash: Dict[str, Dict[str, Any]] = {}
    scan = scan_canonical_workbooks(paths, registry)
    accounts = scan["accounts"]
    errors: List[str] = list(scan["errors"])
    for wb_entry in scan["workbooks"]:
        acc = wb_entry["account"]
        year_num = wb_entry["year"]
        for tx in wb_entry["txs"]:
            if not tx.html_proof_relative_path:
                continue
            hp = paths.resolve_relative(tx.html_proof_relative_path)
            if not hp.exists():
                errors.append(
                    f"Missing finalized HTML proof '{tx.html_proof_relative_path}' "
                    f"referenced by canonical Tx {tx.transaction_id} ({acc.display_name})."
                )
                continue
            try:
                html_sha = sha256_file(hp)
                extracted = extract_embedded_files(hp)
                for item in extracted:
                    committed_by_hash[item["actual_sha256"]] = {
                        "transaction_id": tx.transaction_id,
                        "account_id": acc.account_id,
                        "account_display": acc.display_name,
                        "year": year_num,
                        "html_proof_relative_path": tx.html_proof_relative_path,
                        "html_proof_sha256": html_sha,
                        "standardized_filename": item["standardized_filename"],
                    }
            except Exception as exc:
                errors.append(
                    f"Corrupted/unreadable finalized HTML proof '{tx.html_proof_relative_path}' "
                    f"(Tx {tx.transaction_id}, {acc.display_name}): {type(exc).__name__}: {exc}"
                )

    retained: List[Dict[str, Any]] = []
    for acc in accounts:
        raw_dir = paths.account_raw_dir(acc.relative_folder)
        if not raw_dir.exists():
            continue
        for fp in sorted(p for p in raw_dir.iterdir() if p.is_file() and not p.name.startswith(".")):
            if is_symlink_or_junction(fp):
                continue
            h = sha256_file(fp)
            match = committed_by_hash.get(h)
            if match:
                retained.append(
                    {
                        "raw_relative_path": paths.to_relative_posix(fp),
                        "filename": fp.name,
                        "sha256": h,
                        **match,
                    }
                )
    return retained, errors


def discover_retained_raw_evidence(
    paths: ProjectPaths,
    registry: AccountRegistry,
) -> List[Dict[str, Any]]:
    """Discover already-committed raw evidence files still sitting in `Z-Raw/` for delayed cleanup.

    Raises `CanonicalIntegrityError` if any canonical workbook or linked finalized HTML proof
    is missing or corrupted so an incomplete scan is never treated as complete.
    """
    retained, errors = discover_retained_raw_evidence_detailed(paths, registry)
    if errors:
        raise CanonicalIntegrityError(
            f"Incomplete retained-evidence scan ({len(errors)} error(s)): " + "; ".join(errors),
            errors=errors,
        )
    return retained


def cleanup_journal_path(
    paths: ProjectPaths, transaction_id: str, account_id: str, approval_id: str
) -> Path:
    norm_tx = validate_safe_id_token("transaction_id", normalize_tx_id(transaction_id))
    safe_acc = validate_safe_id_token("account_id", account_id.strip().upper())
    safe_appr = validate_safe_id_token("approval_id", approval_id)
    return paths.temporary_dir / f"cleanup_journal_{norm_tx}_{safe_acc}_{safe_appr}.json"


def list_pending_cleanup_journals(paths: ProjectPaths) -> List[Dict[str, Any]]:
    if not paths.temporary_dir.exists():
        return []
    out: List[Dict[str, Any]] = []
    for jp in sorted(paths.temporary_dir.glob("cleanup_journal_*.json")):
        try:
            data = json.loads(jp.read_text(encoding="utf-8"))
            if data.get("stage") != "COMPLETED":
                data["_journal_rel"] = paths.to_relative_posix(jp)
                out.append(data)
        except Exception as exc:
            out.append(
                {
                    "_journal_rel": paths.to_relative_posix(jp),
                    "stage": "CORRUPTED",
                    "error": str(exc),
                }
            )
    return out


def _locate_canonical_tx_for_cleanup(
    paths: ProjectPaths,
    registry: AccountRegistry,
    transaction_id: str,
    account_id: str,
) -> Tuple[Any, int, Path, Path]:
    """Locate exact canonical TransactionRecord in `account_id`'s yearly Excel workbook(s)."""
    acc = registry.get_account(account_id)
    if acc is None:
        raise ValueError(f"Unknown account_id for cleanup: {account_id}")
    acc_dir = paths.account_folder(acc.relative_folder)
    if not acc_dir.exists():
        raise FileNotFoundError(f"Account folder not found for {account_id}: {acc_dir}")

    discovered_wbs, missing_errs = discover_account_workbooks(paths, [acc])
    if missing_errs:
        raise CanonicalIntegrityError(
            f"Cannot locate canonical transaction '{transaction_id}' for '{account_id}': "
            + "; ".join(missing_errs),
            errors=missing_errs,
        )
    canonical_start_date = registry.get_canonical_start_date()
    for _, year_num, y_dir, wb_path in discovered_wbs:
        txs, _ = parse_canonical_workbook(
            wb_path, acc, project_root=paths.root, canonical_start_date=canonical_start_date
        )
        for tx in txs:
            if tx_ids_equivalent(tx.transaction_id, transaction_id):
                return tx, year_num, wb_path, y_dir / "Transaction Evidence"
    raise FileNotFoundError(
        f"Canonical transaction '{transaction_id}' not found in any yearly Excel workbook for account '{account_id}'."
    )


def _verify_canonical_html_ownership(
    paths: ProjectPaths,
    registry: AccountRegistry,
    *,
    canonical_tx: Any,
    account_id: str,
    year: int,
    supplied_html_rel: str,
    expected_html_sha256: str,
) -> Tuple[Path, Dict[str, bytes]]:
    """Strictly verify that `supplied_html_rel` IS the canonical finalized HTML proof belonging to
    this exact canonical transaction & account (never accepts a substituted HTML path!).
    """
    canonical_html_rel = canonical_tx.html_proof_relative_path
    if not canonical_html_rel:
        raise ValueError(
            f"Canonical Excel transaction '{canonical_tx.transaction_id}' ({account_id}) has NO linked "
            "finalized HTML proof; refusing raw deletion."
        )

    norm_supplied = str(supplied_html_rel).replace("\\", "/").strip()
    norm_canonical = str(canonical_html_rel).replace("\\", "/").strip()
    if norm_supplied != norm_canonical:
        raise PermissionError(
            f"HTML OWNERSHIP MISMATCH: Approval HTML path '{norm_supplied}' does NOT match canonical "
            f"Excel HTML proof path '{norm_canonical}' for Tx '{canonical_tx.transaction_id}' ({account_id})."
        )

    acc = registry.get_account(account_id)
    assert acc is not None
    expected_ev_dirs = [paths.account_evidence_dir(acc.relative_folder, year).resolve()]
    if canonical_tx.counterparty_account_id:
        cp_acc = registry.get_account(canonical_tx.counterparty_account_id)
        if cp_acc is not None:
            expected_ev_dirs.append(paths.account_evidence_dir(cp_acc.relative_folder, year).resolve())

    html_abs = paths.resolve_relative(norm_canonical).resolve()
    if not html_abs.exists():
        raise FileNotFoundError(f"Finalized HTML proof missing: {norm_canonical}")
    if html_abs.parent not in expected_ev_dirs:
        raise PermissionError(
            f"HTML OWNERSHIP VIOLATION: Finalized HTML proof '{norm_canonical}' lies OUTSIDE the "
            f"authorized Transaction Evidence directory for account '{account_id}'."
        )

    allowed_accounts = [account_id]
    if canonical_tx.canonical_evidence_account_id:
        allowed_accounts.append(canonical_tx.canonical_evidence_account_id)
    if canonical_tx.counterparty_account_id:
        allowed_accounts.append(canonical_tx.counterparty_account_id)

    proof_verify = verify_html_proof(
        html_abs,
        expected_html_sha256=expected_html_sha256,
        expected_tx_id=canonical_tx.transaction_id,
        expected_account_ids=allowed_accounts,
    )
    if not proof_verify["ok"]:
        raise RuntimeError(f"HTML proof verification failed before deletion: {proof_verify['errors']}")

    extracted_by_sha: Dict[str, bytes] = {}
    for entry in extract_embedded_files(html_abs):
        extracted_by_sha[entry["actual_sha256"]] = entry["bytes"]
    return html_abs, extracted_by_sha


def _save_journal(j_path: Path, journal: Dict[str, Any]) -> None:
    journal["updated_at"] = datetime.now().isoformat(timespec="seconds")
    atomic_write_json(j_path, journal)


def inspect_cleanup_journal_state(
    paths: ProjectPaths,
    registry: AccountRegistry,
    journal_path: Path,
) -> Dict[str, Any]:
    """Read-only inspection of a persisted cleanup journal classifying EVERY file and HTML state
    accurately after an interruption (Audit Round 2 Section 6).
    """
    try:
        journal = json.loads(journal_path.read_text(encoding="utf-8"))
        tx_id = str(journal["transaction_id"])
        account_id = str(journal["account_id"])
        approval_id = str(journal["approval_id"])
        html_rel = str(journal["finalized_html_path"])
        expected_html_sha = str(journal["finalized_html_sha256"])
    except Exception as exc:
        return {
            "journal_rel": paths.to_relative_posix(journal_path),
            "transaction_id": "",
            "account_id": "",
            "approval_id": "",
            "stage": "CORRUPTED",
            "html_status": "UNKNOWN",
            "html_changed": False,
            "approval_valid": False,
            "awaiting_renewed_approval": True,
            "already_deleted": [],
            "present_unchanged": [],
            "present_changed": [],
            "unexpectedly_missing": [],
            "unsafe_paths": [],
            "can_resume_safely": False,
            "reasons": [f"Corrupted or unreadable cleanup journal JSON: {exc}"],
        }

    state: Dict[str, Any] = {
        "journal_rel": paths.to_relative_posix(journal_path),
        "transaction_id": tx_id,
        "account_id": account_id,
        "approval_id": approval_id,
        "stage": journal.get("stage"),
        "html_status": "UNCHANGED",
        "html_changed": False,
        "approval_valid": True,
        "awaiting_renewed_approval": False,
        "already_deleted": [],
        "present_unchanged": [],
        "present_changed": [],
        "unexpectedly_missing": [],
        "unsafe_paths": [],
        "can_resume_safely": True,
        "reasons": [],
    }

    # 1. Check approval presence & binding
    try:
        appr = load_deletion_approval(paths, approval_id, allow_consumed=True)
        if (
            not tx_ids_equivalent(appr.get("transaction_id", ""), tx_id)
            or str(appr.get("account_id", "")).upper() != account_id.upper()
            or appr.get("html_proof_sha256") != expected_html_sha
        ):
            state["approval_valid"] = False
            state["awaiting_renewed_approval"] = True
            state["can_resume_safely"] = False
            state["reasons"].append("Deletion approval metadata no longer matches journal.")
    except Exception as exc:
        state["approval_valid"] = False
        state["awaiting_renewed_approval"] = True
        state["can_resume_safely"] = False
        state["reasons"].append(f"Approval record unavailable: {exc}")

    # 2. Check finalized HTML proof integrity & ownership
    extracted_by_sha: Dict[str, bytes] = {}
    html_abs: Optional[Path] = None
    try:
        html_abs = paths.resolve_relative(html_rel)
    except ValueError as exc:
        state["html_status"] = "INVALID_PATH"
        state["html_changed"] = True
        state["awaiting_renewed_approval"] = True
        state["can_resume_safely"] = False
        state["reasons"].append(f"Finalized HTML proof path escapes project root: {exc}")

    if html_abs is not None and not html_abs.exists():
        state["html_status"] = "MISSING"
        state["html_changed"] = True
        state["awaiting_renewed_approval"] = True
        state["can_resume_safely"] = False
        state["reasons"].append(f"Finalized HTML proof is missing: {html_rel}")
    elif html_abs is not None:
        actual_html_sha = sha256_file(html_abs)
        if actual_html_sha != expected_html_sha:
            state["html_status"] = "CHANGED"
            state["html_changed"] = True
            state["awaiting_renewed_approval"] = True
            state["can_resume_safely"] = False
            state["reasons"].append(
                f"Finalized HTML proof changed after approval (expected {expected_html_sha[:12]}..., "
                f"found {actual_html_sha[:12]}...)."
            )
        else:
            try:
                for item in extract_embedded_files(html_abs):
                    extracted_by_sha[item["actual_sha256"]] = item["bytes"]
            except Exception as exc:
                state["html_status"] = "CORRUPTED"
                state["html_changed"] = True
                state["awaiting_renewed_approval"] = True
                state["can_resume_safely"] = False
                state["reasons"].append(f"Failed extracting finalized HTML proof: {exc}")

    # 3. Classify every raw file tracked in the journal
    for entry in journal.get("files") or []:
        rel_p = str(entry["raw_relative_path"])
        exp_sha = str(entry["approved_sha256"])
        j_status = str(entry.get("status") or "PENDING")
        try:
            candidate = paths.resolve_relative(rel_p)
        except ValueError as exc:
            state["unsafe_paths"].append({"path": rel_p, "error": str(exc)})
            state["can_resume_safely"] = False
            state["awaiting_renewed_approval"] = True
            state["reasons"].append(str(exc))
            continue

        exists_on_disk = candidate.exists() or is_symlink_or_junction(candidate)

        if j_status == "DELETED":
            if not exists_on_disk:
                state["already_deleted"].append(rel_p)
            else:
                # A file re-appeared at a path we already deleted! Treat as changed/substituted!
                state["present_changed"].append(rel_p)
                state["awaiting_renewed_approval"] = True
                state["can_resume_safely"] = False
                state["reasons"].append(
                    f"File '{rel_p}' was recorded DELETED in journal but a file now exists at that path."
                )
            continue

        if j_status == "DELETING":
            if not exists_on_disk:
                # Interrupted right after unlink() before writing DELETED -> confirmed already deleted!
                state["already_deleted"].append(rel_p)
                continue
            # Else still on disk -> verify unchanged below

        if not exists_on_disk:
            # j_status was PENDING (we NEVER started deleting it!), yet it disappeared!
            state["unexpectedly_missing"].append(rel_p)
            state["can_resume_safely"] = False
            state["reasons"].append(
                f"File '{rel_p}' was PENDING deletion (not started) but is unexpectedly missing on disk."
            )
            continue

        # File is present on disk -> verify safe path & exact hash
        try:
            safe_p = assert_safe_z_raw_target(paths, registry, candidate, expected_account_id=account_id)
        except Exception as exc:
            state["unsafe_paths"].append({"path": rel_p, "error": str(exc)})
            state["can_resume_safely"] = False
            state["awaiting_renewed_approval"] = True
            state["reasons"].append(str(exc))
            continue

        cur_sha = sha256_file(safe_p)
        if cur_sha != exp_sha:
            state["present_changed"].append(rel_p)
            state["awaiting_renewed_approval"] = True
            state["can_resume_safely"] = False
            state["reasons"].append(
                f"File '{rel_p}' changed after approval (expected {exp_sha[:12]}..., found {cur_sha[:12]}...)."
            )
        elif extracted_by_sha and (cur_sha not in extracted_by_sha or safe_p.read_bytes() != extracted_by_sha[cur_sha]):
            state["present_changed"].append(rel_p)
            state["awaiting_renewed_approval"] = True
            state["can_resume_safely"] = False
            state["reasons"].append(
                f"File '{rel_p}' bytes do not match embedded payload in finalized HTML proof."
            )
        else:
            state["present_unchanged"].append(rel_p)

    return state


def _check_already_completed_cleanup(
    paths: ProjectPaths,
    registry: AccountRegistry,
    norm_tx: str,
    acc_up: str,
    approval_id: str,
) -> Optional[Dict[str, Any]]:
    """Return an idempotent success result if this consumed approval already completed cleanup."""
    appr_consumed = load_deletion_approval(paths, approval_id, allow_consumed=True)
    if not appr_consumed.get("used"):
        return None
    canonical_tx, _, _, ev_dir = _locate_canonical_tx_for_cleanup(paths, registry, norm_tx, acc_up)
    jp = find_json_for_tx_id(ev_dir, canonical_tx.transaction_id)
    if not (jp and jp.exists()):
        return None
    jtx = read_transaction_json(jp)
    if jtx.owner_approval.get("raw_deletion_approval_id") != approval_id:
        return None
    try:
        all_gone = all(
            not paths.resolve_relative(rp).exists()
            for rp in (appr_consumed.get("raw_file_hashes") or {})
        )
    except ValueError:
        return None
    if not all_gone:
        return None
    return {
        "ok": True,
        "already_completed": True,
        "transaction_id": norm_tx,
        "account_id": acc_up,
        "approval_id": approval_id,
        "deleted_raw_files": list(jtx.owner_approval.get("deleted_raw_files") or []),
        "html_proof_verified": appr_consumed["html_proof_relative_path"],
        "deleted_at": jtx.owner_approval.get("raw_deleted_at"),
    }


def _init_or_resume_cleanup_journal(
    paths: ProjectPaths,
    registry: AccountRegistry,
    *,
    j_path: Path,
    resuming_existing: bool,
    norm_tx: str,
    acc_up: str,
    year: int,
    html_rel: str,
    approval: Dict[str, Any],
    approval_id: str,
    approved_files: Dict[str, str],
    extracted_by_sha: Dict[str, bytes],
) -> Dict[str, Any]:
    now_iso = datetime.now().isoformat(timespec="seconds")
    if resuming_existing:
        journal = json.loads(j_path.read_text(encoding="utf-8"))
        classification = inspect_cleanup_journal_state(paths, registry, j_path)
        if not classification["can_resume_safely"]:
            journal["stage"] = "HALTED_ANOMALY"
            journal["last_classification"] = classification
            _save_journal(j_path, journal)
            raise CleanupRecoveryAnomalyError(
                f"ABORTED CLEANUP RESUME: {'; '.join(classification['reasons'])}",
                classification=classification,
            )
        already_del_set = set(classification["already_deleted"])
        for f_entry in journal["files"]:
            if f_entry["raw_relative_path"] in already_del_set and f_entry["status"] != "DELETED":
                f_entry["status"] = "DELETED"
                f_entry["deleted_at"] = f_entry.get("deleted_at") or now_iso
        _save_journal(j_path, journal)
        return journal

    file_entries: List[Dict[str, Any]] = []
    for rel_path, approved_sha in sorted(approved_files.items()):
        try:
            raw_target = paths.resolve_relative(rel_path)
        except ValueError as exc:
            raise UnsafeDeletionPathError(str(exc)) from exc
        safe_path = assert_safe_z_raw_target(
            paths, registry, raw_target, expected_account_id=acc_up
        )
        current_sha = sha256_file(safe_path)
        if current_sha != approved_sha:
            raise ValueError(
                f"ABORTED DELETION: File '{rel_path}' changed after approval! "
                f"(approved SHA-256 {approved_sha[:12]}... != current {current_sha[:12]}...)"
            )
        if current_sha not in extracted_by_sha:
            raise ValueError(
                f"ABORTED DELETION: File '{rel_path}' bytes not found losslessly embedded inside {html_rel}."
            )
        if safe_path.read_bytes() != extracted_by_sha[current_sha]:
            raise ValueError(
                f"ABORTED DELETION: Byte-for-byte comparison failed between '{rel_path}' and HTML embedded payload."
            )
        file_entries.append(
            {
                "raw_relative_path": rel_path,
                "approved_sha256": approved_sha,
                "status": "PENDING",
                "deleted_at": None,
                "error": None,
            }
        )

    journal = {
        "journal_id": f"CLN-{norm_tx}-{acc_up}-{approval_id}",
        "transaction_id": norm_tx,
        "account_id": acc_up,
        "year": year,
        "finalized_html_path": html_rel,
        "finalized_html_sha256": str(approval["html_proof_sha256"]),
        "approval_id": approval_id,
        "approval_confirmed_at": approval.get("approved_at"),
        "stage": "INITIALIZED",
        "created_at": now_iso,
        "updated_at": now_iso,
        "files": file_entries,
    }
    _save_journal(j_path, journal)
    return journal


def _execute_journaled_unlinks(
    paths: ProjectPaths,
    registry: AccountRegistry,
    *,
    j_path: Path,
    journal: Dict[str, Any],
    acc_up: str,
    html_abs: Path,
    expected_html_sha: str,
    extracted_by_sha: Dict[str, bytes],
    active_session: Optional[TemporaryRollbackSession],
    simulate_interrupt_after_count: Optional[int],
    on_before_unlink: Optional[Callable[[str, Path], None]],
    backup_html_path: Optional[Path] = None,
) -> None:
    deleted_this_run = 0
    for f_entry in journal["files"]:
        if f_entry["status"] == "DELETED":
            if active_session is not None:
                active_session.record_deleted_raw_file(f_entry["raw_relative_path"])
            continue

        rel_path = str(f_entry["raw_relative_path"])
        expected_sha = str(f_entry["approved_sha256"])
        try:
            candidate_path = paths.resolve_relative(rel_path)
        except ValueError as exc:
            f_entry["error"] = str(exc)
            journal["stage"] = "HALTED_ANOMALY"
            _save_journal(j_path, journal)
            raise UnsafeDeletionPathError(str(exc)) from exc

        if not html_abs.exists() or sha256_file(html_abs) != expected_html_sha:
            journal["stage"] = "HALTED_ANOMALY"
            f_entry["error"] = "Finalized HTML proof changed or disappeared mid-cleanup."
            _save_journal(j_path, journal)
            raise CleanupRecoveryAnomalyError(
                "ABORTED DELETION: Finalized HTML proof changed during cleanup!",
                classification=inspect_cleanup_journal_state(paths, registry, j_path),
            )
        if backup_html_path is not None and (
            not backup_html_path.exists() or sha256_file(backup_html_path) != expected_html_sha
        ):
            journal["stage"] = "HALTED_ANOMALY"
            f_entry["error"] = "External backup HTML proof copy changed or became unavailable mid-cleanup."
            _save_journal(j_path, journal)
            raise ExternalBackupPrerequisiteError(
                "ABORTED DELETION: External backup copy of finalized HTML proof disappeared or changed mid-cleanup!"
            )

        if on_before_unlink is not None:
            on_before_unlink(rel_path, candidate_path)

        try:
            rechecked_safe = assert_safe_z_raw_target(
                paths, registry, candidate_path, expected_account_id=acc_up
            )
            final_sha = sha256_file(rechecked_safe)
            if final_sha != expected_sha:
                raise ValueError(
                    f"ABORTED DELETION AT FINAL CHECK: '{rel_path}' modified immediately prior to deletion!"
                )
            if final_sha not in extracted_by_sha or rechecked_safe.read_bytes() != extracted_by_sha[final_sha]:
                raise ValueError(
                    f"ABORTED DELETION AT FINAL CHECK: '{rel_path}' bytes mismatch embedded HTML payload!"
                )

            f_entry["status"] = "DELETING"
            _save_journal(j_path, journal)

            rechecked_safe.unlink()

            f_entry["status"] = "DELETED"
            f_entry["deleted_at"] = datetime.now().isoformat(timespec="seconds")
            f_entry["error"] = None
            _save_journal(j_path, journal)
            deleted_this_run += 1

            if active_session is not None:
                active_session.record_deleted_raw_file(rel_path)

            if (
                simulate_interrupt_after_count is not None
                and deleted_this_run >= simulate_interrupt_after_count
            ):
                raise InterruptedError(
                    f"Simulated power loss after deleting {deleted_this_run} file(s)."
                )
        except InterruptedError:
            raise
        except Exception as exc:
            f_entry["error"] = str(exc)
            journal["stage"] = "HALTED_ANOMALY"
            _save_journal(j_path, journal)
            raise


def delete_approved_raw_evidence(
    paths: ProjectPaths,
    registry: AccountRegistry,
    *,
    transaction_id: str,
    account_id: str,
    approval_id: str,
    active_session: Optional[TemporaryRollbackSession] = None,
    check_master: bool = True,
    simulate_interrupt_after_count: Optional[int] = None,
    on_before_unlink: Optional[Callable[[str, Path], None]] = None,
    external_backup_root: Optional[str | Path] = None,
    require_external_backup: bool = True,
) -> Dict[str, Any]:
    """Execute the single centralized, journaled, concurrency-locked 13-step raw evidence deletion.

    Idempotent across retries/resumes after power loss!
    """
    norm_tx = normalize_tx_id(transaction_id)
    acc_up = account_id.strip().upper()

    with ExecutionLock(paths.temporary_dir, owner_script="evidence_cleanup.py", wait_timeout=5.0):
        j_path = cleanup_journal_path(paths, norm_tx, acc_up, approval_id)
        resuming_existing = j_path.exists()

        ignore_cps: set[Path] = set()
        if active_session is not None:
            ignore_cps.add(active_session.checkpoint_path)
        elif resuming_existing:
            matching_cp = paths.temporary_dir / f"checkpoint_{norm_tx}.json"
            if matching_cp.exists():
                try:
                    cp_meta = json.loads(matching_cp.read_text(encoding="utf-8"))
                    if cp_meta.get("stage") in ("EVIDENCE_APPROVED", "DELETING_RAW", "CLEANING_TEMP"):
                        ignore_cps.add(matching_cp)
                except Exception:
                    pass
        assert_no_unresolved_recovery_state(
            paths,
            operation=f"delete approved raw evidence for Tx {norm_tx}",
            ignore_checkpoint_paths=ignore_cps or None,
            ignore_cleanup_journal_paths=({j_path} if resuming_existing else None),
        )
        canonical_start_date = registry.assert_ledger_compatible(
            operation=f"delete approved raw evidence for Tx {norm_tx}"
        )

        try:
            approval = load_deletion_approval(paths, approval_id, allow_consumed=resuming_existing)
        except PermissionError:
            done_res = _check_already_completed_cleanup(paths, registry, norm_tx, acc_up, approval_id)
            if done_res is not None:
                return done_res
            raise

        if (
            not tx_ids_equivalent(approval.get("transaction_id", ""), norm_tx)
            or str(approval.get("account_id", "")).upper() != acc_up
        ):
            raise PermissionError(
                f"Deletion approval '{approval_id}' belongs to Tx {approval.get('transaction_id')} "
                f"({approval.get('account_id')}), not Tx {norm_tx} ({acc_up})."
            )

        approved_files: Dict[str, str] = dict(approval.get("raw_file_hashes") or {})
        if not approved_files:
            raise ValueError("Deletion approval lists zero raw files.")

        canonical_tx, year, wb_path, ev_dir = _locate_canonical_tx_for_cleanup(
            paths, registry, norm_tx, acc_up
        )
        acc = registry.get_account(acc_up)
        assert acc is not None

        html_rel = str(approval["html_proof_relative_path"])
        expected_html_sha = str(approval["html_proof_sha256"])
        html_abs, extracted_by_sha = _verify_canonical_html_ownership(
            paths,
            registry,
            canonical_tx=canonical_tx,
            account_id=acc_up,
            year=year,
            supplied_html_rel=html_rel,
            expected_html_sha256=expected_html_sha,
        )

        allowed_backup_accounts = [acc_up]
        if canonical_tx.canonical_evidence_account_id:
            allowed_backup_accounts.append(canonical_tx.canonical_evidence_account_id)
        if canonical_tx.counterparty_account_id:
            allowed_backup_accounts.append(canonical_tx.counterparty_account_id)

        backup_verification: Optional[Dict[str, Any]] = None
        backup_html_path: Optional[Path] = None
        if require_external_backup:
            resolved_backup_root = resolve_external_backup_root(paths, registry, external_backup_root)
            if resolved_backup_root is None:
                raise ExternalBackupPrerequisiteError(
                    "EXTERNAL BACKUP REQUIRED: Refusing irreversible raw evidence deletion because no "
                    "external backup root is configured. Configure '--external-backup-root', "
                    "'MONEY_ACCOUNTING_EXTERNAL_BACKUP_ROOT', or Account Registry 'External Backup Root' "
                    "and sync the finalized HTML proof to external storage before deleting raw files."
                )
            backup_verification = verify_external_backup_copy(
                paths,
                html_rel,
                expected_html_sha,
                resolved_backup_root,
                expected_tx_id=canonical_tx.transaction_id,
                expected_account_ids=allowed_backup_accounts,
            )
            backup_html_path = Path(backup_verification["backup_html_path"])

        existing_jp = find_json_for_tx_id(ev_dir, canonical_tx.transaction_id)
        json_reconciled_before_cleanup = False
        needs_json_recon = existing_jp is None or not existing_jp.exists()
        if not needs_json_recon and existing_jp is not None:
            try:
                read_transaction_json(existing_jp)
            except Exception:
                needs_json_recon = True
        if needs_json_recon:
            merge_and_sync_json_from_excel(
                paths, ev_dir, canonical_tx, write_updated_json=True
            )
            json_reconciled_before_cleanup = True

        integrity = verify_transaction_integrity(
            paths, registry, norm_tx, check_master=check_master
        )
        if not integrity["ok"]:
            raise RuntimeError(
                f"Refusing raw evidence deletion: transaction '{norm_tx}' failed integrity "
                f"verification: {integrity['errors']}"
            )

        journal = _init_or_resume_cleanup_journal(
            paths,
            registry,
            j_path=j_path,
            resuming_existing=resuming_existing,
            norm_tx=norm_tx,
            acc_up=acc_up,
            year=year,
            html_rel=html_rel,
            approval=approval,
            approval_id=approval_id,
            approved_files=approved_files,
            extracted_by_sha=extracted_by_sha,
        )

        if active_session is not None:
            active_session.update_stage("DELETING_RAW")

        journal["stage"] = "DELETING"
        _save_journal(j_path, journal)

        _execute_journaled_unlinks(
            paths,
            registry,
            j_path=j_path,
            journal=journal,
            acc_up=acc_up,
            html_abs=html_abs,
            expected_html_sha=expected_html_sha,
            extracted_by_sha=extracted_by_sha,
            active_session=active_session,
            simulate_interrupt_after_count=simulate_interrupt_after_count,
            on_before_unlink=on_before_unlink,
            backup_html_path=backup_html_path,
        )

        journal["stage"] = "RECORDING_JSON"
        _save_journal(j_path, journal)

        all_deleted_paths = [f["raw_relative_path"] for f in journal["files"] if f["status"] == "DELETED"]
        per_file_audit = [
            {
                "raw_relative_path": f["raw_relative_path"],
                "sha256": f["approved_sha256"],
                "deleted_at": f["deleted_at"],
                "approval_id": approval_id,
                "journal_id": journal["journal_id"],
            }
            for f in journal["files"]
            if f["status"] == "DELETED"
        ]
        completed_iso = datetime.now().isoformat(timespec="seconds")

        txs_after, _ = parse_canonical_workbook(
            wb_path, acc, project_root=paths.root, canonical_start_date=canonical_start_date
        )
        target_tx = next((t for t in txs_after if tx_ids_equivalent(t.transaction_id, norm_tx)), None)
        if target_tx is None:
            raise RuntimeError(f"Canonical Excel transaction '{norm_tx}' unexpectedly disappeared during cleanup.")

        merged_tx, _ = merge_and_sync_json_from_excel(
            paths, ev_dir, target_tx, write_updated_json=False
        )
        merged_tx.owner_approval["raw_deletion_approved"] = True
        merged_tx.owner_approval["raw_deletion_approved_at"] = approval["approved_at"]
        merged_tx.owner_approval["raw_deletion_approval_id"] = approval_id
        merged_tx.owner_approval["raw_deleted_at"] = completed_iso
        merged_tx.owner_approval["deleted_raw_files"] = all_deleted_paths
        merged_tx.owner_approval["deleted_raw_audit"] = per_file_audit
        if backup_verification is not None:
            merged_tx.owner_approval["external_backup_verified_path"] = backup_verification["backup_html_path"]
            merged_tx.owner_approval["external_backup_sha256"] = backup_verification["backup_html_sha256"]
            if backup_verification.get("same_device_warning"):
                merged_tx.owner_approval["external_backup_warning"] = backup_verification["same_device_warning"]
        write_transaction_json(ev_dir, merged_tx)

        journal["stage"] = "VERIFYING"
        _save_journal(j_path, journal)

        post_verify = verify_transaction_integrity(
            paths, registry, norm_tx, check_master=check_master
        )
        if not post_verify["ok"]:
            journal["stage"] = "HALTED_ANOMALY"
            journal["post_verify_errors"] = post_verify["errors"]
            _save_journal(j_path, journal)
            raise RuntimeError(
                f"Post-cleanup verification failed (journal & approval preserved): {post_verify['errors']}"
            )
        if sha256_file(html_abs) != expected_html_sha:
            journal["stage"] = "HALTED_ANOMALY"
            _save_journal(j_path, journal)
            raise RuntimeError("Finalized HTML proof hash changed during cleanup verification!")

        mark_approval_consumed(paths, approval_id, committed_tx_id=norm_tx)
        journal["stage"] = "COMPLETED"
        journal["completed_at"] = completed_iso
        _save_journal(j_path, journal)
        j_path.unlink(missing_ok=True)

        return {
            "ok": True,
            "resumed_from_journal": resuming_existing,
            "json_reconciled_before_cleanup": json_reconciled_before_cleanup,
            "transaction_id": norm_tx,
            "account_id": acc_up,
            "approval_id": approval_id,
            "deleted_raw_files": all_deleted_paths,
            "deleted_raw_audit": per_file_audit,
            "html_proof_verified": html_rel,
            "html_proof_sha256": expected_html_sha,
            "external_backup_verified": backup_verification,
            "deleted_at": completed_iso,
        }


def resume_evidence_cleanup(
    paths: ProjectPaths,
    registry: AccountRegistry,
    journal_path: Path,
    *,
    check_master: bool = True,
    simulate_interrupt_after_count: Optional[int] = None,
    on_before_unlink: Optional[Callable[[str, Path], None]] = None,
    external_backup_root: Optional[str | Path] = None,
    require_external_backup: bool = True,
) -> Dict[str, Any]:
    """Safely resume an interrupted raw-evidence cleanup from its persisted cleanup journal."""
    resolved_jp = journal_path.resolve()
    if not resolved_jp.is_relative_to(paths.temporary_dir.resolve()):
        raise UnsafeDeletionPathError(
            f"Cleanup journal '{journal_path}' lies outside authorized Z-Temporary directory."
        )
    if not resolved_jp.exists():
        raise FileNotFoundError(f"Cleanup journal not found: {journal_path}")
    try:
        journal = json.loads(resolved_jp.read_text(encoding="utf-8"))
        if not isinstance(journal, dict):
            raise ValueError("Cleanup journal JSON root must be an object.")
        tx_id = str(journal["transaction_id"])
        acc_id = str(journal["account_id"])
        appr_id = str(journal["approval_id"])
    except Exception as exc:
        raise CleanupRecoveryAnomalyError(
            f"Corrupted or unreadable cleanup journal '{resolved_jp.name}': {exc}",
            classification=inspect_cleanup_journal_state(paths, registry, resolved_jp),
        ) from exc
    return delete_approved_raw_evidence(
        paths,
        registry,
        transaction_id=tx_id,
        account_id=acc_id,
        approval_id=appr_id,
        check_master=check_master,
        simulate_interrupt_after_count=simulate_interrupt_after_count,
        on_before_unlink=on_before_unlink,
        external_backup_root=external_backup_root,
        require_external_backup=require_external_backup,
    )
