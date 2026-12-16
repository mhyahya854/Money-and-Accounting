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
import stat
from datetime import datetime
from pathlib import Path
from typing import Any, Callable, Dict, List, Optional, Tuple

from .approvals import load_deletion_approval, mark_approval_consumed
from .excel_engine import parse_canonical_workbook
from .html_proof import extract_embedded_files, sha256_file, verify_html_proof
from .json_records import (
    atomic_write_text,
    find_json_for_tx_id,
    merge_and_sync_json_from_excel,
    read_transaction_json,
    write_transaction_json,
)
from .locking import ExecutionLock
from .numbering import normalize_tx_id, tx_ids_equivalent
from .paths import ProjectPaths
from .recovery import (
    TemporaryRollbackSession,
    assert_no_unresolved_recovery_state,
    verify_transaction_integrity,
)
from .registry import AccountRegistry, CanonicalIntegrityError

_FILE_ATTRIBUTE_REPARSE_POINT = 0x0400


class UnsafeDeletionPathError(PermissionError):
    """Raised when a target deletion path escapes Z-Raw or uses symlinks/junctions/traversal."""


class CleanupRecoveryAnomalyError(RuntimeError):
    """Raised when cleanup or resume detects changed files, changed HTML, or unexpectedly missing files."""

    def __init__(self, message: str, classification: Dict[str, Any]):
        super().__init__(message)
        self.classification = classification


def _is_symlink_or_junction(path: Path) -> bool:
    try:
        st = os.lstat(path)
    except FileNotFoundError:
        return False
    if stat.S_ISLNK(st.st_mode):
        return True
    file_attrs = getattr(st, "st_file_attributes", 0)
    return bool(file_attrs & _FILE_ATTRIBUTE_REPARSE_POINT)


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

    if not target_path.exists() and not _is_symlink_or_junction(target_path):
        raise FileNotFoundError(f"Raw evidence file does not exist: {target_path}")

    if _is_symlink_or_junction(target_path):
        raise UnsafeDeletionPathError(f"Refusing to delete symlink or NTFS junction: {target_path}")

    root_resolved = paths.root.resolve()
    curr = target_path.parent
    while True:
        if _is_symlink_or_junction(curr):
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
    errors: List[str] = []
    for acc in registry.list_accounts(include_closed=True):
        acc_dir = paths.account_folder(acc.relative_folder)
        if not acc_dir.exists():
            continue
        for y_dir in sorted(p for p in acc_dir.iterdir() if p.is_dir() and p.name.isdigit()):
            wb_path = y_dir / f"{y_dir.name}.xlsx"
            if not wb_path.exists():
                continue
            wb_rel = paths.to_relative_posix(wb_path)
            try:
                txs, _ = parse_canonical_workbook(wb_path, acc, project_root=paths.root)
            except Exception as exc:
                errors.append(
                    f"Unreadable/corrupted canonical workbook '{wb_rel}' "
                    f"({acc.account_id} {acc.display_name}, year {y_dir.name}): "
                    f"{type(exc).__name__}: {exc}"
                )
                continue
            for tx in txs:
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
                            "year": int(y_dir.name),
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
    for acc in registry.list_accounts(include_closed=True):
        raw_dir = paths.account_raw_dir(acc.relative_folder)
        if not raw_dir.exists():
            continue
        for fp in sorted(p for p in raw_dir.iterdir() if p.is_file() and not p.name.startswith(".")):
            if _is_symlink_or_junction(fp):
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
    norm_tx = normalize_tx_id(transaction_id)
    safe_acc = account_id.strip().upper()
    return paths.temporary_dir / f"cleanup_journal_{norm_tx}_{safe_acc}_{approval_id}.json"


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

    for y_dir in sorted(p for p in acc_dir.iterdir() if p.is_dir() and p.name.isdigit()):
        wb_path = y_dir / f"{y_dir.name}.xlsx"
        if not wb_path.exists():
            continue
        txs, _ = parse_canonical_workbook(wb_path, acc, project_root=paths.root)
        for tx in txs:
            if tx_ids_equivalent(tx.transaction_id, transaction_id):
                return tx, int(y_dir.name), wb_path, y_dir / "Transaction Evidence"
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
    atomic_write_text(j_path, json.dumps(journal, indent=2, ensure_ascii=False) + "\n")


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
    html_abs = paths.resolve_relative(html_rel)
    extracted_by_sha: Dict[str, bytes] = {}
    if not html_abs.exists():
        state["html_status"] = "MISSING"
        state["html_changed"] = True
        state["awaiting_renewed_approval"] = True
        state["can_resume_safely"] = False
        state["reasons"].append(f"Finalized HTML proof is missing: {html_rel}")
    else:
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
        candidate = paths.root / Path(rel_p)

        exists_on_disk = candidate.exists() or _is_symlink_or_junction(candidate)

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
) -> Dict[str, Any]:
    """Execute the single centralized, journaled, concurrency-locked 13-step raw evidence deletion.

    Idempotent across retries/resumes after power loss!
    """
    norm_tx = normalize_tx_id(transaction_id)
    acc_up = account_id.strip().upper()

    with ExecutionLock(paths.temporary_dir, owner_script="evidence_cleanup.py", wait_timeout=5.0):
        j_path = cleanup_journal_path(paths, norm_tx, acc_up, approval_id)
        resuming_existing = j_path.exists()

        # Block starting/running evidence cleanup if unrelated prior interruptions remain unresolved!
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

        # Check if already cleanly completed earlier (idempotent retry!)
        try:
            approval = load_deletion_approval(paths, approval_id, allow_consumed=resuming_existing)
        except PermissionError:
            # Check whether this exact approval was already fully recorded in transaction JSON (idempotent!)
            appr_consumed = load_deletion_approval(paths, approval_id, allow_consumed=True)
            if appr_consumed.get("used"):
                canonical_tx, year, wb_path, ev_dir = _locate_canonical_tx_for_cleanup(
                    paths, registry, norm_tx, acc_up
                )
                jp = find_json_for_tx_id(ev_dir, canonical_tx.transaction_id)
                if jp and jp.exists():
                    jtx = read_transaction_json(jp)
                    if jtx.owner_approval.get("raw_deletion_approval_id") == approval_id:
                        all_gone = all(
                            not (paths.root / Path(rp)).exists()
                            for rp in (appr_consumed.get("raw_file_hashes") or {})
                        )
                        if all_gone:
                            return {
                                "ok": True,
                                "already_completed": True,
                                "transaction_id": norm_tx,
                                "account_id": acc_up,
                                "approval_id": approval_id,
                                "deleted_raw_files": list(
                                    jtx.owner_approval.get("deleted_raw_files") or []
                                ),
                                "html_proof_verified": appr_consumed["html_proof_relative_path"],
                                "deleted_at": jtx.owner_approval.get("raw_deleted_at"),
                            }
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

        # 1. Locate exact canonical Excel transaction & reconcile missing/corrupted JSON BEFORE cleanup!
        canonical_tx, year, wb_path, ev_dir = _locate_canonical_tx_for_cleanup(
            paths, registry, norm_tx, acc_up
        )
        acc = registry.get_account(acc_up)
        assert acc is not None

        # 2. Verify finalized HTML proof strictly belongs to this canonical transaction & account!
        html_rel = str(approval["html_proof_relative_path"])
        html_abs, extracted_by_sha = _verify_canonical_html_ownership(
            paths,
            registry,
            canonical_tx=canonical_tx,
            account_id=acc_up,
            year=year,
            supplied_html_rel=html_rel,
            expected_html_sha256=str(approval["html_proof_sha256"]),
        )

        # 3. Reconcile missing or corrupted JSON sidecar from canonical Excel + immutable HTML BEFORE destructive cleanup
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

        # 4. Run FULL read-only integrity verification (canonical Excel, Master, JSON, HTML & hyperlinks) INSIDE LOCK!
        integrity = verify_transaction_integrity(
            paths, registry, norm_tx, check_master=check_master
        )
        if not integrity["ok"]:
            raise RuntimeError(
                f"Refusing raw evidence deletion: transaction '{norm_tx}' failed integrity "
                f"verification: {integrity['errors']}"
            )

        # 5. Load existing cleanup journal OR initialize & persist fresh journal BEFORE deleting ANY file!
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
            # Upgrade any DELETING file that is confirmed already gone to DELETED
            already_del_set = set(classification["already_deleted"])
            for f_entry in journal["files"]:
                if f_entry["raw_relative_path"] in already_del_set and f_entry["status"] != "DELETED":
                    f_entry["status"] = "DELETED"
                    f_entry["deleted_at"] = f_entry.get("deleted_at") or now_iso
            _save_journal(j_path, journal)
        else:
            # First-time execution: validate EVERY target path & SHA-256 BEFORE persisting journal or deleting any file!
            file_entries: List[Dict[str, Any]] = []
            for rel_path, approved_sha in sorted(approved_files.items()):
                candidate_path = paths.root / Path(rel_path)
                safe_path = assert_safe_z_raw_target(
                    paths, registry, candidate_path, expected_account_id=acc_up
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

        if active_session is not None:
            active_session.update_stage("DELETING_RAW")

        journal["stage"] = "DELETING"
        _save_journal(j_path, journal)

        deleted_this_run = 0
        for f_entry in journal["files"]:
            if f_entry["status"] == "DELETED":
                if active_session is not None:
                    active_session.record_deleted_raw_file(f_entry["raw_relative_path"])
                continue

            rel_path = str(f_entry["raw_relative_path"])
            expected_sha = str(f_entry["approved_sha256"])
            candidate_path = paths.root / Path(rel_path)

            # Re-verify HTML proof unchanged right before EACH individual file deletion!
            if not html_abs.exists() or sha256_file(html_abs) != str(approval["html_proof_sha256"]):
                journal["stage"] = "HALTED_ANOMALY"
                f_entry["error"] = "Finalized HTML proof changed or disappeared mid-cleanup."
                _save_journal(j_path, journal)
                raise CleanupRecoveryAnomalyError(
                    "ABORTED DELETION: Finalized HTML proof changed during cleanup!",
                    classification=inspect_cleanup_journal_state(paths, registry, j_path),
                )

            if on_before_unlink is not None:
                on_before_unlink(rel_path, candidate_path)

            # Step 13: Re-check safe path, symlink/junction guard, & SHA-256 IMMEDIATELY before unlink()!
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

        # 6. Record complete deletion audit persistently in transaction JSON (Excel & HTML stay untouched!)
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

        txs_after, _ = parse_canonical_workbook(wb_path, acc, project_root=paths.root)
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
        write_transaction_json(ev_dir, merged_tx)

        # 7. Final post-cleanup read-only verification BEFORE marking approval consumed & clearing journal!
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
        if sha256_file(html_abs) != str(approval["html_proof_sha256"]):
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
            "html_proof_sha256": str(approval["html_proof_sha256"]),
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
) -> Dict[str, Any]:
    """Safely resume an interrupted raw-evidence cleanup from its persisted cleanup journal."""
    if not journal_path.exists():
        raise FileNotFoundError(f"Cleanup journal not found: {journal_path}")
    journal = json.loads(journal_path.read_text(encoding="utf-8"))
    return delete_approved_raw_evidence(
        paths,
        registry,
        transaction_id=str(journal["transaction_id"]),
        account_id=str(journal["account_id"]),
        approval_id=str(journal["approval_id"]),
        check_master=check_master,
        simulate_interrupt_after_count=simulate_interrupt_after_count,
        on_before_unlink=on_before_unlink,
    )
