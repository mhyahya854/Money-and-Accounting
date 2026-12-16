"""Single Centralized, 13-Step Validated Raw Evidence Deletion & Delayed Cleanup (`evidence_cleanup.py`).

Audit Round 1 fix (Section 6 — Correct Evidence Deletion):
ALL approved raw evidence deletion MUST pass through `delete_approved_raw_evidence()`.
Zero direct raw-file `unlink()` calls exist anywhere else in Transaction.py or workflow_engine.py.

Mandatory 13-step safety sequence before deleting any file:
 1. Verify exact current path without following symlinks/junctions (`lstat` + Windows reparse point guard).
 2. Confirm path lies strictly inside a registered account's approved `Z-Raw/` directory (blocks `..` escape).
 3. Compute current SHA-256 of the raw file.
 4. Verify the finalized HTML proof exists in expected `<Account>/<YYYY>/Transaction Evidence/`.
 5. Extract embedded original bytes from finalized HTML proof.
 6. Compare extracted bytes & hash against the raw file's current SHA-256 (aborts if changed!).
 7. Verify canonical Excel transaction record & formulas.
 8. Verify Master workbook transaction record & formulas.
 9. Verify transaction JSON sidecar consistency.
10. Verify Excel proof hyperlink resolves to that finalized HTML proof.
11. Verify persisted owner deletion approval bound specifically to this transaction, HTML hash, and raw file hash.
12. Record approval & deletion status persistently in transaction JSON (and checkpoint if active).
13. Recheck raw file SHA-256 immediately before deletion, then unlink ONLY the approved file!
"""

from __future__ import annotations

import os
import stat
from datetime import datetime
from pathlib import Path
from typing import Any, Dict, List, Optional

from .approvals import load_deletion_approval, mark_approval_consumed
from .excel_engine import parse_canonical_workbook
from .html_proof import extract_embedded_files, sha256_file, verify_html_proof
from .json_records import (
    find_json_for_tx_id,
    merge_and_sync_json_from_excel,
    write_transaction_json,
)
from .paths import ProjectPaths
from .recovery import ExecutionLock, TemporaryRollbackSession, verify_transaction_integrity
from .registry import AccountRegistry

# Windows NTFS reparse point flag (detects directory junctions & symlinks reliably on Windows)
_FILE_ATTRIBUTE_REPARSE_POINT = 0x0400


class UnsafeDeletionPathError(PermissionError):
    """Raised when a target deletion path escapes Z-Raw or uses symlinks/junctions/traversal."""


def _is_symlink_or_junction(path: Path) -> bool:
    try:
        st = os.lstat(path)
    except OSError:
        return False
    if stat.S_ISLNK(st.st_mode):
        return True
    file_attrs = getattr(st, "st_file_attributes", 0)
    if file_attrs & _FILE_ATTRIBUTE_REPARSE_POINT:
        return True
    return False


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

    # Check target itself AND every ancestor up to project root for symlinks / NTFS junctions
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

    # Verify strict containment inside an approved registered account's Z-Raw folder
    resolved_target = target_path.resolve()
    accounts = registry.list_accounts(include_closed=True)
    if expected_account_id:
        accounts = [a for a in accounts if a.account_id == expected_account_id]

    for acc in accounts:
        z_raw = paths.account_raw_dir(acc.relative_folder).resolve()
        if resolved_target.parent == z_raw:
            return resolved_target

    raise UnsafeDeletionPathError(
        f"Refusing deletion: '{target_path}' is NOT inside an approved registered account's Z-Raw folder."
    )


def discover_retained_raw_evidence(
    paths: ProjectPaths,
    registry: AccountRegistry,
) -> List[Dict[str, Any]]:
    """Discover already-committed raw evidence files still sitting in `Z-Raw/` for delayed cleanup."""
    # Build hash -> committed tx index from canonical Excel + HTML proofs (Excel is canonical!)
    committed_by_hash: Dict[str, Dict[str, Any]] = {}
    for acc in registry.list_accounts(include_closed=True):
        acc_dir = paths.account_folder(acc.relative_folder)
        if not acc_dir.exists():
            continue
        for y_dir in sorted(p for p in acc_dir.iterdir() if p.is_dir() and p.name.isdigit()):
            wb_path = y_dir / f"{y_dir.name}.xlsx"
            if not wb_path.exists():
                continue
            txs, _ = parse_canonical_workbook(wb_path, acc, project_root=paths.root)
            for tx in txs:
                if not tx.html_proof_relative_path:
                    continue
                hp = paths.resolve_relative(tx.html_proof_relative_path)
                if not hp.exists():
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
                except Exception:
                    continue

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
    return retained


def delete_approved_raw_evidence(
    paths: ProjectPaths,
    registry: AccountRegistry,
    *,
    transaction_id: str,
    account_id: str,
    approval_id: str,
    active_session: Optional[TemporaryRollbackSession] = None,
    check_master: bool = True,
) -> Dict[str, Any]:
    """Execute the single centralized 13-step validated raw evidence deletion."""
    # Step 11 (early check): load persisted owner deletion approval record
    approval = load_deletion_approval(paths, approval_id)
    if approval.get("transaction_id") != transaction_id or approval.get("account_id") != account_id:
        raise PermissionError(
            f"Deletion approval '{approval_id}' belongs to Tx {approval.get('transaction_id')} "
            f"({approval.get('account_id')}), not Tx {transaction_id} ({account_id})."
        )

    approved_files: Dict[str, str] = dict(approval.get("raw_file_hashes") or {})
    if not approved_files:
        raise ValueError("Deletion approval lists zero raw files.")

    # Steps 7, 8, 9, 10: Verify canonical Excel, Master workbook, JSON consistency, HTML proof & hyperlink
    integrity = verify_transaction_integrity(
        paths, registry, transaction_id, check_master=check_master
    )
    if not integrity["ok"]:
        raise RuntimeError(
            f"Refusing raw evidence deletion: transaction '{transaction_id}' failed integrity "
            f"verification: {integrity['errors']}"
        )

    # Step 4 & 5: Verify finalized HTML proof exists, matches approved hash, and extract embedded bytes
    html_rel = str(approval["html_proof_relative_path"])
    html_abs = paths.resolve_relative(html_rel)
    if not html_abs.exists():
        raise FileNotFoundError(f"Finalized HTML proof missing: {html_rel}")

    proof_verify = verify_html_proof(
        html_abs, expected_html_sha256=approval["html_proof_sha256"]
    )
    if not proof_verify["ok"]:
        raise RuntimeError(f"HTML proof verification failed before deletion: {proof_verify['errors']}")

    extracted_by_sha: Dict[str, bytes] = {}
    for entry in extract_embedded_files(html_abs):
        extracted_by_sha[entry["actual_sha256"]] = entry["bytes"]

    # Steps 1, 2, 3, 6: Validate every target path & hash BEFORE deleting any file!
    verified_targets: List[tuple[str, Path, str]] = []
    for rel_path, approved_sha in approved_files.items():
        candidate_path = paths.root / Path(rel_path)
        safe_path = assert_safe_z_raw_target(
            paths, registry, candidate_path, expected_account_id=account_id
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
        verified_targets.append((rel_path, safe_path, current_sha))

    # Locate account JSON sidecar to persistently record deletion approval & audit trail (Step 12)
    acc = registry.get_account(account_id)
    assert acc is not None
    ev_dir = html_abs.parent
    year = int(ev_dir.parent.name) if ev_dir.parent.name.isdigit() else datetime.now().year
    wb_path = paths.account_workbook(acc.relative_folder, year)

    def _perform_locked_deletion() -> Dict[str, Any]:
        if active_session is not None:
            active_session.update_stage("DELETING_RAW")

        deleted_rel_paths: List[str] = []
        now_iso = datetime.now().isoformat(timespec="seconds")

        # Step 13: Re-check hash IMMEDIATELY before each individual unlink()!
        for rel_path, safe_path, expected_sha in verified_targets:
            # Final race-condition / tamper guard right before unlink
            rechecked_safe = assert_safe_z_raw_target(
                paths, registry, safe_path, expected_account_id=account_id
            )
            final_sha = sha256_file(rechecked_safe)
            if final_sha != expected_sha:
                raise ValueError(
                    f"ABORTED DELETION AT FINAL CHECK: '{rel_path}' modified immediately prior to deletion!"
                )
            rechecked_safe.unlink()
            deleted_rel_paths.append(rel_path)
            if active_session is not None:
                active_session.record_deleted_raw_file(rel_path)

        # Persist deletion approval metadata in transaction JSON (Excel & HTML remain untouched!)
        txs, _ = parse_canonical_workbook(wb_path, acc, project_root=paths.root)
        target_tx = next((t for t in txs if t.transaction_id == transaction_id), None)
        if target_tx is not None:
            merged_tx, _ = merge_and_sync_json_from_excel(
                paths, ev_dir, target_tx, write_updated_json=False
            )
            merged_tx.owner_approval["raw_deletion_approved"] = True
            merged_tx.owner_approval["raw_deletion_approved_at"] = approval["approved_at"]
            merged_tx.owner_approval["raw_deletion_approval_id"] = approval_id
            merged_tx.owner_approval["raw_deleted_at"] = now_iso
            merged_tx.owner_approval["deleted_raw_files"] = deleted_rel_paths
            write_transaction_json(ev_dir, merged_tx)

        mark_approval_consumed(paths, approval_id)
        return {
            "ok": True,
            "transaction_id": transaction_id,
            "account_id": account_id,
            "approval_id": approval_id,
            "deleted_raw_files": deleted_rel_paths,
            "html_proof_verified": html_rel,
            "deleted_at": now_iso,
        }

    if active_session is not None:
        return _perform_locked_deletion()

    with ExecutionLock(paths.temporary_dir, owner_script="evidence_cleanup.py"):
        return _perform_locked_deletion()
