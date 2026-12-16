"""Genuine owner approval workflow separation (`approvals.py`).

Audit Round 1 fix (Section 7 — Enforce Genuine Owner Approval):
- Separates:
  1. Preparing a transaction proposal (`create_commit_proposal`)
  2. Reviewing a proposal (`load_proposal`)
  3. Owner approving commit (`record_owner_commit_approval` — interactive human confirmation
     bound to exact canonical `payload_sha256` and every source file's `sha256`)
  4. Committing an approved proposal (`verify_commit_approval` — IMMEDIATELY invalidates
     approval if ANY field in payload or ANY byte in source evidence changed!)
  5. Owner approving raw evidence deletion (`record_owner_deletion_approval` — separate step
     bound to finalized `html_proof_sha256` and every raw file's exact relative path + `sha256`)
  6. Executing approved deletion (`verify_deletion_approval` inside `evidence_cleanup.py`).
- All persisted proposals & approvals live inside `Scripts/Z-Temporary/` using portable
  project-relative POSIX paths and atomic writes (`os.replace`).

Security Boundary Note (Transparent Limitation):
This local approval mechanism prevents normal AI automation workflows from self-approving via
CLI Boolean flags and cryptographically binds owner approval to exact reviewed payloads and
file hashes. Because the system runs locally without an external KMS or separate OS privilege
account, any process running with full filesystem write permissions under the same OS user
account could theoretically tamper with local files in `Z-Temporary/`.
"""

from __future__ import annotations

import hashlib
import json
import uuid
from datetime import datetime
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple

from .html_proof import sha256_file
from .json_records import atomic_write_text
from .paths import ProjectPaths


def canonical_payload_digest(payload: Dict[str, Any]) -> str:
    """Compute a deterministic SHA-256 digest of a normalized transaction payload dict."""
    serialized = json.dumps(payload, sort_keys=True, separators=(",", ":"), ensure_ascii=False)
    return hashlib.sha256(serialized.encode("utf-8")).hexdigest()


def _proposals_dir(paths: ProjectPaths) -> Path:
    return paths.temporary_dir / "proposals"


def _approvals_dir(paths: ProjectPaths) -> Path:
    return paths.temporary_dir / "approvals"


def _normalize_payload_evidence_paths(paths: ProjectPaths, payload: Dict[str, Any]) -> Tuple[Dict[str, Any], Dict[str, str]]:
    """Normalize evidence paths in a proposal to portable project-relative POSIX paths and compute SHA-256."""
    cloned = json.loads(json.dumps(payload))
    ev_hashes: Dict[str, str] = {}
    for ev in cloned.get("evidence_files") or []:
        raw_p = Path(str(ev["path"]))
        abs_p = raw_p.resolve() if raw_p.is_absolute() else paths.resolve_relative(raw_p)
        if not abs_p.exists():
            raise FileNotFoundError(f"Evidence file not found for proposal: {ev['path']}")
        rel_p = paths.to_relative_posix(abs_p)
        ev["path"] = rel_p
        ev_hashes[rel_p] = sha256_file(abs_p)
    return cloned, ev_hashes


def create_commit_proposal(
    paths: ProjectPaths,
    payload: Dict[str, Any],
    preview: Dict[str, Any],
    prepared_by: str = "ai_assisted",
) -> Dict[str, Any]:
    """Step 1 (Prepare): Persist a reviewable proposal bound to exact payload + evidence hashes."""
    if not preview.get("validation", {}).get("ok", False):
        raise ValueError(
            f"Cannot create commit proposal while validation errors exist: "
            f"{preview.get('validation', {}).get('errors')}"
        )

    norm_payload, ev_hashes = _normalize_payload_evidence_paths(paths, payload)
    payload_sha = canonical_payload_digest(norm_payload)
    proposal_id = f"PROP-{datetime.now().strftime('%Y%m%d%H%M%S')}-{uuid.uuid4().hex[:6]}"

    record = {
        "proposal_id": proposal_id,
        "status": "PENDING_OWNER_APPROVAL",
        "created_at": datetime.now().isoformat(timespec="seconds"),
        "prepared_by": prepared_by,
        "payload_sha256": payload_sha,
        "evidence_hashes": ev_hashes,
        "payload": norm_payload,
        "preview": preview,
    }
    target = _proposals_dir(paths) / f"{proposal_id}.json"
    atomic_write_text(target, json.dumps(record, indent=2, ensure_ascii=False) + "\n")
    return record


def load_proposal(paths: ProjectPaths, proposal_id: str) -> Dict[str, Any]:
    target = _proposals_dir(paths) / f"{proposal_id}.json"
    if not target.exists():
        raise FileNotFoundError(f"Commit proposal not found: {proposal_id}")
    return json.loads(target.read_text(encoding="utf-8"))


def record_owner_commit_approval(
    paths: ProjectPaths,
    proposal_id: str,
    *,
    owner_confirmation_text: str,
    interactive_confirmed: bool = False,
) -> Dict[str, Any]:
    """Step 3 (Owner Approval for Commit): Persists a cryptographic approval binding.

    Requires explicit interactive owner confirmation (`interactive_confirmed=True`) and an
    exact confirmation phrase containing the short digest prefix so automated scripts cannot
    accidentally rubber-stamp an unreviewed proposal.
    """
    if not interactive_confirmed:
        raise PermissionError(
            "Commit approval MUST be performed interactively by the owner after reviewing the proposal."
        )
    proposal = load_proposal(paths, proposal_id)
    expected_prefix = proposal["payload_sha256"][:8].upper()
    expected_phrase = f"APPROVE {expected_prefix}"
    if owner_confirmation_text.strip().upper() != expected_phrase:
        raise PermissionError(
            f"Owner confirmation mismatch. Expected '{expected_phrase}', got '{owner_confirmation_text.strip()}'."
        )

    # Re-verify current evidence hashes right at approval time!
    for rel_p, recorded_sha in (proposal.get("evidence_hashes") or {}).items():
        abs_p = paths.resolve_relative(rel_p)
        if not abs_p.exists():
            raise FileNotFoundError(f"Evidence file disappeared before approval: {rel_p}")
        if sha256_file(abs_p) != recorded_sha:
            raise ValueError(
                f"Evidence file '{rel_p}' changed since proposal creation; regenerate proposal before approving."
            )

    approval_id = f"APPR-COMMIT-{datetime.now().strftime('%Y%m%d%H%M%S')}-{uuid.uuid4().hex[:6]}"
    approval = {
        "approval_id": approval_id,
        "action_type": "commit",
        "proposal_id": proposal_id,
        "payload_sha256": proposal["payload_sha256"],
        "evidence_hashes": dict(proposal.get("evidence_hashes") or {}),
        "approved_at": datetime.now().isoformat(timespec="seconds"),
        "approved_by_mode": "interactive_owner",
        "confirmation_token": expected_phrase,
        "used": False,
    }
    target = _approvals_dir(paths) / f"{approval_id}.json"
    atomic_write_text(target, json.dumps(approval, indent=2, ensure_ascii=False) + "\n")
    return approval


def verify_commit_approval(
    paths: ProjectPaths,
    approval_id: str,
    payload: Dict[str, Any],
) -> Dict[str, Any]:
    """Step 4 Guard: Verify persisted commit approval matches the EXACT current payload & evidence bytes.

    If ANY payload field or evidence file changed after approval, immediately invalidates approval!
    """
    target = _approvals_dir(paths) / f"{approval_id}.json"
    if not target.exists():
        raise PermissionError(
            f"Valid persisted owner commit approval '{approval_id}' not found. "
            "Run owner approval interactively before committing."
        )
    approval = json.loads(target.read_text(encoding="utf-8"))
    if approval.get("action_type") != "commit":
        raise PermissionError(f"Approval '{approval_id}' is not a commit approval.")
    if approval.get("used"):
        raise PermissionError(f"Commit approval '{approval_id}' has already been consumed.")

    norm_payload, current_ev_hashes = _normalize_payload_evidence_paths(paths, payload)
    current_digest = canonical_payload_digest(norm_payload)
    if current_digest != approval.get("payload_sha256"):
        raise PermissionError(
            f"APPROVAL INVALIDATED: Transaction payload changed after owner approval "
            f"(approved digest {approval.get('payload_sha256', '')[:12]}... != current {current_digest[:12]}...). "
            "Obtain fresh owner approval for the modified transaction."
        )

    approved_ev = approval.get("evidence_hashes") or {}
    if current_ev_hashes != approved_ev:
        raise PermissionError(
            "APPROVAL INVALIDATED: One or more evidence files changed or were substituted after owner approval."
        )
    return approval


def mark_approval_consumed(paths: ProjectPaths, approval_id: str) -> None:
    target = _approvals_dir(paths) / f"{approval_id}.json"
    if target.exists():
        data = json.loads(target.read_text(encoding="utf-8"))
        data["used"] = True
        data["consumed_at"] = datetime.now().isoformat(timespec="seconds")
        atomic_write_text(target, json.dumps(data, indent=2, ensure_ascii=False) + "\n")


def record_owner_deletion_approval(
    paths: ProjectPaths,
    *,
    transaction_id: str,
    account_id: str,
    html_proof_relative_path: str,
    html_proof_sha256: str,
    raw_file_hashes: Dict[str, str],
    owner_confirmation_text: str,
    interactive_confirmed: bool = False,
) -> Dict[str, Any]:
    """Step 5 (Separate Owner Approval for Raw Evidence Deletion):
    Bound specifically to transaction_id, finalized html_proof_sha256, and every raw file's exact
    project-relative path and current SHA-256 hash.
    """
    if not interactive_confirmed:
        raise PermissionError(
            "Raw evidence deletion approval MUST be granted interactively by the owner after inspecting HTML proof."
        )
    if not raw_file_hashes:
        raise ValueError("Cannot create deletion approval for zero raw files.")

    expected_prefix = html_proof_sha256[:8].upper()
    expected_phrase = f"DELETE {expected_prefix}"
    if owner_confirmation_text.strip().upper() != expected_phrase:
        raise PermissionError(
            f"Deletion confirmation mismatch. Expected '{expected_phrase}', got '{owner_confirmation_text.strip()}'."
        )

    approval_id = f"APPR-DELETE-{datetime.now().strftime('%Y%m%d%H%M%S')}-{uuid.uuid4().hex[:6]}"
    approval = {
        "approval_id": approval_id,
        "action_type": "delete_raw",
        "transaction_id": transaction_id,
        "account_id": account_id,
        "html_proof_relative_path": html_proof_relative_path,
        "html_proof_sha256": html_proof_sha256,
        "raw_file_hashes": dict(raw_file_hashes),
        "approved_at": datetime.now().isoformat(timespec="seconds"),
        "approved_by_mode": "interactive_owner",
        "confirmation_token": expected_phrase,
        "used": False,
    }
    target = _approvals_dir(paths) / f"{approval_id}.json"
    atomic_write_text(target, json.dumps(approval, indent=2, ensure_ascii=False) + "\n")
    return approval


def load_deletion_approval(paths: ProjectPaths, approval_id: str) -> Dict[str, Any]:
    target = _approvals_dir(paths) / f"{approval_id}.json"
    if not target.exists():
        raise PermissionError(
            f"Valid persisted owner deletion approval '{approval_id}' not found."
        )
    approval = json.loads(target.read_text(encoding="utf-8"))
    if approval.get("action_type") != "delete_raw":
        raise PermissionError(f"Approval '{approval_id}' is not a raw-evidence deletion approval.")
    if approval.get("used"):
        raise PermissionError(f"Deletion approval '{approval_id}' has already been consumed.")
    return approval


def cleanup_proposal_and_approval(
    paths: ProjectPaths,
    proposal_id: Optional[str] = None,
    approval_id: Optional[str] = None,
) -> None:
    if proposal_id:
        (_proposals_dir(paths) / f"{proposal_id}.json").unlink(missing_ok=True)
    if approval_id:
        (_approvals_dir(paths) / f"{approval_id}.json").unlink(missing_ok=True)
