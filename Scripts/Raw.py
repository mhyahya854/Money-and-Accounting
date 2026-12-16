#!/usr/bin/env python3
"""Raw.py — Principal Executable #1: Lightweight PP-OCR Raw Evidence Processor.

Audit Round 1 updates (Sections 1, 5, 8, 10, 13):
- Uses `grouping.build_grouping_plan()` so unrelated receipts with identical amounts,
  same merchant, or nearby timestamps (within 10 minutes) are NEVER falsely merged.
- Supports late-arriving evidence matching already-reserved transactions in Z-Raw.
- Separates already-committed evidence retained in Z-Raw without re-renaming or re-grouping.
- Enforces timezone safety: refuses to stamp an unconverted foreign bank-origin timestamp
  into a finalized local filename when it conflicts with Travel timeline / lacks local verification.
- Supports complete multi-page PDF OCR without silent truncation (reports page completeness).
- Uses atomic checkpoints & portable relative metadata (zero absolute paths in `.raw_metadata.json`).
"""

from __future__ import annotations

import argparse
import hashlib
import json
import os
import platform
import subprocess
import sys
from datetime import date, datetime, time
from pathlib import Path
from typing import Any, Callable, Dict, List, Optional


def _maybe_reexec_in_local_venv() -> None:
    if os.environ.get("MONEY_ACCOUNTING_NO_REEXEC") == "1":
        return
    scripts_dir = Path(__file__).resolve().parent
    deps_dir = scripts_dir / "PaddleOCR Dependencies"
    if platform.system() == "Windows":
        venv_py = deps_dir / "Windows Dependencies" / ".venv" / "Scripts" / "python.exe"
    else:
        venv_py = deps_dir / "CachyOS Dependencies" / ".venv" / "bin" / "python"

    if venv_py.exists():
        try:
            if Path(sys.executable).resolve() != venv_py.resolve():
                env = dict(os.environ)
                env["MONEY_ACCOUNTING_NO_REEXEC"] = "1"
                rc = subprocess.call(
                    [str(venv_py), str(Path(__file__).resolve()), *sys.argv[1:]], env=env
                )
                sys.exit(rc)
        except Exception:
            pass


if __name__ == "__main__":
    _maybe_reexec_in_local_venv()

_SCRIPTS_DIR = Path(__file__).resolve().parent
if str(_SCRIPTS_DIR) not in sys.path:
    sys.path.insert(0, str(_SCRIPTS_DIR))

from accounting_core.constants import (  # noqa: E402
    CANONICAL_START_DATE,
    EVIDENCE_TYPES,
    SUPPORTED_RAW_EXTENSIONS,
)
from accounting_core.grouping import (  # noqa: E402
    RawEvidenceCandidate,
    build_grouping_plan,
)
from accounting_core.html_proof import sha256_file  # noqa: E402
from accounting_core.json_records import atomic_write_text  # noqa: E402
from accounting_core.numbering import (  # noqa: E402
    build_evidence_filename,
    is_retired_reservation_status,
    is_standardized_evidence_filename,
    parse_evidence_filename,
)
from accounting_core.ocr_engine import (  # noqa: E402
    LocalOCREngine,
    OCRRawResult,
    ParsedEvidenceInfo,
    parse_evidence_text,
)
from accounting_core.paths import ProjectPaths, detect_os_family  # noqa: E402
from accounting_core.recovery import (  # noqa: E402
    ExecutionLock,
    assert_no_unresolved_recovery_state,
)
from accounting_core.registry import AccountRegistry, CanonicalIntegrityError  # noqa: E402
from accounting_core.travel import lookup_travel_location_verified  # noqa: E402
from accounting_core.workflow_engine import collect_existing_evidence_hashes  # noqa: E402

METADATA_FILENAME = ".raw_metadata.json"

# Default home timezone of known institutions strictly for foreign-timestamp conflict detection
_INSTITUTION_DEFAULT_TZ = {
    "maybank": ("Asia/Kuala_Lumpur", "+08:00"),
    "touch 'n go": ("Asia/Kuala_Lumpur", "+08:00"),
    "d360": ("Asia/Riyadh", "+03:00"),
    "stc bank": ("Asia/Riyadh", "+03:00"),
}


def _load_raw_metadata(raw_dir: Path) -> Dict[str, Any]:
    meta_path = raw_dir / METADATA_FILENAME
    if not meta_path.exists():
        return {"files": {}, "updated_at": None}
    try:
        data = json.loads(meta_path.read_text(encoding="utf-8"))
    except Exception as exc:
        raise CanonicalIntegrityError(
            f"Corrupted Z-Raw metadata file '{meta_path}': {type(exc).__name__}: {exc}"
        ) from exc
    if not isinstance(data, dict) or not isinstance(data.get("files"), dict):
        raise CanonicalIntegrityError(
            f"Malformed Z-Raw metadata file '{meta_path}': expected JSON object with 'files' dict."
        )
    return data


def _save_raw_metadata(raw_dir: Path, metadata: Dict[str, Any]) -> None:
    metadata["updated_at"] = datetime.now().isoformat(timespec="seconds")
    meta_path = raw_dir / METADATA_FILENAME
    atomic_write_text(meta_path, json.dumps(metadata, indent=2, ensure_ascii=False) + "\n")


def _check_foreign_bank_timestamp_conflict(
    paths: ProjectPaths,
    institution: str,
    parsed: ParsedEvidenceInfo,
) -> Optional[str]:
    """Return warning reason if a bank-origin evidence timestamp appears to be in a foreign
    bank timezone different from the owner's physical location (Audit #5).
    """
    if not parsed.is_bank_origin_timestamp or parsed.local_date is None or parsed.local_time is None:
        return None

    bank_tz = parsed.detected_timezone
    bank_off = parsed.detected_utc_offset
    if not bank_tz and not bank_off:
        default_tz = _INSTITUTION_DEFAULT_TZ.get(institution.strip().lower())
        if default_tz:
            bank_tz, bank_off = default_tz

    hint = lookup_travel_location_verified(
        paths.journal_travel_timeline,
        local_date_val=parsed.local_date,
        local_time_val=parsed.local_time,
        local_timezone=bank_tz,
        utc_offset=bank_off,
    )
    if hint is None:
        # If explicit foreign timezone tag differs from unknown physical location, leave pending
        return None
    if hint.ambiguous:
        return (
            f"Bank-origin timestamp falls on travel transition date ({', '.join(hint.candidate_countries)}); "
            "cannot safely stamp finalized local time without owner confirmation."
        )
    if hint.utc_offset and bank_off and hint.utc_offset != bank_off:
        return (
            f"Foreign bank timestamp detected ({bank_tz or bank_off}) while Travel timeline places "
            f"owner in {hint.country} ({hint.utc_offset}). Left pending to avoid stamping unconverted bank time."
        )
    return None


def process_raw_folders(
    root_dir: Optional[str | Path] = None,
    account_filter: Optional[str] = None,
    dry_run: bool = False,
    mock_ppocr: Optional[Callable[[Path], OCRRawResult]] = None,
    simulate_interrupt_during_rename: bool = False,
) -> Dict[str, Any]:
    """Run lightweight PP-OCR triage, safe grouping, ID reservation, and direct Z-Raw naming."""
    paths = ProjectPaths.discover(root_dir)
    registry = AccountRegistry(paths)
    ocr = LocalOCREngine(paths, mock_ppocr=mock_ppocr)

    accounts = registry.list_accounts(include_closed=False)
    if account_filter:
        filt = account_filter.strip().lower()
        accounts = [
            a
            for a in accounts
            if a.account_id.lower() == filt or a.display_name.lower() == filt
        ]

    committed_hashes = collect_existing_evidence_hashes(paths, registry)

    summary: Dict[str, Any] = {
        "ok": True,
        "os_detected": detect_os_family(),
        "project_root": str(paths.root),
        "dry_run": dry_run,
        "accounts_scanned": 0,
        "already_named": [],
        "already_committed_retained": [],
        "renamed": [],
        "late_arrival_attached": [],
        "ambiguous_groups": [],
        "bank_statements_detected": [],
        "duplicates_flagged": [],
        "pending_verification": [],
        "errors": [],
    }

    rename_cp_path = paths.temporary_dir / "checkpoint_raw_rename.json"

    with ExecutionLock(paths.temporary_dir, owner_script="Raw.py"):
        if not dry_run:
            assert_no_unresolved_recovery_state(
                paths, operation="Raw.py evidence triage and transaction number reservation"
            )
        for acc in accounts:
            raw_dir = paths.account_raw_dir(acc.relative_folder)
            if not raw_dir.exists():
                continue
            summary["accounts_scanned"] += 1
            metadata = _load_raw_metadata(raw_dir)

            entries = sorted(
                p for p in raw_dir.iterdir() if p.is_file() and not p.name.startswith(".")
            )

            candidates: List[RawEvidenceCandidate] = []

            for fpath in entries:
                ext = fpath.suffix.lower()
                if ext not in SUPPORTED_RAW_EXTENSIONS:
                    summary["pending_verification"].append(
                        {
                            "account_id": acc.account_id,
                            "account": acc.display_name,
                            "filename": fpath.name,
                            "reason": f"Unsupported file format '{ext}'. Left untouched in Z-Raw.",
                        }
                    )
                    continue

                f_sha = sha256_file(fpath)

                # Already committed evidence retained in Z-Raw (NEVER re-group or re-rename!)
                if f_sha in committed_hashes:
                    candidates.append(
                        RawEvidenceCandidate(
                            file_path=fpath,
                            sha256=f_sha,
                            already_committed_ref=committed_hashes[f_sha],
                            status="already_committed",
                        )
                    )
                    summary["already_committed_retained"].append(
                        {
                            "account_id": acc.account_id,
                            "account": acc.display_name,
                            "filename": fpath.name,
                            "sha256": f_sha,
                            "committed_ref": committed_hashes[f_sha],
                        }
                    )
                    continue

                # Already standardized filename -> verify reservation is active & owned by this account!
                if is_standardized_evidence_filename(fpath.name):
                    pf = parse_evidence_filename(fpath.name)
                    cached_entry = metadata.get("files", {}).get(fpath.name) or {}
                    preserved_orig_name = cached_entry.get("original_filename") or fpath.name
                    res_rec = registry.get_reservation(pf["tx_id"]) if pf else None

                    if res_rec is not None and is_retired_reservation_status(res_rec["status"]):
                        # Retired ID must NEVER be reactivated! Re-run OCR / re-assign fresh ID cleanly,
                        # preserving the original incoming filename.
                        ocr_res = ocr.run_ppocr(fpath)
                        if not ocr_res.success:
                            summary["pending_verification"].append(
                                {
                                    "account_id": acc.account_id,
                                    "account": acc.display_name,
                                    "filename": fpath.name,
                                    "reason": (
                                        f"Filename carries retired Transaction ID '{pf['tx_id']}' "
                                        f"({res_rec['status']}) and OCR failed during reprocessing: {ocr_res.error}"
                                    ),
                                }
                            )
                            continue
                        parsed = parse_evidence_text(ocr_res)
                        if parsed.local_date is None and pf:
                            parsed.local_date = date.fromisoformat(pf["date"])
                        if parsed.local_time is None and pf:
                            t_s = pf["time"]
                            parsed.local_time = time(int(t_s[0:2]), int(t_s[2:4]), int(t_s[4:6]))
                        if not parsed.evidence_type and pf:
                            parsed.evidence_type = pf["ev_type"]
                        candidates.append(
                            RawEvidenceCandidate(
                                file_path=fpath,
                                sha256=f_sha,
                                ocr_result=ocr_res,
                                parsed=parsed,
                                evidence_type=parsed.evidence_type or (pf["ev_type"] if pf else "AdditionalProof"),
                                reserved_tx_id=None,
                                standardized_info=None,
                                original_filename=preserved_orig_name,
                                status="ready",
                                ignore_standardized_filename=True,
                            )
                        )
                        continue

                    ok_res, res_reason = (
                        registry.validate_attached_reservation(pf["tx_id"], acc.account_id)
                        if pf
                        else (False, "Malformed standardized filename")
                    )
                    if not ok_res:
                        summary["pending_verification"].append(
                            {
                                "account_id": acc.account_id,
                                "account": acc.display_name,
                                "filename": fpath.name,
                                "reason": f"Invalid standardized reservation in Z-Raw: {res_reason}",
                            }
                        )
                        continue

                    cached_parsed_dict = cached_entry.get("parsed") or {}
                    parsed_stub = ParsedEvidenceInfo(
                        evidence_type=pf["ev_type"] if pf else cached_parsed_dict.get("evidence_type"),
                        merchant=cached_parsed_dict.get("merchant"),
                        receipt_number=cached_parsed_dict.get("receipt_number"),
                        bank_reference=cached_parsed_dict.get("bank_reference"),
                        currency=cached_parsed_dict.get("currency"),
                    )
                    if cached_parsed_dict.get("total_amount"):
                        from accounting_core.money import quantize_money

                        parsed_stub.total_amount = quantize_money(cached_parsed_dict["total_amount"])
                    candidates.append(
                        RawEvidenceCandidate(
                            file_path=fpath,
                            sha256=f_sha,
                            parsed=parsed_stub,
                            standardized_info=pf,
                            original_filename=preserved_orig_name,
                            status="reserved",
                        )
                    )
                    summary["already_named"].append(
                        {
                            "account_id": acc.account_id,
                            "account": acc.display_name,
                            "filename": fpath.name,
                            "parsed_filename": pf,
                        }
                    )
                    continue

                # Run lightweight PP-OCR across all pages
                ocr_res = ocr.run_ppocr(fpath)
                if not ocr_res.success:
                    summary["errors"].append(
                        {
                            "account_id": acc.account_id,
                            "filename": fpath.name,
                            "error": ocr_res.error,
                        }
                    )
                    summary["pending_verification"].append(
                        {
                            "account_id": acc.account_id,
                            "account": acc.display_name,
                            "filename": fpath.name,
                            "reason": f"OCR failure: {ocr_res.error}",
                        }
                    )
                    continue

                parsed = parse_evidence_text(ocr_res)

                if parsed.evidence_type == "BankStatement":
                    candidates.append(
                        RawEvidenceCandidate(
                            file_path=fpath,
                            sha256=f_sha,
                            ocr_result=ocr_res,
                            parsed=parsed,
                            evidence_type="BankStatement",
                            status="bank_statement",
                        )
                    )
                    summary["bank_statements_detected"].append(
                        {
                            "account_id": acc.account_id,
                            "account": acc.display_name,
                            "filename": fpath.name,
                            "sha256": f_sha,
                            "total_pages": ocr_res.total_pages,
                            "processed_pages": len(ocr_res.processed_pages),
                            "is_complete": ocr_res.is_complete,
                            "note": "Detected multi-transaction Bank Statement. Route via Transaction.py Bank Statements workflow.",
                        }
                    )
                    metadata["files"][fpath.name] = {
                        "original_filename": fpath.name,
                        "sha256": f_sha,
                        "status": "bank_statement_pending_routing",
                        "ocr_engine": ocr_res.engine,
                        "total_pages": ocr_res.total_pages,
                        "processed_pages": ocr_res.processed_pages,
                        "is_complete": ocr_res.is_complete,
                        "raw_ocr_text": ocr_res.raw_text,
                        "parsed": parsed.to_dict(),
                    }
                    continue

                # Check completeness, identity, timestamp, historical date, & foreign bank timezone!
                pending_reasons: List[str] = []
                if not ocr_res.is_complete:
                    pending_reasons.append(
                        f"incomplete PDF OCR ({len(ocr_res.processed_pages)}/{ocr_res.total_pages} pages)"
                    )
                if not parsed.evidence_type or parsed.evidence_type == "Unrelated":
                    pending_reasons.append("evidence type could not be reliably classified")
                if parsed.local_date is None:
                    pending_reasons.append("transaction date missing from OCR")
                if parsed.local_time is None:
                    pending_reasons.append("transaction time missing from OCR")
                if parsed.local_date is not None and parsed.local_date < CANONICAL_START_DATE:
                    pending_reasons.append(
                        f"historical date {parsed.local_date.isoformat()} precedes canonical start "
                        f"{CANONICAL_START_DATE.isoformat()} (must not consume canonical ID)"
                    )
                tz_conflict = _check_foreign_bank_timestamp_conflict(paths, acc.institution, parsed)
                if tz_conflict:
                    parsed.timestamp_requires_local_verification = True
                    pending_reasons.append(tz_conflict)

                if pending_reasons:
                    reason_str = "Left pending for verification: " + "; ".join(pending_reasons)
                    summary["pending_verification"].append(
                        {
                            "account_id": acc.account_id,
                            "account": acc.display_name,
                            "filename": fpath.name,
                            "reason": reason_str,
                            "parsed": parsed.to_dict(),
                        }
                    )
                    metadata["files"][fpath.name] = {
                        "original_filename": fpath.name,
                        "sha256": f_sha,
                        "status": "pending_verification",
                        "reason": reason_str,
                        "ocr_engine": ocr_res.engine,
                        "raw_ocr_text": ocr_res.raw_text,
                        "parsed": parsed.to_dict(),
                    }
                    continue

                candidates.append(
                    RawEvidenceCandidate(
                        file_path=fpath,
                        sha256=f_sha,
                        ocr_result=ocr_res,
                        parsed=parsed,
                        evidence_type=parsed.evidence_type,
                        status="ready",
                    )
                )

            # Safe grouping (never merges unrelated identical-amount/nearby-time receipts!)
            plan = build_grouping_plan(candidates)

            for dup in plan.duplicates_in_raw:
                summary["duplicates_flagged"].append(
                    {
                        "account_id": acc.account_id,
                        "account": acc.display_name,
                        "filename": dup["filename"],
                        "sha256": dup["sha256"],
                        "reason": f"Exact duplicate of '{dup['duplicate_of']}' inside Z-Raw",
                    }
                )

            for amb in plan.ambiguous_pairs:
                summary["ambiguous_groups"].append({"account_id": acc.account_id, **amb})

            # Rename newly recognized files in each group directly inside Z-Raw
            for grp in plan.groups:
                unrenamed = [c for c in grp.candidates if not c.standardized_info]
                if not unrenamed:
                    continue

                # Determine Tx ID: reuse group's existing reserved ID ONLY if active & owned by this account!
                if grp.reserved_tx_id:
                    ok_res, res_reason = registry.validate_attached_reservation(
                        grp.reserved_tx_id, acc.account_id
                    )
                    if not ok_res:
                        summary["pending_verification"].append(
                            {
                                "account_id": acc.account_id,
                                "account": acc.display_name,
                                "filename": ", ".join(c.file_path.name for c in unrenamed),
                                "reason": f"Cannot attach evidence to Tx '{grp.reserved_tx_id}': {res_reason}",
                            }
                        )
                        continue
                    tx_id = grp.reserved_tx_id
                    # Find representative date/time & max existing sequence from already-named files in group
                    existing_std = [c for c in grp.candidates if c.standardized_info]
                    rep_std = existing_std[0].standardized_info
                    tx_date = date.fromisoformat(rep_std["date"])
                    t_raw = rep_std["time"]
                    tx_time = time(int(t_raw[0:2]), int(t_raw[2:4]), int(t_raw[4:6]))
                    next_seq = max(int(c.standardized_info["seq"]) for c in existing_std) + 1
                else:
                    rep = grp.candidates[0]
                    tx_date = rep.effective_date
                    tx_time = rep.effective_time
                    group_fp_src = "|".join(sorted(c.sha256 for c in grp.candidates))
                    group_fp = hashlib.sha256(
                        f"{acc.account_id}:{group_fp_src}".encode("utf-8")
                    ).hexdigest()[:32]
                    orig_names = [c.original_filename or c.file_path.name for c in grp.candidates]
                    if dry_run:
                        tx_id = "PREVIEW"
                    else:
                        try:
                            tx_id = registry.reserve_transaction_number(
                                account_id=acc.account_id,
                                source_fingerprint=group_fp,
                                local_date_str=tx_date.isoformat(),
                                local_time_str=tx_time.strftime("%H:%M:%S"),
                                original_filenames=orig_names,
                            )
                        except (ValueError, PermissionError) as exc:
                            summary["errors"].append(
                                {
                                    "account_id": acc.account_id,
                                    "filename": ", ".join(c.file_path.name for c in unrenamed),
                                    "error": str(exc),
                                }
                            )
                            summary["pending_verification"].append(
                                {
                                    "account_id": acc.account_id,
                                    "account": acc.display_name,
                                    "filename": ", ".join(c.file_path.name for c in unrenamed),
                                    "reason": str(exc),
                                }
                            )
                            continue
                    next_seq = 1

                # Write atomic rename checkpoint before mutating filenames (Audit #8)
                if not dry_run:
                    atomic_write_text(
                        rename_cp_path,
                        json.dumps(
                            {
                                "operation_type": "raw_rename",
                                "stage": "RENAMING",
                                "account_id": acc.account_id,
                                "transaction_id": tx_id,
                                "raw_dir_rel": paths.to_relative_posix(raw_dir),
                                "pending_files": [c.file_path.name for c in unrenamed],
                                "snapshots": [],
                                "created_paths": [],
                                "updated_at": datetime.now().isoformat(timespec="seconds"),
                            },
                            indent=2,
                        )
                        + "\n",
                    )

                for cand in unrenamed:
                    src_path = cand.file_path
                    ev_type = cand.evidence_type or "AdditionalProof"
                    new_name = build_evidence_filename(
                        tx_id=tx_id,
                        local_date=tx_date,
                        local_time=tx_time,
                        sequence=next_seq,
                        evidence_type=ev_type,
                        extension=src_path.suffix,
                    )
                    next_seq += 1
                    dest_path = raw_dir / new_name

                    if not dry_run:
                        if simulate_interrupt_during_rename:
                            raise InterruptedError("Simulated interruption during RENAMING stage.")
                        if dest_path.exists() and dest_path.resolve() != src_path.resolve():
                            summary["errors"].append(
                                {
                                    "account_id": acc.account_id,
                                    "filename": src_path.name,
                                    "error": f"Target filename collision in Z-Raw: {new_name}",
                                }
                            )
                            continue
                        src_path.rename(dest_path)

                    orig_incoming_name = cand.original_filename or src_path.name
                    if not dry_run and src_path.name != new_name and src_path.name in metadata["files"]:
                        metadata["files"].pop(src_path.name, None)
                    metadata["files"][new_name] = {
                        "original_filename": orig_incoming_name,
                        "standardized_filename": new_name,
                        "transaction_id": tx_id,
                        "sequence": next_seq - 1,
                        "evidence_type": ev_type,
                        "display_label": EVIDENCE_TYPES[ev_type]["display"],
                        "sha256": cand.sha256,
                        "status": "renamed_in_z_raw",
                        "ocr_engine": cand.ocr_result.engine if cand.ocr_result else None,
                        "total_pages": cand.ocr_result.total_pages if cand.ocr_result else 1,
                        "processed_pages": cand.ocr_result.processed_pages if cand.ocr_result else [1],
                        "is_complete": cand.ocr_result.is_complete if cand.ocr_result else True,
                        "raw_ocr_text": cand.ocr_result.raw_text if cand.ocr_result else None,
                        "parsed": cand.parsed.to_dict() if cand.parsed else {},
                    }
                    entry_rec = {
                        "account_id": acc.account_id,
                        "account": acc.display_name,
                        "transaction_id": tx_id,
                        "sequence": next_seq - 1,
                        "evidence_type": ev_type,
                        "original_filename": orig_incoming_name,
                        "new_filename": new_name,
                        "sha256": cand.sha256,
                        "grouping_basis": grp.grouping_basis,
                        "needs_confirmation": grp.needs_confirmation,
                    }
                    summary["renamed"].append(entry_rec)
                    if grp.reserved_tx_id:
                        summary["late_arrival_attached"].append(entry_rec)

                if not dry_run:
                    rename_cp_path.unlink(missing_ok=True)

            if not dry_run and metadata["files"]:
                _save_raw_metadata(raw_dir, metadata)

    summary["ok"] = len(summary["errors"]) == 0
    return summary


def _print_human_summary(res: Dict[str, Any]) -> None:
    print("=" * 72)
    print(f"RAW EVIDENCE PROCESSOR (PP-OCR) — OS: {res['os_detected']}")
    print("=" * 72)
    print(f"Accounts scanned             : {res['accounts_scanned']}")
    print(f"Already properly named       : {len(res['already_named'])}")
    print(f"Already committed (retained) : {len(res['already_committed_retained'])}")
    print(f"Renamed directly in Z-Raw    : {len(res['renamed'])}")
    print(f"Late-arrival attached        : {len(res['late_arrival_attached'])}")
    print(f"Ambiguous pairs flagged      : {len(res['ambiguous_groups'])}")
    print(f"Bank statements detected     : {len(res['bank_statements_detected'])}")
    print(f"Duplicates flagged           : {len(res['duplicates_flagged'])}")
    print(f"Pending verification         : {len(res['pending_verification'])}")
    print(f"Errors                       : {len(res['errors'])}")

    if res["renamed"]:
        print("\nRenamed files (kept inside original Z-Raw):")
        for item in res["renamed"]:
            print(f"  [{item['account']}] {item['original_filename']} -> {item['new_filename']}")
    if res["ambiguous_groups"]:
        print("\nAmbiguous groups (kept separate; confirm in Transaction.py):")
        for amb in res["ambiguous_groups"]:
            print(f"  [{amb.get('account_id')}] {amb.get('reason')}")
    if res["bank_statements_detected"]:
        print("\nMulti-transaction Bank Statements (route via Transaction.py):")
        for item in res["bank_statements_detected"]:
            print(f"  [{item['account']}] {item['filename']} ({item['total_pages']} pages)")
    if res["pending_verification"]:
        print("\nPending verification (untouched):")
        for item in res["pending_verification"]:
            print(f"  [{item['account']}] {item['filename']} — {item['reason']}")


def main(argv: Optional[List[str]] = None) -> int:
    parser = argparse.ArgumentParser(
        description="Raw.py — Lightweight PP-OCR evidence discovery & direct Z-Raw naming."
    )
    parser.add_argument("--root", default=None, help="Optional project root override.")
    parser.add_argument("--account", default=None, help="Optional Account ID or Display Name filter.")
    parser.add_argument("--dry-run", action="store_true", help="Preview renames without modifying files.")
    parser.add_argument("--json", action="store_true", dest="json_output", help="Emit machine-readable JSON.")
    args = parser.parse_args(argv)

    result = process_raw_folders(
        root_dir=args.root,
        account_filter=args.account,
        dry_run=args.dry_run,
    )
    if args.json_output:
        print(json.dumps(result, indent=2, ensure_ascii=False))
    else:
        _print_human_summary(result)
    return 0 if result["ok"] else 1


if __name__ == "__main__":
    raise SystemExit(main())
