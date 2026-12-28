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
import sys
from datetime import date, datetime, time, timedelta
from pathlib import Path
from typing import Any, Callable, Dict, List, Optional
from zoneinfo import ZoneInfo

_SCRIPTS_DIR = Path(__file__).resolve().parent
if str(_SCRIPTS_DIR) not in sys.path:
    sys.path.insert(0, str(_SCRIPTS_DIR))

from accounting_core.paths import (  # noqa: E402
    ProjectPaths,
    atomic_write_json,
    detect_os_family,
    reexec_in_local_venv,
)

if __name__ == "__main__":
    reexec_in_local_venv(__file__)

from accounting_core.constants import (  # noqa: E402
    EVIDENCE_TYPES,
    SUPPORTED_RAW_EXTENSIONS,
    is_date_canonical,
)
from accounting_core.grouping import (  # noqa: E402
    RawEvidenceCandidate,
    build_grouping_plan,
)
from accounting_core.html_proof import sha256_file  # noqa: E402
from accounting_core.money import quantize_money  # noqa: E402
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
from accounting_core.recovery import (  # noqa: E402
    ExecutionLock,
    assert_no_unresolved_recovery_state,
)
from accounting_core.registry import AccountRegistry, CanonicalIntegrityError  # noqa: E402
from accounting_core.travel import (  # noqa: E402
    _resolve_verified_utc,
    check_local_timestamp_dst_status,
    lookup_travel_location_verified,
)
from accounting_core.workflow_engine import collect_existing_evidence_hashes  # noqa: E402

METADATA_FILENAME = ".raw_metadata.json"


def _format_utc_offset(dt_aware: datetime) -> Optional[str]:
    off = dt_aware.utcoffset()
    if off is None:
        return None
    total_mins = int(off.total_seconds() // 60)
    sign = "+" if total_mins >= 0 else "-"
    total_mins = abs(total_mins)
    return f"{sign}{total_mins // 60:02d}:{total_mins % 60:02d}"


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
    atomic_write_json(raw_dir / METADATA_FILENAME, metadata)


def _parse_filename_time_opt(t_raw: str) -> Optional[time]:
    if len(t_raw) == 6 and t_raw.isdigit():
        return time(int(t_raw[0:2]), int(t_raw[2:4]), int(t_raw[4:6]))
    return None


def _check_cutoff_uncertainty_raw(
    parsed: ParsedEvidenceInfo,
    canonical_start_date: date,
) -> Optional[str]:
    """Leave bank-origin evidence for review if local accounting date uncertainty spans canonical cutoff."""
    if parsed.local_date is None or parsed.local_time is None:
        return None
    if parsed.is_bank_origin_timestamp and (parsed.detected_utc_offset or parsed.detected_timezone):
        utc_dt = _resolve_verified_utc(
            local_date_val=parsed.local_date,
            local_time_val=parsed.local_time,
            local_timezone=parsed.detected_timezone,
            utc_offset=parsed.detected_utc_offset,
        )
        if utc_dt is not None:
            min_d = (utc_dt + timedelta(hours=-12)).date()
            max_d = (utc_dt + timedelta(hours=14)).date()
            if min_d < canonical_start_date <= max_d:
                return (
                    f"Bank-origin timestamp {parsed.local_date.isoformat()} "
                    f"{parsed.local_time.strftime('%H:%M:%S')} ({parsed.detected_timezone or parsed.detected_utc_offset}) "
                    f"spans canonical cutoff {canonical_start_date.isoformat()} across possible local dates "
                    f"[{min_d.isoformat()} .. {max_d.isoformat()}]. Left for review until local accounting date is established."
                )
    return None


def _check_foreign_bank_timestamp_conflict(
    paths: ProjectPaths,
    parsed: ParsedEvidenceInfo,
    *,
    ledger_timezone: Optional[str] = None,
) -> Optional[str]:
    """Return warning reason if a bank-origin evidence timestamp carries an explicit foreign
    bank timezone/offset different from the owner's verified physical location (or configured
    ledger timezone when no Travel timeline covers the event).
    """
    if not parsed.is_bank_origin_timestamp or parsed.local_date is None or parsed.local_time is None:
        return None

    bank_tz = parsed.detected_timezone
    bank_off = parsed.detected_utc_offset

    hint = lookup_travel_location_verified(
        paths.journal_travel_timeline,
        local_date_val=parsed.local_date,
        local_time_val=parsed.local_time,
        local_timezone=bank_tz,
        utc_offset=bank_off,
    )
    if hint is not None:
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

    if ledger_timezone and bank_off:
        dst_chk = check_local_timestamp_dst_status(
            parsed.local_date, parsed.local_time, ledger_timezone, utc_offset=None
        )
        if dst_chk["ambiguous"] or dst_chk["nonexistent"]:
            return (
                f"Ambiguous/nonexistent DST local time ({parsed.local_date} {parsed.local_time}) in "
                f"{ledger_timezone}; left pending without guessing fold=0."
            )
        ledger_off = dst_chk.get("observed_offset")
        if ledger_off and ledger_off != bank_off:
            return (
                f"Foreign bank timestamp detected ({bank_tz or bank_off}) differing from ledger timezone "
                f"{ledger_timezone} ({ledger_off}). Left pending to avoid stamping unconverted bank date/time."
            )
    return None


def _classify_raw_entry(
    paths: ProjectPaths,
    registry: AccountRegistry,
    ocr: LocalOCREngine,
    acc: Any,
    fpath: Path,
    committed_hashes: Dict[str, str],
    metadata: Dict[str, Any],
    summary: Dict[str, Any],
    *,
    canonical_start_date: date,
    ledger_timezone: Optional[str] = None,
    canonical_txs: Optional[List[Dict[str, Any]]] = None,
) -> Optional[RawEvidenceCandidate]:
    """Triage one file inside an account's `Z-Raw/` into a grouping candidate or pending item."""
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
        return None

    f_sha = sha256_file(fpath)

    if f_sha in committed_hashes:
        summary["already_committed_retained"].append(
            {
                "account_id": acc.account_id,
                "account": acc.display_name,
                "filename": fpath.name,
                "sha256": f_sha,
                "committed_ref": committed_hashes[f_sha],
            }
        )
        return RawEvidenceCandidate(
            file_path=fpath,
            sha256=f_sha,
            already_committed_ref=committed_hashes[f_sha],
            status="already_committed",
        )

    if is_standardized_evidence_filename(fpath.name):
        pf = parse_evidence_filename(fpath.name)
        cached_entry = metadata.get("files", {}).get(fpath.name) or {}
        preserved_orig_name = cached_entry.get("original_filename") or fpath.name
        res_rec = registry.get_reservation(pf["tx_id"]) if pf else None

        if res_rec is not None and is_retired_reservation_status(res_rec["status"]):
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
                return None
            parsed = parse_evidence_text(ocr_res)
            if parsed.local_date is None and pf:
                parsed.local_date = date.fromisoformat(pf["date"])
            if parsed.local_time is None and pf:
                parsed.local_time = _parse_filename_time_opt(pf["time"])
            if not parsed.evidence_type and pf:
                parsed.evidence_type = pf["ev_type"]
            if parsed.local_date is not None and not is_date_canonical(parsed.local_date, canonical_start_date):
                summary["pending_verification"].append(
                    {
                        "account_id": acc.account_id,
                        "account": acc.display_name,
                        "filename": fpath.name,
                        "reason": (
                            f"Left pending for verification: historical date {parsed.local_date.isoformat()} "
                            f"precedes canonical start {canonical_start_date.isoformat()} (must not consume canonical ID)"
                        ),
                    }
                )
                return None
            return RawEvidenceCandidate(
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

        if pf and not is_date_canonical(date.fromisoformat(pf["date"]), canonical_start_date):
            summary["pending_verification"].append(
                {
                    "account_id": acc.account_id,
                    "account": acc.display_name,
                    "filename": fpath.name,
                    "reason": (
                        f"Standardized file dated {pf['date']} precedes canonical start "
                        f"{canonical_start_date.isoformat()} (must not consume canonical ID)."
                    ),
                }
            )
            return None
        ok_res, res_reason = (
            registry.validate_attached_reservation(pf["tx_id"], acc.account_id, canonical_txs=canonical_txs)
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
            return None

        cached_parsed_dict = cached_entry.get("parsed") or {}
        parsed_stub = ParsedEvidenceInfo(
            evidence_type=pf["ev_type"] if pf else cached_parsed_dict.get("evidence_type"),
            merchant=cached_parsed_dict.get("merchant"),
            receipt_number=cached_parsed_dict.get("receipt_number"),
            bank_reference=cached_parsed_dict.get("bank_reference"),
            currency=cached_parsed_dict.get("currency"),
        )
        if cached_parsed_dict.get("total_amount"):
            parsed_stub.total_amount = quantize_money(cached_parsed_dict["total_amount"])
        summary["already_named"].append(
            {
                "account_id": acc.account_id,
                "account": acc.display_name,
                "filename": fpath.name,
                "parsed_filename": pf,
            }
        )
        return RawEvidenceCandidate(
            file_path=fpath,
            sha256=f_sha,
            parsed=parsed_stub,
            standardized_info=pf,
            original_filename=preserved_orig_name,
            status="reserved",
        )

    ocr_res = ocr.run_ppocr(fpath)
    if not ocr_res.success:
        summary["errors"].append({"account_id": acc.account_id, "filename": fpath.name, "error": ocr_res.error})
        summary["pending_verification"].append(
            {
                "account_id": acc.account_id,
                "account": acc.display_name,
                "filename": fpath.name,
                "reason": f"OCR failure: {ocr_res.error}",
            }
        )
        return None

    parsed = parse_evidence_text(ocr_res)

    if parsed.evidence_type == "BankStatement":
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
        return RawEvidenceCandidate(
            file_path=fpath,
            sha256=f_sha,
            ocr_result=ocr_res,
            parsed=parsed,
            evidence_type="BankStatement",
            status="bank_statement",
        )

    pending_reasons: List[str] = []
    if parsed.is_declined:
        pending_reasons.append(
            f"declined/failed payment ('{parsed.declined_reason or 'declined'}') — "
            "produces no posted movement and must not consume a canonical ID"
        )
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
    if parsed.local_date is not None and not is_date_canonical(parsed.local_date, canonical_start_date):
        pending_reasons.append(
            f"historical date {parsed.local_date.isoformat()} precedes canonical start "
            f"{canonical_start_date.isoformat()} (must not consume canonical ID)"
        )
    tz_conflict = _check_foreign_bank_timestamp_conflict(
        paths, parsed, ledger_timezone=ledger_timezone
    )
    if tz_conflict:
        parsed.timestamp_requires_local_verification = True
        pending_reasons.append(tz_conflict)
    cutoff_unc = _check_cutoff_uncertainty_raw(parsed, canonical_start_date)
    if cutoff_unc:
        parsed.timestamp_requires_local_verification = True
        pending_reasons.append(cutoff_unc)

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
        return None

    return RawEvidenceCandidate(
        file_path=fpath,
        sha256=f_sha,
        ocr_result=ocr_res,
        parsed=parsed,
        evidence_type=parsed.evidence_type,
        status="ready",
    )


def _rename_group_files(
    paths: ProjectPaths,
    registry: AccountRegistry,
    acc: Any,
    raw_dir: Path,
    grp: Any,
    metadata: Dict[str, Any],
    summary: Dict[str, Any],
    rename_cp_path: Path,
    *,
    canonical_start_date: date,
    dry_run: bool,
    simulate_interrupt_during_rename: bool,
    canonical_txs: Optional[List[Dict[str, Any]]] = None,
) -> None:
    """Reserve/validate a group's Transaction ID and rename unrenamed files atomically in Z-Raw."""
    unrenamed = [c for c in grp.candidates if not c.standardized_info]
    if not unrenamed:
        return

    if grp.reserved_tx_id:
        ok_res, res_reason = registry.validate_attached_reservation(
            grp.reserved_tx_id, acc.account_id, canonical_txs=canonical_txs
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
            return
        tx_id = grp.reserved_tx_id
        existing_std = [c for c in grp.candidates if c.standardized_info]
        rep_std = existing_std[0].standardized_info
        tx_date = date.fromisoformat(rep_std["date"])
        t_raw = rep_std["time"]
        tx_time = _parse_filename_time_opt(t_raw)
        tx_tp = "exact" if tx_time is not None else ("time_range" if "-" in t_raw else "date_only")
        tx_tr_start = (
            time(int(t_raw[0:2]), int(t_raw[2:4]), int(t_raw[4:6]))
            if tx_tp == "time_range"
            else None
        )
        tx_tr_end = (
            time(int(t_raw[7:9]), int(t_raw[9:11]), int(t_raw[11:13]))
            if tx_tp == "time_range"
            else None
        )
        next_seq = max(int(c.standardized_info["seq"]) for c in existing_std) + 1
    else:
        rep = grp.candidates[0]
        tx_date = rep.effective_date
        tx_time = rep.effective_time
        tx_tp = "exact" if tx_time is not None else "date_only"
        tx_tr_start = None
        tx_tr_end = None
        if not is_date_canonical(tx_date, canonical_start_date):
            names = ", ".join(c.file_path.name for c in unrenamed)
            summary["pending_verification"].append(
                {
                    "account_id": acc.account_id,
                    "account": acc.display_name,
                    "filename": names,
                    "reason": (
                        f"Historical date {tx_date.isoformat()} precedes canonical start "
                        f"{canonical_start_date.isoformat()} (must not consume canonical ID)."
                    ),
                }
            )
            return
        group_fp_src = "|".join(sorted(c.sha256 for c in grp.candidates))
        group_fp = hashlib.sha256(f"{acc.account_id}:{group_fp_src}".encode("utf-8")).hexdigest()[:32]
        orig_names = [c.original_filename or c.file_path.name for c in grp.candidates]
        if dry_run:
            tx_id = "PREVIEW"
        else:
            try:
                tx_id = registry.reserve_transaction_number(
                    account_id=acc.account_id,
                    source_fingerprint=group_fp,
                    local_date_str=tx_date.isoformat(),
                    local_time_str=tx_time.strftime("%H:%M:%S") if tx_time is not None else "",
                    original_filenames=orig_names,
                    canonical_txs=canonical_txs,
                )
            except (ValueError, PermissionError) as exc:
                names = ", ".join(c.file_path.name for c in unrenamed)
                summary["errors"].append({"account_id": acc.account_id, "filename": names, "error": str(exc)})
                summary["pending_verification"].append(
                    {"account_id": acc.account_id, "account": acc.display_name, "filename": names, "reason": str(exc)}
                )
                return
        next_seq = 1

    if not dry_run:
        atomic_write_json(
            rename_cp_path,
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
            time_precision=tx_tp,
            local_time_range_start=tx_tr_start,
            local_time_range_end=tx_tr_end,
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
            a for a in accounts if a.account_id.lower() == filt or a.display_name.lower() == filt
        ]

    from accounting_core.recovery import scan_canonical_workbooks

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
        canonical_start_date = registry.assert_ledger_compatible(
            operation="Raw.py evidence triage"
        )
        ledger_timezone = registry.get_ledger_timezone()
        summary["canonical_start_date"] = canonical_start_date.isoformat()
        summary["ledger_timezone"] = ledger_timezone
        canonical_scan = scan_canonical_workbooks(paths, registry, use_derived_cache=True)
        scan_issues = list(canonical_scan.get("errors") or []) + list(
            canonical_scan.get("missing_workbooks") or []
        )
        if scan_issues:
            for issue in scan_issues:
                summary["errors"].append({"account_id": None, "filename": None, "error": issue})
            summary["ok"] = False
            return summary
        registry.assert_ledger_compatible(
            operation="Raw.py evidence triage",
            check_records=True,
            canonical_txs=canonical_scan["occurrences"],
        )
        committed_hashes = collect_existing_evidence_hashes(
            paths, registry, _pre_scanned_workbooks=canonical_scan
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
                cand = _classify_raw_entry(
                    paths,
                    registry,
                    ocr,
                    acc,
                    fpath,
                    committed_hashes,
                    metadata,
                    summary,
                    canonical_start_date=canonical_start_date,
                    ledger_timezone=ledger_timezone,
                    canonical_txs=canonical_scan["occurrences"],
                )
                if cand is not None:
                    candidates.append(cand)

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

            for grp in plan.groups:
                _rename_group_files(
                    paths,
                    registry,
                    acc,
                    raw_dir,
                    grp,
                    metadata,
                    summary,
                    rename_cp_path,
                    canonical_start_date=canonical_start_date,
                    dry_run=dry_run,
                    simulate_interrupt_during_rename=simulate_interrupt_during_rename,
                    canonical_txs=canonical_scan["occurrences"],
                )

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
