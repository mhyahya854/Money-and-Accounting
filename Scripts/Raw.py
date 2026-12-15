#!/usr/bin/env python3
"""Raw.py — Principal Executable #1: Lightweight PP-OCR Raw Evidence Processor.

Implements Section 12:
1. Discovers all active registered accounts dynamically from `Account Registry.xlsx`.
2. Scans every account's `Z-Raw/` folder for supported images & PDFs.
3. Runs lightweight local PP-OCR (`PP-OCRv5_mobile`).
4. Recognizes likely evidence type & extracts transaction metadata (never inventing timestamps).
5. Groups related evidence safely within each account.
6. Reserves permanent global canonical transaction numbers safely.
7. Renames recognized files directly in place inside `Z-Raw/` using the approved convention:
   `<TxID>_<YYYY-MM-DD>_<HHMMSS>_Transaction<TxID>_<Seq>-<EvidenceType>.<ext>`
8. Preserves original incoming filenames and OCR results in `Z-Raw/.raw_metadata.json`.
9. Is safely repeatable (idempotent) without re-renaming compliant files or double-reserving IDs.
10. Never commits transactions, never edits canonical Excel workbooks, never moves or deletes raw files.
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
from typing import Any, Callable, Dict, List, Optional, Tuple


def _maybe_reexec_in_local_venv() -> None:
    """Automatically run inside the OS-appropriate isolated local `.venv` when available."""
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
                rc = subprocess.call([str(venv_py), str(Path(__file__).resolve()), *sys.argv[1:]], env=env)
                sys.exit(rc)
        except Exception:
            pass


if __name__ == "__main__":
    _maybe_reexec_in_local_venv()

# Ensure `Scripts/` is on sys.path for `accounting_core` imports
_SCRIPTS_DIR = Path(__file__).resolve().parent
if str(_SCRIPTS_DIR) not in sys.path:
    sys.path.insert(0, str(_SCRIPTS_DIR))

from accounting_core.constants import (  # noqa: E402
    CANONICAL_START_DATE,
    EVIDENCE_TYPES,
    SUPPORTED_RAW_EXTENSIONS,
)
from accounting_core.html_proof import sha256_file  # noqa: E402
from accounting_core.numbering import (  # noqa: E402
    build_evidence_filename,
    evidence_sort_key,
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
from accounting_core.recovery import ExecutionLock  # noqa: E402
from accounting_core.registry import AccountRegistry  # noqa: E402
from accounting_core.workflow_engine import collect_existing_evidence_hashes  # noqa: E402


METADATA_FILENAME = ".raw_metadata.json"


def _load_raw_metadata(raw_dir: Path) -> Dict[str, Any]:
    meta_path = raw_dir / METADATA_FILENAME
    if not meta_path.exists():
        return {"files": {}, "updated_at": None}
    try:
        data = json.loads(meta_path.read_text(encoding="utf-8"))
        if isinstance(data, dict) and isinstance(data.get("files"), dict):
            return data
    except Exception:
        pass
    return {"files": {}, "updated_at": None}


def _save_raw_metadata(raw_dir: Path, metadata: Dict[str, Any]) -> None:
    metadata["updated_at"] = datetime.now().isoformat(timespec="seconds")
    meta_path = raw_dir / METADATA_FILENAME
    meta_path.write_text(json.dumps(metadata, indent=2, ensure_ascii=False) + "\n", encoding="utf-8")


def _can_group(a: Dict[str, Any], b: Dict[str, Any]) -> bool:
    """Determine if two recognized raw files in the same account belong to one transaction."""
    pa: ParsedEvidenceInfo = a["parsed"]
    pb: ParsedEvidenceInfo = b["parsed"]
    if pa.evidence_type == "BankStatement" or pb.evidence_type == "BankStatement":
        return False
    if pa.local_date is None or pb.local_date is None or pa.local_date != pb.local_date:
        return False

    # Same receipt/bank ref -> definite match
    if pa.bank_reference and pb.bank_reference and pa.bank_reference == pb.bank_reference:
        return True
    if pa.receipt_number and pb.receipt_number and pa.receipt_number == pb.receipt_number:
        return True

    # Exact timestamp match or within 10 minutes with compatible amount
    if pa.local_time is not None and pb.local_time is not None:
        dt_a = datetime.combine(pa.local_date, pa.local_time)
        dt_b = datetime.combine(pb.local_date, pb.local_time)
        delta_sec = abs((dt_a - dt_b).total_seconds())
        if delta_sec == 0:
            if pa.total_amount is None or pb.total_amount is None or pa.total_amount == pb.total_amount:
                return True
        elif delta_sec <= 600:
            if (
                pa.total_amount is not None
                and pb.total_amount is not None
                and pa.total_amount == pb.total_amount
            ):
                return True
    return False


def _group_recognized_files(candidates: List[Dict[str, Any]]) -> List[List[Dict[str, Any]]]:
    """Deterministically group recognized evidence items belonging to the same transaction."""
    groups: List[List[Dict[str, Any]]] = []
    # Sort deterministically by date, time, priority, original name
    ordered = sorted(
        candidates,
        key=lambda c: (
            c["parsed"].local_date,
            c["parsed"].local_time,
            evidence_sort_key(c["parsed"].evidence_type or "AdditionalProof", c["path"].name),
        ),
    )
    for item in ordered:
        placed = False
        for grp in groups:
            if any(_can_group(existing, item) for existing in grp):
                grp.append(item)
                placed = True
                break
        if not placed:
            groups.append([item])
    return groups


def process_raw_folders(
    root_dir: Optional[str | Path] = None,
    account_filter: Optional[str] = None,
    dry_run: bool = False,
    mock_ppocr: Optional[Callable[[Path], OCRRawResult]] = None,
) -> Dict[str, Any]:
    """Run lightweight PP-OCR triage and direct renaming across all active accounts' Z-Raw folders."""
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
        "renamed": [],
        "bank_statements_detected": [],
        "duplicates_flagged": [],
        "pending_verification": [],
        "errors": [],
    }

    with ExecutionLock(paths.temporary_dir, owner_script="Raw.py"):
        for acc in accounts:
            raw_dir = paths.account_raw_dir(acc.relative_folder)
            if not raw_dir.exists():
                continue
            summary["accounts_scanned"] += 1
            metadata = _load_raw_metadata(raw_dir)
            seen_hashes_in_folder: Dict[str, str] = {}

            entries = sorted(
                p for p in raw_dir.iterdir() if p.is_file() and not p.name.startswith(".")
            )

            # First pass: catalog already-standardized files so duplicates & idempotency work cleanly
            unprocessed: List[Path] = []
            for fpath in entries:
                if is_standardized_evidence_filename(fpath.name):
                    f_sha = sha256_file(fpath)
                    seen_hashes_in_folder[f_sha] = fpath.name
                    summary["already_named"].append(
                        {
                            "account_id": acc.account_id,
                            "account": acc.display_name,
                            "filename": fpath.name,
                            "parsed_filename": parse_evidence_filename(fpath.name),
                        }
                    )
                    continue
                unprocessed.append(fpath)

            recognized_candidates: List[Dict[str, Any]] = []

            for fpath in unprocessed:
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
                if f_sha in committed_hashes:
                    summary["duplicates_flagged"].append(
                        {
                            "account_id": acc.account_id,
                            "account": acc.display_name,
                            "filename": fpath.name,
                            "sha256": f_sha,
                            "reason": f"Exact duplicate of already committed evidence: {committed_hashes[f_sha]}",
                        }
                    )
                    continue
                if f_sha in seen_hashes_in_folder:
                    summary["duplicates_flagged"].append(
                        {
                            "account_id": acc.account_id,
                            "account": acc.display_name,
                            "filename": fpath.name,
                            "sha256": f_sha,
                            "reason": f"Exact duplicate of '{seen_hashes_in_folder[f_sha]}' inside Z-Raw",
                        }
                    )
                    continue
                seen_hashes_in_folder[f_sha] = fpath.name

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

                # Multi-transaction bank statements must NOT receive a single-transaction ID
                if parsed.evidence_type == "BankStatement":
                    summary["bank_statements_detected"].append(
                        {
                            "account_id": acc.account_id,
                            "account": acc.display_name,
                            "filename": fpath.name,
                            "sha256": f_sha,
                            "note": "Detected multi-transaction Bank Statement. Route to <YYYY>/Bank Statements/ via Transaction.py.",
                        }
                    )
                    metadata["files"][fpath.name] = {
                        "original_filename": fpath.name,
                        "sha256": f_sha,
                        "status": "bank_statement_pending_routing",
                        "ocr_engine": ocr_res.engine,
                        "raw_ocr_text": ocr_res.raw_text,
                        "parsed": parsed.to_dict(),
                    }
                    continue

                # Never guess missing identity or timestamp (Section 10)
                if (
                    not parsed.evidence_type
                    or parsed.evidence_type == "Unrelated"
                    or parsed.local_date is None
                    or parsed.local_time is None
                ):
                    reasons = []
                    if not parsed.evidence_type or parsed.evidence_type == "Unrelated":
                        reasons.append("evidence type could not be reliably classified")
                    if parsed.local_date is None:
                        reasons.append("transaction date missing from OCR")
                    if parsed.local_time is None:
                        reasons.append("transaction time missing from OCR")
                    summary["pending_verification"].append(
                        {
                            "account_id": acc.account_id,
                            "account": acc.display_name,
                            "filename": fpath.name,
                            "reason": "Left pending for manual verification: " + "; ".join(reasons),
                            "parsed": parsed.to_dict(),
                        }
                    )
                    metadata["files"][fpath.name] = {
                        "original_filename": fpath.name,
                        "sha256": f_sha,
                        "status": "pending_verification",
                        "ocr_engine": ocr_res.engine,
                        "raw_ocr_text": ocr_res.raw_text,
                        "parsed": parsed.to_dict(),
                    }
                    continue

                # Historical pre-2026-12-21 guard (Section 7 & 9): must NOT consume canonical IDs!
                if parsed.local_date < CANONICAL_START_DATE:
                    summary["pending_verification"].append(
                        {
                            "account_id": acc.account_id,
                            "account": acc.display_name,
                            "filename": fpath.name,
                            "reason": (
                                f"Historical transaction date {parsed.local_date.isoformat()} "
                                f"is before canonical start date {CANONICAL_START_DATE.isoformat()}. "
                                "Left pending so canonical numbering is not consumed."
                            ),
                            "parsed": parsed.to_dict(),
                        }
                    )
                    metadata["files"][fpath.name] = {
                        "original_filename": fpath.name,
                        "sha256": f_sha,
                        "status": "historical_pending_convention",
                        "ocr_engine": ocr_res.engine,
                        "raw_ocr_text": ocr_res.raw_text,
                        "parsed": parsed.to_dict(),
                    }
                    continue

                recognized_candidates.append(
                    {
                        "path": fpath,
                        "sha256": f_sha,
                        "ocr": ocr_res,
                        "parsed": parsed,
                    }
                )

            # Group related evidence & reserve global transaction numbers
            groups = _group_recognized_files(recognized_candidates)
            for grp in groups:
                # Order evidence strictly: Receipt -> Invoice -> BankScreenshot -> PaymentConfirmation -> SMS -> AdditionalProof
                grp.sort(
                    key=lambda item: evidence_sort_key(
                        item["parsed"].evidence_type or "AdditionalProof",
                        item["path"].name,
                    )
                )
                # Representative local timestamp: prefer Receipt/Invoice timestamp, else earliest in group
                rep = grp[0]["parsed"]
                tx_date: date = rep.local_date
                tx_time: time = rep.local_time

                # Deterministic fingerprint of the group for idempotent ID reservation
                group_fp_src = "|".join(sorted(item["sha256"] for item in grp))
                group_fp = hashlib.sha256(f"{acc.account_id}:{group_fp_src}".encode("utf-8")).hexdigest()[:32]
                orig_names = [item["path"].name for item in grp]

                if dry_run:
                    tx_id = "PREVIEW"
                else:
                    tx_id = registry.reserve_transaction_number(
                        account_id=acc.account_id,
                        source_fingerprint=group_fp,
                        local_date_str=tx_date.isoformat(),
                        local_time_str=tx_time.strftime("%H:%M:%S"),
                        original_filenames=orig_names,
                    )

                for seq_idx, item in enumerate(grp, start=1):
                    src_path: Path = item["path"]
                    ev_type = item["parsed"].evidence_type or "AdditionalProof"
                    new_name = build_evidence_filename(
                        tx_id=tx_id,
                        local_date=tx_date,
                        local_time=tx_time,
                        sequence=seq_idx,
                        evidence_type=ev_type,
                        extension=src_path.suffix,
                    )
                    dest_path = raw_dir / new_name
                    if not dry_run:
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

                    metadata["files"][new_name] = {
                        "original_filename": src_path.name,
                        "standardized_filename": new_name,
                        "transaction_id": tx_id,
                        "sequence": seq_idx,
                        "evidence_type": ev_type,
                        "display_label": EVIDENCE_TYPES[ev_type]["display"],
                        "sha256": item["sha256"],
                        "status": "renamed_in_z_raw",
                        "ocr_engine": item["ocr"].engine,
                        "raw_ocr_text": item["ocr"].raw_text,
                        "parsed": item["parsed"].to_dict(),
                    }
                    summary["renamed"].append(
                        {
                            "account_id": acc.account_id,
                            "account": acc.display_name,
                            "transaction_id": tx_id,
                            "sequence": seq_idx,
                            "evidence_type": ev_type,
                            "original_filename": src_path.name,
                            "new_filename": new_name,
                            "sha256": item["sha256"],
                        }
                    )

            if not dry_run and metadata["files"]:
                _save_raw_metadata(raw_dir, metadata)

    return summary


def _print_human_summary(res: Dict[str, Any]) -> None:
    print("=" * 68)
    print(f"RAW EVIDENCE PROCESSOR (PP-OCR) — OS: {res['os_detected']}")
    print("=" * 68)
    print(f"Accounts scanned        : {res['accounts_scanned']}")
    print(f"Already properly named  : {len(res['already_named'])}")
    print(f"Renamed directly in Z-Raw: {len(res['renamed'])}")
    print(f"Bank statements detected: {len(res['bank_statements_detected'])}")
    print(f"Duplicates flagged      : {len(res['duplicates_flagged'])}")
    print(f"Pending verification    : {len(res['pending_verification'])}")
    print(f"Errors                  : {len(res['errors'])}")

    if res["renamed"]:
        print("\nRenamed files (kept inside original Z-Raw):")
        for item in res["renamed"]:
            print(
                f"  [{item['account']}] {item['original_filename']} -> {item['new_filename']}"
            )
    if res["bank_statements_detected"]:
        print("\nMulti-transaction Bank Statements (route via Transaction.py):")
        for item in res["bank_statements_detected"]:
            print(f"  [{item['account']}] {item['filename']} — {item['note']}")
    if res["duplicates_flagged"]:
        print("\nDuplicates flagged (untouched):")
        for item in res["duplicates_flagged"]:
            print(f"  [{item['account']}] {item['filename']} — {item['reason']}")
    if res["pending_verification"]:
        print("\nPending verification (untouched):")
        for item in res["pending_verification"]:
            print(f"  [{item['account']}] {item['filename']} — {item['reason']}")
    if res["errors"]:
        print("\nErrors:")
        for err in res["errors"]:
            print(f"  [{err.get('account_id', '?')}] {err.get('filename', '?')}: {err.get('error')}")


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
