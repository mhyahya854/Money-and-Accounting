"""Verified, multi-year-aware, immutable Bank Statement processing (`bank_statements.py`).

Audit Round 1 fix (Section 9 — Bank Statements):
- Verifies institution, account, statement period (start & end dates), relevant year(s),
  PDF/image integrity, duplicate SHA-256 across all years, destination, and explicit owner approval.
- NEVER assigns an unknown statement year using `date.today().year`! Flags unresolved placement.
- NEVER silently overwrites an existing finalized bank statement (`FileExistsError`).
- Supports statements spanning multiple calendar years (e.g. Dec YYYY – Jan YYYY+1) by storing ONE
  canonical immutable file in the owner-chosen primary year and indexing cross-year coverage cleanly
  in `.statement_registry.json` without duplicating the PDF.
- Protects finalized bank statements under the evidence immutability rule (read-only SHA-256 verification).
"""

from __future__ import annotations

import json
import re
from dataclasses import dataclass, field
from datetime import date, datetime
from pathlib import Path
from typing import Any, Dict, List, Optional

from .constants import SUPPORTED_RAW_EXTENSIONS
from .excel_engine import create_blank_account_workbook
from .html_proof import sha256_file
from .locking import ExecutionLock
from .ocr_engine import OCRRawResult, parse_evidence_text
from .paths import ProjectPaths, atomic_copy_file, atomic_write_json, is_year_dir
from .recovery import TemporaryRollbackSession, assert_no_unresolved_recovery_state
from .registry import AccountRegistry, CanonicalIntegrityError

STATEMENT_REGISTRY_FILENAME = ".statement_registry.json"

PERIOD_RANGE_RE = re.compile(
    r"(?:statement\s+period|period|from)\s*[:\-]?\s*"
    r"(\d{4}[-/]\d{1,2}[-/]\d{1,2}|\d{1,2}[-/]\d{1,2}[-/]\d{4})"
    r"\s*(?:to|until|[-–—])\s*"
    r"(\d{4}[-/]\d{1,2}[-/]\d{1,2}|\d{1,2}[-/]\d{1,2}[-/]\d{4})",
    re.IGNORECASE,
)


def _parse_date_token(token: str) -> Optional[date]:
    s = token.strip().replace("/", "-")
    parts = s.split("-")
    if len(parts) != 3 or not all(p.isdigit() for p in parts):
        return None
    a, b, c = int(parts[0]), int(parts[1]), int(parts[2])
    try:
        if len(parts[0]) == 4:
            return date(a, b, c)
        return date(c, b, a)
    except ValueError:
        return None


@dataclass
class BankStatementInspection:
    source_path: Path
    account_id: str
    institution: str
    account_display: str
    sha256: str
    file_valid: bool
    period_start: Optional[date] = None
    period_end: Optional[date] = None
    covered_years: List[int] = field(default_factory=list)
    spans_multiple_years: bool = False
    is_duplicate: bool = False
    duplicate_existing_path: Optional[str] = None
    unresolved_placement: bool = False
    unresolved_reasons: List[str] = field(default_factory=list)
    total_pages: int = 1
    ocr_complete: bool = True

    def to_dict(self) -> Dict[str, Any]:
        return {
            "source_filename": self.source_path.name,
            "account_id": self.account_id,
            "institution": self.institution,
            "account_display": self.account_display,
            "sha256": self.sha256,
            "file_valid": self.file_valid,
            "period_start": self.period_start.isoformat() if self.period_start else None,
            "period_end": self.period_end.isoformat() if self.period_end else None,
            "covered_years": list(self.covered_years),
            "spans_multiple_years": self.spans_multiple_years,
            "is_duplicate": self.is_duplicate,
            "duplicate_existing_path": self.duplicate_existing_path,
            "unresolved_placement": self.unresolved_placement,
            "unresolved_reasons": list(self.unresolved_reasons),
            "total_pages": self.total_pages,
            "ocr_complete": self.ocr_complete,
        }


def _load_statement_registry(account_folder: Path) -> Dict[str, Any]:
    reg_path = account_folder / STATEMENT_REGISTRY_FILENAME
    if not reg_path.exists():
        return {"statements": []}
    try:
        data = json.loads(reg_path.read_text(encoding="utf-8"))
    except Exception as exc:
        raise CanonicalIntegrityError(
            f"Corrupted bank statement registry '{reg_path}': {type(exc).__name__}: {exc}"
        ) from exc
    if not isinstance(data, dict) or not isinstance(data.get("statements"), list):
        raise CanonicalIntegrityError(
            f"Malformed bank statement registry '{reg_path}': expected JSON object with 'statements' list."
        )
    return data


def _save_statement_registry(account_folder: Path, data: Dict[str, Any]) -> None:
    atomic_write_json(account_folder / STATEMENT_REGISTRY_FILENAME, data)


def _check_file_integrity(file_path: Path) -> tuple[bool, int, Optional[str]]:
    if not file_path.exists() or file_path.stat().st_size == 0:
        return False, 0, "File missing or empty."
    ext = file_path.suffix.lower()
    if ext not in SUPPORTED_RAW_EXTENSIONS:
        return False, 0, f"Unsupported statement extension '{ext}'."
    if ext == ".pdf":
        try:
            import pymupdf as fitz

            doc = fitz.open(str(file_path))
            pages = len(doc)
            doc.close()
            if pages == 0:
                return False, 0, "PDF has 0 pages."
            return True, pages, None
        except Exception as exc:
            return False, 0, f"Corrupted PDF: {exc}"
    try:
        from PIL import Image

        with Image.open(file_path) as img:
            img.verify()
        return True, 1, None
    except Exception as exc:
        return False, 0, f"Corrupted image: {exc}"


def inspect_bank_statement(
    paths: ProjectPaths,
    registry: AccountRegistry,
    account_id: str,
    source_path: Path,
    ocr_result: Optional[OCRRawResult] = None,
    period_start_override: Optional[date] = None,
    period_end_override: Optional[date] = None,
) -> BankStatementInspection:
    """Inspect and validate a candidate bank statement WITHOUT moving or guessing its year."""
    acc = registry.get_account(account_id)
    if acc is None:
        raise ValueError(f"Unknown account_id: {account_id}")

    valid, page_count, err_msg = _check_file_integrity(source_path)
    file_sha = sha256_file(source_path) if source_path.exists() else ""

    insp = BankStatementInspection(
        source_path=source_path,
        account_id=acc.account_id,
        institution=acc.institution,
        account_display=acc.display_name,
        sha256=file_sha,
        file_valid=valid,
        total_pages=page_count,
        ocr_complete=(ocr_result.is_complete if ocr_result is not None else True),
    )
    if not valid and err_msg:
        insp.unresolved_placement = True
        insp.unresolved_reasons.append(err_msg)
        return insp

    # Check duplicate SHA-256 across all finalized statements for this account (all years)
    acc_dir = paths.account_folder(acc.relative_folder)
    stmt_reg = _load_statement_registry(acc_dir)
    for rec in stmt_reg["statements"]:
        if rec.get("sha256") == file_sha:
            insp.is_duplicate = True
            insp.duplicate_existing_path = rec.get("relative_path")
            insp.unresolved_placement = True
            insp.unresolved_reasons.append(
                f"Duplicate bank statement already finalized at '{rec.get('relative_path')}'."
            )
            break

    if not insp.is_duplicate and acc_dir.exists():
        for y_dir in acc_dir.iterdir():
            if is_year_dir(y_dir):
                bs_dir = y_dir / "Bank Statements"
                if bs_dir.exists():
                    for existing in bs_dir.iterdir():
                        if existing.is_file() and not existing.name.startswith("."):
                            if sha256_file(existing) == file_sha:
                                insp.is_duplicate = True
                                insp.duplicate_existing_path = paths.to_relative_posix(existing)
                                insp.unresolved_placement = True
                                insp.unresolved_reasons.append(
                                    f"Duplicate bank statement already exists at '{insp.duplicate_existing_path}'."
                                )
                                break

    # Extract statement period from OCR text (or explicit verified overrides)
    p_start = period_start_override
    p_end = period_end_override
    if (p_start is None or p_end is None) and ocr_result and ocr_result.raw_text:
        m = PERIOD_RANGE_RE.search(ocr_result.raw_text)
        if m:
            p_start = p_start or _parse_date_token(m.group(1))
            p_end = p_end or _parse_date_token(m.group(2))
        if p_start is None and p_end is None:
            parsed = parse_evidence_text(ocr_result)
            if parsed.local_date is not None:
                p_start = parsed.local_date
                p_end = parsed.local_date

        # Check institution hint mismatch warning
        low_txt = ocr_result.raw_text.lower()
        inst_tok = acc.institution.lower().split()[0]
        if len(inst_tok) >= 3 and inst_tok not in low_txt:
            insp.unresolved_reasons.append(
                f"Institution name '{acc.institution}' not detected in statement text; verify account match."
            )

    insp.period_start = p_start
    insp.period_end = p_end

    if p_start is None or p_end is None:
        insp.unresolved_placement = True
        insp.unresolved_reasons.append(
            "Statement period / year could not be verified. Refusing to default to current year; "
            "explicit owner verification required."
        )
    elif p_end < p_start:
        insp.unresolved_placement = True
        insp.unresolved_reasons.append(
            f"Invalid statement period: end date {p_end} precedes start date {p_start}."
        )
    else:
        years = list(range(p_start.year, p_end.year + 1))
        insp.covered_years = years
        if len(years) > 1:
            insp.spans_multiple_years = True
            insp.unresolved_placement = True
            insp.unresolved_reasons.append(
                f"Bank statement spans multiple calendar years ({years[0]}–{years[-1]}). "
                "Owner must explicitly select primary storage year (cross-year coverage will be indexed without duplication)."
            )

    if ocr_result and not ocr_result.is_complete:
        insp.unresolved_placement = True
        insp.unresolved_reasons.append(
            f"Incomplete statement OCR ({len(ocr_result.processed_pages)}/{ocr_result.total_pages} pages)."
        )

    return insp


def finalize_bank_statement(
    paths: ProjectPaths,
    registry: AccountRegistry,
    inspection: BankStatementInspection,
    *,
    primary_year: Optional[int] = None,
    destination_filename: Optional[str] = None,
    approved: bool = False,
) -> Dict[str, Any]:
    """Finalize a verified bank statement into `<Account>/<primary_year>/Bank Statements/`
    with strict immutability and zero overwrites or multi-year file duplication.
    """
    if not approved:
        raise PermissionError("Explicit owner approval is required before finalizing a bank statement.")
    if not inspection.file_valid:
        raise ValueError(f"Cannot finalize invalid bank statement: {inspection.unresolved_reasons}")
    if inspection.is_duplicate:
        raise ValueError(
            f"Duplicate bank statement already exists at {inspection.duplicate_existing_path}."
        )
    if inspection.period_start is None or inspection.period_end is None:
        raise ValueError(
            "Statement period (start and end dates) must be verified before finalizing; "
            "never fallback to current calendar year."
        )

    chosen_year = primary_year
    if chosen_year is None:
        if inspection.spans_multiple_years:
            raise ValueError(
                f"Multi-year statement ({inspection.covered_years}) requires explicit `primary_year` selection."
            )
        chosen_year = inspection.covered_years[0]
    elif chosen_year not in inspection.covered_years:
        raise ValueError(
            f"Chosen primary_year {chosen_year} is outside statement covered years {inspection.covered_years}."
        )

    acc = registry.get_account(inspection.account_id)
    assert acc is not None
    dest_dir = paths.account_statements_dir(acc.relative_folder, chosen_year)

    ext = inspection.source_path.suffix.lower()
    if destination_filename:
        fname = Path(destination_filename).name
    else:
        safe_inst = re.sub(r"[^A-Za-z0-9]+", "_", acc.institution).strip("_")
        fname = (
            f"{safe_inst}_{acc.account_id}_Statement_"
            f"{inspection.period_start.isoformat()}_to_{inspection.period_end.isoformat()}{ext}"
        )

    with ExecutionLock(paths.temporary_dir, owner_script="bank_statements.py", wait_timeout=5.0):
        assert_no_unresolved_recovery_state(
            paths, operation=f"finalize bank statement '{fname}' for {acc.account_id}"
        )
        registry.assert_ledger_compatible(
            operation=f"finalize bank statement '{fname}' for {acc.account_id}"
        )
        dest_path = dest_dir / fname
        if dest_path.exists():
            raise FileExistsError(
                f"IMMUTABILITY VIOLATION: Bank statement already exists at '{dest_path}'. "
                "Never silently overwrite finalized bank statements."
            )

        acc_dir = paths.account_folder(acc.relative_folder)
        reg_path = acc_dir / STATEMENT_REGISTRY_FILENAME
        stmt_reg = _load_statement_registry(acc_dir)
        year_wb_path = paths.account_workbook(acc.relative_folder, chosen_year)
        year_ev_dir = paths.account_evidence_dir(acc.relative_folder, chosen_year)
        needs_year_wb = not year_wb_path.exists()

        # Record any directories that do not yet exist BEFORE mkdir so rollback removes empty new year folders
        planned_new_dirs: List[Path] = []
        for target_d in ([dest_dir, year_ev_dir] if needs_year_wb else [dest_dir]):
            chain: List[Path] = []
            cur = target_d
            while not cur.exists() and cur != cur.parent:
                chain.append(cur)
                cur = cur.parent
            for d in reversed(chain):
                if d not in planned_new_dirs:
                    planned_new_dirs.append(d)

        session = TemporaryRollbackSession(
            paths,
            tx_id=f"STMT_{acc.account_id}_{chosen_year}",
            account_id=acc.account_id,
            checkpoint_filename=f"checkpoint_bank_statement_{acc.account_id}_{chosen_year}.json",
            session_prefix=f"bank_stmt_{acc.account_id}_{chosen_year}",
        )
        session.operation_type = "bank_statement"
        session.start(
            extra_meta={
                "account_id": acc.account_id,
                "primary_year": chosen_year,
                "raw_files_rel": [paths.to_relative_posix(inspection.source_path)],
            }
        )
        try:
            session.snapshot_existing_file(paths.account_registry)
            session.snapshot_existing_file(reg_path)
            for new_d in planned_new_dirs:
                session.register_planned_created_dir(new_d)
            session.register_planned_created_file(dest_path)
            if needs_year_wb:
                session.register_planned_created_file(year_wb_path)
            session.update_stage("STAGED")

            dest_dir.mkdir(parents=True, exist_ok=True)
            if needs_year_wb:
                year_ev_dir.mkdir(parents=True, exist_ok=True)
                create_blank_account_workbook(
                    year_wb_path,
                    year=chosen_year,
                    account_display=acc.display_name,
                    currency=acc.currency,
                )

            # Atomic copy -> verify SHA-256 -> register -> record registry SHA baseline -> remove raw source
            atomic_copy_file(inspection.source_path, dest_path)
            final_sha = sha256_file(dest_path)
            if final_sha != inspection.sha256:
                raise RuntimeError("SHA-256 verification failed after copying bank statement.")

            entry = {
                "account_id": acc.account_id,
                "institution": acc.institution,
                "original_filename": inspection.source_path.name,
                "finalized_filename": fname,
                "relative_path": paths.to_relative_posix(dest_path),
                "primary_year": chosen_year,
                "covered_years": list(inspection.covered_years),
                "spans_multiple_years": inspection.spans_multiple_years,
                "period_start": inspection.period_start.isoformat(),
                "period_end": inspection.period_end.isoformat(),
                "total_pages": inspection.total_pages,
                "sha256": final_sha,
                "finalized_at": datetime.now().isoformat(timespec="seconds"),
                "immutable": True,
            }
            stmt_reg["statements"].append(entry)
            _save_statement_registry(acc_dir, stmt_reg)
            registry.set_statement_registry_hash(acc.account_id, sha256_file(reg_path))
            session.update_stage("DELETING_RAW")

            # Delete source from Z-Raw only after immutable destination + registry verified
            inspection.source_path.unlink()
            session.record_deleted_raw_file(paths.to_relative_posix(inspection.source_path))
            session.update_stage("COMPLETED")
            session.cleanup()
            return {"ok": True, "statement": entry}
        except InterruptedError:
            raise
        except Exception:
            session.rollback()
            raise


def verify_finalized_bank_statements(
    paths: ProjectPaths, registry: AccountRegistry
) -> Dict[str, Any]:
    """Read-only immutability and completeness verification of finalized bank statements across all accounts.

    Detects missing statement registries (when previously recorded in Account Registry OR when
    unregistered statement files exist on disk), tampered registries, missing finalized files,
    modified finalized files, and unexpected files in `Bank Statements/`.
    """
    errors: List[str] = []
    checked = 0
    try:
        recorded_reg_hashes = registry.get_statement_registry_hashes()
    except CanonicalIntegrityError as exc:
        errors.append(str(exc))
        recorded_reg_hashes = {}

    for acc in registry.list_accounts(include_closed=True):
        try:
            acc_dir = paths.account_folder(acc.relative_folder)
        except ValueError as exc:
            errors.append(str(exc))
            continue

        reg_path = acc_dir / STATEMENT_REGISTRY_FILENAME
        expected_reg_sha = recorded_reg_hashes.get(acc.account_id)

        # Discover all non-hidden statement files currently on disk under <Account>/<YYYY>/Bank Statements/
        disk_files: Dict[Path, str] = {}
        if acc_dir.exists():
            for y_dir in sorted(p for p in acc_dir.iterdir() if is_year_dir(p)):
                bs_dir = y_dir / "Bank Statements"
                if bs_dir.exists():
                    for fp in sorted(bs_dir.iterdir()):
                        if fp.is_file() and not fp.name.startswith("."):
                            disk_files[fp.resolve()] = paths.to_relative_posix(fp)

        if not reg_path.exists():
            if expected_reg_sha:
                errors.append(
                    f"Missing bank statement registry '{paths.to_relative_posix(reg_path)}' for "
                    f"{acc.account_id} ({acc.display_name}): previously recorded baseline SHA-256 "
                    f"{expected_reg_sha[:12]}... exists in Account Registry."
                )
            for disk_rel in sorted(disk_files.values()):
                errors.append(
                    f"Unregistered bank statement file '{disk_rel}' found on disk while "
                    f"'{STATEMENT_REGISTRY_FILENAME}' is missing for {acc.account_id} ({acc.display_name})."
                )
            continue

        actual_reg_sha = sha256_file(reg_path)
        if expected_reg_sha and actual_reg_sha != expected_reg_sha:
            errors.append(
                f"IMMUTABILITY VIOLATION: Bank statement registry '{paths.to_relative_posix(reg_path)}' "
                f"for {acc.account_id} ({acc.display_name}) does not match Account Registry baseline "
                f"(expected {expected_reg_sha[:12]}..., actual {actual_reg_sha[:12]}...)."
            )

        try:
            stmt_reg = _load_statement_registry(acc_dir)
        except CanonicalIntegrityError as exc:
            errors.append(str(exc))
            continue

        accounted_disk_paths: set[Path] = set()
        for rec in stmt_reg["statements"]:
            checked += 1
            rel = rec.get("relative_path")
            if not rel:
                errors.append(f"Bank statement entry missing relative_path for {acc.account_id}")
                continue
            try:
                abs_p = paths.resolve_relative(rel)
            except ValueError as exc:
                errors.append(f"Invalid bank statement path '{rel}' for {acc.account_id}: {exc}")
                continue
            accounted_disk_paths.add(abs_p.resolve())
            if not abs_p.exists():
                errors.append(f"Finalized bank statement missing: {rel}")
                continue
            actual_sha = sha256_file(abs_p)
            if actual_sha != rec.get("sha256"):
                errors.append(
                    f"IMMUTABILITY VIOLATION: Finalized bank statement '{rel}' was modified! "
                    f"(expected {rec.get('sha256', '')[:12]}..., actual {actual_sha[:12]}...)"
                )

        for abs_disk, disk_rel in sorted(disk_files.items(), key=lambda item: item[1]):
            if abs_disk not in accounted_disk_paths:
                errors.append(
                    f"Unregistered/unexpected file '{disk_rel}' found in Bank Statements directory "
                    f"for {acc.account_id} ({acc.display_name})."
                )

    return {"ok": len(errors) == 0, "statements_verified": checked, "errors": errors}
