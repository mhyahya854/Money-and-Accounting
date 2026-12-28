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

import csv
import hashlib
import json
import re
from dataclasses import dataclass, field
from datetime import date, datetime
from decimal import Decimal
from pathlib import Path
from typing import Any, Dict, List, Optional, Sequence, Tuple

from .approvals import (
    canonical_payload_digest,
    mark_approval_consumed,
    verify_statement_reconciliation_approval,
)
from .constants import SUPPORTED_RAW_EXTENSIONS
from .excel_engine import create_blank_account_workbook, parse_canonical_workbook
from .html_proof import sha256_file
from .locking import ExecutionLock
from .money import ZERO, money_str, quantize_money, to_decimal
from .numbering import normalize_tx_id
from .ocr_engine import OCRRawResult, parse_evidence_text
from .paths import ProjectPaths, atomic_copy_file, atomic_write_json, discover_account_workbooks, is_year_dir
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

        # Check institution hint mismatch warning (honors former bank-merger institution names)
        low_txt = ocr_result.raw_text.lower()
        known_insts = acc.known_institutions()
        if not any(
            len(inst.lower().split()[0]) >= 3 and inst.lower().split()[0] in low_txt
            for inst in known_insts
            if inst.strip()
        ):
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


# =============================================================================
# STATEMENT CSV PREVIEW, MOVEMENT DEDUP, VERSIONING & RECONCILIATION (BATCH A)
# Independent Python implementation inspired by:
# - Actual Budget (010be437, MIT): 3-pass account-scoped matching & reconciled lock
# - hledger (2d86ae6e, GPL-3.0+ study-only): independent balance & running-balance assertions
# - ERPNext (956e59c8, GPL-3.0 study-only): many-to-one / one-to-many allocation accounting
# =============================================================================

_CSV_COL_ALIASES: Dict[str, Tuple[str, ...]] = {
    "date": ("date", "posting date", "post date", "transaction date", "value date", "booking date"),
    "description": ("description", "details", "narrative", "memo", "merchant", "payee", "particulars"),
    "amount": ("amount", "signed amount", "net amount", "value"),
    "debit": ("debit", "withdrawal", "outflow", "dr", "paid out"),
    "credit": ("credit", "deposit", "inflow", "cr", "paid in"),
    "currency": ("currency", "ccy", "curr"),
    "reference": ("reference", "ref", "bank reference", "bank_ref", "transaction id", "tx ref", "instruction ref"),
    "balance": ("balance", "running balance", "closing balance", "ledger balance"),
}

_ISO_YMD_RE = re.compile(r"^(\d{4})[-/](\d{1,2})[-/](\d{1,2})$")
_SLASH_DATE_RE = re.compile(r"^(\d{1,2})[-/](\d{1,2})[-/](\d{4})$")


def _parse_locale_decimal(
    raw: str,
    *,
    decimal_separator: str = ".",
    thousands_separator: Optional[str] = None,
) -> Optional[Decimal]:
    """Parse a CSV numeric cell under explicit locale separators; return None if ambiguous/malformed."""
    s = str(raw or "").strip()
    if not s:
        return None
    if decimal_separator == ",":
        t_sep = "." if thousands_separator is None else thousands_separator
        if t_sep and t_sep in s:
            s = s.replace(t_sep, "")
        if s.count(",") > 1:
            return None
        s = s.replace(",", ".")
    else:
        if "," in s and "." not in s:
            # Ambiguous single comma when decimal_separator == "." (could be decimal comma "50,00")
            if not re.fullmatch(r"[+-]?\d{1,3}(?:,\d{3}){2,}", s):
                return None
        if "," in s:
            if not re.fullmatch(r"[+-]?\d{1,3}(?:,\d{3})+(?:\.\d+)?", s):
                return None
            s = s.replace(",", "")
    try:
        dec = to_decimal(s)
        return quantize_money(dec)
    except ValueError:
        return None


def _parse_csv_date(raw: str, date_format: Optional[str]) -> Tuple[Optional[date], Optional[str]]:
    """Parse a CSV date strictly. Returns `(date_obj, hold_reason)` without guessing DMY vs MDY."""
    s = str(raw or "").strip()
    if not s:
        return None, "missing_date"
    if date_format:
        try:
            return datetime.strptime(s, date_format).date(), None
        except ValueError:
            return None, "invalid_date_format"
    m_iso = _ISO_YMD_RE.fullmatch(s)
    if m_iso:
        try:
            return date(int(m_iso.group(1)), int(m_iso.group(2)), int(m_iso.group(3))), None
        except ValueError:
            return None, "invalid_date"
    m_sl = _SLASH_DATE_RE.fullmatch(s)
    if m_sl:
        a, b, yr = int(m_sl.group(1)), int(m_sl.group(2)), int(m_sl.group(3))
        if a <= 12 and b <= 12 and a != b:
            return None, "ambiguous_date_format"
        if a > 12 and b <= 12:
            try:
                return date(yr, b, a), None
            except ValueError:
                return None, "invalid_date"
        if b > 12 and a <= 12:
            try:
                return date(yr, a, b), None
            except ValueError:
                return None, "invalid_date"
        if a == b and 1 <= a <= 12:
            return date(yr, a, b), None
        return None, "invalid_date"
    return None, "unrecognized_date_format"


def _detect_csv_columns(fieldnames: Sequence[str], overrides: Optional[Dict[str, str]] = None) -> Dict[str, Optional[str]]:
    lower_map = {str(h).strip().lower(): h for h in fieldnames if h is not None}
    mapping: Dict[str, Optional[str]] = {k: None for k in _CSV_COL_ALIASES}
    for role, aliases in _CSV_COL_ALIASES.items():
        if overrides and overrides.get(role):
            mapping[role] = overrides[role]
            continue
        for alias in aliases:
            if alias in lower_map:
                mapping[role] = lower_map[alias]
                break
    return mapping


def _norm_desc(text: str) -> str:
    return re.sub(r"[^a-z0-9]+", " ", str(text or "").strip().lower()).strip()


def _movement_source_key(
    account_id: str,
    posting_date: str,
    signed_amount: str,
    currency: str,
    description: str,
    reference: Optional[str],
    day_occ_idx: int,
) -> str:
    """Deterministic movement identity scoped strictly to `account_id` (prevents cross-account collisions)."""
    acc_up = account_id.strip().upper()
    ccy_up = currency.strip().upper()
    ref_clean = str(reference or "").strip().upper()
    if ref_clean:
        raw = f"{acc_up}|REF|{ref_clean}|{posting_date}|{signed_amount}|{ccy_up}"
    else:
        raw = f"{acc_up}|SIG|{posting_date}|{signed_amount}|{ccy_up}|{_norm_desc(description)}|{day_occ_idx}"
    return hashlib.sha256(raw.encode("utf-8")).hexdigest()[:24]


def preview_statement_csv(
    paths: ProjectPaths,
    registry: AccountRegistry,
    account_id: str,
    csv_path: Path,
    *,
    delimiter: Optional[str] = None,
    decimal_separator: str = ".",
    thousands_separator: Optional[str] = None,
    date_format: Optional[str] = None,
    column_mapping: Optional[Dict[str, str]] = None,
    opening_balance: Optional[Decimal] = None,
    closing_balance: Optional[Decimal] = None,
) -> Dict[str, Any]:
    """Preview a CSV bank export: map columns, hold ambiguous rows, and assert running/closing balances."""
    acc = registry.get_account(account_id)
    if acc is None:
        raise ValueError(f"Unknown account_id: {account_id}")
    if not csv_path.exists() or csv_path.stat().st_size == 0:
        raise FileNotFoundError(f"Statement CSV missing or empty: {csv_path}")

    raw_text = csv_path.read_text(encoding="utf-8-sig")
    if delimiter is None:
        first_line = raw_text.splitlines()[0] if raw_text.splitlines() else ""
        delimiter = ";" if first_line.count(";") > first_line.count(",") else ","

    reader = csv.DictReader(raw_text.splitlines(), delimiter=delimiter)
    fieldnames = list(reader.fieldnames or [])
    mapping = _detect_csv_columns(fieldnames, column_mapping)

    # Disambiguate DD/MM vs MM/DD across the whole file ONLY when an explicit row proves >12
    effective_date_fmt = date_format
    rows_raw = list(reader)
    if effective_date_fmt is None and mapping["date"]:
        seen_dmy_only = False
        seen_mdy_only = False
        for r in rows_raw:
            m = _SLASH_DATE_RE.fullmatch(str(r.get(mapping["date"]) or "").strip())
            if m:
                a, b = int(m.group(1)), int(m.group(2))
                if a > 12 and b <= 12:
                    seen_dmy_only = True
                elif b > 12 and a <= 12:
                    seen_mdy_only = True
        if seen_dmy_only and not seen_mdy_only:
            effective_date_fmt = "%d/%m/%Y"
        elif seen_mdy_only and not seen_dmy_only:
            effective_date_fmt = "%m/%d/%Y"

    parsed_movements: List[Dict[str, Any]] = []
    held_rows: List[Dict[str, Any]] = []
    day_sig_counter: Dict[Tuple[str, str, str], int] = {}

    for row_num, row in enumerate(rows_raw, start=2):
        reasons: List[str] = []
        raw_date = str(row.get(mapping["date"] or "") or "").strip() if mapping["date"] else ""
        parsed_dt, dt_err = _parse_csv_date(raw_date, effective_date_fmt)
        if dt_err:
            reasons.append(dt_err)

        raw_ccy = str(row.get(mapping["currency"] or "") or "").strip().upper() if mapping["currency"] else ""
        row_ccy = raw_ccy or acc.currency.upper()
        if raw_ccy and raw_ccy != acc.currency.upper():
            reasons.append("currency_mismatch")

        signed_amt: Optional[Decimal] = None
        if mapping["debit"] or mapping["credit"]:
            raw_dr = str(row.get(mapping["debit"] or "") or "").strip() if mapping["debit"] else ""
            raw_cr = str(row.get(mapping["credit"] or "") or "").strip() if mapping["credit"] else ""
            if raw_dr and raw_cr:
                reasons.append("ambiguous_sign")
            elif raw_dr:
                val = _parse_locale_decimal(raw_dr, decimal_separator=decimal_separator, thousands_separator=thousands_separator)
                if val is None:
                    reasons.append("ambiguous_number")
                else:
                    signed_amt = -abs(val)
            elif raw_cr:
                val = _parse_locale_decimal(raw_cr, decimal_separator=decimal_separator, thousands_separator=thousands_separator)
                if val is None:
                    reasons.append("ambiguous_number")
                else:
                    signed_amt = abs(val)
            else:
                reasons.append("missing_amount")
        elif mapping["amount"]:
            raw_amt = str(row.get(mapping["amount"]) or "").strip()
            val = _parse_locale_decimal(raw_amt, decimal_separator=decimal_separator, thousands_separator=thousands_separator)
            if val is None:
                reasons.append("ambiguous_number")
            else:
                signed_amt = val
        else:
            reasons.append("missing_amount_column")

        running_bal: Optional[Decimal] = None
        if mapping["balance"]:
            raw_bal = str(row.get(mapping["balance"]) or "").strip()
            if raw_bal:
                running_bal = _parse_locale_decimal(
                    raw_bal, decimal_separator=decimal_separator, thousands_separator=thousands_separator
                )
                if running_bal is None:
                    reasons.append("ambiguous_balance")

        desc = str(row.get(mapping["description"] or "") or "").strip() if mapping["description"] else ""
        ref = str(row.get(mapping["reference"] or "") or "").strip() or None if mapping["reference"] else None

        if reasons:
            held_rows.append({"row_number": row_num, "raw_row": dict(row), "reasons": reasons})
            continue

        assert parsed_dt is not None and signed_amt is not None
        dt_iso = parsed_dt.isoformat()
        amt_str = f"{quantize_money(signed_amt):.2f}"
        sig_key = (dt_iso, amt_str, _norm_desc(desc))
        occ = day_sig_counter.get(sig_key, 0) + 1
        day_sig_counter[sig_key] = occ
        src_key = _movement_source_key(acc.account_id, dt_iso, amt_str, row_ccy, desc, ref, occ)
        parsed_movements.append(
            {
                "row_number": row_num,
                "movement_id": f"MOV-{src_key[:12]}",
                "source_key": src_key,
                "account_id": acc.account_id,
                "posting_date": dt_iso,
                "description": desc,
                "signed_amount": amt_str,
                "direction": "incoming" if signed_amt > ZERO else "outgoing",
                "abs_amount": f"{abs(quantize_money(signed_amt)):.2f}",
                "currency": row_ccy,
                "bank_reference": ref,
                "running_balance": f"{quantize_money(running_bal):.2f}" if running_bal is not None else None,
            }
        )

    # hledger-style running balance & closing balance completeness checks (Scenario 114)
    completeness_errors: List[str] = []
    if held_rows:
        completeness_errors.append(f"{len(held_rows)} ambiguous CSV row(s) held pending owner mapping/clarification.")
    if closing_balance is None:
        completeness_errors.append("Statement closing balance is missing; period cannot be certified as reconciled.")

    cur_running: Optional[Decimal] = quantize_money(opening_balance) if opening_balance is not None else None
    net_delta = ZERO
    for mv in parsed_movements:
        delta = quantize_money(mv["signed_amount"])
        net_delta = quantize_money(net_delta + delta)
        mv_bal = quantize_money(mv["running_balance"]) if mv["running_balance"] is not None else None
        if cur_running is not None and mv_bal is not None:
            expected_bal = quantize_money(cur_running + delta)
            if expected_bal != mv_bal:
                completeness_errors.append(
                    f"Running balance discontinuity at row {mv['row_number']} ({mv['posting_date']}): "
                    f"expected {expected_bal:.2f}, export reports {mv_bal:.2f} "
                    f"(missing/omitted movement difference {(mv_bal - expected_bal):+.2f} {acc.currency})."
                )
            cur_running = mv_bal
        elif mv_bal is not None:
            cur_running = mv_bal
        elif cur_running is not None:
            cur_running = quantize_money(cur_running + delta)

    if opening_balance is not None and closing_balance is not None:
        exp_close = quantize_money(quantize_money(opening_balance) + net_delta)
        act_close = quantize_money(closing_balance)
        if exp_close != act_close:
            completeness_errors.append(
                f"Opening balance ({quantize_money(opening_balance):.2f}) + net imported movements ({net_delta:+.2f}) "
                f"= {exp_close:.2f}, differing from statement closing balance {act_close:.2f} "
                f"(gap {(act_close - exp_close):+.2f} {acc.currency})."
            )

    completeness_ok = len(completeness_errors) == 0
    return {
        "ok": True,
        "account_id": acc.account_id,
        "currency": acc.currency,
        "source_filename": csv_path.name,
        "sha256": sha256_file(csv_path),
        "delimiter": delimiter,
        "decimal_separator": decimal_separator,
        "detected_date_format": effective_date_fmt,
        "column_mapping": mapping,
        "parsed_movements": parsed_movements,
        "held_rows": held_rows,
        "opening_balance": money_str(opening_balance) if opening_balance is not None else None,
        "closing_balance": money_str(closing_balance) if closing_balance is not None else None,
        "completeness_ok": completeness_ok,
        "completeness_errors": completeness_errors,
        "can_certify_reconciled": completeness_ok,
    }


def import_statement_movements(
    paths: ProjectPaths,
    registry: AccountRegistry,
    account_id: str,
    csv_path: Path,
    *,
    period_start: date,
    period_end: date,
    opening_balance: Optional[Decimal] = None,
    closing_balance: Optional[Decimal] = None,
    delimiter: Optional[str] = None,
    decimal_separator: str = ".",
    thousands_separator: Optional[str] = None,
    date_format: Optional[str] = None,
    column_mapping: Optional[Dict[str, str]] = None,
    supersedes_statement_id: Optional[str] = None,
) -> Dict[str, Any]:
    """Import a CSV bank statement immutably, deduplicating overlapping exports and versioning revisions."""
    if period_end < period_start:
        raise ValueError(f"Invalid statement period: end {period_end} precedes start {period_start}.")
    acc = registry.get_account(account_id)
    if acc is None:
        raise ValueError(f"Unknown account_id: {account_id}")

    prev = preview_statement_csv(
        paths,
        registry,
        account_id,
        csv_path,
        delimiter=delimiter,
        decimal_separator=decimal_separator,
        thousands_separator=thousands_separator,
        date_format=date_format,
        column_mapping=column_mapping,
        opening_balance=opening_balance,
        closing_balance=closing_balance,
    )
    file_sha = prev["sha256"]
    primary_year = period_end.year
    covered_years = list(range(period_start.year, period_end.year + 1))

    with ExecutionLock(paths.temporary_dir, owner_script="bank_statements.py", wait_timeout=5.0):
        assert_no_unresolved_recovery_state(paths, operation=f"import statement CSV for {acc.account_id}")
        registry.assert_ledger_compatible(operation=f"import statement CSV for {acc.account_id}")

        acc_dir = paths.account_folder(acc.relative_folder)
        reg_path = acc_dir / STATEMENT_REGISTRY_FILENAME
        stmt_reg = _load_statement_registry(acc_dir)

        for existing in stmt_reg["statements"]:
            if existing.get("sha256") == file_sha:
                return {
                    "ok": True,
                    "duplicate_file": True,
                    "statement_id": existing.get("statement_id"),
                    "version": existing.get("version", 1),
                    "new_movements_count": 0,
                    "skipped_duplicate_movements_count": len(prev["parsed_movements"]),
                    "movements": list(existing.get("movements") or []),
                    "held_rows": list(existing.get("held_rows") or []),
                    "completeness_ok": bool(existing.get("completeness_ok", False)),
                    "completeness_errors": list(existing.get("completeness_errors") or []),
                    "can_certify_reconciled": bool(existing.get("completeness_ok", False)),
                }

        # Determine revision version if superseding or replacing a prior statement for the same period
        superseded_rec: Optional[Dict[str, Any]] = None
        if supersedes_statement_id:
            superseded_rec = next(
                (s for s in stmt_reg["statements"] if s.get("statement_id") == supersedes_statement_id),
                None,
            )
            if superseded_rec is None:
                raise KeyError(f"Superseded statement_id '{supersedes_statement_id}' not found on {acc.account_id}.")
        else:
            same_period = [
                s for s in stmt_reg["statements"]
                if s.get("period_start") == period_start.isoformat()
                and s.get("period_end") == period_end.isoformat()
                and s.get("format") == "csv"
            ]
            if same_period:
                superseded_rec = same_period[-1]

        version = int(superseded_rec.get("version", 1)) + 1 if superseded_rec is not None else 1

        # Collect previously imported movement source_keys on THIS account (excluding the superseded statement itself)
        prior_source_keys: set[str] = set()
        for existing in stmt_reg["statements"]:
            if superseded_rec is not None and existing.get("statement_id") == superseded_rec.get("statement_id"):
                continue
            for mv in existing.get("movements") or []:
                sk = mv.get("source_key")
                if sk:
                    prior_source_keys.add(str(sk))

        new_movements: List[Dict[str, Any]] = []
        skipped_movements: List[Dict[str, Any]] = []
        for mv in prev["parsed_movements"]:
            if mv["source_key"] in prior_source_keys:
                skipped_movements.append(mv)
            else:
                new_movements.append(mv)

        # Compute revision diff if superseding a prior statement version (Scenario 009)
        revision_diff: Optional[Dict[str, Any]] = None
        if superseded_rec is not None:
            old_by_sk = {m["source_key"]: m for m in (superseded_rec.get("movements") or []) if m.get("source_key")}
            new_by_sk = {m["source_key"]: m for m in prev["parsed_movements"]}
            removed_mvs = [m for sk, m in old_by_sk.items() if sk not in new_by_sk]
            added_mvs = [m for sk, m in new_by_sk.items() if sk not in old_by_sk]
            removed_ids = {m.get("movement_id") for m in removed_mvs}
            old_recon = superseded_rec.get("reconciliation") or {}
            changed_recons = [
                m_rec
                for m_rec in (old_recon.get("matched") or [])
                if any(mid in removed_ids for mid in (m_rec.get("movement_ids") or []))
            ]
            revision_diff = {
                "superseded_statement_id": superseded_rec.get("statement_id"),
                "superseded_version": superseded_rec.get("version", 1),
                "added_movements": added_mvs,
                "removed_movements": removed_mvs,
                "changed_reconciliations": changed_recons,
                "prior_checkpoint_status": (old_recon.get("checkpoint") or {}).get("status"),
            }
            if old_recon.get("checkpoint") and (removed_mvs or added_mvs):
                old_recon["checkpoint"]["status"] = "SUPERSEDED_BY_REVISION"

        dest_dir = paths.account_statements_dir(acc.relative_folder, primary_year)
        safe_inst = re.sub(r"[^A-Za-z0-9]+", "_", acc.institution).strip("_")
        ver_suffix = f"_v{version}" if version > 1 else ""
        base_fname = (
            f"{safe_inst}_{acc.account_id}_Statement_"
            f"{period_start.isoformat()}_to_{period_end.isoformat()}{ver_suffix}.csv"
        )
        dest_path = dest_dir / base_fname
        if dest_path.exists():
            base_fname = (
                f"{safe_inst}_{acc.account_id}_Statement_"
                f"{period_start.isoformat()}_to_{period_end.isoformat()}{ver_suffix}_{file_sha[:8]}.csv"
            )
            dest_path = dest_dir / base_fname

        stmt_id = f"STMT-{acc.account_id}-{period_start.strftime('%Y%m%d')}-{period_end.strftime('%Y%m%d')}-V{version}-{file_sha[:6]}"
        session = TemporaryRollbackSession(
            paths,
            tx_id=f"STMTCSV_{acc.account_id}_{primary_year}",
            account_id=acc.account_id,
            checkpoint_filename=f"checkpoint_stmt_csv_{acc.account_id}_{file_sha[:8]}.json",
            session_prefix=f"stmt_csv_{acc.account_id}_{file_sha[:8]}",
        )
        session.operation_type = "bank_statement"
        session.start(extra_meta={"account_id": acc.account_id, "statement_id": stmt_id})
        try:
            session.snapshot_existing_file(paths.account_registry)
            session.snapshot_existing_file(reg_path)
            if not dest_dir.exists():
                session.register_planned_created_dir(dest_dir)
            session.register_planned_created_file(dest_path)
            session.update_stage("STAGED")

            dest_dir.mkdir(parents=True, exist_ok=True)
            atomic_copy_file(csv_path, dest_path)

            entry: Dict[str, Any] = {
                "statement_id": stmt_id,
                "format": "csv",
                "version": version,
                "supersedes_statement_id": superseded_rec.get("statement_id") if superseded_rec else None,
                "account_id": acc.account_id,
                "institution": acc.institution,
                "original_filename": csv_path.name,
                "finalized_filename": base_fname,
                "relative_path": paths.to_relative_posix(dest_path),
                "primary_year": primary_year,
                "covered_years": covered_years,
                "spans_multiple_years": len(covered_years) > 1,
                "period_start": period_start.isoformat(),
                "period_end": period_end.isoformat(),
                "opening_balance": prev["opening_balance"],
                "closing_balance": prev["closing_balance"],
                "completeness_ok": prev["completeness_ok"],
                "completeness_errors": prev["completeness_errors"],
                "movements": prev["parsed_movements"],
                "new_movement_ids": [m["movement_id"] for m in new_movements],
                "skipped_duplicate_movement_ids": [m["movement_id"] for m in skipped_movements],
                "held_rows": prev["held_rows"],
                "revision_diff": revision_diff,
                "reconciliation": None,
                "sha256": file_sha,
                "finalized_at": datetime.now().isoformat(timespec="seconds"),
                "immutable": True,
            }
            stmt_reg["statements"].append(entry)
            _save_statement_registry(acc_dir, stmt_reg)
            registry.set_statement_registry_hash(acc.account_id, sha256_file(reg_path))
            session.update_stage("COMPLETED")
            session.cleanup()
        except InterruptedError:
            raise
        except Exception:
            session.rollback()
            raise

        return {
            "ok": True,
            "duplicate_file": False,
            "statement_id": stmt_id,
            "version": version,
            "supersedes_statement_id": entry["supersedes_statement_id"],
            "relative_path": entry["relative_path"],
            "new_movements_count": len(new_movements),
            "skipped_duplicate_movements_count": len(skipped_movements),
            "movements": prev["parsed_movements"],
            "held_rows": prev["held_rows"],
            "completeness_ok": prev["completeness_ok"],
            "completeness_errors": prev["completeness_errors"],
            "can_certify_reconciled": prev["completeness_ok"],
            "revision_diff": revision_diff,
        }


def _load_account_canonical_txs_for_period(
    paths: ProjectPaths,
    registry: AccountRegistry,
    acc: Any,
    period_start: date,
    period_end: date,
    *,
    window_days: int = 7,
) -> Tuple[List[Any], Optional[Decimal]]:
    """Read canonical transactions strictly from this account's Excel workbooks & compute period-end balance."""
    from datetime import timedelta

    canonical_start = registry.get_canonical_start_date()
    discovered_wbs, errs = discover_account_workbooks(paths, [acc])
    if errs:
        raise CanonicalIntegrityError("; ".join(errs), errors=errs)

    all_txs: List[Any] = []
    for _, _, _, wb_path in sorted(discovered_wbs, key=lambda x: x[1]):
        txs, _ = parse_canonical_workbook(
            wb_path, acc, project_root=paths.root, canonical_start_date=canonical_start
        )
        all_txs.extend(txs)

    win_start = period_start - timedelta(days=window_days)
    win_end = period_end + timedelta(days=window_days)
    in_window = [
        t for t in all_txs
        if (win_start <= t.local_date <= win_end)
        or (t.posting_date is not None and period_start <= t.posting_date <= period_end)
    ]

    # Balance as of period_end (effective posting date if present else local_date)
    bal_at_end: Optional[Decimal] = None
    for t in all_txs:
        eff_d = t.posting_date or t.local_date
        if eff_d <= period_end:
            bal_at_end = quantize_money(t.balance_after)
    if bal_at_end is None and all_txs:
        bal_at_end = quantize_money(all_txs[0].balance_before)
    return in_window, bal_at_end


def _tx_signed_amount(tx: Any) -> Decimal:
    amt = quantize_money(tx.verified_total)
    if tx.flow_direction == "incoming":
        return amt
    if tx.flow_direction == "outgoing":
        return -amt
    return ZERO


def preview_statement_reconciliation(
    paths: ProjectPaths,
    registry: AccountRegistry,
    account_id: str,
    statement_id: str,
    *,
    explicit_allocations: Optional[List[Dict[str, Any]]] = None,
    date_window_days: int = 7,
) -> Dict[str, Any]:
    """Preview 1:1, many-to-one, and one-to-many reconciliation with independent hledger closing-balance assertion."""
    acc = registry.get_account(account_id)
    if acc is None:
        raise ValueError(f"Unknown account_id: {account_id}")
    acc_dir = paths.account_folder(acc.relative_folder)
    stmt_reg = _load_statement_registry(acc_dir)
    stmt = next((s for s in stmt_reg["statements"] if s.get("statement_id") == statement_id), None)
    if stmt is None:
        raise KeyError(f"Statement '{statement_id}' not found on account '{acc.account_id}'.")

    p_start = date.fromisoformat(stmt["period_start"])
    p_end = date.fromisoformat(stmt["period_end"])
    cand_txs, canonical_bal_end = _load_account_canonical_txs_for_period(
        paths, registry, acc, p_start, p_end, window_days=date_window_days
    )
    movements = list(stmt.get("movements") or [])
    mv_by_id = {m["movement_id"]: m for m in movements}
    tx_by_id = {normalize_tx_id(t.transaction_id): t for t in cand_txs}

    matched: List[Dict[str, Any]] = []
    ambiguous: List[Dict[str, Any]] = []
    allocation_errors: List[str] = []
    used_mvs: set[str] = set()
    used_txs: set[str] = set()

    # Pass 0: Explicit owner-specified allocations (many_to_one 007 / one_to_many 008 / manual overrides)
    for alloc in explicit_allocations or []:
        mids = [str(m) for m in (alloc.get("movement_ids") or [])]
        tids = [normalize_tx_id(str(t)) for t in (alloc.get("tx_ids") or [])]
        kind = str(alloc.get("match_kind") or ("many_to_one" if len(tids) > 1 else ("one_to_many" if len(mids) > 1 else "one_to_one")))
        if not mids or not tids:
            allocation_errors.append("Allocation requires at least one movement_id and one tx_id.")
            continue
        if any(mid not in mv_by_id for mid in mids):
            allocation_errors.append(f"Allocation references unknown movement_id(s): {mids}")
            continue
        if any(tid not in tx_by_id for tid in tids):
            allocation_errors.append(f"Allocation references unknown tx_id(s): {tids}")
            continue
        if any(mid in used_mvs for mid in mids) or any(tid in used_txs for tid in tids):
            allocation_errors.append(f"Duplicate allocation detected for movements={mids} / txs={tids}.")
            continue
        mv_sum = quantize_money(sum((quantize_money(mv_by_id[mid]["signed_amount"]) for mid in mids), ZERO))
        tx_sum = quantize_money(sum((_tx_signed_amount(tx_by_id[tid]) for tid in tids), ZERO))
        if mv_sum != tx_sum:
            allocation_errors.append(
                f"Allocation sum mismatch ({kind}): movements={mv_sum:.2f} vs postings={tx_sum:.2f} {acc.currency}."
            )
            continue
        used_mvs.update(mids)
        used_txs.update(tids)
        matched.append(
            {
                "match_kind": kind,
                "basis": "explicit_allocation",
                "movement_ids": mids,
                "tx_ids": tids,
                "amount": f"{mv_sum:.2f}",
                "posting_dates": sorted({mv_by_id[mid]["posting_date"] for mid in mids}),
            }
        )

    # Pass 1: Exact account-scoped bank_reference + exact signed amount (handles 005, 034 principal+fee cleanly)
    for mv in movements:
        mid = mv["movement_id"]
        if mid in used_mvs or not mv.get("bank_reference"):
            continue
        mv_ref = str(mv["bank_reference"]).strip().upper()
        mv_amt = quantize_money(mv["signed_amount"])
        mv_dt = date.fromisoformat(mv["posting_date"])
        cands = [
            t for tid, t in tx_by_id.items()
            if tid not in used_txs
            and t.bank_reference
            and t.bank_reference.strip().upper() == mv_ref
            and _tx_signed_amount(t) == mv_amt
        ]
        if len(cands) == 1:
            t = cands[0]
            tid = normalize_tx_id(t.transaction_id)
            used_mvs.add(mid)
            used_txs.add(tid)
            matched.append(
                {
                    "match_kind": "one_to_one",
                    "basis": "scoped_bank_reference",
                    "movement_ids": [mid],
                    "tx_ids": [tid],
                    "amount": f"{mv_amt:.2f}",
                    "purchase_date": t.local_date.isoformat(),
                    "posting_date": mv["posting_date"],
                    "posting_lag_days": (mv_dt - t.local_date).days,
                }
            )
        elif len(cands) > 1:
            ambiguous.append(
                {
                    "movement_id": mid,
                    "candidate_tx_ids": [normalize_tx_id(t.transaction_id) for t in cands],
                    "reason": f"Multiple postings match reference '{mv_ref}' and amount {mv_amt:.2f}.",
                }
            )

    # Pass 2: Date-window (+-window_days) + exact amount + strictIdChecking (Actual Budget style, nearest date first)
    for mv in movements:
        mid = mv["movement_id"]
        if mid in used_mvs:
            continue
        mv_amt = quantize_money(mv["signed_amount"])
        mv_dt = date.fromisoformat(mv["posting_date"])
        mv_ref = str(mv.get("bank_reference") or "").strip().upper()
        mv_desc_norm = _norm_desc(mv.get("description") or "")
        cands: List[Tuple[int, int, Any]] = []
        for tid, t in tx_by_id.items():
            if tid in used_txs or _tx_signed_amount(t) != mv_amt:
                continue
            tx_ref = str(t.bank_reference or "").strip().upper()
            if mv_ref and tx_ref and mv_ref != tx_ref:
                continue  # strictIdChecking: never merge two distinct references
            eff_d = t.posting_date or t.local_date
            dist = abs((mv_dt - eff_d).days)
            if dist > date_window_days:
                continue
            merch_norm = _norm_desc(t.merchant or "")
            merch_hit = 0 if (merch_norm and merch_norm in mv_desc_norm) else 1
            cands.append((merch_hit, dist, t))
        cands.sort(key=lambda item: (item[0], item[1], normalize_tx_id(item[2].transaction_id)))
        if len(cands) == 1:
            t = cands[0][2]
            tid = normalize_tx_id(t.transaction_id)
            used_mvs.add(mid)
            used_txs.add(tid)
            matched.append(
                {
                    "match_kind": "one_to_one",
                    "basis": "amount_window_merchant" if cands[0][0] == 0 else "amount_window",
                    "movement_ids": [mid],
                    "tx_ids": [tid],
                    "amount": f"{mv_amt:.2f}",
                    "purchase_date": t.local_date.isoformat(),
                    "posting_date": mv["posting_date"],
                    "posting_lag_days": (mv_dt - t.local_date).days,
                }
            )
        elif len(cands) > 1:
            if cands[0][0] == 0 and cands[1][0] == 1:
                t = cands[0][2]
                tid = normalize_tx_id(t.transaction_id)
                used_mvs.add(mid)
                used_txs.add(tid)
                matched.append(
                    {
                        "match_kind": "one_to_one",
                        "basis": "amount_window_merchant",
                        "movement_ids": [mid],
                        "tx_ids": [tid],
                        "amount": f"{mv_amt:.2f}",
                        "purchase_date": t.local_date.isoformat(),
                        "posting_date": mv["posting_date"],
                        "posting_lag_days": (mv_dt - t.local_date).days,
                    }
                )
            else:
                ambiguous.append(
                    {
                        "movement_id": mid,
                        "candidate_tx_ids": [normalize_tx_id(x[2].transaction_id) for x in cands],
                        "reason": f"Multiple postings match amount {mv_amt:.2f} within +/-{date_window_days} days.",
                    }
                )

    unmatched_movements = [m for m in movements if m["movement_id"] not in used_mvs]
    unmatched_txs = [
        {
            "transaction_id": normalize_tx_id(t.transaction_id),
            "local_date": t.local_date.isoformat(),
            "posting_date": t.posting_date.isoformat() if t.posting_date else None,
            "signed_amount": f"{_tx_signed_amount(t):.2f}",
            "merchant": t.merchant,
            "bank_reference": t.bank_reference,
        }
        for tid, t in tx_by_id.items()
        if tid not in used_txs and p_start <= (t.posting_date or t.local_date) <= p_end
    ]

    # Independent hledger-style closing balance assertion (never invents an adjustment!)
    stmt_close = quantize_money(stmt["closing_balance"]) if stmt.get("closing_balance") is not None else None
    bal_diff: Optional[Decimal] = None
    bal_matches = False
    if canonical_bal_end is not None and stmt_close is not None:
        bal_diff = quantize_money(canonical_bal_end - stmt_close)
        bal_matches = bal_diff == ZERO

    completeness_ok = bool(stmt.get("completeness_ok", False))
    can_certify = (
        completeness_ok
        and not allocation_errors
        and not ambiguous
        and not unmatched_movements
        and not unmatched_txs
        and bal_matches
        and not (stmt.get("held_rows") or [])
    )
    plan: Dict[str, Any] = {
        "ok": len(allocation_errors) == 0,
        "account_id": acc.account_id,
        "currency": acc.currency,
        "statement_id": statement_id,
        "statement_sha256": stmt.get("sha256"),
        "period_start": stmt["period_start"],
        "period_end": stmt["period_end"],
        "matched": matched,
        "ambiguous": ambiguous,
        "unmatched_statement_movements": unmatched_movements,
        "unmatched_ledger_txs": unmatched_txs,
        "allocation_errors": allocation_errors,
        "completeness_ok": completeness_ok,
        "completeness_errors": list(stmt.get("completeness_errors") or []),
        "balance_assertion": {
            "as_of_date": stmt["period_end"],
            "currency": acc.currency,
            "canonical_balance": money_str(canonical_bal_end) if canonical_bal_end is not None else None,
            "statement_closing_balance": money_str(stmt_close) if stmt_close is not None else None,
            "difference": money_str(bal_diff) if bal_diff is not None else None,
            "matches": bal_matches,
        },
        "can_certify_reconciled": can_certify,
    }
    plan["plan_sha256"] = canonical_payload_digest(plan)
    return plan


def apply_statement_reconciliation(
    paths: ProjectPaths,
    registry: AccountRegistry,
    account_id: str,
    statement_id: str,
    reconciliation_plan: Dict[str, Any],
    *,
    approval_id: str,
    certify_reconciled: bool = False,
) -> Dict[str, Any]:
    """Apply an owner-approved statement reconciliation plan and optionally certify the period checkpoint."""
    acc = registry.get_account(account_id)
    if acc is None:
        raise ValueError(f"Unknown account_id: {account_id}")

    with ExecutionLock(paths.temporary_dir, owner_script="bank_statements.py", wait_timeout=5.0):
        assert_no_unresolved_recovery_state(paths, operation=f"apply statement reconciliation for {acc.account_id}")
        registry.assert_ledger_compatible(operation=f"apply statement reconciliation for {acc.account_id}")

        verify_statement_reconciliation_approval(
            paths,
            approval_id,
            account_id=acc.account_id,
            statement_id=statement_id,
            reconciliation_plan=reconciliation_plan,
        )

        if certify_reconciled and not reconciliation_plan.get("can_certify_reconciled", False):
            reasons = list(reconciliation_plan.get("completeness_errors") or [])
            if reconciliation_plan.get("unmatched_statement_movements"):
                reasons.append(f"{len(reconciliation_plan['unmatched_statement_movements'])} unmatched statement movement(s)")
            if reconciliation_plan.get("ambiguous"):
                reasons.append(f"{len(reconciliation_plan['ambiguous'])} ambiguous match(es)")
            if not (reconciliation_plan.get("balance_assertion") or {}).get("matches"):
                reasons.append("closing balance assertion mismatch or missing closing balance")
            raise ValueError(
                f"Cannot certify statement '{statement_id}' as RECONCILED: {'; '.join(reasons) or 'incomplete verification'}."
            )

        acc_dir = paths.account_folder(acc.relative_folder)
        reg_path = acc_dir / STATEMENT_REGISTRY_FILENAME
        stmt_reg = _load_statement_registry(acc_dir)
        stmt = next((s for s in stmt_reg["statements"] if s.get("statement_id") == statement_id), None)
        if stmt is None:
            raise KeyError(f"Statement '{statement_id}' not found on {acc.account_id}.")

        checkpoint = {
            "checkpoint_id": f"CHK-{acc.account_id}-{stmt['period_end']}-V{stmt.get('version', 1)}",
            "statement_id": statement_id,
            "period_start": stmt["period_start"],
            "period_end": stmt["period_end"],
            "closing_balance": (reconciliation_plan.get("balance_assertion") or {}).get("statement_closing_balance"),
            "canonical_balance": (reconciliation_plan.get("balance_assertion") or {}).get("canonical_balance"),
            "status": "RECONCILED" if certify_reconciled else "PARTIALLY_MATCHED",
            "approval_id": approval_id,
            "applied_at": datetime.now().isoformat(timespec="seconds"),
            "invalidated_by_tx_ids": [],
        }
        stmt["reconciliation"] = {
            "plan_sha256": reconciliation_plan.get("plan_sha256"),
            "approval_id": approval_id,
            "matched": list(reconciliation_plan.get("matched") or []),
            "unmatched_statement_movements": list(reconciliation_plan.get("unmatched_statement_movements") or []),
            "balance_assertion": dict(reconciliation_plan.get("balance_assertion") or {}),
            "checkpoint": checkpoint,
        }

        _save_statement_registry(acc_dir, stmt_reg)
        registry.set_statement_registry_hash(acc.account_id, sha256_file(reg_path))
        mark_approval_consumed(paths, approval_id)
        return {"ok": True, "statement_id": statement_id, "checkpoint": checkpoint}


def find_affected_reconciliation_checkpoints(
    paths: ProjectPaths,
    account: Any,
    effective_date: date,
) -> List[Dict[str, Any]]:
    """Return every reconciled/matched statement checkpoint whose period ends on or after `effective_date`."""
    acc_dir = paths.account_folder(account.relative_folder)
    reg_path = acc_dir / STATEMENT_REGISTRY_FILENAME
    if not reg_path.exists():
        return []
    stmt_reg = _load_statement_registry(acc_dir)
    affected: List[Dict[str, Any]] = []
    for s in stmt_reg.get("statements") or []:
        recon = s.get("reconciliation") or {}
        chk = recon.get("checkpoint")
        if not chk:
            continue
        try:
            p_end = date.fromisoformat(str(chk.get("period_end") or s.get("period_end")))
        except ValueError:
            continue
        if p_end >= effective_date and chk.get("status") in ("RECONCILED", "PARTIALLY_MATCHED", "NEEDS_REVERIFICATION"):
            affected.append(
                {
                    "checkpoint_id": chk.get("checkpoint_id"),
                    "statement_id": s.get("statement_id"),
                    "period_start": chk.get("period_start"),
                    "period_end": chk.get("period_end"),
                    "previous_status": chk.get("status"),
                }
            )
    return affected


def mark_checkpoints_needs_reverification(
    paths: ProjectPaths,
    registry: AccountRegistry,
    account: Any,
    effective_date: date,
    tx_id: str,
    reason: str = "",
) -> List[Dict[str, Any]]:
    """Mark all statement checkpoints on or after `effective_date` as `NEEDS_REVERIFICATION` (Scenario 091)."""
    acc_dir = paths.account_folder(account.relative_folder)
    reg_path = acc_dir / STATEMENT_REGISTRY_FILENAME
    if not reg_path.exists():
        return []
    stmt_reg = _load_statement_registry(acc_dir)
    updated: List[Dict[str, Any]] = []
    dirty = False
    for s in stmt_reg.get("statements") or []:
        recon = s.get("reconciliation") or {}
        chk = recon.get("checkpoint")
        if not chk:
            continue
        try:
            p_end = date.fromisoformat(str(chk.get("period_end") or s.get("period_end")))
        except ValueError:
            continue
        if p_end >= effective_date and chk.get("status") in ("RECONCILED", "PARTIALLY_MATCHED", "NEEDS_REVERIFICATION"):
            prev_st = chk.get("status")
            chk["status"] = "NEEDS_REVERIFICATION"
            inv_list = list(chk.get("invalidated_by_tx_ids") or [])
            if tx_id not in inv_list:
                inv_list.append(tx_id)
            chk["invalidated_by_tx_ids"] = inv_list
            if reason:
                chk["invalidation_reason"] = reason
            chk["invalidated_at"] = datetime.now().isoformat(timespec="seconds")
            dirty = True
            updated.append(
                {
                    "checkpoint_id": chk.get("checkpoint_id"),
                    "statement_id": s.get("statement_id"),
                    "period_start": chk.get("period_start"),
                    "period_end": chk.get("period_end"),
                    "previous_status": prev_st,
                    "new_status": "NEEDS_REVERIFICATION",
                    "invalidated_by_tx_id": tx_id,
                }
            )
    if dirty:
        _save_statement_registry(acc_dir, stmt_reg)
        registry.set_statement_registry_hash(account.account_id, sha256_file(reg_path))
    return updated
