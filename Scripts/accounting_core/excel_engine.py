"""Canonical Excel Accounting Engine (`excel_engine.py`).

Implements Sections 17–23 + Audit Round 1 Corrections (#2, #4, #8, #11, #12):
- Exact 10 columns: Column A (visual connection margin) + Columns B–J (9 data columns).
- Strictly 3 actual Excel rows per item and per bottom bold transaction total.
- Full canonical Excel parser (`parse_canonical_workbook`) enabling Master Sync,
  Settlements, Verification, and JSON regeneration directly from Excel WITHOUT requiring JSON.
- Independent 8-quantity receipt vs bank vs calculated validation (`verify_transaction_math`).
- Atomic `.xlsx` saves (`atomic_save_workbook`) preventing mid-write workbook corruption.
- Print-ready landscape fit-to-width layout & generous widths preventing `###` clipping in LibreOffice Calc.
"""

from __future__ import annotations

import hashlib
import base64
import json
import os
import re
import tempfile
import zipfile
from datetime import date, datetime, time
from decimal import Decimal
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

from .constants import (
    CLOSED_OBLIGATION_STATUSES,
    CONNECTOR_BORDER_COLOR,
    COUNTRY_TEXT_COLOR,
    EVIDENCE_TYPES,
    LINK_TEXT_COLOR,
    SETTLEMENT_COLORS,
    TABLE_THEMES,
    TRANSACTION_TYPES,
    is_date_canonical,
)
from .fast_xlsx import accelerate_workbook_styles, load_fast_canonical_workbook
from .formula_eval import TOKEN_RE, FormulaValidationResult, WorkbookFormulaEvaluator
from .models import (
    AccountRecord,
    DueDateAmendmentRecord,
    EvidenceItem,
    ObligationRecord,
    SettlementPaymentRecord,
    TransactionItem,
    TransactionRecord,
    ValidationReport,
)
from .money import ZERO, currency_number_format, decimal_to_excel_number, money_str, quantize_money, to_decimal
from .numbering import assign_item_ids, normalize_tx_id, parse_canonical_tx_number
from .paths import atomic_replace_file

COLUMN_HEADERS = [
    "Transaction ID",          # B (2)
    "Date / Time / Country",   # C (3)
    "Account",                 # D (4)
    "Category / Subcategory",  # E (5)
    "Description",             # F (6)
    "Price",                   # G (7)
    "Balance",                 # H (8)
    "Location",                # I (9)
    "Transaction Proof",       # J (10)
]

COLUMN_WIDTHS = {
    "A": 4.5,   # Visual connection margin
    "B": 15.0,  # Transaction ID
    "C": 22.0,  # Date / Time / Country
    "D": 24.0,  # Account
    "E": 23.0,  # Category / Subcategory
    "F": 40.0,  # Description
    "G": 20.0,  # Price (generous so currency never renders as ###)
    "H": 21.0,  # Balance (generous so currency never renders as ###)
    "I": 24.0,  # Location
    "J": 34.0,  # Transaction Proof
}

DATE_FMT = "dd/mm/yyyy"
TIME_FMT = "h:mm AM/PM"

TX_TITLE_RE = re.compile(r"^TRANSACTION\s+([A-Za-z0-9\-]+)\s+[—\-]\s+(.*)$")
ITEM_ID_RE = re.compile(r"^([A-Za-z0-9\-]+)\.\d{2}(?:\.\d{2})?$")
FX_NOTE_RE = re.compile(r"Orig:\s*([0-9,]+\.\d{2})\s+([A-Z]{3,5})(?:\s*@\s*([0-9.]+))?")
DISC_NOTE_RE = re.compile(r"Discount:\s*-?([0-9,]+\.\d{2})")
SVC_NOTE_RE = re.compile(r"Service:\s*\+?([0-9,]+\.\d{2})")
TAX_RATE_NOTE_RE = re.compile(r"Tax\s+([0-9.]+)%(?:\s*(incl\.))?")
REP_TX_RE = re.compile(r"Tx\s+([A-Za-z0-9\-]+)")
_ITEM_QTY_NOTE_RE = re.compile(r"^qty=([0-9]+(?:\.[0-9]+)?)\s+([A-Za-z0-9_/% .-]+)$")
_OB_DUE_DATE_RE = re.compile(r"\s*\[Due:\s*(\d{4}-\d{2}-\d{2})\]\s*$")
_OB_DUE_LOG_RE = re.compile(r"\s*\[DueLog:\s*([^\]]+)\]\s*$")
_OB_ADJ_FORF_TAG = "[FORFEITED]"
_OB_ADJ_WOFF_TAG = "[WRITTEN OFF]"
_OB_ADJ_REV_TAG = "[REVERSAL]"
_OB_ADJ_DENY_TAG = "[DENIAL]"
_OB_ADJ_CAPINT_TAG = "[CAP-INT]"
_OB_ADJ_NOV_TAG = "[NOVATION]"
_OB_ADJ_OFFSET_TAG = "[OFFSET]"
_OB_ADJ_DIRECT3P_TAG = "[DIRECT-3P]"
_OB_ADJ_DEPAPP_TAG = "[DEP-APPLIED]"
_OB_ADJ_WAIVER_TAG = "[WAIVER]"
_OB_ADJ_REVAMT_TAG = "[REVISION]"
_OB_REVISED_ORIG_RE = re.compile(r"\s*\[Revised:\s*([0-9]+(?:\.[0-9]+)?)\]")
_OB_DISPUTED_RE = re.compile(r"\s*\[Disputed:\s*([0-9]+(?:\.[0-9]+)?)\]")
_OB_WAIVED_FC_RE = re.compile(r"\s*\[WaivedForecast:\s*([0-9]+(?:\.[0-9]+)?)\]")
_OB_REJECTED_PERS_TAG = "[RejectedPersonal]"

_OB_SUBROW_TAG_TO_EVENT: Tuple[Tuple[str, str], ...] = (
    (_OB_ADJ_FORF_TAG, "forfeiture"),
    (_OB_ADJ_WOFF_TAG, "write_off"),
    (_OB_ADJ_REV_TAG, "reversal"),
    (_OB_ADJ_DENY_TAG, "denial"),
    (_OB_ADJ_CAPINT_TAG, "capitalized_interest"),
    (_OB_ADJ_NOV_TAG, "novation"),
    (_OB_ADJ_OFFSET_TAG, "offset"),
    (_OB_ADJ_DIRECT3P_TAG, "direct_third_party"),
    (_OB_ADJ_DEPAPP_TAG, "deposit_applied"),
    (_OB_ADJ_WAIVER_TAG, "waiver"),
    (_OB_ADJ_REVAMT_TAG, "revision"),
)

_OB_EVENT_TO_SUBROW_TAG: Dict[str, str] = {ev: tag for tag, ev in _OB_SUBROW_TAG_TO_EVENT}


def _parse_obligation_subrow_event_type(col_b_text: str) -> str:
    for tag, ev in _OB_SUBROW_TAG_TO_EVENT:
        if tag in col_b_text:
            return ev
    return "settlement"


def _item_cash_contribution_sign(component_type: Optional[str]) -> int:
    """Return +1 for standard items, -1 for deductions (payroll/origination/platform), 0 for non-cash/financed."""
    c = (component_type or "").strip().lower()
    if c == "deduction":
        return -1
    if c in ("non_cash_redemption", "financed_principal"):
        return 0
    return 1


# Neutral fixed technical OOXML/ZIP timestamp epoch for deterministic workbook serialization.
_DETERMINISTIC_XLSX_DT = datetime(2000, 1, 1, 0, 0, 0)
_DETERMINISTIC_ZIP_DT = (2000, 1, 1, 0, 0, 0)
_DETERMINISTIC_ISO_TS = "2000-01-01T00:00:00Z"

# Shared immutable cell styles reused across transaction rows (identical formatting, less allocation).
_F_10_DARK = Font(name="Calibri", size=10, color="102A43")
_F_10_BOLD_DARK = Font(name="Calibri", size=10, bold=True, color="102A43")
_F_10_BOLD_COUNTRY = Font(name="Calibri", size=10, bold=True, color=COUNTRY_TEXT_COLOR)
_F_9_SLATE = Font(name="Calibri", size=9, color="334E68")
_F_9_BOLD_SLATE = Font(name="Calibri", size=9, bold=True, color="334E68")
_F_9_MUTED = Font(name="Calibri", size=9, color="486581")
_F_9_BOLD_MUTED = Font(name="Calibri", size=9, bold=True, color="486581")
_F_9_LINK = Font(name="Calibri", size=9, color=LINK_TEXT_COLOR, underline="single")
_F_9_BOLD_LINK = Font(name="Calibri", size=9, bold=True, color=LINK_TEXT_COLOR, underline="single")
_F_8_ITALIC_MUTED = Font(name="Calibri", size=8, italic=True, color="627D98")
_F_META = Font(name="Calibri", size=8, italic=True, color="486581")
_AL_LEFT = Alignment(horizontal="left", vertical="center")
_AL_LEFT_WRAP = Alignment(horizontal="left", vertical="center", wrap_text=True)
_AL_RIGHT = Alignment(horizontal="right", vertical="center")
_AL_CENTER = Alignment(horizontal="center", vertical="center")
_AL_CENTER_WRAP = Alignment(horizontal="center", vertical="center", wrap_text=True)
_AL_META_LEFT = Alignment(horizontal="left", vertical="center", shrink_to_fit=True)
_AL_META_CENTER = Alignment(horizontal="center", vertical="center", shrink_to_fit=True)
_FILL_META = PatternFill("solid", fgColor="F1F5F9")
_FILL_TRANSFER_IN = PatternFill("solid", fgColor="E6F4EA")
_FILL_TRANSFER_OUT = PatternFill("solid", fgColor="FBE9E7")
_SIDE_NONE = Side(style=None)
_FORMULA_INJECTION_PREFIXES = ("=", "+", "-", "@", "\t", "\r")
_EXCEL_MAX_CELL_CHARS = 32_767
_EXCEL_MAX_SHEET_ROWS = 1_048_576
_OB_FORFEITED_RE = re.compile(r"forfeited:\s*([0-9]+\.\d{2})", re.IGNORECASE)
_OB_WRITTEN_OFF_RE = re.compile(r"written off:\s*([0-9]+\.\d{2})", re.IGNORECASE)
_THEME_STYLE_CACHE: Dict[str, Dict[str, Any]] = {}
_OB_STYLE_CACHE: Dict[str, Dict[str, Any]] = {}
_SUB_FILL_OB = PatternFill("solid", fgColor="FAFBFD")
_SUB_DATE_FONT_OB = Font(name="Calibri", size=8, color="486581")
_SUB_CTRY_FONT_OB = Font(name="Calibri", size=8, bold=True, color=COUNTRY_TEXT_COLOR)
_SUB_DESC_FONT_OB = Font(name="Calibri", size=8, color="334E68")
_SUB_AMT_FONT_OB = Font(name="Calibri", size=9, bold=True, color="1B5E20")
_SUB_LINK_FONT_OB = Font(name="Calibri", size=8, color=LINK_TEXT_COLOR, underline="single")


def _get_theme_styles(theme_key: str) -> Dict[str, Any]:
    cached = _THEME_STYLE_CACHE.get(theme_key)
    if cached is not None:
        return cached
    theme = TABLE_THEMES.get(theme_key, TABLE_THEMES["outgoing"])
    thin = Side(style="thin", color=theme["border"])
    med = Side(style="medium", color=theme["border"])
    cell_border = Border(left=thin, right=thin, top=thin, bottom=thin)
    styles = {
        "cell_border": cell_border,
        "top_border": Border(left=thin, right=thin, top=med, bottom=thin),
        "total_top_border": Border(left=thin, right=thin, top=med, bottom=thin),
        "total_mid_border": Border(left=thin, right=thin),
        "total_bot_border": Border(left=thin, right=thin, top=thin, bottom=med),
        "item_r1_border": Border(left=thin, right=thin, top=thin, bottom=_SIDE_NONE),
        "item_r2_border": Border(left=thin, right=thin, top=_SIDE_NONE, bottom=_SIDE_NONE),
        "item_r3_border": Border(left=thin, right=thin, top=_SIDE_NONE, bottom=thin),
        "title_fill": PatternFill("solid", fgColor=theme["title_fill"]),
        "heading_fill": PatternFill("solid", fgColor=theme["heading_fill"]),
        "col_hdr_fill": PatternFill("solid", fgColor=theme["col_header_fill"]),
        "body_fill": PatternFill("solid", fgColor=theme["body_fill"]),
        "total_fill": PatternFill("solid", fgColor=theme["total_fill"]),
        "title_font": Font(name="Calibri", size=11, bold=True, color=theme["title_text"]),
        "title_bold10_font": Font(name="Calibri", size=10, bold=True, color=theme["title_text"]),
        "title_meta_font": Font(name="Calibri", size=9, italic=True, color=theme["title_text"]),
    }
    _THEME_STYLE_CACHE[theme_key] = styles
    return styles


def _get_obligation_styles(status: str) -> Dict[str, Any]:
    cached = _OB_STYLE_CACHE.get(status)
    if cached is not None:
        return cached
    palette = SETTLEMENT_COLORS.get(status, SETTLEMENT_COLORS["UNRESOLVED"])
    side = Side(style="thin", color=palette["border"])
    styles = {
        "fill": PatternFill("solid", fgColor=palette["fill"]),
        "border": Border(left=side, right=side, top=side, bottom=side),
        "bold": Font(name="Calibri", size=9, bold=True, color=palette["text"]),
        "plain": Font(name="Calibri", size=9, color=palette["text"]),
        "italic": Font(name="Calibri", size=9, italic=True, color=palette["text"]),
    }
    _OB_STYLE_CACHE[status] = styles
    return styles


def set_text_cell(ws, row: int, col: int, value: Optional[str]) -> Any:
    """Write a text value safely so spreadsheet apps never evaluate untrusted text as a formula."""
    cell = ws.cell(row=row, column=col)
    if value is None:
        cell.value = None
        return cell
    text = str(value)
    if len(text) > _EXCEL_MAX_CELL_CHARS:
        raise ValueError(
            f"Text cell length ({len(text)}) exceeds Excel's hard {_EXCEL_MAX_CELL_CHARS}-character cell limit."
        )
    cell.value = text
    if text and text[0] in _FORMULA_INJECTION_PREFIXES:
        cell.data_type = "s"
        cell.quotePrefix = True
    return cell


def _check_external_spreadsheet_locks(target_path: Path) -> None:
    """Fail fast if Excel (`~$<name>`) or LibreOffice (`.~lock.<name>#`) holds a live lock file."""
    parent = target_path.parent
    if not parent.exists():
        return
    excel_lock = parent / f"~${target_path.name}"
    lo_lock = parent / f".~lock.{target_path.name}#"
    for lock_file, app_name in ((excel_lock, "Microsoft Excel"), (lo_lock, "LibreOffice Calc")):
        if lock_file.exists():
            raise PermissionError(
                f"Cannot modify workbook '{target_path.name}': external lock file '{lock_file.name}' "
                f"indicates the workbook is open in {app_name}. Close it before saving."
            )


def _fsync_file(file_path: Path) -> None:
    """Explicitly flush file contents to durable storage before atomic replacement."""
    with file_path.open("rb+") as fh:
        fh.flush()
        os.fsync(fh.fileno())


def _normalize_xlsx_zip_deterministically(src_xlsx: Path, dst_xlsx: Path) -> None:
    """Rewrite `.xlsx` ZIP entries with deterministic sorted order & fixed timestamps so identical
    financial workbooks produce deterministic output without incidental ZIP/clock variance.
    """
    with zipfile.ZipFile(src_xlsx, "r") as zin:
        entries = sorted(zin.infolist(), key=lambda info: info.filename)
        with zipfile.ZipFile(dst_xlsx, "w", compression=zipfile.ZIP_DEFLATED, compresslevel=1, allowZip64=True) as zout:
            for info in entries:
                raw = zin.read(info.filename)
                if info.filename == "docProps/core.xml":
                    try:
                        xml_txt = raw.decode("utf-8")
                        xml_txt = re.sub(
                            r"(<dcterms:(?:created|modified)[^>]*>)[^<]*(</dcterms:(?:created|modified)>)",
                            rf"\g<1>{_DETERMINISTIC_ISO_TS}\g<2>",
                            xml_txt,
                        )
                        raw = xml_txt.encode("utf-8")
                    except Exception:
                        pass
                zi = zipfile.ZipInfo(filename=info.filename, date_time=_DETERMINISTIC_ZIP_DT)
                zi.compress_type = zipfile.ZIP_DEFLATED
                zi.external_attr = 0o644 << 16
                zout.writestr(zi, raw)


def atomic_save_workbook(
    wb: openpyxl.Workbook,
    target_path: Path,
    *,
    expected_sha256: Optional[str] = None,
) -> None:
    """Save an OpenPyXL workbook deterministically & durably via sibling temp + fsync + replace."""
    target_path.parent.mkdir(parents=True, exist_ok=True)
    _check_external_spreadsheet_locks(target_path)
    if expected_sha256 is not None and target_path.exists():
        h = hashlib.sha256()
        with target_path.open("rb") as fh:
            for chunk in iter(lambda: fh.read(65536), b""):
                h.update(chunk)
        actual_sha = h.hexdigest()
        if actual_sha != expected_sha256:
            raise RuntimeError(
                f"Concurrent external modification detected on workbook '{target_path.name}' "
                f"(expected SHA-256 {expected_sha256[:12]}..., found {actual_sha[:12]}...)."
            )
    # Normalize volatile workbook timestamps so regenerated workbooks stay deterministic
    try:
        wb.properties.creator = "Money and Accounting"
        wb.properties.lastModifiedBy = "Money and Accounting"
        wb.properties.created = _DETERMINISTIC_XLSX_DT
        wb.properties.modified = _DETERMINISTIC_XLSX_DT
    except Exception:
        pass

    fd1, raw_tmp = tempfile.mkstemp(
        prefix=f".{target_path.stem}_raw_", suffix=".tmp.xlsx", dir=str(target_path.parent)
    )
    os.close(fd1)
    fd2, norm_tmp = tempfile.mkstemp(
        prefix=f".{target_path.stem}_", suffix=".tmp.xlsx", dir=str(target_path.parent)
    )
    os.close(fd2)
    raw_path = Path(raw_tmp)
    tmp_path = Path(norm_tmp)
    try:
        from openpyxl.writer.excel import ExcelWriter

        with zipfile.ZipFile(raw_path, "w", compression=zipfile.ZIP_STORED, allowZip64=True) as raw_archive:
            ExcelWriter(wb, raw_archive).save()
        _normalize_xlsx_zip_deterministically(raw_path, tmp_path)
        _fsync_file(tmp_path)
        raw_path.unlink(missing_ok=True)
        atomic_replace_file(tmp_path, target_path)
    except PermissionError as exc:
        raw_path.unlink(missing_ok=True)
        tmp_path.unlink(missing_ok=True)
        raise PermissionError(
            f"Cannot save workbook (file locked or open in another app?): {target_path}"
        ) from exc
    except Exception:
        raw_path.unlink(missing_ok=True)
        tmp_path.unlink(missing_ok=True)
        raise


def sanitize_sheet_title(
    name: str, *, existing_sheet_map: Optional[Dict[str, str]] = None
) -> str:
    """Convert an income-cycle heading into a valid <=31-char Excel worksheet title without collisions."""
    raw = str(name or "").strip()
    cleaned = re.sub(r"[:\\/?*\[\]]", "-", raw).strip("'")
    if not cleaned:
        cleaned = "Cycle"
    needs_suffix = (len(cleaned) > 31) or (cleaned != raw)
    if not needs_suffix and existing_sheet_map:
        existing_heading = existing_sheet_map.get(cleaned.lower())
        if existing_heading is not None and existing_heading.strip() != raw:
            needs_suffix = True
    if not needs_suffix:
        return cleaned
    digest = hashlib.sha256(raw.encode("utf-8")).hexdigest()[:6]
    prefix = cleaned[:24].rstrip("'") or "Cycle"
    return f"{prefix}~{digest}"


def _workbook_sheet_heading_map(wb: openpyxl.Workbook) -> Dict[str, str]:
    return {sn.lower(): str(wb[sn]["B2"].value or "").strip() for sn in wb.sheetnames}


def resolve_cycle_sheet_name(wb: openpyxl.Workbook, cycle_title: str) -> Optional[str]:
    """Find the existing worksheet matching `cycle_title` by full `B2` heading or sanitized title."""
    target_raw = str(cycle_title or "").strip()
    if not target_raw:
        return None
    for sn in wb.sheetnames:
        b2 = str(wb[sn]["B2"].value or "").strip()
        if b2 and b2 == target_raw:
            return sn
    sanitized = sanitize_sheet_title(target_raw)
    for sn in wb.sheetnames:
        if sn == sanitized or sn.lower() == sanitized.lower():
            b2 = str(wb[sn]["B2"].value or "").strip()
            if not b2 or "Uninitialized" in b2 or b2 == target_raw:
                return sn
    return None


def quote_sheet_name(sheet_name: str) -> str:
    escaped = sheet_name.replace("'", "''")
    return f"'{escaped}'"


def _configure_print_setup(ws) -> None:
    """Configure landscape fit-to-1-page-wide layout for crisp PDF/print/LibreOffice inspection."""
    ws.page_setup.orientation = ws.ORIENTATION_LANDSCAPE
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0


def _setup_sheet_layout(
    ws,
    year: int | str,
    cycle_title: str,
    account_display: str,
    currency: str,
    opening_balance: Optional[Decimal] = None,
    opening_balance_formula: Optional[str] = None,
    is_master: bool = False,
) -> None:
    for col_letter, width in COLUMN_WIDTHS.items():
        ws.column_dimensions[col_letter].width = width

    ws.merge_cells("B1:J1")
    c1 = ws["B1"]
    c1.value = f"{year} TRANSACTIONS"
    c1.font = Font(name="Calibri", size=16, bold=True, color="102A43")
    c1.alignment = Alignment(horizontal="center", vertical="center")
    c1.fill = PatternFill("solid", fgColor="D9E2EC")
    ws.row_dimensions[1].height = 30

    ws.merge_cells("B2:J2")
    c2 = set_text_cell(ws, 2, 2, cycle_title)
    c2.font = Font(name="Calibri", size=13, bold=True, color="243B53")
    c2.alignment = Alignment(horizontal="center", vertical="center")
    c2.fill = PatternFill("solid", fgColor="EDF2F7")
    ws.row_dimensions[2].height = 25

    ws.row_dimensions[3].height = 10

    ws.merge_cells("B4:G4")
    c4 = ws["B4"]
    thin = Side(style="thin", color="BCCCDC")
    box_border = Border(left=thin, right=thin, top=thin, bottom=thin)
    if is_master:
        c4.value = "MASTER LEDGER — DERIVED ONE-WAY FROM CANONICAL ACCOUNT WORKBOOKS (PER-ACCOUNT CURRENCIES PRESERVED)"
        c4.font = Font(name="Calibri", size=10, bold=True, color="334E68")
        c4.alignment = Alignment(horizontal="left", vertical="center")
        for col in range(2, 11):
            ws.cell(row=4, column=col).border = box_border
            ws.cell(row=4, column=col).fill = PatternFill("solid", fgColor="F0F4F8")
    else:
        c4.value = f"Cycle Opening Balance — {account_display} ({currency})"
        c4.font = Font(name="Calibri", size=11, bold=True, color="102A43")
        c4.alignment = Alignment(horizontal="left", vertical="center")
        bal_cell = ws["H4"]
        if opening_balance_formula:
            bal_cell.value = opening_balance_formula
        elif opening_balance is not None:
            bal_cell.value = decimal_to_excel_number(opening_balance, currency=currency)
        else:
            bal_cell.value = None
        bal_cell.number_format = currency_number_format(currency)
        bal_cell.font = Font(name="Calibri", size=11, bold=True, color="102A43")
        bal_cell.alignment = Alignment(horizontal="right", vertical="center")
        for col in range(2, 11):
            ws.cell(row=4, column=col).border = box_border
            ws.cell(row=4, column=col).fill = PatternFill("solid", fgColor="F0F4F8")
    ws.row_dimensions[4].height = 22

    ws.row_dimensions[5].height = 12
    ws.row_dimensions[6].height = 12

    ws.views.sheetView[0].showGridLines = True
    ws.freeze_panes = "B5"
    _configure_print_setup(ws)


def _create_blank_workbook(
    target_path: Path,
    *,
    year: int | str,
    cycle_title: str,
    account_display: str,
    currency: str,
    opening_balance: Optional[Decimal] = None,
    is_master: bool = False,
) -> Path:
    wb = openpyxl.Workbook()
    try:
        ws = wb.active
        ws.title = sanitize_sheet_title("Uninitialized Cycle" if "Uninitialized" in cycle_title else cycle_title)
        _setup_sheet_layout(
            ws=ws,
            year=year,
            cycle_title=cycle_title,
            account_display=account_display,
            currency=currency,
            opening_balance=opening_balance,
            is_master=is_master,
        )
        atomic_save_workbook(wb, target_path)
    finally:
        wb.close()
    return target_path


def create_blank_account_workbook(
    target_path: Path,
    year: int,
    account_display: str,
    currency: str,
    cycle_title: str = "[Income Cycle — Uninitialized]",
    opening_balance: Optional[Decimal] = None,
) -> Path:
    if isinstance(year, bool) or not isinstance(year, int) or year < 1900 or year > 9999:
        raise ValueError(f"Explicit 4-digit accounting year is required, got {year!r}.")
    ccy = str(currency or "").strip().upper()
    if not re.fullmatch(r"[A-Z]{3,5}", ccy):
        raise ValueError(f"Explicit ISO currency code is required for account workbook, got {currency!r}.")
    return _create_blank_workbook(
        target_path,
        year=year,
        cycle_title=cycle_title,
        account_display=account_display,
        currency=ccy,
        opening_balance=opening_balance,
        is_master=False,
    )


def create_blank_master_workbook(
    target_path: Path,
    year: int,
    cycle_title: str = "[Income Cycle — Uninitialized]",
) -> Path:
    if isinstance(year, bool) or not isinstance(year, int) or year < 1900 or year > 9999:
        raise ValueError(f"Explicit 4-digit accounting year is required for Master workbook, got {year!r}.")
    return _create_blank_workbook(
        target_path,
        year=year,
        cycle_title=cycle_title,
        account_display="All Accounts",
        currency="",
        is_master=True,
    )


def create_template_transaction_workbook(target_path: Path) -> Path:
    """Create a neutral, owner-free blank transaction workbook template for `Scripts/Templates/`."""
    return _create_blank_workbook(
        target_path,
        year="[YYYY]",
        cycle_title="[Income Cycle — Uninitialized]",
        account_display="[Account Name]",
        currency="[CURRENCY]",
        opening_balance=None,
        is_master=False,
    )


def _is_row_empty(ws, row_idx: int) -> bool:
    for col in range(2, 11):
        v = ws.cell(row=row_idx, column=col).value
        if v is not None and str(v).strip() != "":
            return False
    return True


def find_transaction_blocks(ws) -> List[Dict[str, Any]]:
    blocks: List[Dict[str, Any]] = []
    max_r = ws.max_row
    r = 7
    while r <= max_r:
        val = ws.cell(row=r, column=2).value
        if isinstance(val, str):
            m = TX_TITLE_RE.match(val.strip())
            if m:
                tx_id = m.group(1)
                title = m.group(2)
                bal_before_row = r + 1
                bal_after_row = r + 2
                end_r = r + 3
                while end_r <= max_r:
                    next_b = ws.cell(row=end_r + 1, column=2).value
                    if isinstance(next_b, str) and TX_TITLE_RE.match(next_b.strip()):
                        while end_r > r + 3 and _is_row_empty(ws, end_r):
                            end_r -= 1
                        break
                    if _is_row_empty(ws, end_r) and (end_r + 1 > max_r or _is_row_empty(ws, end_r + 1)):
                        end_r -= 1
                        break
                    end_r += 1
                while end_r > r + 3 and _is_row_empty(ws, end_r):
                    end_r -= 1

                obligations_rows: List[Tuple[str, int]] = []
                meta_row: Optional[int] = None
                for rr in range(r + 4, end_r + 1):
                    b_val = str(ws.cell(row=rr, column=2).value or "").strip()
                    if b_val.startswith("OB-"):
                        obligations_rows.append((b_val, rr))
                    elif b_val == "META":
                        meta_row = rr

                blocks.append(
                    {
                        "tx_id": tx_id,
                        "title": title,
                        "start_row": r,
                        "bal_before_row": bal_before_row,
                        "bal_after_row": bal_after_row,
                        "header_row": r + 3,
                        "meta_row": meta_row,
                        "end_row": end_r,
                        "obligation_rows": obligations_rows,
                    }
                )
                r = end_r + 1
                continue
        r += 1
    return blocks


def _build_carry_formula(
    wb: openpyxl.Workbook, carry_from_sheet: Optional[str], is_master: bool
) -> Optional[str]:
    if is_master or not carry_from_sheet or carry_from_sheet not in wb.sheetnames:
        return None
    prev_blocks = find_transaction_blocks(wb[carry_from_sheet])
    target_row = prev_blocks[-1]["bal_after_row"] if prev_blocks else 4
    return f"={quote_sheet_name(carry_from_sheet)}!H{target_row}"


def ensure_cycle_worksheet(
    wb: openpyxl.Workbook,
    year: int,
    cycle_title: str,
    account_display: str,
    currency: str,
    opening_balance: Optional[Decimal] = None,
    carry_from_sheet: Optional[str] = None,
    is_master: bool = False,
) -> Any:
    existing_sn = resolve_cycle_sheet_name(wb, cycle_title)
    accelerate_workbook_styles(wb)
    if existing_sn is not None:
        ws = wb[existing_sn]
        if not is_master and opening_balance is not None and ws["H4"].value is None:
            ws["H4"].value = decimal_to_excel_number(opening_balance, currency=currency)
            ws["H4"].number_format = currency_number_format(currency)
        return ws

    sheet_name = sanitize_sheet_title(cycle_title, existing_sheet_map=_workbook_sheet_heading_map(wb))

    if (
        len(wb.sheetnames) == 1
        and wb.sheetnames[0] in ("Uninitialized Cycle", "Income Cycle Template", "Sheet")
        and not find_transaction_blocks(wb.active)
    ):
        ws = wb.active
        ws.title = sheet_name
        for rng in list(ws.merged_cells.ranges):
            ws.unmerge_cells(str(rng))
        _setup_sheet_layout(
            ws=ws,
            year=year,
            cycle_title=cycle_title,
            account_display=account_display,
            currency=currency,
            opening_balance=opening_balance,
            is_master=is_master,
        )
        return ws

    resolved_carry = (
        carry_from_sheet
        if (carry_from_sheet and carry_from_sheet in wb.sheetnames)
        else (resolve_cycle_sheet_name(wb, carry_from_sheet) if carry_from_sheet else None)
    )
    carry_formula = _build_carry_formula(wb, resolved_carry, is_master)

    ws = wb.create_sheet(title=sheet_name)
    _setup_sheet_layout(
        ws=ws,
        year=year,
        cycle_title=cycle_title,
        account_display=account_display,
        currency=currency,
        opening_balance=None if carry_formula else opening_balance,
        opening_balance_formula=carry_formula,
        is_master=is_master,
    )
    return ws


def get_latest_account_balance(
    workbook_path: Path,
    cycle_title: Optional[str] = None,
    *,
    _pre_scanned_workbooks: Optional[Dict[str, Any]] = None,
    currency: Optional[str] = None,
) -> Tuple[Optional[Decimal], Optional[str], Optional[int]]:
    if not workbook_path.exists():
        return None, None, None
    if _pre_scanned_workbooks is not None:
        lb_map = _pre_scanned_workbooks.get("latest_balances") or {}
        cached = lb_map.get(workbook_path.resolve())
        if cached is not None:
            sheets = cached["sheets"]
            by_sheet = cached["by_sheet"]
            by_cycle = cached.get("by_cycle") or {}
            target_sheet = None
            if cycle_title:
                target_sheet = by_cycle.get(cycle_title.strip())
                if target_sheet is None:
                    s_name = sanitize_sheet_title(cycle_title)
                    if s_name in by_sheet:
                        target_sheet = s_name
            if target_sheet is None and sheets:
                target_sheet = sheets[-1]
            if target_sheet is not None and target_sheet in by_sheet:
                bal, row = by_sheet[target_sheet]
                return (quantize_money(bal, currency=currency) if (bal is not None and currency) else bal), target_sheet, row
    wb = load_fast_canonical_workbook(workbook_path, data_only=False)
    try:
        evaluator = WorkbookFormulaEvaluator(wb)

        target_sheet = None
        if cycle_title:
            target_sheet = resolve_cycle_sheet_name(wb, cycle_title)
        if target_sheet is None:
            target_sheet = wb.sheetnames[-1]

        ws = wb[target_sheet]
        sheet_ccy = currency or _extract_currency_from_num_format(ws["H4"].number_format)
        blocks = find_transaction_blocks(ws)
        if blocks:
            last_row = blocks[-1]["bal_after_row"]
            blk_ccy = currency or _extract_currency_from_num_format(ws.cell(blocks[-1]["start_row"], 7).number_format) or sheet_ccy
            val = evaluator.get_cell_value(target_sheet, f"H{last_row}")
            return (quantize_money(val, currency=blk_ccy) if val is not None else None), target_sheet, last_row

        h4 = evaluator.get_cell_value(target_sheet, "H4")
        return (quantize_money(h4, currency=sheet_ccy) if h4 is not None else None), target_sheet, 4
    finally:
        wb.close()


def verify_transaction_math(tx: TransactionRecord) -> ValidationReport:
    """Independent 8-quantity receipt, bank, and calculated verification (Audit #4).

    Maintains separate values for:
    - receipt_subtotal, receipt_tax_total, receipt_final_total (extracted/approved from receipt)
    - bank_deduction (extracted/approved from bank evidence)
    - calculated_subtotal, calculated_tax, calculated_final_total (summed from items)
    - verified_total / actual_account_deduction (drives Excel Balance After)
    """
    report = ValidationReport()
    if not tx.items:
        report.add_error("Transaction must contain at least one item record.")
        return report

    assign_item_ids(tx.transaction_id, tx.items)

    ccy = tx.currency
    p_ccy = tx.purchase_currency or ccy
    z_ccy = quantize_money(ZERO, currency=ccy)
    calc_final_sum = z_ccy
    calc_pretax_sum = z_ccy
    calc_tax_sum = z_ccy
    calc_orig_fx_sum = quantize_money(ZERO, currency=p_ccy)
    has_any_pretax = False
    has_any_tax = False
    has_all_orig_fx = True

    is_fx = bool(
        tx.purchase_currency
        and tx.purchase_currency.strip().upper() != tx.currency.strip().upper()
    )

    running = quantize_money(tx.balance_before, currency=ccy)

    for item in tx.items:
        raw_final = to_decimal(item.final_price)
        final_p = quantize_money(raw_final, currency=ccy)
        if raw_final != final_p:
            report.add_error(
                f"Item {item.item_id} ({item.description}) final_price {raw_final} exceeds "
                f"ISO-4217 minor-unit precision for {ccy} (expected multiple of {final_p - final_p + quantize_money(Decimal('0'), currency=ccy)})."
            )
        if final_p < ZERO:
            report.add_error(f"Item {item.item_id} ({item.description}) has negative final price: {final_p}")

        if item.original_amount is not None:
            calc_orig_fx_sum += quantize_money(item.original_amount, currency=item.original_currency or p_ccy)
        else:
            has_all_orig_fx = False

        if item.pre_tax_price is not None:
            has_any_pretax = True
            pre_p = quantize_money(item.pre_tax_price, currency=ccy)
            calc_pretax_sum += pre_p
            if item.tax_amount is not None:
                has_any_tax = True
                tax_p = quantize_money(item.tax_amount, currency=ccy)
                calc_tax_sum += tax_p
                expected_final = quantize_money(
                    pre_p + tax_p - quantize_money(item.discount_amount, currency=ccy) + quantize_money(item.service_charge_amount, currency=ccy),
                    currency=ccy,
                )
                if expected_final != final_p:
                    report.add_error(
                        f"Item {item.item_id} math mismatch: pre_tax({pre_p}) + tax({tax_p}) "
                        f"- discount({item.discount_amount}) + service({item.service_charge_amount}) "
                        f"= {expected_final}, expected final_price {final_p}."
                    )
            else:
                expected_final = quantize_money(
                    pre_p - quantize_money(item.discount_amount, currency=ccy) + quantize_money(item.service_charge_amount, currency=ccy),
                    currency=ccy,
                )
                if expected_final != final_p:
                    report.add_error(
                        f"Item {item.item_id} math mismatch (unknown tax): base({expected_final}) != final({final_p})."
                    )

        comp_sign = _item_cash_contribution_sign(item.component_type)
        if comp_sign == 1:
            calc_final_sum += final_p
            if tx.flow_direction == "outgoing":
                running = quantize_money(running - final_p, currency=ccy)
            elif tx.flow_direction == "incoming":
                running = quantize_money(running + final_p, currency=ccy)
        elif comp_sign == -1:
            calc_final_sum -= final_p
            if tx.flow_direction == "outgoing":
                running = quantize_money(running + final_p, currency=ccy)
            elif tx.flow_direction == "incoming":
                running = quantize_money(running - final_p, currency=ccy)
        item.running_balance = running

    calc_final_sum = quantize_money(calc_final_sum, currency=ccy)
    calc_pretax_sum = quantize_money(calc_pretax_sum, currency=ccy)
    calc_tax_sum = quantize_money(calc_tax_sum, currency=ccy)
    calc_orig_fx_sum = quantize_money(calc_orig_fx_sum, currency=p_ccy)

    verified_total = quantize_money(tx.verified_total, currency=ccy)
    if to_decimal(tx.verified_total) != verified_total:
        report.add_error(
            f"Verified total ({tx.verified_total}) exceeds ISO-4217 minor-unit precision for {ccy}."
        )
    expected_total = quantize_money(calc_final_sum + quantize_money(tx.receipt_rounding_adjustment, currency=ccy), currency=ccy)

    # 1. Calculated final total vs actual account-currency verified movement
    if expected_total != verified_total:
        report.add_error(
            f"Calculated final total ({expected_total}) != verified account movement ({verified_total})."
        )

    # 2. Independent receipt subtotal comparison (same currency)
    if tx.receipt_subtotal is not None and has_any_pretax and not is_fx:
        expected_sub = quantize_money(tx.receipt_subtotal, currency=ccy)
        if calc_pretax_sum != expected_sub:
            report.add_error(
                f"Calculated item subtotal ({calc_pretax_sum}) != independent receipt subtotal ({expected_sub})."
            )

    # 3. Independent receipt tax comparison (same currency)
    if tx.receipt_tax_total is not None and not is_fx:
        expected_tax = quantize_money(tx.receipt_tax_total, currency=ccy)
        if not has_any_tax and expected_tax != ZERO:
            report.add_error(
                f"Receipt states tax ({expected_tax}), but no item tax amounts are recorded (all unknown)."
            )
        elif has_any_tax and calc_tax_sum != expected_tax:
            report.add_error(
                f"Calculated item tax ({calc_tax_sum}) != independent receipt tax ({expected_tax})."
            )

    # 4. Independent receipt final total comparison
    if tx.receipt_final_total is not None:
        exp_rec_final = quantize_money(tx.receipt_final_total, currency=p_ccy)
        if is_fx:
            # Foreign-currency purchase: check merchant-currency items sum to receipt_final_total
            # WITHOUT incorrectly requiring merchant currency == account currency!
            if has_all_orig_fx and calc_orig_fx_sum != exp_rec_final:
                report.add_error(
                    f"Foreign-currency item sum ({calc_orig_fx_sum} {tx.purchase_currency}) != "
                    f"independent receipt final total ({exp_rec_final} {tx.purchase_currency})."
                )
            if tx.purchase_amount is not None and quantize_money(tx.purchase_amount, currency=p_ccy) != exp_rec_final:
                report.add_error(
                    f"Foreign purchase_amount ({tx.purchase_amount}) != receipt_final_total ({exp_rec_final})."
                )
        else:
            tip_add = quantize_money(tx.tip_amount, currency=ccy) if tx.tip_amount is not None and tx.tip_amount > ZERO else z_ccy
            exp_rec_with_tip = quantize_money(exp_rec_final + tip_add, currency=ccy)
            if expected_total != exp_rec_with_tip:
                report.add_error(
                    f"Calculated final total ({expected_total} {tx.currency}) != "
                    f"independent receipt final total ({exp_rec_final} {tx.currency})"
                    + (f" + confirmed tip ({tip_add} {tx.currency})" if tip_add > ZERO else "")
                    + "."
                )

    # 5. Independent bank deduction comparison
    if tx.flow_direction != "non_monetary" and tx.bank_deduction is not None:
        bank_dec = quantize_money(tx.bank_deduction, currency=ccy)
        if bank_dec != verified_total:
            report.add_error(
                f"Independent bank deduction ({bank_dec} {tx.currency}) != "
                f"verified account movement ({verified_total} {tx.currency})."
            )
        if not is_fx and tx.receipt_final_total is not None:
            tip_add = quantize_money(tx.tip_amount, currency=ccy) if tx.tip_amount is not None and tx.tip_amount > ZERO else z_ccy
            exp_bank_from_rec = quantize_money(quantize_money(tx.receipt_final_total, currency=ccy) + tip_add, currency=ccy)
            if bank_dec != exp_bank_from_rec:
                report.add_error(
                    f"Independent bank deduction ({bank_dec} {tx.currency}) != "
                    f"independent receipt final total ({quantize_money(tx.receipt_final_total, currency=ccy)} {tx.currency})"
                    + (f" + confirmed tip ({tip_add} {tx.currency})" if tip_add > ZERO else "")
                    + "."
                )

    # 5b. Multi-purchase combined refund allocations reconciliation (Scenario 030)
    if tx.refund_allocations:
        alloc_sum = z_ccy
        for a_idx, alloc in enumerate(tx.refund_allocations, start=1):
            a_tid = str((alloc or {}).get("tx_id") or "").strip()
            a_amt = quantize_money((alloc or {}).get("amount") or ZERO, currency=ccy)
            if not a_tid:
                report.add_error(f"Refund allocation #{a_idx} is missing target tx_id.")
            if a_amt <= ZERO:
                report.add_error(f"Refund allocation #{a_idx} ({a_tid}) amount must be positive, got {a_amt}.")
            alloc_sum = quantize_money(alloc_sum + a_amt, currency=ccy)
        if alloc_sum != verified_total:
            report.add_error(
                f"Sum of refund_allocations ({alloc_sum} {tx.currency}) != "
                f"verified refund total ({verified_total} {tx.currency})."
            )

    # 6. Running balance vs Balance After Transaction
    if tx.flow_direction == "outgoing":
        expected_after = quantize_money(tx.balance_before - verified_total, currency=ccy)
    elif tx.flow_direction == "incoming":
        expected_after = quantize_money(tx.balance_before + verified_total, currency=ccy)
    else:
        expected_after = quantize_money(tx.balance_before, currency=ccy)

    if quantize_money(tx.balance_after, currency=ccy) != expected_after:
        report.add_error(
            f"Balance After ({tx.balance_after}) != expected Balance After ({expected_after})."
        )
    if tx.flow_direction != "non_monetary" and tx.receipt_rounding_adjustment == ZERO:
        if running != expected_after:
            report.add_error(
                f"Final item running balance ({running}) != Balance After Transaction ({expected_after})."
            )

    report.checks = {
        "calculated_subtotal": str(calc_pretax_sum) if has_any_pretax else None,
        "calculated_tax": str(calc_tax_sum) if has_any_tax else None,
        "calculated_final_total": str(expected_total),
        "receipt_subtotal": str(quantize_money(tx.receipt_subtotal, currency=p_ccy)) if tx.receipt_subtotal is not None else None,
        "receipt_tax_total": str(quantize_money(tx.receipt_tax_total, currency=p_ccy)) if tx.receipt_tax_total is not None else None,
        "receipt_final_total": str(quantize_money(tx.receipt_final_total, currency=p_ccy)) if tx.receipt_final_total is not None else None,
        "bank_deduction": str(quantize_money(tx.bank_deduction, currency=ccy)) if tx.bank_deduction is not None else None,
        "actual_account_deduction": str(verified_total),
        "is_foreign_currency": is_fx,
        "balance_before": str(quantize_money(tx.balance_before, currency=ccy)),
        "balance_after": str(expected_after),
        "final_item_running_balance": str(running),
    }
    return report


def _price_header_label(tx: TransactionRecord) -> str:
    rates = {
        item.tax_rate_percent
        for item in tx.items
        if item.tax_rate_percent is not None and item.tax_rate_percent > ZERO
    }
    modes = {item.tax_mode for item in tx.items if item.tax_amount is not None}
    if len(rates) == 1:
        rate = next(iter(rates))
        rate_txt = f"{rate.normalize()}%"
        if modes == {"inclusive"}:
            return f"Price (Tax {rate_txt} incl.)"
        return f"Price (Tax {rate_txt})"
    return "Price"


def _item_secondary_note(tx: TransactionRecord, item: TransactionItem) -> Optional[str]:
    parts: List[str] = []
    if item.note:
        parts.append(item.note)
    if item.original_currency and item.original_amount is not None:
        rate_str = f" @ {tx.exchange_rate}" if tx.exchange_rate else ""
        parts.append(f"Orig: {quantize_money(item.original_amount):.2f} {item.original_currency}{rate_str}")
    if item.discount_amount > ZERO:
        parts.append(f"Discount: -{quantize_money(item.discount_amount):.2f} {tx.currency}")
    if item.service_charge_amount > ZERO:
        parts.append(f"Service: +{quantize_money(item.service_charge_amount):.2f} {tx.currency}")
    if item.tax_mode == "inclusive" and item.tax_rate_percent:
        parts.append(f"Tax {item.tax_rate_percent.normalize()}% incl.")
    elif item.tax_mode == "exempt":
        parts.append("Tax-exempt")
    elif item.tax_mode == "unknown":
        parts.append("Tax unknown")
    elif item.tax_rate_percent and item.tax_rate_percent > ZERO:
        parts.append(f"Tax {item.tax_rate_percent.normalize()}%")
    if item.product_key:
        parts.append(f"prod={item.product_key}")
    if item.brand:
        parts.append(f"brand={item.brand}")
    if item.unit_quantity is not None and item.unit_of_measure:
        q_str = format(item.unit_quantity.normalize(), "f")
        parts.append(f"qty={q_str} {item.unit_of_measure}")
    elif item.size:
        parts.append(f"size={item.size}")
    if item.barcode:
        parts.append(f"barcode={item.barcode}")
    if item.comparison_tier and item.comparison_tier != "exact":
        parts.append(f"tier={item.comparison_tier}")
    if item.component_type:
        parts.append(f"comp={item.component_type}")
    return " | ".join(parts) if parts else None


def _write_tx_heading_rows(
    ws,
    start_row: int,
    tx: TransactionRecord,
    prev_bal_ref: str,
    balance_before_formula_override: Optional[str],
    is_master: bool,
    prev_balance_override: Optional[Decimal],
    theme: Dict[str, str],
    curr_fmt: str,
    styles: Dict[str, Any],
) -> Tuple[int, int, int, int]:
    """Write the 3 heading rows (title, balance before, balance after) + column header row."""
    r_title, r_before, r_after, r_hdr = start_row, start_row + 1, start_row + 2, start_row + 3

    ws.merge_cells(start_row=r_title, start_column=2, end_row=r_title, end_column=6)
    t_cell = set_text_cell(ws, r_title, 2, f"TRANSACTION {tx.transaction_id} — {tx.title.upper()}")
    t_cell.font = styles["title_font"]
    t_cell.alignment = _AL_LEFT

    amt_cell = ws.cell(r_title, 7, decimal_to_excel_number(tx.verified_total, currency=tx.currency))
    amt_cell.number_format = curr_fmt
    amt_cell.font = styles["title_font"]
    amt_cell.alignment = _AL_RIGHT

    ws.merge_cells(start_row=r_title, start_column=8, end_row=r_title, end_column=10)
    meta_parts: List[str] = []
    if tx.is_canonical is False:
        meta_parts.append("HISTORICAL (NON-CANONICAL)")
    if tx.purchase_currency and tx.purchase_currency.upper() != tx.currency.upper() and tx.purchase_amount is not None:
        rate_txt = f" @ {tx.exchange_rate}" if tx.exchange_rate else ""
        meta_parts.append(
            f"FX: {money_str(tx.purchase_amount, currency=tx.purchase_currency)} {tx.purchase_currency.upper()}{rate_txt}"
        )
    if tx.table_theme == "transfer" and tx.counterparty_account_display:
        arrow = "→" if tx.flow_direction == "outgoing" else "←"
        meta_parts.append(f"Transfer {arrow} {tx.counterparty_account_display}")
    elif tx.flow_direction == "non_monetary":
        meta_parts.append("Non-Monetary (No Account Balance Change)")
    if tx.merchant:
        meta_parts.append(f"Merchant: {tx.merchant}")
    meta_cell = set_text_cell(ws, r_title, 8, " | ".join(meta_parts))
    meta_cell.font = styles["title_meta_font"]
    meta_cell.alignment = _AL_RIGHT

    for c in range(2, 11):
        cell = ws.cell(r_title, c)
        cell.fill = styles["title_fill"]
        cell.border = styles["top_border"]
    ws.row_dimensions[r_title].height = 23

    ws.merge_cells(start_row=r_before, start_column=2, end_row=r_before, end_column=7)
    b_lbl = ws.cell(r_before, 2, "Balance Before Transaction")
    b_lbl.font = _F_10_BOLD_DARK
    b_lbl.alignment = _AL_LEFT

    b_cell = ws.cell(r_before, 8)
    if balance_before_formula_override:
        b_cell.value = balance_before_formula_override
    elif is_master:
        bal_val = prev_balance_override if prev_balance_override is not None else tx.balance_before
        b_cell.value = decimal_to_excel_number(bal_val, currency=tx.currency)
    else:
        b_cell.value = prev_bal_ref
    b_cell.number_format = curr_fmt
    b_cell.font = _F_10_BOLD_DARK
    b_cell.alignment = _AL_RIGHT

    ws.merge_cells(start_row=r_before, start_column=9, end_row=r_before, end_column=10)
    b_acc = set_text_cell(ws, r_before, 9, tx.account_display_name)
    b_acc.font = _F_9_MUTED
    b_acc.alignment = _AL_RIGHT

    for c in range(2, 11):
        cell = ws.cell(r_before, c)
        cell.fill = styles["heading_fill"]
        cell.border = styles["cell_border"]
    ws.row_dimensions[r_before].height = 20

    ws.merge_cells(start_row=r_after, start_column=2, end_row=r_after, end_column=7)
    a_lbl = ws.cell(r_after, 2, "Balance After Transaction")
    a_lbl.font = _F_10_BOLD_DARK
    a_lbl.alignment = _AL_LEFT

    a_cell = ws.cell(r_after, 8)
    if tx.flow_direction == "outgoing":
        a_cell.value = f"=H{r_before}-G{r_title}"
    elif tx.flow_direction == "incoming":
        a_cell.value = f"=H{r_before}+G{r_title}"
    else:
        a_cell.value = f"=H{r_before}"
    a_cell.number_format = curr_fmt
    a_cell.font = _F_10_BOLD_DARK
    a_cell.alignment = _AL_RIGHT

    ws.merge_cells(start_row=r_after, start_column=9, end_row=r_after, end_column=10)
    ref_note = (
        f"Ref: {tx.bank_reference}"
        if tx.bank_reference
        else (f"Receipt: {tx.receipt_number}" if tx.receipt_number else "")
    )
    a_ref = set_text_cell(ws, r_after, 9, ref_note)
    a_ref.font = _F_9_MUTED
    a_ref.alignment = _AL_RIGHT

    for c in range(2, 11):
        cell = ws.cell(r_after, c)
        cell.fill = styles["heading_fill"]
        cell.border = styles["cell_border"]
    ws.row_dimensions[r_after].height = 20

    headers = list(COLUMN_HEADERS)
    headers[5] = _price_header_label(tx)
    for idx, text in enumerate(headers):
        col = 2 + idx
        c = ws.cell(r_hdr, col, text)
        c.font = styles["title_bold10_font"]
        c.fill = styles["col_hdr_fill"]
        c.alignment = _AL_CENTER_WRAP
        c.border = styles["cell_border"]
    ws.row_dimensions[r_hdr].height = 22
    return r_title, r_before, r_after, r_hdr


def _write_tx_item_rows(
    ws,
    curr_row: int,
    r_before: int,
    tx: TransactionRecord,
    proof_hyperlink: Optional[str],
    curr_fmt: str,
    styles: Dict[str, Any],
) -> Tuple[int, List[int], List[int], List[int]]:
    """Write every 3-row item block and return `(next_row, first_rows, pretax_rows, tax_rows)`."""
    item_first_rows: List[int] = []
    item_pretax_rows: List[int] = []
    item_tax_rows: List[int] = []
    proof_text = tx.proof_display_text

    transfer_amt_fill = None
    if tx.table_theme == "transfer":
        if tx.flow_direction == "incoming":
            transfer_amt_fill = _FILL_TRANSFER_IN
        elif tx.flow_direction == "outgoing":
            transfer_amt_fill = _FILL_TRANSFER_OUT

    item_row_borders = (styles["item_r1_border"], styles["item_r2_border"], styles["item_r3_border"])
    body_fill = styles["body_fill"]

    for item_idx, item in enumerate(tx.items):
        r1, r2, r3 = curr_row, curr_row + 1, curr_row + 2
        item_first_rows.append(r1)
        item_pretax_rows.append(r2)
        item_tax_rows.append(r3)

        c_id = ws.cell(r1, 2, item.item_id)
        c_id.alignment, c_id.font = _AL_CENTER, _F_10_DARK

        d_cell = ws.cell(r1, 3, tx.local_date)
        d_cell.number_format, d_cell.alignment, d_cell.font = DATE_FMT, _AL_CENTER, _F_10_DARK

        c_acc = set_text_cell(ws, r1, 4, tx.account_display_name)
        c_acc.alignment, c_acc.font = _AL_LEFT, _F_10_DARK

        c_cat = set_text_cell(ws, r1, 5, item.category)
        c_cat.alignment, c_cat.font = _AL_LEFT, _F_10_DARK

        c_desc = set_text_cell(ws, r1, 6, item.description)
        c_desc.alignment, c_desc.font = _AL_LEFT_WRAP, _F_10_DARK

        p_final, p_pre, p_tax = ws.cell(r1, 7), ws.cell(r2, 7), ws.cell(r3, 7)
        if item.pre_tax_price is not None:
            p_pre.value = decimal_to_excel_number(item.pre_tax_price, currency=tx.currency)
            p_pre.number_format = curr_fmt
            if item.tax_amount is not None:
                p_tax.value = decimal_to_excel_number(item.tax_amount, currency=tx.currency)
                p_tax.number_format = curr_fmt
                expr = f"=G{r2}+G{r3}"
            else:
                p_tax.value = None
                expr = f"=G{r2}"
            if item.discount_amount > ZERO:
                expr += f"-{money_str(item.discount_amount, currency=tx.currency)}"
            if item.service_charge_amount > ZERO:
                expr += f"+{money_str(item.service_charge_amount, currency=tx.currency)}"
            p_final.value = expr
        else:
            p_final.value = decimal_to_excel_number(item.final_price, currency=tx.currency)

        p_final.number_format, p_final.font, p_final.alignment = curr_fmt, _F_10_DARK, _AL_RIGHT
        p_pre.font, p_pre.alignment = _F_9_MUTED, _AL_RIGHT
        p_tax.font, p_tax.alignment = _F_9_MUTED, _AL_RIGHT

        bal_c = ws.cell(r1, 8)
        prev_h = f"H{r_before}" if item_idx == 0 else f"H{item_first_rows[item_idx - 1]}"
        comp_sign = _item_cash_contribution_sign(item.component_type)
        if comp_sign == 0:
            bal_c.value = f"={prev_h}"
        elif comp_sign == -1:
            if tx.flow_direction == "outgoing":
                bal_c.value = f"={prev_h}+G{r1}"
            elif tx.flow_direction == "incoming":
                bal_c.value = f"={prev_h}-G{r1}"
            else:
                bal_c.value = f"={prev_h}"
        elif tx.flow_direction == "outgoing":
            bal_c.value = f"={prev_h}-G{r1}"
        elif tx.flow_direction == "incoming":
            bal_c.value = f"={prev_h}+G{r1}"
        else:
            bal_c.value = f"={prev_h}"
        bal_c.number_format, bal_c.font, bal_c.alignment = curr_fmt, _F_10_DARK, _AL_RIGHT

        c_gps = set_text_cell(ws, r1, 9, tx.gps_coordinates or "")
        c_gps.alignment, c_gps.font = _AL_LEFT, _F_9_SLATE
        c_loc = set_text_cell(ws, r2, 9, tx.location_name or "")
        c_loc.alignment, c_loc.font = _AL_LEFT, _F_9_MUTED

        proof_c = set_text_cell(ws, r1, 10, proof_text)
        proof_c.alignment = _AL_LEFT_WRAP
        if proof_hyperlink and proof_text:
            proof_c.hyperlink = proof_hyperlink
            proof_c.font = _F_9_LINK
        else:
            proof_c.font = _F_9_MUTED

        t_c = ws.cell(r2, 3)
        if tx.time_precision == "exact" and tx.local_time is not None:
            t_c.value = tx.local_time
            t_c.number_format, t_c.alignment, t_c.font = TIME_FMT, _AL_CENTER, _F_9_SLATE
        elif tx.time_precision == "time_range":
            set_text_cell(ws, r2, 3, tx.observed_time_human())
            t_c.alignment, t_c.font = _AL_CENTER, _F_9_SLATE
        else:
            t_c.value = None
            t_c.alignment, t_c.font = _AL_CENTER, _F_9_SLATE

        c_sub = set_text_cell(ws, r2, 5, item.subcategory)
        c_sub.alignment, c_sub.font = _AL_LEFT, _F_9_MUTED

        sec_note = _item_secondary_note(tx, item)
        if sec_note:
            c_note = set_text_cell(ws, r2, 6, sec_note)
            c_note.font, c_note.alignment = _F_8_ITALIC_MUTED, _AL_LEFT

        country_c = set_text_cell(ws, r3, 3, tx.country)
        country_c.font, country_c.alignment = _F_10_BOLD_COUNTRY, _AL_CENTER

        for idx_r, rr in enumerate((r1, r2, r3)):
            ws.row_dimensions[rr].height = 19 if idx_r == 0 else 17
            row_bdr = item_row_borders[idx_r]
            for cc in range(2, 11):
                cell = ws.cell(rr, cc)
                cell.fill = body_fill
                cell.border = row_bdr
            if transfer_amt_fill and idx_r == 0:
                ws.cell(rr, 7).fill = transfer_amt_fill

        curr_row += 3
    return curr_row, item_first_rows, item_pretax_rows, item_tax_rows


def _write_tx_total_rows(
    ws,
    tr1: int,
    r_after: int,
    tx: TransactionRecord,
    item_first_rows: List[int],
    item_pretax_rows: List[int],
    item_tax_rows: List[int],
    proof_hyperlink: Optional[str],
    theme: Dict[str, str],
    curr_fmt: str,
    styles: Dict[str, Any],
) -> int:
    """Write the bold 3-row transaction total block and return the third total row index."""
    tr2, tr3 = tr1 + 1, tr1 + 2
    proof_text = tx.proof_display_text
    t_bold10 = styles["title_bold10_font"]

    c_tid = ws.cell(tr1, 2, tx.transaction_id)
    c_tid.alignment, c_tid.font = _AL_CENTER, t_bold10

    td = ws.cell(tr1, 3, tx.local_date)
    td.number_format, td.font, td.alignment = DATE_FMT, _F_10_BOLD_DARK, _AL_CENTER

    tt = ws.cell(tr2, 3)
    if tx.time_precision == "exact" and tx.local_time is not None:
        tt.value = tx.local_time
        tt.number_format, tt.font, tt.alignment = TIME_FMT, _F_9_BOLD_SLATE, _AL_CENTER
    elif tx.time_precision == "time_range":
        set_text_cell(ws, tr2, 3, tx.observed_time_human())
        tt.font, tt.alignment = _F_9_BOLD_SLATE, _AL_CENTER
    else:
        tt.value = None
        tt.font, tt.alignment = _F_9_BOLD_SLATE, _AL_CENTER

    tc = set_text_cell(ws, tr3, 3, tx.country)
    tc.font, tc.alignment = _F_10_BOLD_COUNTRY, _AL_CENTER

    c_tacc = set_text_cell(ws, tr1, 4, tx.account_display_name)
    c_tacc.font, c_tacc.alignment = _F_10_BOLD_DARK, _AL_LEFT

    set_text_cell(ws, tr1, 5, tx.primary_category).font = _F_10_BOLD_DARK
    set_text_cell(ws, tr2, 5, tx.primary_subcategory).font = _F_9_BOLD_MUTED

    c_sum = set_text_cell(ws, tr1, 6, tx.summary_description)
    c_sum.font, c_sum.alignment = t_bold10, _AL_LEFT_WRAP
    if tx.receipt_rounding_adjustment != ZERO:
        rnd_q = quantize_money(tx.receipt_rounding_adjustment, currency=tx.currency)
        sign_r = "+" if rnd_q > ZERO else ""
        ws.cell(
            tr2, 6, f"Receipt rounding adjustment: {sign_r}{money_str(rnd_q, currency=tx.currency)} {tx.currency}"
        ).font = _F_8_ITALIC_MUTED

    pos_refs = [f"G{r}" for r, it in zip(item_first_rows, tx.items) if _item_cash_contribution_sign(it.component_type) == 1]
    ded_refs = [f"G{r}" for r, it in zip(item_first_rows, tx.items) if _item_cash_contribution_sign(it.component_type) == -1]
    pre_refs = ",".join(f"G{r}" for r in item_pretax_rows)
    tax_refs = ",".join(f"G{r}" for r in item_tax_rows)

    if not ded_refs and len(pos_refs) == len(item_first_rows):
        tot_final_formula = f"=SUM({','.join(pos_refs)})"
    else:
        pos_part = f"SUM({','.join(pos_refs)})" if pos_refs else "0"
        ded_part = f"-SUM({','.join(ded_refs)})" if ded_refs else ""
        tot_final_formula = f"={pos_part}{ded_part}"
    if tx.receipt_rounding_adjustment != ZERO:
        sign = "+" if tx.receipt_rounding_adjustment > ZERO else ""
        tot_final_formula += f"{sign}{money_str(tx.receipt_rounding_adjustment, currency=tx.currency)}"

    tf = ws.cell(tr1, 7, tot_final_formula)
    tf.number_format, tf.font, tf.alignment = curr_fmt, t_bold10, _AL_RIGHT

    tp = ws.cell(tr2, 7, f"=SUM({pre_refs})")
    tp.number_format, tp.font, tp.alignment = curr_fmt, _F_9_BOLD_SLATE, _AL_RIGHT

    txc = ws.cell(tr3, 7, f"=SUM({tax_refs})")
    txc.number_format, txc.font, txc.alignment = curr_fmt, _F_9_BOLD_SLATE, _AL_RIGHT

    tb = ws.cell(tr1, 8)
    tb.value = f"=H{item_first_rows[-1]}" if tx.receipt_rounding_adjustment == ZERO else f"=H{r_after}"
    tb.number_format, tb.font, tb.alignment = curr_fmt, t_bold10, _AL_RIGHT

    set_text_cell(ws, tr1, 9, tx.gps_coordinates or "").font = _F_9_SLATE
    set_text_cell(ws, tr2, 9, tx.location_name or "").font = _F_9_MUTED

    tp_cell = set_text_cell(ws, tr1, 10, proof_text)
    tp_cell.alignment = _AL_LEFT_WRAP
    if proof_hyperlink and proof_text:
        tp_cell.hyperlink = proof_hyperlink
        tp_cell.font = _F_9_BOLD_LINK
    else:
        tp_cell.font = _F_9_BOLD_MUTED

    total_fill = styles["total_fill"]
    total_borders = (styles["total_top_border"], styles["total_mid_border"], styles["total_bot_border"])
    for idx_r, rr in enumerate((tr1, tr2, tr3)):
        ws.row_dimensions[rr].height = 20 if idx_r == 0 else 18
        row_bdr = total_borders[idx_r]
        for cc in range(2, 11):
            c = ws.cell(rr, cc)
            c.fill = total_fill
            c.border = row_bdr
    return tr3


def _write_tx_meta_row(ws, mr: int, tx: TransactionRecord, curr_fmt: str, meta_border: Border) -> None:
    """Write compact structured supplementary META row making Excel 100% self-sufficient."""
    ws.cell(mr, 2, "META").alignment = _AL_CENTER
    ws.cell(mr, 3, f"type:{tx.transaction_type}").alignment = _AL_CENTER
    ws.cell(mr, 4, f"flow:{tx.flow_direction}").alignment = _AL_CENTER
    rel_str = ",".join(tx.related_transaction_ids) if tx.related_transaction_ids else ""
    canon_flag = False if tx.is_canonical is False else True
    ws.cell(mr, 5, f"related:{rel_str}" if rel_str else f"canonical:{'yes' if canon_flag else 'no'}")

    f_meta_parts: List[str] = []
    if tx.merchant:
        f_meta_parts.append(f"merchant={tx.merchant}")
    if tx.receipt_number:
        f_meta_parts.append(f"receipt_no={tx.receipt_number}")
    if tx.bank_reference:
        f_meta_parts.append(f"bank_ref={tx.bank_reference}")
    p_ccy = tx.purchase_currency or tx.currency
    if tx.purchase_currency and tx.purchase_amount is not None:
        rate_s = f"@{tx.exchange_rate}" if tx.exchange_rate else ""
        f_meta_parts.append(f"fx={money_str(tx.purchase_amount, currency=tx.purchase_currency)} {tx.purchase_currency}{rate_s}")
    set_text_cell(ws, mr, 6, " | ".join(f_meta_parts))

    if tx.receipt_final_total is not None:
        rg = ws.cell(mr, 7, decimal_to_excel_number(tx.receipt_final_total, currency=p_ccy))
        rg.number_format = currency_number_format(p_ccy)
        rg.alignment = _AL_RIGHT
    if tx.bank_deduction is not None:
        rh = ws.cell(mr, 8, decimal_to_excel_number(tx.bank_deduction, currency=tx.currency))
        rh.number_format = curr_fmt
        rh.alignment = _AL_RIGHT

    i_parts: List[str] = []
    if tx.receipt_subtotal is not None:
        i_parts.append(f"sub={money_str(tx.receipt_subtotal, currency=p_ccy)}")
    if tx.receipt_tax_total is not None:
        i_parts.append(f"tax={money_str(tx.receipt_tax_total, currency=p_ccy)}")
    if tx.receipt_rounding_adjustment != ZERO:
        i_parts.append(f"rnd={money_str(tx.receipt_rounding_adjustment, currency=tx.currency)}")
    set_text_cell(ws, mr, 9, " | ".join(i_parts))

    j_parts: List[str] = []
    if tx.counterparty_account_id or tx.counterparty_amount is not None:
        cp_ccy = tx.counterparty_currency or tx.currency
        cp_amt_s = money_str(tx.counterparty_amount, currency=cp_ccy) if tx.counterparty_amount is not None else ""
        j_parts.append(f"cp={tx.counterparty_account_id or ''}|{tx.counterparty_account_display or ''}|{cp_amt_s}|{tx.counterparty_currency or ''}")
    if tx.exchange_rate is not None and not (tx.purchase_currency and tx.purchase_amount is not None):
        j_parts.append(f"rate={tx.exchange_rate}")
    if tx.event_leg_count is not None:
        ev_accs_s = ",".join(sorted(str(a).strip() for a in (tx.event_account_ids or []) if str(a).strip()))
        j_parts.append(f"mleg={tx.event_leg_count}|{tx.event_leg_role or ''}|{ev_accs_s}")
    if tx.bank_recipient_name:
        j_parts.append(f"rcpt={tx.bank_recipient_name}")
    if tx.attribution_confirmed:
        j_parts.append("attr=confirmed")
    if tx.time_precision == "date_only":
        j_parts.append("tp=date_only")
    elif (
        tx.time_precision == "time_range"
        and tx.local_time_range_start is not None
        and tx.local_time_range_end is not None
    ):
        j_parts.append(
            f"tp=time_range|{tx.local_time_range_start.strftime('%H:%M:%S')}|"
            f"{tx.local_time_range_end.strftime('%H:%M:%S')}"
        )
    if tx.local_timezone:
        j_parts.append(f"tz={tx.local_timezone}")
    if tx.utc_offset:
        j_parts.append(f"utc={tx.utc_offset}")
    if tx.bank_timestamp:
        j_parts.append(f"bank_ts={tx.bank_timestamp}")
    if tx.bank_timezone:
        j_parts.append(f"bank_tz={tx.bank_timezone}")
    if tx.posting_date is not None:
        j_parts.append(f"post_dt={tx.posting_date.isoformat()}")
    if tx.tip_amount is not None and tx.tip_amount > ZERO:
        j_parts.append(f"tip={money_str(tx.tip_amount, currency=tx.currency)}")
    if tx.pending_hold_id:
        j_parts.append(f"hold={tx.pending_hold_id}")
    if tx.pending_hold_id or any("hold_id=" in str(item.note or "") for item in tx.items):
        j_parts.append(f"hold_final={1 if tx.pending_hold_final_capture else 0}")
    if tx.late_capture_flag:
        j_parts.append("late_cap=1")
    if tx.quoted_exchange_rate is not None:
        j_parts.append(f"qfx={tx.quoted_exchange_rate}")
    if tx.fee_breakdown_status:
        j_parts.append(f"fee_brk={tx.fee_breakdown_status}")
    if tx.fx_difference_amount is not None:
        fx_c = (tx.fx_difference_currency or tx.currency).upper()
        j_parts.append(f"fxdiff={money_str(tx.fx_difference_amount, currency=fx_c)} {fx_c}")
    if tx.excess_refund_classification:
        j_parts.append(f"exref_cls={tx.excess_refund_classification}")
    if tx.refund_allocations:
        alloc_toks = ",".join(
            f"{normalize_tx_id(str(a['tx_id']))}:{money_str(a['amount'], currency=tx.currency)}"
            for a in tx.refund_allocations
            if a.get("tx_id") is not None
        )
        if alloc_toks:
            j_parts.append(f"ref_alloc={alloc_toks}")
    if tx.instruction_reference:
        j_parts.append(f"instr={tx.instruction_reference}")
    if tx.cross_date_sweep:
        j_parts.append("xsweep=1")
    if tx.dst_ambiguity_status:
        j_parts.append(f"dst={tx.dst_ambiguity_status}")
    if tx.html_proof_sha256:
        j_parts.append(f"proof_sha={tx.html_proof_sha256}")
    if rel_str and tx.is_canonical is False:
        j_parts.append("canonical=no")
    if tx.owner_approval and tx.owner_approval.get("commit_approval_id"):
        j_parts.append(f"appr={tx.owner_approval['commit_approval_id']}")
    structured_meta: Dict[str, Any] = {}
    if tx.cancellation_policy:
        structured_meta["cancellation_policy"] = tx.cancellation_policy
    if tx.shared_split_details:
        structured_meta["shared_split_details"] = tx.shared_split_details
    if structured_meta:
        structured_json = json.dumps(
            structured_meta,
            ensure_ascii=False,
            sort_keys=True,
            separators=(",", ":"),
            default=str,
        ).encode("utf-8")
        structured_token = base64.urlsafe_b64encode(structured_json).decode("ascii").rstrip("=")
        if len(structured_token) > 30_000:
            raise ValueError(
                f"Transaction {tx.transaction_id} owner policy/shared split details exceed the canonical Excel META limit."
            )
        j_parts.append(f"life_meta={structured_token}")
    set_text_cell(ws, mr, 10, " ; ".join(j_parts))

    for cc in range(2, 11):
        cell = ws.cell(mr, cc)
        cell.fill = _FILL_META
        cell.font = _F_META
        cell.border = meta_border
        if cc in (3, 4):
            cell.alignment = _AL_META_CENTER
        elif cc in (5, 6, 9, 10):
            cell.alignment = _AL_META_LEFT
    ws.row_dimensions[mr].height = 16


def append_transaction_to_sheet(
    ws,
    tx: TransactionRecord,
    proof_hyperlink: Optional[str] = None,
    balance_before_formula_override: Optional[str] = None,
    is_master: bool = False,
    prev_balance_override: Optional[Decimal] = None,
    *,
    _prev_block: Optional[Dict[str, Any]] = None,
    _skip_block_scan: bool = False,
) -> Dict[str, Any]:
    assign_item_ids(tx.transaction_id, tx.items)
    if _skip_block_scan:
        if _prev_block is not None:
            start_row = _prev_block["end_row"] + 3
            prev_bal_ref = f"=H{_prev_block['bal_after_row']}"
        else:
            start_row = 7
            prev_bal_ref = "=H4"
    else:
        existing_blocks = find_transaction_blocks(ws)
        for blk in existing_blocks:
            if blk["tx_id"] == tx.transaction_id and not is_master:
                raise ValueError(
                    f"Duplicate transaction ID '{tx.transaction_id}' already exists on sheet '{ws.title}'."
                )
        if existing_blocks:
            start_row = existing_blocks[-1]["end_row"] + 3
            prev_bal_ref = f"=H{existing_blocks[-1]['bal_after_row']}"
        else:
            start_row = 7
            prev_bal_ref = "=H4"

    estimated_end_row = (
        start_row
        + 8
        + len(tx.items) * 3
        + sum(1 + len(ob.settlements) + len(ob.adjustments) for ob in tx.obligations)
        + 2
    )
    if estimated_end_row > _EXCEL_MAX_SHEET_ROWS:
        raise OverflowError(
            f"Worksheet '{ws.title}' would reach row {estimated_end_row}, exceeding Excel's "
            f"{_EXCEL_MAX_SHEET_ROWS:,}-row worksheet limit. Start a new income-cycle worksheet."
        )

    theme = TABLE_THEMES.get(tx.table_theme, TABLE_THEMES["outgoing"])
    curr_fmt = currency_number_format(tx.currency)
    styles = _get_theme_styles(tx.table_theme)
    cell_border = styles["cell_border"]

    r_title, r_before, r_after, r_hdr = _write_tx_heading_rows(
        ws, start_row, tx, prev_bal_ref, balance_before_formula_override,
        is_master, prev_balance_override, theme, curr_fmt, styles,
    )
    tr1, item_first_rows, item_pretax_rows, item_tax_rows = _write_tx_item_rows(
        ws, r_hdr + 1, r_before, tx, proof_hyperlink, curr_fmt, styles
    )
    tr3 = _write_tx_total_rows(
        ws, tr1, r_after, tx, item_first_rows, item_pretax_rows, item_tax_rows,
        proof_hyperlink, theme, curr_fmt, styles,
    )
    mr = tr3 + 1
    _write_tx_meta_row(ws, mr, tx, curr_fmt, cell_border)

    end_row = mr
    obligation_row_map: Dict[str, int] = {}
    if tx.obligations:
        ob_cursor = mr + 1
        for ob in tx.obligations:
            ob.refresh_status()
            obligation_row_map[ob.obligation_id] = ob_cursor
            ob_cursor = _write_obligation_block(ws, ob_cursor, ob)
            end_row = ob_cursor - 1

    ws.row_dimensions[end_row + 1].height = 12
    ws.row_dimensions[end_row + 2].height = 12

    return {
        "tx_id": tx.transaction_id,
        "start_row": r_title,
        "bal_before_row": r_before,
        "bal_after_row": r_after,
        "header_row": r_hdr,
        "item_first_rows": item_first_rows,
        "total_row": tr1,
        "meta_row": mr,
        "end_row": end_row,
        "obligation_rows": obligation_row_map,
    }


def _format_due_log_tag(history: List[DueDateAmendmentRecord]) -> str:
    if not history:
        return ""
    tokens = [f"{entry.effective_date or '?'}={entry.due_date or 'none'}" for entry in history]
    return f" [DueLog: {'; '.join(tokens)}]"


def _parse_due_log_tag(raw_body: str) -> List[DueDateAmendmentRecord]:
    out: List[DueDateAmendmentRecord] = []
    for part in raw_body.split(";"):
        tok = part.strip()
        if not tok or "=" not in tok:
            continue
        eff_raw, due_raw = tok.split("=", 1)
        eff_s = eff_raw.strip()
        due_s = due_raw.strip()
        try:
            eff_val = None if eff_s in ("?", "", "none", "None") else date.fromisoformat(eff_s).isoformat()
            due_val = None if due_s.lower() in ("none", "", "?") else date.fromisoformat(due_s).isoformat()
        except ValueError:
            continue
        out.append(DueDateAmendmentRecord(effective_date=eff_val, due_date=due_val))
    return out


def _write_obligation_block(ws, start_row: int, ob: ObligationRecord) -> int:
    ob.refresh_status()
    ob_st = _get_obligation_styles(ob.status)
    fill = ob_st["fill"]
    sub_fill = _SUB_FILL_OB
    border = ob_st["border"]
    curr_fmt = currency_number_format(ob.currency)
    ob_bold = ob_st["bold"]
    ob_plain = ob_st["plain"]
    ob_italic = ob_st["italic"]
    sub_date_font = _SUB_DATE_FONT_OB
    sub_ctry_font = _SUB_CTRY_FONT_OB
    sub_desc_font = _SUB_DESC_FONT_OB
    sub_amt_font = _SUB_AMT_FONT_OB
    sub_link_font = _SUB_LINK_FONT_OB

    r = start_row
    c_oid = set_text_cell(ws, r, 2, ob.obligation_id)
    c_oid.font, c_oid.alignment = ob_bold, _AL_CENTER

    c_cp = set_text_cell(ws, r, 3, f"{ob.counterparty} [{ob.obligation_type}]")
    c_cp.font, c_cp.alignment = ob_bold, _AL_CENTER_WRAP

    c_st = set_text_cell(ws, r, 4, ob.status)
    c_st.font, c_st.alignment = ob_bold, _AL_CENTER

    ws.merge_cells(start_row=r, start_column=5, end_row=r, end_column=6)
    ob_ccy = ob.currency
    rev_tag = (
        f" [Revised: {money_str(ob.revised_original_amount, currency=ob_ccy)}]"
        if ob.revised_original_amount is not None
        else ""
    )
    disp_tag = f" [Disputed: {money_str(ob.disputed_amount, currency=ob_ccy)}]" if ob.disputed_amount > ZERO else ""
    waiv_tag = (
        f" [WaivedForecast: {money_str(ob.unearned_forecast_interest, currency=ob_ccy)}]"
        if ob.unearned_forecast_interest is not None
        else ""
    )
    rej_tag = f" {_OB_REJECTED_PERS_TAG}" if ob.rejected_claim_personal_cost else ""
    summary_cell_txt = f"{ob.render_status_text()}{rev_tag}{disp_tag}{waiv_tag}{rej_tag}{_format_due_log_tag(ob.due_date_history)}"
    c_sum = set_text_cell(ws, r, 5, summary_cell_txt)
    c_sum.font, c_sum.alignment = ob_bold, _AL_LEFT_WRAP

    g_c = ws.cell(r, 7, decimal_to_excel_number(ob.original_amount, currency=ob_ccy))
    g_c.number_format, g_c.font, g_c.alignment = curr_fmt, ob_bold, _AL_RIGHT

    settled_c = ws.cell(r, 9)
    all_events: List[SettlementPaymentRecord] = [*ob.settlements, *ob.adjustments]
    n_sub = len(all_events)
    z_ob = quantize_money(ZERO, currency=ob_ccy)
    # Subtract forfeiture/write-off sub-rows being written (reversals reduce settlements, denials are 0)
    sub_adj_total = quantize_money(
        sum((quantize_money(a.amount, currency=ob_ccy) for a in ob.adjustments if a.event_type in ("forfeiture", "write_off")), z_ob),
        currency=ob_ccy,
    )
    extra_non_sub_loss = max(
        z_ob,
        quantize_money(
            quantize_money(ob.forfeited_amount, currency=ob_ccy)
            + quantize_money(ob.written_off_amount, currency=ob_ccy)
            - sub_adj_total,
            currency=ob_ccy,
        ),
    )
    if n_sub > 0:
        first_sub = r + 1
        last_sub = r + n_sub
        if extra_non_sub_loss > ZERO:
            settled_c.value = f"=SUM(I{first_sub}:I{last_sub})+{money_str(extra_non_sub_loss, currency=ob_ccy)}"
        else:
            settled_c.value = f"=SUM(I{first_sub}:I{last_sub})"
    else:
        settled_c.value = decimal_to_excel_number(extra_non_sub_loss, currency=ob_ccy)
    settled_c.number_format, settled_c.font, settled_c.alignment = curr_fmt, ob_bold, _AL_RIGHT

    rem_c = ws.cell(r, 8)
    rem_c.value = 0.00 if ob.status in ("TREAT", "NO REPAYMENT REQUIRED") else f"=MAX(0,G{r}-I{r})"
    rem_c.number_format, rem_c.font, rem_c.alignment = curr_fmt, ob_bold, _AL_RIGHT

    ref_cell = ws.cell(r, 10)
    if all_events:
        tx_refs = ", ".join(f"Tx {ev.settlement_tx_id}" for ev in all_events)
        ref_prefix = "Settled via" if ob.settlements else "Adjusted via"
        ref_cell.value = f"{ref_prefix} {tx_refs}"
        last_ev = all_events[-1]
        if last_ev.target_workbook_rel and last_ev.target_sheet:
            ref_cell.hyperlink = f"{last_ev.target_workbook_rel}#{quote_sheet_name(last_ev.target_sheet)}!B1"
            ref_cell.font = _F_9_LINK
        elif last_ev.target_sheet:
            ref_cell.hyperlink = f"#{quote_sheet_name(last_ev.target_sheet)}!B1"
            ref_cell.font = _F_9_LINK
        else:
            ref_cell.font = ob_plain
    else:
        ref_cell.value = "No repayments yet" if ob.status not in CLOSED_OBLIGATION_STATUSES else ob.status
        ref_cell.font = ob_italic
    ref_cell.alignment = _AL_LEFT

    for cc in range(2, 11):
        ws.cell(r, cc).fill = fill
        ws.cell(r, cc).border = border
    ws.row_dimensions[r].height = 24

    next_r = r + 1
    for ev in all_events:
        if ev.event_type == "forfeiture":
            b_label = f"↳ {_OB_ADJ_FORF_TAG} Tx {ev.settlement_tx_id}"
            default_desc = f"Forfeited via Transaction {ev.settlement_tx_id}"
            cell_num = decimal_to_excel_number(ev.amount, currency=ob_ccy)
        elif ev.event_type == "write_off":
            b_label = f"↳ {_OB_ADJ_WOFF_TAG} Tx {ev.settlement_tx_id}"
            default_desc = f"Written off via Transaction {ev.settlement_tx_id}"
            cell_num = decimal_to_excel_number(ev.amount, currency=ob_ccy)
        elif ev.event_type == "reversal":
            b_label = f"↳ {_OB_ADJ_REV_TAG} Tx {ev.settlement_tx_id}"
            default_desc = f"Reversed via Transaction {ev.settlement_tx_id}"
            cell_num = decimal_to_excel_number(-ev.amount, currency=ob_ccy)
        elif ev.event_type == "denial":
            b_label = f"↳ {_OB_ADJ_DENY_TAG} Tx {ev.settlement_tx_id}"
            default_desc = f"Denied via Transaction {ev.settlement_tx_id}"
            cell_num = decimal_to_excel_number(ZERO, currency=ob_ccy)
        elif ev.event_type == "capitalized_interest":
            b_label = f"↳ {_OB_ADJ_CAPINT_TAG} Tx {ev.settlement_tx_id}"
            default_desc = f"Capitalized interest via Transaction {ev.settlement_tx_id}"
            cell_num = decimal_to_excel_number(-ev.amount, currency=ob_ccy)
        elif ev.event_type in ("novation", "offset", "direct_third_party", "deposit_applied"):
            tag = _OB_EVENT_TO_SUBROW_TAG[ev.event_type]
            b_label = f"↳ {tag} Tx {ev.settlement_tx_id}"
            default_desc = f"{ev.event_type.replace('_', ' ').title()} via Transaction {ev.settlement_tx_id}"
            cell_num = decimal_to_excel_number(ev.amount, currency=ob_ccy)
        elif ev.event_type == "waiver":
            b_label = f"↳ {_OB_ADJ_WAIVER_TAG} Tx {ev.settlement_tx_id}"
            default_desc = f"Unearned charge waived via Transaction {ev.settlement_tx_id}"
            cell_num = decimal_to_excel_number(ZERO, currency=ob_ccy)
        elif ev.event_type == "revision":
            b_label = f"↳ {_OB_ADJ_REVAMT_TAG} Tx {ev.settlement_tx_id}"
            default_desc = f"Estimated obligation revised via Transaction {ev.settlement_tx_id}"
            rev_delta = (
                quantize_money(ob.original_amount - ob.revised_original_amount, currency=ob_ccy)
                if ob.revised_original_amount is not None
                else z_ob
            )
            cell_num = decimal_to_excel_number(rev_delta, currency=ob_ccy)
        else:
            b_label = f"↳ Tx {ev.settlement_tx_id}"
            default_desc = f"Settlement payment via Transaction {ev.settlement_tx_id}"
            cell_num = decimal_to_excel_number(ev.amount, currency=ob_ccy)

        c_b = set_text_cell(ws, next_r, 2, b_label)
        c_b.font, c_b.alignment = _F_9_SLATE, _AL_CENTER
        c_dt = set_text_cell(ws, next_r, 3, f"{ev.local_date} {ev.local_time}".strip())
        c_dt.font, c_dt.alignment = sub_date_font, _AL_CENTER
        c_ct = set_text_cell(ws, next_r, 4, ev.country)
        c_ct.font, c_ct.alignment = sub_ctry_font, _AL_CENTER
        ws.merge_cells(start_row=next_r, start_column=5, end_row=next_r, end_column=8)
        desc = ev.note or default_desc
        c_ds = set_text_cell(ws, next_r, 5, desc)
        c_ds.font, c_ds.alignment = sub_desc_font, _AL_LEFT

        amt_c = ws.cell(next_r, 9, cell_num)
        amt_c.number_format, amt_c.font, amt_c.alignment = curr_fmt, sub_amt_font, _AL_RIGHT

        lnk_c = ws.cell(next_r, 10, f"Tx {ev.settlement_tx_id}")
        if ev.target_workbook_rel and ev.target_sheet:
            lnk_c.hyperlink = f"{ev.target_workbook_rel}#{quote_sheet_name(ev.target_sheet)}!B1"
            lnk_c.font = sub_link_font
        elif ev.target_sheet:
            lnk_c.hyperlink = f"#{quote_sheet_name(ev.target_sheet)}!B1"
            lnk_c.font = sub_link_font
        else:
            lnk_c.font = sub_date_font

        for cc in range(2, 11):
            ws.cell(next_r, cc).fill = sub_fill
            ws.cell(next_r, cc).border = border
        ws.row_dimensions[next_r].height = 17
        next_r += 1

    return next_r


def draw_visual_connections(
    ws,
    relationship_groups: List[List[str]],
    *,
    _blocks: Optional[List[Dict[str, Any]]] = None,
) -> None:
    """Draw native Excel cell borders in Column A connecting related transactions."""
    blocks = _blocks if _blocks is not None else find_transaction_blocks(ws)
    tx_to_row = {blk["tx_id"]: blk["start_row"] for blk in blocks}

    empty_border = Border()
    for r in range(1, ws.max_row + 1):
        ws.cell(r, 1).border = empty_border
        ws.cell(r, 1).value = None

    med = Side(style="medium", color=CONNECTOR_BORDER_COLOR)
    row_flags: Dict[int, Dict[str, bool]] = {}

    def mark(row_idx: int, side_name: str) -> None:
        if row_idx not in row_flags:
            row_flags[row_idx] = {"left": False, "top": False, "bottom": False}
        row_flags[row_idx][side_name] = True

    for group in relationship_groups:
        present_rows = sorted({tx_to_row[tid] for tid in group if tid in tx_to_row})
        if len(present_rows) < 2:
            continue
        top_r = present_rows[0]
        bot_r = present_rows[-1]
        for r in range(top_r, bot_r + 1):
            mark(r, "left")
        mark(top_r, "top")
        mark(bot_r, "bottom")
        for mid_r in present_rows[1:-1]:
            mark(mid_r, "top")

    for r, flags in row_flags.items():
        ws.cell(r, 1).border = Border(
            left=med if flags["left"] else None,
            top=med if flags["top"] else None,
            bottom=med if flags["bottom"] else None,
        )


def rebuild_sheet_with_transactions(
    wb: openpyxl.Workbook,
    year: int,
    cycle_title: str,
    account_display: str,
    currency: str,
    transactions: List[TransactionRecord],
    proof_hyperlinks: Dict[str, Optional[str]],
    opening_balance: Optional[Decimal] = None,
    carry_from_sheet: Optional[str] = None,
    is_master: bool = False,
    master_balance_overrides: Optional[Dict[Tuple[str, str], Decimal]] = None,
) -> Any:
    existing_sn = resolve_cycle_sheet_name(wb, cycle_title)
    accelerate_workbook_styles(wb)
    existing_idx = None
    if existing_sn is not None:
        existing_idx = wb.sheetnames.index(existing_sn)
        del wb[existing_sn]
    sheet_name = sanitize_sheet_title(cycle_title, existing_sheet_map=_workbook_sheet_heading_map(wb))

    resolved_carry = (
        carry_from_sheet
        if (carry_from_sheet and carry_from_sheet in wb.sheetnames)
        else (resolve_cycle_sheet_name(wb, carry_from_sheet) if carry_from_sheet else None)
    )
    carry_formula = _build_carry_formula(wb, resolved_carry, is_master)

    ws = wb.create_sheet(title=sheet_name, index=existing_idx)
    _setup_sheet_layout(
        ws=ws,
        year=year,
        cycle_title=cycle_title,
        account_display=account_display,
        currency=currency,
        opening_balance=None if carry_formula else opening_balance,
        opening_balance_formula=carry_formula,
        is_master=is_master,
    )

    rel_groups: List[List[str]] = []
    written_blocks: List[Dict[str, Any]] = []
    seen_ids: set[str] = set()
    prev_blk: Optional[Dict[str, Any]] = None
    for tx in transactions:
        if not is_master and tx.transaction_id in seen_ids:
            raise ValueError(
                f"Duplicate transaction ID '{tx.transaction_id}' already exists on sheet '{ws.title}'."
            )
        seen_ids.add(tx.transaction_id)
        key = (tx.transaction_id, tx.account_id)
        prev_override = (
            master_balance_overrides.get(key) if master_balance_overrides else None
        )
        prev_blk = append_transaction_to_sheet(
            ws=ws,
            tx=tx,
            proof_hyperlink=proof_hyperlinks.get(tx.transaction_id),
            is_master=is_master,
            prev_balance_override=prev_override,
            _prev_block=prev_blk,
            _skip_block_scan=True,
        )
        written_blocks.append(prev_blk)
        linked = set(tx.related_transaction_ids)
        for ob in tx.obligations:
            for s in ob.settlements:
                linked.add(s.settlement_tx_id)
            for a in ob.adjustments:
                linked.add(a.settlement_tx_id)
        if linked:
            rel_groups.append([tx.transaction_id, *sorted(linked)])

    if rel_groups:
        draw_visual_connections(ws, rel_groups, _blocks=written_blocks)

    return ws


# =============================================================================
# FULL CANONICAL EXCEL PARSER (Audit #2 — Excel is the Authoritative Source)
# =============================================================================


def _coerce_excel_date(val: Any) -> Optional[date]:
    if isinstance(val, datetime):
        return val.date()
    if isinstance(val, date):
        return val
    if isinstance(val, str):
        text = val.strip()
        for fmt in ("%Y-%m-%d", "%d/%m/%Y", "%d-%m-%Y"):
            try:
                return datetime.strptime(text, fmt).date()
            except ValueError:
                pass
    return None


def _coerce_excel_time(val: Any) -> Optional[time]:
    if isinstance(val, datetime):
        return val.time().replace(microsecond=0)
    if isinstance(val, time):
        return val.replace(microsecond=0)
    if isinstance(val, str):
        text = val.strip()
        for fmt in ("%H:%M:%S", "%H:%M", "%I:%M %p", "%I:%M:%S %p"):
            try:
                return datetime.strptime(text, fmt).time()
            except ValueError:
                pass
    return None


def _infer_flow_from_formula(
    formula_val: Any,
    *,
    balance_before: Optional[Decimal] = None,
    balance_after: Optional[Decimal] = None,
    verified_total: Optional[Decimal] = None,
) -> str:
    """Infer transaction flow direction from tokenized formula operators (never raw substring match),
    falling back to evaluated balance delta when a manually authored formula lacks a single +/- op.
    """
    if isinstance(formula_val, str) and formula_val.startswith("="):
        expr = formula_val[1:]
        pos = 0
        ops: List[str] = []
        tokens_ok = True
        while pos < len(expr):
            m = TOKEN_RE.match(expr, pos)
            if not m:
                tokens_ok = False
                break
            if m.lastgroup == "OP" and m.group() in ("+", "-"):
                ops.append(m.group())
            pos = m.end()
        if tokens_ok:
            if "-" in ops and "+" not in ops:
                return "outgoing"
            if "+" in ops and "-" not in ops:
                return "incoming"
            if not ops:
                return "non_monetary"
    if balance_before is not None and balance_after is not None:
        if balance_after < balance_before:
            return "outgoing"
        if balance_after > balance_before:
            return "incoming"
        if verified_total is not None and verified_total > ZERO:
            return "non_monetary"
    return "outgoing"


def _infer_tx_type(category: str, subcategory: str, flow: str) -> str:
    cat = category.strip().lower()
    sub = subcategory.strip().lower()
    if cat == "income":
        if "regular" in sub:
            return "income_regular_allowance"
        if "additional" in sub:
            return "income_additional_allowance"
        return "income_salary"
    if cat == "transfers":
        if "withdrawal" in sub:
            return "cash_withdrawal"
        if "deposit" in sub:
            return "cash_deposit"
        if "exchange" in sub:
            return "currency_exchange"
        return "internal_transfer"
    if cat == "subscriptions":
        return "subscription_individual"
    if cat == "loans":
        if "lent" in sub:
            return "loan_lent"
        if "borrowed" in sub:
            return "loan_borrowed"
        return "loan_repayment_received" if flow == "incoming" else "loan_repayment_paid"
    if cat == "refundable deposits":
        if "returned" in sub:
            return "deposit_returned"
        if "forfeited" in sub:
            return "deposit_forfeited"
        if "received" in sub:
            return "deposit_received"
        return "deposit_paid"
    if cat == "refunds":
        if "pending" in sub:
            return "refund_pending"
        return "refund_partial" if "partial" in sub else "refund_full"
    if cat == "gifts":
        if "physical" in sub:
            return "gift_physical_received" if flow == "non_monetary" else "gift_physical_given"
        return "gift_monetary_received" if flow == "incoming" else "gift_monetary_given"
    if cat == "financial charges":
        return "financial_charge"
    if cat == "shared payments":
        if "reimbursement" in sub:
            return "shared_payment_reimbursement"
        if "advance" in sub and flow == "incoming":
            return "shared_payment_advance_received"
        return "shared_payment_i_paid"
    if flow == "non_monetary":
        return "shared_payment_friend_paid"
    return "purchase"


def _parse_proof_labels_to_evidence(
    proof_text: str, proof_hyperlink: Optional[str]
) -> List[EvidenceItem]:
    if not proof_text.strip():
        return []
    label_to_key = {v["display"].lower(): k for k, v in EVIDENCE_TYPES.items()}
    items: List[EvidenceItem] = []
    for seq, raw_lbl in enumerate(p.strip() for p in proof_text.split(",") if p.strip()):
        ev_key = label_to_key.get(raw_lbl.lower(), "AdditionalProof")
        items.append(
            EvidenceItem(
                evidence_type=ev_key,
                display_label=raw_lbl,
                original_filename="(unavailable — reconstructed from canonical Excel)",
                standardized_filename=Path(proof_hyperlink).name if proof_hyperlink else "",
                sequence=seq + 1,
            )
        )
    return items


def _wb_has_content_or_formulas(ro_wb: Any) -> bool:
    """Fast read-only check on an already-open workbook for transaction blocks or formulas/errors."""
    for sn in ro_wb.sheetnames:
        rws = ro_wb[sn]
        iter_pop = getattr(rws, "iter_populated_cells", None)
        cells_iter = (
            iter_pop()
            if callable(iter_pop)
            else (cell for row in rws.iter_rows(min_row=1, max_col=10) for cell in row)
        )
        for cell in cells_iter:
            if cell.column > 10:
                continue
            v = cell.value
            if cell.column == 2 and isinstance(v, str) and v.strip().startswith("TRANSACTION "):
                return True
            if cell.data_type == "f" and isinstance(v, str) and v.startswith("="):
                return True
            if isinstance(v, str) and v.strip().startswith("#"):
                return True
    return False


def workbook_has_content_or_formulas(workbook_path: Path) -> bool:
    """Fast read-only check whether a workbook contains any transaction blocks or formulas/errors."""
    ro_wb = load_fast_canonical_workbook(workbook_path, data_only=False)
    try:
        return _wb_has_content_or_formulas(ro_wb)
    finally:
        ro_wb.close()


def _parse_item_note(note_text: Optional[str], default_tax_mode: str) -> Dict[str, Any]:
    """Parse structured pipe-separated tokens from an item's note cell (Row 2 Col F)."""
    res: Dict[str, Any] = {
        "orig_ccy": None,
        "orig_amt": None,
        "disc_amt": ZERO,
        "svc_amt": ZERO,
        "tax_rate": None,
        "tax_mode": default_tax_mode,
        "clean_note": None,
        "product_key": None,
        "brand": None,
        "size": None,
        "unit_quantity": None,
        "unit_of_measure": None,
        "barcode": None,
        "comparison_tier": "exact",
        "component_type": None,
    }
    if not note_text:
        return res
    user_parts: List[str] = []
    for seg in note_text.split("|"):
        s = seg.strip()
        if not s:
            continue
        m_fx = FX_NOTE_RE.fullmatch(s)
        if m_fx:
            res["orig_amt"] = quantize_money(m_fx.group(1))
            res["orig_ccy"] = m_fx.group(2)
            continue
        m_d = DISC_NOTE_RE.match(s)
        if m_d:
            res["disc_amt"] = quantize_money(m_d.group(1))
            continue
        m_s = SVC_NOTE_RE.match(s)
        if m_s:
            res["svc_amt"] = quantize_money(m_s.group(1))
            continue
        m_t = TAX_RATE_NOTE_RE.fullmatch(s)
        if m_t:
            res["tax_rate"] = to_decimal(m_t.group(1))
            res["tax_mode"] = "inclusive" if m_t.group(2) else "exclusive"
            continue
        if s == "Tax-exempt":
            res["tax_mode"] = "exempt"
            continue
        if s == "Tax unknown":
            res["tax_mode"] = "unknown"
            continue
        if s.startswith("prod="):
            res["product_key"] = s[5:].strip() or None
            continue
        if s.startswith("brand="):
            res["brand"] = s[6:].strip() or None
            continue
        if s.startswith("size="):
            res["size"] = s[5:].strip() or None
            continue
        m_q = _ITEM_QTY_NOTE_RE.fullmatch(s)
        if m_q:
            res["unit_quantity"] = to_decimal(m_q.group(1))
            res["unit_of_measure"] = m_q.group(2).strip()
            continue
        if s.startswith("barcode="):
            res["barcode"] = s[8:].strip() or None
            continue
        if s.startswith("tier="):
            res["comparison_tier"] = s[5:].strip() or "exact"
            continue
        if s.startswith("comp="):
            res["component_type"] = s[5:].strip() or None
            continue
        user_parts.append(s)
    res["clean_note"] = " | ".join(user_parts) if user_parts else None
    return res


def _resolve_hyperlink_relative(
    workbook_path: Path, link: Optional[str], project_root: Optional[Path]
) -> Optional[str]:
    if not link or project_root is None:
        return None
    try:
        resolved = (workbook_path.parent / link).resolve()
        return Path(os.path.relpath(resolved, project_root.resolve())).as_posix()
    except Exception:
        return link


def _parse_meta_row(
    ws: Worksheet,
    evaluator: WorkbookFormulaEvaluator,
    sheet_name: str,
    mr: int,
    *,
    currency: Optional[str] = None,
) -> Dict[str, Any]:
    """Parse structured fields from a transaction block's META row."""
    meta: Dict[str, Any] = {
        "tx_type": None,
        "flow_direction": None,
        "related_ids": [],
        "is_canonical": None,
        "merchant": None,
        "receipt_no": None,
        "bank_ref": None,
        "purchase_amt": None,
        "purchase_ccy": None,
        "exch_rate": None,
        "receipt_final": None,
        "bank_ded": None,
        "receipt_sub": None,
        "receipt_tax": None,
        "receipt_rnd": ZERO,
        "cp_acc_id": None,
        "cp_acc_disp": None,
        "cp_amt": None,
        "cp_ccy": None,
        "event_leg_count": None,
        "event_leg_role": None,
        "event_account_ids": [],
        "bank_recipient_name": None,
        "attribution_confirmed": False,
        "time_precision": "exact",
        "local_time_range_start": None,
        "local_time_range_end": None,
        "local_tz": None,
        "utc_off": None,
        "bank_ts": None,
        "bank_tz": None,
        "posting_date": None,
        "proof_sha": None,
        "appr_id": None,
        "cancellation_policy": None,
        "shared_split_details": None,
    }
    c_val = str(ws.cell(mr, 3).value or "")
    if c_val.startswith("type:"):
        meta["tx_type"] = c_val[5:].strip()
    d_val = str(ws.cell(mr, 4).value or "")
    if d_val.startswith("flow:"):
        meta["flow_direction"] = d_val[5:].strip()
    e_val = str(ws.cell(mr, 5).value or "")
    if e_val.startswith("related:"):
        meta["related_ids"] = [x.strip() for x in e_val[8:].split(",") if x.strip()]
    elif e_val.startswith("canonical:"):
        c_tok = e_val[10:].strip().lower()
        if c_tok == "yes":
            meta["is_canonical"] = True
        elif c_tok == "no":
            meta["is_canonical"] = False

    for part in str(ws.cell(mr, 6).value or "").split("|"):
        p = part.strip()
        if p.startswith("merchant="):
            meta["merchant"] = p[9:].strip() or None
        elif p.startswith("receipt_no="):
            meta["receipt_no"] = p[11:].strip() or None
        elif p.startswith("bank_ref="):
            meta["bank_ref"] = p[9:].strip() or None
        elif p.startswith("fx="):
            fx_body = p[3:].strip()
            if "@" in fx_body:
                left_fx, rate_part = fx_body.split("@", 1)
                meta["exch_rate"] = to_decimal(rate_part.strip())
            else:
                left_fx = fx_body
            tokens = left_fx.strip().split()
            if len(tokens) >= 2:
                meta["purchase_ccy"] = tokens[1].upper()
                meta["purchase_amt"] = quantize_money(tokens[0], currency=meta["purchase_ccy"])

    p_ccy = meta.get("purchase_ccy") or _extract_currency_from_num_format(ws.cell(mr, 7).number_format) or currency
    tx_ccy = currency or _extract_currency_from_num_format(ws.cell(mr, 8).number_format)
    g_meta = evaluator.get_cell_value(sheet_name, f"G{mr}")
    if g_meta is not None and str(g_meta).strip() != "":
        meta["receipt_final"] = quantize_money(g_meta, currency=p_ccy)
    h_meta = evaluator.get_cell_value(sheet_name, f"H{mr}")
    if h_meta is not None and str(h_meta).strip() != "":
        meta["bank_ded"] = quantize_money(h_meta, currency=tx_ccy)

    for part in str(ws.cell(mr, 9).value or "").split("|"):
        p = part.strip()
        if p.startswith("sub="):
            meta["receipt_sub"] = quantize_money(p[4:], currency=p_ccy)
        elif p.startswith("tax="):
            meta["receipt_tax"] = quantize_money(p[4:], currency=p_ccy)
        elif p.startswith("rnd="):
            meta["receipt_rnd"] = quantize_money(p[4:], currency=tx_ccy)

    for part in str(ws.cell(mr, 10).value or "").split(";"):
        p = part.strip()
        if p.startswith("cp="):
            segs = p[3:].split("|")
            if len(segs) >= 1 and segs[0]:
                meta["cp_acc_id"] = segs[0]
            if len(segs) >= 2 and segs[1]:
                meta["cp_acc_disp"] = segs[1]
            if len(segs) >= 4 and segs[3]:
                meta["cp_ccy"] = segs[3]
            if len(segs) >= 3 and segs[2]:
                meta["cp_amt"] = quantize_money(segs[2], currency=meta.get("cp_ccy") or tx_ccy)
        elif p.startswith("rate="):
            raw_r = p[5:].strip()
            if raw_r and meta["exch_rate"] is None:
                meta["exch_rate"] = to_decimal(raw_r)
        elif p.startswith("mleg="):
            m_segs = p[5:].split("|")
            if len(m_segs) >= 1 and m_segs[0].strip().isdigit():
                meta["event_leg_count"] = int(m_segs[0].strip())
            if len(m_segs) >= 2 and m_segs[1].strip():
                meta["event_leg_role"] = m_segs[1].strip().lower()
            if len(m_segs) >= 3 and m_segs[2].strip():
                meta["event_account_ids"] = [a.strip() for a in m_segs[2].split(",") if a.strip()]
        elif p.startswith("rcpt="):
            meta["bank_recipient_name"] = p[5:].strip() or None
        elif p.startswith("attr="):
            meta["attribution_confirmed"] = p[5:].strip().lower() in ("confirmed", "true", "yes", "1")
        elif p.startswith("tp="):
            tp_segs = p[3:].split("|")
            tp_kind = tp_segs[0].strip().lower() if tp_segs else "exact"
            if tp_kind == "date_only":
                meta["time_precision"] = "date_only"
            elif tp_kind == "time_range" and len(tp_segs) >= 3:
                meta["time_precision"] = "time_range"
                meta["local_time_range_start"] = time.fromisoformat(tp_segs[1].strip())
                meta["local_time_range_end"] = time.fromisoformat(tp_segs[2].strip())
        elif p.startswith("tz="):
            meta["local_tz"] = p[3:].strip() or None
        elif p.startswith("utc="):
            meta["utc_off"] = p[4:].strip() or None
        elif p.startswith("bank_ts="):
            meta["bank_ts"] = p[8:].strip() or None
        elif p.startswith("bank_tz="):
            meta["bank_tz"] = p[8:].strip() or None
        elif p.startswith("post_dt="):
            raw_pd = p[8:].strip()
            if raw_pd:
                try:
                    meta["posting_date"] = date.fromisoformat(raw_pd)
                except ValueError:
                    pass
        elif p.startswith("tip="):
            try:
                meta["tip_amount"] = quantize_money(p[4:].strip(), currency=tx_ccy)
            except Exception:
                pass
        elif p.startswith("hold="):
            meta["pending_hold_id"] = p[5:].strip() or None
        elif p.startswith("hold_final="):
            meta["pending_hold_final_capture"] = p[11:].strip().lower() not in ("0", "false", "no")
        elif p.startswith("late_cap="):
            meta["late_capture_flag"] = p[9:].strip().lower() in ("1", "true", "yes")
        elif p.startswith("qfx="):
            try:
                meta["quoted_exchange_rate"] = to_decimal(p[4:].strip())
            except Exception:
                pass
        elif p.startswith("fee_brk="):
            meta["fee_breakdown_status"] = p[8:].strip() or None
        elif p.startswith("fxdiff="):
            toks = p[7:].strip().split()
            if toks:
                try:
                    fxc = toks[1].upper() if len(toks) >= 2 else tx_ccy
                    meta["fx_difference_amount"] = quantize_money(toks[0], currency=fxc)
                    if len(toks) >= 2:
                        meta["fx_difference_currency"] = fxc
                except Exception:
                    pass
        elif p.startswith("exref_cls="):
            meta["excess_refund_classification"] = p[10:].strip() or None
        elif p.startswith("ref_alloc="):
            allocs: List[Dict[str, Any]] = []
            for seg in p[10:].split(","):
                if ":" in seg:
                    rtid, ramt = seg.split(":", 1)
                    try:
                        allocs.append({"tx_id": normalize_tx_id(rtid.strip()), "amount": str(quantize_money(ramt.strip(), currency=tx_ccy))})
                    except Exception:
                        pass
            if allocs:
                meta["refund_allocations"] = allocs
        elif p.startswith("instr="):
            meta["instruction_reference"] = p[6:].strip() or None
        elif p.startswith("xsweep="):
            meta["cross_date_sweep"] = p[7:].strip().lower() in ("1", "true", "yes")
        elif p.startswith("dst="):
            meta["dst_ambiguity_status"] = p[4:].strip() or None
        elif p.startswith("proof_sha="):
            meta["proof_sha"] = p[10:].strip() or None
        elif p.startswith("canonical="):
            c_tok = p[10:].strip().lower()
            if c_tok == "yes":
                meta["is_canonical"] = True
            elif c_tok == "no":
                meta["is_canonical"] = False
        elif p.startswith("appr="):
            meta["appr_id"] = p[5:].strip() or None
        elif p.startswith("life_meta="):
            token = p[10:].strip()
            try:
                padded = token + ("=" * (-len(token) % 4))
                structured = json.loads(base64.urlsafe_b64decode(padded.encode("ascii")))
            except Exception as exc:
                raise ValueError("Canonical transaction META contains an invalid life_meta payload.") from exc
            if not isinstance(structured, dict):
                raise ValueError("Canonical transaction META life_meta payload must be a JSON object.")
            policy = structured.get("cancellation_policy")
            details = structured.get("shared_split_details")
            if policy is not None and not isinstance(policy, str):
                raise ValueError("Canonical transaction META cancellation_policy must be text.")
            if details is not None and not isinstance(details, dict):
                raise ValueError("Canonical transaction META shared_split_details must be an object.")
            meta["cancellation_policy"] = policy
            meta["shared_split_details"] = details
    return meta


def _parse_block_obligations(
    ws: Worksheet, evaluator: WorkbookFormulaEvaluator, sheet_name: str, blk: Dict[str, Any]
) -> List[Dict[str, Any]]:
    """Parse all `OB-...` obligation rows and their `↳` settlement sub-rows in one block."""
    end_r = blk["end_row"]
    parsed: List[Dict[str, Any]] = []
    for ob_id, ob_r in blk["obligation_rows"]:
        c_raw = str(ws.cell(ob_r, 3).value or "").strip()
        ob_type = "receivable_shared"
        counterparty = c_raw
        m_type = re.match(r"^(.*)\s+\[([a-z_]+)\]$", c_raw)
        if m_type:
            counterparty = m_type.group(1).strip()
            ob_type = m_type.group(2).strip()
        status = str(ws.cell(ob_r, 4).value or "").strip()
        summary_txt = str(ws.cell(ob_r, 5).value or "").strip()
        ob_currency = _extract_currency_from_num_format(ws.cell(ob_r, 7).number_format)
        orig_amt_v = evaluator.get_cell_value(sheet_name, f"G{ob_r}")
        rem_amt_v = evaluator.get_cell_value(sheet_name, f"H{ob_r}")
        settled_v = evaluator.get_cell_value(sheet_name, f"I{ob_r}")
        z_ob = quantize_money(ZERO, currency=ob_currency)
        orig_amt_d = quantize_money(orig_amt_v if orig_amt_v is not None else ZERO, currency=ob_currency)
        rem_amt_d = quantize_money(rem_amt_v if rem_amt_v is not None else ZERO, currency=ob_currency)

        settlements_list: List[SettlementPaymentRecord] = []
        adjustments_list: List[SettlementPaymentRecord] = []
        sr = ob_r + 1
        while sr <= end_r:
            sb = str(ws.cell(sr, 2).value or "").strip()
            if not sb.startswith("↳"):
                break
            ev_type = _parse_obligation_subrow_event_type(sb)
            m_stx = REP_TX_RE.search(sb)
            s_tx_id = m_stx.group(1) if m_stx else sb.lstrip("↳").strip()
            dt_tm = str(ws.cell(sr, 3).value or "").strip().split()
            s_date = dt_tm[0] if len(dt_tm) >= 1 else ""
            s_time = dt_tm[1] if len(dt_tm) >= 2 else ""
            s_country = str(ws.cell(sr, 4).value or "").strip()
            s_note = str(ws.cell(sr, 5).value or "").strip()
            s_amt_v = evaluator.get_cell_value(sheet_name, f"I{sr}")
            s_amt_d = abs(quantize_money(s_amt_v if s_amt_v is not None else ZERO, currency=ob_currency))
            hl_obj = ws.cell(sr, 10).hyperlink
            s_link: Optional[str] = None
            if hl_obj is not None:
                hl_tgt = getattr(hl_obj, "target", None)
                hl_loc = getattr(hl_obj, "location", None)
                if hl_tgt and hl_loc and "#" not in str(hl_tgt):
                    s_link = f"{hl_tgt}#{hl_loc}"
                elif hl_tgt:
                    s_link = str(hl_tgt)
                elif hl_loc:
                    s_link = f"#{hl_loc}"
            t_wb = None
            t_sh = None
            if s_link and "#" in s_link:
                left_l, right_l = s_link.split("#", 1)
                t_wb = left_l or None
                raw_sh = right_l.split("!", 1)[0]
                if raw_sh.startswith("'") and raw_sh.endswith("'") and len(raw_sh) >= 2:
                    raw_sh = raw_sh[1:-1].replace("''", "'")
                t_sh = raw_sh or None
            ev_rec = SettlementPaymentRecord(
                settlement_tx_id=s_tx_id,
                amount=s_amt_d,
                local_date=s_date,
                local_time=s_time,
                country=s_country,
                target_sheet=t_sh,
                target_workbook_rel=t_wb,
                note=s_note,
                event_type=ev_type,
            )
            if ev_type == "settlement":
                settlements_list.append(ev_rec)
            else:
                adjustments_list.append(ev_rec)
            sr += 1

        sum_rep = quantize_money(sum((s.amount for s in settlements_list), z_ob), currency=ob_currency)
        dated_rev = quantize_money(sum((a.amount for a in adjustments_list if a.event_type == "reversal"), z_ob), currency=ob_currency)
        sum_rep_net = max(z_ob, quantize_money(sum_rep - dated_rev, currency=ob_currency))
        dated_forf = quantize_money(sum((a.amount for a in adjustments_list if a.event_type == "forfeiture"), z_ob), currency=ob_currency)
        dated_wo = quantize_money(sum((a.amount for a in adjustments_list if a.event_type == "write_off"), z_ob), currency=ob_currency)
        dated_cap = quantize_money(sum((a.amount for a in adjustments_list if a.event_type == "capitalized_interest"), z_ob), currency=ob_currency)
        dated_non_cash = quantize_money(
            sum((a.amount for a in adjustments_list if a.event_type in ("novation", "offset", "direct_third_party", "deposit_applied")), z_ob),
            currency=ob_currency,
        )
        m_rev_orig = _OB_REVISED_ORIG_RE.search(summary_txt)
        parsed_revised_orig = quantize_money(m_rev_orig.group(1), currency=ob_currency) if m_rev_orig else None
        rev_col_i = quantize_money(orig_amt_d - parsed_revised_orig, currency=ob_currency) if parsed_revised_orig is not None else z_ob
        sum_all_sub = quantize_money(sum_rep_net + dated_non_cash + dated_forf + dated_wo - dated_cap + rev_col_i, currency=ob_currency)
        settled_tot_d = quantize_money(settled_v if settled_v is not None else sum_all_sub, currency=ob_currency)
        extra_loss = max(z_ob, quantize_money(settled_tot_d - sum_all_sub, currency=ob_currency))
        m_forf = _OB_FORFEITED_RE.search(summary_txt)
        m_wo = _OB_WRITTEN_OFF_RE.search(summary_txt)
        if extra_loss > ZERO:
            if m_forf and m_wo:
                forf_p = quantize_money(m_forf.group(1))
                wo_p = quantize_money(m_wo.group(1))
                forf_rem = max(ZERO, quantize_money(forf_p - dated_forf)) if forf_p >= dated_forf else None
                wo_rem = max(ZERO, quantize_money(wo_p - dated_wo)) if wo_p >= dated_wo else None
                if forf_rem is not None and wo_rem is not None and quantize_money(forf_rem + wo_rem) == extra_loss:
                    legacy_forf, legacy_wo = forf_rem, wo_rem
                elif forf_rem is not None and forf_rem <= extra_loss:
                    legacy_forf, legacy_wo = forf_rem, quantize_money(extra_loss - forf_rem)
                elif wo_rem is not None and wo_rem <= extra_loss:
                    legacy_wo, legacy_forf = wo_rem, quantize_money(extra_loss - wo_rem)
                elif status == "WRITTEN OFF":
                    legacy_forf, legacy_wo = ZERO, extra_loss
                elif status == "FORFEITED" or ob_type.startswith("deposit_"):
                    legacy_forf, legacy_wo = extra_loss, ZERO
                else:
                    legacy_forf, legacy_wo = ZERO, extra_loss
            elif m_forf:
                legacy_forf, legacy_wo = extra_loss, ZERO
            elif m_wo:
                legacy_forf, legacy_wo = ZERO, extra_loss
            elif status == "FORFEITED":
                legacy_forf, legacy_wo = extra_loss, ZERO
            elif status == "WRITTEN OFF":
                legacy_forf, legacy_wo = ZERO, extra_loss
            elif "forfeit" in summary_txt.lower() or ob_type.startswith("deposit_"):
                legacy_forf, legacy_wo = extra_loss, ZERO
            else:
                legacy_forf, legacy_wo = ZERO, extra_loss
        else:
            legacy_forf, legacy_wo = ZERO, ZERO

        forf_amt = quantize_money(dated_forf + legacy_forf, currency=ob_currency)
        wo_amt = quantize_money(dated_wo + legacy_wo, currency=ob_currency)

        clean_summary_txt = summary_txt
        parsed_due_history: List[DueDateAmendmentRecord] = []
        m_due_log = _OB_DUE_LOG_RE.search(clean_summary_txt)
        if m_due_log:
            parsed_due_history = _parse_due_log_tag(m_due_log.group(1))
            clean_summary_txt = _OB_DUE_LOG_RE.sub("", clean_summary_txt).strip()
        if m_rev_orig:
            clean_summary_txt = _OB_REVISED_ORIG_RE.sub("", clean_summary_txt).strip()
        m_disp = _OB_DISPUTED_RE.search(clean_summary_txt)
        parsed_disputed = quantize_money(m_disp.group(1), currency=ob_currency) if m_disp else z_ob
        if m_disp:
            clean_summary_txt = _OB_DISPUTED_RE.sub("", clean_summary_txt).strip()
        m_waiv = _OB_WAIVED_FC_RE.search(clean_summary_txt)
        parsed_waived_fc = quantize_money(m_waiv.group(1), currency=ob_currency) if m_waiv else None
        if m_waiv:
            clean_summary_txt = _OB_WAIVED_FC_RE.sub("", clean_summary_txt).strip()
        parsed_rej_pers = _OB_REJECTED_PERS_TAG in clean_summary_txt
        if parsed_rej_pers:
            clean_summary_txt = clean_summary_txt.replace(_OB_REJECTED_PERS_TAG, "").strip()

        m_due = _OB_DUE_DATE_RE.search(clean_summary_txt)
        parsed_due_date: Optional[str] = None
        if m_due:
            cand = m_due.group(1)
            try:
                date.fromisoformat(cand)
                parsed_due_date = cand
                clean_summary_txt = _OB_DUE_DATE_RE.sub("", clean_summary_txt).strip()
            except ValueError:
                parsed_due_date = None

        parsed.append(
            {
                "obligation_id": ob_id,
                "obligation_type": ob_type,
                "counterparty": counterparty,
                "currency": ob_currency,
                "status": status,
                "summary_text": clean_summary_txt,
                "original_amount": orig_amt_d,
                "remaining_amount": rem_amt_d,
                "settled_total": settled_tot_d,
                "sum_repayments": sum_rep_net,
                "forfeited_amount": forf_amt,
                "written_off_amount": wo_amt,
                "due_date": parsed_due_date,
                "settlements": settlements_list,
                "adjustments": adjustments_list,
                "due_date_history": parsed_due_history,
                "revised_original_amount": parsed_revised_orig,
                "disputed_amount": parsed_disputed,
                "unearned_forecast_interest": parsed_waived_fc,
                "rejected_claim_personal_cost": parsed_rej_pers,
            }
        )
    return parsed


def tx_record_to_canonical_occurrence(
    tx: TransactionRecord,
    account: AccountRecord,
    year: int,
    workbook_rel: str,
) -> Dict[str, Any]:
    """Convert a parsed canonical TransactionRecord into the registry occurrence dict schema."""
    return {
        "tx_id": tx.transaction_id,
        "normalized_tx_id": normalize_tx_id(tx.transaction_id),
        "tx_num": parse_canonical_tx_number(tx.transaction_id),
        "account_id": account.account_id,
        "account_display": account.display_name,
        "currency": account.currency,
        "year": year,
        "sheet_name": sanitize_sheet_title(tx.income_cycle),
        "tx_type": tx.transaction_type,
        "flow_direction": tx.flow_direction,
        "counterparty_account_id": tx.counterparty_account_id,
        "event_leg_count": tx.event_leg_count,
        "event_leg_role": tx.event_leg_role,
        "event_account_ids": list(tx.event_account_ids),
        "workbook_rel": workbook_rel,
        "local_date": tx.local_date.isoformat() if tx.local_date else None,
        "stored_is_canonical": tx.is_canonical,
        "commit_approval_id": (tx.owner_approval or {}).get("commit_approval_id"),
    }


def collect_workbook_proof_hyperlinks(wb: openpyxl.Workbook) -> Dict[Tuple[str, str], List[str]]:
    """Collect column-J proof hyperlinks for every transaction block, keyed by `(sheet_name, norm_tx_id)`."""
    by_sheet_tx: Dict[Tuple[str, str], List[str]] = {}
    for sn in wb.sheetnames:
        ws = wb[sn]
        for blk in find_transaction_blocks(ws):
            norm_tid = normalize_tx_id(blk["tx_id"])
            links = by_sheet_tx.setdefault((sn, norm_tid), [])
            for rr in range(blk["header_row"] + 1, blk["end_row"] + 1):
                b_val = str(ws.cell(rr, 2).value or "").strip()
                if b_val == "META" or b_val.startswith("OB-") or b_val.startswith("↳"):
                    break
                c_j = ws.cell(rr, 10)
                if c_j.hyperlink and c_j.hyperlink.target:
                    links.append(c_j.hyperlink.target)
    return by_sheet_tx


def parse_canonical_workbook(
    workbook_path: Path,
    account: AccountRecord,
    project_root: Optional[Path] = None,
    *,
    canonical_start_date: Optional[date] = None,
    _preloaded: Optional[Tuple[openpyxl.Workbook, WorkbookFormulaEvaluator, FormulaValidationResult]] = None,
    out_latest_balances: Optional[Dict[str, Any]] = None,
) -> Tuple[List[TransactionRecord], FormulaValidationResult]:
    """Parse ALL canonical financial transactions directly from an account's `.xlsx` workbook.

    Works completely independently of JSON sidecars — including manually hand-authored
    canonical Excel transactions with or without a `META` row.
    """
    owns_wb = _preloaded is None
    if owns_wb:
        wb = load_fast_canonical_workbook(workbook_path, data_only=False)
        if out_latest_balances is None and not _wb_has_content_or_formulas(wb):
            wb.close()
            return [], FormulaValidationResult(ok=True, formula_count=0)
        evaluator = WorkbookFormulaEvaluator(wb)
        formula_res = evaluator.evaluate_all()
    else:
        wb, evaluator, formula_res = _preloaded

    records: List[TransactionRecord] = []
    lb_by_sheet: Optional[Dict[str, Tuple[Optional[Decimal], int]]] = None
    lb_by_cycle: Optional[Dict[str, str]] = None
    if out_latest_balances is not None:
        lb_by_sheet = {}
        lb_by_cycle = {}
        out_latest_balances["sheets"] = list(wb.sheetnames)
        out_latest_balances["by_sheet"] = lb_by_sheet
        out_latest_balances["by_cycle"] = lb_by_cycle
    try:
        for sheet_name in wb.sheetnames:
            ws = wb[sheet_name]
            cycle_heading_raw = str(ws["B2"].value or "").strip()
            if lb_by_cycle is not None and cycle_heading_raw and "Uninitialized" not in cycle_heading_raw:
                lb_by_cycle[cycle_heading_raw] = sheet_name
            blocks = find_transaction_blocks(ws)
            acc_ccy = account.currency
            if not blocks:
                if lb_by_sheet is not None:
                    h4 = evaluator.get_cell_value(sheet_name, "H4")
                    lb_by_sheet[sheet_name] = (quantize_money(h4, currency=acc_ccy) if h4 is not None else None, 4)
                continue
            if lb_by_sheet is not None:
                last_r = blocks[-1]["bal_after_row"]
                last_v = evaluator.get_cell_value(sheet_name, f"H{last_r}")
                lb_by_sheet[sheet_name] = (
                    quantize_money(last_v, currency=acc_ccy) if last_v is not None else None,
                    last_r,
                )

            cycle_heading = cycle_heading_raw
            if not cycle_heading or "Uninitialized" in cycle_heading:
                cycle_heading = sheet_name

            for blk in blocks:
                tx_id = blk["tx_id"]
                r_title = blk["start_row"]
                r_before = blk["bal_before_row"]
                r_after = blk["bal_after_row"]
                r_hdr = blk["header_row"]
                end_r = blk["end_row"]

                verified_amt_raw = evaluator.get_cell_value(sheet_name, f"G{r_title}")
                bal_before_raw = evaluator.get_cell_value(sheet_name, f"H{r_before}")
                bal_after_raw = evaluator.get_cell_value(sheet_name, f"H{r_after}")

                verified_total = quantize_money(verified_amt_raw if verified_amt_raw is not None else ZERO, currency=acc_ccy)
                bal_before = quantize_money(bal_before_raw if bal_before_raw is not None else ZERO, currency=acc_ccy)
                bal_after = quantize_money(bal_after_raw if bal_after_raw is not None else bal_before, currency=acc_ccy)
                flow_direction = _infer_flow_from_formula(
                    ws.cell(r_after, 8).value,
                    balance_before=bal_before,
                    balance_after=bal_after,
                    verified_total=verified_total,
                )

                items: List[TransactionItem] = []
                total_row: Optional[int] = None
                rr = r_hdr + 1
                while rr <= end_r:
                    b_val = str(ws.cell(rr, 2).value or "").strip()
                    if b_val == "META" or b_val.startswith("OB-") or b_val.startswith("↳"):
                        break
                    if b_val == tx_id:
                        total_row = rr
                        break
                    if ITEM_ID_RE.match(b_val):
                        r1, r2, r3 = rr, rr + 1, rr + 2
                        final_v = evaluator.get_cell_value(sheet_name, f"G{r1}")
                        pre_v = evaluator.get_cell_value(sheet_name, f"G{r2}")
                        tax_v = evaluator.get_cell_value(sheet_name, f"G{r3}")
                        run_bal_v = evaluator.get_cell_value(sheet_name, f"H{r1}")

                        default_tax_mode = (
                            "unknown" if tax_v is None
                            else ("exempt" if quantize_money(tax_v) == ZERO else "exclusive")
                        )
                        note_info = _parse_item_note(
                            str(ws.cell(r2, 6).value or "").strip() or None,
                            default_tax_mode,
                        )
                        items.append(
                            TransactionItem(
                                item_id=b_val,
                                description=str(ws.cell(r1, 6).value or "").strip(),
                                product_key=note_info["product_key"],
                                brand=note_info["brand"],
                                size=note_info["size"],
                                unit_quantity=note_info["unit_quantity"],
                                unit_of_measure=note_info["unit_of_measure"],
                                barcode=note_info["barcode"],
                                comparison_tier=note_info["comparison_tier"],
                                category=str(ws.cell(r1, 5).value or "").strip(),
                                subcategory=str(ws.cell(r2, 5).value or "").strip(),
                                pre_tax_price=quantize_money(pre_v, currency=acc_ccy) if pre_v is not None else None,
                                tax_amount=quantize_money(tax_v, currency=acc_ccy) if tax_v is not None else None,
                                tax_rate_percent=note_info["tax_rate"],
                                tax_mode=note_info["tax_mode"],
                                discount_amount=quantize_money(note_info["disc_amt"], currency=acc_ccy),
                                service_charge_amount=quantize_money(note_info["svc_amt"], currency=acc_ccy),
                                final_price=quantize_money(final_v if final_v is not None else ZERO, currency=acc_ccy),
                                original_currency=note_info["orig_ccy"],
                                original_amount=(
                                    quantize_money(note_info["orig_amt"], currency=note_info["orig_ccy"])
                                    if note_info["orig_amt"] is not None
                                    else None
                                ),
                                running_balance=quantize_money(run_bal_v, currency=acc_ccy) if run_bal_v is not None else None,
                                note=note_info["clean_note"],
                                component_type=note_info["component_type"],
                            )
                        )
                        rr += 3
                        continue
                    rr += 1

                anchor_r = total_row if total_row is not None else (r_hdr + 1)
                local_dt = _coerce_excel_date(ws.cell(anchor_r, 3).value) or _coerce_excel_date(ws.cell(r_hdr + 1, 3).value)
                local_tm = _coerce_excel_time(ws.cell(anchor_r + 1, 3).value) or _coerce_excel_time(ws.cell(r_hdr + 2, 3).value)
                country = str(ws.cell(anchor_r + 2, 3).value or ws.cell(r_hdr + 3, 3).value or "").strip()
                primary_cat = str(ws.cell(anchor_r, 5).value or (items[0].category if items else "")).strip()
                primary_sub = str(ws.cell(anchor_r + 1, 5).value or (items[0].subcategory if items else "")).strip()
                summary_desc = str(ws.cell(anchor_r, 6).value or blk["title"]).strip()
                gps = str(ws.cell(anchor_r, 9).value or "").strip() or None
                loc_name = str(ws.cell(anchor_r + 1, 9).value or "").strip() or None

                proof_cell = ws.cell(anchor_r, 10)
                proof_text = str(proof_cell.value or "").strip()
                proof_link = proof_cell.hyperlink.target if proof_cell.hyperlink else None
                proof_rel_from_root = _resolve_hyperlink_relative(workbook_path, proof_link, project_root)

                tx_type = _infer_tx_type(primary_cat, primary_sub, flow_direction)
                merchant: Optional[str] = None
                receipt_no: Optional[str] = None
                bank_ref: Optional[str] = None

                title_badge = str(ws.cell(r_title, 8).value or "")
                if "Merchant:" in title_badge:
                    merchant = title_badge.split("Merchant:", 1)[1].split("|")[0].strip() or None
                after_ref = str(ws.cell(r_after, 9).value or "")
                if after_ref.startswith("Ref:"):
                    bank_ref = after_ref[4:].strip() or None
                elif after_ref.startswith("Receipt:"):
                    receipt_no = after_ref[8:].strip() or None

                meta = (
                    _parse_meta_row(ws, evaluator, sheet_name, blk["meta_row"], currency=acc_ccy)
                    if blk["meta_row"] is not None
                    else {}
                )
                if meta.get("tx_type") in TRANSACTION_TYPES:
                    tx_type = meta["tx_type"]
                if meta.get("flow_direction") in ("outgoing", "incoming", "non_monetary"):
                    flow_direction = meta["flow_direction"]
                if meta.get("merchant") is not None:
                    merchant = meta["merchant"]
                if meta.get("receipt_no") is not None:
                    receipt_no = meta["receipt_no"]
                if meta.get("bank_ref") is not None:
                    bank_ref = meta["bank_ref"]

                obligations: List[ObligationRecord] = []
                for ob_d in _parse_block_obligations(ws, evaluator, sheet_name, blk):
                    ob_rec = ObligationRecord(
                        obligation_id=ob_d["obligation_id"],
                        obligation_type=ob_d["obligation_type"],
                        counterparty=ob_d["counterparty"],
                        currency=ob_d["currency"] or account.currency,
                        original_amount=ob_d["original_amount"],
                        status=ob_d["status"] or "UNRESOLVED",
                        summary_text=ob_d["summary_text"],
                        settlements=ob_d["settlements"],
                        forfeited_amount=ob_d["forfeited_amount"],
                        written_off_amount=ob_d["written_off_amount"],
                        due_date=ob_d["due_date"],
                        adjustments=ob_d["adjustments"],
                        due_date_history=ob_d["due_date_history"],
                        revised_original_amount=ob_d.get("revised_original_amount"),
                        disputed_amount=ob_d.get("disputed_amount", ZERO),
                        unearned_forecast_interest=ob_d.get("unearned_forecast_interest"),
                        rejected_claim_personal_cost=bool(ob_d.get("rejected_claim_personal_cost", False)),
                    )
                    ob_rec.refresh_status()
                    obligations.append(ob_rec)

                time_precision = str(meta.get("time_precision") or "exact")
                tr_start = meta.get("local_time_range_start")
                tr_end = meta.get("local_time_range_end")
                if local_dt is None:
                    raise ValueError(
                        f"Canonical Excel transaction '{tx_id}' in {workbook_path.name} sheet '{sheet_name}' "
                        f"is missing a valid date ({local_dt})."
                    )
                if time_precision == "exact" and local_tm is None:
                    raise ValueError(
                        f"Canonical Excel transaction '{tx_id}' in {workbook_path.name} sheet '{sheet_name}' "
                        f"is missing a valid time ({local_tm})."
                    )
                if time_precision == "time_range" and (tr_start is None or tr_end is None):
                    raise ValueError(
                        f"Canonical Excel transaction '{tx_id}' in {workbook_path.name} sheet '{sheet_name}' "
                        "has time_precision='time_range' without valid start/end bounds."
                    )
                if time_precision != "exact":
                    local_tm = None

                meta_appr_id = meta.get("appr_id")
                stored_historical = (
                    meta.get("is_canonical") is False
                    or "HISTORICAL (NON-CANONICAL)" in title_badge.upper()
                )
                if canonical_start_date is not None:
                    resolved_is_canonical: Optional[bool] = (
                        False if stored_historical else is_date_canonical(local_dt, canonical_start_date)
                    )
                elif stored_historical:
                    resolved_is_canonical = False
                elif meta.get("is_canonical") is True:
                    resolved_is_canonical = True
                else:
                    resolved_is_canonical = None
                records.append(
                    TransactionRecord(
                        transaction_id=tx_id,
                        account_id=account.account_id,
                        account_display_name=account.display_name,
                        currency=account.currency,
                        transaction_type=tx_type,
                        title=blk["title"],
                        summary_description=summary_desc,
                        primary_category=primary_cat,
                        primary_subcategory=primary_sub,
                        local_date=local_dt,
                        local_time=local_tm,
                        posting_date=meta.get("posting_date"),
                        time_precision=time_precision,
                        local_time_range_start=tr_start,
                        local_time_range_end=tr_end,
                        country=country,
                        income_cycle=cycle_heading,
                        items=items,
                        verified_total=verified_total,
                        balance_before=bal_before,
                        balance_after=bal_after,
                        local_timezone=meta.get("local_tz"),
                        utc_offset=meta.get("utc_off"),
                        bank_timestamp=meta.get("bank_ts"),
                        bank_timezone=meta.get("bank_tz"),
                        gps_coordinates=gps,
                        location_name=loc_name,
                        merchant=merchant,
                        receipt_number=receipt_no,
                        bank_reference=bank_ref,
                        bank_recipient_name=meta.get("bank_recipient_name"),
                        attribution_confirmed=bool(meta.get("attribution_confirmed", False)),
                        receipt_subtotal=meta.get("receipt_sub"),
                        receipt_tax_total=meta.get("receipt_tax"),
                        receipt_final_total=meta.get("receipt_final"),
                        receipt_rounding_adjustment=meta.get("receipt_rnd", ZERO),
                        bank_deduction=meta.get("bank_ded"),
                        tip_amount=meta.get("tip_amount"),
                        pending_hold_id=meta.get("pending_hold_id"),
                        pending_hold_final_capture=bool(meta.get("pending_hold_final_capture", True)),
                        late_capture_flag=bool(meta.get("late_capture_flag", False)),
                        purchase_currency=meta.get("purchase_ccy"),
                        purchase_amount=meta.get("purchase_amt"),
                        exchange_rate=meta.get("exch_rate"),
                        quoted_exchange_rate=meta.get("quoted_exchange_rate"),
                        fee_breakdown_status=meta.get("fee_breakdown_status"),
                        fx_difference_amount=meta.get("fx_difference_amount"),
                        fx_difference_currency=meta.get("fx_difference_currency"),
                        excess_refund_classification=meta.get("excess_refund_classification"),
                        refund_allocations=list(meta.get("refund_allocations") or []),
                        instruction_reference=meta.get("instruction_reference"),
                        cross_date_sweep=bool(meta.get("cross_date_sweep", False)),
                        dst_ambiguity_status=meta.get("dst_ambiguity_status"),
                        cancellation_policy=meta.get("cancellation_policy"),
                        shared_split_details=meta.get("shared_split_details"),
                        flow_direction=flow_direction,
                        counterparty_account_id=meta.get("cp_acc_id"),
                        counterparty_account_display=meta.get("cp_acc_disp"),
                        counterparty_currency=meta.get("cp_ccy"),
                        counterparty_amount=meta.get("cp_amt"),
                        event_leg_count=meta.get("event_leg_count"),
                        event_leg_role=meta.get("event_leg_role"),
                        event_account_ids=list(meta.get("event_account_ids") or []),
                        related_transaction_ids=list(meta.get("related_ids", [])),
                        obligations=obligations,
                        evidence=_parse_proof_labels_to_evidence(proof_text, proof_link),
                        html_proof_relative_path=proof_rel_from_root,
                        html_proof_sha256=meta.get("proof_sha"),
                        owner_approval=({"commit_approval_id": meta_appr_id} if meta_appr_id else {}),
                        is_canonical=resolved_is_canonical,
                    )
                )
    finally:
        if owns_wb:
            wb.close()

    return records, formula_res


def read_canonical_workbook_summary(
    workbook_path: Path,
    *,
    _preloaded: Optional[Tuple[openpyxl.Workbook, WorkbookFormulaEvaluator, FormulaValidationResult]] = None,
) -> Dict[str, Any]:
    owns_wb = _preloaded is None
    if owns_wb:
        wb = load_fast_canonical_workbook(workbook_path, data_only=False)
        evaluator = WorkbookFormulaEvaluator(wb)
        eval_res = evaluator.evaluate_all()
    else:
        wb, evaluator, eval_res = _preloaded

    sheets_out: List[Dict[str, Any]] = []
    try:
        for sheet_name in wb.sheetnames:
            ws = wb[sheet_name]
            blocks = find_transaction_blocks(ws)
            opening_val = evaluator.get_cell_value(sheet_name, "H4")
            tx_list: List[Dict[str, Any]] = []
            for blk in blocks:
                r_title = blk["start_row"]
                r_before = blk["bal_before_row"]
                r_after = blk["bal_after_row"]
                verified_amt = evaluator.get_cell_value(sheet_name, f"G{r_title}")
                bal_before = evaluator.get_cell_value(sheet_name, f"H{r_before}")
                bal_after = evaluator.get_cell_value(sheet_name, f"H{r_after}")

                total_row = None
                for rr in range(blk["header_row"] + 1, blk["end_row"] + 1):
                    if str(ws.cell(rr, 2).value or "").strip() == blk["tx_id"]:
                        total_row = rr
                        break

                tot_final = evaluator.get_cell_value(sheet_name, f"G{total_row}") if total_row else None
                tot_bal = evaluator.get_cell_value(sheet_name, f"H{total_row}") if total_row else None
                proof_cell = ws.cell(total_row, 10) if total_row else None

                tx_date_val = ws.cell(total_row, 3).value if total_row else None
                tx_time_val = ws.cell(total_row + 1, 3).value if total_row else None
                tx_country = ws.cell(total_row + 2, 3).value if total_row else None
                blk_meta = (
                    _parse_meta_row(ws, evaluator, sheet_name, blk["meta_row"])
                    if blk.get("meta_row") is not None
                    else {}
                )
                blk_tp = str(blk_meta.get("time_precision") or "exact")
                blk_tr_start = blk_meta.get("local_time_range_start")
                blk_tr_end = blk_meta.get("local_time_range_end")

                obs: List[Dict[str, Any]] = [
                    {
                        "obligation_id": ob_id,
                        "counterparty": ws.cell(ob_r, 3).value,
                        "status": ws.cell(ob_r, 4).value,
                        "original_amount": str(quantize_money(evaluator.get_cell_value(sheet_name, f"G{ob_r}"))),
                        "remaining_amount": str(quantize_money(evaluator.get_cell_value(sheet_name, f"H{ob_r}"))),
                        "settled_amount": str(quantize_money(evaluator.get_cell_value(sheet_name, f"I{ob_r}"))),
                    }
                    for ob_id, ob_r in blk["obligation_rows"]
                ]

                tx_list.append(
                    {
                        "tx_id": blk["tx_id"],
                        "title": blk["title"],
                        "start_row": r_title,
                        "end_row": blk["end_row"],
                        "verified_total": str(quantize_money(verified_amt)) if verified_amt is not None else None,
                        "calculated_total": str(quantize_money(tot_final)) if tot_final is not None else None,
                        "balance_before": str(quantize_money(bal_before)) if bal_before is not None else None,
                        "balance_after": str(quantize_money(bal_after)) if bal_after is not None else None,
                        "total_row_balance": str(quantize_money(tot_bal)) if tot_bal is not None else None,
                        "local_date": (
                            tx_date_val.strftime("%Y-%m-%d")
                            if isinstance(tx_date_val, (date, datetime))
                            else str(tx_date_val or "")
                        ),
                        "local_time": (
                            tx_time_val.strftime("%H:%M:%S")
                            if blk_tp == "exact" and isinstance(tx_time_val, (time, datetime))
                            else (None if blk_tp != "exact" else str(tx_time_val or ""))
                        ),
                        "time_precision": blk_tp,
                        "local_time_range_start": blk_tr_start.strftime("%H:%M:%S") if blk_tr_start else None,
                        "local_time_range_end": blk_tr_end.strftime("%H:%M:%S") if blk_tr_end else None,
                        "local_time_display": (
                            tx_time_val.strftime("%H:%M:%S")
                            if isinstance(tx_time_val, (time, datetime))
                            else str(tx_time_val or "")
                        ),
                        "country": str(tx_country or ""),
                        "proof_text": str(proof_cell.value or "") if proof_cell else "",
                        "proof_hyperlink": (
                            proof_cell.hyperlink.target if (proof_cell and proof_cell.hyperlink) else None
                        ),
                        "obligations": obs,
                    }
                )
            sheets_out.append(
                {
                    "sheet_name": sheet_name,
                    "opening_balance": str(quantize_money(opening_val)) if opening_val is not None else None,
                    "transactions": tx_list,
                }
            )
    finally:
        if owns_wb:
            wb.close()

    return {
        "workbook": str(workbook_path),
        "formula_validation": {
            "ok": eval_res.ok,
            "formula_count": eval_res.formula_count,
            "errors": eval_res.errors,
        },
        "sheets": sheets_out,
    }


def _extract_currency_from_num_format(num_fmt: Optional[str]) -> str:
    if not num_fmt:
        return ""
    m = re.search(r'"([A-Z]{3,5})"', str(num_fmt))
    return m.group(1).upper() if m else ""


def parse_master_workbook(
    master_path: Path,
    project_root: Optional[Path] = None,
    *,
    _preloaded: Optional[Tuple[openpyxl.Workbook, WorkbookFormulaEvaluator, FormulaValidationResult]] = None,
) -> Tuple[List[Dict[str, Any]], FormulaValidationResult]:
    """Read-only full financial parser for Master workbooks (handles mixed accounts & currencies)."""
    owns_wb = _preloaded is None
    if owns_wb:
        wb = load_fast_canonical_workbook(master_path, data_only=False)
        evaluator = WorkbookFormulaEvaluator(wb)
        formula_res = evaluator.evaluate_all()
    else:
        wb, evaluator, formula_res = _preloaded

    records: List[Dict[str, Any]] = []
    try:
        for sheet_name in wb.sheetnames:
            ws = wb[sheet_name]
            blocks = find_transaction_blocks(ws)
            if not blocks:
                continue
            cycle_heading = str(ws["B2"].value or "").strip()
            if not cycle_heading or "Uninitialized" in cycle_heading:
                cycle_heading = sheet_name

            for blk in blocks:
                tx_id = blk["tx_id"]
                r_title = blk["start_row"]
                r_before = blk["bal_before_row"]
                r_after = blk["bal_after_row"]
                r_hdr = blk["header_row"]
                end_r = blk["end_row"]

                currency = _extract_currency_from_num_format(ws.cell(r_title, 7).number_format)
                verified_raw = evaluator.get_cell_value(sheet_name, f"G{r_title}")
                bal_before_raw = evaluator.get_cell_value(sheet_name, f"H{r_before}")
                bal_after_raw = evaluator.get_cell_value(sheet_name, f"H{r_after}")
                verified_total = quantize_money(verified_raw if verified_raw is not None else ZERO, currency=currency)
                bal_before = quantize_money(bal_before_raw if bal_before_raw is not None else ZERO, currency=currency)
                bal_after = quantize_money(bal_after_raw if bal_after_raw is not None else bal_before, currency=currency)
                flow_direction = _infer_flow_from_formula(
                    ws.cell(r_after, 8).value,
                    balance_before=bal_before,
                    balance_after=bal_after,
                    verified_total=verified_total,
                )

                items: List[Dict[str, Any]] = []
                total_row: Optional[int] = None
                rr = r_hdr + 1
                while rr <= end_r:
                    b_val = str(ws.cell(rr, 2).value or "").strip()
                    if b_val == "META" or b_val.startswith("OB-") or b_val.startswith("↳"):
                        break
                    if b_val == tx_id:
                        total_row = rr
                        break
                    if ITEM_ID_RE.match(b_val):
                        r1, r2, r3 = rr, rr + 1, rr + 2
                        final_v = evaluator.get_cell_value(sheet_name, f"G{r1}")
                        pre_v = evaluator.get_cell_value(sheet_name, f"G{r2}")
                        tax_v = evaluator.get_cell_value(sheet_name, f"G{r3}")
                        run_bal_v = evaluator.get_cell_value(sheet_name, f"H{r1}")
                        item_link = ws.cell(r1, 10).hyperlink.target if ws.cell(r1, 10).hyperlink else None
                        items.append(
                            {
                                "item_id": b_val,
                                "description": str(ws.cell(r1, 6).value or "").strip(),
                                "category": str(ws.cell(r1, 5).value or "").strip(),
                                "subcategory": str(ws.cell(r2, 5).value or "").strip(),
                                "pre_tax_price": money_str(pre_v, currency=currency) if pre_v is not None else None,
                                "tax_amount": money_str(tax_v, currency=currency) if tax_v is not None else None,
                                "final_price": money_str(final_v if final_v is not None else ZERO, currency=currency),
                                "running_balance": money_str(run_bal_v, currency=currency) if run_bal_v is not None else None,
                                "proof_hyperlink": item_link,
                            }
                        )
                        rr += 3
                        continue
                    rr += 1

                anchor_r = total_row if total_row is not None else (r_hdr + 1)
                local_dt = _coerce_excel_date(ws.cell(anchor_r, 3).value)
                local_tm = _coerce_excel_time(ws.cell(anchor_r + 1, 3).value)
                country = str(ws.cell(anchor_r + 2, 3).value or "").strip()
                acc_display = str(ws.cell(anchor_r, 4).value or ws.cell(r_before, 9).value or "").strip()
                primary_cat = str(ws.cell(anchor_r, 5).value or "").strip()
                primary_sub = str(ws.cell(anchor_r + 1, 5).value or "").strip()
                summary_desc = str(ws.cell(anchor_r, 6).value or "").strip()
                tot_final = evaluator.get_cell_value(sheet_name, f"G{anchor_r}") if total_row else None
                tot_bal = evaluator.get_cell_value(sheet_name, f"H{anchor_r}") if total_row else None

                proof_cell = ws.cell(anchor_r, 10)
                proof_text = str(proof_cell.value or "").strip()
                proof_link = proof_cell.hyperlink.target if proof_cell.hyperlink else None
                proof_rel_root = _resolve_hyperlink_relative(master_path, proof_link, project_root)

                meta = (
                    _parse_meta_row(ws, evaluator, sheet_name, blk["meta_row"], currency=currency)
                    if blk.get("meta_row") is not None
                    else {}
                )
                tx_type = meta.get("tx_type") or ""
                if meta.get("flow_direction") is not None:
                    flow_direction = meta["flow_direction"]
                cp_amt = (
                    money_str(meta["cp_amt"], currency=meta.get("cp_ccy") or currency)
                    if meta.get("cp_amt") is not None
                    else None
                )

                obligations: List[Dict[str, Any]] = [
                    {
                        "obligation_id": ob_d["obligation_id"],
                        "obligation_type": ob_d["obligation_type"],
                        "counterparty": ob_d["counterparty"],
                        "currency": ob_d["currency"] or currency,
                        "status": ob_d["status"],
                        "due_date": ob_d["due_date"],
                        "original_amount": money_str(ob_d["original_amount"], currency=ob_d["currency"] or currency),
                        "settled_amount": money_str(ob_d["sum_repayments"], currency=ob_d["currency"] or currency),
                        "forfeited_amount": money_str(ob_d["forfeited_amount"], currency=ob_d["currency"] or currency),
                        "written_off_amount": money_str(ob_d["written_off_amount"], currency=ob_d["currency"] or currency),
                        "total_resolved_amount": money_str(ob_d["settled_total"], currency=ob_d["currency"] or currency),
                        "remaining_amount": money_str(ob_d["remaining_amount"], currency=ob_d["currency"] or currency),
                        "settlements": [
                            {
                                "settlement_tx_id": s.settlement_tx_id,
                                "local_date": s.local_date,
                                "amount": money_str(s.amount, currency=ob_d["currency"] or currency),
                            }
                            for s in ob_d["settlements"]
                        ],
                        "adjustments": [
                            {
                                "settlement_tx_id": a.settlement_tx_id,
                                "event_type": a.event_type,
                                "local_date": a.local_date,
                                "amount": money_str(a.amount, currency=ob_d["currency"] or currency),
                            }
                            for a in ob_d["adjustments"]
                        ],
                        "due_date_history": [d.to_dict() for d in ob_d["due_date_history"]],
                    }
                    for ob_d in _parse_block_obligations(ws, evaluator, sheet_name, blk)
                ]

                records.append(
                    {
                        "sheet_name": sheet_name,
                        "income_cycle": cycle_heading,
                        "tx_id": tx_id,
                        "title": blk["title"],
                        "account_display_name": acc_display,
                        "currency": currency,
                        "transaction_type": tx_type,
                        "flow_direction": flow_direction,
                        "local_date": local_dt.isoformat() if local_dt else "",
                        "local_time": (
                            local_tm.strftime("%H:%M:%S")
                            if meta.get("time_precision", "exact") == "exact" and local_tm is not None
                            else ""
                        ),
                        "time_precision": str(meta.get("time_precision") or "exact"),
                        "local_time_range_start": (
                            meta["local_time_range_start"].strftime("%H:%M:%S")
                            if meta.get("local_time_range_start") is not None
                            else None
                        ),
                        "local_time_range_end": (
                            meta["local_time_range_end"].strftime("%H:%M:%S")
                            if meta.get("local_time_range_end") is not None
                            else None
                        ),
                        "country": country,
                        "primary_category": primary_cat,
                        "primary_subcategory": primary_sub,
                        "summary_description": summary_desc,
                        "verified_total": money_str(verified_total, currency=currency),
                        "calculated_total": money_str(tot_final, currency=currency) if tot_final is not None else None,
                        "balance_before": money_str(bal_before, currency=currency),
                        "balance_after": money_str(bal_after, currency=currency),
                        "total_row_balance": money_str(tot_bal, currency=currency) if tot_bal is not None else None,
                        "items": items,
                        "obligations": obligations,
                        "related_transaction_ids": list(meta.get("related_ids", [])),
                        "counterparty_account_id": meta.get("cp_acc_id"),
                        "counterparty_amount": cp_amt,
                        "counterparty_currency": meta.get("cp_ccy"),
                        "proof_text": proof_text,
                        "proof_hyperlink": proof_link,
                        "html_proof_relative_path": proof_rel_root,
                    }
                )
    finally:
        if owns_wb:
            wb.close()
    return records, formula_res


def verify_workbook_block_formula_semantics(
    workbook_path: Path,
    *,
    is_master: bool = False,
    _preloaded: Optional[Tuple[openpyxl.Workbook, WorkbookFormulaEvaluator, FormulaValidationResult]] = None,
) -> Dict[str, Any]:
    """Read-only semantic accounting verification of Excel formulas and running-balance continuity."""
    owns_wb = _preloaded is None
    if owns_wb:
        wb = load_fast_canonical_workbook(workbook_path, data_only=False)
        evaluator = WorkbookFormulaEvaluator(wb)
        eval_res = evaluator.evaluate_all()
    else:
        wb, evaluator, eval_res = _preloaded

    errors: List[str] = list(eval_res.errors)
    by_tx_id: Dict[str, List[str]] = {}

    def _add_tx_err(tid: str, msg: str) -> None:
        errors.append(msg)
        by_tx_id.setdefault(tid, []).append(msg)

    try:
        prev_sheet_closing: Optional[Decimal] = None
        prev_sheet_name: Optional[str] = None
        for sheet_name in wb.sheetnames:
            ws = wb[sheet_name]
            blocks = find_transaction_blocks(ws)
            sheet_ccy = _extract_currency_from_num_format(ws["H4"].number_format) if not is_master else None
            opening_raw = evaluator.get_cell_value(sheet_name, "H4") if not is_master else None
            opening_dec: Optional[Decimal] = (
                quantize_money(opening_raw, currency=sheet_ccy) if (not is_master and opening_raw is not None) else None
            )
            if not is_master and prev_sheet_closing is not None and opening_dec is not None:
                if opening_dec != prev_sheet_closing:
                    errors.append(
                        f"Balance continuity broken across sheets in {workbook_path.name}: "
                        f"sheet '{prev_sheet_name}' closed at {money_str(prev_sheet_closing, currency=sheet_ccy)}, "
                        f"but sheet '{sheet_name}' opens at {money_str(opening_dec, currency=sheet_ccy)}."
                    )
            if not blocks:
                if not is_master and opening_dec is not None:
                    prev_sheet_closing = opening_dec
                    prev_sheet_name = sheet_name
                continue

            prev_bal_after: Optional[Decimal] = opening_dec

            for blk in blocks:
                tid = blk["tx_id"]
                r_title = blk["start_row"]
                r_before = blk["bal_before_row"]
                r_after = blk["bal_after_row"]
                r_hdr = blk["header_row"]
                end_r = blk["end_row"]

                blk_ccy = _extract_currency_from_num_format(ws.cell(r_title, 7).number_format) or sheet_ccy
                z_blk = quantize_money(ZERO, currency=blk_ccy)
                v_amt = quantize_money(evaluator.get_cell_value(sheet_name, f"G{r_title}") or ZERO, currency=blk_ccy)
                b_bef_raw = evaluator.get_cell_value(sheet_name, f"H{r_before}")
                b_aft_raw = evaluator.get_cell_value(sheet_name, f"H{r_after}")
                if b_bef_raw is None or b_aft_raw is None:
                    _add_tx_err(tid, f"Tx {tid} ({sheet_name}): Missing Balance Before or Balance After value.")
                    continue
                b_bef = quantize_money(b_bef_raw, currency=blk_ccy)
                b_aft = quantize_money(b_aft_raw, currency=blk_ccy)

                if not is_master and prev_bal_after is not None and b_bef != prev_bal_after:
                    _add_tx_err(
                        tid,
                        f"Tx {tid} ({sheet_name}): Balance continuity broken — expected balance_before "
                        f"{money_str(prev_bal_after, currency=blk_ccy)} (from prior tx/opening), found {money_str(b_bef, currency=blk_ccy)}.",
                    )
                prev_bal_after = b_aft

                meta = (
                    _parse_meta_row(ws, evaluator, sheet_name, blk["meta_row"], currency=blk_ccy)
                    if blk.get("meta_row") is not None
                    else {}
                )
                flow = meta.get("flow_direction") or _infer_flow_from_formula(
                    ws.cell(r_after, 8).value,
                    balance_before=b_bef,
                    balance_after=b_aft,
                    verified_total=v_amt,
                )
                rnd_adj = quantize_money(meta.get("receipt_rnd", ZERO), currency=blk_ccy)

                expected_aft = (
                    quantize_money(b_bef - v_amt, currency=blk_ccy)
                    if flow == "outgoing"
                    else (quantize_money(b_bef + v_amt, currency=blk_ccy) if flow == "incoming" else b_bef)
                )
                if b_aft != expected_aft:
                    _add_tx_err(
                        tid,
                        f"Tx {tid} ({sheet_name}): Heading Balance After ({money_str(b_aft, currency=blk_ccy)}) != "
                        f"independently calculated Balance After ({money_str(expected_aft, currency=blk_ccy)}) for flow='{flow}'.",
                    )

                running = b_bef
                item_final_sum = z_blk
                item_pre_sum = z_blk
                item_tax_sum = z_blk
                total_row: Optional[int] = None
                rr = r_hdr + 1
                while rr <= end_r:
                    b_val = str(ws.cell(rr, 2).value or "").strip()
                    if b_val == "META" or b_val.startswith("OB-") or b_val.startswith("↳"):
                        break
                    if b_val == tid:
                        total_row = rr
                        break
                    if ITEM_ID_RE.match(b_val):
                        r1, r2, r3 = rr, rr + 1, rr + 2
                        f_val = quantize_money(evaluator.get_cell_value(sheet_name, f"G{r1}") or ZERO, currency=blk_ccy)
                        pre_raw = evaluator.get_cell_value(sheet_name, f"G{r2}")
                        tax_raw = evaluator.get_cell_value(sheet_name, f"G{r3}")
                        run_raw = evaluator.get_cell_value(sheet_name, f"H{r1}")

                        note_info = _parse_item_note(str(ws.cell(r2, 6).value or ""), "exclusive")
                        disc_v = quantize_money(note_info["disc_amt"], currency=blk_ccy)
                        svc_v = quantize_money(note_info["svc_amt"], currency=blk_ccy)

                        if pre_raw is not None:
                            pre_d = quantize_money(pre_raw, currency=blk_ccy)
                            tax_d = quantize_money(tax_raw, currency=blk_ccy) if tax_raw is not None else z_blk
                            item_pre_sum += pre_d
                            if tax_raw is not None:
                                item_tax_sum += tax_d
                            exp_item_final = quantize_money(pre_d + tax_d - disc_v + svc_v, currency=blk_ccy)
                            if f_val != exp_item_final:
                                _add_tx_err(
                                    tid,
                                    f"Tx {tid} item {b_val} ({sheet_name}): Final price ({money_str(f_val, currency=blk_ccy)}) != "
                                    f"pre_tax({money_str(pre_d, currency=blk_ccy)}) + tax({money_str(tax_d, currency=blk_ccy)}) "
                                    f"- disc({money_str(disc_v, currency=blk_ccy)}) + svc({money_str(svc_v, currency=blk_ccy)}) = {money_str(exp_item_final, currency=blk_ccy)}.",
                                )

                        comp_sign = _item_cash_contribution_sign(note_info.get("component_type"))
                        if comp_sign == 1:
                            item_final_sum += f_val
                            if flow == "outgoing":
                                running = quantize_money(running - f_val, currency=blk_ccy)
                            elif flow == "incoming":
                                running = quantize_money(running + f_val, currency=blk_ccy)
                        elif comp_sign == -1:
                            item_final_sum -= f_val
                            if flow == "outgoing":
                                running = quantize_money(running + f_val, currency=blk_ccy)
                            elif flow == "incoming":
                                running = quantize_money(running - f_val, currency=blk_ccy)

                        if run_raw is None or quantize_money(run_raw, currency=blk_ccy) != running:
                            _add_tx_err(
                                tid,
                                f"Tx {tid} item {b_val} ({sheet_name}): Running balance "
                                f"({run_raw}) != expected running balance ({money_str(running, currency=blk_ccy)}).",
                            )
                        rr += 3
                        continue
                    rr += 1

                if total_row is None:
                    _add_tx_err(tid, f"Tx {tid} ({sheet_name}): Missing bottom total row.")
                else:
                    tot_final_v = quantize_money(evaluator.get_cell_value(sheet_name, f"G{total_row}") or ZERO, currency=blk_ccy)
                    tot_pre_v = quantize_money(evaluator.get_cell_value(sheet_name, f"G{total_row + 1}") or ZERO, currency=blk_ccy)
                    tot_tax_v = quantize_money(evaluator.get_cell_value(sheet_name, f"G{total_row + 2}") or ZERO, currency=blk_ccy)
                    tot_bal_raw = evaluator.get_cell_value(sheet_name, f"H{total_row}")

                    exp_tot_final = quantize_money(item_final_sum + rnd_adj, currency=blk_ccy)
                    if tot_final_v != exp_tot_final:
                        _add_tx_err(
                            tid,
                            f"Tx {tid} ({sheet_name}): Total row final ({money_str(tot_final_v, currency=blk_ccy)}) != "
                            f"sum of items + rounding ({money_str(exp_tot_final, currency=blk_ccy)}).",
                        )
                    if tot_final_v != v_amt:
                        _add_tx_err(
                            tid,
                            f"Tx {tid} ({sheet_name}): Total row final ({money_str(tot_final_v, currency=blk_ccy)}) != "
                            f"heading verified total ({money_str(v_amt, currency=blk_ccy)}).",
                        )
                    if tot_pre_v != quantize_money(item_pre_sum, currency=blk_ccy):
                        _add_tx_err(
                            tid,
                            f"Tx {tid} ({sheet_name}): Total row pre-tax subtotal ({money_str(tot_pre_v, currency=blk_ccy)}) != "
                            f"sum of item pre-tax prices ({money_str(item_pre_sum, currency=blk_ccy)}).",
                        )
                    if tot_tax_v != quantize_money(item_tax_sum, currency=blk_ccy):
                        _add_tx_err(
                            tid,
                            f"Tx {tid} ({sheet_name}): Total row tax ({money_str(tot_tax_v, currency=blk_ccy)}) != "
                            f"sum of item taxes ({money_str(item_tax_sum, currency=blk_ccy)}).",
                        )
                    if tot_bal_raw is None or quantize_money(tot_bal_raw, currency=blk_ccy) != b_aft:
                        _add_tx_err(
                            tid,
                            f"Tx {tid} ({sheet_name}): Total row balance ({tot_bal_raw}) != "
                            f"heading Balance After ({money_str(b_aft, currency=blk_ccy)}).",
                        )
                    if rnd_adj == ZERO and running != b_aft:
                        _add_tx_err(
                            tid,
                            f"Tx {tid} ({sheet_name}): Last item running balance ({money_str(running, currency=blk_ccy)}) != "
                            f"heading Balance After ({money_str(b_aft, currency=blk_ccy)}).",
                        )

                for ob_id, ob_r in blk["obligation_rows"]:
                    ob_ccy = _extract_currency_from_num_format(ws.cell(ob_r, 7).number_format) or blk_ccy
                    z_ob = quantize_money(ZERO, currency=ob_ccy)
                    orig_v = quantize_money(evaluator.get_cell_value(sheet_name, f"G{ob_r}") or ZERO, currency=ob_ccy)
                    rem_v = quantize_money(evaluator.get_cell_value(sheet_name, f"H{ob_r}") or ZERO, currency=ob_ccy)
                    set_v = quantize_money(evaluator.get_cell_value(sheet_name, f"I{ob_r}") or ZERO, currency=ob_ccy)
                    status = str(ws.cell(ob_r, 4).value or "").strip().upper()
                    seen_sub_events: set[Tuple[str, str]] = set()
                    sr_chk = ob_r + 1
                    while sr_chk <= end_r:
                        sb_chk = str(ws.cell(sr_chk, 2).value or "").strip()
                        if not sb_chk.startswith("↳"):
                            break
                        ev_k = _parse_obligation_subrow_event_type(sb_chk)
                        m_stx_chk = REP_TX_RE.search(sb_chk)
                        stx_chk = m_stx_chk.group(1) if m_stx_chk else sb_chk.lstrip("↳").strip()
                        if stx_chk:
                            ev_sig = (ev_k, normalize_tx_id(stx_chk))
                            if ev_sig in seen_sub_events:
                                _add_tx_err(
                                    tid,
                                    f"Tx {tid} obligation {ob_id}: Duplicate/replayed {ev_k} sub-row for Tx {stx_chk}.",
                                )
                            else:
                                seen_sub_events.add(ev_sig)
                        raw_c3 = ws.cell(sr_chk, 3).value
                        s_dt_chk = _coerce_excel_date(raw_c3)
                        if s_dt_chk is None and isinstance(raw_c3, str):
                            c3_toks = raw_c3.strip().split()
                            if c3_toks:
                                s_dt_chk = _coerce_excel_date(c3_toks[0])
                        if s_dt_chk is None:
                            _add_tx_err(
                                tid,
                                f"Tx {tid} obligation {ob_id}: {ev_k} sub-row '{sb_chk}' is missing a valid local date.",
                            )
                        sr_chk += 1
                    if status in ("TREAT", "NO REPAYMENT REQUIRED"):
                        if rem_v != z_ob:
                            _add_tx_err(
                                tid,
                                f"Tx {tid} obligation {ob_id}: TREAT obligation has non-zero remaining ({money_str(rem_v, currency=ob_ccy)}).",
                            )
                    else:
                        exp_rem = max(z_ob, quantize_money(orig_v - set_v, currency=ob_ccy))
                        if rem_v != exp_rem:
                            _add_tx_err(
                                tid,
                                f"Tx {tid} obligation {ob_id}: Remaining ({money_str(rem_v, currency=ob_ccy)}) != max(0, {money_str(orig_v, currency=ob_ccy)} - {money_str(set_v, currency=ob_ccy)}) = {money_str(exp_rem, currency=ob_ccy)}.",
                            )
                        if status in ("RESOLVED", "FORFEITED", "WRITTEN OFF", "FORFEITED / WRITTEN OFF") and rem_v != z_ob:
                            _add_tx_err(
                                tid,
                                f"Tx {tid} obligation {ob_id}: Marked {status} but remaining is {money_str(rem_v, currency=ob_ccy)}.",
                            )
                        if status == "UNRESOLVED" and set_v > z_ob:
                            _add_tx_err(
                                tid,
                                f"Tx {tid} obligation {ob_id}: Marked UNRESOLVED but settled amount is {money_str(set_v, currency=ob_ccy)}.",
                            )
            if not is_master and prev_bal_after is not None:
                prev_sheet_closing = prev_bal_after
                prev_sheet_name = sheet_name
    finally:
        if owns_wb:
            wb.close()

    return {"ok": len(errors) == 0, "errors": errors, "by_tx_id": by_tx_id}


def compute_workbook_financial_digest(
    workbook_path: Path,
    *,
    _preloaded: Optional[Tuple[openpyxl.Workbook, WorkbookFormulaEvaluator]] = None,
) -> str:
    """Compute a deterministic SHA-256 digest of a workbook's pure financial & formula content,
    excluding volatile timestamps and ZIP archive metadata (Audit Round 2 Section 8).
    """
    owns_wb = _preloaded is None
    if owns_wb:
        wb = load_fast_canonical_workbook(workbook_path, data_only=False)
        evaluator = WorkbookFormulaEvaluator(wb)
    else:
        wb, evaluator = _preloaded
    payload: List[Dict[str, Any]] = []
    try:
        for sheet_name in wb.sheetnames:
            ws = wb[sheet_name]
            rows_data: List[List[Any]] = []
            max_r = ws.max_row
            max_c = min(ws.max_column, 12)
            for r in range(1, max_r + 1):
                row_vals: List[Any] = []
                non_empty = False
                for c in range(1, max_c + 1):
                    cell = ws.cell(r, c)
                    v = cell.value
                    link = cell.hyperlink.target if cell.hyperlink else None
                    if isinstance(v, (date, datetime, time)):
                        v_norm: Any = v.isoformat()
                    elif isinstance(v, Decimal):
                        v_norm = str(v)
                    elif isinstance(v, float):
                        v_norm = f"{v:.6f}"
                    else:
                        v_norm = v
                    eval_v = None
                    if cell.data_type == "f" and isinstance(v, str) and v.startswith("="):
                        ev = evaluator.get_cell_value(sheet_name, cell.coordinate)
                        eval_v = str(ev) if ev is not None else None
                    if v_norm is not None or link is not None:
                        non_empty = True
                    row_vals.append([v_norm, eval_v, link, cell.number_format if v_norm is not None else None])
                if non_empty:
                    rows_data.append([r, row_vals])
            payload.append({"sheet": sheet_name, "rows": rows_data})
    finally:
        if owns_wb:
            wb.close()
    encoded = json.dumps(payload, sort_keys=True, separators=(",", ":"), ensure_ascii=False).encode("utf-8")
    return hashlib.sha256(encoded).hexdigest()
