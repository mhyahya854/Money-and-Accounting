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
from openpyxl.utils import get_column_letter

from .constants import (
    CANONICAL_START_DATE,
    CONNECTOR_BORDER_COLOR,
    COUNTRY_TEXT_COLOR,
    EVIDENCE_TYPES,
    LINK_TEXT_COLOR,
    SETTLEMENT_COLORS,
    TABLE_THEMES,
    TRANSACTION_TYPES,
)
from .formula_eval import FormulaValidationResult, WorkbookFormulaEvaluator, validate_workbook_formulas
from .models import (
    AccountRecord,
    EvidenceItem,
    ObligationRecord,
    SettlementPaymentRecord,
    TransactionItem,
    TransactionRecord,
    ValidationReport,
)
from .money import ZERO, currency_number_format, quantize_money, to_decimal
from .numbering import assign_item_ids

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
OB_AMT_RE = re.compile(r"([0-9,]+\.\d{2})\s+([A-Z]{3,5})")


_DETERMINISTIC_XLSX_DT = datetime(2026, 12, 21, 0, 0, 0)
_DETERMINISTIC_ZIP_DT = (2026, 12, 21, 0, 0, 0)


def _normalize_xlsx_zip_deterministically(src_xlsx: Path, dst_xlsx: Path) -> None:
    """Rewrite `.xlsx` ZIP entries with deterministic sorted order & fixed timestamps so identical
    financial workbooks produce deterministic output without incidental ZIP/clock variance.
    """
    with zipfile.ZipFile(src_xlsx, "r") as zin:
        entries = sorted(zin.infolist(), key=lambda info: info.filename)
        with zipfile.ZipFile(dst_xlsx, "w", compression=zipfile.ZIP_DEFLATED) as zout:
            for info in entries:
                raw = zin.read(info.filename)
                if info.filename == "docProps/core.xml":
                    try:
                        xml_txt = raw.decode("utf-8")
                        xml_txt = re.sub(
                            r"(<dcterms:(?:created|modified)[^>]*>)[^<]*(</dcterms:(?:created|modified)>)",
                            r"\g<1>2026-12-21T00:00:00Z\g<2>",
                            xml_txt,
                        )
                        raw = xml_txt.encode("utf-8")
                    except Exception:
                        pass
                zi = zipfile.ZipInfo(filename=info.filename, date_time=_DETERMINISTIC_ZIP_DT)
                zi.compress_type = zipfile.ZIP_DEFLATED
                zi.external_attr = 0o644 << 16
                zout.writestr(zi, raw)


def atomic_save_workbook(wb: openpyxl.Workbook, target_path: Path) -> None:
    """Save an OpenPyXL workbook deterministically & atomically via sibling temp file + `os.replace()`."""
    target_path.parent.mkdir(parents=True, exist_ok=True)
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
        wb.save(raw_path)
        _normalize_xlsx_zip_deterministically(raw_path, tmp_path)
        raw_path.unlink(missing_ok=True)
        os.replace(str(tmp_path), str(target_path))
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


def sanitize_sheet_title(name: str) -> str:
    cleaned = re.sub(r"[:\\/?*\[\]]", "-", name.strip())
    if not cleaned:
        cleaned = "Cycle"
    return cleaned[:31]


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
    year: int,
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
    c2 = ws["B2"]
    c2.value = cycle_title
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
            bal_cell.value = float(quantize_money(opening_balance))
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


def create_blank_account_workbook(
    target_path: Path,
    year: int = 2026,
    account_display: str = "[Account Name]",
    currency: str = "MYR",
    cycle_title: str = "[Income Cycle — Uninitialized]",
    opening_balance: Optional[Decimal] = None,
) -> Path:
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = sanitize_sheet_title("Uninitialized Cycle" if "Uninitialized" in cycle_title else cycle_title)
    _setup_sheet_layout(
        ws=ws,
        year=year,
        cycle_title=cycle_title,
        account_display=account_display,
        currency=currency,
        opening_balance=opening_balance,
        is_master=False,
    )
    atomic_save_workbook(wb, target_path)
    return target_path


def create_blank_master_workbook(
    target_path: Path,
    year: int = 2026,
    cycle_title: str = "[Income Cycle — Uninitialized]",
) -> Path:
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = sanitize_sheet_title("Uninitialized Cycle" if "Uninitialized" in cycle_title else cycle_title)
    _setup_sheet_layout(
        ws=ws,
        year=year,
        cycle_title=cycle_title,
        account_display="All Accounts",
        currency="",
        is_master=True,
    )
    atomic_save_workbook(wb, target_path)
    return target_path


def create_transaction_template_workbook(target_path: Path) -> Path:
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Income Cycle Template"
    _setup_sheet_layout(
        ws=ws,
        year=2026,
        cycle_title="[Income Cycle Dates — Confirmed by Owner]",
        account_display="[Account Name]",
        currency="MYR",
        opening_balance=None,
        is_master=False,
    )

    theme = TABLE_THEMES["outgoing"]
    thin = Side(style="thin", color=theme["border"])
    border = Border(left=thin, right=thin, top=thin, bottom=thin)

    r = 7
    ws.merge_cells(start_row=r, start_column=2, end_row=r, end_column=6)
    ws.cell(r, 2, "TRANSACTION [ID] — [TRANSACTION TITLE]").font = Font(
        name="Calibri", size=11, bold=True, color=theme["title_text"]
    )
    ws.cell(r, 7, 0.00).number_format = currency_number_format("MYR")
    ws.merge_cells(start_row=r, start_column=8, end_row=r, end_column=10)
    ws.cell(r, 8, "[Verified Total]").font = Font(name="Calibri", size=9, italic=True, color="546E7A")
    for c in range(2, 11):
        ws.cell(r, c).fill = PatternFill("solid", fgColor=theme["title_fill"])
        ws.cell(r, c).border = border

    ws.merge_cells(start_row=r + 1, start_column=2, end_row=r + 1, end_column=7)
    ws.cell(r + 1, 2, "Balance Before Transaction").font = Font(name="Calibri", size=10, bold=True)
    ws.cell(r + 1, 8, "=H4").number_format = currency_number_format("MYR")
    for c in range(2, 11):
        ws.cell(r + 1, c).fill = PatternFill("solid", fgColor=theme["heading_fill"])
        ws.cell(r + 1, c).border = border

    ws.merge_cells(start_row=r + 2, start_column=2, end_row=r + 2, end_column=7)
    ws.cell(r + 2, 2, "Balance After Transaction").font = Font(name="Calibri", size=10, bold=True)
    ws.cell(r + 2, 8, f"=H{r + 1}-G{r}").number_format = currency_number_format("MYR")
    for c in range(2, 11):
        ws.cell(r + 2, c).fill = PatternFill("solid", fgColor=theme["heading_fill"])
        ws.cell(r + 2, c).border = border

    hdr_row = r + 3
    for offset, label in enumerate(COLUMN_HEADERS):
        cell = ws.cell(hdr_row, 2 + offset, label)
        cell.font = Font(name="Calibri", size=10, bold=True, color=theme["title_text"])
        cell.fill = PatternFill("solid", fgColor=theme["col_header_fill"])
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.border = border

    ir = hdr_row + 1
    ws.cell(ir, 2, "[ID].01")
    ws.cell(ir, 3, "[Date: dd/mm/yyyy]")
    ws.cell(ir + 1, 3, "[Time: h:mm AM/PM]")
    ws.cell(ir + 2, 3, "[Country]")
    ws.cell(ir, 4, "[Account]")
    ws.cell(ir, 5, "[Main Category]")
    ws.cell(ir + 1, 5, "[Subcategory]")
    ws.cell(ir, 6, "[Product Name, Brand, Size]")
    ws.cell(ir, 7, f"=G{ir + 1}+G{ir + 2}").number_format = currency_number_format("MYR")
    ws.cell(ir + 1, 7, 0.00).number_format = currency_number_format("MYR")
    ws.cell(ir + 2, 7, 0.00).number_format = currency_number_format("MYR")
    ws.cell(ir, 8, f"=H{r + 1}-G{ir}").number_format = currency_number_format("MYR")
    ws.cell(ir, 9, "[GPS Coordinates]")
    ws.cell(ir + 1, 9, "[Location Name]")
    ws.cell(ir, 10, "[Receipt, Bank Screenshot, SMS]")
    for rr in range(ir, ir + 3):
        for cc in range(2, 11):
            ws.cell(rr, cc).fill = PatternFill("solid", fgColor=theme["body_fill"])
            ws.cell(rr, cc).border = border

    tr = ir + 3
    ws.cell(tr, 2, "[ID]").font = Font(name="Calibri", size=10, bold=True)
    ws.cell(tr, 6, "[Total description]").font = Font(name="Calibri", size=10, bold=True)
    ws.cell(tr, 7, f"=SUM(G{ir})").number_format = currency_number_format("MYR")
    ws.cell(tr, 7).font = Font(name="Calibri", size=10, bold=True)
    ws.cell(tr + 1, 7, f"=SUM(G{ir + 1})").number_format = currency_number_format("MYR")
    ws.cell(tr + 1, 7).font = Font(name="Calibri", size=10, bold=True)
    ws.cell(tr + 2, 7, f"=SUM(G{ir + 2})").number_format = currency_number_format("MYR")
    ws.cell(tr + 2, 7).font = Font(name="Calibri", size=10, bold=True)
    ws.cell(tr, 8, f"=H{ir}").number_format = currency_number_format("MYR")
    ws.cell(tr, 8).font = Font(name="Calibri", size=10, bold=True)
    for rr in range(tr, tr + 3):
        for cc in range(2, 11):
            ws.cell(rr, cc).fill = PatternFill("solid", fgColor=theme["total_fill"])
            ws.cell(rr, cc).border = border

    atomic_save_workbook(wb, target_path)
    return target_path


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
    sheet_name = sanitize_sheet_title(cycle_title)
    if sheet_name in wb.sheetnames:
        ws = wb[sheet_name]
        if not is_master and opening_balance is not None and ws["H4"].value is None:
            ws["H4"].value = float(quantize_money(opening_balance))
            ws["H4"].number_format = currency_number_format(currency)
        return ws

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

    carry_formula: Optional[str] = None
    if not is_master and carry_from_sheet and carry_from_sheet in wb.sheetnames:
        prev_ws = wb[carry_from_sheet]
        prev_blocks = find_transaction_blocks(prev_ws)
        if prev_blocks:
            last_bal_row = prev_blocks[-1]["bal_after_row"]
            carry_formula = f"={quote_sheet_name(carry_from_sheet)}!H{last_bal_row}"
        else:
            carry_formula = f"={quote_sheet_name(carry_from_sheet)}!H4"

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
    workbook_path: Path, cycle_title: Optional[str] = None
) -> Tuple[Optional[Decimal], Optional[str], Optional[int]]:
    if not workbook_path.exists():
        return None, None, None
    wb = openpyxl.load_workbook(workbook_path, data_only=False)
    evaluator = WorkbookFormulaEvaluator(wb)

    target_sheet = None
    if cycle_title:
        s_name = sanitize_sheet_title(cycle_title)
        if s_name in wb.sheetnames:
            target_sheet = s_name
    if target_sheet is None:
        target_sheet = wb.sheetnames[-1]

    ws = wb[target_sheet]
    blocks = find_transaction_blocks(ws)
    if blocks:
        last_row = blocks[-1]["bal_after_row"]
        val = evaluator.get_cell_value(target_sheet, f"H{last_row}")
        return (quantize_money(val) if val is not None else None), target_sheet, last_row

    h4 = evaluator.get_cell_value(target_sheet, "H4")
    return (quantize_money(h4) if h4 is not None else None), target_sheet, 4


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

    calc_final_sum = ZERO
    calc_pretax_sum = ZERO
    calc_tax_sum = ZERO
    calc_orig_fx_sum = ZERO
    has_any_pretax = False
    has_any_tax = False
    has_all_orig_fx = True

    is_fx = bool(
        tx.purchase_currency
        and tx.purchase_currency.strip().upper() != tx.currency.strip().upper()
    )

    running = quantize_money(tx.balance_before)

    for item in tx.items:
        final_p = quantize_money(item.final_price)
        if final_p < ZERO:
            report.add_error(f"Item {item.item_id} ({item.description}) has negative final price: {final_p}")

        if item.original_amount is not None:
            calc_orig_fx_sum += quantize_money(item.original_amount)
        else:
            has_all_orig_fx = False

        if item.pre_tax_price is not None:
            has_any_pretax = True
            pre_p = quantize_money(item.pre_tax_price)
            calc_pretax_sum += pre_p
            if item.tax_amount is not None:
                has_any_tax = True
                tax_p = quantize_money(item.tax_amount)
                calc_tax_sum += tax_p
                expected_final = quantize_money(
                    pre_p + tax_p - quantize_money(item.discount_amount) + quantize_money(item.service_charge_amount)
                )
                if expected_final != final_p:
                    report.add_error(
                        f"Item {item.item_id} math mismatch: pre_tax({pre_p}) + tax({tax_p}) "
                        f"- discount({item.discount_amount}) + service({item.service_charge_amount}) "
                        f"= {expected_final}, expected final_price {final_p}."
                    )
            else:
                expected_final = quantize_money(
                    pre_p - quantize_money(item.discount_amount) + quantize_money(item.service_charge_amount)
                )
                if expected_final != final_p:
                    report.add_error(
                        f"Item {item.item_id} math mismatch (unknown tax): base({expected_final}) != final({final_p})."
                    )

        calc_final_sum += final_p
        if tx.flow_direction == "outgoing":
            running = quantize_money(running - final_p)
        elif tx.flow_direction == "incoming":
            running = quantize_money(running + final_p)
        item.running_balance = running

    calc_final_sum = quantize_money(calc_final_sum)
    calc_pretax_sum = quantize_money(calc_pretax_sum)
    calc_tax_sum = quantize_money(calc_tax_sum)
    calc_orig_fx_sum = quantize_money(calc_orig_fx_sum)

    verified_total = quantize_money(tx.verified_total)
    expected_total = quantize_money(calc_final_sum + quantize_money(tx.receipt_rounding_adjustment))

    # 1. Calculated final total vs actual account-currency verified movement
    if expected_total != verified_total:
        report.add_error(
            f"Calculated final total ({expected_total}) != verified account movement ({verified_total})."
        )

    # 2. Independent receipt subtotal comparison (same currency)
    if tx.receipt_subtotal is not None and has_any_pretax and not is_fx:
        expected_sub = quantize_money(tx.receipt_subtotal)
        if calc_pretax_sum != expected_sub:
            report.add_error(
                f"Calculated item subtotal ({calc_pretax_sum}) != independent receipt subtotal ({expected_sub})."
            )

    # 3. Independent receipt tax comparison (same currency)
    if tx.receipt_tax_total is not None and not is_fx:
        expected_tax = quantize_money(tx.receipt_tax_total)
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
        exp_rec_final = quantize_money(tx.receipt_final_total)
        if is_fx:
            # Foreign-currency purchase: check merchant-currency items sum to receipt_final_total
            # WITHOUT incorrectly requiring merchant currency == account currency!
            if has_all_orig_fx and calc_orig_fx_sum != exp_rec_final:
                report.add_error(
                    f"Foreign-currency item sum ({calc_orig_fx_sum} {tx.purchase_currency}) != "
                    f"independent receipt final total ({exp_rec_final} {tx.purchase_currency})."
                )
            if tx.purchase_amount is not None and quantize_money(tx.purchase_amount) != exp_rec_final:
                report.add_error(
                    f"Foreign purchase_amount ({tx.purchase_amount}) != receipt_final_total ({exp_rec_final})."
                )
        else:
            if expected_total != exp_rec_final:
                report.add_error(
                    f"Calculated final total ({expected_total} {tx.currency}) != "
                    f"independent receipt final total ({exp_rec_final} {tx.currency})."
                )

    # 5. Independent bank deduction comparison
    if tx.flow_direction != "non_monetary" and tx.bank_deduction is not None:
        bank_dec = quantize_money(tx.bank_deduction)
        if bank_dec != verified_total:
            report.add_error(
                f"Independent bank deduction ({bank_dec} {tx.currency}) != "
                f"verified account movement ({verified_total} {tx.currency})."
            )
        if not is_fx and tx.receipt_final_total is not None:
            if bank_dec != quantize_money(tx.receipt_final_total):
                report.add_error(
                    f"Independent bank deduction ({bank_dec} {tx.currency}) != "
                    f"independent receipt final total ({quantize_money(tx.receipt_final_total)} {tx.currency})."
                )

    # 6. Running balance vs Balance After Transaction
    if tx.flow_direction == "outgoing":
        expected_after = quantize_money(tx.balance_before - verified_total)
    elif tx.flow_direction == "incoming":
        expected_after = quantize_money(tx.balance_before + verified_total)
    else:
        expected_after = quantize_money(tx.balance_before)

    if quantize_money(tx.balance_after) != expected_after:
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
        "receipt_subtotal": str(quantize_money(tx.receipt_subtotal)) if tx.receipt_subtotal is not None else None,
        "receipt_tax_total": str(quantize_money(tx.receipt_tax_total)) if tx.receipt_tax_total is not None else None,
        "receipt_final_total": str(quantize_money(tx.receipt_final_total)) if tx.receipt_final_total is not None else None,
        "bank_deduction": str(quantize_money(tx.bank_deduction)) if tx.bank_deduction is not None else None,
        "actual_account_deduction": str(verified_total),
        "is_foreign_currency": is_fx,
        "balance_before": str(quantize_money(tx.balance_before)),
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
    return " | ".join(parts) if parts else None


def append_transaction_to_sheet(
    ws,
    tx: TransactionRecord,
    proof_hyperlink: Optional[str] = None,
    balance_before_formula_override: Optional[str] = None,
    is_master: bool = False,
    prev_balance_override: Optional[Decimal] = None,
) -> Dict[str, Any]:
    assign_item_ids(tx.transaction_id, tx.items)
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

    theme = TABLE_THEMES.get(tx.table_theme, TABLE_THEMES["outgoing"])
    curr_fmt = currency_number_format(tx.currency)

    thin = Side(style="thin", color=theme["border"])
    med = Side(style="medium", color=theme["border"])
    cell_border = Border(left=thin, right=thin, top=thin, bottom=thin)
    top_border = Border(left=thin, right=thin, top=med, bottom=thin)
    total_top_border = Border(left=thin, right=thin, top=med, bottom=thin)
    total_bot_border = Border(left=thin, right=thin, top=thin, bottom=med)

    title_fill = PatternFill("solid", fgColor=theme["title_fill"])
    heading_fill = PatternFill("solid", fgColor=theme["heading_fill"])
    col_hdr_fill = PatternFill("solid", fgColor=theme["col_header_fill"])
    body_fill = PatternFill("solid", fgColor=theme["body_fill"])
    total_fill = PatternFill("solid", fgColor=theme["total_fill"])

    # --- 3 Heading Rows ---
    r_title = start_row
    r_before = start_row + 1
    r_after = start_row + 2

    ws.merge_cells(start_row=r_title, start_column=2, end_row=r_title, end_column=6)
    t_cell = ws.cell(r_title, 2, f"TRANSACTION {tx.transaction_id} — {tx.title.upper()}")
    t_cell.font = Font(name="Calibri", size=11, bold=True, color=theme["title_text"])
    t_cell.alignment = Alignment(horizontal="left", vertical="center")

    amt_cell = ws.cell(r_title, 7, float(quantize_money(tx.verified_total)))
    amt_cell.number_format = curr_fmt
    amt_cell.font = Font(name="Calibri", size=11, bold=True, color=theme["title_text"])
    amt_cell.alignment = Alignment(horizontal="right", vertical="center")

    ws.merge_cells(start_row=r_title, start_column=8, end_row=r_title, end_column=10)
    meta_parts: List[str] = []
    if not tx.is_canonical:
        meta_parts.append("HISTORICAL (NON-CANONICAL)")
    if tx.purchase_currency and tx.purchase_currency.upper() != tx.currency.upper() and tx.purchase_amount is not None:
        rate_txt = f" @ {tx.exchange_rate}" if tx.exchange_rate else ""
        meta_parts.append(
            f"FX: {quantize_money(tx.purchase_amount):.2f} {tx.purchase_currency.upper()}{rate_txt}"
        )
    if tx.table_theme == "transfer" and tx.counterparty_account_display:
        arrow = "→" if tx.flow_direction == "outgoing" else "←"
        meta_parts.append(f"Transfer {arrow} {tx.counterparty_account_display}")
    elif tx.flow_direction == "non_monetary":
        meta_parts.append("Non-Monetary (No Account Balance Change)")
    if tx.merchant:
        meta_parts.append(f"Merchant: {tx.merchant}")
    meta_cell = ws.cell(r_title, 8, " | ".join(meta_parts))
    meta_cell.font = Font(name="Calibri", size=9, italic=True, color=theme["title_text"])
    meta_cell.alignment = Alignment(horizontal="right", vertical="center")

    for c in range(2, 11):
        ws.cell(r_title, c).fill = title_fill
        ws.cell(r_title, c).border = top_border
    ws.row_dimensions[r_title].height = 23

    ws.merge_cells(start_row=r_before, start_column=2, end_row=r_before, end_column=7)
    b_lbl = ws.cell(r_before, 2, "Balance Before Transaction")
    b_lbl.font = Font(name="Calibri", size=10, bold=True, color="102A43")
    b_lbl.alignment = Alignment(horizontal="left", vertical="center")

    b_cell = ws.cell(r_before, 8)
    if balance_before_formula_override:
        b_cell.value = balance_before_formula_override
    elif is_master:
        bal_val = prev_balance_override if prev_balance_override is not None else tx.balance_before
        b_cell.value = float(quantize_money(bal_val))
    else:
        b_cell.value = prev_bal_ref
    b_cell.number_format = curr_fmt
    b_cell.font = Font(name="Calibri", size=10, bold=True, color="102A43")
    b_cell.alignment = Alignment(horizontal="right", vertical="center")

    ws.merge_cells(start_row=r_before, start_column=9, end_row=r_before, end_column=10)
    ws.cell(r_before, 9, tx.account_display_name).font = Font(name="Calibri", size=9, color="486581")
    ws.cell(r_before, 9).alignment = Alignment(horizontal="right", vertical="center")

    for c in range(2, 11):
        ws.cell(r_before, c).fill = heading_fill
        ws.cell(r_before, c).border = cell_border
    ws.row_dimensions[r_before].height = 20

    ws.merge_cells(start_row=r_after, start_column=2, end_row=r_after, end_column=7)
    a_lbl = ws.cell(r_after, 2, "Balance After Transaction")
    a_lbl.font = Font(name="Calibri", size=10, bold=True, color="102A43")
    a_lbl.alignment = Alignment(horizontal="left", vertical="center")

    a_cell = ws.cell(r_after, 8)
    if tx.flow_direction == "outgoing":
        a_cell.value = f"=H{r_before}-G{r_title}"
    elif tx.flow_direction == "incoming":
        a_cell.value = f"=H{r_before}+G{r_title}"
    else:
        a_cell.value = f"=H{r_before}"
    a_cell.number_format = curr_fmt
    a_cell.font = Font(name="Calibri", size=10, bold=True, color="102A43")
    a_cell.alignment = Alignment(horizontal="right", vertical="center")

    ws.merge_cells(start_row=r_after, start_column=9, end_row=r_after, end_column=10)
    ref_note = (
        f"Ref: {tx.bank_reference}"
        if tx.bank_reference
        else (f"Receipt: {tx.receipt_number}" if tx.receipt_number else "")
    )
    ws.cell(r_after, 9, ref_note).font = Font(name="Calibri", size=9, color="486581")
    ws.cell(r_after, 9).alignment = Alignment(horizontal="right", vertical="center")

    for c in range(2, 11):
        ws.cell(r_after, c).fill = heading_fill
        ws.cell(r_after, c).border = cell_border
    ws.row_dimensions[r_after].height = 20

    # --- Column Header Row ---
    r_hdr = start_row + 3
    headers = list(COLUMN_HEADERS)
    headers[5] = _price_header_label(tx)
    for idx, text in enumerate(headers):
        col = 2 + idx
        c = ws.cell(r_hdr, col, text)
        c.font = Font(name="Calibri", size=10, bold=True, color=theme["title_text"])
        c.fill = col_hdr_fill
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        c.border = cell_border
    ws.row_dimensions[r_hdr].height = 22

    # --- Individual 3-Row Item Blocks ---
    item_first_rows: List[int] = []
    item_pretax_rows: List[int] = []
    item_tax_rows: List[int] = []

    curr_row = r_hdr + 1
    proof_text = tx.proof_display_text

    transfer_amt_fill = None
    if tx.table_theme == "transfer":
        if tx.flow_direction == "incoming":
            transfer_amt_fill = PatternFill("solid", fgColor="E6F4EA")
        elif tx.flow_direction == "outgoing":
            transfer_amt_fill = PatternFill("solid", fgColor="FBE9E7")

    for item_idx, item in enumerate(tx.items):
        r1 = curr_row
        r2 = curr_row + 1
        r3 = curr_row + 2
        item_first_rows.append(r1)
        item_pretax_rows.append(r2)
        item_tax_rows.append(r3)

        ws.cell(r1, 2, item.item_id).alignment = Alignment(horizontal="center", vertical="center")
        ws.cell(r1, 2).font = Font(name="Calibri", size=10, color="102A43")

        d_cell = ws.cell(r1, 3, tx.local_date)
        d_cell.number_format = DATE_FMT
        d_cell.alignment = Alignment(horizontal="center", vertical="center")
        d_cell.font = Font(name="Calibri", size=10, color="102A43")

        ws.cell(r1, 4, tx.account_display_name).alignment = Alignment(horizontal="left", vertical="center")
        ws.cell(r1, 4).font = Font(name="Calibri", size=10, color="102A43")

        ws.cell(r1, 5, item.category).alignment = Alignment(horizontal="left", vertical="center")
        ws.cell(r1, 5).font = Font(name="Calibri", size=10, color="102A43")

        ws.cell(r1, 6, item.description).alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
        ws.cell(r1, 6).font = Font(name="Calibri", size=10, color="102A43")

        p_final = ws.cell(r1, 7)
        p_pre = ws.cell(r2, 7)
        p_tax = ws.cell(r3, 7)

        if item.pre_tax_price is not None:
            p_pre.value = float(quantize_money(item.pre_tax_price))
            p_pre.number_format = curr_fmt
            if item.tax_amount is not None:
                p_tax.value = float(quantize_money(item.tax_amount))
                p_tax.number_format = curr_fmt
                expr = f"=G{r2}+G{r3}"
            else:
                p_tax.value = None
                expr = f"=G{r2}"
            if item.discount_amount > ZERO:
                expr += f"-{quantize_money(item.discount_amount):.2f}"
            if item.service_charge_amount > ZERO:
                expr += f"+{quantize_money(item.service_charge_amount):.2f}"
            p_final.value = expr
        else:
            p_final.value = float(quantize_money(item.final_price))

        p_final.number_format = curr_fmt
        p_final.font = Font(name="Calibri", size=10, color="102A43")
        p_final.alignment = Alignment(horizontal="right", vertical="center")
        p_pre.font = Font(name="Calibri", size=9, color="486581")
        p_pre.alignment = Alignment(horizontal="right", vertical="center")
        p_tax.font = Font(name="Calibri", size=9, color="486581")
        p_tax.alignment = Alignment(horizontal="right", vertical="center")

        bal_c = ws.cell(r1, 8)
        prev_h = f"H{r_before}" if item_idx == 0 else f"H{item_first_rows[item_idx - 1]}"
        if tx.flow_direction == "outgoing":
            bal_c.value = f"={prev_h}-G{r1}"
        elif tx.flow_direction == "incoming":
            bal_c.value = f"={prev_h}+G{r1}"
        else:
            bal_c.value = f"={prev_h}"
        bal_c.number_format = curr_fmt
        bal_c.font = Font(name="Calibri", size=10, color="102A43")
        bal_c.alignment = Alignment(horizontal="right", vertical="center")

        ws.cell(r1, 9, tx.gps_coordinates or "").alignment = Alignment(horizontal="left", vertical="center")
        ws.cell(r1, 9).font = Font(name="Calibri", size=9, color="334E68")
        ws.cell(r2, 9, tx.location_name or "").alignment = Alignment(horizontal="left", vertical="center")
        ws.cell(r2, 9).font = Font(name="Calibri", size=9, color="486581")

        proof_c = ws.cell(r1, 10, proof_text)
        proof_c.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
        if proof_hyperlink and proof_text:
            proof_c.hyperlink = proof_hyperlink
            proof_c.font = Font(name="Calibri", size=9, color=LINK_TEXT_COLOR, underline="single")
        else:
            proof_c.font = Font(name="Calibri", size=9, color="486581")

        t_c = ws.cell(r2, 3, tx.local_time)
        t_c.number_format = TIME_FMT
        t_c.alignment = Alignment(horizontal="center", vertical="center")
        t_c.font = Font(name="Calibri", size=9, color="334E68")

        ws.cell(r2, 5, item.subcategory).alignment = Alignment(horizontal="left", vertical="center")
        ws.cell(r2, 5).font = Font(name="Calibri", size=9, color="486581")

        sec_note = _item_secondary_note(tx, item)
        if sec_note:
            ws.cell(r2, 6, sec_note).font = Font(name="Calibri", size=8, italic=True, color="627D98")
            ws.cell(r2, 6).alignment = Alignment(horizontal="left", vertical="center")

        country_c = ws.cell(r3, 3, tx.country)
        country_c.font = Font(name="Calibri", size=10, bold=True, color=COUNTRY_TEXT_COLOR)
        country_c.alignment = Alignment(horizontal="center", vertical="center")

        for rr in (r1, r2, r3):
            ws.row_dimensions[rr].height = 19 if rr == r1 else 17
            for cc in range(2, 11):
                cell = ws.cell(rr, cc)
                cell.fill = body_fill
                side_top = thin if rr == r1 else Side(style=None)
                side_bot = thin if rr == r3 else Side(style=None)
                cell.border = Border(left=thin, right=thin, top=side_top, bottom=side_bot)
            if transfer_amt_fill and rr == r1:
                ws.cell(rr, 7).fill = transfer_amt_fill

        curr_row += 3

    # --- Bold 3-Row Transaction Total Block at Bottom ---
    tr1 = curr_row
    tr2 = curr_row + 1
    tr3 = curr_row + 2

    ws.cell(tr1, 2, tx.transaction_id).alignment = Alignment(horizontal="center", vertical="center")
    ws.cell(tr1, 2).font = Font(name="Calibri", size=10, bold=True, color=theme["title_text"])

    td = ws.cell(tr1, 3, tx.local_date)
    td.number_format = DATE_FMT
    td.font = Font(name="Calibri", size=10, bold=True, color="102A43")
    td.alignment = Alignment(horizontal="center", vertical="center")

    tt = ws.cell(tr2, 3, tx.local_time)
    tt.number_format = TIME_FMT
    tt.font = Font(name="Calibri", size=9, bold=True, color="334E68")
    tt.alignment = Alignment(horizontal="center", vertical="center")

    tc = ws.cell(tr3, 3, tx.country)
    tc.font = Font(name="Calibri", size=10, bold=True, color=COUNTRY_TEXT_COLOR)
    tc.alignment = Alignment(horizontal="center", vertical="center")

    ws.cell(tr1, 4, tx.account_display_name).font = Font(name="Calibri", size=10, bold=True, color="102A43")
    ws.cell(tr1, 4).alignment = Alignment(horizontal="left", vertical="center")

    ws.cell(tr1, 5, tx.primary_category).font = Font(name="Calibri", size=10, bold=True, color="102A43")
    ws.cell(tr2, 5, tx.primary_subcategory).font = Font(name="Calibri", size=9, bold=True, color="486581")

    ws.cell(tr1, 6, tx.summary_description).font = Font(name="Calibri", size=10, bold=True, color=theme["title_text"])
    ws.cell(tr1, 6).alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
    if tx.receipt_rounding_adjustment != ZERO:
        ws.cell(
            tr2, 6, f"Receipt rounding adjustment: {quantize_money(tx.receipt_rounding_adjustment):+.2f} {tx.currency}"
        ).font = Font(name="Calibri", size=8, italic=True, color="627D98")

    final_refs = ",".join(f"G{r}" for r in item_first_rows)
    pre_refs = ",".join(f"G{r}" for r in item_pretax_rows)
    tax_refs = ",".join(f"G{r}" for r in item_tax_rows)

    tot_final_formula = f"=SUM({final_refs})"
    if tx.receipt_rounding_adjustment != ZERO:
        sign = "+" if tx.receipt_rounding_adjustment > ZERO else ""
        tot_final_formula += f"{sign}{quantize_money(tx.receipt_rounding_adjustment):.2f}"

    tf = ws.cell(tr1, 7, tot_final_formula)
    tf.number_format = curr_fmt
    tf.font = Font(name="Calibri", size=10, bold=True, color=theme["title_text"])
    tf.alignment = Alignment(horizontal="right", vertical="center")

    tp = ws.cell(tr2, 7, f"=SUM({pre_refs})")
    tp.number_format = curr_fmt
    tp.font = Font(name="Calibri", size=9, bold=True, color="334E68")
    tp.alignment = Alignment(horizontal="right", vertical="center")

    txc = ws.cell(tr3, 7, f"=SUM({tax_refs})")
    txc.number_format = curr_fmt
    txc.font = Font(name="Calibri", size=9, bold=True, color="334E68")
    txc.alignment = Alignment(horizontal="right", vertical="center")

    tb = ws.cell(tr1, 8)
    tb.value = f"=H{item_first_rows[-1]}" if tx.receipt_rounding_adjustment == ZERO else f"=H{r_after}"
    tb.number_format = curr_fmt
    tb.font = Font(name="Calibri", size=10, bold=True, color=theme["title_text"])
    tb.alignment = Alignment(horizontal="right", vertical="center")

    ws.cell(tr1, 9, tx.gps_coordinates or "").font = Font(name="Calibri", size=9, color="334E68")
    ws.cell(tr2, 9, tx.location_name or "").font = Font(name="Calibri", size=9, color="486581")

    tp_cell = ws.cell(tr1, 10, proof_text)
    tp_cell.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
    if proof_hyperlink and proof_text:
        tp_cell.hyperlink = proof_hyperlink
        tp_cell.font = Font(name="Calibri", size=9, bold=True, color=LINK_TEXT_COLOR, underline="single")
    else:
        tp_cell.font = Font(name="Calibri", size=9, bold=True, color="486581")

    for rr in (tr1, tr2, tr3):
        ws.row_dimensions[rr].height = 20 if rr == tr1 else 18
        for cc in range(2, 11):
            c = ws.cell(rr, cc)
            c.fill = total_fill
            if rr == tr1:
                c.border = total_top_border
            elif rr == tr3:
                c.border = total_bot_border
            else:
                c.border = Border(left=thin, right=thin)

    # --- Compact Structured Supplementary META Row (Audit #2 — makes Excel 100% self-sufficient) ---
    mr = tr3 + 1
    meta_fill = PatternFill("solid", fgColor="F1F5F9")
    meta_font = Font(name="Calibri", size=8, italic=True, color="486581")
    meta_border = Border(left=thin, right=thin, top=thin, bottom=thin)

    ws.cell(mr, 2, "META").alignment = Alignment(horizontal="center", vertical="center")
    ws.cell(mr, 3, f"type:{tx.transaction_type}").alignment = Alignment(horizontal="center", vertical="center")
    ws.cell(mr, 4, f"flow:{tx.flow_direction}").alignment = Alignment(horizontal="center", vertical="center")
    rel_str = ",".join(tx.related_transaction_ids) if tx.related_transaction_ids else ""
    ws.cell(mr, 5, f"related:{rel_str}" if rel_str else f"canonical:{'yes' if tx.is_canonical else 'no'}")

    f_meta_parts: List[str] = []
    if tx.merchant:
        f_meta_parts.append(f"merchant={tx.merchant}")
    if tx.receipt_number:
        f_meta_parts.append(f"receipt_no={tx.receipt_number}")
    if tx.bank_reference:
        f_meta_parts.append(f"bank_ref={tx.bank_reference}")
    if tx.purchase_currency and tx.purchase_amount is not None:
        rate_s = f"@{tx.exchange_rate}" if tx.exchange_rate else ""
        f_meta_parts.append(f"fx={quantize_money(tx.purchase_amount):.2f} {tx.purchase_currency}{rate_s}")
    ws.cell(mr, 6, " | ".join(f_meta_parts))

    # Independent receipt final total (Col G) & independent bank deduction (Col H) stored numerically!
    if tx.receipt_final_total is not None:
        rg = ws.cell(mr, 7, float(quantize_money(tx.receipt_final_total)))
        rg.number_format = currency_number_format(tx.purchase_currency or tx.currency)
        rg.alignment = Alignment(horizontal="right", vertical="center")
    if tx.bank_deduction is not None:
        rh = ws.cell(mr, 8, float(quantize_money(tx.bank_deduction)))
        rh.number_format = curr_fmt
        rh.alignment = Alignment(horizontal="right", vertical="center")

    i_parts: List[str] = []
    if tx.receipt_subtotal is not None:
        i_parts.append(f"sub={quantize_money(tx.receipt_subtotal):.2f}")
    if tx.receipt_tax_total is not None:
        i_parts.append(f"tax={quantize_money(tx.receipt_tax_total):.2f}")
    if tx.receipt_rounding_adjustment != ZERO:
        i_parts.append(f"rnd={quantize_money(tx.receipt_rounding_adjustment):.2f}")
    ws.cell(mr, 9, " | ".join(i_parts))

    j_parts: List[str] = []
    if tx.counterparty_account_id:
        cp_amt_s = f"{quantize_money(tx.counterparty_amount):.2f}" if tx.counterparty_amount is not None else ""
        j_parts.append(f"cp={tx.counterparty_account_id}|{tx.counterparty_account_display or ''}|{cp_amt_s}|{tx.counterparty_currency or ''}")
    if tx.local_timezone:
        j_parts.append(f"tz={tx.local_timezone}")
    if tx.utc_offset:
        j_parts.append(f"utc={tx.utc_offset}")
    if tx.bank_timestamp:
        j_parts.append(f"bank_ts={tx.bank_timestamp}")
    if tx.bank_timezone:
        j_parts.append(f"bank_tz={tx.bank_timezone}")
    if tx.owner_approval and tx.owner_approval.get("commit_approval_id"):
        j_parts.append(f"appr={tx.owner_approval['commit_approval_id']}")
    ws.cell(mr, 10, " ; ".join(j_parts))

    for cc in range(2, 11):
        cell = ws.cell(mr, cc)
        cell.fill = meta_fill
        cell.font = meta_font
        cell.border = meta_border
        if cc in (3, 4, 5, 6, 9, 10):
            cell.alignment = Alignment(
                horizontal="left" if cc in (5, 6, 9, 10) else "center",
                vertical="center",
                shrink_to_fit=True,
            )
    ws.row_dimensions[mr].height = 16

    end_row = mr

    # --- Supplementary Settlement / Obligation Rows ---
    obligation_row_map: Dict[str, int] = {}
    if tx.obligations:
        ob_cursor = mr + 1
        for ob in tx.obligations:
            ob.refresh_status()
            ob_row = ob_cursor
            obligation_row_map[ob.obligation_id] = ob_row
            ob_cursor = _write_obligation_block(ws, ob_row, ob)
            end_row = ob_cursor - 1

    ws.row_dimensions[end_row + 1].height = 12
    ws.row_dimensions[end_row + 2].height = 12

    return {
        "tx_id": tx.transaction_id,
        "start_row": start_row,
        "bal_before_row": r_before,
        "bal_after_row": r_after,
        "header_row": r_hdr,
        "item_first_rows": item_first_rows,
        "total_row": tr1,
        "meta_row": mr,
        "end_row": end_row,
        "obligation_rows": obligation_row_map,
    }


def _write_obligation_block(ws, start_row: int, ob: ObligationRecord) -> int:
    ob.refresh_status()
    palette = SETTLEMENT_COLORS.get(ob.status, SETTLEMENT_COLORS["UNRESOLVED"])
    fill = PatternFill("solid", fgColor=palette["fill"])
    sub_fill = PatternFill("solid", fgColor="FAFBFD")
    side = Side(style="thin", color=palette["border"])
    border = Border(left=side, right=side, top=side, bottom=side)
    curr_fmt = currency_number_format(ob.currency)

    r = start_row
    ws.cell(r, 2, ob.obligation_id).font = Font(name="Calibri", size=9, bold=True, color=palette["text"])
    ws.cell(r, 2).alignment = Alignment(horizontal="center", vertical="center")

    ws.cell(r, 3, f"{ob.counterparty} [{ob.obligation_type}]").font = Font(
        name="Calibri", size=9, bold=True, color=palette["text"]
    )
    ws.cell(r, 3).alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

    ws.cell(r, 4, ob.status).font = Font(name="Calibri", size=9, bold=True, color=palette["text"])
    ws.cell(r, 4).alignment = Alignment(horizontal="center", vertical="center")

    ws.merge_cells(start_row=r, start_column=5, end_row=r, end_column=6)
    ws.cell(r, 5, ob.render_status_text()).font = Font(name="Calibri", size=9, bold=True, color=palette["text"])
    ws.cell(r, 5).alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)

    g_c = ws.cell(r, 7, float(quantize_money(ob.original_amount)))
    g_c.number_format = curr_fmt
    g_c.font = Font(name="Calibri", size=9, bold=True, color=palette["text"])
    g_c.alignment = Alignment(horizontal="right", vertical="center")

    settled_c = ws.cell(r, 9)
    n_rep = len(ob.settlements)
    adj_loss = quantize_money(ob.forfeited_amount + ob.written_off_amount)
    if n_rep > 0:
        first_rep = r + 1
        last_rep = r + n_rep
        if adj_loss > ZERO:
            settled_c.value = f"=SUM(I{first_rep}:I{last_rep})+{adj_loss:.2f}"
        else:
            settled_c.value = f"=SUM(I{first_rep}:I{last_rep})"
    else:
        settled_c.value = float(adj_loss)
    settled_c.number_format = curr_fmt
    settled_c.font = Font(name="Calibri", size=9, bold=True, color=palette["text"])
    settled_c.alignment = Alignment(horizontal="right", vertical="center")

    rem_c = ws.cell(r, 8)
    rem_c.value = 0.00 if ob.status in ("TREAT", "NO REPAYMENT REQUIRED") else f"=MAX(0,G{r}-I{r})"
    rem_c.number_format = curr_fmt
    rem_c.font = Font(name="Calibri", size=9, bold=True, color=palette["text"])
    rem_c.alignment = Alignment(horizontal="right", vertical="center")

    ref_cell = ws.cell(r, 10)
    if ob.settlements:
        tx_refs = ", ".join(f"Tx {s.settlement_tx_id}" for s in ob.settlements)
        ref_cell.value = f"Settled via {tx_refs}"
        last_s = ob.settlements[-1]
        if last_s.target_workbook_rel and last_s.target_sheet:
            ref_cell.hyperlink = f"{last_s.target_workbook_rel}#{quote_sheet_name(last_s.target_sheet)}!B1"
            ref_cell.font = Font(name="Calibri", size=9, color=LINK_TEXT_COLOR, underline="single")
        elif last_s.target_sheet:
            ref_cell.hyperlink = f"#{quote_sheet_name(last_s.target_sheet)}!B1"
            ref_cell.font = Font(name="Calibri", size=9, color=LINK_TEXT_COLOR, underline="single")
        else:
            ref_cell.font = Font(name="Calibri", size=9, color=palette["text"])
    else:
        ref_cell.value = (
            "No repayments yet" if ob.status not in ("TREAT", "FORFEITED", "WRITTEN OFF") else ob.status
        )
        ref_cell.font = Font(name="Calibri", size=9, italic=True, color=palette["text"])
    ref_cell.alignment = Alignment(horizontal="left", vertical="center")

    for cc in range(2, 11):
        ws.cell(r, cc).fill = fill
        ws.cell(r, cc).border = border
    ws.row_dimensions[r].height = 24

    next_r = r + 1
    for s in ob.settlements:
        ws.cell(next_r, 2, f"↳ Tx {s.settlement_tx_id}").font = Font(name="Calibri", size=9, color="334E68")
        ws.cell(next_r, 2).alignment = Alignment(horizontal="center", vertical="center")
        ws.cell(next_r, 3, f"{s.local_date} {s.local_time}".strip()).font = Font(
            name="Calibri", size=8, color="486581"
        )
        ws.cell(next_r, 3).alignment = Alignment(horizontal="center", vertical="center")
        ws.cell(next_r, 4, s.country).font = Font(name="Calibri", size=8, bold=True, color=COUNTRY_TEXT_COLOR)
        ws.cell(next_r, 4).alignment = Alignment(horizontal="center", vertical="center")
        ws.merge_cells(start_row=next_r, start_column=5, end_row=next_r, end_column=8)
        desc = s.note or f"Settlement payment via Transaction {s.settlement_tx_id}"
        ws.cell(next_r, 5, desc).font = Font(name="Calibri", size=8, color="334E68")
        ws.cell(next_r, 5).alignment = Alignment(horizontal="left", vertical="center")

        amt_c = ws.cell(next_r, 9, float(quantize_money(s.amount)))
        amt_c.number_format = curr_fmt
        amt_c.font = Font(name="Calibri", size=9, bold=True, color="1B5E20")
        amt_c.alignment = Alignment(horizontal="right", vertical="center")

        lnk_c = ws.cell(next_r, 10, f"Tx {s.settlement_tx_id}")
        if s.target_workbook_rel and s.target_sheet:
            lnk_c.hyperlink = f"{s.target_workbook_rel}#{quote_sheet_name(s.target_sheet)}!B1"
            lnk_c.font = Font(name="Calibri", size=8, color=LINK_TEXT_COLOR, underline="single")
        elif s.target_sheet:
            lnk_c.hyperlink = f"#{quote_sheet_name(s.target_sheet)}!B1"
            lnk_c.font = Font(name="Calibri", size=8, color=LINK_TEXT_COLOR, underline="single")
        else:
            lnk_c.font = Font(name="Calibri", size=8, color="486581")

        for cc in range(2, 11):
            ws.cell(next_r, cc).fill = sub_fill
            ws.cell(next_r, cc).border = border
        ws.row_dimensions[next_r].height = 17
        next_r += 1

    return next_r


def draw_visual_connections(
    ws,
    relationship_groups: List[List[str]],
) -> None:
    """Draw native Excel cell borders in Column A connecting related transactions."""
    blocks = find_transaction_blocks(ws)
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
    sheet_name = sanitize_sheet_title(cycle_title)
    existing_idx = None
    if sheet_name in wb.sheetnames:
        existing_idx = wb.sheetnames.index(sheet_name)
        del wb[sheet_name]

    carry_formula: Optional[str] = None
    if not is_master and carry_from_sheet and carry_from_sheet in wb.sheetnames:
        prev_ws = wb[carry_from_sheet]
        prev_blocks = find_transaction_blocks(prev_ws)
        if prev_blocks:
            carry_formula = f"={quote_sheet_name(carry_from_sheet)}!H{prev_blocks[-1]['bal_after_row']}"
        else:
            carry_formula = f"={quote_sheet_name(carry_from_sheet)}!H4"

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
    for tx in transactions:
        key = (tx.transaction_id, tx.account_id)
        prev_override = (
            master_balance_overrides.get(key) if master_balance_overrides else None
        )
        append_transaction_to_sheet(
            ws=ws,
            tx=tx,
            proof_hyperlink=proof_hyperlinks.get(tx.transaction_id),
            is_master=is_master,
            prev_balance_override=prev_override,
        )
        linked = set(tx.related_transaction_ids)
        for ob in tx.obligations:
            for s in ob.settlements:
                linked.add(s.settlement_tx_id)
        if linked:
            rel_groups.append([tx.transaction_id, *sorted(linked)])

    if rel_groups:
        draw_visual_connections(ws, rel_groups)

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


def _infer_flow_from_formula(formula_val: Any) -> str:
    if isinstance(formula_val, str) and formula_val.startswith("="):
        expr = formula_val.replace(" ", "")
        if "-" in expr:
            return "outgoing"
        if "+" in expr:
            return "incoming"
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


def parse_canonical_workbook(
    workbook_path: Path,
    account: AccountRecord,
    project_root: Optional[Path] = None,
) -> Tuple[List[TransactionRecord], FormulaValidationResult]:
    """Parse ALL canonical financial transactions directly from an account's `.xlsx` workbook.

    Works completely independently of JSON sidecars — including manually hand-authored
    canonical Excel transactions with or without a `META` row.
    """
    # Fast read-only pre-check: skip heavy XML stylesheet parsing on blank/empty workbooks
    has_tx_blocks = False
    has_formula_or_err = False
    ro_wb = openpyxl.load_workbook(workbook_path, data_only=False, read_only=True)
    try:
        for sn in ro_wb.sheetnames:
            rws = ro_wb[sn]
            for r_vals in rws.iter_rows(min_row=1, max_col=10, values_only=True):
                b_val = r_vals[1] if len(r_vals) > 1 else None
                if isinstance(b_val, str) and b_val.strip().startswith("TRANSACTION "):
                    has_tx_blocks = True
                    break
                for v in r_vals:
                    if isinstance(v, str) and (v.startswith("=") or v.strip().startswith("#")):
                        has_formula_or_err = True
            if has_tx_blocks:
                break
    finally:
        ro_wb.close()

    if not has_tx_blocks and not has_formula_or_err:
        return [], FormulaValidationResult(ok=True, formula_count=0)

    wb = openpyxl.load_workbook(workbook_path, data_only=False)
    evaluator = WorkbookFormulaEvaluator(wb)
    formula_res = evaluator.evaluate_all()

    records: List[TransactionRecord] = []

    for sheet_name in wb.sheetnames:
        ws = wb[sheet_name]
        blocks = find_transaction_blocks(ws)
        if not blocks:
            continue

        # Read full income cycle title from Row 2 heading (falls back to sheet_name)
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

            verified_amt_raw = evaluator.get_cell_value(sheet_name, f"G{r_title}")
            bal_before_raw = evaluator.get_cell_value(sheet_name, f"H{r_before}")
            bal_after_raw = evaluator.get_cell_value(sheet_name, f"H{r_after}")

            verified_total = quantize_money(verified_amt_raw if verified_amt_raw is not None else ZERO)
            bal_before = quantize_money(bal_before_raw if bal_before_raw is not None else ZERO)
            bal_after = quantize_money(bal_after_raw if bal_after_raw is not None else bal_before)

            flow_direction = _infer_flow_from_formula(ws.cell(r_after, 8).value)

            # Parse item rows and bottom total row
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

                    note_text = str(ws.cell(r2, 6).value or "").strip() or None
                    orig_ccy = None
                    orig_amt = None
                    disc_amt = ZERO
                    svc_amt = ZERO
                    tax_rate = None
                    tax_mode = "unknown" if tax_v is None else ("exempt" if quantize_money(tax_v) == ZERO else "exclusive")
                    user_note_parts: List[str] = []

                    if note_text:
                        for seg in note_text.split("|"):
                            s = seg.strip()
                            if not s:
                                continue
                            m_fx = FX_NOTE_RE.fullmatch(s)
                            if m_fx:
                                orig_amt = quantize_money(m_fx.group(1))
                                orig_ccy = m_fx.group(2)
                                continue
                            m_d = DISC_NOTE_RE.match(s)
                            if m_d:
                                disc_amt = quantize_money(m_d.group(1))
                                continue
                            m_s = SVC_NOTE_RE.match(s)
                            if m_s:
                                svc_amt = quantize_money(m_s.group(1))
                                continue
                            m_t = TAX_RATE_NOTE_RE.fullmatch(s)
                            if m_t:
                                tax_rate = to_decimal(m_t.group(1))
                                tax_mode = "inclusive" if m_t.group(2) else "exclusive"
                                continue
                            if s == "Tax-exempt":
                                tax_mode = "exempt"
                                continue
                            if s == "Tax unknown":
                                tax_mode = "unknown"
                                continue
                            user_note_parts.append(s)
                    clean_user_note = " | ".join(user_note_parts) if user_note_parts else None

                    items.append(
                        TransactionItem(
                            item_id=b_val,
                            description=str(ws.cell(r1, 6).value or "").strip(),
                            category=str(ws.cell(r1, 5).value or "").strip(),
                            subcategory=str(ws.cell(r2, 5).value or "").strip(),
                            pre_tax_price=quantize_money(pre_v) if pre_v is not None else None,
                            tax_amount=quantize_money(tax_v) if tax_v is not None else None,
                            tax_rate_percent=tax_rate,
                            tax_mode=tax_mode,
                            discount_amount=disc_amt,
                            service_charge_amount=svc_amt,
                            final_price=quantize_money(final_v if final_v is not None else ZERO),
                            original_currency=orig_ccy,
                            original_amount=orig_amt,
                            running_balance=quantize_money(run_bal_v) if run_bal_v is not None else None,
                            note=clean_user_note,
                        )
                    )
                    rr += 3
                    continue
                rr += 1

            # Extract date, time, country, category, location, proof from total row (or item 1 fallback)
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
            proof_rel_from_root: Optional[str] = None
            if proof_link and project_root is not None:
                try:
                    resolved = (workbook_path.parent / proof_link).resolve()
                    proof_rel_from_root = Path(os.path.relpath(resolved, project_root.resolve())).as_posix()
                except Exception:
                    proof_rel_from_root = proof_link

            # Defaults inferred from Excel layout; enriched by META row if present
            tx_type = _infer_tx_type(primary_cat, primary_sub, flow_direction)
            related_ids: List[str] = []
            merchant: Optional[str] = None
            receipt_no: Optional[str] = None
            bank_ref: Optional[str] = None
            receipt_sub: Optional[Decimal] = None
            receipt_tax: Optional[Decimal] = None
            receipt_final: Optional[Decimal] = None
            receipt_rnd: Decimal = ZERO
            bank_ded: Optional[Decimal] = None
            purchase_ccy: Optional[str] = None
            purchase_amt: Optional[Decimal] = None
            exch_rate: Optional[Decimal] = None
            cp_acc_id: Optional[str] = None
            cp_acc_disp: Optional[str] = None
            cp_amt: Optional[Decimal] = None
            cp_ccy: Optional[str] = None
            local_tz: Optional[str] = None
            utc_off: Optional[str] = None
            bank_ts: Optional[str] = None
            bank_tz: Optional[str] = None
            meta_appr_id: Optional[str] = None

            # Parse heading meta badge if no META row exists (e.g. manually entered transaction)
            title_badge = str(ws.cell(r_title, 8).value or "")
            if "Merchant:" in title_badge:
                merchant = title_badge.split("Merchant:", 1)[1].split("|")[0].strip() or None
            after_ref = str(ws.cell(r_after, 9).value or "")
            if after_ref.startswith("Ref:"):
                bank_ref = after_ref[4:].strip() or None
            elif after_ref.startswith("Receipt:"):
                receipt_no = after_ref[8:].strip() or None

            # Parse structured META row if present
            if blk["meta_row"] is not None:
                mr = blk["meta_row"]
                c_val = str(ws.cell(mr, 3).value or "")
                if c_val.startswith("type:") and c_val[5:] in TRANSACTION_TYPES:
                    tx_type = c_val[5:]
                d_val = str(ws.cell(mr, 4).value or "")
                if d_val.startswith("flow:") and d_val[5:] in ("outgoing", "incoming", "non_monetary"):
                    flow_direction = d_val[5:]
                e_val = str(ws.cell(mr, 5).value or "")
                if e_val.startswith("related:"):
                    related_ids = [x.strip() for x in e_val[8:].split(",") if x.strip()]
                f_val = str(ws.cell(mr, 6).value or "")
                for part in f_val.split("|"):
                    p = part.strip()
                    if p.startswith("merchant="):
                        merchant = p[9:].strip() or None
                    elif p.startswith("receipt_no="):
                        receipt_no = p[11:].strip() or None
                    elif p.startswith("bank_ref="):
                        bank_ref = p[9:].strip() or None
                    elif p.startswith("fx="):
                        fx_body = p[3:].strip()
                        if "@" in fx_body:
                            left_fx, rate_part = fx_body.split("@", 1)
                            exch_rate = to_decimal(rate_part.strip())
                        else:
                            left_fx = fx_body
                        tokens = left_fx.strip().split()
                        if len(tokens) >= 2:
                            purchase_amt = quantize_money(tokens[0])
                            purchase_ccy = tokens[1].upper()

                g_meta = evaluator.get_cell_value(sheet_name, f"G{mr}")
                if g_meta is not None and str(g_meta).strip() != "":
                    receipt_final = quantize_money(g_meta)
                h_meta = evaluator.get_cell_value(sheet_name, f"H{mr}")
                if h_meta is not None and str(h_meta).strip() != "":
                    bank_ded = quantize_money(h_meta)

                i_val = str(ws.cell(mr, 9).value or "")
                for part in i_val.split("|"):
                    p = part.strip()
                    if p.startswith("sub="):
                        receipt_sub = quantize_money(p[4:])
                    elif p.startswith("tax="):
                        receipt_tax = quantize_money(p[4:])
                    elif p.startswith("rnd="):
                        receipt_rnd = quantize_money(p[4:])

                j_val = str(ws.cell(mr, 10).value or "")
                for part in j_val.split(";"):
                    p = part.strip()
                    if p.startswith("cp="):
                        segs = p[3:].split("|")
                        if len(segs) >= 1 and segs[0]:
                            cp_acc_id = segs[0]
                        if len(segs) >= 2 and segs[1]:
                            cp_acc_disp = segs[1]
                        if len(segs) >= 3 and segs[2]:
                            cp_amt = quantize_money(segs[2])
                        if len(segs) >= 4 and segs[3]:
                            cp_ccy = segs[3]
                    elif p.startswith("tz="):
                        local_tz = p[3:].strip() or None
                    elif p.startswith("utc="):
                        utc_off = p[4:].strip() or None
                    elif p.startswith("bank_ts="):
                        bank_ts = p[8:].strip() or None
                    elif p.startswith("bank_tz="):
                        bank_tz = p[8:].strip() or None
                    elif p.startswith("appr="):
                        meta_appr_id = p[5:].strip() or None

            # Parse all obligation blocks (`OB-...`) and their `↳ Tx ...` settlement sub-rows!
            obligations: List[ObligationRecord] = []
            for ob_id, ob_r in blk["obligation_rows"]:
                c_raw = str(ws.cell(ob_r, 3).value or "").strip()
                ob_type = "receivable_shared"
                counterparty = c_raw
                m_type = re.match(r"^(.*)\s+\[([a-z_]+)\]$", c_raw)
                if m_type:
                    counterparty = m_type.group(1).strip()
                    ob_type = m_type.group(2).strip()
                status = str(ws.cell(ob_r, 4).value or "UNRESOLVED").strip()
                summary_txt = str(ws.cell(ob_r, 5).value or "").strip()
                orig_amt_v = evaluator.get_cell_value(sheet_name, f"G{ob_r}")
                settled_v = evaluator.get_cell_value(sheet_name, f"I{ob_r}")
                orig_amt_d = quantize_money(orig_amt_v if orig_amt_v is not None else ZERO)

                settlements_list: List[SettlementPaymentRecord] = []
                sr = ob_r + 1
                while sr <= end_r:
                    sb = str(ws.cell(sr, 2).value or "").strip()
                    if not sb.startswith("↳"):
                        break
                    m_stx = REP_TX_RE.search(sb)
                    s_tx_id = m_stx.group(1) if m_stx else sb.lstrip("↳").strip()
                    dt_tm = str(ws.cell(sr, 3).value or "").strip().split()
                    s_date = dt_tm[0] if len(dt_tm) >= 1 else ""
                    s_time = dt_tm[1] if len(dt_tm) >= 2 else ""
                    s_country = str(ws.cell(sr, 4).value or "").strip()
                    s_note = str(ws.cell(sr, 5).value or "").strip()
                    s_amt_v = evaluator.get_cell_value(sheet_name, f"I{sr}")
                    s_amt_d = quantize_money(s_amt_v if s_amt_v is not None else ZERO)
                    s_link = ws.cell(sr, 10).hyperlink.target if ws.cell(sr, 10).hyperlink else None
                    t_wb = None
                    t_sh = None
                    if s_link:
                        if "#" in s_link:
                            left_l, right_l = s_link.split("#", 1)
                            t_wb = left_l or None
                            t_sh = right_l.split("!", 1)[0].strip("'")
                    settlements_list.append(
                        SettlementPaymentRecord(
                            settlement_tx_id=s_tx_id,
                            amount=s_amt_d,
                            local_date=s_date,
                            local_time=s_time,
                            country=s_country,
                            target_sheet=t_sh,
                            target_workbook_rel=t_wb,
                            note=s_note,
                        )
                    )
                    sr += 1

                sum_rep = sum((s.amount for s in settlements_list), ZERO)
                settled_tot_d = quantize_money(settled_v if settled_v is not None else sum_rep)
                extra_loss = max(ZERO, quantize_money(settled_tot_d - sum_rep))
                if status == "FORFEITED":
                    forf_amt = extra_loss
                    wo_amt = ZERO
                elif status == "WRITTEN OFF":
                    forf_amt = ZERO
                    wo_amt = extra_loss
                elif extra_loss > ZERO:
                    # Preserve partial forfeiture or partial write-off on PARTIALLY RESOLVED obligations
                    if "forfeit" in summary_txt.lower() or ob_type.startswith("deposit_"):
                        forf_amt = extra_loss
                        wo_amt = ZERO
                    else:
                        forf_amt = ZERO
                        wo_amt = extra_loss
                else:
                    forf_amt = ZERO
                    wo_amt = ZERO

                ob_rec = ObligationRecord(
                    obligation_id=ob_id,
                    obligation_type=ob_type,
                    counterparty=counterparty,
                    currency=account.currency,
                    original_amount=orig_amt_d,
                    status=status,
                    summary_text=summary_txt,
                    settlements=settlements_list,
                    forfeited_amount=forf_amt,
                    written_off_amount=wo_amt,
                )
                ob_rec.refresh_status()
                obligations.append(ob_rec)

            if local_dt is None or local_tm is None:
                # Raise clear error rather than fabricating date/time on malformed Excel
                raise ValueError(
                    f"Canonical Excel transaction '{tx_id}' in {workbook_path.name} sheet '{sheet_name}' "
                    f"is missing a valid date ({local_dt}) or time ({local_tm})."
                )

            tx = TransactionRecord(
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
                country=country,
                income_cycle=cycle_heading,
                items=items,
                verified_total=verified_total,
                balance_before=bal_before,
                balance_after=bal_after,
                local_timezone=local_tz,
                utc_offset=utc_off,
                bank_timestamp=bank_ts,
                bank_timezone=bank_tz,
                gps_coordinates=gps,
                location_name=loc_name,
                merchant=merchant,
                receipt_number=receipt_no,
                bank_reference=bank_ref,
                receipt_subtotal=receipt_sub,
                receipt_tax_total=receipt_tax,
                receipt_final_total=receipt_final,
                receipt_rounding_adjustment=receipt_rnd,
                bank_deduction=bank_ded,
                purchase_currency=purchase_ccy,
                purchase_amount=purchase_amt,
                exchange_rate=exch_rate,
                flow_direction=flow_direction,
                counterparty_account_id=cp_acc_id,
                counterparty_account_display=cp_acc_disp,
                counterparty_currency=cp_ccy,
                counterparty_amount=cp_amt,
                related_transaction_ids=related_ids,
                obligations=obligations,
                evidence=_parse_proof_labels_to_evidence(proof_text, proof_link),
                html_proof_relative_path=proof_rel_from_root,
                owner_approval=({"commit_approval_id": meta_appr_id} if meta_appr_id else {}),
                is_canonical=local_dt >= CANONICAL_START_DATE,
            )
            records.append(tx)

    return records, formula_res


def read_canonical_workbook_summary(workbook_path: Path) -> Dict[str, Any]:
    wb = openpyxl.load_workbook(workbook_path, data_only=False)
    evaluator = WorkbookFormulaEvaluator(wb)
    eval_res = evaluator.evaluate_all()

    sheets_out: List[Dict[str, Any]] = []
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

            obs: List[Dict[str, Any]] = []
            for ob_id, ob_r in blk["obligation_rows"]:
                obs.append(
                    {
                        "obligation_id": ob_id,
                        "counterparty": ws.cell(ob_r, 3).value,
                        "status": ws.cell(ob_r, 4).value,
                        "original_amount": str(quantize_money(evaluator.get_cell_value(sheet_name, f"G{ob_r}"))),
                        "remaining_amount": str(quantize_money(evaluator.get_cell_value(sheet_name, f"H{ob_r}"))),
                        "settled_amount": str(quantize_money(evaluator.get_cell_value(sheet_name, f"I{ob_r}"))),
                    }
                )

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
) -> Tuple[List[Dict[str, Any]], FormulaValidationResult]:
    """Read-only full financial parser for Master workbooks (handles mixed accounts & currencies)."""
    wb = openpyxl.load_workbook(master_path, data_only=False)
    evaluator = WorkbookFormulaEvaluator(wb)
    formula_res = evaluator.evaluate_all()

    records: List[Dict[str, Any]] = []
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
            verified_total = quantize_money(verified_raw if verified_raw is not None else ZERO)
            bal_before = quantize_money(bal_before_raw if bal_before_raw is not None else ZERO)
            bal_after = quantize_money(bal_after_raw if bal_after_raw is not None else bal_before)
            flow_direction = _infer_flow_from_formula(ws.cell(r_after, 8).value)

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
                            "pre_tax_price": str(quantize_money(pre_v)) if pre_v is not None else None,
                            "tax_amount": str(quantize_money(tax_v)) if tax_v is not None else None,
                            "final_price": str(quantize_money(final_v if final_v is not None else ZERO)),
                            "running_balance": str(quantize_money(run_bal_v)) if run_bal_v is not None else None,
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
            proof_rel_root: Optional[str] = None
            if proof_link and project_root is not None:
                try:
                    resolved = (master_path.parent / proof_link).resolve()
                    proof_rel_root = Path(os.path.relpath(resolved, project_root.resolve())).as_posix()
                except Exception:
                    proof_rel_root = proof_link

            tx_type = ""
            related_ids: List[str] = []
            cp_acc_id: Optional[str] = None
            cp_amt: Optional[str] = None
            cp_ccy: Optional[str] = None
            if blk.get("meta_row") is not None:
                mr = blk["meta_row"]
                c_val = str(ws.cell(mr, 3).value or "")
                if c_val.startswith("type:"):
                    tx_type = c_val[5:].strip()
                d_val = str(ws.cell(mr, 4).value or "")
                if d_val.startswith("flow:"):
                    flow_direction = d_val[5:].strip()
                e_val = str(ws.cell(mr, 5).value or "")
                if e_val.startswith("related:"):
                    related_ids = [x.strip() for x in e_val[8:].split(",") if x.strip()]
                j_val = str(ws.cell(mr, 10).value or "")
                for seg in j_val.split(";"):
                    s = seg.strip()
                    if s.startswith("cp="):
                        parts = s[3:].split("|")
                        if len(parts) >= 1 and parts[0]:
                            cp_acc_id = parts[0]
                        if len(parts) >= 3 and parts[2]:
                            cp_amt = str(quantize_money(parts[2]))
                        if len(parts) >= 4 and parts[3]:
                            cp_ccy = parts[3]

            obligations: List[Dict[str, Any]] = []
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
                orig_v = quantize_money(evaluator.get_cell_value(sheet_name, f"G{ob_r}") or ZERO)
                rem_v = quantize_money(evaluator.get_cell_value(sheet_name, f"H{ob_r}") or ZERO)
                set_v = quantize_money(evaluator.get_cell_value(sheet_name, f"I{ob_r}") or ZERO)
                settlements_list: List[Dict[str, str]] = []
                sr = ob_r + 1
                while sr <= end_r:
                    sb = str(ws.cell(sr, 2).value or "").strip()
                    if not sb.startswith("↳"):
                        break
                    m_stx = REP_TX_RE.search(sb)
                    s_tx_id = m_stx.group(1) if m_stx else sb.lstrip("↳").strip()
                    s_amt = quantize_money(evaluator.get_cell_value(sheet_name, f"I{sr}") or ZERO)
                    settlements_list.append({"settlement_tx_id": s_tx_id, "amount": str(s_amt)})
                    sr += 1
                sum_rep = quantize_money(
                    sum((quantize_money(s["amount"]) for s in settlements_list), ZERO)
                )
                extra_loss = max(ZERO, quantize_money(set_v - sum_rep))
                if status == "FORFEITED":
                    forf_amt = extra_loss
                    wo_amt = ZERO
                elif status == "WRITTEN OFF":
                    forf_amt = ZERO
                    wo_amt = extra_loss
                elif extra_loss > ZERO:
                    if "forfeit" in summary_txt.lower() or ob_type.startswith("deposit_"):
                        forf_amt = extra_loss
                        wo_amt = ZERO
                    else:
                        forf_amt = ZERO
                        wo_amt = extra_loss
                else:
                    forf_amt = ZERO
                    wo_amt = ZERO
                obligations.append(
                    {
                        "obligation_id": ob_id,
                        "obligation_type": ob_type,
                        "counterparty": counterparty,
                        "status": status,
                        "original_amount": str(orig_v),
                        "settled_amount": str(sum_rep),
                        "forfeited_amount": str(forf_amt),
                        "written_off_amount": str(wo_amt),
                        "total_resolved_amount": str(set_v),
                        "remaining_amount": str(rem_v),
                        "settlements": settlements_list,
                    }
                )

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
                    "local_time": local_tm.strftime("%H:%M:%S") if local_tm else "",
                    "country": country,
                    "primary_category": primary_cat,
                    "primary_subcategory": primary_sub,
                    "summary_description": summary_desc,
                    "verified_total": str(verified_total),
                    "calculated_total": str(quantize_money(tot_final)) if tot_final is not None else None,
                    "balance_before": str(bal_before),
                    "balance_after": str(bal_after),
                    "total_row_balance": str(quantize_money(tot_bal)) if tot_bal is not None else None,
                    "items": items,
                    "obligations": obligations,
                    "related_transaction_ids": related_ids,
                    "counterparty_account_id": cp_acc_id,
                    "counterparty_amount": cp_amt,
                    "counterparty_currency": cp_ccy,
                    "proof_text": proof_text,
                    "proof_hyperlink": proof_link,
                    "html_proof_relative_path": proof_rel_root,
                }
            )
    return records, formula_res


def verify_workbook_block_formula_semantics(
    workbook_path: Path,
    *,
    is_master: bool = False,
) -> Dict[str, Any]:
    """Read-only semantic accounting verification of Excel formulas and running-balance continuity."""
    wb = openpyxl.load_workbook(workbook_path, data_only=False)
    evaluator = WorkbookFormulaEvaluator(wb)
    eval_res = evaluator.evaluate_all()

    errors: List[str] = list(eval_res.errors)
    by_tx_id: Dict[str, List[str]] = {}

    def _add_tx_err(tid: str, msg: str) -> None:
        errors.append(msg)
        by_tx_id.setdefault(tid, []).append(msg)

    for sheet_name in wb.sheetnames:
        ws = wb[sheet_name]
        blocks = find_transaction_blocks(ws)
        if not blocks:
            continue

        opening_raw = evaluator.get_cell_value(sheet_name, "H4") if not is_master else None
        prev_bal_after: Optional[Decimal] = (
            quantize_money(opening_raw) if (not is_master and opening_raw is not None) else None
        )

        for blk in blocks:
            tid = blk["tx_id"]
            r_title = blk["start_row"]
            r_before = blk["bal_before_row"]
            r_after = blk["bal_after_row"]
            r_hdr = blk["header_row"]
            end_r = blk["end_row"]

            v_amt = quantize_money(evaluator.get_cell_value(sheet_name, f"G{r_title}") or ZERO)
            b_bef_raw = evaluator.get_cell_value(sheet_name, f"H{r_before}")
            b_aft_raw = evaluator.get_cell_value(sheet_name, f"H{r_after}")
            if b_bef_raw is None or b_aft_raw is None:
                _add_tx_err(tid, f"Tx {tid} ({sheet_name}): Missing Balance Before or Balance After value.")
                continue
            b_bef = quantize_money(b_bef_raw)
            b_aft = quantize_money(b_aft_raw)

            # Consecutive balance continuity on canonical account sheets
            if not is_master and prev_bal_after is not None and b_bef != prev_bal_after:
                _add_tx_err(
                    tid,
                    f"Tx {tid} ({sheet_name}): Balance continuity broken — expected balance_before "
                    f"{prev_bal_after:.2f} (from prior tx/opening), found {b_bef:.2f}.",
                )
            prev_bal_after = b_aft

            flow = _infer_flow_from_formula(ws.cell(r_after, 8).value)
            if blk.get("meta_row") is not None:
                d_meta = str(ws.cell(blk["meta_row"], 4).value or "")
                if d_meta.startswith("flow:"):
                    flow = d_meta[5:].strip()

            expected_aft = (
                quantize_money(b_bef - v_amt)
                if flow == "outgoing"
                else (quantize_money(b_bef + v_amt) if flow == "incoming" else b_bef)
            )
            if b_aft != expected_aft:
                _add_tx_err(
                    tid,
                    f"Tx {tid} ({sheet_name}): Heading Balance After ({b_aft:.2f}) != "
                    f"independently calculated Balance After ({expected_aft:.2f}) for flow='{flow}'.",
                )

            # Check rounding adjustment from META if present
            rnd_adj = ZERO
            if blk.get("meta_row") is not None:
                i_meta = str(ws.cell(blk["meta_row"], 9).value or "")
                for part in i_meta.split("|"):
                    p = part.strip()
                    if p.startswith("rnd="):
                        rnd_adj = quantize_money(p[4:])

            # Walk every item block and verify item math + item-level running balance
            running = b_bef
            item_final_sum = ZERO
            item_pre_sum = ZERO
            item_tax_sum = ZERO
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
                    f_val = quantize_money(evaluator.get_cell_value(sheet_name, f"G{r1}") or ZERO)
                    pre_raw = evaluator.get_cell_value(sheet_name, f"G{r2}")
                    tax_raw = evaluator.get_cell_value(sheet_name, f"G{r3}")
                    run_raw = evaluator.get_cell_value(sheet_name, f"H{r1}")

                    # Verify pre_tax + tax - discount + service == final_price
                    note_txt = str(ws.cell(r2, 6).value or "")
                    disc_v = ZERO
                    svc_v = ZERO
                    for seg in note_txt.split("|"):
                        s = seg.strip()
                        md = DISC_NOTE_RE.match(s)
                        if md:
                            disc_v = quantize_money(md.group(1))
                        ms = SVC_NOTE_RE.match(s)
                        if ms:
                            svc_v = quantize_money(ms.group(1))

                    if pre_raw is not None:
                        pre_d = quantize_money(pre_raw)
                        tax_d = quantize_money(tax_raw) if tax_raw is not None else ZERO
                        item_pre_sum += pre_d
                        if tax_raw is not None:
                            item_tax_sum += tax_d
                        exp_item_final = quantize_money(pre_d + tax_d - disc_v + svc_v)
                        if f_val != exp_item_final:
                            _add_tx_err(
                                tid,
                                f"Tx {tid} item {b_val} ({sheet_name}): Final price ({f_val:.2f}) != "
                                f"pre_tax({pre_d:.2f}) + tax({tax_d:.2f}) - disc({disc_v:.2f}) + svc({svc_v:.2f}) = {exp_item_final:.2f}.",
                            )

                    item_final_sum += f_val
                    if flow == "outgoing":
                        running = quantize_money(running - f_val)
                    elif flow == "incoming":
                        running = quantize_money(running + f_val)

                    if run_raw is None or quantize_money(run_raw) != running:
                        _add_tx_err(
                            tid,
                            f"Tx {tid} item {b_val} ({sheet_name}): Running balance "
                            f"({run_raw}) != expected running balance ({running:.2f}).",
                        )
                    rr += 3
                    continue
                rr += 1

            if total_row is None:
                _add_tx_err(tid, f"Tx {tid} ({sheet_name}): Missing bottom total row.")
            else:
                tot_final_v = quantize_money(evaluator.get_cell_value(sheet_name, f"G{total_row}") or ZERO)
                tot_pre_v = quantize_money(evaluator.get_cell_value(sheet_name, f"G{total_row + 1}") or ZERO)
                tot_tax_v = quantize_money(evaluator.get_cell_value(sheet_name, f"G{total_row + 2}") or ZERO)
                tot_bal_raw = evaluator.get_cell_value(sheet_name, f"H{total_row}")

                exp_tot_final = quantize_money(item_final_sum + rnd_adj)
                if tot_final_v != exp_tot_final:
                    _add_tx_err(
                        tid,
                        f"Tx {tid} ({sheet_name}): Total row final ({tot_final_v:.2f}) != "
                        f"sum of items + rounding ({exp_tot_final:.2f}).",
                    )
                if tot_final_v != v_amt:
                    _add_tx_err(
                        tid,
                        f"Tx {tid} ({sheet_name}): Total row final ({tot_final_v:.2f}) != "
                        f"heading verified total ({v_amt:.2f}).",
                    )
                if tot_pre_v != quantize_money(item_pre_sum):
                    _add_tx_err(
                        tid,
                        f"Tx {tid} ({sheet_name}): Total row pre-tax subtotal ({tot_pre_v:.2f}) != "
                        f"sum of item pre-tax prices ({quantize_money(item_pre_sum):.2f}).",
                    )
                if tot_tax_v != quantize_money(item_tax_sum):
                    _add_tx_err(
                        tid,
                        f"Tx {tid} ({sheet_name}): Total row tax ({tot_tax_v:.2f}) != "
                        f"sum of item taxes ({quantize_money(item_tax_sum):.2f}).",
                    )
                if tot_bal_raw is None or quantize_money(tot_bal_raw) != b_aft:
                    _add_tx_err(
                        tid,
                        f"Tx {tid} ({sheet_name}): Total row balance ({tot_bal_raw}) != "
                        f"heading Balance After ({b_aft:.2f}).",
                    )
                if rnd_adj == ZERO and running != b_aft:
                    _add_tx_err(
                        tid,
                        f"Tx {tid} ({sheet_name}): Last item running balance ({running:.2f}) != "
                        f"heading Balance After ({b_aft:.2f}).",
                    )

            # Verify obligation rows math & status consistency
            for ob_id, ob_r in blk["obligation_rows"]:
                orig_v = quantize_money(evaluator.get_cell_value(sheet_name, f"G{ob_r}") or ZERO)
                rem_v = quantize_money(evaluator.get_cell_value(sheet_name, f"H{ob_r}") or ZERO)
                set_v = quantize_money(evaluator.get_cell_value(sheet_name, f"I{ob_r}") or ZERO)
                status = str(ws.cell(ob_r, 4).value or "").strip().upper()
                if status in ("TREAT", "NO REPAYMENT REQUIRED"):
                    if rem_v != ZERO:
                        _add_tx_err(
                            tid,
                            f"Tx {tid} obligation {ob_id}: TREAT obligation has non-zero remaining ({rem_v:.2f}).",
                        )
                else:
                    exp_rem = max(ZERO, quantize_money(orig_v - set_v))
                    if rem_v != exp_rem:
                        _add_tx_err(
                            tid,
                            f"Tx {tid} obligation {ob_id}: Remaining ({rem_v:.2f}) != max(0, {orig_v:.2f} - {set_v:.2f}) = {exp_rem:.2f}.",
                        )
                    if status == "RESOLVED" and rem_v != ZERO:
                        _add_tx_err(
                            tid,
                            f"Tx {tid} obligation {ob_id}: Marked RESOLVED but remaining is {rem_v:.2f}.",
                        )
                    if status == "UNRESOLVED" and set_v > ZERO:
                        _add_tx_err(
                            tid,
                            f"Tx {tid} obligation {ob_id}: Marked UNRESOLVED but settled amount is {set_v:.2f}.",
                        )

    return {"ok": len(errors) == 0, "errors": errors, "by_tx_id": by_tx_id}


def compute_workbook_financial_digest(workbook_path: Path) -> str:
    """Compute a deterministic SHA-256 digest of a workbook's pure financial & formula content,
    excluding volatile timestamps and ZIP archive metadata (Audit Round 2 Section 8).
    """
    wb = openpyxl.load_workbook(workbook_path, data_only=False)
    evaluator = WorkbookFormulaEvaluator(wb)
    payload: List[Dict[str, Any]] = []
    for sheet_name in wb.sheetnames:
        ws = wb[sheet_name]
        rows_data: List[List[Any]] = []
        for r in range(1, ws.max_row + 1):
            row_vals: List[Any] = []
            non_empty = False
            for c in range(1, min(ws.max_column, 12) + 1):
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
                if isinstance(v, str) and v.startswith("="):
                    ev = evaluator.get_cell_value(sheet_name, cell.coordinate)
                    eval_v = str(ev) if ev is not None else None
                if v_norm is not None or link is not None:
                    non_empty = True
                row_vals.append([v_norm, eval_v, link, cell.number_format if v_norm is not None else None])
            if non_empty:
                rows_data.append([r, row_vals])
        payload.append({"sheet": sheet_name, "rows": rows_data})
    encoded = json.dumps(payload, sort_keys=True, separators=(",", ":"), ensure_ascii=False).encode("utf-8")
    return hashlib.sha256(encoded).hexdigest()
