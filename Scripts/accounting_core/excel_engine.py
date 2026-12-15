"""Canonical Excel Accounting Engine (`excel_engine.py`).

Implements the exact approved Excel architecture (Sections 17–23):
- 10 columns: Column A (narrow visual connection margin) + Columns B–J (9 data columns).
- Strictly 3 actual Excel rows per item and per bottom transaction total (never multiline packing).
- Real Excel date, real Excel 12-hour AM/PM time, numeric currency cells, native Excel formulas.
- No VBA or proprietary extensions; compatible with Microsoft Excel and LibreOffice Calc.
- Subdued color themes (green incoming, red outgoing, blue transfer, grey non-monetary).
- Structured settlement rows (Orange/Yellow/Green/Red/Grey) with native remaining-balance formulas
  and unlimited partial repayment sub-rows without pre-reserving blank rows.
- Column A native cell-border visual connectors + cross-sheet/cross-year clickable hyperlinks.
- 2 completely empty rows between transaction tables.
"""

from __future__ import annotations

import re
from datetime import date, datetime, time
from decimal import Decimal
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

from .constants import (
    CONNECTOR_BORDER_COLOR,
    COUNTRY_TEXT_COLOR,
    LINK_TEXT_COLOR,
    SETTLEMENT_COLORS,
    TABLE_THEMES,
)
from .formula_eval import FormulaValidationResult, WorkbookFormulaEvaluator, validate_workbook_formulas
from .models import (
    ObligationRecord,
    SettlementPaymentRecord,
    TransactionItem,
    TransactionRecord,
    ValidationReport,
)
from .money import ZERO, currency_number_format, quantize_money, sum_money, to_decimal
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
    "A": 4.0,   # Visual connection margin
    "B": 15.0,  # Transaction ID
    "C": 18.0,  # Date / Time / Country
    "D": 22.0,  # Account
    "E": 22.0,  # Category / Subcategory
    "F": 38.0,  # Description
    "G": 18.0,  # Price
    "H": 19.0,  # Balance
    "I": 24.0,  # Location
    "J": 32.0,  # Transaction Proof
}

DATE_FMT = "dd/mm/yyyy"
TIME_FMT = "h:mm AM/PM"

TX_TITLE_RE = re.compile(r"^TRANSACTION\s+([A-Za-z0-9\-]+)\s+—\s+(.*)$")
OB_MARKER_RE = re.compile(r"^OB-([A-Za-z0-9\-]+)$")


def sanitize_sheet_title(name: str) -> str:
    """Return a valid Excel worksheet name (<=31 chars, no illegal characters)."""
    cleaned = re.sub(r"[:\\/?*\[\]]", "-", name.strip())
    if not cleaned:
        cleaned = "Cycle"
    return cleaned[:31]


def quote_sheet_name(sheet_name: str) -> str:
    escaped = sheet_name.replace("'", "''")
    return f"'{escaped}'"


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
    """Initialize top headings and column widths of an income-cycle worksheet."""
    for col_letter, width in COLUMN_WIDTHS.items():
        ws.column_dimensions[col_letter].width = width

    # Row 1: Year heading
    ws.merge_cells("B1:J1")
    c1 = ws["B1"]
    c1.value = f"{year} TRANSACTIONS"
    c1.font = Font(name="Calibri", size=16, bold=True, color="102A43")
    c1.alignment = Alignment(horizontal="center", vertical="center")
    c1.fill = PatternFill("solid", fgColor="D9E2EC")
    ws.row_dimensions[1].height = 30

    # Row 2: Income-cycle heading
    ws.merge_cells("B2:J2")
    c2 = ws["B2"]
    c2.value = cycle_title
    c2.font = Font(name="Calibri", size=13, bold=True, color="243B53")
    c2.alignment = Alignment(horizontal="center", vertical="center")
    c2.fill = PatternFill("solid", fgColor="EDF2F7")
    ws.row_dimensions[2].height = 25

    ws.row_dimensions[3].height = 10

    # Row 4: Opening cycle anchor row (for individual accounts) or Master notice
    ws.merge_cells("B4:G4")
    c4 = ws["B4"]
    thin = Side(style="thin", color="BCCCDC")
    box_border = Border(left=thin, right=thin, top=thin, bottom=thin)
    if is_master:
        c4.value = "MASTER LEDGER — DERIVED ONE-WAY FROM CANONICAL ACCOUNT WORKBOOKS (PER-ACCOUNT CURRENCIES PRESERVED)"
        c4.font = Font(name="Calibri", size=10, bold=True, color="334E68")
        c4.alignment = Alignment(horizontal="left", vertical="center")
        c4.fill = PatternFill("solid", fgColor="F0F4F8")
        for col in range(2, 11):
            ws.cell(row=4, column=col).border = box_border
            ws.cell(row=4, column=col).fill = PatternFill("solid", fgColor="F0F4F8")
    else:
        c4.value = f"Cycle Opening Balance — {account_display} ({currency})"
        c4.font = Font(name="Calibri", size=11, bold=True, color="102A43")
        c4.alignment = Alignment(horizontal="left", vertical="center")
        c4.fill = PatternFill("solid", fgColor="F0F4F8")
        bal_cell = ws["H4"]
        if opening_balance_formula:
            bal_cell.value = opening_balance_formula
        elif opening_balance is not None:
            bal_cell.value = float(quantize_money(opening_balance))
        else:
            bal_cell.value = None  # Uninitialized template
        bal_cell.number_format = currency_number_format(currency)
        bal_cell.font = Font(name="Calibri", size=11, bold=True, color="102A43")
        bal_cell.alignment = Alignment(horizontal="right", vertical="center")
        for col in range(2, 11):
            ws.cell(row=4, column=col).border = box_border
            ws.cell(row=4, column=col).fill = PatternFill("solid", fgColor="F0F4F8")
    ws.row_dimensions[4].height = 22

    # Rows 5 & 6: two empty rows before the first transaction table
    ws.row_dimensions[5].height = 12
    ws.row_dimensions[6].height = 12

    ws.views.sheetView[0].showGridLines = True
    ws.freeze_panes = "B5"


def create_blank_account_workbook(
    target_path: Path,
    year: int = 2026,
    account_display: str = "[Account Name]",
    currency: str = "MYR",
    cycle_title: str = "[Income Cycle — Uninitialized]",
    opening_balance: Optional[Decimal] = None,
) -> Path:
    """Create a blank/uninitialized yearly account workbook (no fabricated balances/dates)."""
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
    target_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(target_path)
    return target_path


def create_blank_master_workbook(
    target_path: Path,
    year: int = 2026,
    cycle_title: str = "[Income Cycle — Uninitialized]",
) -> Path:
    """Create a blank/uninitialized yearly Master workbook."""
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
    target_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(target_path)
    return target_path


def create_transaction_template_workbook(target_path: Path) -> Path:
    """Create `Scripts/Templates/Transaction.xlsx` demonstrating the exact approved layout
    with blank uninitialized template structure + a labelled reference structure sheet.
    """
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

    # Add a blank sample transaction skeleton (formulas wired, no fake personal data)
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

    # Column header row
    hdr_row = r + 3
    for offset, label in enumerate(COLUMN_HEADERS):
        cell = ws.cell(hdr_row, 2 + offset, label)
        cell.font = Font(name="Calibri", size=10, bold=True, color=theme["title_text"])
        cell.fill = PatternFill("solid", fgColor=theme["col_header_fill"])
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.border = border

    # 3-row item block template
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

    # 3-row bold total block template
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

    target_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(target_path)
    return target_path


def find_transaction_blocks(ws) -> List[Dict[str, Any]]:
    """Scan a worksheet and locate all existing transaction blocks (start/end rows, tx_id, balance cells)."""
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
                # Find end of this block (two empty rows or next transaction heading)
                end_r = r + 3
                while end_r <= max_r:
                    next_b = ws.cell(row=end_r + 1, column=2).value
                    if isinstance(next_b, str) and TX_TITLE_RE.match(next_b.strip()):
                        # Back up past empty separator rows
                        while end_r > r + 3 and _is_row_empty(ws, end_r):
                            end_r -= 1
                        break
                    if _is_row_empty(ws, end_r) and (end_r + 1 > max_r or _is_row_empty(ws, end_r + 1)):
                        end_r -= 1
                        break
                    end_r += 1
                while end_r > r + 3 and _is_row_empty(ws, end_r):
                    end_r -= 1

                # Find obligation rows inside block
                obligations_rows: List[Tuple[str, int]] = []
                for rr in range(r + 4, end_r + 1):
                    b_val = ws.cell(row=rr, column=2).value
                    if isinstance(b_val, str) and b_val.strip().startswith("OB-"):
                        obligations_rows.append((b_val.strip(), rr))

                blocks.append(
                    {
                        "tx_id": tx_id,
                        "title": title,
                        "start_row": r,
                        "bal_before_row": bal_before_row,
                        "bal_after_row": bal_after_row,
                        "header_row": r + 3,
                        "end_row": end_r,
                        "obligation_rows": obligations_rows,
                    }
                )
                r = end_r + 1
                continue
        r += 1
    return blocks


def _is_row_empty(ws, row_idx: int) -> bool:
    for col in range(2, 11):
        v = ws.cell(row=row_idx, column=col).value
        if v is not None and str(v).strip() != "":
            return False
    return True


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
    """Return existing income-cycle sheet or create a new one cleanly.

    If workbook only has an uninitialized empty sheet, renames and initializes it.
    If `carry_from_sheet` is given, links `H4` via native cross-sheet Excel formula to the
    preceding cycle's final Balance After Transaction cell!
    """
    sheet_name = sanitize_sheet_title(cycle_title)
    if sheet_name in wb.sheetnames:
        ws = wb[sheet_name]
        # Set opening balance if explicitly supplied and still blank
        if not is_master and opening_balance is not None and ws["H4"].value is None:
            ws["H4"].value = float(quantize_money(opening_balance))
            ws["H4"].number_format = currency_number_format(currency)
        return ws

    # Check if we can repurpose a single uninitialized empty worksheet
    if (
        len(wb.sheetnames) == 1
        and wb.sheetnames[0] in ("Uninitialized Cycle", "Income Cycle Template", "Sheet")
        and not find_transaction_blocks(wb.active)
    ):
        ws = wb.active
        ws.title = sheet_name
        # Clear any stale merges on rows 1-4 before re-initializing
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

    # Carry forward closing balance formula from prior cycle sheet if requested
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
    """Evaluate and return `(latest_balance, sheet_name, last_bal_after_row)` from canonical Excel."""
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
    """Perform the 6 independent accounting validations from Section 19 BEFORE writing Excel."""
    report = ValidationReport()
    if not tx.items:
        report.add_error("Transaction must contain at least one item record.")
        return report

    assign_item_ids(tx.transaction_id, tx.items)

    calc_final_sum = ZERO
    calc_pretax_sum = ZERO
    calc_tax_sum = ZERO
    has_any_pretax = False
    has_any_tax = False

    running = quantize_money(tx.balance_before)

    for item in tx.items:
        final_p = quantize_money(item.final_price)
        if final_p < ZERO:
            report.add_error(f"Item {item.item_id} ({item.description}) has negative final price: {final_p}")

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
                # Tax unknown — never fabricate tax; final price must match pre_tax - discount + service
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
        # non_monetary leaves running balance unchanged
        item.running_balance = running

    calc_final_sum = quantize_money(calc_final_sum)
    calc_pretax_sum = quantize_money(calc_pretax_sum)
    calc_tax_sum = quantize_money(calc_tax_sum)

    verified_total = quantize_money(tx.verified_total)
    # Check 3: Calculated final total matches verified heading amount (accounting for rounding adj)
    expected_total = quantize_money(calc_final_sum + quantize_money(tx.receipt_rounding_adjustment))
    if expected_total != verified_total:
        report.add_error(
            f"Item final sum ({calc_final_sum}) + rounding({tx.receipt_rounding_adjustment}) "
            f"= {expected_total} != verified transaction total ({verified_total})."
        )

    # Check 1: Receipt subtotal check (when provided in same currency)
    if (
        tx.receipt_subtotal is not None
        and has_any_pretax
        and (not tx.purchase_currency or tx.purchase_currency.upper() == tx.currency.upper())
    ):
        expected_sub = quantize_money(tx.receipt_subtotal)
        if calc_pretax_sum != expected_sub:
            report.add_error(
                f"Calculated pre-tax subtotal ({calc_pretax_sum}) != verified receipt subtotal ({expected_sub})."
            )

    # Check 2: Receipt tax check (when provided in same currency)
    if (
        tx.receipt_tax_total is not None
        and has_any_tax
        and (not tx.purchase_currency or tx.purchase_currency.upper() == tx.currency.upper())
    ):
        expected_tax = quantize_money(tx.receipt_tax_total)
        if calc_tax_sum != expected_tax:
            report.add_error(
                f"Calculated tax total ({calc_tax_sum}) != verified receipt tax ({expected_tax})."
            )

    # Check 4: Final item running balance matches Balance After Transaction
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

    # Check 5: Bank deduction check (when same currency and monetary)
    if (
        tx.flow_direction != "non_monetary"
        and tx.bank_deduction is not None
        and quantize_money(tx.bank_deduction) != verified_total
    ):
        report.add_error(
            f"Bank deduction ({tx.bank_deduction}) != verified transaction total ({verified_total})."
        )

    report.checks = {
        "calculated_final_sum": str(calc_final_sum),
        "calculated_pretax_sum": str(calc_pretax_sum) if has_any_pretax else None,
        "calculated_tax_sum": str(calc_tax_sum) if has_any_tax else None,
        "verified_total": str(verified_total),
        "balance_before": str(quantize_money(tx.balance_before)),
        "balance_after": str(expected_after),
        "final_item_running_balance": str(running),
    }
    return report


def _price_header_label(tx: TransactionRecord) -> str:
    """Display tax rate in Price heading when uniform across receipt items (Section 19)."""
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
    """Render a complete transaction table into worksheet `ws` with exact approved formatting.

    Returns row coordinates metadata (`start_row`, `bal_before_row`, `bal_after_row`, `end_row`,
    `item_rows`, `total_row`, `obligation_rows`).
    """
    assign_item_ids(tx.transaction_id, tx.items)
    existing_blocks = find_transaction_blocks(ws)

    # Check duplicate transaction ID on same sheet
    for blk in existing_blocks:
        if blk["tx_id"] == tx.transaction_id and not is_master:
            raise ValueError(
                f"Duplicate transaction ID '{tx.transaction_id}' already exists on sheet '{ws.title}'."
            )

    if existing_blocks:
        # Leave exactly 2 completely empty rows between transaction tables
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

    # Row 1: TRANSACTION <ID> — <TITLE> | Verified Total (Column G)
    ws.merge_cells(start_row=r_title, start_column=2, end_row=r_title, end_column=6)
    t_cell = ws.cell(r_title, 2, f"TRANSACTION {tx.transaction_id} — {tx.title.upper()}")
    t_cell.font = Font(name="Calibri", size=11, bold=True, color=theme["title_text"])
    t_cell.alignment = Alignment(horizontal="left", vertical="center")

    amt_cell = ws.cell(r_title, 7, float(quantize_money(tx.verified_total)))
    amt_cell.number_format = curr_fmt
    amt_cell.font = Font(name="Calibri", size=11, bold=True, color=theme["title_text"])
    amt_cell.alignment = Alignment(horizontal="right", vertical="center")

    # Meta badge in H:J (e.g., FX summary, transfer leg, or non-monetary notice)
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

    # Row 2: Balance Before Transaction | Formula/Numeric in Column H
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

    # Row 3: Balance After Transaction | Formula in Column H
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
    ref_note = f"Ref: {tx.bank_reference}" if tx.bank_reference else (f"Receipt: {tx.receipt_number}" if tx.receipt_number else "")
    ws.cell(r_after, 9, ref_note).font = Font(name="Calibri", size=9, color="486581")
    ws.cell(r_after, 9).alignment = Alignment(horizontal="right", vertical="center")

    for c in range(2, 11):
        ws.cell(r_after, c).fill = heading_fill
        ws.cell(r_after, c).border = cell_border
    ws.row_dimensions[r_after].height = 20

    # --- Column Heading Row ---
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

    # For transfer theme, subtly tint amount cells green (incoming) or red (outgoing)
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

        # Row 1: ID, Date, Account, Main Category, Product Description, Final Price (formula), Running Balance (formula), GPS, Proof
        ws.cell(r1, 2, item.item_id).alignment = Alignment(horizontal="center", vertical="center")
        ws.cell(r1, 2).font = Font(name="Calibri", size=10, color="102A43")

        d_cell = ws.cell(r1, 3, tx.local_date)
        d_cell.number_format = DATE_FMT
        d_cell.alignment = Alignment(horizontal="center", vertical="center")
        d_cell.font = Font(name="Calibri", size=10, color="102A43")

        ws.cell(r1, 4, tx.account_display_name).alignment = Alignment(horizontal="left", vertical="center")
        ws.cell(r1, 4).font = Font(name="Calibri", size=10, color="102A43")

        ws.cell(r1, 5, item.category).alignment = Alignment(horizontal="left", vertical="center")
        ws.cell(r1, 5).font = Font(name="Calibri", size=10, bold=False, color="102A43")

        ws.cell(r1, 6, item.description).alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
        ws.cell(r1, 6).font = Font(name="Calibri", size=10, color="102A43")

        # Price Row 1 (Final Price formula), Row 2 (Pre-tax), Row 3 (Tax)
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
                p_tax.value = None  # Unknown tax — never fabricated
                expr = f"=G{r2}"
            if item.discount_amount > ZERO:
                expr += f"-{quantize_money(item.discount_amount):.2f}"
            if item.service_charge_amount > ZERO:
                expr += f"+{quantize_money(item.service_charge_amount):.2f}"
            p_final.value = expr
        else:
            p_final.value = float(quantize_money(item.final_price))

        p_final.number_format = curr_fmt
        p_final.font = Font(name="Calibri", size=10, bold=False, color="102A43")
        p_final.alignment = Alignment(horizontal="right", vertical="center")
        p_pre.font = Font(name="Calibri", size=9, color="486581")
        p_pre.alignment = Alignment(horizontal="right", vertical="center")
        p_tax.font = Font(name="Calibri", size=9, color="486581")
        p_tax.alignment = Alignment(horizontal="right", vertical="center")

        # Running balance formula in Column H Row 1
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

        # Location Row 1 (GPS) & Row 2 (Location Name)
        ws.cell(r1, 9, tx.gps_coordinates or "").alignment = Alignment(horizontal="left", vertical="center")
        ws.cell(r1, 9).font = Font(name="Calibri", size=9, color="334E68")
        ws.cell(r2, 9, tx.location_name or "").alignment = Alignment(horizontal="left", vertical="center")
        ws.cell(r2, 9).font = Font(name="Calibri", size=9, color="486581")

        # Proof hyperlink cell (Row 1 Col J) — ONLY available evidence names, whole cell is one hyperlink
        proof_c = ws.cell(r1, 10, proof_text)
        proof_c.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
        if proof_hyperlink and proof_text:
            proof_c.hyperlink = proof_hyperlink
            proof_c.font = Font(name="Calibri", size=9, color=LINK_TEXT_COLOR, underline="single")
        else:
            proof_c.font = Font(name="Calibri", size=9, color="486581")

        # Row 2: Time (real Excel time 12-hour AM/PM), Subcategory, optional secondary note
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

        # Row 3: Country (visually prominent!)
        country_c = ws.cell(r3, 3, tx.country)
        country_c.font = Font(name="Calibri", size=10, bold=True, color=COUNTRY_TEXT_COLOR)
        country_c.alignment = Alignment(horizontal="center", vertical="center")

        # Styling for all 3 rows of item block
        for rr in (r1, r2, r3):
            ws.row_dimensions[rr].height = 19 if rr == r1 else 17
            for cc in range(2, 11):
                cell = ws.cell(rr, cc)
                cell.fill = body_fill
                # Subtle grouping borders: top border on r1, bottom on r3, light horizontal inner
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

    # Total formulas (SUM across individual item rows)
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

    # Final running balance on total row matches last item (or Balance After if rounding adj exists)
    tb = ws.cell(tr1, 8)
    if tx.receipt_rounding_adjustment == ZERO:
        tb.value = f"=H{item_first_rows[-1]}"
    else:
        tb.value = f"=H{r_after}"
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

    end_row = tr3

    # --- Supplementary Settlement / Obligation Rows (Section 20 & 21) ---
    obligation_row_map: Dict[str, int] = {}
    if tx.obligations:
        ob_cursor = tr3 + 1
        for ob in tx.obligations:
            ob.refresh_status()
            ob_row = ob_cursor
            obligation_row_map[ob.obligation_id] = ob_row
            ob_cursor = _write_obligation_block(ws, ob_row, ob)
            end_row = ob_cursor - 1

    # Ensure 2 blank separator rows below this transaction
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
        "end_row": end_row,
        "obligation_rows": obligation_row_map,
    }


def _write_obligation_block(ws, start_row: int, ob: ObligationRecord) -> int:
    """Write structured settlement/obligation row + any partial repayment sub-rows.

    Uses actual numeric cells & native Excel formulas (`G`=Original, `H`=Remaining formula,
    `I`=Settled Total formula) so Excel calculates remaining balances independently of AI!
    Returns the next available row index after the obligation block.
    """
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

    ws.cell(r, 3, ob.counterparty).font = Font(name="Calibri", size=9, bold=True, color=palette["text"])
    ws.cell(r, 3).alignment = Alignment(horizontal="center", vertical="center")

    ws.cell(r, 4, ob.status).font = Font(name="Calibri", size=9, bold=True, color=palette["text"])
    ws.cell(r, 4).alignment = Alignment(horizontal="center", vertical="center")

    ws.merge_cells(start_row=r, start_column=5, end_row=r, end_column=6)
    ws.cell(r, 5, ob.render_status_text()).font = Font(name="Calibri", size=9, bold=True, color=palette["text"])
    ws.cell(r, 5).alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)

    # Col G: Original obligation numeric value
    g_c = ws.cell(r, 7, float(quantize_money(ob.original_amount)))
    g_c.number_format = curr_fmt
    g_c.font = Font(name="Calibri", size=9, bold=True, color=palette["text"])
    g_c.alignment = Alignment(horizontal="right", vertical="center")

    # Col I: Settled / Adjusted to Date (formula summing repayment rows below, or 0)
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

    # Col H: Remaining Obligation Formula
    rem_c = ws.cell(r, 8)
    if ob.status in ("TREAT", "NO REPAYMENT REQUIRED"):
        rem_c.value = 0.00
    else:
        rem_c.value = f"=MAX(0,G{r}-I{r})"
    rem_c.number_format = curr_fmt
    rem_c.font = Font(name="Calibri", size=9, bold=True, color=palette["text"])
    rem_c.alignment = Alignment(horizontal="right", vertical="center")

    # Col J: Latest linked settlement Tx summary / clickable reference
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
        ref_cell.value = "No repayments yet" if ob.status not in ("TREAT", "FORFEITED", "WRITTEN OFF") else ob.status
        ref_cell.font = Font(name="Calibri", size=9, italic=True, color=palette["text"])
    ref_cell.alignment = Alignment(horizontal="left", vertical="center")

    for cc in range(2, 11):
        ws.cell(r, cc).fill = fill
        ws.cell(r, cc).border = border
    ws.row_dimensions[r].height = 22

    # Unlimited partial repayment history sub-rows directly beneath the obligation row
    next_r = r + 1
    for s in ob.settlements:
        ws.cell(next_r, 2, f"↳ Tx {s.settlement_tx_id}").font = Font(name="Calibri", size=9, color="334E68")
        ws.cell(next_r, 2).alignment = Alignment(horizontal="center", vertical="center")
        ws.cell(next_r, 3, f"{s.local_date} {s.local_time}").font = Font(name="Calibri", size=8, color="486581")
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
    """Draw stable native Excel cell borders in Column A connecting related transactions.

    Example:
        ┌── Transaction 05 — Dinner with Friend
        │
        │   Transaction 06 — Groceries
        │
        └── Transaction 08 — Reimbursement

    Supports multiple repayments (using intermediate branch ticks) and overlapping groups
    via clean native cell borders (no unreliable floating shapes).
    """
    blocks = find_transaction_blocks(ws)
    tx_to_row = {blk["tx_id"]: blk["start_row"] for blk in blocks}

    # Clear existing Column A borders first
    empty_border = Border()
    for r in range(1, ws.max_row + 1):
        ws.cell(r, 1).border = empty_border
        ws.cell(r, 1).value = None

    med = Side(style="medium", color=CONNECTOR_BORDER_COLOR)

    # Track per-row border flags so overlapping connections merge cleanly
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
    """Deterministically build or rebuild a complete income-cycle worksheet cleanly.

    Used both when updating settlement rows (allowing unlimited partial repayments without
    pre-reserved blank rows or broken downward formulas) and during one-way Master sync.
    """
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
        # Collect visual connection groups (obligations + explicit related IDs)
        linked = set(tx.related_transaction_ids)
        for ob in tx.obligations:
            for s in ob.settlements:
                linked.add(s.settlement_tx_id)
        if linked:
            rel_groups.append([tx.transaction_id, *sorted(linked)])

    if rel_groups:
        draw_visual_connections(ws, rel_groups)

    return ws


def read_canonical_workbook_summary(workbook_path: Path) -> Dict[str, Any]:
    """Read transactions & calculated balances directly from a canonical Excel workbook.

    Proves Excel is genuinely parseable as the independent canonical source of truth.
    """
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

            # Locate bottom total row (3 rows starting with main tx_id in col B)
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
