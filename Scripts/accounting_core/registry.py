"""Permanent Account Registry (`Account Registry.xlsx`) & System State management.

Provides dynamic account discovery (zero hardcoded accounts in workflow scripts),
permanent never-reused Account IDs, safe global transaction number reservation,
and all Section 30 Account Management operations.
"""

from __future__ import annotations

import json
import re
from datetime import date, datetime
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

from .models import AccountRecord
from .numbering import format_canonical_tx_id, parse_canonical_tx_number
from .paths import ProjectPaths

INITIAL_ACCOUNTS: List[Dict[str, str]] = [
    {
        "account_id": "A001",
        "institution": "D360",
        "account_name": "Daily Purchases",
        "display_name": "D360 - Daily Purchases",
        "currency": "SAR",
        "account_type": "Bank",
        "relative_folder": "Accounts/D360/Daily Purchases",
    },
    {
        "account_id": "A002",
        "institution": "D360",
        "account_name": "Online Subscriptions",
        "display_name": "D360 - Online Subscriptions",
        "currency": "SAR",
        "account_type": "Bank",
        "relative_folder": "Accounts/D360/Online Subscriptions",
    },
    {
        "account_id": "A003",
        "institution": "D360",
        "account_name": "Online Purchases",
        "display_name": "D360 - Online Purchases",
        "currency": "SAR",
        "account_type": "Bank",
        "relative_folder": "Accounts/D360/Online Purchases",
    },
    {
        "account_id": "A004",
        "institution": "Wise",
        "account_name": "MYR Balance",
        "display_name": "Wise (MYR)",
        "currency": "MYR",
        "account_type": "Bank",
        "relative_folder": "Accounts/Wise/MYR",
    },
    {
        "account_id": "A005",
        "institution": "Wise",
        "account_name": "PKR Balance",
        "display_name": "Wise (PKR)",
        "currency": "PKR",
        "account_type": "Bank",
        "relative_folder": "Accounts/Wise/PKR",
    },
    {
        "account_id": "A006",
        "institution": "Maybank",
        "account_name": "Main Account",
        "display_name": "Maybank",
        "currency": "MYR",
        "account_type": "Bank",
        "relative_folder": "Accounts/Maybank",
    },
    {
        "account_id": "A007",
        "institution": "Touch 'n Go",
        "account_name": "E-Wallet",
        "display_name": "Touch 'n Go",
        "currency": "MYR",
        "account_type": "E-Wallet",
        "relative_folder": "Accounts/Touch 'n Go",
    },
    {
        "account_id": "A008",
        "institution": "STC Bank",
        "account_name": "Main Account",
        "display_name": "STC Bank",
        "currency": "SAR",
        "account_type": "Bank",
        "relative_folder": "Accounts/STC Bank",
    },
    {
        "account_id": "A009",
        "institution": "Physical Cash",
        "account_name": "Saudi Riyal",
        "display_name": "Physical Cash (SAR)",
        "currency": "SAR",
        "account_type": "Physical Cash",
        "relative_folder": "Accounts/Physical Cash/SAR",
    },
    {
        "account_id": "A010",
        "institution": "Physical Cash",
        "account_name": "Malaysian Ringgit",
        "display_name": "Physical Cash (MYR)",
        "currency": "MYR",
        "account_type": "Physical Cash",
        "relative_folder": "Accounts/Physical Cash/MYR",
    },
    {
        "account_id": "A011",
        "institution": "Physical Cash",
        "account_name": "Pakistani Rupee",
        "display_name": "Physical Cash (PKR)",
        "currency": "PKR",
        "account_type": "Physical Cash",
        "relative_folder": "Accounts/Physical Cash/PKR",
    },
]

ACCOUNT_HEADERS = [
    "Account ID",
    "Institution",
    "Account Name",
    "Display Name",
    "Currency",
    "Account Type",
    "Status",
    "Date Added",
    "Actual Opening Date",
    "Closing Date",
    "Relative Folder",
    "Notes",
]

RESERVATION_HEADERS = [
    "Transaction ID",
    "Account ID",
    "Status",
    "Reserved At",
    "Local Date",
    "Local Time",
    "Source Fingerprint",
    "Original Filenames JSON",
]

STATE_KEYS_DEFAULTS = [
    ("Last Assigned Canonical Transaction Number", "0", "Global monotonic counter; never resets or reuses IDs."),
    ("Canonical Accounting Start Date", "2026-12-21", "Transactions on or after this local date are canonical."),
    ("Current Active Income Cycle", "", "Deferred until owner authorizes live accounting."),
    ("Master Sync SHA256 (JSON)", "{}", "SHA-256 fingerprints of last generated Master workbooks by year."),
    ("Registry Schema Version", "1.0.0", "Account Registry workbook format version."),
]


def _style_header_row(ws, row_idx: int, col_count: int) -> None:
    fill = PatternFill("solid", fgColor="1F3A5F")
    font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
    thin = Side(style="thin", color="BCCCDC")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    for col in range(1, col_count + 1):
        c = ws.cell(row=row_idx, column=col)
        c.fill = fill
        c.font = font
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        c.border = border
    ws.row_dimensions[row_idx].height = 24


def _style_data_row(ws, row_idx: int, col_count: int, zebra: bool = False, closed: bool = False) -> None:
    if closed:
        bg = "ECEFF1"
        txt_color = "546E7A"
    else:
        bg = "F7FAFC" if zebra else "FFFFFF"
        txt_color = "102A43"
    fill = PatternFill("solid", fgColor=bg)
    font = Font(name="Calibri", size=10, color=txt_color)
    thin = Side(style="thin", color="D9E2EC")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    for col in range(1, col_count + 1):
        c = ws.cell(row=row_idx, column=col)
        c.fill = fill
        c.font = font
        c.border = border
        c.alignment = Alignment(
            horizontal="center" if col in (1, 5, 6, 7, 8, 9, 10) else "left",
            vertical="center",
        )
    ws.row_dimensions[row_idx].height = 20


def create_account_registry_workbook(
    target_path: Path,
    include_initial_accounts: bool = True,
    date_added: Optional[str] = None,
) -> Path:
    """Create a formatted Account Registry workbook (live or template)."""
    wb = openpyxl.Workbook()
    ws_acc = wb.active
    ws_acc.title = "Accounts"

    ws_acc.merge_cells("A1:L1")
    title_cell = ws_acc["A1"]
    title_cell.value = "MONEY AND ACCOUNTING — PERMANENT ACCOUNT REGISTRY"
    title_cell.font = Font(name="Calibri", size=14, bold=True, color="102A43")
    title_cell.alignment = Alignment(horizontal="center", vertical="center")
    title_cell.fill = PatternFill("solid", fgColor="D9E2EC")
    ws_acc.row_dimensions[1].height = 28

    for idx, heading in enumerate(ACCOUNT_HEADERS, start=1):
        ws_acc.cell(row=2, column=idx, value=heading)
    _style_header_row(ws_acc, 2, len(ACCOUNT_HEADERS))

    added_str = date_added or date.today().isoformat()
    if include_initial_accounts:
        for i, item in enumerate(INITIAL_ACCOUNTS, start=3):
            vals = [
                item["account_id"],
                item["institution"],
                item["account_name"],
                item["display_name"],
                item["currency"],
                item["account_type"],
                "Active",
                added_str,
                None,  # Actual Opening Date deferred
                None,  # Closing Date
                item["relative_folder"],
                "Uninitialized — awaiting owner opening balance & opening date",
            ]
            for c_idx, val in enumerate(vals, start=1):
                ws_acc.cell(row=i, column=c_idx, value=val)
            _style_data_row(ws_acc, i, len(ACCOUNT_HEADERS), zebra=(i % 2 == 0))

    col_widths = [12, 18, 22, 26, 10, 15, 11, 13, 19, 13, 34, 48]
    for idx, width in enumerate(col_widths, start=1):
        ws_acc.column_dimensions[get_column_letter(idx)].width = width
    ws_acc.freeze_panes = "A3"

    # Sheet 2: System State
    ws_state = wb.create_sheet("System State")
    ws_state.merge_cells("A1:C1")
    ws_state["A1"] = "SYSTEM STATE & GLOBAL NUMBERING CONTROL"
    ws_state["A1"].font = Font(name="Calibri", size=13, bold=True, color="102A43")
    ws_state["A1"].alignment = Alignment(horizontal="center", vertical="center")
    ws_state["A1"].fill = PatternFill("solid", fgColor="D9E2EC")
    ws_state.row_dimensions[1].height = 26

    for idx, h in enumerate(["Key", "Value", "Description"], start=1):
        ws_state.cell(row=2, column=idx, value=h)
    _style_header_row(ws_state, 2, 3)

    for i, (k, v, desc) in enumerate(STATE_KEYS_DEFAULTS, start=3):
        ws_state.cell(row=i, column=1, value=k)
        ws_state.cell(row=i, column=2, value=v)
        ws_state.cell(row=i, column=3, value=desc)
        _style_data_row(ws_state, i, 3, zebra=(i % 2 == 0))

    ws_state.column_dimensions["A"].width = 42
    ws_state.column_dimensions["B"].width = 48
    ws_state.column_dimensions["C"].width = 58
    ws_state.freeze_panes = "A3"

    # Sheet 3: Number Reservations
    ws_res = wb.create_sheet("Number Reservations")
    ws_res.merge_cells("A1:H1")
    ws_res["A1"] = "GLOBAL TRANSACTION NUMBER RESERVATIONS"
    ws_res["A1"].font = Font(name="Calibri", size=13, bold=True, color="102A43")
    ws_res["A1"].alignment = Alignment(horizontal="center", vertical="center")
    ws_res["A1"].fill = PatternFill("solid", fgColor="D9E2EC")
    ws_res.row_dimensions[1].height = 26

    for idx, h in enumerate(RESERVATION_HEADERS, start=1):
        ws_res.cell(row=2, column=idx, value=h)
    _style_header_row(ws_res, 2, len(RESERVATION_HEADERS))

    res_widths = [16, 12, 14, 24, 14, 12, 36, 48]
    for idx, width in enumerate(res_widths, start=1):
        ws_res.column_dimensions[get_column_letter(idx)].width = width
    ws_res.freeze_panes = "A3"

    target_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(target_path)
    return target_path


class AccountRegistry:
    """High-level interface to `Account Registry.xlsx`."""

    def __init__(self, paths: ProjectPaths):
        self.paths = paths
        self.registry_path = paths.account_registry

    def _load_wb(self) -> openpyxl.Workbook:
        if not self.registry_path.exists():
            raise FileNotFoundError(f"Account Registry not found: {self.registry_path}")
        try:
            return openpyxl.load_workbook(self.registry_path)
        except PermissionError as exc:
            raise PermissionError(
                f"Account Registry is locked or open in another application: {self.registry_path}"
            ) from exc

    def _save_wb(self, wb: openpyxl.Workbook) -> None:
        try:
            wb.save(self.registry_path)
        except PermissionError as exc:
            raise PermissionError(
                f"Cannot save Account Registry (file locked/open?): {self.registry_path}"
            ) from exc

    def list_accounts(self, include_closed: bool = True) -> List[AccountRecord]:
        wb = self._load_wb()
        ws = wb["Accounts"]
        accounts: List[AccountRecord] = []
        for row_idx in range(3, ws.max_row + 1):
            acc_id = ws.cell(row=row_idx, column=1).value
            if not acc_id:
                continue
            status = str(ws.cell(row=row_idx, column=7).value or "Active").strip()
            if not include_closed and status.lower() != "active":
                continue
            accounts.append(
                AccountRecord(
                    account_id=str(acc_id).strip(),
                    institution=str(ws.cell(row=row_idx, column=2).value or "").strip(),
                    account_name=str(ws.cell(row=row_idx, column=3).value or "").strip(),
                    display_name=str(ws.cell(row=row_idx, column=4).value or "").strip(),
                    currency=str(ws.cell(row=row_idx, column=5).value or "").strip().upper(),
                    account_type=str(ws.cell(row=row_idx, column=6).value or "Bank").strip(),
                    status=status,
                    date_added=str(ws.cell(row=row_idx, column=8).value or "").strip(),
                    actual_opening_date=(
                        str(ws.cell(row=row_idx, column=9).value).strip()
                        if ws.cell(row=row_idx, column=9).value
                        else None
                    ),
                    closing_date=(
                        str(ws.cell(row=row_idx, column=10).value).strip()
                        if ws.cell(row=row_idx, column=10).value
                        else None
                    ),
                    relative_folder=str(ws.cell(row=row_idx, column=11).value or "").strip(),
                    notes=str(ws.cell(row=row_idx, column=12).value or "").strip(),
                )
            )
        return accounts

    def get_account(self, identifier: str) -> Optional[AccountRecord]:
        """Find account by Account ID, display name, or relative folder."""
        key = identifier.strip().lower()
        for acc in self.list_accounts(include_closed=True):
            if (
                acc.account_id.lower() == key
                or acc.display_name.lower() == key
                or acc.relative_folder.lower() == key
            ):
                return acc
        return None

    def next_account_id(self) -> str:
        """Compute next permanent never-reused Account ID (`A012`, `A013`, ...)."""
        max_num = 0
        for acc in self.list_accounts(include_closed=True):
            m = re.fullmatch(r"A(\d+)", acc.account_id.upper())
            if m:
                max_num = max(max_num, int(m.group(1)))
        return f"A{max_num + 1:03d}"

    # --- System State helpers ---

    def get_state(self, key: str, default: str = "") -> str:
        wb = self._load_wb()
        ws = wb["System State"]
        for row_idx in range(3, ws.max_row + 1):
            if str(ws.cell(row=row_idx, column=1).value or "").strip() == key:
                val = ws.cell(row=row_idx, column=2).value
                return "" if val is None else str(val)
        return default

    def set_state(self, key: str, value: str, description: str = "") -> None:
        wb = self._load_wb()
        ws = wb["System State"]
        for row_idx in range(3, ws.max_row + 1):
            if str(ws.cell(row=row_idx, column=1).value or "").strip() == key:
                ws.cell(row=row_idx, column=2, value=value)
                self._save_wb(wb)
                return
        next_row = ws.max_row + 1
        ws.cell(row=next_row, column=1, value=key)
        ws.cell(row=next_row, column=2, value=value)
        ws.cell(row=next_row, column=3, value=description)
        _style_data_row(ws, next_row, 3, zebra=(next_row % 2 == 0))
        self._save_wb(wb)

    def get_master_sync_hashes(self) -> Dict[str, str]:
        raw = self.get_state("Master Sync SHA256 (JSON)", "{}")
        try:
            data = json.loads(raw or "{}")
            return data if isinstance(data, dict) else {}
        except json.JSONDecodeError:
            return {}

    def set_master_sync_hash(self, year: int, sha256_hex: str) -> None:
        hashes = self.get_master_sync_hashes()
        hashes[str(year)] = sha256_hex
        self.set_state("Master Sync SHA256 (JSON)", json.dumps(hashes, sort_keys=True))

    # --- Global Canonical Transaction Numbering & Reservations ---

    def _highest_observed_tx_number(self, wb: openpyxl.Workbook) -> int:
        highest = 0
        ws_state = wb["System State"]
        for row_idx in range(3, ws_state.max_row + 1):
            if ws_state.cell(row=row_idx, column=1).value == "Last Assigned Canonical Transaction Number":
                try:
                    highest = max(highest, int(str(ws_state.cell(row=row_idx, column=2).value or "0")))
                except ValueError:
                    pass
        ws_res = wb["Number Reservations"]
        for row_idx in range(3, ws_res.max_row + 1):
            num = parse_canonical_tx_number(str(ws_res.cell(row=row_idx, column=1).value or ""))
            if num:
                highest = max(highest, num)
        return highest

    def peek_next_transaction_id(self) -> str:
        """Read-only preview of the next global canonical transaction ID without reserving it."""
        wb = self._load_wb()
        return format_canonical_tx_id(self._highest_observed_tx_number(wb) + 1)

    def reserve_transaction_number(
        self,
        account_id: str,
        source_fingerprint: str = "",
        local_date_str: str = "",
        local_time_str: str = "",
        original_filenames: Optional[List[str]] = None,
    ) -> str:
        """Reserve the next permanent global canonical transaction ID (`01`, `02`, ...).

        Idempotent for an identical non-empty `source_fingerprint` already reserved.
        """
        wb = self._load_wb()
        ws_res = wb["Number Reservations"]

        if source_fingerprint:
            for row_idx in range(3, ws_res.max_row + 1):
                existing_fp = str(ws_res.cell(row=row_idx, column=7).value or "").strip()
                if existing_fp and existing_fp == source_fingerprint:
                    return str(ws_res.cell(row=row_idx, column=1).value).strip()

        next_num = self._highest_observed_tx_number(wb) + 1
        tx_id = format_canonical_tx_id(next_num)

        # Update System State counter
        ws_state = wb["System State"]
        updated = False
        for row_idx in range(3, ws_state.max_row + 1):
            if ws_state.cell(row=row_idx, column=1).value == "Last Assigned Canonical Transaction Number":
                ws_state.cell(row=row_idx, column=2, value=str(next_num))
                updated = True
                break
        if not updated:
            r = ws_state.max_row + 1
            ws_state.cell(row=r, column=1, value="Last Assigned Canonical Transaction Number")
            ws_state.cell(row=r, column=2, value=str(next_num))

        next_row = ws_res.max_row + 1
        row_vals = [
            tx_id,
            account_id,
            "RESERVED",
            datetime.now().isoformat(timespec="seconds"),
            local_date_str,
            local_time_str,
            source_fingerprint,
            json.dumps(original_filenames or []),
        ]
        for c_idx, val in enumerate(row_vals, start=1):
            ws_res.cell(row=next_row, column=c_idx, value=val)
        _style_data_row(ws_res, next_row, len(RESERVATION_HEADERS), zebra=(next_row % 2 == 0))

        self._save_wb(wb)
        return tx_id

    def mark_reservation_status(self, tx_id: str, status: str) -> None:
        """Update reservation status (`RESERVED`, `COMMITTED`, `CANCELLED_ID_RETIRED`).

        Note: Even cancelled IDs are NEVER reused.
        """
        wb = self._load_wb()
        ws_res = wb["Number Reservations"]
        found = False
        for row_idx in range(3, ws_res.max_row + 1):
            if str(ws_res.cell(row=row_idx, column=1).value or "").strip() == tx_id:
                ws_res.cell(row=row_idx, column=3, value=status)
                found = True
                break
        if not found:
            num = parse_canonical_tx_number(tx_id)
            if num is not None:
                ws_state = wb["System State"]
                curr = self._highest_observed_tx_number(wb)
                if num > curr:
                    for row_idx in range(3, ws_state.max_row + 1):
                        if ws_state.cell(row=row_idx, column=1).value == "Last Assigned Canonical Transaction Number":
                            ws_state.cell(row=row_idx, column=2, value=str(num))
                            break
                r = ws_res.max_row + 1
                for c_idx, val in enumerate(
                    [tx_id, "", status, datetime.now().isoformat(timespec="seconds"), "", "", "", "[]"],
                    start=1,
                ):
                    ws_res.cell(row=r, column=c_idx, value=val)
                _style_data_row(ws_res, r, len(RESERVATION_HEADERS), zebra=(r % 2 == 0))
        self._save_wb(wb)

    def ensure_tx_id_registered(self, tx_id: str, account_id: str, status: str = "COMMITTED") -> None:
        """Record a manually specified canonical ID without ever allowing reuse."""
        wb = self._load_wb()
        ws_res = wb["Number Reservations"]
        for row_idx in range(3, ws_res.max_row + 1):
            existing_id = str(ws_res.cell(row=row_idx, column=1).value or "").strip()
            if existing_id == tx_id:
                ws_res.cell(row=row_idx, column=3, value=status)
                self._save_wb(wb)
                return

        num = parse_canonical_tx_number(tx_id)
        if num is not None:
            curr = self._highest_observed_tx_number(wb)
            if num > curr:
                ws_state = wb["System State"]
                for row_idx in range(3, ws_state.max_row + 1):
                    if ws_state.cell(row=row_idx, column=1).value == "Last Assigned Canonical Transaction Number":
                        ws_state.cell(row=row_idx, column=2, value=str(num))
                        break
        r = ws_res.max_row + 1
        vals = [tx_id, account_id, status, datetime.now().isoformat(timespec="seconds"), "", "", "", "[]"]
        for c_idx, val in enumerate(vals, start=1):
            ws_res.cell(row=r, column=c_idx, value=val)
        _style_data_row(ws_res, r, len(RESERVATION_HEADERS), zebra=(r % 2 == 0))
        self._save_wb(wb)

    # --- Section 30 Account Management Operations ---

    def _provision_account_folders_and_workbook(
        self, account: AccountRecord, year: int = 2026
    ) -> Tuple[Path, Path]:
        """Create universal account folder structure & blank yearly workbook."""
        from .excel_engine import create_blank_account_workbook

        acc_dir = self.paths.account_folder(account.relative_folder)
        ev_dir = self.paths.account_evidence_dir(account.relative_folder, year)
        st_dir = self.paths.account_statements_dir(account.relative_folder, year)
        raw_dir = self.paths.account_raw_dir(account.relative_folder)

        for d in (ev_dir, st_dir, raw_dir):
            d.mkdir(parents=True, exist_ok=True)

        wb_path = self.paths.account_workbook(account.relative_folder, year)
        if not wb_path.exists():
            create_blank_account_workbook(
                target_path=wb_path,
                year=year,
                account_display=account.display_name,
                currency=account.currency,
            )
        return acc_dir, wb_path

    def add_account(
        self,
        institution: str,
        account_name: str,
        currency: str,
        account_type: str = "Bank",
        display_name: Optional[str] = None,
        relative_folder: Optional[str] = None,
        actual_opening_date: Optional[str] = None,
        notes: str = "",
        year: int = 2026,
        approved: bool = False,
    ) -> AccountRecord:
        if not approved:
            raise PermissionError("Owner approval is required before adding a new account.")

        inst = institution.strip()
        acc_name = account_name.strip()
        ccy = currency.strip().upper()
        if not inst or not acc_name or not re.fullmatch(r"[A-Z]{3,5}", ccy):
            raise ValueError("Institution, account name, and valid currency code (e.g. SAR, MYR, PKR) are required.")

        if not display_name:
            if account_type == "Physical Cash":
                display_name = f"Physical Cash ({ccy})"
            elif acc_name.lower() in ("main account", "e-wallet"):
                display_name = inst
            else:
                display_name = f"{inst} - {acc_name}"

        if not relative_folder:
            if account_type == "Physical Cash":
                relative_folder = f"Accounts/Physical Cash/{ccy}"
            elif acc_name.lower() in ("main account", "e-wallet"):
                relative_folder = f"Accounts/{inst}"
            else:
                relative_folder = f"Accounts/{inst}/{acc_name}"
        relative_folder = relative_folder.replace("\\", "/")

        existing = self.list_accounts(include_closed=True)
        for ex in existing:
            if ex.relative_folder.lower() == relative_folder.lower():
                raise ValueError(
                    f"Folder '{relative_folder}' is already registered to {ex.account_id} ({ex.display_name}). "
                    "Never overwrite an existing or closed account."
                )

        new_id = self.next_account_id()
        record = AccountRecord(
            account_id=new_id,
            institution=inst,
            account_name=acc_name,
            display_name=display_name,
            currency=ccy,
            account_type=account_type,
            status="Active",
            date_added=date.today().isoformat(),
            actual_opening_date=actual_opening_date,
            closing_date=None,
            relative_folder=relative_folder,
            notes=notes or "Added via Account Management",
        )

        wb = self._load_wb()
        ws = wb["Accounts"]
        next_row = ws.max_row + 1
        vals = [
            record.account_id,
            record.institution,
            record.account_name,
            record.display_name,
            record.currency,
            record.account_type,
            record.status,
            record.date_added,
            record.actual_opening_date,
            record.closing_date,
            record.relative_folder,
            record.notes,
        ]
        for c_idx, val in enumerate(vals, start=1):
            ws.cell(row=next_row, column=c_idx, value=val)
        _style_data_row(ws, next_row, len(ACCOUNT_HEADERS), zebra=(next_row % 2 == 0))
        self._save_wb(wb)

        self._provision_account_folders_and_workbook(record, year=year)
        return record

    def add_physical_cash_currency(
        self,
        currency: str,
        currency_full_name: str,
        actual_opening_date: Optional[str] = None,
        year: int = 2026,
        approved: bool = False,
    ) -> AccountRecord:
        ccy = currency.strip().upper()
        return self.add_account(
            institution="Physical Cash",
            account_name=currency_full_name.strip() or ccy,
            currency=ccy,
            account_type="Physical Cash",
            display_name=f"Physical Cash ({ccy})",
            relative_folder=f"Accounts/Physical Cash/{ccy}",
            actual_opening_date=actual_opening_date,
            notes="Physical cash currency balance",
            year=year,
            approved=approved,
        )

    def add_currency_to_existing_institution(
        self,
        institution: str,
        currency: str,
        account_type: str = "Bank",
        actual_opening_date: Optional[str] = None,
        year: int = 2026,
        approved: bool = False,
    ) -> AccountRecord:
        ccy = currency.strip().upper()
        inst = institution.strip()
        return self.add_account(
            institution=inst,
            account_name=f"{ccy} Balance",
            currency=ccy,
            account_type=account_type,
            display_name=f"{inst} ({ccy})",
            relative_folder=f"Accounts/{inst}/{ccy}",
            actual_opening_date=actual_opening_date,
            notes=f"Additional {ccy} currency balance under {inst}",
            year=year,
            approved=approved,
        )

    def close_account(
        self,
        account_id: str,
        closing_date: Optional[str] = None,
        reconciled_balance_note: str = "",
        approved: bool = False,
    ) -> AccountRecord:
        """Mark an account Closed without ever deleting its folder or historical workbooks."""
        if not approved:
            raise PermissionError("Owner approval is required before closing an account.")
        wb = self._load_wb()
        ws = wb["Accounts"]
        close_dt = closing_date or date.today().isoformat()
        for row_idx in range(3, ws.max_row + 1):
            if str(ws.cell(row=row_idx, column=1).value or "").strip().upper() == account_id.strip().upper():
                if str(ws.cell(row=row_idx, column=7).value or "").strip().lower() == "closed":
                    raise ValueError(f"Account {account_id} is already closed.")
                ws.cell(row=row_idx, column=7, value="Closed")
                ws.cell(row=row_idx, column=10, value=close_dt)
                existing_note = str(ws.cell(row=row_idx, column=12).value or "").strip()
                extra = f"Closed on {close_dt}"
                if reconciled_balance_note:
                    extra += f" ({reconciled_balance_note})"
                ws.cell(row=row_idx, column=12, value=f"{existing_note}; {extra}".strip("; "))
                _style_data_row(ws, row_idx, len(ACCOUNT_HEADERS), closed=True)
                self._save_wb(wb)
                acc = self.get_account(account_id)
                assert acc is not None
                return acc
        raise KeyError(f"Account ID not found: {account_id}")

    def reactivate_account(
        self, account_id: str, reason: str = "", approved: bool = False
    ) -> AccountRecord:
        """Reactivate a genuinely same previously closed account."""
        if not approved:
            raise PermissionError("Owner approval is required before reactivating an account.")
        wb = self._load_wb()
        ws = wb["Accounts"]
        for row_idx in range(3, ws.max_row + 1):
            if str(ws.cell(row=row_idx, column=1).value or "").strip().upper() == account_id.strip().upper():
                if str(ws.cell(row=row_idx, column=7).value or "").strip().lower() != "closed":
                    raise ValueError(f"Account {account_id} is not closed.")
                ws.cell(row=row_idx, column=7, value="Active")
                ws.cell(row=row_idx, column=10, value=None)
                existing_note = str(ws.cell(row=row_idx, column=12).value or "").strip()
                extra = f"Reactivated on {date.today().isoformat()}"
                if reason:
                    extra += f" ({reason})"
                ws.cell(row=row_idx, column=12, value=f"{existing_note}; {extra}".strip("; "))
                _style_data_row(ws, row_idx, len(ACCOUNT_HEADERS), zebra=(row_idx % 2 == 0))
                self._save_wb(wb)
                acc = self.get_account(account_id)
                assert acc is not None
                return acc
        raise KeyError(f"Account ID not found: {account_id}")

    def rename_account(
        self,
        account_id: str,
        new_account_name: str,
        new_display_name: Optional[str] = None,
        approved: bool = False,
    ) -> AccountRecord:
        """Rename account metadata while preserving permanent Account ID and folder history."""
        if not approved:
            raise PermissionError("Owner approval is required before renaming an account.")
        wb = self._load_wb()
        ws = wb["Accounts"]
        for row_idx in range(3, ws.max_row + 1):
            if str(ws.cell(row=row_idx, column=1).value or "").strip().upper() == account_id.strip().upper():
                old_name = str(ws.cell(row=row_idx, column=3).value or "")
                ws.cell(row=row_idx, column=3, value=new_account_name.strip())
                if new_display_name:
                    ws.cell(row=row_idx, column=4, value=new_display_name.strip())
                existing_note = str(ws.cell(row=row_idx, column=12).value or "").strip()
                extra = f"Renamed from '{old_name}' on {date.today().isoformat()}"
                ws.cell(row=row_idx, column=12, value=f"{existing_note}; {extra}".strip("; "))
                self._save_wb(wb)
                acc = self.get_account(account_id)
                assert acc is not None
                return acc
        raise KeyError(f"Account ID not found: {account_id}")
