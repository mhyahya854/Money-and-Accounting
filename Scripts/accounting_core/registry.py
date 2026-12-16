"""Permanent Account Registry (`Account Registry.xlsx`) & System State management.

Provides dynamic account discovery (zero hardcoded accounts in workflow scripts),
permanent never-reused Account IDs, Excel-canonical global transaction numbering
and concurrency-safe reservation integrity, and reconciled Account Lifecycle
operations protected by ExecutionLock and temporary rollback.
"""

from __future__ import annotations

import json
import os
import re
import shutil
import stat
import uuid
from datetime import date, datetime
from decimal import Decimal
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

from .constants import SAME_CURRENCY_TRANSFER_TYPES, TRANSFER_TRANSACTION_TYPES
from .excel_engine import (
    _infer_flow_from_formula,
    atomic_save_workbook,
    find_transaction_blocks,
    get_latest_account_balance,
)
from .locking import ExecutionLock
from .models import AccountRecord
from .money import ZERO, quantize_money
from .numbering import (
    format_canonical_tx_id,
    is_retired_reservation_status,
    normalize_tx_id,
    parse_canonical_tx_number,
    tx_ids_equivalent,
)
from .paths import ProjectPaths

_FILE_ATTRIBUTE_REPARSE_POINT = 0x0400


class CanonicalIntegrityError(RuntimeError):
    """Raised when canonical accounting records or required evidence cannot be read or validated."""

    def __init__(self, message: str, errors: Optional[List[str]] = None):
        super().__init__(message)
        self.errors: List[str] = list(errors) if errors else [message]


_WINDOWS_RESERVED_NAMES = frozenset(
    {
        "CON", "PRN", "AUX", "NUL",
        "COM1", "COM2", "COM3", "COM4", "COM5", "COM6", "COM7", "COM8", "COM9",
        "LPT1", "LPT2", "LPT3", "LPT4", "LPT5", "LPT6", "LPT7", "LPT8", "LPT9",
    }
)


def _is_reparse_or_symlink(path: Path) -> bool:
    try:
        st = os.lstat(path)
    except FileNotFoundError:
        return False
    if stat.S_ISLNK(st.st_mode):
        return True
    return bool(getattr(st, "st_file_attributes", 0) & _FILE_ATTRIBUTE_REPARSE_POINT)


def _validate_safe_path_segment(label: str, value: str) -> str:
    cleaned = value.strip()
    if not cleaned:
        raise ValueError(f"{label} is required.")
    if any(ch in cleaned for ch in ("/", "\\", ":", "\x00", "*", "?", '"', "<", ">", "|")):
        raise ValueError(
            f"Invalid characters in {label} ({value!r}): path separators and unsafe characters are prohibited."
        )
    if cleaned in (".", "..") or ".." in cleaned:
        raise ValueError(f"Path traversal tokens are prohibited in {label}: {value!r}")
    if cleaned.endswith(".") or cleaned.startswith("."):
        raise ValueError(f"{label} must not start or end with a dot: {value!r}")
    if cleaned.upper().split(".")[0] in _WINDOWS_RESERVED_NAMES:
        raise ValueError(f"{label} uses a Windows reserved device name: {value!r}")
    return cleaned


def _validate_account_relative_folder(paths: ProjectPaths, relative_folder: str) -> str:
    """Strictly verify `relative_folder` resolves inside `Accounts/` with zero traversal/escape."""
    raw = str(relative_folder or "").strip().replace("\\", "/")
    if not raw:
        raise ValueError("Account relative_folder cannot be empty.")
    if raw.startswith("/") or re.match(r"^[A-Za-z]:", raw):
        raise ValueError(f"Absolute paths are prohibited for account folders: {relative_folder!r}")

    parts = [p for p in raw.split("/") if p != ""]
    if not parts or parts[0].lower() != "accounts" or len(parts) < 2:
        raise ValueError(
            f"Account folder must reside inside the approved 'Accounts/' directory: {relative_folder!r}"
        )
    for part in parts:
        if part in (".", ".."):
            raise ValueError(f"Path traversal prohibited in account folder: {relative_folder!r}")
        _validate_safe_path_segment("folder path segment", part)

    accounts_root = paths.accounts_dir.resolve()
    candidate = (paths.root / Path(*parts)).resolve()
    try:
        rel_inside = candidate.relative_to(accounts_root)
    except ValueError as exc:
        raise ValueError(
            f"Account folder escapes the approved Accounts directory: {relative_folder!r}"
        ) from exc
    if not rel_inside.parts:
        raise ValueError("Account folder must be a subdirectory inside 'Accounts/', not 'Accounts/' itself.")

    # Check existing path ancestors for symlinks/junctions
    curr = paths.root
    for part in parts:
        curr = curr / part
        if curr.exists() and _is_reparse_or_symlink(curr):
            raise ValueError(f"Symlink/junction prohibited in account path: {curr}")

    return "/".join(["Accounts", *rel_inside.parts])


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
                None,
                None,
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

    atomic_save_workbook(wb, target_path)
    return target_path


class AccountRegistry:
    """High-level interface to `Account Registry.xlsx` with Excel-canonical numbering & safe lifecycle."""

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
        atomic_save_workbook(wb, self.registry_path)

    def _accounts_from_wb(self, wb: openpyxl.Workbook, include_closed: bool = True) -> List[AccountRecord]:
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

    def list_accounts(self, include_closed: bool = True) -> List[AccountRecord]:
        wb = self._load_wb()
        return self._accounts_from_wb(wb, include_closed=include_closed)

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

    def next_account_id(self, wb: Optional[openpyxl.Workbook] = None) -> str:
        """Compute next permanent never-reused Account ID (`A012`, `A013`, ...)."""
        max_num = 0
        accounts = self._accounts_from_wb(wb, include_closed=True) if wb is not None else self.list_accounts(include_closed=True)
        for acc in accounts:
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
        with ExecutionLock(self.paths.temporary_dir, owner_script="registry.py", wait_timeout=5.0):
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
        raw = self.get_state("Master Sync SHA256 (JSON)", "{}").strip()
        if not raw:
            return {}
        try:
            data = json.loads(raw)
        except json.JSONDecodeError as exc:
            raise CanonicalIntegrityError(
                f"Corrupted 'Master Sync SHA256 (JSON)' state in Account Registry "
                f"({self.registry_path.name}): {exc}"
            ) from exc
        if not isinstance(data, dict):
            raise CanonicalIntegrityError(
                f"Corrupted 'Master Sync SHA256 (JSON)' state in Account Registry "
                f"({self.registry_path.name}): expected JSON object, got {type(data).__name__}."
            )
        return {str(k): str(v) for k, v in data.items()}

    def set_master_sync_hash(self, year: int, sha256_hex: str) -> None:
        with ExecutionLock(self.paths.temporary_dir, owner_script="registry.py", wait_timeout=5.0):
            hashes = self.get_master_sync_hashes()
            hashes[str(year)] = sha256_hex
            self.set_state("Master Sync SHA256 (JSON)", json.dumps(hashes, sort_keys=True))

    # --- Global Canonical Excel Scanner & Reservation Integrity (Audit Round 2, Section 1) ---

    def scan_all_canonical_transactions_detailed(
        self, wb: Optional[openpyxl.Workbook] = None
    ) -> Tuple[List[Dict[str, Any]], List[str]]:
        """Independently scan EVERY canonical account workbook across EVERY accounting year
        and EVERY income-cycle worksheet (zero reliance on JSON sidecars!), returning both
        discovered transaction headers AND every unreadable/corrupted workbook error.

        Never silently skips corrupted canonical workbooks.
        """
        from .excel_engine import TX_TITLE_RE

        reg_wb = wb if wb is not None else self._load_wb()
        accounts = self._accounts_from_wb(reg_wb, include_closed=True)
        discovered: List[Dict[str, Any]] = []
        scan_errors: List[str] = []

        for acc in accounts:
            acc_dir = self.paths.account_folder(acc.relative_folder)
            if not acc_dir.exists():
                continue
            for y_dir in sorted(p for p in acc_dir.iterdir() if p.is_dir() and p.name.isdigit()):
                wb_path = y_dir / f"{y_dir.name}.xlsx"
                if not wb_path.exists():
                    continue
                wb_rel = self.paths.to_relative_posix(wb_path)
                acc_wb = None
                try:
                    acc_wb = openpyxl.load_workbook(wb_path, data_only=False, read_only=True)
                    for sheet_name in acc_wb.sheetnames:
                        ws = acc_wb[sheet_name]
                        current: Optional[Dict[str, Any]] = None
                        for row_idx, row_vals in enumerate(
                            ws.iter_rows(min_row=7, min_col=2, max_col=10, values_only=True),
                            start=7,
                        ):
                            b_raw = row_vals[0] if len(row_vals) > 0 else None
                            b_str = str(b_raw or "").strip()
                            if b_str:
                                m = TX_TITLE_RE.match(b_str)
                                if m:
                                    if current is not None:
                                        discovered.append(current)
                                    tid = m.group(1).strip()
                                    current = {
                                        "tx_id": tid,
                                        "normalized_tx_id": normalize_tx_id(tid),
                                        "tx_num": parse_canonical_tx_number(tid),
                                        "account_id": acc.account_id,
                                        "account_display": acc.display_name,
                                        "currency": acc.currency,
                                        "year": int(y_dir.name),
                                        "sheet_name": sheet_name,
                                        "tx_type": "",
                                        "flow_direction": "outgoing",
                                        "counterparty_account_id": None,
                                        "workbook_rel": wb_rel,
                                        "_start_row": row_idx,
                                    }
                                    continue
                            if current is None:
                                continue
                            # Row start_row + 2 holds Balance After formula in Col H (index 6 in B..J)
                            if row_idx == current["_start_row"] + 2:
                                h_val = row_vals[6] if len(row_vals) > 6 else None
                                current["flow_direction"] = _infer_flow_from_formula(h_val)
                            elif b_str == "META":
                                c_val = str(row_vals[1] or "") if len(row_vals) > 1 else ""
                                if c_val.startswith("type:"):
                                    current["tx_type"] = c_val[5:].strip()
                                d_val = str(row_vals[2] or "") if len(row_vals) > 2 else ""
                                if d_val.startswith("flow:"):
                                    current["flow_direction"] = d_val[5:].strip()
                                j_val = str(row_vals[8] or "") if len(row_vals) > 8 else ""
                                for seg in j_val.split(";"):
                                    s = seg.strip()
                                    if s.startswith("cp="):
                                        parts = s[3:].split("|")
                                        if parts and parts[0]:
                                            current["counterparty_account_id"] = parts[0].strip()
                        if current is not None:
                            discovered.append(current)
                except Exception as exc:
                    scan_errors.append(
                        f"Unreadable/corrupted canonical workbook '{wb_rel}' "
                        f"({acc.account_id} {acc.display_name}, year {y_dir.name}): "
                        f"{type(exc).__name__}: {exc}"
                    )
                finally:
                    if acc_wb is not None:
                        try:
                            acc_wb.close()
                        except Exception:
                            pass
        for item in discovered:
            item.pop("_start_row", None)
        return discovered, scan_errors

    def scan_all_canonical_transactions(
        self, wb: Optional[openpyxl.Workbook] = None
    ) -> List[Dict[str, Any]]:
        """Independently scan EVERY canonical account workbook across EVERY accounting year
        and EVERY income-cycle worksheet. Raises `CanonicalIntegrityError` if ANY canonical
        workbook cannot be read so an incomplete scan is never treated as complete.
        """
        discovered, scan_errors = self.scan_all_canonical_transactions_detailed(wb)
        if scan_errors:
            raise CanonicalIntegrityError(
                f"Incomplete canonical transaction scan ({len(scan_errors)} unreadable workbook(s)): "
                + "; ".join(scan_errors),
                errors=scan_errors,
            )
        return discovered

    def find_canonical_duplicate_id_conflicts(
        self,
        wb: Optional[openpyxl.Workbook] = None,
        *,
        occurrences: Optional[List[Dict[str, Any]]] = None,
    ) -> List[str]:
        """Detect ANY invalid duplicate transaction IDs across all canonical workbooks,
        accounts, and years. Only valid paired internal transfers/conversions may share an ID.
        """
        if occurrences is None:
            occurrences = self.scan_all_canonical_transactions(wb)
        by_key: Dict[str, List[Dict[str, Any]]] = {}
        for occ in occurrences:
            key = str(occ["tx_num"]) if occ["tx_num"] is not None else occ["tx_id"].upper()
            by_key.setdefault(key, []).append(occ)

        conflicts: List[str] = []
        for _, entries in by_key.items():
            if len(entries) <= 1:
                continue
            tid_disp = entries[0]["normalized_tx_id"]
            if len(entries) != 2:
                locs = ", ".join(
                    f"{e['account_id']} ({e['year']}/{e['sheet_name']})" for e in entries
                )
                conflicts.append(
                    f"Duplicate Transaction ID '{tid_disp}' appears {len(entries)} times across "
                    f"canonical Excel workbooks: {locs}."
                )
                continue

            a, b = entries[0], entries[1]
            same_year = a["year"] == b["year"]
            diff_account = a["account_id"] != b["account_id"]
            both_transfer = (
                a["tx_type"] in TRANSFER_TRANSACTION_TYPES
                and b["tx_type"] in TRANSFER_TRANSACTION_TYPES
                and a["tx_type"] == b["tx_type"]
            )
            opp_flows = {a["flow_direction"], b["flow_direction"]} == {"outgoing", "incoming"}
            cp_consistent = (
                (not a["counterparty_account_id"] or a["counterparty_account_id"] == b["account_id"])
                and (not b["counterparty_account_id"] or b["counterparty_account_id"] == a["account_id"])
            )
            ccy_ok = True
            if both_transfer:
                if a["tx_type"] in SAME_CURRENCY_TRANSFER_TYPES:
                    ccy_ok = a["currency"] == b["currency"]
                elif a["tx_type"] == "currency_exchange":
                    ccy_ok = a["currency"] != b["currency"]

            if not (same_year and diff_account and both_transfer and opp_flows and cp_consistent and ccy_ok):
                conflicts.append(
                    f"Invalid shared Transaction ID '{tid_disp}' between "
                    f"{a['account_id']} ({a['year']}/{a['sheet_name']}, type={a['tx_type'] or 'unknown'}, "
                    f"flow={a['flow_direction']}) and "
                    f"{b['account_id']} ({b['year']}/{b['sheet_name']}, type={b['tx_type'] or 'unknown'}, "
                    f"flow={b['flow_direction']}). Only valid paired transfers/conversions may share an ID."
                )
        return conflicts

    def list_reservations(self, wb: Optional[openpyxl.Workbook] = None) -> List[Dict[str, Any]]:
        reg_wb = wb if wb is not None else self._load_wb()
        ws_res = reg_wb["Number Reservations"]
        rows: List[Dict[str, Any]] = []
        for row_idx in range(3, ws_res.max_row + 1):
            raw_tid = ws_res.cell(row=row_idx, column=1).value
            if raw_tid is None or str(raw_tid).strip() == "":
                continue
            tid = str(raw_tid).strip()
            raw_files_cell = ws_res.cell(row=row_idx, column=8).value
            raw_files = str(raw_files_cell).strip() if raw_files_cell is not None else ""
            if not raw_files:
                parsed_files: List[Any] = []
            else:
                try:
                    parsed_files = json.loads(raw_files)
                except json.JSONDecodeError as exc:
                    raise CanonicalIntegrityError(
                        f"Corrupted 'Original Filenames JSON' in Number Reservations row {row_idx} "
                        f"(Tx {tid}): {exc}"
                    ) from exc
                if not isinstance(parsed_files, list):
                    raise CanonicalIntegrityError(
                        f"Corrupted 'Original Filenames JSON' in Number Reservations row {row_idx} "
                        f"(Tx {tid}): expected JSON list, got {type(parsed_files).__name__}."
                    )
            rows.append(
                {
                    "row_idx": row_idx,
                    "tx_id": tid,
                    "normalized_tx_id": normalize_tx_id(tid),
                    "tx_num": parse_canonical_tx_number(tid),
                    "account_id": str(ws_res.cell(row=row_idx, column=2).value or "").strip(),
                    "status": str(ws_res.cell(row=row_idx, column=3).value or "").strip(),
                    "reserved_at": str(ws_res.cell(row=row_idx, column=4).value or "").strip(),
                    "local_date": str(ws_res.cell(row=row_idx, column=5).value or "").strip(),
                    "local_time": str(ws_res.cell(row=row_idx, column=6).value or "").strip(),
                    "source_fingerprint": str(ws_res.cell(row=row_idx, column=7).value or "").strip(),
                    "original_filenames": [str(x) for x in parsed_files],
                }
            )
        return rows

    def get_reservation(
        self, tx_id: str, wb: Optional[openpyxl.Workbook] = None
    ) -> Optional[Dict[str, Any]]:
        matches = [r for r in self.list_reservations(wb) if tx_ids_equivalent(r["tx_id"], tx_id)]
        if not matches:
            return None
        # Prefer retired/committed if multiple rows somehow exist (defensive)
        for r in matches:
            if is_retired_reservation_status(r["status"]):
                return r
        for r in matches:
            if r["status"].upper() == "COMMITTED":
                return r
        return matches[-1]

    def _set_counter_monotonic(self, wb: openpyxl.Workbook, new_num: int) -> None:
        ws_state = wb["System State"]
        for row_idx in range(3, ws_state.max_row + 1):
            if ws_state.cell(row=row_idx, column=1).value == "Last Assigned Canonical Transaction Number":
                raw_val = ws_state.cell(row=row_idx, column=2).value
                raw_str = str(raw_val).strip() if raw_val is not None else ""
                if not raw_str:
                    curr = 0
                else:
                    try:
                        curr = int(raw_str)
                    except ValueError as exc:
                        raise CanonicalIntegrityError(
                            f"Corrupted 'Last Assigned Canonical Transaction Number' in Account Registry: {raw_val!r}"
                        ) from exc
                    if curr < 0:
                        raise CanonicalIntegrityError(
                            f"Invalid negative 'Last Assigned Canonical Transaction Number' in Account Registry: {curr}"
                        )
                if new_num > curr:
                    ws_state.cell(row=row_idx, column=2, value=str(new_num))
                return
        r = ws_state.max_row + 1
        ws_state.cell(row=r, column=1, value="Last Assigned Canonical Transaction Number")
        ws_state.cell(row=r, column=2, value=str(new_num))
        ws_state.cell(row=r, column=3, value="Global monotonic counter; never resets or reuses IDs.")
        _style_data_row(ws_state, r, 3, zebra=(r % 2 == 0))

    def _highest_observed_tx_number(
        self,
        wb: openpyxl.Workbook,
        *,
        canonical_txs: Optional[List[Dict[str, Any]]] = None,
    ) -> int:
        """Compute global highest canonical transaction number across:
        - System State counter,
        - ALL Number Reservations (active, committed, and retired), AND
        - EVERY canonical account Excel workbook across every year and income-cycle sheet!
        """
        highest = 0
        ws_state = wb["System State"]
        for row_idx in range(3, ws_state.max_row + 1):
            if ws_state.cell(row=row_idx, column=1).value == "Last Assigned Canonical Transaction Number":
                raw_val = ws_state.cell(row=row_idx, column=2).value
                raw_str = str(raw_val).strip() if raw_val is not None else ""
                if raw_str:
                    try:
                        val_int = int(raw_str)
                    except ValueError as exc:
                        raise CanonicalIntegrityError(
                            f"Corrupted 'Last Assigned Canonical Transaction Number' in Account Registry: {raw_val!r}"
                        ) from exc
                    if val_int < 0:
                        raise CanonicalIntegrityError(
                            f"Invalid negative 'Last Assigned Canonical Transaction Number' in Account Registry: {val_int}"
                        )
                    highest = max(highest, val_int)
        ws_res = wb["Number Reservations"]
        for row_idx in range(3, ws_res.max_row + 1):
            num = parse_canonical_tx_number(str(ws_res.cell(row=row_idx, column=1).value or ""))
            if num is not None:
                highest = max(highest, num)
        tx_list = canonical_txs if canonical_txs is not None else self.scan_all_canonical_transactions(wb)
        for occ in tx_list:
            if occ["tx_num"] is not None:
                highest = max(highest, occ["tx_num"])
        return highest

    def peek_next_transaction_id(self) -> str:
        """Read-only preview of the next global canonical transaction ID without reserving it."""
        wb = self._load_wb()
        return format_canonical_tx_id(self._highest_observed_tx_number(wb) + 1)

    def validate_attached_reservation(self, tx_id: str, account_id: str) -> Tuple[bool, str]:
        """Verify an already-reserved Transaction ID can legitimately accept late-arriving evidence."""
        wb = self._load_wb()
        canonical_txs = self.scan_all_canonical_transactions(wb)
        for occ in canonical_txs:
            if tx_ids_equivalent(occ["tx_id"], tx_id):
                return (
                    False,
                    f"Transaction ID '{tx_id}' is already committed in canonical Excel "
                    f"({occ['account_id']} {occ['year']}/{occ['sheet_name']}).",
                )
        res = self.get_reservation(tx_id, wb)
        if res is None:
            return True, ""
        if is_retired_reservation_status(res["status"]):
            return (
                False,
                f"Transaction ID '{tx_id}' is permanently retired ({res['status']}) and cannot be reused.",
            )
        if res["status"].upper() == "COMMITTED":
            return False, f"Transaction ID '{tx_id}' is already COMMITTED in Account Registry."
        if res["account_id"] and res["account_id"].upper() != account_id.strip().upper():
            return (
                False,
                f"Transaction ID '{tx_id}' is reserved for account '{res['account_id']}', "
                f"not '{account_id}'.",
            )
        return True, ""

    def validate_tx_id_for_commit(
        self,
        tx_id: str,
        *,
        account_id: str,
        transaction_type: str = "",
        counterparty_account_id: Optional[str] = None,
        source_fingerprint: str = "",
        evidence_original_filenames: Optional[List[str]] = None,
        wb: Optional[openpyxl.Workbook] = None,
    ) -> None:
        """Strictly verify `tx_id` is globally available OR legitimately reserved for this exact event.

        Checks every canonical Excel workbook (all accounts, all years, all worksheets) AND
        all reservation records (ownership, account, fingerprint, and active/committed/retired status).
        """
        reg_wb = wb if wb is not None else self._load_wb()
        norm_id = normalize_tx_id(tx_id)
        acc_up = account_id.strip().upper()

        # 1. Must NOT collide with any existing canonical Excel transaction across ALL accounts/years/sheets!
        canonical_txs = self.scan_all_canonical_transactions(reg_wb)
        for occ in canonical_txs:
            if tx_ids_equivalent(occ["tx_id"], tx_id):
                raise ValueError(
                    f"GLOBAL NUMBERING CONFLICT: Transaction ID '{norm_id}' already exists in canonical "
                    f"Excel workbook '{occ['workbook_rel']}' (account {occ['account_id']}, "
                    f"year {occ['year']}, sheet '{occ['sheet_name']}'). Never reuse or share IDs across "
                    "unrelated transactions."
                )

        # 2. Validate reservation status, ownership, account, and fingerprint
        reservations = self.list_reservations(reg_wb)
        matching_id_rows = [r for r in reservations if tx_ids_equivalent(r["tx_id"], tx_id)]
        for res in matching_id_rows:
            st_upper = res["status"].upper()
            if is_retired_reservation_status(st_upper):
                raise ValueError(
                    f"RETIRED ID VIOLATION: Transaction ID '{norm_id}' has status '{res['status']}' "
                    "and can NEVER become active again."
                )
            if st_upper == "COMMITTED":
                raise ValueError(
                    f"DUPLICATE COMMIT VIOLATION: Transaction ID '{norm_id}' is already marked COMMITTED "
                    f"for account '{res['account_id']}'."
                )
            if st_upper == "RESERVED":
                if res["account_id"] and res["account_id"].upper() != acc_up:
                    raise PermissionError(
                        f"RESERVATION OWNERSHIP ERROR: Transaction ID '{norm_id}' is reserved for "
                        f"account '{res['account_id']}', NOT account '{account_id}'."
                    )
                res_fp = res["source_fingerprint"]
                if res_fp and source_fingerprint and res_fp != source_fingerprint:
                    # Allow partial/superset overlap ONLY when evidence filenames overlap the reserved event
                    res_files = {f.lower() for f in res["original_filenames"] if f}
                    ev_files = {Path(f).name.lower() for f in (evidence_original_filenames or []) if f}
                    if not (res_files and ev_files and (res_files & ev_files)):
                        raise ValueError(
                            f"RESERVATION FINGERPRINT MISMATCH: Transaction ID '{norm_id}' is reserved "
                            f"for a different financial event (fingerprint {res_fp[:12]}... != "
                            f"{source_fingerprint[:12]}...)."
                        )

        # 3. Ensure previously committed fingerprint is never silently committed again
        if source_fingerprint:
            for res in reservations:
                if res["source_fingerprint"] == source_fingerprint:
                    st_upper = res["status"].upper()
                    if st_upper == "COMMITTED":
                        raise ValueError(
                            f"DUPLICATE EVIDENCE FINGERPRINT: Evidence fingerprint {source_fingerprint[:12]}... "
                            f"was already COMMITTED under Transaction '{res['tx_id']}' ({res['account_id']})."
                        )
                    if st_upper == "RESERVED" and not tx_ids_equivalent(res["tx_id"], tx_id):
                        if res["account_id"].upper() == acc_up:
                            raise ValueError(
                                f"Evidence fingerprint {source_fingerprint[:12]}... is already actively "
                                f"reserved under Transaction '{res['tx_id']}' (attempted '{norm_id}')."
                            )

    def reserve_transaction_number(
        self,
        account_id: str,
        source_fingerprint: str = "",
        local_date_str: str = "",
        local_time_str: str = "",
        original_filenames: Optional[List[str]] = None,
    ) -> str:
        """Concurrency-safe global canonical transaction ID reservation (`01`, `02`, ...).

        - Considers EVERY canonical Excel workbook (all accounts, all years, all worksheets),
          System State counter, and ALL reservations (active, committed, and retired).
        - Idempotent ONLY for an active `RESERVED` row matching the exact `source_fingerprint`
          AND `account_id` that is not already in canonical Excel.
        - Rejects previously `COMMITTED` evidence fingerprints (never re-reserves committed evidence).
        - NEVER reactivates a retired ID (`*_RETIRED`): mints a fresh higher ID instead!
        """
        from .recovery import assert_no_unresolved_recovery_state

        with ExecutionLock(self.paths.temporary_dir, owner_script="registry.py", wait_timeout=5.0):
            assert_no_unresolved_recovery_state(
                self.paths, operation=f"reserve transaction number for {account_id}"
            )
            wb = self._load_wb()
            acc = next(
                (a for a in self._accounts_from_wb(wb, include_closed=True) if a.account_id.upper() == account_id.strip().upper()),
                None,
            )
            if acc is None:
                raise ValueError(f"Unknown account_id for reservation: {account_id!r}")

            canonical_txs = self.scan_all_canonical_transactions(wb)
            canonical_nums = {o["tx_num"] for o in canonical_txs if o["tx_num"] is not None}
            reservations = self.list_reservations(wb)

            if source_fingerprint:
                fp_matches = [r for r in reservations if r["source_fingerprint"] == source_fingerprint]
                # 1) Never re-reserve already-committed evidence!
                for r in fp_matches:
                    if r["status"].upper() == "COMMITTED" or (
                        r["tx_num"] is not None and r["tx_num"] in canonical_nums
                    ):
                        raise ValueError(
                            f"Evidence fingerprint {source_fingerprint[:12]}... was already COMMITTED "
                            f"under Transaction '{r['tx_id']}' ({r['account_id']}); cannot reserve again."
                        )
                # 2) Idempotent return ONLY for an active RESERVED row owned by the SAME account!
                for r in fp_matches:
                    if r["status"].upper() == "RESERVED":
                        if r["account_id"].upper() != acc.account_id.upper():
                            raise PermissionError(
                                f"Evidence fingerprint {source_fingerprint[:12]}... is actively reserved "
                                f"under Transaction '{r['tx_id']}' for account '{r['account_id']}', "
                                f"NOT '{acc.account_id}'."
                            )
                        return r["normalized_tx_id"]
                # 3) If all matching rows are RETIRED (*_RETIRED), fall through to mint a brand-new ID!

            next_num = self._highest_observed_tx_number(wb, canonical_txs=canonical_txs) + 1
            tx_id = format_canonical_tx_id(next_num)
            self._set_counter_monotonic(wb, next_num)

            ws_res = wb["Number Reservations"]
            next_row = ws_res.max_row + 1
            row_vals = [
                tx_id,
                acc.account_id,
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
        """Update reservation status (`RESERVED`, `COMMITTED`, `CANCELLED_ID_RETIRED`, `ROLLED_BACK_ID_RETIRED`).

        CRITICAL INVARIANTS:
        - A retired ID (`*_RETIRED`) can NEVER become active again!
        - A `COMMITTED` ID can NEVER revert to `RESERVED`!
        - Counter advances monotonically and never decreases!
        """
        new_status = str(status).strip().upper()
        with ExecutionLock(self.paths.temporary_dir, owner_script="registry.py", wait_timeout=5.0):
            wb = self._load_wb()
            ws_res = wb["Number Reservations"]
            norm_id = normalize_tx_id(tx_id)
            found_row: Optional[int] = None
            for row_idx in range(3, ws_res.max_row + 1):
                cell_id = str(ws_res.cell(row=row_idx, column=1).value or "").strip()
                if cell_id and tx_ids_equivalent(cell_id, norm_id):
                    existing_status = str(ws_res.cell(row=row_idx, column=3).value or "").strip().upper()
                    if is_retired_reservation_status(existing_status) and not is_retired_reservation_status(new_status):
                        raise ValueError(
                            f"RETIRED ID VIOLATION: Transaction ID '{norm_id}' is permanently "
                            f"retired ({existing_status}) and cannot transition to '{new_status}'."
                        )
                    if existing_status == "COMMITTED" and new_status == "RESERVED":
                        raise ValueError(
                            f"Committed Transaction ID '{norm_id}' cannot revert to RESERVED."
                        )
                    ws_res.cell(row=row_idx, column=3, value=new_status)
                    found_row = row_idx
                    break

            num = parse_canonical_tx_number(norm_id)
            highest = self._highest_observed_tx_number(wb)
            if num is not None:
                self._set_counter_monotonic(wb, max(highest, num))

            if found_row is None:
                r = ws_res.max_row + 1
                for c_idx, val in enumerate(
                    [norm_id, "", new_status, datetime.now().isoformat(timespec="seconds"), "", "", "", "[]"],
                    start=1,
                ):
                    ws_res.cell(row=r, column=c_idx, value=val)
                _style_data_row(ws_res, r, len(RESERVATION_HEADERS), zebra=(r % 2 == 0))
            self._save_wb(wb)

    def ensure_tx_id_registered(
        self,
        tx_id: str,
        account_id: str,
        status: str = "COMMITTED",
        *,
        source_fingerprint: str = "",
        local_date_str: str = "",
        local_time_str: str = "",
        original_filenames: Optional[List[str]] = None,
    ) -> None:
        """Record a committed/reserved canonical ID while strictly blocking retired-ID reactivation,
        duplicate commits, and cross-account reservation hijacking.
        """
        new_status = str(status).strip().upper()
        norm_id = normalize_tx_id(tx_id)
        acc_up = account_id.strip().upper()

        with ExecutionLock(self.paths.temporary_dir, owner_script="registry.py", wait_timeout=5.0):
            wb = self._load_wb()
            ws_res = wb["Number Reservations"]
            highest = self._highest_observed_tx_number(wb)
            num = parse_canonical_tx_number(norm_id)
            if num is not None:
                self._set_counter_monotonic(wb, max(highest, num))

            for row_idx in range(3, ws_res.max_row + 1):
                existing_id = str(ws_res.cell(row=row_idx, column=1).value or "").strip()
                if existing_id and tx_ids_equivalent(existing_id, norm_id):
                    existing_acc = str(ws_res.cell(row=row_idx, column=2).value or "").strip()
                    existing_status = str(ws_res.cell(row=row_idx, column=3).value or "").strip().upper()
                    if is_retired_reservation_status(existing_status):
                        raise ValueError(
                            f"RETIRED ID VIOLATION: Refusing to reactivate retired Transaction ID "
                            f"'{norm_id}' ({existing_status}) as '{new_status}'."
                        )
                    if existing_status == "COMMITTED" and new_status == "COMMITTED":
                        raise ValueError(
                            f"DUPLICATE COMMIT VIOLATION: Transaction ID '{norm_id}' is already COMMITTED."
                        )
                    if existing_acc and acc_up and existing_acc.upper() != acc_up:
                        raise PermissionError(
                            f"RESERVATION OWNERSHIP ERROR: Transaction ID '{norm_id}' belongs to "
                            f"account '{existing_acc}', not '{account_id}'."
                        )
                    if not existing_acc and account_id:
                        ws_res.cell(row=row_idx, column=2, value=account_id)
                    ws_res.cell(row=row_idx, column=3, value=new_status)
                    if source_fingerprint and not str(ws_res.cell(row=row_idx, column=7).value or "").strip():
                        ws_res.cell(row=row_idx, column=7, value=source_fingerprint)
                    if local_date_str and not str(ws_res.cell(row=row_idx, column=5).value or "").strip():
                        ws_res.cell(row=row_idx, column=5, value=local_date_str)
                    if local_time_str and not str(ws_res.cell(row=row_idx, column=6).value or "").strip():
                        ws_res.cell(row=row_idx, column=6, value=local_time_str)
                    if original_filenames:
                        existing_cell = ws_res.cell(row=row_idx, column=8).value
                        existing_f = str(existing_cell).strip() if existing_cell is not None else ""
                        if not existing_f:
                            cur_list: List[Any] = []
                        else:
                            try:
                                cur_list = json.loads(existing_f)
                            except json.JSONDecodeError as exc:
                                raise CanonicalIntegrityError(
                                    f"Corrupted 'Original Filenames JSON' in Number Reservations row {row_idx} "
                                    f"(Tx {norm_id}): {exc}"
                                ) from exc
                            if not isinstance(cur_list, list):
                                raise CanonicalIntegrityError(
                                    f"Corrupted 'Original Filenames JSON' in Number Reservations row {row_idx} "
                                    f"(Tx {norm_id}): expected JSON list."
                                )
                        merged = list(dict.fromkeys([*cur_list, *original_filenames]))
                        ws_res.cell(row=row_idx, column=8, value=json.dumps(merged))
                    self._save_wb(wb)
                    return

            r = ws_res.max_row + 1
            vals = [
                norm_id,
                account_id,
                new_status,
                datetime.now().isoformat(timespec="seconds"),
                local_date_str,
                local_time_str,
                source_fingerprint,
                json.dumps(original_filenames or []),
            ]
            for c_idx, val in enumerate(vals, start=1):
                ws_res.cell(row=r, column=c_idx, value=val)
            _style_data_row(ws_res, r, len(RESERVATION_HEADERS), zebra=(r % 2 == 0))
            self._save_wb(wb)

    # --- Section 30 & Audit Round 2/3: Account Management, Closing Reconciliation & Crash Recovery ---

    def _plan_account_provisioning(
        self, account: AccountRecord, year: int = 2026
    ) -> Tuple[List[Path], Optional[Path]]:
        """Determine every new directory and workbook file that provisioning will create BEFORE mutating disk."""
        ev_dir = self.paths.account_evidence_dir(account.relative_folder, year)
        st_dir = self.paths.account_statements_dir(account.relative_folder, year)
        raw_dir = self.paths.account_raw_dir(account.relative_folder)

        planned_dirs: List[Path] = []
        for target_d in (ev_dir, st_dir, raw_dir):
            chain: List[Path] = []
            cur = target_d
            while not cur.exists() and cur != cur.parent:
                chain.append(cur)
                cur = cur.parent
            for d in reversed(chain):
                if d not in planned_dirs:
                    planned_dirs.append(d)

        wb_path = self.paths.account_workbook(account.relative_folder, year)
        planned_wb = wb_path if not wb_path.exists() else None
        return planned_dirs, planned_wb

    def _provision_account_folders_and_workbook(
        self, account: AccountRecord, year: int = 2026
    ) -> Tuple[Path, Path]:
        """Create universal account folder structure & blank yearly workbook."""
        from .excel_engine import create_blank_account_workbook

        acc_dir = self.paths.account_folder(account.relative_folder)
        ev_dir = self.paths.account_evidence_dir(account.relative_folder, year)
        st_dir = self.paths.account_statements_dir(account.relative_folder, year)
        raw_dir = self.paths.account_raw_dir(account.relative_folder)

        for target_d in (ev_dir, st_dir, raw_dir):
            target_d.mkdir(parents=True, exist_ok=True)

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
        allow_replacement_for_closed: bool = True,
        simulate_failure_stage: Optional[str] = None,
        simulate_interrupt_stage: Optional[str] = None,
    ) -> AccountRecord:
        if not approved:
            raise PermissionError("Owner approval is required before adding a new account.")

        inst = _validate_safe_path_segment("Institution name", institution)
        acc_name = _validate_safe_path_segment("Account name", account_name)
        ccy = currency.strip().upper()
        if not re.fullmatch(r"[A-Z]{3,5}", ccy):
            raise ValueError("Valid 3-5 letter currency code (e.g. SAR, MYR, PKR) is required.")

        from .recovery import TemporaryRollbackSession, assert_no_unresolved_recovery_state

        with ExecutionLock(self.paths.temporary_dir, owner_script="registry.py", wait_timeout=5.0):
            assert_no_unresolved_recovery_state(
                self.paths, operation=f"add account {inst} - {acc_name} ({ccy})"
            )
            wb = self._load_wb()
            existing = self._accounts_from_wb(wb, include_closed=True)
            new_id = self.next_account_id(wb)

            explicit_folder = relative_folder is not None and bool(relative_folder.strip())
            if explicit_folder:
                rel_folder = _validate_account_relative_folder(self.paths, relative_folder or "")
            else:
                if account_type == "Physical Cash":
                    base_folder = f"Accounts/Physical Cash/{ccy}"
                elif acc_name.lower() in ("main account", "e-wallet"):
                    base_folder = f"Accounts/{inst}"
                else:
                    base_folder = f"Accounts/{inst}/{acc_name}"
                rel_folder = _validate_account_relative_folder(self.paths, base_folder)

            # Check collision against existing accounts
            colliding = next(
                (ex for ex in existing if ex.relative_folder.lower() == rel_folder.lower()),
                None,
            )
            if colliding is not None:
                if (
                    not explicit_folder
                    and allow_replacement_for_closed
                    and colliding.status.lower() == "closed"
                    and account_type != "Physical Cash"
                ):
                    # Replacement account at the same financial institution: preserve old ID & folder!
                    rel_folder = _validate_account_relative_folder(
                        self.paths, f"Accounts/{inst}/{acc_name} ({new_id})"
                    )
                    if not display_name:
                        display_name = (
                            f"{inst} ({new_id})"
                            if acc_name.lower() in ("main account", "e-wallet")
                            else f"{inst} - {acc_name} ({new_id})"
                        )
                else:
                    raise ValueError(
                        f"Folder '{rel_folder}' is already registered to {colliding.account_id} "
                        f"({colliding.display_name}, status={colliding.status}). "
                        "Never overwrite an existing or closed account."
                    )

            # Also ensure target directory does not already contain another account's files
            acc_dir_check = self.paths.account_folder(rel_folder)
            if acc_dir_check.exists() and any(acc_dir_check.iterdir()):
                # Only reject if another account already lives inside the exact same year/raw layout
                if (acc_dir_check / "Z-Raw").exists() or (acc_dir_check / str(year)).exists():
                    raise ValueError(
                        f"Directory '{rel_folder}' already contains account records on disk; "
                        "choose a distinct account name or folder."
                    )

            if not display_name:
                if account_type == "Physical Cash":
                    display_name = f"Physical Cash ({ccy})"
                elif acc_name.lower() in ("main account", "e-wallet"):
                    display_name = inst
                else:
                    display_name = f"{inst} - {acc_name}"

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
                relative_folder=rel_folder,
                notes=notes or "Added via Account Management",
            )

            planned_dirs, planned_wb = self._plan_account_provisioning(record, year=year)
            session = TemporaryRollbackSession(
                self.paths,
                tx_id=f"ACC_ADD_{new_id}",
                account_id=new_id,
                checkpoint_filename=f"checkpoint_account_add_{new_id}.json",
                session_prefix=f"account_add_{new_id}",
            )
            session.operation_type = "account_management"
            session.start(extra_meta={"account_action": "add", "account_id": new_id, "relative_folder": rel_folder})
            try:
                session.snapshot_existing_file(self.registry_path)
                for d in planned_dirs:
                    session.register_planned_created_dir(d)
                if planned_wb is not None:
                    session.register_planned_created_file(planned_wb)
                session.update_stage("STAGED")

                if simulate_failure_stage == "BEFORE_PROVISION":
                    raise RuntimeError("Simulated failure before folder provisioning.")
                if simulate_interrupt_stage == "BEFORE_PROVISION":
                    raise InterruptedError("Simulated interruption before folder provisioning.")

                self._provision_account_folders_and_workbook(record, year=year)

                if simulate_failure_stage == "AFTER_PROVISION_BEFORE_REGISTRY":
                    raise RuntimeError("Simulated failure after folder provisioning before registry update.")
                if simulate_interrupt_stage == "AFTER_PROVISION_BEFORE_REGISTRY":
                    raise InterruptedError("Simulated interruption after folder provisioning before registry update.")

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

                if simulate_failure_stage == "AFTER_REGISTRY_SAVE":
                    raise RuntimeError("Simulated failure immediately after registry save.")
                if simulate_interrupt_stage == "AFTER_REGISTRY_SAVE":
                    raise InterruptedError("Simulated interruption immediately after registry save.")

                session.update_stage("COMPLETED")
                session.cleanup()
                return record
            except InterruptedError:
                raise
            except Exception:
                session.rollback()
                raise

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
            notes="Physical cash currency balance (remains active even at 0.00 balance)",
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
        inst = _validate_safe_path_segment("Institution name", institution)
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

    def inspect_account_closing_position(self, account_id: str) -> Dict[str, Any]:
        """Independently inspect an account's canonical Excel balance, unresolved transactions,
        active reservations, retained raw evidence, and outstanding obligations before closure.
        """
        acc = self.get_account(account_id)
        if acc is None:
            raise KeyError(f"Account ID not found: {account_id}")

        # 1. Read canonical Excel records across all years to determine actual remaining balance
        acc_dir = self.paths.account_folder(acc.relative_folder)
        actual_balance: Optional[Decimal] = None
        latest_year: Optional[int] = None
        latest_sheet: Optional[str] = None
        year_balances: Dict[int, Optional[str]] = {}

        if acc_dir.exists():
            year_dirs = sorted(
                (p for p in acc_dir.iterdir() if p.is_dir() and p.name.isdigit()),
                key=lambda p: int(p.name),
            )
            for y_dir in year_dirs:
                wb_path = y_dir / f"{y_dir.name}.xlsx"
                if not wb_path.exists():
                    continue
                bal, sh_name, _ = get_latest_account_balance(wb_path)
                year_balances[int(y_dir.name)] = str(quantize_money(bal)) if bal is not None else None
                if bal is not None:
                    actual_balance = quantize_money(bal)
                    latest_year = int(y_dir.name)
                    latest_sheet = sh_name

        # 2. Check unresolved processing checkpoints referencing this account
        unresolved_checkpoints: List[Dict[str, Any]] = []
        if self.paths.temporary_dir.exists():
            for cp in sorted(self.paths.temporary_dir.glob("checkpoint_*.json")):
                try:
                    data = json.loads(cp.read_text(encoding="utf-8"))
                    if data.get("stage") == "COMPLETED":
                        continue
                    cp_acc = str(data.get("account_id") or "").upper()
                    cp_meta_cp = str((data.get("meta") or {}).get("counterparty_account_id") or "").upper()
                    if acc.account_id.upper() in (cp_acc, cp_meta_cp):
                        unresolved_checkpoints.append(
                            {
                                "checkpoint": self.paths.to_relative_posix(cp),
                                "transaction_id": data.get("transaction_id"),
                                "stage": data.get("stage"),
                            }
                        )
                except Exception:
                    unresolved_checkpoints.append(
                        {"checkpoint": self.paths.to_relative_posix(cp), "stage": "UNREADABLE"}
                    )

        # 3. Check active uncommitted reservations for this account
        active_reservations = [
            {
                "tx_id": r["tx_id"],
                "status": r["status"],
                "local_date": r["local_date"],
            }
            for r in self.list_reservations()
            if r["account_id"].upper() == acc.account_id.upper() and r["status"].upper() == "RESERVED"
        ]

        # 4. Check retained raw evidence files sitting in Z-Raw/
        raw_dir = self.paths.account_raw_dir(acc.relative_folder)
        retained_raw_files: List[str] = []
        if raw_dir.exists():
            for fp in sorted(raw_dir.iterdir()):
                if fp.is_file() and not fp.name.startswith("."):
                    retained_raw_files.append(self.paths.to_relative_posix(fp))

        # 5. Check outstanding obligations anchored to this account (via canonical Excel!)
        from .settlements import find_all_obligations

        outstanding_obligations = [
            {
                "transaction_id": item["transaction_id"],
                "obligation_id": item["obligation"].obligation_id,
                "obligation_type": item["obligation"].obligation_type,
                "counterparty": item["obligation"].counterparty,
                "remaining_amount": str(item["obligation"].remaining_amount),
                "currency": item["obligation"].currency,
                "status": item["obligation"].status,
            }
            for item in find_all_obligations(self.paths, self, only_open=True)
            if item["account_id"].upper() == acc.account_id.upper()
        ]

        blocking_reasons: List[str] = []
        if acc.status.lower() == "closed":
            blocking_reasons.append(f"Account {acc.account_id} is already closed.")
        if actual_balance is not None and actual_balance != ZERO:
            blocking_reasons.append(
                f"Non-zero canonical balance: {actual_balance:.2f} {acc.currency} "
                f"(year {latest_year}, sheet '{latest_sheet}'). Record a closing transfer, "
                "cash withdrawal, bank charge, or other legitimate movement to reconcile to 0.00 first."
            )
        if unresolved_checkpoints:
            blocking_reasons.append(
                f"Unresolved interrupted transaction checkpoint(s) exist for {acc.account_id}: "
                f"{[c['checkpoint'] for c in unresolved_checkpoints]}"
            )
        if active_reservations:
            blocking_reasons.append(
                f"Active uncommitted transaction reservation(s) exist for {acc.account_id}: "
                f"{[r['tx_id'] for r in active_reservations]}"
            )
        if retained_raw_files:
            blocking_reasons.append(
                f"{len(retained_raw_files)} raw evidence file(s) remain in Z-Raw/: {retained_raw_files}"
            )
        if outstanding_obligations:
            blocking_reasons.append(
                f"{len(outstanding_obligations)} open obligation(s) remain on {acc.account_id}: "
                f"{[o['obligation_id'] for o in outstanding_obligations]}"
            )

        return {
            "account": acc.to_dict(),
            "actual_balance": str(actual_balance) if actual_balance is not None else None,
            "is_uninitialized": actual_balance is None,
            "is_zero_balance": (actual_balance is None or actual_balance == ZERO),
            "currency": acc.currency,
            "latest_year": latest_year,
            "latest_sheet": latest_sheet,
            "year_balances": year_balances,
            "unresolved_checkpoints": unresolved_checkpoints,
            "active_reservations": active_reservations,
            "retained_raw_files": retained_raw_files,
            "outstanding_obligations": outstanding_obligations,
            "is_physical_cash": acc.account_type == "Physical Cash",
            "ready_to_close": len(blocking_reasons) == 0 and acc.account_type != "Physical Cash",
            "blocking_reasons": blocking_reasons,
        }

    def close_account(
        self,
        account_id: str,
        closing_date: Optional[str] = None,
        reconciled_balance_note: str = "",
        approved: bool = False,
        *,
        allow_open_obligations: bool = False,
        allow_retained_raw: bool = False,
        confirm_close_physical_cash: bool = False,
        simulate_interrupt_stage: Optional[str] = None,
    ) -> AccountRecord:
        """Independently reconcile canonical balance & closing position, then mark account Closed
        without ever deleting its folder or historical workbooks.

        NEVER silently converts a non-zero balance into zero.
        """
        if not approved:
            raise PermissionError("Owner approval is required before closing an account.")

        from .recovery import TemporaryRollbackSession, assert_no_unresolved_recovery_state

        with ExecutionLock(self.paths.temporary_dir, owner_script="registry.py", wait_timeout=5.0):
            assert_no_unresolved_recovery_state(self.paths, operation=f"close account {account_id}")
            position = self.inspect_account_closing_position(account_id)
            acc_info = position["account"]
            if acc_info["status"].lower() == "closed":
                raise ValueError(f"Account {account_id} is already closed.")

            # Physical Cash currencies remain active even when balance is 0.00!
            if position["is_physical_cash"] and not confirm_close_physical_cash:
                raise ValueError(
                    f"Physical Cash account '{account_id}' ({acc_info['display_name']}) remains Active "
                    "even when its balance is 0.00. Closing a physical cash currency requires explicit "
                    "owner override (`confirm_close_physical_cash=True`)."
                )

            # HARD GUARD: Never close with non-zero balance!
            if not position["is_zero_balance"]:
                raise ValueError(
                    f"Cannot close account {account_id} ({acc_info['display_name']}): actual canonical "
                    f"balance is {position['actual_balance']} {position['currency']} (must be 0.00). "
                    "Record a closing transfer, cash withdrawal, bank charge, or other legitimate "
                    "closing movement first; never silently zero a non-zero balance."
                )

            # HARD GUARD: Never close with unresolved interrupted checkpoints or active reservations!
            if position["unresolved_checkpoints"]:
                raise ValueError(
                    f"Cannot close account {account_id}: unresolved interrupted transaction(s) exist: "
                    f"{position['unresolved_checkpoints']}"
                )
            if position["active_reservations"]:
                raise ValueError(
                    f"Cannot close account {account_id}: uncommitted active reservation(s) exist: "
                    f"{position['active_reservations']}. Commit or retire them before closing."
                )
            if position["retained_raw_files"] and not allow_retained_raw:
                raise ValueError(
                    f"Cannot close account {account_id}: retained raw evidence file(s) remain in Z-Raw/: "
                    f"{position['retained_raw_files']}. Process or clean them up before closing."
                )
            if position["outstanding_obligations"] and not allow_open_obligations:
                raise ValueError(
                    f"Cannot close account {account_id}: {len(position['outstanding_obligations'])} "
                    f"outstanding obligation(s) remain unresolved: {position['outstanding_obligations']}. "
                    "Resolve or explicitly acknowledge them before closing."
                )

            acc_up = account_id.strip().upper()
            session = TemporaryRollbackSession(
                self.paths,
                tx_id=f"ACC_CLOSE_{acc_up}",
                account_id=acc_up,
                checkpoint_filename=f"checkpoint_account_close_{acc_up}.json",
                session_prefix=f"account_close_{acc_up}",
            )
            session.operation_type = "account_management"
            session.start(extra_meta={"account_action": "close", "account_id": acc_up})
            try:
                session.snapshot_existing_file(self.registry_path)
                session.update_stage("STAGED")
                wb = self._load_wb()
                ws = wb["Accounts"]
                close_dt = closing_date or date.today().isoformat()
                bal_label = (
                    f"0.00 {position['currency']}"
                    if position["actual_balance"] is not None
                    else "Uninitialized (no transactions)"
                )
                for row_idx in range(3, ws.max_row + 1):
                    if str(ws.cell(row=row_idx, column=1).value or "").strip().upper() == acc_up:
                        ws.cell(row=row_idx, column=7, value="Closed")
                        ws.cell(row=row_idx, column=10, value=close_dt)
                        existing_note = str(ws.cell(row=row_idx, column=12).value or "").strip()
                        extra = f"Closed on {close_dt} (Verified canonical balance: {bal_label}"
                        if reconciled_balance_note:
                            extra += f"; {reconciled_balance_note}"
                        extra += ")"
                        ws.cell(row=row_idx, column=12, value=f"{existing_note}; {extra}".strip("; "))
                        _style_data_row(ws, row_idx, len(ACCOUNT_HEADERS), closed=True)
                        self._save_wb(wb)
                        if simulate_interrupt_stage == "AFTER_REGISTRY_SAVE":
                            raise InterruptedError("Simulated interruption immediately after closing account.")
                        session.update_stage("COMPLETED")
                        session.cleanup()
                        acc = self.get_account(account_id)
                        assert acc is not None
                        return acc
                raise KeyError(f"Account ID not found: {account_id}")
            except InterruptedError:
                raise
            except Exception:
                session.rollback()
                raise

    def reactivate_account(
        self,
        account_id: str,
        reason: str = "",
        approved: bool = False,
        *,
        simulate_interrupt_stage: Optional[str] = None,
    ) -> AccountRecord:
        """Reactivate a genuinely same previously closed account."""
        if not approved:
            raise PermissionError("Owner approval is required before reactivating an account.")
        from .recovery import TemporaryRollbackSession, assert_no_unresolved_recovery_state

        with ExecutionLock(self.paths.temporary_dir, owner_script="registry.py", wait_timeout=5.0):
            assert_no_unresolved_recovery_state(self.paths, operation=f"reactivate account {account_id}")
            acc_up = account_id.strip().upper()
            session = TemporaryRollbackSession(
                self.paths,
                tx_id=f"ACC_REACTIVATE_{acc_up}",
                account_id=acc_up,
                checkpoint_filename=f"checkpoint_account_reactivate_{acc_up}.json",
                session_prefix=f"account_reactivate_{acc_up}",
            )
            session.operation_type = "account_management"
            session.start(extra_meta={"account_action": "reactivate", "account_id": acc_up})
            try:
                session.snapshot_existing_file(self.registry_path)
                session.update_stage("STAGED")
                wb = self._load_wb()
                ws = wb["Accounts"]
                for row_idx in range(3, ws.max_row + 1):
                    if str(ws.cell(row=row_idx, column=1).value or "").strip().upper() == acc_up:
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
                        if simulate_interrupt_stage == "AFTER_REGISTRY_SAVE":
                            raise InterruptedError("Simulated interruption immediately after reactivating account.")
                        session.update_stage("COMPLETED")
                        session.cleanup()
                        acc = self.get_account(account_id)
                        assert acc is not None
                        return acc
                raise KeyError(f"Account ID not found: {account_id}")
            except InterruptedError:
                raise
            except Exception:
                session.rollback()
                raise

    def rename_account(
        self,
        account_id: str,
        new_account_name: str,
        new_display_name: Optional[str] = None,
        approved: bool = False,
        *,
        simulate_interrupt_stage: Optional[str] = None,
    ) -> AccountRecord:
        """Rename account metadata while preserving permanent Account ID and folder history."""
        if not approved:
            raise PermissionError("Owner approval is required before renaming an account.")
        clean_name = _validate_safe_path_segment("New account name", new_account_name)
        from .recovery import TemporaryRollbackSession, assert_no_unresolved_recovery_state

        with ExecutionLock(self.paths.temporary_dir, owner_script="registry.py", wait_timeout=5.0):
            assert_no_unresolved_recovery_state(self.paths, operation=f"rename account {account_id}")
            acc_up = account_id.strip().upper()
            session = TemporaryRollbackSession(
                self.paths,
                tx_id=f"ACC_RENAME_{acc_up}",
                account_id=acc_up,
                checkpoint_filename=f"checkpoint_account_rename_{acc_up}.json",
                session_prefix=f"account_rename_{acc_up}",
            )
            session.operation_type = "account_management"
            session.start(extra_meta={"account_action": "rename", "account_id": acc_up})
            try:
                session.snapshot_existing_file(self.registry_path)
                session.update_stage("STAGED")
                wb = self._load_wb()
                ws = wb["Accounts"]
                for row_idx in range(3, ws.max_row + 1):
                    if str(ws.cell(row=row_idx, column=1).value or "").strip().upper() == acc_up:
                        old_name = str(ws.cell(row=row_idx, column=3).value or "")
                        ws.cell(row=row_idx, column=3, value=clean_name)
                        if new_display_name:
                            ws.cell(row=row_idx, column=4, value=new_display_name.strip())
                        existing_note = str(ws.cell(row=row_idx, column=12).value or "").strip()
                        extra = f"Renamed from '{old_name}' on {date.today().isoformat()}"
                        ws.cell(row=row_idx, column=12, value=f"{existing_note}; {extra}".strip("; "))
                        self._save_wb(wb)
                        if simulate_interrupt_stage == "AFTER_REGISTRY_SAVE":
                            raise InterruptedError("Simulated interruption immediately after renaming account.")
                        session.update_stage("COMPLETED")
                        session.cleanup()
                        acc = self.get_account(account_id)
                        assert acc is not None
                        return acc
                raise KeyError(f"Account ID not found: {account_id}")
            except InterruptedError:
                raise
            except Exception:
                session.rollback()
                raise
