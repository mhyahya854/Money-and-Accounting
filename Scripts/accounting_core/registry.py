"""Permanent Account Registry (`Account Registry.xlsx`) & System State management.

Provides dynamic account discovery (zero hardcoded accounts in workflow scripts),
permanent never-reused Account IDs, Excel-canonical global transaction numbering
and concurrency-safe reservation integrity, and reconciled Account Lifecycle
operations protected by ExecutionLock and temporary rollback.
"""

from __future__ import annotations

import hashlib
import json
import os
import re
import socket
from datetime import date, datetime
from decimal import Decimal
from pathlib import Path
from typing import Any, Callable, Dict, List, Optional, Tuple

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

from .constants import (
    CANONICAL_START_DATE_STATE_KEY,
    LEDGER_TIMEZONE_STATE_KEY,
    SAME_CURRENCY_TRANSFER_TYPES,
    START_DATE_MIGRATION_HISTORY_KEY,
    TRANSFER_TRANSACTION_TYPES,
    is_date_canonical,
    parse_canonical_start_date,
    validate_iana_timezone,
    validate_supported_schema_version,
)
from .excel_engine import (
    _coerce_excel_date,
    _infer_flow_from_formula,
    atomic_save_workbook,
    get_latest_account_balance,
    set_text_cell,
)
from .fast_xlsx import accelerate_workbook_styles, load_fast_canonical_workbook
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
from .paths import (
    ProjectPaths,
    discover_account_workbooks,
    format_unreadable_wb_error,
    is_symlink_or_junction,
)


class CanonicalIntegrityError(RuntimeError):
    """Raised when canonical accounting records or required evidence cannot be read or validated."""

    def __init__(self, message: str, errors: Optional[List[str]] = None):
        super().__init__(message)
        self.errors: List[str] = list(errors) if errors else [message]


class LedgerSetupError(CanonicalIntegrityError):
    """Raised when required per-ledger setup settings are missing, blank, or invalid."""


class LedgerCompatibilityError(LedgerSetupError):
    """Raised when existing ledger settings or legacy records conflict with compatibility rules."""


_WINDOWS_RESERVED_NAMES = frozenset(
    {
        "CON", "PRN", "AUX", "NUL",
        "COM1", "COM2", "COM3", "COM4", "COM5", "COM6", "COM7", "COM8", "COM9",
        "LPT1", "LPT2", "LPT3", "LPT4", "LPT5", "LPT6", "LPT7", "LPT8", "LPT9",
    }
)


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
        if curr.exists() and is_symlink_or_junction(curr):
            raise ValueError(f"Symlink/junction prohibited in account path: {curr}")

    return "/".join(["Accounts", *rel_inside.parts])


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

DEFAULT_MAX_ACTIVE_RESERVATION_ROWS = 50_000
MAX_YEARLY_ARCHIVE_ROWS = 500_000  # shortcut: 500k rows per yearly reservation archive part before splitting into _partN, revisit if single-year volume approaches 500k transactions

_REQUIRED_REGISTRY_SHEETS = ("Accounts", "System State", "Number Reservations")
_UNIQUE_STATE_KEYS = (
    "Last Assigned Canonical Transaction Number",
    CANONICAL_START_DATE_STATE_KEY,
    LEDGER_TIMEZONE_STATE_KEY,
    "Registry Schema Version",
)

STATE_KEYS_DEFAULTS = [
    ("Last Assigned Canonical Transaction Number", "0", "Global monotonic counter; never resets or reuses IDs."),
    (
        CANONICAL_START_DATE_STATE_KEY,
        "",
        "Required owner-supplied ISO YYYY-MM-DD local date; transactions on or after this date are canonical.",
    ),
    (
        LEDGER_TIMEZONE_STATE_KEY,
        "",
        "Optional owner-supplied IANA timezone (e.g. UTC, America/New_York); never overrides verified transaction local time.",
    ),
    ("Current Active Income Cycle", "", "Current active income cycle name; set when confirmed by the owner."),
    ("Master Sync SHA256 (JSON)", "{}", "SHA-256 fingerprints of last generated Master workbooks by year."),
    ("Bank Statement Registry SHA256 (JSON)", "{}", "SHA-256 fingerprints of finalized bank statement registries by account."),
    ("Reservation Archive Index (JSON)", "{}", "Yearly archived reservation workbooks preserving 100+ year bounded capacity."),
    (
        START_DATE_MIGRATION_HISTORY_KEY,
        "[]",
        "Audit log of explicit, reconciled, owner-approved Canonical Accounting Start Date migrations.",
    ),
    ("External Backup Root", "", "Optional external backup root verified prior to irreversible raw evidence deletion."),
    ("Ledger Revision", "0", "Monotonic registry write revision for multi-computer sync conflict detection."),
    ("Last Writer Host", "", "Hostname of the last computer that updated Account Registry.xlsx."),
    ("Registry Schema Version", "1.0.0", "Account Registry workbook format version."),
]

_SYNC_CONFLICT_FILE_RE = re.compile(
    r"(?:conflicted\s+copy|sync[-_.]conflict|conflict\s+copy|[-_.]conflict[-_.])",
    re.IGNORECASE,
)


def detect_sync_conflict_files(paths: ProjectPaths) -> List[str]:
    """Detect cloud-sync conflict duplicate files (Dropbox/Syncthing/OneDrive/iCloud) before writes."""
    conflicts: List[str] = []
    scan_roots: List[Path] = []
    if paths.root.exists():
        for entry in sorted(paths.root.iterdir()):
            if entry.is_file() and _SYNC_CONFLICT_FILE_RE.search(entry.name):
                conflicts.append(paths.to_relative_posix(entry))
    for sub in (paths.accounts_dir, paths.master_records_dir):
        if sub.exists():
            scan_roots.append(sub)
    for base in scan_roots:
        for root_str, _dirs, files in os.walk(base):
            r_path = Path(root_str)
            for fname in sorted(files):
                if _SYNC_CONFLICT_FILE_RE.search(fname):
                    conflicts.append(paths.to_relative_posix(r_path / fname))
    return sorted(set(conflicts))

_REG_HDR_FILL = PatternFill("solid", fgColor="1F3A5F")
_REG_HDR_FONT = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
_REG_HDR_SIDE = Side(style="thin", color="BCCCDC")
_REG_HDR_BORDER = Border(left=_REG_HDR_SIDE, right=_REG_HDR_SIDE, top=_REG_HDR_SIDE, bottom=_REG_HDR_SIDE)
_REG_HDR_ALIGN = Alignment(horizontal="center", vertical="center", wrap_text=True)

_REG_DATA_SIDE = Side(style="thin", color="D9E2EC")
_REG_DATA_BORDER = Border(left=_REG_DATA_SIDE, right=_REG_DATA_SIDE, top=_REG_DATA_SIDE, bottom=_REG_DATA_SIDE)
_REG_FILL_WHITE = PatternFill("solid", fgColor="FFFFFF")
_REG_FILL_ZEBRA = PatternFill("solid", fgColor="F7FAFC")
_REG_FILL_CLOSED = PatternFill("solid", fgColor="ECEFF1")
_REG_FONT_OPEN = Font(name="Calibri", size=10, color="102A43")
_REG_FONT_CLOSED = Font(name="Calibri", size=10, color="546E7A")
_REG_ALIGN_CENTER = Alignment(horizontal="center", vertical="center")
_REG_ALIGN_LEFT = Alignment(horizontal="left", vertical="center")


def _style_header_row(ws, row_idx: int, col_count: int) -> None:
    for col in range(1, col_count + 1):
        c = ws.cell(row=row_idx, column=col)
        c.fill = _REG_HDR_FILL
        c.font = _REG_HDR_FONT
        c.alignment = _REG_HDR_ALIGN
        c.border = _REG_HDR_BORDER
    ws.row_dimensions[row_idx].height = 24


def _style_data_row(ws, row_idx: int, col_count: int, zebra: bool = False, closed: bool = False) -> None:
    fill = _REG_FILL_CLOSED if closed else (_REG_FILL_ZEBRA if zebra else _REG_FILL_WHITE)
    font = _REG_FONT_CLOSED if closed else _REG_FONT_OPEN
    for col in range(1, col_count + 1):
        c = ws.cell(row=row_idx, column=col)
        c.fill = fill
        c.font = font
        c.border = _REG_DATA_BORDER
        c.alignment = _REG_ALIGN_CENTER if col in (1, 5, 6, 7, 8, 9, 10) else _REG_ALIGN_LEFT
    ws.row_dimensions[row_idx].height = 20


def create_account_registry_workbook(
    target_path: Path,
    *,
    canonical_start_date: Optional[str | date] = None,
    default_timezone: Optional[str] = None,
    allow_uninitialized_template: bool = False,
) -> Path:
    """Create a clean Account Registry workbook with ZERO personal accounts or balances.

    For live ledger initialization (`allow_uninitialized_template=False`, the default),
    the owner MUST supply a valid ISO `YYYY-MM-DD` `canonical_start_date`.
    Only blank template generation (`allow_uninitialized_template=True`) may leave
    `Canonical Accounting Start Date` blank.
    """
    start_date_str = ""
    if canonical_start_date is not None and str(canonical_start_date).strip() != "":
        start_date_str = parse_canonical_start_date(canonical_start_date).isoformat()
    elif not allow_uninitialized_template:
        raise LedgerSetupError(
            "Initializing a ledger requires an explicit owner-supplied 'canonical_start_date' "
            "(strict ISO YYYY-MM-DD). No default calendar date is assumed."
        )

    tz_str = ""
    if default_timezone is not None and str(default_timezone).strip() != "":
        tz_str = validate_iana_timezone(default_timezone)

    wb = accelerate_workbook_styles(openpyxl.Workbook())
    try:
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

        state_overrides = {
            CANONICAL_START_DATE_STATE_KEY: start_date_str,
            LEDGER_TIMEZONE_STATE_KEY: tz_str,
        }
        for i, (k, v, desc) in enumerate(STATE_KEYS_DEFAULTS, start=3):
            set_text_cell(ws_state, i, 1, k)
            set_text_cell(ws_state, i, 2, state_overrides.get(k, v))
            set_text_cell(ws_state, i, 3, desc)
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
    finally:
        wb.close()
    return target_path


def initialize_ledger(
    paths: ProjectPaths,
    *,
    canonical_start_date: str | date,
    default_timezone: Optional[str] = None,
    create_directories: bool = True,
) -> Dict[str, Any]:
    """Initialize a brand-new empty ledger with an explicit owner-supplied canonical start date.

    - Starts with ZERO accounts and ZERO balances.
    - Refuses to overwrite an existing `Account Registry.xlsx` so existing ledgers are preserved.
    """
    start_d = parse_canonical_start_date(canonical_start_date)
    tz_clean = (
        validate_iana_timezone(default_timezone)
        if default_timezone is not None and str(default_timezone).strip() != ""
        else None
    )
    if paths.account_registry.exists():
        raise FileExistsError(
            f"Account Registry already exists at '{paths.account_registry}'. "
            "Refusing to overwrite an existing ledger. Inspect it with '--command verify' or "
            "use '--command migrate-start-date' to perform an explicit reconciled cutoff migration."
        )
    if create_directories:
        paths.accounts_dir.mkdir(parents=True, exist_ok=True)
        paths.master_records_dir.mkdir(parents=True, exist_ok=True)
        paths.temporary_dir.mkdir(parents=True, exist_ok=True)

    with ExecutionLock(paths.temporary_dir, owner_script="registry.py", wait_timeout=5.0):
        if paths.account_registry.exists():
            raise FileExistsError(
                f"Account Registry already exists at '{paths.account_registry}'. "
                "Refusing to overwrite an existing ledger."
            )
        create_account_registry_workbook(
            paths.account_registry,
            canonical_start_date=start_d,
            default_timezone=tz_clean,
            allow_uninitialized_template=False,
        )
    return {
        "ok": True,
        "registry_path": paths.to_relative_posix(paths.account_registry),
        "canonical_start_date": start_d.isoformat(),
        "ledger_timezone": tz_clean,
        "account_count": 0,
    }


def _parse_counter_value(raw_val: Any) -> int:
    raw_str = str(raw_val).strip() if raw_val is not None else ""
    if not raw_str:
        return 0
    try:
        val = int(raw_str)
    except ValueError as exc:
        raise CanonicalIntegrityError(
            f"Corrupted 'Last Assigned Canonical Transaction Number' in Account Registry: {raw_val!r}"
        ) from exc
    if val < 0:
        raise CanonicalIntegrityError(
            f"Invalid negative 'Last Assigned Canonical Transaction Number' in Account Registry: {val}"
        )
    return val


def _parse_filenames_json(raw_cell: Any, row_idx: int, tx_id: str) -> List[str]:
    raw_files = str(raw_cell).strip() if raw_cell is not None else ""
    if not raw_files or raw_files == "[]":
        return []
    try:
        parsed = json.loads(raw_files)
    except json.JSONDecodeError as exc:
        raise CanonicalIntegrityError(
            f"Corrupted 'Original Filenames JSON' in Number Reservations row {row_idx} "
            f"(Tx {tx_id}): {exc}"
        ) from exc
    if not isinstance(parsed, list):
        raise CanonicalIntegrityError(
            f"Corrupted 'Original Filenames JSON' in Number Reservations row {row_idx} "
            f"(Tx {tx_id}): expected JSON list, got {type(parsed).__name__}."
        )
    return [str(x) for x in parsed]


def _append_reservation_row(
    ws_res,
    tx_id: str,
    account_id: str,
    status: str,
    *,
    local_date_str: str = "",
    local_time_str: str = "",
    source_fingerprint: str = "",
    original_filenames: Optional[List[str]] = None,
    row_idx: Optional[int] = None,
    reserved_at: Optional[str] = None,
) -> int:
    next_row = row_idx if row_idx is not None else (ws_res.max_row + 1)
    row_vals = [
        tx_id,
        account_id,
        status,
        reserved_at if reserved_at is not None else datetime.now().isoformat(timespec="seconds"),
        local_date_str,
        local_time_str,
        source_fingerprint,
        json.dumps(original_filenames or []),
    ]
    for c_idx, val in enumerate(row_vals, start=1):
        set_text_cell(ws_res, next_row, c_idx, val)
    _style_data_row(ws_res, next_row, len(RESERVATION_HEADERS), zebra=(next_row % 2 == 0))
    return next_row


def _create_reservation_archive_workbook(title_label: str) -> openpyxl.Workbook:
    wb = accelerate_workbook_styles(openpyxl.Workbook())
    ws = wb.active
    ws.title = "Number Reservations"
    ws.merge_cells("A1:H1")
    ws["A1"] = title_label
    ws["A1"].font = Font(name="Calibri", size=13, bold=True, color="102A43")
    ws["A1"].alignment = _REG_ALIGN_CENTER
    ws["A1"].fill = PatternFill("solid", fgColor="D9E2EC")
    ws.row_dimensions[1].height = 26
    for idx, h in enumerate(RESERVATION_HEADERS, start=1):
        ws.cell(row=2, column=idx, value=h)
    _style_header_row(ws, 2, len(RESERVATION_HEADERS))
    for idx, width in enumerate([16, 12, 14, 24, 14, 12, 36, 48], start=1):
        ws.column_dimensions[get_column_letter(idx)].width = width
    ws.freeze_panes = "A3"
    return wb


class AccountRegistry:
    """High-level interface to `Account Registry.xlsx` with Excel-canonical numbering & safe lifecycle."""

    def __init__(self, paths: ProjectPaths):
        self.paths = paths
        self.registry_path = paths.account_registry
        self._snap_sha: Optional[str] = None
        self._snap_accounts: List[AccountRecord] = []
        self._snap_state: Dict[str, str] = {}
        self._snap_state_rows: Dict[str, List[str]] = {}
        self._snap_res_raw: List[Tuple[int, Tuple[Any, ...]]] = []
        self._snap_res_parsed: Optional[List[Dict[str, Any]]] = None

    @staticmethod
    def _extract_state_rows(wb: openpyxl.Workbook) -> Tuple[Dict[str, str], Dict[str, List[str]]]:
        ws_state = wb["System State"]
        state: Dict[str, str] = {}
        rows_by_key: Dict[str, List[str]] = {}
        for row_idx in range(3, ws_state.max_row + 1):
            k = str(ws_state.cell(row=row_idx, column=1).value or "").strip()
            if k:
                val = ws_state.cell(row=row_idx, column=2).value
                if isinstance(val, datetime):
                    sval = val.date().isoformat()
                elif isinstance(val, date):
                    sval = val.isoformat()
                else:
                    sval = "" if val is None else str(val).strip()
                state[k] = sval
                rows_by_key.setdefault(k, []).append(sval)
        return state, rows_by_key

    def _load_wb(self) -> openpyxl.Workbook:
        if not self.registry_path.exists():
            raise FileNotFoundError(
                f"Account Registry not found: {self.registry_path}. "
                "Initialize a new ledger via 'Transaction.py --command init-ledger --start-date YYYY-MM-DD'."
            )
        try:
            return openpyxl.load_workbook(self.registry_path)
        except PermissionError as exc:
            raise PermissionError(
                f"Account Registry is locked or open in another application: {self.registry_path}"
            ) from exc

    def _bump_revision_in_wb(self, wb: openpyxl.Workbook) -> int:
        if "System State" not in wb.sheetnames:
            return 0
        ws_state = wb["System State"]
        rev_row: Optional[int] = None
        host_row: Optional[int] = None
        cur_rev = 0
        for row_idx in range(3, ws_state.max_row + 1):
            k = str(ws_state.cell(row=row_idx, column=1).value or "").strip()
            if k == "Ledger Revision":
                rev_row = row_idx
                raw_v = str(ws_state.cell(row=row_idx, column=2).value or "0").strip()
                cur_rev = int(raw_v) if raw_v.isdigit() else 0
            elif k == "Last Writer Host":
                host_row = row_idx
        new_rev = cur_rev + 1
        host = socket.gethostname()
        if rev_row is not None:
            set_text_cell(ws_state, rev_row, 2, str(new_rev))
        else:
            nr = ws_state.max_row + 1
            set_text_cell(ws_state, nr, 1, "Ledger Revision")
            set_text_cell(ws_state, nr, 2, str(new_rev))
            set_text_cell(ws_state, nr, 3, "Monotonic registry write revision for multi-computer sync conflict detection.")
            _style_data_row(ws_state, nr, 3, zebra=(nr % 2 == 0))
        if host_row is not None:
            set_text_cell(ws_state, host_row, 2, host)
        else:
            nr = ws_state.max_row + 1
            set_text_cell(ws_state, nr, 1, "Last Writer Host")
            set_text_cell(ws_state, nr, 2, host)
            set_text_cell(ws_state, nr, 3, "Hostname of the last computer that updated Account Registry.xlsx.")
            _style_data_row(ws_state, nr, 3, zebra=(nr % 2 == 0))
        return new_rev

    def _save_wb(self, wb: openpyxl.Workbook) -> None:
        self._bump_revision_in_wb(wb)
        atomic_save_workbook(wb, self.registry_path)
        self._snap_sha = None
        self._snap_res_parsed = None

    def get_ledger_revision(self, wb: Optional[openpyxl.Workbook] = None) -> int:
        state, _ = self._get_state_and_rows(wb)
        raw = str(state.get("Ledger Revision") or "0").strip()
        return int(raw) if raw.isdigit() else 0

    def get_registry_sha256(self) -> str:
        self._read_snapshot()
        assert self._snap_sha is not None
        return self._snap_sha

    def assert_snapshot_precondition(
        self,
        *,
        expected_revision: Optional[int] = None,
        expected_registry_sha256: Optional[str] = None,
        check_conflict_files: bool = True,
        operation: str = "write to ledger",
    ) -> None:
        """Fail closed when cloud-sync conflict artifacts exist or registry snapshot changed (Scenario 113)."""
        if check_conflict_files:
            conflict_files = detect_sync_conflict_files(self.paths)
            if conflict_files:
                raise CanonicalIntegrityError(
                    f"SYNC CONFLICT DETECTED before {operation}: cloud-sync conflict file(s) present: "
                    f"{conflict_files}. Reconcile competing copies manually before writing."
                )
        if expected_revision is not None:
            actual_rev = self.get_ledger_revision()
            if actual_rev != int(expected_revision):
                raise CanonicalIntegrityError(
                    f"SYNC CONFLICT DETECTED before {operation}: expected Ledger Revision "
                    f"{expected_revision}, but Account Registry is at revision {actual_rev} "
                    f"(last writer host: {self.get_state('Last Writer Host') or 'unknown'})."
                )
        if expected_registry_sha256 is not None:
            actual_sha = self.get_registry_sha256()
            if actual_sha.lower() != str(expected_registry_sha256).strip().lower():
                raise CanonicalIntegrityError(
                    f"SYNC CONFLICT DETECTED before {operation}: Account Registry SHA-256 changed "
                    f"(expected {str(expected_registry_sha256)[:12]}..., actual {actual_sha[:12]}...)."
                )

    def detect_stale_registry_vs_workbooks(
        self,
        *,
        wb: Optional[openpyxl.Workbook] = None,
        canonical_txs: Optional[List[Dict[str, Any]]] = None,
    ) -> List[str]:
        """Catch restored older Account Registry paired with newer account workbooks (Scenario 117)."""
        errors: List[str] = []
        state, _ = self._get_state_and_rows(wb)
        reg_counter = _parse_counter_value(state.get("Last Assigned Canonical Transaction Number"))
        cur_rev = self.get_ledger_revision(wb=wb)

        # 1. Check reservations counter consistency
        has_archives = bool(self.get_reservation_archive_index(wb))
        try:
            reservations = self.list_reservations(wb, include_archives=has_archives)
        except Exception:
            reservations = []
        committed_norm_ids: set[str] = set()
        max_res_num = 0
        for r in reservations:
            if r["tx_num"] is not None:
                max_res_num = max(max_res_num, int(r["tx_num"]))
            if r["status"].upper() == "COMMITTED":
                committed_norm_ids.add(r["normalized_tx_id"])
        if max_res_num > reg_counter:
            errors.append(
                f"STALE REGISTRY COUNTER: Number Reservations contain canonical Tx #{max_res_num} "
                f"exceeding System State counter ({reg_counter})."
            )

        # 2. Check app-committed canonical transactions (carrying `appr=`) ahead of registry counter/reservations
        if canonical_txs is None:
            tx_list, _ = self.scan_all_canonical_transactions_detailed(wb)
        else:
            tx_list = canonical_txs
        seen_stale_ids: set[str] = set()
        for occ in tx_list:
            tx_num = occ.get("tx_num")
            if tx_num is None or occ.get("stored_is_canonical") is False:
                continue
            if not occ.get("commit_approval_id"):
                continue  # Hand-authored manual Excel block (never treated as restored-registry drift)
            norm_id = occ["normalized_tx_id"]
            if norm_id in seen_stale_ids:
                continue
            if tx_num > reg_counter:
                seen_stale_ids.add(norm_id)
                errors.append(
                    f"STALE REGISTRY / SNAPSHOT MISMATCH: Account workbook '{occ['workbook_rel']}' contains "
                    f"app-committed canonical Tx '{occ['tx_id']}' (#{tx_num}) ahead of Account Registry "
                    f"counter ({reg_counter}). Restore the matching newer Account Registry before writing."
                )
            elif norm_id not in committed_norm_ids:
                seen_stale_ids.add(norm_id)
                errors.append(
                    f"STALE REGISTRY / MISSING RESERVATION: Account workbook '{occ['workbook_rel']}' contains "
                    f"app-committed canonical Tx '{occ['tx_id']}' absent from Account Registry COMMITTED reservations."
                )

        # 3. Check for unregistered account folders under Accounts/ containing canonical yearly workbooks
        accounts = (
            self._accounts_from_wb(wb, include_closed=True)
            if wb is not None
            else self.list_accounts(include_closed=True)
        )
        registered_folders = {
            str(a.relative_folder or "").strip().replace("\\", "/").rstrip("/").lower()
            for a in accounts
            if a.relative_folder
        }
        if self.paths.accounts_dir.exists():
            for wb_file in sorted(self.paths.accounts_dir.rglob("*.xlsx")):
                if wb_file.name.startswith(("~$", ".")):
                    continue
                stem = wb_file.stem
                if not (len(stem) == 4 and stem.isdigit() and wb_file.parent.name == stem):
                    continue
                acc_folder_rel = self.paths.to_relative_posix(wb_file.parent.parent).rstrip("/")
                if acc_folder_rel.lower() not in registered_folders:
                    errors.append(
                        f"STALE REGISTRY / UNREGISTERED ACCOUNT WORKBOOK: Canonical workbook "
                        f"'{self.paths.to_relative_posix(wb_file)}' exists under '{acc_folder_rel}' "
                        "which is missing from Account Registry.xlsx."
                    )

        # 4. Check persisted idempotency/commit ledger receipt log if newer than restored registry
        req_log = self.paths.master_records_dir / ".committed_requests.json"
        if req_log.exists():
            try:
                log_data = json.loads(req_log.read_text(encoding="utf-8"))
                if isinstance(log_data, dict):
                    for req_id, entry in log_data.items():
                        if not isinstance(entry, dict):
                            continue
                        rec_tid = str(entry.get("transaction_id") or "")
                        rec_num = parse_canonical_tx_number(rec_tid)
                        rec_rev = entry.get("ledger_revision")
                        if rec_num is not None and rec_num > reg_counter:
                            errors.append(
                                f"STALE REGISTRY SNAPSHOT: Committed request '{req_id}' recorded Tx '{rec_tid}' "
                                f"(#{rec_num}) ahead of restored Account Registry counter ({reg_counter})."
                            )
                            break
                        if isinstance(rec_rev, int) and rec_rev > cur_rev:
                            errors.append(
                                f"STALE REGISTRY SNAPSHOT: Committed request '{req_id}' recorded Ledger Revision "
                                f"{rec_rev} ahead of restored Account Registry revision ({cur_rev})."
                            )
                            break
            except Exception:
                pass
        return errors

    def _read_snapshot(self) -> None:
        """Refresh in-memory read snapshot only when `Account Registry.xlsx` bytes change."""
        if not self.registry_path.exists():
            raise FileNotFoundError(
                f"Account Registry not found: {self.registry_path}. "
                "Initialize a new ledger via 'Transaction.py --command init-ledger --start-date YYYY-MM-DD'."
            )
        try:
            raw_bytes = self.registry_path.read_bytes()
        except PermissionError as exc:
            raise PermissionError(
                f"Account Registry is locked or open in another application: {self.registry_path}"
            ) from exc
        sha = hashlib.sha256(raw_bytes).hexdigest()
        if sha == self._snap_sha:
            return
        try:
            wb = load_fast_canonical_workbook(self.registry_path, data_only=False)
        except PermissionError as exc:
            raise PermissionError(
                f"Account Registry is locked or open in another application: {self.registry_path}"
            ) from exc
        try:
            missing_sheets = [s for s in _REQUIRED_REGISTRY_SHEETS if s not in wb.sheetnames]
            if missing_sheets:
                raise LedgerCompatibilityError(
                    f"Account Registry '{self.registry_path.name}' is missing required sheet(s): "
                    f"{missing_sheets}. Existing files preserved untouched."
                )
            self._snap_accounts = self._accounts_from_wb(wb, include_closed=True)
            state, state_rows = self._extract_state_rows(wb)
            try:
                validate_supported_schema_version(
                    state.get("Registry Schema Version"),
                    context=f"Account Registry '{self.registry_path.name}'",
                )
            except ValueError as exc:
                raise CanonicalIntegrityError(str(exc)) from exc
            self._snap_state = state
            self._snap_state_rows = state_rows
            ws_res = wb["Number Reservations"]
            raw_res: List[Tuple[int, Tuple[Any, ...]]] = []
            for row_idx in range(3, ws_res.max_row + 1):
                vals = tuple(ws_res.cell(row=row_idx, column=c).value for c in range(1, 9))
                if vals[0] is not None and str(vals[0]).strip() != "":
                    raw_res.append((row_idx, vals))
            self._snap_res_raw = raw_res
            self._snap_res_parsed = None
            self._snap_sha = sha
        finally:
            wb.close()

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
        self._read_snapshot()
        if include_closed:
            return list(self._snap_accounts)
        return [a for a in self._snap_accounts if a.status.lower() == "active"]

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
        """Compute next permanent never-reused Account ID (`A001`, `A002`, ...)."""
        max_num = 0
        accounts = self._accounts_from_wb(wb, include_closed=True) if wb is not None else self.list_accounts(include_closed=True)
        for acc in accounts:
            m = re.fullmatch(r"A(\d+)", acc.account_id.upper())
            if m:
                max_num = max(max_num, int(m.group(1)))
        return f"A{max_num + 1:03d}"

    # --- Authoritative Per-Ledger Start Date, Compatibility & Explicit Cutoff Migration ---

    def _get_state_and_rows(
        self, wb: Optional[openpyxl.Workbook] = None
    ) -> Tuple[Dict[str, str], Dict[str, List[str]]]:
        if wb is None:
            self._read_snapshot()
            return self._snap_state, self._snap_state_rows
        missing_sheets = [s for s in _REQUIRED_REGISTRY_SHEETS if s not in wb.sheetnames]
        if missing_sheets:
            raise LedgerCompatibilityError(
                f"Account Registry '{self.registry_path.name}' is missing required sheet(s): "
                f"{missing_sheets}. Existing files preserved untouched."
            )
        return self._extract_state_rows(wb)

    def get_canonical_start_date(self, wb: Optional[openpyxl.Workbook] = None) -> date:
        """Return this ledger's validated authoritative Canonical Accounting Start Date.

        Never falls back to a global constant or today's date; raises `LedgerSetupError`
        or `LedgerCompatibilityError` when missing, blank, invalid, or conflicting.
        """
        _, state_rows = self._get_state_and_rows(wb)
        vals = state_rows.get(CANONICAL_START_DATE_STATE_KEY) or []
        if not vals:
            raise LedgerSetupError(
                f"Account Registry '{self.registry_path.name}' is missing required System State key "
                f"'{CANONICAL_START_DATE_STATE_KEY}'. Existing files preserved untouched. "
                "Initialize a fresh ledger with '--command init-ledger --start-date YYYY-MM-DD' or "
                "reconcile a legacy registry with '--command migrate-start-date --start-date YYYY-MM-DD'."
            )
        unique_non_empty = list(dict.fromkeys(v.strip() for v in vals if v.strip()))
        if len(vals) > 1 and len(unique_non_empty) != 1:
            raise LedgerCompatibilityError(
                f"Conflicting duplicate '{CANONICAL_START_DATE_STATE_KEY}' rows in Account Registry: "
                f"{vals!r}. Existing files preserved untouched; resolve via explicit migration/reconciliation."
            )
        raw_val = unique_non_empty[0] if unique_non_empty else ""
        if not raw_val:
            raise LedgerSetupError(
                f"'{CANONICAL_START_DATE_STATE_KEY}' in '{self.registry_path.name}' is blank/uninitialized. "
                "Supply an explicit ISO YYYY-MM-DD start date during initialization or explicit migration."
            )
        try:
            return parse_canonical_start_date(raw_val, context=CANONICAL_START_DATE_STATE_KEY)
        except ValueError as exc:
            raise LedgerSetupError(f"{exc} Existing files preserved untouched.") from exc

    def get_ledger_timezone(self, wb: Optional[openpyxl.Workbook] = None) -> Optional[str]:
        """Return this ledger's optional validated IANA default timezone (or None if unset)."""
        _, state_rows = self._get_state_and_rows(wb)
        vals = state_rows.get(LEDGER_TIMEZONE_STATE_KEY) or []
        if not vals:
            return None
        non_empty = [v.strip() for v in vals if v.strip()]
        if not non_empty:
            return None
        unique = list(dict.fromkeys(non_empty))
        if len(unique) > 1:
            raise LedgerCompatibilityError(
                f"Conflicting duplicate '{LEDGER_TIMEZONE_STATE_KEY}' rows in Account Registry: {vals!r}. "
                "Existing files preserved untouched."
            )
        try:
            return validate_iana_timezone(unique[0], context=LEDGER_TIMEZONE_STATE_KEY)
        except ValueError as exc:
            raise LedgerSetupError(f"{exc} Existing files preserved untouched.") from exc

    def check_ledger_compatibility(
        self,
        *,
        wb: Optional[openpyxl.Workbook] = None,
        check_records: bool = False,
        canonical_txs: Optional[List[Dict[str, Any]]] = None,
    ) -> Dict[str, Any]:
        """Read-only verification of saved ledger settings and legacy/cutoff compatibility.

        Never mutates any file; reports every discrepancy cleanly so callers can block writes
        while preserving existing files untouched.
        """
        errors: List[str] = []
        warnings: List[str] = []
        start_d: Optional[date] = None
        ledger_tz: Optional[str] = None
        schema_ver: Optional[str] = None

        if wb is None and not self.registry_path.exists():
            errors.append(
                f"Account Registry not found at '{self.registry_path}'. "
                "Initialize a ledger with '--command init-ledger --start-date YYYY-MM-DD'."
            )
            return {
                "ok": False,
                "canonical_start_date": None,
                "ledger_timezone": None,
                "schema_version": None,
                "errors": errors,
                "warnings": warnings,
            }

        try:
            state, state_rows = self._get_state_and_rows(wb)
        except Exception as exc:
            errors.append(str(exc))
            return {
                "ok": False,
                "canonical_start_date": None,
                "ledger_timezone": None,
                "schema_version": None,
                "errors": errors,
                "warnings": warnings,
            }

        # Check duplicate/conflicting critical System State keys
        for ukey in _UNIQUE_STATE_KEYS:
            vals = state_rows.get(ukey) or []
            if len(vals) > 1:
                unique_vals = list(dict.fromkeys(v.strip() for v in vals))
                if len(unique_vals) > 1:
                    errors.append(
                        f"Conflicting duplicate System State key '{ukey}' in Account Registry: {vals!r}."
                    )
                else:
                    warnings.append(
                        f"Duplicate identical System State row for '{ukey}' in Account Registry."
                    )

        # Validate schema version & counter
        try:
            schema_ver = validate_supported_schema_version(
                state.get("Registry Schema Version"),
                context=f"Account Registry '{self.registry_path.name}'",
            )
        except ValueError as exc:
            errors.append(str(exc))

        try:
            _parse_counter_value(state.get("Last Assigned Canonical Transaction Number"))
        except CanonicalIntegrityError as exc:
            errors.append(str(exc))

        # Validate authoritative Canonical Accounting Start Date
        try:
            start_d = self.get_canonical_start_date(wb=wb)
        except LedgerSetupError as exc:
            errors.append(str(exc))

        # Validate optional Ledger Default Timezone
        try:
            ledger_tz = self.get_ledger_timezone(wb=wb)
        except LedgerSetupError as exc:
            errors.append(str(exc))

        # Validate registered account metadata
        try:
            accounts = (
                self._accounts_from_wb(wb, include_closed=True)
                if wb is not None
                else self.list_accounts(include_closed=True)
            )
            seen_ids: set[str] = set()
            for acc in accounts:
                aid_up = acc.account_id.strip().upper()
                if not aid_up:
                    errors.append("Account Registry contains an account row with a blank Account ID.")
                elif aid_up in seen_ids:
                    errors.append(f"Duplicate Account ID '{acc.account_id}' in Account Registry.")
                seen_ids.add(aid_up)
                if not re.fullmatch(r"[A-Z]{3,5}", (acc.currency or "").strip().upper()):
                    errors.append(
                        f"Account '{acc.account_id}' ({acc.display_name}) has invalid currency {acc.currency!r}."
                    )
                try:
                    _validate_account_relative_folder(self.paths, acc.relative_folder)
                except ValueError as exc:
                    errors.append(f"Account '{acc.account_id}': {exc}")
        except Exception as exc:
            errors.append(f"Failed to validate Account Registry accounts: {exc}")

        if check_records and start_d is not None:
            # Verify reservations against cutoff
            try:
                has_archives = bool(self.get_reservation_archive_index(wb))
                reservations = self.list_reservations(wb, include_archives=has_archives)
                for res in reservations:
                    st_up = res["status"].upper()
                    if st_up in ("RESERVED", "COMMITTED") and res["tx_num"] is not None:
                        ld_raw = str(res.get("local_date") or "").strip()
                        if ld_raw:
                            try:
                                res_d = parse_canonical_start_date(ld_raw, context=f"Reservation {res['tx_id']} local_date")
                            except ValueError:
                                errors.append(
                                    f"Reservation '{res['tx_id']}' ({st_up}) has invalid local date {ld_raw!r}."
                                )
                            else:
                                if not is_date_canonical(res_d, start_d):
                                    errors.append(
                                        f"CUTOFF CONFLICT: {st_up} canonical reservation '{res['tx_id']}' "
                                        f"(account {res['account_id']}) has local date {res_d.isoformat()} "
                                        f"before Canonical Accounting Start Date {start_d.isoformat()}. "
                                        "Never silently reclassify or renumber; reconcile explicitly."
                                    )
            except Exception as exc:
                errors.append(f"Failed to verify reservations against canonical start date: {exc}")

            # Verify canonical Excel occurrences against cutoff
            occ_list = canonical_txs
            if occ_list is None:
                occ_list, scan_errs = self.scan_all_canonical_transactions_detailed(wb)
                errors.extend(scan_errs)
            for occ in occ_list:
                ld_raw = occ.get("local_date")
                tx_id = occ.get("tx_id") or occ.get("normalized_tx_id") or "?"
                tx_num = occ.get("tx_num")
                stored_can = occ.get("stored_is_canonical")
                if stored_can is False and tx_num is not None:
                    errors.append(
                        f"CUTOFF CONFLICT: Historical (non-canonical) transaction '{tx_id}' in "
                        f"'{occ.get('workbook_rel')}' illegally carries a canonical numeric Transaction ID."
                    )
                if ld_raw:
                    try:
                        occ_d = parse_canonical_start_date(ld_raw, context=f"Tx {tx_id} local_date")
                    except ValueError:
                        errors.append(
                            f"Transaction '{tx_id}' in '{occ.get('workbook_rel')}' has invalid local date {ld_raw!r}."
                        )
                        continue
                    if tx_num is not None and not is_date_canonical(occ_d, start_d):
                        errors.append(
                            f"CUTOFF CONFLICT: Canonical numeric transaction '{tx_id}' "
                            f"({occ.get('account_id')}, {occ.get('workbook_rel')}) has local date "
                            f"{occ_d.isoformat()} before Canonical Accounting Start Date {start_d.isoformat()}. "
                            "Existing records preserved; reconcile explicitly rather than reclassifying or renumbering."
                        )
                    elif stored_can is False and is_date_canonical(occ_d, start_d):
                        errors.append(
                            f"CUTOFF CONFLICT: Historical (non-canonical) transaction '{tx_id}' "
                            f"({occ.get('account_id')}, {occ.get('workbook_rel')}) has local date "
                            f"{occ_d.isoformat()} on or after Canonical Accounting Start Date {start_d.isoformat()}. "
                            "Existing records preserved; never silently reclassify historical records."
                        )

        return {
            "ok": len(errors) == 0,
            "canonical_start_date": start_d.isoformat() if start_d is not None else None,
            "ledger_timezone": ledger_tz,
            "schema_version": schema_ver,
            "errors": errors,
            "warnings": warnings,
        }

    def assert_ledger_compatible(
        self,
        *,
        operation: str = "",
        wb: Optional[openpyxl.Workbook] = None,
        check_records: bool = False,
        canonical_txs: Optional[List[Dict[str, Any]]] = None,
    ) -> date:
        """Verify saved ledger settings and compatibility before allowing writes; return start date."""
        rep = self.check_ledger_compatibility(
            wb=wb, check_records=check_records, canonical_txs=canonical_txs
        )
        if not rep["ok"]:
            prefix = f"Cannot {operation}: " if operation else ""
            raise LedgerCompatibilityError(
                f"{prefix}ledger compatibility check failed ({len(rep['errors'])} discrepancy(ies)): "
                + "; ".join(rep["errors"]),
                errors=rep["errors"],
            )
        assert rep["canonical_start_date"] is not None
        return date.fromisoformat(rep["canonical_start_date"])

    def preview_start_date_migration(
        self,
        new_start_date: str | date,
        *,
        wb: Optional[openpyxl.Workbook] = None,
    ) -> Dict[str, Any]:
        """Read-only reconciliation report for changing or initializing `Canonical Accounting Start Date`.

        Inspects every canonical workbook and every reservation (active + archived).
        Blocks whenever any existing canonical or historical record would be silently
        reclassified or require ID renumbering.
        """
        target_d = parse_canonical_start_date(new_start_date, context="target Canonical Accounting Start Date")
        conflicts: List[str] = []
        affected_canonical: List[Dict[str, Any]] = []
        affected_historical: List[Dict[str, Any]] = []
        affected_reservations: List[Dict[str, Any]] = []
        unaffected_canonical = 0
        unaffected_historical = 0

        if wb is None and not self.registry_path.exists():
            return {
                "ok": False,
                "current_start_date": None,
                "current_start_date_error": f"Account Registry not found: {self.registry_path}",
                "target_start_date": target_d.isoformat(),
                "direction": "missing_registry",
                "conflicts": [f"Account Registry not found: {self.registry_path}"],
                "affected_canonical_records": [],
                "affected_historical_records": [],
                "affected_reservations": [],
                "unaffected_canonical_count": 0,
                "unaffected_historical_count": 0,
                "requires_explicit_approval": True,
            }

        try:
            state_map, _ = self._get_state_and_rows(wb)
            validate_supported_schema_version(
                state_map.get("Registry Schema Version"),
                context=f"Account Registry '{self.registry_path.name}'",
            )
        except Exception as exc:
            conflicts.append(str(exc))

        current_start: Optional[date] = None
        current_err: Optional[str] = None
        try:
            current_start = self.get_canonical_start_date(wb=wb)
        except LedgerSetupError as exc:
            current_err = str(exc)

        if current_start is None:
            direction = "initialize_missing_or_repair"
        elif target_d == current_start:
            direction = "unchanged"
        elif target_d > current_start:
            direction = "later"
        else:
            direction = "earlier"

        occs, scan_errs = self.scan_all_canonical_transactions_detailed(wb)
        for se in scan_errs:
            conflicts.append(f"Incomplete workbook scan prevents safe cutoff migration: {se}")

        try:
            has_archives = bool(self.get_reservation_archive_index(wb))
            reservations = self.list_reservations(wb, include_archives=has_archives)
        except Exception as exc:
            reservations = []
            conflicts.append(f"Incomplete reservation scan prevents safe cutoff migration: {exc}")

        for occ in occs:
            tid = occ["tx_id"]
            tx_num = occ["tx_num"]
            stored_can = occ.get("stored_is_canonical")
            ld_raw = occ.get("local_date")
            if not ld_raw:
                conflicts.append(
                    f"Transaction '{tid}' in '{occ['workbook_rel']}' has no verifiable local date."
                )
                continue
            try:
                occ_d = parse_canonical_start_date(ld_raw, context=f"Tx {tid} local_date")
            except ValueError as exc:
                conflicts.append(f"Transaction '{tid}' in '{occ['workbook_rel']}': {exc}")
                continue

            is_existing_historical = (stored_can is False) or (tx_num is None and stored_can is not True)
            if is_existing_historical:
                if is_date_canonical(occ_d, target_d):
                    item = {
                        "tx_id": tid,
                        "account_id": occ["account_id"],
                        "local_date": occ_d.isoformat(),
                        "workbook_rel": occ["workbook_rel"],
                        "reason": "existing historical record falls on/after target cutoff",
                    }
                    affected_historical.append(item)
                    conflicts.append(
                        f"CONFLICT: Historical transaction '{tid}' ({occ['account_id']}, {occ_d.isoformat()}) "
                        f"would fall inside the canonical window (>= {target_d.isoformat()}). "
                        "Refusing silent reclassification or ID assignment."
                    )
                else:
                    unaffected_historical += 1
            else:
                if not is_date_canonical(occ_d, target_d):
                    item = {
                        "tx_id": tid,
                        "account_id": occ["account_id"],
                        "local_date": occ_d.isoformat(),
                        "workbook_rel": occ["workbook_rel"],
                        "reason": "existing canonical record falls before target cutoff",
                    }
                    affected_canonical.append(item)
                    conflicts.append(
                        f"CONFLICT: Canonical transaction '{tid}' ({occ['account_id']}, {occ_d.isoformat()}) "
                        f"precedes target cutoff {target_d.isoformat()}. "
                        "Refusing silent reclassification to historical or ID renumbering."
                    )
                else:
                    unaffected_canonical += 1

        for res in reservations:
            st_up = res["status"].upper()
            if st_up in ("RESERVED", "COMMITTED") and res["tx_num"] is not None:
                ld_raw = str(res.get("local_date") or "").strip()
                if ld_raw:
                    try:
                        res_d = parse_canonical_start_date(ld_raw, context=f"Reservation {res['tx_id']} local_date")
                    except ValueError:
                        conflicts.append(
                            f"CONFLICT: {st_up} reservation '{res['tx_id']}' has invalid local date {ld_raw!r}."
                        )
                    else:
                        if not is_date_canonical(res_d, target_d):
                            affected_reservations.append(
                                {
                                    "tx_id": res["tx_id"],
                                    "account_id": res["account_id"],
                                    "status": st_up,
                                    "local_date": res_d.isoformat(),
                                }
                            )
                            conflicts.append(
                                f"CONFLICT: {st_up} canonical reservation '{res['tx_id']}' "
                                f"({res['account_id']}, {res_d.isoformat()}) precedes target cutoff {target_d.isoformat()}."
                            )

        return {
            "ok": len(conflicts) == 0,
            "current_start_date": current_start.isoformat() if current_start is not None else None,
            "current_start_date_error": current_err,
            "target_start_date": target_d.isoformat(),
            "direction": direction,
            "conflicts": conflicts,
            "affected_canonical_records": affected_canonical,
            "affected_historical_records": affected_historical,
            "affected_reservations": affected_reservations,
            "unaffected_canonical_count": unaffected_canonical,
            "unaffected_historical_count": unaffected_historical,
            "requires_explicit_approval": True,
        }

    def migrate_canonical_start_date(
        self,
        new_start_date: str | date,
        *,
        approved: bool = False,
        reason: str = "",
    ) -> Dict[str, Any]:
        """Explicitly migrate (or reconcile a missing/broken) `Canonical Accounting Start Date`.

        - Requires explicit owner approval (`approved=True`).
        - Runs full reconciliation INSIDE `ExecutionLock` before any mutation.
        - Never silently reclassifies existing records or renumbers transaction IDs:
          any conflicting canonical/historical record or reservation blocks the migration
          with zero file modifications.
        - Atomically records an immutable audit trail entry in `Start Date Migration History (JSON)`.
        """
        if not approved:
            raise PermissionError(
                "Changing or migrating 'Canonical Accounting Start Date' requires explicit owner "
                "approval (`approved=True` / `--approve`) after reviewing the reconciliation preview."
            )

        target_d = parse_canonical_start_date(new_start_date, context="target Canonical Accounting Start Date")
        from .recovery import TemporaryRollbackSession, assert_no_unresolved_recovery_state

        with ExecutionLock(self.paths.temporary_dir, owner_script="registry.py", wait_timeout=5.0):
            assert_no_unresolved_recovery_state(
                self.paths, operation=f"migrate Canonical Accounting Start Date to {target_d.isoformat()}"
            )
            wb = self._load_wb()
            try:
                recon = self.preview_start_date_migration(target_d, wb=wb)
                if not recon["ok"]:
                    raise LedgerCompatibilityError(
                        f"Cannot migrate Canonical Accounting Start Date to {target_d.isoformat()} "
                        f"({len(recon['conflicts'])} conflict(s)): " + "; ".join(recon["conflicts"]),
                        errors=recon["conflicts"],
                    )
                _, state_rows = self._extract_state_rows(wb)
                dup_start_rows = len(state_rows.get(CANONICAL_START_DATE_STATE_KEY) or []) > 1
                if recon["current_start_date"] == target_d.isoformat() and not dup_start_rows:
                    return {
                        "ok": True,
                        "changed": False,
                        "previous_start_date": recon["current_start_date"],
                        "canonical_start_date": target_d.isoformat(),
                        "reconciliation": recon,
                    }

                session = TemporaryRollbackSession(
                    self.paths,
                    tx_id=f"MIGRATE_START_{target_d.isoformat()}",
                    account_id="SYSTEM",
                    checkpoint_filename=f"checkpoint_account_migrate_start_{target_d.isoformat()}.json",
                    session_prefix=f"migrate_start_{target_d.isoformat()}",
                )
                session.operation_type = "account_management"
                session.start(
                    extra_meta={
                        "account_action": "migrate_start_date",
                        "previous_start_date": recon["current_start_date"],
                        "target_start_date": target_d.isoformat(),
                    }
                )
                try:
                    session.snapshot_existing_file(self.registry_path)
                    session.update_stage("STAGED")

                    ws_state = wb["System State"]
                    matching_rows = [
                        r_idx
                        for r_idx in range(3, ws_state.max_row + 1)
                        if str(ws_state.cell(row=r_idx, column=1).value or "").strip() == CANONICAL_START_DATE_STATE_KEY
                    ]
                    if matching_rows:
                        set_text_cell(ws_state, matching_rows[0], 2, target_d.isoformat())
                        for dup_r in reversed(matching_rows[1:]):
                            ws_state.delete_rows(dup_r, 1)
                    else:
                        nr = ws_state.max_row + 1
                        set_text_cell(ws_state, nr, 1, CANONICAL_START_DATE_STATE_KEY)
                        set_text_cell(ws_state, nr, 2, target_d.isoformat())
                        set_text_cell(
                            ws_state,
                            nr,
                            3,
                            "Required owner-supplied ISO YYYY-MM-DD local date; transactions on or after this date are canonical.",
                        )
                        _style_data_row(ws_state, nr, 3, zebra=(nr % 2 == 0))

                    # Append audit record to Start Date Migration History (JSON)
                    hist_row: Optional[int] = None
                    hist_list: List[Dict[str, Any]] = []
                    for r_idx in range(3, ws_state.max_row + 1):
                        if str(ws_state.cell(row=r_idx, column=1).value or "").strip() == START_DATE_MIGRATION_HISTORY_KEY:
                            hist_row = r_idx
                            raw_h = str(ws_state.cell(row=r_idx, column=2).value or "[]").strip() or "[]"
                            try:
                                parsed_h = json.loads(raw_h)
                                if isinstance(parsed_h, list):
                                    hist_list = parsed_h
                            except json.JSONDecodeError:
                                hist_list = []
                            break
                    hist_list.append(
                        {
                            "migrated_at": datetime.now().isoformat(timespec="seconds"),
                            "previous_start_date": recon["current_start_date"],
                            "new_start_date": target_d.isoformat(),
                            "direction": recon["direction"],
                            "reason": reason.strip(),
                            "verified_canonical_count": recon["unaffected_canonical_count"],
                            "verified_historical_count": recon["unaffected_historical_count"],
                        }
                    )
                    hist_json = json.dumps(hist_list, ensure_ascii=False)
                    if hist_row is not None:
                        set_text_cell(ws_state, hist_row, 2, hist_json)
                    else:
                        nr = ws_state.max_row + 1
                        set_text_cell(ws_state, nr, 1, START_DATE_MIGRATION_HISTORY_KEY)
                        set_text_cell(ws_state, nr, 2, hist_json)
                        set_text_cell(
                            ws_state,
                            nr,
                            3,
                            "Audit log of explicit, reconciled, owner-approved Canonical Accounting Start Date migrations.",
                        )
                        _style_data_row(ws_state, nr, 3, zebra=(nr % 2 == 0))

                    self._save_wb(wb)
                    session.update_stage("COMPLETED")
                    session.cleanup()
                    return {
                        "ok": True,
                        "changed": True,
                        "previous_start_date": recon["current_start_date"],
                        "canonical_start_date": target_d.isoformat(),
                        "reconciliation": recon,
                    }
                except InterruptedError:
                    raise
                except Exception:
                    session.rollback()
                    raise
            finally:
                wb.close()

    # --- System State helpers ---

    def get_state(self, key: str, default: str = "") -> str:
        self._read_snapshot()
        return self._snap_state.get(key, default)

    def set_state(self, key: str, value: str, description: str = "") -> None:
        clean_key = str(key).strip()
        if clean_key == CANONICAL_START_DATE_STATE_KEY:
            raise LedgerCompatibilityError(
                f"Direct mutation of '{CANONICAL_START_DATE_STATE_KEY}' via set_state() is prohibited. "
                "Changing an established cutoff requires explicit migration and reconciliation via "
                "migrate_canonical_start_date()."
            )
        if clean_key == LEDGER_TIMEZONE_STATE_KEY and str(value or "").strip():
            value = validate_iana_timezone(value)
        with ExecutionLock(self.paths.temporary_dir, owner_script="registry.py", wait_timeout=5.0):
            wb = self._load_wb()
            try:
                self.assert_ledger_compatible(operation=f"update System State '{clean_key}'", wb=wb)
                ws = wb["System State"]
                for row_idx in range(3, ws.max_row + 1):
                    if str(ws.cell(row=row_idx, column=1).value or "").strip() == clean_key:
                        set_text_cell(ws, row_idx, 2, value)
                        self._save_wb(wb)
                        return
                next_row = ws.max_row + 1
                set_text_cell(ws, next_row, 1, clean_key)
                set_text_cell(ws, next_row, 2, value)
                set_text_cell(ws, next_row, 3, description)
                _style_data_row(ws, next_row, 3, zebra=(next_row % 2 == 0))
                self._save_wb(wb)
            finally:
                wb.close()

    def _get_json_dict_state(self, key: str) -> Dict[str, Any]:
        raw = self.get_state(key, "{}").strip()
        if not raw:
            return {}
        try:
            data = json.loads(raw)
        except json.JSONDecodeError as exc:
            raise CanonicalIntegrityError(
                f"Corrupted '{key}' state in Account Registry ({self.registry_path.name}): {exc}"
            ) from exc
        if not isinstance(data, dict):
            raise CanonicalIntegrityError(
                f"Corrupted '{key}' state in Account Registry ({self.registry_path.name}): "
                f"expected JSON object, got {type(data).__name__}."
            )
        return data

    def get_master_sync_hashes(self) -> Dict[str, str]:
        return {str(k): str(v) for k, v in self._get_json_dict_state("Master Sync SHA256 (JSON)").items()}

    def set_master_sync_hash(self, year: int, sha256_hex: str) -> None:
        with ExecutionLock(self.paths.temporary_dir, owner_script="registry.py", wait_timeout=5.0):
            hashes = self.get_master_sync_hashes()
            hashes[str(year)] = sha256_hex
            self.set_state("Master Sync SHA256 (JSON)", json.dumps(hashes, sort_keys=True))

    def get_statement_registry_hashes(self) -> Dict[str, str]:
        return {
            str(k): str(v)
            for k, v in self._get_json_dict_state("Bank Statement Registry SHA256 (JSON)").items()
        }

    def set_statement_registry_hash(self, account_id: str, sha256_hex: str) -> None:
        with ExecutionLock(self.paths.temporary_dir, owner_script="registry.py", wait_timeout=5.0):
            hashes = self.get_statement_registry_hashes()
            hashes[account_id.strip().upper()] = sha256_hex
            self.set_state(
                "Bank Statement Registry SHA256 (JSON)",
                json.dumps(hashes, sort_keys=True),
                description="SHA-256 fingerprints of finalized bank statement registries by account.",
            )

    def get_pending_auth_hashes(self) -> Dict[str, str]:
        return {
            str(k): str(v)
            for k, v in self._get_json_dict_state("Pending Authorizations SHA256 (JSON)").items()
        }

    def set_pending_auth_hash(self, account_id: str, sha256_hex: str) -> None:
        with ExecutionLock(self.paths.temporary_dir, owner_script="registry.py", wait_timeout=5.0):
            hashes = self.get_pending_auth_hashes()
            hashes[account_id.strip().upper()] = sha256_hex
            self.set_state(
                "Pending Authorizations SHA256 (JSON)",
                json.dumps(hashes, sort_keys=True),
                description="SHA-256 fingerprints of per-account pending authorizations stores.",
            )

    def get_reservation_archive_index(self, wb: Optional[openpyxl.Workbook] = None) -> Dict[str, Dict[str, Any]]:
        if wb is None:
            raw_dict = self._get_json_dict_state("Reservation Archive Index (JSON)")
        else:
            ws_state = wb["System State"]
            raw_str = "{}"
            for row_idx in range(3, ws_state.max_row + 1):
                if str(ws_state.cell(row=row_idx, column=1).value or "").strip() == "Reservation Archive Index (JSON)":
                    raw_str = str(ws_state.cell(row=row_idx, column=2).value or "{}").strip() or "{}"
                    break
            try:
                raw_dict = json.loads(raw_str)
            except json.JSONDecodeError as exc:
                raise CanonicalIntegrityError(
                    f"Corrupted 'Reservation Archive Index (JSON)' in Account Registry: {exc}"
                ) from exc
            if not isinstance(raw_dict, dict):
                raise CanonicalIntegrityError(
                    f"Corrupted 'Reservation Archive Index (JSON)' in Account Registry: expected JSON object."
                )
        out: Dict[str, Dict[str, Any]] = {}
        for k, v in raw_dict.items():
            if not isinstance(v, dict):
                raise CanonicalIntegrityError(
                    f"Corrupted reservation archive index entry '{k}': expected JSON object."
                )
            out[str(k)] = dict(v)
        return out

    # --- Global Canonical Excel Scanner & Reservation Integrity (Audit Round 2, Section 1) ---

    def scan_workbook_occurrences(
        self, acc: AccountRecord, year_num: int, wb_path: Path
    ) -> List[Dict[str, Any]]:
        """Lightweight read-only scan of transaction headers/META in a single canonical workbook."""
        from .excel_engine import TX_TITLE_RE

        wb_rel = self.paths.to_relative_posix(wb_path)
        discovered: List[Dict[str, Any]] = []
        acc_wb = load_fast_canonical_workbook(wb_path, data_only=False)
        try:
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
                            title_badge = str(row_vals[6] or "") if len(row_vals) > 6 else ""
                            stored_can: Optional[bool] = (
                                False if "HISTORICAL (NON-CANONICAL)" in title_badge.upper() else None
                            )
                            current = {
                                "tx_id": tid,
                                "normalized_tx_id": normalize_tx_id(tid),
                                "tx_num": parse_canonical_tx_number(tid),
                                "account_id": acc.account_id,
                                "account_display": acc.display_name,
                                "currency": acc.currency,
                                "year": year_num,
                                "sheet_name": sheet_name,
                                "tx_type": "",
                                "flow_direction": "outgoing",
                                "counterparty_account_id": None,
                                "event_leg_count": None,
                                "event_leg_role": None,
                                "event_account_ids": [],
                                "workbook_rel": wb_rel,
                                "local_date": None,
                                "stored_is_canonical": stored_can,
                                "commit_approval_id": None,
                                "_start_row": row_idx,
                            }
                            continue
                    if current is None:
                        continue
                    if row_idx == current["_start_row"] + 2:
                        h_val = row_vals[6] if len(row_vals) > 6 else None
                        current["flow_direction"] = _infer_flow_from_formula(h_val)
                    elif row_idx == current["_start_row"] + 4 and current["local_date"] is None:
                        c_dt = _coerce_excel_date(row_vals[1] if len(row_vals) > 1 else None)
                        if c_dt is not None:
                            current["local_date"] = c_dt.isoformat()
                    elif b_str == "META":
                        c_val = str(row_vals[1] or "") if len(row_vals) > 1 else ""
                        if c_val.startswith("type:"):
                            current["tx_type"] = c_val[5:].strip()
                        d_val = str(row_vals[2] or "") if len(row_vals) > 2 else ""
                        if d_val.startswith("flow:"):
                            current["flow_direction"] = d_val[5:].strip()
                        e_val = str(row_vals[3] or "") if len(row_vals) > 3 else ""
                        if e_val.startswith("canonical:"):
                            c_tok = e_val[10:].strip().lower()
                            if c_tok == "no":
                                current["stored_is_canonical"] = False
                            elif c_tok == "yes" and current["stored_is_canonical"] is None:
                                current["stored_is_canonical"] = True
                        j_val = str(row_vals[8] or "") if len(row_vals) > 8 else ""
                        for seg in j_val.split(";"):
                            s = seg.strip()
                            if s.startswith("cp="):
                                parts = s[3:].split("|")
                                if parts and parts[0]:
                                    current["counterparty_account_id"] = parts[0].strip()
                            elif s.startswith("mleg="):
                                m_parts = s[5:].split("|")
                                if len(m_parts) >= 1 and m_parts[0].strip().isdigit():
                                    current["event_leg_count"] = int(m_parts[0].strip())
                                if len(m_parts) >= 2 and m_parts[1].strip():
                                    current["event_leg_role"] = m_parts[1].strip().lower()
                                if len(m_parts) >= 3 and m_parts[2].strip():
                                    current["event_account_ids"] = [
                                        a.strip() for a in m_parts[2].split(",") if a.strip()
                                    ]
                            elif s.startswith("canonical="):
                                c_tok = s[10:].strip().lower()
                                if c_tok == "no":
                                    current["stored_is_canonical"] = False
                                elif c_tok == "yes" and current["stored_is_canonical"] is None:
                                    current["stored_is_canonical"] = True
                            elif s.startswith("appr="):
                                current["commit_approval_id"] = s[5:].strip() or None
                if current is not None:
                    discovered.append(current)
        finally:
            acc_wb.close()
        for item in discovered:
            item.pop("_start_row", None)
        return discovered

    def scan_all_canonical_transactions_detailed(
        self, wb: Optional[openpyxl.Workbook] = None
    ) -> Tuple[List[Dict[str, Any]], List[str]]:
        """Independently scan EVERY canonical account workbook across EVERY accounting year
        and EVERY income-cycle worksheet (zero reliance on JSON sidecars!), returning both
        discovered transaction headers AND every unreadable/corrupted workbook error.

        Never silently skips corrupted canonical workbooks.
        """
        accounts = (
            self._accounts_from_wb(wb, include_closed=True)
            if wb is not None
            else self.list_accounts(include_closed=True)
        )
        discovered: List[Dict[str, Any]] = []
        found_wbs, missing_errors = discover_account_workbooks(self.paths, accounts)
        scan_errors: List[str] = list(missing_errors)

        for acc, year_num, y_dir, wb_path in found_wbs:
            wb_rel = self.paths.to_relative_posix(wb_path)
            try:
                discovered.extend(self.scan_workbook_occurrences(acc, year_num, wb_path))
            except Exception as exc:
                scan_errors.append(format_unreadable_wb_error(wb_rel, acc, y_dir.name, exc))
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
                if len(entries) == 1 and entries[0].get("event_leg_count") is not None:
                    e0 = entries[0]
                    conflicts.append(
                        f"Incomplete multi-leg Transaction ID '{e0['normalized_tx_id']}': "
                        f"{e0['account_id']} ({e0['year']}/{e0['sheet_name']}) declares "
                        f"event_leg_count={e0['event_leg_count']} but only 1 posting was found."
                    )
                continue
            tid_disp = entries[0]["normalized_tx_id"]
            has_mleg = any(e.get("event_leg_count") is not None for e in entries)
            if len(entries) != 2 or has_mleg:
                # Multi-leg events require explicit, symmetric, consistent mleg metadata on EVERY posting.
                all_mleg = all(e.get("event_leg_count") == len(entries) for e in entries)
                same_year = len({e["year"] for e in entries}) == 1
                acc_ids = [str(e["account_id"]).strip().upper() for e in entries]
                distinct_accs = len(set(acc_ids)) == len(entries)
                expected_accs = sorted(acc_ids)
                accs_match = all(
                    sorted(str(a).strip().upper() for a in (e.get("event_account_ids") or [])) == expected_accs
                    for e in entries
                )
                roles = [(e.get("event_leg_role") or "").strip().lower() for e in entries]
                is_transfer_mleg = (
                    all(r in ("source", "destination", "fee") for r in roles)
                    and any(r == "source" and e.get("flow_direction") == "outgoing" for r, e in zip(roles, entries))
                    and any(r == "destination" and e.get("flow_direction") == "incoming" for r, e in zip(roles, entries))
                    and all(
                        (
                            (e.get("tx_type") in TRANSFER_TRANSACTION_TYPES)
                            if r in ("source", "destination")
                            else (e.get("tx_type") == "financial_charge" or e.get("tx_type") in TRANSFER_TRANSACTION_TYPES)
                        )
                        for r, e in zip(roles, entries)
                    )
                    and all(
                        (e.get("flow_direction") == "incoming" if r == "destination" else e.get("flow_direction") == "outgoing")
                        for r, e in zip(roles, entries)
                    )
                )
                is_split_payment_mleg = all(
                    r == "payment" and e.get("flow_direction") == "outgoing" for r, e in zip(roles, entries)
                )
                is_split_refund_mleg = all(
                    r == "refund"
                    and e.get("flow_direction") == "incoming"
                    and e.get("tx_type") in ("refund_full", "refund_partial")
                    for r, e in zip(roles, entries)
                )
                is_split_income_mleg = all(
                    r == "income" and e.get("flow_direction") == "incoming" for r, e in zip(roles, entries)
                )
                if not (
                    all_mleg
                    and same_year
                    and distinct_accs
                    and accs_match
                    and (is_transfer_mleg or is_split_payment_mleg or is_split_refund_mleg or is_split_income_mleg)
                ):
                    locs = ", ".join(
                        f"{e['account_id']} ({e['year']}/{e['sheet_name']}, type={e['tx_type'] or 'unknown'}, "
                        f"flow={e['flow_direction']}, role={e.get('event_leg_role') or 'none'})"
                        for e in entries
                    )
                    conflicts.append(
                        f"Duplicate Transaction ID '{tid_disp}' appears {len(entries)} times across "
                        f"canonical Excel workbooks without valid explicit multi-leg event metadata: {locs}."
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

    def _reservation_rows_from_raw(
        self, raw_rows: List[Tuple[int, Tuple[Any, ...]]]
    ) -> List[Dict[str, Any]]:
        rows: List[Dict[str, Any]] = []
        for row_idx, vals in raw_rows:
            tid = str(vals[0]).strip()
            parsed_files = _parse_filenames_json(vals[7], row_idx, tid)
            rows.append(
                {
                    "row_idx": row_idx,
                    "tx_id": tid,
                    "normalized_tx_id": normalize_tx_id(tid),
                    "tx_num": parse_canonical_tx_number(tid),
                    "account_id": str(vals[1] or "").strip(),
                    "status": str(vals[2] or "").strip(),
                    "reserved_at": str(vals[3] or "").strip(),
                    "local_date": str(vals[4] or "").strip(),
                    "local_time": str(vals[5] or "").strip(),
                    "source_fingerprint": str(vals[6] or "").strip(),
                    "original_filenames": parsed_files,
                }
            )
        return rows

    def list_reservations(
        self, wb: Optional[openpyxl.Workbook] = None, *, include_archives: bool = False
    ) -> List[Dict[str, Any]]:
        if wb is None:
            self._read_snapshot()
            if self._snap_res_parsed is None:
                self._snap_res_parsed = self._reservation_rows_from_raw(self._snap_res_raw)
            active = list(self._snap_res_parsed)
        else:
            ws_res = wb["Number Reservations"]
            raw_rows: List[Tuple[int, Tuple[Any, ...]]] = []
            for row_idx in range(3, ws_res.max_row + 1):
                vals = tuple(ws_res.cell(row=row_idx, column=c).value for c in range(1, 9))
                if vals[0] is not None and str(vals[0]).strip() != "":
                    raw_rows.append((row_idx, vals))
            active = self._reservation_rows_from_raw(raw_rows)
        if not include_archives:
            return active
        archived, archive_errors = self.list_archived_reservations_detailed(wb)
        if archive_errors:
            raise CanonicalIntegrityError(
                f"Incomplete reservation archive scan ({len(archive_errors)} error(s)): "
                + "; ".join(archive_errors),
                errors=archive_errors,
            )
        return archived + active

    def list_archived_reservations_detailed(
        self,
        wb: Optional[openpyxl.Workbook] = None,
        *,
        archive_keys: Optional[List[str]] = None,
    ) -> Tuple[List[Dict[str, Any]], List[str]]:
        """Read archived yearly reservation workbooks referenced by System State, checking SHA-256."""
        from .html_proof import sha256_file

        index = self.get_reservation_archive_index(wb)
        all_rows: List[Dict[str, Any]] = []
        errors: List[str] = []
        target_keys = sorted(k for k in archive_keys if k in index) if archive_keys is not None else sorted(index.keys())
        for archive_key in target_keys:
            meta = index[archive_key]
            rel = str(meta.get("relative_path") or "").strip()
            exp_sha = str(meta.get("sha256") or "").strip()
            exp_count = meta.get("row_count")
            if not rel:
                errors.append(f"Reservation archive entry '{archive_key}' missing relative_path.")
                continue
            try:
                arch_path = self.paths.resolve_relative(rel)
            except ValueError as exc:
                errors.append(f"Invalid reservation archive path '{rel}': {exc}")
                continue
            if not arch_path.exists():
                errors.append(f"Missing reservation archive workbook '{rel}' (key '{archive_key}').")
                continue
            try:
                actual_sha = sha256_file(arch_path)
                if exp_sha and actual_sha != exp_sha:
                    errors.append(
                        f"IMMUTABILITY VIOLATION: Reservation archive '{rel}' SHA-256 mismatch "
                        f"(expected {exp_sha[:12]}..., found {actual_sha[:12]}...)."
                    )
                awb = load_fast_canonical_workbook(arch_path, data_only=False)
                try:
                    ws = awb["Number Reservations"]
                    raw_rows: List[Tuple[int, Tuple[Any, ...]]] = []
                    for row_idx, vals in enumerate(
                        ws.iter_rows(min_row=3, max_col=8, values_only=True), start=3
                    ):
                        if vals and vals[0] is not None and str(vals[0]).strip() != "":
                            raw_rows.append((row_idx, tuple(vals)))
                finally:
                    awb.close()
                parsed = self._reservation_rows_from_raw(raw_rows)
                if exp_count is not None and len(parsed) != int(exp_count):
                    errors.append(
                        f"Reservation archive '{rel}' row count mismatch: expected {exp_count}, found {len(parsed)}."
                    )
                for row in parsed:
                    row["archive_key"] = archive_key
                    row["archive_rel"] = rel
                all_rows.extend(parsed)
            except CanonicalIntegrityError as exc:
                errors.append(str(exc))
            except Exception as exc:
                errors.append(f"Unreadable reservation archive '{rel}': {type(exc).__name__}: {exc}")
        return all_rows, errors

    def _effective_max_active_reservation_rows(self, override: Optional[int] = None) -> int:
        if override is not None:
            return max(1, int(override))
        env_v = os.environ.get("MONEY_ACCOUNTING_MAX_ACTIVE_RESERVATIONS", "").strip()
        if env_v.isdigit() and int(env_v) >= 1:
            return int(env_v)
        return DEFAULT_MAX_ACTIVE_RESERVATION_ROWS

    def archive_finalized_reservations(
        self,
        *,
        max_active_rows: Optional[int] = None,
        archive_all_finalized: bool = False,
    ) -> Dict[str, Any]:
        """Partition finalized (`COMMITTED` / `*_RETIRED`) reservation rows into yearly Excel workbooks
        under `Master Records/<YYYY>/Number Reservations <YYYY>.xlsx` so `Account Registry.xlsx` stays
        bounded indefinitely across 100+ years without losing retired/committed IDs.
        """
        from .html_proof import sha256_file
        from .recovery import TemporaryRollbackSession, assert_no_unresolved_recovery_state

        limit = self._effective_max_active_reservation_rows(max_active_rows)
        with ExecutionLock(self.paths.temporary_dir, owner_script="registry.py", wait_timeout=5.0):
            assert_no_unresolved_recovery_state(self.paths, operation="archive finalized reservations")
            wb = self._load_wb()
            try:
                self.assert_ledger_compatible(operation="archive finalized reservations", wb=wb)
                active_rows = self.list_reservations(wb, include_archives=False)
                finalized = [
                    r
                    for r in active_rows
                    if r["status"].upper() == "COMMITTED" or is_retired_reservation_status(r["status"])
                ]
                if not archive_all_finalized and len(finalized) <= limit:
                    return {"ok": True, "archived_count": 0, "remaining_active_rows": len(active_rows)}

                to_archive = finalized if archive_all_finalized else finalized[: len(finalized) - limit]
                to_archive_row_idxs = {r["row_idx"] for r in to_archive}
                keep_rows = [r for r in active_rows if r["row_idx"] not in to_archive_row_idxs]

                index = self.get_reservation_archive_index(wb)
                by_year: Dict[str, List[Dict[str, Any]]] = {}
                for r in to_archive:
                    yr = (
                        r["local_date"][:4]
                        if len(r["local_date"]) >= 4 and r["local_date"][:4].isdigit()
                        else (
                            r["reserved_at"][:4]
                            if len(r["reserved_at"]) >= 4 and r["reserved_at"][:4].isdigit()
                            else "unassigned"
                        )
                    )
                    by_year.setdefault(yr, []).append(r)

                # Plan target archive paths and snapshot before mutating anything
                planned_targets: Dict[str, Tuple[str, Path, List[Dict[str, Any]]]] = {}
                for yr, yr_rows in sorted(by_year.items()):
                    base_key = yr
                    part_num = 1
                    while True:
                        key = base_key if part_num == 1 else f"{base_key}_part{part_num}"
                        existing_meta = index.get(key)
                        if existing_meta and int(existing_meta.get("row_count") or 0) + len(yr_rows) > MAX_YEARLY_ARCHIVE_ROWS:
                            part_num += 1
                            continue
                        fname = (
                            f"Number Reservations {yr}.xlsx"
                            if part_num == 1
                            else f"Number Reservations {yr}_part{part_num}.xlsx"
                        )
                        arch_dir = self.paths.master_records_dir / yr
                        planned_targets[key] = (yr, arch_dir / fname, yr_rows)
                        break

                session = TemporaryRollbackSession(
                    self.paths,
                    tx_id="RES_ARCHIVE",
                    account_id="REGISTRY",
                    checkpoint_filename="checkpoint_reservation_archive.json",
                    session_prefix="res_archive",
                )
                session.operation_type = "account_management"
                session.start(extra_meta={"account_action": "archive_reservations", "count": len(to_archive)})
                try:
                    session.snapshot_existing_file(self.registry_path)
                    planned_arch_dirs: List[Path] = []
                    for _, (_, arch_path, _) in planned_targets.items():
                        if arch_path.exists():
                            session.snapshot_existing_file(arch_path)
                        else:
                            if not arch_path.parent.exists() and arch_path.parent not in planned_arch_dirs:
                                planned_arch_dirs.append(arch_path.parent)
                                session.register_planned_created_dir(arch_path.parent)
                            session.register_planned_created_file(arch_path)
                    session.update_stage("STAGED")

                    archived_keys: List[str] = []
                    for key, (yr, arch_path, yr_rows) in planned_targets.items():
                        existing_entries: List[Dict[str, Any]] = []
                        if arch_path.exists():
                            awb = load_fast_canonical_workbook(arch_path, data_only=False)
                            try:
                                aws = awb["Number Reservations"]
                                raw_ex: List[Tuple[int, Tuple[Any, ...]]] = []
                                for ri in range(3, aws.max_row + 1):
                                    vs = tuple(aws.cell(row=ri, column=c).value for c in range(1, 9))
                                    if vs[0] is not None and str(vs[0]).strip() != "":
                                        raw_ex.append((ri, vs))
                                existing_entries = self._reservation_rows_from_raw(raw_ex)
                            finally:
                                awb.close()

                        seen_keys = {(e["normalized_tx_id"], e["status"].upper()) for e in existing_entries}
                        merged = list(existing_entries)
                        for r in yr_rows:
                            k = (r["normalized_tx_id"], r["status"].upper())
                            if k not in seen_keys:
                                merged.append(r)
                                seen_keys.add(k)

                        new_awb = _create_reservation_archive_workbook(
                            f"GLOBAL TRANSACTION NUMBER RESERVATIONS ARCHIVE — {key}"
                        )
                        try:
                            nws = new_awb["Number Reservations"]
                            next_arch_r = 3
                            for r in merged:
                                next_arch_r = (
                                    _append_reservation_row(
                                        nws,
                                        r["tx_id"],
                                        r["account_id"],
                                        r["status"],
                                        local_date_str=r["local_date"],
                                        local_time_str=r["local_time"],
                                        source_fingerprint=r["source_fingerprint"],
                                        original_filenames=r["original_filenames"],
                                        row_idx=next_arch_r,
                                        reserved_at=r["reserved_at"],
                                    )
                                    + 1
                                )
                            atomic_save_workbook(new_awb, arch_path)
                        finally:
                            new_awb.close()

                        nums = [r["tx_num"] for r in merged if r["tx_num"] is not None]
                        retired_count = sum(
                            1 for r in merged if is_retired_reservation_status(r["status"])
                        )
                        index[key] = {
                            "relative_path": self.paths.to_relative_posix(arch_path),
                            "sha256": sha256_file(arch_path),
                            "row_count": len(merged),
                            "min_tx_num": min(nums) if nums else None,
                            "max_tx_num": max(nums) if nums else None,
                            "retired_count": retired_count,
                        }
                        archived_keys.append(key)

                    # Rebuild active Number Reservations sheet with ONLY remaining rows
                    accelerate_workbook_styles(wb)
                    ws_res = wb["Number Reservations"]
                    if ws_res.max_row > 2:
                        ws_res.delete_rows(3, ws_res.max_row - 2)
                    next_keep_r = 3
                    for r in keep_rows:
                        next_keep_r = (
                            _append_reservation_row(
                                ws_res,
                                r["tx_id"],
                                r["account_id"],
                                r["status"],
                                local_date_str=r["local_date"],
                                local_time_str=r["local_time"],
                                source_fingerprint=r["source_fingerprint"],
                                original_filenames=r["original_filenames"],
                                row_idx=next_keep_r,
                                reserved_at=r["reserved_at"],
                            )
                            + 1
                        )

                    # Persist updated Reservation Archive Index in System State
                    ws_state = wb["System State"]
                    idx_json = json.dumps(index, sort_keys=True)
                    updated_state = False
                    for ri in range(3, ws_state.max_row + 1):
                        if str(ws_state.cell(row=ri, column=1).value or "").strip() == "Reservation Archive Index (JSON)":
                            set_text_cell(ws_state, ri, 2, idx_json)
                            updated_state = True
                            break
                    if not updated_state:
                        nr = ws_state.max_row + 1
                        set_text_cell(ws_state, nr, 1, "Reservation Archive Index (JSON)")
                        set_text_cell(ws_state, nr, 2, idx_json)
                        set_text_cell(
                            ws_state,
                            nr,
                            3,
                            "Yearly archived reservation workbooks preserving 100+ year bounded capacity.",
                        )
                        _style_data_row(ws_state, nr, 3, zebra=(nr % 2 == 0))

                    self._save_wb(wb)
                    session.update_stage("COMPLETED")
                    session.cleanup()
                    return {
                        "ok": True,
                        "archived_count": len(to_archive),
                        "remaining_active_rows": len(keep_rows),
                        "archive_keys": archived_keys,
                    }
                except InterruptedError:
                    raise
                except Exception:
                    session.rollback()
                    raise
            finally:
                wb.close()

    def get_reservation(
        self,
        tx_id: str,
        wb: Optional[openpyxl.Workbook] = None,
        *,
        include_archives: bool = True,
    ) -> Optional[Dict[str, Any]]:
        active_matches = [
            r for r in self.list_reservations(wb, include_archives=False) if tx_ids_equivalent(r["tx_id"], tx_id)
        ]
        matches = list(active_matches)
        if include_archives and not matches:
            index = self.get_reservation_archive_index(wb)
            if index:
                q_num = parse_canonical_tx_number(tx_id)
                matching_keys = [
                    k
                    for k, meta in index.items()
                    if q_num is None
                    or meta.get("min_tx_num") is None
                    or meta.get("max_tx_num") is None
                    or int(meta["min_tx_num"]) <= q_num <= int(meta["max_tx_num"])
                ]
                if matching_keys:
                    archived_rows, arch_errors = self.list_archived_reservations_detailed(
                        wb, archive_keys=matching_keys
                    )
                    if arch_errors:
                        raise CanonicalIntegrityError(
                            f"Corrupted/missing reservation archive workbook(s): {'; '.join(arch_errors)}",
                            errors=arch_errors,
                        )
                    matches = [r for r in archived_rows if tx_ids_equivalent(r["tx_id"], tx_id)]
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
                curr = _parse_counter_value(ws_state.cell(row=row_idx, column=2).value)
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
        wb: Optional[openpyxl.Workbook] = None,
        *,
        canonical_txs: Optional[List[Dict[str, Any]]] = None,
    ) -> int:
        """Compute global highest canonical transaction number across:
        - System State counter,
        - ALL Number Reservations (active, committed, and retired), AND
        - EVERY canonical account Excel workbook across every year and income-cycle sheet!
        """
        highest = 0
        if wb is None:
            self._read_snapshot()
            highest = max(
                highest,
                _parse_counter_value(self._snap_state.get("Last Assigned Canonical Transaction Number")),
            )
            for _, vals in self._snap_res_raw:
                num = parse_canonical_tx_number(str(vals[0] or ""))
                if num is not None:
                    highest = max(highest, num)
        else:
            ws_state = wb["System State"]
            for row_idx in range(3, ws_state.max_row + 1):
                if ws_state.cell(row=row_idx, column=1).value == "Last Assigned Canonical Transaction Number":
                    highest = max(highest, _parse_counter_value(ws_state.cell(row=row_idx, column=2).value))
            ws_res = wb["Number Reservations"]
            for row_idx in range(3, ws_res.max_row + 1):
                num = parse_canonical_tx_number(str(ws_res.cell(row=row_idx, column=1).value or ""))
                if num is not None:
                    highest = max(highest, num)
        for meta in self.get_reservation_archive_index(wb).values():
            max_archived = meta.get("max_tx_num")
            if max_archived is not None:
                highest = max(highest, int(max_archived))
        tx_list = canonical_txs if canonical_txs is not None else self.scan_all_canonical_transactions(wb)
        for occ in tx_list:
            if occ["tx_num"] is not None:
                highest = max(highest, occ["tx_num"])
        return highest

    def peek_next_transaction_id(
        self, *, canonical_txs: Optional[List[Dict[str, Any]]] = None
    ) -> str:
        """Read-only preview of the next global canonical transaction ID without reserving it."""
        self.get_canonical_start_date()
        return format_canonical_tx_id(
            self._highest_observed_tx_number(None, canonical_txs=canonical_txs) + 1
        )

    def validate_attached_reservation(
        self,
        tx_id: str,
        account_id: str,
        *,
        canonical_txs: Optional[List[Dict[str, Any]]] = None,
    ) -> Tuple[bool, str]:
        """Verify an already-reserved Transaction ID can legitimately accept late-arriving evidence."""
        tx_list = canonical_txs if canonical_txs is not None else self.scan_all_canonical_transactions()
        for occ in tx_list:
            if tx_ids_equivalent(occ["tx_id"], tx_id):
                return (
                    False,
                    f"Transaction ID '{tx_id}' is already committed in canonical Excel "
                    f"({occ['account_id']} {occ['year']}/{occ['sheet_name']}).",
                )
        res = self.get_reservation(tx_id)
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
        local_date: Optional[date] = None,
        wb: Optional[openpyxl.Workbook] = None,
        canonical_txs: Optional[List[Dict[str, Any]]] = None,
    ) -> None:
        """Strictly verify `tx_id` is globally available OR legitimately reserved for this exact event.

        Checks every canonical Excel workbook (all accounts, all years, all worksheets) AND
        all reservation records (ownership, account, fingerprint, and active/committed/retired status).
        """
        norm_id = normalize_tx_id(tx_id)
        acc_up = account_id.strip().upper()
        tx_list = canonical_txs if canonical_txs is not None else self.scan_all_canonical_transactions(wb)
        start_d = self.assert_ledger_compatible(
            operation=f"validate Transaction ID '{norm_id}'",
            wb=wb,
            check_records=True,
            canonical_txs=tx_list,
        )
        if local_date is not None and not is_date_canonical(local_date, start_d):
            if parse_canonical_tx_number(norm_id) is not None:
                raise ValueError(
                    f"Historical transaction dated {local_date.isoformat()} (< {start_d.isoformat()}) "
                    f"must NOT consume canonical transaction number '{norm_id}'."
                )

        # 1. Must NOT collide with any existing canonical Excel transaction across ALL accounts/years/sheets!
        for occ in tx_list:
            if tx_ids_equivalent(occ["tx_id"], tx_id):
                raise ValueError(
                    f"GLOBAL NUMBERING CONFLICT: Transaction ID '{norm_id}' already exists in canonical "
                    f"Excel workbook '{occ['workbook_rel']}' (account {occ['account_id']}, "
                    f"year {occ['year']}, sheet '{occ['sheet_name']}'). Never reuse or share IDs across "
                    "unrelated transactions."
                )

        # 2. Validate reservation status, ownership, account, and fingerprint (active + archived!)
        has_archives = bool(self.get_reservation_archive_index(wb))
        reservations = self.list_reservations(wb, include_archives=has_archives)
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
        *,
        canonical_txs: Optional[List[Dict[str, Any]]] = None,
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
            try:
                tx_list = canonical_txs if canonical_txs is not None else self.scan_all_canonical_transactions(wb)
                self.assert_snapshot_precondition(operation=f"reserve transaction number for {account_id}")
                stale_errs = self.detect_stale_registry_vs_workbooks(wb=wb, canonical_txs=tx_list)
                if stale_errs:
                    raise CanonicalIntegrityError(
                        f"Refusing to reserve transaction number with stale/mismatched Account Registry: "
                        + "; ".join(stale_errs),
                        errors=stale_errs,
                    )
                start_d = self.assert_ledger_compatible(
                    operation=f"reserve transaction number for {account_id}",
                    wb=wb,
                    check_records=True,
                    canonical_txs=tx_list,
                )
                if local_date_str and str(local_date_str).strip():
                    res_d = parse_canonical_start_date(local_date_str, context="reservation local_date")
                    if not is_date_canonical(res_d, start_d):
                        raise ValueError(
                            f"Historical date {res_d.isoformat()} precedes Canonical Accounting Start Date "
                            f"{start_d.isoformat()}; must not consume a canonical transaction ID."
                        )
                acc = next(
                    (a for a in self._accounts_from_wb(wb, include_closed=True) if a.account_id.upper() == account_id.strip().upper()),
                    None,
                )
                if acc is None:
                    raise ValueError(f"Unknown account_id for reservation: {account_id!r}")

                canonical_nums = {o["tx_num"] for o in tx_list if o["tx_num"] is not None}
                has_archives = bool(self.get_reservation_archive_index(wb))
                reservations = self.list_reservations(wb, include_archives=bool(source_fingerprint and has_archives))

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

                next_num = self._highest_observed_tx_number(wb, canonical_txs=tx_list) + 1
                tx_id = format_canonical_tx_id(next_num)
                self._set_counter_monotonic(wb, next_num)
                _append_reservation_row(
                    wb["Number Reservations"],
                    tx_id,
                    acc.account_id,
                    "RESERVED",
                    local_date_str=local_date_str,
                    local_time_str=local_time_str,
                    source_fingerprint=source_fingerprint,
                    original_filenames=original_filenames,
                )
                self._save_wb(wb)
                needs_archive = len(self._reservation_rows_from_raw([
                    (ri, tuple(wb["Number Reservations"].cell(row=ri, column=c).value for c in range(1, 9)))
                    for ri in range(3, wb["Number Reservations"].max_row + 1)
                    if wb["Number Reservations"].cell(row=ri, column=1).value is not None
                ])) > self._effective_max_active_reservation_rows()
            finally:
                wb.close()
            if needs_archive:
                self.archive_finalized_reservations()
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
            try:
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
                    arch_match = self.get_reservation(norm_id, wb=wb, include_archives=True)
                    if arch_match is not None:
                        arch_status = arch_match["status"].upper()
                        if is_retired_reservation_status(arch_status) and not is_retired_reservation_status(new_status):
                            raise ValueError(
                                f"RETIRED ID VIOLATION: Transaction ID '{norm_id}' is permanently "
                                f"retired in archive ({arch_status}) and cannot transition to '{new_status}'."
                            )
                        if arch_status == "COMMITTED" and new_status == "RESERVED":
                            raise ValueError(
                                f"Committed Transaction ID '{norm_id}' (archived) cannot revert to RESERVED."
                            )
                    _append_reservation_row(ws_res, norm_id, "", new_status)
                self._save_wb(wb)
            finally:
                wb.close()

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
        canonical_txs: Optional[List[Dict[str, Any]]] = None,
    ) -> None:
        """Record a committed/reserved canonical ID while strictly blocking retired-ID reactivation,
        duplicate commits, and cross-account reservation hijacking.
        """
        new_status = str(status).strip().upper()
        norm_id = normalize_tx_id(tx_id)
        acc_up = account_id.strip().upper()

        with ExecutionLock(self.paths.temporary_dir, owner_script="registry.py", wait_timeout=5.0):
            wb = self._load_wb()
            try:
                start_d = self.assert_ledger_compatible(
                    operation=f"register Transaction ID '{norm_id}'", wb=wb
                )
                num = parse_canonical_tx_number(norm_id)
                if local_date_str and str(local_date_str).strip() and num is not None:
                    reg_d = parse_canonical_start_date(local_date_str, context=f"Tx {norm_id} local_date")
                    if not is_date_canonical(reg_d, start_d):
                        raise ValueError(
                            f"Historical transaction '{norm_id}' dated {reg_d.isoformat()} "
                            f"(< {start_d.isoformat()}) must NOT consume a canonical transaction ID."
                        )
                ws_res = wb["Number Reservations"]
                highest = self._highest_observed_tx_number(wb, canonical_txs=canonical_txs)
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
                            cur_list = _parse_filenames_json(
                                ws_res.cell(row=row_idx, column=8).value, row_idx, norm_id
                            )
                            merged = list(dict.fromkeys([*cur_list, *original_filenames]))
                            ws_res.cell(row=row_idx, column=8, value=json.dumps(merged))
                        self._save_wb(wb)
                        return

                arch_match = self.get_reservation(norm_id, wb=wb, include_archives=True)
                if arch_match is not None and arch_match.get("archive_key"):
                    arch_status = arch_match["status"].upper()
                    if is_retired_reservation_status(arch_status):
                        raise ValueError(
                            f"RETIRED ID VIOLATION: Refusing to reactivate archived retired Transaction ID "
                            f"'{norm_id}' ({arch_status}) as '{new_status}'."
                        )
                    if arch_status == "COMMITTED" and new_status == "COMMITTED":
                        raise ValueError(
                            f"DUPLICATE COMMIT VIOLATION: Transaction ID '{norm_id}' is already COMMITTED in archive."
                        )

                _append_reservation_row(
                    ws_res,
                    norm_id,
                    account_id,
                    new_status,
                    local_date_str=local_date_str,
                    local_time_str=local_time_str,
                    source_fingerprint=source_fingerprint,
                    original_filenames=original_filenames,
                )
                self._save_wb(wb)
            finally:
                wb.close()

    # --- Section 30 & Audit Round 2/3: Account Management, Closing Reconciliation & Crash Recovery ---

    def _resolve_provisioning_year(
        self,
        year: Optional[int],
        actual_opening_date: Optional[str],
        *,
        canonical_start_date: date,
    ) -> int:
        if year is not None:
            if isinstance(year, bool) or not isinstance(year, int) or year < 1900 or year > 9999:
                raise ValueError(f"Invalid accounting year for account provisioning: {year!r}.")
            return year
        if actual_opening_date and str(actual_opening_date).strip():
            return parse_canonical_start_date(
                actual_opening_date, context="account actual_opening_date"
            ).year
        return canonical_start_date.year

    def _plan_account_provisioning(
        self, account: AccountRecord, year: int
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
        self, account: AccountRecord, year: int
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
        year: Optional[int] = None,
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
            raise ValueError("Valid 3-5 letter ISO currency code (e.g. USD, EUR, JPY) is required.")

        from .recovery import TemporaryRollbackSession, assert_no_unresolved_recovery_state

        with ExecutionLock(self.paths.temporary_dir, owner_script="registry.py", wait_timeout=5.0):
            assert_no_unresolved_recovery_state(
                self.paths, operation=f"add account {inst} - {acc_name} ({ccy})"
            )
            start_d = self.assert_ledger_compatible(
                operation=f"add account {inst} - {acc_name} ({ccy})"
            )
            target_year = self._resolve_provisioning_year(
                year, actual_opening_date, canonical_start_date=start_d
            )
            existing = self.list_accounts(include_closed=True)
            new_id = self.next_account_id()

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
                if (acc_dir_check / "Z-Raw").exists() or (acc_dir_check / str(target_year)).exists():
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

            planned_dirs, planned_wb = self._plan_account_provisioning(record, year=target_year)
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

                self._provision_account_folders_and_workbook(record, year=target_year)

                if simulate_failure_stage == "AFTER_PROVISION_BEFORE_REGISTRY":
                    raise RuntimeError("Simulated failure after folder provisioning before registry update.")
                if simulate_interrupt_stage == "AFTER_PROVISION_BEFORE_REGISTRY":
                    raise InterruptedError("Simulated interruption after folder provisioning before registry update.")

                wb = self._load_wb()
                try:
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
                        set_text_cell(ws, next_row, c_idx, val)
                    _style_data_row(ws, next_row, len(ACCOUNT_HEADERS), zebra=(next_row % 2 == 0))
                    self._save_wb(wb)
                finally:
                    wb.close()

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
        year: Optional[int] = None,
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
        year: Optional[int] = None,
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
        actual_balance: Optional[Decimal] = None
        latest_year: Optional[int] = None
        latest_sheet: Optional[str] = None
        year_balances: Dict[int, Optional[str]] = {}

        discovered_wbs, missing_wb_errors = discover_account_workbooks(self.paths, [acc])
        if missing_wb_errors:
            raise CanonicalIntegrityError(
                f"Cannot inspect closing position for {acc.account_id}: " + "; ".join(missing_wb_errors),
                errors=missing_wb_errors,
            )
        for _, year_num, _, wb_path in discovered_wbs:
            bal, sh_name, _ = get_latest_account_balance(wb_path)
            year_balances[year_num] = str(quantize_money(bal)) if bal is not None else None
            if bal is not None:
                actual_balance = quantize_money(bal)
                latest_year = year_num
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

            def _apply_close(ws, row_idx: int) -> None:
                close_dt = closing_date or date.today().isoformat()
                bal_label = (
                    f"0.00 {position['currency']}"
                    if position["actual_balance"] is not None
                    else "Uninitialized (no transactions)"
                )
                ws.cell(row=row_idx, column=7, value="Closed")
                ws.cell(row=row_idx, column=10, value=close_dt)
                existing_note = str(ws.cell(row=row_idx, column=12).value or "").strip()
                extra = f"Closed on {close_dt} (Verified canonical balance: {bal_label}"
                if reconciled_balance_note:
                    extra += f"; {reconciled_balance_note}"
                extra += ")"
                set_text_cell(ws, row_idx, 12, f"{existing_note}; {extra}".strip("; "))
                _style_data_row(ws, row_idx, len(ACCOUNT_HEADERS), closed=True)

            return self._mutate_account_row(
                action="close",
                account_id=account_id,
                mutator=_apply_close,
                simulate_interrupt_stage=simulate_interrupt_stage,
                interrupt_msg="Simulated interruption immediately after closing account.",
            )

    def _mutate_account_row(
        self,
        *,
        action: str,
        account_id: str,
        mutator: Callable[[Any, int], None],
        simulate_interrupt_stage: Optional[str] = None,
        interrupt_msg: str = "",
    ) -> AccountRecord:
        """Shared transactional wrapper for closing, reactivating, or renaming an Account Registry row."""
        from .recovery import TemporaryRollbackSession, assert_no_unresolved_recovery_state

        with ExecutionLock(self.paths.temporary_dir, owner_script="registry.py", wait_timeout=5.0):
            assert_no_unresolved_recovery_state(self.paths, operation=f"{action} account {account_id}")
            self.assert_ledger_compatible(operation=f"{action} account {account_id}")
            acc_up = account_id.strip().upper()
            session = TemporaryRollbackSession(
                self.paths,
                tx_id=f"ACC_{action.upper()}_{acc_up}",
                account_id=acc_up,
                checkpoint_filename=f"checkpoint_account_{action}_{acc_up}.json",
                session_prefix=f"account_{action}_{acc_up}",
            )
            session.operation_type = "account_management"
            session.start(extra_meta={"account_action": action, "account_id": acc_up})
            wb = None
            try:
                session.snapshot_existing_file(self.registry_path)
                session.update_stage("STAGED")
                wb = self._load_wb()
                ws = wb["Accounts"]
                for row_idx in range(3, ws.max_row + 1):
                    if str(ws.cell(row=row_idx, column=1).value or "").strip().upper() == acc_up:
                        mutator(ws, row_idx)
                        self._save_wb(wb)
                        if simulate_interrupt_stage == "AFTER_REGISTRY_SAVE":
                            raise InterruptedError(interrupt_msg)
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
            finally:
                if wb is not None:
                    wb.close()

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

        def _apply_reactivate(ws, row_idx: int) -> None:
            if str(ws.cell(row=row_idx, column=7).value or "").strip().lower() != "closed":
                raise ValueError(f"Account {account_id} is not closed.")
            ws.cell(row=row_idx, column=7, value="Active")
            ws.cell(row=row_idx, column=10, value=None)
            existing_note = str(ws.cell(row=row_idx, column=12).value or "").strip()
            extra = f"Reactivated on {date.today().isoformat()}"
            if reason:
                extra += f" ({reason})"
            set_text_cell(ws, row_idx, 12, f"{existing_note}; {extra}".strip("; "))
            _style_data_row(ws, row_idx, len(ACCOUNT_HEADERS), zebra=(row_idx % 2 == 0))

        return self._mutate_account_row(
            action="reactivate",
            account_id=account_id,
            mutator=_apply_reactivate,
            simulate_interrupt_stage=simulate_interrupt_stage,
            interrupt_msg="Simulated interruption immediately after reactivating account.",
        )

    def rename_account(
        self,
        account_id: str,
        new_account_name: str,
        new_display_name: Optional[str] = None,
        approved: bool = False,
        *,
        new_institution: Optional[str] = None,
        external_account_aliases: Optional[List[str]] = None,
        effective_date: Optional[str] = None,
        simulate_interrupt_stage: Optional[str] = None,
    ) -> AccountRecord:
        """Rename account or record bank-merger institution/alias changes while preserving permanent Account ID."""
        if not approved:
            raise PermissionError("Owner approval is required before renaming an account.")
        clean_name = _validate_safe_path_segment("New account name", new_account_name)
        clean_inst = (
            _validate_safe_path_segment("New institution", new_institution)
            if new_institution is not None and str(new_institution).strip()
            else None
        )
        eff_dt = effective_date or date.today().isoformat()
        clean_aliases = [str(a).strip() for a in (external_account_aliases or []) if str(a).strip()]

        def _apply_rename(ws, row_idx: int) -> None:
            old_inst = str(ws.cell(row=row_idx, column=2).value or "").strip()
            old_name = str(ws.cell(row=row_idx, column=3).value or "")
            note_parts: List[str] = []
            if clean_inst and clean_inst != old_inst:
                set_text_cell(ws, row_idx, 2, clean_inst)
                if old_inst:
                    note_parts.append(f"[FormerInst: {old_inst}]")
                note_parts.append(f"Institution changed from '{old_inst}' to '{clean_inst}' on {eff_dt}")
            set_text_cell(ws, row_idx, 3, clean_name)
            if new_display_name:
                set_text_cell(ws, row_idx, 4, new_display_name.strip())
            if old_name != clean_name:
                note_parts.append(f"Renamed from '{old_name}' on {eff_dt}")
            if clean_aliases:
                note_parts.append(f"[Aliases: {', '.join(clean_aliases)}]")
            existing_note = str(ws.cell(row=row_idx, column=12).value or "").strip()
            extra = "; ".join(note_parts) if note_parts else f"Updated metadata on {eff_dt}"
            set_text_cell(ws, row_idx, 12, f"{existing_note}; {extra}".strip("; "))

        return self._mutate_account_row(
            action="rename",
            account_id=account_id,
            mutator=_apply_rename,
            simulate_interrupt_stage=simulate_interrupt_stage,
            interrupt_msg="Simulated interruption immediately after renaming account.",
        )
