"""Global transaction numbering, 2/3-level item ID assignment, and evidence filename rules."""

from __future__ import annotations

import re
from datetime import date, time
from typing import Dict, List, Optional, Tuple

from .constants import EVIDENCE_TYPES
from .models import TransactionItem

# Approved universal evidence filename pattern:
#   01_YYYY-MM-DD_HHMMSS_Transaction01_01-Receipt.jpg
#   02_YYYY-MM-DD_HHMMSS-HHMMSS_Transaction02_01-Receipt.jpg   (verified time range)
#   03_YYYY-MM-DD_TIMEUNKNOWN_Transaction03_01-Receipt.jpg     (verified date only)
EVIDENCE_FILENAME_RE = re.compile(
    r"^(?P<tx_id>\d{2,})_"
    r"(?P<date>\d{4}-\d{2}-\d{2})_"
    r"(?P<time>\d{6}(?:-\d{6})?|TIMEUNKNOWN)_"
    r"Transaction(?P<tx_id_repeat>\d{2,})_"
    r"(?P<seq>\d{2})-"
    r"(?P<ev_type>[A-Za-z0-9]+)"
    r"(?P<ext>\.[A-Za-z0-9]+)$"
)


def format_canonical_tx_id(number: int) -> str:
    """Format global canonical transaction number (`01`, `02`, ..., `99`, `100`)."""
    if number < 1:
        raise ValueError(f"Canonical transaction numbers must start at 1, got {number}")
    return f"{number:02d}"


def parse_canonical_tx_number(tx_id: str) -> Optional[int]:
    """Return integer canonical ID if `tx_id` is ASCII canonical numeric, else None."""
    text = str(tx_id).strip()
    if re.fullmatch(r"[0-9]+", text):
        num = int(text)
        return num if num >= 1 else None
    return None


def normalize_tx_id(tx_id: str) -> str:
    """Normalize a transaction ID (canonical numeric IDs become zero-padded `01`, `02`, ...)."""
    text = str(tx_id).strip()
    num = parse_canonical_tx_number(text)
    if num is not None:
        return format_canonical_tx_id(num)
    return text


def tx_ids_equivalent(a: str, b: str) -> bool:
    """Compare two transaction IDs using canonical numeric identity when numeric."""
    sa = str(a or "").strip()
    sb = str(b or "").strip()
    if not sa or not sb:
        return False
    na = parse_canonical_tx_number(sa)
    nb = parse_canonical_tx_number(sb)
    if na is not None and nb is not None:
        return na == nb
    return sa.upper() == sb.upper()


def is_retired_reservation_status(status: str) -> bool:
    """Return True if a reservation status marks the transaction ID permanently retired."""
    return "RETIRED" in str(status or "").strip().upper()


def assign_item_ids(tx_id: str, items: List[TransactionItem]) -> List[TransactionItem]:
    """Assign permanent item IDs strictly following Section 9:
    - Single items: `01.01`, `01.02`, `01.03`
    - Multiple identical units of the same product: `01.02.01`, `01.02.02`
    - Never adds a third level unless multiple identical units exist.
    """
    # Group contiguous or explicitly keyed identical products
    groups: List[List[int]] = []
    key_to_group: Dict[str, int] = {}

    for idx, item in enumerate(items):
        explicit_key = (item.product_group_key or "").strip()
        if explicit_key:
            g_key = f"explicit::{explicit_key.lower()}"
        else:
            # Identical product detection: exact description + category + subcategory + final_price
            g_key = (
                f"auto::{item.description.strip().lower()}|"
                f"{item.category.strip().lower()}|"
                f"{item.subcategory.strip().lower()}|"
                f"{item.final_price}"
            )
        if g_key in key_to_group:
            groups[key_to_group[g_key]].append(idx)
        else:
            key_to_group[g_key] = len(groups)
            groups.append([idx])

    for group_num, member_indices in enumerate(groups, start=1):
        if len(member_indices) == 1:
            items[member_indices[0]].item_id = f"{tx_id}.{group_num:02d}"
        else:
            for unit_num, item_idx in enumerate(member_indices, start=1):
                items[item_idx].item_id = f"{tx_id}.{group_num:02d}.{unit_num:02d}"

    return items


def _validate_filename_tx_id(tx_id: str) -> str:
    cleaned = str(tx_id or "").strip()
    if (
        not cleaned
        or ".." in cleaned
        or any(ch in cleaned for ch in ("/", "\\", ":", "*", "?", '"', "<", ">", "|", "\x00"))
    ):
        raise ValueError(f"Unsafe transaction ID for filename generation: {tx_id!r}")
    return cleaned


def format_filename_time_token(
    local_time: Optional[time],
    *,
    time_precision: str = "exact",
    local_time_range_start: Optional[time] = None,
    local_time_range_end: Optional[time] = None,
) -> str:
    """Format the filename time token preserving time precision without fabricating a clock."""
    tp = str(time_precision or "exact").strip().lower()
    if tp == "date_only":
        return "TIMEUNKNOWN"
    if tp == "time_range":
        if local_time_range_start is None or local_time_range_end is None:
            raise ValueError("time_range precision requires both local_time_range_start and local_time_range_end.")
        return f"{local_time_range_start.strftime('%H%M%S')}-{local_time_range_end.strftime('%H%M%S')}"
    if local_time is None:
        raise ValueError("exact time precision requires local_time.")
    return local_time.strftime("%H%M%S")


def build_evidence_filename(
    tx_id: str,
    local_date: date,
    local_time: Optional[time],
    sequence: int,
    evidence_type: str,
    extension: str,
    *,
    time_precision: str = "exact",
    local_time_range_start: Optional[time] = None,
    local_time_range_end: Optional[time] = None,
) -> str:
    """Build exact Section 10 evidence filename:
    `<TxID>_<YYYY-MM-DD>_<HHMMSS|HHMMSS-HHMMSS|TIMEUNKNOWN>_Transaction<TxID>_<Seq>-<EvidenceType>.<ext>`
    """
    safe_tx = _validate_filename_tx_id(tx_id)
    if sequence < 1:
        raise ValueError(f"Evidence sequence must be >= 1, got {sequence}")
    ev_meta = EVIDENCE_TYPES.get(evidence_type)
    if ev_meta is None:
        raise ValueError(f"Unsupported evidence type: {evidence_type!r}")
    token = ev_meta["filename_token"]
    ext = extension.strip().lower()
    if not ext or any(ch in ext for ch in ("/", "\\", ":", "\x00", "..")):
        raise ValueError(f"Unsafe file extension: {extension!r}")
    if not ext.startswith("."):
        ext = f".{ext}"
    date_part = local_date.strftime("%Y-%m-%d")
    time_part = format_filename_time_token(
        local_time,
        time_precision=time_precision,
        local_time_range_start=local_time_range_start,
        local_time_range_end=local_time_range_end,
    )
    return f"{safe_tx}_{date_part}_{time_part}_Transaction{safe_tx}_{sequence:02d}-{token}{ext}"


def build_transaction_artifact_stem(
    tx_id: str,
    local_date: date,
    local_time: Optional[time],
    *,
    time_precision: str = "exact",
    local_time_range_start: Optional[time] = None,
    local_time_range_end: Optional[time] = None,
) -> str:
    """Build stem for paired JSON & HTML proof files:
    `01_YYYY-MM-DD_<HHMMSS|HHMMSS-HHMMSS|TIMEUNKNOWN>_Transaction01`
    """
    safe_tx = _validate_filename_tx_id(tx_id)
    time_part = format_filename_time_token(
        local_time,
        time_precision=time_precision,
        local_time_range_start=local_time_range_start,
        local_time_range_end=local_time_range_end,
    )
    return f"{safe_tx}_{local_date.strftime('%Y-%m-%d')}_{time_part}_Transaction{safe_tx}"


def parse_evidence_filename(filename: str) -> Optional[Dict[str, str]]:
    """Parse an already-standardized evidence filename, returning None if not compliant."""
    m = EVIDENCE_FILENAME_RE.match(filename)
    if not m:
        return None
    if m.group("tx_id") != m.group("tx_id_repeat"):
        return None
    return m.groupdict()


def is_standardized_evidence_filename(filename: str) -> bool:
    return parse_evidence_filename(filename) is not None


def evidence_sort_key(evidence_type: str, original_name: str = "") -> Tuple[int, str]:
    meta = EVIDENCE_TYPES.get(evidence_type, {"priority": 50})
    return (int(meta["priority"]), original_name.lower())
