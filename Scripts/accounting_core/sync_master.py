"""One-way deterministic Master Workbook synchronization (`sync_master.py`).

Implements Section 23:
- Individual account workbooks are canonical; Master workbooks are strictly derived one-way.
- Detects unauthorized/manual edits to the Master workbook via SHA-256 fingerprint and reports
  them instead of silently overwriting.
- Consolidates active and closed accounts chronologically per income cycle.
- Preserves individual account identities, currencies, and per-account running balances
  (never adds SAR, MYR, PKR, etc. together).
- Consolidates internal transfers / currency conversions sharing the same Transaction ID
  without duplicating financial movements.
- Preserves settlement rows, Column A visual connections, and working relative proof hyperlinks.
"""

from __future__ import annotations

import shutil
from datetime import date, time
from decimal import Decimal
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple

import openpyxl

from .excel_engine import (
    create_blank_master_workbook,
    read_canonical_workbook_summary,
    rebuild_sheet_with_transactions,
    sanitize_sheet_title,
)
from .formula_eval import validate_workbook_formulas
from .html_proof import sha256_file
from .json_records import list_account_transaction_jsons, read_transaction_json
from .models import TransactionItem, TransactionRecord
from .money import ZERO, quantize_money
from .paths import ProjectPaths
from .registry import AccountRegistry


class ManualMasterEditError(RuntimeError):
    """Raised when the Master workbook was manually altered outside synchronization."""


def _consolidate_transfer_pair(
    tx_legs: List[TransactionRecord],
) -> TransactionRecord:
    """Consolidate two legs of a same-ID internal transfer / currency conversion into
    one non-duplicated Master record while preserving both account & currency details.
    """
    outgoing = next((t for t in tx_legs if t.flow_direction == "outgoing"), tx_legs[0])
    incoming = next((t for t in tx_legs if t.flow_direction == "incoming"), None)
    if incoming is None or incoming is outgoing:
        return outgoing

    # Keep the outgoing leg as primary anchor (with its exact account balance),
    # and embed the incoming leg cleanly in the transfer description & counterparty fields.
    note_leg = (
        f"Transfer: {outgoing.account_display_name} (-{quantize_money(outgoing.verified_total):.2f} {outgoing.currency}) "
        f"→ {incoming.account_display_name} (+{quantize_money(incoming.verified_total):.2f} {incoming.currency})"
    )
    items: List[TransactionItem] = []
    for idx, it in enumerate(outgoing.items):
        cloned = TransactionItem.from_dict(it.to_dict())
        if idx == 0:
            extra = f"To {incoming.account_display_name}: +{quantize_money(incoming.verified_total):.2f} {incoming.currency} (Bal after: {quantize_money(incoming.balance_after):.2f} {incoming.currency})"
            cloned.note = f"{cloned.note} | {extra}".strip(" |") if cloned.note else extra
        items.append(cloned)

    merged = TransactionRecord(
        transaction_id=outgoing.transaction_id,
        account_id=outgoing.account_id,
        account_display_name=f"{outgoing.account_display_name} → {incoming.account_display_name}",
        currency=outgoing.currency,
        transaction_type=outgoing.transaction_type,
        title=outgoing.title,
        summary_description=note_leg,
        primary_category=outgoing.primary_category,
        primary_subcategory=outgoing.primary_subcategory,
        local_date=outgoing.local_date,
        local_time=outgoing.local_time,
        country=outgoing.country,
        income_cycle=outgoing.income_cycle,
        items=items,
        verified_total=outgoing.verified_total,
        balance_before=outgoing.balance_before,
        balance_after=outgoing.balance_after,
        local_timezone=outgoing.local_timezone,
        utc_offset=outgoing.utc_offset,
        bank_timestamp=outgoing.bank_timestamp,
        bank_timezone=outgoing.bank_timezone,
        gps_coordinates=outgoing.gps_coordinates,
        location_name=outgoing.location_name,
        merchant=outgoing.merchant,
        receipt_number=outgoing.receipt_number,
        bank_reference=outgoing.bank_reference,
        purchase_currency=incoming.currency if incoming.currency != outgoing.currency else None,
        purchase_amount=incoming.verified_total if incoming.currency != outgoing.currency else None,
        exchange_rate=outgoing.exchange_rate,
        flow_direction="outgoing",
        counterparty_account_id=incoming.account_id,
        counterparty_account_display=incoming.account_display_name,
        counterparty_currency=incoming.currency,
        counterparty_amount=incoming.verified_total,
        related_transaction_ids=sorted(
            set(outgoing.related_transaction_ids) | set(incoming.related_transaction_ids)
        ),
        obligations=list(outgoing.obligations) + list(incoming.obligations),
        evidence=outgoing.evidence or incoming.evidence,
        html_proof_relative_path=outgoing.html_proof_relative_path or incoming.html_proof_relative_path,
        html_proof_sha256=outgoing.html_proof_sha256 or incoming.html_proof_sha256,
        canonical_evidence_account_id=outgoing.canonical_evidence_account_id or outgoing.account_id,
        is_canonical=outgoing.is_canonical,
    )
    return merged


def discover_available_years(paths: ProjectPaths, registry: AccountRegistry) -> List[int]:
    years = set()
    for acc in registry.list_accounts(include_closed=True):
        acc_dir = paths.account_folder(acc.relative_folder)
        if not acc_dir.exists():
            continue
        for child in acc_dir.iterdir():
            if child.is_dir() and child.name.isdigit() and len(child.name) == 4:
                years.add(int(child.name))
    return sorted(years) if years else [2026]


def synchronize_master_workbook(
    paths: ProjectPaths,
    registry: AccountRegistry,
    year: int,
    force_overwrite_manual_edit: bool = False,
) -> Dict[str, Any]:
    """Deterministically rebuild `Master Records/<year>/<year>.xlsx` from canonical account workbooks."""
    master_path = paths.master_workbook(year)
    stored_hashes = registry.get_master_sync_hashes()
    expected_hash = stored_hashes.get(str(year))

    # Detect unauthorized manual edits to Master workbook (Section 23)
    if master_path.exists() and expected_hash:
        actual_hash = sha256_file(master_path)
        if actual_hash != expected_hash and not force_overwrite_manual_edit:
            raise ManualMasterEditError(
                f"Manual edit detected in Master workbook {master_path} "
                f"(expected SHA-256 {expected_hash[:12]}..., found {actual_hash[:12]}...). "
                "Master workbooks are read-only derived views. Apply corrections to the "
                "canonical individual account workbook first, then re-run synchronization."
            )

    accounts = registry.list_accounts(include_closed=True)
    discrepancies: List[str] = []
    # cycle_title -> list of TransactionRecord
    cycle_tx_map: Dict[str, List[TransactionRecord]] = {}
    cycle_order: List[str] = []

    for acc in accounts:
        wb_path = paths.account_workbook(acc.relative_folder, year)
        ev_dir = paths.account_evidence_dir(acc.relative_folder, year)
        if not wb_path.exists():
            continue

        # 1. Read canonical Excel summary first (Excel is authoritative!)
        canonical_summary = read_canonical_workbook_summary(wb_path)
        if not canonical_summary["formula_validation"]["ok"]:
            raise RuntimeError(
                f"Canonical workbook formula error in {wb_path}: "
                f"{canonical_summary['formula_validation']['errors']}"
            )

        excel_tx_index: Dict[Tuple[str, str], Dict[str, Any]] = {}
        for sh in canonical_summary["sheets"]:
            for t_row in sh["transactions"]:
                excel_tx_index[(sh["sheet_name"], t_row["tx_id"])] = t_row

        # 2. Load detailed JSON sidecars and cross-check against canonical Excel
        for jp in list_account_transaction_jsons(ev_dir):
            tx = read_transaction_json(jp)
            if tx.year != year:
                continue
            sheet_key = sanitize_sheet_title(tx.income_cycle)
            excel_rec = excel_tx_index.get((sheet_key, tx.transaction_id))
            if excel_rec is None:
                discrepancies.append(
                    f"JSON {jp.name} ({acc.display_name}) not found in canonical Excel {wb_path.name} sheet '{sheet_key}'."
                )
                continue

            # Verify canonical Excel numbers match JSON; flag any divergence
            if excel_rec["verified_total"] != f"{quantize_money(tx.verified_total):.2f}":
                discrepancies.append(
                    f"Tx {tx.transaction_id} ({acc.display_name}): Excel verified total "
                    f"({excel_rec['verified_total']}) != JSON ({quantize_money(tx.verified_total):.2f}). "
                    "Excel is canonical."
                )
                tx.verified_total = quantize_money(excel_rec["verified_total"])
            if excel_rec["balance_before"] is not None and excel_rec["balance_before"] != f"{quantize_money(tx.balance_before):.2f}":
                discrepancies.append(
                    f"Tx {tx.transaction_id} ({acc.display_name}): Excel balance_before "
                    f"({excel_rec['balance_before']}) != JSON ({quantize_money(tx.balance_before):.2f})."
                )
                tx.balance_before = quantize_money(excel_rec["balance_before"])
            if excel_rec["balance_after"] is not None and excel_rec["balance_after"] != f"{quantize_money(tx.balance_after):.2f}":
                discrepancies.append(
                    f"Tx {tx.transaction_id} ({acc.display_name}): Excel balance_after "
                    f"({excel_rec['balance_after']}) != JSON ({quantize_money(tx.balance_after):.2f})."
                )
                tx.balance_after = quantize_money(excel_rec["balance_after"])

            if tx.income_cycle not in cycle_tx_map:
                cycle_tx_map[tx.income_cycle] = []
                cycle_order.append(tx.income_cycle)
            cycle_tx_map[tx.income_cycle].append(tx)

    # Build staged Master workbook inside Z-Temporary first for atomic safety
    paths.temporary_dir.mkdir(parents=True, exist_ok=True)
    staged_master = paths.temporary_dir / f"staged_master_{year}.xlsx"

    if not cycle_order:
        create_blank_master_workbook(staged_master, year=year)
    else:
        wb = openpyxl.Workbook()
        # Remove default empty sheet after building real cycle sheets
        default_sheet = wb.active

        total_tx_written = 0
        for cycle_title in cycle_order:
            raw_txs = cycle_tx_map[cycle_title]

            # Group same-ID internal transfers / currency conversions to avoid duplicate movements
            by_tx_id: Dict[str, List[TransactionRecord]] = {}
            for tx in raw_txs:
                by_tx_id.setdefault(tx.transaction_id, []).append(tx)

            consolidated: List[TransactionRecord] = []
            for tx_id, legs in by_tx_id.items():
                if len(legs) > 1 and any(leg.table_theme == "transfer" for leg in legs):
                    consolidated.append(_consolidate_transfer_pair(legs))
                else:
                    consolidated.extend(legs)

            # Chronological ordering across all accounts
            consolidated.sort(key=lambda t: (t.local_date, t.local_time, t.transaction_id))

            links: Dict[str, Optional[str]] = {}
            bal_overrides: Dict[Tuple[str, str], Decimal] = {}
            for tx in consolidated:
                bal_overrides[(tx.transaction_id, tx.account_id)] = tx.balance_before
                if tx.html_proof_relative_path:
                    proof_abs = paths.resolve_relative(tx.html_proof_relative_path)
                    links[tx.transaction_id] = paths.relative_hyperlink(master_path, proof_abs)
                else:
                    links[tx.transaction_id] = None

            rebuild_sheet_with_transactions(
                wb=wb,
                year=year,
                cycle_title=cycle_title,
                account_display="All Accounts",
                currency="",
                transactions=consolidated,
                proof_hyperlinks=links,
                is_master=True,
                master_balance_overrides=bal_overrides,
            )
            total_tx_written += len(consolidated)

        if default_sheet.title in wb.sheetnames and len(wb.sheetnames) > 1:
            del wb[default_sheet.title]
        wb.save(staged_master)

    # Validate every formula in the staged Master workbook BEFORE publishing!
    formula_res = validate_workbook_formulas(staged_master)
    if not formula_res.ok:
        staged_master.unlink(missing_ok=True)
        raise RuntimeError(f"Master workbook formula validation failed: {formula_res.errors}")

    master_path.parent.mkdir(parents=True, exist_ok=True)
    shutil.move(str(staged_master), str(master_path))
    new_hash = sha256_file(master_path)
    registry.set_master_sync_hash(year, new_hash)

    return {
        "ok": True,
        "year": year,
        "master_workbook": str(master_path),
        "master_sha256": new_hash,
        "cycles_synced": cycle_order,
        "formula_count": formula_res.formula_count,
        "discrepancies": discrepancies,
    }
