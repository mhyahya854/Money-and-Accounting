"""One-way deterministic Master Workbook synchronization (`sync_master.py`).

Audit Round 1 fix (Section 2 — Make Excel Genuinely Canonical):
- Discovers ALL transactions directly by parsing canonical individual account `.xlsx`
  workbooks (`parse_canonical_workbook`), NEVER by iterating over JSON sidecars.
- Manual transactions created directly in canonical Excel WITHOUT JSON appear in Master
  and can automatically generate their financial JSON record.
- Manual edits to descriptions, categories, prices, or totals in canonical Excel take
  authoritative priority; discrepancies are reported and reconciled into JSON + Master.
- Missing or corrupted JSON sidecars never break Master sync or accounting; non-financial
  metadata (OCR text, evidence hashes) is preserved when available and marked unavailable
  when missing.
"""

from __future__ import annotations

import os
import shutil
from decimal import Decimal
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple

import openpyxl

from .excel_engine import (
    atomic_save_workbook,
    create_blank_master_workbook,
    parse_canonical_workbook,
    rebuild_sheet_with_transactions,
)
from .formula_eval import validate_workbook_formulas
from .html_proof import sha256_file
from .json_records import merge_and_sync_json_from_excel
from .models import TransactionItem, TransactionRecord
from .money import quantize_money
from .paths import ProjectPaths
from .registry import AccountRegistry


class ManualMasterEditError(RuntimeError):
    """Raised when the Master workbook was manually altered outside synchronization."""


def _consolidate_transfer_pair(
    tx_legs: List[TransactionRecord],
) -> TransactionRecord:
    outgoing = next((t for t in tx_legs if t.flow_direction == "outgoing"), tx_legs[0])
    incoming = next((t for t in tx_legs if t.flow_direction == "incoming"), None)
    if incoming is None or incoming is outgoing:
        return outgoing

    note_leg = (
        f"Transfer: {outgoing.account_display_name} (-{quantize_money(outgoing.verified_total):.2f} {outgoing.currency}) "
        f"→ {incoming.account_display_name} (+{quantize_money(incoming.verified_total):.2f} {incoming.currency})"
    )
    items: List[TransactionItem] = []
    for idx, it in enumerate(outgoing.items):
        cloned = TransactionItem.from_dict(it.to_dict())
        if idx == 0:
            extra = (
                f"To {incoming.account_display_name}: +{quantize_money(incoming.verified_total):.2f} "
                f"{incoming.currency} (Bal after: {quantize_money(incoming.balance_after):.2f} {incoming.currency})"
            )
            cloned.note = f"{cloned.note} | {extra}".strip(" |") if cloned.note else extra
        items.append(cloned)

    return TransactionRecord(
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
    regenerate_json_from_excel: bool = True,
) -> Dict[str, Any]:
    """Rebuild `Master Records/<year>/<year>.xlsx` strictly from canonical account Excel workbooks."""
    master_path = paths.master_workbook(year)
    stored_hashes = registry.get_master_sync_hashes()
    expected_hash = stored_hashes.get(str(year))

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
    json_reconciliation_reports: List[Dict[str, Any]] = []
    cycle_tx_map: Dict[str, List[TransactionRecord]] = {}
    cycle_order: List[str] = []

    for acc in accounts:
        wb_path = paths.account_workbook(acc.relative_folder, year)
        ev_dir = paths.account_evidence_dir(acc.relative_folder, year)
        if not wb_path.exists():
            continue

        # 1. Discover transactions DIRECTLY from canonical Excel (ZERO dependence on JSON!)
        excel_txs, formula_res = parse_canonical_workbook(wb_path, acc, project_root=paths.root)
        if not formula_res.ok:
            raise RuntimeError(
                f"Canonical workbook formula error in {wb_path}: {formula_res.errors}"
            )

        # 2. Reconcile / regenerate JSON sidecars FROM canonical Excel (Excel wins every financial conflict!)
        for excel_tx in excel_txs:
            reconciled_tx, j_rep = merge_and_sync_json_from_excel(
                paths=paths,
                evidence_dir=ev_dir,
                excel_tx=excel_tx,
                write_updated_json=regenerate_json_from_excel,
            )
            json_reconciliation_reports.append(j_rep)
            for d in j_rep["discrepancies"]:
                discrepancies.append(f"Tx {excel_tx.transaction_id} ({acc.display_name}): {d}")

            if reconciled_tx.income_cycle not in cycle_tx_map:
                cycle_tx_map[reconciled_tx.income_cycle] = []
                cycle_order.append(reconciled_tx.income_cycle)
            cycle_tx_map[reconciled_tx.income_cycle].append(reconciled_tx)

    # 3. Stage Master workbook atomically in Z-Temporary before publishing
    paths.temporary_dir.mkdir(parents=True, exist_ok=True)
    staged_master = paths.temporary_dir / f"staged_master_{year}.xlsx"

    if not cycle_order:
        create_blank_master_workbook(staged_master, year=year)
    else:
        wb = openpyxl.Workbook()
        default_sheet = wb.active

        for cycle_title in cycle_order:
            raw_txs = cycle_tx_map[cycle_title]

            by_tx_id: Dict[str, List[TransactionRecord]] = {}
            for tx in raw_txs:
                by_tx_id.setdefault(tx.transaction_id, []).append(tx)

            consolidated: List[TransactionRecord] = []
            for tx_id, legs in by_tx_id.items():
                if len(legs) > 1 and any(leg.table_theme == "transfer" for leg in legs):
                    consolidated.append(_consolidate_transfer_pair(legs))
                else:
                    consolidated.extend(legs)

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

        if default_sheet.title in wb.sheetnames and len(wb.sheetnames) > 1:
            del wb[default_sheet.title]
        atomic_save_workbook(wb, staged_master)

    # 4. Validate every Excel formula in staged Master BEFORE publishing!
    formula_res = validate_workbook_formulas(staged_master)
    if not formula_res.ok:
        staged_master.unlink(missing_ok=True)
        raise RuntimeError(f"Master workbook formula validation failed: {formula_res.errors}")

    master_path.parent.mkdir(parents=True, exist_ok=True)
    os.replace(str(staged_master), str(master_path))
    new_hash = sha256_file(master_path)
    registry.set_master_sync_hash(year, new_hash)

    return {
        "ok": True,
        "year": year,
        "master_workbook": paths.to_relative_posix(master_path),
        "master_sha256": new_hash,
        "cycles_synced": cycle_order,
        "formula_count": formula_res.formula_count,
        "libreoffice_checked": formula_res.libreoffice_checked,
        "discrepancies": discrepancies,
        "json_reconciliation": json_reconciliation_reports,
    }
