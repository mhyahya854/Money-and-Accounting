"""Cross-account, cross-cycle, and cross-year settlement & obligation manager.

Implements Sections 20 & 21:
- Shared payments (I pay first, friend pays in advance, friend pays on my behalf, treat)
- Unlimited partial repayments (no arbitrary blank rows pre-reserved)
- Loans (lent, borrowed, repayments)
- Refundable deposits (paid, returned, forfeited, received)
- Shared subscriptions (per billing cycle, multiple friends, advance/after contributions)
- Refunds linked to original purchase
- Updates original transaction's Excel settlement block (preserving native formulas!) and JSON sidecar,
  plus draws Column A visual connectors and cross-sheet/cross-year clickable hyperlinks.
"""

from __future__ import annotations

from decimal import Decimal
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple

import openpyxl

from .excel_engine import (
    get_latest_account_balance,
    rebuild_sheet_with_transactions,
    sanitize_sheet_title,
)
from .formula_eval import validate_workbook_formulas
from .json_records import (
    list_account_transaction_jsons,
    read_transaction_json,
    write_transaction_json,
)
from .models import ObligationRecord, SettlementPaymentRecord, TransactionRecord
from .money import ZERO, quantize_money
from .paths import ProjectPaths
from .registry import AccountRegistry


def find_all_obligations(
    paths: ProjectPaths,
    registry: AccountRegistry,
    only_open: bool = False,
) -> List[Dict[str, Any]]:
    """Scan all registered accounts (active & closed) across all years for obligations."""
    results: List[Dict[str, Any]] = []
    for acc in registry.list_accounts(include_closed=True):
        acc_dir = paths.account_folder(acc.relative_folder)
        if not acc_dir.exists():
            continue
        for year_dir in sorted(p for p in acc_dir.iterdir() if p.is_dir() and p.name.isdigit()):
            ev_dir = year_dir / "Transaction Evidence"
            for jp in list_account_transaction_jsons(ev_dir):
                tx = read_transaction_json(jp)
                for ob in tx.obligations:
                    ob.refresh_status()
                    if only_open and ob.status in ("RESOLVED", "FORFEITED", "WRITTEN OFF", "TREAT"):
                        continue
                    results.append(
                        {
                            "account_id": acc.account_id,
                            "account_display": acc.display_name,
                            "year": int(year_dir.name),
                            "income_cycle": tx.income_cycle,
                            "transaction_id": tx.transaction_id,
                            "json_path": jp,
                            "workbook_path": year_dir / f"{year_dir.name}.xlsx",
                            "obligation": ob,
                        }
                    )
    return results


def _reload_cycle_transactions_for_account(
    paths: ProjectPaths,
    account_rel_folder: str,
    year: int,
    income_cycle: str,
) -> Tuple[List[TransactionRecord], Dict[str, Optional[str]]]:
    ev_dir = paths.account_evidence_dir(account_rel_folder, year)
    wb_path = paths.account_workbook(account_rel_folder, year)
    txs: List[TransactionRecord] = []
    links: Dict[str, Optional[str]] = {}
    target_sheet = sanitize_sheet_title(income_cycle)

    for jp in list_account_transaction_jsons(ev_dir):
        tx = read_transaction_json(jp)
        if sanitize_sheet_title(tx.income_cycle) == target_sheet:
            txs.append(tx)
            if tx.html_proof_relative_path:
                proof_abs = paths.resolve_relative(tx.html_proof_relative_path)
                links[tx.transaction_id] = paths.relative_hyperlink(wb_path, proof_abs)
            else:
                links[tx.transaction_id] = None

    # Sort chronologically by local date, time, then transaction_id
    txs.sort(key=lambda t: (t.local_date, t.local_time, t.transaction_id))
    return txs, links


def apply_settlement_to_obligation(
    paths: ProjectPaths,
    registry: AccountRegistry,
    original_tx_id: str,
    obligation_id: str,
    settlement_tx: TransactionRecord,
    settled_amount: Decimal,
    is_forfeiture: bool = False,
    is_write_off: bool = False,
    note: str = "",
) -> Dict[str, Any]:
    """Apply a full/partial settlement, deposit return, or forfeiture to an existing obligation.

    Supports same-sheet, cross-income-cycle, cross-account, and cross-year settlements!
    Rebuilds ONLY the affected original cycle sheet cleanly so native Excel formulas stay
    100% accurate with zero pre-reserved blank rows, then updates the JSON sidecar.
    Never modifies finalized HTML proofs!
    """
    matches = [
        item
        for item in find_all_obligations(paths, registry, only_open=False)
        if item["transaction_id"] == original_tx_id
        and item["obligation"].obligation_id == obligation_id
    ]
    if not matches:
        raise KeyError(
            f"Obligation '{obligation_id}' on Transaction '{original_tx_id}' not found."
        )

    entry = matches[0]
    orig_json_path: Path = entry["json_path"]
    orig_wb_path: Path = entry["workbook_path"]
    orig_acc = registry.get_account(entry["account_id"])
    assert orig_acc is not None

    orig_tx = read_transaction_json(orig_json_path)
    target_ob: Optional[ObligationRecord] = None
    for ob in orig_tx.obligations:
        if ob.obligation_id == obligation_id:
            target_ob = ob
            break
    assert target_ob is not None

    amt = quantize_money(settled_amount)
    if amt <= ZERO:
        raise ValueError(f"Settlement amount must be positive, got {amt}")
    if amt > target_ob.remaining_amount:
        raise ValueError(
            f"Settlement amount ({amt}) exceeds remaining obligation ({target_ob.remaining_amount}) "
            f"on {obligation_id}."
        )

    # Determine clickable hyperlink target for cross-sheet / cross-year / cross-account links
    settle_acc = registry.get_account(settlement_tx.account_id)
    target_wb_rel: Optional[str] = None
    target_sheet: Optional[str] = sanitize_sheet_title(settlement_tx.income_cycle)

    if settle_acc is not None:
        settle_wb = paths.account_workbook(settle_acc.relative_folder, settlement_tx.year)
        if settle_wb.resolve() != orig_wb_path.resolve():
            target_wb_rel = paths.relative_hyperlink(orig_wb_path, settle_wb)

    if is_forfeiture:
        target_ob.forfeited_amount = quantize_money(target_ob.forfeited_amount + amt)
    elif is_write_off:
        target_ob.written_off_amount = quantize_money(target_ob.written_off_amount + amt)
    else:
        target_ob.settlements.append(
            SettlementPaymentRecord(
                settlement_tx_id=settlement_tx.transaction_id,
                amount=amt,
                local_date=settlement_tx.local_date.isoformat(),
                local_time=settlement_tx.local_time.strftime("%H:%M:%S"),
                country=settlement_tx.country,
                target_sheet=target_sheet,
                target_workbook_rel=target_wb_rel,
                note=note or f"Settled via Transaction {settlement_tx.transaction_id}",
            )
        )

    if settlement_tx.transaction_id not in orig_tx.related_transaction_ids:
        orig_tx.related_transaction_ids.append(settlement_tx.transaction_id)
    target_ob.refresh_status()

    # 1. Persist updated original transaction JSON (HTML proof stays untouched/immutable!)
    write_transaction_json(orig_json_path.parent, orig_tx)

    # 2. Rebuild original account's cycle worksheet cleanly so formulas & visual connectors update
    wb = openpyxl.load_workbook(orig_wb_path, data_only=False)
    orig_sheet_name = sanitize_sheet_title(orig_tx.income_cycle)

    # Preserve sheet opening balance or carry-forward formula from H4
    existing_h4 = wb[orig_sheet_name]["H4"].value if orig_sheet_name in wb.sheetnames else None
    carry_sheet: Optional[str] = None
    opening_val: Optional[Decimal] = None
    if isinstance(existing_h4, str) and existing_h4.startswith("=") and "!" in existing_h4:
        raw_sheet = existing_h4[1:].split("!", 1)[0]
        if raw_sheet.startswith("'") and raw_sheet.endswith("'"):
            raw_sheet = raw_sheet[1:-1].replace("''", "'")
        carry_sheet = raw_sheet
    elif existing_h4 is not None:
        opening_val = quantize_money(existing_h4)

    cycle_txs, links = _reload_cycle_transactions_for_account(
        paths, orig_acc.relative_folder, orig_tx.year, orig_tx.income_cycle
    )
    rebuild_sheet_with_transactions(
        wb=wb,
        year=orig_tx.year,
        cycle_title=orig_tx.income_cycle,
        account_display=orig_acc.display_name,
        currency=orig_acc.currency,
        transactions=cycle_txs,
        proof_hyperlinks=links,
        opening_balance=opening_val,
        carry_from_sheet=carry_sheet,
        is_master=False,
    )
    wb.save(orig_wb_path)

    # 3. Validate all Excel formulas on the updated workbook
    formula_check = validate_workbook_formulas(orig_wb_path)
    if not formula_check.ok:
        raise RuntimeError(
            f"Formula validation failed after settlement update on {orig_wb_path}: {formula_check.errors}"
        )

    return {
        "original_tx_id": original_tx_id,
        "obligation_id": obligation_id,
        "new_status": target_ob.status,
        "settled_amount": str(target_ob.settled_amount),
        "remaining_amount": str(target_ob.remaining_amount),
        "original_workbook": str(orig_wb_path),
    }
