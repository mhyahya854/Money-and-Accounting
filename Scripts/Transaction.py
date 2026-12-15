#!/usr/bin/env python3
"""Transaction.py — Principal Executable #2: Complete Transaction & Account Manager.

Implements Sections 13, 14, 22, 27, 30:
- Uses PaddleOCR-VL (`PP-DocLayoutV4` + `PaddleOCR-VL-1.8`) for advanced document recognition.
- Can automatically invoke `Raw.py` (lightweight PP-OCR) when unstandardized raw files exist.
- Provides a clean, numbered interactive CLI AND a deterministic structured JSON automation CLI
  for AI operators (including a 360M-parameter local model) sharing ONE single accounting engine.
- Enforces explicit owner approval before committing financial changes or deleting raw evidence.
"""

from __future__ import annotations

import argparse
import json
import os
import platform
import shutil
import subprocess
import sys
import webbrowser
from datetime import date, datetime, time
from decimal import Decimal
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple


def _maybe_reexec_in_local_venv() -> None:
    """Automatically run inside the OS-appropriate isolated local `.venv` when available."""
    if os.environ.get("MONEY_ACCOUNTING_NO_REEXEC") == "1":
        return
    scripts_dir = Path(__file__).resolve().parent
    deps_dir = scripts_dir / "PaddleOCR Dependencies"
    if platform.system() == "Windows":
        venv_py = deps_dir / "Windows Dependencies" / ".venv" / "Scripts" / "python.exe"
    else:
        venv_py = deps_dir / "CachyOS Dependencies" / ".venv" / "bin" / "python"

    if venv_py.exists():
        try:
            if Path(sys.executable).resolve() != venv_py.resolve():
                env = dict(os.environ)
                env["MONEY_ACCOUNTING_NO_REEXEC"] = "1"
                rc = subprocess.call(
                    [str(venv_py), str(Path(__file__).resolve()), *sys.argv[1:]], env=env
                )
                sys.exit(rc)
        except Exception:
            pass


if __name__ == "__main__":
    _maybe_reexec_in_local_venv()

_SCRIPTS_DIR = Path(__file__).resolve().parent
if str(_SCRIPTS_DIR) not in sys.path:
    sys.path.insert(0, str(_SCRIPTS_DIR))

import Raw as raw_module  # noqa: E402
from accounting_core.categories import CategoryCatalog  # noqa: E402
from accounting_core.constants import (  # noqa: E402
    EVIDENCE_MENU_ORDER,
    EVIDENCE_TYPES,
    INCOMING_CLASSIFICATION_MENU,
    TRANSACTION_TYPES,
)
from accounting_core.excel_engine import (  # noqa: E402
    get_latest_account_balance,
    read_canonical_workbook_summary,
)
from accounting_core.html_proof import sha256_file  # noqa: E402
from accounting_core.json_records import (  # noqa: E402
    list_account_transaction_jsons,
    read_transaction_json,
)
from accounting_core.models import (  # noqa: E402
    AccountRecord,
    EvidenceItem,
    ObligationRecord,
    TransactionItem,
    TransactionRecord,
)
from accounting_core.money import (  # noqa: E402
    ZERO,
    allocate_proportional,
    compute_tax_exclusive,
    compute_tax_inclusive_split,
    quantize_money,
    to_decimal,
)
from accounting_core.numbering import (  # noqa: E402
    assign_item_ids,
    build_evidence_filename,
    is_standardized_evidence_filename,
    parse_evidence_filename,
)
from accounting_core.ocr_engine import (  # noqa: E402
    LocalOCREngine,
    ParsedEvidenceInfo,
    parse_evidence_text,
)
from accounting_core.paths import ProjectPaths, detect_os_family  # noqa: E402
from accounting_core.recovery import (  # noqa: E402
    inspect_and_recover_interruption,
    list_pending_checkpoints,
    verify_transaction_integrity,
)
from accounting_core.registry import AccountRegistry  # noqa: E402
from accounting_core.settlements import find_all_obligations  # noqa: E402
from accounting_core.sync_master import (  # noqa: E402
    discover_available_years,
    synchronize_master_workbook,
)
from accounting_core.travel import lookup_travel_location  # noqa: E402
from accounting_core.workflow_engine import (  # noqa: E402
    build_accounting_preview,
    commit_transaction,
)


def _open_file_in_viewer(file_path: Path) -> bool:
    """Open an image, PDF, or standalone HTML proof in the OS default viewer."""
    try:
        if platform.system() == "Windows":
            os.startfile(str(file_path))  # type: ignore[attr-defined]
            return True
        if file_path.suffix.lower() == ".html":
            return webbrowser.open(file_path.as_uri())
        opener = shutil.which("xdg-open")
        if opener:
            subprocess.Popen([opener, str(file_path)])
            return True
    except Exception:
        pass
    return False


def _prompt(text: str, default: Optional[str] = None) -> str:
    suffix = f" [{default}]" if default is not None else ""
    raw = input(f"{text}{suffix}: ").strip()
    if not raw and default is not None:
        return default
    return raw


def _prompt_yes_no(text: str, default: bool = False) -> bool:
    hint = "[Y/n]" if default else "[y/N]"
    ans = input(f"{text} {hint}: ").strip().lower()
    if not ans:
        return default
    return ans in ("y", "yes", "1")


def _prompt_menu_choice(max_num: int, allow_zero: bool = True) -> int:
    while True:
        val = input("> ").strip()
        if val.isdigit():
            n = int(val)
            if (allow_zero and n == 0) or (1 <= n <= max_num):
                return n
        print(f"Please enter a number between {0 if allow_zero else 1} and {max_num}.")


# =============================================================================
# Payload Builder (shared by AI automation mode & scripted workflows)
# =============================================================================


def build_transaction_from_payload(
    paths: ProjectPaths,
    registry: AccountRegistry,
    payload: Dict[str, Any],
) -> Tuple[
    TransactionRecord,
    List[Tuple[EvidenceItem, Path]],
    Optional[TransactionRecord],
    List[Dict[str, Any]],
    Dict[str, Any],
]:
    """Deterministically construct a TransactionRecord (and optional transfer leg / evidence /
    settlement targets) from a structured JSON payload using the single canonical engine.
    """
    acc = registry.get_account(str(payload["account_id"]))
    if acc is None:
        raise ValueError(f"Unknown account_id: {payload['account_id']!r}")

    local_dt = date.fromisoformat(str(payload["local_date"]))
    local_tm = time.fromisoformat(str(payload.get("local_time") or "00:00:00"))
    tx_type = str(payload["transaction_type"])
    if tx_type not in TRANSACTION_TYPES:
        raise ValueError(f"Unknown transaction_type: {tx_type!r}")

    tx_id = str(payload.get("transaction_id") or "").strip()
    if not tx_id:
        # Read-only peek so invalid drafts or previews never burn a permanent transaction ID
        tx_id = registry.peek_next_transaction_id()

    currency = str(payload.get("currency") or acc.currency).upper()
    flow = str(payload.get("flow_direction") or TRANSACTION_TYPES[tx_type]["flow"])
    if flow == "transfer":
        flow = "outgoing"

    items_raw = payload.get("items") or []
    items: List[TransactionItem] = []
    for raw_item in items_raw:
        qty = int(raw_item.get("quantity", 1))
        for _ in range(max(1, qty)):
            pre = raw_item.get("pre_tax_price")
            tax = raw_item.get("tax_amount")
            tax_rate = raw_item.get("tax_rate_percent")
            tax_mode = str(raw_item.get("tax_mode") or "exclusive")
            disc = quantize_money(raw_item.get("discount_amount") or ZERO)
            svc = quantize_money(raw_item.get("service_charge_amount") or ZERO)

            if "final_price" in raw_item and raw_item["final_price"] is not None:
                final_p = quantize_money(raw_item["final_price"])
                if pre is None and tax is None and tax_mode == "inclusive" and tax_rate is not None:
                    pre_dec, tax_dec = compute_tax_inclusive_split(final_p, to_decimal(tax_rate))
                else:
                    pre_dec = quantize_money(pre) if pre is not None else final_p
                    tax_dec = quantize_money(tax) if tax is not None else (ZERO if tax_mode == "exempt" else None)
            else:
                pre_dec = quantize_money(pre if pre is not None else ZERO)
                if tax is not None:
                    tax_dec = quantize_money(tax)
                elif tax_rate is not None and tax_mode == "exclusive":
                    tax_dec, _ = compute_tax_exclusive(pre_dec, to_decimal(tax_rate))
                elif tax_mode == "exempt":
                    tax_dec = ZERO
                else:
                    tax_dec = None
                final_p = quantize_money(pre_dec + (tax_dec or ZERO) - disc + svc)

            items.append(
                TransactionItem(
                    description=str(raw_item["description"]),
                    brand=raw_item.get("brand"),
                    size=raw_item.get("size"),
                    category=str(raw_item["category"]),
                    subcategory=str(raw_item["subcategory"]),
                    pre_tax_price=pre_dec,
                    tax_amount=tax_dec,
                    tax_rate_percent=to_decimal(tax_rate) if tax_rate is not None else None,
                    tax_mode=tax_mode,
                    discount_amount=disc,
                    service_charge_amount=svc,
                    final_price=final_p,
                    original_currency=raw_item.get("original_currency"),
                    original_amount=(
                        quantize_money(raw_item["original_amount"])
                        if raw_item.get("original_amount") is not None
                        else None
                    ),
                    note=raw_item.get("note"),
                    product_group_key=raw_item.get("product_group_key"),
                )
            )

    # Optional foreign-currency deterministic allocation to actual debited account currency
    if (
        payload.get("purchase_currency")
        and str(payload["purchase_currency"]).upper() != currency
        and payload.get("bank_deduction") is not None
        and payload.get("allocate_fx_to_items", False)
        and items
    ):
        debit = quantize_money(payload["bank_deduction"])
        weights = [it.original_amount if it.original_amount is not None else it.final_price for it in items]
        allocated = allocate_proportional(debit, weights)
        for it, alloc_amt in zip(items, allocated):
            if it.original_currency is None:
                it.original_currency = str(payload["purchase_currency"]).upper()
                it.original_amount = it.final_price
            it.final_price = alloc_amt
            it.pre_tax_price = alloc_amt
            it.tax_amount = None
            it.tax_mode = "unknown"

    verified_total = quantize_money(
        payload["verified_total"]
        if payload.get("verified_total") is not None
        else sum((i.final_price for i in items), ZERO)
    )

    wb_path = paths.account_workbook(acc.relative_folder, local_dt.year)
    income_cycle = str(payload.get("income_cycle") or registry.get_state("Current Active Income Cycle") or "Cycle 1")

    if payload.get("balance_before") is not None:
        bal_before = quantize_money(payload["balance_before"])
    else:
        latest_bal, _, _ = get_latest_account_balance(wb_path, income_cycle)
        if latest_bal is not None:
            bal_before = latest_bal
        elif payload.get("opening_balance") is not None:
            bal_before = quantize_money(payload["opening_balance"])
        else:
            raise ValueError(
                f"Balance before transaction unknown for {acc.display_name}. "
                "Provide `balance_before` or `opening_balance`."
            )

    if flow == "outgoing":
        bal_after = quantize_money(bal_before - verified_total)
    elif flow == "incoming":
        bal_after = quantize_money(bal_before + verified_total)
    else:
        bal_after = bal_before

    obligations: List[ObligationRecord] = []
    for idx, ob_raw in enumerate(payload.get("obligations") or [], start=1):
        ob_id = str(ob_raw.get("obligation_id") or f"OB-{tx_id}-{idx:02d}")
        ob = ObligationRecord(
            obligation_id=ob_id,
            obligation_type=str(ob_raw["obligation_type"]),
            counterparty=str(ob_raw["counterparty"]),
            currency=str(ob_raw.get("currency") or currency).upper(),
            original_amount=quantize_money(ob_raw["original_amount"]),
            status=str(ob_raw.get("status") or "UNRESOLVED"),
            summary_text=str(ob_raw.get("summary_text") or ""),
        )
        ob.refresh_status()
        obligations.append(ob)

    evidence_pairs: List[Tuple[EvidenceItem, Path]] = []
    for seq_idx, ev_raw in enumerate(payload.get("evidence_files") or [], start=1):
        src_p = Path(ev_raw["path"])
        if not src_p.is_absolute():
            src_p = paths.resolve_relative(src_p)
        ev_type = str(ev_raw.get("evidence_type") or "Receipt")
        if ev_type not in EVIDENCE_TYPES:
            raise ValueError(f"Unsupported evidence_type: {ev_type}")
        std_name = str(
            ev_raw.get("standardized_filename")
            or build_evidence_filename(tx_id, local_dt, local_tm, seq_idx, ev_type, src_p.suffix)
        )
        ev_item = EvidenceItem(
            evidence_type=ev_type,
            display_label=EVIDENCE_TYPES[ev_type]["display"],
            original_filename=str(ev_raw.get("original_filename") or src_p.name),
            standardized_filename=std_name,
            source_path=str(src_p),
            sequence=seq_idx,
            ocr_engine=ev_raw.get("ocr_engine"),
            raw_ocr_text=ev_raw.get("raw_ocr_text"),
        )
        evidence_pairs.append((ev_item, src_p))

    tx = TransactionRecord(
        transaction_id=tx_id,
        account_id=acc.account_id,
        account_display_name=acc.display_name,
        currency=currency,
        transaction_type=tx_type,
        title=str(payload.get("title") or TRANSACTION_TYPES[tx_type]["label"]),
        summary_description=str(payload.get("summary_description") or payload.get("title") or "Transaction total"),
        primary_category=str(payload.get("primary_category") or items[0].category),
        primary_subcategory=str(payload.get("primary_subcategory") or items[0].subcategory),
        local_date=local_dt,
        local_time=local_tm,
        country=str(payload["country"]),
        income_cycle=income_cycle,
        items=items,
        verified_total=verified_total,
        balance_before=bal_before,
        balance_after=bal_after,
        local_timezone=payload.get("local_timezone"),
        utc_offset=payload.get("utc_offset"),
        bank_timestamp=payload.get("bank_timestamp"),
        bank_timezone=payload.get("bank_timezone"),
        gps_coordinates=payload.get("gps_coordinates"),
        location_name=payload.get("location_name"),
        merchant=payload.get("merchant"),
        receipt_number=payload.get("receipt_number"),
        bank_reference=payload.get("bank_reference"),
        receipt_subtotal=(
            quantize_money(payload["receipt_subtotal"])
            if payload.get("receipt_subtotal") is not None
            else None
        ),
        receipt_tax_total=(
            quantize_money(payload["receipt_tax_total"])
            if payload.get("receipt_tax_total") is not None
            else None
        ),
        receipt_discount_total=quantize_money(payload.get("receipt_discount_total") or ZERO),
        receipt_service_charge=quantize_money(payload.get("receipt_service_charge") or ZERO),
        receipt_rounding_adjustment=quantize_money(payload.get("receipt_rounding_adjustment") or ZERO),
        bank_deduction=(
            quantize_money(payload["bank_deduction"])
            if payload.get("bank_deduction") is not None
            else (verified_total if flow != "non_monetary" else None)
        ),
        purchase_currency=payload.get("purchase_currency"),
        purchase_amount=(
            quantize_money(payload["purchase_amount"])
            if payload.get("purchase_amount") is not None
            else None
        ),
        exchange_rate=(
            to_decimal(payload["exchange_rate"]) if payload.get("exchange_rate") is not None else None
        ),
        flow_direction=flow,
        related_transaction_ids=list(payload.get("related_transaction_ids") or []),
        obligations=obligations,
        evidence=[ev for ev, _ in evidence_pairs],
        ocr_verification=dict(payload.get("ocr_verification") or {}),
    )
    assign_item_ids(tx.transaction_id, tx.items)

    # Optional counterparty leg for internal transfers / cash withdrawals / cash deposits / currency conversions
    cp_tx: Optional[TransactionRecord] = None
    cp_opening: Optional[Decimal] = None
    if payload.get("counterparty_account_id"):
        cp_acc = registry.get_account(str(payload["counterparty_account_id"]))
        if cp_acc is None:
            raise ValueError(f"Unknown counterparty_account_id: {payload['counterparty_account_id']!r}")
        cp_amount = quantize_money(
            payload["counterparty_amount"]
            if payload.get("counterparty_amount") is not None
            else verified_total
        )
        cp_wb = paths.account_workbook(cp_acc.relative_folder, local_dt.year)
        if payload.get("counterparty_balance_before") is not None:
            cp_bal_before = quantize_money(payload["counterparty_balance_before"])
        else:
            cp_latest, _, _ = get_latest_account_balance(cp_wb, income_cycle)
            if cp_latest is not None:
                cp_bal_before = cp_latest
            elif payload.get("counterparty_opening_balance") is not None:
                cp_bal_before = quantize_money(payload["counterparty_opening_balance"])
                cp_opening = cp_bal_before
            else:
                cp_bal_before = ZERO
                cp_opening = ZERO

        cp_flow = "incoming" if flow == "outgoing" else "outgoing"
        cp_bal_after = (
            quantize_money(cp_bal_before + cp_amount)
            if cp_flow == "incoming"
            else quantize_money(cp_bal_before - cp_amount)
        )

        tx.counterparty_account_id = cp_acc.account_id
        tx.counterparty_account_display = cp_acc.display_name
        tx.counterparty_currency = cp_acc.currency
        tx.counterparty_amount = cp_amount

        cp_item = TransactionItem(
            description=f"Transfer from {acc.display_name} ({verified_total:.2f} {acc.currency})",
            category=tx.primary_category,
            subcategory=tx.primary_subcategory,
            pre_tax_price=cp_amount,
            tax_amount=ZERO,
            tax_mode="exempt",
            final_price=cp_amount,
        )
        cp_tx = TransactionRecord(
            transaction_id=tx_id,
            account_id=cp_acc.account_id,
            account_display_name=cp_acc.display_name,
            currency=cp_acc.currency,
            transaction_type=tx_type,
            title=tx.title,
            summary_description=f"Transfer received from {acc.display_name}",
            primary_category=tx.primary_category,
            primary_subcategory=tx.primary_subcategory,
            local_date=local_dt,
            local_time=local_tm,
            country=tx.country,
            income_cycle=income_cycle,
            items=[cp_item],
            verified_total=cp_amount,
            balance_before=cp_bal_before,
            balance_after=cp_bal_after,
            local_timezone=tx.local_timezone,
            utc_offset=tx.utc_offset,
            gps_coordinates=tx.gps_coordinates,
            location_name=tx.location_name,
            bank_reference=tx.bank_reference,
            exchange_rate=tx.exchange_rate,
            flow_direction=cp_flow,
            counterparty_account_id=acc.account_id,
            counterparty_account_display=acc.display_name,
            counterparty_currency=acc.currency,
            counterparty_amount=verified_total,
            canonical_evidence_account_id=acc.account_id,
        )
        assign_item_ids(cp_tx.transaction_id, cp_tx.items)

    settlement_targets = list(payload.get("settlement_targets") or [])
    opts = {
        "opening_balance": (
            quantize_money(payload["opening_balance"])
            if payload.get("opening_balance") is not None
            else None
        ),
        "counterparty_opening_balance": (
            quantize_money(payload["counterparty_opening_balance"])
            if payload.get("counterparty_opening_balance") is not None
            else cp_opening
        ),
        "start_new_income_cycle": bool(payload.get("start_new_income_cycle", False)),
        "previous_income_cycle": payload.get("previous_income_cycle"),
    }
    return tx, evidence_pairs, cp_tx, settlement_targets, opts


# =============================================================================
# Interactive CLI Flows (Sections 13, 14, 22, 30)
# =============================================================================


def _select_account_interactive(
    registry: AccountRegistry, prompt_title: str = "Select Account", include_closed: bool = False
) -> Optional[AccountRecord]:
    accounts = registry.list_accounts(include_closed=include_closed)
    print(f"\n{prompt_title}:")
    for idx, acc in enumerate(accounts, start=1):
        print(f"  [{idx}] {acc.account_id} | {acc.display_name} ({acc.currency}) [{acc.status}]")
    print("  [0] Cancel")
    choice = _prompt_menu_choice(len(accounts))
    return None if choice == 0 else accounts[choice - 1]


def _select_category_interactive(catalog: CategoryCatalog) -> Tuple[str, str]:
    cats = catalog.list_categories()
    print("\nSelect Category:")
    for idx, c in enumerate(cats, start=1):
        tag = " [Provisional]" if c.provisional else ""
        print(f"  [{idx}] {c.name}{tag}")
    c_idx = _prompt_menu_choice(len(cats), allow_zero=False)
    cat = cats[c_idx - 1]
    print(f"\nSelect Subcategory under '{cat.name}':")
    for idx, s in enumerate(cat.subcategories, start=1):
        print(f"  [{idx}] {s.name} — {s.description[:72]}")
    s_idx = _prompt_menu_choice(len(cat.subcategories), allow_zero=False)
    return cat.name, cat.subcategories[s_idx - 1].name


def _display_stage6_items(tx: TransactionRecord) -> None:
    print("\n" + "-" * 64)
    subtotal = ZERO
    tax_tot = ZERO
    final_tot = ZERO
    for idx, it in enumerate(tx.items, start=1):
        print(f"[{idx}] {it.description}")
        print(f"    Category:    {it.category}")
        print(f"    Subcategory: {it.subcategory}")
        if it.pre_tax_price is not None:
            print(f"    Item Price:  {quantize_money(it.pre_tax_price):.2f} {tx.currency}")
            subtotal += quantize_money(it.pre_tax_price)
        if it.tax_amount is not None:
            print(f"    Tax:         {quantize_money(it.tax_amount):.2f} {tx.currency}")
            tax_tot += quantize_money(it.tax_amount)
        else:
            print("    Tax:         Unknown")
        print(f"    Final Price: {quantize_money(it.final_price):.2f} {tx.currency}\n")
        final_tot += quantize_money(it.final_price)

    print(f"Subtotal:       {subtotal:10.2f} {tx.currency}")
    print(f"Tax:            {tax_tot:10.2f} {tx.currency}")
    print(f"Final Total:    {final_tot:10.2f} {tx.currency}")
    if tx.bank_deduction is not None:
        print(f"Bank Deduction: {quantize_money(tx.bank_deduction):10.2f} {tx.currency}")
    print("-" * 64)


def _interactive_corrections_stage7(
    tx: TransactionRecord, catalog: CategoryCatalog
) -> None:
    """Section 14 Stage 7: Single & batch item corrections + transaction-level corrections."""
    print("\nCorrection Scope:")
    print("  [1] Correct Individual or Multiple Items (Batch supported, e.g. 2,3)")
    print("  [2] Correct Transaction-Level Fields (Merchant, Date, Time, Country, Title, Totals)")
    print("  [0] Back")
    scope = _prompt_menu_choice(2)
    if scope == 0:
        return

    if scope == 2:
        tx.title = _prompt("Title", tx.title)
        tx.summary_description = _prompt("Summary Description", tx.summary_description)
        tx.merchant = _prompt("Merchant", tx.merchant or "") or None
        tx.local_date = date.fromisoformat(_prompt("Local Date (YYYY-MM-DD)", tx.local_date.isoformat()))
        tx.local_time = time.fromisoformat(_prompt("Local Time (HH:MM:SS)", tx.local_time.strftime("%H:%M:%S")))
        tx.country = _prompt("Country", tx.country)
        tx.verified_total = quantize_money(_prompt("Verified Total", str(tx.verified_total)))
        if tx.flow_direction == "outgoing":
            tx.balance_after = quantize_money(tx.balance_before - tx.verified_total)
        elif tx.flow_direction == "incoming":
            tx.balance_after = quantize_money(tx.balance_before + tx.verified_total)
        return

    raw_sel = input("Select items to correct (e.g. 1 or 2,3): ").strip()
    indices: List[int] = []
    for part in raw_sel.split(","):
        part = part.strip()
        if part.isdigit():
            n = int(part)
            if 1 <= n <= len(tx.items):
                indices.append(n - 1)
    if not indices:
        print("No valid items selected.")
        return

    print(
        "\nSelect information to correct:\n"
        "[1] Product Name\n"
        "[2] Category\n"
        "[3] Subcategory\n"
        "[4] Item Price\n"
        "[5] Tax Rate\n"
        "[6] Tax Amount\n"
        "[7] Quantity\n"
        "[8] Remove Item\n"
        "[9] Add Item\n"
        "[0] Back"
    )
    field_choice = _prompt_menu_choice(9)
    if field_choice == 0:
        return
    if field_choice == 1:
        new_name = _prompt("New Product Name (include brand & size if known)")
        for i in indices:
            tx.items[i].description = new_name
    elif field_choice in (2, 3):
        cat, sub = _select_category_interactive(catalog)
        for i in indices:
            tx.items[i].category = cat
            tx.items[i].subcategory = sub
    elif field_choice == 4:
        new_p = quantize_money(_prompt("New Pre-Tax Item Price"))
        for i in indices:
            tx.items[i].pre_tax_price = new_p
            tx.items[i].final_price = quantize_money(new_p + (tx.items[i].tax_amount or ZERO))
    elif field_choice == 5:
        rate = to_decimal(_prompt("Tax Rate % (e.g. 6 or 15)"))
        for i in indices:
            base = tx.items[i].pre_tax_price or tx.items[i].final_price
            tax_amt, final_p = compute_tax_exclusive(base, rate)
            tx.items[i].tax_rate_percent = rate
            tx.items[i].tax_amount = tax_amt
            tx.items[i].final_price = final_p
    elif field_choice == 6:
        new_t = quantize_money(_prompt("New Tax Amount"))
        for i in indices:
            tx.items[i].tax_amount = new_t
            base = tx.items[i].pre_tax_price or ZERO
            tx.items[i].final_price = quantize_money(base + new_t)
    elif field_choice == 7:
        qty = int(_prompt("Total identical units for selected item", "1"))
        target = tx.items[indices[0]]
        if qty > 1:
            for _ in range(qty - 1):
                tx.items.insert(indices[0] + 1, TransactionItem.from_dict(target.to_dict()))
    elif field_choice == 8:
        for i in sorted(set(indices), reverse=True):
            if len(tx.items) > 1:
                tx.items.pop(i)
    elif field_choice == 9:
        desc = _prompt("Product Description")
        cat, sub = _select_category_interactive(catalog)
        pre = quantize_money(_prompt("Pre-tax Item Price", "0.00"))
        tax_in = _prompt("Tax Amount (blank for 0.00)", "0.00")
        tax_v = quantize_money(tax_in)
        tx.items.append(
            TransactionItem(
                description=desc,
                category=cat,
                subcategory=sub,
                pre_tax_price=pre,
                tax_amount=tax_v,
                final_price=quantize_money(pre + tax_v),
            )
        )

    # Recalculate totals & balances after correction
    tx.verified_total = quantize_money(sum((it.final_price for it in tx.items), ZERO))
    if tx.flow_direction == "outgoing":
        tx.balance_after = quantize_money(tx.balance_before - tx.verified_total)
        tx.bank_deduction = tx.verified_total
    elif tx.flow_direction == "incoming":
        tx.balance_after = quantize_money(tx.balance_before + tx.verified_total)
        tx.bank_deduction = tx.verified_total
    assign_item_ids(tx.transaction_id, tx.items)


def _interactive_account_management(paths: ProjectPaths, registry: AccountRegistry) -> None:
    while True:
        print(
            "\nACCOUNT MANAGEMENT\n\n"
            "[1] View All Accounts\n"
            "[2] Add Bank Account\n"
            "[3] Add Physical Cash Currency\n"
            "[4] Add Currency to Existing Account\n"
            "[5] Close Account\n"
            "[6] Reactivate Account\n"
            "[7] Rename Account\n"
            "[0] Return to Main Menu"
        )
        choice = _prompt_menu_choice(7)
        if choice == 0:
            return
        try:
            if choice == 1:
                print("\nRegistered Accounts:")
                for acc in registry.list_accounts(include_closed=True):
                    print(
                        f"  {acc.account_id} | {acc.institution} / {acc.account_name} "
                        f"| {acc.currency} | {acc.status} | Folder: {acc.relative_folder}"
                    )
            elif choice == 2:
                inst = _prompt("Institution Name")
                acc_name = _prompt("Account Name", "Main Account")
                ccy = _prompt("Currency Code (e.g. SAR, MYR, PKR)").upper()
                acc_type = _prompt("Account Type (Bank / E-Wallet)", "Bank")
                if _prompt_yes_no(f"Approve creating {inst} - {acc_name} ({ccy})?"):
                    rec = registry.add_account(inst, acc_name, ccy, account_type=acc_type, approved=True)
                    print(f"Created {rec.account_id}: {rec.display_name} -> {rec.relative_folder}")
            elif choice == 3:
                ccy = _prompt("Currency Code (e.g. USD, GBP, AED)").upper()
                full = _prompt("Currency Full Name", ccy)
                if _prompt_yes_no(f"Approve adding Physical Cash ({ccy})?"):
                    rec = registry.add_physical_cash_currency(ccy, full, approved=True)
                    print(f"Created {rec.account_id}: {rec.display_name} -> {rec.relative_folder}")
            elif choice == 4:
                inst = _prompt("Existing Institution Name (e.g. Wise)")
                ccy = _prompt("New Currency Code (e.g. USD)").upper()
                if _prompt_yes_no(f"Approve adding {ccy} balance to {inst}?"):
                    rec = registry.add_currency_to_existing_institution(inst, ccy, approved=True)
                    print(f"Created {rec.account_id}: {rec.display_name} -> {rec.relative_folder}")
            elif choice == 5:
                acc = _select_account_interactive(registry, "Select Account to Close", include_closed=False)
                if acc and _prompt_yes_no(
                    f"Confirm balance reconciled & approve closing {acc.account_id} ({acc.display_name})?"
                ):
                    close_dt = _prompt("Closing Date (YYYY-MM-DD)", date.today().isoformat())
                    note = _prompt("Reconciliation note", "")
                    rec = registry.close_account(
                        acc.account_id, closing_date=close_dt, reconciled_balance_note=note, approved=True
                    )
                    print(f"Closed {rec.account_id}. Historical folder and records preserved.")
            elif choice == 6:
                acc = _select_account_interactive(registry, "Select Closed Account to Reactivate", include_closed=True)
                if acc and _prompt_yes_no(f"Confirm this is the genuinely same account & reactivate {acc.account_id}?"):
                    reason = _prompt("Reason for reactivation", "")
                    rec = registry.reactivate_account(acc.account_id, reason=reason, approved=True)
                    print(f"Reactivated {rec.account_id}: {rec.display_name}")
            elif choice == 7:
                acc = _select_account_interactive(registry, "Select Account to Rename", include_closed=True)
                if acc:
                    new_name = _prompt("New Account Name", acc.account_name)
                    new_disp = _prompt("New Display Name", acc.display_name)
                    if _prompt_yes_no(f"Approve renaming {acc.account_id} to '{new_disp}'?"):
                        rec = registry.rename_account(acc.account_id, new_name, new_disp, approved=True)
                        print(f"Renamed {rec.account_id} -> {rec.display_name}")
        except Exception as exc:
            print(f"ERROR: {exc}")


def _interactive_record_transaction(
    paths: ProjectPaths,
    registry: AccountRegistry,
    catalog: CategoryCatalog,
    source_files: Optional[List[Tuple[EvidenceItem, Path]]] = None,
    prefill_account: Optional[AccountRecord] = None,
    prefill_parsed: Optional[ParsedEvidenceInfo] = None,
    prefill_tx_id: Optional[str] = None,
) -> None:
    acc = prefill_account or _select_account_interactive(registry, "Select Account")
    if acc is None:
        return

    print("\nTransaction Direction / Category:")
    print("  [1] Outgoing (Purchase, Subscription, Shared Payment, Loan Lent, Gift, Deposit, Fee)")
    print("  [2] Incoming (Allowance, Gift, Reimbursement, Advance, Loan Received, Refund, Deposit Returned)")
    print("  [3] Internal Transfer / ATM Cash Withdrawal / Cash Deposit / Currency Conversion")
    print("  [4] Non-Monetary (Friend Paid on My Behalf, Physical Gift Received, Forfeited Deposit)")
    print("  [0] Cancel")
    dir_choice = _prompt_menu_choice(4)
    if dir_choice == 0:
        return

    start_new_cycle = False
    prev_cycle = registry.get_state("Current Active Income Cycle") or None

    if dir_choice == 2:
        print("\nClassify Incoming Payment:")
        for num, label, _ in INCOMING_CLASSIFICATION_MENU:
            print(f"  [{num}] {label}")
        inc_idx = _prompt_menu_choice(len(INCOMING_CLASSIFICATION_MENU), allow_zero=False)
        _, _, tx_type = INCOMING_CLASSIFICATION_MENU[inc_idx - 1]
        if tx_type == "income_regular_allowance":
            print("\nDoes this payment begin a new income cycle?\n  [1] Yes\n  [2] No")
            if _prompt_menu_choice(2, allow_zero=False) == 1:
                start_new_cycle = True
    elif dir_choice == 3:
        print("  [1] Internal Transfer\n  [2] Cash Withdrawal (ATM)\n  [3] Cash Deposit\n  [4] Currency Exchange")
        tr_map = {1: "internal_transfer", 2: "cash_withdrawal", 3: "cash_deposit", 4: "currency_exchange"}
        tx_type = tr_map[_prompt_menu_choice(4, allow_zero=False)]
    elif dir_choice == 4:
        print("  [1] Friend Paid on My Behalf\n  [2] Physical Gift Received\n  [3] Refundable Deposit Forfeited")
        nm_map = {1: "shared_payment_friend_paid", 2: "gift_physical_received", 3: "deposit_forfeited"}
        tx_type = nm_map[_prompt_menu_choice(3, allow_zero=False)]
    else:
        out_types = [
            ("Purchase", "purchase"),
            ("Shared Payment (I Paid First)", "shared_payment_i_paid"),
            ("Treating a Friend", "shared_payment_treat"),
            ("Individual Subscription", "subscription_individual"),
            ("Shared Subscription", "subscription_shared"),
            ("Loan Lent", "loan_lent"),
            ("Loan Repayment Paid", "loan_repayment_paid"),
            ("Refundable Deposit Paid", "deposit_paid"),
            ("Monetary/Physical Gift Given", "gift_monetary_given"),
            ("Financial Charge / Fee", "financial_charge"),
        ]
        for idx, (lbl, _) in enumerate(out_types, start=1):
            print(f"  [{idx}] {lbl}")
        tx_type = out_types[_prompt_menu_choice(len(out_types), allow_zero=False) - 1][1]

    default_date = prefill_parsed.local_date.isoformat() if (prefill_parsed and prefill_parsed.local_date) else date.today().isoformat()
    default_time = prefill_parsed.local_time.strftime("%H:%M:%S") if (prefill_parsed and prefill_parsed.local_time) else "12:00:00"
    local_dt = date.fromisoformat(_prompt("Local Transaction Date (YYYY-MM-DD)", default_date))
    local_tm = time.fromisoformat(_prompt("Local Transaction Time (HH:MM:SS)", default_time))

    # Advisory Journal Travel check
    hint = lookup_travel_location(paths.journal_travel_timeline, f"{local_dt.isoformat()}T{local_tm.strftime('%H:%M:%S')}+00:00")
    country_default = hint.country if (hint and hint.country and not hint.is_transit) else None
    country = _prompt("Physical Country at Transaction Time", country_default)
    title = _prompt("Transaction Title", TRANSACTION_TYPES[tx_type]["label"])
    summary_desc = _prompt("Transaction Summary Description", title)
    cycle_default = _prompt("Income Cycle Name", prev_cycle or f"Cycle starting {local_dt.isoformat()}")

    items: List[TransactionItem] = []
    print("\nEnter Items (each physical item gets its own 3-row record):")
    while True:
        desc = _prompt("Product / Item Description (brand & size if known)")
        cat, sub = _select_category_interactive(catalog)
        pre = quantize_money(_prompt("Pre-tax Item Price", "0.00"))
        tax_raw = _prompt("Tax Amount (leave blank if unknown, 0.00 if exempt)", "0.00")
        tax_amt = quantize_money(tax_raw) if tax_raw != "" else None
        qty = int(_prompt("Quantity of identical units", "1"))
        for _ in range(max(1, qty)):
            items.append(
                TransactionItem(
                    description=desc,
                    category=cat,
                    subcategory=sub,
                    pre_tax_price=pre,
                    tax_amount=tax_amt,
                    tax_mode="exempt" if tax_amt == ZERO else ("unknown" if tax_amt is None else "exclusive"),
                    final_price=quantize_money(pre + (tax_amt or ZERO)),
                )
            )
        if not _prompt_yes_no("Add another item?", default=False):
            break

    verified_total = quantize_money(sum((i.final_price for i in items), ZERO))
    wb_path = paths.account_workbook(acc.relative_folder, local_dt.year)
    latest_bal, _, _ = get_latest_account_balance(wb_path, cycle_default)
    bal_before = latest_bal if latest_bal is not None else quantize_money(_prompt("Opening / Balance Before Transaction", "0.00"))

    flow = TRANSACTION_TYPES[tx_type]["flow"]
    if flow == "transfer":
        flow = "outgoing"
    bal_after = (
        quantize_money(bal_before - verified_total)
        if flow == "outgoing"
        else (quantize_money(bal_before + verified_total) if flow == "incoming" else bal_before)
    )
    tx_id = prefill_tx_id or registry.reserve_transaction_number(acc.account_id, local_date_str=local_dt.isoformat(), local_time_str=local_tm.strftime("%H:%M:%S"))

    tx = TransactionRecord(
        transaction_id=tx_id,
        account_id=acc.account_id,
        account_display_name=acc.display_name,
        currency=acc.currency,
        transaction_type=tx_type,
        title=title,
        summary_description=summary_desc,
        primary_category=items[0].category,
        primary_subcategory=items[0].subcategory,
        local_date=local_dt,
        local_time=local_tm,
        country=country,
        income_cycle=cycle_default,
        items=items,
        verified_total=verified_total,
        balance_before=bal_before,
        balance_after=bal_after,
        merchant=prefill_parsed.merchant if prefill_parsed else None,
        receipt_number=prefill_parsed.receipt_number if prefill_parsed else None,
        bank_reference=prefill_parsed.bank_reference if prefill_parsed else None,
        flow_direction=flow,
        evidence=[e for e, _ in (source_files or [])],
    )
    assign_item_ids(tx.transaction_id, tx.items)

    # Stage 6 & 7 verification / correction loop
    while True:
        _display_stage6_items(tx)
        print("[1] Continue\n[2] Make Corrections\n[3] View Original Receipt\n[4] Save as Pending\n[0] Cancel")
        act = _prompt_menu_choice(4)
        if act == 0:
            print("Cancelled without committing.")
            return
        if act == 2:
            _interactive_corrections_stage7(tx, catalog)
            continue
        if act == 3:
            if source_files:
                _open_file_in_viewer(source_files[0][1])
            else:
                print("No source receipt file attached.")
            continue
        if act == 4:
            pending_file = paths.temporary_dir / f"pending_draft_{tx.transaction_id}.json"
            paths.temporary_dir.mkdir(parents=True, exist_ok=True)
            from accounting_core.json_records import serialize_transaction

            pending_file.write_text(json.dumps(serialize_transaction(tx), indent=2), encoding="utf-8")
            print(f"Saved pending draft to {pending_file}")
            return
        if act == 1:
            break

    # Stage 8 Accounting Preview
    preview = build_accounting_preview(
        paths, registry, catalog, tx, source_evidence_files=source_files, opening_balance_if_uninitialized=bal_before
    )
    print("\n" + "=" * 68)
    print("STAGE 8 — ACCOUNTING PREVIEW")
    print("=" * 68)
    print(json.dumps(preview, indent=2, ensure_ascii=False))

    if not preview["validation"]["ok"]:
        print("\nCannot commit while validation errors exist.")
        return

    if not _prompt_yes_no("\nApprove and commit this transaction?", default=False):
        print("Commit declined by owner.")
        return

    # Stage 9 Commit (retaining raw files until Stage 10 inspection)
    result = commit_transaction(
        paths=paths,
        registry=registry,
        catalog=catalog,
        tx=tx,
        source_evidence_files=source_files or [],
        commit_approved=True,
        raw_deletion_approved=False,
        opening_balance_if_uninitialized=bal_before,
        start_new_income_cycle=start_new_cycle,
        previous_income_cycle=prev_cycle,
        operator_mode="manual",
    )
    print("\nTransaction committed and synchronized successfully!")

    # Stage 10 Final Evidence Approval before deleting raw files
    if result.get("html_proof") and source_files:
        html_p = Path(result["html_proof"])
        print(f"\nOpening completed self-contained HTML proof for personal inspection: {html_p}")
        _open_file_in_viewer(html_p)
        if _prompt_yes_no("Delete ONLY the verified original raw files from Z-Raw now?", default=False):
            for _, raw_p in source_files:
                if raw_p.exists():
                    raw_p.unlink()
                    print(f"  Deleted raw file: {raw_p.name}")
        else:
            print("Raw files retained in Z-Raw as requested.")

    print(f"\nCompletion status: OK={result['ok']} | Tx {result['transaction_id']} | Workbook: {result['workbook']}")


def _interactive_process_raw(paths: ProjectPaths, registry: AccountRegistry, catalog: CategoryCatalog) -> None:
    print("\nStage 1 — Discovery: scanning Z-Raw folders...")
    raw_res = raw_module.process_raw_folders(root_dir=paths.root)
    print(
        f"Raw.py summary: renamed={len(raw_res['renamed'])}, "
        f"already_named={len(raw_res['already_named'])}, "
        f"bank_statements={len(raw_res['bank_statements_detected'])}, "
        f"pending={len(raw_res['pending_verification'])}, "
        f"duplicates={len(raw_res['duplicates_flagged'])}"
    )

    ocr = LocalOCREngine(paths)
    for acc in registry.list_accounts(include_closed=False):
        raw_dir = paths.account_raw_dir(acc.relative_folder)
        if not raw_dir.exists():
            continue
        files = sorted(p for p in raw_dir.iterdir() if p.is_file() and not p.name.startswith("."))
        if not files:
            continue

        print(f"\nAccount {acc.account_id} ({acc.display_name}) has {len(files)} file(s) in Z-Raw:")
        for idx, fp in enumerate(files, start=1):
            print(f"  [{idx}] {fp.name}")
        if not _prompt_yes_no(f"Run PaddleOCR-VL and classify files for {acc.display_name}?", default=True):
            continue

        grouped_ev: List[Tuple[EvidenceItem, Path]] = []
        rep_parsed: Optional[ParsedEvidenceInfo] = None
        detected_tx_id: Optional[str] = None

        for seq_i, fp in enumerate(files, start=1):
            print(f"\nStage 2 — Running PaddleOCR-VL on {fp.name}...")
            vl_res = ocr.run_paddleocr_vl(fp)
            parsed = parse_evidence_text(vl_res)
            print(f"OCR Engine: {vl_res.engine} (success={vl_res.success}, fallback={vl_res.fallback_used})")
            if vl_res.raw_text:
                print("--- OCR Preview ---")
                print(vl_res.raw_text[:800])
                print("-------------------")
            print("\nStage 3 — Classify Evidence:")
            for num, ev_key in enumerate(EVIDENCE_MENU_ORDER, start=1):
                print(f"  [{num}] {EVIDENCE_TYPES[ev_key]['display']}")
            print("  [9] View Original File")
            while True:
                c = _prompt_menu_choice(9, allow_zero=False)
                if c == 9:
                    _open_file_in_viewer(fp)
                    continue
                chosen_type = EVIDENCE_MENU_ORDER[c - 1]
                break

            if chosen_type == "Unrelated":
                print(f"Skipped unrelated file {fp.name}.")
                continue
            if chosen_type == "BankStatement":
                yr = parsed.local_date.year if parsed.local_date else date.today().year
                dest_dir = paths.account_statements_dir(acc.relative_folder, yr)
                dest_dir.mkdir(parents=True, exist_ok=True)
                dest_file = dest_dir / fp.name
                shutil.move(str(fp), str(dest_file))
                print(f"Moved multi-transaction Bank Statement to {dest_file}")
                continue

            pf = parse_evidence_filename(fp.name)
            if pf and not detected_tx_id:
                detected_tx_id = pf["tx_id"]
            if rep_parsed is None or chosen_type == "Receipt":
                rep_parsed = parsed

            ev_item = EvidenceItem(
                evidence_type=chosen_type,
                display_label=EVIDENCE_TYPES[chosen_type]["display"],
                original_filename=fp.name,
                standardized_filename=fp.name,
                source_path=str(fp),
                sequence=seq_i,
                ocr_engine=vl_res.engine,
                raw_ocr_text=vl_res.raw_text,
            )
            grouped_ev.append((ev_item, fp))

        if grouped_ev:
            _interactive_record_transaction(
                paths,
                registry,
                catalog,
                source_files=grouped_ev,
                prefill_account=acc,
                prefill_parsed=rep_parsed,
                prefill_tx_id=detected_tx_id,
            )


def run_interactive_menu(root_dir: Optional[str | Path] = None) -> int:
    paths = ProjectPaths.discover(root_dir)
    registry = AccountRegistry(paths)
    catalog = CategoryCatalog.load(paths.categories_md)

    while True:
        print(
            "\n"
            "====================================\n"
            "MONEY AND ACCOUNTING\n"
            "====================================\n"
            "[1] Process Raw Evidence\n"
            "[2] Resume Pending Transaction\n"
            "[3] Record Transaction Manually\n"
            "[4] Verify Existing Records\n"
            "[5] Synchronize Master Records\n"
            "[6] Account Management\n"
            "[0] Exit"
        )
        choice = _prompt_menu_choice(6)
        if choice == 0:
            print("Goodbye.")
            return 0
        try:
            if choice == 1:
                _interactive_process_raw(paths, registry, catalog)
            elif choice == 2:
                rec = inspect_and_recover_interruption(paths, registry, auto_rollback_incomplete=False)
                print(json.dumps(rec, indent=2, ensure_ascii=False))
                if rec["interrupted_found"] and _prompt_yes_no("Roll back incomplete interrupted checkpoints now?", default=False):
                    rec2 = inspect_and_recover_interruption(paths, registry, auto_rollback_incomplete=True)
                    print(json.dumps(rec2, indent=2, ensure_ascii=False))
            elif choice == 3:
                _interactive_record_transaction(paths, registry, catalog)
            elif choice == 4:
                tx_id = _prompt("Transaction ID to verify (leave blank to verify ALL)", "")
                if tx_id:
                    print(json.dumps(verify_transaction_integrity(paths, registry, tx_id), indent=2))
                else:
                    out = verify_all_records(paths, registry)
                    print(json.dumps(out, indent=2))
            elif choice == 5:
                years = discover_available_years(paths, registry)
                for y in years:
                    res = synchronize_master_workbook(paths, registry, y)
                    print(json.dumps(res, indent=2))
            elif choice == 6:
                _interactive_account_management(paths, registry)
        except Exception as exc:
            print(f"\nERROR: {exc}")


# =============================================================================
# Read-only Full Audit & Structured Automation CLI (AI-Compatible Mode)
# =============================================================================


def verify_all_records(paths: ProjectPaths, registry: AccountRegistry) -> Dict[str, Any]:
    """Read-only verification across all committed transactions and accounts."""
    seen_ids = set()
    results = []
    all_ok = True
    for acc in registry.list_accounts(include_closed=True):
        acc_dir = paths.account_folder(acc.relative_folder)
        if not acc_dir.exists():
            continue
        for y_dir in sorted(p for p in acc_dir.iterdir() if p.is_dir() and p.name.isdigit()):
            ev_dir = y_dir / "Transaction Evidence"
            for jp in list_account_transaction_jsons(ev_dir):
                tx = read_transaction_json(jp)
                if tx.transaction_id in seen_ids:
                    continue
                seen_ids.add(tx.transaction_id)
                res = verify_transaction_integrity(paths, registry, tx.transaction_id, check_master=True)
                results.append(res)
                if not res["ok"]:
                    all_ok = False
    return {
        "ok": all_ok,
        "transactions_verified": len(results),
        "results": results,
    }


def run_cli_command(args: argparse.Namespace) -> Dict[str, Any]:
    paths = ProjectPaths.discover(args.root)
    registry = AccountRegistry(paths)
    catalog = CategoryCatalog.load(paths.categories_md)
    cmd = args.command

    if cmd == "status":
        return {
            "ok": True,
            "os": detect_os_family(),
            "project_root": str(paths.root),
            "accounts": [a.to_dict() for a in registry.list_accounts(include_closed=True)],
            "open_obligations": [
                {
                    "tx_id": o["transaction_id"],
                    "account_id": o["account_id"],
                    "obligation": o["obligation"].to_dict(),
                }
                for o in find_all_obligations(paths, registry, only_open=True)
            ],
            "pending_checkpoints": list_pending_checkpoints(paths),
        }

    if cmd == "categories":
        return {
            "ok": True,
            "source": str(catalog.source_path),
            "categories": [
                {
                    "name": c.name,
                    "provisional": c.provisional,
                    "subcategories": [s.name for s in c.subcategories],
                }
                for c in catalog.list_categories()
            ],
        }

    if cmd == "raw-scan":
        return raw_module.process_raw_folders(root_dir=paths.root, dry_run=args.dry_run)

    if cmd == "preview":
        payload = json.loads(Path(args.payload).read_text(encoding="utf-8"))
        tx, ev_pairs, _, _, opts = build_transaction_from_payload(paths, registry, payload)
        return build_accounting_preview(
            paths,
            registry,
            catalog,
            tx,
            source_evidence_files=ev_pairs,
            opening_balance_if_uninitialized=opts["opening_balance"],
        )

    if cmd == "commit":
        payload = json.loads(Path(args.payload).read_text(encoding="utf-8"))
        tx, ev_pairs, cp_tx, settlements, opts = build_transaction_from_payload(paths, registry, payload)
        return commit_transaction(
            paths=paths,
            registry=registry,
            catalog=catalog,
            tx=tx,
            source_evidence_files=ev_pairs,
            commit_approved=bool(args.approve_commit),
            raw_deletion_approved=bool(args.approve_delete_raw),
            counterparty_tx=cp_tx,
            settlement_targets=settlements,
            opening_balance_if_uninitialized=opts["opening_balance"],
            counterparty_opening_balance=opts["counterparty_opening_balance"],
            start_new_income_cycle=opts["start_new_income_cycle"],
            previous_income_cycle=opts["previous_income_cycle"],
            operator_mode=args.operator_mode,
        )

    if cmd == "verify":
        if args.tx_id:
            return verify_transaction_integrity(paths, registry, args.tx_id, check_master=True)
        return verify_all_records(paths, registry)

    if cmd == "sync-master":
        years = [args.year] if args.year else discover_available_years(paths, registry)
        out = [
            synchronize_master_workbook(
                paths, registry, y, force_overwrite_manual_edit=bool(args.force_sync)
            )
            for y in years
        ]
        return {"ok": True, "synced_years": out}

    if cmd == "recover":
        return inspect_and_recover_interruption(
            paths, registry, auto_rollback_incomplete=bool(args.rollback)
        )

    if cmd == "accounts":
        action = args.account_action
        if action == "list":
            return {"ok": True, "accounts": [a.to_dict() for a in registry.list_accounts(include_closed=True)]}
        if action == "add-bank":
            rec = registry.add_account(
                institution=args.institution,
                account_name=args.account_name or "Main Account",
                currency=args.currency,
                account_type=args.account_type or "Bank",
                approved=bool(args.approve),
            )
            return {"ok": True, "account": rec.to_dict()}
        if action == "add-cash":
            rec = registry.add_physical_cash_currency(
                currency=args.currency,
                currency_full_name=args.account_name or args.currency,
                approved=bool(args.approve),
            )
            return {"ok": True, "account": rec.to_dict()}
        if action == "add-currency":
            rec = registry.add_currency_to_existing_institution(
                institution=args.institution,
                currency=args.currency,
                approved=bool(args.approve),
            )
            return {"ok": True, "account": rec.to_dict()}
        if action == "close":
            rec = registry.close_account(
                account_id=args.account_id,
                closing_date=args.closing_date,
                approved=bool(args.approve),
            )
            return {"ok": True, "account": rec.to_dict()}
        if action == "reactivate":
            rec = registry.reactivate_account(account_id=args.account_id, approved=bool(args.approve))
            return {"ok": True, "account": rec.to_dict()}
        if action == "rename":
            rec = registry.rename_account(
                account_id=args.account_id,
                new_account_name=args.account_name,
                new_display_name=args.display_name,
                approved=bool(args.approve),
            )
            return {"ok": True, "account": rec.to_dict()}
        raise ValueError(f"Unsupported account action: {action}")

    raise ValueError(f"Unknown command: {cmd}")


def build_arg_parser() -> argparse.ArgumentParser:
    p = argparse.ArgumentParser(
        description="Transaction.py — Money and Accounting interactive & AI-compatible manager."
    )
    p.add_argument("--root", default=None, help="Optional project root directory override.")
    p.add_argument(
        "--command",
        choices=["status", "categories", "raw-scan", "preview", "commit", "verify", "sync-master", "recover", "accounts"],
        default=None,
        help="Run a deterministic non-interactive command (omit for interactive numbered menu).",
    )
    p.add_argument("--payload", default=None, help="JSON payload file for preview/commit.")
    p.add_argument("--approve-commit", action="store_true", help="Explicit owner approval to commit transaction.")
    p.add_argument("--approve-delete-raw", action="store_true", help="Explicit owner approval to delete verified raw files.")
    p.add_argument("--operator-mode", default="ai_assisted", choices=["manual", "ai_assisted", "script"])
    p.add_argument("--tx-id", default=None, help="Specific Transaction ID for verify.")
    p.add_argument("--year", type=int, default=None, help="Specific year for sync-master.")
    p.add_argument("--force-sync", action="store_true", help="Override detected manual Master edit after review.")
    p.add_argument("--rollback", action="store_true", help="Execute rollback during recover.")
    p.add_argument("--dry-run", action="store_true", help="Dry-run mode for raw-scan.")
    p.add_argument(
        "--account-action",
        choices=["list", "add-bank", "add-cash", "add-currency", "close", "reactivate", "rename"],
        default="list",
    )
    p.add_argument("--account-id", default=None)
    p.add_argument("--institution", default=None)
    p.add_argument("--account-name", default=None)
    p.add_argument("--display-name", default=None)
    p.add_argument("--currency", default=None)
    p.add_argument("--account-type", default="Bank")
    p.add_argument("--closing-date", default=None)
    p.add_argument("--approve", action="store_true", help="Explicit owner approval for account management mutation.")
    p.add_argument("--json-output", action="store_true", help="Emit JSON output.")
    return p


def main(argv: Optional[List[str]] = None) -> int:
    parser = build_arg_parser()
    args = parser.parse_args(argv)
    if args.command is None:
        return run_interactive_menu(root_dir=args.root)
    try:
        res = run_cli_command(args)
        print(json.dumps(res, indent=2, ensure_ascii=False))
        return 0 if res.get("ok", True) else 1
    except Exception as exc:
        err_payload = {"ok": False, "error": str(exc), "error_type": type(exc).__name__}
        print(json.dumps(err_payload, indent=2, ensure_ascii=False))
        return 1


if __name__ == "__main__":
    raise SystemExit(main())
