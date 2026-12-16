#!/usr/bin/env python3
"""Transaction.py — Principal Executable #2: Complete Transaction & Account Manager.

Audit Round 1 upgrades (Sections 1–10):
- Transaction-specific batch evidence grouping (`grouping.py`) with interactive split/merge/reassign
  BEFORE reviewing each transaction independently (never dumps an entire Z-Raw into one transaction).
- Complete automatic OCR-to-item extraction via PaddleOCR-VL (`extract_group_proposal`) pre-populating
  merchant, date/time, expanded itemized products, discounts, taxes, independent receipt totals, and
  independently extracted bank deductions.
- Zero unsafe defaults: never substitutes today's date, noon, zero tax, zero opening balance,
  guessed country, guessed exchange rate, or guessed income cycle.
- Genuine 6-step owner approval separation (`approvals.py`): AI automation CLI cannot self-approve
  with Boolean flags; commits & raw deletions require persisted owner approvals cryptographically
  bound to exact reviewed payload & evidence SHA-256 digests.
- Single centralized 13-step raw evidence deletion (`evidence_cleanup.py`) + dedicated delayed
  evidence cleanup workflow (zero direct `unlink()` calls in `Transaction.py`).
- Verified, multi-year-aware, immutable Bank Statement workflow (`bank_statements.py`).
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
from typing import Any, Callable, Dict, List, Optional, Tuple


def _maybe_reexec_in_local_venv() -> None:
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
from accounting_core.approvals import (  # noqa: E402
    cleanup_proposal_and_approval,
    create_commit_proposal,
    load_proposal,
    mark_approval_consumed,
    record_owner_commit_approval,
    record_owner_deletion_approval,
    verify_commit_approval,
)
from accounting_core.bank_statements import (  # noqa: E402
    finalize_bank_statement,
    inspect_bank_statement,
    verify_finalized_bank_statements,
)
from accounting_core.categories import CategoryCatalog  # noqa: E402
from accounting_core.constants import (  # noqa: E402
    EVIDENCE_MENU_ORDER,
    EVIDENCE_TYPES,
    INCOMING_CLASSIFICATION_MENU,
    SUPPORTED_RAW_EXTENSIONS,
    TRANSACTION_TYPES,
)
from accounting_core.evidence_cleanup import (  # noqa: E402
    delete_approved_raw_evidence,
    discover_retained_raw_evidence,
)
from accounting_core.excel_engine import (  # noqa: E402
    get_latest_account_balance,
    parse_canonical_workbook,
)
from accounting_core.grouping import (  # noqa: E402
    BatchGroupingPlan,
    EvidenceGroup,
    RawEvidenceCandidate,
    build_grouping_plan,
    merge_evidence_groups,
    split_evidence_group,
)
from accounting_core.html_proof import sha256_file  # noqa: E402
from accounting_core.json_records import atomic_write_text, serialize_transaction  # noqa: E402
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
    parse_evidence_filename,
)
from accounting_core.ocr_engine import (  # noqa: E402
    LocalOCREngine,
    OCRRawResult,
    extract_group_proposal,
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
from accounting_core.travel import lookup_travel_location_verified  # noqa: E402
from accounting_core.workflow_engine import (  # noqa: E402
    build_accounting_preview,
    collect_existing_evidence_hashes,
    commit_transaction,
)


def _open_file_in_viewer(file_path: Path) -> bool:
    if os.environ.get("MONEY_ACCOUNTING_HEADLESS") == "1":
        return False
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


def _prompt(text: str, default: Optional[str] = None, required: bool = False) -> str:
    while True:
        suffix = f" [{default}]" if default is not None else ""
        raw = input(f"{text}{suffix}: ").strip()
        if raw:
            return raw
        if default is not None:
            return default
        if not required:
            return ""
        print("This value is required and cannot be guessed automatically.")


def _prompt_date_required(text: str, extracted_default: Optional[date] = None) -> date:
    """Require an explicit verified date (NEVER silently defaults to today!)."""
    default_str = extracted_default.isoformat() if extracted_default else None
    while True:
        val = _prompt(text, default=default_str, required=True)
        try:
            return date.fromisoformat(val)
        except ValueError:
            print("Invalid date format. Use YYYY-MM-DD (e.g. 2026-12-26).")


def _prompt_time_required(text: str, extracted_default: Optional[time] = None) -> time:
    """Require an explicit verified time (NEVER silently defaults to 12:00:00!)."""
    default_str = extracted_default.strftime("%H:%M:%S") if extracted_default else None
    while True:
        val = _prompt(text, default=default_str, required=True)
        try:
            return time.fromisoformat(val)
        except ValueError:
            print("Invalid time format. Use HH:MM:SS or HH:MM (24-hour local time).")


def _prompt_tax_status(
    item_desc: str, default_amount: Optional[Decimal] = None, default_mode: str = "unknown"
) -> Tuple[Optional[Decimal], str]:
    """Explicitly distinguish Confirmed Zero/Exempt vs Unknown vs Not Applicable vs Verified Amount."""
    print(f"\nTax status for '{item_desc}':")
    print("  [1] Verified tax amount")
    print("  [2] Confirmed 0.00 (Tax-Exempt)")
    print("  [3] Unknown (leave blank — never fabricate)")
    print("  [4] Not applicable (N/A)")
    choice = _prompt_menu_choice(4, allow_zero=False)
    if choice == 1:
        amt = quantize_money(
            _prompt(
                "Enter verified tax amount",
                default=str(default_amount) if default_amount is not None else None,
                required=True,
            )
        )
        return amt, ("inclusive" if default_mode == "inclusive" else "exclusive")
    if choice == 2:
        return ZERO, "exempt"
    if choice == 4:
        return ZERO, "not_applicable"
    return None, "unknown"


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
# Payload Builder (shared identically by interactive & automated workflows)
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
    """Deterministically construct a TransactionRecord with ZERO unsafe defaults (Audit #4 & #5)."""
    acc = registry.get_account(str(payload["account_id"]))
    if acc is None:
        raise ValueError(f"Unknown account_id: {payload['account_id']!r}")

    # Strict date & time validation (NEVER defaults to today or noon!)
    if not payload.get("local_date"):
        raise ValueError("Missing required 'local_date' (unknown dates are never defaulted to today).")
    if not payload.get("local_time"):
        raise ValueError("Missing required 'local_time' (unknown times are never defaulted to 00:00 or noon).")
    local_dt = date.fromisoformat(str(payload["local_date"]))
    local_tm = time.fromisoformat(str(payload["local_time"]))

    if not str(payload.get("country") or "").strip():
        raise ValueError("Missing required 'country' (physical location is never guessed).")

    tx_type = str(payload["transaction_type"])
    if tx_type not in TRANSACTION_TYPES:
        raise ValueError(f"Unknown transaction_type: {tx_type!r}")

    tx_id = str(payload.get("transaction_id") or "").strip()
    if not tx_id:
        tx_id = registry.peek_next_transaction_id()

    currency = str(payload.get("currency") or acc.currency).upper()
    flow = str(payload.get("flow_direction") or TRANSACTION_TYPES[tx_type]["flow"])
    if flow == "transfer":
        flow = "outgoing"

    # Strict income cycle requirement (NEVER defaults silently to "Cycle 1"!)
    income_cycle = str(
        payload.get("income_cycle") or registry.get_state("Current Active Income Cycle") or ""
    ).strip()
    if not income_cycle:
        raise ValueError(
            "Income cycle is unknown/uninitialized. Provide an explicit verified 'income_cycle'."
        )

    items_raw = payload.get("items") or []
    if not items_raw:
        raise ValueError("Transaction payload must contain at least one item.")

    items: List[TransactionItem] = []
    for raw_item in items_raw:
        qty = int(raw_item.get("quantity", 1))
        for _ in range(max(1, qty)):
            pre = raw_item.get("pre_tax_price")
            tax = raw_item.get("tax_amount")
            tax_rate = raw_item.get("tax_rate_percent")
            tax_mode = str(raw_item.get("tax_mode") or ("unknown" if tax is None and tax_rate is None else "exclusive"))
            disc = quantize_money(raw_item.get("discount_amount") or ZERO)
            svc = quantize_money(raw_item.get("service_charge_amount") or ZERO)

            if "final_price" in raw_item and raw_item["final_price"] is not None:
                final_p = quantize_money(raw_item["final_price"])
                if pre is None and tax is None and tax_mode == "inclusive" and tax_rate is not None:
                    pre_dec, tax_dec = compute_tax_inclusive_split(final_p, to_decimal(tax_rate))
                else:
                    pre_dec = quantize_money(pre) if pre is not None else final_p
                    if tax is not None:
                        tax_dec = quantize_money(tax)
                    elif tax_mode in ("exempt", "not_applicable"):
                        tax_dec = ZERO
                    else:
                        tax_dec = None  # Explicitly unknown — never silently 0.00!
            else:
                if pre is None:
                    raise ValueError(f"Item '{raw_item.get('description')}' is missing both pre_tax_price and final_price.")
                pre_dec = quantize_money(pre)
                if tax is not None:
                    tax_dec = quantize_money(tax)
                elif tax_rate is not None and tax_mode == "exclusive":
                    tax_dec, _ = compute_tax_exclusive(pre_dec, to_decimal(tax_rate))
                elif tax_mode in ("exempt", "not_applicable"):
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

    # Foreign-currency deterministic allocation to actual debited account currency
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

    # Independent receipt_final_total and bank_deduction (Audit #4 — NEVER blindly copied from item sum!)
    receipt_final_total = (
        quantize_money(payload["receipt_final_total"])
        if payload.get("receipt_final_total") is not None
        else None
    )
    bank_deduction = (
        quantize_money(payload["bank_deduction"])
        if payload.get("bank_deduction") is not None
        else None
    )
    if payload.get("verified_total") is not None:
        verified_total = quantize_money(payload["verified_total"])
    elif bank_deduction is not None:
        verified_total = bank_deduction
    elif receipt_final_total is not None and (
        not payload.get("purchase_currency")
        or str(payload["purchase_currency"]).upper() == currency
    ):
        verified_total = receipt_final_total
    else:
        verified_total = quantize_money(
            sum((i.final_price for i in items), ZERO)
            + quantize_money(payload.get("receipt_rounding_adjustment") or ZERO)
        )

    wb_path = paths.account_workbook(acc.relative_folder, local_dt.year)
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
                f"Account {acc.display_name} ({acc.account_id}) opening balance is uninitialized. "
                "Provide explicit 'balance_before' or 'opening_balance' (never defaulted to 0.00)."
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
        src_p = Path(str(ev_raw["path"]))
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
            source_path=paths.to_relative_posix(src_p),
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
        country=str(payload["country"]).strip(),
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
        receipt_final_total=receipt_final_total,
        receipt_discount_total=quantize_money(payload.get("receipt_discount_total") or ZERO),
        receipt_service_charge=quantize_money(payload.get("receipt_service_charge") or ZERO),
        receipt_rounding_adjustment=quantize_money(payload.get("receipt_rounding_adjustment") or ZERO),
        bank_deduction=bank_deduction,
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

    # Counterparty leg for transfers / cash / currency conversions (Audit #5: NEVER defaults opening balance to 0.00!)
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
                raise ValueError(
                    f"Counterparty account {cp_acc.display_name} ({cp_acc.account_id}) opening balance "
                    "is uninitialized. Provide explicit 'counterparty_opening_balance' (never defaulted to 0.00)."
                )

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
            tax_mode="not_applicable",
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
# Interactive CLI Flows (Sections 1, 3, 4, 5, 6, 7, 9, 13, 14, 30)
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
    print("\n" + "-" * 68)
    subtotal = ZERO
    tax_tot = ZERO
    has_unknown_tax = False
    final_tot = ZERO
    for idx, it in enumerate(tx.items, start=1):
        print(f"[{idx}] {it.description}")
        print(f"    Category:    {it.category}")
        print(f"    Subcategory: {it.subcategory}")
        if it.pre_tax_price is not None:
            print(f"    Item Price:  {quantize_money(it.pre_tax_price):.2f} {tx.currency}")
            subtotal += quantize_money(it.pre_tax_price)
        else:
            print("    Item Price:  Unknown")
        if it.tax_amount is not None:
            print(f"    Tax:         {quantize_money(it.tax_amount):.2f} {tx.currency} ({it.tax_mode})")
            tax_tot += quantize_money(it.tax_amount)
        else:
            has_unknown_tax = True
            print("    Tax:         Unknown")
        print(f"    Final Price: {quantize_money(it.final_price):.2f} {tx.currency}\n")
        final_tot += quantize_money(it.final_price)

    print(f"Calculated Subtotal : {subtotal:10.2f} {tx.currency}")
    print(f"Calculated Tax      : {tax_tot:10.2f} {tx.currency}" + (" (+ unknown item tax)" if has_unknown_tax else ""))
    print(f"Calculated Total    : {final_tot:10.2f} {tx.currency}")
    if tx.receipt_subtotal is not None:
        print(f"Receipt Subtotal    : {quantize_money(tx.receipt_subtotal):10.2f} {tx.purchase_currency or tx.currency}")
    if tx.receipt_tax_total is not None:
        print(f"Receipt Tax Total   : {quantize_money(tx.receipt_tax_total):10.2f} {tx.purchase_currency or tx.currency}")
    if tx.receipt_final_total is not None:
        print(f"Receipt Final Total : {quantize_money(tx.receipt_final_total):10.2f} {tx.purchase_currency or tx.currency}")
    if tx.bank_deduction is not None:
        print(f"Bank Deduction      : {quantize_money(tx.bank_deduction):10.2f} {tx.currency}")
    print(f"Verified Account Amt: {quantize_money(tx.verified_total):10.2f} {tx.currency}")
    print("-" * 68)


def _interactive_corrections_stage7(
    tx: TransactionRecord, catalog: CategoryCatalog
) -> None:
    print("\nCorrection Scope:")
    print("  [1] Correct Individual or Multiple Items (Batch supported, e.g. 2,3)")
    print("  [2] Correct Transaction-Level Fields (Merchant, Date, Time, Country, Receipt/Bank Totals)")
    print("  [0] Back")
    scope = _prompt_menu_choice(2)
    if scope == 0:
        return

    if scope == 2:
        tx.title = _prompt("Title", tx.title, required=True)
        tx.summary_description = _prompt("Summary Description", tx.summary_description, required=True)
        tx.merchant = _prompt("Merchant", tx.merchant or "") or None
        tx.local_date = _prompt_date_required("Local Date (YYYY-MM-DD)", tx.local_date)
        tx.local_time = _prompt_time_required("Local Time (HH:MM:SS)", tx.local_time)
        tx.country = _prompt("Physical Country", tx.country, required=True)
        rf = _prompt(
            "Independent Receipt Final Total (leave blank if N/A)",
            str(tx.receipt_final_total) if tx.receipt_final_total is not None else "",
        )
        tx.receipt_final_total = quantize_money(rf) if rf else None
        bd = _prompt(
            "Independent Bank Deduction (leave blank if N/A)",
            str(tx.bank_deduction) if tx.bank_deduction is not None else "",
        )
        tx.bank_deduction = quantize_money(bd) if bd else None
        tx.verified_total = quantize_money(_prompt("Verified Account Movement Total", str(tx.verified_total), required=True))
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
        "[6] Tax Amount / Status\n"
        "[7] Quantity\n"
        "[8] Remove Item\n"
        "[9] Add Item\n"
        "[0] Back"
    )
    field_choice = _prompt_menu_choice(9)
    if field_choice == 0:
        return
    if field_choice == 1:
        new_name = _prompt("New Product Name (include brand & size if known)", required=True)
        for i in indices:
            tx.items[i].description = new_name
    elif field_choice in (2, 3):
        cat, sub = _select_category_interactive(catalog)
        for i in indices:
            tx.items[i].category = cat
            tx.items[i].subcategory = sub
    elif field_choice == 4:
        new_p = quantize_money(_prompt("New Pre-Tax Item Price", required=True))
        for i in indices:
            tx.items[i].pre_tax_price = new_p
            tx.items[i].final_price = quantize_money(new_p + (tx.items[i].tax_amount or ZERO))
    elif field_choice == 5:
        rate = to_decimal(_prompt("Tax Rate % (e.g. 6 or 15)", required=True))
        for i in indices:
            base = tx.items[i].pre_tax_price or tx.items[i].final_price
            tax_amt, final_p = compute_tax_exclusive(base, rate)
            tx.items[i].tax_rate_percent = rate
            tx.items[i].tax_amount = tax_amt
            tx.items[i].tax_mode = "exclusive"
            tx.items[i].final_price = final_p
    elif field_choice == 6:
        new_t, new_mode = _prompt_tax_status(tx.items[indices[0]].description)
        for i in indices:
            tx.items[i].tax_amount = new_t
            tx.items[i].tax_mode = new_mode
            base = tx.items[i].pre_tax_price or ZERO
            tx.items[i].final_price = quantize_money(base + (new_t or ZERO))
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
        desc = _prompt("Product Description", required=True)
        cat, sub = _select_category_interactive(catalog)
        pre = quantize_money(_prompt("Pre-tax Item Price", required=True))
        tax_v, tax_m = _prompt_tax_status(desc)
        tx.items.append(
            TransactionItem(
                description=desc,
                category=cat,
                subcategory=sub,
                pre_tax_price=pre,
                tax_amount=tax_v,
                tax_mode=tax_m,
                final_price=quantize_money(pre + (tax_v or ZERO)),
            )
        )
    # NOTE (Audit #4): Never silently overwrite independent receipt_final_total or bank_deduction!
    assign_item_ids(tx.transaction_id, tx.items)


def _interactive_record_transaction(
    paths: ProjectPaths,
    registry: AccountRegistry,
    catalog: CategoryCatalog,
    source_files: Optional[List[Tuple[EvidenceItem, Path]]] = None,
    prefill_account: Optional[AccountRecord] = None,
    ocr_proposal: Optional[Dict[str, Any]] = None,
    prefill_tx_id: Optional[str] = None,
) -> Optional[Dict[str, Any]]:
    """Interactive transaction workflow supporting BOTH OCR-prefilled review (Audit #3)
    and manual entry, with independent receipt/bank totals (Audit #4), zero unsafe defaults
    (Audit #5), genuine persisted owner approval (Audit #7), and centralized deletion (Audit #6).
    """
    acc = prefill_account or _select_account_interactive(registry, "Select Account")
    if acc is None:
        return None

    if ocr_proposal:
        print("\n" + "=" * 68)
        print("AUTOMATIC OCR EXTRACTION SUMMARY (Advisory — Review & Verify)")
        print("=" * 68)
        print(f"Original evidence files : {[p.name for _, p in (source_files or [])]}")
        print(f"Extracted Merchant      : {ocr_proposal.get('merchant') or '(Unknown)'}")
        print(f"Extracted Date / Time   : {ocr_proposal.get('local_date') or '(Unknown)'} / {ocr_proposal.get('local_time') or '(Unknown)'}")
        print(f"Extracted Receipt Sub   : {ocr_proposal.get('receipt_subtotal') or '(Unknown)'}")
        print(f"Extracted Receipt Tax   : {ocr_proposal.get('receipt_tax_total') or '(Unknown)'}")
        print(f"Extracted Receipt Total : {ocr_proposal.get('receipt_final_total') or '(Unknown)'} ({ocr_proposal.get('receipt_currency') or acc.currency})")
        print(f"Extracted Bank Deduction: {ocr_proposal.get('bank_deduction') or '(Not extracted)'} ({ocr_proposal.get('bank_currency') or acc.currency})")
        print(f"Extracted Items Count   : {len(ocr_proposal.get('expanded_items') or [])}")
        for idx, it in enumerate(ocr_proposal.get("expanded_items") or [], start=1):
            print(f"  [{idx}] {it['description']} | Unit: {it['unit_price']} | Tax Mode: {it['tax_mode']}")
        if ocr_proposal.get("warnings"):
            print("OCR Warnings:")
            for w in ocr_proposal["warnings"]:
                print(f"  ! {w}")
        print("=" * 68)

    print("\nStage 4 — Transaction Classification:")
    print("  [1] Outgoing (Purchase, Subscription, Shared Payment, Loan Lent, Gift, Deposit, Fee)")
    print("  [2] Incoming (Allowance, Gift, Reimbursement, Advance, Loan Received, Refund, Deposit Returned)")
    print("  [3] Internal Transfer / ATM Cash Withdrawal / Cash Deposit / Currency Conversion")
    print("  [4] Non-Monetary (Friend Paid on My Behalf, Physical Gift Received, Forfeited Deposit)")
    print("  [0] Cancel")
    dir_choice = _prompt_menu_choice(4)
    if dir_choice == 0:
        return None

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

    # Audit #5: NO unsafe date.today() or 12:00:00 defaults! Only prefill if OCR extracted it!
    extracted_dt = ocr_proposal.get("local_date") if ocr_proposal else None
    extracted_tm = ocr_proposal.get("local_time") if ocr_proposal else None
    local_dt = _prompt_date_required("Local Transaction Date (YYYY-MM-DD)", extracted_dt)
    local_tm = _prompt_time_required("Local Transaction Time (HH:MM:SS)", extracted_tm)

    # Timezone-safe advisory Travel hint (never assumes local == UTC!)
    local_tz = ocr_proposal.get("local_timezone") if ocr_proposal else None
    utc_off = ocr_proposal.get("utc_offset") if ocr_proposal else None
    hint = lookup_travel_location_verified(
        paths.journal_travel_timeline,
        local_date_val=local_dt,
        local_time_val=local_tm,
        local_timezone=local_tz,
        utc_offset=utc_off,
    )
    if hint and hint.ambiguous:
        print(f"Advisory Travel Note: Multiple countries on {local_dt}: {hint.candidate_countries}")
        country_default = None
    elif hint and hint.country and not hint.is_transit:
        print(f"Advisory Travel Note: Timeline suggests '{hint.country}' ({hint.resolution_mode}).")
        country_default = hint.country
    else:
        country_default = None

    country = _prompt("Physical Country at Transaction Time", default=country_default, required=True)
    title_default = (
        f"{ocr_proposal['merchant']} Purchase"
        if (ocr_proposal and ocr_proposal.get("merchant") and tx_type == "purchase")
        else TRANSACTION_TYPES[tx_type]["label"]
    )
    title = _prompt("Transaction Title", default=title_default, required=True)
    summary_desc = _prompt("Transaction Summary Description", default=title, required=True)
    # Audit #5: NO silent "Cycle 1" fallback! Require explicit confirmation if no active cycle!
    cycle_title = _prompt("Income Cycle Name", default=prev_cycle, required=True)

    # Stage 5 — Auto-populate items from OCR when extracted (Audit #3), with manual fallback!
    items: List[TransactionItem] = []
    ocr_items = list(ocr_proposal.get("expanded_items") or []) if ocr_proposal else []

    if ocr_items:
        print(f"\nStage 5 — Classify {len(ocr_items)} OCR-extracted item(s):")
        rec_tax_total = ocr_proposal.get("receipt_tax_total")
        allocated_taxes: List[Optional[Decimal]] = [None] * len(ocr_items)
        if rec_tax_total is not None and quantize_money(rec_tax_total) > ZERO:
            weights = [quantize_money(x["unit_price"]) for x in ocr_items]
            allocated_taxes = list(allocate_proportional(quantize_money(rec_tax_total), weights))
        elif rec_tax_total is not None and quantize_money(rec_tax_total) == ZERO:
            allocated_taxes = [ZERO] * len(ocr_items)

        for idx, raw_it in enumerate(ocr_items):
            print(f"\nExtracted Item [{idx + 1}/{len(ocr_items)}]: {raw_it['description']} ({raw_it['unit_price']} {acc.currency})")
            cat, sub = _select_category_interactive(catalog)
            base_p = quantize_money(raw_it["unit_price"])
            tax_amt = allocated_taxes[idx]
            tax_mode = raw_it.get("tax_mode") or ("unknown" if tax_amt is None else "exclusive")
            if tax_mode == "inclusive" and tax_amt is not None:
                pre_p = quantize_money(base_p - tax_amt)
                final_p = base_p
            else:
                pre_p = base_p
                final_p = quantize_money(pre_p + (tax_amt or ZERO))
            items.append(
                TransactionItem(
                    description=raw_it["description"],
                    category=cat,
                    subcategory=sub,
                    pre_tax_price=pre_p,
                    tax_amount=tax_amt,
                    tax_rate_percent=raw_it.get("tax_rate_percent"),
                    tax_mode=tax_mode,
                    final_price=final_p,
                )
            )
    else:
        print("\nEnter Items manually (each physical item gets its own 3-row record):")
        while True:
            desc = _prompt("Product / Item Description (brand & size if known)", required=True)
            cat, sub = _select_category_interactive(catalog)
            pre = quantize_money(_prompt("Pre-tax Item Price", required=True))
            tax_amt, tax_mode = _prompt_tax_status(desc)
            qty = int(_prompt("Quantity of identical units", "1"))
            for _ in range(max(1, qty)):
                items.append(
                    TransactionItem(
                        description=desc,
                        category=cat,
                        subcategory=sub,
                        pre_tax_price=pre,
                        tax_amount=tax_amt,
                        tax_mode=tax_mode,
                        final_price=quantize_money(pre + (tax_amt or ZERO)),
                    )
                )
            if not _prompt_yes_no("Add another item?", default=False):
                break

    # Audit #4: Confirm INDEPENDENT receipt total and bank deduction (never blindly copy sum(items)!)
    rec_sub_def = str(ocr_proposal["receipt_subtotal"]) if (ocr_proposal and ocr_proposal.get("receipt_subtotal") is not None) else ""
    rec_tax_def = str(ocr_proposal["receipt_tax_total"]) if (ocr_proposal and ocr_proposal.get("receipt_tax_total") is not None) else ""
    rec_tot_def = str(ocr_proposal["receipt_final_total"]) if (ocr_proposal and ocr_proposal.get("receipt_final_total") is not None) else ""
    bank_def = str(ocr_proposal["bank_deduction"]) if (ocr_proposal and ocr_proposal.get("bank_deduction") is not None) else ""

    rec_sub_in = _prompt("Independent Receipt Subtotal (leave blank if N/A)", default=rec_sub_def)
    rec_tax_in = _prompt("Independent Receipt Tax Total (leave blank if N/A)", default=rec_tax_def)
    rec_tot_in = _prompt("Independent Receipt Final Total (leave blank if N/A)", default=rec_tot_def)
    bank_in = _prompt("Independent Bank Deduction (leave blank if N/A / Non-Monetary)", default=bank_def)

    rec_sub = quantize_money(rec_sub_in) if rec_sub_in else None
    rec_tax = quantize_money(rec_tax_in) if rec_tax_in else None
    rec_tot = quantize_money(rec_tot_in) if rec_tot_in else None
    bank_ded = quantize_money(bank_in) if bank_in else None

    verified_def = str(bank_ded) if bank_ded is not None else (str(rec_tot) if rec_tot is not None else None)
    verified_total = quantize_money(
        _prompt(f"Verified Account Movement ({acc.currency})", default=verified_def, required=True)
    )

    # Audit #5: NO silent 0.00 opening balance!
    wb_path = paths.account_workbook(acc.relative_folder, local_dt.year)
    latest_bal, _, _ = get_latest_account_balance(wb_path, cycle_title)
    if latest_bal is not None:
        bal_before = latest_bal
    else:
        bal_before = quantize_money(
            _prompt(f"Account {acc.display_name} is uninitialized — enter Verified Opening Balance ({acc.currency})", required=True)
        )

    flow = TRANSACTION_TYPES[tx_type]["flow"]
    if flow == "transfer":
        flow = "outgoing"
    bal_after = (
        quantize_money(bal_before - verified_total)
        if flow == "outgoing"
        else (quantize_money(bal_before + verified_total) if flow == "incoming" else bal_before)
    )
    tx_id = prefill_tx_id or registry.peek_next_transaction_id()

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
        income_cycle=cycle_title,
        items=items,
        verified_total=verified_total,
        balance_before=bal_before,
        balance_after=bal_after,
        local_timezone=local_tz,
        utc_offset=utc_off,
        bank_timestamp=ocr_proposal.get("bank_timestamp") if ocr_proposal else None,
        bank_timezone=ocr_proposal.get("bank_timezone") if ocr_proposal else None,
        merchant=ocr_proposal.get("merchant") if ocr_proposal else None,
        receipt_number=ocr_proposal.get("receipt_number") if ocr_proposal else None,
        bank_reference=ocr_proposal.get("bank_reference") if ocr_proposal else None,
        receipt_subtotal=rec_sub,
        receipt_tax_total=rec_tax,
        receipt_final_total=rec_tot,
        bank_deduction=bank_ded,
        flow_direction=flow,
        evidence=[e for e, _ in (source_files or [])],
        ocr_verification={
            "verified_by_owner": bool(ocr_proposal),
            "raw_ocr_outputs": ocr_proposal.get("raw_ocr_outputs", []) if ocr_proposal else [],
        },
    )
    assign_item_ids(tx.transaction_id, tx.items)

    # Stage 6 & 7 verification / correction loop
    while True:
        _display_stage6_items(tx)
        print("[1] Continue\n[2] Make Corrections\n[3] View Original Receipt\n[4] Save as Pending\n[0] Cancel")
        act = _prompt_menu_choice(4)
        if act == 0:
            print("Cancelled without committing.")
            return None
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
            atomic_write_text(pending_file, json.dumps(serialize_transaction(tx), indent=2) + "\n")
            print(f"Saved pending draft to {paths.to_relative_posix(pending_file)}")
            return None
        if act == 1:
            preview = build_accounting_preview(
                paths,
                registry,
                catalog,
                tx,
                source_evidence_files=source_files,
                opening_balance_if_uninitialized=bal_before,
            )
            print("\n" + "=" * 68)
            print("STAGE 8 — ACCOUNTING PREVIEW")
            print("=" * 68)
            print(json.dumps(preview, indent=2, ensure_ascii=False))
            if not preview["validation"]["ok"]:
                print("\nValidation FAILED! Correct the discrepancies before committing.")
                if _prompt_yes_no("Return to corrections?", default=True):
                    _interactive_corrections_stage7(tx, catalog)
                    continue
                return None
            break

    # Genuine persisted owner commit approval (Audit #7)
    proposal = create_commit_proposal(
        paths,
        payload={
            "account_id": tx.account_id,
            "transaction_id": tx.transaction_id,
            "transaction_type": tx.transaction_type,
            "title": tx.title,
            "local_date": tx.local_date.isoformat(),
            "local_time": tx.local_time.strftime("%H:%M:%S"),
            "country": tx.country,
            "income_cycle": tx.income_cycle,
            "verified_total": str(tx.verified_total),
            "items": [i.to_dict() for i in tx.items],
            "evidence_files": [
                {"path": paths.to_relative_posix(p), "evidence_type": ev.evidence_type}
                for ev, p in (source_files or [])
            ],
        },
        preview=preview,
        prepared_by="manual",
    )
    code = proposal["payload_sha256"][:8].upper()
    print(f"\nTo approve committing Tx {tx.transaction_id}, type exactly: APPROVE {code}")
    conf = input("> ").strip()
    try:
        appr = record_owner_commit_approval(
            paths,
            proposal["proposal_id"],
            owner_confirmation_text=conf,
            interactive_confirmed=True,
        )
    except PermissionError as exc:
        print(f"Commit NOT approved: {exc}")
        cleanup_proposal_and_approval(paths, proposal_id=proposal["proposal_id"])
        return None

    # Stage 9 Atomic Commit (ALWAYS retains raw files until Stage 10 HTML inspection!)
    result = commit_transaction(
        paths=paths,
        registry=registry,
        catalog=catalog,
        tx=tx,
        source_evidence_files=source_files or [],
        commit_approved=True,
        commit_approval_id=appr["approval_id"],
        opening_balance_if_uninitialized=bal_before,
        start_new_income_cycle=start_new_cycle,
        previous_income_cycle=prev_cycle,
        operator_mode="manual",
    )
    mark_approval_consumed(paths, appr["approval_id"])
    cleanup_proposal_and_approval(paths, proposal_id=proposal["proposal_id"], approval_id=appr["approval_id"])
    print(f"\nTransaction {result['transaction_id']} committed and synchronized cleanly!")

    # Stage 10 Final Evidence Inspection & Centralized 13-Step Raw Evidence Deletion (Audit #6)
    if result.get("html_proof") and source_files:
        html_abs = paths.resolve_relative(result["html_proof"])
        html_sha = str(result["html_proof_sha256"])
        print(f"\nOpening completed standalone HTML proof for personal inspection: {result['html_proof']}")
        _open_file_in_viewer(html_abs)
        del_code = html_sha[:8].upper()
        print(
            f"If the HTML proof is complete and you approve deleting the verified original raw file(s), "
            f"type exactly: DELETE {del_code} (or press Enter to retain raw files for later review):"
        )
        del_conf = input("> ").strip()
        if del_conf:
            raw_hashes = {
                paths.to_relative_posix(p): sha256_file(p)
                for _, p in source_files
                if p.exists()
            }
            try:
                del_appr = record_owner_deletion_approval(
                    paths,
                    transaction_id=result["transaction_id"],
                    account_id=tx.account_id,
                    html_proof_relative_path=result["html_proof"],
                    html_proof_sha256=html_sha,
                    raw_file_hashes=raw_hashes,
                    owner_confirmation_text=del_conf,
                    interactive_confirmed=True,
                )
                del_res = delete_approved_raw_evidence(
                    paths,
                    registry,
                    transaction_id=result["transaction_id"],
                    account_id=tx.account_id,
                    approval_id=del_appr["approval_id"],
                )
                cleanup_proposal_and_approval(paths, approval_id=del_appr["approval_id"])
                result["deleted_raw_files"] = del_res["deleted_raw_files"]
                print(f"Verified & deleted raw files: {del_res['deleted_raw_files']}")
            except Exception as exc:
                print(f"Raw files RETAINED in Z-Raw ({exc}).")
        else:
            print("Raw files retained in Z-Raw. You may clean them up later via [7] Review & Clean Up Retained Raw Evidence.")

    return result


def _interactive_process_raw(
    paths: ProjectPaths,
    registry: AccountRegistry,
    catalog: CategoryCatalog,
    ocr_engine: Optional[LocalOCREngine] = None,
) -> None:
    """Audit #1 & #3 & #9 corrected batch raw evidence workflow:
    Groups each account's Z-Raw into INDEPENDENT transaction groups, lets the owner edit
    groupings (merge/split/mark unrelated), routes bank statements properly, separates
    already-committed retained files, and processes EACH group as an independent transaction!
    """
    print("\nStage 1 — Discovery: running Raw.py lightweight triage...")
    raw_res = raw_module.process_raw_folders(
        root_dir=paths.root,
        mock_ppocr=(ocr_engine._mock_ppocr if ocr_engine else None),
    )
    print(
        f"Raw.py summary: renamed={len(raw_res['renamed'])}, "
        f"already_named={len(raw_res['already_named'])}, "
        f"already_committed_retained={len(raw_res['already_committed_retained'])}, "
        f"ambiguous={len(raw_res['ambiguous_groups'])}, "
        f"bank_statements={len(raw_res['bank_statements_detected'])}, "
        f"pending={len(raw_res['pending_verification'])}"
    )

    ocr = ocr_engine or LocalOCREngine(paths)
    committed_hashes = collect_existing_evidence_hashes(paths, registry)

    for acc in registry.list_accounts(include_closed=False):
        raw_dir = paths.account_raw_dir(acc.relative_folder)
        if not raw_dir.exists():
            continue
        files = sorted(p for p in raw_dir.iterdir() if p.is_file() and not p.name.startswith("."))
        if not files:
            continue

        print(f"\nAccount {acc.account_id} ({acc.display_name}) — scanning {len(files)} file(s) in Z-Raw...")
        candidates: List[RawEvidenceCandidate] = []
        for fp in files:
            if fp.suffix.lower() not in SUPPORTED_RAW_EXTENSIONS:
                continue
            f_sha = sha256_file(fp)
            if f_sha in committed_hashes:
                candidates.append(
                    RawEvidenceCandidate(
                        file_path=fp,
                        sha256=f_sha,
                        already_committed_ref=committed_hashes[f_sha],
                        status="already_committed",
                    )
                )
                continue
            vl_res = ocr.run_paddleocr_vl(fp)
            parsed = parse_evidence_text(vl_res)
            candidates.append(
                RawEvidenceCandidate(
                    file_path=fp,
                    sha256=f_sha,
                    ocr_result=vl_res,
                    parsed=parsed,
                    evidence_type=parsed.evidence_type,
                    status="ready",
                )
            )

        plan: BatchGroupingPlan = build_grouping_plan(candidates)

        if plan.already_committed_retained:
            print(
                f"  NOTE: {len(plan.already_committed_retained)} file(s) are ALREADY committed and retained "
                "in Z-Raw (excluded from new transactions; use [7] Delayed Evidence Cleanup to remove)."
            )
        if plan.bank_statements:
            print(f"  NOTE: {len(plan.bank_statements)} Bank Statement(s) detected (routed separately from transactions).")
            for bs_cand in plan.bank_statements:
                _interactive_process_single_bank_statement(paths, registry, acc, bs_cand.file_path, bs_cand.ocr_result)

        if not plan.groups:
            continue

        # Interactive Group Review & Editor before committing anything (Audit #1!)
        while True:
            print(f"\nProposed Independent Transaction Groups for {acc.display_name} ({len(plan.groups)} group(s)):")
            for gi, grp in enumerate(plan.groups, start=1):
                flag = " [NEEDS CONFIRMATION]" if grp.needs_confirmation else ""
                tx_lbl = f" (Reserved Tx {grp.reserved_tx_id})" if grp.reserved_tx_id else ""
                print(f"  Group [{gi}] {grp.group_id}{tx_lbl}{flag} — basis: {grp.grouping_basis}")
                for fi, c in enumerate(grp.candidates, start=1):
                    amt_s = f"{c.effective_amount} {c.effective_currency or ''}" if c.effective_amount else "?"
                    print(f"      ({fi}) {c.file_path.name} [{c.evidence_type}] Date={c.effective_date} Amt={amt_s}")
                for note in grp.ambiguity_notes:
                    print(f"      ! {note}")

            print("\nGrouping Actions:")
            print("  [1] Process each group independently one-by-one")
            print("  [2] Merge two groups (after confirming they are one transaction)")
            print("  [3] Split a group into two independent transactions")
            print("  [4] Remove an unrelated file from a group")
            print("  [0] Skip this account for now")
            g_act = _prompt_menu_choice(4)
            if g_act == 0:
                break
            if g_act == 2 and len(plan.groups) >= 2:
                a = int(_prompt("First group number", required=True)) - 1
                b = int(_prompt("Second group number to merge into first", required=True)) - 1
                merge_evidence_groups(plan, a, b)
                continue
            if g_act == 3:
                gi = int(_prompt("Group number to split", required=True)) - 1
                raw_fi = _prompt("File numbers inside group to move to new group (e.g. 2 or 2,3)", required=True)
                idxs = [int(x.strip()) - 1 for x in raw_fi.split(",") if x.strip().isdigit()]
                split_evidence_group(plan, gi, idxs)
                continue
            if g_act == 4:
                gi = int(_prompt("Group number", required=True)) - 1
                fi = int(_prompt("File number to mark unrelated", required=True)) - 1
                removed = plan.groups[gi].candidates.pop(fi)
                plan.unrelated_files.append(removed)
                if not plan.groups[gi].candidates:
                    plan.groups.pop(gi)
                continue
            if g_act == 1:
                # Process EACH transaction group completely independently!
                for gi, grp in enumerate(list(plan.groups), start=1):
                    print(f"\n>>> Processing Independent Group [{gi}/{len(plan.groups)}]: {grp.group_id}")
                    ev_pairs: List[Tuple[EvidenceItem, Path]] = []
                    ocr_bundle: List[Tuple[str, Any, OCRRawResult]] = []
                    for seq_i, cand in enumerate(grp.candidates, start=1):
                        ev_type = cand.evidence_type or "AdditionalProof"
                        if ev_type not in EVIDENCE_TYPES:
                            ev_type = "AdditionalProof"
                        ev_item = EvidenceItem(
                            evidence_type=ev_type,
                            display_label=EVIDENCE_TYPES[ev_type]["display"],
                            original_filename=cand.original_filename,
                            standardized_filename=cand.file_path.name,
                            source_path=paths.to_relative_posix(cand.file_path),
                            sequence=seq_i,
                            ocr_engine=cand.ocr_result.engine if cand.ocr_result else None,
                            raw_ocr_text=cand.ocr_result.raw_text if cand.ocr_result else None,
                        )
                        ev_pairs.append((ev_item, cand.file_path))
                        if cand.parsed and cand.ocr_result:
                            ocr_bundle.append((ev_type, cand.parsed, cand.ocr_result))

                    proposal_data = extract_group_proposal(ocr_bundle) if ocr_bundle else None
                    _interactive_record_transaction(
                        paths,
                        registry,
                        catalog,
                        source_files=ev_pairs,
                        prefill_account=acc,
                        ocr_proposal=proposal_data,
                        prefill_tx_id=grp.reserved_tx_id,
                    )
                break


def _interactive_process_single_bank_statement(
    paths: ProjectPaths,
    registry: AccountRegistry,
    acc: AccountRecord,
    stmt_path: Path,
    ocr_result: Optional[OCRRawResult] = None,
) -> None:
    insp = inspect_bank_statement(paths, registry, acc.account_id, stmt_path, ocr_result=ocr_result)
    print("\n--- Bank Statement Verification ---")
    print(json.dumps(insp.to_dict(), indent=2))
    if insp.is_duplicate or not insp.file_valid:
        print("Statement cannot be finalized automatically; leaving untouched in Z-Raw.")
        return

    if insp.period_start is None or insp.period_end is None:
        print("Statement period could not be extracted automatically.")
        p_start = _prompt_date_required("Verified Statement Period Start Date (YYYY-MM-DD)")
        p_end = _prompt_date_required("Verified Statement Period End Date (YYYY-MM-DD)")
        insp = inspect_bank_statement(
            paths, registry, acc.account_id, stmt_path, ocr_result=ocr_result,
            period_start_override=p_start, period_end_override=p_end,
        )

    chosen_year = insp.covered_years[0]
    if insp.spans_multiple_years:
        print(f"Statement spans multiple years: {insp.covered_years}. Select primary storage year:")
        chosen_year = int(_prompt("Primary Year", required=True))

    if _prompt_yes_no(f"Approve immutable filing into {acc.display_name}/{chosen_year}/Bank Statements/?", default=False):
        res = finalize_bank_statement(paths, registry, insp, primary_year=chosen_year, approved=True)
        print(f"Finalized bank statement: {res['statement']['relative_path']}")
    else:
        print("Bank statement retained in Z-Raw.")


def _interactive_delayed_evidence_cleanup(paths: ProjectPaths, registry: AccountRegistry) -> None:
    retained = discover_retained_raw_evidence(paths, registry)
    if not retained:
        print("\nNo already-committed retained raw evidence found in any Z-Raw folder.")
        return
    print(f"\nFound {len(retained)} already-committed raw file(s) retained in Z-Raw:")
    by_tx: Dict[Tuple[str, str], List[Dict[str, Any]]] = {}
    for item in retained:
        by_tx.setdefault((item["transaction_id"], item["account_id"]), []).append(item)

    keys = sorted(by_tx.keys())
    for idx, (tid, aid) in enumerate(keys, start=1):
        files = by_tx[(tid, aid)]
        print(f"  [{idx}] Tx {tid} ({files[0]['account_display']}): {[f['filename'] for f in files]}")
    print("  [0] Return")
    sel = _prompt_menu_choice(len(keys))
    if sel == 0:
        return

    tid, aid = keys[sel - 1]
    files = by_tx[(tid, aid)]
    html_rel = files[0]["html_proof_relative_path"]
    html_sha = files[0]["html_proof_sha256"]
    _open_file_in_viewer(paths.resolve_relative(html_rel))
    del_code = html_sha[:8].upper()
    print(f"\nInspect finalized HTML proof: {html_rel}")
    print(f"To approve deleting these verified raw file(s) WITHOUT recommitting Tx {tid}, type: DELETE {del_code}")
    conf = input("> ").strip()
    raw_hashes = {f["raw_relative_path"]: f["sha256"] for f in files}
    appr = record_owner_deletion_approval(
        paths,
        transaction_id=tid,
        account_id=aid,
        html_proof_relative_path=html_rel,
        html_proof_sha256=html_sha,
        raw_file_hashes=raw_hashes,
        owner_confirmation_text=conf,
        interactive_confirmed=True,
    )
    res = delete_approved_raw_evidence(
        paths, registry, transaction_id=tid, account_id=aid, approval_id=appr["approval_id"]
    )
    cleanup_proposal_and_approval(paths, approval_id=appr["approval_id"])
    print(f"Deleted verified raw evidence: {res['deleted_raw_files']}")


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
                inst = _prompt("Institution Name", required=True)
                acc_name = _prompt("Account Name", "Main Account")
                ccy = _prompt("Currency Code (e.g. SAR, MYR, PKR)", required=True).upper()
                acc_type = _prompt("Account Type (Bank / E-Wallet)", "Bank")
                if _prompt_yes_no(f"Approve creating {inst} - {acc_name} ({ccy})?"):
                    rec = registry.add_account(inst, acc_name, ccy, account_type=acc_type, approved=True)
                    print(f"Created {rec.account_id}: {rec.display_name} -> {rec.relative_folder}")
            elif choice == 3:
                ccy = _prompt("Currency Code (e.g. USD, GBP, AED)", required=True).upper()
                full = _prompt("Currency Full Name", ccy)
                if _prompt_yes_no(f"Approve adding Physical Cash ({ccy})?"):
                    rec = registry.add_physical_cash_currency(ccy, full, approved=True)
                    print(f"Created {rec.account_id}: {rec.display_name} -> {rec.relative_folder}")
            elif choice == 4:
                inst = _prompt("Existing Institution Name (e.g. Wise)", required=True)
                ccy = _prompt("New Currency Code (e.g. USD)", required=True).upper()
                if _prompt_yes_no(f"Approve adding {ccy} balance to {inst}?"):
                    rec = registry.add_currency_to_existing_institution(inst, ccy, approved=True)
                    print(f"Created {rec.account_id}: {rec.display_name} -> {rec.relative_folder}")
            elif choice == 5:
                acc = _select_account_interactive(registry, "Select Account to Close", include_closed=False)
                if acc and _prompt_yes_no(
                    f"Confirm balance reconciled & approve closing {acc.account_id} ({acc.display_name})?"
                ):
                    close_dt = _prompt_date_required("Verified Closing Date (YYYY-MM-DD)").isoformat()
                    note = _prompt("Reconciliation note", "")
                    rec = registry.close_account(
                        acc.account_id, closing_date=close_dt, reconciled_balance_note=note, approved=True
                    )
                    print(f"Closed {rec.account_id}. Historical folder and records preserved.")
            elif choice == 6:
                acc = _select_account_interactive(registry, "Select Closed Account to Reactivate", include_closed=True)
                if acc and _prompt_yes_no(f"Confirm same account & reactivate {acc.account_id}?"):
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


def run_interactive_menu(
    root_dir: Optional[str | Path] = None,
    ocr_engine: Optional[LocalOCREngine] = None,
) -> int:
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
            "[7] Review & Clean Up Retained Raw Evidence\n"
            "[8] Process Bank Statements\n"
            "[0] Exit"
        )
        choice = _prompt_menu_choice(8)
        if choice == 0:
            print("Goodbye.")
            return 0
        try:
            if choice == 1:
                _interactive_process_raw(paths, registry, catalog, ocr_engine=ocr_engine)
            elif choice == 2:
                rec = inspect_and_recover_interruption(paths, registry, auto_rollback_incomplete=False)
                print(json.dumps(rec, indent=2, ensure_ascii=False))
                if rec["interrupted_found"] and not rec.get("halt_required"):
                    if _prompt_yes_no("Roll back incomplete interrupted checkpoints now?", default=False):
                        rec2 = inspect_and_recover_interruption(paths, registry, auto_rollback_incomplete=True)
                        print(json.dumps(rec2, indent=2, ensure_ascii=False))
            elif choice == 3:
                _interactive_record_transaction(paths, registry, catalog)
            elif choice == 4:
                tx_id = _prompt("Transaction ID to verify (leave blank to verify ALL)", "")
                if tx_id:
                    print(json.dumps(verify_transaction_integrity(paths, registry, tx_id), indent=2))
                else:
                    print(json.dumps(verify_all_records(paths, registry), indent=2))
            elif choice == 5:
                years = discover_available_years(paths, registry)
                for y in years:
                    res = synchronize_master_workbook(paths, registry, y)
                    print(json.dumps(res, indent=2))
            elif choice == 6:
                _interactive_account_management(paths, registry)
            elif choice == 7:
                _interactive_delayed_evidence_cleanup(paths, registry)
            elif choice == 8:
                acc = _select_account_interactive(registry, "Select Account for Bank Statement")
                if acc:
                    raw_dir = paths.account_raw_dir(acc.relative_folder)
                    files = sorted(p for p in raw_dir.iterdir() if p.is_file() and not p.name.startswith(".")) if raw_dir.exists() else []
                    for i, fp in enumerate(files, start=1):
                        print(f"  [{i}] {fp.name}")
                    print("  [0] Cancel")
                    sel = _prompt_menu_choice(len(files))
                    if sel > 0:
                        ocr = ocr_engine or LocalOCREngine(paths)
                        ocr_res = ocr.run_ppocr(files[sel - 1])
                        _interactive_process_single_bank_statement(paths, registry, acc, files[sel - 1], ocr_res)
        except Exception as exc:
            print(f"\nERROR: {exc}")


# =============================================================================
# Excel-Canonical Full Audit & Genuine-Approval Automation CLI
# =============================================================================


def verify_all_records(paths: ProjectPaths, registry: AccountRegistry) -> Dict[str, Any]:
    """Read-only verification discovering transactions strictly from CANONICAL EXCEL workbooks."""
    seen_ids = set()
    results = []
    all_ok = True
    for acc in registry.list_accounts(include_closed=True):
        acc_dir = paths.account_folder(acc.relative_folder)
        if not acc_dir.exists():
            continue
        for y_dir in sorted(p for p in acc_dir.iterdir() if p.is_dir() and p.name.isdigit()):
            wb_path = y_dir / f"{y_dir.name}.xlsx"
            if not wb_path.exists():
                continue
            txs, _ = parse_canonical_workbook(wb_path, acc, project_root=paths.root)
            for tx in txs:
                if tx.transaction_id in seen_ids:
                    continue
                seen_ids.add(tx.transaction_id)
                res = verify_transaction_integrity(paths, registry, tx.transaction_id, check_master=True)
                results.append(res)
                if not res["ok"]:
                    all_ok = False

    stmt_res = verify_finalized_bank_statements(paths, registry)
    if not stmt_res["ok"]:
        all_ok = False

    return {
        "ok": all_ok,
        "transactions_verified": len(results),
        "results": results,
        "bank_statements_verification": stmt_res,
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
            "retained_committed_raw_evidence": discover_retained_raw_evidence(paths, registry),
        }

    if cmd == "categories":
        return {
            "ok": True,
            "source": paths.to_relative_posix(catalog.source_path),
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

    if cmd == "prepare":
        payload = json.loads(Path(args.payload).read_text(encoding="utf-8"))
        tx, ev_pairs, _, _, opts = build_transaction_from_payload(paths, registry, payload)
        preview = build_accounting_preview(
            paths,
            registry,
            catalog,
            tx,
            source_evidence_files=ev_pairs,
            opening_balance_if_uninitialized=opts["opening_balance"],
        )
        prop = create_commit_proposal(paths, payload, preview, prepared_by=args.operator_mode)
        return {
            "ok": True,
            "proposal_id": prop["proposal_id"],
            "payload_sha256": prop["payload_sha256"],
            "evidence_hashes": prop["evidence_hashes"],
            "next_step": f"Owner must interactively run: Transaction.py --command owner-approve-commit --proposal-id {prop['proposal_id']}",
            "preview": preview,
        }

    if cmd == "review-proposal":
        prop = load_proposal(paths, args.proposal_id)
        return {"ok": True, "proposal": prop}

    if cmd == "owner-approve-commit":
        prop = load_proposal(paths, args.proposal_id)
        code = prop["payload_sha256"][:8].upper()
        print(json.dumps(prop["preview"], indent=2, ensure_ascii=False))
        print(f"\nProposal ID: {prop['proposal_id']} | Payload Digest: {prop['payload_sha256']}")
        print(f"Type exactly 'APPROVE {code}' to authorize committing this transaction:")
        conf = input("> ").strip()
        appr = record_owner_commit_approval(
            paths, prop["proposal_id"], owner_confirmation_text=conf, interactive_confirmed=True
        )
        return {"ok": True, "approval": appr}

    if cmd == "commit":
        # Audit #7: NO AI Boolean self-approval flag! Requires persisted verified approval bound to exact payload & hashes!
        if not args.approval_id:
            raise PermissionError(
                "Missing required '--approval-id'. Automated callers cannot self-approve commits. "
                "First run '--command prepare --payload ...', then have the owner run "
                "'--command owner-approve-commit --proposal-id ...'."
            )
        if args.proposal_id:
            prop = load_proposal(paths, args.proposal_id)
            payload = prop["payload"]
        elif args.payload:
            payload = json.loads(Path(args.payload).read_text(encoding="utf-8"))
        else:
            raise ValueError("Provide '--proposal-id' or '--payload' together with '--approval-id'.")

        verify_commit_approval(paths, args.approval_id, payload)
        tx, ev_pairs, cp_tx, settlements, opts = build_transaction_from_payload(paths, registry, payload)
        res = commit_transaction(
            paths=paths,
            registry=registry,
            catalog=catalog,
            tx=tx,
            source_evidence_files=ev_pairs,
            commit_approved=True,
            commit_approval_id=args.approval_id,
            deletion_approval_id=None,  # Deletion is ALWAYS a separate post-HTML-inspection step!
            counterparty_tx=cp_tx,
            settlement_targets=settlements,
            opening_balance_if_uninitialized=opts["opening_balance"],
            counterparty_opening_balance=opts["counterparty_opening_balance"],
            start_new_income_cycle=opts["start_new_income_cycle"],
            previous_income_cycle=opts["previous_income_cycle"],
            operator_mode=args.operator_mode,
        )
        mark_approval_consumed(paths, args.approval_id)
        cleanup_proposal_and_approval(paths, proposal_id=args.proposal_id, approval_id=args.approval_id)
        return res

    if cmd == "retained-evidence":
        return {"ok": True, "retained": discover_retained_raw_evidence(paths, registry)}

    if cmd == "owner-approve-delete":
        retained = [
            r
            for r in discover_retained_raw_evidence(paths, registry)
            if r["transaction_id"] == args.tx_id and r["account_id"] == args.account_id
        ]
        if not retained:
            raise FileNotFoundError(
                f"No retained verified raw evidence found for Tx {args.tx_id} ({args.account_id})."
            )
        html_rel = retained[0]["html_proof_relative_path"]
        html_sha = retained[0]["html_proof_sha256"]
        _open_file_in_viewer(paths.resolve_relative(html_rel))
        del_code = html_sha[:8].upper()
        print(f"HTML Proof: {html_rel} (SHA-256: {html_sha})")
        print(f"Raw files to delete: {[r['raw_relative_path'] for r in retained]}")
        print(f"Type exactly 'DELETE {del_code}' to approve deletion:")
        conf = input("> ").strip()
        appr = record_owner_deletion_approval(
            paths,
            transaction_id=args.tx_id,
            account_id=args.account_id,
            html_proof_relative_path=html_rel,
            html_proof_sha256=html_sha,
            raw_file_hashes={r["raw_relative_path"]: r["sha256"] for r in retained},
            owner_confirmation_text=conf,
            interactive_confirmed=True,
        )
        return {"ok": True, "approval": appr}

    if cmd == "cleanup-evidence":
        if not args.approval_id:
            raise PermissionError(
                "Missing required '--approval-id'. Obtain owner deletion approval interactively via "
                "'--command owner-approve-delete' first."
            )
        res = delete_approved_raw_evidence(
            paths,
            registry,
            transaction_id=args.tx_id,
            account_id=args.account_id,
            approval_id=args.approval_id,
        )
        cleanup_proposal_and_approval(paths, approval_id=args.approval_id)
        return res

    if cmd == "inspect-statement":
        src = Path(args.statement_file)
        if not src.is_absolute():
            src = paths.resolve_relative(src)
        insp = inspect_bank_statement(
            paths,
            registry,
            args.account_id,
            src,
            period_start_override=date.fromisoformat(args.period_start) if args.period_start else None,
            period_end_override=date.fromisoformat(args.period_end) if args.period_end else None,
        )
        return {"ok": True, "inspection": insp.to_dict()}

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
        choices=[
            "status",
            "categories",
            "raw-scan",
            "preview",
            "prepare",
            "review-proposal",
            "owner-approve-commit",
            "commit",
            "retained-evidence",
            "owner-approve-delete",
            "cleanup-evidence",
            "inspect-statement",
            "verify",
            "sync-master",
            "recover",
            "accounts",
        ],
        default=None,
    )
    p.add_argument("--payload", default=None, help="JSON payload file for preview/prepare/commit.")
    p.add_argument("--proposal-id", default=None, help="Persisted proposal ID from prepare.")
    p.add_argument("--approval-id", default=None, help="Persisted owner approval ID.")
    p.add_argument("--operator-mode", default="ai_assisted", choices=["manual", "ai_assisted", "script"])
    p.add_argument("--tx-id", default=None)
    p.add_argument("--year", type=int, default=None)
    p.add_argument("--force-sync", action="store_true")
    p.add_argument("--rollback", action="store_true")
    p.add_argument("--dry-run", action="store_true")
    p.add_argument("--statement-file", default=None)
    p.add_argument("--period-start", default=None)
    p.add_argument("--period-end", default=None)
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
    p.add_argument("--approve", action="store_true", help="Explicit approval for account management.")
    p.add_argument("--json-output", action="store_true")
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
