"""Comprehensive verification for multi-user ledger initialization, authoritative per-ledger
start date cutoff, cross-midnight local-time handling, legacy ledger preservation, and
explicit reconciled cutoff migration.

Covers:
1. Zero owner-specific defaults in production code and blank templates.
2. Missing and invalid ledger setup (file preservation, write blocking, clear diagnostics).
3. Two completely independent ledgers with different start dates, accounts, currencies, and
   time zones executing interleaved in the SAME Python process with zero shared state.
4. Day before cutoff, cutoff day itself, and cross-midnight local-time cases (both local<cutoff
   while UTC>=cutoff and local>=cutoff while UTC<cutoff, plus unconverted foreign-timezone bank
   screenshot conflict).
5. Full end-to-end agreement across Raw intake, ID reservation, transaction posting, Excel
   readback, validation, Master sync, recovery/verification, and all intelligence reports.
6. Legacy ledger preservation (valid legacy 5-key registry, missing/conflicting legacy settings,
   and explicit reconciled start-date migration without silent reclassification or renumbering).
"""

from __future__ import annotations

import json
import os
import shutil
import sys
from datetime import date, time
from decimal import Decimal
from pathlib import Path
from typing import Any, Dict, Tuple

import openpyxl
import pytest
from PIL import Image, ImageDraw

TESTS_DIR = Path(__file__).resolve().parent
SCRIPTS_DIR = TESTS_DIR.parent
LIVE_ROOT = SCRIPTS_DIR.parent
for p in (str(SCRIPTS_DIR), str(TESTS_DIR)):
    if p not in sys.path:
        sys.path.insert(0, p)

os.environ["MONEY_ACCOUNTING_HEADLESS"] = "1"

import Raw as raw_module  # noqa: E402
import Transaction as tx_module  # noqa: E402
from accounting_core import constants as core_constants  # noqa: E402
from accounting_core import registry as core_registry  # noqa: E402
from accounting_core.approvals import record_owner_commit_approval  # noqa: E402
from accounting_core.categories import CategoryCatalog  # noqa: E402
from accounting_core.excel_engine import (  # noqa: E402
    create_blank_account_workbook,
    create_blank_master_workbook,
    parse_canonical_workbook,
)
from accounting_core.html_proof import sha256_file  # noqa: E402
from accounting_core.intelligence import (  # noqa: E402
    export_intelligence_html_report,
    generate_full_intelligence_report,
    load_intelligence_dataset,
)
from accounting_core.ocr_engine import OCRRawResult  # noqa: E402
from accounting_core.paths import ProjectPaths  # noqa: E402
from accounting_core.recovery import (  # noqa: E402
    inspect_and_recover_interruption,
    verify_all_canonical_records,
    verify_transaction_integrity,
)
from accounting_core.registry import (  # noqa: E402
    AccountRegistry,
    LedgerCompatibilityError,
    LedgerSetupError,
    create_account_registry_workbook,
    initialize_ledger,
)
from accounting_core.sync_master import (  # noqa: E402
    discover_available_years,
    synchronize_master_workbook,
)
from accounting_core.workflow_engine import (  # noqa: E402
    build_accounting_preview,
    commit_transaction,
)


def _make_receipt_img(path: Path, label: str = "RECEIPT") -> Path:
    path.parent.mkdir(parents=True, exist_ok=True)
    im = Image.new("RGB", (480, 140), color="white")
    draw = ImageDraw.Draw(im)
    draw.text((20, 40), label, fill="black")
    im.save(path)
    return path


def _scaffold_empty_workspace(root: Path) -> ProjectPaths:
    root.mkdir(parents=True, exist_ok=True)
    shutil.copy2(LIVE_ROOT / "Money and Accounting - Categories and Subcategories.md", root)
    shutil.copy2(LIVE_ROOT / "Money and Accounting - Rules.md", root)
    (root / "Scripts" / "Z-Temporary").mkdir(parents=True, exist_ok=True)
    return ProjectPaths.discover(root)


def _init_custom_ledger(
    root: Path,
    *,
    start_date: str,
    timezone_name: str,
) -> Tuple[ProjectPaths, AccountRegistry, CategoryCatalog]:
    paths = _scaffold_empty_workspace(root)
    init_res = initialize_ledger(
        paths,
        canonical_start_date=start_date,
        default_timezone=timezone_name,
    )
    assert init_res["ok"] is True
    assert init_res["account_count"] == 0
    assert init_res["canonical_start_date"] == start_date
    assert init_res["ledger_timezone"] == timezone_name
    reg = AccountRegistry(paths)
    cat = CategoryCatalog.load(paths.categories_md)
    return paths, reg, cat


def _commit_via_full_workflow(
    paths: ProjectPaths,
    reg: AccountRegistry,
    cat: CategoryCatalog,
    payload: Dict[str, Any],
) -> Dict[str, Any]:
    prop = tx_module.prepare_commit_proposal_from_payload(
        paths, reg, cat, payload, operator_mode="script"
    )
    code8 = prop["payload_sha256"][:8].upper()
    appr = record_owner_commit_approval(
        paths,
        prop["proposal_id"],
        owner_confirmation_text=f"APPROVE {code8}",
        interactive_confirmed=True,
    )
    tx, ev_pairs, cp_tx, settlements, opts = tx_module.build_transaction_from_payload(
        paths, reg, prop["payload"]
    )
    return commit_transaction(
        paths=paths,
        registry=reg,
        catalog=cat,
        tx=tx,
        source_evidence_files=ev_pairs,
        commit_approval_id=appr["approval_id"],
        counterparty_tx=cp_tx,
        settlement_targets=settlements,
        opening_balance_if_uninitialized=opts["opening_balance"],
        counterparty_opening_balance=opts["counterparty_opening_balance"],
        start_new_income_cycle=opts["start_new_income_cycle"],
        previous_income_cycle=opts["previous_income_cycle"],
        operator_mode="script",
    )


# =============================================================================
# 1. Zero Owner-Specific Defaults in Production Code & Blank Templates
# =============================================================================


def test_production_modules_and_blank_templates_have_no_owner_defaults(tmp_path: Path) -> None:
    # Removed owner-specific global symbols must not exist in production code
    assert not hasattr(core_constants, "CANONICAL_START_DATE")
    assert not hasattr(core_registry, "INITIAL_ACCOUNTS")
    assert not hasattr(raw_module, "_INSTITUTION_DEFAULT_TZ")

    # Blank workbook creators must require explicit year & currency (no 2026 / MYR fallback)
    with pytest.raises(TypeError):
        create_blank_account_workbook(tmp_path / "missing.xlsx")  # type: ignore[call-arg]
    with pytest.raises(TypeError):
        create_blank_master_workbook(tmp_path / "missing_m.xlsx")  # type: ignore[call-arg]

    # Blank templates in Scripts/Templates/ must contain zero personal accounts, dates, or currencies
    tpl_reg = LIVE_ROOT / "Scripts" / "Templates" / "Account Registry.xlsx"
    wb_r = openpyxl.load_workbook(tpl_reg)
    try:
        assert wb_r["Accounts"].max_row == 2, "Blank registry template must have 0 personal accounts"
        state = {
            str(wb_r["System State"].cell(r, 1).value or "").strip(): (
                str(wb_r["System State"].cell(r, 2).value or "").strip()
            )
            for r in range(3, wb_r["System State"].max_row + 1)
        }
        assert state["Canonical Accounting Start Date"] == ""
        assert state["Ledger Default Timezone"] == ""
        assert state["Last Assigned Canonical Transaction Number"] == "0"
    finally:
        wb_r.close()

    tpl_tx = LIVE_ROOT / "Scripts" / "Templates" / "Transaction.xlsx"
    wb_t = openpyxl.load_workbook(tpl_tx)
    try:
        ws_t = wb_t.active
        assert ws_t["B1"].value == "[YYYY] TRANSACTIONS"
        assert ws_t["B4"].value == "Cycle Opening Balance — [Account Name] ([CURRENCY])"
        assert ws_t["H4"].value is None
    finally:
        wb_t.close()

    tpl_json = json.loads((LIVE_ROOT / "Scripts" / "Templates" / "Transaction.json").read_text(encoding="utf-8"))
    assert tpl_json["account_id"] == "[Account ID]"
    assert tpl_json["account_display_name"] == "[Account Display Name]"
    assert tpl_json["currency"] == "[CURRENCY]"
    assert tpl_json["timestamps"]["local_date"] == "[YYYY-MM-DD]"
    assert tpl_json["location"]["country"] == "[Physical Country]"


# =============================================================================
# 2. Missing and Invalid Setup — Preserves Files & Blocks Writes
# =============================================================================


def test_missing_and_invalid_ledger_setup_blocks_writes_and_preserves_files(tmp_path: Path) -> None:
    # A. Missing registry: CLI init-ledger requires --start-date; status & verify fail cleanly
    empty_paths = _scaffold_empty_workspace(tmp_path / "missing_ledger")
    empty_reg = AccountRegistry(empty_paths)

    assert empty_reg.check_ledger_compatibility()["ok"] is False
    assert verify_all_canonical_records(empty_paths, empty_reg)["ok"] is False
    with pytest.raises(LedgerSetupError):
        empty_reg.assert_ledger_compatible(operation="write")

    # Missing/invalid start date or timezone rejected before creating any file
    for bad_date in ("", "   ", "[YYYY-MM-DD]", "21/12/2026", "2027-02-30", "2027-01-01T00:00:00", None):
        with pytest.raises((ValueError, LedgerSetupError)):
            initialize_ledger(empty_paths, canonical_start_date=bad_date)  # type: ignore[arg-type]
        assert not empty_paths.account_registry.exists()

    with pytest.raises(ValueError):
        initialize_ledger(empty_paths, canonical_start_date="2027-01-01", default_timezone="Invalid/Zone")
    assert not empty_paths.account_registry.exists()

    # Creating live registry workbook directly without canonical_start_date also fails
    with pytest.raises(LedgerSetupError):
        create_account_registry_workbook(empty_paths.account_registry)
    assert not empty_paths.account_registry.exists()

    # B. Uninitialized blank template copied as live registry (blank start date) blocks writes & preserves file
    blank_paths = _scaffold_empty_workspace(tmp_path / "blank_start_ledger")
    create_account_registry_workbook(blank_paths.account_registry, allow_uninitialized_template=True)
    orig_sha = sha256_file(blank_paths.account_registry)
    blank_reg = AccountRegistry(blank_paths)

    compat = blank_reg.check_ledger_compatibility()
    assert compat["ok"] is False
    assert any("blank/uninitialized" in e for e in compat["errors"])

    with pytest.raises(LedgerCompatibilityError):
        blank_reg.add_account("TestBank", "Checking", "USD", approved=True)
    with pytest.raises(LedgerCompatibilityError):
        raw_module.process_raw_folders(root_dir=blank_paths.root)
    with pytest.raises(LedgerCompatibilityError):
        synchronize_master_workbook(blank_paths, blank_reg, 2027)
    with pytest.raises(LedgerCompatibilityError):
        load_intelligence_dataset(blank_paths, blank_reg)
    assert sha256_file(blank_paths.account_registry) == orig_sha, "Invalid registry must be preserved untouched"

    # C. Duplicate conflicting Canonical Accounting Start Date rows in System State -> blocks writes & preserves file
    dup_paths = _scaffold_empty_workspace(tmp_path / "dup_start_ledger")
    initialize_ledger(dup_paths, canonical_start_date="2027-01-01", default_timezone="UTC")
    wb = openpyxl.load_workbook(dup_paths.account_registry)
    ws_s = wb["System State"]
    nr = ws_s.max_row + 1
    ws_s.cell(nr, 1, "Canonical Accounting Start Date")
    ws_s.cell(nr, 2, "2027-02-01")
    wb.save(dup_paths.account_registry)
    wb.close()
    dup_sha = sha256_file(dup_paths.account_registry)
    dup_reg = AccountRegistry(dup_paths)

    dup_compat = dup_reg.check_ledger_compatibility()
    assert dup_compat["ok"] is False
    assert any("Conflicting duplicate" in e for e in dup_compat["errors"])
    assert verify_all_canonical_records(dup_paths, dup_reg)["ok"] is False
    with pytest.raises(LedgerCompatibilityError):
        dup_reg.add_account("TestBank", "Checking", "USD", approved=True)
    assert sha256_file(dup_paths.account_registry) == dup_sha

    # D. Refusal to overwrite an existing ledger via initialize_ledger
    with pytest.raises(FileExistsError):
        initialize_ledger(dup_paths, canonical_start_date="2028-01-01")
    assert sha256_file(dup_paths.account_registry) == dup_sha


# =============================================================================
# 3. Two Independent Ledgers in the Same Process — Cutoff & Cross-Midnight
# =============================================================================


def test_two_independent_ledgers_same_process_cutoff_and_cross_midnight(tmp_path: Path) -> None:
    """Run Ledger A (America/New_York, USD/CAD, start 2025-06-15) and Ledger B (Asia/Tokyo,
    JPY/EUR, start 2027-03-01) interleaved in the SAME Python process.

    Verifies agreement across:
    - Raw intake (Raw.py)
    - ID reservation (AccountRegistry)
    - Transaction preview & posting (Transaction.py / workflow_engine.py)
    - Excel readback (parse_canonical_workbook)
    - Master sync (synchronize_master_workbook)
    - Recovery & integrity verification (verify_all_canonical_records / inspect_and_recover_interruption)
    - Financial intelligence & HTML reporting (load_intelligence_dataset / generate_full_intelligence_report)
    """
    # --- Initialize Ledger A (CLI init-ledger) & Ledger B (API initialize_ledger) ---
    root_a = tmp_path / "ledger_alpha_us"
    paths_a = _scaffold_empty_workspace(root_a)
    rc_init = tx_module.main(
        ["--root", str(root_a), "--command", "init-ledger", "--start-date", "2025-06-15", "--timezone", "America/New_York"]
    )
    assert rc_init == 0
    reg_a = AccountRegistry(paths_a)
    cat_a = CategoryCatalog.load(paths_a.categories_md)

    paths_b, reg_b, cat_b = _init_custom_ledger(
        tmp_path / "ledger_beta_jp", start_date="2027-03-01", timezone_name="Asia/Tokyo"
    )

    # Fresh ledgers start completely empty
    assert reg_a.list_accounts(include_closed=True) == []
    assert reg_b.list_accounts(include_closed=True) == []
    assert discover_available_years(paths_a, reg_a) == [2025]
    assert discover_available_years(paths_b, reg_b) == [2027]

    # Owner adds distinct accounts & currencies (notice year derived automatically from ledger start date!)
    acc_a_usd = reg_a.add_account("NorthBank", "Checking", "USD", approved=True)
    acc_a_cad = reg_a.add_physical_cash_currency("CAD", "Canadian Dollar", approved=True)
    acc_b_jpy = reg_b.add_account("Sakura Bank", "Main Account", "JPY", approved=True)
    acc_b_eur = reg_b.add_currency_to_existing_institution("EuroWallet", "EUR", approved=True)

    assert acc_a_usd.account_id == "A001" and paths_a.account_workbook(acc_a_usd.relative_folder, 2025).exists()
    assert acc_a_cad.account_id == "A002" and paths_a.account_workbook(acc_a_cad.relative_folder, 2025).exists()
    assert acc_b_jpy.account_id == "A001" and paths_b.account_workbook(acc_b_jpy.relative_folder, 2027).exists()
    assert acc_b_eur.account_id == "A002" and paths_b.account_workbook(acc_b_eur.relative_folder, 2027).exists()

    # Confirm both ledgers maintain independent start dates & timezones in the same process
    assert reg_a.get_canonical_start_date() == date(2025, 6, 15)
    assert reg_a.get_ledger_timezone() == "America/New_York"
    assert reg_b.get_canonical_start_date() == date(2027, 3, 1)
    assert reg_b.get_ledger_timezone() == "Asia/Tokyo"

    # -------------------------------------------------------------------------
    # A. Raw.py Intake + ID Reservation:
    #    - Day before cutoff (cutoff - 1) -> pending, 0 IDs consumed
    #    - Cross-midnight local < cutoff while UTC >= cutoff (Ledger A: 2025-06-14 23:30 -04:00 = 2025-06-15 03:30Z) -> pending, 0 IDs consumed
    #    - Foreign UTC bank screenshot on Ledger A (2025-06-15 01:30 UTC != -04:00) -> pending conflict, 0 IDs consumed
    #    - Cutoff day itself (Ledger A: 2025-06-15 09:00 -04:00) -> canonical ID 01
    #    - Cross-midnight local == cutoff while UTC < cutoff (Ledger B: 2027-03-01 00:30 +09:00 = 2027-02-28 15:30Z) -> canonical ID 01
    #    - Ledger B day before cutoff (2027-02-28 23:45 +09:00) -> pending, 0 IDs consumed
    # -------------------------------------------------------------------------
    raw_a = paths_a.account_raw_dir(acc_a_usd.relative_folder)
    img_a_day_before = _make_receipt_img(raw_a / "a_day_before.jpg", "A DAY BEFORE")
    img_a_cross_mid_hist = _make_receipt_img(raw_a / "a_cross_mid_hist.jpg", "A CROSS MIDNIGHT HIST")
    img_a_utc_bank_conflict = _make_receipt_img(raw_a / "a_utc_bank.png", "A UTC BANK")
    img_a_cutoff_day = _make_receipt_img(raw_a / "a_cutoff_day.jpg", "A CUTOFF DAY")

    ocr_map_a = {
        "a_day_before.jpg": "Corner Deli\nReceipt No: A-PRE-1\nDate: 2025-06-14 14:00:00 -04:00\nGrand Total: USD 12.00",
        "a_cross_mid_hist.jpg": "Late Diner\nReceipt No: A-PRE-2\nDate: 2025-06-14 23:30:00 -04:00\nGrand Total: USD 18.00",
        "a_utc_bank.png": "Bank Transfer Successful\nRef: REF-UTC-01\nDate: 2025-06-15 01:30:00 UTC\nAmount: USD 40.00",
        "a_cutoff_day.jpg": "Morning Bakery\nReceipt No: A-CAN-1\nDate: 2025-06-15 09:00:00 -04:00\nGrand Total: USD 25.00",
    }
    res_raw_a = raw_module.process_raw_folders(
        root_dir=paths_a.root,
        mock_ppocr=lambda p: OCRRawResult("PP-OCR", p, True, ocr_map_a[p.name], ocr_map_a[p.name].splitlines()),
    )
    assert res_raw_a["ok"] is True
    assert res_raw_a["canonical_start_date"] == "2025-06-15"
    assert len(res_raw_a["renamed"]) == 1
    assert res_raw_a["renamed"][0]["transaction_id"] == "01"
    assert res_raw_a["renamed"][0]["new_filename"].startswith("01_2025-06-15_090000_Transaction01_")
    # Pre-cutoff, cross-midnight pre-cutoff, and foreign-UTC bank screenshot all stayed untouched!
    assert img_a_day_before.exists()
    assert img_a_cross_mid_hist.exists()
    assert img_a_utc_bank_conflict.exists()
    assert not img_a_cutoff_day.exists()
    pending_a_by_file = {item["filename"]: item["reason"] for item in res_raw_a["pending_verification"]}
    assert "precedes canonical start 2025-06-15" in pending_a_by_file["a_day_before.jpg"]
    assert "precedes canonical start 2025-06-15" in pending_a_by_file["a_cross_mid_hist.jpg"]
    assert "Foreign bank timestamp detected" in pending_a_by_file["a_utc_bank.png"]
    assert reg_a.get_state("Last Assigned Canonical Transaction Number") == "1"

    raw_b = paths_b.account_raw_dir(acc_b_jpy.relative_folder)
    img_b_day_before = _make_receipt_img(raw_b / "b_day_before.jpg", "B DAY BEFORE")
    img_b_cross_mid_canon = _make_receipt_img(raw_b / "b_cross_mid_canon.jpg", "B CROSS MIDNIGHT CANON")

    ocr_map_b = {
        "b_day_before.jpg": "Tokyo Mart\nReceipt No: B-PRE-1\nDate: 2027-02-28 23:45:00 +09:00\nGrand Total: JPY 800.00",
        # 2027-03-01 00:30:00 +09:00 == 2027-02-28 15:30:00Z UTC (UTC < cutoff, local == cutoff -> CANONICAL!)
        "b_cross_mid_canon.jpg": "Midnight Ramen\nReceipt No: B-CAN-1\nDate: 2027-03-01 00:30:00 +09:00\nGrand Total: JPY 1200.00",
    }
    res_raw_b = raw_module.process_raw_folders(
        root_dir=paths_b.root,
        mock_ppocr=lambda p: OCRRawResult("PP-OCR", p, True, ocr_map_b[p.name], ocr_map_b[p.name].splitlines()),
    )
    assert res_raw_b["ok"] is True
    assert res_raw_b["canonical_start_date"] == "2027-03-01"
    assert len(res_raw_b["renamed"]) == 1
    assert res_raw_b["renamed"][0]["transaction_id"] == "01"
    assert res_raw_b["renamed"][0]["new_filename"].startswith("01_2027-03-01_003000_Transaction01_")
    assert img_b_day_before.exists()
    assert not img_b_cross_mid_canon.exists()
    assert reg_b.get_state("Last Assigned Canonical Transaction Number") == "1"

    # Direct ID reservation must also reject pre-cutoff dates on each ledger independently!
    with pytest.raises(ValueError, match="precedes Canonical Accounting Start Date 2025-06-15"):
        reg_a.reserve_transaction_number(acc_a_usd.account_id, local_date_str="2025-06-14")
    with pytest.raises(ValueError, match="precedes Canonical Accounting Start Date 2027-03-01"):
        reg_b.reserve_transaction_number(acc_b_jpy.account_id, local_date_str="2026-08-10")
    assert reg_a.get_state("Last Assigned Canonical Transaction Number") == "1"
    assert reg_b.get_state("Last Assigned Canonical Transaction Number") == "1"

    # -------------------------------------------------------------------------
    # B. Posting & Validation (interleaved across Ledger A and Ledger B):
    #    - Pre-cutoff without explicit non-numeric ID is rejected (consumes 0 IDs)
    #    - Pre-cutoff with canonical numeric ID is rejected by preview
    #    - Pre-cutoff with explicit non-numeric ID ("H01") commits cleanly without consuming IDs
    #    - Same calendar date 2026-08-10 is CANONICAL in Ledger A (ID 02) and HISTORICAL in Ledger B ("H01")!
    # -------------------------------------------------------------------------
    # Ledger A: pre-cutoff without explicit ID -> rejected, counter unchanged
    with pytest.raises(ValueError, match="must not consume a canonical numeric ID"):
        tx_module.build_transaction_from_payload(
            paths_a,
            reg_a,
            {
                "account_id": acc_a_usd.account_id,
                "transaction_type": "purchase",
                "title": "Auto-ID Pre-Cutoff Blocked",
                "local_date": "2025-06-14",
                "local_time": "23:30:00",
                "local_timezone": "America/New_York",
                "utc_offset": "-04:00",
                "country": "United States",
                "income_cycle": "Pre-Start Historical",
                "opening_balance": "1000.00",
                "items": [{"description": "Snack", "category": "Dining", "subcategory": "Restaurants", "pre_tax_price": "18.00", "tax_amount": "0.00", "tax_mode": "exempt"}],
            },
        )
    # Ledger A: pre-cutoff cross-midnight with explicit numeric ID "02" -> preview rejects
    bad_num_tx, _, _, _, bad_opts = tx_module.build_transaction_from_payload(
        paths_a,
        reg_a,
        {
            "transaction_id": "02",
            "account_id": acc_a_usd.account_id,
            "transaction_type": "purchase",
            "title": "Numeric Pre-Cutoff Blocked",
            "local_date": "2025-06-14",
            "local_time": "23:30:00",
            "local_timezone": "America/New_York",
            "utc_offset": "-04:00",
            "country": "United States",
            "income_cycle": "Pre-Start Historical",
            "opening_balance": "1000.00",
            "items": [{"description": "Dinner", "category": "Dining", "subcategory": "Restaurants", "pre_tax_price": "18.00", "tax_amount": "0.00", "tax_mode": "exempt"}],
        },
    )
    bad_prev = build_accounting_preview(
        paths_a, reg_a, cat_a, bad_num_tx, opening_balance_if_uninitialized=bad_opts["opening_balance"]
    )
    assert bad_prev["validation"]["ok"] is False
    assert any("must NOT consume canonical transaction number" in e for e in bad_prev["validation"]["errors"])

    # Ledger A: commit historical cross-midnight tx (2025-06-14 23:30 -04:00 == 2025-06-15 03:30Z UTC) with H01
    _commit_via_full_workflow(
        paths_a,
        reg_a,
        cat_a,
        {
            "transaction_id": "H01",
            "account_id": acc_a_usd.account_id,
            "transaction_type": "purchase",
            "title": "Cross-Midnight Historical Diner",
            "local_date": "2025-06-14",
            "local_time": "23:30:00",
            "local_timezone": "America/New_York",
            "utc_offset": "-04:00",
            "country": "United States",
            "income_cycle": "Pre-Start Historical",
            "opening_balance": "1000.00",
            "items": [{"description": "Late Dinner", "category": "Dining", "subcategory": "Restaurants", "pre_tax_price": "18.00", "tax_amount": "0.00", "tax_mode": "exempt"}],
        },
    )
    assert reg_a.get_state("Last Assigned Canonical Transaction Number") == "1"  # Unchanged!

    # Ledger A: commit cutoff-day tx (2025-06-15 09:00 -04:00) using reserved ID "01" from Raw.py
    renamed_a_path = raw_a / res_raw_a["renamed"][0]["new_filename"]
    _commit_via_full_workflow(
        paths_a,
        reg_a,
        cat_a,
        {
            "transaction_id": "01",
            "account_id": acc_a_usd.account_id,
            "transaction_type": "purchase",
            "title": "Cutoff Day Bakery",
            "local_date": "2025-06-15",
            "local_time": "09:00:00",
            "local_timezone": "America/New_York",
            "utc_offset": "-04:00",
            "country": "United States",
            "income_cycle": "Jun-Jul 2025",
            "opening_balance": "982.00",
            "receipt_final_total": "25.00",
            "bank_deduction": "25.00",
            "items": [{"description": "Bread", "category": "Basic Needs", "subcategory": "Groceries", "pre_tax_price": "25.00", "tax_amount": "0.00", "tax_mode": "exempt"}],
            "evidence_files": [{"path": str(renamed_a_path), "evidence_type": "Receipt"}],
        },
    )

    # Ledger B: commit day-before historical tx (2027-02-28 23:45 +09:00) with "H01"
    _commit_via_full_workflow(
        paths_b,
        reg_b,
        cat_b,
        {
            "transaction_id": "H01",
            "account_id": acc_b_jpy.account_id,
            "transaction_type": "purchase",
            "title": "Pre-Cutoff Tokyo Mart",
            "local_date": "2027-02-28",
            "local_time": "23:45:00",
            "local_timezone": "Asia/Tokyo",
            "utc_offset": "+09:00",
            "country": "Japan",
            "income_cycle": "Pre-Start Historical",
            "opening_balance": "50000.00",
            "items": [{"description": "Bento", "category": "Basic Needs", "subcategory": "Groceries", "pre_tax_price": "800.00", "tax_amount": "0.00", "tax_mode": "exempt"}],
        },
    )
    assert reg_b.get_state("Last Assigned Canonical Transaction Number") == "1"  # Unchanged!

    # Ledger B: commit cross-midnight cutoff-day tx (2027-03-01 00:30 +09:00 == 2027-02-28 15:30Z UTC) using reserved ID "01"
    renamed_b_path = raw_b / res_raw_b["renamed"][0]["new_filename"]
    _commit_via_full_workflow(
        paths_b,
        reg_b,
        cat_b,
        {
            "transaction_id": "01",
            "account_id": acc_b_jpy.account_id,
            "transaction_type": "purchase",
            "title": "Cross-Midnight Canonical Ramen",
            "local_date": "2027-03-01",
            "local_time": "00:30:00",
            "local_timezone": "Asia/Tokyo",
            "utc_offset": "+09:00",
            "country": "Japan",
            "income_cycle": "Mar 2027",
            "opening_balance": "49200.00",
            "receipt_final_total": "1200.00",
            "bank_deduction": "1200.00",
            "items": [{"description": "Ramen Bowl", "category": "Dining", "subcategory": "Restaurants", "pre_tax_price": "1200.00", "tax_amount": "0.00", "tax_mode": "exempt"}],
            "evidence_files": [{"path": str(renamed_b_path), "evidence_type": "Receipt"}],
        },
    )

    # Interleaved same calendar date (2026-08-10): CANONICAL in Ledger A (auto ID "02"), HISTORICAL in Ledger B ("H02")
    res_a_2026 = _commit_via_full_workflow(
        paths_a,
        reg_a,
        cat_a,
        {
            "account_id": acc_a_cad.account_id,
            "transaction_type": "purchase",
            "title": "Montreal Cafe",
            "local_date": "2026-08-10",
            "local_time": "11:00:00",
            "local_timezone": "America/New_York",
            "utc_offset": "-04:00",
            "country": "Canada",
            "income_cycle": "Aug 2026",
            "opening_balance": "200.00",
            "items": [{"description": "Latte", "category": "Dining", "subcategory": "Cafés", "pre_tax_price": "6.50", "tax_amount": "0.00", "tax_mode": "exempt"}],
        },
    )
    assert res_a_2026["transaction_id"] == "02"
    assert reg_a.get_state("Last Assigned Canonical Transaction Number") == "2"

    res_b_2026_hist = _commit_via_full_workflow(
        paths_b,
        reg_b,
        cat_b,
        {
            "transaction_id": "H02",
            "account_id": acc_b_eur.account_id,
            "transaction_type": "purchase",
            "title": "Historical Euro Train",
            "local_date": "2026-08-10",
            "local_time": "15:00:00",
            "local_timezone": "Europe/Berlin",
            "utc_offset": "+02:00",
            "country": "Germany",
            "income_cycle": "Historical 2026",
            "opening_balance": "300.00",
            "items": [{"description": "Train Ticket", "category": "Transportation", "subcategory": "Train", "pre_tax_price": "45.00", "tax_amount": "0.00", "tax_mode": "exempt"}],
        },
    )
    assert res_b_2026_hist["transaction_id"] == "H02"
    assert reg_b.get_state("Last Assigned Canonical Transaction Number") == "1"

    # -------------------------------------------------------------------------
    # C. Excel Readback, Master Sync, Recovery & Verification Agreement
    # -------------------------------------------------------------------------
    txs_a_2025, _ = parse_canonical_workbook(
        paths_a.account_workbook(acc_a_usd.relative_folder, 2025),
        acc_a_usd,
        project_root=paths_a.root,
        canonical_start_date=reg_a.get_canonical_start_date(),
    )
    by_id_a = {t.transaction_id: t for t in txs_a_2025}
    assert by_id_a["H01"].is_canonical is False
    assert by_id_a["01"].is_canonical is True

    txs_b_2027, _ = parse_canonical_workbook(
        paths_b.account_workbook(acc_b_jpy.relative_folder, 2027),
        acc_b_jpy,
        project_root=paths_b.root,
        canonical_start_date=reg_b.get_canonical_start_date(),
    )
    by_id_b = {t.transaction_id: t for t in txs_b_2027}
    assert by_id_b["H01"].is_canonical is False
    assert by_id_b["01"].is_canonical is True

    # Explicit Master sync across discovered years (no hardcoded 2026)
    assert discover_available_years(paths_a, reg_a) == [2025, 2026]
    assert discover_available_years(paths_b, reg_b) == [2026, 2027]
    for yr in (2025, 2026):
        assert synchronize_master_workbook(paths_a, reg_a, yr)["ok"] is True
    for yr in (2026, 2027):
        assert synchronize_master_workbook(paths_b, reg_b, yr)["ok"] is True

    # Full read-only integrity verification & recovery checks pass on both ledgers
    ver_a = verify_all_canonical_records(paths_a, reg_a)
    ver_b = verify_all_canonical_records(paths_b, reg_b)
    assert ver_a["ok"] is True, ver_a
    assert ver_b["ok"] is True, ver_b
    assert ver_a["ledger_compatibility"]["canonical_start_date"] == "2025-06-15"
    assert ver_b["ledger_compatibility"]["canonical_start_date"] == "2027-03-01"
    assert inspect_and_recover_interruption(paths_a, reg_a)["ok"] is True
    assert inspect_and_recover_interruption(paths_b, reg_b)["ok"] is True

    # -------------------------------------------------------------------------
    # D. Financial Intelligence & HTML Reports Agreement
    # -------------------------------------------------------------------------
    ds_a = load_intelligence_dataset(paths_a, reg_a, as_of_date=date(2026, 8, 15))
    ds_b = load_intelligence_dataset(paths_b, reg_b, as_of_date=date(2027, 3, 15))

    assert ds_a.canonical_start_date == date(2025, 6, 15)
    assert [e.tx.transaction_id for e in ds_a.historical_entries] == ["H01"]
    assert [e.tx.transaction_id for e in ds_a.canonical_entries] == ["01", "02"]

    assert ds_b.canonical_start_date == date(2027, 3, 1)
    assert sorted(e.tx.transaction_id for e in ds_b.historical_entries) == ["H01", "H02"]
    assert [e.tx.transaction_id for e in ds_b.canonical_entries] == ["01"]

    rep_a = generate_full_intelligence_report(ds_a)
    rep_b = generate_full_intelligence_report(ds_b)

    assert rep_a["canonical_start_date"] == "2025-06-15"
    assert rep_a["canonical_transactions_analyzed"] == 2
    assert rep_a["historical_transactions_excluded"] == 1
    assert rep_a["features"]["1_spending_analysis"]["currencies"]["USD"]["totals"]["personal_net_spend"] == "25.00"
    assert rep_a["features"]["1_spending_analysis"]["currencies"]["CAD"]["totals"]["personal_net_spend"] == "6.50"
    assert rep_a["features"]["7_travel_expenditure_analysis"]["canonical_start_date"] == "2025-06-15"

    assert rep_b["canonical_start_date"] == "2027-03-01"
    assert rep_b["canonical_transactions_analyzed"] == 1
    assert rep_b["historical_transactions_excluded"] == 2
    assert rep_b["features"]["1_spending_analysis"]["currencies"]["JPY"]["totals"]["personal_net_spend"] == "1200.00"
    assert "EUR" not in rep_b["features"]["1_spending_analysis"]["currencies"]
    assert rep_b["features"]["7_travel_expenditure_analysis"]["canonical_start_date"] == "2027-03-01"
    # Cross-midnight Japan tx placed on local date 2027-03-01, NOT UTC date 2027-02-28
    jp_days = [d["date"] for d in rep_b["features"]["7_travel_expenditure_analysis"]["by_day"]["currencies"]["JPY"]]
    assert jp_days == ["2027-03-01"]

    html_a = export_intelligence_html_report(rep_a, paths_a.temporary_dir / "intel_a.html").read_text(encoding="utf-8")
    html_b = export_intelligence_html_report(rep_b, paths_b.temporary_dir / "intel_b.html").read_text(encoding="utf-8")
    assert "Historical Excluded (&lt;2025-06-15):</strong> 1" in html_a
    assert "Historical Excluded (&lt;2027-03-01):</strong> 2" in html_b
    assert "2026-12-21" not in html_a
    assert "2026-12-21" not in html_b


# =============================================================================
# 4. Legacy Ledger Preservation & Explicit Cutoff Migration / Reconciliation
# =============================================================================


def _build_legacy_5key_registry(
    target_path: Path,
    *,
    start_date_value: str | None,
) -> Path:
    """Create a realistic legacy 5-key Account Registry (missing newer keys like
    Ledger Default Timezone and Start Date Migration History).
    """
    wb = openpyxl.Workbook()
    ws_acc = wb.active
    ws_acc.title = "Accounts"
    ws_acc.append(["MONEY AND ACCOUNTING — PERMANENT ACCOUNT REGISTRY"])
    ws_acc.append([
        "Account ID", "Institution", "Account Name", "Display Name", "Currency",
        "Account Type", "Status", "Date Added", "Actual Opening Date",
        "Closing Date", "Relative Folder", "Notes",
    ])
    ws_acc.append([
        "A001", "LegacyBank", "Main Account", "LegacyBank", "GBP",
        "Bank", "Active", "2026-01-01", None, None, "Accounts/LegacyBank", "Legacy account",
    ])

    ws_st = wb.create_sheet("System State")
    ws_st.append(["SYSTEM STATE & GLOBAL NUMBERING CONTROL"])
    ws_st.append(["Key", "Value", "Description"])
    ws_st.append(["Last Assigned Canonical Transaction Number", "0", "Counter"])
    if start_date_value is not None:
        ws_st.append(["Canonical Accounting Start Date", start_date_value, "Legacy saved cutoff"])
    ws_st.append(["Current Active Income Cycle", "", "Legacy cycle"])
    ws_st.append(["Master Sync SHA256 (JSON)", "{}", "Hashes"])
    ws_st.append(["Registry Schema Version", "1.0.0", "Schema"])

    ws_res = wb.create_sheet("Number Reservations")
    ws_res.append(["GLOBAL TRANSACTION NUMBER RESERVATIONS"])
    ws_res.append([
        "Transaction ID", "Account ID", "Status", "Reserved At",
        "Local Date", "Local Time", "Source Fingerprint", "Original Filenames JSON",
    ])

    target_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(target_path)
    wb.close()
    return target_path


def test_legacy_ledger_preservation_discrepancy_and_explicit_migration(tmp_path: Path) -> None:
    # A. Valid legacy 5-key registry (no Ledger Default Timezone / Migration History keys) works seamlessly
    paths_leg = _scaffold_empty_workspace(tmp_path / "legacy_valid")
    _build_legacy_5key_registry(paths_leg.account_registry, start_date_value="2026-05-01")
    reg_leg = AccountRegistry(paths_leg)
    cat_leg = CategoryCatalog.load(paths_leg.categories_md)
    acc_leg = reg_leg.get_account("A001")
    assert acc_leg is not None
    paths_leg.account_evidence_dir(acc_leg.relative_folder, 2026).mkdir(parents=True, exist_ok=True)
    paths_leg.account_statements_dir(acc_leg.relative_folder, 2026).mkdir(parents=True, exist_ok=True)
    paths_leg.account_raw_dir(acc_leg.relative_folder).mkdir(parents=True, exist_ok=True)
    create_blank_account_workbook(
        paths_leg.account_workbook(acc_leg.relative_folder, 2026),
        year=2026,
        account_display=acc_leg.display_name,
        currency=acc_leg.currency,
    )

    compat_ok = reg_leg.check_ledger_compatibility(check_records=True)
    assert compat_ok["ok"] is True
    assert compat_ok["canonical_start_date"] == "2026-05-01"
    assert compat_ok["ledger_timezone"] is None

    # Commit one historical tx (2026-04-20, "H01") and one canonical tx (2026-05-10, "01")
    _commit_via_full_workflow(
        paths_leg,
        reg_leg,
        cat_leg,
        {
            "transaction_id": "H01",
            "account_id": "A001",
            "transaction_type": "purchase",
            "title": "Legacy Historical Coffee",
            "local_date": "2026-04-20",
            "local_time": "10:00:00",
            "country": "United Kingdom",
            "income_cycle": "Pre-Cutoff",
            "opening_balance": "500.00",
            "items": [{"description": "Coffee", "category": "Dining", "subcategory": "Cafés", "pre_tax_price": "4.00", "tax_amount": "0.00", "tax_mode": "exempt"}],
        },
    )
    _commit_via_full_workflow(
        paths_leg,
        reg_leg,
        cat_leg,
        {
            "account_id": "A001",
            "transaction_type": "purchase",
            "title": "Legacy Canonical Groceries",
            "local_date": "2026-05-10",
            "local_time": "12:00:00",
            "country": "United Kingdom",
            "income_cycle": "May 2026",
            "opening_balance": "496.00",
            "items": [{"description": "Groceries", "category": "Basic Needs", "subcategory": "Groceries", "pre_tax_price": "30.00", "tax_amount": "0.00", "tax_mode": "exempt"}],
        },
    )
    assert verify_all_canonical_records(paths_leg, reg_leg)["ok"] is True

    # B. Direct silent mutation of Canonical Accounting Start Date is prohibited!
    reg_sha_before = sha256_file(paths_leg.account_registry)
    wb_sha_before = sha256_file(paths_leg.account_workbook(acc_leg.relative_folder, 2026))
    with pytest.raises(LedgerCompatibilityError, match="Direct mutation.*prohibited"):
        reg_leg.set_state("Canonical Accounting Start Date", "2026-05-05")
    assert sha256_file(paths_leg.account_registry) == reg_sha_before

    # C. Unapproved migration raises PermissionError and mutates nothing
    with pytest.raises(PermissionError):
        reg_leg.migrate_canonical_start_date("2026-05-05", approved=False)
    assert sha256_file(paths_leg.account_registry) == reg_sha_before

    # D. Conflicting cutoff migrations NEVER silently reclassify or renumber!
    #    1) Moving cutoff LATER past canonical Tx "01" (2026-05-10 -> target 2026-05-15) -> BLOCKED
    prev_later = reg_leg.preview_start_date_migration("2026-05-15")
    assert prev_later["ok"] is False
    assert len(prev_later["affected_canonical_records"]) == 1
    assert prev_later["affected_canonical_records"][0]["tx_id"] == "01"
    with pytest.raises(LedgerCompatibilityError, match="Refusing silent reclassification"):
        reg_leg.migrate_canonical_start_date("2026-05-15", approved=True)
    assert sha256_file(paths_leg.account_registry) == reg_sha_before
    assert sha256_file(paths_leg.account_workbook(acc_leg.relative_folder, 2026)) == wb_sha_before

    #    2) Moving cutoff EARLIER across historical Tx "H01" (2026-04-20 -> target 2026-04-15) -> BLOCKED
    prev_earlier = reg_leg.preview_start_date_migration("2026-04-15")
    assert prev_earlier["ok"] is False
    assert len(prev_earlier["affected_historical_records"]) == 1
    assert prev_earlier["affected_historical_records"][0]["tx_id"] == "H01"
    with pytest.raises(LedgerCompatibilityError, match="Refusing silent reclassification"):
        reg_leg.migrate_canonical_start_date("2026-04-15", approved=True)
    assert sha256_file(paths_leg.account_registry) == reg_sha_before
    assert sha256_file(paths_leg.account_workbook(acc_leg.relative_folder, 2026)) == wb_sha_before

    # E. Safe reconciled migration strictly between historical H01 (2026-04-20) and canonical 01 (2026-05-10)
    prev_safe = reg_leg.preview_start_date_migration("2026-05-05")
    assert prev_safe["ok"] is True
    assert prev_safe["unaffected_historical_count"] == 1
    assert prev_safe["unaffected_canonical_count"] == 1
    mig_res = reg_leg.migrate_canonical_start_date(
        "2026-05-05", approved=True, reason="Confirmed start date adjustment"
    )
    assert mig_res["ok"] is True and mig_res["changed"] is True
    assert reg_leg.get_canonical_start_date() == date(2026, 5, 5)
    # Audit history recorded, existing workbook untouched, and all records still verify cleanly!
    hist = json.loads(reg_leg.get_state("Start Date Migration History (JSON)"))
    assert len(hist) == 1 and hist[0]["previous_start_date"] == "2026-05-01" and hist[0]["new_start_date"] == "2026-05-05"
    assert sha256_file(paths_leg.account_workbook(acc_leg.relative_folder, 2026)) == wb_sha_before
    assert verify_all_canonical_records(paths_leg, reg_leg)["ok"] is True

    # F. Legacy ledger with MISSING start date key: reports discrepancy, blocks writes, preserves files,
    #    and can be explicitly reconciled via migrate-start-date once owner confirms!
    paths_missing = _scaffold_empty_workspace(tmp_path / "legacy_missing_start")
    _build_legacy_5key_registry(paths_missing.account_registry, start_date_value=None)
    reg_missing = AccountRegistry(paths_missing)
    acc_m = reg_missing.get_account("A001")
    assert acc_m is not None
    paths_missing.account_evidence_dir(acc_m.relative_folder, 2026).mkdir(parents=True, exist_ok=True)
    paths_missing.account_statements_dir(acc_m.relative_folder, 2026).mkdir(parents=True, exist_ok=True)
    paths_missing.account_raw_dir(acc_m.relative_folder).mkdir(parents=True, exist_ok=True)
    create_blank_account_workbook(
        paths_missing.account_workbook(acc_m.relative_folder, 2026),
        year=2026,
        account_display=acc_m.display_name,
        currency=acc_m.currency,
    )
    missing_sha = sha256_file(paths_missing.account_registry)

    ver_missing = verify_all_canonical_records(paths_missing, reg_missing)
    assert ver_missing["ok"] is False
    assert any("missing required System State key" in e for e in ver_missing["workbook_errors"])
    with pytest.raises(LedgerCompatibilityError):
        reg_missing.add_account("NewBank", "Savings", "GBP", approved=True)
    assert sha256_file(paths_missing.account_registry) == missing_sha

    # Explicit reconciled migration via CLI repairs missing start date cleanly
    rc_mig = tx_module.main(
        [
            "--root", str(paths_missing.root),
            "--command", "migrate-start-date",
            "--start-date", "2026-06-01",
            "--reason", "Reconcile legacy registry missing start date",
            "--approve",
        ]
    )
    assert rc_mig == 0
    assert reg_missing.get_canonical_start_date() == date(2026, 6, 1)
    assert verify_all_canonical_records(paths_missing, reg_missing)["ok"] is True

    # G. Legacy ledger with conflicting saved cutoff (canonical numeric Tx 01 dated BEFORE saved start date):
    #    simulate by editing saved start date externally -> verification & writes MUST flag conflict & preserve files!
    wb_corrupt = openpyxl.load_workbook(paths_leg.account_registry)
    ws_s = wb_corrupt["System State"]
    for r in range(3, ws_s.max_row + 1):
        if str(ws_s.cell(r, 1).value or "").strip() == "Canonical Accounting Start Date":
            ws_s.cell(r, 2, "2026-05-20")  # After committed canonical Tx 01 on 2026-05-10!
    wb_corrupt.save(paths_leg.account_registry)
    wb_corrupt.close()
    corrupt_reg_sha = sha256_file(paths_leg.account_registry)
    corrupt_wb_sha = sha256_file(paths_leg.account_workbook(acc_leg.relative_folder, 2026))

    ver_conflict = verify_all_canonical_records(paths_leg, reg_leg)
    assert ver_conflict["ok"] is False
    assert any("CUTOFF CONFLICT" in e for e in ver_conflict["workbook_errors"])
    tx01_ver = verify_transaction_integrity(paths_leg, reg_leg, "01", check_master=False)
    assert tx01_ver["ok"] is False
    assert any("canonical numeric ID on historical local date" in e for e in tx01_ver["errors"])
    with pytest.raises(LedgerCompatibilityError, match="CUTOFF CONFLICT"):
        synchronize_master_workbook(paths_leg, reg_leg, 2026)
    assert sha256_file(paths_leg.account_registry) == corrupt_reg_sha
    assert sha256_file(paths_leg.account_workbook(acc_leg.relative_folder, 2026)) == corrupt_wb_sha
