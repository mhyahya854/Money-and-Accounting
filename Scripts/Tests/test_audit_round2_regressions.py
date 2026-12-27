"""Comprehensive Regression Test Suite for Independent Audit Round 2 (Sections 1–12).

Every test runs exclusively inside isolated temporary pytest fixtures and NEVER modifies
live uninitialized accounting workbooks or Account Registry.xlsx.
"""

from __future__ import annotations

import concurrent.futures
import hashlib
import io
import json
import os
import re
import shutil
import subprocess
import sys
from datetime import date, time
from decimal import Decimal
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple

import openpyxl
import pytest
from PIL import Image, ImageDraw

SCRIPTS_DIR = Path(__file__).resolve().parent.parent
LIVE_ROOT = SCRIPTS_DIR.parent
if str(SCRIPTS_DIR) not in sys.path:
    sys.path.insert(0, str(SCRIPTS_DIR))

import Raw as raw_module  # noqa: E402
import Transaction as tx_module  # noqa: E402
from accounting_core.approvals import (  # noqa: E402
    build_canonical_approval_document,
    capture_canonical_state_snapshot,
    create_commit_proposal,
    record_owner_commit_approval,
    record_owner_deletion_approval,
    record_owner_master_overwrite_approval,
    verify_commit_approval,
)
from accounting_core.categories import CategoryCatalog  # noqa: E402
from accounting_core.evidence_cleanup import (  # noqa: E402
    CleanupRecoveryAnomalyError,
    delete_approved_raw_evidence,
    inspect_cleanup_journal_state,
    list_pending_cleanup_journals,
    resume_evidence_cleanup,
)
from accounting_core.excel_engine import (  # noqa: E402
    append_transaction_to_sheet,
    atomic_save_workbook,
    create_blank_account_workbook,
    create_blank_master_workbook,
    ensure_cycle_worksheet,
    get_latest_account_balance,
    parse_canonical_workbook,
    parse_master_workbook,
)
from accounting_core.formula_eval import validate_workbook_formulas  # noqa: E402
from accounting_core.html_proof import (  # noqa: E402
    read_html_proof_manifest,
    sha256_file,
    verify_html_proof,
)
from accounting_core.json_records import find_json_for_tx_id, read_transaction_json  # noqa: E402
from accounting_core.models import (  # noqa: E402
    EvidenceItem,
    ObligationRecord,
    TransactionItem,
    TransactionRecord,
)
from accounting_core.money import ZERO, quantize_money  # noqa: E402
from accounting_core.ocr_engine import (  # noqa: E402
    LocalOCREngine,
    OCRRawResult,
    extract_group_proposal,
    parse_evidence_text,
)
from accounting_core.paths import ProjectPaths  # noqa: E402
from accounting_core.recovery import (  # noqa: E402
    inspect_and_recover_interruption,
    list_pending_checkpoints,
    rollback_from_checkpoint,
    verify_transaction_integrity,
)
from accounting_core.registry import AccountRegistry  # noqa: E402
from test_fixtures import create_seeded_test_registry  # noqa: E402
from accounting_core.settlements import find_all_obligations  # noqa: E402
from accounting_core.sync_master import (  # noqa: E402
    ManualMasterEditError,
    synchronize_master_workbook,
)
from accounting_core.workflow_engine import (  # noqa: E402
    build_accounting_preview,
    check_chronological_order_for_account,
    commit_transaction,
    reconcile_evidence_filenames,
    stage_pending_out_of_order_resolution,
)


def _make_img(path: Path, lines: List[str], *, width: int = 960) -> Path:
    im = Image.new("RGB", (width, max(280, 48 * len(lines) + 80)), color="white")
    draw = ImageDraw.Draw(im)
    y = 32
    for ln in lines:
        draw.text((36, y), ln, fill="black")
        y += 42
    path.parent.mkdir(parents=True, exist_ok=True)
    im.save(path)
    return path


@pytest.fixture
def sandbox(tmp_path: Path) -> Tuple[ProjectPaths, AccountRegistry, CategoryCatalog]:
    root = tmp_path / "Money_Round2_Sandbox"
    root.mkdir()
    shutil.copy2(LIVE_ROOT / "Money and Accounting - Categories and Subcategories.md", root)
    shutil.copy2(LIVE_ROOT / "Money and Accounting - Rules.md", root)
    (root / "Scripts" / "Z-Temporary").mkdir(parents=True)
    (root / "Master Records" / "2026").mkdir(parents=True)

    paths = ProjectPaths.discover(root)
    create_seeded_test_registry(
        paths.account_registry, canonical_start_date="2026-12-21", date_added="2026-12-16"
    )
    reg = AccountRegistry(paths)
    for acc in reg.list_accounts(include_closed=True):
        paths.account_evidence_dir(acc.relative_folder, 2026).mkdir(parents=True, exist_ok=True)
        paths.account_statements_dir(acc.relative_folder, 2026).mkdir(parents=True, exist_ok=True)
        paths.account_raw_dir(acc.relative_folder).mkdir(parents=True, exist_ok=True)
        create_blank_account_workbook(
            paths.account_workbook(acc.relative_folder, 2026),
            2026,
            acc.display_name,
            acc.currency,
        )
    create_blank_master_workbook(paths.master_workbook(2026), 2026)
    reg.set_master_sync_hash(2026, sha256_file(paths.master_workbook(2026)))
    cat = CategoryCatalog.load(paths.categories_md)
    return paths, reg, cat


def _prepare_and_approve(
    paths: ProjectPaths,
    reg: AccountRegistry,
    cat: CategoryCatalog,
    payload: Dict[str, Any],
) -> Tuple[Dict[str, Any], Dict[str, Any]]:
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
    return prop, appr


def _commit_approved(
    paths: ProjectPaths,
    reg: AccountRegistry,
    cat: CategoryCatalog,
    payload: Dict[str, Any],
    *,
    deletion_approval_id: Optional[str] = None,
    simulate_interrupt: Optional[str] = None,
    on_mutation_step=None,
) -> Dict[str, Any]:
    prop, appr = _prepare_and_approve(paths, reg, cat, payload)
    tx, evs, cp_tx, settles, opts = tx_module.build_transaction_from_payload(
        paths, reg, prop["payload"]
    )
    return commit_transaction(
        paths=paths,
        registry=reg,
        catalog=cat,
        tx=tx,
        source_evidence_files=evs,
        commit_approval_id=appr["approval_id"],
        deletion_approval_id=deletion_approval_id,
        counterparty_tx=cp_tx,
        settlement_targets=settles,
        opening_balance_if_uninitialized=opts["opening_balance"],
        counterparty_opening_balance=opts["counterparty_opening_balance"],
        start_new_income_cycle=opts["start_new_income_cycle"],
        previous_income_cycle=opts["previous_income_cycle"],
        operator_mode="script",
        simulate_interrupt_at_stage=simulate_interrupt,
        on_mutation_step=on_mutation_step,
    )


def _run_interactive_script(
    monkeypatch,
    paths: ProjectPaths,
    scripted_inputs: List[str],
    *,
    ocr_engine: Optional[LocalOCREngine] = None,
) -> Tuple[int, str]:
    """Execute the real public interactive menu (`Transaction.run_interactive_menu`)
    with scripted user responses and dynamic `APPROVE <CODE8>` confirmation extraction.
    """
    monkeypatch.setenv("MONEY_ACCOUNTING_HEADLESS", "1")
    captured = io.StringIO()
    orig_stdout = sys.stdout
    idx_ref = [0]

    def fake_input(prompt_str: str = "") -> str:
        captured.write(prompt_str)
        if idx_ref[0] >= len(scripted_inputs):
            raise EOFError(
                f"Scripted CLI inputs exhausted at index {idx_ref[0]}.\n"
                f"Last output:\n{captured.getvalue()[-1000:]}"
            )
        nxt = scripted_inputs[idx_ref[0]]
        idx_ref[0] += 1
        if nxt == "__AUTO_APPROVE__":
            matches = re.findall(r"APPROVE ([0-9A-F]{8})", captured.getvalue())
            assert matches, f"No APPROVE <CODE8> found in output:\n{captured.getvalue()[-800:]}"
            return f"APPROVE {matches[-1]}"
        return nxt

    monkeypatch.setattr("builtins.input", fake_input)
    monkeypatch.setattr(sys, "stdout", captured)
    try:
        rc = tx_module.run_interactive_menu(root_dir=paths.root, ocr_engine=ocr_engine)
    finally:
        monkeypatch.setattr(sys, "stdout", orig_stdout)
    return rc, captured.getvalue()


def _write_manual_excel_tx(
    wb_path: Path,
    acc,
    tx_id: str,
    *,
    cycle: str = "Cycle 1",
    local_dt: date = date(2026, 12, 26),
    local_tm: time = time(10, 0, 0),
    amount: Decimal = Decimal("25.00"),
    opening_balance: Decimal = Decimal("500.00"),
    tx_type: str = "purchase",
    flow: str = "outgoing",
    cp_acc_id: Optional[str] = None,
) -> None:
    if not wb_path.exists():
        create_blank_account_workbook(wb_path, local_dt.year, acc.display_name, acc.currency)
    wb = openpyxl.load_workbook(wb_path, data_only=False)
    ws = ensure_cycle_worksheet(
        wb, local_dt.year, cycle, acc.display_name, acc.currency, opening_balance=opening_balance
    )
    bal_after = opening_balance - amount if flow == "outgoing" else opening_balance + amount
    manual_tx = TransactionRecord(
        transaction_id=tx_id,
        account_id=acc.account_id,
        account_display_name=acc.display_name,
        currency=acc.currency,
        transaction_type=tx_type,
        title=f"Manual Excel Tx {tx_id}",
        summary_description=f"Manual entry {tx_id}",
        primary_category="Basic Needs" if tx_type == "purchase" else "Transfers",
        primary_subcategory="Groceries" if tx_type == "purchase" else "Internal Transfer",
        local_date=local_dt,
        local_time=local_tm,
        country="Malaysia",
        income_cycle=cycle,
        items=[
            TransactionItem(
                description=f"Manual Item {tx_id}",
                category="Basic Needs" if tx_type == "purchase" else "Transfers",
                subcategory="Groceries" if tx_type == "purchase" else "Internal Transfer",
                pre_tax_price=amount,
                tax_amount=ZERO,
                tax_mode="exempt",
                final_price=amount,
            )
        ],
        verified_total=amount,
        balance_before=opening_balance,
        balance_after=bal_after,
        flow_direction=flow,
        counterparty_account_id=cp_acc_id,
    )
    append_transaction_to_sheet(ws, manual_tx)
    atomic_save_workbook(wb, wb_path)


# =============================================================================
# SECTION 1: Global Transaction Numbering & Reservation Integrity
# =============================================================================


def test_r2_s01_global_numbering_manual_excel_duplicates_retired_and_concurrency(sandbox):
    paths, reg, cat = sandbox
    maybank = reg.get_account("A006")
    tng = reg.get_account("A007")
    d360 = reg.get_account("A001")
    assert maybank and tng and d360

    # 1) Manually added canonical Excel transaction ABSENT from registry & with HIGHER ID (09 > counter 0)
    _write_manual_excel_tx(
        paths.account_workbook(maybank.relative_folder, 2026),
        maybank,
        tx_id="09",
        cycle="Cycle 1",
        opening_balance=Decimal("500.00"),
    )
    assert reg.get_state("Last Assigned Canonical Transaction Number") == "0"
    assert reg.peek_next_transaction_id() == "10"

    # Attempting to commit a new unrelated transaction using already-taken manual Excel ID "09" MUST FAIL!
    with pytest.raises(ValueError, match="already exists|conflict|occupied|reserved"):
        _commit_approved(
            paths,
            reg,
            cat,
            {
                "account_id": "A007",
                "transaction_id": "09",
                "transaction_type": "purchase",
                "title": "Duplicate Across Accounts Attempt",
                "local_date": "2026-12-26",
                "local_time": "11:00:00",
                "country": "Malaysia",
                "income_cycle": "Cycle 1",
                "opening_balance": "300.00",
                "items": [{"description": "Snack", "category": "Basic Needs", "subcategory": "Groceries", "pre_tax_price": "10.00", "tax_amount": "0.00", "final_price": "10.00"}],
            },
        )

    # 2) Duplicate ID across different accounts in canonical Excel -> detected by conflict check & Master sync!
    _write_manual_excel_tx(
        paths.account_workbook(d360.relative_folder, 2026),
        d360,
        tx_id="09",
        cycle="Cycle 1",
        opening_balance=Decimal("200.00"),
    )
    conflicts_acc = reg.find_canonical_duplicate_id_conflicts()
    assert len(conflicts_acc) == 1 and "09" in conflicts_acc[0]
    with pytest.raises(ValueError, match="duplicate Transaction ID"):
        synchronize_master_workbook(paths, reg, 2026)

    # Reset D360 2026 to clean blank, then inject duplicate ID across DIFFERENT YEARS (2026 vs 2027)!
    create_blank_account_workbook(
        paths.account_workbook(d360.relative_folder, 2026), 2026, d360.display_name, d360.currency
    )
    d360_2027 = paths.account_workbook(d360.relative_folder, 2027)
    _write_manual_excel_tx(
        d360_2027,
        d360,
        tx_id="09",
        cycle="Cycle 2027",
        local_dt=date(2027, 1, 5),
        opening_balance=Decimal("200.00"),
    )
    conflicts_yr = reg.find_canonical_duplicate_id_conflicts()
    assert len(conflicts_yr) == 1 and "2027" in conflicts_yr[0]
    shutil.rmtree(d360_2027.parent)
    assert reg.find_canonical_duplicate_id_conflicts() == []

    # 3) Valid paired internal transfer MAY share one transaction ID ("10")
    tr_ok = _commit_approved(
        paths,
        reg,
        cat,
        {
            "account_id": "A006",
            "counterparty_account_id": "A007",
            "transaction_type": "internal_transfer",
            "title": "Valid Paired Transfer",
            "local_date": "2026-12-26",
            "local_time": "12:00:00",
            "country": "Malaysia",
            "income_cycle": "Cycle 1",
            "counterparty_opening_balance": "100.00",
            "verified_total": "50.00",
            "counterparty_amount": "50.00",
            "items": [{"description": "Transfer Maybank -> TnG", "category": "Transfers", "subcategory": "Internal Transfer", "pre_tax_price": "50.00", "tax_amount": "0.00", "final_price": "50.00"}],
        },
    )
    assert tr_ok["ok"] and tr_ok["transaction_id"] == "10"
    assert reg.find_canonical_duplicate_id_conflicts() == []

    # 4) Reservation belonging to WRONG account (reserved for A001, attempted commit on A006) -> REJECTED!
    res_a001 = reg.reserve_transaction_number(
        account_id="A001",
        source_fingerprint="fp-a001-only-1234567890",
        local_date_str="2026-12-26",
        local_time_str="13:00:00",
        original_filenames=["d360_rec.jpg"],
    )
    assert res_a001 == "11"
    with pytest.raises((ValueError, PermissionError), match="account 'A001'"):
        reg.validate_tx_id_for_commit(
            res_a001, account_id="A006", transaction_type="purchase"
        )

    # 5) Retired ID encountered during reprocessing -> NEVER reactivated!
    fp_ret = "fp-retired-test-abcdef1234"
    id_to_retire = reg.reserve_transaction_number(
        account_id="A006",
        source_fingerprint=fp_ret,
        local_date_str="2026-12-26",
        local_time_str="13:30:00",
        original_filenames=["retire_me.jpg"],
    )
    assert id_to_retire == "12"
    reg.mark_reservation_status(id_to_retire, "ROLLED_BACK_ID_RETIRED")

    # Cannot reactivate retired ID via mark_reservation_status or commit with it
    with pytest.raises(ValueError, match="(?i)retired"):
        reg.mark_reservation_status(id_to_retire, "RESERVED")
    with pytest.raises(ValueError, match="(?i)retired"):
        reg.validate_tx_id_for_commit(id_to_retire, account_id="A006", transaction_type="purchase")

    # Reprocessing same fingerprint assigns a BRAND-NEW higher ID ("13"), NEVER "12"!
    reprocessed_id = reg.reserve_transaction_number(
        account_id="A006",
        source_fingerprint=fp_ret,
        local_date_str="2026-12-26",
        local_time_str="13:30:00",
        original_filenames=["retire_me.jpg"],
    )
    assert int(reprocessed_id) > int(id_to_retire)

    # Also verify Raw.py reprocessing a file whose filename carries a retired ID assigns a fresh ID
    # while strictly preserving original_filename!
    mb_raw = paths.account_raw_dir(maybank.relative_folder)
    stale_retired_file = _make_img(
        mb_raw / f"{id_to_retire}_2026-12-26_140000_Transaction{id_to_retire}_01-Receipt.jpg",
        ["REPROCESSED RECEIPT"],
    )
    raw_res = raw_module.process_raw_folders(
        root_dir=paths.root,
        mock_ppocr=lambda p: OCRRawResult(
            "PP-OCR",
            p,
            True,
            "GROCER\nReceipt No: RET-9\nDate: 26/12/2026 14:00:00\nTotal: 19.00 MYR",
            ["GROCER", "Receipt No: RET-9", "Date: 26/12/2026 14:00:00", "Total: 19.00 MYR"],
        ),
    )
    assert len(raw_res["renamed"]) == 1
    new_tid_from_raw = raw_res["renamed"][0]["transaction_id"]
    assert int(new_tid_from_raw) > int(id_to_retire)
    assert not stale_retired_file.exists()

    # 6) Previously committed evidence fingerprint encountered again -> REJECTED!
    ev_commit = _make_img(mb_raw / "committed_once.jpg", ["ONCE 12.00"])
    r_once = _commit_approved(
        paths,
        reg,
        cat,
        {
            "account_id": "A006",
            "transaction_type": "purchase",
            "title": "Committed Evidence Once",
            "local_date": "2026-12-26",
            "local_time": "14:30:00",
            "country": "Malaysia",
            "income_cycle": "Cycle 1",
            "items": [{"description": "Tea", "category": "Basic Needs", "subcategory": "Groceries", "pre_tax_price": "12.00", "tax_amount": "0.00", "final_price": "12.00"}],
            "evidence_files": [{"path": str(ev_commit), "evidence_type": "Receipt"}],
        },
    )
    assert r_once["ok"]
    committed_fp = hashlib.sha256(f"A006:{sha256_file(ev_commit)}".encode("utf-8")).hexdigest()[:32]
    with pytest.raises(ValueError, match="(?i)already committed"):
        reg.reserve_transaction_number(
            account_id="A006",
            source_fingerprint=committed_fp,
            local_date_str="2026-12-26",
            local_time_str="14:30:00",
            original_filenames=["committed_once.jpg"],
        )

    # 7) Two operators preparing transactions SIMULTANEOUSLY -> distinct sequential IDs, zero collisions!
    def _prep_worker(idx: int) -> str:
        payload = {
            "account_id": "A007",
            "transaction_type": "purchase",
            "title": f"Concurrent Prep {idx}",
            "local_date": "2026-12-26",
            "local_time": f"15:0{idx}:00",
            "country": "Malaysia",
            "income_cycle": "Cycle 1",
            "items": [{"description": f"Item {idx}", "category": "Basic Needs", "subcategory": "Groceries", "pre_tax_price": "5.00", "tax_amount": "0.00", "final_price": "5.00"}],
        }
        prop = tx_module.prepare_commit_proposal_from_payload(paths, reg, cat, payload)
        return prop["transaction_id"]

    with concurrent.futures.ThreadPoolExecutor(max_workers=2) as pool:
        futs = [pool.submit(_prep_worker, i) for i in (1, 2)]
        conc_ids = [f.result() for f in futs]
    assert len(set(conc_ids)) == 2, f"Concurrent prepares MUST allocate distinct IDs, got {conc_ids}"

    # 8) Two operators attempting to commit the EXACT SAME transaction concurrently -> strictly ONE succeeds!
    prop_same, appr_same = _prepare_and_approve(
        paths,
        reg,
        cat,
        {
            "account_id": "A007",
            "transaction_type": "purchase",
            "title": "Concurrent Commit Race",
            "local_date": "2026-12-26",
            "local_time": "16:00:00",
            "country": "Malaysia",
            "income_cycle": "Cycle 1",
            "items": [{"description": "Coffee", "category": "Dining", "subcategory": "Cafés", "pre_tax_price": "7.50", "tax_amount": "0.00", "final_price": "7.50"}],
        },
    )

    def _commit_same() -> Tuple[bool, str]:
        try:
            tx_c, ev_c, cp_c, st_c, op_c = tx_module.build_transaction_from_payload(
                paths, reg, prop_same["payload"]
            )
            r = commit_transaction(
                paths,
                reg,
                cat,
                tx_c,
                ev_c,
                commit_approval_id=appr_same["approval_id"],
                counterparty_tx=cp_c,
                settlement_targets=st_c,
                opening_balance_if_uninitialized=op_c["opening_balance"],
                counterparty_opening_balance=op_c["counterparty_opening_balance"],
                start_new_income_cycle=op_c["start_new_income_cycle"],
                previous_income_cycle=op_c["previous_income_cycle"],
            )
            return True, r["transaction_id"]
        except Exception as exc:
            return False, f"{type(exc).__name__}: {exc}"

    with concurrent.futures.ThreadPoolExecutor(max_workers=2) as pool:
        outcomes = [f.result() for f in [pool.submit(_commit_same), pool.submit(_commit_same)]]
    successes = [o for o in outcomes if o[0]]
    failures = [o for o in outcomes if not o[0]]
    assert len(successes) == 1 and len(failures) == 1, f"Expected 1 win + 1 fail, got {outcomes}"
    tng_txs, _ = parse_canonical_workbook(paths.account_workbook(tng.relative_folder, 2026), tng)
    assert sum(1 for t in tng_txs if t.title.upper() == "CONCURRENT COMMIT RACE") == 1


# =============================================================================
# SECTION 2: Complete Manual Interactive CLI Support (ALL Approved Tx Types!)
# =============================================================================


def test_r2_s02a_interactive_transfers_cash_fx_and_fees(sandbox, monkeypatch):
    """Scripted interactive CLI test (NO JSON payloads!) for:
    - Internal transfer + separate transfer fee
    - Cash withdrawal (bank -> Physical Cash) + separate ATM fee
    - Cash deposit (Physical Cash -> bank)
    - Currency exchange (Wise MYR -> Wise PKR) + verified exchange rate + conversion fee
    """
    paths, reg, _ = sandbox
    mb_raw = paths.account_raw_dir("Accounts/Maybank")
    tr_slip = _make_img(mb_raw / "tr_slip.png", ["TRANSFER 100 MYR"])

    # Account indices in active list (11 accounts A001..A011):
    # A004=Wise MYR (4), A005=Wise PKR (5), A006=Maybank (6), A007=Touch 'n Go (7), A010=Physical Cash MYR (10)
    scripted = [
        # --- 1) Internal Transfer: Maybank (A006) -> Touch 'n Go (A007) = 100.00 MYR + 1.00 MYR fee ---
        "3",  # Main menu -> [3] Record Transaction Manually
        "6",  # Account -> A006 Maybank
        "3",  # Direction -> [3] Transfer / Cash Movement / Currency Exchange
        "1",  # Type -> [1] Internal Transfer
        "y",  # Attach manual evidence? Yes
        str(tr_slip),  # Evidence path
        "2",  # Evidence type -> BankScreenshot
        "n",  # Attach another? No
        "2026-12-26", "10:00:00",  # Date, Time
        "Malaysia", "Asia/Kuala_Lumpur", "+08:00", "", "", "", "",  # Country, TZ, offset, bank ts/tz, GPS, loc
        "Maybank to TnG Top-up", "", "Cycle 1",  # Title, Summary (default), Cycle
        "1000.00",  # Maybank opening balance
        "2",  # Dest MYR account (filtered: Wise MYR=1, Touch 'n Go=2, Cash MYR=3 -> choose 2 = Touch 'n Go!)
        "100.00",  # Amount deducted
        "100.00",  # Amount received
        "1.00",    # Separate transfer fee
        "DuitNow Transfer Fee",  # Fee description
        "50.00",   # Touch 'n Go opening balance
        "1",       # Stage 6 -> Continue
        "__AUTO_APPROVE__",  # Approve transfer
        "__AUTO_APPROVE__",  # Approve separate fee expense
        "",        # Retain raw file

        # --- 2) Cash Withdrawal: Maybank (A006) -> Physical Cash MYR (A010) = 200.00 MYR + 1.00 ATM fee ---
        "3",  # Record Manually
        "6",  # A006 Maybank
        "3",  # Transfer/Cash/FX
        "2",  # [2] Cash Withdrawal
        "n",  # No evidence
        "2026-12-26", "11:00:00",
        "Malaysia", "Asia/Kuala_Lumpur", "+08:00", "", "", "", "",
        "ATM Cash Withdrawal", "", "Cycle 1",
        "1",  # Filtered destination Physical Cash MYR -> [1] Physical Cash (MYR)
        "200.00",  # Deducted
        "200.00",  # Received
        "1.00",    # ATM fee
        "MEPS ATM Withdrawal Fee",
        "0.00",    # Physical Cash (MYR) opening balance
        "1",
        "__AUTO_APPROVE__",  # Approve withdrawal
        "__AUTO_APPROVE__",  # Approve ATM fee

        # --- 3) Cash Deposit: Physical Cash MYR (A010) -> Maybank (A006) = 50.00 MYR ---
        "3",  # Record Manually
        "10",  # A010 Physical Cash (MYR)
        "3",  # Transfer/Cash/FX
        "3",  # [3] Cash Deposit
        "n",  # No evidence
        "2026-12-26", "12:00:00",
        "Malaysia", "Asia/Kuala_Lumpur", "+08:00", "", "", "", "",
        "Cash Deposit Machine", "", "Cycle 1",
        "2",  # Filtered dest bank MYR: Wise MYR=1, Maybank=2, Touch 'n Go=3 -> choose 2 = Maybank!
        "50.00",
        "50.00",
        "0.00",  # No fee
        "1",
        "__AUTO_APPROVE__",

        # --- 4) Currency Exchange: Wise MYR (A004) -> Wise PKR (A005): 100.00 MYR -> 6200.00 PKR + 2.50 MYR fee ---
        "3",  # Record Manually
        "4",  # A004 Wise (MYR)
        "3",  # Transfer/Cash/FX
        "4",  # [4] Currency Exchange
        "n",  # No evidence
        "2026-12-26", "13:00:00",
        "Malaysia", "Asia/Kuala_Lumpur", "+08:00", "", "", "", "",
        "Wise MYR to PKR Exchange", "", "Cycle 1",
        "500.00",  # Wise MYR opening balance
        "4",  # Filtered currency != MYR: D360 Daily(1), D360 Sav(2), Wise SAR(3), Wise PKR(4), STC(5), Cash SAR(6), Cash PKR(7)
        "100.00",  # Deducted MYR
        "6200.00",  # Received PKR
        "62.00",   # Verified exchange rate
        "2.50",    # Conversion fee in MYR
        "Wise FX Conversion Fee",
        "1000.00",  # Wise PKR opening balance
        "1",
        "__AUTO_APPROVE__",  # Approve FX exchange
        "__AUTO_APPROVE__",  # Approve FX conversion fee

        "0",  # Exit
    ]

    rc, out = _run_interactive_script(monkeypatch, paths, scripted)
    assert rc == 0, out[-1200:]

    # Verify exact final canonical balances across ALL 5 touched accounts!
    # Maybank: 1000 - 100 (trf) - 1 (fee) - 200 (atm) - 1 (atm fee) + 50 (deposit) = 748.00 MYR
    assert get_latest_account_balance(paths.account_workbook("Accounts/Maybank", 2026))[0] == Decimal("748.00")
    # Touch 'n Go: 50 + 100 = 150.00 MYR
    assert get_latest_account_balance(paths.account_workbook("Accounts/Touch 'n Go", 2026))[0] == Decimal("150.00")
    # Physical Cash MYR: 0 + 200 - 50 = 150.00 MYR
    assert get_latest_account_balance(paths.account_workbook("Accounts/Physical Cash/MYR", 2026))[0] == Decimal("150.00")
    # Wise MYR: 500 - 100 - 2.50 = 397.50 MYR
    assert get_latest_account_balance(paths.account_workbook("Accounts/Wise/MYR", 2026))[0] == Decimal("397.50")
    # Wise PKR: 1000 + 6200 = 7200.00 PKR
    assert get_latest_account_balance(paths.account_workbook("Accounts/Wise/PKR", 2026))[0] == Decimal("7200.00")

    # Verify paired transfer IDs match between source and destination accounts
    mb_txs, _ = parse_canonical_workbook(paths.account_workbook("Accounts/Maybank", 2026), reg.get_account("A006"))
    tng_txs, _ = parse_canonical_workbook(paths.account_workbook("Accounts/Touch 'n Go", 2026), reg.get_account("A007"))
    assert mb_txs[0].transaction_id == tng_txs[0].transaction_id == "01"
    assert mb_txs[1].transaction_type == "financial_charge" and mb_txs[1].verified_total == Decimal("1.00")


def test_r2_s02b_interactive_fx_purchase_location_timezones_and_shared_payments(sandbox, monkeypatch):
    """Scripted interactive CLI test for:
    - Foreign-currency purchase (USD receipt -> MYR bank deduction deterministically allocated)
    - GPS coordinates, location name, local timezone, UTC offset, original bank timestamp/timezone
    - ALL 5 shared payment modes (self only, treat, paid expecting reimbursement, advance received,
      friend paid on my behalf non-monetary) + repaying a friend via menu!
    """
    paths, reg, _ = sandbox

    scripted = [
        # --- 1) Foreign-Currency Purchase (USD -> MYR) + full GPS/location/timezones ---
        "3", "6",  # Record Manually -> A006 Maybank
        "1",  # Outgoing
        "1",  # Purchase
        "1",  # Shared payment check -> [1] I paid for myself only
        "n",  # No evidence
        "2026-12-26", "10:00:00",
        "Malaysia",
        "Asia/Kuala_Lumpur",
        "+08:00",
        "2026-12-26 10:00:05 MYT",
        "Asia/Kuala_Lumpur",
        "3.1579, 101.7116",
        "Suria KLCC Bookstore",
        "Foreign Currency Book Order", "", "Cycle 1",
        "1000.00",  # Opening balance
        "y",   # Foreign currency purchase? YES!
        "USD",  # Receipt currency
        "4.4333",  # Exchange rate
        "Algorithms Book", "6", "2", "10.00", "2", "3",  # Desc, Education(6)/Books(2), 10.00 USD, exempt(2), qty=3 -> 3 items!
        "n",   # Add another item? No
        "30.00", "0.00", "30.00",  # Receipt sub, tax, total (USD)
        "133.00",  # Independent Bank Deduction (MYR)
        "1",
        "__AUTO_APPROVE__",

        # --- 2) Shared Mode 2: I treated a friend (no repayment expected) ---
        "3", "6", "1", "2", "2", "n",  # Outgoing -> Shared Payment Menu -> [2] I treated a friend
        "2026-12-26", "12:00:00", "Malaysia", "Asia/Kuala_Lumpur", "+08:00", "", "", "", "",
        "Treated Omar Coffee", "", "Cycle 1",
        "n",  # Not FX
        "Latte for Omar", "5", "2", "15.00", "2", "1",  # Dining(5)/Cafés(2)
        "n",
        "15.00", "0.00", "15.00", "15.00", "15.00",
        "Omar", "15.00",  # Friend name & treated amount
        "1", "__AUTO_APPROVE__",

        # --- 3) Shared Mode 3: I paid for a friend expecting reimbursement ---
        "3", "6", "1", "2", "3", "n",  # Outgoing -> Shared Payment Menu -> [3] Expecting reimbursement
        "2026-12-26", "13:00:00", "Malaysia", "Asia/Kuala_Lumpur", "+08:00", "", "", "", "",
        "Shared Lunch With Ali", "", "Cycle 1",
        "n",
        "My Lunch", "5", "1", "20.00", "2", "1", "y",
        "Ali Lunch", "16", "1", "25.00", "2", "1", "n",  # Shared Payments(16)/Advance(1)
        "45.00", "0.00", "45.00", "45.00", "45.00",
        "Ali", "25.00", "n",  # Friend owes 25.00, no other friend
        "1", "__AUTO_APPROVE__",

        # --- 4) Shared Mode 4: A friend paid me in advance ---
        "3", "6", "1", "2", "4", "n",  # Shared Payment Menu -> [4] Friend paid in advance
        "2026-12-26", "14:00:00", "Malaysia", "Asia/Kuala_Lumpur", "+08:00", "", "", "", "",
        "Advance From Tariq", "", "Cycle 1",
        "Tariq", "30.00",
        "1", "__AUTO_APPROVE__",

        # --- 5) Shared Mode 5: A friend paid on my behalf (non-monetary!) ---
        "3", "6", "1", "2", "5", "n",  # Shared Payment Menu -> [5] Friend paid on my behalf
        "2026-12-26", "15:00:00", "Malaysia", "Asia/Kuala_Lumpur", "+08:00", "", "", "", "",
        "Dinner Paid By Bilal", "", "Cycle 1",
        "Shawarma", "5", "1", "18.00", "2", "1", "n",
        "18.00", "0.00", "18.00", "", "18.00",
        "Bilal", "18.00",
        "1", "__AUTO_APPROVE__",

        # --- 6) Repay Bilal via numbered unresolved-obligation menu! ---
        "3", "6", "1", "2", "6", "n",  # Shared Payment Menu -> [6] Repay friend
        "2026-12-26", "16:00:00", "Malaysia", "Asia/Kuala_Lumpur", "+08:00", "", "", "", "",
        "Repaid Bilal", "", "Cycle 1",
        "1", "18.00", "", "18.00",  # Select obligation #1 (Bilal), amount 18.00, optional note "", total 18.00
        "1", "__AUTO_APPROVE__",

        "0",
    ]

    rc, out = _run_interactive_script(monkeypatch, paths, scripted)
    assert rc == 0, out[-1200:]

    mb_txs, _ = parse_canonical_workbook(paths.account_workbook("Accounts/Maybank", 2026), reg.get_account("A006"))
    assert len(mb_txs) == 6
    # Verify FX purchase deterministic allocation (133.00 across 3 equal USD 10.00 items -> 44.34, 44.33, 44.33)
    fx_tx = mb_txs[0]
    assert fx_tx.purchase_currency == "USD"
    assert [it.final_price for it in fx_tx.items] == [Decimal("44.34"), Decimal("44.33"), Decimal("44.33")]
    assert fx_tx.gps_coordinates == "3.1579, 101.7116"
    assert fx_tx.location_name == "Suria KLCC Bookstore"
    assert fx_tx.local_timezone == "Asia/Kuala_Lumpur"
    assert fx_tx.utc_offset == "+08:00"
    assert fx_tx.bank_timestamp == "2026-12-26 10:00:05 MYT"
    assert fx_tx.bank_timezone == "Asia/Kuala_Lumpur"

    # Non-monetary Tx 5 (Bilal paid on my behalf) did NOT change balance!
    assert mb_txs[4].flow_direction == "non_monetary"
    assert mb_txs[4].balance_after == mb_txs[4].balance_before
    # Final balance: 1000 - 133 - 15 - 45 + 30 + 0 - 18 = 819.00 MYR
    assert mb_txs[-1].balance_after == Decimal("819.00")
    # Bilal payable obligation is now RESOLVED!
    bilal_obs = [o for o in find_all_obligations(paths, reg, only_open=False) if o["obligation"].counterparty == "Bilal"]
    assert bilal_obs and bilal_obs[0]["obligation"].status == "RESOLVED"


def test_r2_s02c_interactive_reimbursements_loans_deposits_shared_subs_and_refunds(sandbox, monkeypatch):
    """Scripted interactive CLI test for:
    - Shared subscription with 3 participants (unpaid, advance applied, partial contribution)
    - Reimbursements via numbered unresolved-obligation menu (partial + multiple simultaneous settlements!)
    - ALL 4 loan types (lent, borrowed, repayment received, repayment paid)
    - ALL 4 refundable deposit types (paid, received, returned, forfeited)
    - Refund selecting original purchase & individual item from numbered menu!
    """
    paths, reg, cat = sandbox

    # Seed one purchase (2 items) + one advance held (for shared sub participant B) + two shared receivables
    # Actually do ALL of them right through the interactive CLI so 100% is interactive!
    scripted = [
        # 1) Advance received from Nadia (10.00 MYR) for shared subscription
        "3", "6", "2", "6", "n",  # Incoming -> [6] Advance Payment Received
        "2026-12-26", "09:00:00", "Malaysia", "Asia/Kuala_Lumpur", "+08:00", "", "", "", "",
        "Nadia Sub Advance", "", "Cycle 1",
        "1000.00",  # Opening balance
        "Nadia", "10.00",
        "1", "__AUTO_APPROVE__",

        # 2) Shared Subscription with 3 participants:
        #    My share=10, Zain=10 (unpaid), Nadia=10 (apply open advance #1), Sami=10 (partial 4.00 -> 6.00 remaining)
        "3", "6", "1", "4", "n",  # Outgoing -> [4] Shared Subscription
        "2026-12-26", "09:30:00", "Malaysia", "Asia/Kuala_Lumpur", "+08:00", "", "", "", "",
        "Cloud Family Plan", "", "Cycle 1",
        "Cloud Family Plan Dec 2026",
        "11", "3",  # Subscriptions(11) / Cloud Storage(3)
        "10.00",  # My share
        "Zain", "10.00", "1", "y",        # Unpaid expecting reimbursement; add another
        "Nadia", "10.00", "2", "1", "10.00", "", "y",  # Paid in advance -> select adv #1 -> 10.00 -> note "" -> add another
        "Sami", "10.00", "3", "4.00", "n",  # Partial 4.00 already received -> 6.00 owed; done
        "1", "__AUTO_APPROVE__",

        # 3) Simultaneous partial + full reimbursement from Zain & Sami via numbered menu ("1,2")!
        "3", "6", "2", "5", "n",  # Incoming -> [5] Reimbursement Received
        "2026-12-26", "10:00:00", "Malaysia", "Asia/Kuala_Lumpur", "+08:00", "", "", "", "",
        "Zain Partial & Sami Full Reimb", "", "Cycle 1",
        "1,2",        # Select BOTH open obligations simultaneously!
        "6.00", "",   # Partial 6.00 of Zain's 10.00 + optional note
        "6.00", "",   # Full 6.00 of Sami's 6.00 + optional note
        "12.00",      # Total received
        "1", "__AUTO_APPROVE__",

        # 4) Loan Lent (100.00 to Hassan)
        "3", "6", "1", "5", "n",  # Outgoing -> [5] Loan Lent
        "2026-12-26", "11:00:00", "Malaysia", "Asia/Kuala_Lumpur", "+08:00", "", "", "", "",
        "Loan to Hassan", "", "Cycle 1",
        "Hassan", "100.00",
        "1", "__AUTO_APPROVE__",

        # 5) Loan Borrowed (80.00 from Karim)
        "3", "6", "2", "7", "n",  # Incoming -> [7] Loan Borrowed
        "2026-12-26", "11:30:00", "Malaysia", "Asia/Kuala_Lumpur", "+08:00", "", "", "", "",
        "Loan from Karim", "", "Cycle 1",
        "Karim", "80.00",
        "1", "__AUTO_APPROVE__",

        # 6) Loan Repayment Received (partial 40.00 from Hassan via menu)
        "3", "6", "2", "8", "n",  # Incoming -> [8] Loan Repayment Received
        "2026-12-26", "12:00:00", "Malaysia", "Asia/Kuala_Lumpur", "+08:00", "", "", "", "",
        "Hassan Repays 40", "", "Cycle 1",
        "1", "40.00", "", "40.00",
        "1", "__AUTO_APPROVE__",

        # 7) Loan Repayment Paid (full 80.00 to Karim via menu)
        "3", "6", "1", "6", "n",  # Outgoing -> [6] Loan Repayment Paid
        "2026-12-26", "12:30:00", "Malaysia", "Asia/Kuala_Lumpur", "+08:00", "", "", "", "",
        "Repaid Karim 80", "", "Cycle 1",
        "1", "80.00", "", "80.00",
        "1", "__AUTO_APPROVE__",

        # 8) Deposit Paid (50.00 to Hotel A)
        "3", "6", "1", "7", "n",  # Outgoing -> [7] Refundable Deposit Paid
        "2026-12-26", "13:00:00", "Malaysia", "Asia/Kuala_Lumpur", "+08:00", "", "", "", "",
        "Hotel A Deposit", "", "Cycle 1",
        "Hotel A", "50.00",
        "1", "__AUTO_APPROVE__",

        # 9) Deposit Received (30.00 from Tenant B)
        "3", "6", "2", "9", "n",  # Incoming -> [9] Refundable Deposit Received
        "2026-12-26", "13:30:00", "Malaysia", "Asia/Kuala_Lumpur", "+08:00", "", "", "", "",
        "Tenant B Key Deposit", "", "Cycle 1",
        "Tenant B", "30.00",
        "1", "__AUTO_APPROVE__",

        # 10) Deposit Returned (incoming: partial 30.00 returned by Hotel A -> 20.00 remaining)
        "3", "6", "2", "10", "n",  # Incoming -> [10] Refundable Deposit Returned
        "2026-12-26", "14:00:00", "Malaysia", "Asia/Kuala_Lumpur", "+08:00", "", "", "", "",
        "Hotel A Partial Deposit Return", "", "Cycle 1",
        "1", "30.00", "", "30.00",
        "1", "__AUTO_APPROVE__",

        # 11) Deposit Forfeited (non-monetary: remaining 20.00 forfeited by Hotel A!)
        "3", "6", "4", "3", "n",  # Non-monetary -> [3] Refundable Deposit Forfeited
        "2026-12-26", "14:30:00", "Malaysia", "Asia/Kuala_Lumpur", "+08:00", "", "", "", "",
        "Hotel A Remainder Forfeited", "", "Cycle 1",
        "1", "20.00", "", "20.00",
        "1", "__AUTO_APPROVE__",

        # 12) Two-item Purchase (Headphones 120 + Cable 30) -> then Partial Refund selecting Item #2 (Cable 30)!
        "3", "6", "1", "1", "1", "n",
        "2026-12-26", "15:00:00", "Malaysia", "Asia/Kuala_Lumpur", "+08:00", "", "", "", "",
        "Electronics Order", "", "Cycle 1",
        "n",
        "Headphones", "10", "1", "120.00", "2", "1", "y",
        "USB-C Cable", "10", "1", "30.00", "2", "1", "n",
        "150.00", "0.00", "150.00", "150.00", "150.00",
        "1", "__AUTO_APPROVE__",

        # 13) Partial Refund selecting original purchase #2 (Electronics Order) and specific item #2 (USB-C Cable)!
        "3", "6", "2", "12", "n",  # Incoming -> [12] Partial Refund Received
        "2026-12-26", "16:00:00", "Malaysia", "Asia/Kuala_Lumpur", "+08:00", "", "", "", "",
        "Refund USB-C Cable", "", "Cycle 1",
        "2",   # Select Electronics Order (#2 in refundable purchase list; #1 is Cloud Family Plan)
        "2",   # Select item #2 (USB-C Cable)
        "30.00",  # Confirmed refund amount
        "1", "__AUTO_APPROVE__",

        "0",
    ]

    rc, out = _run_interactive_script(monkeypatch, paths, scripted)
    assert rc == 0, out[-1500:]

    obs = {o["obligation"].counterparty: o["obligation"] for o in find_all_obligations(paths, reg, only_open=False)}
    assert obs["Nadia"].status == "RESOLVED"
    assert obs["Sami"].status == "RESOLVED"
    assert obs["Zain"].status == "PARTIALLY RESOLVED" and obs["Zain"].remaining_amount == Decimal("4.00")
    assert obs["Hassan"].status == "PARTIALLY RESOLVED" and obs["Hassan"].remaining_amount == Decimal("60.00")
    assert obs["Karim"].status == "RESOLVED"
    assert obs["Hotel A"].status == "FORFEITED" and obs["Hotel A"].remaining_amount == ZERO
    assert obs["Tenant B"].status == "UNRESOLVED"

    # Verify visual connection lines in Column A were drawn (medium borders on Column A!)
    wb = openpyxl.load_workbook(paths.account_workbook("Accounts/Maybank", 2026), data_only=False)
    ws = wb["Cycle 1"]
    has_col_a_connector = any(
        ws.cell(r, 1).border is not None
        and (
            (ws.cell(r, 1).border.left and ws.cell(r, 1).border.left.style == "medium")
            or (ws.cell(r, 1).border.top and ws.cell(r, 1).border.top.style == "medium")
            or (ws.cell(r, 1).border.bottom and ws.cell(r, 1).border.bottom.style == "medium")
        )
        for r in range(7, ws.max_row + 1)
    )
    assert has_col_a_connector, "Expected Column A visual connection lines!"

    # Verify partial refund links back to original Electronics Order Tx!
    mb_txs, _ = parse_canonical_workbook(paths.account_workbook("Accounts/Maybank", 2026), reg.get_account("A006"))
    ref_tx = mb_txs[-1]
    assert ref_tx.transaction_type == "refund_partial"
    assert mb_txs[-2].transaction_id in ref_tx.related_transaction_ids
    assert "USB-C Cable" in ref_tx.items[0].description


# =============================================================================
# SECTION 3: Complete Owner Approval Enforcement
# =============================================================================


def test_r2_s03_complete_approval_binding_freshness_no_bypass_and_replay_block(sandbox):
    paths, reg, cat = sandbox
    mb_raw = paths.account_raw_dir("Accounts/Maybank")
    ev1 = _make_img(mb_raw / "appr_rec.jpg", ["COFFEE 25.00 MYR"])

    base_payload = {
        "account_id": "A006",
        "transaction_type": "purchase",
        "title": "Approved Purchase",
        "local_date": "2026-12-26",
        "local_time": "10:00:00",
        "local_timezone": "Asia/Kuala_Lumpur",
        "utc_offset": "+08:00",
        "bank_timestamp": "2026-12-26 10:00:02 MYT",
        "bank_timezone": "Asia/Kuala_Lumpur",
        "country": "Malaysia",
        "gps_coordinates": "3.1390, 101.6869",
        "location_name": "KL Sentral",
        "income_cycle": "Cycle 1",
        "opening_balance": "500.00",
        "receipt_subtotal": "23.58",
        "receipt_tax_total": "1.42",
        "receipt_final_total": "25.00",
        "bank_deduction": "25.00",
        "verified_total": "25.00",
        "items": [
            {
                "description": "Roast Beans",
                "category": "Dining",
                "subcategory": "Cafés",
                "pre_tax_price": "23.58",
                "tax_amount": "1.42",
                "tax_mode": "exclusive",
                "final_price": "25.00",
            }
        ],
        "evidence_files": [{"path": str(ev1), "evidence_type": "Receipt"}],
    }

    # 1) Unverified commit_approved=True Boolean WITHOUT commit_approval_id MUST BE REJECTED!
    tx_raw, evs_raw, _, _, opts_raw = tx_module.build_transaction_from_payload(paths, reg, base_payload)
    with pytest.raises(PermissionError, match="commit_approval_id"):
        commit_transaction(
            paths,
            reg,
            cat,
            tx_raw,
            evs_raw,
            commit_approved=True,
            commit_approval_id=None,
            opening_balance_if_uninitialized=opts_raw["opening_balance"],
        )

    # 2) Prepare & approve full operation -> test tampering with EVERY financial/metadata field!
    prop, appr = _prepare_and_approve(paths, reg, cat, base_payload)

    def _mutated_tx(mutate_fn):
        p2 = json.loads(json.dumps(prop["payload"]))
        mutate_fn(p2)
        return tx_module.build_transaction_from_payload(paths, reg, p2)

    tamper_cases = [
        ("category", lambda p: p["items"][0].update({"category": "Basic Needs", "subcategory": "Groceries"})),
        ("item_price", lambda p: p["items"][0].update({"pre_tax_price": "24.00", "final_price": "25.42"})),
        ("gps", lambda p: p.update({"gps_coordinates": "3.0000, 101.0000"})),
        ("location_name", lambda p: p.update({"location_name": "Tampered Mall"})),
        ("local_timezone", lambda p: p.update({"local_timezone": "Asia/Riyadh"})),
        ("bank_timestamp", lambda p: p.update({"bank_timestamp": "2026-12-26 11:00:00 MYT"})),
        ("bank_timezone", lambda p: p.update({"bank_timezone": "UTC"})),
        ("country", lambda p: p.update({"country": "Singapore"})),
        ("local_time", lambda p: p.update({"local_time": "10:05:00"})),
        ("income_cycle", lambda p: p.update({"income_cycle": "Cycle 2"})),
        ("obligations", lambda p: p.update({"obligations": [{"obligation_type": "treat", "counterparty": "X", "original_amount": "25.00"}]})),
    ]
    for label, fn in tamper_cases:
        t_tx, t_ev, t_cp, t_st, t_op = _mutated_tx(fn)
        with pytest.raises(PermissionError, match="APPROVAL INVALIDATED"):
            verify_commit_approval(
                paths,
                appr["approval_id"],
                registry=reg,
                tx=t_tx,
                source_evidence_files=t_ev,
                counterparty_tx=t_cp,
                settlement_targets=t_st,
                opening_balance_if_uninitialized=t_op["opening_balance"],
            )

    # Also test evidence file bytes modification after approval!
    orig_ev_bytes = ev1.read_bytes()
    ev1.write_bytes(orig_ev_bytes + b"\x01")
    t_tx, t_ev, _, _, t_op = tx_module.build_transaction_from_payload(paths, reg, prop["payload"])
    with pytest.raises(PermissionError, match="APPROVAL INVALIDATED"):
        verify_commit_approval(
            paths, appr["approval_id"], registry=reg, tx=t_tx, source_evidence_files=t_ev,
            opening_balance_if_uninitialized=t_op["opening_balance"],
        )
    ev1.write_bytes(orig_ev_bytes)

    # 3) Canonical state drift between review and commit -> INVALIDATED inside ExecutionLock!
    # Build the approved transaction BEFORE the intervening commit so its operation digest matches,
    # then mutate canonical state via another transaction and verify canonical-state freshness rejects it!
    t_tx_pre_drift, t_ev_pre_drift, _, _, t_op_pre_drift = tx_module.build_transaction_from_payload(
        paths, reg, prop["payload"]
    )
    _commit_approved(
        paths,
        reg,
        cat,
        {
            "account_id": "A006",
            "transaction_type": "purchase",
            "title": "Intervening Tx Changing Balance",
            "local_date": "2026-12-26",
            "local_time": "09:30:00",
            "country": "Malaysia",
            "income_cycle": "Cycle 1",
            "opening_balance": "500.00",
            "items": [{"description": "Juice", "category": "Basic Needs", "subcategory": "Groceries", "pre_tax_price": "10.00", "tax_amount": "0.00", "final_price": "10.00"}],
        },
    )
    with pytest.raises(PermissionError, match="APPROVAL INVALIDATED.*Canonical account balances"):
        commit_transaction(
            paths,
            reg,
            cat,
            t_tx_pre_drift,
            t_ev_pre_drift,
            commit_approval_id=appr["approval_id"],
            opening_balance_if_uninitialized=t_op_pre_drift["opening_balance"],
        )

    # 4) Interruption AFTER commitment & Master sync BEFORE approval consumption -> replay BLOCKED!
    prop_crash, appr_crash = _prepare_and_approve(
        paths,
        reg,
        cat,
        {
            "account_id": "A006",
            "transaction_type": "purchase",
            "title": "Crash Before Consume",
            "local_date": "2026-12-26",
            "local_time": "11:00:00",
            "country": "Malaysia",
            "income_cycle": "Cycle 1",
            "items": [{"description": "Milk", "category": "Basic Needs", "subcategory": "Groceries", "pre_tax_price": "8.00", "tax_amount": "0.00", "final_price": "8.00"}],
        },
    )
    with pytest.raises(InterruptedError):
        tx_c, ev_c, cp_c, st_c, op_c = tx_module.build_transaction_from_payload(paths, reg, prop_crash["payload"])
        commit_transaction(
            paths,
            reg,
            cat,
            tx_c,
            ev_c,
            commit_approval_id=appr_crash["approval_id"],
            simulate_interrupt_at_stage="SYNCHRONIZED",
        )
    # Even BEFORE recovery cleans up the checkpoint, replaying `appr_crash` MUST BE BLOCKED!
    tx_replay, ev_replay, _, _, _ = tx_module.build_transaction_from_payload(paths, reg, prop_crash["payload"])
    with pytest.raises(PermissionError, match="REPLAY BLOCKED|already committed"):
        verify_commit_approval(paths, appr_crash["approval_id"], registry=reg, tx=tx_replay, source_evidence_files=ev_replay)


# =============================================================================
# SECTION 4: Strengthen Transfer Validation
# =============================================================================


def test_r2_s04_mandatory_counterparty_conservation_and_master_guard(sandbox):
    paths, reg, cat = sandbox

    # 1) Missing counterparty leg on ALL 4 transfer types -> REJECTED!
    for tr_type in ("internal_transfer", "cash_withdrawal", "cash_deposit", "currency_exchange"):
        src_acc = "A010" if tr_type == "cash_deposit" else "A006"
        with pytest.raises(ValueError, match="counterparty transaction leg"):
            _commit_approved(
                paths,
                reg,
                cat,
                {
                    "account_id": src_acc,
                    "transaction_type": tr_type,
                    "title": f"Orphan {tr_type}",
                    "local_date": "2026-12-26",
                    "local_time": "10:00:00",
                    "country": "Malaysia",
                    "income_cycle": "Cycle 1",
                    "opening_balance": "500.00",
                    "items": [{"description": "Orphan leg", "category": "Transfers", "subcategory": "Internal Transfer", "pre_tax_price": "100.00", "tax_amount": "0.00", "final_price": "100.00"}],
                },
            )

    # 2) Same source & destination account -> REJECTED!
    with pytest.raises(ValueError, match="must be different"):
        _commit_approved(
            paths,
            reg,
            cat,
            {
                "account_id": "A006",
                "counterparty_account_id": "A006",
                "transaction_type": "internal_transfer",
                "title": "Self Transfer",
                "local_date": "2026-12-26",
                "local_time": "10:00:00",
                "country": "Malaysia",
                "income_cycle": "Cycle 1",
                "opening_balance": "500.00",
                "counterparty_opening_balance": "500.00",
                "items": [{"description": "Self", "category": "Transfers", "subcategory": "Internal Transfer", "pre_tax_price": "100.00", "tax_amount": "0.00", "final_price": "100.00"}],
            },
        )

    # 3) Conservation of money violation on same-currency transfer (100 MYR out -> 50 MYR in) -> REJECTED!
    with pytest.raises(ValueError, match="(?i)conservation of money"):
        _commit_approved(
            paths,
            reg,
            cat,
            {
                "account_id": "A006",
                "counterparty_account_id": "A007",
                "transaction_type": "internal_transfer",
                "title": "Non-Conserving Transfer",
                "local_date": "2026-12-26",
                "local_time": "10:00:00",
                "country": "Malaysia",
                "income_cycle": "Cycle 1",
                "opening_balance": "500.00",
                "counterparty_opening_balance": "100.00",
                "verified_total": "100.00",
                "counterparty_amount": "50.00",
                "items": [{"description": "Bad amount", "category": "Transfers", "subcategory": "Internal Transfer", "pre_tax_price": "100.00", "tax_amount": "0.00", "final_price": "100.00"}],
            },
        )

    # 4) Wrong flow direction (both outgoing) & wrong account type (cash_withdrawal into bank) -> REJECTED!
    with pytest.raises(ValueError, match="exactly one 'outgoing' leg and one 'incoming' leg"):
        _commit_approved(
            paths,
            reg,
            cat,
            {
                "account_id": "A006",
                "counterparty_account_id": "A007",
                "counterparty_flow_direction": "outgoing",
                "transaction_type": "internal_transfer",
                "title": "Both Outgoing",
                "local_date": "2026-12-26",
                "local_time": "10:00:00",
                "country": "Malaysia",
                "income_cycle": "Cycle 1",
                "opening_balance": "500.00",
                "counterparty_opening_balance": "100.00",
                "items": [{"description": "Both out", "category": "Transfers", "subcategory": "Internal Transfer", "pre_tax_price": "50.00", "tax_amount": "0.00", "final_price": "50.00"}],
            },
        )
    with pytest.raises(ValueError, match="Physical Cash"):
        _commit_approved(
            paths,
            reg,
            cat,
            {
                "account_id": "A006",
                "counterparty_account_id": "A007",
                "transaction_type": "cash_withdrawal",
                "title": "ATM to E-Wallet Invalid",
                "local_date": "2026-12-26",
                "local_time": "10:00:00",
                "country": "Malaysia",
                "income_cycle": "Cycle 1",
                "opening_balance": "500.00",
                "counterparty_opening_balance": "100.00",
                "items": [{"description": "Bad ATM", "category": "Transfers", "subcategory": "Cash Withdrawal", "pre_tax_price": "50.00", "tax_amount": "0.00", "final_price": "50.00"}],
            },
        )

    # 5) Inconsistent FX exchange rate on currency_exchange -> REJECTED!
    with pytest.raises(ValueError, match="Exchange rate inconsistency"):
        _commit_approved(
            paths,
            reg,
            cat,
            {
                "account_id": "A004",
                "counterparty_account_id": "A005",
                "transaction_type": "currency_exchange",
                "title": "Bad FX Rate",
                "local_date": "2026-12-26",
                "local_time": "10:00:00",
                "country": "Malaysia",
                "income_cycle": "Cycle 1",
                "opening_balance": "500.00",
                "counterparty_opening_balance": "1000.00",
                "verified_total": "100.00",
                "counterparty_amount": "6200.00",
                "exchange_rate": "50.00",  # 100 * 50 = 5000 != 6200!
                "items": [{"description": "Bad FX", "category": "Transfers", "subcategory": "Currency Exchange", "pre_tax_price": "100.00", "tax_amount": "0.00", "final_price": "100.00"}],
            },
        )

    # 6) Atomic pair rollback: failure AFTER counterparty workbook rolls back BOTH accounts cleanly!
    def _fail_after_cp(step: str) -> None:
        if step == "AFTER_COUNTERPARTY_WB":
            raise InterruptedError("Crash right after counterparty workbook write!")

    with pytest.raises(InterruptedError):
        _commit_approved(
            paths,
            reg,
            cat,
            {
                "account_id": "A006",
                "counterparty_account_id": "A007",
                "transaction_type": "internal_transfer",
                "title": "Atomic Rollback Transfer",
                "local_date": "2026-12-26",
                "local_time": "10:00:00",
                "country": "Malaysia",
                "income_cycle": "Cycle 1",
                "opening_balance": "500.00",
                "counterparty_opening_balance": "100.00",
                "items": [{"description": "Transfer", "category": "Transfers", "subcategory": "Internal Transfer", "pre_tax_price": "100.00", "tax_amount": "0.00", "final_price": "100.00"}],
            },
            on_mutation_step=_fail_after_cp,
        )
    rec = inspect_and_recover_interruption(paths, reg, auto_rollback_incomplete=True)
    assert rec["ok"] and rec["interrupted_found"]
    assert get_latest_account_balance(paths.account_workbook("Accounts/Maybank", 2026))[0] is None
    assert get_latest_account_balance(paths.account_workbook("Accounts/Touch 'n Go", 2026))[0] is None

    # 7) Master sync refuses to consolidate an unrelated purchase + transfer sharing the same ID!
    _write_manual_excel_tx(
        paths.account_workbook("Accounts/Maybank", 2026),
        reg.get_account("A006"),
        tx_id="05",
        tx_type="internal_transfer",
        flow="outgoing",
        cp_acc_id="A007",
    )
    _write_manual_excel_tx(
        paths.account_workbook("Accounts/Touch 'n Go", 2026),
        reg.get_account("A007"),
        tx_id="05",
        tx_type="purchase",
        flow="outgoing",
    )
    with pytest.raises(ValueError, match="duplicate Transaction ID|Invalid shared"):
        synchronize_master_workbook(paths, reg, 2026)


# =============================================================================
# SECTION 5: Complete Transaction Recovery (Cross-Year, Fine-Grained, Rollback Failure, Post-Deletion)
# =============================================================================


def test_r2_s05_complete_recovery_cross_year_fine_grained_and_post_deletion(sandbox):
    paths, reg, cat = sandbox
    mb_raw = paths.account_raw_dir("Accounts/Maybank")
    c2026 = "25 Dec 2026 - 25 Jan 2027"
    c2027 = "26 Jan 2027 - 25 Feb 2027"

    # Seed 3 open 2026 obligations: shared receivable, loan receivable, recoverable deposit!
    r_sh = _commit_approved(
        paths,
        reg,
        cat,
        {
            "account_id": "A006",
            "transaction_type": "shared_payment_i_paid",
            "title": "2026 Shared Dinner",
            "local_date": "2026-12-26",
            "local_time": "19:00:00",
            "country": "Malaysia",
            "income_cycle": c2026,
            "opening_balance": "1000.00",
            "items": [{"description": "Friend Dinner", "category": "Shared Payments", "subcategory": "Advance", "pre_tax_price": "50.00", "tax_amount": "0.00", "final_price": "50.00"}],
            "obligations": [{"obligation_id": "OB-SH-26", "obligation_type": "receivable_shared", "counterparty": "Ali", "original_amount": "50.00"}],
        },
    )
    r_ln = _commit_approved(
        paths,
        reg,
        cat,
        {
            "account_id": "A006",
            "transaction_type": "loan_lent",
            "title": "2026 Loan to Omar",
            "local_date": "2026-12-27",
            "local_time": "10:00:00",
            "country": "Malaysia",
            "income_cycle": c2026,
            "items": [{"description": "Loan", "category": "Loans", "subcategory": "Lent", "pre_tax_price": "100.00", "tax_amount": "0.00", "final_price": "100.00"}],
            "obligations": [{"obligation_id": "OB-LN-26", "obligation_type": "loan_receivable", "counterparty": "Omar", "original_amount": "100.00"}],
        },
    )
    r_dp = _commit_approved(
        paths,
        reg,
        cat,
        {
            "account_id": "A006",
            "transaction_type": "deposit_paid",
            "title": "2026 Room Deposit",
            "local_date": "2026-12-28",
            "local_time": "10:00:00",
            "country": "Malaysia",
            "income_cycle": c2026,
            "items": [{"description": "Deposit", "category": "Refundable Deposits", "subcategory": "Deposit Paid", "pre_tax_price": "200.00", "tax_amount": "0.00", "final_price": "200.00"}],
            "obligations": [{"obligation_id": "OB-DP-26", "obligation_type": "deposit_recoverable", "counterparty": "Landlord", "original_amount": "200.00"}],
        },
    )

    # Record baseline SHA-256 of 2026 Account WB, 2026 Master WB, and 2026 JSONs!
    mb_2026_path = paths.account_workbook("Accounts/Maybank", 2026)
    master_2026_path = paths.master_workbook(2026)
    pre_mb26_sha = sha256_file(mb_2026_path)
    pre_m26_sha = sha256_file(master_2026_path)
    pre_reg_sha = sha256_file(paths.account_registry)

    # 1) Cross-year 2027 reimbursement failing AFTER updating 2026 Master workbook!
    #    Proves prior-year Master workbook 2026.xlsx is snapshotted & restored BYTE-FOR-BYTE!
    ev_2027 = _make_img(mb_raw / "reimb_2027.png", ["REIMB 50 MYR"])
    with pytest.raises(InterruptedError):
        _commit_approved(
            paths,
            reg,
            cat,
            {
                "account_id": "A006",
                "transaction_type": "shared_payment_reimbursement",
                "title": "2027 Cross-Year Reimbursement",
                "local_date": "2027-01-27",
                "local_time": "10:00:00",
                "country": "Malaysia",
                "income_cycle": c2027,
                "opening_balance": "650.00",
                "items": [{"description": "Ali Reimb", "category": "Shared Payments", "subcategory": "Reimbursement", "pre_tax_price": "50.00", "tax_amount": "0.00", "final_price": "50.00"}],
                "settlement_targets": [{"original_tx_id": r_sh["transaction_id"], "obligation_id": "OB-SH-26", "amount": "50.00"}],
                "evidence_files": [{"path": str(ev_2027), "evidence_type": "BankScreenshot"}],
            },
            on_mutation_step=lambda step: (_ for _ in ()).throw(InterruptedError("Crash after 2026 Master!"))
            if step == "AFTER_MASTER_SYNC_2026"
            else None,
        )
    # 2026 Master WAS modified before the crash!
    assert sha256_file(master_2026_path) != pre_m26_sha
    rec_cy = inspect_and_recover_interruption(paths, reg, auto_rollback_incomplete=True)
    assert rec_cy["ok"]
    assert sha256_file(mb_2026_path) == pre_mb26_sha
    assert sha256_file(master_2026_path) == pre_m26_sha, "2026 Master MUST be restored byte-for-byte!"

    # 2) Failure AFTER publishing HTML proof BEFORE updating stage -> planned registration cleans up orphan HTML!
    ev_html_win = _make_img(mb_raw / "html_window.jpg", ["HTML WINDOW"])
    with pytest.raises(InterruptedError):
        _commit_approved(
            paths,
            reg,
            cat,
            {
                "account_id": "A006",
                "transaction_type": "loan_repayment_received",
                "title": "2027 Cross-Year Loan Repay Interrupt HTML",
                "local_date": "2027-01-28",
                "local_time": "10:00:00",
                "country": "Malaysia",
                "income_cycle": c2027,
                "opening_balance": "650.00",
                "items": [{"description": "Omar Repay", "category": "Loans", "subcategory": "Repayment", "pre_tax_price": "100.00", "tax_amount": "0.00", "final_price": "100.00"}],
                "settlement_targets": [{"original_tx_id": r_ln["transaction_id"], "obligation_id": "OB-LN-26", "amount": "100.00"}],
                "evidence_files": [{"path": str(ev_html_win), "evidence_type": "Receipt"}],
            },
            on_mutation_step=lambda step: (_ for _ in ()).throw(InterruptedError("Crash after HTML publish!"))
            if step == "AFTER_HTML_PUBLISH_BEFORE_STAGE"
            else None,
        )
    ev_dir_2027 = paths.account_evidence_dir("Accounts/Maybank", 2027)
    assert list(ev_dir_2027.glob("*.html")), "HTML proof should exist on disk right after simulated crash"
    rec_html = inspect_and_recover_interruption(paths, reg, auto_rollback_incomplete=True)
    assert rec_html["ok"]
    assert list(ev_dir_2027.glob("*.html")) == [], "Planned-file registration MUST delete orphan HTML on rollback!"

    # 3) Failure DURING rollback itself + SECOND interruption while recovering the first!
    with pytest.raises(InterruptedError):
        _commit_approved(
            paths,
            reg,
            cat,
            {
                "account_id": "A006",
                "transaction_type": "deposit_returned",
                "title": "2027 Cross-Year Deposit Return",
                "local_date": "2027-01-29",
                "local_time": "10:00:00",
                "country": "Malaysia",
                "income_cycle": c2027,
                "opening_balance": "650.00",
                "items": [{"description": "Deposit Returned", "category": "Refundable Deposits", "subcategory": "Deposit Returned", "pre_tax_price": "200.00", "tax_amount": "0.00", "final_price": "200.00"}],
                "settlement_targets": [{"original_tx_id": r_dp["transaction_id"], "obligation_id": "OB-DP-26", "amount": "200.00"}],
            },
            on_mutation_step=lambda step: (_ for _ in ()).throw(InterruptedError("Crash after primary JSON!"))
            if step == "AFTER_PRIMARY_JSON"
            else None,
        )
    cps = list_pending_checkpoints(paths)
    assert len(cps) == 1
    cp_path = paths.resolve_relative(cps[0]["_checkpoint_file_rel"])

    # First rollback attempt fails midway through restoration!
    restore_calls = [0]

    def _fail_mid_rollback(step_label: str) -> None:
        if step_label.startswith("BEFORE_RESTORE:"):
            restore_calls[0] += 1
            if restore_calls[0] == 2:
                raise RuntimeError("Simulated power loss DURING rollback!")

    rb1 = rollback_from_checkpoint(paths, cp_path, on_restore_step=_fail_mid_rollback)
    assert rb1["ok"] is False and rb1["recovery_files_retained"] is True
    assert cp_path.exists(), "Checkpoint & snapshots MUST remain intact after failed rollback!"
    assert json.loads(cp_path.read_text(encoding="utf-8")).get("rollback_in_progress") is True

    # Simulate a SECOND interruption (InterruptedError) while recovering the first!
    with pytest.raises(InterruptedError):
        rollback_from_checkpoint(
            paths,
            cp_path,
            on_restore_step=lambda lbl: (_ for _ in ()).throw(InterruptedError("Second interruption!"))
            if lbl.startswith("BEFORE_RESTORE:")
            else None,
        )
    assert cp_path.exists()

    # Final recovery attempt finishes cleanly, verifies restored SHA-256, and removes temp artifacts!
    rb2 = rollback_from_checkpoint(paths, cp_path)
    assert rb2["ok"] is True and rb2["restored_state_verified"] is True
    assert not cp_path.exists()
    assert sha256_file(mb_2026_path) == pre_mb26_sha
    assert sha256_file(master_2026_path) == pre_m26_sha

    # 4) Once irreversible raw deletion has begun -> NEVER roll back financial records (prefer forward-recovery)!
    ev_fwd = _make_img(mb_raw / "fwd_rec.jpg", ["FWD 15.00 MYR"])
    prop_fwd, appr_fwd = _prepare_and_approve(
        paths,
        reg,
        cat,
        {
            "account_id": "A006",
            "transaction_type": "purchase",
            "title": "Post-Deletion Forward Recovery",
            "local_date": "2026-12-29",
            "local_time": "10:00:00",
            "country": "Malaysia",
            "income_cycle": c2026,
            "items": [{"description": "Snack", "category": "Basic Needs", "subcategory": "Groceries", "pre_tax_price": "15.00", "tax_amount": "0.00", "final_price": "15.00"}],
            "evidence_files": [{"path": str(ev_fwd), "evidence_type": "Receipt"}],
        },
    )
    tx_f, ev_f, _, _, _ = tx_module.build_transaction_from_payload(paths, reg, prop_fwd["payload"])
    with pytest.raises(InterruptedError):
        commit_transaction(
            paths, reg, cat, tx_f, ev_f, commit_approval_id=appr_fwd["approval_id"],
            simulate_interrupt_at_stage="SYNCHRONIZED",
        )
    cp_fwd_path = paths.resolve_relative(list_pending_checkpoints(paths)[0]["_checkpoint_file_rel"])
    cp_fwd = json.loads(cp_fwd_path.read_text(encoding="utf-8"))
    # Simulate irreversible deletion of original raw file!
    ev_fwd.unlink()
    cp_fwd["deleted_raw_files"] = [paths.to_relative_posix(ev_fwd)]
    cp_fwd["stage"] = "DELETING_RAW"
    cp_fwd_path.write_text(json.dumps(cp_fwd, indent=2), encoding="utf-8")

    # Direct rollback MUST REFUSE (no orphaned HTML proof!)
    rb_refused = rollback_from_checkpoint(paths, cp_fwd_path)
    assert rb_refused["ok"] is False and rb_refused["rollback_refused_post_deletion"] is True
    assert paths.resolve_relative(cp_fwd["html_proof_rel_path"]).exists()

    # Recovery engine performs safe FORWARD-RECOVERY (consumes approval, verifies records, cleans up checkpoint)!
    fwd_res = inspect_and_recover_interruption(paths, reg, auto_rollback_incomplete=True)
    assert fwd_res["ok"] is True
    assert fwd_res["reports"][0]["action_result"]["action"] == "forward_recovery_completed_preserving_finalized_evidence"
    assert fwd_res["reports"][0]["action_result"]["approval_replay_blocked"] is True
    assert paths.resolve_relative(cp_fwd["html_proof_rel_path"]).exists()
    assert get_latest_account_balance(mb_2026_path)[0] == Decimal("635.00")


# =============================================================================
# SECTION 6: Correct Delayed Evidence Deletion Recovery (Cleanup Journal)
# =============================================================================


def test_r2_s06_journaled_delayed_cleanup_power_loss_tamper_and_missing_json(sandbox):
    paths, reg, cat = sandbox
    mb_raw = paths.account_raw_dir("Accounts/Maybank")
    f1 = _make_img(mb_raw / "raw_1.jpg", ["RECEIPT 1"])
    f2 = _make_img(mb_raw / "raw_2.png", ["BANK 2"])
    f3 = _make_img(mb_raw / "raw_3.png", ["SMS 3"])

    res = _commit_approved(
        paths,
        reg,
        cat,
        {
            "account_id": "A006",
            "transaction_type": "purchase",
            "title": "Three-Evidence Delayed Cleanup",
            "local_date": "2026-12-26",
            "local_time": "10:00:00",
            "country": "Malaysia",
            "income_cycle": "Cycle 1",
            "opening_balance": "500.00",
            "items": [{"description": "Groceries", "category": "Basic Needs", "subcategory": "Groceries", "pre_tax_price": "40.00", "tax_amount": "0.00", "final_price": "40.00"}],
            "evidence_files": [
                {"path": str(f1), "evidence_type": "Receipt"},
                {"path": str(f2), "evidence_type": "BankScreenshot"},
                {"path": str(f3), "evidence_type": "SMS"},
            ],
        },
    )
    tx_id = res["transaction_id"]
    html_rel = res["html_proof"]
    html_path = paths.resolve_relative(html_rel)
    html_sha_before = sha256_file(html_path)
    ext_backup = paths.root.parent / f"{paths.root.name}_ext_backup"
    ext_html = ext_backup / html_rel
    ext_html.parent.mkdir(parents=True, exist_ok=True)
    shutil.copy2(html_path, ext_html)
    reg.set_state("External Backup Root", str(ext_backup))
    wb_sha_before = sha256_file(paths.account_workbook("Accounts/Maybank", 2026))
    raw_hashes = {paths.to_relative_posix(p): sha256_file(p) for p in (f1, f2, f3)}

    # 1) Negative test: independently supplied HTML path with matching bytes NOT belonging to canonical tx -> REJECTED!
    decoy_html = paths.temporary_dir / "decoy_copy.html"
    shutil.copy2(html_path, decoy_html)
    decoy_appr = record_owner_deletion_approval(
        paths,
        transaction_id=tx_id,
        account_id="A006",
        html_proof_relative_path=paths.to_relative_posix(decoy_html),
        html_proof_sha256=html_sha_before,
        raw_file_hashes=raw_hashes,
        owner_confirmation_text=f"DELETE {html_sha_before[:8].upper()}",
        interactive_confirmed=True,
    )
    with pytest.raises((ValueError, PermissionError), match="does NOT match canonical|HTML OWNERSHIP MISMATCH"):
        delete_approved_raw_evidence(
            paths, reg, transaction_id=tx_id, account_id="A006", approval_id=decoy_appr["approval_id"]
        )
    decoy_html.unlink()

    # 2) Approve all 3 raw files, delete 1st, simulate power loss!
    del_appr = record_owner_deletion_approval(
        paths,
        transaction_id=tx_id,
        account_id="A006",
        html_proof_relative_path=html_rel,
        html_proof_sha256=html_sha_before,
        raw_file_hashes=raw_hashes,
        owner_confirmation_text=f"DELETE {html_sha_before[:8].upper()}",
        interactive_confirmed=True,
    )
    with pytest.raises(InterruptedError, match="Simulated power loss"):
        delete_approved_raw_evidence(
            paths,
            reg,
            transaction_id=tx_id,
            account_id="A006",
            approval_id=del_appr["approval_id"],
            simulate_interrupt_after_count=1,
        )

    # Verify exactly 1 deleted, 2 remaining, persistent cleanup journal exists & classifies accurately!
    assert sum(1 for p in (f1, f2, f3) if not p.exists()) == 1
    assert sum(1 for p in (f1, f2, f3) if p.exists()) == 2
    pending = list_pending_cleanup_journals(paths)
    assert len(pending) == 1
    jp = paths.resolve_relative(pending[0]["_journal_rel"])
    insp = inspect_cleanup_journal_state(paths, reg, jp)
    assert len(insp["already_deleted"]) == 1
    assert len(insp["present_unchanged"]) == 2
    assert insp["html_changed"] is False

    # 3) File substitution test on 2nd file -> detected as present_changed & aborts!
    f2_orig_bytes = f2.read_bytes()
    f2.write_bytes(f2_orig_bytes + b"SUBSTITUTED")
    insp_sub = inspect_cleanup_journal_state(paths, reg, jp)
    assert len(insp_sub["present_changed"]) == 1
    with pytest.raises((ValueError, CleanupRecoveryAnomalyError), match="changed after approval"):
        resume_evidence_cleanup(paths, reg, jp)
    assert f2.exists()
    f2.write_bytes(f2_orig_bytes)

    # 4) Changed HTML proof test -> detected as html_changed & aborts!
    orig_html_bytes = html_path.read_bytes()
    html_path.write_bytes(orig_html_bytes + b"<!-- tamper -->")
    insp_html = inspect_cleanup_journal_state(paths, reg, jp)
    assert insp_html["html_changed"] is True
    with pytest.raises((ValueError, RuntimeError, CleanupRecoveryAnomalyError), match="(?i)html"):
        resume_evidence_cleanup(paths, reg, jp)
    html_path.write_bytes(orig_html_bytes)

    # 5) Concurrent change right before unlink() inside ExecutionLock -> aborts cleanly!
    mutated_once = [False]

    def _mutate_before_unlink(rel_p: str, target_p: Path) -> None:
        if not mutated_once[0]:
            mutated_once[0] = True
            target_p.write_bytes(target_p.read_bytes() + b"RACE")

    f2_saved = f2.read_bytes()
    f3_saved = f3.read_bytes()
    with pytest.raises((ValueError, CleanupRecoveryAnomalyError), match="modified immediately prior|changed"):
        resume_evidence_cleanup(paths, reg, jp, on_before_unlink=_mutate_before_unlink)
    # Restore bytes before next test
    if f2.exists():
        f2.write_bytes(f2_saved)
    if f3.exists():
        f3.write_bytes(f3_saved)

    # 6) Delete derived JSON sidecar BEFORE resuming cleanup -> MUST reconcile JSON from Excel+HTML first!
    tx_json_path = paths.resolve_relative(res["json_record"])
    tx_json_path.unlink()
    assert not tx_json_path.exists()

    resumed = resume_evidence_cleanup(paths, reg, jp)
    assert resumed["ok"] is True
    assert resumed["json_reconciled_before_cleanup"] is True
    assert not f1.exists() and not f2.exists() and not f3.exists()
    assert tx_json_path.exists()

    # Verify JSON deletion audit records ALL 3 files, HTML unchanged, Excel accounting records unchanged!
    j_data = json.loads(tx_json_path.read_text(encoding="utf-8"))
    assert len(j_data["owner_approval"]["deleted_raw_audit"]) == 3
    assert len(j_data["owner_approval"]["deleted_raw_files"]) == 3
    assert sha256_file(html_path) == html_sha_before
    assert sha256_file(paths.account_workbook("Accounts/Maybank", 2026)) == wb_sha_before
    assert list_pending_cleanup_journals(paths) == []

    # 7) Idempotent re-run does NOT error or recommit!
    idem = delete_approved_raw_evidence(
        paths, reg, transaction_id=tx_id, account_id="A006", approval_id=del_appr["approval_id"]
    )
    assert idem["ok"] is True and idem["already_completed"] is True


# =============================================================================
# SECTION 7: Complete Read-Only Integrity Verification
# =============================================================================


def test_r2_s07_complete_readonly_verification_catches_every_corruption(sandbox):
    paths, reg, cat = sandbox
    mb_raw = paths.account_raw_dir("Accounts/Maybank")
    ev1 = _make_img(mb_raw / "v1.jpg", ["REC 1"])
    ev2 = _make_img(mb_raw / "v2.jpg", ["REC 2"])

    r1 = _commit_approved(
        paths,
        reg,
        cat,
        {
            "account_id": "A006",
            "transaction_type": "shared_payment_i_paid",
            "title": "Verified Shared Tx 01",
            "local_date": "2026-12-26",
            "local_time": "10:00:00",
            "local_timezone": "Asia/Kuala_Lumpur",
            "utc_offset": "+08:00",
            "country": "Malaysia",
            "income_cycle": "Cycle 1",
            "opening_balance": "1000.00",
            "receipt_subtotal": "50.00",
            "receipt_tax_total": "3.00",
            "receipt_final_total": "53.00",
            "bank_deduction": "53.00",
            "items": [
                {"description": "My Dish", "category": "Dining", "subcategory": "Restaurants", "pre_tax_price": "25.00", "tax_amount": "1.50", "tax_mode": "exclusive", "final_price": "26.50"},
                {"description": "Friend Dish", "category": "Shared Payments", "subcategory": "Advance", "pre_tax_price": "25.00", "tax_amount": "1.50", "tax_mode": "exclusive", "final_price": "26.50"},
            ],
            "obligations": [{"obligation_id": "OB-V-01", "obligation_type": "receivable_shared", "counterparty": "Zaid", "original_amount": "26.50"}],
            "evidence_files": [{"path": str(ev1), "evidence_type": "Receipt"}],
        },
    )
    r2 = _commit_approved(
        paths,
        reg,
        cat,
        {
            "account_id": "A006",
            "transaction_type": "purchase",
            "title": "Verified Tx 02",
            "local_date": "2026-12-26",
            "local_time": "12:00:00",
            "local_timezone": "Asia/Kuala_Lumpur",
            "utc_offset": "+08:00",
            "country": "Malaysia",
            "income_cycle": "Cycle 1",
            "items": [{"description": "Tea", "category": "Basic Needs", "subcategory": "Groceries", "pre_tax_price": "10.00", "tax_amount": "0.00", "tax_mode": "exempt", "final_price": "10.00"}],
            "evidence_files": [{"path": str(ev2), "evidence_type": "Receipt"}],
        },
    )

    mb_wb_path = paths.account_workbook("Accounts/Maybank", 2026)
    master_wb_path = paths.master_workbook(2026)
    j1_path = paths.resolve_relative(r1["json_record"])
    h1_path = paths.resolve_relative(r1["html_proof"])
    h2_path = paths.resolve_relative(r2["html_proof"])

    # 0) Clean baseline verify is OK AND strictly READ-ONLY (zero hash or mtime modifications!)
    tracked = [mb_wb_path, master_wb_path, j1_path, h1_path, paths.account_registry]
    before_state = {p: (sha256_file(p), p.stat().st_mtime_ns) for p in tracked}
    v_clean = verify_transaction_integrity(paths, reg, r1["transaction_id"], check_master=True)
    assert v_clean["ok"] is True, v_clean["errors"]
    for p, (h, mt) in before_state.items():
        assert sha256_file(p) == h and p.stat().st_mtime_ns == mt, f"verify modified {p}!"

    orig_mb = mb_wb_path.read_bytes()
    orig_master = master_wb_path.read_bytes()
    orig_j1 = j1_path.read_bytes()

    def _restore_all() -> None:
        mb_wb_path.write_bytes(orig_mb)
        master_wb_path.write_bytes(orig_master)
        j1_path.write_bytes(orig_j1)

    # 1) Corrupt Master workbook AMOUNT while keeping Tx ID present -> MUST BE CAUGHT!
    m_wb = openpyxl.load_workbook(master_wb_path, data_only=False)
    m_ws = m_wb["Cycle 1"]
    for r in range(7, m_ws.max_row + 1):
        if str(m_ws.cell(r, 2).value or "").startswith("TRANSACTION 01"):
            m_ws.cell(r, 7, 99.99)
            break
    atomic_save_workbook(m_wb, master_wb_path)
    v_m_amt = verify_transaction_integrity(paths, reg, "01", check_master=True)
    assert v_m_amt["ok"] is False and any("Master" in e for e in v_m_amt["errors"])
    _restore_all()

    # 2) Corrupt Master workbook CATEGORY -> MUST BE CAUGHT!
    m_wb = openpyxl.load_workbook(master_wb_path, data_only=False)
    m_ws = m_wb["Cycle 1"]
    for r in range(7, m_ws.max_row + 1):
        if str(m_ws.cell(r, 2).value or "").strip() == "01.01":
            m_ws.cell(r, 5, "Entertainment")
            break
    atomic_save_workbook(m_wb, master_wb_path)
    v_m_cat = verify_transaction_integrity(paths, reg, "01", check_master=True)
    assert v_m_cat["ok"] is False and any("Master" in e and "category" in e.lower() for e in v_m_cat["errors"])
    _restore_all()

    # 3) Corrupt Master workbook SETTLEMENT STATUS (Column 4 = D) -> MUST BE CAUGHT!
    m_wb = openpyxl.load_workbook(master_wb_path, data_only=False)
    m_ws = m_wb["Cycle 1"]
    for r in range(7, m_ws.max_row + 1):
        if str(m_ws.cell(r, 2).value or "").strip() == "OB-V-01":
            m_ws.cell(r, 4, "RESOLVED")
            break
    atomic_save_workbook(m_wb, master_wb_path)
    v_m_ob = verify_transaction_integrity(paths, reg, "01", check_master=True)
    assert v_m_ob["ok"] is False and any("Master" in e and "obligation" in e.lower() for e in v_m_ob["errors"])
    _restore_all()

    # 4) Corrupt canonical Excel item running balance formula -> MUST BE CAUGHT!
    c_wb = openpyxl.load_workbook(mb_wb_path, data_only=False)
    c_ws = c_wb["Cycle 1"]
    for r in range(7, c_ws.max_row + 1):
        if str(c_ws.cell(r, 2).value or "").strip() == "01.01":
            c_ws.cell(r, 8, "=H8-999")
            break
    atomic_save_workbook(c_wb, mb_wb_path)
    v_run = verify_transaction_integrity(paths, reg, "01", check_master=True)
    assert v_run["ok"] is False
    _restore_all()

    # 5) Corrupt consecutive transaction balance continuity (break Tx 02 Balance Before) -> MUST BE CAUGHT!
    c_wb = openpyxl.load_workbook(mb_wb_path, data_only=False)
    c_ws = c_wb["Cycle 1"]
    for r in range(7, c_ws.max_row + 1):
        if str(c_ws.cell(r, 2).value or "").startswith("TRANSACTION 02"):
            c_ws.cell(r + 1, 8, 500.00)  # Breaks continuity from Tx 01's 947.00!
            break
    atomic_save_workbook(c_wb, mb_wb_path)
    v_cont = verify_transaction_integrity(paths, reg, "02", check_master=True)
    assert v_cont["ok"] is False and any("continuity" in e.lower() or "balance" in e.lower() for e in v_cont["errors"])
    _restore_all()

    # 6) Corrupt Excel proof hyperlink to point to Tx 02's EXISTING HTML proof instead of Tx 01's -> MUST BE CAUGHT!
    c_wb = openpyxl.load_workbook(mb_wb_path, data_only=False)
    c_ws = c_wb["Cycle 1"]
    wrong_rel = paths.relative_hyperlink(mb_wb_path, h2_path)
    for r in range(7, c_ws.max_row + 1):
        if str(c_ws.cell(r, 2).value or "").strip() == "01":
            c_ws.cell(r, 10).hyperlink = wrong_rel
            break
    atomic_save_workbook(c_wb, mb_wb_path)
    v_link = verify_transaction_integrity(paths, reg, "01", check_master=True)
    assert v_link["ok"] is False and any("HTML" in e or "hyperlink" in e.lower() or "belongs" in e.lower() for e in v_link["errors"])
    _restore_all()

    # 7) Corrupt JSON sidecar missing evidence.html_proof_sha256 -> MUST BE CAUGHT!
    j_obj = json.loads(orig_j1.decode("utf-8"))
    j_obj["evidence"]["html_proof_sha256"] = ""
    j1_path.write_text(json.dumps(j_obj, indent=2), encoding="utf-8")
    v_meta = verify_transaction_integrity(paths, reg, "01", check_master=True)
    assert v_meta["ok"] is False and any("html_proof_sha256" in e for e in v_meta["errors"])
    _restore_all()


# =============================================================================
# SECTION 8: Master Synchronization Transactional Safety & Determinism
# =============================================================================


def test_r2_s08_master_sync_rollback_manual_edit_determinism_and_timezone_order(sandbox):
    paths, reg, cat = sandbox
    d360 = reg.get_account("A001")  # Listed FIRST in Account Registry!
    maybank = reg.get_account("A006")  # Listed SIXTH in Account Registry!
    assert d360 and maybank

    c_jan = "25 Dec 2026 - 25 Jan 2027"
    c_feb = "26 Jan 2027 - 25 Feb 2027"

    # Put LATER cycle (c_feb) on A001 (discovered FIRST!) and EARLIER cycle (c_jan) on A006 (discovered LATER!)
    # Plus cross-timezone transactions in c_jan:
    # - Malaysia 2026-12-26 16:00:00 +08:00 == 08:00:00 UTC (EARLIER!)
    # - Saudi Arabia 2026-12-26 12:00:00 +03:00 == 09:00:00 UTC (LATER, even though local 12:00 < 16:00!)
    _commit_approved(
        paths,
        reg,
        cat,
        {
            "account_id": "A006",
            "transaction_type": "purchase",
            "title": "MY Afternoon Earlier UTC",
            "local_date": "2026-12-26",
            "local_time": "16:00:00",
            "local_timezone": "Asia/Kuala_Lumpur",
            "utc_offset": "+08:00",
            "country": "Malaysia",
            "income_cycle": c_jan,
            "opening_balance": "500.00",
            "items": [{"description": "MY Tea", "category": "Basic Needs", "subcategory": "Groceries", "pre_tax_price": "10.00", "tax_amount": "0.00", "final_price": "10.00"}],
        },
    )
    _commit_approved(
        paths,
        reg,
        cat,
        {
            "account_id": "A008",
            "transaction_type": "purchase",
            "title": "KSA Noon Later UTC",
            "local_date": "2026-12-26",
            "local_time": "12:00:00",
            "local_timezone": "Asia/Riyadh",
            "utc_offset": "+03:00",
            "country": "Saudi Arabia",
            "income_cycle": c_jan,
            "opening_balance": "500.00",
            "items": [{"description": "KSA Coffee", "category": "Dining", "subcategory": "Cafés", "pre_tax_price": "15.00", "tax_amount": "0.00", "final_price": "15.00"}],
        },
    )
    # Add unresolved-timezone transaction on A001 in LATER cycle c_feb (discovered first by registry order!)
    _commit_approved(
        paths,
        reg,
        cat,
        {
            "account_id": "A001",
            "transaction_type": "purchase",
            "title": "Cycle 2 Unresolved TZ",
            "local_date": "2026-12-28",
            "local_time": "09:00:00",
            "country": "Saudi Arabia",
            "income_cycle": c_feb,
            "opening_balance": "300.00",
            "items": [{"description": "Bread", "category": "Basic Needs", "subcategory": "Groceries", "pre_tax_price": "5.00", "tax_amount": "0.00", "final_price": "5.00"}],
        },
    )

    sync_a = synchronize_master_workbook(paths, reg, 2026)
    assert sync_a["ok"] is True
    master_p = paths.master_workbook(2026)
    sha_a = sha256_file(master_p)

    # 1) Chronological cycle sheet ordering (c_jan BEFORE c_feb even though A001 had c_feb!)
    m_wb = openpyxl.load_workbook(master_p, data_only=False)
    assert m_wb.sheetnames == [c_jan, c_feb], f"Expected chronological cycles, got {m_wb.sheetnames}"

    # 2) Verified-UTC cross-timezone ordering inside c_jan while displaying original local date/time/country!
    m_parsed, _ = parse_master_workbook(master_p)
    jan_txs = [t for t in m_parsed if t["income_cycle"] == c_jan]
    assert len(jan_txs) == 2
    assert jan_txs[0]["title"] == "MY AFTERNOON EARLIER UTC" and jan_txs[0]["local_time"] == "16:00:00" and jan_txs[0]["country"] == "Malaysia"
    assert jan_txs[1]["title"] == "KSA NOON LATER UTC" and jan_txs[1]["local_time"] == "12:00:00" and jan_txs[1]["country"] == "Saudi Arabia"

    # 3) Unresolved timezone in mixed/multi-tx check: add another tz-less tx to c_jan -> warning without inventing timestamp!
    _commit_approved(
        paths,
        reg,
        cat,
        {
            "account_id": "A007",
            "transaction_type": "purchase",
            "title": "Unresolved TZ Purchase",
            "local_date": "2026-12-26",
            "local_time": "17:00:00",
            "country": "Malaysia",
            "income_cycle": c_jan,
            "opening_balance": "200.00",
            "items": [{"description": "Snack", "category": "Basic Needs", "subcategory": "Groceries", "pre_tax_price": "4.00", "tax_amount": "0.00", "final_price": "4.00"}],
        },
    )
    sync_b = synchronize_master_workbook(paths, reg, 2026)
    assert sync_b["chronology_warnings"], "Expected explicit chronology warning for unresolved timezone!"

    # 4) Determinism: repeated sync produces IDENTICAL financial digest AND byte-for-byte identical Master .xlsx!
    sha_b1 = sha256_file(master_p)
    sync_b2 = synchronize_master_workbook(paths, reg, 2026)
    sha_b2 = sha256_file(master_p)
    assert sync_b["financial_digest"] == sync_b2["financial_digest"]
    assert sha_b1 == sha_b2, "Deterministic Master workbook must have identical SHA-256 across repeated syncs!"

    # 5) Interruption at EVERY mutation boundary rolls back JSONs, Master & Registry cleanly!
    # Delete a JSON sidecar so sync has a JSON write to perform, then interrupt at each boundary!
    mb_ev = paths.account_evidence_dir("Accounts/Maybank", 2026)
    mb_json = find_json_for_tx_id(mb_ev, "01")
    assert mb_json and mb_json.exists()
    orig_json_bytes = mb_json.read_bytes()

    for fail_step in ("AFTER_JSON_WRITE_0", "BEFORE_MASTER_PUBLISH", "AFTER_MASTER_PUBLISH", "BEFORE_REGISTRY_UPDATE"):
        mb_json.unlink(missing_ok=True)
        pre_master_sha = sha256_file(master_p)
        pre_reg_sha = sha256_file(paths.account_registry)
        with pytest.raises(InterruptedError):
            synchronize_master_workbook(
                paths,
                reg,
                2026,
                regenerate_json_from_excel=True,
                on_sync_step=lambda s, target=fail_step: (_ for _ in ()).throw(InterruptedError(f"Fail {s}"))
                if s == target
                else None,
            )
        # Crash leaves sync_master checkpoint -> recovery engine rolls back cleanly!
        rec_sm = inspect_and_recover_interruption(paths, reg, auto_rollback_incomplete=True)
        assert rec_sm["ok"] is True and rec_sm["interrupted_found"] is True
        # Verify atomic rollback left ZERO partially regenerated JSON, unchanged Master & unchanged Registry!
        assert not mb_json.exists(), f"JSON should be rolled back on interruption at {fail_step}!"
        assert sha256_file(master_p) == pre_master_sha
        assert sha256_file(paths.account_registry) == pre_reg_sha
        assert list_pending_checkpoints(paths) == []

    # Also test automatic synchronous rollback on runtime failure (no manual recovery needed!)
    mb_json.unlink(missing_ok=True)
    with pytest.raises(RuntimeError):
        synchronize_master_workbook(
            paths,
            reg,
            2026,
            regenerate_json_from_excel=True,
            on_sync_step=lambda s: (_ for _ in ()).throw(RuntimeError("Disk error after JSON write"))
            if s == "AFTER_JSON_WRITE_0"
            else None,
        )
    assert not mb_json.exists() and list_pending_checkpoints(paths) == []

    mb_json.write_bytes(orig_json_bytes)

    # 6) Manual Master edit guard + explicit owner-approved resolution!
    m_edit = openpyxl.load_workbook(master_p)
    m_edit.active["K1"] = "MANUAL EDIT TEST"
    m_edit.save(master_p)
    tampered_sha = sha256_file(master_p)
    with pytest.raises(ManualMasterEditError):
        synchronize_master_workbook(paths, reg, 2026)

    m_appr = record_owner_master_overwrite_approval(
        paths,
        year=2026,
        current_master_sha256=tampered_sha,
        expected_master_sha256=reg.get_master_sync_hashes()["2026"],
        owner_confirmation_text=f"OVERWRITE MASTER 2026 {tampered_sha[:8].upper()}",
        interactive_confirmed=True,
    )
    sync_resolved = synchronize_master_workbook(
        paths, reg, 2026, master_overwrite_approval_id=m_appr["approval_id"]
    )
    assert sync_resolved["ok"] is True
    assert sha256_file(master_p) == sha_b2


# =============================================================================
# SECTION 9: Account Lifecycle Reconciliation & Path-Escape Safety
# =============================================================================


def test_r2_s09_account_closing_reconciliation_replacement_path_guard_and_rollback(sandbox):
    paths, reg, cat = sandbox
    mb_raw = paths.account_raw_dir("Accounts/Maybank")

    # 1) Path-escape / traversal guard on institution, account name, and relative_folder!
    for bad_kw in (
        {"institution": "../EscapeBank", "account_name": "Main", "currency": "MYR"},
        {"institution": "GoodBank", "account_name": "Sub/Escape", "currency": "MYR"},
        {"institution": "GoodBank", "account_name": "Main", "currency": "MYR", "relative_folder": "Accounts/../Outside"},
        {"institution": "GoodBank", "account_name": "Main", "currency": "MYR", "relative_folder": "OtherDir/Bank"},
    ):
        with pytest.raises(ValueError):
            reg.add_account(**bad_kw, approved=True)

    # 2) Simulated failure during folder provisioning & registry save rolls back cleanly!
    pre_reg_sha = sha256_file(paths.account_registry)
    for stage in ("AFTER_PROVISION_BEFORE_REGISTRY", "AFTER_REGISTRY_SAVE"):
        with pytest.raises(RuntimeError):
            reg.add_account(
                "RollbackBank",
                "Main",
                "MYR",
                approved=True,
                simulate_failure_stage=stage,
            )
        assert not (paths.accounts_dir / "RollbackBank").exists(), f"Orphan folder left after {stage}!"
        assert sha256_file(paths.account_registry) == pre_reg_sha
        assert all(a.institution != "RollbackBank" for a in reg.list_accounts(include_closed=True))

    # 3) Non-zero canonical balance + retained raw + open obligation -> close_account() MUST REFUSE!
    ev_ret = _make_img(mb_raw / "retain_me.jpg", ["RETAIN"])
    _commit_approved(
        paths,
        reg,
        cat,
        {
            "account_id": "A006",
            "transaction_type": "loan_lent",
            "title": "Loan Keeping Balance & Obligation",
            "local_date": "2026-12-26",
            "local_time": "10:00:00",
            "country": "Malaysia",
            "income_cycle": "Cycle 1",
            "opening_balance": "300.00",
            "items": [{"description": "Loan", "category": "Loans", "subcategory": "Lent", "pre_tax_price": "100.00", "tax_amount": "0.00", "final_price": "100.00"}],
            "obligations": [{"obligation_id": "OB-CLOSE-1", "obligation_type": "loan_receivable", "counterparty": "Sami", "original_amount": "100.00"}],
            "evidence_files": [{"path": str(ev_ret), "evidence_type": "Receipt"}],
        },
    )
    pos = reg.inspect_account_closing_position("A006")
    assert pos["actual_balance"] == "200.00"
    assert pos["is_zero_balance"] is False
    assert pos["ready_to_close"] is False
    assert len(pos["retained_raw_files"]) == 1
    assert len(pos["outstanding_obligations"]) == 1

    with pytest.raises(ValueError, match="remaining balance|200.00|Non-zero"):
        reg.close_account("A006", closing_date="2026-12-30", approved=True)

    # Record legitimate closing transfer of remaining 200.00 MYR to Touch 'n Go (A007) -> balance becomes 0.00!
    _commit_approved(
        paths,
        reg,
        cat,
        {
            "account_id": "A006",
            "counterparty_account_id": "A007",
            "transaction_type": "internal_transfer",
            "title": "Closing Balance Sweep to TnG",
            "local_date": "2026-12-27",
            "local_time": "10:00:00",
            "country": "Malaysia",
            "income_cycle": "Cycle 1",
            "counterparty_opening_balance": "0.00",
            "items": [{"description": "Closing sweep", "category": "Transfers", "subcategory": "Internal Transfer", "pre_tax_price": "200.00", "tax_amount": "0.00", "final_price": "200.00"}],
        },
    )
    pos_zero = reg.inspect_account_closing_position("A006")
    assert pos_zero["actual_balance"] == "0.00" and pos_zero["is_zero_balance"] is True
    # Still blocked by retained raw + open obligation unless explicitly acknowledged!
    with pytest.raises(ValueError, match="retained raw|open obligation"):
        reg.close_account("A006", closing_date="2026-12-30", approved=True)

    closed_mb = reg.close_account(
        "A006",
        closing_date="2026-12-30",
        approved=True,
        allow_open_obligations=True,
        allow_retained_raw=True,
    )
    assert closed_mb.status == "Closed"

    # 4) Replacement account at SAME institution (Maybank) preserves old ID (A006) & folder, uses distinct folder!
    new_mb = reg.add_account("Maybank", "Main Account", "MYR", approved=True)
    assert new_mb.account_id != "A006"
    assert new_mb.relative_folder != closed_mb.relative_folder
    assert paths.account_workbook(closed_mb.relative_folder, 2026).exists()
    assert paths.account_workbook(new_mb.relative_folder, 2026).exists()

    # 5) Add currency to existing institution (Wise EUR)
    wise_eur = reg.add_currency_to_existing_institution("Wise", "EUR", approved=True)
    assert wise_eur.currency == "EUR" and wise_eur.relative_folder == "Accounts/Wise/EUR"

    # 6) Physical Cash remains Active even at 0.00 balance & blocks casual closure!
    with pytest.raises(ValueError, match="Physical Cash"):
        reg.close_account("A010", approved=True)
    assert reg.get_account("A010").status == "Active"


# =============================================================================
# SECTION 10: Income-Cycle & Chronological Accounting Safeguards
# =============================================================================


def test_r2_s10_income_cycle_propagation_guards_and_out_of_order_protection(sandbox):
    paths, reg, cat = sandbox
    c1 = "25 Dec 2026 - 25 Jan 2027"
    c2 = "26 Jan 2027 - 25 Feb 2027"

    # Initialize Maybank (A006) and Touch 'n Go (A007) in Cycle 1 with open obligation; leave STC Bank (A008) uninitialized!
    _commit_approved(
        paths,
        reg,
        cat,
        {
            "account_id": "A006",
            "transaction_type": "income_regular_allowance",
            "title": "Cycle 1 Allowance",
            "local_date": "2026-12-25",
            "local_time": "09:00:00",
            "country": "Malaysia",
            "income_cycle": c1,
            "opening_balance": "500.00",
            "start_new_income_cycle": True,
            "items": [{"description": "Allowance", "category": "Income", "subcategory": "Regular Allowance", "pre_tax_price": "1000.00", "tax_amount": "0.00", "final_price": "1000.00"}],
        },
    )
    _commit_approved(
        paths,
        reg,
        cat,
        {
            "account_id": "A007",
            "transaction_type": "shared_payment_i_paid",
            "title": "TnG Shared Expense",
            "local_date": "2026-12-26",
            "local_time": "14:00:00",
            "country": "Malaysia",
            "income_cycle": c1,
            "opening_balance": "200.00",
            "items": [{"description": "Grab Share", "category": "Shared Payments", "subcategory": "Advance", "pre_tax_price": "20.00", "tax_amount": "0.00", "final_price": "20.00"}],
            "obligations": [{"obligation_id": "OB-C1-TNG", "obligation_type": "receivable_shared", "counterparty": "Faisal", "original_amount": "20.00"}],
        },
    )

    # 1) Additional Allowance & Reimbursements MUST NOT initiate a new income cycle!
    for bad_type, cat_name, sub_name in (
        ("income_additional_allowance", "Income", "Additional Allowance"),
        ("shared_payment_reimbursement", "Shared Payments", "Reimbursement"),
    ):
        with pytest.raises(ValueError, match="Regular Allowance"):
            _commit_approved(
                paths,
                reg,
                cat,
                {
                    "account_id": "A006",
                    "transaction_type": bad_type,
                    "title": f"Illegal Cycle Start ({bad_type})",
                    "local_date": "2026-12-28",
                    "local_time": "10:00:00",
                    "country": "Malaysia",
                    "income_cycle": c2,
                    "start_new_income_cycle": True,
                    "previous_income_cycle": c1,
                    "items": [{"description": "Bad cycle start", "category": cat_name, "subcategory": sub_name, "pre_tax_price": "50.00", "tax_amount": "0.00", "final_price": "50.00"}],
                },
            )

    # 2) Confirmed Regular Allowance starting Cycle 2 provisions consistent worksheets across ALL active accounts!
    r_c2 = _commit_approved(
        paths,
        reg,
        cat,
        {
            "account_id": "A006",
            "transaction_type": "income_regular_allowance",
            "title": "Cycle 2 Allowance",
            "local_date": "2026-12-29",
            "local_time": "09:00:00",
            "country": "Malaysia",
            "income_cycle": c2,
            "start_new_income_cycle": True,
            "previous_income_cycle": c1,
            "items": [{"description": "Allowance C2", "category": "Income", "subcategory": "Regular Allowance", "pre_tax_price": "1000.00", "tax_amount": "0.00", "final_price": "1000.00"}],
        },
    )
    assert r_c2["ok"] is True
    assert "A007" in r_c2["provisioned_cycle_accounts"]
    # Touch 'n Go (initialized at 180.00) carried forward via Excel formula AND balance == 180.00!
    tng_wb_p = paths.account_workbook("Accounts/Touch 'n Go", 2026)
    tng_wb = openpyxl.load_workbook(tng_wb_p, data_only=False)
    assert c2 in tng_wb.sheetnames
    assert str(tng_wb[c2]["H4"].value).startswith("=")
    assert get_latest_account_balance(tng_wb_p, c2)[0] == Decimal("180.00")
    assert validate_workbook_formulas(tng_wb_p, use_libreoffice_if_available=True).ok is True

    # Uninitialized account (STC Bank A008) gets consistent sheet name WITHOUT fabricating 0.00!
    stc_wb_p = paths.account_workbook("Accounts/STC Bank", 2026)
    stc_wb = openpyxl.load_workbook(stc_wb_p, data_only=False)
    assert c2 in stc_wb.sheetnames
    assert stc_wb[c2]["H4"].value is None

    # Open obligation from Cycle 1 remains intact and queryable!
    open_ids = [o["obligation"].obligation_id for o in find_all_obligations(paths, reg, only_open=True)]
    assert "OB-C1-TNG" in open_ids

    # 3) Out-of-order / late-discovered transaction (dated 2026-12-27 < already committed 2026-12-29)!
    #    MUST NOT silently append into wrong running balance sequence; retains actual date & permanent ID!
    late_payload = {
        "account_id": "A006",
        "transaction_type": "purchase",
        "title": "Late Discovered Receipt Dec 27",
        "local_date": "2026-12-27",
        "local_time": "15:00:00",
        "country": "Malaysia",
        "income_cycle": c1,
        "items": [{"description": "Late Coffee", "category": "Dining", "subcategory": "Cafés", "pre_tax_price": "12.00", "tax_amount": "0.00", "final_price": "12.00"}],
    }
    tx_late, _, _, _, _ = tx_module.build_transaction_from_payload(paths, reg, late_payload)
    ooo = check_chronological_order_for_account(paths, reg.get_account("A006"), tx_late)
    assert ooo is not None and ooo["out_of_order_detected"] is True
    assert ooo["actual_local_date"] == "2026-12-27"
    assert ooo["transaction_id"] == tx_late.transaction_id

    with pytest.raises(ValueError, match="Late-discovered|out-of-order"):
        _commit_approved(paths, reg, cat, late_payload)

    # Clear pending-resolution state can be staged without mutating canonical Excel balances!
    staged_p = stage_pending_out_of_order_resolution(paths, tx_late, ooo)
    assert staged_p.exists()
    staged_obj = json.loads(staged_p.read_text(encoding="utf-8"))
    assert staged_obj["status"] == "PENDING_HISTORICAL_RECONCILIATION"
    assert staged_obj["transaction"]["timestamps"]["local_date"] == "2026-12-27"
    assert get_latest_account_balance(paths.account_workbook("Accounts/Maybank", 2026), c2)[0] == Decimal("2500.00")


# =============================================================================
# SECTION 11: Real Local PaddleOCR-VL End-to-End, Fallbacks & Filename Reconciliation
# =============================================================================


def test_r2_s11_ocr_fallback_flags_and_filename_reconciliation(sandbox):
    paths, reg, cat = sandbox
    mb_raw = paths.account_raw_dir("Accounts/Maybank")

    # 1) Fallback & incomplete OCR results are explicitly surfaced and NEVER marked fully_recognized!
    fb_ocr = OCRRawResult(
        engine="PP-OCR (fallback from PaddleOCR-VL)",
        source_path=mb_raw / "fb.jpg",
        success=True,
        raw_text="SHOP\nTotal: 20.00 MYR",
        lines=["SHOP", "Total: 20.00 MYR"],
        fallback_used=True,
        total_pages=3,
        processed_pages=[1, 2],
        skipped_pages=[3],
        is_complete=False,
    )
    prop = extract_group_proposal([("Receipt", parse_evidence_text(fb_ocr), fb_ocr)])
    assert prop["fallback_used"] is True
    assert prop["incomplete_evidence"] is True
    assert prop["fully_recognized"] is False
    assert prop["recognition_status"] == "INCOMPLETE_AND_FALLBACK"
    assert prop["warnings"]

    # 2) Corrected timestamp/details reconcile standardized filename while preserving original incoming filename!
    orig_file = _make_img(mb_raw / "IMG_ORIGINAL_9988.jpg", ["REC 30 MYR"])
    raw_res = raw_module.process_raw_folders(
        root_dir=paths.root,
        mock_ppocr=lambda p: OCRRawResult(
            "PP-OCR",
            p,
            True,
            "BAKERY\nReceipt No: BK-1\nDate: 26/12/2026 10:00:00\nTotal: 30.00 MYR",
            ["BAKERY", "Receipt No: BK-1", "Date: 26/12/2026 10:00:00", "Total: 30.00 MYR"],
        ),
    )
    assert len(raw_res["renamed"]) == 1
    std_path_before = mb_raw / raw_res["renamed"][0]["new_filename"]
    assert std_path_before.exists() and "100000" in std_path_before.name

    # Owner corrects time from 10:00:00 to 10:15:30 before finalization -> reconcile Z-Raw filename & keep original_filename!
    ev_item = EvidenceItem(
        evidence_type="Receipt",
        display_label="Receipt",
        original_filename="IMG_ORIGINAL_9988.jpg",
        standardized_filename=std_path_before.name,
        sequence=1,
    )
    tx_corr = TransactionRecord(
        transaction_id=raw_res["renamed"][0]["transaction_id"],
        account_id="A006",
        account_display_name="Maybank",
        currency="MYR",
        transaction_type="purchase",
        title="Bakery Corrected Time",
        summary_description="Bakery",
        primary_category="Basic Needs",
        primary_subcategory="Groceries",
        local_date=date(2026, 12, 26),
        local_time=time(10, 15, 30),
        country="Malaysia",
        income_cycle="Cycle 1",
        items=[TransactionItem(description="Bread", category="Basic Needs", subcategory="Groceries", pre_tax_price=Decimal("30.00"), tax_amount=ZERO, final_price=Decimal("30.00"))],
        verified_total=Decimal("30.00"),
        balance_before=Decimal("500.00"),
        balance_after=Decimal("470.00"),
    )
    reconciled_pairs = tx_module.reconcile_zraw_filenames_for_tx(
        paths, reg.get_account("A006"), tx_corr, [(ev_item, std_path_before)]
    )
    new_ev, new_p = reconciled_pairs[0]
    assert "101530" in new_p.name and new_p.exists() and not std_path_before.exists()
    assert new_ev.original_filename == "IMG_ORIGINAL_9988.jpg"

    # 3) Reverting a stale standardized filename when excluded/regrouped restores original incoming filename!
    reverted = tx_module._revert_stale_standardized_filename_in_zraw(mb_raw, new_p, "IMG_ORIGINAL_9988.jpg")
    assert reverted.name == "IMG_ORIGINAL_9988.jpg" and reverted.exists() and not new_p.exists()


def test_r2_s11_real_unmocked_paddleocr_vl_end_to_end_acceptance(sandbox):
    """REAL UNMOCKED local offline PaddleOCR-VL-1.8-0.9B acceptance test (Section 11):
    Synthetic receipt PNG -> REAL local PaddleOCR-VL (`allow_ppocr_fallback=False`)
    -> `extract_group_proposal` -> owner corrections -> persisted owner approval
    -> Canonical Excel -> JSON -> HTML -> Master -> Read-Only Integrity Verification!
    """
    paths, reg, cat = sandbox
    live_paths = ProjectPaths.discover(LIVE_ROOT)
    real_ocr = LocalOCREngine(live_paths)
    vl_paths = real_ocr.get_vl_model_paths()
    assert vl_paths["layout"] and vl_paths["vl_rec"], "Local PaddleOCR-VL models must be installed!"

    mb_raw = paths.account_raw_dir("Accounts/Maybank")
    rec_img = _make_img(
        mb_raw / "IMG_VL_ACCEPTANCE_20261226.png",
        [
            "STARGROCERS SDN BHD",
            "TAX INVOICE / RECEIPT",
            "RECEIPT NO: SG-2026-8841",
            "DATE: 26/12/2026 16:30:00",
            "---------------------------------------------",
            "ITEM                      QTY   PRICE   TOTAL",
            "FAIZA BASMATI RICE 1KG     1    50.00   50.00",
            "DUTCH LADY MILK 1L         2    10.00   20.00",
            "---------------------------------------------",
            "SUBTOTAL:                               70.00",
            "SST 6%:                                  4.20",
            "GRAND TOTAL MYR:                        74.20",
        ],
    )

    # 1) REAL UNMOCKED PaddleOCR-VL inference (NO PP-OCR fallback allowed!)
    vl_res = real_ocr.run_paddleocr_vl(rec_img, allow_ppocr_fallback=False)
    assert vl_res.success is True, f"Real PaddleOCR-VL failed: {vl_res.error}"
    assert vl_res.fallback_used is False
    assert vl_res.is_complete is True
    assert "PaddleOCR-VL" in vl_res.engine

    # 2) Structured item proposal from real PaddleOCR-VL output
    parsed = parse_evidence_text(vl_res)
    proposal = extract_group_proposal([("Receipt", parsed, vl_res)])
    assert proposal["fully_recognized"] is True
    assert proposal["fallback_used"] is False
    assert proposal["receipt_final_total"] == Decimal("74.20")
    assert len(proposal["expanded_items"]) == 3  # 1 Rice + 2 expanded Milk!

    # 3) Owner applies category classifications & confirms tax allocation from proposal
    items_for_payload: List[Dict[str, Any]] = []
    weights = [quantize_money(it["unit_price"]) for it in proposal["expanded_items"]]
    from accounting_core.money import allocate_proportional
    taxes = allocate_proportional(Decimal("4.20"), weights)
    for it, tx_amt in zip(proposal["expanded_items"], taxes):
        desc = it["description"]
        subcat = "Rice" if "RICE" in desc.upper() else "Groceries"
        pre_p = quantize_money(it["unit_price"])
        items_for_payload.append(
            {
                "description": desc,
                "category": "Basic Needs",
                "subcategory": subcat,
                "pre_tax_price": str(pre_p),
                "tax_amount": str(tx_amt),
                "tax_rate_percent": "6",
                "tax_mode": "exclusive",
                "final_price": str(quantize_money(pre_p + tx_amt)),
            }
        )

    payload = {
        "account_id": "A006",
        "transaction_type": "purchase",
        "title": f"{proposal['merchant'] or 'STARGROCERS'} Groceries",
        "local_date": proposal["local_date"].isoformat() if proposal["local_date"] else "2026-12-26",
        "local_time": proposal["local_time"].strftime("%H:%M:%S") if proposal["local_time"] else "16:30:00",
        "local_timezone": "Asia/Kuala_Lumpur",
        "utc_offset": "+08:00",
        "country": "Malaysia",
        "merchant": proposal["merchant"],
        "receipt_number": proposal["receipt_number"],
        "income_cycle": "25 Dec 2026 - 25 Jan 2027",
        "opening_balance": "1000.00",
        "receipt_subtotal": str(proposal["receipt_subtotal"]),
        "receipt_tax_total": str(proposal["receipt_tax_total"]),
        "receipt_final_total": str(proposal["receipt_final_total"]),
        "bank_deduction": "74.20",
        "verified_total": "74.20",
        "items": items_for_payload,
        "evidence_files": [
            {
                "path": str(rec_img),
                "evidence_type": "Receipt",
                "original_filename": rec_img.name,
                "ocr_engine": vl_res.engine,
                "raw_ocr_text": vl_res.raw_text,
            }
        ],
        "ocr_verification": {
            "engine": vl_res.engine,
            "fallback_used": vl_res.fallback_used,
            "fully_recognized": proposal["fully_recognized"],
            "recognition_status": proposal["recognition_status"],
        },
    }

    # 4) Persisted owner approval -> Canonical Excel -> JSON -> HTML -> Master
    commit_res = _commit_approved(paths, reg, cat, payload)
    assert commit_res["ok"] is True

    # 5) Full read-only integrity verification & LibreOffice Calc check!
    v_res = verify_transaction_integrity(paths, reg, commit_res["transaction_id"], check_master=True)
    assert v_res["ok"] is True, v_res["errors"]
    lo_res = validate_workbook_formulas(
        paths.account_workbook("Accounts/Maybank", 2026), use_libreoffice_if_available=True
    )
    assert lo_res.ok is True and lo_res.libreoffice_checked is True
    assert get_latest_account_balance(paths.account_workbook("Accounts/Maybank", 2026))[0] == Decimal("925.80")

    j_saved = json.loads(paths.resolve_relative(commit_res["json_record"]).read_text(encoding="utf-8"))
    assert j_saved["evidence"]["files"][0]["original_filename"] == "IMG_VL_ACCEPTANCE_20261226.png"
    assert "PaddleOCR-VL" in j_saved["evidence"]["files"][0]["ocr_engine"]
