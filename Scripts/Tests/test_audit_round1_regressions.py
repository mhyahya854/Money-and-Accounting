"""Dedicated Regression Test Suite for Independent Audit Round 1 (Sections 1–14).

Every test runs exclusively inside isolated temporary fixtures and never touches
live uninitialized accounting workbooks or Account Registry.xlsx.
"""

from __future__ import annotations

import io
import json
import os
import shutil
import subprocess
import sys
from datetime import date, time
from decimal import Decimal
from pathlib import Path
from typing import Dict, List, Tuple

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
    create_commit_proposal,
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
from accounting_core.evidence_cleanup import (  # noqa: E402
    UnsafeDeletionPathError,
    assert_safe_z_raw_target,
    delete_approved_raw_evidence,
    discover_retained_raw_evidence,
)
from accounting_core.excel_engine import (  # noqa: E402
    append_transaction_to_sheet,
    atomic_save_workbook,
    create_blank_account_workbook,
    create_blank_master_workbook,
    ensure_cycle_worksheet,
    get_latest_account_balance,
    parse_canonical_workbook,
    read_canonical_workbook_summary,
    verify_transaction_math,
)
from accounting_core.formula_eval import find_libreoffice, validate_workbook_formulas  # noqa: E402
from accounting_core.grouping import (  # noqa: E402
    RawEvidenceCandidate,
    build_grouping_plan,
    merge_evidence_groups,
    split_evidence_group,
)
from accounting_core.html_proof import (  # noqa: E402
    extract_embedded_files,
    sha256_file,
    verify_html_proof,
)
from accounting_core.json_records import find_json_for_tx_id, read_transaction_json  # noqa: E402
from accounting_core.models import TransactionItem, TransactionRecord  # noqa: E402
from accounting_core.money import ZERO  # noqa: E402
from accounting_core.ocr_engine import (  # noqa: E402
    LocalOCREngine,
    OCRRawResult,
    extract_group_proposal,
    parse_evidence_text,
)
from accounting_core.paths import ProjectPaths  # noqa: E402
from accounting_core.recovery import (  # noqa: E402
    inspect_and_recover_interruption,
    rollback_from_checkpoint,
    verify_transaction_integrity,
)
from accounting_core.registry import AccountRegistry  # noqa: E402
from test_fixtures import create_seeded_test_registry  # noqa: E402
from accounting_core.sync_master import synchronize_master_workbook  # noqa: E402
from accounting_core.travel import lookup_travel_location_verified  # noqa: E402
from accounting_core.workflow_engine import (  # noqa: E402
    build_accounting_preview,
    commit_transaction,
)


def _make_img(path: Path, lines: List[str]) -> Path:
    im = Image.new("RGB", (900, max(240, 48 * len(lines) + 80)), color="white")
    draw = ImageDraw.Draw(im)
    y = 30
    for ln in lines:
        draw.text((35, y), ln, fill="black")
        y += 42
    path.parent.mkdir(parents=True, exist_ok=True)
    im.save(path)
    return path


def _make_multipage_pdf(path: Path, page_texts: List[List[str]]) -> Path:
    import pymupdf

    doc = pymupdf.open()
    for p_lines in page_texts:
        page = doc.new_page(width=595, height=842)
        y = 72
        for ln in p_lines:
            page.insert_text((60, y), ln, fontsize=14)
            y += 24
    path.parent.mkdir(parents=True, exist_ok=True)
    doc.save(str(path))
    doc.close()
    return path


@pytest.fixture
def sandbox(tmp_path: Path) -> Tuple[ProjectPaths, AccountRegistry, CategoryCatalog]:
    root = tmp_path / "Money_Audit_Sandbox"
    root.mkdir()
    shutil.copy2(LIVE_ROOT / "Money and Accounting - Categories and Subcategories.md", root)
    shutil.copy2(LIVE_ROOT / "Money and Accounting - Rules.md", root)
    (root / "Scripts" / "Z-Temporary").mkdir(parents=True)
    (root / "Master Records" / "2026").mkdir(parents=True)

    paths = ProjectPaths.discover(root)
    create_seeded_test_registry(paths.account_registry, canonical_start_date="2026-12-21", date_added="2026-12-16")
    reg = AccountRegistry(paths)
    for acc in reg.list_accounts(include_closed=True):
        paths.account_evidence_dir(acc.relative_folder, 2026).mkdir(parents=True, exist_ok=True)
        paths.account_statements_dir(acc.relative_folder, 2026).mkdir(parents=True, exist_ok=True)
        paths.account_raw_dir(acc.relative_folder).mkdir(parents=True, exist_ok=True)
        create_blank_account_workbook(
            paths.account_workbook(acc.relative_folder, 2026), 2026, acc.display_name, acc.currency
        )
    create_blank_master_workbook(paths.master_workbook(2026), 2026)
    reg.set_master_sync_hash(2026, sha256_file(paths.master_workbook(2026)))
    cat = CategoryCatalog.load(paths.categories_md)
    return paths, reg, cat


def _commit(paths, reg, cat, payload, *, deletion_approval_id=None, simulate_interrupt=None):
    prop = tx_module.prepare_commit_proposal_from_payload(
        paths, reg, cat, payload, operator_mode="script"
    )
    digest8 = prop["payload_sha256"][:8].upper()
    appr = record_owner_commit_approval(
        paths,
        prop["proposal_id"],
        owner_confirmation_text=f"APPROVE {digest8}",
        interactive_confirmed=True,
    )
    tx, evs, cp_tx, settles, opts = tx_module.build_transaction_from_payload(paths, reg, prop["payload"])
    return commit_transaction(
        paths,
        reg,
        cat,
        tx,
        evs,
        commit_approval_id=appr["approval_id"],
        deletion_approval_id=deletion_approval_id,
        counterparty_tx=cp_tx,
        settlement_targets=settles,
        opening_balance_if_uninitialized=opts["opening_balance"],
        counterparty_opening_balance=opts["counterparty_opening_balance"],
        start_new_income_cycle=opts["start_new_income_cycle"],
        previous_income_cycle=opts["previous_income_cycle"],
        simulate_interrupt_at_stage=simulate_interrupt,
    )


# =============================================================================
# AUDIT #1: Batch Evidence Grouping Across All Edge Cases
# =============================================================================


def test_audit1_batch_evidence_grouping_all_edge_cases(sandbox):
    paths, reg, cat = sandbox
    mb_raw = paths.account_raw_dir("Accounts/Maybank")
    d360_raw = paths.account_raw_dir("Accounts/D360/Daily Purchases")

    mock_texts: Dict[str, str] = {}

    # 1) 10 unrelated transactions in one account (including same amount, same merchant, & within 10 mins!)
    for i in range(1, 11):
        fname = f"receipt_{i:02d}.jpg"
        _make_img(mb_raw / fname, [f"TX {i}"])
        if i in (1, 2):
            # Identical amount, identical merchant, ONLY 3 minutes apart -> MUST STAY SEPARATE!
            mock_texts[fname] = (
                f"KOPI CAFE\nRECEIPT NO: KP-{i:03d}\nDate: 26/12/2026 10:0{i * 3}:00\nTotal: 15.00 MYR"
            )
        elif i in (3, 4):
            # Identical amount & exact same timestamp, both Receipts, different merchants -> MUST STAY SEPARATE!
            mock_texts[fname] = (
                f"SHOP_{i}\nRECEIPT\nDate: 26/12/2026 11:00:00\nTotal: 25.00 MYR"
            )
        else:
            mock_texts[fname] = (
                f"MERCHANT_{i}\nRECEIPT NO: R-{i:04d}\nDate: 26/12/2026 {11 + i // 2:02d}:{(i * 7) % 60:02d}:00\n"
                f"Total: {10 + i}.00 MYR"
            )

    # 2) Unrelated non-receipt file mixed in
    _make_img(mb_raw / "random_cat_meme.png", ["HELLO WORLD"])
    mock_texts["random_cat_meme.png"] = "Just a random photo with no date"

    # 3) Second account simultaneously having raw evidence (D360 SAR)
    _make_img(d360_raw / "d360_grocery.jpg", ["PANDA"])
    mock_texts["d360_grocery.jpg"] = "PANDA MARKET\nRECEIPT NO: P-999\nDate: 26/12/2026 18:00:00\nTotal: 45.00 SAR"

    def fake_ppocr(p: Path) -> OCRRawResult:
        t = mock_texts.get(p.name, "")
        return OCRRawResult(engine="PP-OCR", source_path=p, success=True, raw_text=t, lines=t.splitlines())

    res1 = raw_module.process_raw_folders(root_dir=paths.root, mock_ppocr=fake_ppocr)
    # 10 Maybank receipts + 1 D360 receipt = 11 distinct reserved transactions!
    assert len(res1["renamed"]) == 11
    mb_tx_ids = {r["transaction_id"] for r in res1["renamed"] if r["account_id"] == "A006"}
    assert len(mb_tx_ids) == 10, "All 10 unrelated receipts MUST get 10 distinct transaction IDs!"
    assert (mb_raw / "random_cat_meme.png").exists()  # Left untouched
    assert len(res1["ambiguous_groups"]) >= 2  # Same-amount / within-10-min flagged for review

    # 4) Evidence arriving in a LATER processing batch matching already-reserved receipt KP-001!
    _make_img(mb_raw / "late_bank_screenshot.png", ["BANK"])
    mock_texts["late_bank_screenshot.png"] = (
        "Maybank2u Transfer Successful\nReceipt No: KP-001\nDate: 26/12/2026 10:03:00\nAmount: 15.00 MYR"
    )
    res2 = raw_module.process_raw_folders(root_dir=paths.root, mock_ppocr=fake_ppocr)
    assert len(res2["late_arrival_attached"]) == 1
    attached = res2["late_arrival_attached"][0]
    kp1_tx_id = [r["transaction_id"] for r in res1["renamed"] if r["original_filename"] == "receipt_01.jpg"][0]
    assert attached["transaction_id"] == kp1_tx_id
    assert "_02-BankScreenshot.png" in attached["new_filename"]

    # 5) Commit transaction KP-001 while RETAINING its raw files in Z-Raw, then re-run Raw.py ->
    #    Already-committed retained files MUST NOT be re-grouped as a new transaction!
    kp1_files = sorted(mb_raw.glob(f"{kp1_tx_id}_*"))
    assert len(kp1_files) == 2
    _commit(
        paths,
        reg,
        cat,
        {
            "account_id": "A006",
            "transaction_id": kp1_tx_id,
            "transaction_type": "purchase",
            "title": "Kopi Cafe Coffee",
            "local_date": "2026-12-26",
            "local_time": "10:03:00",
            "country": "Malaysia",
            "income_cycle": "25 Dec 2026 - 25 Jan 2027",
            "opening_balance": "500.00",
            "receipt_final_total": "15.00",
            "bank_deduction": "15.00",
            "items": [{"description": "Americano", "category": "Dining", "subcategory": "Cafés", "pre_tax_price": "15.00", "tax_amount": "0.00", "tax_mode": "exempt", "final_price": "15.00"}],
            "evidence_files": [
                {"path": str(kp1_files[0]), "evidence_type": "Receipt"},
                {"path": str(kp1_files[1]), "evidence_type": "BankScreenshot"},
            ],
        },
    )
    res3 = raw_module.process_raw_folders(root_dir=paths.root, mock_ppocr=fake_ppocr)
    assert len(res3["already_committed_retained"]) == 2
    assert len(res3["renamed"]) == 0

    # 6) Interactive split & merge correction primitives
    c_a = RawEvidenceCandidate(mb_raw / "a.jpg", "h1", evidence_type="Receipt")
    c_b = RawEvidenceCandidate(mb_raw / "b.png", "h2", evidence_type="BankScreenshot")
    plan = build_grouping_plan([c_a, c_b])
    assert len(plan.groups) == 2
    merged = merge_evidence_groups(plan, 0, 1)
    assert len(plan.groups) == 1 and len(merged.candidates) == 2
    split_grp = split_evidence_group(plan, 0, [1])
    assert len(plan.groups) == 2 and len(split_grp.candidates) == 1


# =============================================================================
# AUDIT #2: Excel Genuinely Canonical (12-Step Verification!)
# =============================================================================


def test_audit2_excel_genuinely_canonical_12_steps(sandbox):
    paths, reg, cat = sandbox
    maybank = reg.get_account("A006")
    assert maybank is not None
    wb_path = paths.account_workbook(maybank.relative_folder, 2026)
    ev_dir = paths.account_evidence_dir(maybank.relative_folder, 2026)
    cycle = "25 Dec 2026 - 25 Jan 2027"

    # Step 1: Manually write a transaction into canonical Excel WITHOUT creating ANY JSON sidecar
    #         (and even WITHOUT a META row!)
    wb = openpyxl.load_workbook(wb_path, data_only=False)
    ws = ensure_cycle_worksheet(wb, 2026, cycle, maybank.display_name, maybank.currency, opening_balance=Decimal("1000.00"))
    manual_tx = TransactionRecord(
        transaction_id="01",
        account_id=maybank.account_id,
        account_display_name=maybank.display_name,
        currency=maybank.currency,
        transaction_type="purchase",
        title="Manual Excel Groceries",
        summary_description="Manual supermarket trip",
        primary_category="Basic Needs",
        primary_subcategory="Groceries",
        local_date=date(2026, 12, 26),
        local_time=time(14, 15, 0),
        country="Malaysia",
        income_cycle=cycle,
        items=[
            TransactionItem(
                description="Manual Rice Bag, 5 kg",
                category="Basic Needs",
                subcategory="Rice",
                pre_tax_price=Decimal("40.00"),
                tax_amount=Decimal("2.40"),
                final_price=Decimal("42.40"),
            )
        ],
        verified_total=Decimal("42.40"),
        balance_before=Decimal("1000.00"),
        balance_after=Decimal("957.60"),
        flow_direction="outgoing",
    )
    blk = append_transaction_to_sheet(ws, manual_tx)
    # Delete the META row to prove even hand-authored Excel without META parses 100% cleanly!
    ws.delete_rows(blk["meta_row"], 1)
    atomic_save_workbook(wb, wb_path)
    assert find_json_for_tx_id(ev_dir, "01") is None

    # Step 2 & 3: Synchronize Master workbook -> manual Excel transaction MUST appear!
    sync1 = synchronize_master_workbook(paths, reg, 2026)
    assert sync1["ok"]
    m_sum = read_canonical_workbook_summary(paths.master_workbook(2026))
    m_txs = m_sum["sheets"][0]["transactions"]
    assert len(m_txs) == 1 and m_txs[0]["tx_id"] == "01"
    assert m_txs[0]["verified_total"] == "42.40"
    assert m_txs[0]["balance_after"] == "957.60"

    # Step 4: Verify financial JSON record was generated FROM Excel & explicitly marks OCR unavailable!
    jp = find_json_for_tx_id(ev_dir, "01")
    assert jp is not None and jp.exists()
    j1 = json.loads(jp.read_text(encoding="utf-8"))
    assert j1["items"][0]["description"] == "Manual Rice Bag, 5 kg"
    assert j1["metadata_provenance"]["ocr_metadata_available"] is False
    assert "reconstructed_from_canonical_excel" in j1["metadata_provenance"]["source"]

    # Steps 5, 6, 7: Modify item description, category, subcategory, price, tax, & verified total directly in Excel!
    wb2 = openpyxl.load_workbook(wb_path, data_only=False)
    ws2 = wb2[cycle]
    item_r = blk["item_first_rows"][0]
    ws2.cell(item_r, 6, "Corrected Jasmine Rice, 5 kg")  # Description
    ws2.cell(item_r, 5, "Dining")  # Category
    ws2.cell(item_r + 1, 5, "Takeaway")  # Subcategory
    ws2.cell(item_r + 1, 7, 50.00)  # Pre-tax price
    ws2.cell(item_r + 2, 7, 3.00)  # Tax amount
    ws2.cell(blk["start_row"], 7, 53.00)  # Verified heading total
    atomic_save_workbook(wb2, wb_path)

    # Step 8: Sync Master -> Master AND JSON reflect all canonical Excel edits!
    sync2 = synchronize_master_workbook(paths, reg, 2026)
    assert sync2["ok"]
    assert len(sync2["discrepancies"]) >= 3  # Description, category, price, verified_total flagged!
    j2 = read_transaction_json(jp)
    assert j2.items[0].description == "Corrected Jasmine Rice, 5 kg"
    assert j2.items[0].category == "Dining" and j2.items[0].subcategory == "Takeaway"
    assert j2.verified_total == Decimal("53.00") and j2.balance_after == Decimal("947.00")
    m_sum2 = read_canonical_workbook_summary(paths.master_workbook(2026))
    assert m_sum2["sheets"][0]["transactions"][0]["verified_total"] == "53.00"
    assert m_sum2["sheets"][0]["transactions"][0]["balance_after"] == "947.00"

    # Steps 9 & 10: Delete JSON sidecar -> accounting remains functional & JSON regenerates cleanly!
    jp.unlink()
    assert not jp.exists()
    sync3 = synchronize_master_workbook(paths, reg, 2026)
    assert sync3["ok"]
    assert find_json_for_tx_id(ev_dir, "01") is not None

    # Steps 11 & 12: Corrupt JSON sidecar -> Excel stays authoritative, corruption reported, JSON rebuilt!
    jp_regen = find_json_for_tx_id(ev_dir, "01")
    jp_regen.write_text("{CORRUPTED JSON !!!", encoding="utf-8")
    sync4 = synchronize_master_workbook(paths, reg, 2026)
    assert sync4["ok"]
    assert any("Corrupted JSON sidecar" in d for d in sync4["discrepancies"])
    j4 = read_transaction_json(jp_regen)
    assert j4.verified_total == Decimal("53.00") and j4.items[0].description == "Corrected Jasmine Rice, 5 kg"


# =============================================================================
# AUDIT #3 & #4: Real OCR-to-Excel Item Extraction + Independent Verification
# =============================================================================


def test_audit3_and_4_real_ocr_extraction_and_independent_verification(sandbox):
    paths, reg, cat = sandbox
    mb_raw = paths.account_raw_dir("Accounts/Maybank")

    # 1) Markdown table extraction (PaddleOCR-VL format) expanding Qty=2 into 2 individual items!
    vl_md = (
        "FRESH MART\nReceipt No: FM-77\nDate: 26/12/2026 04:30 PM\n\n"
        "| Item | Qty | Unit | Total |\n"
        "| --- | --- | --- | --- |\n"
        "| Faiza Basmati Rice 1kg | 1 | 50.00 | 50.00 |\n"
        "| Dutch Lady Milk 1L | 2 | 10.00 | 20.00 |\n\n"
        "Subtotal: 70.00 MYR\nSST 6%: 4.20 MYR\nGrand Total: 74.20 MYR"
    )
    vl_raw = OCRRawResult(
        engine="PaddleOCR-VL",
        source_path=mb_raw / "rec.png",
        success=True,
        raw_text=vl_md,
        lines=vl_md.splitlines(),
        structured_markdown=vl_md,
    )
    bank_txt = "Maybank2u Payment Successful\nRef No: MBB987654\n26/12/2026 04:30 PM\nAmount: 74.20 MYR"
    bank_raw = OCRRawResult(
        engine="PaddleOCR-VL",
        source_path=mb_raw / "bank.png",
        success=True,
        raw_text=bank_txt,
        lines=bank_txt.splitlines(),
    )
    proposal = extract_group_proposal(
        [
            ("Receipt", parse_evidence_text(vl_raw), vl_raw),
            ("BankScreenshot", parse_evidence_text(bank_raw), bank_raw),
        ]
    )
    assert proposal["merchant"] == "FRESH MART"
    assert proposal["receipt_subtotal"] == Decimal("70.00")
    assert proposal["receipt_tax_total"] == Decimal("4.20")
    assert proposal["receipt_final_total"] == Decimal("74.20")
    assert proposal["bank_deduction"] == Decimal("74.20")
    assert len(proposal["expanded_items"]) == 3  # 1 Rice + 2 expanded Milk!

    # 2) REAL local offline PP-OCR on synthetic receipt PNG -> structured extraction -> canonical Excel commit!
    live_paths = ProjectPaths.discover(LIVE_ROOT)
    real_ocr = LocalOCREngine(live_paths)
    if real_ocr.get_ppocr_model_paths()["det"] and real_ocr.get_ppocr_model_paths()["rec"]:
        rec_img = _make_img(
            mb_raw / "real_ocr_receipt.png",
            [
                "METRO MART",
                "RECEIPT NO: MM-101",
                "DATE: 26/12/2026 03:15 PM",
                "WHOLE WHEAT FLOUR 2KG   20.00",
                "SUBTOTAL                20.00",
                "TAX 0%                   0.00",
                "TOTAL MYR               20.00",
            ],
        )
        ocr_out = real_ocr.run_ppocr(rec_img)
        assert ocr_out.success and ocr_out.is_complete
        p_info = parse_evidence_text(ocr_out)
        assert p_info.total_amount == Decimal("20.00")

    # 3) Deliberately incorrect independent Receipt Total vs Item Sum -> MUST HALT!
    with pytest.raises(ValueError, match="independent receipt final total"):
        _commit(
            paths,
            reg,
            cat,
            {
                "account_id": "A006",
                "transaction_type": "purchase",
                "title": "Bad Receipt Total",
                "local_date": "2026-12-26",
                "local_time": "16:30:00",
                "country": "Malaysia",
                "income_cycle": "25 Dec 2026 - 25 Jan 2027",
                "opening_balance": "1000.00",
                "receipt_final_total": "99.99",  # Deliberately WRONG!
                "bank_deduction": "74.20",
                "verified_total": "74.20",
                "items": [{"description": "Rice", "category": "Basic Needs", "subcategory": "Rice", "pre_tax_price": "70.00", "tax_amount": "4.20", "final_price": "74.20"}],
            },
        )

    # 4) Deliberately incorrect Bank Deduction vs Receipt Total (same currency) -> MUST HALT!
    with pytest.raises(ValueError, match="Independent bank deduction"):
        _commit(
            paths,
            reg,
            cat,
            {
                "account_id": "A006",
                "transaction_type": "purchase",
                "title": "Bad Bank Deduction",
                "local_date": "2026-12-26",
                "local_time": "16:30:00",
                "country": "Malaysia",
                "income_cycle": "25 Dec 2026 - 25 Jan 2027",
                "opening_balance": "1000.00",
                "receipt_final_total": "74.20",
                "bank_deduction": "80.00",  # Deliberately WRONG!
                "verified_total": "74.20",
                "items": [{"description": "Rice", "category": "Basic Needs", "subcategory": "Rice", "pre_tax_price": "70.00", "tax_amount": "4.20", "final_price": "74.20"}],
            },
        )

    # 5) Foreign-currency purchase: USD receipt 30.00 != MYR bank deduction 133.00 -> PASSES cleanly!
    fx_ok = _commit(
        paths,
        reg,
        cat,
        {
            "account_id": "A006",
            "transaction_type": "purchase",
            "title": "Valid Foreign Currency Purchase",
            "local_date": "2026-12-26",
            "local_time": "17:00:00",
            "country": "Saudi Arabia",
            "income_cycle": "25 Dec 2026 - 25 Jan 2027",
            "opening_balance": "1000.00",
            "purchase_currency": "USD",
            "purchase_amount": "30.00",
            "receipt_final_total": "30.00",
            "bank_deduction": "133.00",
            "verified_total": "133.00",
            "allocate_fx_to_items": True,
            "items": [
                {"description": "Book A", "category": "Education", "subcategory": "Books", "final_price": "15.00", "original_currency": "USD", "original_amount": "15.00"},
                {"description": "Book B", "category": "Education", "subcategory": "Books", "final_price": "15.00", "original_currency": "USD", "original_amount": "15.00"},
            ],
        },
    )
    assert fx_ok["ok"]


# =============================================================================
# AUDIT #5: Remove Unsafe Defaults & Strict Timezone Handling
# =============================================================================


def test_audit5_no_unsafe_defaults_and_strict_timezone_handling(sandbox, tmp_path):
    paths, reg, cat = sandbox
    base = {
        "account_id": "A006",
        "transaction_type": "purchase",
        "title": "Test",
        "local_date": "2026-12-26",
        "local_time": "14:00:00",
        "country": "Malaysia",
        "income_cycle": "25 Dec 2026 - 25 Jan 2027",
        "opening_balance": "1000.00",
        "items": [{"description": "Water", "category": "Basic Needs", "subcategory": "Drinking Water", "pre_tax_price": "5.00", "final_price": "5.00"}],
    }

    # Missing date, time, country, income_cycle, opening_balance -> EVERY ONE must be rejected!
    for field_name in ("local_date", "local_time", "country", "income_cycle", "opening_balance"):
        bad = dict(base)
        bad.pop(field_name)
        with pytest.raises(ValueError):
            tx_module.build_transaction_from_payload(paths, reg, bad)

    # Uninitialized counterparty opening balance -> MUST NOT default to 0.00!
    bad_trf = dict(base)
    bad_trf["transaction_type"] = "internal_transfer"
    bad_trf["counterparty_account_id"] = "A007"
    with pytest.raises(ValueError, match="Counterparty account.*uninitialized"):
        tx_module.build_transaction_from_payload(paths, reg, bad_trf)

    # Unknown tax stays None (never fabricated as 0.00!)
    tx_unk, _, _, _, _ = tx_module.build_transaction_from_payload(paths, reg, base)
    assert tx_unk.items[0].tax_amount is None
    assert tx_unk.items[0].tax_mode == "unknown"

    # Timezone safety in travel.py: transition date with 2 countries -> naive local time is AMBIGUOUS (never treated as UTC!)
    fake_timeline = tmp_path / "Location-Timeline.json"
    fake_timeline.write_text(
        json.dumps(
            {
                "LocationPeriods": [
                    {"PeriodID": "P1", "Country": "Saudi Arabia", "Timezone": "Asia/Riyadh", "UTCOffset": "+03:00", "From": "2026-12-01T00:00:00+03:00", "Until": "2026-12-26T09:00:00+03:00", "FromUTC": "2026-11-30T21:00:00Z", "UntilUTC": "2026-12-26T06:00:00Z"},
                    {"PeriodID": "P2", "Country": "Malaysia", "Timezone": "Asia/Kuala_Lumpur", "UTCOffset": "+08:00", "From": "2026-12-26T20:00:00+08:00", "Until": "2027-01-31T23:59:59+08:00", "FromUTC": "2026-12-26T12:00:00Z", "UntilUTC": "2027-01-31T15:59:59Z"},
                ],
                "TransitPeriods": [],
            }
        ),
        encoding="utf-8",
    )
    naive_hint = lookup_travel_location_verified(fake_timeline, local_date_val=date(2026, 12, 26), local_time_val=time(8, 0, 0))
    assert naive_hint is not None and naive_hint.ambiguous is True
    assert naive_hint.resolution_mode == "ambiguous_boundary"

    aware_hint = lookup_travel_location_verified(
        fake_timeline, local_date_val=date(2026, 12, 26), local_time_val=time(8, 0, 0), utc_offset="+03:00"
    )
    assert aware_hint is not None and aware_hint.ambiguous is False and aware_hint.country == "Saudi Arabia"
    assert aware_hint.resolution_mode == "exact_utc"

    # Raw.py foreign-bank-timestamp conflict guard: Maybank MYT (+08:00) screenshot while in Saudi Arabia (+03:00)!
    travel_dir = paths.root.parent / "Travel"
    travel_dir.mkdir(exist_ok=True)
    shutil.copy2(fake_timeline, travel_dir / "Location-Timeline.json")
    mb_raw = paths.account_raw_dir("Accounts/Maybank")
    foreign_ss = _make_img(mb_raw / "maybank_in_ksa.png", ["MAYBANK"])

    def fake_foreign_ocr(p: Path) -> OCRRawResult:
        txt = "Maybank2u Transfer Successful\nDate: 2026-12-22 14:30:00 MYT\nAmount: 50.00 MYR"
        return OCRRawResult("PP-OCR", p, True, txt, txt.splitlines())

    r_raw = raw_module.process_raw_folders(root_dir=paths.root, mock_ppocr=fake_foreign_ocr)
    assert foreign_ss.exists(), "Unconverted foreign bank timestamp must stay pending in Z-Raw!"
    assert any("Foreign bank timestamp detected" in p["reason"] for p in r_raw["pending_verification"])


# =============================================================================
# AUDIT #6 & #7: Genuine Owner Approval & Centralized 13-Step Safe Deletion
# =============================================================================


def test_audit6_and_7_genuine_approval_and_centralized_safe_deletion(sandbox, tmp_path):
    paths, reg, cat = sandbox
    mb_raw = paths.account_raw_dir("Accounts/Maybank")
    raw_file = _make_img(mb_raw / "rec_01.jpg", ["RECEIPT 25.00 MYR"])

    payload = {
        "account_id": "A006",
        "transaction_type": "purchase",
        "title": "Approved Coffee Purchase",
        "local_date": "2026-12-26",
        "local_time": "16:30:00",
        "country": "Malaysia",
        "income_cycle": "25 Dec 2026 - 25 Jan 2027",
        "opening_balance": "500.00",
        "receipt_final_total": "25.00",
        "bank_deduction": "25.00",
        "items": [{"description": "Espresso Beans", "category": "Dining", "subcategory": "Cafés", "pre_tax_price": "25.00", "tax_amount": "0.00", "tax_mode": "exempt", "final_price": "25.00"}],
        "evidence_files": [{"path": str(raw_file), "evidence_type": "Receipt"}],
    }
    payload_path = tmp_path / "payload.json"
    payload_path.write_text(json.dumps(payload), encoding="utf-8")

    # 1) CLI rejects old AI self-approval flags AND rejects commit without persisted --approval-id!
    proc_no_appr = subprocess.run(
        [sys.executable, str(SCRIPTS_DIR / "Transaction.py"), "--root", str(paths.root), "--command", "commit", "--payload", str(payload_path)],
        capture_output=True, text=True,
    )
    assert proc_no_appr.returncode == 1
    assert "approval-id" in proc_no_appr.stdout.lower()

    # 2) Step 1 Prepare proposal via CLI
    proc_prep = subprocess.run(
        [sys.executable, str(SCRIPTS_DIR / "Transaction.py"), "--root", str(paths.root), "--command", "prepare", "--payload", str(payload_path)],
        capture_output=True, text=True,
    )
    assert proc_prep.returncode == 0, proc_prep.stdout + proc_prep.stderr
    prep_data = json.loads(proc_prep.stdout)
    prop_id = prep_data["proposal_id"]
    digest8 = prep_data["payload_sha256"][:8].upper()

    # 3) Owner interactively approves commit -> then tamper payload by 1 cent -> approval MUST BE INVALIDATED!
    appr = record_owner_commit_approval(
        paths, prop_id, owner_confirmation_text=f"APPROVE {digest8}", interactive_confirmed=True
    )
    tampered_payload = dict(payload)
    tampered_payload["verified_total"] = "25.01"
    with pytest.raises(PermissionError, match="APPROVAL INVALIDATED"):
        verify_commit_approval(paths, appr["approval_id"], tampered_payload)

    # 4) Commit with valid un-tampered approval via CLI -> succeeds AND retains raw file!
    proc_commit = subprocess.run(
        [
            sys.executable, str(SCRIPTS_DIR / "Transaction.py"),
            "--root", str(paths.root), "--command", "commit",
            "--proposal-id", prop_id, "--approval-id", appr["approval_id"],
        ],
        capture_output=True, text=True,
    )
    assert proc_commit.returncode == 0, proc_commit.stdout + proc_commit.stderr
    commit_out = json.loads(proc_commit.stdout)
    assert commit_out["ok"] and raw_file.exists(), "Raw file MUST remain retained until separate deletion approval!"

    # 5) Path-escape security tests on centralized deletion guard
    with pytest.raises(UnsafeDeletionPathError):
        assert_safe_z_raw_target(paths, reg, mb_raw / ".." / "2026" / "2026.xlsx")
    with pytest.raises(UnsafeDeletionPathError):
        assert_safe_z_raw_target(paths, reg, paths.account_registry)

    # 6) Delayed evidence review & changed-file abort guard!
    retained = discover_retained_raw_evidence(paths, reg)
    assert len(retained) == 1
    html_rel = retained[0]["html_proof_relative_path"]
    html_sha = retained[0]["html_proof_sha256"]
    ext_backup = paths.root.parent / f"{paths.root.name}_ext_backup"
    ext_html = ext_backup / html_rel
    ext_html.parent.mkdir(parents=True, exist_ok=True)
    shutil.copy2(paths.resolve_relative(html_rel), ext_html)
    reg.set_state("External Backup Root", str(ext_backup))
    del_appr = record_owner_deletion_approval(
        paths,
        transaction_id=commit_out["transaction_id"],
        account_id="A006",
        html_proof_relative_path=html_rel,
        html_proof_sha256=html_sha,
        raw_file_hashes={retained[0]["raw_relative_path"]: retained[0]["sha256"]},
        owner_confirmation_text=f"DELETE {html_sha[:8].upper()}",
        interactive_confirmed=True,
    )

    # Modify raw file by 1 byte AFTER deletion approval -> deletion MUST ABORT!
    orig_bytes = raw_file.read_bytes()
    raw_file.write_bytes(orig_bytes + b"\x00")
    with pytest.raises(ValueError, match="changed after approval"):
        delete_approved_raw_evidence(
            paths, reg, transaction_id=commit_out["transaction_id"], account_id="A006", approval_id=del_appr["approval_id"]
        )
    assert raw_file.exists()

    # Restore exact verified bytes -> delayed cleanup deletes ONLY that approved file without recommitting!
    raw_file.write_bytes(orig_bytes)
    del_res = delete_approved_raw_evidence(
        paths, reg, transaction_id=commit_out["transaction_id"], account_id="A006", approval_id=del_appr["approval_id"]
    )
    assert del_res["ok"] and not raw_file.exists()
    assert paths.resolve_relative(html_rel).exists()


# =============================================================================
# AUDIT #8: Hardened Rollback, Interrupted Deletion, Corrupted N-1 Halt, Relative Checkpoints
# =============================================================================


def test_audit8_hardened_rollback_recovery_and_corrupted_prior_halt(sandbox):
    paths, reg, cat = sandbox
    cycle = "25 Dec 2026 - 25 Jan 2027"
    mb_raw = paths.account_raw_dir("Accounts/Maybank")

    # Commit Tx 01 (healthy) and Tx 02 (healthy)
    _commit(
        paths, reg, cat,
        {
            "account_id": "A006", "transaction_type": "purchase", "title": "Tx One",
            "local_date": "2026-12-26", "local_time": "10:00:00", "country": "Malaysia",
            "income_cycle": cycle, "opening_balance": "1000.00",
            "items": [{"description": "Item 1", "category": "Basic Needs", "subcategory": "Groceries", "pre_tax_price": "10.00", "tax_amount": "0.00", "tax_mode": "exempt", "final_price": "10.00"}],
        },
    )
    _commit(
        paths, reg, cat,
        {
            "account_id": "A006", "transaction_type": "purchase", "title": "Tx Two",
            "local_date": "2026-12-26", "local_time": "11:00:00", "country": "Malaysia",
            "income_cycle": cycle,
            "items": [{"description": "Item 2", "category": "Basic Needs", "subcategory": "Groceries", "pre_tax_price": "20.00", "tax_amount": "0.00", "tax_mode": "exempt", "final_price": "20.00"}],
        },
    )

    # 1) Simulate crash at HTML_GENERATED -> verify checkpoint uses ONLY relative paths (zero absolute paths!)
    ev3 = _make_img(mb_raw / "ev3.jpg", ["RECEIPT 30"])
    with pytest.raises(InterruptedError):
        _commit(
            paths, reg, cat,
            {
                "account_id": "A006", "transaction_type": "purchase", "title": "Tx Three Interrupted",
                "local_date": "2026-12-26", "local_time": "12:00:00", "country": "Malaysia",
                "income_cycle": cycle,
                "items": [{"description": "Item 3", "category": "Basic Needs", "subcategory": "Groceries", "pre_tax_price": "30.00", "tax_amount": "0.00", "tax_mode": "exempt", "final_price": "30.00"}],
                "evidence_files": [{"path": str(ev3), "evidence_type": "Receipt"}],
            },
            simulate_interrupt="HTML_GENERATED",
        )
    cp_file = paths.temporary_dir / "checkpoint_03.json"
    cp_text = cp_file.read_text(encoding="utf-8")
    assert str(paths.root) not in cp_text, "Checkpoint must NOT contain hardcoded absolute paths!"

    # 2) Corrupt Tx 02 (N-1) in canonical Excel -> recovery of Tx 03 MUST HALT instead of proceeding past Tx 02!
    mb_wb_path = paths.account_workbook("Accounts/Maybank", 2026)
    wb = openpyxl.load_workbook(mb_wb_path, data_only=False)
    ws = wb[cycle]
    # Corrupt Tx 02's heading verified total (makes calculated_total != verified_total)
    for r in range(7, ws.max_row + 1):
        if str(ws.cell(r, 2).value or "").startswith("TRANSACTION 02"):
            ws.cell(r, 7, 999.99)
            break
    atomic_save_workbook(wb, mb_wb_path)

    rec_halt = inspect_and_recover_interruption(paths, reg, auto_rollback_incomplete=True)
    assert rec_halt["ok"] is False and rec_halt["halt_required"] is True
    assert rec_halt["reports"][0]["corrupted_prior_transactions"] == ["02"]
    assert rec_halt["reports"][0]["verified_prior_anchor"] == "01"
    assert cp_file.exists(), "Checkpoint must NOT be destroyed while halt is active!"

    # 3) Failed rollback preservation: delete one snapshot backup so rollback fails -> checkpoint MUST stay intact!
    cp_data = json.loads(cp_file.read_text(encoding="utf-8"))
    first_backup = paths.resolve_relative(cp_data["snapshots"][0]["backup_rel"])
    first_backup.unlink()
    rb_fail = rollback_from_checkpoint(paths, cp_file)
    assert rb_fail["ok"] is False and rb_fail["recovery_files_retained"] is True
    assert cp_file.exists(), "Failed rollback MUST retain checkpoint and remaining recovery files!"

    # 4) Interrupted deletion protection: if raw file is ALREADY deleted, rollback MUST preserve finalized HTML proof!
    cp_data2 = json.loads(cp_file.read_text(encoding="utf-8"))
    html_rel = cp_data2["html_proof_rel_path"]
    assert html_rel and paths.resolve_relative(html_rel).exists()
    ev3.unlink()  # Simulate raw file already deleted before crash
    cp_data2["snapshots"] = []  # Clear broken snapshot so rollback finishes
    cp_data2["deleted_raw_files"] = [paths.to_relative_posix(ev3)]
    cp_file.write_text(json.dumps(cp_data2, indent=2), encoding="utf-8")
    rb_prot = rollback_from_checkpoint(paths, cp_file)
    assert html_rel in rb_prot["preserved_html"]
    assert paths.resolve_relative(html_rel).exists(), "Finalized HTML proof MUST NEVER be deleted once raw source is gone!"


# =============================================================================
# AUDIT #9 & #10: Bank Statements (Multi-Year, Immutability) & 14-Page PDF OCR
# =============================================================================


def test_audit9_and_10_bank_statements_and_14_page_pdf(sandbox):
    paths, reg, cat = sandbox
    mb_raw = paths.account_raw_dir("Accounts/Maybank")

    # 1) Bank Statement with UNKNOWN period/year -> NEVER falls back to today().year!
    unk_stmt = _make_multipage_pdf(mb_raw / "unknown_stmt.pdf", [["MAYBANK ACCOUNT STATEMENT", "Opening Balance: 100.00"]])
    insp_unk = inspect_bank_statement(paths, reg, "A006", unk_stmt)
    assert insp_unk.unresolved_placement is True
    assert insp_unk.covered_years == []
    with pytest.raises(ValueError, match="Statement period"):
        finalize_bank_statement(paths, reg, insp_unk, approved=True)

    # 2) Multi-year 14-page synthetic PDF Bank Statement (2026-12-15 to 2027-01-14)!
    pages_14 = [
        [
            "MAYBANK STATEMENT OF ACCOUNT",
            "Statement Period: 2026-12-15 to 2027-01-14",
            "Page 1 of 14 — Opening Balance: 1000.00 MYR",
        ]
    ]
    for p in range(2, 14):
        pages_14.append([f"MAYBANK STATEMENT PAGE {p} OF 14", f"TX LINE {p}: 10.00 MYR"])
    pages_14.append(["MAYBANK STATEMENT PAGE 14 OF 14", "CLOSING BALANCE 880.00 MYR", "END OF STATEMENT MARKER"])

    stmt_14 = _make_multipage_pdf(mb_raw / "Maybank_Dec2026_Jan2027_14pages.pdf", pages_14)

    # Test REAL local offline PP-OCR across ALL 14 pages (NO 10-page truncation!)
    live_paths = ProjectPaths.discover(LIVE_ROOT)
    real_ocr = LocalOCREngine(live_paths)
    if real_ocr.get_ppocr_model_paths()["det"] and real_ocr.get_ppocr_model_paths()["rec"]:
        # Explicit partial batch check (pages 1–3 of 14 -> MUST report incomplete!)
        partial = real_ocr.run_ppocr(stmt_14, start_page=1, end_page=3)
        assert partial.total_pages == 14
        assert partial.processed_pages == [1, 2, 3]
        assert len(partial.skipped_pages) == 11
        assert partial.is_complete is False

        # Complete 14-page run -> processes ALL 14 pages!
        full = real_ocr.run_ppocr(stmt_14)
        assert full.success is True
        assert full.total_pages == 14
        assert len(full.processed_pages) == 14
        assert full.skipped_pages == []
        assert full.is_complete is True
        assert "END OF STATEMENT" in full.raw_text.upper() or "PAGE 14" in full.raw_text.upper()
    else:
        full = OCRRawResult("PP-OCR", stmt_14, True, "MAYBANK\nStatement Period: 2026-12-15 to 2027-01-14", total_pages=14, processed_pages=list(range(1, 15)), skipped_pages=[], is_complete=True)

    # Also test 14-page PDF lossless embedding + ALL 14 offline preview PNGs in HTML proof!
    pdf_copy = mb_raw / "invoice_14pages.pdf"
    shutil.copy2(stmt_14, pdf_copy)
    orig_pdf_sha = sha256_file(pdf_copy)
    r_pdf = _commit(
        paths, reg, cat,
        {
            "account_id": "A006", "transaction_type": "purchase", "title": "14 Page Multi-Page Invoice",
            "local_date": "2026-12-26", "local_time": "10:00:00", "country": "Malaysia",
            "income_cycle": "25 Dec 2026 - 25 Jan 2027", "opening_balance": "1000.00",
            "items": [{"description": "Annual Hardware Bundle", "category": "Technology", "subcategory": "Hardware", "pre_tax_price": "100.00", "tax_amount": "0.00", "tax_mode": "exempt", "final_price": "100.00"}],
            "evidence_files": [{"path": str(pdf_copy), "evidence_type": "Invoice"}],
        },
    )
    html_p = paths.resolve_relative(r_pdf["html_proof"])
    extracted = extract_embedded_files(html_p)
    assert extracted[0]["actual_sha256"] == orig_pdf_sha
    assert extracted[0]["pdf_metadata"]["total_pages"] == 14
    assert extracted[0]["pdf_metadata"]["rendered_preview_pages"] == 14
    assert extracted[0]["pdf_metadata"]["complete_preview"] is True

    # Finalize multi-year bank statement: requires explicit primary_year & approval, no duplication!
    insp_my = inspect_bank_statement(paths, reg, "A006", stmt_14, ocr_result=full)
    assert insp_my.spans_multiple_years is True and insp_my.covered_years == [2026, 2027]
    with pytest.raises(ValueError, match="primary_year"):
        finalize_bank_statement(paths, reg, insp_my, primary_year=None, approved=True)

    fin = finalize_bank_statement(paths, reg, insp_my, primary_year=2026, approved=True)
    assert fin["ok"] and not stmt_14.exists()
    assert fin["statement"]["covered_years"] == [2026, 2027]
    # Verify immutability check passes, and tampering is detected!
    assert verify_finalized_bank_statements(paths, reg)["ok"] is True
    final_bs = paths.resolve_relative(fin["statement"]["relative_path"])
    final_bs.write_bytes(final_bs.read_bytes() + b"TAMPER")
    tamper_check = verify_finalized_bank_statements(paths, reg)
    assert tamper_check["ok"] is False and any("IMMUTABILITY VIOLATION" in e for e in tamper_check["errors"])


# =============================================================================
# AUDIT #11: Real LibreOffice Calc Recalculation Cross-Check
# =============================================================================


def test_audit11_libreoffice_calc_recalculation_cross_check(sandbox):
    soffice = find_libreoffice()
    assert soffice is not None, "LibreOffice Calc must be installed for Audit #11 verification!"
    paths, reg, cat = sandbox
    c1 = "25 Dec 2026 - 25 Jan 2027"
    c2 = "26 Jan 2027 - 25 Feb 2027"

    _commit(
        paths, reg, cat,
        {
            "account_id": "A006", "transaction_type": "income_regular_allowance", "title": "Allowance C1",
            "local_date": "2026-12-25", "local_time": "09:00:00", "country": "Malaysia",
            "income_cycle": c1, "opening_balance": "500.00", "start_new_income_cycle": True,
            "items": [{"description": "Allowance", "category": "Income", "subcategory": "Regular Allowance", "pre_tax_price": "1000.00", "tax_amount": "0.00", "tax_mode": "exempt", "final_price": "1000.00"}],
        },
    )
    r_shared = _commit(
        paths, reg, cat,
        {
            "account_id": "A006", "transaction_type": "shared_payment_i_paid", "title": "Shared Dinner",
            "local_date": "2026-12-26", "local_time": "19:00:00", "country": "Malaysia", "income_cycle": c1,
            "items": [
                {"description": "My Meal", "category": "Dining", "subcategory": "Restaurants", "pre_tax_price": "40.00", "tax_amount": "2.40", "tax_rate_percent": "6", "final_price": "42.40"},
                {"description": "Friend Meal", "category": "Shared Payments", "subcategory": "Advance", "pre_tax_price": "40.00", "tax_amount": "2.40", "tax_rate_percent": "6", "final_price": "42.40"},
            ],
            "obligations": [{"obligation_id": "OB-LO-01", "obligation_type": "receivable_shared", "counterparty": "Ali", "original_amount": "42.40"}],
        },
    )
    # Cross-sheet carry-forward into Cycle 2 inside 2026.xlsx + partial settlement!
    _commit(
        paths, reg, cat,
        {
            "account_id": "A006", "transaction_type": "income_regular_allowance", "title": "Allowance C2",
            "local_date": "2026-12-28", "local_time": "09:00:00", "country": "Malaysia",
            "income_cycle": c2, "balance_before": "1415.20", "start_new_income_cycle": True, "previous_income_cycle": c1,
            "items": [{"description": "Allowance 2", "category": "Income", "subcategory": "Regular Allowance", "pre_tax_price": "500.00", "tax_amount": "0.00", "tax_mode": "exempt", "final_price": "500.00"}],
        },
    )
    _commit(
        paths, reg, cat,
        {
            "account_id": "A006", "transaction_type": "shared_payment_reimbursement", "title": "Partial Reimb From Ali",
            "local_date": "2026-12-29", "local_time": "15:00:00", "country": "Malaysia", "income_cycle": c2,
            "items": [{"description": "Partial Reimb", "category": "Shared Payments", "subcategory": "Reimbursement", "pre_tax_price": "20.00", "tax_amount": "0.00", "tax_mode": "not_applicable", "final_price": "20.00"}],
            "settlement_targets": [{"original_tx_id": r_shared["transaction_id"], "obligation_id": "OB-LO-01", "amount": "20.00"}],
        },
    )

    mb_res = validate_workbook_formulas(paths.account_workbook("Accounts/Maybank", 2026), use_libreoffice_if_available=True)
    assert mb_res.ok and mb_res.libreoffice_checked and mb_res.formula_count >= 35
    master_res = validate_workbook_formulas(paths.master_workbook(2026), use_libreoffice_if_available=True)
    assert master_res.ok and master_res.libreoffice_checked


# =============================================================================
# AUDIT #14: Scripted Interactive CLI End-to-End Test
# =============================================================================


def test_audit14_scripted_interactive_cli_batch_ocr_and_manual_unknown_tax(sandbox, monkeypatch):
    paths, reg, cat = sandbox
    monkeypatch.setenv("MONEY_ACCOUNTING_HEADLESS", "1")
    mb_raw = paths.account_raw_dir("Accounts/Maybank")

    # Place 2 UNRELATED receipts in Maybank Z-Raw
    _make_img(mb_raw / "shop_a.jpg", ["SHOP A"])
    _make_img(mb_raw / "shop_b.jpg", ["SHOP B"])

    ocr_map = {
        "shop_a.jpg": "ALPHA GROCER\nReceipt No: A-1\nDate: 26/12/2026 10:00:00\nRice 1kg  20.00\nSubtotal: 20.00 MYR\nTax 0%: 0.00 MYR\nTotal: 20.00 MYR",
        "shop_b.jpg": "BETA BAKERY\nReceipt No: B-2\nDate: 26/12/2026 10:05:00\nBread Loaf  10.00\nSubtotal: 10.00 MYR\nTax 0%: 0.00 MYR\nTotal: 10.00 MYR",
    }

    def mock_ocr(p: Path) -> OCRRawResult:
        # Match either original name or renamed file referencing A-1 / B-2
        for k, v in ocr_map.items():
            if k in p.name or ("100000" in p.name and k == "shop_a.jpg") or ("100500" in p.name and k == "shop_b.jpg"):
                return OCRRawResult("PaddleOCR-VL", p, True, v, v.splitlines())
        return OCRRawResult("PaddleOCR-VL", p, True, "", [])

    # Dynamic input provider that automatically reads the printed APPROVE <CODE8> token!
    scripted_queue = [
        "1",  # Main menu -> [1] Process Raw Evidence
        "1",  # Grouping menu -> [1] Process each group independently one-by-one
        # --- Group 1 (ALPHA GROCER, 20.00 MYR, OCR pre-populated!) ---
        "1",  # Outgoing
        "1",  # Purchase
        "1",  # Shared payment check -> [1] I paid for myself only
        "",   # Accept OCR Date 2026-12-26
        "",   # Accept OCR Time 10:00:00
        "Malaysia",  # Country
        "",   # Local Timezone (blank)
        "",   # Local UTC Offset (blank)
        "",   # Bank Timestamp (blank)
        "",   # Bank Timezone (blank)
        "",   # GPS Coordinates (blank)
        "",   # Location Name (blank)
        "",   # Accept OCR Title
        "",   # Accept Summary
        "25 Dec 2026 - 25 Jan 2027",  # Income cycle (required — no default!)
        "500.00",  # Opening balance (required — no default!)
        "n",  # Foreign currency purchase? No
        "1", "4",  # Category Basic Needs (1), Subcategory Rice (4) for auto-extracted item 1!
        "", "", "", "",  # Accept OCR receipt sub/tax/total & blank bank deduction
        "",   # Accept verified total 20.00
        "1",  # Stage 6 -> Continue
        "__AUTO_APPROVE__",  # Genuine interactive APPROVE <code8>
        "",   # Stage 10 -> Press Enter to RETAIN raw file
        # --- Group 2 (BETA BAKERY, 10.00 MYR, OCR pre-populated!) ---
        "1",  # Outgoing
        "1",  # Purchase
        "1",  # Shared payment check -> [1] I paid for myself only
        "",   # Accept OCR Date
        "",   # Accept OCR Time
        "Malaysia",
        "", "", "", "", "", "",  # TZ, UTC offset, bank TS/TZ, GPS, location name
        "", "",  # Title, Summary
        "25 Dec 2026 - 25 Jan 2027",
        "n",  # Foreign currency purchase? No
        "1", "1",  # Basic Needs / Groceries for auto-extracted Bread Loaf
        "", "", "", "",
        "",
        "1",  # Stage 6 -> Continue (balance_before automatically 480.00 from Excel!)
        "__AUTO_APPROVE__",
        "",   # Retain raw file
        "0",  # Exit Main Menu
    ]

    captured_stdout = io.StringIO()
    orig_stdout = sys.stdout
    idx_ref = [0]

    def fake_input(prompt_str: str = "") -> str:
        captured_stdout.write(prompt_str)
        if idx_ref[0] >= len(scripted_queue):
            raise EOFError("Scripted CLI inputs exhausted")
        nxt = scripted_queue[idx_ref[0]]
        idx_ref[0] += 1
        if nxt == "__AUTO_APPROVE__":
            # Extract exact APPROVE <CODE8> from interactive prompt printed just before
            import re

            m = re.findall(r"APPROVE ([0-9A-F]{8})", captured_stdout.getvalue())
            assert m, f"Expected APPROVE token in output:\n{captured_stdout.getvalue()[-600:]}"
            return f"APPROVE {m[-1]}"
        return nxt

    monkeypatch.setattr("builtins.input", fake_input)
    monkeypatch.setattr(sys, "stdout", captured_stdout)
    try:
        rc = tx_module.run_interactive_menu(
            root_dir=paths.root,
            ocr_engine=LocalOCREngine(paths, mock_ppocr=mock_ocr, mock_vl=mock_ocr),
        )
    finally:
        monkeypatch.setattr(sys, "stdout", orig_stdout)

    assert rc == 0
    # Verify BOTH independent transactions were committed separately with exact running balances (500 -> 480 -> 470)!
    mb_txs, f_res = parse_canonical_workbook(paths.account_workbook("Accounts/Maybank", 2026), reg.get_account("A006"), project_root=paths.root)
    assert f_res.ok
    assert len(mb_txs) == 2
    assert mb_txs[0].verified_total == Decimal("20.00") and mb_txs[0].balance_after == Decimal("480.00")
    assert mb_txs[1].verified_total == Decimal("10.00") and mb_txs[1].balance_after == Decimal("470.00")
    # Both raw files retained in Z-Raw because owner pressed Enter at Stage 10!
    assert len(discover_retained_raw_evidence(paths, reg)) == 2
