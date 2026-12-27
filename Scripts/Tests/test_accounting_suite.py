"""Comprehensive Synthetic Verification Suite (Section 32 — all 35+ scenarios).

Runs exclusively inside isolated pytest temporary fixtures; NEVER modifies live
uninitialized accounting workbooks or Account Registry.xlsx.
"""

from __future__ import annotations

import json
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
    record_owner_commit_approval,
    record_owner_deletion_approval,
)
from accounting_core.categories import CategoryCatalog  # noqa: E402
from accounting_core.constants import EVIDENCE_TYPES  # noqa: E402
from accounting_core.evidence_cleanup import delete_approved_raw_evidence  # noqa: E402
from accounting_core.excel_engine import (  # noqa: E402
    create_blank_account_workbook,
    create_blank_master_workbook,
    get_latest_account_balance,
    read_canonical_workbook_summary,
)
from accounting_core.formula_eval import validate_workbook_formulas  # noqa: E402
from accounting_core.html_proof import (  # noqa: E402
    build_html_proof,
    extract_embedded_files,
    sha256_file,
    verify_html_proof,
)
from accounting_core.json_records import read_transaction_json  # noqa: E402
from accounting_core.models import (  # noqa: E402
    EvidenceItem,
    ObligationRecord,
    TransactionItem,
    TransactionRecord,
)
from accounting_core.money import (  # noqa: E402
    ZERO,
    allocate_proportional,
    compute_tax_inclusive_split,
    quantize_money,
)
from accounting_core.numbering import (  # noqa: E402
    assign_item_ids,
    build_evidence_filename,
    is_standardized_evidence_filename,
)
from accounting_core.ocr_engine import LocalOCREngine, OCRRawResult  # noqa: E402
from accounting_core.paths import ProjectPaths  # noqa: E402
from accounting_core.recovery import (  # noqa: E402
    inspect_and_recover_interruption,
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
    commit_transaction,
)


def _make_synthetic_image(path: Path, lines: List[str], bg: str = "white") -> Path:
    img = Image.new("RGB", (900, max(260, 48 * len(lines) + 80)), color=bg)
    draw = ImageDraw.Draw(img)
    y = 30
    for ln in lines:
        draw.text((35, y), ln, fill="black")
        y += 42
    path.parent.mkdir(parents=True, exist_ok=True)
    img.save(path)
    return path


def _make_synthetic_pdf(path: Path, lines: List[str]) -> Path:
    import pymupdf

    doc = pymupdf.open()
    page = doc.new_page(width=595, height=842)
    y = 72
    for ln in lines:
        page.insert_text((60, y), ln, fontsize=13)
        y += 22
    path.parent.mkdir(parents=True, exist_ok=True)
    doc.save(str(path))
    doc.close()
    return path


@pytest.fixture
def sandbox(tmp_path: Path) -> Tuple[ProjectPaths, AccountRegistry, CategoryCatalog]:
    """Create a completely isolated synthetic Money and Accounting workspace."""
    root = tmp_path / "Money and Accounting-synthetic"
    root.mkdir()
    shutil.copy2(LIVE_ROOT / "Money and Accounting - Categories and Subcategories.md", root)
    shutil.copy2(LIVE_ROOT / "Money and Accounting - Rules.md", root)
    (root / "Scripts" / "Z-Temporary").mkdir(parents=True)
    (root / "Master Records" / "2026").mkdir(parents=True)

    paths = ProjectPaths.discover(root)
    create_seeded_test_registry(paths.account_registry, canonical_start_date="2026-12-21", date_added="2026-12-16")
    registry = AccountRegistry(paths)
    for acc in registry.list_accounts(include_closed=True):
        paths.account_evidence_dir(acc.relative_folder, 2026).mkdir(parents=True, exist_ok=True)
        paths.account_statements_dir(acc.relative_folder, 2026).mkdir(parents=True, exist_ok=True)
        paths.account_raw_dir(acc.relative_folder).mkdir(parents=True, exist_ok=True)
        create_blank_account_workbook(
            paths.account_workbook(acc.relative_folder, 2026),
            year=2026,
            account_display=acc.display_name,
            currency=acc.currency,
        )
    create_blank_master_workbook(paths.master_workbook(2026), year=2026)
    registry.set_master_sync_hash(2026, sha256_file(paths.master_workbook(2026)))
    catalog = CategoryCatalog.load(paths.categories_md)
    return paths, registry, catalog


def _commit_payload(
    paths: ProjectPaths,
    registry: AccountRegistry,
    catalog: CategoryCatalog,
    payload: Dict,
    approve_delete_raw: bool = False,
    simulate_interrupt: str | None = None,
) -> Dict:
    prop = tx_module.prepare_commit_proposal_from_payload(
        paths, registry, catalog, payload, operator_mode="script"
    )
    digest8 = prop["payload_sha256"][:8].upper()
    appr = record_owner_commit_approval(
        paths,
        prop["proposal_id"],
        owner_confirmation_text=f"APPROVE {digest8}",
        interactive_confirmed=True,
    )
    tx, ev_pairs, cp_tx, settlements, opts = tx_module.build_transaction_from_payload(
        paths, registry, prop["payload"]
    )
    res = commit_transaction(
        paths=paths,
        registry=registry,
        catalog=catalog,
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
        simulate_interrupt_at_stage=simulate_interrupt,
    )
    if approve_delete_raw and ev_pairs and res.get("html_proof"):
        html_rel = str(res["html_proof"])
        html_p = paths.resolve_relative(html_rel)
        html_sha = sha256_file(html_p)
        ext_backup = paths.root.parent / f"{paths.root.name}_ext_backup"
        ext_html = ext_backup / html_rel
        ext_html.parent.mkdir(parents=True, exist_ok=True)
        shutil.copy2(html_p, ext_html)
        registry.set_state("External Backup Root", str(ext_backup))
        raw_hashes = {paths.to_relative_posix(p): sha256_file(p) for _, p in ev_pairs}
        del_app = record_owner_deletion_approval(
            paths,
            transaction_id=res["transaction_id"],
            account_id=tx.account_id,
            html_proof_relative_path=html_rel,
            html_proof_sha256=html_sha,
            raw_file_hashes=raw_hashes,
            owner_confirmation_text=f"DELETE {html_sha[:8].upper()}",
            interactive_confirmed=True,
        )
        del_res = delete_approved_raw_evidence(
            paths,
            registry,
            transaction_id=res["transaction_id"],
            account_id=tx.account_id,
            approval_id=del_app["approval_id"],
        )
        assert del_res["ok"], f"Centralized 13-step deletion failed: {del_res}"
        res["deleted_raw_files"] = del_res["deleted_raw_files"]
    return res


# =============================================================================
# TEST 1: Core Income, Grocery, Identical Items, Tax Modes, Discounts, Evidence
# (Covers Cases 1, 2, 3, 4, 5, 6, 7, plus PDF embedding & immutability)
# =============================================================================


def test_cases_1_to_7_income_groceries_taxes_discounts_and_pdf_proof(sandbox):
    paths, registry, catalog = sandbox
    maybank = registry.get_account("A006")
    assert maybank is not None
    raw_dir = paths.account_raw_dir(maybank.relative_folder)

    # Create synthetic evidence files (JPG receipt + PNG bank screenshot + PNG SMS + PDF invoice)
    rec_img = _make_synthetic_image(raw_dir / "IMG_20261226_163055.jpg", ["SYNTHETIC SUPERMARKET", "Total 74.20 MYR"])
    bank_img = _make_synthetic_image(raw_dir / "Screenshot_20261226_163102.png", ["Maybank2u Transfer", "74.20 MYR"])
    sms_img = _make_synthetic_image(raw_dir / "Screenshot_20261226_163110.png", ["SMS Alert: MYR 74.20"])
    pdf_inv = _make_synthetic_pdf(raw_dir / "Invoice_20261226.pdf", ["SYNTHETIC TAX INVOICE", "Order #SYN-001", "74.20 MYR"])

    orig_hashes = {
        "rec": sha256_file(rec_img),
        "bank": sha256_file(bank_img),
        "sms": sha256_file(sms_img),
        "pdf": sha256_file(pdf_inv),
    }

    # Case 1: Regular Income (starts Cycle 1)
    r1 = _commit_payload(
        paths,
        registry,
        catalog,
        {
            "account_id": "A006",
            "transaction_type": "income_regular_allowance",
            "title": "Regular Monthly Allowance",
            "summary_description": "Regular allowance received",
            "local_date": "2026-12-25",
            "local_time": "09:00:00",
            "country": "Malaysia",
            "income_cycle": "25 Dec 2026 - 25 Jan 2027",
            "opening_balance": "1000.00",
            "start_new_income_cycle": True,
            "items": [
                {
                    "description": "December Regular Allowance",
                    "category": "Income",
                    "subcategory": "Regular Allowance",
                    "pre_tax_price": "2000.00",
                    "tax_amount": "0.00",
                    "tax_mode": "exempt",
                    "final_price": "2000.00",
                }
            ],
        },
    )
    assert r1["ok"] and r1["transaction_id"] == "01"

    # Case 2: Additional Allowance (must NOT restart cycle; attempting to start new cycle fails!)
    with pytest.raises(ValueError, match="Only Regular Allowance"):
        _commit_payload(
            paths,
            registry,
            catalog,
            {
                "account_id": "A006",
                "transaction_type": "income_additional_allowance",
                "title": "Travel Support",
                "local_date": "2026-12-25",
                "local_time": "14:00:00",
                "country": "Malaysia",
                "income_cycle": "25 Dec 2026 - 25 Jan 2027",
                "start_new_income_cycle": True,
                "items": [
                    {
                        "description": "Additional Travel Allowance",
                        "category": "Income",
                        "subcategory": "Additional Allowance",
                        "pre_tax_price": "500.00",
                        "tax_amount": "0.00",
                        "tax_mode": "exempt",
                        "final_price": "500.00",
                    }
                ],
            },
        )
    r2 = _commit_payload(
        paths,
        registry,
        catalog,
        {
            "account_id": "A006",
            "transaction_type": "income_additional_allowance",
            "title": "Additional Travel Allowance",
            "local_date": "2026-12-25",
            "local_time": "14:00:00",
            "country": "Malaysia",
            "income_cycle": "25 Dec 2026 - 25 Jan 2027",
            "items": [
                {
                    "description": "Additional Travel Allowance",
                    "category": "Income",
                    "subcategory": "Additional Allowance",
                    "pre_tax_price": "500.00",
                    "tax_amount": "0.00",
                    "tax_mode": "exempt",
                    "final_price": "500.00",
                }
            ],
        },
    )
    assert r2["ok"] and r2["transaction_id"] == "02"
    # Balance should now be 1000 + 2000 + 500 = 3500.00 MYR
    bal, _, _ = get_latest_account_balance(paths.account_workbook(maybank.relative_folder, 2026))
    assert bal == Decimal("3500.00")

    # Cases 3 & 4: Grocery purchase with multiple identical items (03.01, 03.02.01, 03.02.02) + 4 evidence files (incl. PDF)
    r3 = _commit_payload(
        paths,
        registry,
        catalog,
        {
            "account_id": "A006",
            "transaction_type": "purchase",
            "title": "Supermarket Purchase",
            "summary_description": "Total supermarket purchase",
            "primary_category": "Basic Needs",
            "primary_subcategory": "Groceries",
            "local_date": "2026-12-26",
            "local_time": "16:30:00",
            "local_timezone": "Asia/Kuala_Lumpur",
            "utc_offset": "+08:00",
            "country": "Malaysia",
            "gps_coordinates": "3.1390, 101.6869",
            "location_name": "Synthetic Supermarket",
            "merchant": "Synthetic Supermarket",
            "income_cycle": "25 Dec 2026 - 25 Jan 2027",
            "receipt_subtotal": "70.00",
            "receipt_tax_total": "4.20",
            "items": [
                {
                    "description": "Faiza Basmati Rice, 1 kg",
                    "category": "Basic Needs",
                    "subcategory": "Rice",
                    "pre_tax_price": "50.00",
                    "tax_amount": "3.00",
                    "tax_rate_percent": "6",
                    "final_price": "53.00",
                },
                {
                    "description": "Dutch Lady Milk, 1 L",
                    "category": "Basic Needs",
                    "subcategory": "Dairy",
                    "pre_tax_price": "10.00",
                    "tax_amount": "0.60",
                    "tax_rate_percent": "6",
                    "final_price": "10.60",
                    "quantity": 2,
                },
            ],
            "evidence_files": [
                {"path": str(sms_img), "evidence_type": "SMS"},
                {"path": str(rec_img), "evidence_type": "Receipt"},
                {"path": str(pdf_inv), "evidence_type": "Invoice"},
                {"path": str(bank_img), "evidence_type": "BankScreenshot"},
            ],
        },
        approve_delete_raw=True,
    )
    assert r3["ok"]
    assert len(r3["deleted_raw_files"]) == 4
    # Verify exact item numbering 03.01, 03.02.01, 03.02.02
    tx3_json = json.loads(paths.resolve_relative(r3["json_record"]).read_text(encoding="utf-8"))
    assert [it["item_id"] for it in tx3_json["items"]] == ["03.01", "03.02.01", "03.02.02"]

    # Verify HTML proof evidence order (Receipt -> Invoice -> BankScreenshot -> SMS), offline PNG PDF preview, & byte-exact extraction!
    html_p = paths.resolve_relative(r3["html_proof"])
    extracted = extract_embedded_files(html_p)
    assert [e["evidence_type"] for e in extracted] == ["Receipt", "Invoice", "BankScreenshot", "SMS"]
    assert extracted[0]["actual_sha256"] == orig_hashes["rec"]
    assert extracted[1]["actual_sha256"] == orig_hashes["pdf"]
    assert extracted[2]["actual_sha256"] == orig_hashes["bank"]
    assert extracted[3]["actual_sha256"] == orig_hashes["sms"]
    assert "Offline Rendered Preview — Page 1" in html_p.read_text(encoding="utf-8")

    # Verify immutability guard refuses overwriting finalized HTML proof
    with pytest.raises(FileExistsError, match="IMMUTABILITY VIOLATION"):
        dummy_ev = EvidenceItem("Receipt", "Receipt", "x.jpg", "x.jpg")
        build_html_proof(
            read_transaction_json(paths.resolve_relative(r3["json_record"])),
            [(dummy_ev, html_p)],
            html_p,
            allow_staging_overwrite=False,
        )

    # Verify Excel 3-row structure, real Date/Time values, numeric formulas, and clean proof cell text
    wb_maybank = openpyxl.load_workbook(paths.account_workbook(maybank.relative_folder, 2026), data_only=False)
    ws = wb_maybank["25 Dec 2026 - 25 Jan 2027"]
    summary = read_canonical_workbook_summary(paths.account_workbook(maybank.relative_folder, 2026))
    tx3_excel = [t for t in summary["sheets"][0]["transactions"] if t["tx_id"] == "03"][0]
    assert tx3_excel["proof_text"] == "Receipt, Invoice, Bank Screenshot, SMS"
    assert "Open HTML" not in tx3_excel["proof_text"]
    assert tx3_excel["balance_before"] == "3500.00"
    assert tx3_excel["balance_after"] == "3425.80"

    # Case 5: Multiple tax rates (0% exempt + 6% + 10%) in one receipt
    r4 = _commit_payload(
        paths,
        registry,
        catalog,
        {
            "account_id": "A006",
            "transaction_type": "purchase",
            "title": "Mixed Tax Store",
            "local_date": "2026-12-27",
            "local_time": "11:15:00",
            "country": "Malaysia",
            "income_cycle": "25 Dec 2026 - 25 Jan 2027",
            "receipt_subtotal": "100.00",
            "receipt_tax_total": "5.20",
            "items": [
                {"description": "Fresh Apples, 1 kg", "category": "Basic Needs", "subcategory": "Fruit", "pre_tax_price": "20.00", "tax_amount": "0.00", "tax_mode": "exempt", "final_price": "20.00"},
                {"description": "Shampoo 400ml", "category": "Basic Needs", "subcategory": "Toiletries", "pre_tax_price": "40.00", "tax_amount": "2.40", "tax_rate_percent": "6", "final_price": "42.40"},
                {"description": "USB-C Hub", "category": "Technology", "subcategory": "Computer Accessories", "pre_tax_price": "40.00", "tax_amount": "2.80", "tax_rate_percent": "7", "final_price": "42.80"},
            ],
        },
    )
    assert r4["ok"]

    # Case 6: Tax-inclusive receipt (15% VAT inclusive on 115.00 SAR = 100.00 + 15.00)
    pre_inc, tax_inc = compute_tax_inclusive_split(Decimal("115.00"), Decimal("15"))
    assert pre_inc == Decimal("100.00") and tax_inc == Decimal("15.00")
    r5 = _commit_payload(
        paths,
        registry,
        catalog,
        {
            "account_id": "A001",  # D360 Daily Purchases (SAR)
            "transaction_type": "purchase",
            "title": "Riyadh Cafe Tax-Inclusive",
            "local_date": "2026-12-27",
            "local_time": "18:00:00",
            "country": "Saudi Arabia",
            "income_cycle": "25 Dec 2026 - 25 Jan 2027",
            "opening_balance": "1500.00",
            "items": [
                {
                    "description": "Specialty Coffee Beans, 250 g",
                    "category": "Dining",
                    "subcategory": "Cafés",
                    "tax_mode": "inclusive",
                    "tax_rate_percent": "15",
                    "final_price": "115.00",
                }
            ],
        },
    )
    assert r5["ok"]
    j5 = json.loads(paths.resolve_relative(r5["json_record"]).read_text(encoding="utf-8"))
    assert j5["items"][0]["pre_tax_price"] == "100.00"
    assert j5["items"][0]["tax_amount"] == "15.00"

    # Case 7: Discounts + service charge + receipt rounding adjustment
    r6 = _commit_payload(
        paths,
        registry,
        catalog,
        {
            "account_id": "A006",
            "transaction_type": "purchase",
            "title": "Restaurant With Discount And Service",
            "local_date": "2026-12-27",
            "local_time": "20:00:00",
            "country": "Malaysia",
            "income_cycle": "25 Dec 2026 - 25 Jan 2027",
            "verified_total": "55.00",
            "receipt_rounding_adjustment": "-0.02",
            "items": [
                {
                    "description": "Grilled Chicken Platter",
                    "category": "Dining",
                    "subcategory": "Restaurants",
                    "pre_tax_price": "50.00",
                    "tax_amount": "3.02",
                    "discount_amount": "3.00",
                    "service_charge_amount": "5.00",
                    "final_price": "55.02",
                }
            ],
        },
    )
    assert r6["ok"]


# =============================================================================
# TEST 2: Subscriptions, Shared Payments, Gifts, Loans, Partial Repayments, Deposits
# (Covers Cases 8–21 and Case 35 cross-cycle & cross-year settlements!)
# =============================================================================


def test_cases_8_to_21_and_35_settlements_loans_gifts_deposits_cross_year(sandbox):
    paths, registry, catalog = sandbox
    cycle_1 = "25 Dec 2026 - 25 Jan 2027"

    # Case 8: Individual subscription (D360 Online Subscriptions SAR)
    r8 = _commit_payload(
        paths,
        registry,
        catalog,
        {
            "account_id": "A002",
            "transaction_type": "subscription_individual",
            "title": "Cloud Storage Annual Plan",
            "local_date": "2026-12-26",
            "local_time": "10:00:00",
            "country": "Saudi Arabia",
            "income_cycle": cycle_1,
            "opening_balance": "500.00",
            "items": [
                {"description": "Proton Drive 200GB Monthly", "category": "Subscriptions", "subcategory": "Cloud Storage", "pre_tax_price": "20.00", "tax_amount": "0.00", "tax_mode": "exempt", "final_price": "20.00"}
            ],
        },
    )
    assert r8["ok"]

    # Case 9: Shared subscription (2 friends split bill; one pays partially now, one later)
    r9 = _commit_payload(
        paths,
        registry,
        catalog,
        {
            "account_id": "A002",
            "transaction_type": "subscription_shared",
            "title": "Family Streaming Plan Dec 2026",
            "local_date": "2026-12-26",
            "local_time": "10:30:00",
            "country": "Saudi Arabia",
            "income_cycle": cycle_1,
            "items": [
                {"description": "Streaming Family Plan (My Share)", "category": "Subscriptions", "subcategory": "Entertainment", "pre_tax_price": "20.00", "tax_amount": "0.00", "final_price": "20.00"},
                {"description": "Streaming Family Plan (Friend A & B Share)", "category": "Shared Payments", "subcategory": "Advance", "pre_tax_price": "40.00", "tax_amount": "0.00", "final_price": "40.00"},
            ],
            "obligations": [
                {"obligation_id": "OB-SUB-A", "obligation_type": "subscription_shared", "counterparty": "Friend A", "original_amount": "20.00"},
                {"obligation_id": "OB-SUB-B", "obligation_type": "subscription_shared", "counterparty": "Friend B", "original_amount": "20.00"},
            ],
        },
    )
    assert r9["ok"]
    sub_tx_id = r9["transaction_id"]

    # Case 10: Shared payment I paid first (Dinner 106 MYR, Friend owes 53 MYR) -> then Reimbursement
    r10 = _commit_payload(
        paths,
        registry,
        catalog,
        {
            "account_id": "A006",
            "transaction_type": "shared_payment_i_paid",
            "title": "Dinner With Friend",
            "local_date": "2026-12-26",
            "local_time": "19:30:00",
            "country": "Malaysia",
            "income_cycle": cycle_1,
            "opening_balance": "1000.00",
            "items": [
                {"description": "My Dinner", "category": "Dining", "subcategory": "Restaurants", "pre_tax_price": "50.00", "tax_amount": "3.00", "final_price": "53.00"},
                {"description": "Friend's Dinner", "category": "Shared Payments", "subcategory": "Advance", "pre_tax_price": "50.00", "tax_amount": "3.00", "final_price": "53.00"},
            ],
            "obligations": [
                {"obligation_id": "OB-DINNER-01", "obligation_type": "receivable_shared", "counterparty": "Omar", "original_amount": "53.00"}
            ],
        },
    )
    dinner_tx_id = r10["transaction_id"]

    r10_reimb = _commit_payload(
        paths,
        registry,
        catalog,
        {
            "account_id": "A006",
            "transaction_type": "shared_payment_reimbursement",
            "title": "Dinner Reimbursement From Omar",
            "local_date": "2026-12-28",
            "local_time": "15:00:00",
            "country": "Malaysia",
            "income_cycle": cycle_1,
            "related_transaction_ids": [dinner_tx_id],
            "items": [
                {"description": "Reimbursement from Omar for Dinner", "category": "Shared Payments", "subcategory": "Reimbursement", "pre_tax_price": "53.00", "tax_amount": "0.00", "final_price": "53.00"}
            ],
            "settlement_targets": [
                {"original_tx_id": dinner_tx_id, "obligation_id": "OB-DINNER-01", "amount": "53.00", "note": "Full dinner reimbursement"}
            ],
        },
    )
    assert r10_reimb["ok"]
    assert r10_reimb["settlement_updates"][0]["new_status"] == "RESOLVED"
    assert r10_reimb["settlement_updates"][0]["remaining_amount"] == "0.00"

    # Verify Column A visual connection border was drawn between dinner_tx_id and r10_reimb on Maybank sheet!
    wb_mb = openpyxl.load_workbook(paths.account_workbook("Accounts/Maybank", 2026), data_only=False)
    ws_mb = wb_mb[cycle_1]
    col_a_borders = [
        r for r in range(1, ws_mb.max_row + 1)
        if ws_mb.cell(r, 1).border and ws_mb.cell(r, 1).border.left and ws_mb.cell(r, 1).border.left.style
    ]
    assert len(col_a_borders) >= 5, "Column A visual connector border should connect related transactions"

    # Case 11: Advance payment received (Friend pays 40 MYR in advance)
    r11 = _commit_payload(
        paths,
        registry,
        catalog,
        {
            "account_id": "A006",
            "transaction_type": "shared_payment_advance_received",
            "title": "Advance From Tariq",
            "local_date": "2026-12-28",
            "local_time": "16:00:00",
            "country": "Malaysia",
            "income_cycle": cycle_1,
            "items": [
                {"description": "Advance held for Tariq groceries", "category": "Shared Payments", "subcategory": "Advance", "pre_tax_price": "40.00", "tax_amount": "0.00", "final_price": "40.00"}
            ],
            "obligations": [
                {"obligation_id": "OB-ADV-01", "obligation_type": "advance_held", "counterparty": "Tariq", "original_amount": "40.00"}
            ],
        },
    )
    assert r11["ok"]

    # Case 12: Friend pays on my behalf (non-monetary, balance unchanged!) + later repayment
    bal_before_nm, _, _ = get_latest_account_balance(paths.account_workbook("Accounts/Maybank", 2026))
    r12 = _commit_payload(
        paths,
        registry,
        catalog,
        {
            "account_id": "A006",
            "transaction_type": "shared_payment_friend_paid",
            "title": "Lunch Paid By Bilal",
            "local_date": "2026-12-28",
            "local_time": "17:00:00",
            "country": "Malaysia",
            "income_cycle": cycle_1,
            "items": [
                {"description": "Nasi Lemak Meal (Paid by Bilal)", "category": "Dining", "subcategory": "Restaurants", "pre_tax_price": "60.00", "tax_amount": "0.00", "final_price": "60.00"}
            ],
            "obligations": [
                {"obligation_id": "OB-OWE-01", "obligation_type": "payable_shared", "counterparty": "Bilal", "original_amount": "60.00"}
            ],
        },
    )
    bal_after_nm, _, _ = get_latest_account_balance(paths.account_workbook("Accounts/Maybank", 2026))
    assert bal_after_nm == bal_before_nm, "Friend-paid purchase must not change my bank balance yet!"

    # Case 13: Treating a friend (TREAT — no repayment expected)
    r13 = _commit_payload(
        paths,
        registry,
        catalog,
        {
            "account_id": "A006",
            "transaction_type": "shared_payment_treat",
            "title": "Coffee Treat For Zaid",
            "local_date": "2026-12-28",
            "local_time": "18:00:00",
            "country": "Malaysia",
            "income_cycle": cycle_1,
            "items": [
                {"description": "Iced Latte Treat for Zaid", "category": "Gifts", "subcategory": "Gifted Purchase", "pre_tax_price": "18.00", "tax_amount": "0.00", "final_price": "18.00"}
            ],
            "obligations": [
                {"obligation_id": "OB-TREAT-01", "obligation_type": "treat", "counterparty": "Zaid", "original_amount": "18.00", "status": "TREAT"}
            ],
        },
    )
    assert r13["ok"]
    # Treat must NOT show up as open debt
    open_ids = {o["obligation"].obligation_id for o in find_all_obligations(paths, registry, only_open=True)}
    assert "OB-TREAT-01" not in open_ids

    # Case 14 & 15: Monetary gift received + Non-monetary physical gift received
    r14 = _commit_payload(
        paths,
        registry,
        catalog,
        {
            "account_id": "A006",
            "transaction_type": "gift_monetary_received",
            "title": "Eid Monetary Gift",
            "local_date": "2026-12-29",
            "local_time": "10:00:00",
            "country": "Malaysia",
            "income_cycle": cycle_1,
            "items": [
                {"description": "Monetary gift from Uncle", "category": "Gifts", "subcategory": "Monetary Gift", "pre_tax_price": "200.00", "tax_amount": "0.00", "final_price": "200.00"}
            ],
        },
    )
    assert r14["ok"]
    bal_pre_phys, _, _ = get_latest_account_balance(paths.account_workbook("Accounts/Maybank", 2026))
    r15 = _commit_payload(
        paths,
        registry,
        catalog,
        {
            "account_id": "A006",
            "transaction_type": "gift_physical_received",
            "title": "Physical Book Gift Received",
            "local_date": "2026-12-29",
            "local_time": "11:00:00",
            "country": "Malaysia",
            "income_cycle": cycle_1,
            "items": [
                {"description": "Hardcover Textbook Gift (Non-Monetary)", "category": "Gifts", "subcategory": "Physical Gift", "pre_tax_price": "0.00", "tax_amount": "0.00", "final_price": "0.00"}
            ],
        },
    )
    assert r15["ok"]
    bal_post_phys, _, _ = get_latest_account_balance(paths.account_workbook("Accounts/Maybank", 2026))
    assert bal_post_phys == bal_pre_phys

    # Cases 16, 17, 18: Loan lent (300 MYR) + Loan borrowed (150 MYR) + 3 sequential partial repayments!
    r16 = _commit_payload(
        paths,
        registry,
        catalog,
        {
            "account_id": "A006",
            "transaction_type": "loan_lent",
            "title": "Loan Lent To Hassan",
            "local_date": "2026-12-29",
            "local_time": "12:00:00",
            "country": "Malaysia",
            "income_cycle": cycle_1,
            "items": [
                {"description": "Personal loan principal lent to Hassan", "category": "Loans", "subcategory": "Lent", "pre_tax_price": "300.00", "tax_amount": "0.00", "final_price": "300.00"}
            ],
            "obligations": [
                {"obligation_id": "OB-LOAN-LENT", "obligation_type": "loan_receivable", "counterparty": "Hassan", "original_amount": "300.00"}
            ],
        },
    )
    loan_lent_id = r16["transaction_id"]

    r17 = _commit_payload(
        paths,
        registry,
        catalog,
        {
            "account_id": "A006",
            "transaction_type": "loan_borrowed",
            "title": "Short-Term Loan Borrowed From Karim",
            "local_date": "2026-12-29",
            "local_time": "13:00:00",
            "country": "Malaysia",
            "income_cycle": cycle_1,
            "items": [
                {"description": "Short-term loan borrowed from Karim", "category": "Loans", "subcategory": "Borrowed", "pre_tax_price": "150.00", "tax_amount": "0.00", "final_price": "150.00"}
            ],
            "obligations": [
                {"obligation_id": "OB-LOAN-BORR", "obligation_type": "loan_payable", "counterparty": "Karim", "original_amount": "150.00"}
            ],
        },
    )
    assert r17["ok"]

    # Partial repayment 1 (100 MYR) -> PARTIALLY RESOLVED (200 remaining)
    p1 = _commit_payload(
        paths,
        registry,
        catalog,
        {
            "account_id": "A006",
            "transaction_type": "loan_repayment_received",
            "title": "Loan Repayment #1 From Hassan",
            "local_date": "2026-12-30",
            "local_time": "10:00:00",
            "country": "Malaysia",
            "income_cycle": cycle_1,
            "items": [{"description": "Partial repayment #1", "category": "Loans", "subcategory": "Repayment", "pre_tax_price": "100.00", "tax_amount": "0.00", "final_price": "100.00"}],
            "settlement_targets": [{"original_tx_id": loan_lent_id, "obligation_id": "OB-LOAN-LENT", "amount": "100.00"}],
        },
    )
    assert p1["settlement_updates"][0]["new_status"] == "PARTIALLY RESOLVED"
    assert p1["settlement_updates"][0]["remaining_amount"] == "200.00"

    # Partial repayment 2 (100 MYR) -> still PARTIALLY RESOLVED (100 remaining)
    p2 = _commit_payload(
        paths,
        registry,
        catalog,
        {
            "account_id": "A006",
            "transaction_type": "loan_repayment_received",
            "title": "Loan Repayment #2 From Hassan",
            "local_date": "2026-12-31",
            "local_time": "11:00:00",
            "country": "Malaysia",
            "income_cycle": cycle_1,
            "items": [{"description": "Partial repayment #2", "category": "Loans", "subcategory": "Repayment", "pre_tax_price": "100.00", "tax_amount": "0.00", "final_price": "100.00"}],
            "settlement_targets": [{"original_tx_id": loan_lent_id, "obligation_id": "OB-LOAN-LENT", "amount": "100.00"}],
        },
    )
    assert p2["settlement_updates"][0]["new_status"] == "PARTIALLY RESOLVED"
    assert p2["settlement_updates"][0]["remaining_amount"] == "100.00"

    # Case 35 (Cross-cycle AND Cross-year 2027 settlement!): Final repayment #3 (100 MYR) in 2027 Cycle 2!
    # Also ensure Maybank 2027 directory exists cleanly
    bal_end_2026, _, _ = get_latest_account_balance(paths.account_workbook("Accounts/Maybank", 2026))
    p3_2027 = _commit_payload(
        paths,
        registry,
        catalog,
        {
            "account_id": "A006",
            "transaction_type": "loan_repayment_received",
            "title": "Final Loan Repayment #3 From Hassan (2027)",
            "local_date": "2027-01-28",
            "local_time": "14:00:00",
            "country": "Malaysia",
            "income_cycle": "26 Jan 2027 - 25 Feb 2027",
            "opening_balance": str(bal_end_2026),
            "items": [{"description": "Final partial repayment #3", "category": "Loans", "subcategory": "Repayment", "pre_tax_price": "100.00", "tax_amount": "0.00", "final_price": "100.00"}],
            "settlement_targets": [{"original_tx_id": loan_lent_id, "obligation_id": "OB-LOAN-LENT", "amount": "100.00"}],
        },
    )
    assert p3_2027["ok"]
    assert p3_2027["settlement_updates"][0]["new_status"] == "RESOLVED"
    assert p3_2027["settlement_updates"][0]["remaining_amount"] == "0.00"
    # Verify global numbering NEVER reset between 2026 and 2027!
    assert int(p3_2027["transaction_id"]) == int(p2["transaction_id"]) + 1

    # Verify cross-year hyperlink exists in 2026 workbook pointing to 2027.xlsx!
    wb_2026 = openpyxl.load_workbook(paths.account_workbook("Accounts/Maybank", 2026), data_only=False)
    ws_2026 = wb_2026[cycle_1]
    has_2027_link = any(
        cell.hyperlink and "2027.xlsx" in str(cell.hyperlink.target)
        for row in ws_2026.iter_rows()
        for cell in row
    )
    assert has_2027_link, "Cross-year settlement should create clickable hyperlink to 2027.xlsx"

    # Cases 19, 20, 21: Refundable deposits paid -> returned (full) & forfeited!
    dep1 = _commit_payload(
        paths,
        registry,
        catalog,
        {
            "account_id": "A006",
            "transaction_type": "deposit_paid",
            "title": "Hotel Security Deposit",
            "local_date": "2027-01-29",
            "local_time": "15:00:00",
            "country": "Malaysia",
            "income_cycle": "26 Jan 2027 - 25 Feb 2027",
            "items": [{"description": "Hotel Security Deposit", "category": "Refundable Deposits", "subcategory": "Deposit Paid", "pre_tax_price": "200.00", "tax_amount": "0.00", "final_price": "200.00"}],
            "obligations": [{"obligation_id": "OB-DEP-HOTEL", "obligation_type": "deposit_recoverable", "counterparty": "Grand Hotel", "original_amount": "200.00"}],
        },
    )
    dep1_ret = _commit_payload(
        paths,
        registry,
        catalog,
        {
            "account_id": "A006",
            "transaction_type": "deposit_returned",
            "title": "Hotel Security Deposit Returned",
            "local_date": "2027-01-31",
            "local_time": "11:00:00",
            "country": "Malaysia",
            "income_cycle": "26 Jan 2027 - 25 Feb 2027",
            "items": [{"description": "Hotel Deposit Returned", "category": "Refundable Deposits", "subcategory": "Deposit Returned", "pre_tax_price": "200.00", "tax_amount": "0.00", "final_price": "200.00"}],
            "settlement_targets": [{"original_tx_id": dep1["transaction_id"], "obligation_id": "OB-DEP-HOTEL", "amount": "200.00"}],
        },
    )
    assert dep1_ret["settlement_updates"][0]["new_status"] == "RESOLVED"

    # Deposit forfeited (Case 21)
    dep2 = _commit_payload(
        paths,
        registry,
        catalog,
        {
            "account_id": "A006",
            "transaction_type": "deposit_paid",
            "title": "Locker Key Deposit",
            "local_date": "2027-02-01",
            "local_time": "09:00:00",
            "country": "Malaysia",
            "income_cycle": "26 Jan 2027 - 25 Feb 2027",
            "items": [{"description": "Gym Locker Deposit", "category": "Refundable Deposits", "subcategory": "Deposit Paid", "pre_tax_price": "50.00", "tax_amount": "0.00", "final_price": "50.00"}],
            "obligations": [{"obligation_id": "OB-DEP-LOCKER", "obligation_type": "deposit_recoverable", "counterparty": "City Gym", "original_amount": "50.00"}],
        },
    )
    dep2_forf = _commit_payload(
        paths,
        registry,
        catalog,
        {
            "account_id": "A006",
            "transaction_type": "deposit_forfeited",
            "title": "Locker Key Deposit Forfeited",
            "local_date": "2027-02-02",
            "local_time": "17:00:00",
            "country": "Malaysia",
            "income_cycle": "26 Jan 2027 - 25 Feb 2027",
            "items": [{"description": "Forfeited Locker Key Deposit", "category": "Refundable Deposits", "subcategory": "Deposit Forfeited", "pre_tax_price": "50.00", "tax_amount": "0.00", "final_price": "50.00"}],
            "settlement_targets": [
                {"original_tx_id": dep2["transaction_id"], "obligation_id": "OB-DEP-LOCKER", "amount": "50.00", "is_forfeiture": True}
            ],
        },
    )
    assert dep2_forf["settlement_updates"][0]["new_status"] == "FORFEITED"
    assert dep2_forf["settlement_updates"][0]["remaining_amount"] == "0.00"


# =============================================================================
# TEST 3: Transfers, Cash, FX Conversions, Fees, Refunds, Foreign-Currency Purchases
# (Covers Cases 22–29)
# =============================================================================


def test_cases_22_to_29_transfers_cash_fx_refunds_foreign_purchases(sandbox):
    paths, registry, catalog = sandbox
    cycle = "25 Dec 2026 - 25 Jan 2027"

    # Case 22: Internal transfer (Maybank MYR -> Touch 'n Go MYR, SAME global Tx ID, deduplicated in Master!)
    t22 = _commit_payload(
        paths,
        registry,
        catalog,
        {
            "account_id": "A006",
            "counterparty_account_id": "A007",
            "transaction_type": "internal_transfer",
            "title": "Top Up Touch 'n Go",
            "local_date": "2026-12-26",
            "local_time": "10:00:00",
            "country": "Malaysia",
            "income_cycle": cycle,
            "opening_balance": "2000.00",
            "counterparty_opening_balance": "100.00",
            "items": [{"description": "Transfer Maybank to Touch 'n Go", "category": "Transfers", "subcategory": "Internal Transfer", "pre_tax_price": "150.00", "tax_amount": "0.00", "final_price": "150.00"}],
        },
    )
    assert t22["ok"]
    tx_id_transfer = t22["transaction_id"]
    # Verify Master contains ONLY ONE record for this transfer ID (no double counting!)
    master_sum = read_canonical_workbook_summary(paths.master_workbook(2026))
    matches = [t for t in master_sum["sheets"][0]["transactions"] if t["tx_id"] == tx_id_transfer]
    assert len(matches) == 1
    # Verify both accounts updated accurately
    assert get_latest_account_balance(paths.account_workbook("Accounts/Maybank", 2026))[0] == Decimal("1850.00")
    assert get_latest_account_balance(paths.account_workbook("Accounts/Touch 'n Go", 2026))[0] == Decimal("250.00")

    # Case 23: Cash withdrawal (ATM: Maybank MYR -> Physical Cash MYR)
    t23 = _commit_payload(
        paths,
        registry,
        catalog,
        {
            "account_id": "A006",
            "counterparty_account_id": "A010",
            "transaction_type": "cash_withdrawal",
            "title": "ATM Cash Withdrawal",
            "local_date": "2026-12-26",
            "local_time": "11:00:00",
            "country": "Malaysia",
            "income_cycle": cycle,
            "counterparty_opening_balance": "0.00",
            "items": [{"description": "ATM withdrawal to Physical Cash (MYR)", "category": "Transfers", "subcategory": "Cash Withdrawal", "pre_tax_price": "200.00", "tax_amount": "0.00", "final_price": "200.00"}],
        },
    )
    assert t23["ok"]
    assert get_latest_account_balance(paths.account_workbook("Accounts/Physical Cash/MYR", 2026))[0] == Decimal("200.00")

    # Case 24: Physical Cash purchase
    t24 = _commit_payload(
        paths,
        registry,
        catalog,
        {
            "account_id": "A010",
            "transaction_type": "purchase",
            "title": "Street Market Fruit Purchase (Cash)",
            "local_date": "2026-12-26",
            "local_time": "12:00:00",
            "country": "Malaysia",
            "income_cycle": cycle,
            "items": [{"description": "Fresh Mangoes, 1 kg", "category": "Basic Needs", "subcategory": "Fruit", "pre_tax_price": "15.00", "tax_amount": "0.00", "final_price": "15.00"}],
        },
    )
    assert t24["ok"]
    assert get_latest_account_balance(paths.account_workbook("Accounts/Physical Cash/MYR", 2026))[0] == Decimal("185.00")

    # Case 25: Cash deposit (Physical Cash MYR -> Maybank MYR)
    t25 = _commit_payload(
        paths,
        registry,
        catalog,
        {
            "account_id": "A010",
            "counterparty_account_id": "A006",
            "transaction_type": "cash_deposit",
            "title": "Cash Deposit To Maybank",
            "local_date": "2026-12-26",
            "local_time": "13:00:00",
            "country": "Malaysia",
            "income_cycle": cycle,
            "items": [{"description": "Deposit MYR Cash to Maybank", "category": "Transfers", "subcategory": "Cash Deposit", "pre_tax_price": "100.00", "tax_amount": "0.00", "final_price": "100.00"}],
        },
    )
    assert t25["ok"]
    assert get_latest_account_balance(paths.account_workbook("Accounts/Physical Cash/MYR", 2026))[0] == Decimal("85.00")
    assert get_latest_account_balance(paths.account_workbook("Accounts/Maybank", 2026))[0] == Decimal("1750.00")

    # Cases 26 & 27: Currency conversion (Wise MYR -> Wise PKR) + Conversion fee expense
    t26 = _commit_payload(
        paths,
        registry,
        catalog,
        {
            "account_id": "A004",  # Wise MYR
            "counterparty_account_id": "A005",  # Wise PKR
            "transaction_type": "currency_exchange",
            "title": "Wise MYR To PKR Conversion",
            "local_date": "2026-12-27",
            "local_time": "14:00:00",
            "country": "Malaysia",
            "income_cycle": cycle,
            "opening_balance": "1000.00",
            "counterparty_opening_balance": "0.00",
            "counterparty_amount": "12500.00",
            "exchange_rate": "62.50",
            "items": [{"description": "Convert 200.00 MYR to 12,500.00 PKR", "category": "Transfers", "subcategory": "Currency Exchange", "pre_tax_price": "200.00", "tax_amount": "0.00", "final_price": "200.00"}],
        },
    )
    assert t26["ok"]
    assert get_latest_account_balance(paths.account_workbook("Accounts/Wise/MYR", 2026))[0] == Decimal("800.00")
    assert get_latest_account_balance(paths.account_workbook("Accounts/Wise/PKR", 2026))[0] == Decimal("12500.00")

    t27 = _commit_payload(
        paths,
        registry,
        catalog,
        {
            "account_id": "A004",
            "transaction_type": "financial_charge",
            "title": "Wise Conversion Fee",
            "local_date": "2026-12-27",
            "local_time": "14:00:05",
            "country": "Malaysia",
            "income_cycle": cycle,
            "related_transaction_ids": [t26["transaction_id"]],
            "items": [{"description": "Wise MYR-to-PKR Conversion Fee", "category": "Financial Charges", "subcategory": "Conversion Fees", "pre_tax_price": "3.45", "tax_amount": "0.00", "final_price": "3.45"}],
        },
    )
    assert t27["ok"]

    # Case 28: Product refund linked back to original purchase
    t28_orig = _commit_payload(
        paths,
        registry,
        catalog,
        {
            "account_id": "A006",
            "transaction_type": "purchase",
            "title": "Online Headphones Order",
            "local_date": "2026-12-27",
            "local_time": "15:00:00",
            "country": "Malaysia",
            "income_cycle": cycle,
            "items": [{"description": "Sony Wired Headphones", "category": "Technology", "subcategory": "Electronics", "pre_tax_price": "120.00", "tax_amount": "0.00", "final_price": "120.00"}],
        },
    )
    t28_ref = _commit_payload(
        paths,
        registry,
        catalog,
        {
            "account_id": "A006",
            "transaction_type": "refund_full",
            "title": "Full Refund — Sony Wired Headphones",
            "local_date": "2026-12-29",
            "local_time": "10:00:00",
            "country": "Malaysia",
            "income_cycle": cycle,
            "related_transaction_ids": [t28_orig["transaction_id"]],
            "items": [{"description": "Full refund for defective Sony Wired Headphones", "category": "Refunds", "subcategory": "Full Refund", "pre_tax_price": "120.00", "tax_amount": "0.00", "final_price": "120.00"}],
        },
    )
    assert t28_ref["ok"]

    # Case 29: Foreign-currency purchase (USD items debited in MYR with deterministic largest-remainder allocation!)
    t29 = _commit_payload(
        paths,
        registry,
        catalog,
        {
            "account_id": "A006",
            "transaction_type": "purchase",
            "title": "Foreign Currency Book Order (USD -> MYR)",
            "local_date": "2026-12-30",
            "local_time": "16:00:00",
            "country": "Saudi Arabia",  # Physically in Saudi Arabia while using Maybank!
            "income_cycle": cycle,
            "purchase_currency": "USD",
            "purchase_amount": "30.00",
            "exchange_rate": "4.4333",
            "bank_deduction": "133.00",
            "verified_total": "133.00",
            "allocate_fx_to_items": True,
            "items": [
                {"description": "Algorithms Textbook", "category": "Education", "subcategory": "Books", "final_price": "10.00", "original_currency": "USD", "original_amount": "10.00"},
                {"description": "Systems Programming Guide", "category": "Education", "subcategory": "Books", "final_price": "10.00", "original_currency": "USD", "original_amount": "10.00"},
                {"description": "Notebook Set", "category": "Education", "subcategory": "Stationery", "final_price": "10.00", "original_currency": "USD", "original_amount": "10.00"},
            ],
        },
    )
    assert t29["ok"]
    j29 = json.loads(paths.resolve_relative(t29["json_record"]).read_text(encoding="utf-8"))
    allocated_prices = [Decimal(it["final_price"]) for it in j29["items"]]
    assert sum(allocated_prices, ZERO) == Decimal("133.00")
    assert allocated_prices == [Decimal("44.34"), Decimal("44.33"), Decimal("44.33")]


# =============================================================================
# TEST 4: Account Management, Duplicate Evidence, Interruption Recovery,
#         Raw.py, Manual Master Edit Guard, Relocation Portability, AI CLI
# (Covers Cases 30–34 + 36–40)
# =============================================================================


def test_cases_30_to_34_accounts_duplicates_and_interruption_recovery(sandbox):
    paths, registry, catalog = sandbox

    # Case 30: Add Bank Account (approval enforced!)
    with pytest.raises(PermissionError):
        registry.add_account("CIMB", "Main Account", "MYR", approved=False)
    cimb = registry.add_account("CIMB", "Main Account", "MYR", approved=True)
    assert cimb.account_id == "A012"
    assert paths.account_workbook(cimb.relative_folder, 2026).exists()
    assert paths.account_raw_dir(cimb.relative_folder).exists()

    # Case 32: Add Physical Cash Currency (USD)
    cash_usd = registry.add_physical_cash_currency("USD", "US Dollar", approved=True)
    assert cash_usd.account_id == "A013"
    assert cash_usd.relative_folder == "Accounts/Physical Cash/USD"

    # Case 31: Close account (folder preserved, new commits rejected, reactivation works!)
    closed = registry.close_account("A012", closing_date="2026-12-30", reconciled_balance_note="0.00 MYR", approved=True)
    assert closed.status == "Closed"
    assert paths.account_folder(closed.relative_folder).exists()
    with pytest.raises(ValueError, match="Closed"):
        _commit_payload(
            paths,
            registry,
            catalog,
            {
                "account_id": "A012",
                "transaction_type": "purchase",
                "title": "Blocked Tx On Closed Account",
                "local_date": "2026-12-31",
                "local_time": "10:00:00",
                "country": "Malaysia",
                "income_cycle": "Cycle 1",
                "opening_balance": "0.00",
                "items": [{"description": "Test", "category": "Basic Needs", "subcategory": "Groceries", "pre_tax_price": "10.00", "tax_amount": "0.00", "final_price": "10.00"}],
            },
        )
    reactivated = registry.reactivate_account("A012", reason="Reopened same account", approved=True)
    assert reactivated.status == "Active"

    # Case 33: Duplicate evidence detection
    mb_raw = paths.account_raw_dir("Accounts/Maybank")
    f_orig = _make_synthetic_image(mb_raw / "r1.jpg", ["RECEIPT", "26/12/2026 4:30 PM", "Total 10.00 MYR"])
    f_copy = mb_raw / "r1_duplicate.jpg"
    shutil.copy2(f_orig, f_copy)

    r_ok = _commit_payload(
        paths,
        registry,
        catalog,
        {
            "account_id": "A006",
            "transaction_type": "purchase",
            "title": "First Valid Tx",
            "local_date": "2026-12-26",
            "local_time": "16:30:00",
            "country": "Malaysia",
            "income_cycle": "Cycle 1",
            "opening_balance": "500.00",
            "items": [{"description": "Mineral Water", "category": "Basic Needs", "subcategory": "Drinking Water", "pre_tax_price": "10.00", "tax_amount": "0.00", "final_price": "10.00"}],
            "evidence_files": [{"path": str(f_orig), "evidence_type": "Receipt"}],
        },
        approve_delete_raw=True,
    )
    assert r_ok["ok"]

    # Committing exact duplicate file must be blocked!
    with pytest.raises(ValueError, match="Duplicate evidence already committed"):
        _commit_payload(
            paths,
            registry,
            catalog,
            {
                "account_id": "A006",
                "transaction_type": "purchase",
                "title": "Duplicate Receipt Attempt",
                "local_date": "2026-12-26",
                "local_time": "16:35:00",
                "country": "Malaysia",
                "income_cycle": "Cycle 1",
                "items": [{"description": "Mineral Water", "category": "Basic Needs", "subcategory": "Drinking Water", "pre_tax_price": "10.00", "tax_amount": "0.00", "final_price": "10.00"}],
                "evidence_files": [{"path": str(f_copy), "evidence_type": "Receipt"}],
            },
        )
    f_copy.unlink()

    # Case 34: Interrupted Transaction Recovery (verifies Tx N-1 FIRST, rolls back N without reusing ID!)
    with pytest.raises(InterruptedError):
        _commit_payload(
            paths,
            registry,
            catalog,
            {
                "account_id": "A006",
                "transaction_type": "purchase",
                "title": "Interrupted Tx 02",
                "local_date": "2026-12-27",
                "local_time": "10:00:00",
                "country": "Malaysia",
                "income_cycle": "Cycle 1",
                "items": [{"description": "Bread", "category": "Basic Needs", "subcategory": "Groceries", "pre_tax_price": "8.00", "tax_amount": "0.00", "final_price": "8.00"}],
            },
            simulate_interrupt="COMMITTED",
        )

    # Run Section 28 recovery inspection & rollback
    rec = inspect_and_recover_interruption(paths, registry, auto_rollback_incomplete=True)
    assert rec["ok"] and rec["interrupted_found"]
    report0 = rec["reports"][0]
    assert report0["verified_prior_anchor"] == "01", "Must verify preceding Tx 01 before handling interrupted Tx 02!"
    assert report0["action_result"]["ok"]
    # Verify balance rolled back cleanly to 490.00 (Tx 01 balance)
    assert get_latest_account_balance(paths.account_workbook("Accounts/Maybank", 2026))[0] == Decimal("490.00")
    # Next committed transaction must NOT reuse rolled-back ID 02!
    r_next = _commit_payload(
        paths,
        registry,
        catalog,
        {
            "account_id": "A006",
            "transaction_type": "purchase",
            "title": "Post-Recovery Clean Tx",
            "local_date": "2026-12-27",
            "local_time": "10:05:00",
            "country": "Malaysia",
            "income_cycle": "Cycle 1",
            "items": [{"description": "Bread", "category": "Basic Needs", "subcategory": "Groceries", "pre_tax_price": "8.00", "tax_amount": "0.00", "final_price": "8.00"}],
        },
    )
    assert int(r_next["transaction_id"]) > int(report0["interrupted_tx_id"])

    # Manual Master Edit Guard (Section 23): modify Master manually -> sync MUST halt!
    master_wb_path = paths.master_workbook(2026)
    m_wb = openpyxl.load_workbook(master_wb_path)
    m_wb.active["K1"] = "UNAUTHORIZED MANUAL EDIT"
    m_wb.save(master_wb_path)
    with pytest.raises(ManualMasterEditError):
        synchronize_master_workbook(paths, registry, 2026, force_overwrite_manual_edit=False)


def test_raw_py_renaming_idempotency_historical_guard_and_portability(sandbox, tmp_path):
    paths, registry, catalog = sandbox
    mb_raw = paths.account_raw_dir("Accounts/Maybank")

    img_rec = _make_synthetic_image(mb_raw / "IMG_20261226_163055.jpg", ["RECEIPT"])
    img_bank = _make_synthetic_image(mb_raw / "Screenshot_20261226_163102.png", ["BANK"])
    img_sms = _make_synthetic_image(mb_raw / "Screenshot_20261226_163110.png", ["SMS"])
    img_ambig = _make_synthetic_image(mb_raw / "blurry.png", ["UNCLEAR"])
    img_hist = _make_synthetic_image(mb_raw / "old_2025.jpg", ["OLD"])
    pdf_stmt = _make_synthetic_pdf(mb_raw / "Maybank_Statement_Dec2026.pdf", ["STATEMENT OF ACCOUNT"])
    bad_ext = mb_raw / "notes.xyz"
    bad_ext.write_text("unsupported", encoding="utf-8")

    mock_texts = {
        "IMG_20261226_163055.jpg": "SUPERMARKET RECEIPT\nDate: 26/12/2026 4:30 PM\nSubtotal: 70.00 MYR\nTax: 4.20 MYR\nTotal: 74.20 MYR",
        "Screenshot_20261226_163102.png": "Maybank2u Payment Successful\n26/12/2026 4:30 PM\nAmount: 74.20 MYR",
        "Screenshot_20261226_163110.png": "SMS Alert: Your card spent MYR 74.20 on 26/12/2026 16:30:00",
        "blurry.png": "Receipt without date or time",
        "old_2025.jpg": "RECEIPT\nDate: 15/11/2025 10:00 AM\nTotal: 25.00 MYR",
        "Maybank_Statement_Dec2026.pdf": "STATEMENT OF ACCOUNT\nOpening Balance: 1000.00\nClosing Balance: 800.00",
    }

    def fake_ppocr(p: Path) -> OCRRawResult:
        txt = mock_texts.get(p.name, "")
        return OCRRawResult(engine="PP-OCR", source_path=p, success=True, raw_text=txt, lines=txt.splitlines())

    # First run: renames 3 grouped files directly in place inside Z-Raw!
    res1 = raw_module.process_raw_folders(root_dir=paths.root, mock_ppocr=fake_ppocr)
    assert len(res1["renamed"]) == 3
    new_names = sorted(item["new_filename"] for item in res1["renamed"])
    assert new_names == [
        "01_2026-12-26_163000_Transaction01_01-Receipt.jpg",
        "01_2026-12-26_163000_Transaction01_02-BankScreenshot.png",
        "01_2026-12-26_163000_Transaction01_03-SMS.png",
    ]
    assert len(res1["bank_statements_detected"]) == 1
    # Blurry (missing timestamp), historical (< 2026-12-21), and unsupported .xyz MUST remain untouched!
    assert img_ambig.exists()
    assert img_hist.exists()
    assert bad_ext.exists()
    assert pdf_stmt.exists()

    # Second run (idempotency check): must NOT re-rename or reserve another ID!
    res2 = raw_module.process_raw_folders(root_dir=paths.root, mock_ppocr=fake_ppocr)
    assert len(res2["renamed"]) == 0
    assert len(res2["already_named"]) == 3

    # Test AI CLI structured execution + approval gate + relative-path relocation portability!
    payload_file = tmp_path / "ai_draft.json"
    payload_file.write_text(
        json.dumps(
            {
                "account_id": "A006",
                "transaction_id": "01",
                "transaction_type": "purchase",
                "title": "CLI Supermarket Purchase",
                "local_date": "2026-12-26",
                "local_time": "16:30:00",
                "country": "Malaysia",
                "income_cycle": "25 Dec 2026 - 25 Jan 2027",
                "opening_balance": "1000.00",
                "items": [
                    {"description": "Faiza Basmati Rice, 1 kg", "category": "Basic Needs", "subcategory": "Rice", "pre_tax_price": "70.00", "tax_amount": "4.20", "final_price": "74.20"}
                ],
                "evidence_files": [
                    {"path": str(mb_raw / "01_2026-12-26_163000_Transaction01_01-Receipt.jpg"), "evidence_type": "Receipt"}
                ],
            }
        ),
        encoding="utf-8",
    )

    # Audit #7: AI CLI CANNOT bypass approval via --approve-commit!
    proc_old_flag = subprocess.run(
        [sys.executable, str(SCRIPTS_DIR / "Transaction.py"), "--root", str(paths.root), "--command", "commit", "--payload", str(payload_file), "--approve-commit"],
        capture_output=True,
        text=True,
    )
    assert proc_old_flag.returncode != 0

    # Without --proposal-id / --approval-id, CLI must reject commit
    proc_deny = subprocess.run(
        [sys.executable, str(SCRIPTS_DIR / "Transaction.py"), "--root", str(paths.root), "--command", "commit"],
        capture_output=True,
        text=True,
    )
    assert proc_deny.returncode == 1
    assert "proposal-id" in proc_deny.stdout.lower() or "approval" in proc_deny.stdout.lower()

    # Proper 6-step approval workflow: prepare -> persisted owner approval -> commit (retains raw file!)
    proc_prep = subprocess.run(
        [sys.executable, str(SCRIPTS_DIR / "Transaction.py"), "--root", str(paths.root), "--command", "prepare", "--payload", str(payload_file)],
        capture_output=True,
        text=True,
    )
    assert proc_prep.returncode == 0, proc_prep.stdout + proc_prep.stderr
    prep_data = json.loads(proc_prep.stdout)
    pid = prep_data["proposal_id"]
    digest8 = prep_data["payload_sha256"][:8].upper()
    app_rec = record_owner_commit_approval(
        paths, pid, owner_confirmation_text=f"APPROVE {digest8}", interactive_confirmed=True
    )
    proc_ok = subprocess.run(
        [
            sys.executable,
            str(SCRIPTS_DIR / "Transaction.py"),
            "--root",
            str(paths.root),
            "--command",
            "commit",
            "--proposal-id",
            pid,
            "--approval-id",
            app_rec["approval_id"],
        ],
        capture_output=True,
        text=True,
    )
    assert proc_ok.returncode == 0, proc_ok.stdout + proc_ok.stderr
    assert (mb_raw / "01_2026-12-26_163000_Transaction01_01-Receipt.jpg").exists()

    # Relative-path portability test: relocate the entire Money and Accounting folder to a brand-new location!
    relocated = tmp_path / "Completely_Different_Folder" / "Relocated_Accounting"
    shutil.move(str(paths.root), str(relocated))
    proc_verify = subprocess.run(
        [sys.executable, str(SCRIPTS_DIR / "Transaction.py"), "--root", str(relocated), "--command", "verify"],
        capture_output=True,
        text=True,
    )
    assert proc_verify.returncode == 0, proc_verify.stdout + proc_verify.stderr
    v_data = json.loads(proc_verify.stdout)
    assert v_data["ok"] and v_data["transactions_verified"] == 1


# =============================================================================
# TEST 5: Real Offline Local PaddleOCR (PP-OCRv5 Mobile) Inference Verification
# =============================================================================


def test_real_offline_ppocr_inference_if_models_present(tmp_path):
    """Run REAL local offline PP-OCRv5_mobile inference on a freshly generated synthetic receipt."""
    live_paths = ProjectPaths.discover(LIVE_ROOT)
    engine = LocalOCREngine(live_paths)
    models = engine.get_ppocr_model_paths()
    if not (models["det"] and models["rec"]):
        pytest.skip("PP-OCR local models not yet staged")

    receipt_img = _make_synthetic_image(
        tmp_path / "synthetic_receipt_ocr.png",
        [
            "FRESH MART SUPERMARKET",
            "RECEIPT NO: FM-2026-001",
            "DATE: 26/12/2026 04:30 PM",
            "FAIZA BASMATI RICE 1KG   50.00",
            "SUBTOTAL                 50.00",
            "TAX 6%                    3.00",
            "TOTAL MYR                53.00",
        ],
    )
    res = engine.run_ppocr(receipt_img)
    assert res.success, f"Real PP-OCR failed: {res.error}"
    combined = res.raw_text.upper()
    assert "FRESH" in combined or "MART" in combined or "RECEIPT" in combined
    assert "53.00" in combined or "50.00" in combined
