"""Continuous Reliability & Functional Correction Regression Suite (Cycle 1+).

Covers:
- Mandatory correction register #1-#27 (critical integrity, functional defects, reliability)
- Section 5 financial interactions matrix & invalid-operation rejection
- Section 6 complete reconciliation
- Section 7 100-year yearly reservation partitioning & capacity math
- Section 8 rebuildable derived index cache correctness & invalidation
- Section 9 currency/separator/non-finite/extreme-balance precision
- Section 10 2026-2126 dates (leap years, 2100 non-leap, midnight, DST, invalid offsets)
- Section 12 schema version forward-compatibility rejection
- Section 13 crash/lock/external-editor/external-backup safeguards
- Section 14 approval tampering, replay, and stale-state rejection
- Section 15 GitHub safety (.gitignore & .githooks/pre-commit)
"""

from __future__ import annotations

import json
import os
import shutil
import subprocess
import sys
import threading
from datetime import date, datetime, time
from decimal import Decimal
from pathlib import Path
from typing import Any, Dict, List, Optional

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
from accounting_core.bank_statements import (  # noqa: E402
    BankStatementInspection,
    finalize_bank_statement,
    verify_finalized_bank_statements,
)
from accounting_core.categories import CategoryCatalog  # noqa: E402
from accounting_core.constants import validate_supported_schema_version  # noqa: E402
from accounting_core.evidence_cleanup import (  # noqa: E402
    ExternalBackupPrerequisiteError,
    delete_approved_raw_evidence,
)
from accounting_core.excel_engine import (  # noqa: E402
    _infer_flow_from_formula,
    atomic_save_workbook,
    create_blank_account_workbook,
    create_blank_master_workbook,
    ensure_cycle_worksheet,
    parse_canonical_workbook,
    resolve_cycle_sheet_name,
    sanitize_sheet_title,
)
from accounting_core.formula_eval import validate_workbook_formulas  # noqa: E402
from accounting_core.html_proof import sha256_file, verify_html_proof  # noqa: E402
from accounting_core.json_records import deserialize_transaction  # noqa: E402
from accounting_core.locking import ExecutionLock  # noqa: E402
from accounting_core.models import ObligationRecord, SettlementPaymentRecord  # noqa: E402
from accounting_core.money import ZERO, decimal_to_excel_number, quantize_money, to_decimal  # noqa: E402
from accounting_core.ocr_engine import OCRRawResult, parse_evidence_text  # noqa: E402
from accounting_core.paths import ProjectPaths, discover_account_workbooks  # noqa: E402
from accounting_core.recovery import (  # noqa: E402
    _DERIVED_CACHE_FILENAME,
    inspect_and_recover_interruption,
    scan_canonical_workbooks,
    verify_all_canonical_records,
)
from accounting_core.registry import (  # noqa: E402
    AccountRegistry,
    CanonicalIntegrityError,
)
from test_fixtures import create_seeded_test_registry  # noqa: E402
from accounting_core.travel import (  # noqa: E402
    lookup_travel_location_verified,
    validate_utc_offset,
)
from accounting_core.workflow_engine import commit_transaction  # noqa: E402


# ---------------------------------------------------------------------------
# Isolated Sandbox Fixture
# ---------------------------------------------------------------------------


@pytest.fixture()
def sandbox(tmp_path: Path):
    root = tmp_path / "Money and Accounting-data"
    (root / "Scripts" / "Z-Temporary").mkdir(parents=True)
    shutil.copy2(
        LIVE_ROOT / "Money and Accounting - Categories and Subcategories.md",
        root / "Money and Accounting - Categories and Subcategories.md",
    )
    paths = ProjectPaths(root=root)
    create_seeded_test_registry(paths.account_registry, canonical_start_date="2026-12-21")
    registry = AccountRegistry(paths)
    for acc in registry.list_accounts(include_closed=True):
        paths.account_raw_dir(acc.relative_folder).mkdir(parents=True, exist_ok=True)
        paths.account_evidence_dir(acc.relative_folder, 2026).mkdir(parents=True, exist_ok=True)
        paths.account_statements_dir(acc.relative_folder, 2026).mkdir(parents=True, exist_ok=True)
        create_blank_account_workbook(
            paths.account_workbook(acc.relative_folder, 2026),
            year=2026,
            account_display=acc.display_name,
            currency=acc.currency,
        )
    create_blank_master_workbook(paths.master_workbook(2026), year=2026)
    catalog = CategoryCatalog.load(paths.categories_md)
    return paths, registry, catalog


def _make_img(path: Path, text: str = "TEST RECEIPT") -> Path:
    path.parent.mkdir(parents=True, exist_ok=True)
    img = Image.new("RGB", (320, 120), color="white")
    draw = ImageDraw.Draw(img)
    draw.text((16, 40), text, fill="black")
    img.save(path)
    return path


def _make_pdf(path: Path, text: str = "SYNTHETIC BANK STATEMENT") -> Path:
    import pymupdf

    path.parent.mkdir(parents=True, exist_ok=True)
    doc = pymupdf.open()
    page = doc.new_page()
    page.insert_text((50, 80), text)
    doc.save(path)
    doc.close()
    return path


def _all_ver_errors(ver: Dict[str, Any]) -> List[str]:
    errs: List[str] = []
    for k in (
        "workbook_errors",
        "reservation_errors",
        "extra_master_transactions",
        "evidence_errors",
        "cross_year_errors",
        "global_duplicate_id_conflicts",
    ):
        errs.extend(str(e) for e in (ver.get(k) or []))
    for r in ver.get("results") or []:
        errs.extend(str(e) for e in (r.get("errors") or []))
    bs = ver.get("bank_statements_verification") or {}
    errs.extend(str(e) for e in (bs.get("errors") or []))
    return errs


def _commit_payload(
    paths: ProjectPaths,
    registry: AccountRegistry,
    catalog: CategoryCatalog,
    payload: Dict[str, Any],
    *,
    simulate_interrupt: Optional[str] = None,
) -> Dict[str, Any]:
    prop = tx_module.prepare_commit_proposal_from_payload(
        paths, registry, catalog, payload, operator_mode="script"
    )
    code = prop["payload_sha256"][:8].upper()
    appr = record_owner_commit_approval(
        paths,
        prop["proposal_id"],
        owner_confirmation_text=f"APPROVE {code}",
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
    return res


def _purchase_payload(
    account_id: str = "A006",
    *,
    local_date: str = "2026-12-22",
    local_time: str = "10:00:00",
    amount: str = "25.00",
    cycle: str = "21 Dec 2026 - 20 Jan 2027",
    opening_balance: Optional[str] = "1000.00",
    title: str = "Grocery Run",
    evidence_paths: Optional[List[str]] = None,
    extra: Optional[Dict[str, Any]] = None,
) -> Dict[str, Any]:
    p: Dict[str, Any] = {
        "account_id": account_id,
        "transaction_type": "purchase",
        "title": title,
        "summary_description": title,
        "local_date": local_date,
        "local_time": local_time,
        "country": "Malaysia",
        "income_cycle": cycle,
        "items": [
            {
                "description": title,
                "category": "Basic Needs",
                "subcategory": "Groceries",
                "pre_tax_price": amount,
                "tax_amount": "0.00",
                "tax_mode": "exempt",
                "final_price": amount,
            }
        ],
        "verified_total": amount,
    }
    if opening_balance is not None:
        p["opening_balance"] = opening_balance
    if evidence_paths:
        p["evidence_files"] = [{"path": ep, "evidence_type": "Receipt"} for ep in evidence_paths]
    if extra:
        p.update(extra)
    return p


# ---------------------------------------------------------------------------
# Defect #1: Missing canonical workbooks are NEVER silently skipped
# ---------------------------------------------------------------------------


def test_c1_01_missing_canonical_workbook_never_silently_skipped(sandbox):
    paths, registry, catalog = sandbox
    maybank = registry.get_account("A006")
    assert maybank is not None
    wb_2026 = paths.account_workbook(maybank.relative_folder, 2026)

    # Healthy baseline
    found, missing = discover_account_workbooks(paths, registry.list_accounts(include_closed=True))
    assert not missing
    assert len(found) == 11

    # Delete a canonical account workbook
    wb_2026.unlink()
    found2, missing2 = discover_account_workbooks(paths, registry.list_accounts(include_closed=True))
    assert any("2026.xlsx" in m for m in missing2)

    ver = verify_all_canonical_records(paths, registry)
    assert ver["ok"] is False
    assert any("2026.xlsx" in e or "Maybank" in e for e in _all_ver_errors(ver))

    # Raw.py MUST fail closed and refuse to reserve IDs when a canonical workbook is missing
    raw_res = raw_module.process_raw_folders(root_dir=paths.root, dry_run=False)
    assert raw_res["ok"] is False
    assert raw_res["errors"]

    # prepare_commit_proposal_from_payload MUST raise CanonicalIntegrityError
    with pytest.raises(CanonicalIntegrityError):
        tx_module.prepare_commit_proposal_from_payload(
            paths, registry, catalog, _purchase_payload("A001", opening_balance="500.00")
        )

    # Restore workbook, then test a newly created year folder missing its <YYYY>.xlsx
    create_blank_account_workbook(wb_2026, year=2026, account_display=maybank.display_name, currency=maybank.currency)
    (paths.account_folder(maybank.relative_folder) / "2027").mkdir()
    _, missing3 = discover_account_workbooks(paths, [maybank])
    assert any("2027.xlsx" in m for m in missing3)


# ---------------------------------------------------------------------------
# Defect #2: Missing registered transactions & retired ID reuse detected
# ---------------------------------------------------------------------------


def test_c1_02_missing_registered_transaction_and_retired_id_reuse_detected(sandbox):
    paths, registry, catalog = sandbox
    r1 = _commit_payload(paths, registry, catalog, _purchase_payload())
    assert r1["transaction_id"] == "01"
    assert verify_all_canonical_records(paths, registry)["ok"] is True

    # Replace Maybank 2026.xlsx with a blank workbook so committed Tx 01 disappears
    maybank = registry.get_account("A006")
    assert maybank is not None
    wb_2026 = paths.account_workbook(maybank.relative_folder, 2026)
    wb_backup = wb_2026.read_bytes()
    create_blank_account_workbook(wb_2026, year=2026, account_display=maybank.display_name, currency=maybank.currency)

    ver = verify_all_canonical_records(paths, registry)
    assert ver["ok"] is False
    assert any("01" in e and ("missing" in e.lower() or "absent" in e.lower() or "disappeared" in e.lower()) for e in _all_ver_errors(ver))

    # Restore Tx 01, then simulate a rolled-back retired reservation Tx 02
    wb_2026.write_bytes(wb_backup)
    with pytest.raises(InterruptedError):
        _commit_payload(
            paths,
            registry,
            catalog,
            _purchase_payload(local_date="2026-12-23", opening_balance=None, title="Interrupted Tx"),
            simulate_interrupt="PRIMARY_COMMITTED",
        )
    rec = inspect_and_recover_interruption(paths, registry, auto_rollback_incomplete=True)
    assert rec["ok"] is True
    assert verify_all_canonical_records(paths, registry)["ok"] is True

    # Manually tamper a committed reservation status in registry (col 3 = Status) to RETIRED_ROLLED_BACK for Tx 01
    reg_wb = openpyxl.load_workbook(paths.account_registry)
    ws_res = reg_wb["Number Reservations"]
    for row in range(3, ws_res.max_row + 1):
        if str(ws_res.cell(row, 1).value).strip() == "01":
            ws_res.cell(row, 3).value = "RETIRED_ROLLED_BACK"
    atomic_save_workbook(reg_wb, paths.account_registry)
    reg_wb.close()

    ver_retired = verify_all_canonical_records(paths, registry)
    assert ver_retired["ok"] is False
    assert any("retired" in e.lower() and "01" in e for e in _all_ver_errors(ver_retired))


# ---------------------------------------------------------------------------
# Defects #3 & #8: Extra Master transactions & corrupted Master workbook
# ---------------------------------------------------------------------------


def test_c1_03_and_08_extra_master_tx_and_corrupted_master_workbook_handled_cleanly(sandbox):
    paths, registry, catalog = sandbox
    _commit_payload(paths, registry, catalog, _purchase_payload())
    assert verify_all_canonical_records(paths, registry)["ok"] is True

    master_2026 = paths.master_workbook(2026)
    orig_master_bytes = master_2026.read_bytes()

    # Inject a phantom extra transaction ID "99" into Master Records/2026/2026.xlsx (using valid block layout)
    mwb = openpyxl.load_workbook(master_2026)
    mws = mwb[mwb.sheetnames[0]]
    r0 = mws.max_row + 3
    mws.cell(r0, 2).value = "TRANSACTION 99 — Phantom Master Tx"
    mws.cell(r0 + 1, 2).value = "Balance Before"
    mws.cell(r0 + 2, 2).value = "Balance After"
    mws.cell(r0 + 3, 2).value = "ID"
    mws.cell(r0 + 4, 2).value = "99.01"
    mws.cell(r0 + 4, 3).value = "2026-12-28"
    mws.cell(r0 + 4, 4).value = "Maybank"
    mws.cell(r0 + 4, 7).value = 50.0
    atomic_save_workbook(mwb, master_2026)
    mwb.close()

    ver_extra = verify_all_canonical_records(paths, registry)
    assert ver_extra["ok"] is False
    assert any("99" in e or "extra" in e.lower() or "master" in e.lower() for e in _all_ver_errors(ver_extra))

    # Restore 2026 Master, then corrupt it completely -> MUST return structured ok=False (no crash!)
    master_2026.write_bytes(b"NOT A VALID ZIP/XLSX FILE CORRUPTED")
    ver_corrupt = verify_all_canonical_records(paths, registry)
    assert ver_corrupt["ok"] is False
    assert any("master" in e.lower() for e in _all_ver_errors(ver_corrupt))

    # Restore valid 2026 Master, add an extra Master year 2025 with a phantom tx -> detected!
    master_2026.write_bytes(orig_master_bytes)
    master_2025 = paths.master_workbook(2025)
    create_blank_master_workbook(master_2025, year=2025, cycle_title="Dec 2025")
    mwb25 = openpyxl.load_workbook(master_2025)
    ws25 = mwb25[mwb25.sheetnames[0]]
    ws25.cell(7, 2).value = "TRANSACTION 88 — Unexpected 2025 Master Tx"
    ws25.cell(8, 2).value = "Balance Before"
    ws25.cell(9, 2).value = "Balance After"
    ws25.cell(10, 2).value = "ID"
    ws25.cell(11, 2).value = "88.01"
    ws25.cell(11, 4).value = "Maybank"
    ws25.cell(11, 7).value = 10.0
    atomic_save_workbook(mwb25, master_2025)
    mwb25.close()

    ver_extra_yr = verify_all_canonical_records(paths, registry)
    assert ver_extra_yr["ok"] is False
    assert any("2025" in e or "88" in e for e in _all_ver_errors(ver_extra_yr))


# ---------------------------------------------------------------------------
# Defect #4: Missing / tampered bank statement registries & unregistered PDFs
# ---------------------------------------------------------------------------


def test_c1_04_missing_or_tampered_bank_statement_registry_and_unregistered_files(sandbox):
    paths, registry, _ = sandbox
    maybank = registry.get_account("A006")
    assert maybank is not None
    raw_dir = paths.account_raw_dir(maybank.relative_folder)
    pdf_src = _make_pdf(raw_dir / "maybank_dec2026.pdf", "Maybank Statement 2026-12-01 to 2026-12-31")

    insp = BankStatementInspection(
        account_id="A006",
        institution="Maybank",
        account_display="Maybank",
        source_path=pdf_src,
        sha256=sha256_file(pdf_src),
        file_valid=True,
        total_pages=1,
        period_start=date(2026, 12, 1),
        period_end=date(2026, 12, 31),
        covered_years=[2026],
        spans_multiple_years=False,
    )
    res = finalize_bank_statement(paths, registry, insp, primary_year=2026, approved=True)
    assert res["ok"] is True
    assert verify_finalized_bank_statements(paths, registry)["ok"] is True

    reg_json = paths.account_folder(maybank.relative_folder) / ".statement_registry.json"
    orig_reg_bytes = reg_json.read_bytes()

    # 1. Delete .statement_registry.json -> MUST fail (never treat missing as empty!)
    reg_json.unlink()
    v_missing = verify_finalized_bank_statements(paths, registry)
    assert v_missing["ok"] is False
    assert any("missing" in e.lower() or "unregistered" in e.lower() for e in v_missing["errors"])

    # 2. Tamper .statement_registry.json -> hash mismatch against Account Registry baseline caught!
    reg_json.write_bytes(orig_reg_bytes + b" ")
    v_tamper = verify_finalized_bank_statements(paths, registry)
    assert v_tamper["ok"] is False
    assert any("does not match" in e.lower() or "immutability" in e.lower() or "mismatch" in e.lower() for e in v_tamper["errors"])

    # 3. Restore registry, drop an unregistered PDF into Bank Statements/ -> caught!
    reg_json.write_bytes(orig_reg_bytes)
    extra_pdf = _make_pdf(paths.account_statements_dir(maybank.relative_folder, 2026) / "unregistered.pdf")
    v_unreg = verify_finalized_bank_statements(paths, registry)
    assert v_unreg["ok"] is False
    assert any("unregistered.pdf" in e for e in v_unreg["errors"])
    extra_pdf.unlink()
    assert verify_finalized_bank_statements(paths, registry)["ok"] is True


# ---------------------------------------------------------------------------
# Defect #5 / Section 15: GitHub Safety (.gitignore + .githooks/pre-commit)
# ---------------------------------------------------------------------------


def test_c1_05_github_safety_gitignore_and_precommit_hook(tmp_path: Path):
    git_exe = shutil.which("git") or r"C:\Program Files\Git\cmd\git.exe"
    if not Path(git_exe).exists():
        pytest.skip("git executable unavailable")

    repo = tmp_path / "repo"
    repo.mkdir()
    shutil.copy2(LIVE_ROOT / ".gitignore", repo / ".gitignore")
    (repo / ".githooks").mkdir()
    shutil.copy2(LIVE_ROOT / ".githooks" / "pre-commit", repo / ".githooks" / "pre-commit")

    def _git(*args: str) -> subprocess.CompletedProcess[str]:
        return subprocess.run([git_exe, *args], cwd=repo, capture_output=True, text=True, check=False)

    assert _git("init").returncode == 0
    assert _git("config", "user.email", "test@example.com").returncode == 0
    assert _git("config", "user.name", "Test User").returncode == 0
    assert _git("config", "core.hooksPath", ".githooks").returncode == 0

    # 1. Verify .gitignore ignores live financial records & owner subfolders, allowing top-level skeletons & templates
    assert _git("check-ignore", "Account Registry.xlsx").returncode == 0
    assert _git("check-ignore", "Accounts/Maybank/2026/2026.xlsx").returncode == 0
    assert _git("check-ignore", "Accounts/Maybank/Z-Raw/receipt.jpg").returncode == 0
    assert _git("check-ignore", "Accounts/Maybank/2026/Bank Statements/.gitkeep").returncode == 0
    assert _git("check-ignore", "Master Records/2026/2026.xlsx").returncode == 0
    assert _git("check-ignore", "Master Records/2026/.gitkeep").returncode == 0
    assert _git("check-ignore", "Accounts/.gitkeep").returncode != 0
    assert _git("check-ignore", "Master Records/.gitkeep").returncode != 0
    assert _git("check-ignore", "Scripts/Templates/Account Registry.xlsx").returncode != 0

    # 2. Verify pre-commit hook blocks force-staged personal financial files and owner-specific subfolders
    (repo / "Account Registry.xlsx").write_bytes(b"personal")
    assert _git("add", "-f", "Account Registry.xlsx").returncode == 0
    c_block = _git("commit", "-m", "Should block registry")
    assert c_block.returncode != 0
    assert "blocked" in (c_block.stderr + c_block.stdout).lower()
    _git("reset", "HEAD", "--", "Account Registry.xlsx")

    (repo / "Master Records" / "2026").mkdir(parents=True)
    (repo / "Master Records" / "2026" / ".gitkeep").write_text("", encoding="utf-8")
    assert _git("add", "-f", "Master Records/2026/.gitkeep").returncode == 0
    c_block_sub = _git("commit", "-m", "Should block owner year subfolder")
    assert c_block_sub.returncode != 0
    assert "blocked" in (c_block_sub.stderr + c_block_sub.stdout).lower()
    _git("reset", "HEAD", "--", "Master Records/2026/.gitkeep")

    # 3. Verify pre-commit hook allows blank templates and top-level generic .gitkeep skeletons
    (repo / "Scripts" / "Templates").mkdir(parents=True)
    (repo / "Scripts" / "Templates" / "Account Registry.xlsx").write_bytes(b"blank-template")
    (repo / "Accounts").mkdir(parents=True, exist_ok=True)
    (repo / "Accounts" / ".gitkeep").write_text("", encoding="utf-8")
    (repo / "Master Records" / ".gitkeep").write_text("", encoding="utf-8")
    assert _git(
        "add",
        ".gitignore",
        ".githooks/pre-commit",
        "Scripts/Templates/Account Registry.xlsx",
        "Accounts/.gitkeep",
        "Master Records/.gitkeep",
    ).returncode == 0
    c_ok = _git("commit", "-m", "Safe source and skeleton commit")
    assert c_ok.returncode == 0, c_ok.stderr + c_ok.stdout


# ---------------------------------------------------------------------------
# Defect #6 / Section 13: External Backup Prerequisite Before Evidence Deletion
# ---------------------------------------------------------------------------


def test_c1_06_external_backup_recovery_prerequisite_for_evidence_deletion(sandbox, tmp_path: Path):
    paths, registry, catalog = sandbox
    raw_dir = paths.account_raw_dir("Accounts/Maybank")
    raw_img = _make_img(raw_dir / "receipt_backup_test.jpg", "BACKUP PREREQ TEST")

    res = _commit_payload(paths, registry, catalog, _purchase_payload(evidence_paths=[str(raw_img)]))
    html_rel = res["html_proof"]
    html_abs = paths.resolve_relative(html_rel)
    html_sha = sha256_file(html_abs)
    del_appr = record_owner_deletion_approval(
        paths,
        transaction_id=res["transaction_id"],
        account_id="A006",
        html_proof_relative_path=html_rel,
        html_proof_sha256=html_sha,
        raw_file_hashes={paths.to_relative_posix(raw_img): sha256_file(raw_img)},
        owner_confirmation_text=f"DELETE {html_sha[:8].upper()}",
        interactive_confirmed=True,
    )

    # 1. No external backup configured -> blocked, raw file preserved!
    with pytest.raises(ExternalBackupPrerequisiteError):
        delete_approved_raw_evidence(
            paths, registry, transaction_id=res["transaction_id"], account_id="A006", approval_id=del_appr["approval_id"]
        )
    assert raw_img.exists()

    # 2. Backup path INSIDE project root -> rejected as non-independent!
    inside_backup = paths.root / "local_copy"
    (inside_backup / html_rel).parent.mkdir(parents=True, exist_ok=True)
    shutil.copy2(html_abs, inside_backup / html_rel)
    with pytest.raises(ExternalBackupPrerequisiteError, match="outside"):
        delete_approved_raw_evidence(
            paths,
            registry,
            transaction_id=res["transaction_id"],
            account_id="A006",
            approval_id=del_appr["approval_id"],
            external_backup_root=inside_backup,
        )
    assert raw_img.exists()

    # 3. Outside backup exists, but HTML proof not copied yet -> rejected!
    ext_backup = tmp_path / "external_drive_backup"
    ext_backup.mkdir()
    with pytest.raises(ExternalBackupPrerequisiteError, match="(?i)missing"):
        delete_approved_raw_evidence(
            paths,
            registry,
            transaction_id=res["transaction_id"],
            account_id="A006",
            approval_id=del_appr["approval_id"],
            external_backup_root=ext_backup,
        )
    assert raw_img.exists()

    # 4. Corrupted HTML copy in external backup -> rejected!
    ext_html = ext_backup / html_rel
    ext_html.parent.mkdir(parents=True, exist_ok=True)
    ext_html.write_bytes(html_abs.read_bytes() + b"CORRUPTED")
    with pytest.raises(ExternalBackupPrerequisiteError, match="SHA-256"):
        delete_approved_raw_evidence(
            paths,
            registry,
            transaction_id=res["transaction_id"],
            account_id="A006",
            approval_id=del_appr["approval_id"],
            external_backup_root=ext_backup,
        )
    assert raw_img.exists()

    # 5. Exact verified HTML copy in external backup -> deletion succeeds!
    shutil.copy2(html_abs, ext_html)
    del_res = delete_approved_raw_evidence(
        paths,
        registry,
        transaction_id=res["transaction_id"],
        account_id="A006",
        approval_id=del_appr["approval_id"],
        external_backup_root=ext_backup,
    )
    assert del_res["ok"] is True
    assert not raw_img.exists()
    assert del_res["external_backup_verified"]["backup_html_sha256"] == html_sha


# ---------------------------------------------------------------------------
# Defects #7 & #16: Failed LibreOffice recalc & malformed formulas fail closed
# ---------------------------------------------------------------------------


def test_c1_07_and_16_libreoffice_failure_and_malformed_formula_rejection(tmp_path: Path, monkeypatch):
    wb_path = tmp_path / "calc.xlsx"
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Sheet1"
    ws["A1"] = 10
    ws["A2"] = "=A1+5"
    # Text literal starting with '=' (NOT a formula!)
    ws["A3"] = "=SUM(A1:A2)"
    ws["A3"].data_type = "s"
    ws["A3"].quotePrefix = True
    wb.save(wb_path)
    wb.close()

    # Healthy evaluation checks ONLY real formula cells (A2=15, skips text A3)
    res_ok = validate_workbook_formulas(wb_path, use_libreoffice_if_available=False)
    assert res_ok.ok is True
    assert res_ok.evaluated_values[("Sheet1", "A2")] == Decimal("15")
    assert ("Sheet1", "A3") not in res_ok.evaluated_values

    # Simulate LibreOffice non-zero exit -> validate_workbook_formulas MUST fail closed (ok=False)!
    import accounting_core.formula_eval as fe

    def _fail_run(*args, **kwargs):
        return subprocess.CompletedProcess(args=args[0], returncode=1, stdout="", stderr="LO crash")

    monkeypatch.setattr(fe, "find_libreoffice", lambda: "soffice")
    monkeypatch.setattr(fe.subprocess, "run", _fail_run)
    res_fail = validate_workbook_formulas(wb_path, use_libreoffice_if_available=True)
    assert res_fail.ok is False
    assert any("libreoffice" in e.lower() for e in res_fail.errors)

    # Test malformed Excel formulas fail cleanly (never crash with IndexError/TypeError/OverflowError)
    bad_formulas = [
        "=ROUND(1.23)",
        "=ROUND(1.23, 500)",
        "=IF(1)",
        "=ABS()",
        "=MIN()",
        "=MAX()",
        "=SUM(A1:Z99999)",
        "=1/0",
        "=UNKNOWNFUNC(1)",
    ]
    for idx, f_str in enumerate(bad_formulas):
        p = tmp_path / f"bad_{idx}.xlsx"
        bwb = openpyxl.Workbook()
        bws = bwb.active
        bws.title = "S"
        bws["A1"] = f_str
        bwb.save(p)
        bwb.close()
        ev = validate_workbook_formulas(p, use_libreoffice_if_available=False)
        assert ev.ok is False, f"Formula {f_str} should have failed validation"
        assert ev.errors


# ---------------------------------------------------------------------------
# Defects #9 & #10 / Section 9: Monetary parsing, non-finite & extreme precision
# ---------------------------------------------------------------------------


def test_c1_09_and_10_strict_monetary_parsing_separators_nonfinite_and_extreme_balances():
    # Valid unambiguous forms
    assert quantize_money("12.50") == Decimal("12.50")
    assert quantize_money("1,234.56") == Decimal("1234.56")
    assert quantize_money("1,234,567.89") == Decimal("1234567.89")
    assert quantize_money("-50.00") == Decimal("-50.00")
    assert quantize_money(Decimal("999999999999.99")) == Decimal("999999999999.99")

    # Ambiguous or decimal-comma forms MUST be rejected (never silently turned into 150!)
    for bad in ("1,50", "12,5", "1.234,56", "1,234", "1,23,456.00", "12..34", "abc", ""):
        with pytest.raises(ValueError):
            to_decimal(bad)

    # Non-finite values & booleans MUST be rejected
    for bad_nf in ("NaN", "sNaN", "Infinity", "-Infinity", "inf", float("nan"), float("inf"), float("-inf"), Decimal("NaN"), Decimal("Infinity"), True, False):
        with pytest.raises(ValueError):
            to_decimal(bad_nf)

    # IEEE-754 Excel numeric precision guard
    assert decimal_to_excel_number(Decimal("123456789012.34")) == 123456789012.34
    with pytest.raises((OverflowError, ValueError), match="precision"):
        decimal_to_excel_number(Decimal("100000000000000.01"))


# ---------------------------------------------------------------------------
# Defect #11: Collision-free Excel worksheet title sanitization
# ---------------------------------------------------------------------------


def test_c1_11_cycle_sheet_name_sanitization_collision_free(tmp_path: Path):
    c1 = "21 December 2026 - 20 January 2027 (Cycle A)"
    c2 = "21 December 2026 - 20 January 2027 (Cycle B)"
    t1 = sanitize_sheet_title(c1)
    t2 = sanitize_sheet_title(c2)
    assert len(t1) <= 31 and len(t2) <= 31
    assert t1 != t2

    c3 = "Jan/Feb 2027 Cycle"
    c4 = "Jan:Feb 2027 Cycle"
    t3 = sanitize_sheet_title(c3)
    t4 = sanitize_sheet_title(c4)
    assert t3 != t4

    wb_path = tmp_path / "cycles.xlsx"
    create_blank_account_workbook(wb_path, year=2027, account_display="Maybank", currency="MYR", cycle_title=c1, opening_balance=Decimal("500.00"))
    wb = openpyxl.load_workbook(wb_path)
    ws2 = ensure_cycle_worksheet(wb, year=2027, cycle_title=c2, account_display="Maybank", currency="MYR", opening_balance=Decimal("500.00"))
    assert len(wb.sheetnames) == 2
    assert resolve_cycle_sheet_name(wb, c1) == t1
    assert resolve_cycle_sheet_name(wb, c2) == ws2.title == t2
    wb.close()


# ---------------------------------------------------------------------------
# Defect #12 / Section 16: Strict path containment (relative & absolute)
# ---------------------------------------------------------------------------


def test_c1_12_strict_path_containment_relative_and_absolute(sandbox, tmp_path: Path):
    paths, registry, _ = sandbox
    outside = tmp_path / "outside_secret.txt"
    outside.write_text("SECRET", encoding="utf-8")

    with pytest.raises(ValueError):
        paths.resolve_relative("../outside_secret.txt")
    with pytest.raises(ValueError):
        paths.resolve_relative(outside)
    with pytest.raises(ValueError):
        paths.resolve_relative("Accounts/bad\x00name.txt")
    with pytest.raises(ValueError):
        paths.to_relative_posix(outside)

    # Payload referencing an absolute outside evidence path MUST be rejected!
    with pytest.raises(ValueError):
        tx_module.build_transaction_from_payload(
            paths, registry, _purchase_payload(evidence_paths=[str(outside)])
        )

    # Checkpoint containing escaped created_path MUST NOT touch outside file on recovery!
    cp = paths.temporary_dir / "checkpoint_99.json"
    cp.write_text(
        json.dumps(
            {
                "transaction_id": "99",
                "stage": "STAGED",
                "snapshots": [],
                "created_paths": ["../outside_secret.txt"],
                "created_dirs": [],
            }
        ),
        encoding="utf-8",
    )
    rec = inspect_and_recover_interruption(paths, registry, auto_rollback_incomplete=True)
    assert outside.exists(), "Recovery MUST NEVER touch files outside project root!"
    assert rec["ok"] is False or rec["halt_required"] is True


# ---------------------------------------------------------------------------
# Defect #13 / Section 10: UTC offsets & 100-year dates (2026-2126)
# ---------------------------------------------------------------------------


def test_c1_13_utc_offsets_and_100_year_dates_2026_to_2126(sandbox):
    paths, registry, catalog = sandbox

    # 1. Invalid UTC offsets rejected cleanly everywhere (no uncontrolled timedelta crash!)
    for bad_off in ("+99:99", "-15:00", "+14:30", "+08:60", "08:00", "UTC+8"):
        with pytest.raises(ValueError):
            validate_utc_offset(bad_off)
        with pytest.raises(ValueError):
            tx_module.build_transaction_from_payload(
                paths, registry, _purchase_payload(extra={"utc_offset": bad_off})
            )

    # Travel lookup with invalid offset does NOT crash
    hint = lookup_travel_location_verified(
        paths.journal_travel_timeline,
        local_date_val=date(2026, 12, 26),
        local_time_val=time(12, 0, 0),
        utc_offset="+99:99",
    )
    assert hint is None

    # Valid extreme offsets accepted
    assert validate_utc_offset("-12:00") == "-12:00"
    assert validate_utc_offset("+14:00") == "+14:00"
    assert validate_utc_offset("+05:30") == "+05:30"

    # 2. Leap year 2028-02-29, non-leap century 2100-02-28 (2100-02-29 invalid), midnight, 2126-12-31
    with pytest.raises(ValueError):
        date.fromisoformat("2100-02-29")

    # Century-safe OCR date parsing for 2100 and 2126
    parsed_2100 = parse_evidence_text(
        OCRRawResult(engine="ppocr", source_path="r1.jpg", success=True, raw_text="STORE\nDate: 2100-02-28 00:00:00\nTotal MYR 10.00")
    )
    assert parsed_2100.local_date == date(2100, 2, 28)
    parsed_2126 = parse_evidence_text(
        OCRRawResult(engine="ppocr", source_path="r2.jpg", success=True, raw_text="STORE\nDate: 31/12/2126 23:59:59\nTotal MYR 20.00")
    )
    assert parsed_2126.local_date == date(2126, 12, 31)

    # Commit boundary dates preserving recorded local date, time, country, and historical UTC offset verbatim
    r_leap = _commit_payload(
        paths,
        registry,
        catalog,
        _purchase_payload(
            local_date="2028-02-29",
            local_time="00:00:00",
            cycle="Feb 2028",
            opening_balance="1000.00",
            extra={"local_timezone": "America/New_York", "utc_offset": "-05:00", "country": "United States"},
        ),
    )
    assert r_leap["ok"] is True

    # DST fall-back ambiguous local time (2028-11-05 01:30:00 with explicit -04:00) & 2100-02-28
    r_dst = _commit_payload(
        paths,
        registry,
        catalog,
        _purchase_payload(
            local_date="2028-11-05",
            local_time="01:30:00",
            cycle="Nov 2028",
            opening_balance=None,
            extra={"local_timezone": "America/New_York", "utc_offset": "-04:00", "country": "United States"},
        ),
    )
    assert r_dst["ok"] is True
    r_2100 = _commit_payload(
        paths,
        registry,
        catalog,
        _purchase_payload(
            local_date="2100-02-28",
            local_time="23:59:59",
            cycle="Feb 2100",
            opening_balance=None,
            extra={"local_timezone": "Asia/Kuala_Lumpur", "utc_offset": "+08:00"},
        ),
    )
    assert r_2100["ok"] is True
    r_2126 = _commit_payload(
        paths,
        registry,
        catalog,
        _purchase_payload(
            local_date="2126-12-31",
            local_time="23:59:59",
            cycle="Dec 2126",
            opening_balance=None,
            extra={"local_timezone": "Asia/Riyadh", "utc_offset": "+03:00", "country": "Saudi Arabia"},
        ),
    )
    assert r_2126["ok"] is True

    # Verify recorded UTC offset persisted verbatim in canonical JSON & passes full verification
    j_dst = json.loads(paths.resolve_relative(r_dst["json_record"]).read_text(encoding="utf-8"))
    assert j_dst["timestamps"]["utc_offset"] == "-04:00"
    assert j_dst["timestamps"]["local_time"] == "01:30:00"
    assert verify_all_canonical_records(paths, registry)["ok"] is True


# ---------------------------------------------------------------------------
# Defects #14, #22, #23: Corrupted lock PID, stale reclaim race & external editor
# ---------------------------------------------------------------------------


def test_c1_14_22_23_locking_corrupted_pid_reclaim_race_and_external_editor_guards(tmp_path: Path):
    lock_dir = tmp_path / "lock_test"
    lock_dir.mkdir()
    lock_path = lock_dir / ".execution.lock"

    # 1. Corrupted PIDs (non-numeric, bool, null) & aged malformed JSON reclaimed safely!
    for bad_content, age_back in (
        (json.dumps({"pid": "not-a-number", "token": "t1"}), False),
        (json.dumps({"pid": True, "token": "t2"}), False),
        (json.dumps({"pid": None, "token": "t3"}), False),
        ("{INVALID_JSON", True),
    ):
        lock_path.write_text(bad_content, encoding="utf-8")
        if age_back:
            import time as _t

            old = _t.time() - 5.0
            os.utime(lock_path, (old, old))
        with ExecutionLock(lock_dir, owner_script="test", wait_timeout=1.0):
            assert lock_path.exists()
        assert not lock_path.exists()

    # 2. Concurrent stale-lock reclaim race: only one thread holds lock at a time
    lock_path.write_text(json.dumps({"pid": 99999999, "token": "stale"}), encoding="utf-8")
    active = [0]
    max_active = [0]
    succeeded = [0]
    guard = threading.Lock()

    def _worker():
        with ExecutionLock(lock_dir, owner_script="race", wait_timeout=3.0):
            with guard:
                active[0] += 1
                max_active[0] = max(max_active[0], active[0])
            import time as _t

            _t.sleep(0.03)
            with guard:
                active[0] -= 1
                succeeded[0] += 1

    threads = [threading.Thread(target=_worker) for _ in range(4)]
    for t in threads:
        t.start()
    for t in threads:
        t.join()
    assert succeeded[0] == 4
    assert max_active[0] == 1

    # 3. External spreadsheet editor lock files (~$ and .~lock.#) block atomic_save_workbook!
    wb_path = tmp_path / "2026.xlsx"
    wb = openpyxl.Workbook()
    atomic_save_workbook(wb, wb_path)
    orig_sha = sha256_file(wb_path)

    excel_lock = tmp_path / "~$2026.xlsx"
    excel_lock.write_bytes(b"excel lock")
    with pytest.raises(PermissionError, match="(?i)external lock file"):
        atomic_save_workbook(wb, wb_path)
    excel_lock.unlink()

    lo_lock = tmp_path / ".~lock.2026.xlsx#"
    lo_lock.write_text("lo lock", encoding="utf-8")
    with pytest.raises(PermissionError, match="(?i)external lock file"):
        atomic_save_workbook(wb, wb_path)
    lo_lock.unlink()

    # 4. Concurrent external modification caught via expected_sha256
    with pytest.raises(RuntimeError, match="Concurrent external modification"):
        atomic_save_workbook(wb, wb_path, expected_sha256="0" * 64)
    atomic_save_workbook(wb, wb_path, expected_sha256=orig_sha)
    wb.close()


# ---------------------------------------------------------------------------
# Defect #15: Combined forfeiture & write-off settlement status
# ---------------------------------------------------------------------------


def test_c1_15_combined_forfeiture_and_writeoff_settlement_status(sandbox):
    paths, registry, catalog = sandbox

    # Unit check on ObligationRecord status transitions
    ob = ObligationRecord(
        obligation_id="OB-01-01",
        obligation_type="deposit_recoverable",
        counterparty="Landlord",
        currency="MYR",
        original_amount=Decimal("100.00"),
    )
    ob.settlements.append(
        SettlementPaymentRecord(
            settlement_tx_id="02",
            amount=Decimal("40.00"),
            local_date="2026-12-23",
            local_time="10:00:00",
            country="Malaysia",
        )
    )
    ob.refresh_status()
    assert ob.status == "PARTIALLY RESOLVED"
    ob.forfeited_amount = Decimal("30.00")
    ob.refresh_status()
    assert ob.status == "PARTIALLY RESOLVED"
    ob.written_off_amount = Decimal("30.00")
    ob.refresh_status()
    assert ob.remaining_amount == ZERO
    assert ob.status == "FORFEITED / WRITTEN OFF"

    # Full Excel round-trip & verify_all_canonical_records
    dep_payload = {
        "account_id": "A006",
        "transaction_type": "deposit_paid",
        "title": "Apartment Deposit",
        "summary_description": "Apartment Deposit",
        "local_date": "2026-12-22",
        "local_time": "10:00:00",
        "country": "Malaysia",
        "income_cycle": "21 Dec 2026 - 20 Jan 2027",
        "opening_balance": "1000.00",
        "items": [
            {
                "description": "Refundable deposit to Landlord",
                "category": "Refundable Deposits",
                "subcategory": "Deposit Paid",
                "pre_tax_price": "100.00",
                "tax_amount": "0.00",
                "tax_mode": "not_applicable",
                "final_price": "100.00",
            }
        ],
        "obligations": [
            {
                "obligation_type": "deposit_recoverable",
                "counterparty": "Landlord",
                "currency": "MYR",
                "original_amount": "100.00",
            }
        ],
    }
    r1 = _commit_payload(paths, registry, catalog, dep_payload)
    assert r1["transaction_id"] == "01"

    # Reject simultaneous is_forfeiture=True AND is_write_off=True in real workflow
    with pytest.raises(ValueError, match="both is_forfeiture=True and is_write_off=True"):
        tx_module.prepare_commit_proposal_from_payload(
            paths,
            registry,
            catalog,
            {
                "account_id": "A006",
                "transaction_type": "deposit_forfeited",
                "title": "Invalid Dual Flag",
                "local_date": "2026-12-23",
                "local_time": "11:00:00",
                "country": "Malaysia",
                "income_cycle": "21 Dec 2026 - 20 Jan 2027",
                "items": [{"description": "Bad", "category": "Refundable Deposits", "subcategory": "Deposit Forfeited", "pre_tax_price": "10.00", "tax_amount": "0.00", "tax_mode": "not_applicable", "final_price": "10.00"}],
                "settlement_targets": [{"original_tx_id": "01", "obligation_id": "OB-01-01", "amount": "10.00", "is_forfeiture": True, "is_write_off": True}],
            },
        )

    # Forfeit 40.00, then write off remaining 60.00
    forfeit_payload = {
        "account_id": "A006",
        "transaction_type": "deposit_forfeited",
        "title": "Deposit Partial Forfeiture",
        "summary_description": "Cleaning forfeiture",
        "local_date": "2026-12-24",
        "local_time": "11:00:00",
        "country": "Malaysia",
        "income_cycle": "21 Dec 2026 - 20 Jan 2027",
        "items": [
            {
                "description": "Partial deposit forfeiture",
                "category": "Refundable Deposits",
                "subcategory": "Deposit Forfeited",
                "pre_tax_price": "40.00",
                "tax_amount": "0.00",
                "tax_mode": "not_applicable",
                "final_price": "40.00",
            }
        ],
        "settlement_targets": [
            {"original_tx_id": "01", "obligation_id": "OB-01-01", "amount": "40.00", "is_forfeiture": True, "is_write_off": False}
        ],
    }
    _commit_payload(paths, registry, catalog, forfeit_payload)

    writeoff_payload = {
        "account_id": "A006",
        "transaction_type": "deposit_forfeited",
        "title": "Deposit Remainder Write-Off",
        "summary_description": "Disputed remainder write-off",
        "local_date": "2026-12-25",
        "local_time": "12:00:00",
        "country": "Malaysia",
        "income_cycle": "21 Dec 2026 - 20 Jan 2027",
        "items": [
            {
                "description": "Deposit remainder write-off",
                "category": "Refundable Deposits",
                "subcategory": "Deposit Forfeited",
                "pre_tax_price": "60.00",
                "tax_amount": "0.00",
                "tax_mode": "not_applicable",
                "final_price": "60.00",
            }
        ],
        "settlement_targets": [
            {"original_tx_id": "01", "obligation_id": "OB-01-01", "amount": "60.00", "is_forfeiture": False, "is_write_off": True}
        ],
    }
    _commit_payload(paths, registry, catalog, writeoff_payload)

    maybank = registry.get_account("A006")
    assert maybank is not None
    txs, _ = parse_canonical_workbook(paths.account_workbook(maybank.relative_folder, 2026), maybank, project_root=paths.root)
    tx01 = next(t for t in txs if t.transaction_id == "01")
    assert tx01.obligations[0].status == "FORFEITED / WRITTEN OFF"
    assert tx01.obligations[0].forfeited_amount == Decimal("40.00")
    assert tx01.obligations[0].written_off_amount == Decimal("60.00")
    assert verify_all_canonical_records(paths, registry)["ok"] is True


# ---------------------------------------------------------------------------
# Defect #17: Interactive invalid numerical input re-prompts cleanly
# ---------------------------------------------------------------------------


def test_c1_17_interactive_invalid_numerical_input_recovers_without_crash(monkeypatch):
    inputs = iter(["abc", "1,50", "NaN", "-5.00", "42.50"])
    monkeypatch.setattr("builtins.input", lambda _prompt="": next(inputs))
    amt = tx_module._prompt_money("Amount", required=True, min_value=ZERO)
    assert amt == Decimal("42.50")

    dec_inputs = iter(["notnum", "Infinity", "-1", "6.5"])
    monkeypatch.setattr("builtins.input", lambda _prompt="": next(dec_inputs))
    rate = tx_module._prompt_decimal("Tax %", required=True, min_value=ZERO)
    assert rate == Decimal("6.5")

    int_inputs = iter(["xyz", "0", "99", "3"])
    monkeypatch.setattr("builtins.input", lambda _prompt="": next(int_inputs))
    n = tx_module._prompt_int("Qty", required=True, min_value=1, max_value=10)
    assert n == 3

    off_inputs = iter(["+99:99", "UTC+8", "+08:00"])
    monkeypatch.setattr("builtins.input", lambda _prompt="": next(off_inputs))
    off = tx_module._prompt_utc_offset("UTC Offset")
    assert off == "+08:00"


# ---------------------------------------------------------------------------
# Defects #18 & #24: Formula injection protection & tokenized direction inference
# ---------------------------------------------------------------------------


def test_c1_18_24_formula_injection_sanitization_and_direction_inference(sandbox):
    paths, registry, catalog = sandbox

    # 1. Tokenized direction inference handles spacing, parens, signed literals, and balance deltas
    assert _infer_flow_from_formula("=H6-G9") == "outgoing"
    assert _infer_flow_from_formula("=H6 + G9") == "incoming"
    assert _infer_flow_from_formula("=H6 - (G9)") == "outgoing"
    assert _infer_flow_from_formula("=H6") == "non_monetary"
    assert _infer_flow_from_formula("=CUSTOM_FORMULA", balance_before=Decimal("100.00"), balance_after=Decimal("125.00")) == "incoming"
    assert _infer_flow_from_formula("=CUSTOM_FORMULA", balance_before=Decimal("100.00"), balance_after=Decimal("75.00")) == "outgoing"

    # 2. Formula-like user text MUST be written as literal string cells (quotePrefix=True), NOT formulas!
    evil_payload = _purchase_payload(
        title="=SUM(A1:A10)",
        extra={
            "merchant": "+1+1@EVIL",
            "items": [
                {
                    "description": "=HYPERLINK(\"http://example.invalid\",\"click\")",
                    "category": "Basic Needs",
                    "subcategory": "Groceries",
                    "pre_tax_price": "15.00",
                    "tax_amount": "0.00",
                    "tax_mode": "exempt",
                    "final_price": "15.00",
                    "note": "-2*3",
                }
            ],
            "verified_total": "15.00",
        },
    )
    res = _commit_payload(paths, registry, catalog, evil_payload)
    assert res["ok"] is True

    maybank = registry.get_account("A006")
    assert maybank is not None
    wb_path = paths.account_workbook(maybank.relative_folder, 2026)
    wb = openpyxl.load_workbook(wb_path, data_only=False)
    ws = wb[wb.sheetnames[0]]
    # Verify injected title / description cells are text ('s') with quotePrefix=True
    injected_literals = {"=SUM(A1:A10)", '=HYPERLINK("http://example.invalid","click")', "-2*3"}
    found_literals: set[str] = set()
    for row in ws.iter_rows():
        for cell in row:
            if isinstance(cell.value, str) and cell.value in injected_literals:
                assert cell.data_type == "s"
                assert cell.quotePrefix is True
                found_literals.add(cell.value)
    wb.close()
    assert "=SUM(A1:A10)" in found_literals
    assert '=HYPERLINK("http://example.invalid","click")' in found_literals

    txs, _ = parse_canonical_workbook(wb_path, maybank, project_root=paths.root)
    assert txs[0].title == "=SUM(A1:A10)"
    assert txs[0].items[0].description == '=HYPERLINK("http://example.invalid","click")'
    assert verify_all_canonical_records(paths, registry)["ok"] is True


# ---------------------------------------------------------------------------
# Defects #19 & #27: Cross-year income-cycle provisioning & balance continuity
# ---------------------------------------------------------------------------


def test_c1_19_27_cross_year_income_cycle_provisioning_and_balance_continuity(sandbox):
    paths, registry, catalog = sandbox

    # Establish 2026 closing balances on A006 (Maybank: 850.00) and A001 (D360: 400.00)
    _commit_payload(
        paths,
        registry,
        catalog,
        _purchase_payload("A006", local_date="2026-12-26", amount="150.00", opening_balance="1000.00"),
    )
    _commit_payload(
        paths,
        registry,
        catalog,
        _purchase_payload("A001", local_date="2026-12-27", amount="100.00", opening_balance="500.00"),
    )

    # First transaction of 2027 starting a new income cycle (NO opening_balance passed -> carries 850.00!)
    r_2027 = _commit_payload(
        paths,
        registry,
        catalog,
        {
            "account_id": "A006",
            "transaction_type": "income_regular_allowance",
            "title": "January 2027 Allowance",
            "summary_description": "January 2027 Allowance",
            "local_date": "2027-01-02",
            "local_time": "09:00:00",
            "country": "Malaysia",
            "income_cycle": "02 Jan 2027 - 01 Feb 2027",
            "start_new_income_cycle": True,
            "previous_income_cycle": "21 Dec 2026 - 20 Jan 2027",
            "items": [
                {
                    "description": "Monthly Allowance",
                    "category": "Income",
                    "subcategory": "Regular Allowance",
                    "pre_tax_price": "500.00",
                    "tax_amount": "0.00",
                    "tax_mode": "not_applicable",
                    "final_price": "500.00",
                }
            ],
        },
    )
    assert r_2027["ok"] is True

    # Verify universal 2027 structure & carried opening balance on BOTH A006 (850->1350) and A001 (400)
    a001 = registry.get_account("A001")
    a006 = registry.get_account("A006")
    a002 = registry.get_account("A002")  # uninitialized in 2026 -> MUST stay blank, never 0.00!
    assert a001 and a006 and a002

    assert paths.account_workbook(a006.relative_folder, 2027).exists()
    assert paths.account_statements_dir(a006.relative_folder, 2027).exists()
    assert paths.account_workbook(a001.relative_folder, 2027).exists()
    assert paths.account_statements_dir(a001.relative_folder, 2027).exists()

    wb1 = openpyxl.load_workbook(paths.account_workbook(a001.relative_folder, 2027))
    assert Decimal(str(wb1[wb1.sheetnames[0]]["H4"].value)) == Decimal("400.00")
    wb1.close()

    wb2 = openpyxl.load_workbook(paths.account_workbook(a002.relative_folder, 2027))
    assert wb2[wb2.sheetnames[0]]["H4"].value is None
    wb2.close()

    assert verify_all_canonical_records(paths, registry)["ok"] is True

    # Break cross-year balance continuity on A006 2027 workbook (850 -> 800) -> verification catches it!
    wb6_path = paths.account_workbook(a006.relative_folder, 2027)
    wb6 = openpyxl.load_workbook(wb6_path)
    wb6[wb6.sheetnames[0]]["H4"].value = 800.0
    atomic_save_workbook(wb6, wb6_path)
    wb6.close()

    ver_bad = verify_all_canonical_records(paths, registry)
    assert ver_bad["ok"] is False
    assert any("cross-year" in e.lower() or "continuity" in e.lower() for e in _all_ver_errors(ver_bad))


# ---------------------------------------------------------------------------
# Defects #25 & #26: Orphaned evidence & canonical Excel proof_sha without JSON
# ---------------------------------------------------------------------------


def test_c1_25_26_orphaned_evidence_and_missing_json_proof_integrity(sandbox):
    paths, registry, catalog = sandbox
    raw_dir = paths.account_raw_dir("Accounts/Maybank")
    ev_img = _make_img(raw_dir / "proof_meta_test.jpg", "PROOF SHA META TEST")

    res = _commit_payload(paths, registry, catalog, _purchase_payload(evidence_paths=[str(ev_img)]))
    html_p = paths.resolve_relative(res["html_proof"])
    json_p = paths.resolve_relative(res["json_record"])
    ev_dir = html_p.parent

    # Verify canonical Excel parsed tx.html_proof_sha256 from META row!
    maybank = registry.get_account("A006")
    assert maybank is not None
    txs, _ = parse_canonical_workbook(paths.account_workbook(maybank.relative_folder, 2026), maybank, project_root=paths.root)
    assert txs[0].html_proof_sha256 == res["html_proof_sha256"]

    # Delete JSON sidecar AND tamper HTML proof -> verification MUST STILL catch tamper via Excel proof_sha!
    orig_html = html_p.read_bytes()
    orig_json = json_p.read_bytes()
    json_p.unlink()
    html_p.write_bytes(orig_html + b"<!-- tampered -->")

    ver_tamper = verify_all_canonical_records(paths, registry)
    assert ver_tamper["ok"] is False
    assert any("sha-256" in e.lower() or "hash" in e.lower() or "tamper" in e.lower() for e in _all_ver_errors(ver_tamper))

    # Restore valid HTML & JSON, then test orphaned HTML, orphaned JSON, and unexpected file detection
    html_p.write_bytes(orig_html)
    json_p.write_bytes(orig_json)
    assert verify_all_canonical_records(paths, registry)["ok"] is True

    orphan_html = ev_dir / "99_2026-12-29_120000_Transaction99_Proof.html"
    orphan_json = ev_dir / "99_2026-12-29_120000_Transaction99.json"
    stray_txt = ev_dir / "stray_notes.txt"
    orphan_html.write_text("<html>orphan</html>", encoding="utf-8")
    orphan_json.write_text(json.dumps({"transaction_id": "99"}), encoding="utf-8")
    stray_txt.write_text("unexpected", encoding="utf-8")

    ver_orphans = verify_all_canonical_records(paths, registry)
    assert ver_orphans["ok"] is False
    joined = "\n".join(_all_ver_errors(ver_orphans))
    assert orphan_html.name in joined
    assert orphan_json.name in joined
    assert stray_txt.name in joined


# ---------------------------------------------------------------------------
# Section 7: 100-Year Yearly Reservation Partitioning & Capacity Bounds
# ---------------------------------------------------------------------------


def test_c1_section7_yearly_reservation_partitioning_and_capacity_bounds(sandbox, monkeypatch):
    paths, registry, catalog = sandbox
    monkeypatch.setenv("MONEY_ACCOUNTING_MAX_ACTIVE_RESERVATIONS", "3")

    # Commit 3 txs in 2026 (01, 02, 03) + 1 retired rolled-back tx in 2026 (04)
    _commit_payload(paths, registry, catalog, _purchase_payload(local_date="2026-12-22", opening_balance="1000.00"))
    _commit_payload(paths, registry, catalog, _purchase_payload(local_date="2026-12-23", opening_balance=None))
    _commit_payload(paths, registry, catalog, _purchase_payload(local_date="2026-12-24", opening_balance=None))
    with pytest.raises(InterruptedError):
        _commit_payload(
            paths, registry, catalog, _purchase_payload(local_date="2026-12-25", opening_balance=None), simulate_interrupt="PRIMARY_COMMITTED"
        )
    assert inspect_and_recover_interruption(paths, registry, auto_rollback_incomplete=True)["ok"] is True

    # Commit 3 txs in 2027 (05, 06, 07) -> auto-archiving triggers & appends all 4 finalized 2026 rows (01..04)!
    r5 = _commit_payload(paths, registry, catalog, _purchase_payload(local_date="2027-01-02", cycle="Jan 2027", opening_balance=None))
    r6 = _commit_payload(paths, registry, catalog, _purchase_payload(local_date="2027-01-03", cycle="Jan 2027", opening_balance=None))
    r7 = _commit_payload(paths, registry, catalog, _purchase_payload(local_date="2027-01-04", cycle="Jan 2027", opening_balance=None))
    assert r5["transaction_id"] == "05"
    assert r6["transaction_id"] == "06"
    assert r7["transaction_id"] == "07"

    arch_2026 = paths.master_records_dir / "2026" / "Number Reservations 2026.xlsx"
    assert arch_2026.exists(), "Finalized 2026 reservations should archive into Master Records/2026/Number Reservations 2026.xlsx"

    # Active reservation table stayed bounded; archived 2026 rows include retired Tx 04!
    active_rows = registry.list_reservations(include_archives=False)
    archived_rows, arch_errs = registry.list_archived_reservations_detailed()
    assert not arch_errs
    assert len(active_rows) <= 3
    archived_ids = {r["tx_id"]: r["status"] for r in archived_rows}
    assert archived_ids["01"] == "COMMITTED"
    assert archived_ids["04"] == "ROLLED_BACK_ID_RETIRED"

    # Next allocated ID MUST continue monotonically at "08" and NEVER reuse retired "04"!
    assert registry.peek_next_transaction_id() == "08"
    assert verify_all_canonical_records(paths, registry)["ok"] is True

    # Mathematical 100-year capacity check (2.67M transactions / 100 years -> ~26,700 rows/year << 1,048,576)
    EXCEL_MAX_ROWS = 1_048_576
    tx_100yr = 2_670_000
    tx_per_year = tx_100yr / 100
    assert tx_per_year + 1 < EXCEL_MAX_ROWS * 0.05


# ---------------------------------------------------------------------------
# Section 8: Rebuildable Derived Index Cache Correctness & Invalidation
# ---------------------------------------------------------------------------


def test_c1_section8_rebuildable_derived_cache_correctness_and_invalidation(sandbox, monkeypatch):
    paths, registry, catalog = sandbox
    _commit_payload(paths, registry, catalog, _purchase_payload(local_date="2026-12-22", opening_balance="1000.00"))
    _commit_payload(paths, registry, catalog, _purchase_payload(local_date="2027-01-05", cycle="Jan 2027", opening_balance=None))

    # First cached scan populates .canonical_index_cache.json
    scan1 = scan_canonical_workbooks(paths, registry, use_derived_cache=True)
    cache_file = paths.temporary_dir / _DERIVED_CACHE_FILENAME
    assert cache_file.exists()

    # Second cached scan MUST serve unchanged workbooks from cache without re-parsing them!
    parse_calls: List[str] = []
    import accounting_core.recovery as rec_mod

    orig_parse = rec_mod.parse_canonical_workbook

    def _counting_parse(wb_p, acc, **kw):
        parse_calls.append(wb_p.name)
        return orig_parse(wb_p, acc, **kw)

    monkeypatch.setattr(rec_mod, "parse_canonical_workbook", _counting_parse)
    scan2 = scan_canonical_workbooks(paths, registry, use_derived_cache=True)
    assert parse_calls == [], f"Expected 0 workbook reparses on clean cache hit, got {parse_calls}"
    assert scan2["cache_hits"] >= 1
    assert len(scan2["occurrences"]) == len(scan1["occurrences"]) == 2

    # Corrupted cache file falls back transparently without failing!
    cache_file.write_text("{CORRUPT_CACHE", encoding="utf-8")
    scan3 = scan_canonical_workbooks(paths, registry, use_derived_cache=True)
    assert len(scan3["occurrences"]) == 2
    assert len(parse_calls) > 0

    # Read-only verification NEVER relies on cache (always parses populated canonical workbooks directly)
    parse_calls.clear()
    ver = verify_all_canonical_records(paths, registry)
    assert ver["ok"] is True
    assert sorted(parse_calls) == ["2026.xlsx", "2027.xlsx"]


# ---------------------------------------------------------------------------
# Section 12: Future Schema Version Rejection
# ---------------------------------------------------------------------------


def test_c1_section12_future_schema_version_rejection(sandbox):
    paths, registry, catalog = sandbox
    assert validate_supported_schema_version("1.0") == "1.0"
    assert validate_supported_schema_version("1.5") == "1.5"
    assert validate_supported_schema_version("") == "1.0.0"
    for bad_ver in ("2.0", "99.1", "invalid"):
        with pytest.raises(ValueError, match="Unsupported|Invalid"):
            validate_supported_schema_version(bad_ver)

    # JSON sidecar with future schema_version "2.0" rejected
    r1 = _commit_payload(paths, registry, catalog, _purchase_payload())
    j_data = json.loads(paths.resolve_relative(r1["json_record"]).read_text(encoding="utf-8"))
    j_data["schema_version"] = "2.0"
    with pytest.raises(ValueError, match="Unsupported"):
        deserialize_transaction(j_data)

    # HTML proof with future manifest schema_version "2.0" rejected
    raw_dir = paths.account_raw_dir("Accounts/Maybank")
    img = _make_img(raw_dir / "schema_test.jpg", "SCHEMA TEST")
    r2 = _commit_payload(paths, registry, catalog, _purchase_payload(local_date="2026-12-23", opening_balance=None, evidence_paths=[str(img)]))
    html_p = paths.resolve_relative(r2["html_proof"])
    raw_html = html_p.read_text(encoding="utf-8")
    assert '"schema_version": "1.0.0"' in raw_html
    tampered_html = raw_html.replace('"schema_version": "1.0.0"', '"schema_version": "2.0.0"')
    html_copy = paths.temporary_dir / "future_schema_proof.html"
    html_copy.write_text(tampered_html, encoding="utf-8")
    v_res = verify_html_proof(html_copy)
    assert v_res["ok"] is False
    assert any("unsupported" in e.lower() or "schema" in e.lower() for e in v_res["errors"])


# ---------------------------------------------------------------------------
# Sections 5 & 14: Financial Interaction Chain & Approval Tampering/Replay
# ---------------------------------------------------------------------------


def test_c1_section5_and_14_financial_interactions_and_approval_tampering(sandbox):
    paths, registry, catalog = sandbox
    cycle = "21 Dec 2026 - 20 Jan 2027"

    # 1. FX Purchase (USD receipt paid from MYR account with proportional allocation)
    r_fx = _commit_payload(
        paths,
        registry,
        catalog,
        {
            "account_id": "A006",
            "transaction_type": "purchase",
            "title": "FX Bookstore Order",
            "summary_description": "FX Bookstore Order",
            "local_date": "2026-12-22",
            "local_time": "10:00:00",
            "country": "Malaysia",
            "income_cycle": cycle,
            "opening_balance": "1000.00",
            "purchase_currency": "USD",
            "purchase_amount": "30.00",
            "bank_deduction": "133.33",
            "exchange_rate": "4.444333",
            "allocate_fx_to_items": True,
            "items": [
                {"description": "Book A", "category": "Education", "subcategory": "Books", "final_price": "10.00", "original_currency": "USD", "original_amount": "10.00"},
                {"description": "Book B", "category": "Education", "subcategory": "Books", "final_price": "20.00", "original_currency": "USD", "original_amount": "20.00"},
            ],
        },
    )
    assert r_fx["ok"] is True
    j_fx = json.loads(paths.resolve_relative(r_fx["json_record"]).read_text(encoding="utf-8"))
    assert sum(Decimal(it["final_price"]) for it in j_fx["items"]) == Decimal("133.33")

    # 2. Partial Refund linked to FX purchase
    r_ref = _commit_payload(
        paths,
        registry,
        catalog,
        {
            "account_id": "A006",
            "transaction_type": "refund_partial",
            "title": "Book A Refund",
            "summary_description": "Partial refund for Book A",
            "local_date": "2026-12-23",
            "local_time": "11:00:00",
            "country": "Malaysia",
            "income_cycle": cycle,
            "related_transaction_ids": [r_fx["transaction_id"]],
            "items": [
                {"description": "Refund Book A", "category": "Refunds", "subcategory": "Partial Refund", "pre_tax_price": "44.44", "tax_amount": "0.00", "tax_mode": "not_applicable", "final_price": "44.44"}
            ],
        },
    )
    assert r_ref["ok"] is True

    # 3. Currency exchange (MYR -> SAR) + Account closure blocked on non-zero balance, allowed at zero
    r_ex = _commit_payload(
        paths,
        registry,
        catalog,
        {
            "account_id": "A006",
            "counterparty_account_id": "A001",
            "transaction_type": "currency_exchange",
            "title": "Exchange MYR to SAR",
            "summary_description": "Exchange MYR to SAR",
            "local_date": "2026-12-24",
            "local_time": "12:00:00",
            "country": "Malaysia",
            "income_cycle": cycle,
            "exchange_rate": "0.85",
            "counterparty_amount": "85.00",
            "counterparty_opening_balance": "0.00",
            "items": [
                {"description": "Convert 100.00 MYR to 85.00 SAR", "category": "Transfers", "subcategory": "Currency Exchange", "pre_tax_price": "100.00", "tax_amount": "0.00", "tax_mode": "not_applicable", "final_price": "100.00"}
            ],
        },
    )
    assert r_ex["ok"] is True

    # Non-zero account A001 (85.00 SAR) cannot be closed!
    with pytest.raises(ValueError, match="non-zero"):
        registry.close_account("A001", closing_date="2026-12-25", approved=True)

    # 4. Approval tampering & stale-state rejection (Section 14)
    prop = tx_module.prepare_commit_proposal_from_payload(
        paths, registry, catalog, _purchase_payload("A006", local_date="2026-12-25", amount="10.00", opening_balance=None)
    )
    code = prop["payload_sha256"][:8].upper()
    appr = record_owner_commit_approval(
        paths, prop["proposal_id"], owner_confirmation_text=f"APPROVE {code}", interactive_confirmed=True
    )

    # Tamper amount AFTER approval -> MUST be rejected!
    tampered_payload = json.loads(json.dumps(prop["payload"]))
    tampered_payload["verified_total"] = "99.00"
    tampered_payload["items"][0]["final_price"] = "99.00"
    tampered_payload["items"][0]["pre_tax_price"] = "99.00"
    tx_bad, ev_bad, cp_bad, st_bad, opts_bad = tx_module.build_transaction_from_payload(paths, registry, tampered_payload)
    with pytest.raises(PermissionError):
        commit_transaction(
            paths=paths,
            registry=registry,
            catalog=catalog,
            tx=tx_bad,
            source_evidence_files=ev_bad,
            commit_approval_id=appr["approval_id"],
            counterparty_tx=cp_bad,
            settlement_targets=st_bad,
            opening_balance_if_uninitialized=opts_bad["opening_balance"],
            operator_mode="script",
        )

    assert verify_all_canonical_records(paths, registry)["ok"] is True


# ---------------------------------------------------------------------------
# Cycle 2 Regressions: ID Traversal, Single-Leg Transfer, Cache Coherence,
# Unicode Digits, Unsafe Filenames, and Excel Cell/Row Capacity Guards
# ---------------------------------------------------------------------------


def test_c2_01_approval_proposal_journal_id_traversal_and_corrupt_proposal(sandbox):
    from accounting_core.approvals import (
        approval_file_path,
        cleanup_proposal_and_approval,
        load_proposal,
        proposal_file_path,
    )
    from accounting_core.evidence_cleanup import cleanup_journal_path

    paths, _, _ = sandbox
    sentinel = paths.temporary_dir / "sentinel_keep.json"
    sentinel.write_text('{"keep": true}', encoding="utf-8")

    for bad_id in ("../sentinel_keep", "../../etc/passwd", "sub/id", r"sub\id", "", "bad id", "a\x00b"):
        with pytest.raises(ValueError):
            approval_file_path(paths, bad_id)
        with pytest.raises(ValueError):
            proposal_file_path(paths, bad_id)
        with pytest.raises(ValueError):
            cleanup_journal_path(paths, "01", "A006", bad_id)
        if bad_id:
            with pytest.raises(ValueError):
                cleanup_proposal_and_approval(paths, proposal_id=bad_id)
    assert sentinel.exists(), "Traversal attempt must NEVER delete sentinel file!"

    # Corrupted proposal JSON raises clean ValueError (never raw JSONDecodeError)
    bad_prop = proposal_file_path(paths, "PROP-CORRUPT-01")
    bad_prop.parent.mkdir(parents=True, exist_ok=True)
    bad_prop.write_text("{BROKEN_JSON", encoding="utf-8")
    with pytest.raises(ValueError, match="Corrupted commit proposal"):
        load_proposal(paths, "PROP-CORRUPT-01")


def test_c2_02_single_leg_transfer_nonfinite_fx_and_cache_coherence(sandbox):
    from accounting_core.models import TransactionItem, TransactionRecord
    from accounting_core.recovery import load_derived_index_cache, save_derived_index_cache
    from accounting_core.sync_master import synchronize_master_workbook
    from accounting_core.transfers import validate_and_consolidate_same_id_legs, validate_transfer_pair

    paths, registry, catalog = sandbox

    # 1. Single-leg transfer MUST be rejected by validate_and_consolidate_same_id_legs
    leg = TransactionRecord(
        transaction_id="01",
        account_id="A006",
        account_display_name="Maybank",
        currency="MYR",
        transaction_type="internal_transfer",
        title="Half Transfer",
        summary_description="Half Transfer",
        primary_category="Transfers",
        primary_subcategory="Internal Transfer",
        local_date=date(2026, 12, 22),
        local_time=time(10, 0, 0),
        country="Malaysia",
        income_cycle="Dec 2026",
        items=[TransactionItem(description="Xfer", category="Transfers", subcategory="Internal Transfer", pre_tax_price=Decimal("50.00"), tax_amount=ZERO, final_price=Decimal("50.00"))],
        verified_total=Decimal("50.00"),
        balance_before=Decimal("100.00"),
        balance_after=Decimal("50.00"),
        flow_direction="outgoing",
    )
    with pytest.raises(ValueError, match="MISSING COUNTERPARTY LEG"):
        validate_and_consolidate_same_id_legs("01", [leg])

    # 2. Non-finite exchange_rate rejected cleanly by validate_transfer_pair (no InvalidOperation crash!)
    leg_fx_a = TransactionRecord(
        transaction_id="02", account_id="A006", account_display_name="Maybank", currency="MYR",
        transaction_type="currency_exchange", title="FX", summary_description="FX",
        primary_category="Transfers", primary_subcategory="Currency Exchange",
        local_date=date(2026, 12, 22), local_time=time(10, 0, 0), country="Malaysia", income_cycle="Dec 2026",
        items=[TransactionItem(description="FX", category="Transfers", subcategory="Currency Exchange", pre_tax_price=Decimal("100.00"), tax_amount=ZERO, final_price=Decimal("100.00"))],
        verified_total=Decimal("100.00"), balance_before=Decimal("500.00"), balance_after=Decimal("400.00"),
        flow_direction="outgoing", exchange_rate=Decimal("NaN"),
        counterparty_account_id="A001", counterparty_currency="SAR", counterparty_amount=Decimal("85.00"),
    )
    leg_fx_b = TransactionRecord(
        transaction_id="02", account_id="A001", account_display_name="D360 - Daily Purchases", currency="SAR",
        transaction_type="currency_exchange", title="FX", summary_description="FX",
        primary_category="Transfers", primary_subcategory="Currency Exchange",
        local_date=date(2026, 12, 22), local_time=time(10, 0, 0), country="Malaysia", income_cycle="Dec 2026",
        items=[TransactionItem(description="FX", category="Transfers", subcategory="Currency Exchange", pre_tax_price=Decimal("85.00"), tax_amount=ZERO, final_price=Decimal("85.00"))],
        verified_total=Decimal("85.00"), balance_before=Decimal("0.00"), balance_after=Decimal("85.00"),
        flow_direction="incoming", exchange_rate=Decimal("NaN"),
        counterparty_account_id="A006", counterparty_currency="MYR", counterparty_amount=Decimal("100.00"),
    )
    errs = validate_transfer_pair(leg_fx_a, leg_fx_b, require_exchange_rate=False)
    assert any("finite" in e.lower() for e in errs)

    # 3. Stale cache-field spread protection in sync_master.py when prior-year SHA changes
    _commit_payload(paths, registry, catalog, _purchase_payload(local_date="2026-12-22", opening_balance="1000.00"))
    _commit_payload(paths, registry, catalog, _purchase_payload(local_date="2027-01-05", cycle="Jan 2027", opening_balance=None))
    wb26_rel = "Accounts/Maybank/2026/2026.xlsx"
    cache = load_derived_index_cache(paths)
    cache["workbooks"][wb26_rel] = {
        "sha256": "0" * 64,
        "formula_ok": True,
        "has_open_obligations": False,
        "latest_balances": {"stale": True},
        "occurrences": [],
    }
    save_derived_index_cache(paths, cache)
    synchronize_master_workbook(paths, registry, 2027)
    updated_entry = load_derived_index_cache(paths)["workbooks"][wb26_rel]
    assert updated_entry["sha256"] != "0" * 64
    assert "latest_balances" not in updated_entry and "formula_ok" not in updated_entry


def test_c2_03_unicode_digits_unsafe_tx_filename_and_excel_cell_row_limits(tmp_path: Path):
    from accounting_core.excel_engine import append_transaction_to_sheet, set_text_cell
    from accounting_core.models import TransactionItem, TransactionRecord
    from accounting_core.numbering import (
        build_evidence_filename,
        build_transaction_artifact_stem,
        parse_canonical_tx_number,
    )
    from accounting_core.paths import is_year_dir

    # 1. Non-ASCII Unicode digits rejected as canonical numbers & year dirs
    assert parse_canonical_tx_number("01") == 1
    assert parse_canonical_tx_number("٠١") is None
    assert parse_canonical_tx_number("²") is None
    unicode_dir = tmp_path / "٢٠٢٦"
    unicode_dir.mkdir()
    assert is_year_dir(unicode_dir) is False
    ascii_dir = tmp_path / "2026"
    ascii_dir.mkdir()
    assert is_year_dir(ascii_dir) is True

    # 2. Unsafe tx_id / sequence / extension rejected in filename builders
    for bad_tx in ("../01", "01/02", "01:bad", "", "01\x00"):
        with pytest.raises(ValueError):
            build_transaction_artifact_stem(bad_tx, date(2026, 12, 22), time(10, 0, 0))
        with pytest.raises(ValueError):
            build_evidence_filename(bad_tx, date(2026, 12, 22), time(10, 0, 0), 1, "Receipt", ".jpg")
    with pytest.raises(ValueError):
        build_evidence_filename("01", date(2026, 12, 22), time(10, 0, 0), 0, "Receipt", ".jpg")

    # 3. Excel 32,767-char cell ceiling & 1,048,576-row worksheet ceiling enforced cleanly
    wb = openpyxl.Workbook()
    ws = wb.active
    with pytest.raises(ValueError, match="32767|32,767"):
        set_text_cell(ws, 1, 1, "X" * 32_768)

    tx = TransactionRecord(
        transaction_id="01", account_id="A006", account_display_name="Maybank", currency="MYR",
        transaction_type="purchase", title="Overflow Test", summary_description="Overflow Test",
        primary_category="Basic Needs", primary_subcategory="Groceries",
        local_date=date(2026, 12, 22), local_time=time(10, 0, 0), country="Malaysia", income_cycle="Dec 2026",
        items=[TransactionItem(description="Item", category="Basic Needs", subcategory="Groceries", pre_tax_price=Decimal("10.00"), tax_amount=ZERO, final_price=Decimal("10.00"))],
        verified_total=Decimal("10.00"), balance_before=Decimal("100.00"), balance_after=Decimal("90.00"),
    )
    with pytest.raises(OverflowError, match="1,048,576"):
        append_transaction_to_sheet(
            ws,
            tx,
            _prev_block={"end_row": 1_048_570, "bal_after_row": 1_048_565},
            _skip_block_scan=True,
        )
    wb.close()


def test_c2_04_bank_statement_new_year_rollback_cleans_dirs(sandbox, monkeypatch):
    import accounting_core.bank_statements as bs_mod

    paths, registry, _ = sandbox
    maybank = registry.get_account("A006")
    assert maybank is not None
    raw_dir = paths.account_raw_dir(maybank.relative_folder)
    pdf_src = _make_pdf(raw_dir / "maybank_jan2027.pdf", "Maybank Statement 2027-01-01 to 2027-01-31")

    insp = BankStatementInspection(
        account_id="A006",
        institution="Maybank",
        account_display="Maybank",
        source_path=pdf_src,
        sha256=sha256_file(pdf_src),
        file_valid=True,
        total_pages=1,
        period_start=date(2027, 1, 1),
        period_end=date(2027, 1, 31),
        covered_years=[2027],
        spans_multiple_years=False,
    )

    def _boom(*_args, **_kwargs):
        raise OSError("Simulated disk failure during bank statement copy")

    monkeypatch.setattr(bs_mod, "atomic_copy_file", _boom)
    with pytest.raises(OSError, match="Simulated disk failure"):
        finalize_bank_statement(paths, registry, insp, primary_year=2027, approved=True)

    # Rollback MUST remove newly created 2027 directory completely so no orphan year dir trips verification!
    assert not (paths.account_folder(maybank.relative_folder) / "2027").exists()
    assert pdf_src.exists()
    assert verify_all_canonical_records(paths, registry)["ok"] is True


# ---------------------------------------------------------------------------
# Cycle 3 Regressions: Reactivation Formula Guard, Empty Multi-Sheet Continuity,
# Cleanup Journal Path Containment, OCR Noise/TZ Hygiene, Stage 7 Discount/Service,
# and Recovery External Backup Forwarding
# ---------------------------------------------------------------------------


def test_c3_01_reactivate_account_formula_guard_and_empty_sheet_continuity(sandbox):
    from accounting_core.excel_engine import create_blank_account_workbook, ensure_cycle_worksheet

    paths, registry, _ = sandbox

    # 1. Reactivating an account whose existing note starts with '=' MUST keep literal text (not formula)
    rec = registry.add_account(
        institution="FormulaNoteBank",
        account_name="Main",
        currency="MYR",
        account_type="Bank",
        notes="=SUM(A1:A5) legacy note",
        approved=True,
    )
    registry.close_account(rec.account_id, closing_date="2026-12-22", approved=True)
    registry.reactivate_account(rec.account_id, reason="+1+1 reopened", approved=True)

    wb = openpyxl.load_workbook(paths.account_registry, data_only=False)
    try:
        ws = wb["Accounts"]
        note_cell = None
        for r in range(3, ws.max_row + 1):
            if str(ws.cell(r, 1).value or "").strip() == rec.account_id:
                note_cell = ws.cell(r, 12)
                break
        assert note_cell is not None
        assert note_cell.data_type == "s"
        assert note_cell.quotePrefix is True
        assert str(note_cell.value).startswith("=SUM(A1:A5)")
    finally:
        wb.close()

    # 2. parse_canonical_workbook populates out_latest_balances even on 0-tx literal-balance workbooks
    wb_path = paths.account_workbook(rec.relative_folder, 2026)
    create_blank_account_workbook(
        wb_path,
        year=2026,
        account_display=rec.display_name,
        currency=rec.currency,
        cycle_title="Dec 2026",
        opening_balance=Decimal("500.00"),
    )
    lb_out: dict = {}
    txs, fres = parse_canonical_workbook(wb_path, rec, project_root=paths.root, out_latest_balances=lb_out)
    assert txs == [] and fres.ok is True
    assert lb_out["by_sheet"]["Dec 2026"][0] == Decimal("500.00")

    # 3. verify_all_canonical_records catches manually mismatched literal H4 across two 0-tx/0-formula sheets
    wb_acc = openpyxl.load_workbook(wb_path, data_only=False)
    ensure_cycle_worksheet(
        wb_acc,
        year=2026,
        cycle_title="Jan 2027",
        account_display=rec.display_name,
        currency=rec.currency,
        opening_balance=Decimal("777.00"),  # Mismatched literal (500.00 -> 777.00) with 0 formulas!
    )
    atomic_save_workbook(wb_acc, wb_path)
    wb_acc.close()

    audit = verify_all_canonical_records(paths, registry)
    assert audit["ok"] is False
    assert any("Balance continuity broken across sheets" in e for e in audit["workbook_errors"])


def test_c3_02_cleanup_journal_path_containment_and_corrupted_resume(sandbox, tmp_path: Path):
    from accounting_core.evidence_cleanup import (
        CleanupRecoveryAnomalyError,
        ExternalBackupPrerequisiteError,
        UnsafeDeletionPathError,
        inspect_cleanup_journal_state,
        resume_evidence_cleanup,
        verify_external_backup_copy,
    )

    paths, registry, _ = sandbox

    # 1. Tampered cleanup journal with escaping HTML & raw paths MUST classify safely (never crash!)
    j_path = paths.temporary_dir / "cleanup_journal_01_A006_APPR_TEST.json"
    j_path.parent.mkdir(parents=True, exist_ok=True)
    j_path.write_text(
        json.dumps(
            {
                "journal_id": "CLN-01-A006-APPR_TEST",
                "transaction_id": "01",
                "account_id": "A006",
                "approval_id": "APPR_TEST",
                "finalized_html_path": "../../outside.html",
                "finalized_html_sha256": "a" * 64,
                "stage": "DELETING",
                "files": [
                    {
                        "raw_relative_path": "../../outside_secret.txt",
                        "approved_sha256": "b" * 64,
                        "status": "DELETED",
                    }
                ],
            }
        ),
        encoding="utf-8",
    )
    state = inspect_cleanup_journal_state(paths, registry, j_path)
    assert state["can_resume_safely"] is False
    assert state["html_status"] == "INVALID_PATH"
    assert len(state["unsafe_paths"]) == 1

    # 2. resume_evidence_cleanup rejects journals outside Z-Temporary and corrupted JSON cleanly
    outside_j = tmp_path / "outside_journal.json"
    outside_j.write_text("{}", encoding="utf-8")
    with pytest.raises(UnsafeDeletionPathError):
        resume_evidence_cleanup(paths, registry, outside_j)

    j_path.write_text("{BROKEN_JSON", encoding="utf-8")
    with pytest.raises(CleanupRecoveryAnomalyError):
        resume_evidence_cleanup(paths, registry, j_path)
    j_path.unlink(missing_ok=True)

    # 3. verify_external_backup_copy rejects escaping or absolute html_rel upfront
    ext_dir = tmp_path / "ext_backup"
    ext_dir.mkdir()
    for bad_rel in ("../escape.html", str(tmp_path / "abs.html")):
        with pytest.raises(ExternalBackupPrerequisiteError):
            verify_external_backup_copy(paths, bad_rel, "0" * 64, ext_dir)


def test_c3_03_ocr_noisy_commas_and_invoice_number_tz_false_positive(tmp_path: Path):
    from accounting_core.ocr_engine import OCRRawResult, parse_evidence_text

    # Invoice suffix '-1230', invalid '-1459', malformed OCR comma totals '1,23.45' & ',9.99'
    noisy_raw = OCRRawResult(
        engine="PP-OCR",
        source_path=tmp_path / "noisy_receipt.jpg",
        success=True,
        raw_text=(
            "Jaya Grocer\n"
            "Receipt No: INV-1230\n"
            "Order Ref-1459\n"
            "Date: 2026-12-26 14:30:00\n"
            "Milk ,9.99\n"
            "Bread 5.00\n"
            "Subtotal: 1,23.45\n"
            "Grand Total: 1,23.45\n"
        ),
        lines=[
            "Jaya Grocer",
            "Receipt No: INV-1230",
            "Order Ref-1459",
            "Date: 2026-12-26 14:30:00",
            "Milk ,9.99",
            "Bread 5.00",
            "Subtotal: 1,23.45",
            "Grand Total: 1,23.45",
        ],
    )
    parsed = parse_evidence_text(noisy_raw)
    assert parsed.detected_utc_offset is None, "Must NOT mistake INV-1230 or Ref-1459 for a UTC offset!"
    assert parsed.total_amount is None
    assert any("ambiguous formatting" in w for w in parsed.warnings)
    assert len(parsed.items) == 1 and parsed.items[0]["description"] == "Bread"

    # Valid UTC offsets MUST still be extracted cleanly
    valid_raw = OCRRawResult(
        engine="PP-OCR",
        source_path=tmp_path / "good_receipt.jpg",
        success=True,
        raw_text="Receipt\n2026-12-26T14:30:00+08:00\nTotal: RM 15.00\n",
        lines=["Receipt", "2026-12-26T14:30:00+08:00", "Total: RM 15.00"],
    )
    parsed_ok = parse_evidence_text(valid_raw)
    assert parsed_ok.local_date == date(2026, 12, 26)
    assert parsed_ok.local_time == time(14, 30, 0)
    assert parsed_ok.detected_utc_offset == "+08:00"
    assert parsed_ok.total_amount == Decimal("15.00")

    # UTC+08:00 must extract +08:00, not bare UTC (+00:00)
    utc_off_raw = OCRRawResult(
        engine="PP-OCR",
        source_path=tmp_path / "utc_off.jpg",
        success=True,
        raw_text="Receipt\n2026-12-26 14:30:00 UTC+08:00\nTotal: RM 15.00\n",
        lines=["Receipt", "2026-12-26 14:30:00 UTC+08:00", "Total: RM 15.00"],
    )
    assert parse_evidence_text(utc_off_raw).detected_utc_offset == "+08:00"

    # Non-ASCII Arabic-Indic digits rejected in UTC offset validation
    with pytest.raises(ValueError):
        validate_utc_offset("+٠٨:٠٠")


def test_c3_04_stage7_correction_preserves_discount_service_and_recover_backup_root(
    sandbox, tmp_path: Path, monkeypatch
):
    from accounting_core.approvals import record_owner_deletion_approval
    from accounting_core.evidence_cleanup import delete_approved_raw_evidence
    from accounting_core.excel_engine import verify_transaction_math
    from accounting_core.models import TransactionItem, TransactionRecord
    from accounting_core.recovery import inspect_and_recover_interruption

    paths, registry, catalog = sandbox

    # 1. Stage 7 item corrections preserve discount_amount & service_charge_amount
    item = TransactionItem(
        description="Coffee",
        category="Basic Needs",
        subcategory="Groceries",
        pre_tax_price=Decimal("10.00"),
        tax_amount=Decimal("0.60"),
        tax_mode="exclusive",
        discount_amount=Decimal("2.00"),
        service_charge_amount=Decimal("1.00"),
        final_price=Decimal("9.60"),
    )
    tx = TransactionRecord(
        transaction_id="01",
        account_id="A006",
        account_display_name="Maybank",
        currency="MYR",
        transaction_type="purchase",
        title="Cafe",
        summary_description="Cafe",
        primary_category="Basic Needs",
        primary_subcategory="Groceries",
        local_date=date(2026, 12, 22),
        local_time=time(10, 0, 0),
        country="Malaysia",
        income_cycle="Dec 2026",
        items=[item],
        verified_total=Decimal("9.60"),
        balance_before=Decimal("100.00"),
        balance_after=Decimal("90.40"),
    )

    # Change pre-tax price from 10.00 -> 20.00: final = 20.00 + 0.60 - 2.00 + 1.00 = 19.60
    inputs = iter(["1", "1", "4", "20.00"])
    monkeypatch.setattr("builtins.input", lambda _p="": next(inputs))
    tx_module._interactive_corrections_stage7(tx, catalog)
    assert tx.items[0].final_price == Decimal("19.60")

    # Change tax rate to 10%: tax = 2.00, final = 20.00 + 2.00 - 2.00 + 1.00 = 21.00
    inputs = iter(["1", "1", "5", "10"])
    monkeypatch.setattr("builtins.input", lambda _p="": next(inputs))
    tx_module._interactive_corrections_stage7(tx, catalog)
    assert tx.items[0].tax_amount == Decimal("2.00")
    assert tx.items[0].final_price == Decimal("21.00")

    # Change tax status to Confirmed 0.00 (exempt): final = 20.00 + 0.00 - 2.00 + 1.00 = 19.00
    inputs = iter(["1", "1", "6", "2"])
    monkeypatch.setattr("builtins.input", lambda _p="": next(inputs))
    tx_module._interactive_corrections_stage7(tx, catalog)
    assert tx.items[0].tax_amount == ZERO
    assert tx.items[0].final_price == Decimal("19.00")

    tx.verified_total = Decimal("19.00")
    tx.balance_after = Decimal("81.00")
    assert verify_transaction_math(tx).ok is True

    # 2. inspect_and_recover_interruption forwards external_backup_root to resume_evidence_cleanup
    maybank = registry.get_account("A006")
    assert maybank is not None
    raw_dir = paths.account_raw_dir(maybank.relative_folder)
    raw1 = _make_img(raw_dir / "r1.png", "Receipt 1")
    raw2 = _make_img(raw_dir / "r2.png", "Bank Slip 2")
    res = _commit_payload(
        paths,
        registry,
        catalog,
        _purchase_payload(
            opening_balance="500.00",
            extra={
                "evidence_files": [
                    {"path": paths.to_relative_posix(raw1), "evidence_type": "Receipt"},
                    {"path": paths.to_relative_posix(raw2), "evidence_type": "BankScreenshot"},
                ]
            },
        ),
    )
    html_rel = res["html_proof"]
    html_sha = res["html_proof_sha256"]
    ext_root = tmp_path / "ext_drive"
    mirrored = ext_root / Path(html_rel)
    mirrored.parent.mkdir(parents=True, exist_ok=True)
    shutil.copy2(paths.resolve_relative(html_rel), mirrored)

    del_appr = record_owner_deletion_approval(
        paths,
        transaction_id=res["transaction_id"],
        account_id="A006",
        html_proof_relative_path=html_rel,
        html_proof_sha256=html_sha,
        raw_file_hashes={
            paths.to_relative_posix(raw1): sha256_file(raw1),
            paths.to_relative_posix(raw2): sha256_file(raw2),
        },
        owner_confirmation_text=f"DELETE {html_sha[:8].upper()}",
        interactive_confirmed=True,
    )
    with pytest.raises(InterruptedError):
        delete_approved_raw_evidence(
            paths,
            registry,
            transaction_id=res["transaction_id"],
            account_id="A006",
            approval_id=del_appr["approval_id"],
            simulate_interrupt_after_count=1,
            external_backup_root=ext_root,
        )
    # Without external_backup_root (and none in registry/env), recovery halts safely
    rec_no_backup = inspect_and_recover_interruption(paths, registry, auto_rollback_incomplete=True)
    assert rec_no_backup["halt_required"] is True

    # With external_backup_root forwarded, recovery resumes and deletes remaining approved raw file cleanly!
    rec_ok = inspect_and_recover_interruption(
        paths, registry, auto_rollback_incomplete=True, external_backup_root=ext_root
    )
    assert rec_ok["ok"] is True
    assert not raw1.exists() and not raw2.exists()
    assert paths.resolve_relative(html_rel).exists()
    assert verify_all_canonical_records(paths, registry)["ok"] is True


# ---------------------------------------------------------------------------
# Cycle 4 Regressions: 100-Year Bounded Archive Index & Targeted Lookup,
# Collision-Safe Settlement Hyperlinks, and Negative Allocation Weight Guard
# ---------------------------------------------------------------------------


def test_c4_01_bounded_reservation_archive_index_100yr_and_single_archive_lookup(sandbox, monkeypatch):
    paths, registry, _ = sandbox

    # Reserve and retire IDs across two distinct calendar years (2026 and 2027)
    id_26a = registry.reserve_transaction_number("A006", source_fingerprint="fp26a", local_date_str="2026-12-22")
    registry.mark_reservation_status(id_26a, "ROLLED_BACK_ID_RETIRED")
    id_26b = registry.reserve_transaction_number("A006", source_fingerprint="fp26b", local_date_str="2026-12-23")
    registry.mark_reservation_status(id_26b, "ROLLED_BACK_ID_RETIRED")
    id_27 = registry.reserve_transaction_number("A006", source_fingerprint="fp27", local_date_str="2027-01-10")
    registry.mark_reservation_status(id_27, "ROLLED_BACK_ID_RETIRED")

    arch_res = registry.archive_finalized_reservations(archive_all_finalized=True)
    assert arch_res["ok"] is True
    assert arch_res["archived_count"] == 3

    idx = registry.get_reservation_archive_index()
    assert "2026" in idx and "2027" in idx
    # Must store bounded O(1) retired_count — NEVER an unbounded retired_tx_ids list that overflows 32,767 chars!
    assert "retired_tx_ids" not in idx["2026"]
    assert idx["2026"]["retired_count"] == 2
    assert idx["2027"]["retired_count"] == 1

    # Extrapolate 100-year index size (101 yearly archives) and confirm well below Excel's 32,767-char cell limit
    sample_entry = idx["2026"]
    projected_100yr = {str(2026 + i): sample_entry for i in range(101)}
    assert len(json.dumps(projected_100yr, sort_keys=True)) < 25_000

    # Targeted lookup for id_26a must open ONLY the 2026 archive, NOT the 2027 archive!
    orig_load = openpyxl.load_workbook
    opened_paths: list[str] = []

    def _spy_load(filename, *args, **kwargs):
        opened_paths.append(Path(filename).name)
        return orig_load(filename, *args, **kwargs)

    monkeypatch.setattr(openpyxl, "load_workbook", _spy_load)
    found = registry.get_reservation(id_26a)
    assert found is not None
    assert found["status"] == "ROLLED_BACK_ID_RETIRED"
    assert "Number Reservations 2026.xlsx" in opened_paths
    assert "Number Reservations 2027.xlsx" not in opened_paths


def test_c4_02_settlement_hyperlink_resolves_disambiguated_long_cycle_sheet_name(sandbox):
    paths, registry, catalog = sandbox

    cycle_a = "21 Dec 2026 - 20 Jan 2027 Cycle Alpha"
    cycle_b = "21 Dec 2026 - 20 Jan 2027 Cycle Beta"
    assert cycle_a[:31] == cycle_b[:31]

    # 1. Create loan lent in Cycle Alpha
    loan_payload = {
        "account_id": "A006",
        "transaction_type": "loan_lent",
        "title": "Loan to Ali",
        "summary_description": "Loan to Ali",
        "local_date": "2026-12-22",
        "local_time": "10:00:00",
        "country": "Malaysia",
        "income_cycle": cycle_a,
        "opening_balance": "1000.00",
        "items": [
            {
                "description": "Loan lent to Ali",
                "category": "Loans",
                "subcategory": "Lent",
                "pre_tax_price": "100.00",
                "tax_amount": "0.00",
                "tax_mode": "not_applicable",
                "final_price": "100.00",
            }
        ],
        "obligations": [
            {
                "obligation_type": "loan_receivable",
                "counterparty": "Ali",
                "currency": "MYR",
                "original_amount": "100.00",
            }
        ],
    }
    r1 = _commit_payload(paths, registry, catalog, loan_payload)
    assert r1["transaction_id"] == "01"

    # 2. Start colliding Cycle Beta via Regular Allowance so its sheet title gets a ~hash suffix
    allow_payload = {
        "account_id": "A006",
        "transaction_type": "income_regular_allowance",
        "title": "Cycle Beta Allowance",
        "summary_description": "Cycle Beta Allowance",
        "local_date": "2026-12-25",
        "local_time": "09:00:00",
        "country": "Malaysia",
        "income_cycle": cycle_b,
        "start_new_income_cycle": True,
        "previous_income_cycle": cycle_a,
        "items": [
            {
                "description": "Regular Allowance",
                "category": "Income",
                "subcategory": "Regular Allowance",
                "pre_tax_price": "500.00",
                "tax_amount": "0.00",
                "tax_mode": "not_applicable",
                "final_price": "500.00",
            }
        ],
    }
    _commit_payload(paths, registry, catalog, allow_payload)

    # 3. Settle loan in Cycle Beta -> hyperlink on Cycle Alpha's obligation row MUST target Cycle Beta's actual ~hash sheet!
    repay_payload = {
        "account_id": "A006",
        "transaction_type": "loan_repayment_received",
        "title": "Ali Loan Repayment",
        "summary_description": "Ali Loan Repayment",
        "local_date": "2026-12-26",
        "local_time": "14:00:00",
        "country": "Malaysia",
        "income_cycle": cycle_b,
        "items": [
            {
                "description": "Loan repayment from Ali",
                "category": "Loans",
                "subcategory": "Repayment",
                "pre_tax_price": "100.00",
                "tax_amount": "0.00",
                "tax_mode": "not_applicable",
                "final_price": "100.00",
            }
        ],
        "settlement_targets": [
            {"original_tx_id": "01", "obligation_id": "OB-01-01", "amount": "100.00"}
        ],
    }
    _commit_payload(paths, registry, catalog, repay_payload)

    maybank = registry.get_account("A006")
    assert maybank is not None
    wb_path = paths.account_workbook(maybank.relative_folder, 2026)
    wb = openpyxl.load_workbook(wb_path, data_only=False)
    try:
        sheet_a = resolve_cycle_sheet_name(wb, cycle_a)
        sheet_b = resolve_cycle_sheet_name(wb, cycle_b)
        assert sheet_a is not None and sheet_b is not None and sheet_a != sheet_b
        assert "~" in sheet_b
        ws_a = wb[sheet_a]
        found_link = None
        for r in range(1, ws_a.max_row + 1):
            if str(ws_a.cell(r, 2).value or "").strip().startswith("↳"):
                found_link = ws_a.cell(r, 10).hyperlink.target if ws_a.cell(r, 10).hyperlink else None
        assert found_link is not None and sheet_b in found_link
    finally:
        wb.close()

    assert verify_all_canonical_records(paths, registry)["ok"] is True


def test_c4_03_allocate_proportional_rejects_negative_weights():
    from accounting_core.money import allocate_proportional

    with pytest.raises(ValueError, match="non-negative"):
        allocate_proportional(Decimal("100.00"), [Decimal("-10.00"), Decimal("20.00")])
    assert allocate_proportional(Decimal("10.00"), [Decimal("1"), Decimal("1"), Decimal("1")]) == [
        Decimal("3.34"),
        Decimal("3.33"),
        Decimal("3.33"),
    ]
    assert allocate_proportional(Decimal("0.00"), [Decimal("5.00"), Decimal("5.00")]) == [ZERO, ZERO]
