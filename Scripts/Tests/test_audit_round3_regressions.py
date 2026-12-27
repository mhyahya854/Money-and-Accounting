"""Focused Regression Test Suite for Functional Audit Round 3.

Covers:
  - R3-01: Corrupted historical canonical workbooks (prior year & active year), incomplete scans,
           and read-only graceful reporting vs financial mutation blocking.
  - R3-02: Unreadable/broken 0-tx account workbooks, corrupted registry JSON/counter/reservations,
           corrupted statement/raw metadata, LibreOffice formula Err:/non-numeric detection, Raw ok=False.
  - R3-03 & R3-04: Missing finalized evidence, corrupted HTML proofs (invalid UTF-8 + tampered
           embedded Base64), corrupted PDF input rejection, and duplicate detection refusing
           to silently pass when historical records are unreadable.
  - R3-05: Unresolved recovery enforcement across ALL mutation entry points (including interactive
           manual menu) while preserving read-only inspection & the N-1 recovery rule.
  - R3-06: Interrupted Master synchronization recovery & mutation unblocking.
  - R3-07: Interrupted evidence cleanup recovery via unified recovery engine & fail-closed
           handling of corrupted cleanup journals.
  - R3-08: Interrupted account-management operations (add, close, reactivate, rename) checkpoint
           persistence, mutation blocking, and byte-exact rollback including directory cleanup.
  - R3-09: Partial forfeiture/write-off round-trip persistence, pre-approval settlement target
           validation, and end-to-end manual interactive + automated CLI execution paths.

Every test runs exclusively inside isolated temporary pytest fixtures and NEVER modifies
live uninitialized accounting workbooks or Account Registry.xlsx.
"""

from __future__ import annotations

import io
import json
import re
import shutil
import sys
from datetime import date, time
from decimal import Decimal
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple
from unittest import mock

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
    STATEMENT_REGISTRY_FILENAME,
    BankStatementInspection,
    _load_statement_registry,
    finalize_bank_statement,
    verify_finalized_bank_statements,
)
from accounting_core.categories import CategoryCatalog  # noqa: E402
from accounting_core.evidence_cleanup import (  # noqa: E402
    delete_approved_raw_evidence,
    discover_retained_raw_evidence,
    discover_retained_raw_evidence_detailed,
    inspect_cleanup_journal_state,
)
from accounting_core.excel_engine import (  # noqa: E402
    create_blank_account_workbook,
    create_blank_master_workbook,
    parse_canonical_workbook,
)
from accounting_core.formula_eval import validate_workbook_formulas  # noqa: E402
from accounting_core.html_proof import (  # noqa: E402
    build_html_proof,
    sha256_file,
    verify_html_proof,
)
from accounting_core.json_records import merge_and_sync_json_from_excel  # noqa: E402
from accounting_core.models import EvidenceItem  # noqa: E402
from accounting_core.paths import ProjectPaths  # noqa: E402
from accounting_core.recovery import (  # noqa: E402
    UnresolvedRecoveryStateError,
    _find_all_committed_transactions,
    _has_any_deleted_raw_evidence,
    inspect_and_recover_interruption,
    inspect_unresolved_recovery_state,
    verify_transaction_integrity,
)
from accounting_core.registry import (  # noqa: E402
    AccountRegistry,
    CanonicalIntegrityError,
)
from test_fixtures import create_seeded_test_registry  # noqa: E402
from accounting_core.settlements import (  # noqa: E402
    find_all_obligations,
    find_all_obligations_detailed,
)
from accounting_core.sync_master import synchronize_master_workbook  # noqa: E402
from accounting_core.workflow_engine import (  # noqa: E402
    build_accounting_preview,
    check_chronological_order_for_account,
    collect_existing_evidence_hashes,
    collect_existing_evidence_hashes_detailed,
    commit_transaction,
)


def _make_img(path: Path, lines: List[str], *, width: int = 800) -> Path:
    im = Image.new("RGB", (width, max(240, 44 * len(lines) + 64)), color="white")
    draw = ImageDraw.Draw(im)
    y = 28
    for ln in lines:
        draw.text((28, y), ln, fill="black")
        y += 40
    path.parent.mkdir(parents=True, exist_ok=True)
    im.save(path)
    return path


@pytest.fixture
def sandbox(tmp_path: Path) -> Tuple[ProjectPaths, AccountRegistry, CategoryCatalog]:
    root = tmp_path / "Money_Round3_Sandbox"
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


def _purchase_payload(
    account_id: str = "A001",
    *,
    local_date: str = "2026-12-22",
    local_time: str = "10:15:00",
    merchant: str = "Round3 Market",
    amount: str = "25.00",
    currency: str = "SAR",
    opening_balance: Optional[str] = "500.00",
    evidence_paths: Optional[List[str]] = None,
    tx_id: Optional[str] = None,
) -> Dict[str, Any]:
    payload: Dict[str, Any] = {
        "account_id": account_id,
        "income_cycle": "Cycle 1",
        "local_date": local_date,
        "local_time": local_time,
        "country": "Saudi Arabia",
        "local_timezone": "Asia/Riyadh",
        "utc_offset": "+03:00",
        "transaction_type": "purchase",
        "title": f"{merchant} Purchase",
        "merchant": merchant,
        "currency": currency,
        "items": [
            {
                "description": f"{merchant} item",
                "category": "Basic Needs",
                "subcategory": "Groceries",
                "pre_tax_price": amount,
                "tax_mode": "exempt",
                "final_price": amount,
                "quantity": 1,
            }
        ],
        "receipt_subtotal": amount,
        "receipt_tax_total": "0.00",
        "receipt_final_total": amount,
        "bank_deduction": amount,
    }
    if opening_balance is not None:
        payload["opening_balance"] = opening_balance
    if evidence_paths:
        payload["evidence_files"] = [
            {"path": p, "evidence_type": "Receipt", "original_filename": Path(p).name}
            for p in evidence_paths
        ]
    if tx_id is not None:
        payload["transaction_id"] = tx_id
    return payload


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
) -> Tuple[int, str]:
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
        rc = tx_module.run_interactive_menu(root_dir=paths.root)
    finally:
        monkeypatch.setattr(sys, "stdout", orig_stdout)
    return rc, captured.getvalue()


def _cli_json(capsys, argv: List[str]) -> Tuple[int, Dict[str, Any]]:
    rc = tx_module.main(argv)
    out = capsys.readouterr().out.strip()
    return rc, json.loads(out)


# =============================================================================
# R3-01: Corrupted historical canonical workbook & incomplete transaction scan
# =============================================================================
def test_r3_01_corrupted_historical_workbook_stops_mutations_and_reports_cleanly(
    sandbox, capsys
):
    paths, reg, cat = sandbox
    acc_a1 = reg.get_account("A001")
    acc_a2 = reg.get_account("A002")
    assert acc_a1 is not None and acc_a2 is not None

    # Commit Tx 01 cleanly on A001 (D360 - Daily Purchases)
    r1 = _commit_approved(paths, reg, cat, _purchase_payload("A001"))
    assert r1["ok"] is True
    assert r1["transaction_id"] == "01"

    # Place a corrupted historical 2025 canonical workbook under A001 AND corrupt A002's 2026 workbook
    hist_2025_wb = paths.account_workbook(acc_a1.relative_folder, 2025)
    hist_2025_wb.parent.mkdir(parents=True, exist_ok=True)
    hist_2025_wb.write_bytes(b"NOT_A_VALID_XLSX_ZIP_ARCHIVE_2025")

    a2_2026_wb = paths.account_workbook(acc_a2.relative_folder, 2026)
    a2_2026_wb.write_bytes(b"CORRUPTED_2026_WORKBOOK")

    # 1. Registry canonical scan: strict helper MUST raise CanonicalIntegrityError
    with pytest.raises(CanonicalIntegrityError) as exc_scan:
        reg.scan_all_canonical_transactions()
    assert len(exc_scan.value.errors) == 2
    assert any("2025.xlsx" in e for e in exc_scan.value.errors)
    assert any("2026.xlsx" in e for e in exc_scan.value.errors)

    # Detailed helper returns both healthy Tx 01 AND exact errors
    discovered, scan_errs = reg.scan_all_canonical_transactions_detailed()
    assert len(discovered) == 1 and discovered[0]["tx_id"] == "01"
    assert len(scan_errs) == 2

    # 2. Number reservation & duplicate-ID conflict check refuse silent partial scans
    with pytest.raises(CanonicalIntegrityError):
        reg.reserve_transaction_number(account_id="A001")
    with pytest.raises(CanonicalIntegrityError):
        reg.find_canonical_duplicate_id_conflicts()

    # 3. Chronological order check on A001 fails loudly because A001's 2025 workbook is unreadable
    tx_probe, _, _, _, _ = tx_module.build_transaction_from_payload(
        paths,
        reg,
        _purchase_payload("A001", local_date="2026-12-23", opening_balance=None, tx_id="02"),
    )
    with pytest.raises(CanonicalIntegrityError):
        check_chronological_order_for_account(paths, acc_a1, tx_probe)

    # 4. Preview surfaces integrity errors instead of silently approving
    prev = build_accounting_preview(paths, reg, cat, tx_probe)
    assert prev["validation"]["ok"] is False
    assert any("2025.xlsx" in e or "2026.xlsx" in e for e in prev["validation"]["errors"])

    # 5. Settlements obligation scan refuses silent skip; detailed returns healthy + errors
    with pytest.raises(CanonicalIntegrityError):
        find_all_obligations(paths, reg)
    _, obl_errs = find_all_obligations_detailed(paths, reg)
    assert len(obl_errs) == 2

    # 6. Recovery internal scan & incomplete-scan transaction verification
    with pytest.raises(CanonicalIntegrityError):
        _find_all_committed_transactions(paths, reg)

    v_existing = verify_transaction_integrity(paths, reg, "01", check_master=True)
    assert v_existing["ok"] is False
    assert any("Incomplete canonical scan" in e for e in v_existing["errors"])

    v_missing = verify_transaction_integrity(paths, reg, "99", check_master=True)
    assert v_missing["ok"] is False
    assert any("Incomplete canonical scan" in e for e in v_missing["errors"])

    # 7. Interruption recovery MUST HALT if any canonical workbook is unreadable (cannot skip N-1)
    cp_fake = paths.temporary_dir / "checkpoint_02.json"
    cp_fake.write_text(
        json.dumps(
            {
                "operation_type": "transaction_commit",
                "transaction_id": "02",
                "account_id": "A001",
                "stage": "PRIMARY_COMMITTED",
                "snapshots": [],
                "created_paths": [],
            }
        ),
        encoding="utf-8",
    )
    rec = inspect_and_recover_interruption(paths, reg, auto_rollback_incomplete=True)
    assert rec["ok"] is False
    assert rec["halt_required"] is True
    assert any("scan" in (r.get("recommended_action") or "").lower() for r in rec["reports"])
    cp_fake.unlink()

    # 8. Read-only verification catches corrupted workbooks while still verifying healthy ones
    v_all = tx_module.verify_all_records(paths, reg)
    assert v_all["ok"] is False
    assert len(v_all["workbook_errors"]) >= 2
    assert any(r["tx_id"] == "01" for r in v_all["results"])

    # 9. Read-only CLI `status` reports integrity_errors without crashing; unrelated `accounts list` still works!
    rc_st, st_data = _cli_json(capsys, ["--root", str(paths.root), "--command", "status"])
    assert rc_st == 1
    assert st_data["ok"] is False
    assert len(st_data["integrity_errors"]) >= 2
    assert len(st_data["accounts"]) >= 1

    rc_acc, acc_data = _cli_json(
        capsys, ["--root", str(paths.root), "--command", "accounts", "--account-action", "list"]
    )
    assert rc_acc == 0
    assert acc_data["ok"] is True
    assert len(acc_data["accounts"]) >= 1


# =============================================================================
# R3-02: Unreadable 0-tx workbook, registry/metadata corruption, formula Err:, Raw ok=False
# =============================================================================
def test_r3_02_silent_corruption_paths_and_formula_errors_eliminated(sandbox):
    paths, reg, cat = sandbox
    acc = reg.get_account("A001")
    assert acc is not None

    # 1. Inject a formula error into a 0-transaction account workbook -> verify_all_records MUST catch it
    wb_path = paths.account_workbook(acc.relative_folder, 2026)
    wb = openpyxl.load_workbook(wb_path)
    ws = wb.active
    ws["A1"] = "=1/0"
    wb.save(wb_path)
    wb.close()

    v_all = tx_module.verify_all_records(paths, reg)
    assert v_all["ok"] is False
    assert any("Formula error" in e and acc.display_name in e for e in v_all["workbook_errors"])

    # Restore clean blank workbook for remaining assertions
    create_blank_account_workbook(wb_path, 2026, acc.display_name, acc.currency)

    # 2. Formula validator must catch LibreOffice `Err:*` strings & non-numeric cached output
    #    where expected value is numeric Decimal (previously `except InvalidOperation: pass`)
    fake_calc = paths.temporary_dir / "fake_calc_err.xlsx"
    wb_src = paths.temporary_dir / "fake_src_err.xlsx"
    wb_s = openpyxl.Workbook()
    ws_s = wb_s.active
    ws_s["B1"] = 4
    ws_s["B2"] = 6
    ws_s["A1"] = "=SUM(B1:B2)"
    wb_s.save(wb_src)
    wb_s.close()

    def _fake_lo_run(cmd, **kwargs):
        outdir = Path(cmd[cmd.index("--outdir") + 1])
        shutil.copy2(fake_calc, outdir / wb_src.name)
        return mock.Mock(returncode=0, stdout="", stderr="")

    wb_err = openpyxl.Workbook()
    ws_err = wb_err.active
    ws_err["A1"] = "Err:508"
    wb_err.save(fake_calc)
    wb_err.close()

    with mock.patch("accounting_core.formula_eval.find_libreoffice", return_value="soffice"), mock.patch(
        "accounting_core.formula_eval.subprocess.run", side_effect=_fake_lo_run
    ):
        f_res = validate_workbook_formulas(wb_src)
        assert f_res.ok is False
        assert any("Err:508" in e for e in f_res.errors)

    # Non-numeric cached string on numeric expectation (no Err: prefix) must also fail
    wb_str = openpyxl.Workbook()
    ws_str = wb_str.active
    ws_str["A1"] = "NOT_A_NUMBER"
    wb_str.save(fake_calc)
    wb_str.close()
    with mock.patch("accounting_core.formula_eval.find_libreoffice", return_value="soffice"), mock.patch(
        "accounting_core.formula_eval.subprocess.run", side_effect=_fake_lo_run
    ):
        f_res2 = validate_workbook_formulas(wb_src)
        assert f_res2.ok is False
        assert any("non-numeric" in e.lower() for e in f_res2.errors)
    fake_calc.unlink(missing_ok=True)
    wb_src.unlink(missing_ok=True)

    # 3. Corrupted `.statement_registry.json` raises CanonicalIntegrityError & fails verify_finalized_bank_statements
    acc_dir = paths.account_folder(acc.relative_folder)
    stmt_reg_path = acc_dir / STATEMENT_REGISTRY_FILENAME
    stmt_reg_path.write_text("{broken json", encoding="utf-8")
    with pytest.raises(CanonicalIntegrityError):
        _load_statement_registry(acc_dir)
    stmt_chk = verify_finalized_bank_statements(paths, reg)
    assert stmt_chk["ok"] is False
    assert any(STATEMENT_REGISTRY_FILENAME in e for e in stmt_chk["errors"])
    stmt_reg_path.unlink()

    # 4. Corrupted `.raw_metadata.json` raises CanonicalIntegrityError
    raw_dir = paths.account_raw_dir(acc.relative_folder)
    raw_meta_path = raw_dir / raw_module.METADATA_FILENAME
    raw_meta_path.write_text("{corrupt raw metadata", encoding="utf-8")
    with pytest.raises(CanonicalIntegrityError):
        raw_module._load_raw_metadata(raw_dir)
    raw_meta_path.unlink()

    # 5. Raw.py returns ok=False when errors occur
    img_raw = _make_img(raw_dir / "incoming_receipt.png", ["Receipt 2026-12-22 10:00", "Total 15.00 SAR"])
    with mock.patch.object(
        AccountRegistry,
        "reserve_transaction_number",
        side_effect=ValueError("Simulated reservation failure"),
    ):
        raw_res = raw_module.process_raw_folders(
            root_dir=paths.root,
            account_filter="A001",
            mock_ppocr=lambda p: raw_module.OCRRawResult(
                source_path=p,
                engine="mock",
                success=True,
                raw_text="Store ABC\nDate: 2026-12-22 10:15:00\nTotal: 15.00 SAR\nReceipt",
            ),
        )
    assert raw_res["ok"] is False
    assert len(raw_res["errors"]) >= 1
    img_raw.unlink(missing_ok=True)

    # 6. Corrupted Account Registry JSON / counter / reservation cells raise CanonicalIntegrityError
    reg_backup = paths.account_registry.read_bytes()
    try:
        # 6a. Corrupt Master Sync SHA256 (JSON)
        rwb = openpyxl.load_workbook(paths.account_registry)
        ws_state = rwb["System State"]
        for r_idx in range(2, ws_state.max_row + 1):
            if ws_state.cell(r_idx, 1).value == "Master Sync SHA256 (JSON)":
                ws_state.cell(r_idx, 2, "{broken_json")
        rwb.save(paths.account_registry)
        rwb.close()
        with pytest.raises(CanonicalIntegrityError):
            reg.get_master_sync_hashes()

        # 6b. Corrupt Last Assigned Canonical Transaction Number
        paths.account_registry.write_bytes(reg_backup)
        rwb = openpyxl.load_workbook(paths.account_registry)
        ws_state = rwb["System State"]
        for r_idx in range(2, ws_state.max_row + 1):
            if ws_state.cell(r_idx, 1).value == "Last Assigned Canonical Transaction Number":
                ws_state.cell(r_idx, 2, "NOT_AN_INT")
        rwb.save(paths.account_registry)
        rwb.close()
        with pytest.raises(CanonicalIntegrityError):
            reg.reserve_transaction_number(account_id="A001")

        # 6c. Corrupt Original Filenames JSON in Number Reservations
        paths.account_registry.write_bytes(reg_backup)
        rwb = openpyxl.load_workbook(paths.account_registry)
        ws_res = rwb["Number Reservations"]
        ws_res.append(["01", "A001", "RESERVED", "fp", "2026-12-22", "10:00:00", "{bad_list", "2026-12-22", ""])
        rwb.save(paths.account_registry)
        rwb.close()
        with pytest.raises(CanonicalIntegrityError):
            reg.list_reservations()
    finally:
        paths.account_registry.write_bytes(reg_backup)


# =============================================================================
# R3-03 & R3-04: Missing finalized evidence, corrupted HTML proof, corrupted PDF,
#                and duplicate detection with unreadable historical records
# =============================================================================
def test_r3_03_04_missing_and_corrupted_evidence_and_duplicate_guard(sandbox):
    paths, reg, cat = sandbox
    acc = reg.get_account("A001")
    assert acc is not None
    raw_dir = paths.account_raw_dir(acc.relative_folder)

    # 1. Corrupted PDF passed to build_html_proof MUST raise ValueError (not silent 0-page preview)
    bad_pdf = raw_dir / "corrupted.pdf"
    bad_pdf.write_bytes(b"%PDF-1.4\nGARBAGE_TRUNCATED_CONTENT")
    ev_pdf = EvidenceItem(
        original_filename="corrupted.pdf",
        standardized_filename="01_2026-12-22_101500_01_Invoice.pdf",
        sequence=1,
        evidence_type="Invoice",
        display_label="Invoice",
        sha256=sha256_file(bad_pdf),
    )
    dummy_tx, _, _, _, _ = tx_module.build_transaction_from_payload(
        paths, reg, _purchase_payload("A001", tx_id="01")
    )
    with pytest.raises(ValueError, match="PDF"):
        build_html_proof(
            dummy_tx,
            [(ev_pdf, bad_pdf)],
            paths.temporary_dir / "should_not_exist_proof.html",
            paths.root,
        )
    bad_pdf.unlink()

    # 2. Commit Tx 01 with Receipt A cleanly (keeping raw copy retained)
    receipt_a = _make_img(raw_dir / "receipt_a.png", ["Round3 Market", "2026-12-22 10:15", "25.00 SAR"])
    r1 = _commit_approved(
        paths,
        reg,
        cat,
        _purchase_payload("A001", evidence_paths=[str(receipt_a)]),
    )
    assert r1["ok"] is True
    proof_path = paths.resolve_relative(r1["html_proof"])
    assert proof_path.exists()
    orig_proof_bytes = proof_path.read_bytes()

    # 3. Missing finalized HTML proof (deleted after commit)
    proof_path.unlink()

    with pytest.raises(CanonicalIntegrityError) as exc_miss:
        collect_existing_evidence_hashes(paths, reg)
    assert any("Missing finalized HTML proof" in e for e in exc_miss.value.errors)

    with pytest.raises(CanonicalIntegrityError):
        discover_retained_raw_evidence(paths, reg)
    _, ret_errs = discover_retained_raw_evidence_detailed(paths, reg)
    assert any("Missing finalized HTML proof" in e for e in ret_errs)

    v_miss = verify_transaction_integrity(paths, reg, "01", check_master=True)
    assert v_miss["ok"] is False

    # JSON reconstruction from Excel when JSON is absent MUST record explicit html_proof_error
    wb_path = paths.account_workbook(acc.relative_folder, 2026)
    ev_dir = paths.account_evidence_dir(acc.relative_folder, 2026)
    json_files = list(ev_dir.glob("01_*.json"))
    assert json_files
    saved_json_bytes = json_files[0].read_bytes()
    json_files[0].unlink()
    parsed_txs, _ = parse_canonical_workbook(wb_path, acc, project_root=paths.root)
    _, sync_report = merge_and_sync_json_from_excel(
        paths, ev_dir, parsed_txs[0], write_updated_json=False
    )
    assert sync_report.get("html_proof_error")
    assert any("missing" in d.lower() for d in sync_report["discrepancies"])
    json_files[0].write_bytes(saved_json_bytes)

    # Duplicate detection MUST NOT silently pass for a new tx with Receipt A OR a new Receipt B!
    receipt_b = _make_img(raw_dir / "receipt_b.png", ["Other Store", "2026-12-23 11:00", "40.00 SAR"])
    for cand_file in (receipt_a, receipt_b):
        tx_new, evs_new, _, _, _ = tx_module.build_transaction_from_payload(
            paths,
            reg,
            _purchase_payload(
                "A001",
                local_date="2026-12-23",
                opening_balance=None,
                evidence_paths=[str(cand_file)],
                tx_id="02",
            ),
        )
        prev_dup = build_accounting_preview(paths, reg, cat, tx_new, source_evidence_files=evs_new)
        assert prev_dup["validation"]["ok"] is False
        assert any("Missing finalized HTML proof" in e for e in prev_dup["validation"]["errors"])

    # Raw.py duplicate scan also refuses to silently ignore missing finalized proof
    with pytest.raises(CanonicalIntegrityError):
        raw_module.process_raw_folders(root_dir=paths.root, account_filter="A001", dry_run=True)

    # 4. Corrupted HTML proof (invalid UTF-8 binary garbage)
    proof_path.write_bytes(b"\xff\xfe\x00\x80INVALID_UTF8_PROOF")
    chk_bin = verify_html_proof(proof_path)
    assert chk_bin["ok"] is False
    assert any("UTF-8" in e or "Failed to read" in e for e in chk_bin["errors"])

    with pytest.raises(CanonicalIntegrityError):
        collect_existing_evidence_hashes(paths, reg)
    with pytest.raises(CanonicalIntegrityError):
        discover_retained_raw_evidence(paths, reg)

    # 5. Tampered HTML proof (valid UTF-8 HTML, corrupted embedded Base64 / SHA-256 mismatch)
    tampered_html = orig_proof_bytes.decode("utf-8").replace("iVBOR", "AAAA")
    assert tampered_html != orig_proof_bytes.decode("utf-8")
    proof_path.write_text(tampered_html, encoding="utf-8")

    _, hash_errs = collect_existing_evidence_hashes_detailed(paths, reg)
    assert len(hash_errs) >= 1
    with pytest.raises(CanonicalIntegrityError):
        collect_existing_evidence_hashes(paths, reg)

    # Restore valid proof & verify duplicate detection catches Receipt A cleanly
    proof_path.write_bytes(orig_proof_bytes)
    hashes_ok = collect_existing_evidence_hashes(paths, reg)
    assert sha256_file(receipt_a) in hashes_ok
    receipt_b.unlink(missing_ok=True)


# =============================================================================
# R3-05: Unresolved recovery blocks ALL mutation entry points & preserves N-1 rule
# =============================================================================
def test_r3_05_unresolved_recovery_blocks_all_mutations_and_preserves_n_minus_1(
    sandbox, monkeypatch, capsys
):
    paths, reg, cat = sandbox
    acc = reg.get_account("A001")
    assert acc is not None
    raw_dir = paths.account_raw_dir(acc.relative_folder)

    # 1. Commit Tx 01 cleanly with a retained raw receipt
    receipt_1 = _make_img(raw_dir / "r1.png", ["Shop 1", "2026-12-22 09:00", "20.00 SAR"])
    r1 = _commit_approved(
        paths,
        reg,
        cat,
        _purchase_payload("A001", amount="20.00", evidence_paths=[str(receipt_1)]),
    )
    assert r1["ok"] is True
    assert r1["transaction_id"] == "01"

    # Pre-create a deletion approval for Tx 01 BEFORE Tx 02 interrupts (to test cleanup guard too)
    del_appr = record_owner_deletion_approval(
        paths,
        transaction_id="01",
        account_id="A001",
        html_proof_relative_path=r1["html_proof"],
        html_proof_sha256=r1["html_proof_sha256"],
        raw_file_hashes={paths.to_relative_posix(receipt_1): sha256_file(receipt_1)},
        owner_confirmation_text=f"DELETE {r1['html_proof_sha256'][:8].upper()}",
        interactive_confirmed=True,
    )

    # 2. Interrupt Tx 02 at PRIMARY_COMMITTED -> leaves unresolved checkpoint_02.json!
    with pytest.raises(InterruptedError):
        _commit_approved(
            paths,
            reg,
            cat,
            _purchase_payload(
                "A001",
                local_date="2026-12-23",
                amount="30.00",
                opening_balance=None,
            ),
            simulate_interrupt="PRIMARY_COMMITTED",
        )

    state = inspect_unresolved_recovery_state(paths)
    assert state["has_unresolved"] is True
    assert len(state["pending_checkpoints"]) == 1

    # 3. Verify EVERY financial mutation entry point is BLOCKED while Tx 02 is unresolved!
    tx3_payload = _purchase_payload(
        "A001", local_date="2026-12-24", amount="15.00", opening_balance=None, tx_id="03"
    )
    tx3, _, _, _, _ = tx_module.build_transaction_from_payload(paths, reg, tx3_payload)

    # 3a. build_accounting_preview reports unresolved recovery error
    prev3 = build_accounting_preview(paths, reg, cat, tx3)
    assert prev3["validation"]["ok"] is False
    assert any("UNRESOLVED RECOVERY STATE" in e for e in prev3["validation"]["errors"])

    # 3b. prepare_commit_proposal_from_payload raises UnresolvedRecoveryStateError
    with pytest.raises(UnresolvedRecoveryStateError):
        tx_module.prepare_commit_proposal_from_payload(
            paths, reg, cat, _purchase_payload("A001", local_date="2026-12-24", opening_balance=None)
        )

    # 3c. commit_transaction raises UnresolvedRecoveryStateError
    with pytest.raises(UnresolvedRecoveryStateError):
        commit_transaction(
            paths=paths,
            registry=reg,
            catalog=cat,
            tx=tx3,
            commit_approval_id="fake_approval_id",
        )

    # 3d. reserve_transaction_number raises UnresolvedRecoveryStateError
    with pytest.raises(UnresolvedRecoveryStateError):
        reg.reserve_transaction_number(account_id="A001")

    # 3e. Raw.py (non-dry-run) raises UnresolvedRecoveryStateError
    with pytest.raises(UnresolvedRecoveryStateError):
        raw_module.process_raw_folders(root_dir=paths.root, dry_run=False)

    # 3f. synchronize_master_workbook raises UnresolvedRecoveryStateError
    with pytest.raises(UnresolvedRecoveryStateError):
        synchronize_master_workbook(paths, reg, 2026)

    # 3g. Account management operations ALL raise UnresolvedRecoveryStateError
    with pytest.raises(UnresolvedRecoveryStateError):
        reg.add_account("TestBank", "Checking", "SAR", approved=True)
    with pytest.raises(UnresolvedRecoveryStateError):
        reg.close_account("A002", approved=True)
    with pytest.raises(UnresolvedRecoveryStateError):
        reg.rename_account("A002", "Renamed", approved=True)

    # 3h. Bank statement finalization raises UnresolvedRecoveryStateError
    stmt_file = raw_dir / "stmt_2026.pdf"
    stmt_file.write_bytes(b"%PDF-1.4\nfake statement bytes")
    insp = BankStatementInspection(
        account_id="A001",
        institution="D360",
        account_display="D360 - Daily Purchases",
        source_path=stmt_file,
        sha256=sha256_file(stmt_file),
        file_valid=True,
        total_pages=1,
        period_start=date(2026, 12, 1),
        period_end=date(2026, 12, 31),
        covered_years=[2026],
        spans_multiple_years=False,
    )
    with pytest.raises(UnresolvedRecoveryStateError):
        finalize_bank_statement(paths, reg, insp, primary_year=2026, approved=True)
    stmt_file.unlink()

    # 3i. Unrelated delayed evidence cleanup for Tx 01 raises UnresolvedRecoveryStateError
    with pytest.raises(UnresolvedRecoveryStateError):
        delete_approved_raw_evidence(
            paths,
            reg,
            transaction_id="01",
            account_id="A001",
            approval_id=del_appr["approval_id"],
        )

    # 3j. Interactive manual menu options [1] (Process Raw) and [3] (Record Manually) refuse immediately!
    rc_menu, out_menu = _run_interactive_script(monkeypatch, paths, ["1", "3", "0"])
    assert rc_menu == 0
    assert out_menu.count("UNRESOLVED RECOVERY STATE") >= 2

    # 4. Read-only `status` still works while recovery is unresolved!
    rc_st, st_data = _cli_json(capsys, ["--root", str(paths.root), "--command", "status"])
    assert rc_st == 0
    assert len(st_data["pending_checkpoints"]) == 1

    # 5. Run recovery -> preserves N-1 verification rule (verifies Tx 01 first!), rolls back Tx 02, retires ID 02
    rec = inspect_and_recover_interruption(paths, reg, auto_rollback_incomplete=True)
    assert rec["ok"] is True
    assert rec["halt_required"] is False
    assert rec["reports"][0]["verified_prior_anchor"] == "01"
    assert rec["reports"][0]["action_result"]["ok"] is True
    assert reg.get_reservation("02")["status"] == "ROLLED_BACK_ID_RETIRED"
    assert inspect_unresolved_recovery_state(paths)["has_unresolved"] is False

    # 6. Now Tx 03 commits cleanly!
    r3 = _commit_approved(
        paths,
        reg,
        cat,
        _purchase_payload("A001", local_date="2026-12-24", amount="15.00", opening_balance=None),
    )
    assert r3["ok"] is True
    assert r3["transaction_id"] == "03"
    assert tx_module.verify_all_records(paths, reg)["ok"] is True


# =============================================================================
# R3-06: Interrupted Master synchronization blocks mutations & recovers cleanly
# =============================================================================
def test_r3_06_interrupted_master_sync_recovery_and_unblocking(sandbox):
    paths, reg, cat = sandbox
    r1 = _commit_approved(paths, reg, cat, _purchase_payload("A001"))
    assert r1["ok"] is True

    master_before = paths.master_workbook(2026).read_bytes()
    reg_before = paths.account_registry.read_bytes()

    def _interrupt_after_publish(stage: str) -> None:
        if stage == "AFTER_MASTER_PUBLISH":
            raise InterruptedError("Simulated power loss right after Master workbook publish")

    with pytest.raises(InterruptedError):
        synchronize_master_workbook(paths, reg, 2026, on_sync_step=_interrupt_after_publish)

    state = inspect_unresolved_recovery_state(paths)
    assert state["has_unresolved"] is True
    assert any(cp.get("operation_type") == "sync_master" for cp in state["pending_checkpoints"])

    # New mutations must be blocked while Master sync is unresolved
    with pytest.raises(UnresolvedRecoveryStateError):
        reg.reserve_transaction_number(account_id="A001")

    # Unified recovery detects & rolls back Master sync cleanly
    rec = inspect_and_recover_interruption(paths, reg, auto_rollback_incomplete=True)
    assert rec["ok"] is True
    assert rec["reports"][0]["operation_type"] == "sync_master"
    assert rec["reports"][0]["action_result"]["ok"] is True
    assert paths.master_workbook(2026).read_bytes() == master_before
    assert paths.account_registry.read_bytes() == reg_before
    assert inspect_unresolved_recovery_state(paths)["has_unresolved"] is False

    # Next transaction commits cleanly after recovery
    r2 = _commit_approved(
        paths,
        reg,
        cat,
        _purchase_payload("A001", local_date="2026-12-23", opening_balance=None),
    )
    assert r2["ok"] is True


# =============================================================================
# R3-07: Interrupted evidence cleanup & corrupted cleanup journal fail-closed
# =============================================================================
def test_r3_07_interrupted_evidence_cleanup_and_corrupted_journal_fail_closed(sandbox):
    paths, reg, cat = sandbox
    acc = reg.get_account("A001")
    assert acc is not None
    raw_dir = paths.account_raw_dir(acc.relative_folder)

    raw1 = _make_img(raw_dir / "ev1.png", ["Receipt 1", "2026-12-22", "25.00 SAR"])
    raw2 = _make_img(raw_dir / "ev2.png", ["Receipt 2", "2026-12-22", "25.00 SAR"])
    r1 = _commit_approved(
        paths,
        reg,
        cat,
        _purchase_payload("A001", evidence_paths=[str(raw1), str(raw2)]),
    )
    assert r1["ok"] is True
    proof_path = paths.resolve_relative(r1["html_proof"])
    assert raw1.exists() and raw2.exists() and proof_path.exists()
    ext_backup = paths.root.parent / f"{paths.root.name}_ext_backup"
    ext_html = ext_backup / r1["html_proof"]
    ext_html.parent.mkdir(parents=True, exist_ok=True)
    shutil.copy2(proof_path, ext_html)
    reg.set_state("External Backup Root", str(ext_backup))

    del_appr = record_owner_deletion_approval(
        paths,
        transaction_id="01",
        account_id="A001",
        html_proof_relative_path=r1["html_proof"],
        html_proof_sha256=r1["html_proof_sha256"],
        raw_file_hashes={
            paths.to_relative_posix(raw1): sha256_file(raw1),
            paths.to_relative_posix(raw2): sha256_file(raw2),
        },
        owner_confirmation_text=f"DELETE {r1['html_proof_sha256'][:8].upper()}",
        interactive_confirmed=True,
    )

    # Interrupt cleanup after deleting the first raw file
    with pytest.raises(InterruptedError):
        delete_approved_raw_evidence(
            paths,
            reg,
            transaction_id="01",
            account_id="A001",
            approval_id=del_appr["approval_id"],
            simulate_interrupt_after_count=1,
        )

    assert not raw1.exists()
    assert raw2.exists()
    assert proof_path.exists()

    # Unresolved cleanup journal blocks new financial mutations!
    state = inspect_unresolved_recovery_state(paths)
    assert state["has_unresolved"] is True
    assert len(state["pending_cleanup_journals"]) == 1
    with pytest.raises(UnresolvedRecoveryStateError):
        reg.reserve_transaction_number(account_id="A001")

    # Unified recovery engine resumes cleanup idempotently without recommitting
    rec = inspect_and_recover_interruption(paths, reg, auto_rollback_incomplete=True)
    assert rec["ok"] is True
    assert rec["halt_required"] is False
    assert rec["reports"][0]["operation_type"] == "evidence_cleanup"
    assert rec["reports"][0]["action_result"]["ok"] is True
    assert not raw2.exists()
    assert proof_path.exists()
    assert inspect_unresolved_recovery_state(paths)["has_unresolved"] is False
    assert verify_transaction_integrity(paths, reg, "01", check_master=True)["ok"] is True

    # Corrupted cleanup journal MUST fail closed!
    bad_journal = paths.temporary_dir / "cleanup_journal_01_corrupt.json"
    bad_journal.write_text("{CORRUPTED_CLEANUP_JOURNAL", encoding="utf-8")

    # _has_any_deleted_raw_evidence returns True (fail-closed -> protects finalized HTML!)
    assert _has_any_deleted_raw_evidence(paths, {"transaction_id": "01", "stage": "DELETING_RAW"}) is True

    # inspect_cleanup_journal_state returns structured CORRUPTED (no crash)
    j_state = inspect_cleanup_journal_state(paths, reg, bad_journal)
    assert j_state["stage"] == "CORRUPTED"
    assert j_state["can_resume_safely"] is False

    # Unified recovery HALTs and mutations remain blocked
    with pytest.raises(UnresolvedRecoveryStateError):
        reg.reserve_transaction_number(account_id="A001")
    rec_bad = inspect_and_recover_interruption(paths, reg, auto_rollback_incomplete=True)
    assert rec_bad["ok"] is False
    assert rec_bad["halt_required"] is True
    bad_journal.unlink()


# =============================================================================
# R3-08: Interrupted account-management operations (add, close, reactivate, rename)
# =============================================================================
def test_r3_08_interrupted_account_management_checkpoint_and_rollback(sandbox):
    paths, reg, cat = sandbox
    reg_orig = paths.account_registry.read_bytes()

    # 1. Interrupted add_account AFTER_PROVISION_BEFORE_REGISTRY -> rollback deletes created workbook & dirs!
    with pytest.raises(InterruptedError):
        reg.add_account(
            institution="Garanti",
            account_name="Checking",
            currency="SAR",
            approved=True,
            simulate_interrupt_stage="AFTER_PROVISION_BEFORE_REGISTRY",
        )

    new_acc_dir = paths.accounts_dir / "Garanti" / "Checking"
    assert new_acc_dir.exists()
    assert inspect_unresolved_recovery_state(paths)["has_unresolved"] is True
    with pytest.raises(UnresolvedRecoveryStateError):
        reg.reserve_transaction_number(account_id="A001")

    rec1 = inspect_and_recover_interruption(paths, reg, auto_rollback_incomplete=True)
    assert rec1["ok"] is True
    assert rec1["reports"][0]["operation_type"] == "account_management"
    assert rec1["reports"][0]["action_result"]["ok"] is True
    assert not new_acc_dir.exists()
    assert not (paths.accounts_dir / "Garanti").exists()
    assert paths.account_registry.read_bytes() == reg_orig
    assert inspect_unresolved_recovery_state(paths)["has_unresolved"] is False

    # 2. Interrupted add_account AFTER_REGISTRY_SAVE -> rollback restores Registry AND removes provisioned files/dirs!
    with pytest.raises(InterruptedError):
        reg.add_account(
            institution="Garanti",
            account_name="Savings",
            currency="USD",
            approved=True,
            simulate_interrupt_stage="AFTER_REGISTRY_SAVE",
        )
    assert reg.get_account("A012") is not None
    assert inspect_unresolved_recovery_state(paths)["has_unresolved"] is True
    rec2 = inspect_and_recover_interruption(paths, reg, auto_rollback_incomplete=True)
    assert rec2["ok"] is True
    assert reg.get_account("A012") is None
    assert not (paths.accounts_dir / "Garanti").exists()
    assert paths.account_registry.read_bytes() == reg_orig

    # 3. Interrupted close_account -> rollback restores Active status byte-for-byte
    with pytest.raises(InterruptedError):
        reg.close_account(
            "A002",
            closing_date="2026-12-22",
            approved=True,
            simulate_interrupt_stage="AFTER_REGISTRY_SAVE",
        )
    assert reg.get_account("A002").status == "Closed"
    with pytest.raises(UnresolvedRecoveryStateError):
        reg.rename_account("A002", "Blocked", approved=True)
    rec3 = inspect_and_recover_interruption(paths, reg, auto_rollback_incomplete=True)
    assert rec3["ok"] is True
    assert reg.get_account("A002").status == "Active"
    assert paths.account_registry.read_bytes() == reg_orig

    # 4. Close legitimately, then interrupt reactivate_account -> rollback restores Closed status
    reg.close_account("A002", closing_date="2026-12-22", approved=True)
    reg_closed_bytes = paths.account_registry.read_bytes()
    with pytest.raises(InterruptedError):
        reg.reactivate_account(
            "A002",
            reason="Need again",
            approved=True,
            simulate_interrupt_stage="AFTER_REGISTRY_SAVE",
        )
    assert reg.get_account("A002").status == "Active"
    rec4 = inspect_and_recover_interruption(paths, reg, auto_rollback_incomplete=True)
    assert rec4["ok"] is True
    assert reg.get_account("A002").status == "Closed"
    assert paths.account_registry.read_bytes() == reg_closed_bytes

    # Reactivate legitimately, then interrupt rename_account -> rollback restores original name
    reg.reactivate_account("A002", reason="Reopen", approved=True)
    reg_reopened_bytes = paths.account_registry.read_bytes()
    with pytest.raises(InterruptedError):
        reg.rename_account(
            "A002",
            "ShouldRollbackName",
            approved=True,
            simulate_interrupt_stage="AFTER_REGISTRY_SAVE",
        )
    assert reg.get_account("A002").account_name == "ShouldRollbackName"
    rec5 = inspect_and_recover_interruption(paths, reg, auto_rollback_incomplete=True)
    assert rec5["ok"] is True
    assert reg.get_account("A002").account_name != "ShouldRollbackName"
    assert paths.account_registry.read_bytes() == reg_reopened_bytes
    assert inspect_unresolved_recovery_state(paths)["has_unresolved"] is False


# =============================================================================
# R3-09: Partial forfeiture round-trip, pre-approval settlement validation,
#        and real manual interactive + automated CLI execution paths
# =============================================================================
def test_r3_09_partial_forfeiture_roundtrip_settlement_preview_and_manual_cli_paths(
    sandbox, monkeypatch, capsys
):
    paths, reg, cat = sandbox
    acc = reg.get_account("A001")
    assert acc is not None

    # 1. Commit a refundable deposit of 100.00 SAR (Tx 01)
    dep_payload = {
        "account_id": "A001",
        "income_cycle": "Cycle 1",
        "local_date": "2026-12-22",
        "local_time": "09:00:00",
        "country": "Saudi Arabia",
        "local_timezone": "Asia/Riyadh",
        "utc_offset": "+03:00",
        "transaction_type": "deposit_paid",
        "title": "Dormitory Key Deposit",
        "merchant": "Dormitory Office",
        "currency": "SAR",
        "opening_balance": "500.00",
        "items": [
            {
                "description": "Key deposit",
                "category": "Refundable Deposits",
                "subcategory": "Deposit Paid",
                "pre_tax_price": "100.00",
                "tax_mode": "not_applicable",
                "final_price": "100.00",
                "quantity": 1,
            }
        ],
        "bank_deduction": "100.00",
        "obligations": [
            {
                "obligation_id": "OB-01-01",
                "obligation_type": "deposit_refundable",
                "counterparty": "Dormitory Office",
                "original_amount": "100.00",
                "currency": "SAR",
            }
        ],
    }
    r1 = _commit_approved(paths, reg, cat, dep_payload)
    assert r1["ok"] is True
    assert r1["transaction_id"] == "01"

    # 2. Pre-approval preview MUST reject invalid settlement targets (missing target & over-settlement)
    over_payload = {
        "account_id": "A001",
        "income_cycle": "Cycle 1",
        "local_date": "2026-12-23",
        "local_time": "10:00:00",
        "country": "Saudi Arabia",
        "local_timezone": "Asia/Riyadh",
        "utc_offset": "+03:00",
        "transaction_type": "deposit_returned",
        "title": "Over Deposit Refund",
        "merchant": "Dormitory Office",
        "currency": "SAR",
        "items": [
            {
                "description": "Over refund",
                "category": "Refundable Deposits",
                "subcategory": "Deposit Returned",
                "pre_tax_price": "150.00",
                "tax_mode": "not_applicable",
                "final_price": "150.00",
                "quantity": 1,
            }
        ],
        "bank_deduction": "150.00",
        "settlement_targets": [
            {"original_tx_id": "01", "obligation_id": "OB-01-01", "amount": "150.00"},
            {"original_tx_id": "99", "obligation_id": "OB-99-01", "amount": "10.00"},
        ],
    }
    tx_over, _, _, settles_over, _ = tx_module.build_transaction_from_payload(paths, reg, over_payload)
    prev_over = build_accounting_preview(
        paths, reg, cat, tx_over, settlement_targets=settles_over
    )
    assert prev_over["validation"]["ok"] is False
    assert any("exceeds remaining balance" in e for e in prev_over["validation"]["errors"])
    assert any("Transaction '99'" in e for e in prev_over["validation"]["errors"])

    # 3. Partial refund (20.00) + partial forfeiture (30.00) on 100.00 deposit -> leaves 50.00 PARTIALLY RESOLVED
    forfeit_payload = {
        "account_id": "A001",
        "income_cycle": "Cycle 1",
        "local_date": "2026-12-23",
        "local_time": "11:00:00",
        "country": "Saudi Arabia",
        "local_timezone": "Asia/Riyadh",
        "utc_offset": "+03:00",
        "transaction_type": "deposit_returned",
        "title": "Partial Deposit Return & Deduction",
        "merchant": "Dormitory Office",
        "currency": "SAR",
        "items": [
            {
                "description": "Partial deposit return",
                "category": "Refundable Deposits",
                "subcategory": "Deposit Returned",
                "pre_tax_price": "20.00",
                "tax_mode": "not_applicable",
                "final_price": "20.00",
                "quantity": 1,
            }
        ],
        "bank_deduction": "20.00",
        "settlement_targets": [
            {"original_tx_id": "01", "obligation_id": "OB-01-01", "amount": "20.00", "is_forfeiture": False},
            {"original_tx_id": "01", "obligation_id": "OB-01-01", "amount": "30.00", "is_forfeiture": True},
        ],
    }
    r2 = _commit_approved(paths, reg, cat, forfeit_payload)
    assert r2["ok"] is True

    # Reload canonical workbook from Excel -> MUST preserve BOTH settled (20) AND forfeited (30), remaining=50!
    wb_path = paths.account_workbook(acc.relative_folder, 2026)
    parsed_txs, _ = parse_canonical_workbook(wb_path, acc, project_root=paths.root)
    tx1_reloaded = [t for t in parsed_txs if t.transaction_id == "01"][0]
    assert len(tx1_reloaded.obligations) == 1
    obl = tx1_reloaded.obligations[0]
    assert obl.settled_amount == Decimal("20.00")
    assert obl.forfeited_amount == Decimal("30.00")
    assert obl.remaining_amount == Decimal("50.00")
    assert obl.status == "PARTIALLY RESOLVED"

    # 4. Automated CLI path end-to-end: prepare -> approve -> commit -> verify
    payload_file = paths.temporary_dir / "cli_tx_payload.json"
    payload_file.write_text(
        json.dumps(
            _purchase_payload(
                "A001",
                local_date="2026-12-24",
                local_time="12:00:00",
                merchant="CLI Bakery",
                amount="12.50",
                opening_balance=None,
            ),
            indent=2,
        ),
        encoding="utf-8",
    )
    rc_prep, prep_data = _cli_json(
        capsys,
        ["--root", str(paths.root), "--command", "prepare", "--payload", str(payload_file)],
    )
    assert rc_prep == 0 and prep_data["ok"] is True
    prop_id = prep_data["proposal_id"]
    code8 = prep_data["payload_sha256"][:8].upper()

    monkeypatch.setattr("builtins.input", lambda _prompt="": f"APPROVE {code8}")
    app_data = tx_module.run_cli_command(
        tx_module.build_arg_parser().parse_args(
            ["--root", str(paths.root), "--command", "owner-approve-commit", "--proposal-id", prop_id]
        )
    )
    capsys.readouterr()  # clear preview output printed by owner-approve-commit
    assert app_data["ok"] is True
    appr_id = app_data["approval"]["approval_id"]

    rc_com, com_data = _cli_json(
        capsys,
        [
            "--root",
            str(paths.root),
            "--command",
            "commit",
            "--proposal-id",
            prop_id,
            "--approval-id",
            appr_id,
        ],
    )
    assert rc_com == 0 and com_data["ok"] is True
    assert com_data["transaction_id"] == "03"
    payload_file.unlink(missing_ok=True)

    # 5. Actual manual interactive menu path: record Tx 04 through `run_interactive_menu`!
    rc_man, out_man = _run_interactive_script(
        monkeypatch,
        paths,
        [
            "3",                # [3] Record Manually
            "1",                # Account 1: A001 (D360 - Daily Purchases)
            "1",                # [1] Outgoing
            "1",                # [1] Regular purchase
            "1",                # [1] Shared payment check -> I paid for myself only
            "n",                # Attach evidence? No
            "2026-12-25",       # Local date
            "14:30:00",         # Local time
            "Saudi Arabia",     # Country
            "Asia/Riyadh",      # Local timezone
            "+03:00",           # UTC offset
            "",                 # Bank timestamp
            "",                 # Bank timezone
            "",                 # GPS
            "",                 # Location name
            "Manual Cafe Visit",  # Title
            "",                 # Summary (default)
            "Cycle 1",          # Income cycle
            "n",                # Foreign currency? No
            "Flat White",       # Item description
            "5",                # Category 5: Dining
            "2",                # Subcategory 2: Cafés
            "18.00",            # Pre-tax price
            "2",                # Tax mode: exempt
            "1",                # Quantity: 1
            "n",                # Add another item? No
            "18.00",            # Receipt subtotal
            "0.00",             # Receipt tax total
            "18.00",            # Receipt final total
            "18.00",            # Bank deduction
            "18.00",            # Verified total
            "1",                # Stage 6 -> Continue
            "__AUTO_APPROVE__", # Owner confirmation APPROVE <CODE8>
            "0",                # Exit menu
        ],
    )
    assert rc_man == 0, out_man[-1200:]
    assert "Transaction 04 committed and synchronized cleanly!" in out_man

    # Final full read-only verification via CLI `verify`
    rc_ver, ver_data = _cli_json(capsys, ["--root", str(paths.root), "--command", "verify"])
    assert rc_ver == 0
    assert ver_data["ok"] is True
    assert len(ver_data["results"]) == 4
