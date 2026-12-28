"""Batch A end-to-end regression suite: Statements, Imports, Matching & Controlled Late Corrections.

Covers Scenarios:
  001 — Unmatched statement maintenance fee + exact closing-balance assertion diff
  002 — Multi-evidence single purchase (Receipt + SMS + PushNotification + statement line)
  004 — Overlapping monthly statement exports re-import only genuinely new movements
  005 — Two distinct bank accounts reusing the exact same bank reference stay scoped
  006 — Sunday receipt vs Tuesday bank posting preserves both dates without creating a duplicate
  007 — Many-to-one matching: multiple receipts matched to one net bank settlement
  008 — One-to-many matching: one checkout event matched to multiple statement captures
  009 — Revised statement replaces prior version: preserves both files & flags changed reconciliations
  010 — CSV mapping preview (decimal commas, separate debit/credit, ambiguous date/sign/currency holds)
  034 — Separate principal & fee statement lines for one transfer instruction reconcile cleanly
  091 — Missed debit discovered after statement reconciliation -> affected checkpoints & controlled insert
  096 — Bank merger updates institution + aliases while keeping permanent ID and deduplicating overlaps
  114 — Truncated bank export (missing rows / missing closing balance) refuses reconciliation certification
  115 — Edited receipt PDF with new hash & same bank reference flagged for review & preserves both versions
"""

from __future__ import annotations

import shutil
import sys
from datetime import date, time
from decimal import Decimal
from pathlib import Path

import pytest

SCRIPTS_DIR = Path(__file__).resolve().parents[1]
if str(SCRIPTS_DIR) not in sys.path:
    sys.path.insert(0, str(SCRIPTS_DIR))

from accounting_core.approvals import (
    build_canonical_approval_document,
    capture_canonical_state_snapshot,
    create_commit_proposal,
    record_owner_commit_approval,
    record_owner_statement_reconciliation_approval,
)
from accounting_core.bank_statements import (
    apply_statement_reconciliation,
    import_statement_movements,
    preview_statement_csv,
    preview_statement_reconciliation,
    verify_finalized_bank_statements,
)
from accounting_core.categories import CategoryCatalog
from accounting_core.constants import EVIDENCE_TYPES
from accounting_core.excel_engine import parse_canonical_workbook
from accounting_core.grouping import RawEvidenceCandidate, build_grouping_plan
from accounting_core.html_proof import sha256_file
from accounting_core.intelligence.dataset import load_intelligence_dataset
from accounting_core.intelligence.spending import analyze_spending
from accounting_core.models import EvidenceItem, TransactionItem, TransactionRecord
from accounting_core.ocr_engine import OCRRawResult, parse_evidence_text
from accounting_core.paths import ProjectPaths
from accounting_core.recovery import inspect_and_recover_interruption, verify_all_canonical_records
from accounting_core.registry import AccountRegistry
from accounting_core.workflow_engine import (
    build_accounting_preview,
    commit_transaction,
    reconcile_late_discovered_transaction,
    record_evidence_revision,
)
from test_fixtures import create_seeded_test_registry


def _setup_sandbox(tmp_path: Path) -> tuple[ProjectPaths, AccountRegistry, CategoryCatalog]:
    root = tmp_path / "ledger"
    root.mkdir()
    src_root = SCRIPTS_DIR.parent
    shutil.copy2(
        src_root / "Money and Accounting - Categories and Subcategories.md",
        root / "Money and Accounting - Categories and Subcategories.md",
    )
    (root / "Accounts").mkdir()
    (root / "Master Records").mkdir()
    (root / "Scripts" / "Z-Temporary").mkdir(parents=True)
    shutil.copytree(src_root / "Scripts" / "Templates", root / "Scripts" / "Templates")

    paths = ProjectPaths.discover(root)
    create_seeded_test_registry(paths.account_registry, canonical_start_date="2027-01-01")
    reg = AccountRegistry(paths)
    reg.set_state("Current Active Income Cycle", "2027-01-01 to 2027-01-31")
    for acc in reg.list_accounts(include_closed=False):
        acc_dir = paths.account_folder(acc.relative_folder)
        (acc_dir / "Z-Raw").mkdir(parents=True, exist_ok=True)
        (acc_dir / "2027" / "Transaction Evidence").mkdir(parents=True, exist_ok=True)
        (acc_dir / "2027" / "Bank Statements").mkdir(parents=True, exist_ok=True)
        shutil.copy2(root / "Scripts" / "Templates" / "Transaction.xlsx", paths.account_workbook(acc.relative_folder, 2027))
    cat = CategoryCatalog.load(paths.categories_md)
    return paths, reg, cat


def _approve_and_commit(
    paths: ProjectPaths,
    reg: AccountRegistry,
    cat: CategoryCatalog,
    tx: TransactionRecord,
    *,
    opening_balance: Decimal | None = None,
    counterparty_tx: TransactionRecord | None = None,
    counterparty_opening: Decimal | None = None,
    source_evidence_files: list[tuple[EvidenceItem, Path]] | None = None,
    allow_revised_evidence_match: bool = False,
) -> dict:
    preview = build_accounting_preview(
        paths,
        reg,
        cat,
        tx,
        source_evidence_files=source_evidence_files,
        opening_balance_if_uninitialized=opening_balance,
        counterparty_tx=counterparty_tx,
        counterparty_opening_balance=counterparty_opening,
        allow_revised_evidence_match=allow_revised_evidence_match,
    )
    assert preview["validation"]["ok"], f"Preview failed: {preview['validation']['errors']}"
    op_doc, ev_hashes = build_canonical_approval_document(
        paths,
        tx,
        source_evidence_files=source_evidence_files,
        counterparty_tx=counterparty_tx,
        opening_balance_if_uninitialized=opening_balance,
        counterparty_opening_balance=counterparty_opening,
    )
    snap = capture_canonical_state_snapshot(paths, reg, tx, counterparty_tx=counterparty_tx)
    prop = create_commit_proposal(
        paths,
        {"transaction_id": tx.transaction_id, "account_id": tx.account_id},
        preview,
        canonical_operation=op_doc,
        evidence_hashes=ev_hashes,
        state_snapshot=snap,
    )
    appr = record_owner_commit_approval(
        paths,
        prop["proposal_id"],
        owner_confirmation_text=f"APPROVE {prop['payload_sha256'][:8].upper()}",
        interactive_confirmed=True,
    )
    return commit_transaction(
        paths,
        reg,
        cat,
        tx,
        source_evidence_files=source_evidence_files,
        commit_approval_id=appr["approval_id"],
        opening_balance_if_uninitialized=opening_balance,
        counterparty_tx=counterparty_tx,
        counterparty_opening_balance=counterparty_opening,
        allow_revised_evidence_match=allow_revised_evidence_match,
    )


def _make_purchase(
    tx_id: str,
    account_id: str,
    account_display: str,
    currency: str,
    amount: str,
    bal_before: str,
    local_d: date,
    *,
    local_t: time = time(10, 0, 0),
    merchant: str = "Corner Market",
    desc: str = "Groceries",
    bank_ref: str | None = None,
    receipt_no: str | None = None,
    posting_date: date | None = None,
    cycle: str = "2027-01-01 to 2027-01-31",
) -> TransactionRecord:
    amt = Decimal(amount)
    bb = Decimal(bal_before)
    ba = bb - amt
    return TransactionRecord(
        transaction_id=tx_id,
        account_id=account_id,
        account_display_name=account_display,
        currency=currency,
        transaction_type="purchase",
        title=f"{merchant} Purchase",
        summary_description=desc,
        primary_category="Basic Needs",
        primary_subcategory="Groceries",
        local_date=local_d,
        local_time=local_t,
        posting_date=posting_date,
        country="Malaysia",
        income_cycle=cycle,
        items=[
            TransactionItem(
                description=desc,
                category="Basic Needs",
                subcategory="Groceries",
                pre_tax_price=amt,
                tax_amount=Decimal("0.00"),
                tax_mode="exempt",
                final_price=amt,
            )
        ],
        verified_total=amt,
        balance_before=bb,
        balance_after=ba,
        merchant=merchant,
        bank_reference=bank_ref,
        receipt_number=receipt_no,
        receipt_final_total=amt,
        bank_deduction=amt,
        flow_direction="outgoing",
        is_canonical=True,
    )


def test_001_010_114_csv_mapping_holds_unmatched_fee_and_incomplete_export(tmp_path: Path) -> None:
    """Scenarios 001, 010, 114: CSV mapping preview, ambiguous holds, unmatched fee diff, incomplete export."""
    paths, reg, cat = _setup_sandbox(tmp_path)
    acc = reg.get_account("A006")
    assert acc is not None

    # Commit one genuine purchase of 50.00 MYR (1000.00 -> 950.00)
    tx1 = _make_purchase(
        "01", "A006", acc.display_name, "MYR", "50.00", "1000.00", date(2027, 1, 5),
        merchant="FreshMart", bank_ref="REF-JAN-001",
    )
    _approve_and_commit(paths, reg, cat, tx1, opening_balance=Decimal("1000.00"))

    # Scenario 010: CSV with decimal commas, separate debit/credit columns, and ambiguous date/sign/currency rows
    csv_010 = tmp_path / "ambiguous_eu.csv"
    csv_010.write_text(
        "Date;Description;Debit;Credit;Currency;Reference;Balance\n"
        "05/01/2027;FreshMart;50,00;;MYR;REF-JAN-001;950,00\n"
        "06/01/2027;Both Signs Row;10,00;5,00;MYR;REF-BAD-SIGN;945,00\n"
        "07/01/2027;Foreign Row;20,00;;USD;REF-BAD-CCY;925,00\n",
        encoding="utf-8",
    )
    # Without explicit date_format, 05/01, 06/01, 07/01 are all DD/MM vs MM/DD ambiguous -> held!
    prev_ambig = preview_statement_csv(
        paths, reg, "A006", csv_010, delimiter=";", decimal_separator=","
    )
    assert len(prev_ambig["held_rows"]) == 3
    assert any("ambiguous_date_format" in r["reasons"] for r in prev_ambig["held_rows"])

    # With explicit date_format="%d/%m/%Y", row 1 parses cleanly while row 2 (both debit & credit) and row 3 (wrong ccy) stay held
    prev_mapped = preview_statement_csv(
        paths, reg, "A006", csv_010, delimiter=";", decimal_separator=",", date_format="%d/%m/%Y"
    )
    assert len(prev_mapped["parsed_movements"]) == 1
    assert prev_mapped["parsed_movements"][0]["signed_amount"] == "-50.00"
    assert len(prev_mapped["held_rows"]) == 2
    held_reasons = {reason for r in prev_mapped["held_rows"] for reason in r["reasons"]}
    assert "ambiguous_sign" in held_reasons
    assert "currency_mismatch" in held_reasons

    # Scenario 114: Incomplete export — missing closing balance & broken running balance (missing row!)
    csv_114 = tmp_path / "truncated_stmt.csv"
    csv_114.write_text(
        "Date,Description,Amount,Reference,Balance\n"
        "2027-01-05,FreshMart,-50.00,REF-JAN-001,950.00\n"
        "2027-01-12,Coffee,-10.00,REF-JAN-003,840.00\n",  # Jump of -100 missing between 950 and 840!
        encoding="utf-8",
    )
    imp_114 = import_statement_movements(
        paths, reg, "A006", csv_114, period_start=date(2027, 1, 1), period_end=date(2027, 1, 31),
        opening_balance=Decimal("1000.00"), closing_balance=None,
    )
    assert imp_114["completeness_ok"] is False
    assert imp_114["can_certify_reconciled"] is False
    assert any("closing balance" in e.lower() for e in imp_114["completeness_errors"])
    assert any("running balance" in e.lower() for e in imp_114["completeness_errors"])

    # Trying to certify an incomplete statement as reconciled MUST fail
    rec_114 = preview_statement_reconciliation(paths, reg, "A006", imp_114["statement_id"])
    assert rec_114["can_certify_reconciled"] is False
    appr_114 = record_owner_statement_reconciliation_approval(
        paths, account_id="A006", statement_id=imp_114["statement_id"],
        reconciliation_plan=rec_114,
        owner_confirmation_text=f"RECONCILE {rec_114['plan_sha256'][:8].upper()}",
        interactive_confirmed=True,
    )
    with pytest.raises(ValueError, match="certify|incomplete|closing balance"):
        apply_statement_reconciliation(
            paths, reg, "A006", imp_114["statement_id"], rec_114,
            approval_id=appr_114["approval_id"], certify_reconciled=True,
        )

    # Scenario 001: Complete statement includes an unrecorded 5.00 MYR maintenance fee
    csv_001 = tmp_path / "jan_complete.csv"
    csv_001.write_text(
        "Date,Description,Amount,Reference,Balance\n"
        "2027-01-05,FreshMart,-50.00,REF-JAN-001,950.00\n"
        "2027-01-31,Monthly Maintenance Fee,-5.00,FEE-JAN-01,945.00\n",
        encoding="utf-8",
    )
    imp_001 = import_statement_movements(
        paths, reg, "A006", csv_001, period_start=date(2027, 1, 1), period_end=date(2027, 1, 31),
        opening_balance=Decimal("1000.00"), closing_balance=Decimal("945.00"),
    )
    assert imp_001["completeness_ok"] is True
    rec_001 = preview_statement_reconciliation(paths, reg, "A006", imp_001["statement_id"])
    assert len(rec_001["matched"]) == 1
    assert rec_001["matched"][0]["tx_ids"] == ["01"]
    assert len(rec_001["unmatched_statement_movements"]) == 1
    assert rec_001["unmatched_statement_movements"][0]["signed_amount"] == "-5.00"
    assert rec_001["balance_assertion"]["canonical_balance"] == "950.00"
    assert rec_001["balance_assertion"]["statement_closing_balance"] == "945.00"
    assert rec_001["balance_assertion"]["difference"] == "5.00"
    assert rec_001["balance_assertion"]["matches"] is False
    assert rec_001["can_certify_reconciled"] is False


def test_002_004_005_006_multievidence_overlap_scoping_and_posting_date(tmp_path: Path) -> None:
    """Scenarios 002, 004, 005, 006: PushNotification + receipt/SMS/statement, overlapping exports,
    cross-account same bank_ref isolation, and Sunday purchase vs Tuesday posting date."""
    paths, reg, cat = _setup_sandbox(tmp_path)
    acc6 = reg.get_account("A006")
    acc7 = reg.get_account("A007")
    assert acc6 is not None and acc7 is not None

    # Scenario 002: PushNotification exists in EVIDENCE_TYPES & OCR classifies push notification
    assert "PushNotification" in EVIDENCE_TYPES
    push_ocr = OCRRawResult(
        source_path=tmp_path / "push.png", engine="test", success=True,
        raw_text="Push Notification\nFreshMart\n2027-01-03 14:20:00\nPaid MYR 40.00\nRef: SHARED-REF-777",
    )
    parsed_push = parse_evidence_text(push_ocr)
    assert parsed_push.evidence_type == "PushNotification"

    # Receipt (Sunday Jan 3) + SMS + PushNotification grouped into ONE transaction via shared ref
    f_rec = tmp_path / "rec.jpg"
    f_sms = tmp_path / "sms.png"
    f_push = tmp_path / "push.png"
    f_rec.write_bytes(b"receipt-bytes-002")
    f_sms.write_bytes(b"sms-bytes-002")
    f_push.write_bytes(b"push-bytes-002")

    p_rec = parse_evidence_text(OCRRawResult(
        source_path=f_rec, engine="test", success=True,
        raw_text="RECEIPT\nFreshMart\nDate: 2027-01-03 14:20:00\nGrand Total: MYR 40.00\nRef: SHARED-REF-777",
    ))
    p_sms = parse_evidence_text(OCRRawResult(
        source_path=f_sms, engine="test", success=True,
        raw_text="SMS Alert: Your card ending 1234 spent MYR 40.00 at FreshMart on 2027-01-03 14:20:00 Ref: SHARED-REF-777",
    ))
    plan_002 = build_grouping_plan([
        RawEvidenceCandidate(file_path=f_rec, sha256=sha256_file(f_rec), parsed=p_rec),
        RawEvidenceCandidate(file_path=f_sms, sha256=sha256_file(f_sms), parsed=p_sms),
        RawEvidenceCandidate(file_path=f_push, sha256=sha256_file(f_push), parsed=parsed_push),
    ])
    assert len(plan_002.groups) == 1
    assert len(plan_002.groups[0].candidates) == 3

    # Scenario 006: Sunday receipt + Tuesday bank screenshot (no shared ref) flagged as posting-lag candidate, NOT silent 2nd tx
    f_sun = tmp_path / "sun_rec.jpg"
    f_tue = tmp_path / "tue_bank.png"
    f_sun.write_bytes(b"sun-rec-006")
    f_tue.write_bytes(b"tue-bank-006")
    p_sun = parse_evidence_text(OCRRawResult(
        source_path=f_sun, engine="test", success=True,
        raw_text="RECEIPT\nSunday Cafe\n2027-01-03 18:00:00\nGrand Total: MYR 25.00",
    ))
    p_tue = parse_evidence_text(OCRRawResult(
        source_path=f_tue, engine="test", success=True,
        raw_text="Bank Transfer Successful\nSunday Cafe\n2027-01-05 09:00:00\nDebited MYR 25.00",
    ))
    plan_006 = build_grouping_plan([
        RawEvidenceCandidate(file_path=f_sun, sha256=sha256_file(f_sun), parsed=p_sun),
        RawEvidenceCandidate(file_path=f_tue, sha256=sha256_file(f_tue), parsed=p_tue),
    ])
    assert len(plan_006.ambiguous_pairs) == 1
    assert any("posting" in p["reason"].lower() or "lag" in p["reason"].lower() for p in plan_006.ambiguous_pairs)

    # Commit Tx 01 on A006 (Sunday Jan 3 purchase, ref SHARED-REF-777) AND Tx 02 on A007 reusing SAME bank ref SHARED-REF-777 (005!)
    tx1 = _make_purchase(
        "01", "A006", acc6.display_name, "MYR", "40.00", "500.00", date(2027, 1, 3),
        merchant="FreshMart", bank_ref="SHARED-REF-777", posting_date=date(2027, 1, 5),
    )
    _approve_and_commit(paths, reg, cat, tx1, opening_balance=Decimal("500.00"))
    tx2 = _make_purchase(
        "02", "A007", acc7.display_name, "MYR", "15.00", "200.00", date(2027, 1, 3),
        merchant="MetroMart", bank_ref="SHARED-REF-777",
    )
    _approve_and_commit(paths, reg, cat, tx2, opening_balance=Decimal("200.00"))

    # Verify posting_date persisted cleanly in canonical Excel round-trip (006)
    wb6_txs, _ = parse_canonical_workbook(paths.account_workbook(acc6.relative_folder, 2027), acc6, project_root=paths.root)
    assert wb6_txs[0].local_date == date(2027, 1, 3)
    assert wb6_txs[0].posting_date == date(2027, 1, 5)

    # Scenario 004 & 005: Overlapping Dec/Jan statement exports on A006; same ref on A007 stays scoped to A007
    csv_dec = tmp_path / "a006_dec_overlap.csv"
    csv_dec.write_text(
        "Date,Description,Amount,Reference,Balance\n"
        "2027-01-05,FreshMart,-40.00,SHARED-REF-777,460.00\n",
        encoding="utf-8",
    )
    imp1 = import_statement_movements(
        paths, reg, "A006", csv_dec, period_start=date(2027, 1, 1), period_end=date(2027, 1, 5),
        opening_balance=Decimal("500.00"), closing_balance=Decimal("460.00"),
    )
    assert imp1["new_movements_count"] == 1
    assert imp1["skipped_duplicate_movements_count"] == 0

    # Commit Tx 03 on A006 (Jan 10)
    tx3 = _make_purchase(
        "03", "A006", acc6.display_name, "MYR", "10.00", "460.00", date(2027, 1, 10),
        merchant="Bakery", bank_ref="REF-JAN-010",
    )
    _approve_and_commit(paths, reg, cat, tx3)

    csv_jan = tmp_path / "a006_jan_full.csv"
    csv_jan.write_text(
        "Date,Description,Amount,Reference,Balance\n"
        "2027-01-05,FreshMart,-40.00,SHARED-REF-777,460.00\n"
        "2027-01-10,Bakery,-10.00,REF-JAN-010,450.00\n",
        encoding="utf-8",
    )
    imp2 = import_statement_movements(
        paths, reg, "A006", csv_jan, period_start=date(2027, 1, 1), period_end=date(2027, 1, 31),
        opening_balance=Decimal("500.00"), closing_balance=Decimal("450.00"),
    )
    assert imp2["new_movements_count"] == 1
    assert imp2["skipped_duplicate_movements_count"] == 1

    # Reconcile A007 with SHARED-REF-777 -> MUST match Tx 02 on A007, NEVER Tx 01 on A006!
    csv_a7 = tmp_path / "a007_jan.csv"
    csv_a7.write_text(
        "Date,Description,Amount,Reference,Balance\n"
        "2027-01-03,MetroMart,-15.00,SHARED-REF-777,185.00\n",
        encoding="utf-8",
    )
    imp7 = import_statement_movements(
        paths, reg, "A007", csv_a7, period_start=date(2027, 1, 1), period_end=date(2027, 1, 31),
        opening_balance=Decimal("200.00"), closing_balance=Decimal("185.00"),
    )
    rec7 = preview_statement_reconciliation(paths, reg, "A007", imp7["statement_id"])
    assert len(rec7["matched"]) == 1
    assert rec7["matched"][0]["tx_ids"] == ["02"]
    assert rec7["balance_assertion"]["matches"] is True


def test_007_008_034_many_to_one_one_to_many_and_transfer_principal_plus_fee(tmp_path: Path) -> None:
    """Scenarios 007, 008, 034: Many-to-one net settlement, one-to-many multi-capture checkout,
    and separate principal + fee lines for one transfer instruction."""
    paths, reg, cat = _setup_sandbox(tmp_path)
    acc6 = reg.get_account("A006")
    acc7 = reg.get_account("A007")
    assert acc6 is not None and acc7 is not None

    # Scenario 007: Two separate receipts (30.00 + 20.00 = 50.00) settled as ONE 50.00 statement line
    tx1 = _make_purchase("01", "A006", acc6.display_name, "MYR", "30.00", "1000.00", date(2027, 1, 4), merchant="Vendor A")
    tx2 = _make_purchase("02", "A006", acc6.display_name, "MYR", "20.00", "970.00", date(2027, 1, 4), merchant="Vendor B")
    _approve_and_commit(paths, reg, cat, tx1, opening_balance=Decimal("1000.00"))
    _approve_and_commit(paths, reg, cat, tx2)

    # Scenario 008: One checkout (120.00) appears as TWO statement captures (-70.00 and -50.00)
    tx3 = _make_purchase("03", "A006", acc6.display_name, "MYR", "120.00", "950.00", date(2027, 1, 6), merchant="MegaStore")
    _approve_and_commit(paths, reg, cat, tx3)

    # Scenario 034: One transfer (100.00 A006 -> A007) + separate linked bank fee (2.00) on A006
    tr_out = TransactionRecord(
        transaction_id="04", account_id="A006", account_display_name=acc6.display_name, currency="MYR",
        transaction_type="internal_transfer", title="Transfer to Wallet", summary_description="Transfer",
        primary_category="Transfers", primary_subcategory="Internal Transfer",
        local_date=date(2027, 1, 8), local_time=time(11, 0, 0), country="Malaysia",
        income_cycle="2027-01-01 to 2027-01-31",
        items=[TransactionItem(description="Transfer", category="Transfers", subcategory="Internal Transfer", pre_tax_price=Decimal("100.00"), tax_amount=Decimal("0.00"), tax_mode="not_applicable", final_price=Decimal("100.00"))],
        verified_total=Decimal("100.00"), balance_before=Decimal("830.00"), balance_after=Decimal("730.00"),
        flow_direction="outgoing", counterparty_account_id="A007", counterparty_account_display=acc7.display_name,
        counterparty_currency="MYR", counterparty_amount=Decimal("100.00"), bank_reference="INSTR-99", is_canonical=True,
    )
    tr_in = TransactionRecord(
        transaction_id="04", account_id="A007", account_display_name=acc7.display_name, currency="MYR",
        transaction_type="internal_transfer", title="Transfer from Maybank", summary_description="Transfer",
        primary_category="Transfers", primary_subcategory="Internal Transfer",
        local_date=date(2027, 1, 8), local_time=time(11, 0, 0), country="Malaysia",
        income_cycle="2027-01-01 to 2027-01-31",
        items=[TransactionItem(description="Transfer", category="Transfers", subcategory="Internal Transfer", pre_tax_price=Decimal("100.00"), tax_amount=Decimal("0.00"), tax_mode="not_applicable", final_price=Decimal("100.00"))],
        verified_total=Decimal("100.00"), balance_before=Decimal("0.00"), balance_after=Decimal("100.00"),
        flow_direction="incoming", counterparty_account_id="A006", counterparty_account_display=acc6.display_name,
        counterparty_currency="MYR", counterparty_amount=Decimal("100.00"), bank_reference="INSTR-99", is_canonical=True,
    )
    _approve_and_commit(paths, reg, cat, tr_out, counterparty_tx=tr_in, counterparty_opening=Decimal("0.00"))
    fee_tx = TransactionRecord(
        transaction_id="05", account_id="A006", account_display_name=acc6.display_name, currency="MYR",
        transaction_type="financial_charge", title="Transfer Fee", summary_description="Wire Fee",
        primary_category="Financial Charges", primary_subcategory="Bank Fees",
        local_date=date(2027, 1, 8), local_time=time(11, 0, 5), country="Malaysia",
        income_cycle="2027-01-01 to 2027-01-31",
        items=[TransactionItem(description="Transfer Fee", category="Financial Charges", subcategory="Bank Fees", pre_tax_price=Decimal("2.00"), tax_amount=Decimal("0.00"), tax_mode="exempt", final_price=Decimal("2.00"))],
        verified_total=Decimal("2.00"), balance_before=Decimal("730.00"), balance_after=Decimal("728.00"),
        flow_direction="outgoing", bank_reference="INSTR-99", related_transaction_ids=["04"], is_canonical=True,
    )
    _approve_and_commit(paths, reg, cat, fee_tx)

    csv_mix = tmp_path / "a006_mix.csv"
    csv_mix.write_text(
        "Date,Description,Amount,Reference,Balance\n"
        "2027-01-04,Net Batch Settlement,-50.00,BATCH-01,950.00\n"
        "2027-01-06,MegaStore Shipment 1,-70.00,CAP-1,880.00\n"
        "2027-01-06,MegaStore Shipment 2,-50.00,CAP-2,830.00\n"
        "2027-01-08,Transfer Principal,-100.00,INSTR-99,730.00\n"
        "2027-01-08,Transfer Fee,-2.00,INSTR-99,728.00\n",
        encoding="utf-8",
    )
    imp = import_statement_movements(
        paths, reg, "A006", csv_mix, period_start=date(2027, 1, 1), period_end=date(2027, 1, 31),
        opening_balance=Decimal("1000.00"), closing_balance=Decimal("728.00"),
    )
    mov_ids = [m["movement_id"] for m in imp["movements"]]
    manual_allocs = [
        {"movement_ids": [mov_ids[0]], "tx_ids": ["01", "02"], "match_kind": "many_to_one"},
        {"movement_ids": [mov_ids[1], mov_ids[2]], "tx_ids": ["03"], "match_kind": "one_to_many"},
    ]
    rec = preview_statement_reconciliation(
        paths, reg, "A006", imp["statement_id"], explicit_allocations=manual_allocs
    )
    assert rec["can_certify_reconciled"] is True
    assert rec["unmatched_statement_movements"] == []
    assert rec["unmatched_ledger_txs"] == []
    assert rec["balance_assertion"]["matches"] is True
    kinds = {m["match_kind"] for m in rec["matched"]}
    assert "many_to_one" in kinds
    assert "one_to_many" in kinds
    # Apply with approval
    appr = record_owner_statement_reconciliation_approval(
        paths, account_id="A006", statement_id=imp["statement_id"], reconciliation_plan=rec,
        owner_confirmation_text=f"RECONCILE {rec['plan_sha256'][:8].upper()}",
        interactive_confirmed=True,
    )
    applied = apply_statement_reconciliation(
        paths, reg, "A006", imp["statement_id"], rec, approval_id=appr["approval_id"], certify_reconciled=True
    )
    assert applied["checkpoint"]["status"] == "RECONCILED"
    # Verify spending does NOT double-count checkout (30+20+120+2 fee = 172.00 MYR)
    ds = load_intelligence_dataset(paths, reg, as_of_date=date(2027, 1, 31))
    sp = analyze_spending(ds)
    assert sp["currencies"]["MYR"]["totals"]["personal_net_spend"] == "172.00"


def test_009_091_096_115_revised_statement_late_debit_merger_and_edited_pdf(tmp_path: Path) -> None:
    """Scenarios 009, 091, 096, 115: Revised statement versioning, late-discovered debit invalidating
    checkpoint + atomic chronological insert, bank merger identity/overlap, and edited receipt PDF review."""
    paths, reg, cat = _setup_sandbox(tmp_path)
    acc = reg.get_account("A006")
    assert acc is not None

    # Commit Tx 01 (Jan 5, -50.00) with real PDF evidence and Tx 02 (Jan 15, -30.00)
    import pymupdf as fitz

    raw_dir = paths.account_raw_dir(acc.relative_folder)
    pdf_v1 = raw_dir / "receipt_v1.pdf"
    doc1 = fitz.open()
    p1 = doc1.new_page()
    p1.insert_text((72, 72), "RECEIPT v1 - Corner Market - MYR 50.00 - Ref BREF-115")
    doc1.save(str(pdf_v1))
    doc1.close()
    ev_v1 = EvidenceItem(
        evidence_type="Receipt", display_label="Receipt",
        original_filename="receipt_v1.pdf", standardized_filename="01_2027-01-05_100000_Transaction01_01-Receipt.pdf",
    )
    tx1 = _make_purchase("01", "A006", acc.display_name, "MYR", "50.00", "1000.00", date(2027, 1, 5), bank_ref="BREF-115")
    _approve_and_commit(paths, reg, cat, tx1, opening_balance=Decimal("1000.00"), source_evidence_files=[(ev_v1, pdf_v1)])

    tx2 = _make_purchase("02", "A006", acc.display_name, "MYR", "30.00", "950.00", date(2027, 1, 15), bank_ref="BREF-002")
    _approve_and_commit(paths, reg, cat, tx2)

    # Scenario 115: Edited receipt PDF has NEW SHA-256 hash but SAME bank_reference BREF-115
    pdf_v2 = raw_dir / "receipt_v2_edited.pdf"
    doc2 = fitz.open()
    p2 = doc2.new_page()
    p2.insert_text((72, 72), "RECEIPT v2 (rescanned high DPI) - Corner Market - MYR 50.00 - Ref BREF-115")
    doc2.save(str(pdf_v2))
    doc2.close()
    tx_dup_ref = _make_purchase("03", "A006", acc.display_name, "MYR", "50.00", "920.00", date(2027, 1, 5), bank_ref="BREF-115")
    prev_115 = build_accounting_preview(paths, reg, cat, tx_dup_ref)
    assert prev_115["validation"]["ok"] is False
    assert any("BREF-115" in e for e in prev_115["validation"]["errors"])

    # Attach edited receipt as an auditable evidence revision while keeping finalized HTML immutable!
    rev_res = record_evidence_revision(
        paths, reg, transaction_id="01", account_id="A006", year=2027,
        revised_file_path=pdf_v2, note="Rescanned higher-DPI receipt PDF", approved=True,
    )
    assert rev_res["ok"] is True
    assert rev_res["revision"]["sha256"] == sha256_file(pdf_v2)
    assert rev_res["original_html_unchanged"] is True

    # Reconcile Jan statement v1 (50 + 30 = 80, closing 920)
    csv_v1 = tmp_path / "jan_v1.csv"
    csv_v1.write_text(
        "Date,Description,Amount,Reference,Balance\n"
        "2027-01-05,Corner Market,-50.00,BREF-115,950.00\n"
        "2027-01-15,Corner Market,-30.00,BREF-002,920.00\n",
        encoding="utf-8",
    )
    imp_v1 = import_statement_movements(
        paths, reg, "A006", csv_v1, period_start=date(2027, 1, 1), period_end=date(2027, 1, 31),
        opening_balance=Decimal("1000.00"), closing_balance=Decimal("920.00"),
    )
    rec_v1 = preview_statement_reconciliation(paths, reg, "A006", imp_v1["statement_id"])
    appr_v1 = record_owner_statement_reconciliation_approval(
        paths, account_id="A006", statement_id=imp_v1["statement_id"], reconciliation_plan=rec_v1,
        owner_confirmation_text=f"RECONCILE {rec_v1['plan_sha256'][:8].upper()}", interactive_confirmed=True,
    )
    apply_statement_reconciliation(
        paths, reg, "A006", imp_v1["statement_id"], rec_v1, approval_id=appr_v1["approval_id"], certify_reconciled=True
    )

    # Scenario 091: Missed debit (Jan 10, -20.00, Tx 03) found AFTER Jan statement was reconciled!
    # First simulate crash recovery during late insertion -> must restore cleanly!
    tx_late = _make_purchase("03", "A006", acc.display_name, "MYR", "20.00", "950.00", date(2027, 1, 10), bank_ref="BREF-LATE")
    with pytest.raises(InterruptedError):
        reconcile_late_discovered_transaction(
            paths, reg, cat, tx_late, approved=True, reason="Missed Jan 10 bank fee",
            simulate_interrupt_at_stage="PRIMARY_COMMITTED",
        )
    recov = inspect_and_recover_interruption(paths, reg, auto_rollback_incomplete=True)
    assert recov["ok"] is True

    # Now execute controlled late-discovered insertion cleanly with permanent next ID "04" (03 retired on crash!)
    tx_late2 = _make_purchase("04", "A006", acc.display_name, "MYR", "20.00", "950.00", date(2027, 1, 10), bank_ref="BREF-LATE")
    late_res = reconcile_late_discovered_transaction(
        paths, reg, cat, tx_late2, approved=True, reason="Missed Jan 10 grocery debit",
    )
    assert late_res["ok"] is True
    assert len(late_res["affected_checkpoints"]) >= 1
    assert late_res["affected_checkpoints"][0]["new_status"] == "NEEDS_REVERIFICATION"
    # Verify canonical Excel chronological order & recalculated downstream balances: 1000 -> 950 (Tx01) -> 930 (Tx04) -> 900 (Tx02)!
    wb_after, _ = parse_canonical_workbook(paths.account_workbook(acc.relative_folder, 2027), acc, project_root=paths.root)
    assert [(t.transaction_id, str(t.balance_before), str(t.balance_after)) for t in wb_after] == [
        ("01", "1000.00", "950.00"),
        ("04", "950.00", "930.00"),
        ("02", "930.00", "900.00"),
    ]
    full_v = verify_all_canonical_records(paths, reg)
    assert full_v["ok"] is True, f"Full verify failed: {full_v}"

    # Scenario 009: Corrected statement v2 removes BREF-002 (-30.00) -> preserves BOTH versions & identifies changed reconciliation!
    csv_v2 = tmp_path / "jan_v2_corrected.csv"
    csv_v2.write_text(
        "Date,Description,Amount,Reference,Balance\n"
        "2027-01-05,Corner Market,-50.00,BREF-115,950.00\n",
        encoding="utf-8",
    )
    imp_v2 = import_statement_movements(
        paths, reg, "A006", csv_v2, period_start=date(2027, 1, 1), period_end=date(2027, 1, 31),
        opening_balance=Decimal("1000.00"), closing_balance=Decimal("950.00"),
        supersedes_statement_id=imp_v1["statement_id"],
    )
    assert imp_v2["version"] == 2
    assert imp_v2["supersedes_statement_id"] == imp_v1["statement_id"]
    assert len(imp_v2["revision_diff"]["removed_movements"]) == 1
    assert any(m["tx_ids"] == ["02"] for m in imp_v2["revision_diff"]["changed_reconciliations"])
    # Both statement files preserved & pass immutability verification
    st_ver = verify_finalized_bank_statements(paths, reg)
    assert st_ver["ok"] is True

    # Scenario 096: Bank merger renames institution & external account ID while preserving permanent A006 and deduplicating overlap
    merged_acc = reg.rename_account(
        "A006", "Main Account", new_display_name="MergedBank MYR",
        new_institution="MergedBank", external_account_aliases=["OLD-ACCT-888", "NEW-ACCT-999"],
        approved=True,
    )
    assert merged_acc.account_id == "A006"
    assert merged_acc.institution == "MergedBank"
    assert "Maybank" in merged_acc.known_institutions()
    assert "OLD-ACCT-888" in merged_acc.known_external_identifiers()
    # Overlapping export under new bank name skips already-imported Jan 5 movement and imports only new Feb 2 movement
    csv_merger = tmp_path / "mergedbank_feb.csv"
    csv_merger.write_text(
        "Date,Description,Amount,Reference,Balance\n"
        "2027-01-05,Corner Market,-50.00,BREF-115,950.00\n"
        "2027-02-02,Post-Merger Coffee,-12.00,MGB-001,888.00\n",
        encoding="utf-8",
    )
    imp_m = import_statement_movements(
        paths, reg, "A006", csv_merger, period_start=date(2027, 1, 5), period_end=date(2027, 2, 28),
        opening_balance=Decimal("1000.00"), closing_balance=Decimal("888.00"),
    )
    assert imp_m["new_movements_count"] == 1
    assert imp_m["skipped_duplicate_movements_count"] == 1


def test_batch_a_cli_workflow_and_reconciliation_approval_guards(tmp_path: Path) -> None:
    """Exercise real Transaction.py CLI commands for Batch A, including stale/replayed approval rejection."""
    import json
    import Transaction as tx_cli

    paths, reg, cat = _setup_sandbox(tmp_path)
    acc = reg.get_account("A006")
    assert acc is not None

    # Create transaction with posting_date via build_transaction_from_payload (006)
    payload_path = tmp_path / "tx_006.json"
    payload_path.write_text(
        json.dumps(
            {
                "account_id": "A006",
                "transaction_type": "purchase",
                "title": "Sunday Groceries",
                "summary_description": "Sunday Groceries",
                "primary_category": "Basic Needs",
                "primary_subcategory": "Groceries",
                "local_date": "2027-01-03",
                "posting_date": "2027-01-05",
                "local_time": "14:15:00",
                "country": "Malaysia",
                "income_cycle": "2027-01-01 to 2027-01-31",
                "merchant": "FreshMart",
                "bank_reference": "CLI-REF-01",
                "opening_balance": "500.00",
                "items": [
                    {
                        "description": "Groceries",
                        "category": "Basic Needs",
                        "subcategory": "Groceries",
                        "pre_tax_price": "40.00",
                        "tax_amount": "0.00",
                        "tax_mode": "exempt",
                        "final_price": "40.00",
                    }
                ],
            }
        ),
        encoding="utf-8",
    )
    tx_built, _, _, _, opts = tx_cli.build_transaction_from_payload(
        paths, reg, json.loads(payload_path.read_text(encoding="utf-8"))
    )
    assert tx_built.local_date == date(2027, 1, 3)
    assert tx_built.posting_date == date(2027, 1, 5)
    _approve_and_commit(paths, reg, cat, tx_built, opening_balance=Decimal("500.00"))

    # CLI preview-statement-csv & import-statement-movements
    csv_path = tmp_path / "cli_jan.csv"
    csv_path.write_text(
        "Date,Description,Amount,Reference,Balance\n"
        "2027-01-05,FreshMart,-40.00,CLI-REF-01,460.00\n",
        encoding="utf-8",
    )
    parser = tx_cli.build_arg_parser()
    prev_res = tx_cli.run_cli_command(
        parser.parse_args(
            [
                "--root", str(paths.root),
                "--command", "preview-statement-csv",
                "--account-id", "A006",
                "--statement-file", str(csv_path),
                "--opening-balance", "500.00",
                "--closing-balance", "460.00",
            ]
        )
    )
    assert prev_res["ok"] is True
    assert prev_res["completeness_ok"] is True
    assert prev_res["can_certify_reconciled"] is True

    imp_res = tx_cli.run_cli_command(
        parser.parse_args(
            [
                "--root", str(paths.root),
                "--command", "import-statement-movements",
                "--account-id", "A006",
                "--statement-file", str(csv_path),
                "--period-start", "2027-01-01",
                "--period-end", "2027-01-31",
                "--opening-balance", "500.00",
                "--closing-balance", "460.00",
            ]
        )
    )
    assert imp_res["ok"] is True
    stmt_id = imp_res["statement_id"]

    rec_res = tx_cli.run_cli_command(
        parser.parse_args(
            [
                "--root", str(paths.root),
                "--command", "preview-reconciliation",
                "--account-id", "A006",
                "--statement-id", stmt_id,
            ]
        )
    )
    assert rec_res["ok"] is True
    assert rec_res["can_certify_reconciled"] is True

    # Record owner reconciliation approval and apply once via CLI
    appr = record_owner_statement_reconciliation_approval(
        paths,
        account_id="A006",
        statement_id=stmt_id,
        reconciliation_plan=rec_res,
        owner_confirmation_text=f"RECONCILE {rec_res['plan_sha256'][:8].upper()}",
        interactive_confirmed=True,
    )
    app_res = tx_cli.run_cli_command(
        parser.parse_args(
            [
                "--root", str(paths.root),
                "--command", "apply-reconciliation",
                "--account-id", "A006",
                "--statement-id", stmt_id,
                "--approval-id", appr["approval_id"],
                "--certify-reconciled",
            ]
        )
    )
    assert app_res["checkpoint"]["status"] == "RECONCILED"

    # Replaying the consumed reconciliation approval MUST fail closed!
    with pytest.raises((PermissionError, ValueError)):
        tx_cli.run_cli_command(
            parser.parse_args(
                [
                    "--root", str(paths.root),
                    "--command", "apply-reconciliation",
                    "--account-id", "A006",
                    "--statement-id", stmt_id,
                    "--approval-id", appr["approval_id"],
                    "--certify-reconciled",
                ]
            )
        )

    # CLI merger rename preserving A006 + aliases
    ren_res = tx_cli.run_cli_command(
        parser.parse_args(
            [
                "--root", str(paths.root),
                "--command", "accounts",
                "--account-action", "rename",
                "--account-id", "A006",
                "--account-name", "Main Account",
                "--display-name", "MergedBank MYR",
                "--new-institution", "MergedBank",
                "--external-aliases", "OLD-888,NEW-999",
                "--approve",
            ]
        )
    )
    assert ren_res["ok"] is True
    assert ren_res["account"]["institution"] == "MergedBank"

    # CLI late-discovered transaction insertion (091)
    late_payload = tmp_path / "tx_late.json"
    late_payload.write_text(
        json.dumps(
            {
                "account_id": "A006",
                "transaction_type": "financial_charge",
                "title": "Missed Maintenance Fee",
                "summary_description": "Monthly fee",
                "primary_category": "Financial Charges",
                "primary_subcategory": "Bank Fees",
                "local_date": "2027-01-02",
                "local_time": "09:00:00",
                "country": "Malaysia",
                "income_cycle": "2027-01-01 to 2027-01-31",
                "bank_reference": "CLI-FEE-01",
                "balance_before": "500.00",
                "items": [
                    {
                        "description": "Maintenance Fee",
                        "category": "Financial Charges",
                        "subcategory": "Bank Fees",
                        "pre_tax_price": "5.00",
                        "tax_amount": "0.00",
                        "tax_mode": "exempt",
                        "final_price": "5.00",
                    }
                ],
            }
        ),
        encoding="utf-8",
    )
    late_res = tx_cli.run_cli_command(
        parser.parse_args(
            [
                "--root", str(paths.root),
                "--command", "reconcile-late-tx",
                "--payload", str(late_payload),
                "--reason", "Missed Jan 2 bank fee",
                "--approve",
            ]
        )
    )
    assert late_res["ok"] is True
    assert len(late_res["affected_checkpoints"]) >= 1
    assert late_res["affected_checkpoints"][0]["new_status"] == "NEEDS_REVERIFICATION"

