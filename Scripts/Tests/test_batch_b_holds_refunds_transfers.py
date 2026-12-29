"""Batch B end-to-end regression suite: Pending Holds, Refunds/Disputes, Transfers/FX, Corrections & DST.

Covers all 35 Batch B scenarios:
  011 — Fuel station large hold -> smaller capture replaces hold estimate with actual capture
  012 — Restaurant adds tip after initial auth -> final amount recorded once with confirmed tip
  013 — Hotel hold expires without charge -> released with zero spending/income
  014 — Online order per-shipment partial captures + release unused authorization remainder
  015 — Merchant voids transaction before settlement -> voided OCR detected & hold closed with zero expense
  016 — Expired hold receives late capture -> flagged late capture linked to original hold/evidence
  017 — Failed autopay retries & succeeds next day -> failed attempt visible & linked; only success posted
  018 — Offline transit taps batched days later -> trip service_dates preserved & matched without duplicate spend
  019 — Deposited cheque clears then bounces -> payment_reversal restores balance & separate fee recorded
  020 — Replacement card authorized while old hold visible -> both holds shown without 2 completed purchases
  021 — Refund lands in different account -> credits receiving account & links original purchase
  022 — Overseas refund at different FX rate -> keeps actual credit & discloses FX difference
  024 — Multiple refunds exceed original purchase -> flagged & requires explicit reason + classification
  025 — Store credit instead of cash -> Restricted Credit account excluded from spendable cash
  026 — Split-tender purchase (cash + gift card) & split-tender refund -> restores each payment source
  027 — Provisional chargeback credit granted then withdrawn -> full history kept & provisional credit reversed once
  028 — Partial chargeback win -> closes won portion & preserves confirmed remaining cost
  029 — Merchant denies expected refund then issues it later -> denial preserved & later credit accepted once
  030 — Combined refund across two purchases -> allocates single credit across BOTH purchases accurately
  031 — Own transfer crosses New Year & income cycle -> in-transit balance visible across boundary
  032 — Sent transfer arrives in installments with shortfall -> matches arrivals & leaves shortfall open
  033 — Rejected remittance returns minus intermediary fee -> closes returned principal & classifies retained fee
  035 — One FX instruction delivers funds in 2 destination currencies -> preserves native amounts & FX rates
  036 — Midnight sweep legs bear adjacent local dates -> links legs preserving both observed dates
  037 — Transfer spends currency A, pays fee in currency C -> third-currency fee leg posted cleanly
  038 — Sender quotes rate; receiver reports net deposit only -> records verified amounts, fee breakdown unknown
  039 — Bank splits one transfer into several debits -> preserves movements & shared instruction_reference
  040 — Transfer to wrong recipient partially recovered -> recovery_claim tracked separately from owned transfer
  050 — Card refund arrives after card closed -> closed-account trailing refund & interactive cross-account scan
  092 — Posted expense assigned to wrong account -> auditable correction moves economic effect, preserves proof
  095 — Closed account receives trailing interest -> explicit closed-account workflow keeps account Closed
  099 — Payment date corrected across year & canonical cutoff -> preserves ID, links, evidence & reports impact
  100 — Ambiguous local timestamp during DST fall-back -> preserves ambiguity/offset; never guesses fold=0
"""

from __future__ import annotations

import json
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
)
from accounting_core.categories import CategoryCatalog
from accounting_core.excel_engine import parse_canonical_workbook
from accounting_core.html_proof import sha256_file
from accounting_core.intelligence.dataset import load_intelligence_dataset
from accounting_core.intelligence.debt_goals import analyze_debts
from accounting_core.intelligence.spending import analyze_spending
from accounting_core.models import EvidenceItem, ObligationRecord, TransactionItem, TransactionRecord
from accounting_core.ocr_engine import OCRRawResult, parse_evidence_text
from accounting_core.paths import ProjectPaths
from accounting_core.pending_events import (
    authorize_pending_hold,
    capture_pending_hold,
    expire_pending_hold,
    link_failed_attempt_to_success,
    prepare_pending_transit_settlement,
    record_failed_payment_attempt,
    settle_pending_transit_taps,
    summarize_pending_holds,
    void_pending_hold,
)
from accounting_core.recovery import inspect_and_recover_interruption, verify_all_canonical_records
from accounting_core.registry import AccountRegistry
from accounting_core.travel import _resolve_verified_utc, check_local_timestamp_dst_status
from accounting_core.workflow_engine import (
    build_accounting_preview,
    commit_transaction,
    correct_posted_transaction,
)
from test_fixtures import create_seeded_test_registry


def _setup_sandbox(tmp_path: Path, *, canonical_start: str = "2027-01-01", years: tuple[int, ...] = (2027,)) -> tuple[ProjectPaths, AccountRegistry, CategoryCatalog]:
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
    create_seeded_test_registry(paths.account_registry, canonical_start_date=canonical_start)
    reg = AccountRegistry(paths)
    reg.set_state("Current Active Income Cycle", "2027-01-01 to 2027-01-31")
    for acc in reg.list_accounts(include_closed=False):
        acc_dir = paths.account_folder(acc.relative_folder)
        (acc_dir / "Z-Raw").mkdir(parents=True, exist_ok=True)
        for yr in years:
            (acc_dir / str(yr) / "Transaction Evidence").mkdir(parents=True, exist_ok=True)
            (acc_dir / str(yr) / "Bank Statements").mkdir(parents=True, exist_ok=True)
            shutil.copy2(root / "Scripts" / "Templates" / "Transaction.xlsx", paths.account_workbook(acc.relative_folder, yr))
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
    additional_legs: list[TransactionRecord] | None = None,
    additional_opening_balances: dict[str, Decimal] | None = None,
    settlement_targets: list[dict] | None = None,
    source_evidence_files: list[tuple[EvidenceItem, Path]] | None = None,
    allow_closed_account_trailing: bool = False,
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
        additional_legs=additional_legs,
        additional_opening_balances=additional_opening_balances,
        settlement_targets=settlement_targets,
        allow_closed_account_trailing=allow_closed_account_trailing,
    )
    assert preview["validation"]["ok"], f"Preview failed: {preview['validation']['errors']}"
    op_doc, ev_hashes = build_canonical_approval_document(
        paths,
        tx,
        source_evidence_files=source_evidence_files,
        counterparty_tx=counterparty_tx,
        additional_legs=additional_legs,
        settlement_targets=settlement_targets,
        opening_balance_if_uninitialized=opening_balance,
        counterparty_opening_balance=counterparty_opening,
        additional_opening_balances=additional_opening_balances,
    )
    snap = capture_canonical_state_snapshot(
        paths,
        reg,
        tx,
        counterparty_tx=counterparty_tx,
        additional_legs=additional_legs,
        settlement_targets=settlement_targets,
    )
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
        counterparty_tx=counterparty_tx,
        additional_legs=additional_legs,
        settlement_targets=settlement_targets,
        opening_balance_if_uninitialized=opening_balance,
        counterparty_opening_balance=counterparty_opening,
        additional_opening_balances=additional_opening_balances,
        allow_closed_account_trailing=allow_closed_account_trailing,
    )


def _mk_item(desc: str, cat: str, sub: str, amt: str, *, service_date: str | None = None) -> TransactionItem:
    d = Decimal(amt)
    return TransactionItem(
        description=desc,
        category=cat,
        subcategory=sub,
        pre_tax_price=d,
        tax_amount=Decimal("0.00"),
        tax_mode="exempt",
        final_price=d,
        service_date=service_date,
    )


def test_011_to_018_020_pending_holds_tips_voids_late_capture_autopay_transit_and_replacement_card(tmp_path: Path) -> None:
    """Scenarios 011, 012, 013, 014, 015, 016, 017, 018, 020: Complete two-phase authorization lifecycle."""
    paths, reg, cat = _setup_sandbox(tmp_path)
    acc = reg.get_account("A006")
    assert acc is not None

    # Establish opening balance via a 10.00 purchase (1000.00 -> 990.00)
    seed_tx = TransactionRecord(
        transaction_id="01", account_id="A006", account_display_name=acc.display_name, currency="MYR",
        transaction_type="purchase", title="Coffee", summary_description="Coffee",
        primary_category="Basic Needs", primary_subcategory="Groceries",
        local_date=date(2027, 1, 1), local_time=time(8, 0, 0), country="Malaysia",
        income_cycle="2027-01-01 to 2027-01-31",
        items=[_mk_item("Coffee", "Basic Needs", "Groceries", "10.00")],
        verified_total=Decimal("10.00"), balance_before=Decimal("1000.00"), balance_after=Decimal("990.00"),
        flow_direction="outgoing", is_canonical=True,
    )
    _approve_and_commit(paths, reg, cat, seed_tx, opening_balance=Decimal("1000.00"))

    # Scenario 011: Fuel station 200.00 hold -> smaller 65.00 capture
    h11 = authorize_pending_hold(
        paths, reg, "A006", Decimal("200.00"), hold_id="HOLD-FUEL-011",
        auth_date=date(2027, 1, 2), merchant="Petronas",
    )
    assert h11["ok"] is True
    # Idempotent replay returns existing hold
    assert authorize_pending_hold(
        paths, reg, "A006", Decimal("200.00"), hold_id="HOLD-FUEL-011",
        auth_date=date(2027, 1, 2), merchant="Petronas",
    )["already_exists"] is True
    summ = summarize_pending_holds(paths, reg, account_id="A006", posted_balances={"A006": Decimal("990.00")})
    assert summ["by_account"]["A006"]["active_hold_total"] == "200.00"
    assert summ["by_account"]["A006"]["available_cash_estimate"] == "790.00"

    tx11 = TransactionRecord(
        transaction_id="02", account_id="A006", account_display_name=acc.display_name, currency="MYR",
        transaction_type="purchase", title="Fuel Capture", summary_description="Fuel",
        primary_category="Transportation", primary_subcategory="Fuel",
        local_date=date(2027, 1, 2), local_time=time(10, 0, 0), country="Malaysia",
        income_cycle="2027-01-01 to 2027-01-31",
        items=[_mk_item("Petrol", "Transportation", "Fuel", "65.00")],
        verified_total=Decimal("65.00"), balance_before=Decimal("990.00"), balance_after=Decimal("925.00"),
        flow_direction="outgoing", pending_hold_id="HOLD-FUEL-011", is_canonical=True,
    )
    _approve_and_commit(paths, reg, cat, tx11)
    cap11 = capture_pending_hold(
        paths, reg, "A006", "HOLD-FUEL-011", Decimal("65.00"), transaction_id="02", capture_date=date(2027, 1, 2)
    )
    assert cap11["hold"]["status"] == "CAPTURED"
    assert cap11["hold"]["released_amount"] == "135.00"
    assert cap11["hold"]["remaining_hold_amount"] == "0.00"
    # Replay-safe capture
    assert capture_pending_hold(
        paths, reg, "A006", "HOLD-FUEL-011", Decimal("65.00"), transaction_id="02", capture_date=date(2027, 1, 2)
    )["already_captured"] is True

    # Scenario 012: Restaurant auth 50.00 -> captured 58.00 with confirmed 8.00 tip
    authorize_pending_hold(
        paths, reg, "A006", Decimal("50.00"), hold_id="HOLD-REST-012",
        auth_date=date(2027, 1, 3), merchant="Bistro",
    )
    # Overcapture without confirmed tip MUST fail!
    with pytest.raises(ValueError, match="canonical posted Excel"):
        capture_pending_hold(
            paths, reg, "A006", "HOLD-REST-012", Decimal("58.00"), transaction_id="03", capture_date=date(2027, 1, 3)
        )
    tx12 = TransactionRecord(
        transaction_id="03", account_id="A006", account_display_name=acc.display_name, currency="MYR",
        transaction_type="purchase", title="Bistro Dinner + Tip", summary_description="Dinner with tip",
        primary_category="Dining", primary_subcategory="Restaurants",
        local_date=date(2027, 1, 3), local_time=time(20, 0, 0), country="Malaysia",
        income_cycle="2027-01-01 to 2027-01-31",
        items=[
            _mk_item("Dinner", "Dining", "Restaurants", "50.00"),
            _mk_item("Confirmed Tip", "Dining", "Restaurants", "8.00"),
        ],
        receipt_final_total=Decimal("50.00"),
        tip_amount=Decimal("8.00"),
        bank_deduction=Decimal("58.00"),
        verified_total=Decimal("58.00"), balance_before=Decimal("925.00"), balance_after=Decimal("867.00"),
        flow_direction="outgoing", pending_hold_id="HOLD-REST-012", is_canonical=True,
    )
    _approve_and_commit(paths, reg, cat, tx12)
    cap12 = capture_pending_hold(
        paths, reg, "A006", "HOLD-REST-012", Decimal("58.00"), transaction_id="03",
        capture_date=date(2027, 1, 3), tip_amount=Decimal("8.00"),
    )
    assert cap12["hold"]["status"] == "CAPTURED"

    # Scenario 013: Hotel hold 300.00 expires -> released with ZERO spending or income
    authorize_pending_hold(
        paths, reg, "A006", Decimal("300.00"), hold_id="HOLD-HOTEL-013",
        auth_date=date(2027, 1, 4), expires_on=date(2027, 1, 10), merchant="Grand Hotel",
    )
    exp13 = expire_pending_hold(paths, reg, "A006", "HOLD-HOTEL-013", expired_on=date(2027, 1, 11))
    assert exp13["hold"]["status"] == "EXPIRED"
    assert exp13["released_amount"] == "300.00"

    # Scenario 014: Online order 150.00 -> Ship 1 captures 60.00, Ship 2 captures 40.00, cancel remaining 50.00
    authorize_pending_hold(
        paths, reg, "A006", Decimal("150.00"), hold_id="HOLD-ORD-014",
        auth_date=date(2027, 1, 5), merchant="ShopOnline",
    )
    tx14a = TransactionRecord(
        transaction_id="04", account_id="A006", account_display_name=acc.display_name, currency="MYR",
        transaction_type="purchase", title="Order Shipment 1", summary_description="Ship 1",
        primary_category="Technology", primary_subcategory="Computer Accessories",
        local_date=date(2027, 1, 5), local_time=time(12, 0, 0), country="Malaysia",
        income_cycle="2027-01-01 to 2027-01-31",
        items=[_mk_item("Keyboard", "Technology", "Computer Accessories", "60.00")],
        verified_total=Decimal("60.00"), balance_before=Decimal("867.00"), balance_after=Decimal("807.00"),
        flow_direction="outgoing", pending_hold_id="HOLD-ORD-014", pending_hold_final_capture=False, is_canonical=True,
    )
    _approve_and_commit(paths, reg, cat, tx14a)
    c14a = capture_pending_hold(
        paths, reg, "A006", "HOLD-ORD-014", Decimal("60.00"), transaction_id="04",
        capture_date=date(2027, 1, 5), final_capture=False,
    )
    assert c14a["hold"]["status"] == "PARTIALLY_CAPTURED"
    assert c14a["hold"]["remaining_hold_amount"] == "90.00"

    tx14b = TransactionRecord(
        transaction_id="05", account_id="A006", account_display_name=acc.display_name, currency="MYR",
        transaction_type="purchase", title="Order Shipment 2", summary_description="Ship 2",
        primary_category="Technology", primary_subcategory="Computer Accessories",
        local_date=date(2027, 1, 6), local_time=time(12, 0, 0), country="Malaysia",
        income_cycle="2027-01-01 to 2027-01-31",
        items=[_mk_item("Mouse", "Technology", "Computer Accessories", "40.00")],
        verified_total=Decimal("40.00"), balance_before=Decimal("807.00"), balance_after=Decimal("767.00"),
        flow_direction="outgoing", pending_hold_id="HOLD-ORD-014", pending_hold_final_capture=False, is_canonical=True,
    )
    _approve_and_commit(paths, reg, cat, tx14b)
    capture_pending_hold(
        paths, reg, "A006", "HOLD-ORD-014", Decimal("40.00"), transaction_id="05",
        capture_date=date(2027, 1, 6), final_capture=False,
    )
    rel14 = void_pending_hold(paths, reg, "A006", "HOLD-ORD-014", void_date=date(2027, 1, 7), reason="Item 3 cancelled")
    assert rel14["released_amount"] == "50.00"
    assert rel14["hold"]["status"] == "CAPTURED"
    assert rel14["hold"]["remaining_hold_amount"] == "0.00"

    # Scenario 015: Merchant voids before settlement -> OCR detects void + hold closed with zero posted expense
    void_parsed = parse_evidence_text(
        OCRRawResult(
            source_path=tmp_path / "void.png", engine="test", success=True,
            raw_text="VOIDED TRANSACTION\nStatus: Voided\nMerchant: GadgetCo\nAmount: MYR 80.00",
        )
    )
    assert void_parsed.is_declined is True
    authorize_pending_hold(
        paths, reg, "A006", Decimal("80.00"), hold_id="HOLD-VOID-015",
        auth_date=date(2027, 1, 7), merchant="GadgetCo",
    )
    v15 = void_pending_hold(paths, reg, "A006", "HOLD-VOID-015", void_date=date(2027, 1, 7), reason="Merchant void")
    assert v15["hold"]["status"] == "VOIDED"

    # Scenario 016: Expired hold receives a late capture -> flagged late capture linked to original evidence
    authorize_pending_hold(
        paths, reg, "A006", Decimal("45.00"), hold_id="HOLD-LATE-016",
        auth_date=date(2027, 1, 2), expires_on=date(2027, 1, 5), merchant="SlowMerchant",
        source_evidence_sha256="deadbeef1234",
    )
    expire_pending_hold(paths, reg, "A006", "HOLD-LATE-016", expired_on=date(2027, 1, 6))
    tx16 = TransactionRecord(
        transaction_id="06", account_id="A006", account_display_name=acc.display_name, currency="MYR",
        transaction_type="purchase", title="Late Capture SlowMerchant", summary_description="Late capture",
        primary_category="Technology", primary_subcategory="Hardware",
        local_date=date(2027, 1, 9), local_time=time(14, 0, 0), country="Malaysia",
        income_cycle="2027-01-01 to 2027-01-31",
        items=[_mk_item("Delayed Order", "Technology", "Hardware", "45.00")],
        verified_total=Decimal("45.00"), balance_before=Decimal("767.00"), balance_after=Decimal("722.00"),
        flow_direction="outgoing", pending_hold_id="HOLD-LATE-016", late_capture_flag=True, is_canonical=True,
    )
    _approve_and_commit(paths, reg, cat, tx16)
    cap16 = capture_pending_hold(
        paths, reg, "A006", "HOLD-LATE-016", Decimal("45.00"), transaction_id="06", capture_date=date(2027, 1, 9)
    )
    assert cap16["hold"]["status"] == "LATE_CAPTURED"
    assert cap16["hold"]["late_capture_flagged"] is True
    assert cap16["hold"]["source_evidence_sha256"] == "deadbeef1234"

    # Scenario 017: Failed autopay kept visible, next-day retry succeeds & links back
    fa17 = record_failed_payment_attempt(
        paths, reg, "A006", attempt_id="AUTO-FAIL-017", attempt_date=date(2027, 1, 10),
        amount=Decimal("30.00"), merchant="FiberISP", reason="insufficient_funds", is_autopay=True,
    )
    assert fa17["attempt"]["status"] == "FAILED"
    tx17 = TransactionRecord(
        transaction_id="07", account_id="A006", account_display_name=acc.display_name, currency="MYR",
        transaction_type="subscription_individual", title="FiberISP Retry", summary_description="Autopay retry",
        primary_category="Subscriptions", primary_subcategory="Software",
        local_date=date(2027, 1, 11), local_time=time(9, 0, 0), country="Malaysia",
        income_cycle="2027-01-01 to 2027-01-31",
        items=[_mk_item("Monthly Fiber", "Subscriptions", "Software", "30.00")],
        verified_total=Decimal("30.00"), balance_before=Decimal("722.00"), balance_after=Decimal("692.00"),
        flow_direction="outgoing", is_canonical=True,
    )
    _approve_and_commit(paths, reg, cat, tx17)
    linked17 = link_failed_attempt_to_success(paths, reg, "A006", "AUTO-FAIL-017", "07")
    assert linked17["attempt"]["status"] == "RETRIED_SUCCEEDED"
    assert linked17["attempt"]["linked_success_tx_id"] == "07"

    # Scenario 018: 3 offline transit taps on Jan 12, 13, 14 batched into ONE Jan 16 debit retaining trip dates
    authorize_pending_hold(
        paths, reg, "A006", Decimal("3.50"), hold_id="TAP-1", auth_date=date(2027, 1, 12),
        merchant="Metro Line", hold_kind="transit_tap", service_date=date(2027, 1, 12),
    )
    authorize_pending_hold(
        paths, reg, "A006", Decimal("4.00"), hold_id="TAP-2", auth_date=date(2027, 1, 13),
        merchant="Metro Line", hold_kind="transit_tap", service_date=date(2027, 1, 13),
    )
    authorize_pending_hold(
        paths, reg, "A006", Decimal("2.50"), hold_id="TAP-3", auth_date=date(2027, 1, 14),
        merchant="Metro Line", hold_kind="transit_tap", service_date=date(2027, 1, 14),
    )
    batch18 = prepare_pending_transit_settlement(
        paths, reg, "A006", ["TAP-1", "TAP-2", "TAP-3"],
        category="Transportation", subcategory="Train",
    )
    assert batch18["total_amount"] == "10.00"
    assert [it.service_date for it in batch18["items"]] == ["2027-01-12", "2027-01-13", "2027-01-14"]
    tx18 = TransactionRecord(
        transaction_id="08", account_id="A006", account_display_name=acc.display_name, currency="MYR",
        transaction_type="purchase", title="Batched Transit Rides", summary_description="3 offline rides",
        primary_category="Transportation", primary_subcategory="Train",
        local_date=date(2027, 1, 16), local_time=time(6, 0, 0), country="Malaysia",
        income_cycle="2027-01-01 to 2027-01-31",
        items=batch18["items"],
        verified_total=Decimal("10.00"), balance_before=Decimal("692.00"), balance_after=Decimal("682.00"),
        flow_direction="outgoing", is_canonical=True,
    )
    _approve_and_commit(paths, reg, cat, tx18)
    settled18 = settle_pending_transit_taps(
        paths, reg, "A006", ["TAP-1", "TAP-2", "TAP-3"], transaction_id="08",
        capture_date=date(2027, 1, 16), category="Transportation", subcategory="Train",
    )
    assert all(hold["status"] == "CAPTURED" for hold in settled18["captured_holds"])

    # Scenario 020: Replacement card hold authorized while original hold is still visible
    authorize_pending_hold(
        paths, reg, "A006", Decimal("120.00"), hold_id="HOLD-OLD-020",
        auth_date=date(2027, 1, 17), merchant="Airline", card_last4="1111", is_replacement_card=False,
    )
    authorize_pending_hold(
        paths, reg, "A006", Decimal("120.00"), hold_id="HOLD-NEW-020",
        auth_date=date(2027, 1, 17), merchant="Airline", card_last4="2222",
        is_replacement_card=True, parent_hold_id="HOLD-OLD-020",
    )
    summ20 = summarize_pending_holds(paths, reg, account_id="A006", posted_balances={"A006": Decimal("682.00")})
    assert summ20["by_account"]["A006"]["active_hold_count"] == 2
    assert summ20["by_account"]["A006"]["active_hold_total"] == "240.00"
    assert summ20["by_account"]["A006"]["available_cash_estimate"] == "442.00"

    # Spending check: 10 + 65 + 58 + 60 + 40 + 45 + 30 + 10 = 318.00 MYR (ZERO from expired/void/failed/active holds!)
    ds = load_intelligence_dataset(paths, reg, as_of_date=date(2027, 1, 31))
    sp = analyze_spending(ds)
    assert sp["currencies"]["MYR"]["totals"]["personal_net_spend"] == "318.00"

    full_v = verify_all_canonical_records(paths, reg)
    assert full_v["ok"] is True, f"Verification failed: {full_v}"
    assert full_v["pending_authorizations_verification"]["ok"] is True


def test_019_021_022_024_025_026_027_028_029_030_050_095_refunds_disputes_reversals_store_credit_and_closed_accounts(
    tmp_path: Path,
) -> None:
    """Scenarios 019, 021, 022, 024, 025, 026, 027, 028, 029, 030, 050, 095."""
    paths, reg, cat = _setup_sandbox(tmp_path)
    acc6 = reg.get_account("A006")  # Maybank MYR
    acc7 = reg.get_account("A007")  # Touch 'n Go MYR
    assert acc6 is not None and acc7 is not None

    # Create a Restricted Credit (store credit / gift card) account (Scenario 025 & 026)
    store_acc = reg.add_account(
        institution="MegaStore", account_name="Store Credit", currency="MYR",
        account_type="Restricted Credit", year=2027, approved=True,
    )
    assert store_acc.account_type == "Restricted Credit"

    # Scenario 019: Deposited cheque clears (+500.00), then bounces (-500.00 reversal + -15.00 NSF fee)
    tx_chq = TransactionRecord(
        transaction_id="01", account_id="A006", account_display_name=acc6.display_name, currency="MYR",
        transaction_type="income_additional_allowance", title="Cheque Deposit", summary_description="Cheque #442",
        primary_category="Income", primary_subcategory="Additional Allowance",
        local_date=date(2027, 1, 2), local_time=time(10, 0, 0), country="Malaysia",
        income_cycle="2027-01-01 to 2027-01-31",
        items=[_mk_item("Cheque #442", "Income", "Additional Allowance", "500.00")],
        verified_total=Decimal("500.00"), balance_before=Decimal("1000.00"), balance_after=Decimal("1500.00"),
        flow_direction="incoming", is_canonical=True,
    )
    _approve_and_commit(paths, reg, cat, tx_chq, opening_balance=Decimal("1000.00"))
    tx_bounce = TransactionRecord(
        transaction_id="02", account_id="A006", account_display_name=acc6.display_name, currency="MYR",
        transaction_type="payment_reversal", title="Bounced Cheque Reversal", summary_description="NSF cheque reversal",
        primary_category="Financial Charges", primary_subcategory="Bank Fees",
        local_date=date(2027, 1, 4), local_time=time(11, 0, 0), country="Malaysia",
        income_cycle="2027-01-01 to 2027-01-31",
        items=[_mk_item("Bounced Cheque #442", "Financial Charges", "Bank Fees", "500.00")],
        verified_total=Decimal("500.00"), balance_before=Decimal("1500.00"), balance_after=Decimal("1000.00"),
        flow_direction="outgoing", related_transaction_ids=["01"], is_canonical=True,
    )
    _approve_and_commit(paths, reg, cat, tx_bounce)
    tx_nsf_fee = TransactionRecord(
        transaction_id="03", account_id="A006", account_display_name=acc6.display_name, currency="MYR",
        transaction_type="financial_charge", title="Returned Cheque Fee", summary_description="NSF fee",
        primary_category="Financial Charges", primary_subcategory="Bank Fees",
        local_date=date(2027, 1, 4), local_time=time(11, 0, 5), country="Malaysia",
        income_cycle="2027-01-01 to 2027-01-31",
        items=[_mk_item("NSF Cheque Fee", "Financial Charges", "Bank Fees", "15.00")],
        verified_total=Decimal("15.00"), balance_before=Decimal("1000.00"), balance_after=Decimal("985.00"),
        flow_direction="outgoing", related_transaction_ids=["01", "02"], is_canonical=True,
    )
    _approve_and_commit(paths, reg, cat, tx_nsf_fee)

    # Scenario 021 & 022: Purchase on A006 (USD 20.00 -> MYR 90.00); overseas refund lands on A007 at different FX (MYR 86.00, FX diff -4.00)
    tx_fx_buy = TransactionRecord(
        transaction_id="04", account_id="A006", account_display_name=acc6.display_name, currency="MYR",
        transaction_type="purchase", title="Overseas Widget", summary_description="USD 20 widget",
        primary_category="Technology", primary_subcategory="Electronics",
        local_date=date(2027, 1, 5), local_time=time(10, 0, 0), country="Malaysia",
        income_cycle="2027-01-01 to 2027-01-31",
        items=[_mk_item("Widget", "Technology", "Electronics", "90.00")],
        purchase_currency="USD", purchase_amount=Decimal("20.00"), exchange_rate=Decimal("4.50"),
        verified_total=Decimal("90.00"), balance_before=Decimal("985.00"), balance_after=Decimal("895.00"),
        flow_direction="outgoing", is_canonical=True,
    )
    _approve_and_commit(paths, reg, cat, tx_fx_buy)
    tx_fx_ref = TransactionRecord(
        transaction_id="05", account_id="A007", account_display_name=acc7.display_name, currency="MYR",
        transaction_type="refund_full", title="Overseas Refund (Diff FX & Acct)", summary_description="USD 20 refunded",
        primary_category="Refunds", primary_subcategory="Full Refund",
        local_date=date(2027, 1, 8), local_time=time(10, 0, 0), country="Malaysia",
        income_cycle="2027-01-01 to 2027-01-31",
        items=[_mk_item("Widget Refund", "Refunds", "Full Refund", "86.00")],
        purchase_currency="USD", purchase_amount=Decimal("20.00"), exchange_rate=Decimal("4.30"),
        fx_difference_amount=Decimal("-4.00"), fx_difference_currency="MYR",
        verified_total=Decimal("86.00"), balance_before=Decimal("200.00"), balance_after=Decimal("286.00"),
        flow_direction="incoming", related_transaction_ids=["04"], is_canonical=True,
    )
    _approve_and_commit(paths, reg, cat, tx_fx_ref, opening_balance=Decimal("200.00"))

    # Scenario 024: Cumulative refunds exceeding original purchase (60.00) -> blocked without reason+classification, allowed with them
    tx_orig24 = TransactionRecord(
        transaction_id="06", account_id="A006", account_display_name=acc6.display_name, currency="MYR",
        transaction_type="purchase", title="Shoes", summary_description="Shoes",
        primary_category="Clothing", primary_subcategory="Shoes",
        local_date=date(2027, 1, 9), local_time=time(10, 0, 0), country="Malaysia",
        income_cycle="2027-01-01 to 2027-01-31",
        items=[_mk_item("Shoes", "Clothing", "Shoes", "60.00")],
        verified_total=Decimal("60.00"), balance_before=Decimal("895.00"), balance_after=Decimal("835.00"),
        flow_direction="outgoing", is_canonical=True,
    )
    _approve_and_commit(paths, reg, cat, tx_orig24)
    tx_ref24a = TransactionRecord(
        transaction_id="07", account_id="A006", account_display_name=acc6.display_name, currency="MYR",
        transaction_type="refund_partial", title="Shoes Refund 1", summary_description="Ref 1",
        primary_category="Refunds", primary_subcategory="Partial Refund",
        local_date=date(2027, 1, 10), local_time=time(10, 0, 0), country="Malaysia",
        income_cycle="2027-01-01 to 2027-01-31",
        items=[_mk_item("Shoes Refund 1", "Refunds", "Partial Refund", "40.00")],
        verified_total=Decimal("40.00"), balance_before=Decimal("835.00"), balance_after=Decimal("875.00"),
        flow_direction="incoming", related_transaction_ids=["06"], is_canonical=True,
    )
    _approve_and_commit(paths, reg, cat, tx_ref24a)
    tx_ref24b_bad = TransactionRecord(
        transaction_id="08", account_id="A006", account_display_name=acc6.display_name, currency="MYR",
        transaction_type="refund_partial", title="Shoes Refund 2 (Excess)", summary_description="Ref 2",
        primary_category="Refunds", primary_subcategory="Partial Refund",
        local_date=date(2027, 1, 11), local_time=time(10, 0, 0), country="Malaysia",
        income_cycle="2027-01-01 to 2027-01-31",
        items=[_mk_item("Shoes Refund 2", "Refunds", "Partial Refund", "30.00")],
        verified_total=Decimal("30.00"), balance_before=Decimal("875.00"), balance_after=Decimal("905.00"),
        flow_direction="incoming", related_transaction_ids=["06"], is_canonical=True,
    )
    prev_bad24 = build_accounting_preview(paths, reg, cat, tx_ref24b_bad)
    assert prev_bad24["validation"]["ok"] is False
    assert any("EXCESS REFUND" in e for e in prev_bad24["validation"]["errors"])
    tx_ref24b_bad.excess_refund_reason = "Merchant goodwill compensation 10.00 MYR"
    tx_ref24b_bad.excess_refund_classification = "merchant_goodwill_credit"
    _approve_and_commit(paths, reg, cat, tx_ref24b_bad)

    # Scenario 025: Store credit issued into Restricted Credit account -> excluded from spendable cash!
    tx_sc = TransactionRecord(
        transaction_id="09", account_id=store_acc.account_id, account_display_name=store_acc.display_name, currency="MYR",
        transaction_type="refund_full", title="Store Credit Issued", summary_description="MegaStore voucher",
        primary_category="Refunds", primary_subcategory="Full Refund",
        local_date=date(2027, 1, 12), local_time=time(10, 0, 0), country="Malaysia",
        income_cycle="2027-01-01 to 2027-01-31",
        items=[_mk_item("Store Credit", "Refunds", "Full Refund", "50.00")],
        verified_total=Decimal("50.00"), balance_before=Decimal("0.00"), balance_after=Decimal("50.00"),
        flow_direction="incoming", is_canonical=True,
    )
    _approve_and_commit(paths, reg, cat, tx_sc, opening_balance=Decimal("0.00"))

    # Scenario 026: Split-tender purchase (A006 70.00 + Store Credit 30.00 = 100.00) & split-tender refund back to both!
    tx26_bank = TransactionRecord(
        transaction_id="10", account_id="A006", account_display_name=acc6.display_name, currency="MYR",
        transaction_type="purchase", title="Split-Tender Jacket", summary_description="Bank portion",
        primary_category="Clothing", primary_subcategory="Shirts",
        local_date=date(2027, 1, 13), local_time=time(12, 0, 0), country="Malaysia",
        income_cycle="2027-01-01 to 2027-01-31",
        items=[_mk_item("Jacket (Bank Portion)", "Clothing", "Shirts", "70.00")],
        verified_total=Decimal("70.00"), balance_before=Decimal("905.00"), balance_after=Decimal("835.00"),
        flow_direction="outgoing", event_leg_count=2, event_leg_role="payment",
        event_account_ids=sorted(["A006", store_acc.account_id]), is_canonical=True,
    )
    tx26_gc = TransactionRecord(
        transaction_id="10", account_id=store_acc.account_id, account_display_name=store_acc.display_name, currency="MYR",
        transaction_type="purchase", title="Split-Tender Jacket", summary_description="Store Credit portion",
        primary_category="Clothing", primary_subcategory="Shirts",
        local_date=date(2027, 1, 13), local_time=time(12, 0, 0), country="Malaysia",
        income_cycle="2027-01-01 to 2027-01-31",
        items=[_mk_item("Jacket (Store Credit Portion)", "Clothing", "Shirts", "30.00")],
        verified_total=Decimal("30.00"), balance_before=Decimal("50.00"), balance_after=Decimal("20.00"),
        flow_direction="outgoing", event_leg_count=2, event_leg_role="payment",
        event_account_ids=sorted(["A006", store_acc.account_id]), is_canonical=True,
    )
    _approve_and_commit(paths, reg, cat, tx26_bank, additional_legs=[tx26_gc])

    tx26r_bank = TransactionRecord(
        transaction_id="11", account_id="A006", account_display_name=acc6.display_name, currency="MYR",
        transaction_type="refund_full", title="Split-Tender Refund", summary_description="Bank portion refunded",
        primary_category="Refunds", primary_subcategory="Full Refund",
        local_date=date(2027, 1, 14), local_time=time(12, 0, 0), country="Malaysia",
        income_cycle="2027-01-01 to 2027-01-31",
        items=[_mk_item("Jacket Refund (Bank)", "Refunds", "Full Refund", "70.00")],
        verified_total=Decimal("70.00"), balance_before=Decimal("835.00"), balance_after=Decimal("905.00"),
        flow_direction="incoming", event_leg_count=2, event_leg_role="refund",
        event_account_ids=sorted(["A006", store_acc.account_id]), related_transaction_ids=["10"], is_canonical=True,
    )
    tx26r_gc = TransactionRecord(
        transaction_id="11", account_id=store_acc.account_id, account_display_name=store_acc.display_name, currency="MYR",
        transaction_type="refund_full", title="Split-Tender Refund", summary_description="Store credit restored",
        primary_category="Refunds", primary_subcategory="Full Refund",
        local_date=date(2027, 1, 14), local_time=time(12, 0, 0), country="Malaysia",
        income_cycle="2027-01-01 to 2027-01-31",
        items=[_mk_item("Jacket Refund (Store Credit)", "Refunds", "Full Refund", "30.00")],
        verified_total=Decimal("30.00"), balance_before=Decimal("20.00"), balance_after=Decimal("50.00"),
        flow_direction="incoming", event_leg_count=2, event_leg_role="refund",
        event_account_ids=sorted(["A006", store_acc.account_id]), related_transaction_ids=["10"], is_canonical=True,
    )
    _approve_and_commit(paths, reg, cat, tx26r_bank, additional_legs=[tx26r_gc])

    # Scenario 027 & 028: Disputed purchase (100.00), provisional chargeback credit (+100.00) -> withdrawn (-100.00) -> partial win (+60.00, 40.00 written off)
    ob_cb = ObligationRecord(
        obligation_id="OB-12-01", obligation_type="chargeback_claim", counterparty="DisputedShop",
        currency="MYR", original_amount=Decimal("100.00"),
    )
    tx_disp = TransactionRecord(
        transaction_id="12", account_id="A006", account_display_name=acc6.display_name, currency="MYR",
        transaction_type="purchase", title="Disputed Order", summary_description="Disputed order",
        primary_category="Technology", primary_subcategory="Hardware",
        local_date=date(2027, 1, 15), local_time=time(10, 0, 0), country="Malaysia",
        income_cycle="2027-01-01 to 2027-01-31",
        items=[_mk_item("Disputed Goods", "Technology", "Hardware", "100.00")],
        verified_total=Decimal("100.00"), balance_before=Decimal("905.00"), balance_after=Decimal("805.00"),
        flow_direction="outgoing", obligations=[ob_cb], is_canonical=True,
    )
    _approve_and_commit(paths, reg, cat, tx_disp)

    # Provisional credit granted (+100.00)
    tx_prov = TransactionRecord(
        transaction_id="13", account_id="A006", account_display_name=acc6.display_name, currency="MYR",
        transaction_type="refund_full", title="Provisional Chargeback Credit", summary_description="Provisional credit",
        primary_category="Refunds", primary_subcategory="Full Refund",
        local_date=date(2027, 1, 16), local_time=time(10, 0, 0), country="Malaysia",
        income_cycle="2027-01-01 to 2027-01-31",
        items=[_mk_item("Provisional Credit", "Refunds", "Full Refund", "100.00")],
        verified_total=Decimal("100.00"), balance_before=Decimal("805.00"), balance_after=Decimal("905.00"),
        flow_direction="incoming", related_transaction_ids=["12"], is_canonical=True,
    )
    _approve_and_commit(
        paths, reg, cat, tx_prov,
        settlement_targets=[{"original_tx_id": "12", "obligation_id": "OB-12-01", "amount": "100.00"}],
    )
    # Provisional credit withdrawn (-100.00) -> reopens OB-12-01 via reversal!
    tx_claw = TransactionRecord(
        transaction_id="14", account_id="A006", account_display_name=acc6.display_name, currency="MYR",
        transaction_type="payment_reversal", title="Provisional Credit Withdrawn", summary_description="Chargeback clawback",
        primary_category="Financial Charges", primary_subcategory="Bank Fees",
        local_date=date(2027, 1, 17), local_time=time(10, 0, 0), country="Malaysia",
        income_cycle="2027-01-01 to 2027-01-31",
        items=[_mk_item("Provisional Credit Reversal", "Financial Charges", "Bank Fees", "100.00")],
        verified_total=Decimal("100.00"), balance_before=Decimal("905.00"), balance_after=Decimal("805.00"),
        flow_direction="outgoing", related_transaction_ids=["12", "13"], is_canonical=True,
    )
    _approve_and_commit(
        paths, reg, cat, tx_claw,
        settlement_targets=[{"original_tx_id": "12", "obligation_id": "OB-12-01", "amount": "100.00", "is_reversal": True}],
    )
    # Partial chargeback win (+60.00 settled, 40.00 lost/written off -> 40.00 confirmed remaining cost!)
    tx_cb_win = TransactionRecord(
        transaction_id="15", account_id="A006", account_display_name=acc6.display_name, currency="MYR",
        transaction_type="refund_partial", title="Partial Chargeback Win", summary_description="Won 60 of 100",
        primary_category="Refunds", primary_subcategory="Partial Refund",
        local_date=date(2027, 1, 18), local_time=time(10, 0, 0), country="Malaysia",
        income_cycle="2027-01-01 to 2027-01-31",
        items=[_mk_item("Chargeback Won Portion", "Refunds", "Partial Refund", "60.00")],
        verified_total=Decimal("60.00"), balance_before=Decimal("805.00"), balance_after=Decimal("865.00"),
        flow_direction="incoming", related_transaction_ids=["12"], is_canonical=True,
    )
    _approve_and_commit(
        paths, reg, cat, tx_cb_win,
        settlement_targets=[
            {"original_tx_id": "12", "obligation_id": "OB-12-01", "amount": "60.00"},
            {"original_tx_id": "12", "obligation_id": "OB-12-01", "amount": "40.00", "is_write_off": True},
        ],
    )

    # Scenario 029: Purchase (25.00), expected refund denied by merchant, then issued weeks later -> denial preserved & later credit accepted once!
    tx_orig29 = TransactionRecord(
        transaction_id="16", account_id="A006", account_display_name=acc6.display_name, currency="MYR",
        transaction_type="purchase", title="FickleStore Item", summary_description="Item for return",
        primary_category="Clothing", primary_subcategory="Accessories",
        local_date=date(2027, 1, 18), local_time=time(15, 0, 0), country="Malaysia",
        income_cycle="2027-01-01 to 2027-01-31",
        items=[_mk_item("Belt", "Clothing", "Accessories", "25.00")],
        verified_total=Decimal("25.00"), balance_before=Decimal("865.00"), balance_after=Decimal("840.00"),
        flow_direction="outgoing", is_canonical=True,
    )
    _approve_and_commit(paths, reg, cat, tx_orig29)
    ob_rp = ObligationRecord(
        obligation_id="OB-17-01", obligation_type="refund_pending", counterparty="FickleStore",
        currency="MYR", original_amount=Decimal("25.00"),
    )
    tx_rp = TransactionRecord(
        transaction_id="17", account_id="A006", account_display_name=acc6.display_name, currency="MYR",
        transaction_type="refund_pending", title="Expected Refund", summary_description="Pending refund",
        primary_category="Refunds", primary_subcategory="Pending Refund",
        local_date=date(2027, 1, 19), local_time=time(10, 0, 0), country="Malaysia",
        income_cycle="2027-01-01 to 2027-01-31",
        items=[_mk_item("Expected Refund", "Refunds", "Pending Refund", "25.00")],
        verified_total=Decimal("25.00"), balance_before=Decimal("840.00"), balance_after=Decimal("840.00"),
        flow_direction="non_monetary", related_transaction_ids=["16"], obligations=[ob_rp], is_canonical=True,
    )
    _approve_and_commit(paths, reg, cat, tx_rp)
    tx_deny = TransactionRecord(
        transaction_id="18", account_id="A006", account_display_name=acc6.display_name, currency="MYR",
        transaction_type="other", title="Merchant Denied Refund", summary_description="Denial notice",
        primary_category="Refunds", primary_subcategory="Pending Refund",
        local_date=date(2027, 1, 20), local_time=time(10, 0, 0), country="Malaysia",
        income_cycle="2027-01-01 to 2027-01-31",
        items=[_mk_item("Denial Record", "Refunds", "Pending Refund", "25.00")],
        verified_total=Decimal("25.00"), balance_before=Decimal("840.00"), balance_after=Decimal("840.00"),
        flow_direction="non_monetary", related_transaction_ids=["16", "17"], is_canonical=True,
    )
    _approve_and_commit(
        paths, reg, cat, tx_deny,
        settlement_targets=[{"original_tx_id": "17", "obligation_id": "OB-17-01", "amount": "25.00", "is_denial": True}],
    )
    # Weeks later merchant issues the 25.00 refund -> accepted ONCE and transitions DENIED -> RESOLVED!
    tx_later_ref = TransactionRecord(
        transaction_id="19", account_id="A006", account_display_name=acc6.display_name, currency="MYR",
        transaction_type="refund_full", title="Delayed Refund Received", summary_description="Merchant reconsidered",
        primary_category="Refunds", primary_subcategory="Full Refund",
        local_date=date(2027, 1, 25), local_time=time(10, 0, 0), country="Malaysia",
        income_cycle="2027-01-01 to 2027-01-31",
        items=[_mk_item("Late Refund", "Refunds", "Full Refund", "25.00")],
        verified_total=Decimal("25.00"), balance_before=Decimal("840.00"), balance_after=Decimal("865.00"),
        flow_direction="incoming", related_transaction_ids=["16", "17"], is_canonical=True,
    )
    _approve_and_commit(
        paths, reg, cat, tx_later_ref,
        settlement_targets=[{"original_tx_id": "17", "obligation_id": "OB-17-01", "amount": "25.00"}],
    )

    # Scenario 030: Combined refund (55.00) spanning TWO original purchases (Tx 20: 35.00 + Tx 21: 40.00 -> refund 35.00 + 20.00)
    tx_p1 = TransactionRecord(
        transaction_id="20", account_id="A006", account_display_name=acc6.display_name, currency="MYR",
        transaction_type="purchase", title="Order A", summary_description="Order A",
        primary_category="Clothing", primary_subcategory="Shirts",
        local_date=date(2027, 1, 26), local_time=time(10, 0, 0), country="Malaysia",
        income_cycle="2027-01-01 to 2027-01-31",
        items=[_mk_item("Shirt A", "Clothing", "Shirts", "35.00")],
        verified_total=Decimal("35.00"), balance_before=Decimal("865.00"), balance_after=Decimal("830.00"),
        flow_direction="outgoing", is_canonical=True,
    )
    tx_p2 = TransactionRecord(
        transaction_id="21", account_id="A006", account_display_name=acc6.display_name, currency="MYR",
        transaction_type="purchase", title="Order B", summary_description="Order B",
        primary_category="Clothing", primary_subcategory="Trousers",
        local_date=date(2027, 1, 26), local_time=time(11, 0, 0), country="Malaysia",
        income_cycle="2027-01-01 to 2027-01-31",
        items=[_mk_item("Pants B", "Clothing", "Trousers", "40.00")],
        verified_total=Decimal("40.00"), balance_before=Decimal("830.00"), balance_after=Decimal("790.00"),
        flow_direction="outgoing", is_canonical=True,
    )
    _approve_and_commit(paths, reg, cat, tx_p1)
    _approve_and_commit(paths, reg, cat, tx_p2)
    tx_comb_ref = TransactionRecord(
        transaction_id="22", account_id="A006", account_display_name=acc6.display_name, currency="MYR",
        transaction_type="refund_partial", title="Combined Return A+B", summary_description="Combined return",
        primary_category="Refunds", primary_subcategory="Partial Refund",
        local_date=date(2027, 1, 27), local_time=time(10, 0, 0), country="Malaysia",
        income_cycle="2027-01-01 to 2027-01-31",
        items=[_mk_item("Returned A+B", "Refunds", "Partial Refund", "55.00")],
        verified_total=Decimal("55.00"), balance_before=Decimal("790.00"), balance_after=Decimal("845.00"),
        flow_direction="incoming", related_transaction_ids=["20", "21"],
        refund_allocations=[{"tx_id": "20", "amount": "35.00"}, {"tx_id": "21", "amount": "20.00"}],
        is_canonical=True,
    )
    _approve_and_commit(paths, reg, cat, tx_comb_ref)

    # Scenario 050 & 095:
    # 050: Purchase on A007 (20.00) + open refund_pending claim preserved across closing A007, then refunded to A006!
    tx_a7_buy = TransactionRecord(
        transaction_id="23", account_id="A007", account_display_name=acc7.display_name, currency="MYR",
        transaction_type="purchase", title="Pre-Closure Card Purchase", summary_description="Returned item",
        primary_category="Clothing", primary_subcategory="Accessories",
        local_date=date(2027, 1, 27), local_time=time(12, 0, 0), country="Malaysia",
        income_cycle="2027-01-01 to 2027-01-31",
        items=[_mk_item("Returned Scarf", "Clothing", "Accessories", "20.00")],
        verified_total=Decimal("20.00"), balance_before=Decimal("286.00"), balance_after=Decimal("266.00"),
        flow_direction="outgoing", is_canonical=True,
    )
    _approve_and_commit(paths, reg, cat, tx_a7_buy)
    ob_50 = ObligationRecord(
        obligation_id="OB-24-01", obligation_type="refund_pending", counterparty="CardShop",
        currency="MYR", original_amount=Decimal("20.00"),
    )
    tx_a7_rp = TransactionRecord(
        transaction_id="24", account_id="A007", account_display_name=acc7.display_name, currency="MYR",
        transaction_type="refund_pending", title="Refund Claim Before Card Closure", summary_description="Expected refund",
        primary_category="Refunds", primary_subcategory="Pending Refund",
        local_date=date(2027, 1, 27), local_time=time(15, 0, 0), country="Malaysia",
        income_cycle="2027-01-01 to 2027-01-31",
        items=[_mk_item("Pending Scarf Refund", "Refunds", "Pending Refund", "20.00")],
        verified_total=Decimal("20.00"), balance_before=Decimal("266.00"), balance_after=Decimal("266.00"),
        flow_direction="non_monetary", related_transaction_ids=["23"], obligations=[ob_50], is_canonical=True,
    )
    _approve_and_commit(paths, reg, cat, tx_a7_rp)
    # Zero out A007 (266.00 -> A006) before closing it cleanly with allow_open_obligations=True
    tx_close_out = TransactionRecord(
        transaction_id="25", account_id="A007", account_display_name=acc7.display_name, currency="MYR",
        transaction_type="internal_transfer", title="Closing Transfer A007 -> A006", summary_description="Close A007",
        primary_category="Transfers", primary_subcategory="Internal Transfer",
        local_date=date(2027, 1, 28), local_time=time(9, 0, 0), country="Malaysia",
        income_cycle="2027-01-01 to 2027-01-31",
        items=[_mk_item("Closing Balance Transfer", "Transfers", "Internal Transfer", "266.00")],
        verified_total=Decimal("266.00"), balance_before=Decimal("266.00"), balance_after=Decimal("0.00"),
        flow_direction="outgoing", counterparty_account_id="A006", counterparty_account_display=acc6.display_name,
        counterparty_currency="MYR", counterparty_amount=Decimal("266.00"), is_canonical=True,
    )
    tx_close_in = TransactionRecord(
        transaction_id="25", account_id="A006", account_display_name=acc6.display_name, currency="MYR",
        transaction_type="internal_transfer", title="Closing Transfer A007 -> A006", summary_description="Close A007",
        primary_category="Transfers", primary_subcategory="Internal Transfer",
        local_date=date(2027, 1, 28), local_time=time(9, 0, 0), country="Malaysia",
        income_cycle="2027-01-01 to 2027-01-31",
        items=[_mk_item("Closing Balance Transfer", "Transfers", "Internal Transfer", "266.00")],
        verified_total=Decimal("266.00"), balance_before=Decimal("845.00"), balance_after=Decimal("1111.00"),
        flow_direction="incoming", counterparty_account_id="A007", counterparty_account_display=acc7.display_name,
        counterparty_currency="MYR", counterparty_amount=Decimal("266.00"), is_canonical=True,
    )
    _approve_and_commit(paths, reg, cat, tx_close_out, counterparty_tx=tx_close_in)
    reg.close_account("A007", closing_date="2027-01-28", approved=True, allow_open_obligations=True)

    # 050: Refund for closed A007 claim lands in active A006 and resolves OB-24-01 on closed A007!
    tx_post_close_ref = TransactionRecord(
        transaction_id="26", account_id="A006", account_display_name=acc6.display_name, currency="MYR",
        transaction_type="refund_full", title="Post-Closure Card Refund to Bank", summary_description="CardShop refund",
        primary_category="Refunds", primary_subcategory="Full Refund",
        local_date=date(2027, 1, 29), local_time=time(8, 0, 0), country="Malaysia",
        income_cycle="2027-01-01 to 2027-01-31",
        items=[_mk_item("Scarf Refund", "Refunds", "Full Refund", "20.00")],
        verified_total=Decimal("20.00"), balance_before=Decimal("1111.00"), balance_after=Decimal("1131.00"),
        flow_direction="incoming", related_transaction_ids=["23", "24"], is_canonical=True,
    )
    _approve_and_commit(
        paths, reg, cat, tx_post_close_ref,
        settlement_targets=[{"original_tx_id": "24", "obligation_id": "OB-24-01", "amount": "20.00"}],
    )

    # 095: Trailing interest directly on closed A007 -> ordinary post rejected; explicit closed-account workflow succeeds!
    tx_closed_trail = TransactionRecord(
        transaction_id="27", account_id="A007", account_display_name=acc7.display_name, currency="MYR",
        transaction_type="income_additional_allowance", title="Trailing Interest on Closed Account",
        summary_description="Trailing interest",
        primary_category="Income", primary_subcategory="Additional Allowance",
        local_date=date(2027, 1, 29), local_time=time(9, 0, 0), country="Malaysia",
        income_cycle="2027-01-01 to 2027-01-31",
        items=[_mk_item("Trailing Interest", "Income", "Additional Allowance", "1.25")],
        verified_total=Decimal("1.25"), balance_before=Decimal("0.00"), balance_after=Decimal("1.25"),
        flow_direction="incoming", is_canonical=True,
    )
    # Without explicit closed-account workflow flag -> rejected!
    assert build_accounting_preview(paths, reg, cat, tx_closed_trail)["validation"]["ok"] is False
    # With explicit closed-account workflow flag -> committed cleanly while preserving Closed status & closing_date!
    _approve_and_commit(paths, reg, cat, tx_closed_trail, allow_closed_account_trailing=True)
    acc7_after = reg.get_account("A007")
    assert acc7_after is not None and acc7_after.status == "Closed" and acc7_after.closing_date == "2027-01-28"

    # Verify intelligence invariants across ALL scenarios above:
    ds = load_intelligence_dataset(paths, reg, as_of_date=date(2027, 1, 31))
    # 025: Store Credit (50.00 MYR) MUST NOT inflate spendable bank/cash!
    snap = ds.currency_balance_snapshot()
    assert snap["MYR"]["restricted_credit_balance"] == Decimal("50.00")
    assert snap["MYR"]["bank_and_ewallet_balance"] == Decimal("1131.00")  # Only active A006 (A007 closed, Store Credit restricted)
    # 022 & 024 & 027 & 028 & 029 & 030 & 050: Verify spending disclosures, provisional credit reversal, denial+later refund, & multi-purchase refund allocation!
    sp = analyze_spending(ds)
    assert sp["currencies"]["MYR"]["totals"]["excess_refunds_disclosed"] == "10.00"
    assert sp["currencies"]["MYR"]["totals"]["fx_refund_difference_total"] == "-4.00"
    from accounting_core.intelligence.dataset import classify_tx_spending
    # Verify Tx 12 (disputed 100.00 -> +100 provisional -> -100 clawback -> +60 partial win) leaves 40.00 confirmed personal spend!
    tx12_ent = next(e for e in ds.canonical_entries if e.tx.transaction_id == "12")
    eff12 = classify_tx_spending(tx12_ent.tx, refunds_by_original_tx=ds.refunds_by_original_tx, as_of_date=date(2027, 1, 31))
    assert eff12.personal_net_spend == Decimal("40.00")
    # Verify Tx 16 (25.00 -> denied -> later refunded 25.00) has 0.00 net spend AND OB-17-01 preserves denial + RESOLVED!
    tx16_ent = next(e for e in ds.canonical_entries if e.tx.transaction_id == "16")
    assert classify_tx_spending(tx16_ent.tx, refunds_by_original_tx=ds.refunds_by_original_tx, as_of_date=date(2027, 1, 31)).personal_net_spend == Decimal("0.00")
    # Verify Tx 23 (pre-closure 20.00 on A007 -> post-closure refund to A006) has 0.00 net spend & OB-24-01 RESOLVED!
    tx23_ent = next(e for e in ds.canonical_entries if e.tx.transaction_id == "23")
    assert classify_tx_spending(tx23_ent.tx, refunds_by_original_tx=ds.refunds_by_original_tx, as_of_date=date(2027, 1, 31)).personal_net_spend == Decimal("0.00")
    debts_b2 = analyze_debts(ds)
    ob17 = next(o for o in debts_b2["currencies"]["MYR"]["obligations"] if o["obligation_id"] == "OB-17-01")
    assert ob17["status"] == "RESOLVED"
    assert any(a["event_type"] == "denial" for a in ob17["adjustment_history"])
    ob24 = next(o for o in debts_b2["currencies"]["MYR"]["obligations"] if o["obligation_id"] == "OB-24-01")
    assert ob24["status"] == "RESOLVED"
    # Verify Tx 20 (35.00 - 35.00 = 0.00) and Tx 21 (40.00 - 20.00 = 20.00) from combined refund Tx 22 (Scenario 030)!
    tx20_ent = next(e for e in ds.canonical_entries if e.tx.transaction_id == "20")
    tx21_ent = next(e for e in ds.canonical_entries if e.tx.transaction_id == "21")
    assert classify_tx_spending(tx20_ent.tx, refunds_by_original_tx=ds.refunds_by_original_tx, as_of_date=date(2027, 1, 31)).personal_net_spend == Decimal("0.00")
    assert classify_tx_spending(tx21_ent.tx, refunds_by_original_tx=ds.refunds_by_original_tx, as_of_date=date(2027, 1, 31)).personal_net_spend == Decimal("20.00")

    full_v = verify_all_canonical_records(paths, reg)
    assert full_v["ok"] is True, f"Full verify failed: {full_v}"


def test_031_032_033_035_036_037_038_039_040_transfers_fx_remittances_and_recovery_claims(tmp_path: Path) -> None:
    """Scenarios 031, 032, 033, 035, 036, 037, 038, 039, 040."""
    paths, reg, cat = _setup_sandbox(tmp_path, canonical_start="2026-12-01", years=(2026, 2027))
    acc_sar = reg.get_account("A001")  # SAR
    acc_myr = reg.get_account("A006")  # MYR
    acc_tng = reg.get_account("A007")  # MYR
    acc_pkr = reg.get_account("A005")  # PKR
    assert acc_sar and acc_myr and acc_tng and acc_pkr

    # Scenario 031 & 032: Transfer sent Dec 30 2026 (200.00 MYR), arrives in Jan 2027 in 2 installments (120 + 60 = 180, shortfall 20 open!)
    ob_mit = ObligationRecord(
        obligation_id="OB-01-01", obligation_type="money_in_transit", counterparty="Own Transfer Bridge",
        currency="MYR", original_amount=Decimal("200.00"),
    )
    tx_mit_out = TransactionRecord(
        transaction_id="01", account_id="A006", account_display_name=acc_myr.display_name, currency="MYR",
        transaction_type="money_in_transit_sent", title="Year-End Transfer Out", summary_description="Cross-year transit",
        primary_category="Transfers", primary_subcategory="Money in Transit",
        local_date=date(2026, 12, 30), local_time=time(22, 0, 0), country="Malaysia",
        income_cycle="2026-12-01 to 2026-12-31",
        items=[_mk_item("In-Transit Principal", "Transfers", "Money in Transit", "200.00")],
        verified_total=Decimal("200.00"), balance_before=Decimal("1000.00"), balance_after=Decimal("800.00"),
        flow_direction="outgoing", obligations=[ob_mit], is_canonical=True,
    )
    _approve_and_commit(paths, reg, cat, tx_mit_out, opening_balance=Decimal("1000.00"))

    # As of Dec 31 2026 -> 200.00 MYR visible in transit across year boundary!
    ds_dec = load_intelligence_dataset(paths, reg, as_of_date=date(2026, 12, 31))
    debts_dec = analyze_debts(ds_dec)
    assert debts_dec["currencies"]["MYR"]["summary"]["owed_to_owner_open"] == "200.00"

    # Two partial arrivals in Jan 2027 (120 + 60 = 180 -> 20.00 shortfall stays open!)
    tx_arr1 = TransactionRecord(
        transaction_id="02", account_id="A007", account_display_name=acc_tng.display_name, currency="MYR",
        transaction_type="money_in_transit_received", title="Arrival 1", summary_description="Installment 1",
        primary_category="Transfers", primary_subcategory="Money in Transit",
        local_date=date(2027, 1, 2), local_time=time(9, 0, 0), country="Malaysia",
        income_cycle="2027-01-01 to 2027-01-31",
        items=[_mk_item("Arrival 1", "Transfers", "Money in Transit", "120.00")],
        verified_total=Decimal("120.00"), balance_before=Decimal("0.00"), balance_after=Decimal("120.00"),
        flow_direction="incoming", related_transaction_ids=["01"], is_canonical=True,
    )
    _approve_and_commit(
        paths, reg, cat, tx_arr1, opening_balance=Decimal("0.00"),
        settlement_targets=[{"original_tx_id": "01", "obligation_id": "OB-01-01", "amount": "120.00"}],
    )
    tx_arr2 = TransactionRecord(
        transaction_id="03", account_id="A007", account_display_name=acc_tng.display_name, currency="MYR",
        transaction_type="money_in_transit_received", title="Arrival 2", summary_description="Installment 2",
        primary_category="Transfers", primary_subcategory="Money in Transit",
        local_date=date(2027, 1, 3), local_time=time(9, 0, 0), country="Malaysia",
        income_cycle="2027-01-01 to 2027-01-31",
        items=[_mk_item("Arrival 2", "Transfers", "Money in Transit", "60.00")],
        verified_total=Decimal("60.00"), balance_before=Decimal("120.00"), balance_after=Decimal("180.00"),
        flow_direction="incoming", related_transaction_ids=["01"], is_canonical=True,
    )
    _approve_and_commit(
        paths, reg, cat, tx_arr2,
        settlement_targets=[{"original_tx_id": "01", "obligation_id": "OB-01-01", "amount": "60.00"}],
    )
    ds_jan3 = load_intelligence_dataset(paths, reg, as_of_date=date(2027, 1, 3))
    assert analyze_debts(ds_jan3)["currencies"]["MYR"]["summary"]["owed_to_owner_open"] == "20.00"

    # Scenario 033: Rejected remittance (100.00 sent, 85.00 returned, 15.00 retained intermediary fee classified as spend!)
    ob_rem = ObligationRecord(
        obligation_id="OB-04-01", obligation_type="money_in_transit", counterparty="IntermediaryWire",
        currency="MYR", original_amount=Decimal("100.00"),
    )
    tx_rem_out = TransactionRecord(
        transaction_id="04", account_id="A006", account_display_name=acc_myr.display_name, currency="MYR",
        transaction_type="money_in_transit_sent", title="Remittance Out", summary_description="Remittance",
        primary_category="Transfers", primary_subcategory="Money in Transit",
        local_date=date(2027, 1, 4), local_time=time(10, 0, 0), country="Malaysia",
        income_cycle="2027-01-01 to 2027-01-31",
        items=[_mk_item("Remittance Principal", "Transfers", "Money in Transit", "100.00")],
        verified_total=Decimal("100.00"), balance_before=Decimal("800.00"), balance_after=Decimal("700.00"),
        flow_direction="outgoing", obligations=[ob_rem], is_canonical=True,
    )
    _approve_and_commit(paths, reg, cat, tx_rem_out)
    tx_rem_ret = TransactionRecord(
        transaction_id="05", account_id="A006", account_display_name=acc_myr.display_name, currency="MYR",
        transaction_type="money_in_transit_received", title="Rejected Remittance Return",
        summary_description="85 returned, 15 intermediary fee retained",
        primary_category="Transfers", primary_subcategory="Money in Transit",
        local_date=date(2027, 1, 5), local_time=time(10, 0, 0), country="Malaysia",
        income_cycle="2027-01-01 to 2027-01-31",
        items=[_mk_item("Returned Principal", "Transfers", "Money in Transit", "85.00")],
        verified_total=Decimal("85.00"), balance_before=Decimal("700.00"), balance_after=Decimal("785.00"),
        flow_direction="incoming", related_transaction_ids=["04"], is_canonical=True,
    )
    _approve_and_commit(
        paths, reg, cat, tx_rem_ret,
        settlement_targets=[
            {"original_tx_id": "04", "obligation_id": "OB-04-01", "amount": "85.00"},
            {"original_tx_id": "04", "obligation_id": "OB-04-01", "amount": "15.00", "is_write_off": True},
        ],
    )
    tx_rem_fee = TransactionRecord(
        transaction_id="06", account_id="A006", account_display_name=acc_myr.display_name, currency="MYR",
        transaction_type="financial_charge", title="Retained Intermediary Wire Fee",
        summary_description="Fee withheld from rejected remittance",
        primary_category="Financial Charges", primary_subcategory="Bank Fees",
        local_date=date(2027, 1, 5), local_time=time(10, 0, 5), country="Malaysia",
        income_cycle="2027-01-01 to 2027-01-31",
        items=[_mk_item("Intermediary Fee Retained", "Financial Charges", "Bank Fees", "15.00")],
        verified_total=Decimal("15.00"), balance_before=Decimal("785.00"), balance_after=Decimal("785.00"),
        flow_direction="non_monetary", related_transaction_ids=["04", "05"], is_canonical=True,
    )
    _approve_and_commit(paths, reg, cat, tx_rem_fee)

    # Scenario 035: One FX instruction (A001 SAR 200.00) delivers BOTH MYR (100 SAR -> 120 MYR) and PKR (100 SAR -> 7400 PKR)
    ev35_accs = sorted(["A001", "A006", "A005"])
    fx35_src = TransactionRecord(
        transaction_id="07", account_id="A001", account_display_name=acc_sar.display_name, currency="SAR",
        transaction_type="currency_exchange", title="Multi-Currency FX Payout", summary_description="SAR -> MYR + PKR",
        primary_category="Transfers", primary_subcategory="Currency Exchange",
        local_date=date(2027, 1, 6), local_time=time(11, 0, 0), country="Malaysia",
        income_cycle="2027-01-01 to 2027-01-31",
        items=[_mk_item("FX Principal", "Transfers", "Currency Exchange", "200.00")],
        verified_total=Decimal("200.00"), balance_before=Decimal("1000.00"), balance_after=Decimal("800.00"),
        flow_direction="outgoing", event_leg_count=3, event_leg_role="source", event_account_ids=ev35_accs,
        is_canonical=True,
    )
    fx35_myr = TransactionRecord(
        transaction_id="07", account_id="A006", account_display_name=acc_myr.display_name, currency="MYR",
        transaction_type="currency_exchange", title="Multi-Currency FX Payout", summary_description="MYR leg",
        primary_category="Transfers", primary_subcategory="Currency Exchange",
        local_date=date(2027, 1, 6), local_time=time(11, 0, 0), country="Malaysia",
        income_cycle="2027-01-01 to 2027-01-31",
        items=[_mk_item("FX MYR Credit", "Transfers", "Currency Exchange", "120.00")],
        verified_total=Decimal("120.00"), balance_before=Decimal("785.00"), balance_after=Decimal("905.00"),
        flow_direction="incoming", counterparty_currency="SAR", counterparty_amount=Decimal("100.00"),
        exchange_rate=Decimal("1.20"), event_leg_count=3, event_leg_role="destination", event_account_ids=ev35_accs,
        is_canonical=True,
    )
    fx35_pkr = TransactionRecord(
        transaction_id="07", account_id="A005", account_display_name=acc_pkr.display_name, currency="PKR",
        transaction_type="currency_exchange", title="Multi-Currency FX Payout", summary_description="PKR leg",
        primary_category="Transfers", primary_subcategory="Currency Exchange",
        local_date=date(2027, 1, 6), local_time=time(11, 0, 0), country="Malaysia",
        income_cycle="2027-01-01 to 2027-01-31",
        items=[_mk_item("FX PKR Credit", "Transfers", "Currency Exchange", "7400.00")],
        verified_total=Decimal("7400.00"), balance_before=Decimal("0.00"), balance_after=Decimal("7400.00"),
        flow_direction="incoming", counterparty_currency="SAR", counterparty_amount=Decimal("100.00"),
        exchange_rate=Decimal("74.00"), event_leg_count=3, event_leg_role="destination", event_account_ids=ev35_accs,
        is_canonical=True,
    )
    _approve_and_commit(
        paths, reg, cat, fx35_src, opening_balance=Decimal("1000.00"),
        additional_legs=[fx35_myr, fx35_pkr], additional_opening_balances={"A005": Decimal("0.00")},
    )

    # Scenario 036: Midnight sweep (A006 Jan 7 23:59 -> A007 Jan 8 00:01) preserves BOTH observed dates!
    sw_out = TransactionRecord(
        transaction_id="08", account_id="A006", account_display_name=acc_myr.display_name, currency="MYR",
        transaction_type="internal_transfer", title="Midnight Sweep", summary_description="Auto sweep out",
        primary_category="Transfers", primary_subcategory="Internal Transfer",
        local_date=date(2027, 1, 7), local_time=time(23, 59, 0), country="Malaysia",
        income_cycle="2027-01-01 to 2027-01-31",
        items=[_mk_item("Sweep Out", "Transfers", "Internal Transfer", "50.00")],
        verified_total=Decimal("50.00"), balance_before=Decimal("905.00"), balance_after=Decimal("855.00"),
        flow_direction="outgoing", counterparty_account_id="A007", counterparty_account_display=acc_tng.display_name,
        counterparty_currency="MYR", counterparty_amount=Decimal("50.00"), cross_date_sweep=True, is_canonical=True,
    )
    sw_in = TransactionRecord(
        transaction_id="08", account_id="A007", account_display_name=acc_tng.display_name, currency="MYR",
        transaction_type="internal_transfer", title="Midnight Sweep", summary_description="Auto sweep in",
        primary_category="Transfers", primary_subcategory="Internal Transfer",
        local_date=date(2027, 1, 8), local_time=time(0, 1, 0), country="Malaysia",
        income_cycle="2027-01-01 to 2027-01-31",
        items=[_mk_item("Sweep In", "Transfers", "Internal Transfer", "50.00")],
        verified_total=Decimal("50.00"), balance_before=Decimal("180.00"), balance_after=Decimal("230.00"),
        flow_direction="incoming", counterparty_account_id="A006", counterparty_account_display=acc_myr.display_name,
        counterparty_currency="MYR", counterparty_amount=Decimal("50.00"), cross_date_sweep=True, is_canonical=True,
    )
    _approve_and_commit(paths, reg, cat, sw_out, counterparty_tx=sw_in)
    # Confirm observed dates preserved independently in each canonical workbook!
    wb6_txs, _ = parse_canonical_workbook(paths.account_workbook(acc_myr.relative_folder, 2027), acc_myr, project_root=paths.root)
    wb7_txs, _ = parse_canonical_workbook(paths.account_workbook(acc_tng.relative_folder, 2027), acc_tng, project_root=paths.root)
    assert next(t for t in wb6_txs if t.transaction_id == "08").local_date == date(2027, 1, 7)
    assert next(t for t in wb7_txs if t.transaction_id == "08").local_date == date(2027, 1, 8)

    # Scenario 037: Transfer spends MYR (A006 -> A007 40.00 MYR) and pays fee in SAR (A001 5.00 SAR)!
    ev37_accs = sorted(["A006", "A007", "A001"])
    t37_src = TransactionRecord(
        transaction_id="09", account_id="A006", account_display_name=acc_myr.display_name, currency="MYR",
        transaction_type="internal_transfer", title="Transfer w/ 3rd-Currency Fee", summary_description="Principal out",
        primary_category="Transfers", primary_subcategory="Internal Transfer",
        local_date=date(2027, 1, 9), local_time=time(10, 0, 0), country="Malaysia",
        income_cycle="2027-01-01 to 2027-01-31",
        items=[_mk_item("Transfer Principal", "Transfers", "Internal Transfer", "40.00")],
        verified_total=Decimal("40.00"), balance_before=Decimal("855.00"), balance_after=Decimal("815.00"),
        flow_direction="outgoing", event_leg_count=3, event_leg_role="source", event_account_ids=ev37_accs,
        is_canonical=True,
    )
    t37_dst = TransactionRecord(
        transaction_id="09", account_id="A007", account_display_name=acc_tng.display_name, currency="MYR",
        transaction_type="internal_transfer", title="Transfer w/ 3rd-Currency Fee", summary_description="Principal in",
        primary_category="Transfers", primary_subcategory="Internal Transfer",
        local_date=date(2027, 1, 9), local_time=time(10, 0, 0), country="Malaysia",
        income_cycle="2027-01-01 to 2027-01-31",
        items=[_mk_item("Transfer Principal", "Transfers", "Internal Transfer", "40.00")],
        verified_total=Decimal("40.00"), balance_before=Decimal("230.00"), balance_after=Decimal("270.00"),
        flow_direction="incoming", event_leg_count=3, event_leg_role="destination", event_account_ids=ev37_accs,
        is_canonical=True,
    )
    t37_fee = TransactionRecord(
        transaction_id="09", account_id="A001", account_display_name=acc_sar.display_name, currency="SAR",
        transaction_type="financial_charge", title="Transfer w/ 3rd-Currency Fee", summary_description="Fee in SAR",
        primary_category="Financial Charges", primary_subcategory="Bank Fees",
        local_date=date(2027, 1, 9), local_time=time(10, 0, 0), country="Malaysia",
        income_cycle="2027-01-01 to 2027-01-31",
        items=[_mk_item("Wire Fee (SAR)", "Financial Charges", "Bank Fees", "5.00")],
        verified_total=Decimal("5.00"), balance_before=Decimal("800.00"), balance_after=Decimal("795.00"),
        flow_direction="outgoing", event_leg_count=3, event_leg_role="fee", event_account_ids=ev37_accs,
        is_canonical=True,
    )
    _approve_and_commit(paths, reg, cat, t37_src, additional_legs=[t37_dst, t37_fee])

    # Scenario 038: Sender quotes rate 1.25 (100 SAR -> 125 MYR), receiver gets net 118.00 MYR with unknown fee breakdown!
    t38_out = TransactionRecord(
        transaction_id="10", account_id="A001", account_display_name=acc_sar.display_name, currency="SAR",
        transaction_type="currency_exchange", title="Net FX Deposit (Unknown Fee Split)", summary_description="Sent 100 SAR",
        primary_category="Transfers", primary_subcategory="Currency Exchange",
        local_date=date(2027, 1, 10), local_time=time(10, 0, 0), country="Malaysia",
        income_cycle="2027-01-01 to 2027-01-31",
        items=[_mk_item("FX Out", "Transfers", "Currency Exchange", "100.00")],
        verified_total=Decimal("100.00"), balance_before=Decimal("795.00"), balance_after=Decimal("695.00"),
        flow_direction="outgoing", counterparty_account_id="A006", counterparty_account_display=acc_myr.display_name,
        counterparty_currency="MYR", counterparty_amount=Decimal("118.00"),
        exchange_rate=Decimal("1.18"), quoted_exchange_rate=Decimal("1.25"), fee_breakdown_status="unknown",
        is_canonical=True,
    )
    t38_in = TransactionRecord(
        transaction_id="10", account_id="A006", account_display_name=acc_myr.display_name, currency="MYR",
        transaction_type="currency_exchange", title="Net FX Deposit (Unknown Fee Split)", summary_description="Received net 118 MYR",
        primary_category="Transfers", primary_subcategory="Currency Exchange",
        local_date=date(2027, 1, 10), local_time=time(10, 0, 0), country="Malaysia",
        income_cycle="2027-01-01 to 2027-01-31",
        items=[_mk_item("FX Net In", "Transfers", "Currency Exchange", "118.00")],
        verified_total=Decimal("118.00"), balance_before=Decimal("815.00"), balance_after=Decimal("933.00"),
        flow_direction="incoming", counterparty_account_id="A001", counterparty_account_display=acc_sar.display_name,
        counterparty_currency="SAR", counterparty_amount=Decimal("100.00"),
        exchange_rate=Decimal("1.18"), quoted_exchange_rate=Decimal("1.25"), fee_breakdown_status="unknown",
        is_canonical=True,
    )
    _approve_and_commit(paths, reg, cat, t38_out, counterparty_tx=t38_in)

    # Scenario 039: Bank splits one transfer into 2 debits (100 + 50) sharing instruction_reference "INSTR-SPLIT-039"
    t39a_out = TransactionRecord(
        transaction_id="11", account_id="A006", account_display_name=acc_myr.display_name, currency="MYR",
        transaction_type="internal_transfer", title="Split Transfer Debit 1/2", summary_description="Debit 1",
        primary_category="Transfers", primary_subcategory="Internal Transfer",
        local_date=date(2027, 1, 11), local_time=time(10, 0, 0), country="Malaysia",
        income_cycle="2027-01-01 to 2027-01-31",
        items=[_mk_item("Split Part 1", "Transfers", "Internal Transfer", "100.00")],
        verified_total=Decimal("100.00"), balance_before=Decimal("933.00"), balance_after=Decimal("833.00"),
        flow_direction="outgoing", counterparty_account_id="A007", counterparty_account_display=acc_tng.display_name,
        counterparty_currency="MYR", counterparty_amount=Decimal("100.00"),
        bank_reference="SPLIT-REF", instruction_reference="INSTR-SPLIT-039", is_canonical=True,
    )
    t39a_in = TransactionRecord(
        transaction_id="11", account_id="A007", account_display_name=acc_tng.display_name, currency="MYR",
        transaction_type="internal_transfer", title="Split Transfer Debit 1/2", summary_description="Credit 1",
        primary_category="Transfers", primary_subcategory="Internal Transfer",
        local_date=date(2027, 1, 11), local_time=time(10, 0, 0), country="Malaysia",
        income_cycle="2027-01-01 to 2027-01-31",
        items=[_mk_item("Split Part 1", "Transfers", "Internal Transfer", "100.00")],
        verified_total=Decimal("100.00"), balance_before=Decimal("270.00"), balance_after=Decimal("370.00"),
        flow_direction="incoming", counterparty_account_id="A006", counterparty_account_display=acc_myr.display_name,
        counterparty_currency="MYR", counterparty_amount=Decimal("100.00"),
        bank_reference="SPLIT-REF", instruction_reference="INSTR-SPLIT-039", is_canonical=True,
    )
    _approve_and_commit(paths, reg, cat, t39a_out, counterparty_tx=t39a_in)
    t39b_out = TransactionRecord(
        transaction_id="12", account_id="A006", account_display_name=acc_myr.display_name, currency="MYR",
        transaction_type="internal_transfer", title="Split Transfer Debit 2/2", summary_description="Debit 2",
        primary_category="Transfers", primary_subcategory="Internal Transfer",
        local_date=date(2027, 1, 11), local_time=time(10, 0, 5), country="Malaysia",
        income_cycle="2027-01-01 to 2027-01-31",
        items=[_mk_item("Split Part 2", "Transfers", "Internal Transfer", "50.00")],
        verified_total=Decimal("50.00"), balance_before=Decimal("833.00"), balance_after=Decimal("783.00"),
        flow_direction="outgoing", counterparty_account_id="A007", counterparty_account_display=acc_tng.display_name,
        counterparty_currency="MYR", counterparty_amount=Decimal("50.00"),
        bank_reference="SPLIT-REF", instruction_reference="INSTR-SPLIT-039", is_canonical=True,
    )
    t39b_in = TransactionRecord(
        transaction_id="12", account_id="A007", account_display_name=acc_tng.display_name, currency="MYR",
        transaction_type="internal_transfer", title="Split Transfer Debit 2/2", summary_description="Credit 2",
        primary_category="Transfers", primary_subcategory="Internal Transfer",
        local_date=date(2027, 1, 11), local_time=time(10, 0, 5), country="Malaysia",
        income_cycle="2027-01-01 to 2027-01-31",
        items=[_mk_item("Split Part 2", "Transfers", "Internal Transfer", "50.00")],
        verified_total=Decimal("50.00"), balance_before=Decimal("370.00"), balance_after=Decimal("420.00"),
        flow_direction="incoming", counterparty_account_id="A006", counterparty_account_display=acc_myr.display_name,
        counterparty_currency="MYR", counterparty_amount=Decimal("50.00"),
        bank_reference="SPLIT-REF", instruction_reference="INSTR-SPLIT-039", is_canonical=True,
    )
    _approve_and_commit(paths, reg, cat, t39b_out, counterparty_tx=t39b_in)

    # Scenario 040: Wrong-recipient transfer (150.00) tracked as recovery_claim (NOT money_in_transit), 90.00 recovered -> 60.00 open!
    ob_rec40 = ObligationRecord(
        obligation_id="OB-13-01", obligation_type="recovery_claim", counterparty="Wrong Recipient #99",
        currency="MYR", original_amount=Decimal("150.00"),
    )
    t40_out = TransactionRecord(
        transaction_id="13", account_id="A006", account_display_name=acc_myr.display_name, currency="MYR",
        transaction_type="other", title="Erroneous Transfer to Wrong Recipient", summary_description="Recovery claim",
        primary_category="Financial Charges", primary_subcategory="Bank Fees",
        local_date=date(2027, 1, 12), local_time=time(10, 0, 0), country="Malaysia",
        income_cycle="2027-01-01 to 2027-01-31",
        items=[_mk_item("Misdirected Transfer", "Financial Charges", "Bank Fees", "150.00")],
        verified_total=Decimal("150.00"), balance_before=Decimal("783.00"), balance_after=Decimal("633.00"),
        flow_direction="outgoing", obligations=[ob_rec40], is_canonical=True,
    )
    _approve_and_commit(paths, reg, cat, t40_out)
    t40_rec = TransactionRecord(
        transaction_id="14", account_id="A006", account_display_name=acc_myr.display_name, currency="MYR",
        transaction_type="shared_payment_reimbursement", title="Partial Misdirected Transfer Recovery",
        summary_description="90 recovered",
        primary_category="Shared Payments", primary_subcategory="Reimbursement",
        local_date=date(2027, 1, 15), local_time=time(10, 0, 0), country="Malaysia",
        income_cycle="2027-01-01 to 2027-01-31",
        items=[_mk_item("Partial Recovery", "Shared Payments", "Reimbursement", "90.00")],
        verified_total=Decimal("90.00"), balance_before=Decimal("633.00"), balance_after=Decimal("723.00"),
        flow_direction="incoming", related_transaction_ids=["13"], is_canonical=True,
    )
    _approve_and_commit(
        paths, reg, cat, t40_rec,
        settlement_targets=[{"original_tx_id": "13", "obligation_id": "OB-13-01", "amount": "90.00"}],
    )

    ds_end = load_intelligence_dataset(paths, reg, as_of_date=date(2027, 1, 31))
    debts_end = analyze_debts(ds_end)
    by_ob = {r["obligation_id"]: r for r in debts_end["currencies"]["MYR"]["obligations"]}
    assert by_ob["OB-01-01"]["debt_category"] == "money_in_transit"
    assert by_ob["OB-01-01"]["remaining_amount"] == "20.00"
    assert by_ob["OB-01-01"]["status"] == "PARTIALLY RESOLVED"
    assert by_ob["OB-04-01"]["status"] == "WRITTEN OFF"
    assert by_ob["OB-04-01"]["remaining_amount"] == "0.00"
    assert by_ob["OB-13-01"]["debt_category"] == "recovery_claim"
    assert by_ob["OB-13-01"]["remaining_amount"] == "60.00"
    assert debts_end["currencies"]["MYR"]["by_category"]["money_in_transit"]["remaining_total"] == "20.00"
    assert debts_end["currencies"]["MYR"]["by_category"]["recovery_claim"]["remaining_total"] == "60.00"
    # Verify retained intermediary fee (15.00 MYR, 033) and 3rd-currency SAR fee (5.00 SAR, 037) in spending!
    sp_end = analyze_spending(ds_end)
    assert sp_end["currencies"]["SAR"]["totals"]["personal_net_spend"] == "5.00"
    assert Decimal(sp_end["currencies"]["MYR"]["totals"]["personal_net_spend"]) >= Decimal("15.00")

    full_v = verify_all_canonical_records(paths, reg)
    assert full_v["ok"] is True, f"Full verify failed: {full_v}"


def test_092_099_100_posted_corrections_and_dst_ambiguity(tmp_path: Path) -> None:
    """Scenarios 092, 099, 100: Account reassignment preserving immutable proof, cross-year/cutoff date correction,
    crash rollback safety, and DST fall-back ambiguity preservation without guessing fold=0."""
    import pymupdf as fitz

    paths, reg, cat = _setup_sandbox(tmp_path, canonical_start="2027-01-01", years=(2026, 2027))
    acc6 = reg.get_account("A006")
    acc7 = reg.get_account("A007")
    assert acc6 is not None and acc7 is not None

    # Create real PDF receipt for Tx 01
    raw6 = paths.account_raw_dir(acc6.relative_folder)
    pdf_p = raw6 / "wrong_acct_receipt.pdf"
    doc = fitz.open()
    page = doc.new_page()
    page.insert_text((72, 72), "RECEIPT - Assigned to wrong account - MYR 40.00")
    doc.save(str(pdf_p))
    doc.close()
    ev1 = EvidenceItem(
        evidence_type="Receipt", display_label="Receipt",
        original_filename="wrong_acct_receipt.pdf",
        standardized_filename="01_2027-01-05_100000_Transaction01_01-Receipt.pdf",
    )

    # Seed opening balances on both A006 and A007
    tx1 = TransactionRecord(
        transaction_id="01", account_id="A006", account_display_name=acc6.display_name, currency="MYR",
        transaction_type="purchase", title="Misassigned Grocery", summary_description="Wrong acct",
        primary_category="Basic Needs", primary_subcategory="Groceries",
        local_date=date(2027, 1, 5), local_time=time(10, 0, 0), country="Malaysia",
        income_cycle="2027-01-01 to 2027-01-31",
        items=[_mk_item("Groceries", "Basic Needs", "Groceries", "40.00")],
        verified_total=Decimal("40.00"), balance_before=Decimal("500.00"), balance_after=Decimal("460.00"),
        flow_direction="outgoing", is_canonical=True,
    )
    _approve_and_commit(paths, reg, cat, tx1, opening_balance=Decimal("500.00"), source_evidence_files=[(ev1, pdf_p)])
    tx2 = TransactionRecord(
        transaction_id="02", account_id="A006", account_display_name=acc6.display_name, currency="MYR",
        transaction_type="purchase", title="Subsequent A006 Spend", summary_description="Later spend",
        primary_category="Basic Needs", primary_subcategory="Groceries",
        local_date=date(2027, 1, 10), local_time=time(10, 0, 0), country="Malaysia",
        income_cycle="2027-01-01 to 2027-01-31",
        items=[_mk_item("Bread", "Basic Needs", "Groceries", "10.00")],
        verified_total=Decimal("10.00"), balance_before=Decimal("460.00"), balance_after=Decimal("450.00"),
        flow_direction="outgoing", is_canonical=True,
    )
    _approve_and_commit(paths, reg, cat, tx2)
    tx3 = TransactionRecord(
        transaction_id="03", account_id="A007", account_display_name=acc7.display_name, currency="MYR",
        transaction_type="purchase", title="Existing A007 Spend", summary_description="Snack",
        primary_category="Basic Needs", primary_subcategory="Groceries",
        local_date=date(2027, 1, 8), local_time=time(10, 0, 0), country="Malaysia",
        income_cycle="2027-01-01 to 2027-01-31",
        items=[_mk_item("Snack", "Basic Needs", "Groceries", "15.00")],
        verified_total=Decimal("15.00"), balance_before=Decimal("300.00"), balance_after=Decimal("285.00"),
        flow_direction="outgoing", is_canonical=True,
    )
    _approve_and_commit(paths, reg, cat, tx3, opening_balance=Decimal("300.00"))

    # Scenario 092 crash-recovery test during account reassignment
    with pytest.raises(InterruptedError):
        correct_posted_transaction(
            paths, reg, cat, transaction_id="01", current_account_id="A006", current_year=2027,
            new_account_id="A007", reason="Was paid from Touch 'n Go", approved=True,
            simulate_interrupt_at_stage="PRIMARY_COMMITTED",
        )
    recov = inspect_and_recover_interruption(paths, reg, auto_rollback_incomplete=True)
    assert recov["ok"] is True

    # Execute Scenario 092 account reassignment cleanly (A006 -> A007)
    res92 = correct_posted_transaction(
        paths, reg, cat, transaction_id="01", current_account_id="A006", current_year=2027,
        new_account_id="A007", reason="Was paid from Touch 'n Go", approved=True,
    )
    assert res92["ok"] is True
    assert res92["original_html_unchanged"] is True
    # Check recalculated balances on BOTH accounts: A006 (500->490 for Tx02), A007 (300->260 for Tx01 -> 245 for Tx03)!
    wb6, _ = parse_canonical_workbook(paths.account_workbook(acc6.relative_folder, 2027), acc6, project_root=paths.root)
    wb7, _ = parse_canonical_workbook(paths.account_workbook(acc7.relative_folder, 2027), acc7, project_root=paths.root)
    assert [(t.transaction_id, str(t.balance_before), str(t.balance_after)) for t in wb6] == [("02", "500.00", "490.00")]
    assert [(t.transaction_id, str(t.balance_before), str(t.balance_after)) for t in wb7] == [
        ("01", "300.00", "260.00"),
        ("03", "260.00", "245.00"),
    ]

    # Scenario 099: Link a dependent refund Tx 04 to Tx 01, then correct Tx 01's date across BOTH year & canonical cutoff (2027-01-05 -> 2026-12-30)!
    tx4 = TransactionRecord(
        transaction_id="04", account_id="A007", account_display_name=acc7.display_name, currency="MYR",
        transaction_type="refund_partial", title="Partial Refund on Tx 01", summary_description="Ref",
        primary_category="Refunds", primary_subcategory="Partial Refund",
        local_date=date(2027, 1, 12), local_time=time(10, 0, 0), country="Malaysia",
        income_cycle="2027-01-01 to 2027-01-31",
        items=[_mk_item("Partial Refund", "Refunds", "Partial Refund", "10.00")],
        verified_total=Decimal("10.00"), balance_before=Decimal("245.00"), balance_after=Decimal("255.00"),
        flow_direction="incoming", related_transaction_ids=["01"], is_canonical=True,
    )
    _approve_and_commit(paths, reg, cat, tx4)
    res99 = correct_posted_transaction(
        paths, reg, cat, transaction_id="01", current_account_id="A007", current_year=2027,
        new_local_date=date(2026, 12, 30), new_income_cycle="2026-12-01 to 2026-12-31",
        reason="Actual purchase date was Dec 30 2026 before cutoff", approved=True,
    )
    assert res99["ok"] is True
    assert res99["correction"]["crossed_year_boundary"] is True
    assert res99["correction"]["crossed_canonical_cutoff"] is True
    assert "04" in res99["dependent_transaction_ids"]
    assert res99["original_html_unchanged"] is True

    # Scenario 100: Ambiguous DST fall-back local timestamp (2027-11-07 01:30:00 America/New_York)
    dst_amb = check_local_timestamp_dst_status(date(2027, 11, 7), time(1, 30, 0), "America/New_York", utc_offset=None)
    assert dst_amb["status"] == "ambiguous_fallback"
    assert dst_amb["ambiguous"] is True
    assert set(dst_amb["candidate_offsets"]) == {"-04:00", "-05:00"}
    # _resolve_verified_utc MUST return None instead of silently guessing fold=0!
    assert _resolve_verified_utc(
        local_date_val=date(2027, 11, 7), local_time_val=time(1, 30, 0), local_timezone="America/New_York"
    ) is None
    # Explicit observed offset resolves unambiguously!
    dst_res = check_local_timestamp_dst_status(date(2027, 11, 7), time(1, 30, 0), "America/New_York", utc_offset="-05:00")
    assert dst_res["status"] == "resolved_by_observed_offset"
    assert dst_res["ambiguous"] is False
    # Preview with ambiguous DST timestamp warns & records dst_ambiguity_status without reordering or failing;
    # spring-forward nonexistent gap (2027-03-14 02:30:00 America/New_York) is rejected!
    tx_dst_amb = TransactionRecord(
        transaction_id="05", account_id="A006", account_display_name=acc6.display_name, currency="MYR",
        transaction_type="purchase", title="DST Ambiguous Cafe", summary_description="Cafe",
        primary_category="Basic Needs", primary_subcategory="Groceries",
        local_date=date(2027, 11, 7), local_time=time(1, 30, 0), local_timezone="America/New_York",
        country="United States", income_cycle="2027-01-01 to 2027-01-31",
        items=[_mk_item("Coffee", "Basic Needs", "Groceries", "5.00")],
        verified_total=Decimal("5.00"), balance_before=Decimal("490.00"), balance_after=Decimal("485.00"),
        flow_direction="outgoing", is_canonical=True,
    )
    prev_amb = build_accounting_preview(paths, reg, cat, tx_dst_amb)
    assert prev_amb["validation"]["ok"] is True
    assert tx_dst_amb.dst_ambiguity_status == "ambiguous_fallback"
    assert any("Ambiguous DST" in w for w in prev_amb["validation"]["warnings"])

    tx_dst_gap = TransactionRecord(
        transaction_id="06", account_id="A006", account_display_name=acc6.display_name, currency="MYR",
        transaction_type="purchase", title="DST Nonexistent Time", summary_description="Gap",
        primary_category="Basic Needs", primary_subcategory="Groceries",
        local_date=date(2027, 3, 14), local_time=time(2, 30, 0), local_timezone="America/New_York",
        country="United States", income_cycle="2027-01-01 to 2027-01-31",
        items=[_mk_item("Coffee", "Basic Needs", "Groceries", "5.00")],
        verified_total=Decimal("5.00"), balance_before=Decimal("490.00"), balance_after=Decimal("485.00"),
        flow_direction="outgoing", is_canonical=True,
    )
    prev_gap = build_accounting_preview(paths, reg, cat, tx_dst_gap)
    assert prev_gap["validation"]["ok"] is False
    assert any("spring-forward" in e for e in prev_gap["validation"]["errors"])

    # CLI smoke check for Batch B commands (`pending-holds`, `status`, and unapproved `correct-tx` rejection)
    import Transaction as tx_cli

    cli_holds = tx_cli.run_cli_command(
        tx_cli.build_arg_parser().parse_args(["--root", str(paths.root), "--command", "pending-holds"])
    )
    assert cli_holds["ok"] is True
    cli_status = tx_cli.run_cli_command(
        tx_cli.build_arg_parser().parse_args(["--root", str(paths.root), "--command", "status"])
    )
    assert "pending_holds" in cli_status
    with pytest.raises(PermissionError):
        tx_cli.run_cli_command(
            tx_cli.build_arg_parser().parse_args(
                [
                    "--root", str(paths.root), "--command", "correct-tx",
                    "--tx-id", "02", "--account-id", "A006", "--year", "2027", "--new-account-id", "A007",
                ]
            )
        )


def test_fuel_hold_capture_requires_posted_canonical_debit_and_commits_once(tmp_path: Path) -> None:
    """A hold link must identify the exact approved canonical debit before release is recorded."""
    paths, reg, cat = _setup_sandbox(tmp_path)
    acc = reg.get_account("A006")
    assert acc is not None

    seed = TransactionRecord(
        transaction_id="01", account_id="A006", account_display_name=acc.display_name, currency="MYR",
        transaction_type="purchase", title="Opening Fuel Purchase", summary_description="Earlier purchase",
        primary_category="Transportation", primary_subcategory="Fuel",
        local_date=date(2027, 1, 1), local_time=time(8, 0, 0), country="Malaysia",
        income_cycle="2027-01-01 to 2027-01-31",
        items=[_mk_item("Earlier fuel", "Transportation", "Fuel", "10.00")],
        verified_total=Decimal("10.00"), balance_before=Decimal("1000.00"), balance_after=Decimal("990.00"),
        flow_direction="outgoing", is_canonical=True,
    )
    _approve_and_commit(paths, reg, cat, seed, opening_balance=Decimal("1000.00"))
    authorize_pending_hold(
        paths, reg, "A006", Decimal("200.00"), hold_id="HOLD-FUEL-WORKFLOW",
        auth_date=date(2027, 1, 2), merchant="Fuel Stop",
    )

    with pytest.raises(ValueError, match="canonical|posted|transaction"):
        capture_pending_hold(
            paths, reg, "A006", "HOLD-FUEL-WORKFLOW", Decimal("65.00"),
            transaction_id="99", capture_date=date(2027, 1, 2),
        )
    before = summarize_pending_holds(
        paths, reg, account_id="A006", posted_balances={"A006": Decimal("990.00")}
    )
    assert before["by_account"]["A006"]["active_hold_total"] == "200.00"
    assert before["by_account"]["A006"]["available_cash_estimate"] == "790.00"

    capture_tx = TransactionRecord(
        transaction_id="02", account_id="A006", account_display_name=acc.display_name, currency="MYR",
        transaction_type="purchase", title="Fuel Capture", summary_description="Final fuel debit",
        primary_category="Transportation", primary_subcategory="Fuel",
        local_date=date(2027, 1, 2), local_time=time(10, 0, 0), country="Malaysia",
        income_cycle="2027-01-01 to 2027-01-31",
        items=[_mk_item("Fuel", "Transportation", "Fuel", "65.00")],
        verified_total=Decimal("65.00"), balance_before=Decimal("990.00"), balance_after=Decimal("925.00"),
        flow_direction="outgoing", pending_hold_id="HOLD-FUEL-WORKFLOW", is_canonical=True,
    )
    committed = _approve_and_commit(paths, reg, cat, capture_tx)
    assert committed["ok"] is True
    assert committed["pending_hold_updates"][0]["hold"]["status"] == "CAPTURED"
    assert committed["pending_hold_updates"][0]["hold"]["released_amount"] == "135.00"

    account_txs, _ = parse_canonical_workbook(
        paths.account_workbook(acc.relative_folder, 2027),
        acc,
        project_root=paths.root,
        canonical_start_date=reg.get_canonical_start_date(),
    )
    posted = next(t for t in account_txs if t.transaction_id == "02")
    assert posted.balance_after == Decimal("925.00")
    after = summarize_pending_holds(
        paths, reg, account_id="A006", posted_balances={"A006": Decimal("925.00")}
    )
    assert after["by_account"]["A006"]["active_hold_total"] == "0.00"
    assert after["by_account"]["A006"]["available_cash_estimate"] == "925.00"
    assert capture_pending_hold(
        paths, reg, "A006", "HOLD-FUEL-WORKFLOW", Decimal("65.00"),
        transaction_id="02", capture_date=date(2027, 1, 2),
    )["already_captured"] is True
    with pytest.raises(ValueError, match="does not match canonical posted debit"):
        capture_pending_hold(
            paths, reg, "A006", "HOLD-FUEL-WORKFLOW", Decimal("64.00"),
            transaction_id="02", capture_date=date(2027, 1, 2),
        )
    from accounting_core.pending_events import PENDING_AUTH_FILENAME, _load_pending_store, _save_pending_store, verify_pending_authorizations

    store = _load_pending_store(paths.account_folder(acc.relative_folder))
    store["holds"][0]["captures"][0]["transaction_id"] = "99"
    _save_pending_store(paths, reg, "A006", paths.account_folder(acc.relative_folder), store)
    verified = verify_pending_authorizations(paths, reg)
    assert verified["ok"] is False
    assert any("does not exist in canonical posted Excel" in error for error in verified["errors"])
    assert (paths.account_folder(acc.relative_folder) / PENDING_AUTH_FILENAME).exists()


def test_capture_rejects_wrong_account_currency_and_posted_amount_links(tmp_path: Path) -> None:
    """A valid hash or transaction ID cannot substitute for account, currency, and movement matching."""
    from accounting_core.recovery import scan_canonical_workbooks

    paths, reg, cat = _setup_sandbox(tmp_path)
    acc = reg.get_account("A006")
    wrong_account = reg.get_account("A004")
    assert acc is not None and wrong_account is not None
    _approve_and_commit(paths, reg, cat, TransactionRecord(
        transaction_id="01", account_id="A006", account_display_name=acc.display_name, currency="MYR",
        transaction_type="purchase", title="Opening", summary_description="Opening purchase",
        primary_category="Basic Needs", primary_subcategory="Groceries",
        local_date=date(2027, 1, 1), local_time=time(8, 0), country="Malaysia",
        income_cycle="2027-01-01 to 2027-01-31", items=[_mk_item("Opening", "Basic Needs", "Groceries", "10.00")],
        verified_total=Decimal("10.00"), balance_before=Decimal("1000.00"), balance_after=Decimal("990.00"),
        flow_direction="outgoing", is_canonical=True,
    ), opening_balance=Decimal("1000.00"))
    authorize_pending_hold(paths, reg, "A006", Decimal("200.00"), hold_id="HOLD-LINK-CHECKS", auth_date=date(2027, 1, 2))
    _approve_and_commit(paths, reg, cat, TransactionRecord(
        transaction_id="02", account_id="A004", account_display_name=wrong_account.display_name, currency="MYR",
        transaction_type="purchase", title="Other Account", summary_description="Other account purchase",
        primary_category="Basic Needs", primary_subcategory="Groceries",
        local_date=date(2027, 1, 2), local_time=time(9, 0), country="Malaysia",
        income_cycle="2027-01-01 to 2027-01-31", items=[_mk_item("Other", "Basic Needs", "Groceries", "10.00")],
        verified_total=Decimal("10.00"), balance_before=Decimal("100.00"), balance_after=Decimal("90.00"),
        flow_direction="outgoing", is_canonical=True,
    ), opening_balance=Decimal("100.00"))
    with pytest.raises(ValueError, match="not A006"):
        capture_pending_hold(paths, reg, "A006", "HOLD-LINK-CHECKS", Decimal("10.00"),
                             transaction_id="02", capture_date=date(2027, 1, 2))

    unlinked = TransactionRecord(
        transaction_id="03", account_id="A006", account_display_name=acc.display_name, currency="MYR",
        transaction_type="purchase", title="Unlinked Debit", summary_description="Unlinked debit",
        primary_category="Basic Needs", primary_subcategory="Groceries",
        local_date=date(2027, 1, 2), local_time=time(10, 0), country="Malaysia",
        income_cycle="2027-01-01 to 2027-01-31", items=[_mk_item("Other", "Basic Needs", "Groceries", "10.00")],
        verified_total=Decimal("10.00"), balance_before=Decimal("990.00"), balance_after=Decimal("980.00"),
        flow_direction="outgoing", is_canonical=True,
    )
    _approve_and_commit(paths, reg, cat, unlinked)
    scan = scan_canonical_workbooks(paths, reg, use_derived_cache=False)
    synthetic_currency_link = next(
        t for entry in scan["workbooks"] for t in entry["txs"] if t.transaction_id == "03"
    )
    synthetic_currency_link.currency = "PKR"
    synthetic_currency_link.pending_hold_id = "HOLD-LINK-CHECKS"
    with pytest.raises(ValueError, match="currency/account does not match hold"):
        capture_pending_hold(paths, reg, "A006", "HOLD-LINK-CHECKS", Decimal("10.00"),
                             transaction_id="03", capture_date=date(2027, 1, 2), _canonical_scan=scan)

    posted = TransactionRecord(
        transaction_id="04", account_id="A006", account_display_name=acc.display_name, currency="MYR",
        transaction_type="purchase", title="Fuel Capture", summary_description="Fuel capture",
        primary_category="Transportation", primary_subcategory="Fuel",
        local_date=date(2027, 1, 2), local_time=time(11, 0), country="Malaysia",
        income_cycle="2027-01-01 to 2027-01-31", items=[_mk_item("Fuel", "Transportation", "Fuel", "65.00")],
        verified_total=Decimal("65.00"), balance_before=Decimal("980.00"), balance_after=Decimal("915.00"),
        flow_direction="outgoing", pending_hold_id="HOLD-LINK-CHECKS", is_canonical=True,
    )
    committed = _approve_and_commit(paths, reg, cat, posted)
    assert committed["pending_hold_updates"][0]["hold"]["status"] == "CAPTURED"
    with pytest.raises(ValueError, match="does not match canonical posted debit"):
        capture_pending_hold(paths, reg, "A006", "HOLD-LINK-CHECKS", Decimal("64.99"),
                             transaction_id="04", capture_date=date(2027, 1, 2))


@pytest.mark.parametrize("interrupt_stage", ["PRIMARY_COMMITTED", "PENDING_STORE_WRITTEN"])
def test_pending_hold_commit_interruption_rolls_back_once_and_retry_posts_once(
    tmp_path: Path, interrupt_stage: str
) -> None:
    """A stop after the debit or between pending-store and registry writes recovers without double-debiting."""
    paths, reg, cat = _setup_sandbox(tmp_path)
    acc = reg.get_account("A006")
    assert acc is not None
    seed = TransactionRecord(
        transaction_id="01", account_id="A006", account_display_name=acc.display_name, currency="MYR",
        transaction_type="purchase", title="Opening", summary_description="Opening purchase",
        primary_category="Basic Needs", primary_subcategory="Groceries",
        local_date=date(2027, 1, 1), local_time=time(8, 0), country="Malaysia",
        income_cycle="2027-01-01 to 2027-01-31", items=[_mk_item("Opening", "Basic Needs", "Groceries", "10.00")],
        verified_total=Decimal("10.00"), balance_before=Decimal("1000.00"), balance_after=Decimal("990.00"),
        flow_direction="outgoing", is_canonical=True,
    )
    _approve_and_commit(paths, reg, cat, seed, opening_balance=Decimal("1000.00"))
    authorize_pending_hold(
        paths, reg, "A006", Decimal("200.00"), hold_id="HOLD-RECOVERY", auth_date=date(2027, 1, 2)
    )
    tx = TransactionRecord(
        transaction_id="02", account_id="A006", account_display_name=acc.display_name, currency="MYR",
        transaction_type="purchase", title="Fuel Capture", summary_description="Final debit",
        primary_category="Transportation", primary_subcategory="Fuel",
        local_date=date(2027, 1, 2), local_time=time(10, 0), country="Malaysia",
        income_cycle="2027-01-01 to 2027-01-31", items=[_mk_item("Fuel", "Transportation", "Fuel", "65.00")],
        verified_total=Decimal("65.00"), balance_before=Decimal("990.00"), balance_after=Decimal("925.00"),
        flow_direction="outgoing", pending_hold_id="HOLD-RECOVERY", is_canonical=True,
    )
    preview = build_accounting_preview(paths, reg, cat, tx)
    assert preview["validation"]["ok"], preview["validation"]["errors"]
    op_doc, ev_hashes = build_canonical_approval_document(paths, tx)
    state = capture_canonical_state_snapshot(paths, reg, tx)
    proposal = create_commit_proposal(
        paths, {"transaction_id": tx.transaction_id, "account_id": tx.account_id}, preview,
        canonical_operation=op_doc, evidence_hashes=ev_hashes, state_snapshot=state,
    )
    approval = record_owner_commit_approval(
        paths, proposal["proposal_id"],
        owner_confirmation_text=f"APPROVE {proposal['payload_sha256'][:8].upper()}", interactive_confirmed=True,
    )
    with pytest.raises(InterruptedError):
        commit_transaction(
            paths, reg, cat, tx, commit_approval_id=approval["approval_id"],
            simulate_interrupt_at_stage=interrupt_stage,
        )

    recovered = inspect_and_recover_interruption(paths, reg, auto_rollback_incomplete=True)
    assert recovered["ok"] is True
    scan = verify_all_canonical_records(paths, reg)
    assert scan["ok"] is True, scan["errors"]
    account_txs, _ = parse_canonical_workbook(
        paths.account_workbook(acc.relative_folder, 2027), acc,
        project_root=paths.root, canonical_start_date=reg.get_canonical_start_date(),
    )
    committed_tx = next((t for t in account_txs if t.transaction_id == "02"), None)
    pending = summarize_pending_holds(paths, reg, account_id="A006")
    if interrupt_stage == "PRIMARY_COMMITTED":
        assert committed_tx is None
        assert account_txs[-1].balance_after == Decimal("990.00")
        assert pending["by_account"]["A006"]["active_hold_total"] == "200.00"
        assert pending["by_account"]["A006"]["available_cash_estimate"] == "790.00"
        with pytest.raises(ValueError, match="does not exist in canonical posted Excel"):
            capture_pending_hold(
                paths, reg, "A006", "HOLD-RECOVERY", Decimal("65.00"),
                transaction_id="02", capture_date=date(2027, 1, 2),
            )
        # Recovery retires rolled-back IDs by design. The next approved retry uses a fresh event ID.
        retry_tx = TransactionRecord(
            transaction_id="03", account_id="A006", account_display_name=acc.display_name, currency="MYR",
            transaction_type="purchase", title="Fuel Capture", summary_description="Final debit",
            primary_category="Transportation", primary_subcategory="Fuel",
            local_date=date(2027, 1, 2), local_time=time(10, 0), country="Malaysia",
            income_cycle="2027-01-01 to 2027-01-31", items=[_mk_item("Fuel", "Transportation", "Fuel", "65.00")],
            verified_total=Decimal("65.00"), balance_before=Decimal("990.00"), balance_after=Decimal("925.00"),
            flow_direction="outgoing", pending_hold_id="HOLD-RECOVERY", is_canonical=True,
        )
        retried = _approve_and_commit(paths, reg, cat, retry_tx)
        assert retried["ok"] is True
        assert retried["pending_hold_updates"][0]["hold"]["released_amount"] == "135.00"
        account_txs, _ = parse_canonical_workbook(
            paths.account_workbook(acc.relative_folder, 2027), acc,
            project_root=paths.root, canonical_start_date=reg.get_canonical_start_date(),
        )
        assert next(t for t in account_txs if t.transaction_id == "03").balance_after == Decimal("925.00")
    else:
        assert committed_tx is not None and committed_tx.balance_after == Decimal("925.00")
        assert pending["by_account"]["A006"]["active_hold_total"] == "0.00"
        assert pending["by_account"]["A006"]["available_cash_estimate"] == "925.00"
        replay = capture_pending_hold(
            paths, reg, "A006", "HOLD-RECOVERY", Decimal("65.00"),
            transaction_id="02", capture_date=date(2027, 1, 2),
        )
        assert replay["already_captured"] is True
    final_pending = summarize_pending_holds(paths, reg, account_id="A006")
    assert final_pending["by_account"]["A006"]["active_hold_total"] == "0.00"
    assert final_pending["by_account"]["A006"]["available_cash_estimate"] == "925.00"


def test_pending_authorization_write_ahead_journal_recovers_registry_hash_gap(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    """A standalone pending-store write is rolled forward when registry hash publication fails."""
    from accounting_core.pending_events import verify_pending_authorizations

    paths, reg, _ = _setup_sandbox(tmp_path)
    original_set_hash = reg.set_pending_auth_hash

    def fail_hash_publication(account_id: str, store_sha256: str) -> None:
        raise OSError("synthetic stop between pending store and registry writes")

    monkeypatch.setattr(reg, "set_pending_auth_hash", fail_hash_publication)
    with pytest.raises(OSError, match="between pending store and registry"):
        authorize_pending_hold(
            paths, reg, "A006", Decimal("200.00"), hold_id="HOLD-JOURNAL", auth_date=date(2027, 1, 2)
        )
    monkeypatch.setattr(reg, "set_pending_auth_hash", original_set_hash)

    inspected = inspect_and_recover_interruption(paths, reg, auto_rollback_incomplete=False)
    assert inspected["interrupted_found"] is True
    assert inspected["reports"][0]["operation_type"] == "pending_authorization_write"
    repaired = inspect_and_recover_interruption(paths, reg, auto_rollback_incomplete=True)
    assert repaired["ok"] is True
    verified = verify_pending_authorizations(paths, reg)
    assert verified["ok"] is True, verified["errors"]
    pending = summarize_pending_holds(paths, reg, account_id="A006", posted_balances={"A006": Decimal("990.00")})
    assert pending["by_account"]["A006"]["active_hold_total"] == "200.00"


def test_pending_hold_owner_approval_is_invalidated_if_hold_changes(tmp_path: Path) -> None:
    """Approval freshness includes the hold that will be resolved by the transaction."""
    from inspect import signature

    record_params = list(signature(TransactionRecord).parameters)
    assert record_params[-2:] == ["schema_version", "pending_hold_final_capture"]

    paths, reg, cat = _setup_sandbox(tmp_path)
    acc = reg.get_account("A006")
    assert acc is not None
    _approve_and_commit(paths, reg, cat, TransactionRecord(
        transaction_id="01", account_id="A006", account_display_name=acc.display_name, currency="MYR",
        transaction_type="purchase", title="Opening", summary_description="Opening purchase",
        primary_category="Basic Needs", primary_subcategory="Groceries",
        local_date=date(2027, 1, 1), local_time=time(8, 0), country="Malaysia",
        income_cycle="2027-01-01 to 2027-01-31", items=[_mk_item("Opening", "Basic Needs", "Groceries", "10.00")],
        verified_total=Decimal("10.00"), balance_before=Decimal("1000.00"), balance_after=Decimal("990.00"),
        flow_direction="outgoing", is_canonical=True,
    ), opening_balance=Decimal("1000.00"))
    authorize_pending_hold(paths, reg, "A006", Decimal("200.00"), hold_id="HOLD-STALE", auth_date=date(2027, 1, 2))
    tx = TransactionRecord(
        transaction_id="02", account_id="A006", account_display_name=acc.display_name, currency="MYR",
        transaction_type="purchase", title="Fuel Capture", summary_description="Fuel capture",
        primary_category="Transportation", primary_subcategory="Fuel",
        local_date=date(2027, 1, 2), local_time=time(10, 0), country="Malaysia",
        income_cycle="2027-01-01 to 2027-01-31", items=[_mk_item("Fuel", "Transportation", "Fuel", "65.00")],
        verified_total=Decimal("65.00"), balance_before=Decimal("990.00"), balance_after=Decimal("925.00"),
        flow_direction="outgoing", pending_hold_id="HOLD-STALE", is_canonical=True,
    )
    preview = build_accounting_preview(paths, reg, cat, tx)
    op_doc, ev_hashes = build_canonical_approval_document(paths, tx)
    proposal = create_commit_proposal(
        paths, {"transaction_id": tx.transaction_id, "account_id": tx.account_id}, preview,
        canonical_operation=op_doc, evidence_hashes=ev_hashes,
        state_snapshot=capture_canonical_state_snapshot(paths, reg, tx),
    )
    approval = record_owner_commit_approval(
        paths, proposal["proposal_id"],
        owner_confirmation_text=f"APPROVE {proposal['payload_sha256'][:8].upper()}", interactive_confirmed=True,
    )
    void_pending_hold(paths, reg, "A006", "HOLD-STALE", void_date=date(2027, 1, 2), reason="Hold changed after approval")
    with pytest.raises(PermissionError, match="APPROVAL INVALIDATED"):
        commit_transaction(paths, reg, cat, tx, commit_approval_id=approval["approval_id"])
    account_txs, _ = parse_canonical_workbook(
        paths.account_workbook(acc.relative_folder, 2027), acc,
        project_root=paths.root, canonical_start_date=reg.get_canonical_start_date(),
    )
    assert not any(t.transaction_id == "02" for t in account_txs)
    assert account_txs[-1].balance_after == Decimal("990.00")


def test_pending_auth_verifier_rejects_registry_hash_for_unknown_account(tmp_path: Path) -> None:
    from accounting_core.pending_events import verify_pending_authorizations

    paths, reg, _ = _setup_sandbox(tmp_path)
    reg.set_pending_auth_hash("A999", "a" * 64)
    result = verify_pending_authorizations(paths, reg)
    assert result["ok"] is False
    assert any("unknown account" in error.lower() and "a999" in error.lower() for error in result["errors"])


def test_pending_hold_authorization_and_capture_preserve_kwd_precision(tmp_path: Path) -> None:
    from accounting_core.pending_events import PENDING_AUTH_FILENAME, verify_pending_authorizations

    paths, reg, cat = _setup_sandbox(tmp_path)
    acc = reg.add_account(
        institution="Synthetic KWD Bank",
        account_name="Precision Test",
        currency="KWD",
        account_type="Bank",
        year=2027,
        approved=True,
    )
    hold = authorize_pending_hold(
        paths, reg, acc.account_id, Decimal("2.345"), hold_id="HOLD-KWD-119", auth_date=date(2027, 1, 2)
    )
    assert hold["hold"]["authorized_amount"] == "2.345"

    tx = TransactionRecord(
        transaction_id="01",
        account_id=acc.account_id,
        account_display_name=acc.display_name,
        currency="KWD",
        transaction_type="purchase",
        title="KWD Hold Capture",
        summary_description="KWD hold capture",
        primary_category="Transportation",
        primary_subcategory="Fuel",
        local_date=date(2027, 1, 2),
        local_time=time(10, 0),
        country="Kuwait",
        income_cycle="2027-01-01 to 2027-01-31",
        items=[_mk_item("Fuel", "Transportation", "Fuel", "2.345")],
        verified_total=Decimal("2.345"),
        bank_deduction=Decimal("2.345"),
        balance_before=Decimal("100.000"),
        balance_after=Decimal("97.655"),
        flow_direction="outgoing",
        pending_hold_id="HOLD-KWD-119",
        is_canonical=True,
    )
    _approve_and_commit(paths, reg, cat, tx, opening_balance=Decimal("100.000"))
    verified = verify_pending_authorizations(paths, reg)
    assert verified["ok"] is True, verified["errors"]
    assert verified["captures_verified"] == 1
    assert verified["stores_verified"] >= 1
    store = json.loads(
        (paths.account_folder(acc.relative_folder) / PENDING_AUTH_FILENAME).read_text(encoding="utf-8")
    )
    stored_hold = store["holds"][0]
    assert stored_hold["authorized_amount"] == "2.345"
    assert stored_hold["captured_amount"] == "2.345"
    assert stored_hold["released_amount"] == "0.000"
    assert stored_hold["captures"][0]["amount"] == "2.345"
    pending = summarize_pending_holds(
        paths, reg, account_id=acc.account_id, posted_balances={acc.account_id: Decimal("97.655")}
    )
    assert pending["by_account"][acc.account_id]["available_cash_estimate"] == "97.655"

    authorize_pending_hold(
        paths, reg, acc.account_id, Decimal("1.234"), hold_id="HOLD-KWD-VOID", auth_date=date(2027, 1, 3)
    )
    voided = void_pending_hold(paths, reg, acc.account_id, "HOLD-KWD-VOID", void_date=date(2027, 1, 3))
    assert voided["released_amount"] == "1.234"

    authorize_pending_hold(
        paths, reg, acc.account_id, Decimal("0.456"), hold_id="HOLD-KWD-EXPIRE", auth_date=date(2027, 1, 4)
    )
    expired = expire_pending_hold(
        paths, reg, acc.account_id, "HOLD-KWD-EXPIRE", expired_on=date(2027, 1, 5)
    )
    assert expired["released_amount"] == "0.456"

    failed = record_failed_payment_attempt(
        paths,
        reg,
        acc.account_id,
        attempt_id="KWD-FAILED-119",
        attempt_date=date(2027, 1, 6),
        amount=Decimal("0.001"),
        is_autopay=True,
    )
    assert failed["attempt"]["amount"] == "0.001"


def test_pending_hold_cli_and_manual_paths_record_and_resolve_capture(tmp_path: Path, monkeypatch: pytest.MonkeyPatch) -> None:
    """The supported CLI and manual hold screen both persist a hold, while CLI posting resolves it."""
    import Transaction as app

    paths, reg, cat = _setup_sandbox(tmp_path)
    acc = reg.get_account("A006")
    assert acc is not None
    seed = TransactionRecord(
        transaction_id="01", account_id="A006", account_display_name=acc.display_name, currency="MYR",
        transaction_type="purchase", title="Opening", summary_description="Opening purchase",
        primary_category="Basic Needs", primary_subcategory="Groceries",
        local_date=date(2027, 1, 1), local_time=time(8, 0), country="Malaysia",
        income_cycle="2027-01-01 to 2027-01-31", items=[_mk_item("Opening", "Basic Needs", "Groceries", "10.00")],
        verified_total=Decimal("10.00"), balance_before=Decimal("1000.00"), balance_after=Decimal("990.00"),
        flow_direction="outgoing", is_canonical=True,
    )
    _approve_and_commit(paths, reg, cat, seed, opening_balance=Decimal("1000.00"))

    prompts = iter([1])
    monkeypatch.setattr(app, "_prompt_menu_choice", lambda _maximum: next(prompts))
    monkeypatch.setattr(app, "_select_account_interactive", lambda *_args, **_kwargs: acc)
    monkeypatch.setattr(
        app, "_prompt",
        lambda label, default=None, required=False: {
            "Pending Authorization ID": "HOLD-MANUAL",
            "Merchant": "Fuel Stop",
            "Expiration Date (YYYY-MM-DD, leave blank if unknown)": "",
            "Hold Kind": "card_authorization",
            "Service Date (YYYY-MM-DD, leave blank if same as authorization)": "",
        }.get(label, default or ""),
    )
    monkeypatch.setattr(app, "_prompt_money", lambda *_args, **_kwargs: Decimal("200.00"))
    monkeypatch.setattr(app, "_prompt_date_required", lambda *_args, **_kwargs: date(2027, 1, 2))
    app._interactive_pending_hold_management(paths, reg)

    parser = app.build_arg_parser()
    cli_hold = parser.parse_args([
        "--root", str(paths.root), "--command", "pending-hold", "--hold-action", "authorize",
        "--account-id", "A006", "--hold-id", "HOLD-CLI", "--amount", "100.00",
        "--auth-date", "2027-01-02", "--merchant", "Fuel Stop",
    ])
    assert app.run_cli_command(cli_hold)["ok"] is True
    listed = app.run_cli_command(parser.parse_args([
        "--root", str(paths.root), "--command", "pending-holds", "--account-id", "A006",
    ]))
    assert listed["by_account"]["A006"]["active_hold_total"] == "300.00"
    assert listed["by_account"]["A006"]["available_cash_estimate"] == "690.00"

    payload = {
        "account_id": "A006", "transaction_id": "02", "transaction_type": "purchase",
        "title": "Fuel Capture", "summary_description": "Final fuel debit",
        "local_date": "2027-01-02", "local_time": "10:00:00", "country": "Malaysia",
        "income_cycle": "2027-01-01 to 2027-01-31", "pending_hold_id": "HOLD-MANUAL",
        "items": [{"description": "Fuel", "category": "Transportation", "subcategory": "Fuel",
                    "pre_tax_price": "65.00", "tax_amount": "0.00", "tax_mode": "exempt", "final_price": "65.00"}],
        "verified_total": "65.00",
    }
    payload_path = tmp_path / "fuel-capture.json"
    payload_path.write_text(json.dumps(payload), encoding="utf-8")
    proposal = app.run_cli_command(parser.parse_args([
        "--root", str(paths.root), "--command", "prepare", "--payload", str(payload_path),
    ]))
    monkeypatch.setattr("builtins.input", lambda _prompt: f"APPROVE {proposal['payload_sha256'][:8].upper()}")
    approval = app.run_cli_command(parser.parse_args([
        "--root", str(paths.root), "--command", "owner-approve-commit", "--proposal-id", proposal["proposal_id"],
    ]))
    committed = app.run_cli_command(parser.parse_args([
        "--root", str(paths.root), "--command", "commit", "--proposal-id", proposal["proposal_id"],
        "--approval-id", approval["approval"]["approval_id"],
    ]))
    assert committed["pending_hold_updates"][0]["hold"]["released_amount"] == "135.00"
    listed_after = app.run_cli_command(parser.parse_args([
        "--root", str(paths.root), "--command", "pending-holds", "--account-id", "A006",
    ]))
    assert listed_after["by_account"]["A006"]["active_hold_total"] == "100.00"
    assert listed_after["by_account"]["A006"]["available_cash_estimate"] == "825.00"
