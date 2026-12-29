"""Batch C end-to-end verification tests for 43 real-life scenarios:
041-049, 051-070, 081-090, 093, 094, 097, 098.

Exercises full approval -> commit -> canonical Excel readback -> Master sync -> JSON sidecar
-> Spending/Debt/Budgeting intelligence -> verify_all_canonical_records across:
- Credit cards, overdrafts, BNPL installments, and mortgage escrow (041-049, 060)
- Loans, variable rates, capitalized interest, rescheduling, cross-currency, deposits, insurance, opening carry-in (051-059, 098)
- Shared expenses, occupancy proration, weighted & multi-payer splits, offsets, disputes, revisions (061-070, 085, 093)
- Payroll, reimbursements, clawbacks, split salary, prepayments, platform fees, cashback, gift cards, loyalty points, joint ownership, cash counts (081-084, 086-090, 094, 097)
"""

from __future__ import annotations

import shutil
import sys
from datetime import date, time
from decimal import Decimal
from pathlib import Path
from typing import Optional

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
from accounting_core.json_records import transaction_json_path
from accounting_core.intelligence.dataset import (
    classify_tx_spending,
    load_intelligence_dataset,
    save_intelligence_config,
)
from accounting_core.intelligence.debt_goals import analyze_debts
from accounting_core.intelligence.spending import analyze_spending
from accounting_core.lifecycle_helpers import (
    classify_shared_overpayment,
    compute_discounted_gift_card_redemption,
    compute_early_payoff_waiver,
    compute_points_and_cash_return,
    compute_prepayment_cancellation,
    compute_variable_rate_loan_projection,
    prorate_shared_period_by_occupancy,
    solve_multi_payer_receipt,
    solve_weighted_item_splits,
)
from accounting_core.models import ObligationRecord, TransactionItem, TransactionRecord
from accounting_core.paths import ProjectPaths
from accounting_core.recovery import verify_all_canonical_records
from accounting_core.registry import AccountRegistry
from accounting_core.settlements import update_obligation_terms
from accounting_core.workflow_engine import (
    build_accounting_preview,
    commit_transaction,
)
from test_fixtures import create_seeded_test_registry


def _setup_sandbox(
    tmp_path: Path, *, canonical_start: str = "2027-01-01", years: tuple[int, ...] = (2027,)
) -> tuple[ProjectPaths, AccountRegistry, CategoryCatalog]:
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
            shutil.copy2(
                root / "Scripts" / "Templates" / "Transaction.xlsx",
                paths.account_workbook(acc.relative_folder, yr),
            )
    cat = CategoryCatalog.load(paths.categories_md)
    return paths, reg, cat


def _mk_item(
    desc: str,
    cat: str,
    sub: str,
    price: str,
    *,
    component_type: Optional[str] = None,
    note: Optional[str] = None,
) -> TransactionItem:
    return TransactionItem(
        description=desc,
        category=cat,
        subcategory=sub,
        pre_tax_price=Decimal(price),
        tax_amount=Decimal("0.00"),
        tax_mode="exempt",
        final_price=Decimal(price),
        component_type=component_type,
        note=note,
    )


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
) -> dict:
    preview = build_accounting_preview(
        paths,
        reg,
        cat,
        tx,
        opening_balance_if_uninitialized=opening_balance,
        counterparty_tx=counterparty_tx,
        counterparty_opening_balance=counterparty_opening,
        additional_legs=additional_legs,
        additional_opening_balances=additional_opening_balances,
        settlement_targets=settlement_targets,
    )
    assert preview["validation"]["ok"], f"Preview failed for Tx {tx.transaction_id}: {preview['validation']['errors']}"
    op_doc, ev_hashes = build_canonical_approval_document(
        paths,
        tx,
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
    res = commit_transaction(
        paths,
        reg,
        cat,
        tx,
        opening_balance_if_uninitialized=opening_balance,
        counterparty_tx=counterparty_tx,
        counterparty_opening_balance=counterparty_opening,
        additional_legs=additional_legs,
        additional_opening_balances=additional_opening_balances,
        settlement_targets=settlement_targets,
        commit_approval_id=appr["approval_id"],
        sync_master=True,
    )
    assert res["ok"] is True
    return res


def test_owner_policy_and_shared_split_survive_without_json_sidecar(tmp_path: Path) -> None:
    """Excel remains authoritative for policy and split facts when a supporting JSON file is absent."""
    paths, reg, cat = _setup_sandbox(tmp_path)
    bank = reg.get_account("A006")
    assert bank is not None
    split_details = {
        "method": "weighted_per_item",
        "currency": "MYR",
        "owner_share": "25.00",
        "participants": {"Me": "25.00", "Alex": "15.00"},
    }
    tx = TransactionRecord(
        transaction_id="01",
        account_id=bank.account_id,
        account_display_name=bank.display_name,
        currency=bank.currency,
        transaction_type="shared_payment_advance_received",
        title="Customer Prepayment with Split Metadata",
        summary_description="Synthetic canonical metadata round-trip",
        primary_category="Shared Payments",
        primary_subcategory="Advance",
        local_date=date(2027, 1, 5),
        local_time=time(10, 0, 0),
        country="Synthetic",
        income_cycle="2027-01-01 to 2027-01-31",
        items=[_mk_item("Prepayment", "Shared Payments", "Advance", "40.00")],
        verified_total=Decimal("40.00"),
        balance_before=Decimal("100.00"),
        balance_after=Decimal("140.00"),
        flow_direction="incoming",
        cancellation_policy="Retain only the confirmed earned milestone amount",
        shared_split_details=split_details,
        is_canonical=True,
    )
    _approve_and_commit(paths, reg, cat, tx, opening_balance=Decimal("100.00"))

    sidecar = transaction_json_path(paths.account_evidence_dir(bank.relative_folder, 2027), tx)
    assert sidecar.is_file()
    sidecar.unlink()
    parsed, _ = parse_canonical_workbook(
        paths.account_workbook(bank.relative_folder, 2027), bank, project_root=paths.root
    )
    assert len(parsed) == 1
    assert parsed[0].cancellation_policy == tx.cancellation_policy
    assert parsed[0].shared_split_details == split_details


def test_shared_and_liability_helpers_preserve_native_currency_precision() -> None:
    weighted = solve_weighted_item_splits(
        [{"description": "KWD item", "amount": "1.001", "weights": {"Me": 1, "Alice": 1}}],
        currency="KWD",
    )
    assert weighted["grand_total"] == "1.001"
    assert sum(weighted["totals_decimal"].values()) == Decimal("1.001")
    multi = solve_multi_payer_receipt(
        {"Me": "1.001", "Alice": "0.200"},
        {"Me": "0.700", "Alice": "0.200", "Bob": "0.301"},
        currency="KWD",
    )
    assert multi["total_amount"] == "1.201"
    assert multi["settlements_required"] == [{"from": "Bob", "to": "Me", "amount": "0.301"}]
    payoff = compute_early_payoff_waiver("100.001", "1.001", "18.001", currency="KWD")
    assert payoff["total_cash_payoff"] == "101.002"
    assert payoff["unearned_forecast_interest_waived"] == "18.001"
    cancellation = compute_prepayment_cancellation(
        "400.001", "150.001", "250.000", cancellation_policy="Owner-approved synthetic policy", currency="KWD"
    )
    assert cancellation["remaining_held_funds"] == "0.000"


def test_manual_weighted_and_multi_payer_splits_reach_posting_and_spending(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    """Exercise the interactive collectors, approval/commit, canonical readback, and net spending."""
    import Transaction as transaction_app

    paths, reg, cat = _setup_sandbox(tmp_path)
    bank = reg.get_account("A006")
    assert bank is not None
    mode = 2

    def menu_choice(*_args, **_kwargs):
        return mode

    def int_prompt(text: str, *_args, **_kwargs):
        if "people who paid" in text:
            return 2
        if "participants, including you" in text:
            return 3
        if "owed share" in text:
            return 3
        if "including you" in text:
            return 2
        raise AssertionError(f"Unexpected integer prompt: {text}")

    participant_names = iter(["Alice", "Bob", "Alice", "Bob"])

    def text_prompt(text: str, *_args, **_kwargs):
        return next(participant_names)

    def money_prompt(text: str, *_args, **_kwargs):
        if text.startswith("Independent Receipt") or text.startswith("Independent Bank Deduction"):
            return None
        if "Verified Account Movement" in text:
            return Decimal("120.00") if mode == 2 else Decimal("80.00")
        if "Amount paid from this ledger account" in text:
            return Decimal("80.00")
        if "Amount paid by Alice" in text:
            return Decimal("40.00")
        if "Me's confirmed owed share" in text:
            return Decimal("50.00")
        if "Alice's confirmed owed share" in text:
            return Decimal("40.00")
        if "Bob's confirmed owed share" in text:
            return Decimal("30.00")
        raise AssertionError(f"Unexpected money prompt: {text}")

    def decimal_prompt(text: str, *_args, **_kwargs):
        if "Item 1" in text:
            return {"Me": Decimal("2"), "Alice": Decimal("1"), "Bob": Decimal("1")}[
                text.split("'s share weight", 1)[0].replace("Item 1 — ", "")
            ]
        if "Item 2" in text:
            return {"Me": Decimal("0"), "Alice": Decimal("1"), "Bob": Decimal("0")}[
                text.split("'s share weight", 1)[0].replace("Item 2 — ", "")
            ]
        raise AssertionError(f"Unexpected decimal prompt: {text}")

    monkeypatch.setattr(transaction_app, "_prompt_yes_no", lambda *_args, **_kwargs: False)
    monkeypatch.setattr(transaction_app, "_select_category_interactive", lambda *_args, **_kwargs: ("Basic Needs", "Groceries"))
    monkeypatch.setattr(transaction_app, "_prompt_menu_choice", menu_choice)
    monkeypatch.setattr(transaction_app, "_prompt_int", int_prompt)
    monkeypatch.setattr(transaction_app, "_prompt", text_prompt)
    monkeypatch.setattr(transaction_app, "_prompt_money", money_prompt)
    monkeypatch.setattr(transaction_app, "_prompt_decimal", decimal_prompt)

    weighted = transaction_app._collect_purchase_branch_interactive(
        cat,
        bank,
        "shared_payment_i_paid",
        {
            "expanded_items": [
                {"description": "Shared pizza", "unit_price": "100.00", "tax_mode": "exempt"},
                {"description": "Alice-only drink", "unit_price": "20.00", "tax_mode": "exempt"},
            ]
        },
    )
    assert weighted["shared_split_details"]["owner_share"] == "50.00"
    assert weighted["obligations_payload"] == [
        {"obligation_type": "receivable_shared", "counterparty": "Alice", "currency": "MYR", "original_amount": "45.00"},
        {"obligation_type": "receivable_shared", "counterparty": "Bob", "currency": "MYR", "original_amount": "25.00"},
    ]

    def tx_from_result(tx_id: str, title: str, result: dict, before: Decimal) -> TransactionRecord:
        items = [
            TransactionItem(
                description=str(raw["description"]),
                category=str(raw["category"]),
                subcategory=str(raw["subcategory"]),
                pre_tax_price=Decimal(str(raw["pre_tax_price"])),
                tax_amount=Decimal(str(raw["tax_amount"])) if raw.get("tax_amount") is not None else None,
                tax_mode=str(raw.get("tax_mode") or "unknown"),
                final_price=Decimal(str(raw["final_price"])),
            )
            for raw in result["items_payload"]
        ]
        obligations = [
            ObligationRecord(
                obligation_id=f"OB-{tx_id}-{idx:02d}",
                obligation_type=str(raw["obligation_type"]),
                counterparty=str(raw["counterparty"]),
                currency=str(raw["currency"]),
                original_amount=Decimal(str(raw["original_amount"])),
            )
            for idx, raw in enumerate(result["obligations_payload"], start=1)
        ]
        movement = Decimal(str(result["verified_total"]))
        return TransactionRecord(
            transaction_id=tx_id,
            account_id=bank.account_id,
            account_display_name=bank.display_name,
            currency=bank.currency,
            transaction_type="shared_payment_i_paid",
            title=title,
            summary_description=title,
            primary_category=items[0].category,
            primary_subcategory=items[0].subcategory,
            local_date=date(2027, 1, int(tx_id)),
            local_time=time(10, 0, 0),
            country="Synthetic",
            income_cycle="2027-01-01 to 2027-01-31",
            items=items,
            verified_total=movement,
            balance_before=before,
            balance_after=before - movement,
            flow_direction="outgoing",
            obligations=obligations,
            shared_split_details=result["shared_split_details"],
            is_canonical=True,
        )

    tx_weighted = tx_from_result("01", "Weighted shared receipt", weighted, Decimal("400.00"))
    _approve_and_commit(paths, reg, cat, tx_weighted, opening_balance=Decimal("400.00"))

    mode = 3
    participant_names = iter(["Alice", "Me", "Alice", "Bob"])
    multi = transaction_app._collect_purchase_branch_interactive(
        cat,
        bank,
        "shared_payment_i_paid",
        {"expanded_items": [{"description": "Owner-paid receipt portion", "unit_price": "80.00", "tax_mode": "exempt"}]},
    )
    assert multi["shared_split_details"]["owner_share"] == "50.00"
    assert multi["shared_split_details"]["settlements_required"] == [{"from": "Bob", "to": "Me", "amount": "30.00"}]
    assert multi["obligations_payload"] == [
        {"obligation_type": "receivable_shared", "counterparty": "Bob", "currency": "MYR", "original_amount": "30.00"}
    ]
    tx_multi = tx_from_result("02", "Multi-payer shared receipt", multi, Decimal("280.00"))
    _approve_and_commit(paths, reg, cat, tx_multi)

    debtor_split = solve_multi_payer_receipt(
        {"Me": "80.00", "Alice": "40.00"},
        {"Me": "110.00", "Alice": "0.00", "Bob": "10.00"},
        currency=bank.currency,
    )
    assert {tuple(row.items()) for row in debtor_split["settlements_required"]} == {
        (("from", "Bob"), ("to", "Alice"), ("amount", "10.00")),
        (("from", "Me"), ("to", "Alice"), ("amount", "30.00")),
    }
    payable_tx = TransactionRecord(
        transaction_id="03",
        account_id=bank.account_id,
        account_display_name=bank.display_name,
        currency=bank.currency,
        transaction_type="shared_payment_i_paid",
        title="Multi-payer receipt with owner payable",
        summary_description="Synthetic receipt split leaves a 30.00 payable",
        primary_category="Basic Needs",
        primary_subcategory="Groceries",
        local_date=date(2027, 1, 3),
        local_time=time(10, 0, 0),
        country="Synthetic",
        income_cycle="2027-01-01 to 2027-01-31",
        items=[_mk_item("Owner-paid receipt portion", "Basic Needs", "Groceries", "80.00")],
        verified_total=Decimal("80.00"),
        balance_before=Decimal("200.00"),
        balance_after=Decimal("120.00"),
        flow_direction="outgoing",
        obligations=[
            ObligationRecord(
                obligation_id="OB-03-01",
                obligation_type="payable_shared",
                counterparty="Alice",
                currency=bank.currency,
                original_amount=Decimal("30.00"),
            )
        ],
        shared_split_details={
            "method": "multi_payer_receipt",
            "currency": bank.currency,
            "owner_label": "Me",
            "owner_share": debtor_split["owed_shares"]["Me"],
            "paid_by": debtor_split["payers"],
            "owed_shares": debtor_split["owed_shares"],
            "net_balances": debtor_split["net_balances"],
            "settlements_required": debtor_split["settlements_required"],
            "receipt_total": debtor_split["total_amount"],
        },
        is_canonical=True,
    )
    _approve_and_commit(paths, reg, cat, payable_tx)

    dataset = load_intelligence_dataset(paths, reg, as_of_date=date(2027, 1, 31))
    spending = analyze_spending(dataset)
    assert spending["currencies"]["MYR"]["totals"]["personal_net_spend"] == "210.00"
    parsed, _ = parse_canonical_workbook(paths.account_workbook(bank.relative_folder, 2027), bank, project_root=paths.root)
    assert [tx.shared_split_details["method"] for tx in parsed] == [
        "weighted_per_item",
        "multi_payer_receipt",
        "multi_payer_receipt",
    ]
    assert verify_all_canonical_records(paths, reg)["ok"] is True


def test_manual_customer_prepayment_and_installment_payoff_settlement_workflows(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    """Manual obligation selection reaches explicit cancellation and early-payoff posting events."""
    import Transaction as transaction_app

    paths, reg, cat = _setup_sandbox(tmp_path)
    bank = reg.get_account("A006")
    assert bank is not None
    monkeypatch.setattr("builtins.input", lambda *_args, **_kwargs: "1")
    monkeypatch.setattr(
        transaction_app,
        "_prompt",
        lambda _text, default=None, **_kwargs: default or "Owner-confirmed synthetic policy",
    )
    money_call_count = {"early": 0}

    def money_prompt(text: str, *_args, **_kwargs):
        lowered = text.casefold()
        if "earned under that policy" in lowered:
            return Decimal("150.00")
        if "cash returned" in lowered:
            return Decimal("250.00")
        if "verified settlement amount" in lowered:
            return Decimal("150.00")
        if "accrued interest due" in lowered:
            return Decimal("0.00")
        if "unearned forecast interest" in lowered:
            return Decimal("18.00")
        raise AssertionError(f"Unexpected settlement amount prompt: {text}")

    monkeypatch.setattr(transaction_app, "_prompt_money", money_prompt)
    monkeypatch.setattr(transaction_app, "_prompt_yes_no", lambda *_args, **_kwargs: True)

    prepayment_policy = "Retain only the confirmed earned milestone amount"
    prepayment = TransactionRecord(
        transaction_id="01",
        account_id=bank.account_id,
        account_display_name=bank.display_name,
        currency=bank.currency,
        transaction_type="shared_payment_advance_received",
        title="Customer Prepayment",
        summary_description="Held customer funds",
        primary_category="Shared Payments",
        primary_subcategory="Advance",
        local_date=date(2027, 1, 1),
        local_time=time(10, 0, 0),
        country="Synthetic",
        income_cycle="2027-01-01 to 2027-01-31",
        items=[_mk_item("Held prepayment", "Shared Payments", "Advance", "400.00")],
        verified_total=Decimal("400.00"),
        balance_before=Decimal("5700.00"),
        balance_after=Decimal("6100.00"),
        flow_direction="incoming",
        obligations=[
            ObligationRecord(
                obligation_id="OB-01-01",
                obligation_type="customer_prepayment",
                counterparty="Synthetic Client",
                currency=bank.currency,
                original_amount=Decimal("400.00"),
                policy_terms=prepayment_policy,
            )
        ],
        cancellation_policy=prepayment_policy,
        is_canonical=True,
    )
    _approve_and_commit(paths, reg, cat, prepayment, opening_balance=Decimal("5700.00"))
    prepay_targets, prepay_related, prepay_details = transaction_app._prompt_open_obligations_settlement_interactive(
        paths,
        reg,
        allowed_types=transaction_app._SETTLEMENT_BRANCH_SPECS["shared_payment_repayment_paid"]["allowed_types"],
        currency_filter=bank.currency,
    )
    assert prepay_related == ["01"]
    assert [(target["event_type"], target["amount"]) for target in prepay_targets] == [
        ("settlement", "250.00"),
        ("deposit_applied", "150.00"),
    ]
    assert prepay_details["cancellation_policy"] == prepayment_policy
    cancel_tx = TransactionRecord(
        transaction_id="02",
        account_id=bank.account_id,
        account_display_name=bank.display_name,
        currency=bank.currency,
        transaction_type="shared_payment_repayment_paid",
        title="Return and Recognize Earned Prepayment",
        summary_description="Return 250 and recognize 150 earned",
        primary_category="Shared Payments",
        primary_subcategory="Settlement",
        local_date=date(2027, 1, 2),
        local_time=time(10, 0, 0),
        country="Synthetic",
        income_cycle="2027-01-01 to 2027-01-31",
        items=[_mk_item("Returned prepayment cash", "Shared Payments", "Settlement", "250.00")],
        verified_total=Decimal("250.00"),
        balance_before=Decimal("6100.00"),
        balance_after=Decimal("5850.00"),
        flow_direction="outgoing",
        related_transaction_ids=prepay_related,
        cancellation_policy=prepay_details["cancellation_policy"],
        is_canonical=True,
    )
    _approve_and_commit(paths, reg, cat, cancel_tx, settlement_targets=prepay_targets)

    financed = TransactionRecord(
        transaction_id="03",
        account_id=bank.account_id,
        account_display_name=bank.display_name,
        currency=bank.currency,
        transaction_type="purchase",
        title="Synthetic Installment Purchase",
        summary_description="Financed principal creates installment liability",
        primary_category="Technology",
        primary_subcategory="Electronics",
        local_date=date(2027, 1, 3),
        local_time=time(10, 0, 0),
        country="Synthetic",
        income_cycle="2027-01-01 to 2027-01-31",
        items=[_mk_item("Financed monitor principal", "Technology", "Electronics", "150.00", component_type="financed_principal")],
        verified_total=Decimal("0.00"),
        balance_before=Decimal("5850.00"),
        balance_after=Decimal("5850.00"),
        flow_direction="outgoing",
        obligations=[
            ObligationRecord(
                obligation_id="OB-03-01",
                obligation_type="installment_payable",
                counterparty="Synthetic BNPL",
                currency=bank.currency,
                original_amount=Decimal("150.00"),
                unearned_forecast_interest=Decimal("18.00"),
            )
        ],
        is_canonical=True,
    )
    _approve_and_commit(paths, reg, cat, financed)

    early_targets, early_related, early_details = transaction_app._prompt_open_obligations_settlement_interactive(
        paths,
        reg,
        allowed_types=transaction_app._SETTLEMENT_BRANCH_SPECS["loan_repayment_paid"]["allowed_types"],
        currency_filter=bank.currency,
    )
    assert early_related == ["03"]
    assert [(target.get("event_type", "settlement"), target["amount"]) for target in early_targets] == [
        ("settlement", "150.00"),
        ("waiver", "0.00"),
    ]
    assert early_targets[1]["unearned_forecast_interest"] == "18.00"
    assert early_details["accrued_interest"] == Decimal("0.00")
    payoff_tx = TransactionRecord(
        transaction_id="04",
        account_id=bank.account_id,
        account_display_name=bank.display_name,
        currency=bank.currency,
        transaction_type="loan_repayment_paid",
        title="Early Installment Payoff",
        summary_description="Close confirmed principal and waive unearned forecast interest",
        primary_category="Loans",
        primary_subcategory="Repayment",
        local_date=date(2027, 1, 4),
        local_time=time(10, 0, 0),
        country="Synthetic",
        income_cycle="2027-01-01 to 2027-01-31",
        items=[_mk_item("Confirmed principal", "Loans", "Repayment", "150.00", component_type="principal")],
        verified_total=Decimal("150.00"),
        balance_before=Decimal("5850.00"),
        balance_after=Decimal("5700.00"),
        flow_direction="outgoing",
        related_transaction_ids=early_related,
        is_canonical=True,
    )
    _approve_and_commit(paths, reg, cat, payoff_tx, settlement_targets=early_targets)

    all_obligations = [
        row for row in transaction_app.find_all_obligations(paths, reg, only_open=False)
        if row["obligation"].obligation_id == "OB-03-01"
    ]
    assert len(all_obligations) == 1
    assert all_obligations[0]["obligation"].status == "RESOLVED"
    assert all_obligations[0]["obligation"].unearned_forecast_interest == Decimal("18.00")
    assert verify_all_canonical_records(paths, reg)["ok"] is True


def test_041_to_049_060_credit_cards_overdrafts_bnpl_and_mortgage_escrow(tmp_path: Path) -> None:
    """Scenarios 041, 042, 043, 044, 045, 046, 047, 048, 049, 060."""
    paths, reg, cat = _setup_sandbox(tmp_path)
    bank = reg.get_account("A006")  # Maybank MYR
    bank2 = reg.get_account("A007")  # Touch 'n Go MYR (used for overdraft test 049)
    cash_myr = reg.get_account("A010")  # Physical Cash MYR
    assert bank and bank2 and cash_myr

    # Create Credit Card A, Credit Card B (for balance transfer 045), and Mortgage Escrow account (060)
    cc_a = reg.add_account("Maybank", "Visa Credit Card", "MYR", account_type="Credit Card", year=2027, approved=True)
    cc_b = reg.add_account("CIMB", "Mastercard Credit", "MYR", account_type="Credit Card", year=2027, approved=True)
    escrow = reg.add_account("HomeBank", "Mortgage Escrow", "MYR", account_type="Escrow", year=2027, approved=True)

    # 041: Credit card purchase (200.00) posts Jan 2 (spend once; CC bal 0 -> -200); bill paid Feb 2 reduces liability without double spend!
    tx01 = TransactionRecord(
        transaction_id="01", account_id=cc_a.account_id, account_display_name=cc_a.display_name, currency="MYR",
        transaction_type="purchase", title="Laptop Stand on CC", summary_description="CC purchase",
        primary_category="Technology", primary_subcategory="Computer Accessories",
        local_date=date(2027, 1, 2), local_time=time(10, 0, 0), country="Malaysia",
        income_cycle="2027-01-01 to 2027-01-31",
        items=[_mk_item("Laptop Stand", "Technology", "Computer Accessories", "200.00")],
        verified_total=Decimal("200.00"), balance_before=Decimal("0.00"), balance_after=Decimal("-200.00"),
        flow_direction="outgoing", is_canonical=True,
    )
    _approve_and_commit(paths, reg, cat, tx01, opening_balance=Decimal("0.00"))

    # 042: Only card minimum (50.00) paid from Bank (1000 -> 950; CC -200 -> -150), then interest (8.50) charged separately (CC -150 -> -158.50)
    tx02_out = TransactionRecord(
        transaction_id="02", account_id=bank.account_id, account_display_name=bank.display_name, currency="MYR",
        transaction_type="internal_transfer", title="CC Minimum Payment", summary_description="Min payment",
        primary_category="Transfers", primary_subcategory="Internal Transfer",
        local_date=date(2027, 1, 15), local_time=time(10, 0, 0), country="Malaysia",
        income_cycle="2027-01-01 to 2027-01-31",
        items=[_mk_item("CC Minimum Payment", "Transfers", "Internal Transfer", "50.00")],
        verified_total=Decimal("50.00"), balance_before=Decimal("1000.00"), balance_after=Decimal("950.00"),
        flow_direction="outgoing", counterparty_account_id=cc_a.account_id, counterparty_account_display=cc_a.display_name,
        counterparty_currency="MYR", counterparty_amount=Decimal("50.00"), is_canonical=True,
    )
    tx02_in = TransactionRecord(
        transaction_id="02", account_id=cc_a.account_id, account_display_name=cc_a.display_name, currency="MYR",
        transaction_type="internal_transfer", title="CC Minimum Payment", summary_description="Min payment",
        primary_category="Transfers", primary_subcategory="Internal Transfer",
        local_date=date(2027, 1, 15), local_time=time(10, 0, 0), country="Malaysia",
        income_cycle="2027-01-01 to 2027-01-31",
        items=[_mk_item("CC Minimum Payment", "Transfers", "Internal Transfer", "50.00")],
        verified_total=Decimal("50.00"), balance_before=Decimal("-200.00"), balance_after=Decimal("-150.00"),
        flow_direction="incoming", counterparty_account_id=bank.account_id, counterparty_account_display=bank.display_name,
        counterparty_currency="MYR", counterparty_amount=Decimal("50.00"), is_canonical=True,
    )
    _approve_and_commit(paths, reg, cat, tx02_out, opening_balance=Decimal("1000.00"), counterparty_tx=tx02_in)

    tx03_int = TransactionRecord(
        transaction_id="03", account_id=cc_a.account_id, account_display_name=cc_a.display_name, currency="MYR",
        transaction_type="financial_charge", title="CC Statement Interest", summary_description="Card interest",
        primary_category="Financial Charges", primary_subcategory="Interest",
        local_date=date(2027, 1, 16), local_time=time(10, 0, 0), country="Malaysia",
        income_cycle="2027-01-01 to 2027-01-31",
        items=[_mk_item("Card Interest Charge", "Financial Charges", "Interest", "8.50", component_type="interest")],
        verified_total=Decimal("8.50"), balance_before=Decimal("-150.00"), balance_after=Decimal("-158.50"),
        flow_direction="outgoing", is_canonical=True,
    )
    _approve_and_commit(paths, reg, cat, tx03_int)

    # 044: Card payment (100.00) made then returned NSF -> restores liability + separate 25.00 NSF fee
    tx04_out = TransactionRecord(
        transaction_id="04", account_id=bank.account_id, account_display_name=bank.display_name, currency="MYR",
        transaction_type="internal_transfer", title="CC Payment Attempt", summary_description="Pay CC",
        primary_category="Transfers", primary_subcategory="Internal Transfer",
        local_date=date(2027, 1, 17), local_time=time(9, 0, 0), country="Malaysia",
        income_cycle="2027-01-01 to 2027-01-31",
        items=[_mk_item("CC Payment", "Transfers", "Internal Transfer", "100.00")],
        verified_total=Decimal("100.00"), balance_before=Decimal("950.00"), balance_after=Decimal("850.00"),
        flow_direction="outgoing", counterparty_account_id=cc_a.account_id, counterparty_account_display=cc_a.display_name,
        counterparty_currency="MYR", counterparty_amount=Decimal("100.00"), is_canonical=True,
    )
    tx04_in = TransactionRecord(
        transaction_id="04", account_id=cc_a.account_id, account_display_name=cc_a.display_name, currency="MYR",
        transaction_type="internal_transfer", title="CC Payment Attempt", summary_description="Pay CC",
        primary_category="Transfers", primary_subcategory="Internal Transfer",
        local_date=date(2027, 1, 17), local_time=time(9, 0, 0), country="Malaysia",
        income_cycle="2027-01-01 to 2027-01-31",
        items=[_mk_item("CC Payment", "Transfers", "Internal Transfer", "100.00")],
        verified_total=Decimal("100.00"), balance_before=Decimal("-158.50"), balance_after=Decimal("-58.50"),
        flow_direction="incoming", counterparty_account_id=bank.account_id, counterparty_account_display=bank.display_name,
        counterparty_currency="MYR", counterparty_amount=Decimal("100.00"), is_canonical=True,
    )
    _approve_and_commit(paths, reg, cat, tx04_out, counterparty_tx=tx04_in)
    # NSF return reverses the payment back (CC -58.50 -> -158.50; Bank 850 -> 950) + separate 25.00 NSF fee on CC (-158.50 -> -183.50)
    tx05_rev_cc = TransactionRecord(
        transaction_id="05", account_id=cc_a.account_id, account_display_name=cc_a.display_name, currency="MYR",
        transaction_type="internal_transfer", title="NSF Card Payment Reversal", summary_description="Returned NSF",
        primary_category="Transfers", primary_subcategory="Internal Transfer",
        local_date=date(2027, 1, 18), local_time=time(9, 0, 0), country="Malaysia",
        income_cycle="2027-01-01 to 2027-01-31",
        items=[_mk_item("Returned CC Payment", "Transfers", "Internal Transfer", "100.00")],
        verified_total=Decimal("100.00"), balance_before=Decimal("-58.50"), balance_after=Decimal("-158.50"),
        flow_direction="outgoing", counterparty_account_id=bank.account_id, counterparty_account_display=bank.display_name,
        counterparty_currency="MYR", counterparty_amount=Decimal("100.00"), related_transaction_ids=["04"], is_canonical=True,
    )
    tx05_rev_bk = TransactionRecord(
        transaction_id="05", account_id=bank.account_id, account_display_name=bank.display_name, currency="MYR",
        transaction_type="internal_transfer", title="NSF Card Payment Reversal", summary_description="Returned NSF",
        primary_category="Transfers", primary_subcategory="Internal Transfer",
        local_date=date(2027, 1, 18), local_time=time(9, 0, 0), country="Malaysia",
        income_cycle="2027-01-01 to 2027-01-31",
        items=[_mk_item("Returned CC Payment", "Transfers", "Internal Transfer", "100.00")],
        verified_total=Decimal("100.00"), balance_before=Decimal("850.00"), balance_after=Decimal("950.00"),
        flow_direction="incoming", counterparty_account_id=cc_a.account_id, counterparty_account_display=cc_a.display_name,
        counterparty_currency="MYR", counterparty_amount=Decimal("100.00"), related_transaction_ids=["04"], is_canonical=True,
    )
    _approve_and_commit(paths, reg, cat, tx05_rev_cc, counterparty_tx=tx05_rev_bk)
    tx06_nsf = TransactionRecord(
        transaction_id="06", account_id=cc_a.account_id, account_display_name=cc_a.display_name, currency="MYR",
        transaction_type="financial_charge", title="Returned Payment Fee", summary_description="NSF fee",
        primary_category="Financial Charges", primary_subcategory="Late Fees",
        local_date=date(2027, 1, 18), local_time=time(9, 0, 5), country="Malaysia",
        income_cycle="2027-01-01 to 2027-01-31",
        items=[_mk_item("NSF Returned Payment Fee", "Financial Charges", "Late Fees", "25.00")],
        verified_total=Decimal("25.00"), balance_before=Decimal("-158.50"), balance_after=Decimal("-183.50"),
        flow_direction="outgoing", related_transaction_ids=["04", "05"], is_canonical=True,
    )
    _approve_and_commit(paths, reg, cat, tx06_nsf)

    # 045: Balance transfer moves 183.50 debt from CC_A to CC_B + linked 5.50 transfer fee on CC_B -> CC_A=0.00, CC_B=-189.00, ONLY 5.50 is new spend!
    tx07_bt_out = TransactionRecord(
        transaction_id="07", account_id=cc_b.account_id, account_display_name=cc_b.display_name, currency="MYR",
        transaction_type="internal_transfer", title="Balance Transfer CC_B -> CC_A", summary_description="Debt transfer principal",
        primary_category="Transfers", primary_subcategory="Internal Transfer",
        local_date=date(2027, 1, 19), local_time=time(10, 0, 0), country="Malaysia",
        income_cycle="2027-01-01 to 2027-01-31",
        items=[_mk_item("Balance Transfer Principal", "Transfers", "Internal Transfer", "183.50")],
        verified_total=Decimal("183.50"), balance_before=Decimal("0.00"), balance_after=Decimal("-183.50"),
        flow_direction="outgoing", counterparty_account_id=cc_a.account_id, counterparty_account_display=cc_a.display_name,
        counterparty_currency="MYR", counterparty_amount=Decimal("183.50"), is_canonical=True,
    )
    tx07_bt_in = TransactionRecord(
        transaction_id="07", account_id=cc_a.account_id, account_display_name=cc_a.display_name, currency="MYR",
        transaction_type="internal_transfer", title="Balance Transfer CC_B -> CC_A", summary_description="Debt paid off",
        primary_category="Transfers", primary_subcategory="Internal Transfer",
        local_date=date(2027, 1, 19), local_time=time(10, 0, 0), country="Malaysia",
        income_cycle="2027-01-01 to 2027-01-31",
        items=[_mk_item("Balance Transfer Principal", "Transfers", "Internal Transfer", "183.50")],
        verified_total=Decimal("183.50"), balance_before=Decimal("-183.50"), balance_after=Decimal("0.00"),
        flow_direction="incoming", counterparty_account_id=cc_b.account_id, counterparty_account_display=cc_b.display_name,
        counterparty_currency="MYR", counterparty_amount=Decimal("183.50"), is_canonical=True,
    )
    _approve_and_commit(paths, reg, cat, tx07_bt_out, opening_balance=Decimal("0.00"), counterparty_tx=tx07_bt_in)
    tx07b_fee = TransactionRecord(
        transaction_id="08", account_id=cc_b.account_id, account_display_name=cc_b.display_name, currency="MYR",
        transaction_type="financial_charge", title="Balance Transfer Fee", summary_description="Transfer fee",
        primary_category="Financial Charges", primary_subcategory="Origination Fees",
        local_date=date(2027, 1, 19), local_time=time(10, 0, 5), country="Malaysia",
        income_cycle="2027-01-01 to 2027-01-31",
        items=[_mk_item("Balance Transfer Fee", "Financial Charges", "Origination Fees", "5.50")],
        verified_total=Decimal("5.50"), balance_before=Decimal("-183.50"), balance_after=Decimal("-189.00"),
        flow_direction="outgoing", related_transaction_ids=["07"], is_canonical=True,
    )
    _approve_and_commit(paths, reg, cat, tx07b_fee)

    # 043: Overpayment to CC_A (+25.00 from Bank: 950 -> 925; CC_A 0.00 -> +25.00 positive credit balance, NOT bank cash!)
    tx08_op_out = TransactionRecord(
        transaction_id="09", account_id=bank.account_id, account_display_name=bank.display_name, currency="MYR",
        transaction_type="internal_transfer", title="CC Overpayment", summary_description="Overpay CC_A",
        primary_category="Transfers", primary_subcategory="Internal Transfer",
        local_date=date(2027, 1, 20), local_time=time(10, 0, 0), country="Malaysia",
        income_cycle="2027-01-01 to 2027-01-31",
        items=[_mk_item("CC Overpayment", "Transfers", "Internal Transfer", "25.00")],
        verified_total=Decimal("25.00"), balance_before=Decimal("950.00"), balance_after=Decimal("925.00"),
        flow_direction="outgoing", counterparty_account_id=cc_a.account_id, counterparty_account_display=cc_a.display_name,
        counterparty_currency="MYR", counterparty_amount=Decimal("25.00"), is_canonical=True,
    )
    tx08_op_in = TransactionRecord(
        transaction_id="09", account_id=cc_a.account_id, account_display_name=cc_a.display_name, currency="MYR",
        transaction_type="internal_transfer", title="CC Overpayment", summary_description="Credit balance",
        primary_category="Transfers", primary_subcategory="Internal Transfer",
        local_date=date(2027, 1, 20), local_time=time(10, 0, 0), country="Malaysia",
        income_cycle="2027-01-01 to 2027-01-31",
        items=[_mk_item("CC Overpayment", "Transfers", "Internal Transfer", "25.00")],
        verified_total=Decimal("25.00"), balance_before=Decimal("0.00"), balance_after=Decimal("25.00"),
        flow_direction="incoming", counterparty_account_id=bank.account_id, counterparty_account_display=bank.display_name,
        counterparty_currency="MYR", counterparty_amount=Decimal("25.00"), is_canonical=True,
    )
    _approve_and_commit(paths, reg, cat, tx08_op_out, counterparty_tx=tx08_op_in)

    # 046: Card cash advance from CC_B -> Physical Cash MYR (50.00): creates cash (+50) & CC liability (-189 -> -239), ZERO income!
    tx09_ca_out = TransactionRecord(
        transaction_id="10", account_id=cc_b.account_id, account_display_name=cc_b.display_name, currency="MYR",
        transaction_type="cash_withdrawal", title="CC Cash Advance", summary_description="ATM cash advance",
        primary_category="Transfers", primary_subcategory="Cash Withdrawal",
        local_date=date(2027, 1, 21), local_time=time(10, 0, 0), country="Malaysia",
        income_cycle="2027-01-01 to 2027-01-31",
        items=[_mk_item("Cash Advance Principal", "Transfers", "Cash Withdrawal", "50.00")],
        verified_total=Decimal("50.00"), balance_before=Decimal("-189.00"), balance_after=Decimal("-239.00"),
        flow_direction="outgoing", counterparty_account_id=cash_myr.account_id, counterparty_account_display=cash_myr.display_name,
        counterparty_currency="MYR", counterparty_amount=Decimal("50.00"), is_canonical=True,
    )
    tx09_ca_in = TransactionRecord(
        transaction_id="10", account_id=cash_myr.account_id, account_display_name=cash_myr.display_name, currency="MYR",
        transaction_type="cash_withdrawal", title="CC Cash Advance", summary_description="Physical cash received",
        primary_category="Transfers", primary_subcategory="Cash Withdrawal",
        local_date=date(2027, 1, 21), local_time=time(10, 0, 0), country="Malaysia",
        income_cycle="2027-01-01 to 2027-01-31",
        items=[_mk_item("Cash Advance Received", "Transfers", "Cash Withdrawal", "50.00")],
        verified_total=Decimal("50.00"), balance_before=Decimal("0.00"), balance_after=Decimal("50.00"),
        flow_direction="incoming", counterparty_account_id=cc_b.account_id, counterparty_account_display=cc_b.display_name,
        counterparty_currency="MYR", counterparty_amount=Decimal("50.00"), is_canonical=True,
    )
    _approve_and_commit(paths, reg, cat, tx09_ca_out, counterparty_tx=tx09_ca_in, counterparty_opening=Decimal("0.00"))

    # 047 & 048: BNPL purchase (300.00 total: 100.00 cash down + 200.00 financed_principal installment_payable),
    # installment 1 (50.00), then early payoff (150.00 principal closed + 18.00 unearned forecast interest waived!)
    ob_bnpl = ObligationRecord(
        obligation_id="OB-11-01", obligation_type="installment_payable", counterparty="BNPL Corp",
        currency="MYR", original_amount=Decimal("200.00"),
    )
    tx10_bnpl = TransactionRecord(
        transaction_id="11", account_id=bank.account_id, account_display_name=bank.display_name, currency="MYR",
        transaction_type="purchase", title="BNPL Monitor", summary_description="100 down + 200 BNPL",
        primary_category="Technology", primary_subcategory="Electronics",
        local_date=date(2027, 1, 22), local_time=time(10, 0, 0), country="Malaysia",
        income_cycle="2027-01-01 to 2027-01-31",
        items=[
            _mk_item("Monitor Down Payment", "Technology", "Electronics", "100.00"),
            _mk_item("Monitor BNPL Financed", "Technology", "Electronics", "200.00", component_type="financed_principal"),
        ],
        verified_total=Decimal("100.00"), balance_before=Decimal("925.00"), balance_after=Decimal("825.00"),
        flow_direction="outgoing", obligations=[ob_bnpl], is_canonical=True,
    )
    _approve_and_commit(paths, reg, cat, tx10_bnpl)
    tx11_inst = TransactionRecord(
        transaction_id="12", account_id=bank.account_id, account_display_name=bank.display_name, currency="MYR",
        transaction_type="loan_repayment_paid", title="BNPL Installment 1", summary_description="Installment 1",
        primary_category="Loans", primary_subcategory="Repayment",
        local_date=date(2027, 1, 23), local_time=time(10, 0, 0), country="Malaysia",
        income_cycle="2027-01-01 to 2027-01-31",
        items=[_mk_item("BNPL Principal 1", "Loans", "Repayment", "50.00", component_type="principal")],
        verified_total=Decimal("50.00"), balance_before=Decimal("825.00"), balance_after=Decimal("775.00"),
        flow_direction="outgoing", related_transaction_ids=["11"], is_canonical=True,
    )
    _approve_and_commit(
        paths, reg, cat, tx11_inst,
        settlement_targets=[{"original_tx_id": "11", "obligation_id": "OB-11-01", "amount": "50.00"}],
    )
    waiver_calc = compute_early_payoff_waiver("150.00", "0.00", "18.00")
    assert waiver_calc["unearned_forecast_interest_waived"] == "18.00"
    tx12_payoff = TransactionRecord(
        transaction_id="13", account_id=bank.account_id, account_display_name=bank.display_name, currency="MYR",
        transaction_type="loan_repayment_paid", title="BNPL Early Payoff", summary_description="Close remaining 150 + waive 18 unearned interest",
        primary_category="Loans", primary_subcategory="Repayment",
        local_date=date(2027, 1, 24), local_time=time(10, 0, 0), country="Malaysia",
        income_cycle="2027-01-01 to 2027-01-31",
        items=[_mk_item("BNPL Final Principal", "Loans", "Repayment", "150.00", component_type="principal")],
        verified_total=Decimal("150.00"), balance_before=Decimal("775.00"), balance_after=Decimal("625.00"),
        flow_direction="outgoing", related_transaction_ids=["11"], is_canonical=True,
    )
    _approve_and_commit(
        paths, reg, cat, tx12_payoff,
        settlement_targets=[
            {"original_tx_id": "11", "obligation_id": "OB-11-01", "amount": "150.00"},
            {"original_tx_id": "11", "obligation_id": "OB-11-01", "amount": "0.00", "event_type": "waiver", "unearned_forecast_interest": "18.00", "note": "Waived unearned forecast interest 18.00 MYR"},
        ],
    )

    # 049: Bank balance (A007) goes negative (20 -> -30 overdraft) & overdraft interest (-4.00 -> -34.00) charged separately!
    tx13_od = TransactionRecord(
        transaction_id="14", account_id=bank2.account_id, account_display_name=bank2.display_name, currency="MYR",
        transaction_type="purchase", title="Emergency Overdraft Groceries", summary_description="Overdraft spend",
        primary_category="Basic Needs", primary_subcategory="Groceries",
        local_date=date(2027, 1, 25), local_time=time(10, 0, 0), country="Malaysia",
        income_cycle="2027-01-01 to 2027-01-31",
        items=[_mk_item("Groceries", "Basic Needs", "Groceries", "50.00")],
        verified_total=Decimal("50.00"), balance_before=Decimal("20.00"), balance_after=Decimal("-30.00"),
        flow_direction="outgoing", is_canonical=True,
    )
    _approve_and_commit(paths, reg, cat, tx13_od, opening_balance=Decimal("20.00"))
    tx14_od_int = TransactionRecord(
        transaction_id="15", account_id=bank2.account_id, account_display_name=bank2.display_name, currency="MYR",
        transaction_type="financial_charge", title="Overdraft Interest", summary_description="OD interest",
        primary_category="Financial Charges", primary_subcategory="Interest",
        local_date=date(2027, 1, 26), local_time=time(10, 0, 0), country="Malaysia",
        income_cycle="2027-01-01 to 2027-01-31",
        items=[_mk_item("Overdraft Interest", "Financial Charges", "Interest", "4.00", component_type="interest")],
        verified_total=Decimal("4.00"), balance_before=Decimal("-30.00"), balance_after=Decimal("-34.00"),
        flow_direction="outgoing", is_canonical=True,
    )
    _approve_and_commit(paths, reg, cat, tx14_od_int)

    # 060: Mortgage debit (principal 200 + interest 60 + escrow reserve 40 = 300), then Escrow pays Property Insurance (40) ONCE!
    ob_mort = ObligationRecord(
        obligation_id="OB-16-01", obligation_type="loan_payable", counterparty="HomeBank Mortgage",
        currency="MYR", original_amount=Decimal("5000.00"),
    )
    tx15_open_m = TransactionRecord(
        transaction_id="16", account_id=bank.account_id, account_display_name=bank.display_name, currency="MYR",
        transaction_type="opening_obligation", title="Carry-In Mortgage Principal", summary_description="Opening mortgage",
        primary_category="Loans", primary_subcategory="Borrowed",
        local_date=date(2027, 1, 26), local_time=time(11, 0, 0), country="Malaysia",
        income_cycle="2027-01-01 to 2027-01-31",
        items=[_mk_item("Opening Mortgage Principal", "Loans", "Borrowed", "5000.00")],
        verified_total=Decimal("5000.00"), balance_before=Decimal("625.00"), balance_after=Decimal("625.00"),
        flow_direction="non_monetary", obligations=[ob_mort], is_canonical=True,
    )
    _approve_and_commit(paths, reg, cat, tx15_open_m)
    # Mortgage payment: principal 200 + interest 60 (from Bank 625 -> 365) + separate escrow transfer 40 (Bank 365 -> 325, Escrow 0 -> 40)
    tx16_mort = TransactionRecord(
        transaction_id="17", account_id=bank.account_id, account_display_name=bank.display_name, currency="MYR",
        transaction_type="loan_repayment_paid", title="Mortgage Principal + Interest", summary_description="Monthly mortgage",
        primary_category="Loans", primary_subcategory="Repayment",
        local_date=date(2027, 1, 27), local_time=time(9, 0, 0), country="Malaysia",
        income_cycle="2027-01-01 to 2027-01-31",
        items=[
            _mk_item("Mortgage Principal", "Loans", "Repayment", "200.00", component_type="principal"),
            _mk_item("Mortgage Interest", "Financial Charges", "Interest", "60.00", component_type="interest"),
        ],
        verified_total=Decimal("260.00"), balance_before=Decimal("625.00"), balance_after=Decimal("365.00"),
        flow_direction="outgoing", related_transaction_ids=["16"], is_canonical=True,
    )
    _approve_and_commit(
        paths, reg, cat, tx16_mort,
        settlement_targets=[{"original_tx_id": "16", "obligation_id": "OB-16-01", "amount": "200.00"}],
    )
    tx17_esc_out = TransactionRecord(
        transaction_id="18", account_id=bank.account_id, account_display_name=bank.display_name, currency="MYR",
        transaction_type="internal_transfer", title="Mortgage Escrow Funding", summary_description="Escrow reserve",
        primary_category="Transfers", primary_subcategory="Internal Transfer",
        local_date=date(2027, 1, 27), local_time=time(9, 0, 5), country="Malaysia",
        income_cycle="2027-01-01 to 2027-01-31",
        items=[_mk_item("Escrow Reserve", "Housing", "Escrow", "40.00", component_type="escrow")],
        verified_total=Decimal("40.00"), balance_before=Decimal("365.00"), balance_after=Decimal("325.00"),
        flow_direction="outgoing", counterparty_account_id=escrow.account_id, counterparty_account_display=escrow.display_name,
        counterparty_currency="MYR", counterparty_amount=Decimal("40.00"), is_canonical=True,
    )
    tx17_esc_in = TransactionRecord(
        transaction_id="18", account_id=escrow.account_id, account_display_name=escrow.display_name, currency="MYR",
        transaction_type="internal_transfer", title="Mortgage Escrow Funding", summary_description="Escrow reserve",
        primary_category="Transfers", primary_subcategory="Internal Transfer",
        local_date=date(2027, 1, 27), local_time=time(9, 0, 5), country="Malaysia",
        income_cycle="2027-01-01 to 2027-01-31",
        items=[_mk_item("Escrow Reserve", "Housing", "Escrow", "40.00", component_type="escrow")],
        verified_total=Decimal("40.00"), balance_before=Decimal("0.00"), balance_after=Decimal("40.00"),
        flow_direction="incoming", counterparty_account_id=bank.account_id, counterparty_account_display=bank.display_name,
        counterparty_currency="MYR", counterparty_amount=Decimal("40.00"), is_canonical=True,
    )
    _approve_and_commit(paths, reg, cat, tx17_esc_out, counterparty_tx=tx17_esc_in, counterparty_opening=Decimal("0.00"))
    # Escrow pays insurer 40.00 -> insurance expense recognized ONCE!
    tx18_ins = TransactionRecord(
        transaction_id="19", account_id=escrow.account_id, account_display_name=escrow.display_name, currency="MYR",
        transaction_type="purchase", title="Escrow Payout to Insurer", summary_description="Property insurance",
        primary_category="Housing", primary_subcategory="Property Insurance",
        local_date=date(2027, 1, 28), local_time=time(10, 0, 0), country="Malaysia",
        income_cycle="2027-01-01 to 2027-01-31",
        items=[_mk_item("Property Insurance Premium", "Housing", "Property Insurance", "40.00")],
        verified_total=Decimal("40.00"), balance_before=Decimal("40.00"), balance_after=Decimal("0.00"),
        flow_direction="outgoing", is_canonical=True,
    )
    _approve_and_commit(paths, reg, cat, tx18_ins)

    # Verify exact balances, liabilities, credit balance, overdraft, and spending!
    ds = load_intelligence_dataset(paths, reg, as_of_date=date(2027, 1, 31))
    snap = ds.currency_balance_snapshot()
    assert snap["MYR"]["bank_and_ewallet_balance"] == Decimal("325.00")  # Bank A006 only; overdraft A007 & CC & Escrow NOT mixed!
    assert snap["MYR"]["physical_cash_balance"] == Decimal("50.00")  # From CC cash advance (046)
    assert snap["MYR"]["credit_card_liability"] == Decimal("239.00")  # CC_B -239.00 (045+046)
    assert snap["MYR"]["credit_card_credit_balance"] == Decimal("25.00")  # CC_A +25.00 overpayment (043)
    assert snap["MYR"]["bank_overdraft_liability"] == Decimal("34.00")  # A007 -34.00 overdraft + interest (049)
    assert snap["MYR"]["escrow_balance"] == Decimal("0.00")  # 40 funded - 40 paid to insurer (060)

    debts = analyze_debts(ds)
    assert debts["currencies"]["MYR"]["summary"]["credit_card_liabilities_open"] == "239.00"
    assert debts["currencies"]["MYR"]["summary"]["credit_card_credit_balance"] == "25.00"
    assert debts["currencies"]["MYR"]["summary"]["bank_overdraft_open"] == "34.00"
    assert debts["currencies"]["MYR"]["summary"]["owner_owes_open"] == "4800.00"  # Mortgage 5000 - 200 (BNPL 0.00 closed!)
    ob11 = next(o for o in debts["currencies"]["MYR"]["obligations"] if o["obligation_id"] == "OB-11-01")
    assert ob11["status"] == "RESOLVED" and ob11["unearned_forecast_interest"] == "18.00"

    # Personal net spending:
    # CC purchase 200 + CC interest 8.50 + NSF fee 25 + BT fee 5.50 + BNPL monitor 300 (ONCE!) + OD groceries 50 + OD interest 4 + Mortgage interest 60 + Insurance 40 = 693.00!
    # ZERO double-spend from CC payments, balance transfer principal, cash advance, BNPL installments, mortgage principal, or escrow transfer!
    # ZERO fake income from cash advance!
    sp = analyze_spending(ds)
    assert sp["currencies"]["MYR"]["totals"]["personal_net_spend"] == "693.00"
    assert sp["currencies"]["MYR"]["totals"]["verified_income_total"] == "0.00"

    full_v = verify_all_canonical_records(paths, reg)
    assert full_v["ok"] is True, f"Full verify failed: {full_v}"


def test_051_to_059_098_loans_rates_capitalization_deposits_and_insurance(tmp_path: Path) -> None:
    """Scenarios 051, 052, 053, 054, 055, 056, 057, 058, 059, 098."""
    paths, reg, cat = _setup_sandbox(tmp_path)
    bank_myr = reg.get_account("A006")
    bank_sar = reg.get_account("A001")
    assert bank_myr and bank_sar

    # 098: Pre-start refundable security deposit (500.00 MYR) carried in on day 1 with ZERO cash movement!
    ob_pre_dep = ObligationRecord(
        obligation_id="OB-01-01", obligation_type="deposit_recoverable", counterparty="Landlord A",
        currency="MYR", original_amount=Decimal("500.00"),
    )
    tx01_open = TransactionRecord(
        transaction_id="01", account_id=bank_myr.account_id, account_display_name=bank_myr.display_name, currency="MYR",
        transaction_type="opening_obligation", title="Pre-Start Rental Deposit Carry-In", summary_description="Open deposit on day 1",
        primary_category="Refundable Deposits", primary_subcategory="Deposit Paid",
        local_date=date(2027, 1, 1), local_time=time(0, 1, 0), country="Malaysia",
        income_cycle="2027-01-01 to 2027-01-31",
        items=[_mk_item("Carried-In Deposit Landlord A", "Refundable Deposits", "Deposit Paid", "500.00")],
        verified_total=Decimal("500.00"), balance_before=Decimal("1000.00"), balance_after=Decimal("1000.00"),
        flow_direction="non_monetary", obligations=[ob_pre_dep], is_canonical=True,
    )
    _approve_and_commit(paths, reg, cat, tx01_open, opening_balance=Decimal("1000.00"))

    # 051: Loan disbursed (gross 1000.00 MYR) after lender withholds 50.00 origination fee -> net cash +950.00, loan_payable 1000.00, spend 50.00!
    ob_loan = ObligationRecord(
        obligation_id="OB-02-01", obligation_type="loan_payable", counterparty="BankLoan Co",
        currency="MYR", original_amount=Decimal("1000.00"), due_date="2027-12-31",
        rate_history=[{"effective_date": "2027-01-02", "annual_rate_pct": "6.0"}],
    )
    tx02_loan = TransactionRecord(
        transaction_id="02", account_id=bank_myr.account_id, account_display_name=bank_myr.display_name, currency="MYR",
        transaction_type="loan_borrowed", title="Personal Loan Disbursement", summary_description="Gross 1000 less 50 origination fee",
        primary_category="Loans", primary_subcategory="Borrowed",
        local_date=date(2027, 1, 2), local_time=time(10, 0, 0), country="Malaysia",
        income_cycle="2027-01-01 to 2027-01-31",
        items=[
            _mk_item("Gross Loan Principal", "Loans", "Borrowed", "1000.00", component_type="gross"),
            _mk_item("Withheld Origination Fee", "Financial Charges", "Origination Fees", "50.00", component_type="deduction"),
        ],
        verified_total=Decimal("950.00"), balance_before=Decimal("1000.00"), balance_after=Decimal("1950.00"),
        flow_direction="incoming", obligations=[ob_loan], is_canonical=True,
    )
    _approve_and_commit(paths, reg, cat, tx02_loan)

    # 052: Loan payment contains principal (200) + interest (15) + late charge (10) = 225.00
    tx03_pay = TransactionRecord(
        transaction_id="03", account_id=bank_myr.account_id, account_display_name=bank_myr.display_name, currency="MYR",
        transaction_type="loan_repayment_paid", title="Loan Payment #1", summary_description="Principal + interest + late fee",
        primary_category="Loans", primary_subcategory="Repayment",
        local_date=date(2027, 1, 10), local_time=time(10, 0, 0), country="Malaysia",
        income_cycle="2027-01-01 to 2027-01-31",
        items=[
            _mk_item("Loan Principal", "Loans", "Repayment", "200.00", component_type="principal"),
            _mk_item("Loan Interest", "Financial Charges", "Interest", "15.00", component_type="interest"),
            _mk_item("Late Charge", "Financial Charges", "Late Fees", "10.00", component_type="fee"),
        ],
        verified_total=Decimal("225.00"), balance_before=Decimal("1950.00"), balance_after=Decimal("1725.00"),
        flow_direction="outgoing", related_transaction_ids=["02"], is_canonical=True,
    )
    _approve_and_commit(
        paths, reg, cat, tx03_pay,
        settlement_targets=[{"original_tx_id": "02", "obligation_id": "OB-02-01", "amount": "200.00"}],
    )

    # 053 & 055: Variable rate changes mid-term (6.0% -> 7.5% eff 2027-03-01) & lender reschedules missed payment extending maturity to 2028-02-28!
    t53 = update_obligation_terms(
        paths, reg, "02", "OB-02-01", approved=True,
        rate_change={"effective_date": "2027-03-01", "annual_rate_pct": "7.5", "note": "Central bank rate hike"},
        schedule_amendment={"effective_date": "2027-01-12", "new_remaining_months": 12, "new_maturity_date": "2028-02-28", "reason": "Missed payment rescheduled"},
        effective_date="2027-01-12",
    )
    assert len(t53["rate_history"]) == 2
    assert t53["due_date"] == "2028-02-28"
    proj = compute_variable_rate_loan_projection(
        "800.00", 10, t53["rate_history"], projection_start=date(2027, 1, 15), schedule_amendments=t53["schedule_amendments"]
    )
    assert proj["installments_count"] == 12
    assert proj["maturity_date"] == "2028-02-28"
    assert proj["schedule"][0]["annual_rate_pct"] == "6.0"
    assert proj["schedule"][1]["annual_rate_pct"] == "7.5"

    # 054: Payment holiday capitalizes 30.00 MYR interest -> increases loan_payable from 800 -> 830 with ZERO cash debit!
    tx04_cap = TransactionRecord(
        transaction_id="04", account_id=bank_myr.account_id, account_display_name=bank_myr.display_name, currency="MYR",
        transaction_type="obligation_adjustment", title="Payment Holiday Capitalized Interest", summary_description="Capitalize 30 MYR",
        primary_category="Financial Charges", primary_subcategory="Interest",
        local_date=date(2027, 1, 15), local_time=time(10, 0, 0), country="Malaysia",
        income_cycle="2027-01-01 to 2027-01-31",
        items=[_mk_item("Capitalized Holiday Interest", "Financial Charges", "Interest", "30.00")],
        verified_total=Decimal("30.00"), balance_before=Decimal("1725.00"), balance_after=Decimal("1725.00"),
        flow_direction="non_monetary", related_transaction_ids=["02"], is_canonical=True,
    )
    _approve_and_commit(
        paths, reg, cat, tx04_cap,
        settlement_targets=[{"original_tx_id": "02", "obligation_id": "OB-02-01", "amount": "30.00", "event_type": "capitalized_interest"}],
    )

    # 056: Borrower repays part of MYR loan using SAR account (100 SAR settles 130.00 MYR principal -> loan remaining 830 - 130 = 700 MYR!)
    tx05_xrep = TransactionRecord(
        transaction_id="05", account_id=bank_sar.account_id, account_display_name=bank_sar.display_name, currency="SAR",
        transaction_type="loan_repayment_paid", title="Cross-Currency Loan Repayment", summary_description="100 SAR settles 130 MYR",
        primary_category="Loans", primary_subcategory="Repayment",
        local_date=date(2027, 1, 18), local_time=time(10, 0, 0), country="Malaysia",
        income_cycle="2027-01-01 to 2027-01-31",
        items=[_mk_item("Cross-Currency Principal", "Loans", "Repayment", "100.00", component_type="principal")],
        verified_total=Decimal("100.00"), balance_before=Decimal("500.00"), balance_after=Decimal("400.00"),
        flow_direction="outgoing", related_transaction_ids=["02"], is_canonical=True,
    )
    _approve_and_commit(
        paths, reg, cat, tx05_xrep, opening_balance=Decimal("500.00"),
        settlement_targets=[{"original_tx_id": "02", "obligation_id": "OB-02-01", "amount": "130.00", "allow_cross_currency": True}],
    )

    # 058: Refundable deposit (500.00) transferred/novated from Landlord A -> Landlord B (ZERO cash movement, doesn't inflate cash repayments!)
    ob_landlord_b = ObligationRecord(
        obligation_id="OB-06-01", obligation_type="deposit_recoverable", counterparty="Landlord B",
        currency="MYR", original_amount=Decimal("500.00"),
    )
    tx06_nov = TransactionRecord(
        transaction_id="06", account_id=bank_myr.account_id, account_display_name=bank_myr.display_name, currency="MYR",
        transaction_type="obligation_adjustment", title="Deposit Transfer Landlord A -> Landlord B", summary_description="Novation",
        primary_category="Refundable Deposits", primary_subcategory="Deposit Paid",
        local_date=date(2027, 1, 20), local_time=time(10, 0, 0), country="Malaysia",
        income_cycle="2027-01-01 to 2027-01-31",
        items=[_mk_item("Novated Deposit to Landlord B", "Refundable Deposits", "Deposit Paid", "500.00")],
        verified_total=Decimal("500.00"), balance_before=Decimal("1725.00"), balance_after=Decimal("1725.00"),
        flow_direction="non_monetary", related_transaction_ids=["01"], obligations=[ob_landlord_b], is_canonical=True,
    )
    _approve_and_commit(
        paths, reg, cat, tx06_nov,
        settlement_targets=[{"original_tx_id": "01", "obligation_id": "OB-01-01", "amount": "500.00", "event_type": "novation"}],
    )

    # 057: Security deposit with Landlord B (500.00) applied toward final rent (300.00 applied -> rent spend 300 ONCE, 200 deposit remaining!)
    tx07_dep_rent = TransactionRecord(
        transaction_id="07", account_id=bank_myr.account_id, account_display_name=bank_myr.display_name, currency="MYR",
        transaction_type="obligation_adjustment", title="Deposit Applied to Final Rent", summary_description="300 deposit applied to rent",
        primary_category="Housing", primary_subcategory="Rent",
        local_date=date(2027, 1, 22), local_time=time(10, 0, 0), country="Malaysia",
        income_cycle="2027-01-01 to 2027-01-31",
        items=[_mk_item("Final Month Rent (from Deposit)", "Housing", "Rent", "300.00", component_type="deposit_applied")],
        verified_total=Decimal("300.00"), balance_before=Decimal("1725.00"), balance_after=Decimal("1725.00"),
        flow_direction="non_monetary", related_transaction_ids=["06"], is_canonical=True,
    )
    _approve_and_commit(
        paths, reg, cat, tx07_dep_rent,
        settlement_targets=[{"original_tx_id": "06", "obligation_id": "OB-06-01", "amount": "300.00", "event_type": "deposit_applied"}],
    )

    # 059: Insurance claim approved (1000 loss -> 200 out-of-pocket deductible paid, 800 insurance_claim_receivable paid in 2 installments: 500 + 300)
    ob_ins = ObligationRecord(
        obligation_id="OB-08-01", obligation_type="insurance_claim_receivable", counterparty="InsureCo",
        currency="MYR", original_amount=Decimal("800.00"),
    )
    tx08_ded = TransactionRecord(
        transaction_id="08", account_id=bank_myr.account_id, account_display_name=bank_myr.display_name, currency="MYR",
        transaction_type="purchase", title="Medical Repair Deductible + Claim", summary_description="200 deductible + 800 approved claim",
        primary_category="Health", primary_subcategory="Medical Appointments",
        local_date=date(2027, 1, 24), local_time=time(10, 0, 0), country="Malaysia",
        income_cycle="2027-01-01 to 2027-01-31",
        items=[_mk_item("Insurance Deductible Out-of-Pocket", "Health", "Medical Appointments", "200.00")],
        verified_total=Decimal("200.00"), balance_before=Decimal("1725.00"), balance_after=Decimal("1525.00"),
        flow_direction="outgoing", obligations=[ob_ins], is_canonical=True,
    )
    _approve_and_commit(paths, reg, cat, tx08_ded)
    tx09_ins1 = TransactionRecord(
        transaction_id="09", account_id=bank_myr.account_id, account_display_name=bank_myr.display_name, currency="MYR",
        transaction_type="shared_payment_reimbursement", title="Insurance Claim Payout 1/2", summary_description="500 payout",
        primary_category="Shared Payments", primary_subcategory="Reimbursement",
        local_date=date(2027, 1, 25), local_time=time(10, 0, 0), country="Malaysia",
        income_cycle="2027-01-01 to 2027-01-31",
        items=[_mk_item("Insurance Payout 1", "Shared Payments", "Reimbursement", "500.00")],
        verified_total=Decimal("500.00"), balance_before=Decimal("1525.00"), balance_after=Decimal("2025.00"),
        flow_direction="incoming", related_transaction_ids=["08"], is_canonical=True,
    )
    _approve_and_commit(
        paths, reg, cat, tx09_ins1,
        settlement_targets=[{"original_tx_id": "08", "obligation_id": "OB-08-01", "amount": "500.00"}],
    )

    ds = load_intelligence_dataset(paths, reg, as_of_date=date(2027, 1, 31))
    debts = analyze_debts(ds)
    by_ob = {o["obligation_id"]: o for o in debts["currencies"]["MYR"]["obligations"]}
    assert by_ob["OB-01-01"]["status"] == "NOVATED" and by_ob["OB-01-01"]["remaining_amount"] == "0.00"
    assert by_ob["OB-06-01"]["remaining_amount"] == "200.00"  # 500 - 300 applied to rent
    assert by_ob["OB-02-01"]["remaining_amount"] == "700.00"  # 1000 - 200 + 30 cap_int - 130 cross-ccy!
    assert by_ob["OB-02-01"]["capitalized_interest_amount"] == "30.00"
    assert by_ob["OB-08-01"]["debt_category"] == "insurance_claim" and by_ob["OB-08-01"]["remaining_amount"] == "300.00"
    # Novation (500) + deposit_applied (300) MUST NOT inflate cash repayments_received_total (only 500 insurance cash!)
    assert debts["currencies"]["MYR"]["summary"]["repayments_received_total"] == "500.00"

    # Spending: Origination fee (50) + Interest (15) + Late fee (10) + Rent from deposit (300) + Deductible (200) = 575.00 MYR!
    sp = analyze_spending(ds)
    assert sp["currencies"]["MYR"]["totals"]["personal_net_spend"] == "575.00"

    full_v = verify_all_canonical_records(paths, reg)
    assert full_v["ok"] is True, f"Full verify failed: {full_v}"


def test_061_to_070_085_093_shared_expenses_splits_offsets_disputes_and_revisions(tmp_path: Path) -> None:
    """Scenarios 061, 062, 063, 064, 065, 066, 067, 068, 069, 070, 085, 093."""
    paths, reg, cat = _setup_sandbox(tmp_path)
    bank = reg.get_account("A006")
    assert bank

    # 061: Roommate joins midway through 30-day cycle (days 1-15: Owner+Alice 50/50; days 16-30: Owner+Alice+Bob 1/3 each)
    pror = prorate_shared_period_by_occupancy(
        "900.00", date(2027, 1, 1), date(2027, 1, 30),
        [
            {"participant": "Owner", "start_date": "2027-01-01", "end_date": "2027-01-30"},
            {"participant": "Alice", "start_date": "2027-01-01", "end_date": "2027-01-30"},
            {"participant": "Bob", "start_date": "2027-01-16", "end_date": "2027-01-30"},
        ],
    )
    assert pror["shares"] == {"Owner": "375.00", "Alice": "375.00", "Bob": "150.00"}

    # 062: 3 people split by weight, one pays only for 1 item -> exact to cent!
    wt = solve_weighted_item_splits(
        [
            {"description": "Shared Pizza", "amount": "100.00", "weights": {"Owner": 2, "Alice": 1, "Bob": 1}},
            {"description": "Alice Soda Only", "amount": "10.00", "weights": {"Alice": 1}},
            {"description": "Shared Sides (3-way rounding)", "amount": "10.00", "weights": {"Owner": 1, "Alice": 1, "Bob": 1}},
        ]
    )
    assert wt["grand_total"] == "120.00"
    assert sum(wt["totals_decimal"].values()) == Decimal("120.00")

    # 063: Two people both pay portions of one receipt (Owner pays 80, Alice pays 40; owed Owner 50, Alice 40, Bob 30 -> Bob owes Owner 30!)
    mp = solve_multi_payer_receipt({"Owner": "80.00", "Alice": "40.00"}, {"Owner": "50.00", "Alice": "40.00", "Bob": "30.00"})
    assert mp["settlements_required"] == [{"from": "Bob", "to": "Owner", "amount": "30.00"}]

    # 065: Overpayment disposition validator (must distinguish advance_held / return_to_sender / confirmed_gift)
    with pytest.raises(ValueError):
        classify_shared_overpayment("120.00", "100.00", None)
    with pytest.raises(PermissionError):
        classify_shared_overpayment("120.00", "100.00", "confirmed_gift", owner_confirmed=False)
    ov_adv = classify_shared_overpayment("120.00", "100.00", "advance_held")
    assert ov_adv["applied_to_obligation"] == "100.00" and ov_adv["excess_amount"] == "20.00" and ov_adv["creates_held_obligation"] is True
    ov_gift = classify_shared_overpayment("120.00", "100.00", "confirmed_gift", owner_confirmed=True)
    assert ov_gift["income_or_gift_type"] == "gift_monetary_received"

    # 066: Advance received from Charlie (100.00), covers 2 purchases (35 + 40 = 75), leftover 25.00 returned via shared_payment_repayment_paid!
    ob_adv = ObligationRecord(
        obligation_id="OB-01-01", obligation_type="advance_held", counterparty="Charlie",
        currency="MYR", original_amount=Decimal("100.00"),
    )
    tx01_adv = TransactionRecord(
        transaction_id="01", account_id=bank.account_id, account_display_name=bank.display_name, currency="MYR",
        transaction_type="shared_payment_advance_received", title="Charlie Grocery Advance", summary_description="Held for Charlie",
        primary_category="Shared Payments", primary_subcategory="Advance",
        local_date=date(2027, 1, 2), local_time=time(10, 0, 0), country="Malaysia",
        income_cycle="2027-01-01 to 2027-01-31",
        items=[_mk_item("Advance from Charlie", "Shared Payments", "Advance", "100.00")],
        verified_total=Decimal("100.00"), balance_before=Decimal("1000.00"), balance_after=Decimal("1100.00"),
        flow_direction="incoming", obligations=[ob_adv], is_canonical=True,
    )
    _approve_and_commit(paths, reg, cat, tx01_adv, opening_balance=Decimal("1000.00"))
    tx02_buy1 = TransactionRecord(
        transaction_id="02", account_id=bank.account_id, account_display_name=bank.display_name, currency="MYR",
        transaction_type="shared_payment_i_paid", title="Charlie Purchase 1", summary_description="Spent 35 from advance",
        primary_category="Shared Payments", primary_subcategory="Advance",
        local_date=date(2027, 1, 3), local_time=time(10, 0, 0), country="Malaysia",
        income_cycle="2027-01-01 to 2027-01-31",
        items=[_mk_item("Charlie Share 1", "Shared Payments", "Advance", "35.00")],
        verified_total=Decimal("35.00"), balance_before=Decimal("1100.00"), balance_after=Decimal("1065.00"),
        flow_direction="outgoing", related_transaction_ids=["01"], is_canonical=True,
    )
    _approve_and_commit(paths, reg, cat, tx02_buy1, settlement_targets=[{"original_tx_id": "01", "obligation_id": "OB-01-01", "amount": "35.00"}])
    tx03_buy2 = TransactionRecord(
        transaction_id="03", account_id=bank.account_id, account_display_name=bank.display_name, currency="MYR",
        transaction_type="shared_payment_i_paid", title="Charlie Purchase 2", summary_description="Spent 40 from advance",
        primary_category="Shared Payments", primary_subcategory="Advance",
        local_date=date(2027, 1, 4), local_time=time(10, 0, 0), country="Malaysia",
        income_cycle="2027-01-01 to 2027-01-31",
        items=[_mk_item("Charlie Share 2", "Shared Payments", "Advance", "40.00")],
        verified_total=Decimal("40.00"), balance_before=Decimal("1065.00"), balance_after=Decimal("1025.00"),
        flow_direction="outgoing", related_transaction_ids=["01"], is_canonical=True,
    )
    _approve_and_commit(paths, reg, cat, tx03_buy2, settlement_targets=[{"original_tx_id": "01", "obligation_id": "OB-01-01", "amount": "40.00"}])
    # Return leftover 25.00 MYR to Charlie!
    tx04_ret = TransactionRecord(
        transaction_id="04", account_id=bank.account_id, account_display_name=bank.display_name, currency="MYR",
        transaction_type="shared_payment_repayment_paid", title="Return Leftover Advance to Charlie", summary_description="Return 25.00",
        primary_category="Shared Payments", primary_subcategory="Settlement",
        local_date=date(2027, 1, 5), local_time=time(10, 0, 0), country="Malaysia",
        income_cycle="2027-01-01 to 2027-01-31",
        items=[_mk_item("Unused Advance Returned", "Shared Payments", "Settlement", "25.00")],
        verified_total=Decimal("25.00"), balance_before=Decimal("1025.00"), balance_after=Decimal("1000.00"),
        flow_direction="outgoing", related_transaction_ids=["01"], is_canonical=True,
    )
    _approve_and_commit(paths, reg, cat, tx04_ret, settlement_targets=[{"original_tx_id": "01", "obligation_id": "OB-01-01", "amount": "25.00"}])

    # 064 & 067: Bilateral offset & direct 3rd-party settlement with ZERO bank movement!
    # Owner fronts 60 for Dave (OB-05-01 receivable); Dave paid 40 for Owner (OB-06-01 payable); they offset 40 without cash (067),
    # then Dave directly repays 20 to Eve on Owner's behalf (064)!
    ob_rec_d = ObligationRecord(obligation_id="OB-05-01", obligation_type="receivable_shared", counterparty="Dave", currency="MYR", original_amount=Decimal("60.00"))
    tx05_d = TransactionRecord(
        transaction_id="05", account_id=bank.account_id, account_display_name=bank.display_name, currency="MYR",
        transaction_type="shared_payment_i_paid", title="Dinner with Dave", summary_description="60 Dave + 40 Owner",
        primary_category="Dining", primary_subcategory="Restaurants",
        local_date=date(2027, 1, 6), local_time=time(19, 0, 0), country="Malaysia",
        income_cycle="2027-01-01 to 2027-01-31",
        items=[
            _mk_item("Owner Dinner", "Dining", "Restaurants", "40.00"),
            _mk_item("Dave Dinner Share", "Shared Payments", "Advance", "60.00"),
        ],
        verified_total=Decimal("100.00"), balance_before=Decimal("1000.00"), balance_after=Decimal("900.00"),
        flow_direction="outgoing", obligations=[ob_rec_d], is_canonical=True,
    )
    _approve_and_commit(paths, reg, cat, tx05_d)
    ob_pay_d = ObligationRecord(obligation_id="OB-06-01", obligation_type="payable_shared", counterparty="Dave", currency="MYR", original_amount=Decimal("40.00"))
    tx06_dp = TransactionRecord(
        transaction_id="06", account_id=bank.account_id, account_display_name=bank.display_name, currency="MYR",
        transaction_type="shared_payment_friend_paid", title="Dave Paid Taxi", summary_description="Owner owes Dave 40",
        primary_category="Transportation", primary_subcategory="Taxi",
        local_date=date(2027, 1, 7), local_time=time(10, 0, 0), country="Malaysia",
        income_cycle="2027-01-01 to 2027-01-31",
        items=[_mk_item("Owner Taxi Share", "Transportation", "Taxi", "40.00")],
        verified_total=Decimal("40.00"), balance_before=Decimal("900.00"), balance_after=Decimal("900.00"),
        flow_direction="non_monetary", obligations=[ob_pay_d], is_canonical=True,
    )
    _approve_and_commit(paths, reg, cat, tx06_dp)
    # 067: Bilateral offset of 40.00 (unbalanced 40 vs 30 rejected; balanced 40 vs 40 succeeds!)
    tx07_off = TransactionRecord(
        transaction_id="07", account_id=bank.account_id, account_display_name=bank.display_name, currency="MYR",
        transaction_type="obligation_adjustment", title="Bilateral Offset with Dave", summary_description="Offset 40 MYR",
        primary_category="Shared Payments", primary_subcategory="Settlement",
        local_date=date(2027, 1, 8), local_time=time(10, 0, 0), country="Malaysia",
        income_cycle="2027-01-01 to 2027-01-31",
        items=[_mk_item("Bilateral Debt Offset", "Shared Payments", "Settlement", "40.00")],
        verified_total=Decimal("40.00"), balance_before=Decimal("900.00"), balance_after=Decimal("900.00"),
        flow_direction="non_monetary", related_transaction_ids=["05", "06"], is_canonical=True,
    )
    bad_off = build_accounting_preview(
        paths, reg, cat, tx07_off,
        settlement_targets=[
            {"original_tx_id": "05", "obligation_id": "OB-05-01", "amount": "40.00", "event_type": "offset"},
            {"original_tx_id": "06", "obligation_id": "OB-06-01", "amount": "30.00", "event_type": "offset"},
        ],
    )
    assert bad_off["validation"]["ok"] is False
    _approve_and_commit(
        paths, reg, cat, tx07_off,
        settlement_targets=[
            {"original_tx_id": "05", "obligation_id": "OB-05-01", "amount": "40.00", "event_type": "offset"},
            {"original_tx_id": "06", "obligation_id": "OB-06-01", "amount": "40.00", "event_type": "offset"},
        ],
    )
    # 064: Dave pays remaining 20.00 directly to Eve (ZERO bank movement for Owner!)
    tx08_3p = TransactionRecord(
        transaction_id="08", account_id=bank.account_id, account_display_name=bank.display_name, currency="MYR",
        transaction_type="obligation_adjustment", title="Dave Directly Repaid Eve", summary_description="Direct 3rd party settle 20",
        primary_category="Shared Payments", primary_subcategory="Settlement",
        local_date=date(2027, 1, 9), local_time=time(10, 0, 0), country="Malaysia",
        income_cycle="2027-01-01 to 2027-01-31",
        items=[_mk_item("Direct 3rd-Party Settlement", "Shared Payments", "Settlement", "20.00")],
        verified_total=Decimal("20.00"), balance_before=Decimal("900.00"), balance_after=Decimal("900.00"),
        flow_direction="non_monetary", related_transaction_ids=["05"], is_canonical=True,
    )
    _approve_and_commit(
        paths, reg, cat, tx08_3p,
        settlement_targets=[{"original_tx_id": "05", "obligation_id": "OB-05-01", "amount": "20.00", "event_type": "direct_third_party"}],
    )

    # 068: Friend Frank disputes 15.00 item out of 65.00 shared bill, pays undisputed 50.00 -> 15.00 disputed stays tracked!
    ob_frank = ObligationRecord(
        obligation_id="OB-09-01", obligation_type="receivable_shared", counterparty="Frank",
        currency="MYR", original_amount=Decimal("65.00"),
    )
    tx09_fr = TransactionRecord(
        transaction_id="09", account_id=bank.account_id, account_display_name=bank.display_name, currency="MYR",
        transaction_type="shared_payment_i_paid", title="Shared Supplies Frank", summary_description="Frank owes 65",
        primary_category="Basic Needs", primary_subcategory="Groceries",
        local_date=date(2027, 1, 10), local_time=time(10, 0, 0), country="Malaysia",
        income_cycle="2027-01-01 to 2027-01-31",
        items=[
            _mk_item("Owner Share", "Basic Needs", "Groceries", "35.00"),
            _mk_item("Frank Share", "Shared Payments", "Advance", "65.00"),
        ],
        verified_total=Decimal("100.00"), balance_before=Decimal("900.00"), balance_after=Decimal("800.00"),
        flow_direction="outgoing", obligations=[ob_frank], is_canonical=True,
    )
    _approve_and_commit(paths, reg, cat, tx09_fr)
    u68 = update_obligation_terms(paths, reg, "09", "OB-09-01", approved=True, disputed_amount=Decimal("15.00"), disputed_item_ids=["09.02"])
    assert u68["disputed_amount"] == "15.00" and u68["undisputed_remaining"] == "50.00"
    tx10_fr_pay = TransactionRecord(
        transaction_id="10", account_id=bank.account_id, account_display_name=bank.display_name, currency="MYR",
        transaction_type="shared_payment_reimbursement", title="Frank Paid Undisputed Portion", summary_description="50 agreed",
        primary_category="Shared Payments", primary_subcategory="Reimbursement",
        local_date=date(2027, 1, 11), local_time=time(10, 0, 0), country="Malaysia",
        income_cycle="2027-01-01 to 2027-01-31",
        items=[_mk_item("Undisputed Share Settled", "Shared Payments", "Reimbursement", "50.00")],
        verified_total=Decimal("50.00"), balance_before=Decimal("800.00"), balance_after=Decimal("850.00"),
        flow_direction="incoming", related_transaction_ids=["09"], is_canonical=True,
    )
    _approve_and_commit(paths, reg, cat, tx10_fr_pay, settlement_targets=[{"original_tx_id": "09", "obligation_id": "OB-09-01", "amount": "50.00"}])

    # 069: Shared item (100 = 50 Owner + 50 Grace) repaid by Grace (50), then store refunds 100 -> reopens 50 payable_shared to Grace & reduces Owner spend ONLY by 50!
    ob_gr = ObligationRecord(obligation_id="OB-11-01", obligation_type="receivable_shared", counterparty="Grace", currency="MYR", original_amount=Decimal("50.00"))
    tx11_gr = TransactionRecord(
        transaction_id="11", account_id=bank.account_id, account_display_name=bank.display_name, currency="MYR",
        transaction_type="shared_payment_i_paid", title="Shared Router with Grace", summary_description="50/50 split",
        primary_category="Technology", primary_subcategory="Hardware",
        local_date=date(2027, 1, 12), local_time=time(10, 0, 0), country="Malaysia",
        income_cycle="2027-01-01 to 2027-01-31",
        items=[
            _mk_item("Router Owner Half", "Technology", "Hardware", "50.00"),
            _mk_item("Router Grace Half", "Shared Payments", "Advance", "50.00"),
        ],
        verified_total=Decimal("100.00"), balance_before=Decimal("850.00"), balance_after=Decimal("750.00"),
        flow_direction="outgoing", obligations=[ob_gr], is_canonical=True,
    )
    _approve_and_commit(paths, reg, cat, tx11_gr)
    tx12_gr_pay = TransactionRecord(
        transaction_id="12", account_id=bank.account_id, account_display_name=bank.display_name, currency="MYR",
        transaction_type="shared_payment_reimbursement", title="Grace Repaid Router", summary_description="50 repaid",
        primary_category="Shared Payments", primary_subcategory="Reimbursement",
        local_date=date(2027, 1, 13), local_time=time(10, 0, 0), country="Malaysia",
        income_cycle="2027-01-01 to 2027-01-31",
        items=[_mk_item("Grace Router Repayment", "Shared Payments", "Reimbursement", "50.00")],
        verified_total=Decimal("50.00"), balance_before=Decimal("750.00"), balance_after=Decimal("800.00"),
        flow_direction="incoming", related_transaction_ids=["11"], is_canonical=True,
    )
    _approve_and_commit(paths, reg, cat, tx12_gr_pay, settlement_targets=[{"original_tx_id": "11", "obligation_id": "OB-11-01", "amount": "50.00"}])
    ob_owe_gr = ObligationRecord(obligation_id="OB-13-01", obligation_type="payable_shared", counterparty="Grace", currency="MYR", original_amount=Decimal("50.00"))
    tx13_gr_ref = TransactionRecord(
        transaction_id="13", account_id=bank.account_id, account_display_name=bank.display_name, currency="MYR",
        transaction_type="refund_full", title="Router Refunded After Repayment", summary_description="50 Owner + 50 owed back to Grace",
        primary_category="Refunds", primary_subcategory="Full Refund",
        local_date=date(2027, 1, 14), local_time=time(10, 0, 0), country="Malaysia",
        income_cycle="2027-01-01 to 2027-01-31",
        items=[_mk_item("Router Full Refund", "Refunds", "Full Refund", "100.00")],
        verified_total=Decimal("100.00"), balance_before=Decimal("800.00"), balance_after=Decimal("900.00"),
        flow_direction="incoming", related_transaction_ids=["11"], obligations=[ob_owe_gr],
        shared_split_details={"owner_refund_share": "50.00", "participant_refunds": {"Grace": "50.00"}}, is_canonical=True,
    )
    _approve_and_commit(paths, reg, cat, tx13_gr_ref)

    # 070: Treat (30.00) later converted to reimbursable expense after explicit agreement -> preserves original treat + dates new receivable!
    ob_treat = ObligationRecord(obligation_id="OB-14-01", obligation_type="treat", counterparty="Henry", currency="MYR", original_amount=Decimal("30.00"))
    tx14_treat = TransactionRecord(
        transaction_id="14", account_id=bank.account_id, account_display_name=bank.display_name, currency="MYR",
        transaction_type="shared_payment_treat", title="Lunch Treat for Henry", summary_description="Original gift",
        primary_category="Gifts", primary_subcategory="Gifted Purchase",
        local_date=date(2027, 1, 15), local_time=time(12, 0, 0), country="Malaysia",
        income_cycle="2027-01-01 to 2027-01-31",
        items=[_mk_item("Henry Lunch", "Gifts", "Gifted Purchase", "30.00")],
        verified_total=Decimal("30.00"), balance_before=Decimal("900.00"), balance_after=Decimal("870.00"),
        flow_direction="outgoing", obligations=[ob_treat], is_canonical=True,
    )
    _approve_and_commit(paths, reg, cat, tx14_treat)
    ob_conv70 = ObligationRecord(obligation_id="OB-15-01", obligation_type="receivable_shared", counterparty="Henry", currency="MYR", original_amount=Decimal("30.00"))
    tx15_conv = TransactionRecord(
        transaction_id="15", account_id=bank.account_id, account_display_name=bank.display_name, currency="MYR",
        transaction_type="obligation_adjustment", title="Gift Converted to Reimbursable", summary_description="Explicit agreement 2027-01-16",
        primary_category="Shared Payments", primary_subcategory="Settlement",
        local_date=date(2027, 1, 16), local_time=time(10, 0, 0), country="Malaysia",
        income_cycle="2027-01-01 to 2027-01-31",
        items=[_mk_item("Agreed Reimbursement from Henry", "Shared Payments", "Settlement", "30.00")],
        verified_total=Decimal("30.00"), balance_before=Decimal("870.00"), balance_after=Decimal("870.00"),
        flow_direction="non_monetary", related_transaction_ids=["14"], obligations=[ob_conv70], is_canonical=True,
    )
    _approve_and_commit(paths, reg, cat, tx15_conv)

    # 085: Employer expense claim (100.00) -> employer approves 70.00 and rejects 30.00 -> rejected 30.00 restored as owner personal spend!
    ob_emp = ObligationRecord(obligation_id="OB-16-01", obligation_type="receivable_shared", counterparty="EmployerCorp", currency="MYR", original_amount=Decimal("100.00"))
    tx16_claim = TransactionRecord(
        transaction_id="16", account_id=bank.account_id, account_display_name=bank.display_name, currency="MYR",
        transaction_type="shared_payment_i_paid", title="Work Trip Expense Claim", summary_description="100 claimed",
        primary_category="Travel", primary_subcategory="Hotels",
        local_date=date(2027, 1, 17), local_time=time(10, 0, 0), country="Malaysia",
        income_cycle="2027-01-01 to 2027-01-31",
        items=[_mk_item("Hotel + Minibar Claim", "Travel", "Hotels", "100.00")],
        verified_total=Decimal("100.00"), balance_before=Decimal("870.00"), balance_after=Decimal("770.00"),
        flow_direction="outgoing", obligations=[ob_emp], is_canonical=True,
    )
    _approve_and_commit(paths, reg, cat, tx16_claim)
    tx17_emp_pay = TransactionRecord(
        transaction_id="17", account_id=bank.account_id, account_display_name=bank.display_name, currency="MYR",
        transaction_type="shared_payment_reimbursement", title="Employer Partial Claim Payout", summary_description="70 approved, 30 rejected",
        primary_category="Shared Payments", primary_subcategory="Reimbursement",
        local_date=date(2027, 1, 18), local_time=time(10, 0, 0), country="Malaysia",
        income_cycle="2027-01-01 to 2027-01-31",
        items=[_mk_item("Approved Hotel Claim", "Shared Payments", "Reimbursement", "70.00")],
        verified_total=Decimal("70.00"), balance_before=Decimal("770.00"), balance_after=Decimal("840.00"),
        flow_direction="incoming", related_transaction_ids=["16"], is_canonical=True,
    )
    _approve_and_commit(
        paths, reg, cat, tx17_emp_pay,
        settlement_targets=[
            {"original_tx_id": "16", "obligation_id": "OB-16-01", "amount": "70.00"},
            {"original_tx_id": "16", "obligation_id": "OB-16-01", "amount": "30.00", "is_write_off": True, "rejected_claim_personal_cost": True, "note": "Minibar rejected -> personal cost"},
        ],
    )

    # 093: Confirmed receipt (70.00) replaces estimated grocery split (100.00) AFTER Ivan already repaid 80.00 -> flags 10.00 OVERPAID!
    ob_ivan = ObligationRecord(obligation_id="OB-18-01", obligation_type="receivable_shared", counterparty="Ivan", currency="MYR", original_amount=Decimal("100.00"))
    tx18_est = TransactionRecord(
        transaction_id="18", account_id=bank.account_id, account_display_name=bank.display_name, currency="MYR",
        transaction_type="shared_payment_i_paid", title="Estimated Grocery Split Ivan", summary_description="Est 100 Ivan",
        primary_category="Basic Needs", primary_subcategory="Groceries",
        local_date=date(2027, 1, 19), local_time=time(10, 0, 0), country="Malaysia",
        income_cycle="2027-01-01 to 2027-01-31",
        items=[_mk_item("Estimated Groceries", "Basic Needs", "Groceries", "100.00")],
        verified_total=Decimal("100.00"), balance_before=Decimal("840.00"), balance_after=Decimal("740.00"),
        flow_direction="outgoing", obligations=[ob_ivan], is_canonical=True,
    )
    _approve_and_commit(paths, reg, cat, tx18_est)
    tx19_iv_pay = TransactionRecord(
        transaction_id="19", account_id=bank.account_id, account_display_name=bank.display_name, currency="MYR",
        transaction_type="shared_payment_reimbursement", title="Ivan Early Repayment", summary_description="Ivan paid 80",
        primary_category="Shared Payments", primary_subcategory="Reimbursement",
        local_date=date(2027, 1, 20), local_time=time(10, 0, 0), country="Malaysia",
        income_cycle="2027-01-01 to 2027-01-31",
        items=[_mk_item("Ivan Repayment", "Shared Payments", "Reimbursement", "80.00")],
        verified_total=Decimal("80.00"), balance_before=Decimal("740.00"), balance_after=Decimal("820.00"),
        flow_direction="incoming", related_transaction_ids=["18"], is_canonical=True,
    )
    _approve_and_commit(paths, reg, cat, tx19_iv_pay, settlement_targets=[{"original_tx_id": "18", "obligation_id": "OB-18-01", "amount": "80.00"}])
    tx20_rev93 = TransactionRecord(
        transaction_id="20", account_id=bank.account_id, account_display_name=bank.display_name, currency="MYR",
        transaction_type="obligation_adjustment", title="Confirmed Receipt Replaces Estimate", summary_description="Confirmed share 70 vs 80 paid",
        primary_category="Shared Payments", primary_subcategory="Settlement",
        local_date=date(2027, 1, 21), local_time=time(10, 0, 0), country="Malaysia",
        income_cycle="2027-01-01 to 2027-01-31",
        items=[_mk_item("Split Revision Delta", "Shared Payments", "Settlement", "30.00")],
        verified_total=Decimal("30.00"), balance_before=Decimal("820.00"), balance_after=Decimal("820.00"),
        flow_direction="non_monetary", related_transaction_ids=["18"], is_canonical=True,
    )
    _approve_and_commit(
        paths, reg, cat, tx20_rev93,
        settlement_targets=[{"original_tx_id": "18", "obligation_id": "OB-18-01", "amount": "30.00", "event_type": "revision", "revised_original_amount": "70.00"}],
    )

    ds = load_intelligence_dataset(paths, reg, as_of_date=date(2027, 1, 31))
    debts = analyze_debts(ds)
    by_ob = {o["obligation_id"]: o for o in debts["currencies"]["MYR"]["obligations"]}
    assert by_ob["OB-01-01"]["status"] == "RESOLVED"  # Charlie advance completely settled + leftover returned (066)
    assert by_ob["OB-05-01"]["status"] == "RESOLVED" and by_ob["OB-06-01"]["status"] == "RESOLVED"  # Offset + direct 3p (064, 067)
    assert by_ob["OB-09-01"]["remaining_amount"] == "15.00" and by_ob["OB-09-01"]["disputed_amount"] == "15.00"  # Disputed (068)
    assert by_ob["OB-13-01"]["obligation_type"] == "payable_shared" and by_ob["OB-13-01"]["remaining_amount"] == "50.00"  # Reopened to Grace (069)
    assert by_ob["OB-14-01"]["status"] == "TREAT" and by_ob["OB-15-01"]["remaining_amount"] == "30.00"  # Gift preserved + dated receivable (070)
    assert by_ob["OB-18-01"]["status"] == "OVERPAID" and by_ob["OB-18-01"]["overpayment_due_back"] == "10.00"  # Overpayment flagged (093)

    # Check 069 (Tx 11 personal spend 50 - 50 owner refund = 0.00, NOT negative!) and 085 (Tx 16 rejected 30 restored to personal spend!)
    tx11_e = next(e for e in ds.canonical_entries if e.tx.transaction_id == "11")
    assert classify_tx_spending(tx11_e.tx, refunds_by_original_tx=ds.refunds_by_original_tx).personal_net_spend == Decimal("0.00")
    tx16_e = next(e for e in ds.canonical_entries if e.tx.transaction_id == "16")
    assert classify_tx_spending(tx16_e.tx, refunds_by_original_tx=ds.refunds_by_original_tx).personal_net_spend == Decimal("30.00")

    full_v = verify_all_canonical_records(paths, reg)
    assert full_v["ok"] is True, f"Full verify failed: {full_v}"


def test_081_to_084_086_to_090_094_097_payroll_prepayments_rewards_ownership_and_cash_count(tmp_path: Path) -> None:
    """Scenarios 081, 082, 083, 084, 086, 087, 088, 089, 090, 094, 097."""
    paths, reg, cat = _setup_sandbox(tmp_path)
    bank_myr = reg.get_account("A006")
    bank_tng = reg.get_account("A007")
    bank_sar = reg.get_account("A001")
    cash_myr = reg.get_account("A010")
    assert bank_myr and bank_tng and bank_sar and cash_myr

    gc_acc = reg.add_account("CoffeeCo", "Discounted Gift Card", "MYR", account_type="Restricted Credit", year=2027, approved=True)

    # 081: Payroll deposit = gross 5000 - tax 700 - pension 200 - insurance 100 = 4000.00 net cash!
    tx01_pay = TransactionRecord(
        transaction_id="01", account_id=bank_myr.account_id, account_display_name=bank_myr.display_name, currency="MYR",
        transaction_type="income_salary", title="January Payroll", summary_description="Gross 5000 less 1000 deductions",
        primary_category="Income", primary_subcategory="Salary",
        local_date=date(2027, 1, 2), local_time=time(9, 0, 0), country="Malaysia",
        income_cycle="2027-01-01 to 2027-01-31",
        items=[
            _mk_item("Gross Salary", "Income", "Salary", "5000.00", component_type="gross"),
            _mk_item("Income Tax Withheld", "Income", "Payroll Deductions", "700.00", component_type="deduction"),
            _mk_item("Pension Deduction", "Income", "Payroll Deductions", "200.00", component_type="deduction"),
            _mk_item("Health Insurance Deduction", "Income", "Payroll Deductions", "100.00", component_type="deduction"),
        ],
        verified_total=Decimal("4000.00"), balance_before=Decimal("1000.00"), balance_after=Decimal("5000.00"),
        flow_direction="incoming", is_canonical=True,
    )
    _approve_and_commit(paths, reg, cat, tx01_pay, opening_balance=Decimal("1000.00"))

    # 082: Employer pays salary (1000) + reimburses travel expense (200) in ONE 1200 bank credit!
    ob_trv = ObligationRecord(obligation_id="OB-02-01", obligation_type="receivable_shared", counterparty="EmployerCorp", currency="MYR", original_amount=Decimal("200.00"))
    tx02_trv = TransactionRecord(
        transaction_id="02", account_id=bank_myr.account_id, account_display_name=bank_myr.display_name, currency="MYR",
        transaction_type="shared_payment_i_paid", title="Work Travel Flight", summary_description="Employer reimbursable",
        primary_category="Travel", primary_subcategory="Flights",
        local_date=date(2027, 1, 3), local_time=time(10, 0, 0), country="Malaysia",
        income_cycle="2027-01-01 to 2027-01-31",
        items=[_mk_item("Work Flight", "Travel", "Flights", "200.00")],
        verified_total=Decimal("200.00"), balance_before=Decimal("5000.00"), balance_after=Decimal("4800.00"),
        flow_direction="outgoing", obligations=[ob_trv], is_canonical=True,
    )
    _approve_and_commit(paths, reg, cat, tx02_trv)
    tx03_combo = TransactionRecord(
        transaction_id="03", account_id=bank_myr.account_id, account_display_name=bank_myr.display_name, currency="MYR",
        transaction_type="income_salary", title="Bonus Salary + Travel Reimbursement", summary_description="1000 salary + 200 reimb",
        primary_category="Income", primary_subcategory="Salary",
        local_date=date(2027, 1, 5), local_time=time(9, 0, 0), country="Malaysia",
        income_cycle="2027-01-01 to 2027-01-31",
        items=[
            _mk_item("Salary Bonus", "Income", "Salary", "1000.00", component_type="gross"),
            _mk_item("Travel Reimbursement", "Shared Payments", "Reimbursement", "200.00", component_type="reimbursement"),
        ],
        verified_total=Decimal("1200.00"), balance_before=Decimal("4800.00"), balance_after=Decimal("6000.00"),
        flow_direction="incoming", related_transaction_ids=["02"], is_canonical=True,
    )
    _approve_and_commit(paths, reg, cat, tx03_combo, settlement_targets=[{"original_tx_id": "02", "obligation_id": "OB-02-01", "amount": "200.00"}])

    # 083: Employer claws back 300.00 payroll overpayment -> reduces verified income, ZERO personal spend!
    tx04_claw = TransactionRecord(
        transaction_id="04", account_id=bank_myr.account_id, account_display_name=bank_myr.display_name, currency="MYR",
        transaction_type="income_reversal", title="Payroll Overpayment Clawback", summary_description="Overpayment returned",
        primary_category="Income", primary_subcategory="Salary",
        local_date=date(2027, 1, 10), local_time=time(9, 0, 0), country="Malaysia",
        income_cycle="2027-01-01 to 2027-01-31",
        items=[_mk_item("Salary Clawback", "Income", "Salary", "300.00")],
        verified_total=Decimal("300.00"), balance_before=Decimal("6000.00"), balance_after=Decimal("5700.00"),
        flow_direction="outgoing", related_transaction_ids=["01"], is_canonical=True,
    )
    _approve_and_commit(paths, reg, cat, tx04_claw)

    # 084: Split salary across 2 accounts & currencies (MYR 500 -> A007 + SAR 200 -> A001) sharing ONE Transaction ID "05"!
    ev84_accs = sorted([bank_tng.account_id, bank_sar.account_id])
    tx05_myr = TransactionRecord(
        transaction_id="05", account_id=bank_tng.account_id, account_display_name=bank_tng.display_name, currency="MYR",
        transaction_type="income_salary", title="Split Salary Deposit", summary_description="MYR salary leg",
        primary_category="Income", primary_subcategory="Salary",
        local_date=date(2027, 1, 12), local_time=time(9, 0, 0), country="Malaysia",
        income_cycle="2027-01-01 to 2027-01-31",
        items=[_mk_item("Salary (MYR Portion)", "Income", "Salary", "500.00")],
        verified_total=Decimal("500.00"), balance_before=Decimal("0.00"), balance_after=Decimal("500.00"),
        flow_direction="incoming", event_leg_count=2, event_leg_role="income", event_account_ids=ev84_accs, is_canonical=True,
    )
    tx05_sar = TransactionRecord(
        transaction_id="05", account_id=bank_sar.account_id, account_display_name=bank_sar.display_name, currency="SAR",
        transaction_type="income_salary", title="Split Salary Deposit", summary_description="SAR salary leg",
        primary_category="Income", primary_subcategory="Salary",
        local_date=date(2027, 1, 12), local_time=time(9, 0, 0), country="Malaysia",
        income_cycle="2027-01-01 to 2027-01-31",
        items=[_mk_item("Salary (SAR Portion)", "Income", "Salary", "200.00")],
        verified_total=Decimal("200.00"), balance_before=Decimal("0.00"), balance_after=Decimal("200.00"),
        flow_direction="incoming", event_leg_count=2, event_leg_role="income", event_account_ids=ev84_accs, is_canonical=True,
    )
    _approve_and_commit(
        paths, reg, cat, tx05_myr, opening_balance=Decimal("0.00"),
        additional_legs=[tx05_sar], additional_opening_balances={bank_sar.account_id: Decimal("0.00")},
    )

    # 086: Customer prepays 400.00 (held funds), cancels -> under EXPLICIT owner policy, 150 earned & 250 returned!
    with pytest.raises(ValueError):
        compute_prepayment_cancellation("400.00", "150.00", "250.00", cancellation_policy="")
    prep_calc = compute_prepayment_cancellation("400.00", "150.00", "250.00", cancellation_policy="Non-refundable 37.5% milestone fee")
    assert prep_calc["remaining_held_funds"] == "0.00"
    ob_prep = ObligationRecord(
        obligation_id="OB-06-01", obligation_type="customer_prepayment", counterparty="Client X",
        currency="MYR", original_amount=Decimal("400.00"), policy_terms="Non-refundable 37.5% milestone fee",
    )
    tx06_prep = TransactionRecord(
        transaction_id="06", account_id=bank_myr.account_id, account_display_name=bank_myr.display_name, currency="MYR",
        transaction_type="shared_payment_advance_received", title="Client X Prepayment", summary_description="Held customer deposit",
        primary_category="Shared Payments", primary_subcategory="Advance",
        local_date=date(2027, 1, 13), local_time=time(10, 0, 0), country="Malaysia",
        income_cycle="2027-01-01 to 2027-01-31",
        items=[_mk_item("Customer Prepayment Held", "Shared Payments", "Advance", "400.00")],
        verified_total=Decimal("400.00"), balance_before=Decimal("5700.00"), balance_after=Decimal("6100.00"),
        flow_direction="incoming", obligations=[ob_prep], cancellation_policy="Non-refundable 37.5% milestone fee", is_canonical=True,
    )
    _approve_and_commit(paths, reg, cat, tx06_prep)
    # Return 250 cash + settle 150 earned via non-cash write-off/deposit_applied under explicit policy
    tx07_cancel = TransactionRecord(
        transaction_id="07", account_id=bank_myr.account_id, account_display_name=bank_myr.display_name, currency="MYR",
        transaction_type="shared_payment_repayment_paid", title="Client X Partial Return on Cancellation", summary_description="Return 250, retain 150 earned",
        primary_category="Shared Payments", primary_subcategory="Settlement",
        local_date=date(2027, 1, 14), local_time=time(10, 0, 0), country="Malaysia",
        income_cycle="2027-01-01 to 2027-01-31",
        items=[_mk_item("Returned Prepayment Cash", "Shared Payments", "Settlement", "250.00")],
        verified_total=Decimal("250.00"), balance_before=Decimal("6100.00"), balance_after=Decimal("5850.00"),
        flow_direction="outgoing", related_transaction_ids=["06"], cancellation_policy="Non-refundable 37.5% milestone fee", is_canonical=True,
    )
    _approve_and_commit(
        paths, reg, cat, tx07_cancel,
        settlement_targets=[
            {"original_tx_id": "06", "obligation_id": "OB-06-01", "amount": "250.00"},
            {"original_tx_id": "06", "obligation_id": "OB-06-01", "amount": "150.00", "event_type": "deposit_applied", "note": "Earned revenue under cancellation policy"},
        ],
    )

    # 087: Platform bundles 2 freelance invoices (300 + 200 = 500 gross) minus 40 platform fee = 460 net deposit! Fee 40 counted as spend!
    tx08_fl = TransactionRecord(
        transaction_id="08", account_id=bank_myr.account_id, account_display_name=bank_myr.display_name, currency="MYR",
        transaction_type="income_additional_allowance", title="Platform Freelance Payout", summary_description="Inv #1 + #2 less platform fee",
        primary_category="Income", primary_subcategory="Freelance / Earned Revenue",
        local_date=date(2027, 1, 15), local_time=time(10, 0, 0), country="Malaysia",
        income_cycle="2027-01-01 to 2027-01-31",
        items=[
            _mk_item("Invoice #101", "Income", "Freelance / Earned Revenue", "300.00", component_type="gross"),
            _mk_item("Invoice #102", "Income", "Freelance / Earned Revenue", "200.00", component_type="gross"),
            _mk_item("Platform Payout Fee", "Financial Charges", "Platform Fees", "40.00", component_type="deduction"),
        ],
        verified_total=Decimal("460.00"), balance_before=Decimal("5850.00"), balance_after=Decimal("6310.00"),
        flow_direction="incoming", is_canonical=True,
    )
    _approve_and_commit(paths, reg, cat, tx08_fl)

    # 088: Delayed cashback (+12.00) credited later (distinct from POS discount) & reversed (-12.00) on return!
    tx09_cb = TransactionRecord(
        transaction_id="09", account_id=bank_myr.account_id, account_display_name=bank_myr.display_name, currency="MYR",
        transaction_type="cashback_reward", title="Card Cashback Credit", summary_description="Delayed cashback",
        primary_category="Income", primary_subcategory="Cashback & Rewards",
        local_date=date(2027, 1, 16), local_time=time(10, 0, 0), country="Malaysia",
        income_cycle="2027-01-01 to 2027-01-31",
        items=[_mk_item("Cashback Reward", "Income", "Cashback & Rewards", "12.00")],
        verified_total=Decimal("12.00"), balance_before=Decimal("6310.00"), balance_after=Decimal("6322.00"),
        flow_direction="incoming", is_canonical=True,
    )
    _approve_and_commit(paths, reg, cat, tx09_cb)

    # 089: Discounted gift card (100 face value bought for 80 cash -> 60 redeemed, 40 expires -> 32 cost breakage)
    gc_calc = compute_discounted_gift_card_redemption("100.00", "80.00", ["35.00", "25.00"], expired=True)
    assert gc_calc["discount_received"] == "20.00"
    assert gc_calc["total_redeemed_cash_cost"] == "48.00"
    assert gc_calc["expired_face_value"] == "40.00" and gc_calc["expired_cash_cost_loss"] == "32.00"
    tx10_gc = TransactionRecord(
        transaction_id="10", account_id=gc_acc.account_id, account_display_name=gc_acc.display_name, currency="MYR",
        transaction_type="purchase", title="Gift Card Coffee Redemption", summary_description="Redeemed 35 face",
        primary_category="Dining", primary_subcategory="Cafés",
        local_date=date(2027, 1, 17), local_time=time(10, 0, 0), country="Malaysia",
        income_cycle="2027-01-01 to 2027-01-31",
        items=[_mk_item("Coffee Gift Card Redemption", "Dining", "Cafés", "35.00")],
        verified_total=Decimal("35.00"), balance_before=Decimal("100.00"), balance_after=Decimal("65.00"),
        flow_direction="outgoing", gift_card_cost_basis=Decimal("80.00"), gift_card_face_value=Decimal("100.00"), is_canonical=True,
    )
    _approve_and_commit(paths, reg, cat, tx10_gc, opening_balance=Decimal("100.00"))

    # 090: Basket paid with loyalty points (25.00 non_cash_redemption) + cash (75.00) -> partial return (20 cash + 10 points -> 55 net cash spend!)
    pts_calc = compute_points_and_cash_return("75.00", "25.00", "20.00", "10.00")
    assert pts_calc["net_cash_spend"] == "55.00" and pts_calc["net_points_redeemed"] == "15.00"
    tx11_pts = TransactionRecord(
        transaction_id="11", account_id=bank_myr.account_id, account_display_name=bank_myr.display_name, currency="MYR",
        transaction_type="purchase", title="Loyalty Points + Cash Basket", summary_description="75 cash + 25 points",
        primary_category="Basic Needs", primary_subcategory="Groceries",
        local_date=date(2027, 1, 18), local_time=time(10, 0, 0), country="Malaysia",
        income_cycle="2027-01-01 to 2027-01-31",
        items=[
            _mk_item("Groceries (Cash Paid)", "Basic Needs", "Groceries", "75.00"),
            _mk_item("Groceries (Loyalty Points)", "Basic Needs", "Groceries", "25.00", component_type="non_cash_redemption"),
        ],
        verified_total=Decimal("75.00"), balance_before=Decimal("6322.00"), balance_after=Decimal("6247.00"),
        flow_direction="outgoing", is_canonical=True,
    )
    _approve_and_commit(paths, reg, cat, tx11_pts)
    tx12_pts_ret = TransactionRecord(
        transaction_id="12", account_id=bank_myr.account_id, account_display_name=bank_myr.display_name, currency="MYR",
        transaction_type="refund_partial", title="Partial Return (Cash Portion)", summary_description="20 cash returned",
        primary_category="Refunds", primary_subcategory="Partial Refund",
        local_date=date(2027, 1, 19), local_time=time(10, 0, 0), country="Malaysia",
        income_cycle="2027-01-01 to 2027-01-31",
        items=[_mk_item("Returned Grocery Cash", "Refunds", "Partial Refund", "20.00")],
        verified_total=Decimal("20.00"), balance_before=Decimal("6247.00"), balance_after=Decimal("6267.00"),
        flow_direction="incoming", related_transaction_ids=["11"], is_canonical=True,
    )
    _approve_and_commit(paths, reg, cat, tx12_pts_ret)

    # 097: Physical cash counted & differs by -7.50 with no receipt -> approved cash_reconciliation (NOT a merchant purchase!)
    tx13_cash_disc = TransactionRecord(
        transaction_id="13", account_id=cash_myr.account_id, account_display_name=cash_myr.display_name, currency="MYR",
        transaction_type="cash_reconciliation", title="Physical Cash Count Discrepancy", summary_description="Wallet count short 7.50",
        primary_category="Cash Reconciliation", primary_subcategory="Cash Discrepancy",
        local_date=date(2027, 1, 20), local_time=time(18, 0, 0), country="Malaysia",
        income_cycle="2027-01-01 to 2027-01-31",
        items=[_mk_item("Unexplained Cash Count Shortage", "Cash Reconciliation", "Cash Discrepancy", "7.50", component_type="cash_discrepancy")],
        verified_total=Decimal("7.50"), balance_before=Decimal("100.00"), balance_after=Decimal("92.50"),
        flow_direction="outgoing", is_canonical=True,
    )
    _approve_and_commit(paths, reg, cat, tx13_cash_disc, opening_balance=Decimal("100.00"))

    # 094: Effective-dated joint-account ownership carve-out (1000 MYR belongs to co-holder effective 2027-01-15!)
    save_intelligence_config(
        paths,
        {
            "ownership_carve_outs": [
                {
                    "account_id": bank_myr.account_id,
                    "currency": "MYR",
                    "effective_date": "2027-01-15",
                    "other_holder": "Co-Holder",
                    "amount": "1000.00",
                    "note": "Verified joint-account share belonging to co-holder",
                }
            ]
        },
    )
    ds_before = load_intelligence_dataset(paths, reg, as_of_date=date(2027, 1, 14))
    assert ds_before.currency_balance_snapshot()["MYR"]["ownership_carve_out_total"] == Decimal("0.00")

    ds = load_intelligence_dataset(paths, reg, as_of_date=date(2027, 1, 31))
    snap = ds.currency_balance_snapshot()
    # Active MYR cash = A006 (6267) + A007 (500) + Physical Cash (92.50) = 6859.50; carve-out = 1000.00 -> spendable = 5859.50!
    assert snap["MYR"]["total_verified_cash"] == Decimal("6859.50")
    assert snap["MYR"]["ownership_carve_out_total"] == Decimal("1000.00")
    assert snap["MYR"]["spendable_cash_after_carve_outs"] == Decimal("5859.50")
    assert ds.spendable_cash_by_currency()["MYR"] == Decimal("5859.50")

    sp = analyze_spending(ds)
    # Verified MYR income: Payroll net (4000) + Salary bonus (1000, excl. 200 travel reimb!) - Clawback (300) + Split MYR leg (500) + Freelance net (460) = 5660.00!
    assert sp["currencies"]["MYR"]["totals"]["verified_income_total"] == "5660.00"
    assert sp["currencies"]["SAR"]["totals"]["verified_income_total"] == "200.00"
    assert sp["currencies"]["MYR"]["totals"]["cashback_rewards_total"] == "12.00"
    assert sp["currencies"]["MYR"]["totals"]["cash_discrepancies_total"] == "-7.50"
    # MYR Personal net spend: Platform fee (40) + Gift card coffee (35) + Loyalty cash net (75 - 20 = 55) = 130.00!
    # ZERO spend from payroll clawback (083), loyalty points (090), or cash discrepancy (097)!
    assert sp["currencies"]["MYR"]["totals"]["personal_net_spend"] == "130.00"

    full_v = verify_all_canonical_records(paths, reg)
    assert full_v["ok"] is True, f"Full verify failed: {full_v}"
