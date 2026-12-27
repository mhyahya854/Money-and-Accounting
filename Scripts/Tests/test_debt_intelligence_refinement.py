"""Focused Feature 9 (Debt Intelligence & Settlement History) regression & lifecycle tests.

All expected figures are independently hand-calculated using exact Decimal arithmetic on
isolated synthetic fixtures. Real accounting workbooks are never touched.
"""

from __future__ import annotations

import ast
import copy
import sys
from datetime import date, datetime, time as dt_time
from decimal import Decimal
from pathlib import Path
from typing import Any, Dict, List, Optional

import openpyxl
import pytest

SCRIPTS_DIR = Path(__file__).resolve().parents[1]
if str(SCRIPTS_DIR) not in sys.path:
    sys.path.insert(0, str(SCRIPTS_DIR))

import Transaction as tx_module  # noqa: E402
from accounting_core.approvals import record_owner_commit_approval  # noqa: E402
from accounting_core.categories import CategoryCatalog  # noqa: E402
from accounting_core.excel_engine import (  # noqa: E402
    atomic_save_workbook,
    create_blank_account_workbook,
    create_blank_master_workbook,
    find_transaction_blocks,
    parse_canonical_workbook,
    rebuild_sheet_with_transactions,
    verify_workbook_block_formula_semantics,
)
from accounting_core.html_proof import sha256_file  # noqa: E402
from accounting_core.intelligence import (  # noqa: E402
    TxEntry,
    analyze_debts,
    analyze_savings_goals,
    analyze_spending,
    analyze_subscriptions,
    build_dataset_from_records,
    evaluate_obligation_as_of,
    evaluate_obligation_state_as_of,
    export_full_report_bundle,
    forecast_financial_position,
    generate_full_intelligence_report,
    load_intelligence_dataset,
    recommend_budgets,
)
from accounting_core.models import (  # noqa: E402
    AccountRecord,
    DueDateAmendmentRecord,
    ObligationRecord,
    SettlementPaymentRecord,
    TransactionItem,
    TransactionRecord,
)
from accounting_core.paths import ProjectPaths  # noqa: E402
from accounting_core.recovery import inspect_and_recover_interruption, verify_all_canonical_records  # noqa: E402
from accounting_core.registry import AccountRegistry  # noqa: E402
from test_fixtures import create_seeded_test_registry  # noqa: E402
from accounting_core.settlements import apply_settlement_to_obligation, update_obligation_due_date  # noqa: E402
from accounting_core.sync_master import synchronize_master_workbook  # noqa: E402
from accounting_core.workflow_engine import commit_transaction  # noqa: E402

PROJECT_ROOT = SCRIPTS_DIR.parent


def _init_workspace(tmp_path: Path):
    import shutil

    root = tmp_path / "ma_debt_ws"
    root.mkdir(parents=True, exist_ok=True)
    for fn in ("Money and Accounting - Rules.md", "Money and Accounting - Categories and Subcategories.md"):
        shutil.copy2(PROJECT_ROOT / fn, root / fn)
    (root / "Scripts" / "Templates").mkdir(parents=True, exist_ok=True)
    for fn in ("Account Registry.xlsx", "Transaction.xlsx", "Transaction.json", "Transaction Proof.html"):
        src = PROJECT_ROOT / "Scripts" / "Templates" / fn
        if src.exists():
            shutil.copy2(src, root / "Scripts" / "Templates" / fn)

    paths = ProjectPaths(root=root)
    create_seeded_test_registry(paths.account_registry, canonical_start_date="2026-12-21")
    reg = AccountRegistry(paths)
    for acc in reg.list_accounts(include_closed=True):
        for yr in (2026, 2027):
            ydir = paths.account_year_dir(acc.relative_folder, yr)
            (ydir / "Transaction Evidence").mkdir(parents=True, exist_ok=True)
            (ydir / "Bank Statements").mkdir(parents=True, exist_ok=True)
            create_blank_account_workbook(ydir / f"{yr}.xlsx", yr, acc.display_name, acc.currency)
        paths.account_raw_dir(acc.relative_folder).mkdir(parents=True, exist_ok=True)
    for yr in (2026, 2027):
        create_blank_master_workbook(paths.master_workbook(yr), yr)
    cat = CategoryCatalog.load(paths.categories_md)
    return paths, reg, cat


def _commit_payload(
    paths: ProjectPaths,
    reg: AccountRegistry,
    cat: CategoryCatalog,
    payload: Dict[str, Any],
    *,
    simulate_interrupt_at_stage: Optional[str] = None,
) -> Dict[str, Any]:
    prop = tx_module.prepare_commit_proposal_from_payload(paths, reg, cat, payload, operator_mode="script")
    code = prop["payload_sha256"][:8].upper()
    appr = record_owner_commit_approval(
        paths, prop["proposal_id"], owner_confirmation_text=f"APPROVE {code}", interactive_confirmed=True
    )
    tx, ev_pairs, cp_tx, settlements, opts = tx_module.build_transaction_from_payload(paths, reg, prop["payload"])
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
        simulate_interrupt_at_stage=simulate_interrupt_at_stage,
    )


def _mk_acc(aid: str, ccy: str) -> AccountRecord:
    return AccountRecord(
        aid, "Bank", aid, aid, ccy, "Bank", "Active", "2026-12-21",
        actual_opening_date="2026-12-21", relative_folder=f"Accounts/{aid}",
    )


def _mk_entry(
    acc: AccountRecord,
    tid: str,
    dt: date,
    ttype: str,
    amt: str,
    *,
    obs: Optional[List[ObligationRecord]] = None,
    flow: str = "outgoing",
    bal_before: str = "1000.00",
    bal_after: str = "900.00",
    related: Optional[List[str]] = None,
) -> TxEntry:
    tx = TransactionRecord(
        transaction_id=tid,
        account_id=acc.account_id,
        account_display_name=acc.display_name,
        currency=acc.currency,
        transaction_type=ttype,
        title=f"Tx {tid}",
        summary_description=f"Tx {tid}",
        primary_category="Shared Payments",
        primary_subcategory="Settlement",
        local_date=dt,
        local_time=dt_time(12, 0),
        country="Malaysia",
        income_cycle="Cycle 1",
        items=[
            TransactionItem(
                description=f"Item {tid}",
                category="Shared Payments",
                subcategory="Settlement",
                pre_tax_price=Decimal(amt),
                tax_amount=Decimal("0.00"),
                tax_mode="exempt",
                final_price=Decimal(amt),
            )
        ],
        verified_total=Decimal(amt),
        balance_before=Decimal(bal_before),
        balance_after=Decimal(bal_after),
        flow_direction=flow,
        obligations=list(obs or []),
        related_transaction_ids=list(related or []),
    )
    return TxEntry(tx=tx, account=acc, year=dt.year, workbook_rel=f"Accounts/{acc.account_id}/{dt.year}/{dt.year}.xlsx")


# ---------------------------------------------------------------------------
# 1. Zero in-memory mutation & static AST safety (no floats / no writes)
# ---------------------------------------------------------------------------


def test_zero_in_memory_mutation_and_static_ast_safety(tmp_path: Path) -> None:
    acc = _mk_acc("A006", "MYR")
    ob_stale = ObligationRecord(
        "OB-01-01",
        "receivable_shared",
        "Ali",
        "MYR",
        Decimal("100.00"),
        status="UNRESOLVED",  # Deliberately stale vs settled payment
        settlements=[SettlementPaymentRecord("02", Decimal("100.00"), "2027-02-15", "10:00:00", "Malaysia")],
        due_date="2027-01-20",
        due_date_history=[DueDateAmendmentRecord("2027-01-05", "2027-01-20")],
    )
    ob_snapshot = copy.deepcopy(ob_stale)
    entries = [_mk_entry(acc, "01", date(2027, 1, 5), "shared_payment_i_paid", "100.00", obs=[ob_stale])]
    ds = build_dataset_from_records(project_root=tmp_path, accounts=[acc], entries=entries, as_of_date=date(2027, 2, 28))

    for cutoff in (date(2027, 1, 10), date(2027, 1, 31), date(2027, 2, 28), date(2027, 6, 1)):
        _ = analyze_debts(ds, as_of_date=cutoff)
        _ = evaluate_obligation_state_as_of(ob_stale, cutoff, ds.as_of_date)
        _ = evaluate_obligation_as_of(ob_stale, cutoff, ds.as_of_date)
        _ = ds.held_funds_by_currency(as_of_date=cutoff)

    assert ob_stale == ob_snapshot
    assert ob_stale.status == "UNRESOLVED"

    # Static AST audit on Feature 9 code in debt_goals.py, dataset.py, and models.py
    ast_targets = [
        (SCRIPTS_DIR / "accounting_core" / "intelligence" / "debt_goals.py", {"_coerce_as_of_date", "_serialize_obligation_item", "analyze_debts"}),
        (SCRIPTS_DIR / "accounting_core" / "intelligence" / "dataset.py", {"evaluate_obligation_state_as_of", "evaluate_obligation_as_of"}),
        (SCRIPTS_DIR / "accounting_core" / "models.py", {"format_obligation_status_text"}),
    ]
    for src_path, func_names in ast_targets:
        tree = ast.parse(src_path.read_text(encoding="utf-8"))
        found_funcs: set[str] = set()
        for node in ast.walk(tree):
            if isinstance(node, ast.FunctionDef) and node.name in func_names:
                found_funcs.add(node.name)
                for sub in ast.walk(node):
                    if isinstance(sub, ast.Constant) and isinstance(sub.value, float):
                        raise AssertionError(f"Float literal {sub.value} found in {src_path.name}::{node.name}")
                    if isinstance(sub, ast.Call) and isinstance(sub.func, ast.Name) and sub.func.id in ("float", "open"):
                        raise AssertionError(f"Disallowed call {sub.func.id}() in {src_path.name}::{node.name}")
                    if isinstance(sub, ast.Attribute) and sub.attr in ("refresh_status", "render_status_text", "write_text", "write_bytes"):
                        raise AssertionError(f"Disallowed mutating call .{sub.attr}() in {src_path.name}::{node.name}")
        assert found_funcs == func_names, f"Missing audited functions in {src_path.name}: {func_names - found_funcs}"


# ---------------------------------------------------------------------------
# 2. Point-in-time cutoff clamping, origination & repayment after cutoff
# ---------------------------------------------------------------------------


def test_point_in_time_clamping_origination_and_future_repayments(tmp_path: Path) -> None:
    acc = _mk_acc("A006", "MYR")
    ob1 = ObligationRecord(
        "OB-01-01",
        "receivable_shared",
        "Ali",
        "MYR",
        Decimal("100.00"),
        settlements=[
            SettlementPaymentRecord("02", Decimal("40.00"), "2027-01-15", "09:00:00", "Malaysia"),
            SettlementPaymentRecord("03", Decimal("60.00"), "2027-02-15", "18:00:00", "Malaysia"),
        ],
        due_date="2027-01-20",
        due_date_history=[DueDateAmendmentRecord("2027-01-05", "2027-01-20")],
    )
    ob2 = ObligationRecord("OB-04-01", "loan_receivable", "Omar", "MYR", Decimal("250.00"))
    entries = [
        _mk_entry(acc, "01", date(2027, 1, 5), "shared_payment_i_paid", "100.00", obs=[ob1]),
        _mk_entry(acc, "04", date(2027, 2, 20), "loan_lent", "250.00", obs=[ob2]),
    ]
    ds = build_dataset_from_records(project_root=tmp_path, accounts=[acc], entries=entries, as_of_date=date(2027, 2, 28))

    # Jan 10: before any repayment and before OB-04-01 origination
    r_jan10 = analyze_debts(ds, as_of_date=date(2027, 1, 10))
    m10 = r_jan10["currencies"]["MYR"]
    assert [o["obligation_id"] for o in m10["obligations"]] == ["OB-01-01"]
    o10 = m10["obligations"][0]
    assert o10["status"] == "UNRESOLVED"
    assert o10["settled_amount"] == "0.00"
    assert o10["remaining_amount"] == "100.00"
    assert o10["repayment_history"] == []
    assert o10["due_status"] == "scheduled"
    assert o10["days_until_due"] == 10
    assert "Tx 02" not in o10["summary_text"] and "Tx 03" not in o10["summary_text"]

    # Jan 20: partial repayment (40.00) visible, Feb 15 repayment excluded, due_today!
    r_jan20 = analyze_debts(ds, as_of_date=date(2027, 1, 20))
    o20 = r_jan20["currencies"]["MYR"]["obligations"][0]
    assert o20["status"] == "PARTIALLY RESOLVED"
    assert o20["settled_amount"] == "40.00"
    assert o20["remaining_amount"] == "60.00"
    assert [s["settlement_tx_id"] for s in o20["repayment_history"]] == ["02"]
    assert o20["due_status"] == "due_today"
    assert o20["days_until_due"] == 0
    assert r_jan20["currencies"]["MYR"]["summary"]["due_today_count"] == 1
    assert r_jan20["currencies"]["MYR"]["summary"]["approaching_or_due_today_count"] == 1
    assert "60.00 MYR remaining" in o20["summary_text"]

    # Jan 31: still 60.00 remaining, overdue by 11 days; OB-04-01 still absent
    r_jan31 = analyze_debts(ds, as_of_date=date(2027, 1, 31))
    m31 = r_jan31["currencies"]["MYR"]
    assert [o["obligation_id"] for o in m31["obligations"]] == ["OB-01-01"]
    assert m31["summary"]["owed_to_owner_open"] == "60.00"
    assert m31["summary"]["overdue_receivables"] == "60.00"
    assert m31["summary"]["overdue_count"] == 1
    assert m31["obligations"][0]["days_overdue"] == 11

    # Feb 28: OB-01-01 resolved, OB-04-01 open with unknown due date
    r_feb28 = analyze_debts(ds, as_of_date=date(2027, 2, 28))
    m28 = r_feb28["currencies"]["MYR"]
    assert m28["summary"]["owed_to_owner_open"] == "250.00"
    assert m28["summary"]["settled_total"] == "100.00"
    assert m28["summary"]["overdue_count"] == 0
    assert m28["summary"]["due_date_unknown_open_count"] == 1
    assert m28["summary"]["undated_open_receivables"] == "250.00"

    # Clamping when requested as_of_date > dataset.as_of_date (including datetime input)
    r_clamped = analyze_debts(ds, as_of_date=datetime(2027, 6, 1, 14, 30))
    assert r_clamped["as_of_date"] == "2027-02-28"
    assert r_clamped["requested_as_of_date"] == "2027-06-01"
    assert r_clamped["as_of_date_clamped"] is True
    assert r_clamped["warnings"]
    assert r_clamped["currencies"] == r_feb28["currencies"]

    with pytest.raises(ValueError):
        analyze_debts(ds, approaching_days=-1)
    with pytest.raises(ValueError):
        analyze_debts(ds, max_obligations=-5)


# ---------------------------------------------------------------------------
# 3. Cross-currency obligation & filter invariance + Excel round-trip
# ---------------------------------------------------------------------------


def test_cross_currency_obligation_filter_invariance_and_excel_roundtrip(tmp_path: Path) -> None:
    paths, reg, cat = _init_workspace(tmp_path)
    # SAR account pays a shared expense, recording a cross-currency MYR obligation of 80.00 + SAR obligation of 50.00
    _commit_payload(
        paths, reg, cat,
        {
            "account_id": "A001",
            "transaction_type": "shared_payment_i_paid",
            "title": "Cross-Currency Shared Expense",
            "local_date": "2027-01-10",
            "local_time": "14:00:00",
            "country": "Saudi Arabia",
            "income_cycle": "Cycle 1",
            "opening_balance": "1000.00",
            "items": [
                {"description": "Shared hotel", "category": "Travel", "subcategory": "Hotels", "pre_tax_price": "200.00", "tax_amount": "0.00", "tax_mode": "exempt"}
            ],
            "obligations": [
                {"obligation_type": "receivable_shared", "counterparty": "Zaid", "currency": "MYR", "original_amount": "80.00", "due_date": "2027-01-25"},
                {"obligation_type": "receivable_shared", "counterparty": "Hadi", "currency": "SAR", "original_amount": "50.00", "due_date": "2027-01-25"},
            ],
        },
    )
    # Normal MYR account obligation
    _commit_payload(
        paths, reg, cat,
        {
            "account_id": "A006",
            "transaction_type": "loan_lent",
            "title": "Loan to Omar",
            "local_date": "2027-01-12",
            "local_time": "10:00:00",
            "country": "Malaysia",
            "income_cycle": "Cycle 1",
            "opening_balance": "500.00",
            "items": [
                {"description": "Loan principal", "category": "Loans", "subcategory": "Lent", "pre_tax_price": "120.00", "tax_mode": "not_applicable"}
            ],
            "obligations": [
                {"obligation_type": "loan_receivable", "counterparty": "Omar", "currency": "MYR", "original_amount": "120.00"}
            ],
        },
    )

    assert verify_all_canonical_records(paths, reg)["ok"] is True
    sync_res = synchronize_master_workbook(paths, reg, 2027)
    assert sync_res["ok"] is True

    # Reload strictly from canonical Excel (not JSON!)
    ds = load_intelligence_dataset(paths, reg, as_of_date=date(2027, 1, 30), use_cache=False)
    rep_all = analyze_debts(ds)
    rep_myr = analyze_debts(ds, currency="MYR")
    rep_sar = analyze_debts(ds, currency="SAR")

    # Exact currency-filter invariance!
    assert rep_myr["currencies"]["MYR"] == rep_all["currencies"]["MYR"]
    assert rep_myr["charts"]["MYR"] == rep_all["charts"]["MYR"]
    assert rep_sar["currencies"]["SAR"] == rep_all["currencies"]["SAR"]

    # Hand-calculated MYR open = Zaid (80.00 cross-currency on SAR tx) + Omar (120.00) = 200.00; overdue = Zaid 80.00
    assert rep_myr["currencies"]["MYR"]["summary"]["owed_to_owner_open"] == "200.00"
    assert rep_myr["currencies"]["MYR"]["summary"]["overdue_receivables"] == "80.00"
    zaid_ob = next(o for o in rep_myr["currencies"]["MYR"]["obligations"] if o["counterparty"] == "Zaid")
    assert zaid_ob["currency"] == "MYR"
    assert zaid_ob["parent_transaction_currency"] == "SAR"
    assert zaid_ob["is_cross_currency"] is True


# ---------------------------------------------------------------------------
# 4. Dated partial/mixed adjustments & legacy undated records reconciliation
# ---------------------------------------------------------------------------


def test_dated_partial_mixed_and_legacy_undated_adjustments(tmp_path: Path) -> None:
    paths, reg, cat = _init_workspace(tmp_path)

    # A. Prospective dated deposit -> partial return (20) + partial forfeiture (30) on Jan 15 -> write-off (50) on Feb 10
    _commit_payload(
        paths, reg, cat,
        {
            "account_id": "A006",
            "transaction_type": "deposit_paid",
            "title": "Apartment Deposit",
            "local_date": "2027-01-02",
            "local_time": "10:00:00",
            "country": "Malaysia",
            "income_cycle": "Cycle 1",
            "opening_balance": "1000.00",
            "items": [{"description": "Deposit", "category": "Refundable Deposits", "subcategory": "Deposit Paid", "pre_tax_price": "100.00", "tax_mode": "not_applicable"}],
            "obligations": [{"obligation_type": "deposit_recoverable", "counterparty": "Landlord", "original_amount": "100.00"}],
        },
    )
    _commit_payload(
        paths, reg, cat,
        {
            "account_id": "A006",
            "transaction_type": "deposit_returned",
            "title": "Partial Return and Cleaning Forfeiture",
            "local_date": "2027-01-15",
            "local_time": "11:00:00",
            "country": "Malaysia",
            "income_cycle": "Cycle 1",
            "items": [{"description": "Returned portion", "category": "Refundable Deposits", "subcategory": "Deposit Returned", "pre_tax_price": "20.00", "tax_mode": "not_applicable"}],
            "settlement_targets": [
                {"original_tx_id": "01", "obligation_id": "OB-01-01", "amount": "20.00", "is_forfeiture": False},
                {"original_tx_id": "01", "obligation_id": "OB-01-01", "amount": "30.00", "is_forfeiture": True, "note": "Cleaning fee forfeiture"},
            ],
        },
    )
    _commit_payload(
        paths, reg, cat,
        {
            "account_id": "A006",
            "transaction_type": "deposit_forfeited",
            "title": "Write-off Disputed Remainder",
            "local_date": "2027-02-10",
            "local_time": "15:00:00",
            "country": "Malaysia",
            "income_cycle": "Cycle 1",
            "items": [{"description": "Disputed write-off", "category": "Refundable Deposits", "subcategory": "Deposit Forfeited", "pre_tax_price": "50.00", "tax_mode": "not_applicable"}],
            "settlement_targets": [
                {"original_tx_id": "01", "obligation_id": "OB-01-01", "amount": "50.00", "is_forfeiture": False, "is_write_off": True, "note": "Unrecoverable disputed remainder"},
            ],
        },
    )
    assert verify_all_canonical_records(paths, reg)["ok"] is True
    assert synchronize_master_workbook(paths, reg, 2027)["ok"] is True

    ds = load_intelligence_dataset(paths, reg, as_of_date=date(2027, 2, 20), use_cache=False)
    # Jan 10: 0 settled, 0 forf, 0 woff, 100 rem, zero uncertainty
    o_jan10 = analyze_debts(ds, as_of_date=date(2027, 1, 10))["currencies"]["MYR"]["obligations"][0]
    assert (o_jan10["settled_amount"], o_jan10["forfeited_amount"], o_jan10["written_off_amount"], o_jan10["remaining_amount"]) == ("0.00", "0.00", "0.00", "100.00")
    assert o_jan10["status"] == "UNRESOLVED"
    assert o_jan10["adjustment_history"] == []
    assert o_jan10["has_historical_uncertainty"] is False

    # Jan 20: 20 settled, 30 dated forfeiture, 0 woff, 50 rem, zero uncertainty!
    o_jan20 = analyze_debts(ds, as_of_date=date(2027, 1, 20))["currencies"]["MYR"]["obligations"][0]
    assert (o_jan20["settled_amount"], o_jan20["forfeited_amount"], o_jan20["written_off_amount"], o_jan20["remaining_amount"]) == ("20.00", "30.00", "0.00", "50.00")
    assert o_jan20["status"] == "PARTIALLY RESOLVED"
    assert len(o_jan20["repayment_history"]) == 1 and o_jan20["repayment_history"][0]["settlement_tx_id"] == "02"
    assert len(o_jan20["adjustment_history"]) == 1 and o_jan20["adjustment_history"][0]["event_type"] == "forfeiture"
    assert o_jan20["has_historical_uncertainty"] is False

    # Feb 15: 20 settled, 30 forf, 50 woff, 0 rem, FORFEITED / WRITTEN OFF, zero uncertainty!
    o_feb15 = analyze_debts(ds, as_of_date=date(2027, 2, 15))["currencies"]["MYR"]["obligations"][0]
    assert (o_feb15["settled_amount"], o_feb15["forfeited_amount"], o_feb15["written_off_amount"], o_feb15["remaining_amount"]) == ("20.00", "30.00", "50.00", "0.00")
    assert o_feb15["status"] == "FORFEITED / WRITTEN OFF"
    assert [(a["event_type"], a["settlement_tx_id"], a["amount"]) for a in o_feb15["adjustment_history"]] == [
        ("forfeiture", "02", "30.00"),
        ("write_off", "03", "50.00"),
    ]
    assert o_feb15["has_historical_uncertainty"] is False

    # B. Legacy undated forfeiture (no adjustment sub-rows, even WITH a generic related_tx_id!) + Hybrid dated write-off!
    acc = _mk_acc("A006", "MYR")
    ob_hybrid = ObligationRecord(
        "OB-HYB-01",
        "deposit_recoverable",
        "LegacyHotel",
        "MYR",
        Decimal("100.00"),
        forfeited_amount=Decimal("30.00"),  # Legacy undated 30.00 (no dated adjustment entry!)
        written_off_amount=Decimal("20.00"),
        adjustments=[
            SettlementPaymentRecord("12", Decimal("20.00"), "2027-02-05", "10:00:00", "Malaysia", event_type="write_off"),
        ],
    )
    e_orig = _mk_entry(acc, "10", date(2027, 1, 5), "deposit_paid", "100.00", obs=[ob_hybrid], related=["11", "12"])
    # Generic related deposit_forfeited tx on Jan 12 lacks unambiguous obligation link -> must NOT fabricate date!
    e_gen = _mk_entry(acc, "11", date(2027, 1, 12), "deposit_forfeited", "30.00", flow="non_monetary", related=["10"])
    ds_hyb = build_dataset_from_records(project_root=tmp_path, accounts=[acc], entries=[e_orig, e_gen], as_of_date=date(2027, 2, 20))

    # Jan 20 (< Feb 5 < snapshot): legacy 30.00 NOT applied historically; dated Feb 5 20.00 NOT applied yet; disclosed!
    hyb_jan20 = analyze_debts(ds_hyb, as_of_date=date(2027, 1, 20))["currencies"]["MYR"]["obligations"][0]
    assert (hyb_jan20["forfeited_amount"], hyb_jan20["written_off_amount"], hyb_jan20["remaining_amount"]) == ("0.00", "0.00", "100.00")
    assert hyb_jan20["legacy_undated_forfeited_amount"] == "30.00"
    assert hyb_jan20["has_historical_uncertainty"] is True

    # Feb 10 (< snapshot): dated write-off 20.00 IS applied; legacy 30.00 still excluded historically; disclosed!
    hyb_feb10 = analyze_debts(ds_hyb, as_of_date=date(2027, 2, 10))["currencies"]["MYR"]["obligations"][0]
    assert (hyb_feb10["forfeited_amount"], hyb_feb10["written_off_amount"], hyb_feb10["remaining_amount"]) == ("0.00", "20.00", "80.00")
    assert hyb_feb10["dated_written_off_amount"] == "20.00"
    assert hyb_feb10["legacy_undated_forfeited_amount"] == "30.00"
    assert hyb_feb10["has_historical_uncertainty"] is True

    # Feb 20 (== snapshot): BOTH legacy 30.00 + dated 20.00 reconciled cleanly -> rem 50.00, ZERO double counting!
    hyb_cur = analyze_debts(ds_hyb, as_of_date=date(2027, 2, 20))["currencies"]["MYR"]["obligations"][0]
    assert (hyb_cur["forfeited_amount"], hyb_cur["written_off_amount"], hyb_cur["remaining_amount"]) == ("30.00", "20.00", "50.00")
    assert hyb_cur["dated_written_off_amount"] == "20.00"
    assert hyb_cur["legacy_undated_forfeited_amount"] == "30.00"
    assert hyb_cur["has_historical_uncertainty"] is True  # Discloses legacy undated portion

    # C. True legacy workbook round-trip (simulate old Excel with `=30.00` and no `↳ [FORFEITED]` sub-row, then apply new dated write-off)
    maybank = reg.get_account("A006")
    assert maybank is not None
    wb_p = paths.account_workbook(maybank.relative_folder, 2027)
    _commit_payload(
        paths, reg, cat,
        {
            "account_id": "A006",
            "transaction_type": "deposit_paid",
            "title": "Old Format Deposit",
            "local_date": "2027-02-11",
            "local_time": "10:00:00",
            "country": "Malaysia",
            "income_cycle": "Cycle 1",
            "items": [{"description": "Old Deposit", "category": "Refundable Deposits", "subcategory": "Deposit Paid", "pre_tax_price": "100.00", "tax_mode": "not_applicable"}],
            "obligations": [{"obligation_type": "deposit_recoverable", "counterparty": "OldLandlord", "original_amount": "100.00"}],
        },
    )
    # Manually write legacy undated forfeiture onto OB-04-01 in Excel (no sub-row, just I{r}=30.00 & summary text)
    wb = openpyxl.load_workbook(wb_p, data_only=False)
    try:
        ws = wb["Cycle 1"]
        ob_row = next(r for r in range(1, ws.max_row + 1) if ws.cell(r, 2).value == "OB-04-01")
        ws.cell(ob_row, 4, "PARTIALLY RESOLVED")
        ws.cell(ob_row, 5, "PARTIALLY RESOLVED — OldLandlord: 0.00 MYR settled of 100.00 MYR (forfeited: 30.00 MYR); 70.00 MYR remaining.")
        ws.cell(ob_row, 9, 30.00)
        atomic_save_workbook(wb, wb_p)
    finally:
        wb.close()
    # Confirm old workbook parses cleanly!
    txs_old, _ = parse_canonical_workbook(wb_p, maybank, project_root=paths.root)
    ob4_old = next(t for t in txs_old if t.transaction_id == "04").obligations[0]
    assert ob4_old.forfeited_amount == Decimal("30.00")
    assert ob4_old.adjustments == []
    assert ob4_old.legacy_undated_forfeited_amount == Decimal("30.00")
    # Now sync JSON & Master, then commit a new dated write-off of 20.00 on top of the legacy 30.00 forfeiture!
    assert synchronize_master_workbook(paths, reg, 2027, regenerate_json_from_excel=True)["ok"] is True
    _commit_payload(
        paths, reg, cat,
        {
            "account_id": "A006",
            "transaction_type": "deposit_forfeited",
            "title": "Hybrid Dated Write-Off",
            "local_date": "2027-02-12",
            "local_time": "12:00:00",
            "country": "Malaysia",
            "income_cycle": "Cycle 1",
            "items": [{"description": "Write-off", "category": "Refundable Deposits", "subcategory": "Deposit Forfeited", "pre_tax_price": "20.00", "tax_mode": "not_applicable"}],
            "settlement_targets": [{"original_tx_id": "04", "obligation_id": "OB-04-01", "amount": "20.00", "is_write_off": True}],
        },
    )
    txs_after, _ = parse_canonical_workbook(wb_p, maybank, project_root=paths.root)
    ob4_after = next(t for t in txs_after if t.transaction_id == "04").obligations[0]
    assert ob4_after.forfeited_amount == Decimal("30.00")
    assert ob4_after.written_off_amount == Decimal("20.00")
    assert ob4_after.remaining_amount == Decimal("50.00")
    assert ob4_after.legacy_undated_forfeited_amount == Decimal("30.00")
    assert ob4_after.dated_written_off_amount == Decimal("20.00")
    assert len(ob4_after.adjustments) == 1
    assert verify_all_canonical_records(paths, reg)["ok"] is True


# ---------------------------------------------------------------------------
# 5. Due-date amendments, future amendments & legacy undated due-date uncertainty
# ---------------------------------------------------------------------------


def test_due_date_amendments_future_leakage_and_legacy_uncertainty(tmp_path: Path) -> None:
    paths, reg, cat = _init_workspace(tmp_path)
    _commit_payload(
        paths, reg, cat,
        {
            "account_id": "A006",
            "transaction_type": "loan_lent",
            "title": "Loan With Due Date",
            "local_date": "2027-01-01",
            "local_time": "10:00:00",
            "country": "Malaysia",
            "income_cycle": "Cycle 1",
            "opening_balance": "1000.00",
            "items": [{"description": "Loan", "category": "Loans", "subcategory": "Lent", "pre_tax_price": "200.00", "tax_mode": "not_applicable"}],
            "obligations": [
                {"obligation_type": "loan_receivable", "counterparty": "Tariq", "original_amount": "200.00", "due_date": "2027-01-15"},
                {"obligation_type": "loan_receivable", "counterparty": "Nabil", "original_amount": "150.00"},  # Initially undated!
            ],
        },
    )
    # Reject effective_date earlier than origination date
    with pytest.raises(ValueError, match="cannot precede"):
        update_obligation_due_date(paths, reg, "01", "OB-01-01", "2027-02-20", approved=True, effective_date="2026-12-31")

    # Amend OB-01-01 on Feb 1 -> 2027-02-20, then clear on Feb 15 -> None
    r_am1 = update_obligation_due_date(paths, reg, "01", "OB-01-01", "2027-02-20", approved=True, effective_date="2027-02-01")
    assert r_am1["effective_date"] == "2027-02-01"
    r_am2 = update_obligation_due_date(paths, reg, "01", "OB-01-01", None, approved=True, effective_date="2027-02-15")
    assert r_am2["due_date"] is None

    # Add a due date to previously undated OB-01-02 on Feb 10 (setting due_date=2027-01-25!)
    update_obligation_due_date(paths, reg, "01", "OB-01-02", "2027-01-25", approved=True, effective_date="2027-02-10")

    assert synchronize_master_workbook(paths, reg, 2027)["ok"] is True
    assert verify_all_canonical_records(paths, reg)["ok"] is True

    ds = load_intelligence_dataset(paths, reg, as_of_date=date(2027, 3, 1), use_cache=False)

    # As of Jan 20: Tariq had original due_date 2027-01-15 (overdue by 5d); Nabil was still undated (NOT overdue!)
    d_jan20 = {o["obligation_id"]: o for o in analyze_debts(ds, as_of_date=date(2027, 1, 20))["currencies"]["MYR"]["obligations"]}
    assert d_jan20["OB-01-01"]["due_date"] == "2027-01-15"
    assert d_jan20["OB-01-01"]["due_status"] == "overdue"
    assert d_jan20["OB-01-01"]["days_overdue"] == 5
    assert d_jan20["OB-01-02"]["due_date"] is None
    assert d_jan20["OB-01-02"]["due_status"] == "due_date_unknown"

    # As of Feb 14: Tariq amended to 2027-02-20 (approaching_due, 6d; Feb 15 clear NOT leaked!); Nabil now overdue!
    d_feb14 = {o["obligation_id"]: o for o in analyze_debts(ds, as_of_date=date(2027, 2, 14))["currencies"]["MYR"]["obligations"]}
    assert d_feb14["OB-01-01"]["due_date"] == "2027-02-20"
    assert d_feb14["OB-01-01"]["due_status"] == "approaching_due"
    assert d_feb14["OB-01-01"]["days_until_due"] == 6
    assert d_feb14["OB-01-02"]["due_date"] == "2027-01-25"
    assert d_feb14["OB-01-02"]["due_status"] == "overdue"
    assert d_feb14["OB-01-02"]["days_overdue"] == 20

    # As of Feb 20: Tariq cleared on Feb 15 -> due_date_unknown!
    d_feb20 = {o["obligation_id"]: o for o in analyze_debts(ds, as_of_date=date(2027, 2, 20))["currencies"]["MYR"]["obligations"]}
    assert d_feb20["OB-01-01"]["due_date"] is None
    assert d_feb20["OB-01-01"]["due_status"] == "due_date_unknown"

    # Legacy obligation with due_date but NO due_date_history -> NEVER asserts unsupported historical overdue!
    acc = _mk_acc("A006", "MYR")
    ob_leg = ObligationRecord("OB-LEG-01", "loan_receivable", "LegacyFriend", "MYR", Decimal("100.00"), due_date="2027-01-10")
    ds_leg = build_dataset_from_records(
        project_root=tmp_path,
        accounts=[acc],
        entries=[_mk_entry(acc, "01", date(2027, 1, 1), "loan_lent", "100.00", obs=[ob_leg])],
        as_of_date=date(2027, 2, 1),
    )
    r_leg_hist = analyze_debts(ds_leg, as_of_date=date(2027, 1, 15))
    m_leg = r_leg_hist["currencies"]["MYR"]
    assert m_leg["summary"]["overdue_count"] == 0
    assert m_leg["summary"]["overdue_receivables"] == "0.00"
    assert m_leg["summary"]["due_date_unverified_historically_count"] == 1
    assert m_leg["obligations"][0]["due_status"] == "due_date_unverified_historically"
    assert m_leg["obligations"][0]["due_date"] is None
    assert m_leg["obligations"][0]["recorded_due_date"] == "2027-01-10"
    assert m_leg["obligations"][0]["has_historical_uncertainty"] is True

    # At current snapshot (== Feb 1), recorded due_date IS active -> overdue by 22 days
    r_leg_cur = analyze_debts(ds_leg, as_of_date=date(2027, 2, 1))
    assert r_leg_cur["currencies"]["MYR"]["obligations"][0]["due_status"] == "overdue"
    assert r_leg_cur["currencies"]["MYR"]["obligations"][0]["days_overdue"] == 22


# ---------------------------------------------------------------------------
# 6. Full lifecycles, I Hate Money counterparty separation & Features 1-8/10 compatibility
# ---------------------------------------------------------------------------


def test_full_obligation_lifecycles_ihatemoney_flows_and_feature_compatibility(tmp_path: Path) -> None:
    paths, reg, cat = _init_workspace(tmp_path)
    cyc = "Cycle 1"

    # 01: Regular allowance MYR 2000 (starts clean cash position)
    _commit_payload(
        paths, reg, cat,
        {
            "account_id": "A006", "transaction_type": "income_regular_allowance", "title": "Allowance",
            "local_date": "2027-01-01", "local_time": "09:00:00", "country": "Malaysia", "income_cycle": cyc,
            "opening_balance": "1000.00", "start_new_income_cycle": True,
            "items": [{"description": "Allowance", "category": "Income", "subcategory": "Regular Allowance", "pre_tax_price": "2000.00", "tax_mode": "not_applicable"}],
        },
    )
    # 02: Purchase I pay first (100 total: 50 self, 50 Ali receivable)
    _commit_payload(
        paths, reg, cat,
        {
            "account_id": "A006", "transaction_type": "shared_payment_i_paid", "title": "Shared Dinner Ali",
            "local_date": "2027-01-03", "local_time": "19:00:00", "country": "Malaysia", "income_cycle": cyc,
            "items": [{"description": "Dinner", "category": "Dining", "subcategory": "Restaurants", "pre_tax_price": "100.00", "tax_amount": "0.00", "tax_mode": "exempt"}],
            "obligations": [{"obligation_type": "receivable_shared", "counterparty": "Ali", "original_amount": "50.00", "due_date": "2027-01-12"}],
        },
    )
    # 03: Friend's advance (Ali sends 150 advance held on his behalf -> NOT income!)
    _commit_payload(
        paths, reg, cat,
        {
            "account_id": "A006", "transaction_type": "shared_payment_advance_received", "title": "Ali Advance",
            "local_date": "2027-01-04", "local_time": "10:00:00", "country": "Malaysia", "income_cycle": cyc,
            "items": [{"description": "Advance from Ali", "category": "Shared Payments", "subcategory": "Advance", "pre_tax_price": "150.00", "tax_mode": "not_applicable"}],
            "obligations": [{"obligation_type": "advance_held", "counterparty": "Ali", "original_amount": "150.00"}],
        },
    )
    # 04: Apply 60 of Ali's advance toward a shared purchase (90 still held!)
    _commit_payload(
        paths, reg, cat,
        {
            "account_id": "A006", "transaction_type": "shared_payment_i_paid", "title": "Shared Tickets Using Ali Advance",
            "local_date": "2027-01-05", "local_time": "11:00:00", "country": "Malaysia", "income_cycle": cyc,
            "items": [
                {"description": "My ticket", "category": "Entertainment", "subcategory": "Events", "pre_tax_price": "40.00", "tax_amount": "0.00", "tax_mode": "exempt"},
                {"description": "Ali ticket (from advance)", "category": "Shared Payments", "subcategory": "Advance", "pre_tax_price": "60.00", "tax_amount": "0.00", "tax_mode": "exempt"},
            ],
            "settlement_targets": [{"original_tx_id": "03", "obligation_id": "OB-03-01", "amount": "60.00"}],
        },
    )
    # 05: Purchase friend makes on my behalf (Ali paid 75 non-monetary -> I owe Ali 75!)
    _commit_payload(
        paths, reg, cat,
        {
            "account_id": "A006", "transaction_type": "shared_payment_friend_paid", "title": "Ali Paid My Groceries",
            "local_date": "2027-01-06", "local_time": "15:00:00", "country": "Malaysia", "income_cycle": cyc,
            "items": [{"description": "Groceries", "category": "Basic Needs", "subcategory": "Groceries", "pre_tax_price": "75.00", "tax_amount": "0.00", "tax_mode": "exempt"}],
            "obligations": [{"obligation_type": "payable_shared", "counterparty": "Ali", "original_amount": "75.00", "due_date": "2027-01-25"}],
        },
    )
    # 06: Partial repayment I pay Ali (25 of 75 -> 50 remaining; MUST NOT double-count 75 groceries!)
    _commit_payload(
        paths, reg, cat,
        {
            "account_id": "A006", "transaction_type": "shared_payment_repayment_paid", "title": "Partial Repayment to Ali",
            "local_date": "2027-01-08", "local_time": "12:00:00", "country": "Malaysia", "income_cycle": cyc,
            "items": [{"description": "Repayment", "category": "Shared Payments", "subcategory": "Settlement", "pre_tax_price": "25.00", "tax_mode": "not_applicable"}],
            "settlement_targets": [{"original_tx_id": "05", "obligation_id": "OB-05-01", "amount": "25.00"}],
        },
    )
    # 07: Partial reimbursement Ali pays me (30 of 50 -> 20 remaining; NOT income!)
    _commit_payload(
        paths, reg, cat,
        {
            "account_id": "A006", "transaction_type": "shared_payment_reimbursement", "title": "Ali Partial Reimb",
            "local_date": "2027-01-09", "local_time": "14:00:00", "country": "Malaysia", "income_cycle": cyc,
            "items": [{"description": "Reimb", "category": "Shared Payments", "subcategory": "Reimbursement", "pre_tax_price": "30.00", "tax_mode": "not_applicable"}],
            "settlement_targets": [{"original_tx_id": "02", "obligation_id": "OB-02-01", "amount": "30.00"}],
        },
    )
    # 08: Treating Ali (MYR 45 -> personal spending, creates ZERO repayable balance!)
    _commit_payload(
        paths, reg, cat,
        {
            "account_id": "A006", "transaction_type": "shared_payment_treat", "title": "Treat Ali Coffee",
            "local_date": "2027-01-10", "local_time": "16:00:00", "country": "Malaysia", "income_cycle": cyc,
            "items": [{"description": "Coffee treat", "category": "Gifts", "subcategory": "Gifted Purchase", "pre_tax_price": "45.00", "tax_amount": "0.00", "tax_mode": "exempt"}],
            "obligations": [{"obligation_type": "treat", "counterparty": "Ali", "original_amount": "45.00"}],
        },
    )
    # 09: Refundable deposit paid (Landlord MYR 400 -> partial return 150 later)
    _commit_payload(
        paths, reg, cat,
        {
            "account_id": "A006", "transaction_type": "deposit_paid", "title": "Room Deposit",
            "local_date": "2027-01-11", "local_time": "10:00:00", "country": "Malaysia", "income_cycle": cyc,
            "items": [{"description": "Deposit", "category": "Refundable Deposits", "subcategory": "Deposit Paid", "pre_tax_price": "400.00", "tax_mode": "not_applicable"}],
            "obligations": [{"obligation_type": "deposit_recoverable", "counterparty": "Landlord", "original_amount": "400.00"}],
        },
    )
    # 10: Partial deposit return MYR 150 (250 still recoverable)
    _commit_payload(
        paths, reg, cat,
        {
            "account_id": "A006", "transaction_type": "deposit_returned", "title": "Partial Deposit Return",
            "local_date": "2027-01-14", "local_time": "11:00:00", "country": "Malaysia", "income_cycle": cyc,
            "items": [{"description": "Returned deposit", "category": "Refundable Deposits", "subcategory": "Deposit Returned", "pre_tax_price": "150.00", "tax_mode": "not_applicable"}],
            "settlement_targets": [{"original_tx_id": "09", "obligation_id": "OB-09-01", "amount": "150.00"}],
        },
    )
    # 11: Shared subscription MYR 60 (Zaid owes 30)
    _commit_payload(
        paths, reg, cat,
        {
            "account_id": "A006", "transaction_type": "subscription_shared", "title": "Cloud Family",
            "merchant": "Cloud Family", "local_date": "2027-01-15", "local_time": "08:00:00",
            "country": "Malaysia", "income_cycle": cyc,
            "items": [{"description": "Cloud Family", "category": "Subscriptions", "subcategory": "Software", "pre_tax_price": "60.00", "tax_amount": "0.00", "tax_mode": "exempt"}],
            "obligations": [{"obligation_type": "subscription_shared", "counterparty": "Zaid", "original_amount": "30.00", "due_date": "2027-01-22"}],
        },
    )

    ds = load_intelligence_dataset(paths, reg, as_of_date=date(2027, 1, 20), use_cache=False)

    # Hand-calculated Debt Intelligence as of 2027-01-20:
    # - Owed to owner open: Ali 20.00 (overdue, due Jan 12) + Landlord 250.00 (undated) + Zaid 30.00 (approaching, due Jan 22) = 300.00
    # - Owner owes open: Ali 50.00 (approaching, due Jan 25)
    # - Held for others open: Ali 90.00 (undated)
    # - Informational net = 300 - 50 - 90 = +160.00
    # - Treat (45.00) creates ZERO repayable balance!
    db = analyze_debts(ds, as_of_date=date(2027, 1, 20))
    myr = db["currencies"]["MYR"]
    s = myr["summary"]
    assert s["owed_to_owner_open"] == "300.00"
    assert s["owner_owes_open"] == "50.00"
    assert s["held_funds_for_others_open"] == "90.00"
    assert s["net_position_for_owner"] == "160.00"
    assert s["net_position_is_informational"] is True
    assert s["overdue_receivables"] == "20.00"
    assert s["overdue_payables"] == "0.00"
    assert s["repayments_received_total"] == "180.00"  # Ali 30 + Landlord 150
    assert s["repayments_paid_total"] == "25.00"  # Repaid Ali 25
    assert s["held_funds_settled_total"] == "60.00"  # Applied Ali advance 60
    assert s["settled_total"] == "265.00"  # 180 + 25 + 60
    assert s["treat_count"] == 1 and s["treat_total"] == "45.00"

    # Counterparty Ali preserves ALL gross directions & I Hate Money flow attribution intact!
    ali = next(c for c in myr["by_counterparty"] if c["counterparty"] == "Ali")
    assert ali["owed_to_owner"] == "20.00"
    assert ali["owner_owes"] == "50.00"
    assert ali["held_for_counterparty"] == "90.00"
    assert ali["original_owed_to_owner"] == "50.00"
    assert ali["repayments_received"] == "30.00"
    assert ali["original_owner_owes"] == "75.00"
    assert ali["repayments_paid"] == "25.00"
    assert ali["original_held_for_counterparty"] == "150.00"
    assert ali["held_funds_settled"] == "60.00"
    assert ali["net_for_owner"] == "-120.00"  # 20 - 50 - 90 (informational only!)
    assert ali["net_is_informational"] is True
    assert ali["treats_count"] == 1 and ali["treats_total"] == "45.00"
    assert len(ali["obligation_ids"]) == 4  # All 4 individual obligations intact!

    # Accounting boundaries preserved across Features 1, 3, 5, 8, 10:
    # Personal spending = Dinner(50) + MyTicket(40) + FriendPaidGroceries(75) + Treat(45) + Sub(30) = 240.00
    # Verified income = Allowance(2000.00) ONLY (advance 150, reimb 30, deposit return 150 excluded!)
    sp = analyze_spending(ds)
    assert sp["currencies"]["MYR"]["totals"]["personal_net_spend"] == "240.00"
    assert sp["currencies"]["MYR"]["totals"]["verified_income_total"] == "2000.00"

    # Cash balance = 1000 + 2000 - 100 + 150 - 100 - 25 + 30 - 45 - 400 + 150 - 60 = 2600.00
    # Held funds = 90.00 -> Spendable cash in Feature 8 & Feature 10 = 2510.00!
    ff = forecast_financial_position(ds, horizon_cycles=2, debt_report=db)
    assert ff["currencies"]["MYR"]["starting_position"]["total_active_cash_balance"] == "2600.00"
    assert ff["currencies"]["MYR"]["starting_position"]["held_funds_for_others_excluded"] == "90.00"
    assert ff["currencies"]["MYR"]["starting_position"]["starting_spendable_balance"] == "2510.00"
    assert ff["currencies"]["MYR"]["starting_position"]["dated_upcoming_payables_total"] == "50.00"

    sub_r = analyze_subscriptions(ds)
    assert sub_r["currencies"]["MYR"]["totals"]["outstanding_shared_reimbursements"] == "30.00"
    bud_r = recommend_budgets(ds, debt_report=db)
    assert bud_r["currencies"]["MYR"]["obligations_summary"]["held_funds_for_others_total"] == "90.00"
    sg_r = analyze_savings_goals(ds)
    assert sg_r["currencies"]["MYR"]["allocation_integrity"]["available_spendable_balance"] == "2510.00"


# ---------------------------------------------------------------------------
# 7. Cross-year & cross-account links, replayed events & interrupted rollback/retry
# ---------------------------------------------------------------------------


def test_cross_year_cross_account_replayed_events_and_recovery(tmp_path: Path) -> None:
    paths, reg, cat = _init_workspace(tmp_path)

    # Originate loan in 2026 on A006 (Maybank)
    _commit_payload(
        paths, reg, cat,
        {
            "account_id": "A006", "transaction_type": "loan_lent", "title": "2026 Loan to Khalid",
            "local_date": "2026-12-26", "local_time": "10:00:00", "country": "Malaysia", "income_cycle": "Cycle 2026-12",
            "opening_balance": "1000.00",
            "items": [{"description": "Loan", "category": "Loans", "subcategory": "Lent", "pre_tax_price": "200.00", "tax_mode": "not_applicable"}],
            "obligations": [{"obligation_type": "loan_receivable", "counterparty": "Khalid", "original_amount": "200.00", "due_date": "2027-01-20"}],
        },
    )

    # Reject duplicate target within a single commit proposal (replayed target!)
    with pytest.raises(ValueError, match="Duplicate/replayed"):
        tx_module.prepare_commit_proposal_from_payload(
            paths, reg, cat,
            {
                "account_id": "A007", "transaction_type": "loan_repayment_received", "title": "Dup Replay",
                "local_date": "2027-01-10", "local_time": "12:00:00", "country": "Malaysia", "income_cycle": "Cycle 2027-01",
                "opening_balance": "50.00",
                "items": [{"description": "Repay", "category": "Loans", "subcategory": "Repayment", "pre_tax_price": "100.00", "tax_mode": "not_applicable"}],
                "settlement_targets": [
                    {"original_tx_id": "01", "obligation_id": "OB-01-01", "amount": "50.00"},
                    {"original_tx_id": "01", "obligation_id": "OB-01-01", "amount": "50.00"},
                ],
            },
        )

    # Interrupted cross-year + cross-account repayment commit at SETTLEMENTS_UPDATED -> rollback -> clean retry!
    repay_payload = {
        "account_id": "A007", "transaction_type": "loan_repayment_received", "title": "2027 Cross-Account Repayment",
        "local_date": "2027-01-10", "local_time": "12:00:00", "country": "Malaysia", "income_cycle": "Cycle 2027-01",
        "opening_balance": "50.00",
        "items": [{"description": "Partial loan repayment", "category": "Loans", "subcategory": "Repayment", "pre_tax_price": "80.00", "tax_mode": "not_applicable"}],
        "settlement_targets": [{"original_tx_id": "01", "obligation_id": "OB-01-01", "amount": "80.00"}],
    }
    maybank = reg.get_account("A006")
    assert maybank is not None
    wb_2026 = paths.account_workbook(maybank.relative_folder, 2026)
    sha_before_interrupt = sha256_file(wb_2026)

    with pytest.raises(InterruptedError):
        _commit_payload(paths, reg, cat, repay_payload, simulate_interrupt_at_stage="SETTLEMENTS_UPDATED")

    rec_res = inspect_and_recover_interruption(paths, reg, auto_rollback_incomplete=True)
    assert rec_res["ok"] is True
    assert sha256_file(wb_2026) == sha_before_interrupt  # Exact atomic rollback!

    # Retry succeeds cleanly across year 2026 -> 2027 and account A006 -> A007!
    r_ok = _commit_payload(paths, reg, cat, repay_payload)
    assert r_ok["ok"] is True
    assert verify_all_canonical_records(paths, reg)["ok"] is True
    assert synchronize_master_workbook(paths, reg, 2026)["ok"] is True
    assert synchronize_master_workbook(paths, reg, 2027)["ok"] is True

    # Direct replay of apply_settlement_to_obligation with same tx_id MUST be rejected!
    tng = reg.get_account("A007")
    assert tng is not None
    txs_2027, _ = parse_canonical_workbook(paths.account_workbook(tng.relative_folder, 2027), tng, project_root=paths.root)
    repay_tx = txs_2027[0]
    with pytest.raises(ValueError, match="Duplicate/replayed"):
        apply_settlement_to_obligation(paths, reg, "01", "OB-01-01", repay_tx, Decimal("80.00"))

    # Verify cross-year cross-account link preserved in workbook and Debt Intelligence
    ds = load_intelligence_dataset(paths, reg, as_of_date=date(2027, 1, 15), use_cache=False)
    ob_rep = analyze_debts(ds)["currencies"]["MYR"]["obligations"][0]
    assert ob_rep["settled_amount"] == "80.00"
    assert ob_rep["remaining_amount"] == "120.00"
    assert ob_rep["repayment_history"][0]["target_workbook_rel"] is not None
    assert "Touch" in ob_rep["repayment_history"][0]["target_workbook_rel"]

    # Read-only detection of corrupted/replayed settlement & adjustment events in memory (NEVER double-counted!)
    acc = _mk_acc("A006", "MYR")
    ob_corrupt = ObligationRecord(
        "OB-DUP-01", "loan_receivable", "DupFriend", "MYR", Decimal("100.00"),
        settlements=[
            SettlementPaymentRecord("05", Decimal("30.00"), "2027-01-10", "10:00:00", "Malaysia"),
            SettlementPaymentRecord("05", Decimal("30.00"), "2027-01-10", "10:00:00", "Malaysia"),
        ],
        adjustments=[
            SettlementPaymentRecord("06", Decimal("20.00"), "2027-01-12", "11:00:00", "Malaysia", event_type="write_off"),
            SettlementPaymentRecord("06", Decimal("20.00"), "2027-01-12", "11:00:00", "Malaysia", event_type="write_off"),
        ],
    )
    ds_dup = build_dataset_from_records(
        project_root=tmp_path, accounts=[acc],
        entries=[_mk_entry(acc, "01", date(2027, 1, 5), "loan_lent", "100.00", obs=[ob_corrupt])],
        as_of_date=date(2027, 1, 20),
    )
    rep_dup = analyze_debts(ds_dup)
    ob_d = rep_dup["currencies"]["MYR"]["obligations"][0]
    assert ob_d["settled_amount"] == "30.00"  # NOT 60.00!
    assert ob_d["written_off_amount"] == "20.00"  # NOT 40.00!
    assert ob_d["remaining_amount"] == "50.00"  # 100 - 30 - 20
    assert len(ob_d["replayed_events"]) == 2
    assert rep_dup["currencies"]["MYR"]["summary"]["replayed_events_count"] == 2
    assert len(rep_dup["replayed_events_detected"]) == 2


# ---------------------------------------------------------------------------
# 8. Reporting parity (JSON / HTML / Excel), capped truncation & CLI entry points
# ---------------------------------------------------------------------------


def test_reporting_json_html_excel_parity_truncation_and_cli(tmp_path: Path) -> None:
    paths, reg, cat = _init_workspace(tmp_path)
    _commit_payload(
        paths, reg, cat,
        {
            "account_id": "A006", "transaction_type": "shared_payment_i_paid", "title": "Multi-Obligation Expense",
            "local_date": "2027-01-05", "local_time": "12:00:00", "country": "Malaysia", "income_cycle": "Cycle 1",
            "opening_balance": "1000.00",
            "items": [{"description": "Group expense", "category": "Dining", "subcategory": "Restaurants", "pre_tax_price": "300.00", "tax_amount": "0.00", "tax_mode": "exempt"}],
            "obligations": [
                {"obligation_type": "receivable_shared", "counterparty": "Ali", "original_amount": "100.00", "due_date": "2027-01-10"},
                {"obligation_type": "receivable_shared", "counterparty": "Bilal", "original_amount": "80.00", "due_date": "2027-01-20"},
                {"obligation_type": "receivable_shared", "counterparty": "Zaid", "original_amount": "60.00"},
            ],
        },
    )
    # Partial repayment for Ali + CLI due-date amendment for Bilal
    _commit_payload(
        paths, reg, cat,
        {
            "account_id": "A006", "transaction_type": "shared_payment_reimbursement", "title": "Ali Repay",
            "local_date": "2027-01-12", "local_time": "10:00:00", "country": "Malaysia", "income_cycle": "Cycle 1",
            "items": [{"description": "Reimb", "category": "Shared Payments", "subcategory": "Reimbursement", "pre_tax_price": "40.00", "tax_mode": "not_applicable"}],
            "settlement_targets": [{"original_tx_id": "01", "obligation_id": "OB-01-01", "amount": "40.00"}],
        },
    )
    parser = tx_module.build_arg_parser()
    res_due_cli = tx_module.run_cli_command(
        parser.parse_args([
            "--root", str(paths.root), "--command", "set-obligation-due-date",
            "--tx-id", "01", "--obligation-id", "OB-01-02",
            "--due-date", "2027-01-24", "--effective-date", "2027-01-15", "--approve",
        ])
    )
    assert res_due_cli["ok"] is True
    assert res_due_cli["effective_date"] == "2027-01-15"

    # Normal CLI debt command with cap & counterparty filter
    res_cli_all = tx_module.run_cli_command(
        parser.parse_args([
            "--root", str(paths.root), "--command", "intelligence",
            "--intel-feature", "debts", "--as-of-date", "2027-01-20",
        ])
    )
    res_cli_cap = tx_module.run_cli_command(
        parser.parse_args([
            "--root", str(paths.root), "--command", "intelligence",
            "--intel-feature", "debts", "--as-of-date", "2027-01-20", "--max-obligations", "1",
        ])
    )
    # Full summary, category, and counterparty totals MUST stay identical when drilldown is capped!
    assert res_cli_cap["currencies"]["MYR"]["summary"] == res_cli_all["currencies"]["MYR"]["summary"]
    assert res_cli_cap["currencies"]["MYR"]["by_category"] == res_cli_all["currencies"]["MYR"]["by_category"]
    assert res_cli_cap["currencies"]["MYR"]["by_counterparty"] == res_cli_all["currencies"]["MYR"]["by_counterparty"]
    assert len(res_cli_cap["currencies"]["MYR"]["obligations"]) == 1
    assert res_cli_cap["currencies"]["MYR"]["obligations"][0]["obligation_id"] == "OB-01-01"  # Highest priority (overdue)!
    assert res_cli_cap["currencies"]["MYR"]["drilldown_truncation"]["truncated"] is True
    assert res_cli_cap["currencies"]["MYR"]["drilldown_truncation"]["omitted_count"] == 2

    # Export full report bundle via CLI with capped drilldown -> verify JSON / HTML / Excel parity!
    ds = load_intelligence_dataset(paths, reg, as_of_date=date(2027, 1, 20), use_cache=False)
    full = generate_full_intelligence_report(ds, max_drilldown_refs=2)
    bundle = export_full_report_bundle(full, paths.master_records_dir / "DebtReportTest")

    html_txt = Path(bundle["html_path"]).read_text(encoding="utf-8")
    cleaned_html = html_txt.replace('xmlns="http://www.w3.org/2000/svg"', "")
    assert "http://" not in cleaned_html and "https://" not in cleaned_html
    assert "Debt Intelligence &amp; Settlement History" in html_txt
    assert "200.00" in html_txt  # Full open owed_to_owner: Ali(60) + Bilal(80) + Zaid(60) = 200.00
    assert "Drilldown truncated: showing 2 of 3" in html_txt
    assert "Tx 02 (2027-01-12: 40.00)" in html_txt

    wb_rep = openpyxl.load_workbook(bundle["xlsx_path"], data_only=False)
    try:
        ws_db = wb_rep["9 Debt Intelligence"]
        assert len(ws_db._charts) >= 1
        vals = list(ws_db.iter_rows(values_only=True))
        # Exact numeric parity on summary metric row "Owed to Owner" == 200.00
        owed_row = next(r for r in vals if r[0] == "Owed to Owner")
        assert Decimal(str(owed_row[1])).quantize(Decimal("0.01")) == Decimal("200.00")
        overdue_row = next(r for r in vals if r[0] == "Overdue Receivables")
        assert Decimal(str(overdue_row[1])).quantize(Decimal("0.01")) == Decimal("60.00")
        # Truncation disclosure present in derived Excel
        assert any(isinstance(r[0], str) and "Truncated: showing 2 of 3" in r[0] for r in vals)
        # Linked settlement event present in obligations table
        assert any(isinstance(r[13], str) and "Tx 02 (2027-01-12: 40.00)" in r[13] for r in vals if len(r) > 13)
    finally:
        wb_rep.close()


# ---------------------------------------------------------------------------
# 9. Cycle 2 Regressions: duplicate Excel sub-rows, CLI historical cutoff,
#    monotonic/idempotent/Master-synced due-date updates, out-of-order history
# ---------------------------------------------------------------------------


def test_cycle2_duplicate_excel_subrows_cli_historical_cutoff_and_due_date_guards(tmp_path: Path) -> None:
    paths, reg, cat = _init_workspace(tmp_path)
    maybank = reg.get_account("A006")
    assert maybank is not None
    wb_p = paths.account_workbook(maybank.relative_folder, 2027)

    # 1. Commit deposit + dated forfeiture, then inject a duplicate `↳ [FORFEITED]` sub-row in Excel
    _commit_payload(
        paths, reg, cat,
        {
            "account_id": "A006", "transaction_type": "deposit_paid", "title": "Deposit Dup Test",
            "local_date": "2027-01-02", "local_time": "10:00:00", "country": "Malaysia", "income_cycle": "Cycle 1",
            "opening_balance": "1000.00",
            "items": [{"description": "Dep", "category": "Refundable Deposits", "subcategory": "Deposit Paid", "pre_tax_price": "100.00", "tax_mode": "not_applicable"}],
            "obligations": [{"obligation_type": "deposit_recoverable", "counterparty": "DupLandlord", "original_amount": "100.00"}],
        },
    )
    _commit_payload(
        paths, reg, cat,
        {
            "account_id": "A007", "transaction_type": "deposit_forfeited", "title": "Partial Forfeiture",
            "local_date": "2027-01-10", "local_time": "11:00:00", "country": "Malaysia",
            "income_cycle": "Cycle 1", "opening_balance": "50.00",
            "items": [{"description": "Forf", "category": "Refundable Deposits", "subcategory": "Deposit Forfeited", "pre_tax_price": "30.00", "tax_mode": "not_applicable"}],
            "settlement_targets": [{"original_tx_id": "01", "obligation_id": "OB-01-01", "amount": "30.00", "is_forfeiture": True}],
        },
    )
    # Inject a duplicate replayed `↳ [FORFEITED] Tx 02` sub-row into Excel directly & expand SUM range
    wb = openpyxl.load_workbook(wb_p, data_only=False)
    try:
        ws = wb["Cycle 1"]
        ob_r = next(r for r in range(1, ws.max_row + 1) if ws.cell(r, 2).value == "OB-01-01")
        sub_r = ob_r + 1
        ws.insert_rows(sub_r + 1, amount=1)
        for col in range(1, 11):
            ws.cell(sub_r + 1, col, ws.cell(sub_r, col).value)
            ws.cell(sub_r + 1, col).number_format = ws.cell(sub_r, col).number_format
        ws.cell(ob_r, 9, f"=SUM(I{sub_r}:I{sub_r + 1})")
        ws.cell(ob_r, 10, f"=MAX(0,G{ob_r}-I{ob_r})")
        atomic_save_workbook(wb, wb_p)
    finally:
        wb.close()

    # Semantic verifier MUST flag duplicate adjustment sub-row!
    sem = verify_workbook_block_formula_semantics(wb_p, is_master=False)
    assert any("Duplicate/replayed" in err for err in sem["errors"])

    # Read-only parser & evaluator MUST NOT double-count OR misclassify duplicate as legacy undated!
    txs_dup, _ = parse_canonical_workbook(wb_p, maybank, project_root=paths.root)
    ob_dup = next(t for t in txs_dup if t.transaction_id == "01").obligations[0]
    assert ob_dup.legacy_undated_forfeited_amount == Decimal("0.00")
    assert ob_dup.dated_forfeited_amount == Decimal("30.00")
    ds_dup = load_intelligence_dataset(paths, reg, as_of_date=date(2027, 1, 20), use_cache=False)
    rep_dup = analyze_debts(ds_dup)
    ob_rep = rep_dup["currencies"]["MYR"]["obligations"][0]
    assert ob_rep["forfeited_amount"] == "30.00"
    assert ob_rep["legacy_undated_forfeited_amount"] == "0.00"
    assert ob_rep["remaining_amount"] == "70.00"
    assert len(ob_rep["replayed_events"]) == 1

    # 2. Fresh workspace: CLI --as-of-date historical cutoff preserves legacy undated uncertainty!
    paths2, reg2, cat2 = _init_workspace(tmp_path / "ws2")
    m2 = reg2.get_account("A006")
    assert m2 is not None
    wb2_p = paths2.account_workbook(m2.relative_folder, 2027)
    _commit_payload(
        paths2, reg2, cat2,
        {
            "account_id": "A006", "transaction_type": "loan_lent", "title": "Legacy Loan",
            "local_date": "2027-01-05", "local_time": "10:00:00", "country": "Malaysia", "income_cycle": "Cycle 1",
            "opening_balance": "1000.00",
            "items": [{"description": "Loan", "category": "Loans", "subcategory": "Lent", "pre_tax_price": "100.00", "tax_mode": "not_applicable"}],
            "obligations": [{"obligation_type": "loan_receivable", "counterparty": "LegacyBob", "original_amount": "100.00"}],
        },
    )
    # Manually simulate legacy Excel row: undated due_date 2027-01-10 (no [DueLog:...]) + legacy undated 25.00 forfeiture
    wb2 = openpyxl.load_workbook(wb2_p, data_only=False)
    try:
        ws2 = wb2["Cycle 1"]
        ob_r2 = next(r for r in range(1, ws2.max_row + 1) if ws2.cell(r, 2).value == "OB-01-01")
        ws2.cell(ob_r2, 4, "PARTIALLY RESOLVED")
        ws2.cell(ob_r2, 5, "PARTIALLY RESOLVED — LegacyBob: 0.00 MYR settled of 100.00 MYR (forfeited: 25.00 MYR); 75.00 MYR remaining. [Due: 2027-01-10]")
        ws2.cell(ob_r2, 9, 25.00)
        atomic_save_workbook(wb2, wb2_p)
    finally:
        wb2.close()
    assert synchronize_master_workbook(paths2, reg2, 2027, regenerate_json_from_excel=True)["ok"] is True

    # Commit a later Feb 20 transaction so the canonical workbook snapshot advances to 2027-02-20
    _commit_payload(
        paths2, reg2, cat2,
        {
            "account_id": "A006", "transaction_type": "purchase", "title": "Later Purchase",
            "local_date": "2027-02-20", "local_time": "12:00:00", "country": "Malaysia", "income_cycle": "Cycle 1",
            "items": [{"description": "Lunch", "category": "Dining", "subcategory": "Restaurants", "pre_tax_price": "20.00", "tax_amount": "0.00", "tax_mode": "exempt"}],
        },
    )
    parser = tx_module.build_arg_parser()
    cli_hist = tx_module.run_cli_command(
        parser.parse_args([
            "--root", str(paths2.root), "--command", "intelligence",
            "--intel-feature", "debts", "--as-of-date", "2027-01-20",
        ])
    )
    ob_cli = cli_hist["currencies"]["MYR"]["obligations"][0]
    assert ob_cli["due_status"] == "due_date_unverified_historically"
    assert ob_cli["due_date"] is None
    assert ob_cli["recorded_due_date"] == "2027-01-10"
    assert ob_cli["forfeited_amount"] == "0.00"
    assert ob_cli["legacy_undated_forfeited_amount"] == "25.00"
    assert ob_cli["remaining_amount"] == "100.00"
    assert ob_cli["has_historical_uncertainty"] is True
    assert cli_hist["currencies"]["MYR"]["summary"]["overdue_count"] == 0

    # 3. update_obligation_due_date: atomic Master sync, monotonic effective_date guard, idempotent no-op, treat rejection
    r_due1 = update_obligation_due_date(paths2, reg2, "01", "OB-01-01", "2027-03-01", approved=True, effective_date="2027-02-10")
    assert r_due1["due_date"] == "2027-03-01" and not r_due1.get("unchanged")
    # MUST pass verify_all_canonical_records IMMEDIATELY without manual synchronize_master_workbook!
    assert verify_all_canonical_records(paths2, reg2)["ok"] is True

    # Idempotent no-op when setting same due date again (history length unchanged!)
    txs_before_noop, _ = parse_canonical_workbook(wb2_p, m2, project_root=paths2.root)
    hist_before_noop = next(t for t in txs_before_noop if t.transaction_id == "01").obligations[0].due_date_history
    r_noop = update_obligation_due_date(paths2, reg2, "01", "OB-01-01", "2027-03-01", approved=True, effective_date="2027-02-15")
    assert r_noop["due_date"] == "2027-03-01" and r_noop.get("unchanged") is True
    txs_after_noop, _ = parse_canonical_workbook(wb2_p, m2, project_root=paths2.root)
    hist_after_noop = next(t for t in txs_after_noop if t.transaction_id == "01").obligations[0].due_date_history
    assert hist_after_noop == hist_before_noop

    # Reject non-monotonic backdated effective_date < 2027-02-10!
    with pytest.raises(ValueError, match="cannot precede existing recorded amendment date"):
        update_obligation_due_date(paths2, reg2, "01", "OB-01-01", "2027-04-01", approved=True, effective_date="2027-02-05")

    # Reject treat with due_date in build_transaction_from_payload
    with pytest.raises(ValueError, match="Treat obligation"):
        tx_module.prepare_commit_proposal_from_payload(
            paths2, reg2, cat2,
            {
                "account_id": "A006", "transaction_type": "shared_payment_treat", "title": "Bad Treat",
                "local_date": "2027-02-21", "local_time": "10:00:00", "country": "Malaysia", "income_cycle": "Cycle 1",
                "items": [{"description": "Coffee", "category": "Gifts", "subcategory": "Gifted Purchase", "pre_tax_price": "15.00", "tax_amount": "0.00", "tax_mode": "exempt"}],
                "obligations": [{"obligation_type": "treat", "counterparty": "Ali", "original_amount": "15.00", "due_date": "2027-03-01"}],
            },
            operator_mode="script",
        )

    # Out-of-order due_date_history in evaluator selects chronologically latest <= as_of & sorts history
    ob_ooo = ObligationRecord(
        "OB-OOO-01", "loan_receivable", "Tariq", "MYR", Decimal("100.00"),
        due_date="2027-03-10",
        due_date_history=[
            DueDateAmendmentRecord("2027-02-15", "2027-03-10"),
            DueDateAmendmentRecord("2027-01-10", "2027-02-01"),
        ],
    )
    st_feb20 = evaluate_obligation_state_as_of(ob_ooo, date(2027, 2, 20), date(2027, 3, 1))
    assert st_feb20.effective_due_date == "2027-03-10"  # NOT 2027-02-01!
    assert [d.effective_date for d in st_feb20.due_date_history] == ["2027-01-10", "2027-02-15"]


# ---------------------------------------------------------------------------
# 10. Cycle 2 Regressions: tag injection, currency guards, case-insensitive
#     counterparty grouping, Excel max_obligations=0, and Master corruption check
# ---------------------------------------------------------------------------


def test_cycle2_tag_injection_currency_guards_zero_cap_and_master_corruption_recovery(tmp_path: Path) -> None:
    # 1. Model validation guards
    with pytest.raises(ValueError, match="negative"):
        SettlementPaymentRecord("01", Decimal("-5.00"), "2027-01-01", "10:00:00", "Malaysia")
    with pytest.raises(ValueError, match="negative"):
        ObligationRecord("OB-NEG-01", "loan_receivable", "Ali", "MYR", Decimal("-10.00"))
    with pytest.raises(ValueError, match="currency"):
        ObligationRecord("OB-CUR-01", "loan_receivable", "Ali", "M", Decimal("10.00"))
    with pytest.raises(ValueError, match="event_type 'settlement'"):
        ObligationRecord(
            "OB-EVT-01", "loan_receivable", "Ali", "MYR", Decimal("50.00"),
            settlements=[SettlementPaymentRecord("02", Decimal("10.00"), "2027-01-05", "10:00:00", "Malaysia", event_type="forfeiture")],
        )
    ob_treat = ObligationRecord("OB-TR-01", "treat", "Ali", "MYR", Decimal("25.00"), due_date="2027-02-01")
    assert ob_treat.due_date is None and ob_treat.due_date_history == []

    # 2. classify_tx_spending currency isolation + Feature 5 cross-currency obligations + case-insensitive counterparty grouping + Excel max_obligations=0
    acc_sar = _mk_acc("A001", "SAR")
    acc_myr = _mk_acc("A006", "MYR")
    ob_cross_myr = ObligationRecord(
        "OB-01-01", "receivable_shared", "Ali", "MYR", Decimal("80.00"),
        due_date="2027-01-20", due_date_history=[DueDateAmendmentRecord("2027-01-05", "2027-01-20")],
    )
    ob_same_sar = ObligationRecord(
        "OB-01-02", "receivable_shared", "ali", "SAR", Decimal("50.00"),
        due_date="2027-01-20", due_date_history=[DueDateAmendmentRecord("2027-01-05", "2027-01-20")],
    )
    ob_myr_lower = ObligationRecord(
        "OB-02-01", "loan_receivable", "  ali  ", "MYR", Decimal("40.00"),
    )
    e_inc = _mk_entry(acc_myr, "00", date(2027, 1, 1), "income_regular_allowance", "1000.00", flow="incoming", bal_before="500.00", bal_after="1500.00")
    e_sar = _mk_entry(acc_sar, "01", date(2027, 1, 5), "shared_payment_i_paid", "200.00", obs=[ob_cross_myr, ob_same_sar], bal_before="1000.00", bal_after="800.00")
    e_sar.tx.primary_category = "Dining"
    e_sar.tx.items[0].category = "Dining"
    e_sar.tx.items[0].subcategory = "Restaurants"
    e_myr = _mk_entry(acc_myr, "02", date(2027, 1, 6), "loan_lent", "40.00", obs=[ob_myr_lower], bal_before="1500.00", bal_after="1460.00")
    ds = build_dataset_from_records(project_root=tmp_path, accounts=[acc_sar, acc_myr], entries=[e_inc, e_sar, e_myr], as_of_date=date(2027, 1, 25))

    # classify_tx_spending on SAR tx MUST subtract ONLY SAR share (50), NEVER MYR share (80)!
    eff_sar = ds.spending_effect(e_sar)
    assert eff_sar.friend_share == Decimal("50.00")
    assert eff_sar.personal_net_spend == Decimal("150.00")

    # Case-insensitive counterparty grouping merges "Ali" + "  ali  " in MYR; whitespace filter normalizes to None!
    rep_myr = analyze_debts(ds, currency=" MYR ", counterparty="   ")
    assert rep_myr["filters"] == {"currency": "MYR", "counterparty": None, "include_closed": True, "max_obligations": None}
    assert len(rep_myr["currencies"]["MYR"]["by_counterparty"]) == 1
    assert rep_myr["currencies"]["MYR"]["by_counterparty"][0]["counterparty"] == "Ali"
    assert rep_myr["currencies"]["MYR"]["by_counterparty"][0]["owed_to_owner"] == "120.00"  # 80 + 40

    # Feature 5 budget recommendations sees cross-currency MYR receivable (80.00) from SAR parent tx!
    bud = recommend_budgets(ds, currency="MYR")
    assert bud["currencies"]["MYR"]["obligations_summary"]["owed_to_owner_shared_payments"] == "80.00"
    assert bud["currencies"]["MYR"]["obligations_summary"]["owed_to_owner_loans"] == "40.00"

    # Excel + HTML + JSON truncation parity when max_obligations=0
    rep_zero = analyze_debts(ds, currency="MYR", max_obligations=0)
    assert rep_zero["currencies"]["MYR"]["obligations"] == []
    assert rep_zero["currencies"]["MYR"]["summary"]["owed_to_owner_open"] == "120.00"
    assert rep_zero["currencies"]["MYR"]["drilldown_truncation"]["truncated"] is True
    full_zero = generate_full_intelligence_report(ds, currency="MYR", max_drilldown_refs=0)
    bundle0 = export_full_report_bundle(full_zero, tmp_path / "ZeroCapReport")
    wb0 = openpyxl.load_workbook(bundle0["xlsx_path"], data_only=False)
    try:
        vals0 = list(wb0["9 Debt Intelligence"].iter_rows(values_only=True))
        assert any(isinstance(r[0], str) and "Truncated: showing 0 of 2" in r[0] for r in vals0)
    finally:
        wb0.close()

    # 3. End-anchored tag injection immunity, cross-currency settlement guard, and genuine Master corruption check during recovery!
    paths, reg, cat = _init_workspace(tmp_path / "ws_rec")
    _commit_payload(
        paths, reg, cat,
        {
            "account_id": "A006", "transaction_type": "loan_lent", "title": "Tag Injection Loan",
            "local_date": "2027-01-05", "local_time": "10:00:00", "country": "Malaysia", "income_cycle": "Cycle 1",
            "opening_balance": "1000.00",
            "items": [{"description": "Loan", "category": "Loans", "subcategory": "Lent", "pre_tax_price": "200.00", "tax_mode": "not_applicable"}],
            "obligations": [{
                "obligation_type": "loan_receivable",
                "counterparty": "Sam [Due: 2020-01-01]",
                "original_amount": "200.00",
                "due_date": "2027-03-01",
            }],
        },
    )
    maybank = reg.get_account("A006")
    assert maybank is not None
    txs_tag, _ = parse_canonical_workbook(paths.account_workbook(maybank.relative_folder, 2027), maybank, project_root=paths.root)
    assert txs_tag[0].obligations[0].due_date == "2027-03-01"
    assert [d.due_date for d in txs_tag[0].obligations[0].due_date_history] == ["2027-03-01"]

    # Cross-currency settlement guard in apply_settlement_to_obligation: SAR tx CANNOT settle MYR obligation!
    sar_repay_tx = _mk_entry(_mk_acc("A001", "SAR"), "99", date(2027, 1, 10), "loan_repayment_received", "50.00", flow="incoming").tx
    with pytest.raises(ValueError, match="currency mismatch"):
        apply_settlement_to_obligation(paths, reg, "01", "OB-01-01", sar_repay_tx, Decimal("50.00"))

    # Simulate Stage 5 interruption on valid MYR repayment, then corrupt Master balance on Tx 01 -> recovery MUST detect it!
    repay_p = {
        "account_id": "A006", "transaction_type": "loan_repayment_received", "title": "Partial Repay",
        "local_date": "2027-01-12", "local_time": "11:00:00", "country": "Malaysia", "income_cycle": "Cycle 1",
        "items": [{"description": "Repay", "category": "Loans", "subcategory": "Repayment", "pre_tax_price": "50.00", "tax_mode": "not_applicable"}],
        "settlement_targets": [{"original_tx_id": "01", "obligation_id": "OB-01-01", "amount": "50.00"}],
    }
    with pytest.raises(InterruptedError):
        _commit_payload(paths, reg, cat, repay_p, simulate_interrupt_at_stage="SETTLEMENTS_UPDATED")

    # Corrupt Master 2027 balance_after on Tx 01 (unrelated to in-flight obligation state!)
    master_p = paths.master_workbook(2027)
    mwb = openpyxl.load_workbook(master_p, data_only=False)
    try:
        mws = mwb["Cycle 1"]
        bal_row = find_transaction_blocks(mws)[0]["bal_after_row"]
        mws.cell(bal_row, 8, 999999.00)
        atomic_save_workbook(mwb, master_p)
    finally:
        mwb.close()

    rec_corrupt = inspect_and_recover_interruption(paths, reg, auto_rollback_incomplete=True)
    assert rec_corrupt["ok"] is False
    rec_text = str(rec_corrupt)
    assert "Master" in rec_text and ("balance" in rec_text.lower() or "mismatch" in rec_text.lower())

    # 4. Cycle 3 Audit Regressions:
    # 4a. Undated adjustment sub-row NEVER double-counted on Excel rewrite, and semantic verifier flags missing date!
    ob_undated_adj = ObligationRecord(
        "OB-UA-01", "deposit_recoverable", "HotelUA", "MYR", Decimal("100.00"),
        adjustments=[SettlementPaymentRecord("09", Decimal("30.00"), "", "10:00:00", "Malaysia", event_type="forfeiture")],
    )
    assert ob_undated_adj.forfeited_amount == Decimal("30.00")
    tx_ua = _mk_entry(_mk_acc("A006", "MYR"), "01", date(2027, 1, 5), "deposit_paid", "100.00", obs=[ob_undated_adj], bal_before="1000.00", bal_after="900.00").tx
    ua_wb_p = tmp_path / "undated_adj_test.xlsx"
    create_blank_account_workbook(ua_wb_p, 2027, "Maybank", "MYR")
    wb_ua = openpyxl.load_workbook(ua_wb_p, data_only=False)
    try:
        ws_ua = rebuild_sheet_with_transactions(
            wb=wb_ua, year=2027, cycle_title="Cycle 1", account_display="Maybank", currency="MYR",
            opening_balance=Decimal("1000.00"), transactions=[tx_ua], proof_hyperlinks={}, is_master=False,
        )
        ob_r_ua = next(r for r in range(1, ws_ua.max_row + 1) if ws_ua.cell(r, 2).value == "OB-UA-01")
        # MUST be pure =SUM(...) with ZERO +30.00 double-count!
        assert str(ws_ua.cell(ob_r_ua, 9).value) == f"=SUM(I{ob_r_ua + 1}:I{ob_r_ua + 1})"
        atomic_save_workbook(wb_ua, ua_wb_p)
    finally:
        wb_ua.close()
    sem_ua = verify_workbook_block_formula_semantics(ua_wb_p, is_master=False)
    assert any("missing a valid local date" in err for err in sem_ua["errors"])

    # 4b. Feature 3 subscription intelligence MUST NOT mix foreign-currency obligation into subscription tx currency!
    ob_sub_myr = ObligationRecord("OB-SUB-01", "subscription_shared", "Zaid", "MYR", Decimal("30.00"))
    e_sub_sar = _mk_entry(acc_sar, "50", date(2027, 1, 10), "subscription_shared", "100.00", obs=[ob_sub_myr], bal_before="800.00", bal_after="700.00")
    e_sub_sar.tx.title = "Cloud Sub SAR"
    e_sub_sar.tx.merchant = "Cloud Sub SAR"
    e_sub_sar.tx.primary_category = "Subscriptions"
    e_sub_sar.tx.items[0].category = "Subscriptions"
    e_sub_sar.tx.items[0].subcategory = "Software"
    ds_sub = build_dataset_from_records(project_root=tmp_path, accounts=[acc_sar], entries=[e_sub_sar], as_of_date=date(2027, 1, 25))
    sub_sar = analyze_subscriptions(ds_sub)["currencies"]["SAR"]
    assert sub_sar["totals"]["outstanding_shared_reimbursements"] == "0.00"
    assert sub_sar["totals"]["historical_personal_net_spend"] == "100.00"

    # 4c. Stage 5 recovery MUST catch tampered JSON due_date on the targeted obligation (only inflight_tx_id events exempt!)
    paths_j, reg_j, cat_j = _init_workspace(tmp_path / "ws_json_tamper")
    _commit_payload(
        paths_j, reg_j, cat_j,
        {
            "account_id": "A006", "transaction_type": "loan_lent", "title": "JSON Tamper Loan",
            "local_date": "2027-01-05", "local_time": "10:00:00", "country": "Malaysia", "income_cycle": "Cycle 1",
            "opening_balance": "1000.00",
            "items": [{"description": "Loan", "category": "Loans", "subcategory": "Lent", "pre_tax_price": "200.00", "tax_mode": "not_applicable"}],
            "obligations": [{"obligation_type": "loan_receivable", "counterparty": "Hadi", "original_amount": "200.00", "due_date": "2027-02-01"}],
        },
    )
    with pytest.raises(InterruptedError):
        _commit_payload(
            paths_j, reg_j, cat_j,
            {
                "account_id": "A006", "transaction_type": "loan_repayment_received", "title": "Repay",
                "local_date": "2027-01-12", "local_time": "11:00:00", "country": "Malaysia", "income_cycle": "Cycle 1",
                "items": [{"description": "Repay", "category": "Loans", "subcategory": "Repayment", "pre_tax_price": "50.00", "tax_mode": "not_applicable"}],
                "settlement_targets": [{"original_tx_id": "01", "obligation_id": "OB-01-01", "amount": "50.00"}],
            },
            simulate_interrupt_at_stage="SETTLEMENTS_UPDATED",
        )
    # Tamper JSON due_date on targeted OB-01-01 -> Stage 5 never changes due_date, so recovery MUST halt!
    import json as _json
    ev_dir_j = paths_j.account_evidence_dir(reg_j.get_account("A006").relative_folder, 2027)
    jp_01 = next(ev_dir_j.glob("01_*_Transaction01.json"))
    jdata = _json.loads(jp_01.read_text(encoding="utf-8"))
    jdata["obligations"][0]["due_date"] = "2027-12-31"
    jp_01.write_text(_json.dumps(jdata, indent=2), encoding="utf-8")
    rec_jtamper = inspect_and_recover_interruption(paths_j, reg_j, auto_rollback_incomplete=True)
    assert rec_jtamper["ok"] is False
    assert "due_date" in str(rec_jtamper)

    # 4d. Payload validation rejects inconsistent or pre-origination due_date_history!
    with pytest.raises(ValueError, match="cannot precede transaction date"):
        tx_module.build_transaction_from_payload(
            paths_j, reg_j,
            {
                "account_id": "A006", "transaction_type": "loan_lent", "title": "Bad DH",
                "local_date": "2027-02-01", "local_time": "10:00:00", "country": "Malaysia", "income_cycle": "Cycle 1",
                "balance_before": "1000.00",
                "items": [{"description": "Loan", "category": "Loans", "subcategory": "Lent", "pre_tax_price": "50.00", "tax_mode": "not_applicable"}],
                "obligations": [{
                    "obligation_type": "loan_receivable", "counterparty": "Hadi", "original_amount": "50.00",
                    "due_date": "2027-03-01",
                    "due_date_history": [{"effective_date": "2027-01-01", "due_date": "2027-03-01"}],
                }],
            },
        )
