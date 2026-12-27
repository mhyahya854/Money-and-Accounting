"""Comprehensive Synthetic Test Suite for All Ten Financial Intelligence Features.

Tests every feature against independently hand-calculated expected Decimal values
using strictly isolated temporary workspaces — NEVER touches live financial workbooks.
Covers:
- Canonical Excel round-trip of standardized product units & optional obligation due dates
- Feature 1: Spending Analysis (gross vs net, transfers/loans/deposits/reimbursements/refunds/historical exclusion)
- Feature 2: Spending Forecasts (actual vs predicted separation, recurring, commitments, seasonality, uncertainty, backtest)
- Feature 3: Subscription Intelligence (cadence, D360 subscription account, monthly/annual eq, price rise + FX/tax attribution, overlaps, missing renewal, unexpected charge, shared reimbursements)
- Feature 4: Personal Inflation & Purchasing Power (unit normalization, shrinkflation, fixed basket, tax/discount/FX/consumption decomposition, geographic prices, goal repricing, missing size honesty)
- Feature 5: Budget Recommendations (advisory-only, inflation/debt/savings/essentials priority, overspending & remaining)
- Feature 6: Financial Anomaly Detection (large purchase MAD/IQR, duplicate charge, unexpected recurring, subscription change, unexpected bank fee, foreign currency, deduplication, no fraud claim / no ledger mutation)
- Feature 7: Travel Expenditure Analysis (verified physical country != bank country, Journal timeline, multi-country SAR/MYR/PKR currency isolation, daily & bucket breakdown, unknown country)
- Feature 8: Financial Forecasting & Cash Runway (spendable balance excl held funds, 3 scenarios, delayed income trough, unexpected shock, shortfalls)
- Feature 9: Debt Intelligence (receivables, payables, loans, advances, deposits, shared subs, partial settlements, forfeited/written-off, due_date_unknown NEVER overdue, approaching/due_today/overdue)
- Feature 10: Savings Goals (non-double-allocation guard, held-funds exclusion, repricing & completion projection)
- Reporting & Charts parity (JSON, offline HTML+SVG, derived native OpenPyXL charts match underlying exact Decimal calculations; canonical workbooks strictly unmodified; CLI & 100% offline/AI-free).
"""

from __future__ import annotations

import hashlib
import json
import os
import shutil
import sys
from datetime import date, time
from decimal import Decimal
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple

import openpyxl
import pytest

SCRIPTS_DIR = Path(__file__).resolve().parent.parent
LIVE_ROOT = SCRIPTS_DIR.parent
if str(SCRIPTS_DIR) not in sys.path:
    sys.path.insert(0, str(SCRIPTS_DIR))

import Transaction as tx_module  # noqa: E402
from accounting_core.approvals import record_owner_commit_approval  # noqa: E402
from accounting_core.categories import CategoryCatalog  # noqa: E402
from accounting_core.excel_engine import create_blank_account_workbook, create_blank_master_workbook  # noqa: E402
from accounting_core.html_proof import extract_embedded_files, sha256_file  # noqa: E402
from accounting_core.intelligence import (  # noqa: E402
    analyze_debts,
    analyze_personal_inflation,
    analyze_savings_goals,
    analyze_spending,
    analyze_subscriptions,
    analyze_travel_expenditure,
    detect_anomalies,
    export_full_report_bundle,
    forecast_financial_position,
    forecast_spending,
    generate_full_intelligence_report,
    load_intelligence_dataset,
    normalize_measurement,
    parse_verified_size_text,
    recommend_budgets,
    save_intelligence_config,
    upsert_savings_goal,
)
from accounting_core.paths import ProjectPaths  # noqa: E402
from accounting_core.registry import AccountRegistry  # noqa: E402
from test_fixtures import create_seeded_test_registry  # noqa: E402
from accounting_core.settlements import update_obligation_due_date  # noqa: E402
from accounting_core.workflow_engine import commit_transaction  # noqa: E402


def _init_isolated_workspace(tmp_path: Path) -> Tuple[ProjectPaths, AccountRegistry, CategoryCatalog]:
    root = tmp_path / "intel_ws"
    (root / "Scripts" / "Templates").mkdir(parents=True, exist_ok=True)
    (root / "Scripts" / "Z-Temporary").mkdir(parents=True, exist_ok=True)
    (root / "Master Records" / "2026").mkdir(parents=True, exist_ok=True)
    (root / "Master Records" / "2027").mkdir(parents=True, exist_ok=True)

    shutil.copy2(LIVE_ROOT / "Money and Accounting - Categories and Subcategories.md", root)
    shutil.copy2(LIVE_ROOT / "Money and Accounting - Rules.md", root)
    for fn in ("Account Registry.xlsx", "Transaction.xlsx", "Transaction.json", "Transaction Proof.html"):
        src = LIVE_ROOT / "Scripts" / "Templates" / fn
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
    )


def _seed_rich_multi_currency_fixture(tmp_path: Path) -> Tuple[ProjectPaths, AccountRegistry, CategoryCatalog]:
    """Commit a realistic multi-account, multi-currency, multi-cycle canonical Excel fixture."""
    paths, reg, cat = _init_isolated_workspace(tmp_path)

    # Cycle 1: Dec 2026 - Jan 2027 (MYR Maybank A006, SAR D360 Daily A001, SAR D360 Subs A002, PKR Cash A011)
    cyc1 = "25 Dec 2026 – 24 Jan 2027"
    cyc2 = "25 Jan 2027 – 24 Feb 2027"
    cyc3 = "25 Feb 2027 – 24 Mar 2027"

    tx_payloads: List[Dict[str, Any]] = [
        # 01: Regular Allowance MYR 2000 into Maybank (opening 1000 -> 3000)
        {
            "account_id": "A006",
            "transaction_type": "income_regular_allowance",
            "title": "Dec Regular Allowance",
            "local_date": "2026-12-25",
            "local_time": "09:00:00",
            "country": "Malaysia",
            "income_cycle": cyc1,
            "opening_balance": "1000.00",
            "start_new_income_cycle": True,
            "items": [{"description": "Regular Allowance", "category": "Income", "subcategory": "Regular Allowance", "pre_tax_price": "2000.00", "tax_mode": "not_applicable"}],
        },
        # 02: Groceries in Malaysia (Cycle 1 baseline basket: Rice 1 kg @ 10.00 + Milk 1 L @ 8.00 = 18.00)
        {
            "account_id": "A006",
            "transaction_type": "purchase",
            "title": "Jaya Grocer Essentials",
            "merchant": "Jaya Grocer",
            "local_date": "2026-12-26",
            "local_time": "14:00:00",
            "country": "Malaysia",
            "income_cycle": cyc1,
            "items": [
                {
                    "description": "Faiza Basmati Rice 1 kg",
                    "product_key": "faiza_basmati_rice",
                    "brand": "Faiza",
                    "unit_quantity": "1",
                    "unit_of_measure": "kg",
                    "category": "Basic Needs",
                    "subcategory": "Rice",
                    "pre_tax_price": "10.00",
                    "tax_amount": "0.00",
                    "tax_mode": "exempt",
                },
                {
                    "description": "Dutch Lady Milk 1 L",
                    "product_key": "dutch_lady_milk",
                    "brand": "Dutch Lady",
                    "unit_quantity": "1000",
                    "unit_of_measure": "ml",
                    "category": "Basic Needs",
                    "subcategory": "Dairy",
                    "pre_tax_price": "8.00",
                    "tax_amount": "0.00",
                    "tax_mode": "exempt",
                },
            ],
        },
        # 03: Shared dinner MYR 100 (owner pays 100, Ali owes 50 -> personal net = 50, gross = 100) with explicit due date
        {
            "account_id": "A006",
            "transaction_type": "shared_payment_i_paid",
            "title": "Dinner with Ali",
            "merchant": "Nasi Kandar Pelita",
            "local_date": "2026-12-27",
            "local_time": "20:00:00",
            "country": "Malaysia",
            "income_cycle": cyc1,
            "items": [{"description": "Dinner meals", "category": "Dining", "subcategory": "Restaurants", "pre_tax_price": "100.00", "tax_amount": "0.00", "tax_mode": "exempt"}],
            "obligations": [
                {"obligation_type": "receivable_shared", "counterparty": "Ali", "original_amount": "50.00", "due_date": "2027-01-10"}
            ],
        },
        # 04: Internal transfer MYR 200 from Maybank (A006) to Touch 'n Go (A007) — MUST BE EXCLUDED from spending!
        {
            "account_id": "A006",
            "transaction_type": "internal_transfer",
            "title": "Top up TnG",
            "local_date": "2026-12-28",
            "local_time": "10:00:00",
            "country": "Malaysia",
            "income_cycle": cyc1,
            "counterparty_account_id": "A007",
            "counterparty_opening_balance": "100.00",
            "items": [{"description": "Transfer to TnG", "category": "Transfers", "subcategory": "Internal Transfer", "pre_tax_price": "200.00", "tax_mode": "not_applicable"}],
        },
        # 05: Loan lent to Omar MYR 300 (NO due date -> MUST NEVER be marked overdue!)
        {
            "account_id": "A006",
            "transaction_type": "loan_lent",
            "title": "Loan to Omar",
            "local_date": "2026-12-29",
            "local_time": "12:00:00",
            "country": "Malaysia",
            "income_cycle": cyc1,
            "items": [{"description": "Loan principal", "category": "Loans", "subcategory": "Lent", "pre_tax_price": "300.00", "tax_mode": "not_applicable"}],
            "obligations": [{"obligation_type": "loan_receivable", "counterparty": "Omar", "original_amount": "300.00"}],
        },
        # 06: Friend Advance held for Bilal MYR 150 (NOT income, NOT spendable cash!)
        {
            "account_id": "A006",
            "transaction_type": "shared_payment_advance_received",
            "title": "Advance held for Bilal",
            "local_date": "2026-12-30",
            "local_time": "11:00:00",
            "country": "Malaysia",
            "income_cycle": cyc1,
            "items": [{"description": "Advance held", "category": "Shared Payments", "subcategory": "Advance", "pre_tax_price": "150.00", "tax_mode": "not_applicable"}],
            "obligations": [{"obligation_type": "advance_held", "counterparty": "Bilal", "original_amount": "150.00", "due_date": "2027-03-15"}],
        },
        # 07: Refundable deposit paid MYR 400 (NOT spending while recoverable!)
        {
            "account_id": "A006",
            "transaction_type": "deposit_paid",
            "title": "Room Deposit",
            "local_date": "2026-12-31",
            "local_time": "15:00:00",
            "country": "Malaysia",
            "income_cycle": cyc1,
            "items": [{"description": "Security deposit", "category": "Refundable Deposits", "subcategory": "Deposit Paid", "pre_tax_price": "400.00", "tax_mode": "not_applicable"}],
            "obligations": [{"obligation_type": "deposit_recoverable", "counterparty": "Landlord", "original_amount": "400.00"}],
        },
        # 08: Partial reimbursement from Ali MYR 30 (reduces OB-03-01 to 20.00 remaining; NOT income!)
        {
            "account_id": "A006",
            "transaction_type": "shared_payment_reimbursement",
            "title": "Ali partial payback",
            "local_date": "2027-01-05",
            "local_time": "18:00:00",
            "country": "Malaysia",
            "income_cycle": cyc1,
            "items": [{"description": "Reimbursement from Ali", "category": "Shared Payments", "subcategory": "Reimbursement", "pre_tax_price": "30.00", "tax_mode": "not_applicable"}],
            "settlement_targets": [{"original_tx_id": "03", "obligation_id": "OB-03-01", "amount": "30.00"}],
        },
        # 09: D360 Subscriptions (SAR) — Shared Netflix Family SAR 60 (Zaid owes 30 -> personal 30) Cycle 1
        {
            "account_id": "A002",
            "transaction_type": "subscription_shared",
            "title": "Netflix Family Plan",
            "merchant": "Netflix Family",
            "local_date": "2027-01-01",
            "local_time": "08:00:00",
            "country": "Malaysia",
            "income_cycle": cyc1,
            "opening_balance": "1000.00",
            "items": [{"description": "Netflix Family Monthly", "category": "Subscriptions", "subcategory": "Entertainment", "pre_tax_price": "60.00", "tax_amount": "0.00", "tax_mode": "exempt"}],
            "obligations": [{"obligation_type": "subscription_shared", "counterparty": "Zaid", "original_amount": "30.00", "due_date": "2027-01-15"}],
        },
        # 10: D360 Subscriptions (SAR) — Spotify Individual SAR 20 (overlapping Entertainment sub!) Cycle 1
        {
            "account_id": "A002",
            "transaction_type": "subscription_individual",
            "title": "Spotify Premium",
            "merchant": "Spotify",
            "local_date": "2027-01-03",
            "local_time": "09:00:00",
            "country": "Malaysia",
            "income_cycle": cyc1,
            "items": [{"description": "Spotify Individual", "category": "Subscriptions", "subcategory": "Entertainment", "pre_tax_price": "20.00", "tax_amount": "0.00", "tax_mode": "exempt"}],
        },
        # 11: Purchase in Saudi Arabia using Malaysian Maybank card! (MUST count under Saudi Arabia, NOT Malaysia!)
        {
            "account_id": "A006",
            "transaction_type": "purchase",
            "title": "Riyadh Airport Meal",
            "merchant": "AlBaik",
            "local_date": "2027-01-15",
            "local_time": "13:30:00",
            "country": "Saudi Arabia",
            "income_cycle": cyc1,
            "purchase_currency": "SAR",
            "purchase_amount": "40.00",
            "exchange_rate": "1.20",
            "bank_deduction": "48.00",
            "items": [
                {
                    "description": "AlBaik Meal",
                    "category": "Dining",
                    "subcategory": "Restaurants",
                    "pre_tax_price": "48.00",
                    "tax_amount": "0.00",
                    "tax_mode": "exempt",
                    "original_currency": "SAR",
                    "original_amount": "40.00",
                }
            ],
        },
        # 12: Regular Allowance Cycle 2 MYR 2000
        {
            "account_id": "A006",
            "transaction_type": "income_regular_allowance",
            "title": "Jan Regular Allowance",
            "local_date": "2027-01-25",
            "local_time": "09:00:00",
            "country": "Malaysia",
            "income_cycle": cyc2,
            "start_new_income_cycle": True,
            "previous_income_cycle": cyc1,
            "items": [{"description": "Regular Allowance", "category": "Income", "subcategory": "Regular Allowance", "pre_tax_price": "2000.00", "tax_mode": "not_applicable"}],
        },
        # 13: Cycle 2 Groceries — Rice 1 kg rose 10 -> 12 (+20%), Milk SHRINKFLATION: 800 ml @ 8.00 (unit price 8/L -> 10/L = +25%!)
        {
            "account_id": "A006",
            "transaction_type": "purchase",
            "title": "Jaya Grocer Cycle 2",
            "merchant": "Jaya Grocer",
            "local_date": "2027-01-28",
            "local_time": "14:00:00",
            "country": "Malaysia",
            "income_cycle": cyc2,
            "items": [
                {
                    "description": "Faiza Basmati Rice 1 kg",
                    "product_key": "faiza_basmati_rice",
                    "brand": "Faiza",
                    "unit_quantity": "1",
                    "unit_of_measure": "kg",
                    "category": "Basic Needs",
                    "subcategory": "Rice",
                    "pre_tax_price": "12.00",
                    "tax_amount": "0.00",
                    "tax_mode": "exempt",
                },
                {
                    "description": "Dutch Lady Milk 800 ml",
                    "product_key": "dutch_lady_milk",
                    "brand": "Dutch Lady",
                    "unit_quantity": "800",
                    "unit_of_measure": "ml",
                    "category": "Basic Needs",
                    "subcategory": "Dairy",
                    "pre_tax_price": "8.00",
                    "tax_amount": "0.00",
                    "tax_mode": "exempt",
                },
            ],
        },
        # 14: Cycle 2 Netflix price increase SAR 60 -> 72 (+20%, Zaid owes 36 -> personal 36)
        {
            "account_id": "A002",
            "transaction_type": "subscription_shared",
            "title": "Netflix Family Plan",
            "merchant": "Netflix Family",
            "local_date": "2027-02-01",
            "local_time": "08:00:00",
            "country": "Malaysia",
            "income_cycle": cyc2,
            "items": [{"description": "Netflix Family Monthly", "category": "Subscriptions", "subcategory": "Entertainment", "pre_tax_price": "72.00", "tax_amount": "0.00", "tax_mode": "exempt"}],
            "obligations": [{"obligation_type": "subscription_shared", "counterparty": "Zaid", "original_amount": "36.00", "due_date": "2027-02-15"}],
        },
        # 15: Cycle 2 Spotify SAR 20
        {
            "account_id": "A002",
            "transaction_type": "subscription_individual",
            "title": "Spotify Premium",
            "merchant": "Spotify",
            "local_date": "2027-02-03",
            "local_time": "09:00:00",
            "country": "Malaysia",
            "income_cycle": cyc2,
            "items": [{"description": "Spotify Individual", "category": "Subscriptions", "subcategory": "Entertainment", "pre_tax_price": "20.00", "tax_amount": "0.00", "tax_mode": "exempt"}],
        },
        # 16: Purchase MYR 60 + Partial refund MYR 20 (net personal = 40!)
        {
            "account_id": "A006",
            "transaction_type": "purchase",
            "title": "Clothing Order",
            "merchant": "Uniqlo",
            "local_date": "2027-02-05",
            "local_time": "16:00:00",
            "country": "Malaysia",
            "income_cycle": cyc2,
            "items": [{"description": "Cotton Shirt", "category": "Clothing", "subcategory": "Shirts", "pre_tax_price": "60.00", "tax_amount": "0.00", "tax_mode": "exempt"}],
        },
        # 17: Partial refund MYR 20 linked to Tx 16
        {
            "account_id": "A006",
            "transaction_type": "refund_partial",
            "title": "Uniqlo Partial Refund",
            "merchant": "Uniqlo",
            "local_date": "2027-02-08",
            "local_time": "11:00:00",
            "country": "Malaysia",
            "income_cycle": cyc2,
            "related_transaction_ids": ["16"],
            "items": [{"description": "Partial refund", "category": "Refunds", "subcategory": "Partial Refund", "pre_tax_price": "20.00", "tax_mode": "not_applicable"}],
        },
        # 18: Duplicate charge test #1 (Dining MYR 25)
        {
            "account_id": "A006",
            "transaction_type": "purchase",
            "title": "Cafe Coffee",
            "merchant": "ZUS Coffee",
            "local_date": "2027-02-10",
            "local_time": "10:00:00",
            "country": "Malaysia",
            "income_cycle": cyc2,
            "items": [{"description": "Latte", "category": "Dining", "subcategory": "Cafés", "pre_tax_price": "25.00", "tax_amount": "0.00", "tax_mode": "exempt"}],
        },
        # 19: Potential duplicate charge #2 (same acct, same MYR 25, same merchant, 1 hour later!)
        {
            "account_id": "A006",
            "transaction_type": "purchase",
            "title": "Cafe Coffee",
            "merchant": "ZUS Coffee",
            "local_date": "2027-02-10",
            "local_time": "11:00:00",
            "country": "Malaysia",
            "income_cycle": cyc2,
            "items": [{"description": "Latte", "category": "Dining", "subcategory": "Cafés", "pre_tax_price": "25.00", "tax_amount": "0.00", "tax_mode": "exempt"}],
        },
        # 20: Unexpected bank fee MYR 12 on Maybank
        {
            "account_id": "A006",
            "transaction_type": "financial_charge",
            "title": "Bank Maintenance Fee",
            "merchant": "Maybank",
            "local_date": "2027-02-12",
            "local_time": "09:00:00",
            "country": "Malaysia",
            "income_cycle": cyc2,
            "items": [{"description": "Card fee", "category": "Financial Charges", "subcategory": "Bank Fees", "pre_tax_price": "12.00", "tax_mode": "not_applicable"}],
        },
        # 21: Pakistan Cash spend PKR 5000 (verified Pakistan location, PKR isolated!)
        {
            "account_id": "A011",
            "transaction_type": "purchase",
            "title": "Lahore Hotel",
            "merchant": "Pearl Continental",
            "local_date": "2027-02-18",
            "local_time": "14:00:00",
            "country": "Pakistan",
            "income_cycle": cyc2,
            "opening_balance": "20000.00",
            "items": [{"description": "Hotel Night", "category": "Travel", "subcategory": "Hotels", "pre_tax_price": "5000.00", "tax_amount": "0.00", "tax_mode": "exempt"}],
        },
        # 22: Cycle 3 Regular Allowance MYR 2000 (active cycle, half-elapsed as of 2027-03-10)
        {
            "account_id": "A006",
            "transaction_type": "income_regular_allowance",
            "title": "Feb Regular Allowance",
            "local_date": "2027-02-25",
            "local_time": "09:00:00",
            "country": "Malaysia",
            "income_cycle": cyc3,
            "start_new_income_cycle": True,
            "previous_income_cycle": cyc2,
            "items": [{"description": "Regular Allowance", "category": "Income", "subcategory": "Regular Allowance", "pre_tax_price": "2000.00", "tax_mode": "not_applicable"}],
        },
        # 23: Cycle 3 Unusually large Dining purchase MYR 450 (vs prior 50, 48, 25, 25!)
        {
            "account_id": "A006",
            "transaction_type": "purchase",
            "title": "Banquet Dinner",
            "merchant": "Grand Banquet Hall",
            "local_date": "2027-03-02",
            "local_time": "20:30:00",
            "country": "Malaysia",
            "income_cycle": cyc3,
            "items": [{"description": "Group banquet", "category": "Dining", "subcategory": "Restaurants", "pre_tax_price": "450.00", "tax_amount": "0.00", "tax_mode": "exempt"}],
        },
        # 24: Cycle 3 Netflix SAR 72 (3rd monthly charge -> high/medium cadence confidence!)
        {
            "account_id": "A002",
            "transaction_type": "subscription_shared",
            "title": "Netflix Family Plan",
            "merchant": "Netflix Family",
            "local_date": "2027-03-01",
            "local_time": "08:00:00",
            "country": "Malaysia",
            "income_cycle": cyc3,
            "items": [{"description": "Netflix Family Monthly", "category": "Subscriptions", "subcategory": "Entertainment", "pre_tax_price": "72.00", "tax_amount": "0.00", "tax_mode": "exempt"}],
            "obligations": [{"obligation_type": "subscription_shared", "counterparty": "Zaid", "original_amount": "36.00", "due_date": "2027-03-15"}],
        },
    ]

    for p in tx_payloads:
        _commit_payload(paths, reg, cat, p)

    # Prospective owner config: savings goals + known commitment + quote
    save_intelligence_config(
        paths,
        {
            "savings_goals": [
                {
                    "goal_id": "laptop",
                    "name": "Laptop Upgrade",
                    "currency": "MYR",
                    "target_amount": "3000.00",
                    "original_target_amount": "3000.00",
                    "allocated_amount": "600.00",
                    "planned_cycle_contribution": "300.00",
                    "current_quote_amount": "3300.00",
                    "target_date": "2027-12-25",
                    "priority": 1,
                },
                {
                    "goal_id": "emergency",
                    "name": "Emergency Fund",
                    "currency": "MYR",
                    "target_amount": "1000.00",
                    "original_target_amount": "1000.00",
                    "allocated_amount": "900.00",
                    "planned_cycle_contribution": "100.00",
                    "priority": 2,
                },
            ],
            "future_commitments": [
                {
                    "name": "Semester Exam Fee",
                    "currency": "MYR",
                    "amount": "150.00",
                    "expected_date": "2027-03-18",
                    "category": "Education",
                }
            ],
        },
    )
    return paths, reg, cat


def test_canonical_excel_roundtrip_product_units_and_obligation_due_date(tmp_path: Path) -> None:
    """Verify standardized item unit metadata & optional obligation due date round-trip cleanly in Excel & JSON."""
    paths, reg, cat = _init_isolated_workspace(tmp_path)
    _commit_payload(
        paths,
        reg,
        cat,
        {
            "account_id": "A006",
            "transaction_type": "shared_payment_i_paid",
            "title": "Shared Rice Purchase",
            "local_date": "2026-12-26",
            "local_time": "14:30:00",
            "country": "Malaysia",
            "income_cycle": "Cycle 1",
            "opening_balance": "500.00",
            "items": [
                {
                    "description": "Faiza Basmati Rice 500 g",
                    "product_key": "faiza_basmati_rice",
                    "brand": "Faiza",
                    "unit_quantity": "500",
                    "unit_of_measure": "g",
                    "barcode": "9556001234567",
                    "comparison_tier": "exact",
                    "category": "Basic Needs",
                    "subcategory": "Rice",
                    "pre_tax_price": "12.00",
                    "tax_amount": "0.00",
                    "tax_mode": "exempt",
                }
            ],
            "obligations": [
                {"obligation_type": "receivable_shared", "counterparty": "Hadi", "original_amount": "6.00", "due_date": "2027-01-15"}
            ],
        },
    )

    # Read strictly from canonical Excel (not JSON!)
    ds = load_intelligence_dataset(paths, reg, as_of_date=date(2027, 1, 20), use_cache=False)
    assert len(ds.canonical_entries) == 1
    tx = ds.canonical_entries[0].tx
    it = tx.items[0]
    assert it.product_key == "faiza_basmati_rice"
    assert it.brand == "Faiza"
    assert it.unit_quantity == Decimal("500")
    assert it.unit_of_measure == "g"
    assert it.barcode == "9556001234567"
    assert tx.obligations[0].due_date == "2027-01-15"

    # Verify owner-approved due-date amendment updates Excel & JSON without mutating balance
    res = update_obligation_due_date(paths, reg, "01", "OB-01-01", "2027-02-01", approved=True)
    assert res["previous_due_date"] == "2027-01-15"
    assert res["due_date"] == "2027-02-01"
    ds2 = load_intelligence_dataset(paths, reg, as_of_date=date(2027, 1, 20), use_cache=False)
    assert ds2.canonical_entries[0].tx.obligations[0].due_date == "2027-02-01"
    assert ds2.canonical_entries[0].tx.balance_after == Decimal("488.00")

    # Reject unapproved due-date change
    with pytest.raises(PermissionError):
        update_obligation_due_date(paths, reg, "01", "OB-01-01", "2027-03-01", approved=False)


def test_unit_normalization_safety() -> None:
    """Verify exact Decimal conversions and strict refusal to invent sizes or convert incompatible units."""
    assert normalize_measurement(Decimal("500"), "g") == ("mass", "kg", Decimal("0.500000"))
    assert normalize_measurement(Decimal("1500"), "ml") == ("volume", "L", Decimal("1.500000"))
    assert normalize_measurement(Decimal("12"), "eggs") == ("count", "pcs", Decimal("12.000000"))
    assert normalize_measurement(Decimal("-5"), "kg") is None
    assert normalize_measurement(Decimal("1"), "unknown_unit") is None
    assert parse_verified_size_text("Mineral Water 6x500 ml") == (Decimal("3000"), "ml")
    assert parse_verified_size_text("Unlabeled local fruit") is None


def test_all_ten_financial_intelligence_features_and_charts_parity(tmp_path: Path) -> None:
    """End-to-end exact-Decimal verification of Features 1–10 + JSON/HTML/Excel charts parity."""
    paths, reg, cat = _seed_rich_multi_currency_fixture(tmp_path)

    # Record canonical workbook SHA-256 hashes BEFORE running intelligence (must stay 100% read-only!)
    wb_hashes_before = {
        p: sha256_file(p)
        for p in paths.root.rglob("*.xlsx")
    }

    as_of = date(2027, 3, 10)
    ds = load_intelligence_dataset(paths, reg, as_of_date=as_of, use_cache=False)
    full = generate_full_intelligence_report(ds, horizon_cycles=4, delayed_income_days=14)
    assert full["ok"] is True
    assert full["offline_ai_free"] is True
    feats = full["features"]

    # --- Feature 1: Spending Analysis exact checks ---
    sp_myr = feats["1_spending_analysis"]["currencies"]["MYR"]
    # MYR spending txs:
    # Tx02 Groceries: gross 18, net 18
    # Tx03 Shared Dinner: gross 100, friend 50 -> net 50
    # Tx11 AlBaik in Saudi Arabia: gross 48, net 48
    # Tx13 Groceries: gross 20, net 20
    # Tx16 Clothing 60 - Tx17 Refund 20: gross 60, net 40
    # Tx18 Coffee 25 + Tx19 Coffee 25: gross 50, net 50
    # Tx20 Bank Fee: gross 12, net 12
    # Tx23 Banquet: gross 450, net 450
    # Excluded: Tx01/12/22 income (6000), Tx04 transfer (200), Tx05 loan (300), Tx06 advance (150), Tx07 deposit (400), Tx08 reimb (30)
    assert sp_myr["totals"]["gross_outflow"] == "758.00"
    assert sp_myr["totals"]["personal_net_spend"] == "688.00"
    assert sp_myr["totals"]["friend_shares_fronted"] == "50.00"
    assert sp_myr["totals"]["refunds_applied"] == "20.00"
    assert sp_myr["totals"]["verified_income_total"] == "6000.00"
    assert sp_myr["totals"]["essential_net_spend"] == "38.00"  # 18 + 20 Basic Needs
    assert sp_myr["totals"]["financial_charges_net_spend"] == "12.00"
    assert sp_myr["totals"]["discretionary_net_spend"] == "638.00"  # 50+48+40+50+450
    assert Decimal(sp_myr["totals"]["essential_net_spend"]) + Decimal(sp_myr["totals"]["discretionary_net_spend"]) + Decimal(sp_myr["totals"]["financial_charges_net_spend"]) == Decimal("688.00")
    assert sp_myr["non_expenditure_movements"]["internal_transfers"]["amount"] == "200.00"
    assert sp_myr["non_expenditure_movements"]["loan_principal"]["amount"] == "300.00"
    assert sp_myr["non_expenditure_movements"]["refundable_deposits"]["amount"] == "400.00"
    assert sp_myr["non_expenditure_movements"]["reimbursements_and_advances"]["amount"] == "180.00"  # 150 + 30

    # --- Feature 2: Spending Forecasts exact checks ---
    sf_myr = feats["2_spending_forecasts"]["currencies"]["MYR"]
    assert sf_myr["status"] == "ok"
    assert sf_myr["actual_to_date"] == "450.00"  # Cycle 3 actual to 2027-03-10
    assert sf_myr["predicted_remaining"]["known_commitments_included"] == "150.00"  # Exam fee on 2027-03-18
    assert Decimal(sf_myr["forecast_cycle_total"]["expected"]) == Decimal(sf_myr["actual_to_date"]) + Decimal(sf_myr["predicted_remaining"]["expected"])
    assert Decimal(sf_myr["forecast_cycle_total"]["lower_bound"]) <= Decimal(sf_myr["forecast_cycle_total"]["expected"]) <= Decimal(sf_myr["forecast_cycle_total"]["upper_bound"])
    # Verify cumulative daily series separates actual vs forecast cleanly
    actual_pts = [p for p in sf_myr["cumulative_daily_series"] if p["data_kind"] == "actual"]
    forecast_pts = [p for p in sf_myr["cumulative_daily_series"] if p["data_kind"] == "forecast"]
    assert actual_pts and forecast_pts
    assert all(p["forecast_expected_cumulative"] is None for p in actual_pts)
    assert all(p["actual_cumulative"] is None for p in forecast_pts)

    # --- Feature 3: Subscription Intelligence exact checks ---
    sub_sar = feats["3_subscription_intelligence"]["currencies"]["SAR"]
    assert sub_sar["totals"]["subscription_count"] == 2
    assert sub_sar["totals"]["gross_monthly_equivalent"] == "92.00"  # Netflix 72 + Spotify 20
    assert sub_sar["totals"]["personal_monthly_equivalent"] == "56.00"  # Netflix personal 36 + Spotify 20
    assert sub_sar["totals"]["personal_annual_equivalent"] == "672.00"  # 56 * 12
    assert sub_sar["totals"]["outstanding_shared_reimbursements"] == "102.00"  # 30 + 36 + 36 unpaid by Zaid
    assert len(sub_sar["price_changes"]) == 1
    assert sub_sar["price_changes"][0]["service"] == "Netflix Family"
    assert sub_sar["price_changes"][0]["change_pct"] == "20.00"
    assert len(sub_sar["possible_overlaps"]) >= 1  # Both in Subscriptions/Entertainment
    # Spotify last charged 2027-02-03, expected 2027-03-03 + 6d grace = 2027-03-09 < as_of 2027-03-10 -> missing_expected_renewal!
    assert len(sub_sar["missing_expected_renewals"]) == 1
    assert sub_sar["missing_expected_renewals"][0]["service"] == "Spotify"

    # --- Feature 4: Personal Inflation & Shrinkflation exact checks ---
    inf_myr = feats["4_personal_inflation"]["markets"]["Malaysia (MYR)"]
    # Baseline basket (Cycle 1): Rice 1 kg @ 10.00 + Milk 1 L @ 8.00 = 18.00
    # Comparison (Cycle 2): Rice 1 kg @ 12.00 + Milk 1 L @ 10.00 (shrinkflated 800ml @ 8.00!) = 22.00
    # Inflation = (22 - 18) / 18 = 4/18 = +22.22%
    # Purchasing power = (18 / 22 - 1) * 100 = -18.18%
    assert inf_myr["fixed_basket"]["baseline_cost"] == "18.00"
    assert inf_myr["fixed_basket"]["current_cost"] == "22.00"
    assert inf_myr["fixed_basket"]["monetary_change"] == "4.00"
    assert inf_myr["fixed_basket"]["personal_inflation_pct"] == "22.22"
    assert inf_myr["fixed_basket"]["purchasing_power_change_pct"] == "-18.18"
    assert len(inf_myr["shrinkflation_alerts"]) == 1
    assert inf_myr["shrinkflation_alerts"][0]["product_key"] == "dutch_lady_milk"
    assert inf_myr["shrinkflation_alerts"][0]["size_change_pct"] == "-20.00"
    # Goal repricing: Laptop 3000 -> 3300, allocated 600, contrib 300/cycle -> remaining 2400 (8 cycles) -> 2700 (9 cycles, +1 cycle!)
    laptop_imp = next(g for g in feats["4_personal_inflation"]["goal_repricing_impacts"] if g["goal_id"] == "laptop")
    assert laptop_imp["price_difference"] == "300.00"
    assert laptop_imp["price_difference_pct"] == "10.00"
    assert laptop_imp["cycles_needed_original"] == 8
    assert laptop_imp["cycles_needed_revised"] == 9
    assert laptop_imp["additional_cycles_needed"] == 1

    # --- Feature 5: Budget Recommendations ---
    bud_myr = feats["5_budget_recommendations"]["currencies"]["MYR"]
    assert bud_myr["advisory_only"] is True
    assert bud_myr["verified_cycle_income"] == "2000.00"
    dining_bud = next(c for c in bud_myr["categories"] if c["category"] == "Dining")
    assert dining_bud["actual_spend"] == "450.00"
    assert dining_bud["status"] == "overspent"
    assert Decimal(dining_bud["overspent_amount"]) > Decimal("0")

    # --- Feature 6: Anomaly Detection ---
    an_rules = {a["rule"] for a in feats["6_anomaly_detection"]["alerts"]}
    assert "potential_duplicate_charge" in an_rules  # Tx18 & Tx19 ZUS Coffee 25.00 1h apart
    assert "unusually_large_purchase" in an_rules  # Tx23 Banquet 450.00
    assert "unexpected_bank_fee" in an_rules  # Tx20 Bank Fee 12.00
    assert "subscription_cost_change" in an_rules  # Netflix 60 -> 72
    assert "unusual_foreign_currency_on_account" in an_rules  # Tx11 SAR on Maybank MYR
    assert all(a["is_fraud_determination"] is False for a in feats["6_anomaly_detection"]["alerts"])

    # --- Feature 7: Travel Expenditure Analysis ---
    tr = feats["7_travel_expenditure_analysis"]
    # Tx11 was paid via Malaysian Maybank (MYR 48.00) while physically in Saudi Arabia!
    assert "Saudi Arabia" in tr["countries"]
    assert tr["countries"]["Saudi Arabia"]["currencies"]["MYR"]["personal_net_spend"] == "48.00"
    assert tr["countries"]["Saudi Arabia"]["currencies"]["MYR"]["breakdown"]["food"] == "48.00"
    assert "Pakistan" in tr["countries"]
    assert tr["countries"]["Pakistan"]["currencies"]["PKR"]["personal_net_spend"] == "5000.00"
    assert tr["countries"]["Pakistan"]["currencies"]["PKR"]["breakdown"]["accommodation"] == "5000.00"
    # Currencies strictly isolated in charts
    assert "MYR" in tr["charts"]["country_comparison_by_currency"]
    assert "PKR" in tr["charts"]["country_comparison_by_currency"]

    # --- Feature 8: Financial Forecasting & Cash Runway ---
    ff_myr = feats["8_financial_forecasting"]["currencies"]["MYR"]
    # Active MYR cash = Maybank (1000+6000-18-100-200-300+150-400+30-48-20-60+20-25-25-12-450 = 5542.00) + TnG (100+200 = 300.00) = 5842.00
    assert ff_myr["starting_position"]["total_active_cash_balance"] == "5842.00"
    assert ff_myr["starting_position"]["held_funds_for_others_excluded"] == "150.00"  # Bilal advance!
    assert ff_myr["starting_position"]["starting_spendable_balance"] == "5692.00"
    assert ff_myr["starting_position"]["allocated_savings_earmarked"] == "1500.00"  # 600 + 900
    assert ff_myr["starting_position"]["unallocated_spendable_liquidity"] == "4192.00"
    assert set(ff_myr["scenarios"].keys()) == {"expected", "lower_spending", "higher_spending"}
    assert Decimal(ff_myr["scenarios"]["lower_spending"]["final_projected_balance"]) >= Decimal(ff_myr["scenarios"]["higher_spending"]["final_projected_balance"])

    # --- Feature 9: Debt Intelligence ---
    db_myr = feats["9_debt_intelligence"]["currencies"]["MYR"]
    # Owed to owner: Ali 20.00 (50 - 30 settled, due 2027-01-10 -> OVERDUE!) + Omar loan 300.00 (due unknown -> NOT overdue!) + Landlord deposit 400.00 (due unknown) = 720.00
    assert db_myr["summary"]["owed_to_owner_open"] == "720.00"
    assert db_myr["summary"]["held_funds_for_others_open"] == "150.00"  # Bilal advance due 2027-03-15 -> approaching_due!
    assert db_myr["summary"]["overdue_receivables"] == "20.00"
    assert db_myr["summary"]["overdue_count"] == 1
    omar_ob = next(o for o in db_myr["obligations"] if o["counterparty"] == "Omar")
    assert omar_ob["due_date"] is None
    assert omar_ob["due_status"] == "due_date_unknown"  # NEVER overdue when unknown!
    bilal_ob = next(o for o in db_myr["obligations"] if o["counterparty"] == "Bilal")
    assert bilal_ob["due_status"] == "approaching_due"
    assert bilal_ob["days_until_due"] == 5

    # --- Feature 10: Savings Goals & Non-Double-Allocation Guard ---
    sg_myr = feats["10_savings_goals"]["currencies"]["MYR"]
    assert feats["10_savings_goals"]["allocation_valid"] is True
    assert sg_myr["allocation_integrity"]["available_spendable_balance"] == "5692.00"
    assert sg_myr["allocation_integrity"]["total_allocated_to_goals"] == "1500.00"
    # Attempting to allocate MYR 4500 to a third goal (total 6000 > 5692 spendable!) MUST FAIL!
    with pytest.raises(ValueError, match="Over-allocation"):
        upsert_savings_goal(
            paths,
            ds,
            {"goal_id": "car", "name": "Car", "currency": "MYR", "target_amount": "5000.00", "allocated_amount": "4500.00"},
            approved=True,
        )

    # --- Export Report Bundle (JSON + HTML/SVG + Native OpenPyXL Charts) & Verify Parity ---
    out_dir = paths.master_records_dir / "Reports"
    bundle = export_full_report_bundle(full, out_dir)
    html_text = Path(bundle["html_path"]).read_text(encoding="utf-8")
    assert "<svg " in html_text
    # Zero external network URLs (ignore the static W3C SVG XML namespace URI)
    cleaned_html = html_text.replace('xmlns="http://www.w3.org/2000/svg"', "")
    assert "http://" not in cleaned_html and "https://" not in cleaned_html
    assert "688.00" in html_text  # MYR personal net spend rendered

    # Verify derived Excel report workbook has native OpenPyXL charts AND exact numeric parity
    wb_rep = openpyxl.load_workbook(bundle["xlsx_path"], data_only=False)
    try:
        total_charts = sum(len(ws._charts) for ws in wb_rep.worksheets)
        assert total_charts >= 8, f"Expected native charts across intelligence sheets, got {total_charts}"
        ws_sp = wb_rep["1 Spending Analysis"]
        # Sum Personal Net Spend column for MYR table in Excel report and verify exact parity with JSON!
        myr_rows = []
        in_myr = False
        for row in ws_sp.iter_rows(values_only=True):
            if row[0] == "Spending by Category (MYR) — ACTUAL":
                in_myr = True
                continue
            if in_myr:
                if row[0] == "Category":
                    continue
                if row[0] is None or str(row[0]).startswith("Spending by Category"):
                    break
                myr_rows.append(Decimal(str(row[2])))
        assert sum(myr_rows, Decimal("0")).quantize(Decimal("0.01")) == Decimal("688.00")
    finally:
        wb_rep.close()

    # Verify ZERO canonical workbooks were mutated by intelligence or chart export!
    for p, h_before in wb_hashes_before.items():
        assert sha256_file(p) == h_before, f"Canonical workbook mutated by read-only intelligence: {p}"

    # Verify CLI invocation with network blocked (100% offline, AI-free!)
    old_http = os.environ.get("HTTP_PROXY")
    os.environ["HTTP_PROXY"] = "http://127.0.0.1:9"
    try:
        parser = tx_module.build_arg_parser()
        args = parser.parse_args(
            ["--root", str(paths.root), "--command", "intelligence", "--intel-feature", "all", "--as-of-date", "2027-03-10"]
        )
        cli_res = tx_module.run_cli_command(args)
        assert cli_res["ok"] is True
        assert cli_res["features"]["1_spending_analysis"]["currencies"]["MYR"]["totals"]["personal_net_spend"] == "688.00"
    finally:
        if old_http is None:
            os.environ.pop("HTTP_PROXY", None)
        else:
            os.environ["HTTP_PROXY"] = old_http


def test_edge_cases_historical_missing_data_fx_tax_forfeiture_and_backup_restore(tmp_path: Path) -> None:
    """Test boundary/missing data cases: pre-2026-12-21 historical exclusion, missing size,
    unknown due dates vs due_today, deposit forfeiture, friend-paid non-monetary expense,
    unlinked refund, and physical external backup restoration + byte-exact extraction.
    """
    paths, reg, cat = _init_isolated_workspace(tmp_path)

    # 1. Pre-cutoff historical transaction (2026-12-10 < 2026-12-21) — MUST NOT enter canonical spending!
    _commit_payload(
        paths,
        reg,
        cat,
        {
            "transaction_id": "H01",
            "account_id": "A006",
            "transaction_type": "purchase",
            "title": "Historical Grocery",
            "local_date": "2026-12-10",
            "local_time": "10:00:00",
            "country": "Malaysia",
            "income_cycle": "Historical Pre-Cutoff",
            "opening_balance": "1000.00",
            "items": [{"description": "Old Item", "category": "Basic Needs", "subcategory": "Groceries", "pre_tax_price": "99.00", "tax_amount": "0.00", "tax_mode": "exempt"}],
        },
    )
    # 2. Canonical friend-paid purchase (non-monetary, payable due today 2027-01-10)
    _commit_payload(
        paths,
        reg,
        cat,
        {
            "account_id": "A006",
            "transaction_type": "shared_payment_friend_paid",
            "title": "Friend Paid Taxi",
            "local_date": "2026-12-26",
            "local_time": "15:00:00",
            "country": "Malaysia",
            "income_cycle": "Cycle 1",
            "items": [{"description": "Grab ride", "category": "Transportation", "subcategory": "Taxi", "pre_tax_price": "35.00", "tax_amount": "0.00", "tax_mode": "exempt"}],
            "obligations": [{"obligation_type": "payable_shared", "counterparty": "Sami", "original_amount": "35.00", "due_date": "2027-01-10"}],
        },
    )
    # 3. Deposit paid MYR 100 then forfeited MYR 40 (realized loss = 40!)
    _commit_payload(
        paths,
        reg,
        cat,
        {
            "account_id": "A006",
            "transaction_type": "deposit_paid",
            "title": "Hotel Deposit",
            "local_date": "2027-01-02",
            "local_time": "14:00:00",
            "country": "Malaysia",
            "income_cycle": "Cycle 1",
            "items": [{"description": "Hotel Deposit", "category": "Refundable Deposits", "subcategory": "Deposit Paid", "pre_tax_price": "100.00", "tax_mode": "not_applicable"}],
            "obligations": [{"obligation_type": "deposit_recoverable", "counterparty": "Hotel X", "original_amount": "100.00"}],
        },
    )
    _commit_payload(
        paths,
        reg,
        cat,
        {
            "account_id": "A006",
            "transaction_type": "deposit_forfeited",
            "title": "Partial Deposit Forfeited",
            "local_date": "2027-01-04",
            "local_time": "12:00:00",
            "country": "Malaysia",
            "income_cycle": "Cycle 1",
            "items": [{"description": "Forfeited fee", "category": "Refundable Deposits", "subcategory": "Deposit Forfeited", "pre_tax_price": "40.00", "tax_mode": "not_applicable"}],
            "settlement_targets": [{"original_tx_id": "02", "obligation_id": "OB-02-01", "amount": "40.00", "is_forfeiture": True}],
        },
    )
    # 4. Purchase with real evidence image to verify external backup restore & byte-exact extraction
    raw_img = paths.account_raw_dir("Accounts/Maybank") / "receipt_test.png"
    raw_img.write_bytes(b"\x89PNG\r\n\x1a\n" + b"FAKEPNGDATA1234567890" * 5)
    orig_sha = sha256_file(raw_img)
    c_res = _commit_payload(
        paths,
        reg,
        cat,
        {
            "account_id": "A006",
            "transaction_type": "purchase",
            "title": "Unlabeled Fruit Stall",
            "local_date": "2027-01-09",
            "local_time": "16:00:00",
            "country": "Malaysia",
            "income_cycle": "Cycle 1",
            "items": [{"description": "Fresh Local Fruit", "category": "Basic Needs", "subcategory": "Fruit", "pre_tax_price": "15.00", "tax_amount": "0.00", "tax_mode": "exempt"}],
            "evidence_files": [{"path": paths.to_relative_posix(raw_img), "evidence_type": "Receipt"}],
        },
    )
    # 5. Repay Sami MYR 35 on 2027-01-10 — MUST NOT double-count the MYR 35 taxi expense!
    _commit_payload(
        paths,
        reg,
        cat,
        {
            "account_id": "A006",
            "transaction_type": "shared_payment_repayment_paid",
            "title": "Repay Sami",
            "local_date": "2027-01-10",
            "local_time": "12:00:00",
            "country": "Malaysia",
            "income_cycle": "Cycle 1",
            "items": [{"description": "Repayment to Sami", "category": "Shared Payments", "subcategory": "Settlement", "pre_tax_price": "35.00", "tax_mode": "not_applicable"}],
            "settlement_targets": [{"original_tx_id": "01", "obligation_id": "OB-01-01", "amount": "35.00"}],
        },
    )

    ds = load_intelligence_dataset(paths, reg, as_of_date=date(2027, 1, 10), use_cache=False)
    assert len(ds.historical_entries) == 1  # Pre-cutoff isolated!
    sp = analyze_spending(ds)
    assert sp["historical_excluded_count"] == 1
    # Canonical MYR net spend: Friend-paid taxi 35 (NOT doubled by repayment!) + Forfeited deposit 40 + Fruit 15 = 90.00!
    assert sp["currencies"]["MYR"]["totals"]["personal_net_spend"] == "90.00"

    # Missing unit size -> Personal Inflation MUST report insufficient_data (never fabricate!)
    inf = analyze_personal_inflation(ds)
    assert len(inf["missing_unit_size_items"]) >= 1
    if "Malaysia (MYR)" in inf["markets"]:
        assert inf["markets"]["Malaysia (MYR)"]["coverage"]["status"] == "insufficient_data"
        assert inf["markets"]["Malaysia (MYR)"]["fixed_basket"]["personal_inflation_pct"] is None

    # Debt check: Sami obligation is RESOLVED (never overdue!), Hotel X has 60.00 remaining & 40.00 forfeited
    db = analyze_debts(ds, as_of_date=date(2027, 1, 10))
    sami_ob = next(o for o in db["currencies"]["MYR"]["obligations"] if o["counterparty"] == "Sami")
    assert sami_ob["status"] == "RESOLVED"
    assert sami_ob["due_status"] == "closed"
    hotel_ob = next(o for o in db["currencies"]["MYR"]["obligations"] if o["counterparty"] == "Hotel X")
    assert hotel_ob["forfeited_amount"] == "40.00"
    assert hotel_ob["remaining_amount"] == "60.00"
    assert hotel_ob["due_status"] == "due_date_unknown"

    # Physical external backup copy & byte-exact restoration test
    ext_backup = tmp_path / "external_backup"
    fruit_tx = next(e.tx for e in ds.canonical_entries if e.tx.title.lower() == "unlabeled fruit stall")
    html_rel = fruit_tx.html_proof_relative_path
    assert html_rel is not None
    src_html = paths.resolve_relative(html_rel)
    bkp_html = ext_backup / html_rel
    bkp_html.parent.mkdir(parents=True, exist_ok=True)
    shutil.copy2(src_html, bkp_html)
    # Restore into a fresh recovery directory and prove byte-exact original receipt extraction!
    restored_html = tmp_path / "restored" / src_html.name
    restored_html.parent.mkdir(parents=True, exist_ok=True)
    shutil.copy2(bkp_html, restored_html)
    assert sha256_file(restored_html) == sha256_file(src_html)
    extracted = extract_embedded_files(restored_html)
    assert len(extracted) == 1
    assert hashlib.sha256(extracted[0]["bytes"]).hexdigest() == orig_sha


def test_inflation_attribution_tax_discount_fx_consumption_and_geographic(tmp_path: Path) -> None:
    """Verify tax, discount, FX-rate, consumption-volume attribution, equivalent tier, and cross-country prices."""
    from accounting_core.intelligence import TxEntry, build_dataset_from_records
    from accounting_core.models import AccountRecord, TransactionItem, TransactionRecord

    acc_myr = AccountRecord("A006", "Maybank", "Main", "Maybank", "MYR", "Bank", "Active", "2026-12-21", relative_folder="Accounts/Maybank")
    acc_sar = AccountRecord("A001", "D360", "Daily", "D360 Daily", "SAR", "Bank", "Active", "2026-12-21", relative_folder="Accounts/D360/Daily Purchases")

    # Baseline Cycle 1 (MYR): Coffee beans 1 kg, foreign USD 10.00 @ 4.00 = MYR 40.00, pre-tax 36 + tax 4 = 40
    tx1 = TransactionRecord(
        transaction_id="01", account_id="A006", account_display_name="Maybank", currency="MYR",
        transaction_type="purchase", title="Coffee C1", summary_description="Coffee C1",
        primary_category="Basic Needs", primary_subcategory="Groceries",
        local_date=date(2026, 12, 26), local_time=time(10, 0), country="Malaysia", income_cycle="Cycle 1",
        purchase_currency="USD", purchase_amount=Decimal("10.00"), exchange_rate=Decimal("4.00"),
        items=[TransactionItem(
            description="Arabica Coffee 1 kg", product_key="arabica_coffee", brand="RoastCo",
            unit_quantity=Decimal("1"), unit_of_measure="kg",
            category="Basic Needs", subcategory="Groceries",
            pre_tax_price=Decimal("36.00"), tax_amount=Decimal("4.00"), tax_mode="exclusive",
            discount_amount=Decimal("0.00"), final_price=Decimal("40.00"),
            original_currency="USD", original_amount=Decimal("10.00"),
        )],
        verified_total=Decimal("40.00"), balance_before=Decimal("1000.00"), balance_after=Decimal("960.00"),
    )
    # Comparison Cycle 2 (MYR): Bought 2 kg (consumption doubled!), USD price unchanged 10/kg (20 USD total),
    # but FX moved 4.00 -> 4.50 = MYR 90.00, pre-tax 80 + tax 10 (tax/kg rose 4 -> 5!)
    tx2 = TransactionRecord(
        transaction_id="02", account_id="A006", account_display_name="Maybank", currency="MYR",
        transaction_type="purchase", title="Coffee C2", summary_description="Coffee C2",
        primary_category="Basic Needs", primary_subcategory="Groceries",
        local_date=date(2027, 1, 28), local_time=time(10, 0), country="Malaysia", income_cycle="Cycle 2",
        purchase_currency="USD", purchase_amount=Decimal("20.00"), exchange_rate=Decimal("4.50"),
        items=[TransactionItem(
            description="Arabica Coffee 2 kg", product_key="arabica_coffee", brand="RoastCo",
            unit_quantity=Decimal("2"), unit_of_measure="kg",
            category="Basic Needs", subcategory="Groceries",
            pre_tax_price=Decimal("80.00"), tax_amount=Decimal("10.00"), tax_mode="exclusive",
            discount_amount=Decimal("0.00"), final_price=Decimal("90.00"),
            original_currency="USD", original_amount=Decimal("20.00"),
        )],
        verified_total=Decimal("90.00"), balance_before=Decimal("960.00"), balance_after=Decimal("870.00"),
    )
    # Geographic comparison in Saudi Arabia (SAR 38.00 / kg)
    tx3 = TransactionRecord(
        transaction_id="03", account_id="A001", account_display_name="D360 Daily", currency="SAR",
        transaction_type="purchase", title="Coffee KSA", summary_description="Coffee KSA",
        primary_category="Basic Needs", primary_subcategory="Groceries",
        local_date=date(2027, 2, 1), local_time=time(11, 0), country="Saudi Arabia", income_cycle="Cycle 2",
        items=[TransactionItem(
            description="Arabica Coffee 1 kg", product_key="arabica_coffee", brand="RoastCo",
            unit_quantity=Decimal("1"), unit_of_measure="kg",
            category="Basic Needs", subcategory="Groceries",
            pre_tax_price=Decimal("38.00"), tax_amount=Decimal("0.00"), tax_mode="exempt",
            final_price=Decimal("38.00"),
        )],
        verified_total=Decimal("38.00"), balance_before=Decimal("500.00"), balance_after=Decimal("462.00"),
    )

    ds = build_dataset_from_records(
        project_root=tmp_path,
        accounts=[acc_myr, acc_sar],
        entries=[
            TxEntry(tx1, acc_myr, 2026, "Accounts/Maybank/2026/2026.xlsx"),
            TxEntry(tx2, acc_myr, 2027, "Accounts/Maybank/2027/2027.xlsx"),
            TxEntry(tx3, acc_sar, 2027, "Accounts/D360/Daily Purchases/2027/2027.xlsx"),
        ],
        config={"fx_rates": {"SAR->MYR": {"rate": "1.20", "as_of": "2027-02-01"}}},
        as_of_date=date(2027, 2, 10),
    )
    inf = analyze_personal_inflation(ds)
    my_mkt = inf["markets"]["Malaysia (MYR)"]
    # Fixed basket (1 kg baseline): 40.00 -> 45.00 (+5.00, +12.50%)
    assert my_mkt["fixed_basket"]["baseline_cost"] == "40.00"
    assert my_mkt["fixed_basket"]["current_cost"] == "45.00"
    assert my_mkt["fixed_basket"]["personal_inflation_pct"] == "12.50"
    # Consumption effect: bought +1 kg at baseline 40.00/kg = +40.00!
    assert my_mkt["attribution_summary"]["consumption_quantity_effect"] == "40.00"
    # Tax effect: tax/kg went 4.00 -> 5.00 = +1.00!
    assert my_mkt["attribution_summary"]["tax_effect"] == "1.00"
    # FX effect: USD price stayed 10.00/kg (0% merchant local inflation!), FX rate 4.00 -> 4.50 = +5.00 FX effect!
    assert my_mkt["attribution_summary"]["fx_effect"] == "5.00"
    assert my_mkt["comparable_items"][0]["attribution"]["merchant_local_price_change_pct"] == "0.00"

    # Geographic comparison across Malaysia (MYR) & Saudi Arabia (SAR)
    assert len(inf["geographic_price_differences"]) == 1
    geo = inf["geographic_price_differences"][0]
    assert len(geo["native_currency_prices"]) == 2
    assert geo["optional_converted_comparison"] is not None


def test_travel_journal_timeline_and_financial_forecast_shortfall_and_seasonality(tmp_path: Path) -> None:
    """Verify Journal travel timeline trip attribution, multi-year seasonality, and runway shortfall stress tests."""
    from accounting_core.intelligence import TxEntry, build_dataset_from_records
    from accounting_core.models import AccountRecord, TransactionItem, TransactionRecord

    acc_myr = AccountRecord("A006", "Maybank", "Main", "Maybank", "MYR", "Bank", "Active", "2026-12-21", relative_folder="Accounts/Maybank")
    entries: List[TxEntry] = []
    bal = Decimal("500.00")
    tx_n = 1
    # Generate 15 monthly cycles across 2027-2028 so multi-year seasonal ratio activates cleanly
    cur_start = date(2027, 1, 1)
    for c_idx in range(15):
        yr = cur_start.year + (cur_start.month - 1 + c_idx) // 12
        mo = ((cur_start.month - 1 + c_idx) % 12) + 1
        d_inc = date(yr, mo, 1)
        d_sp = date(yr, mo, 10)
        cyc = f"Cycle {yr}-{mo:02d}"
        # Regular allowance MYR 800, spending MYR 1000 (deliberate MYR 200/cycle deficit to test shortfall!)
        inc_amt = Decimal("800.00")
        sp_amt = Decimal("1200.00") if mo == 3 else Decimal("1000.00")  # March seasonal spike across 2027 & 2028
        t_inc = TransactionRecord(
            transaction_id=f"{tx_n:02d}", account_id="A006", account_display_name="Maybank", currency="MYR",
            transaction_type="income_regular_allowance", title="Allowance", summary_description="Allowance",
            primary_category="Income", primary_subcategory="Regular Allowance",
            local_date=d_inc, local_time=time(9, 0), country="Malaysia", income_cycle=cyc,
            items=[TransactionItem("Allowance", "Income", "Regular Allowance", inc_amt, Decimal("0.00"), inc_amt, tax_mode="not_applicable")],
            verified_total=inc_amt, balance_before=bal, balance_after=bal + inc_amt,
        )
        bal += inc_amt
        tx_n += 1
        ctry = "Saudi Arabia" if (yr == 2027 and mo == 6) else "Malaysia"
        cat = "Travel" if ctry == "Saudi Arabia" else "Basic Needs"
        sub = "Flights" if ctry == "Saudi Arabia" else "Groceries"
        t_sp = TransactionRecord(
            transaction_id=f"{tx_n:02d}", account_id="A006", account_display_name="Maybank", currency="MYR",
            transaction_type="purchase", title="Monthly Spend", summary_description="Monthly Spend",
            primary_category=cat, primary_subcategory=sub,
            local_date=d_sp, local_time=time(14, 0), country=ctry, income_cycle=cyc,
            items=[TransactionItem("Item", cat, sub, sp_amt, Decimal("0.00"), sp_amt, tax_mode="exempt")],
            verified_total=sp_amt, balance_before=bal, balance_after=bal - sp_amt,
        )
        bal -= sp_amt
        tx_n += 1
        entries.append(TxEntry(t_inc, acc_myr, yr, f"Accounts/Maybank/{yr}/{yr}.xlsx"))
        entries.append(TxEntry(t_sp, acc_myr, yr, f"Accounts/Maybank/{yr}/{yr}.xlsx"))

    # Add one transaction with blank country to verify unknown-country isolation
    t_unk = TransactionRecord(
        transaction_id=f"{tx_n:02d}", account_id="A006", account_display_name="Maybank", currency="MYR",
        transaction_type="purchase", title="Unknown Location", summary_description="Unknown Location",
        primary_category="Dining", primary_subcategory="Cafés",
        local_date=date(2028, 3, 12), local_time=time(16, 0), country="", income_cycle="Cycle 2028-03",
        items=[TransactionItem("Snack", "Dining", "Cafés", Decimal("15.00"), Decimal("0.00"), Decimal("15.00"), tax_mode="exempt")],
        verified_total=Decimal("15.00"), balance_before=Decimal("400.00"), balance_after=Decimal("385.00"),
    )
    entries.append(TxEntry(t_unk, acc_myr, 2028, "Accounts/Maybank/2028/2028.xlsx"))

    timeline = {
        "LocationPeriods": [
            {"PeriodID": "P-KSA-1", "Country": "Saudi Arabia", "City": "Riyadh", "From": "2027-06-01", "Until": "2027-06-15"}
        ]
    }
    ds = build_dataset_from_records(
        project_root=tmp_path,
        accounts=[acc_myr],
        entries=entries,
        account_balances={"A006": Decimal("400.00")},
        travel_timeline=timeline,
        as_of_date=date(2028, 3, 15),
    )

    # 1. Travel Journal Timeline matching & unknown country flagging
    tr = analyze_travel_expenditure(ds)
    assert len(tr["trips"]) == 1
    assert tr["trips"][0]["trip_id"] == "P-KSA-1"
    assert tr["trips"][0]["boundary_source"] == "journal_travel_timeline"
    assert tr["trips"][0]["duration_days"] == 15
    assert tr["trips"][0]["currencies"]["MYR"]["breakdown"]["flights"] == "1000.00"
    assert len(tr["unknown_country_transactions"]) == 1

    # 2. Spending Forecast multi-year seasonality & backtest accuracy
    sf = forecast_spending(ds)
    sf_myr = sf["currencies"]["MYR"]
    assert sf_myr["seasonal_adjustment"]["applied"] is True
    assert Decimal(sf_myr["seasonal_adjustment"]["factor"]) > Decimal("1.0")
    assert sf_myr["historical_accuracy"]["cycles_evaluated"] >= 10
    assert sf_myr["historical_accuracy"]["mae"] is not None

    # 3. Financial Forecast shortfall detection & delayed income trough
    ff = forecast_financial_position(ds, spending_forecast_report=sf, horizon_cycles=4, delayed_income_days=14, unexpected_expenditure={"MYR": "250.00"})
    ff_myr = ff["currencies"]["MYR"]
    exp = ff_myr["scenarios"]["expected"]
    assert exp["shortfall_date"] is not None
    assert Decimal(exp["max_shortfall_amount"]) > Decimal("0")
    assert Decimal(ff_myr["stress_tests"]["delayed_income"]["cycle1_trough_balance"]) < Decimal("400.00")


def test_empty_workspace_invalid_inputs_multi_cycle_delay_and_stopwords(tmp_path: Path) -> None:
    """Verify zero-transaction blank workspace, invalid inputs, >1-cycle income delay, and overlap stopwords."""
    from accounting_core.intelligence import TxEntry, build_dataset_from_records
    from accounting_core.models import AccountRecord, TransactionItem, TransactionRecord

    # 1. Completely blank uninitialized workspace -> all 10 features + exports succeed with zero crashes
    paths, reg, _ = _init_isolated_workspace(tmp_path)
    ds_empty = load_intelligence_dataset(paths, reg, as_of_date=date(2026, 12, 21))
    rep_empty = generate_full_intelligence_report(ds_empty)
    assert rep_empty["ok"] is True
    assert rep_empty["canonical_transactions_analyzed"] == 0
    bundle_empty = export_full_report_bundle(rep_empty, paths.master_records_dir / "Reports_Empty")
    assert Path(bundle_empty["json_path"]).exists()
    assert Path(bundle_empty["html_path"]).exists()
    assert Path(bundle_empty["xlsx_path"]).exists()

    # Reject negative/invalid goal target or unapproved goal save
    with pytest.raises(PermissionError):
        upsert_savings_goal(paths, ds_empty, {"name": "Phone", "currency": "MYR", "target_amount": "1000.00"}, approved=False)
    with pytest.raises(ValueError):
        upsert_savings_goal(paths, ds_empty, {"name": "Bad", "currency": "MYR", "target_amount": "-10.00"}, approved=True)
    with pytest.raises(ValueError, match="Over-allocation"):
        upsert_savings_goal(paths, ds_empty, {"name": "NoCash", "currency": "MYR", "target_amount": "100.00", "allocated_amount": "50.00"}, approved=True)

    # 2. Overlap stopword check: 'The Gym' (Fitness) vs 'The Cloud' (Subscriptions/Cloud Storage) must NOT collide on 'the'
    acc = AccountRecord("A002", "D360", "Online Subscriptions", "D360 Subs", "SAR", "Bank", "Active", "2026-12-21", relative_folder="Accounts/D360/Online Subscriptions")
    entries = []
    for idx, (dt_s, merch, cat, sub, amt) in enumerate([
        (date(2027, 1, 1), "The Gym", "Fitness", "Gym", Decimal("150.00")),
        (date(2027, 2, 1), "The Gym", "Fitness", "Gym", Decimal("150.00")),
        (date(2027, 1, 5), "The Cloud", "Subscriptions", "Cloud Storage", Decimal("30.00")),
        (date(2027, 2, 5), "The Cloud", "Subscriptions", "Cloud Storage", Decimal("30.00")),
    ], start=1):
        t = TransactionRecord(
            transaction_id=f"{idx:02d}", account_id="A002", account_display_name="D360 Subs", currency="SAR",
            transaction_type="subscription_individual", title=merch, summary_description=merch,
            primary_category=cat, primary_subcategory=sub, merchant=merch,
            local_date=dt_s, local_time=time(9, 0), country="Saudi Arabia", income_cycle=f"Cycle {dt_s.month}",
            items=[TransactionItem(merch, cat, sub, amt, Decimal("0.00"), amt, tax_mode="exempt")],
            verified_total=amt, balance_before=Decimal("1000.00"), balance_after=Decimal("1000.00") - amt,
        )
        entries.append(TxEntry(t, acc, 2027, "Accounts/D360/Online Subscriptions/2027/2027.xlsx"))
    ds2 = build_dataset_from_records(project_root=tmp_path, accounts=[acc], entries=entries, account_balances={"A002": Decimal("400.00")}, as_of_date=date(2027, 2, 15))
    sub_rep = analyze_subscriptions(ds2)
    assert sub_rep["currencies"]["SAR"]["possible_overlaps"] == []

    # 3. 45-day income delay (> 30-day cycle) must drain full 45 days of spending, not cap at 30 days
    ff30 = forecast_financial_position(ds2, horizon_cycles=2, delayed_income_days=30, expected_income_override={"SAR": "500.00"})
    ff45 = forecast_financial_position(ds2, horizon_cycles=2, delayed_income_days=45, expected_income_override={"SAR": "500.00"})
    t30 = Decimal(ff30["currencies"]["SAR"]["stress_tests"]["delayed_income"]["cycle1_trough_balance"])
    t45 = Decimal(ff45["currencies"]["SAR"]["stress_tests"]["delayed_income"]["cycle1_trough_balance"])
    assert t45 < t30

    # 4. Nested/overlapping Journal trips: enclosing trip must match tx on 2027-02-05 AND stay days must merge (not double-count)
    nested_tl = {
        "LocationPeriods": [
            {"PeriodID": "P-OUTER", "Country": "Saudi Arabia", "From": "2027-01-01", "Until": "2027-02-28"},  # 59 days
            {"PeriodID": "P-INNER-1", "Country": "Saudi Arabia", "From": "2027-01-05", "Until": "2027-01-10"},
            {"PeriodID": "P-INNER-2", "Country": "Saudi Arabia", "From": "2027-01-15", "Until": "2027-01-20"},
        ]
    }
    ds3 = build_dataset_from_records(
        project_root=tmp_path,
        accounts=[acc],
        entries=entries,
        account_balances={"A002": Decimal("400.00")},
        travel_timeline=nested_tl,
        as_of_date=date(2027, 2, 28),
    )
    tr3 = analyze_travel_expenditure(ds3)
    assert tr3["countries"]["Saudi Arabia"]["verified_trip_days"] == 59  # merged, NOT 59+6+6=71!
    outer_trip = next(t for t in tr3["trips"] if t["trip_id"] == "P-OUTER")
    assert outer_trip["currencies"]["SAR"]["tx_count"] == 3  # Jan 1, Feb 1, Feb 5 (Jan 5 matched P-INNER-1)


def test_review_pass1_regressions_held_funds_shared_inflation_units_and_bounds(tmp_path: Path) -> None:
    """Regression coverage for every financial-accuracy & scale defect fixed after Review Pass #1."""
    from accounting_core.intelligence import TxEntry, build_dataset_from_records
    from accounting_core.models import AccountRecord, ObligationRecord, TransactionItem, TransactionRecord

    # 1. Held funds NOT double-subtracted in Financial Forecast or Budgets
    acc = AccountRecord("A006", "Maybank", "Main", "Maybank", "MYR", "Bank", "Active", "2026-12-21", relative_folder="Accounts/Maybank")
    t_hold = TransactionRecord(
        transaction_id="01", account_id="A006", account_display_name="Maybank", currency="MYR",
        transaction_type="shared_payment_advance_received", flow_direction="incoming",
        title="Held for Bilal", summary_description="Held for Bilal",
        primary_category="Shared Payments", primary_subcategory="Advance",
        local_date=date(2027, 1, 5), local_time=time(10, 0), country="Malaysia", income_cycle="Cycle 1",
        items=[TransactionItem("Bilal advance", "Shared Payments", "Advance", Decimal("150.00"), Decimal("0.00"), Decimal("150.00"), tax_mode="not_applicable")],
        verified_total=Decimal("150.00"), balance_before=Decimal("0.00"), balance_after=Decimal("150.00"),
        obligations=[ObligationRecord("OB-01-01", "advance_held", "Bilal", "MYR", Decimal("150.00"), due_date="20270112")],  # compact ISO!
    )
    assert t_hold.obligations[0].due_date == "2027-01-12"  # Normalized to YYYY-MM-DD!
    ds_hold = build_dataset_from_records(
        project_root=tmp_path, accounts=[acc],
        entries=[TxEntry(t_hold, acc, 2027, "Accounts/Maybank/2027/2027.xlsx")],
        account_balances={"A006": Decimal("150.00")},
        as_of_date=date(2027, 1, 10),
    )
    ff_h = forecast_financial_position(ds_hold, horizon_cycles=2)
    assert ff_h["currencies"]["MYR"]["starting_position"]["starting_spendable_balance"] == "0.00"
    assert ff_h["currencies"]["MYR"]["scenarios"]["expected"]["final_projected_balance"] == "0.00"
    assert ff_h["currencies"]["MYR"]["scenarios"]["expected"]["shortfall_date"] is None
    bud_h = recommend_budgets(ds_hold)
    assert bud_h["currencies"]["MYR"]["debt_repayments_due_in_cycle"] == "0.00"

    # 2. Advance-funded shared subscription with Shared Payments item + shared grocery shelf price + 5G guard + unlinked refund
    t_sub_adv = TransactionRecord(
        transaction_id="02", account_id="A006", account_display_name="Maybank", currency="MYR",
        transaction_type="subscription_shared", title="Cloud Family", summary_description="Cloud Family",
        primary_category="Subscriptions", primary_subcategory="Cloud Storage", merchant="CloudCo",
        local_date=date(2027, 1, 10), local_time=time(9, 0), country="Malaysia", income_cycle="Cycle 1",
        items=[
            TransactionItem("Owner share", "Subscriptions", "Cloud Storage", Decimal("30.00"), Decimal("0.00"), Decimal("30.00"), tax_mode="exempt"),
            TransactionItem("Friend advance share", "Shared Payments", "Advance", Decimal("30.00"), Decimal("0.00"), Decimal("30.00"), tax_mode="exempt"),
        ],
        verified_total=Decimal("60.00"), balance_before=Decimal("500.00"), balance_after=Decimal("440.00"),
    )
    t_sh_rice = TransactionRecord(
        transaction_id="03", account_id="A006", account_display_name="Maybank", currency="MYR",
        transaction_type="shared_payment_i_paid", title="Shared Rice", summary_description="Shared Rice",
        primary_category="Basic Needs", primary_subcategory="Groceries", merchant="Market",
        local_date=date(2027, 1, 12), local_time=time(11, 0), country="Malaysia", income_cycle="Cycle 1",
        items=[
            TransactionItem("Rice 2 kg", "Basic Needs", "Groceries", Decimal("20.00"), Decimal("0.00"), Decimal("20.00"), tax_mode="exempt", product_key="rice_std", unit_quantity=Decimal("2"), unit_of_measure="kg"),
            TransactionItem("Samsung S24 5G Case", "Electronics", "Accessories", Decimal("50.00"), Decimal("0.00"), Decimal("50.00"), tax_mode="exempt"),
        ],
        verified_total=Decimal("70.00"), balance_before=Decimal("440.00"), balance_after=Decimal("370.00"),
        obligations=[ObligationRecord("OB-03-01", "receivable_shared", "Ali", "MYR", Decimal("35.00"))],
    )
    t_solo_rice = TransactionRecord(
        transaction_id="04", account_id="A006", account_display_name="Maybank", currency="MYR",
        transaction_type="purchase", title="Solo Rice", summary_description="Solo Rice",
        primary_category="Basic Needs", primary_subcategory="Groceries", merchant="Market",
        local_date=date(2027, 2, 12), local_time=time(11, 0), country="Malaysia", income_cycle="Cycle 2",
        items=[TransactionItem("Rice 1 kg", "Basic Needs", "Groceries", Decimal("10.00"), Decimal("0.00"), Decimal("10.00"), tax_mode="exempt", product_key="rice_std", unit_quantity=Decimal("1"), unit_of_measure="kg")],
        verified_total=Decimal("10.00"), balance_before=Decimal("370.00"), balance_after=Decimal("360.00"),
    )
    t_unlinked_ref = TransactionRecord(
        transaction_id="05", account_id="A006", account_display_name="Maybank", currency="MYR",
        transaction_type="refund_partial", flow_direction="incoming",
        title="Unlinked Refund", summary_description="Unlinked Refund",
        primary_category="Refunds", primary_subcategory="Partial Refund",
        local_date=date(2027, 2, 15), local_time=time(12, 0), country="Malaysia", income_cycle="Cycle 2",
        items=[TransactionItem("Refund", "Refunds", "Partial Refund", Decimal("5.00"), Decimal("0.00"), Decimal("5.00"), tax_mode="not_applicable")],
        verified_total=Decimal("5.00"), balance_before=Decimal("360.00"), balance_after=Decimal("365.00"),
    )
    ds2 = build_dataset_from_records(
        project_root=tmp_path, accounts=[acc],
        entries=[TxEntry(t, acc, 2027, "Accounts/Maybank/2027/2027.xlsx") for t in (t_sub_adv, t_sh_rice, t_solo_rice, t_unlinked_ref)],
        account_balances={"A006": Decimal("365.00")},
        travel_timeline={
            "LocationPeriods": [
                {"PeriodID": "P-OLD", "Country": "Malaysia", "From": "2024-01-01", "Until": None, "Status": "Active"},
                {"PeriodID": "P-TR", "Country": "Singapore", "From": "2027-01-15", "Until": "2027-01-15", "Status": "Transit"},
            ]
        },
        as_of_date=date(2027, 2, 20),
        canonical_start_date=date(2026, 12, 21),
    )
    # 5G must NOT parse as 5 grams
    assert parse_verified_size_text("Samsung S24 5G Case") is None
    assert parse_verified_size_text("5G Router 500g") == (Decimal("500"), "g")

    # Shared rice shelf price was 10.00/kg, solo rice is 10.00/kg -> EXACTLY 0.00% inflation (NOT +100%!)
    inf2 = analyze_personal_inflation(ds2)
    assert inf2["markets"]["Malaysia (MYR)"]["fixed_basket"]["personal_inflation_pct"] == "0.00"

    # Advance-funded shared sub: MYR 30 personal spend goes 100% to Subscriptions, 0% to Shared Payments!
    sp2 = analyze_spending(ds2)
    myr_sp = sp2["currencies"]["MYR"]
    sub_cat = next(c for c in myr_sp["by_category"] if c["category"] == "Subscriptions")
    assert sub_cat["personal_net_spend"] == "30.00"
    sh_cat = next(c for c in myr_sp["by_category"] if c["category"] == "Shared Payments")
    assert sh_cat["personal_net_spend"] == "0.00"
    # Unlinked refund reconciles across cycles AND keeps every category share <= 100%
    cyc_sum = sum((Decimal(c["personal_net_spend"]) for c in myr_sp["by_income_cycle"]), Decimal("0"))
    assert cyc_sum == Decimal(myr_sp["totals"]["personal_net_spend"])
    assert all(Decimal(c["share_pct"]) <= Decimal("100.00") for c in myr_sp["by_category"] if c["share_pct"] is not None)

    # Pre-canonical 2024 stay clipped to 2026-12-21..2027-02-20 (62 days, NOT 1147 days!) and Transit excluded
    tr2 = analyze_travel_expenditure(ds2)
    assert tr2["countries"]["Malaysia"]["verified_trip_days"] == 62
    assert all(t["trip_id"] != "P-TR" for t in tr2["trips"])

    # 3. fl oz round-trip + zero-tx numeric opening balance read in load_intelligence_dataset
    paths, reg, cat = _init_isolated_workspace(tmp_path / "ws_floz")
    # Put a numeric opening balance on A001 (D360 Daily) with ZERO transactions!
    acc_d360 = reg.get_account("A001")
    wb_d360_path = paths.account_workbook(acc_d360.relative_folder, 2026)
    wb_d = openpyxl.load_workbook(wb_d360_path)
    wb_d.active["H4"].value = 750.00
    wb_d.save(wb_d360_path)
    wb_d.close()
    _commit_payload(
        paths, reg, cat,
        {
            "account_id": "A006", "transaction_type": "purchase", "title": "Juice",
            "local_date": "2026-12-26", "local_time": "10:00:00", "country": "Malaysia",
            "income_cycle": "Cycle 1", "opening_balance": "100.00",
            "items": [{
                "description": "Orange Juice", "category": "Dining", "subcategory": "Cafés",
                "pre_tax_price": "12.00", "tax_amount": "0.00", "tax_mode": "exempt",
                "product_key": "oj", "unit_quantity": "12", "unit_of_measure": "fl oz",
            }],
        },
    )
    ds_fl = load_intelligence_dataset(paths, reg, as_of_date=date(2026, 12, 27))
    assert ds_fl.account_balances["A001"] == Decimal("750.00")
    assert ds_fl.canonical_entries[0].tx.items[0].unit_of_measure == "fl oz"

    # 4. Negative goal quote / contribution rejected & target-date cycle consistency
    with pytest.raises(ValueError, match="planned_cycle_contribution"):
        upsert_savings_goal(paths, ds_fl, {"name": "NegC", "currency": "SAR", "target_amount": "500.00", "planned_cycle_contribution": "-10.00"}, approved=True)
    with pytest.raises(ValueError, match="current_quote_amount"):
        upsert_savings_goal(paths, ds_fl, {"name": "NegQ", "currency": "SAR", "target_amount": "500.00", "current_quote_amount": "0.00"}, approved=True)
    ds_goal = build_dataset_from_records(
        project_root=tmp_path, accounts=[acc], entries=[], account_balances={"A006": Decimal("500.00")},
        config={"savings_goals": [{"goal_id": "g1", "name": "G1", "currency": "MYR", "target_amount": "100.00", "allocated_amount": "0.00", "target_date": "2027-02-15", "planned_cycle_contribution": "100.00"}]},
        as_of_date=date(2027, 1, 1),  # 45 days left, 30-day cycle -> 1 full cycle, req=100.00 -> on_track=True!
    )
    sg_res = analyze_savings_goals(ds_goal)
    g1 = sg_res["currencies"]["MYR"]["goals"][0]
    assert g1["cycles_until_target_date"] == 1
    assert g1["required_contribution_per_cycle"] == "100.00"
    assert g1["on_track_for_target_date"] is True


def test_fi_09_phase5_fast_xlsx_parity_and_anomaly_cap(tmp_path: Path, monkeypatch):
    """Phase 5 regressions: fast_xlsx exact OpenPyXL parity + monkeypatch fallback + bounded anomaly export."""
    from accounting_core.excel_engine import compute_workbook_financial_digest, parse_canonical_workbook
    from accounting_core.fast_xlsx import FastWorkbook, accelerate_workbook_styles, load_fast_canonical_workbook
    from accounting_core.formula_eval import WorkbookFormulaEvaluator
    from accounting_core.intelligence import TxEntry, build_dataset_from_records
    from accounting_core.models import TransactionItem, TransactionRecord

    paths, reg, cat = _init_isolated_workspace(tmp_path / "ws_fast_xlsx")
    _commit_payload(
        paths, reg, cat,
        {
            "account_id": "A006", "transaction_type": "purchase", "title": "Parity Grocery",
            "local_date": "2026-12-26", "local_time": "14:15:00", "country": "Malaysia",
            "income_cycle": "Cycle 1", "opening_balance": "500.00",
            "items": [{
                "description": "Basmati Rice 2kg", "category": "Basic Needs", "subcategory": "Rice",
                "pre_tax_price": "22.50", "tax_amount": "0.00", "tax_mode": "exempt",
                "product_key": "basmati_rice", "unit_quantity": "2", "unit_of_measure": "kg",
            }],
        },
    )
    acc = reg.get_account("A006")
    wb_path = paths.account_workbook(acc.relative_folder, 2026)

    # 1. Exact parity between FastWorkbook and openpyxl.load_workbook
    fast_wb = load_fast_canonical_workbook(wb_path, data_only=False)
    std_wb = openpyxl.load_workbook(wb_path, data_only=False)
    try:
        assert isinstance(fast_wb, FastWorkbook)
        assert fast_wb.sheetnames == std_wb.sheetnames
        fast_eval_obj = WorkbookFormulaEvaluator(fast_wb)
        std_eval_obj = WorkbookFormulaEvaluator(std_wb)
        fast_ev = fast_eval_obj.evaluate_all()
        std_ev = std_eval_obj.evaluate_all()
        assert fast_ev.ok and std_ev.ok
        assert fast_ev.evaluated_values == std_ev.evaluated_values
        fast_txs, _ = parse_canonical_workbook(wb_path, acc, paths.root, _preloaded=(fast_wb, fast_eval_obj, fast_ev))
        std_txs, _ = parse_canonical_workbook(wb_path, acc, paths.root, _preloaded=(std_wb, std_eval_obj, std_ev))
        assert len(fast_txs) == len(std_txs) == 1
        assert fast_txs[0] == std_txs[0]
    finally:
        fast_wb.close()
        std_wb.close()

    fast_digest = compute_workbook_financial_digest(wb_path)

    # 2. Monkeypatching openpyxl.load_workbook causes load_fast_canonical_workbook to delegate transparently
    seen: list[str] = []
    orig_load = openpyxl.load_workbook

    def _spy(filename, *args, **kwargs):
        seen.append(Path(filename).name)
        return orig_load(filename, *args, **kwargs)

    monkeypatch.setattr(openpyxl, "load_workbook", _spy)
    delegated_wb = load_fast_canonical_workbook(wb_path, data_only=False)
    try:
        assert not isinstance(delegated_wb, FastWorkbook)
        assert wb_path.name in seen
    finally:
        delegated_wb.close()
    std_digest = compute_workbook_financial_digest(wb_path)
    assert fast_digest == std_digest
    monkeypatch.undo()

    # 3. accelerate_workbook_styles preserves workbook integrity
    wb_styled = accelerate_workbook_styles(openpyxl.Workbook())
    wb_styled.active["A1"] = "OK"
    assert wb_styled.active["A1"].value == "OK"
    wb_styled.close()

    # 4. detect_anomalies max_alerts cap preserves exact summary totals while bounding returned list
    dup_entries = [
        TxEntry(
            TransactionRecord(
                transaction_id=f"{i:02d}",
                account_id=acc.account_id,
                account_display_name=acc.display_name,
                currency=acc.currency,
                transaction_type="purchase",
                flow_direction="outgoing",
                title="Same Cafe",
                summary_description="Same Cafe",
                primary_category="Dining",
                primary_subcategory="Cafés",
                local_date=date(2027, 1, 10 + (i // 3)),
                local_time=time(10 + (i % 3), 0),
                country="Malaysia",
                income_cycle="Cycle 1",
                items=[
                    TransactionItem(
                        description="Coffee",
                        category="Dining",
                        subcategory="Cafés",
                        pre_tax_price=Decimal("50.00"),
                        tax_amount=Decimal("0.00"),
                        final_price=Decimal("50.00"),
                    )
                ],
                verified_total=Decimal("50.00"),
                balance_before=Decimal("500.00"),
                balance_after=Decimal("450.00"),
            ),
            acc,
            2027,
            "Accounts/Maybank/2027/2027.xlsx",
        )
        for i in range(1, 10)
    ]
    ds_dup = build_dataset_from_records(
        project_root=tmp_path, accounts=[acc], entries=dup_entries,
        account_balances={"A006": Decimal("100.00")}, as_of_date=date(2027, 1, 20),
    )
    full_an = detect_anomalies(ds_dup, max_alerts=None)
    capped_an = detect_anomalies(ds_dup, max_alerts=2)
    assert full_an["summary"]["total_alerts"] >= 3
    assert capped_an["summary"]["total_alerts"] == full_an["summary"]["total_alerts"]
    assert capped_an["summary"]["by_rule"] == full_an["summary"]["by_rule"]
    assert capped_an["summary"]["by_severity"] == full_an["summary"]["by_severity"]
    assert capped_an["summary"]["alerts_returned"] == 2
    assert capped_an["summary"]["alerts_truncated"] is True
    assert len(capped_an["alerts"]) == 2

