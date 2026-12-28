"""Batch D end-to-end verification tests for the final 20 real-life scenarios:
071-080, 102, 105-108, 112, 113, 116-120.

Exercises real canonical Excel workbooks, persisted owner approvals, commits,
Master sync, JSON sidecars, HTML proofs, LibreOffice formula verification,
financial intelligence analytics, and Transaction.py CLI commands across:
- Recurring bills, contracts, and subscriptions (071-080)
- Cash forecasts, irregular/stopped income, quote comparability, combined stress,
  uncertain deposit return, and rescheduled trips (102, 105-108)
- Idempotent retries, sync conflicts, open workbook locks, and stale registry (112, 113, 116, 117)
- Moved-folder proof-link repair, ISO-4217 0-dp/3-dp precision, and offline proof recovery (118, 119, 120)
"""

from __future__ import annotations

import json
import os
import shutil
import subprocess
import sys
from datetime import date, time
from decimal import Decimal
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple

import openpyxl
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
from accounting_core.excel_engine import parse_canonical_workbook, verify_transaction_math
from accounting_core.html_proof import sha256_file
from accounting_core.intelligence.actual_forecast_primitives import (
    RecurConfig,
    expand_effective_dated_schedule,
)
from accounting_core.intelligence.budgeting import forecast_financial_position
from accounting_core.intelligence.dataset import (
    load_intelligence_dataset,
    save_intelligence_config,
)
from accounting_core.intelligence.inflation import compare_owner_quotes
from accounting_core.intelligence.spending import analyze_spending, forecast_spending
from accounting_core.intelligence.subscriptions import (
    analyze_subscriptions,
    match_renewal_payments_to_invoices,
)
from accounting_core.intelligence.travel_analysis import (
    analyze_travel_expenditure,
    reconcile_trip_date_change,
)
from accounting_core.models import (
    EvidenceItem,
    ObligationRecord,
    TransactionItem,
    TransactionRecord,
)
from accounting_core.money import quantize_money
from accounting_core.paths import ProjectPaths
from accounting_core.recovery import (
    audit_and_repair_proof_links,
    recover_from_proof_and_json,
    verify_all_canonical_records,
)
from accounting_core.registry import AccountRegistry, CanonicalIntegrityError
from accounting_core.sync_master import synchronize_master_workbook
from accounting_core.workflow_engine import build_accounting_preview, commit_transaction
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
    currency: Optional[str] = None,
    component_type: Optional[str] = None,
    note: Optional[str] = None,
) -> TransactionItem:
    p = quantize_money(price, currency=currency)
    z = quantize_money("0", currency=currency)
    return TransactionItem(
        description=desc,
        category=cat,
        subcategory=sub,
        pre_tax_price=p,
        tax_amount=z,
        tax_mode="exempt",
        final_price=p,
        component_type=component_type,
        note=note,
    )


def _approve_and_commit(
    paths: ProjectPaths,
    reg: AccountRegistry,
    cat: CategoryCatalog,
    tx: TransactionRecord,
    *,
    source_evidence_files: Optional[List[Tuple[EvidenceItem, Path]]] = None,
    counterparty_tx: Optional[TransactionRecord] = None,
    opening_balance: Optional[Decimal] = None,
    counterparty_opening_balance: Optional[Decimal] = None,
    start_new_income_cycle: bool = False,
    previous_income_cycle: Optional[str] = None,
    request_id: Optional[str] = None,
    expected_ledger_revision: Optional[int] = None,
    expected_registry_sha256: Optional[str] = None,
    sync_master: bool = True,
) -> Tuple[Dict[str, Any], str]:
    ev_files = list(source_evidence_files or [])
    preview = build_accounting_preview(
        paths,
        reg,
        cat,
        tx,
        source_evidence_files=ev_files,
        counterparty_tx=counterparty_tx,
        opening_balance_if_uninitialized=opening_balance,
        counterparty_opening_balance=counterparty_opening_balance,
        start_new_income_cycle=start_new_income_cycle,
        previous_income_cycle=previous_income_cycle,
    )
    assert preview["validation"]["ok"], f"Preview failed for Tx {tx.transaction_id}: {preview['validation']['errors']}"
    op_doc, ev_hashes = build_canonical_approval_document(
        paths,
        tx,
        source_evidence_files=ev_files,
        counterparty_tx=counterparty_tx,
        opening_balance_if_uninitialized=opening_balance,
        counterparty_opening_balance=counterparty_opening_balance,
        start_new_income_cycle=start_new_income_cycle,
        previous_income_cycle=previous_income_cycle,
    )
    state_snap = capture_canonical_state_snapshot(
        paths,
        reg,
        tx,
        counterparty_tx=counterparty_tx,
    )
    prop = create_commit_proposal(
        paths,
        {"transaction_id": tx.transaction_id, "account_id": tx.account_id},
        preview,
        canonical_operation=op_doc,
        evidence_hashes=ev_hashes,
        state_snapshot=state_snap,
    )
    code = prop["payload_sha256"][:8].upper()
    appr = record_owner_commit_approval(
        paths,
        prop["proposal_id"],
        owner_confirmation_text=f"APPROVE {code}",
        interactive_confirmed=True,
    )
    res = commit_transaction(
        paths,
        reg,
        cat,
        tx,
        source_evidence_files=ev_files,
        commit_approval_id=appr["approval_id"],
        counterparty_tx=counterparty_tx,
        opening_balance_if_uninitialized=opening_balance,
        counterparty_opening_balance=counterparty_opening_balance,
        start_new_income_cycle=start_new_income_cycle,
        previous_income_cycle=previous_income_cycle,
        request_id=request_id,
        expected_ledger_revision=expected_ledger_revision,
        expected_registry_sha256=expected_registry_sha256,
        sync_master=sync_master,
    )
    return res, appr["approval_id"]


def _run_cli(root: Path, *cli_args: str) -> Tuple[int, Dict[str, Any]]:
    cmd = [sys.executable, str(SCRIPTS_DIR / "Transaction.py"), "--root", str(root), *cli_args]
    proc = subprocess.run(cmd, capture_output=True, text=True, check=False)
    out_text = proc.stdout.strip() or proc.stderr.strip()
    try:
        parsed = json.loads(out_text)
    except json.JSONDecodeError:
        parsed = {"raw_stdout": proc.stdout, "raw_stderr": proc.stderr}
    return proc.returncode, parsed


# =============================================================================
# 1. Recurring Bills, Contracts, and Subscriptions (Scenarios 071–080)
# =============================================================================


def test_batch_d_recurring_contracts_and_subscriptions_071_to_080(tmp_path: Path) -> None:
    paths, reg, cat = _setup_sandbox(tmp_path, canonical_start="2027-01-01", years=(2027,))
    acc = reg.get_account("A006")
    assert acc is not None
    cyc1 = "2027-01-01 to 2027-01-31"
    cyc2 = "2027-02-01 to 2027-02-28"
    cyc3 = "2027-03-01 to 2027-03-31"

    bal = Decimal("10000.00")
    tx_n = 0

    def _post(
        *,
        dt: date,
        cyc: str,
        tx_type: str,
        title: str,
        merchant: str,
        amt: str,
        cat_name: str,
        sub_name: str,
        flow: str = "outgoing",
        start_new_cycle: bool = False,
        prev_cyc: Optional[str] = None,
        related_ids: Optional[List[str]] = None,
        component_type: Optional[str] = None,
        note: Optional[str] = None,
        metadata_prov: Optional[Dict[str, Any]] = None,
    ) -> str:
        nonlocal bal, tx_n
        tx_n += 1
        tid = f"{tx_n:02d}"
        v = Decimal(amt)
        b_before = bal
        b_after = b_before - v if flow == "outgoing" else b_before + v
        tx = TransactionRecord(
            transaction_id=tid,
            account_id=acc.account_id,
            account_display_name=acc.display_name,
            currency="MYR",
            transaction_type=tx_type,
            title=title,
            summary_description=title,
            primary_category=cat_name,
            primary_subcategory=sub_name,
            local_date=dt,
            local_time=time(10, tx_n % 59),
            country="Malaysia",
            income_cycle=cyc,
            items=[_mk_item(title, cat_name, sub_name, amt, component_type=component_type, note=note)],
            verified_total=v,
            balance_before=b_before,
            balance_after=b_after,
            merchant=merchant,
            flow_direction=flow,
            related_transaction_ids=list(related_ids or []),
            metadata_provenance=dict(metadata_prov or {}),
        )
        _approve_and_commit(
            paths,
            reg,
            cat,
            tx,
            opening_balance=b_before if tx_n == 1 else None,
            start_new_income_cycle=start_new_cycle,
            previous_income_cycle=prev_cyc,
            sync_master=(tx_n == 1),
        )
        bal = b_after
        return tid

    # Seed opening cycle & recurring transactions across Jan–Mar 2027
    _post(dt=date(2027, 1, 1), cyc=cyc1, tx_type="income_regular_allowance", title="Allowance Jan", merchant="Family", amt="3000.00", cat_name="Income", sub_name="Regular Allowance", flow="incoming")
    # 073: Cancelled-until-term-end streaming plan (charged Jan 10, Feb 10)
    t_073_1 = _post(dt=date(2027, 1, 10), cyc=cyc1, tx_type="subscription_individual", title="StreamMax Monthly", merchant="StreamMax", amt="39.90", cat_name="Subscriptions", sub_name="Entertainment")
    # 074: Paused & later resumed plan (charged Jan 12 at 35.00)
    t_074_1 = _post(dt=date(2027, 1, 12), cyc=cyc1, tx_type="subscription_individual", title="GymApp Monthly", merchant="GymApp", amt="35.00", cat_name="Subscriptions", sub_name="Software")
    # 076: Processor switch charge #1 (CLOUDHOSTING INC)
    t_076_1 = _post(dt=date(2027, 1, 15), cyc=cyc1, tx_type="subscription_individual", title="CloudHost VPS", merchant="CLOUDHOSTING INC", amt="50.00", cat_name="Subscriptions", sub_name="Software")
    # 078: Family plan charge #1 (owner pays 60.00, owner share 20.00)
    t_078_1 = _post(dt=date(2027, 1, 18), cyc=cyc1, tx_type="subscription_shared", title="Music Family Plan", merchant="MusicCloud", amt="60.00", cat_name="Subscriptions", sub_name="Entertainment")
    # 075: Bill on Jan 31 (old 31st rule)
    t_075_1 = _post(dt=date(2027, 1, 31), cyc=cyc1, tx_type="subscription_individual", title="Fiber Internet", merchant="TimeFiber", amt="99.00", cat_name="Subscriptions", sub_name="Software")

    # Cycle 2 (Feb 2027)
    _post(dt=date(2027, 2, 1), cyc=cyc2, tx_type="income_regular_allowance", title="Allowance Feb", merchant="Family", amt="3000.00", cat_name="Income", sub_name="Regular Allowance", flow="incoming", start_new_cycle=True, prev_cyc=cyc1)
    # 072: Mid-cycle upgrade base charge (Feb 1: 40.00), prorated upgrade debit (Feb 15: 30.00), prorated unused credit refund (Feb 15: 20.00)
    t_072_base = _post(dt=date(2027, 2, 1), cyc=cyc2, tx_type="subscription_individual", title="DesignSuite Basic", merchant="DesignSuite", amt="40.00", cat_name="Subscriptions", sub_name="Software")
    # 080: Rent Feb 1 (1200.00) and separate late fee on Mar 8 (50.00)
    t_080_feb = _post(dt=date(2027, 2, 1), cyc=cyc2, tx_type="purchase", title="Apartment Rent Feb", merchant="Landlord Co", amt="1200.00", cat_name="Housing", sub_name="Rent")
    t_073_2 = _post(dt=date(2027, 2, 10), cyc=cyc2, tx_type="subscription_individual", title="StreamMax Monthly", merchant="StreamMax", amt="39.90", cat_name="Subscriptions", sub_name="Entertainment")
    # 071: Free trial ending Feb 15 UTC converts early on Feb 14 local
    t_071_1 = _post(dt=date(2027, 2, 14), cyc=cyc2, tx_type="subscription_individual", title="NotePro Paid Conversion", merchant="NotePro", amt="45.00", cat_name="Subscriptions", sub_name="Software")
    # 072: Prorated upgrade debit + linked prorated credit refund
    t_072_debit = _post(dt=date(2027, 2, 15), cyc=cyc2, tx_type="subscription_individual", title="DesignSuite Prorated Upgrade Debit", merchant="DesignSuite", amt="30.00", cat_name="Subscriptions", sub_name="Software", component_type="prorated_debit", note="Prorated mid-cycle upgrade to Pro")
    t_072_credit = _post(dt=date(2027, 2, 15), cyc=cyc2, tx_type="refund_partial", title="DesignSuite Prorated Unused Credit", merchant="DesignSuite", amt="20.00", cat_name="Refunds", sub_name="Partial Refund", flow="incoming", related_ids=[t_072_base], component_type="prorated_credit", note="Prorated credit for unused Basic cycle")
    # 076: Processor switch charge #2 (PADDLE*CLOUDHOST)
    t_076_2 = _post(dt=date(2027, 2, 15), cyc=cyc2, tx_type="subscription_individual", title="CloudHost VPS", merchant="PADDLE*CLOUDHOST", amt="50.00", cat_name="Subscriptions", sub_name="Software")
    # 077: Failed renewal retry succeeds Feb 18 after Feb 15 invoice #2 was already generated
    t_077_retry = _post(dt=date(2027, 2, 18), cyc=cyc2, tx_type="subscription_individual", title="BackupVault Renewal Retry", merchant="BackupVault", amt="25.00", cat_name="Subscriptions", sub_name="Software")

    # Cycle 3 (Mar 2027)
    _post(dt=date(2027, 3, 1), cyc=cyc3, tx_type="income_regular_allowance", title="Allowance Mar", merchant="Family", amt="3000.00", cat_name="Income", sub_name="Regular Allowance", flow="incoming", start_new_cycle=True, prev_cyc=cyc2)
    t_080_fee = _post(dt=date(2027, 3, 8), cyc=cyc3, tx_type="financial_charge", title="Rent Late Fee Mar", merchant="Landlord Co", amt="50.00", cat_name="Financial Charges", sub_name="Late Fees", related_ids=[t_080_feb])

    # Configure rich contract metadata for Scenarios 071–080
    cfg = {
        "subscriptions": [
            {
                "subscription_id": "sub_071",
                "service_key": "notepro",
                "name": "NotePro",
                "service_provider": "NotePro",
                "currency": "MYR",
                "cadence": "monthly",
                "expected_amount": "45.00",
                "trial_end_date": "2027-02-15",
                "billing_timezone": "UTC",
                "transaction_ids": [t_071_1],
                "recurrence": {"frequency": "monthly", "start": "2027-02-14", "day_of_month": 14},
            },
            {
                "subscription_id": "sub_072",
                "contract_id": "CON-DESIGN-01",
                "service_key": "designsuite",
                "name": "DesignSuite",
                "service_provider": "DesignSuite",
                "currency": "MYR",
                "cadence": "monthly",
                "expected_amount": "60.00",
                "transaction_ids": [t_072_base, t_072_debit],
                "price_history": [
                    {"effective_date": "2027-02-01", "amount": "40.00", "note": "Basic"},
                    {"effective_date": "2027-02-15", "amount": "60.00", "note": "Upgraded to Pro"},
                ],
                "recurrence": {"frequency": "monthly", "start": "2027-02-01", "day_of_month": 1},
            },
            {
                "subscription_id": "sub_073",
                "service_key": "streammax",
                "name": "StreamMax",
                "service_provider": "StreamMax",
                "currency": "MYR",
                "cadence": "monthly",
                "expected_amount": "39.90",
                "cancelled_on": "2027-02-12",
                "service_end_date": "2027-02-28",
                "transaction_ids": [t_073_1, t_073_2],
                "recurrence": {"frequency": "monthly", "start": "2027-01-10", "day_of_month": 10},
            },
            {
                "subscription_id": "sub_074",
                "service_key": "gymapp",
                "name": "GymApp",
                "service_provider": "GymApp",
                "currency": "MYR",
                "cadence": "monthly",
                "expected_amount": "35.00",
                "pause_periods": [{"start": "2027-02-01", "end": "2027-02-28"}],
                "price_history": [
                    {"effective_date": "2027-01-12", "amount": "35.00"},
                    {"effective_date": "2027-03-01", "amount": "55.00", "note": "Post-pause repricing"},
                ],
                "transaction_ids": [t_074_1],
                "recurrence": {"frequency": "monthly", "start": "2027-01-12", "day_of_month": 12},
            },
            {
                "subscription_id": "sub_075",
                "service_key": "timefiber",
                "name": "TimeFiber",
                "service_provider": "TimeFiber",
                "currency": "MYR",
                "cadence": "monthly",
                "expected_amount": "99.00",
                "transaction_ids": [t_075_1],
                "schedule_rule_history": [
                    {
                        "effective_date": "2027-01-01",
                        "cadence": "monthly",
                        "recurrence": {"frequency": "monthly", "start": "2027-01-31", "day_of_month": 31},
                    },
                    {
                        "effective_date": "2027-02-01",
                        "cadence": "monthly",
                        "recurrence": {
                            "frequency": "monthly",
                            "start": "2027-01-31",
                            "day_of_month": 31,
                            "skip_weekend": True,
                            "weekend_solve_mode": "before",
                            "holidays": ["2027-05-31"],
                        },
                    },
                ],
            },
            {
                "subscription_id": "sub_076",
                "service_key": "cloudhost",
                "name": "CloudHost VPS",
                "service_provider": "CloudHost",
                "currency": "MYR",
                "cadence": "monthly",
                "expected_amount": "50.00",
                "merchant_aliases": ["CLOUDHOSTING INC", "PADDLE*CLOUDHOST"],
                "recurrence": {"frequency": "monthly", "start": "2027-01-15", "day_of_month": 15},
            },
            {
                "subscription_id": "sub_077",
                "service_key": "backupvault",
                "name": "BackupVault",
                "service_provider": "BackupVault",
                "currency": "MYR",
                "cadence": "monthly",
                "expected_amount": "25.00",
                "transaction_ids": [t_077_retry],
                "invoices": [
                    {"invoice_id": "INV-JAN", "billing_period_start": "2027-01-15", "billing_period_end": "2027-02-14", "due_date": "2027-01-15", "amount": "25.00"},
                    {"invoice_id": "INV-FEB", "billing_period_start": "2027-02-15", "billing_period_end": "2027-03-14", "due_date": "2027-02-15", "amount": "25.00"},
                ],
                "failed_payments": [
                    {"payment_id": "FAIL-01", "date": "2027-01-15", "amount": "25.00", "status": "failed", "invoice_id": "INV-JAN"},
                ],
                "recurrence": {"frequency": "monthly", "start": "2027-01-15", "day_of_month": 15},
            },
            {
                "subscription_id": "sub_078",
                "service_key": "musiccloud",
                "name": "Music Family Plan",
                "service_provider": "MusicCloud",
                "currency": "MYR",
                "cadence": "monthly",
                "expected_amount": "60.00",
                "transaction_ids": [t_078_1],
                "participants": ["Alice", "Bob"],
                "payer_history": [
                    {"effective_date": "2027-01-01", "payer": "owner", "billing_role": "owner_pays_all"},
                    {"effective_date": "2027-02-15", "payer": "Alice", "billing_role": "owner_reimburses_payer"},
                ],
                "participant_share_history": [
                    {"effective_date": "2027-01-01", "owner_share": "20.00", "participant_shares": {"Alice": "20.00", "Bob": "20.00"}},
                    {"effective_date": "2027-02-15", "owner_share": "15.00", "participant_shares": {"Alice": "25.00", "Bob": "20.00"}},
                ],
                "recurrence": {"frequency": "monthly", "start": "2027-01-18", "day_of_month": 18},
            },
            {
                "subscription_id": "sub_079",
                "service_key": "domainannual",
                "name": "DomainReg Annual",
                "service_provider": "DomainReg",
                "currency": "MYR",
                "cadence": "annual",
                "expected_amount": "120.00",
                "invoices": [
                    {"invoice_id": "INV-ANN-1", "billing_period_start": "2027-03-01", "billing_period_end": "2028-02-28", "due_date": "2027-03-01", "amount": "120.00"},
                    {"invoice_id": "INV-ANN-2", "billing_period_start": "2027-03-01", "billing_period_end": "2028-02-28", "due_date": "2027-03-01", "amount": "120.00"},
                ],
                "recurrence": {"frequency": "yearly", "start": "2027-03-01", "day_of_month": 1},
            },
            {
                "subscription_id": "sub_080",
                "service_key": "apt_rent",
                "name": "Apartment Rent",
                "service_provider": "Landlord Co",
                "category": "Housing",
                "subcategory": "Rent",
                "currency": "MYR",
                "cadence": "monthly",
                "expected_amount": "1200.00",
                "transaction_ids": [t_080_feb],
                "service_period": {"start": "2027-03-01", "end": "2027-03-31"},
                "due_date": "2027-03-01",
                "grace_period_days": 5,
                "price_history": [
                    {"effective_date": "2027-02-01", "amount": "1200.00"},
                    {"effective_date": "2027-04-01", "amount": "1350.00", "note": "Next cycle rent increase"},
                ],
                "late_fee_transaction_ids": [t_080_fee],
                "recurrence": {"frequency": "monthly", "start": "2027-02-01", "day_of_month": 1},
            },
        ]
    }
    save_intelligence_config(paths, cfg)

    # Evaluate as of 2027-02-20 (mid-pause for 074, cancelled-active for 073, post-payer-switch for 078)
    ds_feb = load_intelligence_dataset(paths, reg, as_of_date=date(2027, 2, 20))
    rep_feb = analyze_subscriptions(ds_feb, currency="MYR", as_of_date=date(2027, 2, 20))
    subs_feb = {s["service_key"]: s for s in rep_feb["currencies"]["MYR"]["subscriptions"]}

    # 071: Early UTC trial conversion flagged, only 1 posted charge recognized
    s71 = subs_feb["notepro"]
    assert s71["trial_conversion"]["early_trial_conversion_flag"] is True
    assert s71["trial_conversion"]["timing_difference_days"] == 1
    assert s71["charge_count"] == 1
    assert s71["total_billed_historical"] == "45.00"

    # 072: Mid-cycle upgrade prorated debit + linked credit under ONE contract, forward rate anchored to 60.00
    s72 = subs_feb["designsuite"]
    assert s72["contract_id"] == "CON-DESIGN-01"
    assert len(s72["proration_adjustments"]) == 2
    assert {a["direction"] for a in s72["proration_adjustments"]} == {"debit", "credit"}
    assert s72["net_proration_adjustment"] == "10.00"
    assert s72["expected_next_amount_gross"] == "60.00"

    # 073: Cancelled on Feb 12 but active until paid term end Feb 28 -> distinct service_end_date & zero next charge
    s73 = subs_feb["streammax"]
    assert s73["status"] == "cancelled_active_until_term_end"
    assert s73["cancelled_on"] == "2027-02-12"
    assert s73["service_end_date"] == "2027-02-28"
    assert s73["expected_next_renewal_date"] is None
    assert s73["project_in_forecast"] is False

    # 074: Paused Feb 1..28 -> suppressed from forecasts during pause
    s74_feb = subs_feb["gymapp"]
    assert s74_feb["status"] == "paused"
    assert s74_feb["is_paused"] is True
    assert s74_feb["expected_next_renewal_date"] is None
    assert s74_feb["project_in_forecast"] is False
    sf_feb = forecast_spending(ds_feb, subscription_report=rep_feb, currency="MYR")
    sched_skeys_feb = {
        o["service"]
        for o in sf_feb["currencies"]["MYR"]["next_full_cycle_forecast"]["upcoming_recurring_expenses"]
    }
    assert "GymApp" not in sched_skeys_feb
    assert "StreamMax" not in sched_skeys_feb

    # 075: Effective-dated schedule rule change from 31st -> last working day + holiday (May 31 holiday -> May 28)
    s75 = subs_feb["timefiber"]
    assert len(s75["schedule_rule_history"]) == 2
    assert s75["recurrence_rule"]["skip_weekend"] is True
    assert s75["recurrence_rule"]["holidays"] == ["2027-05-31"]
    eff_dates = expand_effective_dated_schedule(
        [
            {
                "effective_date": "2027-01-01",
                "recurrence": {"frequency": "monthly", "start": "2027-01-31", "day_of_month": 31},
            },
            {
                "effective_date": "2027-02-01",
                "recurrence": {
                    "frequency": "monthly",
                    "start": "2027-01-31",
                    "day_of_month": 31,
                    "skip_weekend": True,
                    "weekend_solve_mode": "before",
                    "holidays": ["2027-05-31"],
                },
            },
        ],
        start=date(2027, 1, 1),
        end=date(2027, 5, 31),
    )
    assert [r["date"] for r in eff_dates] == [
        date(2027, 1, 31),  # Old rule (Sunday 31st)
        date(2027, 2, 26),  # Feb 28 Sun -> Fri Feb 26
        date(2027, 3, 31),  # Wed
        date(2027, 4, 30),  # Fri
        date(2027, 5, 28),  # May 31 holiday Mon -> Fri May 28
    ]

    # 076: Processor switch stays ONE subscription identity with rename audit trail
    s76 = subs_feb["cloudhost"]
    assert s76["charge_count"] == 2
    assert s76["merchant_descriptors_observed"] == ["CLOUDHOSTING INC", "PADDLE*CLOUDHOST"]
    assert len(s76["processor_rename_history"]) == 1
    assert s76["processor_rename_history"][0]["to_merchant"] == "PADDLE*CLOUDHOST"

    # 077: Late retry matches actual billing period (INV-JAN) leaving INV-FEB open; failed attempt preserved
    s77 = subs_feb["backupvault"]
    inv_rec = s77["invoice_reconciliation"]
    assert len(inv_rec["failed_attempts"]) == 1
    inv_by_id = {i["invoice_id"]: i for i in inv_rec["invoices"]}
    assert inv_by_id["INV-JAN"]["status"] == "paid"
    assert inv_by_id["INV-JAN"]["matched_payment_ids"] == [t_077_retry]
    assert inv_by_id["INV-JAN"]["failed_payment_ids"] == ["FAIL-01"]
    assert inv_by_id["INV-FEB"]["status"] == "open"

    # 078: Family plan mid-month payer & share change preserves ONE identity without duplicates
    s78 = subs_feb["musiccloud"]
    assert sum(1 for s in rep_feb["currencies"]["MYR"]["subscriptions"] if "music" in s["service_key"]) == 1
    assert s78["active_payer"] == "Alice"
    assert s78["shared_billing_role"] == "owner_reimburses_payer"
    assert s78["personal_net_cost_per_cycle"] == "15.00"
    assert s78["active_participant_shares"] == {"Alice": "25.00", "Bob": "20.00"}

    # 079: Duplicate annual renewal invoices flagged and NOT projected as two separate recurring plans
    s79 = subs_feb["domainannual"]
    assert s79["duplicate_invoice_ambiguity"] is True
    assert s79["identity_review_required"] is True
    assert s79["invoice_reconciliation"]["deduplicated_renewal_period_count"] == 1
    assert sum(1 for s in rep_feb["currencies"]["MYR"]["subscriptions"] if s["service_key"] == "domainannual") == 1

    # Re-evaluate in March: 073 fully ended, 074 resumed at new price 55.00, 080 grace vs overdue + late fee
    ds_mar4 = load_intelligence_dataset(paths, reg, as_of_date=date(2027, 3, 4))
    rep_mar4 = analyze_subscriptions(ds_mar4, currency="MYR", as_of_date=date(2027, 3, 4))
    subs_mar4 = {s["service_key"]: s for s in rep_mar4["currencies"]["MYR"]["subscriptions"]}
    assert subs_mar4["streammax"]["status"] == "cancelled_confirmed"
    assert subs_mar4["gymapp"]["status"] in ("active", "upcoming_renewal")
    assert subs_mar4["gymapp"]["expected_next_amount_gross"] == "55.00"
    assert subs_mar4["gymapp"]["project_in_forecast"] is True

    # 080 on Mar 4 (past due Mar 1, within 5-day grace period ending Mar 6): past due, NOT overdue yet
    terms_mar4 = subs_mar4["apt_rent"]["contract_billing_terms"]
    assert terms_mar4["current_amount"] == "1200.00"
    assert terms_mar4["next_cycle_amount"] == "1350.00"
    assert terms_mar4["due_date"] == "2027-03-01"
    assert terms_mar4["grace_date"] == "2027-03-06"
    assert terms_mar4["is_past_due_date"] is True
    assert terms_mar4["is_overdue"] is False

    # 080 on Mar 8 (after grace date Mar 6 + separate late fee posted): overdue & late fee kept distinct
    ds_mar8 = load_intelligence_dataset(paths, reg, as_of_date=date(2027, 3, 8))
    rep_mar8 = analyze_subscriptions(ds_mar8, currency="MYR", as_of_date=date(2027, 3, 8))
    terms_mar8 = {s["service_key"]: s for s in rep_mar8["currencies"]["MYR"]["subscriptions"]}["apt_rent"]["contract_billing_terms"]
    assert terms_mar8["is_overdue"] is True
    assert terms_mar8["current_amount"] == "1200.00"
    assert len(terms_mar8["late_fees_observed"]) == 1
    assert terms_mar8["late_fees_observed"][0]["amount"] == "50.00"

    # Full canonical integrity check (after Master sync)
    synchronize_master_workbook(paths, reg, 2027)
    v_all = verify_all_canonical_records(paths, reg)
    assert v_all["ok"], v_all["workbook_errors"]


# =============================================================================
# 2. Cash Forecasts, Quotes & Rescheduled Trips (Scenarios 102, 105–108)
# =============================================================================


def test_batch_d_forecasts_quotes_and_rescheduled_trips_102_105_to_108(tmp_path: Path) -> None:
    paths, reg, cat = _setup_sandbox(tmp_path, canonical_start="2027-01-01", years=(2027,))
    acc = reg.get_account("A006")
    assert acc is not None

    cycles = [
        ("2027-01-01 to 2027-01-31", date(2027, 1, 1), Decimal("3000.00")),
        ("2027-02-01 to 2027-02-28", date(2027, 2, 1), Decimal("1800.00")),
        ("2027-03-01 to 2027-03-31", date(2027, 3, 1), Decimal("0.00")),
        ("2027-04-01 to 2027-04-30", date(2027, 4, 1), Decimal("0.00")),
    ]
    bal = Decimal("3500.00")
    tx_n = 0

    def _post_simple(
        dt: date,
        cyc: str,
        tx_type: str,
        title: str,
        amt: Decimal,
        cat_name: str,
        sub_name: str,
        *,
        flow: str = "outgoing",
        start_new: bool = False,
        prev_cyc: Optional[str] = None,
        obligations: Optional[List[ObligationRecord]] = None,
    ) -> str:
        nonlocal bal, tx_n
        tx_n += 1
        tid = f"{tx_n:02d}"
        b_before = bal
        b_after = b_before - amt if flow == "outgoing" else b_before + amt
        tx = TransactionRecord(
            transaction_id=tid,
            account_id=acc.account_id,
            account_display_name=acc.display_name,
            currency="MYR",
            transaction_type=tx_type,
            title=title,
            summary_description=title,
            primary_category=cat_name,
            primary_subcategory=sub_name,
            local_date=dt,
            local_time=time(9, tx_n % 59),
            country="Malaysia",
            income_cycle=cyc,
            items=[_mk_item(title, cat_name, sub_name, str(amt))],
            verified_total=amt,
            balance_before=b_before,
            balance_after=b_after,
            flow_direction=flow,
            obligations=list(obligations or []),
        )
        _approve_and_commit(
            paths,
            reg,
            cat,
            tx,
            opening_balance=b_before if tx_n == 1 else None,
            start_new_income_cycle=start_new,
            previous_income_cycle=prev_cyc,
            sync_master=False,
        )
        bal = b_after
        return tid

    # Build 4 cycles where allowance drops from 3000 -> 1800 -> 0 -> 0 (Scenario 102)
    # plus an undated refundable deposit paid (Scenario 107) and prepaid flight for a rescheduled trip (Scenario 108)
    for idx_c, (cname, cstart, allow_amt) in enumerate(cycles):
        prev_c = cycles[idx_c - 1][0] if idx_c > 0 else None
        if allow_amt > Decimal("0.00"):
            _post_simple(
                cstart,
                cname,
                "income_regular_allowance",
                f"Allowance {idx_c + 1}",
                allow_amt,
                "Income",
                "Regular Allowance",
                flow="incoming",
                start_new=(idx_c > 0),
                prev_cyc=prev_c,
            )
        _post_simple(
            date(cstart.year, cstart.month, 5),
            cname,
            "purchase",
            f"Rent {idx_c + 1}",
            Decimal("1000.00"),
            "Housing",
            "Rent",
        )
        _post_simple(
            date(cstart.year, cstart.month, 10),
            cname,
            "purchase",
            f"Groceries {idx_c + 1}",
            Decimal("400.00"),
            "Basic Needs",
            "Groceries",
        )

    # 107: Undated refundable deposit paid (1500.00 MYR)
    _post_simple(
        date(2027, 4, 12),
        cycles[-1][0],
        "deposit_paid",
        "Apartment Security Deposit",
        Decimal("1500.00"),
        "Refundable Deposits",
        "Deposit Paid",
        obligations=[
            ObligationRecord(
                obligation_id="OB-DEP-107",
                obligation_type="deposit_recoverable",
                counterparty="Landlord",
                currency="MYR",
                original_amount=Decimal("1500.00"),
                status="UNRESOLVED",
                due_date=None,
            )
        ],
    )
    # 108: Prepaid flight (1200.00 MYR) for a future Tokyo trip whose dates later change
    flight_tx_id = _post_simple(
        date(2027, 4, 14),
        cycles[-1][0],
        "purchase",
        "Prepaid Flight to Tokyo",
        Decimal("1200.00"),
        "Travel",
        "Flights",
    )

    cfg = {
        "income_cycles": [
            {"income_cycle": "2027-01-01 to 2027-01-31", "start_date": "2027-01-01", "end_date": "2027-01-31", "is_complete": True},
            {"income_cycle": "2027-02-01 to 2027-02-28", "start_date": "2027-02-01", "end_date": "2027-02-28", "is_complete": True},
            {"income_cycle": "2027-03-01 to 2027-03-31", "start_date": "2027-03-01", "end_date": "2027-03-31", "is_complete": True},
            {"income_cycle": "2027-04-01 to 2027-04-30", "start_date": "2027-04-01", "end_date": "2027-04-30", "is_complete": False},
        ],
        "recurring_schedules": [
            {
                "schedule_id": "rent_sched",
                "name": "Monthly Rent",
                "currency": "MYR",
                "amount": "1000.00",
                "category": "Housing",
                "essential": True,
                "recurrence": {"frequency": "monthly", "start": "2027-01-05", "day_of_month": 5},
            }
        ],
        "travel_trips": [
            {
                "trip_id": "TRIP-TYO",
                "name": "Tokyo Trip",
                "country": "Japan",
                "start_date": "2027-06-10",
                "end_date": "2027-06-16",
                "date_history": [
                    {"previous_start_date": "2027-05-01", "previous_end_date": "2027-05-07", "changed_on": "2027-04-15"}
                ],
            }
        ],
        "trip_attributions": [
            {"transaction_id": flight_tx_id, "trip_id": "TRIP-TYO"},
        ],
        "future_commitments": [
            {
                "commitment_id": "CM-FLIGHT",
                "trip_id": "TRIP-TYO",
                "name": "Tokyo Flight",
                "currency": "MYR",
                "amount": "1200.00",
                "category": "Travel",
                "payment_timing": "prepaid",
                "paid_transaction_id": flight_tx_id,
                "expected_date": "2027-05-01",
            },
            {
                "commitment_id": "CM-HOTEL",
                "trip_id": "TRIP-TYO",
                "name": "Tokyo Hotel",
                "currency": "MYR",
                "amount": "800.00",
                "category": "Travel",
                "payment_timing": "pay_on_arrival",
                "expected_date": "2027-05-01",
            },
        ],
    }
    save_intelligence_config(paths, cfg)

    ds = load_intelligence_dataset(paths, reg, as_of_date=date(2027, 4, 20))
    ff = forecast_financial_position(
        ds,
        currency="MYR",
        as_of_date=date(2027, 4, 20),
        horizon_cycles=3,
        combined_scenario={
            "rent_increase_amount": "300.00",
            "fx_decline_pct": "15",
            "fx_decline_affects": "income",
            "delayed_income_days": 14,
        },
        hypothetical_deposit_returns=[
            {"obligation_id": "OB-DEP-107", "assumed_date": "2027-05-02", "amount": "1500.00", "currency": "MYR"}
        ],
    )
    myr = ff["currencies"]["MYR"]

    # 102: Stopped/irregular allowance surfaced with explicit uncertainty & realistic downside scenarios
    inc_intel = myr["income_intelligence"]
    assert inc_intel["income_stability_status"] == "stopped"
    assert "2027-03-01 to 2027-03-31" in inc_intel["zero_allowance_completed_cycles"]
    assert Decimal(inc_intel["allowance_variability_ratio"]) > Decimal("0.25")
    assert any("stopped" in n.lower() for n in myr["assumptions"]["uncertainty_notes"])
    assert "allowance_stopped" in myr["what_if_scenarios"]
    assert "reduced_allowance_50pct" in myr["what_if_scenarios"]
    assert Decimal(myr["what_if_scenarios"]["allowance_stopped"]["lowest_projected_balance"]) < Decimal(
        myr["scenarios"]["expected"]["lowest_projected_balance"]
    )

    # 105: Quote comparability rejects mismatched delivery scope & compares full landed cost cleanly
    cmp_incomparable = compare_owner_quotes(
        {"price": "500.00", "currency": "MYR", "includes_delivery": True, "delivery_fee": "0.00"},
        {"price": "480.00", "currency": "MYR", "includes_delivery": False},
    )
    assert cmp_incomparable["comparable"] is False
    assert cmp_incomparable["missing_component"] == "delivery_fee"

    cmp_landed = compare_owner_quotes(
        {"price": "500.00", "currency": "MYR", "includes_delivery": True, "delivery_fee": "0.00"},
        {"price": "480.00", "currency": "MYR", "includes_delivery": False, "delivery_fee": "35.00"},
    )
    assert cmp_landed["comparable"] is True
    assert cmp_landed["old_landed_cost"] == "500.00"
    assert cmp_landed["new_landed_cost"] == "515.00"
    assert cmp_landed["landed_cost_difference"] == "15.00"
    assert cmp_landed["is_actually_cheaper"] is False

    # 106: Combined rent increase + FX decline + late income stress test identifies trough & ranked drivers
    comb = myr["combined_scenario"]
    assert comb is not None
    assert Decimal(comb["combined_lowest_projected_balance"]) < Decimal(comb["baseline_lowest_projected_balance"])
    assert Decimal(comb["total_trough_impact"]) > Decimal("0.00")
    assert comb["primary_trough_driver"] in {"rent_or_essential_increase", "currency_decline", "delayed_income"}
    assert len(comb["trough_drivers"]) == 3
    impacts = [Decimal(d["trough_impact"]) for d in comb["trough_drivers"]]
    assert impacts == sorted(impacts, reverse=True)
    assert all(imp > Decimal("0.00") for imp in impacts)

    # 107: Uncertain undated deposit return kept strictly separate from confirmed liquidity
    dep_cmp = myr["deposit_return_liquidity_comparison"]
    assert dep_cmp["confirmed_liquidity_excludes_uncertain_deposits"] is True
    assert dep_cmp["undated_deposit_returns_total"] == "1500.00"
    assert dep_cmp["hypothetical_with_deposit_return"]["is_hypothetical"] is True
    assert Decimal(dep_cmp["hypothetical_with_deposit_return"]["lowest_projected_balance"]) > Decimal(
        dep_cmp["confirmed_liquidity_only"]["lowest_projected_balance"]
    )
    assert myr["starting_position"]["starting_spendable_balance"] == str(bal)

    # 108: Rescheduled trip shifts pay-on-arrival hotel to revised date without duplicating prepaid flight
    tr = analyze_travel_expenditure(ds, as_of_date=date(2027, 4, 20))
    assert len(tr["future_trip_cash_needs"]) == 1
    rec_108 = tr["future_trip_cash_needs"][0]
    assert rec_108["trip_id"] == "TRIP-TYO"
    assert rec_108["shift_days"] == 40
    assert rec_108["total_prepaid_by_currency"] == {"MYR": "1200.00"}
    assert rec_108["total_future_cash_needed_by_currency"] == {"MYR": "800.00"}
    assert rec_108["prepaid_bookings"][0]["future_cash_needed"] == "0.00"
    assert rec_108["prepaid_bookings"][0]["duplicated_prepaid_spending"] is False
    assert rec_108["payable_on_arrival_bookings"][0]["previous_expected_date"] == "2027-05-01"
    assert rec_108["payable_on_arrival_bookings"][0]["revised_expected_date"] == "2027-06-10"


# =============================================================================
# 3. Retries, Sync Conflicts, Open Workbook Locks, & Stale Registry (112, 113, 116, 117)
# =============================================================================


def test_batch_d_retries_sync_conflicts_locks_and_stale_registry_112_113_116_117(tmp_path: Path) -> None:
    paths, reg, cat = _setup_sandbox(tmp_path, canonical_start="2027-01-01", years=(2027,))
    acc1 = reg.get_account("A006")
    acc2 = reg.get_account("A007")
    assert acc1 is not None and acc2 is not None
    cyc = "2027-01-01 to 2027-01-31"

    # --- Scenario 112: Idempotent commit retry after timeout + conflict rejection ---
    tx01 = TransactionRecord(
        transaction_id="01",
        account_id=acc1.account_id,
        account_display_name=acc1.display_name,
        currency="MYR",
        transaction_type="purchase",
        title="Idempotent Coffee",
        summary_description="Coffee purchase",
        primary_category="Dining",
        primary_subcategory="Cafés",
        local_date=date(2027, 1, 5),
        local_time=time(9, 15),
        country="Malaysia",
        income_cycle=cyc,
        items=[_mk_item("Latte", "Dining", "Cafés", "15.00")],
        verified_total=Decimal("15.00"),
        balance_before=Decimal("1000.00"),
        balance_after=Decimal("985.00"),
        flow_direction="outgoing",
    )
    res01, appr01 = _approve_and_commit(
        paths, reg, cat, tx01, opening_balance=Decimal("1000.00"), request_id="req-112-alpha"
    )
    assert res01["ok"] is True
    assert res01["idempotent_replay"] is False

    # Retry identical commit with SAME request_id after timeout (even though appr01 was consumed!)
    replay01 = commit_transaction(
        paths,
        reg,
        cat,
        tx01,
        commit_approval_id=appr01,
        opening_balance_if_uninitialized=Decimal("1000.00"),
        request_id="req-112-alpha",
    )
    assert replay01["ok"] is True
    assert replay01["idempotent_replay"] is True
    assert replay01["transaction_id"] == "01"
    txs_after_replay, _ = parse_canonical_workbook(paths.account_workbook(acc1.relative_folder, 2027), acc1)
    assert len(txs_after_replay) == 1  # Strictly NO duplicate posting

    # Conflicting payload reusing SAME request_id is rejected
    tx_conflict = TransactionRecord(
        transaction_id="01",
        account_id=acc1.account_id,
        account_display_name=acc1.display_name,
        currency="MYR",
        transaction_type="purchase",
        title="Different Item",
        summary_description="Conflict test",
        primary_category="Dining",
        primary_subcategory="Cafés",
        local_date=date(2027, 1, 5),
        local_time=time(9, 15),
        country="Malaysia",
        income_cycle=cyc,
        items=[_mk_item("Different", "Dining", "Cafés", "20.00")],
        verified_total=Decimal("20.00"),
        balance_before=Decimal("1000.00"),
        balance_after=Decimal("980.00"),
        flow_direction="outgoing",
    )
    with pytest.raises(ValueError, match="IDEMPOTENCY CONFLICT"):
        commit_transaction(
            paths, reg, cat, tx_conflict, commit_approval_id=appr01, request_id="req-112-alpha"
        )

    # Save older registry snapshot right after Tx 01 (for Scenario 117 below)
    old_reg_backup = tmp_path / "old_registry_after_tx01.xlsx"
    shutil.copy2(paths.account_registry, old_reg_backup)

    # --- Scenario 113: Competing computers sync conflict detection ---
    rev_before = reg.get_ledger_revision()
    sha_before = reg.get_registry_sha256()

    # Computer B commits Tx 02, advancing ledger revision & registry SHA-256
    tx02 = TransactionRecord(
        transaction_id="02",
        account_id=acc1.account_id,
        account_display_name=acc1.display_name,
        currency="MYR",
        transaction_type="purchase",
        title="Computer B Lunch",
        summary_description="Lunch",
        primary_category="Dining",
        primary_subcategory="Restaurants",
        local_date=date(2027, 1, 6),
        local_time=time(12, 30),
        country="Malaysia",
        income_cycle=cyc,
        items=[_mk_item("Lunch", "Dining", "Restaurants", "25.00")],
        verified_total=Decimal("25.00"),
        balance_before=Decimal("985.00"),
        balance_after=Decimal("960.00"),
        flow_direction="outgoing",
    )
    _approve_and_commit(paths, reg, cat, tx02)
    assert reg.get_ledger_revision() > rev_before
    assert reg.get_registry_sha256() != sha_before

    # Computer A attempts commit using stale revision OR stale registry SHA-256 -> refused BEFORE writing!
    tx03_stale = TransactionRecord(
        transaction_id="03",
        account_id=acc1.account_id,
        account_display_name=acc1.display_name,
        currency="MYR",
        transaction_type="purchase",
        title="Computer A Dinner",
        summary_description="Dinner",
        primary_category="Dining",
        primary_subcategory="Restaurants",
        local_date=date(2027, 1, 7),
        local_time=time(19, 0),
        country="Malaysia",
        income_cycle=cyc,
        items=[_mk_item("Dinner", "Dining", "Restaurants", "30.00")],
        verified_total=Decimal("30.00"),
        balance_before=Decimal("960.00"),
        balance_after=Decimal("930.00"),
        flow_direction="outgoing",
    )
    with pytest.raises(CanonicalIntegrityError, match="SYNC CONFLICT"):
        _approve_and_commit(paths, reg, cat, tx03_stale, expected_ledger_revision=rev_before)
    with pytest.raises(CanonicalIntegrityError, match="SYNC CONFLICT"):
        _approve_and_commit(paths, reg, cat, tx03_stale, expected_registry_sha256=sha_before)

    # Cloud-sync conflicted copy artifact also blocks writes immediately
    conflict_artifact = paths.root / "Account Registry (Computer-B conflicted copy 2027-01-07).xlsx"
    shutil.copy2(paths.account_registry, conflict_artifact)
    try:
        with pytest.raises(CanonicalIntegrityError, match="SYNC CONFLICT"):
            _approve_and_commit(paths, reg, cat, tx03_stale)
    finally:
        conflict_artifact.unlink()

    # --- Scenario 116: Open/locked workbook fails safely with ZERO partial posting on Leg 1 ---
    wb1_path = paths.account_workbook(acc1.relative_folder, 2027)
    wb2_path = paths.account_workbook(acc2.relative_folder, 2027)
    wb1_sha_before = sha256_file(wb1_path)
    wb2_sha_before = sha256_file(wb2_path)

    tx_tr_out = TransactionRecord(
        transaction_id="03",
        account_id=acc1.account_id,
        account_display_name=acc1.display_name,
        currency="MYR",
        transaction_type="internal_transfer",
        title="Transfer to TNG",
        summary_description="Internal transfer",
        primary_category="Transfers",
        primary_subcategory="Internal Transfer",
        local_date=date(2027, 1, 8),
        local_time=time(14, 0),
        country="Malaysia",
        income_cycle=cyc,
        items=[_mk_item("Transfer out", "Transfers", "Internal Transfer", "100.00")],
        verified_total=Decimal("100.00"),
        balance_before=Decimal("960.00"),
        balance_after=Decimal("860.00"),
        flow_direction="outgoing",
        counterparty_account_id=acc2.account_id,
        counterparty_account_display=acc2.display_name,
        counterparty_currency=acc2.currency,
        counterparty_amount=Decimal("100.00"),
    )
    tx_tr_in = TransactionRecord(
        transaction_id="03",
        account_id=acc2.account_id,
        account_display_name=acc2.display_name,
        currency="MYR",
        transaction_type="internal_transfer",
        title="Transfer from Maybank",
        summary_description="Internal transfer received",
        primary_category="Transfers",
        primary_subcategory="Internal Transfer",
        local_date=date(2027, 1, 8),
        local_time=time(14, 0),
        country="Malaysia",
        income_cycle=cyc,
        items=[_mk_item("Transfer in", "Transfers", "Internal Transfer", "100.00")],
        verified_total=Decimal("100.00"),
        balance_before=Decimal("200.00"),
        balance_after=Decimal("300.00"),
        flow_direction="incoming",
        counterparty_account_id=acc1.account_id,
        counterparty_account_display=acc1.display_name,
        counterparty_currency=acc1.currency,
        counterparty_amount=Decimal("100.00"),
        canonical_evidence_account_id=acc1.account_id,
    )

    # Test 116a: Excel lock file (~$2027.xlsx) on Leg 2 blocks BEFORE Leg 1 is touched
    excel_lock_file = wb2_path.parent / f"~${wb2_path.name}"
    excel_lock_file.write_text("locked-by-excel", encoding="utf-8")
    try:
        with pytest.raises(PermissionError, match="WORKBOOK LOCKED"):
            _approve_and_commit(
                paths,
                reg,
                cat,
                tx_tr_out,
                counterparty_tx=tx_tr_in,
                counterparty_opening_balance=Decimal("200.00"),
            )
    finally:
        excel_lock_file.unlink()
    assert sha256_file(wb1_path) == wb1_sha_before
    assert sha256_file(wb2_path) == wb2_sha_before

    # Test 116b: OS-level exclusive lock on Leg 2 (opened AFTER approval) blocks cleanly before Leg 1 writes
    prev_tr = build_accounting_preview(
        paths, reg, cat, tx_tr_out, counterparty_tx=tx_tr_in, counterparty_opening_balance=Decimal("200.00")
    )
    assert prev_tr["validation"]["ok"]
    op_tr, ev_tr = build_canonical_approval_document(
        paths, tx_tr_out, counterparty_tx=tx_tr_in, counterparty_opening_balance=Decimal("200.00")
    )
    snap_tr = capture_canonical_state_snapshot(paths, reg, tx_tr_out, counterparty_tx=tx_tr_in)
    prop_tr = create_commit_proposal(
        paths,
        {"transaction_id": tx_tr_out.transaction_id, "account_id": tx_tr_out.account_id},
        prev_tr,
        canonical_operation=op_tr,
        evidence_hashes=ev_tr,
        state_snapshot=snap_tr,
    )
    appr_tr = record_owner_commit_approval(
        paths,
        prop_tr["proposal_id"],
        owner_confirmation_text=f"APPROVE {prop_tr['payload_sha256'][:8].upper()}",
        interactive_confirmed=True,
    )

    lock_fd = os.open(str(wb2_path), os.O_RDWR)
    try:
        if os.name == "nt":
            import msvcrt

            os.lseek(lock_fd, 0, os.SEEK_SET)
            msvcrt.locking(lock_fd, msvcrt.LK_NBLCK, 1)
        else:
            import fcntl

            fcntl.flock(lock_fd, fcntl.LOCK_EX | fcntl.LOCK_NB)
        with pytest.raises(PermissionError, match="WORKBOOK LOCKED"):
            commit_transaction(
                paths,
                reg,
                cat,
                tx_tr_out,
                commit_approval_id=appr_tr["approval_id"],
                counterparty_tx=tx_tr_in,
                counterparty_opening_balance=Decimal("200.00"),
            )
    finally:
        try:
            if os.name == "nt":
                import msvcrt

                os.lseek(lock_fd, 0, os.SEEK_SET)
                msvcrt.locking(lock_fd, msvcrt.LK_UNLCK, 1)
            else:
                import fcntl

                fcntl.flock(lock_fd, fcntl.LOCK_UN)
        finally:
            os.close(lock_fd)
    assert sha256_file(wb1_path) == wb1_sha_before
    assert sha256_file(wb2_path) == wb2_sha_before

    # After closing the open workbook, the transfer commits cleanly!
    res_tr = commit_transaction(
        paths,
        reg,
        cat,
        tx_tr_out,
        commit_approval_id=appr_tr["approval_id"],
        counterparty_tx=tx_tr_in,
        counterparty_opening_balance=Decimal("200.00"),
    )
    assert res_tr["ok"] is True

    # --- Scenario 117: Restored older Account Registry paired with newer workbooks caught BEFORE writing ---
    shutil.copy2(old_reg_backup, paths.account_registry)
    stale_issues = reg.detect_stale_registry_vs_workbooks()
    assert stale_issues, "Expected stale registry issues after restoring older registry snapshot"
    assert any("STALE REGISTRY" in m for m in stale_issues)

    ver_stale = verify_all_canonical_records(paths, reg)
    assert ver_stale["ok"] is False
    assert any("STALE REGISTRY" in e for e in ver_stale["workbook_errors"])

    with pytest.raises(CanonicalIntegrityError, match="STALE REGISTRY"):
        reg.reserve_transaction_number(account_id=acc1.account_id)


# =============================================================================
# 4. Portability, ISO-4217 Precision (0-dp & 3-dp), & Offline Recovery (118, 119, 120)
# =============================================================================


def test_batch_d_portability_iso4217_precision_and_offline_recovery_118_119_120(tmp_path: Path) -> None:
    paths, reg, cat = _setup_sandbox(tmp_path, canonical_start="2027-01-01", years=(2027,))
    acc_myr = reg.get_account("A006")
    assert acc_myr is not None
    cyc = "2027-01-01 to 2027-01-31"

    # --- Scenario 119: Add 0-dp JPY account and 3-dp KWD account ---
    acc_jpy = reg.add_account(
        institution="Tokyo Bank", account_name="Main Account", currency="JPY", account_type="Bank", year=2027, approved=True
    )
    acc_kwd = reg.add_account(
        institution="Kuwait Bank", account_name="Main Account", currency="KWD", account_type="Bank", year=2027, approved=True
    )

    # Fractional JPY (1200.50) must be REJECTED by verify_transaction_math!
    bad_jpy = TransactionRecord(
        transaction_id="01",
        account_id=acc_jpy.account_id,
        account_display_name=acc_jpy.display_name,
        currency="JPY",
        transaction_type="purchase",
        title="Invalid Fractional Ramen",
        summary_description="Bad precision",
        primary_category="Dining",
        primary_subcategory="Restaurants",
        local_date=date(2027, 1, 5),
        local_time=time(12, 0),
        country="Japan",
        income_cycle=cyc,
        items=[
            TransactionItem(
                description="Ramen",
                category="Dining",
                subcategory="Restaurants",
                pre_tax_price=Decimal("1200.50"),
                tax_amount=Decimal("0"),
                tax_mode="exempt",
                final_price=Decimal("1200.50"),
            )
        ],
        verified_total=Decimal("1200.50"),
        balance_before=Decimal("50000"),
        balance_after=Decimal("48799.50"),
        flow_direction="outgoing",
    )
    bad_rep = verify_transaction_math(bad_jpy)
    assert not bad_rep.ok
    assert any("ISO-4217" in e and "JPY" in e for e in bad_rep.errors), bad_rep.errors

    # Valid 0-dp JPY purchase with real raw evidence PNG (also exercises 118 and 120!)
    raw_png_bytes = b"\x89PNG\r\n\x1a\n" + b"RECEIPT-JPY-1200-DATA" * 16
    raw_dir = paths.account_raw_dir(acc_jpy.relative_folder)
    raw_dir.mkdir(parents=True, exist_ok=True)
    raw_png = raw_dir / "ramen_receipt.png"
    raw_png.write_bytes(raw_png_bytes)
    orig_png_sha = sha256_file(raw_png)

    ev_jpy = EvidenceItem(
        evidence_type="Receipt",
        display_label="Receipt",
        original_filename="ramen_receipt.png",
        standardized_filename="2027-01-05_12-00_Ramen_Receipt.png",
        source_path=paths.to_relative_posix(raw_png),
        sha256=orig_png_sha,
        mime_type="image/png",
        size_bytes=len(raw_png_bytes),
    )
    tx_jpy = TransactionRecord(
        transaction_id="01",
        account_id=acc_jpy.account_id,
        account_display_name=acc_jpy.display_name,
        currency="JPY",
        transaction_type="purchase",
        title="Tokyo Ramen",
        summary_description="Ramen lunch",
        primary_category="Dining",
        primary_subcategory="Restaurants",
        local_date=date(2027, 1, 5),
        local_time=time(12, 0),
        country="Japan",
        income_cycle=cyc,
        items=[_mk_item("Tonkotsu Ramen", "Dining", "Restaurants", "1200", currency="JPY")],
        verified_total=Decimal("1200"),
        balance_before=Decimal("50000"),
        balance_after=Decimal("48800"),
        flow_direction="outgoing",
    )
    res_jpy, _ = _approve_and_commit(
        paths,
        reg,
        cat,
        tx_jpy,
        source_evidence_files=[(ev_jpy, raw_png)],
        opening_balance=Decimal("50000"),
        sync_master=True,
    )
    assert res_jpy["ok"] is True

    # Valid 3-dp KWD shared purchase (12.345 KWD total, 4.115 KWD friend share -> 8.230 KWD personal net)
    tx_kwd = TransactionRecord(
        transaction_id="02",
        account_id=acc_kwd.account_id,
        account_display_name=acc_kwd.display_name,
        currency="KWD",
        transaction_type="shared_payment_owner_fronted",
        title="Kuwait Groceries Split",
        summary_description="Shared groceries",
        primary_category="Basic Needs",
        primary_subcategory="Groceries",
        local_date=date(2027, 1, 6),
        local_time=time(15, 30),
        country="Kuwait",
        income_cycle=cyc,
        items=[
            _mk_item("My Groceries", "Basic Needs", "Groceries", "8.230", currency="KWD"),
            _mk_item("Friend Share", "Shared Payments", "Reimbursement", "4.115", currency="KWD"),
        ],
        verified_total=Decimal("12.345"),
        balance_before=Decimal("100.000"),
        balance_after=Decimal("87.655"),
        flow_direction="outgoing",
        obligations=[
            ObligationRecord(
                obligation_id="OB-02-01",
                obligation_type="receivable_shared",
                counterparty="Omar",
                currency="KWD",
                original_amount=Decimal("4.115"),
                status="UNRESOLVED",
            )
        ],
    )
    res_kwd, _ = _approve_and_commit(
        paths, reg, cat, tx_kwd, opening_balance=Decimal("100.000"), sync_master=True
    )
    assert res_kwd["ok"] is True

    # Verify Excel number formats, canonical readback, JSON sidecars, Master sync, & Spending report precision!
    wb_jpy = openpyxl.load_workbook(paths.account_workbook(acc_jpy.relative_folder, 2027), data_only=False)
    try:
        ws_j = wb_jpy.active
        assert ws_j["H4"].number_format == '#,##0 "JPY"'
    finally:
        wb_jpy.close()

    wb_kwd = openpyxl.load_workbook(paths.account_workbook(acc_kwd.relative_folder, 2027), data_only=False)
    try:
        ws_k = wb_kwd.active
        assert ws_k["H4"].number_format == '#,##0.000 "KWD"'
    finally:
        wb_kwd.close()

    jpy_json = json.loads(paths.resolve_relative(res_jpy["json_record"]).read_text(encoding="utf-8"))
    kwd_json = json.loads(paths.resolve_relative(res_kwd["json_record"]).read_text(encoding="utf-8"))
    assert jpy_json["amounts"]["verified_total"] == "1200"
    assert jpy_json["balances"]["balance_after"] == "48800"
    assert kwd_json["amounts"]["verified_total"] == "12.345"
    assert kwd_json["balances"]["balance_after"] == "87.655"
    assert kwd_json["obligations"][0]["original_amount"] == "4.115"

    ds_119 = load_intelligence_dataset(paths, reg, as_of_date=date(2027, 1, 31))
    sp_119 = analyze_spending(ds_119)
    assert sp_119["currencies"]["JPY"]["totals"]["personal_net_spend"] == "1200"
    assert sp_119["currencies"]["KWD"]["totals"]["gross_outflow"] == "12.345"
    assert sp_119["currencies"]["KWD"]["totals"]["personal_net_spend"] == "8.230"
    assert sp_119["currencies"]["KWD"]["totals"]["friend_shares_fronted"] == "4.115"

    ver_119 = verify_all_canonical_records(paths, reg)
    assert ver_119["ok"], ver_119["workbook_errors"]

    # --- Scenario 118: Moved account folder with broken absolute proof hyperlinks ---
    # Corrupt JPY Tx 01 hyperlink to an absolute moved-drive path (relocatable) and KWD Tx 02 to a lost file (unopenable)
    jpy_wb_p = paths.account_workbook(acc_jpy.relative_folder, 2027)
    jpy_proof_name = Path(res_jpy["html_proof"]).name
    wb_corrupt = openpyxl.load_workbook(jpy_wb_p, data_only=False)
    for ws in wb_corrupt.worksheets:
        for row in ws.iter_rows():
            for cell in row:
                if cell.hyperlink and cell.hyperlink.target:
                    cell.hyperlink.target = f"file:///Z:/OldMachine/MovedLedger/Transaction%20Evidence/{jpy_proof_name}"
    wb_corrupt.save(jpy_wb_p)
    wb_corrupt.close()

    kwd_wb_p = paths.account_workbook(acc_kwd.relative_folder, 2027)
    wb_corrupt_k = openpyxl.load_workbook(kwd_wb_p, data_only=False)
    corrupted_k = False
    for ws_k2 in wb_corrupt_k.worksheets:
        for r_i in range(1, ws_k2.max_row + 1):
            if str(ws_k2.cell(r_i, 6).value or "").strip() == "My Groceries":
                ws_k2.cell(r_i, 10).value = "Open Lost Proof"
                ws_k2.cell(r_i, 10).hyperlink = "file:///D:/MissingDrive/Lost_Proof_99.html"
                corrupted_k = True
                break
        if corrupted_k:
            break
    assert corrupted_k, "Failed to locate KWD item row to inject broken absolute proof hyperlink"
    wb_corrupt_k.save(kwd_wb_p)
    wb_corrupt_k.close()

    # Audit read-only first
    audit_only = audit_and_repair_proof_links(paths, reg, repair=False)
    assert audit_only["ok"] is False
    assert audit_only["findings_count"] == 2
    assert sum(1 for f in audit_only["findings"] if f["relocated_target"] is not None) == 1
    assert audit_only["unopenable_count"] == 2
    assert any(
        "Lost_Proof_99.html" in u["broken_link"] and u["reason"] == "target_proof_missing_after_move"
        for u in audit_only["unopenable_proofs"]
    )
    assert any(
        u["reason"] == "requires_approved_repair_to_rewrite_absolute_link"
        for u in audit_only["unopenable_proofs"]
    )

    # Repair via CLI --command repair-proof-links --repair --approve
    rc_rep, cli_rep = _run_cli(paths.root, "--command", "repair-proof-links", "--repair", "--approve")
    assert rc_rep == 1  # Still 1 genuinely unopenable proof remaining, explicitly reported!
    assert cli_rep["repaired_count"] == 1
    assert cli_rep["repaired"][0]["new_link"] == f"Transaction Evidence/{jpy_proof_name}"
    assert cli_rep["unopenable_count"] == 1
    assert "Lost_Proof_99.html" in cli_rep["unopenable_proofs"][0]["broken_link"]

    # Verify repaired JPY hyperlink now opens cleanly relative to workbook
    wb_fixed = openpyxl.load_workbook(jpy_wb_p, data_only=False)
    try:
        fixed_targets = [
            c.hyperlink.target
            for ws in wb_fixed.worksheets
            for row in ws.iter_rows()
            for c in row
            if c.hyperlink and c.hyperlink.target
        ]
        assert fixed_targets and set(fixed_targets) == {f"Transaction Evidence/{jpy_proof_name}"}
    finally:
        wb_fixed.close()

    # --- Scenario 120: Original raw receipt & workbook lost -> offline recovery from HTML proof + JSON ---
    html_proof_abs = paths.resolve_relative(res_jpy["html_proof"])
    json_sidecar_abs = paths.resolve_relative(res_jpy["json_record"])
    raw_png.unlink()  # Original raw receipt is gone!
    assert not raw_png.exists()

    restore_dir = tmp_path / "offline_restored"
    rc_rec, cli_rec = _run_cli(
        paths.root,
        "--command",
        "recover-from-proof",
        "--proof-file",
        str(html_proof_abs),
        "--json-file",
        str(json_sidecar_abs),
        "--output-dir",
        str(restore_dir),
    )
    assert rc_rec == 0, cli_rec
    assert cli_rec["ok"] is True
    assert cli_rec["offline_verified"] is True
    assert cli_rec["json_cross_check_ok"] is True
    assert cli_rec["reconstructed_transaction"]["verified_total"] == "1200"
    assert cli_rec["reconstructed_transaction"]["balance_after"] == "48800"
    assert len(cli_rec["extracted_files"]) == 1
    ext_f = cli_rec["extracted_files"][0]
    assert ext_f["sha256_verified"] is True
    assert ext_f["sha256"] == orig_png_sha
    assert Path(ext_f["restored_file_path"]).read_bytes() == raw_png_bytes
    assert cli_rec["recovery_disclosure"]["recoverable"]
    assert cli_rec["recovery_disclosure"]["not_recoverable_without_workbook"]
