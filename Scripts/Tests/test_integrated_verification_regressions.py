"""Integrated Verification Regressions (Stages 3A, 3B, 3C, 3D).

Covers:
- Stage 3A: Point-in-time historical obligation due-date alignment across Features 5, 8, and 9
  (later agreement, later amendment, legacy undated deadline vs valid current snapshot).
- Stage 3B: Feature 6 exact-evidence capacity boundary (>200,000 unique refs, repeats below/at/above
  200k, display cap vs detection coverage) and bounded 4,096 merchant-window LRU eviction +
  returning-merchant disclosure vs controlled reference.
- Stage 3C: Persistence, atomic ordering, idempotent goal-config retry with pre-commit SHA-256,
  checkpoint-unlink-before-snapshot-removal rollback safety, coordinated Excel/JSON/Master partial
  failure & repeatable recovery, and obligation due-date update rollback/retry.
- Stage 3D: Standalone vs `--intel-feature all` CLI parity under matching filters and cutoffs,
  cross-feature reconciliation (held funds, debt, budget, runway, savings), and canonical immutability.
"""

from __future__ import annotations

import sys
from datetime import date, time, timedelta
from decimal import Decimal
from pathlib import Path
from typing import Any, Dict, List, Optional

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))

import openpyxl
import pytest

import Transaction as tx_cli
from accounting_core.approvals import (
    build_canonical_approval_document,
    capture_canonical_state_snapshot,
    create_commit_proposal,
    record_owner_commit_approval,
)
from accounting_core.categories import CategoryCatalog
from accounting_core.excel_engine import create_blank_account_workbook
from accounting_core.html_proof import sha256_file
from accounting_core.intelligence import (
    IntelligenceDataset,
    TxEntry,
    analyze_debts,
    build_dataset_from_records,
    detect_anomalies,
    export_full_report_bundle,
    forecast_financial_position,
    generate_full_intelligence_report,
    load_intelligence_config,
    recommend_budgets,
    save_intelligence_config,
    upsert_savings_goal,
)
from accounting_core.models import (
    AccountRecord,
    DueDateAmendmentRecord,
    EvidenceItem,
    ObligationRecord,
    TransactionItem,
    TransactionRecord,
)
from accounting_core.numbering import assign_item_ids, normalize_tx_id
from accounting_core.paths import ProjectPaths
from accounting_core.recovery import (
    TemporaryRollbackSession,
    inspect_and_recover_interruption,
    rollback_from_checkpoint,
    verify_all_canonical_records,
)
from accounting_core.registry import AccountRegistry
from test_fixtures import create_seeded_test_registry
from accounting_core.settlements import update_obligation_due_date
from accounting_core.sync_master import synchronize_master_workbook
from accounting_core.workflow_engine import build_accounting_preview, commit_transaction


def _acct(aid: str, ccy: str, name: Optional[str] = None) -> AccountRecord:
    return AccountRecord(
        account_id=aid,
        institution="TestBank",
        account_name=name or aid,
        display_name=name or aid,
        currency=ccy,
        account_type="Bank",
        status="Active",
        date_added="2026-12-21",
        actual_opening_date="2026-12-21",
        closing_date=None,
        relative_folder=f"Accounts/{aid}",
    )


def _entry(
    acc: AccountRecord,
    tx_id: str,
    d: date,
    tt: str,
    amt: str,
    *,
    bal_before: str = "1000.00",
    bal_after: str = "1000.00",
    cyc: str = "Cycle 2027-01",
    cat: str = "Dining",
    subcat: str = "Restaurants",
    merch: str = "Cafe",
    country: str = "Malaysia",
    flow: str = "outgoing",
    obligations: Optional[List[ObligationRecord]] = None,
    bank_ref: Optional[str] = None,
    receipt_num: Optional[str] = None,
    evidence: Optional[List[EvidenceItem]] = None,
) -> TxEntry:
    dec = Decimal(amt)
    tx = TransactionRecord(
        transaction_id=tx_id,
        account_id=acc.account_id,
        account_display_name=acc.display_name,
        currency=acc.currency,
        transaction_type=tt,
        title=merch,
        summary_description=merch,
        primary_category=cat,
        primary_subcategory=subcat,
        local_date=d,
        local_time=time(10, 0, 0),
        country=country,
        income_cycle=cyc,
        items=[TransactionItem(merch, cat, subcat, dec, Decimal("0.00"), dec)],
        verified_total=dec,
        balance_before=Decimal(bal_before),
        balance_after=Decimal(bal_after),
        merchant=merch,
        flow_direction=flow,
        obligations=obligations or [],
        bank_reference=bank_ref,
        receipt_number=receipt_num,
        evidence=evidence or [],
    )
    return TxEntry(tx=tx, account=acc, year=d.year, workbook_rel=f"{acc.relative_folder}/{d.year}/{d.year}.xlsx")


# ===========================================================================
# Stage 3A — Historical Obligation Due Dates (Features 5, 8, and 9 Alignment)
# ===========================================================================

def test_stage3a_historical_obligation_due_date_alignment_across_features_5_8_9() -> None:
    """Verify Features 5, 8, and 9 apply identical point-in-time due-date & uncertainty semantics
    for: (1) later agreement, (2) later amendment, (3) legacy undated payable & receivable,
    while preserving valid current-snapshot handling for legacy records.
    """
    bank = _acct("A006", "MYR", "Maybank")

    # 1. Later agreement: originated Jan 5, due_date Jan 20 agreed ONLY on Feb 5 (> Jan 31!)
    ob_later_agr = ObligationRecord(
        "OB-LATER-AGR", "loan_payable", "FriendLater", "MYR", Decimal("100.00"),
        due_date="2027-01-20",
        due_date_history=[DueDateAmendmentRecord("2027-02-05", "2027-01-20")],
    )
    # 2. Later amendment: agreed Jan 5 -> due Jan 25; amended Feb 10 -> due Mar 15
    ob_amended = ObligationRecord(
        "OB-AMENDED", "loan_payable", "FriendAmended", "MYR", Decimal("80.00"),
        due_date="2027-03-15",
        due_date_history=[
            DueDateAmendmentRecord("2027-01-05", "2027-01-25"),
            DueDateAmendmentRecord("2027-02-10", "2027-03-15"),
        ],
    )
    # 3. Legacy undated payable & receivable (empty due_date_history)
    ob_legacy_pay = ObligationRecord(
        "OB-LEGACY-PAY", "payable_shared", "FriendLegPay", "MYR", Decimal("60.00"),
        due_date="2027-01-15",
    )
    ob_legacy_rec = ObligationRecord(
        "OB-LEGACY-REC", "receivable_shared", "FriendLegRec", "MYR", Decimal("90.00"),
        due_date="2027-02-12",
    )

    entries = [
        _entry(
            bank, "000001", date(2027, 1, 1), "income_regular_allowance", "1000.00",
            bal_before="0.00", bal_after="1000.00", cyc="Cycle 2027-01",
            cat="Income", subcat="Regular Allowance", merch="Allowance", flow="incoming",
            obligations=[ob_later_agr, ob_amended, ob_legacy_pay, ob_legacy_rec],
        ),
        _entry(
            bank, "000002", date(2027, 1, 5), "purchase", "100.00",
            bal_before="1000.00", bal_after="900.00", cyc="Cycle 2027-01",
            cat="Basic Needs", subcat="Groceries", merch="Grocer",
        ),
        _entry(
            bank, "000003", date(2027, 2, 1), "income_regular_allowance", "1000.00",
            bal_before="900.00", bal_after="1900.00", cyc="Cycle 2027-02",
            cat="Income", subcat="Regular Allowance", merch="Allowance", flow="incoming",
        ),
    ]
    cfg = {
        "income_cycles": [
            {"income_cycle": "Cycle 2027-01", "start_date": "2027-01-01", "end_date": "2027-01-31", "is_complete": True},
            {"income_cycle": "Cycle 2027-02", "start_date": "2027-02-01", "end_date": "2027-02-28", "is_complete": True},
        ],
    }
    ds = build_dataset_from_records(
        project_root=Path("."),
        accounts=[bank],
        entries=entries,
        account_balances={"A006": Decimal("1900.00")},
        config=cfg,
        as_of_date=date(2027, 2, 28),
    )

    # --- A. HISTORICAL VIEW (as_of = 2027-01-31 < canonical snapshot 2027-02-28) ---
    f9_h = analyze_debts(ds, as_of_date=date(2027, 1, 31))["currencies"]["MYR"]
    f5_h = recommend_budgets(ds, target_cycle="Cycle 2027-01", as_of_date=date(2027, 1, 31))["currencies"]["MYR"]
    f8_h = forecast_financial_position(
        ds, as_of_date=date(2027, 1, 31), horizon_cycles=1, horizon_days=28,
        expected_income_override={"MYR": "0.00"},
    )["currencies"]["MYR"]

    f9_h_by_id = {o["obligation_id"]: o for o in f9_h["obligations"]}
    # Feature 9 ground truth as of 2027-01-31:
    assert f9_h_by_id["OB-LATER-AGR"]["due_date"] is None
    assert f9_h_by_id["OB-LATER-AGR"]["due_status"] == "due_date_unknown"
    assert f9_h_by_id["OB-AMENDED"]["due_date"] == "2027-01-25"
    assert f9_h_by_id["OB-AMENDED"]["due_status"] == "overdue"
    assert f9_h_by_id["OB-LEGACY-PAY"]["due_date"] is None
    assert f9_h_by_id["OB-LEGACY-PAY"]["due_status"] == "due_date_unverified_historically"
    assert f9_h_by_id["OB-LEGACY-REC"]["due_date"] is None
    assert f9_h_by_id["OB-LEGACY-REC"]["due_status"] == "due_date_unverified_historically"
    assert f9_h["summary"]["overdue_payables"] == "80.00"
    assert f9_h["summary"]["undated_open_payables"] == "160.00"  # 100 + 60
    assert f9_h["summary"]["undated_open_receivables"] == "90.00"
    assert f9_h["summary"]["historical_uncertainty_count"] == 2

    # Feature 5 historical budget MUST match Feature 9 identically:
    f5_ob = f5_h["obligations_summary"]
    assert f5_ob["owner_owes_due_unpaid"] == "80.00"  # ONLY OB-AMENDED (due Jan 25)
    assert f5_ob["owner_owes_undated"] == "160.00"    # OB-LATER-AGR (100) + OB-LEGACY-PAY (60)
    assert f5_ob["owner_owes_future_dated"] == "0.00"
    assert [i["obligation_id"] for i in f5_ob["due_in_cycle_items"]] == ["OB-AMENDED"]
    assert f5_ob["due_in_cycle_items"][0]["due_date"] == "2027-01-25"
    assert f5_ob["due_in_cycle_items"][0]["due_status"] == "overdue"
    f5_undated_map = {i["obligation_id"]: i["due_status"] for i in f5_ob["undated_owner_owes_items"]}
    assert f5_undated_map == {
        "OB-LATER-AGR": "due_date_unknown",
        "OB-LEGACY-PAY": "due_date_unverified_historically",
    }
    assert len(f5_ob["historical_obligation_limitations"]) == 2  # Both legacy undated records disclosed

    # Feature 8 historical forecast MUST match Features 5 & 9 identically:
    f8_od = f8_h["obligations_disclosure"]
    assert f8_h["starting_position"]["overdue_payables_total"] == "80.00"
    assert f8_h["starting_position"]["dated_upcoming_payables_total"] == "0.00"
    assert f8_h["starting_position"]["undated_payables_total"] == "160.00"
    assert [o["obligation_id"] for o in f8_od["overdue_payables_scheduled_immediately"]] == ["OB-AMENDED"]
    assert f8_od["overdue_payables_scheduled_immediately"][0]["due_date"] == "2027-01-25"
    assert f8_od["overdue_receivables_excluded_from_projection"] == []
    assert {o["obligation_id"]: o["due_status"] for o in f8_od["undated_payables"]} == {
        "OB-LATER-AGR": "due_date_unknown",
        "OB-LEGACY-PAY": "due_date_unverified_historically",
    }
    assert {o["obligation_id"]: o["due_status"] for o in f8_od["undated_receivables"]} == {
        "OB-LEGACY-REC": "due_date_unverified_historically",
    }
    assert len(f8_od["historical_obligation_limitations"]) == 2
    # Starting cash as of Jan 31 = 900.00; only OB-AMENDED (-80.00) is immediately due;
    # daily variable spend over 28d = 28 * (100/31 = 3.2258) = 90.32 -> 900 - 80 - 90.32 = 729.68
    # (Legacy OB-LEGACY-PAY -60 and OB-LEGACY-REC +90 MUST NOT move historical forecast!)
    assert f8_h["scenarios"]["expected"]["final_projected_balance"] == "729.68"

    # --- B. CURRENT SNAPSHOT VIEW (as_of = 2027-02-28 == dataset.as_of_date) ---
    # Valid current-snapshot handling for legacy records MUST be preserved across F5, F8, F9!
    f9_c = analyze_debts(ds, as_of_date=date(2027, 2, 28))["currencies"]["MYR"]
    f5_c = recommend_budgets(ds, target_cycle="Cycle 2027-02", as_of_date=date(2027, 2, 28))["currencies"]["MYR"]
    f8_c = forecast_financial_position(
        ds, as_of_date=date(2027, 2, 28), horizon_cycles=1, horizon_days=28,
        expected_income_override={"MYR": "0.00"},
    )["currencies"]["MYR"]

    f9_c_by_id = {o["obligation_id"]: o for o in f9_c["obligations"]}
    assert f9_c_by_id["OB-LATER-AGR"]["due_date"] == "2027-01-20"
    assert f9_c_by_id["OB-LATER-AGR"]["due_status"] == "overdue"
    assert f9_c_by_id["OB-AMENDED"]["due_date"] == "2027-03-15"
    assert f9_c_by_id["OB-AMENDED"]["due_status"] == "scheduled"
    assert f9_c_by_id["OB-LEGACY-PAY"]["due_date"] == "2027-01-15"
    assert f9_c_by_id["OB-LEGACY-PAY"]["due_status"] == "overdue"
    assert f9_c_by_id["OB-LEGACY-REC"]["due_date"] == "2027-02-12"
    assert f9_c_by_id["OB-LEGACY-REC"]["due_status"] == "overdue"
    assert f9_c["summary"]["overdue_payables"] == "160.00"  # OB-LATER-AGR (100) + OB-LEGACY-PAY (60)
    assert f9_c["summary"]["overdue_receivables"] == "90.00"
    assert f9_c["summary"]["historical_uncertainty_count"] == 0

    f5_c_ob = f5_c["obligations_summary"]
    assert f5_c_ob["owner_owes_due_unpaid"] == "160.00"
    assert f5_c_ob["owner_owes_future_dated"] == "80.00"   # OB-AMENDED now due Mar 15 > Feb 28!
    assert f5_c_ob["owner_owes_undated"] == "0.00"
    assert f5_c_ob["historical_obligation_limitations"] == []

    assert f8_c["starting_position"]["overdue_payables_total"] == "160.00"
    assert f8_c["starting_position"]["dated_upcoming_payables_total"] == "80.00"
    assert f8_c["starting_position"]["undated_payables_total"] == "0.00"
    assert {o["obligation_id"] for o in f8_c["obligations_disclosure"]["overdue_payables_scheduled_immediately"]} == {
        "OB-LATER-AGR", "OB-LEGACY-PAY",
    }
    assert [o["obligation_id"] for o in f8_c["obligations_disclosure"]["overdue_receivables_excluded_from_projection"]] == [
        "OB-LEGACY-REC"
    ]
    assert f8_c["obligations_disclosure"]["historical_obligation_limitations"] == []

    # --- C. Independent-review Must-Fix #1: legacy undated obligation later amended/cleared ---
    # Historical limitation text MUST cite pre-cutoff legacy due date ("2027-01-10"), NEVER post-cutoff ("2027-03-20") or None!
    ob_leg_later_amd = ObligationRecord(
        "OB-LEG-AMD", "loan_payable", "LegacyAmended", "MYR", Decimal("50.00"),
        due_date="2027-03-20",
        due_date_history=[
            DueDateAmendmentRecord(None, "2027-01-10"),
            DueDateAmendmentRecord("2027-02-15", "2027-03-20"),
        ],
    )
    ob_leg_later_clr = ObligationRecord(
        "OB-LEG-CLR", "loan_payable", "LegacyCleared", "MYR", Decimal("40.00"),
        due_date=None,
        due_date_history=[
            DueDateAmendmentRecord(None, "2027-01-12"),
            DueDateAmendmentRecord("2027-02-16", None),
        ],
    )
    ds_la = build_dataset_from_records(
        project_root=Path("."),
        accounts=[bank],
        entries=[
            _entry(
                bank, "000001", date(2027, 1, 1), "income_regular_allowance", "1000.00",
                bal_before="0.00", bal_after="1000.00", cyc="Cycle 2027-01",
                cat="Income", subcat="Regular Allowance", merch="Allowance", flow="incoming",
                obligations=[ob_leg_later_amd, ob_leg_later_clr],
            ),
        ],
        account_balances={"A006": Decimal("1000.00")},
        config=cfg,
        as_of_date=date(2027, 2, 28),
    )
    f5_la = recommend_budgets(ds_la, target_cycle="Cycle 2027-01", as_of_date=date(2027, 1, 31))["currencies"]["MYR"]
    f8_la = forecast_financial_position(ds_la, as_of_date=date(2027, 1, 31), horizon_cycles=1, expected_income_override={"MYR": "0.00"})["currencies"]["MYR"]
    for lims in (
        f5_la["obligations_summary"]["historical_obligation_limitations"],
        f8_la["obligations_disclosure"]["historical_obligation_limitations"],
    ):
        joined = " | ".join(lims)
        assert "2027-01-10" in joined and "2027-01-12" in joined
        assert "2027-03-20" not in joined and "due date None" not in joined


# ===========================================================================
# Stage 3B — Feature 6 Capacity Boundaries (200k Exact Refs & 4,096 Merchants)
# ===========================================================================

def test_stage3b_exact_evidence_unbounded_above_200k_and_display_cap_separation() -> None:
    """Probe exact-evidence detection below (199,999), at (200,000), and above (200,001) the
    retired 200,000 cap, verifying zero silent misses and clear separation of report display cap.
    """
    acc = _acct("A006", "MYR", "Maybank")
    base_d = date(2027, 1, 1)
    entries: List[TxEntry] = []
    # Construct 200,002 distinct bank references plus distinct receipt & evidence hash
    for i in range(1, 200_003):
        d = base_d + timedelta(days=(i // 200))
        tm = time(8 + ((i // 60) % 12), i % 60, 0)
        amt = Decimal(f"{10 + (i % 500)}.{i % 100:02d}")
        ev_list = (
            [
                EvidenceItem(
                    evidence_type="Receipt",
                    display_label="Receipt",
                    original_filename="r.jpg",
                    standardized_filename="r.jpg",
                    mime_type="image/jpeg",
                    sha256=f"{i:064x}",
                    size_bytes=100,
                    sequence=1,
                )
            ]
            if i == 200_002
            else []
        )
        rnum = f"RCP-{i:06d}" if i == 200_001 else None
        tx = TransactionRecord(
            f"{i:06d}", "A006", "Maybank", "MYR", "purchase", "Coffee", "Coffee", "Dining", "Cafes",
            d, tm, "Malaysia", "C1", [TransactionItem("Item", "Dining", "Cafes", amt, Decimal("0"), amt)],
            amt, Decimal("10000"), Decimal("9985"), flow_direction="outgoing",
            merchant="Cafe", bank_reference=f"BR-{i:06d}", receipt_number=rnum, evidence=ev_list,
        )
        entries.append(TxEntry(tx, acc, d.year, "wb"))

    # Add 5 exact duplicates AFTER 200,002 unique refs:
    # - bank_reference below cap (199,999), at cap (200,000), above cap (200,001)
    # - receipt_number above cap (200,001)
    # - evidence_sha256 above cap (200,002)
    dup_specs = [
        (200_003, 199_999, "BR-199999", None, []),
        (200_004, 200_000, "BR-200000", None, []),
        (200_005, 200_001, "BR-200001", None, []),
        (200_006, 200_001, None, "RCP-200001", []),
        (
            200_007,
            200_002,
            None,
            None,
            [
                EvidenceItem(
                    evidence_type="Receipt",
                    display_label="Receipt",
                    original_filename="dup.jpg",
                    standardized_filename="dup.jpg",
                    mime_type="image/jpeg",
                    sha256=f"{200_002:064x}",
                    size_bytes=100,
                    sequence=1,
                )
            ],
        ),
    ]
    for tid_n, orig_i, bref, rnum, ev_list in dup_specs:
        d = base_d + timedelta(days=1050 + (tid_n - 200_003))
        amt = Decimal(f"{10 + (orig_i % 500)}.{orig_i % 100:02d}")
        tx = TransactionRecord(
            f"{tid_n:06d}", "A006", "Maybank", "MYR", "purchase", "Coffee", "Coffee", "Dining", "Cafes",
            d, time(10, 0, 0), "Malaysia", "C1", [TransactionItem("Item", "Dining", "Cafes", amt, Decimal("0"), amt)],
            amt, Decimal("10000"), Decimal("9985"), flow_direction="outgoing",
            merchant="Cafe", bank_reference=bref, receipt_number=rnum, evidence=ev_list,
        )
        entries.append(TxEntry(tx, acc, d.year, "wb"))

    ds = build_dataset_from_records(project_root=Path("."), accounts=[acc], entries=entries, as_of_date=date(2030, 12, 31))
    empty_subs = {"feature": "subscription_intelligence", "as_of_date": "2030-12-31", "currencies": {}}

    # 1. With tight report display cap (max_alerts=10), detection coverage MUST still catch ALL 5 exact duplicates!
    rep_capped = detect_anomalies(ds, subscription_report=empty_subs, max_alerts=10)
    assert rep_capped["summary"]["by_rule"].get("exact_duplicate_evidence") == 5
    cov = rep_capped["summary"]["detection_coverage"]
    assert cov["exact_evidence_detection"]["bounded"] is False
    assert cov["exact_evidence_detection"]["unique_bank_references_tracked"] == 200_002
    assert cov["exact_evidence_detection"]["unique_receipt_numbers_tracked"] == 1
    assert cov["exact_evidence_detection"]["unique_evidence_hashes_tracked"] == 1
    assert cov["exact_evidence_detection"]["capacity_evictions"] == 0
    assert cov["report_display_cap"]["max_alerts"] == 10
    assert cov["report_display_cap"]["alerts_returned"] == 10
    assert cov["report_display_cap"]["alerts_truncated"] is True
    assert cov["report_display_cap"]["summary_counts_complete"] is True

    # 2. Uncapped report MUST return all 5 exact-duplicate alert payloads with exact prior_transaction_id!
    rep_full = detect_anomalies(ds, subscription_report=empty_subs, max_alerts=None)
    exact_by_tid = {
        a["transaction_id"]: (a["metrics"]["evidence_match_type"], a["metrics"]["prior_transaction_id"])
        for a in rep_full["alerts"]
        if a["rule"] == "exact_duplicate_evidence"
    }
    assert exact_by_tid == {
        "200003": ("bank_reference", "199999"),
        "200004": ("bank_reference", "200000"),
        "200005": ("bank_reference", "200001"),
        "200006": ("receipt_number", "200001"),
        "200007": ("evidence_sha256", "200002"),
    }


def test_stage3b_merchant_window_4096_lru_eviction_return_and_disclosure(tmp_path: Path) -> None:
    """Compare returning evicted merchant above 4,096 limit against controlled below-limit reference,
    and verify explicit coverage disclosure in JSON, HTML, and derived Excel outputs.
    """
    acc = _acct("A006", "MYR", "Maybank")
    base_d = date(2027, 1, 1)

    def _build_merchant_dataset(n_other_merchants: int) -> tuple[IntelligenceDataset, str]:
        ents: List[TxEntry] = []
        tid = 1
        # Target Merchant0000: 4 cheap visits of 10.00
        for j in range(4):
            d = base_d + timedelta(days=j)
            ents.append(_entry(acc, f"{tid:06d}", d, "purchase", "10.00", merch="Merchant0000"))
            tid += 1
        # Other repeat merchants: 2 visits each of 100.00 (raises subcategory median to 100.00)
        for m in range(1, n_other_merchants + 1):
            for v in range(2):
                d = base_d + timedelta(days=10 + (m // 40) + v * 2)
                tx = TransactionRecord(
                    f"{tid:06d}", "A006", "Maybank", "MYR", "purchase", "Meal", "Meal", "Dining", "Restaurants",
                    d, time(9 + (m % 10), (m * 7 + v) % 60), "Malaysia", "Cycle 2027-01",
                    [TransactionItem("Meal", "Dining", "Restaurants", Decimal("100.00"), Decimal("0"), Decimal("100.00"))],
                    Decimal("100.00"), Decimal("10000"), Decimal("9900"), flow_direction="outgoing",
                    merchant=f"Merchant{m:04d}",
                )
                ents.append(TxEntry(tx, acc, d.year, "wb"))
                tid += 1
        # Merchant0000 returns at 50.00 (5x its 10.00 merchant baseline, but 0.5x subcategory median 100.00!)
        ret_tid = f"{tid:06d}"
        ents.append(_entry(acc, ret_tid, date(2027, 8, 1), "purchase", "50.00", merch="Merchant0000"))
        ds = build_dataset_from_records(project_root=tmp_path, accounts=[acc], entries=ents, as_of_date=date(2027, 12, 31))
        return ds, ret_tid

    empty_subs = {"feature": "subscription_intelligence", "as_of_date": "2027-12-31", "currencies": {}}

    # Controlled reference (50 other merchants < 4,096): Merchant0000 retained -> 50.00 IS flagged (5x 10.00)!
    ds_ref, ret_ref = _build_merchant_dataset(50)
    rep_ref = detect_anomalies(ds_ref, subscription_report=empty_subs, max_alerts=100)
    assert any(a["transaction_id"] == ret_ref and a["rule"] == "unusually_large_purchase" for a in rep_ref["alerts"])
    mw_ref = rep_ref["summary"]["detection_coverage"]["merchant_window_heuristic"]
    assert mw_ref["evicted_merchant_windows"] == 0
    assert mw_ref["evicted_merchant_returns"] == 0
    assert mw_ref["scopes_reaching_capacity"] == []

    # Above 4,096 LRU capacity (4,096 other repeat merchants -> 4,097 total): Merchant0000 evicted & returns!
    ds_over, ret_over = _build_merchant_dataset(4096)
    rep_over = detect_anomalies(ds_over, subscription_report=empty_subs, max_alerts=100)
    assert not any(a["transaction_id"] == ret_over and a["rule"] == "unusually_large_purchase" for a in rep_over["alerts"])
    mw_over = rep_over["summary"]["detection_coverage"]["merchant_window_heuristic"]
    assert mw_over["bounded"] is True
    assert mw_over["max_active_windows_per_scope"] == 4096
    assert mw_over["evicted_merchant_windows"] == 1
    assert mw_over["evicted_merchant_returns"] == 1
    assert mw_over["evicted_merchants_returned_unique"] == 1
    assert mw_over["scopes_reaching_capacity"] == ["MYR/malaysia"]
    assert any("4,096" in lim and "evicting 1 merchant window" in lim and "1 subsequent transaction" in lim for lim in rep_over["limitations"])

    # Verify HTML & Excel report rendering surfaces detection coverage cleanly
    full_rep = generate_full_intelligence_report(ds_over)
    full_rep["features"]["6_anomaly_detection"] = rep_over
    bundle = export_full_report_bundle(full_rep, tmp_path / "out_reports")
    html_txt = Path(bundle["html_path"]).read_text(encoding="utf-8")
    assert "Detection coverage:" in html_txt
    assert "evictions: 1" in html_txt
    wb = openpyxl.load_workbook(bundle["xlsx_path"])
    try:
        ws_an = wb["6 Anomalies"]
        kv = {ws_an.cell(r, 1).value: ws_an.cell(r, 2).value for r in range(1, 25)}
        assert "Detection Coverage" in kv
        assert "evictions=1" in str(kv["Detection Coverage"])
        assert "returning_txs=1" in str(kv["Detection Coverage"])
    finally:
        wb.close()


# ===========================================================================
# Stage 3C — Persistence Ordering, Idempotent Retries & Crash Recovery
# ===========================================================================

def _init_mini_workspace(root: Path) -> tuple[ProjectPaths, AccountRegistry, CategoryCatalog]:
    for sub in ("Master Records", "Scripts/Z-Temporary", "Scripts/Z-Approvals", "Accounts"):
        (root / sub).mkdir(parents=True, exist_ok=True)
    repo_root = Path(__file__).resolve().parents[2]
    for md in ("Money and Accounting - Categories and Subcategories.md", "Money and Accounting - Rules.md"):
        src = repo_root / md
        if src.exists():
            (root / md).write_text(src.read_text(encoding="utf-8"), encoding="utf-8")
    paths = ProjectPaths.discover(root)
    create_seeded_test_registry(paths.account_registry, canonical_start_date="2026-12-21", date_added="2026-12-21")
    registry = AccountRegistry(paths)
    for acc in registry.list_accounts(include_closed=True):
        paths.account_raw_dir(acc.relative_folder).mkdir(parents=True, exist_ok=True)
        paths.account_evidence_dir(acc.relative_folder, 2027).mkdir(parents=True, exist_ok=True)
        paths.account_statements_dir(acc.relative_folder, 2027).mkdir(parents=True, exist_ok=True)
        create_blank_account_workbook(paths.account_workbook(acc.relative_folder, 2027), 2027, acc.display_name, acc.currency)
    catalog = CategoryCatalog.load(paths.categories_md)
    return paths, registry, catalog


def test_stage3c_goal_config_idempotent_retry_with_precommit_sha_after_crash(tmp_path: Path, monkeypatch: pytest.MonkeyPatch) -> None:
    """Verify goal-config upsert:
    1. Exact retry carrying pre-commit expected_config_sha256 + same request_id returns idempotent_replay=True
       (simulating crash after atomic replace before caller received response).
    2. Conflicting payload with same request_id fails closed.
    3. Stale SHA with new request_id or unrelated SHA fails closed.
    4. Failure during atomic_replace_file preserves prior intelligence_config.json byte-for-byte with zero temp leaks.
    """
    paths = ProjectPaths.discover(tmp_path)
    paths.temporary_dir.mkdir(parents=True, exist_ok=True)
    paths.master_records_dir.mkdir(parents=True, exist_ok=True)
    acc = _acct("A006", "MYR", "Maybank")
    ds = build_dataset_from_records(
        project_root=paths.root, accounts=[acc], entries=[], account_balances={"A006": Decimal("5000.00")},
        as_of_date=date(2027, 1, 15),
    )

    # Independent-review Must-Fix #2: First write when intelligence_config.json does not exist yet
    # carrying expected_config_sha256="" + request_id MUST replay idempotently on exact retry!
    init_payload = {
        "goal_id": "g_init",
        "name": "Init Goal",
        "currency": "MYR",
        "target_amount": "500.00",
        "allocated_amount": "100.00",
        "planned_cycle_contribution": "50.00",
    }
    res_init1 = upsert_savings_goal(
        paths, ds, init_payload, approved=True,
        request_id="req-init-000", expected_config_sha256="", effective_date="2027-01-15",
    )
    assert res_init1["ok"] is True and res_init1["changed"] is True and res_init1["idempotent_replay"] is False
    res_init_retry = upsert_savings_goal(
        paths, ds, init_payload, approved=True,
        request_id="req-init-000", expected_config_sha256="", effective_date="2027-01-15",
    )
    assert res_init_retry["ok"] is True and res_init_retry["changed"] is False and res_init_retry["idempotent_replay"] is True
    assert res_init_retry["config_sha256"] == res_init1["config_sha256"]

    cfg_path = save_intelligence_config(paths, {"savings_goals": []})
    old_sha = sha256_file(cfg_path)

    payload = {
        "goal_id": "g_laptop",
        "name": "Laptop",
        "currency": "MYR",
        "target_amount": "3000.00",
        "allocated_amount": "1000.00",
        "planned_cycle_contribution": "200.00",
    }
    res1 = upsert_savings_goal(
        paths, ds, payload, approved=True,
        request_id="req-laptop-001", expected_config_sha256=old_sha, effective_date="2027-01-15",
    )
    assert res1["ok"] is True and res1["changed"] is True and res1["idempotent_replay"] is False
    new_sha = res1["config_sha256"]
    assert new_sha != old_sha

    # Retry AFTER simulated crash before response delivery (caller still holds old_sha + same request_id):
    res_retry = upsert_savings_goal(
        paths, ds, payload, approved=True,
        request_id="req-laptop-001", expected_config_sha256=old_sha, effective_date="2027-01-15",
    )
    assert res_retry["ok"] is True
    assert res_retry["changed"] is False
    assert res_retry["idempotent_replay"] is True
    assert res_retry["config_sha256"] == new_sha
    assert len(load_intelligence_config(paths)["savings_goals"]) == 1

    # Conflicting payload with same request_id MUST fail closed:
    with pytest.raises(ValueError, match="Conflicting replay"):
        upsert_savings_goal(
            paths, ds, {**payload, "allocated_amount": "1200.00"}, approved=True,
            request_id="req-laptop-001", expected_config_sha256=old_sha, effective_date="2027-01-15",
        )

    # New request_id with stale old_sha MUST fail closed:
    with pytest.raises(ValueError, match="Stale intelligence config snapshot"):
        upsert_savings_goal(
            paths, ds, {**payload, "goal_id": "g_other", "name": "Other"}, approved=True,
            request_id="req-other-002", expected_config_sha256=old_sha, effective_date="2027-01-15",
        )

    # Unrelated stale SHA even with same request_id MUST fail closed:
    with pytest.raises(ValueError, match="Stale intelligence config snapshot"):
        upsert_savings_goal(
            paths, ds, payload, approved=True,
            request_id="req-laptop-001", expected_config_sha256="0" * 64, effective_date="2027-01-15",
        )

    # Failed atomic replacement MUST preserve on-disk config intact and clean up temp file!
    import accounting_core.paths as paths_mod
    real_replace = paths_mod.atomic_replace_file

    def _boom_replace(src_tmp: Path, target_path: Path) -> None:
        if target_path.name == "intelligence_config.json":
            raise OSError("Simulated replace failure")
        real_replace(src_tmp, target_path)

    monkeypatch.setattr(paths_mod, "atomic_replace_file", _boom_replace)
    with pytest.raises(OSError, match="Simulated replace failure"):
        upsert_savings_goal(
            paths, ds, {**payload, "allocated_amount": "1500.00"}, approved=True,
            request_id="req-laptop-003", expected_config_sha256=new_sha, effective_date="2027-01-16",
        )
    assert sha256_file(cfg_path) == new_sha
    assert list(cfg_path.parent.glob("*.tmp")) == []


def test_stage3c_checkpoint_unlink_before_snapshot_cleanup_preserves_retry(tmp_path: Path, monkeypatch: pytest.MonkeyPatch) -> None:
    """If checkpoint unlink fails during rollback or cleanup, backup snapshots MUST remain intact
    so retry recovery succeeds without 'Snapshot backup file missing'.
    """
    paths, _, _ = _init_mini_workspace(tmp_path)
    target_wb = paths.account_workbook("Accounts/Maybank", 2027)
    orig_sha = sha256_file(target_wb)

    sess = TemporaryRollbackSession(
        paths, tx_id="TX_UNLINK", account_id="A006",
        checkpoint_filename="checkpoint_duedate_TX_UNLINK_OB1.json", session_prefix="unlink_test",
    )
    sess.operation_type = "obligation_due_date_update"
    sess.start({"test": True})
    sess.snapshot_existing_file(target_wb)
    sess.update_stage("STAGED")
    target_wb.write_bytes(b"CORRUPTED_DURING_WRITE")

    real_unlink = Path.unlink
    fail_once = {"armed": True}

    def _flaky_unlink(self_p: Path, missing_ok: bool = False) -> None:
        if fail_once["armed"] and self_p.name == sess.checkpoint_path.name:
            fail_once["armed"] = False
            raise PermissionError("Simulated transient checkpoint lock")
        return real_unlink(self_p, missing_ok=missing_ok)

    monkeypatch.setattr(Path, "unlink", _flaky_unlink)

    # First rollback restores & verifies target_wb, fails on checkpoint unlink -> snapshots MUST remain!
    res1 = rollback_from_checkpoint(paths, sess.checkpoint_path)
    assert res1["ok"] is False
    assert res1["recovery_files_retained"] is True
    assert res1["restored_state_verified"] is True
    assert sha256_file(target_wb) == orig_sha
    assert sess.checkpoint_path.exists()
    assert sess.session_dir.exists()
    assert any(sess.session_dir.iterdir())  # Backup snapshot still intact!

    # Second rollback retries cleanly after lock clears -> succeeds & cleans both!
    res2 = rollback_from_checkpoint(paths, sess.checkpoint_path)
    assert res2["ok"] is True
    assert res2["recovery_files_retained"] is False
    assert sha256_file(target_wb) == orig_sha
    assert not sess.checkpoint_path.exists()
    assert not sess.session_dir.exists()

    # Also test TemporaryRollbackSession.cleanup() when checkpoint unlink fails
    sess2 = TemporaryRollbackSession(
        paths, tx_id="TX_CLEAN", account_id="A006",
        checkpoint_filename="checkpoint_duedate_TX_CLEAN_OB1.json", session_prefix="clean_test",
    )
    sess2.start()
    sess2.snapshot_existing_file(target_wb)
    fail_once["armed"] = False
    monkeypatch.setattr(
        Path, "unlink",
        lambda self_p, missing_ok=False: (_ for _ in ()).throw(PermissionError("locked"))
        if self_p.name == sess2.checkpoint_path.name else real_unlink(self_p, missing_ok=missing_ok),
    )
    sess2.cleanup()
    assert sess2.checkpoint_path.exists()
    assert sess2.session_dir.exists()  # Snapshots NOT prematurely deleted!


def _approve_tx(
    paths: ProjectPaths,
    registry: AccountRegistry,
    catalog: CategoryCatalog,
    tx: TransactionRecord,
    *,
    source_evidence_files: Optional[List[tuple[EvidenceItem, Path]]] = None,
    opening_balance_if_uninitialized: Optional[Decimal] = None,
) -> Dict[str, Any]:
    tx.transaction_id = normalize_tx_id(tx.transaction_id)
    assign_item_ids(tx.transaction_id, tx.items)
    preview = build_accounting_preview(
        paths,
        registry,
        catalog,
        tx,
        source_evidence_files=source_evidence_files,
        opening_balance_if_uninitialized=opening_balance_if_uninitialized,
    )
    assert preview["validation"]["ok"], f"Preview failed: {preview['validation']['errors']}"
    canon_op, ev_hashes = build_canonical_approval_document(
        paths,
        tx,
        source_evidence_files=source_evidence_files,
        opening_balance_if_uninitialized=opening_balance_if_uninitialized,
    )
    snap = capture_canonical_state_snapshot(paths, registry, tx)
    prop = create_commit_proposal(
        paths,
        {"transaction_id": tx.transaction_id, "account_id": tx.account_id},
        preview,
        canonical_operation=canon_op,
        evidence_hashes=ev_hashes,
        state_snapshot=snap,
    )
    code = prop["payload_sha256"][:8].upper()
    return record_owner_commit_approval(
        paths,
        prop["proposal_id"],
        owner_confirmation_text=f"APPROVE {code}",
        interactive_confirmed=True,
    )


def test_stage3c_coordinated_commit_duedate_partial_failure_and_repeatable_recovery(tmp_path: Path, monkeypatch: pytest.MonkeyPatch) -> None:
    """Exercise real coordinated Excel/JSON/Master commit & due-date update interruptions,
    verifying complete old/new state, proof links, zero duplicate transactions, and repeatable recovery.
    """
    paths, registry, catalog = _init_mini_workspace(tmp_path)
    acc = registry.get_account("A006")
    assert acc is not None
    wb_path = paths.account_workbook(acc.relative_folder, 2027)
    master_path = paths.master_workbook(2027)

    # 1. Commit Tx 000001 cleanly with an obligation & HTML proof
    raw_file = paths.account_raw_dir(acc.relative_folder) / "receipt_1.txt"
    raw_file.write_text("RECEIPT 000001 MYR 100.00\n", encoding="utf-8")
    ev1 = EvidenceItem(
        evidence_type="Receipt",
        display_label="Receipt",
        original_filename="receipt_1.txt",
        standardized_filename="000001_2027-01-05_1000_01.txt",
        mime_type="text/plain",
        sha256=sha256_file(raw_file),
        size_bytes=raw_file.stat().st_size,
        sequence=1,
    )
    tx1 = TransactionRecord(
        transaction_id="000001", account_id="A006", account_display_name=acc.display_name,
        currency="MYR", transaction_type="shared_payment_i_paid", flow_direction="outgoing",
        title="Shared Dinner", summary_description="Shared Dinner",
        primary_category="Dining", primary_subcategory="Restaurants",
        local_date=date(2027, 1, 5), local_time=time(10, 0, 0), country="Malaysia",
        income_cycle="Cycle 2027-01",
        items=[TransactionItem("Dinner", "Dining", "Restaurants", Decimal("100.00"), Decimal("0.00"), Decimal("100.00"))],
        verified_total=Decimal("100.00"), balance_before=Decimal("1000.00"), balance_after=Decimal("900.00"),
        merchant="Bistro",
        obligations=[ObligationRecord("OB-01-01", "receivable_shared", "Ali", "MYR", Decimal("50.00"))],
    )
    appr1 = _approve_tx(
        paths, registry, catalog, tx1, source_evidence_files=[(ev1, raw_file)],
        opening_balance_if_uninitialized=Decimal("1000.00"),
    )
    c1 = commit_transaction(
        paths, registry, catalog, tx1,
        source_evidence_files=[(ev1, raw_file)],
        opening_balance_if_uninitialized=Decimal("1000.00"),
        commit_approval_id=appr1["approval_id"],
        sync_master=True,
    )
    assert c1["ok"] is True
    assert c1["html_proof"] is not None
    wb_sha_after_1 = sha256_file(wb_path)
    master_sha_after_1 = sha256_file(master_path)
    reg_sha_after_1 = sha256_file(paths.account_registry)

    # 2. Interrupt Tx 000002 at JSON_WRITTEN (after canonical Excel + JSON written, BEFORE Master sync)
    tx2 = TransactionRecord(
        transaction_id="000002", account_id="A006", account_display_name=acc.display_name,
        currency="MYR", transaction_type="purchase", flow_direction="outgoing",
        title="Coffee", summary_description="Coffee",
        primary_category="Dining", primary_subcategory="Cafés",
        local_date=date(2027, 1, 6), local_time=time(11, 0, 0), country="Malaysia",
        income_cycle="Cycle 2027-01",
        items=[TransactionItem("Coffee", "Dining", "Cafés", Decimal("20.00"), Decimal("0.00"), Decimal("20.00"))],
        verified_total=Decimal("20.00"), balance_before=Decimal("900.00"), balance_after=Decimal("880.00"),
        merchant="Cafe",
    )
    appr2 = _approve_tx(paths, registry, catalog, tx2)
    with pytest.raises(InterruptedError):
        commit_transaction(
            paths, registry, catalog, tx2,
            commit_approval_id=appr2["approval_id"],
            sync_master=True,
            simulate_interrupt_at_stage="JSON_WRITTEN",
        )
    rec2 = inspect_and_recover_interruption(paths, registry, auto_rollback_incomplete=True)
    assert rec2["ok"] is True and rec2["interrupted_found"] is True and rec2["halt_required"] is False
    # Exact complete old state restored (note registry marks ID 000002 ROLLED_BACK_ID_RETIRED after rollback)
    assert sha256_file(wb_path) == wb_sha_after_1
    assert sha256_file(master_path) == master_sha_after_1
    assert not (paths.account_evidence_dir(acc.relative_folder, 2027) / "000002_2027-01-06_1100.json").exists()
    # Repeatable recovery is a clean no-op!
    rec2_repeat = inspect_and_recover_interruption(paths, registry, auto_rollback_incomplete=True)
    assert rec2_repeat["ok"] is True and rec2_repeat["interrupted_found"] is False

    # 3. Interrupt Tx 000003 at SYNCHRONIZED -> safe forward recovery, zero duplicates, approval replay blocked!
    tx3 = TransactionRecord(
        transaction_id="000003", account_id="A006", account_display_name=acc.display_name,
        currency="MYR", transaction_type="purchase", flow_direction="outgoing",
        title="Lunch", summary_description="Lunch",
        primary_category="Dining", primary_subcategory="Restaurants",
        local_date=date(2027, 1, 7), local_time=time(12, 0, 0), country="Malaysia",
        income_cycle="Cycle 2027-01",
        items=[TransactionItem("Lunch", "Dining", "Restaurants", Decimal("30.00"), Decimal("0.00"), Decimal("30.00"))],
        verified_total=Decimal("30.00"), balance_before=Decimal("900.00"), balance_after=Decimal("870.00"),
        merchant="Bistro",
    )
    appr3 = _approve_tx(paths, registry, catalog, tx3)
    with pytest.raises(InterruptedError):
        commit_transaction(
            paths, registry, catalog, tx3,
            commit_approval_id=appr3["approval_id"],
            sync_master=True,
            simulate_interrupt_at_stage="SYNCHRONIZED",
        )
    rec3 = inspect_and_recover_interruption(paths, registry, auto_rollback_incomplete=True)
    assert rec3["ok"] is True and rec3["interrupted_found"] is True and rec3["halt_required"] is False
    assert rec3["reports"][0]["action_result"]["action"] == "forward_recovery_consumed_approval_and_cleaned_temp"
    # Replaying approval 3 MUST fail closed (preventing duplicate transaction!)
    with pytest.raises(Exception):
        commit_transaction(paths, registry, catalog, tx3, commit_approval_id=appr3["approval_id"], sync_master=True)

    # 4. Interrupt update_obligation_due_date AFTER account wb + JSON written, BEFORE Master sync completes
    #    Also exercise divergent legacy JSON filename stem (Should-Fix #3): rename existing JSON stem first
    #    so target_json != existing_json, ensuring rollback cleans newly created target_json cleanly!
    ev_dir_2027 = paths.account_evidence_dir(acc.relative_folder, 2027)
    orig_json_files = list(ev_dir_2027.glob("01_*.json"))
    assert len(orig_json_files) == 1
    target_json_p = orig_json_files[0]
    divergent_json_p = ev_dir_2027 / "01_legacy_stem.json"
    target_json_p.rename(divergent_json_p)
    divergent_sha = sha256_file(divergent_json_p)

    wb_sha_pre_due = sha256_file(wb_path)
    master_sha_pre_due = sha256_file(master_path)
    import accounting_core.sync_master as sm_mod
    real_sync = sm_mod.synchronize_master_workbook
    monkeypatch.setattr(
        sm_mod, "synchronize_master_workbook",
        lambda *a, **kw: (_ for _ in ()).throw(InterruptedError("Simulated due-date sync interruption")),
    )
    with pytest.raises(InterruptedError):
        update_obligation_due_date(
            paths, registry, "000001", "OB-01-01", "2027-01-25",
            approved=True, effective_date="2027-01-08", sync_master=True,
        )
    monkeypatch.setattr(sm_mod, "synchronize_master_workbook", real_sync)
    rec_due = inspect_and_recover_interruption(paths, registry, auto_rollback_incomplete=True)
    assert rec_due["ok"] is True and rec_due["interrupted_found"] is True and rec_due["halt_required"] is False
    assert sha256_file(wb_path) == wb_sha_pre_due
    assert sha256_file(master_path) == master_sha_pre_due
    assert divergent_json_p.exists() and sha256_file(divergent_json_p) == divergent_sha
    assert not target_json_p.exists()  # Newly created target JSON removed cleanly on rollback!
    divergent_json_p.rename(target_json_p)

    # Retrying due-date update after recovery succeeds cleanly and passes full canonical verification!
    upd_ok = update_obligation_due_date(
        paths, registry, "000001", "OB-01-01", "2027-01-25",
        approved=True, effective_date="2027-01-08", sync_master=True,
    )
    assert upd_ok["due_date"] == "2027-01-25"
    full_ver = verify_all_canonical_records(paths, registry)
    assert full_ver["ok"] is True, f"Canonical verification failed: {full_ver['errors']}"
    assert reg_sha_after_1 != sha256_file(paths.account_registry)  # Registry advanced cleanly


# ===========================================================================
# Stage 3D — Cross-Feature Reconciliation, CLI Parity & Canonical Immutability
# ===========================================================================

def test_stage3d_standalone_vs_full_report_cli_parity_and_reconciliation(tmp_path: Path) -> None:
    """Verify standalone `--intel-feature <f>` and `--intel-feature all` produce matching outputs
    under identical filters & cutoffs, reconcile shared financial figures across all 10 features,
    and leave every canonical workbook byte-for-byte untouched.
    """
    paths, registry, catalog = _init_mini_workspace(tmp_path)
    acc_myr = registry.get_account("A006")
    acc_sar = registry.get_account("A001")
    assert acc_myr is not None and acc_sar is not None

    def _commit(tx: TransactionRecord, opening: Optional[Decimal] = None) -> None:
        appr = _approve_tx(paths, registry, catalog, tx, opening_balance_if_uninitialized=opening)
        res = commit_transaction(
            paths, registry, catalog, tx,
            opening_balance_if_uninitialized=opening,
            commit_approval_id=appr["approval_id"],
            sync_master=False,
        )
        assert res["ok"] is True

    # Cycle 1 (2027-01): MYR allowance, groceries, held advance, payable due in cycle, receivable, subscription
    _commit(
        TransactionRecord(
            "000001", "A006", acc_myr.display_name, "MYR", "income_regular_allowance",
            "Allowance Jan", "Allowance Jan", "Income", "Regular Allowance",
            date(2027, 1, 1), time(9, 0, 0), "Malaysia", "Cycle 2027-01",
            [TransactionItem("Allowance", "Income", "Regular Allowance", Decimal("2000.00"), Decimal("0"), Decimal("2000.00"))],
            Decimal("2000.00"), Decimal("500.00"), Decimal("2500.00"), flow_direction="incoming",
        ),
        opening=Decimal("500.00"),
    )
    _commit(
        TransactionRecord(
            "000002", "A006", acc_myr.display_name, "MYR", "shared_payment_advance_received",
            "Friend Advance", "Held for friend", "Shared Payments", "Advance",
            date(2027, 1, 2), time(10, 0, 0), "Malaysia", "Cycle 2027-01",
            [TransactionItem("Advance", "Shared Payments", "Advance", Decimal("300.00"), Decimal("0"), Decimal("300.00"))],
            Decimal("300.00"), Decimal("2500.00"), Decimal("2800.00"), flow_direction="incoming",
            obligations=[ObligationRecord("OB-02-01", "advance_held", "Bilal", "MYR", Decimal("300.00"))],
        ),
    )
    _commit(
        TransactionRecord(
            "000003", "A006", acc_myr.display_name, "MYR", "purchase",
            "Groceries", "Rice 5kg", "Basic Needs", "Groceries",
            date(2027, 1, 5), time(11, 0, 0), "Malaysia", "Cycle 2027-01",
            [TransactionItem("Basmati Rice 5 kg", "Basic Needs", "Groceries", Decimal("40.00"), Decimal("0"), Decimal("40.00"), product_key="basmati_rice", unit_quantity=Decimal("5"), unit_of_measure="kg")],
            Decimal("40.00"), Decimal("2800.00"), Decimal("2760.00"), flow_direction="outgoing",
            merchant="Jaya Grocer",
            obligations=[
                ObligationRecord(
                    "OB-03-01", "loan_payable", "Tariq", "MYR", Decimal("150.00"),
                    due_date="2027-02-15",
                    due_date_history=[DueDateAmendmentRecord("2027-01-05", "2027-02-15")],
                ),
            ],
        ),
    )
    _commit(
        TransactionRecord(
            "000004", "A006", acc_myr.display_name, "MYR", "subscription_individual",
            "Spotify", "Spotify Monthly", "Subscriptions", "Entertainment",
            date(2027, 1, 10), time(12, 0, 0), "Malaysia", "Cycle 2027-01",
            [TransactionItem("Spotify", "Subscriptions", "Entertainment", Decimal("20.00"), Decimal("0"), Decimal("20.00"))],
            Decimal("20.00"), Decimal("2760.00"), Decimal("2740.00"), flow_direction="outgoing",
            merchant="Spotify",
        ),
    )
    # Cycle 2 (2027-02): MYR allowance, rice price increase, Spotify renewal, SAR travel purchase
    _commit(
        TransactionRecord(
            "000005", "A006", acc_myr.display_name, "MYR", "income_regular_allowance",
            "Allowance Feb", "Allowance Feb", "Income", "Regular Allowance",
            date(2027, 2, 1), time(9, 0, 0), "Malaysia", "Cycle 2027-02",
            [TransactionItem("Allowance", "Income", "Regular Allowance", Decimal("2000.00"), Decimal("0"), Decimal("2000.00"))],
            Decimal("2000.00"), Decimal("2740.00"), Decimal("4740.00"), flow_direction="incoming",
        ),
    )
    _commit(
        TransactionRecord(
            "000006", "A006", acc_myr.display_name, "MYR", "purchase",
            "Groceries", "Rice 5kg", "Basic Needs", "Groceries",
            date(2027, 2, 5), time(11, 0, 0), "Malaysia", "Cycle 2027-02",
            [TransactionItem("Basmati Rice 5 kg", "Basic Needs", "Groceries", Decimal("44.00"), Decimal("0"), Decimal("44.00"), product_key="basmati_rice", unit_quantity=Decimal("5"), unit_of_measure="kg")],
            Decimal("44.00"), Decimal("4740.00"), Decimal("4696.00"), flow_direction="outgoing",
            merchant="Jaya Grocer",
        ),
    )
    _commit(
        TransactionRecord(
            "000007", "A006", acc_myr.display_name, "MYR", "subscription_individual",
            "Spotify", "Spotify Monthly", "Subscriptions", "Entertainment",
            date(2027, 2, 10), time(12, 0, 0), "Malaysia", "Cycle 2027-02",
            [TransactionItem("Spotify", "Subscriptions", "Entertainment", Decimal("20.00"), Decimal("0"), Decimal("20.00"))],
            Decimal("20.00"), Decimal("4696.00"), Decimal("4676.00"), flow_direction="outgoing",
            merchant="Spotify",
        ),
    )
    _commit(
        TransactionRecord(
            "000008", "A001", acc_sar.display_name, "SAR", "purchase",
            "Riyadh Meal", "Riyadh Meal", "Dining", "Restaurants",
            date(2027, 2, 12), time(13, 0, 0), "Saudi Arabia", "Cycle 2027-02",
            [TransactionItem("Meal", "Dining", "Restaurants", Decimal("50.00"), Decimal("0"), Decimal("50.00"))],
            Decimal("50.00"), Decimal("1000.00"), Decimal("950.00"), flow_direction="outgoing",
            merchant="AlBaik",
        ),
        opening=Decimal("1000.00"),
    )
    synchronize_master_workbook(paths, registry, 2027, regenerate_json_from_excel=False)
    save_intelligence_config(
        paths,
        {
            "income_cycles": [
                {"income_cycle": "Cycle 2027-01", "start_date": "2027-01-01", "end_date": "2027-01-31", "is_complete": True},
                {"income_cycle": "Cycle 2027-02", "start_date": "2027-02-01", "end_date": "2027-02-28", "is_complete": False},
            ],
            "savings_goals": [
                {"goal_id": "g_emer", "name": "Emergency", "currency": "MYR", "target_amount": "2000.00", "allocated_amount": "500.00", "planned_cycle_contribution": "200.00", "priority": 1},
            ],
        },
    )

    # Snapshot SHA-256 of EVERY canonical workbook before running any analytics
    wb_hashes_before = {
        p: sha256_file(p)
        for p in sorted(paths.root.rglob("*.xlsx"))
    }

    parser = tx_cli.build_arg_parser()

    def _run_cli(extra_args: List[str]) -> Dict[str, Any]:
        ns = parser.parse_args(["--root", str(paths.root), "--command", "intelligence", *extra_args])
        return tx_cli.run_cli_command(ns)

    # 1. Unfiltered parity: `--intel-feature all` vs every standalone `--intel-feature <f>`
    all_rep = _run_cli(["--as-of-date", "2027-02-20", "--intel-feature", "all", "--export-dir", "Scripts/Z-Temporary/parity_bundle"])
    assert all_rep["ok"] is True
    feat_pairs = [
        ("spending", "1_spending_analysis"),
        ("spending-forecast", "2_spending_forecasts"),
        ("subscriptions", "3_subscription_intelligence"),
        ("inflation", "4_personal_inflation"),
        ("budgets", "5_budget_recommendations"),
        ("anomalies", "6_anomaly_detection"),
        ("travel", "7_travel_expenditure_analysis"),
        ("financial-forecast", "8_financial_forecasting"),
        ("debts", "9_debt_intelligence"),
        ("savings-goals", "10_savings_goals"),
    ]
    for cli_feat, all_key in feat_pairs:
        solo = _run_cli(["--as-of-date", "2027-02-20", "--intel-feature", cli_feat])
        solo_body = {k: v for k, v in solo.items() if k != "ok"}
        all_body = all_rep["features"][all_key]
        if cli_feat == "debts":
            # Full report defaults max_obligations=500 when omitted; compare core summaries & obligations!
            assert solo_body["currencies"]["MYR"]["summary"] == all_body["currencies"]["MYR"]["summary"]
            assert solo_body["currencies"]["MYR"]["obligations"] == all_body["currencies"]["MYR"]["obligations"]
        else:
            assert solo_body == all_body, f"Parity mismatch on unfiltered feature '{cli_feat}'!"

    # 2. Filtered & feature-specific flag parity (currency, country, cycle, anomaly-mode, counterparty, baseline/comparison)
    filt_flags = [
        "--as-of-date", "2027-02-20",
        "--currency", "MYR",
        "--country", "Malaysia",
        "--income-cycle", "Cycle 2027-02",
        "--anomaly-mode", "retrospective",
        "--duplicate-window-hours", "24",
        "--max-alerts", "25",
        "--counterparty", "Tariq",
        "--approaching-days", "14",
        "--open-only",
        "--max-obligations", "5",
        "--baseline-cycle", "Cycle 2027-01",
        "--comparison-cycle", "Cycle 2027-02",
    ]
    all_filt = _run_cli([*filt_flags, "--intel-feature", "all"])
    assert all_filt["features"]["6_anomaly_detection"]["evaluation_mode"] == "retrospective"
    assert all_filt["features"]["6_anomaly_detection"]["summary"]["max_alerts"] == 25
    assert all_filt["features"]["9_debt_intelligence"]["filters"]["counterparty"] == "Tariq"
    assert all_filt["features"]["9_debt_intelligence"]["filters"]["include_closed"] is False
    assert all_filt["features"]["9_debt_intelligence"]["currencies"]["MYR"]["drilldown_truncation"]["max_obligations"] == 5
    # No spurious scope-rejection warnings on Feature 5 or Feature 8 when filters are passed!
    assert all_filt["features"]["5_budget_recommendations"]["warnings"] == []
    assert all_filt["features"]["8_financial_forecasting"]["warnings"] == []

    for cli_feat, all_key in feat_pairs:
        solo_f = _run_cli([*filt_flags, "--intel-feature", cli_feat])
        solo_f_body = {k: v for k, v in solo_f.items() if k != "ok"}
        assert solo_f_body == all_filt["features"][all_key], f"Filtered CLI parity mismatch on '{cli_feat}'!"

    # 2b. Independent-review Must-Fix #3: Custom comparison period ending BEFORE dataset cutoff MUST NOT leak
    #     post-comparison subscription renewals/plan changes into Feature 4 under `--intel-feature all`!
    hist_inf_flags = [
        "--as-of-date", "2027-02-20",
        "--baseline-start", "2027-01-01",
        "--baseline-end", "2027-01-15",
        "--comparison-start", "2027-01-16",
        "--comparison-end", "2027-02-06",  # Strictly BEFORE Feb 10 Spotify renewal!
    ]
    all_hist_inf = _run_cli([*hist_inf_flags, "--intel-feature", "all"])
    solo_hist_inf = _run_cli([*hist_inf_flags, "--intel-feature", "inflation"])
    solo_hist_inf_body = {k: v for k, v in solo_hist_inf.items() if k != "ok"}
    assert solo_hist_inf_body == all_hist_inf["features"]["4_personal_inflation"]

    # 3. Cross-feature financial reconciliation (MYR as of 2027-02-20):
    #    Total MYR cash = 4676.00; Held funds (OB-02-01) = 300.00; Spendable = 4376.00;
    #    Earmarked savings = 500.00; Unallocated spendable = 3876.00; Overdue payable (OB-03-01) = 150.00!
    f5_myr = all_rep["features"]["5_budget_recommendations"]["currencies"]["MYR"]
    f8_myr = all_rep["features"]["8_financial_forecasting"]["currencies"]["MYR"]
    f9_myr = all_rep["features"]["9_debt_intelligence"]["currencies"]["MYR"]
    f10_myr = all_rep["features"]["10_savings_goals"]["currencies"]["MYR"]

    f10_ai = f10_myr["allocation_integrity"]
    assert f5_myr["funding"]["current_active_cash_balance"] == "4676.00"
    assert f8_myr["starting_position"]["total_active_cash_balance"] == "4676.00"
    assert f10_ai["active_cash_balance"] == "4676.00"

    assert f5_myr["funding"]["held_third_party_funds_excluded"] == "300.00"
    assert f8_myr["starting_position"]["held_funds_for_others_excluded"] == "300.00"
    assert f9_myr["summary"]["held_funds_for_others_open"] == "300.00"
    assert f10_ai["held_funds_excluded"] == "300.00"

    assert f5_myr["funding"]["current_spendable_cash"] == "4376.00"
    assert f8_myr["starting_position"]["starting_spendable_balance"] == "4376.00"
    assert f10_ai["available_spendable_balance"] == "4376.00"

    assert f5_myr["funding"]["existing_savings_allocations_earmarked"] == "500.00"
    assert f8_myr["starting_position"]["allocated_savings_earmarked"] == "500.00"
    assert f10_ai["total_allocated_to_goals"] == "500.00"

    assert f5_myr["funding"]["existing_unallocated_funds"] == "3876.00"
    assert f8_myr["starting_position"]["unallocated_spendable_liquidity"] == "3876.00"
    assert f10_ai["unallocated_spendable_balance"] == "3876.00"

    assert f5_myr["obligations_summary"]["owner_owes_due_unpaid"] == "150.00"
    assert f8_myr["starting_position"]["overdue_payables_total"] == "150.00"
    assert f9_myr["summary"]["overdue_payables_direct"] == "150.00"

    # 4. Canonical immutability: EVERY canonical workbook SHA-256 unchanged after all CLI & export calls!
    for wb_p, orig_h in wb_hashes_before.items():
        assert sha256_file(wb_p) == orig_h, f"Canonical workbook modified by read-only analytics: {wb_p}"
