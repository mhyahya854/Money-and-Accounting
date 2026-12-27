"""Comprehensive end-to-end real-world transaction acceptance tests (Cases 1-5).

Covers:
1. Multi-leg canonical events (multi-currency wallet reload with evidenced FX fee, linked return,
   approval binding, interrupted write rollback + retry, duplicate import, Excel authority, CLI & manual).
2. Money in transit via a mixed-use intermediary account (only owner's verified amount recorded,
   intermediary balance excluded from owner balances & spendable cash, full/partial arrivals,
   historical cutoff in-transit balance, duplicate receipt rejection, debt repayment routed through
   intermediary with displayed-recipient attribution guard, CLI & manual).
3. Single debit containing rent + refundable deposit (full bank reduction, rent-only spending,
   separate recoverable deposit obligation, partial return, forfeiture, CLI & manual).
4. Pending refunds, reversals/declined payments, and time precision (expected vs posted refund,
   item-linked partial refund leaving separate coupon spent, double-post prevention, declined payment
   rejection in workflow & Raw.py, date_only & time_range precision across approval/Excel/JSON/HTML/
   Master/analytics with zero synthetic timestamps, cutoff-spanning uncertainty hold, CLI & manual).
5. Shared shopping regression (owner-only, shared, and other-person itemized basket paid first by
   other person, settled in two repayments, remaining payable after 1st, zero after 2nd, spending
   equals owner's share with zero extra expense on settlements, preserved item & repayment links).

Uses strictly anonymized synthetic fixtures in temporary directories; live workbooks are never touched.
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
from PIL import Image, ImageDraw

REPO_ROOT = Path(__file__).resolve().parents[2]
SCRIPTS_DIR = REPO_ROOT / "Scripts"
TESTS_DIR = Path(__file__).resolve().parent
for _p in (str(SCRIPTS_DIR), str(TESTS_DIR)):
    if _p not in sys.path:
        sys.path.insert(0, _p)

import Raw as raw_module  # noqa: E402
import Transaction as tx_module  # noqa: E402
from accounting_core.approvals import record_owner_commit_approval  # noqa: E402
from accounting_core.categories import CategoryCatalog  # noqa: E402
from accounting_core.excel_engine import (  # noqa: E402
    create_blank_account_workbook,
    create_blank_master_workbook,
    parse_canonical_workbook,
    parse_master_workbook,
    read_canonical_workbook_summary,
)
from accounting_core.html_proof import read_html_proof_manifest, sha256_file  # noqa: E402
from accounting_core.intelligence import (  # noqa: E402
    analyze_debts,
    analyze_spending,
    forecast_financial_position,
    generate_full_intelligence_report,
    load_intelligence_dataset,
)
from accounting_core.json_records import read_transaction_json  # noqa: E402
from accounting_core.ocr_engine import OCRRawResult, parse_evidence_text  # noqa: E402
from accounting_core.paths import ProjectPaths  # noqa: E402
from accounting_core.recovery import (  # noqa: E402
    inspect_unresolved_recovery_state,
    verify_all_canonical_records,
)
from accounting_core.registry import AccountRegistry  # noqa: E402
from accounting_core.sync_master import synchronize_master_workbook  # noqa: E402
from accounting_core.workflow_engine import build_accounting_preview, commit_transaction  # noqa: E402
from test_fixtures import create_seeded_test_registry  # noqa: E402


# ---------------------------------------------------------------------------
# Anonymized synthetic helpers
# ---------------------------------------------------------------------------


def _make_evidence_png(path: Path, label: str, rgb: Tuple[int, int, int] = (240, 244, 248)) -> Path:
    path.parent.mkdir(parents=True, exist_ok=True)
    img = Image.new("RGB", (480, 140), color=rgb)
    ImageDraw.Draw(img).text((16, 36), label, fill=(20, 30, 45))
    img.save(path, format="PNG")
    return path


def _setup_synthetic_ledger(
    tmp_path: Path,
    accounts: List[Dict[str, str]],
    *,
    canonical_start_date: date = date(2026, 1, 1),
    default_timezone: str = "UTC",
    cycle_title: str = "Cycle 1 - 1 Feb 2026",
) -> Tuple[ProjectPaths, AccountRegistry, CategoryCatalog]:
    shutil.copy2(REPO_ROOT / "Money and Accounting - Categories and Subcategories.md", tmp_path)
    (tmp_path / "Scripts" / "Z-Temporary").mkdir(parents=True, exist_ok=True)
    (tmp_path / "Master Records" / "2026").mkdir(parents=True, exist_ok=True)
    paths = ProjectPaths.discover(tmp_path)
    create_seeded_test_registry(
        paths.account_registry,
        canonical_start_date=canonical_start_date,
        default_timezone=default_timezone,
        accounts=[{"actual_opening_date": "2026-01-01", **a} for a in accounts],
        date_added="2026-01-01",
    )
    reg = AccountRegistry(paths)
    reg.set_state("Current Active Income Cycle", cycle_title)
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


def _run_tx_cli(root: Path, *args: str, stdin_text: Optional[str] = None) -> subprocess.CompletedProcess:
    env = dict(os.environ)
    env["MONEY_ACCOUNTING_HEADLESS"] = "1"
    return subprocess.run(
        [sys.executable, str(SCRIPTS_DIR / "Transaction.py"), "--root", str(root), *args],
        input=stdin_text,
        text=True,
        capture_output=True,
        env=env,
        check=False,
    )


def _extract_last_json_object(text: str) -> Dict[str, Any]:
    dec = json.JSONDecoder()
    objs: List[Dict[str, Any]] = []
    pos = 0
    while True:
        idx = text.find("{", pos)
        if idx == -1:
            break
        try:
            obj, end = dec.raw_decode(text, idx)
            if isinstance(obj, dict):
                objs.append(obj)
            pos = end
        except json.JSONDecodeError:
            pos = idx + 1
    assert objs, f"No JSON object found in CLI output:\n{text}"
    return objs[-1]


def _cli_preview_prepare_approve_commit(root: Path, payload: Dict[str, Any], name: str) -> Dict[str, Any]:
    """Drive the real CLI through preview -> prepare -> owner-approve-commit -> commit."""
    p_file = root / f"payload_{name}.json"
    p_file.write_text(json.dumps(payload, indent=2), encoding="utf-8")

    prev_cp = _run_tx_cli(root, "--command", "preview", "--payload", str(p_file))
    assert prev_cp.returncode == 0, f"CLI preview failed:\n{prev_cp.stdout}\n{prev_cp.stderr}"
    prev_json = _extract_last_json_object(prev_cp.stdout)
    assert prev_json["validation"]["ok"], prev_json["validation"]

    prep_cp = _run_tx_cli(root, "--command", "prepare", "--payload", str(p_file))
    assert prep_cp.returncode == 0, f"CLI prepare failed:\n{prep_cp.stdout}\n{prep_cp.stderr}"
    prep_json = _extract_last_json_object(prep_cp.stdout)
    prop_id = prep_json["proposal_id"]
    code = prep_json["payload_sha256"][:8].upper()

    appr_cp = _run_tx_cli(
        root,
        "--command",
        "owner-approve-commit",
        "--proposal-id",
        prop_id,
        stdin_text=f"APPROVE {code}\n",
    )
    assert appr_cp.returncode == 0, f"CLI owner-approve-commit failed:\n{appr_cp.stdout}\n{appr_cp.stderr}"
    appr_json = _extract_last_json_object(appr_cp.stdout)
    appr_id = (appr_json.get("approval") or appr_json)["approval_id"]

    comm_cp = _run_tx_cli(
        root,
        "--command",
        "commit",
        "--proposal-id",
        prop_id,
        "--approval-id",
        appr_id,
    )
    assert comm_cp.returncode == 0, f"CLI commit failed:\n{comm_cp.stdout}\n{comm_cp.stderr}"
    return _extract_last_json_object(comm_cp.stdout)


def _prepare_approve_commit_api(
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
        paths,
        prop["proposal_id"],
        owner_confirmation_text=f"APPROVE {code}",
        interactive_confirmed=True,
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
        additional_legs=opts.get("additional_legs") or None,
        additional_opening_balances=opts.get("additional_opening_balances") or None,
        settlement_targets=settlements,
        opening_balance_if_uninitialized=opts["opening_balance"],
        counterparty_opening_balance=opts["counterparty_opening_balance"],
        simulate_interrupt_at_stage=simulate_interrupt_at_stage,
    )


def _drive_interactive_record(
    monkeypatch: pytest.MonkeyPatch,
    paths: ProjectPaths,
    reg: AccountRegistry,
    cat: CategoryCatalog,
    acc: Any,
    answers: List[str],
) -> Optional[Dict[str, Any]]:
    """Run `_interactive_record_transaction` with scripted owner inputs, auto-filling Stage 9 APPROVE."""
    monkeypatch.setenv("MONEY_ACCOUNTING_HEADLESS", "1")
    it = iter(answers)
    captured_code: Dict[str, Any] = {"code": None, "pending": False}

    orig_create = tx_module.create_commit_proposal

    def _spy_create(*args: Any, **kwargs: Any) -> Dict[str, Any]:
        res = orig_create(*args, **kwargs)
        captured_code["code"] = f"APPROVE {res['payload_sha256'][:8].upper()}"
        captured_code["pending"] = True
        return res

    monkeypatch.setattr(tx_module, "create_commit_proposal", _spy_create)

    def _fake_input(prompt: str = "") -> str:
        if captured_code["pending"] and prompt.strip() == ">":
            captured_code["pending"] = False
            return str(captured_code["code"])
        try:
            return next(it)
        except StopIteration as exc:
            raise AssertionError(f"Interactive input exhausted at prompt: {prompt!r}") from exc

    monkeypatch.setattr("builtins.input", _fake_input)
    return tx_module._interactive_record_transaction(paths, reg, cat, prefill_account=acc)


# ===========================================================================
# CASE 1 — MULTI-LEG EVENTS
# ===========================================================================


def test_case1_multi_leg_wallet_reload_cli_recovery_and_authority(tmp_path: Path):
    """Multi-currency 3-leg wallet reload + FX fee, rollback/retry, duplicate rejection,
    linked return event, CLI verify/sync-master/intelligence, and Excel authority regeneration.
    """
    paths, reg, cat = _setup_synthetic_ledger(
        tmp_path,
        [
            {"account_id": "ACC-USD-01", "institution": "SynthBankA", "account_name": "USD Checking", "display_name": "USD Bank", "currency": "USD", "account_type": "Bank", "relative_folder": "Accounts/SynthBankA/USD_Checking"},
            {"account_id": "ACC-EUR-01", "institution": "SynthBankB", "account_name": "EUR Checking", "display_name": "EUR Bank", "currency": "EUR", "account_type": "Bank", "relative_folder": "Accounts/SynthBankB/EUR_Checking"},
            {"account_id": "ACC-MYR-01", "institution": "SynthWallet", "account_name": "MYR Wallet", "display_name": "MYR Wallet", "currency": "MYR", "account_type": "E-Wallet", "relative_folder": "Accounts/SynthWallet/MYR_Wallet"},
        ],
    )
    ev_src = tmp_path / "ev_src"
    proof_reload = _make_evidence_png(ev_src / "reload_3leg.png", "3-Leg Wallet Reload USD+EUR -> MYR", (225, 240, 255))
    proof_return = _make_evidence_png(ev_src / "return_2leg.png", "Return MYR -> USD", (240, 255, 230))

    # Multi-leg payload: 100.00 USD (+2.50 FX fee) @ 4.20 = 420 MYR + 50.00 EUR @ 4.60 = 230 MYR -> +650.00 MYR
    reload_payload: Dict[str, Any] = {
        "account_id": "ACC-USD-01",
        "transaction_type": "currency_exchange",
        "flow_direction": "outgoing",
        "event_leg_role": "source",
        "title": "Wallet Reload (Multi-Currency)",
        "summary_description": "USD + EUR funded reload into MYR Wallet with evidenced FX fee",
        "primary_category": "Transfers",
        "primary_subcategory": "Currency Exchange",
        "local_date": "2026-02-01",
        "local_time": "10:15:00",
        "country": "Testland",
        "income_cycle": "Cycle 1 - 1 Feb 2026",
        "opening_balance": "1000.00",
        "balance_before": "1000.00",
        "verified_total": "102.50",
        "exchange_rate": "4.20",
        "counterparty_account_id": "ACC-MYR-01",
        "counterparty_currency": "MYR",
        "counterparty_amount": "420.00",
        "items": [
            {"description": "Reload principal USD -> MYR", "category": "Transfers", "subcategory": "Currency Exchange", "pre_tax_price": "100.00", "tax_amount": "0.00", "tax_mode": "not_applicable", "final_price": "100.00"},
            {"description": "Evidenced FX conversion fee", "category": "Financial Charges", "subcategory": "Conversion Fees", "pre_tax_price": "2.50", "tax_amount": "0.00", "tax_mode": "not_applicable", "final_price": "2.50"},
        ],
        "additional_legs": [
            {
                "account_id": "ACC-EUR-01",
                "event_leg_role": "source",
                "transaction_type": "currency_exchange",
                "flow_direction": "outgoing",
                "opening_balance": "500.00",
                "balance_before": "500.00",
                "verified_total": "50.00",
                "exchange_rate": "4.60",
                "counterparty_account_id": "ACC-MYR-01",
                "counterparty_currency": "MYR",
                "counterparty_amount": "230.00",
                "items": [
                    {"description": "Reload principal EUR -> MYR", "category": "Transfers", "subcategory": "Currency Exchange", "pre_tax_price": "50.00", "tax_amount": "0.00", "tax_mode": "not_applicable", "final_price": "50.00"},
                ],
            },
            {
                "account_id": "ACC-MYR-01",
                "event_leg_role": "destination",
                "transaction_type": "currency_exchange",
                "flow_direction": "incoming",
                "opening_balance": "200.00",
                "balance_before": "200.00",
                "verified_total": "650.00",
                "items": [
                    {"description": "Combined multi-currency reload credit", "category": "Transfers", "subcategory": "Currency Exchange", "pre_tax_price": "650.00", "tax_amount": "0.00", "tax_mode": "not_applicable", "final_price": "650.00"},
                ],
            },
        ],
        "evidence_files": [{"path": str(proof_reload), "evidence_type": "BankScreenshot"}],
    }

    # 1a. Negative guard: FX conservation violation rejected
    bad_fx = json.loads(json.dumps(reload_payload))
    bad_fx["additional_legs"][1]["verified_total"] = "660.00"
    bad_fx["additional_legs"][1]["items"][0]["pre_tax_price"] = "660.00"
    bad_fx["additional_legs"][1]["items"][0]["final_price"] = "660.00"
    tx_b, ev_b, cp_b, st_b, opts_b = tx_module.build_transaction_from_payload(paths, reg, bad_fx)
    prev_b = build_accounting_preview(
        paths, reg, cat, tx_b, ev_b, opts_b["opening_balance"],
        additional_legs=opts_b["additional_legs"],
        additional_opening_balances=opts_b["additional_opening_balances"],
    )
    assert not prev_b["validation"]["ok"]
    assert any("CONSERVATION OF PRINCIPAL" in e for e in prev_b["validation"]["errors"])

    # 1b. Negative guard: unrelated records sharing an ID remain rejected
    dup_conflicts = reg.find_canonical_duplicate_id_conflicts(
        occurrences=[
            {"tx_id": "99", "normalized_tx_id": "99", "tx_num": 99, "account_id": "ACC-USD-01", "tx_type": "purchase", "flow_direction": "outgoing", "counterparty_account_id": None, "workbook_rel": "a.xlsx", "year": 2026, "sheet_name": "Cycle 1"},
            {"tx_id": "99", "normalized_tx_id": "99", "tx_num": 99, "account_id": "ACC-EUR-01", "tx_type": "purchase", "flow_direction": "outgoing", "counterparty_account_id": None, "workbook_rel": "b.xlsx", "year": 2026, "sheet_name": "Cycle 1"},
        ]
    )
    assert len(dup_conflicts) == 1

    # 1c. Approval binding guard: tampering with additional leg after owner approval MUST fail
    prop_tamper = tx_module.prepare_commit_proposal_from_payload(paths, reg, cat, reload_payload, operator_mode="script")
    appr_tamper = record_owner_commit_approval(
        paths,
        prop_tamper["proposal_id"],
        owner_confirmation_text=f"APPROVE {prop_tamper['payload_sha256'][:8].upper()}",
        interactive_confirmed=True,
    )
    tampered_payload = json.loads(json.dumps(prop_tamper["payload"]))
    tampered_payload["additional_legs"][0]["items"][0]["description"] = "TAMPERED DESCRIPTION"
    tx_t, ev_t, cp_t, st_t, opts_t = tx_module.build_transaction_from_payload(paths, reg, tampered_payload)
    with pytest.raises(PermissionError, match="APPROVAL INVALIDATED"):
        commit_transaction(
            paths=paths, registry=reg, catalog=cat, tx=tx_t, source_evidence_files=ev_t,
            commit_approval_id=appr_tamper["approval_id"],
            additional_legs=opts_t["additional_legs"],
            additional_opening_balances=opts_t["additional_opening_balances"],
            opening_balance_if_uninitialized=opts_t["opening_balance"],
        )

    # 1d. Simulated interrupted write mid-multi-leg commit (reusing reserved Tx 01) -> CLI recover rolls back all 3 accounts atomically
    reserved_reload_payload = dict(reload_payload, transaction_id=prop_tamper["transaction_id"])
    with pytest.raises(InterruptedError):
        _prepare_approve_commit_api(
            paths, reg, cat, reserved_reload_payload, simulate_interrupt_at_stage="ADDITIONAL_LEG_0_COMMITTED"
        )
    assert inspect_unresolved_recovery_state(paths)["has_unresolved"] is True
    rec_inspect = _run_tx_cli(tmp_path, "--command", "recover")
    assert rec_inspect.returncode == 0, rec_inspect.stderr
    assert _extract_last_json_object(rec_inspect.stdout)["interrupted_found"] is True
    rec_cp = _run_tx_cli(tmp_path, "--command", "recover", "--rollback")
    assert rec_cp.returncode == 0, rec_cp.stderr
    assert inspect_unresolved_recovery_state(paths)["has_unresolved"] is False
    for acc in reg.list_accounts():
        wb_txs, _ = parse_canonical_workbook(paths.account_workbook(acc.relative_folder, 2026), acc)
        assert wb_txs == [], f"Rollback must leave {acc.account_id} empty"

    # 1e. Clean retry through normal CLI: rolled-back ID '01' is permanently retired, so clean retry gets fresh ID '02'
    tx_ret, ev_ret, _, _, opts_ret = tx_module.build_transaction_from_payload(paths, reg, reserved_reload_payload)
    prev_ret = build_accounting_preview(
        paths, reg, cat, tx_ret, ev_ret, opts_ret["opening_balance"],
        additional_legs=opts_ret["additional_legs"],
        additional_opening_balances=opts_ret["additional_opening_balances"],
    )
    assert not prev_ret["validation"]["ok"]
    assert any("ROLLED_BACK_ID_RETIRED" in e for e in prev_ret["validation"]["errors"])

    r1 = _cli_preview_prepare_approve_commit(tmp_path, reload_payload, "case1_reload")
    assert r1["ok"] and r1["transaction_id"] == "02"
    assert len(r1["additional_workbooks"]) == 2
    assert r1["html_proof"] is not None

    # 1f. Duplicate evidence import rejected
    dup_payload = {
        "account_id": "ACC-USD-01",
        "transaction_type": "purchase",
        "title": "Duplicate Evidence Attempt",
        "local_date": "2026-02-02",
        "local_time": "11:00:00",
        "country": "Testland",
        "income_cycle": "Cycle 1 - 1 Feb 2026",
        "verified_total": "10.00",
        "items": [{"description": "Snack", "category": "Dining", "subcategory": "Cafés", "final_price": "10.00", "tax_mode": "unknown"}],
        "evidence_files": [{"path": str(proof_reload), "evidence_type": "BankScreenshot"}],
    }
    tx_dup, ev_dup, _, _, _ = tx_module.build_transaction_from_payload(paths, reg, dup_payload)
    prev_dup = build_accounting_preview(paths, reg, cat, tx_dup, ev_dup)
    assert not prev_dup["validation"]["ok"]
    assert any("Duplicate evidence" in e for e in prev_dup["validation"]["errors"])

    # 1g. Linked return event (separate canonical Tx 03): 210.00 MYR -> 50.00 USD linked to Tx 02
    return_payload: Dict[str, Any] = {
        "account_id": "ACC-MYR-01",
        "transaction_type": "currency_exchange",
        "flow_direction": "outgoing",
        "title": "Partial Return MYR Wallet -> USD Bank",
        "summary_description": f"Return 210 MYR -> 50 USD linked to Tx {r1['transaction_id']}",
        "primary_category": "Transfers",
        "primary_subcategory": "Currency Exchange",
        "local_date": "2026-02-03",
        "local_time": "14:00:00",
        "country": "Testland",
        "income_cycle": "Cycle 1 - 1 Feb 2026",
        "verified_total": "210.00",
        "counterparty_account_id": "ACC-USD-01",
        "counterparty_amount": "50.00",
        "exchange_rate": "0.238095",
        "related_transaction_ids": [r1["transaction_id"]],
        "items": [
            {"description": "Wallet return MYR -> USD", "category": "Transfers", "subcategory": "Currency Exchange", "pre_tax_price": "210.00", "tax_amount": "0.00", "tax_mode": "not_applicable", "final_price": "210.00"},
        ],
        "evidence_files": [{"path": str(proof_return), "evidence_type": "BankScreenshot"}],
    }
    r2 = _cli_preview_prepare_approve_commit(tmp_path, return_payload, "case1_return")
    assert r2["ok"] and r2["transaction_id"] == "03"

    # 1h. Excel authority: delete ALL derived JSONs -> CLI sync-master regenerates them losslessly
    for acc in reg.list_accounts():
        for jp in paths.account_evidence_dir(acc.relative_folder, 2026).glob("*.json"):
            jp.unlink()
    sync_cp = _run_tx_cli(tmp_path, "--command", "sync-master", "--year", "2026")
    assert sync_cp.returncode == 0, sync_cp.stderr
    ver_cp = _run_tx_cli(tmp_path, "--command", "verify")
    assert ver_cp.returncode == 0, ver_cp.stderr
    ver_json = _extract_last_json_object(ver_cp.stdout)
    assert ver_json["ok"] is True
    assert ver_json["transactions_verified"] == 2  # Unique committed event count == 2 (Tx 02 & Tx 03)!

    # Verify all 3 legs of the multi-leg reload link to the exact same shared immutable HTML proof
    for acc in reg.list_accounts():
        acc_txs, _ = parse_canonical_workbook(paths.account_workbook(acc.relative_folder, 2026), acc, project_root=paths.root)
        tx_ml = next(t for t in acc_txs if t.transaction_id == r1["transaction_id"])
        assert tx_ml.html_proof_relative_path == r1["html_proof"]
        assert tx_ml.event_leg_count == 3

    # Hand-calculated balances, spending, obligations, and CLI intelligence report
    ds = load_intelligence_dataset(paths, reg, as_of_date=date(2026, 2, 10))
    assert ds.account_balances["ACC-USD-01"] == Decimal("947.50")  # 1000 - 102.50 + 50
    assert ds.account_balances["ACC-EUR-01"] == Decimal("450.00")  # 500 - 50
    assert ds.account_balances["ACC-MYR-01"] == Decimal("640.00")  # 200 + 650 - 210
    sp = analyze_spending(ds)
    assert sp["currencies"]["USD"]["totals"]["personal_net_spend"] == "2.50"  # FX fee ONLY
    assert sp["currencies"]["USD"]["totals"]["verified_income_total"] == "0.00"
    assert sp["currencies"]["EUR"]["totals"]["personal_net_spend"] == "0.00"
    assert sp["currencies"]["MYR"]["totals"]["personal_net_spend"] == "0.00"
    assert analyze_debts(ds)["currencies"] == {}

    intel_cp = _run_tx_cli(tmp_path, "--command", "intelligence", "--as-of", "2026-02-10")
    assert intel_cp.returncode == 0, intel_cp.stderr


def test_case1_multi_leg_manual_interactive_path(tmp_path: Path, monkeypatch: pytest.MonkeyPatch):
    """Exercise the manual interactive path (Stage 4 [3] -> [5]) for a 3-leg multi-currency reload."""
    paths, reg, cat = _setup_synthetic_ledger(
        tmp_path,
        [
            {"account_id": "ACC-USD-01", "institution": "SynthBankA", "account_name": "USD Checking", "display_name": "USD Bank", "currency": "USD", "account_type": "Bank", "relative_folder": "Accounts/SynthBankA/USD_Checking"},
            {"account_id": "ACC-EUR-01", "institution": "SynthBankB", "account_name": "EUR Checking", "display_name": "EUR Bank", "currency": "EUR", "account_type": "Bank", "relative_folder": "Accounts/SynthBankB/EUR_Checking"},
            {"account_id": "ACC-MYR-01", "institution": "SynthWallet", "account_name": "MYR Wallet", "display_name": "MYR Wallet", "currency": "MYR", "account_type": "E-Wallet", "relative_folder": "Accounts/SynthWallet/MYR_Wallet"},
        ],
    )
    usd_acc = reg.get_account("ACC-USD-01")
    assert usd_acc is not None
    _make_evidence_png(paths.account_raw_dir(usd_acc.relative_folder) / "manual_reload.png", "Manual 3-Leg Reload")

    answers = [
        "3", "5",                             # Stage 4: [3] Transfer -> [5] Multi-Leg Event
        "y", "1", "3",                        # Attach file 1 from Z-Raw as [3] BankScreenshot
        "2026-02-01", "10:15:00",             # Local date & exact time
        "Testland", "", "", "", "", "", "",   # Country, tz, off, bank_ts, bank_tz, gps, loc
        "Manual Multi-Leg Reload", "Manual Multi-Leg Reload", "Cycle 1 - 1 Feb 2026",
        "1000.00",                            # USD opening balance
        "2",                                  # Destination: ACC-MYR-01 (index 2 after excluding USD)
        "100.00", "2.50", "420.00", "4.20",   # Primary USD source: principal, FX fee, converted, rate
        "1",                                  # Additional source: ACC-EUR-01
        "50.00", "0.00", "230.00", "4.60",    # EUR source: principal, fee, converted, rate
        "500.00",                             # EUR opening balance
        "n",                                  # No more additional sources
        "200.00",                             # Destination MYR opening balance
        "1",                                  # Stage 6/7: Continue
        "",                                   # Stage 10: Press Enter to retain raw file
    ]
    res = _drive_interactive_record(monkeypatch, paths, reg, cat, usd_acc, answers)
    assert res is not None and res["ok"] is True and res["transaction_id"] == "01"
    ds = load_intelligence_dataset(paths, reg, as_of_date=date(2026, 2, 10))
    assert ds.account_balances["ACC-USD-01"] == Decimal("897.50")
    assert ds.account_balances["ACC-EUR-01"] == Decimal("450.00")
    assert ds.account_balances["ACC-MYR-01"] == Decimal("850.00")
    assert analyze_spending(ds)["currencies"]["USD"]["totals"]["personal_net_spend"] == "2.50"
    assert verify_all_canonical_records(paths, reg)["ok"]


# ===========================================================================
# CASE 2 — MONEY IN TRANSIT VIA A MIXED-USE ACCOUNT
# ===========================================================================


def test_case2_money_in_transit_mixed_use_account_and_attribution(tmp_path: Path):
    """Deposit cash via mixed-use intermediary (owner's 300 MYR only; intermediary 5000 MYR excluded),
    partial + final arrivals, historical cutoff check, duplicate receipt rejection, and debt settlement
    routed through same intermediary requiring confirmed economic attribution.
    """
    paths, reg, cat = _setup_synthetic_ledger(
        tmp_path,
        [
            {"account_id": "ACC-CASH-01", "institution": "Physical Cash", "account_name": "Cash MYR", "display_name": "Cash Wallet MYR", "currency": "MYR", "account_type": "Physical Cash", "relative_folder": "Accounts/Physical_Cash/MYR"},
            {"account_id": "ACC-WALLET-01", "institution": "SynthWallet", "account_name": "Main MYR", "display_name": "Owner E-Wallet MYR", "currency": "MYR", "account_type": "E-Wallet", "relative_folder": "Accounts/SynthWallet/Main_MYR"},
        ],
    )
    ev_src = tmp_path / "ev_c2"

    # Guardrail 1: trying to record intermediary's unowned 5000 MYR balance as transit when only 300 MYR was sent fails
    bad_transit = {
        "account_id": "ACC-CASH-01", "transaction_type": "money_in_transit_sent", "flow_direction": "outgoing",
        "title": "Bad Intermediary Balance Attempt", "summary_description": "Should reject 5000 MYR obligation",
        "primary_category": "Transfers", "primary_subcategory": "Money in Transit",
        "local_date": "2026-02-01", "local_time": "09:00:00", "country": "Testland",
        "income_cycle": "Cycle 1 - 1 Feb 2026", "opening_balance": "1000.00", "verified_total": "300.00",
        "items": [{"description": "Cash deposited to intermediary", "category": "Transfers", "subcategory": "Money in Transit", "final_price": "300.00", "tax_mode": "not_applicable", "tax_amount": "0.00"}],
        "obligations": [{"obligation_type": "money_in_transit", "counterparty": "Mixed-Use Intermediary", "currency": "MYR", "original_amount": "5000.00"}],
    }
    tx_bt, _, _, _, opts_bt = tx_module.build_transaction_from_payload(paths, reg, bad_transit)
    prev_bt = build_accounting_preview(paths, reg, cat, tx_bt, opening_balance_if_uninitialized=opts_bt["opening_balance"])
    assert not prev_bt["validation"]["ok"]
    assert any("must match verified amount sent" in e for e in prev_bt["validation"]["errors"])

    # Event 1 (Tx 01): Owner deposits 300.00 MYR cash into mixed-use intermediary account
    r1 = _cli_preview_prepare_approve_commit(
        tmp_path,
        {
            "account_id": "ACC-CASH-01", "transaction_type": "money_in_transit_sent", "flow_direction": "outgoing",
            "title": "Cash Deposit into Mixed-Use Intermediary", "summary_description": "300 MYR owner funds in transit",
            "primary_category": "Transfers", "primary_subcategory": "Money in Transit",
            "local_date": "2026-02-01", "local_time": "09:00:00", "country": "Testland",
            "income_cycle": "Cycle 1 - 1 Feb 2026", "opening_balance": "1000.00", "verified_total": "300.00",
            "bank_recipient_name": "Intermediary Holder", "attribution_confirmed": True,
            "items": [{"description": "Owner cash handed to mixed-use intermediary", "category": "Transfers", "subcategory": "Money in Transit", "pre_tax_price": "300.00", "tax_amount": "0.00", "tax_mode": "not_applicable", "final_price": "300.00"}],
            "obligations": [{"obligation_type": "money_in_transit", "counterparty": "Mixed-Use Intermediary", "currency": "MYR", "original_amount": "300.00"}],
            "evidence_files": [{"path": str(_make_evidence_png(ev_src / "c2_dep.png", "Cash Deposit 300 MYR")), "evidence_type": "Receipt"}],
        },
        "c2_dep",
    )
    assert r1["transaction_id"] == "01"

    # Event 2 (Tx 02): Partial arrival 120.00 MYR to Owner E-Wallet
    p_arr1_img = _make_evidence_png(ev_src / "c2_arr1.png", "Partial Arrival 120 MYR", (230, 250, 235))
    r2 = _cli_preview_prepare_approve_commit(
        tmp_path,
        {
            "account_id": "ACC-WALLET-01", "transaction_type": "money_in_transit_received", "flow_direction": "incoming",
            "title": "Money in Transit Partial Arrival", "summary_description": "120 MYR arrived from intermediary",
            "primary_category": "Transfers", "primary_subcategory": "Money in Transit",
            "local_date": "2026-02-03", "local_time": "11:30:00", "country": "Testland",
            "income_cycle": "Cycle 1 - 1 Feb 2026", "opening_balance": "200.00", "verified_total": "120.00",
            "related_transaction_ids": ["01"],
            "items": [{"description": "Partial arrival from intermediary", "category": "Transfers", "subcategory": "Money in Transit", "pre_tax_price": "120.00", "tax_amount": "0.00", "tax_mode": "not_applicable", "final_price": "120.00"}],
            "settlement_targets": [{"original_tx_id": "01", "obligation_id": "OB-01-01", "amount": "120.00"}],
            "evidence_files": [{"path": str(p_arr1_img), "evidence_type": "BankScreenshot"}],
        },
        "c2_arr1",
    )
    assert r2["transaction_id"] == "02"

    # Duplicate receipt evidence rejected
    dup_arr = {
        "account_id": "ACC-WALLET-01", "transaction_type": "money_in_transit_received", "flow_direction": "incoming",
        "title": "Duplicate Arrival Receipt", "primary_category": "Transfers", "primary_subcategory": "Money in Transit",
        "local_date": "2026-02-04", "local_time": "12:00:00", "country": "Testland",
        "income_cycle": "Cycle 1 - 1 Feb 2026", "verified_total": "120.00", "related_transaction_ids": ["01"],
        "items": [{"description": "Duplicate", "category": "Transfers", "subcategory": "Money in Transit", "final_price": "120.00", "tax_mode": "not_applicable", "tax_amount": "0.00"}],
        "settlement_targets": [{"original_tx_id": "01", "obligation_id": "OB-01-01", "amount": "120.00"}],
        "evidence_files": [{"path": str(p_arr1_img), "evidence_type": "BankScreenshot"}],
    }
    tx_da, ev_da, _, st_da, _ = tx_module.build_transaction_from_payload(paths, reg, dup_arr)
    prev_da = build_accounting_preview(paths, reg, cat, tx_da, ev_da, settlement_targets=st_da)
    assert not prev_da["validation"]["ok"]
    assert any("Duplicate evidence" in e for e in prev_da["validation"]["errors"])

    # Event 3 (Tx 03): Remaining arrival 180.00 MYR
    r3 = _cli_preview_prepare_approve_commit(
        tmp_path,
        {
            "account_id": "ACC-WALLET-01", "transaction_type": "money_in_transit_received", "flow_direction": "incoming",
            "title": "Money in Transit Final Arrival", "summary_description": "Remaining 180 MYR arrived from intermediary",
            "primary_category": "Transfers", "primary_subcategory": "Money in Transit",
            "local_date": "2026-02-05", "local_time": "16:00:00", "country": "Testland",
            "income_cycle": "Cycle 1 - 1 Feb 2026", "verified_total": "180.00",
            "related_transaction_ids": ["01"],
            "items": [{"description": "Final arrival from intermediary", "category": "Transfers", "subcategory": "Money in Transit", "pre_tax_price": "180.00", "tax_amount": "0.00", "tax_mode": "not_applicable", "final_price": "180.00"}],
            "settlement_targets": [{"original_tx_id": "01", "obligation_id": "OB-01-01", "amount": "180.00"}],
            "evidence_files": [{"path": str(_make_evidence_png(ev_src / "c2_arr2.png", "Final Arrival 180 MYR", (215, 245, 225))), "evidence_type": "BankScreenshot"}],
        },
        "c2_arr2",
    )
    assert r3["transaction_id"] == "03"

    # Historical cutoff check at 2026-02-02 (BEFORE either arrival): full 300 MYR still in transit!
    ds_mid = load_intelligence_dataset(paths, reg, as_of_date=date(2026, 2, 2))
    db_mid = analyze_debts(ds_mid)
    assert db_mid["currencies"]["MYR"]["summary"]["owed_to_owner_open"] == "300.00"
    assert db_mid["currencies"]["MYR"]["by_category"]["money_in_transit"]["remaining_total"] == "300.00"
    assert forecast_financial_position(ds_mid)["currencies"]["MYR"]["runway_summary"]["current_spendable_cash_including_savings"] == "900.00"

    # Event 4 (Tx 04): Debt owed to Person B (150 MYR dinner paid by Person B)
    r4 = _cli_preview_prepare_approve_commit(
        tmp_path,
        {
            "account_id": "ACC-WALLET-01", "transaction_type": "shared_payment_friend_paid", "flow_direction": "non_monetary",
            "title": "Dinner Paid by Person B", "summary_description": "Person B paid 150 MYR dinner on owner behalf",
            "primary_category": "Dining", "primary_subcategory": "Restaurants",
            "local_date": "2026-02-06", "local_time": "20:00:00", "country": "Testland",
            "income_cycle": "Cycle 1 - 1 Feb 2026", "verified_total": "150.00",
            "items": [{"description": "Group dinner owner share", "category": "Dining", "subcategory": "Restaurants", "pre_tax_price": "150.00", "tax_amount": "0.00", "tax_mode": "exempt", "final_price": "150.00"}],
            "obligations": [{"obligation_type": "payable_shared", "counterparty": "Person B", "currency": "MYR", "original_amount": "150.00"}],
            "evidence_files": [{"path": str(_make_evidence_png(ev_src / "c2_dinner.png", "Dinner Receipt 150 MYR", (255, 240, 220))), "evidence_type": "Receipt"}],
        },
        "c2_debt",
    )
    assert r4["transaction_id"] == "04"

    # OCR displayed bank recipient warning check
    ocr_check = parse_evidence_text(
        OCRRawResult(
            engine="PP-OCR",
            source_path=ev_src / "repay.png",
            success=True,
            raw_text="Transfer Successful\nRecipient Name: Intermediary Holder\nAmount: MYR 150.00\n2026-02-07 10:00:00",
        )
    )
    assert ocr_check.displayed_recipient_name == "Intermediary Holder"
    assert any("insufficient attribution" in w.lower() for w in ocr_check.warnings)

    # Event 5 (Tx 05): Debt repayment to Person B routed through intermediary account
    repay_base: Dict[str, Any] = {
        "account_id": "ACC-WALLET-01", "transaction_type": "shared_payment_repayment_paid", "flow_direction": "outgoing",
        "title": "Repay Person B via Intermediary", "summary_description": "150 MYR debt settlement routed via intermediary",
        "primary_category": "Shared Payments", "primary_subcategory": "Settlement",
        "local_date": "2026-02-07", "local_time": "10:00:00", "country": "Testland",
        "income_cycle": "Cycle 1 - 1 Feb 2026", "verified_total": "150.00",
        "bank_recipient_name": "Intermediary Holder", "attribution_confirmed": False,
        "related_transaction_ids": ["04"],
        "items": [{"description": "Debt repayment to Person B (routed via intermediary)", "category": "Shared Payments", "subcategory": "Settlement", "pre_tax_price": "150.00", "tax_amount": "0.00", "tax_mode": "not_applicable", "final_price": "150.00"}],
        "settlement_targets": [{"original_tx_id": "04", "obligation_id": "OB-04-01", "amount": "150.00"}],
        "evidence_files": [{"path": str(_make_evidence_png(ev_src / "c2_repay.png", "Repay 150 MYR Recipient: Intermediary Holder", (235, 235, 255))), "evidence_type": "BankScreenshot"}],
    }
    # Rejected without explicit attribution_confirmed=True
    tx_unc, ev_unc, _, st_unc, _ = tx_module.build_transaction_from_payload(paths, reg, repay_base)
    prev_unc = build_accounting_preview(paths, reg, cat, tx_unc, ev_unc, settlement_targets=st_unc)
    assert not prev_unc["validation"]["ok"]
    assert any("insufficient attribution" in e.lower() for e in prev_unc["validation"]["errors"])

    # Confirmed attribution commits cleanly as debt settlement!
    repay_confirmed = dict(repay_base, attribution_confirmed=True)
    r5 = _cli_preview_prepare_approve_commit(tmp_path, repay_confirmed, "c2_repay")
    assert r5["transaction_id"] == "05"

    # Hand-calculated final verification
    ds_end = load_intelligence_dataset(paths, reg, as_of_date=date(2026, 2, 10))
    assert ds_end.account_balances["ACC-CASH-01"] == Decimal("700.00")
    assert ds_end.account_balances["ACC-WALLET-01"] == Decimal("350.00")  # 200 + 120 + 180 - 150
    sp_end = analyze_spending(ds_end)
    assert sp_end["currencies"]["MYR"]["totals"]["personal_net_spend"] == "150.00"  # Dinner only!
    assert sp_end["currencies"]["MYR"]["totals"]["verified_income_total"] == "0.00"
    db_end = analyze_debts(ds_end)
    assert db_end["currencies"]["MYR"]["summary"]["owed_to_owner_open"] == "0.00"
    assert db_end["currencies"]["MYR"]["summary"]["owner_owes_open"] == "0.00"
    # Intermediary's 5000 MYR balance is NEVER included in owner's spendable cash (700 + 350 = 1050)
    assert forecast_financial_position(ds_end)["currencies"]["MYR"]["runway_summary"]["current_spendable_cash_including_savings"] == "1050.00"
    v_all = verify_all_canonical_records(paths, reg)
    assert v_all["ok"] and v_all["transactions_verified"] == 5


def test_case2_money_in_transit_manual_interactive_path(tmp_path: Path, monkeypatch: pytest.MonkeyPatch):
    """Exercise manual interactive menus ([3][6] Sent & [2][13] Received) for money in transit."""
    paths, reg, cat = _setup_synthetic_ledger(
        tmp_path,
        [
            {"account_id": "ACC-CASH-01", "institution": "Physical Cash", "account_name": "Cash MYR", "display_name": "Cash Wallet MYR", "currency": "MYR", "account_type": "Physical Cash", "relative_folder": "Accounts/Physical_Cash/MYR"},
            {"account_id": "ACC-WALLET-01", "institution": "SynthWallet", "account_name": "Main MYR", "display_name": "Owner E-Wallet MYR", "currency": "MYR", "account_type": "E-Wallet", "relative_folder": "Accounts/SynthWallet/Main_MYR"},
        ],
    )
    cash_acc = reg.get_account("ACC-CASH-01")
    wal_acc = reg.get_account("ACC-WALLET-01")
    assert cash_acc and wal_acc

    # 1. Manual money_in_transit_sent (Stage 4: [3] -> [6])
    r1 = _drive_interactive_record(
        monkeypatch, paths, reg, cat, cash_acc,
        [
            "3", "6",                      # Transfer -> Money in Transit Sent (Z-Raw empty -> no attach prompt)
            "2026-02-01", "09:00:00",
            "Testland", "", "", "", "", "", "",
            "Cash via Intermediary", "Cash via Intermediary", "Cycle 1 - 1 Feb 2026",
            "500.00",                      # Opening balance
            "Mixed-Use Intermediary", "200.00",  # Intermediary party & owner's verified amount
            "1",                           # Stage 6/7: Continue
        ],
    )
    assert r1 and r1["ok"] and r1["transaction_id"] == "01"

    # 2. Manual money_in_transit_received (Stage 4: [2] -> [13])
    r2 = _drive_interactive_record(
        monkeypatch, paths, reg, cat, wal_acc,
        [
            "2", "13",                     # Incoming -> Money in Transit Received
            "2026-02-02", "11:00:00",
            "Testland", "", "", "", "", "", "",
            "Arrival from Intermediary", "Arrival from Intermediary", "Cycle 1 - 1 Feb 2026",
            "100.00",                      # Wallet opening balance
            "1", "200.00", "",             # Select OB-01-01, amount 200.00, optional note blank
            "200.00",                      # Confirm arrived amount
            "1",                           # Stage 6/7: Continue
        ],
    )
    assert r2 and r2["ok"] and r2["transaction_id"] == "02"
    ds = load_intelligence_dataset(paths, reg, as_of_date=date(2026, 2, 10))
    assert ds.account_balances["ACC-CASH-01"] == Decimal("300.00")
    assert ds.account_balances["ACC-WALLET-01"] == Decimal("300.00")
    assert analyze_debts(ds)["currencies"]["MYR"]["summary"]["owed_to_owner_open"] == "0.00"
    assert verify_all_canonical_records(paths, reg)["ok"]


# ===========================================================================
# CASE 3 — ONE DEBIT WITH RENT AND A REFUNDABLE DEPOSIT
# ===========================================================================


def test_case3_rent_and_refundable_deposit_cli_and_manual(tmp_path: Path, monkeypatch: pytest.MonkeyPatch):
    """Single bank debit containing rent (1000) + refundable deposit (500), followed by partial
    return (350) and forfeiture (150), plus manual interactive auto-obligation test.
    """
    paths, reg, cat = _setup_synthetic_ledger(
        tmp_path,
        [{"account_id": "ACC-BANK-01", "institution": "SynthBank", "account_name": "Checking", "display_name": "Checking USD", "currency": "USD", "account_type": "Bank", "relative_folder": "Accounts/SynthBank/Checking"}],
    )
    ev_src = tmp_path / "ev_c3"

    # Guard: Deposit Paid item without deposit_recoverable obligation MUST be rejected
    missing_ob_payload = {
        "account_id": "ACC-BANK-01", "transaction_type": "purchase", "flow_direction": "outgoing",
        "title": "Rent + Deposit (Missing Obligation)", "primary_category": "Housing", "primary_subcategory": "Rent",
        "local_date": "2026-02-01", "local_time": "09:00:00", "country": "Testland",
        "income_cycle": "Cycle 1 - 1 Feb 2026", "opening_balance": "3000.00", "verified_total": "1500.00",
        "items": [
            {"description": "Monthly Rent", "category": "Housing", "subcategory": "Rent", "final_price": "1000.00", "tax_mode": "not_applicable", "tax_amount": "0.00"},
            {"description": "Security Deposit", "category": "Refundable Deposits", "subcategory": "Deposit Paid", "final_price": "500.00", "tax_mode": "not_applicable", "tax_amount": "0.00"},
        ],
    }
    tx_m, _, _, _, opts_m = tx_module.build_transaction_from_payload(paths, reg, missing_ob_payload)
    prev_m = build_accounting_preview(paths, reg, cat, tx_m, opening_balance_if_uninitialized=opts_m["opening_balance"])
    assert not prev_m["validation"]["ok"]
    assert any("deposit_recoverable" in e for e in prev_m["validation"]["errors"])

    # Event 1 (Tx 01): Single debit 1500.00 = 1000.00 Rent + 500.00 Refundable Deposit
    r1 = _cli_preview_prepare_approve_commit(
        tmp_path,
        {
            **missing_ob_payload,
            "title": "Apartment Rent + Refundable Deposit",
            "summary_description": "Single bank debit covering Feb rent and security deposit",
            "obligations": [{"obligation_type": "deposit_recoverable", "counterparty": "Synthetic Landlord", "currency": "USD", "original_amount": "500.00"}],
            "evidence_files": [{"path": str(_make_evidence_png(ev_src / "c3_debit.png", "Bank Debit 1500 = Rent 1000 + Deposit 500")), "evidence_type": "BankScreenshot"}],
        },
        "c3_debit",
    )
    assert r1["transaction_id"] == "01"

    ds1 = load_intelligence_dataset(paths, reg, as_of_date=date(2026, 2, 1))
    assert ds1.account_balances["ACC-BANK-01"] == Decimal("1500.00")  # Fell by full 1500!
    sp1 = analyze_spending(ds1)
    assert sp1["currencies"]["USD"]["totals"]["personal_net_spend"] == "1000.00"  # Rent ONLY!
    assert [(c["category"], c["personal_net_spend"]) for c in sp1["currencies"]["USD"]["by_category"]] == [("Housing", "1000.00")]
    db1 = analyze_debts(ds1)
    assert db1["currencies"]["USD"]["summary"]["owed_to_owner_open"] == "500.00"
    assert db1["currencies"]["USD"]["by_category"]["refundable_deposit_paid"]["remaining_total"] == "500.00"

    # Event 2 (Tx 02): Partial deposit return 350.00
    r2 = _cli_preview_prepare_approve_commit(
        tmp_path,
        {
            "account_id": "ACC-BANK-01", "transaction_type": "deposit_returned", "flow_direction": "incoming",
            "title": "Partial Deposit Return", "summary_description": "Landlord returned 350.00 of 500.00 deposit",
            "primary_category": "Refundable Deposits", "primary_subcategory": "Deposit Returned",
            "local_date": "2026-02-20", "local_time": "10:00:00", "country": "Testland",
            "income_cycle": "Cycle 1 - 1 Feb 2026", "verified_total": "350.00",
            "related_transaction_ids": ["01"],
            "items": [{"description": "Partial security deposit return", "category": "Refundable Deposits", "subcategory": "Deposit Returned", "pre_tax_price": "350.00", "tax_amount": "0.00", "tax_mode": "not_applicable", "final_price": "350.00"}],
            "settlement_targets": [{"original_tx_id": "01", "obligation_id": "OB-01-01", "amount": "350.00"}],
            "evidence_files": [{"path": str(_make_evidence_png(ev_src / "c3_ret.png", "Deposit Return 350 USD", (220, 250, 230))), "evidence_type": "BankScreenshot"}],
        },
        "c3_ret",
    )
    assert r2["transaction_id"] == "02"
    ds2 = load_intelligence_dataset(paths, reg, as_of_date=date(2026, 2, 20))
    assert ds2.account_balances["ACC-BANK-01"] == Decimal("1850.00")
    assert analyze_spending(ds2)["currencies"]["USD"]["totals"]["personal_net_spend"] == "1000.00"
    assert analyze_debts(ds2)["currencies"]["USD"]["summary"]["owed_to_owner_open"] == "150.00"

    # Event 3 (Tx 03): Forfeiture of remaining 150.00
    r3 = _cli_preview_prepare_approve_commit(
        tmp_path,
        {
            "account_id": "ACC-BANK-01", "transaction_type": "deposit_forfeited", "flow_direction": "non_monetary",
            "title": "Security Deposit Forfeiture", "summary_description": "150.00 withheld for maintenance deduction",
            "primary_category": "Refundable Deposits", "primary_subcategory": "Deposit Forfeited",
            "local_date": "2026-02-21", "local_time": "12:00:00", "country": "Testland",
            "income_cycle": "Cycle 1 - 1 Feb 2026", "verified_total": "150.00",
            "related_transaction_ids": ["01"],
            "items": [{"description": "Forfeited security deposit portion", "category": "Refundable Deposits", "subcategory": "Deposit Forfeited", "pre_tax_price": "150.00", "tax_amount": "0.00", "tax_mode": "not_applicable", "final_price": "150.00"}],
            "settlement_targets": [{"original_tx_id": "01", "obligation_id": "OB-01-01", "amount": "150.00", "is_forfeiture": True}],
            "evidence_files": [{"path": str(_make_evidence_png(ev_src / "c3_forf.png", "Deposit Forfeiture Notice 150 USD", (255, 230, 230))), "evidence_type": "AdditionalProof"}],
        },
        "c3_forf",
    )
    assert r3["transaction_id"] == "03"

    ds3 = load_intelligence_dataset(paths, reg, as_of_date=date(2026, 2, 25))
    assert ds3.account_balances["ACC-BANK-01"] == Decimal("1850.00")
    sp3 = analyze_spending(ds3)
    assert sp3["currencies"]["USD"]["totals"]["personal_net_spend"] == "1150.00"  # 1000 Rent + 150 Forfeited
    assert sp3["currencies"]["USD"]["totals"]["verified_income_total"] == "0.00"
    db3 = analyze_debts(ds3)
    assert db3["currencies"]["USD"]["summary"]["owed_to_owner_open"] == "0.00"
    assert db3["currencies"]["USD"]["summary"]["forfeited_total"] == "150.00"
    v_all = verify_all_canonical_records(paths, reg)
    assert v_all["ok"] and v_all["transactions_verified"] == 3

    # Manual interactive path: mixed purchase with Rent + Deposit Paid auto-creates deposit_recoverable!
    cat_names = [c.name for c in cat.categories]
    housing_idx = str(cat_names.index("Housing") + 1)
    rent_idx = str(cat.categories[cat_names.index("Housing")].subcategory_names.index("Rent") + 1)
    dep_idx = str(cat_names.index("Refundable Deposits") + 1)
    dep_paid_idx = str(cat.categories[cat_names.index("Refundable Deposits")].subcategory_names.index("Deposit Paid") + 1)
    acc = reg.get_account("ACC-BANK-01")
    assert acc is not None
    r4 = _drive_interactive_record(
        monkeypatch, paths, reg, cat, acc,
        [
            "1", "1", "1",                      # Outgoing -> Purchase -> Myself only
            "2026-02-22", "10:00:00",
            "Testland", "", "", "", "", "", "",
            "Next Month Rent + Deposit", "Next Month Rent + Deposit", "Cycle 1 - 1 Feb 2026",
            "n",                                # Not foreign currency
            "March Rent", housing_idx, rent_idx, "800.00", "4", "1", "y",
            "Key Deposit", dep_idx, dep_paid_idx, "100.00", "4", "1", "n",
            "", "", "", "", "900.00",           # Rec sub, rec tax, rec tot, bank ded, verified total
            "Landlord Two",                     # Auto-prompted Deposit Holder!
            "1",                                # Stage 6/7: Continue
        ],
    )
    assert r4 and r4["ok"] and r4["transaction_id"] == "04"
    ds4 = load_intelligence_dataset(paths, reg, as_of_date=date(2026, 2, 25))
    assert ds4.account_balances["ACC-BANK-01"] == Decimal("950.00")  # 1850 - 900
    assert analyze_spending(ds4)["currencies"]["USD"]["totals"]["personal_net_spend"] == "1950.00"  # 1150 + 800
    assert analyze_debts(ds4)["currencies"]["USD"]["summary"]["owed_to_owner_open"] == "100.00"
    assert verify_all_canonical_records(paths, reg)["ok"]


# ===========================================================================
# CASE 4 — PENDING REFUNDS, REVERSALS, AND TIME PRECISION
# ===========================================================================


def test_case4_pending_refunds_declined_and_time_precision(tmp_path: Path):
    """End-to-end test for pending vs posted partial refund (item-linked, leaving separate coupon
    spent), double-post guard, declined payment guard (workflow & Raw.py), date_only & time_range
    precision (approval, Excel, JSON, HTML, Master sorting, Excel authority, analytics), and
    cutoff-spanning date/timezone uncertainty holds.
    """
    paths, reg, cat = _setup_synthetic_ledger(
        tmp_path,
        [{"account_id": "ACC-BANK-01", "institution": "SynthBank", "account_name": "Checking", "display_name": "Checking USD", "currency": "USD", "account_type": "Bank", "relative_folder": "Accounts/SynthBank/Checking"}],
    )
    ev_src = tmp_path / "ev_c4"

    # Event 1 (Tx 01): Itemized purchase with verified local date & UNKNOWN exact time (date_only)
    r1 = _cli_preview_prepare_approve_commit(
        tmp_path,
        {
            "account_id": "ACC-BANK-01", "transaction_type": "purchase",
            "title": "Apparel Order", "summary_description": "Jacket + Socks order",
            "primary_category": "Clothing", "primary_subcategory": "Shirts",
            "local_date": "2026-02-01", "time_precision": "date_only",
            "country": "Testland", "merchant": "Synthetic Apparel",
            "income_cycle": "Cycle 1 - 1 Feb 2026", "opening_balance": "1000.00", "verified_total": "100.00",
            "items": [
                {"description": "Winter Jacket", "category": "Clothing", "subcategory": "Shirts", "final_price": "80.00", "tax_mode": "unknown"},
                {"description": "Wool Socks", "category": "Clothing", "subcategory": "Accessories", "final_price": "20.00", "tax_mode": "unknown"},
            ],
            "evidence_files": [{"path": str(_make_evidence_png(ev_src / "c4_order.png", "Apparel Order 100 USD")), "evidence_type": "Receipt"}],
        },
        "c4_order",
    )
    assert r1["transaction_id"] == "01"
    assert "TIMEUNKNOWN" in r1["html_proof"] and "TIMEUNKNOWN" in r1["json_record"]

    # Verify Excel cell C row 2 is genuinely blank, JSON has local_time=None, HTML shows "Time Unknown"
    acc = reg.get_account("ACC-BANK-01")
    assert acc is not None
    wb = openpyxl.load_workbook(paths.account_workbook(acc.relative_folder, 2026), data_only=False)
    assert wb.active.cell(12, 3).value is None
    wb.close()
    j1 = json.loads(paths.resolve_relative(r1["json_record"]).read_text(encoding="utf-8"))
    assert j1["timestamps"]["local_time"] is None and j1["timestamps"]["time_precision"] == "date_only"
    m1 = read_html_proof_manifest(paths.resolve_relative(r1["html_proof"]))
    assert m1["local_time"] is None and m1["time_precision"] == "date_only"
    assert "Time Unknown" in paths.resolve_relative(r1["html_proof"]).read_text(encoding="utf-8")

    # Event 2 (Tx 02): Separate coupon purchase on same day with TIME RANGE (14:00 - 16:30)
    r2 = _cli_preview_prepare_approve_commit(
        tmp_path,
        {
            "account_id": "ACC-BANK-01", "transaction_type": "purchase",
            "title": "Separate Promotional Coupon", "summary_description": "Promotional store coupon",
            "primary_category": "Entertainment", "primary_subcategory": "Events",
            "local_date": "2026-02-01", "time_precision": "time_range",
            "local_time_range_start": "14:00:00", "local_time_range_end": "16:30:00",
            "country": "Testland", "merchant": "Coupon Portal",
            "income_cycle": "Cycle 1 - 1 Feb 2026", "verified_total": "15.00",
            "items": [{"description": "Store Discount Coupon", "category": "Entertainment", "subcategory": "Events", "final_price": "15.00", "tax_mode": "exempt", "tax_amount": "0.00"}],
            "evidence_files": [{"path": str(_make_evidence_png(ev_src / "c4_coupon.png", "Coupon 15 USD", (250, 245, 220))), "evidence_type": "Receipt"}],
        },
        "c4_coupon",
    )
    assert r2["transaction_id"] == "02"
    assert "140000-163000" in r2["html_proof"]
    j2 = json.loads(paths.resolve_relative(r2["json_record"]).read_text(encoding="utf-8"))
    assert j2["timestamps"]["local_time"] is None and j2["timestamps"]["time_precision"] == "time_range"
    assert j2["timestamps"]["local_time_range_start"] == "14:00:00"
    assert j2["timestamps"]["local_time_range_end"] == "16:30:00"

    # Master sorting: time_range (02) stably before date_only (01); neither has a fabricated observed local_time
    m_recs, _ = parse_master_workbook(paths.master_workbook(2026), project_root=paths.root)
    assert [m["tx_id"] for m in m_recs] == ["02", "01"]
    assert m_recs[0]["local_time"] == "" and m_recs[0]["time_precision"] == "time_range"
    assert m_recs[1]["local_time"] == "" and m_recs[1]["time_precision"] == "date_only"

    # Excel authority check: delete derived JSONs, sync-master regenerates both precisions losslessly
    paths.resolve_relative(r1["json_record"]).unlink()
    paths.resolve_relative(r2["json_record"]).unlink()
    synchronize_master_workbook(paths, reg, 2026, regenerate_json_from_excel=True)
    assert read_transaction_json(paths.resolve_relative(r1["json_record"])).time_precision == "date_only"
    j2_reg = read_transaction_json(paths.resolve_relative(r2["json_record"]))
    assert j2_reg.time_precision == "time_range" and j2_reg.local_time is None
    assert (j2_reg.local_time_range_start, j2_reg.local_time_range_end) == (time(14, 0), time(16, 30))

    # Declined payment attempt: rejected at preview & Raw.py (zero posted movement, zero canonical ID consumed)
    decl_payload = {
        "account_id": "ACC-BANK-01", "transaction_type": "purchase", "title": "Declined Payment",
        "local_date": "2026-02-02", "local_time": "10:00:00", "country": "Testland",
        "income_cycle": "Cycle 1 - 1 Feb 2026", "payment_status": "declined", "verified_total": "50.00",
        "items": [{"description": "Attempted Charge", "category": "Dining", "subcategory": "Cafés", "final_price": "50.00", "tax_mode": "unknown"}],
    }
    tx_dec, _, _, _, _ = tx_module.build_transaction_from_payload(paths, reg, decl_payload)
    prev_dec = build_accounting_preview(paths, reg, cat, tx_dec)
    assert not prev_dec["validation"]["ok"] and prev_dec.get("declined_payment_rejected") is True

    zraw = paths.account_raw_dir(acc.relative_folder)
    raw_decl = _make_evidence_png(zraw / "declined.png", "PAYMENT DECLINED", (255, 220, 220))
    raw_cut = _make_evidence_png(zraw / "cutoff_uncertain.png", "Bank Transfer Near Cutoff", (220, 220, 255))

    def _mock_ocr(fp: Path) -> OCRRawResult:
        txt = (
            "Alert: Card ending 9999 PAYMENT DECLINED USD 50.00 on 2026-02-02 10:00:00"
            if fp.name == "declined.png"
            else "Transfer Successful\nBank Transfer USD 25.00\n2025-12-31 22:30:00 +00:00\nRef: CUT999"
        )
        return OCRRawResult(engine="PP-OCR", source_path=fp, success=True, raw_text=txt, lines=txt.splitlines())

    raw_res = raw_module.process_raw_folders(tmp_path, mock_ppocr=_mock_ocr)
    assert len(raw_res["renamed"]) == 0 and len(raw_res["pending_verification"]) == 2
    joined_reasons = " | ".join(x["reason"].lower() for x in raw_res["pending_verification"])
    assert "declined" in joined_reasons and "cutoff" in joined_reasons
    assert reg.peek_next_transaction_id() == "03"
    raw_decl.unlink()
    raw_cut.unlink()
    (zraw / ".raw_metadata.json").unlink(missing_ok=True)

    # Cutoff-spanning uncertainty in workflow_engine (date range AND bank_timestamp without local tz)
    for bad_cut in (
        {
            "account_id": "ACC-BANK-01", "transaction_type": "purchase", "title": "Cutoff Range",
            "local_date": "2026-01-01", "time_precision": "date_only",
            "local_date_range_start": "2025-12-31", "local_date_range_end": "2026-01-01",
            "country": "Testland", "income_cycle": "Cycle 1 - 1 Feb 2026", "verified_total": "10.00",
            "items": [{"description": "Item", "category": "Dining", "subcategory": "Cafés", "final_price": "10.00", "tax_mode": "unknown"}],
        },
        {
            "account_id": "ACC-BANK-01", "transaction_type": "purchase", "title": "Bank TS Cutoff",
            "local_date": "2026-01-01", "time_precision": "date_only",
            "bank_timestamp": "2025-12-31T22:30:00+00:00", "bank_timezone": "UTC",
            "country": "Testland", "income_cycle": "Cycle 1 - 1 Feb 2026", "verified_total": "10.00",
            "items": [{"description": "Item", "category": "Dining", "subcategory": "Cafés", "final_price": "10.00", "tax_mode": "unknown"}],
        },
    ):
        tx_c, _, _, _, _ = tx_module.build_transaction_from_payload(paths, reg, bad_cut)
        prev_c = build_accounting_preview(paths, reg, cat, tx_c)
        assert not prev_c["validation"]["ok"]
        assert prev_c.get("pending_cutoff_review", {}).get("spans_canonical_cutoff") is True

    # Event 3 (Tx 03): Pending refund (non-monetary, 30.00 expected for 01.01 Winter Jacket)
    r3 = _cli_preview_prepare_approve_commit(
        tmp_path,
        {
            "account_id": "ACC-BANK-01", "transaction_type": "refund_pending",
            "title": "Pending Partial Refund - Winter Jacket",
            "summary_description": "Expected 30.00 partial refund for Winter Jacket (01.01)",
            "primary_category": "Refunds", "primary_subcategory": "Pending Refund",
            "local_date": "2026-02-03", "local_time": "11:00:00",
            "country": "Testland", "merchant": "Synthetic Apparel",
            "income_cycle": "Cycle 1 - 1 Feb 2026", "verified_total": "30.00",
            "related_transaction_ids": ["01"],
            "items": [{"description": "Pending refund for 01.01: Winter Jacket", "category": "Refunds", "subcategory": "Pending Refund", "final_price": "30.00", "tax_mode": "not_applicable", "tax_amount": "0.00", "note": "Original Tx 01 item 01.01"}],
            "obligations": [{"obligation_type": "refund_pending", "counterparty": "Synthetic Apparel", "currency": "USD", "original_amount": "30.00"}],
            "evidence_files": [{"path": str(_make_evidence_png(ev_src / "c4_pend.png", "Return Approved Refund Pending 30 USD", (245, 235, 255))), "evidence_type": "AdditionalProof"}],
        },
        "c4_pending_ref",
    )
    assert r3["transaction_id"] == "03"

    # Before posted refund: cash unchanged (885), spendable cash unchanged (885), spending unchanged (115), open pending_refund = 30
    ds_p = load_intelligence_dataset(paths, reg, as_of_date=date(2026, 2, 3))
    assert ds_p.account_balances["ACC-BANK-01"] == Decimal("885.00")
    assert forecast_financial_position(ds_p)["currencies"]["USD"]["runway_summary"]["current_spendable_cash_including_savings"] == "885.00"
    assert analyze_spending(ds_p)["currencies"]["USD"]["totals"]["personal_net_spend"] == "115.00"
    db_p = analyze_debts(ds_p)
    assert db_p["currencies"]["USD"]["summary"]["owed_to_owner_open"] == "30.00"
    assert db_p["currencies"]["USD"]["by_category"]["pending_refund"]["remaining_total"] == "30.00"

    # Event 4 (Tx 04): Verified partial refund posted ONCE (30.00 for item 01.01, settles OB-03-01)
    r4 = _cli_preview_prepare_approve_commit(
        tmp_path,
        {
            "account_id": "ACC-BANK-01", "transaction_type": "refund_partial",
            "title": "Partial Refund Posted - Winter Jacket",
            "summary_description": "Verified 30.00 refund credited for Winter Jacket (01.01)",
            "primary_category": "Refunds", "primary_subcategory": "Partial Refund",
            "local_date": "2026-02-05", "local_time": "15:20:00",
            "country": "Testland", "merchant": "Synthetic Apparel",
            "income_cycle": "Cycle 1 - 1 Feb 2026", "verified_total": "30.00",
            "related_transaction_ids": ["01", "03"],
            "settlement_targets": [{"original_tx_id": "03", "obligation_id": "OB-03-01", "amount": "30.00"}],
            "items": [{"description": "Refund for 01.01: Winter Jacket", "category": "Refunds", "subcategory": "Partial Refund", "final_price": "30.00", "tax_mode": "not_applicable", "tax_amount": "0.00", "note": "Original Tx 01 item 01.01"}],
            "evidence_files": [{"path": str(_make_evidence_png(ev_src / "c4_ref_post.png", "Refund Credited 30 USD", (220, 255, 225))), "evidence_type": "BankScreenshot"}],
        },
        "c4_posted_ref",
    )
    assert r4["transaction_id"] == "04"

    # Double-posting the settled refund MUST fail
    dup_ref = {
        "account_id": "ACC-BANK-01", "transaction_type": "refund_partial", "title": "Second Post Attempt",
        "primary_category": "Refunds", "primary_subcategory": "Partial Refund",
        "local_date": "2026-02-06", "local_time": "09:00:00", "country": "Testland",
        "income_cycle": "Cycle 1 - 1 Feb 2026", "verified_total": "30.00",
        "related_transaction_ids": ["01", "03"],
        "settlement_targets": [{"original_tx_id": "03", "obligation_id": "OB-03-01", "amount": "30.00"}],
        "items": [{"description": "Refund", "category": "Refunds", "subcategory": "Partial Refund", "final_price": "30.00", "tax_mode": "not_applicable", "tax_amount": "0.00"}],
    }
    tx_dr, _, _, st_dr, _ = tx_module.build_transaction_from_payload(paths, reg, dup_ref)
    assert not build_accounting_preview(paths, reg, cat, tx_dr, settlement_targets=st_dr)["validation"]["ok"]

    # Hand-calculated final verification: balance 915.00, spending 85.00 (Shirts 50, Accessories 20, Coupon 15), open obs 0.00
    ds_f = load_intelligence_dataset(paths, reg, as_of_date=date(2026, 2, 10))
    assert ds_f.account_balances["ACC-BANK-01"] == Decimal("915.00")
    sp_f = analyze_spending(ds_f)["currencies"]["USD"]
    assert sp_f["totals"]["personal_net_spend"] == "85.00"
    cats = {c["category"]: c for c in sp_f["by_category"]}
    subs = {s["subcategory"]: s["personal_net_spend"] for s in cats["Clothing"]["subcategories"]}
    assert subs["Shirts"] == "50.00"
    assert subs["Accessories"] == "20.00"
    assert cats["Entertainment"]["personal_net_spend"] == "15.00"  # Separate coupon remains 100% spent!
    assert analyze_debts(ds_f)["currencies"]["USD"]["summary"]["owed_to_owner_open"] == "0.00"

    # Full 10-feature intelligence report must never expose internal ordering clock (23:59:59)
    full_rep = generate_full_intelligence_report(ds_f)
    assert "23:59:59" not in json.dumps(full_rep)
    v_all = verify_all_canonical_records(paths, reg)
    assert v_all["ok"] and v_all["transactions_verified"] == 4


def test_case4_manual_interactive_time_precision_and_pending_refund(tmp_path: Path, monkeypatch: pytest.MonkeyPatch):
    """Exercise manual interactive entry for date_only ('unknown'), time_range ('14:00-16:30'),
    pending refund ([4][4]), and posted refund settling the pending obligation ([2][12]).
    """
    paths, reg, cat = _setup_synthetic_ledger(
        tmp_path,
        [{"account_id": "ACC-BANK-01", "institution": "SynthBank", "account_name": "Checking", "display_name": "Checking USD", "currency": "USD", "account_type": "Bank", "relative_folder": "Accounts/SynthBank/Checking"}],
    )
    acc = reg.get_account("ACC-BANK-01")
    assert acc is not None
    cat_names = [c.name for c in cat.categories]
    cloth_idx = str(cat_names.index("Clothing") + 1)
    shirt_idx = str(cat.categories[cat_names.index("Clothing")].subcategory_names.index("Shirts") + 1)

    # 1. Manual purchase with 'unknown' exact time (date_only)
    r1 = _drive_interactive_record(
        monkeypatch, paths, reg, cat, acc,
        [
            "1", "1", "1",
            "2026-02-01", "unknown",
            "Testland", "", "", "", "", "", "",
            "Manual Apparel", "Manual Apparel", "Cycle 1 - 1 Feb 2026",
            "500.00", "n",
            "Jacket", cloth_idx, shirt_idx, "80.00", "3", "1", "n",
            "", "", "", "", "80.00",
            "1",
        ],
    )
    assert r1 and r1["ok"] and r1["transaction_id"] == "01"
    assert "TIMEUNKNOWN" in r1["json_record"]

    # 2. Manual pending refund ([4][4]) with time_range '14:00-16:30' linked to Tx 01 item 1
    r2 = _drive_interactive_record(
        monkeypatch, paths, reg, cat, acc,
        [
            "4", "4",                      # Non-Monetary -> Pending Refund
            "2026-02-02", "14:00-16:30",   # Time range
            "Testland", "", "", "", "", "", "",
            "Pending Jacket Refund", "Pending Jacket Refund", "Cycle 1 - 1 Feb 2026",
            "1", "1", "30.00",             # Select Tx 01, select item 1 (01.01), expected 30.00
            "Synthetic Apparel",           # Merchant / Refund issuer
            "1",                           # Stage 6/7: Continue
        ],
    )
    assert r2 and r2["ok"] and r2["transaction_id"] == "02"
    assert "140000-163000" in r2["json_record"]

    # 3. Manual posted partial refund ([2][12]) settling open pending refund OB-02-01
    r3 = _drive_interactive_record(
        monkeypatch, paths, reg, cat, acc,
        [
            "2", "12",                     # Incoming -> Partial Refund
            "2026-02-04", "16:10:00",
            "Testland", "", "", "", "", "", "",
            "Posted Jacket Refund", "Posted Jacket Refund", "Cycle 1 - 1 Feb 2026",
            "1", "1", "30.00",             # Link original Tx 01, item 1 (01.01), 30.00
            "1", "30.00", "",              # Settle open OB-02-01 (30.00), optional note blank
            "1",                           # Stage 6/7: Continue
        ],
    )
    assert r3 and r3["ok"] and r3["transaction_id"] == "03"
    ds = load_intelligence_dataset(paths, reg, as_of_date=date(2026, 2, 10))
    assert ds.account_balances["ACC-BANK-01"] == Decimal("450.00")  # 500 - 80 + 30
    assert analyze_spending(ds)["currencies"]["USD"]["totals"]["personal_net_spend"] == "50.00"
    assert analyze_debts(ds)["currencies"]["USD"]["summary"]["owed_to_owner_open"] == "0.00"
    assert verify_all_canonical_records(paths, reg)["ok"]


# ===========================================================================
# CASE 5 — SHARED SHOPPING REGRESSION
# ===========================================================================


def test_case5_shared_shopping_basket_two_repayments_and_links(tmp_path: Path, monkeypatch: pytest.MonkeyPatch):
    """Replay an itemized basket containing owner-only, shared, and other-person items paid first
    by another person, settled in two repayments. Verify remaining payable after 1st, zero after
    2nd, spending == owner share (0 extra expense on repayments), one Tx ID per event, retained
    item + repayment links, and manual interactive repayment flow.
    """
    paths, reg, cat = _setup_synthetic_ledger(
        tmp_path,
        [{"account_id": "ACC-BANK-01", "institution": "SynthBank", "account_name": "Checking", "display_name": "Checking USD", "currency": "USD", "account_type": "Bank", "relative_folder": "Accounts/SynthBank/Checking"}],
    )
    ev_src = tmp_path / "ev_c5"

    # Event 1 (Tx 01): Itemized basket paid first by Companion A (total 75.00; owner share 35.00 = 20 owner-only + 15 half of 30 shared)
    r1 = _cli_preview_prepare_approve_commit(
        tmp_path,
        {
            "account_id": "ACC-BANK-01", "transaction_type": "shared_payment_friend_paid", "flow_direction": "non_monetary",
            "title": "Shared Grocery Basket (Companion A Paid)",
            "summary_description": "Itemized basket: owner-only (20), shared (30 -> 15 each), companion-only (25)",
            "primary_category": "Basic Needs", "primary_subcategory": "Groceries",
            "local_date": "2026-02-01", "local_time": "18:30:00", "country": "Testland",
            "merchant": "Synthetic Market", "income_cycle": "Cycle 1 - 1 Feb 2026",
            "opening_balance": "500.00", "verified_total": "75.00",
            "items": [
                {"description": "Organic Rice 2kg (Owner only)", "category": "Basic Needs", "subcategory": "Rice", "pre_tax_price": "20.00", "tax_amount": "0.00", "tax_mode": "exempt", "final_price": "20.00"},
                {"description": "Olive Oil 1L (Shared - Owner 50%)", "category": "Basic Needs", "subcategory": "Groceries", "pre_tax_price": "15.00", "tax_amount": "0.00", "tax_mode": "exempt", "final_price": "15.00"},
                {"description": "Olive Oil 1L (Shared - Companion A 50%)", "category": "Shared Payments", "subcategory": "Advance", "pre_tax_price": "15.00", "tax_amount": "0.00", "tax_mode": "exempt", "final_price": "15.00"},
                {"description": "Shampoo (Companion A only)", "category": "Shared Payments", "subcategory": "Advance", "pre_tax_price": "25.00", "tax_amount": "0.00", "tax_mode": "exempt", "final_price": "25.00"},
            ],
            "obligations": [{"obligation_type": "payable_shared", "counterparty": "Companion A", "currency": "USD", "original_amount": "35.00"}],
            "evidence_files": [{"path": str(_make_evidence_png(ev_src / "c5_basket.png", "Market Receipt 75 USD")), "evidence_type": "Receipt"}],
        },
        "c5_basket",
    )
    assert r1["transaction_id"] == "01"

    ds1 = load_intelligence_dataset(paths, reg, as_of_date=date(2026, 2, 1))
    assert ds1.account_balances["ACC-BANK-01"] == Decimal("500.00")  # Friend paid first; no cash outflow yet
    assert analyze_spending(ds1)["currencies"]["USD"]["totals"]["personal_net_spend"] == "35.00"
    assert analyze_debts(ds1)["currencies"]["USD"]["summary"]["owner_owes_open"] == "35.00"

    # Event 2 (Tx 02): 1st repayment of 20.00 USD via CLI
    r2 = _cli_preview_prepare_approve_commit(
        tmp_path,
        {
            "account_id": "ACC-BANK-01", "transaction_type": "shared_payment_repayment_paid", "flow_direction": "outgoing",
            "title": "Repayment 1 to Companion A", "summary_description": "First partial settlement (20 of 35)",
            "primary_category": "Shared Payments", "primary_subcategory": "Settlement",
            "local_date": "2026-02-04", "local_time": "10:00:00", "country": "Testland",
            "income_cycle": "Cycle 1 - 1 Feb 2026", "verified_total": "20.00",
            "related_transaction_ids": ["01"],
            "items": [{"description": "Partial repayment 1 for Tx 01 basket (01.01, 01.02)", "category": "Shared Payments", "subcategory": "Settlement", "pre_tax_price": "20.00", "tax_amount": "0.00", "tax_mode": "not_applicable", "final_price": "20.00", "note": "Original Tx 01 items 01.01, 01.02"}],
            "settlement_targets": [{"original_tx_id": "01", "obligation_id": "OB-01-01", "amount": "20.00"}],
            "evidence_files": [{"path": str(_make_evidence_png(ev_src / "c5_rep1.png", "Transfer 20 USD to Companion A", (225, 240, 255))), "evidence_type": "BankScreenshot"}],
        },
        "c5_rep1",
    )
    assert r2["transaction_id"] == "02"

    # After 1st repayment: only 15.00 remaining owed; spending still 35.00 (no extra expense!)
    ds2 = load_intelligence_dataset(paths, reg, as_of_date=date(2026, 2, 4))
    assert ds2.account_balances["ACC-BANK-01"] == Decimal("480.00")
    assert analyze_debts(ds2)["currencies"]["USD"]["summary"]["owner_owes_open"] == "15.00"
    assert analyze_spending(ds2)["currencies"]["USD"]["totals"]["personal_net_spend"] == "35.00"

    # Event 3 (Tx 03): 2nd repayment of 15.00 USD via MANUAL INTERACTIVE PATH!
    acc = reg.get_account("ACC-BANK-01")
    assert acc is not None
    _make_evidence_png(paths.account_raw_dir(acc.relative_folder) / "c5_rep2.png", "Transfer 15 USD to Companion A", (220, 250, 230))
    r3 = _drive_interactive_record(
        monkeypatch, paths, reg, cat, acc,
        [
            "1", "2", "6",                 # Outgoing -> Shared Payment -> I repaid a friend
            "y", "1", "3",                 # Attach Z-Raw file 1 as [3] BankScreenshot
            "2026-02-08", "12:00:00",
            "Testland", "", "", "", "", "", "",
            "Repayment 2 to Companion A", "Final repayment (15 of 35)", "Cycle 1 - 1 Feb 2026",
            "1", "15.00", "",              # Select OB-01-01 (15.00 remaining), settle 15.00, blank note
            "15.00",                       # Confirm repayment amount
            "1",                           # Stage 6/7: Continue
            "",                            # Stage 10: Press Enter to retain raw file
        ],
    )
    assert r3 and r3["ok"] and r3["transaction_id"] == "03"

    # Hand-calculated final verification: balance 465.00, payable 0.00, spending 35.00 (0 extra expense!)
    ds3 = load_intelligence_dataset(paths, reg, as_of_date=date(2026, 2, 10))
    assert ds3.account_balances["ACC-BANK-01"] == Decimal("465.00")  # 500 - 20 - 15
    assert analyze_debts(ds3)["currencies"]["USD"]["summary"]["owner_owes_open"] == "0.00"
    sp3 = analyze_spending(ds3)["currencies"]["USD"]
    assert sp3["totals"]["personal_net_spend"] == "35.00"
    cats = {c["category"]: c for c in sp3["by_category"]}
    bn_subs = {s["subcategory"]: s["personal_net_spend"] for s in cats["Basic Needs"]["subcategories"]}
    assert bn_subs["Rice"] == "20.00" and bn_subs["Groceries"] == "15.00"

    # Verify canonical Excel retains all 4 original items AND links to BOTH repayments (02 and 03)
    wb_txs, _ = parse_canonical_workbook(paths.account_workbook(acc.relative_folder, 2026), acc, project_root=paths.root)
    assert [t.transaction_id for t in wb_txs] == ["01", "02", "03"]
    tx01 = wb_txs[0]
    assert [it.item_id for it in tx01.items] == ["01.01", "01.02", "01.03", "01.04"]
    assert sorted(tx01.related_transaction_ids) == ["02", "03"]
    assert tx01.obligations[0].status == "RESOLVED"
    assert [s.settlement_tx_id for s in tx01.obligations[0].settlements] == ["02", "03"]
    assert [s.amount for s in tx01.obligations[0].settlements] == [Decimal("20.00"), Decimal("15.00")]
    assert all(t.html_proof_relative_path for t in wb_txs)

    v_all = verify_all_canonical_records(paths, reg)
    assert v_all["ok"] and v_all["transactions_verified"] == 3
