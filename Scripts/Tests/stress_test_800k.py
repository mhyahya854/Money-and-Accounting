"""Isolated multi-decade stress-test harness for Money and Accounting (Phase 5).

Exercises the ACTUAL canonical accounting architecture on N distinct synthetic
transactions (800,000 across 30 years: 2027-2056) completely isolated from
actual personal financial records:
  1. Year-by-year streaming deterministic generation + independent Decimal ground truth
  2. Real canonical individual account `.xlsx` workbooks with live Excel formulas
  3. Real Account Registry yearly reservation archiving & historical lookup
  4. Real canonical Excel full readback + Deterministic Decimal formula evaluation
  5. Real Master workbook synchronization (with global 800k duplicate-ID check) + derived cache check
  6. Representative real offline PP-OCR (isolated subprocess) + LibreOffice Calc recalculation + atomic rollback recovery
  7. All 10 Financial Intelligence features + JSON/HTML-SVG/Excel chart bundle export on ALL N transactions
  8. Exact independent Decimal financial reconciliation (0.00 discrepancy) + CPU/RAM/disk telemetry
"""

from __future__ import annotations

import argparse
import gc
import json
import os
import random
import shutil
import subprocess
import sys
import time as pytime
from collections import defaultdict
from concurrent.futures import ProcessPoolExecutor, as_completed
from datetime import date, time, timedelta
from decimal import Decimal
from pathlib import Path
from typing import Any, Dict, List, Optional, Sequence, Tuple

import openpyxl
import psutil

SCRIPTS_DIR = Path(__file__).resolve().parents[1]
TESTS_DIR = Path(__file__).resolve().parent
for _p in (SCRIPTS_DIR, TESTS_DIR):
    if str(_p) not in sys.path:
        sys.path.insert(0, str(_p))

from accounting_core.excel_engine import (
    atomic_save_workbook,
    create_blank_account_workbook,
    parse_canonical_workbook,
    rebuild_sheet_with_transactions,
    tx_record_to_canonical_occurrence,
    verify_workbook_block_formula_semantics,
)
from accounting_core.fast_xlsx import accelerate_workbook_styles, load_fast_canonical_workbook
from accounting_core.formula_eval import WorkbookFormulaEvaluator, validate_workbook_formulas
from accounting_core.html_proof import sha256_file
from accounting_core.intelligence import (
    TxEntry,
    analyze_debts,
    analyze_personal_inflation,
    analyze_savings_goals,
    analyze_spending,
    analyze_subscriptions,
    analyze_travel_expenditure,
    build_dataset_from_records,
    detect_anomalies,
    export_full_report_bundle,
    forecast_financial_position,
    forecast_spending,
    load_intelligence_config,
    recommend_budgets,
    save_intelligence_config,
)
from accounting_core.models import (
    AccountRecord,
    ObligationRecord,
    TransactionItem,
    TransactionRecord,
)
from accounting_core.money import ZERO, money_str, quantize_money
from accounting_core.numbering import format_canonical_tx_id
from accounting_core.paths import ProjectPaths
from accounting_core.recovery import (
    TemporaryRollbackSession,
    inspect_and_recover_interruption,
    load_derived_index_cache,
    save_derived_index_cache,
)
from accounting_core.registry import (
    AccountRegistry,
    _append_reservation_row,
    _create_reservation_archive_workbook,
)
from test_fixtures import create_seeded_test_registry
from accounting_core.sync_master import synchronize_master_workbook

REPO_ROOT = SCRIPTS_DIR.parent

_STAPLES = [
    ("faiza_basmati_rice", "Faiza Basmati Rice", "Faiza", "Basic Needs", "Rice", Decimal("5"), "kg", Decimal("32.00"), Decimal("28.00"), Decimal("1800.00")),
    ("dutch_lady_milk", "Dutch Lady Fresh Milk", "Dutch Lady", "Basic Needs", "Dairy", Decimal("1"), "L", Decimal("8.00"), Decimal("7.50"), Decimal("260.00")),
    ("olive_oil_pure", "Pure Olive Oil", "AlWazir", "Basic Needs", "Groceries", Decimal("500"), "ml", Decimal("24.00"), Decimal("22.00"), Decimal("1400.00")),
    ("farm_eggs_pack", "Fresh Farm Eggs", "FarmFresh", "Basic Needs", "Groceries", Decimal("12"), "pcs", Decimal("7.50"), Decimal("9.00"), Decimal("360.00")),
    ("arabica_coffee", "Arabica Coffee Beans", "RoastCo", "Basic Needs", "Groceries", Decimal("250"), "g", Decimal("19.00"), Decimal("21.00"), Decimal("1100.00")),
]

_DAILY_ITEMS = [
    ("Nasi Lemak Meal", "Dining", "Restaurants", "Kopitiam Express", Decimal("14.00"), Decimal("22.00"), Decimal("650.00")),
    ("Iced Latte", "Dining", "Cafés", "ZUS Coffee", Decimal("11.50"), Decimal("18.00"), Decimal("520.00")),
    ("Grab Ride", "Transportation", "Taxi", "Grab", Decimal("16.00"), Decimal("25.00"), Decimal("700.00")),
    ("Metro Pass Topup", "Transportation", "Public Transport", "RapidKL", Decimal("20.00"), Decimal("30.00"), Decimal("400.00")),
    ("Pharmacy Essentials", "Health", "Medicine", "Watsons", Decimal("28.00"), Decimal("40.00"), Decimal("950.00")),
    ("Haircut & Grooming", "Personal Care", "Grooming", "Barbershop", Decimal("25.00"), Decimal("35.00"), Decimal("600.00")),
    ("Technical Book", "Education", "Books", "Kinokuniya", Decimal("55.00"), Decimal("65.00"), Decimal("1800.00")),
    ("Casual Shirt", "Clothing", "Apparel", "Uniqlo", Decimal("79.00"), Decimal("95.00"), Decimal("2800.00")),
    ("USB-C Cable", "Technology", "Accessories", "Anker Store", Decimal("35.00"), Decimal("45.00"), Decimal("1500.00")),
    ("Cinema Ticket", "Entertainment", "Movies", "GSC Cinemas", Decimal("22.00"), Decimal("45.00"), Decimal("1200.00")),
]

_COUNTRY_INFO = {
    "Malaysia": ("MYR", "Asia/Kuala_Lumpur", "+08:00"),
    "Saudi Arabia": ("SAR", "Asia/Riyadh", "+03:00"),
    "Pakistan": ("PKR", "Asia/Karachi", "+05:00"),
}


def _ccy_price(base_myr: Decimal, base_sar: Decimal, base_pkr: Decimal, ccy: str) -> Decimal:
    if ccy == "MYR":
        return base_myr
    if ccy == "SAR":
        return base_sar
    return base_pkr


def _dir_size_bytes(path: Path) -> Tuple[int, int]:
    total_b = 0
    count = 0
    if not path.exists():
        return 0, 0
    for root, _, files in os.walk(path):
        for f in files:
            try:
                total_b += (Path(root) / f).stat().st_size
                count += 1
            except OSError:
                pass
    return total_b, count


def _rss_mb() -> float:
    return round(psutil.Process(os.getpid()).memory_info().rss / (1024 * 1024), 2)


def _write_account_year_workbook_worker(args: Tuple[Any, ...]) -> Dict[str, Any]:
    """Worker: write one canonical `(account, year)` `.xlsx` workbook via real excel_engine."""
    wb_path_str, year, acc_display, ccy, opening_bal_str, cycles_payload = args
    wb_path = Path(wb_path_str)
    wb_path.parent.mkdir(parents=True, exist_ok=True)
    t0 = pytime.perf_counter()

    wb = accelerate_workbook_styles(openpyxl.Workbook())
    default_ws = wb.active
    opening_bal = Decimal(opening_bal_str)
    prev_sheet: Optional[str] = None
    total_txs = 0

    for c_idx, (cycle_title, txs) in enumerate(cycles_payload):
        if not txs:
            continue
        ws_written = rebuild_sheet_with_transactions(
            wb=wb,
            year=year,
            cycle_title=cycle_title,
            account_display=acc_display,
            currency=ccy,
            transactions=txs,
            proof_hyperlinks={},
            opening_balance=opening_bal if c_idx == 0 else None,
            carry_from_sheet=prev_sheet if c_idx > 0 else None,
            is_master=False,
        )
        prev_sheet = ws_written.title
        total_txs += len(txs)

    if default_ws.title in wb.sheetnames and len(wb.sheetnames) > 1:
        del wb[default_ws.title]

    if total_txs == 0:
        wb.close()
        create_blank_account_workbook(wb_path, year, acc_display, ccy)
    else:
        atomic_save_workbook(wb, wb_path)
        wb.close()

    return {
        "wb_path": wb_path_str,
        "tx_count": total_txs,
        "elapsed_s": pytime.perf_counter() - t0,
        "size_bytes": wb_path.stat().st_size,
    }


def _write_reservation_archive_worker(args: Tuple[Any, ...]) -> Dict[str, Any]:
    """Worker: write one yearly reservation archive workbook via real registry helpers."""
    arch_path_str, year_key, rows, root_str = args
    arch_path = Path(arch_path_str)
    arch_path.parent.mkdir(parents=True, exist_ok=True)
    t0 = pytime.perf_counter()

    awb = _create_reservation_archive_workbook(f"GLOBAL TRANSACTION NUMBER RESERVATIONS ARCHIVE — {year_key}")
    try:
        nws = awb["Number Reservations"]
        next_r = 3
        for tx_id, acc_id, st, d_str, t_str, fp in rows:
            next_r = (
                _append_reservation_row(
                    nws, tx_id, acc_id, st,
                    local_date_str=d_str, local_time_str=t_str, source_fingerprint=fp,
                    original_filenames=[], row_idx=next_r,
                )
                + 1
            )
        atomic_save_workbook(awb, arch_path)
    finally:
        awb.close()

    nums = [int(r[0]) for r in rows]
    rel = Path(os.path.relpath(arch_path, root_str)).as_posix()
    return {
        "key": year_key,
        "meta": {
            "relative_path": rel,
            "sha256": sha256_file(arch_path),
            "row_count": len(rows),
            "min_tx_num": min(nums),
            "max_tx_num": max(nums),
            "retired_count": 0,
        },
        "elapsed_s": pytime.perf_counter() - t0,
    }


def _parse_account_year_workbook_worker(args: Tuple[Any, ...]) -> Dict[str, Any]:
    """Worker: parse, SHA-256 hash, & formula-evaluate one canonical `(account, year)` `.xlsx` workbook."""
    wb_path_str, acc_dict, year, root_str, check_semantics = args
    wb_path = Path(wb_path_str)
    acc = AccountRecord(**acc_dict)
    t0 = pytime.perf_counter()
    wb_sha = sha256_file(wb_path)
    wb_rel = Path(os.path.relpath(wb_path, root_str)).as_posix()
    wb = load_fast_canonical_workbook(wb_path, data_only=False)
    try:
        ev = WorkbookFormulaEvaluator(wb)
        f_res = ev.evaluate_all()
        preloaded = (wb, ev, f_res)
        lb: Dict[str, Any] = {}
        txs, _ = parse_canonical_workbook(
            wb_path,
            acc,
            project_root=Path(root_str),
            canonical_start_date=date(2026, 12, 21),
            _preloaded=preloaded,
            out_latest_balances=lb,
        )
        sem_errors: List[str] = []
        if check_semantics:
            sem = verify_workbook_block_formula_semantics(wb_path, is_master=False, _preloaded=preloaded)
            if not sem["ok"]:
                sem_errors = list(sem["errors"])
    finally:
        wb.close()

    occs = [tx_record_to_canonical_occurrence(tx, acc, year, wb_rel) for tx in txs]
    return {
        "account_id": acc.account_id,
        "year": year,
        "wb_path_str": wb_path_str,
        "wb_rel": wb_rel,
        "wb_sha": wb_sha,
        "occs": occs,
        "txs": txs,
        "formula_ok": f_res.ok,
        "formula_count": f_res.formula_count,
        "formula_errors": f_res.errors,
        "semantic_errors": sem_errors,
        "closing_balance": str(txs[-1].balance_after) if txs else None,
        "elapsed_s": pytime.perf_counter() - t0,
    }


def _init_stress_workspace(workdir: Path) -> Tuple[ProjectPaths, AccountRegistry, List[AccountRecord]]:
    if workdir.exists():
        shutil.rmtree(workdir)
    workdir.mkdir(parents=True, exist_ok=True)
    for sub in ("Master Records", "Scripts/Z-Temporary", "Scripts/Z-Approvals", "Accounts"):
        (workdir / sub).mkdir(parents=True, exist_ok=True)

    for md_name in (
        "Money and Accounting - Categories and Subcategories.md",
        "Money and Accounting - Rules.md",
    ):
        src_md = REPO_ROOT / md_name
        if src_md.exists():
            shutil.copy2(src_md, workdir / md_name)

    paths = ProjectPaths.discover(workdir)
    create_seeded_test_registry(paths.account_registry, canonical_start_date="2026-12-21", date_added="2026-12-21")
    registry = AccountRegistry(paths)
    accounts = registry.list_accounts(include_closed=True)
    for acc in accounts:
        paths.account_raw_dir(acc.relative_folder).mkdir(parents=True, exist_ok=True)
    return paths, registry, accounts


class _StreamingDatasetGenerator:
    """Year-by-year streaming generator keeping Stage 1+2 peak memory under ~200 MB even at 800,000 txs."""

    def __init__(
        self,
        total_tx_count: int,
        num_years: int,
        accounts: Sequence[AccountRecord],
        start_year: int = 2027,
        seed: int = 20261221,
    ) -> None:
        self.total_tx_count = total_tx_count
        self.num_years = num_years
        self.start_year = start_year
        self.rng = random.Random(seed)
        self.accounts = list(accounts)
        self.acc_by_id = {a.account_id: a for a in accounts}
        self.balances: Dict[str, Decimal] = {
            "A001": Decimal("5000.00"),   # D360 Daily (SAR)
            "A002": Decimal("1500.00"),   # D360 Subscriptions (SAR)
            "A003": Decimal("2500.00"),   # D360 Online Purchases (SAR)
            "A004": Decimal("3000.00"),   # Wise (MYR)
            "A005": Decimal("80000.00"),  # Wise (PKR)
            "A006": Decimal("6000.00"),   # Maybank (MYR)
            "A007": Decimal("800.00"),    # Touch 'n Go (MYR)
            "A008": Decimal("8000.00"),   # STC Bank (SAR)
            "A009": Decimal("1000.00"),   # Cash (SAR)
            "A010": Decimal("1200.00"),   # Cash (MYR)
            "A011": Decimal("80000.00"),  # Cash (PKR)
        }
        self.opening_balances = dict(self.balances)
        self.gt_personal_net: Dict[str, Decimal] = defaultdict(lambda: ZERO)
        self.gt_gross_outflow: Dict[str, Decimal] = defaultdict(lambda: ZERO)
        self.gt_income: Dict[str, Decimal] = defaultdict(lambda: ZERO)
        self.gt_transfers: Dict[str, Decimal] = defaultdict(lambda: ZERO)
        self.gt_loans: Dict[str, Decimal] = defaultdict(lambda: ZERO)
        self.gt_deposits_non_exp: Dict[str, Decimal] = defaultdict(lambda: ZERO)
        self.gt_reimb_non_exp: Dict[str, Decimal] = defaultdict(lambda: ZERO)
        self.gt_tx_type_counts: Dict[str, int] = defaultdict(int)
        self.gt_total_legs = 0
        self.gt_multi_leg_events = 0
        self.gt_multi_leg_legs = 0
        self.tx_counter = 0

        self.open_shared_obs: List[Tuple[str, str, str, Decimal, str]] = []
        self.open_loan_obs: List[Tuple[str, str, str, Decimal, str, str]] = []
        self.open_deposit_obs: List[Tuple[str, str, str, Decimal, str]] = []
        self.recent_refundable_purchases: Dict[str, List[Tuple[str, str, Decimal]]] = defaultdict(list)
        self.travel_periods: List[Dict[str, Any]] = []

        self.total_cycles = num_years * 12
        self.base_per_cycle = total_tx_count // self.total_cycles
        self.extra_cycles = total_tx_count % self.total_cycles

    def _next_id(self) -> str:
        self.tx_counter += 1
        return format_canonical_tx_id(self.tx_counter)

    def generate_year(
        self, year_idx: int
    ) -> Tuple[int, Dict[str, Dict[str, List[TransactionRecord]]], Dict[str, Decimal], List[Tuple[str, str, str, str, str, str]]]:
        """Generate all 12 cycles for `start_year + year_idx` and return year-local buckets."""
        yr = self.start_year + year_idx
        rng = self.rng
        acc_by_id = self.acc_by_id
        balances = self.balances
        by_acct_cycle: Dict[str, Dict[str, List[TransactionRecord]]] = defaultdict(lambda: defaultdict(list))
        acct_opening: Dict[str, Decimal] = {}
        year_reservations: List[Tuple[str, str, str, str, str, str]] = []

        def _record_leg(tx: TransactionRecord) -> None:
            if tx.account_id not in acct_opening:
                acct_opening[tx.account_id] = tx.balance_before
            by_acct_cycle[tx.account_id][tx.income_cycle].append(tx)
            self.gt_total_legs += 1

        def _record_res(tx_id: str, acc_id: str, d: date, t: time) -> None:
            year_reservations.append(
                (tx_id, acc_id, "COMMITTED", d.isoformat(), t.strftime("%H:%M:%S"), f"stress:{tx_id}")
            )

        infl_mult = (Decimal("1.03") ** year_idx).quantize(Decimal("0.0001"))

        for mo in range(1, 13):
            c_idx = year_idx * 12 + (mo - 1)
            cyc_title = f"Cycle {yr}-{mo:02d}"

            if mo == 5:
                phys_country = "Saudi Arabia"
            elif mo == 11:
                phys_country = "Pakistan"
            else:
                phys_country = "Malaysia"
            _, local_tz, utc_off = _COUNTRY_INFO[phys_country]

            d_first = date(yr, mo, 1)
            d_last = date(yr + (1 if mo == 12 else 0), (1 if mo == 12 else mo + 1), 1) - timedelta(days=1)
            self.travel_periods.append(
                {
                    "PeriodID": f"P-{yr}-{mo:02d}",
                    "Country": phys_country,
                    "City": "Riyadh" if phys_country == "Saudi Arabia" else ("Lahore" if phys_country == "Pakistan" else "Kuala Lumpur"),
                    "From": d_first.isoformat(),
                    "Until": d_last.isoformat(),
                    "Status": "Confirmed",
                }
            )

            n_this_cycle = self.base_per_cycle + (1 if c_idx < self.extra_cycles else 0)
            if n_this_cycle <= 0:
                continue
            used_in_cycle = 0

            def _mk_time(seq: int) -> time:
                mins = 8 * 60 + (seq * 7) % (14 * 60)
                return time(mins // 60, mins % 60, (seq * 13) % 60)

            # 1. Guaranteed monthly regular allowance income (MYR + SAR + PKR)
            for inc_i, (acc_id, base_inc, ccy) in enumerate(
                [("A006", Decimal("3500.00"), "MYR"), ("A001", Decimal("2200.00"), "SAR"), ("A011", Decimal("45000.00"), "PKR")]
            ):
                if used_in_cycle >= n_this_cycle:
                    break
                acc = acc_by_id[acc_id]
                amt = quantize_money(base_inc * infl_mult)
                tid = self._next_id()
                d = date(yr, mo, 1)
                tm = _mk_time(inc_i)
                bal_b = balances[acc_id]
                bal_a = quantize_money(bal_b + amt)
                balances[acc_id] = bal_a
                tx = TransactionRecord(
                    transaction_id=tid, account_id=acc_id, account_display_name=acc.display_name,
                    currency=ccy, transaction_type="income_regular_allowance", flow_direction="incoming",
                    title=f"Regular Allowance {yr}-{mo:02d}", summary_description=f"Monthly allowance ({ccy})",
                    primary_category="Income", primary_subcategory="Regular Allowance",
                    local_date=d, local_time=tm, country=phys_country, income_cycle=cyc_title,
                    local_timezone=local_tz, utc_offset=utc_off,
                    items=[TransactionItem("Regular Allowance", "Income", "Regular Allowance", amt, ZERO, amt, tax_mode="not_applicable")],
                    verified_total=amt, balance_before=bal_b, balance_after=bal_a,
                )
                _record_leg(tx)
                _record_res(tid, acc_id, d, tm)
                self.gt_income[ccy] = quantize_money(self.gt_income[ccy] + amt)
                self.gt_tx_type_counts["income_regular_allowance"] += 1
                used_in_cycle += 1

            # 2. Monthly subscriptions on A002 (D360 Subscriptions, SAR) & A006 (Maybank, MYR)
            sub_specs = [
                ("A002", "subscription_shared", "Netflix Family", "Entertainment", Decimal("60.00") + Decimal(year_idx // 5) * Decimal("6.00"), Decimal("30.00") + Decimal(year_idx // 5) * Decimal("3.00")),
                ("A002", "subscription_individual", "iCloud Storage", "Cloud Storage", Decimal("15.00") + Decimal(year_idx // 10) * Decimal("3.00"), ZERO),
                ("A006", "subscription_individual", "Spotify Student", "Entertainment", Decimal("16.00") + Decimal(year_idx // 8) * Decimal("2.00"), ZERO),
            ]
            for s_i, (acc_id, stype, merch, subcat, s_amt, sh_amt) in enumerate(sub_specs):
                if used_in_cycle >= n_this_cycle:
                    break
                acc = acc_by_id[acc_id]
                ccy = acc.currency
                tid = self._next_id()
                d = date(yr, mo, min(28, 3 + s_i))
                tm = _mk_time(10 + s_i)
                bal_b = balances[acc_id]
                bal_a = quantize_money(bal_b - s_amt)
                balances[acc_id] = bal_a
                obs: List[ObligationRecord] = []
                if sh_amt > ZERO:
                    ob_id = f"OB-{tid}-01"
                    due_d = (d + timedelta(days=10)).isoformat()
                    obs.append(ObligationRecord(ob_id, "subscription_shared", "Zaid", ccy, sh_amt, due_date=due_d))
                    if len(self.open_shared_obs) < 200:
                        self.open_shared_obs.append((tid, ob_id, acc_id, sh_amt, ccy))
                tx = TransactionRecord(
                    transaction_id=tid, account_id=acc_id, account_display_name=acc.display_name,
                    currency=ccy, transaction_type=stype, flow_direction="outgoing",
                    title=f"{merch} Monthly", summary_description=f"{merch} Monthly",
                    primary_category="Subscriptions", primary_subcategory=subcat, merchant=merch,
                    local_date=d, local_time=tm, country=phys_country, income_cycle=cyc_title,
                    local_timezone=local_tz, utc_offset=utc_off,
                    items=[TransactionItem(f"{merch} Plan", "Subscriptions", subcat, s_amt, ZERO, s_amt, tax_mode="exempt")],
                    verified_total=s_amt, balance_before=bal_b, balance_after=bal_a, obligations=obs,
                )
                _record_leg(tx)
                _record_res(tid, acc_id, d, tm)
                self.gt_gross_outflow[ccy] = quantize_money(self.gt_gross_outflow[ccy] + s_amt)
                self.gt_personal_net[ccy] = quantize_money(self.gt_personal_net[ccy] + (s_amt - sh_amt))
                self.gt_tx_type_counts[stype] += 1
                used_in_cycle += 1

            # 3. Remaining cycle transactions
            days_in_mo = (d_last - d_first).days + 1
            while used_in_cycle < n_this_cycle:
                seq = used_in_cycle
                day_num = 1 + ((seq * 17) % days_in_mo)
                d = date(yr, mo, day_num)
                tm = _mk_time(seq + 20)
                roll = rng.random()

                if roll < 0.015:
                    # Explicit 3-leg multi-currency wallet reload with separately evidenced FX fee
                    ml_spec = rng.choice(
                        [
                            ("A001", "A006", "A007", Decimal("100.00"), Decimal("2.50"), Decimal("1.18"), Decimal("118.00"), Decimal("82.00"), Decimal("200.00")),
                            ("A008", "A004", "A007", Decimal("150.00"), Decimal("3.00"), Decimal("1.18"), Decimal("177.00"), Decimal("123.00"), Decimal("300.00")),
                        ]
                    )
                    fx_id, loc_id, dst_id, fx_princ, fx_fee, fx_rate, fx_conv, loc_princ, dst_tot = ml_spec
                    fx_acc, loc_acc, dst_acc = acc_by_id[fx_id], acc_by_id[loc_id], acc_by_id[dst_id]
                    fx_ccy, loc_ccy, dst_ccy = fx_acc.currency, loc_acc.currency, dst_acc.currency
                    ev_accs = sorted([fx_id, loc_id, dst_id])
                    tid = self._next_id()

                    fx_tot = quantize_money(fx_princ + fx_fee)
                    fx_b = balances[fx_id]
                    fx_a = quantize_money(fx_b - fx_tot)
                    balances[fx_id] = fx_a

                    loc_b = balances[loc_id]
                    loc_a = quantize_money(loc_b - loc_princ)
                    balances[loc_id] = loc_a

                    dst_b = balances[dst_id]
                    dst_a = quantize_money(dst_b + dst_tot)
                    balances[dst_id] = dst_a

                    tx_fx = TransactionRecord(
                        transaction_id=tid, account_id=fx_id, account_display_name=fx_acc.display_name,
                        currency=fx_ccy, transaction_type="currency_exchange", flow_direction="outgoing",
                        title=f"Multi-Leg Reload to {dst_acc.display_name}",
                        summary_description=f"Multi-leg FX funding leg ({fx_ccy} -> {dst_ccy})",
                        primary_category="Transfers", primary_subcategory="Currency Exchange",
                        local_date=d, local_time=tm, country=phys_country, income_cycle=cyc_title,
                        local_timezone=local_tz, utc_offset=utc_off,
                        counterparty_account_id=dst_id, counterparty_account_display=dst_acc.display_name,
                        counterparty_amount=fx_conv, counterparty_currency=dst_ccy, exchange_rate=fx_rate,
                        event_leg_count=3, event_leg_role="source", event_account_ids=ev_accs,
                        items=[
                            TransactionItem("Currency Exchange Principal", "Transfers", "Currency Exchange", fx_princ, ZERO, fx_princ, tax_mode="not_applicable"),
                            TransactionItem("FX Conversion Fee", "Financial Charges", "Conversion Fees", fx_fee, ZERO, fx_fee, tax_mode="not_applicable"),
                        ],
                        verified_total=fx_tot, balance_before=fx_b, balance_after=fx_a,
                    )
                    tx_loc = TransactionRecord(
                        transaction_id=tid, account_id=loc_id, account_display_name=loc_acc.display_name,
                        currency=loc_ccy, transaction_type="internal_transfer", flow_direction="outgoing",
                        title=f"Multi-Leg Reload to {dst_acc.display_name}",
                        summary_description=f"Multi-leg local funding leg ({loc_ccy})",
                        primary_category="Transfers", primary_subcategory="Internal Transfer",
                        local_date=d, local_time=tm, country=phys_country, income_cycle=cyc_title,
                        local_timezone=local_tz, utc_offset=utc_off,
                        counterparty_account_id=dst_id, counterparty_account_display=dst_acc.display_name,
                        counterparty_amount=loc_princ, counterparty_currency=dst_ccy,
                        event_leg_count=3, event_leg_role="source", event_account_ids=ev_accs,
                        items=[
                            TransactionItem("Internal Transfer Principal", "Transfers", "Internal Transfer", loc_princ, ZERO, loc_princ, tax_mode="not_applicable"),
                        ],
                        verified_total=loc_princ, balance_before=loc_b, balance_after=loc_a,
                    )
                    tx_dst = TransactionRecord(
                        transaction_id=tid, account_id=dst_id, account_display_name=dst_acc.display_name,
                        currency=dst_ccy, transaction_type="currency_exchange", flow_direction="incoming",
                        title=f"Multi-Leg Reload from {fx_acc.display_name} + {loc_acc.display_name}",
                        summary_description=f"Multi-leg wallet reload credit ({dst_ccy})",
                        primary_category="Transfers", primary_subcategory="Currency Exchange",
                        local_date=d, local_time=tm, country=phys_country, income_cycle=cyc_title,
                        local_timezone=local_tz, utc_offset=utc_off,
                        counterparty_account_id=fx_id, counterparty_account_display=fx_acc.display_name,
                        counterparty_amount=dst_tot, counterparty_currency=dst_ccy,
                        event_leg_count=3, event_leg_role="destination", event_account_ids=ev_accs,
                        items=[
                            TransactionItem("Multi-Leg Wallet Reload Credit", "Transfers", "Currency Exchange", dst_tot, ZERO, dst_tot, tax_mode="not_applicable"),
                        ],
                        verified_total=dst_tot, balance_before=dst_b, balance_after=dst_a,
                    )
                    _record_leg(tx_fx)
                    _record_leg(tx_loc)
                    _record_leg(tx_dst)
                    _record_res(tid, dst_id, d, tm)
                    self.gt_transfers[fx_ccy] = quantize_money(self.gt_transfers[fx_ccy] + fx_princ)
                    self.gt_transfers[loc_ccy] = quantize_money(self.gt_transfers[loc_ccy] + loc_princ)
                    self.gt_gross_outflow[fx_ccy] = quantize_money(self.gt_gross_outflow[fx_ccy] + fx_fee)
                    self.gt_personal_net[fx_ccy] = quantize_money(self.gt_personal_net[fx_ccy] + fx_fee)
                    self.gt_tx_type_counts["multi_leg_currency_exchange"] += 1
                    self.gt_multi_leg_events += 1
                    self.gt_multi_leg_legs += 3

                elif roll < 0.06:
                    pair_choice = rng.choice(
                        [
                            ("A006", "A007", "internal_transfer", Decimal("150.00"), Decimal("150.00")),
                            ("A006", "A004", "internal_transfer", Decimal("200.00"), Decimal("200.00")),
                            ("A006", "A010", "cash_withdrawal", Decimal("200.00"), Decimal("200.00")),
                            ("A001", "A002", "internal_transfer", Decimal("120.00"), Decimal("120.00")),
                            ("A008", "A001", "internal_transfer", Decimal("300.00"), Decimal("300.00")),
                            ("A001", "A009", "cash_withdrawal", Decimal("150.00"), Decimal("150.00")),
                            ("A001", "A003", "internal_transfer", Decimal("250.00"), Decimal("250.00")),
                            ("A005", "A011", "cash_withdrawal", Decimal("5000.00"), Decimal("5000.00")),
                            ("A008", "A004", "currency_exchange", Decimal("100.00"), Decimal("118.00")),
                        ]
                    )
                    src_id, dst_id, ttype, src_amt, dst_amt = pair_choice
                    src_acc, dst_acc = acc_by_id[src_id], acc_by_id[dst_id]
                    src_ccy, dst_ccy = src_acc.currency, dst_acc.currency
                    tid = self._next_id()
                    s_b = balances[src_id]
                    s_a = quantize_money(s_b - src_amt)
                    balances[src_id] = s_a
                    d_b = balances[dst_id]
                    d_a = quantize_money(d_b + dst_amt)
                    balances[dst_id] = d_a
                    subcat = (
                        "Currency Exchange" if ttype == "currency_exchange"
                        else ("Cash Withdrawal" if ttype == "cash_withdrawal" else "Internal Transfer")
                    )
                    tx_out = TransactionRecord(
                        transaction_id=tid, account_id=src_id, account_display_name=src_acc.display_name,
                        currency=src_ccy, transaction_type=ttype, flow_direction="outgoing",
                        title=f"{subcat} to {dst_acc.display_name}", summary_description=f"{subcat} out",
                        primary_category="Transfers", primary_subcategory=subcat,
                        local_date=d, local_time=tm, country=phys_country, income_cycle=cyc_title,
                        local_timezone=local_tz, utc_offset=utc_off,
                        counterparty_account_id=dst_id, counterparty_account_display=dst_acc.display_name,
                        counterparty_amount=dst_amt, counterparty_currency=dst_ccy,
                        items=[TransactionItem(f"{subcat} out", "Transfers", subcat, src_amt, ZERO, src_amt, tax_mode="not_applicable")],
                        verified_total=src_amt, balance_before=s_b, balance_after=s_a,
                    )
                    tx_in = TransactionRecord(
                        transaction_id=tid, account_id=dst_id, account_display_name=dst_acc.display_name,
                        currency=dst_ccy, transaction_type=ttype, flow_direction="incoming",
                        title=f"{subcat} from {src_acc.display_name}", summary_description=f"{subcat} in",
                        primary_category="Transfers", primary_subcategory=subcat,
                        local_date=d, local_time=tm, country=phys_country, income_cycle=cyc_title,
                        local_timezone=local_tz, utc_offset=utc_off,
                        counterparty_account_id=src_id, counterparty_account_display=src_acc.display_name,
                        counterparty_amount=src_amt, counterparty_currency=src_ccy,
                        items=[TransactionItem(f"{subcat} in", "Transfers", subcat, dst_amt, ZERO, dst_amt, tax_mode="not_applicable")],
                        verified_total=dst_amt, balance_before=d_b, balance_after=d_a,
                    )
                    _record_leg(tx_out)
                    _record_leg(tx_in)
                    _record_res(tid, src_id, d, tm)
                    self.gt_transfers[src_ccy] = quantize_money(self.gt_transfers[src_ccy] + src_amt)
                    self.gt_tx_type_counts[ttype] += 1

                elif roll < 0.085 and self.open_shared_obs:
                    orig_tid, ob_id, acc_id, sh_amt, ccy = self.open_shared_obs.pop(0)
                    acc = acc_by_id[acc_id]
                    tid = self._next_id()
                    bal_b = balances[acc_id]
                    bal_a = quantize_money(bal_b + sh_amt)
                    balances[acc_id] = bal_a
                    tx = TransactionRecord(
                        transaction_id=tid, account_id=acc_id, account_display_name=acc.display_name,
                        currency=ccy, transaction_type="shared_payment_reimbursement", flow_direction="incoming",
                        title=f"Reimbursement for Tx {orig_tid}", summary_description=f"Settled {ob_id}",
                        primary_category="Shared Payments", primary_subcategory="Reimbursement",
                        local_date=d, local_time=tm, country=phys_country, income_cycle=cyc_title,
                        local_timezone=local_tz, utc_offset=utc_off, related_transaction_ids=[orig_tid],
                        items=[TransactionItem(f"Reimbursement {ob_id}", "Shared Payments", "Reimbursement", sh_amt, ZERO, sh_amt, tax_mode="not_applicable")],
                        verified_total=sh_amt, balance_before=bal_b, balance_after=bal_a,
                    )
                    _record_leg(tx)
                    _record_res(tid, acc_id, d, tm)
                    self.gt_reimb_non_exp[ccy] = quantize_money(self.gt_reimb_non_exp[ccy] + sh_amt)
                    self.gt_tx_type_counts["shared_payment_reimbursement"] += 1

                elif roll < 0.115:
                    acc_id = rng.choice(("A006", "A001", "A007"))
                    acc = acc_by_id[acc_id]
                    ccy = acc.currency
                    tot_amt = quantize_money(_ccy_price(Decimal("80.00"), Decimal("100.00"), Decimal("2400.00"), ccy))
                    friend_sh = quantize_money(tot_amt / Decimal("2"))
                    tid = self._next_id()
                    ob_id = f"OB-{tid}-01"
                    due_s = (d + timedelta(days=14)).isoformat() if (seq % 2 == 0) else None
                    bal_b = balances[acc_id]
                    bal_a = quantize_money(bal_b - tot_amt)
                    balances[acc_id] = bal_a
                    tx = TransactionRecord(
                        transaction_id=tid, account_id=acc_id, account_display_name=acc.display_name,
                        currency=ccy, transaction_type="shared_payment_i_paid", flow_direction="outgoing",
                        title="Group Meal Split", summary_description="Group Meal Split",
                        primary_category="Dining", primary_subcategory="Restaurants", merchant="Bistro Central",
                        local_date=d, local_time=tm, country=phys_country, income_cycle=cyc_title,
                        local_timezone=local_tz, utc_offset=utc_off,
                        items=[TransactionItem("Group Meal", "Dining", "Restaurants", tot_amt, ZERO, tot_amt, tax_mode="exempt")],
                        verified_total=tot_amt, balance_before=bal_b, balance_after=bal_a,
                        obligations=[ObligationRecord(ob_id, "receivable_shared", "Ali", ccy, friend_sh, due_date=due_s)],
                    )
                    if len(self.open_shared_obs) < 200:
                        self.open_shared_obs.append((tid, ob_id, acc_id, friend_sh, ccy))
                    _record_leg(tx)
                    _record_res(tid, acc_id, d, tm)
                    self.gt_gross_outflow[ccy] = quantize_money(self.gt_gross_outflow[ccy] + tot_amt)
                    self.gt_personal_net[ccy] = quantize_money(self.gt_personal_net[ccy] + (tot_amt - friend_sh))
                    self.gt_tx_type_counts["shared_payment_i_paid"] += 1

                elif roll < 0.135:
                    if self.open_loan_obs and rng.random() < 0.65:
                        orig_tid, ob_id, acc_id, l_amt, ccy, _ = self.open_loan_obs.pop(0)
                        acc = acc_by_id[acc_id]
                        tid = self._next_id()
                        bal_b = balances[acc_id]
                        bal_a = quantize_money(bal_b + l_amt)
                        balances[acc_id] = bal_a
                        tx = TransactionRecord(
                            transaction_id=tid, account_id=acc_id, account_display_name=acc.display_name,
                            currency=ccy, transaction_type="loan_repayment_received", flow_direction="incoming",
                            title=f"Loan Repayment {orig_tid}", summary_description=f"Loan Repayment {ob_id}",
                            primary_category="Loans", primary_subcategory="Repayment",
                            local_date=d, local_time=tm, country=phys_country, income_cycle=cyc_title,
                            local_timezone=local_tz, utc_offset=utc_off, related_transaction_ids=[orig_tid],
                            items=[TransactionItem(f"Loan Repayment {ob_id}", "Loans", "Repayment", l_amt, ZERO, l_amt, tax_mode="not_applicable")],
                            verified_total=l_amt, balance_before=bal_b, balance_after=bal_a,
                        )
                        _record_leg(tx)
                        _record_res(tid, acc_id, d, tm)
                        self.gt_loans[ccy] = quantize_money(self.gt_loans[ccy] + l_amt)
                        self.gt_tx_type_counts["loan_repayment_received"] += 1
                    else:
                        acc_id = rng.choice(("A006", "A008"))
                        acc = acc_by_id[acc_id]
                        ccy = acc.currency
                        l_amt = Decimal("200.00")
                        tid = self._next_id()
                        ob_id = f"OB-{tid}-01"
                        due_s = (d + timedelta(days=45)).isoformat() if (seq % 3 == 0) else None
                        bal_b = balances[acc_id]
                        bal_a = quantize_money(bal_b - l_amt)
                        balances[acc_id] = bal_a
                        tx = TransactionRecord(
                            transaction_id=tid, account_id=acc_id, account_display_name=acc.display_name,
                            currency=ccy, transaction_type="loan_lent", flow_direction="outgoing",
                            title="Personal Loan to Omar", summary_description="Loan Lent",
                            primary_category="Loans", primary_subcategory="Lent",
                            local_date=d, local_time=tm, country=phys_country, income_cycle=cyc_title,
                            local_timezone=local_tz, utc_offset=utc_off,
                            items=[TransactionItem("Personal Loan", "Loans", "Lent", l_amt, ZERO, l_amt, tax_mode="not_applicable")],
                            verified_total=l_amt, balance_before=bal_b, balance_after=bal_a,
                            obligations=[ObligationRecord(ob_id, "loan_receivable", "Omar", ccy, l_amt, due_date=due_s)],
                        )
                        if len(self.open_loan_obs) < 100:
                            self.open_loan_obs.append((tid, ob_id, acc_id, l_amt, ccy, "loan_receivable"))
                        _record_leg(tx)
                        _record_res(tid, acc_id, d, tm)
                        self.gt_loans[ccy] = quantize_money(self.gt_loans[ccy] + l_amt)
                        self.gt_tx_type_counts["loan_lent"] += 1

                elif roll < 0.15:
                    if self.open_deposit_obs and rng.random() < 0.7:
                        orig_tid, ob_id, acc_id, dep_amt, ccy = self.open_deposit_obs.pop(0)
                        acc = acc_by_id[acc_id]
                        tid = self._next_id()
                        if rng.random() < 0.2:
                            bal_b = balances[acc_id]
                            forf_amt = quantize_money(dep_amt / Decimal("2"))
                            tx = TransactionRecord(
                                transaction_id=tid, account_id=acc_id, account_display_name=acc.display_name,
                                currency=ccy, transaction_type="deposit_forfeited", flow_direction="non_monetary",
                                title=f"Deposit Forfeited {orig_tid}", summary_description=f"Forfeited {ob_id}",
                                primary_category="Refundable Deposits", primary_subcategory="Deposit Forfeited",
                                local_date=d, local_time=tm, country=phys_country, income_cycle=cyc_title,
                                local_timezone=local_tz, utc_offset=utc_off, related_transaction_ids=[orig_tid],
                                items=[TransactionItem("Deposit Forfeited", "Refundable Deposits", "Deposit Forfeited", forf_amt, ZERO, forf_amt, tax_mode="not_applicable")],
                                verified_total=forf_amt, balance_before=bal_b, balance_after=bal_b,
                            )
                            _record_leg(tx)
                            _record_res(tid, acc_id, d, tm)
                            self.gt_personal_net[ccy] = quantize_money(self.gt_personal_net[ccy] + forf_amt)
                            self.gt_tx_type_counts["deposit_forfeited"] += 1
                        else:
                            bal_b = balances[acc_id]
                            bal_a = quantize_money(bal_b + dep_amt)
                            balances[acc_id] = bal_a
                            tx = TransactionRecord(
                                transaction_id=tid, account_id=acc_id, account_display_name=acc.display_name,
                                currency=ccy, transaction_type="deposit_returned", flow_direction="incoming",
                                title=f"Deposit Returned {orig_tid}", summary_description=f"Returned {ob_id}",
                                primary_category="Refundable Deposits", primary_subcategory="Deposit Returned",
                                local_date=d, local_time=tm, country=phys_country, income_cycle=cyc_title,
                                local_timezone=local_tz, utc_offset=utc_off, related_transaction_ids=[orig_tid],
                                items=[TransactionItem("Deposit Returned", "Refundable Deposits", "Deposit Returned", dep_amt, ZERO, dep_amt, tax_mode="not_applicable")],
                                verified_total=dep_amt, balance_before=bal_b, balance_after=bal_a,
                            )
                            _record_leg(tx)
                            _record_res(tid, acc_id, d, tm)
                            self.gt_deposits_non_exp[ccy] = quantize_money(self.gt_deposits_non_exp[ccy] + dep_amt)
                            self.gt_tx_type_counts["deposit_returned"] += 1
                    else:
                        acc_id = "A006"
                        acc = acc_by_id[acc_id]
                        ccy = acc.currency
                        dep_amt = Decimal("100.00")
                        tid = self._next_id()
                        ob_id = f"OB-{tid}-01"
                        bal_b = balances[acc_id]
                        bal_a = quantize_money(bal_b - dep_amt)
                        balances[acc_id] = bal_a
                        tx = TransactionRecord(
                            transaction_id=tid, account_id=acc_id, account_display_name=acc.display_name,
                            currency=ccy, transaction_type="deposit_paid", flow_direction="outgoing",
                            title="Hotel Security Deposit", summary_description="Refundable Deposit",
                            primary_category="Refundable Deposits", primary_subcategory="Deposit Paid",
                            local_date=d, local_time=tm, country=phys_country, income_cycle=cyc_title,
                            local_timezone=local_tz, utc_offset=utc_off,
                            items=[TransactionItem("Security Deposit", "Refundable Deposits", "Deposit Paid", dep_amt, ZERO, dep_amt, tax_mode="not_applicable")],
                            verified_total=dep_amt, balance_before=bal_b, balance_after=bal_a,
                            obligations=[ObligationRecord(ob_id, "deposit_recoverable", "Grand Hotel", ccy, dep_amt)],
                        )
                        if len(self.open_deposit_obs) < 80:
                            self.open_deposit_obs.append((tid, ob_id, acc_id, dep_amt, ccy))
                        _record_leg(tx)
                        _record_res(tid, acc_id, d, tm)
                        self.gt_deposits_non_exp[ccy] = quantize_money(self.gt_deposits_non_exp[ccy] + dep_amt)
                        self.gt_tx_type_counts["deposit_paid"] += 1

                elif roll < 0.165:
                    acc_id = rng.choice(("A006", "A001", "A004", "A008"))
                    acc = acc_by_id[acc_id]
                    ccy = acc.currency
                    fee = Decimal("5.00") if ccy != "PKR" else Decimal("150.00")
                    tid = self._next_id()
                    bal_b = balances[acc_id]
                    bal_a = quantize_money(bal_b - fee)
                    balances[acc_id] = bal_a
                    tx = TransactionRecord(
                        transaction_id=tid, account_id=acc_id, account_display_name=acc.display_name,
                        currency=ccy, transaction_type="financial_charge", flow_direction="outgoing",
                        title="Card FX / Bank Fee", summary_description="Bank Fee",
                        primary_category="Financial Charges", primary_subcategory="Bank Fees", merchant=acc.institution,
                        local_date=d, local_time=tm, country=phys_country, income_cycle=cyc_title,
                        local_timezone=local_tz, utc_offset=utc_off,
                        items=[TransactionItem("Bank Fee", "Financial Charges", "Bank Fees", fee, ZERO, fee, tax_mode="not_applicable")],
                        verified_total=fee, balance_before=bal_b, balance_after=bal_a,
                    )
                    _record_leg(tx)
                    _record_res(tid, acc_id, d, tm)
                    self.gt_gross_outflow[ccy] = quantize_money(self.gt_gross_outflow[ccy] + fee)
                    self.gt_personal_net[ccy] = quantize_money(self.gt_personal_net[ccy] + fee)
                    self.gt_tx_type_counts["financial_charge"] += 1

                elif roll < 0.18 and self.recent_refundable_purchases.get("MYR"):
                    orig_tid, acc_id, orig_amt = self.recent_refundable_purchases["MYR"].pop(0)
                    acc = acc_by_id[acc_id]
                    ref_amt = max(Decimal("1.00"), quantize_money(orig_amt * Decimal("0.25")))
                    tid = self._next_id()
                    bal_b = balances[acc_id]
                    bal_a = quantize_money(bal_b + ref_amt)
                    balances[acc_id] = bal_a
                    tx = TransactionRecord(
                        transaction_id=tid, account_id=acc_id, account_display_name=acc.display_name,
                        currency="MYR", transaction_type="refund_partial", flow_direction="incoming",
                        title=f"Partial Refund for Tx {orig_tid}", summary_description=f"Refund for Tx {orig_tid}",
                        primary_category="Refunds", primary_subcategory="Partial Refund",
                        local_date=d, local_time=tm, country=phys_country, income_cycle=cyc_title,
                        local_timezone=local_tz, utc_offset=utc_off, related_transaction_ids=[orig_tid],
                        items=[TransactionItem("Partial Refund", "Refunds", "Partial Refund", ref_amt, ZERO, ref_amt, tax_mode="not_applicable")],
                        verified_total=ref_amt, balance_before=bal_b, balance_after=bal_a,
                    )
                    _record_leg(tx)
                    _record_res(tid, acc_id, d, tm)
                    self.gt_personal_net["MYR"] = quantize_money(self.gt_personal_net["MYR"] - ref_amt)
                    self.gt_tx_type_counts["refund_partial"] += 1

                elif roll < 0.43:
                    if phys_country == "Saudi Arabia":
                        acc_id = rng.choice(("A001", "A003", "A009", "A006"))
                    elif phys_country == "Pakistan":
                        acc_id = rng.choice(("A011", "A005", "A006"))
                    else:
                        acc_id = rng.choice(("A006", "A007", "A010", "A004", "A001"))
                    acc = acc_by_id[acc_id]
                    ccy = acc.currency
                    st = _STAPLES[(seq + c_idx) % len(_STAPLES)]
                    pk, desc_base, brand, cat, subcat, qty_u, uom, p_myr, p_sar, p_pkr = st
                    if pk == "dutch_lady_milk" and year_idx >= max(1, self.num_years // 2):
                        qty_u = Decimal("850")
                        uom = "ml"
                    base_p = _ccy_price(p_myr, p_sar, p_pkr, ccy)
                    pre_tax = quantize_money(base_p * infl_mult)
                    tax_rate = Decimal("15") if ccy == "SAR" else (Decimal("6") if ccy == "MYR" else ZERO)
                    tax_amt = quantize_money(pre_tax * tax_rate / Decimal("100"))
                    final_p = quantize_money(pre_tax + tax_amt)
                    tid = self._next_id()
                    bal_b = balances[acc_id]
                    bal_a = quantize_money(bal_b - final_p)
                    balances[acc_id] = bal_a
                    tx = TransactionRecord(
                        transaction_id=tid, account_id=acc_id, account_display_name=acc.display_name,
                        currency=ccy, transaction_type="purchase", flow_direction="outgoing",
                        title=desc_base, summary_description=f"{desc_base} ({qty_u} {uom})",
                        primary_category=cat, primary_subcategory=subcat,
                        merchant="Jaya Grocer" if phys_country == "Malaysia" else ("Tamimi Markets" if phys_country == "Saudi Arabia" else "Imtiaz Super Market"),
                        local_date=d, local_time=tm, country=phys_country, income_cycle=cyc_title,
                        local_timezone=local_tz, utc_offset=utc_off,
                        items=[
                            TransactionItem(
                                description=f"{desc_base} {qty_u} {uom}",
                                category=cat, subcategory=subcat,
                                pre_tax_price=pre_tax, tax_amount=tax_amt, final_price=final_p,
                                tax_mode="exclusive" if tax_amt > ZERO else "exempt",
                                tax_rate_percent=tax_rate if tax_amt > ZERO else None,
                                product_key=pk, brand=brand, unit_quantity=qty_u, unit_of_measure=uom,
                            )
                        ],
                        verified_total=final_p, balance_before=bal_b, balance_after=bal_a,
                        receipt_subtotal=pre_tax, receipt_tax_total=tax_amt, receipt_final_total=final_p,
                    )
                    _record_leg(tx)
                    _record_res(tid, acc_id, d, tm)
                    self.gt_gross_outflow[ccy] = quantize_money(self.gt_gross_outflow[ccy] + final_p)
                    self.gt_personal_net[ccy] = quantize_money(self.gt_personal_net[ccy] + final_p)
                    self.gt_tx_type_counts["purchase"] += 1

                else:
                    if phys_country == "Saudi Arabia":
                        acc_id = rng.choice(("A001", "A003", "A008", "A009"))
                    elif phys_country == "Pakistan":
                        acc_id = rng.choice(("A011", "A005"))
                    else:
                        acc_id = rng.choice(("A006", "A007", "A004", "A010"))
                    acc = acc_by_id[acc_id]
                    ccy = acc.currency
                    di = _DAILY_ITEMS[(seq * 3 + c_idx) % len(_DAILY_ITEMS)]
                    desc_i, cat, subcat, merch, p_myr, p_sar, p_pkr = di
                    if phys_country in ("Saudi Arabia", "Pakistan") and seq % 11 == 0:
                        desc_i, cat, subcat, merch = "Boutique Hotel Night", "Travel", "Hotels", "City Inn"
                        base_p = _ccy_price(Decimal("180.00"), Decimal("220.00"), Decimal("7500.00"), ccy)
                    else:
                        base_p = _ccy_price(p_myr, p_sar, p_pkr, ccy)
                    if seq % 997 == 50:
                        base_p = quantize_money(base_p * Decimal("8"))
                    amt = quantize_money(base_p * infl_mult)
                    tid = self._next_id()
                    bal_b = balances[acc_id]
                    bal_a = quantize_money(bal_b - amt)
                    balances[acc_id] = bal_a
                    tx = TransactionRecord(
                        transaction_id=tid, account_id=acc_id, account_display_name=acc.display_name,
                        currency=ccy, transaction_type="purchase", flow_direction="outgoing",
                        title=desc_i, summary_description=desc_i,
                        primary_category=cat, primary_subcategory=subcat, merchant=merch,
                        local_date=d, local_time=tm, country=phys_country, income_cycle=cyc_title,
                        local_timezone=local_tz, utc_offset=utc_off,
                        items=[TransactionItem(desc_i, cat, subcat, amt, ZERO, amt, tax_mode="exempt")],
                        verified_total=amt, balance_before=bal_b, balance_after=bal_a,
                    )
                    if ccy == "MYR" and len(self.recent_refundable_purchases["MYR"]) < 50 and amt >= Decimal("20.00"):
                        self.recent_refundable_purchases["MYR"].append((tid, acc_id, amt))
                    _record_leg(tx)
                    _record_res(tid, acc_id, d, tm)
                    self.gt_gross_outflow[ccy] = quantize_money(self.gt_gross_outflow[ccy] + amt)
                    self.gt_personal_net[ccy] = quantize_money(self.gt_personal_net[ccy] + amt)
                    self.gt_tx_type_counts["purchase"] += 1

                used_in_cycle += 1

        return yr, by_acct_cycle, acct_opening, year_reservations


def _run_ocr_in_subprocess(tmp_img_dir: Path) -> Dict[str, Any]:
    """Run real offline PP-OCR in an isolated child process so PaddlePaddle RAM is freed immediately after."""
    code = f"""
import json, sys, time
from pathlib import Path
from PIL import Image, ImageDraw
sys.path.insert(0, {str(SCRIPTS_DIR)!r})
from accounting_core.paths import ProjectPaths
from accounting_core.ocr_engine import LocalOCREngine

t0 = time.perf_counter()
ocr = LocalOCREngine(ProjectPaths.discover(Path({str(REPO_ROOT)!r})))
img_dir = Path({str(tmp_img_dir)!r})
img_dir.mkdir(parents=True, exist_ok=True)
out = []
for idx, text_line in enumerate(
    ["JAYA GROCER TOTAL MYR 42.50", "ZUS COFFEE TOTAL MYR 15.00", "TAMIMI TOTAL SAR 68.00"], start=1
):
    p = img_dir / f"receipt_{{idx}}.png"
    im = Image.new("RGB", (640, 140), color=(255, 255, 255))
    ImageDraw.Draw(im).text((24, 50), text_line, fill=(0, 0, 0))
    im.save(p)
    r = ocr.run_ppocr(p)
    out.append({{"sample": idx, "ok": bool(r.success and r.raw_text.strip()), "text_preview": (r.raw_text or "")[:80]}})
print(json.dumps({{"elapsed_s": round(time.perf_counter() - t0, 3), "samples": out}}))
"""
    proc = subprocess.run([sys.executable, "-c", code], capture_output=True, text=True, check=True)
    # Last JSON line is our payload (PaddleX prints model init lines before it)
    for line in reversed(proc.stdout.splitlines()):
        s = line.strip()
        if s.startswith("{") and s.endswith("}"):
            return json.loads(s)
    raise RuntimeError(f"OCR subprocess returned no JSON: {proc.stdout[-400:]}\n{proc.stderr[-400:]}")


def _run_representative_lifecycle_checks(parent_temp_dir: Path) -> Dict[str, Any]:
    """Representative Batch A-D end-to-end lifecycle verification inside an isolated temporary sub-sandbox.

    Proves Batches A, B, C, and D primitives (statement CSV/reconciliation, pending hold->capture,
    credit-card/payroll/shared-split calculations, idempotent retry, ISO-4217 0-dp JPY & 3-dp KWD
    precision, and offline HTML-proof+JSON extraction) work end to end alongside the 800k ledger
    without mutating any 800k account workbook or balance.
    """
    from accounting_core.approvals import (
        build_canonical_approval_document,
        capture_canonical_state_snapshot,
        create_commit_proposal,
        record_owner_commit_approval,
    )
    from accounting_core.bank_statements import (
        import_statement_movements,
        preview_statement_csv,
        preview_statement_reconciliation,
    )
    from accounting_core.categories import CategoryCatalog
    from accounting_core.lifecycle_helpers import solve_multi_payer_receipt, solve_weighted_item_splits
    from accounting_core.models import EvidenceItem
    from accounting_core.pending_events import authorize_pending_hold, capture_pending_hold, summarize_pending_holds
    from accounting_core.recovery import recover_from_proof_and_json, verify_all_canonical_records
    from accounting_core.workflow_engine import build_accounting_preview, commit_transaction

    t0 = pytime.perf_counter()
    probe_root = parent_temp_dir / "stress_lifecycle_probe"
    shutil.rmtree(probe_root, ignore_errors=True)
    try:
        probe_root.mkdir(parents=True, exist_ok=True)
        shutil.copy2(
            REPO_ROOT / "Money and Accounting - Categories and Subcategories.md",
            probe_root / "Money and Accounting - Categories and Subcategories.md",
        )
        (probe_root / "Accounts").mkdir()
        (probe_root / "Master Records").mkdir()
        (probe_root / "Scripts" / "Z-Temporary").mkdir(parents=True)
        shutil.copytree(REPO_ROOT / "Scripts" / "Templates", probe_root / "Scripts" / "Templates")
        p_paths = ProjectPaths.discover(probe_root)
        create_seeded_test_registry(p_paths.account_registry, canonical_start_date="2027-01-01")
        p_reg = AccountRegistry(p_paths)
        p_reg.set_state("Current Active Income Cycle", "2027-01-01 to 2027-01-31")
        for acc in p_reg.list_accounts(include_closed=False):
            acc_dir = p_paths.account_folder(acc.relative_folder)
            (acc_dir / "Z-Raw").mkdir(parents=True, exist_ok=True)
            (acc_dir / "2027" / "Transaction Evidence").mkdir(parents=True, exist_ok=True)
            (acc_dir / "2027" / "Bank Statements").mkdir(parents=True, exist_ok=True)
            shutil.copy2(
                probe_root / "Scripts" / "Templates" / "Transaction.xlsx",
                p_paths.account_workbook(acc.relative_folder, 2027),
            )
        p_cat = CategoryCatalog.load(p_paths.categories_md)
        acc_myr = p_reg.get_account("A006")
        assert acc_myr is not None
        cyc = "2027-01-01 to 2027-01-31"

        def _commit_probe(
            tx: TransactionRecord,
            *,
            opening: Optional[Decimal] = None,
            ev_files: Optional[List[Tuple[EvidenceItem, Path]]] = None,
            request_id: Optional[str] = None,
        ) -> Dict[str, Any]:
            prev = build_accounting_preview(
                p_paths,
                p_reg,
                p_cat,
                tx,
                opening_balance_if_uninitialized=opening,
                source_evidence_files=ev_files,
            )
            assert prev["validation"]["ok"], prev["validation"]["errors"]
            op_doc, ev_hashes = build_canonical_approval_document(
                p_paths,
                tx,
                source_evidence_files=ev_files,
                opening_balance_if_uninitialized=opening,
            )
            snap = capture_canonical_state_snapshot(p_paths, p_reg, tx)
            prop = create_commit_proposal(
                p_paths,
                {"transaction_id": tx.transaction_id, "account_id": tx.account_id},
                prev,
                canonical_operation=op_doc,
                evidence_hashes=ev_hashes,
                state_snapshot=snap,
            )
            appr = record_owner_commit_approval(
                p_paths,
                prop["proposal_id"],
                owner_confirmation_text=f"APPROVE {prop['payload_sha256'][:8].upper()}",
                interactive_confirmed=True,
            )
            return commit_transaction(
                p_paths,
                p_reg,
                p_cat,
                tx,
                commit_approval_id=appr["approval_id"],
                opening_balance_if_uninitialized=opening,
                source_evidence_files=ev_files,
                sync_master=False,
                request_id=request_id,
            )

        # --- Batch B (011): Pending fuel hold 200.00 MYR -> captured at 62.40 MYR ---
        h_auth = authorize_pending_hold(
            p_paths,
            p_reg,
            acc_myr.account_id,
            Decimal("200.00"),
            hold_id="HOLD-STRESS-011",
            auth_date=date(2027, 1, 3),
            merchant="Petronas Station",
        )
        assert h_auth["ok"] is True
        tx_fuel = TransactionRecord(
            transaction_id="01",
            account_id=acc_myr.account_id,
            account_display_name=acc_myr.display_name,
            currency="MYR",
            transaction_type="purchase",
            title="Petronas Fuel",
            summary_description="Fuel capture",
            primary_category="Transportation",
            primary_subcategory="Fuel",
            merchant="Petronas Station",
            local_date=date(2027, 1, 3),
            local_time=time(9, 15),
            country="Malaysia",
            income_cycle=cyc,
            items=[
                TransactionItem(
                    description="RON95 Fuel",
                    category="Transportation",
                    subcategory="Fuel",
                    pre_tax_price=Decimal("62.40"),
                    tax_amount=Decimal("0.00"),
                    final_price=Decimal("62.40"),
                    tax_mode="exempt",
                )
            ],
            verified_total=Decimal("62.40"),
            balance_before=Decimal("1000.00"),
            balance_after=Decimal("937.60"),
            flow_direction="outgoing",
            pending_hold_id="HOLD-STRESS-011",
            is_canonical=True,
        )
        r_fuel = _commit_probe(tx_fuel, opening=Decimal("1000.00"), request_id="stress-req-01")
        assert r_fuel["ok"] is True
        # --- Batch D (112): Idempotent retry with same request_id returns prior result safely ---
        r_fuel_retry = commit_transaction(
            p_paths,
            p_reg,
            p_cat,
            tx_fuel,
            commit_approval_id="CONSUMED-RETRY",
            opening_balance_if_uninitialized=Decimal("1000.00"),
            sync_master=False,
            request_id="stress-req-01",
        )
        assert r_fuel_retry["ok"] is True and r_fuel_retry.get("idempotent_replay") is True
        cap = capture_pending_hold(
            p_paths,
            p_reg,
            acc_myr.account_id,
            "HOLD-STRESS-011",
            Decimal("62.40"),
            transaction_id=r_fuel["transaction_id"],
            capture_date=date(2027, 1, 3),
        )
        assert cap["hold"]["status"] == "CAPTURED"
        hold_sum = summarize_pending_holds(
            p_paths, p_reg, account_id=acc_myr.account_id, posted_balances={acc_myr.account_id: Decimal("937.60")}
        )
        assert Decimal(hold_sum["by_account"][acc_myr.account_id]["active_hold_total"]) == Decimal("0.00")

        # --- Batch A (001, 004, 010): Decimal-comma CSV import + unmatched fee + overlap dedup ---
        csv_p = probe_root / "stmt_jan.csv"
        csv_p.write_text(
            "Date;Description;Debit;Credit;Currency;Reference;Balance\n"
            "03/01/2027;Petronas Station;62,40;;MYR;REF-FUEL-01;937,60\n"
            "05/01/2027;Monthly Maintenance Fee;5,00;;MYR;REF-FEE-01;932,60\n",
            encoding="utf-8",
        )
        csv_prev = preview_statement_csv(
            p_paths, p_reg, acc_myr.account_id, csv_p, delimiter=";", decimal_separator=",", date_format="%d/%m/%Y"
        )
        assert len(csv_prev["parsed_movements"]) == 2
        imp1 = import_statement_movements(
            p_paths,
            p_reg,
            acc_myr.account_id,
            csv_p,
            period_start=date(2027, 1, 1),
            period_end=date(2027, 1, 31),
            opening_balance=Decimal("1000.00"),
            closing_balance=Decimal("932.60"),
            delimiter=";",
            decimal_separator=",",
            date_format="%d/%m/%Y",
        )
        assert imp1["new_movements_count"] == 2
        csv_p2 = probe_root / "stmt_jan_overlap.csv"
        csv_p2.write_text(
            "Date;Description;Debit;Credit;Currency;Reference;Balance\n"
            "03/01/2027;Petronas Station;62,40;;MYR;REF-FUEL-01;937,60\n"
            "05/01/2027;Monthly Maintenance Fee;5,00;;MYR;REF-FEE-01;932,60\n",
            encoding="utf-8",
        )
        imp2 = import_statement_movements(
            p_paths,
            p_reg,
            acc_myr.account_id,
            csv_p2,
            period_start=date(2027, 1, 1),
            period_end=date(2027, 1, 31),
            opening_balance=Decimal("1000.00"),
            closing_balance=Decimal("932.60"),
            delimiter=";",
            decimal_separator=",",
            date_format="%d/%m/%Y",
        )
        assert imp2["new_movements_count"] == 0 and imp2["skipped_duplicate_movements_count"] == 2
        rec_prev = preview_statement_reconciliation(p_paths, p_reg, acc_myr.account_id, imp1["statement_id"])
        assert len(rec_prev["unmatched_statement_movements"]) == 1
        assert abs(Decimal(rec_prev["balance_assertion"]["difference"])) == Decimal("5.00")

        # --- Batch C (062, 063, 081): Payroll gross-minus-deduction + weighted/multi-payer split ---
        tx_pay = TransactionRecord(
            transaction_id="02",
            account_id=acc_myr.account_id,
            account_display_name=acc_myr.display_name,
            currency="MYR",
            transaction_type="income_other",
            title="January Payroll",
            summary_description="Gross minus tax",
            primary_category="Income",
            primary_subcategory="Salary",
            local_date=date(2027, 1, 25),
            local_time=time(9, 0),
            country="Malaysia",
            income_cycle=cyc,
            items=[
                TransactionItem(
                    description="Base Salary Gross",
                    category="Income",
                    subcategory="Salary",
                    pre_tax_price=Decimal("5000.00"),
                    tax_amount=Decimal("0.00"),
                    final_price=Decimal("5000.00"),
                    tax_mode="exempt",
                    component_type="gross",
                ),
                TransactionItem(
                    description="Income Tax Withheld",
                    category="Income",
                    subcategory="Payroll Deductions",
                    pre_tax_price=Decimal("450.00"),
                    tax_amount=Decimal("0.00"),
                    final_price=Decimal("450.00"),
                    tax_mode="exempt",
                    component_type="deduction",
                ),
            ],
            verified_total=Decimal("4550.00"),
            balance_before=Decimal("937.60"),
            balance_after=Decimal("5487.60"),
            flow_direction="incoming",
            is_canonical=True,
        )
        r_pay = _commit_probe(tx_pay)
        assert r_pay["ok"] is True
        w_split = solve_weighted_item_splits(
            [{"description": "Shared Dinner", "amount": "100.00", "weights": {"Owner": 1, "Alice": 1, "Bob": 1}}],
        )
        assert sum(w_split["totals_decimal"].values()) == Decimal("100.00")
        mp_split = solve_multi_payer_receipt(
            {"Owner": "60.00", "Alice": "40.00"},
            {"Owner": "50.00", "Alice": "50.00"},
        )
        assert mp_split["settlements_required"] == [{"from": "Alice", "to": "Owner", "amount": "10.00"}]

        # --- Batch D (119, 120): 0-dp JPY + 3-dp KWD canonical precision + offline HTML-proof extraction ---
        acc_jpy = p_reg.add_account(
            institution="Tokyo Bank", account_name="Main", currency="JPY", account_type="Bank", year=2027, approved=True
        )
        acc_kwd = p_reg.add_account(
            institution="Kuwait Bank", account_name="Main", currency="KWD", account_type="Bank", year=2027, approved=True
        )
        raw_jpy_dir = p_paths.account_raw_dir(acc_jpy.relative_folder)
        raw_jpy_dir.mkdir(parents=True, exist_ok=True)
        raw_png = raw_jpy_dir / "jpy_probe.png"
        raw_bytes = b"\x89PNG\r\n\x1a\n" + b"STRESS-JPY-1200" * 16
        raw_png.write_bytes(raw_bytes)
        raw_sha = sha256_file(raw_png)
        ev_jpy = EvidenceItem(
            evidence_type="Receipt",
            display_label="Receipt",
            original_filename="jpy_probe.png",
            standardized_filename="2027-01-10_12-00_Ramen_Receipt.png",
            source_path=p_paths.to_relative_posix(raw_png),
            sha256=raw_sha,
            mime_type="image/png",
            size_bytes=len(raw_bytes),
        )
        tx_jpy = TransactionRecord(
            transaction_id="03",
            account_id=acc_jpy.account_id,
            account_display_name=acc_jpy.display_name,
            currency="JPY",
            transaction_type="purchase",
            title="Tokyo Ramen",
            summary_description="0-dp JPY",
            primary_category="Dining",
            primary_subcategory="Restaurants",
            local_date=date(2027, 1, 10),
            local_time=time(12, 0),
            country="Japan",
            income_cycle=cyc,
            items=[
                TransactionItem(
                    description="Ramen",
                    category="Dining",
                    subcategory="Restaurants",
                    pre_tax_price=Decimal("1200"),
                    tax_amount=Decimal("0"),
                    final_price=Decimal("1200"),
                    tax_mode="exempt",
                )
            ],
            verified_total=Decimal("1200"),
            balance_before=Decimal("10000"),
            balance_after=Decimal("8800"),
            flow_direction="outgoing",
            is_canonical=True,
        )
        r_jpy = _commit_probe(tx_jpy, opening=Decimal("10000"), ev_files=[(ev_jpy, raw_png)])
        assert r_jpy["ok"] is True
        tx_kwd = TransactionRecord(
            transaction_id="04",
            account_id=acc_kwd.account_id,
            account_display_name=acc_kwd.display_name,
            currency="KWD",
            transaction_type="purchase",
            title="Kuwait Cafe",
            summary_description="3-dp KWD",
            primary_category="Dining",
            primary_subcategory="Cafés",
            local_date=date(2027, 1, 11),
            local_time=time(15, 0),
            country="Kuwait",
            income_cycle=cyc,
            items=[
                TransactionItem(
                    description="Arabic Coffee",
                    category="Dining",
                    subcategory="Cafés",
                    pre_tax_price=Decimal("12.345"),
                    tax_amount=Decimal("0.000"),
                    final_price=Decimal("12.345"),
                    tax_mode="exempt",
                )
            ],
            verified_total=Decimal("12.345"),
            balance_before=Decimal("100.000"),
            balance_after=Decimal("87.655"),
            flow_direction="outgoing",
            is_canonical=True,
        )
        r_kwd = _commit_probe(tx_kwd, opening=Decimal("100.000"))
        assert r_kwd["ok"] is True
        synchronize_master_workbook(p_paths, p_reg, 2027)
        ver_probe = verify_all_canonical_records(p_paths, p_reg)
        assert ver_probe["ok"] is True, json.dumps(ver_probe, indent=2, default=str)[:2000]

        # Offline recovery from HTML proof + JSON after original raw file is deleted (Scenario 120)
        raw_png.unlink()
        rec_out = probe_root / "restored_offline"
        rec_off = recover_from_proof_and_json(
            p_paths,
            p_paths.resolve_relative(r_jpy["html_proof"]),
            p_paths.resolve_relative(r_jpy["json_record"]),
            output_dir=rec_out,
        )
        assert rec_off["ok"] is True and rec_off["offline_verified"] is True and rec_off["json_cross_check_ok"] is True
        assert rec_off["extracted_files"][0]["sha256"] == raw_sha
        assert Path(rec_off["extracted_files"][0]["restored_file_path"]).read_bytes() == raw_bytes

        return {
            "ok": True,
            "elapsed_s": round(pytime.perf_counter() - t0, 3),
            "batch_a_csv_reconcile_and_overlap_dedup_ok": True,
            "batch_b_pending_hold_capture_ok": True,
            "batch_c_payroll_deduction_and_splits_ok": True,
            "batch_d_idempotent_retry_ok": True,
            "batch_d_iso4217_jpy_0dp_and_kwd_3dp_ok": True,
            "batch_d_offline_proof_recovery_sha256_ok": True,
        }
    finally:
        shutil.rmtree(probe_root, ignore_errors=True)


def _run_representative_evidence_libreoffice_cache_and_recovery(
    paths: ProjectPaths, registry: AccountRegistry, accounts: Sequence[AccountRecord]
) -> Dict[str, Any]:
    """Stage 6: Real offline PP-OCR (isolated subprocess), LibreOffice Calc recalculation,
    derived cache SHA-256 coherence & invalidation, and atomic interruption rollback safety.
    """
    tmp_img_dir = paths.temporary_dir / "stress_ocr_samples"
    ocr_res = _run_ocr_in_subprocess(tmp_img_dir)
    shutil.rmtree(tmp_img_dir, ignore_errors=True)
    samples = ocr_res["samples"]
    assert all(s["ok"] for s in samples), f"Offline PP-OCR failed on representative sample: {samples}"

    # 2. Representative real LibreOffice Calc recalculation cross-check on a canonical account workbook
    #    Pick A002 (D360 Subscriptions — moderate row count so LibreOffice finishes reliably under timeout!)
    sample_acc = next((a for a in accounts if a.account_id == "A002"), accounts[0])
    acc_dir = paths.account_folder(sample_acc.relative_folder)
    wb_candidates = sorted(acc_dir.glob("*/*.xlsx"))
    sample_wb = wb_candidates[-1]
    t_lo = pytime.perf_counter()
    lo_res = validate_workbook_formulas(sample_wb, use_libreoffice_if_available=True)
    lo_s = pytime.perf_counter() - t_lo
    assert lo_res.ok and lo_res.libreoffice_checked, f"LibreOffice check failed: {lo_res.errors[:5]}"

    # 3. Derived cache SHA-256 coherence check across sampled entries
    cache = load_derived_index_cache(paths)
    wb_cache_map = cache.get("workbooks") or {}
    checked_cnt = 0
    for rel_k, entry in list(wb_cache_map.items())[:25]:
        p = paths.resolve_relative(rel_k)
        assert p.exists() and sha256_file(p) == entry.get("sha256"), f"Cache SHA mismatch for {rel_k}"
        checked_cnt += 1

    # 4. Simulated mid-write interruption & atomic rollback verification (proves exact SHA-256 restoration!)
    t1 = pytime.perf_counter()
    orig_sha = sha256_file(sample_wb)
    sess = TemporaryRollbackSession(
        paths, tx_id="STRESS_INT", account_id=sample_acc.account_id,
        checkpoint_filename="checkpoint_duedate_STRESS_INT_OB1.json", session_prefix="stress_int"
    )
    sess.operation_type = "obligation_due_date_update"
    sess.start({"stress_test": True})
    sess.snapshot_existing_file(sample_wb)
    sess.update_stage("STAGED")
    sample_wb.write_bytes(b"SIMULATED_MID_WRITE_POWER_LOSS")
    assert sha256_file(sample_wb) != orig_sha
    rec = inspect_and_recover_interruption(paths, registry, auto_rollback_incomplete=True)
    assert rec["ok"] is True and rec["interrupted_found"] is True and rec["halt_required"] is False
    assert sha256_file(sample_wb) == orig_sha
    rec_s = pytime.perf_counter() - t1

    # 5. Representative Batch A-D lifecycle checks in an isolated temporary probe sandbox
    lifecycle_res = _run_representative_lifecycle_checks(paths.temporary_dir)

    return {
        "ocr_samples_run": len(samples),
        "ocr_all_ok": all(r["ok"] for r in samples),
        "ocr_elapsed_s": ocr_res["elapsed_s"],
        "samples": samples,
        "libreoffice_sample_workbook": paths.to_relative_posix(sample_wb),
        "libreoffice_checked": lo_res.libreoffice_checked,
        "libreoffice_formulas_verified": lo_res.formula_count,
        "libreoffice_elapsed_s": round(lo_s, 3),
        "derived_cache_entries_total": len(wb_cache_map),
        "derived_cache_sha_verified_sample": checked_cnt,
        "interruption_recovery_ok": True,
        "interruption_recovery_sha256_exact": True,
        "interruption_recovery_s": round(rec_s, 3),
        "representative_lifecycle_checks": lifecycle_res,
    }


def run_stress_benchmark(args: argparse.Namespace) -> Dict[str, Any]:
    workdir = Path(args.workdir).resolve()
    t_total_start = pytime.perf_counter()
    psutil.cpu_percent(interval=None)
    peak_rss = _rss_mb()

    def _track_mem() -> float:
        nonlocal peak_rss
        cur = _rss_mb()
        if cur > peak_rss:
            peak_rss = cur
        return cur

    print(
        f"=== STRESS TEST: N={args.count:,} distinct transactions across {args.years} years "
        f"(workers={args.workers}, master={args.sync_master_mode}) ===",
        flush=True,
    )
    print(f"Isolated workdir: {workdir}", flush=True)

    paths, registry, accounts = _init_stress_workspace(workdir)
    acc_by_id = {a.account_id: a for a in accounts}
    archive_dir = paths.master_records_dir / "Reservation Archives"
    archive_dir.mkdir(parents=True, exist_ok=True)

    # Stages 1 + 2 + 3 (Streaming year-by-year -> peak RSS stays < 250 MB even at 800,000 txs!)
    gen = _StreamingDatasetGenerator(args.count, args.years, accounts, start_year=2027, seed=20261221)
    t_gen_total = 0.0
    t_write_total = 0.0
    t_res_total = 0.0
    wb_write_count = 0
    wb_write_bytes = 0
    reservation_index: Dict[str, Any] = {}
    latest_year_reservations: List[Tuple[str, str, str, str, str, str]] = []

    max_inflight = max(args.workers * 2, 16)
    inflight_wb: set = set()
    inflight_res: set = set()

    def _drain_some(drain_all: bool = False) -> None:
        nonlocal wb_write_count, wb_write_bytes, t_write_total, t_res_total
        while inflight_wb and (drain_all or len(inflight_wb) >= max_inflight):
            tw_d = pytime.perf_counter()
            done_set = {next(as_completed(inflight_wb))} if not drain_all else set(as_completed(inflight_wb))
            for fut in done_set:
                inflight_wb.discard(fut)
                r = fut.result()
                wb_write_count += 1
                wb_write_bytes += r["size_bytes"]
            t_write_total += pytime.perf_counter() - tw_d
        while inflight_res and (drain_all or len(inflight_res) >= args.workers):
            tr_d = pytime.perf_counter()
            done_r = {next(as_completed(inflight_res))} if not drain_all else set(as_completed(inflight_res))
            for fut in done_r:
                inflight_res.discard(fut)
                rr = fut.result()
                reservation_index[rr["key"]] = rr["meta"]
            t_res_total += pytime.perf_counter() - tr_d

    t_stream_wall_start = pytime.perf_counter()
    with ProcessPoolExecutor(max_workers=args.workers) as ex:
        for y_idx in range(args.years):
            tg0 = pytime.perf_counter()
            yr, by_acct_cycle, acct_opening, yr_res = gen.generate_year(y_idx)
            t_gen_total += pytime.perf_counter() - tg0

            for acc in accounts:
                wb_path = paths.account_workbook(acc.relative_folder, yr)
                cyc_map = by_acct_cycle.get(acc.account_id, {})
                cycles_payload = [(cname, cyc_map[cname]) for cname in sorted(cyc_map.keys())]
                op_bal = acct_opening.get(acc.account_id, gen.opening_balances[acc.account_id])
                inflight_wb.add(
                    ex.submit(
                        _write_account_year_workbook_worker,
                        (str(wb_path), yr, acc.display_name, acc.currency, str(op_bal), cycles_payload),
                    )
                )
                _drain_some(drain_all=False)

            if y_idx < args.years - 1 and yr_res:
                arch_path = archive_dir / f"Reservations_{yr}.xlsx"
                inflight_res.add(
                    ex.submit(
                        _write_reservation_archive_worker,
                        (str(arch_path), str(yr), yr_res, str(paths.root)),
                    )
                )
            else:
                latest_year_reservations = yr_res

            del by_acct_cycle
            if (y_idx + 1) % 5 == 0 or (y_idx + 1) == args.years:
                print(
                    f"  [Stream {y_idx+1:2d}/{args.years}] Year {yr} queued | cum_txs={gen.tx_counter:,} "
                    f"done_wbs={wb_write_count}/330 wall={pytime.perf_counter()-t_stream_wall_start:.1f}s "
                    f"wb_MB={wb_write_bytes/(1024*1024):.1f} RSS={_track_mem()} MB",
                    flush=True,
                )
        _drain_some(drain_all=True)
    t_write_total = max(0.001, (pytime.perf_counter() - t_stream_wall_start) - t_gen_total)

    assert gen.tx_counter == args.count, f"Expected {args.count} distinct txs, generated {gen.tx_counter}"

    # Write latest year's active reservations + counter + archive index into Account Registry.xlsx
    tr0 = pytime.perf_counter()
    wb_reg = accelerate_workbook_styles(openpyxl.load_workbook(paths.account_registry))
    try:
        ws_res = wb_reg["Number Reservations"]
        next_r = ws_res.max_row + 1
        for tx_id, acc_id, st, d_str, t_str, fp in latest_year_reservations:
            next_r = (
                _append_reservation_row(
                    ws_res, tx_id, acc_id, st,
                    local_date_str=d_str, local_time_str=t_str, source_fingerprint=fp,
                    original_filenames=[], row_idx=next_r,
                )
                + 1
            )
        ws_state = wb_reg["System State"]
        for ri in range(3, ws_state.max_row + 1):
            k = str(ws_state.cell(row=ri, column=1).value or "").strip()
            if k == "Last Assigned Canonical Transaction Number":
                ws_state.cell(row=ri, column=2, value=str(gen.tx_counter))
            elif k == "Reservation Archive Index (JSON)":
                ws_state.cell(row=ri, column=2, value=json.dumps(reservation_index, sort_keys=True))
        atomic_save_workbook(wb_reg, paths.account_registry)
    finally:
        wb_reg.close()
    t_res_total += pytime.perf_counter() - tr0

    # Historical lookup benchmark across early (year 1), middle (year 15), and latest active year!
    sample_ids = [
        format_canonical_tx_id(1),
        format_canonical_tx_id(max(1, args.count // 2)),
        format_canonical_tx_id(args.count),
    ]
    lookups: Dict[str, Any] = {}
    for sid in sample_ids:
        lt0 = pytime.perf_counter()
        found = registry.get_reservation(sid, include_archives=True)
        dt_ms = round((pytime.perf_counter() - lt0) * 1000.0, 2)
        assert found is not None and found["status"] == "COMMITTED", f"Missing reservation {sid}"
        lookups[sid] = {"found": True, "latency_ms": dt_ms, "archive_key": found.get("archive_key")}

    total_archived_rows = sum(m["row_count"] for m in reservation_index.values())
    active_rows = len(latest_year_reservations)
    assert total_archived_rows + active_rows == args.count
    res_metrics = {
        "write_and_archive_s": round(t_res_total, 3),
        "archived_year_files": len(reservation_index),
        "archived_rows": total_archived_rows,
        "active_rows": active_rows,
        "total_verified_reservations": total_archived_rows + active_rows,
        "sample_lookups": lookups,
    }
    del latest_year_reservations
    gc.collect()
    print(
        f"[Stages 1-3 Done] Gen={t_gen_total:.2f}s | Write {wb_write_count} wbs ({wb_write_bytes/(1024*1024):.1f} MB)={t_write_total:.2f}s "
        f"({gen.gt_total_legs/max(t_write_total,1e-6):,.0f} legs/s) | Archives={res_metrics['archived_rows']:,}+{res_metrics['active_rows']:,} "
        f"lookups={lookups} | RSS={_track_mem()} MB",
        flush=True,
    )

    # Save prospective owner config
    as_of_date = date(2027 + args.years - 1, 12, 31)
    save_intelligence_config(
        paths,
        {
            "savings_goals": [
                {
                    "goal_id": "laptop_upgrade", "name": "Workstation Laptop", "currency": "MYR",
                    "target_amount": "5000.00", "original_target_amount": "4500.00",
                    "allocated_amount": "1500.00", "planned_cycle_contribution": "500.00",
                    "target_date": f"{2027 + args.years}-06-30", "linked_product_key": "faiza_basmati_rice",
                },
                {
                    "goal_id": "emergency_sar", "name": "Emergency Reserve (SAR)", "currency": "SAR",
                    "target_amount": "10000.00", "allocated_amount": "2000.00",
                    "planned_cycle_contribution": "400.00",
                },
            ],
            "future_commitments": [
                {"name": "Annual Insurance", "currency": "MYR", "amount": "600.00", "expected_date": f"{2027 + args.years - 1}-12-25", "category": "Health"},
            ],
            "fx_rates": {
                "SAR->MYR": {"rate": "1.18", "as_of": as_of_date.isoformat()},
                "PKR->MYR": {"rate": "0.016", "as_of": as_of_date.isoformat()},
            },
        },
    )

    # Capture ground truth & release generator state
    gen_gt = {
        "personal_net_spend": {k: money_str(v) for k, v in sorted(gen.gt_personal_net.items())},
        "gross_outflow": {k: money_str(v) for k, v in sorted(gen.gt_gross_outflow.items())},
        "verified_income": {k: money_str(v) for k, v in sorted(gen.gt_income.items())},
        "transfers": {k: money_str(v) for k, v in sorted(gen.gt_transfers.items())},
        "loans": {k: money_str(v) for k, v in sorted(gen.gt_loans.items())},
        "deposits_non_exp": {k: money_str(v) for k, v in sorted(gen.gt_deposits_non_exp.items())},
        "reimbursements_non_exp": {k: money_str(v) for k, v in sorted(gen.gt_reimb_non_exp.items())},
        "tx_type_counts": dict(sorted(gen.gt_tx_type_counts.items())),
    }
    gen_closing = {k: money_str(v) for k, v in gen.balances.items()}
    gen_travel_tl = {"LocationPeriods": gen.travel_periods}
    gen_total_txs = gen.tx_counter
    gen_total_legs = gen.gt_total_legs
    gen_multi_leg_events = gen.gt_multi_leg_events
    gen_multi_leg_legs = gen.gt_multi_leg_legs
    del gen
    gc.collect()

    # Stage 4: Full Parallel Readback & Formula Evaluation of ALL canonical `.xlsx` account workbooks!
    t0 = pytime.perf_counter()
    read_tasks = []
    for acc in accounts:
        acc_d = {
            "account_id": acc.account_id, "institution": acc.institution, "account_name": acc.account_name,
            "display_name": acc.display_name, "currency": acc.currency, "account_type": acc.account_type,
            "status": acc.status, "date_added": acc.date_added, "actual_opening_date": acc.actual_opening_date,
            "closing_date": acc.closing_date, "relative_folder": acc.relative_folder, "notes": acc.notes,
        }
        for yr in range(2027, 2027 + args.years):
            wb_path = paths.account_workbook(acc.relative_folder, yr)
            check_sem = yr in (2027, 2027 + args.years // 2, 2027 + args.years - 1)
            read_tasks.append((str(wb_path), acc_d, yr, str(paths.root), check_sem))

    entries: List[TxEntry] = []
    parsed_closing: Dict[str, Tuple[int, str]] = {}
    total_formulas_eval = 0
    formula_errors_all: List[str] = []
    semantic_errors_all: List[str] = []
    unique_tx_ids: set[str] = set()
    pre_scan_shas: Dict[Path, str] = {}
    pre_scan_occs: Dict[Path, List[Dict[str, Any]]] = {}
    derived_cache_wbs: Dict[str, Dict[str, Any]] = {}

    parsed_multi_leg_ids: set[str] = set()
    parsed_multi_leg_legs = 0
    # Limit concurrent read workers to min(workers, 6) so peak worker+parent RAM stays safely bounded!
    read_workers = min(args.workers, 6)
    with ProcessPoolExecutor(max_workers=read_workers) as ex:
        futs = [ex.submit(_parse_account_year_workbook_worker, task) for task in read_tasks]
        done_cnt = 0
        for fut in as_completed(futs):
            r = fut.result()
            done_cnt += 1
            total_formulas_eval += r["formula_count"]
            if not r["formula_ok"]:
                formula_errors_all.extend(r["formula_errors"][:5])
            if r["semantic_errors"]:
                semantic_errors_all.extend(r["semantic_errors"][:5])
            wb_key = Path(r["wb_path_str"]).resolve()
            pre_scan_shas[wb_key] = r["wb_sha"]
            pre_scan_occs[wb_key] = r["occs"]
            derived_cache_wbs[r["wb_rel"]] = {"sha256": r["wb_sha"], "occurrences": r["occs"]}
            acc_obj = acc_by_id[r["account_id"]]
            for tx in r["txs"]:
                entries.append(TxEntry(tx=tx, account=acc_obj, year=r["year"], workbook_rel=r["wb_rel"]))
                unique_tx_ids.add(tx.transaction_id)
                if tx.event_leg_count is not None and tx.event_leg_count >= 3:
                    parsed_multi_leg_ids.add(tx.transaction_id)
                    parsed_multi_leg_legs += 1
            if r["closing_balance"] is not None:
                prev_yr = parsed_closing.get(r["account_id"], (-1, ""))[0]
                if r["year"] >= prev_yr:
                    parsed_closing[r["account_id"]] = (r["year"], r["closing_balance"])
            if done_cnt % 66 == 0 or done_cnt == len(read_tasks):
                print(
                    f"  [Read {done_cnt:3d}/{len(read_tasks)}] legs={len(entries):,} formulas={total_formulas_eval:,} RSS={_track_mem()} MB",
                    flush=True,
                )

    t_read = pytime.perf_counter() - t0
    assert not formula_errors_all, f"Formula errors: {formula_errors_all[:5]}"
    assert not semantic_errors_all, f"Semantic errors: {semantic_errors_all[:5]}"
    assert len(unique_tx_ids) == gen_total_txs, f"Unique ID mismatch: {len(unique_tx_ids)} != {gen_total_txs}"
    assert len(entries) == gen_total_legs, f"Legs mismatch: {len(entries)} != {gen_total_legs}"
    assert gen_multi_leg_events > 0, "Multi-leg events were not generated in stress workload!"
    assert len(parsed_multi_leg_ids) == gen_multi_leg_events, (
        f"Multi-leg event count mismatch after canonical Excel readback: "
        f"{len(parsed_multi_leg_ids)} != {gen_multi_leg_events}"
    )
    assert parsed_multi_leg_legs == gen_multi_leg_legs, (
        f"Multi-leg ledger leg count mismatch after canonical Excel readback: "
        f"{parsed_multi_leg_legs} != {gen_multi_leg_legs}"
    )
    parsed_id_nums = sorted(int(tid) for tid in unique_tx_ids)
    id_gaps = 0
    if parsed_id_nums:
        if parsed_id_nums[0] != 1:
            id_gaps += parsed_id_nums[0] - 1
        for prev_n, cur_n in zip(parsed_id_nums, parsed_id_nums[1:]):
            if cur_n != prev_n + 1:
                id_gaps += cur_n - prev_n - 1
        if parsed_id_nums[-1] != gen_total_txs:
            id_gaps += abs(gen_total_txs - parsed_id_nums[-1])
    assert id_gaps == 0, f"Detected {id_gaps} canonical transaction ID gap(s)!"
    del parsed_id_nums

    balance_reconciled: Dict[str, str] = {}
    for aid, expected_bal in gen_closing.items():
        actual_bal = parsed_closing.get(aid, (-1, gen_closing[aid]))[1]
        assert actual_bal == expected_bal, f"Account {aid} balance mismatch: Excel={actual_bal} vs GT={expected_bal}"
        balance_reconciled[aid] = actual_bal

    print(
        f"[Stage 4 Done] Parsed {len(entries):,} legs ({len(unique_tx_ids):,} unique IDs), evaluated {total_formulas_eval:,} Excel formulas "
        f"(0 errors, 11/11 balances EXACT) in {t_read:.2f}s ({len(entries)/max(t_read,1e-6):,.0f} legs/s) | RSS={_track_mem()} MB",
        flush=True,
    )

    # Persist verified derived index cache (and release its huge in-memory occurrence dicts after Master sync!)
    save_derived_index_cache(paths, {"workbooks": derived_cache_wbs, "html_proofs": {}})
    del derived_cache_wbs
    gc.collect()

    # Stage 5: Master Synchronization (real synchronize_master_workbook validating global 800k uniqueness!)
    t0 = pytime.perf_counter()
    if args.sync_master_mode == "all":
        sync_years = list(range(2027, 2027 + args.years))
    elif args.sync_master_mode == "representative":
        sync_years = sorted({2027, 2027 + args.years // 2, 2027 + args.years - 1})
    else:
        sync_years = sorted({2027, 2027 + args.years - 1})

    pre_scan_bundle = {
        "wb_shas": pre_scan_shas,
        "empty_wb_shas": {},
        "wb_by_path": {},
        "occurrences_by_wb": pre_scan_occs,
    }
    master_results = []
    for sy in sync_years:
        st0 = pytime.perf_counter()
        sres = synchronize_master_workbook(
            paths,
            registry,
            sy,
            regenerate_json_from_excel=False,
            _pre_scan=pre_scan_bundle,
            use_libreoffice_if_available=False,
        )
        m_dt = round(pytime.perf_counter() - st0, 3)
        master_results.append(
            {
                "year": sy,
                "cycles": len(sres.get("cycles_synced") or []),
                "formula_count": sres.get("formula_count"),
                "elapsed_s": m_dt,
                "ok": bool(sres.get("ok", True)),
            }
        )
        print(
            f"  [Master {sy}] cycles={len(sres.get('cycles_synced') or [])} formulas={sres.get('formula_count'):,} in {m_dt:.2f}s | RSS={_track_mem()} MB",
            flush=True,
        )
    t_master = pytime.perf_counter() - t0
    del pre_scan_bundle, pre_scan_shas, pre_scan_occs, unique_tx_ids
    gc.collect()

    # Stage 6: Representative Offline PP-OCR (isolated subprocess) + LibreOffice + Cache Coherence + Interruption Recovery
    ocr_rec_metrics: Optional[Dict[str, Any]] = None
    if args.run_ocr_evidence:
        ocr_rec_metrics = _run_representative_evidence_libreoffice_cache_and_recovery(paths, registry, accounts)
        print(
            f"[Stage 6 Done] PP-OCR (3/3 ok={ocr_rec_metrics['ocr_all_ok']})={ocr_rec_metrics['ocr_elapsed_s']}s | "
            f"LibreOffice ({ocr_rec_metrics['libreoffice_formulas_verified']} formulas)={ocr_rec_metrics['libreoffice_elapsed_s']}s | "
            f"Rollback recovery={ocr_rec_metrics['interruption_recovery_s']}s | RSS={_track_mem()} MB",
            flush=True,
        )

    # Stage 7: All 10 Financial Intelligence Features + JSON/HTML-SVG/Native Excel Charts on ALL N transactions!
    t0 = pytime.perf_counter()
    ds = build_dataset_from_records(
        project_root=paths.root,
        accounts=accounts,
        entries=entries,
        account_balances={aid: Decimal(b) for aid, b in balance_reconciled.items()},
        config=load_intelligence_config(paths),
        travel_timeline=gen_travel_tl,
        as_of_date=as_of_date,
        canonical_start_date=date(2026, 12, 21),
    )
    del entries
    gc.collect()
    t_ds = pytime.perf_counter() - t0
    print(f"[Stage 7a] Built IntelligenceDataset ({len(ds.canonical_entries):,} legs) in {t_ds:.2f}s | RSS={_track_mem()} MB", flush=True)

    feat_timings: Dict[str, float] = {}

    def _time_feat(name: str, fn):
        ft0 = pytime.perf_counter()
        out = fn()
        dt = round(pytime.perf_counter() - ft0, 3)
        feat_timings[name] = dt
        print(f"    Feature {name}: {dt:.3f}s | RSS={_track_mem()} MB", flush=True)
        return out

    f1 = _time_feat("1_spending_analysis", lambda: analyze_spending(ds))
    f3 = _time_feat("3_subscription_intelligence", lambda: analyze_subscriptions(ds))
    f2 = _time_feat("2_spending_forecasts", lambda: forecast_spending(ds, subscription_report=f3))
    f4 = _time_feat("4_personal_inflation", lambda: analyze_personal_inflation(ds))
    f9 = _time_feat("9_debt_intelligence", lambda: analyze_debts(ds))
    f5 = _time_feat("5_budget_recommendations", lambda: recommend_budgets(ds, subscription_report=f3, inflation_report=f4, debt_report=f9))
    f6 = _time_feat("6_anomaly_detection", lambda: detect_anomalies(ds, subscription_report=f3))
    f7 = _time_feat("7_travel_expenditure_analysis", lambda: analyze_travel_expenditure(ds))
    f8 = _time_feat("8_financial_forecasting", lambda: forecast_financial_position(ds, spending_forecast_report=f2, subscription_report=f3, inflation_report=f4, debt_report=f9))
    f10 = _time_feat("10_savings_goals", lambda: analyze_savings_goals(ds, inflation_report=f4, budget_report=f5, financial_forecast_report=f8))

    # Exact cent-for-cent reconciliation against independent generator ground truth!
    recon_checks = {}
    for ccy, gt_net in gen_gt["personal_net_spend"].items():
        sp_ccy = f1["currencies"][ccy]["totals"]
        assert sp_ccy["personal_net_spend"] == gt_net, f"{ccy} personal_net mismatch: Intel={sp_ccy['personal_net_spend']} vs GT={gt_net}"
        assert sp_ccy["gross_outflow"] == gen_gt["gross_outflow"][ccy], f"{ccy} gross mismatch: Intel={sp_ccy['gross_outflow']} vs GT={gen_gt['gross_outflow'][ccy]}"
        assert sp_ccy["verified_income_total"] == gen_gt["verified_income"][ccy], f"{ccy} income mismatch: Intel={sp_ccy['verified_income_total']} vs GT={gen_gt['verified_income'][ccy]}"
        cat_sum = sum((Decimal(c["personal_net_spend"]) for c in f1["currencies"][ccy]["by_category"]), ZERO)
        assert money_str(cat_sum) == gt_net, f"{ccy} category sum {cat_sum} != personal_net {gt_net}"
        recon_checks[ccy] = {
            "personal_net_spend": gt_net,
            "gross_outflow": gen_gt["gross_outflow"][ccy],
            "verified_income": gen_gt["verified_income"][ccy],
            "category_sum_exact": True,
        }

    # Free dataset before serializing huge JSON/HTML/XLSX bundle to keep peak RAM low
    hist_excl = len(ds.historical_entries)
    can_legs = len(ds.canonical_entries)
    del ds
    gc.collect()

    full_report = {
        "ok": True,
        "report_type": "money_and_accounting_financial_intelligence",
        "as_of_date": as_of_date.isoformat(),
        "canonical_authority": "individual_account_excel_workbooks_read_only",
        "offline_ai_free": True,
        "scan_errors": [],
        "historical_transactions_excluded": hist_excl,
        "canonical_transactions_analyzed": can_legs,
        "features": {
            "1_spending_analysis": f1,
            "2_spending_forecasts": f2,
            "3_subscription_intelligence": f3,
            "4_personal_inflation": f4,
            "5_budget_recommendations": f5,
            "6_anomaly_detection": f6,
            "7_travel_expenditure_analysis": f7,
            "8_financial_forecasting": f8,
            "9_debt_intelligence": f9,
            "10_savings_goals": f10,
        },
    }
    t0 = pytime.perf_counter()
    bundle = export_full_report_bundle(full_report, paths.master_records_dir / "Reports")
    t_export = round(pytime.perf_counter() - t0, 3)
    print(f"[Stage 7b] Exported JSON + HTML/SVG + Excel Charts bundle in {t_export:.3f}s | RSS={_track_mem()} MB", flush=True)

    acc_bytes, acc_files = _dir_size_bytes(workdir / "Accounts")
    master_bytes, master_files = _dir_size_bytes(workdir / "Master Records")
    tot_bytes, tot_files = _dir_size_bytes(workdir)
    t_total = round(pytime.perf_counter() - t_total_start, 3)
    cpu_pct_avg = psutil.cpu_percent(interval=None)

    summary = {
        "ok": True,
        "transactions_distinct": gen_total_txs,
        "account_ledger_legs": gen_total_legs,
        "multi_leg_events_distinct": gen_multi_leg_events,
        "multi_leg_ledger_legs": gen_multi_leg_legs,
        "years_spanned": args.years,
        "workers": args.workers,
        "total_wall_clock_s": t_total,
        "timings_s": {
            "generation": round(t_gen_total, 3),
            "canonical_excel_write": round(t_write_total, 3),
            "reservation_archiving": res_metrics["write_and_archive_s"],
            "canonical_excel_read_and_formula_eval": round(t_read, 3),
            "master_sync": round(t_master, 3),
            "dataset_build": round(t_ds, 3),
            "all_10_intelligence_features_total": round(sum(feat_timings.values()), 3),
            "intelligence_by_feature": feat_timings,
            "report_and_chart_export": t_export,
        },
        "throughput": {
            "generation_tx_per_s": round(gen_total_txs / max(t_gen_total, 1e-6), 1),
            "excel_write_legs_per_s": round(gen_total_legs / max(t_write_total, 1e-6), 1),
            "excel_read_and_formula_eval_legs_per_s": round(gen_total_legs / max(t_read, 1e-6), 1),
            "excel_formulas_evaluated": total_formulas_eval,
            "intelligence_all_10_tx_per_s": round(gen_total_txs / max(sum(feat_timings.values()), 1e-6), 1),
        },
        "reservations": res_metrics,
        "master_sync": master_results,
        "ocr_and_recovery": ocr_rec_metrics,
        "reconciliation": {
            "all_11_account_closing_balances_exact": True,
            "closing_balances_by_account": balance_reconciled,
            "unique_tx_ids_exact": True,
            "id_gaps": 0,
            "duplicate_tx_ids": 0,
            "formula_errors": 0,
            "semantic_errors": 0,
            "tx_type_counts": gen_gt["tx_type_counts"],
            "spending_reconciliation_by_currency": recon_checks,
            "exhaustive_vs_representative_scope": {
                "exhaustive_checks": [
                    f"Synthetic generation & independent Decimal ground truth across all {gen_total_txs:,} distinct transactions ({gen_total_legs:,} ledger legs including {gen_multi_leg_events:,} explicit 3-leg multi-currency events / {gen_multi_leg_legs:,} legs, {args.years} years, 11 accounts, 3 currencies)",
                    f"Canonical Excel workbook generation across all {wb_write_count} account-year workbooks",
                    f"Reservation archiving across all {res_metrics['archived_year_files']} archive workbooks + active registry ({res_metrics['total_verified_reservations']:,} rows)",
                    f"Canonical Excel full readback & deterministic Decimal formula evaluation across all {len(read_tasks)} account-year workbooks ({total_formulas_eval:,} formulas)",
                    "Contiguous canonical transaction ID verification (1..N, zero gaps, zero duplicates) and 11/11 account closing balance reconciliation",
                    "All 10 financial intelligence features + cent-exact spending reconciliation across 100% of canonical transactions",
                ],
                "representative_or_sampled_checks": [
                    f"Deep block-formula semantic audit on 3 representative years ({sorted({2027, 2027 + args.years // 2, 2027 + args.years - 1})})",
                    f"Master workbook rebuild & reconciliation on {args.sync_master_mode} years ({sync_years}) with global duplicate-ID scan across all {args.years} years",
                    "Reservation historical lookup latency sampled on 3 IDs (first, middle, last)",
                    "Offline PP-OCR on 3 synthetic receipts, LibreOffice Calc recalculation on 1 representative workbook (A002 latest year), derived-cache SHA-256 on 25 sampled workbooks, mid-write atomic rollback recovery on 1 representative workbook, and isolated Batch A-D lifecycle verification (CSV reconciliation & overlap dedup, pending hold->capture, payroll deduction & weighted/multi-payer splits, idempotent retry, 0-dp JPY & 3-dp KWD precision, offline HTML proof+JSON extraction)" if args.run_ocr_evidence else "Stage 6 OCR/LibreOffice/recovery skipped (--run-ocr-evidence not set)",
                ],
            },
        },
        "intelligence_highlights": {
            "spending_forecasts_by_currency": {
                c: {
                    "status": d.get("status"),
                    "target_cycle": d.get("target_cycle"),
                    "expected_cycle_total": (d.get("forecast_cycle_total") or {}).get("expected"),
                }
                for c, d in (f2.get("currencies") or {}).items()
            },
            "subscriptions_detected_by_currency": {
                c: d["totals"]["subscription_count"] for c, d in f3["currencies"].items()
            },
            "inflation_markets": {
                m: {
                    "inflation_pct": d["fixed_basket"]["personal_inflation_pct"],
                    "purchasing_power_pct": d["fixed_basket"]["purchasing_power_change_pct"],
                    "shrinkflation_alerts": len(d["shrinkflation_alerts"]),
                }
                for m, d in f4["markets"].items()
            },
            "budgets_by_currency": {
                c: {
                    "status": d.get("status"),
                    "target_cycle": d.get("target_cycle"),
                    "funding_status": (d.get("funding") or {}).get("funding_status"),
                    "all_reconciled": all((d.get("reconciliation") or {}).values()) if d.get("reconciliation") else None,
                }
                for c, d in (f5.get("currencies") or {}).items()
            },
            "anomalies_total": f6["summary"]["total_alerts"],
            "anomalies_by_rule": f6["summary"].get("by_rule"),
            "anomalies_detection_coverage": f6["summary"].get("detection_coverage"),
            "travel_countries": sorted(f7["countries"].keys()),
            "financial_forecast_by_currency": {
                c: {
                    "status": d.get("status"),
                    "starting_spendable": (d.get("starting_position") or {}).get("starting_spendable_balance"),
                    "runway_days_without_income": (d.get("runway_summary") or {}).get("runway_days_without_additional_income"),
                    "expected_ending_balance": ((d.get("scenarios") or {}).get("expected") or {}).get("final_projected_balance"),
                    "all_invariants_reconciled": (d.get("reconciliation") or {}).get("all_invariants_reconciled"),
                }
                for c, d in (f8.get("currencies") or {}).items()
            },
            "debts_by_currency": {
                c: {
                    "owed_to_owner_open": (d.get("summary") or {}).get("owed_to_owner_open"),
                    "owner_owes_open": (d.get("summary") or {}).get("owner_owes_open"),
                    "held_funds_for_others_open": (d.get("summary") or {}).get("held_funds_for_others_open"),
                    "total_obligation_count": (d.get("summary") or {}).get("total_obligation_count"),
                }
                for c, d in (f9.get("currencies") or {}).items()
            },
            "savings_goals_allocation_valid": f10["allocation_valid"],
            "savings_goals_by_currency": {
                c: {
                    "goal_count": (d.get("totals") or {}).get("goal_count"),
                    "total_allocated": (d.get("totals") or {}).get("total_allocated"),
                    "total_target": (d.get("totals") or {}).get("total_target"),
                    "all_invariants_reconciled": (d.get("reconciliation") or {}).get("all_invariants_reconciled"),
                }
                for c, d in (f10.get("currencies") or {}).items()
            },
        },
        "resources": {
            "peak_parent_rss_mb": peak_rss,
            "cpu_count_logical": os.cpu_count(),
            "avg_system_cpu_pct": cpu_pct_avg,
            "disk_accounts_mb": round(acc_bytes / (1024 * 1024), 2),
            "disk_master_and_archives_mb": round(master_bytes / (1024 * 1024), 2),
            "disk_total_mb": round(tot_bytes / (1024 * 1024), 2),
            "total_files_created": tot_files,
            "report_bundle_sizes_kb": {
                k: round(Path(v).stat().st_size / 1024, 1) for k, v in bundle.items()
            },
        },
    }

    if args.report_json:
        out_p = Path(args.report_json)
        out_p.parent.mkdir(parents=True, exist_ok=True)
        out_p.write_text(json.dumps(summary, indent=2), encoding="utf-8")

    print("\n=== STRESS BENCHMARK SUMMARY ===", flush=True)
    print(json.dumps(summary, indent=2), flush=True)
    return summary


def main() -> int:
    p = argparse.ArgumentParser(description="Money and Accounting Phase 5 Stress Test Harness")
    p.add_argument("--count", type=int, default=800000, help="Exact number of distinct transactions to process")
    p.add_argument("--years", type=int, default=30, help="Number of calendar years (default 30: 2027-2056)")
    p.add_argument("--workdir", required=True, help="Isolated temp directory outside repository")
    p.add_argument("--workers", type=int, default=min(10, max(1, (os.cpu_count() or 4) // 2)))
    p.add_argument("--sync-master-mode", choices=["boundary", "representative", "all"], default="representative")
    p.add_argument("--run-ocr-evidence", action="store_true")
    p.add_argument("--report-json", default=None)
    args = p.parse_args()
    run_stress_benchmark(args)
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
