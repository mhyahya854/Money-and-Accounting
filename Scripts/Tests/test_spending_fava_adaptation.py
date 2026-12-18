"""Focused Feature 1 (Spending Analysis) & Fava-Adaptation Verification Suite.

Independently verifies:
- Fava MIT-adapted primitives (`SimpleCounterInventory`, `Tree`, `hierarchy()`,
  `slice_entry_dates()`, `DateRange`, `Interval`, `dateranges()`,
  `compute_interval_totals()`, `compute_cumulative_linechart()`, `path_tester()`)
- Historical as-of-date isolation across `build_dataset_from_records()`,
  `load_intelligence_dataset()`, `filter_entries()`, account balances, and refunds
- Future-dated full/partial/unlinked refunds (1 Jan purchase / 10 Feb refund example)
- Cross-cycle shared payments, reimbursements, and friend-paid settlements
- Date-range boundary handling and binary-search slicing
- Multi-currency transfers (`currency_exchange` + same-currency `internal_transfer`)
  preserving both currency legs without double-counting or currency mixing
- Itemized transactions, mixed-category receipts, empty-item fallback, and
  essential / discretionary / financial-charge classifications
- Missing metadata honesty (unknown country, unspecified cycle, uncategorized fallback)
- Exact cent-for-cent reconciliation across categories, subcategories, Fava hierarchy
  tree, income cycles, calendar intervals, years, accounts, countries, and cumulative curve
- Chart & underlying-data consistency across JSON, offline SVG HTML, and derived Excel
  while keeping canonical Excel workbooks 100% byte-for-byte unchanged.
"""

from __future__ import annotations

import sys
from datetime import date, time
from decimal import Decimal
from pathlib import Path
from typing import Any, Dict, List

import openpyxl
import pytest

SCRIPTS_DIR = Path(__file__).resolve().parent.parent
if str(SCRIPTS_DIR) not in sys.path:
    sys.path.insert(0, str(SCRIPTS_DIR))

import Transaction as tx_module  # noqa: E402
from accounting_core.html_proof import sha256_file  # noqa: E402
from accounting_core.intelligence import (  # noqa: E402
    DateRange,
    DatedSpendingEvent,
    Day,
    InvalidDateRangeError,
    Month,
    Quarter,
    SimpleCounterInventory,
    Tree,
    TxEntry,
    Week,
    Year,
    analyze_spending,
    build_dataset_from_records,
    compute_cumulative_linechart,
    compute_interval_totals,
    dateranges,
    export_full_report_bundle,
    generate_full_intelligence_report,
    get_interval,
    load_intelligence_dataset,
    path_tester,
    slice_entry_dates,
)
from accounting_core.models import (  # noqa: E402
    AccountRecord,
    ObligationRecord,
    TransactionItem,
    TransactionRecord,
)
from test_financial_intelligence import _commit_payload, _init_isolated_workspace  # noqa: E402


def _acc(account_id: str, display: str, currency: str, *, opening_date: str | None = "2026-12-21") -> AccountRecord:
    return AccountRecord(
        account_id=account_id,
        institution=display.split()[0],
        account_name=display,
        display_name=display,
        currency=currency,
        account_type="Physical Cash" if "Cash" in display else "Bank",
        status="Active",
        date_added="2026-12-21",
        actual_opening_date=opening_date,
        relative_folder=f"Accounts/{account_id}",
    )


def _entry(
    acc: AccountRecord,
    tx_id: str,
    tx_type: str,
    d: date,
    amount: str,
    *,
    category: str = "Basic Needs",
    subcategory: str = "Groceries",
    flow: str = "outgoing",
    country: str = "Malaysia",
    cycle: str = "Cycle 1",
    items: List[TransactionItem] | None = None,
    obligations: List[ObligationRecord] | None = None,
    related_ids: List[str] | None = None,
    bal_before: str = "1000.00",
    bal_after: str = "900.00",
    t: time = time(12, 0),
    title: str = "Test Tx",
    is_canonical: bool | None = None,
) -> TxEntry:
    amt = Decimal(amount)
    if items is None:
        items = [
            TransactionItem(
                description=title,
                category=category,
                subcategory=subcategory,
                pre_tax_price=amt,
                tax_amount=Decimal("0.00"),
                final_price=amt,
                tax_mode="exempt",
            )
        ]
    tx = TransactionRecord(
        transaction_id=tx_id,
        account_id=acc.account_id,
        account_display_name=acc.display_name,
        currency=acc.currency,
        transaction_type=tx_type,
        flow_direction=flow,
        title=title,
        summary_description=title,
        primary_category=category,
        primary_subcategory=subcategory,
        local_date=d,
        local_time=t,
        country=country,
        income_cycle=cycle,
        items=items,
        verified_total=amt,
        balance_before=Decimal(bal_before),
        balance_after=Decimal(bal_after),
        obligations=obligations or [],
        related_transaction_ids=related_ids or [],
        is_canonical=is_canonical,
    )
    return TxEntry(tx=tx, account=acc, year=d.year, workbook_rel=f"Accounts/{acc.account_id}/{d.year}/{d.year}.xlsx")


def test_fava_primitives_inventory_tree_dates_slicing_and_linechart() -> None:
    """Verify adapted Fava primitives preserve exact upstream invariants without Fava/Beancount runtime deps."""
    # 1. SimpleCounterInventory currency isolation & automatic zero pruning
    inv = SimpleCounterInventory()
    assert inv.is_empty()
    inv.add("MYR", Decimal("100.00"))
    inv.add("SAR", Decimal("50.00"))
    inv.add("MYR", Decimal("-100.00"))
    assert "MYR" not in inv
    assert inv == {"SAR": Decimal("50.00")}
    inv2 = SimpleCounterInventory({"SAR": Decimal("25.00"), "PKR": Decimal("500.00")})
    combined = inv + inv2
    assert combined == {"SAR": Decimal("75.00"), "PKR": Decimal("500.00")}
    assert (-combined) == {"SAR": Decimal("-75.00"), "PKR": Decimal("-500.00")}

    # 2. Tree hierarchical rollup & sibling prefix non-collision (Fava test_core_tree & test_core_charts)
    leaf_invs = {
        "Basic Needs:Rice": SimpleCounterInventory({"MYR": Decimal("18.00")}),
        "Basic Needs:Dairy": SimpleCounterInventory({"MYR": Decimal("12.00"), "SAR": Decimal("15.00")}),
        "Other:Misc": SimpleCounterInventory({"MYR": Decimal("5.00")}),
        "Others:Gift": SimpleCounterInventory({"MYR": Decimal("7.00")}),
    }
    tree = Tree(leaf_invs)
    assert tree.get("Basic Needs").balance_children == {"MYR": Decimal("30.00"), "SAR": Decimal("15.00")}
    assert tree.get("").balance_children == {"MYR": Decimal("42.00"), "SAR": Decimal("15.00")}
    hier_myr = tree.hierarchy("", currency="MYR")
    assert hier_myr.balance_children == {"MYR": "42.00"}
    assert [c.name for c in hier_myr.children] == ["Basic Needs", "Other", "Others"]
    # path_tester must NEVER confuse "Other" with sibling "Others"
    is_other = path_tester("Other", with_children=True)
    assert is_other("Other") and is_other("Other:Misc") and not is_other("Others") and not is_other("Others:Gift")

    # 3. DateRange, Interval (Day/Week/Month/Quarter/Year), date.max safety, complete vs exact
    assert get_interval("monthly") is Month
    assert get_interval("quarterly") is Quarter
    assert get_interval("yearly") is Year
    assert get_interval("weekly") is Week
    assert get_interval("daily") is Day
    assert get_interval("bogus") is None
    with pytest.raises(InvalidDateRangeError):
        DateRange(date(2027, 1, 1), date(2027, 1, 1))
    assert Year.get_next(date.max) == date.max
    assert Month.get_next(date.max) == date.max
    assert Day.get_next(date.max) == date.max
    assert Month.number_of_days(date(2028, 2, 1)) == 29  # Leap year
    assert Month.number_of_days(date(2027, 2, 1)) == 28
    exact_ranges = dateranges(date(2027, 1, 15), date(2027, 3, 11), Month, complete=False)
    assert [(r.begin, r.end_inclusive) for r in exact_ranges] == [
        (date(2027, 1, 15), date(2027, 1, 31)),
        (date(2027, 2, 1), date(2027, 2, 28)),
        (date(2027, 3, 1), date(2027, 3, 10)),
    ]
    complete_ranges = dateranges(date(2027, 1, 15), date(2027, 3, 11), Month, complete=True)
    assert [(r.begin, r.end_inclusive) for r in complete_ranges] == [
        (date(2027, 1, 1), date(2027, 1, 31)),
        (date(2027, 2, 1), date(2027, 2, 28)),
        (date(2027, 3, 1), date(2027, 3, 31)),
    ]

    # 4. Binary-search slice_entry_dates, interval_totals cap + mixed-receipt gross attribution, and linechart zero-transition
    events = [
        DatedSpendingEvent(
            date(2027, 1, 5), "MYR", Decimal("50.00"), Decimal("100.00"),
            (("Other", Decimal("20.00"), Decimal("40.00")), ("Others", Decimal("30.00"), Decimal("60.00"))),
        ),
        DatedSpendingEvent(
            date(2027, 1, 5), "MYR", Decimal("25.00"), Decimal("25.00"),
            (("Others", Decimal("25.00"), Decimal("25.00")),),
        ),
        DatedSpendingEvent(date(2027, 1, 12), "MYR", Decimal("-75.00"), Decimal("0.00"), ()),
        DatedSpendingEvent(
            date(2027, 2, 2), "SAR", Decimal("40.00"), Decimal("40.00"),
            (("Other", Decimal("40.00"), Decimal("40.00")),),
        ),
    ]
    sliced = slice_entry_dates(events, date(2027, 1, 5), date(2027, 1, 12))
    assert len(sliced) == 2
    assert slice_entry_dates(events, date(2027, 2, 1), date(2027, 1, 1)) == []

    # Mixed-receipt category_filter="Other" must ONLY take Other's net (20) & gross (40), NOT Others' (30/60)!
    iv_jan, _, _ = compute_interval_totals(events, complete_ranges[:1], category_filter="Other", max_intervals=None)
    assert iv_jan[0].personal_net == {"MYR": Decimal("20.00")}
    assert iv_jan[0].gross_outflow == {"MYR": Decimal("40.00")}

    iv_rows, tot_iv, trunc = compute_interval_totals(events, complete_ranges, category_filter="Other", max_intervals=2)
    assert tot_iv == 3 and trunc is True and len(iv_rows) == 2  # Kept latest 2 (Feb, Mar)
    assert iv_rows[0].personal_net == {"SAR": Decimal("40.00")}

    lc = compute_cumulative_linechart(events)
    # 2027-01-05: MYR = 75.00 (merged same-day events); 2027-01-12: MYR explicitly drops to 0.00!
    assert [p.date for p in lc] == [date(2027, 1, 5), date(2027, 1, 12), date(2027, 2, 2)]
    assert lc[0].personal_net == {"MYR": Decimal("75.00")}
    assert lc[1].personal_net == {"MYR": Decimal("0.00")}
    assert lc[2].personal_net == {"SAR": Decimal("40.00")}


def test_as_of_date_isolation_future_refunds_and_balances_memory_and_excel(tmp_path: Path) -> None:
    """Reproduce & prove the exact prompt scenario (1 Jan purchase MYR 100, 10 Feb refund MYR 20)
    plus historical account balances, partial/unlinked refunds, and Excel-loaded datasets."""
    # --- Part A: In-memory canonical records ---
    acc = _acc("A006", "Maybank", "MYR", opening_date="2026-12-25")
    e_buy = _entry(
        acc, "01", "purchase", date(2027, 1, 1), "100.00",
        category="Clothing", subcategory="Shirts", cycle="Cycle 1",
        bal_before="1000.00", bal_after="900.00", title="Winter Coat",
    )
    e_ref_jan = _entry(
        acc, "02", "refund_partial", date(2027, 1, 20), "10.00",
        category="Refunds", subcategory="Partial Refund", flow="incoming", cycle="Cycle 1",
        related_ids=["01"], bal_before="900.00", bal_after="910.00", title="Small Adjustment Refund",
    )
    e_ref_feb = _entry(
        acc, "03", "refund_partial", date(2027, 2, 10), "20.00",
        category="Refunds", subcategory="Partial Refund", flow="incoming", cycle="Cycle 2",
        related_ids=["01"], bal_before="910.00", bal_after="930.00", title="Feb Partial Refund",
    )
    e_unlinked_feb = _entry(
        acc, "04", "refund_partial", date(2027, 2, 12), "5.00",
        category="Refunds", subcategory="Partial Refund", flow="incoming", cycle="Cycle 2",
        bal_before="930.00", bal_after="935.00", title="Feb Unlinked Refund",
    )
    all_entries = [e_buy, e_ref_jan, e_ref_feb, e_unlinked_feb]

    # 1) As of 2027-01-15: ONLY the Jan 1 purchase exists (neither refund happened yet!)
    # Even if a caller passes stale end-of-history balance 935.00, it must recompute to 900.00!
    ds_jan15 = build_dataset_from_records(
        project_root=tmp_path,
        accounts=[acc],
        entries=all_entries,
        account_balances={"A006": Decimal("935.00")},
        as_of_date=date(2027, 1, 15),
    )
    assert len(ds_jan15.canonical_entries) == 1
    assert ds_jan15.future_excluded_count == 3
    assert ds_jan15.account_balances["A006"] == Decimal("900.00")
    assert ds_jan15.refunds_by_original_tx == {}
    sp_jan15 = analyze_spending(ds_jan15)
    assert sp_jan15["future_excluded_count"] == 3
    assert sp_jan15["currencies"]["MYR"]["totals"]["gross_outflow"] == "100.00"
    assert sp_jan15["currencies"]["MYR"]["totals"]["refunds_applied"] == "0.00"
    assert sp_jan15["currencies"]["MYR"]["totals"]["personal_net_spend"] == "100.00"
    # filter_entries with end_date > as_of_date MUST still enforce dataset.as_of_date
    assert len(ds_jan15.filter_entries(start_date=date(2027, 1, 1), end_date=date(2027, 12, 31))) == 1

    # 2) As of 2027-01-31: Jan 1 purchase + Jan 20 refund MYR 10 ONLY; Feb 10 refund MYR 20 excluded!
    ds_jan31 = build_dataset_from_records(
        project_root=tmp_path, accounts=[acc], entries=all_entries, as_of_date=date(2027, 1, 31)
    )
    assert len(ds_jan31.canonical_entries) == 2
    assert ds_jan31.account_balances["A006"] == Decimal("910.00")
    sp_jan31 = analyze_spending(ds_jan31)
    assert sp_jan31["currencies"]["MYR"]["totals"]["gross_outflow"] == "100.00"
    assert sp_jan31["currencies"]["MYR"]["totals"]["refunds_applied"] == "10.00"
    assert sp_jan31["currencies"]["MYR"]["totals"]["personal_net_spend"] == "90.00"

    # 3) As of 2027-02-15: all verified refunds included -> 100 - 10 - 20 linked - 5 unlinked = 65.00 net
    ds_feb15 = build_dataset_from_records(
        project_root=tmp_path, accounts=[acc], entries=all_entries, as_of_date=date(2027, 2, 15)
    )
    assert len(ds_feb15.canonical_entries) == 4
    assert ds_feb15.account_balances["A006"] == Decimal("935.00")
    sp_feb15 = analyze_spending(ds_feb15)
    assert sp_feb15["currencies"]["MYR"]["totals"]["gross_outflow"] == "100.00"
    assert sp_feb15["currencies"]["MYR"]["totals"]["refunds_applied"] == "30.00"
    assert sp_feb15["currencies"]["MYR"]["totals"]["unlinked_refunds_deducted"] == "5.00"
    assert sp_feb15["currencies"]["MYR"]["totals"]["personal_net_spend"] == "65.00"

    # 4) As of 2026-12-26 (after opening_date 2026-12-25, before first tx 2027-01-01) -> opening balance 1000.00!
    ds_pre_tx = build_dataset_from_records(
        project_root=tmp_path, accounts=[acc], entries=all_entries, as_of_date=date(2026, 12, 26)
    )
    assert ds_pre_tx.canonical_entries == []
    assert ds_pre_tx.account_balances["A006"] == Decimal("1000.00")

    # 5) As of 2026-12-22 (BEFORE opening_date 2026-12-25) -> account not yet open (no balance)!
    ds_pre_open = build_dataset_from_records(
        project_root=tmp_path, accounts=[acc], entries=all_entries, as_of_date=date(2026, 12, 22)
    )
    assert ds_pre_open.account_balances.get("A006") is None

    # --- Part B: Real canonical Excel round-trip via load_intelligence_dataset() ---
    paths, reg, cat = _init_isolated_workspace(tmp_path / "excel_asof")
    _commit_payload(
        paths, reg, cat,
        {
            "account_id": "A006", "transaction_type": "purchase", "title": "Jan Coat",
            "local_date": "2027-01-01", "local_time": "10:00:00", "country": "Malaysia",
            "income_cycle": "Cycle 1", "opening_balance": "1000.00",
            "items": [{"description": "Coat", "category": "Clothing", "subcategory": "Shirts", "pre_tax_price": "100.00", "tax_amount": "0.00", "tax_mode": "exempt"}],
        },
    )
    _commit_payload(
        paths, reg, cat,
        {
            "account_id": "A006", "transaction_type": "refund_partial", "title": "Feb Refund",
            "local_date": "2027-02-10", "local_time": "11:00:00", "country": "Malaysia",
            "income_cycle": "Cycle 2", "related_transaction_ids": ["01"],
            "items": [{"description": "Partial refund", "category": "Refunds", "subcategory": "Partial Refund", "pre_tax_price": "20.00", "tax_mode": "not_applicable"}],
        },
    )
    wb_hashes_before = {p: sha256_file(p) for p in paths.root.rglob("*.xlsx")}

    ds_xl_jan = load_intelligence_dataset(paths, reg, as_of_date=date(2027, 1, 31))
    assert ds_xl_jan.account_balances["A006"] == Decimal("900.00")
    sp_xl_jan = analyze_spending(ds_xl_jan)
    assert sp_xl_jan["currencies"]["MYR"]["totals"]["personal_net_spend"] == "100.00"
    assert sp_xl_jan["currencies"]["MYR"]["totals"]["refunds_applied"] == "0.00"

    ds_xl_feb = load_intelligence_dataset(paths, reg, as_of_date=date(2027, 2, 15))
    assert ds_xl_feb.account_balances["A006"] == Decimal("920.00")
    sp_xl_feb = analyze_spending(ds_xl_feb)
    assert sp_xl_feb["currencies"]["MYR"]["totals"]["personal_net_spend"] == "80.00"
    assert sp_xl_feb["currencies"]["MYR"]["totals"]["refunds_applied"] == "20.00"

    for p, h in wb_hashes_before.items():
        assert sha256_file(p) == h, f"Canonical workbook modified by read-only spending analysis: {p}"


def test_paired_multicurrency_transfers_and_currency_isolation(tmp_path: Path) -> None:
    """Verify paired FX transfers preserve BOTH currency legs consistently without losing either leg
    or double-counting the transfer, regardless of account_id ordering or currency filter."""
    acc_sar = _acc("A001", "D360 Daily", "SAR")
    acc_myr1 = _acc("A006", "Maybank", "MYR")
    acc_myr2 = _acc("A007", "Touch 'n Go", "MYR")
    acc_pkr = _acc("A011", "Physical Cash PKR", "PKR")

    entries = [
        # FX #1 (Tx 01): SAR 100 out (A001) -> MYR 120 in (A006)
        _entry(acc_sar, "01", "currency_exchange", date(2027, 1, 5), "100.00", category="Transfers", subcategory="Currency Exchange", flow="outgoing", bal_before="1000.00", bal_after="900.00"),
        _entry(acc_myr1, "01", "currency_exchange", date(2027, 1, 5), "120.00", category="Transfers", subcategory="Currency Exchange", flow="incoming", bal_before="500.00", bal_after="620.00"),
        # FX #2 (Tx 02, reversed account order): MYR 50 out (A006) -> PKR 3200 in (A011)
        _entry(acc_myr1, "02", "currency_exchange", date(2027, 1, 8), "50.00", category="Transfers", subcategory="Currency Exchange", flow="outgoing", bal_before="620.00", bal_after="570.00"),
        _entry(acc_pkr, "02", "currency_exchange", date(2027, 1, 8), "3200.00", category="Transfers", subcategory="Currency Exchange", flow="incoming", bal_before="1000.00", bal_after="4200.00"),
        # Same-currency transfer (Tx 03): MYR 200 out (A006) -> MYR 200 in (A007) — MUST NOT double-count!
        _entry(acc_myr1, "03", "internal_transfer", date(2027, 1, 10), "200.00", category="Transfers", subcategory="Internal Transfer", flow="outgoing", bal_before="570.00", bal_after="370.00"),
        _entry(acc_myr2, "03", "internal_transfer", date(2027, 1, 10), "200.00", category="Transfers", subcategory="Internal Transfer", flow="incoming", bal_before="100.00", bal_after="300.00"),
        # Separate FX fee (Tx 04): SAR 5.00 financial charge — MUST count as SAR spending!
        _entry(acc_sar, "04", "financial_charge", date(2027, 1, 5), "5.00", category="Financial Charges", subcategory="FX Fees", flow="outgoing", bal_before="900.00", bal_after="895.00"),
    ]
    ds = build_dataset_from_records(
        project_root=tmp_path,
        accounts=[acc_sar, acc_myr1, acc_myr2, acc_pkr],
        entries=entries,
        as_of_date=date(2027, 1, 31),
    )
    sp_all = analyze_spending(ds)

    # Consolidated transfers counted strictly ONCE each (3 transfers total, NOT 6 legs!)
    assert sp_all["consolidated_transfers_total_count"] == 3
    by_tid = {t["transaction_id"]: t for t in sp_all["consolidated_transfers"]}
    assert by_tid["01"]["is_cross_currency"] is True and len(by_tid["01"]["legs"]) == 2
    assert by_tid["02"]["is_cross_currency"] is True and len(by_tid["02"]["legs"]) == 2
    assert by_tid["03"]["is_cross_currency"] is False and len(by_tid["03"]["legs"]) == 2

    # Every currency retains its own exact transfer leg(s) without mixing or double-counting
    assert sp_all["currencies"]["SAR"]["non_expenditure_movements"]["internal_transfers"] == {
        "amount": "100.00", "tx_count": 1, "tx_ids": ["01"]
    }
    assert sp_all["currencies"]["MYR"]["non_expenditure_movements"]["internal_transfers"] == {
        "amount": "370.00", "tx_count": 3, "tx_ids": ["01", "02", "03"]  # 120 + 50 + 200 (Tx03 counted ONCE!)
    }
    assert sp_all["currencies"]["PKR"]["non_expenditure_movements"]["internal_transfers"] == {
        "amount": "3200.00", "tx_count": 1, "tx_ids": ["02"]
    }
    # Zero ordinary expenditure from transfers; only separate SAR 5.00 FX fee counts as spending!
    assert sp_all["currencies"]["MYR"]["totals"]["personal_net_spend"] == "0.00"
    assert sp_all["currencies"]["PKR"]["totals"]["personal_net_spend"] == "0.00"
    assert sp_all["currencies"]["SAR"]["totals"]["personal_net_spend"] == "5.00"
    assert sp_all["currencies"]["SAR"]["totals"]["financial_charges_net_spend"] == "5.00"

    # Strict invariance between unfiltered and single-currency-filtered reports!
    for ccy in ("SAR", "MYR", "PKR"):
        sp_one = analyze_spending(ds, currency=ccy)
        assert sp_one["currencies"][ccy]["non_expenditure_movements"] == sp_all["currencies"][ccy]["non_expenditure_movements"]
        assert sp_one["currencies"][ccy]["totals"] == sp_all["currencies"][ccy]["totals"]


def test_cross_cycle_reimbursements_mixed_receipts_missing_info_and_full_reconciliation(tmp_path: Path) -> None:
    """Independently calculate and verify cross-cycle reimbursements, mixed-category receipts,
    itemized units, empty-item fallback, custom essential categories, missing metadata,
    date boundaries, and 100% chart/table/HTML/Excel parity."""
    acc = _acc("A006", "Maybank", "MYR")
    acc2 = _acc("A007", "Touch 'n Go", "MYR")

    entries = [
        # Tx 01 (Cycle 1, Jan 10): Mixed-category receipt MYR 100.00 (Basic Needs 40 + Dining 45 + Financial Charges 15)
        _entry(
            acc, "01", "purchase", date(2027, 1, 10), "100.00",
            category="Basic Needs", subcategory="Groceries", cycle="Cycle 1", country="Malaysia",
            items=[
                TransactionItem("Rice 2 kg", "Basic Needs", "Rice", Decimal("25.00"), Decimal("0.00"), Decimal("25.00"), product_key="rice_2kg", tax_mode="exempt"),
                TransactionItem("Milk 1 L", "Basic Needs", "Dairy", Decimal("15.00"), Decimal("0.00"), Decimal("15.00"), product_key="milk_1l", tax_mode="exempt"),
                TransactionItem("Cafe Lunch", "Dining", "Restaurants", Decimal("45.00"), Decimal("0.00"), Decimal("45.00"), product_key="cafe_lunch", tax_mode="exempt"),
                TransactionItem("Card Surcharge", "Financial Charges", "Card Fees", Decimal("15.00"), Decimal("0.00"), Decimal("15.00"), product_key="card_fee", tax_mode="not_applicable"),
            ],
            bal_before="2000.00", bal_after="1900.00", title="Mixed Supermarket & Cafe",
        ),
        # Tx 02 (Cycle 1, Jan 18): Shared dinner MYR 120.00 (owner pays 120, Ali owes 60 -> personal net 60)
        _entry(
            acc, "02", "shared_payment_i_paid", date(2027, 1, 18), "120.00",
            category="Dining", subcategory="Restaurants", cycle="Cycle 1", country="Malaysia",
            obligations=[ObligationRecord("OB-02-01", "receivable_shared", "Ali", "MYR", Decimal("60.00"))],
            bal_before="1900.00", bal_after="1780.00", title="Shared Dinner",
        ),
        # Tx 03 (Cycle 1, Jan 22): Friend paid taxi MYR 30.00 (non-monetary -> gross 0, personal net 30)
        _entry(
            acc, "03", "shared_payment_friend_paid", date(2027, 1, 22), "30.00",
            category="Transportation", subcategory="Taxi", flow="non_monetary", cycle="Cycle 1", country="Malaysia",
            obligations=[ObligationRecord("OB-03-01", "payable_shared", "Sami", "MYR", Decimal("30.00"))],
            bal_before="1780.00", bal_after="1780.00", title="Friend Paid Grab",
        ),
        # Tx 04 (Cycle 2, Feb 05): Cross-cycle reimbursement from Ali MYR 60.00 -> NOT income, NOT negative spend!
        _entry(
            acc, "04", "shared_payment_reimbursement", date(2027, 2, 5), "60.00",
            category="Shared Payments", subcategory="Reimbursement", flow="incoming", cycle="Cycle 2", country="Malaysia",
            bal_before="1780.00", bal_after="1840.00", title="Ali Reimbursement",
        ),
        # Tx 05 (Cycle 2, Feb 07): Cross-cycle repayment to Sami MYR 30.00 -> MUST NOT double-count taxi!
        _entry(
            acc, "05", "shared_payment_repayment_paid", date(2027, 2, 7), "30.00",
            category="Shared Payments", subcategory="Settlement", flow="outgoing", cycle="Cycle 2", country="Malaysia",
            bal_before="1840.00", bal_after="1810.00", title="Repay Sami",
        ),
        # Tx 06 (Cycle 2, Feb 14): Missing country, missing cycle, empty items list -> graceful fallback!
        _entry(
            acc2, "06", "purchase", date(2027, 2, 14), "25.00",
            category="", subcategory="", cycle="", country="",
            items=[],
            bal_before="300.00", bal_after="275.00", title="Mystery Expense",
        ),
        # Tx 07 (Cycle 2, Feb 20): Repeat purchase of rice_2kg at 27.00 (tests product min/max/avg!)
        _entry(
            acc, "07", "purchase", date(2027, 2, 20), "27.00",
            category="Basic Needs", subcategory="Rice", cycle="Cycle 2", country="Malaysia",
            items=[TransactionItem("Rice 2 kg", "Basic Needs", "Rice", Decimal("27.00"), Decimal("0.00"), Decimal("27.00"), product_key="rice_2kg", tax_mode="exempt")],
            bal_before="1810.00", bal_after="1783.00", title="Rice Refill",
        ),
    ]

    # Hand-calculated totals as of 2027-02-28:
    # Gross outflow: Tx01(100) + Tx02(120) + Tx03(0 non-monetary) + Tx06(25) + Tx07(27) = 272.00
    # Personal net:  Tx01(100) + Tx02(60)  + Tx03(30)             + Tx06(25) + Tx07(27) = 242.00
    # Categories:
    #   Basic Needs: 25 + 15 + 27 = 67.00 (Rice 52.00, Dairy 15.00) [essential]
    #   Dining:      45 + 60      = 105.00                          [discretionary]
    #   Transportation: 30.00                                       [essential]
    #   Financial Charges: 15.00                                    [financial_charge]
    #   Uncategorized: 25.00                                        [discretionary]
    # Essential = 67 + 30 = 97.00; Discretionary = 105 + 25 = 130.00; Financial Charges = 15.00; Sum = 242.00!
    ds = build_dataset_from_records(
        project_root=tmp_path, accounts=[acc, acc2], entries=entries, as_of_date=date(2027, 2, 28)
    )
    sp = analyze_spending(ds, interval="month")
    myr = sp["currencies"]["MYR"]
    t = myr["totals"]

    assert t["gross_outflow"] == "272.00"
    assert t["personal_net_spend"] == "242.00"
    assert t["friend_shares_fronted"] == "60.00"
    assert t["essential_net_spend"] == "97.00"
    assert t["discretionary_net_spend"] == "130.00"
    assert t["financial_charges_net_spend"] == "15.00"
    assert t["verified_income_total"] == "0.00"
    assert t["spending_tx_count"] == 5
    assert myr["non_expenditure_movements"]["reimbursements_and_advances"]["amount"] == "90.00"

    # Cross-cycle stability: Cycle 1 net = 100 + 60 + 30 = 190.00 (both before & after Feb settlements!)
    ds_c1 = build_dataset_from_records(
        project_root=tmp_path, accounts=[acc, acc2], entries=entries, as_of_date=date(2027, 1, 31)
    )
    assert analyze_spending(ds_c1)["currencies"]["MYR"]["totals"]["personal_net_spend"] == "190.00"
    by_cyc = {c["income_cycle"]: c for c in myr["by_income_cycle"]}
    assert by_cyc["Cycle 1"]["personal_net_spend"] == "190.00"
    assert by_cyc["Cycle 2"]["personal_net_spend"] == "27.00"
    assert by_cyc["Unspecified Cycle"]["personal_net_spend"] == "25.00"

    # Missing metadata honesty
    by_ctry = {c["country"]: c for c in myr["by_country"]}
    assert by_ctry["Unknown"]["personal_net_spend"] == "25.00"
    by_cat = {c["category"]: c for c in myr["by_category"]}
    assert by_cat["Uncategorized"]["personal_net_spend"] == "25.00"
    assert by_cat["Basic Needs"]["tx_count"] == 2  # Mixed receipt counted ONCE for Basic Needs + Rice refill!

    # Product min/max/avg check (rice_2kg: 25.00 and 27.00 -> sum 52.00, avg 26.00)
    rice = next(p for p in myr["by_product"] if p["product_key"] == "rice_2kg")
    assert rice["unit_count"] == 2
    assert rice["personal_net_spend"] == "52.00"
    assert rice["avg_unit_paid"] == "26.00"
    assert rice["min_unit_paid"] == "25.00"
    assert rice["max_unit_paid"] == "27.00"

    # Full multi-axis reconciliation invariant (every breakdown & chart sums to 242.00!)
    expected_net = Decimal("242.00")
    assert sum((Decimal(c["personal_net_spend"]) for c in myr["by_category"]), Decimal("0")) == expected_net
    for c in myr["by_category"]:
        assert sum((Decimal(s["personal_net_spend"]) for s in c["subcategories"]), Decimal("0")) == Decimal(c["personal_net_spend"])
    assert Decimal(myr["category_hierarchy"]["balance_children"]["MYR"]) == expected_net
    assert sum((Decimal(c["personal_net_spend"]) for c in myr["by_income_cycle"]), Decimal("0")) == expected_net
    assert sum((Decimal(iv["personal_net_spend"]) for iv in myr["by_interval"]), Decimal("0")) == expected_net
    assert sum((Decimal(y["personal_net_spend"]) for y in myr["by_year"]), Decimal("0")) == expected_net
    assert sum((Decimal(a["personal_net_spend"]) for a in myr["by_account"]), Decimal("0")) == expected_net
    assert sum((Decimal(ct["personal_net_spend"]) for ct in myr["by_country"]), Decimal("0")) == expected_net

    # Chart & underlying-data consistency
    ch = sp["charts"]["MYR"]
    assert sum((Decimal(v) for v in ch["category_breakdown"]["personal_net_values"]), Decimal("0")) == expected_net
    assert sum((Decimal(v) for v in ch["interval_totals"]["personal_net_values"]), Decimal("0")) == expected_net
    assert ch["interval_totals"]["labels"] == ["2027-01", "2027-02"]
    assert ch["interval_totals"]["personal_net_values"] == ["190.00", "52.00"]
    assert ch["cumulative_spending"]["dates"] == ["2027-01-10", "2027-01-18", "2027-01-22", "2027-02-14", "2027-02-20"]
    assert ch["cumulative_spending"]["personal_net_cumulative"] == ["100.00", "160.00", "190.00", "215.00", "242.00"]
    assert ch["cumulative_spending"]["gross_outflow_cumulative"] == ["100.00", "220.00", "220.00", "245.00", "272.00"]

    # Date-range boundary filtering (exact inclusive bounds, single-day, inverted empty)
    sp_single = analyze_spending(ds, start_date=date(2027, 1, 18), end_date=date(2027, 1, 18), interval="day")
    assert sp_single["currencies"]["MYR"]["totals"]["personal_net_spend"] == "60.00"
    assert sp_single["charts"]["MYR"]["interval_totals"]["labels"] == ["2027-01-18"]
    sp_empty = analyze_spending(ds, start_date=date(2027, 2, 1), end_date=date(2027, 1, 1))
    assert sp_empty["currencies"] == {}

    # Custom essential_categories override
    ds_custom = build_dataset_from_records(
        project_root=tmp_path,
        accounts=[acc, acc2],
        entries=entries,
        config={"essential_categories": ["Basic Needs", "Dining"]},
        as_of_date=date(2027, 2, 28),
    )
    sp_custom = analyze_spending(ds_custom)
    assert sp_custom["currencies"]["MYR"]["totals"]["essential_net_spend"] == "172.00"  # 67 + 105
    assert sp_custom["currencies"]["MYR"]["totals"]["discretionary_net_spend"] == "55.00"  # 30 + 25

    # Derived HTML/SVG + Excel report bundle parity & zero external URLs
    full = generate_full_intelligence_report(ds, interval="month")
    bundle = export_full_report_bundle(full, tmp_path / "out_reports")
    html_text = Path(bundle["html_path"]).read_text(encoding="utf-8")
    cleaned_html = html_text.replace('xmlns="http://www.w3.org/2000/svg"', "")
    assert "http://" not in cleaned_html and "https://" not in cleaned_html
    assert "Interval Spending Totals (month, MYR)" in html_text
    assert "Cumulative Actual Spending (MYR)" in html_text

    wb = openpyxl.load_workbook(bundle["xlsx_path"], data_only=False)
    try:
        ws_sp = wb["1 Spending Analysis"]
        # Both Category PieChart and Interval BarChart rendered in sheet 1!
        assert len(ws_sp._charts) >= 2
        iv_vals: List[Decimal] = []
        in_iv = False
        for row in ws_sp.iter_rows(values_only=True):
            if row[0] == "Spending by Interval (month, MYR) — ACTUAL":
                in_iv = True
                continue
            if in_iv:
                if row[0] == "Period":
                    continue
                if row[0] is None:
                    break
                iv_vals.append(Decimal(str(row[3])))
        assert sum(iv_vals, Decimal("0")).quantize(Decimal("0.01")) == expected_net
    finally:
        wb.close()

    # Invalid interval rejected cleanly
    with pytest.raises(ValueError, match="Unsupported interval"):
        analyze_spending(ds, interval="fortnight")

    # CLI --interval flag parses & defaults cleanly
    parser = tx_module.build_arg_parser()
    args = parser.parse_args(["--command", "intelligence", "--intel-feature", "spending", "--interval", "quarter"])
    assert args.interval == "quarter"
