"""Focused Feature 4 (Personal Inflation, Purchasing Power, and Goal Repricing) Verification Suite.

Independently verifies every Feature 4 requirement with exact Decimal assertions:
- Unit conversions (mass, volume, count, length, energy/utilities, billing periods, stays, trips,
  explicit service units) and false-positive guards (telecom labels, model numbers, storage, screens)
- Multi-pack purchases & package size vs purchased quantity (6 bottles of 330 ml vs 2 L, 2x500g vs 1kg,
  1 package vs multiple identical packages)
- Exact, strongly-supported inferred, owner-confirmed equivalent, unverified, and incompatible product tiers
- Fixed-basket Laspeyres math (RM200 -> RM245: +22.50% inflation vs -18.37% purchasing power),
  allowance purchasing power, and matched-basket vs complete cost-of-living distinction
- Period selection & validation: income cycles, explicit dates, annual/YTD, historical cutoff isolation,
  latest verified comparable period, incomplete cycles, intra-cycle splits, and rejection of invalid/reversed/
  overlapping/partial/nonexistent periods without silent default substitution
- Correct quote handling: own source identity, explicit verified quote_date (never fabricated), excluded from
  actual comparison spend & consumption volume, quote share disclosed, chronological latest selection,
  future-dated/invalid/undated/conflicting quote handling
- Exact 3-term spend reconciliation (price + quantity + interaction == actual spend change, RM20 -> RM36 = RM16)
  plus overlapping sub-drivers (tax, discounts, promo, service charges, FX), bank fees, shared 3-way splits,
  and full/partial refunds
- Shrinkflation detection (1 kg RM10 -> 800 g RM10 = -20% size, +25% unit price) vs non-shrinkflation
  (multi-pack vs single bottle, coexisting baseline sizes, distinct half-size SKU, equivalent brand switch)
- Honest coverage denominators (total relevant baseline expenditure including missing-size & unverified spend),
  stale observation flags, carried-forward price age disclosure in historical timelines
- Country & currency separation (Malaysia purchase via Saudi SAR account stays Malaysia; MYR/SAR/PKR never mixed;
  strict positive dated FX validation rejecting zero/negative/undated/future/malformed rates)
- Category-level cost of living (groceries, food/beverages, rent/accommodation, transport, utilities,
  Feature 3 subscription intelligence reuse including plan-change separation) and exclusion of deposits,
  loans, internal transfers, and cash withdrawals
- Goal repricing (RM3000 -> RM3300: 10 -> 11 cycles, RM330/cycle to keep timeline), strict variant/quantity/
  size/market/currency/chronological quote matching, fully-funded/reopened/zero-contrib edge cases, zero mutation
- JSON, offline HTML/SVG, derived Excel `4 Personal Inflation` chart/table parity, CLI flags, and read-only workbooks.
"""

from __future__ import annotations

import json
import sys
from datetime import date, time
from decimal import Decimal
from pathlib import Path
from typing import Any, Dict, List, Optional

import openpyxl
import pytest

SCRIPTS_DIR = Path(__file__).resolve().parent.parent
if str(SCRIPTS_DIR) not in sys.path:
    sys.path.insert(0, str(SCRIPTS_DIR))

import Transaction as tx_module  # noqa: E402
from accounting_core.html_proof import sha256_file  # noqa: E402
from accounting_core.intelligence import (  # noqa: E402
    TxEntry,
    analyze_personal_inflation,
    build_dataset_from_records,
    export_full_report_bundle,
    generate_full_intelligence_report,
    load_intelligence_dataset,
    normalize_measurement,
    parse_verified_size_text,
)
from accounting_core.models import (  # noqa: E402
    AccountRecord,
    ObligationRecord,
    TransactionItem,
    TransactionRecord,
)
from test_financial_intelligence import _commit_payload, _init_isolated_workspace  # noqa: E402


def _acc(account_id: str, institution: str, name: str, display: str, currency: str) -> AccountRecord:
    return AccountRecord(
        account_id=account_id,
        institution=institution,
        account_name=name,
        display_name=display,
        currency=currency,
        account_type="Bank",
        status="Active",
        date_added="2026-12-21",
        actual_opening_date="2026-12-21",
        relative_folder=f"Accounts/{account_id}",
    )


def _entry(
    acc: AccountRecord,
    tx_id: str,
    d: date,
    cycle: str,
    country: str,
    items: List[TransactionItem],
    *,
    tx_type: str = "purchase",
    title: str = "Tx",
    merchant: Optional[str] = None,
    verified_total: Optional[Decimal] = None,
    obligations: Optional[List[ObligationRecord]] = None,
    related_tx_ids: Optional[List[str]] = None,
    purchase_currency: Optional[str] = None,
    purchase_amount: Optional[Decimal] = None,
    exchange_rate: Optional[Decimal] = None,
    receipt_discount_total: Decimal = Decimal("0.00"),
    flow_direction: str = "",
) -> TxEntry:
    tot = verified_total if verified_total is not None else sum((it.final_price for it in items), Decimal("0.00"))
    cat = items[0].category if items else "Basic Needs"
    sub = items[0].subcategory if items else "Groceries"
    tx = TransactionRecord(
        transaction_id=tx_id,
        account_id=acc.account_id,
        account_display_name=acc.display_name,
        currency=acc.currency,
        transaction_type=tx_type,
        title=title,
        summary_description=title,
        primary_category=cat,
        primary_subcategory=sub,
        local_date=d,
        local_time=time(12, 0),
        country=country,
        income_cycle=cycle,
        merchant=merchant,
        items=items,
        verified_total=tot,
        balance_before=Decimal("10000.00"),
        balance_after=Decimal("10000.00") - tot,
        obligations=list(obligations or []),
        related_transaction_ids=list(related_tx_ids or []),
        purchase_currency=purchase_currency,
        purchase_amount=purchase_amount,
        exchange_rate=exchange_rate,
        receipt_discount_total=receipt_discount_total,
        flow_direction=flow_direction,
    )
    return TxEntry(tx, acc, d.year, f"{acc.relative_folder}/{d.year}/{d.year}.xlsx")


def test_unit_conversions_multipacks_and_false_positive_guards() -> None:
    """Verify exact conversions across physical/service dimensions, multipacks, and telecom/hardware rejection."""
    # Exact physical & utility/service conversions
    assert normalize_measurement(Decimal("500"), "g") == ("mass", "kg", Decimal("0.500000"))
    assert normalize_measurement(Decimal("1"), "kg") == ("mass", "kg", Decimal("1.000000"))
    assert normalize_measurement(Decimal("330"), "ml") == ("volume", "L", Decimal("0.330000"))
    assert normalize_measurement(Decimal("500"), "ml") == ("volume", "L", Decimal("0.500000"))
    assert normalize_measurement(Decimal("15"), "m3") == ("volume", "L", Decimal("15000.000000"))
    assert normalize_measurement(Decimal("250"), "cm") == ("length", "m", Decimal("2.500000"))
    assert normalize_measurement(Decimal("2"), "km") == ("length", "m", Decimal("2000.000000"))
    assert normalize_measurement(Decimal("120"), "kWh") == ("energy", "kWh", Decimal("120.000000"))
    assert normalize_measurement(Decimal("1"), "year") == ("billing_period", "month", Decimal("12.000000"))
    assert normalize_measurement(Decimal("1"), "quarter") == ("billing_period", "month", Decimal("3.000000"))
    assert normalize_measurement(Decimal("2"), "weeks") == ("billing_week", "week", Decimal("2.000000"))
    assert normalize_measurement(Decimal("3"), "nights") == ("stay_night", "night", Decimal("3.000000"))
    assert normalize_measurement(Decimal("1"), "trip") == ("trip", "trip", Decimal("1.000000"))
    assert normalize_measurement(Decimal("1"), "haircut") == ("service_unit", "service", Decimal("1.000000"))

    # Reject invalid/boolean/non-positive quantities
    assert normalize_measurement(Decimal("0"), "kg") is None
    assert normalize_measurement(Decimal("-1"), "L") is None
    assert normalize_measurement(True, "kg") is None  # type: ignore[arg-type]
    assert normalize_measurement(Decimal("1"), "bogus") is None

    # Multipacks & word phrases (6 bottles of 330 ml vs one two-litre bottle)
    assert parse_verified_size_text("Six bottles of 330 ml Cola") == (Decimal("1980"), "ml")
    assert parse_verified_size_text("6 bottles of 330 ml") == (Decimal("1980"), "ml")
    assert parse_verified_size_text("Mineral Water 6x330 ml") == (Decimal("1980"), "ml")
    assert parse_verified_size_text("330 ml x 6") == (Decimal("1980"), "ml")
    assert parse_verified_size_text("One two-litre bottle") == (Decimal("2"), "litre")
    assert parse_verified_size_text("USB-C Cable 2 m") == (Decimal("2"), "m")

    # Reject telecom labels, model numbers, storage capacity, screen & hardware specs
    assert parse_verified_size_text("Samsung S24 5G Case") is None
    assert parse_verified_size_text("Prepaid 5g mobile data plan") is None
    assert parse_verified_size_text("4G LTE Modem") is None
    assert parse_verified_size_text("MacBook Pro 16GB RAM 512GB SSD") is None
    assert parse_verified_size_text("Apple Watch 44mm Band") is None
    assert parse_verified_size_text("Canon 50mm Camera Lens") is None
    assert parse_verified_size_text("Audio 3.5mm Aux Jack") is None
    assert parse_verified_size_text("3M Command Strip") is None
    assert parse_verified_size_text("27 inch Monitor Display") is None
    # Legitimate physical weight beside a telecom label still parses cleanly
    assert parse_verified_size_text("5G Router 500g") == (Decimal("500"), "g")


def test_multipacks_package_vs_quantity_and_shrinkflation_boundaries(tmp_path: Path) -> None:
    """Verify multi-pack comparisons (6x330ml vs 2L, 2x500g vs 1kg, 1 pack vs 2 packs) and shrinkflation precision."""
    acc = _acc("A006", "Maybank", "Main", "Maybank", "MYR")
    entries = [
        # Cycle 1:
        # 1) Cola: 6 bottles of 330 ml (= 1.98 L) for RM 9.90 (RM 5.00/L)
        _entry(
            acc, "01", date(2027, 1, 5), "Cycle 1", "Malaysia",
            [TransactionItem("Cola 6 bottles of 330 ml", "Basic Needs", "Drinking Water", Decimal("9.90"), Decimal("0.00"), Decimal("9.90"), item_id="01.01", product_key="cola_orig", brand="ColaCo", unit_quantity=Decimal("6"), unit_of_measure="bottles", size="330 ml")],
        ),
        # 2) Oats: 2 packs of 500 g (= 1 kg) for RM 10.00 (RM 10.00/kg; per-pack = 500 g)
        _entry(
            acc, "02", date(2027, 1, 6), "Cycle 1", "Malaysia",
            [TransactionItem("Oats 2 packs", "Basic Needs", "Grains", Decimal("10.00"), Decimal("0.00"), Decimal("10.00"), item_id="02.01", product_key="oats_std", brand="OatCo", unit_quantity=Decimal("2"), unit_of_measure="packs", size="500 g")],
        ),
        # 3) Pasta: 1 kg bag for RM 10.00 -> shrinks in Cycle 2 to 800 g for RM 10.00 (TRUE shrinkflation!)
        _entry(
            acc, "03", date(2027, 1, 7), "Cycle 1", "Malaysia",
            [TransactionItem("Pasta 1 kg", "Basic Needs", "Grains", Decimal("10.00"), Decimal("0.00"), Decimal("10.00"), item_id="03.01", product_key="pasta_std", brand="PastaCo", unit_quantity=Decimal("1"), unit_of_measure="kg")],
        ),
        # 4) Sugar: both 1 kg (RM 5) and 500 g (RM 3) already coexisted in Cycle 1 -> NOT shrinkflation in Cycle 2!
        _entry(
            acc, "04", date(2027, 1, 8), "Cycle 1", "Malaysia",
            [
                TransactionItem("Sugar 1 kg", "Basic Needs", "Groceries", Decimal("5.00"), Decimal("0.00"), Decimal("5.00"), item_id="04.01", product_key="sugar_co", brand="SweetCo", unit_quantity=Decimal("1"), unit_of_measure="kg"),
                TransactionItem("Sugar 500 g", "Basic Needs", "Groceries", Decimal("3.00"), Decimal("0.00"), Decimal("3.00"), item_id="04.02", product_key="sugar_co", brand="SweetCo", unit_quantity=Decimal("500"), unit_of_measure="g"),
            ],
        ),
        # 5) Flour: 2 identical packages of 1 kg bought on one line in Cycle 1 (RM 8.00 = RM 4/kg, per-pack = 1 kg)
        _entry(
            acc, "05", date(2027, 1, 9), "Cycle 1", "Malaysia",
            [TransactionItem("Flour 2 packs", "Basic Needs", "Wheat", Decimal("8.00"), Decimal("0.00"), Decimal("8.00"), item_id="05.01", product_key="flour_std", brand="MillCo", unit_quantity=Decimal("2"), unit_of_measure="packs", size="1 kg")],
        ),
        # Cycle 2:
        # 1) Cola: 1 two-litre bottle (= 2.00 L) for RM 10.00 (RM 5.00/L -> 0.00% inflation, NOT shrinkflation!)
        _entry(
            acc, "06", date(2027, 2, 5), "Cycle 2", "Malaysia",
            [TransactionItem("Cola one two-litre bottle", "Basic Needs", "Drinking Water", Decimal("10.00"), Decimal("0.00"), Decimal("10.00"), item_id="06.01", product_key="cola_orig", brand="ColaCo")],
        ),
        # 2) Oats: 1 pack of 1 kg (= 1 kg) for RM 10.00 (RM 10.00/kg -> 0.00% inflation!)
        _entry(
            acc, "07", date(2027, 2, 6), "Cycle 2", "Malaysia",
            [TransactionItem("Oats 1 kg", "Basic Needs", "Grains", Decimal("10.00"), Decimal("0.00"), Decimal("10.00"), item_id="07.01", product_key="oats_std", brand="OatCo", unit_quantity=Decimal("1"), unit_of_measure="kg")],
        ),
        # 3) Pasta: 800 g for RM 10.00 (RM 12.50/kg -> -20.00% package size, +25.00% unit price -> SHRINKFLATION!)
        _entry(
            acc, "08", date(2027, 2, 7), "Cycle 2", "Malaysia",
            [TransactionItem("Pasta 800 g", "Basic Needs", "Grains", Decimal("10.00"), Decimal("0.00"), Decimal("10.00"), item_id="08.01", product_key="pasta_std", brand="PastaCo", unit_quantity=Decimal("800"), unit_of_measure="g")],
        ),
        # 4) Sugar: bought 500 g for RM 3.00 -> coexisted in baseline, NOT shrinkflation!
        _entry(
            acc, "09", date(2027, 2, 8), "Cycle 2", "Malaysia",
            [TransactionItem("Sugar 500 g", "Basic Needs", "Groceries", Decimal("3.00"), Decimal("0.00"), Decimal("3.00"), item_id="09.01", product_key="sugar_co", brand="SweetCo", unit_quantity=Decimal("500"), unit_of_measure="g")],
        ),
        # 5) Flour: bought 1 package of 1 kg for RM 4.40 (RM 4.40/kg -> per-pack STILL 1 kg, NOT shrinkflation!)
        _entry(
            acc, "10", date(2027, 2, 9), "Cycle 2", "Malaysia",
            [TransactionItem("Flour 1 kg", "Basic Needs", "Wheat", Decimal("4.40"), Decimal("0.00"), Decimal("4.40"), item_id="10.01", product_key="flour_std", brand="MillCo", unit_quantity=Decimal("1"), unit_of_measure="kg")],
        ),
    ]
    ds = build_dataset_from_records(project_root=tmp_path, accounts=[acc], entries=entries, as_of_date=date(2027, 2, 20))
    inf = analyze_personal_inflation(ds)
    mkt = inf["markets"]["Malaysia (MYR)"]
    by_pk = {m["product_key"]: m for m in mkt["comparable_items"]}

    assert by_pk["cola_orig"]["unit_price_change_pct"] == "0.00"
    assert by_pk["oats_std"]["unit_price_change_pct"] == "0.00"
    assert by_pk["flour_std"]["unit_price_change_pct"] == "10.00"
    assert by_pk["flour_std"]["shrinkflation_detected"] is False
    assert by_pk["sugar_co"]["shrinkflation_detected"] is False
    assert by_pk["pasta_std"]["shrinkflation_detected"] is True

    # ONLY pasta triggers shrinkflation, and it is explicitly marked observed (not confirmed manufacturer-wide)
    assert len(mkt["shrinkflation_alerts"]) == 1
    sf = mkt["shrinkflation_alerts"][0]
    assert sf["product_key"] == "pasta_std"
    assert sf["size_change_pct"] == "-20.00"
    assert sf["unit_price_increase_pct"] == "25.00"
    assert sf["is_confirmed_manufacturer_change"] is False
    assert sf["baseline_tx_id"] == "03"
    assert sf["current_tx_id"] == "08"


def test_five_product_matching_tiers_and_ambiguous_exclusion(tmp_path: Path) -> None:
    """Verify exact, strongly-supported inferred, owner-confirmed equivalent, unverified, and incompatible tiers."""
    acc = _acc("A006", "Maybank", "Main", "Maybank", "MYR")
    entries = [
        # Cycle 1
        _entry(
            acc, "01", date(2027, 1, 5), "Cycle 1", "Malaysia",
            [
                # 1) Verified exact via barcode (no product_key needed)
                TransactionItem("BrandX Tea 500 g", "Basic Needs", "Groceries", Decimal("10.00"), Decimal("0.00"), Decimal("10.00"), item_id="01.01", barcode="9550001112223", brand="BrandX", unit_quantity=Decimal("500"), unit_of_measure="g"),
                # 2) Strongly supported inferred (verified brand + specific description, no key/barcode)
                TransactionItem("Gardenia Wholemeal Bread 400 g", "Basic Needs", "Groceries", Decimal("4.00"), Decimal("0.00"), Decimal("4.00"), item_id="01.02", brand="Gardenia"),
                # 3) Owner-confirmed equivalent via config equivalent_products
                TransactionItem("Alpha Milk 1 L", "Basic Needs", "Dairy", Decimal("8.00"), Decimal("0.00"), Decimal("8.00"), item_id="01.03", product_key="alpha_milk", brand="Alpha", unit_quantity=Decimal("1"), unit_of_measure="L"),
                # 4) Ambiguous unverified generic description (no key, no barcode, no brand) -> MUST NOT enter verified basket!
                TransactionItem("Milk 1 L", "Basic Needs", "Dairy", Decimal("7.00"), Decimal("0.00"), Decimal("7.00"), item_id="01.04", unit_quantity=Decimal("1"), unit_of_measure="L"),
                # 5) Incompatible dimension attempt (mass vs volume on same product_key)
                TransactionItem("Honey 500 g", "Basic Needs", "Groceries", Decimal("20.00"), Decimal("0.00"), Decimal("20.00"), item_id="01.05", product_key="raw_honey", brand="BeeCo", unit_quantity=Decimal("500"), unit_of_measure="g"),
                # 6) Incompatible variant conflict (Full Cream vs Low Fat under same product_key without equivalent)
                TransactionItem("Farm Milk Full Cream 1 L", "Basic Needs", "Dairy", Decimal("9.00"), Decimal("0.00"), Decimal("9.00"), item_id="01.06", product_key="farm_milk", brand="Farm", unit_quantity=Decimal("1"), unit_of_measure="L"),
                # 7) Incompatible brand conflict under same product_key without equivalent tier
                TransactionItem("BrandA Oil 1 L", "Basic Needs", "Groceries", Decimal("12.00"), Decimal("0.00"), Decimal("12.00"), item_id="01.07", product_key="cooking_oil_x", brand="BrandA", unit_quantity=Decimal("1"), unit_of_measure="L"),
            ],
        ),
        # Cycle 2
        _entry(
            acc, "02", date(2027, 2, 5), "Cycle 2", "Malaysia",
            [
                TransactionItem("BrandX Tea 500 g", "Basic Needs", "Groceries", Decimal("11.00"), Decimal("0.00"), Decimal("11.00"), item_id="02.01", barcode="9550001112223", brand="BrandX", unit_quantity=Decimal("500"), unit_of_measure="g"),
                TransactionItem("Gardenia Wholemeal Bread 400 g", "Basic Needs", "Groceries", Decimal("4.40"), Decimal("0.00"), Decimal("4.40"), item_id="02.02", brand="Gardenia"),
                TransactionItem("Beta Milk 1 L", "Basic Needs", "Dairy", Decimal("9.00"), Decimal("0.00"), Decimal("9.00"), item_id="02.03", product_key="beta_milk", brand="Beta", unit_quantity=Decimal("1"), unit_of_measure="L"),
                TransactionItem("Milk 1 L", "Basic Needs", "Dairy", Decimal("14.00"), Decimal("0.00"), Decimal("14.00"), item_id="02.04", unit_quantity=Decimal("1"), unit_of_measure="L"),
                TransactionItem("Honey 500 ml", "Basic Needs", "Groceries", Decimal("22.00"), Decimal("0.00"), Decimal("22.00"), item_id="02.05", product_key="raw_honey", brand="BeeCo", unit_quantity=Decimal("500"), unit_of_measure="ml"),
                TransactionItem("Farm Milk Low Fat 1 L", "Basic Needs", "Dairy", Decimal("11.00"), Decimal("0.00"), Decimal("11.00"), item_id="02.06", product_key="farm_milk", brand="Farm", unit_quantity=Decimal("1"), unit_of_measure="L"),
                TransactionItem("BrandB Oil 1 L", "Basic Needs", "Groceries", Decimal("15.00"), Decimal("0.00"), Decimal("15.00"), item_id="02.07", product_key="cooking_oil_x", brand="BrandB", unit_quantity=Decimal("1"), unit_of_measure="L"),
            ],
        ),
    ]
    ds = build_dataset_from_records(
        project_root=tmp_path,
        accounts=[acc],
        entries=entries,
        config={"equivalent_products": {"alpha_milk": "fresh_milk_eq", "beta_milk": "fresh_milk_eq"}},
        as_of_date=date(2027, 2, 20),
    )
    inf = analyze_personal_inflation(ds)
    mkt = inf["markets"]["Malaysia (MYR)"]
    cls_by_pk = {m["product_key"]: m["match_classification"] for m in mkt["comparable_items"]}

    assert cls_by_pk == {
        "barcode_9550001112223": "verified_exact",
        "gardenia_wholemeal_bread": "strongly_supported_inferred",
        "alpha_milk": "owner_confirmed_equivalent",
    }
    assert any(u["product_key"] == "milk" and u["classification"] == "unverified_comparison" for u in mkt["unverified_comparisons"])
    incompat_pks = {x["product_key"] for x in mkt["incompatible_comparisons"]}
    assert {"raw_honey", "farm_milk", "cooking_oil_x"}.issubset(incompat_pks)

    # Exact-only vs equivalent separated cleanly; ambiguous RM7->RM14 milk excluded from verified basket!
    assert mkt["coverage"]["exact_match_items"] == 1
    assert mkt["coverage"]["inferred_match_items"] == 1
    assert mkt["coverage"]["equivalent_match_items"] == 1
    assert mkt["coverage"]["total_relevant_baseline_expenditure"] == "70.00"
    assert mkt["coverage"]["matched_baseline_expenditure"] == "22.00"
    assert mkt["coverage"]["spend_coverage_pct"] == "31.43"
    assert mkt["coverage"]["status"] == "partial_coverage"
    # Never implies full cost-of-living coverage when spend coverage < 50%
    assert mkt["fixed_basket"]["overall_cost_of_living_inflation_pct"] is None
    assert mkt["fixed_basket"]["exact_products_only"]["personal_inflation_pct"] == "10.00"


def test_fixed_basket_purchasing_power_exact_reconciliation_shared_and_refunds(tmp_path: Path) -> None:
    """Verify RM200->RM245 (+22.50% / -18.37% PP), RM20->RM36 exact 3-term reconciliation, 3-way shared split, bank fees, and refunds."""
    acc = _acc("A006", "Maybank", "Main", "Maybank", "MYR")
    entries = [
        # Regular allowance in Cycle 1 & Cycle 2 (unchanged RM 1000 -> allowance PP drops!)
        _entry(acc, "01", date(2027, 1, 1), "Cycle 1", "Malaysia", [TransactionItem("Allowance", "Income", "Regular Allowance", Decimal("1000.00"), None, Decimal("1000.00"), item_id="01.01")], tx_type="income_regular_allowance", flow_direction="incoming"),
        # Cycle 1:
        # Basket item A (RM 200 -> RM 245 example when isolated, let's check both Basket & RM20->RM36 separately below)
        # Here: Item 1 = 2 units @ RM10 = RM20 -> Cycle 2: 3 units @ RM12 = RM36 (diff RM16 = price 4 + qty 10 + interaction 2)
        _entry(
            acc, "02", date(2027, 1, 5), "Cycle 1", "Malaysia",
            [TransactionItem("Widget Pack 2 pcs", "Basic Needs", "Groceries", Decimal("20.00"), Decimal("0.00"), Decimal("20.00"), item_id="02.01", product_key="widget_a", brand="WCo", unit_quantity=Decimal("2"), unit_of_measure="pcs")],
        ),
        # 3-way shared rice: shelf RM 10.00 for 1 kg, friends owe 6.67 -> personal net = 3.33
        _entry(
            acc, "03", date(2027, 1, 6), "Cycle 1", "Malaysia",
            [TransactionItem("Rice 1 kg", "Basic Needs", "Rice", Decimal("10.00"), Decimal("0.00"), Decimal("10.00"), item_id="03.01", product_key="rice_shared3", brand="RCo", unit_quantity=Decimal("1"), unit_of_measure="kg")],
            tx_type="shared_payment_i_paid",
            obligations=[ObligationRecord("OB-03-01", "receivable_shared", "Friends", "MYR", Decimal("6.67"))],
        ),
        # Bank fee in Cycle 1 (RM 5.00) -> separated from consumption basket!
        _entry(
            acc, "04", date(2027, 1, 10), "Cycle 1", "Malaysia",
            [TransactionItem("ATM Fee", "Financial Charges", "Bank Fees", Decimal("5.00"), None, Decimal("5.00"), item_id="04.01")],
            tx_type="financial_charge",
        ),
        # Fully refunded purchase in Cycle 1 -> excluded completely!
        _entry(
            acc, "05", date(2027, 1, 11), "Cycle 1", "Malaysia",
            [TransactionItem("Bad Milk 1 L", "Basic Needs", "Dairy", Decimal("10.00"), Decimal("0.00"), Decimal("10.00"), item_id="05.01", product_key="bad_milk", brand="BCo", unit_quantity=Decimal("1"), unit_of_measure="L")],
        ),
        _entry(
            acc, "06", date(2027, 1, 12), "Cycle 1", "Malaysia",
            [TransactionItem("Full refund", "Refunds", "Full Refund", Decimal("10.00"), None, Decimal("10.00"), item_id="06.01")],
            tx_type="refund_full", related_tx_ids=["05"], flow_direction="incoming",
        ),
        # Cycle 2
        _entry(acc, "07", date(2027, 2, 1), "Cycle 2", "Malaysia", [TransactionItem("Allowance", "Income", "Regular Allowance", Decimal("1000.00"), None, Decimal("1000.00"), item_id="07.01")], tx_type="income_regular_allowance", flow_direction="incoming"),
        # Widget: 3 units @ RM12 = RM36 (with promo discount on receipt = 0; check exact reconciliation!)
        _entry(
            acc, "08", date(2027, 2, 5), "Cycle 2", "Malaysia",
            [TransactionItem("Widget Pack 3 pcs", "Basic Needs", "Groceries", Decimal("36.00"), Decimal("0.00"), Decimal("36.00"), item_id="08.01", product_key="widget_a", brand="WCo", unit_quantity=Decimal("3"), unit_of_measure="pcs")],
        ),
        # Solo rice at exact same shelf price RM 10.00/kg -> MUST be 0.00% inflation despite 3-way split rounding!
        _entry(
            acc, "09", date(2027, 2, 6), "Cycle 2", "Malaysia",
            [TransactionItem("Rice 1 kg", "Basic Needs", "Rice", Decimal("10.00"), Decimal("0.00"), Decimal("10.00"), item_id="09.01", product_key="rice_shared3", brand="RCo", unit_quantity=Decimal("1"), unit_of_measure="kg")],
        ),
        # Bank fee in Cycle 2 (RM 8.00)
        _entry(
            acc, "10", date(2027, 2, 10), "Cycle 2", "Malaysia",
            [TransactionItem("Card Fee", "Financial Charges", "Bank Fees", Decimal("8.00"), None, Decimal("8.00"), item_id="10.01")],
            tx_type="financial_charge",
        ),
    ]
    ds = build_dataset_from_records(project_root=tmp_path, accounts=[acc], entries=entries, as_of_date=date(2027, 2, 20))
    inf = analyze_personal_inflation(ds)
    mkt = inf["markets"]["Malaysia (MYR)"]
    by_pk = {m["product_key"]: m for m in mkt["comparable_items"]}

    # Exact Section 9 reconciliation: RM20 -> RM36 = +RM16 = price +4 + quantity +10 + interaction +2!
    wa = by_pk["widget_a"]
    assert wa["actual_spend_change"] == "16.00"
    assert wa["attribution"]["price_effect"] == "4.00"
    assert wa["attribution"]["consumption_quantity_effect"] == "10.00"
    assert wa["attribution"]["price_quantity_interaction_effect"] == "2.00"

    # 3-way shared split shelf unit price stayed exact RM 10.00/kg (0.00% phantom inflation!)
    assert by_pk["rice_shared3"]["unit_price_change_pct"] == "0.00"

    # Market-level exact reconciliation & overlapping-drivers disclosure
    attr = mkt["attribution_summary"]
    assert attr["expenditure_decomposition_reconciled"] is True
    assert Decimal(attr["pure_price_effect"]) + Decimal(attr["consumption_quantity_effect"]) + Decimal(attr["price_quantity_interaction_effect"]) == Decimal(attr["actual_matched_spend_change"])
    assert attr["drivers_are_overlapping_not_additive"] is True

    # Bank fees & refunds & friend shares tracked separately
    exp = mkt["actual_expenditure_summary"]
    assert exp["baseline_bank_fees"] == "5.00"
    assert exp["comparison_bank_fees"] == "8.00"
    assert exp["bank_fees_change"] == "3.00"
    assert exp["baseline_refunds_applied"] == "10.00"
    assert exp["baseline_shared_friend_shares_excluded"] == "6.67"
    assert mkt["allowance_purchasing_power"] is not None
    assert Decimal(mkt["allowance_purchasing_power"]["real_allowance_purchasing_power_change_pct"]) < Decimal("0")

    # Separate clean check for exact Section 6 prompt example: RM200 -> RM245 (+22.50% inflation, -18.37% PP)
    entries_ex = [
        _entry(acc, "E1", date(2027, 1, 5), "Cycle 1", "Malaysia", [TransactionItem("Staple Basket 10 kg", "Basic Needs", "Rice", Decimal("200.00"), Decimal("0.00"), Decimal("200.00"), item_id="E1.01", product_key="staple_rice", brand="FCo", unit_quantity=Decimal("10"), unit_of_measure="kg")]),
        _entry(acc, "E2", date(2027, 2, 5), "Cycle 2", "Malaysia", [TransactionItem("Staple Basket 10 kg", "Basic Needs", "Rice", Decimal("245.00"), Decimal("0.00"), Decimal("245.00"), item_id="E2.01", product_key="staple_rice", brand="FCo", unit_quantity=Decimal("10"), unit_of_measure="kg")]),
    ]
    ds_ex = build_dataset_from_records(project_root=tmp_path, accounts=[acc], entries=entries_ex, as_of_date=date(2027, 2, 20))
    fb_ex = analyze_personal_inflation(ds_ex)["markets"]["Malaysia (MYR)"]["fixed_basket"]
    assert fb_ex["baseline_cost"] == "200.00"
    assert fb_ex["current_cost"] == "245.00"
    assert fb_ex["monetary_change"] == "45.00"
    assert fb_ex["personal_inflation_pct"] == "22.50"
    assert fb_ex["purchasing_power_change_pct"] == "-18.37"


def test_quotes_strict_handling_isolation_and_exclusion_from_actual_spend(tmp_path: Path) -> None:
    """Verify quotes never fabricate dates, never inherit historical tx IDs, never inflate actual spend, and respect chronology/conflicts."""
    acc = _acc("A006", "Maybank", "Main", "Maybank", "MYR")
    entries = [
        _entry(
            acc, "01", date(2027, 1, 5), "Cycle 1", "Malaysia",
            [
                TransactionItem("Rice 1 kg", "Basic Needs", "Rice", Decimal("10.00"), Decimal("0.00"), Decimal("10.00"), item_id="01.01", product_key="rice_a", brand="RCo", unit_quantity=Decimal("1"), unit_of_measure="kg"),
                TransactionItem("Olive Oil 1 L", "Basic Needs", "Groceries", Decimal("30.00"), Decimal("0.00"), Decimal("30.00"), item_id="01.02", product_key="olive_oil", brand="OCo", unit_quantity=Decimal("1"), unit_of_measure="L"),
                TransactionItem("Butter 250 g", "Basic Needs", "Dairy", Decimal("12.00"), Decimal("0.00"), Decimal("12.00"), item_id="01.03", product_key="butter_x", brand="BCo", unit_quantity=Decimal("250"), unit_of_measure="g"),
            ],
        ),
        _entry(
            acc, "02", date(2027, 2, 5), "Cycle 2", "Malaysia",
            [
                TransactionItem("Rice 1 kg", "Basic Needs", "Rice", Decimal("11.00"), Decimal("0.00"), Decimal("11.00"), item_id="02.01", product_key="rice_a", brand="RCo", unit_quantity=Decimal("1"), unit_of_measure="kg"),
            ],
        ),
    ]
    cfg = {
        "product_quotes": [
            # Chronologically newer quote put FIRST in config, older quote put SECOND -> MUST pick 2027-02-10 (RM 36), NOT insertion order!
            {"quote_id": "Q-NEW", "product_key": "olive_oil", "country": "Malaysia", "currency": "MYR", "price": "36.00", "unit_quantity": "1", "unit_of_measure": "L", "quote_date": "2027-02-10", "merchant": "Jaya"},
            {"quote_id": "Q-OLD", "product_key": "olive_oil", "country": "Malaysia", "currency": "MYR", "price": "33.00", "unit_quantity": "1", "unit_of_measure": "L", "quote_date": "2027-02-01", "merchant": "Jaya"},
            # Exact duplicate of Q-NEW -> safely deduplicated
            {"quote_id": "Q-NEW-DUP", "product_key": "olive_oil", "country": "Malaysia", "currency": "MYR", "price": "36.00", "unit_quantity": "1", "unit_of_measure": "L", "quote_date": "2027-02-10", "merchant": "Jaya"},
            # Future-dated quote (2027-03-01 > as_of 2027-02-20) -> MUST be excluded!
            {"quote_id": "Q-FUT", "product_key": "olive_oil", "country": "Malaysia", "currency": "MYR", "price": "99.00", "unit_quantity": "1", "unit_of_measure": "L", "quote_date": "2027-03-01"},
            # Undated quote -> MUST be rejected (never fabricate quote_date!)
            {"quote_id": "Q-NODATE", "product_key": "butter_x", "country": "Malaysia", "currency": "MYR", "price": "15.00", "unit_quantity": "250", "unit_of_measure": "g"},
            # Conflicting same-date quotes for butter_x -> MUST be rejected safely!
            {"quote_id": "Q-CONF1", "product_key": "butter_x", "country": "Malaysia", "currency": "MYR", "price": "14.00", "unit_quantity": "250", "unit_of_measure": "g", "quote_date": "2027-02-12"},
            {"quote_id": "Q-CONF2", "product_key": "butter_x", "country": "Malaysia", "currency": "MYR", "price": "16.00", "unit_quantity": "250", "unit_of_measure": "g", "quote_date": "2027-02-12"},
            # Negative price quote -> rejected
            {"quote_id": "Q-NEG", "product_key": "rice_a", "country": "Malaysia", "currency": "MYR", "price": "-5.00", "unit_quantity": "1", "unit_of_measure": "kg", "quote_date": "2027-02-10"},
        ]
    }
    ds = build_dataset_from_records(project_root=tmp_path, accounts=[acc], entries=entries, config=cfg, as_of_date=date(2027, 2, 20))
    inf = analyze_personal_inflation(ds)
    mkt = inf["markets"]["Malaysia (MYR)"]
    by_pk = {m["product_key"]: m for m in mkt["comparable_items"]}

    # Olive oil matched via Q-NEW (RM 36.00), NEVER attached Tx 01, NEVER added to actual comparison spend!
    assert "olive_oil" in by_pk
    oil = by_pk["olive_oil"]
    assert oil["current_price_source"] == "owner_supplied_quote"
    assert oil["comparison_tx_ids"] == []
    assert oil["comparison_quote_id"] == "Q-NEW"
    assert oil["comparison_quote_date"] == "2027-02-10"
    assert oil["actual_comparison_spend"] is None
    assert oil["fixed_basket_current_cost"] == "36.00"
    assert oil["attribution"]["consumption_quantity_effect"] is None

    # Actual comparison spend on basket items ONLY includes Rice (11.00), NOT quoted Olive Oil (36.00)!
    assert mkt["fixed_basket"]["actual_comparison_spend_on_basket_items"] == "11.00"
    assert mkt["fixed_basket"]["actual_purchases_only"]["baseline_cost"] == "10.00"
    assert mkt["fixed_basket"]["actual_purchases_only"]["current_cost"] == "11.00"
    assert mkt["fixed_basket"]["actual_purchases_only"]["personal_inflation_pct"] == "10.00"
    assert mkt["coverage"]["quoted_items"] == 1
    assert mkt["coverage"]["actual_receipt_items"] == 1
    assert mkt["coverage"]["quote_derived_current_basket_cost"] == "36.00"
    assert mkt["coverage"]["quote_share_of_matched_basket_pct"] == "76.60"  # 36 / (11 + 36)

    # Butter excluded because undated quote + conflicting same-date quotes rejected!
    assert "butter_x" not in by_pk
    reasons = {iss["reason"] for iss in inf["quote_validation_issues"]}
    assert {"future_dated_quote_excluded", "missing_quote_date", "non_positive_quote_price", "conflicting_same_date_quotes"}.issubset(reasons)


def test_periods_validation_annual_historical_cutoff_and_stale_timeline(tmp_path: Path) -> None:
    """Verify strict period validation, annual/YTD comparisons, historical cutoff isolation, and carried-forward stale timeline disclosure."""
    acc = _acc("A006", "Maybank", "Main", "Maybank", "MYR")
    entries = [
        # 2027 Cycle 1 (Jan 2027)
        _entry(
            acc, "01", date(2027, 1, 10), "Cycle 1", "Malaysia",
            [
                TransactionItem("Rice 1 kg", "Basic Needs", "Rice", Decimal("10.00"), Decimal("0.00"), Decimal("10.00"), item_id="01.01", product_key="rice_t", brand="RCo", unit_quantity=Decimal("1"), unit_of_measure="kg"),
                TransactionItem("Spice 100 g", "Basic Needs", "Spices", Decimal("5.00"), Decimal("0.00"), Decimal("5.00"), item_id="01.02", product_key="spice_t", brand="SCo", unit_quantity=Decimal("100"), unit_of_measure="g"),
            ],
        ),
        # 2027 Cycle 2 (Feb 2027) — Rice observed, Spice carried forward (fresh < 90d)
        _entry(
            acc, "02", date(2027, 2, 10), "Cycle 2", "Malaysia",
            [TransactionItem("Rice 1 kg", "Basic Needs", "Rice", Decimal("11.00"), Decimal("0.00"), Decimal("11.00"), item_id="02.01", product_key="rice_t", brand="RCo", unit_quantity=Decimal("1"), unit_of_measure="kg")],
        ),
        # 2027 Cycle 5 (Jun 2027, > 150 days after Jan!) — Rice observed, Spice carried forward STALE (> 90d)!
        _entry(
            acc, "03", date(2027, 6, 15), "Cycle 5", "Malaysia",
            [TransactionItem("Rice 1 kg", "Basic Needs", "Rice", Decimal("12.00"), Decimal("0.00"), Decimal("12.00"), item_id="03.01", product_key="rice_t", brand="RCo", unit_quantity=Decimal("1"), unit_of_measure="kg")],
        ),
        # 2028 Cycle 6 (Jan 2028) — Both Rice & Spice observed for annual comparison!
        _entry(
            acc, "04", date(2028, 1, 15), "Cycle 6", "Malaysia",
            [
                TransactionItem("Rice 1 kg", "Basic Needs", "Rice", Decimal("13.00"), Decimal("0.00"), Decimal("13.00"), item_id="04.01", product_key="rice_t", brand="RCo", unit_quantity=Decimal("1"), unit_of_measure="kg"),
                TransactionItem("Spice 100 g", "Basic Needs", "Spices", Decimal("6.00"), Decimal("0.00"), Decimal("6.00"), item_id="04.02", product_key="spice_t", brand="SCo", unit_quantity=Decimal("100"), unit_of_measure="g"),
            ],
        ),
    ]
    ds = build_dataset_from_records(project_root=tmp_path, accounts=[acc], entries=entries, as_of_date=date(2028, 2, 1))

    # 1. Invalid period arguments MUST fail closed (never silently fall back!)
    with pytest.raises(ValueError, match="all four dates"):
        analyze_personal_inflation(ds, baseline_start=date(2027, 1, 1), baseline_end=date(2027, 1, 31))
    with pytest.raises(ValueError, match="Reversed"):
        analyze_personal_inflation(ds, baseline_start=date(2027, 1, 31), baseline_end=date(2027, 1, 1), comparison_start=date(2027, 2, 1), comparison_end=date(2027, 2, 28))
    with pytest.raises(ValueError, match="overlap"):
        analyze_personal_inflation(ds, baseline_start=date(2027, 1, 1), baseline_end=date(2027, 2, 15), comparison_start=date(2027, 2, 1), comparison_end=date(2027, 2, 28))
    with pytest.raises(ValueError, match="both baseline_cycle and comparison_cycle"):
        analyze_personal_inflation(ds, baseline_cycle="Cycle 1")
    with pytest.raises(ValueError, match="distinct"):
        analyze_personal_inflation(ds, baseline_cycle="Cycle 1", comparison_cycle="Cycle 1")
    with pytest.raises(ValueError, match="starts after"):
        analyze_personal_inflation(ds, baseline_cycle="Cycle 5", comparison_cycle="Cycle 1")

    # 2. Nonexistent cycle -> period_not_found (NEVER silently falls back to defaults!)
    nf = analyze_personal_inflation(ds, baseline_cycle="Cycle 1", comparison_cycle="Cycle 99")
    assert nf["status"] == "period_not_found"
    assert nf["markets"] == {}

    # 3. Historical as_of_date isolation (as_of=2027-02-20 MUST NOT see Jun 2027 or 2028!)
    hist = analyze_personal_inflation(ds, as_of_date=date(2027, 2, 20))
    hist_mkt = hist["markets"]["Malaysia (MYR)"]
    assert hist_mkt["comparison_period"] == "Cycle 2"
    assert hist_mkt["fixed_basket"]["personal_inflation_pct"] == "10.00"  # Only Rice 10->11 matched by Feb 2027

    # 4. Annual comparison (2027 vs 2028 YTD)
    ann = analyze_personal_inflation(ds, baseline_year=2027, comparison_year=2028)
    ann_mkt = ann["markets"]["Malaysia (MYR)"]
    assert ann_mkt["baseline_period"] == "2027"
    assert "2028" in ann_mkt["comparison_period"]
    assert ann_mkt["period_comparability"]["comparison_is_complete"] is False
    assert any("partial" in w.lower() for w in ann["warnings"])

    # 5. Historical timeline explicitly discloses carried-forward count, age, and staleness!
    full_inf = analyze_personal_inflation(ds, stale_price_days=90)
    tl = full_inf["markets"]["Malaysia (MYR)"]["basket_timeline"]
    c5_pt = next(p for p in tl if p["period"] == "Cycle 5")
    assert c5_pt["fresh_items_observed"] == 1
    assert c5_pt["carried_forward_items"] == 1
    assert c5_pt["max_carried_forward_age_days"] > 90
    assert c5_pt["stale_carried_forward_items"] == 1
    assert c5_pt["freshness_status"] == "contains_stale_prices"


def test_country_currency_separation_fx_validation_categories_and_subscription_reuse(tmp_path: Path) -> None:
    """Verify Malaysia purchase on Saudi SAR account, strict FX validation, service units, Feature 3 sub reuse, and non-consumption exclusion."""
    acc_sar = _acc("A001", "D360", "Daily", "D360 Daily", "SAR")
    acc_sub = _acc("A002", "D360", "Subs", "D360 Online Subscriptions", "SAR")
    acc_myr = _acc("A006", "Maybank", "Main", "Maybank", "MYR")
    acc_pkr = _acc("A011", "Cash", "PKR", "Physical Cash PKR", "PKR")

    entries = [
        # Malaysia purchase paid via Saudi SAR account (country=Malaysia, acct=SAR, merchant=MYR) -> MUST stay Malaysia (SAR), NOT Saudi Arabia!
        _entry(
            acc_sar, "01", date(2027, 1, 5), "Cycle 1", "Malaysia",
            [TransactionItem("Coffee 1 kg", "Basic Needs", "Groceries", Decimal("40.00"), Decimal("0.00"), Decimal("40.00"), item_id="01.01", product_key="coffee_gl", brand="BeanCo", unit_quantity=Decimal("1"), unit_of_measure="kg", original_currency="MYR", original_amount=Decimal("44.00"))],
            purchase_currency="MYR", purchase_amount=Decimal("44.00"), exchange_rate=Decimal("0.9091"),
        ),
        _entry(
            acc_sar, "02", date(2027, 2, 5), "Cycle 2", "Malaysia",
            [TransactionItem("Coffee 1 kg", "Basic Needs", "Groceries", Decimal("44.00"), Decimal("0.00"), Decimal("44.00"), item_id="02.01", product_key="coffee_gl", brand="BeanCo", unit_quantity=Decimal("1"), unit_of_measure="kg", original_currency="MYR", original_amount=Decimal("44.00"))],
            purchase_currency="MYR", purchase_amount=Decimal("44.00"), exchange_rate=Decimal("1.00"),
        ),
        # Saudi Arabia actual local SAR purchase (same product -> geographic comparison against Malaysia!)
        _entry(
            acc_sar, "03", date(2027, 2, 6), "Cycle 2", "Saudi Arabia",
            [TransactionItem("Coffee 1 kg", "Basic Needs", "Groceries", Decimal("38.00"), Decimal("0.00"), Decimal("38.00"), item_id="03.01", product_key="coffee_gl", brand="BeanCo", unit_quantity=Decimal("1"), unit_of_measure="kg")],
        ),
        # Pakistan PKR purchase (strictly isolated currency)
        _entry(
            acc_pkr, "04", date(2027, 2, 7), "Cycle 2", "Pakistan",
            [TransactionItem("Coffee 1 kg", "Basic Needs", "Groceries", Decimal("3000.00"), Decimal("0.00"), Decimal("3000.00"), item_id="04.01", product_key="coffee_gl", brand="BeanCo", unit_quantity=Decimal("1"), unit_of_measure="kg")],
        ),
        # Category-level non-weight units in Malaysia (MYR): Rent (month), Electricity (kWh), Commute (trip)
        _entry(
            acc_myr, "05", date(2027, 1, 2), "Cycle 1", "Malaysia",
            [
                TransactionItem("Room Rent", "Housing", "Rent", Decimal("800.00"), Decimal("0.00"), Decimal("800.00"), item_id="05.01", product_key="room_rent", unit_quantity=Decimal("1"), unit_of_measure="month"),
                TransactionItem("TNB Electricity", "Housing", "Electricity", Decimal("100.00"), Decimal("0.00"), Decimal("100.00"), item_id="05.02", product_key="tnb_elec", unit_quantity=Decimal("200"), unit_of_measure="kWh"),
                TransactionItem("LRT Commute", "Transportation", "Train", Decimal("5.00"), Decimal("0.00"), Decimal("5.00"), item_id="05.03", product_key="lrt_commute", unit_quantity=Decimal("1"), unit_of_measure="trip"),
            ],
        ),
        _entry(
            acc_myr, "06", date(2027, 2, 2), "Cycle 2", "Malaysia",
            [
                TransactionItem("Room Rent", "Housing", "Rent", Decimal("850.00"), Decimal("0.00"), Decimal("850.00"), item_id="06.01", product_key="room_rent", unit_quantity=Decimal("1"), unit_of_measure="month"),
                TransactionItem("TNB Electricity", "Housing", "Electricity", Decimal("110.00"), Decimal("0.00"), Decimal("110.00"), item_id="06.02", product_key="tnb_elec", unit_quantity=Decimal("200"), unit_of_measure="kWh"),
                TransactionItem("LRT Commute", "Transportation", "Train", Decimal("5.50"), Decimal("0.00"), Decimal("5.50"), item_id="06.03", product_key="lrt_commute", unit_quantity=Decimal("1"), unit_of_measure="trip"),
            ],
        ),
        # Non-consumption movements in Malaysia (MYR) — MUST NEVER enter expenditure or coverage denominator!
        _entry(acc_myr, "07", date(2027, 1, 3), "Cycle 1", "Malaysia", [TransactionItem("Security Deposit", "Refundable Deposits", "Deposit Paid", Decimal("1600.00"), None, Decimal("1600.00"), item_id="07.01")], tx_type="deposit_paid"),
        _entry(acc_myr, "08", date(2027, 1, 4), "Cycle 1", "Malaysia", [TransactionItem("Loan to Friend", "Loans", "Lent", Decimal("500.00"), None, Decimal("500.00"), item_id="08.01")], tx_type="loan_lent"),
        _entry(acc_myr, "09", date(2027, 1, 5), "Cycle 1", "Malaysia", [TransactionItem("Transfer", "Transfers", "Internal Transfer", Decimal("400.00"), None, Decimal("400.00"), item_id="09.01")], tx_type="internal_transfer"),
        _entry(acc_myr, "10", date(2027, 1, 6), "Cycle 1", "Malaysia", [TransactionItem("ATM Cash", "Transfers", "Cash Withdrawal", Decimal("300.00"), None, Decimal("300.00"), item_id="10.01")], tx_type="cash_withdrawal"),
        # Feature 3 subscription reuse (monthly streaming sub with no kg/L unit -> compared per billing month!)
        _entry(acc_sub, "11", date(2027, 1, 1), "Cycle 1", "Saudi Arabia", [TransactionItem("StreamPlus Monthly", "Subscriptions", "Entertainment", Decimal("30.00"), Decimal("0.00"), Decimal("30.00"), item_id="11.01")], tx_type="subscription_individual", merchant="StreamPlus", title="StreamPlus"),
        _entry(acc_sub, "12", date(2027, 2, 1), "Cycle 2", "Saudi Arabia", [TransactionItem("StreamPlus Monthly", "Subscriptions", "Entertainment", Decimal("36.00"), Decimal("0.00"), Decimal("36.00"), item_id="12.01")], tx_type="subscription_individual", merchant="StreamPlus", title="StreamPlus"),
    ]
    cfg = {
        "fx_rates": {
            "PKR->SAR": {"rate": "-0.01", "as_of": "2027-02-01"},  # Negative -> rejected!
            "SAR->MYR": {"rate": "1.20"},  # Missing as_of -> rejected!
            "MYR->SAR": {"rate": "0.85", "as_of": "2027-06-01"},  # Future -> rejected!
            "BAD->SAR": {"rate": "not_a_number", "as_of": "2027-02-01"},  # Invalid -> rejected!
        }
    }
    ds = build_dataset_from_records(
        project_root=tmp_path,
        accounts=[acc_sar, acc_sub, acc_myr, acc_pkr],
        entries=entries,
        config=cfg,
        as_of_date=date(2027, 2, 20),
    )
    inf = analyze_personal_inflation(ds)

    # Malaysia purchase on Saudi SAR account is under Malaysia (SAR), merchant local MYR inflation = 0.00%, FX effect = +4.00 SAR!
    my_sar = inf["markets"]["Malaysia (SAR)"]
    assert my_sar["country"] == "Malaysia"
    assert my_sar["account_deduction_currency"] == "SAR"
    assert "MYR" in my_sar["merchant_billing_currencies_observed"]
    assert my_sar["comparable_items"][0]["attribution"]["merchant_local_price_change_pct"] == "0.00"
    assert my_sar["attribution_summary"]["fx_effect"] == "4.00"

    # Malaysia (MYR): Rent, Utilities, Transport all matched WITHOUT needing weight/volume; non-consumption excluded!
    my_myr = inf["markets"]["Malaysia (MYR)"]
    assert my_myr["coverage"]["total_relevant_baseline_expenditure"] == "905.00"  # 800 + 100 + 5 (deposits/loans/transfers/ATM excluded!)
    assert my_myr["coverage"]["spend_coverage_pct"] == "100.00"
    grp_map = {g["group"]: g for g in my_myr["by_cost_of_living_group"]}
    assert grp_map["accommodation_and_rent"]["inflation_pct"] == "6.25"  # 800 -> 850
    assert grp_map["utilities"]["inflation_pct"] == "10.00"  # 100 -> 110
    assert grp_map["transportation"]["inflation_pct"] == "10.00"  # 5 -> 5.50

    # Saudi Arabia (SAR): StreamPlus monthly subscription reused from Feature 3 (+20.00% per month!)
    sa_sar = inf["markets"]["Saudi Arabia (SAR)"]
    sub_items = [m for m in sa_sar["comparable_items"] if m["category"] == "Subscriptions"]
    assert len(sub_items) == 1
    assert sub_items[0]["current_price_source"] == "verified_subscription_schedule"
    assert sub_items[0]["base_unit"] == "month"
    assert sub_items[0]["unit_price_change_pct"] == "20.00"

    # Invalid FX rates strictly rejected and logged; geographic comparison keeps native currencies without fabricated FX!
    fx_reasons = {iss["reason"] for iss in inf["fx_validation_issues"]}
    assert {"non_positive_fx_rate", "missing_fx_as_of_date", "future_fx_rate_excluded", "invalid_fx_rate_format"}.issubset(fx_reasons)
    geo = inf["geographic_price_differences"][0]
    assert geo["optional_converted_comparison"] is None
    assert {e["country"] for e in geo["native_currency_prices"]} == {"Malaysia", "Pakistan", "Saudi Arabia"}


def test_goal_repricing_strict_matching_chronology_and_edge_cases(tmp_path: Path) -> None:
    """Verify Section 14 goal repricing example, variant/qty/market/chronology matching, edge cases, and zero config mutation."""
    acc = _acc("A006", "Maybank", "Main", "Maybank", "MYR")
    cfg_orig = {
        "product_quotes": [
            # Chronologically newer quote FIRST, older quote SECOND
            {"quote_id": "Q-LAP-NEW", "product_key": "laptop_pro", "country": "Malaysia", "currency": "MYR", "variant": "16gb_512gb", "price": "3300.00", "unit_quantity": "1", "unit_of_measure": "unit", "quote_date": "2027-02-15"},
            {"quote_id": "Q-LAP-OLD", "product_key": "laptop_pro", "country": "Malaysia", "currency": "MYR", "variant": "16gb_512gb", "price": "3150.00", "unit_quantity": "1", "unit_of_measure": "unit", "quote_date": "2027-01-15"},
            # Wrong variant (newer date, MUST be rejected!)
            {"quote_id": "Q-LAP-WRONGVAR", "product_key": "laptop_pro", "country": "Malaysia", "currency": "MYR", "variant": "32gb_1tb", "price": "4900.00", "unit_quantity": "1", "unit_of_measure": "unit", "quote_date": "2027-02-18"},
            # Wrong country (same currency, MUST be rejected!)
            {"quote_id": "Q-LAP-WRONGCTRY", "product_key": "laptop_pro", "country": "Singapore", "currency": "MYR", "variant": "16gb_512gb", "price": "4100.00", "unit_quantity": "1", "unit_of_measure": "unit", "quote_date": "2027-02-19"},
            # Future quote (> as_of 2027-02-20, MUST be rejected!)
            {"quote_id": "Q-LAP-FUTURE", "product_key": "laptop_pro", "country": "Malaysia", "currency": "MYR", "variant": "16gb_512gb", "price": "5000.00", "unit_quantity": "1", "unit_of_measure": "unit", "quote_date": "2027-04-01"},
            # Multi-quantity unit quote (RM 250 per unit -> goal requiring 2 units becomes RM 500!)
            {"quote_id": "Q-MON", "product_key": "desk_monitor", "country": "Malaysia", "currency": "MYR", "price": "250.00", "unit_quantity": "1", "unit_of_measure": "unit", "quote_date": "2027-02-10"},
        ],
        "savings_goals": [
            # Exact Section 14 prompt example: 3000 -> 3300, contrib 300, allocated 0 -> 10 -> 11 cycles, contrib to keep timeline = 330.00
            {
                "goal_id": "laptop_ex",
                "name": "Laptop Prompt Example",
                "currency": "MYR",
                "country": "Malaysia",
                "variant": "16gb_512gb",
                "linked_product_key": "laptop_pro",
                "unit_quantity": "1",
                "unit_of_measure": "unit",
                "target_amount": "3000.00",
                "original_target_amount": "3000.00",
                "allocated_amount": "0.00",
                "planned_cycle_contribution": "300.00",
            },
            # Required quantity = 2 units -> 2 * 250 = 500
            {
                "goal_id": "dual_monitors",
                "name": "Dual Monitors",
                "currency": "MYR",
                "country": "Malaysia",
                "linked_product_key": "desk_monitor",
                "required_quantity": "2",
                "unit_quantity": "1",
                "unit_of_measure": "unit",
                "target_amount": "400.00",
                "original_target_amount": "400.00",
                "allocated_amount": "100.00",
                "planned_cycle_contribution": "100.00",
            },
            # Fully funded goal
            {
                "goal_id": "funded_ok",
                "name": "Funded Goal",
                "currency": "MYR",
                "target_amount": "500.00",
                "original_target_amount": "500.00",
                "allocated_amount": "500.00",
                "planned_cycle_contribution": "100.00",
            },
            # Zero / missing contribution safely handled
            {
                "goal_id": "no_contrib",
                "name": "Zero Contrib Goal",
                "currency": "MYR",
                "target_amount": "1000.00",
                "original_target_amount": "1000.00",
                "allocated_amount": "200.00",
                "planned_cycle_contribution": "0.00",
            },
        ],
    }
    snapshot_before = json.dumps(cfg_orig, sort_keys=True)
    ds = build_dataset_from_records(project_root=tmp_path, accounts=[acc], entries=[], config=cfg_orig, as_of_date=date(2027, 2, 20))
    inf = analyze_personal_inflation(ds)
    by_gid = {g["goal_id"]: g for g in inf["goal_repricing_impacts"]}

    lap = by_gid["laptop_ex"]
    assert lap["selected_quote_id"] == "Q-LAP-NEW"
    assert lap["revised_target"] == "3300.00"
    assert lap["price_difference"] == "300.00"
    assert lap["price_difference_pct"] == "10.00"
    assert lap["remaining_amount_original"] == "3000.00"
    assert lap["remaining_amount_revised"] == "3300.00"
    assert lap["cycles_needed_original"] == 10
    assert lap["cycles_needed_revised"] == 11
    assert lap["additional_cycles_needed"] == 1
    assert lap["contribution_required_to_maintain_timeline"] == "330.00"
    assert lap["extra_contribution_per_cycle_to_keep_timeline"] == "30.00"
    assert lap["owner_approval_required_to_update_target"] is True
    rej_ids = {r["quote_id"] for r in lap["rejected_quotes"]}
    assert {"Q-LAP-WRONGVAR", "Q-LAP-WRONGCTRY"}.issubset(rej_ids)

    mon = by_gid["dual_monitors"]
    assert mon["revised_target"] == "500.00"
    assert mon["remaining_amount_revised"] == "400.00"

    funded = by_gid["funded_ok"]
    assert funded["funding_status"] == "fully_funded"
    assert funded["cycles_needed_original"] == 0
    assert funded["cycles_needed_revised"] == 0

    no_c = by_gid["no_contrib"]
    assert no_c["cycles_needed_original"] is None
    assert no_c["cycles_needed_revised"] is None
    assert no_c["contribution_required_to_maintain_timeline"] is None

    # Historical as_of_date (2027-01-20) selects Q-LAP-OLD (3150.00), NOT 2027-02-15 Q-LAP-NEW!
    inf_hist = analyze_personal_inflation(ds, as_of_date=date(2027, 1, 20))
    lap_hist = next(g for g in inf_hist["goal_repricing_impacts"] if g["goal_id"] == "laptop_ex")
    assert lap_hist["selected_quote_id"] == "Q-LAP-OLD"
    assert lap_hist["revised_target"] == "3150.00"

    # Zero mutation of savings goals config!
    assert json.dumps(cfg_orig, sort_keys=True) == snapshot_before


def test_reports_html_excel_parity_cli_and_readonly_workbooks(tmp_path: Path) -> None:
    """Verify JSON, offline HTML/SVG, derived Excel `4 Personal Inflation` parity, CLI flags, and zero canonical mutation."""
    paths, reg, cat = _init_isolated_workspace(tmp_path)
    _commit_payload(
        paths, reg, cat,
        {
            "account_id": "A006", "transaction_type": "purchase", "title": "C1 Groceries", "merchant": "Jaya",
            "local_date": "2027-01-05", "local_time": "10:00:00", "country": "Malaysia", "income_cycle": "Cycle 1",
            "opening_balance": "1000.00",
            "items": [
                {"description": "Faiza Rice 1 kg", "product_key": "faiza_rice", "brand": "Faiza", "unit_quantity": "1", "unit_of_measure": "kg", "category": "Basic Needs", "subcategory": "Rice", "pre_tax_price": "10.00", "tax_amount": "0.00", "tax_mode": "exempt"},
                {"description": "Fresh Milk 1 L", "product_key": "dl_milk", "brand": "Dutch Lady", "unit_quantity": "1", "unit_of_measure": "L", "category": "Basic Needs", "subcategory": "Dairy", "pre_tax_price": "8.00", "tax_amount": "0.00", "tax_mode": "exempt"},
                {"description": "Local Snack", "category": "Dining", "subcategory": "Takeaway", "pre_tax_price": "12.00", "tax_amount": "0.00", "tax_mode": "exempt"},
            ],
        },
    )
    _commit_payload(
        paths, reg, cat,
        {
            "account_id": "A006", "transaction_type": "purchase", "title": "C2 Groceries", "merchant": "Jaya",
            "local_date": "2027-02-05", "local_time": "10:00:00", "country": "Malaysia", "income_cycle": "Cycle 2",
            "items": [
                {"description": "Faiza Rice 1 kg", "product_key": "faiza_rice", "brand": "Faiza", "unit_quantity": "1", "unit_of_measure": "kg", "category": "Basic Needs", "subcategory": "Rice", "pre_tax_price": "12.00", "tax_amount": "0.00", "tax_mode": "exempt"},
                {"description": "Fresh Milk 800 ml", "product_key": "dl_milk", "brand": "Dutch Lady", "unit_quantity": "800", "unit_of_measure": "ml", "category": "Basic Needs", "subcategory": "Dairy", "pre_tax_price": "8.00", "tax_amount": "0.00", "tax_mode": "exempt"},
            ],
        },
    )
    wb_hashes_before = {p: sha256_file(p) for p in paths.root.rglob("*.xlsx")}

    ds = load_intelligence_dataset(paths, reg, as_of_date=date(2027, 2, 20), use_cache=False)
    full = generate_full_intelligence_report(ds)
    bundle = export_full_report_bundle(full, paths.master_records_dir / "Reports_F4")

    # JSON & HTML parity
    html_text = Path(bundle["html_path"]).read_text(encoding="utf-8")
    cleaned_html = html_text.replace('xmlns="http://www.w3.org/2000/svg"', "")
    assert "http://" not in cleaned_html and "https://" not in cleaned_html
    assert "22.22" in html_text
    assert "-18.18" in html_text
    assert "60.00%" in html_text  # 18 / 30 true spend coverage (includes RM 12 missing-size snack!)
    assert "fresh_verified" in html_text
    assert "Possible Shrinkflation Alerts" in html_text

    # Derived Excel parity (tables + BarChart + LineChart)
    wb = openpyxl.load_workbook(bundle["xlsx_path"], data_only=False)
    try:
        ws = wb["4 Personal Inflation"]
        assert len(ws._charts) >= 2  # BarChart (categories) + LineChart (timeline)
        rows = list(ws.iter_rows(values_only=True))
        flat_vals = [str(v) for row in rows for v in row if v is not None]
        assert any("Personal Fixed-Basket Comparison — Malaysia (MYR)" in s for s in flat_vals)
        assert any("Historical Basket Timeline — Malaysia (MYR)" in s for s in flat_vals)
        assert any("Possible Shrinkflation Alerts" in s for s in flat_vals)
        # Verify exact numeric parity on summary row (Total Baseline Spend 30.0, Matched 18.0, Missing 12.0, Coverage 60.0, Inflation 22.22, PP -18.18)
        sum_hdr_idx = next(i for i, row in enumerate(rows) if row[0] == "Baseline Period")
        sum_row = rows[sum_hdr_idx + 1]
        assert Decimal(str(sum_row[3])).quantize(Decimal("0.01")) == Decimal("30.00")
        assert Decimal(str(sum_row[4])).quantize(Decimal("0.01")) == Decimal("18.00")
        assert Decimal(str(sum_row[5])).quantize(Decimal("0.01")) == Decimal("12.00")
        assert Decimal(str(sum_row[6])).quantize(Decimal("0.01")) == Decimal("60.00")
        assert Decimal(str(sum_row[9])).quantize(Decimal("0.01")) == Decimal("22.22")
        assert Decimal(str(sum_row[10])).quantize(Decimal("0.01")) == Decimal("-18.18")
    finally:
        wb.close()

    # CLI flags test (valid cycle comparison + nonexistent cycle reporting ok=False)
    parser = tx_module.build_arg_parser()
    args_ok = parser.parse_args(
        ["--root", str(paths.root), "--command", "intelligence", "--intel-feature", "inflation", "--baseline-cycle", "Cycle 1", "--comparison-cycle", "Cycle 2", "--as-of-date", "2027-02-20"]
    )
    res_ok = tx_module.run_cli_command(args_ok)
    assert res_ok["ok"] is True
    assert res_ok["markets"]["Malaysia (MYR)"]["fixed_basket"]["personal_inflation_pct"] == "22.22"

    args_bad = parser.parse_args(
        ["--root", str(paths.root), "--command", "intelligence", "--intel-feature", "inflation", "--baseline-cycle", "Cycle 1", "--comparison-cycle", "Cycle 99"]
    )
    res_bad = tx_module.run_cli_command(args_bad)
    assert res_bad["ok"] is False
    assert res_bad["status"] == "period_not_found"

    # Canonical Excel workbooks 100% byte-for-byte unchanged!
    for p, h_before in wb_hashes_before.items():
        assert sha256_file(p) == h_before, f"Canonical workbook mutated: {p}"


def test_tax_discounts_promos_partial_refunds_intra_cycle_split_and_reopened_goal(tmp_path: Path) -> None:
    """Verify tax/discount/receipt-discount/promo attribution, partial refund exclusion, intra-cycle split warning,
    explicit historical date-window quote/FX isolation, subscription plan_change separation, and reopened goal."""
    acc = _acc("A006", "Maybank", "Main", "Maybank", "MYR")
    acc_sar = _acc("A001", "D360", "Daily", "D360 Daily", "SAR")
    acc_sub = _acc("A002", "D360", "Subs", "D360 Online Subscriptions", "SAR")

    entries = [
        # Baseline (Cycle 1): Tea with item discount RM 2.00 + verified tax RM 1.00; Cereal with unknown tax + receipt-level discount
        _entry(
            acc, "01", date(2027, 1, 5), "Cycle 1", "Malaysia",
            [
                TransactionItem("Promo Tea 500 g", "Basic Needs", "Groceries", Decimal("9.00"), Decimal("1.00"), Decimal("10.00"), item_id="01.01", product_key="tea_std", brand="TeaCo", unit_quantity=Decimal("500"), unit_of_measure="g", discount_amount=Decimal("2.00"), tax_mode="exclusive"),
                TransactionItem("Cereal 1 kg", "Basic Needs", "Grains", None, None, Decimal("12.00"), item_id="01.02", product_key="cereal_std", brand="CerCo", unit_quantity=Decimal("1"), unit_of_measure="kg", tax_mode="unknown"),
            ],
            receipt_discount_total=Decimal("0.00"),
        ),
        # Partially refunded grocery item in Cycle 1 -> excluded from pure shelf unit-price comparison, net spend preserved!
        _entry(
            acc, "02", date(2027, 1, 8), "Cycle 1", "Malaysia",
            [TransactionItem("Yogurt 1 kg", "Basic Needs", "Dairy", Decimal("15.00"), Decimal("0.00"), Decimal("15.00"), item_id="02.01", product_key="yogurt_x", brand="YCo", unit_quantity=Decimal("1"), unit_of_measure="kg")],
        ),
        _entry(
            acc, "03", date(2027, 1, 9), "Cycle 1", "Malaysia",
            [TransactionItem("Partial refund", "Refunds", "Partial Refund", Decimal("5.00"), None, Decimal("5.00"), item_id="03.01")],
            tx_type="refund_partial", related_tx_ids=["02"], flow_direction="incoming",
        ),
        # Comparison (Cycle 2): Tea promo ended (discount 0.00, tax rose to 2.00, final 13.00); Cereal got receipt-level discount RM 2.00!
        _entry(
            acc, "04", date(2027, 2, 5), "Cycle 2", "Malaysia",
            [
                TransactionItem("Tea 500 g", "Basic Needs", "Groceries", Decimal("11.00"), Decimal("2.00"), Decimal("13.00"), item_id="04.01", product_key="tea_std", brand="TeaCo", unit_quantity=Decimal("500"), unit_of_measure="g", discount_amount=Decimal("0.00"), tax_mode="exclusive"),
            ],
        ),
        _entry(
            acc, "05", date(2027, 2, 6), "Cycle 2", "Malaysia",
            [
                TransactionItem("Cereal 1 kg", "Basic Needs", "Grains", None, None, Decimal("10.00"), item_id="05.01", product_key="cereal_std", brand="CerCo", unit_quantity=Decimal("1"), unit_of_measure="kg", tax_mode="unknown"),
            ],
            receipt_discount_total=Decimal("2.00"),
        ),
        _entry(
            acc, "06", date(2027, 2, 8), "Cycle 2", "Malaysia",
            [TransactionItem("Yogurt 1 kg", "Basic Needs", "Dairy", Decimal("15.00"), Decimal("0.00"), Decimal("15.00"), item_id="06.01", product_key="yogurt_x", brand="YCo", unit_quantity=Decimal("1"), unit_of_measure="kg")],
        ),
        # Saudi Arabia single-cycle intra-cycle split test (two distinct dates inside one cycle!)
        _entry(acc_sar, "07", date(2027, 1, 3), "Cycle 1", "Saudi Arabia", [TransactionItem("Tea 500 g", "Basic Needs", "Groceries", Decimal("10.00"), Decimal("0.00"), Decimal("10.00"), item_id="07.01", product_key="tea_std", brand="TeaCo", unit_quantity=Decimal("500"), unit_of_measure="g")]),
        _entry(acc_sar, "08", date(2027, 1, 20), "Cycle 1", "Saudi Arabia", [TransactionItem("Tea 500 g", "Basic Needs", "Groceries", Decimal("11.00"), Decimal("0.00"), Decimal("11.00"), item_id="08.01", product_key="tea_std", brand="TeaCo", unit_quantity=Decimal("500"), unit_of_measure="g")]),
        # Subscription sequential plan upgrade (50GB -> 50GB -> 200GB) -> Feature 3 tags attribution="plan_change", Feature 4 flags incompatible_products (NEVER pure inflation!)
        _entry(acc_sub, "09", date(2027, 1, 2), "Cycle 1", "Malaysia", [TransactionItem("iCloud+ 50GB Monthly", "Subscriptions", "Cloud Storage", Decimal("5.00"), Decimal("0.00"), Decimal("5.00"), item_id="09.01")], tx_type="subscription_individual", merchant="Apple", title="iCloud+ 50GB"),
        _entry(acc_sub, "10", date(2027, 2, 2), "Cycle 2", "Malaysia", [TransactionItem("iCloud+ 50GB Monthly", "Subscriptions", "Cloud Storage", Decimal("5.00"), Decimal("0.00"), Decimal("5.00"), item_id="10.01")], tx_type="subscription_individual", merchant="Apple", title="iCloud+ 50GB"),
        _entry(acc_sub, "11", date(2027, 3, 2), "Cycle 3", "Malaysia", [TransactionItem("iCloud+ 200GB Monthly", "Subscriptions", "Cloud Storage", Decimal("15.00"), Decimal("0.00"), Decimal("15.00"), item_id="11.01")], tx_type="subscription_individual", merchant="Apple", title="iCloud+ 200GB"),
    ]
    cfg = {
        "fx_rates": {"SAR->MYR": {"rate": "1.20", "as_of": "2027-03-15"}},  # After Feb 28!
        "product_quotes": [
            {"quote_id": "Q-MAR", "product_key": "reopen_item", "country": "Malaysia", "currency": "MYR", "price": "1200.00", "unit_quantity": "1", "unit_of_measure": "unit", "quote_date": "2027-03-15"},
        ],
        "savings_goals": [
            # Fully funded at 1000.00, reopened when March quote rises to 1200.00!
            {"goal_id": "reopen_g", "name": "Reopened Goal", "currency": "MYR", "country": "Malaysia", "linked_product_key": "reopen_item", "target_amount": "1000.00", "original_target_amount": "1000.00", "allocated_amount": "1000.00", "planned_cycle_contribution": "100.00"},
        ],
    }
    ds = build_dataset_from_records(project_root=tmp_path, accounts=[acc, acc_sar, acc_sub], entries=entries, config=cfg, as_of_date=date(2027, 4, 1))

    # 1. Explicit historical date window (Jan vs Feb 2027) MUST isolate March 15 FX rate & March 15 goal quote!
    hist_win = analyze_personal_inflation(
        ds,
        baseline_start=date(2027, 1, 1), baseline_end=date(2027, 1, 31),
        comparison_start=date(2027, 2, 1), comparison_end=date(2027, 2, 28),
    )
    assert any(iss["reason"] == "future_fx_rate_excluded" for iss in hist_win["fx_validation_issues"])
    assert any(iss["reason"] == "future_dated_quote_excluded" for iss in hist_win["quote_validation_issues"])
    reopen_feb = next(g for g in hist_win["goal_repricing_impacts"] if g["goal_id"] == "reopen_g")
    assert reopen_feb["funding_status"] == "fully_funded"  # March quote isolated!

    # 2. Full report as of April 1: tax, discount, receipt discount, promo, partial refund, intra-cycle split, reopened goal
    inf = analyze_personal_inflation(ds)
    my = inf["markets"]["Malaysia (MYR)"]
    by_pk = {m["product_key"]: m for m in my["comparable_items"]}
    # Tea: promo ended -> discount_effect = +2.00, tax_effect = +1.00, promotional_price_involved = True
    assert by_pk["tea_std"]["attribution"]["tax_effect"] == "1.00"
    assert by_pk["tea_std"]["attribution"]["discount_effect"] == "2.00"
    assert by_pk["tea_std"]["attribution"]["promotional_price_involved"] is True
    # Cereal: unknown tax stays None (never fabricated as 0.00!), receipt-level RM 2.00 discount captured as -2.00!
    assert by_pk["cereal_std"]["attribution"]["tax_effect"] is None
    assert by_pk["cereal_std"]["attribution"]["discount_effect"] == "-2.00"
    assert by_pk["cereal_std"]["attribution"]["promotional_price_involved"] is True
    # Partially refunded Yogurt excluded from comparable_items, net spend (10.00) preserved in total baseline spend (10+12+10 = 32.00)!
    assert "yogurt_x" not in by_pk
    assert my["coverage"]["excluded_refund_adjusted_expenditure"] == "10.00"
    assert my["coverage"]["total_relevant_baseline_expenditure"] == "32.00"

    # Single-cycle Saudi Arabia market discloses intra_cycle_date_split & non-comparable duration warning!
    sa = inf["markets"]["Saudi Arabia (SAR)"]
    assert sa["period_comparability"]["mode"] == "intra_cycle_date_split"
    assert sa["period_comparability"]["is_comparable_duration"] is False
    assert sa["period_comparability"]["warnings"]

    # Subscription plan upgrade 50GB -> 200GB NOT presented as pure inflation!
    my_sar = inf["markets"]["Malaysia (SAR)"]
    assert my_sar["comparable_items"] == []
    assert any(x["classification"] == "incompatible_products" for x in my_sar["incompatible_comparisons"])

    # Goal reopened by March price increase safely computes 0 -> 2 cycles without division by zero!
    reopen_apr = next(g for g in inf["goal_repricing_impacts"] if g["goal_id"] == "reopen_g")
    assert reopen_apr["funding_status"] == "reopened_by_price_increase"
    assert reopen_apr["cycles_needed_original"] == 0
    assert reopen_apr["cycles_needed_revised"] == 2
    assert reopen_apr["additional_cycles_needed"] == 2
    assert reopen_apr["contribution_required_to_maintain_timeline"] == "200.00"
