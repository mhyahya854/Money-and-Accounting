"""Explicit synthetic test fixtures for isolated Money and Accounting test suites.

Production code contains ZERO personal accounts, opening balances, currencies,
time zones, or default start dates. Regression suites that test multi-account
and multi-currency workflows seed synthetic test accounts strictly through this
test-only fixture helper.
"""

from __future__ import annotations

from datetime import date
from pathlib import Path
from typing import Dict, List, Optional, Sequence

import openpyxl

from accounting_core.excel_engine import atomic_save_workbook, set_text_cell
from accounting_core.registry import (
    ACCOUNT_HEADERS,
    _style_data_row,
    create_account_registry_workbook,
)

LEGACY_TEST_SAMPLE_ACCOUNTS: List[Dict[str, str]] = [
    {
        "account_id": "A001",
        "institution": "D360",
        "account_name": "Daily Purchases",
        "display_name": "D360 - Daily Purchases",
        "currency": "SAR",
        "account_type": "Bank",
        "relative_folder": "Accounts/D360/Daily Purchases",
    },
    {
        "account_id": "A002",
        "institution": "D360",
        "account_name": "Online Subscriptions",
        "display_name": "D360 - Online Subscriptions",
        "currency": "SAR",
        "account_type": "Bank",
        "relative_folder": "Accounts/D360/Online Subscriptions",
    },
    {
        "account_id": "A003",
        "institution": "D360",
        "account_name": "Online Purchases",
        "display_name": "D360 - Online Purchases",
        "currency": "SAR",
        "account_type": "Bank",
        "relative_folder": "Accounts/D360/Online Purchases",
    },
    {
        "account_id": "A004",
        "institution": "Wise",
        "account_name": "MYR Balance",
        "display_name": "Wise (MYR)",
        "currency": "MYR",
        "account_type": "Bank",
        "relative_folder": "Accounts/Wise/MYR",
    },
    {
        "account_id": "A005",
        "institution": "Wise",
        "account_name": "PKR Balance",
        "display_name": "Wise (PKR)",
        "currency": "PKR",
        "account_type": "Bank",
        "relative_folder": "Accounts/Wise/PKR",
    },
    {
        "account_id": "A006",
        "institution": "Maybank",
        "account_name": "Main Account",
        "display_name": "Maybank",
        "currency": "MYR",
        "account_type": "Bank",
        "relative_folder": "Accounts/Maybank",
    },
    {
        "account_id": "A007",
        "institution": "Touch 'n Go",
        "account_name": "E-Wallet",
        "display_name": "Touch 'n Go",
        "currency": "MYR",
        "account_type": "E-Wallet",
        "relative_folder": "Accounts/Touch 'n Go",
    },
    {
        "account_id": "A008",
        "institution": "STC Bank",
        "account_name": "Main Account",
        "display_name": "STC Bank",
        "currency": "SAR",
        "account_type": "Bank",
        "relative_folder": "Accounts/STC Bank",
    },
    {
        "account_id": "A009",
        "institution": "Physical Cash",
        "account_name": "Saudi Riyal",
        "display_name": "Physical Cash (SAR)",
        "currency": "SAR",
        "account_type": "Physical Cash",
        "relative_folder": "Accounts/Physical Cash/SAR",
    },
    {
        "account_id": "A010",
        "institution": "Physical Cash",
        "account_name": "Malaysian Ringgit",
        "display_name": "Physical Cash (MYR)",
        "currency": "MYR",
        "account_type": "Physical Cash",
        "relative_folder": "Accounts/Physical Cash/MYR",
    },
    {
        "account_id": "A011",
        "institution": "Physical Cash",
        "account_name": "Pakistani Rupee",
        "display_name": "Physical Cash (PKR)",
        "currency": "PKR",
        "account_type": "Physical Cash",
        "relative_folder": "Accounts/Physical Cash/PKR",
    },
]


def create_seeded_test_registry(
    target_path: Path,
    *,
    canonical_start_date: str | date = "2026-12-21",
    default_timezone: Optional[str] = None,
    accounts: Sequence[Dict[str, str]] = LEGACY_TEST_SAMPLE_ACCOUNTS,
    date_added: str = "2026-12-16",
) -> Path:
    """Create a synthetic test `Account Registry.xlsx` using production initialization + explicit fixture accounts."""
    create_account_registry_workbook(
        target_path,
        canonical_start_date=canonical_start_date,
        default_timezone=default_timezone,
        allow_uninitialized_template=False,
    )
    if not accounts:
        return target_path

    wb = openpyxl.load_workbook(target_path)
    try:
        ws = wb["Accounts"]
        for i, item in enumerate(accounts, start=3):
            vals = [
                item["account_id"],
                item["institution"],
                item["account_name"],
                item["display_name"],
                item["currency"],
                item["account_type"],
                item.get("status", "Active"),
                item.get("date_added", date_added),
                item.get("actual_opening_date"),
                item.get("closing_date"),
                item["relative_folder"],
                item.get("notes", "Synthetic test fixture account"),
            ]
            for c_idx, val in enumerate(vals, start=1):
                set_text_cell(ws, i, c_idx, val)
            _style_data_row(ws, i, len(ACCOUNT_HEADERS), zebra=(i % 2 == 0))
        atomic_save_workbook(wb, target_path)
    finally:
        wb.close()
    return target_path
