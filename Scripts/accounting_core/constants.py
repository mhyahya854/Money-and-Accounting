"""Authoritative constants, evidence types, transaction classifications, and visual styles."""

from __future__ import annotations

from datetime import date, datetime
import re
from zoneinfo import ZoneInfo, ZoneInfoNotFoundError

SCHEMA_VERSION = "1.0.0"
SUPPORTED_SCHEMA_MAJOR = 1

CANONICAL_START_DATE_STATE_KEY = "Canonical Accounting Start Date"
LEDGER_TIMEZONE_STATE_KEY = "Ledger Default Timezone"
START_DATE_MIGRATION_HISTORY_KEY = "Start Date Migration History (JSON)"

_ISO_DATE_RE = re.compile(r"^\d{4}-\d{2}-\d{2}$")


def parse_canonical_start_date(raw_value: object, *, context: str = "Canonical Accounting Start Date") -> date:
    """Strictly parse and validate a per-ledger canonical start date (ISO YYYY-MM-DD).

    Rejects missing/blank values, placeholder tokens, datetimes with time components,
    booleans, and invalid calendar dates. Never invents a fallback date.
    """
    if isinstance(raw_value, bool) or raw_value is None:
        raise ValueError(f"{context} is required and must be an explicit ISO YYYY-MM-DD date.")
    if isinstance(raw_value, datetime):
        raise ValueError(
            f"{context} must be a calendar date (YYYY-MM-DD) without a time component, got {raw_value!r}."
        )
    if isinstance(raw_value, date):
        return raw_value
    text = str(raw_value).strip()
    if not text:
        raise ValueError(f"{context} is blank/missing; supply an explicit ISO YYYY-MM-DD date.")
    if not _ISO_DATE_RE.fullmatch(text):
        raise ValueError(
            f"Invalid {context} {raw_value!r}: expected strict ISO format YYYY-MM-DD."
        )
    try:
        return date.fromisoformat(text)
    except ValueError as exc:
        raise ValueError(f"Invalid calendar date for {context}: {raw_value!r}.") from exc


def is_date_canonical(local_date: date, canonical_start_date: date) -> bool:
    """Authoritative inclusive per-ledger cutoff check on the transaction's actual local date."""
    if not isinstance(local_date, date) or isinstance(local_date, datetime):
        raise TypeError(f"local_date must be a datetime.date, got {type(local_date).__name__}.")
    if not isinstance(canonical_start_date, date) or isinstance(canonical_start_date, datetime):
        raise TypeError(
            f"canonical_start_date must be a datetime.date, got {type(canonical_start_date).__name__}."
        )
    return local_date >= canonical_start_date


def validate_iana_timezone(raw_tz: object, *, context: str = "Ledger Default Timezone") -> str:
    """Strictly validate an IANA timezone name (e.g. 'UTC', 'America/New_York', 'Asia/Tokyo')."""
    if raw_tz is None or isinstance(raw_tz, bool):
        raise ValueError(f"{context} must be a valid IANA timezone string.")
    text = str(raw_tz).strip()
    if not text:
        raise ValueError(f"{context} cannot be blank.")
    try:
        ZoneInfo(text)
    except (ZoneInfoNotFoundError, ValueError, KeyError) as exc:
        raise ValueError(
            f"Invalid {context} {raw_tz!r}: expected a valid IANA timezone identifier "
            "(e.g. 'UTC', 'America/New_York', 'Europe/London', 'Asia/Tokyo')."
        ) from exc
    return text


def validate_supported_schema_version(raw_version: object, *, context: str = "record") -> str:
    """Validate that a stored schema version is readable by this implementation (major == 1)."""
    if raw_version is None or str(raw_version).strip() == "":
        return SCHEMA_VERSION
    text = str(raw_version).strip()
    parts = text.split(".")
    try:
        major = int(parts[0])
    except (ValueError, IndexError) as exc:
        raise ValueError(f"Invalid schema_version {raw_version!r} in {context}.") from exc
    if major != SUPPORTED_SCHEMA_MAJOR:
        raise ValueError(
            f"Unsupported schema_version '{text}' in {context}; "
            f"this implementation supports major version {SUPPORTED_SCHEMA_MAJOR}.x only."
        )
    return text

# Transaction types representing movements between two of the owner's own accounts.
# Counterparty leg is MANDATORY and both legs share the exact same Transaction ID.
TRANSFER_TRANSACTION_TYPES = frozenset(
    {
        "internal_transfer",
        "cash_withdrawal",
        "cash_deposit",
        "currency_exchange",
    }
)

SAME_CURRENCY_TRANSFER_TYPES = frozenset(
    {
        "internal_transfer",
        "cash_withdrawal",
        "cash_deposit",
    }
)

# Two-event owner funds routed through an unowned/mixed-use intermediary (separate Tx IDs,
# tracked strictly via `money_in_transit` obligation; never income, never expenditure).
IN_TRANSIT_TRANSACTION_TYPES = frozenset(
    {
        "money_in_transit_sent",
        "money_in_transit_received",
    }
)

NON_SPENDABLE_ACCOUNT_TYPES = frozenset({"Restricted Credit", "Credit Card", "Escrow"})

# Payment statuses representing failed/declined attempts that produce NO posted movement.
DECLINED_PAYMENT_STATUSES = frozenset(
    {
        "declined",
        "failed",
        "authorization_failed",
        "reversed_auth",
        "cancelled_auth",
        "rejected",
    }
)

SUPPORTED_IMAGE_EXTENSIONS = {
    ".jpg",
    ".jpeg",
    ".png",
    ".webp",
    ".bmp",
    ".tif",
    ".tiff",
}
SUPPORTED_PDF_EXTENSIONS = {".pdf"}
SUPPORTED_RAW_EXTENSIONS = SUPPORTED_IMAGE_EXTENSIONS | SUPPORTED_PDF_EXTENSIONS

# Canonical evidence types, display labels, and sort priority (Receipt always first)
EVIDENCE_TYPES = {
    "Receipt": {"menu": 1, "display": "Receipt", "filename_token": "Receipt", "priority": 10},
    "Invoice": {"menu": 2, "display": "Invoice", "filename_token": "Invoice", "priority": 15},
    "BankScreenshot": {
        "menu": 3,
        "display": "Bank Screenshot",
        "filename_token": "BankScreenshot",
        "priority": 20,
    },
    "SMS": {"menu": 4, "display": "SMS", "filename_token": "SMS", "priority": 30},
    "PaymentConfirmation": {
        "menu": 5,
        "display": "Payment Confirmation",
        "filename_token": "PaymentConfirmation",
        "priority": 25,
    },
    "PushNotification": {
        "menu": 9,
        "display": "Push Notification",
        "filename_token": "PushNotification",
        "priority": 28,
    },
    "BankStatement": {
        "menu": 6,
        "display": "Bank Statement",
        "filename_token": "BankStatement",
        "priority": 90,
    },
    "AdditionalProof": {
        "menu": 7,
        "display": "Additional Proof",
        "filename_token": "AdditionalProof",
        "priority": 40,
    },
    "Unrelated": {
        "menu": 8,
        "display": "Unrelated File",
        "filename_token": "Unrelated",
        "priority": 99,
    },
}

EVIDENCE_MENU_ORDER = [
    "Receipt",
    "Invoice",
    "BankScreenshot",
    "SMS",
    "PaymentConfirmation",
    "BankStatement",
    "AdditionalProof",
    "Unrelated",
    "PushNotification",
]

# Section 14 Stage 4 & Section 22 transaction classifications
TRANSACTION_TYPES = {
    "purchase": {
        "label": "Purchase",
        "flow": "outgoing",
        "table_theme": "outgoing",
        "default_category": "Basic Needs",
    },
    "income_regular_allowance": {
        "label": "Income — Regular Allowance",
        "flow": "incoming",
        "table_theme": "incoming",
        "default_category": "Income",
        "default_subcategory": "Regular Allowance",
    },
    "income_additional_allowance": {
        "label": "Income — Additional Allowance",
        "flow": "incoming",
        "table_theme": "incoming",
        "default_category": "Income",
        "default_subcategory": "Additional Allowance",
    },
    "income_salary": {
        "label": "Income — Salary",
        "flow": "incoming",
        "table_theme": "incoming",
        "default_category": "Income",
        "default_subcategory": "Salary",
    },
    "internal_transfer": {
        "label": "Internal Transfer",
        "flow": "transfer",
        "table_theme": "transfer",
        "default_category": "Transfers",
        "default_subcategory": "Internal Transfer",
    },
    "cash_withdrawal": {
        "label": "Cash Withdrawal (ATM)",
        "flow": "transfer",
        "table_theme": "transfer",
        "default_category": "Transfers",
        "default_subcategory": "Cash Withdrawal",
    },
    "cash_deposit": {
        "label": "Cash Deposit",
        "flow": "transfer",
        "table_theme": "transfer",
        "default_category": "Transfers",
        "default_subcategory": "Cash Deposit",
    },
    "currency_exchange": {
        "label": "Currency Exchange",
        "flow": "transfer",
        "table_theme": "transfer",
        "default_category": "Transfers",
        "default_subcategory": "Currency Exchange",
    },
    "money_in_transit_sent": {
        "label": "Money in Transit (Sent via Intermediary)",
        "flow": "outgoing",
        "table_theme": "transfer",
        "default_category": "Transfers",
        "default_subcategory": "Money in Transit",
    },
    "money_in_transit_received": {
        "label": "Money in Transit (Received from Intermediary)",
        "flow": "incoming",
        "table_theme": "transfer",
        "default_category": "Transfers",
        "default_subcategory": "Money in Transit",
    },
    "shared_payment_i_paid": {
        "label": "Shared Payment (I Paid First)",
        "flow": "outgoing",
        "table_theme": "outgoing",
        "default_category": "Dining",
    },
    "shared_payment_advance_received": {
        "label": "Advance Payment Received (Holding for Friend)",
        "flow": "incoming",
        "table_theme": "incoming",
        "default_category": "Shared Payments",
        "default_subcategory": "Advance",
    },
    "shared_payment_friend_paid": {
        "label": "Shared Payment (Friend Paid on My Behalf)",
        "flow": "non_monetary",
        "table_theme": "non_monetary",
        "default_category": "Dining",
    },
    "shared_payment_reimbursement": {
        "label": "Reimbursement Received",
        "flow": "incoming",
        "table_theme": "incoming",
        "default_category": "Shared Payments",
        "default_subcategory": "Reimbursement",
    },
    "shared_payment_repayment_paid": {
        "label": "Shared Payment Repayment (I Repaid Friend)",
        "flow": "outgoing",
        "table_theme": "outgoing",
        "default_category": "Shared Payments",
        "default_subcategory": "Settlement",
    },
    "shared_payment_treat": {
        "label": "Treating a Friend (No Repayment Expected)",
        "flow": "outgoing",
        "table_theme": "outgoing",
        "default_category": "Gifts",
        "default_subcategory": "Gifted Purchase",
    },
    "gift_monetary_received": {
        "label": "Monetary Gift Received",
        "flow": "incoming",
        "table_theme": "incoming",
        "default_category": "Gifts",
        "default_subcategory": "Monetary Gift",
    },
    "gift_monetary_given": {
        "label": "Monetary Gift Given",
        "flow": "outgoing",
        "table_theme": "outgoing",
        "default_category": "Gifts",
        "default_subcategory": "Monetary Gift",
    },
    "gift_physical_received": {
        "label": "Non-Monetary / Physical Gift Received",
        "flow": "non_monetary",
        "table_theme": "non_monetary",
        "default_category": "Gifts",
        "default_subcategory": "Physical Gift",
    },
    "gift_physical_given": {
        "label": "Physical Gift Purchased",
        "flow": "outgoing",
        "table_theme": "outgoing",
        "default_category": "Gifts",
        "default_subcategory": "Physical Gift",
    },
    "loan_lent": {
        "label": "Loan Lent",
        "flow": "outgoing",
        "table_theme": "outgoing",
        "default_category": "Loans",
        "default_subcategory": "Lent",
    },
    "loan_borrowed": {
        "label": "Loan Borrowed",
        "flow": "incoming",
        "table_theme": "incoming",
        "default_category": "Loans",
        "default_subcategory": "Borrowed",
    },
    "loan_repayment_received": {
        "label": "Loan Repayment Received",
        "flow": "incoming",
        "table_theme": "incoming",
        "default_category": "Loans",
        "default_subcategory": "Repayment",
    },
    "loan_repayment_paid": {
        "label": "Loan Repayment Paid",
        "flow": "outgoing",
        "table_theme": "outgoing",
        "default_category": "Loans",
        "default_subcategory": "Repayment",
    },
    "deposit_paid": {
        "label": "Refundable Deposit Paid",
        "flow": "outgoing",
        "table_theme": "outgoing",
        "default_category": "Refundable Deposits",
        "default_subcategory": "Deposit Paid",
    },
    "deposit_returned": {
        "label": "Refundable Deposit Returned",
        "flow": "incoming",
        "table_theme": "incoming",
        "default_category": "Refundable Deposits",
        "default_subcategory": "Deposit Returned",
    },
    "deposit_forfeited": {
        "label": "Refundable Deposit Forfeited",
        "flow": "non_monetary",
        "table_theme": "non_monetary",
        "default_category": "Refundable Deposits",
        "default_subcategory": "Deposit Forfeited",
    },
    "deposit_received": {
        "label": "Refundable Deposit Received (Held)",
        "flow": "incoming",
        "table_theme": "incoming",
        "default_category": "Refundable Deposits",
        "default_subcategory": "Deposit Received",
    },
    "refund_full": {
        "label": "Full Refund Received",
        "flow": "incoming",
        "table_theme": "incoming",
        "default_category": "Refunds",
        "default_subcategory": "Full Refund",
    },
    "refund_partial": {
        "label": "Partial Refund Received",
        "flow": "incoming",
        "table_theme": "incoming",
        "default_category": "Refunds",
        "default_subcategory": "Partial Refund",
    },
    "refund_pending": {
        "label": "Pending Refund (Expected — Not Yet Posted)",
        "flow": "non_monetary",
        "table_theme": "non_monetary",
        "default_category": "Refunds",
        "default_subcategory": "Pending Refund",
    },
    "payment_reversal": {
        "label": "Payment / Credit Reversal (Bounced Cheque / Provisional Clawback)",
        "flow": "outgoing",
        "table_theme": "outgoing",
        "default_category": "Financial Charges",
        "default_subcategory": "Bank Fees",
    },
    "income_reversal": {
        "label": "Income / Reward Clawback or Reversal",
        "flow": "outgoing",
        "table_theme": "outgoing",
        "default_category": "Income",
        "default_subcategory": "Salary",
    },
    "cashback_reward": {
        "label": "Cashback / Statement Reward Credit",
        "flow": "incoming",
        "table_theme": "incoming",
        "default_category": "Income",
        "default_subcategory": "Cashback & Rewards",
    },
    "cash_reconciliation": {
        "label": "Approved Physical Cash Count Discrepancy",
        "flow": "outgoing",
        "table_theme": "non_monetary",
        "default_category": "Cash Reconciliation",
        "default_subcategory": "Cash Discrepancy",
    },
    "opening_obligation": {
        "label": "Pre-Start Open Obligation Carry-In",
        "flow": "non_monetary",
        "table_theme": "non_monetary",
        "default_category": "Loans",
        "default_subcategory": "Borrowed",
    },
    "obligation_adjustment": {
        "label": "Auditable Non-Monetary Obligation Adjustment",
        "flow": "non_monetary",
        "table_theme": "non_monetary",
        "default_category": "Shared Payments",
        "default_subcategory": "Settlement",
    },
    "financial_charge": {
        "label": "Financial Charge / Bank or Conversion Fee",
        "flow": "outgoing",
        "table_theme": "outgoing",
        "default_category": "Financial Charges",
        "default_subcategory": "Bank Fees",
    },
    "subscription_individual": {
        "label": "Individual Subscription",
        "flow": "outgoing",
        "table_theme": "outgoing",
        "default_category": "Subscriptions",
        "default_subcategory": "Software",
    },
    "subscription_shared": {
        "label": "Shared Subscription",
        "flow": "outgoing",
        "table_theme": "outgoing",
        "default_category": "Subscriptions",
        "default_subcategory": "Entertainment",
    },
    "other": {
        "label": "Other Approved Transaction",
        "flow": "outgoing",
        "table_theme": "outgoing",
        "default_category": "Basic Needs",
    },
}

# Subdued, readable Excel color palettes (HEX without # for OpenPyXL)
TABLE_THEMES = {
    "incoming": {
        "title_fill": "D7EEDB",
        "heading_fill": "E9F6EC",
        "col_header_fill": "C4E5CA",
        "body_fill": "F5FBF6",
        "total_fill": "D7EEDB",
        "border": "78B084",
        "title_text": "164A25",
    },
    "outgoing": {
        "title_fill": "F6D8D5",
        "heading_fill": "FCECEB",
        "col_header_fill": "EFC3BE",
        "body_fill": "FFF7F6",
        "total_fill": "F6D8D5",
        "border": "C8827B",
        "title_text": "7A1C16",
    },
    "transfer": {
        "title_fill": "D6E4F7",
        "heading_fill": "EBF2FC",
        "col_header_fill": "C0D6F2",
        "body_fill": "F5F9FF",
        "total_fill": "D6E4F7",
        "border": "7399C6",
        "title_text": "163A69",
    },
    "non_monetary": {
        "title_fill": "E0E5E9",
        "heading_fill": "EFF2F4",
        "col_header_fill": "CFD7DD",
        "body_fill": "F8F9FA",
        "total_fill": "E0E5E9",
        "border": "90A0AC",
        "title_text": "2F3E46",
    },
}

SETTLEMENT_COLORS = {
    "UNRESOLVED": {"fill": "FFE0B2", "text": "7F4300", "border": "D99A4E"},
    "PARTIALLY RESOLVED": {"fill": "FFF5C0", "text": "735900", "border": "CBB44C"},
    "RESOLVED": {"fill": "C8E6C9", "text": "1B5E20", "border": "6EAA71"},
    "WRITTEN OFF": {"fill": "FFCDD2", "text": "8E0000", "border": "C9747C"},
    "FORFEITED": {"fill": "FFCDD2", "text": "8E0000", "border": "C9747C"},
    "FORFEITED / WRITTEN OFF": {"fill": "FFCDD2", "text": "8E0000", "border": "C9747C"},
    "TREAT": {"fill": "E0E0E0", "text": "37474F", "border": "9E9E9E"},
    "NO REPAYMENT REQUIRED": {"fill": "E0E0E0", "text": "37474F", "border": "9E9E9E"},
    "DENIED": {"fill": "FFCDD2", "text": "8E0000", "border": "C9747C"},
    "DISPUTED": {"fill": "FFF5C0", "text": "735900", "border": "CBB44C"},
    "NOVATED": {"fill": "E0E0E0", "text": "37474F", "border": "9E9E9E"},
    "OVERPAID": {"fill": "FFCDD2", "text": "8E0000", "border": "C9747C"},
}

CLOSED_OBLIGATION_STATUSES = frozenset(
    {
        "RESOLVED",
        "FORFEITED",
        "WRITTEN OFF",
        "FORFEITED / WRITTEN OFF",
        "NOVATED",
        "TREAT",
        "NO REPAYMENT REQUIRED",
    }
)

COUNTRY_TEXT_COLOR = "102A43"
LINK_TEXT_COLOR = "0B5394"
CONNECTOR_BORDER_COLOR = "4A6572"
