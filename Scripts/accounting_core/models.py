"""Typed, deterministic data models for Money and Accounting.

Audit Round 1 guarantees:
- Strict separation between independent extracted totals (receipt_subtotal, receipt_tax_total,
  receipt_final_total, bank_deduction) and calculated item totals.
- No silent fabrication of bank_deduction from verified_total, no zero defaults for unknown tax.
- Explicit metadata provenance tracking when JSON is regenerated from canonical Excel.
"""

from __future__ import annotations

from dataclasses import dataclass, field
from datetime import date, time
from decimal import Decimal
from typing import Any, Dict, List, Optional

from .constants import CANONICAL_START_DATE, SCHEMA_VERSION, TRANSACTION_TYPES
from .money import ZERO, money_str, quantize_money, to_decimal


@dataclass(slots=True)
class AccountRecord:
    account_id: str
    institution: str
    account_name: str
    display_name: str
    currency: str
    account_type: str  # Bank, E-Wallet, Physical Cash
    status: str  # Active, Closed
    date_added: str  # YYYY-MM-DD
    actual_opening_date: Optional[str] = None
    closing_date: Optional[str] = None
    relative_folder: str = ""
    notes: str = ""

    def to_dict(self) -> Dict[str, Any]:
        return {
            "account_id": self.account_id,
            "institution": self.institution,
            "account_name": self.account_name,
            "display_name": self.display_name,
            "currency": self.currency,
            "account_type": self.account_type,
            "status": self.status,
            "date_added": self.date_added,
            "actual_opening_date": self.actual_opening_date,
            "closing_date": self.closing_date,
            "relative_folder": self.relative_folder,
            "notes": self.notes,
        }


@dataclass(slots=True)
class EvidenceItem:
    evidence_type: str  # Receipt, Invoice, BankScreenshot, SMS, PaymentConfirmation, AdditionalProof
    display_label: str  # Receipt, Bank Screenshot, SMS, etc.
    original_filename: str
    standardized_filename: str
    source_path: Optional[str] = None
    mime_type: str = "application/octet-stream"
    sha256: str = ""
    size_bytes: int = 0
    sequence: int = 1
    ocr_engine: Optional[str] = None
    raw_ocr_text: Optional[str] = None

    def to_dict(self) -> Dict[str, Any]:
        return {
            "sequence": self.sequence,
            "evidence_type": self.evidence_type,
            "display_label": self.display_label,
            "original_filename": self.original_filename,
            "standardized_filename": self.standardized_filename,
            "mime_type": self.mime_type,
            "sha256": self.sha256,
            "size_bytes": self.size_bytes,
            "ocr_engine": self.ocr_engine,
            "raw_ocr_text": self.raw_ocr_text,
        }


@dataclass(slots=True)
class TransactionItem:
    description: str
    category: str
    subcategory: str
    pre_tax_price: Optional[Decimal]  # Account currency (None if unknown / non-monetary)
    tax_amount: Optional[Decimal]  # None if unknown, Decimal("0.00") ONLY if confirmed exempt/zero
    final_price: Decimal  # Account currency final item price
    item_id: str = ""
    product_group_key: Optional[str] = None
    product_key: Optional[str] = None
    brand: Optional[str] = None
    size: Optional[str] = None
    unit_quantity: Optional[Decimal] = None
    unit_of_measure: Optional[str] = None
    barcode: Optional[str] = None
    comparison_tier: str = "exact"  # exact | equivalent
    tax_rate_percent: Optional[Decimal] = None
    tax_mode: str = "unknown"  # exclusive, inclusive, exempt, not_applicable, unknown
    discount_amount: Decimal = ZERO
    service_charge_amount: Decimal = ZERO
    original_currency: Optional[str] = None
    original_amount: Optional[Decimal] = None
    note: Optional[str] = None
    running_balance: Optional[Decimal] = None

    def to_dict(self) -> Dict[str, Any]:
        return {
            "item_id": self.item_id,
            "description": self.description,
            "product_key": self.product_key,
            "brand": self.brand,
            "size": self.size,
            "unit_quantity": str(self.unit_quantity) if self.unit_quantity is not None else None,
            "unit_of_measure": self.unit_of_measure,
            "barcode": self.barcode,
            "comparison_tier": self.comparison_tier,
            "category": self.category,
            "subcategory": self.subcategory,
            "pre_tax_price": money_str(self.pre_tax_price) if self.pre_tax_price is not None else None,
            "tax_amount": money_str(self.tax_amount) if self.tax_amount is not None else None,
            "tax_rate_percent": money_str(self.tax_rate_percent) if self.tax_rate_percent is not None else None,
            "tax_mode": self.tax_mode,
            "discount_amount": money_str(self.discount_amount),
            "service_charge_amount": money_str(self.service_charge_amount),
            "final_price": money_str(self.final_price),
            "original_currency": self.original_currency,
            "original_amount": money_str(self.original_amount) if self.original_amount is not None else None,
            "running_balance": money_str(self.running_balance) if self.running_balance is not None else None,
            "note": self.note,
        }

    @classmethod
    def from_dict(cls, data: Dict[str, Any]) -> "TransactionItem":
        raw_tax = data.get("tax_amount")
        tax_mode = str(data.get("tax_mode") or ("unknown" if raw_tax in (None, "") else "exclusive"))
        return cls(
            item_id=str(data.get("item_id") or ""),
            description=str(data["description"]),
            product_key=data.get("product_key"),
            brand=data.get("brand"),
            size=data.get("size"),
            unit_quantity=(
                to_decimal(data["unit_quantity"])
                if data.get("unit_quantity") not in (None, "")
                else None
            ),
            unit_of_measure=data.get("unit_of_measure"),
            barcode=data.get("barcode"),
            comparison_tier=str(data.get("comparison_tier") or "exact"),
            category=str(data["category"]),
            subcategory=str(data["subcategory"]),
            pre_tax_price=(
                quantize_money(data["pre_tax_price"])
                if data.get("pre_tax_price") not in (None, "")
                else None
            ),
            tax_amount=(
                quantize_money(raw_tax)
                if raw_tax not in (None, "")
                else None
            ),
            tax_rate_percent=(
                to_decimal(data["tax_rate_percent"])
                if data.get("tax_rate_percent") not in (None, "")
                else None
            ),
            tax_mode=tax_mode,
            discount_amount=quantize_money(data.get("discount_amount") or ZERO),
            service_charge_amount=quantize_money(data.get("service_charge_amount") or ZERO),
            final_price=quantize_money(data["final_price"]),
            original_currency=data.get("original_currency"),
            original_amount=(
                quantize_money(data["original_amount"])
                if data.get("original_amount") not in (None, "")
                else None
            ),
            running_balance=(
                quantize_money(data["running_balance"])
                if data.get("running_balance") not in (None, "")
                else None
            ),
            note=data.get("note"),
            product_group_key=data.get("product_group_key"),
        )


@dataclass(slots=True)
class SettlementPaymentRecord:
    settlement_tx_id: str
    amount: Decimal
    local_date: str  # YYYY-MM-DD
    local_time: str  # HH:MM:SS
    country: str
    target_sheet: Optional[str] = None
    target_workbook_rel: Optional[str] = None
    note: str = ""

    def to_dict(self) -> Dict[str, Any]:
        return {
            "settlement_tx_id": self.settlement_tx_id,
            "amount": money_str(self.amount),
            "local_date": self.local_date,
            "local_time": self.local_time,
            "country": self.country,
            "target_sheet": self.target_sheet,
            "target_workbook_rel": self.target_workbook_rel,
            "note": self.note,
        }

    @classmethod
    def from_dict(cls, data: Dict[str, Any]) -> "SettlementPaymentRecord":
        return cls(
            settlement_tx_id=str(data["settlement_tx_id"]),
            amount=quantize_money(data["amount"]),
            local_date=str(data["local_date"]),
            local_time=str(data.get("local_time") or ""),
            country=str(data.get("country") or ""),
            target_sheet=data.get("target_sheet"),
            target_workbook_rel=data.get("target_workbook_rel"),
            note=str(data.get("note") or ""),
        )


@dataclass(slots=True)
class ObligationRecord:
    obligation_id: str  # e.g. OB-05-01
    obligation_type: str
    counterparty: str
    currency: str
    original_amount: Decimal
    status: str = "UNRESOLVED"  # UNRESOLVED, PARTIALLY RESOLVED, RESOLVED, WRITTEN OFF, FORFEITED, TREAT
    summary_text: str = ""
    settlements: List[SettlementPaymentRecord] = field(default_factory=list)
    forfeited_amount: Decimal = ZERO
    written_off_amount: Decimal = ZERO
    due_date: Optional[str] = None  # Optional explicitly agreed ISO YYYY-MM-DD (never inferred)

    def __post_init__(self) -> None:
        if self.due_date is not None:
            text = str(self.due_date).strip()
            if not text:
                self.due_date = None
            else:
                self.due_date = date.fromisoformat(text).isoformat()

    @property
    def settled_amount(self) -> Decimal:
        total = ZERO
        for s in self.settlements:
            total += quantize_money(s.amount)
        return quantize_money(total)

    @property
    def remaining_amount(self) -> Decimal:
        if self.status in ("TREAT", "NO REPAYMENT REQUIRED"):
            return ZERO
        rem = quantize_money(
            self.original_amount - self.settled_amount - self.forfeited_amount - self.written_off_amount
        )
        return max(ZERO, rem)

    def refresh_status(self) -> None:
        if self.obligation_type == "treat":
            self.status = "TREAT"
            return
        if self.forfeited_amount > ZERO and self.written_off_amount > ZERO and self.remaining_amount == ZERO:
            self.status = "FORFEITED / WRITTEN OFF"
            return
        if self.forfeited_amount > ZERO and self.remaining_amount == ZERO:
            self.status = "FORFEITED"
            return
        if self.written_off_amount > ZERO and self.remaining_amount == ZERO:
            self.status = "WRITTEN OFF"
            return
        if self.remaining_amount == ZERO:
            self.status = "RESOLVED"
        elif self.settled_amount > ZERO or self.forfeited_amount > ZERO or self.written_off_amount > ZERO:
            self.status = "PARTIALLY RESOLVED"
        else:
            self.status = "UNRESOLVED"

    def render_status_text(self) -> str:
        due_tag = f" [Due: {self.due_date}]" if self.due_date else ""

        def _with_due(text: str) -> str:
            if not due_tag or f"[Due: {self.due_date}]" in text:
                return text
            return f"{text}{due_tag}"

        if self.summary_text and not self.settlements and self.status in ("UNRESOLVED", "TREAT"):
            return _with_due(self.summary_text)
        amt_str = f"{quantize_money(self.original_amount):.2f} {self.currency}"
        rem_str = f"{self.remaining_amount:.2f} {self.currency}"
        set_str = f"{self.settled_amount:.2f} {self.currency}"

        if self.status == "TREAT":
            return f"TREAT — {self.counterparty}. No repayment expected."
        if self.status == "FORFEITED / WRITTEN OFF":
            return _with_due(
                f"FORFEITED / WRITTEN OFF — {self.counterparty}: "
                f"forfeited: {quantize_money(self.forfeited_amount):.2f} {self.currency}, "
                f"written off: {quantize_money(self.written_off_amount):.2f} {self.currency} "
                f"(settled: {set_str})."
            )
        if self.status == "FORFEITED":
            return _with_due(
                f"FORFEITED — {self.counterparty}: {quantize_money(self.forfeited_amount):.2f} "
                f"{self.currency} forfeited (returned: {set_str})."
            )
        if self.status == "WRITTEN OFF":
            return _with_due(
                f"WRITTEN OFF — {self.counterparty}: {quantize_money(self.written_off_amount):.2f} "
                f"{self.currency} written off (settled: {set_str})."
            )

        if self.status == "RESOLVED":
            last = self.settlements[-1] if self.settlements else None
            if last:
                return _with_due(
                    f"RESOLVED — {self.counterparty} settled {set_str} "
                    f"(latest: {last.local_date} {last.local_time}, {last.country}, Tx {last.settlement_tx_id})."
                )
            return _with_due(f"RESOLVED — {self.counterparty} ({amt_str}).")

        if self.status == "PARTIALLY RESOLVED":
            extras: List[str] = []
            if self.forfeited_amount > ZERO:
                extras.append(f"forfeited: {quantize_money(self.forfeited_amount):.2f} {self.currency}")
            if self.written_off_amount > ZERO:
                extras.append(f"written off: {quantize_money(self.written_off_amount):.2f} {self.currency}")
            extra_str = f" ({', '.join(extras)})" if extras else ""
            return _with_due(
                f"PARTIALLY RESOLVED — {self.counterparty}: {set_str} settled of {amt_str}{extra_str}; "
                f"{rem_str} remaining."
            )

        if self.obligation_type in ("receivable_shared", "subscription_shared"):
            return _with_due(f"UNRESOLVED — {self.counterparty} owes me {rem_str}.")
        if self.obligation_type == "advance_held":
            return _with_due(f"UNRESOLVED — Holding {rem_str} on behalf of {self.counterparty}.")
        if self.obligation_type == "payable_shared":
            return _with_due(f"UNRESOLVED — I owe {self.counterparty} {rem_str}.")
        if self.obligation_type == "loan_receivable":
            return _with_due(f"UNRESOLVED — Loan lent to {self.counterparty}: {rem_str} outstanding.")
        if self.obligation_type == "loan_payable":
            return _with_due(f"UNRESOLVED — Loan borrowed from {self.counterparty}: {rem_str} outstanding.")
        if self.obligation_type == "deposit_recoverable":
            return _with_due(f"UNRESOLVED — Recoverable deposit with {self.counterparty}: {rem_str}.")
        if self.obligation_type == "deposit_repayable":
            return _with_due(f"UNRESOLVED — Refundable deposit held for {self.counterparty}: {rem_str}.")
        return _with_due(f"UNRESOLVED — {self.counterparty}: {rem_str}.")

    def to_dict(self) -> Dict[str, Any]:
        return {
            "obligation_id": self.obligation_id,
            "obligation_type": self.obligation_type,
            "counterparty": self.counterparty,
            "currency": self.currency,
            "original_amount": money_str(self.original_amount),
            "settled_amount": money_str(self.settled_amount),
            "forfeited_amount": money_str(self.forfeited_amount),
            "written_off_amount": money_str(self.written_off_amount),
            "remaining_amount": money_str(self.remaining_amount),
            "status": self.status,
            "due_date": self.due_date,
            "summary_text": self.render_status_text(),
            "settlements": [s.to_dict() for s in self.settlements],
        }

    @classmethod
    def from_dict(cls, data: Dict[str, Any]) -> "ObligationRecord":
        obj = cls(
            obligation_id=str(data["obligation_id"]),
            obligation_type=str(data["obligation_type"]),
            counterparty=str(data["counterparty"]),
            currency=str(data["currency"]),
            original_amount=quantize_money(data["original_amount"]),
            status=str(data.get("status") or "UNRESOLVED"),
            summary_text=str(data.get("summary_text") or ""),
            settlements=[
                SettlementPaymentRecord.from_dict(s) for s in (data.get("settlements") or [])
            ],
            forfeited_amount=quantize_money(data.get("forfeited_amount") or ZERO),
            written_off_amount=quantize_money(data.get("written_off_amount") or ZERO),
            due_date=data.get("due_date") or None,
        )
        obj.refresh_status()
        return obj


@dataclass(slots=True)
class TransactionRecord:
    transaction_id: str
    account_id: str
    account_display_name: str
    currency: str
    transaction_type: str
    title: str
    summary_description: str
    primary_category: str
    primary_subcategory: str
    local_date: date
    local_time: time
    country: str
    income_cycle: str
    items: List[TransactionItem]
    verified_total: Decimal  # Actual verified account-currency movement
    balance_before: Decimal
    balance_after: Decimal
    # Timestamps & location metadata
    local_timezone: Optional[str] = None
    utc_offset: Optional[str] = None
    bank_timestamp: Optional[str] = None
    bank_timezone: Optional[str] = None
    gps_coordinates: Optional[str] = None
    location_name: Optional[str] = None
    # Merchant / references / Independent Receipt & Bank Totals (Audit #4)
    merchant: Optional[str] = None
    receipt_number: Optional[str] = None
    bank_reference: Optional[str] = None
    receipt_subtotal: Optional[Decimal] = None  # Independently extracted/approved receipt subtotal
    receipt_tax_total: Optional[Decimal] = None  # Independently extracted/approved receipt tax
    receipt_final_total: Optional[Decimal] = None  # Independently extracted/approved receipt final total
    receipt_discount_total: Decimal = ZERO
    receipt_service_charge: Decimal = ZERO
    receipt_rounding_adjustment: Decimal = ZERO
    bank_deduction: Optional[Decimal] = None  # Independently extracted/approved bank deduction (NEVER silently cloned)
    purchase_currency: Optional[str] = None
    purchase_amount: Optional[Decimal] = None
    exchange_rate: Optional[Decimal] = None
    # Direction / transfer / relationships
    flow_direction: str = ""  # outgoing, incoming, non_monetary
    counterparty_account_id: Optional[str] = None
    counterparty_account_display: Optional[str] = None
    counterparty_currency: Optional[str] = None
    counterparty_amount: Optional[Decimal] = None
    related_transaction_ids: List[str] = field(default_factory=list)
    obligations: List[ObligationRecord] = field(default_factory=list)
    # Evidence & verification metadata
    evidence: List[EvidenceItem] = field(default_factory=list)
    html_proof_relative_path: Optional[str] = None
    html_proof_sha256: Optional[str] = None
    canonical_evidence_account_id: Optional[str] = None
    ocr_verification: Dict[str, Any] = field(default_factory=dict)
    owner_approval: Dict[str, Any] = field(default_factory=dict)
    metadata_provenance: Dict[str, Any] = field(default_factory=dict)
    is_canonical: Optional[bool] = None
    schema_version: str = SCHEMA_VERSION

    def __post_init__(self) -> None:
        if self.is_canonical is None and self.local_date is not None:
            self.is_canonical = self.local_date >= CANONICAL_START_DATE
        if not self.flow_direction:
            meta = TRANSACTION_TYPES.get(self.transaction_type, {})
            self.flow_direction = meta.get("flow", "outgoing")
            if self.flow_direction == "transfer":
                self.flow_direction = "outgoing"

    @property
    def year(self) -> int:
        return self.local_date.year

    @property
    def table_theme(self) -> str:
        meta = TRANSACTION_TYPES.get(self.transaction_type, {})
        theme = meta.get("table_theme")
        if theme:
            return theme
        if self.flow_direction == "incoming":
            return "incoming"
        if self.flow_direction == "non_monetary":
            return "non_monetary"
        return "outgoing"

    @property
    def proof_display_text(self) -> str:
        if not self.evidence:
            return ""
        ordered = sorted(self.evidence, key=lambda e: (e.sequence, e.display_label))
        labels: List[str] = []
        for ev in ordered:
            if ev.display_label not in labels:
                labels.append(ev.display_label)
        return ", ".join(labels)


@dataclass
class ValidationReport:
    ok: bool = True
    errors: List[str] = field(default_factory=list)
    warnings: List[str] = field(default_factory=list)
    checks: Dict[str, Any] = field(default_factory=dict)

    def add_error(self, message: str) -> None:
        self.ok = False
        self.errors.append(message)

    def add_warning(self, message: str) -> None:
        self.warnings.append(message)

    def to_dict(self) -> Dict[str, Any]:
        return {
            "ok": self.ok,
            "errors": list(self.errors),
            "warnings": list(self.warnings),
            "checks": dict(self.checks),
        }
