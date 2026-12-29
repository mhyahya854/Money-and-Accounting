"""Typed, deterministic data models for Money and Accounting.

Audit Round 1 guarantees:
- Strict separation between independent extracted totals (receipt_subtotal, receipt_tax_total,
  receipt_final_total, bank_deduction) and calculated item totals.
- No silent fabrication of bank_deduction from verified_total, no zero defaults for unknown tax.
- Explicit metadata provenance tracking when JSON is regenerated from canonical Excel.
"""

from __future__ import annotations

import re
from dataclasses import dataclass, field
from datetime import date, time
from decimal import Decimal
from typing import Any, Dict, List, Optional, Sequence, Tuple

from .constants import SCHEMA_VERSION, TRANSACTION_TYPES
from .money import ZERO, money_str, quantize_money, to_decimal

VALID_SETTLEMENT_EVENT_TYPES = frozenset(
    {
        "settlement",
        "forfeiture",
        "write_off",
        "reversal",
        "denial",
        "capitalized_interest",
        "novation",
        "offset",
        "direct_third_party",
        "deposit_applied",
        "waiver",
        "revision",
    }
)
VALID_EVENT_LEG_ROLES = frozenset({"source", "destination", "fee", "payment", "refund", "income"})
VALID_TIME_PRECISIONS = frozenset({"exact", "date_only", "time_range"})
_CURRENCY_CODE_RE = re.compile(r"^[A-Z]{3,5}$")


def _is_valid_iso_date(raw: Optional[str]) -> bool:
    if not raw:
        return False
    try:
        date.fromisoformat(str(raw).strip())
        return True
    except ValueError:
        return False


def format_obligation_status_text(
    *,
    obligation_type: str,
    counterparty: str,
    currency: str,
    original_amount: Decimal,
    settled_amount: Decimal,
    forfeited_amount: Decimal,
    written_off_amount: Decimal,
    remaining_amount: Decimal,
    status: str,
    due_date: Optional[str] = None,
    settlements: Sequence["SettlementPaymentRecord"] = (),
    summary_text: str = "",
) -> str:
    """Pure, read-only status-text formatter shared by `ObligationRecord` and Feature 9 analytics."""
    ccy = str(currency).upper()
    if status == "TREAT" or obligation_type == "treat":
        if summary_text and not settlements:
            return summary_text
        return f"TREAT — {counterparty}. No repayment expected."

    due_tag = f" [Due: {due_date}]" if due_date else ""

    def _with_due(text: str) -> str:
        if not due_tag or text.rstrip().endswith(due_tag.strip()):
            return text
        return f"{text}{due_tag}"

    if summary_text and not settlements and status == "UNRESOLVED":
        return _with_due(summary_text)

    amt_str = f"{money_str(original_amount, currency=ccy)} {ccy}"
    rem_str = f"{money_str(remaining_amount, currency=ccy)} {ccy}"
    set_str = f"{money_str(settled_amount, currency=ccy)} {ccy}"

    if status == "FORFEITED / WRITTEN OFF":
        return _with_due(
            f"FORFEITED / WRITTEN OFF — {counterparty}: "
            f"forfeited: {money_str(forfeited_amount, currency=ccy)} {ccy}, "
            f"written off: {money_str(written_off_amount, currency=ccy)} {ccy} "
            f"(settled: {set_str})."
        )
    if status == "FORFEITED":
        return _with_due(
            f"FORFEITED — {counterparty}: {money_str(forfeited_amount, currency=ccy)} "
            f"{ccy} forfeited (returned: {set_str})."
        )
    if status == "WRITTEN OFF":
        return _with_due(
            f"WRITTEN OFF — {counterparty}: {money_str(written_off_amount, currency=ccy)} "
            f"{ccy} written off (settled: {set_str})."
        )
    if status == "DENIED":
        return _with_due(f"DENIED — {counterparty}: expected {amt_str} denied (remaining claim: {rem_str}).")
    if status == "NOVATED":
        return _with_due(f"NOVATED — {counterparty}: {amt_str} transferred to new holder/contract.")
    if status == "OVERPAID":
        return _with_due(f"OVERPAID — {counterparty}: settled {set_str} exceeds confirmed obligation ({amt_str}).")
    if status == "DISPUTED":
        return _with_due(f"DISPUTED — {counterparty}: {rem_str} open (portion under dispute).")
    if status == "RESOLVED":
        last = settlements[-1] if settlements else None
        if last is not None:
            dt_part = f"{last.local_date} {last.local_time}".strip()
            return _with_due(
                f"RESOLVED — {counterparty} settled {set_str} "
                f"(latest: {dt_part}, {last.country}, Tx {last.settlement_tx_id})."
            )
        return _with_due(f"RESOLVED — {counterparty} ({amt_str}).")
    if status == "PARTIALLY RESOLVED":
        extras: List[str] = []
        if forfeited_amount > ZERO:
            extras.append(f"forfeited: {money_str(forfeited_amount, currency=ccy)} {ccy}")
        if written_off_amount > ZERO:
            extras.append(f"written off: {money_str(written_off_amount, currency=ccy)} {ccy}")
        extra_str = f" ({', '.join(extras)})" if extras else ""
        return _with_due(
            f"PARTIALLY RESOLVED — {counterparty}: {set_str} settled of {amt_str}{extra_str}; "
            f"{rem_str} remaining."
        )
    if obligation_type in ("receivable_shared", "subscription_shared"):
        return _with_due(f"UNRESOLVED — {counterparty} owes me {rem_str}.")
    if obligation_type == "advance_held":
        return _with_due(f"UNRESOLVED — Holding {rem_str} on behalf of {counterparty}.")
    if obligation_type == "payable_shared":
        return _with_due(f"UNRESOLVED — I owe {counterparty} {rem_str}.")
    if obligation_type == "loan_receivable":
        return _with_due(f"UNRESOLVED — Loan lent to {counterparty}: {rem_str} outstanding.")
    if obligation_type == "loan_payable":
        return _with_due(f"UNRESOLVED — Loan borrowed from {counterparty}: {rem_str} outstanding.")
    if obligation_type == "deposit_recoverable":
        return _with_due(f"UNRESOLVED — Recoverable deposit with {counterparty}: {rem_str}.")
    if obligation_type == "deposit_repayable":
        return _with_due(f"UNRESOLVED — Refundable deposit held for {counterparty}: {rem_str}.")
    if obligation_type == "money_in_transit":
        return _with_due(f"UNRESOLVED — Funds in transit via {counterparty}: {rem_str}.")
    if obligation_type == "refund_pending":
        return _with_due(f"UNRESOLVED — Expected refund from {counterparty}: {rem_str}.")
    if obligation_type == "recovery_claim":
        return _with_due(f"UNRESOLVED — Recovery claim against {counterparty}: {rem_str} outstanding.")
    if obligation_type == "chargeback_claim":
        return _with_due(f"UNRESOLVED — Chargeback dispute with {counterparty}: {rem_str} open.")
    if obligation_type == "provisional_credit":
        return _with_due(f"UNRESOLVED — Provisional credit from {counterparty}: {rem_str} subject to reversal.")
    if obligation_type == "installment_payable":
        return _with_due(f"UNRESOLVED — Installment plan with {counterparty}: {rem_str} remaining.")
    if obligation_type == "insurance_claim_receivable":
        return _with_due(f"UNRESOLVED — Approved insurance claim from {counterparty}: {rem_str} pending payout.")
    if obligation_type == "customer_prepayment":
        return _with_due(f"UNRESOLVED — Customer prepayment held for {counterparty}: {rem_str}.")
    return _with_due(f"UNRESOLVED — {counterparty}: {rem_str}.")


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

    def known_institutions(self) -> List[str]:
        """Return current and prior institution names recorded across bank mergers."""
        names: List[str] = []
        if self.institution:
            names.append(self.institution)
        for m in re.finditer(r"\[FormerInst:\s*([^\]]+)\]", self.notes or ""):
            for tok in m.group(1).split(","):
                t = tok.strip()
                if t and t not in names:
                    names.append(t)
        return names

    def known_external_identifiers(self) -> List[str]:
        """Return external account numbers/IBANs/aliases recorded in registry notes."""
        ids: List[str] = []
        for m in re.finditer(r"\[Aliases:\s*([^\]]+)\]", self.notes or ""):
            for tok in m.group(1).split(","):
                t = tok.strip()
                if t and t not in ids:
                    ids.append(t)
        return ids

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
    service_date: Optional[str] = None  # Observed trip/service date (e.g. batched offline transit taps)
    component_type: Optional[str] = None  # gross | deduction | non_cash_redemption | financed_principal | principal | interest | fee | escrow | reimbursement | earned_revenue | deposit_applied | cash_discrepancy

    def to_dict(self, *, currency: Optional[str] = None) -> Dict[str, Any]:
        out: Dict[str, Any] = {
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
            "pre_tax_price": money_str(self.pre_tax_price, currency=currency) if self.pre_tax_price is not None else None,
            "tax_amount": money_str(self.tax_amount, currency=currency) if self.tax_amount is not None else None,
            "tax_rate_percent": money_str(self.tax_rate_percent) if self.tax_rate_percent is not None else None,
            "tax_mode": self.tax_mode,
            "discount_amount": money_str(self.discount_amount, currency=currency),
            "service_charge_amount": money_str(self.service_charge_amount, currency=currency),
            "final_price": money_str(self.final_price, currency=currency),
            "original_currency": self.original_currency,
            "original_amount": (
                money_str(self.original_amount, currency=self.original_currency)
                if self.original_amount is not None
                else None
            ),
            "running_balance": (
                money_str(self.running_balance, currency=currency)
                if self.running_balance is not None
                else None
            ),
            "note": self.note,
        }
        if self.service_date:
            out["service_date"] = self.service_date
        if self.component_type:
            out["component_type"] = self.component_type
        return out

    @classmethod
    def from_dict(cls, data: Dict[str, Any], *, currency: Optional[str] = None) -> "TransactionItem":
        raw_tax = data.get("tax_amount")
        tax_mode = str(data.get("tax_mode") or ("unknown" if raw_tax in (None, "") else "exclusive"))
        orig_ccy = data.get("original_currency")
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
                quantize_money(data["pre_tax_price"], currency=currency)
                if data.get("pre_tax_price") not in (None, "")
                else None
            ),
            tax_amount=(
                quantize_money(raw_tax, currency=currency)
                if raw_tax not in (None, "")
                else None
            ),
            tax_rate_percent=(
                to_decimal(data["tax_rate_percent"])
                if data.get("tax_rate_percent") not in (None, "")
                else None
            ),
            tax_mode=tax_mode,
            discount_amount=quantize_money(data.get("discount_amount") or ZERO, currency=currency),
            service_charge_amount=quantize_money(data.get("service_charge_amount") or ZERO, currency=currency),
            final_price=quantize_money(data["final_price"], currency=currency),
            original_currency=orig_ccy,
            original_amount=(
                quantize_money(data["original_amount"], currency=orig_ccy)
                if data.get("original_amount") not in (None, "")
                else None
            ),
            running_balance=(
                quantize_money(data["running_balance"], currency=currency)
                if data.get("running_balance") not in (None, "")
                else None
            ),
            note=data.get("note"),
            product_group_key=data.get("product_group_key"),
            service_date=data.get("service_date") or None,
            component_type=data.get("component_type") or None,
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
    event_type: str = "settlement"  # settlement | forfeiture | write_off

    def __post_init__(self) -> None:
        ev = str(self.event_type or "settlement").strip().lower()
        if ev not in VALID_SETTLEMENT_EVENT_TYPES:
            raise ValueError(f"Unsupported settlement event_type {self.event_type!r}.")
        self.event_type = ev
        dec_amt = to_decimal(self.amount)
        exp = dec_amt.as_tuple().exponent
        if isinstance(exp, int) and exp == -3:
            self.amount = quantize_money(dec_amt, places=Decimal("0.001"))
        else:
            self.amount = quantize_money(dec_amt)
        if self.amount < ZERO:
            raise ValueError(f"Settlement/adjustment amount cannot be negative, got {self.amount}.")

    def to_dict(self, *, currency: Optional[str] = None) -> Dict[str, Any]:
        out: Dict[str, Any] = {
            "settlement_tx_id": self.settlement_tx_id,
            "amount": money_str(self.amount, currency=currency),
            "local_date": self.local_date,
            "local_time": self.local_time,
            "country": self.country,
            "target_sheet": self.target_sheet,
            "target_workbook_rel": self.target_workbook_rel,
            "note": self.note,
        }
        if self.event_type != "settlement":
            out["event_type"] = self.event_type
        return out

    @classmethod
    def from_dict(cls, data: Dict[str, Any], *, currency: Optional[str] = None) -> "SettlementPaymentRecord":
        return cls(
            settlement_tx_id=str(data["settlement_tx_id"]),
            amount=quantize_money(data["amount"], currency=currency),
            local_date=str(data["local_date"]),
            local_time=str(data.get("local_time") or ""),
            country=str(data.get("country") or ""),
            target_sheet=data.get("target_sheet"),
            target_workbook_rel=data.get("target_workbook_rel"),
            note=str(data.get("note") or ""),
            event_type=str(data.get("event_type") or "settlement"),
        )


@dataclass(slots=True)
class DueDateAmendmentRecord:
    """Chronological record of an explicitly agreed or amended obligation due date."""

    effective_date: Optional[str]  # ISO YYYY-MM-DD when agreed/amended, or None if legacy undated baseline
    due_date: Optional[str]  # ISO YYYY-MM-DD agreed due date, or None if explicitly cleared

    def __post_init__(self) -> None:
        if self.effective_date is not None:
            txt = str(self.effective_date).strip()
            self.effective_date = date.fromisoformat(txt).isoformat() if txt else None
        if self.due_date is not None:
            txt_d = str(self.due_date).strip()
            self.due_date = date.fromisoformat(txt_d).isoformat() if txt_d else None

    def to_dict(self) -> Dict[str, Any]:
        return {
            "effective_date": self.effective_date,
            "due_date": self.due_date,
        }

    @classmethod
    def from_dict(cls, data: Dict[str, Any]) -> "DueDateAmendmentRecord":
        return cls(
            effective_date=data.get("effective_date") or None,
            due_date=data.get("due_date") or None,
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
    adjustments: List[SettlementPaymentRecord] = field(default_factory=list)  # Verified dated adjustments
    due_date_history: List[DueDateAmendmentRecord] = field(default_factory=list)  # Dated due-date agreement/amendment log
    disputed_amount: Decimal = ZERO  # Explicitly disputed portion (Scenario 068)
    disputed_item_ids: List[str] = field(default_factory=list)
    rate_history: List[Dict[str, Any]] = field(default_factory=list)  # Variable loan rate history (Scenario 053)
    schedule_amendments: List[Dict[str, Any]] = field(default_factory=list)  # Rescheduled maturity/installments (055)
    unearned_forecast_interest: Optional[Decimal] = None  # Early-payoff waived unearned interest (048)
    revised_original_amount: Optional[Decimal] = None  # Confirmed amount replacing estimated split (093)
    policy_terms: Optional[str] = None  # Explicit owner-supplied policy (e.g. cancellation policy 086)
    rejected_claim_personal_cost: bool = False  # Employer rejected expense claim restored to personal cost (085)

    def __post_init__(self) -> None:
        ccy = str(self.currency or "").strip().upper()
        if not _CURRENCY_CODE_RE.fullmatch(ccy):
            raise ValueError(f"Obligation {self.obligation_id} has invalid ISO currency code {self.currency!r}.")
        self.currency = ccy
        self.original_amount = quantize_money(self.original_amount, currency=ccy)
        self.forfeited_amount = quantize_money(self.forfeited_amount, currency=ccy)
        self.written_off_amount = quantize_money(self.written_off_amount, currency=ccy)
        self.disputed_amount = quantize_money(self.disputed_amount, currency=ccy)
        if self.revised_original_amount is not None:
            self.revised_original_amount = quantize_money(self.revised_original_amount, currency=ccy)
        if self.unearned_forecast_interest is not None:
            self.unearned_forecast_interest = quantize_money(self.unearned_forecast_interest, currency=ccy)
        for s in self.settlements:
            s.amount = quantize_money(s.amount, currency=ccy)
        for adj in self.adjustments:
            adj.amount = quantize_money(adj.amount, currency=ccy)
        if self.original_amount < ZERO:
            raise ValueError(f"Obligation {self.obligation_id} original_amount cannot be negative.")
        if self.forfeited_amount < ZERO or self.written_off_amount < ZERO or self.disputed_amount < ZERO:
            raise ValueError(f"Obligation {self.obligation_id} forfeited/written_off/disputed amounts cannot be negative.")
        if self.due_date is not None:
            text = str(self.due_date).strip()
            if not text:
                self.due_date = None
            else:
                self.due_date = date.fromisoformat(text).isoformat()
        if self.obligation_type == "treat":
            self.due_date = None
            self.due_date_history = []
        for s in self.settlements:
            if s.event_type != "settlement":
                raise ValueError(
                    f"Obligation settlement on {self.obligation_id} must have event_type 'settlement', "
                    f"got {s.event_type!r}."
                )
        for adj in self.adjustments:
            if adj.event_type == "settlement" or adj.event_type not in VALID_SETTLEMENT_EVENT_TYPES:
                raise ValueError(
                    f"Obligation adjustment on {self.obligation_id} has unsupported event_type {adj.event_type!r}."
                )
        if self.adjustments:
            dated_f = self.dated_forfeited_amount
            dated_w = self.dated_written_off_amount
            all_f = self._dedup_adjustment_sum("forfeiture", require_valid_date=False)
            all_w = self._dedup_adjustment_sum("write_off", require_valid_date=False)
            if self.forfeited_amount == ZERO and all_f > ZERO:
                self.forfeited_amount = all_f
            elif self.forfeited_amount > ZERO and self.forfeited_amount < dated_f:
                raise ValueError(
                    f"Obligation {self.obligation_id} forfeited_amount ({self.forfeited_amount}) "
                    f"is less than dated forfeiture events ({dated_f})."
                )
            if self.written_off_amount == ZERO and all_w > ZERO:
                self.written_off_amount = all_w
            elif self.written_off_amount > ZERO and self.written_off_amount < dated_w:
                raise ValueError(
                    f"Obligation {self.obligation_id} written_off_amount ({self.written_off_amount}) "
                    f"is less than dated write-off events ({dated_w})."
                )

    def _raw_dated_adjustment_sum(self, kind: str) -> Decimal:
        if not self.adjustments:
            return quantize_money(ZERO, currency=self.currency)
        total = quantize_money(ZERO, currency=self.currency)
        for a in self.adjustments:
            if a.event_type == kind and _is_valid_iso_date(a.local_date):
                total += quantize_money(a.amount, currency=self.currency)
        return quantize_money(total, currency=self.currency)

    def _dedup_adjustment_sum(self, kind: str, *, require_valid_date: bool = True) -> Decimal:
        if not self.adjustments:
            return quantize_money(ZERO, currency=self.currency)
        from .numbering import normalize_tx_id

        total = quantize_money(ZERO, currency=self.currency)
        seen: set[str] = set()
        for a in self.adjustments:
            if a.event_type != kind:
                continue
            if require_valid_date and not _is_valid_iso_date(a.local_date):
                continue
            tid = str(a.settlement_tx_id or "").strip()
            if tid:
                key = normalize_tx_id(tid)
                if key in seen:
                    continue
                seen.add(key)
            total += quantize_money(a.amount, currency=self.currency)
        return quantize_money(total, currency=self.currency)

    @property
    def dated_forfeited_amount(self) -> Decimal:
        return self._dedup_adjustment_sum("forfeiture", require_valid_date=True)

    @property
    def dated_written_off_amount(self) -> Decimal:
        return self._dedup_adjustment_sum("write_off", require_valid_date=True)

    @property
    def legacy_undated_forfeited_amount(self) -> Decimal:
        z = quantize_money(ZERO, currency=self.currency)
        return max(
            z,
            quantize_money(
                quantize_money(self.forfeited_amount, currency=self.currency)
                - self._raw_dated_adjustment_sum("forfeiture"),
                currency=self.currency,
            ),
        )

    @property
    def legacy_undated_written_off_amount(self) -> Decimal:
        z = quantize_money(ZERO, currency=self.currency)
        return max(
            z,
            quantize_money(
                quantize_money(self.written_off_amount, currency=self.currency)
                - self._raw_dated_adjustment_sum("write_off"),
                currency=self.currency,
            ),
        )

    @property
    def reversed_amount(self) -> Decimal:
        return self._dedup_adjustment_sum("reversal", require_valid_date=False)

    @property
    def capitalized_interest_amount(self) -> Decimal:
        return self._dedup_adjustment_sum("capitalized_interest", require_valid_date=False)

    @property
    def non_cash_settled_amount(self) -> Decimal:
        total = quantize_money(ZERO, currency=self.currency)
        for kind in ("novation", "offset", "direct_third_party", "deposit_applied"):
            total = quantize_money(
                total + self._dedup_adjustment_sum(kind, require_valid_date=False),
                currency=self.currency,
            )
        return total

    @property
    def effective_principal(self) -> Decimal:
        base = self.revised_original_amount if self.revised_original_amount is not None else self.original_amount
        return quantize_money(base + self.capitalized_interest_amount, currency=self.currency)

    @property
    def settled_amount(self) -> Decimal:
        z = quantize_money(ZERO, currency=self.currency)
        total = z
        for s in self.settlements:
            total += quantize_money(s.amount, currency=self.currency)
        net = quantize_money(total - self.reversed_amount, currency=self.currency)
        return max(z, net)

    @property
    def overpayment_due_back(self) -> Decimal:
        z = quantize_money(ZERO, currency=self.currency)
        if self.status in ("TREAT", "NO REPAYMENT REQUIRED"):
            return z
        paid = quantize_money(self.settled_amount + self.non_cash_settled_amount, currency=self.currency)
        return max(z, quantize_money(paid - self.effective_principal, currency=self.currency))

    @property
    def remaining_amount(self) -> Decimal:
        z = quantize_money(ZERO, currency=self.currency)
        if self.status in ("TREAT", "NO REPAYMENT REQUIRED"):
            return z
        rem = quantize_money(
            self.effective_principal
            - self.settled_amount
            - self.non_cash_settled_amount
            - self.forfeited_amount
            - self.written_off_amount,
            currency=self.currency,
        )
        return max(z, rem)

    def refresh_status(self) -> None:
        if self.obligation_type == "treat":
            self.status = "TREAT"
            return
        if self.overpayment_due_back > ZERO:
            self.status = "OVERPAID"
            return
        if any(a.event_type == "novation" for a in self.adjustments) and self.remaining_amount == ZERO:
            self.status = "NOVATED"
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
        elif (
            self.settled_amount > ZERO
            or self.non_cash_settled_amount > ZERO
            or self.forfeited_amount > ZERO
            or self.written_off_amount > ZERO
        ):
            self.status = "PARTIALLY RESOLVED"
        elif self.disputed_amount > ZERO:
            self.status = "DISPUTED"
        elif any(a.event_type == "denial" for a in self.adjustments):
            self.status = "DENIED"
        else:
            self.status = "UNRESOLVED"

    def render_status_text(self) -> str:
        return format_obligation_status_text(
            obligation_type=self.obligation_type,
            counterparty=self.counterparty,
            currency=self.currency,
            original_amount=self.original_amount,
            settled_amount=self.settled_amount,
            forfeited_amount=self.forfeited_amount,
            written_off_amount=self.written_off_amount,
            remaining_amount=self.remaining_amount,
            status=self.status,
            due_date=self.due_date,
            settlements=self.settlements,
            summary_text=self.summary_text,
        )

    def to_dict(self) -> Dict[str, Any]:
        ccy = self.currency
        out: Dict[str, Any] = {
            "obligation_id": self.obligation_id,
            "obligation_type": self.obligation_type,
            "counterparty": self.counterparty,
            "currency": ccy,
            "original_amount": money_str(self.original_amount, currency=ccy),
            "settled_amount": money_str(self.settled_amount, currency=ccy),
            "forfeited_amount": money_str(self.forfeited_amount, currency=ccy),
            "written_off_amount": money_str(self.written_off_amount, currency=ccy),
            "remaining_amount": money_str(self.remaining_amount, currency=ccy),
            "status": self.status,
            "due_date": self.due_date,
            "summary_text": self.render_status_text(),
            "settlements": [s.to_dict(currency=ccy) for s in self.settlements],
        }
        if self.adjustments:
            out["adjustments"] = [a.to_dict(currency=ccy) for a in self.adjustments]
        if self.due_date_history:
            out["due_date_history"] = [d.to_dict() for d in self.due_date_history]
        if self.disputed_amount > ZERO:
            out["disputed_amount"] = money_str(self.disputed_amount, currency=ccy)
        if self.disputed_item_ids:
            out["disputed_item_ids"] = list(self.disputed_item_ids)
        if self.rate_history:
            out["rate_history"] = list(self.rate_history)
        if self.schedule_amendments:
            out["schedule_amendments"] = list(self.schedule_amendments)
        if self.unearned_forecast_interest is not None:
            out["unearned_forecast_interest"] = money_str(self.unearned_forecast_interest, currency=ccy)
        if self.revised_original_amount is not None:
            out["revised_original_amount"] = money_str(self.revised_original_amount, currency=ccy)
        if self.overpayment_due_back > ZERO:
            out["overpayment_due_back"] = money_str(self.overpayment_due_back, currency=ccy)
        if self.policy_terms:
            out["policy_terms"] = self.policy_terms
        if self.rejected_claim_personal_cost:
            out["rejected_claim_personal_cost"] = True
        return out

    @classmethod
    def from_dict(cls, data: Dict[str, Any]) -> "ObligationRecord":
        ccy = str(data["currency"])
        obj = cls(
            obligation_id=str(data["obligation_id"]),
            obligation_type=str(data["obligation_type"]),
            counterparty=str(data["counterparty"]),
            currency=ccy,
            original_amount=quantize_money(data["original_amount"], currency=ccy),
            status=str(data.get("status") or "UNRESOLVED"),
            summary_text=str(data.get("summary_text") or ""),
            settlements=[
                SettlementPaymentRecord.from_dict(s, currency=ccy) for s in (data.get("settlements") or [])
            ],
            forfeited_amount=quantize_money(data.get("forfeited_amount") or ZERO, currency=ccy),
            written_off_amount=quantize_money(data.get("written_off_amount") or ZERO, currency=ccy),
            due_date=data.get("due_date") or None,
            adjustments=[
                SettlementPaymentRecord.from_dict(a, currency=ccy) for a in (data.get("adjustments") or [])
            ],
            due_date_history=[
                DueDateAmendmentRecord.from_dict(d) for d in (data.get("due_date_history") or [])
            ],
            disputed_amount=quantize_money(data.get("disputed_amount") or ZERO, currency=ccy),
            disputed_item_ids=list(data.get("disputed_item_ids") or []),
            rate_history=list(data.get("rate_history") or []),
            schedule_amendments=list(data.get("schedule_amendments") or []),
            unearned_forecast_interest=(
                quantize_money(data["unearned_forecast_interest"], currency=ccy)
                if data.get("unearned_forecast_interest") not in (None, "")
                else None
            ),
            revised_original_amount=(
                quantize_money(data["revised_original_amount"], currency=ccy)
                if data.get("revised_original_amount") not in (None, "")
                else None
            ),
            policy_terms=data.get("policy_terms") or None,
            rejected_claim_personal_cost=bool(data.get("rejected_claim_personal_cost", False)),
        )
        obj.refresh_status()
        return obj


def strip_inflight_obligation_events(ob: ObligationRecord, inflight_tx_id: str) -> ObligationRecord:
    """Return a read-only copy of `ob` with only settlement/adjustment events from `inflight_tx_id` removed.

    Used during crash recovery to verify prior transactions against Master/JSON without masking
    unrelated corruption on the targeted obligation.
    """
    from .numbering import tx_ids_equivalent

    kept_setts = [s for s in ob.settlements if not tx_ids_equivalent(s.settlement_tx_id, inflight_tx_id)]
    kept_adjs: List[SettlementPaymentRecord] = []
    removed_forf = ZERO
    removed_woff = ZERO
    for a in ob.adjustments:
        if tx_ids_equivalent(a.settlement_tx_id, inflight_tx_id):
            if a.event_type == "forfeiture":
                removed_forf += quantize_money(a.amount)
            elif a.event_type == "write_off":
                removed_woff += quantize_money(a.amount)
        else:
            kept_adjs.append(a)
    new_forf = max(ZERO, quantize_money(quantize_money(ob.forfeited_amount) - quantize_money(removed_forf)))
    new_woff = max(ZERO, quantize_money(quantize_money(ob.written_off_amount) - quantize_money(removed_woff)))
    stripped = ObligationRecord(
        obligation_id=ob.obligation_id,
        obligation_type=ob.obligation_type,
        counterparty=ob.counterparty,
        currency=ob.currency,
        original_amount=ob.original_amount,
        status=ob.status,
        summary_text=ob.summary_text,
        settlements=kept_setts,
        adjustments=kept_adjs,
        forfeited_amount=new_forf,
        written_off_amount=new_woff,
        due_date=ob.due_date,
        due_date_history=list(ob.due_date_history),
    )
    stripped.refresh_status()
    return stripped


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
    local_time: Optional[time]
    country: str
    income_cycle: str
    items: List[TransactionItem]
    verified_total: Decimal  # Actual verified account-currency movement
    balance_before: Decimal
    balance_after: Decimal
    # Timestamps & location metadata
    time_precision: str = "exact"  # exact | date_only | time_range
    local_time_range_start: Optional[time] = None
    local_time_range_end: Optional[time] = None
    local_date_range_start: Optional[date] = None
    local_date_range_end: Optional[date] = None
    local_date_uncertain: bool = False
    posting_date: Optional[date] = None  # Bank settlement/posting date when distinct from purchase local_date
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
    bank_recipient_name: Optional[str] = None
    attribution_confirmed: bool = False
    payment_status: Optional[str] = None  # e.g. "declined" (rejected before canonical commit)
    receipt_subtotal: Optional[Decimal] = None  # Independently extracted/approved receipt subtotal
    receipt_tax_total: Optional[Decimal] = None  # Independently extracted/approved receipt tax
    receipt_final_total: Optional[Decimal] = None  # Independently extracted/approved receipt final total
    receipt_discount_total: Decimal = ZERO
    receipt_service_charge: Decimal = ZERO
    receipt_rounding_adjustment: Decimal = ZERO
    bank_deduction: Optional[Decimal] = None  # Independently extracted/approved bank deduction (NEVER silently cloned)
    tip_amount: Optional[Decimal] = None  # Confirmed post-auth tip added after initial receipt/hold (Scenario 012)
    pending_hold_id: Optional[str] = None  # Linked two-phase pending hold ID (Scenarios 011-016)
    late_capture_flag: bool = False  # Flagged late capture after hold expiry (Scenario 016)
    purchase_currency: Optional[str] = None
    purchase_amount: Optional[Decimal] = None
    exchange_rate: Optional[Decimal] = None
    quoted_exchange_rate: Optional[Decimal] = None  # Sender-quoted rate when net deposit differs (Scenario 038)
    fee_breakdown_status: Optional[str] = None  # "unknown" | "verified" when intermediary fee split is unverified (038)
    fx_difference_amount: Optional[Decimal] = None  # Disclosed FX difference on overseas refund (Scenario 022)
    fx_difference_currency: Optional[str] = None
    excess_refund_reason: Optional[str] = None  # Required explanation when cumulative refunds exceed purchase (024)
    excess_refund_classification: Optional[str] = None  # Explicit classification for excess refund portion (024)
    refund_allocations: List[Dict[str, Any]] = field(default_factory=list)  # Multi-purchase combined refund splits (030)
    instruction_reference: Optional[str] = None  # Shared bank instruction ref across split transfer debits (039)
    cross_date_sweep: bool = False  # Midnight sweep whose two legs legitimately bear adjacent local dates (036)
    dst_ambiguity_status: Optional[str] = None  # Preserved DST fallback ambiguity / observed offset status (100)
    correction_history: List[Dict[str, Any]] = field(default_factory=list)  # Auditable posted correction trail (092, 099)
    cancellation_policy: Optional[str] = None  # Explicit owner-supplied policy for customer prepayments (086)
    gift_card_cost_basis: Optional[Decimal] = None  # Cash cost paid for discounted gift card (089)
    gift_card_face_value: Optional[Decimal] = None  # Face value of discounted gift card (089)
    shared_split_details: Optional[Dict[str, Any]] = None  # Occupancy/weighted/multi-payer/overpayment details (061-065, 069, 093)
    # Direction / transfer / relationships
    flow_direction: str = ""  # outgoing, incoming, non_monetary
    counterparty_account_id: Optional[str] = None
    counterparty_account_display: Optional[str] = None
    counterparty_currency: Optional[str] = None
    counterparty_amount: Optional[Decimal] = None
    event_leg_count: Optional[int] = None
    event_leg_role: Optional[str] = None  # source | destination | fee (explicit multi-leg events)
    event_account_ids: List[str] = field(default_factory=list)
    related_transaction_ids: List[str] = field(default_factory=list)
    obligations: List[ObligationRecord] = field(default_factory=list)
    # Evidence & verification metadata
    evidence: List[EvidenceItem] = field(default_factory=list)
    evidence_revisions: List[Dict[str, Any]] = field(default_factory=list)
    html_proof_relative_path: Optional[str] = None
    html_proof_sha256: Optional[str] = None
    canonical_evidence_account_id: Optional[str] = None
    ocr_verification: Dict[str, Any] = field(default_factory=dict)
    owner_approval: Dict[str, Any] = field(default_factory=dict)
    metadata_provenance: Dict[str, Any] = field(default_factory=dict)
    is_canonical: Optional[bool] = None
    schema_version: str = SCHEMA_VERSION
    # Keep the new option at the end so existing positional TransactionRecord callers retain their argument order.
    pending_hold_final_capture: bool = True

    def __post_init__(self) -> None:
        if not self.flow_direction:
            meta = TRANSACTION_TYPES.get(self.transaction_type, {})
            self.flow_direction = meta.get("flow", "outgoing")
            if self.flow_direction == "transfer":
                self.flow_direction = "outgoing"
        tp = str(self.time_precision or "exact").strip().lower()
        if tp not in VALID_TIME_PRECISIONS:
            raise ValueError(
                f"Unsupported time_precision {self.time_precision!r}; expected one of {sorted(VALID_TIME_PRECISIONS)}."
            )
        if tp == "exact" and self.local_time is None and (
            self.local_time_range_start is not None or self.local_time_range_end is not None
        ):
            tp = "time_range"
        self.time_precision = tp
        if tp == "date_only":
            self.local_time = None
            self.local_time_range_start = None
            self.local_time_range_end = None
        elif tp == "time_range":
            self.local_time = None
            if self.local_time_range_start is not None and self.local_time_range_end is not None:
                if self.local_time_range_start > self.local_time_range_end:
                    raise ValueError(
                        f"Invalid local_time range: start ({self.local_time_range_start}) > "
                        f"end ({self.local_time_range_end})."
                    )
        else:
            self.local_time_range_start = None
            self.local_time_range_end = None

    def observed_time_iso(self) -> Optional[str]:
        """Return observed HH:MM:SS strictly for `exact` precision, else None (never fabricates a clock)."""
        if self.time_precision == "exact" and self.local_time is not None:
            return self.local_time.strftime("%H:%M:%S")
        return None

    def observed_time_display(self) -> str:
        """Compact observed time representation for logs/sub-rows (never fabricates an unobserved time)."""
        if self.time_precision == "exact" and self.local_time is not None:
            return self.local_time.strftime("%H:%M:%S")
        if (
            self.time_precision == "time_range"
            and self.local_time_range_start is not None
            and self.local_time_range_end is not None
        ):
            return (
                f"{self.local_time_range_start.strftime('%H:%M:%S')}-"
                f"{self.local_time_range_end.strftime('%H:%M:%S')}"
            )
        return ""

    def observed_time_human(self) -> str:
        """Human-readable observed time for HTML proofs and Excel display (never shows synthetic times)."""
        if self.time_precision == "exact" and self.local_time is not None:
            return self.local_time.strftime("%I:%M %p").lstrip("0")
        if (
            self.time_precision == "time_range"
            and self.local_time_range_start is not None
            and self.local_time_range_end is not None
        ):
            s_disp = self.local_time_range_start.strftime("%I:%M %p").lstrip("0")
            e_disp = self.local_time_range_end.strftime("%I:%M %p").lstrip("0")
            return f"{s_disp} - {e_disp}"
        return "Time Unknown"

    def ordering_time_key(self) -> Tuple[time, int, time]:
        """Internal-only deterministic sort key within a calendar date.

        NEVER emit this value as an observed timestamp in Excel, JSON, HTML, or reports.
        """
        if self.time_precision == "exact" and self.local_time is not None:
            return (self.local_time, 0, self.local_time)
        if (
            self.time_precision == "time_range"
            and self.local_time_range_start is not None
            and self.local_time_range_end is not None
        ):
            return (self.local_time_range_start, 1, self.local_time_range_end)
        return (time(23, 59, 59), 2, time(23, 59, 59))

    def earliest_possible_time(self) -> time:
        """Earliest possible local wall-clock time consistent with this record's precision."""
        if self.time_precision == "exact" and self.local_time is not None:
            return self.local_time
        if self.time_precision == "time_range" and self.local_time_range_start is not None:
            return self.local_time_range_start
        return time(0, 0, 0)

    def latest_possible_time(self) -> time:
        """Latest possible local wall-clock time consistent with this record's precision."""
        if self.time_precision == "exact" and self.local_time is not None:
            return self.local_time
        if self.time_precision == "time_range" and self.local_time_range_end is not None:
            return self.local_time_range_end
        return time(23, 59, 59)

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
