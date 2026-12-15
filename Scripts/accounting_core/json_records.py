"""Structured JSON transaction sidecar manager (`json_records.py`).

One JSON file per transaction stored right beside its HTML proof inside
`<Account>/<YYYY>/Transaction Evidence/` (never a separate JSON directory).
Monetary fields are stored as exact decimal strings (never floats).
Excel remains the canonical source of truth; discrepancies are flagged, never
silently overridden from JSON.
"""

from __future__ import annotations

import json
from datetime import date, datetime, time
from pathlib import Path
from typing import Any, Dict, List, Optional

from .constants import SCHEMA_VERSION
from .models import (
    EvidenceItem,
    ObligationRecord,
    TransactionItem,
    TransactionRecord,
)
from .money import ZERO, money_str, quantize_money, to_decimal
from .numbering import build_transaction_artifact_stem


def create_transaction_json_template(target_path: Path) -> Path:
    """Create `Scripts/Templates/Transaction.json` documenting every schema field."""
    template = {
        "schema_version": SCHEMA_VERSION,
        "transaction_id": "01",
        "account_id": "A006",
        "account_display_name": "Maybank",
        "transaction_type": "purchase",
        "flow_direction": "outgoing",
        "is_canonical": True,
        "income_cycle": "[Confirmed Income Cycle]",
        "title": "[Transaction Title]",
        "summary_description": "[Transaction Summary Description]",
        "primary_category": "Basic Needs",
        "primary_subcategory": "Groceries",
        "timestamps": {
            "local_date": "2026-12-26",
            "local_time": "16:30:00",
            "local_timezone": "Asia/Kuala_Lumpur",
            "utc_offset": "+08:00",
            "bank_timestamp": None,
            "bank_timezone": None,
        },
        "location": {
            "country": "Malaysia",
            "gps_coordinates": None,
            "location_name": None,
        },
        "merchant": None,
        "references": {
            "receipt_number": None,
            "bank_reference": None,
        },
        "currency": "MYR",
        "foreign_currency": {
            "purchase_currency": None,
            "purchase_amount": None,
            "exchange_rate": None,
        },
        "amounts": {
            "receipt_subtotal": None,
            "receipt_tax_total": None,
            "receipt_discount_total": "0.00",
            "receipt_service_charge": "0.00",
            "receipt_rounding_adjustment": "0.00",
            "verified_total": "0.00",
            "bank_deduction": "0.00",
        },
        "balances": {
            "balance_before": "0.00",
            "balance_after": "0.00",
        },
        "transfer": {
            "counterparty_account_id": None,
            "counterparty_account_display": None,
            "counterparty_currency": None,
            "counterparty_amount": None,
            "canonical_evidence_account_id": None,
        },
        "items": [
            {
                "item_id": "01.01",
                "description": "[Product Name, Brand, Size]",
                "brand": None,
                "size": None,
                "category": "Basic Needs",
                "subcategory": "Groceries",
                "pre_tax_price": "0.00",
                "tax_amount": "0.00",
                "tax_rate_percent": None,
                "tax_mode": "exclusive",
                "discount_amount": "0.00",
                "service_charge_amount": "0.00",
                "final_price": "0.00",
                "original_currency": None,
                "original_amount": None,
                "running_balance": "0.00",
                "note": None,
            }
        ],
        "related_transaction_ids": [],
        "obligations": [],
        "evidence": {
            "html_proof_relative_path": None,
            "html_proof_sha256": None,
            "files": [],
        },
        "ocr_verification": {
            "raw_ocr_engine": None,
            "advanced_ocr_engine": None,
            "verified_by_owner": False,
            "raw_ocr_outputs": [],
        },
        "owner_approval": {
            "commit_approved": False,
            "commit_approved_at": None,
            "raw_deletion_approved": False,
            "raw_deletion_approved_at": None,
            "operator_mode": "manual",
        },
    }
    target_path.parent.mkdir(parents=True, exist_ok=True)
    target_path.write_text(json.dumps(template, indent=2, ensure_ascii=False) + "\n", encoding="utf-8")
    return target_path


def serialize_transaction(tx: TransactionRecord) -> Dict[str, Any]:
    """Convert TransactionRecord into exact documented JSON schema dict."""
    return {
        "schema_version": tx.schema_version,
        "transaction_id": tx.transaction_id,
        "account_id": tx.account_id,
        "account_display_name": tx.account_display_name,
        "transaction_type": tx.transaction_type,
        "flow_direction": tx.flow_direction,
        "is_canonical": bool(tx.is_canonical),
        "income_cycle": tx.income_cycle,
        "title": tx.title,
        "summary_description": tx.summary_description,
        "primary_category": tx.primary_category,
        "primary_subcategory": tx.primary_subcategory,
        "timestamps": {
            "local_date": tx.local_date.isoformat(),
            "local_time": tx.local_time.strftime("%H:%M:%S"),
            "local_timezone": tx.local_timezone,
            "utc_offset": tx.utc_offset,
            "bank_timestamp": tx.bank_timestamp,
            "bank_timezone": tx.bank_timezone,
        },
        "location": {
            "country": tx.country,
            "gps_coordinates": tx.gps_coordinates,
            "location_name": tx.location_name,
        },
        "merchant": tx.merchant,
        "references": {
            "receipt_number": tx.receipt_number,
            "bank_reference": tx.bank_reference,
        },
        "currency": tx.currency,
        "foreign_currency": {
            "purchase_currency": tx.purchase_currency,
            "purchase_amount": money_str(tx.purchase_amount) if tx.purchase_amount is not None else None,
            "exchange_rate": str(tx.exchange_rate) if tx.exchange_rate is not None else None,
        },
        "amounts": {
            "receipt_subtotal": money_str(tx.receipt_subtotal) if tx.receipt_subtotal is not None else None,
            "receipt_tax_total": money_str(tx.receipt_tax_total) if tx.receipt_tax_total is not None else None,
            "receipt_discount_total": money_str(tx.receipt_discount_total),
            "receipt_service_charge": money_str(tx.receipt_service_charge),
            "receipt_rounding_adjustment": money_str(tx.receipt_rounding_adjustment),
            "verified_total": money_str(tx.verified_total),
            "bank_deduction": money_str(tx.bank_deduction) if tx.bank_deduction is not None else None,
        },
        "balances": {
            "balance_before": money_str(tx.balance_before),
            "balance_after": money_str(tx.balance_after),
        },
        "transfer": {
            "counterparty_account_id": tx.counterparty_account_id,
            "counterparty_account_display": tx.counterparty_account_display,
            "counterparty_currency": tx.counterparty_currency,
            "counterparty_amount": (
                money_str(tx.counterparty_amount) if tx.counterparty_amount is not None else None
            ),
            "canonical_evidence_account_id": tx.canonical_evidence_account_id,
        },
        "items": [item.to_dict() for item in tx.items],
        "related_transaction_ids": list(tx.related_transaction_ids),
        "obligations": [ob.to_dict() for ob in tx.obligations],
        "evidence": {
            "html_proof_relative_path": tx.html_proof_relative_path,
            "html_proof_sha256": tx.html_proof_sha256,
            "files": [ev.to_dict() for ev in tx.evidence],
        },
        "ocr_verification": dict(tx.ocr_verification),
        "owner_approval": dict(tx.owner_approval),
    }


def deserialize_transaction(data: Dict[str, Any]) -> TransactionRecord:
    """Reconstruct a TransactionRecord from its JSON dict."""
    ts = data.get("timestamps") or {}
    loc = data.get("location") or {}
    refs = data.get("references") or {}
    fx = data.get("foreign_currency") or {}
    amts = data.get("amounts") or {}
    bals = data.get("balances") or {}
    trf = data.get("transfer") or {}
    ev_block = data.get("evidence") or {}

    local_dt = date.fromisoformat(ts["local_date"])
    t_str = ts.get("local_time") or "00:00:00"
    local_tm = time.fromisoformat(t_str)

    items = [TransactionItem.from_dict(i) for i in (data.get("items") or [])]
    obligations = [ObligationRecord.from_dict(o) for o in (data.get("obligations") or [])]
    evidence_list: List[EvidenceItem] = []
    for ef in ev_block.get("files") or []:
        evidence_list.append(
            EvidenceItem(
                evidence_type=str(ef["evidence_type"]),
                display_label=str(ef["display_label"]),
                original_filename=str(ef["original_filename"]),
                standardized_filename=str(ef["standardized_filename"]),
                mime_type=str(ef.get("mime_type") or "application/octet-stream"),
                sha256=str(ef.get("sha256") or ""),
                size_bytes=int(ef.get("size_bytes") or 0),
                sequence=int(ef.get("sequence") or 1),
                ocr_engine=ef.get("ocr_engine"),
                raw_ocr_text=ef.get("raw_ocr_text"),
            )
        )

    return TransactionRecord(
        transaction_id=str(data["transaction_id"]),
        account_id=str(data["account_id"]),
        account_display_name=str(data["account_display_name"]),
        currency=str(data["currency"]),
        transaction_type=str(data["transaction_type"]),
        title=str(data["title"]),
        summary_description=str(data["summary_description"]),
        primary_category=str(data["primary_category"]),
        primary_subcategory=str(data["primary_subcategory"]),
        local_date=local_dt,
        local_time=local_tm,
        country=str(loc.get("country") or ""),
        income_cycle=str(data.get("income_cycle") or ""),
        items=items,
        verified_total=quantize_money(amts["verified_total"]),
        balance_before=quantize_money(bals["balance_before"]),
        balance_after=quantize_money(bals["balance_after"]),
        local_timezone=ts.get("local_timezone"),
        utc_offset=ts.get("utc_offset"),
        bank_timestamp=ts.get("bank_timestamp"),
        bank_timezone=ts.get("bank_timezone"),
        gps_coordinates=loc.get("gps_coordinates"),
        location_name=loc.get("location_name"),
        merchant=data.get("merchant"),
        receipt_number=refs.get("receipt_number"),
        bank_reference=refs.get("bank_reference"),
        receipt_subtotal=(
            quantize_money(amts["receipt_subtotal"])
            if amts.get("receipt_subtotal") is not None
            else None
        ),
        receipt_tax_total=(
            quantize_money(amts["receipt_tax_total"])
            if amts.get("receipt_tax_total") is not None
            else None
        ),
        receipt_discount_total=quantize_money(amts.get("receipt_discount_total") or ZERO),
        receipt_service_charge=quantize_money(amts.get("receipt_service_charge") or ZERO),
        receipt_rounding_adjustment=quantize_money(amts.get("receipt_rounding_adjustment") or ZERO),
        bank_deduction=(
            quantize_money(amts["bank_deduction"])
            if amts.get("bank_deduction") is not None
            else None
        ),
        purchase_currency=fx.get("purchase_currency"),
        purchase_amount=(
            quantize_money(fx["purchase_amount"])
            if fx.get("purchase_amount") is not None
            else None
        ),
        exchange_rate=(
            to_decimal(fx["exchange_rate"]) if fx.get("exchange_rate") is not None else None
        ),
        flow_direction=str(data.get("flow_direction") or ""),
        counterparty_account_id=trf.get("counterparty_account_id"),
        counterparty_account_display=trf.get("counterparty_account_display"),
        counterparty_currency=trf.get("counterparty_currency"),
        counterparty_amount=(
            quantize_money(trf["counterparty_amount"])
            if trf.get("counterparty_amount") is not None
            else None
        ),
        related_transaction_ids=list(data.get("related_transaction_ids") or []),
        obligations=obligations,
        evidence=evidence_list,
        html_proof_relative_path=ev_block.get("html_proof_relative_path"),
        html_proof_sha256=ev_block.get("html_proof_sha256"),
        canonical_evidence_account_id=trf.get("canonical_evidence_account_id"),
        ocr_verification=dict(data.get("ocr_verification") or {}),
        owner_approval=dict(data.get("owner_approval") or {}),
        is_canonical=data.get("is_canonical"),
        schema_version=str(data.get("schema_version") or SCHEMA_VERSION),
    )


def transaction_json_path(evidence_dir: Path, tx: TransactionRecord) -> Path:
    stem = build_transaction_artifact_stem(tx.transaction_id, tx.local_date, tx.local_time)
    return evidence_dir / f"{stem}.json"


def write_transaction_json(evidence_dir: Path, tx: TransactionRecord) -> Path:
    """Write or update transaction JSON sidecar beside its HTML proof."""
    evidence_dir.mkdir(parents=True, exist_ok=True)
    target = transaction_json_path(evidence_dir, tx)
    payload = serialize_transaction(tx)
    target.write_text(json.dumps(payload, indent=2, ensure_ascii=False) + "\n", encoding="utf-8")
    return target


def read_transaction_json(json_path: Path) -> TransactionRecord:
    data = json.loads(json_path.read_text(encoding="utf-8"))
    return deserialize_transaction(data)


def list_account_transaction_jsons(evidence_dir: Path) -> List[Path]:
    if not evidence_dir.exists():
        return []
    return sorted(
        p for p in evidence_dir.glob("*.json") if not p.name.startswith(".")
    )
