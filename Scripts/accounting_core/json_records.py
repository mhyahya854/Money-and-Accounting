"""Structured JSON transaction sidecar manager (`json_records.py`).

Audit Round 1 updates (Section 2 & 8):
- Excel is canonical; JSON sidecars are synchronized FROM canonical Excel.
- `reconcile_json_with_canonical_excel()` detects discrepancies between Excel and JSON,
  regenerates missing or corrupted JSON sidecars cleanly from canonical Excel, preserves
  non-financial JSON-only metadata (raw OCR outputs, original filenames, evidence hashes,
  owner approval records) when available, and explicitly marks missing JSON-only metadata
  as unavailable rather than fabricating it.
- Atomic file writes (`os.replace`) so JSON sidecars survive mid-write interruptions.
"""

from __future__ import annotations

import json
import os
import tempfile
from datetime import date, datetime, time
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple

from .constants import SCHEMA_VERSION
from .html_proof import extract_embedded_files, sha256_file
from .models import (
    EvidenceItem,
    ObligationRecord,
    TransactionItem,
    TransactionRecord,
)
from .money import ZERO, money_str, quantize_money, to_decimal
from .numbering import build_transaction_artifact_stem
from .paths import ProjectPaths


def atomic_write_text(target_path: Path, content: str) -> None:
    target_path.parent.mkdir(parents=True, exist_ok=True)
    fd, tmp_name = tempfile.mkstemp(
        prefix=f".{target_path.name}.", suffix=".tmp", dir=str(target_path.parent)
    )
    try:
        with os.fdopen(fd, "w", encoding="utf-8") as f:
            f.write(content)
            f.flush()
            os.fsync(f.fileno())
        os.replace(tmp_name, str(target_path))
    except Exception:
        try:
            os.unlink(tmp_name)
        except OSError:
            pass
        raise


def create_transaction_json_template(target_path: Path) -> Path:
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
            "local_timezone": None,
            "utc_offset": None,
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
            "receipt_final_total": None,
            "receipt_discount_total": "0.00",
            "receipt_service_charge": "0.00",
            "receipt_rounding_adjustment": "0.00",
            "verified_total": "0.00",
            "bank_deduction": None,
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
                "tax_amount": None,
                "tax_rate_percent": None,
                "tax_mode": "unknown",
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
            "commit_approval_id": None,
            "raw_deletion_approved": False,
            "raw_deletion_approved_at": None,
            "raw_deletion_approval_id": None,
            "operator_mode": "manual",
        },
        "metadata_provenance": {
            "source": "canonical_excel",
            "evidence_metadata_available": False,
            "ocr_metadata_available": False,
        },
    }
    atomic_write_text(target_path, json.dumps(template, indent=2, ensure_ascii=False) + "\n")
    return target_path


def serialize_transaction(tx: TransactionRecord) -> Dict[str, Any]:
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
            "receipt_final_total": money_str(tx.receipt_final_total) if tx.receipt_final_total is not None else None,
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
        "metadata_provenance": dict(tx.metadata_provenance),
    }


def deserialize_transaction(data: Dict[str, Any]) -> TransactionRecord:
    ts = data.get("timestamps") or {}
    loc = data.get("location") or {}
    refs = data.get("references") or {}
    fx = data.get("foreign_currency") or {}
    amts = data.get("amounts") or {}
    bals = data.get("balances") or {}
    trf = data.get("transfer") or {}
    ev_block = data.get("evidence") or {}

    local_dt = date.fromisoformat(ts["local_date"])
    t_str = ts.get("local_time")
    if not t_str:
        raise ValueError("JSON transaction missing timestamps.local_time")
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
        receipt_final_total=(
            quantize_money(amts["receipt_final_total"])
            if amts.get("receipt_final_total") is not None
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
        metadata_provenance=dict(data.get("metadata_provenance") or {}),
        is_canonical=data.get("is_canonical"),
        schema_version=str(data.get("schema_version") or SCHEMA_VERSION),
    )


def transaction_json_path(evidence_dir: Path, tx: TransactionRecord) -> Path:
    stem = build_transaction_artifact_stem(tx.transaction_id, tx.local_date, tx.local_time)
    return evidence_dir / f"{stem}.json"


def write_transaction_json(evidence_dir: Path, tx: TransactionRecord) -> Path:
    evidence_dir.mkdir(parents=True, exist_ok=True)
    target = transaction_json_path(evidence_dir, tx)
    payload = serialize_transaction(tx)
    atomic_write_text(target, json.dumps(payload, indent=2, ensure_ascii=False) + "\n")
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


def find_json_for_tx_id(evidence_dir: Path, tx_id: str) -> Optional[Path]:
    if not evidence_dir.exists():
        return None
    prefix = f"{tx_id}_"
    for jp in sorted(evidence_dir.glob("*.json")):
        if jp.name.startswith("."):
            continue
        if jp.name.startswith(prefix) and f"_Transaction{tx_id}.json" in jp.name:
            return jp
    return None


def _compare_excel_vs_json_financials(
    excel_tx: TransactionRecord, json_tx: TransactionRecord
) -> List[str]:
    """Compare every financial field between canonical Excel and JSON sidecar."""
    diffs: List[str] = []
    if quantize_money(excel_tx.verified_total) != quantize_money(json_tx.verified_total):
        diffs.append(
            f"verified_total: Excel={quantize_money(excel_tx.verified_total):.2f} vs JSON={quantize_money(json_tx.verified_total):.2f}"
        )
    if quantize_money(excel_tx.balance_before) != quantize_money(json_tx.balance_before):
        diffs.append(
            f"balance_before: Excel={quantize_money(excel_tx.balance_before):.2f} vs JSON={quantize_money(json_tx.balance_before):.2f}"
        )
    if quantize_money(excel_tx.balance_after) != quantize_money(json_tx.balance_after):
        diffs.append(
            f"balance_after: Excel={quantize_money(excel_tx.balance_after):.2f} vs JSON={quantize_money(json_tx.balance_after):.2f}"
        )
    if excel_tx.local_date != json_tx.local_date:
        diffs.append(f"local_date: Excel={excel_tx.local_date} vs JSON={json_tx.local_date}")
    if excel_tx.country != json_tx.country:
        diffs.append(f"country: Excel={excel_tx.country!r} vs JSON={json_tx.country!r}")
    if excel_tx.flow_direction != json_tx.flow_direction:
        diffs.append(f"flow_direction: Excel={excel_tx.flow_direction!r} vs JSON={json_tx.flow_direction!r}")
    if sorted(set(excel_tx.related_transaction_ids)) != sorted(set(json_tx.related_transaction_ids)):
        diffs.append(
            f"related_transaction_ids: Excel={excel_tx.related_transaction_ids} vs JSON={json_tx.related_transaction_ids}"
        )
    if len(excel_tx.obligations) != len(json_tx.obligations):
        diffs.append(f"obligations_count: Excel={len(excel_tx.obligations)} vs JSON={len(json_tx.obligations)}")
    else:
        for eo, jo in zip(excel_tx.obligations, json_tx.obligations):
            eo.refresh_status()
            jo.refresh_status()
            if (
                eo.obligation_id != jo.obligation_id
                or eo.status != jo.status
                or quantize_money(eo.original_amount) != quantize_money(jo.original_amount)
                or quantize_money(eo.settled_amount) != quantize_money(jo.settled_amount)
                or quantize_money(eo.remaining_amount) != quantize_money(jo.remaining_amount)
            ):
                diffs.append(
                    f"obligation {eo.obligation_id}: Excel=({eo.status}, rem={eo.remaining_amount}) "
                    f"vs JSON=({jo.status}, rem={jo.remaining_amount})"
                )
    if excel_tx.primary_category != json_tx.primary_category or excel_tx.primary_subcategory != json_tx.primary_subcategory:
        diffs.append(
            f"primary_classification: Excel=({excel_tx.primary_category}/{excel_tx.primary_subcategory}) "
            f"vs JSON=({json_tx.primary_category}/{json_tx.primary_subcategory})"
        )
    if len(excel_tx.items) != len(json_tx.items):
        diffs.append(f"item_count: Excel={len(excel_tx.items)} vs JSON={len(json_tx.items)}")
    else:
        for ei, ji in zip(excel_tx.items, json_tx.items):
            if ei.description != ji.description:
                diffs.append(f"item {ei.item_id} description: Excel={ei.description!r} vs JSON={ji.description!r}")
            if ei.category != ji.category or ei.subcategory != ji.subcategory:
                diffs.append(
                    f"item {ei.item_id} category: Excel=({ei.category}/{ei.subcategory}) vs JSON=({ji.category}/{ji.subcategory})"
                )
            if quantize_money(ei.final_price) != quantize_money(ji.final_price):
                diffs.append(
                    f"item {ei.item_id} final_price: Excel={quantize_money(ei.final_price):.2f} vs JSON={quantize_money(ji.final_price):.2f}"
                )
            if (ei.pre_tax_price is not None) != (ji.pre_tax_price is not None) or (
                ei.pre_tax_price is not None and quantize_money(ei.pre_tax_price) != quantize_money(ji.pre_tax_price)
            ):
                diffs.append(
                    f"item {ei.item_id} pre_tax_price: Excel={ei.pre_tax_price} vs JSON={ji.pre_tax_price}"
                )
            if (ei.tax_amount is not None) != (ji.tax_amount is not None) or (
                ei.tax_amount is not None and quantize_money(ei.tax_amount) != quantize_money(ji.tax_amount)
            ):
                diffs.append(
                    f"item {ei.item_id} tax_amount: Excel={ei.tax_amount} vs JSON={ji.tax_amount}"
                )
    return diffs


def merge_and_sync_json_from_excel(
    paths: ProjectPaths,
    evidence_dir: Path,
    excel_tx: TransactionRecord,
    write_updated_json: bool = True,
) -> Tuple[TransactionRecord, Dict[str, Any]]:
    """Enforce Excel as canonical authority while preserving JSON-only metadata when intact.

    - If JSON is missing: reconstructs financial JSON from Excel, recovers evidence hashes from
      linked HTML proof if present, and explicitly marks OCR/original metadata unavailable.
    - If JSON is corrupted: flags corruption, keeps Excel canonical, regenerates clean JSON.
    - If JSON contradicts Excel financials: flags every discrepancy, updates JSON financials
      from canonical Excel, preserves non-financial OCR/evidence/approval metadata!
    """
    existing_json_path = find_json_for_tx_id(evidence_dir, excel_tx.transaction_id)
    report: Dict[str, Any] = {
        "tx_id": excel_tx.transaction_id,
        "json_status": "missing",
        "discrepancies": [],
        "json_updated": False,
        "json_path": None,
    }

    existing_json_tx: Optional[TransactionRecord] = None
    if existing_json_path is not None and existing_json_path.exists():
        try:
            existing_json_tx = read_transaction_json(existing_json_path)
            report["json_status"] = "present"
        except Exception as exc:
            report["json_status"] = "corrupted"
            report["discrepancies"].append(
                f"Corrupted JSON sidecar '{existing_json_path.name}': {exc}. "
                "Canonical Excel record retained as authoritative."
            )

    if existing_json_tx is not None:
        diffs = _compare_excel_vs_json_financials(excel_tx, existing_json_tx)
        if diffs:
            report["json_status"] = "reconciled_from_excel"
            report["discrepancies"].extend(diffs)

        # Preserve strictly NON-FINANCIAL metadata from intact JSON sidecar
        excel_tx.bank_timestamp = excel_tx.bank_timestamp or existing_json_tx.bank_timestamp
        excel_tx.bank_timezone = excel_tx.bank_timezone or existing_json_tx.bank_timezone
        excel_tx.local_timezone = excel_tx.local_timezone or existing_json_tx.local_timezone
        excel_tx.utc_offset = excel_tx.utc_offset or existing_json_tx.utc_offset
        excel_tx.html_proof_sha256 = excel_tx.html_proof_sha256 or existing_json_tx.html_proof_sha256
        excel_tx.canonical_evidence_account_id = (
            excel_tx.canonical_evidence_account_id or existing_json_tx.canonical_evidence_account_id
        )
        if existing_json_tx.evidence:
            excel_tx.evidence = existing_json_tx.evidence
        if existing_json_tx.ocr_verification:
            excel_tx.ocr_verification = existing_json_tx.ocr_verification
        if existing_json_tx.owner_approval:
            # Merge while preserving any commit_approval_id read from canonical Excel META
            merged_appr = dict(existing_json_tx.owner_approval)
            if excel_tx.owner_approval.get("commit_approval_id") and not merged_appr.get("commit_approval_id"):
                merged_appr["commit_approval_id"] = excel_tx.owner_approval["commit_approval_id"]
            excel_tx.owner_approval = merged_appr
        excel_tx.metadata_provenance = {
            "source": "canonical_excel_with_json_sidecar",
            "reconciled_at": datetime.now().isoformat(timespec="seconds"),
            "evidence_metadata_available": bool(excel_tx.evidence),
            "ocr_metadata_available": bool(excel_tx.ocr_verification.get("raw_ocr_outputs")),
            "discrepancies_reconciled_from_excel": diffs,
        }
        if diffs and write_updated_json:
            saved = write_transaction_json(evidence_dir, excel_tx)
            report["json_updated"] = True
            report["json_path"] = str(saved)
        else:
            report["json_path"] = str(existing_json_path)
    else:
        # JSON missing or corrupted: try recovering evidence hashes from linked HTML proof if one exists
        recovered_from_html = False
        html_proof_error: Optional[str] = None
        if excel_tx.html_proof_relative_path:
            hp = paths.resolve_relative(excel_tx.html_proof_relative_path)
            if not hp.exists():
                html_proof_error = (
                    f"Linked finalized HTML proof is missing: '{excel_tx.html_proof_relative_path}'."
                )
                report["discrepancies"].append(html_proof_error)
            else:
                try:
                    excel_tx.html_proof_sha256 = sha256_file(hp)
                    extracted = extract_embedded_files(hp)
                    excel_tx.evidence = [
                        EvidenceItem(
                            evidence_type=e["evidence_type"],
                            display_label=e["display_label"],
                            original_filename=e["original_filename"],
                            standardized_filename=e["standardized_filename"],
                            mime_type=e["mime_type"],
                            sha256=e["actual_sha256"],
                            size_bytes=len(e["bytes"]),
                            sequence=e["sequence"],
                        )
                        for e in extracted
                    ]
                    recovered_from_html = True
                except Exception as exc:
                    html_proof_error = (
                        f"Linked finalized HTML proof '{excel_tx.html_proof_relative_path}' is "
                        f"corrupted/unreadable: {type(exc).__name__}: {exc}"
                    )
                    report["discrepancies"].append(html_proof_error)
        if html_proof_error:
            report["html_proof_error"] = html_proof_error

        excel_tx.ocr_verification = {
            "status": "unavailable — JSON sidecar reconstructed from canonical Excel",
            "raw_ocr_outputs": [],
        }
        excel_tx.metadata_provenance = {
            "source": "reconstructed_from_canonical_excel",
            "reconstructed_at": datetime.now().isoformat(timespec="seconds"),
            "previous_json_status": report["json_status"],
            "evidence_metadata_available": recovered_from_html,
            "evidence_metadata_note": (
                "Recovered from linked immutable HTML proof manifest"
                if recovered_from_html
                else "Unavailable — cannot reconstruct evidence hashes or original OCR transcripts from Excel alone"
            ),
            "ocr_metadata_available": False,
        }
        if write_updated_json:
            saved = write_transaction_json(evidence_dir, excel_tx)
            report["json_updated"] = True
            report["json_path"] = str(saved)

    return excel_tx, report
