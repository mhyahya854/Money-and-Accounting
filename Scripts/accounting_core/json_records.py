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
from datetime import date, datetime, time
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple

from .constants import validate_supported_schema_version
from .html_proof import extract_embedded_files, sha256_file
from .models import (
    EvidenceItem,
    ObligationRecord,
    TransactionItem,
    TransactionRecord,
    strip_inflight_obligation_events,
)
from .money import ZERO, money_str, quantize_money, to_decimal
from .numbering import build_transaction_artifact_stem, normalize_tx_id, tx_ids_equivalent
from .paths import ProjectPaths, atomic_write_json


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
            "local_time": tx.observed_time_iso(),
            "time_precision": tx.time_precision,
            **(
                {
                    "local_time_range_start": tx.local_time_range_start.strftime("%H:%M:%S"),
                    "local_time_range_end": tx.local_time_range_end.strftime("%H:%M:%S"),
                }
                if (
                    tx.time_precision == "time_range"
                    and tx.local_time_range_start is not None
                    and tx.local_time_range_end is not None
                )
                else {}
            ),
            "local_timezone": tx.local_timezone,
            "utc_offset": tx.utc_offset,
            "bank_timestamp": tx.bank_timestamp,
            "bank_timezone": tx.bank_timezone,
            **({"posting_date": tx.posting_date.isoformat()} if tx.posting_date is not None else {}),
            **({"dst_ambiguity_status": tx.dst_ambiguity_status} if tx.dst_ambiguity_status else {}),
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
            **(
                {"bank_recipient_name": tx.bank_recipient_name}
                if tx.bank_recipient_name
                else {}
            ),
            **(
                {"attribution_confirmed": True}
                if tx.attribution_confirmed
                else {}
            ),
            **({"pending_hold_id": tx.pending_hold_id} if tx.pending_hold_id else {}),
            **(
                {"pending_hold_final_capture": bool(tx.pending_hold_final_capture)}
                if tx.pending_hold_id or any("hold_id=" in str(item.note or "") for item in tx.items)
                else {}
            ),
            **({"late_capture_flag": True} if tx.late_capture_flag else {}),
            **({"instruction_reference": tx.instruction_reference} if tx.instruction_reference else {}),
        },
        "currency": tx.currency,
        "foreign_currency": {
            "purchase_currency": tx.purchase_currency,
            "purchase_amount": (
                money_str(tx.purchase_amount, currency=tx.purchase_currency or tx.currency)
                if tx.purchase_amount is not None
                else None
            ),
            "exchange_rate": str(tx.exchange_rate) if tx.exchange_rate is not None else None,
            **({"quoted_exchange_rate": str(tx.quoted_exchange_rate)} if tx.quoted_exchange_rate is not None else {}),
            **({"fee_breakdown_status": tx.fee_breakdown_status} if tx.fee_breakdown_status else {}),
            **(
                {
                    "fx_difference_amount": money_str(
                        tx.fx_difference_amount, currency=tx.fx_difference_currency or tx.currency
                    ),
                    "fx_difference_currency": tx.fx_difference_currency or tx.currency,
                }
                if tx.fx_difference_amount is not None
                else {}
            ),
        },
        "amounts": {
            "receipt_subtotal": (
                money_str(tx.receipt_subtotal, currency=tx.purchase_currency or tx.currency)
                if tx.receipt_subtotal is not None
                else None
            ),
            "receipt_tax_total": (
                money_str(tx.receipt_tax_total, currency=tx.purchase_currency or tx.currency)
                if tx.receipt_tax_total is not None
                else None
            ),
            "receipt_final_total": (
                money_str(tx.receipt_final_total, currency=tx.purchase_currency or tx.currency)
                if tx.receipt_final_total is not None
                else None
            ),
            "receipt_discount_total": money_str(tx.receipt_discount_total, currency=tx.currency),
            "receipt_service_charge": money_str(tx.receipt_service_charge, currency=tx.currency),
            "receipt_rounding_adjustment": money_str(tx.receipt_rounding_adjustment, currency=tx.currency),
            "verified_total": money_str(tx.verified_total, currency=tx.currency),
            "bank_deduction": (
                money_str(tx.bank_deduction, currency=tx.currency)
                if tx.bank_deduction is not None
                else None
            ),
            **(
                {"tip_amount": money_str(tx.tip_amount, currency=tx.currency)}
                if tx.tip_amount is not None
                else {}
            ),
            **({"excess_refund_reason": tx.excess_refund_reason} if tx.excess_refund_reason else {}),
            **({"excess_refund_classification": tx.excess_refund_classification} if tx.excess_refund_classification else {}),
            **({"refund_allocations": list(tx.refund_allocations)} if tx.refund_allocations else {}),
            **(
                {"gift_card_cost_basis": money_str(tx.gift_card_cost_basis, currency=tx.currency)}
                if tx.gift_card_cost_basis is not None
                else {}
            ),
            **(
                {"gift_card_face_value": money_str(tx.gift_card_face_value, currency=tx.currency)}
                if tx.gift_card_face_value is not None
                else {}
            ),
        },
        "balances": {
            "balance_before": money_str(tx.balance_before, currency=tx.currency),
            "balance_after": money_str(tx.balance_after, currency=tx.currency),
        },
        "transfer": {
            "counterparty_account_id": tx.counterparty_account_id,
            "counterparty_account_display": tx.counterparty_account_display,
            "counterparty_currency": tx.counterparty_currency,
            "counterparty_amount": (
                money_str(tx.counterparty_amount, currency=tx.counterparty_currency or tx.currency)
                if tx.counterparty_amount is not None
                else None
            ),
            "canonical_evidence_account_id": tx.canonical_evidence_account_id,
            **(
                {
                    "event_leg_count": tx.event_leg_count,
                    "event_leg_role": tx.event_leg_role,
                    "event_account_ids": list(tx.event_account_ids),
                }
                if tx.event_leg_count is not None
                else {}
            ),
            **({"cross_date_sweep": True} if tx.cross_date_sweep else {}),
        },
        "items": [item.to_dict(currency=tx.currency) for item in tx.items],
        "related_transaction_ids": list(tx.related_transaction_ids),
        "obligations": [ob.to_dict() for ob in tx.obligations],
        "evidence": {
            "html_proof_relative_path": tx.html_proof_relative_path,
            "html_proof_sha256": tx.html_proof_sha256,
            "files": [ev.to_dict() for ev in tx.evidence],
            **({"revisions": list(tx.evidence_revisions)} if tx.evidence_revisions else {}),
        },
        "ocr_verification": dict(tx.ocr_verification),
        "owner_approval": dict(tx.owner_approval),
        "metadata_provenance": dict(tx.metadata_provenance),
        **({"correction_history": list(tx.correction_history)} if tx.correction_history else {}),
        **({"cancellation_policy": tx.cancellation_policy} if tx.cancellation_policy else {}),
        **({"shared_split_details": dict(tx.shared_split_details)} if tx.shared_split_details else {}),
    }


def deserialize_transaction(data: Dict[str, Any]) -> TransactionRecord:
    if not isinstance(data, dict):
        raise ValueError("Transaction JSON payload must be a JSON object.")
    schema_ver = validate_supported_schema_version(
        data.get("schema_version"), context=f"transaction JSON '{data.get('transaction_id', '?')}'"
    )
    ts = data.get("timestamps") or {}
    loc = data.get("location") or {}
    refs = data.get("references") or {}
    fx = data.get("foreign_currency") or {}
    amts = data.get("amounts") or {}
    bals = data.get("balances") or {}
    trf = data.get("transfer") or {}
    ev_block = data.get("evidence") or {}

    local_dt = date.fromisoformat(ts["local_date"])
    time_precision = str(ts.get("time_precision") or "exact").strip().lower()
    t_str = ts.get("local_time")
    tr_start_s = ts.get("local_time_range_start")
    tr_end_s = ts.get("local_time_range_end")
    local_tm: Optional[time] = None
    tr_start: Optional[time] = time.fromisoformat(str(tr_start_s)) if tr_start_s else None
    tr_end: Optional[time] = time.fromisoformat(str(tr_end_s)) if tr_end_s else None
    if time_precision == "exact":
        if not t_str:
            raise ValueError("JSON transaction missing timestamps.local_time")
        local_tm = time.fromisoformat(str(t_str))
    elif time_precision == "time_range":
        if tr_start is None or tr_end is None:
            raise ValueError(
                "JSON transaction with time_precision='time_range' requires "
                "timestamps.local_time_range_start and timestamps.local_time_range_end."
            )
    elif time_precision == "date_only":
        local_tm = None
    else:
        raise ValueError(f"Unsupported timestamps.time_precision: {time_precision!r}")

    tx_ccy = str(data["currency"])
    p_ccy = fx.get("purchase_currency") or tx_ccy
    cp_ccy = trf.get("counterparty_currency") or tx_ccy
    fxd_ccy = fx.get("fx_difference_currency") or tx_ccy
    items = [TransactionItem.from_dict(i, currency=tx_ccy) for i in (data.get("items") or [])]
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
        posting_date=date.fromisoformat(str(ts["posting_date"])) if ts.get("posting_date") else None,
        time_precision=time_precision,
        local_time_range_start=tr_start,
        local_time_range_end=tr_end,
        country=str(loc.get("country") or ""),
        income_cycle=str(data.get("income_cycle") or ""),
        items=items,
        verified_total=quantize_money(amts["verified_total"], currency=tx_ccy),
        balance_before=quantize_money(bals["balance_before"], currency=tx_ccy),
        balance_after=quantize_money(bals["balance_after"], currency=tx_ccy),
        local_timezone=ts.get("local_timezone"),
        utc_offset=ts.get("utc_offset"),
        bank_timestamp=ts.get("bank_timestamp"),
        bank_timezone=ts.get("bank_timezone"),
        gps_coordinates=loc.get("gps_coordinates"),
        location_name=loc.get("location_name"),
        merchant=data.get("merchant"),
        receipt_number=refs.get("receipt_number"),
        bank_reference=refs.get("bank_reference"),
        bank_recipient_name=refs.get("bank_recipient_name") or None,
        attribution_confirmed=bool(refs.get("attribution_confirmed", False)),
        receipt_subtotal=(
            quantize_money(amts["receipt_subtotal"], currency=p_ccy)
            if amts.get("receipt_subtotal") is not None
            else None
        ),
        receipt_tax_total=(
            quantize_money(amts["receipt_tax_total"], currency=p_ccy)
            if amts.get("receipt_tax_total") is not None
            else None
        ),
        receipt_final_total=(
            quantize_money(amts["receipt_final_total"], currency=p_ccy)
            if amts.get("receipt_final_total") is not None
            else None
        ),
        receipt_discount_total=quantize_money(amts.get("receipt_discount_total") or ZERO, currency=tx_ccy),
        receipt_service_charge=quantize_money(amts.get("receipt_service_charge") or ZERO, currency=tx_ccy),
        receipt_rounding_adjustment=quantize_money(amts.get("receipt_rounding_adjustment") or ZERO, currency=tx_ccy),
        bank_deduction=(
            quantize_money(amts["bank_deduction"], currency=tx_ccy)
            if amts.get("bank_deduction") is not None
            else None
        ),
        tip_amount=(
            quantize_money(amts["tip_amount"], currency=tx_ccy)
            if amts.get("tip_amount") is not None
            else None
        ),
        pending_hold_id=refs.get("pending_hold_id") or None,
        pending_hold_final_capture=bool(refs.get("pending_hold_final_capture", True)),
        late_capture_flag=bool(refs.get("late_capture_flag", False)),
        purchase_currency=fx.get("purchase_currency"),
        purchase_amount=(
            quantize_money(fx["purchase_amount"], currency=p_ccy)
            if fx.get("purchase_amount") is not None
            else None
        ),
        exchange_rate=(
            to_decimal(fx["exchange_rate"]) if fx.get("exchange_rate") is not None else None
        ),
        quoted_exchange_rate=(
            to_decimal(fx["quoted_exchange_rate"])
            if fx.get("quoted_exchange_rate") is not None
            else None
        ),
        fee_breakdown_status=fx.get("fee_breakdown_status") or None,
        fx_difference_amount=(
            quantize_money(fx["fx_difference_amount"], currency=fxd_ccy)
            if fx.get("fx_difference_amount") is not None
            else None
        ),
        fx_difference_currency=fx.get("fx_difference_currency") or None,
        excess_refund_reason=amts.get("excess_refund_reason") or None,
        excess_refund_classification=amts.get("excess_refund_classification") or None,
        refund_allocations=list(amts.get("refund_allocations") or []),
        instruction_reference=refs.get("instruction_reference") or None,
        cross_date_sweep=bool(trf.get("cross_date_sweep", False)),
        dst_ambiguity_status=ts.get("dst_ambiguity_status") or None,
        correction_history=list(data.get("correction_history") or []),
        cancellation_policy=data.get("cancellation_policy") or None,
        gift_card_cost_basis=(
            quantize_money(amts["gift_card_cost_basis"], currency=tx_ccy)
            if amts.get("gift_card_cost_basis") is not None
            else None
        ),
        gift_card_face_value=(
            quantize_money(amts["gift_card_face_value"], currency=tx_ccy)
            if amts.get("gift_card_face_value") is not None
            else None
        ),
        shared_split_details=dict(data["shared_split_details"]) if data.get("shared_split_details") else None,
        flow_direction=str(data.get("flow_direction") or ""),
        counterparty_account_id=trf.get("counterparty_account_id"),
        counterparty_account_display=trf.get("counterparty_account_display"),
        counterparty_currency=trf.get("counterparty_currency"),
        counterparty_amount=(
            quantize_money(trf["counterparty_amount"], currency=cp_ccy)
            if trf.get("counterparty_amount") is not None
            else None
        ),
        event_leg_count=(
            int(trf["event_leg_count"]) if trf.get("event_leg_count") is not None else None
        ),
        event_leg_role=trf.get("event_leg_role") or None,
        event_account_ids=list(trf.get("event_account_ids") or []),
        related_transaction_ids=list(data.get("related_transaction_ids") or []),
        obligations=obligations,
        evidence=evidence_list,
        evidence_revisions=list(ev_block.get("revisions") or []),
        html_proof_relative_path=ev_block.get("html_proof_relative_path"),
        html_proof_sha256=ev_block.get("html_proof_sha256"),
        canonical_evidence_account_id=trf.get("canonical_evidence_account_id"),
        ocr_verification=dict(data.get("ocr_verification") or {}),
        owner_approval=dict(data.get("owner_approval") or {}),
        metadata_provenance=dict(data.get("metadata_provenance") or {}),
        is_canonical=data.get("is_canonical"),
        schema_version=schema_ver,
    )


def transaction_json_path(evidence_dir: Path, tx: TransactionRecord) -> Path:
    stem = build_transaction_artifact_stem(
        tx.transaction_id,
        tx.local_date,
        tx.local_time,
        time_precision=tx.time_precision,
        local_time_range_start=tx.local_time_range_start,
        local_time_range_end=tx.local_time_range_end,
    )
    return evidence_dir / f"{stem}.json"


def write_transaction_json(evidence_dir: Path, tx: TransactionRecord) -> Path:
    evidence_dir.mkdir(parents=True, exist_ok=True)
    target = transaction_json_path(evidence_dir, tx)
    atomic_write_json(target, serialize_transaction(tx))
    return target


def read_transaction_json(json_path: Path) -> TransactionRecord:
    data = json.loads(json_path.read_text(encoding="utf-8"))
    return deserialize_transaction(data)


def index_transaction_jsons_in_dir(evidence_dir: Path) -> Dict[str, Path]:
    """Scan `evidence_dir` once and return `{tx_id: json_path}` matching `find_json_for_tx_id`."""
    out: Dict[str, Path] = {}
    if not evidence_dir.exists():
        return out
    for jp in sorted(evidence_dir.glob("*.json")):
        name = jp.name
        if name.startswith(".") or "_Transaction" not in name or not name.endswith(".json"):
            continue
        tid = name.split("_Transaction", 1)[1][:-5]
        if tid and name.startswith(f"{tid}_"):
            out.setdefault(tid, jp)
    return out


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


def _diff_single_obligation_vs_json(eo: ObligationRecord, jo: ObligationRecord, *, full: bool) -> List[str]:
    out: List[str] = []
    ccy = eo.currency
    e_set = [(s.settlement_tx_id, s.local_date, str(quantize_money(s.amount, currency=ccy))) for s in eo.settlements]
    j_set = [(s.settlement_tx_id, s.local_date, str(quantize_money(s.amount, currency=ccy))) for s in jo.settlements]
    e_adj = [(a.settlement_tx_id, a.event_type, a.local_date, str(quantize_money(a.amount, currency=ccy))) for a in eo.adjustments]
    j_adj = [(a.settlement_tx_id, a.event_type, a.local_date, str(quantize_money(a.amount, currency=ccy))) for a in jo.adjustments]
    e_dh = [(d.effective_date, d.due_date) for d in eo.due_date_history]
    j_dh = [(d.effective_date, d.due_date) for d in jo.due_date_history]
    if full:
        if eo.obligation_id != jo.obligation_id:
            out.append(f"obligation_id: Excel={eo.obligation_id} vs JSON={jo.obligation_id}")
        if eo.currency.upper() != jo.currency.upper():
            out.append(f"obligation {eo.obligation_id} currency: Excel={eo.currency} vs JSON={jo.currency}")
        if eo.status != jo.status:
            out.append(f"obligation {eo.obligation_id} status: Excel={eo.status} vs JSON={jo.status}")
        if (eo.due_date or None) != (jo.due_date or None):
            out.append(f"obligation {eo.obligation_id} due_date: Excel={eo.due_date} vs JSON={jo.due_date}")
        for ob_f in ("original_amount", "settled_amount", "forfeited_amount", "written_off_amount", "remaining_amount"):
            if quantize_money(getattr(eo, ob_f), currency=ccy) != quantize_money(getattr(jo, ob_f), currency=ccy):
                out.append(
                    f"obligation {eo.obligation_id} {ob_f}: Excel={getattr(eo, ob_f)} vs JSON={getattr(jo, ob_f)}"
                )
        if e_set != j_set:
            out.append(f"obligation {eo.obligation_id} settlements: Excel={e_set} vs JSON={j_set}")
        if e_adj != j_adj:
            out.append(f"obligation {eo.obligation_id} adjustments: Excel={e_adj} vs JSON={j_adj}")
        if e_dh != j_dh:
            out.append(f"obligation {eo.obligation_id} due_date_history: Excel={e_dh} vs JSON={j_dh}")
    elif (
        eo.obligation_id != jo.obligation_id
        or eo.currency.upper() != jo.currency.upper()
        or eo.status != jo.status
        or quantize_money(eo.original_amount, currency=ccy) != quantize_money(jo.original_amount, currency=ccy)
        or quantize_money(eo.settled_amount, currency=ccy) != quantize_money(jo.settled_amount, currency=ccy)
        or quantize_money(eo.forfeited_amount, currency=ccy) != quantize_money(jo.forfeited_amount, currency=ccy)
        or quantize_money(eo.written_off_amount, currency=ccy) != quantize_money(jo.written_off_amount, currency=ccy)
        or quantize_money(eo.remaining_amount, currency=ccy) != quantize_money(jo.remaining_amount, currency=ccy)
        or (eo.due_date or None) != (jo.due_date or None)
        or e_set != j_set
        or e_adj != j_adj
        or e_dh != j_dh
    ):
        out.append(
            f"obligation {eo.obligation_id}: Excel=({eo.status}, rem={eo.remaining_amount}) "
            f"vs JSON=({jo.status}, rem={jo.remaining_amount})"
        )
    return out


def compare_excel_vs_json(
    excel_tx: TransactionRecord,
    json_tx: TransactionRecord,
    *,
    full: bool = False,
    exempt_obligation_ids: Optional[set[str]] = None,
    inflight_tx_id: Optional[str] = None,
) -> List[str]:
    """Compare canonical Excel transaction record against its derived JSON sidecar.

    When `full=True`, also verifies identity, time, receipt/bank META totals,
    counterparty link, HTML proof link, item IDs/running balances, and settlement lists.
    """
    diffs: List[str] = []
    if full:
        if not tx_ids_equivalent(excel_tx.transaction_id, json_tx.transaction_id):
            diffs.append(f"transaction_id: Excel={excel_tx.transaction_id} vs JSON={json_tx.transaction_id}")
        if excel_tx.account_id != json_tx.account_id:
            diffs.append(f"account_id: Excel={excel_tx.account_id} vs JSON={json_tx.account_id}")
        if excel_tx.currency.upper() != json_tx.currency.upper():
            diffs.append(f"currency: Excel={excel_tx.currency} vs JSON={json_tx.currency}")

    tx_ccy = excel_tx.currency
    for field_name in ("verified_total", "balance_before", "balance_after"):
        ev = quantize_money(getattr(excel_tx, field_name), currency=tx_ccy)
        jv = quantize_money(getattr(json_tx, field_name), currency=tx_ccy)
        if ev != jv:
            diffs.append(
                f"{field_name}: Excel={money_str(ev, currency=tx_ccy)} vs JSON={money_str(jv, currency=tx_ccy)}"
            )

    if excel_tx.local_date != json_tx.local_date:
        diffs.append(f"local_date: Excel={excel_tx.local_date} vs JSON={json_tx.local_date}")
    if excel_tx.time_precision != json_tx.time_precision:
        diffs.append(
            f"time_precision: Excel={excel_tx.time_precision!r} vs JSON={json_tx.time_precision!r}"
        )
    elif excel_tx.time_precision == "time_range":
        if (
            excel_tx.local_time_range_start != json_tx.local_time_range_start
            or excel_tx.local_time_range_end != json_tx.local_time_range_end
        ):
            diffs.append(
                f"local_time_range: Excel=({excel_tx.local_time_range_start}-{excel_tx.local_time_range_end}) "
                f"vs JSON=({json_tx.local_time_range_start}-{json_tx.local_time_range_end})"
            )
    elif full and excel_tx.local_time is not None and json_tx.local_time is not None:
        if excel_tx.local_time.replace(second=0) != json_tx.local_time.replace(second=0):
            diffs.append(f"local_time: Excel={excel_tx.local_time} vs JSON={json_tx.local_time}")
    if excel_tx.country != json_tx.country:
        diffs.append(f"country: Excel={excel_tx.country!r} vs JSON={json_tx.country!r}")
    if excel_tx.flow_direction != json_tx.flow_direction:
        diffs.append(f"flow_direction: Excel={excel_tx.flow_direction!r} vs JSON={json_tx.flow_direction!r}")
    if excel_tx.primary_category != json_tx.primary_category or excel_tx.primary_subcategory != json_tx.primary_subcategory:
        label = "primary_category" if full else "primary_classification"
        diffs.append(
            f"{label}: Excel=({excel_tx.primary_category}/{excel_tx.primary_subcategory}) "
            f"vs JSON=({json_tx.primary_category}/{json_tx.primary_subcategory})"
        )

    if full:
        p_ccy = excel_tx.purchase_currency or tx_ccy
        for field_name in ("receipt_subtotal", "receipt_tax_total", "receipt_final_total", "bank_deduction"):
            ev = getattr(excel_tx, field_name)
            jv = getattr(json_tx, field_name)
            f_ccy = tx_ccy if field_name == "bank_deduction" else p_ccy
            if ev is not None and (jv is None or quantize_money(ev, currency=f_ccy) != quantize_money(jv, currency=f_ccy)):
                diffs.append(f"{field_name}: Excel={ev} vs JSON={jv}")

    exempt_ids = exempt_obligation_ids or set()
    tx_has_exempt_ob = bool(exempt_ids and inflight_tx_id) and any(
        o.obligation_id in exempt_ids for o in excel_tx.obligations
    )
    if sorted(set(excel_tx.related_transaction_ids)) != sorted(set(json_tx.related_transaction_ids)):
        allowed_inflight_only = False
        if tx_has_exempt_ob and inflight_tx_id:
            norm_inf = normalize_tx_id(inflight_tx_id)
            e_rel = {normalize_tx_id(x) for x in excel_tx.related_transaction_ids} - {norm_inf}
            j_rel = {normalize_tx_id(x) for x in json_tx.related_transaction_ids} - {norm_inf}
            allowed_inflight_only = e_rel == j_rel
        if not allowed_inflight_only:
            diffs.append(
                f"related_transaction_ids: Excel={excel_tx.related_transaction_ids} vs JSON={json_tx.related_transaction_ids}"
            )
    if full:
        if (excel_tx.counterparty_account_id or None) != (json_tx.counterparty_account_id or None):
            diffs.append(
                f"counterparty_account_id: Excel={excel_tx.counterparty_account_id} vs JSON={json_tx.counterparty_account_id}"
            )
        if excel_tx.event_leg_count != json_tx.event_leg_count:
            diffs.append(
                f"event_leg_count: Excel={excel_tx.event_leg_count} vs JSON={json_tx.event_leg_count}"
            )
        if (excel_tx.event_leg_role or None) != (json_tx.event_leg_role or None):
            diffs.append(
                f"event_leg_role: Excel={excel_tx.event_leg_role} vs JSON={json_tx.event_leg_role}"
            )
        if sorted(excel_tx.event_account_ids) != sorted(json_tx.event_account_ids):
            diffs.append(
                f"event_account_ids: Excel={excel_tx.event_account_ids} vs JSON={json_tx.event_account_ids}"
            )
        if excel_tx.exchange_rate is not None and json_tx.exchange_rate is not None and excel_tx.exchange_rate != json_tx.exchange_rate:
            diffs.append(
                f"exchange_rate: Excel={excel_tx.exchange_rate} vs JSON={json_tx.exchange_rate}"
            )
        if (excel_tx.html_proof_relative_path or None) != (json_tx.html_proof_relative_path or None):
            diffs.append(
                f"html_proof_relative_path: Excel={excel_tx.html_proof_relative_path} vs JSON={json_tx.html_proof_relative_path}"
            )
        if excel_tx.html_proof_sha256 and json_tx.html_proof_sha256 and excel_tx.html_proof_sha256 != json_tx.html_proof_sha256:
            diffs.append(
                f"html_proof_sha256: Excel={excel_tx.html_proof_sha256[:12]}... vs JSON={json_tx.html_proof_sha256[:12]}..."
            )

    if len(excel_tx.obligations) != len(json_tx.obligations):
        diffs.append(f"obligations_count: Excel={len(excel_tx.obligations)} vs JSON={len(json_tx.obligations)}")
    else:
        for eo, jo in zip(excel_tx.obligations, json_tx.obligations):
            eo.refresh_status()
            jo.refresh_status()
            ob_diffs = _diff_single_obligation_vs_json(eo, jo, full=full)
            if ob_diffs and inflight_tx_id and eo.obligation_id in exempt_ids and eo.obligation_id == jo.obligation_id:
                stripped_eo = strip_inflight_obligation_events(eo, inflight_tx_id)
                if not _diff_single_obligation_vs_json(stripped_eo, jo, full=full):
                    ob_diffs = []
            diffs.extend(ob_diffs)

    if len(excel_tx.items) != len(json_tx.items):
        diffs.append(f"item_count: Excel={len(excel_tx.items)} vs JSON={len(json_tx.items)}")
    else:
        for ei, ji in zip(excel_tx.items, json_tx.items):
            if full and ei.item_id != ji.item_id:
                diffs.append(f"item_id: Excel={ei.item_id} vs JSON={ji.item_id}")
            if ei.description != ji.description:
                diffs.append(f"item {ei.item_id} description: Excel={ei.description!r} vs JSON={ji.description!r}")
            if ei.category != ji.category or ei.subcategory != ji.subcategory:
                diffs.append(
                    f"item {ei.item_id} category: Excel=({ei.category}/{ei.subcategory}) vs JSON=({ji.category}/{ji.subcategory})"
                )
            if quantize_money(ei.final_price, currency=tx_ccy) != quantize_money(ji.final_price, currency=tx_ccy):
                diffs.append(
                    f"item {ei.item_id} final_price: Excel={money_str(ei.final_price, currency=tx_ccy)} "
                    f"vs JSON={money_str(ji.final_price, currency=tx_ccy)}"
                )
            for opt_f in ("pre_tax_price", "tax_amount"):
                ev = getattr(ei, opt_f)
                jv = getattr(ji, opt_f)
                if (ev is not None) != (jv is not None) or (
                    ev is not None and quantize_money(ev, currency=tx_ccy) != quantize_money(jv, currency=tx_ccy)
                ):
                    diffs.append(f"item {ei.item_id} {opt_f}: Excel={ev} vs JSON={jv}")
            if full and (ei.running_balance is not None and ji.running_balance is not None) and (
                quantize_money(ei.running_balance, currency=tx_ccy) != quantize_money(ji.running_balance, currency=tx_ccy)
            ):
                diffs.append(
                    f"item {ei.item_id} running_balance: Excel={ei.running_balance} vs JSON={ji.running_balance}"
                )
    return diffs


def merge_and_sync_json_from_excel(
    paths: ProjectPaths,
    evidence_dir: Path,
    excel_tx: TransactionRecord,
    write_updated_json: bool = True,
    *,
    _json_index: Optional[Dict[str, Path]] = None,
) -> Tuple[TransactionRecord, Dict[str, Any]]:
    """Enforce Excel as canonical authority while preserving JSON-only metadata when intact.

    - If JSON is missing: reconstructs financial JSON from Excel, recovers evidence hashes from
      linked HTML proof if present, and explicitly marks OCR/original metadata unavailable.
    - If JSON is corrupted: flags corruption, keeps Excel canonical, regenerates clean JSON.
    - If JSON contradicts Excel financials: flags every discrepancy, updates JSON financials
      from canonical Excel, preserves non-financial OCR/evidence/approval metadata!
    """
    existing_json_path = (
        _json_index.get(excel_tx.transaction_id)
        if _json_index is not None
        else find_json_for_tx_id(evidence_dir, excel_tx.transaction_id)
    )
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
        diffs = compare_excel_vs_json(excel_tx, existing_json_tx, full=False)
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
        if existing_json_tx.evidence_revisions and not excel_tx.evidence_revisions:
            excel_tx.evidence_revisions = list(existing_json_tx.evidence_revisions)
        if existing_json_tx.correction_history and not excel_tx.correction_history:
            excel_tx.correction_history = list(existing_json_tx.correction_history)
        if existing_json_tx.excess_refund_reason and not excel_tx.excess_refund_reason:
            excel_tx.excess_refund_reason = existing_json_tx.excess_refund_reason
        if existing_json_tx.cancellation_policy and not excel_tx.cancellation_policy:
            excel_tx.cancellation_policy = existing_json_tx.cancellation_policy
        if existing_json_tx.gift_card_cost_basis is not None and excel_tx.gift_card_cost_basis is None:
            excel_tx.gift_card_cost_basis = existing_json_tx.gift_card_cost_basis
        if existing_json_tx.gift_card_face_value is not None and excel_tx.gift_card_face_value is None:
            excel_tx.gift_card_face_value = existing_json_tx.gift_card_face_value
        if existing_json_tx.shared_split_details and not excel_tx.shared_split_details:
            excel_tx.shared_split_details = dict(existing_json_tx.shared_split_details)
        if existing_json_tx.items and len(existing_json_tx.items) == len(excel_tx.items):
            for ex_it, js_it in zip(excel_tx.items, existing_json_tx.items):
                if js_it.service_date and not ex_it.service_date:
                    ex_it.service_date = js_it.service_date
                if js_it.component_type and not ex_it.component_type:
                    ex_it.component_type = js_it.component_type
        if existing_json_tx.obligations and len(existing_json_tx.obligations) == len(excel_tx.obligations):
            for ex_ob, js_ob in zip(excel_tx.obligations, existing_json_tx.obligations):
                if ex_ob.obligation_id != js_ob.obligation_id:
                    continue
                if js_ob.disputed_amount > ZERO and ex_ob.disputed_amount == ZERO:
                    ex_ob.disputed_amount = js_ob.disputed_amount
                if js_ob.disputed_item_ids and not ex_ob.disputed_item_ids:
                    ex_ob.disputed_item_ids = list(js_ob.disputed_item_ids)
                if js_ob.rate_history and not ex_ob.rate_history:
                    ex_ob.rate_history = list(js_ob.rate_history)
                if js_ob.schedule_amendments and not ex_ob.schedule_amendments:
                    ex_ob.schedule_amendments = list(js_ob.schedule_amendments)
                if js_ob.unearned_forecast_interest is not None and ex_ob.unearned_forecast_interest is None:
                    ex_ob.unearned_forecast_interest = js_ob.unearned_forecast_interest
                if js_ob.revised_original_amount is not None and ex_ob.revised_original_amount is None:
                    ex_ob.revised_original_amount = js_ob.revised_original_amount
                if js_ob.policy_terms and not ex_ob.policy_terms:
                    ex_ob.policy_terms = js_ob.policy_terms
                if js_ob.rejected_claim_personal_cost and not ex_ob.rejected_claim_personal_cost:
                    ex_ob.rejected_claim_personal_cost = True
                ex_ob.refresh_status()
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
                    actual_html_sha = sha256_file(hp)
                    if excel_tx.html_proof_sha256 and actual_html_sha != excel_tx.html_proof_sha256:
                        html_proof_error = (
                            f"Linked finalized HTML proof '{excel_tx.html_proof_relative_path}' was modified! "
                            f"Canonical Excel META expects SHA-256 {excel_tx.html_proof_sha256[:12]}..., "
                            f"found {actual_html_sha[:12]}...."
                        )
                        report["discrepancies"].append(html_proof_error)
                    else:
                        excel_tx.html_proof_sha256 = excel_tx.html_proof_sha256 or actual_html_sha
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
