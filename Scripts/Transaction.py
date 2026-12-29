#!/usr/bin/env python3
"""Transaction.py — Principal Executable #2: Complete Transaction & Account Manager.

Audit Round 2 upgrades (Sections 1–11):
- Full manual interactive support for EVERY approved transaction type using the exact same
  deterministic accounting engine (`build_transaction_from_payload` -> `build_accounting_preview`
  -> complete `build_canonical_approval_document` -> persisted owner approval -> `commit_transaction`):
  Internal transfers, ATM cash withdrawals, cash deposits, currency exchanges (with separate
  transfer/ATM/conversion fees), foreign-currency purchases with deterministic allocation,
  all 5 shared payment modes, reimbursements (numbered open-obligation menu, partial &
  multi-settlement), all 4 loan types, all 4 refundable deposit types, shared subscriptions
  with multiple participants & advance/partial contributions, full/partial refunds linked to
  original purchase & individual items, plus GPS coordinates, location name, local timezone,
  UTC offset, and bank timestamp/timezone.
- Complete owner approval binding across every financial, metadata, obligation, settlement,
  counterparty, income-cycle, and evidence field, plus locked canonical state freshness checks.
- Concurrency-safe global transaction ID reservation during `prepare` and interactive entry.
- Evidence filename reconciliation when timestamps/details change or groups are split/excluded
  before finalization, strictly preserving original incoming filenames.
- Account closing reconciliation presenting actual balance, unresolved checkpoints, retained
  raw evidence, and open obligations before closure, plus replacement account support.
- Journaled delayed evidence cleanup with safe resume & explicit Master overwrite approval.
"""

from __future__ import annotations

import argparse
import hashlib
import json
import os
import platform
import shutil
import subprocess
import sys
import webbrowser
from datetime import date, datetime, time
from decimal import Decimal
from pathlib import Path
from typing import Any, Callable, Dict, List, Optional, Tuple
from zoneinfo import ZoneInfo, ZoneInfoNotFoundError


_SCRIPTS_DIR = Path(__file__).resolve().parent
if str(_SCRIPTS_DIR) not in sys.path:
    sys.path.insert(0, str(_SCRIPTS_DIR))

from accounting_core.paths import (  # noqa: E402
    ProjectPaths,
    atomic_write_json,
    detect_os_family,
    discover_account_workbooks,
    reexec_in_local_venv,
)

if __name__ == "__main__":
    reexec_in_local_venv(__file__)

import Raw as raw_module  # noqa: E402
from accounting_core.approvals import (  # noqa: E402
    build_canonical_approval_document,
    capture_canonical_state_snapshot,
    cleanup_proposal_and_approval,
    create_commit_proposal,
    load_proposal,
    record_owner_commit_approval,
    record_owner_deletion_approval,
    record_owner_master_overwrite_approval,
    record_owner_statement_reconciliation_approval,
    verify_commit_approval,
)
from accounting_core.bank_statements import (  # noqa: E402
    apply_statement_reconciliation,
    finalize_bank_statement,
    import_statement_movements,
    inspect_bank_statement,
    preview_statement_csv,
    preview_statement_reconciliation,
)
from accounting_core.categories import CategoryCatalog  # noqa: E402
from accounting_core.constants import (  # noqa: E402
    EVIDENCE_MENU_ORDER,
    EVIDENCE_TYPES,
    SUPPORTED_RAW_EXTENSIONS,
    TRANSACTION_TYPES,
    TRANSFER_TRANSACTION_TYPES,
    is_date_canonical,
)
from accounting_core.evidence_cleanup import (  # noqa: E402
    delete_approved_raw_evidence,
    discover_retained_raw_evidence,
    discover_retained_raw_evidence_detailed,
    inspect_cleanup_journal_state,
    list_pending_cleanup_journals,
    resolve_external_backup_root,
    resume_evidence_cleanup,
)
from accounting_core.excel_engine import (  # noqa: E402
    get_latest_account_balance,
    parse_canonical_workbook,
)
from accounting_core.grouping import (  # noqa: E402
    BatchGroupingPlan,
    RawEvidenceCandidate,
    build_grouping_plan,
    merge_evidence_groups,
    split_evidence_group,
)
from accounting_core.html_proof import sha256_file  # noqa: E402
from accounting_core.lifecycle_helpers import (  # noqa: E402
    compute_early_payoff_waiver,
    compute_prepayment_cancellation,
    solve_multi_payer_receipt,
    solve_weighted_item_splits,
)
from accounting_core.json_records import serialize_transaction  # noqa: E402
from accounting_core.locking import ExecutionLock  # noqa: E402
from accounting_core.models import (  # noqa: E402
    AccountRecord,
    DueDateAmendmentRecord,
    EvidenceItem,
    ObligationRecord,
    TransactionItem,
    TransactionRecord,
)
from accounting_core.money import (  # noqa: E402
    ZERO,
    allocate_proportional,
    compute_tax_exclusive,
    compute_tax_inclusive_split,
    money_str,
    quantize_money,
    to_decimal,
)
from accounting_core.numbering import (  # noqa: E402
    assign_item_ids,
    build_evidence_filename,
    is_standardized_evidence_filename,
    normalize_tx_id,
    parse_canonical_tx_number,
)
from accounting_core.ocr_engine import (  # noqa: E402
    LocalOCREngine,
    OCRRawResult,
    extract_group_proposal,
    parse_evidence_text,
)
from accounting_core.recovery import (  # noqa: E402
    assert_no_unresolved_recovery_state,
    audit_and_repair_proof_links,
    inspect_and_recover_interruption,
    list_pending_checkpoints,
    recover_from_proof_and_json,
    scan_canonical_workbooks,
    verify_all_canonical_records,
    verify_transaction_integrity,
)
from accounting_core.registry import (  # noqa: E402
    AccountRegistry,
    CanonicalIntegrityError,
    initialize_ledger,
)
from accounting_core.settlements import (  # noqa: E402
    find_all_obligations,
    find_all_obligations_detailed,
    update_obligation_due_date,
)
from accounting_core.intelligence import (  # noqa: E402
    analyze_debts,
    analyze_personal_inflation,
    analyze_savings_goals,
    analyze_spending,
    analyze_subscriptions,
    analyze_travel_expenditure,
    detect_anomalies,
    export_full_report_bundle,
    forecast_financial_position,
    forecast_spending,
    generate_full_intelligence_report,
    load_intelligence_dataset,
    recommend_budgets,
    upsert_savings_goal,
)
from accounting_core.sync_master import (  # noqa: E402
    ManualMasterEditError,
    discover_available_years,
    synchronize_master_workbook,
)
from accounting_core.travel import (  # noqa: E402
    check_local_timestamp_dst_status,
    lookup_travel_location_verified,
    validate_utc_offset,
)
from accounting_core.pending_events import (  # noqa: E402
    ACTIVE_HOLD_STATUSES,
    authorize_pending_hold,
    capture_pending_hold,
    expire_pending_hold,
    link_failed_attempt_to_success,
    record_failed_payment_attempt,
    settle_pending_transit_taps,
    summarize_pending_holds,
    void_pending_hold,
)
from accounting_core.workflow_engine import (  # noqa: E402
    build_accounting_preview,
    collect_existing_evidence_hashes,
    commit_transaction,
    correct_posted_transaction,
    get_account_prior_year_closing_balance,
    reconcile_evidence_filenames,
    reconcile_late_discovered_transaction,
    record_evidence_revision,
    stage_pending_out_of_order_resolution,
)


def _open_file_in_viewer(file_path: Path) -> bool:
    if os.environ.get("MONEY_ACCOUNTING_HEADLESS") == "1":
        return False
    try:
        if platform.system() == "Windows":
            os.startfile(str(file_path))  # type: ignore[attr-defined]
            return True
        if file_path.suffix.lower() == ".html":
            return webbrowser.open(file_path.as_uri())
        opener = shutil.which("xdg-open")
        if opener:
            subprocess.Popen([opener, str(file_path)])
            return True
    except Exception:
        pass
    return False


def _prompt(text: str, default: Optional[str] = None, required: bool = False) -> str:
    while True:
        suffix = f" [{default}]" if default is not None and default != "" else ""
        raw = input(f"{text}{suffix}: ").strip()
        if raw:
            return raw
        if default is not None and (default != "" or not required):
            return default
        if not required:
            return ""
        print("This value is required and cannot be guessed automatically.")


def _prompt_date_required(text: str, extracted_default: Optional[date] = None) -> date:
    """Require an explicit verified date (NEVER silently defaults to today!)."""
    default_str = extracted_default.isoformat() if extracted_default else None
    while True:
        val = _prompt(text, default=default_str, required=True)
        try:
            return date.fromisoformat(val)
        except ValueError:
            print("Invalid date format. Use YYYY-MM-DD (e.g. 2027-01-15).")


def _prompt_time_required(text: str, extracted_default: Optional[time] = None) -> time:
    """Require an explicit verified time (NEVER silently defaults to 12:00:00!)."""
    default_str = extracted_default.strftime("%H:%M:%S") if extracted_default else None
    while True:
        val = _prompt(text, default=default_str, required=True)
        try:
            return time.fromisoformat(val)
        except ValueError:
            print("Invalid time format. Use HH:MM:SS or HH:MM (24-hour local time).")


def _prompt_time_or_precision(
    text: str,
    extracted_default: Optional[time] = None,
    *,
    default_precision: str = "exact",
    default_range_start: Optional[time] = None,
    default_range_end: Optional[time] = None,
) -> Tuple[Optional[time], str, Optional[time], Optional[time]]:
    """Prompt for exact local time (HH:MM[:SS]), a range (HH:MM-HH:MM), or 'unknown' (date_only).

    Never fabricates 00:00:00 or 12:00:00 when the exact time is unknown.
    """
    if default_precision == "date_only":
        default_str: Optional[str] = "unknown"
    elif default_precision == "time_range" and default_range_start and default_range_end:
        default_str = f"{default_range_start.strftime('%H:%M:%S')}-{default_range_end.strftime('%H:%M:%S')}"
    else:
        default_str = extracted_default.strftime("%H:%M:%S") if extracted_default else None
    while True:
        val = _prompt(text, default=default_str, required=True)
        low = val.strip().lower()
        if low in ("unknown", "date_only", "none", "?"):
            return None, "date_only", None, None
        if "-" in val:
            parts = [p.strip() for p in val.split("-", 1)]
            if len(parts) == 2 and parts[0] and parts[1]:
                try:
                    t_start = time.fromisoformat(parts[0])
                    t_end = time.fromisoformat(parts[1])
                    if t_start <= t_end:
                        return None, "time_range", t_start, t_end
                    print("Invalid time range: start time must be <= end time.")
                    continue
                except ValueError:
                    pass
        try:
            return time.fromisoformat(val), "exact", None, None
        except ValueError:
            print(
                "Invalid time format. Enter HH:MM:SS (24-hour), a range HH:MM-HH:MM, "
                "or 'unknown' for verified date only."
            )


def _prompt_money(
    text: str,
    default: Optional[str] = None,
    *,
    required: bool = False,
    min_value: Optional[Decimal] = None,
    max_value: Optional[Decimal] = None,
    currency: Optional[str] = None,
) -> Optional[Decimal]:
    """Prompt for a valid finite monetary amount, re-prompting cleanly on invalid input."""
    while True:
        val = _prompt(text, default=default, required=required)
        if not val and not required:
            return None
        try:
            amt = quantize_money(val, currency=currency)
        except (ValueError, TypeError) as exc:
            print(f"Invalid monetary amount: {exc}. Use digits with a dot decimal (e.g. 12.50).")
            continue
        if min_value is not None and amt < min_value:
            print(f"Amount must be at least {quantize_money(min_value, currency=currency)}.")
            continue
        if max_value is not None and amt > max_value:
            print(f"Amount must be at most {quantize_money(max_value, currency=currency)}.")
            continue
        return amt


def _prompt_decimal(
    text: str,
    default: Optional[str] = None,
    *,
    required: bool = False,
    min_value: Optional[Decimal] = None,
) -> Optional[Decimal]:
    """Prompt for a valid finite Decimal (e.g. tax rate or FX rate), re-prompting on bad input."""
    while True:
        val = _prompt(text, default=default, required=required)
        if not val and not required:
            return None
        try:
            dec = to_decimal(val)
        except (ValueError, TypeError) as exc:
            print(f"Invalid number: {exc}. Enter a finite decimal number.")
            continue
        if min_value is not None and dec < min_value:
            print(f"Value must be at least {min_value}.")
            continue
        return dec


def _prompt_int(
    text: str,
    default: Optional[str] = None,
    *,
    required: bool = False,
    min_value: Optional[int] = None,
    max_value: Optional[int] = None,
    allowed_values: Optional[List[int]] = None,
) -> Optional[int]:
    """Prompt for a valid integer within optional bounds, re-prompting on bad input."""
    while True:
        val = _prompt(text, default=default, required=required)
        if not val and not required:
            return None
        try:
            n = int(val)
        except ValueError:
            print("Invalid integer. Please enter whole digits only.")
            continue
        if allowed_values is not None and n not in allowed_values:
            print(f"Please choose one of: {', '.join(str(x) for x in allowed_values)}.")
            continue
        if min_value is not None and n < min_value:
            print(f"Number must be at least {min_value}.")
            continue
        if max_value is not None and n > max_value:
            print(f"Number must be at most {max_value}.")
            continue
        return n


def _prompt_utc_offset(text: str, default: Optional[str] = None) -> Optional[str]:
    """Prompt for an optional UTC offset validated to [-12:00, +14:00]."""
    while True:
        val = _prompt(text, default=default or "") or None
        if val is None:
            return None
        try:
            return validate_utc_offset(val)
        except ValueError as exc:
            print(f"Invalid UTC offset: {exc}")


def _prompt_tax_status(
    item_desc: str,
    default_amount: Optional[Decimal] = None,
    default_mode: str = "unknown",
    *,
    currency: Optional[str] = None,
) -> Tuple[Optional[Decimal], str]:
    """Explicitly distinguish Confirmed Zero/Exempt vs Unknown vs Not Applicable vs Verified Amount."""
    print(f"\nTax status for '{item_desc}':")
    print("  [1] Verified tax amount")
    print("  [2] Confirmed 0.00 (Tax-Exempt)")
    print("  [3] Unknown (leave blank — never fabricate)")
    print("  [4] Not applicable (N/A)")
    choice = _prompt_menu_choice(4, allow_zero=False)
    if choice == 1:
        amt = _prompt_money(
            "Enter verified tax amount",
            default=str(default_amount) if default_amount is not None else None,
            required=True,
            min_value=ZERO,
            currency=currency,
        )
        assert amt is not None
        return amt, ("inclusive" if default_mode == "inclusive" else "exclusive")
    if choice == 2:
        return ZERO, "exempt"
    if choice == 4:
        return ZERO, "not_applicable"
    return None, "unknown"


def _prompt_yes_no(text: str, default: bool = False) -> bool:
    hint = "[Y/n]" if default else "[y/N]"
    ans = input(f"{text} {hint}: ").strip().lower()
    if not ans:
        return default
    return ans in ("y", "yes", "1")


def _prompt_menu_choice(max_num: int, allow_zero: bool = True, default: Optional[int] = None) -> int:
    while True:
        suffix = f" [{default}]" if default is not None else ""
        val = input(f">{suffix} ").strip()
        if not val and default is not None:
            return default
        if val.isdigit():
            n = int(val)
            if (allow_zero and n == 0) or (1 <= n <= max_num):
                return n
        print(f"Please enter a number between {0 if allow_zero else 1} and {max_num}.")


def _derive_utc_offset_from_tz(tz_name: Optional[str], local_dt: date, local_tm: Optional[time]) -> Optional[str]:
    if not tz_name or local_tm is None:
        return None
    dst_chk = check_local_timestamp_dst_status(local_dt, local_tm, tz_name, utc_offset=None)
    if dst_chk["ambiguous"] or dst_chk["nonexistent"]:
        # Never guess fold=0 on an ambiguous DST fall-back or nonexistent spring-forward wall-clock time!
        return None
    return dst_chk.get("observed_offset")


# =============================================================================
# Evidence Filename Reconciliation in Z-Raw (Audit Round 2 Section 11)
# =============================================================================


def _revert_stale_standardized_filename_in_zraw(
    raw_dir: Path, file_path: Path, preserved_original_name: str
) -> Path:
    """When a file is split out, excluded, or marked unrelated after Raw.py renamed it,
    revert any final-looking standardized filename in Z-Raw back to its preserved original
    incoming filename so no stale final-looking filename is retained!
    """
    if not file_path.exists() or not is_standardized_evidence_filename(file_path.name):
        return file_path
    metadata = raw_module._load_raw_metadata(raw_dir)
    old_name = file_path.name
    old_entry = metadata.get("files", {}).pop(old_name, {})
    target_name = preserved_original_name or old_entry.get("original_filename") or old_name
    if is_standardized_evidence_filename(target_name):
        # Fallback to a non-standardized unreserved prefix if no non-standardized name exists
        target_name = f"unassigned_{file_path.suffix.lstrip('.')}_{old_name.split('_')[-1]}"
    dest = raw_dir / Path(target_name).name
    if dest.exists() and dest.resolve() != file_path.resolve():
        stem = dest.stem
        suf = dest.suffix
        idx = 1
        while (raw_dir / f"{stem}_restored{idx}{suf}").exists():
            idx += 1
        dest = raw_dir / f"{stem}_restored{idx}{suf}"
    file_path.rename(dest)
    old_entry["original_filename"] = preserved_original_name or old_entry.get("original_filename") or dest.name
    old_entry["status"] = "reverted_unassigned"
    old_entry.pop("standardized_filename", None)
    old_entry.pop("transaction_id", None)
    metadata.setdefault("files", {})[dest.name] = old_entry
    raw_module._save_raw_metadata(raw_dir, metadata)
    return dest


def reconcile_zraw_filenames_for_tx(
    paths: ProjectPaths,
    account: AccountRecord,
    tx: TransactionRecord,
    source_files: List[Tuple[EvidenceItem, Path]],
) -> List[Tuple[EvidenceItem, Path]]:
    """Reconcile evidence filenames both in memory AND on disk inside Z-Raw when transaction
    details (timestamp, date, tx_id, evidence type/sequence) changed before finalization,
    strictly preserving original incoming filenames!
    """
    if not source_files:
        return []
    reconciled = reconcile_evidence_filenames(tx, source_files)
    raw_dir = paths.account_raw_dir(account.relative_folder).resolve()
    metadata = raw_module._load_raw_metadata(raw_dir) if raw_dir.exists() else {"files": {}}
    meta_changed = False
    updated_pairs: List[Tuple[EvidenceItem, Path]] = []

    for ev, src_p in reconciled:
        cur_p = src_p
        if cur_p.exists() and cur_p.resolve().parent == raw_dir:
            # Rename in-place inside Z-Raw if file currently carries a stale standardized filename
            if is_standardized_evidence_filename(cur_p.name) and cur_p.name != ev.standardized_filename:
                dest_p = raw_dir / ev.standardized_filename
                if not dest_p.exists() or dest_p.resolve() == cur_p.resolve():
                    old_entry = metadata.get("files", {}).pop(cur_p.name, {})
                    orig_name = old_entry.get("original_filename") or ev.original_filename
                    if orig_name:
                        ev.original_filename = orig_name
                    cur_p.rename(dest_p)
                    cur_p = dest_p
                    ev.source_path = paths.to_relative_posix(cur_p)
                    old_entry["original_filename"] = ev.original_filename
                    old_entry["standardized_filename"] = ev.standardized_filename
                    old_entry["transaction_id"] = tx.transaction_id
                    old_entry["sequence"] = ev.sequence
                    old_entry["evidence_type"] = ev.evidence_type
                    metadata.setdefault("files", {})[cur_p.name] = old_entry
                    meta_changed = True
        updated_pairs.append((ev, cur_p))

    if meta_changed and raw_dir.exists():
        raw_module._save_raw_metadata(raw_dir, metadata)
    tx.evidence = [ev for ev, _ in updated_pairs]
    return updated_pairs


# =============================================================================
# Payload Builder (shared identically by interactive & automated workflows)
# =============================================================================


def _build_counterparty_tx_from_payload(
    paths: ProjectPaths,
    registry: AccountRegistry,
    payload: Dict[str, Any],
    tx: TransactionRecord,
    acc: AccountRecord,
    *,
    _pre_scanned_workbooks: Optional[Dict[str, Any]] = None,
) -> Tuple[TransactionRecord, Optional[Decimal]]:
    """Construct the mirror counterparty transfer leg from payload and wire cross-leg metadata."""
    cp_acc = registry.get_account(str(payload["counterparty_account_id"]))
    if cp_acc is None:
        raise ValueError(f"Unknown counterparty_account_id: {payload['counterparty_account_id']!r}")
    cp_amount = quantize_money(
        payload["counterparty_amount"]
        if payload.get("counterparty_amount") is not None
        else tx.verified_total,
        currency=cp_acc.currency,
    )
    cp_wb = paths.account_workbook(cp_acc.relative_folder, tx.local_date.year)
    cp_opening: Optional[Decimal] = None
    if payload.get("counterparty_balance_before") is not None:
        cp_bal_before = quantize_money(payload["counterparty_balance_before"], currency=cp_acc.currency)
    else:
        cp_latest, _, _ = get_latest_account_balance(
            cp_wb, tx.income_cycle, _pre_scanned_workbooks=_pre_scanned_workbooks, currency=cp_acc.currency
        )
        if cp_latest is not None:
            cp_bal_before = cp_latest
        else:
            cp_prior_bal, _ = get_account_prior_year_closing_balance(
                paths, cp_acc, tx.local_date.year, _pre_scanned_workbooks=_pre_scanned_workbooks
            )
            if cp_prior_bal is not None:
                cp_bal_before = cp_prior_bal
            elif payload.get("counterparty_opening_balance") is not None:
                cp_bal_before = quantize_money(payload["counterparty_opening_balance"], currency=cp_acc.currency)
                cp_opening = cp_bal_before
            else:
                raise ValueError(
                    f"Counterparty account {cp_acc.display_name} ({cp_acc.account_id}) opening balance "
                    "is uninitialized. Provide explicit 'counterparty_opening_balance' (never defaulted to 0.00)."
                )

    cp_flow = str(
        payload.get("counterparty_flow_direction")
        or ("incoming" if tx.flow_direction == "outgoing" else "outgoing")
    )
    cp_bal_after = (
        quantize_money(cp_bal_before + cp_amount, currency=cp_acc.currency)
        if cp_flow == "incoming"
        else quantize_money(cp_bal_before - cp_amount, currency=cp_acc.currency)
    )

    tx.counterparty_account_id = cp_acc.account_id
    tx.counterparty_account_display = cp_acc.display_name
    tx.counterparty_currency = cp_acc.currency
    tx.counterparty_amount = cp_amount

    tx_label = TRANSACTION_TYPES[tx.transaction_type]["label"]
    cp_desc = str(
        payload.get("counterparty_item_description")
        or f"{tx_label} from {acc.display_name} ({tx.verified_total:.2f} {acc.currency})"
    )
    cp_item = TransactionItem(
        description=cp_desc,
        category=tx.primary_category,
        subcategory=tx.primary_subcategory,
        pre_tax_price=cp_amount,
        tax_amount=ZERO,
        tax_mode="not_applicable",
        final_price=cp_amount,
    )
    cp_local_dt = (
        date.fromisoformat(str(payload["counterparty_local_date"]))
        if payload.get("counterparty_local_date")
        else tx.local_date
    )
    cp_local_tm = (
        time.fromisoformat(str(payload["counterparty_local_time"]))
        if payload.get("counterparty_local_time")
        else tx.local_time
    )
    cp_tx = TransactionRecord(
        transaction_id=tx.transaction_id,
        account_id=cp_acc.account_id,
        account_display_name=cp_acc.display_name,
        currency=cp_acc.currency,
        transaction_type=tx.transaction_type,
        title=tx.title,
        summary_description=f"{tx_label} received from {acc.display_name}",
        primary_category=tx.primary_category,
        primary_subcategory=tx.primary_subcategory,
        local_date=cp_local_dt,
        local_time=cp_local_tm,
        time_precision=tx.time_precision,
        local_time_range_start=tx.local_time_range_start,
        local_time_range_end=tx.local_time_range_end,
        country=tx.country,
        income_cycle=tx.income_cycle,
        items=[cp_item],
        verified_total=cp_amount,
        balance_before=cp_bal_before,
        balance_after=cp_bal_after,
        local_timezone=tx.local_timezone,
        utc_offset=tx.utc_offset,
        bank_timestamp=tx.bank_timestamp,
        bank_timezone=tx.bank_timezone,
        gps_coordinates=tx.gps_coordinates,
        location_name=tx.location_name,
        bank_reference=tx.bank_reference,
        cross_date_sweep=bool(payload.get("cross_date_sweep", tx.cross_date_sweep)),
        quoted_exchange_rate=tx.quoted_exchange_rate,
        fee_breakdown_status=tx.fee_breakdown_status,
        instruction_reference=tx.instruction_reference,
        exchange_rate=tx.exchange_rate,
        flow_direction=cp_flow,
        counterparty_account_id=acc.account_id,
        counterparty_account_display=acc.display_name,
        counterparty_currency=acc.currency,
        counterparty_amount=tx.verified_total,
        canonical_evidence_account_id=acc.account_id,
        is_canonical=tx.is_canonical,
    )
    assign_item_ids(cp_tx.transaction_id, cp_tx.items)
    return cp_tx, cp_opening


def _build_additional_legs_from_payload(
    paths: ProjectPaths,
    registry: AccountRegistry,
    payload: Dict[str, Any],
    tx: TransactionRecord,
    acc: AccountRecord,
    *,
    _pre_scanned_workbooks: Optional[Dict[str, Any]] = None,
) -> Tuple[List[TransactionRecord], Dict[str, Decimal]]:
    """Build explicit additional postings sharing `tx.transaction_id` for a multi-leg event."""
    raw_legs = list(payload.get("additional_legs") or [])
    if not raw_legs:
        return [], {}

    built_legs: List[TransactionRecord] = []
    open_map: Dict[str, Decimal] = {}
    all_acc_ids: List[str] = [acc.account_id]

    for leg_idx, raw_leg in enumerate(raw_legs, start=1):
        leg_acc = registry.get_account(str(raw_leg["account_id"]))
        if leg_acc is None:
            raise ValueError(f"Unknown additional_legs[{leg_idx - 1}] account_id: {raw_leg['account_id']!r}")
        all_acc_ids.append(leg_acc.account_id)

        leg_type = str(raw_leg.get("transaction_type") or tx.transaction_type)
        if leg_type not in TRANSACTION_TYPES:
            raise ValueError(f"Unknown additional leg transaction_type: {leg_type!r}")
        leg_role = str(raw_leg.get("role") or raw_leg.get("event_leg_role") or "").strip().lower()
        leg_flow = str(raw_leg.get("flow_direction") or "").strip().lower()
        if not leg_flow:
            leg_flow = "incoming" if leg_role == "destination" else "outgoing"
        if not leg_role:
            leg_role = "destination" if leg_flow == "incoming" else ("fee" if leg_type == "financial_charge" else "source")

        leg_ccy = str(raw_leg.get("currency") or leg_acc.currency).upper()
        leg_items: List[TransactionItem] = []
        for raw_it in (raw_leg.get("items") or []):
            qty = int(raw_it.get("quantity", 1))
            for _ in range(max(1, qty)):
                pre = raw_it.get("pre_tax_price")
                tax = raw_it.get("tax_amount")
                tax_mode = str(raw_it.get("tax_mode") or ("not_applicable" if tax in (None, "0", "0.00", 0) else "exclusive"))
                final_p = quantize_money(raw_it["final_price"], currency=leg_ccy) if raw_it.get("final_price") is not None else quantize_money(pre, currency=leg_ccy)
                pre_d = quantize_money(pre, currency=leg_ccy) if pre is not None else final_p
                tax_d = quantize_money(tax, currency=leg_ccy) if tax is not None else (quantize_money(ZERO, currency=leg_ccy) if tax_mode in ("exempt", "not_applicable") else None)
                leg_items.append(
                    TransactionItem(
                        description=str(raw_it["description"]),
                        category=str(raw_it["category"]),
                        subcategory=str(raw_it["subcategory"]),
                        pre_tax_price=pre_d,
                        tax_amount=tax_d,
                        tax_mode=tax_mode,
                        final_price=final_p,
                        original_currency=raw_it.get("original_currency"),
                        original_amount=quantize_money(raw_it["original_amount"], currency=raw_it.get("original_currency") or leg_ccy) if raw_it.get("original_amount") is not None else None,
                        note=raw_it.get("note"),
                    )
                )

        if not leg_items:
            if raw_leg.get("verified_total") is None:
                raise ValueError(f"Additional leg ({leg_acc.account_id}) requires items or verified_total.")
            l_amt = quantize_money(raw_leg["verified_total"], currency=leg_ccy)
            def_cat = TRANSACTION_TYPES[leg_type].get("default_category") or "Transfers"
            def_sub = TRANSACTION_TYPES[leg_type].get("default_subcategory") or "Currency Exchange"
            leg_items.append(
                TransactionItem(
                    description=str(raw_leg.get("summary_description") or f"{tx.title} ({leg_acc.display_name})"),
                    category=str(raw_leg.get("primary_category") or def_cat),
                    subcategory=str(raw_leg.get("primary_subcategory") or def_sub),
                    pre_tax_price=l_amt,
                    tax_amount=quantize_money(ZERO, currency=leg_ccy),
                    tax_mode="not_applicable",
                    final_price=l_amt,
                )
            )

        leg_verified = (
            quantize_money(raw_leg["verified_total"], currency=leg_ccy)
            if raw_leg.get("verified_total") is not None
            else quantize_money(sum((i.final_price for i in leg_items), quantize_money(ZERO, currency=leg_ccy)), currency=leg_ccy)
        )

        leg_wb = paths.account_workbook(leg_acc.relative_folder, tx.local_date.year)
        if raw_leg.get("balance_before") is not None:
            leg_bal_before = quantize_money(raw_leg["balance_before"], currency=leg_ccy)
            if raw_leg.get("opening_balance") is not None:
                open_map[leg_acc.account_id] = quantize_money(raw_leg["opening_balance"], currency=leg_ccy)
        else:
            leg_latest, _, _ = get_latest_account_balance(
                leg_wb, tx.income_cycle, _pre_scanned_workbooks=_pre_scanned_workbooks, currency=leg_ccy
            )
            if leg_latest is not None:
                leg_bal_before = leg_latest
            else:
                leg_prior, _ = get_account_prior_year_closing_balance(
                    paths, leg_acc, tx.local_date.year, _pre_scanned_workbooks=_pre_scanned_workbooks
                )
                if leg_prior is not None:
                    leg_bal_before = leg_prior
                elif raw_leg.get("opening_balance") is not None:
                    leg_bal_before = quantize_money(raw_leg["opening_balance"], currency=leg_ccy)
                    open_map[leg_acc.account_id] = leg_bal_before
                else:
                    raise ValueError(
                        f"Additional leg account {leg_acc.display_name} ({leg_acc.account_id}) opening balance "
                        "is uninitialized. Provide explicit 'opening_balance' or 'balance_before'."
                    )

        leg_bal_after = (
            quantize_money(leg_bal_before + leg_verified, currency=leg_ccy)
            if leg_flow == "incoming"
            else (quantize_money(leg_bal_before - leg_verified, currency=leg_ccy) if leg_flow == "outgoing" else leg_bal_before)
        )
        leg_cp_id = raw_leg.get("counterparty_account_id")
        leg_cp_acc = registry.get_account(str(leg_cp_id)) if leg_cp_id else None
        leg_cp_ccy = (
            str(raw_leg["counterparty_currency"]).upper()
            if raw_leg.get("counterparty_currency")
            else (leg_cp_acc.currency if leg_cp_acc is not None else None)
        )
        leg_cp_amt = (
            quantize_money(raw_leg["counterparty_amount"], currency=leg_cp_ccy or leg_ccy)
            if raw_leg.get("counterparty_amount") is not None
            else None
        )
        leg_rate = to_decimal(raw_leg["exchange_rate"]) if raw_leg.get("exchange_rate") is not None else None

        leg_tx = TransactionRecord(
            transaction_id=tx.transaction_id,
            account_id=leg_acc.account_id,
            account_display_name=leg_acc.display_name,
            currency=leg_ccy,
            transaction_type=leg_type,
            title=str(raw_leg.get("title") or tx.title),
            summary_description=str(raw_leg.get("summary_description") or tx.summary_description),
            primary_category=str(raw_leg.get("primary_category") or leg_items[0].category),
            primary_subcategory=str(raw_leg.get("primary_subcategory") or leg_items[0].subcategory),
            local_date=tx.local_date,
            local_time=tx.local_time,
            time_precision=tx.time_precision,
            local_time_range_start=tx.local_time_range_start,
            local_time_range_end=tx.local_time_range_end,
            country=tx.country,
            income_cycle=tx.income_cycle,
            items=leg_items,
            verified_total=leg_verified,
            balance_before=leg_bal_before,
            balance_after=leg_bal_after,
            local_timezone=tx.local_timezone,
            utc_offset=tx.utc_offset,
            bank_timestamp=raw_leg.get("bank_timestamp") or tx.bank_timestamp,
            bank_timezone=raw_leg.get("bank_timezone") or tx.bank_timezone,
            gps_coordinates=tx.gps_coordinates,
            location_name=tx.location_name,
            merchant=raw_leg.get("merchant") or tx.merchant,
            receipt_number=raw_leg.get("receipt_number") or tx.receipt_number,
            bank_reference=raw_leg.get("bank_reference") or tx.bank_reference,
            exchange_rate=leg_rate,
            flow_direction=leg_flow,
            counterparty_account_id=leg_cp_acc.account_id if leg_cp_acc else (str(leg_cp_id) if leg_cp_id else None),
            counterparty_account_display=leg_cp_acc.display_name if leg_cp_acc else raw_leg.get("counterparty_account_display"),
            counterparty_currency=leg_cp_ccy,
            counterparty_amount=leg_cp_amt,
            event_leg_role=leg_role,
            related_transaction_ids=list(raw_leg.get("related_transaction_ids") or tx.related_transaction_ids),
            canonical_evidence_account_id=acc.account_id,
            is_canonical=tx.is_canonical,
        )
        assign_item_ids(leg_tx.transaction_id, leg_tx.items)
        built_legs.append(leg_tx)

    total_count = 1 + len(built_legs)
    sorted_accs = sorted(all_acc_ids)
    primary_role = str(payload.get("event_leg_role") or "").strip().lower()
    if not primary_role:
        primary_role = "destination" if tx.flow_direction == "incoming" else ("fee" if tx.transaction_type == "financial_charge" else "source")
    tx.event_leg_count = total_count
    tx.event_leg_role = primary_role
    tx.event_account_ids = list(sorted_accs)
    for leg_tx in built_legs:
        leg_tx.event_leg_count = total_count
        leg_tx.event_account_ids = list(sorted_accs)
    return built_legs, open_map


def build_transaction_from_payload(
    paths: ProjectPaths,
    registry: AccountRegistry,
    payload: Dict[str, Any],
    *,
    canonical_txs: Optional[List[Dict[str, Any]]] = None,
    _pre_scanned_workbooks: Optional[Dict[str, Any]] = None,
) -> Tuple[
    TransactionRecord,
    List[Tuple[EvidenceItem, Path]],
    Optional[TransactionRecord],
    List[Dict[str, Any]],
    Dict[str, Any],
]:
    """Deterministically construct a TransactionRecord with ZERO unsafe defaults."""
    acc = registry.get_account(str(payload["account_id"]))
    if acc is None:
        raise ValueError(f"Unknown account_id: {payload['account_id']!r}")

    if not payload.get("local_date"):
        raise ValueError("Missing required 'local_date' (unknown dates are never defaulted to today).")
    local_dt = date.fromisoformat(str(payload["local_date"]))

    raw_tp = payload.get("time_precision")
    tr_start_raw = payload.get("local_time_range_start")
    tr_end_raw = payload.get("local_time_range_end")
    if raw_tp is None or str(raw_tp).strip() == "":
        if not payload.get("local_time") and (tr_start_raw or tr_end_raw):
            time_precision = "time_range"
        else:
            time_precision = "exact"
    else:
        time_precision = str(raw_tp).strip().lower()

    local_tm: Optional[time] = None
    tr_start: Optional[time] = time.fromisoformat(str(tr_start_raw)) if tr_start_raw else None
    tr_end: Optional[time] = time.fromisoformat(str(tr_end_raw)) if tr_end_raw else None
    if time_precision == "exact":
        if not payload.get("local_time"):
            raise ValueError("Missing required 'local_time' (unknown times are never defaulted to 00:00 or noon).")
        local_tm = time.fromisoformat(str(payload["local_time"]))
    elif time_precision == "time_range":
        if tr_start is None or tr_end is None:
            raise ValueError(
                "time_precision='time_range' requires both 'local_time_range_start' and 'local_time_range_end'."
            )
        if tr_start > tr_end:
            raise ValueError(
                f"Invalid local time range: start ({tr_start}) > end ({tr_end})."
            )
    elif time_precision == "date_only":
        local_tm = None
    else:
        raise ValueError(f"Unsupported time_precision: {time_precision!r}")

    local_date_range_start = (
        date.fromisoformat(str(payload["local_date_range_start"]))
        if payload.get("local_date_range_start")
        else None
    )
    local_date_range_end = (
        date.fromisoformat(str(payload["local_date_range_end"]))
        if payload.get("local_date_range_end")
        else None
    )
    posting_dt = (
        date.fromisoformat(str(payload["posting_date"]))
        if payload.get("posting_date")
        else None
    )
    local_date_uncertain = bool(payload.get("local_date_uncertain", False))
    payment_status = (
        str(payload["payment_status"]).strip().lower()
        if payload.get("payment_status")
        else ("declined" if payload.get("declined") else None)
    )
    canonical_start_date = registry.get_canonical_start_date()
    is_can = is_date_canonical(local_dt, canonical_start_date)

    if not str(payload.get("country") or "").strip():
        raise ValueError("Missing required 'country' (physical location is never guessed).")

    tx_type = str(payload["transaction_type"])
    if tx_type not in TRANSACTION_TYPES:
        raise ValueError(f"Unknown transaction_type: {tx_type!r}")

    tx_id = str(payload.get("transaction_id") or "").strip()
    if not tx_id:
        if not is_can:
            raise ValueError(
                f"Historical transaction dated {local_dt.isoformat()} precedes Canonical Accounting Start Date "
                f"{canonical_start_date.isoformat()} and must not consume a canonical numeric ID. "
                "Supply an explicit non-numeric historical transaction_id (e.g. 'H01')."
            )
        tx_id = registry.peek_next_transaction_id(canonical_txs=canonical_txs)
    else:
        tx_id = normalize_tx_id(tx_id)

    currency = str(payload.get("currency") or acc.currency).upper()
    flow = str(payload.get("flow_direction") or TRANSACTION_TYPES[tx_type]["flow"])
    if flow == "transfer":
        flow = "outgoing"

    income_cycle = str(
        payload.get("income_cycle") or registry.get_state("Current Active Income Cycle") or ""
    ).strip()
    if not income_cycle:
        raise ValueError(
            "Income cycle is unknown/uninitialized. Provide an explicit verified 'income_cycle'."
        )

    items_raw = payload.get("items") or []
    if not items_raw:
        raise ValueError("Transaction payload must contain at least one item.")

    items: List[TransactionItem] = []
    for raw_item in items_raw:
        qty = int(raw_item.get("quantity", 1))
        for _ in range(max(1, qty)):
            pre = raw_item.get("pre_tax_price")
            tax = raw_item.get("tax_amount")
            tax_rate = raw_item.get("tax_rate_percent")
            tax_mode = str(
                raw_item.get("tax_mode") or ("unknown" if tax is None and tax_rate is None else "exclusive")
            )
            disc = quantize_money(raw_item.get("discount_amount") or ZERO, currency=currency)
            svc = quantize_money(raw_item.get("service_charge_amount") or ZERO, currency=currency)

            if "final_price" in raw_item and raw_item["final_price"] is not None:
                final_p = quantize_money(raw_item["final_price"], currency=currency)
                if pre is None and tax is None and tax_mode == "inclusive" and tax_rate is not None:
                    pre_dec, tax_dec = compute_tax_inclusive_split(final_p, to_decimal(tax_rate), currency=currency)
                else:
                    pre_dec = quantize_money(pre, currency=currency) if pre is not None else final_p
                    if tax is not None:
                        tax_dec = quantize_money(tax, currency=currency)
                    elif tax_mode in ("exempt", "not_applicable"):
                        tax_dec = quantize_money(ZERO, currency=currency)
                    else:
                        tax_dec = None
            else:
                if pre is None:
                    raise ValueError(
                        f"Item '{raw_item.get('description')}' is missing both pre_tax_price and final_price."
                    )
                pre_dec = quantize_money(pre, currency=currency)
                if tax is not None:
                    tax_dec = quantize_money(tax, currency=currency)
                elif tax_rate is not None and tax_mode == "exclusive":
                    tax_dec, _ = compute_tax_exclusive(pre_dec, to_decimal(tax_rate), currency=currency)
                elif tax_mode in ("exempt", "not_applicable"):
                    tax_dec = quantize_money(ZERO, currency=currency)
                else:
                    tax_dec = None
                final_p = quantize_money(pre_dec + (tax_dec or ZERO) - disc + svc, currency=currency)

            items.append(
                TransactionItem(
                    description=str(raw_item["description"]),
                    product_key=raw_item.get("product_key"),
                    brand=raw_item.get("brand"),
                    size=raw_item.get("size"),
                    unit_quantity=(
                        to_decimal(raw_item["unit_quantity"])
                        if raw_item.get("unit_quantity") not in (None, "")
                        else None
                    ),
                    unit_of_measure=raw_item.get("unit_of_measure"),
                    barcode=raw_item.get("barcode"),
                    comparison_tier=str(raw_item.get("comparison_tier") or "exact"),
                    category=str(raw_item["category"]),
                    subcategory=str(raw_item["subcategory"]),
                    pre_tax_price=pre_dec,
                    tax_amount=tax_dec,
                    tax_rate_percent=to_decimal(tax_rate) if tax_rate is not None else None,
                    tax_mode=tax_mode,
                    discount_amount=disc,
                    service_charge_amount=svc,
                    final_price=final_p,
                    original_currency=raw_item.get("original_currency"),
                    original_amount=(
                        quantize_money(raw_item["original_amount"], currency=raw_item.get("original_currency") or currency)
                        if raw_item.get("original_amount") is not None
                        else None
                    ),
                    note=raw_item.get("note"),
                    product_group_key=raw_item.get("product_group_key"),
                    service_date=raw_item.get("service_date") or None,
                    component_type=raw_item.get("component_type") or None,
                )
            )

    # Foreign-currency deterministic allocation to actual debited account currency
    if (
        payload.get("purchase_currency")
        and str(payload["purchase_currency"]).upper() != currency
        and payload.get("bank_deduction") is not None
        and payload.get("allocate_fx_to_items", False)
        and items
    ):
        debit = quantize_money(payload["bank_deduction"], currency=currency)
        weights = [it.original_amount if it.original_amount is not None else it.final_price for it in items]
        allocated = allocate_proportional(debit, weights, currency=currency)
        for it, alloc_amt in zip(items, allocated):
            if it.original_currency is None:
                it.original_currency = str(payload["purchase_currency"]).upper()
                it.original_amount = it.final_price
            it.final_price = alloc_amt
            it.pre_tax_price = alloc_amt
            it.tax_amount = None
            it.tax_mode = "unknown"

    p_ccy_payload = str(payload.get("purchase_currency") or currency).upper()
    receipt_final_total = (
        quantize_money(payload["receipt_final_total"], currency=p_ccy_payload)
        if payload.get("receipt_final_total") is not None
        else None
    )
    bank_deduction = (
        quantize_money(payload["bank_deduction"], currency=currency)
        if payload.get("bank_deduction") is not None
        else None
    )
    if payload.get("verified_total") is not None:
        verified_total = quantize_money(payload["verified_total"], currency=currency)
    elif bank_deduction is not None:
        verified_total = bank_deduction
    elif receipt_final_total is not None and (
        not payload.get("purchase_currency")
        or str(payload["purchase_currency"]).upper() == currency
    ):
        verified_total = receipt_final_total
    else:
        verified_total = quantize_money(
            sum((i.final_price for i in items), quantize_money(ZERO, currency=currency))
            + quantize_money(payload.get("receipt_rounding_adjustment") or ZERO, currency=currency),
            currency=currency,
        )

    wb_path = paths.account_workbook(acc.relative_folder, local_dt.year)
    if payload.get("balance_before") is not None:
        bal_before = quantize_money(payload["balance_before"], currency=currency)
    else:
        latest_bal, _, _ = get_latest_account_balance(
            wb_path, income_cycle, _pre_scanned_workbooks=_pre_scanned_workbooks
        )
        if latest_bal is not None:
            bal_before = latest_bal
        else:
            prior_bal, _ = get_account_prior_year_closing_balance(
                paths, acc, local_dt.year, _pre_scanned_workbooks=_pre_scanned_workbooks
            )
            if prior_bal is not None:
                bal_before = prior_bal
            elif payload.get("opening_balance") is not None:
                bal_before = quantize_money(payload["opening_balance"], currency=currency)
            else:
                raise ValueError(
                    f"Account {acc.display_name} ({acc.account_id}) opening balance is uninitialized. "
                    "Provide explicit 'balance_before' or 'opening_balance' (never defaulted to 0.00)."
                )

    if flow == "outgoing":
        bal_after = quantize_money(bal_before - verified_total, currency=currency)
    elif flow == "incoming":
        bal_after = quantize_money(bal_before + verified_total, currency=currency)
    else:
        bal_after = bal_before

    obligations: List[ObligationRecord] = []
    for idx, ob_raw in enumerate(payload.get("obligations") or [], start=1):
        ob_id = str(ob_raw.get("obligation_id") or f"OB-{tx_id}-{idx:02d}")
        ob_type = str(ob_raw["obligation_type"])
        ob_due = str(ob_raw.get("due_date") or "").strip() or None
        raw_dh = ob_raw.get("due_date_history")
        if ob_type == "treat":
            if ob_due is not None or raw_dh:
                raise ValueError(
                    f"Treat obligation {ob_id} cannot specify a due_date or due_date_history; "
                    "treats create no repayable balance."
                )
            ob_dh = []
        elif raw_dh:
            ob_dh = [DueDateAmendmentRecord.from_dict(d) for d in raw_dh]
            prev_eff: Optional[str] = None
            for dh_rec in ob_dh:
                if dh_rec.effective_date is not None:
                    if dh_rec.effective_date < local_dt.isoformat():
                        raise ValueError(
                            f"Obligation {ob_id} due_date_history effective_date ({dh_rec.effective_date}) "
                            f"cannot precede transaction date ({local_dt.isoformat()})."
                        )
                    if prev_eff is not None and dh_rec.effective_date < prev_eff:
                        raise ValueError(
                            f"Obligation {ob_id} due_date_history effective_date ({dh_rec.effective_date}) "
                            f"must be non-decreasing (precedes {prev_eff})."
                        )
                    prev_eff = dh_rec.effective_date
            if ob_dh[-1].due_date != ob_due:
                raise ValueError(
                    f"Obligation {ob_id} due_date ({ob_due!r}) conflicts with latest "
                    f"due_date_history entry ({ob_dh[-1].due_date!r})."
                )
        elif ob_due:
            ob_dh = [DueDateAmendmentRecord(effective_date=local_dt.isoformat(), due_date=ob_due)]
        else:
            ob_dh = []
        ob_ccy = str(ob_raw.get("currency") or currency).upper()
        ob = ObligationRecord(
            obligation_id=ob_id,
            obligation_type=ob_type,
            counterparty=str(ob_raw["counterparty"]),
            currency=ob_ccy,
            original_amount=quantize_money(ob_raw["original_amount"], currency=ob_ccy),
            status=str(ob_raw.get("status") or "UNRESOLVED"),
            summary_text=str(ob_raw.get("summary_text") or ""),
            due_date=ob_due,
            due_date_history=ob_dh,
            disputed_amount=quantize_money(ob_raw.get("disputed_amount") or ZERO, currency=ob_ccy),
            disputed_item_ids=list(ob_raw.get("disputed_item_ids") or []),
            rate_history=list(ob_raw.get("rate_history") or []),
            schedule_amendments=list(ob_raw.get("schedule_amendments") or []),
            policy_terms=ob_raw.get("policy_terms") or None,
        )
        ob.refresh_status()
        obligations.append(ob)

    evidence_pairs: List[Tuple[EvidenceItem, Path]] = []
    meta_cache: Dict[Path, Dict[str, Any]] = {}
    for seq_idx, ev_raw in enumerate(payload.get("evidence_files") or [], start=1):
        src_p = paths.resolve_relative(str(ev_raw["path"]))
        ev_type = str(ev_raw.get("evidence_type") or "Receipt")
        if ev_type not in EVIDENCE_TYPES:
            raise ValueError(f"Unsupported evidence_type: {ev_type}")
        orig_name = ev_raw.get("original_filename")
        if not orig_name:
            if src_p.parent not in meta_cache:
                meta_cache[src_p.parent] = raw_module._load_raw_metadata(src_p.parent)
            cached_entry = (meta_cache[src_p.parent].get("files") or {}).get(src_p.name) or {}
            orig_name = cached_entry.get("original_filename") or src_p.name
        std_name = build_evidence_filename(
            tx_id,
            local_dt,
            local_tm,
            seq_idx,
            ev_type,
            src_p.suffix,
            time_precision=time_precision,
            local_time_range_start=tr_start,
            local_time_range_end=tr_end,
        )
        ev_item = EvidenceItem(
            evidence_type=ev_type,
            display_label=EVIDENCE_TYPES[ev_type]["display"],
            original_filename=str(orig_name),
            standardized_filename=std_name,
            source_path=paths.to_relative_posix(src_p),
            sequence=seq_idx,
            ocr_engine=ev_raw.get("ocr_engine"),
            raw_ocr_text=ev_raw.get("raw_ocr_text"),
        )
        evidence_pairs.append((ev_item, src_p))

    tx = TransactionRecord(
        transaction_id=tx_id,
        account_id=acc.account_id,
        account_display_name=acc.display_name,
        currency=currency,
        transaction_type=tx_type,
        title=str(payload.get("title") or TRANSACTION_TYPES[tx_type]["label"]),
        summary_description=str(payload.get("summary_description") or payload.get("title") or "Transaction total"),
        primary_category=str(payload.get("primary_category") or items[0].category),
        primary_subcategory=str(payload.get("primary_subcategory") or items[0].subcategory),
        local_date=local_dt,
        posting_date=posting_dt,
        local_time=local_tm,
        time_precision=time_precision,
        local_time_range_start=tr_start,
        local_time_range_end=tr_end,
        local_date_range_start=local_date_range_start,
        local_date_range_end=local_date_range_end,
        local_date_uncertain=local_date_uncertain,
        country=str(payload["country"]).strip(),
        income_cycle=income_cycle,
        items=items,
        verified_total=verified_total,
        balance_before=bal_before,
        balance_after=bal_after,
        local_timezone=payload.get("local_timezone") or None,
        utc_offset=(
            validate_utc_offset(str(payload["utc_offset"]))
            if payload.get("utc_offset")
            else None
        ),
        bank_timestamp=payload.get("bank_timestamp") or None,
        bank_timezone=payload.get("bank_timezone") or None,
        gps_coordinates=payload.get("gps_coordinates") or None,
        location_name=payload.get("location_name") or None,
        merchant=payload.get("merchant") or None,
        receipt_number=payload.get("receipt_number") or None,
        bank_reference=payload.get("bank_reference") or None,
        bank_recipient_name=payload.get("bank_recipient_name") or None,
        attribution_confirmed=bool(payload.get("attribution_confirmed", False)),
        payment_status=payment_status,
        receipt_subtotal=(
            quantize_money(payload["receipt_subtotal"])
            if payload.get("receipt_subtotal") is not None
            else None
        ),
        receipt_tax_total=(
            quantize_money(payload["receipt_tax_total"])
            if payload.get("receipt_tax_total") is not None
            else None
        ),
        receipt_final_total=receipt_final_total,
        receipt_discount_total=quantize_money(payload.get("receipt_discount_total") or ZERO),
        receipt_service_charge=quantize_money(payload.get("receipt_service_charge") or ZERO),
        receipt_rounding_adjustment=quantize_money(payload.get("receipt_rounding_adjustment") or ZERO),
        bank_deduction=bank_deduction,
        tip_amount=quantize_money(payload["tip_amount"]) if payload.get("tip_amount") is not None else None,
        pending_hold_id=payload.get("pending_hold_id") or None,
        pending_hold_final_capture=bool(payload.get("pending_hold_final_capture", True)),
        late_capture_flag=bool(payload.get("late_capture_flag", False)),
        purchase_currency=str(payload["purchase_currency"]).upper() if payload.get("purchase_currency") else None,
        purchase_amount=(
            quantize_money(payload["purchase_amount"])
            if payload.get("purchase_amount") is not None
            else None
        ),
        exchange_rate=(
            to_decimal(payload["exchange_rate"]) if payload.get("exchange_rate") is not None else None
        ),
        quoted_exchange_rate=(
            to_decimal(payload["quoted_exchange_rate"])
            if payload.get("quoted_exchange_rate") is not None
            else None
        ),
        fee_breakdown_status=payload.get("fee_breakdown_status") or None,
        fx_difference_amount=(
            quantize_money(payload["fx_difference_amount"])
            if payload.get("fx_difference_amount") is not None
            else None
        ),
        fx_difference_currency=(
            str(payload["fx_difference_currency"]).upper()
            if payload.get("fx_difference_currency")
            else None
        ),
        excess_refund_reason=payload.get("excess_refund_reason") or None,
        excess_refund_classification=payload.get("excess_refund_classification") or None,
        refund_allocations=list(payload.get("refund_allocations") or []),
        instruction_reference=payload.get("instruction_reference") or None,
        cross_date_sweep=bool(payload.get("cross_date_sweep", False)),
        cancellation_policy=payload.get("cancellation_policy") or None,
        gift_card_cost_basis=(
            quantize_money(payload["gift_card_cost_basis"])
            if payload.get("gift_card_cost_basis") is not None
            else None
        ),
        gift_card_face_value=(
            quantize_money(payload["gift_card_face_value"])
            if payload.get("gift_card_face_value") is not None
            else None
        ),
        shared_split_details=dict(payload["shared_split_details"]) if payload.get("shared_split_details") else None,
        flow_direction=flow,
        related_transaction_ids=list(payload.get("related_transaction_ids") or []),
        obligations=obligations,
        evidence=[ev for ev, _ in evidence_pairs],
        ocr_verification=dict(payload.get("ocr_verification") or {}),
        is_canonical=is_can,
    )
    assign_item_ids(tx.transaction_id, tx.items)
    evidence_pairs = reconcile_evidence_filenames(tx, evidence_pairs)

    cp_tx: Optional[TransactionRecord] = None
    cp_opening: Optional[Decimal] = None
    additional_legs: List[TransactionRecord] = []
    additional_opening_balances: Dict[str, Decimal] = {}
    if payload.get("additional_legs"):
        if payload.get("counterparty_account_id"):
            # Primary leg may record its destination counterparty reference for FX contribution!
            dest_ref_acc = registry.get_account(str(payload["counterparty_account_id"]))
            tx.counterparty_account_id = dest_ref_acc.account_id if dest_ref_acc else str(payload["counterparty_account_id"])
            tx.counterparty_account_display = dest_ref_acc.display_name if dest_ref_acc else payload.get("counterparty_account_display")
            tx.counterparty_currency = (
                str(payload["counterparty_currency"]).upper()
                if payload.get("counterparty_currency")
                else (dest_ref_acc.currency if dest_ref_acc else None)
            )
            if payload.get("counterparty_amount") is not None:
                tx.counterparty_amount = quantize_money(payload["counterparty_amount"])
        additional_legs, additional_opening_balances = _build_additional_legs_from_payload(
            paths,
            registry,
            payload,
            tx,
            acc,
            _pre_scanned_workbooks=_pre_scanned_workbooks,
        )
    elif payload.get("counterparty_account_id"):
        cp_tx, cp_opening = _build_counterparty_tx_from_payload(
            paths,
            registry,
            payload,
            tx,
            acc,
            _pre_scanned_workbooks=_pre_scanned_workbooks,
        )

    settlement_targets = list(payload.get("settlement_targets") or [])
    opts = {
        "opening_balance": (
            quantize_money(payload["opening_balance"])
            if payload.get("opening_balance") is not None
            else None
        ),
        "counterparty_opening_balance": (
            quantize_money(payload["counterparty_opening_balance"])
            if payload.get("counterparty_opening_balance") is not None
            else cp_opening
        ),
        "additional_legs": additional_legs,
        "additional_opening_balances": additional_opening_balances,
        "start_new_income_cycle": bool(payload.get("start_new_income_cycle", False)),
        "previous_income_cycle": payload.get("previous_income_cycle"),
    }
    return tx, evidence_pairs, cp_tx, settlement_targets, opts


def _tx_and_context_to_payload(
    paths: ProjectPaths,
    tx: TransactionRecord,
    source_files: List[Tuple[EvidenceItem, Path]],
    *,
    cp_tx: Optional[TransactionRecord] = None,
    additional_legs: Optional[List[TransactionRecord]] = None,
    settlement_targets: Optional[List[Dict[str, Any]]] = None,
    opening_balance: Optional[Decimal] = None,
    counterparty_opening_balance: Optional[Decimal] = None,
    additional_opening_balances: Optional[Dict[str, Decimal]] = None,
    start_new_income_cycle: bool = False,
    previous_income_cycle: Optional[str] = None,
) -> Dict[str, Any]:
    """Serialize a full interactive transaction context into the exact canonical payload schema."""
    payload: Dict[str, Any] = {
        "account_id": tx.account_id,
        "transaction_id": tx.transaction_id,
        "transaction_type": tx.transaction_type,
        "flow_direction": tx.flow_direction,
        "title": tx.title,
        "summary_description": tx.summary_description,
        "primary_category": tx.primary_category,
        "primary_subcategory": tx.primary_subcategory,
        "currency": tx.currency,
        "local_date": tx.local_date.isoformat(),
        "local_time": tx.observed_time_iso(),
        **(
            {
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
            }
            if tx.time_precision != "exact"
            else {}
        ),
        **(
            {"local_date_range_start": tx.local_date_range_start.isoformat()}
            if tx.local_date_range_start is not None
            else {}
        ),
        **(
            {"local_date_range_end": tx.local_date_range_end.isoformat()}
            if tx.local_date_range_end is not None
            else {}
        ),
        **({"local_date_uncertain": True} if tx.local_date_uncertain else {}),
        **({"payment_status": tx.payment_status} if tx.payment_status else {}),
        "local_timezone": tx.local_timezone,
        "utc_offset": tx.utc_offset,
        "bank_timestamp": tx.bank_timestamp,
        "bank_timezone": tx.bank_timezone,
        "country": tx.country,
        "gps_coordinates": tx.gps_coordinates,
        "location_name": tx.location_name,
        "merchant": tx.merchant,
        "receipt_number": tx.receipt_number,
        "bank_reference": tx.bank_reference,
        **({"bank_recipient_name": tx.bank_recipient_name} if tx.bank_recipient_name else {}),
        **({"attribution_confirmed": True} if tx.attribution_confirmed else {}),
        "income_cycle": tx.income_cycle,
        "start_new_income_cycle": bool(start_new_income_cycle),
        "previous_income_cycle": previous_income_cycle,
        "receipt_subtotal": money_str(tx.receipt_subtotal) if tx.receipt_subtotal is not None else None,
        "receipt_tax_total": money_str(tx.receipt_tax_total) if tx.receipt_tax_total is not None else None,
        "receipt_final_total": money_str(tx.receipt_final_total) if tx.receipt_final_total is not None else None,
        "receipt_discount_total": money_str(tx.receipt_discount_total),
        "receipt_service_charge": money_str(tx.receipt_service_charge),
        "receipt_rounding_adjustment": money_str(tx.receipt_rounding_adjustment),
        "bank_deduction": money_str(tx.bank_deduction) if tx.bank_deduction is not None else None,
        "verified_total": money_str(tx.verified_total),
        "balance_before": money_str(tx.balance_before),
        "balance_after": money_str(tx.balance_after),
        "opening_balance": money_str(opening_balance) if opening_balance is not None else None,
        "purchase_currency": tx.purchase_currency,
        "purchase_amount": money_str(tx.purchase_amount) if tx.purchase_amount is not None else None,
        "exchange_rate": str(tx.exchange_rate) if tx.exchange_rate is not None else None,
        "related_transaction_ids": list(tx.related_transaction_ids),
        "items": [it.to_dict() for it in tx.items],
        "obligations": [ob.to_dict() for ob in tx.obligations],
        "settlement_targets": list(settlement_targets or []),
        "evidence_files": [
            {
                "path": paths.to_relative_posix(p),
                "evidence_type": ev.evidence_type,
                "original_filename": ev.original_filename,
                "standardized_filename": ev.standardized_filename,
                "ocr_engine": ev.ocr_engine,
                "raw_ocr_text": ev.raw_ocr_text,
            }
            for ev, p in source_files
        ],
        "ocr_verification": dict(tx.ocr_verification),
    }
    if cp_tx is not None:
        payload["counterparty_account_id"] = cp_tx.account_id
        payload["counterparty_amount"] = money_str(cp_tx.verified_total)
        payload["counterparty_balance_before"] = money_str(cp_tx.balance_before)
        payload["counterparty_opening_balance"] = (
            money_str(counterparty_opening_balance) if counterparty_opening_balance is not None else None
        )
        payload["counterparty_flow_direction"] = cp_tx.flow_direction
    if additional_legs:
        if tx.event_leg_role:
            payload["event_leg_role"] = tx.event_leg_role
        if tx.counterparty_account_id:
            payload["counterparty_account_id"] = tx.counterparty_account_id
            payload["counterparty_currency"] = tx.counterparty_currency
            payload["counterparty_amount"] = money_str(tx.counterparty_amount) if tx.counterparty_amount is not None else None
        add_open = additional_opening_balances or {}
        payload["additional_legs"] = [
            {
                "account_id": leg.account_id,
                "transaction_type": leg.transaction_type,
                "flow_direction": leg.flow_direction,
                "role": leg.event_leg_role,
                "currency": leg.currency,
                "title": leg.title,
                "summary_description": leg.summary_description,
                "primary_category": leg.primary_category,
                "primary_subcategory": leg.primary_subcategory,
                "verified_total": money_str(leg.verified_total),
                "balance_before": money_str(leg.balance_before),
                "opening_balance": money_str(add_open[leg.account_id]) if leg.account_id in add_open and add_open[leg.account_id] is not None else None,
                "exchange_rate": str(leg.exchange_rate) if leg.exchange_rate is not None else None,
                "counterparty_account_id": leg.counterparty_account_id,
                "counterparty_currency": leg.counterparty_currency,
                "counterparty_amount": money_str(leg.counterparty_amount) if leg.counterparty_amount is not None else None,
                "items": [it.to_dict() for it in leg.items],
            }
            for leg in additional_legs
        ]
    return payload


# =============================================================================
# Interactive CLI Helpers (Full Manual Support — Audit Round 2 Section 2)
# =============================================================================


def _select_account_interactive(
    registry: AccountRegistry,
    prompt_title: str = "Select Account",
    include_closed: bool = False,
    *,
    exclude_account_id: Optional[str] = None,
    filter_fn: Optional[Callable[[AccountRecord], bool]] = None,
) -> Optional[AccountRecord]:
    accounts = registry.list_accounts(include_closed=include_closed)
    if exclude_account_id:
        accounts = [a for a in accounts if a.account_id.upper() != exclude_account_id.strip().upper()]
    if filter_fn is not None:
        accounts = [a for a in accounts if filter_fn(a)]
    if not accounts:
        print(f"\nNo matching accounts available for: {prompt_title}")
        return None
    print(f"\n{prompt_title}:")
    for idx, acc in enumerate(accounts, start=1):
        print(
            f"  [{idx}] {acc.account_id} | {acc.display_name} ({acc.currency}, {acc.account_type}) [{acc.status}]"
        )
    print("  [0] Cancel")
    choice = _prompt_menu_choice(len(accounts))
    return None if choice == 0 else accounts[choice - 1]


def _select_category_interactive(catalog: CategoryCatalog) -> Tuple[str, str]:
    cats = catalog.list_categories()
    print("\nSelect Category:")
    for idx, c in enumerate(cats, start=1):
        tag = " [Provisional]" if c.provisional else ""
        print(f"  [{idx}] {c.name}{tag}")
    c_idx = _prompt_menu_choice(len(cats), allow_zero=False)
    cat = cats[c_idx - 1]
    print(f"\nSelect Subcategory under '{cat.name}':")
    for idx, s in enumerate(cat.subcategories, start=1):
        print(f"  [{idx}] {s.name} — {s.description[:72]}")
    s_idx = _prompt_menu_choice(len(cat.subcategories), allow_zero=False)
    return cat.name, cat.subcategories[s_idx - 1].name


def _prompt_open_obligations_settlement_interactive(
    paths: ProjectPaths,
    registry: AccountRegistry,
    *,
    allowed_types: Optional[set[str]] = None,
    currency_filter: Optional[str] = None,
    is_forfeiture: bool = False,
    prompt_heading: str = "Select Unresolved Obligation(s) to Settle",
) -> Tuple[List[Dict[str, Any]], List[str], Dict[str, Any]]:
    """Present unresolved obligations in a numbered menu, supporting partial & multiple simultaneous settlements."""
    open_obs = find_all_obligations(paths, registry, only_open=True)
    filtered = []
    for item in open_obs:
        ob = item["obligation"]
        if allowed_types and ob.obligation_type not in allowed_types:
            continue
        if currency_filter and ob.currency.upper() != currency_filter.upper():
            continue
        filtered.append(item)

    if not filtered:
        print(f"\nNo open matching obligations found for: {prompt_heading}")
        return [], [], {}

    print(f"\n{prompt_heading}:")
    for idx, item in enumerate(filtered, start=1):
        ob = item["obligation"]
        print(
            f"  [{idx}] Tx {item['transaction_id']} ({item['year']}) | {ob.obligation_id} | "
            f"{ob.counterparty} [{ob.obligation_type}] | Remaining: {ob.remaining_amount:.2f} {ob.currency} "
            f"| Status: {ob.status}"
        )
    print("  [0] None / Skip")

    raw_sel = input("Select obligation number(s) (e.g. 1 or 1,2 for simultaneous settlements, or 0): ").strip()
    if not raw_sel or raw_sel == "0":
        return [], [], {}

    selected_indices: List[int] = []
    for tok in raw_sel.split(","):
        tok = tok.strip()
        if tok.isdigit():
            n = int(tok)
            if 1 <= n <= len(filtered) and (n - 1) not in selected_indices:
                selected_indices.append(n - 1)

    targets: List[Dict[str, Any]] = []
    related_txs: List[str] = []
    workflow_details: Dict[str, Any] = {}
    for idx in selected_indices:
        item = filtered[idx]
        ob = item["obligation"]
        if ob.obligation_type == "customer_prepayment" and not is_forfeiture:
            source_tx = item.get("source_transaction")
            policy_default = ob.policy_terms or getattr(source_tx, "cancellation_policy", None) or ""
            policy = _prompt(
                f"Owner-confirmed cancellation policy for {ob.obligation_id}",
                default=policy_default,
                required=True,
            )
            earned = _prompt_money(
                f"Prepayment amount earned under that policy ({ob.currency}, max {ob.remaining_amount:.2f})",
                default="0.00",
                required=True,
                min_value=ZERO,
                max_value=ob.remaining_amount,
                currency=ob.currency,
            ) or ZERO
            max_return = quantize_money(ob.remaining_amount - earned, currency=ob.currency)
            returned = _prompt_money(
                f"Prepayment cash returned ({ob.currency}, max {max_return:.2f})",
                default=f"{max_return:.2f}",
                required=True,
                min_value=ZERO,
                max_value=max_return,
                currency=ob.currency,
            ) or ZERO
            calc = compute_prepayment_cancellation(
                ob.remaining_amount,
                earned,
                returned,
                cancellation_policy=policy,
                currency=ob.currency,
            )
            workflow_details["cancellation_policy"] = calc["cancellation_policy"]
            if returned > ZERO:
                targets.append(
                    {
                        "original_tx_id": item["transaction_id"],
                        "obligation_id": ob.obligation_id,
                        "amount": str(returned),
                        "event_type": "settlement",
                        "note": f"Returned customer prepayment under policy: {policy}",
                    }
                )
            if earned > ZERO:
                targets.append(
                    {
                        "original_tx_id": item["transaction_id"],
                        "obligation_id": ob.obligation_id,
                        "amount": str(earned),
                        "event_type": "deposit_applied",
                        "note": f"Earned under owner-confirmed cancellation policy: {policy}",
                    }
                )
            if item["transaction_id"] not in related_txs:
                related_txs.append(item["transaction_id"])
            continue
        action_word = "forfeiture" if is_forfeiture else "settlement"
        amt = _prompt_money(
            f"Verified {action_word} amount for {ob.obligation_id} ({ob.counterparty}, max {ob.remaining_amount:.2f} {ob.currency})",
            default=str(ob.remaining_amount),
            required=True,
            min_value=Decimal("0.01"),
            max_value=ob.remaining_amount,
            currency=ob.currency,
        )
        assert amt is not None
        note = _prompt(f"Note for {ob.obligation_id} (optional)", "")
        targets.append(
            {
                "original_tx_id": item["transaction_id"],
                "obligation_id": ob.obligation_id,
                "amount": str(amt),
                "is_forfeiture": is_forfeiture,
                "is_write_off": False,
                "note": note,
            }
        )
        if ob.obligation_type == "installment_payable" and not is_forfeiture:
            if _prompt_yes_no(
                f"Is this an early payoff for {ob.obligation_id} with a separately confirmed unearned-interest waiver?",
                default=False,
            ):
                accrued = _prompt_money(
                    f"Accrued interest due in cash ({ob.currency}, 0 if none)",
                    default="0.00",
                    required=True,
                    min_value=ZERO,
                    currency=ob.currency,
                ) or ZERO
                unearned = _prompt_money(
                    f"Unearned forecast interest confirmed waived ({ob.currency}, 0 if none)",
                    default="0.00",
                    required=True,
                    min_value=ZERO,
                    currency=ob.currency,
                ) or ZERO
                payoff = compute_early_payoff_waiver(amt, accrued, unearned, currency=ob.currency)
                workflow_details["accrued_interest"] = quantize_money(
                    workflow_details.get("accrued_interest", ZERO) + accrued,
                    currency=ob.currency,
                )
                if quantize_money(unearned, currency=ob.currency) > ZERO:
                    targets.append(
                        {
                            "original_tx_id": item["transaction_id"],
                            "obligation_id": ob.obligation_id,
                            "amount": "0.00",
                            "event_type": "waiver",
                            "unearned_forecast_interest": payoff["unearned_forecast_interest_waived"],
                            "note": "Owner-confirmed early payoff waiver",
                        }
                    )
        if item["transaction_id"] not in related_txs:
            related_txs.append(item["transaction_id"])

    return targets, related_txs, workflow_details


def _prompt_select_original_purchase_for_refund(
    paths: ProjectPaths,
    account: AccountRecord,
    *,
    registry: Optional[AccountRegistry] = None,
    canonical_start_date: Optional[date] = None,
) -> Tuple[Optional[TransactionRecord], List[TransactionItem]]:
    """Present prior canonical purchases across `account` (and all other active & closed accounts
    when `registry` is supplied — Scenarios 021, 050) in a numbered menu for full/partial refunds.
    """
    prior_txs: List[TransactionRecord] = []
    if registry is not None:
        all_accs = registry.list_accounts(include_closed=True)
        scan_accs = [account] + [a for a in all_accs if a.account_id != account.account_id]
    else:
        scan_accs = [account]
    discovered_wbs, missing_wbs = discover_account_workbooks(paths, scan_accs)
    if missing_wbs:
        raise CanonicalIntegrityError(
            f"Cannot load prior purchases for refund on {account.display_name}: " + "; ".join(missing_wbs),
            errors=missing_wbs,
        )
    for wb_acc, _, _, wb_path in discovered_wbs:
        wb_rel = paths.to_relative_posix(wb_path)
        try:
            txs, _ = parse_canonical_workbook(
                wb_path, wb_acc, project_root=paths.root, canonical_start_date=canonical_start_date
            )
        except Exception as exc:
            raise CanonicalIntegrityError(
                f"Cannot load prior purchases for refund on {account.display_name}: "
                f"canonical workbook '{wb_rel}' is unreadable/corrupted ({type(exc).__name__}: {exc})."
            ) from exc
        for t in txs:
            if t.flow_direction == "outgoing" and t.transaction_type in {
                "purchase",
                "shared_payment_i_paid",
                "shared_payment_treat",
                "subscription_individual",
                "subscription_shared",
                "gift_physical_given",
            }:
                prior_txs.append(t)

    if not prior_txs:
        print("\nNo prior canonical purchases found on this account to link.")
        return None, []

    print("\nSelect Original Purchase Being Refunded:")
    for idx, t in enumerate(prior_txs, start=1):
        print(
            f"  [{idx}] Tx {t.transaction_id} | {t.local_date.isoformat()} | {t.title} "
            f"| {t.verified_total:.2f} {t.currency} ({len(t.items)} item(s))"
        )
    print("  [0] None / Do not link")
    choice = _prompt_menu_choice(len(prior_txs))
    if choice == 0:
        return None, []

    orig_tx = prior_txs[choice - 1]
    selected_items: List[TransactionItem] = []
    if orig_tx.items:
        print(f"\nItems in Original Purchase Tx {orig_tx.transaction_id}:")
        for idx, it in enumerate(orig_tx.items, start=1):
            print(f"  [{idx}] {it.item_id} | {it.description} | {it.final_price:.2f} {orig_tx.currency}")
        raw_sel = input("Select refunded item number(s) (e.g. 1 or 1,2, or Enter for entire order): ").strip()
        if raw_sel:
            for tok in raw_sel.split(","):
                tok = tok.strip()
                if tok.isdigit():
                    n = int(tok)
                    if 1 <= n <= len(orig_tx.items):
                        selected_items.append(orig_tx.items[n - 1])
        else:
            selected_items = list(orig_tx.items)
    return orig_tx, selected_items


def _prompt_attach_manual_evidence(
    paths: ProjectPaths, account: AccountRecord
) -> List[Tuple[EvidenceItem, Path]]:
    """Allow attaching relevant raw evidence file(s) from Z-Raw during manual entry."""
    raw_dir = paths.account_raw_dir(account.relative_folder)
    if not raw_dir.exists():
        return []
    candidates = sorted(
        p
        for p in raw_dir.iterdir()
        if p.is_file() and not p.name.startswith(".") and p.suffix.lower() in SUPPORTED_RAW_EXTENSIONS
    )
    if not candidates:
        return []
    if not _prompt_yes_no(f"Attach relevant evidence file(s) from {account.display_name}/Z-Raw/?", default=False):
        return []

    print(f"\nAvailable files in {account.display_name}/Z-Raw/:")
    for idx, fp in enumerate(candidates, start=1):
        print(f"  [{idx}] {fp.name}")
    raw_sel = input("Select file number(s) to attach (e.g. 1 or 1,2, or 0 to cancel): ").strip()
    if not raw_sel or raw_sel == "0":
        return []

    meta = raw_module._load_raw_metadata(raw_dir)
    attached: List[Tuple[EvidenceItem, Path]] = []
    for tok in raw_sel.split(","):
        tok = tok.strip()
        if not tok.isdigit():
            continue
        n = int(tok)
        if not (1 <= n <= len(candidates)):
            continue
        fp = candidates[n - 1]
        print(f"Select Evidence Type for '{fp.name}':")
        for m_idx, ev_key in enumerate(EVIDENCE_MENU_ORDER[:7], start=1):
            print(f"  [{m_idx}] {EVIDENCE_TYPES[ev_key]['display']}")
        et_idx = _prompt_menu_choice(7, allow_zero=False)
        ev_type = EVIDENCE_MENU_ORDER[et_idx - 1]
        cached = meta.get("files", {}).get(fp.name) or {}
        orig_name = cached.get("original_filename") or fp.name
        attached.append(
            (
                EvidenceItem(
                    evidence_type=ev_type,
                    display_label=EVIDENCE_TYPES[ev_type]["display"],
                    original_filename=orig_name,
                    standardized_filename=fp.name,
                    source_path=paths.to_relative_posix(fp),
                    sequence=len(attached) + 1,
                ),
                fp,
            )
        )
    return attached


def _display_stage6_items(
    tx: TransactionRecord,
    cp_tx: Optional[TransactionRecord] = None,
    additional_legs: Optional[List[TransactionRecord]] = None,
) -> None:
    print("\n" + "-" * 68)
    subtotal = ZERO
    tax_tot = ZERO
    has_unknown_tax = False
    final_tot = ZERO
    for idx, it in enumerate(tx.items, start=1):
        print(f"[{idx}] {it.description}")
        print(f"    Category:    {it.category}")
        print(f"    Subcategory: {it.subcategory}")
        if it.original_currency and it.original_amount is not None:
            print(f"    Original FX: {quantize_money(it.original_amount):.2f} {it.original_currency}")
        if it.pre_tax_price is not None:
            print(f"    Item Price:  {quantize_money(it.pre_tax_price):.2f} {tx.currency}")
            subtotal += quantize_money(it.pre_tax_price)
        else:
            print("    Item Price:  Unknown")
        if it.tax_amount is not None:
            print(f"    Tax:         {quantize_money(it.tax_amount):.2f} {tx.currency} ({it.tax_mode})")
            tax_tot += quantize_money(it.tax_amount)
        else:
            has_unknown_tax = True
            print("    Tax:         Unknown")
        print(f"    Final Price: {quantize_money(it.final_price):.2f} {tx.currency}\n")
        final_tot += quantize_money(it.final_price)

    print(f"Calculated Subtotal : {subtotal:10.2f} {tx.currency}")
    print(f"Calculated Tax      : {tax_tot:10.2f} {tx.currency}" + (" (+ unknown item tax)" if has_unknown_tax else ""))
    print(f"Calculated Total    : {final_tot:10.2f} {tx.currency}")
    if tx.receipt_subtotal is not None:
        print(f"Receipt Subtotal    : {quantize_money(tx.receipt_subtotal):10.2f} {tx.purchase_currency or tx.currency}")
    if tx.receipt_tax_total is not None:
        print(f"Receipt Tax Total   : {quantize_money(tx.receipt_tax_total):10.2f} {tx.purchase_currency or tx.currency}")
    if tx.receipt_final_total is not None:
        print(f"Receipt Final Total : {quantize_money(tx.receipt_final_total):10.2f} {tx.purchase_currency or tx.currency}")
    if tx.bank_deduction is not None:
        print(f"Bank Deduction      : {quantize_money(tx.bank_deduction):10.2f} {tx.currency}")
    print(f"Verified Account Amt: {quantize_money(tx.verified_total):10.2f} {tx.currency}")
    if cp_tx is not None:
        print(
            f"Counterparty Leg    : {cp_tx.account_display_name} ({cp_tx.flow_direction}) "
            f"{quantize_money(cp_tx.verified_total):.2f} {cp_tx.currency}"
        )
    for leg in (additional_legs or []):
        print(
            f"Additional Leg      : {leg.account_display_name} [{leg.event_leg_role}] ({leg.flow_direction}) "
            f"{quantize_money(leg.verified_total):.2f} {leg.currency}"
        )
    if tx.gps_coordinates or tx.location_name:
        print(f"Location            : GPS={tx.gps_coordinates or 'N/A'} | Name={tx.location_name or 'N/A'}")
    if tx.local_timezone or tx.utc_offset or tx.bank_timezone:
        print(
            f"Timezones           : Local={tx.local_timezone or 'N/A'} ({tx.utc_offset or 'N/A'}) "
            f"| Bank={tx.bank_timestamp or 'N/A'} ({tx.bank_timezone or 'N/A'})"
        )
    print("-" * 68)


def _interactive_corrections_stage7(
    tx: TransactionRecord,
    catalog: CategoryCatalog,
    cp_tx: Optional[TransactionRecord] = None,
) -> None:
    print("\nCorrection Scope:")
    print("  [1] Correct Individual or Multiple Items (Batch supported, e.g. 2,3)")
    print("  [2] Correct Transaction-Level Fields (Merchant, Date, Time, Timezones, Location/GPS, Totals)")
    print("  [0] Back")
    scope = _prompt_menu_choice(2)
    if scope == 0:
        return

    if scope == 2:
        tx.title = _prompt("Title", tx.title, required=True)
        tx.summary_description = _prompt("Summary Description", tx.summary_description, required=True)
        tx.merchant = _prompt("Merchant", tx.merchant or "") or None
        tx.local_date = _prompt_date_required("Local Date (YYYY-MM-DD)", tx.local_date)
        tx.local_time, tx.time_precision, tx.local_time_range_start, tx.local_time_range_end = (
            _prompt_time_or_precision(
                "Local Time (HH:MM:SS, range HH:MM-HH:MM, or 'unknown')",
                tx.local_time,
                default_precision=tx.time_precision,
                default_range_start=tx.local_time_range_start,
                default_range_end=tx.local_time_range_end,
            )
        )
        tx.local_timezone = _prompt("Local Timezone (e.g. UTC, America/New_York)", tx.local_timezone or "") or None
        auto_off = _derive_utc_offset_from_tz(tx.local_timezone, tx.local_date, tx.local_time) or tx.utc_offset
        tx.utc_offset = _prompt_utc_offset("Local UTC Offset (e.g. +00:00, -05:00)", auto_off or "")
        tx.bank_timestamp = _prompt("Original Bank Timestamp (optional)", tx.bank_timestamp or "") or None
        tx.bank_timezone = _prompt("Original Bank Timezone (optional)", tx.bank_timezone or "") or None
        tx.country = _prompt("Physical Country", tx.country, required=True)
        tx.gps_coordinates = _prompt("GPS Coordinates (optional)", tx.gps_coordinates or "") or None
        tx.location_name = _prompt("Location Name (optional)", tx.location_name or "") or None
        tx.receipt_final_total = _prompt_money(
            "Independent Receipt Final Total (leave blank if N/A)",
            str(tx.receipt_final_total) if tx.receipt_final_total is not None else "",
        )
        tx.bank_deduction = _prompt_money(
            "Independent Bank Deduction (leave blank if N/A)",
            str(tx.bank_deduction) if tx.bank_deduction is not None else "",
        )
        vt = _prompt_money("Verified Account Movement Total", str(tx.verified_total), required=True)
        assert vt is not None
        tx.verified_total = vt
        if tx.flow_direction == "outgoing":
            tx.balance_after = quantize_money(tx.balance_before - tx.verified_total)
        elif tx.flow_direction == "incoming":
            tx.balance_after = quantize_money(tx.balance_before + tx.verified_total)
        if cp_tx is not None:
            cp_tx.local_date = tx.local_date
            cp_tx.local_time = tx.local_time
            cp_tx.time_precision = tx.time_precision
            cp_tx.local_time_range_start = tx.local_time_range_start
            cp_tx.local_time_range_end = tx.local_time_range_end
            cp_tx.local_timezone = tx.local_timezone
            cp_tx.utc_offset = tx.utc_offset
            cp_tx.country = tx.country
            cp_tx.gps_coordinates = tx.gps_coordinates
            cp_tx.location_name = tx.location_name
            cp_tx.title = tx.title
        return

    raw_sel = input("Select items to correct (e.g. 1 or 2,3): ").strip()
    indices: List[int] = []
    for part in raw_sel.split(","):
        part = part.strip()
        if part.isdigit():
            n = int(part)
            if 1 <= n <= len(tx.items):
                indices.append(n - 1)
    if not indices:
        print("No valid items selected.")
        return

    print(
        "\nSelect information to correct:\n"
        "[1] Product Name\n"
        "[2] Category\n"
        "[3] Subcategory\n"
        "[4] Item Price\n"
        "[5] Tax Rate\n"
        "[6] Tax Amount / Status\n"
        "[7] Quantity\n"
        "[8] Remove Item\n"
        "[9] Add Item\n"
        "[0] Back"
    )
    field_choice = _prompt_menu_choice(9)
    if field_choice == 0:
        return
    if field_choice == 1:
        new_name = _prompt("New Product Name (include brand & size if known)", required=True)
        for i in indices:
            tx.items[i].description = new_name
    elif field_choice in (2, 3):
        cat, sub = _select_category_interactive(catalog)
        for i in indices:
            tx.items[i].category = cat
            tx.items[i].subcategory = sub
    elif field_choice == 4:
        new_p = _prompt_money("New Pre-Tax Item Price", required=True)
        assert new_p is not None
        for i in indices:
            tx.items[i].pre_tax_price = new_p
            tx.items[i].final_price = quantize_money(
                new_p + (tx.items[i].tax_amount or ZERO) - tx.items[i].discount_amount + tx.items[i].service_charge_amount
            )
    elif field_choice == 5:
        rate = _prompt_decimal("Tax Rate % (e.g. 6 or 15)", required=True, min_value=ZERO)
        assert rate is not None
        for i in indices:
            base = tx.items[i].pre_tax_price or tx.items[i].final_price
            tax_amt, _ = compute_tax_exclusive(base, rate)
            tx.items[i].tax_rate_percent = rate
            tx.items[i].tax_amount = tax_amt
            tx.items[i].tax_mode = "exclusive"
            tx.items[i].final_price = quantize_money(
                base + tax_amt - tx.items[i].discount_amount + tx.items[i].service_charge_amount
            )
    elif field_choice == 6:
        new_t, new_mode = _prompt_tax_status(tx.items[indices[0]].description)
        for i in indices:
            tx.items[i].tax_amount = new_t
            tx.items[i].tax_mode = new_mode
            base = tx.items[i].pre_tax_price or ZERO
            tx.items[i].final_price = quantize_money(
                base + (new_t or ZERO) - tx.items[i].discount_amount + tx.items[i].service_charge_amount
            )
    elif field_choice == 7:
        qty = _prompt_int("Total identical units for selected item", "1", required=True, min_value=1)
        assert qty is not None
        target = tx.items[indices[0]]
        if qty > 1:
            for _ in range(qty - 1):
                tx.items.insert(indices[0] + 1, TransactionItem.from_dict(target.to_dict()))
    elif field_choice == 8:
        for i in sorted(set(indices), reverse=True):
            if len(tx.items) > 1:
                tx.items.pop(i)
    elif field_choice == 9:
        desc = _prompt("Product Description", required=True)
        cat, sub = _select_category_interactive(catalog)
        pre = _prompt_money("Pre-tax Item Price", required=True)
        assert pre is not None
        tax_v, tax_m = _prompt_tax_status(desc)
        tx.items.append(
            TransactionItem(
                description=desc,
                category=cat,
                subcategory=sub,
                pre_tax_price=pre,
                tax_amount=tax_v,
                tax_mode=tax_m,
                final_price=quantize_money(pre + (tax_v or ZERO)),
            )
        )
    assign_item_ids(tx.transaction_id, tx.items)


def _interactive_approve_and_commit_prepared(
    paths: ProjectPaths,
    registry: AccountRegistry,
    catalog: CategoryCatalog,
    tx: TransactionRecord,
    source_files: List[Tuple[EvidenceItem, Path]],
    preview: Dict[str, Any],
    *,
    cp_tx: Optional[TransactionRecord] = None,
    additional_legs: Optional[List[TransactionRecord]] = None,
    settlement_targets: Optional[List[Dict[str, Any]]] = None,
    opening_balance: Optional[Decimal] = None,
    counterparty_opening_balance: Optional[Decimal] = None,
    additional_opening_balances: Optional[Dict[str, Decimal]] = None,
    start_new_income_cycle: bool = False,
    previous_income_cycle: Optional[str] = None,
) -> Optional[Dict[str, Any]]:
    """Shared interactive complete-binding owner approval + atomic commit + Stage 10 deletion."""
    canonical_op, ev_hashes = build_canonical_approval_document(
        paths,
        tx,
        source_files,
        counterparty_tx=cp_tx,
        additional_legs=additional_legs,
        settlement_targets=settlement_targets,
        opening_balance_if_uninitialized=opening_balance,
        counterparty_opening_balance=counterparty_opening_balance,
        additional_opening_balances=additional_opening_balances,
        start_new_income_cycle=start_new_income_cycle,
        previous_income_cycle=previous_income_cycle,
    )
    state_snap = capture_canonical_state_snapshot(
        paths,
        registry,
        tx,
        counterparty_tx=cp_tx,
        additional_legs=additional_legs,
        settlement_targets=settlement_targets,
    )
    full_payload = _tx_and_context_to_payload(
        paths,
        tx,
        source_files,
        cp_tx=cp_tx,
        additional_legs=additional_legs,
        settlement_targets=settlement_targets,
        opening_balance=opening_balance,
        counterparty_opening_balance=counterparty_opening_balance,
        additional_opening_balances=additional_opening_balances,
        start_new_income_cycle=start_new_income_cycle,
        previous_income_cycle=previous_income_cycle,
    )
    proposal = create_commit_proposal(
        paths,
        payload=full_payload,
        preview=preview,
        prepared_by="manual",
        canonical_operation=canonical_op,
        evidence_hashes=ev_hashes,
        state_snapshot=state_snap,
    )
    code = proposal["payload_sha256"][:8].upper()
    print(f"\nTo approve committing Tx {tx.transaction_id}, type exactly: APPROVE {code}")
    conf = input("> ").strip()
    try:
        appr = record_owner_commit_approval(
            paths,
            proposal["proposal_id"],
            owner_confirmation_text=conf,
            interactive_confirmed=True,
        )
    except PermissionError as exc:
        print(f"Commit NOT approved: {exc}")
        cleanup_proposal_and_approval(paths, proposal_id=proposal["proposal_id"])
        return None

    result = commit_transaction(
        paths=paths,
        registry=registry,
        catalog=catalog,
        tx=tx,
        source_evidence_files=source_files,
        commit_approval_id=appr["approval_id"],
        counterparty_tx=cp_tx,
        additional_legs=additional_legs,
        settlement_targets=settlement_targets,
        opening_balance_if_uninitialized=opening_balance,
        counterparty_opening_balance=counterparty_opening_balance,
        additional_opening_balances=additional_opening_balances,
        start_new_income_cycle=start_new_income_cycle,
        previous_income_cycle=previous_income_cycle,
        operator_mode="manual",
    )
    cleanup_proposal_and_approval(paths, proposal_id=proposal["proposal_id"], approval_id=appr["approval_id"])
    print(f"\nTransaction {result['transaction_id']} committed and synchronized cleanly!")

    # Stage 10 Final Evidence Inspection & Centralized Journaled 13-Step Raw Evidence Deletion
    if result.get("html_proof") and source_files:
        html_abs = paths.resolve_relative(result["html_proof"])
        html_sha = str(result["html_proof_sha256"])
        print(f"\nOpening completed standalone HTML proof for personal inspection: {result['html_proof']}")
        _open_file_in_viewer(html_abs)
        del_code = html_sha[:8].upper()
        print(
            f"If the HTML proof is complete and you approve deleting the verified original raw file(s), "
            f"type exactly: DELETE {del_code} (or press Enter to retain raw files for later review):"
        )
        del_conf = input("> ").strip()
        if del_conf:
            raw_hashes = {
                paths.to_relative_posix(p): sha256_file(p)
                for _, p in source_files
                if p.exists()
            }
            try:
                del_appr = record_owner_deletion_approval(
                    paths,
                    transaction_id=result["transaction_id"],
                    account_id=tx.account_id,
                    html_proof_relative_path=result["html_proof"],
                    html_proof_sha256=html_sha,
                    raw_file_hashes=raw_hashes,
                    owner_confirmation_text=del_conf,
                    interactive_confirmed=True,
                )
                del_res = delete_approved_raw_evidence(
                    paths,
                    registry,
                    transaction_id=result["transaction_id"],
                    account_id=tx.account_id,
                    approval_id=del_appr["approval_id"],
                )
                cleanup_proposal_and_approval(paths, approval_id=del_appr["approval_id"])
                result["deleted_raw_files"] = del_res["deleted_raw_files"]
                print(f"Verified & deleted raw files: {del_res['deleted_raw_files']}")
            except Exception as exc:
                print(f"Raw files RETAINED in Z-Raw ({exc}).")
        else:
            print("Raw files retained in Z-Raw. You may clean them up later via [7] Review & Clean Up Retained Raw Evidence.")

    return result


def _preview_built_tx(
    paths: ProjectPaths,
    registry: AccountRegistry,
    catalog: CategoryCatalog,
    tx: TransactionRecord,
    ev_pairs: List[Tuple[EvidenceItem, Path]],
    cp_tx: Optional[TransactionRecord],
    settlements: List[Dict[str, Any]],
    opts: Dict[str, Any],
    *,
    canonical_scan: Optional[Dict[str, Any]] = None,
) -> Dict[str, Any]:
    return build_accounting_preview(
        paths,
        registry,
        catalog,
        tx,
        source_evidence_files=ev_pairs,
        opening_balance_if_uninitialized=opts["opening_balance"],
        counterparty_tx=cp_tx,
        counterparty_opening_balance=opts["counterparty_opening_balance"],
        additional_legs=opts.get("additional_legs") or None,
        additional_opening_balances=opts.get("additional_opening_balances") or None,
        settlement_targets=settlements,
        start_new_income_cycle=opts["start_new_income_cycle"],
        previous_income_cycle=opts["previous_income_cycle"],
        _canonical_scan=canonical_scan,
    )


def _make_simple_item(
    description: str,
    category: str,
    subcategory: str,
    amount: Decimal,
    *,
    tax_mode: str = "not_applicable",
    note: Optional[str] = None,
) -> Dict[str, Any]:
    item: Dict[str, Any] = {
        "description": description,
        "category": category,
        "subcategory": subcategory,
        "pre_tax_price": str(amount),
        "tax_amount": "0.00",
        "tax_mode": tax_mode,
        "final_price": str(amount),
    }
    if note is not None:
        item["note"] = note
    return item


_SETTLEMENT_BRANCH_SPECS: Dict[str, Dict[str, Any]] = {
    "shared_payment_reimbursement": {
        "allowed_types": {"receivable_shared", "subscription_shared"},
        "heading": "Select Unresolved Shared Payment / Subscription Obligation(s) Being Reimbursed",
        "amt_label": "Total Reimbursement Received",
        "category": "Shared Payments",
        "subcategory": "Reimbursement",
        "is_forfeiture": False,
    },
    "shared_payment_repayment_paid": {
        "allowed_types": {"payable_shared", "advance_held", "deposit_repayable", "customer_prepayment"},
        "heading": "Select Unresolved Obligation(s) You Owe a Friend",
        "amt_label": "Total Repayment Paid",
        "category": "Shared Payments",
        "subcategory": "Settlement",
        "is_forfeiture": False,
    },
    "loan_repayment_received": {
        "allowed_types": {"loan_receivable"},
        "heading": "Select Outstanding Lent Loan(s) Being Repaid",
        "amt_label": "Loan Repayment Amount Received",
        "category": "Loans",
        "subcategory": "Repayment",
        "is_forfeiture": False,
    },
    "loan_repayment_paid": {
        "allowed_types": {"loan_payable", "installment_payable"},
        "heading": "Select Outstanding Borrowed Loan(s) You Are Repaying",
        "amt_label": "Loan Repayment Amount Paid",
        "category": "Loans",
        "subcategory": "Repayment",
        "is_forfeiture": False,
    },
    "deposit_returned": {
        "allowed_types": None,  # Resolved dynamically by flow_override
        "heading": "Select Refundable Deposit Obligation(s) Being Returned",
        "amt_label": "Deposit Amount Returned",
        "category": "Refundable Deposits",
        "subcategory": "Deposit Returned",
        "is_forfeiture": False,
    },
    "deposit_forfeited": {
        "allowed_types": {"deposit_recoverable"},
        "heading": "Select Recoverable Deposit Obligation(s) Being Forfeited",
        "amt_label": "Forfeited Deposit Amount",
        "category": "Refundable Deposits",
        "subcategory": "Deposit Forfeited",
        "is_forfeiture": True,
    },
    "money_in_transit_received": {
        "allowed_types": {"money_in_transit"},
        "heading": "Select Open Money-in-Transit Obligation(s) Arriving",
        "amt_label": "Verified Amount Arrived in Owned Account",
        "category": "Transfers",
        "subcategory": "Money in Transit",
        "is_forfeiture": False,
    },
}

_OBLIGATION_BRANCH_SPECS: Dict[str, Dict[str, str]] = {
    "shared_payment_advance_received": {
        "party_prompt": "Friend's Name (who paid in advance)",
        "amt_label": "Advance Amount Received",
        "desc_fmt": "Advance received from {party}",
        "category": "Shared Payments",
        "subcategory": "Advance",
        "obligation_type": "advance_held",
    },
    "loan_lent": {
        "party_prompt": "Borrower's Name",
        "amt_label": "Loan Principal Lent",
        "desc_fmt": "Loan lent to {party}",
        "category": "Loans",
        "subcategory": "Lent",
        "obligation_type": "loan_receivable",
    },
    "loan_borrowed": {
        "party_prompt": "Lender's Name",
        "amt_label": "Loan Principal Borrowed",
        "desc_fmt": "Loan borrowed from {party}",
        "category": "Loans",
        "subcategory": "Borrowed",
        "obligation_type": "loan_payable",
    },
    "deposit_paid": {
        "party_prompt": "Deposit Holder / Counterparty Name",
        "amt_label": "Refundable Deposit Paid",
        "desc_fmt": "Refundable deposit paid to {party}",
        "category": "Refundable Deposits",
        "subcategory": "Deposit Paid",
        "obligation_type": "deposit_recoverable",
    },
    "deposit_received": {
        "party_prompt": "Payer / Counterparty Name (whose deposit you hold)",
        "amt_label": "Refundable Deposit Received",
        "desc_fmt": "Refundable deposit received from {party}",
        "category": "Refundable Deposits",
        "subcategory": "Deposit Received",
        "obligation_type": "deposit_repayable",
    },
    "money_in_transit_sent": {
        "party_prompt": "Intermediary Account / Holder Label (mixed-use account excluded from owner balances)",
        "amt_label": "Owner's Verified Amount Deposited in Transit",
        "desc_fmt": "Owner funds in transit via {party}",
        "category": "Transfers",
        "subcategory": "Money in Transit",
        "obligation_type": "money_in_transit",
    },
}


def _select_transaction_type_interactive(
    registry: AccountRegistry,
) -> Optional[Tuple[str, Optional[str], bool, Optional[str]]]:
    """Stage 4 interactive transaction classification menu."""
    print("\nStage 4 — Transaction Classification:")
    print("  [1] Outgoing (Purchase, Shared Payment, Subscription, Loan Lent, Loan Repayment Paid, Deposit Paid, Gift, Fee)")
    print("  [2] Incoming (Allowance, Salary, Gift, Reimbursement, Advance, Loan Borrowed/Repaid, Deposit Received/Returned, Refund)")
    print("  [3] Transfer / Cash Movement / Currency Exchange (Internal Transfer, ATM Withdrawal, Cash Deposit, Currency Exchange)")
    print("  [4] Non-Monetary (Friend Paid on My Behalf, Physical Gift Received, Refundable Deposit Forfeited)")
    print("  [0] Cancel")
    dir_choice = _prompt_menu_choice(4)
    if dir_choice == 0:
        return None

    start_new_cycle = False
    prev_cycle = registry.get_state("Current Active Income Cycle") or None
    flow_override: Optional[str] = None

    if dir_choice == 2:
        inc_menu = [
            ("Regular Allowance", "income_regular_allowance"),
            ("Additional Allowance", "income_additional_allowance"),
            ("Salary", "income_salary"),
            ("Monetary Gift Received", "gift_monetary_received"),
            ("Reimbursement Received", "shared_payment_reimbursement"),
            ("Advance Payment Received (Friend Paid Me in Advance)", "shared_payment_advance_received"),
            ("Loan Borrowed", "loan_borrowed"),
            ("Loan Repayment Received", "loan_repayment_received"),
            ("Refundable Deposit Received (Held)", "deposit_received"),
            ("Refundable Deposit Returned (To Me)", "deposit_returned"),
            ("Full Refund Received", "refund_full"),
            ("Partial Refund Received", "refund_partial"),
            ("Money in Transit Received (Arrived from Intermediary)", "money_in_transit_received"),
        ]
        print("\nClassify Incoming Payment:")
        for idx, (lbl, _) in enumerate(inc_menu, start=1):
            print(f"  [{idx}] {lbl}")
        tx_type = inc_menu[_prompt_menu_choice(len(inc_menu), allow_zero=False) - 1][1]
        if tx_type == "income_regular_allowance":
            print("\nDoes this payment begin a new income cycle?\n  [1] Yes\n  [2] No")
            if _prompt_menu_choice(2, allow_zero=False) == 1:
                start_new_cycle = True
    elif dir_choice == 3:
        print(
            "  [1] Internal Transfer\n"
            "  [2] Cash Withdrawal (ATM)\n"
            "  [3] Cash Deposit\n"
            "  [4] Currency Exchange\n"
            "  [5] Multi-Leg Event (Multi-Source Reload / Split Transfer)\n"
            "  [6] Money in Transit Sent (Deposit via Unowned/Mixed-Use Intermediary)"
        )
        tr_map = {
            1: "internal_transfer",
            2: "cash_withdrawal",
            3: "cash_deposit",
            4: "currency_exchange",
            5: "multi_leg_transfer",
            6: "money_in_transit_sent",
        }
        tx_type = tr_map[_prompt_menu_choice(6, allow_zero=False)]
    elif dir_choice == 4:
        print(
            "  [1] Friend Paid on My Behalf\n"
            "  [2] Physical Gift Received\n"
            "  [3] Refundable Deposit Forfeited\n"
            "  [4] Pending Refund (Expected — Not Yet Posted)"
        )
        nm_map = {
            1: "shared_payment_friend_paid",
            2: "gift_physical_received",
            3: "deposit_forfeited",
            4: "refund_pending",
        }
        tx_type = nm_map[_prompt_menu_choice(4, allow_zero=False)]
    else:
        out_types = [
            ("Purchase", "purchase"),
            ("Shared Payment (Choose Mode)", "shared_payment_menu"),
            ("Individual Subscription", "subscription_individual"),
            ("Shared Subscription", "subscription_shared"),
            ("Loan Lent", "loan_lent"),
            ("Loan Repayment Paid (I Repaid Lender)", "loan_repayment_paid"),
            ("Refundable Deposit Paid", "deposit_paid"),
            ("Refundable Deposit Returned (To Counterparty)", "deposit_returned_outgoing"),
            ("Monetary Gift Given", "gift_monetary_given"),
            ("Physical Gift Purchased", "gift_physical_given"),
            ("Financial Charge / Fee", "financial_charge"),
        ]
        for idx, (lbl, _) in enumerate(out_types, start=1):
            print(f"  [{idx}] {lbl}")
        chosen = out_types[_prompt_menu_choice(len(out_types), allow_zero=False) - 1][1]
        if chosen == "deposit_returned_outgoing":
            tx_type = "deposit_returned"
            flow_override = "outgoing"
        elif chosen == "shared_payment_menu":
            print("\nShared Payment Mode:")
            print("  [1] I paid for myself only")
            print("  [2] I treated a friend (no repayment expected)")
            print("  [3] I paid for a friend expecting reimbursement")
            print("  [4] A friend paid me in advance")
            print("  [5] A friend paid on my behalf (non-monetary; I owe friend)")
            print("  [6] I repaid a friend who paid on my behalf")
            sp_map = {
                1: "purchase",
                2: "shared_payment_treat",
                3: "shared_payment_i_paid",
                4: "shared_payment_advance_received",
                5: "shared_payment_friend_paid",
                6: "shared_payment_repayment_paid",
            }
            tx_type = sp_map[_prompt_menu_choice(6, allow_zero=False)]
        elif chosen == "purchase":
            print("\nShared payment check for this purchase:")
            print("  [1] I paid for myself only")
            print("  [2] I treated a friend (no repayment expected)")
            print("  [3] I paid for a friend expecting reimbursement")
            print("  [4] A friend paid me in advance")
            print("  [5] A friend paid on my behalf")
            sp_choice = _prompt_menu_choice(5, allow_zero=False, default=1)
            tx_type = {
                1: "purchase",
                2: "shared_payment_treat",
                3: "shared_payment_i_paid",
                4: "shared_payment_advance_received",
                5: "shared_payment_friend_paid",
            }[sp_choice]
        else:
            tx_type = chosen

    return tx_type, flow_override, start_new_cycle, prev_cycle


def _collect_transfer_branch_interactive(
    paths: ProjectPaths,
    registry: AccountRegistry,
    acc: AccountRecord,
    tx_type: str,
    local_dt: date,
    cycle_title: str,
) -> Optional[Dict[str, Any]]:
    """Branch A: Internal transfers, ATM withdrawals, cash deposits, and currency exchanges."""
    separate_fee_subcat = "Bank Fees"
    if tx_type == "cash_withdrawal":
        if acc.account_type == "Physical Cash":
            print("ERROR: Cash withdrawal source account must be a Bank/E-Wallet, not Physical Cash.")
            return None
        cp_acc = _select_account_interactive(
            registry,
            f"Select Destination Physical Cash Account ({acc.currency})",
            exclude_account_id=acc.account_id,
            filter_fn=lambda a: a.account_type == "Physical Cash" and a.currency.upper() == acc.currency.upper(),
        )
        fee_prompt_label = "Separate ATM Fee amount (0 or blank if none)"
    elif tx_type == "cash_deposit":
        if acc.account_type != "Physical Cash":
            print("ERROR: Cash deposit source account must be a Physical Cash account.")
            return None
        cp_acc = _select_account_interactive(
            registry,
            f"Select Destination Bank/E-Wallet Account ({acc.currency})",
            exclude_account_id=acc.account_id,
            filter_fn=lambda a: a.account_type != "Physical Cash" and a.currency.upper() == acc.currency.upper(),
        )
        fee_prompt_label = "Separate Cash Deposit Fee amount (0 or blank if none)"
    elif tx_type == "currency_exchange":
        cp_acc = _select_account_interactive(
            registry,
            f"Select Destination Currency Account (currency != {acc.currency})",
            exclude_account_id=acc.account_id,
            filter_fn=lambda a: a.currency.upper() != acc.currency.upper(),
        )
        separate_fee_subcat = "Conversion Fees"
        fee_prompt_label = f"Separate Conversion Fee in {acc.currency} (0 or blank if none)"
    else:
        cp_acc = _select_account_interactive(
            registry,
            f"Select Destination Account ({acc.currency})",
            exclude_account_id=acc.account_id,
            filter_fn=lambda a: a.currency.upper() == acc.currency.upper(),
        )
        fee_prompt_label = f"Separate Transfer Fee in {acc.currency} (0 or blank if none)"

    if cp_acc is None:
        return None

    amt_deducted = _prompt_money(
        f"Amount Deducted from {acc.display_name} ({acc.currency})",
        required=True,
        min_value=Decimal("0.01"),
    )
    assert amt_deducted is not None
    exchange_rate: Optional[Decimal] = None
    if tx_type == "currency_exchange":
        amt_received = _prompt_money(
            f"Amount Received in {cp_acc.display_name} ({cp_acc.currency})",
            required=True,
            min_value=Decimal("0.01"),
        )
        assert amt_received is not None
        inferred_rate = (amt_received / amt_deducted).quantize(Decimal("0.000001")) if amt_deducted > ZERO else Decimal("1")
        exchange_rate = _prompt_decimal(
            f"Verified Exchange Rate ({cp_acc.currency} per 1 {acc.currency})",
            default=str(inferred_rate),
            required=True,
            min_value=Decimal("0.000001"),
        )
    else:
        amt_received = _prompt_money(
            f"Amount Received in {cp_acc.display_name} ({cp_acc.currency})",
            default=f"{amt_deducted:.2f}",
            required=True,
            min_value=Decimal("0.01"),
        )
        assert amt_received is not None

    separate_fee_amount = ZERO
    separate_fee_desc = ""
    fee_val = _prompt_money(fee_prompt_label, "0.00", min_value=ZERO)
    if fee_val is not None and fee_val > ZERO:
        separate_fee_amount = fee_val
        default_fee_desc = (
            f"ATM Fee for withdrawal from {acc.display_name}"
            if tx_type == "cash_withdrawal"
            else (
                f"Conversion Fee ({acc.currency} -> {cp_acc.currency})"
                if tx_type == "currency_exchange"
                else f"Transfer Fee ({acc.display_name} -> {cp_acc.display_name})"
            )
        )
        separate_fee_desc = _prompt("Fee Description", default=default_fee_desc, required=True)

    cp_opening: Optional[Decimal] = None
    cp_wb = paths.account_workbook(cp_acc.relative_folder, local_dt.year)
    cp_latest, _, _ = get_latest_account_balance(cp_wb, cycle_title)
    if cp_latest is None:
        cp_prior, _ = get_account_prior_year_closing_balance(paths, cp_acc, local_dt.year)
        if cp_prior is None:
            cp_opening = _prompt_money(
                f"Destination account {cp_acc.display_name} is uninitialized — enter Verified Opening Balance ({cp_acc.currency})",
                required=True,
            )

    desc_line = (
        f"Convert {amt_deducted:.2f} {acc.currency} to {amt_received:.2f} {cp_acc.currency} @ {exchange_rate}"
        if tx_type == "currency_exchange"
        else f"{TRANSACTION_TYPES[tx_type]['label']}: {acc.display_name} -> {cp_acc.display_name}"
    )
    return {
        "cp_acc": cp_acc,
        "cp_amount_val": amt_received,
        "cp_opening": cp_opening,
        "exchange_rate": exchange_rate,
        "separate_fee_amount": separate_fee_amount,
        "separate_fee_desc": separate_fee_desc,
        "separate_fee_subcat": separate_fee_subcat,
        "items_payload": [
            _make_simple_item(desc_line, "Transfers", TRANSACTION_TYPES[tx_type]["default_subcategory"], amt_deducted)
        ],
        "verified_total": amt_deducted,
    }


def _collect_shared_subscription_interactive(
    paths: ProjectPaths,
    registry: AccountRegistry,
    catalog: CategoryCatalog,
    acc: AccountRecord,
    title: str,
) -> Dict[str, Any]:
    svc_name = _prompt("Shared Subscription Service & Billing Period", default=title, required=True)
    cat, sub = _select_category_interactive(catalog)
    my_share = _prompt_money(f"My Personal Share ({acc.currency})", required=True, min_value=ZERO)
    assert my_share is not None
    items_payload = [_make_simple_item(f"{svc_name} (My Share)", cat, sub, my_share, tax_mode="exempt")]
    obligations_payload: List[Dict[str, Any]] = []
    settlement_targets: List[Dict[str, Any]] = []
    related_tx_ids: List[str] = []
    total_others = ZERO

    print("\nAdd Shared Subscription Participants:")
    while True:
        p_name = _prompt("Participant Name", required=True)
        p_share = _prompt_money(f"{p_name}'s Share ({acc.currency})", required=True, min_value=ZERO)
        assert p_share is not None
        total_others = quantize_money(total_others + p_share)
        print(f"Payment status for {p_name}:")
        print("  [1] Unpaid — expecting full reimbursement later")
        print("  [2] Paid in advance (apply existing open advance obligation)")
        print("  [3] Partial contribution already received (track remaining outstanding)")
        p_mode = _prompt_menu_choice(3, allow_zero=False)
        if p_mode == 1:
            rem_owed = p_share
        elif p_mode == 2:
            adv_targets, adv_rel, _ = _prompt_open_obligations_settlement_interactive(
                paths,
                registry,
                allowed_types={"advance_held"},
                currency_filter=acc.currency,
                prompt_heading=f"Select Open Advance Held for {p_name}",
            )
            settlement_targets.extend(adv_targets)
            for r_id in adv_rel:
                if r_id not in related_tx_ids:
                    related_tx_ids.append(r_id)
            adv_used = sum((quantize_money(t["amount"]) for t in adv_targets), ZERO)
            rem_owed = quantize_money(p_share - adv_used)
        else:
            contrib_paid = _prompt_money(
                f"Contribution already received from {p_name} ({acc.currency})",
                "0.00",
                required=True,
                min_value=ZERO,
            )
            assert contrib_paid is not None
            rem_owed = max(ZERO, quantize_money(p_share - contrib_paid))
        if rem_owed > ZERO:
            obligations_payload.append(
                {
                    "obligation_type": "subscription_shared",
                    "counterparty": p_name,
                    "currency": acc.currency,
                    "original_amount": str(rem_owed),
                }
            )
        items_payload.append(
            _make_simple_item(f"{svc_name} ({p_name}'s Share)", "Shared Payments", "Advance", p_share, tax_mode="exempt")
        )
        if not _prompt_yes_no("Add another participant?", default=False):
            break
    return {
        "items_payload": items_payload,
        "obligations_payload": obligations_payload,
        "settlement_targets": settlement_targets,
        "related_tx_ids": related_tx_ids,
        "verified_total": quantize_money(my_share + total_others),
    }


def _collect_refund_branch_interactive(
    paths: ProjectPaths,
    registry: AccountRegistry,
    acc: AccountRecord,
    tx_type: str,
    summary_desc: str,
    *,
    canonical_start_date: Optional[date] = None,
) -> Dict[str, Any]:
    orig_purchase, refunded_items = _prompt_select_original_purchase_for_refund(
        paths, acc, registry=registry, canonical_start_date=canonical_start_date
    )
    related_tx_ids: List[str] = [orig_purchase.transaction_id] if orig_purchase is not None else []
    obligations_payload: List[Dict[str, Any]] = []
    settlement_targets: List[Dict[str, Any]] = []

    if tx_type == "refund_pending":
        subcat = "Pending Refund"
    elif tx_type == "refund_full":
        subcat = "Full Refund"
    else:
        subcat = "Partial Refund"

    items_payload: List[Dict[str, Any]] = []
    if refunded_items:
        for it in refunded_items:
            r_amt = _prompt_money(
                f"Verified {'expected ' if tx_type == 'refund_pending' else ''}refund amount for {it.item_id} '{it.description}' ({acc.currency})",
                default=f"{it.final_price:.2f}",
                required=True,
                min_value=Decimal("0.01"),
            )
            assert r_amt is not None
            prefix = "Pending refund" if tx_type == "refund_pending" else "Refund"
            items_payload.append(
                _make_simple_item(
                    f"{prefix} for {it.item_id}: {it.description}",
                    "Refunds",
                    subcat,
                    r_amt,
                    note=f"Original Tx {orig_purchase.transaction_id} item {it.item_id}" if orig_purchase else None,
                )
            )
        verified_total = sum((quantize_money(x["final_price"]) for x in items_payload), ZERO)
    else:
        r_amt = _prompt_money(
            f"{'Expected ' if tx_type == 'refund_pending' else ''}Refund Amount ({acc.currency})",
            required=True,
            min_value=Decimal("0.01"),
        )
        assert r_amt is not None
        items_payload = [_make_simple_item(summary_desc, "Refunds", subcat, r_amt)]
        verified_total = r_amt

    if tx_type == "refund_pending":
        default_party = (orig_purchase.merchant if orig_purchase and orig_purchase.merchant else None)
        party = _prompt("Merchant / Refund Issuer", default=default_party, required=True)
        obligations_payload.append(
            {
                "obligation_type": "refund_pending",
                "counterparty": party,
                "currency": acc.currency,
                "original_amount": str(verified_total),
            }
        )
    else:
        open_pending = [
            o for o in find_all_obligations(paths, registry, only_open=True)
            if o["obligation"].obligation_type == "refund_pending"
            and o["obligation"].currency.upper() == acc.currency.upper()
        ]
        if open_pending:
            settle_tgts, settle_rel, _ = _prompt_open_obligations_settlement_interactive(
                paths,
                registry,
                allowed_types={"refund_pending"},
                currency_filter=acc.currency,
                prompt_heading="Settle Open Pending Refund Obligation",
            )
            settlement_targets.extend(settle_tgts)
            for rid in settle_rel:
                if rid not in related_tx_ids:
                    related_tx_ids.append(rid)

    return {
        "items_payload": items_payload,
        "related_tx_ids": related_tx_ids,
        "obligations_payload": obligations_payload,
        "settlement_targets": settlement_targets,
        "verified_total": verified_total,
    }


def _collect_purchase_branch_interactive(
    catalog: CategoryCatalog,
    acc: AccountRecord,
    tx_type: str,
    ocr_proposal: Optional[Dict[str, Any]],
) -> Dict[str, Any]:
    """Branch C: Purchases, Income, Subscriptions, Gifts, Fees, Shared Purchases & FX Purchases."""
    ocr_rec_ccy = (ocr_proposal.get("receipt_currency") or "").upper() if ocr_proposal else ""
    is_fx_default = bool(ocr_rec_ccy and ocr_rec_ccy != acc.currency.upper())
    is_fx = (
        _prompt_yes_no(
            f"Was this purchase in a foreign currency (different from {acc.currency})?",
            default=is_fx_default,
        )
        if tx_type in ("purchase", "shared_payment_i_paid", "shared_payment_treat", "subscription_individual", "gift_physical_given")
        else False
    )

    purchase_currency: Optional[str] = None
    purchase_amount: Optional[Decimal] = None
    exchange_rate: Optional[Decimal] = None
    allocate_fx = False
    item_currency = acc.currency
    if is_fx:
        purchase_currency = _prompt(
            "Original Receipt / Purchase Currency (e.g. USD, EUR, JPY)",
            default=ocr_rec_ccy or None,
            required=True,
        ).upper()
        item_currency = purchase_currency
        exchange_rate = _prompt_decimal(
            f"Verified Exchange Rate ({acc.currency} per 1 {purchase_currency}, leave blank if unknown)",
            "",
            min_value=Decimal("0.000001"),
        )
        allocate_fx = True

    items_payload: List[Dict[str, Any]] = []
    ocr_items = list(ocr_proposal.get("expanded_items") or []) if ocr_proposal else []
    if ocr_items:
        print(f"\nStage 5 — Classify {len(ocr_items)} OCR-extracted item(s):")
        rec_tax_total_ocr = ocr_proposal.get("receipt_tax_total")
        allocated_taxes: List[Optional[Decimal]] = [None] * len(ocr_items)
        if rec_tax_total_ocr is not None and quantize_money(rec_tax_total_ocr, currency=item_currency) > ZERO:
            weights = [quantize_money(x["unit_price"], currency=item_currency) for x in ocr_items]
            allocated_taxes = list(
                allocate_proportional(quantize_money(rec_tax_total_ocr, currency=item_currency), weights, currency=item_currency)
            )
        elif rec_tax_total_ocr is not None and quantize_money(rec_tax_total_ocr, currency=item_currency) == ZERO:
            allocated_taxes = [ZERO] * len(ocr_items)

        for idx, raw_it in enumerate(ocr_items):
            print(
                f"\nExtracted Item [{idx + 1}/{len(ocr_items)}]: {raw_it['description']} "
                f"({raw_it['unit_price']} {item_currency})"
            )
            cat, sub = _select_category_interactive(catalog)
            base_p = quantize_money(raw_it["unit_price"], currency=item_currency)
            tax_amt = allocated_taxes[idx]
            tax_mode = raw_it.get("tax_mode") or ("unknown" if tax_amt is None else "exclusive")
            if tax_mode == "inclusive" and tax_amt is not None:
                pre_p, final_p = quantize_money(base_p - tax_amt, currency=item_currency), base_p
            else:
                pre_p, final_p = base_p, quantize_money(base_p + (tax_amt or ZERO), currency=item_currency)
            item_dict: Dict[str, Any] = {
                "description": raw_it["description"],
                "category": cat,
                "subcategory": sub,
                "pre_tax_price": str(pre_p),
                "tax_amount": str(tax_amt) if tax_amt is not None else None,
                "tax_rate_percent": str(raw_it["tax_rate_percent"]) if raw_it.get("tax_rate_percent") is not None else None,
                "tax_mode": tax_mode,
                "final_price": str(final_p),
            }
            if is_fx:
                item_dict["original_currency"] = purchase_currency
                item_dict["original_amount"] = str(final_p)
            items_payload.append(item_dict)
    else:
        print(f"\nEnter Items manually in {item_currency} (each physical item gets its own 3-row record):")
        while True:
            desc = _prompt("Product / Item Description (brand & size if known)", required=True)
            cat, sub = _select_category_interactive(catalog)
            pre = _prompt_money(f"Pre-tax Item Price ({item_currency})", required=True, currency=item_currency)
            assert pre is not None
            tax_amt, tax_mode = _prompt_tax_status(desc, currency=item_currency)
            qty = _prompt_int("Quantity of identical units", "1", required=True, min_value=1)
            assert qty is not None
            final_p = quantize_money(pre + (tax_amt or ZERO), currency=item_currency)
            item_dict = {
                "description": desc,
                "category": cat,
                "subcategory": sub,
                "pre_tax_price": str(pre),
                "tax_amount": str(tax_amt) if tax_amt is not None else None,
                "tax_mode": tax_mode,
                "final_price": str(final_p),
                "quantity": max(1, qty),
            }
            if is_fx:
                item_dict["original_currency"] = purchase_currency
                item_dict["original_amount"] = str(final_p)
            items_payload.append(item_dict)
            if not _prompt_yes_no("Add another item?", default=False):
                break

    def _ocr_def(key: str) -> str:
        return str(ocr_proposal[key]) if (ocr_proposal and ocr_proposal.get(key) is not None) else ""

    rec_sub = _prompt_money(
        f"Independent Receipt Subtotal ({item_currency}, leave blank if N/A)",
        default=_ocr_def("receipt_subtotal"),
        currency=item_currency,
    )
    rec_tax = _prompt_money(
        f"Independent Receipt Tax Total ({item_currency}, leave blank if N/A)",
        default=_ocr_def("receipt_tax_total"),
        currency=item_currency,
    )
    rec_tot = _prompt_money(
        f"Independent Receipt Final Total ({item_currency}, leave blank if N/A)",
        default=_ocr_def("receipt_final_total"),
        currency=item_currency,
    )
    bank_ded = _prompt_money(
        f"Independent Bank Deduction ({acc.currency}, required for FX purchase; blank if N/A/Non-Monetary)",
        default=_ocr_def("bank_deduction"),
        required=is_fx,
        currency=acc.currency,
    )

    if is_fx:
        fx_item_sum = sum(
            (quantize_money(x["final_price"], currency=item_currency) * int(x.get("quantity", 1)) for x in items_payload),
            ZERO,
        )
        purchase_amount = rec_tot if rec_tot is not None else fx_item_sum
        if rec_tot is None:
            rec_tot = purchase_amount
        verified_total = bank_ded if bank_ded is not None else _prompt_money(
            f"Verified Account Movement ({acc.currency})", required=True, currency=acc.currency
        )
        assert verified_total is not None
    else:
        verified_def = str(bank_ded) if bank_ded is not None else (str(rec_tot) if rec_tot is not None else None)
        verified_total = _prompt_money(
            f"Verified Account Movement ({acc.currency})", default=verified_def, required=True, currency=acc.currency
        )
        assert verified_total is not None

    obligations_payload: List[Dict[str, Any]] = []
    shared_split_details: Optional[Dict[str, Any]] = None
    if tx_type == "shared_payment_treat":
        friend = _prompt("Friend's Name (whom you treated)", required=True)
        t_amt = _prompt_money(
            f"Treated Amount ({acc.currency})", default=str(verified_total), required=True, min_value=ZERO, currency=acc.currency
        )
        assert t_amt is not None
        obligations_payload.append(
            {"obligation_type": "treat", "counterparty": friend, "currency": acc.currency, "original_amount": str(t_amt), "status": "TREAT"}
        )
    elif tx_type == "shared_payment_i_paid":
        split_mode = 1
        friend_or_split_mode = _prompt(
            "Friend's Name (who owes reimbursement), or enter @weighted / @multi-payer for a detailed split",
            required=True,
        ).strip()
        if friend_or_split_mode.casefold() == "@weighted":
            split_mode = 2
        elif friend_or_split_mode.casefold() == "@multi-payer":
            split_mode = 3
        else:
            friend = friend_or_split_mode
            while True:
                f_amt = _prompt_money(
                    f"Verified Amount {friend} Owes ({acc.currency})", required=True, min_value=Decimal("0.01")
                , currency=acc.currency
                )
                assert f_amt is not None
                obligations_payload.append(
                    {
                        "obligation_type": "receivable_shared",
                        "counterparty": friend,
                        "currency": acc.currency,
                        "original_amount": str(f_amt),
                    }
                )
                if not _prompt_yes_no("Add another friend expecting reimbursement?", default=False):
                    break
                friend = _prompt(
                    "Friend's Name (who owes reimbursement), or enter @weighted / @multi-payer for a detailed split",
                    required=True,
                ).strip()
                if friend.casefold() in {"@weighted", "@multi-payer"}:
                    raise ValueError("Choose a detailed split mode before entering direct reimbursement amounts.")
        if split_mode == 2:
            participant_count = _prompt_int(
                "Number of participants, including you", default="2", required=True, min_value=2, max_value=30
            )
            assert participant_count is not None
            participant_names = ["Me"]
            while len(participant_names) < participant_count:
                name = _prompt("Participant name", required=True).strip()
                if not name:
                    print("Participant name cannot be blank.")
                    continue
                if name.casefold() in {existing.casefold() for existing in participant_names}:
                    print("Participant names must be unique. 'Me' is reserved for the ledger owner.")
                    continue
                participant_names.append(name)
            split_items: List[Dict[str, Any]] = []
            for idx, item in enumerate(items_payload, start=1):
                item_amount = quantize_money(
                    quantize_money(item["final_price"], currency=acc.currency)
                    * int(item.get("quantity", 1) or 1),
                    currency=acc.currency,
                )
                weights: Dict[str, Decimal] = {}
                print(f"\nWeights for item {idx}, {item.get('description') or f'Item {idx}'} ({item_amount} {acc.currency})")
                for name in participant_names:
                    weights[name] = _prompt_decimal(
                        f"Item {idx} — {name}'s share weight (0 if this participant owes none)",
                        default="1",
                        required=True,
                        min_value=ZERO,
                    ) or ZERO
                split_items.append(
                    {
                        "description": item.get("description") or f"Item {idx}",
                        "amount": item_amount,
                        "weights": weights,
                    }
                )
            result = solve_weighted_item_splits(split_items, currency=acc.currency)
            totals = result["totals_by_participant"]
            for name, amount in totals.items():
                if name.casefold() != "me" and quantize_money(amount, currency=acc.currency) > ZERO:
                    obligations_payload.append(
                        {
                            "obligation_type": "receivable_shared",
                            "counterparty": name,
                            "currency": acc.currency,
                            "original_amount": amount,
                        }
                    )
            shared_split_details = {
                "method": "weighted_per_item",
                "currency": acc.currency,
                "owner_label": "Me",
                "owner_share": totals.get("Me", "0.00"),
                "per_item": result["per_item"],
                "totals_by_participant": totals,
            }
        elif split_mode == 3:
            payer_count = _prompt_int(
                "Number of people who paid toward this receipt, including you", default="2", required=True,
                min_value=2, max_value=30,
            )
            assert payer_count is not None
            paid_by: Dict[str, Decimal] = {
                "Me": _prompt_money(
                    f"Amount paid from this ledger account ({acc.currency})",
                    default=str(verified_total),
                    required=True,
                    min_value=ZERO,
                    currency=acc.currency,
                ) or ZERO
            }
            while len(paid_by) < payer_count:
                name = _prompt("Other payer name", required=True).strip()
                if not name:
                    print("Payer name cannot be blank.")
                    continue
                if name.casefold() in {existing.casefold() for existing in paid_by}:
                    print("Payer names must be unique. 'Me' is reserved for the ledger owner.")
                    continue
                paid_by[name] = _prompt_money(
                    f"Amount paid by {name} ({acc.currency})", required=True, min_value=ZERO, currency=acc.currency
                ) or ZERO
            owed_count = _prompt_int(
                "Number of participants with an owed share", default=str(payer_count), required=True,
                min_value=1, max_value=30,
            )
            assert owed_count is not None
            owed_shares: Dict[str, Decimal] = {}
            while len(owed_shares) < owed_count:
                name = _prompt("Participant owed-share name (enter Me for the ledger owner)", required=True).strip()
                if not name:
                    print("Participant name cannot be blank.")
                    continue
                if name.casefold() == "me":
                    name = "Me"
                if name.casefold() in {existing.casefold() for existing in owed_shares}:
                    print("Owed-share participant names must be unique.")
                    continue
                owed_shares[name] = _prompt_money(
                    f"{name}'s confirmed owed share ({acc.currency})", required=True, min_value=ZERO, currency=acc.currency
                ) or ZERO
            if "Me" not in owed_shares:
                raise ValueError("Multi-payer owed shares must include 'Me' for the ledger owner.")
            result = solve_multi_payer_receipt(paid_by, owed_shares, currency=acc.currency)
            owner_paid = quantize_money(paid_by.get("Me", ZERO), currency=acc.currency)
            if owner_paid != quantize_money(verified_total, currency=acc.currency):
                raise ValueError(
                    f"Ledger movement {verified_total} {acc.currency} does not match the owner's paid share "
                    f"{owner_paid} {acc.currency}."
                )
            participant_obligations: Dict[Tuple[str, str], Decimal] = {}
            for transfer in result["settlements_required"]:
                if transfer["to"].casefold() == "me":
                    key = ("receivable_shared", transfer["from"])
                elif transfer["from"].casefold() == "me":
                    key = ("payable_shared", transfer["to"])
                else:
                    continue
                participant_obligations[key] = quantize_money(
                    participant_obligations.get(key, ZERO) + quantize_money(transfer["amount"], currency=acc.currency),
                    currency=acc.currency,
                )
            for (obligation_type, name), amount in participant_obligations.items():
                if amount > ZERO:
                    obligations_payload.append(
                        {
                            "obligation_type": obligation_type,
                            "counterparty": name,
                            "currency": acc.currency,
                            "original_amount": str(amount),
                        }
                    )
            shared_split_details = {
                "method": "multi_payer_receipt",
                "currency": acc.currency,
                "owner_label": "Me",
                "owner_share": result["owed_shares"].get("Me", "0.00"),
                "paid_by": result["payers"],
                "owed_shares": result["owed_shares"],
                "net_balances": result["net_balances"],
                "settlements_required": result["settlements_required"],
                "receipt_total": result["total_amount"],
            }
    elif tx_type == "shared_payment_friend_paid":
        friend = _prompt("Friend's Name (who paid on your behalf)", required=True)
        f_amt = _prompt_money(
            f"Verified Amount You Owe {friend} ({acc.currency})",
            default=str(verified_total),
            required=True,
            min_value=Decimal("0.01"),
            currency=acc.currency,
        )
        assert f_amt is not None
        obligations_payload.append(
            {"obligation_type": "payable_shared", "counterparty": friend, "currency": acc.currency, "original_amount": str(f_amt)}
        )
    elif tx_type == "purchase":
        dep_item_total = quantize_money(
            sum(
                (
                    quantize_money(x["final_price"]) * int(x.get("quantity", 1))
                    for x in items_payload
                    if str(x.get("category") or "").strip() == "Refundable Deposits"
                    and str(x.get("subcategory") or "").strip() == "Deposit Paid"
                ),
                ZERO,
            )
        )
        if dep_item_total > ZERO:
            holder = _prompt("Deposit Holder / Landlord Name (for recoverable deposit portion)", required=True)
            obligations_payload.append(
                {
                    "obligation_type": "deposit_recoverable",
                    "counterparty": holder,
                    "currency": acc.currency,
                    "original_amount": str(dep_item_total),
                }
            )

    return {
        "items_payload": items_payload,
        "obligations_payload": obligations_payload,
        "purchase_currency": purchase_currency,
        "purchase_amount": purchase_amount,
        "exchange_rate": exchange_rate,
        "allocate_fx": allocate_fx,
        "rec_sub": rec_sub,
        "rec_tax": rec_tax,
        "rec_tot": rec_tot,
        "bank_ded": bank_ded,
        "verified_total": verified_total,
        "shared_split_details": shared_split_details,
    }


def _collect_multi_leg_branch_interactive(
    paths: ProjectPaths,
    registry: AccountRegistry,
    acc: AccountRecord,
    local_dt: date,
    cycle_title: str,
) -> Optional[Dict[str, Any]]:
    """Interactive collector for an explicit multi-leg transfer/reload (2+ sources -> 1 destination)."""
    dst_acc = _select_account_interactive(
        registry,
        "Select Destination Account (credited once)",
        exclude_account_id=acc.account_id,
    )
    if dst_acc is None:
        return None
    used_ids = {acc.account_id.upper(), dst_acc.account_id.upper()}

    def _collect_source_leg(src_acc: AccountRecord) -> Dict[str, Any]:
        is_fx = src_acc.currency.upper() != dst_acc.currency.upper()
        princ = _prompt_money(
            f"Principal transferred from {src_acc.display_name} ({src_acc.currency})",
            required=True,
            min_value=Decimal("0.01"),
        )
        assert princ is not None
        fee_val = _prompt_money(
            f"Separately evidenced FX/Transfer Fee on {src_acc.display_name} ({src_acc.currency}, 0 if none)",
            "0.00",
            min_value=ZERO,
        ) or ZERO
        conv_amt = princ
        rate: Optional[Decimal] = None
        if is_fx:
            conv_amt = _prompt_money(
                f"Converted amount credited to {dst_acc.display_name} from {src_acc.display_name} ({dst_acc.currency})",
                required=True,
                min_value=Decimal("0.01"),
            )
            assert conv_amt is not None
            inf_rate = (conv_amt / princ).quantize(Decimal("0.000001"))
            rate = _prompt_decimal(
                f"Verified Exchange Rate ({dst_acc.currency} per 1 {src_acc.currency})",
                default=str(inf_rate),
                required=True,
                min_value=Decimal("0.000001"),
            )
        subcat = "Currency Exchange" if is_fx else "Internal Transfer"
        items_l = [
            _make_simple_item(
                f"Reload principal from {src_acc.display_name} -> {dst_acc.display_name}",
                "Transfers",
                subcat,
                princ,
            )
        ]
        if fee_val > ZERO:
            fee_sub = "Conversion Fees" if is_fx else "Bank Fees"
            items_l.append(
                _make_simple_item(
                    f"Evidenced FX/Transfer fee on {src_acc.display_name}",
                    "Financial Charges",
                    fee_sub,
                    fee_val,
                )
            )
        leg_open: Optional[Decimal] = None
        if src_acc.account_id != acc.account_id:
            l_wb = paths.account_workbook(src_acc.relative_folder, local_dt.year)
            l_latest, _, _ = get_latest_account_balance(l_wb, cycle_title)
            if l_latest is None:
                l_prior, _ = get_account_prior_year_closing_balance(paths, src_acc, local_dt.year)
                if l_prior is None:
                    leg_open = _prompt_money(
                        f"Account {src_acc.display_name} is uninitialized — enter Verified Opening Balance ({src_acc.currency})",
                        required=True,
                    )
        return {
            "account_id": src_acc.account_id,
            "transaction_type": "currency_exchange" if is_fx else "internal_transfer",
            "flow_direction": "outgoing",
            "role": "source",
            "currency": src_acc.currency,
            "verified_total": str(quantize_money(princ + fee_val)),
            "opening_balance": str(leg_open) if leg_open is not None else None,
            "exchange_rate": str(rate) if rate is not None else None,
            "counterparty_account_id": dst_acc.account_id,
            "counterparty_currency": dst_acc.currency,
            "counterparty_amount": str(conv_amt),
            "items": items_l,
            "_conv_amt": conv_amt,
            "_is_fx": is_fx,
        }

    primary_src = _collect_source_leg(acc)
    extra_sources: List[Dict[str, Any]] = []
    while True:
        nxt_src = _select_account_interactive(
            registry,
            "Select Additional Funding Source Account",
            filter_fn=lambda a: a.account_id.upper() not in used_ids,
        )
        if nxt_src is None:
            if not extra_sources:
                return None
            break
        used_ids.add(nxt_src.account_id.upper())
        extra_sources.append(_collect_source_leg(nxt_src))
        if not _prompt_yes_no("Add another funding source account?", default=False):
            break

    total_dst = quantize_money(
        primary_src["_conv_amt"] + sum((s["_conv_amt"] for s in extra_sources), ZERO)
    )
    any_fx = bool(primary_src["_is_fx"] or any(s["_is_fx"] for s in extra_sources))
    dst_type = "currency_exchange" if any_fx else "internal_transfer"
    dst_sub = "Currency Exchange" if any_fx else "Internal Transfer"

    dst_open: Optional[Decimal] = None
    d_wb = paths.account_workbook(dst_acc.relative_folder, local_dt.year)
    d_latest, _, _ = get_latest_account_balance(d_wb, cycle_title)
    if d_latest is None:
        d_prior, _ = get_account_prior_year_closing_balance(paths, dst_acc, local_dt.year)
        if d_prior is None:
            dst_open = _prompt_money(
                f"Destination account {dst_acc.display_name} is uninitialized — enter Verified Opening Balance ({dst_acc.currency})",
                required=True,
            )

    additional_legs_payload: List[Dict[str, Any]] = []
    for s in extra_sources:
        cleaned = {k: v for k, v in s.items() if not k.startswith("_")}
        additional_legs_payload.append(cleaned)
    additional_legs_payload.append(
        {
            "account_id": dst_acc.account_id,
            "transaction_type": dst_type,
            "flow_direction": "incoming",
            "role": "destination",
            "currency": dst_acc.currency,
            "verified_total": str(total_dst),
            "opening_balance": str(dst_open) if dst_open is not None else None,
            "items": [
                _make_simple_item(
                    f"Multi-source reload credit to {dst_acc.display_name}",
                    "Transfers",
                    dst_sub,
                    total_dst,
                )
            ],
        }
    )
    return {
        "primary_tx_type": primary_src["transaction_type"],
        "primary_items_payload": primary_src["items"],
        "primary_verified_total": quantize_money(primary_src["verified_total"]),
        "primary_exchange_rate": to_decimal(primary_src["exchange_rate"]) if primary_src["exchange_rate"] else None,
        "primary_counterparty_account_id": dst_acc.account_id,
        "primary_counterparty_currency": dst_acc.currency,
        "primary_counterparty_amount": primary_src["counterparty_amount"],
        "additional_legs_payload": additional_legs_payload,
    }


def _run_stage6_7_8_review_loop(
    paths: ProjectPaths,
    registry: AccountRegistry,
    catalog: CategoryCatalog,
    acc: AccountRecord,
    tx: TransactionRecord,
    work_source_files: List[Tuple[EvidenceItem, Path]],
    cp_tx: Optional[TransactionRecord],
    settlement_targets: List[Dict[str, Any]],
    opts: Dict[str, Any],
) -> Optional[Tuple[List[Tuple[EvidenceItem, Path]], Dict[str, Any]]]:
    while True:
        _display_stage6_items(tx, cp_tx=cp_tx, additional_legs=opts.get("additional_legs"))
        print("[1] Continue\n[2] Make Corrections\n[3] View Original Receipt\n[4] Save as Pending\n[0] Cancel")
        act = _prompt_menu_choice(4)
        if act == 0:
            print("Cancelled without committing.")
            return None
        if act == 2:
            _interactive_corrections_stage7(tx, catalog, cp_tx=cp_tx)
            continue
        if act == 3:
            if work_source_files:
                _open_file_in_viewer(work_source_files[0][1])
            else:
                print("No source receipt file attached.")
            continue
        if act == 4:
            pending_file = paths.temporary_dir / f"pending_draft_{tx.transaction_id}.json"
            atomic_write_json(pending_file, serialize_transaction(tx))
            print(f"Saved pending draft to {paths.to_relative_posix(pending_file)}")
            return None
        if act == 1:
            if work_source_files:
                work_source_files = reconcile_zraw_filenames_for_tx(paths, acc, tx, work_source_files)
            preview = _preview_built_tx(
                paths, registry, catalog, tx, work_source_files, cp_tx, settlement_targets, opts
            )
            print("\n" + "=" * 68)
            print("STAGE 8 — ACCOUNTING PREVIEW")
            print("=" * 68)
            print(json.dumps(preview, indent=2, ensure_ascii=False))
            if preview.get("pending_resolution") is not None:
                print("\nOUT-OF-ORDER TRANSACTION DETECTED — CANNOT SILENTLY APPEND.")
                if _prompt_yes_no("Save to pending historical resolution queue?", default=True):
                    p_res = stage_pending_out_of_order_resolution(paths, tx, preview["pending_resolution"])
                    print(f"Saved pending resolution to: {paths.to_relative_posix(p_res)}")
                return None
            if not preview["validation"]["ok"]:
                print("\nValidation FAILED! Correct the discrepancies before committing.")
                if _prompt_yes_no("Return to corrections?", default=True):
                    _interactive_corrections_stage7(tx, catalog, cp_tx=cp_tx)
                    continue
                return None
            return work_source_files, preview


def _interactive_record_transaction(
    paths: ProjectPaths,
    registry: AccountRegistry,
    catalog: CategoryCatalog,
    source_files: Optional[List[Tuple[EvidenceItem, Path]]] = None,
    prefill_account: Optional[AccountRecord] = None,
    ocr_proposal: Optional[Dict[str, Any]] = None,
    prefill_tx_id: Optional[str] = None,
) -> Optional[Dict[str, Any]]:
    """Complete interactive transaction workflow covering EVERY approved transaction type
    through the exact same deterministic accounting engine and complete approval binding.
    """
    assert_no_unresolved_recovery_state(paths, operation="record a new transaction")
    acc = prefill_account or _select_account_interactive(registry, "Select Primary / Source Account")
    if acc is None:
        return None

    if ocr_proposal:
        print("\n" + "=" * 68)
        print("AUTOMATIC OCR EXTRACTION SUMMARY (Advisory — Review & Verify)")
        print("=" * 68)
        print(f"Recognition Status      : {ocr_proposal.get('recognition_status', 'COMPLETE')}")
        if ocr_proposal.get("fallback_used") or ocr_proposal.get("incomplete_evidence"):
            print("!!! ATTENTION: PARTIAL OR FALLBACK OCR — NOT FULLY RECOGNIZED !!!")
            if ocr_proposal.get("fallback_files"):
                print(f"  Fallback files   : {ocr_proposal['fallback_files']}")
            if ocr_proposal.get("incomplete_files"):
                print(f"  Incomplete pages : {ocr_proposal['incomplete_files']}")
        print(f"Original evidence files : {[p.name for _, p in (source_files or [])]}")
        print(f"Extracted Merchant      : {ocr_proposal.get('merchant') or '(Unknown)'}")
        print(f"Extracted Date / Time   : {ocr_proposal.get('local_date') or '(Unknown)'} / {ocr_proposal.get('local_time') or '(Unknown)'}")
        print(f"Extracted Receipt Sub   : {ocr_proposal.get('receipt_subtotal') or '(Unknown)'}")
        print(f"Extracted Receipt Tax   : {ocr_proposal.get('receipt_tax_total') or '(Unknown)'}")
        print(f"Extracted Receipt Total : {ocr_proposal.get('receipt_final_total') or '(Unknown)'} ({ocr_proposal.get('receipt_currency') or acc.currency})")
        print(f"Extracted Bank Deduction: {ocr_proposal.get('bank_deduction') or '(Not extracted)'} ({ocr_proposal.get('bank_currency') or acc.currency})")
        print(f"Extracted Items Count   : {len(ocr_proposal.get('expanded_items') or [])}")
        for idx, it in enumerate(ocr_proposal.get("expanded_items") or [], start=1):
            print(f"  [{idx}] {it['description']} | Unit: {it['unit_price']} | Tax Mode: {it['tax_mode']}")
        if ocr_proposal.get("warnings"):
            print("OCR Warnings:")
            for w in ocr_proposal["warnings"]:
                print(f"  ! {w}")
        print("=" * 68)

    sel = _select_transaction_type_interactive(registry)
    if sel is None:
        return None
    tx_type, flow_override, start_new_cycle, prev_cycle = sel

    work_source_files: List[Tuple[EvidenceItem, Path]] = list(source_files or [])
    if not work_source_files:
        work_source_files = _prompt_attach_manual_evidence(paths, acc)

    extracted_dt = ocr_proposal.get("local_date") if ocr_proposal else None
    extracted_tm = ocr_proposal.get("local_time") if ocr_proposal else None
    local_dt = _prompt_date_required("Local Transaction Date (YYYY-MM-DD)", extracted_dt)
    local_tm, time_precision, tr_start, tr_end = _prompt_time_or_precision(
        "Local Transaction Time (HH:MM:SS, range HH:MM-HH:MM, or 'unknown')", extracted_tm
    )

    ocr_tz = ocr_proposal.get("local_timezone") if ocr_proposal else None
    ocr_off = ocr_proposal.get("utc_offset") if ocr_proposal else None
    ocr_bank_ts = ocr_proposal.get("bank_timestamp") if ocr_proposal else None
    ocr_bank_tz = ocr_proposal.get("bank_timezone") if ocr_proposal else None

    hint = lookup_travel_location_verified(
        paths.journal_travel_timeline,
        local_date_val=local_dt,
        local_time_val=local_tm,
        local_timezone=ocr_tz,
        utc_offset=ocr_off,
    )
    if hint and hint.ambiguous:
        print(f"Advisory Travel Note: Multiple countries on {local_dt}: {hint.candidate_countries}")
        country_default, tz_default, off_default = None, ocr_tz, ocr_off
    elif hint and hint.country and not hint.is_transit:
        print(f"Advisory Travel Note: Timeline suggests '{hint.country}' ({hint.resolution_mode}).")
        country_default, tz_default, off_default = hint.country, ocr_tz or hint.timezone, ocr_off or hint.utc_offset
    else:
        country_default, tz_default, off_default = None, ocr_tz, ocr_off

    canonical_start_date = registry.get_canonical_start_date()
    ledger_default_tz = registry.get_ledger_timezone()
    country = _prompt("Physical Country at Transaction Time", default=country_default, required=True)
    local_tz = _prompt(
        "Local Timezone (e.g. UTC, America/New_York — leave blank if unknown)",
        default=(tz_default or ledger_default_tz or ""),
    ) or None
    derived_off = _derive_utc_offset_from_tz(local_tz, local_dt, local_tm) or off_default
    utc_off = _prompt_utc_offset("Local UTC Offset (e.g. +00:00, -05:00 — leave blank if unknown)", default=derived_off or "")
    bank_ts = _prompt("Original Bank Timestamp (leave blank if N/A)", default=ocr_bank_ts or "") or None
    bank_tz = _prompt("Original Bank Timezone (leave blank if N/A)", default=ocr_bank_tz or "") or None
    gps_coords = _prompt("GPS Coordinates (e.g. 40.7128, -74.0060 — leave blank if N/A)", "") or None
    loc_name = _prompt("Location Name (e.g. Main Street Market — leave blank if N/A)", "") or None

    title_default = (
        f"{ocr_proposal['merchant']} Purchase"
        if (ocr_proposal and ocr_proposal.get("merchant") and tx_type == "purchase")
        else ("Multi-Leg Wallet Reload" if tx_type == "multi_leg_transfer" else TRANSACTION_TYPES[tx_type]["label"])
    )
    title = _prompt("Transaction Title", default=title_default, required=True)
    summary_desc = _prompt("Transaction Summary Description", default=title, required=True)
    cycle_title = _prompt("Income Cycle Name", default=prev_cycle, required=True)

    wb_path = paths.account_workbook(acc.relative_folder, local_dt.year)
    latest_bal, _, _ = get_latest_account_balance(wb_path, cycle_title)
    opening_bal: Optional[Decimal] = None
    if latest_bal is not None:
        bal_before = latest_bal
    else:
        prior_bal, _ = get_account_prior_year_closing_balance(paths, acc, local_dt.year)
        if prior_bal is not None:
            bal_before = prior_bal
        else:
            bal_in = _prompt_money(
                f"Account {acc.display_name} is uninitialized — enter Verified Opening Balance ({acc.currency})",
                required=True,
            )
            assert bal_in is not None
            bal_before = bal_in
            opening_bal = bal_before

    cp_acc: Optional[AccountRecord] = None
    cp_amount_val: Optional[Decimal] = None
    cp_opening: Optional[Decimal] = None
    additional_legs_payload: List[Dict[str, Any]] = []
    primary_cp_id_for_mleg: Optional[str] = None
    primary_cp_ccy_for_mleg: Optional[str] = None
    primary_cp_amt_for_mleg: Optional[str] = None
    separate_fee_amount = ZERO
    separate_fee_desc = ""
    separate_fee_subcat = "Bank Fees"
    obligations_payload: List[Dict[str, Any]] = []
    settlement_targets: List[Dict[str, Any]] = []
    related_tx_ids: List[str] = []
    purchase_currency: Optional[str] = None
    purchase_amount: Optional[Decimal] = None
    exchange_rate: Optional[Decimal] = None
    allocate_fx = False
    rec_sub = rec_tax = rec_tot = bank_ded = None
    items_payload: List[Dict[str, Any]] = []
    cancellation_policy: Optional[str] = None
    shared_split_details: Optional[Dict[str, Any]] = None

    if tx_type == "multi_leg_transfer":
        ml = _collect_multi_leg_branch_interactive(paths, registry, acc, local_dt, cycle_title)
        if ml is None:
            return None
        tx_type = ml["primary_tx_type"]
        items_payload = ml["primary_items_payload"]
        verified_total = ml["primary_verified_total"]
        exchange_rate = ml["primary_exchange_rate"]
        primary_cp_id_for_mleg = ml["primary_counterparty_account_id"]
        primary_cp_ccy_for_mleg = ml["primary_counterparty_currency"]
        primary_cp_amt_for_mleg = ml["primary_counterparty_amount"]
        additional_legs_payload = ml["additional_legs_payload"]
    elif tx_type in TRANSFER_TRANSACTION_TYPES:
        tr = _collect_transfer_branch_interactive(paths, registry, acc, tx_type, local_dt, cycle_title)
        if tr is None:
            return None
        cp_acc = tr["cp_acc"]
        cp_amount_val = tr["cp_amount_val"]
        cp_opening = tr["cp_opening"]
        exchange_rate = tr["exchange_rate"]
        separate_fee_amount = tr["separate_fee_amount"]
        separate_fee_desc = tr["separate_fee_desc"]
        separate_fee_subcat = tr["separate_fee_subcat"]
        items_payload = tr["items_payload"]
        verified_total = tr["verified_total"]
    elif tx_type in _SETTLEMENT_BRANCH_SPECS:
        spec = _SETTLEMENT_BRANCH_SPECS[tx_type]
        allowed = (
            ({"deposit_repayable"} if flow_override == "outgoing" else {"deposit_recoverable"})
            if tx_type == "deposit_returned"
            else spec["allowed_types"]
        )
        settlement_targets, related_tx_ids, settlement_workflow_details = _prompt_open_obligations_settlement_interactive(
            paths,
            registry,
            allowed_types=allowed,
            currency_filter=acc.currency,
            is_forfeiture=spec["is_forfeiture"],
            prompt_heading=spec["heading"],
        )
        cancellation_policy = settlement_workflow_details.get("cancellation_policy")
        accrued_interest = quantize_money(
            settlement_workflow_details.get("accrued_interest") or ZERO, currency=acc.currency
        )
        default_amt = quantize_money(
            sum(
                (
                    quantize_money(s["amount"], currency=acc.currency)
                    for s in settlement_targets
                    if str(s.get("event_type") or "settlement") == "settlement"
                ),
                ZERO,
            )
            + accrued_interest,
            currency=acc.currency,
        )
        amt_in = _prompt_money(
            f"{spec['amt_label']} ({acc.currency})",
            default=str(default_amt) if default_amt > ZERO else None,
            required=True,
            min_value=Decimal("0.01"),
            currency=acc.currency,
        )
        assert amt_in is not None
        principal_amount = quantize_money(
            sum(
                (
                    quantize_money(s["amount"], currency=acc.currency)
                    for s in settlement_targets
                    if str(s.get("event_type") or "settlement") == "settlement"
                ),
                ZERO,
            ),
            currency=acc.currency,
        )
        if tx_type == "loan_repayment_paid" and accrued_interest > ZERO:
            items_payload = []
            if principal_amount > ZERO:
                items_payload.append(
                    _make_simple_item("Confirmed Loan Principal Repayment", "Loans", "Repayment", principal_amount)
                )
            interest_item = _make_simple_item(
                "Confirmed Accrued Loan Interest Paid",
                "Financial Charges",
                "Interest",
                accrued_interest,
            )
            interest_item["component_type"] = "interest"
            items_payload.append(interest_item)
            if quantize_money(principal_amount + accrued_interest, currency=acc.currency) != amt_in:
                raise ValueError("Cash payoff amount must equal confirmed principal plus accrued interest.")
        else:
            items_payload = [_make_simple_item(summary_desc, spec["category"], spec["subcategory"], amt_in)]
        expected_cash = quantize_money(principal_amount + accrued_interest, currency=acc.currency)
        if settlement_targets and expected_cash != quantize_money(amt_in, currency=acc.currency):
            raise ValueError(
                f"Cash movement {amt_in} {acc.currency} does not match confirmed cash settlement amounts "
                f"{expected_cash} {acc.currency}. Non-cash applied amounts and waivers are excluded."
            )
        verified_total = amt_in
    elif tx_type in _OBLIGATION_BRANCH_SPECS:
        spec = _OBLIGATION_BRANCH_SPECS[tx_type]
        party = _prompt(spec["party_prompt"], required=True)
        amt_in = _prompt_money(f"{spec['amt_label']} ({acc.currency})", required=True, min_value=Decimal("0.01"))
        assert amt_in is not None
        items_payload = [
            _make_simple_item(spec["desc_fmt"].format(party=party), spec["category"], spec["subcategory"], amt_in)
        ]
        obligations_payload.append(
            {
                "obligation_type": spec["obligation_type"],
                "counterparty": party,
                "currency": acc.currency,
                "original_amount": str(amt_in),
            }
        )
        verified_total = amt_in
    elif tx_type == "subscription_shared":
        sub_res = _collect_shared_subscription_interactive(paths, registry, catalog, acc, title)
        items_payload = sub_res["items_payload"]
        obligations_payload = sub_res["obligations_payload"]
        settlement_targets = sub_res["settlement_targets"]
        related_tx_ids = sub_res["related_tx_ids"]
        verified_total = sub_res["verified_total"]
    elif tx_type in ("refund_full", "refund_partial", "refund_pending"):
        ref_res = _collect_refund_branch_interactive(
            paths, registry, acc, tx_type, summary_desc, canonical_start_date=canonical_start_date
        )
        items_payload = ref_res["items_payload"]
        related_tx_ids = ref_res["related_tx_ids"]
        obligations_payload = ref_res["obligations_payload"]
        settlement_targets = ref_res["settlement_targets"]
        verified_total = ref_res["verified_total"]
    else:
        p_res = _collect_purchase_branch_interactive(catalog, acc, tx_type, ocr_proposal)
        items_payload = p_res["items_payload"]
        obligations_payload = p_res["obligations_payload"]
        purchase_currency = p_res["purchase_currency"]
        purchase_amount = p_res["purchase_amount"]
        exchange_rate = p_res["exchange_rate"]
        allocate_fx = p_res["allocate_fx"]
        shared_split_details = p_res.get("shared_split_details")
        rec_sub = p_res["rec_sub"]
        rec_tax = p_res["rec_tax"]
        rec_tot = p_res["rec_tot"]
        bank_ded = p_res["bank_ded"]
        verified_total = p_res["verified_total"]

    pending_hold_id: Optional[str] = None
    pending_hold_final_capture = True
    late_capture_flag = False
    tip_amount: Optional[Decimal] = None
    if flow_override in (None, "outgoing") and tx_type in {
        "purchase",
        "shared_payment_i_paid",
        "shared_payment_treat",
        "subscription_individual",
    }:
        hold_summary = summarize_pending_holds(paths, registry, account_id=acc.account_id)
        account_hold_data = (hold_summary.get("by_account") or {}).get(acc.account_id, {})
        capture_candidates = [
            hold
            for hold in account_hold_data.get("all_holds", [])
            if str(hold.get("status") or "PENDING").upper() in ACTIVE_HOLD_STATUSES | {"EXPIRED", "VOIDED"}
        ]
        if capture_candidates:
            print("\nCard authorizations available for this capture:")
            for hold in capture_candidates:
                status = str(hold.get("status") or "PENDING").upper()
                remaining = hold.get("remaining_hold_amount", hold.get("authorized_amount", "unknown"))
                print(f"  {hold.get('hold_id', '(missing hold ID)')} — {status}, remaining {remaining} {acc.currency.upper()}")
            pending_hold_id = _prompt("Pending card authorization ID to capture (leave blank when none)", "") or None
            if pending_hold_id:
                pending_hold_final_capture = _prompt_yes_no("Is this the final capture of the authorization?", default=True)
                late_capture_flag = _prompt_yes_no("Was the authorization expired or voided before this capture?", default=False)
                tip_amount = _prompt_money(
                    f"Confirmed post-authorization tip ({acc.currency}, 0 if none)",
                    default="0.00",
                    min_value=ZERO,
                )
                if tip_amount == ZERO:
                    tip_amount = None

    if prefill_tx_id:
        tx_id = normalize_tx_id(prefill_tx_id)
    elif is_date_canonical(local_dt, canonical_start_date):
        tx_id = registry.peek_next_transaction_id()
    else:
        print(
            f"\nNOTE: Local date {local_dt.isoformat()} precedes this ledger's Canonical Accounting Start Date "
            f"({canonical_start_date.isoformat()}). Historical records must NOT consume a canonical numeric ID."
        )
        while True:
            hist_id = _prompt("Historical Non-Numeric Transaction ID (e.g. H01)", required=True)
            if parse_canonical_tx_number(hist_id) is None:
                tx_id = normalize_tx_id(hist_id)
                break
            print("Historical Transaction ID must be non-numeric (e.g. H01, PRE-01).")
    draft_payload: Dict[str, Any] = {
        "account_id": acc.account_id,
        "transaction_id": tx_id,
        "transaction_type": tx_type,
        "title": title,
        "summary_description": summary_desc,
        "local_date": local_dt.isoformat(),
        "local_time": local_tm.strftime("%H:%M:%S") if local_tm is not None else None,
        **(
            {
                "time_precision": time_precision,
                **(
                    {
                        "local_time_range_start": tr_start.strftime("%H:%M:%S"),
                        "local_time_range_end": tr_end.strftime("%H:%M:%S"),
                    }
                    if time_precision == "time_range" and tr_start is not None and tr_end is not None
                    else {}
                ),
            }
            if time_precision != "exact"
            else {}
        ),
        "local_timezone": local_tz,
        "utc_offset": utc_off,
        "bank_timestamp": bank_ts,
        "bank_timezone": bank_tz,
        "country": country,
        "gps_coordinates": gps_coords,
        "location_name": loc_name,
        "merchant": ocr_proposal.get("merchant") if ocr_proposal else None,
        "receipt_number": ocr_proposal.get("receipt_number") if ocr_proposal else None,
        "bank_reference": ocr_proposal.get("bank_reference") if ocr_proposal else None,
        "income_cycle": cycle_title,
        "start_new_income_cycle": start_new_cycle,
        "previous_income_cycle": prev_cycle,
        "opening_balance": str(opening_bal) if opening_bal is not None else None,
        "balance_before": str(bal_before),
        "receipt_subtotal": str(rec_sub) if rec_sub is not None else None,
        "receipt_tax_total": str(rec_tax) if rec_tax is not None else None,
        "receipt_final_total": str(rec_tot) if rec_tot is not None else None,
        "bank_deduction": str(bank_ded) if bank_ded is not None else None,
        "pending_hold_id": pending_hold_id,
        "pending_hold_final_capture": pending_hold_final_capture,
        "late_capture_flag": late_capture_flag,
        "tip_amount": str(tip_amount) if tip_amount is not None else None,
        "verified_total": str(verified_total),
        "purchase_currency": purchase_currency,
        "purchase_amount": str(purchase_amount) if purchase_amount is not None else None,
        "exchange_rate": str(exchange_rate) if exchange_rate is not None else None,
        "allocate_fx_to_items": allocate_fx,
        "related_transaction_ids": related_tx_ids,
        "items": items_payload,
        "obligations": obligations_payload,
        "settlement_targets": settlement_targets,
        "cancellation_policy": cancellation_policy,
        "shared_split_details": shared_split_details,
        "evidence_files": [
            {
                "path": paths.to_relative_posix(p),
                "evidence_type": ev.evidence_type,
                "original_filename": ev.original_filename,
                "ocr_engine": ev.ocr_engine,
                "raw_ocr_text": ev.raw_ocr_text,
            }
            for ev, p in work_source_files
        ],
        "ocr_verification": {
            "verified_by_owner": bool(ocr_proposal),
            "fully_recognized": bool(ocr_proposal.get("fully_recognized", False)) if ocr_proposal else False,
            "recognition_status": ocr_proposal.get("recognition_status", "MANUAL") if ocr_proposal else "MANUAL",
            "fallback_used": bool(ocr_proposal.get("fallback_used", False)) if ocr_proposal else False,
            "incomplete_evidence": bool(ocr_proposal.get("incomplete_evidence", False)) if ocr_proposal else False,
            "raw_ocr_outputs": ocr_proposal.get("raw_ocr_outputs", []) if ocr_proposal else [],
        },
    }
    if flow_override:
        draft_payload["flow_direction"] = flow_override
    if cp_acc is not None:
        draft_payload["counterparty_account_id"] = cp_acc.account_id
        draft_payload["counterparty_amount"] = str(cp_amount_val)
        if cp_opening is not None:
            draft_payload["counterparty_opening_balance"] = str(cp_opening)
    if additional_legs_payload:
        draft_payload["event_leg_role"] = "source"
        draft_payload["counterparty_account_id"] = primary_cp_id_for_mleg
        draft_payload["counterparty_currency"] = primary_cp_ccy_for_mleg
        draft_payload["counterparty_amount"] = primary_cp_amt_for_mleg
        draft_payload["additional_legs"] = additional_legs_payload

    tx, work_source_files, cp_tx, settlement_targets, opts = build_transaction_from_payload(
        paths, registry, draft_payload
    )

    reviewed = _run_stage6_7_8_review_loop(
        paths, registry, catalog, acc, tx, work_source_files, cp_tx, settlement_targets, opts
    )
    if reviewed is None:
        return None
    work_source_files, preview = reviewed

    result = _interactive_approve_and_commit_prepared(
        paths,
        registry,
        catalog,
        tx,
        work_source_files,
        preview,
        cp_tx=cp_tx,
        additional_legs=opts.get("additional_legs") or None,
        settlement_targets=settlement_targets,
        opening_balance=opts["opening_balance"],
        counterparty_opening_balance=opts["counterparty_opening_balance"],
        additional_opening_balances=opts.get("additional_opening_balances") or None,
        start_new_income_cycle=opts["start_new_income_cycle"],
        previous_income_cycle=opts["previous_income_cycle"],
    )
    if result is None:
        return None

    if separate_fee_amount > ZERO:
        print(
            f"\nPreparing linked separate fee expense ({separate_fee_amount:.2f} {acc.currency} — "
            f"Financial Charges / {separate_fee_subcat}) linked to Tx {result['transaction_id']}..."
        )
        fee_payload: Dict[str, Any] = {
            "account_id": acc.account_id,
            "transaction_type": "financial_charge",
            "title": separate_fee_desc,
            "summary_description": separate_fee_desc,
            "primary_category": "Financial Charges",
            "primary_subcategory": separate_fee_subcat,
            "local_date": tx.local_date.isoformat(),
            "local_time": tx.observed_time_iso(),
            **(
                {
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
                }
                if tx.time_precision != "exact"
                else {}
            ),
            "local_timezone": tx.local_timezone,
            "utc_offset": tx.utc_offset,
            "country": tx.country,
            "gps_coordinates": tx.gps_coordinates,
            "location_name": tx.location_name,
            "income_cycle": tx.income_cycle,
            "related_transaction_ids": [result["transaction_id"]],
            "items": [_make_simple_item(separate_fee_desc, "Financial Charges", separate_fee_subcat, separate_fee_amount)],
        }
        fee_tx, _, _, _, fee_opts = build_transaction_from_payload(paths, registry, fee_payload)
        fee_preview = _preview_built_tx(paths, registry, catalog, fee_tx, [], None, [], fee_opts)
        print("\n--- LINKED FEE EXPENSE PREVIEW ---")
        print(json.dumps(fee_preview, indent=2, ensure_ascii=False))
        result["separate_fee_transaction"] = _interactive_approve_and_commit_prepared(
            paths,
            registry,
            catalog,
            fee_tx,
            [],
            fee_preview,
            opening_balance=fee_opts["opening_balance"],
        )

    return result


def _interactive_process_raw(
    paths: ProjectPaths,
    registry: AccountRegistry,
    catalog: CategoryCatalog,
    ocr_engine: Optional[LocalOCREngine] = None,
) -> None:
    """Batch raw evidence workflow preserving original incoming filenames, surfacing OCR
    fallback/incomplete-page warnings, and reverting stale standardized filenames on split/exclude.
    """
    assert_no_unresolved_recovery_state(paths, operation="process raw evidence")
    print("\nStage 1 — Discovery: running Raw.py lightweight triage...")
    raw_res = raw_module.process_raw_folders(
        root_dir=paths.root,
        mock_ppocr=(ocr_engine._mock_ppocr if ocr_engine else None),
    )
    print(
        f"Raw.py summary: renamed={len(raw_res['renamed'])}, "
        f"already_named={len(raw_res['already_named'])}, "
        f"already_committed_retained={len(raw_res['already_committed_retained'])}, "
        f"ambiguous={len(raw_res['ambiguous_groups'])}, "
        f"bank_statements={len(raw_res['bank_statements_detected'])}, "
        f"pending={len(raw_res['pending_verification'])}"
    )

    ocr = ocr_engine or LocalOCREngine(paths)
    committed_hashes = collect_existing_evidence_hashes(paths, registry)

    for acc in registry.list_accounts(include_closed=False):
        raw_dir = paths.account_raw_dir(acc.relative_folder)
        if not raw_dir.exists():
            continue
        files = sorted(p for p in raw_dir.iterdir() if p.is_file() and not p.name.startswith("."))
        if not files:
            continue

        raw_meta = raw_module._load_raw_metadata(raw_dir)
        meta_files = raw_meta.get("files") or {}

        print(f"\nAccount {acc.account_id} ({acc.display_name}) — scanning {len(files)} file(s) in Z-Raw...")
        candidates: List[RawEvidenceCandidate] = []
        for fp in files:
            if fp.suffix.lower() not in SUPPORTED_RAW_EXTENSIONS:
                continue
            f_sha = sha256_file(fp)
            orig_incoming = (meta_files.get(fp.name) or {}).get("original_filename") or fp.name
            if f_sha in committed_hashes:
                candidates.append(
                    RawEvidenceCandidate(
                        file_path=fp,
                        sha256=f_sha,
                        original_filename=orig_incoming,
                        already_committed_ref=committed_hashes[f_sha],
                        status="already_committed",
                    )
                )
                continue
            vl_res = ocr.run_paddleocr_vl(fp)
            parsed = parse_evidence_text(vl_res)
            candidates.append(
                RawEvidenceCandidate(
                    file_path=fp,
                    sha256=f_sha,
                    ocr_result=vl_res,
                    parsed=parsed,
                    evidence_type=parsed.evidence_type,
                    original_filename=orig_incoming,
                    status="ready",
                )
            )

        plan: BatchGroupingPlan = build_grouping_plan(candidates)

        if plan.already_committed_retained:
            print(
                f"  NOTE: {len(plan.already_committed_retained)} file(s) are ALREADY committed and retained "
                "in Z-Raw (excluded from new transactions; use [7] Delayed Evidence Cleanup to remove)."
            )
        if plan.bank_statements:
            print(f"  NOTE: {len(plan.bank_statements)} Bank Statement(s) detected (routed separately from transactions).")
            for bs_cand in plan.bank_statements:
                _interactive_process_single_bank_statement(paths, registry, acc, bs_cand.file_path, bs_cand.ocr_result)

        if not plan.groups:
            continue

        while True:
            print(f"\nProposed Independent Transaction Groups for {acc.display_name} ({len(plan.groups)} group(s)):")
            for gi, grp in enumerate(plan.groups, start=1):
                flag = " [NEEDS CONFIRMATION]" if grp.needs_confirmation else ""
                tx_lbl = f" (Reserved Tx {grp.reserved_tx_id})" if grp.reserved_tx_id else ""
                print(f"  Group [{gi}] {grp.group_id}{tx_lbl}{flag} — basis: {grp.grouping_basis}")
                for fi, c in enumerate(grp.candidates, start=1):
                    amt_s = f"{c.effective_amount} {c.effective_currency or ''}" if c.effective_amount else "?"
                    print(
                        f"      ({fi}) {c.file_path.name} (orig: {c.original_filename}) "
                        f"[{c.evidence_type}] Date={c.effective_date} Amt={amt_s}"
                    )
                for note in grp.ambiguity_notes:
                    print(f"      ! {note}")

            print("\nGrouping Actions:")
            print("  [1] Process each group independently one-by-one")
            print("  [2] Merge two groups (after confirming they are one transaction)")
            print("  [3] Split a group into two independent transactions")
            print("  [4] Remove an unrelated file from a group")
            print("  [0] Skip this account for now")
            g_act = _prompt_menu_choice(4)
            if g_act == 0:
                break
            if g_act == 2 and len(plan.groups) >= 2:
                a_in = _prompt_int("First group number", required=True, min_value=1, max_value=len(plan.groups))
                b_in = _prompt_int("Second group number to merge into first", required=True, min_value=1, max_value=len(plan.groups))
                assert a_in is not None and b_in is not None
                if a_in == b_in:
                    print("Select two distinct group numbers to merge.")
                    continue
                merge_evidence_groups(plan, a_in - 1, b_in - 1)
                continue
            if g_act == 3:
                gi_in = _prompt_int("Group number to split", required=True, min_value=1, max_value=len(plan.groups))
                assert gi_in is not None
                gi = gi_in - 1
                grp_len = len(plan.groups[gi].candidates)
                if grp_len < 2:
                    print("Selected group has fewer than 2 files and cannot be split.")
                    continue
                raw_fi = _prompt("File numbers inside group to move to new group (e.g. 2 or 2,3)", required=True)
                idxs = sorted({int(x.strip()) - 1 for x in raw_fi.split(",") if x.strip().isdigit() and 1 <= int(x.strip()) <= grp_len})
                if not idxs or len(idxs) >= grp_len:
                    print(f"Select at least 1 and at most {grp_len - 1} valid file number(s) to split.")
                    continue
                new_grp = split_evidence_group(plan, gi, idxs)
                # Audit Round 2 Section 11: Revert any stale final-looking filenames on split-out files!
                for c in new_grp.candidates:
                    reverted = _revert_stale_standardized_filename_in_zraw(raw_dir, c.file_path, c.original_filename)
                    c.file_path = reverted
                    c.standardized_info = None
                    c.reserved_tx_id = None
                continue
            if g_act == 4:
                gi_in = _prompt_int("Group number", required=True, min_value=1, max_value=len(plan.groups))
                assert gi_in is not None
                gi = gi_in - 1
                fi_in = _prompt_int("File number to mark unrelated", required=True, min_value=1, max_value=len(plan.groups[gi].candidates))
                assert fi_in is not None
                removed = plan.groups[gi].candidates.pop(fi_in - 1)
                reverted = _revert_stale_standardized_filename_in_zraw(
                    raw_dir, removed.file_path, removed.original_filename
                )
                removed.file_path = reverted
                removed.standardized_info = None
                removed.reserved_tx_id = None
                plan.unrelated_files.append(removed)
                if not plan.groups[gi].candidates:
                    plan.groups.pop(gi)
                continue
            if g_act == 1:
                for gi, grp in enumerate(list(plan.groups), start=1):
                    print(f"\n>>> Processing Independent Group [{gi}/{len(plan.groups)}]: {grp.group_id}")
                    ev_pairs: List[Tuple[EvidenceItem, Path]] = []
                    ocr_bundle: List[Tuple[str, Any, OCRRawResult]] = []
                    for seq_i, cand in enumerate(grp.candidates, start=1):
                        ev_type = cand.evidence_type or "AdditionalProof"
                        if ev_type not in EVIDENCE_TYPES:
                            ev_type = "AdditionalProof"
                        ev_item = EvidenceItem(
                            evidence_type=ev_type,
                            display_label=EVIDENCE_TYPES[ev_type]["display"],
                            original_filename=cand.original_filename,
                            standardized_filename=cand.file_path.name,
                            source_path=paths.to_relative_posix(cand.file_path),
                            sequence=seq_i,
                            ocr_engine=cand.ocr_result.engine if cand.ocr_result else None,
                            raw_ocr_text=cand.ocr_result.raw_text if cand.ocr_result else None,
                        )
                        ev_pairs.append((ev_item, cand.file_path))
                        if cand.parsed and cand.ocr_result:
                            ocr_bundle.append((ev_type, cand.parsed, cand.ocr_result))

                    proposal_data = extract_group_proposal(ocr_bundle) if ocr_bundle else None
                    _interactive_record_transaction(
                        paths,
                        registry,
                        catalog,
                        source_files=ev_pairs,
                        prefill_account=acc,
                        ocr_proposal=proposal_data,
                        prefill_tx_id=grp.reserved_tx_id,
                    )
                break


def _interactive_process_single_bank_statement(
    paths: ProjectPaths,
    registry: AccountRegistry,
    acc: AccountRecord,
    stmt_path: Path,
    ocr_result: Optional[OCRRawResult] = None,
) -> None:
    insp = inspect_bank_statement(paths, registry, acc.account_id, stmt_path, ocr_result=ocr_result)
    print("\n--- Bank Statement Verification ---")
    print(json.dumps(insp.to_dict(), indent=2))
    if insp.is_duplicate or not insp.file_valid:
        print("Statement cannot be finalized automatically; leaving untouched in Z-Raw.")
        return

    if insp.period_start is None or insp.period_end is None:
        print("Statement period could not be extracted automatically.")
        p_start = _prompt_date_required("Verified Statement Period Start Date (YYYY-MM-DD)")
        p_end = _prompt_date_required("Verified Statement Period End Date (YYYY-MM-DD)")
        insp = inspect_bank_statement(
            paths,
            registry,
            acc.account_id,
            stmt_path,
            ocr_result=ocr_result,
            period_start_override=p_start,
            period_end_override=p_end,
        )

    chosen_year = insp.covered_years[0]
    if insp.spans_multiple_years:
        print(f"Statement spans multiple years: {insp.covered_years}. Select primary storage year:")
        cy = _prompt_int("Primary Year", required=True, allowed_values=list(insp.covered_years))
        assert cy is not None
        chosen_year = cy

    if _prompt_yes_no(f"Approve immutable filing into {acc.display_name}/{chosen_year}/Bank Statements/?", default=False):
        res = finalize_bank_statement(paths, registry, insp, primary_year=chosen_year, approved=True)
        print(f"Finalized bank statement: {res['statement']['relative_path']}")
    else:
        print("Bank statement retained in Z-Raw.")


def _interactive_delayed_evidence_cleanup(paths: ProjectPaths, registry: AccountRegistry) -> None:
    # First check any interrupted cleanup journals (Audit Round 2 Section 6)
    pending_journals = list_pending_cleanup_journals(paths)
    if pending_journals:
        print(f"\nFound {len(pending_journals)} interrupted evidence cleanup journal(s):")
        for idx, pj in enumerate(pending_journals, start=1):
            jp = paths.resolve_relative(pj["_journal_rel"])
            st = inspect_cleanup_journal_state(paths, registry, jp)
            print(f"  [{idx}] {pj['_journal_rel']} | Tx {st['transaction_id']} ({st['account_id']}) | can_resume={st['can_resume_safely']}")
            print(f"      already_deleted={st['already_deleted']} | present_unchanged={st['present_unchanged']} | changed={st['present_changed']} | missing={st['unexpectedly_missing']}")
        if _prompt_yes_no("Attempt safe resume on pending cleanup journal(s)?", default=True):
            for pj in pending_journals:
                jp = paths.resolve_relative(pj["_journal_rel"])
                try:
                    res = resume_evidence_cleanup(paths, registry, jp)
                    print(f"Resumed cleanup cleanly: {res['deleted_raw_files']}")
                except Exception as exc:
                    print(f"Cleanup resume halted cleanly: {exc}")

    retained = discover_retained_raw_evidence(paths, registry)
    if not retained:
        print("\nNo already-committed retained raw evidence found in any Z-Raw folder.")
        return
    print(f"\nFound {len(retained)} already-committed raw file(s) retained in Z-Raw:")
    by_tx: Dict[Tuple[str, str], List[Dict[str, Any]]] = {}
    for item in retained:
        by_tx.setdefault((item["transaction_id"], item["account_id"]), []).append(item)

    keys = sorted(by_tx.keys())
    for idx, (tid, aid) in enumerate(keys, start=1):
        files = by_tx[(tid, aid)]
        print(f"  [{idx}] Tx {tid} ({files[0]['account_display']}): {[f['filename'] for f in files]}")
    print("  [0] Return")
    sel = _prompt_menu_choice(len(keys))
    if sel == 0:
        return

    tid, aid = keys[sel - 1]
    files = by_tx[(tid, aid)]
    html_rel = files[0]["html_proof_relative_path"]
    html_sha = files[0]["html_proof_sha256"]
    _open_file_in_viewer(paths.resolve_relative(html_rel))
    del_code = html_sha[:8].upper()
    print(f"\nInspect finalized HTML proof: {html_rel}")
    print(f"To approve deleting these verified raw file(s) WITHOUT recommitting Tx {tid}, type: DELETE {del_code}")
    conf = input("> ").strip()
    raw_hashes = {f["raw_relative_path"]: f["sha256"] for f in files}
    ext_backup_override: Optional[str] = None
    if resolve_external_backup_root(paths, registry) is None:
        print("\nNOTE: No External Backup Root is configured in Account Registry or environment.")
        ext_backup_override = _prompt(
            "Path to mounted external backup copy of Money and Accounting (leave blank to abort deletion)",
            "",
        ) or None
    appr = record_owner_deletion_approval(
        paths,
        transaction_id=tid,
        account_id=aid,
        html_proof_relative_path=html_rel,
        html_proof_sha256=html_sha,
        raw_file_hashes=raw_hashes,
        owner_confirmation_text=conf,
        interactive_confirmed=True,
    )
    res = delete_approved_raw_evidence(
        paths,
        registry,
        transaction_id=tid,
        account_id=aid,
        approval_id=appr["approval_id"],
        external_backup_root=ext_backup_override,
    )
    cleanup_proposal_and_approval(paths, approval_id=appr["approval_id"])
    print(f"Deleted verified raw evidence: {res['deleted_raw_files']}")


def _interactive_account_management(
    paths: ProjectPaths, registry: AccountRegistry, catalog: CategoryCatalog
) -> None:
    while True:
        print(
            "\nACCOUNT MANAGEMENT\n\n"
            "[1] View All Accounts\n"
            "[2] Add Bank Account / Replacement Account\n"
            "[3] Add Physical Cash Currency\n"
            "[4] Add Currency to Existing Institution\n"
            "[5] Close Account (With Full Closing Position Reconciliation)\n"
            "[6] Reactivate Account\n"
            "[7] Rename Account\n"
            "[0] Return to Main Menu"
        )
        choice = _prompt_menu_choice(7)
        if choice == 0:
            return
        try:
            if choice == 1:
                print("\nRegistered Accounts:")
                for acc in registry.list_accounts(include_closed=True):
                    print(
                        f"  {acc.account_id} | {acc.institution} / {acc.account_name} "
                        f"| {acc.currency} | {acc.status} | Folder: {acc.relative_folder}"
                    )
            elif choice == 2:
                inst = _prompt("Institution Name", required=True)
                acc_name = _prompt("Account Name", "Main Account")
                ccy = _prompt("Currency Code (e.g. USD, EUR, JPY)", required=True).upper()
                acc_type = _prompt("Account Type (Bank / E-Wallet)", "Bank")
                if _prompt_yes_no(f"Approve creating {inst} - {acc_name} ({ccy})?"):
                    rec = registry.add_account(inst, acc_name, ccy, account_type=acc_type, approved=True)
                    print(f"Created {rec.account_id}: {rec.display_name} -> {rec.relative_folder}")
            elif choice == 3:
                ccy = _prompt("Currency Code (e.g. USD, EUR, GBP)", required=True).upper()
                full = _prompt("Currency Full Name", ccy)
                if _prompt_yes_no(f"Approve adding Physical Cash ({ccy})?"):
                    rec = registry.add_physical_cash_currency(ccy, full, approved=True)
                    print(f"Created {rec.account_id}: {rec.display_name} -> {rec.relative_folder}")
            elif choice == 4:
                inst = _prompt("Existing Institution Name (e.g. Multi-Currency Bank)", required=True)
                ccy = _prompt("New Currency Code (e.g. EUR)", required=True).upper()
                if _prompt_yes_no(f"Approve adding {ccy} balance to {inst}?"):
                    rec = registry.add_currency_to_existing_institution(inst, ccy, approved=True)
                    print(f"Created {rec.account_id}: {rec.display_name} -> {rec.relative_folder}")
            elif choice == 5:
                acc = _select_account_interactive(registry, "Select Account to Close", include_closed=False)
                if not acc:
                    continue
                pos = registry.inspect_account_closing_position(acc.account_id)
                print("\n--- ACCOUNT CLOSING POSITION RECONCILIATION ---")
                print(json.dumps(pos, indent=2, ensure_ascii=False))
                if pos["is_physical_cash"]:
                    print("NOTE: Physical Cash currencies remain Active even when their balance is 0.00.")
                    if not _prompt_yes_no("Override and close Physical Cash currency anyway?", default=False):
                        continue
                if not pos["is_zero_balance"]:
                    print(
                        f"\nAccount still holds a non-zero balance of {pos['actual_balance']} {pos['currency']}. "
                        "Cannot silently zero balance."
                    )
                    if _prompt_yes_no(
                        "Record a legitimate closing movement now (transfer / cash withdrawal / bank charge)?",
                        default=True,
                    ):
                        _interactive_record_transaction(paths, registry, catalog, prefill_account=acc)
                        pos = registry.inspect_account_closing_position(acc.account_id)
                        print("\n--- UPDATED CLOSING POSITION ---")
                        print(json.dumps(pos, indent=2, ensure_ascii=False))
                    if not pos["is_zero_balance"]:
                        print("Account balance is still non-zero; closure aborted cleanly.")
                        continue
                allow_obs = False
                if pos["outstanding_obligations"]:
                    allow_obs = _prompt_yes_no(
                        f"Acknowledge {len(pos['outstanding_obligations'])} open obligation(s) and proceed?",
                        default=False,
                    )
                allow_raw = False
                if pos["retained_raw_files"]:
                    allow_raw = _prompt_yes_no(
                        f"Acknowledge {len(pos['retained_raw_files'])} retained raw file(s) and proceed?",
                        default=False,
                    )
                if _prompt_yes_no(f"Approve closing {acc.account_id} ({acc.display_name})?", default=False):
                    close_dt = _prompt_date_required("Verified Closing Date (YYYY-MM-DD)").isoformat()
                    note = _prompt("Reconciliation note", "")
                    rec = registry.close_account(
                        acc.account_id,
                        closing_date=close_dt,
                        reconciled_balance_note=note,
                        approved=True,
                        allow_open_obligations=allow_obs,
                        allow_retained_raw=allow_raw,
                        confirm_close_physical_cash=pos["is_physical_cash"],
                    )
                    print(f"Closed {rec.account_id}. Historical folder and records preserved.")
            elif choice == 6:
                acc = _select_account_interactive(registry, "Select Closed Account to Reactivate", include_closed=True)
                if acc and _prompt_yes_no(f"Confirm same account & reactivate {acc.account_id}?"):
                    reason = _prompt("Reason for reactivation", "")
                    rec = registry.reactivate_account(acc.account_id, reason=reason, approved=True)
                    print(f"Reactivated {rec.account_id}: {rec.display_name}")
            elif choice == 7:
                acc = _select_account_interactive(registry, "Select Account to Rename", include_closed=True)
                if acc:
                    new_name = _prompt("New Account Name", acc.account_name)
                    new_disp = _prompt("New Display Name", acc.display_name)
                    if _prompt_yes_no(f"Approve renaming {acc.account_id} to '{new_disp}'?"):
                        rec = registry.rename_account(acc.account_id, new_name, new_disp, approved=True)
                        print(f"Renamed {rec.account_id} -> {rec.display_name}")
        except Exception as exc:
            print(f"ERROR: {exc}")


def _interactive_pending_hold_management(paths: ProjectPaths, registry: AccountRegistry) -> None:
    """Record, release, expire, or inspect pending card authorizations in the manual workflow."""
    print("\n[1] Record a card authorization hold\n[2] Void / release unused hold\n[3] Expire a hold\n[4] Show holds and available-cash estimate\n[0] Cancel")
    action = _prompt_menu_choice(4)
    if action == 0:
        return
    acc = _select_account_interactive(registry, "Select Account for Pending Hold")
    if acc is None:
        return
    if action == 4:
        print(json.dumps(summarize_pending_holds(paths, registry, account_id=acc.account_id), indent=2, ensure_ascii=False))
        return
    hold_id = _prompt("Pending Authorization ID", required=True)
    if action == 1:
        amount = _prompt_money(f"Authorized Amount ({acc.currency})", required=True, min_value=Decimal("0.01"))
        assert amount is not None
        auth_date = _prompt_date_required("Authorization Date (YYYY-MM-DD)")
        merchant = _prompt("Merchant", "")
        expires_on_raw = _prompt("Expiration Date (YYYY-MM-DD, leave blank if unknown)", "")
        expires_on = date.fromisoformat(expires_on_raw) if expires_on_raw else None
        hold_kind = _prompt("Hold Kind", default="card_authorization", required=True)
        service_date_raw = _prompt("Service Date (YYYY-MM-DD, leave blank if same as authorization)", "")
        service_date = date.fromisoformat(service_date_raw) if service_date_raw else None
        result = authorize_pending_hold(
            paths, registry, acc.account_id, amount, hold_id=hold_id,
            auth_date=auth_date, merchant=merchant, expires_on=expires_on,
            hold_kind=hold_kind, service_date=service_date,
        )
    elif action == 2:
        reason = _prompt("Reason for void / release", "")
        result = void_pending_hold(paths, registry, acc.account_id, hold_id, reason=reason)
    else:
        reason = _prompt("Reason for expiration", "")
        result = expire_pending_hold(paths, registry, acc.account_id, hold_id, reason=reason)
    print(json.dumps(result, indent=2, ensure_ascii=False))


def run_interactive_menu(
    root_dir: Optional[str | Path] = None,
    ocr_engine: Optional[LocalOCREngine] = None,
) -> int:
    paths = ProjectPaths.discover(root_dir)
    registry = AccountRegistry(paths)
    catalog = CategoryCatalog.load(paths.categories_md)

    while True:
        print(
            "\n"
            "====================================\n"
            "MONEY AND ACCOUNTING\n"
            "====================================\n"
            "[1] Process Raw Evidence\n"
            "[2] Resume Pending Transaction\n"
            "[3] Record Transaction Manually\n"
            "[4] Verify Existing Records\n"
            "[5] Synchronize Master Records\n"
            "[6] Account Management\n"
            "[7] Review & Clean Up Retained Raw Evidence\n"
            "[8] Process Bank Statements\n"
            "[9] Financial Intelligence & Charts (Read-Only)\n"
            "[10] Ledger Setup / Migrate Canonical Start Date\n"
            "[11] Pending Card Holds\n"
            "[0] Exit"
        )
        choice = _prompt_menu_choice(11)
        if choice == 0:
            print("Goodbye.")
            return 0
        try:
            if choice == 1:
                _interactive_process_raw(paths, registry, catalog, ocr_engine=ocr_engine)
            elif choice == 2:
                rec = inspect_and_recover_interruption(paths, registry, auto_rollback_incomplete=False)
                print(json.dumps(rec, indent=2, ensure_ascii=False))
                if rec["interrupted_found"] and not rec.get("halt_required"):
                    if _prompt_yes_no("Execute safe recovery/rollback on interrupted checkpoints now?", default=False):
                        rec2 = inspect_and_recover_interruption(paths, registry, auto_rollback_incomplete=True)
                        print(json.dumps(rec2, indent=2, ensure_ascii=False))
            elif choice == 3:
                _interactive_record_transaction(paths, registry, catalog)
            elif choice == 4:
                tx_id = _prompt("Transaction ID to verify (leave blank to verify ALL)", "")
                if tx_id:
                    print(json.dumps(verify_transaction_integrity(paths, registry, tx_id), indent=2))
                else:
                    print(json.dumps(verify_all_records(paths, registry), indent=2))
            elif choice == 5:
                years = discover_available_years(paths, registry)
                for y in years:
                    try:
                        res = synchronize_master_workbook(paths, registry, y)
                        print(json.dumps(res, indent=2))
                    except ManualMasterEditError as exc:
                        print(f"\nMANUAL MASTER EDIT DETECTED FOR {y}: {exc}")
                        mp = paths.master_workbook(y)
                        cur_sha = sha256_file(mp)
                        exp_sha = registry.get_master_sync_hashes().get(str(y), "")
                        phrase = f"OVERWRITE MASTER {y} {cur_sha[:8].upper()}"
                        print(f"To approve rebuilding Master {y} from canonical account workbooks, type exactly: {phrase}")
                        conf = input("> ").strip()
                        if conf:
                            m_appr = record_owner_master_overwrite_approval(
                                paths,
                                year=y,
                                current_master_sha256=cur_sha,
                                expected_master_sha256=exp_sha,
                                owner_confirmation_text=conf,
                                interactive_confirmed=True,
                            )
                            res = synchronize_master_workbook(
                                paths, registry, y, master_overwrite_approval_id=m_appr["approval_id"]
                            )
                            cleanup_proposal_and_approval(paths, approval_id=m_appr["approval_id"])
                            print(json.dumps(res, indent=2))
            elif choice == 6:
                _interactive_account_management(paths, registry, catalog)
            elif choice == 7:
                _interactive_delayed_evidence_cleanup(paths, registry)
            elif choice == 8:
                acc = _select_account_interactive(registry, "Select Account for Bank Statement")
                if acc:
                    raw_dir = paths.account_raw_dir(acc.relative_folder)
                    files = (
                        sorted(p for p in raw_dir.iterdir() if p.is_file() and not p.name.startswith("."))
                        if raw_dir.exists()
                        else []
                    )
                    for i, fp in enumerate(files, start=1):
                        print(f"  [{i}] {fp.name}")
                    print("  [0] Cancel")
                    sel = _prompt_menu_choice(len(files))
                    if sel > 0:
                        ocr = ocr_engine or LocalOCREngine(paths)
                        ocr_res = ocr.run_ppocr(files[sel - 1])
                        _interactive_process_single_bank_statement(paths, registry, acc, files[sel - 1], ocr_res)
            elif choice == 9:
                ds = load_intelligence_dataset(paths, registry)
                rep = generate_full_intelligence_report(ds)
                print(
                    f"\nFinancial Intelligence generated (as of {rep['as_of_date']}, "
                    f"{rep['canonical_transactions_analyzed']} canonical transactions analyzed)."
                )
                if _prompt_yes_no("Export derived HTML/SVG + Excel Charts + JSON report to Master Records/Reports/?", default=True):
                    bundle = export_full_report_bundle(rep, paths.master_records_dir / "Reports")
                    print(json.dumps(bundle, indent=2, ensure_ascii=False))
                else:
                    print(json.dumps(rep, indent=2, ensure_ascii=False))
            elif choice == 10:
                if not paths.account_registry.exists():
                    print("\n--- INITIALIZE NEW LEDGER ---")
                    start_dt = _prompt_date_required("Canonical Accounting Start Date (YYYY-MM-DD)")
                    tz_in = _prompt("Optional Ledger Default Timezone (e.g. UTC, America/New_York — blank to skip)", "") or None
                    if _prompt_yes_no(
                        f"Initialize empty ledger starting {start_dt.isoformat()} (timezone={tz_in or 'unset'})?",
                        default=True,
                    ):
                        init_res = initialize_ledger(
                            paths, canonical_start_date=start_dt, default_timezone=tz_in
                        )
                        print(json.dumps(init_res, indent=2, ensure_ascii=False))
                else:
                    print("\n--- MIGRATE / RECONCILE CANONICAL ACCOUNTING START DATE ---")
                    compat = registry.check_ledger_compatibility()
                    print(json.dumps(compat, indent=2, ensure_ascii=False))
                    target_dt = _prompt_date_required("Target Canonical Accounting Start Date (YYYY-MM-DD)")
                    preview = registry.preview_start_date_migration(target_dt)
                    print("\nReconciliation Preview:")
                    print(json.dumps(preview, indent=2, ensure_ascii=False))
                    if preview["ok"] and _prompt_yes_no(
                        f"Approve migrating Canonical Accounting Start Date to {target_dt.isoformat()}?",
                        default=False,
                    ):
                        reason = _prompt("Reason for migration (audit log)", "")
                        mig_res = registry.migrate_canonical_start_date(
                            target_dt, approved=True, reason=reason
                        )
                        print(json.dumps(mig_res, indent=2, ensure_ascii=False))
            elif choice == 11:
                _interactive_pending_hold_management(paths, registry)
        except Exception as exc:
            print(f"\nERROR: {exc}")


# =============================================================================
# Excel-Canonical Full Audit & Genuine-Approval Automation CLI
# =============================================================================


def verify_all_records(paths: ProjectPaths, registry: AccountRegistry) -> Dict[str, Any]:
    """Read-only single-pass O(N) verification anchored strictly to CANONICAL EXCEL workbooks."""
    return verify_all_canonical_records(paths, registry)


def prepare_commit_proposal_from_payload(
    paths: ProjectPaths,
    registry: AccountRegistry,
    catalog: CategoryCatalog,
    payload: Dict[str, Any],
    *,
    operator_mode: str = "ai_assisted",
    reserve_tx_id: bool = True,
) -> Dict[str, Any]:
    """Concurrency-safe Step 1 (`prepare`): validates payload, reserves a unique global canonical
    Transaction ID under `ExecutionLock` (if canonical and not already supplied/reserved), and
    persists a complete normalized proposal bound to canonical operation, evidence hashes & state!
    """
    with ExecutionLock(paths.temporary_dir, owner_script="Transaction.py", wait_timeout=5.0):
        assert_no_unresolved_recovery_state(paths, operation="prepare commit proposal")
        registry.assert_ledger_compatible(operation="prepare commit proposal")
        working_payload = json.loads(json.dumps(payload))
        explicit_id = bool(str(working_payload.get("transaction_id") or "").strip())

        scan = scan_canonical_workbooks(paths, registry, use_derived_cache=True)
        scan_issues = list(scan.get("errors") or []) + list(scan.get("missing_workbooks") or [])
        if scan_issues and not explicit_id:
            raise CanonicalIntegrityError(
                f"Incomplete canonical transaction scan ({len(scan_issues)} missing/unreadable workbook(s)): "
                + "; ".join(scan_issues),
                errors=scan_issues,
            )
        registry.assert_ledger_compatible(
            operation="prepare commit proposal",
            check_records=True,
            canonical_txs=scan["occurrences"],
        )

        tx, ev_pairs, cp_tx, settlements, opts = build_transaction_from_payload(
            paths,
            registry,
            working_payload,
            canonical_txs=scan["occurrences"],
            _pre_scanned_workbooks=scan,
        )
        preview = _preview_built_tx(
            paths, registry, catalog, tx, ev_pairs, cp_tx, settlements, opts, canonical_scan=scan
        )
        if not preview["validation"]["ok"]:
            raise ValueError(
                f"Cannot create commit proposal while validation errors exist: "
                f"{preview['validation']['errors']}"
            )

        if reserve_tx_id and tx.is_canonical and not explicit_id:
            ev_hashes_sorted = sorted(sha256_file(p) for _, p in ev_pairs if p.exists())
            fp_src = (
                f"{tx.account_id}:{'|'.join(ev_hashes_sorted)}"
                if ev_hashes_sorted
                else f"prep:{tx.account_id}:{tx.local_date.isoformat()}:{tx.observed_time_display()}:{tx.verified_total}:{tx.title}:{hashlib.sha256(json.dumps(working_payload, sort_keys=True).encode('utf-8')).hexdigest()[:16]}"
            )
            fp = hashlib.sha256(fp_src.encode("utf-8")).hexdigest()[:32]
            reserved_id = registry.reserve_transaction_number(
                account_id=tx.account_id,
                source_fingerprint=fp,
                local_date_str=tx.local_date.isoformat(),
                local_time_str=tx.observed_time_display(),
                original_filenames=[ev.original_filename for ev, _ in ev_pairs],
                canonical_txs=scan["occurrences"],
            )
            working_payload["transaction_id"] = reserved_id
            if reserved_id != tx.transaction_id:
                tx, ev_pairs, cp_tx, settlements, opts = build_transaction_from_payload(
                    paths,
                    registry,
                    working_payload,
                    canonical_txs=scan["occurrences"],
                    _pre_scanned_workbooks=scan,
                )
                preview = _preview_built_tx(
                    paths, registry, catalog, tx, ev_pairs, cp_tx, settlements, opts, canonical_scan=scan
                )

        canonical_op, ev_hashes = build_canonical_approval_document(
            paths,
            tx,
            ev_pairs,
            counterparty_tx=cp_tx,
            additional_legs=opts.get("additional_legs") or None,
            settlement_targets=settlements,
            opening_balance_if_uninitialized=opts["opening_balance"],
            counterparty_opening_balance=opts["counterparty_opening_balance"],
            additional_opening_balances=opts.get("additional_opening_balances") or None,
            start_new_income_cycle=opts["start_new_income_cycle"],
            previous_income_cycle=opts["previous_income_cycle"],
        )
        state_snap = capture_canonical_state_snapshot(
            paths,
            registry,
            tx,
            counterparty_tx=cp_tx,
            additional_legs=opts.get("additional_legs") or None,
            settlement_targets=settlements,
            _pre_scanned_workbooks=scan,
        )
        return create_commit_proposal(
            paths,
            working_payload,
            preview,
            prepared_by=operator_mode,
            canonical_operation=canonical_op,
            evidence_hashes=ev_hashes,
            state_snapshot=state_snap,
        )


def run_cli_command(args: argparse.Namespace) -> Dict[str, Any]:
    paths = ProjectPaths.discover(args.root)
    cmd = args.command

    if cmd == "init-ledger":
        if not args.start_date:
            raise ValueError("Initializing a ledger requires '--start-date YYYY-MM-DD'.")
        return initialize_ledger(
            paths,
            canonical_start_date=args.start_date,
            default_timezone=args.timezone,
        )

    registry = AccountRegistry(paths)
    if cmd == "migrate-start-date":
        if not args.start_date:
            raise ValueError("Migrating canonical start date requires '--start-date YYYY-MM-DD'.")
        if not args.approve:
            return registry.preview_start_date_migration(args.start_date)
        return registry.migrate_canonical_start_date(
            args.start_date,
            approved=True,
            reason=args.reason or "",
        )

    catalog = CategoryCatalog.load(paths.categories_md)

    if cmd == "status":
        compat = registry.check_ledger_compatibility()
        if not compat["ok"] and not paths.account_registry.exists():
            return {
                "ok": False,
                "os": detect_os_family(),
                "project_root": str(paths.root),
                "canonical_start_date": None,
                "ledger_timezone": None,
                "ledger_compatibility": compat,
                "accounts": [],
                "open_obligations": [],
                "pending_checkpoints": list_pending_checkpoints(paths),
                "pending_cleanup_journals": list_pending_cleanup_journals(paths),
                "retained_committed_raw_evidence": [],
                "integrity_errors": list(compat["errors"]),
            }
        open_obs, ob_errors = find_all_obligations_detailed(paths, registry, only_open=True)
        retained_ev, ret_errors = discover_retained_raw_evidence_detailed(paths, registry)
        integrity_errors = list(dict.fromkeys([*compat["errors"], *ob_errors, *ret_errors]))
        return {
            "ok": len(integrity_errors) == 0,
            "os": detect_os_family(),
            "project_root": str(paths.root),
            "canonical_start_date": compat["canonical_start_date"],
            "ledger_timezone": compat["ledger_timezone"],
            "ledger_compatibility": compat,
            "accounts": [a.to_dict() for a in registry.list_accounts(include_closed=True)],
            "open_obligations": [
                {
                    "tx_id": o["transaction_id"],
                    "account_id": o["account_id"],
                    "obligation": o["obligation"].to_dict(),
                }
                for o in open_obs
            ],
            "pending_checkpoints": list_pending_checkpoints(paths),
            "pending_cleanup_journals": list_pending_cleanup_journals(paths),
            "retained_committed_raw_evidence": retained_ev,
            "pending_holds": summarize_pending_holds(paths, registry)["by_account"],
            "integrity_errors": integrity_errors,
        }

    if cmd == "categories":
        return {
            "ok": True,
            "source": paths.to_relative_posix(catalog.source_path),
            "categories": [
                {
                    "name": c.name,
                    "provisional": c.provisional,
                    "subcategories": [s.name for s in c.subcategories],
                }
                for c in catalog.list_categories()
            ],
        }

    if cmd == "raw-scan":
        return raw_module.process_raw_folders(root_dir=paths.root, dry_run=args.dry_run)

    if cmd == "preview":
        payload = json.loads(Path(args.payload).read_text(encoding="utf-8"))
        tx, ev_pairs, cp_tx, settlements, opts = build_transaction_from_payload(paths, registry, payload)
        return _preview_built_tx(paths, registry, catalog, tx, ev_pairs, cp_tx, settlements, opts)

    if cmd == "prepare":
        payload = json.loads(Path(args.payload).read_text(encoding="utf-8"))
        prop = prepare_commit_proposal_from_payload(
            paths, registry, catalog, payload, operator_mode=args.operator_mode
        )
        return {
            "ok": True,
            "proposal_id": prop["proposal_id"],
            "transaction_id": prop["transaction_id"],
            "payload_sha256": prop["payload_sha256"],
            "operation_sha256": prop["operation_sha256"],
            "evidence_hashes": prop["evidence_hashes"],
            "next_step": f"Owner must interactively run: Transaction.py --command owner-approve-commit --proposal-id {prop['proposal_id']}",
            "preview": prop["preview"],
        }

    if cmd == "review-proposal":
        prop = load_proposal(paths, args.proposal_id)
        return {"ok": True, "proposal": prop}

    if cmd == "owner-approve-commit":
        prop = load_proposal(paths, args.proposal_id)
        code = prop["payload_sha256"][:8].upper()
        print(json.dumps(prop["preview"], indent=2, ensure_ascii=False))
        print(f"\nProposal ID: {prop['proposal_id']} | Operation Digest: {prop['payload_sha256']}")
        print(f"Type exactly 'APPROVE {code}' to authorize committing this transaction:")
        conf = input("> ").strip()
        appr = record_owner_commit_approval(
            paths, prop["proposal_id"], owner_confirmation_text=conf, interactive_confirmed=True
        )
        return {"ok": True, "approval": appr}

    if cmd == "commit":
        if not args.approval_id:
            raise PermissionError(
                "Missing required '--approval-id'. Automated callers cannot self-approve commits. "
                "First run '--command prepare --payload ...', then have the owner run "
                "'--command owner-approve-commit --proposal-id ...'."
            )
        if args.proposal_id:
            prop = load_proposal(paths, args.proposal_id)
            payload = prop["payload"]
        elif args.payload:
            payload = json.loads(Path(args.payload).read_text(encoding="utf-8"))
        else:
            raise ValueError("Provide '--proposal-id' or '--payload' together with '--approval-id'.")

        assert_no_unresolved_recovery_state(paths, operation="commit transaction via CLI")
        if not args.request_id:
            verify_commit_approval(paths, args.approval_id, payload)
        tx, ev_pairs, cp_tx, settlements, opts = build_transaction_from_payload(paths, registry, payload)
        res = commit_transaction(
            paths=paths,
            registry=registry,
            catalog=catalog,
            tx=tx,
            source_evidence_files=ev_pairs,
            commit_approval_id=args.approval_id,
            deletion_approval_id=None,
            counterparty_tx=cp_tx,
            additional_legs=opts.get("additional_legs") or None,
            settlement_targets=settlements,
            opening_balance_if_uninitialized=opts["opening_balance"],
            counterparty_opening_balance=opts["counterparty_opening_balance"],
            additional_opening_balances=opts.get("additional_opening_balances") or None,
            start_new_income_cycle=opts["start_new_income_cycle"],
            previous_income_cycle=opts["previous_income_cycle"],
            operator_mode=args.operator_mode,
            request_id=args.request_id,
            expected_ledger_revision=args.expected_ledger_revision,
            expected_registry_sha256=args.expected_registry_sha256,
        )
        if not res.get("idempotent_replay"):
            cleanup_proposal_and_approval(paths, proposal_id=args.proposal_id, approval_id=args.approval_id)
        return res

    if cmd == "retained-evidence":
        retained_ev, ret_errors = discover_retained_raw_evidence_detailed(paths, registry)
        return {
            "ok": len(ret_errors) == 0,
            "retained": retained_ev,
            "integrity_errors": ret_errors,
        }

    if cmd == "owner-approve-delete":
        retained = [
            r
            for r in discover_retained_raw_evidence(paths, registry)
            if r["transaction_id"] == args.tx_id and r["account_id"] == args.account_id
        ]
        if not retained:
            raise FileNotFoundError(
                f"No retained verified raw evidence found for Tx {args.tx_id} ({args.account_id})."
            )
        html_rel = retained[0]["html_proof_relative_path"]
        html_sha = retained[0]["html_proof_sha256"]
        _open_file_in_viewer(paths.resolve_relative(html_rel))
        del_code = html_sha[:8].upper()
        print(f"HTML Proof: {html_rel} (SHA-256: {html_sha})")
        print(f"Raw files to delete: {[r['raw_relative_path'] for r in retained]}")
        print(f"Type exactly 'DELETE {del_code}' to approve deletion:")
        conf = input("> ").strip()
        appr = record_owner_deletion_approval(
            paths,
            transaction_id=args.tx_id,
            account_id=args.account_id,
            html_proof_relative_path=html_rel,
            html_proof_sha256=html_sha,
            raw_file_hashes={r["raw_relative_path"]: r["sha256"] for r in retained},
            owner_confirmation_text=conf,
            interactive_confirmed=True,
        )
        return {"ok": True, "approval": appr}

    if cmd == "cleanup-evidence":
        if not args.approval_id:
            raise PermissionError(
                "Missing required '--approval-id'. Obtain owner deletion approval interactively via "
                "'--command owner-approve-delete' first."
            )
        res = delete_approved_raw_evidence(
            paths,
            registry,
            transaction_id=args.tx_id,
            account_id=args.account_id,
            approval_id=args.approval_id,
            external_backup_root=args.external_backup_root,
        )
        cleanup_proposal_and_approval(paths, approval_id=args.approval_id)
        return res

    if cmd == "resume-cleanup":
        journals = list_pending_cleanup_journals(paths)
        if not journals:
            return {"ok": True, "resumed": [], "message": "No pending cleanup journals found."}
        results = []
        for pj in journals:
            jp = paths.resolve_relative(pj["_journal_rel"])
            results.append(
                resume_evidence_cleanup(
                    paths, registry, jp, external_backup_root=args.external_backup_root
                )
            )
        return {"ok": True, "resumed": results}

    if cmd == "owner-approve-master-overwrite":
        if not args.year:
            raise ValueError("Provide '--year <YYYY>' for owner-approve-master-overwrite.")
        mp = paths.master_workbook(args.year)
        if not mp.exists():
            raise FileNotFoundError(f"Master workbook not found for year {args.year}: {mp}")
        cur_sha = sha256_file(mp)
        exp_sha = registry.get_master_sync_hashes().get(str(args.year), "")
        phrase = f"OVERWRITE MASTER {args.year} {cur_sha[:8].upper()}"
        print(f"Master {args.year} current SHA-256: {cur_sha} (expected: {exp_sha or 'NONE'})")
        print(f"Type exactly '{phrase}' to authorize overwriting Master {args.year}:")
        conf = input("> ").strip()
        appr = record_owner_master_overwrite_approval(
            paths,
            year=args.year,
            current_master_sha256=cur_sha,
            expected_master_sha256=exp_sha,
            owner_confirmation_text=conf,
            interactive_confirmed=True,
        )
        return {"ok": True, "approval": appr}

    if cmd == "inspect-statement":
        src = Path(args.statement_file) if Path(args.statement_file).is_absolute() else paths.resolve_relative(args.statement_file)
        insp = inspect_bank_statement(
            paths,
            registry,
            args.account_id,
            src,
            period_start_override=date.fromisoformat(args.period_start) if args.period_start else None,
            period_end_override=date.fromisoformat(args.period_end) if args.period_end else None,
        )
        return {"ok": True, "inspection": insp.to_dict()}

    if cmd == "preview-statement-csv":
        if not args.account_id or not args.statement_file:
            raise ValueError("Provide '--account-id' and '--statement-file' for preview-statement-csv.")
        src = Path(args.statement_file) if Path(args.statement_file).is_absolute() else paths.resolve_relative(args.statement_file)
        col_map = json.loads(args.column_mapping) if args.column_mapping else None
        res = preview_statement_csv(
            paths,
            registry,
            args.account_id,
            src,
            delimiter=args.delimiter,
            decimal_separator=args.decimal_separator or ".",
            thousands_separator=args.thousands_separator,
            date_format=args.date_format,
            column_mapping=col_map,
            opening_balance=quantize_money(args.opening_balance) if args.opening_balance is not None else None,
            closing_balance=quantize_money(args.closing_balance) if args.closing_balance is not None else None,
        )
        return {"ok": True, **res}

    if cmd == "import-statement-movements":
        if not args.account_id or not args.statement_file or not args.period_start or not args.period_end:
            raise ValueError(
                "Provide '--account-id', '--statement-file', '--period-start', and '--period-end' "
                "for import-statement-movements."
            )
        src = Path(args.statement_file) if Path(args.statement_file).is_absolute() else paths.resolve_relative(args.statement_file)
        col_map = json.loads(args.column_mapping) if args.column_mapping else None
        res = import_statement_movements(
            paths,
            registry,
            args.account_id,
            src,
            period_start=date.fromisoformat(args.period_start),
            period_end=date.fromisoformat(args.period_end),
            opening_balance=quantize_money(args.opening_balance) if args.opening_balance is not None else None,
            closing_balance=quantize_money(args.closing_balance) if args.closing_balance is not None else None,
            delimiter=args.delimiter,
            decimal_separator=args.decimal_separator or ".",
            thousands_separator=args.thousands_separator,
            date_format=args.date_format,
            column_mapping=col_map,
            supersedes_statement_id=args.supersedes_statement_id,
        )
        return {"ok": True, **res}

    if cmd == "preview-reconciliation":
        if not args.account_id or not args.statement_id:
            raise ValueError("Provide '--account-id' and '--statement-id' for preview-reconciliation.")
        explicit_allocs = None
        if args.allocations_file:
            explicit_allocs = json.loads(Path(args.allocations_file).read_text(encoding="utf-8"))
        plan = preview_statement_reconciliation(
            paths,
            registry,
            args.account_id,
            args.statement_id,
            explicit_allocations=explicit_allocs,
        )
        return {"ok": True, **plan}

    if cmd == "owner-approve-reconciliation":
        if not args.account_id or not args.statement_id:
            raise ValueError("Provide '--account-id' and '--statement-id' for owner-approve-reconciliation.")
        explicit_allocs = None
        if args.allocations_file:
            explicit_allocs = json.loads(Path(args.allocations_file).read_text(encoding="utf-8"))
        plan = preview_statement_reconciliation(
            paths,
            registry,
            args.account_id,
            args.statement_id,
            explicit_allocations=explicit_allocs,
        )
        phrase = f"RECONCILE {plan['plan_sha256'][:8].upper()}"
        print(f"Statement {args.statement_id} ({args.account_id}) reconciliation plan SHA-256: {plan['plan_sha256']}")
        print(f"Matched: {len(plan['matched'])}, Unmatched statement: {len(plan['unmatched_statement_movements'])}, Unmatched ledger: {len(plan['unmatched_ledger_txs'])}")
        print(f"Type exactly '{phrase}' to approve this reconciliation plan:")
        conf = input("> ").strip()
        appr = record_owner_statement_reconciliation_approval(
            paths,
            account_id=args.account_id,
            statement_id=args.statement_id,
            reconciliation_plan=plan,
            owner_confirmation_text=conf,
            interactive_confirmed=True,
        )
        return {"ok": True, "approval": appr, "plan_sha256": plan["plan_sha256"]}

    if cmd == "apply-reconciliation":
        if not args.account_id or not args.statement_id or not args.approval_id:
            raise ValueError("Provide '--account-id', '--statement-id', and '--approval-id' for apply-reconciliation.")
        explicit_allocs = None
        if args.allocations_file:
            explicit_allocs = json.loads(Path(args.allocations_file).read_text(encoding="utf-8"))
        plan = preview_statement_reconciliation(
            paths,
            registry,
            args.account_id,
            args.statement_id,
            explicit_allocations=explicit_allocs,
        )
        return apply_statement_reconciliation(
            paths,
            registry,
            args.account_id,
            args.statement_id,
            plan,
            approval_id=args.approval_id,
            certify_reconciled=bool(args.certify_reconciled),
        )

    if cmd == "reconcile-late-tx":
        if not args.payload:
            raise ValueError("Provide '--payload <json>' for reconcile-late-tx.")
        payload = json.loads(Path(args.payload).read_text(encoding="utf-8"))
        tx, ev_pairs, _, _, _ = build_transaction_from_payload(paths, registry, payload)
        return reconcile_late_discovered_transaction(
            paths,
            registry,
            catalog,
            tx,
            approved=bool(args.approve),
            reason=args.reason or "",
            source_evidence_files=ev_pairs,
        )

    if cmd == "pending-holds":
        return summarize_pending_holds(
            paths,
            registry,
            account_id=args.account_id,
            as_of_date=date.fromisoformat(args.as_of_date) if args.as_of_date else None,
        )

    if cmd == "pending-hold":
        if not args.account_id or not args.hold_id or not args.hold_action:
            raise ValueError("Provide '--account-id', '--hold-id', and '--hold-action authorize|void|expire'.")
        if args.hold_action == "authorize":
            if args.amount is None or not args.auth_date:
                raise ValueError("Authorizing a pending hold requires '--amount' and '--auth-date YYYY-MM-DD'.")
            return authorize_pending_hold(
                paths,
                registry,
                args.account_id,
                args.amount,
                hold_id=args.hold_id,
                auth_date=date.fromisoformat(args.auth_date),
                merchant=args.merchant or "",
                card_last4=args.card_last4,
                expires_on=date.fromisoformat(args.expires_on) if args.expires_on else None,
                hold_kind=args.hold_kind,
                service_date=date.fromisoformat(args.service_date) if args.service_date else None,
                note=args.reason or "",
            )
        if args.hold_action == "void":
            return void_pending_hold(
                paths,
                registry,
                args.account_id,
                args.hold_id,
                void_date=date.fromisoformat(args.void_date) if args.void_date else None,
                reason=args.reason or "",
            )
        return expire_pending_hold(
            paths,
            registry,
            args.account_id,
            args.hold_id,
            expired_on=date.fromisoformat(args.expired_on) if args.expired_on else None,
            reason=args.reason or "",
        )

    if cmd == "correct-tx":
        if not args.tx_id or not args.account_id or not args.year:
            raise ValueError("Provide '--tx-id', '--account-id', and '--year' for correct-tx.")
        return correct_posted_transaction(
            paths,
            registry,
            catalog,
            transaction_id=args.tx_id,
            current_account_id=args.account_id,
            current_year=int(args.year),
            new_account_id=args.new_account_id,
            new_local_date=date.fromisoformat(args.new_local_date) if args.new_local_date else None,
            new_income_cycle=args.income_cycle,
            reason=args.reason or "",
            approved=bool(args.approve),
        )

    if cmd == "record-evidence-revision":
        if not args.tx_id or not args.account_id or not args.year or not args.statement_file:
            raise ValueError(
                "Provide '--tx-id', '--account-id', '--year', and '--statement-file <revised_evidence_path>' "
                "for record-evidence-revision."
            )
        src = Path(args.statement_file) if Path(args.statement_file).is_absolute() else paths.resolve_relative(args.statement_file)
        return record_evidence_revision(
            paths,
            registry,
            transaction_id=args.tx_id,
            account_id=args.account_id,
            year=int(args.year),
            revised_file_path=src,
            note=args.reason or "",
            approved=bool(args.approve),
        )

    if cmd == "verify":
        if args.tx_id:
            return verify_transaction_integrity(paths, registry, args.tx_id, check_master=True)
        return verify_all_records(paths, registry)

    if cmd == "sync-master":
        years = [args.year] if args.year else discover_available_years(paths, registry)
        out = [
            synchronize_master_workbook(
                paths,
                registry,
                y,
                force_overwrite_manual_edit=bool(args.force_sync),
                master_overwrite_approval_id=args.master_approval_id,
            )
            for y in years
        ]
        return {"ok": True, "synced_years": out}

    if cmd == "recover":
        return inspect_and_recover_interruption(
            paths,
            registry,
            auto_rollback_incomplete=bool(args.rollback),
            external_backup_root=args.external_backup_root,
        )

    if cmd == "repair-proof-links":
        return audit_and_repair_proof_links(
            paths,
            registry,
            repair=bool(args.repair),
            approved=bool(args.approve),
        )

    if cmd == "recover-from-proof":
        if not args.proof_file:
            raise ValueError("Provide '--proof-file <html_proof_path>' for recover-from-proof.")
        proof_p = Path(args.proof_file) if Path(args.proof_file).is_absolute() else paths.resolve_relative(args.proof_file)
        json_p = (
            (Path(args.json_file) if Path(args.json_file).is_absolute() else paths.resolve_relative(args.json_file))
            if args.json_file
            else None
        )
        out_p = (
            (Path(args.output_dir) if Path(args.output_dir).is_absolute() else paths.resolve_relative(args.output_dir))
            if args.output_dir
            else None
        )
        return recover_from_proof_and_json(paths, proof_p, json_p, output_dir=out_p)

    if cmd == "accounts":
        action = args.account_action
        if action == "list":
            return {"ok": True, "accounts": [a.to_dict() for a in registry.list_accounts(include_closed=True)]}
        if action == "closing-position":
            return {"ok": True, "closing_position": registry.inspect_account_closing_position(args.account_id)}
        if action == "add-bank":
            rec = registry.add_account(
                institution=args.institution,
                account_name=args.account_name or "Main Account",
                currency=args.currency,
                account_type=args.account_type or "Bank",
                year=args.year,
                approved=bool(args.approve),
            )
            return {"ok": True, "account": rec.to_dict()}
        if action == "add-cash":
            rec = registry.add_physical_cash_currency(
                currency=args.currency,
                currency_full_name=args.account_name or args.currency,
                year=args.year,
                approved=bool(args.approve),
            )
            return {"ok": True, "account": rec.to_dict()}
        if action == "add-currency":
            rec = registry.add_currency_to_existing_institution(
                institution=args.institution,
                currency=args.currency,
                year=args.year,
                approved=bool(args.approve),
            )
            return {"ok": True, "account": rec.to_dict()}
        if action == "close":
            rec = registry.close_account(
                account_id=args.account_id,
                closing_date=args.closing_date,
                approved=bool(args.approve),
                allow_open_obligations=bool(args.allow_open_obligations),
                allow_retained_raw=bool(args.allow_retained_raw),
                confirm_close_physical_cash=bool(args.confirm_close_physical_cash),
            )
            return {"ok": True, "account": rec.to_dict()}
        if action == "reactivate":
            rec = registry.reactivate_account(account_id=args.account_id, approved=bool(args.approve))
            return {"ok": True, "account": rec.to_dict()}
        if action == "rename":
            aliases = (
                [a.strip() for a in str(args.external_aliases).split(",") if a.strip()]
                if args.external_aliases
                else None
            )
            rec = registry.rename_account(
                account_id=args.account_id,
                new_account_name=args.account_name,
                new_display_name=args.display_name,
                approved=bool(args.approve),
                new_institution=args.new_institution,
                external_account_aliases=aliases,
                effective_date=args.effective_date,
            )
            return {"ok": True, "account": rec.to_dict()}
        raise ValueError(f"Unsupported account action: {action}")

    if cmd == "intelligence":
        as_of_d = date.fromisoformat(args.as_of_date) if args.as_of_date else None
        start_d = date.fromisoformat(args.period_start) if args.period_start else None
        end_d = date.fromisoformat(args.period_end) if args.period_end else None
        ds = load_intelligence_dataset(paths, registry, as_of_date=as_of_d)
        feat = args.intel_feature or "all"
        shock_map: Optional[Dict[str, str]] = None
        if args.unexpected_expenditure:
            shock_map = {}
            for part in str(args.unexpected_expenditure).split(","):
                if ":" not in part:
                    raise ValueError(f"Expected CCY:AMOUNT in --unexpected-expenditure, got {part!r}.")
                k_ccy, v_amt = part.split(":", 1)
                shock_map[k_ccy.strip().upper()] = v_amt.strip()

        b_start_d = date.fromisoformat(args.baseline_start) if args.baseline_start else None
        b_end_d = date.fromisoformat(args.baseline_end) if args.baseline_end else None
        c_start_d = date.fromisoformat(args.comparison_start) if args.comparison_start else None
        c_end_d = date.fromisoformat(args.comparison_end) if args.comparison_end else None

        if feat == "all":
            rep = generate_full_intelligence_report(
                ds,
                income_cycle=args.income_cycle,
                year=args.year,
                start_date=start_d,
                end_date=end_d,
                account_id=args.account_id,
                currency=args.currency,
                country=args.country,
                horizon_cycles=args.horizon_cycles,
                horizon_days=args.horizon_days,
                delayed_income_days=args.delayed_income_days,
                unexpected_expenditure=shock_map,
                unexpected_expenditure_date=args.unexpected_expenditure_date,
                inflation_shock_pct=args.inflation_shock_pct,
                scenario_country=args.scenario_country,
                interval=args.interval,
                forecast_days_override=args.forecast_days,
                trip_id=args.trip_id,
                comparison_currency=args.comparison_currency,
                baseline_cycle=args.baseline_cycle,
                comparison_cycle=args.comparison_cycle,
                baseline_start=b_start_d,
                baseline_end=b_end_d,
                comparison_start=c_start_d,
                comparison_end=c_end_d,
                baseline_year=args.baseline_year,
                comparison_year=args.comparison_year,
                anomaly_mode=args.anomaly_mode,
                duplicate_window_hours=args.duplicate_window_hours,
                max_alerts=args.max_alerts,
                counterparty=args.counterparty,
                approaching_days=args.approaching_days,
                include_closed=not bool(args.open_only),
                max_obligations=args.max_obligations,
            )
            if args.export_dir:
                out_dir = paths.resolve_relative(args.export_dir)
                rep["exported_files"] = export_full_report_bundle(rep, out_dir)
            return rep
        if feat == "spending":
            return {
                "ok": True,
                **analyze_spending(
                    ds,
                    income_cycle=args.income_cycle,
                    year=args.year,
                    start_date=start_d,
                    end_date=end_d,
                    account_id=args.account_id,
                    currency=args.currency,
                    country=args.country,
                    interval=args.interval,
                ),
            }
        if feat == "spending-forecast":
            sf_res = forecast_spending(
                ds,
                currency=args.currency,
                target_cycle=args.income_cycle,
                forecast_days_override=args.forecast_days,
            )
            return {"ok": sf_res.get("status") != "target_cycle_not_found", **sf_res}
        if feat == "subscriptions":
            return {
                "ok": True,
                **analyze_subscriptions(ds, currency=args.currency, account_id=args.account_id, as_of_date=as_of_d),
            }
        if feat == "inflation":
            inf_r = analyze_personal_inflation(
                ds,
                country=args.country,
                currency=args.currency,
                as_of_date=as_of_d,
                baseline_cycle=args.baseline_cycle,
                comparison_cycle=args.comparison_cycle,
                baseline_start=b_start_d,
                baseline_end=b_end_d,
                comparison_start=c_start_d,
                comparison_end=c_end_d,
                baseline_year=args.baseline_year,
                comparison_year=args.comparison_year,
            )
            return {"ok": inf_r.get("status") != "period_not_found", **inf_r}
        if feat == "budgets":
            subs_r = analyze_subscriptions(ds, currency=args.currency, as_of_date=as_of_d)
            inf_r = analyze_personal_inflation(
                ds, country=args.country, currency=args.currency, as_of_date=as_of_d, subscription_report=subs_r
            )
            bud_r = recommend_budgets(
                ds,
                subscription_report=subs_r,
                inflation_report=inf_r,
                currency=args.currency,
                country=args.country,
                target_cycle=args.income_cycle,
                as_of_date=as_of_d,
            )
            return {"ok": bud_r.get("status") != "target_cycle_not_found", **bud_r}
        if feat == "anomalies":
            subs_r = analyze_subscriptions(ds, currency=args.currency, account_id=args.account_id, as_of_date=as_of_d)
            subs_ccy = analyze_subscriptions(ds, currency=args.currency, as_of_date=as_of_d) if args.account_id is not None else subs_r
            inf_r = analyze_personal_inflation(
                ds, country=args.country, currency=args.currency, as_of_date=as_of_d, subscription_report=subs_ccy
            )
            return {
                "ok": True,
                **detect_anomalies(
                    ds,
                    subscription_report=subs_r,
                    inflation_report=inf_r,
                    currency=args.currency,
                    account_id=args.account_id,
                    country=args.country,
                    as_of_date=as_of_d,
                    evaluation_mode=args.anomaly_mode,
                    duplicate_window_hours=args.duplicate_window_hours,
                    max_alerts=args.max_alerts,
                ),
            }
        if feat == "travel":
            subs_ccy = analyze_subscriptions(ds, currency=args.currency, as_of_date=as_of_d)
            inf_r = analyze_personal_inflation(
                ds, country=args.country, currency=args.currency, as_of_date=as_of_d, subscription_report=subs_ccy
            )
            tr_res = analyze_travel_expenditure(
                ds,
                country=args.country,
                currency=args.currency,
                account_id=args.account_id,
                income_cycle=args.income_cycle,
                year=args.year,
                start_date=start_d,
                end_date=end_d,
                as_of_date=as_of_d,
                trip_id=args.trip_id,
                comparison_currency=args.comparison_currency,
                inflation_report=inf_r,
            )
            return {"ok": tr_res.get("status", "ok") == "ok", **tr_res}
        if feat in ("financial-forecast", "savings-goals"):
            subs_r = analyze_subscriptions(ds, currency=args.currency, as_of_date=as_of_d)
            sf_r = (
                forecast_spending(ds, subscription_report=subs_r, currency=args.currency)
                if (feat == "financial-forecast" or as_of_d is None or as_of_d >= ds.as_of_date)
                else None
            )
            inf_r = analyze_personal_inflation(
                ds, country=args.country, currency=args.currency, as_of_date=as_of_d, subscription_report=subs_r
            )
            tr_r = (
                analyze_travel_expenditure(ds, currency=args.currency, as_of_date=as_of_d, inflation_report=inf_r)
                if (
                    args.scenario_country
                    or (ds.config.get("future_locations") if isinstance(ds.config, dict) else None)
                    or (ds.config.get("travel_trips") if isinstance(ds.config, dict) else None)
                )
                else None
            )
            ff_r = forecast_financial_position(
                ds,
                spending_forecast_report=sf_r,
                subscription_report=subs_r,
                inflation_report=inf_r,
                travel_report=tr_r,
                currency=args.currency,
                country=args.country,
                as_of_date=as_of_d,
                horizon_cycles=args.horizon_cycles,
                horizon_days=args.horizon_days,
                delayed_income_days=args.delayed_income_days,
                unexpected_expenditure=shock_map,
                unexpected_expenditure_date=args.unexpected_expenditure_date,
                inflation_shock_pct=args.inflation_shock_pct,
                scenario_country=args.scenario_country,
                consolidation_currency=args.comparison_currency,
            )
            if feat == "financial-forecast":
                return {"ok": True, **ff_r}
            bud_r = recommend_budgets(
                ds,
                subscription_report=subs_r,
                inflation_report=inf_r,
                currency=args.currency,
                country=args.country,
                as_of_date=as_of_d,
            )
            return {
                "ok": True,
                **analyze_savings_goals(
                    ds,
                    inflation_report=inf_r,
                    budget_report=bud_r,
                    financial_forecast_report=ff_r,
                    currency=args.currency,
                    country=args.country,
                    as_of_date=as_of_d,
                    horizon_cycles=args.horizon_cycles,
                    horizon_days=args.horizon_days,
                ),
            }
        if feat == "debts":
            return {
                "ok": True,
                **analyze_debts(
                    ds,
                    currency=args.currency,
                    counterparty=args.counterparty,
                    as_of_date=as_of_d,
                    approaching_days=args.approaching_days,
                    include_closed=not bool(args.open_only),
                    max_obligations=args.max_obligations,
                ),
            }
        raise ValueError(f"Unsupported intelligence feature: {feat}")

    if cmd == "set-goal":
        if not args.payload:
            raise ValueError("Provide '--payload <goal.json>' for set-goal.")
        goal_data = json.loads(Path(args.payload).read_text(encoding="utf-8"))
        return upsert_savings_goal(
            paths,
            None,
            goal_data,
            approved=bool(args.approve),
            effective_date=args.effective_date,
        )

    if cmd == "set-obligation-due-date":
        if not args.tx_id or not args.obligation_id:
            raise ValueError("Provide '--tx-id' and '--obligation-id' for set-obligation-due-date.")
        res = update_obligation_due_date(
            paths,
            registry,
            original_tx_id=args.tx_id,
            obligation_id=args.obligation_id,
            due_date=args.due_date,
            approved=bool(args.approve),
            effective_date=args.effective_date,
        )
        return {"ok": True, **res}

    raise ValueError(f"Unknown command: {cmd}")


def build_arg_parser() -> argparse.ArgumentParser:
    p = argparse.ArgumentParser(
        description="Transaction.py — Money and Accounting interactive & AI-compatible manager."
    )
    p.add_argument("--root", default=None, help="Optional project root directory override.")
    p.add_argument(
        "--command",
        choices=[
            "init-ledger",
            "migrate-start-date",
            "status",
            "categories",
            "raw-scan",
            "preview",
            "prepare",
            "review-proposal",
            "owner-approve-commit",
            "commit",
            "retained-evidence",
            "owner-approve-delete",
            "cleanup-evidence",
            "resume-cleanup",
            "owner-approve-master-overwrite",
            "inspect-statement",
            "preview-statement-csv",
            "import-statement-movements",
            "preview-reconciliation",
            "owner-approve-reconciliation",
            "apply-reconciliation",
            "reconcile-late-tx",
            "record-evidence-revision",
            "pending-holds",
            "pending-hold",
            "correct-tx",
            "verify",
            "sync-master",
            "recover",
            "repair-proof-links",
            "recover-from-proof",
            "accounts",
            "intelligence",
            "set-goal",
            "set-obligation-due-date",
        ],
        default=None,
    )
    p.add_argument("--start-date", default=None, help="Owner-supplied ISO YYYY-MM-DD Canonical Accounting Start Date for init-ledger or migrate-start-date.")
    p.add_argument("--timezone", default=None, help="Optional IANA Ledger Default Timezone (e.g. UTC, America/New_York, Asia/Tokyo) for init-ledger.")
    p.add_argument("--reason", default=None, help="Optional audit note for migrate-start-date.")
    p.add_argument("--payload", default=None, help="JSON payload file for preview/prepare/commit.")
    p.add_argument("--proposal-id", default=None, help="Persisted proposal ID from prepare.")
    p.add_argument("--approval-id", default=None, help="Persisted owner approval ID.")
    p.add_argument("--request-id", default=None, help="Optional idempotency key for safe commit retries after timeouts.")
    p.add_argument("--expected-ledger-revision", type=int, default=None, help="Optional optimistic-concurrency ledger revision check before writing.")
    p.add_argument("--expected-registry-sha256", default=None, help="Optional expected Account Registry SHA-256 precondition before writing.")
    p.add_argument("--repair", action="store_true", help="Rewrite broken/absolute proof hyperlinks to verified relative paths (repair-proof-links).")
    p.add_argument("--proof-file", default=None, help="HTML proof file path for offline recovery (recover-from-proof).")
    p.add_argument("--json-file", default=None, help="Optional derived JSON record path for offline recovery (recover-from-proof).")
    p.add_argument("--output-dir", default=None, help="Optional directory to extract embedded evidence files during offline recovery.")
    p.add_argument("--master-approval-id", default=None, help="Persisted Master overwrite approval ID.")
    p.add_argument("--operator-mode", default="ai_assisted", choices=["manual", "ai_assisted", "script"])
    p.add_argument("--tx-id", default=None)
    p.add_argument("--year", type=int, default=None)
    p.add_argument("--force-sync", action="store_true")
    p.add_argument("--rollback", action="store_true")
    p.add_argument("--dry-run", action="store_true")
    p.add_argument("--statement-file", default=None)
    p.add_argument("--statement-id", default=None, help="Persisted bank statement ID for reconciliation commands.")
    p.add_argument("--supersedes-statement-id", default=None, help="Prior statement ID replaced by a revised statement.")
    p.add_argument("--delimiter", default=None, help="Optional CSV delimiter override (e.g. ',' or ';').")
    p.add_argument("--decimal-separator", default=".", help="Optional CSV decimal separator ('.' or ',').")
    p.add_argument("--thousands-separator", default=None, help="Optional CSV thousands separator.")
    p.add_argument("--date-format", default=None, help="Optional explicit CSV date format (e.g. '%%Y-%%m-%%d' or '%%d/%%m/%%Y').")
    p.add_argument("--column-mapping", default=None, help="Optional JSON object overriding CSV column names.")
    p.add_argument("--opening-balance", default=None, help="Optional statement opening balance.")
    p.add_argument("--closing-balance", default=None, help="Optional statement closing balance.")
    p.add_argument("--allocations-file", default=None, help="Optional JSON file containing explicit reconciliation allocations.")
    p.add_argument("--certify-reconciled", action="store_true", help="Certify period checkpoint RECONCILED when applying statement reconciliation.")
    p.add_argument("--period-start", default=None)
    p.add_argument("--period-end", default=None)
    p.add_argument(
        "--account-action",
        choices=["list", "closing-position", "add-bank", "add-cash", "add-currency", "close", "reactivate", "rename"],
        default="list",
    )
    p.add_argument("--account-id", default=None)
    p.add_argument("--hold-action", choices=["authorize", "void", "expire"], default=None)
    p.add_argument("--hold-id", default=None)
    p.add_argument("--amount", default=None)
    p.add_argument("--auth-date", default=None)
    p.add_argument("--expires-on", default=None)
    p.add_argument("--void-date", default=None)
    p.add_argument("--expired-on", default=None)
    p.add_argument("--merchant", default="")
    p.add_argument("--hold-kind", default="card_authorization")
    p.add_argument("--service-date", default=None)
    p.add_argument("--card-last4", default=None)
    p.add_argument("--new-account-id", default=None, help="Target account ID for auditable account reassignment (correct-tx).")
    p.add_argument("--new-local-date", default=None, help="Corrected ISO YYYY-MM-DD local date (correct-tx).")
    p.add_argument("--institution", default=None)
    p.add_argument("--new-institution", default=None, help="New institution name during a bank merger rename.")
    p.add_argument("--external-aliases", default=None, help="Comma-separated former/new external account identifiers preserved across a merger.")
    p.add_argument("--account-name", default=None)
    p.add_argument("--display-name", default=None)
    p.add_argument("--currency", default=None)
    p.add_argument("--account-type", default="Bank")
    p.add_argument("--closing-date", default=None)
    p.add_argument("--allow-open-obligations", action="store_true")
    p.add_argument("--allow-retained-raw", action="store_true")
    p.add_argument("--confirm-close-physical-cash", action="store_true")
    p.add_argument("--approve", action="store_true", help="Explicit approval for account, goal, or due-date actions.")
    p.add_argument(
        "--intel-feature",
        choices=[
            "all",
            "spending",
            "spending-forecast",
            "subscriptions",
            "inflation",
            "budgets",
            "anomalies",
            "travel",
            "financial-forecast",
            "debts",
            "savings-goals",
        ],
        default="all",
        help="Financial intelligence feature to compute (default: all).",
    )
    p.add_argument("--income-cycle", default=None, help="Optional income-cycle filter for financial intelligence.")
    p.add_argument(
        "--interval",
        choices=["day", "week", "month", "quarter", "year"],
        default="month",
        help="Calendar interval for Spending Analysis interval totals (default: month).",
    )
    p.add_argument("--country", default=None, help="Optional verified physical country filter.")
    p.add_argument("--trip-id", default=None, help="Optional confirmed trip identifier filter for Travel Expenditure Analysis.")
    p.add_argument("--comparison-currency", default=None, help="Optional explicit ISO comparison currency for validated FX travel comparisons.")
    p.add_argument("--as-of-date", default=None, help="Optional ISO YYYY-MM-DD as-of date for reports/aging.")
    p.add_argument("--baseline-cycle", default=None, help="Baseline income cycle for Personal Inflation comparison.")
    p.add_argument("--comparison-cycle", default=None, help="Comparison income cycle for Personal Inflation comparison.")
    p.add_argument("--baseline-start", default=None, help="Baseline start ISO YYYY-MM-DD for Personal Inflation.")
    p.add_argument("--baseline-end", default=None, help="Baseline end ISO YYYY-MM-DD for Personal Inflation.")
    p.add_argument("--comparison-start", default=None, help="Comparison start ISO YYYY-MM-DD for Personal Inflation.")
    p.add_argument("--comparison-end", default=None, help="Comparison end ISO YYYY-MM-DD for Personal Inflation.")
    p.add_argument("--baseline-year", type=int, default=None, help="Baseline calendar year for annual Personal Inflation.")
    p.add_argument("--comparison-year", type=int, default=None, help="Comparison calendar year for annual Personal Inflation.")
    p.add_argument("--forecast-days", type=int, default=None, help="Optional explicit income-cycle duration override in days for Spending Forecasts.")
    p.add_argument("--anomaly-mode", choices=["point_in_time", "retrospective"], default="point_in_time", help="Evaluation mode for Anomaly Detection (default: point_in_time).")
    p.add_argument("--duplicate-window-hours", type=int, default=48, help="Duplicate-charge detection window in hours (default: 48).")
    p.add_argument("--max-alerts", type=int, default=10_000, help="Maximum retained alert details in Anomaly Detection output (default: 10000).")
    p.add_argument("--horizon-cycles", type=int, default=6, help="Projection horizon in income cycles.")
    p.add_argument("--horizon-days", type=int, default=None, help="Optional explicit projection horizon cap in days.")
    p.add_argument("--delayed-income-days", type=int, default=0, help="What-if delayed income days for runway stress test.")
    p.add_argument("--unexpected-expenditure", default=None, help="Optional comma-separated CCY:AMOUNT shock map (e.g. USD:250.00).")
    p.add_argument("--unexpected-expenditure-date", default=None, help="Optional ISO YYYY-MM-DD date for unexpected expenditure scenario.")
    p.add_argument("--inflation-shock-pct", default=None, help="Optional annual inflation stress-test percentage (e.g. 10).")
    p.add_argument("--scenario-country", default=None, help="Optional explicit country scenario using Feature 7 verified living-cost patterns.")
    p.add_argument("--export-dir", default=None, help="Optional project-relative directory to export JSON/HTML/XLSX intelligence reports.")
    p.add_argument("--obligation-id", default=None, help="Obligation ID (e.g., OB-05-01) for due-date updates.")
    p.add_argument("--due-date", default=None, help="Explicitly agreed ISO YYYY-MM-DD due date (omit to clear).")
    p.add_argument("--effective-date", default=None, help="Optional ISO YYYY-MM-DD effective date of a due-date amendment.")
    p.add_argument("--counterparty", default=None, help="Optional counterparty filter for Debt Intelligence.")
    p.add_argument("--approaching-days", type=int, default=7, help="Approaching due-date window in days for Debt Intelligence (default: 7).")
    p.add_argument("--open-only", action="store_true", help="Exclude closed obligations in Debt Intelligence.")
    p.add_argument("--max-obligations", type=int, default=None, help="Optional cap on displayed obligation drilldowns in Debt Intelligence (full summaries preserved).")
    p.add_argument(
        "--external-backup-root",
        default=None,
        help="Path to mounted external backup copy required before irreversible raw evidence deletion.",
    )
    p.add_argument("--json-output", action="store_true")
    return p


def main(argv: Optional[List[str]] = None) -> int:
    parser = build_arg_parser()
    args = parser.parse_args(argv)
    if args.command is None:
        return run_interactive_menu(root_dir=args.root)
    try:
        res = run_cli_command(args)
        print(json.dumps(res, indent=2, ensure_ascii=False))
        return 0 if res.get("ok", True) else 1
    except Exception as exc:
        err_payload = {"ok": False, "error": str(exc), "error_type": type(exc).__name__}
        print(json.dumps(err_payload, indent=2, ensure_ascii=False))
        return 1


if __name__ == "__main__":
    raise SystemExit(main())
