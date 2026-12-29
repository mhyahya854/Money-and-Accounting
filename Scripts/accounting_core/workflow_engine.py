"""Unified Deterministic Accounting Workflow Engine (`workflow_engine.py`).

Audit Round 2 upgrades (Sections 1, 3, 4, 5, 10, 11):
- Enforces persisted owner approval (`commit_approval_id`) independently inside the central
  production commit engine; unverified `commit_approved=True` Booleans are REJECTED.
- Re-verifies BOTH complete normalized operation approval AND canonical state freshness
  INSIDE `ExecutionLock` immediately before any file mutation; persists approval consumption
  consistently inside the lock.
- Validates global transaction numbering & reservation ownership/fingerprint/status against
  ALL canonical Excel workbooks (all accounts, years, and worksheets) and Account Registry.
- Enforces mandatory counterparty legs & full transfer-pair validation (`transfers.py`).
- Builds a complete pre-mutation plan BEFORE modifying any file: snapshots primary workbook,
  counterparty workbook, all active cycle-provisioned workbooks, all settlement-affected
  earlier workbooks & JSONs, ALL affected current & prior-year Master workbooks, Account
  Registry, and approval record; registers ALL planned newly created files (HTML proof, JSON
  sidecars) in the checkpoint BEFORE creating/publishing them.
- Provisions confirmed new income cycles consistently across all active accounts while
  preserving balances & outstanding obligations.
- Detects late-discovered / out-of-order transactions on an account and prevents silently
  inserting them into the wrong balance sequence, exposing a clear pending-resolution state.
- Reconciles standardized evidence filenames to the final approved transaction details while
  preserving original incoming filenames.
"""

from __future__ import annotations

import hashlib
import json
import os
from datetime import date, datetime, time, timedelta, timezone
from decimal import Decimal
from pathlib import Path
from typing import Any, Callable, Dict, List, Optional, Sequence, Tuple

import openpyxl

from .approvals import (
    approval_file_path,
    mark_approval_consumed,
    verify_commit_approval,
)
from .categories import CategoryCatalog
from .constants import (
    CLOSED_OBLIGATION_STATUSES,
    DECLINED_PAYMENT_STATUSES,
    IN_TRANSIT_TRANSACTION_TYPES,
    TRANSFER_TRANSACTION_TYPES,
    is_date_canonical,
)
from .evidence_cleanup import delete_approved_raw_evidence
from .excel_engine import (
    append_transaction_to_sheet,
    atomic_save_workbook,
    create_blank_account_workbook,
    draw_visual_connections,
    ensure_cycle_worksheet,
    get_latest_account_balance,
    parse_canonical_workbook,
    rebuild_sheet_with_transactions,
    resolve_cycle_sheet_name,
    sanitize_sheet_title,
    verify_transaction_math,
)
from .formula_eval import validate_workbook_formulas
from .html_proof import (
    build_html_proof,
    extract_embedded_files,
    html_proof_path,
    sha256_file,
    verify_html_proof,
)
from .json_records import (
    find_json_for_tx_id,
    index_transaction_jsons_in_dir,
    merge_and_sync_json_from_excel,
    serialize_transaction,
    transaction_json_path,
    write_transaction_json,
)
from .locking import ExecutionLock
from .models import AccountRecord, EvidenceItem, TransactionRecord, ValidationReport
from .money import ZERO, money_str, quantize_money
from .numbering import (
    assign_item_ids,
    build_evidence_filename,
    evidence_sort_key,
    normalize_tx_id,
    parse_canonical_tx_number,
)
from .paths import (
    ProjectPaths,
    atomic_copy_file,
    atomic_replace_file,
    atomic_write_json,
    discover_account_workbooks,
    is_year_dir,
)
from .recovery import (
    TemporaryRollbackSession,
    assert_no_unresolved_recovery_state,
    inspect_unresolved_recovery_state,
    load_derived_index_cache,
    save_derived_index_cache,
    scan_canonical_workbooks,
    verify_transaction_integrity,
)
from .registry import AccountRegistry, CanonicalIntegrityError
from .settlements import apply_settlement_to_obligation, find_all_obligations
from .sync_master import synchronize_master_workbook
from .transfers import validate_multi_leg_event, validate_transfer_pair
from .travel import (
    _parse_iso_aware_to_utc,
    _resolve_verified_utc,
    check_local_timestamp_dst_status,
    lookup_travel_location_verified,
    resolve_tzinfo,
    validate_utc_offset,
)


def _collect_html_evidence_hashes(
    hp: Path,
    *,
    hp_rel: str,
    context_label: str,
    owner_ref: str,
    known: Dict[str, str],
    errors: List[str],
    visited_html: set[Path],
    use_setdefault: bool = False,
    html_cache: Optional[Dict[str, Any]] = None,
) -> bool:
    """Extract embedded raw evidence hashes from `hp`, reusing SHA-256-verified derived cache if unchanged.

    Returns True if `html_cache` was mutated.
    """
    hp_res = hp.resolve()
    if hp_res in visited_html:
        return False
    visited_html.add(hp_res)
    try:
        actual_html_sha = sha256_file(hp)
    except Exception as exc:
        errors.append(
            f"Corrupted/unreadable finalized HTML proof '{hp_rel}' "
            f"({context_label}): {type(exc).__name__}: {exc}"
        )
        return False

    if html_cache is not None:
        cached = html_cache.get(hp_rel)
        if (
            isinstance(cached, dict)
            and cached.get("sha256") == actual_html_sha
            and isinstance(cached.get("embedded_shas"), list)
            and cached["embedded_shas"]
        ):
            for emb_sha in cached["embedded_shas"]:
                if use_setdefault:
                    known.setdefault(str(emb_sha), owner_ref)
                else:
                    known[str(emb_sha)] = owner_ref
            return False

    try:
        extracted = extract_embedded_files(hp)
        if not extracted:
            errors.append(
                f"Corrupted finalized HTML proof '{hp_rel}' ({context_label}): "
                "contains zero embedded files."
            )
            return False
        emb_shas: List[str] = []
        all_valid = True
        for item in extracted:
            if item["actual_sha256"] != item["expected_sha256"]:
                all_valid = False
                errors.append(
                    f"Corrupted embedded evidence in HTML proof '{hp_rel}' "
                    f"({item['standardized_filename']}): SHA-256 mismatch."
                )
            emb_shas.append(item["actual_sha256"])
            if use_setdefault:
                known.setdefault(item["actual_sha256"], owner_ref)
            else:
                known[item["actual_sha256"]] = owner_ref
        if html_cache is not None and all_valid and emb_shas:
            html_cache[hp_rel] = {"sha256": actual_html_sha, "embedded_shas": emb_shas}
            return True
    except Exception as exc:
        errors.append(
            f"Corrupted/unreadable finalized HTML proof '{hp_rel}' "
            f"({context_label}): {type(exc).__name__}: {exc}"
        )
    return False


def collect_existing_evidence_hashes_detailed(
    paths: ProjectPaths,
    registry: AccountRegistry,
    *,
    _pre_scanned_workbooks: Optional[Dict[str, Any]] = None,
    use_derived_cache: bool = True,
) -> Tuple[Dict[str, str], List[str]]:
    """Discover all committed evidence SHA-256 hashes anchored directly to canonical Excel
    workbooks + finalized HTML proof manifests (never depends solely on JSON!), recording
    EVERY unreadable canonical workbook, missing finalized HTML proof, or corrupted HTML proof.
    """
    known: Dict[str, str] = {}
    errors: List[str] = []
    visited_html: set[Path] = set()

    scan = (
        _pre_scanned_workbooks
        if _pre_scanned_workbooks is not None
        else scan_canonical_workbooks(paths, registry, use_derived_cache=use_derived_cache)
    )
    errors.extend(scan.get("errors") or [])
    accounts = scan.get("accounts") or registry.list_accounts(include_closed=True)
    entry_by_wb: Dict[Path, Dict[str, Any]] = {
        e["workbook_path"].resolve(): e for e in (scan.get("workbooks") or [])
    }

    derived_cache = load_derived_index_cache(paths) if use_derived_cache else None
    html_cache = derived_cache.setdefault("html_proofs", {}) if derived_cache is not None else None
    cache_dirty = False

    for acc in accounts:
        acc_dir = paths.account_folder(acc.relative_folder)
        if not acc_dir.exists():
            continue
        for y_dir in sorted(p for p in acc_dir.iterdir() if is_year_dir(p)):
            wb_path = y_dir / f"{y_dir.name}.xlsx"
            if wb_path.exists():
                wb_entry = entry_by_wb.get(wb_path.resolve())
                html_refs: List[Tuple[str, str]] = []
                if wb_entry is not None:
                    if wb_entry.get("cached_summary") is not None:
                        for tid_s, hp_rel_s in wb_entry["cached_summary"].get("html_proof_refs") or []:
                            html_refs.append((str(tid_s), str(hp_rel_s)))
                    else:
                        for tx in wb_entry.get("txs") or []:
                            if tx.html_proof_relative_path:
                                html_refs.append((tx.transaction_id, tx.html_proof_relative_path))
                for tid_s, hp_rel_s in html_refs:
                    hp = paths.resolve_relative(hp_rel_s)
                    if not hp.exists():
                        errors.append(
                            f"Missing finalized HTML proof '{hp_rel_s}' "
                            f"referenced by canonical Tx {tid_s} ({acc.display_name})."
                        )
                        continue
                    if _collect_html_evidence_hashes(
                        hp,
                        hp_rel=hp_rel_s,
                        context_label=f"Tx {tid_s}, {acc.display_name}",
                        owner_ref=f"Tx {tid_s} ({acc.display_name})",
                        known=known,
                        errors=errors,
                        visited_html=visited_html,
                        use_setdefault=False,
                        html_cache=html_cache,
                    ):
                        cache_dirty = True
            ev_dir = y_dir / "Transaction Evidence"
            if ev_dir.exists():
                for hp in sorted(ev_dir.glob("*_Proof.html")):
                    if _collect_html_evidence_hashes(
                        hp,
                        hp_rel=paths.to_relative_posix(hp),
                        context_label=acc.display_name,
                        owner_ref=f"{hp.name} ({acc.display_name})",
                        known=known,
                        errors=errors,
                        visited_html=visited_html,
                        use_setdefault=True,
                        html_cache=html_cache,
                    ):
                        cache_dirty = True

    if derived_cache is not None and cache_dirty:
        save_derived_index_cache(paths, derived_cache)
    return known, errors


def collect_existing_evidence_hashes(
    paths: ProjectPaths,
    registry: AccountRegistry,
    *,
    _pre_scanned_workbooks: Optional[Dict[str, Any]] = None,
) -> Dict[str, str]:
    """Discover all committed evidence SHA-256 hashes anchored directly to canonical Excel
    workbooks + finalized HTML proofs. Raises `CanonicalIntegrityError` if ANY canonical
    workbook or finalized HTML proof is missing or unreadable so duplicate detection can
    never silently succeed on an incomplete scan.
    """
    known, errors = collect_existing_evidence_hashes_detailed(
        paths, registry, _pre_scanned_workbooks=_pre_scanned_workbooks
    )
    if errors:
        raise CanonicalIntegrityError(
            f"Incomplete evidence scan ({len(errors)} canonical/proof integrity error(s)): "
            + "; ".join(errors),
            errors=errors,
        )
    return known


def check_duplicate_evidence(
    paths: ProjectPaths,
    registry: AccountRegistry,
    source_evidence_files: List[Tuple[EvidenceItem, Path]],
    *,
    _pre_scanned_workbooks: Optional[Dict[str, Any]] = None,
) -> List[str]:
    duplicates: List[str] = []
    known = collect_existing_evidence_hashes(
        paths, registry, _pre_scanned_workbooks=_pre_scanned_workbooks
    )
    seen_in_batch: Dict[str, str] = {}

    for _, src_path in source_evidence_files:
        if not src_path.exists():
            continue
        h = sha256_file(src_path)
        if h in seen_in_batch:
            duplicates.append(
                f"Duplicate file inside current transaction: '{src_path.name}' identical to "
                f"'{seen_in_batch[h]}' (SHA-256 {h[:12]}...)"
            )
        else:
            seen_in_batch[h] = src_path.name
        if h in known:
            duplicates.append(
                f"Duplicate evidence already committed: '{src_path.name}' matches {known[h]} "
                f"(SHA-256 {h[:12]}...)"
            )
    return duplicates


def _compute_evidence_fingerprint(
    account_id: str, source_evidence_files: List[Tuple[EvidenceItem, Path]]
) -> str:
    hashes = sorted(sha256_file(p) for _, p in source_evidence_files if p.exists())
    if not hashes:
        return ""
    raw = f"{account_id}:{'|'.join(hashes)}"
    return hashlib.sha256(raw.encode("utf-8")).hexdigest()[:32]


def reconcile_evidence_filenames(
    tx: TransactionRecord,
    source_evidence_files: List[Tuple[EvidenceItem, Path]],
) -> List[Tuple[EvidenceItem, Path]]:
    """Reconcile every `EvidenceItem.standardized_filename` to the final approved transaction
    details (`tx_id`, `local_date`, `local_time`, `sequence`, `evidence_type`) while strictly
    preserving `original_filename` (Audit Round 2 Section 11).
    """
    if not source_evidence_files:
        return []
    ordered = sorted(
        source_evidence_files,
        key=lambda pair: evidence_sort_key(pair[0].evidence_type, pair[0].original_filename or pair[1].name),
    )
    reconciled: List[Tuple[EvidenceItem, Path]] = []
    for seq_idx, (ev, src_p) in enumerate(ordered, start=1):
        ev.sequence = seq_idx
        if not ev.original_filename:
            ev.original_filename = src_p.name
        ev.standardized_filename = build_evidence_filename(
            tx_id=tx.transaction_id,
            local_date=tx.local_date,
            local_time=tx.local_time,
            sequence=seq_idx,
            evidence_type=ev.evidence_type,
            extension=src_p.suffix,
            time_precision=tx.time_precision,
            local_time_range_start=tx.local_time_range_start,
            local_time_range_end=tx.local_time_range_end,
        )
        reconciled.append((ev, src_p))
    tx.evidence = [ev for ev, _ in reconciled]
    return reconciled


def get_account_prior_year_closing_balance(
    paths: ProjectPaths,
    account: AccountRecord,
    target_year: int,
    *,
    _pre_scanned_workbooks: Optional[Dict[str, Any]] = None,
) -> Tuple[Optional[Decimal], Optional[int]]:
    """Return `(closing_balance, prior_year)` from the most recent initialized year < `target_year`,
    or `(None, None)` if uninitialized across all prior years (NEVER fabricates 0.00).
    """
    acc_dir = paths.account_folder(account.relative_folder)
    if not acc_dir.exists():
        return None, None
    prior_years = sorted(
        (
            int(p.name)
            for p in acc_dir.iterdir()
            if is_year_dir(p) and int(p.name) < target_year
        ),
        reverse=True,
    )
    for yr in prior_years:
        wb_path = paths.account_workbook(account.relative_folder, yr)
        if not wb_path.exists():
            continue
        bal, _, _ = get_latest_account_balance(
            wb_path, _pre_scanned_workbooks=_pre_scanned_workbooks
        )
        if bal is not None:
            return quantize_money(bal, currency=account.currency), yr
    return None, None


def _parse_bank_timestamp_to_utc(
    bank_timestamp: Optional[str], bank_timezone: Optional[str]
) -> Optional[datetime]:
    """Resolve an explicit bank timestamp (with offset or `bank_timezone`) to UTC, or None."""
    if not bank_timestamp:
        return None
    aware = _parse_iso_aware_to_utc(bank_timestamp)
    if aware is not None:
        return aware
    tzinfo = resolve_tzinfo(bank_timezone, bank_timezone)
    if tzinfo is None:
        return None
    try:
        dt_naive = datetime.fromisoformat(str(bank_timestamp).strip())
    except ValueError:
        return None
    if dt_naive.tzinfo is not None:
        return dt_naive.astimezone(timezone.utc)
    return dt_naive.replace(tzinfo=tzinfo).astimezone(timezone.utc)


def check_cutoff_date_uncertainty(
    tx: TransactionRecord, canonical_start_date: Optional[date]
) -> Optional[Dict[str, Any]]:
    """Return a structured pending-review hold if date/timezone uncertainty spans `canonical_start_date`."""
    if canonical_start_date is None:
        return None

    if tx.local_date_uncertain:
        return {
            "status": "PENDING_CUTOFF_REVIEW",
            "spans_canonical_cutoff": True,
            "canonical_start_date": canonical_start_date.isoformat(),
            "reason": (
                f"Transaction '{tx.transaction_id}' has an uncertain local accounting date near canonical "
                f"cutoff {canonical_start_date.isoformat()}. Left for review until the verified local "
                "accounting date is established (must not commit or consume a canonical ID)."
            ),
        }

    if tx.local_date_range_start is not None or tx.local_date_range_end is not None:
        r_start = tx.local_date_range_start or tx.local_date
        r_end = tx.local_date_range_end or tx.local_date
        if r_start > r_end:
            return {
                "status": "PENDING_CUTOFF_REVIEW",
                "spans_canonical_cutoff": True,
                "canonical_start_date": canonical_start_date.isoformat(),
                "reason": (
                    f"Invalid local date range: start ({r_start.isoformat()}) > end ({r_end.isoformat()})."
                ),
            }
        if r_start < canonical_start_date <= r_end:
            return {
                "status": "PENDING_CUTOFF_REVIEW",
                "spans_canonical_cutoff": True,
                "canonical_start_date": canonical_start_date.isoformat(),
                "candidate_date_range": [r_start.isoformat(), r_end.isoformat()],
                "reason": (
                    f"Date uncertainty range [{r_start.isoformat()} .. {r_end.isoformat()}] spans the "
                    f"canonical accounting cutoff ({canonical_start_date.isoformat()}). Left for review "
                    "until the verified local accounting date is established."
                ),
            }

    if tx.bank_timestamp and not (tx.local_timezone or tx.utc_offset):
        bank_utc = _parse_bank_timestamp_to_utc(tx.bank_timestamp, tx.bank_timezone)
        if bank_utc is not None:
            min_local_d = (bank_utc + timedelta(hours=-12)).date()
            max_local_d = (bank_utc + timedelta(hours=14)).date()
            if min_local_d < canonical_start_date <= max_local_d:
                return {
                    "status": "PENDING_CUTOFF_REVIEW",
                    "spans_canonical_cutoff": True,
                    "canonical_start_date": canonical_start_date.isoformat(),
                    "bank_timestamp": tx.bank_timestamp,
                    "possible_local_date_range": [min_local_d.isoformat(), max_local_d.isoformat()],
                    "reason": (
                        f"Bank timestamp '{tx.bank_timestamp}' lacks a verified physical local timezone/offset "
                        f"and possible local dates [{min_local_d.isoformat()} .. {max_local_d.isoformat()}] "
                        f"span canonical cutoff {canonical_start_date.isoformat()}. Left for review until "
                        "the verified local accounting date is established."
                    ),
                }
    return None


def _is_provably_earlier_than(
    new_tx: TransactionRecord,
    new_utc: Optional[datetime],
    ex_date: date,
    ex_time: Optional[time],
    ex_tp: str,
    ex_tr_start: Optional[time],
    ex_utc: Optional[datetime],
) -> bool:
    """Return True strictly when `new_tx` provably precedes an existing committed transaction."""
    if new_utc is not None and ex_utc is not None:
        return new_utc < ex_utc
    if new_tx.local_date != ex_date:
        return new_tx.local_date < ex_date
    ex_earliest = (
        ex_time
        if (ex_tp == "exact" and ex_time is not None)
        else (ex_tr_start if (ex_tp == "time_range" and ex_tr_start is not None) else time(0, 0, 0))
    )
    return new_tx.latest_possible_time() < ex_earliest


def check_chronological_order_for_account(
    paths: ProjectPaths,
    account: AccountRecord,
    tx: TransactionRecord,
    *,
    canonical_start_date: Optional[date] = None,
    _pre_scanned_workbooks: Optional[Dict[str, Any]] = None,
) -> Optional[Dict[str, Any]]:
    """Detect whether `tx` is an out-of-order / late-discovered transaction whose timestamp
    precedes already-committed transactions on the same account (Audit Round 2 Section 10).

    Returns `None` if chronologically monotonic (safe to append), OR a structured
    pending-resolution dictionary describing the conflicting later transactions!
    """
    acc_dir = paths.account_folder(account.relative_folder)
    if not acc_dir.exists():
        return None

    tx_utc = _resolve_verified_utc(
        local_date_val=tx.local_date,
        local_time_val=tx.local_time,
        local_timezone=tx.local_timezone,
        utc_offset=tx.utc_offset,
    )

    wb_tx_pairs: List[Tuple[Path, List[TransactionRecord]]] = []
    cached_latest_entries: List[Tuple[Path, Dict[str, Any]]] = []
    if _pre_scanned_workbooks is not None:
        acc_errs = [
            e for e in (_pre_scanned_workbooks.get("errors") or [])
            if f"({account.account_id} " in e
        ]
        if acc_errs:
            raise CanonicalIntegrityError(acc_errs[0], errors=acc_errs)
        for entry in _pre_scanned_workbooks.get("by_account", {}).get(account.account_id, []):
            c_sum = entry.get("cached_summary")
            if c_sum is not None:
                lt = c_sum.get("latest_tx")
                if isinstance(lt, dict):
                    cached_latest_entries.append((entry["workbook_path"], lt))
            else:
                wb_tx_pairs.append((entry["workbook_path"], entry["txs"]))
    else:
        found_wbs, missing_errs = discover_account_workbooks(paths, [account])
        if missing_errs:
            raise CanonicalIntegrityError(missing_errs[0], errors=missing_errs)
        for _, _, _, wb_path in found_wbs:
            wb_rel = paths.to_relative_posix(wb_path)
            try:
                existing_txs, _ = parse_canonical_workbook(
                    wb_path, account, project_root=paths.root, canonical_start_date=canonical_start_date
                )
            except Exception as exc:
                raise CanonicalIntegrityError(
                    f"Cannot verify chronological order for {account.display_name} ({account.account_id}): "
                    f"canonical workbook '{wb_rel}' is unreadable/corrupted ({type(exc).__name__}: {exc})."
                ) from exc
            wb_tx_pairs.append((wb_path, existing_txs))

    later_txs: List[Dict[str, Any]] = []
    for wb_path, lt in cached_latest_entries:
        ex_dt = date.fromisoformat(lt["local_date"])
        ex_tp = str(lt.get("time_precision") or "exact")
        ex_tm = time.fromisoformat(lt["local_time"]) if lt.get("local_time") else None
        ex_tr_s = (
            time.fromisoformat(lt["local_time_range_start"])
            if lt.get("local_time_range_start")
            else None
        )
        ex_utc = _resolve_verified_utc(
            local_date_val=ex_dt,
            local_time_val=ex_tm,
            local_timezone=lt.get("local_timezone"),
            utc_offset=lt.get("utc_offset"),
        )
        if _is_provably_earlier_than(tx, tx_utc, ex_dt, ex_tm, ex_tp, ex_tr_s, ex_utc):
            later_txs.append(
                {
                    "transaction_id": lt["transaction_id"],
                    "local_date": lt["local_date"],
                    "local_time": lt.get("local_time"),
                    "time_precision": ex_tp,
                    "income_cycle": lt["income_cycle"],
                    "balance_before": lt["balance_before"],
                    "balance_after": lt["balance_after"],
                    "workbook": paths.to_relative_posix(wb_path),
                }
            )
    for wb_path, existing_txs in wb_tx_pairs:
        for ex in existing_txs:
            ex_utc = _resolve_verified_utc(
                local_date_val=ex.local_date,
                local_time_val=ex.local_time,
                local_timezone=ex.local_timezone,
                utc_offset=ex.utc_offset,
            )
            if _is_provably_earlier_than(
                tx, tx_utc, ex.local_date, ex.local_time, ex.time_precision, ex.local_time_range_start, ex_utc
            ):
                later_txs.append(
                    {
                        "transaction_id": ex.transaction_id,
                        "local_date": ex.local_date.isoformat(),
                        "local_time": ex.observed_time_iso(),
                        "time_precision": ex.time_precision,
                        "income_cycle": ex.income_cycle,
                        "balance_before": str(quantize_money(ex.balance_before)),
                        "balance_after": str(quantize_money(ex.balance_after)),
                        "workbook": paths.to_relative_posix(wb_path),
                    }
                )

    if not later_txs:
        return None

    tx_time_label = tx.observed_time_display() or f"[{tx.time_precision}]"
    latest_time_label = later_txs[-1].get("local_time") or f"[{later_txs[-1].get('time_precision', 'date_only')}]"
    return {
        "status": "PENDING_HISTORICAL_RECONCILIATION",
        "out_of_order_detected": True,
        "account_id": account.account_id,
        "account_display": account.display_name,
        "transaction_id": tx.transaction_id,
        "actual_local_date": tx.local_date.isoformat(),
        "actual_local_time": tx.observed_time_iso(),
        "time_precision": tx.time_precision,
        "conflicting_later_transactions": later_txs,
        "reason": (
            f"Late-discovered / out-of-order transaction '{tx.transaction_id}' dated "
            f"{tx.local_date.isoformat()} {tx_time_label} precedes "
            f"{len(later_txs)} already-committed transaction(s) on {account.display_name} "
            f"(latest: Tx {later_txs[-1]['transaction_id']} on {later_txs[-1]['local_date']} "
            f"{latest_time_label}). Refusing to silently append into the wrong historical "
            "balance sequence; transaction retains its actual date and permanent ID pending owner "
            "historical balance-reconciliation policy."
        ),
    }


def stage_pending_out_of_order_resolution(
    paths: ProjectPaths,
    tx: TransactionRecord,
    conflict_details: Dict[str, Any],
) -> Path:
    """Persist a clear pending-resolution artifact in Z-Temporary for a late-discovered transaction
    without corrupting canonical Excel running balances.
    """
    paths.temporary_dir.mkdir(parents=True, exist_ok=True)
    target = paths.temporary_dir / f"pending_out_of_order_{normalize_tx_id(tx.transaction_id)}.json"
    record = {
        "status": "PENDING_HISTORICAL_RECONCILIATION",
        "created_at": datetime.now().isoformat(timespec="seconds"),
        "conflict": conflict_details,
        "transaction": serialize_transaction(tx),
    }
    atomic_write_json(target, record)
    return target


def _validate_leg_preview(
    paths: ProjectPaths,
    catalog: CategoryCatalog,
    acc: AccountRecord,
    leg_tx: TransactionRecord,
    opening_balance: Optional[Decimal],
    report: ValidationReport,
    *,
    is_counterparty: bool = False,
    canonical_start_date: Optional[date] = None,
    _canonical_scan: Optional[Dict[str, Any]] = None,
) -> Tuple[ValidationReport, Optional[Dict[str, Any]]]:
    """Validate classification, balance continuity, chronological order, and math for one tx leg."""
    pfx = "Counterparty " if is_counterparty else ""
    ok_cat, msg_cat = catalog.validate(leg_tx.primary_category, leg_tx.primary_subcategory)
    if not ok_cat:
        report.add_error(f"{pfx}{'primary' if is_counterparty else 'Primary'} classification error: {msg_cat}")
    for item in leg_tx.items:
        ok_i, msg_i = catalog.validate(item.category, item.subcategory)
        if not ok_i:
            report.add_error(f"{pfx}{'item' if is_counterparty else 'Item'} '{item.description}' classification error: {msg_i}")

    wb_path = paths.account_workbook(acc.relative_folder, leg_tx.year)
    latest_bal: Optional[Decimal] = None
    wb_read_ok = True
    if wb_path.exists():
        try:
            latest_bal, _, _ = get_latest_account_balance(
                wb_path, leg_tx.income_cycle, _pre_scanned_workbooks=_canonical_scan
            )
        except Exception as exc:
            wb_read_ok = False
            report.add_error(
                f"Cannot read {'counterparty ' if is_counterparty else ''}canonical workbook "
                f"'{paths.to_relative_posix(wb_path)}' for {acc.display_name}: {type(exc).__name__}: {exc}"
            )

    if wb_read_ok:
        if latest_bal is not None:
            if quantize_money(latest_bal, currency=acc.currency) != quantize_money(leg_tx.balance_before, currency=acc.currency):
                report.add_error(
                    f"{pfx}{'balance' if is_counterparty else 'Balance'} continuity error for {acc.display_name}: "
                    f"canonical workbook latest balance is {money_str(latest_bal, currency=acc.currency)} {acc.currency}, "
                    f"but {'balance_before' if is_counterparty else 'transaction balance_before'} is "
                    f"{money_str(leg_tx.balance_before, currency=acc.currency)} {acc.currency}."
                )
        else:
            prior_bal, prior_yr = get_account_prior_year_closing_balance(
                paths, acc, leg_tx.year, _pre_scanned_workbooks=_canonical_scan
            )
            if prior_bal is not None:
                if quantize_money(prior_bal, currency=acc.currency) != quantize_money(leg_tx.balance_before, currency=acc.currency):
                    report.add_error(
                        f"{pfx}{'cross-year balance' if is_counterparty else 'Cross-year balance'} continuity error "
                        f"for {acc.display_name}: year {prior_yr} closed at {money_str(prior_bal, currency=acc.currency)} "
                        f"{acc.currency}, but year {leg_tx.year} balance_before is "
                        f"{money_str(leg_tx.balance_before, currency=acc.currency)} {acc.currency}."
                    )
            elif opening_balance is None:
                if wb_path.exists():
                    if is_counterparty:
                        report.add_error(
                            f"Counterparty account {acc.display_name} ({acc.account_id}) opening balance is uninitialized."
                        )
                    else:
                        report.add_error(
                            f"Account {acc.display_name} ({acc.account_id}) opening balance is uninitialized. "
                            "Never default to 0.00 — provide an explicit verified opening balance."
                        )
                else:
                    report.add_error(
                        f"{pfx}{'yearly' if is_counterparty else 'Yearly'} workbook {wb_path.name} is uninitialized "
                        "and no explicit opening balance was provided."
                    )

    ooo_conflict: Optional[Dict[str, Any]] = None
    try:
        ooo_conflict = check_chronological_order_for_account(
            paths,
            acc,
            leg_tx,
            canonical_start_date=canonical_start_date,
            _pre_scanned_workbooks=_canonical_scan,
        )
        if ooo_conflict is not None:
            report.add_error(ooo_conflict["reason"])
    except CanonicalIntegrityError as exc:
        for e in exc.errors:
            report.add_error(e)

    math_report = verify_transaction_math(leg_tx)
    for err in math_report.errors:
        report.add_error(f"Counterparty leg math error: {err}" if is_counterparty else err)
    if not is_counterparty:
        for warn in math_report.warnings:
            report.add_warning(warn)
    return math_report, ooo_conflict


def check_reference_conflicts_with_committed(
    paths: ProjectPaths,
    registry: AccountRegistry,
    tx: TransactionRecord,
    *,
    _pre_scanned_workbooks: Optional[Dict[str, Any]] = None,
) -> List[str]:
    """Flag same-account committed transactions sharing `bank_reference` or `receipt_number` (Scenario 115),
    while permitting cross-account reuse (Scenario 005) and explicitly linked transactions (Scenario 034).
    """
    bref = str(tx.bank_reference or "").strip().lower()
    rno = str(tx.receipt_number or "").strip().lower()
    if not bref and not rno:
        return []

    linked_ids = {normalize_tx_id(x) for x in (tx.related_transaction_ids or []) if str(x).strip()}
    cur_tid = normalize_tx_id(tx.transaction_id) if tx.transaction_id else ""
    acc_up = tx.account_id.strip().upper()
    ccy_up = tx.currency.strip().upper()

    scan = (
        _pre_scanned_workbooks
        if _pre_scanned_workbooks is not None
        else scan_canonical_workbooks(paths, registry, use_derived_cache=True)
    )
    acc_entries = scan.get("by_account", {}).get(tx.account_id, [])
    conflicts: List[str] = []
    for entry in acc_entries:
        txs = entry.get("txs")
        if txs is None and entry.get("workbook_path") is not None:
            acc_obj = entry.get("account") or registry.get_account(tx.account_id)
            if acc_obj is not None:
                txs, _ = parse_canonical_workbook(
                    entry["workbook_path"], acc_obj, project_root=paths.root
                )
        for ex in txs or []:
            ex_tid = normalize_tx_id(ex.transaction_id)
            if ex_tid == cur_tid or ex_tid in linked_ids:
                continue
            if (
                tx.instruction_reference
                and ex.instruction_reference
                and tx.instruction_reference.strip().lower() == ex.instruction_reference.strip().lower()
            ):
                continue
            if ex.account_id.strip().upper() != acc_up or ex.currency.strip().upper() != ccy_up:
                continue
            if bref and ex.bank_reference and ex.bank_reference.strip().lower() == bref:
                conflicts.append(
                    f"Duplicate/edited evidence review required: bank_reference '{tx.bank_reference}' "
                    f"already exists on committed Tx {ex.transaction_id} ({tx.account_id}, {ex.local_date}). "
                    "Attach as an evidence revision (`record_evidence_revision`), link via related_transaction_ids, "
                    "or explicitly confirm `allow_revised_evidence_match=True`."
                )
            if rno and ex.receipt_number and ex.receipt_number.strip().lower() == rno:
                conflicts.append(
                    f"Duplicate/edited evidence review required: receipt_number '{tx.receipt_number}' "
                    f"already exists on committed Tx {ex.transaction_id} ({tx.account_id}, {ex.local_date}). "
                    "Attach as an evidence revision (`record_evidence_revision`) or confirm `allow_revised_evidence_match=True`."
                )
    return conflicts


def record_evidence_revision(
    paths: ProjectPaths,
    registry: AccountRegistry,
    *,
    transaction_id: str,
    account_id: str,
    year: int,
    revised_file_path: Path,
    note: str = "",
    approved: bool = False,
) -> Dict[str, Any]:
    """Preserve an edited/rescanned evidence version alongside a committed transaction WITHOUT
    mutating its finalized immutable HTML proof (Scenario 115).
    """
    if not approved:
        raise PermissionError("Explicit owner approval (`approved=True`) is required to archive an evidence revision.")
    acc = registry.get_account(account_id)
    if acc is None:
        raise ValueError(f"Unknown account_id: {account_id}")
    if not revised_file_path.exists() or not revised_file_path.is_file():
        raise FileNotFoundError(f"Revised evidence file not found: {revised_file_path}")

    norm_tid = normalize_tx_id(transaction_id)
    with ExecutionLock(paths.temporary_dir, owner_script="workflow_engine.py", wait_timeout=5.0):
        assert_no_unresolved_recovery_state(paths, operation=f"record evidence revision for Tx {norm_tid}")
        registry.assert_ledger_compatible(operation=f"record evidence revision for Tx {norm_tid}")

        wb_path = paths.account_workbook(acc.relative_folder, year)
        ev_dir = paths.account_evidence_dir(acc.relative_folder, year)
        if not wb_path.exists():
            raise FileNotFoundError(f"Canonical workbook not found: {wb_path}")
        canonical_start = registry.get_canonical_start_date()
        wb_txs, _ = parse_canonical_workbook(
            wb_path, acc, project_root=paths.root, canonical_start_date=canonical_start
        )
        tx = next((t for t in wb_txs if normalize_tx_id(t.transaction_id) == norm_tid), None)
        if tx is None:
            raise KeyError(f"Transaction '{norm_tid}' not found in {wb_path}.")

        merged_tx, _ = merge_and_sync_json_from_excel(paths, ev_dir, tx, write_updated_json=False)
        html_before_sha: Optional[str] = None
        if merged_tx.html_proof_relative_path:
            hp = paths.resolve_relative(merged_tx.html_proof_relative_path)
            if hp.exists():
                html_before_sha = sha256_file(hp)

        rev_sha = sha256_file(revised_file_path)
        for existing_ev in merged_tx.evidence:
            if existing_ev.sha256 == rev_sha:
                raise ValueError(
                    f"File '{revised_file_path.name}' is byte-identical to original embedded evidence "
                    f"'{existing_ev.original_filename}' (SHA-256 {rev_sha[:12]}...)."
                )
        for existing_rev in merged_tx.evidence_revisions:
            if existing_rev.get("sha256") == rev_sha:
                return {
                    "ok": True,
                    "already_recorded": True,
                    "transaction_id": norm_tid,
                    "revision": existing_rev,
                    "original_html_unchanged": True,
                }

        rev_dir = ev_dir / "Revisions"
        rev_dir.mkdir(parents=True, exist_ok=True)
        rev_num = len(merged_tx.evidence_revisions) + 1
        ext = revised_file_path.suffix.lower() or ".bin"
        archived_name = f"{norm_tid}_rev{rev_num:02d}_{rev_sha[:8]}{ext}"
        archived_path = rev_dir / archived_name
        atomic_copy_file(revised_file_path, archived_path)

        rev_entry = {
            "revision_number": rev_num,
            "original_filename": revised_file_path.name,
            "archived_relative_path": paths.to_relative_posix(archived_path),
            "sha256": rev_sha,
            "size_bytes": archived_path.stat().st_size,
            "bank_reference": merged_tx.bank_reference,
            "receipt_number": merged_tx.receipt_number,
            "note": note or "Reviewed alternate/edited evidence version",
            "recorded_at": datetime.now().isoformat(timespec="seconds"),
        }
        merged_tx.evidence_revisions.append(rev_entry)
        json_path = write_transaction_json(ev_dir, merged_tx)

        html_unchanged = True
        if html_before_sha is not None and merged_tx.html_proof_relative_path:
            hp = paths.resolve_relative(merged_tx.html_proof_relative_path)
            html_unchanged = hp.exists() and sha256_file(hp) == html_before_sha

        return {
            "ok": True,
            "already_recorded": False,
            "transaction_id": norm_tid,
            "account_id": acc.account_id,
            "revision": rev_entry,
            "json_record": paths.to_relative_posix(json_path),
            "original_html_sha256": html_before_sha,
            "original_html_unchanged": html_unchanged,
        }


def reconcile_late_discovered_transaction(
    paths: ProjectPaths,
    registry: AccountRegistry,
    catalog: CategoryCatalog,
    tx: TransactionRecord,
    *,
    approved: bool = False,
    reason: str = "",
    source_evidence_files: Optional[List[Tuple[EvidenceItem, Path]]] = None,
    sync_master: bool = True,
    simulate_interrupt_at_stage: Optional[str] = None,
) -> Dict[str, Any]:
    """Controlled chronological insertion of a late-discovered transaction (Scenario 091).

    Inserts `tx` at its true historical local date with its permanent next canonical ID,
    recalculates every downstream transaction's running balances atomically across sheets/years
    on the account, updates derived JSON sidecars and Master workbooks, and marks affected
    reconciled statement checkpoints as `NEEDS_REVERIFICATION`.
    """
    if not approved:
        raise PermissionError(
            "Explicit owner approval (`approved=True`) is required for controlled late-transaction reconciliation."
        )
    from .bank_statements import (
        STATEMENT_REGISTRY_FILENAME,
        find_affected_reconciliation_checkpoints,
        mark_checkpoints_needs_reverification,
    )

    source_evidence_files = list(source_evidence_files or [])
    tx.transaction_id = normalize_tx_id(tx.transaction_id)
    assign_item_ids(tx.transaction_id, tx.items)
    source_evidence_files = reconcile_evidence_filenames(tx, source_evidence_files)

    with ExecutionLock(paths.temporary_dir, owner_script="workflow_engine.py", wait_timeout=5.0):
        assert_no_unresolved_recovery_state(paths, operation=f"late reconciliation for Tx {tx.transaction_id}")
        registry.assert_ledger_compatible(operation=f"late reconciliation for Tx {tx.transaction_id}")

        acc = registry.get_account(tx.account_id)
        if acc is None:
            raise ValueError(f"Unknown account_id: {tx.account_id}")
        if acc.currency.upper() != tx.currency.upper():
            raise ValueError(f"Currency mismatch: tx={tx.currency} vs account={acc.currency}.")
        ok_cat, msg_cat = catalog.validate(tx.primary_category, tx.primary_subcategory)
        if not ok_cat:
            raise ValueError(f"Primary classification error: {msg_cat}")
        for it in tx.items:
            ok_i, msg_i = catalog.validate(it.category, it.subcategory)
            if not ok_i:
                raise ValueError(f"Item '{it.description}' classification error: {msg_i}")

        pre_scan = scan_canonical_workbooks(paths, registry, use_derived_cache=True)
        if pre_scan["errors"]:
            raise CanonicalIntegrityError("; ".join(pre_scan["errors"]), errors=pre_scan["errors"])
        canonical_start = registry.get_canonical_start_date()
        cutoff_hold = check_cutoff_date_uncertainty(tx, canonical_start)
        if cutoff_hold is not None:
            raise ValueError(cutoff_hold["reason"])
        tx.is_canonical = is_date_canonical(tx.local_date, canonical_start)
        if tx.is_canonical:
            registry.validate_tx_id_for_commit(
                tx.transaction_id,
                account_id=tx.account_id,
                transaction_type=tx.transaction_type,
                local_date=tx.local_date,
                canonical_txs=pre_scan["occurrences"],
            )

        # Gather all workbooks for this account in year >= tx.year
        discovered_wbs, wb_errs = discover_account_workbooks(paths, [acc])
        if wb_errs:
            raise CanonicalIntegrityError("; ".join(wb_errs), errors=wb_errs)
        target_wbs = [(yr, wb_p) for _, yr, _, wb_p in sorted(discovered_wbs, key=lambda x: x[1]) if yr >= tx.year]
        primary_wb = paths.account_workbook(acc.relative_folder, tx.year)
        if not any(yr == tx.year for yr, _ in target_wbs):
            target_wbs.insert(0, (tx.year, primary_wb))

        ev_dir = paths.account_evidence_dir(acc.relative_folder, tx.year)
        planned_html = html_proof_path(ev_dir, tx) if source_evidence_files else None
        planned_json = transaction_json_path(ev_dir, tx)
        acc_dir = paths.account_folder(acc.relative_folder)
        stmt_reg_path = acc_dir / STATEMENT_REGISTRY_FILENAME
        affected_years = sorted({yr for yr, _ in target_wbs})

        # Pre-load existing JSONs for snapshot
        existing_jsons: List[Path] = []
        for yr in affected_years:
            yd = paths.account_evidence_dir(acc.relative_folder, yr)
            if yd.exists():
                existing_jsons.extend(sorted(yd.glob("*.json")))

        session = TemporaryRollbackSession(paths, tx.transaction_id, tx.account_id)
        session.start(
            extra_meta={
                "account_id": tx.account_id,
                "year": tx.year,
                "affected_master_years": affected_years,
                "income_cycle": tx.income_cycle,
                "late_reconciliation_reason": reason,
                "late_reconciliation_rewrites_account_id": tx.account_id,
            }
        )
        try:
            session.snapshot_existing_file(paths.account_registry)
            if stmt_reg_path.exists():
                session.snapshot_existing_file(stmt_reg_path)
            for _, wb_p in target_wbs:
                session.snapshot_existing_file(wb_p)
            for jp in existing_jsons:
                session.snapshot_existing_file(jp)
            for m_yr in affected_years:
                session.snapshot_existing_file(paths.master_workbook(m_yr))
            if planned_html is not None:
                session.register_planned_created_file(planned_html, is_html_proof=True)
            session.register_planned_created_file(planned_json)
            session.update_stage("STAGED")

            proof_link_new: Optional[str] = None
            if source_evidence_files and planned_html is not None:
                staged_html = session.session_dir / planned_html.name
                _, staged_sha, updated_ev = build_html_proof(
                    tx, source_evidence_files, staged_html, allow_staging_overwrite=True
                )
                atomic_replace_file(staged_html, planned_html)
                tx.evidence = updated_ev
                tx.html_proof_relative_path = paths.to_relative_posix(planned_html)
                tx.html_proof_sha256 = staged_sha
                tx.canonical_evidence_account_id = tx.account_id
                proof_link_new = paths.relative_hyperlink(primary_wb, planned_html)

            # Rebuild chronological order & recalculate running balances across affected years/sheets
            running_carry: Optional[Decimal] = None
            modified_txs_by_year: Dict[int, List[TransactionRecord]] = {}
            for yr, wb_p in target_wbs:
                y_ev_dir = paths.account_evidence_dir(acc.relative_folder, yr)
                json_idx = index_transaction_jsons_in_dir(y_ev_dir)
                existing_txs: List[TransactionRecord] = []
                if wb_p.exists():
                    raw_txs, _ = parse_canonical_workbook(
                        wb_p, acc, project_root=paths.root, canonical_start_date=canonical_start
                    )
                    for et in raw_txs:
                        merged_et, _ = merge_and_sync_json_from_excel(
                            paths, y_ev_dir, et, write_updated_json=False, _json_index=json_idx
                        )
                        existing_txs.append(merged_et)
                if yr == tx.year:
                    existing_txs.append(tx)

                # Group by income_cycle preserving sheet order
                wb_obj = openpyxl.load_workbook(wb_p, data_only=False) if wb_p.exists() else None
                sheet_order: List[str] = []
                sheet_opening: Dict[str, Optional[Decimal]] = {}
                sheet_carry: Dict[str, Optional[str]] = {}
                try:
                    if wb_obj is not None:
                        for sn in wb_obj.sheetnames:
                            b2 = str(wb_obj[sn]["B2"].value or "").strip() or sn
                            if "Uninitialized" in b2:
                                continue
                            sheet_order.append(b2)
                            h4 = wb_obj[sn]["H4"].value
                            if isinstance(h4, str) and h4.startswith("=") and "!" in h4:
                                raw_s = h4[1:].split("!", 1)[0]
                                if raw_s.startswith("'") and raw_s.endswith("'"):
                                    raw_s = raw_s[1:-1].replace("''", "'")
                                sheet_carry[b2] = raw_s
                                sheet_opening[b2] = None
                            elif h4 is not None:
                                sheet_opening[b2] = quantize_money(h4)
                                sheet_carry[b2] = None
                finally:
                    if wb_obj is not None:
                        wb_obj.close()

                for t_item in existing_txs:
                    if t_item.income_cycle not in sheet_order:
                        sheet_order.append(t_item.income_cycle)

                by_cycle: Dict[str, List[TransactionRecord]] = {c: [] for c in sheet_order}
                for t_item in existing_txs:
                    by_cycle.setdefault(t_item.income_cycle, []).append(t_item)

                if not wb_p.exists():
                    create_blank_account_workbook(
                        wb_p, year=yr, account_display=acc.display_name, currency=acc.currency
                    )
                wb_edit = openpyxl.load_workbook(wb_p, data_only=False)
                rebuilt_year_txs: List[TransactionRecord] = []
                try:
                    for cyc in sheet_order:
                        cyc_txs = by_cycle.get(cyc) or []
                        cyc_txs.sort(
                            key=lambda t_obj: (
                                t_obj.local_date,
                                t_obj.ordering_time_key(),
                                parse_canonical_tx_number(t_obj.transaction_id) or 0,
                                t_obj.transaction_id,
                            )
                        )
                        if running_carry is None:
                            if sheet_opening.get(cyc) is not None:
                                running_carry = sheet_opening[cyc]
                            elif cyc_txs:
                                running_carry = quantize_money(cyc_txs[0].balance_before)
                        cyc_open = running_carry
                        links: Dict[str, Optional[str]] = {}
                        for t_obj in cyc_txs:
                            assert running_carry is not None
                            t_obj.balance_before = quantize_money(running_carry)
                            amt = quantize_money(t_obj.verified_total)
                            if t_obj.flow_direction == "outgoing":
                                t_obj.balance_after = quantize_money(t_obj.balance_before - amt)
                            elif t_obj.flow_direction == "incoming":
                                t_obj.balance_after = quantize_money(t_obj.balance_before + amt)
                            else:
                                t_obj.balance_after = t_obj.balance_before
                            m_chk = verify_transaction_math(t_obj)
                            if not m_chk.ok:
                                raise ValueError(
                                    f"Math validation failed on Tx {t_obj.transaction_id} during late insert: {m_chk.errors}"
                                )
                            running_carry = t_obj.balance_after
                            if t_obj.transaction_id == tx.transaction_id and proof_link_new:
                                links[t_obj.transaction_id] = proof_link_new
                            elif t_obj.html_proof_relative_path:
                                links[t_obj.transaction_id] = paths.relative_hyperlink(
                                    wb_p, paths.resolve_relative(t_obj.html_proof_relative_path)
                                )
                            else:
                                links[t_obj.transaction_id] = None
                            rebuilt_year_txs.append(t_obj)

                        rebuild_sheet_with_transactions(
                            wb=wb_edit,
                            year=yr,
                            cycle_title=cyc,
                            account_display=acc.display_name,
                            currency=acc.currency,
                            transactions=cyc_txs,
                            proof_hyperlinks=links,
                            opening_balance=cyc_open if not sheet_carry.get(cyc) else None,
                            carry_from_sheet=sheet_carry.get(cyc),
                            is_master=False,
                        )
                    atomic_save_workbook(wb_edit, wb_p)
                finally:
                    wb_edit.close()

                f_chk = validate_workbook_formulas(wb_p)
                if not f_chk.ok:
                    raise RuntimeError(f"Formula validation failed after late insert on {wb_p}: {f_chk.errors}")
                modified_txs_by_year[yr] = rebuilt_year_txs

            if tx.is_canonical:
                registry.ensure_tx_id_registered(
                    tx.transaction_id,
                    tx.account_id,
                    status="COMMITTED",
                    source_fingerprint=_compute_evidence_fingerprint(tx.account_id, source_evidence_files),
                    local_date_str=tx.local_date.isoformat(),
                    local_time_str=tx.observed_time_display(),
                    original_filenames=[ev.original_filename for ev, _ in source_evidence_files],
                    canonical_txs=pre_scan["occurrences"],
                )

            session.update_stage("PRIMARY_COMMITTED")
            if simulate_interrupt_at_stage == "PRIMARY_COMMITTED":
                raise InterruptedError("Simulated interruption at PRIMARY_COMMITTED during late reconciliation.")

            for yr, t_list in modified_txs_by_year.items():
                y_ev_dir = paths.account_evidence_dir(acc.relative_folder, yr)
                for t_obj in t_list:
                    write_transaction_json(y_ev_dir, t_obj)
            session.update_stage("JSON_WRITTEN")

            affected_chks = mark_checkpoints_needs_reverification(
                paths, registry, acc, tx.local_date, tx.transaction_id, reason=reason
            )

            if sync_master:
                for m_yr in affected_years:
                    synchronize_master_workbook(
                        paths, registry, m_yr, regenerate_json_from_excel=False, active_session=session
                    )
            session.update_stage("SYNCHRONIZED")

            final_v = verify_transaction_integrity(paths, registry, tx.transaction_id, check_master=sync_master)
            if not final_v["ok"]:
                raise RuntimeError(f"Post-late-insert verification failed: {final_v['errors']}")

            session.update_stage("COMPLETED")
            session.cleanup()
            return {
                "ok": True,
                "transaction_id": tx.transaction_id,
                "account_id": acc.account_id,
                "affected_years": affected_years,
                "affected_checkpoints": affected_chks,
                "recalculated_balance_after": str(tx.balance_after),
                "final_verification": final_v,
            }
        except InterruptedError:
            raise
        except Exception:
            session.rollback()
            raise


def _rebuild_single_account_from_year(
    paths: ProjectPaths,
    acc: AccountRecord,
    *,
    start_year: int,
    canonical_start: date,
    add_tx: Optional[TransactionRecord] = None,
    add_proof_link: Optional[str] = None,
    remove_tx_id: Optional[str] = None,
    target_wbs: List[Tuple[int, Path]],
) -> Dict[int, List[TransactionRecord]]:
    """Shared helper to rebuild chronological running balances on one account from `start_year` onward."""
    running_carry: Optional[Decimal] = None
    modified_txs_by_year: Dict[int, List[TransactionRecord]] = {}
    norm_remove = normalize_tx_id(remove_tx_id) if remove_tx_id else None

    for yr, wb_p in target_wbs:
        y_ev_dir = paths.account_evidence_dir(acc.relative_folder, yr)
        json_idx = index_transaction_jsons_in_dir(y_ev_dir)
        existing_txs: List[TransactionRecord] = []
        if wb_p.exists():
            raw_txs, _ = parse_canonical_workbook(
                wb_p, acc, project_root=paths.root, canonical_start_date=canonical_start
            )
            for et in raw_txs:
                if norm_remove is not None and normalize_tx_id(et.transaction_id) == norm_remove:
                    continue
                merged_et, _ = merge_and_sync_json_from_excel(
                    paths, y_ev_dir, et, write_updated_json=False, _json_index=json_idx
                )
                existing_txs.append(merged_et)
        if add_tx is not None and yr == add_tx.year:
            existing_txs.append(add_tx)

        wb_obj = openpyxl.load_workbook(wb_p, data_only=False) if wb_p.exists() else None
        sheet_order: List[str] = []
        sheet_opening: Dict[str, Optional[Decimal]] = {}
        sheet_carry: Dict[str, Optional[str]] = {}
        try:
            if wb_obj is not None:
                for sn in wb_obj.sheetnames:
                    b2 = str(wb_obj[sn]["B2"].value or "").strip() or sn
                    if "Uninitialized" in b2:
                        continue
                    sheet_order.append(b2)
                    h4 = wb_obj[sn]["H4"].value
                    if isinstance(h4, str) and h4.startswith("=") and "!" in h4:
                        raw_s = h4[1:].split("!", 1)[0]
                        if raw_s.startswith("'") and raw_s.endswith("'"):
                            raw_s = raw_s[1:-1].replace("''", "'")
                        sheet_carry[b2] = raw_s
                        sheet_opening[b2] = None
                    elif h4 is not None:
                        sheet_opening[b2] = quantize_money(h4)
                        sheet_carry[b2] = None
        finally:
            if wb_obj is not None:
                wb_obj.close()

        for t_item in existing_txs:
            if t_item.income_cycle not in sheet_order:
                sheet_order.append(t_item.income_cycle)

        by_cycle: Dict[str, List[TransactionRecord]] = {c: [] for c in sheet_order}
        for t_item in existing_txs:
            by_cycle.setdefault(t_item.income_cycle, []).append(t_item)

        if not wb_p.exists():
            create_blank_account_workbook(
                wb_p, year=yr, account_display=acc.display_name, currency=acc.currency
            )
        wb_edit = openpyxl.load_workbook(wb_p, data_only=False)
        rebuilt_year_txs: List[TransactionRecord] = []
        try:
            for cyc in sheet_order:
                cyc_txs = by_cycle.get(cyc) or []
                cyc_txs.sort(
                    key=lambda t_obj: (
                        t_obj.local_date,
                        t_obj.ordering_time_key(),
                        parse_canonical_tx_number(t_obj.transaction_id) or 0,
                        t_obj.transaction_id,
                    )
                )
                if running_carry is None:
                    if sheet_opening.get(cyc) is not None:
                        running_carry = sheet_opening[cyc]
                    elif cyc_txs:
                        running_carry = quantize_money(cyc_txs[0].balance_before)
                cyc_open = running_carry
                links: Dict[str, Optional[str]] = {}
                for t_obj in cyc_txs:
                    assert running_carry is not None
                    t_obj.balance_before = quantize_money(running_carry)
                    amt = quantize_money(t_obj.verified_total)
                    if t_obj.flow_direction == "outgoing":
                        t_obj.balance_after = quantize_money(t_obj.balance_before - amt)
                    elif t_obj.flow_direction == "incoming":
                        t_obj.balance_after = quantize_money(t_obj.balance_before + amt)
                    else:
                        t_obj.balance_after = t_obj.balance_before
                    m_chk = verify_transaction_math(t_obj)
                    if not m_chk.ok:
                        raise ValueError(
                            f"Math validation failed on Tx {t_obj.transaction_id} during rebuild: {m_chk.errors}"
                        )
                    running_carry = t_obj.balance_after
                    if add_tx is not None and t_obj.transaction_id == add_tx.transaction_id and add_proof_link:
                        links[t_obj.transaction_id] = add_proof_link
                    elif t_obj.html_proof_relative_path:
                        links[t_obj.transaction_id] = paths.relative_hyperlink(
                            wb_p, paths.resolve_relative(t_obj.html_proof_relative_path)
                        )
                    else:
                        links[t_obj.transaction_id] = None
                    rebuilt_year_txs.append(t_obj)

                if cyc_txs or cyc in sheet_opening:
                    rebuild_sheet_with_transactions(
                        wb=wb_edit,
                        year=yr,
                        cycle_title=cyc,
                        account_display=acc.display_name,
                        currency=acc.currency,
                        transactions=cyc_txs,
                        proof_hyperlinks=links,
                        opening_balance=cyc_open if not sheet_carry.get(cyc) else None,
                        carry_from_sheet=sheet_carry.get(cyc),
                        is_master=False,
                    )
            atomic_save_workbook(wb_edit, wb_p)
        finally:
            wb_edit.close()

        f_chk = validate_workbook_formulas(wb_p)
        if not f_chk.ok:
            raise RuntimeError(f"Formula validation failed after rebuild on {wb_p}: {f_chk.errors}")
        modified_txs_by_year[yr] = rebuilt_year_txs

    return modified_txs_by_year


def correct_posted_transaction(
    paths: ProjectPaths,
    registry: AccountRegistry,
    catalog: CategoryCatalog,
    *,
    transaction_id: str,
    current_account_id: str,
    current_year: int,
    new_account_id: Optional[str] = None,
    new_local_date: Optional[date] = None,
    new_income_cycle: Optional[str] = None,
    reason: str = "",
    approved: bool = False,
    sync_master: bool = True,
    simulate_interrupt_at_stage: Optional[str] = None,
) -> Dict[str, Any]:
    """Auditable posted-transaction correction for account reassignment (Scenario 092) or
    cross-year / cross-cutoff date correction (Scenario 099).

    Atomically moves or re-dates the posted record, rebuilds chronological running balances on
    all affected accounts/years, preserves the original immutable HTML proof (verifying SHA-256),
    preserves transaction ID & dependent links, marks affected statement checkpoints as
    `NEEDS_REVERIFICATION`, appends a `correction_history` entry, and supports full crash rollback.
    """
    if not approved:
        raise PermissionError(
            "Explicit owner approval (`approved=True`) is required for posted-transaction corrections."
        )
    if new_account_id is None and new_local_date is None and new_income_cycle is None:
        raise ValueError("Specify at least one correction target: new_account_id, new_local_date, or new_income_cycle.")

    from .bank_statements import (
        STATEMENT_REGISTRY_FILENAME,
        mark_checkpoints_needs_reverification,
    )

    norm_tid = normalize_tx_id(transaction_id)
    with ExecutionLock(paths.temporary_dir, owner_script="workflow_engine.py", wait_timeout=5.0):
        assert_no_unresolved_recovery_state(paths, operation=f"correct Tx {norm_tid}")
        registry.assert_ledger_compatible(operation=f"correct Tx {norm_tid}")

        old_acc = registry.get_account(current_account_id)
        if old_acc is None:
            raise ValueError(f"Unknown current_account_id: {current_account_id}")
        target_acc = registry.get_account(new_account_id) if new_account_id else old_acc
        if target_acc is None:
            raise ValueError(f"Unknown new_account_id: {new_account_id}")
        if target_acc.currency.upper() != old_acc.currency.upper():
            raise ValueError(
                f"Cannot reassign Tx '{norm_tid}' across different currencies "
                f"({old_acc.currency} -> {target_acc.currency})."
            )

        canonical_start = registry.get_canonical_start_date()
        old_wb = paths.account_workbook(old_acc.relative_folder, current_year)
        old_ev_dir = paths.account_evidence_dir(old_acc.relative_folder, current_year)
        if not old_wb.exists():
            raise FileNotFoundError(f"Canonical workbook not found: {old_wb}")

        old_txs, _ = parse_canonical_workbook(
            old_wb, old_acc, project_root=paths.root, canonical_start_date=canonical_start
        )
        orig_raw = next((t for t in old_txs if normalize_tx_id(t.transaction_id) == norm_tid), None)
        if orig_raw is None:
            raise KeyError(f"Transaction '{norm_tid}' not found in {old_wb}.")
        orig_tx, _ = merge_and_sync_json_from_excel(paths, old_ev_dir, orig_raw, write_updated_json=False)
        old_json_path = find_json_for_tx_id(old_ev_dir, orig_tx.transaction_id)

        pre_scan = scan_canonical_workbooks(paths, registry, use_derived_cache=True)
        dependent_tx_ids: List[str] = []
        for wb_e in pre_scan.get("workbooks") or []:
            for t in wb_e.get("txs") or []:
                if normalize_tx_id(t.transaction_id) == norm_tid:
                    continue
                if any(normalize_tx_id(rid) == norm_tid for rid in t.related_transaction_ids):
                    dependent_tx_ids.append(t.transaction_id)
        dependent_tx_ids = sorted(set(dependent_tx_ids))

        old_date = orig_tx.local_date
        old_cycle = orig_tx.income_cycle
        old_is_canonical = orig_tx.is_canonical
        eff_date = new_local_date or orig_tx.local_date
        eff_year = eff_date.year
        eff_cycle = new_income_cycle or orig_tx.income_cycle
        eff_is_canonical = is_date_canonical(eff_date, canonical_start)

        html_sha_before: Optional[str] = None
        if orig_tx.html_proof_relative_path:
            hp = paths.resolve_relative(orig_tx.html_proof_relative_path)
            if hp.exists():
                html_sha_before = sha256_file(hp)

        crossed_cutoff_to_historical = (
            bool(old_is_canonical)
            and not bool(eff_is_canonical)
            and parse_canonical_tx_number(orig_tx.transaction_id) is not None
        )
        new_tx_id = f"H{orig_tx.transaction_id}" if crossed_cutoff_to_historical else orig_tx.transaction_id

        corr_record = {
            "corrected_at": datetime.now().isoformat(timespec="seconds"),
            "reason": reason or "Owner-approved posted correction",
            "previous_transaction_id": orig_tx.transaction_id,
            "new_transaction_id": new_tx_id,
            "previous_account_id": old_acc.account_id,
            "new_account_id": target_acc.account_id,
            "previous_local_date": old_date.isoformat(),
            "new_local_date": eff_date.isoformat(),
            "previous_income_cycle": old_cycle,
            "new_income_cycle": eff_cycle,
            "previous_is_canonical": old_is_canonical,
            "new_is_canonical": eff_is_canonical,
            "crossed_year_boundary": eff_year != current_year,
            "crossed_canonical_cutoff": bool(old_is_canonical) != bool(eff_is_canonical),
            "dependent_transaction_ids": dependent_tx_ids,
        }
        updated_tx = TransactionRecord(
            transaction_id=new_tx_id,
            account_id=target_acc.account_id,
            account_display_name=target_acc.display_name,
            currency=target_acc.currency,
            transaction_type=orig_tx.transaction_type,
            title=orig_tx.title,
            summary_description=orig_tx.summary_description,
            primary_category=orig_tx.primary_category,
            primary_subcategory=orig_tx.primary_subcategory,
            local_date=eff_date,
            posting_date=orig_tx.posting_date,
            local_time=orig_tx.local_time,
            time_precision=orig_tx.time_precision,
            local_time_range_start=orig_tx.local_time_range_start,
            local_time_range_end=orig_tx.local_time_range_end,
            country=orig_tx.country,
            income_cycle=eff_cycle,
            items=list(orig_tx.items),
            verified_total=orig_tx.verified_total,
            balance_before=orig_tx.balance_before,
            balance_after=orig_tx.balance_after,
            local_timezone=orig_tx.local_timezone,
            utc_offset=orig_tx.utc_offset,
            bank_timestamp=orig_tx.bank_timestamp,
            bank_timezone=orig_tx.bank_timezone,
            gps_coordinates=orig_tx.gps_coordinates,
            location_name=orig_tx.location_name,
            merchant=orig_tx.merchant,
            receipt_number=orig_tx.receipt_number,
            bank_reference=orig_tx.bank_reference,
            bank_recipient_name=orig_tx.bank_recipient_name,
            attribution_confirmed=orig_tx.attribution_confirmed,
            receipt_subtotal=orig_tx.receipt_subtotal,
            receipt_tax_total=orig_tx.receipt_tax_total,
            receipt_final_total=orig_tx.receipt_final_total,
            receipt_discount_total=orig_tx.receipt_discount_total,
            receipt_service_charge=orig_tx.receipt_service_charge,
            receipt_rounding_adjustment=orig_tx.receipt_rounding_adjustment,
            bank_deduction=orig_tx.bank_deduction,
            tip_amount=orig_tx.tip_amount,
            pending_hold_id=orig_tx.pending_hold_id,
            late_capture_flag=orig_tx.late_capture_flag,
            purchase_currency=orig_tx.purchase_currency,
            purchase_amount=orig_tx.purchase_amount,
            exchange_rate=orig_tx.exchange_rate,
            quoted_exchange_rate=orig_tx.quoted_exchange_rate,
            fee_breakdown_status=orig_tx.fee_breakdown_status,
            fx_difference_amount=orig_tx.fx_difference_amount,
            fx_difference_currency=orig_tx.fx_difference_currency,
            excess_refund_reason=orig_tx.excess_refund_reason,
            excess_refund_classification=orig_tx.excess_refund_classification,
            refund_allocations=list(orig_tx.refund_allocations),
            instruction_reference=orig_tx.instruction_reference,
            cross_date_sweep=orig_tx.cross_date_sweep,
            dst_ambiguity_status=orig_tx.dst_ambiguity_status,
            flow_direction=orig_tx.flow_direction,
            counterparty_account_id=orig_tx.counterparty_account_id,
            counterparty_account_display=orig_tx.counterparty_account_display,
            counterparty_currency=orig_tx.counterparty_currency,
            counterparty_amount=orig_tx.counterparty_amount,
            event_leg_count=orig_tx.event_leg_count,
            event_leg_role=orig_tx.event_leg_role,
            event_account_ids=list(orig_tx.event_account_ids),
            related_transaction_ids=list(orig_tx.related_transaction_ids),
            obligations=list(orig_tx.obligations),
            evidence=list(orig_tx.evidence),
            evidence_revisions=list(orig_tx.evidence_revisions),
            html_proof_relative_path=orig_tx.html_proof_relative_path,
            html_proof_sha256=orig_tx.html_proof_sha256,
            canonical_evidence_account_id=orig_tx.canonical_evidence_account_id or old_acc.account_id,
            ocr_verification=dict(orig_tx.ocr_verification),
            owner_approval=dict(orig_tx.owner_approval),
            metadata_provenance=dict(orig_tx.metadata_provenance),
            correction_history=[*orig_tx.correction_history, corr_record],
            is_canonical=eff_is_canonical,
        )

        affected_accs = [old_acc] if target_acc.account_id == old_acc.account_id else [old_acc, target_acc]
        wbs_by_acc: Dict[str, List[Tuple[int, Path]]] = {}
        affected_years: set[int] = {current_year, eff_year}
        for a in affected_accs:
            disc, errs = discover_account_workbooks(paths, [a])
            if errs:
                raise CanonicalIntegrityError("; ".join(errs), errors=errs)
            min_yr = min(current_year, eff_year) if a.account_id == target_acc.account_id else current_year
            w_list = [(yr, wp) for _, yr, _, wp in sorted(disc, key=lambda x: x[1]) if yr >= min_yr]
            if a.account_id == target_acc.account_id and not any(yr == eff_year for yr, _ in w_list):
                w_list.append((eff_year, paths.account_workbook(a.relative_folder, eff_year)))
                w_list.sort(key=lambda x: x[0])
            wbs_by_acc[a.account_id] = w_list
            for yr, _ in w_list:
                affected_years.add(yr)

        new_ev_dir = paths.account_evidence_dir(target_acc.relative_folder, eff_year)
        new_json_planned = transaction_json_path(new_ev_dir, updated_tx)
        new_proof_link: Optional[str] = None
        if updated_tx.html_proof_relative_path:
            new_wb_p = paths.account_workbook(target_acc.relative_folder, eff_year)
            new_proof_link = paths.relative_hyperlink(
                new_wb_p, paths.resolve_relative(updated_tx.html_proof_relative_path)
            )

        session = TemporaryRollbackSession(paths, updated_tx.transaction_id, target_acc.account_id)
        session.operation_type = "posted_correction"
        session.start(
            extra_meta={
                "account_id": target_acc.account_id,
                "year": eff_year,
                "affected_master_years": sorted(affected_years),
                "correction_reason": reason,
                "late_reconciliation_rewrites_account_ids": [a.account_id for a in affected_accs],
            }
        )
        try:
            session.snapshot_existing_file(paths.account_registry)
            for a in affected_accs:
                sr_p = paths.account_folder(a.relative_folder) / STATEMENT_REGISTRY_FILENAME
                if sr_p.exists():
                    session.snapshot_existing_file(sr_p)
                for yr, wp in wbs_by_acc[a.account_id]:
                    session.snapshot_existing_file(wp)
                    yd = paths.account_evidence_dir(a.relative_folder, yr)
                    if yd.exists():
                        for jp in sorted(yd.glob("*.json")):
                            session.snapshot_existing_file(jp)
            for m_yr in sorted(affected_years):
                session.snapshot_existing_file(paths.master_workbook(m_yr))
            if not new_json_planned.exists():
                session.register_planned_created_file(new_json_planned)
            session.update_stage("STAGED")

            rebuilt_map: Dict[str, Dict[int, List[TransactionRecord]]] = {}
            if target_acc.account_id == old_acc.account_id:
                rebuilt_map[old_acc.account_id] = _rebuild_single_account_from_year(
                    paths,
                    old_acc,
                    start_year=min(current_year, eff_year),
                    canonical_start=canonical_start,
                    add_tx=updated_tx,
                    add_proof_link=new_proof_link,
                    remove_tx_id=orig_tx.transaction_id,
                    target_wbs=wbs_by_acc[old_acc.account_id],
                )
            else:
                rebuilt_map[old_acc.account_id] = _rebuild_single_account_from_year(
                    paths,
                    old_acc,
                    start_year=current_year,
                    canonical_start=canonical_start,
                    add_tx=None,
                    remove_tx_id=orig_tx.transaction_id,
                    target_wbs=wbs_by_acc[old_acc.account_id],
                )
                rebuilt_map[target_acc.account_id] = _rebuild_single_account_from_year(
                    paths,
                    target_acc,
                    start_year=eff_year,
                    canonical_start=canonical_start,
                    add_tx=updated_tx,
                    add_proof_link=new_proof_link,
                    remove_tx_id=None,
                    target_wbs=wbs_by_acc[target_acc.account_id],
                )

            if registry.get_reservation(orig_tx.transaction_id) is not None:
                wb_reg = openpyxl.load_workbook(paths.account_registry)
                try:
                    ws_res = wb_reg["Number Reservations"]
                    for rr in range(3, ws_res.max_row + 1):
                        cid = ws_res.cell(rr, 1).value
                        if cid and normalize_tx_id(str(cid)) == norm_tid:
                            ws_res.cell(rr, 2).value = target_acc.account_id
                            if crossed_cutoff_to_historical:
                                ws_res.cell(rr, 3).value = "ROLLED_BACK_ID_RETIRED"
                            else:
                                ws_res.cell(rr, 5).value = eff_date.isoformat()
                            break
                    atomic_save_workbook(wb_reg, paths.account_registry)
                finally:
                    wb_reg.close()

            session.update_stage("PRIMARY_COMMITTED")
            if simulate_interrupt_at_stage == "PRIMARY_COMMITTED":
                raise InterruptedError("Simulated interruption at PRIMARY_COMMITTED during posted correction.")

            if old_json_path is not None and old_json_path.exists() and old_json_path.resolve() != new_json_planned.resolve():
                old_json_path.unlink()

            for a in affected_accs:
                for yr, t_list in rebuilt_map[a.account_id].items():
                    yd = paths.account_evidence_dir(a.relative_folder, yr)
                    yd.mkdir(parents=True, exist_ok=True)
                    for t_obj in t_list:
                        write_transaction_json(yd, t_obj)
            session.update_stage("JSON_WRITTEN")

            affected_chks: List[Dict[str, Any]] = []
            affected_chks.extend(
                mark_checkpoints_needs_reverification(
                    paths, registry, old_acc, old_date, updated_tx.transaction_id, reason=reason
                )
            )
            if target_acc.account_id != old_acc.account_id or eff_date != old_date:
                affected_chks.extend(
                    mark_checkpoints_needs_reverification(
                        paths, registry, target_acc, eff_date, updated_tx.transaction_id, reason=reason
                    )
                )

            if sync_master:
                for m_yr in sorted(affected_years):
                    synchronize_master_workbook(
                        paths, registry, m_yr, regenerate_json_from_excel=False, active_session=session
                    )
            session.update_stage("SYNCHRONIZED")

            html_unchanged = True
            if html_sha_before is not None and updated_tx.html_proof_relative_path:
                hp = paths.resolve_relative(updated_tx.html_proof_relative_path)
                html_unchanged = hp.exists() and sha256_file(hp) == html_sha_before

            session.update_stage("COMPLETED")
            session.cleanup()
            return {
                "ok": True,
                "transaction_id": updated_tx.transaction_id,
                "correction": corr_record,
                "affected_years": sorted(affected_years),
                "affected_checkpoints": affected_chks,
                "dependent_transaction_ids": dependent_tx_ids,
                "original_html_unchanged": html_unchanged,
                "new_balance_after": str(updated_tx.balance_after),
            }
        except InterruptedError:
            raise
        except Exception:
            session.rollback()
            raise


def build_accounting_preview(
    paths: ProjectPaths,
    registry: AccountRegistry,
    catalog: CategoryCatalog,
    tx: TransactionRecord,
    source_evidence_files: Optional[List[Tuple[EvidenceItem, Path]]] = None,
    opening_balance_if_uninitialized: Optional[Decimal] = None,
    *,
    counterparty_tx: Optional[TransactionRecord] = None,
    counterparty_opening_balance: Optional[Decimal] = None,
    additional_legs: Optional[List[TransactionRecord]] = None,
    additional_opening_balances: Optional[Dict[str, Decimal]] = None,
    settlement_targets: Optional[List[Dict[str, Any]]] = None,
    start_new_income_cycle: bool = False,
    previous_income_cycle: Optional[str] = None,
    allow_revised_evidence_match: bool = False,
    allow_closed_account_trailing: bool = False,
    _canonical_scan: Optional[Dict[str, Any]] = None,
) -> Dict[str, Any]:
    """Validate everything strictly (zero unsafe defaults, unresolved recovery enforcement,
    global ID availability, transfer pairs, settlement targets, out-of-order protection)
    and build Stage 8 Accounting Preview.
    """
    report = ValidationReport()
    source_evidence_files = source_evidence_files or []

    recovery_state = inspect_unresolved_recovery_state(paths)
    if recovery_state["has_unresolved"]:
        report.add_error(
            f"UNRESOLVED RECOVERY STATE: Resolve interrupted operation(s) before committing new "
            f"transactions ({recovery_state['summary']}). Run `Transaction.py --command recover`."
        )

    acc = registry.get_account(tx.account_id)
    if acc is None:
        report.add_error(f"Account '{tx.account_id}' not found in Account Registry.")
        return {"validation": report.to_dict()}

    if acc.status.lower() != "active":
        trailing_allowed_types = {
            "refund_full",
            "refund_partial",
            "income_additional_allowance",
            "financial_charge",
            "payment_reversal",
            "other",
        }
        if allow_closed_account_trailing and tx.transaction_type in trailing_allowed_types:
            report.add_warning(
                f"Explicit closed-account trailing movement approved on Closed account "
                f"'{acc.account_id}' ({acc.display_name}); account remains Closed ({acc.closing_date or 'closed'})."
            )
        else:
            report.add_error(
                f"Account '{acc.account_id}' ({acc.display_name}) is {acc.status}. "
                "Cannot commit new transactions to a closed account (pass allow_closed_account_trailing=True "
                "for an explicit trailing refund or trailing interest workflow)."
            )
    if acc.currency.upper() != tx.currency.upper():
        report.add_error(
            f"Currency mismatch: transaction uses '{tx.currency}', but account "
            f"{acc.display_name} is denominated in '{acc.currency}'."
        )

    declined_rejected = False
    pay_st = str(tx.payment_status or "").strip().lower()
    if pay_st in DECLINED_PAYMENT_STATUSES:
        declined_rejected = True
        report.add_error(
            f"Declined/failed payment (payment_status='{pay_st}') produces no posted cash movement "
            "or spending and must NOT be committed or consume a canonical transaction number."
        )

    if not tx.country or not tx.country.strip():
        report.add_error("Physical transaction country is unknown/blank. Explicit verification required.")
    if not tx.income_cycle or not tx.income_cycle.strip() or "Uninitialized" in tx.income_cycle:
        report.add_error("Income cycle is unknown/uninitialized. Confirm an explicit income cycle.")
    if tx.local_date is None:
        report.add_error("Local transaction date is unknown. Explicit verification required.")
    if tx.time_precision == "exact" and tx.local_time is None:
        report.add_error("Local transaction time is unknown. Explicit verification required (or specify time_precision='date_only'/'time_range').")
    elif tx.time_precision == "time_range":
        if tx.local_time_range_start is None or tx.local_time_range_end is None:
            report.add_error("time_precision='time_range' requires both local_time_range_start and local_time_range_end.")
        elif tx.local_time_range_start > tx.local_time_range_end:
            report.add_error("local_time_range_start must not exceed local_time_range_end.")
    if tx.utc_offset:
        try:
            validate_utc_offset(tx.utc_offset)
        except ValueError as exc:
            report.add_error(str(exc))
    if tx.local_timezone and tx.time_precision == "exact" and tx.local_time is not None:
        dst_chk = check_local_timestamp_dst_status(
            tx.local_date, tx.local_time, tx.local_timezone, tx.utc_offset
        )
        if dst_chk["nonexistent"]:
            report.add_error(dst_chk["warning"])
        elif dst_chk["ambiguous"]:
            tx.dst_ambiguity_status = dst_chk["status"]
            report.add_warning(dst_chk["warning"])
    if counterparty_tx is not None and counterparty_tx.utc_offset:
        try:
            validate_utc_offset(counterparty_tx.utc_offset)
        except ValueError as exc:
            report.add_error(f"Counterparty {exc}")
    for add_leg in (additional_legs or []):
        if add_leg.utc_offset:
            try:
                validate_utc_offset(add_leg.utc_offset)
            except ValueError as exc:
                report.add_error(f"Additional leg ({add_leg.account_id}) {exc}")

    # Single canonical scan shared across ID validation, chronology, duplicate evidence, and obligations
    scan = (
        _canonical_scan
        if _canonical_scan is not None
        else scan_canonical_workbooks(paths, registry, use_derived_cache=True, active_year=tx.year)
    )

    pending_hold_capture_preview: List[Dict[str, Any]] = []
    try:
        from .pending_events import preview_pending_transaction_holds

        pending_hold_capture_preview = preview_pending_transaction_holds(paths, registry, tx)
    except Exception as exc:
        report.add_error(f"Pending hold capture validation failed: {exc}")

    compat = registry.check_ledger_compatibility(
        check_records=True, canonical_txs=scan["occurrences"]
    )
    canonical_start_date: Optional[date] = None
    if not compat["ok"]:
        for c_err in compat["errors"]:
            report.add_error(c_err)
    if compat["canonical_start_date"] is not None:
        canonical_start_date = date.fromisoformat(compat["canonical_start_date"])

    pending_cutoff_review = check_cutoff_date_uncertainty(tx, canonical_start_date)
    if pending_cutoff_review is not None:
        report.add_error(pending_cutoff_review["reason"])

    if tx.local_date is not None and canonical_start_date is not None:
        if not is_date_canonical(tx.local_date, canonical_start_date):
            tx.is_canonical = False
            if counterparty_tx is not None:
                counterparty_tx.is_canonical = False
            for add_leg in (additional_legs or []):
                add_leg.is_canonical = False
            if parse_canonical_tx_number(tx.transaction_id) is not None:
                report.add_error(
                    f"Historical transaction dated {tx.local_date} (< {canonical_start_date}) "
                    f"must NOT consume canonical transaction number '{tx.transaction_id}'."
                )
        else:
            tx.is_canonical = True
            if counterparty_tx is not None:
                counterparty_tx.is_canonical = True
            for add_leg in (additional_legs or []):
                add_leg.is_canonical = True

    if start_new_income_cycle:
        if tx.transaction_type != "income_regular_allowance":
            report.add_error(
                f"Only Regular Allowance may start a new income cycle; transaction type is '{tx.transaction_type}'."
            )
        prev_c = previous_income_cycle or registry.get_state("Current Active Income Cycle") or ""
        if prev_c and sanitize_sheet_title(prev_c) == sanitize_sheet_title(tx.income_cycle):
            report.add_error(
                f"New income cycle name '{tx.income_cycle}' must differ from previous active cycle '{prev_c}'."
            )

    if tx.is_canonical:
        if scan["errors"]:
            for e in scan["errors"]:
                report.add_error(e)
        else:
            ev_fp = _compute_evidence_fingerprint(tx.account_id, source_evidence_files)
            ev_orig_names = [ev.original_filename for ev, _ in source_evidence_files]
            try:
                registry.validate_tx_id_for_commit(
                    tx.transaction_id,
                    account_id=tx.account_id,
                    transaction_type=tx.transaction_type,
                    counterparty_account_id=(
                        counterparty_tx.account_id if counterparty_tx is not None else tx.counterparty_account_id
                    ),
                    source_fingerprint=ev_fp,
                    evidence_original_filenames=ev_orig_names,
                    local_date=tx.local_date,
                    canonical_txs=scan["occurrences"],
                )
            except CanonicalIntegrityError as exc:
                for e in exc.errors:
                    report.add_error(e)
            except (ValueError, PermissionError) as exc:
                report.add_error(str(exc))

    cp_acc = registry.get_account(counterparty_tx.account_id) if counterparty_tx is not None else None
    all_event_legs: List[TransactionRecord] = [tx]
    if counterparty_tx is not None:
        all_event_legs.append(counterparty_tx)
    if additional_legs:
        all_event_legs.extend(additional_legs)
    is_multi_leg = len(all_event_legs) > 2 or any(l.event_leg_count is not None for l in all_event_legs)
    if is_multi_leg:
        all_accs_map = {a.account_id: a for a in registry.list_accounts(include_closed=True)}
        for ml_err in validate_multi_leg_event(
            all_event_legs,
            accounts_by_id=all_accs_map,
            require_active_accounts=True,
            require_exchange_rate=True,
        ):
            report.add_error(ml_err)
    elif tx.transaction_type in TRANSFER_TRANSACTION_TYPES or counterparty_tx is not None:
        for tr_err in validate_transfer_pair(
            tx,
            counterparty_tx,
            account_a=acc,
            account_b=cp_acc,
            require_active_accounts=True,
            require_exchange_rate=True,
            require_counterparty_links=True,
        ):
            report.add_error(tr_err)

    math_report, pending_resolution = _validate_leg_preview(
        paths, catalog, acc, tx, opening_balance_if_uninitialized, report,
        is_counterparty=False, canonical_start_date=canonical_start_date, _canonical_scan=scan,
    )

    cp_preview_summary: Optional[Dict[str, Any]] = None
    if counterparty_tx is not None and cp_acc is not None:
        _, cp_ooo = _validate_leg_preview(
            paths, catalog, cp_acc, counterparty_tx, counterparty_opening_balance, report,
            is_counterparty=True, canonical_start_date=canonical_start_date, _canonical_scan=scan,
        )
        if cp_ooo is not None and pending_resolution is None:
            pending_resolution = cp_ooo
        cp_preview_summary = {
            "account": f"{cp_acc.account_id} — {cp_acc.display_name} ({cp_acc.currency})",
            "flow_direction": counterparty_tx.flow_direction,
            "balance_before": f"{quantize_money(counterparty_tx.balance_before):.2f} {counterparty_tx.currency}",
            "actual_account_movement": f"{quantize_money(counterparty_tx.verified_total):.2f} {counterparty_tx.currency}",
            "balance_after": f"{quantize_money(counterparty_tx.balance_after):.2f} {counterparty_tx.currency}",
        }

    additional_leg_summaries: List[Dict[str, Any]] = []
    add_open_map = additional_opening_balances or {}
    for add_leg in (additional_legs or []):
        add_acc = registry.get_account(add_leg.account_id)
        if add_acc is None:
            report.add_error(f"Additional leg account '{add_leg.account_id}' not found in Account Registry.")
            continue
        _, add_ooo = _validate_leg_preview(
            paths, catalog, add_acc, add_leg, add_open_map.get(add_acc.account_id), report,
            is_counterparty=True, canonical_start_date=canonical_start_date, _canonical_scan=scan,
        )
        if add_ooo is not None and pending_resolution is None:
            pending_resolution = add_ooo
        additional_leg_summaries.append(
            {
                "account": f"{add_acc.account_id} — {add_acc.display_name} ({add_acc.currency})",
                "role": add_leg.event_leg_role,
                "flow_direction": add_leg.flow_direction,
                "balance_before": f"{quantize_money(add_leg.balance_before):.2f} {add_leg.currency}",
                "actual_account_movement": f"{quantize_money(add_leg.verified_total):.2f} {add_leg.currency}",
                "balance_after": f"{quantize_money(add_leg.balance_after):.2f} {add_leg.currency}",
            }
        )

    if source_evidence_files:
        try:
            for dup in check_duplicate_evidence(
                paths, registry, source_evidence_files, _pre_scanned_workbooks=scan
            ):
                report.add_error(dup)
        except CanonicalIntegrityError as exc:
            for e in exc.errors:
                report.add_error(e)

    if not allow_revised_evidence_match:
        for ref_err in check_reference_conflicts_with_committed(
            paths, registry, tx, _pre_scanned_workbooks=scan
        ):
            report.add_error(ref_err)

    travel_hint = lookup_travel_location_verified(
        paths.journal_travel_timeline,
        local_date_val=tx.local_date,
        local_time_val=tx.local_time,
        local_timezone=tx.local_timezone,
        utc_offset=tx.utc_offset,
    )
    if travel_hint:
        if travel_hint.ambiguous:
            report.add_warning(
                f"Travel boundary date: multiple countries ({', '.join(travel_hint.candidate_countries)}) "
                f"overlap {tx.local_date} and no verified timezone/UTC offset was supplied. "
                f"Verify physical country '{tx.country}' manually."
            )
        elif (
            travel_hint.country
            and tx.country
            and not travel_hint.is_transit
            and travel_hint.country.lower() != tx.country.lower()
        ):
            report.add_warning(
                f"Location check: Transaction country is '{tx.country}', whereas Journal Travel timeline "
                f"suggests '{travel_hint.country}' ({travel_hint.period_id}, mode={travel_hint.resolution_mode}). "
                "Verified transaction-specific evidence takes priority."
            )

    open_obs: List[Dict[str, Any]] = []
    try:
        all_obs_preview = find_all_obligations(
            paths, registry, only_open=False, _pre_scanned_workbooks=scan
        )
        open_obs = [
            o for o in all_obs_preview
            if o["obligation"].status not in CLOSED_OBLIGATION_STATUSES
        ]
        if tx.transaction_type == "purchase":
            dep_items_sum = quantize_money(
                sum(
                    (
                        quantize_money(it.final_price)
                        for it in tx.items
                        if (it.category or "").strip() == "Refundable Deposits"
                        and (it.subcategory or "").strip() == "Deposit Paid"
                    ),
                    ZERO,
                )
            )
            dep_obs_sum = quantize_money(
                sum(
                    (
                        quantize_money(ob.original_amount)
                        for ob in tx.obligations
                        if ob.obligation_type == "deposit_recoverable"
                        and ob.currency.upper() == tx.currency.upper()
                    ),
                    ZERO,
                )
            )
            if dep_items_sum > ZERO and dep_obs_sum == ZERO:
                report.add_error(
                    f"Transaction includes Refundable Deposits / Deposit Paid item(s) totaling "
                    f"{dep_items_sum:.2f} {tx.currency} without a matching 'deposit_recoverable' obligation."
                )
            elif dep_items_sum > ZERO and dep_obs_sum != dep_items_sum:
                report.add_error(
                    f"Refundable Deposits / Deposit Paid item total ({dep_items_sum:.2f} {tx.currency}) "
                    f"does not match 'deposit_recoverable' obligation total ({dep_obs_sum:.2f} {tx.currency})."
                )

        if tx.transaction_type == "money_in_transit_sent":
            if tx.flow_direction != "outgoing":
                report.add_error(
                    f"Transaction type 'money_in_transit_sent' must have flow_direction='outgoing', got '{tx.flow_direction}'."
                )
            transit_obs = [
                ob for ob in tx.obligations
                if ob.obligation_type == "money_in_transit" and ob.currency.upper() == tx.currency.upper()
            ]
            if not transit_obs:
                report.add_error(
                    "Transaction type 'money_in_transit_sent' requires an explicit 'money_in_transit' "
                    "obligation recording ONLY the owner's verified amount in transit."
                )
            else:
                transit_sum = quantize_money(sum((quantize_money(o.original_amount) for o in transit_obs), ZERO))
                if transit_sum != quantize_money(tx.verified_total):
                    report.add_error(
                        f"Money-in-transit obligation total ({transit_sum:.2f} {tx.currency}) must match "
                        f"verified amount sent ({quantize_money(tx.verified_total):.2f} {tx.currency}); "
                        "do not record an unowned intermediary account's full balance."
                    )

        if tx.transaction_type == "money_in_transit_received":
            if tx.flow_direction != "incoming":
                report.add_error(
                    f"Transaction type 'money_in_transit_received' must have flow_direction='incoming', got '{tx.flow_direction}'."
                )
            if not settlement_targets:
                report.add_error(
                    "Transaction type 'money_in_transit_received' must link via settlement_targets "
                    "to an open 'money_in_transit' obligation from the deposit event."
                )

        if tx.transaction_type == "opening_obligation":
            if tx.flow_direction != "non_monetary":
                report.add_error("Transaction type 'opening_obligation' must use flow_direction='non_monetary'.")
            if not tx.obligations:
                report.add_error("Transaction type 'opening_obligation' requires at least one carried-in obligation.")
        if tx.transaction_type == "cash_reconciliation" and acc is not None and acc.account_type != "Physical Cash":
            report.add_error(
                f"Transaction type 'cash_reconciliation' applies only to Physical Cash accounts (got '{acc.account_type}')."
            )
        if tx.transaction_type == "refund_pending":
            if tx.flow_direction != "non_monetary":
                report.add_error(
                    f"Transaction type 'refund_pending' must have flow_direction='non_monetary', got '{tx.flow_direction}'."
                )
            if not tx.related_transaction_ids:
                report.add_error(
                    "Transaction type 'refund_pending' must reference the original purchase transaction ID in related_transaction_ids."
                )
            pend_obs = [
                ob for ob in tx.obligations
                if ob.obligation_type == "refund_pending" and ob.currency.upper() == tx.currency.upper()
            ]
            if not pend_obs:
                report.add_error(
                    "Transaction type 'refund_pending' requires an explicit 'refund_pending' obligation "
                    "matching the expected refund amount."
                )
            else:
                pend_sum = quantize_money(sum((quantize_money(o.original_amount) for o in pend_obs), ZERO))
                if pend_sum != quantize_money(tx.verified_total):
                    report.add_error(
                        f"Pending refund obligation total ({pend_sum:.2f} {tx.currency}) must match "
                        f"expected refund amount ({quantize_money(tx.verified_total):.2f} {tx.currency})."
                    )

        if tx.bank_recipient_name and not tx.attribution_confirmed:
            if tx.transaction_type in (
                *IN_TRANSIT_TRANSACTION_TYPES,
                "shared_payment_repayment_paid",
                "loan_repayment_paid",
                "shared_payment_reimbursement",
                "loan_repayment_received",
                "deposit_returned",
            ):
                report.add_error(
                    f"Displayed bank recipient name '{tx.bank_recipient_name}' alone is insufficient attribution. "
                    "Explicitly verify the economic counterparty/purpose and confirm attribution (`attribution_confirmed=True`)."
                )

        # Scenario 024: Cumulative refund excess check against original purchase(s)
        if tx.transaction_type in ("refund_full", "refund_partial") and (
            tx.related_transaction_ids or tx.refund_allocations
        ):
            txs_by_norm: Dict[str, List[TransactionRecord]] = {}
            for wb_e in scan.get("workbooks") or []:
                for existing_t in wb_e.get("txs") or []:
                    txs_by_norm.setdefault(normalize_tx_id(existing_t.transaction_id), []).append(existing_t)

            check_targets: List[Tuple[str, Decimal]] = []
            if tx.refund_allocations:
                for alloc in tx.refund_allocations:
                    check_targets.append((normalize_tx_id(str(alloc.get("tx_id") or "")), quantize_money(alloc.get("amount") or ZERO)))
            else:
                for rid in tx.related_transaction_ids:
                    n_rid = normalize_tx_id(rid)
                    orig_matches = [
                        t for t in txs_by_norm.get(n_rid, []) if t.transaction_type != "refund_pending"
                    ]
                    if orig_matches:
                        check_targets.append((n_rid, quantize_money(tx.verified_total)))
                        break

            for orig_nid, this_ref_amt in check_targets:
                orig_list = [t for t in txs_by_norm.get(orig_nid, []) if t.transaction_type != "refund_pending"]
                if not orig_list:
                    continue
                same_ccy_origs = [t for t in orig_list if t.currency.upper() == tx.currency.upper()]
                if not same_ccy_origs:
                    continue
                orig_cap = quantize_money(sum((quantize_money(t.verified_total) for t in same_ccy_origs), ZERO))
                prior_ref_sum = ZERO
                prior_rev_sum = ZERO
                for wb_e in scan.get("workbooks") or []:
                    for existing_t in wb_e.get("txs") or []:
                        if existing_t.currency.upper() != tx.currency.upper():
                            continue
                        if normalize_tx_id(existing_t.transaction_id) == normalize_tx_id(tx.transaction_id):
                            continue
                        if existing_t.transaction_type in ("refund_full", "refund_partial"):
                            if existing_t.refund_allocations:
                                for ea in existing_t.refund_allocations:
                                    if normalize_tx_id(str(ea.get("tx_id") or "")) == orig_nid:
                                        prior_ref_sum = quantize_money(prior_ref_sum + quantize_money(ea.get("amount") or ZERO))
                            elif any(normalize_tx_id(r) == orig_nid for r in existing_t.related_transaction_ids):
                                prior_ref_sum = quantize_money(prior_ref_sum + quantize_money(existing_t.verified_total))
                        elif existing_t.transaction_type == "payment_reversal":
                            if any(normalize_tx_id(r) == orig_nid for r in existing_t.related_transaction_ids):
                                prior_rev_sum = quantize_money(prior_rev_sum + quantize_money(existing_t.verified_total))
                cum_ref = quantize_money(max(ZERO, quantize_money(prior_ref_sum - prior_rev_sum)) + this_ref_amt)
                if cum_ref > orig_cap:
                    excess_amt = quantize_money(cum_ref - orig_cap)
                    if not (tx.excess_refund_reason and tx.excess_refund_classification):
                        report.add_error(
                            f"EXCESS REFUND DETECTED on original Tx '{orig_nid}': cumulative refunds "
                            f"({cum_ref:.2f} {tx.currency}) exceed original purchase ({orig_cap:.2f} {tx.currency}) "
                            f"by {excess_amt:.2f} {tx.currency}. Supply explicit excess_refund_reason and "
                            "excess_refund_classification to approve."
                        )
                    else:
                        report.add_warning(
                            f"Approved excess refund of {excess_amt:.2f} {tx.currency} against Tx '{orig_nid}' "
                            f"classified as '{tx.excess_refund_classification}' ({tx.excess_refund_reason})."
                        )

        if settlement_targets:
            applied_by_ob: Dict[Tuple[str, str], Decimal] = {}
            seen_target_events: set[Tuple[str, str, str]] = set()
            norm_cur_tx_id = normalize_tx_id(tx.transaction_id)
            total_settled_this_tx = ZERO
            total_mit_cash_settled = ZERO
            has_mit_cross_currency = False
            for st in settlement_targets:
                is_forf = bool(st.get("is_forfeiture", False))
                is_wo = bool(st.get("is_write_off", False))
                is_rev = bool(st.get("is_reversal", False))
                is_deny = bool(st.get("is_denial", False))
                if is_forf and is_wo:
                    report.add_error(
                        f"Settlement target for {st.get('obligation_id') or '?'} cannot set "
                        "both is_forfeiture=True and is_write_off=True."
                    )
                    continue
                if sum(1 for fl in (is_forf, is_wo, is_rev, is_deny) if fl) > 1:
                    report.add_error(
                        f"Settlement target for {st.get('obligation_id') or '?'} cannot combine multiple "
                        "adjustment flags (forfeiture/write_off/reversal/denial)."
                    )
                    continue
                explicit_ev = str(st.get("event_type") or "").strip().lower()
                ev_kind = explicit_ev or (
                    "forfeiture"
                    if is_forf
                    else ("write_off" if is_wo else ("reversal" if is_rev else ("denial" if is_deny else "settlement")))
                )
                orig_tid = normalize_tx_id(str(st.get("original_tx_id") or ""))
                ob_id = str(st.get("obligation_id") or "").strip()
                ev_target_key = (orig_tid, ob_id, ev_kind)
                if ev_target_key in seen_target_events:
                    report.add_error(
                        f"Duplicate/replayed {ev_kind} target for obligation '{ob_id}' on Transaction '{orig_tid}' "
                        "within the same commit."
                    )
                    continue
                seen_target_events.add(ev_target_key)
                matched_ob = next(
                    (
                        o
                        for o in all_obs_preview
                        if normalize_tx_id(str(o["transaction_id"])) == orig_tid
                        and o["obligation"].obligation_id == ob_id
                    ),
                    None,
                )
                if matched_ob is None:
                    report.add_error(
                        f"Settlement target obligation '{ob_id}' on Transaction '{orig_tid}' "
                        "not found in canonical Excel workbooks."
                    )
                    continue
                ob_obj = matched_ob["obligation"]
                ob_obj.refresh_status()
                if ev_kind == "settlement" and any(
                    normalize_tx_id(s.settlement_tx_id) == norm_cur_tx_id for s in ob_obj.settlements
                ):
                    report.add_error(
                        f"Duplicate/replayed settlement event: Transaction '{tx.transaction_id}' "
                        f"is already recorded on obligation '{ob_id}'."
                    )
                    continue
                if ev_kind != "settlement" and any(
                    a.event_type == ev_kind and normalize_tx_id(a.settlement_tx_id) == norm_cur_tx_id
                    for a in ob_obj.adjustments
                ):
                    report.add_error(
                        f"Duplicate/replayed {ev_kind} event: Transaction '{tx.transaction_id}' "
                        f"is already recorded on obligation '{ob_id}'."
                    )
                    continue
                amt = quantize_money(st.get("amount") or ZERO)
                if ev_kind not in ("waiver", "revision") and amt <= ZERO:
                    report.add_error(f"Settlement amount for {ob_id} must be positive, got {amt:.2f}.")
                    continue
                allow_x_ccy = bool(st.get("allow_cross_currency", False))
                if not allow_x_ccy and ob_obj.currency.upper() != tx.currency.upper():
                    report.add_error(
                        f"Settlement currency mismatch for {ob_id}: obligation is {ob_obj.currency}, "
                        f"settlement transaction is {tx.currency}."
                    )
                if allow_x_ccy and ob_obj.currency.upper() != tx.currency.upper():
                    has_mit_cross_currency = True
                if tx.transaction_type == "money_in_transit_received" and ob_obj.obligation_type != "money_in_transit":
                    report.add_error(
                        f"Transaction 'money_in_transit_received' can only settle 'money_in_transit' obligations, "
                        f"got '{ob_obj.obligation_type}' on {ob_id}."
                    )
                if tx.transaction_type == "shared_payment_repayment_paid" and ob_obj.obligation_type not in (
                    "payable_shared",
                    "advance_held",
                    "deposit_repayable",
                    "customer_prepayment",
                ):
                    report.add_error(
                        f"Transaction 'shared_payment_repayment_paid' must settle a 'payable_shared', "
                        f"'advance_held', 'deposit_repayable', or 'customer_prepayment' obligation, "
                        f"got '{ob_obj.obligation_type}' on {ob_id}."
                    )
                if tx.transaction_type == "loan_repayment_paid" and ob_obj.obligation_type not in (
                    "loan_payable",
                    "installment_payable",
                ):
                    report.add_error(
                        f"Transaction 'loan_repayment_paid' must settle a 'loan_payable' or 'installment_payable' "
                        f"obligation, got '{ob_obj.obligation_type}' on {ob_id}."
                    )
                if tx.transaction_type in ("refund_full", "refund_partial") and ob_obj.obligation_type not in (
                    "refund_pending",
                    "chargeback_claim",
                ):
                    report.add_error(
                        f"Posted refund '{tx.transaction_type}' can only settle 'refund_pending' or "
                        f"'chargeback_claim' obligations, got '{ob_obj.obligation_type}' on {ob_id}."
                    )
                if ob_obj.obligation_type == "customer_prepayment" and not (tx.cancellation_policy or ob_obj.policy_terms):
                    report.add_error(
                        f"Settling customer_prepayment obligation '{ob_id}' requires an explicit cancellation_policy."
                    )
                total_settled_this_tx = quantize_money(total_settled_this_tx + amt)
                if ev_kind == "settlement":
                    total_mit_cash_settled = quantize_money(total_mit_cash_settled + amt)
                key = (orig_tid, ob_id)
                if ev_kind == "reversal":
                    if amt > ob_obj.settled_amount:
                        report.add_error(
                            f"Reversal amount ({amt:.2f} {ob_obj.currency}) exceeds settled balance "
                            f"({ob_obj.settled_amount:.2f} {ob_obj.currency}) on {ob_id}."
                        )
                elif ev_kind not in ("denial", "capitalized_interest", "waiver", "revision"):
                    applied_by_ob[key] = quantize_money(applied_by_ob.get(key, ZERO) + amt)
                    if applied_by_ob[key] > ob_obj.remaining_amount:
                        report.add_error(
                            f"Settlement amount ({applied_by_ob[key]:.2f} {ob_obj.currency}) exceeds "
                            f"remaining balance ({ob_obj.remaining_amount:.2f} {ob_obj.currency}) on {ob_id}."
                        )
            # Bilateral debt offset conservation check (Scenario 067)
            offset_rec_sum = ZERO
            offset_pay_sum = ZERO
            has_offset = False
            for st in settlement_targets:
                if str(st.get("event_type") or "").strip().lower() != "offset":
                    continue
                has_offset = True
                orig_tid_o = normalize_tx_id(str(st.get("original_tx_id") or ""))
                ob_id_o = str(st.get("obligation_id") or "").strip()
                m_o = next(
                    (
                        o for o in all_obs_preview
                        if normalize_tx_id(str(o["transaction_id"])) == orig_tid_o
                        and o["obligation"].obligation_id == ob_id_o
                    ),
                    None,
                )
                if m_o is None:
                    continue
                otype = m_o["obligation"].obligation_type
                oamt = quantize_money(st.get("amount") or ZERO)
                if otype in ("receivable_shared", "subscription_shared", "loan_receivable", "deposit_recoverable", "insurance_claim_receivable"):
                    offset_rec_sum = quantize_money(offset_rec_sum + oamt)
                elif otype in ("payable_shared", "loan_payable", "installment_payable", "advance_held", "deposit_repayable", "customer_prepayment"):
                    offset_pay_sum = quantize_money(offset_pay_sum + oamt)
            if has_offset and offset_rec_sum != offset_pay_sum:
                report.add_error(
                    f"Bilateral offset imbalance: receivable offset ({offset_rec_sum:.2f}) != "
                    f"payable offset ({offset_pay_sum:.2f}). Both sides must match to the cent."
                )
            if (
                tx.transaction_type == "money_in_transit_received"
                and not has_mit_cross_currency
                and total_mit_cash_settled != quantize_money(tx.verified_total)
            ):
                report.add_error(
                    f"Money-in-transit arrival total ({quantize_money(tx.verified_total):.2f} {tx.currency}) "
                    f"must equal sum of settled in-transit cash amounts ({total_mit_cash_settled:.2f} {tx.currency})."
                )
    except Exception as exc:
        report.add_error(
            f"Cannot scan canonical obligations across account workbooks: {type(exc).__name__}: {exc}"
        )
    outstanding_summary = [
        {
            "tx_id": o["transaction_id"],
            "obligation_id": o["obligation"].obligation_id,
            "type": o["obligation"].obligation_type,
            "counterparty": o["obligation"].counterparty,
            "remaining": f"{o['obligation'].remaining_amount:.2f} {o['obligation'].currency}",
            "status": o["obligation"].status,
        }
        for o in open_obs
    ]

    item_preview = []
    for it in tx.items:
        tax_disp = (
            "Unknown"
            if it.tax_amount is None
            else (
                f"0.00 {tx.currency} ({it.tax_mode})"
                if quantize_money(it.tax_amount) == ZERO
                else f"{quantize_money(it.tax_amount):.2f} {tx.currency}"
            )
        )
        item_preview.append(
            {
                "item_id": it.item_id,
                "description": it.description,
                "category": it.category,
                "subcategory": it.subcategory,
                "pre_tax_price": f"{quantize_money(it.pre_tax_price):.2f} {tx.currency}"
                if it.pre_tax_price is not None
                else "Unknown",
                "tax_amount": tax_disp,
                "final_price": f"{quantize_money(it.final_price):.2f} {tx.currency}",
                "running_balance": f"{quantize_money(it.running_balance):.2f} {tx.currency}"
                if it.running_balance is not None
                else "N/A",
            }
        )

    return {
        "transaction_id": tx.transaction_id,
        "account": f"{acc.account_id} — {acc.display_name} ({acc.currency})",
        "transaction_type": tx.transaction_type,
        "income_cycle": tx.income_cycle,
        "start_new_income_cycle": start_new_income_cycle,
        "flow_direction": tx.flow_direction,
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
        "country": tx.country,
        "local_timezone": tx.local_timezone,
        "utc_offset": tx.utc_offset,
        "bank_timestamp": tx.bank_timestamp,
        "bank_timezone": tx.bank_timezone,
        "gps_coordinates": tx.gps_coordinates,
        "location_name": tx.location_name,
        "balance_before": f"{quantize_money(tx.balance_before):.2f} {tx.currency}",
        "items": item_preview,
        "independent_verification": math_report.checks,
        "total_receipt_amount": (
            f"{quantize_money(tx.receipt_final_total):.2f} {tx.purchase_currency or tx.currency}"
            if tx.receipt_final_total is not None
            else "Not provided"
        ),
        "total_bank_deduction": (
            f"{quantize_money(tx.bank_deduction):.2f} {tx.currency}"
            if tx.bank_deduction is not None
            else ("0.00 (Non-Monetary)" if tx.flow_direction == "non_monetary" else "Not provided")
        ),
        "actual_account_movement": f"{quantize_money(tx.verified_total):.2f} {tx.currency}",
        "total_tax": math_report.checks.get("calculated_tax"),
        "balance_after": f"{quantize_money(tx.balance_after):.2f} {tx.currency}",
        "counterparty_leg": cp_preview_summary,
        **({"additional_legs": additional_leg_summaries} if additional_leg_summaries else {}),
        "new_obligations": [o.to_dict() for o in tx.obligations],
        "existing_open_obligations": outstanding_summary,
        "pending_resolution": pending_resolution,
        "pending_hold_capture": pending_hold_capture_preview,
        **({"pending_cutoff_review": pending_cutoff_review} if pending_cutoff_review is not None else {}),
        **({"declined_payment_rejected": True} if declined_rejected else {}),
        "travel_hint": (
            {
                "country": travel_hint.country,
                "city": travel_hint.city,
                "timezone": travel_hint.timezone,
                "period_id": travel_hint.period_id,
                "ambiguous": travel_hint.ambiguous,
                "resolution_mode": travel_hint.resolution_mode,
                "candidate_countries": travel_hint.candidate_countries,
            }
            if travel_hint
            else None
        ),
        "validation": report.to_dict(),
    }


def _provision_new_income_cycle_across_accounts(
    paths: ProjectPaths,
    registry: AccountRegistry,
    *,
    year: int,
    new_cycle: str,
    previous_cycle: Optional[str],
    skip_account_ids: set[str],
) -> List[str]:
    """Provision the confirmed new income-cycle worksheet consistently across all other active
    accounts — including cross-year workbook creation carrying forward prior-year closing balances
    without ever fabricating opening balances for uninitialized accounts.
    """
    provisioned: List[str] = []

    for other_acc in registry.list_accounts(include_closed=False):
        if other_acc.account_id in skip_account_ids:
            continue
        other_wb_path = paths.account_workbook(other_acc.relative_folder, year)
        if not other_wb_path.exists():
            paths.account_evidence_dir(other_acc.relative_folder, year).mkdir(parents=True, exist_ok=True)
            paths.account_statements_dir(other_acc.relative_folder, year).mkdir(parents=True, exist_ok=True)
            prior_bal, _ = get_account_prior_year_closing_balance(paths, other_acc, year)
            create_blank_account_workbook(
                other_wb_path,
                year=year,
                account_display=other_acc.display_name,
                currency=other_acc.currency,
                cycle_title=new_cycle,
                opening_balance=prior_bal,  # None if uninitialized — NEVER fabricate 0.00!
            )
            f_chk = validate_workbook_formulas(other_wb_path)
            if not f_chk.ok:
                raise RuntimeError(
                    f"Formula validation failed after cross-year cycle provisioning '{new_cycle}' on "
                    f"{other_acc.display_name}: {f_chk.errors}"
                )
            provisioned.append(other_acc.account_id)
            continue

        wb = openpyxl.load_workbook(other_wb_path, data_only=False)
        try:
            if resolve_cycle_sheet_name(wb, new_cycle) is not None:
                continue

            eff_carry = None
            if previous_cycle:
                prev_sh = resolve_cycle_sheet_name(wb, previous_cycle)
                if prev_sh and prev_sh in wb.sheetnames:
                    bal_prev, _, _ = get_latest_account_balance(other_wb_path, previous_cycle)
                    if bal_prev is not None:
                        eff_carry = prev_sh
            if eff_carry is None:
                bal_last, last_sh, _ = get_latest_account_balance(other_wb_path)
                if bal_last is not None and last_sh and last_sh in wb.sheetnames:
                    eff_carry = last_sh

            opening_val: Optional[Decimal] = None
            if eff_carry is None:
                opening_val, _ = get_account_prior_year_closing_balance(paths, other_acc, year)

            ensure_cycle_worksheet(
                wb,
                year=year,
                cycle_title=new_cycle,
                account_display=other_acc.display_name,
                currency=other_acc.currency,
                opening_balance=opening_val,  # NEVER fabricate 0.00 for uninitialized accounts!
                carry_from_sheet=eff_carry,
                is_master=False,
            )
            atomic_save_workbook(wb, other_wb_path)
        finally:
            wb.close()
        f_chk = validate_workbook_formulas(other_wb_path)
        if not f_chk.ok:
            raise RuntimeError(
                f"Formula validation failed after provisioning cycle '{new_cycle}' on "
                f"{other_acc.display_name}: {f_chk.errors}"
            )
        provisioned.append(other_acc.account_id)
    return provisioned


def _write_account_leg_workbook(
    wb_path: Path,
    acc: AccountRecord,
    leg_tx: TransactionRecord,
    *,
    opening_balance: Optional[Decimal],
    carry_sheet: Optional[str],
    proof_link: Optional[str],
    draw_connections: bool = False,
    error_label: str = "Primary",
    on_after_save: Optional[Callable[[], None]] = None,
) -> Tuple[Path, str]:
    """Create/load, append transaction block, save atomically, and validate formulas for one leg."""
    eff_opening = opening_balance if opening_balance is not None else leg_tx.balance_before
    if not wb_path.exists():
        create_blank_account_workbook(
            wb_path,
            year=leg_tx.year,
            account_display=acc.display_name,
            currency=acc.currency,
            cycle_title=leg_tx.income_cycle,
            opening_balance=eff_opening,
        )
    wb = openpyxl.load_workbook(wb_path, data_only=False)
    try:
        ws = ensure_cycle_worksheet(
            wb,
            year=leg_tx.year,
            cycle_title=leg_tx.income_cycle,
            account_display=acc.display_name,
            currency=acc.currency,
            opening_balance=eff_opening,
            carry_from_sheet=carry_sheet,
            is_master=False,
        )
        append_transaction_to_sheet(ws, leg_tx, proof_hyperlink=proof_link)
        if draw_connections and leg_tx.related_transaction_ids:
            draw_visual_connections(ws, [[leg_tx.transaction_id, *leg_tx.related_transaction_ids]])
        atomic_save_workbook(wb, wb_path)
    finally:
        wb.close()
    if on_after_save is not None:
        on_after_save()

    f_check = validate_workbook_formulas(wb_path)
    if not f_check.ok:
        raise RuntimeError(f"{error_label} Excel formula validation failed: {f_check.errors}")
    return wb_path.resolve(), sha256_file(wb_path)


def _plan_and_start_commit_session(
    paths: ProjectPaths,
    registry: AccountRegistry,
    tx: TransactionRecord,
    *,
    counterparty_tx: Optional[TransactionRecord],
    additional_leg_specs: Optional[List[Tuple[TransactionRecord, AccountRecord, Path, Path, Optional[Decimal]]]] = None,
    settlement_targets: Optional[List[Dict[str, Any]]],
    start_new_income_cycle: bool,
    source_evidence_files: List[Tuple[EvidenceItem, Path]],
    commit_approval_id: str,
    wb_path: Path,
    ev_dir: Path,
    cp_wb_path: Optional[Path],
    cp_ev_dir: Optional[Path],
    pre_scan: Dict[str, Any],
) -> Tuple[TemporaryRollbackSession, set[int], Optional[Path], List[Path], List[Path], Path, Optional[Path], List[Path], Path]:
    """Build complete pre-mutation target plan and start the crash-safe rollback session."""
    affected_master_years = {tx.year}
    if counterparty_tx is not None:
        affected_master_years.add(counterparty_tx.year)
    for add_tx, _, _, _, _ in (additional_leg_specs or []):
        affected_master_years.add(add_tx.year)

    settlement_snapshot_paths: List[Path] = []
    settlement_planned_created_jsons: List[Path] = []
    if settlement_targets:
        all_obs = find_all_obligations(
            paths, registry, only_open=False, _pre_scanned_workbooks=pre_scan
        )
        tx_by_wb_id: Dict[Tuple[Path, str], TransactionRecord] = {}
        for wb_e in pre_scan.get("workbooks") or []:
            wb_p_e = wb_e["workbook_path"]
            for t_e in wb_e.get("txs") or []:
                tx_by_wb_id[(wb_p_e, normalize_tx_id(t_e.transaction_id))] = t_e
        for st in settlement_targets:
            norm_orig_tid = normalize_tx_id(str(st["original_tx_id"]))
            matched_ob = next(
                (
                    ob_entry
                    for ob_entry in all_obs
                    if normalize_tx_id(str(ob_entry["transaction_id"])) == norm_orig_tid
                    and ob_entry["obligation"].obligation_id == st["obligation_id"]
                ),
                None,
            )
            if matched_ob is None:
                raise KeyError(
                    f"Obligation '{st['obligation_id']}' on Transaction '{st['original_tx_id']}' "
                    "not found in canonical Excel workbooks."
                )
            settlement_snapshot_paths.append(matched_ob["workbook_path"])
            if matched_ob.get("json_path"):
                settlement_snapshot_paths.append(matched_ob["json_path"])
            else:
                orig_t_obj = tx_by_wb_id.get((matched_ob["workbook_path"], norm_orig_tid))
                if orig_t_obj is not None and matched_ob.get("evidence_dir") is not None:
                    settlement_planned_created_jsons.append(
                        transaction_json_path(matched_ob["evidence_dir"], orig_t_obj)
                    )
            affected_master_years.add(int(matched_ob["year"]))

    def _collect_new_dirs(target_dirs: List[Path], acc_list: List[Path]) -> None:
        for target_d in target_dirs:
            chain: List[Path] = []
            cur = target_d
            while not cur.exists() and cur != cur.parent:
                chain.append(cur)
                cur = cur.parent
            for d in reversed(chain):
                if d not in acc_list:
                    acc_list.append(d)

    cycle_provision_workbooks: List[Path] = []
    cycle_provision_new_dirs: List[Path] = []
    acc_rec = registry.get_account(tx.account_id)
    if acc_rec is not None and not wb_path.exists():
        _collect_new_dirs(
            [
                paths.account_evidence_dir(acc_rec.relative_folder, tx.year),
                paths.account_statements_dir(acc_rec.relative_folder, tx.year),
            ],
            cycle_provision_new_dirs,
        )
    if counterparty_tx is not None and cp_wb_path is not None and not cp_wb_path.exists():
        cp_rec = registry.get_account(counterparty_tx.account_id)
        if cp_rec is not None:
            _collect_new_dirs(
                [
                    paths.account_evidence_dir(cp_rec.relative_folder, counterparty_tx.year),
                    paths.account_statements_dir(cp_rec.relative_folder, counterparty_tx.year),
                ],
                cycle_provision_new_dirs,
            )
    for add_tx, add_acc, add_wb_p, _, _ in (additional_leg_specs or []):
        if not add_wb_p.exists():
            _collect_new_dirs(
                [
                    paths.account_evidence_dir(add_acc.relative_folder, add_tx.year),
                    paths.account_statements_dir(add_acc.relative_folder, add_tx.year),
                ],
                cycle_provision_new_dirs,
            )
    for m_year in sorted(affected_master_years):
        m_wb = paths.master_workbook(m_year)
        if not m_wb.exists():
            _collect_new_dirs([m_wb.parent], cycle_provision_new_dirs)
    if start_new_income_cycle:
        skip_ids = {tx.account_id}
        if counterparty_tx is not None:
            skip_ids.add(counterparty_tx.account_id)
        for add_tx, _, _, _, _ in (additional_leg_specs or []):
            skip_ids.add(add_tx.account_id)
        for other_acc in registry.list_accounts(include_closed=False):
            if other_acc.account_id not in skip_ids:
                o_wb = paths.account_workbook(other_acc.relative_folder, tx.year)
                cycle_provision_workbooks.append(o_wb)
                if not o_wb.exists():
                    _collect_new_dirs(
                        [
                            paths.account_evidence_dir(other_acc.relative_folder, tx.year),
                            paths.account_statements_dir(other_acc.relative_folder, tx.year),
                        ],
                        cycle_provision_new_dirs,
                    )

    planned_html_path: Optional[Path] = html_proof_path(ev_dir, tx) if source_evidence_files else None
    planned_primary_json = transaction_json_path(ev_dir, tx)
    planned_cp_json = (
        transaction_json_path(cp_ev_dir, counterparty_tx)
        if (counterparty_tx is not None and cp_ev_dir is not None)
        else None
    )
    planned_additional_jsons = [
        transaction_json_path(add_ev_dir, add_tx)
        for add_tx, _, _, add_ev_dir, _ in (additional_leg_specs or [])
    ]
    appr_path = approval_file_path(paths, commit_approval_id)

    session = TemporaryRollbackSession(paths, tx.transaction_id, tx.account_id)
    session.start(
        extra_meta={
            "account_id": tx.account_id,
            "counterparty_account_id": counterparty_tx.account_id if counterparty_tx else None,
            "additional_account_ids": [add_tx.account_id for add_tx, _, _, _, _ in (additional_leg_specs or [])],
            "year": tx.year,
            "affected_master_years": sorted(affected_master_years),
            "settlement_target_obligations": [
                {"tx_id": tid_k, "obligation_id": ob_k}
                for tid_k, ob_k in sorted(
                    {
                        (normalize_tx_id(str(st["original_tx_id"])), str(st["obligation_id"]))
                        for st in (settlement_targets or [])
                        if st.get("original_tx_id") and st.get("obligation_id")
                    }
                )
            ],
            "income_cycle": tx.income_cycle,
            "commit_approval_id": commit_approval_id,
            "raw_files_rel": [paths.to_relative_posix(p) for _, p in source_evidence_files],
        }
    )
    for new_d in cycle_provision_new_dirs:
        session.register_planned_created_dir(new_d)
    for planned_st_jp in settlement_planned_created_jsons:
        session.register_planned_created_file(planned_st_jp)
    return (
        session,
        affected_master_years,
        planned_html_path,
        cycle_provision_workbooks,
        settlement_snapshot_paths,
        planned_primary_json,
        planned_cp_json,
        planned_additional_jsons,
        appr_path,
    )


_COMMITTED_REQUESTS_FILENAME = ".committed_requests.json"


def _committed_requests_path(paths: ProjectPaths) -> Path:
    return paths.master_records_dir / _COMMITTED_REQUESTS_FILENAME


def _load_committed_requests(paths: ProjectPaths) -> Dict[str, Any]:
    p = _committed_requests_path(paths)
    if not p.exists():
        return {}
    try:
        data = json.loads(p.read_text(encoding="utf-8"))
        return data if isinstance(data, dict) else {}
    except Exception:
        return {}


def _save_committed_request(paths: ProjectPaths, request_id: str, record: Dict[str, Any]) -> None:
    paths.master_records_dir.mkdir(parents=True, exist_ok=True)
    store = _load_committed_requests(paths)
    store[request_id] = record
    atomic_write_json(_committed_requests_path(paths), store)


def _assert_workbooks_unlocked_preflight(target_paths: Sequence[Path]) -> None:
    """Fail safely BEFORE mutating any workbook if any target workbook is open/locked (Scenario 116)."""
    seen: set[Path] = set()
    for p in target_paths:
        if p is None:
            continue
        res_p = p.resolve()
        if res_p in seen:
            continue
        seen.add(res_p)
        lo_lock = res_p.parent / f".~lock.{res_p.name}#"
        excel_lock = res_p.parent / f"~${res_p.name}"
        if lo_lock.exists():
            raise PermissionError(
                f"WORKBOOK LOCKED / OPEN: LibreOffice lock file '{lo_lock.name}' detected for "
                f"'{res_p.name}'. Close the workbook before committing so no partial posting occurs."
            )
        if excel_lock.exists():
            raise PermissionError(
                f"WORKBOOK LOCKED / OPEN: Excel lock file '{excel_lock.name}' detected for "
                f"'{res_p.name}'. Close the workbook before committing so no partial posting occurs."
            )
        if res_p.exists() and res_p.is_file():
            fd: Optional[int] = None
            try:
                fd = os.open(str(res_p), os.O_RDWR)
                if os.name == "nt":
                    import msvcrt

                    size = os.fstat(fd).st_size
                    if size > 0:
                        os.lseek(fd, 0, os.SEEK_SET)
                        msvcrt.locking(fd, msvcrt.LK_NBLCK, 1)
                        try:
                            os.lseek(fd, 0, os.SEEK_SET)
                            msvcrt.locking(fd, msvcrt.LK_UNLCK, 1)
                        except OSError:
                            pass
                else:
                    import fcntl

                    fcntl.flock(fd, fcntl.LOCK_EX | fcntl.LOCK_NB)
                    try:
                        fcntl.flock(fd, fcntl.LOCK_UN)
                    except OSError:
                        pass
            except (PermissionError, OSError) as exc:
                raise PermissionError(
                    f"WORKBOOK LOCKED / OPEN: Cannot acquire exclusive write access to '{res_p.name}' "
                    f"({exc}). Close the workbook before committing so no partial posting occurs."
                ) from exc
            finally:
                if fd is not None:
                    try:
                        os.close(fd)
                    except OSError:
                        pass


def commit_transaction(
    paths: ProjectPaths,
    registry: AccountRegistry,
    catalog: CategoryCatalog,
    tx: TransactionRecord,
    source_evidence_files: Optional[List[Tuple[EvidenceItem, Path]]] = None,
    *,
    commit_approved: bool = False,
    commit_approval_id: Optional[str] = None,
    deletion_approval_id: Optional[str] = None,
    counterparty_tx: Optional[TransactionRecord] = None,
    additional_legs: Optional[List[TransactionRecord]] = None,
    settlement_targets: Optional[List[Dict[str, Any]]] = None,
    opening_balance_if_uninitialized: Optional[Decimal] = None,
    counterparty_opening_balance: Optional[Decimal] = None,
    additional_opening_balances: Optional[Dict[str, Decimal]] = None,
    start_new_income_cycle: bool = False,
    previous_income_cycle: Optional[str] = None,
    operator_mode: str = "manual",
    sync_master: bool = True,
    allow_revised_evidence_match: bool = False,
    allow_closed_account_trailing: bool = False,
    request_id: Optional[str] = None,
    expected_ledger_revision: Optional[int] = None,
    expected_registry_sha256: Optional[str] = None,
    simulate_interrupt_at_stage: Optional[str] = None,
    on_mutation_step: Optional[Callable[[str], None]] = None,
) -> Dict[str, Any]:
    """Commit an owner-approved transaction atomically with complete approval enforcement,
    mandatory transfer validation, complete pre-mutation snapshotting, and crash recovery.

    CRITICAL (Audit Round 2 Section 3):
    - An unverified `commit_approved=True` Boolean NEVER substitutes for a persisted approval record!
    - Requires a valid persisted `commit_approval_id`, verified BOTH before locking AND again
      INSIDE `ExecutionLock` immediately prior to mutations (including canonical state freshness!).
    """
    if not commit_approval_id or not str(commit_approval_id).strip():
        raise PermissionError(
            "Explicit persisted owner approval (`commit_approval_id`) is required before committing "
            "any financial transaction. An unverified `commit_approved=True` Boolean is not accepted."
        )

    source_evidence_files = list(source_evidence_files or [])
    tx.transaction_id = normalize_tx_id(tx.transaction_id)
    assign_item_ids(tx.transaction_id, tx.items)
    if counterparty_tx is not None:
        counterparty_tx.transaction_id = normalize_tx_id(counterparty_tx.transaction_id)
        assign_item_ids(counterparty_tx.transaction_id, counterparty_tx.items)
    additional_legs_list: List[TransactionRecord] = list(additional_legs or [])
    for add_leg in additional_legs_list:
        add_leg.transaction_id = normalize_tx_id(add_leg.transaction_id)
        assign_item_ids(add_leg.transaction_id, add_leg.items)

    # Reconcile standardized filenames to final approved transaction details while keeping original_filename
    source_evidence_files = reconcile_evidence_filenames(tx, source_evidence_files)

    if start_new_income_cycle and tx.transaction_type != "income_regular_allowance":
        raise ValueError(
            f"Only Regular Allowance may start a new income cycle; transaction type is '{tx.transaction_type}'."
        )

    # Scenario 112: Idempotent retry after timeout — if request_id already committed with identical payload, return prior result!
    clean_req_id = str(request_id).strip() if request_id is not None and str(request_id).strip() else None
    req_op_digest: Optional[str] = None
    if clean_req_id is not None:
        from .approvals import build_canonical_approval_document, canonical_payload_digest

        op_doc, _ = build_canonical_approval_document(
            paths,
            tx,
            source_evidence_files=source_evidence_files,
            counterparty_tx=counterparty_tx,
            additional_legs=additional_legs_list or None,
            settlement_targets=settlement_targets,
            opening_balance_if_uninitialized=opening_balance_if_uninitialized,
            counterparty_opening_balance=counterparty_opening_balance,
            additional_opening_balances=additional_opening_balances,
            start_new_income_cycle=start_new_income_cycle,
            previous_income_cycle=previous_income_cycle,
        )
        req_op_digest = canonical_payload_digest(op_doc)
        prior_req = _load_committed_requests(paths).get(clean_req_id)
        if isinstance(prior_req, dict):
            if prior_req.get("operation_sha256") != req_op_digest:
                raise ValueError(
                    f"IDEMPOTENCY CONFLICT: request_id '{clean_req_id}' was already committed for a different "
                    f"operation (Tx '{prior_req.get('transaction_id')}'); refusing conflicting retry."
                )
            replay_res = dict(prior_req.get("result") or {})
            replay_res["idempotent_replay"] = True
            replay_res["request_id"] = clean_req_id
            return replay_res

    # Fast-fail pre-lock check: never commit while a prior interruption remains unresolved!
    assert_no_unresolved_recovery_state(paths, operation=f"commit Transaction {tx.transaction_id}")

    # Fast-fail pre-lock approval digest check (full canonical replay, state freshness & preview run inside ExecutionLock)
    approval_kwargs: Dict[str, Any] = {
        "registry": registry,
        "tx": tx,
        "source_evidence_files": source_evidence_files,
        "counterparty_tx": counterparty_tx,
        "additional_legs": additional_legs_list or None,
        "settlement_targets": settlement_targets,
        "opening_balance_if_uninitialized": opening_balance_if_uninitialized,
        "counterparty_opening_balance": counterparty_opening_balance,
        "additional_opening_balances": additional_opening_balances,
        "start_new_income_cycle": start_new_income_cycle,
        "previous_income_cycle": previous_income_cycle,
    }
    verify_commit_approval(
        paths,
        commit_approval_id,
        **approval_kwargs,
        check_state_freshness=False,
        check_canonical_replay=False,
    )

    def _emit_step(step_name: str) -> None:
        if on_mutation_step is not None:
            on_mutation_step(step_name)

    with ExecutionLock(paths.temporary_dir, owner_script="Transaction.py", wait_timeout=5.0):
        # Scenario 112: Re-check idempotency log INSIDE ExecutionLock for concurrent retries
        if clean_req_id is not None and req_op_digest is not None:
            prior_req_locked = _load_committed_requests(paths).get(clean_req_id)
            if isinstance(prior_req_locked, dict):
                if prior_req_locked.get("operation_sha256") != req_op_digest:
                    raise ValueError(
                        f"IDEMPOTENCY CONFLICT: request_id '{clean_req_id}' was already committed for a different "
                        f"operation (Tx '{prior_req_locked.get('transaction_id')}'); refusing conflicting retry."
                    )
                replay_res = dict(prior_req_locked.get("result") or {})
                replay_res["idempotent_replay"] = True
                replay_res["request_id"] = clean_req_id
                return replay_res

        # CRITICAL (Audit Round 3 Section 2): Re-verify zero unresolved recovery state INSIDE ExecutionLock!
        assert_no_unresolved_recovery_state(paths, operation=f"commit Transaction {tx.transaction_id}")
        # Scenario 113: Detect competing cloud-sync conflicts & stale snapshot preconditions before writing!
        registry.assert_snapshot_precondition(
            expected_revision=expected_ledger_revision,
            expected_registry_sha256=expected_registry_sha256,
            operation=f"commit Transaction {tx.transaction_id}",
        )
        registry.assert_ledger_compatible(operation=f"commit Transaction {tx.transaction_id}")

        # Scenario 116: Early open/locked workbook preflight BEFORE scanning or mutating any file!
        early_lock_targets: List[Path] = [paths.account_registry]
        _p_acc = registry.get_account(tx.account_id)
        if _p_acc is not None:
            early_lock_targets.append(paths.account_workbook(_p_acc.relative_folder, tx.year))
        if counterparty_tx is not None:
            _cp_acc = registry.get_account(counterparty_tx.account_id)
            if _cp_acc is not None:
                early_lock_targets.append(paths.account_workbook(_cp_acc.relative_folder, counterparty_tx.year))
        for _al in additional_legs_list:
            _al_acc = registry.get_account(_al.account_id)
            if _al_acc is not None:
                early_lock_targets.append(paths.account_workbook(_al_acc.relative_folder, _al.year))
        if sync_master:
            early_lock_targets.append(paths.master_workbook(tx.year))
        _assert_workbooks_unlocked_preflight(early_lock_targets)

        # Single locked canonical scan shared across approval replay, state freshness, preview,
        # settlements, registration, Master sync (unchanged workbooks), and final verification!
        pre_scan = scan_canonical_workbooks(
            paths,
            registry,
            validate_semantics_for_year=tx.year if sync_master else None,
            use_derived_cache=True,
            active_year=tx.year,
        )
        if pre_scan["errors"]:
            raise CanonicalIntegrityError(
                f"Incomplete canonical transaction scan ({len(pre_scan['errors'])} unreadable workbook(s)): "
                + "; ".join(pre_scan["errors"]),
                errors=pre_scan["errors"],
            )
        # Scenario 117: Catch restored older Account Registry paired with newer account workbooks BEFORE writing!
        stale_reg_errs = registry.detect_stale_registry_vs_workbooks(canonical_txs=pre_scan["occurrences"])
        if stale_reg_errs:
            raise CanonicalIntegrityError(
                f"Cannot commit Transaction {tx.transaction_id}: stale/mismatched Account Registry detected: "
                + "; ".join(stale_reg_errs),
                errors=stale_reg_errs,
            )
        registry.assert_ledger_compatible(
            operation=f"commit Transaction {tx.transaction_id}",
            check_records=True,
            canonical_txs=pre_scan["occurrences"],
        )

        # CRITICAL (Audit Round 2 Section 1 & 3): Re-verify EVERYTHING inside ExecutionLock immediately
        # before performing ANY mutation (approval binding, evidence hashes, canonical state freshness,
        # global transaction ID availability, transfer pair, and chronological order)!
        verify_commit_approval(
            paths,
            commit_approval_id,
            **approval_kwargs,
            check_state_freshness=True,
            canonical_txs=pre_scan["occurrences"],
            _pre_scanned_workbooks=pre_scan,
        )

        locked_preview = build_accounting_preview(
            paths,
            registry,
            catalog,
            tx,
            source_evidence_files=source_evidence_files,
            opening_balance_if_uninitialized=opening_balance_if_uninitialized,
            counterparty_tx=counterparty_tx,
            counterparty_opening_balance=counterparty_opening_balance,
            additional_legs=additional_legs_list or None,
            additional_opening_balances=additional_opening_balances,
            settlement_targets=settlement_targets,
            start_new_income_cycle=start_new_income_cycle,
            previous_income_cycle=previous_income_cycle,
            allow_revised_evidence_match=allow_revised_evidence_match,
            allow_closed_account_trailing=allow_closed_account_trailing,
            _canonical_scan=pre_scan,
        )
        if not locked_preview["validation"]["ok"]:
            raise ValueError(
                f"Locked pre-commit validation failed: {locked_preview['validation']['errors']}"
            )

        acc = registry.get_account(tx.account_id)
        assert acc is not None
        cp_acc = registry.get_account(counterparty_tx.account_id) if counterparty_tx else None

        wb_path = paths.account_workbook(acc.relative_folder, tx.year)
        ev_dir = paths.account_evidence_dir(acc.relative_folder, tx.year)
        cp_wb_path = (
            paths.account_workbook(cp_acc.relative_folder, counterparty_tx.year)
            if (cp_acc and counterparty_tx)
            else None
        )
        cp_ev_dir = (
            paths.account_evidence_dir(cp_acc.relative_folder, counterparty_tx.year)
            if (cp_acc and counterparty_tx)
            else None
        )
        add_open_map = additional_opening_balances or {}
        additional_leg_specs: List[Tuple[TransactionRecord, AccountRecord, Path, Path, Optional[Decimal]]] = []
        for add_leg in additional_legs_list:
            add_acc = registry.get_account(add_leg.account_id)
            assert add_acc is not None
            additional_leg_specs.append(
                (
                    add_leg,
                    add_acc,
                    paths.account_workbook(add_acc.relative_folder, add_leg.year),
                    paths.account_evidence_dir(add_acc.relative_folder, add_leg.year),
                    add_open_map.get(add_acc.account_id),
                )
            )

        (
            session,
            affected_master_years,
            planned_html_path,
            cycle_provision_workbooks,
            settlement_snapshot_paths,
            planned_primary_json,
            planned_cp_json,
            planned_additional_jsons,
            appr_path,
        ) = _plan_and_start_commit_session(
            paths,
            registry,
            tx,
            counterparty_tx=counterparty_tx,
            additional_leg_specs=additional_leg_specs,
            settlement_targets=settlement_targets,
            start_new_income_cycle=start_new_income_cycle,
            source_evidence_files=source_evidence_files,
            commit_approval_id=commit_approval_id,
            wb_path=wb_path,
            ev_dir=ev_dir,
            cp_wb_path=cp_wb_path,
            cp_ev_dir=cp_ev_dir,
            pre_scan=pre_scan,
        )

        pending_hold_updates: List[Dict[str, Any]] = []
        pending_capture_scan: Optional[Dict[str, Any]] = None
        pending_authorization_verification: Optional[Dict[str, Any]] = None
        try:
            # 0. Scenario 116: Preflight check ALL planned workbooks are unlocked BEFORE mutating Leg 1!
            preflight_wbs: List[Path] = [paths.account_registry, wb_path]
            if cp_wb_path is not None:
                preflight_wbs.append(cp_wb_path)
            for _, _, add_wb_p, _, _ in additional_leg_specs:
                preflight_wbs.append(add_wb_p)
            preflight_wbs.extend(cycle_provision_workbooks)
            for s_path in settlement_snapshot_paths:
                if s_path.suffix.lower() == ".xlsx":
                    preflight_wbs.append(s_path)
            for m_year in sorted(affected_master_years):
                preflight_wbs.append(paths.master_workbook(m_year))
            _assert_workbooks_unlocked_preflight(preflight_wbs)

            # 1. Snapshot EVERY existing file in the complete mutation plan BEFORE modifying ANYTHING!
            session.snapshot_existing_file(paths.account_registry)
            session.snapshot_existing_file(wb_path)
            from .pending_events import (
                PENDING_AUTH_FILENAME,
                _hold_ids_linked_to_transaction,
                pending_authorization_journal_path,
            )

            if _hold_ids_linked_to_transaction(tx):
                pending_acc_dir = paths.account_folder(acc.relative_folder)
                session.snapshot_existing_file(pending_acc_dir / PENDING_AUTH_FILENAME)
                session.snapshot_existing_file(pending_authorization_journal_path(paths, acc.account_id))
            if cp_wb_path is not None:
                session.snapshot_existing_file(cp_wb_path)
            for _, _, add_wb_p, _, _ in additional_leg_specs:
                session.snapshot_existing_file(add_wb_p)
            for c_wb in cycle_provision_workbooks:
                session.snapshot_existing_file(c_wb)
            for s_path in settlement_snapshot_paths:
                session.snapshot_existing_file(s_path)
            for m_year in sorted(affected_master_years):
                session.snapshot_existing_file(paths.master_workbook(m_year))
            session.snapshot_existing_file(appr_path)

            # Register EVERY planned newly created file in the checkpoint BEFORE creating/publishing!
            if planned_html_path is not None:
                if planned_html_path.exists():
                    raise FileExistsError(
                        f"Finalized HTML proof already exists (immutable): {planned_html_path}"
                    )
                session.register_planned_created_file(planned_html_path, is_html_proof=True)
            session.register_planned_created_file(planned_primary_json)
            if planned_cp_json is not None:
                session.register_planned_created_file(planned_cp_json)
            for add_jp in planned_additional_jsons:
                session.register_planned_created_file(add_jp)

            session.update_stage("STAGED")
            _emit_step("STAGED")
            if simulate_interrupt_at_stage == "STAGED":
                raise InterruptedError("Simulated interruption at STAGED.")

            # 2. Build & verify immutable self-contained HTML proof (already registered in checkpoint!)
            final_html_path: Optional[Path] = None
            proof_link_primary: Optional[str] = None
            proof_link_cp: Optional[str] = None
            proof_links_additional: Dict[str, Optional[str]] = {}

            if source_evidence_files and planned_html_path is not None:
                final_html_path = planned_html_path
                staged_html = session.session_dir / final_html_path.name
                _, staged_sha, updated_ev = build_html_proof(
                    tx,
                    source_evidence_files,
                    staged_html,
                    allow_staging_overwrite=True,
                )
                expected_hashes = {ev.standardized_filename: ev.sha256 for ev in updated_ev}
                verify_res = verify_html_proof(
                    staged_html,
                    expected_source_hashes=expected_hashes,
                    expected_html_sha256=staged_sha,
                    expected_tx_id=tx.transaction_id,
                    expected_account_ids=[tx.account_id],
                )
                if not verify_res["ok"]:
                    raise RuntimeError(f"HTML proof verification failed: {verify_res['errors']}")

                _emit_step("BEFORE_HTML_PUBLISH")
                atomic_replace_file(staged_html, final_html_path)
                _emit_step("AFTER_HTML_PUBLISH_BEFORE_STAGE")

                tx.evidence = updated_ev
                tx.html_proof_relative_path = paths.to_relative_posix(final_html_path)
                tx.html_proof_sha256 = staged_sha
                tx.canonical_evidence_account_id = tx.account_id
                proof_link_primary = paths.relative_hyperlink(wb_path, final_html_path)

                if counterparty_tx is not None and cp_wb_path is not None:
                    counterparty_tx.evidence = updated_ev
                    counterparty_tx.html_proof_relative_path = tx.html_proof_relative_path
                    counterparty_tx.html_proof_sha256 = staged_sha
                    counterparty_tx.canonical_evidence_account_id = tx.account_id
                    proof_link_cp = paths.relative_hyperlink(cp_wb_path, final_html_path)
                for add_leg, _, add_wb_p, _, _ in additional_leg_specs:
                    add_leg.evidence = updated_ev
                    add_leg.html_proof_relative_path = tx.html_proof_relative_path
                    add_leg.html_proof_sha256 = staged_sha
                    add_leg.canonical_evidence_account_id = tx.account_id
                    proof_links_additional[add_leg.account_id] = paths.relative_hyperlink(add_wb_p, final_html_path)

                session.update_stage("HTML_GENERATED")
                _emit_step("HTML_GENERATED")
                if simulate_interrupt_at_stage == "HTML_GENERATED":
                    raise InterruptedError("Simulated interruption at HTML_GENERATED.")

            now_iso = datetime.now().isoformat(timespec="seconds")
            tx.owner_approval = {
                "commit_approved": True,
                "commit_approved_at": now_iso,
                "commit_approval_id": commit_approval_id,
                "raw_deletion_approved": False,
                "raw_deletion_approved_at": None,
                "raw_deletion_approval_id": None,
                "operator_mode": operator_mode,
            }
            if counterparty_tx is not None:
                counterparty_tx.owner_approval = dict(tx.owner_approval)
            for add_leg, _, _, _, _ in additional_leg_specs:
                add_leg.owner_approval = dict(tx.owner_approval)

            # 3. Update canonical primary account Excel workbook atomically
            if not wb_path.exists():
                paths.account_evidence_dir(acc.relative_folder, tx.year).mkdir(parents=True, exist_ok=True)
                paths.account_statements_dir(acc.relative_folder, tx.year).mkdir(parents=True, exist_ok=True)
            if cp_acc is not None and counterparty_tx is not None and cp_wb_path is not None and not cp_wb_path.exists():
                paths.account_evidence_dir(cp_acc.relative_folder, counterparty_tx.year).mkdir(parents=True, exist_ok=True)
                paths.account_statements_dir(cp_acc.relative_folder, counterparty_tx.year).mkdir(parents=True, exist_ok=True)
            for add_leg, add_acc, add_wb_p, _, _ in additional_leg_specs:
                if not add_wb_p.exists():
                    paths.account_evidence_dir(add_acc.relative_folder, add_leg.year).mkdir(parents=True, exist_ok=True)
                    paths.account_statements_dir(add_acc.relative_folder, add_leg.year).mkdir(parents=True, exist_ok=True)
            verified_lo_shas: set[Tuple[Path, str]] = set()
            eff_prev_cycle = previous_income_cycle or registry.get_state("Current Active Income Cycle") or None
            carry_sheet = (
                eff_prev_cycle
                if (start_new_income_cycle and eff_prev_cycle)
                else None
            )
            verified_lo_shas.add(
                _write_account_leg_workbook(
                    wb_path,
                    acc,
                    tx,
                    opening_balance=opening_balance_if_uninitialized,
                    carry_sheet=carry_sheet,
                    proof_link=proof_link_primary,
                    draw_connections=True,
                    error_label="Primary",
                    on_after_save=lambda: _emit_step("AFTER_PRIMARY_WB"),
                )
            )

            if tx.is_canonical:
                ev_fp = _compute_evidence_fingerprint(tx.account_id, source_evidence_files)
                registry.ensure_tx_id_registered(
                    tx.transaction_id,
                    tx.account_id,
                    status="COMMITTED",
                    source_fingerprint=ev_fp,
                    local_date_str=tx.local_date.isoformat(),
                    local_time_str=tx.observed_time_display(),
                    original_filenames=[ev.original_filename for ev, _ in source_evidence_files],
                    canonical_txs=pre_scan["occurrences"],
                )
            if start_new_income_cycle:
                registry.set_state("Current Active Income Cycle", tx.income_cycle)
            _emit_step("AFTER_REGISTRY_TX_REG")

            session.update_stage("PRIMARY_COMMITTED")
            if simulate_interrupt_at_stage in ("PRIMARY_COMMITTED", "COMMITTED"):
                raise InterruptedError(f"Simulated interruption at {simulate_interrupt_at_stage}.")

            # 4. Update counterparty & any additional multi-leg canonical workbooks atomically
            if counterparty_tx is not None and cp_acc is not None and cp_wb_path is not None:
                verified_lo_shas.add(
                    _write_account_leg_workbook(
                        cp_wb_path,
                        cp_acc,
                        counterparty_tx,
                        opening_balance=counterparty_opening_balance,
                        carry_sheet=carry_sheet,
                        proof_link=proof_link_cp,
                        draw_connections=False,
                        error_label="Counterparty",
                        on_after_save=lambda: _emit_step("AFTER_COUNTERPARTY_WB"),
                    )
                )
                session.update_stage("COUNTERPARTY_COMMITTED")
                if simulate_interrupt_at_stage == "COUNTERPARTY_COMMITTED":
                    raise InterruptedError("Simulated interruption at COUNTERPARTY_COMMITTED.")

            additional_wb_rels: List[str] = []
            for add_idx, (add_leg, add_acc, add_wb_p, _, add_open) in enumerate(additional_leg_specs):
                verified_lo_shas.add(
                    _write_account_leg_workbook(
                        add_wb_p,
                        add_acc,
                        add_leg,
                        opening_balance=add_open,
                        carry_sheet=carry_sheet,
                        proof_link=proof_links_additional.get(add_leg.account_id),
                        draw_connections=False,
                        error_label=f"Additional leg ({add_acc.account_id})",
                        on_after_save=(lambda i=add_idx: _emit_step(f"AFTER_ADDITIONAL_LEG_{i}_WB")),
                    )
                )
                additional_wb_rels.append(paths.to_relative_posix(add_wb_p))
                stage_tok = f"ADDITIONAL_LEG_{add_idx}_COMMITTED"
                if simulate_interrupt_at_stage == stage_tok:
                    raise InterruptedError(f"Simulated interruption at {stage_tok}.")
            if additional_leg_specs:
                session.update_stage("COUNTERPARTY_COMMITTED")
                if simulate_interrupt_at_stage == "COUNTERPARTY_COMMITTED":
                    raise InterruptedError("Simulated interruption at COUNTERPARTY_COMMITTED.")

            # 4b. Provision confirmed new income cycle consistently across ALL other active accounts (Section 10)
            provisioned_cycle_accounts: List[str] = []
            if start_new_income_cycle:
                skip_ids = {tx.account_id}
                if counterparty_tx is not None:
                    skip_ids.add(counterparty_tx.account_id)
                for add_leg, _, _, _, _ in additional_leg_specs:
                    skip_ids.add(add_leg.account_id)
                provisioned_cycle_accounts = _provision_new_income_cycle_across_accounts(
                    paths,
                    registry,
                    year=tx.year,
                    new_cycle=tx.income_cycle,
                    previous_cycle=eff_prev_cycle,
                    skip_account_ids=skip_ids,
                )
                _emit_step("AFTER_CYCLE_PROVISION")
                session.update_stage("CYCLE_PROVISIONED")
                if simulate_interrupt_at_stage == "CYCLE_PROVISIONED":
                    raise InterruptedError("Simulated interruption at CYCLE_PROVISIONED.")

            # 5. Apply settlement/obligation updates on original canonical Excel workbooks
            settlement_results: List[Dict[str, Any]] = []
            if settlement_targets:
                for st_idx, st in enumerate(settlement_targets):
                    res = apply_settlement_to_obligation(
                        paths=paths,
                        registry=registry,
                        original_tx_id=normalize_tx_id(str(st["original_tx_id"])),
                        obligation_id=str(st["obligation_id"]),
                        settlement_tx=tx,
                        settled_amount=quantize_money(st["amount"]),
                        is_forfeiture=bool(st.get("is_forfeiture", False)),
                        is_write_off=bool(st.get("is_write_off", False)),
                        is_reversal=bool(st.get("is_reversal", False)),
                        is_denial=bool(st.get("is_denial", False)),
                        allow_cross_currency=bool(st.get("allow_cross_currency", False)),
                        note=str(st.get("note") or ""),
                        event_type=st.get("event_type"),
                        rejected_claim_personal_cost=bool(st.get("rejected_claim_personal_cost", False)),
                        revised_original_amount=(
                            quantize_money(st["revised_original_amount"])
                            if st.get("revised_original_amount") is not None
                            else None
                        ),
                        unearned_forecast_interest=(
                            quantize_money(st["unearned_forecast_interest"])
                            if st.get("unearned_forecast_interest") is not None
                            else None
                        ),
                    )
                    settlement_results.append(res)
                    _emit_step(f"AFTER_SETTLEMENT_UPDATE_{st_idx}")
                session.update_stage("SETTLEMENTS_UPDATED")
                if simulate_interrupt_at_stage == "SETTLEMENTS_UPDATED":
                    raise InterruptedError("Simulated interruption at SETTLEMENTS_UPDATED.")

            # 6. Write derived JSON sidecars atomically beside HTML proofs (already planned in checkpoint!)
            json_path = write_transaction_json(ev_dir, tx)
            _emit_step("AFTER_PRIMARY_JSON")
            cp_json_path: Optional[Path] = None
            if counterparty_tx is not None and cp_ev_dir is not None:
                cp_json_path = write_transaction_json(cp_ev_dir, counterparty_tx)
                _emit_step("AFTER_CP_JSON")
            additional_json_rels: List[str] = []
            for add_idx, (add_leg, _, _, add_ev_dir, _) in enumerate(additional_leg_specs):
                add_jp = write_transaction_json(add_ev_dir, add_leg)
                additional_json_rels.append(paths.to_relative_posix(add_jp))
                _emit_step(f"AFTER_ADDITIONAL_LEG_{add_idx}_JSON")

            session.update_stage("JSON_WRITTEN")
            if simulate_interrupt_at_stage == "JSON_WRITTEN":
                raise InterruptedError("Simulated interruption at JSON_WRITTEN.")

            # 7. One-way Master Synchronization for ALL affected years (current & earlier-year settlements!)
            master_sync_res: Optional[Dict[str, Any]] = None
            synced_master_years: Dict[int, Dict[str, Any]] = {}
            if sync_master:
                for m_year in sorted(affected_master_years):
                    m_res = synchronize_master_workbook(
                        paths,
                        registry,
                        m_year,
                        regenerate_json_from_excel=False,
                        active_session=session,
                        _pre_scan=pre_scan,
                    )
                    synced_master_years[m_year] = m_res
                    verified_lo_shas.add((paths.master_workbook(m_year).resolve(), m_res["master_sha256"]))
                    if m_year == tx.year:
                        master_sync_res = m_res
                    _emit_step(f"AFTER_MASTER_SYNC_{m_year}")

            session.update_stage("SYNCHRONIZED")
            if simulate_interrupt_at_stage == "SYNCHRONIZED":
                raise InterruptedError("Simulated interruption at SYNCHRONIZED.")

            if _hold_ids_linked_to_transaction(tx):
                from .pending_events import (
                    capture_pending_transaction_holds,
                    verify_pending_authorizations,
                )

                pending_capture_scan = scan_canonical_workbooks(
                    paths,
                    registry,
                    use_derived_cache=False,
                )

                def _after_pending_store_write() -> None:
                    _emit_step("AFTER_PENDING_STORE_WRITE")
                    if simulate_interrupt_at_stage == "PENDING_STORE_WRITTEN":
                        raise InterruptedError("Simulated interruption after pending store write and before registry hash update.")

                pending_hold_updates = capture_pending_transaction_holds(
                    paths,
                    registry,
                    tx,
                    canonical_scan=pending_capture_scan,
                    on_store_written=_after_pending_store_write,
                )
                pending_authorization_verification = verify_pending_authorizations(
                    paths,
                    registry,
                    _canonical_scan=pending_capture_scan,
                )
                if not pending_authorization_verification.get("ok"):
                    raise RuntimeError(
                        "Pending authorization ledger-link verification failed: "
                        f"{pending_authorization_verification.get('errors')}"
                    )

            # 7b. Persist approval consumption INSIDE ExecutionLock consistently with commitment!
            _emit_step("BEFORE_APPROVAL_CONSUME")
            mark_approval_consumed(paths, commit_approval_id, committed_tx_id=tx.transaction_id)
            session.update_stage("APPROVAL_CONSUMED")
            _emit_step("AFTER_APPROVAL_CONSUME")
            if simulate_interrupt_at_stage == "APPROVAL_CONSUMED":
                raise InterruptedError("Simulated interruption at APPROVAL_CONSUMED.")

            # 8. Optional centralized raw evidence deletion ONLY if a persisted deletion approval exists
            deleted_raw_files: List[str] = []
            retained_raw_files: List[str] = []

            if source_evidence_files:
                if deletion_approval_id:
                    session.update_stage("EVIDENCE_APPROVED")
                    if simulate_interrupt_at_stage == "EVIDENCE_APPROVED":
                        raise InterruptedError("Simulated interruption at EVIDENCE_APPROVED.")
                    del_res = delete_approved_raw_evidence(
                        paths,
                        registry,
                        transaction_id=tx.transaction_id,
                        account_id=tx.account_id,
                        approval_id=deletion_approval_id,
                        active_session=session,
                        check_master=sync_master,
                    )
                    deleted_raw_files = list(del_res["deleted_raw_files"])
                    if simulate_interrupt_at_stage == "DELETING_RAW":
                        raise InterruptedError("Simulated interruption at DELETING_RAW.")
                else:
                    retained_raw_files = [
                        paths.to_relative_posix(p) for _, p in source_evidence_files if p.exists()
                    ]

            # 9. Run FINAL READ-ONLY VERIFICATION *BEFORE* deleting temporary rollback!
            final_verify = verify_transaction_integrity(
                paths,
                registry,
                tx.transaction_id,
                check_master=sync_master,
                _skip_libreoffice_shas=verified_lo_shas,
                _unchanged_scan=pre_scan,
            )
            if not final_verify["ok"]:
                raise RuntimeError(
                    f"Final read-only verification failed (temporary rollback retained): "
                    f"{final_verify['errors']}"
                )

            _emit_step("BEFORE_CLEANUP")
            session.update_stage("CLEANING_TEMP")
            if simulate_interrupt_at_stage == "CLEANING_TEMP":
                raise InterruptedError("Simulated interruption at CLEANING_TEMP.")

            session.update_stage("COMPLETED")
            session.cleanup()

            # Maintain bounded active reservation rows after commit cleanup finishes cleanly
            if tx.is_canonical:
                active_res_rows = registry.list_reservations(include_archives=False)
                if len(active_res_rows) > registry._effective_max_active_reservation_rows():
                    registry.archive_finalized_reservations()

            commit_result = {
                "ok": True,
                "transaction_id": tx.transaction_id,
                "account_id": tx.account_id,
                "commit_approval_id": commit_approval_id,
                "ledger_revision": registry.get_ledger_revision(),
                "workbook": paths.to_relative_posix(wb_path),
                "json_record": paths.to_relative_posix(json_path),
                "html_proof": paths.to_relative_posix(final_html_path) if final_html_path else None,
                "html_proof_sha256": tx.html_proof_sha256,
                "counterparty_workbook": paths.to_relative_posix(cp_wb_path) if cp_wb_path else None,
                "counterparty_json": paths.to_relative_posix(cp_json_path) if cp_json_path else None,
                **({"additional_workbooks": additional_wb_rels, "additional_jsons": additional_json_rels} if additional_leg_specs else {}),
                "provisioned_cycle_accounts": provisioned_cycle_accounts,
                "settlement_updates": settlement_results,
                "pending_hold_updates": pending_hold_updates,
                "pending_authorizations_verification": pending_authorization_verification,
                "master_sync": master_sync_res,
                "synced_master_years": sorted(synced_master_years.keys()),
                "deleted_raw_files": deleted_raw_files,
                "retained_raw_files": retained_raw_files,
                "final_verification": final_verify,
            }
            if clean_req_id is not None and req_op_digest is not None:
                _save_committed_request(
                    paths,
                    clean_req_id,
                    {
                        "request_id": clean_req_id,
                        "operation_sha256": req_op_digest,
                        "transaction_id": tx.transaction_id,
                        "account_id": tx.account_id,
                        "ledger_revision": commit_result["ledger_revision"],
                        "committed_at": datetime.now().isoformat(timespec="seconds"),
                        "result": {
                            "ok": True,
                            "transaction_id": tx.transaction_id,
                            "account_id": tx.account_id,
                            "commit_approval_id": commit_approval_id,
                            "ledger_revision": commit_result["ledger_revision"],
                            "workbook": commit_result["workbook"],
                            "json_record": commit_result["json_record"],
                            "html_proof": commit_result["html_proof"],
                            "html_proof_sha256": commit_result["html_proof_sha256"],
                            "counterparty_workbook": commit_result["counterparty_workbook"],
                            "counterparty_json": commit_result["counterparty_json"],
                        },
                    },
                )
                commit_result["request_id"] = clean_req_id
                commit_result["idempotent_replay"] = False
            return commit_result

        except InterruptedError:
            raise
        except Exception:
            session.rollback()
            raise
