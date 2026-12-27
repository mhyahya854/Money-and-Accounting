"""One-way deterministic, transactionally safe Master Workbook synchronization (`sync_master.py`).

Audit Round 2 upgrades (Sections 1, 4, 8):
- Protected by atomic `ExecutionLock` and `TemporaryRollbackSession` (snapshots Account Registry,
  Master workbook, and EVERY affected JSON sidecar before mutating anything; registers newly
  generated JSON sidecars before writing; rolls back cleanly on any failure).
- Performs full read-only discovery, formula validation, transfer-pair / duplicate-ID validation,
  and staged Master formula verification BEFORE writing a single live JSON sidecar or Master file.
- NEVER consolidates unrelated transactions merely because they share an ID and one is a transfer
  (delegates strictly to `transfers.validate_and_consolidate_same_id_legs`).
- Supports explicit owner-approved Master overwrite resolution (`master_overwrite_approval_id`)
  when a manual Master edit is detected.
- Sorts income-cycle worksheets chronologically (never by account discovery order!).
- Orders transactions inside Master chronologically across countries & timezones using verified
  absolute UTC instants when timezone/offset is known, displaying original local date/time/country,
  and never inventing timestamps when timezone information is unresolved.
- Produces deterministic financial content & reports pure financial digest (`financial_digest`)
  excluding volatile timestamps and ZIP metadata.
"""

from __future__ import annotations

import re
import uuid
from datetime import date, datetime, time
from decimal import Decimal
from pathlib import Path
from typing import Any, Callable, Dict, List, Optional, Tuple

import openpyxl

from .approvals import approval_file_path, mark_approval_consumed, verify_master_overwrite_approval
from .excel_engine import (
    _wb_has_content_or_formulas,
    atomic_save_workbook,
    compute_workbook_financial_digest,
    create_blank_master_workbook,
    parse_canonical_workbook,
    rebuild_sheet_with_transactions,
    tx_record_to_canonical_occurrence,
    verify_workbook_block_formula_semantics,
)
from .fast_xlsx import accelerate_workbook_styles, load_fast_canonical_workbook
from .formula_eval import WorkbookFormulaEvaluator, validate_workbook_formulas
from .html_proof import sha256_file
from .json_records import (
    find_json_for_tx_id,
    index_transaction_jsons_in_dir,
    merge_and_sync_json_from_excel,
    transaction_json_path,
    write_transaction_json,
)
from .locking import ExecutionLock
from .models import TransactionRecord
from .numbering import normalize_tx_id, parse_canonical_tx_number
from .paths import (
    ProjectPaths,
    atomic_replace_file,
    discover_account_workbooks,
    format_unreadable_wb_error,
    is_year_dir,
)
from .recovery import (
    TemporaryRollbackSession,
    assert_no_unresolved_recovery_state,
    load_derived_index_cache,
    save_derived_index_cache,
)
from .registry import AccountRegistry, CanonicalIntegrityError
from .transfers import validate_and_consolidate_same_id_legs
from .travel import _resolve_verified_utc


class ManualMasterEditError(RuntimeError):
    """Raised when the Master workbook was manually altered outside synchronization."""


_MONTH_NUM = {
    "jan": 1, "feb": 2, "mar": 3, "apr": 4, "may": 5, "jun": 6,
    "jul": 7, "aug": 8, "sep": 9, "oct": 10, "nov": 11, "dec": 12,
}
_CYCLE_DMONY_RE = re.compile(
    r"\b(0?[1-9]|[12]\d|3[01])\s+(Jan|Feb|Mar|Apr|May|Jun|Jul|Aug|Sep|Oct|Nov|Dec)[a-z]*\s+(2[01]\d{2})\b",
    re.IGNORECASE,
)
_CYCLE_ISO_RE = re.compile(r"\b(2[01]\d{2})[-/](0?[1-9]|1[0-2])[-/](0?[1-9]|[12]\d|3[01])\b")


def _parse_cycle_start_date(cycle_title: str) -> Optional[date]:
    """Parse chronological start date from an income-cycle title if present."""
    m1 = _CYCLE_DMONY_RE.search(cycle_title)
    if m1:
        try:
            return date(int(m1.group(3)), _MONTH_NUM[m1.group(2)[:3].lower()], int(m1.group(1)))
        except ValueError:
            pass
    m2 = _CYCLE_ISO_RE.search(cycle_title)
    if m2:
        try:
            return date(int(m2.group(1)), int(m2.group(2)), int(m2.group(3)))
        except ValueError:
            pass
    return None


def _cycle_chronological_sort_key(
    cycle_title: str, txs: List[TransactionRecord]
) -> Tuple[date, date, str]:
    """Deterministic chronological sort key for income-cycle worksheets."""
    parsed_start = _parse_cycle_start_date(cycle_title)
    earliest_tx_date = min((t.local_date for t in txs), default=date.max)
    primary_date = parsed_start if parsed_start is not None else earliest_tx_date
    return (primary_date, earliest_tx_date, cycle_title.lower())


def _sort_transactions_chronologically(
    txs: List[TransactionRecord],
) -> Tuple[List[TransactionRecord], List[str]]:
    """Order Master transactions chronologically across countries and timezones.

    Uses verified absolute UTC timestamps whenever local_timezone or utc_offset is known,
    while preserving original local date/time/country for Excel display. NEVER invents
    a timezone or UTC timestamp when timezone info is unresolved (emits a clear warning).
    """
    warnings: List[str] = []
    utc_map: Dict[int, Optional[datetime]] = {}
    countries = {t.country.strip().lower() for t in txs if t.country}
    unresolved_txs: List[TransactionRecord] = []

    for idx, tx in enumerate(txs):
        utc_dt = _resolve_verified_utc(
            local_date_val=tx.local_date,
            local_time_val=tx.local_time,
            local_timezone=tx.local_timezone,
            utc_offset=tx.utc_offset,
        )
        utc_map[idx] = utc_dt
        if utc_dt is None:
            unresolved_txs.append(tx)

    if unresolved_txs and (len(countries) > 1 or any(v is not None for v in utc_map.values())):
        ids = ", ".join(sorted({t.transaction_id for t in unresolved_txs}))
        warnings.append(
            f"Unresolved timezone/UTC offset on Tx [{ids}]: absolute cross-timezone ordering "
            "cannot be guaranteed without verified timezone metadata (no timestamps were invented)."
        )

    def _sort_key(pair: Tuple[int, TransactionRecord]) -> Tuple[datetime, int, int, time, int, str, str]:
        idx, tx = pair
        utc_dt = utc_map[idx]
        if utc_dt is not None:
            cmp_dt = utc_dt.replace(tzinfo=None)
            tz_rank = 0
            prec_rank = 0
            end_tie = time.min
        else:
            # Never invent/mutate an observed timestamp on `tx`; use internal stable ordering rule.
            ord_start, prec_rank, end_tie = tx.ordering_time_key()
            cmp_dt = datetime.combine(tx.local_date, ord_start)
            tz_rank = 1
        num_id = parse_canonical_tx_number(tx.transaction_id)
        return (
            cmp_dt,
            tz_rank,
            prec_rank,
            end_tie,
            num_id if num_id is not None else 10**9,
            tx.transaction_id,
            tx.account_id,
        )

    ordered = [tx for _, tx in sorted(enumerate(txs), key=_sort_key)]
    return ordered, warnings


def discover_available_years(paths: ProjectPaths, registry: AccountRegistry) -> List[int]:
    years = set()
    for acc in registry.list_accounts(include_closed=True):
        acc_dir = paths.account_folder(acc.relative_folder)
        if not acc_dir.exists():
            continue
        for child in acc_dir.iterdir():
            if is_year_dir(child):
                years.add(int(child.name))
    if years:
        return sorted(years)
    return [registry.get_canonical_start_date().year]


def synchronize_master_workbook(
    paths: ProjectPaths,
    registry: AccountRegistry,
    year: int,
    force_overwrite_manual_edit: bool = False,
    regenerate_json_from_excel: bool = True,
    *,
    master_overwrite_approval_id: Optional[str] = None,
    active_session: Optional[TemporaryRollbackSession] = None,
    on_sync_step: Optional[Callable[[str], None]] = None,
    _pre_scan: Optional[Dict[str, Any]] = None,
    use_libreoffice_if_available: bool = True,
) -> Dict[str, Any]:
    """Rebuild `Master Records/<year>/<year>.xlsx` transactionally & strictly one-way from
    canonical account Excel workbooks.
    """
    with ExecutionLock(paths.temporary_dir, owner_script="sync_master.py", wait_timeout=5.0):
        assert_no_unresolved_recovery_state(
            paths,
            operation=f"synchronize Master {year}",
            ignore_checkpoint_paths=(
                {active_session.checkpoint_path} if active_session is not None else None
            ),
        )
        canonical_start_date = registry.assert_ledger_compatible(
            operation=f"synchronize Master {year}"
        )
        master_path = paths.master_workbook(year)
        stored_hashes = registry.get_master_sync_hashes()
        expected_hash = stored_hashes.get(str(year))

        # 1. Detect unexpected manual Master edits BEFORE mutating any file (including JSONs!)
        verified_master_approval: Optional[Dict[str, Any]] = None
        if master_path.exists() and expected_hash:
            actual_hash = sha256_file(master_path)
            if actual_hash != expected_hash:
                if master_overwrite_approval_id:
                    verified_master_approval = verify_master_overwrite_approval(
                        paths,
                        master_overwrite_approval_id,
                        year=year,
                        current_master_sha256=actual_hash,
                    )
                elif not force_overwrite_manual_edit:
                    raise ManualMasterEditError(
                        f"Manual edit detected in Master workbook {master_path} "
                        f"(expected SHA-256 {expected_hash[:12]}..., found {actual_hash[:12]}...). "
                        "Master workbooks are read-only derived views. Apply corrections to the "
                        "canonical individual account workbook first, then authorize overwrite via "
                        "explicit owner approval (`owner-approve-master-overwrite`)."
                    )

        # 2. Single-pass read-only discovery across ALL years (global duplicate-ID guard)
        #    and full formula/semantic validation for target `year` (opening each populated workbook ONCE!)
        accounts = registry.list_accounts(include_closed=True)
        accounts_by_id = {a.account_id: a for a in accounts}
        discrepancies: List[str] = []
        chronology_warnings: List[str] = []
        json_reconciliation_reports: List[Dict[str, Any]] = []
        pending_json_writes: List[Tuple[Path, TransactionRecord, Path]] = []
        cycle_tx_map: Dict[str, List[TransactionRecord]] = {}

        all_occurrences: List[Dict[str, Any]] = []
        found_wbs, missing_wb_errors = discover_account_workbooks(paths, accounts)
        scan_errors: List[str] = list(missing_wb_errors)
        year_validation_errors: List[str] = []
        year_parsed: List[Tuple[Any, Path, List[TransactionRecord]]] = []

        pre_shas = (_pre_scan or {}).get("wb_shas") or {}
        pre_empty = (_pre_scan or {}).get("empty_wb_shas") or {}
        pre_by_path = (_pre_scan or {}).get("wb_by_path") or {}
        pre_occs_by_wb = (_pre_scan or {}).get("occurrences_by_wb") or {}
        derived_cache = load_derived_index_cache(paths)
        cache_dirty = False

        def _record_year_wb(acc_obj, ev_dir_path: Path, wb_p: Path, txs_list, f_validation, s_validation) -> None:
            if not f_validation.ok:
                year_validation_errors.append(
                    f"Canonical workbook formula error in {wb_p}: {f_validation.errors}"
                )
            if not s_validation["ok"]:
                year_validation_errors.append(
                    f"Canonical workbook accounting error in {wb_p}: {s_validation['errors']}"
                )
            year_parsed.append((acc_obj, ev_dir_path, txs_list))

        for acc, wb_year, y_dir, wb_path in found_wbs:
            wb_rel = paths.to_relative_posix(wb_path)
            wb_key = wb_path.resolve()

            # Reuse SHA-256-matched unchanged workbooks scanned milliseconds earlier under this ExecutionLock
            if wb_key in pre_shas:
                try:
                    cur_sha = sha256_file(wb_path)
                except Exception as exc:
                    scan_errors.append(format_unreadable_wb_error(wb_rel, acc, y_dir.name, exc))
                    continue
                if cur_sha == pre_shas[wb_key]:
                    if wb_key in pre_empty:
                        continue
                    if wb_year != year:
                        all_occurrences.extend(pre_occs_by_wb.get(wb_key, []))
                        continue
                    prev_entry = pre_by_path.get(wb_key)
                    if prev_entry is not None and prev_entry.get("sem_res") is not None:
                        all_occurrences.extend(pre_occs_by_wb.get(wb_key, []))
                        _record_year_wb(
                            acc,
                            y_dir / "Transaction Evidence",
                            wb_path,
                            prev_entry["txs"],
                            prev_entry["formula_res"],
                            prev_entry["sem_res"],
                        )
                        continue

            if wb_year != year:
                try:
                    wb_sha = sha256_file(wb_path)
                    c_entry = (derived_cache.get("workbooks") or {}).get(wb_rel)
                    if isinstance(c_entry, dict) and c_entry.get("sha256") == wb_sha and "occurrences" in c_entry:
                        all_occurrences.extend(c_entry["occurrences"])
                    else:
                        occs_yr = registry.scan_workbook_occurrences(acc, wb_year, wb_path)
                        all_occurrences.extend(occs_yr)
                        # Fresh entry on SHA change so stale formula_ok/balances from an older SHA never leak
                        derived_cache.setdefault("workbooks", {})[wb_rel] = {
                            "sha256": wb_sha,
                            "occurrences": occs_yr,
                        }
                        cache_dirty = True
                except Exception as exc:
                    scan_errors.append(format_unreadable_wb_error(wb_rel, acc, y_dir.name, exc))
                continue

            acc_wb = None
            try:
                acc_wb = load_fast_canonical_workbook(wb_path, data_only=False)
                if not _wb_has_content_or_formulas(acc_wb):
                    continue
                ev = WorkbookFormulaEvaluator(acc_wb)
                f_res = ev.evaluate_all()
                preloaded = (acc_wb, ev, f_res)
                excel_txs, _ = parse_canonical_workbook(
                    wb_path,
                    acc,
                    project_root=paths.root,
                    canonical_start_date=canonical_start_date,
                    _preloaded=preloaded,
                )
                sem_res = verify_workbook_block_formula_semantics(
                    wb_path, is_master=False, _preloaded=preloaded
                )
            except Exception as exc:
                scan_errors.append(format_unreadable_wb_error(wb_rel, acc, y_dir.name, exc))
                continue
            finally:
                if acc_wb is not None:
                    acc_wb.close()

            for tx in excel_txs:
                all_occurrences.append(tx_record_to_canonical_occurrence(tx, acc, wb_year, wb_rel))
            _record_year_wb(acc, y_dir / "Transaction Evidence", wb_path, excel_txs, f_res, sem_res)

        if cache_dirty:
            save_derived_index_cache(paths, derived_cache)

        if scan_errors:
            raise CanonicalIntegrityError(
                f"Incomplete canonical transaction scan ({len(scan_errors)} unreadable workbook(s)): "
                + "; ".join(scan_errors),
                errors=scan_errors,
            )

        registry.assert_ledger_compatible(
            operation=f"synchronize Master {year}",
            check_records=True,
            canonical_txs=all_occurrences,
        )

        global_dup_conflicts = registry.find_canonical_duplicate_id_conflicts(
            occurrences=all_occurrences
        )
        if global_dup_conflicts:
            raise ValueError(
                f"Cannot synchronize Master {year}: canonical Excel duplicate Transaction ID "
                f"conflict(s) detected: {'; '.join(global_dup_conflicts)}"
            )
        if year_validation_errors:
            raise RuntimeError(year_validation_errors[0])

        # Phase A (cont.): In-memory JSON reconciliation (ZERO mutations yet!)
        for acc, ev_dir, excel_txs in year_parsed:
            json_idx = index_transaction_jsons_in_dir(ev_dir)
            for excel_tx in excel_txs:
                reconciled_tx, j_rep = merge_and_sync_json_from_excel(
                    paths=paths,
                    evidence_dir=ev_dir,
                    excel_tx=excel_tx,
                    write_updated_json=False,
                    _json_index=json_idx,
                )
                json_reconciliation_reports.append(j_rep)
                for d in j_rep["discrepancies"]:
                    discrepancies.append(f"Tx {excel_tx.transaction_id} ({acc.display_name}): {d}")

                needs_write = regenerate_json_from_excel and (
                    j_rep["json_status"] in ("missing", "corrupted", "reconciled_from_excel")
                )
                if needs_write:
                    target_jp = transaction_json_path(ev_dir, reconciled_tx)
                    pending_json_writes.append((ev_dir, reconciled_tx, target_jp))

                cycle_tx_map.setdefault(reconciled_tx.income_cycle, []).append(reconciled_tx)

        # Sort income-cycle worksheets CHRONOLOGICALLY (never by account discovery order!)
        cycle_order = sorted(
            cycle_tx_map.keys(),
            key=lambda c: _cycle_chronological_sort_key(c, cycle_tx_map[c]),
        )

        # Stage Master workbook in Z-Temporary & validate ALL formulas BEFORE any live mutations!
        paths.temporary_dir.mkdir(parents=True, exist_ok=True)
        staged_master = paths.temporary_dir / f"staged_master_{year}_{uuid.uuid4().hex[:8]}.xlsx"

        try:
            if not cycle_order:
                create_blank_master_workbook(staged_master, year=year)
            else:
                wb = accelerate_workbook_styles(openpyxl.Workbook())
                default_sheet = wb.active

                for cycle_title in cycle_order:
                    raw_txs = cycle_tx_map[cycle_title]

                    by_tx_id: Dict[str, List[TransactionRecord]] = {}
                    for tx in raw_txs:
                        by_tx_id.setdefault(normalize_tx_id(tx.transaction_id), []).append(tx)

                    consolidated: List[TransactionRecord] = []
                    for norm_tid, legs in by_tx_id.items():
                        consolidated.append(
                            validate_and_consolidate_same_id_legs(
                                norm_tid, legs, accounts_by_id=accounts_by_id
                            )
                        )

                    consolidated, cycle_warns = _sort_transactions_chronologically(consolidated)
                    chronology_warnings.extend(cycle_warns)

                    links: Dict[str, Optional[str]] = {}
                    bal_overrides: Dict[Tuple[str, str], Decimal] = {}
                    for tx in consolidated:
                        bal_overrides[(tx.transaction_id, tx.account_id)] = tx.balance_before
                        if tx.html_proof_relative_path:
                            proof_abs = paths.resolve_relative(tx.html_proof_relative_path)
                            links[tx.transaction_id] = paths.relative_hyperlink(master_path, proof_abs)
                        else:
                            links[tx.transaction_id] = None

                    rebuild_sheet_with_transactions(
                        wb=wb,
                        year=year,
                        cycle_title=cycle_title,
                        account_display="All Accounts",
                        currency="",
                        transactions=consolidated,
                        proof_hyperlinks=links,
                        is_master=True,
                        master_balance_overrides=bal_overrides,
                    )

                if default_sheet.title in wb.sheetnames and len(wb.sheetnames) > 1:
                    del wb[default_sheet.title]
                atomic_save_workbook(wb, staged_master)
                wb.close()

            sm_wb = load_fast_canonical_workbook(staged_master, data_only=False)
            try:
                sm_ev = WorkbookFormulaEvaluator(sm_wb)
                sm_eval = sm_ev.evaluate_all()
                formula_res = validate_workbook_formulas(
                    staged_master,
                    use_libreoffice_if_available=use_libreoffice_if_available,
                    pre_evaluated=sm_eval,
                )
                if not formula_res.ok:
                    raise RuntimeError(f"Master workbook formula validation failed: {formula_res.errors}")
                master_sem = verify_workbook_block_formula_semantics(
                    staged_master, is_master=True, _preloaded=(sm_wb, sm_ev, sm_eval)
                )
                if not master_sem["ok"]:
                    raise RuntimeError(f"Master workbook accounting validation failed: {master_sem['errors']}")
                fin_digest = compute_workbook_financial_digest(
                    staged_master, _preloaded=(sm_wb, sm_ev)
                )
            finally:
                sm_wb.close()

            if on_sync_step is not None:
                on_sync_step("AFTER_STAGED_MASTER_VALIDATED")

            # Phase B: Transactional Mutation with TemporaryRollbackSession!
            owns_session = active_session is None
            session = active_session
            if session is None:
                session = TemporaryRollbackSession(
                    paths,
                    tx_id=f"SYNC_{year}",
                    account_id="MASTER",
                    checkpoint_filename=f"checkpoint_sync_master_{year}.json",
                    session_prefix=f"sync_master_{year}",
                )
                session.operation_type = "sync_master"
                session.start(extra_meta={"year": year})

            try:
                # Snapshot EVERY file about to be modified BEFORE mutating anything!
                session.snapshot_existing_file(paths.account_registry)
                session.snapshot_existing_file(master_path)
                if verified_master_approval is not None and master_overwrite_approval_id:
                    session.snapshot_existing_file(approval_file_path(paths, master_overwrite_approval_id))
                for ev_dir, r_tx, target_jp in pending_json_writes:
                    existing_jp = find_json_for_tx_id(ev_dir, r_tx.transaction_id)
                    if existing_jp is not None and existing_jp.exists():
                        session.snapshot_existing_file(existing_jp)
                    if target_jp.exists():
                        session.snapshot_existing_file(target_jp)
                    else:
                        session.register_planned_created_file(target_jp)

                if owns_session:
                    session.update_stage("STAGED")

                # 1. Write reconciled JSON sidecars atomically
                written_jsons: List[str] = []
                for idx_j, (ev_dir, r_tx, target_jp) in enumerate(pending_json_writes):
                    saved_p = write_transaction_json(ev_dir, r_tx)
                    written_jsons.append(paths.to_relative_posix(saved_p))
                    if on_sync_step is not None:
                        on_sync_step(f"AFTER_JSON_WRITE_{idx_j}")
                if pending_json_writes and owns_session:
                    session.update_stage("JSON_WRITTEN")
                if on_sync_step is not None:
                    on_sync_step("BEFORE_MASTER_PUBLISH")

                # 2. Publish validated staged Master atomically (with POSIX dir fsync)
                atomic_replace_file(staged_master, master_path)
                new_hash = sha256_file(master_path)
                if on_sync_step is not None:
                    on_sync_step("AFTER_MASTER_PUBLISH")

                # 3. Update Account Registry Master sync hash
                if on_sync_step is not None:
                    on_sync_step("BEFORE_REGISTRY_UPDATE")
                registry.set_master_sync_hash(year, new_hash)
                if verified_master_approval is not None and master_overwrite_approval_id:
                    mark_approval_consumed(paths, master_overwrite_approval_id)
                if on_sync_step is not None:
                    on_sync_step("AFTER_REGISTRY_UPDATE")

                if owns_session:
                    session.update_stage("COMPLETED")
                    session.cleanup()

                for rep in json_reconciliation_reports:
                    if rep.get("json_status") in ("missing", "corrupted", "reconciled_from_excel") and regenerate_json_from_excel:
                        rep["json_updated"] = True

                return {
                    "ok": True,
                    "year": year,
                    "master_workbook": paths.to_relative_posix(master_path),
                    "master_sha256": new_hash,
                    "financial_digest": fin_digest,
                    "cycles_synced": cycle_order,
                    "formula_count": formula_res.formula_count,
                    "libreoffice_checked": formula_res.libreoffice_checked,
                    "discrepancies": discrepancies,
                    "chronology_warnings": chronology_warnings,
                    "json_files_updated": written_jsons,
                    "json_reconciliation": json_reconciliation_reports,
                }
            except InterruptedError:
                staged_master.unlink(missing_ok=True)
                raise
            except Exception:
                staged_master.unlink(missing_ok=True)
                if owns_session:
                    session.rollback()
                raise
        except Exception:
            staged_master.unlink(missing_ok=True)
            raise
