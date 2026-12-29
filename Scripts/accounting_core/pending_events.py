"""Two-phase pending card authorizations, holds, failed attempts, and transit taps (`pending_events.py`).

Inspired by TigerBeetle's two-phase transfer state machine (pending -> post/capture, void, or expire,
pinned commit `aea893f0298328321d57015d84717082358c2d2d`, Apache-2.0 — clean independent Python
implementation tailored to Excel-canonical personal accounting):

- Pending holds NEVER mutate posted canonical Excel balances, spending, or income.
- Instead they track `active_hold_total` per account so `available_cash_estimate = posted - active_holds`.
- Every transition (`authorize`, `capture`, `void`, `expire`, `record_failed_attempt`) is strictly
  replay-safe and persisted per account in `.pending_authorizations.json` with its SHA-256 anchored in
  `Account Registry.xlsx` (`Pending Authorizations SHA256 (JSON)`).
- Supports Scenarios 011 (fuel hold -> smaller capture), 012 (restaurant post-auth tip), 013 (expired
  hotel hold), 014 (multi-shipment partial captures + releasing remainder), 015 (merchant void),
  016 (flagged late capture after expiry), 017 (visible failed autopay linked to retry), 018 (offline
  transit taps batched into one debit retaining trip dates), and 020 (concurrent holds on original
  and replacement cards without creating two completed purchases).
"""

from __future__ import annotations

import json
import re
import hashlib
from datetime import date, datetime
from decimal import Decimal
from pathlib import Path
from typing import Any, Callable, Dict, List, Optional, Sequence

from .html_proof import sha256_file
from .locking import ExecutionLock
from .models import TransactionItem
from .money import ZERO, money_str, quantize_money
from .numbering import normalize_tx_id
from .paths import ProjectPaths, atomic_write_json
from .registry import AccountRegistry, CanonicalIntegrityError

PENDING_AUTH_FILENAME = ".pending_authorizations.json"
PENDING_AUTH_JOURNAL_PREFIX = "pending_authorizations_"
ACTIVE_HOLD_STATUSES = frozenset({"PENDING", "PARTIALLY_CAPTURED"})
TERMINAL_HOLD_STATUSES = frozenset({"CAPTURED", "VOIDED", "EXPIRED", "LATE_CAPTURED"})


def _pending_file_path(paths: ProjectPaths, account_relative_folder: str) -> Path:
    return paths.account_folder(account_relative_folder) / PENDING_AUTH_FILENAME


def pending_authorization_journal_path(paths: ProjectPaths, account_id: str) -> Path:
    key = hashlib.sha256(str(account_id).upper().encode("utf-8")).hexdigest()[:16]
    return paths.temporary_dir / f"{PENDING_AUTH_JOURNAL_PREFIX}{key}.journal.json"


def _load_pending_store(acc_dir: Path) -> Dict[str, Any]:
    fp = acc_dir / PENDING_AUTH_FILENAME
    if not fp.exists():
        return {"schema_version": "1.0.0", "holds": [], "failed_attempts": []}
    data = json.loads(fp.read_text(encoding="utf-8"))
    if not isinstance(data, dict):
        raise ValueError(f"Corrupted pending authorizations store: {fp}")
    data.setdefault("schema_version", "1.0.0")
    data.setdefault("holds", [])
    data.setdefault("failed_attempts", [])
    return data


def _save_pending_store(
    paths: ProjectPaths,
    registry: AccountRegistry,
    account_id: str,
    acc_dir: Path,
    store: Dict[str, Any],
    *,
    on_store_written: Optional[Callable[[], None]] = None,
) -> Path:
    acc_dir.mkdir(parents=True, exist_ok=True)
    fp = acc_dir / PENDING_AUTH_FILENAME
    journal = pending_authorization_journal_path(paths, account_id)
    paths.temporary_dir.mkdir(parents=True, exist_ok=True)
    # Write-ahead intent makes the JSON + registry hash update recoverable after a process stop.
    atomic_write_json(
        journal,
        {
            "schema_version": "1.0.0",
            "account_id": account_id,
            "account_relative_folder": paths.to_relative_posix(acc_dir),
            "store": store,
        },
    )
    atomic_write_json(fp, store)
    if on_store_written is not None:
        on_store_written()
    registry.set_pending_auth_hash(account_id, sha256_file(fp))
    journal.unlink(missing_ok=True)
    return fp


def recover_pending_authorization_journals(
    paths: ProjectPaths,
    registry: AccountRegistry,
) -> Dict[str, Any]:
    """Idempotently finish pending-store writes that stopped before registry hash publication."""
    reports: List[Dict[str, Any]] = []
    errors: List[str] = []
    if not paths.temporary_dir.exists():
        return {"ok": True, "recovered": reports, "errors": errors}
    with ExecutionLock(paths.temporary_dir, owner_script="pending_events.py", wait_timeout=5.0):
        for journal in sorted(paths.temporary_dir.glob(f"{PENDING_AUTH_JOURNAL_PREFIX}*.journal.json")):
            try:
                payload = json.loads(journal.read_text(encoding="utf-8"))
                account_id = str(payload.get("account_id") or "").strip()
                acc = registry.get_account(account_id)
                store = payload.get("store")
                if acc is None or not isinstance(store, dict):
                    raise ValueError("journal has an unknown account or invalid store")
                expected_dir = paths.account_folder(acc.relative_folder).resolve()
                recorded_dir = paths.resolve_relative(str(payload.get("account_relative_folder") or "")).resolve()
                if recorded_dir != expected_dir:
                    raise ValueError("journal target does not match the registered account folder")
                target = expected_dir / PENDING_AUTH_FILENAME
                atomic_write_json(target, store)
                store_sha = sha256_file(target)
                registry.set_pending_auth_hash(acc.account_id, store_sha)
                journal.unlink(missing_ok=True)
                reports.append(
                    {
                        "account_id": acc.account_id,
                        "store_sha256": store_sha,
                        "journal": paths.to_relative_posix(journal),
                    }
                )
            except Exception as exc:
                errors.append(f"Pending authorization journal '{paths.to_relative_posix(journal)}' could not be recovered: {exc}")
    return {"ok": len(errors) == 0, "recovered": reports, "errors": errors}


def _hold_ids_linked_to_transaction(tx: Any) -> set[str]:
    ids: set[str] = set()
    if getattr(tx, "pending_hold_id", None):
        ids.add(str(tx.pending_hold_id).strip())
    for item in getattr(tx, "items", []) or []:
        note = str(getattr(item, "note", "") or "")
        for match in re.finditer(r"(?:^|[|;,\s])hold_id=([^|;,\s]+)", note):
            ids.add(match.group(1).strip())
    return ids


def _linked_amount_for_hold(tx: Any, hold_id: str) -> Optional[Decimal]:
    item_total = ZERO
    item_link_found = False
    for item in getattr(tx, "items", []) or []:
        note = str(getattr(item, "note", "") or "")
        item_ids = {
            m.group(1).strip()
            for m in re.finditer(r"(?:^|[|;,\s])hold_id=([^|;,\s]+)", note)
        }
        if hold_id in item_ids:
            item_total = quantize_money(
                item_total
                + quantize_money(getattr(item, "final_price", ZERO), currency=getattr(tx, "currency", None))
                * int(getattr(item, "quantity", 1) or 1),
                currency=getattr(tx, "currency", None),
            )
            item_link_found = True
    if item_link_found:
        return item_total
    if getattr(tx, "pending_hold_id", None) == hold_id:
        movement = getattr(tx, "bank_deduction", None)
        if movement is None:
            movement = getattr(tx, "verified_total", ZERO)
        return quantize_money(movement, currency=getattr(tx, "currency", None))
    return None


def _canonical_scan_for_capture(
    paths: ProjectPaths,
    registry: AccountRegistry,
    canonical_scan: Optional[Dict[str, Any]],
) -> Dict[str, Any]:
    if canonical_scan is not None:
        return canonical_scan
    from .recovery import scan_canonical_workbooks

    return scan_canonical_workbooks(paths, registry, use_derived_cache=False)


def _verify_capture_ledger_link(
    paths: ProjectPaths,
    registry: AccountRegistry,
    *,
    account_id: str,
    hold: Dict[str, Any],
    transaction_id: str,
    capture_amount: Decimal,
    capture_date: date,
    tip_amount: Optional[Decimal],
    final_capture: bool,
    canonical_scan: Optional[Dict[str, Any]] = None,
) -> List[Any]:
    """Require a capture to match the exact canonical outgoing movement and its persisted hold link."""
    norm_tid = normalize_tx_id(transaction_id)
    scan = _canonical_scan_for_capture(paths, registry, canonical_scan)
    all_matches = [
        tx
        for entry in scan.get("workbooks") or []
        for tx in entry.get("txs") or []
        if normalize_tx_id(str(tx.transaction_id)) == norm_tid
    ]
    if not all_matches:
        raise ValueError(f"Capture transaction '{norm_tid}' does not exist in canonical posted Excel.")

    acc = registry.get_account(account_id)
    if acc is None:
        raise ValueError(f"Unknown account_id: {account_id}")
    same_account = [tx for tx in all_matches if str(tx.account_id).upper() == acc.account_id.upper()]
    if not same_account:
        found_accounts = sorted({str(tx.account_id) for tx in all_matches})
        raise ValueError(
            f"Capture transaction '{norm_tid}' is posted to account(s) {found_accounts}, not {acc.account_id}."
        )

    hold_ccy = str(hold.get("currency") or "").upper()
    if hold_ccy != acc.currency.upper() or any(str(tx.currency).upper() != hold_ccy for tx in same_account):
        raise ValueError(
            f"Capture transaction '{norm_tid}' currency/account does not match hold '{hold.get('hold_id')}' "
            f"({hold_ccy} on {acc.account_id})."
        )
    if any(not tx.is_canonical or tx.flow_direction != "outgoing" for tx in same_account):
        raise ValueError(f"Capture transaction '{norm_tid}' must be a canonical outgoing debit.")

    linked_txs: List[Any] = []
    linked_total = ZERO
    for tx in same_account:
        linked_amount = _linked_amount_for_hold(tx, str(hold.get("hold_id") or ""))
        if linked_amount is not None:
            linked_txs.append(tx)
            linked_total = quantize_money(linked_total + linked_amount, currency=hold_ccy)
    if not linked_txs:
        raise ValueError(
            f"Capture transaction '{norm_tid}' has no canonical pending-hold link to '{hold.get('hold_id')}'."
        )
    if linked_total != quantize_money(capture_amount, currency=hold_ccy):
        raise ValueError(
            f"Capture amount {money_str(capture_amount, currency=hold_ccy)} does not match canonical posted debit "
            f"{money_str(linked_total, currency=hold_ccy)} for Tx '{norm_tid}'."
        )

    expected_dates = {tx.posting_date or tx.local_date for tx in linked_txs}
    if expected_dates != {capture_date}:
        expected_display = sorted(d.isoformat() for d in expected_dates)
        raise ValueError(
            f"Capture date {capture_date.isoformat()} does not match canonical posting date(s) {expected_display} "
            f"for Tx '{norm_tid}'."
        )

    linked_hold_ids = set().union(*(_hold_ids_linked_to_transaction(tx) for tx in linked_txs))
    if len(linked_hold_ids) > 1 and any(tx.tip_amount not in (None, ZERO) for tx in linked_txs):
        raise ValueError("A confirmed tip cannot be apportioned across multiple pending holds without item-level tip evidence.")
    canonical_tip = (
        quantize_money(sum((tx.tip_amount or ZERO for tx in linked_txs), ZERO), currency=hold_ccy)
        if len(linked_hold_ids) == 1
        else ZERO
    )
    supplied_tip = quantize_money(tip_amount, currency=hold_ccy) if tip_amount is not None else ZERO
    if supplied_tip != canonical_tip:
        raise ValueError(
            f"Confirmed tip {money_str(supplied_tip, currency=hold_ccy)} does not match canonical approved tip "
            f"{money_str(canonical_tip, currency=hold_ccy)} for Tx '{norm_tid}'."
        )
    approved_final_capture = all(bool(getattr(tx, "pending_hold_final_capture", True)) for tx in linked_txs)
    if bool(final_capture) != approved_final_capture:
        raise ValueError(f"Final/partial capture choice for hold '{hold.get('hold_id')}' differs from the approved transaction.")

    expires_on_raw = hold.get("expires_on")
    late_required = str(hold.get("status") or "PENDING") in {"EXPIRED", "VOIDED"}
    if expires_on_raw:
        try:
            late_required = late_required or capture_date > date.fromisoformat(str(expires_on_raw))
        except ValueError:
            raise ValueError(f"Pending hold '{hold.get('hold_id')}' has an invalid expiration date.")
    if late_required and not any(bool(getattr(tx, "late_capture_flag", False)) for tx in linked_txs):
        raise ValueError(f"Late capture for hold '{hold.get('hold_id')}' requires an owner-approved late_capture_flag.")
    return linked_txs


def authorize_pending_hold(
    paths: ProjectPaths,
    registry: AccountRegistry,
    account_id: str,
    amount: Decimal | str | int | float,
    *,
    hold_id: str,
    auth_date: date,
    merchant: str = "",
    card_last4: Optional[str] = None,
    is_replacement_card: bool = False,
    parent_hold_id: Optional[str] = None,
    expires_on: Optional[date] = None,
    bank_reference: Optional[str] = None,
    hold_kind: str = "card_authorization",
    service_date: Optional[date] = None,
    source_evidence_sha256: Optional[str] = None,
    note: str = "",
) -> Dict[str, Any]:
    """Create a two-phase pending authorization/hold (or offline transit tap) idempotently.

    Does NOT create any posted transaction, spending, or income.
    """
    hid = str(hold_id or "").strip()
    if not hid:
        raise ValueError("hold_id is required.")

    with ExecutionLock(paths.temporary_dir, owner_script="pending_events.py", wait_timeout=5.0):
        from .recovery import assert_no_unresolved_recovery_state

        assert_no_unresolved_recovery_state(paths, operation=f"authorize pending hold {hid}")
        acc = registry.get_account(account_id)
        if acc is None:
            raise ValueError(f"Unknown account_id: {account_id}")
        amt = quantize_money(amount, currency=acc.currency)
        if amt <= ZERO:
            raise ValueError(f"Authorized hold amount must be positive, got {money_str(amt, currency=acc.currency)}.")
        acc_dir = paths.account_folder(acc.relative_folder)
        store = _load_pending_store(acc_dir)

        for existing in store["holds"]:
            if existing.get("hold_id") == hid:
                if (
                    existing.get("authorized_amount") == money_str(amt, currency=acc.currency)
                    and existing.get("auth_date") == auth_date.isoformat()
                    and (existing.get("merchant") or "") == (merchant or "")
                ):
                    return {"ok": True, "already_exists": True, "hold": dict(existing)}
                raise ValueError(
                    f"Conflicting duplicate hold_id '{hid}' on account '{acc.account_id}' "
                    f"(existing {existing.get('authorized_amount')} on {existing.get('auth_date')})."
                )

        rec: Dict[str, Any] = {
            "hold_id": hid,
            "account_id": acc.account_id,
            "currency": acc.currency.upper(),
            "hold_kind": str(hold_kind or "card_authorization"),
            "merchant": merchant,
            "card_last4": card_last4,
            "is_replacement_card": bool(is_replacement_card),
            "parent_hold_id": parent_hold_id,
            "auth_date": auth_date.isoformat(),
            "service_date": service_date.isoformat() if service_date else auth_date.isoformat(),
            "expires_on": expires_on.isoformat() if expires_on else None,
            "authorized_amount": money_str(amt, currency=acc.currency),
            "captured_amount": money_str(ZERO, currency=acc.currency),
            "released_amount": money_str(ZERO, currency=acc.currency),
            "remaining_hold_amount": money_str(amt, currency=acc.currency),
            "status": "PENDING",
            "late_capture_flagged": False,
            "bank_reference": bank_reference,
            "source_evidence_sha256": source_evidence_sha256,
            "note": note,
            "captures": [],
            "events": [
                {
                    "event": "AUTHORIZED",
                    "at": datetime.now().isoformat(timespec="seconds"),
                    "amount": money_str(amt, currency=acc.currency),
                    "date": auth_date.isoformat(),
                    "note": note,
                }
            ],
        }
        store["holds"].append(rec)
        _save_pending_store(paths, registry, acc.account_id, acc_dir, store)
        return {"ok": True, "already_exists": False, "hold": dict(rec)}


def capture_pending_hold(
    paths: ProjectPaths,
    registry: AccountRegistry,
    account_id: str,
    hold_id: str,
    capture_amount: Decimal | str | int | float,
    *,
    transaction_id: str,
    capture_date: date,
    tip_amount: Optional[Decimal | str | int | float] = None,
    final_capture: bool = True,
    allow_overcapture: bool = False,
    allow_late_capture_after_void: bool = False,
    note: str = "",
    _canonical_scan: Optional[Dict[str, Any]] = None,
    _active_commit_session: bool = False,
    _on_store_written: Optional[Callable[[], None]] = None,
) -> Dict[str, Any]:
    """Resolve a pending hold (full, smaller fuel capture, tip over-capture, partial shipment, or flagged late capture).

    Replay-safe on `(hold_id, transaction_id)`.
    """
    norm_tid = normalize_tx_id(transaction_id)

    with ExecutionLock(paths.temporary_dir, owner_script="pending_events.py", wait_timeout=5.0):
        if not _active_commit_session:
            from .recovery import assert_no_unresolved_recovery_state

            assert_no_unresolved_recovery_state(paths, operation=f"capture pending hold {hold_id}")
        acc = registry.get_account(account_id)
        if acc is None:
            raise ValueError(f"Unknown account_id: {account_id}")
        cap_amt = quantize_money(capture_amount, currency=acc.currency)
        if cap_amt <= ZERO:
            raise ValueError(f"Capture amount must be positive, got {money_str(cap_amt, currency=acc.currency)}.")
        tip_dec = quantize_money(tip_amount, currency=acc.currency) if tip_amount is not None else None
        if tip_dec is not None and tip_dec < ZERO:
            raise ValueError(f"Confirmed tip_amount cannot be negative, got {money_str(tip_dec, currency=acc.currency)}.")
        acc_dir = paths.account_folder(acc.relative_folder)
        store = _load_pending_store(acc_dir)
        hold = next((h for h in store["holds"] if h.get("hold_id") == hold_id), None)
        if hold is None:
            raise KeyError(f"Pending hold '{hold_id}' not found on account '{acc.account_id}'.")

        _verify_capture_ledger_link(
            paths,
            registry,
            account_id=acc.account_id,
            hold=hold,
            transaction_id=norm_tid,
            capture_amount=cap_amt,
            capture_date=capture_date,
            tip_amount=tip_dec,
            final_capture=final_capture,
            canonical_scan=_canonical_scan,
        )

        # Idempotent replay check
        for existing_cap in hold.get("captures") or []:
            if normalize_tx_id(str(existing_cap.get("transaction_id") or "")) == norm_tid:
                if (
                    existing_cap.get("amount") == money_str(cap_amt, currency=acc.currency)
                    and existing_cap.get("capture_date") == capture_date.isoformat()
                    and existing_cap.get("tip_amount") == (money_str(tip_dec, currency=acc.currency) if tip_dec is not None else None)
                    and bool(existing_cap.get("final_capture", True)) == bool(final_capture)
                ):
                    return {"ok": True, "already_captured": True, "hold": dict(hold)}
                raise ValueError(
                    f"Transaction '{norm_tid}' already has a different capture on hold '{hold_id}', "
                    "cannot replay it with a different amount, date, tip, or final-capture choice."
                )

        cur_status = str(hold.get("status") or "PENDING")
        if cur_status == "CAPTURED":
            raise ValueError(
                f"Pending hold '{hold_id}' is already fully CAPTURED; refusing duplicate capture via Tx '{norm_tid}'."
            )
        if cur_status == "VOIDED" and not allow_late_capture_after_void:
            raise ValueError(
                f"Pending hold '{hold_id}' was VOIDED; pass allow_late_capture_after_void=True to flag an unexpected capture."
            )

        auth_amt = quantize_money(hold["authorized_amount"], currency=acc.currency)
        prev_cap = quantize_money(hold.get("captured_amount") or ZERO, currency=acc.currency)
        new_total_cap = quantize_money(prev_cap + cap_amt, currency=acc.currency)

        # Over-capture guard (Scenario 012: restaurant tip)
        if new_total_cap > auth_amt and not allow_overcapture:
            expected_with_tip = quantize_money(auth_amt + (tip_dec or ZERO), currency=acc.currency)
            if tip_dec is None or new_total_cap != expected_with_tip:
                raise ValueError(
                    f"Capture total ({money_str(new_total_cap, currency=acc.currency)}) exceeds authorized hold "
                    f"({money_str(auth_amt, currency=acc.currency)}) on '{hold_id}'. "
                    "Provide confirmed tip_amount (or allow_overcapture=True) to authorize over-capture."
                )

        # Detect late capture after expiry (Scenario 016)
        exp_raw = hold.get("expires_on")
        is_past_expiry = bool(exp_raw and capture_date > date.fromisoformat(str(exp_raw)))
        is_late = cur_status in ("EXPIRED", "VOIDED") or is_past_expiry

        cap_entry: Dict[str, Any] = {
            "transaction_id": norm_tid,
            "amount": money_str(cap_amt, currency=acc.currency),
            "capture_date": capture_date.isoformat(),
            "tip_amount": money_str(tip_dec, currency=acc.currency) if tip_dec is not None else None,
            "final_capture": bool(final_capture),
            "late_capture": bool(is_late),
            "note": note,
            "recorded_at": datetime.now().isoformat(timespec="seconds"),
        }
        hold["captures"].append(cap_entry)
        hold["captured_amount"] = money_str(new_total_cap, currency=acc.currency)

        if is_late:
            hold["late_capture_flagged"] = True
            hold["status"] = "LATE_CAPTURED" if final_capture else "PARTIALLY_CAPTURED"
            if final_capture:
                hold["remaining_hold_amount"] = money_str(ZERO, currency=acc.currency)
                hold["released_amount"] = money_str(
                    max(ZERO, quantize_money(auth_amt - new_total_cap, currency=acc.currency)), currency=acc.currency
                )
            else:
                hold["remaining_hold_amount"] = money_str(
                    max(ZERO, quantize_money(auth_amt - new_total_cap, currency=acc.currency)), currency=acc.currency
                )
        elif final_capture or new_total_cap >= auth_amt:
            hold["status"] = "CAPTURED"
            hold["remaining_hold_amount"] = money_str(ZERO, currency=acc.currency)
            hold["released_amount"] = money_str(
                max(ZERO, quantize_money(auth_amt - new_total_cap, currency=acc.currency)), currency=acc.currency
            )
        else:
            hold["status"] = "PARTIALLY_CAPTURED"
            hold["remaining_hold_amount"] = money_str(
                max(ZERO, quantize_money(auth_amt - new_total_cap, currency=acc.currency)), currency=acc.currency
            )

        hold["events"].append(
            {
                "event": "LATE_CAPTURED" if is_late else ("CAPTURED" if final_capture else "PARTIAL_CAPTURE"),
                "at": datetime.now().isoformat(timespec="seconds"),
                "transaction_id": norm_tid,
                "amount": money_str(cap_amt, currency=acc.currency),
                "date": capture_date.isoformat(),
                "note": note,
            }
        )
        _save_pending_store(
            paths,
            registry,
            acc.account_id,
            acc_dir,
            store,
            on_store_written=_on_store_written,
        )
        return {
            "ok": True,
            "already_captured": False,
            "late_capture_flagged": bool(is_late),
            "hold": dict(hold),
        }


def void_pending_hold(
    paths: ProjectPaths,
    registry: AccountRegistry,
    account_id: str,
    hold_id: str,
    *,
    void_date: Optional[date] = None,
    reason: str = "",
) -> Dict[str, Any]:
    """Void an authorization or release the unused remainder after partial captures (Scenarios 014, 015)."""
    with ExecutionLock(paths.temporary_dir, owner_script="pending_events.py", wait_timeout=5.0):
        from .recovery import assert_no_unresolved_recovery_state

        assert_no_unresolved_recovery_state(paths, operation=f"void pending hold {hold_id}")
        acc = registry.get_account(account_id)
        if acc is None:
            raise ValueError(f"Unknown account_id: {account_id}")
        acc_dir = paths.account_folder(acc.relative_folder)
        store = _load_pending_store(acc_dir)
        hold = next((h for h in store["holds"] if h.get("hold_id") == hold_id), None)
        if hold is None:
            raise KeyError(f"Pending hold '{hold_id}' not found on account '{acc.account_id}'.")

        cur_status = str(hold.get("status") or "PENDING")
        if cur_status == "VOIDED":
            return {"ok": True, "already_voided": True, "hold": dict(hold)}
        if cur_status in ("CAPTURED", "LATE_CAPTURED"):
            raise ValueError(f"Cannot void hold '{hold_id}' because it is already {cur_status}.")

        rem = quantize_money(hold.get("remaining_hold_amount") or ZERO, currency=acc.currency)
        prev_rel = quantize_money(hold.get("released_amount") or ZERO, currency=acc.currency)
        hold["released_amount"] = money_str(quantize_money(prev_rel + rem, currency=acc.currency), currency=acc.currency)
        hold["remaining_hold_amount"] = money_str(ZERO, currency=acc.currency)
        # If partial captures already occurred (Scenario 014), closing remainder marks hold CAPTURED (settled);
        # if zero was captured (Scenario 015), marks hold VOIDED with zero posted expense.
        has_captures = quantize_money(hold.get("captured_amount") or ZERO, currency=acc.currency) > ZERO
        hold["status"] = "CAPTURED" if has_captures else "VOIDED"
        hold["events"].append(
            {
                "event": "REMAINDER_RELEASED" if has_captures else "VOIDED",
                "at": datetime.now().isoformat(timespec="seconds"),
                "date": (void_date or date.today()).isoformat(),
                "released_amount": money_str(rem, currency=acc.currency),
                "reason": reason,
            }
        )
        _save_pending_store(paths, registry, acc.account_id, acc_dir, store)
        return {
            "ok": True,
            "already_voided": False,
            "released_amount": money_str(rem, currency=acc.currency),
            "hold": dict(hold),
        }


def expire_pending_hold(
    paths: ProjectPaths,
    registry: AccountRegistry,
    account_id: str,
    hold_id: str,
    *,
    expired_on: Optional[date] = None,
    reason: str = "",
) -> Dict[str, Any]:
    """Expire an uncaptured hold cleanly without creating spending or income (Scenario 013)."""
    with ExecutionLock(paths.temporary_dir, owner_script="pending_events.py", wait_timeout=5.0):
        from .recovery import assert_no_unresolved_recovery_state

        assert_no_unresolved_recovery_state(paths, operation=f"expire pending hold {hold_id}")
        acc = registry.get_account(account_id)
        if acc is None:
            raise ValueError(f"Unknown account_id: {account_id}")
        acc_dir = paths.account_folder(acc.relative_folder)
        store = _load_pending_store(acc_dir)
        hold = next((h for h in store["holds"] if h.get("hold_id") == hold_id), None)
        if hold is None:
            raise KeyError(f"Pending hold '{hold_id}' not found on account '{acc.account_id}'.")

        cur_status = str(hold.get("status") or "PENDING")
        if cur_status == "EXPIRED":
            return {"ok": True, "already_expired": True, "hold": dict(hold)}
        if cur_status in ("CAPTURED", "LATE_CAPTURED"):
            raise ValueError(f"Cannot expire hold '{hold_id}' because it is already {cur_status}.")

        rem = quantize_money(hold.get("remaining_hold_amount") or ZERO, currency=acc.currency)
        prev_rel = quantize_money(hold.get("released_amount") or ZERO, currency=acc.currency)
        hold["released_amount"] = money_str(quantize_money(prev_rel + rem, currency=acc.currency), currency=acc.currency)
        hold["remaining_hold_amount"] = money_str(ZERO, currency=acc.currency)
        hold["status"] = "EXPIRED"
        hold["expired_on"] = (expired_on or date.today()).isoformat()
        hold["events"].append(
            {
                "event": "EXPIRED",
                "at": datetime.now().isoformat(timespec="seconds"),
                "date": hold["expired_on"],
                "released_amount": money_str(rem, currency=acc.currency),
                "reason": reason,
            }
        )
        _save_pending_store(paths, registry, acc.account_id, acc_dir, store)
        return {
            "ok": True,
            "already_expired": False,
            "released_amount": money_str(rem, currency=acc.currency),
            "hold": dict(hold),
        }


def record_failed_payment_attempt(
    paths: ProjectPaths,
    registry: AccountRegistry,
    account_id: str,
    *,
    attempt_id: str,
    attempt_date: date,
    amount: Decimal | str | int | float,
    merchant: str = "",
    reason: str = "declined",
    is_autopay: bool = False,
    bank_reference: Optional[str] = None,
    source_evidence_sha256: Optional[str] = None,
) -> Dict[str, Any]:
    """Keep a failed autopay or declined payment attempt visible without posting a debit (Scenario 017)."""
    aid = str(attempt_id or "").strip()
    if not aid:
        raise ValueError("attempt_id is required.")

    with ExecutionLock(paths.temporary_dir, owner_script="pending_events.py", wait_timeout=5.0):
        from .recovery import assert_no_unresolved_recovery_state

        assert_no_unresolved_recovery_state(paths, operation=f"record failed payment attempt {aid}")
        acc = registry.get_account(account_id)
        if acc is None:
            raise ValueError(f"Unknown account_id: {account_id}")
        amt = quantize_money(amount, currency=acc.currency)
        if amt <= ZERO:
            raise ValueError(f"Failed attempt amount must be positive, got {money_str(amt, currency=acc.currency)}.")
        acc_dir = paths.account_folder(acc.relative_folder)
        store = _load_pending_store(acc_dir)

        for ex in store["failed_attempts"]:
            if ex.get("attempt_id") == aid:
                return {"ok": True, "already_exists": True, "attempt": dict(ex)}

        entry = {
            "attempt_id": aid,
            "account_id": acc.account_id,
            "currency": acc.currency.upper(),
            "attempt_date": attempt_date.isoformat(),
            "amount": money_str(amt, currency=acc.currency),
            "merchant": merchant,
            "reason": reason,
            "is_autopay": bool(is_autopay),
            "bank_reference": bank_reference,
            "source_evidence_sha256": source_evidence_sha256,
            "status": "FAILED",
            "linked_success_tx_id": None,
            "recorded_at": datetime.now().isoformat(timespec="seconds"),
        }
        store["failed_attempts"].append(entry)
        _save_pending_store(paths, registry, acc.account_id, acc_dir, store)
        return {"ok": True, "already_exists": False, "attempt": dict(entry)}


def link_failed_attempt_to_success(
    paths: ProjectPaths,
    registry: AccountRegistry,
    account_id: str,
    attempt_id: str,
    transaction_id: str,
) -> Dict[str, Any]:
    """Link a previously failed autopay/payment attempt to its successful retry transaction (Scenario 017)."""
    norm_tid = normalize_tx_id(transaction_id)
    with ExecutionLock(paths.temporary_dir, owner_script="pending_events.py", wait_timeout=5.0):
        from .recovery import assert_no_unresolved_recovery_state

        assert_no_unresolved_recovery_state(paths, operation=f"link failed payment attempt {attempt_id}")
        acc = registry.get_account(account_id)
        if acc is None:
            raise ValueError(f"Unknown account_id: {account_id}")
        acc_dir = paths.account_folder(acc.relative_folder)
        store = _load_pending_store(acc_dir)
        att = next((a for a in store["failed_attempts"] if a.get("attempt_id") == attempt_id), None)
        if att is None:
            raise KeyError(f"Failed attempt '{attempt_id}' not found on account '{acc.account_id}'.")
        att["status"] = "RETRIED_SUCCEEDED"
        att["linked_success_tx_id"] = norm_tid
        att["linked_at"] = datetime.now().isoformat(timespec="seconds")
        _save_pending_store(paths, registry, acc.account_id, acc_dir, store)
        return {"ok": True, "attempt": dict(att)}


def prepare_pending_transit_settlement(
    paths: ProjectPaths,
    registry: AccountRegistry,
    account_id: str,
    hold_ids: Sequence[str],
    *,
    category: str = "Transport",
    subcategory: str = "Public Transit",
    _allow_terminal_replay: bool = False,
) -> Dict[str, Any]:
    """Build item-level hold links for a later approved batched transit debit without resolving holds."""
    if not hold_ids:
        raise ValueError("At least one transit-tap hold_id is required.")
    acc = registry.get_account(account_id)
    if acc is None:
        raise ValueError(f"Unknown account_id: {account_id}")
    store = _load_pending_store(paths.account_folder(acc.relative_folder))
    hold_by_id = {str(h.get("hold_id")): h for h in store.get("holds") or []}
    if len(set(hold_ids)) != len(hold_ids):
        raise ValueError("Transit-tap hold_ids must be unique.")
    items: List[TransactionItem] = []
    total = ZERO
    for hid in hold_ids:
        hold = hold_by_id.get(str(hid))
        if hold is None:
            raise KeyError(f"Transit tap hold '{hid}' not found on account '{account_id}'.")
        if str(hold.get("account_id") or "").upper() != acc.account_id.upper() or str(hold.get("currency") or "").upper() != acc.currency.upper():
            raise ValueError(f"Transit tap hold '{hid}' does not match account '{acc.account_id}' and currency '{acc.currency}'.")
        if str(hold.get("hold_kind") or "") != "transit_tap":
            raise ValueError(f"Pending hold '{hid}' is not recorded as a transit tap.")
        if str(hold.get("status") or "PENDING") not in ACTIVE_HOLD_STATUSES and not _allow_terminal_replay:
            raise ValueError(f"Transit tap hold '{hid}' is already {hold.get('status')} and cannot be settled.")
        amt = quantize_money(hold["authorized_amount"], currency=acc.currency)
        trip_d = hold.get("service_date") or hold.get("auth_date")
        items.append(
            TransactionItem(
                description=f"{hold.get('merchant') or 'Transit Tap'} ({trip_d})",
                category=category,
                subcategory=subcategory,
                pre_tax_price=amt,
                tax_amount=ZERO,
                tax_mode="exempt",
                final_price=amt,
                service_date=str(trip_d) if trip_d else None,
                note=f"hold_id={hid}",
            )
        )
        total = quantize_money(total + amt, currency=acc.currency)
    return {"ok": True, "total_amount": money_str(total, currency=acc.currency), "items": items}


def settle_pending_transit_taps(
    paths: ProjectPaths,
    registry: AccountRegistry,
    account_id: str,
    hold_ids: Sequence[str],
    *,
    transaction_id: str,
    capture_date: date,
    category: str = "Transport",
    subcategory: str = "Public Transit",
) -> Dict[str, Any]:
    """Batch-settle multiple offline transit taps against ONE posted debit, returning items with preserved trip dates (Scenario 018)."""
    if not hold_ids:
        raise ValueError("At least one transit-tap hold_id is required.")
    planned = prepare_pending_transit_settlement(
        paths,
        registry,
        account_id,
        hold_ids,
        category=category,
        subcategory=subcategory,
        _allow_terminal_replay=True,
    )
    captured_holds: List[Dict[str, Any]] = []
    for hid, item in zip(hold_ids, planned["items"]):
        amt = item.final_price
        res = capture_pending_hold(
            paths,
            registry,
            account_id,
            hid,
            amt,
            transaction_id=transaction_id,
            capture_date=capture_date,
            final_capture=True,
            note="Batched offline transit settlement",
        )
        captured_holds.append(res["hold"])
    return {
        "ok": True,
        "transaction_id": normalize_tx_id(transaction_id),
        "total_amount": planned["total_amount"],
        "items": planned["items"],
        "captured_holds": captured_holds,
    }


def capture_pending_transaction_holds(
    paths: ProjectPaths,
    registry: AccountRegistry,
    tx: Any,
    *,
    canonical_scan: Optional[Dict[str, Any]] = None,
    on_store_written: Optional[Callable[[], None]] = None,
) -> List[Dict[str, Any]]:
    """Resolve the approved hold links carried by one posted transaction, idempotently."""
    hold_ids = _hold_ids_linked_to_transaction(tx)
    if not hold_ids:
        return []
    if not getattr(tx, "is_canonical", False) or getattr(tx, "flow_direction", None) != "outgoing":
        raise ValueError("A pending card hold can only be captured by a canonical outgoing transaction.")

    ccy = str(getattr(tx, "currency", "")).upper()
    movement = getattr(tx, "bank_deduction", None)
    if movement is None:
        movement = getattr(tx, "verified_total", ZERO)
    movement = quantize_money(movement, currency=ccy)
    if len(hold_ids) == 1:
        amounts = {next(iter(hold_ids)): movement}
    else:
        amounts = {
            hid: _linked_amount_for_hold(tx, hid)
            for hid in hold_ids
        }
        if any(value is None for value in amounts.values()):
            raise ValueError("Every hold in a combined debit requires an item-level hold_id link.")
        linked_total = quantize_money(sum((value or ZERO for value in amounts.values()), ZERO), currency=ccy)
        if linked_total != movement:
            raise ValueError(
                f"Item-level pending hold links total {money_str(linked_total, currency=ccy)} but the canonical "
                f"transaction movement is {money_str(movement, currency=ccy)}."
            )

    scan = _canonical_scan_for_capture(paths, registry, canonical_scan)
    result: List[Dict[str, Any]] = []
    capture_date = getattr(tx, "posting_date", None) or getattr(tx, "local_date")
    for hid in sorted(hold_ids):
        tip = getattr(tx, "tip_amount", None) if len(hold_ids) == 1 else None
        result.append(
            capture_pending_hold(
                paths,
                registry,
                tx.account_id,
                hid,
                amounts[hid] or ZERO,
                transaction_id=tx.transaction_id,
                capture_date=capture_date,
                tip_amount=tip,
                final_capture=bool(getattr(tx, "pending_hold_final_capture", True)),
                allow_late_capture_after_void=bool(getattr(tx, "late_capture_flag", False)),
                note="Resolved by approved canonical transaction commit",
                _canonical_scan=scan,
                _active_commit_session=True,
                _on_store_written=on_store_written,
            )
        )
    return result


def preview_pending_transaction_holds(
    paths: ProjectPaths,
    registry: AccountRegistry,
    tx: Any,
) -> List[Dict[str, Any]]:
    """Validate hold state and calculate the exact approved resolution before proposal creation."""
    hold_ids = _hold_ids_linked_to_transaction(tx)
    if not hold_ids:
        return []
    acc = registry.get_account(tx.account_id)
    if acc is None:
        raise ValueError(f"Unknown account_id: {tx.account_id}")
    if str(tx.currency).upper() != acc.currency.upper() or tx.flow_direction != "outgoing" or not tx.is_canonical:
        raise ValueError("Pending holds require a canonical outgoing debit in the registered account currency.")
    account_dir = paths.account_folder(acc.relative_folder)
    store = _load_pending_store(account_dir)
    holds = {str(h.get("hold_id")): h for h in store.get("holds") or []}
    amounts: Dict[str, Decimal] = {}
    if len(hold_ids) == 1:
        movement = tx.bank_deduction if tx.bank_deduction is not None else tx.verified_total
        amounts[next(iter(hold_ids))] = quantize_money(movement, currency=acc.currency)
    else:
        for hid in hold_ids:
            linked = _linked_amount_for_hold(tx, hid)
            if linked is None:
                raise ValueError("Every hold in a combined debit requires an item-level hold_id link.")
            amounts[hid] = linked
        linked_total = quantize_money(sum(amounts.values(), ZERO), currency=acc.currency)
        movement = tx.bank_deduction if tx.bank_deduction is not None else tx.verified_total
        if linked_total != quantize_money(movement, currency=acc.currency):
            raise ValueError("Item-level hold links must sum to the approved bank movement.")

    result: List[Dict[str, Any]] = []
    capture_date = tx.posting_date or tx.local_date
    for hid in sorted(hold_ids):
        hold = holds.get(hid)
        if hold is None:
            raise ValueError(f"Pending hold '{hid}' does not exist on account '{acc.account_id}'.")
        if str(hold.get("currency") or "").upper() != acc.currency.upper() or str(hold.get("account_id") or "").upper() != acc.account_id.upper():
            raise ValueError(f"Pending hold '{hid}' does not match account '{acc.account_id}' and currency '{acc.currency}'.")
        status = str(hold.get("status") or "PENDING")
        already = next(
            (c for c in hold.get("captures") or [] if normalize_tx_id(str(c.get("transaction_id") or "")) == normalize_tx_id(tx.transaction_id)),
            None,
        )
        if already is not None:
            raise ValueError(f"Pending hold '{hid}' is already linked to transaction '{tx.transaction_id}'.")
        if status not in ACTIVE_HOLD_STATUSES and status not in {"EXPIRED", "VOIDED"}:
            raise ValueError(f"Pending hold '{hid}' is already {status} and cannot be captured again.")
        expected_late = status in {"EXPIRED", "VOIDED"}
        if hold.get("expires_on"):
            exp = date.fromisoformat(str(hold["expires_on"]))
            expected_late = expected_late or capture_date > exp
        if expected_late != bool(tx.late_capture_flag):
            raise ValueError("Late capture requires an explicit matching owner-approved late_capture_flag.")
        cap_amt = amounts[hid]
        remaining = quantize_money(hold.get("remaining_hold_amount") or ZERO, currency=acc.currency)
        tip = tx.tip_amount if len(hold_ids) == 1 else None
        new_total = quantize_money(quantize_money(hold.get("captured_amount") or ZERO, currency=acc.currency) + cap_amt, currency=acc.currency)
        authorized = quantize_money(hold.get("authorized_amount") or ZERO, currency=acc.currency)
        if new_total > authorized:
            expected = quantize_money(authorized + (tip or ZERO), currency=acc.currency)
            if tip is None or new_total != expected:
                raise ValueError(f"Capture amount for hold '{hid}' exceeds its authorization without an exact confirmed tip.")
        late_after_release = expected_late and bool(tx.late_capture_flag) and new_total <= authorized
        if cap_amt <= ZERO or (
            cap_amt > remaining
            and not (tip is not None and new_total > authorized)
            and not late_after_release
        ):
            raise ValueError(f"Capture amount for hold '{hid}' exceeds its remaining authorized amount.")
        result.append(
            {
                "hold_id": hid,
                "account_id": acc.account_id,
                "currency": acc.currency.upper(),
                "status_before": status,
                "authorized_amount": money_str(authorized, currency=acc.currency),
                "remaining_before": money_str(remaining, currency=acc.currency),
                "capture_amount": money_str(cap_amt, currency=acc.currency),
                "tip_amount": money_str(tip, currency=acc.currency) if tip is not None else None,
                "final_capture": bool(tx.pending_hold_final_capture),
                "capture_date": capture_date.isoformat(),
                "late_capture_flag": bool(tx.late_capture_flag),
            }
        )
    return result


def snapshot_pending_hold_state(
    paths: ProjectPaths,
    registry: AccountRegistry,
    tx: Any,
) -> List[Dict[str, Any]]:
    """Capture the exact mutable hold state that an owner-approved transaction will resolve."""
    hold_ids = _hold_ids_linked_to_transaction(tx)
    if not hold_ids:
        return []
    acc = registry.get_account(tx.account_id)
    if acc is None:
        raise ValueError(f"Unknown account_id: {tx.account_id}")
    acc_dir = paths.account_folder(acc.relative_folder)
    fp = acc_dir / PENDING_AUTH_FILENAME
    store = _load_pending_store(acc_dir)
    holds = {str(h.get("hold_id")): h for h in store.get("holds") or []}
    store_sha = sha256_file(fp) if fp.exists() else None
    snapshots = []
    for hid in sorted(hold_ids):
        hold = holds.get(hid)
        snapshots.append(
            {
                "account_id": acc.account_id,
                "currency": acc.currency.upper(),
                "hold_id": hid,
                "exists": hold is not None,
                "store_sha256": store_sha,
                "hold": dict(hold) if hold is not None else None,
            }
        )
    return snapshots


def _canonical_posted_balances(
    paths: ProjectPaths,
    registry: AccountRegistry,
    accounts: Sequence[Any],
) -> tuple[Dict[str, Decimal], List[str]]:
    from .excel_engine import get_latest_account_balance
    from .recovery import scan_canonical_workbooks

    scan = scan_canonical_workbooks(paths, registry, use_derived_cache=False)
    errors = [*(scan.get("errors") or []), *(scan.get("formula_errors") or [])]
    balances: Dict[str, Decimal] = {}
    wanted = {a.account_id.upper() for a in accounts}
    for entry in scan.get("workbooks") or []:
        acc = entry["account"]
        if acc.account_id.upper() not in wanted:
            continue
        prior = balances.get(acc.account_id)
        latest_year = max(
            (
                other["year"]
                for other in scan.get("workbooks") or []
                if other["account"].account_id.upper() == acc.account_id.upper()
                and other["workbook_path"].exists()
            ),
            default=-1,
        )
        if entry["year"] != latest_year:
            continue
        bal, _, _ = get_latest_account_balance(
            entry["workbook_path"],
            _pre_scanned_workbooks=scan,
            currency=acc.currency,
        )
        if bal is not None:
            balances[acc.account_id] = quantize_money(bal, currency=acc.currency)
    return balances, errors


def summarize_pending_holds(
    paths: ProjectPaths,
    registry: AccountRegistry,
    *,
    account_id: Optional[str] = None,
    as_of_date: Optional[date] = None,
    posted_balances: Optional[Dict[str, Decimal]] = None,
) -> Dict[str, Any]:
    """Return active holds, failed attempts, and `available_cash_estimate = posted - active_holds` per account."""
    accounts = (
        [a for a in [registry.get_account(account_id)] if a is not None]
        if account_id
        else registry.list_accounts(include_closed=True)
    )
    accounts_with_store = [
        acc
        for acc in accounts
        if (_pending_file_path(paths, acc.relative_folder)).exists()
    ]
    balance_errors: List[str] = []
    effective_posted_balances = posted_balances
    if effective_posted_balances is None and accounts_with_store:
        effective_posted_balances, balance_errors = _canonical_posted_balances(
            paths, registry, accounts_with_store
        )
    by_account: Dict[str, Dict[str, Any]] = {}
    for acc in accounts:
        acc_dir = paths.account_folder(acc.relative_folder)
        if not (acc_dir / PENDING_AUTH_FILENAME).exists():
            continue
        store = _load_pending_store(acc_dir)
        active: List[Dict[str, Any]] = []
        active_total = ZERO
        for h in store.get("holds") or []:
            st = str(h.get("status") or "PENDING")
            if st not in ACTIVE_HOLD_STATUSES:
                continue
            if as_of_date is not None:
                try:
                    if date.fromisoformat(str(h.get("auth_date"))) > as_of_date:
                        continue
                except ValueError:
                    pass
            rem = quantize_money(h.get("remaining_hold_amount") or ZERO, currency=acc.currency)
            if rem > ZERO:
                active.append(dict(h))
                active_total = quantize_money(active_total + rem, currency=acc.currency)

        posted = effective_posted_balances.get(acc.account_id) if effective_posted_balances else None
        avail_est = quantize_money(posted - active_total, currency=acc.currency) if posted is not None else None
        by_account[acc.account_id] = {
            "account_id": acc.account_id,
            "display_name": acc.display_name,
            "currency": acc.currency.upper(),
            "active_hold_count": len(active),
            "active_hold_total": money_str(active_total, currency=acc.currency),
            "active_holds": active,
            "all_holds": list(store.get("holds") or []),
            "failed_attempts": list(store.get("failed_attempts") or []),
            "posted_balance": money_str(posted, currency=acc.currency) if posted is not None else None,
            "available_cash_estimate": money_str(avail_est, currency=acc.currency) if avail_est is not None else None,
        }
    return {"ok": not balance_errors, "by_account": by_account, "balance_errors": balance_errors}


def verify_pending_authorizations(
    paths: ProjectPaths,
    registry: AccountRegistry,
    *,
    _canonical_scan: Optional[Dict[str, Any]] = None,
) -> Dict[str, Any]:
    """Verify pending-store hashes and every capture link against authoritative canonical Excel."""
    errors: List[str] = []
    verified = 0
    captures_verified = 0
    if paths.temporary_dir.exists():
        for journal in sorted(paths.temporary_dir.glob(f"{PENDING_AUTH_JOURNAL_PREFIX}*.journal.json")):
            errors.append(
                f"Unresolved pending authorization write journal '{paths.to_relative_posix(journal)}'. Run recover before verification."
            )
    try:
        recorded_hashes = registry.get_pending_auth_hashes()
    except CanonicalIntegrityError as exc:
        return {"ok": False, "stores_verified": 0, "captures_verified": 0, "errors": [*errors, str(exc)]}

    accounts = registry.list_accounts(include_closed=True)
    registered_account_ids = {str(acc.account_id).strip().upper() for acc in accounts}
    unknown_hash_accounts = sorted(
        {str(account_id).strip().upper() for account_id in recorded_hashes} - registered_account_ids
    )
    for account_id in unknown_hash_accounts:
        errors.append(
            f"Pending authorizations registry SHA-256 entry references unknown account '{account_id}'."
        )

    stores_with_captures: List[tuple[Any, Dict[str, Any], Path]] = []
    for acc in accounts:
        acc_dir = paths.account_folder(acc.relative_folder)
        fp = acc_dir / PENDING_AUTH_FILENAME
        aid_up = acc.account_id.upper()
        if not fp.exists():
            if aid_up in recorded_hashes:
                errors.append(
                    f"Missing pending authorizations store '{paths.to_relative_posix(fp)}' "
                    f"recorded in Account Registry for {acc.account_id}."
                )
            continue
        actual_sha = sha256_file(fp)
        exp_sha = recorded_hashes.get(aid_up)
        if not exp_sha:
            errors.append(
                f"Pending authorizations store '{paths.to_relative_posix(fp)}' has no Account Registry SHA-256 anchor for {acc.account_id}."
            )
        elif actual_sha != exp_sha:
            errors.append(
                f"Pending authorizations SHA-256 mismatch on '{paths.to_relative_posix(fp)}': "
                f"expected {exp_sha[:12]}, got {actual_sha[:12]}."
            )
        try:
            store = _load_pending_store(acc_dir)
            verified += 1
            if any(h.get("captures") for h in store.get("holds") or []):
                stores_with_captures.append((acc, store, fp))
        except Exception as exc:
            errors.append(f"Unreadable pending authorizations store '{paths.to_relative_posix(fp)}': {exc}")

    canonical_scan = _canonical_scan
    if stores_with_captures and canonical_scan is None:
        try:
            canonical_scan = _canonical_scan_for_capture(paths, registry, None)
        except Exception as exc:
            errors.append(f"Canonical workbook scan for pending capture links failed: {exc}")
    if canonical_scan is not None:
        scan_errors = [*(canonical_scan.get("errors") or []), *(canonical_scan.get("formula_errors") or [])]
        if scan_errors:
            errors.extend(f"Canonical workbook scan error while verifying pending captures: {e}" for e in scan_errors)

    for acc, store, fp in stores_with_captures:
        for hold in store.get("holds") or []:
            captures = hold.get("captures") or []
            if not captures:
                continue
            captured_total = ZERO
            for cap in captures:
                try:
                    amount = quantize_money(cap.get("amount") or ZERO, currency=acc.currency)
                    captured_total = quantize_money(captured_total + amount, currency=acc.currency)
                    tid = str(cap.get("transaction_id") or "").strip()
                    capture_date = date.fromisoformat(str(cap.get("capture_date") or ""))
                    tip_raw = cap.get("tip_amount")
                    tip = quantize_money(tip_raw, currency=acc.currency) if tip_raw is not None else None
                    _verify_capture_ledger_link(
                        paths,
                        registry,
                        account_id=acc.account_id,
                        hold=hold,
                        transaction_id=tid,
                        capture_amount=amount,
                        capture_date=capture_date,
                        tip_amount=tip,
                        final_capture=bool(cap.get("final_capture", True)),
                        canonical_scan=canonical_scan,
                    )
                    captures_verified += 1
                except Exception as exc:
                    errors.append(
                        f"Pending hold '{hold.get('hold_id')}' capture link in '{paths.to_relative_posix(fp)}' "
                        f"failed canonical verification: {exc}"
                    )
            if captured_total != quantize_money(hold.get("captured_amount") or ZERO, currency=acc.currency):
                errors.append(
                    f"Pending hold '{hold.get('hold_id')}' captured amount does not equal the sum of its capture links."
                )
    return {
        "ok": len(errors) == 0,
        "stores_verified": verified,
        "captures_verified": captures_verified,
        "errors": errors,
    }
