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
from datetime import date, datetime
from decimal import Decimal
from pathlib import Path
from typing import Any, Dict, List, Optional, Sequence

from .html_proof import sha256_file
from .locking import ExecutionLock
from .models import TransactionItem
from .money import ZERO, money_str, quantize_money
from .numbering import normalize_tx_id
from .paths import ProjectPaths, atomic_write_json
from .registry import AccountRegistry, CanonicalIntegrityError

PENDING_AUTH_FILENAME = ".pending_authorizations.json"
ACTIVE_HOLD_STATUSES = frozenset({"PENDING", "PARTIALLY_CAPTURED"})
TERMINAL_HOLD_STATUSES = frozenset({"CAPTURED", "VOIDED", "EXPIRED", "LATE_CAPTURED"})


def _pending_file_path(paths: ProjectPaths, account_relative_folder: str) -> Path:
    return paths.account_folder(account_relative_folder) / PENDING_AUTH_FILENAME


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
) -> Path:
    acc_dir.mkdir(parents=True, exist_ok=True)
    fp = acc_dir / PENDING_AUTH_FILENAME
    atomic_write_json(fp, store)
    registry.set_pending_auth_hash(account_id, sha256_file(fp))
    return fp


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
    amt = quantize_money(amount)
    if amt <= ZERO:
        raise ValueError(f"Authorized hold amount must be positive, got {amt}.")

    with ExecutionLock(paths.temporary_dir, owner_script="pending_events.py", wait_timeout=5.0):
        acc = registry.get_account(account_id)
        if acc is None:
            raise ValueError(f"Unknown account_id: {account_id}")
        acc_dir = paths.account_folder(acc.relative_folder)
        store = _load_pending_store(acc_dir)

        for existing in store["holds"]:
            if existing.get("hold_id") == hid:
                if (
                    existing.get("authorized_amount") == money_str(amt)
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
            "authorized_amount": money_str(amt),
            "captured_amount": money_str(ZERO),
            "released_amount": money_str(ZERO),
            "remaining_hold_amount": money_str(amt),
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
                    "amount": money_str(amt),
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
) -> Dict[str, Any]:
    """Resolve a pending hold (full, smaller fuel capture, tip over-capture, partial shipment, or flagged late capture).

    Replay-safe on `(hold_id, transaction_id)`.
    """
    cap_amt = quantize_money(capture_amount)
    if cap_amt <= ZERO:
        raise ValueError(f"Capture amount must be positive, got {cap_amt}.")
    norm_tid = normalize_tx_id(transaction_id)
    tip_dec = quantize_money(tip_amount) if tip_amount is not None else None
    if tip_dec is not None and tip_dec < ZERO:
        raise ValueError(f"Confirmed tip_amount cannot be negative, got {tip_dec}.")

    with ExecutionLock(paths.temporary_dir, owner_script="pending_events.py", wait_timeout=5.0):
        acc = registry.get_account(account_id)
        if acc is None:
            raise ValueError(f"Unknown account_id: {account_id}")
        acc_dir = paths.account_folder(acc.relative_folder)
        store = _load_pending_store(acc_dir)
        hold = next((h for h in store["holds"] if h.get("hold_id") == hold_id), None)
        if hold is None:
            raise KeyError(f"Pending hold '{hold_id}' not found on account '{acc.account_id}'.")

        # Idempotent replay check
        for existing_cap in hold.get("captures") or []:
            if normalize_tx_id(str(existing_cap.get("transaction_id") or "")) == norm_tid:
                if existing_cap.get("amount") == money_str(cap_amt):
                    return {"ok": True, "already_captured": True, "hold": dict(hold)}
                raise ValueError(
                    f"Transaction '{norm_tid}' already captured {existing_cap.get('amount')} on hold '{hold_id}', "
                    f"cannot re-capture with different amount {money_str(cap_amt)}."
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

        auth_amt = quantize_money(hold["authorized_amount"])
        prev_cap = quantize_money(hold.get("captured_amount") or ZERO)
        new_total_cap = quantize_money(prev_cap + cap_amt)

        # Over-capture guard (Scenario 012: restaurant tip)
        if new_total_cap > auth_amt and not allow_overcapture:
            expected_with_tip = quantize_money(auth_amt + (tip_dec or ZERO))
            if tip_dec is None or new_total_cap != expected_with_tip:
                raise ValueError(
                    f"Capture total ({new_total_cap:.2f}) exceeds authorized hold ({auth_amt:.2f}) on '{hold_id}'. "
                    "Provide confirmed tip_amount (or allow_overcapture=True) to authorize over-capture."
                )

        # Detect late capture after expiry (Scenario 016)
        exp_raw = hold.get("expires_on")
        is_past_expiry = bool(exp_raw and capture_date > date.fromisoformat(str(exp_raw)))
        is_late = cur_status in ("EXPIRED", "VOIDED") or is_past_expiry

        cap_entry: Dict[str, Any] = {
            "transaction_id": norm_tid,
            "amount": money_str(cap_amt),
            "capture_date": capture_date.isoformat(),
            "tip_amount": money_str(tip_dec) if tip_dec is not None else None,
            "final_capture": bool(final_capture),
            "late_capture": bool(is_late),
            "note": note,
            "recorded_at": datetime.now().isoformat(timespec="seconds"),
        }
        hold["captures"].append(cap_entry)
        hold["captured_amount"] = money_str(new_total_cap)

        if is_late:
            hold["late_capture_flagged"] = True
            hold["status"] = "LATE_CAPTURED" if final_capture else "PARTIALLY_CAPTURED"
            if final_capture:
                hold["remaining_hold_amount"] = money_str(ZERO)
                hold["released_amount"] = money_str(max(ZERO, quantize_money(auth_amt - new_total_cap)))
            else:
                hold["remaining_hold_amount"] = money_str(max(ZERO, quantize_money(auth_amt - new_total_cap)))
        elif final_capture or new_total_cap >= auth_amt:
            hold["status"] = "CAPTURED"
            hold["remaining_hold_amount"] = money_str(ZERO)
            hold["released_amount"] = money_str(max(ZERO, quantize_money(auth_amt - new_total_cap)))
        else:
            hold["status"] = "PARTIALLY_CAPTURED"
            hold["remaining_hold_amount"] = money_str(max(ZERO, quantize_money(auth_amt - new_total_cap)))

        hold["events"].append(
            {
                "event": "LATE_CAPTURED" if is_late else ("CAPTURED" if final_capture else "PARTIAL_CAPTURE"),
                "at": datetime.now().isoformat(timespec="seconds"),
                "transaction_id": norm_tid,
                "amount": money_str(cap_amt),
                "date": capture_date.isoformat(),
                "note": note,
            }
        )
        _save_pending_store(paths, registry, acc.account_id, acc_dir, store)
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

        rem = quantize_money(hold.get("remaining_hold_amount") or ZERO)
        prev_rel = quantize_money(hold.get("released_amount") or ZERO)
        hold["released_amount"] = money_str(quantize_money(prev_rel + rem))
        hold["remaining_hold_amount"] = money_str(ZERO)
        # If partial captures already occurred (Scenario 014), closing remainder marks hold CAPTURED (settled);
        # if zero was captured (Scenario 015), marks hold VOIDED with zero posted expense.
        has_captures = quantize_money(hold.get("captured_amount") or ZERO) > ZERO
        hold["status"] = "CAPTURED" if has_captures else "VOIDED"
        hold["events"].append(
            {
                "event": "REMAINDER_RELEASED" if has_captures else "VOIDED",
                "at": datetime.now().isoformat(timespec="seconds"),
                "date": (void_date or date.today()).isoformat(),
                "released_amount": money_str(rem),
                "reason": reason,
            }
        )
        _save_pending_store(paths, registry, acc.account_id, acc_dir, store)
        return {"ok": True, "already_voided": False, "released_amount": money_str(rem), "hold": dict(hold)}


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

        rem = quantize_money(hold.get("remaining_hold_amount") or ZERO)
        prev_rel = quantize_money(hold.get("released_amount") or ZERO)
        hold["released_amount"] = money_str(quantize_money(prev_rel + rem))
        hold["remaining_hold_amount"] = money_str(ZERO)
        hold["status"] = "EXPIRED"
        hold["expired_on"] = (expired_on or date.today()).isoformat()
        hold["events"].append(
            {
                "event": "EXPIRED",
                "at": datetime.now().isoformat(timespec="seconds"),
                "date": hold["expired_on"],
                "released_amount": money_str(rem),
                "reason": reason,
            }
        )
        _save_pending_store(paths, registry, acc.account_id, acc_dir, store)
        return {"ok": True, "already_expired": False, "released_amount": money_str(rem), "hold": dict(hold)}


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
    amt = quantize_money(amount)
    if amt <= ZERO:
        raise ValueError(f"Failed attempt amount must be positive, got {amt}.")

    with ExecutionLock(paths.temporary_dir, owner_script="pending_events.py", wait_timeout=5.0):
        acc = registry.get_account(account_id)
        if acc is None:
            raise ValueError(f"Unknown account_id: {account_id}")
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
            "amount": money_str(amt),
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
    items: List[TransactionItem] = []
    total = ZERO
    captured_holds: List[Dict[str, Any]] = []
    for hid in hold_ids:
        acc = registry.get_account(account_id)
        if acc is None:
            raise ValueError(f"Unknown account_id: {account_id}")
        store = _load_pending_store(paths.account_folder(acc.relative_folder))
        hold = next((h for h in store["holds"] if h.get("hold_id") == hid), None)
        if hold is None:
            raise KeyError(f"Transit tap hold '{hid}' not found on account '{account_id}'.")
        amt = quantize_money(hold["authorized_amount"])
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
        total = quantize_money(total + amt)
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
    return {
        "ok": True,
        "transaction_id": normalize_tx_id(transaction_id),
        "total_amount": money_str(total),
        "items": items,
        "captured_holds": captured_holds,
    }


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
            rem = quantize_money(h.get("remaining_hold_amount") or ZERO)
            if rem > ZERO:
                active.append(dict(h))
                active_total = quantize_money(active_total + rem)

        posted = posted_balances.get(acc.account_id) if posted_balances else None
        avail_est = quantize_money(posted - active_total) if posted is not None else None
        by_account[acc.account_id] = {
            "account_id": acc.account_id,
            "display_name": acc.display_name,
            "currency": acc.currency.upper(),
            "active_hold_count": len(active),
            "active_hold_total": money_str(active_total),
            "active_holds": active,
            "all_holds": list(store.get("holds") or []),
            "failed_attempts": list(store.get("failed_attempts") or []),
            "posted_balance": money_str(posted) if posted is not None else None,
            "available_cash_estimate": money_str(avail_est) if avail_est is not None else None,
        }
    return {"ok": True, "by_account": by_account}


def verify_pending_authorizations(paths: ProjectPaths, registry: AccountRegistry) -> Dict[str, Any]:
    """Verify SHA-256 integrity of every per-account `.pending_authorizations.json` against Account Registry."""
    errors: List[str] = []
    verified = 0
    try:
        recorded_hashes = registry.get_pending_auth_hashes()
    except CanonicalIntegrityError as exc:
        return {"ok": False, "stores_verified": 0, "errors": [str(exc)]}

    seen_ids: set[str] = set()
    for acc in registry.list_accounts(include_closed=True):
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
        seen_ids.add(aid_up)
        actual_sha = sha256_file(fp)
        exp_sha = recorded_hashes.get(aid_up)
        if exp_sha and actual_sha != exp_sha:
            errors.append(
                f"Pending authorizations SHA-256 mismatch on '{paths.to_relative_posix(fp)}': "
                f"expected {exp_sha[:12]}, got {actual_sha[:12]}."
            )
        try:
            _load_pending_store(acc_dir)
            verified += 1
        except Exception as exc:
            errors.append(f"Unreadable pending authorizations store '{paths.to_relative_posix(fp)}': {exc}")
    return {"ok": len(errors) == 0, "stores_verified": verified, "errors": errors}
