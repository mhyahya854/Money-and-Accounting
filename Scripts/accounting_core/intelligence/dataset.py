"""Read-only canonical data loading, classification, and prospective owner configuration
for the ten Financial Intelligence features (`accounting_core/intelligence`).

Design guarantees:
- Canonical individual account Excel workbooks remain the sole financial authority.
- All monetary arithmetic uses exact `Decimal`; zero binary float drift.
- Strict currency isolation by default; never sums distinct currencies without explicit
  owner-supplied, dated FX rates.
- Historical transactions (< each ledger's Canonical Accounting Start Date) are kept
  explicitly separate from canonical analytics.
- Prospective owner configurations (savings goals, optional approved budgets, known future
  commitments, owner-supplied quotes, anomaly review statuses) live in
  `Master Records/intelligence_config.json` and NEVER mutate canonical ledgers.
"""

from __future__ import annotations

import json
import re
from dataclasses import dataclass, field
from datetime import date, datetime, timedelta
from decimal import Decimal, ROUND_HALF_UP
from pathlib import Path
from typing import Any, Dict, List, Optional, Sequence, Tuple

from ..constants import (
    CLOSED_OBLIGATION_STATUSES,
    IN_TRANSIT_TRANSACTION_TYPES,
    NON_SPENDABLE_ACCOUNT_TYPES,
    SCHEMA_VERSION,
    TRANSFER_TRANSACTION_TYPES,
    is_date_canonical,
)
from ..excel_engine import parse_canonical_workbook
from ..models import (
    AccountRecord,
    DueDateAmendmentRecord,
    ObligationRecord,
    SettlementPaymentRecord,
    TransactionRecord,
)
from ..money import ZERO, currency_minor_units, money_str, quantize_money
from ..numbering import normalize_tx_id
from ..paths import (
    ProjectPaths,
    atomic_write_json,
    discover_account_workbooks,
    format_unreadable_wb_error,
    is_symlink_or_junction,
)
from ..registry import AccountRegistry
from .fava_primitives import ONE_DAY, slice_entry_dates

D_ZERO = ZERO
D_HUNDRED = Decimal("100")

DEFAULT_ESSENTIAL_CATEGORIES = frozenset(
    {
        "Basic Needs",
        "Housing",
        "Health",
        "Education",
        "Transportation",
    }
)

DEFAULT_DISCRETIONARY_CATEGORIES = frozenset(
    {
        "Dining",
        "Entertainment",
        "Fitness",
        "Clothing",
        "Technology",
        "Subscriptions",
        "Personal Care",
        "Travel",
        "Gifts",
    }
)

INCOME_TRANSACTION_TYPES = frozenset(
    {
        "income_regular_allowance",
        "income_additional_allowance",
        "income_salary",
    }
)

LOAN_TRANSACTION_TYPES = frozenset(
    {
        "loan_lent",
        "loan_borrowed",
        "loan_repayment_received",
        "loan_repayment_paid",
    }
)

DEPOSIT_NON_EXPENSE_TYPES = frozenset(
    {
        "deposit_paid",
        "deposit_returned",
        "deposit_received",
    }
)

REIMBURSEMENT_SETTLEMENT_TYPES = frozenset(
    {
        "shared_payment_advance_received",
        "shared_payment_reimbursement",
        "shared_payment_repayment_paid",
    }
)

REFUND_TRANSACTION_TYPES = frozenset({"refund_full", "refund_partial"})
GIFT_RECEIVED_TYPES = frozenset({"gift_monetary_received", "gift_physical_received"})

SPENDING_TRANSACTION_TYPES = frozenset(
    {
        "purchase",
        "shared_payment_i_paid",
        "shared_payment_friend_paid",
        "shared_payment_treat",
        "gift_monetary_given",
        "gift_physical_given",
        "deposit_forfeited",
        "financial_charge",
        "subscription_individual",
        "subscription_shared",
        "other",
    }
)

RECEIVABLE_OBLIGATION_TYPES = frozenset(
    {
        "receivable_shared",
        "subscription_shared",
        "loan_receivable",
        "deposit_recoverable",
        "money_in_transit",
        "refund_pending",
        "recovery_claim",
        "chargeback_claim",
        "insurance_claim_receivable",
    }
)

PAYABLE_OBLIGATION_TYPES = frozenset(
    {
        "payable_shared",
        "loan_payable",
        "installment_payable",
        "advance_held",
        "deposit_repayable",
        "provisional_credit",
        "customer_prepayment",
    }
)

HELD_FUNDS_OBLIGATION_TYPES = frozenset(
    {"advance_held", "deposit_repayable", "provisional_credit", "customer_prepayment"}
)


def q2(value: Decimal | int | str, *, currency: Optional[str] = None) -> Decimal:
    return quantize_money(value, currency=currency)


def q2_fast(val: Any, *, currency: Optional[str] = None) -> Decimal:
    """Return `val` directly when already a finite Decimal matching the currency's scale, else `q2`."""
    exp = -currency_minor_units(currency)
    if isinstance(val, Decimal) and val.is_finite() and val.as_tuple().exponent == exp:
        return val
    return q2(val, currency=currency)


def q4(value: Decimal) -> Decimal:
    return value.quantize(Decimal("0.0001"), rounding=ROUND_HALF_UP)


def safe_div(num: Decimal, den: Decimal, *, scale: str = "0.0001") -> Optional[Decimal]:
    if den == D_ZERO:
        return None
    return (num / den).quantize(Decimal(scale), rounding=ROUND_HALF_UP)


def pct(part: Decimal, whole: Decimal) -> Optional[Decimal]:
    if whole == D_ZERO:
        return None
    return ((part * D_HUNDRED) / whole).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)


def median_decimal(values: Sequence[Decimal]) -> Optional[Decimal]:
    if not values:
        return None
    s = sorted(values)
    n = len(s)
    mid = n // 2
    if n % 2 == 1:
        return s[mid]
    return ((s[mid - 1] + s[mid]) / Decimal("2")).quantize(Decimal("0.0001"), rounding=ROUND_HALF_UP)


def percentile_decimal(values: Sequence[Decimal], p: Decimal) -> Optional[Decimal]:
    """Deterministic linear-interpolated percentile `p` in [0, 100] using exact Decimal."""
    if not values:
        return None
    s = sorted(values)
    if len(s) == 1:
        return s[0]
    rank = (p / D_HUNDRED) * Decimal(len(s) - 1)
    lo = int(rank)
    hi = min(lo + 1, len(s) - 1)
    frac = rank - Decimal(lo)
    val = s[lo] + (s[hi] - s[lo]) * frac
    return val.quantize(Decimal("0.0001"), rounding=ROUND_HALF_UP)


def mad_decimal(values: Sequence[Decimal]) -> Tuple[Optional[Decimal], Optional[Decimal]]:
    """Return `(median, MAD)` using exact Decimal."""
    med = median_decimal(values)
    if med is None:
        return None, None
    devs = [abs(v - med) for v in values]
    return med, median_decimal(devs)


def normalize_key(text: Optional[str]) -> str:
    if not text:
        return ""
    cleaned = re.sub(r"[^a-z0-9]+", "_", str(text).strip().lower()).strip("_")
    return cleaned


@dataclass(frozen=True, slots=True)
class TxEntry:
    """Read-only wrapper pairing a canonical TransactionRecord with its account & source workbook."""

    tx: TransactionRecord
    account: AccountRecord
    year: int
    workbook_rel: str

    @property
    def date(self) -> date:
        """Local transaction date (supports Fava `slice_entry_dates` binary search)."""
        return self.tx.local_date

    def source_ref(self) -> Dict[str, Any]:
        out: Dict[str, Any] = {
            "transaction_id": self.tx.transaction_id,
            "account_id": self.account.account_id,
            "account_display": self.account.display_name,
            "year": self.year,
            "income_cycle": self.tx.income_cycle,
            "local_date": self.tx.local_date.isoformat(),
            "local_time": self.tx.observed_time_iso(),
            "time_precision": self.tx.time_precision,
            "country": self.tx.country,
            "currency": self.tx.currency,
            "workbook_rel": self.workbook_rel,
            "html_proof_rel": self.tx.html_proof_relative_path,
        }
        if (
            self.tx.time_precision == "time_range"
            and self.tx.local_time_range_start is not None
            and self.tx.local_time_range_end is not None
        ):
            out["local_time_range_start"] = self.tx.local_time_range_start.strftime("%H:%M:%S")
            out["local_time_range_end"] = self.tx.local_time_range_end.strftime("%H:%M:%S")
        return out


@dataclass(slots=True)
class TxSpendingEffect:
    """Decomposed spending effect of a single transaction without double-counting."""

    gross_outflow: Decimal
    personal_net_spend: Decimal
    friend_share: Decimal
    refunded_amount: Decimal
    non_expenditure_amount: Decimal
    movement_class: str  # spending | income | transfer | loan | deposit | reimbursement | refund | gift_received | reversal
    is_essential: Optional[bool]
    is_financial_charge: bool
    excess_refund_amount: Decimal = D_ZERO
    fx_difference_amount: Optional[Decimal] = None


@dataclass
class IntelligenceDataset:
    """Read-only snapshot of canonical transactions, accounts, balances, travel & owner config."""

    project_root: Path
    as_of_date: date
    accounts: List[AccountRecord]
    accounts_by_id: Dict[str, AccountRecord]
    canonical_entries: List[TxEntry]
    historical_entries: List[TxEntry]
    account_balances: Dict[str, Optional[Decimal]]  # account_id -> latest canonical balance
    refunds_by_original_tx: Dict[str, List[TxEntry]]
    unlinked_refunds: List[TxEntry]
    config: Dict[str, Any]
    travel_timeline: Dict[str, Any]
    scan_errors: List[str] = field(default_factory=list)
    future_excluded_count: int = 0
    canonical_snapshot_date: Optional[date] = None
    canonical_start_date: Optional[date] = None
    _effect_cache: Dict[int, TxSpendingEffect] = field(default_factory=dict, repr=False, compare=False)
    _effect_cache_as_of: Optional[date] = field(default=None, repr=False, compare=False)

    def essential_categories(self) -> frozenset[str]:
        override = self.config.get("essential_categories")
        if isinstance(override, list) and override:
            return frozenset(str(x).strip() for x in override if str(x).strip())
        return DEFAULT_ESSENTIAL_CATEGORIES

    def filter_entries(
        self,
        *,
        income_cycle: Optional[str] = None,
        year: Optional[int] = None,
        start_date: Optional[date] = None,
        end_date: Optional[date] = None,
        account_id: Optional[str] = None,
        currency: Optional[str] = None,
        country: Optional[str] = None,
        include_historical: bool = False,
    ) -> List[TxEntry]:
        # Explicitly enforce dataset.as_of_date upper boundary and slice in O(log N) via Fava's slice_entry_dates
        effective_end = min(end_date, self.as_of_date) if end_date is not None else self.as_of_date
        effective_start = start_date
        if year is not None:
            yr_start = date(year, 1, 1)
            yr_end = date(year, 12, 31)
            effective_start = max(effective_start, yr_start) if effective_start is not None else yr_start
            effective_end = min(effective_end, yr_end)
        if effective_start is not None and effective_start > effective_end:
            return []

        end_excl = effective_end + ONE_DAY if effective_end < date.max else None
        canon_slice = slice_entry_dates(self.canonical_entries, effective_start, end_excl)
        if include_historical and self.historical_entries:
            hist_slice = slice_entry_dates(self.historical_entries, effective_start, end_excl)
            if hist_slice and canon_slice and hist_slice[-1].date > canon_slice[0].date:
                pool: Sequence[TxEntry] = sorted(
                    [*hist_slice, *canon_slice],
                    key=lambda e: (e.tx.local_date, e.tx.ordering_time_key(), e.tx.transaction_id, e.account.account_id),
                )
            else:
                pool = [*hist_slice, *canon_slice]
        else:
            pool = canon_slice

        if account_id is None and currency is None and country is None and income_cycle is None:
            return list(pool)

        ccy_up = currency.upper().strip() if currency else None
        ctry_lo = country.lower().strip() if country else None
        cyc_lo = income_cycle.strip().lower() if income_cycle else None
        out: List[TxEntry] = []
        for e in pool:
            tx = e.tx
            if account_id is not None and tx.account_id != account_id:
                continue
            if ccy_up is not None and tx.currency.upper() != ccy_up:
                continue
            if ctry_lo is not None and tx.country.strip().lower() != ctry_lo:
                continue
            if cyc_lo is not None and tx.income_cycle.strip().lower() != cyc_lo:
                continue
            out.append(e)
        return out

    def spending_effect(self, entry: TxEntry) -> TxSpendingEffect:
        if self._effect_cache_as_of != self.as_of_date:
            self._effect_cache.clear()
            self._effect_cache_as_of = self.as_of_date
        key = id(entry)
        cached = self._effect_cache.get(key)
        if cached is not None:
            return cached
        eff = classify_tx_spending(
            entry.tx,
            refunds_by_original_tx=self.refunds_by_original_tx,
            essential_cats=self.essential_categories(),
            as_of_date=self.as_of_date,
        )
        self._effect_cache[key] = eff
        return eff

    def balances_as_of(self, cutoff: date) -> Dict[str, Optional[Decimal]]:
        """Read-only point-in-time account balances strictly `<= cutoff` (zero future leakage)."""
        if cutoff >= self.as_of_date:
            return {
                acc.account_id: (q2(self.account_balances[acc.account_id]) if self.account_balances.get(acc.account_id) is not None else None)
                for acc in self.accounts
            }
        end_excl = cutoff + ONE_DAY if cutoff < date.max else None
        last_bal: Dict[str, Decimal] = {}
        first_future: Dict[str, Decimal] = {}
        for e in slice_entry_dates(self.canonical_entries, None, end_excl):
            last_bal[e.account.account_id] = q2(e.tx.balance_after)
        for e in slice_entry_dates(self.canonical_entries, end_excl, None):
            first_future.setdefault(e.account.account_id, q2(e.tx.balance_before))
        out: Dict[str, Optional[Decimal]] = {}
        for acc in self.accounts:
            aid = acc.account_id
            open_d = _parse_iso_date_opt(acc.actual_opening_date)
            if aid in last_bal:
                out[aid] = last_bal[aid]
            elif aid in first_future:
                out[aid] = first_future[aid] if (open_d is not None and open_d <= cutoff) else None
            else:
                raw_b = self.account_balances.get(aid)
                out[aid] = q2(raw_b) if (raw_b is not None and (open_d is None or open_d <= cutoff)) else None
        return out

    def currency_balance_snapshot(
        self,
        *,
        active_only: bool = True,
        as_of_date: Optional[date] = None,
    ) -> Dict[str, Dict[str, Any]]:
        """Read-only per-currency starting cash breakdown distinguishing Physical Cash and unknown balances.

        Never treats unknown/uninitialized account balances as confirmed zero (`0.00`).
        """
        eff_as_of = min(as_of_date, self.as_of_date) if as_of_date is not None else self.as_of_date
        bals = self.balances_as_of(eff_as_of)

        by_ccy: Dict[str, Dict[str, Any]] = {}
        for acc in self.accounts:
            open_d = _parse_iso_date_opt(acc.actual_opening_date)
            if open_d is not None and open_d > eff_as_of:
                continue
            if active_only:
                close_d = _parse_iso_date_opt(acc.closing_date)
                is_active_as_of = acc.status == "Active" or (acc.status == "Closed" and close_d is not None and eff_as_of < close_d)
                if not is_active_as_of:
                    continue
            aid = acc.account_id
            ccy = acc.currency.upper()
            bal = bals.get(aid)

            slot = by_ccy.setdefault(
                ccy,
                {
                    "total_verified_cash": D_ZERO,
                    "physical_cash_balance": D_ZERO,
                    "bank_and_ewallet_balance": D_ZERO,
                    "restricted_credit_balance": D_ZERO,
                    "credit_card_liability": D_ZERO,
                    "credit_card_credit_balance": D_ZERO,
                    "bank_overdraft_liability": D_ZERO,
                    "escrow_balance": D_ZERO,
                    "ownership_carve_out_total": D_ZERO,
                    "has_known_balance": False,
                    "has_known_physical_cash": False,
                    "has_known_bank_or_ewallet": False,
                    "has_known_restricted_credit": False,
                    "has_known_credit_card": False,
                    "has_known_escrow": False,
                    "known_accounts": [],
                    "restricted_credit_accounts": [],
                    "credit_card_accounts": [],
                    "escrow_accounts": [],
                    "overdraft_accounts": [],
                    "unknown_balance_accounts": [],
                },
            )
            acc_meta = {
                "account_id": aid,
                "display_name": acc.display_name,
                "account_type": acc.account_type,
                "status": acc.status,
            }
            if acc.account_type in NON_SPENDABLE_ACCOUNT_TYPES:
                # Restricted Credit (store credit / gift card), Credit Cards, and Escrow NEVER inflate spendable bank/cash!
                if acc.account_type == "Restricted Credit" and bal is not None:
                    slot["restricted_credit_balance"] = q2(slot["restricted_credit_balance"] + bal)
                    slot["has_known_restricted_credit"] = True
                    slot["restricted_credit_accounts"].append({**acc_meta, "balance": bal})
                elif acc.account_type == "Credit Card" and bal is not None:
                    slot["has_known_credit_card"] = True
                    if bal < D_ZERO:
                        slot["credit_card_liability"] = q2(slot["credit_card_liability"] + (-bal))
                    elif bal > D_ZERO:
                        slot["credit_card_credit_balance"] = q2(slot["credit_card_credit_balance"] + bal)
                    slot["credit_card_accounts"].append({**acc_meta, "balance": bal})
                elif acc.account_type == "Escrow" and bal is not None:
                    slot["escrow_balance"] = q2(slot["escrow_balance"] + bal)
                    slot["has_known_escrow"] = True
                    slot["escrow_accounts"].append({**acc_meta, "balance": bal})
                continue
            if bal is None:
                slot["unknown_balance_accounts"].append(acc_meta)
            else:
                if bal < D_ZERO and acc.account_type != "Physical Cash":
                    # Scenario 049: Bank overdraft tracked distinctly as liability instead of silently netting cash!
                    slot["bank_overdraft_liability"] = q2(slot["bank_overdraft_liability"] + (-bal))
                    slot["overdraft_accounts"].append({**acc_meta, "balance": bal})
                    slot["has_known_balance"] = True
                    slot["has_known_bank_or_ewallet"] = True
                    slot["known_accounts"].append({**acc_meta, "balance": bal})
                else:
                    slot["total_verified_cash"] = q2(slot["total_verified_cash"] + bal)
                    slot["has_known_balance"] = True
                    if acc.account_type == "Physical Cash":
                        slot["physical_cash_balance"] = q2(slot["physical_cash_balance"] + bal)
                        slot["has_known_physical_cash"] = True
                    else:
                        slot["bank_and_ewallet_balance"] = q2(slot["bank_and_ewallet_balance"] + bal)
                        slot["has_known_bank_or_ewallet"] = True
                    slot["known_accounts"].append({**acc_meta, "balance": bal})

        # Scenario 094: Apply effective-dated joint-account ownership carve-outs strictly <= eff_as_of
        for co in (self.config.get("ownership_carve_outs") or ()):
            if not isinstance(co, dict):
                continue
            co_eff = _parse_iso_date_opt(co.get("effective_date"))
            if co_eff is not None and co_eff > eff_as_of:
                continue
            co_ccy = str(co.get("currency") or "").strip().upper()
            if not co_ccy and co.get("account_id") and co["account_id"] in self.accounts_by_id:
                co_ccy = self.accounts_by_id[co["account_id"]].currency.upper()
            if co_ccy in by_ccy:
                try:
                    co_amt = q2(co.get("amount") or D_ZERO)
                except Exception:
                    co_amt = D_ZERO
                if co_amt > D_ZERO:
                    by_ccy[co_ccy]["ownership_carve_out_total"] = q2(
                        by_ccy[co_ccy]["ownership_carve_out_total"] + co_amt
                    )

        out: Dict[str, Dict[str, Any]] = {}
        for ccy, s in sorted(by_ccy.items()):
            tot_cash = s["total_verified_cash"] if s["has_known_balance"] else None
            carve = s["ownership_carve_out_total"]
            out[ccy] = {
                "total_verified_cash": tot_cash,
                "physical_cash_balance": s["physical_cash_balance"] if s["has_known_physical_cash"] else None,
                "bank_and_ewallet_balance": s["bank_and_ewallet_balance"] if s["has_known_bank_or_ewallet"] else None,
                "restricted_credit_balance": s["restricted_credit_balance"] if s["has_known_restricted_credit"] else None,
                "credit_card_liability": s["credit_card_liability"],
                "credit_card_credit_balance": s["credit_card_credit_balance"],
                "bank_overdraft_liability": s["bank_overdraft_liability"],
                "escrow_balance": s["escrow_balance"] if s["has_known_escrow"] else None,
                "ownership_carve_out_total": carve,
                "spendable_cash_after_carve_outs": (
                    max(D_ZERO, q2(tot_cash - carve)) if tot_cash is not None else None
                ),
                "balances_known": s["has_known_balance"],
                "all_active_balances_known": s["has_known_balance"] and len(s["unknown_balance_accounts"]) == 0,
                "known_accounts": s["known_accounts"],
                "restricted_credit_accounts": s["restricted_credit_accounts"],
                "credit_card_accounts": s["credit_card_accounts"],
                "escrow_accounts": s["escrow_accounts"],
                "overdraft_accounts": s["overdraft_accounts"],
                "unknown_balance_accounts": s["unknown_balance_accounts"],
            }
        return out

    def currency_cash_balances(self, *, active_only: bool = True) -> Dict[str, Decimal]:
        totals: Dict[str, Decimal] = {}
        for acc in self.accounts:
            if active_only and acc.status != "Active":
                continue
            if acc.account_type in NON_SPENDABLE_ACCOUNT_TYPES:
                continue
            bal = self.account_balances.get(acc.account_id)
            if bal is None or bal < D_ZERO:
                continue
            ccy = acc.currency.upper()
            totals[ccy] = q2(totals.get(ccy, D_ZERO) + bal)
        return totals

    def held_funds_by_currency(self, *, as_of_date: Optional[date] = None) -> Dict[str, Decimal]:
        """Funds currently held in owner accounts that belong to other people (NOT spendable!).

        Strictly read-only: evaluates obligations point-in-time via `evaluate_obligation_as_of()`
        without calling `ObligationRecord.refresh_status()` or mutating any record in memory.
        """
        eff_as_of = min(as_of_date, self.as_of_date) if as_of_date is not None else self.as_of_date
        entries = (
            self.canonical_entries
            if eff_as_of >= self.as_of_date
            else slice_entry_dates(self.canonical_entries, None, eff_as_of + ONE_DAY if eff_as_of < date.max else None)
        )
        held: Dict[str, Decimal] = {}
        for e in entries:
            for ob in e.tx.obligations:
                if ob.obligation_type not in HELD_FUNDS_OBLIGATION_TYPES:
                    continue
                _, rem, st, _ = evaluate_obligation_as_of(
                    ob, eff_as_of, self.as_of_date, snapshot_as_of=self.canonical_snapshot_date
                )
                if st not in CLOSED_OBLIGATION_STATUSES and rem > D_ZERO:
                    ccy = ob.currency.upper()
                    held[ccy] = q2(held.get(ccy, D_ZERO) + rem)
        # Scenario 094: Verified third-party ownership carve-outs in joint accounts are NOT spendable cash
        for co in (self.config.get("ownership_carve_outs") or ()):
            if not isinstance(co, dict):
                continue
            co_eff = _parse_iso_date_opt(co.get("effective_date"))
            if co_eff is not None and co_eff > eff_as_of:
                continue
            co_ccy = str(co.get("currency") or "").strip().upper()
            if not co_ccy and co.get("account_id") and co["account_id"] in self.accounts_by_id:
                co_ccy = self.accounts_by_id[co["account_id"]].currency.upper()
            if not co_ccy:
                continue
            try:
                co_amt = q2(co.get("amount") or D_ZERO)
            except Exception:
                co_amt = D_ZERO
            if co_amt > D_ZERO:
                held[co_ccy] = q2(held.get(co_ccy, D_ZERO) + co_amt)
        return held

    def spendable_cash_by_currency(self) -> Dict[str, Decimal]:
        cash = self.currency_cash_balances(active_only=True)
        held = self.held_funds_by_currency()
        out: Dict[str, Decimal] = {}
        for ccy in sorted(set(cash) | set(held)):
            out[ccy] = q2(cash.get(ccy, D_ZERO) - held.get(ccy, D_ZERO))
        return out


@dataclass(frozen=True, slots=True)
class ObligationPointInTimeState:
    """Immutable read-only point-in-time evaluation of a canonical `ObligationRecord`."""

    effective_as_of: date
    requested_as_of: date
    was_clamped: bool
    original_amount: Decimal
    settled_amount: Decimal
    forfeited_amount: Decimal
    written_off_amount: Decimal
    dated_forfeited_amount: Decimal
    dated_written_off_amount: Decimal
    legacy_undated_forfeited_amount: Decimal
    legacy_undated_written_off_amount: Decimal
    remaining_amount: Decimal
    status: str
    effective_due_date: Optional[str]
    recorded_due_date: Optional[str]
    due_status: str
    days_overdue: Optional[int]
    days_until_due: Optional[int]
    settlements: Tuple[SettlementPaymentRecord, ...]
    adjustments: Tuple[SettlementPaymentRecord, ...]
    due_date_history: Tuple[DueDateAmendmentRecord, ...]
    replayed_events: Tuple[Dict[str, Any], ...]
    has_legacy_undated_adjustments: bool
    has_historical_adjustment_uncertainty: bool
    has_historical_due_date_uncertainty: bool
    uncertainty_notes: Tuple[str, ...]
    capitalized_interest_amount: Decimal = D_ZERO
    non_cash_settled_amount: Decimal = D_ZERO
    overpayment_due_back: Decimal = D_ZERO
    effective_principal: Decimal = D_ZERO
    disputed_amount: Decimal = D_ZERO
    rejected_claim_personal_cost: bool = False


def evaluate_obligation_state_as_of(
    ob: ObligationRecord,
    as_of: date,
    dataset_as_of: date,
    *,
    approaching_days: int = 7,
    snapshot_as_of: Optional[date] = None,
) -> ObligationPointInTimeState:
    """Single shared read-only point-in-time obligation evaluator (zero mutation of `ob`).

    Clamps `as_of` to `dataset_as_of`, deduplicates replayed settlement/adjustment events,
    evaluates dated repayments, dated forfeitures/write-offs, and dated due-date amendments
    strictly `<= effective_as_of`, preserves legacy undated totals at the current snapshot
    without double-counting, and discloses historical uncertainty rather than fabricating
    dates or asserting unsupported historical overdue status.
    """
    eff_as_of = min(as_of, dataset_as_of)
    was_clamped = as_of > dataset_as_of
    snap_date = max(dataset_as_of, snapshot_as_of) if snapshot_as_of is not None else dataset_as_of
    orig = q2(ob.original_amount)

    if ob.obligation_type == "treat" or ob.status in ("TREAT", "NO REPAYMENT REQUIRED"):
        return ObligationPointInTimeState(
            effective_as_of=eff_as_of,
            requested_as_of=as_of,
            was_clamped=was_clamped,
            original_amount=orig,
            settled_amount=D_ZERO,
            forfeited_amount=D_ZERO,
            written_off_amount=D_ZERO,
            dated_forfeited_amount=D_ZERO,
            dated_written_off_amount=D_ZERO,
            legacy_undated_forfeited_amount=D_ZERO,
            legacy_undated_written_off_amount=D_ZERO,
            remaining_amount=D_ZERO,
            status="TREAT",
            effective_due_date=None,
            recorded_due_date=None,
            due_status="closed",
            days_overdue=None,
            days_until_due=None,
            settlements=(),
            adjustments=(),
            due_date_history=(),
            replayed_events=(),
            has_legacy_undated_adjustments=False,
            has_historical_adjustment_uncertainty=False,
            has_historical_due_date_uncertainty=False,
            uncertainty_notes=(),
        )

    is_historical_view = eff_as_of < snap_date
    if not is_historical_view:
        if ob.settlements:
            for s in ob.settlements:
                sd = _parse_iso_date_opt(s.local_date)
                if sd is not None and sd > eff_as_of:
                    is_historical_view = True
                    break
        if not is_historical_view and ob.adjustments:
            for a in ob.adjustments:
                ad = _parse_iso_date_opt(a.local_date)
                if ad is not None and ad > eff_as_of:
                    is_historical_view = True
                    break
        if not is_historical_view and ob.due_date_history:
            for dh in ob.due_date_history:
                if dh.effective_date is not None:
                    ed = _parse_iso_date_opt(dh.effective_date)
                    if ed is not None and ed > eff_as_of:
                        is_historical_view = True
                        break

    replayed: Optional[List[Dict[str, Any]]] = None
    notes: Optional[List[str]] = None
    has_undated_event = False

    # 1. Deduplicated settlements strictly <= eff_as_of (single path for dated and undated rows)
    settled_sum = D_ZERO
    active_settlements: Optional[List[SettlementPaymentRecord]] = None
    if ob.settlements:
        seen_settle: Dict[str, Decimal] = {}
        for s in ob.settlements:
            s_date = _parse_iso_date_opt(s.local_date)
            s_amt = q2(s.amount)
            if s_date is None:
                has_undated_event = True
                if notes is None:
                    notes = []
                notes.append(
                    f"Settlement event (Tx {s.settlement_tx_id or '?'}, {money_str(s_amt)} {ob.currency}) lacks a valid local_date."
                )
                if is_historical_view:
                    continue
            elif s_date > eff_as_of:
                continue
            tid = str(s.settlement_tx_id or "").strip()
            if tid:
                k = normalize_tx_id(tid)
                if k in seen_settle:
                    if replayed is None:
                        replayed = []
                    replayed.append(
                        {
                            "event_type": "settlement",
                            "settlement_tx_id": s.settlement_tx_id,
                            "local_date": s.local_date,
                            "amount": money_str(s_amt),
                            "conflicting_amount": s_amt != seen_settle[k],
                            "reason": f"Replayed settlement event for Tx {s.settlement_tx_id} ignored to prevent double-counting.",
                        }
                    )
                    continue
                seen_settle[k] = s_amt
            settled_sum += s_amt
            if active_settlements is None:
                active_settlements = []
            active_settlements.append(s)
    settled = q2(settled_sum)

    # 2. Deduplicated dated forfeiture/write-off adjustments vs legacy undated totals
    raw_all_dated_forf = D_ZERO
    raw_all_dated_woff = D_ZERO
    dated_forf_as_of = D_ZERO
    dated_woff_as_of = D_ZERO
    dated_cap_int = D_ZERO
    dated_non_cash = D_ZERO
    has_active_revision = False
    active_adjustments: Optional[List[SettlementPaymentRecord]] = None
    if ob.adjustments:
        seen_adj_as_of: Dict[Tuple[str, str], Decimal] = {}
        for a in ob.adjustments:
            ev_type = a.event_type
            a_amt = q2(a.amount)
            a_date = _parse_iso_date_opt(a.local_date)
            if a_date is None:
                has_undated_event = True
                if notes is None:
                    notes = []
                notes.append(
                    f"Adjustment event ({ev_type}, Tx {a.settlement_tx_id or '?'}, {money_str(a_amt)} {ob.currency}) lacks a valid local_date."
                )
                continue
            if ev_type == "forfeiture":
                raw_all_dated_forf += a_amt
            elif ev_type == "write_off":
                raw_all_dated_woff += a_amt

            if a_date > eff_as_of:
                continue
            tid = str(a.settlement_tx_id or "").strip()
            a_key = (normalize_tx_id(tid), ev_type) if tid else None
            if a_key is not None:
                if a_key in seen_adj_as_of:
                    if replayed is None:
                        replayed = []
                    replayed.append(
                        {
                            "event_type": ev_type,
                            "settlement_tx_id": a.settlement_tx_id,
                            "local_date": a.local_date,
                            "amount": money_str(a_amt),
                            "conflicting_amount": a_amt != seen_adj_as_of[a_key],
                            "reason": f"Replayed {ev_type} event for Tx {a.settlement_tx_id} ignored to prevent double-counting.",
                        }
                    )
                    continue
                seen_adj_as_of[a_key] = a_amt
            if ev_type == "forfeiture":
                dated_forf_as_of += a_amt
            elif ev_type == "write_off":
                dated_woff_as_of += a_amt
            elif ev_type == "reversal":
                settled = max(D_ZERO, q2(settled - a_amt))
            elif ev_type == "capitalized_interest":
                dated_cap_int = q2(dated_cap_int + a_amt)
            elif ev_type in ("novation", "offset", "direct_third_party", "deposit_applied"):
                dated_non_cash = q2(dated_non_cash + a_amt)
            elif ev_type == "revision":
                has_active_revision = True
            if active_adjustments is None:
                active_adjustments = []
            active_adjustments.append(a)

    raw_all_dated_forf = q2(raw_all_dated_forf)
    raw_all_dated_woff = q2(raw_all_dated_woff)
    dated_forf_as_of = q2(dated_forf_as_of)
    dated_woff_as_of = q2(dated_woff_as_of)

    raw_forf = q2(ob.forfeited_amount)
    raw_woff = q2(ob.written_off_amount)
    # Subtract raw (un-deduplicated) valid dated adjustment totals so replayed duplicate
    # sub-rows are never misclassified as legacy undated adjustments.
    legacy_forf = max(D_ZERO, q2(raw_forf - raw_all_dated_forf))
    legacy_woff = max(D_ZERO, q2(raw_woff - raw_all_dated_woff))
    has_legacy_undated = legacy_forf > D_ZERO or legacy_woff > D_ZERO

    if not is_historical_view:
        eff_forf = q2(dated_forf_as_of + legacy_forf)
        eff_woff = q2(dated_woff_as_of + legacy_woff)
        has_hist_adj_unc = has_undated_event
        if has_legacy_undated:
            if notes is None:
                notes = []
            notes.append(
                f"Legacy undated adjustment total preserved at current snapshot "
                f"(forfeited={money_str(legacy_forf)}, written_off={money_str(legacy_woff)} {ob.currency}); "
                "historical effective date cannot be verified."
            )
    else:
        eff_forf = dated_forf_as_of
        eff_woff = dated_woff_as_of
        has_hist_adj_unc = has_legacy_undated or has_undated_event
        if has_legacy_undated:
            if notes is None:
                notes = []
            notes.append(
                f"Legacy undated adjustment total (forfeited={money_str(legacy_forf)}, "
                f"written_off={money_str(legacy_woff)} {ob.currency}) lacks a verified effective date "
                f"and is excluded from historical balance as of {eff_as_of.isoformat()}."
            )

    base_orig = (
        q2(ob.revised_original_amount)
        if (ob.revised_original_amount is not None and (has_active_revision or not is_historical_view))
        else orig
    )
    eff_principal = q2(base_orig + dated_cap_int)
    overpay = max(D_ZERO, q2(settled + dated_non_cash - eff_principal))
    remaining = max(D_ZERO, q2(eff_principal - settled - dated_non_cash - eff_forf - eff_woff))
    has_novation = bool(active_adjustments and any(a.event_type == "novation" for a in active_adjustments))
    if overpay > D_ZERO:
        st = "OVERPAID"
    elif has_novation and remaining == D_ZERO:
        st = "NOVATED"
    elif eff_forf > D_ZERO and eff_woff > D_ZERO and remaining == D_ZERO:
        st = "FORFEITED / WRITTEN OFF"
    elif eff_forf > D_ZERO and remaining == D_ZERO:
        st = "FORFEITED"
    elif eff_woff > D_ZERO and remaining == D_ZERO:
        st = "WRITTEN OFF"
    elif remaining == D_ZERO:
        st = "RESOLVED"
    elif settled > D_ZERO or dated_non_cash > D_ZERO or eff_forf > D_ZERO or eff_woff > D_ZERO:
        st = "PARTIALLY RESOLVED"
    elif ob.disputed_amount > D_ZERO and not is_historical_view:
        st = "DISPUTED"
    elif active_adjustments and any(a.event_type == "denial" for a in active_adjustments):
        st = "DENIED"
    else:
        st = "UNRESOLVED"

    # 3. Point-in-time due date & due-date amendment resolution (never assert unsupported historical overdue!)
    is_closed = st in CLOSED_OBLIGATION_STATUSES
    history_as_of: Optional[List[DueDateAmendmentRecord]] = None
    eff_due: Optional[str] = None
    has_hist_due_unc = False

    if ob.due_date_history:
        legacy_base: Optional[DueDateAmendmentRecord] = None
        has_dated_due = False
        latest_ed: Optional[date] = None
        latest_dated_due: Optional[str] = None
        for dh in ob.due_date_history:
            if dh.effective_date is None:
                legacy_base = dh
                if history_as_of is None:
                    history_as_of = []
                history_as_of.append(dh)
                continue
            ed = _parse_iso_date_opt(dh.effective_date)
            if ed is not None and ed <= eff_as_of:
                if history_as_of is None:
                    history_as_of = []
                history_as_of.append(dh)
                if latest_ed is None or ed >= latest_ed:
                    latest_ed = ed
                    has_dated_due = True
                    latest_dated_due = dh.due_date
        if history_as_of and len(history_as_of) > 1:
            history_as_of.sort(key=lambda d: (d.effective_date is not None, d.effective_date or ""))
        if has_dated_due:
            eff_due = latest_dated_due
        elif legacy_base is not None and legacy_base.due_date is not None:
            if not is_historical_view:
                eff_due = legacy_base.due_date
            elif not is_closed:
                has_hist_due_unc = True
                if notes is None:
                    notes = []
                notes.append(
                    f"Prior due date {legacy_base.due_date} lacks a verified agreement date; "
                    f"historical overdue status as of {eff_as_of.isoformat()} is not asserted without support."
                )
    elif ob.due_date:
        if not is_historical_view:
            eff_due = ob.due_date
        elif not is_closed:
            has_hist_due_unc = True
            if notes is None:
                notes = []
            notes.append(
                f"Recorded due date {ob.due_date} lacks an agreement/amendment date; "
                f"historical overdue status as of {eff_as_of.isoformat()} is not asserted without support."
            )

    days_overdue: Optional[int] = None
    days_until_due: Optional[int] = None
    if is_closed:
        due_status = "closed"
    elif has_hist_due_unc:
        due_status = "due_date_unverified_historically"
    elif not eff_due:
        due_status = "due_date_unknown"
    else:
        due_d = date.fromisoformat(eff_due)
        delta = (due_d - eff_as_of).days
        if delta < 0:
            due_status = "overdue"
            days_overdue = abs(delta)
        elif delta == 0:
            due_status = "due_today"
            days_until_due = 0
        elif delta <= approaching_days:
            due_status = "approaching_due"
            days_until_due = delta
        else:
            due_status = "scheduled"
            days_until_due = delta

    return ObligationPointInTimeState(
        effective_as_of=eff_as_of,
        requested_as_of=as_of,
        was_clamped=was_clamped,
        original_amount=orig,
        settled_amount=settled,
        forfeited_amount=eff_forf,
        written_off_amount=eff_woff,
        dated_forfeited_amount=dated_forf_as_of,
        dated_written_off_amount=dated_woff_as_of,
        legacy_undated_forfeited_amount=legacy_forf,
        legacy_undated_written_off_amount=legacy_woff,
        remaining_amount=remaining,
        status=st,
        effective_due_date=eff_due,
        recorded_due_date=ob.due_date,
        due_status=due_status,
        days_overdue=days_overdue,
        days_until_due=days_until_due,
        settlements=tuple(active_settlements) if active_settlements else (),
        adjustments=tuple(active_adjustments) if active_adjustments else (),
        due_date_history=tuple(history_as_of) if history_as_of else (),
        replayed_events=tuple(replayed) if replayed else (),
        has_legacy_undated_adjustments=has_legacy_undated,
        has_historical_adjustment_uncertainty=has_hist_adj_unc,
        has_historical_due_date_uncertainty=has_hist_due_unc,
        uncertainty_notes=tuple(notes) if notes else (),
        capitalized_interest_amount=dated_cap_int,
        non_cash_settled_amount=dated_non_cash,
        overpayment_due_back=overpay,
        effective_principal=eff_principal,
        disputed_amount=q2(ob.disputed_amount) if not is_historical_view else D_ZERO,
        rejected_claim_personal_cost=bool(ob.rejected_claim_personal_cost),
    )


def evaluate_obligation_as_of(
    ob: ObligationRecord,
    as_of: date,
    dataset_as_of: date,
    *,
    snapshot_as_of: Optional[date] = None,
) -> Tuple[Decimal, Decimal, str, bool]:
    """Read-only point-in-time obligation state as of `as_of` WITHOUT mutating `ob`.

    Returns `(settled_amount, remaining_amount, status, has_undated_writeoff_or_forfeiture_limitation)`.
    Delegates to `evaluate_obligation_state_as_of()` as the single source of truth.
    """
    st = evaluate_obligation_state_as_of(ob, as_of, dataset_as_of, snapshot_as_of=snapshot_as_of)
    return st.settled_amount, st.remaining_amount, st.status, st.has_historical_adjustment_uncertainty


def _refund_applies_to_purchase_leg(tx: TransactionRecord, rtx: TransactionRecord) -> bool:
    """Scope linked refunds/reversals to the matching leg of a multi-leg (e.g. split-tender) purchase."""
    if tx.event_leg_count is None or tx.event_leg_count <= 1:
        return True
    if rtx.account_id == tx.account_id:
        return True
    sibling_accs = sorted(set(tx.event_account_ids or ()))
    if rtx.account_id in sibling_accs:
        return False
    return (not sibling_accs) or (tx.account_id == sibling_accs[0])


def classify_tx_spending(
    tx: TransactionRecord,
    *,
    refunds_by_original_tx: Optional[Dict[str, List[TxEntry]]] = None,
    essential_cats: frozenset[str] = DEFAULT_ESSENTIAL_CATEGORIES,
    as_of_date: Optional[date] = None,
) -> TxSpendingEffect:
    """Deterministically classify a transaction's gross cash outflow vs actual personal spending."""
    tt = tx.transaction_type
    tx_ccy = tx.currency.upper()
    amt = q2(tx.verified_total, currency=tx_ccy)
    is_fin_charge = tt == "financial_charge" or tx.primary_category == "Financial Charges"

    if tt in TRANSFER_TRANSACTION_TYPES:
        # Transfer principal is NEVER income or expenditure; however, separately evidenced
        # `Financial Charges` fee line items on an outgoing multi-leg/transfer posting ARE expenses.
        if tx.flow_direction == "outgoing" and tx.items:
            fee_amt = q2(
                sum(
                    (q2(it.final_price, currency=tx_ccy) for it in tx.items if (it.category or "").strip() == "Financial Charges"),
                    D_ZERO,
                ),
                currency=tx_ccy,
            )
            if fee_amt > D_ZERO:
                principal_amt = max(D_ZERO, q2(amt - fee_amt, currency=tx_ccy))
                return TxSpendingEffect(
                    gross_outflow=fee_amt,
                    personal_net_spend=fee_amt,
                    friend_share=D_ZERO,
                    refunded_amount=D_ZERO,
                    non_expenditure_amount=principal_amt,
                    movement_class="spending",
                    is_essential=False,
                    is_financial_charge=True,
                )
        return TxSpendingEffect(D_ZERO, D_ZERO, D_ZERO, D_ZERO, amt, "transfer", None, False)
    if tt in IN_TRANSIT_TRANSACTION_TYPES:
        return TxSpendingEffect(D_ZERO, D_ZERO, D_ZERO, D_ZERO, amt, "in_transit", None, False)
    if tt in INCOME_TRANSACTION_TYPES:
        # Scenario 087: Freelance/platform payout with withheld Financial Charges fee (component_type="deduction")
        if tx.items:
            fee_amt = q2(
                sum(
                    (
                        q2(it.final_price, currency=tx_ccy)
                        for it in tx.items
                        if (it.category or "").strip() == "Financial Charges"
                        and (it.component_type or "").strip().lower() == "deduction"
                    ),
                    D_ZERO,
                ),
                currency=tx_ccy,
            )
            if fee_amt > D_ZERO:
                return TxSpendingEffect(
                    gross_outflow=D_ZERO,
                    personal_net_spend=fee_amt,
                    friend_share=D_ZERO,
                    refunded_amount=D_ZERO,
                    non_expenditure_amount=amt,
                    movement_class="spending",
                    is_essential=False,
                    is_financial_charge=True,
                )
        return TxSpendingEffect(D_ZERO, D_ZERO, D_ZERO, D_ZERO, amt, "income", None, False)
    if tt == "income_reversal":
        # Scenario 083 / 088: Payroll or cashback clawback reduces income, never inflates personal spending
        return TxSpendingEffect(D_ZERO, D_ZERO, D_ZERO, D_ZERO, amt, "income_reversal", None, False)
    if tt == "cashback_reward":
        return TxSpendingEffect(D_ZERO, D_ZERO, D_ZERO, D_ZERO, amt, "cashback_reward", None, False)
    if tt == "cash_reconciliation":
        return TxSpendingEffect(D_ZERO, D_ZERO, D_ZERO, D_ZERO, amt, "cash_reconciliation", None, False)
    if tt == "opening_obligation":
        return TxSpendingEffect(D_ZERO, D_ZERO, D_ZERO, D_ZERO, amt, "opening_obligation", None, False)
    if tt == "obligation_adjustment":
        # Scenario 057 (security deposit applied to final rent) or 085 (rejected claim personal cost)
        if tx.items:
            realized_amt = q2(
                sum(
                    (
                        q2(it.final_price, currency=tx_ccy)
                        for it in tx.items
                        if (it.component_type or "").strip().lower() in ("deposit_applied", "rejected_reimbursement")
                    ),
                    D_ZERO,
                ),
                currency=tx_ccy,
            )
            if realized_amt > D_ZERO:
                is_ess_adj = any(
                    (it.category or "").strip() in essential_cats
                    for it in tx.items
                    if (it.component_type or "").strip().lower() in ("deposit_applied", "rejected_reimbursement")
                )
                return TxSpendingEffect(
                    gross_outflow=D_ZERO,
                    personal_net_spend=realized_amt,
                    friend_share=D_ZERO,
                    refunded_amount=D_ZERO,
                    non_expenditure_amount=max(D_ZERO, q2(amt - realized_amt, currency=tx_ccy)),
                    movement_class="spending",
                    is_essential=is_ess_adj,
                    is_financial_charge=False,
                )
        return TxSpendingEffect(D_ZERO, D_ZERO, D_ZERO, D_ZERO, amt, "obligation_adjustment", None, False)
    if tt in LOAN_TRANSACTION_TYPES:
        # Scenarios 051, 052, 060: Loan disbursement origination fee (deduction) or repayment interest/late fees count as spending
        if tx.items:
            fee_amt = q2(
                sum(
                    (q2(it.final_price, currency=tx_ccy) for it in tx.items if (it.category or "").strip() == "Financial Charges"),
                    D_ZERO,
                ),
                currency=tx_ccy,
            )
            if fee_amt > D_ZERO:
                gross_fee = fee_amt if tx.flow_direction == "outgoing" else D_ZERO
                non_exp = max(D_ZERO, q2(amt - gross_fee, currency=tx_ccy))
                return TxSpendingEffect(
                    gross_outflow=gross_fee,
                    personal_net_spend=fee_amt,
                    friend_share=D_ZERO,
                    refunded_amount=D_ZERO,
                    non_expenditure_amount=non_exp,
                    movement_class="spending",
                    is_essential=False,
                    is_financial_charge=True,
                )
        return TxSpendingEffect(D_ZERO, D_ZERO, D_ZERO, D_ZERO, amt, "loan", None, False)
    if tt in DEPOSIT_NON_EXPENSE_TYPES:
        return TxSpendingEffect(D_ZERO, D_ZERO, D_ZERO, D_ZERO, amt, "deposit", None, False)
    if tt in REIMBURSEMENT_SETTLEMENT_TYPES:
        return TxSpendingEffect(D_ZERO, D_ZERO, D_ZERO, D_ZERO, amt, "reimbursement", None, False)
    if tt == "payment_reversal":
        # Reversing a bounced cheque or withdrawing a provisional chargeback credit is not spending
        return TxSpendingEffect(D_ZERO, D_ZERO, D_ZERO, D_ZERO, amt, "reversal", None, False)
    if tt == "refund_pending":
        return TxSpendingEffect(D_ZERO, D_ZERO, D_ZERO, D_ZERO, amt, "pending_refund", None, False)
    if tt in REFUND_TRANSACTION_TYPES:
        return TxSpendingEffect(
            D_ZERO,
            D_ZERO,
            D_ZERO,
            amt,
            amt,
            "refund",
            None,
            False,
            fx_difference_amount=tx.fx_difference_amount,
        )
    if tt in GIFT_RECEIVED_TYPES:
        return TxSpendingEffect(D_ZERO, D_ZERO, D_ZERO, D_ZERO, amt, "gift_received", None, False)

    # Compute net linked refunds (subtracting linked payment_reversals such as withdrawn provisional
    # chargeback credits: Scenario 027/028) occurring on or before as_of_date
    linked_refund = D_ZERO
    fx_diff_accum: Optional[Decimal] = None
    norm_this_id = normalize_tx_id(tx.transaction_id)
    if refunds_by_original_tx:
        for ref_entry in refunds_by_original_tx.get(tx.transaction_id, ()):
            if as_of_date is not None and ref_entry.tx.local_date > as_of_date:
                continue
            rtx = ref_entry.tx
            if not _refund_applies_to_purchase_leg(tx, rtx):
                continue
            if rtx.transaction_type == "payment_reversal":
                if rtx.currency.upper() == tx.currency.upper():
                    linked_refund = q2(linked_refund - q2(rtx.verified_total))
                continue
            if rtx.currency.upper() == tx.currency.upper():
                if rtx.refund_allocations:
                    alloc_amt = q2(
                        sum(
                            (
                                q2(a["amount"])
                                for a in rtx.refund_allocations
                                if normalize_tx_id(str(a.get("tx_id") or "")) == norm_this_id
                            ),
                            D_ZERO,
                        )
                    )
                    linked_refund = q2(linked_refund + alloc_amt)
                elif rtx.shared_split_details and rtx.shared_split_details.get("owner_refund_share") is not None:
                    # Scenario 069: Shared item refunded after repayment -> only owner's portion offsets owner's spend
                    linked_refund = q2(linked_refund + q2(rtx.shared_split_details["owner_refund_share"]))
                else:
                    # Also subtract any payable_shared obligations created on the refund (owed back to participants: 069)
                    reopened_for_others = q2(
                        sum(
                            (
                                q2(o.original_amount)
                                for o in rtx.obligations
                                if o.obligation_type == "payable_shared" and o.currency.upper() == tx.currency.upper()
                            ),
                            D_ZERO,
                        )
                    )
                    linked_refund = q2(linked_refund + max(D_ZERO, q2(q2(rtx.verified_total) - reopened_for_others)))
                if rtx.fx_difference_amount is not None:
                    fx_diff_accum = q2((fx_diff_accum or D_ZERO) + q2(rtx.fx_difference_amount))
            elif (
                rtx.purchase_currency
                and rtx.purchase_currency.upper() == tx.currency.upper()
                and rtx.purchase_amount is not None
            ):
                # Cross-currency refund whose merchant/original currency matches the purchase currency (021/022)
                linked_refund = q2(linked_refund + q2(rtx.purchase_amount))
                if rtx.fx_difference_amount is not None:
                    fx_diff_accum = q2((fx_diff_accum or D_ZERO) + q2(rtx.fx_difference_amount))
    linked_refund = max(D_ZERO, linked_refund)

    # Friend's share fronted by owner (receivable_shared / subscription_shared) is NOT personal consumption.
    # Also capture explicit "Shared Payments" item rows (handles advance-funded shared subscriptions where
    # participant shares settle a prior advance_held obligation rather than creating a new receivable).
    friend_share = D_ZERO
    rejected_personal_restore = D_ZERO
    for ob in tx.obligations:
        if ob.obligation_type in ("receivable_shared", "subscription_shared") and ob.currency.upper() == tx_ccy:
            friend_share = q2(friend_share + q2(ob.original_amount, currency=tx_ccy), currency=tx_ccy)
            if ob.rejected_claim_personal_cost and ob.written_off_amount > D_ZERO:
                # Scenario 085: Employer rejected part of an expense claim -> restore rejected portion to personal cost
                rejected_personal_restore = q2(rejected_personal_restore + q2(ob.written_off_amount, currency=tx_ccy), currency=tx_ccy)
    if tt in ("shared_payment_i_paid", "subscription_shared") and tx.items:
        shared_item_share = q2(
            sum(
                (q2(it.final_price, currency=tx_ccy) for it in tx.items if (it.category or "").strip() == "Shared Payments"),
                D_ZERO,
            ),
            currency=tx_ccy,
        )
        friend_share = min(amt, max(friend_share, shared_item_share))
    if rejected_personal_restore > D_ZERO:
        friend_share = max(D_ZERO, q2(friend_share - rejected_personal_restore, currency=tx_ccy))

    is_ess = tx.primary_category in essential_cats if not is_fin_charge else False

    if tt == "shared_payment_friend_paid":
        # Non-monetary on purchase date: owner did not spend cash yet, but incurred personal share
        payable_share = q2(
            sum(
                (
                    q2(ob.original_amount, currency=tx_ccy)
                    for ob in tx.obligations
                    if ob.obligation_type == "payable_shared" and ob.currency.upper() == tx_ccy
                ),
                D_ZERO,
            ),
            currency=tx_ccy,
        )
        base_personal = payable_share if payable_share > D_ZERO else amt
        net = max(D_ZERO, q2(base_personal - linked_refund, currency=tx_ccy))
        return TxSpendingEffect(D_ZERO, net, D_ZERO, linked_refund, D_ZERO, "spending", is_ess, is_fin_charge)

    # A multi-payer receipt can leave the ledger owner owing another participant after
    # their own account has already paid its share. That open payable is personal spend.
    shared_payable = D_ZERO
    if tt == "shared_payment_i_paid":
        shared_payable = q2(
            sum(
                (
                    q2(ob.original_amount, currency=tx_ccy)
                    for ob in tx.obligations
                    if ob.obligation_type == "payable_shared" and ob.currency.upper() == tx_ccy
                ),
                D_ZERO,
            ),
            currency=tx_ccy,
        )

    if tt == "deposit_forfeited":
        # Realized loss of previously paid deposit (no new cash outflow today)
        net = max(D_ZERO, q2(amt - linked_refund, currency=tx_ccy))
        return TxSpendingEffect(D_ZERO, net, D_ZERO, linked_refund, D_ZERO, "spending", False, False)

    # Refundable security deposit bundled inside a single debit (e.g. rent + refundable deposit)
    # is a recoverable asset tracked via `deposit_recoverable`, NOT personal expenditure.
    recoverable_deposit_share = D_ZERO
    for ob in tx.obligations:
        if ob.obligation_type == "deposit_recoverable" and ob.currency.upper() == tx_ccy:
            recoverable_deposit_share = q2(recoverable_deposit_share + q2(ob.original_amount, currency=tx_ccy), currency=tx_ccy)
    if tx.items:
        dep_item_share = q2(
            sum(
                (
                    q2(it.final_price, currency=tx_ccy)
                    for it in tx.items
                    if (it.category or "").strip() == "Refundable Deposits"
                    and (it.subcategory or "").strip() == "Deposit Paid"
                ),
                D_ZERO,
            ),
            currency=tx_ccy,
        )
        recoverable_deposit_share = min(amt, max(recoverable_deposit_share, dep_item_share))

    # Standard outgoing spending (purchase, shared_payment_i_paid, subscription_*, treat, gifts given, financial_charge)
    # Also recognize realized non-monetary financial charges (e.g. intermediary fee retained out of a rejected remittance: 033)
    if tt == "financial_charge" and tx.flow_direction == "non_monetary":
        base_spendable = amt
        applied_ref = min(base_spendable, linked_refund)
        excess_ref = max(D_ZERO, q2(linked_refund - base_spendable, currency=tx_ccy))
        net = q2(base_spendable - applied_ref, currency=tx_ccy)
        return TxSpendingEffect(
            gross_outflow=D_ZERO,
            personal_net_spend=net,
            friend_share=D_ZERO,
            refunded_amount=applied_ref,
            non_expenditure_amount=D_ZERO,
            movement_class="spending",
            is_essential=False,
            is_financial_charge=True,
            excess_refund_amount=excess_ref,
            fx_difference_amount=fx_diff_accum,
        )

    # Scenario 047 (BNPL): financed_principal counts toward personal spending ONCE on purchase date
    financed_principal = D_ZERO
    if tx.items:
        financed_principal = q2(
            sum(
                (
                    q2(it.final_price, currency=tx_ccy)
                    for it in tx.items
                    if (it.component_type or "").strip().lower() == "financed_principal"
                ),
                D_ZERO,
            ),
            currency=tx_ccy,
        )
    gross = amt if tx.flow_direction == "outgoing" else D_ZERO
    base_spendable = max(
        D_ZERO,
        q2(gross + financed_principal + shared_payable - friend_share - recoverable_deposit_share, currency=tx_ccy),
    )
    applied_ref = min(base_spendable, linked_refund)
    excess_ref = max(D_ZERO, q2(linked_refund - base_spendable, currency=tx_ccy))
    net = q2(base_spendable - applied_ref, currency=tx_ccy)
    if recoverable_deposit_share > D_ZERO and net == D_ZERO and friend_share == D_ZERO and applied_ref == D_ZERO:
        return TxSpendingEffect(
            gross_outflow=D_ZERO,
            personal_net_spend=D_ZERO,
            friend_share=D_ZERO,
            refunded_amount=D_ZERO,
            non_expenditure_amount=recoverable_deposit_share,
            movement_class="deposit",
            is_essential=None,
            is_financial_charge=False,
        )
    return TxSpendingEffect(
        gross_outflow=gross,
        personal_net_spend=net,
        friend_share=friend_share,
        refunded_amount=applied_ref,
        non_expenditure_amount=recoverable_deposit_share,
        movement_class="spending",
        is_essential=is_ess,
        is_financial_charge=is_fin_charge,
        excess_refund_amount=excess_ref,
        fx_difference_amount=fx_diff_accum,
    )


def intelligence_config_path(paths: ProjectPaths) -> Path:
    """Prospective owner configuration path inside git-ignored Master Records/."""
    return paths.master_records_dir / "intelligence_config.json"


def default_intelligence_config() -> Dict[str, Any]:
    return {
        "schema_version": SCHEMA_VERSION,
        "savings_goals": [],
        "approved_budgets": {},
        "future_commitments": [],
        "product_quotes": [],
        "fx_rates": {},
        "anomaly_reviews": {},
        "essential_categories": [],
        "travel_trips": [],
        "ownership_carve_outs": [],
    }


def load_intelligence_config(paths: ProjectPaths) -> Dict[str, Any]:
    cfg_path = intelligence_config_path(paths)
    base = default_intelligence_config()
    if is_symlink_or_junction(cfg_path) or is_symlink_or_junction(cfg_path.parent):
        raise ValueError(f"Refusing to read intelligence config symlink/junction at {cfg_path}.")
    if not cfg_path.exists():
        return base
    raw = json.loads(cfg_path.read_text(encoding="utf-8"))
    if not isinstance(raw, dict):
        raise ValueError(f"Malformed intelligence config at {cfg_path}: expected JSON object.")
    base.update(raw)
    return base


def save_intelligence_config(paths: ProjectPaths, config: Dict[str, Any]) -> Path:
    cfg_path = intelligence_config_path(paths)
    if is_symlink_or_junction(cfg_path) or is_symlink_or_junction(cfg_path.parent):
        raise ValueError(f"Refusing to write intelligence config through symlink/junction at {cfg_path}.")
    merged = default_intelligence_config()
    merged.update(config)
    atomic_write_json(cfg_path, merged)
    return cfg_path


def _load_travel_timeline_readonly(paths: ProjectPaths) -> Dict[str, Any]:
    tl_path = paths.journal_travel_timeline
    if not tl_path.exists():
        return {}
    try:
        data = json.loads(tl_path.read_text(encoding="utf-8"))
        return data if isinstance(data, dict) else {}
    except Exception:
        return {}


def _parse_iso_date_opt(raw: Any) -> Optional[date]:
    if raw is None or isinstance(raw, (bool, datetime)):
        return None
    if isinstance(raw, date):
        return raw
    text = str(raw).strip()
    if not text:
        return None
    try:
        return date.fromisoformat(text)
    except ValueError:
        return None


VALID_GOAL_STATUSES = frozenset({"active", "paused", "completed", "cancelled", "archived"})
CLOSED_GOAL_STATUSES = frozenset({"completed", "cancelled", "archived"})


def normalize_goal_status(raw: Any) -> str:
    st = str(raw or "active").strip().lower()
    return "cancelled" if st == "canceled" else st


@dataclass(frozen=True, slots=True)
class SavingsGoalPointInTimeState:
    """Immutable read-only point-in-time evaluation of one prospective savings goal.

    Shared across Features 4, 5, 8, and 10 so historical cutoffs, lifecycle transitions,
    legacy uncertainty, and completion-date verification never diverge across features.
    """

    goal_id: str
    name: str
    currency: str
    priority: int
    lifecycle_status: str
    earmark_active: bool
    target_amount: Decimal
    original_target_amount: Decimal
    allocated_amount: Decimal
    remaining_amount: Decimal
    target_date: Optional[str]
    planned_cycle_contribution: Optional[Decimal]
    planned_contribution_issue: Optional[str]
    allow_overfunding: bool
    allow_exceed_remaining: bool
    verified_completion_date: Optional[str]
    completion_date_basis: str
    historical_config_uncertain: bool
    allocation_historically_verified: bool
    uncertainty_notes: Tuple[str, ...]
    notes: str
    raw_goal: Dict[str, Any]


def resolve_savings_goal_as_of(
    g: Any,
    *,
    idx: int,
    eff_as_of: date,
    snapshot_as_of: date,
) -> Tuple[Optional[SavingsGoalPointInTimeState], Optional[str], Optional[Dict[str, Any]]]:
    """Resolve one savings goal strictly as of `eff_as_of` without mutating `g`.

    Returns `(state_or_None, skip_reason, validation_issue)`.
    Excludes future-created goals and later dated amendments/allocations cleanly, honors
    `legacy_prior_state` on historical cutoffs, replays target and allocation history
    chronologically for `verified_completion_date`, and discloses legacy uncertainty
    without fabricating dates or historical allocations.
    """
    if not isinstance(g, dict):
        return None, "malformed", {"index": idx, "reason": "malformed_goal_entry"}

    raw_name = str(g.get("name") or g.get("goal_id") or "").strip()
    gid = str(g.get("goal_id") or normalize_key(raw_name)).strip()
    if not gid:
        return None, "malformed", {"index": idx, "reason": "missing_goal_id_or_name"}
    ccy = str(g.get("currency") or "").upper().strip()
    if not ccy:
        return None, "malformed", {"goal_id": gid, "reason": "missing_goal_currency"}

    is_historical_view = eff_as_of < snapshot_as_of
    notes_unc: List[str] = []
    hist_unc = False

    # 1. Existence check: exclude goals created/confirmed strictly after eff_as_of
    created_d = _parse_iso_date_opt(g.get("confirmed_on") or g.get("created_on") or g.get("added_date"))
    raw_gh = g.get("goal_history")
    gh_list = [item for item in raw_gh if isinstance(item, dict)] if isinstance(raw_gh, list) else []
    if created_d is None and gh_list:
        created_ds = [
            hd
            for item in gh_list
            if str(item.get("event") or "").strip().lower() == "created"
            for hd in [_parse_iso_date_opt(item.get("effective_date") if "effective_date" in item else item.get("date"))]
            if hd is not None
        ]
        if created_ds:
            created_d = min(created_ds)
    if created_d is not None and created_d > eff_as_of:
        return None, "future_goal", None

    # 2. Resolve goal terms & lifecycle status as of eff_as_of
    eff_name = str(g.get("name") or gid).strip() or gid
    eff_target_raw = g.get("target_amount")
    eff_target_date_raw = g.get("target_date")
    eff_planned_raw = g.get("planned_cycle_contribution")
    eff_prio_raw = g.get("priority")
    eff_status = normalize_goal_status(g.get("status"))
    has_dated_gh_at_or_before = False
    has_legacy_base_gh = False
    dated_target_events: List[Tuple[date, int, Decimal]] = []
    legacy_base_target: Optional[Decimal] = None
    gh_completed_run_start_d: Optional[date] = None

    if gh_list:
        dated_before: List[Tuple[date, int, Dict[str, Any]]] = []
        dated_future: List[Tuple[date, int, Dict[str, Any]]] = []
        legacy_base: Optional[Dict[str, Any]] = None
        for gh_i, item in enumerate(gh_list):
            ed_raw = item.get("effective_date") if "effective_date" in item else item.get("date")
            if ed_raw in (None, ""):
                legacy_base = item
                has_legacy_base_gh = True
                if item.get("target_amount") not in (None, "") and not isinstance(item.get("target_amount"), bool):
                    try:
                        legacy_base_target = q2(item["target_amount"])
                    except Exception:
                        pass
                continue
            ed = _parse_iso_date_opt(ed_raw)
            if ed is not None and ed <= eff_as_of:
                dated_before.append((ed, gh_i, item))
                if item.get("target_amount") not in (None, "") and not isinstance(item.get("target_amount"), bool):
                    try:
                        dated_target_events.append((ed, gh_i, q2(item["target_amount"])))
                    except Exception:
                        pass
            elif ed is not None and ed > eff_as_of:
                dated_future.append((ed, gh_i, item))
        chosen_gh: Optional[Dict[str, Any]] = None
        if dated_before:
            dated_before.sort(key=lambda t: (t[0], t[1]))
            chosen_gh = dated_before[-1][2]
            has_dated_gh_at_or_before = True
            if normalize_goal_status(chosen_gh.get("status")) == "completed":
                gh_completed_run_start_d = dated_before[-1][0]
                for run_d, _, run_item in reversed(dated_before[:-1]):
                    if normalize_goal_status(run_item.get("status")) == "completed":
                        gh_completed_run_start_d = run_d
                    else:
                        break
        elif legacy_base is not None:
            chosen_gh = legacy_base
            if is_historical_view:
                hist_unc = True
                notes_unc.append(
                    f"Legacy prior goal terms lack a verified approval date; what was approved on {eff_as_of.isoformat()} cannot be established with certainty."
                )
        elif dated_future:
            if created_d is None:
                return None, "future_goal", None
            dated_future.sort(key=lambda t: (t[0], t[1]))
            chosen_gh = dated_future[0][2]
            hist_unc = True
            notes_unc.append(
                f"Goal history begins on {dated_future[0][0].isoformat()} after cutoff {eff_as_of.isoformat()}; "
                f"exact terms approved on {eff_as_of.isoformat()} cannot be established with certainty."
            )
        if chosen_gh is not None:
            if chosen_gh.get("name"):
                eff_name = str(chosen_gh["name"]).strip() or eff_name
            if chosen_gh.get("target_amount") not in (None, ""):
                eff_target_raw = chosen_gh["target_amount"]
            if "target_date" in chosen_gh:
                eff_target_date_raw = chosen_gh["target_date"]
            if "planned_cycle_contribution" in chosen_gh:
                eff_planned_raw = chosen_gh["planned_cycle_contribution"]
            if "priority" in chosen_gh and chosen_gh["priority"] is not None:
                eff_prio_raw = chosen_gh["priority"]
            if chosen_gh.get("status"):
                eff_status = normalize_goal_status(chosen_gh["status"])

    completed_d = _parse_iso_date_opt(g.get("completed_on"))
    cancelled_d = _parse_iso_date_opt(g.get("cancelled_on") or g.get("canceled_on"))
    archived_d = _parse_iso_date_opt(g.get("archived_on") or g.get("ended_on"))
    paused_d = _parse_iso_date_opt(g.get("paused_on"))
    if not has_dated_gh_at_or_before and not has_legacy_base_gh:
        term_candidates = [
            (d, st_lbl)
            for d, st_lbl in ((cancelled_d, "cancelled"), (archived_d, "archived"), (completed_d, "completed"))
            if d is not None
        ]
        if term_candidates:
            active_terms = [(d, st_lbl) for d, st_lbl in term_candidates if d <= eff_as_of]
            if active_terms:
                active_terms.sort(key=lambda t: t[0])
                eff_status = active_terms[-1][1]
            elif eff_status in CLOSED_GOAL_STATUSES:
                eff_status = "paused" if (paused_d is not None and paused_d <= eff_as_of) else "active"
        elif eff_status == "paused" and paused_d is not None and paused_d > eff_as_of:
            eff_status = "active"
        elif eff_status in CLOSED_GOAL_STATUSES and is_historical_view:
            hist_unc = True
            notes_unc.append(
                f"Goal status '{eff_status}' lacks a verified transition date; status as of {eff_as_of.isoformat()} cannot be independently verified."
            )

    if eff_status not in VALID_GOAL_STATUSES:
        eff_status = "active"

    if is_historical_view and created_d is None and not has_dated_gh_at_or_before and not has_legacy_base_gh:
        hist_unc = True
        notes_unc.append(
            f"Legacy goal config lacks verified approval/change dates; approved terms on {eff_as_of.isoformat()} cannot be established from legacy config."
        )

    if isinstance(eff_target_raw, bool) or eff_target_raw in (None, ""):
        return None, "malformed", {"goal_id": gid, "reason": "invalid_goal_monetary_fields"}
    try:
        target = q2(eff_target_raw)
    except Exception:
        return None, "malformed", {"goal_id": gid, "reason": "invalid_goal_monetary_fields"}
    if target <= D_ZERO:
        return None, "malformed", {"goal_id": gid, "reason": "non_positive_target_or_negative_allocated"}

    orig_raw = g.get("original_target_amount")
    if orig_raw not in (None, "") and not isinstance(orig_raw, bool):
        try:
            orig_target = q2(orig_raw)
        except Exception:
            return None, "malformed", {"goal_id": gid, "reason": "invalid_goal_monetary_fields"}
        if orig_target <= D_ZERO:
            return None, "malformed", {"goal_id": gid, "reason": "non_positive_target_or_negative_allocated"}
    else:
        orig_target = target

    target_date_str: Optional[str] = None
    if eff_target_date_raw not in (None, ""):
        td_p = _parse_iso_date_opt(eff_target_date_raw)
        if td_p is not None:
            target_date_str = td_p.isoformat()
        else:
            notes_unc.append(f"Ignored invalid target_date {eff_target_date_raw!r}.")

    planned_contrib: Optional[Decimal] = None
    planned_issue: Optional[str] = None
    if eff_planned_raw not in (None, ""):
        if isinstance(eff_planned_raw, bool):
            planned_issue = "invalid_planned_contribution"
        else:
            try:
                pc_v = q2(eff_planned_raw)
                if pc_v > D_ZERO:
                    planned_contrib = pc_v
                else:
                    planned_issue = "non_positive_planned_contribution"
            except Exception:
                planned_issue = "invalid_planned_contribution"

    prio = int(eff_prio_raw) if isinstance(eff_prio_raw, int) and not isinstance(eff_prio_raw, bool) and eff_prio_raw >= 0 else 1

    # 3. Resolve funded/allocated amount as of eff_as_of + unified chronological target/allocation completion replay
    def _replay_chronological_funding(
        undated_base: Decimal,
        dated_allocs: Sequence[Tuple[date, int, Decimal]],
    ) -> Tuple[Decimal, Optional[date]]:
        init_tgt = (
            legacy_base_target
            if legacy_base_target is not None
            else (
                sorted(dated_target_events, key=lambda t: (t[0], t[1]))[0][2]
                if dated_target_events
                else target
            )
        )
        by_day: Dict[date, List[Tuple[int, int, str, Decimal]]] = {}
        for td_ev, t_ord, t_val in dated_target_events:
            by_day.setdefault(td_ev, []).append((0, t_ord, "target", t_val))
        for ad_ev, a_ord, a_val in dated_allocs:
            by_day.setdefault(ad_ev, []).append((1, a_ord, "alloc", a_val))

        running_alloc = undated_base
        running_tgt = init_tgt
        was_funded = running_alloc >= running_tgt
        reach_d: Optional[date] = None
        for ev_d in sorted(by_day):
            for _, _, kind, val in sorted(by_day[ev_d], key=lambda x: (x[0], x[1])):
                if kind == "target":
                    running_tgt = val
                else:
                    running_alloc = q2(running_alloc + val)
            now_funded = running_alloc >= running_tgt
            if (not was_funded) and now_funded:
                reach_d = ev_d
            elif not now_funded:
                reach_d = None
            was_funded = now_funded
        return max(D_ZERO, q2(running_alloc)), reach_d

    raw_ah = g.get("allocation_history")
    raw_al_top = g.get("allocated_amount")
    top_alloc_nonzero = False
    if raw_al_top not in (None, "") and not isinstance(raw_al_top, bool):
        try:
            top_alloc_nonzero = q2(raw_al_top) != D_ZERO
        except Exception:
            top_alloc_nonzero = False

    alloc_verified_hist = True
    dated_reach_date: Optional[date] = None
    used_alloc_history = isinstance(raw_ah, list) and (len(raw_ah) > 0 or not top_alloc_nonzero)

    if used_alloc_history:
        undated_base = D_ZERO
        has_undated_legacy_alloc = False
        dated_alloc_events: List[Tuple[date, int, Decimal]] = []
        for a_i, item in enumerate(raw_ah):
            if not isinstance(item, dict) or item.get("amount") in (None, "") or isinstance(item.get("amount"), bool):
                continue
            try:
                amt_i = q2(item["amount"])
            except Exception:
                continue
            ad_raw = item.get("date") if "date" in item else item.get("allocated_on")
            if ad_raw in (None, ""):
                undated_base = q2(undated_base + amt_i)
                if amt_i != D_ZERO:
                    has_undated_legacy_alloc = True
            else:
                ad = _parse_iso_date_opt(ad_raw)
                if ad is not None and ad <= eff_as_of:
                    dated_alloc_events.append((ad, a_i, amt_i))

        allocated, dated_reach_date = _replay_chronological_funding(undated_base, dated_alloc_events)
        if has_undated_legacy_alloc and is_historical_view:
            alloc_verified_hist = False
            hist_unc = True
            notes_unc.append(
                f"Legacy prior allocation ({money_str(undated_base)} {ccy}) lacks a verified date; historical allocation as of {eff_as_of.isoformat()} is uncertain."
            )
    else:
        alloc_d = _parse_iso_date_opt(g.get("allocated_on"))
        if raw_al_top not in (None, ""):
            if isinstance(raw_al_top, bool):
                return None, "malformed", {"goal_id": gid, "reason": "invalid_goal_monetary_fields"}
            try:
                raw_alloc_val = q2(raw_al_top)
            except Exception:
                return None, "malformed", {"goal_id": gid, "reason": "invalid_goal_monetary_fields"}
            if raw_alloc_val < D_ZERO:
                return None, "malformed", {"goal_id": gid, "reason": "non_positive_target_or_negative_allocated"}
        else:
            raw_alloc_val = D_ZERO

        if alloc_d is not None:
            single_events = [(alloc_d, 0, raw_alloc_val)] if alloc_d <= eff_as_of else []
            allocated, dated_reach_date = _replay_chronological_funding(D_ZERO, single_events)
        else:
            allocated = raw_alloc_val
            if allocated > D_ZERO and is_historical_view:
                alloc_verified_hist = False
                hist_unc = True
                notes_unc.append(
                    f"Legacy allocation ({money_str(allocated)} {ccy}) lacks a verified date; historical allocation as of {eff_as_of.isoformat()} cannot be established."
                )

    earmark_active = eff_status in ("active", "paused")
    if not earmark_active and allocated > D_ZERO:
        notes_unc.append(
            f"Closed ({eff_status}) goal still carries legacy allocated_amount={money_str(allocated)} {ccy}; excluded from active earmarks."
        )

    remaining = max(D_ZERO, q2(target - allocated)) if earmark_active else D_ZERO

    # 4. Distinguish current funding status from verified completion date (never fabricate!)
    verified_comp_date: Optional[str] = None
    comp_basis = "not_completed"
    if eff_status == "completed":
        if completed_d is not None and completed_d <= eff_as_of:
            verified_comp_date = completed_d.isoformat()
            comp_basis = "owner_recorded_completed_on"
        elif gh_completed_run_start_d is not None:
            verified_comp_date = gh_completed_run_start_d.isoformat()
            comp_basis = "verified_goal_history"
        elif dated_reach_date is not None:
            verified_comp_date = dated_reach_date.isoformat()
            comp_basis = "verified_allocation_history"
        else:
            comp_basis = "unverified_legacy_unknown"
            notes_unc.append(
                "Goal is marked completed, but records lack a verified completion date; completion date cannot be established."
            )
    elif eff_status in ("cancelled", "archived"):
        comp_basis = f"goal_{eff_status}"
    elif remaining == D_ZERO:
        if dated_reach_date is not None:
            verified_comp_date = dated_reach_date.isoformat()
            comp_basis = "verified_allocation_history" if used_alloc_history else "verified_allocated_on"
        else:
            comp_basis = "unverified_legacy_unknown"
            notes_unc.append(
                "Goal is currently fully funded, but legacy records lack a verified funding/completion date; completion date cannot be established."
            )

    return (
        SavingsGoalPointInTimeState(
            goal_id=gid,
            name=eff_name,
            currency=ccy,
            priority=prio,
            lifecycle_status=eff_status,
            earmark_active=earmark_active,
            target_amount=target,
            original_target_amount=orig_target,
            allocated_amount=allocated,
            remaining_amount=remaining,
            target_date=target_date_str,
            planned_cycle_contribution=planned_contrib,
            planned_contribution_issue=planned_issue,
            allow_overfunding=bool(g.get("allow_overfunding", False)),
            allow_exceed_remaining=bool(g.get("allow_exceed_remaining", False)),
            verified_completion_date=verified_comp_date,
            completion_date_basis=comp_basis,
            historical_config_uncertain=hist_unc,
            allocation_historically_verified=alloc_verified_hist,
            uncertainty_notes=tuple(notes_unc),
            notes=str(g.get("notes") or ""),
            raw_goal=g,
        ),
        None,
        None,
    )


def build_dataset_from_records(
    *,
    project_root: Path,
    accounts: Sequence[AccountRecord],
    entries: Sequence[TxEntry],
    account_balances: Optional[Dict[str, Optional[Decimal]]] = None,
    config: Optional[Dict[str, Any]] = None,
    travel_timeline: Optional[Dict[str, Any]] = None,
    as_of_date: Optional[date] = None,
    canonical_start_date: Optional[date] = None,
    scan_errors: Optional[List[str]] = None,
) -> IntelligenceDataset:
    """Construct an `IntelligenceDataset` directly from in-memory canonical records.

    When `canonical_start_date` is provided, every entry is classified strictly using
    `is_date_canonical(tx.local_date, canonical_start_date)` (while preserving any
    explicit `tx.is_canonical is False` historical flag). When `as_of_date` is specified,
    all transactions occurring strictly after `as_of_date` are excluded before indexing
    canonical records, linked/unlinked refunds, and account balances so later transactions
    can never silently alter historical reports.
    """
    acc_list = list(accounts)
    acc_by_id = {a.account_id: a for a in acc_list}
    sorted_entries = sorted(
        entries,
        key=lambda e: (e.tx.local_date, e.tx.ordering_time_key(), e.tx.transaction_id, e.account.account_id),
    )

    canonical: List[TxEntry] = []
    historical: List[TxEntry] = []
    as_of_canonical_bal: Dict[str, Decimal] = {}
    future_excluded_count = 0
    accounts_with_future_entries: set[str] = set()
    first_future_canonical_tx: Dict[str, TxEntry] = {}
    last_future_canonical_bal: Dict[str, Decimal] = {}
    max_unfiltered_canon_date: Optional[date] = None

    for e in sorted_entries:
        if e.tx.is_canonical is False:
            is_can = False
        elif canonical_start_date is not None:
            is_can = is_date_canonical(e.tx.local_date, canonical_start_date)
        else:
            is_can = True if e.tx.is_canonical is None else bool(e.tx.is_canonical)
        if is_can:
            if max_unfiltered_canon_date is None or e.tx.local_date > max_unfiltered_canon_date:
                max_unfiltered_canon_date = e.tx.local_date
        if as_of_date is not None and e.tx.local_date > as_of_date:
            future_excluded_count += 1
            accounts_with_future_entries.add(e.account.account_id)
            if is_can:
                first_future_canonical_tx.setdefault(e.account.account_id, e)
                last_future_canonical_bal[e.account.account_id] = q2(e.tx.balance_after)
            continue
        if is_can:
            canonical.append(e)
            as_of_canonical_bal[e.account.account_id] = q2(e.tx.balance_after)
        else:
            historical.append(e)

    effective_as_of = (
        as_of_date
        if as_of_date is not None
        else max((e.tx.local_date for e in canonical), default=date.today())
    )
    canonical_snapshot_date = (
        max(effective_as_of, max_unfiltered_canon_date)
        if max_unfiltered_canon_date is not None
        else effective_as_of
    )

    if account_balances is None:
        latest_bal: Dict[str, Optional[Decimal]] = {}
        for acc in acc_list:
            aid = acc.account_id
            if aid in as_of_canonical_bal:
                latest_bal[aid] = as_of_canonical_bal[aid]
            elif aid in first_future_canonical_tx:
                open_d = _parse_iso_date_opt(acc.actual_opening_date)
                if open_d is not None and open_d <= effective_as_of:
                    latest_bal[aid] = q2(first_future_canonical_tx[aid].tx.balance_before)
    else:
        latest_bal = dict(account_balances)
        # Recompute balance for any account whose future entries were excluded by as_of_date
        for aid in accounts_with_future_entries:
            if aid in as_of_canonical_bal:
                latest_bal[aid] = as_of_canonical_bal[aid]
            elif aid in first_future_canonical_tx:
                acc = acc_by_id.get(aid)
                open_d = _parse_iso_date_opt(acc.actual_opening_date) if acc is not None else None
                pre_future_bal = q2(first_future_canonical_tx[aid].tx.balance_before)
                if open_d is not None:
                    latest_bal[aid] = pre_future_bal if open_d <= effective_as_of else None
                elif latest_bal.get(aid) == pre_future_bal and pre_future_bal != last_future_canonical_bal.get(aid):
                    latest_bal[aid] = pre_future_bal
                else:
                    latest_bal[aid] = None
            else:
                latest_bal[aid] = None

    # Index refunds linked to original transactions strictly from canonical entries <= effective_as_of
    canonical_by_id: Dict[str, TxEntry] = {}
    for e in canonical:
        canonical_by_id.setdefault(e.tx.transaction_id, e)
    refunds_by_orig: Dict[str, List[TxEntry]] = {}
    unlinked_refunds: List[TxEntry] = []
    for e in canonical:
        if e.tx.transaction_type == "payment_reversal":
            # Attach provisional credit clawbacks / refund reversals to the linked original purchase (027/028)
            for rid in e.tx.related_transaction_ids:
                if rid in canonical_by_id and rid != e.tx.transaction_id:
                    orig_t = canonical_by_id[rid].tx
                    if orig_t.transaction_type not in REFUND_TRANSACTION_TYPES and orig_t.transaction_type != "refund_pending":
                        refunds_by_orig.setdefault(rid, []).append(e)
                        break
            continue
        if e.tx.transaction_type in REFUND_TRANSACTION_TYPES:
            # Scenario 030: If explicit multi-purchase refund_allocations exist, attach to EVERY allocated purchase!
            if e.tx.refund_allocations:
                attached_any = False
                for alloc in e.tx.refund_allocations:
                    raw_tid = str(alloc.get("tx_id") or "").strip()
                    matched_orig_key = next(
                        (
                            cid
                            for cid in canonical_by_id
                            if normalize_tx_id(cid) == normalize_tx_id(raw_tid)
                            and cid != e.tx.transaction_id
                            and canonical_by_id[cid].tx.transaction_type != "refund_pending"
                        ),
                        None,
                    )
                    if matched_orig_key is not None:
                        refunds_by_orig.setdefault(matched_orig_key, []).append(e)
                        attached_any = True
                if not attached_any:
                    unlinked_refunds.append(e)
                continue

            linked = [rid for rid in e.tx.related_transaction_ids if rid in canonical_by_id and rid != e.tx.transaction_id]
            target_orig_id: Optional[str] = None
            for rid in linked:
                if canonical_by_id[rid].tx.transaction_type != "refund_pending":
                    target_orig_id = rid
                    break
            if target_orig_id is None:
                for rid in linked:
                    pend_tx = canonical_by_id[rid].tx
                    for pr_id in pend_tx.related_transaction_ids:
                        if pr_id in canonical_by_id and pr_id != e.tx.transaction_id and canonical_by_id[pr_id].tx.transaction_type != "refund_pending":
                            target_orig_id = pr_id
                            break
                    if target_orig_id is not None:
                        break
            if target_orig_id is not None:
                # Attach refund to the matching canonical original purchase ID (prevent multi-count)
                refunds_by_orig.setdefault(target_orig_id, []).append(e)
            else:
                unlinked_refunds.append(e)

    cfg = default_intelligence_config()
    if config:
        cfg.update(config)

    return IntelligenceDataset(
        project_root=project_root,
        as_of_date=effective_as_of,
        accounts=acc_list,
        accounts_by_id=acc_by_id,
        canonical_entries=canonical,
        historical_entries=historical,
        account_balances=latest_bal,
        refunds_by_original_tx=refunds_by_orig,
        unlinked_refunds=unlinked_refunds,
        config=cfg,
        travel_timeline=dict(travel_timeline or {}),
        scan_errors=list(scan_errors or []),
        future_excluded_count=future_excluded_count,
        canonical_snapshot_date=canonical_snapshot_date,
        canonical_start_date=canonical_start_date,
    )


def load_intelligence_dataset(
    paths: ProjectPaths,
    registry: Optional[AccountRegistry] = None,
    *,
    as_of_date: Optional[date] = None,
    config_override: Optional[Dict[str, Any]] = None,
    travel_timeline_override: Optional[Dict[str, Any]] = None,
    use_cache: bool = False,
) -> IntelligenceDataset:
    """Load all canonical transactions read-only directly from individual account Excel workbooks.

    Reads canonical `.xlsx` workbooks directly (never relying on summary-only derived cache
    entries that omit itemized TransactionRecords, and never invoking external LibreOffice
    subprocesses during read-only analytics). Strictly respects this ledger's validated
    `Canonical Accounting Start Date` and `as_of_date` for both transactions and latest balances.
    """
    _ = use_cache  # Preserved for API compatibility; canonical Excel parsing is always full & exact
    reg = registry or AccountRegistry(paths)
    canonical_start_date = reg.assert_ledger_compatible(
        operation="load financial intelligence dataset"
    )
    accounts = reg.list_accounts(include_closed=True)
    discovered_wbs, missing_errs = discover_account_workbooks(paths, accounts)
    scan_errors: List[str] = list(missing_errs)

    entries: List[TxEntry] = []
    latest_balances: Dict[str, Optional[Decimal]] = {a.account_id: None for a in accounts}
    latest_tx_key: Dict[str, Tuple[date, Any, str]] = {}
    zero_tx_balance_year: Dict[str, int] = {}

    for acc, yr, y_dir, wb_path in discovered_wbs:
        wb_rel = paths.to_relative_posix(wb_path)
        lb: Dict[str, Any] = {}
        try:
            txs, _ = parse_canonical_workbook(
                wb_path,
                acc,
                project_root=paths.root,
                canonical_start_date=canonical_start_date,
                out_latest_balances=lb,
            )
        except Exception as exc:
            scan_errors.append(format_unreadable_wb_error(wb_rel, acc, y_dir.name, exc))
            continue

        for tx in txs:
            entries.append(TxEntry(tx=tx, account=acc, year=yr, workbook_rel=wb_rel))
            is_can = (
                False
                if tx.is_canonical is False
                else is_date_canonical(tx.local_date, canonical_start_date)
            )
            if not is_can:
                continue
            if as_of_date is not None and tx.local_date > as_of_date:
                continue
            tx_key = (tx.local_date, tx.ordering_time_key(), tx.transaction_id)
            prev_key = latest_tx_key.get(acc.account_id)
            if prev_key is None or tx_key >= prev_key:
                latest_tx_key[acc.account_id] = tx_key
                latest_balances[acc.account_id] = q2(tx.balance_after)

        if not txs and acc.account_id not in latest_tx_key:
            if as_of_date is not None and yr > as_of_date.year:
                continue
            open_d = _parse_iso_date_opt(acc.actual_opening_date)
            if as_of_date is not None and open_d is not None and open_d > as_of_date:
                continue
            by_sheet = lb.get("by_sheet") or {}
            bal_val: Optional[Decimal] = None
            for sn in reversed(lb.get("sheets") or []):
                cand = by_sheet.get(sn)
                if cand and cand[0] is not None:
                    bal_val = cand[0]
                    break
            if bal_val is not None and yr >= zero_tx_balance_year.get(acc.account_id, -1):
                latest_balances[acc.account_id] = q2(bal_val)
                zero_tx_balance_year[acc.account_id] = yr

    cfg = load_intelligence_config(paths)
    if config_override:
        cfg.update(config_override)
    tl = travel_timeline_override if travel_timeline_override is not None else _load_travel_timeline_readonly(paths)

    return build_dataset_from_records(
        project_root=paths.root,
        accounts=accounts,
        entries=entries,
        account_balances=latest_balances,
        config=cfg,
        travel_timeline=tl,
        as_of_date=as_of_date,
        canonical_start_date=canonical_start_date,
        scan_errors=scan_errors,
    )


def infer_income_cycles(entries: Sequence[TxEntry]) -> List[Dict[str, Any]]:
    """Order observed income cycles chronologically with verified date bounds and duration."""
    by_cycle: Dict[str, Dict[str, Any]] = {}
    for e in entries:
        cyc = e.tx.income_cycle.strip()
        if not cyc:
            continue
        dt = e.tx.local_date
        rec = by_cycle.get(cyc)
        if rec is None:
            by_cycle[cyc] = {
                "income_cycle": cyc,
                "first_date": dt,
                "last_date": dt,
                "tx_count": 1,
                "has_regular_allowance": e.tx.transaction_type == "income_regular_allowance",
                "regular_allowance_date": dt if e.tx.transaction_type == "income_regular_allowance" else None,
            }
        else:
            if dt < rec["first_date"]:
                rec["first_date"] = dt
            if dt > rec["last_date"]:
                rec["last_date"] = dt
            rec["tx_count"] += 1
            if e.tx.transaction_type == "income_regular_allowance":
                rec["has_regular_allowance"] = True
                if rec["regular_allowance_date"] is None or dt < rec["regular_allowance_date"]:
                    rec["regular_allowance_date"] = dt

    ordered = sorted(by_cycle.values(), key=lambda c: (c["first_date"], c["income_cycle"]))
    for i, c in enumerate(ordered):
        start_d = c["first_date"]
        c["start_date"] = start_d
        if i + 1 < len(ordered):
            next_start = ordered[i + 1]["first_date"]
            end_d = max(c["last_date"], next_start - timedelta(days=1))
            c["is_complete"] = True
        else:
            end_d = c["last_date"]
            c["is_complete"] = False
        c["end_date"] = end_d
        c["observed_days"] = max(1, (end_d - start_d).days + 1)
    return ordered


def personal_item_weights(
    tx: TransactionRecord,
    *,
    refunds_by_original_tx: Optional[Dict[str, List[TxEntry]]] = None,
    as_of_date: Optional[date] = None,
) -> List[Decimal]:
    """Return item weights for personal-net allocation, zeroing pass-through Shared Payments,
    Transfer principal, and Refundable Deposit Paid rows whenever the transaction also contains
    genuine consumption or fee items. When linked refunds explicitly reference original item IDs,
    deduct those refunded amounts directly from the referenced items before allocation.
    """
    if not tx.items:
        return []
    def _is_non_consumption_item(it: TransactionItem) -> bool:
        cat = (it.category or "").strip()
        sub = (it.subcategory or "").strip()
        comp = (it.component_type or "").strip().lower()
        if comp in ("non_cash_redemption", "escrow", "reimbursement", "principal"):
            return True
        if tx.transaction_type in (*LOAN_TRANSACTION_TYPES, *INCOME_TRANSACTION_TYPES):
            return cat != "Financial Charges"
        if cat in ("Shared Payments", "Transfers", "Loans"):
            return True
        if cat == "Refundable Deposits" and sub == "Deposit Paid":
            return True
        return False

    has_consumption = any(not _is_non_consumption_item(it) for it in tx.items)
    if has_consumption:
        weights = [
            D_ZERO if _is_non_consumption_item(it) else q2_fast(it.final_price)
            for it in tx.items
        ]
    else:
        weights = [q2_fast(it.final_price) for it in tx.items]

    if refunds_by_original_tx and tx.transaction_id in refunds_by_original_tx:
        linked_refs = refunds_by_original_tx.get(tx.transaction_id) or ()
        tx_ccy = tx.currency.upper()
        item_patterns = [
            (idx, re.compile(rf"(?<![0-9.]){re.escape(it.item_id)}(?![0-9.])"))
            for idx, it in enumerate(tx.items)
            if it.item_id
        ]
        if item_patterns:
            for ref_entry in linked_refs:
                rtx = ref_entry.tx
                if rtx.transaction_type == "payment_reversal":
                    continue
                if not _refund_applies_to_purchase_leg(tx, rtx):
                    continue
                if as_of_date is not None and rtx.local_date > as_of_date:
                    continue
                if rtx.currency.upper() != tx_ccy:
                    continue
                for rf_it in rtx.items:
                    haystack = f"{rf_it.note or ''} {rf_it.description or ''}"
                    matched_indices = [idx for idx, pat in item_patterns if pat.search(haystack)]
                    if len(matched_indices) == 1:
                        t_idx = matched_indices[0]
                        weights[t_idx] = max(D_ZERO, q2(weights[t_idx] - q2_fast(rf_it.final_price)))
    return weights
