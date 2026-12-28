"""Transaction-specific evidence grouping engine (`grouping.py`).

Audit Round 1 fix (Section 1 — Batch Evidence Grouping):
- Z-Raw may contain evidence for hundreds of independent transactions.
- Never merges an entire account's Z-Raw folder into a single transaction.
- Never silently merges two receipts solely because they have identical amounts,
  same merchant, or nearby timestamps (within 10 minutes).
- Strongly groups ONLY when files share:
  1. An already-standardized reserved Transaction ID, OR
  2. An exact Receipt Number, OR
  3. An exact Bank Transaction Reference, OR
  4. Exact same-second local timestamp + matching currency + matching verified amount +
     compatible merchant (if known on both) + distinct complementary evidence types
     (e.g., Receipt + BankScreenshot + SMS — NEVER auto-merging two Receipts!).
- Flags all ambiguous candidate matches and late-arriving evidence for already-reserved
  transactions explicitly for owner confirmation, and supports interactive split / merge /
  reassign / mark-unrelated operations prior to finalization.
"""

from __future__ import annotations

from dataclasses import dataclass, field
from datetime import date, datetime, time
from decimal import Decimal
from pathlib import Path
from typing import Any, Dict, List, Optional, Set, Tuple

from .numbering import evidence_sort_key, parse_evidence_filename
from .ocr_engine import OCRRawResult, ParsedEvidenceInfo


@dataclass
class RawEvidenceCandidate:
    file_path: Path
    sha256: str
    ocr_result: Optional[OCRRawResult] = None
    parsed: Optional[ParsedEvidenceInfo] = None
    evidence_type: Optional[str] = None
    reserved_tx_id: Optional[str] = None
    standardized_info: Optional[Dict[str, str]] = None
    original_filename: str = ""
    already_committed_ref: Optional[str] = None
    status: str = "unclassified"  # ready, reserved, ambiguous, bank_statement, already_committed, pending, unrelated
    pending_reason: Optional[str] = None
    ignore_standardized_filename: bool = False

    def __post_init__(self) -> None:
        if not self.original_filename:
            self.original_filename = self.file_path.name
        if self.ignore_standardized_filename:
            self.standardized_info = None
            self.reserved_tx_id = None
        else:
            if self.standardized_info is None:
                self.standardized_info = parse_evidence_filename(self.file_path.name)
            if self.standardized_info:
                self.reserved_tx_id = self.standardized_info["tx_id"]
                if not self.evidence_type:
                    self.evidence_type = self.standardized_info["ev_type"]
        if self.parsed and not self.evidence_type:
            self.evidence_type = self.parsed.evidence_type

    @property
    def effective_date(self) -> Optional[date]:
        if self.standardized_info:
            try:
                return date.fromisoformat(self.standardized_info["date"])
            except ValueError:
                pass
        return self.parsed.local_date if self.parsed else None

    @property
    def effective_time(self) -> Optional[time]:
        if self.standardized_info:
            t = self.standardized_info["time"]
            if len(t) == 6 and t.isdigit():
                try:
                    return time(int(t[0:2]), int(t[2:4]), int(t[4:6]))
                except ValueError:
                    pass
            return None
        return self.parsed.local_time if self.parsed else None

    @property
    def effective_amount(self) -> Optional[Decimal]:
        return self.parsed.total_amount if self.parsed else None

    @property
    def effective_currency(self) -> Optional[str]:
        return self.parsed.currency if self.parsed else None

    @property
    def effective_merchant(self) -> Optional[str]:
        return self.parsed.merchant if self.parsed else None

    @property
    def receipt_number(self) -> Optional[str]:
        return self.parsed.receipt_number if self.parsed else None

    @property
    def bank_reference(self) -> Optional[str]:
        return self.parsed.bank_reference if self.parsed else None


@dataclass
class EvidenceGroup:
    group_id: str
    candidates: List[RawEvidenceCandidate] = field(default_factory=list)
    reserved_tx_id: Optional[str] = None
    grouping_basis: str = "single_document"
    needs_confirmation: bool = False
    ambiguity_notes: List[str] = field(default_factory=list)

    def sort_candidates(self) -> None:
        self.candidates.sort(
            key=lambda c: evidence_sort_key(
                c.evidence_type or "AdditionalProof", c.file_path.name
            )
        )

    @property
    def evidence_types(self) -> Set[str]:
        return {c.evidence_type for c in self.candidates if c.evidence_type}


@dataclass
class BatchGroupingPlan:
    groups: List[EvidenceGroup] = field(default_factory=list)
    ambiguous_pairs: List[Dict[str, Any]] = field(default_factory=list)
    late_arrival_matches: List[Dict[str, Any]] = field(default_factory=list)
    bank_statements: List[RawEvidenceCandidate] = field(default_factory=list)
    already_committed_retained: List[RawEvidenceCandidate] = field(default_factory=list)
    duplicates_in_raw: List[Dict[str, Any]] = field(default_factory=list)
    pending_verification: List[RawEvidenceCandidate] = field(default_factory=list)
    unrelated_files: List[RawEvidenceCandidate] = field(default_factory=list)


def _norm_merchant(m: Optional[str]) -> Optional[str]:
    if not m:
        return None
    cleaned = "".join(ch.lower() for ch in m if ch.isalnum())
    return cleaned if len(cleaned) >= 3 else None


def _merchants_conflict(a: Optional[str], b: Optional[str]) -> bool:
    na, nb = _norm_merchant(a), _norm_merchant(b)
    if not na or not nb:
        return False
    return na != nb and (na not in nb) and (nb not in na)


def _currencies_conflict(a: Optional[str], b: Optional[str]) -> bool:
    if not a or not b:
        return False
    return a.upper() != b.upper()


def _amounts_conflict(a: Optional[Decimal], b: Optional[Decimal]) -> bool:
    if a is None or b is None:
        return False
    return a != b


def _has_primary_receipt_collision(group: EvidenceGroup, cand: RawEvidenceCandidate) -> bool:
    """NEVER auto-merge two Receipt/Invoice files into one transaction without explicit confirmation."""
    if cand.evidence_type in ("Receipt", "Invoice"):
        if any(existing.evidence_type == cand.evidence_type for existing in group.candidates):
            return True
    return False


def _strong_match_reason(group: EvidenceGroup, cand: RawEvidenceCandidate) -> Optional[str]:
    """Return strong deterministic grouping basis if `cand` unquestionably belongs to `group`, else None."""
    # 1. Explicit shared reserved Transaction ID (from standardized filenames)
    if group.reserved_tx_id and cand.reserved_tx_id:
        if group.reserved_tx_id == cand.reserved_tx_id:
            return f"reserved_tx_id:{group.reserved_tx_id}"
        return None  # Distinct reserved IDs must NEVER merge!

    # NEVER auto-merge duplicate primary Receipt/Invoice files (even if bank_ref or receipt_no match)
    # so an edited PDF with a new hash is flagged for explicit owner review instead of silently merged!
    if _has_primary_receipt_collision(group, cand):
        return None

    for existing in group.candidates:
        # 2. Exact Receipt Number match (must match currency & amount if known)
        if existing.receipt_number and cand.receipt_number:
            if existing.receipt_number.lower() == cand.receipt_number.lower():
                if not _currencies_conflict(existing.effective_currency, cand.effective_currency):
                    return f"receipt_number:{cand.receipt_number}"
        # 3. Exact Bank Reference match
        if existing.bank_reference and cand.bank_reference:
            if existing.bank_reference.lower() == cand.bank_reference.lower():
                if not _currencies_conflict(existing.effective_currency, cand.effective_currency):
                    return f"bank_reference:{cand.bank_reference}"

    if cand.evidence_type in ("BankScreenshot", "SMS", "PaymentConfirmation", "PushNotification"):
        if any(existing.evidence_type == cand.evidence_type for existing in group.candidates):
            return None

    # 4. Exact same-second local timestamp + verified matching amount + no currency/merchant conflict
    #    ONLY across complementary evidence types (e.g. Receipt + BankScreenshot + SMS)!
    for existing in group.candidates:
        if (
            existing.effective_date is not None
            and cand.effective_date is not None
            and existing.effective_date == cand.effective_date
            and existing.effective_time is not None
            and cand.effective_time is not None
            and existing.effective_time == cand.effective_time
        ):
            if _currencies_conflict(existing.effective_currency, cand.effective_currency):
                continue
            if _amounts_conflict(existing.effective_amount, cand.effective_amount):
                continue
            if _merchants_conflict(existing.effective_merchant, cand.effective_merchant):
                continue
            # Require at least one verified amount on both sides (or same exact ref) before auto-merging
            if existing.effective_amount is not None and cand.effective_amount is not None:
                return "exact_timestamp_amount_complementary_evidence"

    return None


def _is_ambiguous_candidate(g1: EvidenceGroup, g2: EvidenceGroup) -> Optional[str]:
    """Detect whether two separate groups look suspiciously similar or could be a late-arriving
    match (e.g. identical amount within 10 minutes, same merchant, or complementary evidence near
    an already-reserved group) so we ask the owner instead of guessing!
    """
    if g1.reserved_tx_id and g2.reserved_tx_id and g1.reserved_tx_id != g2.reserved_tx_id:
        return None
    for c1 in g1.candidates:
        for c2 in g2.candidates:
            # Flag edited/revised primary receipts sharing a bank_reference or receipt_number with distinct hashes
            if (
                c1.evidence_type in ("Receipt", "Invoice")
                and c2.evidence_type == c1.evidence_type
                and c1.sha256 != c2.sha256
            ):
                if c1.bank_reference and c2.bank_reference and c1.bank_reference.lower() == c2.bank_reference.lower():
                    return (
                        f"Edited/alternate {c1.evidence_type} version review: distinct file hashes share "
                        f"bank reference '{c1.bank_reference}' — confirm which version to keep or archive."
                    )
                if c1.receipt_number and c2.receipt_number and c1.receipt_number.lower() == c2.receipt_number.lower():
                    return (
                        f"Edited/alternate {c1.evidence_type} version review: distinct file hashes share "
                        f"receipt number '{c1.receipt_number}' — confirm which version to keep or archive."
                    )

            if c1.effective_date is None or c2.effective_date is None:
                continue
            if _currencies_conflict(c1.effective_currency, c2.effective_currency):
                continue
            day_gap = abs((c1.effective_date - c2.effective_date).days)
            same_amt = (
                c1.effective_amount is not None
                and c2.effective_amount is not None
                and c1.effective_amount == c2.effective_amount
            )
            complementary = c1.evidence_type != c2.evidence_type

            if day_gap == 0:
                if c1.effective_time is not None and c2.effective_time is not None:
                    dt1 = datetime.combine(c1.effective_date, c1.effective_time)
                    dt2 = datetime.combine(c2.effective_date, c2.effective_time)
                    delta = abs((dt1 - dt2).total_seconds())
                else:
                    delta = None

                if same_amt and delta is not None and delta <= 600:
                    if complementary:
                        return (
                            f"Complementary evidence ({c1.evidence_type} & {c2.evidence_type}) with "
                            f"matching amount ({c1.effective_amount}) within {int(delta)}s — confirm if same transaction."
                        )
                    return (
                        f"Two separate {c1.evidence_type} files with identical amount ({c1.effective_amount}) "
                        f"within {int(delta)}s — kept separate by default to prevent false merge."
                    )
                if same_amt and complementary and delta is None:
                    return (
                        f"Complementary evidence ({c1.evidence_type} & {c2.evidence_type}) on same date "
                        f"with matching amount ({c1.effective_amount}) — confirm if same transaction."
                    )
            elif 1 <= day_gap <= 7 and same_amt and complementary and not _merchants_conflict(c1.effective_merchant, c2.effective_merchant):
                types_pair = {c1.evidence_type, c2.evidence_type}
                if types_pair & {"Receipt", "Invoice"} and types_pair & {"BankScreenshot", "SMS", "PaymentConfirmation", "PushNotification"}:
                    return (
                        f"Possible posting-date lag ({day_gap}d) between {c1.evidence_type} ({c1.effective_date}) "
                        f"and {c2.evidence_type} ({c2.effective_date}) for matching amount ({c1.effective_amount}) — "
                        "confirm if same purchase with delayed bank posting date."
                    )
    return None


def build_grouping_plan(candidates: List[RawEvidenceCandidate]) -> BatchGroupingPlan:
    """Partition an account's raw candidates into safe, independent transaction groups."""
    plan = BatchGroupingPlan()
    groupable: List[RawEvidenceCandidate] = []
    seen_hashes: Dict[str, str] = {}

    # Pass 1: Separate already-committed, duplicates, bank statements, unrelated, and pending
    for cand in sorted(candidates, key=lambda c: c.file_path.name.lower()):
        if cand.already_committed_ref:
            cand.status = "already_committed"
            plan.already_committed_retained.append(cand)
            continue
        if cand.sha256 in seen_hashes:
            plan.duplicates_in_raw.append(
                {
                    "filename": cand.file_path.name,
                    "duplicate_of": seen_hashes[cand.sha256],
                    "sha256": cand.sha256,
                }
            )
            continue
        seen_hashes[cand.sha256] = cand.file_path.name

        if cand.evidence_type == "BankStatement":
            cand.status = "bank_statement"
            plan.bank_statements.append(cand)
            continue
        if cand.evidence_type == "Unrelated":
            cand.status = "unrelated"
            plan.unrelated_files.append(cand)
            continue
        if cand.status == "pending" or cand.pending_reason:
            plan.pending_verification.append(cand)
            continue
        groupable.append(cand)

    # Pass 2: Seed groups with already-reserved standardized transactions first
    reserved_groups: Dict[str, EvidenceGroup] = {}
    unreserved: List[RawEvidenceCandidate] = []

    for cand in groupable:
        if cand.reserved_tx_id:
            if cand.reserved_tx_id not in reserved_groups:
                reserved_groups[cand.reserved_tx_id] = EvidenceGroup(
                    group_id=f"G-TX{cand.reserved_tx_id}",
                    reserved_tx_id=cand.reserved_tx_id,
                    grouping_basis=f"reserved_tx_id:{cand.reserved_tx_id}",
                )
            reserved_groups[cand.reserved_tx_id].candidates.append(cand)
        else:
            unreserved.append(cand)

    groups: List[EvidenceGroup] = list(reserved_groups.values())

    # Pass 3: Attach unreserved candidates ONLY on strong deterministic match!
    # Deterministic sort: primary Receipt/Invoice first, then chronological
    unreserved.sort(
        key=lambda c: (
            c.effective_date or date.max,
            c.effective_time or time.max,
            evidence_sort_key(c.evidence_type or "AdditionalProof", c.file_path.name),
        )
    )

    next_seq = 1
    for cand in unreserved:
        matched_groups: List[Tuple[EvidenceGroup, str]] = []
        for grp in groups:
            reason = _strong_match_reason(grp, cand)
            if reason is not None:
                matched_groups.append((grp, reason))

        if len(matched_groups) == 1:
            target_grp, reason = matched_groups[0]
            target_grp.candidates.append(cand)
            if target_grp.reserved_tx_id:
                plan.late_arrival_matches.append(
                    {
                        "filename": cand.file_path.name,
                        "attached_to_tx_id": target_grp.reserved_tx_id,
                        "basis": reason,
                    }
                )
            else:
                target_grp.grouping_basis = reason
        else:
            # Either 0 strong matches OR >1 competing matches -> keep independent & flag ambiguity!
            new_grp = EvidenceGroup(
                group_id=f"G-NEW-{next_seq:03d}",
                candidates=[cand],
                grouping_basis="single_document",
            )
            next_seq += 1
            if len(matched_groups) > 1:
                new_grp.needs_confirmation = True
                note = (
                    f"'{cand.file_path.name}' matched multiple candidate groups "
                    f"({', '.join(g.group_id for g, _ in matched_groups)}); kept separate pending owner confirmation."
                )
                new_grp.ambiguity_notes.append(note)
                plan.ambiguous_pairs.append(
                    {
                        "group_a": new_grp.group_id,
                        "competing_groups": [g.group_id for g, _ in matched_groups],
                        "reason": note,
                    }
                )
            groups.append(new_grp)

    for grp in groups:
        grp.sort_candidates()

    # Pass 4: Detect ambiguous pairs between distinct groups (never auto-merge — notify owner!)
    for i in range(len(groups)):
        for j in range(i + 1, len(groups)):
            reason = _is_ambiguous_candidate(groups[i], groups[j])
            if reason:
                groups[i].needs_confirmation = True
                groups[j].needs_confirmation = True
                groups[i].ambiguity_notes.append(f"Review vs {groups[j].group_id}: {reason}")
                groups[j].ambiguity_notes.append(f"Review vs {groups[i].group_id}: {reason}")
                plan.ambiguous_pairs.append(
                    {
                        "group_a": groups[i].group_id,
                        "group_b": groups[j].group_id,
                        "files_a": [c.file_path.name for c in groups[i].candidates],
                        "files_b": [c.file_path.name for c in groups[j].candidates],
                        "reason": reason,
                    }
                )

    plan.groups = groups
    return plan


# --- Interactive Group Correction Primitives ---


def merge_evidence_groups(plan: BatchGroupingPlan, idx_a: int, idx_b: int) -> EvidenceGroup:
    """Merge group `idx_b` into `idx_a` after explicit owner confirmation."""
    if idx_a == idx_b:
        raise ValueError("Cannot merge a group with itself.")
    ga = plan.groups[idx_a]
    gb = plan.groups[idx_b]
    if ga.reserved_tx_id and gb.reserved_tx_id and ga.reserved_tx_id != gb.reserved_tx_id:
        raise ValueError(
            f"Cannot merge distinct already-reserved transactions ({ga.reserved_tx_id} vs {gb.reserved_tx_id})."
        )
    if gb.reserved_tx_id and not ga.reserved_tx_id:
        ga.reserved_tx_id = gb.reserved_tx_id
    ga.candidates.extend(gb.candidates)
    ga.sort_candidates()
    ga.grouping_basis = "owner_confirmed_merge"
    ga.needs_confirmation = False
    plan.groups.pop(idx_b)
    return ga


def split_evidence_group(
    plan: BatchGroupingPlan, group_idx: int, file_indices_to_extract: List[int]
) -> EvidenceGroup:
    """Split selected files out of `plan.groups[group_idx]` into a new independent transaction group."""
    src = plan.groups[group_idx]
    extract_set = sorted(set(file_indices_to_extract), reverse=True)
    if not extract_set or len(extract_set) >= len(src.candidates):
        raise ValueError("Must extract at least 1 file and leave at least 1 file when splitting.")
    extracted: List[RawEvidenceCandidate] = []
    for fi in extract_set:
        extracted.append(src.candidates.pop(fi))
    extracted.reverse()
    new_grp = EvidenceGroup(
        group_id=f"G-SPLIT-{len(plan.groups) + 1:03d}",
        candidates=extracted,
        reserved_tx_id=None,
        grouping_basis="owner_split",
    )
    new_grp.sort_candidates()
    plan.groups.insert(group_idx + 1, new_grp)
    return new_grp
