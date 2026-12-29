# Money and Accounting — Operational & Accounting Rules

This document records the authoritative, finalized rules of the **Money and Accounting** system. Superseded designs (monthly folders, monthly workbooks, single-sheet-per-year workbooks, 20/21-column layouts, `RAW_001` intermediate filenames, permanent internal backups, and an HTML accounting dashboard) are intentionally excluded.

---

## 1. Core Architectural Principles

1. **Long-Term Independence**: The system operates fully offline without cloud AI, subscriptions, external APIs, or general-purpose language models.
2. **Deterministic Results**: Identical verified inputs must produce identical accounting outputs whether executed manually by the owner, by a 360M-parameter local language model, by a cloud AI, or by Python scripts alone.
3. **Role Separation**:
   - **Excel (`.xlsx`)** is the canonical accounting system.
   - **Individual Account Workbooks** are the authoritative source of truth.
   - **Master Workbooks** are one-way derived views generated deterministically from individual account workbooks.
   - **Python (`Raw.py` and `Transaction.py`)** performs deterministic workflows, validation, formatting, evidence packaging, and synchronization.
   - **PaddleOCR** performs local document recognition (`PP-OCR` for fast triage/naming, `PaddleOCR-VL` for detailed receipt/layout extraction).
   - **JSON** preserves structured supporting metadata alongside each transaction's HTML proof (never overriding Excel).
   - **HTML** preserves immutable, self-contained, lossless transaction evidence.
   - **AI** is an optional assistant, never the accounting authority.
4. **Portability**: All paths inside scripts, registry records, JSON files, and Excel hyperlinks are relative to the Money and Accounting root directory so the module continues working if relocated outside `Journal-Data`.
5. **Cross-Platform Open-Source Stack**: Every dependency is open-source and structured for both **Windows** and **CachyOS (Linux)** with separate local isolated Python environments and shared pretrained model weights.

---

## 2. Canonical Start Date & Accounting Scope

- **Authoritative per-ledger canonical start date**: Stored in `Account Registry.xlsx` (`System State` -> `Canonical Accounting Start Date`, strict ISO `YYYY-MM-DD`) and supplied explicitly by the owner during ledger initialization (`Transaction.py --command init-ledger --start-date YYYY-MM-DD`). No global calendar date or fallback date exists in production code.
- **Consistent inclusive cutoff**: Every consumer (Raw intake, ID reservation, transaction preview/posting, Excel readback, validation, Master sync, integrity verification/recovery, and all financial intelligence analytics) applies the identical inclusive cutoff `local_date >= Canonical Accounting Start Date` using the transaction's **actual local date** (never UTC date or an unconverted foreign bank date).
- Transactions occurring **on or after** the ledger's start date are **canonical**.
- Transactions occurring **before** the ledger's start date are **historical (non-canonical)**. They may be preserved with explicit non-numeric IDs (e.g., `H01`), but they must **never** consume canonical global transaction numbers, alter canonical opening balances, or distort canonical expenditure analysis.
- **Preserving existing ledgers & cutoff migration**: Before any write, saved registry settings are validated for compatibility. Missing or conflicting legacy settings are reported without mutating files. Changing an established start date requires an explicit, reconciled, owner-approved migration (`Transaction.py --command migrate-start-date --start-date YYYY-MM-DD --approve`); records are never silently reclassified and IDs are never renumbered.
- **Opening balances are not income.**
- **Strict currency isolation & ISO-4217 precision**: Every monetary balance is tracked strictly by individual account and ISO currency (`USD`, `EUR`, `GBP`, `JPY`, `KWD`, etc.) using native ISO-4217 minor-unit precision (`0` decimals for `JPY`/`KRW`, `3` decimals for `KWD`/`BHD`/`OMR`, `2` decimals default) consistently across math validation, Excel number formats, JSON sidecars, HTML proofs, and analytics. Currencies are never summed together directly.

---

## 3. Folder Structure & Account Lifecycle

### 3.1 Universal Account Structure

Every individual bank subaccount, e-wallet, multi-currency balance, and physical cash currency uses the exact same structure:

```text
<Account Folder>/
├── <YYYY>/
│   ├── <YYYY>.xlsx
│   ├── Transaction Evidence/
│   └── Bank Statements/
└── Z-Raw/
```

- **No monthly folders** and **no monthly workbooks**.
- **`Z-Raw/`** sits at the individual account level, outside the yearly folders. All unprocessed incoming receipts, screenshots, invoices, PDFs, and SMS proofs enter `Z-Raw/`.
- **Multi-transaction bank statements** belong in `<YYYY>/Bank Statements/` after processing and must never be attached as exclusive proof of a single transaction.

### 3.2 Account Registry (`Account Registry.xlsx`)

- `Account Registry.xlsx` is the permanent master index of all active and closed accounts.
- Every account receives a **permanent, never-reused Account ID** (`A001`, `A002`, ...).
- Scripts discover accounts dynamically from `Account Registry.xlsx`; account names and currencies are never permanently hardcoded into accounting logic.
- **Fresh ledger initialization**: A newly initialized ledger starts with **zero personal accounts** and **zero balances**. The owner adds their own bank, e-wallet, multi-currency, and physical cash accounts explicitly via Account Management.
- **Physical Cash**: Each currency (`USD`, `EUR`, `JPY`, or any ISO currency added by the owner) is an independent physical cash account. Holding a `0.00` balance does **not** close a cash currency account.
- **Opening a new account** requires: owner approval -> assign next permanent ID -> update `Account Registry.xlsx` -> create universal folder structure -> create yearly workbook from template -> record opening balance (when authorized) -> synchronize Master workbook.
- **Closing an account** requires: reconcile remaining balance -> owner approval -> mark status `Closed` and record closing date -> preserve folder and historical workbooks permanently (never delete or overwrite; a replacement bank receives a new Account ID). Reactivation is allowed only for the genuinely same account.

---

## 4. Universal Transaction & Item Numbering

- **Global sequential numbering**: First canonical transaction is `01`, then `02`, `03`, ..., `99`, `100`, etc. (minimum 2 digits zero-padded).
- Numbering **never resets** across banks, accounts, currencies, income cycles, or calendar years.
- Numbers are permanent and **never reused**. Late-discovered transactions receive the next available permanent ID while preserving their true historical local transaction date; finalized transactions are never renumbered.
- **Individual Item Numbering**:
  - Single unit / distinct items under Transaction `01`: `01.01`, `01.02`, `01.03`.
  - Multiple identical units of the same product: third level only when quantity > 1 (`01.02.01`, `01.02.02`).
  - The main transaction ID (`01`) appears on the **bold total row at the bottom** of the transaction table.
- **Internal transfers & explicit multi-leg events** between owned accounts share the **same main Transaction ID** across all participating accounts (with explicit symmetric multi-leg metadata `event_leg_count`, `event_leg_role`, and `event_account_ids` for N-leg events such as multi-currency wallet reloads with separately evidenced `Financial Charges` fees; unrelated records sharing an ID remain strictly rejected).
- **Repayments, reimbursements, refunds, money-in-transit arrivals, and separate cash movements** occurring at different times receive **separate Transaction IDs**.

---

## 5. Evidence Naming & `Raw.py` Behavior

### 5.1 Approved Filename Format

```text
<TransactionNumber>_<YYYY-MM-DD>_<HHMMSS>_Transaction<TransactionNumber>_<EvidenceSequence>-<EvidenceType>.<ext>
```

Example:

```text
01_2027-01-15_163000_Transaction01_01-Receipt.jpg
01_2027-01-15_163000_Transaction01_02-BankScreenshot.png
01_2027-01-15_163000_Transaction01_03-SMS.png
```

### 5.2 Evidence Ordering & Rules

- **Actual local transaction date and time** are used — never screenshot creation time or script runtime.
- Sorting order by sequence number:
  1. `Receipt` (or `Invoice`) first.
  2. `BankScreenshot` (or `PaymentConfirmation`) second.
  3. `SMS` third.
  4. `AdditionalProof` afterward.
- `Raw.py` runs lightweight `PP-OCR`, performs transaction-specific batch grouping (matching reserved transaction numbers, exact receipt/bank references, verified amounts, currency, merchant, and complementary timestamps — never merging unrelated or ambiguous receipts even if amounts and timestamps match), reserves global transaction numbers safely (persisted in registry/reservation state), renames recognized files **directly** to their final names **in place inside `Z-Raw/`**, and records original incoming filenames using portable relative metadata.
- No intermediate `RAW_001` naming scheme is used.
- If identity, local timestamp, or timezone conversion cannot be reliably established (including foreign bank timestamps that conflict with local travel location without a verified conversion), `Raw.py` leaves the file untouched as pending and requests verification rather than guessing.
- `Raw.py` is idempotent: already-compliant files and already-committed retained evidence are never renamed again or double-reserved.
- `Raw.py` never edits canonical Excel workbooks, never commits transactions, never moves files out of `Z-Raw/`, and never deletes files.
- **Interactive Batch Review (`Transaction.py`)**: Each evidence group in `Z-Raw/` is reviewed, corrected, approved, and committed independently (with interactive merge/split/exclude editing before finalization). Unrelated files remain untouched.
- **Bank Statements**: Multi-transaction bank statements are processed through a dedicated verified workflow checking institution, account, statement period, relevant year(s), SHA-256 duplicate status, multi-year span handling (filed once without duplication and cross-referenced rather than defaulting to the current year), and explicit owner approval. Once finalized under `<YYYY>/Bank Statements/`, bank statements are protected by the same immutability rule as finalized HTML proofs and never overwritten.

---

## 6. Date, Time, Country & Location Rules

- **Country** = the country where the owner was **physically located** when the transaction occurred (not the bank's registration country).
- Preserve all available fields in JSON: original bank timestamp, bank timezone, local transaction timestamp, local timezone, UTC offset, actual country, verified GPS coordinates, and verified location name.
- **Excel display**: Actual local date (`DD/MM/YYYY`), actual local 12-hour time with `AM`/`PM` (`h:mm AM/PM`) when exact (blank cell for `date_only`, plain text range such as `2:00 PM - 4:30 PM` for `time_range`; filenames use `HHMMSS`, `HHMMSS-HHMMSS`, or `TIMEUNKNOWN`), and prominent Country text.
- **Zero Unsafe Defaults & Cutoff Review**: Unknown dates (never `today`), unknown times (never `00:00:00`, `12:00:00`, or `23:59:59` as observed timestamps — internal ordering rules never appear as observed times), unknown taxes (never `0.00` — explicitly distinguished among *verified amount*, *confirmed 0.00 / exempt*, *not applicable*, and *unknown*), uninitialized opening balances (never `0.00`), unknown physical countries, unknown exchange rates, and unknown income cycles are **never** silently fabricated. If date or timezone uncertainty spans the ledger's `Canonical Accounting Start Date`, posting and raw reservation hold the item for review until its local accounting date is established.
- Journal travel data (`../Travel/Location-Timeline.json`, read-only if present) may assist country/timezone verification, but verified transaction-specific evidence always overrides travel-history inference. Local timestamps are **never** treated as UTC unless explicitly verified as UTC; UTC conversion requires a verified timezone or UTC offset, and multi-country travel transition dates without a verified offset are flagged as ambiguous for owner confirmation.
- Online purchases must never assume the merchant's physical location.
- Authorization time, settlement time, and screenshot creation time must never be conflated. Unknown fields remain blank/`null` until verified.

---

## 7. Canonical Excel Layout & Formulas

### 7.1 Worksheet Organization

- One yearly workbook per account (`<YYYY>.xlsx`) and one yearly Master workbook (`Master Records/<YYYY>/<YYYY>.xlsx`).
- Each confirmed **income cycle** receives its own worksheet inside the yearly workbook.
- No VBA macros or proprietary spreadsheet extensions; full compatibility with Microsoft Excel and LibreOffice Calc.

### 7.2 Approved 10-Column Structure (Margin + 9 Data Columns)

| Column | Header / Role |
|---|---|
| `A` | Visual connection margin (narrow; cell borders draw vertical/branch links between related transactions) |
| `B` | Transaction ID |
| `C` | Date / Time / Country |
| `D` | Account |
| `E` | Category / Subcategory |
| `F` | Description |
| `G` | Price |
| `H` | Balance |
| `I` | Location |
| `J` | Transaction Proof |

### 7.3 Strict Three-Row Item Block (No Multiline Cell Packing)

Every item and the bottom transaction total occupies **three actual Excel rows**:

| Column | Row 1 | Row 2 | Row 3 |
|---|---|---|---|
| `B` Transaction ID | Item ID (or Main ID on total row) | Empty | Empty |
| `C` Date / Time / Country | Real Excel Date (`dd/mm/yyyy`) | Real Excel Time (`h:mm AM/PM`) | Country (visually prominent) |
| `D` Account | Account display name | Empty | Empty |
| `E` Category / Subcategory | Main Category | Subcategory | Empty |
| `F` Description | Product / Total description | Empty (or FX/Tax note if applicable) | Empty |
| `G` Price | Final Price (numeric formula) | Pre-tax Item Price (numeric) | Tax Amount (numeric) |
| `H` Balance | Running Balance (numeric formula) | Empty | Empty |
| `I` Location | GPS Coordinates | Location Name | Empty |
| `J` Transaction Proof | Hyperlink displaying available evidence names only | Empty | Empty |

### 7.4 Transaction Table Structure & Formatting

- Top of worksheet: Merged Year heading (`<YYYY> TRANSACTIONS`) and merged Income-Cycle heading (`<Start Date> – <End Date>`).
- Each transaction block begins with 3 heading rows (merged label in `B:F`, independent numeric amount cell in `G` or `H`):
  1. `TRANSACTION <ID> — <TITLE>` | Verified Transaction Amount (numeric)
  2. `Balance Before Transaction` | Formula referencing previous transaction's Balance After (or opening balance cell)
  3. `Balance After Transaction` | Formula (`Balance Before ± Verified Amount`)
- Followed by the transaction's own column header row (`B:J`).
- Followed by 3-row item blocks, then the **bold 3-row transaction total at the bottom** (never at the top).
- Followed by any **settlement / obligation supplementary rows** (using structured cells for numeric obligation, settled amount, and remaining formula so Excel tracks balances independently of AI).
- Separated from the next transaction by **two completely empty rows**.
- **Subdued table colour coding**:
  - Incoming transactions: soft green.
  - Outgoing transactions: soft red.
  - Transfers (mixed/internal/FX): soft blue overall, with outgoing/incoming rows subtly distinguished.
  - Non-monetary events (e.g., physical gifts, friend-paid purchases with no account cash movement): soft grey.
- **Settlement row colour coding**:
  - Orange: `UNRESOLVED`
  - Yellow: `PARTIALLY RESOLVED`
  - Green: `RESOLVED`
  - Red: `WRITTEN OFF` / `FORFEITED`
  - Grey: `TREAT` / `NO REPAYMENT REQUIRED`

### 7.5 Native Formulas & Independent Validation

- Item final price: `=G<pretax_row>+G<tax_row>` (with explicit discount/adjustment handling when present).
- Running balances:
  - Outgoing item 1: `=<BalanceBeforeCell>-G<item1_final_row>`
  - Subsequent outgoing items: `=H<prev_item_row>-G<curr_item_final_row>`
  - Incoming items add (`+`) instead of subtract (`-`).
  - Non-monetary items carry balance unchanged (`=<BalanceBeforeCell>`).
- Bottom total row:
  - Final Total: `=SUM(...)` over individual item final price cells.
  - Pre-tax Subtotal: `=SUM(...)` over individual item pre-tax cells.
  - Total Tax: `=SUM(...)` over individual item tax cells.
  - Total Running Balance: references the final item's running balance cell.
- **Independent checks before commit** (8 separately tracked values — receipt subtotal, receipt tax total, receipt final total, bank deduction, calculated subtotal, calculated tax, calculated final total, and actual account-currency deduction — never circularly copied from one source):
  1. Calculated item subtotal matches verified receipt subtotal.
  2. Calculated tax matches verified receipt tax.
  3. Calculated final total matches verified receipt final total and transaction heading verified amount (for same-currency purchases).
  4. Final item running balance matches heading `Balance After Transaction`.
  5. Receipt final total matches independently extracted bank deduction where in the same currency (for foreign-currency purchases, merchant-currency items reconcile against the merchant receipt total while account-currency balances reconcile against the actual bank deduction without requiring cross-currency equality).
  6. Previous transaction's `Balance After` equals current transaction's `Balance Before` for the same account.
- **Recalculation Verification**: Because OpenPyXL writes formulas without evaluating them, the system validates every formula using a built-in deterministic `Decimal` Excel formula evaluator AND invokes headless LibreOffice Calc (`soffice --headless` with an isolated user profile) whenever installed to cross-verify calculated cached values. Microsoft Excel compatibility relies on standard OpenXML formulas and formatting without VBA/proprietary extensions (natively verified via LibreOffice Calc `26.8.3.1` on Windows; Microsoft Excel has not been natively executed on the development workstation).

---

## 8. Taxes, Discounts & Foreign-Currency Purchases

- **Never assume a universal tax rate.** Always use actual verified receipt tax data.
- Support tax-exclusive, tax-inclusive, mixed tax rates, tax-exempt items, unknown tax (`null` — never fabricated), discounts, service charges, and receipt rounding adjustments.
- When receipt-level tax or a foreign-currency bank debit must be allocated across items, use deterministic largest-remainder rounding (`Decimal`, 2 decimal places) so the sum of allocated item amounts equals the verified bank deduction exactly.
- For **foreign-currency purchases**, preserve original purchase currency/amount in the description/supplementary row and JSON, while updating the account's `Price` and `Balance` columns in the **account's debited currency** using the actual bank deduction.

---

## 9. Shared Payments, Loans, Gifts, Deposits, Subscriptions & Transfers

- Chronologically distinct movements always stay **separate transactions** with their own Transaction IDs.
- No separate "Linked ID" column is added; relationships use transaction IDs, settlement rows, and left-margin (`Column A`) cell-border visual connectors (plus clickable cross-sheet/cross-workbook hyperlinks when relationships span worksheets or years).
- **Shared payments**:
  - *Owner pays first*: Record full outgoing cash movement; add `UNRESOLVED` settlement row for friend's share. Reimbursement later is a separate incoming transaction (not income) and updates the original settlement row (`PARTIALLY RESOLVED` or `RESOLVED`).
  - *Friend pays in advance*: Record incoming advance with `UNRESOLVED — Holding <X> on behalf of <Name>`. Later purchase updates remaining held balance.
  - *Friend pays on owner's behalf*: Record non-monetary purchase (account balance unchanged, grey table) with `UNRESOLVED — I owe <Name> <X>`. Later repayment settles the obligation without double-counting the expense.
  - Weighted item shares and receipts paid by multiple participants preserve the per-item amounts and payer/owed-share detail with the canonical Excel transaction. Outstanding amounts owed by the owner remain part of personal spend until repaid.
  - *Treating a friend*: Mark `TREAT — <Name>. No repayment expected.` (grey settlement row; no debt created).
- **Unlimited partial repayments**: Tracked via structured settlement records and dynamically appended settlement ledger lines without pre-reserving blank rows.
- **Loans**: Lent/borrowed principal and principal repayments are neither income nor expenditure.
- **Gifts**: Monetary gifts adjust balance; non-monetary/physical gifts use grey non-monetary tables with zero balance change.
- **Refundable Deposits**: Tracked as recoverable receivables (when paid, including when bundled inside a single bank debit alongside an expense such as rent so only the expense enters spending while the deposit tracks separately as `deposit_recoverable`) or repayable liabilities (when received). Returned deposits settle the obligation; forfeited deposits record the realized loss.
- **Shared Subscriptions**: Each billing cycle is tracked independently with advance/post-payment friend contributions and partial settlement support.
- **Pending vs Posted Refunds & Declined Payments**: An expected refund (`refund_pending`, non-monetary) makes zero change to available cash or posted spending until a verified `refund_full`/`refund_partial` is posted once, settling the pending obligation and linking to the original purchase/item(s) so unrefunded items and separate coupons remain spent. Declined or failed payment attempts are rejected with zero posted movement and zero canonical ID consumption.
- **Money in Transit via Mixed-Use Accounts & Attribution**: Funds routed through an external/mixed-use intermediary account record only the owner's verified amount in transit (`money_in_transit_sent` / `money_in_transit_received` as linked events) and exclude the intermediary's unowned balance from owner balances and spendable cash. Displayed bank recipient names alone are insufficient economic attribution; settlements routed through an intermediary require explicit confirmed attribution.
- **Internal Transfers, Multi-Leg Events, ATM Withdrawals, Cash Deposits & Currency Conversions**: Principal is neither income nor expenditure; separately evidenced conversion/bank fees are classified under `Financial Charges`.
- **Distinct Account Classes (Cash vs Liabilities vs Restricted Value vs Escrow)**: `Credit Card` (liability or positive card credit balance), `Restricted Credit` (store credits and gift cards), and `Escrow` accounts are tracked strictly apart from spendable bank/e-wallet/physical-cash balances so liabilities and restricted credits never inflate spendable cash.
- **Pending Card Authorizations & Statement Reconciliation Checkpoints**: Authorization holds affect only the available-cash estimate. They do not reduce posted cash or spending. A capture is applied with the owner-approved transaction commit and must match a canonical posted outgoing debit, account, currency, hold link, amount, and posting date. Confirmed tips and final-versus-partial capture are bound into the approval. Partial captures retain only the unconsumed authorization; final capture, void, or expiry releases the remainder. Captures after expiry or void require an owner-approved late-capture flag. Pending-store and registry-hash writes are journaled, included in commit rollback/recovery, and replayed idempotently. The CLI and manual manager can record/view/void/expire holds; capture resolves through the approved transaction workflow. Statement CSV/PDF imports validate closing and running balances independently (refusing certification when rows or closing balances are missing), support many-to-one and one-to-many owner-approved reconciliation allocations, and flag affected checkpoints whenever a late-discovered debit or auditable posted correction (`correct-tx`) modifies an already-reconciled period.
- **Idempotency, Sync-Conflict, Lock & Stale-Registry Guards**: Commit retries carrying a `--request-id` replay safely after timeouts without double-posting; competing cloud-sync snapshots (`--expected-ledger-revision` / `--expected-registry-sha256` and conflict files), open/locked Excel or LibreOffice workbooks (`~$`, `.~lock.#`, OS locks), and restored older Account Registries behind newer canonical workbooks fail safely before any partial write. Moved-folder proof hyperlinks and offline HTML-proof + JSON extraction are supported via `repair-proof-links` and `recover-from-proof`.

---

## 10. Income Cycles

- Cycles follow **Regular Allowance** receipts (not calendar months).
- Incoming funds always prompt for classification (`Regular Allowance`, `Additional Allowance`, `Gift`, `Reimbursement`, `Advance Payment`, `Loan Received`, `Refund`, `Internal Transfer`, `Deposit Returned`).
- Only when **Regular Allowance** is chosen **and** the owner explicitly confirms starting a new cycle does the system close the prior cycle, create the new worksheet, carry forward balances, preserve all unresolved obligations/loans/deposits, and continue global transaction numbering.

---

## 11. One-Way Master Synchronization & Excel Canonicality

- Individual account `.xlsx` workbooks are the **sole canonical source** of financial transactions, balances, and settlement states. Master synchronization, settlement discovery, and integrity verification parse canonical `.xlsx` workbooks directly (including hand-authored transactions with no JSON sidecar).
- Master workbook (`Master Records/<YYYY>/<YYYY>.xlsx`) is rebuilt deterministically from all canonical individual account workbooks registered in `Account Registry.xlsx` (both active and closed accounts) using atomic file replacement.
- Financial JSON sidecars are generated, reconciled, or regenerated directly from canonical Excel whenever missing, corrupted, or out of sync after manual canonical Excel edits. Non-financial metadata stored only in JSON (such as original OCR output, evidence SHA-256 hashes, and owner approval records) is preserved when intact, recovered from linked HTML proofs where possible, and explicitly marked as unavailable when missing.
- Transactions appear chronologically with their own account name, currency, running account balance (never cross-currency summed), settlement rows, visual connectors, and working relative proof hyperlinks.
- Internal transfers sharing a Transaction ID across two owned accounts are consolidated cleanly without duplicating the financial event.
- If a manual edit to the Master workbook is detected (via stored SHA-256 fingerprint of the last generated Master workbook), synchronization halts and alerts the owner rather than silently overwriting manual changes.

---

## 12. JSON Sidecars & Self-Contained Immutable HTML Proofs

### 12.1 Storage Location

Stored side-by-side inside the account's `<YYYY>/Transaction Evidence/` folder (no separate JSON directory):

```text
<Account>/<YYYY>/Transaction Evidence/
├── 01_2027-01-15_163000_Transaction01.json
└── 01_2027-01-15_163000_Transaction01_Proof.html
```

### 12.2 JSON Sidecars

- Monetary fields are stored as exact decimal strings (never IEEE-754 floats) to eliminate rounding drift.
- Excel remains authoritative; if Excel and JSON diverge, verification flags the mismatch and reconciles from Excel after review.
- JSON may be updated when settlements or approved metadata change.

### 12.3 Self-Contained Immutable HTML Proofs

- Contains all original evidence files **embedded losslessly as Base64 data with SHA-256 checksums** so the file works 100% offline.
- Evidence section order: (1) Receipt/Invoice, (2) Bank Screenshot / Payment Confirmation, (3) SMS Proof, (4) Additional Proof.
- **Images**: Embedded losslessly in original format/resolution.
- **PDFs (Complete Multi-Page Support)**: Original PDF embedded losslessly for byte-exact extraction, accompanied by an offline embedded PDF viewer **and** offline rendered page PNG previews (generated via PyMuPDF) for **all pages** (never silently truncated at 10 or 20 pages; OCR and HTML metadata always report `total_pages`, `processed_pages`, `skipped_pages`, and completeness).
- **Byte-Exact Extraction**: Built-in offline JavaScript extraction button for every file reconstructs the exact original bytes (`SHA-256` verified against original file before commit).
- **Excel Hyperlink**: `Transaction Proof` cell displays **only** the available evidence type labels (e.g., `Receipt, Bank Screenshot, SMS`) linked directly to the relative HTML file — never generic phrases like "Open HTML".
- **Immutability**: Once finalized and placed in `Transaction Evidence/`, an HTML proof file is **never modified, renamed, overwritten, relocated, or deleted** by scripts. Read-only integrity verification checks existence, placement, hash, and extraction only.
- **Genuine Owner Approval Separation**: Preparation, review, commit approval, commit execution, deletion approval, and deletion execution are separated into explicit stages. Approvals are persisted records bound via SHA-256 to the exact reviewed payload and evidence hashes (any post-approval change invalidates approval). AI CLI automation cannot supply self-approval boolean flags.
- **Centralized 13-Step Raw File Deletion**: All raw-file deletions route exclusively through one centralized validator (`evidence_cleanup.py`) which verifies: (1) exact current path, (2) containment inside an approved `Z-Raw/` folder (blocking `..` traversal, symlinks, and NTFS junctions/reparse points), (3) current SHA-256 hash, (4) finalized HTML existence, (5) lossless byte extraction from HTML, (6) extracted-bytes vs original SHA-256 match, (7) canonical Excel record, (8) Master workbook record, (9) transaction JSON consistency, (10) working Excel hyperlink, (11) explicit persisted owner approval for that exact file and HTML hash, (12) persistent approval recording, and (13) an immediate pre-`unlink()` SHA-256 recheck so a modified file is never deleted. If deletion is declined or postponed, raw files stay in `Z-Raw/` and can be cleaned up later via the dedicated delayed cleanup menu without recommitting.

---

## 13. Recovery, Temporary Rollback & Error Handling

- **No permanent internal backups** (Digital Brain uses external backups).
- Only temporary rollback copies and atomically written JSON processing checkpoints (using portable project-relative paths) are stored in `Scripts/Z-Temporary/` during active execution, and deleted **only after final read-only verification succeeds**.
- Fine-grained checkpoint states track every destructive or mutating boundary: `RENAMING`, `RESERVING`, `STAGED`, `HTML_STAGED`, `CANONICAL_UPDATED`, `COUNTERPARTY_UPDATED`, `SETTLEMENTS_UPDATED`, `JSON_UPDATED`, `MASTER_SYNCHRONIZED`, `VERIFIED_PRE_CLEANUP`, `DELETION_APPROVED`, `DELETING_RAW`, `CLEANING_TEMP`, `COMPLETED`.
- **Safe Rollback Preservation**: If rollback encounters any error (e.g., locked workbook or permission error), all remaining rollback copies and checkpoints are strictly preserved rather than destroyed. If an original raw file has already been deleted prior to an interruption, rollback **never** removes the finalized HTML proof copy.
- **Interruption Recovery Protocol**: If Transaction *N* was interrupted, the recovery engine **first verifies Transaction *N-1*** (canonical Excel record, balance continuity, JSON consistency, HTML SHA-256 integrity, placement, and Master sync). If *N-1* fails verification, recovery **halts** and inspects the entire affected sequence, reporting every corrupted transaction rather than silently proceeding past unresolved corruption. Permanent transaction numbers are never reused.
- **Locking & Concurrency**: A lock file inside `Scripts/Z-Temporary/` prevents concurrent script mutations. All critical workbooks, JSON records, checkpoints, and HTML proofs use atomic staging + `os.replace()`. Open/locked Excel workbooks, permission errors, missing dependencies, corrupted files, duplicate SHA-256 evidence, and formula/balance mismatches halt the affected operation cleanly without data loss.

---

## 14. Owner-Supplied Setup Decisions Before Live Accounting Begins

Before recording live transactions in any new ledger, the owner explicitly chooses and confirms:

1. **Authoritative Canonical Accounting Start Date** (`YYYY-MM-DD`, inclusive) and optional **Ledger Default Timezone** (IANA name such as `UTC`, `America/New_York`, or `Asia/Tokyo`) during `init-ledger`.
2. **Registered accounts & currencies** (added explicitly via Account Management; fresh ledgers start empty).
3. **Actual opening balances** and **actual opening dates** for each active account and currency.
4. **Initial income cycle** name and exact **start/end dates**.
5. **Cross-year income-cycle policy** (whether a cycle crossing Dec–Jan lives wholly in the start year's workbook, wholly in the end year's workbook, or splits with carry-forward links — the architecture supports cross-workbook references for any policy).
6. **Historical (pre-cutoff) transaction ID convention** (non-numeric IDs such as `H01` or `PRE-001`; historical records stay strictly isolated from canonical numbering).
7. **Optional category customizations** in `Money and Accounting - Categories and Subcategories.md`.
8. **External backup root** configured prior to authorizing any irreversible raw-evidence deletion.
