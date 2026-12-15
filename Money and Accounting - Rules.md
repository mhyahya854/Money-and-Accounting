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

- **Canonical accounting start date**: **21 December 2026, inclusive** (`2026-12-21`).
- Transactions occurring **on or after 21 December 2026** (based on the **actual local transaction date**) are **canonical**.
- Transactions occurring **before 21 December 2026** are **historical (non-canonical)**. They may be preserved, but they must **never** consume canonical global transaction numbers, alter canonical opening balances, or distort canonical expenditure analysis.
- **Opening balances are not income.**
- **Strict currency isolation**: Every monetary balance is tracked strictly by individual account and currency (`SAR`, `MYR`, `PKR`, etc.). Currencies are never summed together directly.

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
- **Physical Cash**: Each currency (`SAR`, `MYR`, `PKR`, and any future currency) is an independent physical cash account. Holding a `0.00` balance does **not** close a cash currency account.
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
- **Internal transfers** between owned accounts share the **same main Transaction ID** across both affected accounts.
- **Repayments, reimbursements, refunds, and separate cash movements** occurring at different times receive **separate Transaction IDs**.

---

## 5. Evidence Naming & `Raw.py` Behavior

### 5.1 Approved Filename Format

```text
<TransactionNumber>_<YYYY-MM-DD>_<HHMMSS>_Transaction<TransactionNumber>_<EvidenceSequence>-<EvidenceType>.<ext>
```

Example:

```text
01_2026-12-26_163000_Transaction01_01-Receipt.jpg
01_2026-12-26_163000_Transaction01_02-BankScreenshot.png
01_2026-12-26_163000_Transaction01_03-SMS.png
```

### 5.2 Evidence Ordering & Rules

- **Actual local transaction date and time** are used — never screenshot creation time or script runtime.
- Sorting order by sequence number:
  1. `Receipt` (or `Invoice`) first.
  2. `BankScreenshot` (or `PaymentConfirmation`) second.
  3. `SMS` third.
  4. `AdditionalProof` afterward.
- `Raw.py` runs lightweight `PP-OCR`, reserves global transaction numbers safely (persisted in registry/reservation state), renames recognized files **directly** to their final names **in place inside `Z-Raw/`**, and records original incoming filenames in processing metadata.
- No intermediate `RAW_001` naming scheme is used.
- If identity or timestamp cannot be reliably established, `Raw.py` leaves the file untouched as pending and requests verification rather than guessing.
- `Raw.py` is idempotent: already-compliant files are never renamed again or double-reserved.
- `Raw.py` never edits canonical Excel workbooks, never commits transactions, never moves files out of `Z-Raw/`, and never deletes files.

---

## 6. Date, Time, Country & Location Rules

- **Country** = the country where the owner was **physically located** when the transaction occurred (not the bank's registration country).
- Preserve all available fields in JSON: original bank timestamp, bank timezone, local transaction timestamp, local timezone, UTC offset, actual country, verified GPS coordinates, and verified location name.
- **Excel display**: Actual local date (`DD/MM/YYYY`), actual local 12-hour time with `AM`/`PM` (`h:mm AM/PM`), and prominent Country text.
- Journal travel data (`../Travel/Location-Timeline.json`, read-only if present) may assist country/timezone verification, but verified transaction-specific evidence always overrides travel-history inference.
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

- Top of worksheet: Merged Year heading (`2026 TRANSACTIONS`) and merged Income-Cycle heading (`<Start Date> – <End Date>`).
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
- **Independent checks before commit**:
  1. Calculated item subtotal matches verified receipt subtotal.
  2. Calculated tax matches verified receipt tax.
  3. Calculated final total matches transaction heading verified amount.
  4. Final item running balance matches heading `Balance After Transaction`.
  5. Receipt total matches bank deduction where in the same currency (or verified FX allocation matches exact account debit to the smallest currency unit with deterministic remainder assignment).
  6. Previous transaction's `Balance After` equals current transaction's `Balance Before` for the same account.
- **Recalculation Verification**: Because OpenPyXL writes formulas without evaluating them, the system validates every formula using a built-in deterministic `Decimal` Excel formula evaluator AND invokes headless LibreOffice Calc (`soffice --headless`) whenever installed to cross-verify calculated cached values.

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
  - *Treating a friend*: Mark `TREAT — <Name>. No repayment expected.` (grey settlement row; no debt created).
- **Unlimited partial repayments**: Tracked via structured settlement records and dynamically appended settlement ledger lines without pre-reserving blank rows.
- **Loans**: Lent/borrowed principal and principal repayments are neither income nor expenditure.
- **Gifts**: Monetary gifts adjust balance; non-monetary/physical gifts use grey non-monetary tables with zero balance change.
- **Refundable Deposits**: Tracked as recoverable receivables (when paid) or repayable liabilities (when received). Returned deposits settle the obligation; forfeited deposits record the realized loss.
- **Shared Subscriptions**: Each billing cycle is tracked independently with advance/post-payment friend contributions and partial settlement support.
- **Refunds**: Linked to the original purchase/item and reduce net expenditure rather than creating ordinary income.
- **Internal Transfers, ATM Withdrawals, Cash Deposits & Currency Conversions**: Neither income nor expenditure; conversion/bank fees are separately classified under `Financial Charges`.

---

## 10. Income Cycles

- Cycles follow **Regular Allowance** receipts (not calendar months).
- Incoming funds always prompt for classification (`Regular Allowance`, `Additional Allowance`, `Gift`, `Reimbursement`, `Advance Payment`, `Loan Received`, `Refund`, `Internal Transfer`, `Deposit Returned`).
- Only when **Regular Allowance** is chosen **and** the owner explicitly confirms starting a new cycle does the system close the prior cycle, create the new worksheet, carry forward balances, preserve all unresolved obligations/loans/deposits, and continue global transaction numbering.

---

## 11. One-Way Master Synchronization

- Master workbook (`Master Records/<YYYY>/<YYYY>.xlsx`) is rebuilt deterministically from all canonical individual account workbooks registered in `Account Registry.xlsx` (both active and closed accounts).
- Transactions appear chronologically with their own account name, currency, running account balance (never cross-currency summed), settlement rows, visual connectors, and working relative proof hyperlinks.
- Internal transfers sharing a Transaction ID across two owned accounts are consolidated cleanly without duplicating the financial event.
- If a manual edit to the Master workbook is detected (via stored SHA-256 fingerprint of the last generated Master workbook), synchronization halts and alerts the owner rather than silently overwriting manual changes.

---

## 12. JSON Sidecars & Self-Contained Immutable HTML Proofs

### 12.1 Storage Location

Stored side-by-side inside the account's `<YYYY>/Transaction Evidence/` folder (no separate JSON directory):

```text
<Account>/<YYYY>/Transaction Evidence/
├── 01_2026-12-26_163000_Transaction01.json
└── 01_2026-12-26_163000_Transaction01_Proof.html
```

### 12.2 JSON Sidecars

- Monetary fields are stored as exact decimal strings (never IEEE-754 floats) to eliminate rounding drift.
- Excel remains authoritative; if Excel and JSON diverge, verification flags the mismatch and reconciles from Excel after review.
- JSON may be updated when settlements or approved metadata change.

### 12.3 Self-Contained Immutable HTML Proofs

- Contains all original evidence files **embedded losslessly as Base64 data with SHA-256 checksums** so the file works 100% offline.
- Evidence section order: (1) Receipt/Invoice, (2) Bank Screenshot / Payment Confirmation, (3) SMS Proof, (4) Additional Proof.
- **Images**: Embedded losslessly in original format/resolution.
- **PDFs**: Original PDF embedded losslessly for byte-exact extraction, accompanied by an offline embedded PDF viewer **and** offline rendered page PNG previews (generated via PyMuPDF) so viewing works in every browser offline even when native `<embed>`/`<iframe>` PDF rendering is restricted.
- **Byte-Exact Extraction**: Built-in offline JavaScript extraction button for every file reconstructs the exact original bytes (`SHA-256` verified against original file before commit).
- **Excel Hyperlink**: `Transaction Proof` cell displays **only** the available evidence type labels (e.g., `Receipt, Bank Screenshot, SMS`) linked directly to the relative HTML file — never generic phrases like "Open HTML".
- **Immutability**: Once finalized and placed in `Transaction Evidence/`, an HTML proof file is **never modified, renamed, overwritten, relocated, or deleted** by scripts. Read-only integrity verification checks existence, placement, hash, and extraction only.
- **Raw File Deletion**: Original files in `Z-Raw/` are deleted **only** after lossless embedding, SHA-256 extraction verification, preview opening, and **explicit owner approval**.

---

## 13. Recovery, Temporary Rollback & Error Handling

- **No permanent internal backups** (Digital Brain uses external backups).
- Only temporary rollback copies and JSON processing checkpoints are stored in `Scripts/Z-Temporary/` during active execution, and deleted automatically only after full completion and final read-only verification.
- Checkpoint states explicitly distinguish: `DISCOVERED` -> `STAGED` -> `COMMITTED` -> `SYNCHRONIZED` -> `EVIDENCE_APPROVED` -> `COMPLETED`.
- **Interruption Recovery Protocol**: If Transaction *N* was interrupted, the recovery engine **first verifies Transaction *N-1*** (canonical Excel record, balance continuity, JSON consistency, HTML SHA-256 integrity, placement, and Master sync). If *N-1* is invalid, it walks backward until a verified healthy anchor is established before recovering or rolling back *N*.
- **Locking & Concurrency**: A lock file inside `Scripts/Z-Temporary/` prevents concurrent script mutations. Open/locked Excel workbooks, permission errors, missing dependencies, corrupted files, duplicate SHA-256 evidence, and formula/balance mismatches halt the affected operation cleanly without data loss.

---

## 14. Decisions Deferred Until Actual Accounting Begins

The following items are intentionally **not** finalized during system development and remain open for explicit owner approval before live accounting begins:

1. **Actual opening balances** for every active account and currency.
2. **Actual opening dates** for existing accounts in `Account Registry.xlsx`.
3. **Initial income cycle** name and exact **start/end dates**.
4. **Final cross-year income-cycle policy** (whether a cycle crossing Dec–Jan lives wholly in the start year's workbook, wholly in the end year's workbook, or splits with carry-forward links — the current architecture supports cross-workbook references so any policy can be activated cleanly).
5. **Historical (pre-21 December 2026) transaction numbering convention** (e.g., `H01` or `PRE-001`; historical records are currently isolated from canonical numbering).
6. **Provisional `Refundable Deposits` category naming** in `Money and Accounting - Categories and Subcategories.md`.
7. **Authorization to begin actual personal accounting**, ingest real receipts/evidence, and approve real raw-evidence deletion.
8. **Optional future HTML accounting dashboard** (explicitly excluded from this development phase).
