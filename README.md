# Money and Accounting

A durable, self-contained, local-first personal accounting system designed to run offline for decades across **Windows** and **CachyOS (Linux)** with zero dependence on cloud AI, subscriptions, or proprietary extensions.

- **Excel (`.xlsx`)** is the canonical accounting system (individual account workbooks are authoritative; Master workbooks and financial JSON sidecars are derived/reconciled directly from Excel).
- **Python (`Scripts/Raw.py` and `Scripts/Transaction.py`)** executes deterministic accounting, validation, evidence packaging, synchronization, rollback, and recovery.
- **PaddleOCR (`v3.8.0`)** runs locally (`PP-OCR` for fast triage/naming, `PaddleOCR-VL-1.8` for layout/receipt parsing and automatic item extraction across complete multi-page PDFs).
- **JSON** stores structured supporting records beside each transaction's evidence (reconciled from canonical Excel; preserves non-financial metadata such as OCR transcripts and evidence hashes when available).
- **HTML** preserves lossless, immutable, 100% offline transaction proofs with byte-exact file extraction and complete multi-page PDF previews.
- **AI is optional**: identical verified inputs produce identical accounting results whether operated manually, by a 360M-parameter local model, by a cloud AI, or by Python scripts alone.

> **Multi-User Generic Ledger Setup:** A fresh clone contains **no personal accounts, opening balances, currencies, time zones, or embedded start dates**. Every owner initializes their own local ledger with an explicit ISO `YYYY-MM-DD` Canonical Accounting Start Date (`Transaction.py --command init-ledger --start-date YYYY-MM-DD`), adds their own accounts, and keeps all live financial workbooks strictly local (gitignored and guarded by `.githooks/pre-commit`).
>
> **Verification Scope & Platform Boundaries:** Automated test suites (**`223/223` passing** on code SHA `5d684ff75ab2e32a392e023c59c46544be073b0c`, up from `206/206` on baseline `67fd17260cd7ac32c5ae79600a7ca6aca986606d`, covering all `120/120` real-life scenarios in `SCENARIO_MATRIX_120.md`), real offline local `PP-OCR` / `PaddleOCR-VL-1.8-0.9B` end-to-end checks, isolated offline Windows `.venv` reconstruction, formula recalculation & visual rendering via open-source **LibreOffice Calc (`26.8.3.1`)**, and the `800,000`-transaction / `30`-year isolated stress suite (`5d684ff75ab2e32a392e023c59c46544be073b0c`: `800,000` distinct events / `860,054` ledger legs including `11,976` 3-leg multi-currency events + representative Batch A–D lifecycle verification in `4,176.74s` with `0` errors) have been verified on **Windows x64 + LibreOffice Calc**. Microsoft Excel is not installed on the verification workstation and has not been natively executed, and native CachyOS installation/execution remains untested on a booted CachyOS machine (offline package manifests and `setup_cachyos.sh` are preserved and checksum-verified). Software fault-injection tests verify process interruption, checkpoint ordering, rollback, retry, and restart rather than physical power-loss durability (`_fsync_directory` performs `os.fsync(dir_fd)` on POSIX and is a no-op on Windows `nt`).

---

## Folder Structure

```text
Money and Accounting/
├── .gitignore
├── .githooks/pre-commit
├── README.md
├── Money and Accounting - Rules.md
├── Money and Accounting - Categories and Subcategories.md
├── Account Registry.xlsx                    # Local only (created by init-ledger; gitignored)
│
├── Master Records/                          # Local derived yearly Master workbooks (gitignored)
│   └── <YYYY>/
│       └── <YYYY>.xlsx
│
├── Accounts/                                # Local per-account folders created via Account Management (gitignored)
│   └── <Institution>/
│       └── <Account Name>/
│           ├── <YYYY>/
│           │   ├── <YYYY>.xlsx
│           │   ├── Transaction Evidence/
│           │   └── Bank Statements/
│           └── Z-Raw/
│
└── Scripts/
    ├── Raw.py
    ├── Transaction.py
    ├── accounting_core/
    ├── PaddleOCR Dependencies/
    │   ├── Windows Dependencies/
    │   ├── CachyOS Dependencies/
    │   └── Models/
    │       ├── PP-OCR/
    │       └── PaddleOCR-VL/
    ├── Templates/
    │   ├── Account Registry.xlsx            # Blank generic template (0 accounts, blank start date)
    │   ├── Transaction.xlsx                 # Blank generic template ([YYYY], [CURRENCY])
    │   ├── Transaction.json                 # Blank generic JSON schema template
    │   └── Transaction Proof.html           # Generic offline HTML proof template
    ├── Tests/
    └── Z-Temporary/
```

Every individual account and currency balance follows the identical universal structure:

```text
<Account>/
├── <YYYY>/
│   ├── <YYYY>.xlsx
│   ├── Transaction Evidence/
│   └── Bank Statements/
└── Z-Raw/
```

---

## Initializing Your Own Ledger

1. Enable the pre-commit privacy guard once on a fresh clone so live local records can never be staged accidentally:
   ```bash
   git config core.hooksPath .githooks
   ```
2. Initialize a clean local `Account Registry.xlsx` with **zero personal accounts** and your explicit, authoritative **Canonical Accounting Start Date** (required ISO `YYYY-MM-DD`; inclusive on actual local transaction dates) plus an optional IANA default timezone:
   ```powershell
   python Scripts\Transaction.py --command init-ledger --start-date 2027-01-01 --timezone UTC
   ```
   - `init-ledger` refuses to overwrite an existing `Account Registry.xlsx`.
   - Every path — Raw intake, ID reservation, transaction preview/posting, Excel readback, validation, Master sync, recovery, and all financial intelligence reports — enforces the exact same inclusive cutoff (`local_date >= Canonical Accounting Start Date`) using the transaction's actual local date. Transactions dated before the cutoff remain historical and consume **no** canonical ID.
3. Register your own accounts explicitly (each gets a permanent never-reused Account ID `A001`, `A002`, ... and provisions its `<YYYY>/` folders and blank workbook for the opening/start year):
   ```powershell
   python Scripts\Transaction.py --command accounts --account-action add-bank --institution "Example Bank" --account-name "Checking" --currency USD --approve
   python Scripts\Transaction.py --command accounts --account-action add-cash --currency EUR --account-name "Euro" --approve
   python Scripts\Transaction.py --command accounts --account-action add-currency --institution "Multi-Currency Bank" --currency JPY --approve
   ```
4. Verify ledger compatibility and integrity at any time:
   ```powershell
   python Scripts\Transaction.py --command status
   python Scripts\Transaction.py --command verify
   ```

### Preserving Existing Ledgers & Changing the Start Date

- Existing ledgers with valid saved settings in `Account Registry.xlsx` continue working unchanged after compatibility verification.
- If a legacy registry has a missing, blank, invalid, or conflicting `Canonical Accounting Start Date` (or records that conflict with the saved cutoff), writes are blocked with a clear discrepancy report and **all existing files are preserved untouched**.
- Direct silent editing of `Canonical Accounting Start Date` is prohibited. Changing an established cutoff (or explicitly reconciling a legacy registry missing a start date) requires the explicit migration & reconciliation workflow:
  ```powershell
  # Step 1: Read-only reconciliation preview across all canonical workbooks and reservations
  python Scripts\Transaction.py --command migrate-start-date --start-date 2027-02-01

  # Step 2: Execute migration ONLY when zero conflicts exist and explicitly approved
  python Scripts\Transaction.py --command migrate-start-date --start-date 2027-02-01 --reason "Confirmed ledger start adjustment" --approve
  ```
  If moving the cutoff would silently reclassify any existing canonical or historical record or require ID renumbering, migration blocks with a full conflict report and modifies zero files.

---

## Installation & Dependency Setup

All Python dependencies live inside isolated OS-specific local virtual environments; no system-wide Python packages are required. Pretrained model weights in `Scripts/PaddleOCR Dependencies/Models/` are shared across both operating systems.

### Windows Setup

```powershell
cd "Scripts\PaddleOCR Dependencies\Windows Dependencies"
.\setup_windows.ps1 -PythonExe "<path-to-python311>\python.exe"
```

- Automatically uses a temporary `subst` drive during `pip install` so packages with deep paths install cleanly even when Windows `LongPathsEnabled` is `0`.
- For offline reconstruction using cached wheels in `Windows Dependencies\wheels\`, run:
  ```powershell
  .\setup_windows.ps1 -Offline
  ```
  Offline mode verifies every wheel against `wheels-windows.sha256` and installs exact pinned versions from `requirements-windows.lock.txt` with `--no-index --no-deps`. Pretrained model weights in `Scripts/PaddleOCR Dependencies/Models/` include per-file SHA-256 manifests (`manifest.json`) and provenance pointing to the external PaddleOCR v3.8.0 source archive.

### CachyOS (Arch Linux) Setup

```bash
sudo pacman -S --needed python python-pip python-virtualenv libreoffice-fresh
cd "Scripts/PaddleOCR Dependencies/CachyOS Dependencies"
chmod +x setup_cachyos.sh
./setup_cachyos.sh
```

*(If Arch/CachyOS default Python is newer than 3.13, pass `PYTHON_BIN=python3.11 ./setup_cachyos.sh`, or reconstruct fully offline with `OFFLINE_INSTALL=1 PYTHON_STANDALONE_TAR="<path-to-cpython-3.11.9-linux.tar.gz>" ./setup_cachyos.sh`.)*

---

## Executing the Scripts

Both `Scripts/Raw.py` and `Scripts/Transaction.py` automatically detect Windows vs Linux and re-execute themselves inside the local isolated `.venv` if invoked with system Python.

### 1. Lightweight Raw Triage & Naming (`Raw.py`)

Drops incoming receipts, screenshots, SMS proofs, and PDFs into the account's `Z-Raw/` folder, then run:

```powershell
# Windows
python Scripts\Raw.py

# Dry-run preview or AI-readable JSON output
python Scripts\Raw.py --dry-run
python Scripts\Raw.py --json
```

```bash
# CachyOS / Linux
python3 Scripts/Raw.py
```

`Raw.py` runs lightweight local `PP-OCR`, performs transaction-specific batch evidence grouping (using reserved IDs, receipt/bank references, verified amounts, currency, merchant, and timestamps — never merging unrelated or ambiguous receipts, and never assigning unconverted foreign bank timestamps as finalized local timestamps), reserves global canonical transaction numbers for events on or after the ledger's Canonical Accounting Start Date, and renames recognized files **directly in place inside `Z-Raw/`** (for example, `01_2027-01-15_163000_Transaction01_01-Receipt.jpg`). It never edits Excel workbooks, commits transactions, or deletes files, and is safely repeatable.

### 2. Full Transaction & Account Manager (`Transaction.py`)

#### Manual Interactive Mode

```powershell
python Scripts\Transaction.py
```

Main menu:

```text
MONEY AND ACCOUNTING

[1] Process Raw Evidence
[2] Resume Pending Transaction
[3] Record Transaction Manually
[4] Verify Existing Records
[5] Synchronize Master Records
[6] Account Management
[7] Review & Clean Up Retained Raw Evidence
[8] Process Bank Statements
[9] Financial Intelligence & Charts (Read-Only)
[10] Ledger Setup / Migrate Canonical Start Date
[0] Exit
```

- **Complete Manual Interactive Coverage (`[3]`)**: Supports every approved transaction type without AI — internal transfers, ATM cash withdrawals, cash deposits, currency exchanges (with separate linked transfer/ATM/conversion fees), **multi-leg canonical events** (one shared ID across multiple funding/destination accounts in different currencies with FX rate validation and separately evidenced fees), **money in transit via mixed-use intermediary accounts** (recording only the owner's verified amount, excluding unowned intermediary balances, and enforcing confirmed economic attribution beyond displayed bank recipient names), single-debit mixed expenses + refundable deposits (auto-prompting `deposit_recoverable`), foreign-currency purchases with deterministic bank-deduction allocation, all 5 shared payment modes, reimbursements (numbered open-obligation menu with partial & multiple simultaneous settlements), all 4 loan types, all 4 refundable deposit types, shared subscriptions with multiple participants/advance/partial contributions, **pending vs posted item-linked refunds** (with declined-payment guards), **verified time precision** (`exact`, `date_only` / `unknown`, or `time_range` without fabricating timestamps, plus cutoff-spanning review holds), and GPS coordinates, location name, local timezone, UTC offset, and original bank timestamp/timezone — all executing the exact same deterministic accounting engine as the structured CLI.
- **Per-Group Batch Processing (`[1]`)**: Groups `Z-Raw/` files per individual transaction (with an interactive Group Editor to merge, split, or exclude unrelated files before processing, reverting stale standardized filenames while preserving original incoming filenames). Each group is reviewed, corrected, approved, and committed independently.
- **Automatic OCR Extraction & Independent Verification**: Runs `PaddleOCR-VL-1.8` (processing complete multi-page PDFs with page-count reporting and explicit warnings if any fallback or incomplete page processing occurred), pre-populates proposed merchant, date/time, currency, itemized products (expanding multi-unit quantities into individual item rows), receipt totals, and independent bank deductions. Never fabricates missing dates, times, countries, taxes, opening balances, exchange rates, or income cycles.
- **Interactive Corrections & Approval**: Supports single/batch item corrections (e.g., `2,3`), transaction-level corrections, full Accounting Preview, persisted owner commit approval bound to the complete normalized transaction operation & canonical state freshness (`APPROVE <digest8>`), browser preview of the immutable HTML proof, and a separate journaled 13-step verified confirmation (`DELETE <html_sha8>`) before deleting any raw file.
- **Delayed Evidence Cleanup (`[7]`)**: If raw deletion is declined, postponed, or interrupted by power loss, raw files and the persistent cleanup journal remain safely tracked and can be resumed idempotently without recommitting the transaction.
- **Bank Statements (`[8]`)**: Verifies institution, account, statement period, relevant year(s), SHA-256 duplicate status, and multi-year span handling (without duplicating PDFs or falling back to today's year) before immutably filing under `<YYYY>/Bank Statements/`.

#### AI-Assisted / Deterministic Script Mode (6-Step Owner Approval Separation)

A 360M-parameter local model, cloud AI, or Python script operates the **exact same accounting engine and approval gates** through structured JSON commands. AI operators **cannot** self-approve commits or raw deletions via boolean CLI flags (`--approve-commit` / `--approve-delete-raw` do not exist). Instead, preparation, owner approval, commit, and evidence cleanup are strictly separated:

```powershell
# Inspect accounts, open obligations, and pending checkpoints
python Scripts\Transaction.py --command status

# Retrieve live classification tree directly from Markdown
python Scripts\Transaction.py --command categories

# Run Raw.py scan via JSON
python Scripts\Transaction.py --command raw-scan

# Step 1 (AI or Script): Validate & stage a commit proposal (read-only; returns proposal_id & payload_sha256)
python Scripts\Transaction.py --command prepare --payload draft.json

# Step 2 (Human or Script): Inspect staged proposal & exact verification summary
python Scripts\Transaction.py --command review-proposal --proposal-id <PROPOSAL_ID>

# Step 3 (Owner Only — Interactive): Review summary and type APPROVE <digest8> to persist signed approval record
python Scripts\Transaction.py --command owner-approve-commit --proposal-id <PROPOSAL_ID>

# Step 4 (AI or Script): Commit using the persisted approval (fails immediately if payload or evidence changed;
# optional --request-id makes retries replay-safe after timeouts, and --expected-ledger-revision /
# --expected-registry-sha256 reject competing multi-computer sync writes!)
python Scripts\Transaction.py --command commit --proposal-id <PROPOSAL_ID> --approval-id <APPROVAL_ID> --request-id <UNIQUE_REQ_ID> --expected-ledger-revision <REV>

# Statement CSV mapping preview, overlapping import, and owner-approved reconciliation
python Scripts\Transaction.py --command preview-statement-csv --statement-file "statement.csv" --account-id A001 --decimal-separator "," --date-format "%d/%m/%Y"
python Scripts\Transaction.py --command import-statement --statement-file "statement.csv" --account-id A001 --period-start 2027-01-01 --period-end 2027-01-31 --opening-balance 1000.00 --closing-balance 945.00
python Scripts\Transaction.py --command reconcile-statement --account-id A001 --statement-id <STATEMENT_ID>

# Auditable posted-transaction correction (account reassignment or cross-year/cutoff date correction)
python Scripts\Transaction.py --command correct-tx --tx-id 01 --account-id A001 --year 2027 --new-account-id A002 --reason "Verified paid from A002" --approve

# Portability & offline disaster recovery (moved-folder proof hyperlinks & standalone HTML proof + JSON extraction)
python Scripts\Transaction.py --command repair-proof-links --repair --approve
python Scripts\Transaction.py --command recover-from-proof --proof-file "<PROOF_HTML>" --json-file "<SIDECAR_JSON>" --output-dir "<RESTORE_DIR>"

# Step 5 (Owner Only — Interactive): Inspect finalized HTML proof and authorize specific raw file deletion
python Scripts\Transaction.py --command retained-evidence
python Scripts\Transaction.py --command owner-approve-delete --tx-id 01 --account-id A001 --year 2027

# Step 6 (AI or Script): Execute centralized journaled 13-step verified raw-file deletion (verifies external backup copy & rechecks SHA-256 right before unlink)
python Scripts\Transaction.py --command cleanup-evidence --tx-id 01 --account-id A001 --approval-id <DELETION_APPROVAL_ID> --external-backup-root "<BACKUP_ROOT>"

# Resume an interrupted delayed evidence cleanup journal safely and idempotently
python Scripts\Transaction.py --command resume-cleanup --external-backup-root "<BACKUP_ROOT>"

# Read-only verification of all canonical Excel records, formulas, JSON consistency, HTML proofs & bank statements
python Scripts\Transaction.py --command verify

# Inspect a multi-transaction bank statement without moving it
python Scripts\Transaction.py --command inspect-statement --statement-file "Accounts/Example Bank/Checking/Z-Raw/statement.pdf" --account-id A001

# One-way transactional Master workbook synchronization & Excel-canonical JSON reconciliation
python Scripts\Transaction.py --command sync-master --year 2027

# Authorize overwriting a manually edited Master workbook (Owner Only — Interactive)
python Scripts\Transaction.py --command owner-approve-master-overwrite --year 2027
python Scripts\Transaction.py --command sync-master --year 2027 --master-approval-id <MASTER_APPROVAL_ID>

# Interruption inspection & safe rollback / forward-recovery
python Scripts\Transaction.py --command recover

# Read-only Financial Intelligence (all 10 features + optional offline JSON/HTML SVG/XLSX chart export)
python Scripts\Transaction.py --command intelligence --intel-feature all --export-dir "Scripts/Z-Temporary/IntelReport"
python Scripts\Transaction.py --command intelligence --intel-feature spending-forecast --forecast-days 30
python Scripts\Transaction.py --command intelligence --intel-feature subscriptions --as-of-date 2027-02-15
python Scripts\Transaction.py --command intelligence --intel-feature inflation --country "United States"
python Scripts\Transaction.py --command intelligence --intel-feature inflation --baseline-cycle "Cycle 1" --comparison-cycle "Cycle 2" --as-of-date 2027-02-20
python Scripts\Transaction.py --command intelligence --intel-feature inflation --baseline-year 2027 --comparison-year 2028
python Scripts\Transaction.py --command intelligence --intel-feature budgets --country "United States" --as-of-date 2027-03-10
python Scripts\Transaction.py --command intelligence --intel-feature budgets --income-cycle "Cycle 2"
python Scripts\Transaction.py --command intelligence --intel-feature anomalies --as-of-date 2027-03-10 --anomaly-mode point_in_time --max-alerts 1000
python Scripts\Transaction.py --command intelligence --intel-feature anomalies --anomaly-mode retrospective --duplicate-window-hours 48 --country "United States"
python Scripts\Transaction.py --command intelligence --intel-feature travel --as-of-date 2027-03-10 --country "Japan"
python Scripts\Transaction.py --command intelligence --intel-feature travel --trip-id "TRIP-1" --comparison-currency USD
python Scripts\Transaction.py --command intelligence --intel-feature financial-forecast --horizon-cycles 6 --delayed-income-days 14
python Scripts\Transaction.py --command intelligence --intel-feature financial-forecast --horizon-days 90 --unexpected-expenditure "USD:250.00" --unexpected-expenditure-date 2027-02-15 --inflation-shock-pct 10 --scenario-country "United States"
python Scripts\Transaction.py --command intelligence --intel-feature debts --as-of-date 2027-02-15 --max-obligations 200
python Scripts\Transaction.py --command intelligence --intel-feature debts --currency USD --counterparty "Alex"
python Scripts\Transaction.py --command intelligence --intel-feature savings-goals --as-of-date 2027-02-15 --horizon-cycles 6
python Scripts\Transaction.py --command intelligence --intel-feature savings-goals --currency USD --country "United States"

# Prospective Savings Goal configuration (supports updates, verified quote dates, lifecycle transitions, explicit release & atomic same-currency reallocation) & Obligation Due Dates (owner-approved)
python Scripts\Transaction.py --command set-goal --payload goal.json --effective-date 2027-02-15 --approve
python Scripts\Transaction.py --command set-obligation-due-date --tx-id 05 --obligation-id OB-05-01 --due-date 2027-02-15 --effective-date 2027-01-20 --approve
```

> **Local Approval Boundary (Transparent Limitation):** Persisted approval records (`Scripts/Z-Temporary/approval_*.json`) cryptographically bind each owner approval to the exact `payload_sha256`, every source evidence SHA-256, and (for deletion) the finalized HTML proof SHA-256 so any post-approval tampering invalidates the approval and routine AI CLI execution stops cleanly at an interactive human gate. Because the system runs locally without OS-level multi-user privilege separation or external hardware signing keys, a local process running under the owner's own OS account with arbitrary filesystem write access could theoretically craft local files directly — this guard enforces workflow separation and tamper detection, not OS-level adversarial sandboxing.

---

## Managing Accounts

Use `[6] Account Management` in interactive mode or `--command accounts`:

```powershell
python Scripts\Transaction.py --command accounts --account-action list
python Scripts\Transaction.py --command accounts --account-action closing-position --account-id A001
python Scripts\Transaction.py --command accounts --account-action add-bank --institution "Example Bank" --account-name "Checking" --currency USD --approve
python Scripts\Transaction.py --command accounts --account-action add-cash --currency EUR --account-name "Euro" --approve
python Scripts\Transaction.py --command accounts --account-action add-currency --institution "Multi-Currency Bank" --currency JPY --approve
python Scripts\Transaction.py --command accounts --account-action close --account-id A001 --closing-date 2027-03-01 --approve
python Scripts\Transaction.py --command accounts --account-action reactivate --account-id A001 --approve
python Scripts\Transaction.py --command accounts --account-action rename --account-id A001 --account-name "Primary Checking" --display-name "Example Bank - Primary Checking" --approve
```

Account IDs (`A001`, `A002`, ...) are permanent and never reused. Closed accounts retain their folders and historical workbooks permanently; replacement accounts opened later at the same institution receive a new Account ID and distinct folder without overwriting historical records. Accounts cannot be closed with a non-zero canonical balance (reconcile via closing transfer, withdrawal, or legitimate charge first), and Physical Cash accounts remain active even at a `0.00` balance.

---

## Synchronizing Master Records (Excel-Canonical)

Master workbooks (`Master Records/<YYYY>/<YYYY>.xlsx`) are rebuilt strictly **one-way** by parsing canonical individual account `.xlsx` workbooks directly (never discovering financial transactions from JSON):

```powershell
python Scripts\Transaction.py --command sync-master --year 2027
```

- Transactions authored or edited directly in canonical account Excel workbooks (even with missing or corrupted JSON sidecars) are discovered, reflected in the Master workbook, and reconciled back into financial JSON sidecars while preserving intact non-financial metadata (OCR transcripts, evidence hashes, approvals) and marking missing metadata explicitly.
- If a manual edit to the Master workbook is detected via SHA-256 fingerprint mismatch, synchronization halts with an alert so no manual note is silently overwritten.

---

## Recovering from Interruptions

Temporary rollback copies and atomic JSON checkpoints (using portable project-relative paths) are written strictly to `Scripts/Z-Temporary/` during execution and deleted **only after final read-only verification succeeds** (no permanent internal backups are created).

If execution is interrupted (crash or power loss):

```powershell
# Step 1: Inspect interrupted transaction (verifies preceding Tx N-1 first; HALTS if N-1 is corrupted!)
python Scripts\Transaction.py --command recover

# Step 2: Safely roll back incomplete transaction without reusing its ID
python Scripts\Transaction.py --command recover --rollback
```

- If rollback fails partway, all remaining recovery files and checkpoints are retained (never discarded).
- If an original raw file was already deleted before an interruption, rollback **never** removes the finalized HTML proof (preserving the sole verified copy of the evidence).

---

## Running Synthetic Verification Tests

All tests execute in isolated temporary fixtures and never touch the live accounting workbooks:

```powershell
"Scripts\PaddleOCR Dependencies\Windows Dependencies\.venv\Scripts\python.exe" -m pytest Scripts\Tests -v
```

Latest verified test & scale runs (Windows x64 + Python 3.11.9 `.venv` + LibreOffice Calc `26.8.3.1` + offline `PP-OCR`/`PaddleOCR-VL`):
- **Generic per-ledger baseline (`cf8b57c3a86cc15dbdf00a3fbe9b53e09d60caba`):** `198 passed, 0 failed, 0 skipped` (`1,617.22s`).
- **Real-world acceptance & multi-leg baseline (`c2b7bb3ec896525d3ead69dcc681d1c03e434a5c` / `67fd1726`):** `206 passed, 0 failed, 0 skipped` (`1,800.68s`).
- **120-Scenario Implementation Batches A–D (`5d684ff75ab2e32a392e023c59c46544be073b0c`):** **`223 passed, 0 failed, 0 skipped`** (`206` baseline + `17` end-to-end scenario-catalog tests across `test_batch_a_statements_reconciliation.py`, `test_batch_b_holds_refunds_transfers.py`, `test_batch_c_liabilities_loans_splits_pay.py`, and `test_batch_d_contracts_forecasts_recovery.py`; all `120/120` scenarios documented in `SCENARIO_MATRIX_120.md`).
- **800,000-transaction / 30-year isolated stress workload (`5d684ff75ab2e32a392e023c59c46544be073b0c`):** **`exit 0` in `4,176.74s` (`1h 09m 37s`)** (`800,000` distinct transactions, `860,054` ledger legs including `11,976` explicit 3-leg multi-currency events / `35,928` legs, `6,946,320` account + `563,904` representative Master formulas at `0` errors, `11/11` exact closing balances, all 10 intelligence features cent-exact in `146.94s`, real `PP-OCR` + LibreOffice Calc `26.8.3.1` + atomic rollback + isolated Batch A–D lifecycle checks all passing). *(Prior 800k stress benchmarks: `c2b7bb3ec896525d3ead69dcc681d1c03e434a5c`, `exit 0` in `4,886.06s`; `733b0b962813bea00d0c333f8c08f37214770ea1`, `exit 0` in `14,339.21s`.)*

---

## GitHub Safety & Personal Data Separation

Live financial records (`Account Registry.xlsx`, everything under `Accounts/` except `Accounts/.gitkeep`, and everything under `Master Records/` except `Master Records/.gitkeep`) are excluded from Git tracking via `.gitignore` and guarded by `.githooks/pre-commit`. Blank generic templates remain tracked under `Scripts/Templates/`. On any fresh clone, enable the tracked pre-commit guard once:

```bash
git config core.hooksPath .githooks
```

- **External Backup Recovery Prerequisite**: Before deleting verified raw files from `Z-Raw/`, `cleanup-evidence` requires an independent, hash-verified, extractable copy of the finalized HTML proof outside the local workspace (configured via `External Backup Root` in `Account Registry.xlsx`, `MONEY_ACCOUNTING_EXTERNAL_BACKUP_ROOT`, or `--external-backup-root`).
- **Long-Term Reservation Partitioning**: Finalized transaction-number reservations in `Account Registry.xlsx` can be archived cleanly by year into `Master Records/<YYYY>/Number Reservations <YYYY>.xlsx` so active worksheet row counts remain bounded over 100+ years without sacrificing global numbering or retired-ID preservation.

---

## Open-Source Upstream Credits & Licenses

- **PaddleOCR** (`v3.8.0`, commit `5cf92330404ea5860077b488557bdce2268e980e`): `https://github.com/PaddlePaddle/PaddleOCR` — Apache-2.0.
- **PaddlePaddle** (`3.4.0` CPU) & **PaddleX** (`3.8.0`): Apache-2.0.
- **Actual Budget** (`9f48aa39b69ba1c28b1b2124dfa689f04613e4df` & `010be437a9309f7e8c9b902a81353be971e4b862`): `https://github.com/actualbudget/actual` — MIT (`Copyright James Long`; schedule recurrence, pattern discovery, observation-window trimming, settled-occurrence accounting, priority/remainder budgeting, dated cash-flow forecasting, and 3-pass account-scoped statement import matching).
- **Fava** (commit `80e87ed`): `https://github.com/beancount/fava` — MIT (currency-separated inventory, hierarchical category tree, calendar interval, binary-search date-slicing, and cumulative line-chart primitives adapted in `Scripts/accounting_core/intelligence/fava_primitives.py`).
- **I Hate Money** (commit `ebe09497bc4c202ffcfae93b51263a8e70f1c77c`): `https://github.com/spiral-project/ihatemoney` — BSD-3-Clause (`Copyright (c) 2011 by Alexis Métaireau and contributors`; conceptual reference for weighted/multi-payer shared-expense settlement — zero upstream code copied).
- **TigerBeetle** (commit `aea893f0298328321d57015d84717082358c2d2d`, Apache-2.0), **Kill Bill** (commit `36c3921d0d81cdad34371925ce828382d4336764`, Apache-2.0), **Apache Fineract** (commit `e79106f3d3735911a464550939b50af161ef2b01`, Apache-2.0), **hledger** (commit `2d86ae6e44627e14b48452702e11f7141dbb8aa7`, GPL-3.0+), **GnuCash** (commit `78dc26fddc4884c99cc494075584a668f49b5332`, GPL-2.0+), and **ERPNext** (commit `956e59c898b4700a39ef186ddfa62496f484db09`, GPL-3.0): inspected strictly as design references at pinned commits (detailed in `SCENARIO_MATRIX_120.md`); **zero GPL/copyleft code or tests copied**, all mechanisms independently implemented natively in Python `Decimal`.
- **OpenPyXL**: MIT. **Pillow**: MIT-CMU. **PyMuPDF**: AGPL-3.0. **PyYAML**: MIT. **pytest**: MIT.
