# Money and Accounting

A durable, self-contained, local-first personal accounting system designed to run offline for decades across **Windows** and **CachyOS (Linux)** with zero dependence on cloud AI, subscriptions, or proprietary extensions.

- **Excel (`.xlsx`)** is the canonical accounting system (individual account workbooks are authoritative; Master workbooks are derived one-way).
- **Python (`Scripts/Raw.py` and `Scripts/Transaction.py`)** executes deterministic accounting, validation, evidence packaging, synchronization, rollback, and recovery.
- **PaddleOCR (`v3.8.0`)** runs locally (`PP-OCR` for fast triage/naming, `PaddleOCR-VL-1.8` for layout/receipt parsing).
- **JSON** stores structured supporting records beside each transaction's evidence.
- **HTML** preserves lossless, immutable, 100% offline transaction proofs with byte-exact file extraction.
- **AI is optional**: identical verified inputs produce identical accounting results whether operated manually, by a 360M-parameter local model, by a cloud AI, or by Python scripts alone.

> **Current Status — Development Foundation Complete (Live Accounting Not Yet Started):**
> All workbooks are initialized as blank/uninitialized templates. Actual opening balances, opening account dates, initial income-cycle dates, cross-year cycle policy, and historical pre-21 December 2026 conventions remain intentionally deferred until authorized by the owner.

---

## Folder Structure

```text
Money and Accounting-data/
├── .gitignore
├── README.md
├── Money and Accounting - Rules.md
├── Money and Accounting - Categories and Subcategories.md
├── Account Registry.xlsx
│
├── Master Records/
│   └── 2026/
│       └── 2026.xlsx
│
├── Accounts/
│   ├── D360/
│   │   ├── Daily Purchases/
│   │   ├── Online Subscriptions/
│   │   └── Online Purchases/
│   ├── Wise/
│   │   ├── MYR/
│   │   └── PKR/
│   ├── Maybank/
│   ├── Touch 'n Go/
│   ├── STC Bank/
│   └── Physical Cash/
│       ├── SAR/
│       ├── MYR/
│       └── PKR/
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
    │   ├── Account Registry.xlsx
    │   ├── Transaction.xlsx
    │   ├── Transaction.json
    │   └── Transaction Proof.html
    ├── Tests/
    └── Z-Temporary/
```

Every individual account and currency balance follows the identical universal structure:

```text
<Account>/
├── 2026/
│   ├── 2026.xlsx
│   ├── Transaction Evidence/
│   └── Bank Statements/
└── Z-Raw/
```

---

## Installation & Dependency Setup

All Python dependencies live inside isolated OS-specific local virtual environments; no system-wide Python packages are required. Pretrained model weights in `Scripts/PaddleOCR Dependencies/Models/` are shared across both operating systems.

### Windows Setup

```powershell
cd "Scripts\PaddleOCR Dependencies\Windows Dependencies"
.\setup_windows.ps1 -PythonExe "C:\Users\mhyah\AppData\Local\Programs\Python\Python311\python.exe"
```

- Automatically uses a temporary `subst` drive during `pip install` so packages with deep paths install cleanly even when Windows `LongPathsEnabled` is `0`.
- For offline reconstruction using cached wheels in `Windows Dependencies\wheels\`, run:
  ```powershell
  .\setup_windows.ps1 -Offline
  ```

### CachyOS (Arch Linux) Setup

```bash
sudo pacman -S --needed python python-pip python-virtualenv libreoffice-fresh
cd "Scripts/PaddleOCR Dependencies/CachyOS Dependencies"
chmod +x setup_cachyos.sh
./setup_cachyos.sh
```

*(If Arch/CachyOS default Python is newer than 3.13, pass `PYTHON_BIN=python3.11 ./setup_cachyos.sh`.)*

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

`Raw.py` runs lightweight local `PP-OCR`, reserves global canonical transaction numbers, and renames recognized files **directly in place inside `Z-Raw/`** (for example, `01_2026-12-26_163000_Transaction01_01-Receipt.jpg`). It never edits Excel workbooks, commits transactions, or deletes files, and is safely repeatable.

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
[0] Exit
```

- Walks through discovery, `PaddleOCR-VL-1.8` extraction, evidence classification, transaction & income-cycle classification, dynamic category/subcategory selection from `Money and Accounting - Categories and Subcategories.md`, item-by-item verification, single/batch corrections (e.g., `2,3`), full Accounting Preview, atomic staged commit, HTML proof preview in your browser, and separate explicit approval before any raw file is deleted.

#### AI-Assisted / Deterministic Script Mode

A 360M-parameter local model, cloud AI, or Python script operates the **exact same accounting engine and approval gates** through structured JSON commands:

```powershell
# Inspect accounts, open obligations, and pending checkpoints
python Scripts\Transaction.py --command status

# Retrieve live classification tree directly from Markdown
python Scripts\Transaction.py --command categories

# Run Raw.py scan via JSON
python Scripts\Transaction.py --command raw-scan

# Stage 8 Accounting Preview & math validation (read-only, no commit)
python Scripts\Transaction.py --command preview --payload draft.json

# Commit ONLY after explicit human approval (retains raw files unless --approve-delete-raw is also passed)
python Scripts\Transaction.py --command commit --payload draft.json --approve-commit

# Read-only verification of all records, formulas, JSON consistency, and immutable HTML proofs
python Scripts\Transaction.py --command verify

# One-way Master workbook synchronization
python Scripts\Transaction.py --command sync-master --year 2026

# Interruption inspection & safe rollback recovery
python Scripts\Transaction.py --command recover
```

---

## Managing Accounts

Use `[6] Account Management` in interactive mode or `--command accounts`:

```powershell
python Scripts\Transaction.py --command accounts --account-action list
python Scripts\Transaction.py --command accounts --account-action add-bank --institution "CIMB" --account-name "Main Account" --currency MYR --approve
python Scripts\Transaction.py --command accounts --account-action add-cash --currency USD --account-name "US Dollar" --approve
python Scripts\Transaction.py --command accounts --account-action add-currency --institution "Wise" --currency USD --approve
python Scripts\Transaction.py --command accounts --account-action close --account-id A008 --closing-date 2027-03-01 --approve
python Scripts\Transaction.py --command accounts --account-action reactivate --account-id A008 --approve
python Scripts\Transaction.py --command accounts --account-action rename --account-id A006 --account-name "Main Savings" --display-name "Maybank" --approve
```

Account IDs (`A001`, `A002`, ...) are permanent and never reused. Closed accounts retain their folders and historical workbooks permanently.

---

## Synchronizing Master Records

Master workbooks (`Master Records/<YYYY>/<YYYY>.xlsx`) are rebuilt strictly **one-way** from canonical individual account workbooks:

```powershell
python Scripts\Transaction.py --command sync-master --year 2026
```

If a manual edit to the Master workbook is detected via SHA-256 fingerprint mismatch, synchronization halts with an alert so no manual note is silently overwritten.

---

## Recovering from Interruptions

Temporary rollback copies and JSON checkpoints are written strictly to `Scripts/Z-Temporary/` during execution and automatically removed upon verified completion (no permanent internal backups are created).

If execution is interrupted (crash or power loss):

```powershell
# Step 1: Inspect interrupted transaction (automatically verifies preceding Tx N-1 first!)
python Scripts\Transaction.py --command recover

# Step 2: Safely roll back incomplete transaction without reusing its ID
python Scripts\Transaction.py --command recover --rollback
```

---

## Running Synthetic Verification Tests

All tests execute in isolated temporary fixtures and never touch the live uninitialized accounting workbooks:

```powershell
"Scripts\PaddleOCR Dependencies\Windows Dependencies\.venv\Scripts\python.exe" -m pytest Scripts\Tests -v
```

---

## Open-Source Upstream Credits & Licenses

- **PaddleOCR** (`v3.8.0`, commit `5cf92330404ea5860077b488557bdce2268e980e`): `https://github.com/PaddlePaddle/PaddleOCR` — Apache-2.0 (complete offline source archived separately on external drive `E:\Source Codes\PaddleOCR\`).
- **PaddlePaddle** (`3.4.0` CPU) & **PaddleX** (`3.8.0`): Apache-2.0.
- **OpenPyXL**: MIT. **Pillow**: MIT-CMU. **PyMuPDF**: AGPL-3.0. **PyYAML**: MIT. **pytest**: MIT.
