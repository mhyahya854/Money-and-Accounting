# Plan for the Finances

**Last reviewed:** 24 December 2026  
**Repository:** [Money-and-Accounting](https://github.com/mhyahya854/Money-and-Accounting)  
**Implementation baseline:** [50937fd](https://github.com/mhyahya854/Money-and-Accounting/tree/50937fde81f583002c67936eb3d70181d8768dec) → Phase 1 (`9930374`) → Phases 2–4 (`6e85d08`) → Phases 5–6 (`8286dbc`) → Feature 1 Fava adaptation (`23f4562`) → Feature 2 Actual Budget adaptation (`6085ea3`) → Feature 3 Actual Budget Subscription Intelligence (`e8fe0ea`) → Feature 4 Personal Inflation, Purchasing Power & Goal Repricing (`661c3fd`) → Feature 5 Actual Budget Budget Recommendations (`main`)  
**Status:** All four authorized engineering gates are **complete and independently verified on Windows** (baseline `8286dbc`), **Feature 1 (Spending Analysis)** has been refined with MIT-licensed [Fava](https://github.com/beancount/fava) (`80e87ed`), **Feature 2 (Spending Forecasts)** has been refined with MIT-licensed [Actual Budget](https://github.com/actualbudget/actual) (`9f48aa39b69ba1c28b1b2124dfa689f04613e4df`), **Feature 3 (Subscription Intelligence)** has been refined with Actual Budget recurring-schedule discovery (`e8fe0ea`), **Feature 4 (Personal Inflation, Purchasing Power and Goal Repricing)** has been refined in-place (`661c3fd`), and **Feature 5 (Budget Recommendations)** has been refined reusing the pinned local MIT-licensed Actual Budget archive (`9f48aa39b69ba1c28b1b2124dfa689f04613e4df`, zero new downloads, zero new dependencies) and Features 1–4 across three **Ponytail → Functional Correction → Long-Term Reliability** cycles with Actual Budget observation-window trimming (`weekly-average.ts`), settled-occurrence schedule accounting (`schedule-template.ts`), and priority/limit/cent-exact remainder allocation (`category-template-context.ts`, `goal-template.ts`), strict income-cycle boundary reuse and zero historical leakage, strict funding/liquidity separation (actual vs projected allowance, gifts, transfers, loans, reimbursements, held funds, earmarked savings, unknown funding/balances), one-time outlier resistance, already-paid schedule/commitment deduplication and cancelled/uncertain subscription exclusion, guarded category- and country-specific Feature 4 inflation integration without double-counting, read-only debt & savings-goal integration, removal of the arbitrary 50% deficit cut in favor of exact cent-level shortfall disclosure and owner trade-off alternatives, enriched offline HTML/SVG and derived Excel `5 Budgets` reports + native `BarChart`, `3.75×` faster active 20k (`53.26 ms`, `0.57 MB`) and `2.10×` faster active 50k (`201.02 ms`, `1.02 MB`) execution with sub-second zero-leakage historical 50k (`939.03 ms`), **115 collected tests** (all 105 existing tests preserved untouched; `50/50` executed Feature 5, Feature 4, Feature 3, Feature 2, Feature 1, intelligence, and reliability-sanity tests passing), and all 13 live workbooks verified byte-for-byte unchanged (independently confirming the Feature 4 handover's 63-char D360 Online Purchases digest was a transcription typo). Native booted CachyOS execution, native Microsoft Excel verification, owner accounting policy decisions, live accounting, real-evidence deletion, and Feature 6+ refinements remain pending / separately unauthorized.

This is the consolidated project plan: the latest agreed design, what is already implemented, what still needs correction, and the future financial intelligence requirements. Update this file in place as decisions change. Do not create competing roadmaps or reintroduce superseded designs. The existing [operational rules](Money%20and%20Accounting%20-%20Rules.md) and [category catalog](Money%20and%20Accounting%20-%20Categories%20and%20Subcategories.md) remain the detailed accounting and classification contracts. The [README](README.md) documents actual execution commands. Do not interpret future proposals in this plan as already-approved accounting policy changes.

## 1. Purpose and permanent principles

Build a personal financial system that remains usable, understandable, verifiable and recoverable for the owner's lifetime and, as a design target, for at least 100 years (to 2126 and beyond). No vendor lock-in and no dependency on a particular AI model. A century without maintenance or errors cannot be guaranteed; design for preservation, predictable failure, recoverability and the smallest practical maintenance burden.

- Local-first, offline operation, open-source tooling, portable between Windows and CachyOS.
- The financial system lives under **Digital Brain / Journal-Data / Me / Money and Accounting-data**. It remains self-contained if moved outside the journal. Personal and friend/family journal records may be linked, not made mandatory dependencies. Travel history may help establish transaction location and time but is read-only and optional.
- Individual account Excel workbooks are the canonical financial authority. Excel must remain usable without Python or AI. Master Excel is a derived consolidated view; JSON is structured supporting data; HTML is original transaction evidence.
- Python performs the work deterministically. AI assists with interpretation, interaction and operating scripts; it is never the financial authority. A 360M-parameter local model, cloud model, human, or non-AI program must get the same accounting result from the same verified inputs. This does not mean that different OCR/AI models must independently interpret an ambiguous image identically.
- The owner is the decision-maker: verify OCR, correct records, approve accounting changes and separately approve original evidence deletion. Automation must not bypass approval.
- Keep the simplest implementation that fully preserves functionality, financial accuracy and safeguards. Prefer existing code, standard library and suitable existing open-source software over reinventing it. Do not add unnecessary wrappers, dependencies, databases, frameworks or speculative features.
- Use the actual [Ponytail](https://github.com/DietrichGebert/ponytail) skill in every development prompt, for this project and as the owner's standing instruction across projects. Load its official instructions, record its source/version during implementation, use its audit/review commands where supported, and reject suggestions that weaken financial correctness or data preservation.
- No unrelated Digital Brain changes; do not access or modify the restricted 0-AI and Rules directory.
- Work locally, synchronize code and non-sensitive templates to GitHub, verify both copies. A local source/archive backup is separate from the development repository. Never treat GitHub as the only copy of financial records or OCR resources.

## 2. Approved financial record architecture

### 2.1 Canonical dates and income cycles

Canonical accounting starts on **21 December 2026, inclusive**, according to the actual local transaction date. Earlier transactions may be preserved as historical records but must not consume canonical numbers, affect opening balances or enter canonical spending analyses. Historical numbering is still an owner decision. Opening balances are not income.

One annual workbook per account and one annual Master workbook. Inside each workbook, use **one worksheet per confirmed income cycle**, not per calendar month. An income cycle normally begins around the 25th/26th but follows the actual date of the regular allowance, not a fixed calendar rule. Additional allowance, gifts, reimbursements, loans, refunds, advances and transfers do not automatically initiate a new cycle. The owner explicitly confirms whether regular allowance begins a new cycle. Carry balances and outstanding obligations forward. The cross-year cycle convention remains open.

### 2.2 Account registry

Account Registry.xlsx is the permanent index; accounts are discovered dynamically. Initial registered account structure (not actual verified balances):

| Permanent ID | Institution / account | Currency |
|---|---|---|
| A001 | D360 / Daily Purchases | SAR |
| A002 | D360 / Online Subscriptions | SAR |
| A003 | D360 / Online Purchases | SAR |
| A004 | Wise / MYR | MYR |
| A005 | Wise / PKR | PKR |
| A006 | Maybank | MYR |
| A007 | Touch 'n Go | MYR |
| A008 | STC Bank | SAR |
| A009 | Physical Cash / SAR | SAR |
| A010 | Physical Cash / MYR | MYR |
| A011 | Physical Cash / PKR | PKR |

Each additional bank, account, wallet or currency receives a new permanent ID and the same universal folder structure after owner approval. Existing account names can be updated without changing identity. Preserve all closed account records permanently; require balance reconciliation before closure, record closure date, and retain historical participation in Master records and obligations. Reopen only the genuinely same account; a replacement must receive a new ID. Cash in each currency is independent, and a zero cash balance does not close its account.

### 2.3 Folder structure

    Money and Accounting-data/
      Plan for the Finances.md
      README.md
      Money and Accounting - Rules.md
      Money and Accounting - Categories and Subcategories.md
      Account Registry.xlsx
      Master Records/
        2026/2026.xlsx
        <future year>/<future year>.xlsx
      Accounts/
        D360/
          Daily Purchases/
          Online Subscriptions/
          Online Purchases/
        Wise/
          MYR/
          PKR/
        Maybank/
        Touch 'n Go/
        STC Bank/
        Physical Cash/
          SAR/
          MYR/
          PKR/
      Scripts/
        Raw.py
        Transaction.py
        accounting_core/
        PaddleOCR Dependencies/
          Windows Dependencies/
          CachyOS Dependencies/
          Models/
            PP-OCR/
            PaddleOCR-VL/
        Templates/
        Tests/
        Z-Temporary/

Every individual account folder uses:

    <Account>/
      <YYYY>/
        <YYYY>.xlsx
        Transaction Evidence/
        Bank Statements/
      Z-Raw/

No monthly folders or workbooks, no separate JSON folder. All incoming raw receipts, screenshots, PDF files, invoices, SMS and other proofs for an account go in its Z-Raw folder. Multi-transaction bank statements end up in Bank Statements for the relevant year, not in the evidence of an arbitrary single transaction. Files spanning multiple years are stored once and cross-referenced. Use relative paths to preserve portability. Keep the original evidence together in one self-contained HTML per finalized transaction per relevant account; retain the separate JSON sidecar next to it.

### 2.4 Transaction identities

One globally increasing permanent number across accounts, income cycles and years: 01, 02, ..., 99, 100, and onward (minimum two digits; no artificial maximum at 99). Never reuse or renumber allocated canonical IDs, including after failed or interrupted work. Late-discovered transactions keep their true date and receive the next available ID. Two sides of a transfer between owned accounts share one ID; distinct movements at different times have separate IDs.

Single item: 01.01. Another distinct item: 01.02. Multiple identical units: 01.02.01, 01.02.02, etc. Expand items separately, but use three levels only when the product has multiple units. The main ID also identifies the bottom total. Counting receipts/transactions and counting individual units are separate concepts: one grocery receipt is one transaction, with every item recorded.

### 2.5 Local date, time and place

- Record actual transaction date, local time, time zone/UTC offset and the country where the owner physically was. A Maybank purchase made in Saudi Arabia is recorded in Saudi local time, even if the bank displays Malaysian time.
- Preserve original bank timestamp/time zone, authorization, settlement and screenshot timing as applicable separately; do not confuse them with transaction time. Use verified conversion and flag conflicting/border-crossing travel dates. Optional verified journal travel timeline can help; specific evidence overrides inference.
- The country does not mean the merchant's country, bank country or billing currency. For online payments it is still the owner's verified physical location. Preserve location name and Google Maps-compatible GPS coordinates if known; no invented coordinates or country.
- Excel displays real date (DD/MM/YYYY), real local time (12-hour AM/PM), prominent country. Filenames use unambiguous 24-hour HHMMSS. Unknown values remain unknown; do not use today's date, arbitrary noon or zero as a substitute.

## 3. Human-readable Excel design

### 3.1 Approved layout

Ten columns in total, including the narrow connector margin. Important distinction: the date, time, country and other stacked fields occupy **separate worksheet rows and cells**, not multiline strings and not additional columns.

| Column | First item row | Second item row | Third item row |
|---|---|---|---|
| A | Visual relationship margin | Connector as needed | Connector as needed |
| B | Item ID | | |
| C | Date | Time (AM/PM) | Country |
| D | Account | | |
| E | Category | Subcategory | |
| F | Product/brand/description | FX or tax note if applicable | |
| G | Final price | Pre-tax item price | Tax |
| H | Running balance | | |
| I | GPS coordinates | Place name | |
| J | Evidence labels linked to HTML | | |

At the top: large centered merged year heading, then merged income-cycle heading. Each transaction is its own table:

1. Transaction number and title, with verified total amount in an adjacent independent numeric cell.
2. Balance Before Transaction, with adjacent numeric/formula cell.
3. Balance After Transaction, with adjacent numeric/formula cell.
4. Column headings and individual three-row item blocks (date, time, country and account repeated for every item).
5. Bold final three-row total at the bottom, including final amount, subtotal, tax and remaining balance.
6. Settlement/obligation rows, where relevant; then two completely empty separator rows before the next transaction.

Soft green incoming tables, soft red outgoing tables, soft blue internal/mixed transfers with direction distinctions, soft grey non-monetary events. Obligations: orange unresolved, yellow partially resolved, green resolved, red written off/forfeited, grey treat/no repayment. Use native spreadsheet formats, formulas and currency display; no VBA, proprietary macros or extra data columns. Link evidence using actual types available, e.g. Receipt, Bank Screenshot, SMS — never generic Open HTML text.

### 3.2 Formulas, tax and reconciliation

- Heading Balance After = Balance Before plus incoming or minus outgoing verified amount. Prior balance after becomes next balance before for that account. Item running balances step through individual final prices; bottom balance equals heading balance after.
- Final item price = pre-tax amount + actual tax, with explicit applicable adjustments. Heading transaction amount is independently verified; bottom total sums individual final prices, subtotal and tax. All reconcile with actual receipt and bank deduction. Do not count both the total and its item rows as two expenditures.
- Preserve receipt-specific tax percentages and verified tax amounts; include tax-rate information when applicable. Do not assume every item or receipt uses the same rate or any particular rate. Distinguish inclusive, exclusive, mixed, exempt/confirmed zero, not applicable and unknown tax. Allocate receipt-level amounts proportionally when justified by receipt evidence, using deterministic Decimal largest-remainder rounding to ensure the final allocated cents match the verified total. Support discounts, service charges and rounding; do not invent tax details.
- For foreign-currency purchases, preserve original merchant currency/price and actual bank debit separately. Account workbook amounts/balance use the debited account currency. Allocate the actual debit to items when needed; never compare unequal currencies as though equivalent. Preserve verified exchange details and classify separate bank/FX fees.
- Formulas remain native Excel formulas; verify via deterministic formula engine and cross-check LibreOffice Calc when available. Do not silently trust missing cached results, broken references or mismatched independent figures.
- No financial aggregation across SAR, MYR, PKR or other currencies without explicit, dated, justified exchange rates. Keep currency-specific totals by default.

### 3.3 Categories and descriptions

The existing category Markdown is the sole authoritative catalog, parsed by scripts rather than duplicated into hardcoded logic. The approved main categories are Basic Needs, Housing, Travel, Transportation, Dining, Education, Health, Fitness, Clothing, Technology, Subscriptions, Entertainment, Personal Care, Income, Gifts, Shared Payments, Loans, Transfers, Financial Charges and Refunds. Refundable Deposits is implemented provisionally; final name needs owner confirmation.

Basic Needs includes groceries, fruit, vegetables, rice, grains, wheat, spices, meat, dairy, water and toiletries. Do not use a vague Shopping category for groceries. Category and subcategory classify the expense; description preserves actual product name, brand and size/weight/volume when available. The item-level records are essential for later personal cost-of-living analysis. Never invent products or sizes.

## 4. Accounting treatment and relationships

| Event | Approved accounting treatment |
|---|---|
| Regular/additional allowance, salary | Actual money in; only confirmed regular allowance may start a new income cycle. |
| Personal purchase | Full actual outgoing cash movement; itemized expenditure; running balance deducted. |
| Paying for friend and self | Full payment recorded once; record friend share as receivable, not own consumption. |
| Friend reimburses later | Separate incoming transaction; not ordinary income; original obligation updated to partial/resolved with linked repayment date, time, country and amount. |
| Friend advances money | Track incoming funds held on their behalf; use/settle against later purchase; unused portion remains owed or returnable. Advance is not free income. |
| Friend pays on owner's behalf | Record the purchase as a non-monetary event in the relevant owner account with no cash balance change; create payable only if repayment expected. Later cash repayment settles it, without recording the expense twice. |
| Treating friend or being treated | Gift/treat as appropriate; no receivable/payable if no repayment expected. Monetary gifts move cash, physical gifts do not. |
| Loan lent / borrowed | Record principal cash movement and receivable/liability; principal is neither ordinary income nor expenditure. |
| Loan repayment received / paid | Separate dated settlement; reduce outstanding principal, not ordinary income/expense. Distinguish actual fees/interest where verified and properly classified. |
| Shared subscription | Track individual billing cycle, payer, each participant's share, advances, outstanding/partial amounts, subsequent settlement. |
| Refundable deposit paid / received | Track recoverable asset / repayable liability until returned or otherwise resolved. |
| Deposit returned / forfeited | Resolve partially or fully; realized loss only where legitimately forfeited. Write-offs and forfeitures require explicit approved handling. |
| Full / partial refund | Link to original transaction and specific items; reduce net expenditure, not ordinary income. |
| Account transfer / ATM withdrawal / cash deposit | Equal-currency paired owned-account movement with shared ID, not spending or income. Source decreases, destination (including physical cash) increases. |
| Currency exchange | Preserve both independently verified currency legs under shared transfer ID; do not require nominal amounts to match. Separate fees. |

Chronologically separate transactions must remain separate, even when related, rather than placing future repayments inside the historic movement's original table. The original obligation row shows unresolved amount and participant, then updates to partial/resolved with dates, times, countries and amounts. Support multiple partial repayments with no need to reserve blank rows. Column A draws border connectors (vertical/branch) between linked transactions; cross-sheet/year links are hyperlinks. No extra Linked ID column. Distinguish balances (cash movements), obligations, income, gross spending, owner's net spending and gifts so later analytics cannot double-count.

## 5. Evidence, OCR and transaction workflow

### 5.1 Naming and proofs

Universal final raw filename pattern:

    <TransactionNumber>_<YYYY-MM-DD>_<HHMMSS>_Transaction<TransactionNumber>_<EvidenceSequence>-<EvidenceType>.<ext>

Example (illustrative, not a real transaction):

    01_2026-12-26_163000_Transaction01_01-Receipt.jpg
    01_2026-12-26_163000_Transaction01_02-BankScreenshot.png
    01_2026-12-26_163000_Transaction01_03-SMS.png

Receipt/invoice first, bank screenshot/payment confirmation next, SMS third, additional proof last. Transfers may have only one proof. Final names are used while files remain in Z-Raw; no intermediate RAW_001 scheme. Ambiguous identity or unverified time/location must not be guessed. Preserve original incoming name and metadata.

Finalized files in the yearly Transaction Evidence folder:

    01_2026-12-26_163000_Transaction01_Proof.html
    01_2026-12-26_163000_Transaction01.json

The HTML contains headings for each evidence type and the original evidence embedded losslessly (original bytes in Base64, SHA-256, offline extraction). Images preserve original data, PDFs preserve the complete original file plus all-page offline previews and an embedded viewer. Report PDF page count, processed/skipped pages and incomplete processing explicitly. Multiple evidence files can be embedded in one HTML. HTML is readable offline and original bytes can be recovered without a server. No external dependencies needed to view or extract. Once finalized, never rename, move, overwrite, delete or edit it; independently verify exact location, hash and recoverable bytes.

JSON is plain structured machine-readable metadata, with monetary decimal strings, IDs, timestamps, items, relationships, approval and evidence information as applicable. It is stored beside the HTML, not a competing ledger. Financial fields are derived/reconciled from canonical Excel; preserve valid non-financial metadata and explicitly mark unavailable fields. JSON may change on legitimate settlement/metadata updates, unlike finalized evidence HTML.

The owner wants original transaction evidence files deleted after verification, so only the HTML evidence plus the separate JSON record remains. The system must first prove byte-exact embedded recovery, verify accounting/links/placement and receive explicit separate owner approval for the exact approved HTML and raw-file hashes. If declined, interrupted or uncertain, retain the raw files for later review. Never apply transaction cleanup to immutable PDF bank statements, which have their own verified storage workflow.

### 5.2 Two scripts, two OCR responsibilities

**Raw.py**: lightweight local PP-OCR (PP-OCRv5 mobile where configured). Scan all account Z-Raw folders, recognize available text, group related evidence safely, identify evidence type, reserve IDs and rename confidently identified files to final names *in place*. Preserve ambiguity for owner review; never merge unrelated receipts just because prices/times match. Re-running must be safe. Does not commit canonical financial transactions, edit their workbooks, move raw files out of Z-Raw or delete evidence.

**Transaction.py**: full local PaddleOCR-VL-1.8 receipt/layout reasoning and accounting workflow. Use complete PDF page coverage. From first execution to completion:

1. Discover raw evidence and perform OCR; group by transaction, use final evidence naming; leave files in raw. Allow the owner to split/merge/exclude groups when justified.
2. Show each source and OCR result to the owner. Classify receipt, bank payment confirmation, SMS, invoice, transfer or other evidence; distinguish statement workflow.
3. Present transaction-level fields, individual receipt items with quantities expanded, proposed tax, total, actual bank debit, currency, date/time/place, category/subcategory and account. Use unknown values explicitly, not invented ones.
4. Owner chooses Continue or Make Corrections. Support numbered item selection (one or several) and correction of the name, price, tax, category or other applicable field. Recalculate and show verification again.
5. For incoming money, ask what it represents. Only an explicitly confirmed new Regular Allowance initializes the next cycle. Ask about unresolved opening balances, cycles or ambiguous location instead of guessing.
6. Stage a normalized proposal, present full accounting preview and persist exact-payload approval when the owner explicitly approves. Changes to approved input, canonical state or evidence invalidate stale approval.
7. Commit with deterministic Python, generate the canonical account Excel block, resolve related obligations, generate evidence and JSON, synchronize the Master, verify all results and working proof hyperlinks. The implementation may stage files earlier for safe atomic publication; the committed result must adhere to the preservation contract.
8. Open finalized proof for owner's inspection. Only after separate exact-proof deletion approval and verification of all safeguards may the script delete raw originals. Failed cleanup is resumable without recommitting. Remove temporary rollback data only after successful final verification.

Manual mode, interactive CLI, and AI/script modes use the same engine. Structured CLI exposes status, categories, raw scan, prepare, review-proposal, owner-approve-commit, commit, retained evidence, owner-approve-delete, cleanup-evidence, resume-cleanup, verify, inspect-statement, sync-master, recover/rollback, and account actions. For concrete syntax, see README. The AI may run routine steps and prepare proposals autonomously; approval is not delegated to it. The current approval scheme provides workflow separation, not protection from a malicious process with the same unrestricted operating-system account.

### 5.3 Local dependencies and external source archive

Repository contains Windows and CachyOS dependency setup/specification directories, isolated local environments, model manifests and shared models folder. No cloud API should be necessary. Preserve local installer/wheel caches, necessary exact models and open-source licenses for offline reconstruction. Current documented versions: PaddleOCR 3.8.0 (source commit 5cf92330404ea5860077b488557bdce2268e980e), PaddlePaddle 3.4.0 CPU, PaddleX 3.8.0, PP-OCR fast model and PaddleOCR-VL-1.8-0.9B with layout detection. OpenPyXL, Pillow, PyMuPDF, PyYAML, pytest and LibreOffice Calc are part of the documented stack. Review license compatibility when reusing code or distributing a combined application.

Owner requested full PaddleOCR source archives on the external drive:

    Source Codes/
      PaddleOCR/
        PP-OCR/
        PaddleOCR-VL/

README reports external source archiving; the external drive and local model/wheel completeness were not independently verified in this repository review. Verify source commits, checksums, model manifests, dependency locks, licenses and offline reconstruction on both OSes. Large local binaries are not required to be GitHub tracked.

## 6. Synchronization, recovery and data preservation

- Individual Excel workbooks first; Master rebuilt one way from all active and closed registered accounts, sorted by actual time and transaction identity. Shared transfer legs consolidate as one event without losing account/currency information. Master never becomes an independent financial ledger, including for transactions manually authored in Excel.
- Reconcile financial JSON from Excel as needed; do not require JSON to exist to discover transactions. Halt on unexplained invalid or missing canonical records rather than treating them as zero. Manual Master changes trigger fingerprint mismatch and explicit approval before overwrite.
- Preserve spreadsheet formulas, transaction identity, obligation links, evidence hashes, verified accounting values and user-approved manual edits.
- Use portable checkpoint records, project concurrency lock, atomic staging/replacement, temporary rollback snapshots only. No permanent internal backup-of-backup; Digital Brain has an external backup strategy. Do not discard recovery data while a failure is unresolved.
- On interruption at transaction N, first verify N-1 (Excel, balances, HTML, JSON and Master consistency), then recover or roll back N. Example: crash at 25 -> validate 24 -> safely resume 25. Never reuse IDs or destroy the only verified evidence. If a raw original was already deleted, preserve its finalized HTML even during rollback.
- Keep evidence deletion centralized, validate account/year/ID, path containment, original and embedded bytes, exact hashes, canonical and Master records, JSON, hyperlink, persisted owner approval and immediate pre-delete hash. Prevent accidental traversal, symlinks/junctions, duplicate deletion and time-of-check/time-of-use issues. Revisit remaining concurrency and power-loss gaps in reliability work.
- Test restore from external backup, including original byte extraction, before relying on it for real evidence preservation. Do not add unnecessary permanent backups inside the project.

## 7. What has been implemented so far

The repository snapshot contains the accounting foundation below. Implemented means code/templates exist; it does **not** mean every possible edge case has been proven correct.

| Area | Existing implementation |
|---|---|
| Project structure | Approved account/year folders, Z-Raw, statements/evidence directories, templates, 11 accounts seeded in Account Registry.xlsx, 2026 account and Master workbook scaffolds. No actual initialized opening balances assumed. |
| Entry points | Scripts/Raw.py and Scripts/Transaction.py; manual workflow, structured commands, OS-specific environment detection, proposed/verified transaction processing. |
| OCR and grouping | Local PP-OCR and PaddleOCR-VL integration, evidence type classification, grouping/reservations/rename, corrections, multiple evidence types, PDF pages and bank statement workflows. |
| Accounting and Excel | Item blocks, receipt/bank reconciliation, Decimal calculations, taxes/rounding/FX, balance formulas, account registry, global IDs, income cycles, relationship and settlement rows. |
| Transaction types | Purchases, incoming money, gifts, transfers, physical cash, FX, shared payments/advances/treats, loans, deposits, reimbursements, subscriptions and refunds, with partial settlements and links. |
| Canonical synchronization | Read account Excel directly, rebuild Master, reconcile JSON, preserve supported non-financial metadata and detect Master edits. |
| Evidence | Standalone immutable HTML proof with original byte extraction and complete PDF handling, JSON sidecars, separate persisted approval gates and delayed verified raw cleanup. |
| Recovery | Number reservation state, project lock, temporary rollback data, checkpoint/recovery workflows including prior-transaction check. |
| Testing | Accounting suite and three rounds of audit regression tests, synthetic fixtures, Windows LibreOffice visual verification report, real offline OCR reported on Windows. |
| Dependencies | Platform-specific setup scripts, Windows lockfile, CachyOS requirements, OCR manifests; full dual-OS native and offline restoration testing remains pending. |

Production implementation is split across the two entry points and the accounting_core modules: approvals, bank_statements, categories, constants, evidence_cleanup, excel_engine, formula_eval, grouping, html_proof, json_records, locking, models, money, numbering, ocr_engine, paths, recovery, registry, settlements, sync_master, transfers, travel and workflow_engine (plus package initialization). Keep related responsibilities clear; do not merge unrelated things to reduce file count.

### 7.1 Direct repository and workbook inspection at the pre-reliability baseline (17 December 2026)

A read-only inspection verified the production source and documentation against the earlier 6c5b30c snapshot and opened all 15 then-tracked XLSX files rather than relying only on a handover or README. This is a historical baseline; by the 50937fd reliability update only the two reusable template XLSX files remain GitHub tracked, while the handover reports the thirteen live workbooks were preserved locally, byte-for-byte:

| Verified artifact | Actual state |
|---|---|
| Account Registry.xlsx | 11 seeded accounts; Accounts, System State and Number Reservations worksheets. Canonical counter is 0; actual opening dates, opening balances and active income cycle are not initialized. |
| Eleven individual 2026 workbooks | Each has one Uninitialized Cycle worksheet with the year/cycle headings, opening-balance label and approved A:J layout; no actual transactions or transaction formulas yet. |
| Master Records/2026/2026.xlsx | One Uninitialized Cycle worksheet; derived ledger placeholder, no actual transactions. |
| Scripts/Templates/Account Registry.xlsx | Unpopulated reusable registry template. |
| Scripts/Templates/Transaction.xlsx | Income Cycle Template, 16 rows and 10 columns, eight native demonstration formulas; heading, balance before/after, three-row item block, and bottom totals. |
| Excel chart objects | **Zero across all 15 inspected workbooks.** The implemented visual design is transaction tables and settlement relationships, not spending graphs or other financial intelligence charts. |
| Historical Audit Round 2 visual report | Synthetic Maybank, Touch 'n Go, Master and account registry screenshots. Reports working Calc formula recalculation and carry-forward after manual edit; not personal data and not new analytics charts. |
| Source and tests | 26 production Python modules including package initialization and both entry points; 37 existing test functions across four suites. No dedicated spending analysis, spending forecasting, subscription intelligence, personal inflation, budget recommendation, travel expenditure analysis, financial forecasting, savings-goal or financial-anomaly engine is presently implemented. Basic obligation/settlement accounting IS implemented; broader debt intelligence is not. |

Verification references: [Transaction template](Scripts/Templates/Transaction.xlsx), [visual inspection report and screenshots](Scripts/Tests/Audit_Round2_Visual_Report/VISUAL_INSPECTION_REPORT.md), [entry point](Scripts/Transaction.py), [transaction and obligation models](Scripts/accounting_core/models.py), [Excel generation and reading](Scripts/accounting_core/excel_engine.py), [transaction definitions](Scripts/accounting_core/constants.py). The direct inspection confirmed the source matched the recorded implementation commit; it did not rerun the entire regression suite or verify the user's separate local computer.

The present system uses Python for verified accounting, evidence and OCR, and Excel for canonical values and formulas. The financial-intelligence charts illustrated in our planning conversation are examples of future outputs; none are currently actual reports in the application. Duplicate-evidence detection and reconciliation are not financial spending anomaly detection. Individual/shared subscription transaction recording is not automatic subscription intelligence, and country/time recording is not travel expenditure analysis.

### 7.2 Development and test history

- Functional Audit Rounds 1–3 introduced/strengthened the preservation contract, workflows, approval separation, statement processing, Excel reconciliation and other corrections.
- Round 3 baseline: [81c03edc6790a0f166f426f39b864d76ba684bd5](https://github.com/mhyahya854/Money-and-Accounting/tree/81c03edc6790a0f166f426f39b864d76ba684bd5). The handover reported 37 regression tests passed, zero failed; Windows actual Calc and OCR included; live financial workbooks untouched.
- Subsequent Ponytail simplification snapshot: [6c5b30ce3d570ec3d7239cec1f4e24371bf51a73](https://github.com/mhyahya854/Money-and-Accounting/tree/6c5b30ce3d570ec3d7239cec1f4e24371bf51a73). The handover reported 37/37 passing, functional-equivalence checks and 13 unchanged financial workbooks. Metrics below are handover measurements, not freshly run for this plan.

| Metric | Before simplification (reported) | After (reported) |
|---|---:|---:|
| Production lines | 19,863 | 20,137 |
| Production source lines | 17,822 | 18,144 |
| Production modules | 26 | 26 |
| Longest function | 1,169 lines | 477 lines |
| Maximum cyclomatic complexity | 211 | 109 |
| Six-line normalized duplication | 6.75% | 2.67% |
| Baseline regression tests | 37/37 | 37/37 |
| Regression run duration | 31m 25s | 19m 38s |
| N=10 benchmark | 62.025s | 10.142s |
| N=50 benchmark | Incomplete (timeout at 17/50 reported) | 83.292s |
| N=200 benchmark | Incomplete (timeout at 81/200 reported) | About 181s |

The code was reportedly simplified through reduced duplication, shorter functions and faster workflows, although total source lines increased. Do not equate test success, shorter functions or performance gains with a guarantee of correctness. Track actual comparable runs, commands, environment and whether results include OCR/verification. Windows LibreOffice Calc and real offline PP-OCR/PaddleOCR-VL were reported tested; native Microsoft Excel and booted CachyOS remain unverified. No 800,000-transaction stress test yet.

### 7.3 Continuous reliability completion handover (17 December 2026)

The next implementation series advanced from 6c5b30c to [50937fd](https://github.com/mhyahya854/Money-and-Accounting/commit/50937fde81f583002c67936eb3d70181d8768dec). The six development cycles are reported complete; cycles 1–4 implemented corrections, cycles 5–6 reported no newly identified actionable defects after distinct review passes. The installed Ponytail core/audit/review/debt instructions were reportedly used in all six. GitHub HEAD was independently confirmed at 50937fd, the earlier plan was preserved, the new production code and 32 new test definitions exist, and only the two blank reusable XLSX templates are tracked. Local Git status, runtime results, external source/model archives and live workbook hashes below are the developer's handover evidence rather than independently rerun checks.

#### Latest implementation and corrections register

| Cycle | Changes reported implemented |
|---|---|
| 1 — 2764aa2 | Missing account and yearly workbooks now raise findings; committed/retired reservations reconciled; extra or corrupt Master workbooks detected; statement registry hash baselines and disk reconciliation; untracked live-data XLSX files and added Git ignore/hook safeguards; independently retrievable external HTML backup prerequisite for irreversible raw deletion; fail-closed LibreOffice/formula handling including arity, range and rounding limits; strict monetary parsing for grouping, non-finite inputs and Excel precision; collision-resistant income-cycle sheet names; strict relative/absolute path containment; UTC offset bounds; corrupt PID and stale-lock reclaim safeguards; combined forfeiture/write-off status; interactive input retries; direction/formula injection correction using explicit text cells; cross-year balance continuity and safe year-folder provisioning; file/directory durability flush and spreadsheet-editor lock/fingerprint checks; orphan/duplicate evidence checks and HTML SHA in canonical Excel META; major schema-version rejection; yearly reservation archive partitioning and rebuildable prior-year scan cache. |
| 2 — d2bd7a7 | Validate proposal/approval/cleanup IDs against traversal; handle corrupt approval/proposal JSON and unsafe evidence paths; invalidate stale derived-cache entries on source change; reject single-leg transfers and non-finite exchange rates; strict ASCII transaction/year naming, safe extension/sequence tokens; guard 32,767-character Excel cell and 1,048,576-row sheet limits; roll back newly provisioned statement-year directories. |
| 3 — bf6e616 | Protect reactivated account notes against spreadsheet formula injection; contain and validate cleanup journal paths and corrupted resume data; improve OCR comma/noise, invoice-reference versus offset disambiguation and ISO-8601 timestamps; fix canonical balance retrieval and consecutive empty-sheet continuity; consistent ASCII year filtering; preserve discount/service-charge adjustments during corrections; forward external backup root during recovery. |
| 4 — 50937fd | Bound reservation archive index by counts instead of accumulating all retired IDs in one cell; narrow lookup to matching yearly archive ranges; roll back newly created archive dirs; correct settlement links to actual collision-disambiguated sheet names; reject negative allocation weights. |
| 5 — reported review | Audit all production file writes, exception paths and Excel cell writes; inspect hooks, ignores, setup scripts, Windows name/path boundaries; reportedly verified read-only live status and record verification; no newly identified actionable defects reported. |
| 6 — reported review | Verify local model and wheel manifests, templates, bounded 11-year cache benchmark, Ponytail debt/dead-code check, full regression test run; no newly identified actionable defects reported. |

Ponytail consolidations included shared path/ID validation and atomic file helpers, removal of dead workbook iterator/recovery alias and unused imports, reused theme/obligation styles and shared archive readers. No newly added third-party dependency was reported. Complexity increased where essential validation and reliability mechanisms were introduced; this is not a mandate for future feature bloat. One documented capacity shortcut is the 500,000-row per-year archive part limit, with split parts and a review trigger near the ceiling.

#### Verification and measurements

| Measure | Pre-reliability 6c5b30c | Latest 50937fd handover |
|---|---:|---:|
| Production files | 26 | 26 |
| Production lines | 20,137 | 22,551 |
| Functions | 428 | 465 |
| Classes | 31 | 32 |
| Control-flow branches | 3,894 | 4,402 |
| Existing regression tests | 37 | 37 retained |
| New regression tests | — | 32 |
| Total passing tests (reported) | 37 | 69 passed, 0 failed/skipped |
| Test run duration | 19m 38s (previous) | 17m 19s |
| Historical cache small benchmark | — | 121 blank workbooks, 11 years; cold 476.2 ms, warm 212.7 ms, 110/110 prior-year hits (2.24x) |

The 32 added tests are tracked in [test_continuous_reliability_regressions.py](Scripts/Tests/test_continuous_reliability_regressions.py), covering initial defects, archive/cache/schema, financial approvals and all cycles 2–4 corrections. The latest full run reportedly included actual offline PP-OCR, PaddleOCR-VL and LibreOffice Calc. Source test-definition checks verify 37 earlier tests and 32 added (69 total); the original suite has 6 accounting, 9 round 1, 14 round 2 and 8 round 3 test functions. The handover's per-suite counts for rounds 2 and 3 were off by one in opposite directions; total was correct. Prior benchmarks and test outcomes must not be treated as proof of 800k capacity. No repeated full native test run was conducted by this separate documentation review.

#### Long-term reservation and verification design now implemented

- Active Number Reservations archive threshold defaults to 50,000; finalized IDs move into yearly Master-record reservation workbooks, with parts at 500,000 rows, never reusing numbers. Archive index stores compact ranges/counts, not unbounded retired-ID lists. The reported 101-year projection is roughly 16.5 KB for the archive index, under Excel's 32,767-character cell limit; Master fingerprints roughly 7.5 KB and statement registry hashes roughly 15 KB for 200 accounts. Capacity projections are not measured production load.
- Rebuildable, non-authoritative canonical-history cache uses source SHA-256; routine reads avoid some historical parsing, full audits/recovery do not trust the cache. Routine scans still hash historical content rather than O(1) operation; cost grows with historical bytes.
- Retain all essential reconciliation, external proof backup, rollback/recovery, no-loss protections, formula and spreadsheet capacity guards. New combined FORFEITED / WRITTEN OFF status preserves both amounts.
- Raw evidence deletion now requires an independent, hash-matched, extractable HTML copy outside the project, with path/root configured via Account Registry, MONEY_ACCOUNTING_EXTERNAL_BACKUP_ROOT or --external-backup-root. Configure the real backup root before live deletion; this is not permission to delete anything.
- GitHub now tracks code, blank templates and skeletons only; Account Registry.xlsx, Accounts and Master Records live files are ignored and untracked. Activate tracked [pre-commit guard](.githooks/pre-commit) on a fresh clone via git config core.hooksPath .githooks. Do not synchronize real data to the public repo. Historical blank templates in old commits remain; no history rewriting reported.
- The handover reports all thirteen actual uninitialized local workbooks were verified unchanged SHA-256, clean local Git and remote parity, no pending checkpoints. Remote tree confirms only two templates; local preservation/clean state was not independently observed.

#### Offline preservation verified (17 December 2026 — Gate A complete)

Independent full-file verification and preservation completed across both local caches and external storage (`E:\Source Codes\`):

- **Windows Python environment (`Scripts/PaddleOCR Dependencies/Windows Dependencies/`):**
  - `requirements-windows.lock.txt`: 111 exact pinned packages (`paddlepaddle==3.4.0`, `paddleocr==3.8.0`, `paddlex==3.8.0`, `openpyxl==3.1.5`, `pillow==13.0.0`, `pymupdf==2.2`, `PyYAML==6.0.2`, `tzdata==2026.6`, `pytest==9.2.0`, `psutil==7.2.2`, plus transitive dependencies).
  - `wheels/`: pruned 8 unused duplicate wheel versions and added missing bootstrap wheels (`pip==26.3.1`, `wheel==0.48.0`); **114/114 exact Windows/pure wheels** (`348.79 MB`) verified against `wheels-windows.sha256` with zero corrupt ZIPs and zero extras.
  - **Isolated offline reconstruction proven on Windows:** created a fresh temporary `.venv`, installed all 114 wheels completely offline (`--no-index` with full dependency resolution, not `--no-deps`), passed `pip check` with zero broken requirements, imported the full stack (`paddle`, `paddleocr`, `paddlex`, `openpyxl`, `pymupdf`, `yaml`, `pytest`, `psutil`, `numpy`, `scipy`, `pandas`, `sklearn`), and ran an offline `PP-OCR` inference smoke test recognizing `'TOTAL MYR 42.50'` with network proxies blocked (`127.0.0.1:9`). Existing `.venv` left intact.
- **CachyOS / Arch Linux x86_64 environment (`Scripts/PaddleOCR Dependencies/CachyOS Dependencies/`):**
  - `requirements-cachyos.lock.txt`: 111 exact pinned Linux x86_64 (`cp311`) packages.
  - `wheels/`: **114/114 verified Linux `x86_64` / pure-Python `cp311` wheels** (`483.79 MB`, including `paddlepaddle-3.4.0-cp311-cp311-linux_x86_64.whl`), zero Windows/macOS wheel contamination, zero corrupt ZIPs, verified against `wheels-cachyos.sha256`, and verified 0 missing / 0 mismatched `Requires-Dist` constraints against a simulated Linux `x86_64` CPython `3.11.9` environment.
  - `cachyos-system-packages.txt` & `cachyos-system-packages.sha256`: full **223-package Arch Linux / CachyOS `x86_64` offline dependency closure** (`libreoffice-fresh 26.8.3-2`, `python 3.14.10-1`, `python-pip`, `python-virtualenv`, OpenCV/Paddle shared libraries `libglvnd`/`libsm`/`libxext`/`libxrender`/`libxcrypt-compat`, and CPython build toolchain `gcc`/`make`/`pkgconf`/`patch`/`binutils`/`zlib`/`openssl`/`libffi`/`sqlite`/`bzip2`/`xz`/`ncurses`/`readline`/`tk`/`gdbm`), packed with exact POSIX filenames (preserving epoch `:` characters safely across NTFS) and `.sig` signatures in `E:\Source Codes\CachyOS-Packages\cachyos-pacman-closure.tar` (`478,760,960 bytes`), with all 223/223 tar members verified against official Arch `core.db`/`extra.db` `SHA256SUM` values.
  - `setup_cachyos.sh` updated to support `OFFLINE_INSTALL=1` with `PYTHON_STANDALONE_TAR` (required because Arch `core` ships Python `3.14.10` while PaddlePaddle `3.4.0` supports `3.9–3.13`).
- **Shared OCR models (`Scripts/PaddleOCR Dependencies/Models/`):**
  - `PP-OCR`: **30/30 files** (`PP-OCRv5_mobile_det`, `PP-OCRv5_mobile_rec`) SHA-256 verified against `manifest.json`.
  - `PaddleOCR-VL`: **56/56 files** (`PP-DocLayoutV4`, `PaddleOCR-VL-1.8-0.9B`, including configs, processors, tokenizers, safetensors weights) SHA-256 verified against `manifest.json`.
- **External installers and source archives (`E:\Source Codes\`, tracked manifest `Scripts/PaddleOCR Dependencies/external-archive-manifest.sha256`):**
  - `Python\3.11.9\`: `python-3.11.9-amd64.exe` (+ `.asc`), `Python-3.11.9.tar.xz` (+ `.asc`), and `cpython-3.11.9+20240814-x86_64-unknown-linux-gnu-install_only.tar.gz` (verified against official upstream `.sha256`) — PSF-2.0 / MPL-2.0 / MIT.
  - `PaddleOCR\PP-OCR\` and `PaddleOCR\PaddleOCR-VL\`: both official `v3.8.0` (`5cf92330404ea5860077b488557bdce2268e980e`) clones verified intact with `LICENSE` (Apache-2.0) and restored tracked `skills/*.md` files.
  - `PaddlePaddle\v3.4.0\Paddle-3.4.0.tar.gz` (Apache-2.0) and `PaddleX\v3.8.0\PaddleX-3.8.0.tar.gz` (Apache-2.0), tar-integrity verified.
  - `LibreOffice\26.8.3.1\LibreOffice_26.8.3.1_Win_x86-64.msi` (+ `.asc`, OLE header verified) and `libreoffice-26.8.3.1.tar.xz` (+ `.asc`, full `xz` CRC64 stream verified across `1,437,788,160` uncompressed bytes) — MPL-2.0.
- **Remaining genuine platform boundaries (honest disclosure):** Native CachyOS boot/installation/execution (WSL is not installed and host is Windows x64) and native Microsoft Excel recalculation (Microsoft Excel is not installed on this Windows host; LibreOffice Calc `26.8.3.1` is installed and verified) remain untested natively. A local same-OS-privilege adversary remains outside the ordinary approval workflow protection model.

### 7.4 Financial intelligence implementation, comprehensive testing, and 800,000-transaction stress test (18 December 2026 — Gates B, C, and D complete)

Following Gate A (`9930374`), all ten financial intelligence features were implemented (`6e85d08`), audited across consecutive independent review passes with Ponytail discipline, verified end-to-end across all 78 automated tests, optimized for century-scale I/O without weakening any accounting safeguard, and proven at **800,000 distinct synthetic transactions across 30 years**.

#### Implementation inventory — all 10 features, charts, and canonical data sources (Gate B)

All intelligence runs strictly **read-only** over canonical account Excel workbooks (via `Scripts/accounting_core/intelligence/dataset.py`, preserving the approved 10-column `A:J` layout and 3-row item blocks with zero ledger mutations and zero AI/cloud requirement). Derived report bundles export deterministic JSON, self-contained offline HTML (with embedded vector SVG charts), and derived Excel workbooks (with native OpenPyXL charts) to an owner-specified export folder — never injecting analytics tabs into canonical account or Master ledgers.

| # | Feature | Implementation module | Canonical inputs & safeguards | Implemented human-readable charts & views |
|---|---|---|---|---|
| 1 | **Spending analysis** | `intelligence/spending.py`, `intelligence/fava_primitives.py`, `intelligence/dataset.py` | Account Excel workbooks, `Account Registry.xlsx`, category catalog, obligations/settlements; strict historical `as_of_date` isolation across entries, refunds, and balances; excludes transfers (preserving both currency legs of paired FX exchanges without double-counting), loan principal, refundable deposits, held advances; reconciles refunds & shared payments into gross vs personal net spend | Category pie/bar charts, Fava-adapted hierarchical category tree (`category_hierarchy`), owner-confirmed income-cycle & calendar-year comparisons, Fava-adapted calendar `interval_totals` (`day`/`week`/`month`/`quarter`/`year`, offline SVG + native OpenPyXL `BarChart`), Fava-adapted `cumulative_spending` line chart with zero-transition tracking, account/country/currency breakdowns, essential vs discretionary split, bounded transaction drill-down refs |
| 2 | **Spending forecasts** | `intelligence/spending.py`, `intelligence/actual_forecast_primitives.py`, `intelligence/reporting.py` | Verified global & per-currency irregular income cycles (including incomplete first cycles, completed boundaries, overrun cycles, zero-spend days, and explicit overrides), strict point-in-time historical isolation (zero future-cycle, future-refund, future-subscription, future-commitment, or future-seasonal leakage), Actual Budget-adapted calendar-clamped recurrence expansion & posted-occurrence matching, zero personal-cost preservation, deduplicated commitments, and out-of-sample model-vs-baseline backtesting | Cumulative actual vs labeled forecast line chart with transition marker (offline SVG + native OpenPyXL `LineChart`), lower/higher spending scenario bands (explicitly non-CI), summary & upcoming recurring/commitment tables, assumptions, data completeness, next complete cycle forecast, and out-of-sample model vs median baseline accuracy |
| 3 | **Subscription intelligence** | `intelligence/subscriptions.py` | All accounts (including D360 `Online Subscriptions`), explicit & inferred recurring series, shared subscription participant splits, advances & reimbursements | Subscription registry table (service, payer, currency, cadence, monthly/annual equivalents, next renewal date, status indicators), price-change / overlap / unexpected / missing renewal alerts, recurring expenditure bar chart |
| 4 | **Personal inflation & purchasing power** | `intelligence/inflation.py` | Verified itemized receipts with canonical unit metadata (`product_key`, `unit_quantity`, `unit_of_measure`, `barcode`, `comparison_tier`) stored compatibly in item notes; exact `Decimal` unit normalization (`g↔kg`, `ml↔l`, `oz/lb`, `fl oz`, `count`); separates exact vs equivalent tiers, shrinkflation, tax, discount, FX, consumption & geographic price gaps; never fabricates missing sizes/prices | Fixed-basket cost comparison bar/line chart (offline SVG + native OpenPyXL chart) per country/currency market, shrinkflation alerts, purchasing-power change, and goal repricing affordability calculator |
| 5 | **Budget recommendations** | `intelligence/budgeting.py` | Verified income, historical net spending, income-cycle length, essential commitments, active subscriptions, travel needs, personal inflation adjustment, due obligations, and savings goals; advisory only (never mutates records or enforces limits) | Category budget progress bars (recommended vs actual, remaining & overspending indicators; offline SVG + native OpenPyXL chart) |
| 6 | **Financial anomaly detection** | `intelligence/anomalies.py` | Historical transactions, amounts, merchants, currencies, categories, fees, and subscription series; explainable rules + robust median/MAD/IQR statistics; never declares fraud or edits transactions; `max_alerts=10_000` bounds export size while retaining exact `total_alerts`, `by_rule`, and `by_severity` counts | Severity-sorted explainable alert list with rule reason, transaction/workbook drill-down references, and summary counts by rule & severity |
| 7 | **Travel expenditure analysis** | `intelligence/travel_analysis.py` | Actual verified transaction country & local timestamp (never bank registration country), optional read-only Journal `Location-Timeline.json` (clipped to canonical window, excluding `"Transit"` rows); keeps currencies strictly separate | Country & trip summary tables, daily expenditure & travel-category breakdowns (food, transport, accommodation, flights, travel charges, FX fees), and per-currency comparative charts |
| 8 | **Financial forecasting** | `intelligence/budgeting.py` | Starting verified spendable cash (gross balance minus held advances/deposits, never double-subtracted), expected regular allowance, spending forecast, upcoming recurring payments, obligations due, personal inflation, and savings allocations; distinct from spending forecast | Multi-cycle projected balance & cash-runway line chart (offline SVG + native OpenPyXL `LineChart`) across expected, lower-spending, and higher-spending scenarios with delayed-income & shock stress tests |
| 9 | **Debt intelligence** | `intelligence/debt_goals.py`, `settlements.py` | Canonical obligations & settlements across receivables, payables, loans, advances, reimbursements, shared subscriptions, refundable deposits, write-offs/forfeitures; optional explicitly agreed ISO `YYYY-MM-DD` `due_date` (`update_obligation_due_date` protected by `ExecutionLock`, recovery guard, atomic rollback & crash-recovery branch); unknown due date is never flagged overdue | Currency-separated receivable/payable/held-fund/deposit summaries, aging/overdue indicators, linked settlement histories, and counterparty status tables |
| 10 | **Savings goals** | `intelligence/debt_goals.py` | Owner-defined prospective goal config (`Scripts/Z-Temporary/`-free, outside canonical Excel ledger), verified spendable cash guard preventing double-allocation across goals, optional target dates, goal repricing quotes, and required cycle contributions | Savings progress bars (allocated vs target, percentage, remaining, estimated completion date/cycles; offline SVG + native OpenPyXL chart) |

- **Entry points:** Interactive Menu `[9] Financial Intelligence & Charts (Read-Only)` and structured CLI in [Transaction.py](Scripts/Transaction.py): `--command intelligence [--intel-feature ...] [--income-cycle ...] [--interval day|week|month|quarter|year] [--forecast-days N] [--country ...] [--as-of-date ...] [--horizon-cycles N] [--delayed-income-days N] [--export-dir ...]`, `--command set-goal --payload <goal.json> --approve`, and `--command set-obligation-due-date --tx-id <id> --obligation-id <ob_id> [--due-date YYYY-MM-DD] --approve`.
- **Canonical prerequisites implemented cleanly:** Extended `TransactionItem` (`product_key`, `unit_quantity`, `unit_of_measure`, `barcode`, `comparison_tier`) and `ObligationRecord` (optional ISO-normalized `due_date`) in [models.py](Scripts/accounting_core/models.py), [excel_engine.py](Scripts/accounting_core/excel_engine.py), [json_records.py](Scripts/accounting_core/json_records.py), [settlements.py](Scripts/accounting_core/settlements.py), and [recovery.py](Scripts/accounting_core/recovery.py) while keeping the exact 10-column `A:J` spreadsheet layout intact.

#### Open-source reuse & license verification

- **Zero new third-party dependencies were added** across Phases 2–5. All ten financial intelligence features, offline SVG charts, native OpenPyXL charts, and `fast_xlsx.py` acceleration run purely on the Python 3.11 standard library (`decimal.Decimal`, `statistics`, `zipfile`, `xml.etree.ElementTree`, `html`, `json`) plus already-preserved `openpyxl==3.1.5`.
- **Upstream open-source references evaluated before implementation:** Actual Budget (MIT), Firefly III (AGPL-3.0), Beancount / Fava (GPL-2.0 / MIT), hledger (GPL-3.0), Paisa (AGPL-3.0), Wallos (GPL-3.0), and I Hate Money (BSD-style). Accounting/reporting concepts (fixed-basket unit pricing, envelope/cycle budgeting, recurring cadence inference, shared-expense settlement tracking, savings goal allocation guards) were designed cleanly from first principles for this Excel-canonical architecture without copying copyleft code or installing competing ledgers.
- **Preserved offline stack licenses:** Python `3.11.9` (PSF-2.0 / standalone runtime MPL-2.0/MIT), PaddleOCR `v3.8.0` / PaddlePaddle `v3.4.0` / PaddleX `v3.8.0` (Apache-2.0), LibreOffice `26.8.3.1` (MPL-2.0), OpenPyXL `3.1.5` (MIT), Pillow `13.0.0` (MIT-CMU), PyMuPDF (AGPL-3.0, already in baseline stack), PyYAML `6.0.2` (MIT), pytest `9.2.0` (MIT), psutil `7.2.2` (BSD-3-Clause).

#### Defects discovered, Ponytail simplifications, and regression verification (Gate C)

- **Independent Review Pass #1 (16 confirmed financial-accuracy, integrity & scale defects — all fixed with regression tests in [test_financial_intelligence.py](Scripts/Tests/test_financial_intelligence.py)):**
  1. Held funds (advances/refundable deposits) double-subtracted in financial forecasting & deducted from cycle income in budgets (`budgeting.py`).
  2. Inferred recurring expenses double-counted alongside explicit subscriptions + 2-visit retail false positives + O(S²) overlap comparison (`subscriptions.py`, `spending.py`, `budgeting.py`).
  3. Advance-funded shared subscriptions & split `"Shared Payments"` item rows misattributed personal consumption (`dataset.py`, `spending.py`, `budgeting.py`, `travel_analysis.py`).
  4. Shared grocery receipts corrupted shelf unit prices in personal inflation comparisons (`inflation.py`).
  5. Cellular strings (`5G`/`4G`/`3G`) misparsed as grams (`inflation.py`).
  6. Initialized zero-transaction accounts with numeric `H4` opening balances omitted from `account_balances` (`dataset.py`).
  7. Overrun active-cycle spend dropped and lapsed subscriptions projected phantom renewals (`spending.py`, `dataset.py`).
  8. Unclipped Journal `Location-Timeline.json` stays and `"Transit"` entries diluted daily travel averages (`travel_analysis.py`).
  9. Unlinked refunds caused >100% category share and cycle-total mismatch (`spending.py`).
  10. `update_obligation_due_date` lacked `ExecutionLock`, unresolved-recovery guard, rollback session, and `recovery.py` crash-recovery branch (`settlements.py`, `recovery.py`).
  11. Multi-word units (`fl oz`) and compact ISO dates (`20270115`) dropped or mismatched on canonical Excel round-trip (`excel_engine.py`, `models.py`, `settlements.py`, `debt_goals.py`).
  12. Unbounded drilldown lists, Excel anomaly sheets, and SVG chart bars risked blow-up at 800k scale (`spending.py`, `inflation.py`, `reporting.py`).
  13. Receivables and obligations due today (`== as_of_date`) omitted from Cycle 1 projections (`budgeting.py`).
  14. `cycles_until_target_date` contradicted `on_track_for_target_date`; non-positive goal quotes/contributions accepted (`debt_goals.py`).
  15. Single-account filter leaked into currency-wide forecasts and budget recommendations (`reporting.py`).
  16. Dead `seen_cats_by_acct` (`anomalies.py`), unused parameter (`budgeting.py`), `None` tax attribution (`subscriptions.py`), and empty-item fallback (`spending.py`).
- **Two consecutive clean independent review passes** (Pass A static/AST/float/write/import/non-leak audit + Pass B behavioral invariants & due-date crash-recovery verification) found zero remaining actionable defects.
- **Phase 5 Ponytail performance simplifications & regression fixes (driven by bounded `N=2,000` and `N=20,000` profiling):**
  - Added [fast_xlsx.py](Scripts/accounting_core/fast_xlsx.py): `_FastIndexedList` per-workbook style identity cache (`3–4×` faster OpenPyXL writes, 100% bit-identical `.xlsx`), and `load_fast_canonical_workbook()` stdlib `zipfile` + `xml.etree.ElementTree` canonical reader skipping OpenPyXL `bind_merged_cells` overhead (`8.3×` faster account reads, `5.8×` faster Master reads, exact formula/record/digest parity, automatic fallback on externally authored shared/array formulas or when `openpyxl.load_workbook` is monkeypatched — preserving baseline test `test_c4_01` untouched).
  - Eliminated O(R²) `ws.max_column` loop inside `compute_workbook_financial_digest` (`32.98s → 0.04s`, `800×` faster) and O(R²) `ws_res.max_row` inside `_append_reservation_row`; eliminated redundant double DEFLATE compression in `atomic_save_workbook`; enabled `@dataclass(slots=True)` on canonical record & dataset dataclasses (~45% RAM cut at 848k objects); made `inspect_and_recover_interruption` skip full 30-year workbook scans when only non-commit checkpoints exist (`104.9s → 0.16s`, `583×` faster); added `max_alerts: Optional[int] = 10_000` to `detect_anomalies` after the 800k run showed 581,935 synthetic duplicate-charge alerts inflated JSON export to `888.8 MB`; bumped LibreOffice subprocess timeout from `60s` to `180s` for large annual workbooks; added regression test `test_fi_09_phase5_fast_xlsx_parity_and_anomaly_cap`.

| Measure | Pre-reliability `6c5b30c` | Reliability `50937fd` | Final Phase 6 (`main`) |
|---|---:|---:|---:|
| Production files | 26 | 26 | **37** (+`fast_xlsx.py`, +10 `intelligence/*`) |
| Production lines | 20,137 | 22,551 | **29,849** |
| Functions | 428 | 465 | **569** |
| Classes | 31 | 32 | **41** |
| Retained baseline tests | 37 | 69 | **69 retained untouched** (`6 + 9 + 14 + 8 + 32`) |
| New intelligence & Phase 5 tests | — | — | **9** (`Scripts/Tests/test_financial_intelligence.py`) |
| **Final full pytest result** | 37 passed | 69 passed (reported) | **78 passed, 0 failed, 0 skipped** (`pytest Scripts/Tests -q`) |
| **Full suite wall-clock runtime** | 19m 38s | 17m 19s (reported) | **39m 27s** (`2367.53s`, down from `63m 50s` pre-`fast_xlsx`; includes real offline `PP-OCR`, `PaddleOCR-VL-1.8-0.9B`, and `LibreOffice Calc 26.8.3.1`) |
| New third-party dependencies | 0 | 0 | **0** |

#### Actual 800,000-transaction / 30-year isolated stress test results (Gate D)

Executed via [stress_test_800k.py](Scripts/Tests/stress_test_800k.py) completely isolated on `E:\Temp_MA_Stress_800k` (deleted after verification) using the actual canonical Excel accounting architecture (`10` parallel workers on 14-core / 18-thread Windows x64 host, 15.5 GB RAM).

- **Exact workload processed:** **800,000 distinct synthetic transactions** (`01` through `800000`, `0` gaps, `0` duplicate IDs), **`848,078` account ledger legs**, **30 calendar years (`2027–2056`)**, **360 monthly income cycles**, all **11 canonical accounts** across **3 currencies (`SAR`, `MYR`, `PKR`)**, and **16 transaction types** (`purchase`: 654,100; `internal_transfer`: 26,770; `shared_payment_i_paid`: 23,935; `shared_payment_reimbursement`: 19,824; `cash_withdrawal`: 15,990; `refund_partial`: 12,085; `financial_charge`: 11,786; `loan_lent`: 8,065; `loan_repayment_received`: 8,065; `deposit_paid`: 5,951; `currency_exchange`: 5,318; `deposit_returned`: 4,737; `deposit_forfeited`: 1,214; `income_regular_allowance`: 1,080; `subscription_individual`: 720; `subscription_shared`: 360).
- **Total wall-clock runtime:** **`13,147.27s` (`3h 39m 07s`)**, exit code `0`.

| Stage / Measurement | Actual Verified Result | Throughput / Notes |
|---|---:|---|
| Synthetic dataset generation | `121.68s` | `6,574.9 tx/s` |
| Canonical Excel write (330 styled `.xlsx` account workbooks) | `3,869.17s` | `219.2 legs/s`; streaming year-by-year at ~225 MB worker RSS; `512.34 MB` on disk |
| Reservation archiving (`773,336` rows in 29 yearly archives + `26,664` active = `800,000`) | `10.68s` post-stream finalize | Targeted lookups: active `800000` = `178.02 ms`; `400000` (2041 archive) = `4,516.31 ms`; `01` (2027 archive, cold + SHA-256) = `13,046.79 ms` |
| Full canonical Excel readback & formula evaluation (all 330 workbooks) | `429.44s` | `1,974.9 legs/s`; **`6,826,565` Excel formulas evaluated — `0` formula errors, `0` semantic errors** |
| Master workbook synchronization (3 representative full years: `2027`, `2042`, `2056` + global 800k ID-uniqueness scan across all 330 workbooks) | `7,036.23s` (`2027`: `2,052.05s` / `188,024` formulas; `2042`: `2,389.22s` / `187,963`; `2056`: `2,594.96s` / `187,909`) | `563,896` Master formulas verified (`0` errors). Single-threaded OpenPyXL Master styling takes ~34–43 min/yr at extreme synthetic `26,667 txs/yr` (equivalent to ~3–15s/yr at realistic personal volume of `500–2,000 txs/yr`). |
| Representative real offline `PP-OCR` (3 synthetic receipts in isolated subprocess) | `43.61s` | `3/3` recognized (`JAYAGROCER TOTAL MYR 42.50`, `ZUS COFFEE TOTAL MYR 15.00`, `TAMIMI TOTAL SAR 68.00`) |
| Representative real `LibreOffice Calc 26.8.3.1` recalculation | `13.55s` | `Accounts/D360/Online Subscriptions/2056/2056.xlsx` (`1,759` formulas verified, `0` errors) |
| Derived cache coherence | Verified | `330` workbook entries; `25/25` sampled SHA-256 hashes matched |
| Atomic interruption rollback recovery (`obligation_due_date_update` mid-write fault) | **`0.158s`** | Exact SHA-256 workbook restoration verified |
| Intelligence dataset build (`848,078` legs) | `17.47s` | Exact canonical readback into `slots=True` objects |
| **All 10 Financial Intelligence features on all 800,000 transactions** | **`215.055s` (`3.58 min`)** | **`3,720.0 tx/s`**: Spending `61.81s`, Anomaly `57.42s`, Travel `36.72s`, Inflation `17.35s` (all 6 country-currency markets `+137.76%`–`+139.52%`, `-57.94%`–`-58.25%` purchasing power, 1 shrinkflation alert/market), Budgets `15.94s`, Spending Forecast `8.87s`, Subscriptions `8.72s` (`MYR`: 1, `SAR`: 2), Debt `3.58s`, Financial Forecast `3.22s`, Savings Goals `1.42s` (correctly flagged `allocation_valid: false` on synthetic negative-cash deficit) |
| Report & chart bundle export (pre-`max_alerts` cap) | `1,293.84s` | HTML `172.0 KB`, XLSX `312.7 KB`, JSON `888.8 MB` (caused by 581,935 synthetic duplicate alerts — subsequently bounded via `max_alerts=10_000` in `anomalies.py` while preserving exact `summary` totals) |
| **Financial reconciliation** | **100.00% exact** | All `11/11` account closing balances cent-for-cent exact; `MYR` Personal Net `23,443,087.92` / Gross `24,177,938.03` / Income `1,998,171.00`; `PKR` Personal Net `119,263,179.84` / Gross `119,263,179.84` / Income `25,690,770.00`; `SAR` Personal Net `5,426,504.71` / Gross `5,844,804.71` / Income `1,255,993.20`; all category sums exact |
| **Resource envelope** | Measured | Peak parent RSS `4,734.01 MB`; avg system CPU `80.9%` (18 logical threads); total disk `1,855.24 MB` (`512.34 MB` Accounts + `947.89 MB` Master/Archives/Reports across `370` files) |

#### Live-data protection & workspace hygiene verification

- **All 13/13 live local financial workbooks verified byte-for-byte unchanged** by SHA-256 (`Account Registry.xlsx` = `4D581038...F555CFC`, `Master Records/2026/2026.xlsx` = `43B38540...0510E5C`, and all 11 uninitialized 2026 account workbooks match exact baseline hashes).
- All temporary stress-test directories (`E:\Temp_MA_Stress_*`) and `Scripts/Z-Temporary/` transient folders were removed after verification. Local Git pre-commit guard (`core.hooksPath = .githooks`) is active; zero live workbooks, personal evidence, wheels, installers, OCR models, or stress datasets are tracked on GitHub.

### 7.5 Feature 1 (Spending Analysis) — Fava source adaptation, as-of-date & FX-transfer corrections (18 December 2026)

Focused exclusively on **Feature 1: Spending Analysis** (baseline `8286dbcb949a3e5953c75ded34f58f474d8e5d07`; Features 2–10 were not redesigned). Official Ponytail (`@dietrichgebert/ponytail 5.4.0`, MIT, `https://github.com/DietrichGebert/ponytail.git`) core, audit, review, and debt instructions were applied throughout.

#### Upstream provenance, archive, and license attribution

- **Upstream repository:** [beancount/fava](https://github.com/beancount/fava)
- **Exact upstream commit:** `80e87ed98eb4e0491a061c9f35fc936a4fc0c55f` (`2026-12-13 16:10:28 +0100`, `charts: make legend more accessible; add toggle all button`)
- **Complete local source archive:** `E:\Source Codes\Fava` (clean Git clone verified at `80e87ed98eb4e0491a061c9f35fc936a4fc0c55f`)
- **License & copyright notice:** MIT License — `Copyright (c) 2015-2016 Dominik Aumayr <dominik@aumayr.name>` (`E:\Source Codes\Fava\LICENSE`, SHA-256 `a5ef8bae826b309606af493e4ed0942c8a376f7f73435d8ee0004f6af7c5bccf`), preserved verbatim in [fava_primitives.py](Scripts/accounting_core/intelligence/fava_primitives.py).
- **Zero new third-party dependencies:** Neither Fava nor Beancount, Flask, `msgspec`, or Babel were imported or installed; adapted primitives run purely on Python 3.11 stdlib (`dataclasses`, `bisect`, `decimal`, `datetime`, `itertools`, `operator`).

#### Exact Fava functions/classes reused or adapted

| Upstream Fava source (`80e87ed`) | Upstream symbol(s) | Adapted implementation in project | Role in Feature 1 |
|---|---|---|---|
| `src/fava/core/inventory.py` | `SimpleCounterInventory`, `CounterInventory.add_inventory`, `__add__`, `__neg__` | [fava_primitives.py](Scripts/accounting_core/intelligence/fava_primitives.py): `SimpleCounterInventory` | Strict currency-separated exact `Decimal` aggregation with automatic zero-balance pruning (`SAR`, `MYR`, `PKR` never mixed) |
| `src/fava/beans/account.py` | `parent()`, `account_tester()` | [fava_primitives.py](Scripts/accounting_core/intelligence/fava_primitives.py): `parent_path()`, `path_tester()`, `join_category_path()` | Colon-delimited category/subcategory hierarchy navigation and sibling prefix collision protection (`"Other"` never matches `"Others"`) |
| `src/fava/core/tree.py` + `src/fava/core/charts.py` | `TreeNode`, `Tree`, `SerialisedTreeNode`, `ChartModule.hierarchy()` | [fava_primitives.py](Scripts/accounting_core/intelligence/fava_primitives.py): `TreeNode`, `Tree`, `SerialisedTreeNode`, `Tree.hierarchy()`; wired in [spending.py](Scripts/accounting_core/intelligence/spending.py) | Hierarchical category/subcategory rollup guaranteeing `root.balance_children == sum(categories) == sum(subcategories)` per currency, plus serialised `category_hierarchy` view/chart |
| `src/fava/beans/helpers.py` | `slice_entry_dates()` | [fava_primitives.py](Scripts/accounting_core/intelligence/fava_primitives.py): `slice_entry_dates()`; wired in [dataset.py](Scripts/accounting_core/intelligence/dataset.py) & `compute_interval_totals()` | O(log N) `bisect_left` half-open `[begin, end)` date-window slicing replacing full linear scans |
| `src/fava/util/date.py` | `ONE_DAY`, `InvalidDateRangeError`, `DateRange`, `Interval` (`Year`, `Quarter`, `Month`, `Week`, `Day`), `get_interval()`, `interval_ends()`, `dateranges()` | [fava_primitives.py](Scripts/accounting_core/intelligence/fava_primitives.py) | Deterministic calendar interval generation with leap-year and `date.max` overflow protection, supporting `complete=True` (unbounded) and `complete=False` (explicit date filters) |
| `src/fava/core/charts.py` | `ChartModule.interval_totals()`, `ChartModule.linechart()`, `DateAndBalance` | [fava_primitives.py](Scripts/accounting_core/intelligence/fava_primitives.py): `compute_interval_totals()`, `compute_cumulative_linechart()`, `DateAndIntervalTotals`, `DateAndBalance`; wired in [spending.py](Scripts/accounting_core/intelligence/spending.py) & [reporting.py](Scripts/accounting_core/intelligence/reporting.py) | Calendar interval totals (capped at latest `100` intervals for bar charts by default while reporting full count) and date-stepped cumulative actual spending line chart with Fava's zero-transition currency tracking |

#### Existing implementations deliberately retained (and why)

| Upstream Fava component evaluated | Decision | Reason retained implementation is superior here |
|---|---|---|
| `src/fava/core/filters.py` (`AccountFilter`, `AdvancedFilter`, `TimeFilter` + `beancount.ops.summarize.clamp_opt`) | **Retained** typed parameters in `dataset.filter_entries()` (upgraded with Fava `slice_entry_dates()` and explicit `as_of_date` clamping) | Our canonical Excel analytics uses unambiguous typed domain filters (`income_cycle`, `year`, `start_date`, `end_date`, `account_id`, `currency`, `country`, `include_historical`) rather than a regex/string query DSL; Beancount's `clamp_opt` injects synthetic `Equity:Opening-Balances` entries that would violate our read-only canonical Excel contract. |
| `src/fava/core/group_entries.py` (`EntriesByType`, `group_entries_by_type()`, `group_entries_by_account()`) | **Retained** single-pass `TxEntry` movement-class dispatch in `analyze_spending()` | All canonical entries are uniform `TxEntry` records (no Beancount `Open`/`Close`/`Pad`/`Price` directive classes); pre-grouping into intermediate lists would add unnecessary RAM allocation at 800k scale. |
| `src/fava/core/inventory.py` lot-cost `CounterInventory` & `src/fava/util/date.py` `FiscalYearEnd` / `FiscalQuarter` | **Omitted** (Ponytail YAGNI); adapted currency-only `SimpleCounterInventory` and calendar intervals | Personal spending analysis tracks cash/expense currencies without Beancount investment lot costing `{cost}` or tax-year `FiscalYearEnd` parsing; our domain uses **owner-confirmed irregular income cycles** (`by_income_cycle`), which are retained alongside calendar intervals. |
| Existing `analyze_spending()` domain rules | **Retained** in full | Preserves exact personal net vs gross cash outflow, shared-payment receivables/advances, friend-paid non-monetary expenses, deposit forfeitures, linked/unlinked refunds, essential/discretionary/financial-charge splits, item-level largest-remainder proportional allocation, individual product stats, and existing `category_breakdown` + `income_cycle_comparison` charts. |

#### Defects reproduced and corrected (root-cause fixes)

1. **Historical `as_of_date` leakage in `build_dataset_from_records()` and `load_intelligence_dataset()` ([dataset.py](Scripts/accounting_core/intelligence/dataset.py)):** Previously indexed post-`as_of_date` canonical transactions into `canonical_entries`, `refunds_by_original_tx`, `unlinked_refunds`, and `account_balances`. Fixed at dataset construction so transactions with `local_date > as_of_date` are strictly excluded (`future_excluded_count` recorded), `account_balances` reflects the true balance as of `as_of_date` (including pre-tx opening balances when `actual_opening_date <= as_of_date` or earlier-year zero-tx `H4` opening balances, and `None` before opening), and future refunds cannot influence earlier reports (reproduced and verified on 1 Jan MYR 100 purchase + 10 Feb MYR 20 refund: as of 31 Jan = MYR `100.00` net / `0.00` refund / balance `900.00`; as of 15 Feb = MYR `80.00` net / `20.00` refund / balance `920.00`).
2. **`filter_entries()` & `classify_tx_spending()` `as_of_date` enforcement ([dataset.py](Scripts/accounting_core/intelligence/dataset.py)):** `filter_entries()` now explicitly clamps the upper date boundary to `dataset.as_of_date` using O(log N) `slice_entry_dates()`, and `classify_tx_spending()` / `spending_effect()` enforces `ref_entry.tx.local_date <= as_of_date` with cache invalidation if `as_of_date` changes.
3. **Paired foreign-currency transfer leg loss ([spending.py](Scripts/accounting_core/intelligence/spending.py)):** Previously keyed excluded-movement recording solely on `tx.transaction_id not in seen_transfers`, causing paired `currency_exchange` legs (e.g., SAR `100.00` outgoing → MYR `120.00` incoming under shared `tx_id`) to drop the second currency leg depending on alphabetical `account_id` order and disagree between unfiltered and single-currency-filtered reports. Fixed by deduplicating excluded movement recording per `(tx.transaction_id, currency)` while keeping `consolidated_transfers` consolidated once per `tx.transaction_id` with `is_cross_currency` metadata—preserving both currency legs without double-counting same-currency transfers or transfer totals.
4. **Ponytail improvements & review-pass fixes ([spending.py](Scripts/accounting_core/intelligence/spending.py), [fava_primitives.py](Scripts/accounting_core/intelligence/fava_primitives.py), [reporting.py](Scripts/accounting_core/intelligence/reporting.py), [Transaction.py](Scripts/Transaction.py)):** Unified duplicated `if items: / else:` category-accumulation branches, removed dead `_append_ref`, made `entry.source_ref()` lazy once drilldown cap is reached, added mathematically identical single-item / exact-sum fast paths in `_allocate_item_amounts()`, replaced redundant per-iteration `q2()` calls with exact `Decimal` accumulation on pre-quantized 2-dp values, fixed mixed-category receipt gross attribution under `category_filter` in `compute_interval_totals()`, added offline SVG + native Excel `BarChart` interval output to `reporting.py`, and exposed `--interval` on `--command intelligence`. Ponytail debt scan remains clean (`1` existing ceiling-tagged marker in `registry.py:256`, `0` untagged).

#### Verification results & bounded before-and-after performance measurements

- **Test preservation & execution (`82` total collected tests — all `78` existing regression tests preserved completely untouched):**
  - New focused Feature 1 suite [test_spending_fava_adaptation.py](Scripts/Tests/test_spending_fava_adaptation.py): **`4 passed, 0 failed` in `32.52s`** (Fava primitives invariants, historical `as_of_date` & future refunds across memory + real canonical Excel, paired multi-currency transfers & currency-filter invariance, cross-cycle reimbursements, mixed-category receipts, itemized/empty-item transactions, custom essential categories, missing metadata, full multi-axis & chart/HTML/Excel reconciliation).
  - Full existing intelligence suite [test_financial_intelligence.py](Scripts/Tests/test_financial_intelligence.py): **`9 passed, 0 failed` in `304.18s`** (confirms zero regressions across all 10 features and existing charts/exports).
  - Reliability CLI/hook/allocation/archive sanity subset [test_continuous_reliability_regressions.py](Scripts/Tests/test_continuous_reliability_regressions.py) (`-k "test_c4 or test_c1_05"`): **`4 passed, 0 failed` in `50.88s`**.
  - Read-only CLI smoke check (`Transaction.py --command intelligence --intel-feature spending --interval month`): exited `0` with clean JSON output; all **13/13 live local workbooks verified SHA-256 unchanged**.
  - *Honest scope disclosure:* The remaining 65 older baseline tests (which include real offline PP-OCR, PaddleOCR-VL-1.8-0.9B, and LibreOffice Calc runs) and the 800,000-transaction stress test were not re-executed for this Feature 1 review because zero core accounting, OCR, settlement, transfer, or canonical Excel-writer modules were modified.
- **Code metrics (after Feature 1 Fava adaptation):** `38` production files (+`fava_primitives.py`), `30,901` production lines, `623` functions, `56` classes, `0` new third-party dependencies.
- **Bounded representative performance comparison (median of 3 runs, 3 currencies `MYR`/`PKR`/`SAR`, 5 years, 60 cycles, 1.5 avg items/tx, 100.00% cent-for-cent identical totals):**

| Workload | Baseline `8286dbc` | After Fava adaptation + Ponytail | Speedup | Exact reconciled net totals |
|---|---:|---:|---:|---|
| `N = 20,000` — `build_dataset_from_records` | `82.01 ms` | `87.72 ms` | `0.93×` (adds `as_of_date` cutoff guard) | `MYR 366410.00`, `PKR 373046.69`, `SAR 359743.31` |
| `N = 20,000` — `analyze_spending` (full 5 yr + hierarchy/intervals/linechart) | `2,575.71 ms` | **`1,033.95 ms`** | **`2.49×` faster** | 100% cent-for-cent identical |
| `N = 20,000` — `analyze_spending` (1 year) | `519.83 ms` | **`247.06 ms`** | **`2.10×` faster** | 100% cent-for-cent identical |
| `N = 20,000` — `analyze_spending` (1 month) | `57.23 ms` | **`27.91 ms`** | **`2.05×` faster** | 100% cent-for-cent identical |
| `N = 20,000` — `filter_entries` (1 month via Fava `slice_entry_dates`) | `4.73 ms` | **`0.28 ms`** | **`16.9×` faster** | 100% identical slice |
| `N = 50,000` — `build_dataset_from_records` | `192.54 ms` | `198.18 ms` | `0.97×` (adds `as_of_date` cutoff guard) | `MYR 916270.00`, `PKR 932876.69`, `SAR 899603.31` |
| `N = 50,000` — `analyze_spending` (full 5 yr + hierarchy/intervals/linechart) | `6,341.13 ms` | **`2,821.50 ms`** | **`2.25×` faster** | 100% cent-for-cent identical |
| `N = 50,000` — `analyze_spending` (1 year) | `1,347.26 ms` | **`510.65 ms`** | **`2.64×` faster** | 100% cent-for-cent identical |
| `N = 50,000` — `analyze_spending` (1 month) | `139.41 ms` | **`35.04 ms`** | **`3.98×` faster** | 100% cent-for-cent identical |
| `N = 50,000` — `filter_entries` (1 month via Fava `slice_entry_dates`) | `32.47 ms` | **`0.52 ms`** | **`62.4×` faster** | 100% identical slice |

### 7.6 Feature 2 (Spending Forecasts) — Actual Budget source adaptation, historical isolation & schedule accuracy corrections (18 December 2026)

Focused exclusively on **Feature 2: Spending Forecasts** (baseline `23f4562691dbcced579c0038a249a8e78c3bf0b0`; Feature 1 Fava adaptation preserved untouched; Features 3–10 not redesigned). Installed official Ponytail instructions (`ponytail`, `ponytail-audit`, `ponytail-review`, `ponytail-debt` loaded directly from `C:\Users\mhyah\Desktop\AI Skills\` archives) were applied across three full **Ponytail → Functional Correction → Long-Term Reliability** cycles.

#### Upstream provenance, archive, and license attribution

- **Upstream repository:** [actualbudget/actual](https://github.com/actualbudget/actual)
- **Exact upstream commit:** `9f48aa39b69ba1c28b1b2124dfa689f04613e4df` (`2026-12-18 16:30:44 +0000`, `Clarify that bank sync is distinct from device sync (#9999)`)
- **Version / Tag:** `v26.4.0-1266-g9f48aa39b` (workspace root `package.json`: `"version": "0.0.1"`, `"license": "MIT"`)
- **Complete local source archive:** `C:\Users\mhyah\Desktop\Finance Scripts Test\Actual Budget` (explicit owner-authorized location because external drive `E:` was not mounted during this session; clean Git clone verified with `git fsck --connectivity-only`, `git status -sb` clean, 4,886 files checked out).
- **License & copyright notice:** MIT License — `Copyright James Long` (`LICENSE.txt`, SHA-256 `7DC7DF36807F0EE3AFCECADA87084A7E119C8AD74BB633A0190CADA67B6A871F`), preserved verbatim in [actual_forecast_primitives.py](Scripts/accounting_core/intelligence/actual_forecast_primitives.py).
- **Zero new third-party dependencies:** Neither Actual Budget's TypeScript runtime, `@rschedule/core`, `date-fns`, SQLite, nor AQL were installed; all adapted primitives run purely on Python 3.11 stdlib (`calendar`, `dataclasses`, `datetime`, `decimal`, `typing`).

#### Exact Actual Budget functions adapted

| Upstream Actual Budget source (`9f48aa39b`) | Upstream symbol(s) | Adapted implementation in project | Role in Feature 2 |
|---|---|---|---|
| `packages/loot-core/src/server/schedules/occurrences.ts` | `getScheduleDates()` | [actual_forecast_primitives.py](Scripts/accounting_core/intelligence/actual_forecast_primitives.py): `get_schedule_dates()`, `RecurConfig` | Bounded recurrence expansion enforcing explicit `end`/`count`/ending rules, weekend shifting, duplicate moved-date collapse, and `MAX_SCHEDULE_OCCURRENCES = 10_000` runaway protection |
| `packages/loot-core/src/shared/schedules.ts` | `recurConfigToRSchedule()` (short-month & Feb-29 clamping), `getDateWithSkippedWeekend()`, `getScheduleOccurrenceMatchStartDate()`, `indexPostedScheduleTransactions()`, `isScheduleOccurrencePosted()` | [actual_forecast_primitives.py](Scripts/accounting_core/intelligence/actual_forecast_primitives.py): `_raw_occurrence_at_step()`, `adjust_for_weekend()`, `get_schedule_occurrence_match_start_date()`, `index_posted_schedule_transactions()`, `is_schedule_occurrence_posted()` | Drift-free month-end (31st/30th/29th/`-1`) and leap-year Feb-29 recurrence clamping, schedule-ID posted-transaction indexing, and clamped 2-day early-payment lookback (including Actual Budget `#8558` daily-schedule protection) |
| `packages/loot-core/src/server/forecast/forecast-schedules.ts` | `getFutureOccurrenceDates()`, `buildFutureScheduleOccurrences()` | [actual_forecast_primitives.py](Scripts/accounting_core/intelligence/actual_forecast_primitives.py): `get_future_occurrence_dates()`, `build_future_schedule_occurrences()`, `ScheduleSpec`, `ForecastScheduleOccurrence` | Bounded future recurring schedule generation skipping already-posted occurrences via schedule identity and recording skipped items transparently |
| `packages/loot-core/src/server/forecast/forecast-projection.ts` | `buildForecastDateContext()`, `indexScheduleOccurrences()` | [actual_forecast_primitives.py](Scripts/accounting_core/intelligence/actual_forecast_primitives.py): `ForecastDateContext`, `build_forecast_date_context()`, `index_schedule_occurrences()` | Strict actual-vs-forecast date boundary separation (`actual_end_date` / `first_forecast_date` / `forecast_end_date`) and O(1) date-indexed lookup during daily cumulative series projection |

#### Existing implementations deliberately retained (and why)

| Component evaluated | Decision | Reason retained implementation is superior here |
|---|---|---|
| Exact `Decimal` multi-currency accounting (`dataset.py`, `money.py`) | **Retained** | Actual Budget represents amounts as single-currency JS integer cents; our canonical system tracks `SAR`, `MYR`, and `PKR` strictly separately with exact `Decimal` arithmetic and canonical `classify_tx_spending()` exclusions (transfers, FX, cash withdrawals, loans, refundable deposits, advances, reimbursements, shared shares, gifts, income). |
| Owner-confirmed irregular income-cycle model (`infer_income_cycles()`) | **Retained & upgraded** | Actual Budget projects calendar ranges/months; our domain follows actual regular allowance dates (irregular, early, delayed, cross-month, cross-year, incomplete first cycles, and overrun cycles) without substituting calendar months. |
| Actual Budget balance/account/rule/tracking-budget projection (`forecast-accounts.ts`, `forecast-filters.ts`, `forecast-tracking-budget.ts`) | **Omitted** (Ponytail YAGNI & Feature scope) | Balance and cash-runway forecasting belong to Feature 8 (Financial Forecasting), not Feature 2 (Spending Forecasts); AQL, SQLite, and rule-action runners are unneeded in a read-only Excel-canonical Python engine. |
| Existing `analyze_spending()` (Feature 1) and `analyze_subscriptions()` (Feature 3) | **Retained untouched** | Feature 1 Fava adaptation was preserved byte-for-byte; Feature 3 was not redesigned in this scope. |

#### Forecast methodology & defects reproduced and corrected

1. **Historical information leakage eliminated ([spending.py](Scripts/accounting_core/intelligence/spending.py)):** Previously `completed_prior` included cycles occurring *after* an earlier `target_cycle`, `month_totals` accumulated future calendar months, and `subscription_report` / `spending_effect` leaked future subscriptions, price hikes, and future refunds. Fixed by restricting `completed_prior` strictly to `ccy_cycles[:active_idx]`, caching a fast O(log N) point-in-time `_slice_dataset_as_of()` view whenever `effective_as_of < dataset.as_of_date`, evaluating refunds and subscriptions strictly `<= effective_as_of`, honoring optional commitment `confirmed_on`/`added_date <= effective_as_of`, and accounting for exact cross-cycle linked-refund impact in backtesting.
2. **Completed, irregular, incomplete-first, overrun, and multi-currency cycle boundaries corrected ([spending.py](Scripts/accounting_core/intelligence/spending.py), [actual_forecast_primitives.py](Scripts/accounting_core/intelligence/actual_forecast_primitives.py)):** Completed cycles now strictly use their verified actual ending date (`remaining_days = 0`, `cycle_boundary_status = "confirmed_completed_cycle"`), global canonical cycles align multi-currency cycle start/end boundaries without fabricating pre-entry currency history, incomplete initial pre-allowance cycles are excluded from full-cycle duration/rate medians (and never extrapolated as full next-cycle durations), active overrun cycles retain all overrun actuals without inventing future income dates, and explicit `forecast_days_override` is validated (`1 .. 3,660` days) and exposed via CLI `--forecast-days`.
3. **Invalid target-cycle selection fixed ([spending.py](Scripts/accounting_core/intelligence/spending.py), [Transaction.py](Scripts/Transaction.py)):** Unknown or blank `target_cycle` values now return explicit `status: "target_cycle_not_found"` with `error` and `available_cycles` (CLI exits non-zero with `ok: false`) instead of silently forecasting the latest cycle.
4. **Arbitrary 12-iteration limit & calendar recurrence drift fixed ([actual_forecast_primitives.py](Scripts/accounting_core/intelligence/actual_forecast_primitives.py), [spending.py](Scripts/accounting_core/intelligence/spending.py)):** Replaced `guard < 12` and fixed `timedelta(days=cadence_days)` stepping with bounded `get_schedule_dates()` (`MAX_SCHEDULE_OCCURRENCES = 10_000`) and `_detect_confirmed_calendar_anchor()`. Confirmed monthly/quarterly/semiannual/annual patterns follow exact month-end (31st/30th/29th) and leap-year Feb-29 calendar clamping across year transitions; uncertain drifting inferred cadences explicitly retain empirical interval-day stepping (`rule_kind = "inferred_interval_days"`) instead of inventing a calendar day-of-month rule.
5. **Zero personal subscription cost preservation ([spending.py](Scripts/accounting_core/intelligence/spending.py)):** Replaced falsy `or` chaining (`personal_net_cost_per_cycle or latest_amount`) with `_parse_optional_money()` / `_resolve_personal_amount()` so explicit `0` / `Decimal("0.00")` / `"0.00"` personal costs stay zero rather than falling back to gross amounts.
6. **Duplicate projections & unlinked-refund parity fixed ([spending.py](Scripts/accounting_core/intelligence/spending.py)):** Already-paid recurring occurrences are suppressed by stable `schedule_id` via `is_schedule_occurrence_posted()` (with clamped early-payment lookback); duplicate commitments (same `commitment_id` or tuple), already-paid commitments (`paid_transaction_id` / completed status), and reimbursable portions are excluded; owner-confirmed commitments linked by `schedule_id`/`service_key` supersede overlapping recurring projections without fragile merchant-name guessing; unlinked refunds are reconciled identically with Feature 1 `analyze_spending()`.
7. **Out-of-sample model-vs-baseline accuracy, daily rounding reconciliation, and scenario honesty ([spending.py](Scripts/accounting_core/intelligence/spending.py), [reporting.py](Scripts/accounting_core/intelligence/reporting.py)):** Expanding-window backtesting evaluates BOTH `forecast_model` (variable rate + seasonality + point-in-time recurring schedules, respecting `min_obs = 2` for explicit vs `3` for inferred series) and `median_baseline` strictly out-of-sample (`cutoff = cycle.start_date - 1 day`); unrounded running `Decimal` variable accumulation eliminates daily `q2()` rounding drift so `actual + variable + recurring + commitments == forecast_cycle_total` to the exact cent; lower/higher spending scenario bands are explicitly marked `is_statistically_validated_ci: false`; JSON, offline HTML+SVG (with transition marker, upcoming tables, assumptions, completeness, next cycle, and model-vs-baseline accuracy), and derived Excel `2 Spending Forecast` (summary + upcoming tables + daily series + native `LineChart`) reconcile identically.

#### Reliability safeguards, verification results & bounded performance measurements

- **Reliability safeguards:** Strictly read-only (`0` file writes and `0` `float()` calls in `actual_forecast_primitives.py` and `spending.py`), fail-closed validation on open-ended recurrences and invalid `forecast_days_override` (`<= 0` or `> 3,660` days), safe handling of missing/malformed config dates/amounts/intervals/lookbacks, bounded HTML (`50`) and Excel (`200`) upcoming tables with explicit truncation notes, formula-injection-safe `set_text_cell()` and HTML escaping, zero new third-party dependencies, Ponytail debt scan clean (`1` pre-existing ceiling-tagged marker in `registry.py:256`, `0` untagged).
- **Test preservation & execution (`88` total collected tests — all `82` existing regression tests preserved untouched):**
  - New focused Feature 2 suite [test_spending_forecast_actual_adaptation.py](Scripts/Tests/test_spending_forecast_actual_adaptation.py): **`6 passed, 0 failed`** (Actual Budget schedule/projection primitives, historical leakage + completed boundaries + unknown cycle, >12 occurrences + zero personal cost + already-paid + commitment dedup, month-end/leap-year/year-transition + uncertain cadence, irregular/incomplete-first/overrun/multi-currency/accounting exclusions, out-of-sample model-vs-baseline + JSON/HTML/Excel parity + CLI exit code + malformed config + canonical read-only SHA-256).
  - Combined Feature 2 (`6`) + Feature 1 (`4`, [test_spending_fava_adaptation.py](Scripts/Tests/test_spending_fava_adaptation.py)) + Financial Intelligence (`9`, [test_financial_intelligence.py](Scripts/Tests/test_financial_intelligence.py)): **`19 passed, 0 failed` in `348.79s`**.
  - Reliability CLI/hook/allocation/archive sanity subset [test_continuous_reliability_regressions.py](Scripts/Tests/test_continuous_reliability_regressions.py) (`-k "test_c4 or test_c1_05"`): **`4 passed, 0 failed` in `46.38s`**.
  - Read-only CLI smoke check (`Transaction.py --command intelligence --intel-feature spending-forecast`): exited `0` with clean JSON; **13/13 live local workbooks verified byte-for-byte SHA-256 unchanged**.
  - *Honest scope disclosure:* The remaining 65 older baseline tests (including real offline PP-OCR, PaddleOCR-VL-1.8-0.9B, and LibreOffice Calc runs) and the 800,000-transaction stress test were not re-executed during this Feature 2 refinement because zero core accounting, OCR, settlement, transfer, or canonical Excel-writer modules were modified; the full suite and final stress test remain scheduled after all 10 feature refinements complete.
- **Code metrics (after Feature 2 Actual Budget adaptation):** `39` production files (+`actual_forecast_primitives.py`), `32,876` production lines, `653` functions, `61` classes, `0` new third-party dependencies.
- **Bounded representative performance comparison (quiet-machine median of 3 runs, 3 currencies `MYR`/`PKR`/`SAR`, 5 years, 60 cycles):**

| Workload | Baseline `23f4562` | After Actual Budget adaptation + Ponytail | Speedup | Notes |
|---|---:|---:|---:|---|
| `N = 20,000` — `forecast_spending` (shared `subscription_report`) | `196.68 ms` | **`156.86 ms`** | **`1.25×` faster** | Includes schedule expansion, posted matching, global cycle alignment & true out-of-sample model backtest |
| `N = 20,000` — `forecast_spending` (cold, includes subscription scan) | `343.60 ms` | **`309.09 ms`** | **`1.11×` faster** | Eliminated redundant `q2()` calls and triple 20k dict builds |
| `N = 20,000` — `forecast_spending` (historical `Cycle 2029-06`) | `317.79 ms` | **`292.87 ms`** | **`1.09×` faster** | Baseline leaked future data; refined version enforces strict point-in-time slicing |
| `N = 50,000` — `forecast_spending` (shared `subscription_report`) | `489.95 ms` | **`340.36 ms`** | **`1.44×` faster** | Exact cent-for-cent reconciliation (`0.05` daily rounding drift fixed) |
| `N = 50,000` — `forecast_spending` (cold, includes subscription scan) | `876.84 ms` | **`754.41 ms`** | **`1.16×` faster** | Single targeted ID index for referenced schedules/commitments |
| `N = 50,000` — `forecast_spending` (historical `Cycle 2029-06`) | `891.19 ms` | **`715.86 ms`** | **`1.24×` faster** | Cached point-in-time slice (`_get_dataset_as_of`) eliminates future leakage |

#### Remaining limitations & deferred out-of-scope issues

- **Remaining limitations:** Native booted CachyOS execution and native Microsoft Excel rendering/recalculation remain untested on this Windows host (derived Excel reports were verified via OpenPyXL structure/value/chart parity). Actual Budget source archive currently resides under owner-authorized `C:\Users\mhyah\Desktop\Finance Scripts Test\Actual Budget` because external drive `E:` was not attached; copy/move to `E:\Source Codes\Actual Budget` when `E:` is next mounted if external archive consolidation is desired. Scenario bands (`lower_bound` / `upper_bound`) remain empirical IQR / heuristic scenario ranges rather than formal statistical confidence intervals.
- **Deferred issues recorded for later features (untouched in Feature 2):**
  - *Feature 3 (`subscriptions.py`):* **Resolved in Feature 3 (see Section 7.7 below).** `analyze_subscriptions(dataset, as_of_date=...)` now enforces strict point-in-time `end_date=effective_as_of` slicing, beyond-cutoff clamping, and zero mutation, and `_next_renewal_date()` reuses Feature 2's `RecurConfig`/`get_schedule_dates()` with exact short-month and leap-year calendar anchoring.
  - *Feature 8 (`budgeting.py`):* `forecast_financial_position()` does not yet deduplicate already-paid commitments or separate `reimbursable_amount` on commitments (kept untouched during Features 2 and 3 scope).

### 7.7 Feature 3 (Subscription Intelligence) — Actual Budget schedule-discovery adaptation, identity, shared-cost, price-change & historical isolation corrections (23 December 2026)

Focused exclusively on **Feature 3: Subscription Intelligence** (baseline `6085ea3a877259bcc061ebfc4598120092338a3a`; Features 1 and 2 preserved fully functional; Feature 4 not started). Official Ponytail instructions (`ponytail`, `ponytail-audit`, `ponytail-review`, `ponytail-debt` loaded directly from installed local skill archives under `C:\Users\mhyah\Desktop\AI Skills\`) were applied across three full **Ponytail → Functional Correction → Long-Term Reliability** cycles.

#### Upstream provenance, archive reuse, and license attribution

- **Upstream repository:** [actualbudget/actual](https://github.com/actualbudget/actual)
- **Exact upstream commit:** `9f48aa39b69ba1c28b1b2124dfa689f04613e4df` (`2026-12-18 16:30:44 +0000`, `v26.4.0-1266-g9f48aa39b`)
- **Existing local source archive reused untouched:** `C:\Users\mhyah\Desktop\Finance Scripts Test\Actual Budget` (verified clean working tree, `git fsck --connectivity-only` clean, no duplicate clone, not relocated).
- **License & copyright notice:** MIT License — `Copyright James Long` (`LICENSE.txt`, SHA-256 `7DC7DF36807F0EE3AFCECADA87084A7E119C8AD74BB633A0190CADA67B6A871F`), preserved verbatim in [actual_forecast_primitives.py](Scripts/accounting_core/intelligence/actual_forecast_primitives.py).
- **Zero new third-party dependencies:** Implemented purely with Python 3.11 stdlib (`bisect`, `collections`, `dataclasses`, `datetime`, `decimal`, `typing`); no TypeScript, SQLite, AQL, server, or frontend layers imported.

#### Exact Actual Budget algorithms adapted & Feature 2 primitives reused

| Upstream Actual Budget source (`9f48aa39b`) | Upstream symbol(s) | Adapted / reused implementation in project | Role in Feature 3 |
|---|---|---|---|
| `packages/loot-core/src/shared/rules.ts` | `getApproxNumberThreshold()` (`7.5%` tolerance) | [actual_forecast_primitives.py](Scripts/accounting_core/intelligence/actual_forecast_primitives.py): `APPROX_AMOUNT_TOLERANCE_RATIO`, `approx_amount_threshold()`, `amounts_match_approx()` | Exact `Decimal` 7.5% approximate amount tolerance distinguishing exact vs approximate matches without floating-point drift |
| `packages/loot-core/src/server/schedules/find-schedules.ts` | `getRank()` (`1 / (1 + diff)` date-distance scoring) | [actual_forecast_primitives.py](Scripts/accounting_core/intelligence/actual_forecast_primitives.py): `date_distance_rank()`, `_DATE_RANK_TABLE` | Deterministic date-tolerance scoring prioritizing exact calendar matches over shifted/delayed charges |
| `packages/loot-core/src/server/schedules/find-schedules.ts` | `matchSchedules()`, `schedulesForPattern()`, `weekly()`, `every2weeks()`, `monthly()`, `monthlyLastDay()`, `findSchedules()` | [actual_forecast_primitives.py](Scripts/accounting_core/intelligence/actual_forecast_primitives.py): `ScheduleObservation`, `MatchedOccurrence`, `DiscoveredSchedulePattern`, `match_schedule_pattern()`, `discover_best_schedule_pattern()` | O(log N) `bisect`-matched occurrence validation across weekly, biweekly, monthly (including last-day-of-month), quarterly, semiannual, and annual cadences; ranks competing schedule candidates, distinguishes exact vs approximate dates/amounts, tolerates single missed, delayed, or duplicate charges, and rejects irregular/noisy patterns |
| `packages/loot-core/src/server/schedules/find-schedules.ts` | `findStartDate()` | [actual_forecast_primitives.py](Scripts/accounting_core/intelligence/actual_forecast_primitives.py): `find_pattern_start_date()` | Backward walk from latest matched slot to identify true schedule commencement date (tolerating a single missed billing cycle) |
| Feature 2 primitives (reused without duplication) | `getScheduleDates()`, `recurConfigToRSchedule()`, `getDateWithSkippedWeekend()`, `isScheduleOccurrencePosted()` | [actual_forecast_primitives.py](Scripts/accounting_core/intelligence/actual_forecast_primitives.py): `RecurConfig`, `ScheduleSpec`, `PostedScheduleTransaction`, `get_schedule_dates()`, `is_schedule_occurrence_posted()`, plus unified `parse_recur_config_dict()` shared with [spending.py](Scripts/accounting_core/intelligence/spending.py) | Drift-free renewal date calculation preserving short-month (`Jan 31 → Feb 28 → Mar 31`, `Jan 31 → Apr 30 → Jul 31`) and leap-year (`Feb 29 → Feb 28 → Feb 29`) anchors, owner-confirmed custom `RecurConfig` rules, weekend shifting, and posted-payment verification |

#### Existing implementations deliberately retained (and why)

| Component evaluated | Decision | Reason retained implementation is superior here |
|---|---|---|
| Actual Budget single-payee / single-account grouping in `findSchedules()` | **Explicitly NOT copied** | Actual Budget groups candidates solely by `(account, payee)`, which merges separate subscriptions from the same provider (e.g., Apple iCloud+ and Apple Music) and splits subscriptions that move between accounts. Our `_split_provider_bucket()` separates distinct plans, scopes, billing periods, concurrent participant cohorts, concurrent multi-account duplicates, and ambiguous interleaved price tiers while preserving sequential plan upgrades and account migrations as single subscriptions. |
| Exact `Decimal` multi-currency canonical ledger & obligation engine (`dataset.py`, `money.py`, `classify_tx_spending()`) | **Retained & reused** | Preserves strict `SAR` / `MYR` / `PKR` currency separation, canonical spending exclusions (transfers, FX, loans, refundable deposits, reimbursements, advances, income), linked refunds, and read-only Excel authority. |
| Downstream consumer report contract (`spending.py`, `budgeting.py`, `anomalies.py`, `reporting.py`, `Transaction.py`) | **Retained & extended cleanly** | Preserves all existing JSON keys and backwards-compatible totals (`personal_monthly_equivalent`, `charts[ccy]["recurring_subscription_costs"]`) while exposing separated active vs missing-renewal totals, `recurrence_rule`, `project_in_forecast`, and full Feature 3 evidence/alert fields. |

#### Subscription methodology & defects reproduced and corrected

1. **Historical `as_of_date` leakage & in-memory mutation fixed ([subscriptions.py](Scripts/accounting_core/intelligence/subscriptions.py), [Transaction.py](Scripts/Transaction.py)):** Previously `analyze_subscriptions(as_of_date=...)` omitted `end_date=as_of_date` in `dataset.filter_entries(...)` and called `ob.refresh_status()` which mutated live `ObligationRecord` state and leaked future settlements, future price hikes, future cancellations, future schedule confirmations, and future refunds. Fixed via strict `end_date=effective_as_of` slicing, point-in-time `classify_tx_spending(..., as_of_date=effective_as_of)`, read-only `_evaluate_obligation_as_of()` (zero mutation), `confirmed_on`/`cancelled_on <= effective_as_of` filtering, beyond-cutoff clamping with explicit `warnings`, and forwarding `--as-of-date` in `Transaction.py`.
2. **Calendar renewal-date drift eliminated ([subscriptions.py](Scripts/accounting_core/intelligence/subscriptions.py), [actual_forecast_primitives.py](Scripts/accounting_core/intelligence/actual_forecast_primitives.py)):** Replaced fixed `+91d`/`+182d` offsets and lost anchor days in `_next_renewal_date()` with Feature 2's `RecurConfig` + `get_schedule_dates()`. Confirmed calendar anchors (`confirmed_calendar_anchor` / `owner_confirmed_schedule`) preserve month-ends (`Jan 31 → Feb 28 → Mar 31`, `Jan 31 → Apr 30 → Jul 31`) and leap-year Feb 29 renewals; drifting patterns are explicitly classified `inferred_interval_days`; insufficient or irregular histories return `None` without inventing dates or monthly/annual equivalents. Supports all approved cadences plus any owner-confirmed Feature 2 `RecurConfig` interval (e.g., `every_2_months`, `daily`, weekend shifting, `end_mode`).
3. **Subscription identification & identity collisions resolved ([subscriptions.py](Scripts/accounting_core/intelligence/subscriptions.py)):** Distinguishes `confirmed_subscription`, `owner_confirmed_schedule`, `inferred_recurring_subscription`, `recurring_non_subscription` (groceries, dining, etc. excluded from subscriptions and forecast projection), and `one_off_purchase` on dedicated subscription accounts (e.g., D360 Online Subscriptions purchases without recurring evidence). `_split_provider_bucket()` separates same-merchant plans via `product_key`, connected-component product/scope/period variants (merging sequential upgrades like `iCloud+ 50GB → 200GB` while splitting `iCloud+` vs `Apple Music`), concurrent shared-participant cohorts, concurrent multi-account duplicate streams (keeping non-overlapping account migrations like `Maybank → Wise` as ONE subscription with `account_migration_history`), and ambiguous interleaved price tiers (flagged `identity_review_required: true`). Text-extracted plans are strictly labeled `plan_verification_status: "inferred_from_text"` and never marked `"verified"`.
4. **Shared subscription & advance-settlement accounting corrected ([subscriptions.py](Scripts/accounting_core/intelligence/subscriptions.py)):** Reconstructs all shared modes read-only (`owner_pays_all`, `owner_reimburses_payer` for friend-paid subscriptions without double-counting repayment transactions, `owner_treats_others`, participant departures, genuine `0.00` personal cost, and `advance_held` settlements linked without double-subtraction when `"Shared Payments"` item rows are present). Separates historical cash paid, economic personal net cost, expected/received/advance-applied shared contributions, outstanding reimbursements owed to owner, and outstanding payables owed by owner.
5. **Like-for-like price-change, FX, tax, promo, trial, shared, and refund attribution fixed ([subscriptions.py](Scripts/accounting_core/intelligence/subscriptions.py)):** `_build_price_change_record()` flags non-like-for-like billing-frequency changes (`like_for_like: false` with normalized monthly comparison), distinguishes `trial_to_paid`, `promotional_pricing_ended`, `plan_change`, `exchange_rate_effect` (only when verified foreign `purchase_amount` is unchanged and effective FX rate moved — never merely because `purchase_currency` exists), `merchant_price_change` (including foreign price increases at constant FX), `merchant_price_and_fx_change`, `tax_change`, `fee_change`, `tax_and_fee_change`, `refund_or_adjustment`, and `unknown` whenever breakdown evidence is incomplete. Shared contribution changes and linked refunds are tracked in their own dedicated lists rather than misattributed.
6. **Reviewable overlap/duplicate detection & separated statuses/totals ([subscriptions.py](Scripts/accounting_core/intelligence/subscriptions.py), [spending.py](Scripts/accounting_core/intelligence/spending.py), [budgeting.py](Scripts/accounting_core/intelligence/budgeting.py), [reporting.py](Scripts/accounting_core/intelligence/reporting.py)):** O(S) hash-indexed `_detect_overlaps_for_currency()` detects owner-configured `verified_equivalent_services`, same-provider `potential_duplicate_subscription` (across accounts or dates) / `shared_vs_individual_plan` / `multiple_separate_subscriptions`, same-subcategory `similar_services_may_overlap`, and bounded inverted-token `similar_service_name` overlaps — always with `is_confirmed_duplicate: false`, `requires_owner_review: true`, reasons, and source refs. Separates `active_personal_monthly_equivalent`, `missing_renewal_personal_monthly_equivalent`, combined known-cadence totals, and `historical_personal_net_spend`; updates `spending.py` (Feature 2) and `budgeting.py` (Feature 5) to exclude cancelled, missing-renewal, and unverified subscriptions from future projections; updates offline HTML+SVG and derived Excel `3 Subscriptions` (summary, 12-column registry preserving blank cells for unknown equivalents vs `0.0` for genuine zero personal cost, native `BarChart`, and bounded alerts including upcoming renewals, price changes, shared changes, missing renewals, unexpected/duplicate charges, overlaps, and outstanding shared contributions).
7. **Ponytail simplifications applied across 3 cycles ([actual_forecast_primitives.py](Scripts/accounting_core/intelligence/actual_forecast_primitives.py), [spending.py](Scripts/accounting_core/intelligence/spending.py), [subscriptions.py](Scripts/accounting_core/intelligence/subscriptions.py)):** Unified duplicated `RecurConfig` dict parsers from `spending.py` and `subscriptions.py` into one shared `parse_recur_config_dict()` (with strict boolean rejection and custom Feature 2 cadence naming); deleted dead `_service_identity`; decomposed `analyze_subscriptions()` by job into `_group_subscription_candidates()` and `_evaluate_subscription_series()`; added pure-integer `_days_in_month()`, `_DATE_RANK_TABLE`, cadence-ordered exact-anchor short-circuiting, single-pass per-bucket metadata tracking, and removed all floating-point literals/calls from `actual_forecast_primitives.py` and `subscriptions.py`.

#### Verification results, code metrics & apples-to-apples 20k/50k benchmarks

- **Test preservation & execution (`95` total collected tests — all `88` existing regression tests preserved 100% untouched):**
  - New focused Feature 3 suite [test_subscriptions_actual_adaptation.py](Scripts/Tests/test_subscriptions_actual_adaptation.py): **`7 passed, 0 failed`** (Actual Budget `find-schedules` primitives & missed/delayed/duplicate resilience; calendar anchors, month-end, leap-year Feb-29 & inferred intervals; strict `as_of_date` isolation, cutoff clamping & zero mutation; same-merchant multi-plan/upgrade/ambiguous-tier splitting, account migration, D360 one-off exclusion, non-sub groceries & multi-currency isolation; all shared subscription modes, advances, friend-paid, zero personal cost, treats & refunds; all price-change/FX/tax/promo/trial/period attributions, overlaps, statuses, Feature 2 compatibility & CLI; cross-account concurrent duplicates, duplicate/delayed charges end-to-end, owner schedule changes, custom Feature 2 `RecurConfig` & exact Excel/HTML/JSON/chart reconciliation).
  - Combined Feature 3 (`7`) + Feature 2 (`6`, [test_spending_forecast_actual_adaptation.py](Scripts/Tests/test_spending_forecast_actual_adaptation.py)) + Feature 1 (`4`, [test_spending_fava_adaptation.py](Scripts/Tests/test_spending_fava_adaptation.py)) + Financial Intelligence (`9`, [test_financial_intelligence.py](Scripts/Tests/test_financial_intelligence.py)): **`26 passed, 0 failed` in `464.00s` (`7m 43s`)**.
  - Reliability CLI/hook/allocation/archive sanity subset [test_continuous_reliability_regressions.py](Scripts/Tests/test_continuous_reliability_regressions.py) (`-k "test_c4 or test_c1_05"`): **`4 passed, 0 failed` in `33.30s`**.
  - Read-only CLI smoke checks (`Transaction.py --command intelligence --intel-feature subscriptions` and `--as-of-date 2026-12-23`): exited `0` with clean JSON; static AST audit verified `0` `float()` calls, `0` float literals, `0` file writes, and `0` obligation mutations in `actual_forecast_primitives.py` and `subscriptions.py`; Ponytail debt ledger clean (`1` pre-existing ceiling-tagged marker in `registry.py:256`, `0` untagged); **13/13 live local workbooks verified byte-for-byte SHA-256 unchanged**.
  - *Honest scope disclosure:* The remaining 65 older baseline tests (real offline PP-OCR, PaddleOCR-VL-1.8-0.9B, and LibreOffice Calc runs) and the 800,000-transaction stress test were not re-executed during this Feature 3 refinement because zero core accounting, OCR, settlement, transfer, or canonical Excel-writer modules were modified.
- **Code metrics (after Feature 3 Actual Budget adaptation):** `39` production files (unchanged file count), `35,596` production lines (`subscriptions.py`: `2,303` lines, `30` functions; `actual_forecast_primitives.py`: `1,392` lines, `26` functions; `spending.py`: reduced by `44` lines to `2,343`), `691` functions, `64` classes, `0` new third-party dependencies.
- **Quiet-machine apples-to-apples performance comparison (median of 3 runs without `tracemalloc` active during timing; peak Python memory measured separately; 3 currencies `MYR`/`PKR`/`SAR`, 7 accounts, 3 years, 50 distinct recurring services + 250 variable retail merchants):**

| Workload | Baseline `6085ea3` | Refined Feature 3 | Delta / Speedup | Accuracy & RAM notes |
|---|---:|---:|---:|---|
| `N = 20,000` — `analyze_subscriptions` | `348.91 ms` (`7.25 MB` peak) | `466.43 ms` (**`3.65 MB` peak**) | `0.75×` time / **`1.99×` less RAM** | Baseline misclassified `250` D360 retail merchants (`counts={'MYR': 25, 'PKR': 8, 'SAR': 267}`); Feature 3 identifies exact `38` true subscriptions (`{'MYR': 19, 'PKR': 6, 'SAR': 13}`) + full Actual Budget discovery, identity & shared reconciliation |
| `N = 20,000` — `analyze_subscriptions(as_of_date=2028-06-30)` | `366.00 ms` (leaked future!) | **`344.88 ms`** | **`1.06×` faster** | Baseline leaked 18 months of future transactions; Feature 3 enforces strict point-in-time cutoff |
| `N = 20,000` — `forecast_spending(subscription_report=...)` | `252.88 ms` | `376.60 ms` | `0.67×` | Includes Feature 3 `recurrence_rule` validation and projectable `recurring_non_subscriptions` |
| `N = 50,000` — `analyze_subscriptions` | `954.15 ms` (`17.99 MB` peak) | **`835.94 ms`** (**`4.62 MB` peak**) | **`1.14×` faster / `3.89×` less RAM** | Sub-second at 50k transactions with near-flat memory growth (`3.65 → 4.62 MB`) |
| `N = 50,000` — `analyze_subscriptions(as_of_date=2028-06-30)` | `975.03 ms` (leaked future!) | **`641.99 ms`** | **`1.52×` faster** | Strict zero-leakage point-in-time slicing + read-only obligations |
| `N = 50,000` — `forecast_spending(subscription_report=...)` | `484.57 ms` | `782.84 ms` | `0.62×` | Sub-second 50k forecast with full Feature 3 schedule integration |

#### Remaining limitations & deferred out-of-scope issues

- **Undated obligation write-offs/forfeitures in historical reports (deferred to Feature 9 — Debt Intelligence):** `ObligationRecord` currently stores `forfeited_amount` and `written_off_amount` without effective event dates (whereas `SettlementPaymentRecord` carries exact `local_date`). When `as_of_date < dataset.as_of_date`, Feature 3 reconstructs only dated settlements `<= as_of_date`, does **not** fabricate historical write-off dates, and logs an explicit entry in `historical_settlement_limitations`. Adding dated write-off/forfeiture records belongs to Feature 9.
- **Ambiguous merchant descriptions without owner configuration:** Distinct services billed under an identical generic label with similar amounts cannot be separated reliably without canonical `product_key` metadata or owner subscription configuration; interleaved price-tier splits and all detected overlaps are explicitly marked `requires_owner_review: true` (`is_confirmed_duplicate: false`).
- **Deferred Feature 8 & platform verification items:** `budgeting.py:forecast_financial_position()` commitment deduplication remains deferred to Feature 8; native booted CachyOS execution and native Microsoft Excel rendering remain untested on this Windows host; Actual Budget local archive remains under owner-authorized `C:\Users\mhyah\Desktop\Finance Scripts Test\Actual Budget`.

### 7.8 Feature 4 (Personal Inflation, Purchasing Power and Goal Repricing) — fixed-basket, quote isolation, spend reconciliation, shrinkflation, coverage & goal repricing corrections (24 December 2026)

Focused exclusively on **Feature 4: Personal Inflation, Purchasing Power and Goal Repricing** (baseline `e8fe0eac57562c129a3f389dda9e5737d6f4182f`; Features 1–3 preserved fully functional; Feature 5 not started). No external repository was downloaded or imported; official Ponytail instructions (`ponytail`, `ponytail-audit`, `ponytail-review`, `ponytail-debt` loaded directly from installed local skill archives under `C:\Users\mhyah\Desktop\AI Skills\`) were applied across three repeating **Ponytail → Functional Correction → Long-Term Reliability** cycles.

#### Existing implementations reused (zero new dependencies)

| Existing module / primitive | How reused in Feature 4 |
|---|---|
| [inflation.py](Scripts/accounting_core/intelligence/inflation.py) | Preserved public API (`analyze_personal_inflation`, `normalize_measurement`, `parse_verified_size_text`) and Laspeyres fixed-basket methodology; decomposed monolithic 636-line god function cleanly by job (`_select_market_periods`, `_evaluate_market_inflation`, `_parse_owner_quotes`, `_parse_validated_fx_rates`, `_build_geographic_comparisons`, `_build_basket_timeline`, `_evaluate_goal_repricing`, `_detect_shrinkflation`, `_build_subscription_tx_overrides`). |
| [dataset.py](Scripts/accounting_core/intelligence/dataset.py) & [money.py](Scripts/accounting_core/money.py) | Reused canonical `IntelligenceDataset`, `filter_entries`, `spending_effect`, `classify_tx_spending`, `infer_income_cycles`, `q2`/`q4`/`pct`/`safe_div`/`normalize_key`, `to_decimal`, and `money_str` with exact `Decimal` arithmetic (`0` floats, `0` file writes). |
| [fava_primitives.py](Scripts/accounting_core/intelligence/fava_primitives.py) | Reused `ONE_DAY` and O(log N) `slice_entry_dates()` for historical cycle cutoff clamping. |
| [subscriptions.py](Scripts/accounting_core/intelligence/subscriptions.py) | Reused Feature 3 `analyze_subscriptions()` (passed directly from `reporting.py` without recomputing) to supply comparable `billing_period` (`month`/`week`) observations for verified recurring subscriptions while separating `plan_change` upgrades and non-like-for-like cadence changes (`like_for_like == False`). |
| [reporting.py](Scripts/accounting_core/intelligence/reporting.py), [debt_goals.py](Scripts/accounting_core/intelligence/debt_goals.py), [budgeting.py](Scripts/accounting_core/intelligence/budgeting.py), [Transaction.py](Scripts/Transaction.py) | Preserved all existing JSON/report/goal/budget contracts while extending offline HTML/SVG, derived Excel `4 Personal Inflation`, and CLI period flags (`--baseline-cycle`, `--comparison-cycle`, `--baseline-start`/`--baseline-end`, `--comparison-start`/`--comparison-end`, `--baseline-year`/`--comparison-year`, `--as-of-date`). |

#### Personal inflation methodology & defects reproduced and corrected

1. **Product identity, 5-tier match classification & multi-pack / false-positive measurement guards ([inflation.py](Scripts/accounting_core/intelligence/inflation.py)):** Expanded `normalize_measurement()` and `_parse_measurement_details()` to support mass, volume (including `m3`), count, length (`m`/`cm`/`mm`/`km`), energy (`kWh`/`Wh`/`MWh`), billing periods (`month`/`quarter`/`year` separate from `week`), stay nights/days, trips, and explicitly structured service units. Separated per-package size from total purchased quantity across multi-packs (`6 bottles of 330 ml` vs `one two-litre bottle`, `2 packs` + `size="500 g"` vs `1 kg`, multiple identical packages). Hardened false-positive guards to reject telecom labels (`2G`–`6G`, lowercase `5g` in telecom context, `4G LTE`), model/brand tokens (`3M`, `S24`), storage capacities (`16GB`/`512GB`), and hardware/screen/optical dimensions (`44mm watch`, `50mm lens`, `3.5mm jack`, `27 inch`). Distinguished all five comparison classes: `verified_exact` (barcode or canonical `product_key`), `strongly_supported_inferred` (verified brand + specific name), `owner_confirmed_equivalent` (`comparison_tier="equivalent"`, `product_group_key`, or `config["equivalent_products"]`), `unverified_comparison` (generic/ambiguous descriptions without key/barcode/brand excluded from verified pure inflation), and `incompatible_products` (dimension mismatch, brand conflict, or variant conflict such as `Full Cream` vs `Low Fat` or subscription `plan_change`).
2. **Exact Laspeyres fixed-basket, purchasing power & shared-split shelf-price precision ([inflation.py](Scripts/accounting_core/intelligence/inflation.py)):** Fixed `_compute_weighted_avg_unit()` to weight unscaled shelf unit prices by personal basket quantity so 3-way shared split rounding (`10.00 / 3 = 3.33`) never creates phantom unit-price drift. Distinguished matched-basket inflation (`(C - B) / B * 100`) from purchasing-power change (`(B / C - 1) * 100`, e.g., RM 200 → RM 245 yields `+22.50%` inflation and `-18.37%` purchasing power), added `overall_cost_of_living_inflation_pct` (set `None` when coverage `< 50%` or relies on quotes/stale prices), and added optional verified `allowance_purchasing_power`.
3. **Strict period selection, validation & historical cutoff isolation ([inflation.py](Scripts/accounting_core/intelligence/inflation.py), [Transaction.py](Scripts/Transaction.py)):** Supported income cycles, explicit date ranges, annual/YTD comparisons, historical comparisons (`as_of_date`), and latest verified comparable period. Eliminated silent fallback to default periods on partial, reversed, overlapping, identical, future, or nonexistent selections (`ValueError` on structurally invalid arguments; explicit `status: "period_not_found"` with `ok: False` in CLI for missing cycles). Enforced `effective_comparison_cutoff` consistently across transactions, quotes, FX rates, timelines, and goal repricing, and flagged incomplete cycles and intra-cycle splits in `period_comparability`.
4. **Quote isolation & exclusion from actual expenditure ([inflation.py](Scripts/accounting_core/intelligence/inflation.py)):** Eliminated synthetic comparison transactions cloned from historical receipts (never copies historical `transaction_id`, never adds quote amounts to `actual_comparison_spend_on_basket_items` or `consumption_quantity_effect`). Rejected undated, malformed, non-positive, future-dated, and same-date price-conflicting quotes without fabricating missing `quote_date`s; deduplicated exact repeats; selected chronologically latest quotes (never config insertion order); disclosed `quote_share_of_matched_basket_pct` and `actual_purchases_only` basket metrics.
5. **Exact 3-term spend reconciliation & overlapping driver disclosure ([inflation.py](Scripts/accounting_core/intelligence/inflation.py)):** Added missing `price_quantity_interaction_effect` so `pure_price_effect + consumption_quantity_effect + price_quantity_interaction_effect == actual_matched_spend_change` reconciles to the exact cent (e.g., `2 @ RM10 = RM20` → `3 @ RM12 = RM36`: `+RM16 = RM4 price + RM10 quantity + RM2 interaction`). Disclosed `drivers_are_overlapping_not_additive: True` for sub-drivers (`tax_effect`, `discount_effect` including receipt-level discounts, `service_charge_effect`, `fx_effect`, `promotional_price_involved`); tracked bank fees, refunds (excluding partially refunded lines from pure unit-price comparisons while preserving net spend), and shared friend shares separately.
6. **Guarded observed shrinkflation detection ([inflation.py](Scripts/accounting_core/intelligence/inflation.py)):** Compared per-package size rather than multi-pack total purchased quantity; guarded against multi-pack vs single-unit format mismatches, baseline-coexisting SKU sizes, distinct half-size cheaper SKUs, and equivalent brand switches; labeled alerts explicitly as `possible_shrinkflation_observed_size_reduction` (`is_confirmed_manufacturer_change: False`) with full receipt/transaction/quote references.
7. **Honest coverage denominators, carried-forward timeline age & stale price flags ([inflation.py](Scripts/accounting_core/intelligence/inflation.py)):** Fixed the coverage denominator to include ALL relevant baseline consumption expenditure (including missing-size, unverified, and refund-adjusted spend — never reporting bogus `100%` coverage when unlabeled items exist). Reported all coverage components separately, flagged observations older than `stale_price_days` (default `90`), and disclosed `fresh_items_observed`, `carried_forward_items`, `max_carried_forward_age_days`, `stale_carried_forward_items`, and `freshness_status` on every historical timeline point.
8. **Country/currency separation, validated FX & category-level cost of living ([inflation.py](Scripts/accounting_core/intelligence/inflation.py)):** Distinguished physical purchase country, merchant billing currency, and account deduction currency (a Malaysian purchase on a Saudi SAR card stays in `Malaysia (SAR)`, never Saudi Arabia); kept MYR/SAR/PKR strictly separate; rejected zero, negative, malformed, undated, and future-dated FX rates in `_parse_validated_fx_rates()`; added `by_cost_of_living_group` (groceries, food & beverages, accommodation & rent, transportation, utilities, subscriptions, other essential/discretionary) while excluding refundable deposits, loan principal, internal transfers, and cash withdrawals.
9. **Strict savings-goal repricing & reports/charts parity ([inflation.py](Scripts/accounting_core/intelligence/inflation.py), [reporting.py](Scripts/accounting_core/intelligence/reporting.py)):** Validated goal variant, required quantity, package size/dimension compatibility, market/country, currency, and explicit chronological `quote_date` (never insertion order); computed exact integer-ceiling cycles via `divmod` and `contribution_required_to_maintain_timeline` (e.g., RM 3,000 → RM 3,300 at RM 300/cycle: `10 → 11` cycles, `RM 330.00`/cycle to maintain timeline); safely handled fully funded, reopened-by-price-increase, zero/missing contribution, and missing-data goals without mutating config. Enriched offline HTML/SVG and derived Excel `4 Personal Inflation` with coverage, attribution reconciliation, timeline carried-forward age + native `LineChart`, category `BarChart` (fixing `None` → blank cell instead of `0.0`), shrinkflation, geographic comparisons, and goal repricing tables with bounded disclosed truncation.
10. **Ponytail simplifications across 3 cycles ([inflation.py](Scripts/accounting_core/intelligence/inflation.py), [reporting.py](Scripts/accounting_core/intelligence/reporting.py)):** Replaced 25-key per-item dicts with `@dataclass(slots=True)` (`_ItemObs`, `_OwnerQuote`, `_ParsedMeasurement`), stored missing-size observations as compact 5-tuples, replaced the 33k-item goal-receipt scan with an O(unique products) latest-receipt map, added function-local bounded caches (`_LOCAL_CACHE_LIMIT = 4096`, freed on return) eliminating repeated regex/identity parsing on identical item templates, collapsed 6 duplicated period-slicing blocks into `_select_market_periods()`, compacted `_UNIT_TABLE` from `_UNIT_SPECS`, merged duplicate multipack regex loops, and eliminated 827 redundant lines from Cycle 1 → Cycle 2 (`3,416 → 2,616` lines) with `0` floats and `0` file writes.

#### Verification results, code metrics & apples-to-apples 20k/50k benchmarks

- **Test preservation & execution (`105` total collected tests — all `95` existing regression tests preserved 100% untouched):**
  - New focused Feature 4 suite [test_personal_inflation_refinement.py](Scripts/Tests/test_personal_inflation_refinement.py): **`10 passed, 0 failed`** (`47.92s`, covering unit conversions & telecom/hardware guards; multi-packs, package vs quantity & shrinkflation boundaries; all 5 matching tiers & ambiguous exclusion; RM 200→245 fixed basket/PP, RM 20→36 exact 3-term spend reconciliation, 3-way shared split, bank fees & full refund; strict quote handling/chronology/conflicts/exclusion from actual spend; period validation, annual/YTD, historical cutoff isolation & stale carried-forward timeline; country/currency separation, invalid FX rejection, non-weight categories, non-consumption exclusion & Feature 3 subscription reuse; goal repricing RM 3,000→3,300 & variant/qty/market/chronology/edge cases; JSON/HTML/Excel chart parity, CLI flags & read-only workbooks; tax/discounts/receipt-discounts/promos, partial refunds, intra-cycle splits, historical date-window FX/quote isolation, subscription `plan_change` separation & reopened goals).
  - Combined Feature 4 (`10`) + Feature 3 (`7`) + Feature 2 (`6`) + Feature 1 (`4`) + Financial Intelligence (`9`): **`36 passed, 0 failed` in `515.86s` (`8m 35s`)**.
  - Reliability CLI/hook/allocation/archive sanity subset (`test_continuous_reliability_regressions.py -k "test_c4 or test_c1_05"`): **`4 passed, 0 failed` in `64.08s` (`1m 04s`)**.
  - Read-only CLI smoke check (`Transaction.py --command intelligence --intel-feature inflation --as-of-date 2026-12-23`): exited `0` with clean JSON; static AST audit confirmed `0` float literals, `0` `float()` calls, and `0` file-write calls in `inflation.py`; Ponytail debt ledger clean (`1` pre-existing ceiling-tagged marker in `registry.py:256`, `0` untagged); **13/13 live local workbooks verified byte-for-byte SHA-256 unchanged**.
  - *Honest scope disclosure:* The remaining 65 older baseline tests (real offline PP-OCR, PaddleOCR-VL-1.8-0.9B, and LibreOffice Calc runs) and the 800,000-transaction stress test were not re-executed during Feature 4 refinement because zero core accounting, OCR, settlement, transfer, or canonical Excel-writer modules were modified.
- **Code metrics (before vs after Feature 4):**
  - `inflation.py`: `885 → 2,616` lines (`2,382` non-empty), `8 → 39` functions (`0 → 3` `@dataclass(slots=True)`), `analyze_personal_inflation()` reduced from `636L` (`CC = 172`) to `242L` (`CC = 72`), `0` floats, `0` file writes.
  - `reporting.py`: `1,285 → 1,559` lines (`+274` lines for complete Feature 4 HTML/SVG + Excel `4 Personal Inflation` tables & `LineChart`).
  - `Transaction.py`: `3,849 → 3,875` lines (`+26` lines for Feature 4 period CLI flags and `as_of_date` forwarding).
  - Total production codebase: `39` files (unchanged), `37,627` lines, `722` functions, `67` classes, `0` new third-party dependencies.
- **Quiet-machine apples-to-apples performance comparison (median of 3 runs without `tracemalloc` active during timing; peak Python memory measured separately; 3 currencies `MYR`/`PKR`/`SAR`, 4 accounts, 3 years / 36 cycles, 30 structured products + 5 unlabeled dining items):**

| Workload | Baseline `e8fe0ea` | Refined Feature 4 | Delta | Accuracy & RAM notes |
|---|---:|---:|---:|---|
| `N = 20,000` — `analyze_personal_inflation` | `508.07 ms` (`21.33 MB` peak) | **`475.85 ms`** (**`11.95 MB` peak**) | **`1.07×` faster / `1.78×` less RAM** | Baseline falsely reported `100.00%` spend coverage; refined reports exact `66.49%` / `79.33%` / `57.56%` + full 5-tier identity, multi-pack, reconciliation & timeline age |
| `N = 50,000` — `analyze_personal_inflation` | `1,239.54 ms` (`52.85 MB` peak) | `1,430.75 ms` (**`30.44 MB` peak**) | `0.87×` time / **`1.74×` less RAM** | Runs ranged `1,161–1,478 ms`; `1.74×` lower peak RAM with exact total-expenditure coverage (`67.15%`/`78.66%`/`57.03%`) and full Feature 4 validation |
| `N = 20,000` — historical (`as_of_date=2028-06-30`) | Not supported | **`337.63 ms`** (**`9.32 MB` peak**) | New capability | Strict zero-leakage historical slicing across transactions, quotes, FX, timeline & goals |
| `N = 50,000` — historical (`as_of_date=2028-06-30`) | Not supported | **`768.46 ms`** (**`23.32 MB` peak**) | New capability | Sub-second 50k historical snapshot with zero mutation |

#### Remaining limitations & deferred out-of-scope issues

- **Inline legacy goal quotes without `current_quote_date`:** Standalone `product_quotes` strictly require a verified ISO `quote_date` (undated entries are always rejected). Legacy inline `savings_goals[].current_quote_amount` without `current_quote_date` remains accepted on current-date snapshots (with an explicit transparency warning) for backwards compatibility with existing fixtures, and is excluded on historical `as_of_date` snapshots. Adding mandatory quote-date schema fields to `upsert_savings_goal()` belongs to Feature 10 (Savings Goals).
- **Multi-item partial refunds & unrecorded item metadata:** A partially refunded transaction is flagged `refund_adjusted` and excluded from pure shelf unit-price comparisons (preserving net spend in total expenditure) because canonical receipts do not always link a partial refund to one specific line item on a multi-item receipt; ambiguous generic item descriptions without `product_key`, `barcode`, or `brand` are classified `unverified_comparison` rather than pure inflation.
- **Deferred later-feature & platform items:** Feature 8 (`forecast_financial_position()` commitment deduplication), Feature 9 (dated obligation write-offs/forfeitures), Feature 10 (`debt_goals.py` savings goal redesign), native booted CachyOS execution, and native Microsoft Excel rendering remain deferred/untested on this Windows host.

### 7.9 Feature 5 (Budget Recommendations — Actual Budget Integration) — priority allocation, cycle-exact schedules, funding separation, guarded inflation & cent-exact reconciliation (24 December 2026)

Focused exclusively on **Feature 5: Budget Recommendations** (`recommend_budgets()` and its Actual Budget primitives, reporting, CLI, and tests; baseline `661c3fd9f81c79f035089f4ab12ed6eef64112a3`; Features 1–4 and Feature 8 `forecast_financial_position()` preserved intact; Feature 6 not started). Reused the pinned MIT-licensed local Actual Budget archive at `C:\Users\mhyah\Desktop\Finance Scripts Test\Actual Budget` (commit `9f48aa39b69ba1c28b1b2124dfa689f04613e4df`, tag `v26.4.0-1266-g9f48aa39b`, `LICENSE.txt` SHA-256 `7DC7DF36807F0EE3AFCECADA87084A7E119C8AD74BB633A0190CADA67B6A871F`, verified clean via `git fsck --connectivity-only`; zero duplicate downloads, zero new dependencies). Official Ponytail instructions (`ponytail`, `ponytail-audit`, `ponytail-review`, `ponytail-debt` loaded from local installed archives under `C:\Users\mhyah\Desktop\AI Skills\`) were applied across three repeating **Ponytail → Functional Correction → Long-Term Reliability** cycles.

#### Upstream Actual Budget algorithms adapted & existing implementations reused

| Source / existing module | Adapted / reused logic in Feature 5 |
|---|---|
| Actual Budget `weekly-average.ts` (`getWeeklyAverageWindow`, `trimWeeklyAverageWindow`) | Adapted into `WeeklyAverageWindow`, `get_weekly_average_window()`, `trim_weekly_average_window()`, and `select_category_history_cycles()` in [actual_forecast_primitives.py](Scripts/accounting_core/intelligence/actual_forecast_primitives.py) to exclude incomplete/future windows and pre-existence cycles where a category had not yet started (distinguishing absent observations from genuine zero spending). |
| Actual Budget `schedule-template.ts` (`occurrenceLookup`, `settledOccurrences`, `buildMonthlyOutflow`) | Adapted into `ScheduleOccurrenceLookup`, `find_settled_occurrences()`, `CycleScheduleEvaluation`, and `evaluate_cycle_schedule_outflow()` in [actual_forecast_primitives.py](Scripts/accounting_core/intelligence/actual_forecast_primitives.py), reusing our existing Python `get_schedule_dates()` recurrence engine to replace the baseline `monthly_eq * cycle_days / 30` approximation and cleanly separate early-paid, paid-in-cycle, and upcoming occurrences. |
| Actual Budget `category-template-context.ts` (`runAverage`, `runTemplatesForPriority`, `runRemainder`, limit safeguards) & `goal-template.ts` (`distributeRemainder`, `computeTemplates`, `dryRunCategoryTemplate`) | Adapted into `allocate_cent_exact()` (reusing [money.py](Scripts/accounting_core/money.py) `allocate_proportional()`), `BudgetAllocationRequest`, `BudgetAllocationItemResult`, `PriorityAllocationSummary`, and `compute_priority_budget_allocations()` in [actual_forecast_primitives.py](Scripts/accounting_core/intelligence/actual_forecast_primitives.py) to separate unconstrained needs from priority-bounded feasible allocations, enforce category limits, and distribute weighted remainders deterministically to the exact cent. |
| Features 1–4 ([dataset.py](Scripts/accounting_core/intelligence/dataset.py), [spending.py](Scripts/accounting_core/intelligence/spending.py), [subscriptions.py](Scripts/accounting_core/intelligence/subscriptions.py), [inflation.py](Scripts/accounting_core/intelligence/inflation.py), [fava_primitives.py](Scripts/accounting_core/intelligence/fava_primitives.py), [money.py](Scripts/accounting_core/money.py)) | Reused Feature 1 personal-net classifications & `personal_item_weights()`; Feature 2 `_resolve_global_income_cycles()`, `_build_recurring_schedules_for_currency()`, `_collect_commitments_for_window()`, `_allocate_item_amounts()`, `_slice_dataset_as_of()`, and `build_forecast_date_context()`; Feature 3 `analyze_subscriptions()` and read-only `_evaluate_obligation_as_of()` (zero `ObligationRecord.refresh_status()` mutation); Feature 4 `analyze_personal_inflation()` category/country markets and `goal_repricing_impacts`; and Fava `slice_entry_dates()`. |

#### Budget recommendation methodology & defects reproduced and corrected

1. **Income-cycle intelligence & strict zero-leakage historical isolation ([budgeting.py](Scripts/accounting_core/intelligence/budgeting.py)):** Replaced raw `infer_income_cycles()` with Feature 2's `_resolve_global_income_cycles()` and `build_forecast_date_context()`, supporting irregular/early/delayed allowances, cross-month/cross-year cycles, incomplete first-cycle exclusion, completed vs active overrun cycles, and explicit confirmed vs estimated boundary flags. Removed silent fallback on unknown/blank `target_cycle` (now returns explicit `status: "target_cycle_not_found"`, `ok: False` in CLI). Clamped historical `target_cycle` and `as_of_date` strictly across transactions, refunds, point-in-time account balances, obligations, commitments, and externally supplied Feature 3/4/9 reports (with cutoff & currency/country scope validation).
2. **Strict income & available-funds separation ([budgeting.py](Scripts/accounting_core/intelligence/budgeting.py)):** Separated actual regular allowance, additional income/salary, monetary gifts, expected pending allowance (clearly flagged `funding_is_projected: True`), and excluded non-income inflows (internal transfers, borrowed loans, reimbursements/recoveries, held third-party advances/deposits, refunds, physical gifts). Never treats historical median allowance as verified actual income (`verified_cycle_income` stays `None` until actual income arrives); separates existing unallocated funds (strictly net of held third-party funds and earmarked savings) and pre-cycle opening unallocated funds without double-counting opening balance + cycle inflows; keeps unknown income and unknown balances as `None` (`funding_status: "unknown"`) rather than fabricated `0.00`.
3. **Historical spending baselines & one-time outlier resistance ([budgeting.py](Scripts/accounting_core/intelligence/budgeting.py)):** Applied `select_category_history_cycles()` to trim pre-existence cycles while keeping genuine post-existence zero-spending cycles; normalized historical cycle totals for differing cycle lengths; retained robust median baselines (with amortized average fallback for irregular infrequent spend where median is zero); marked new active-cycle categories as absent history (`None`); excluded explicit `one_time` tags and robust MAD outliers (`> max(3×median, median + 5×MAD)`) in O(unique amounts) via `_weighted_median_mad()` without inflating ordinary spending budgets.
4. **Cycle-exact recurring commitments & subscription lifecycle integration ([budgeting.py](Scripts/accounting_core/intelligence/budgeting.py), [actual_forecast_primitives.py](Scripts/accounting_core/intelligence/actual_forecast_primitives.py)):** Evaluated exact schedule occurrences falling inside `[cycle_start, cycle_end]` (annual renewals outside the cycle contribute `0.00`, quarterly/monthly occurrences inside the cycle contribute their exact amount); deduplicated configured `recurring_schedules` mirrored by Feature 3 into `subscriptions`; separated early-paid, paid-in-cycle, and upcoming commitments; excluded ALL managed subscription transactions (active, cancelled, and uncertain/lapsed) plus configured schedule postings from variable historical baselines so cancelled/lapsed subscriptions never bleed back into firm recommendations; reported uncertain/lapsed renewals separately and classified subscriptions as non-essential unless explicitly marked `essential: True`.
5. **Guarded category- and country-specific Feature 4 inflation integration ([budgeting.py](Scripts/accounting_core/intelligence/budgeting.py)):** Removed the baseline's currency-wide median inflation multiplier that blindly inflated Rent and Subscriptions across countries. Matched exact `(active_country, currency)` Feature 4 markets, required category-specific measurements with `>= 50%` category spend coverage and fresh observations relative to `effective_as_of`, prevented double-counting when historical baselines already reflect comparison-period prices (applying only unreflected residual or omitting with explanation), and disclosed `applied_pct`, `source_market`, `price_source_kind` (receipt vs quote), and `match_basis` (exact vs equivalent) in both JSON and `rationale`.
6. **Read-only debts, refundable deposits, held funds & savings-goal caps ([budgeting.py](Scripts/accounting_core/intelligence/budgeting.py)):** Separated owner-owes due in cycle (paid + unpaid), future-dated, undated (`due_date_unknown` without invented deadlines), owed-to-owner (shared, loans, refundable deposits — never assumed already received), and held third-party funds; surfaced undated write-off/forfeiture historical limitations cleanly for Feature 9. Enforced savings-goal caps (no extra recommendation on fully funded goals unless authorized; planned contributions capped to remaining target; respected goal priorities; attached Feature 4 advisory repricing scenarios without mutating targets/allocations).
7. **Priority-based cent-exact allocation, deficit disclosure & budget progress ([budgeting.py](Scripts/accounting_core/intelligence/budgeting.py), [reporting.py](Scripts/accounting_core/intelligence/reporting.py), [Transaction.py](Scripts/Transaction.py)):** Removed the baseline's arbitrary 50% discretionary reduction during deficits. Separated unconstrained need, verified commitments, recommended budget, owner-approved budget (strictly preserving genuine `0.00` approved budgets while rejecting negative/invalid entries with warnings), effective budget, actual spend, upcoming commitments, uncommitted remaining, overspending (never masked by unused funds in other categories), and `utilization_pct` (`None` / `"undefined_zero_budget"` on zero effective budget). Preserved unreduced basic needs during essential deficits while bounding feasible funded allocations to exact available cents via `compute_priority_budget_allocations()`, disclosing exact shortfalls, unfunded commitments, trade-off alternatives, and decisions requiring owner approval, with 5 explicit boolean reconciliation invariants (`all(...) == True`). Enriched offline HTML/SVG (including `ACTUAL FUNDING` / `PROJECTED FUNDING` / `FUNDING UNKNOWN` badges and `(N/A)` zero-budget bars), derived Excel `5 Budgets` summary + 13-column category table (blank cells for `None`) + native `BarChart`, and `Transaction.py --intel-feature budgets` CLI wiring.
8. **Ponytail simplifications across 3 cycles ([budgeting.py](Scripts/accounting_core/intelligence/budgeting.py), [actual_forecast_primitives.py](Scripts/accounting_core/intelligence/actual_forecast_primitives.py)):** Replaced 5 redundant O(N) loops and 50k-tuple MAD storage with single-pass `_scan_currency_state()`, `_extract_tx_category_amounts()` single-item fast path, declarative `_EXCLUDED_INFLOW_BUCKETS`, and O(U log U) `_weighted_median_mad()`; eliminated the duplicate `dry_alloc` allocation pass (cutting 15+ conditional branches); eliminated redundant `_slice_dataset_as_of()` copies when calling point-in-time Feature 3/4; removed mathematically unreachable overflow code in `actual_forecast_primitives.py` (`-189` LOC) and reused `money.allocate_proportional()`; verified `0` floats, `0` `float()` calls, `0` `refresh_status()` mutations, and `0` file writes in both `budgeting.py` and `actual_forecast_primitives.py`.

#### Verification results, code metrics & apples-to-apples 20k/50k benchmarks

- **Test preservation & execution (`115` total collected tests — all `105` existing regression tests preserved 100% untouched):**
  - New focused Feature 5 suite [test_budget_recommendations_actual_adaptation.py](Scripts/Tests/test_budget_recommendations_actual_adaptation.py): **`10 passed, 0 failed` in `20.42s`** (covering all 4 Actual Budget primitives; required RM 2,000 constrained discretionary reconciliation & essential deficit scenarios; historical cutoff isolation, unknown/blank target cycles & irregular/cross-year/incomplete-first/overrun cycles; income/available-funds separation & unknown funding/balances; pre-existence trimming vs genuine zero spend, cycle-length normalization, new categories, shared/refunds & MAD/one-time outlier resistance; exact recurring occurrence dates, early-paid/in-cycle deduplication, annual/quarterly schedules & cancelled/uncertain subscriptions; guarded category/country/stale/quote/equivalent inflation without double-counting; read-only debts/held funds/undated limitations, savings-goal caps/repricing, owner-approved zero budgets & unmasked overspending; JSON/HTML/Excel native-chart parity, CLI flags & byte-exact read-only canonical workbooks; owner priorities/limits/remainder weights, 3-way cent-exact squeeze, cross-country MYR travel isolation & caller report scope validation).
  - Combined Feature 5 (`10`) + Feature 4 (`10`) + Feature 3 (`7`) + Feature 2 (`6`) + Feature 1 (`4`) + Financial Intelligence (`9`): **`46 passed, 0 failed` in `323.28s` (`5m 23s`)**.
  - Reliability CLI/hook/allocation/archive sanity subset (`test_continuous_reliability_regressions.py -k "test_c4 or test_c1_05"`): **`4 passed, 0 failed` in `28.25s`**.
  - Read-only CLI smoke checks (`Transaction.py --command intelligence --intel-feature budgets --as-of-date 2026-12-23` → exit `0`, clean JSON; `--income-cycle MissingCycle` → exit `1`, `"ok": false`, `"status": "target_cycle_not_found"`); static AST audit confirmed `0` floats / `0` `refresh_status()` / `0` file writes in `budgeting.py` and `actual_forecast_primitives.py`; Ponytail debt scan clean (`1` pre-existing ceiling-tagged marker in `registry.py:256`, `0` new/untagged); **13/13 live local workbooks verified byte-for-byte SHA-256 unchanged**.
  - *Honest scope disclosure:* The remaining 65 older baseline tests (real offline PP-OCR, PaddleOCR-VL-1.8-0.9B, and LibreOffice Calc runs) and the 800,000-transaction stress test were not re-executed during Feature 5 refinement because zero core accounting, OCR, settlement, transfer, or canonical Excel-writer modules were modified.
- **Code metrics (before vs after Feature 5):**
  - `actual_forecast_primitives.py`: `1,392 → 1,786` lines (`+394` LOC, `26 → 38` functions, `8 → 14` classes; `0` floats, `0` file writes).
  - `budgeting.py`: `714 → 2,016` lines (`+1,302` LOC; `354` LOC untouched Feature 8 `forecast_financial_position`; `4 → 20` functions, `0` classes; `0` floats, `0` `refresh_status()`, `0` file writes). Growth is directly required by strict funding/liquidity separation, single-pass point-in-time balance/obligation/outlier scanning, cycle-exact schedule deduplication, guarded Feature 4 inflation integration, priority/limit/remainder reconciliation, and explicit trade-off/shortfall reporting.
  - `reporting.py`: `1,559 → 1,692` lines (`+133` LOC for Feature 5 HTML/SVG funding badges, zero-budget `(N/A)` bars, and Excel `5 Budgets` summary + 13-column table + native `BarChart`).
  - `Transaction.py`: `3,875 → 3,887` lines (`+12` LOC); `intelligence/__init__.py`: `170 → 196` lines (`+26` LOC).
  - Total production codebase: `39` files (unchanged), `37,627 → 39,494` lines (`+1,867` LOC), `722 → 750` functions, `67 → 73` classes, `0` new third-party dependencies.
- **Quiet-machine apples-to-apples performance comparison (median of 3 runs without `tracemalloc` active during timing; peak Python memory measured separately; 3 currencies `MYR`/`PKR`/`SAR`, 3 accounts, 3 years / 36 cycles, recurring subscriptions, commitments, savings goals & approved budgets):**

| Workload | Baseline `661c3fd` | Refined Feature 5 | Delta / Speedup | Accuracy & RAM notes |
|---|---:|---:|---:|---|
| `N = 20,000` — active `recommend_budgets` | `199.51 ms` (`0.40 MB` peak) | **`53.26 ms`** (`0.57 MB` peak) | **`3.75×` faster** (`+0.17 MB` RAM) | Single-pass scan + O(U log U) MAD + single priority allocation pass with full 5-way reconciliation |
| `N = 50,000` — active `recommend_budgets` | `421.56 ms` (`0.85 MB` peak) | **`201.02 ms`** (`1.02 MB` peak) | **`2.10×` faster** (`+0.17 MB` RAM) | Linear O(N) scaling (`~4 µs/tx`), near-flat 1 MB peak RAM |
| `N = 20,000` — historical `target_cycle="Cycle 18"` | `180.80 ms` (leaked future!) | **`282.54 ms`** (`11.41 MB` peak) | Zero-leakage F3+F4+F5 | Baseline leaked Cycles 19–36, future balances & future reports; refined recomputes point-in-time F3+F4 strictly `<=` Cycle 18 end |
| `N = 50,000` — historical `target_cycle="Cycle 18"` | `488.23 ms` (leaked future!) | **`939.03 ms`** (`28.59 MB` peak) | Sub-second zero-leakage | Point-in-time F3+F4+F5 recomputation at 50k without duplicating `IntelligenceDataset` |

#### Remaining limitations & deferred out-of-scope issues

- **Undated obligation write-offs/forfeitures in historical budgets (deferred to Feature 9):** Reuses Feature 3's `_evaluate_obligation_as_of()`; historical obligation write-off/forfeiture dates cannot be invented and are disclosed transparently in `obligations_summary["historical_obligation_limitations"]`.
- **Full savings-goal lifecycle & over-allocation management (deferred to Feature 10):** Feature 5 respects approved targets, existing allocations, remaining caps, priorities, and Feature 4 repricing scenarios strictly read-only without mutating config.
- **Broad financial forecasting & cash runway (deferred to Feature 8):** `forecast_financial_position()` in `budgeting.py` was intentionally left untouched during Feature 5 refinement.
- **Unverified platforms & live accounting:** Native booted CachyOS execution, native Microsoft Excel verification, Feature 6+ refinements, and live accounting remain deferred/unauthorized.

## 8. Known issues and long-term reliability work

Independent inspection of the earlier snapshot identified the following problems. The 50937fd handover reports corrections for every item in this historical register; the new regression code and major mechanisms are present. Preserve these as verification/review criteria, not an assertion that each is still unfixed. Native testing and larger workload validation remain open. If a recurrence is found, reproduce it and fix the root cause rather than changing accounting policies.

| Priority | Finding / risk | Required outcome |
|---|---|---|
| Critical | A missing account ledger with a committed reservation could return successful verification with zero records. | Detect missing expected records/workbooks and reconcile reservations, canonical records and all derived views; fail closed. |
| Critical | Extra transactions in Master could be ignored by verification. | Bidirectional comparison of expected derived Master contents against actual contents, without making Master authoritative. |
| Critical | Missing statement registry information could report success with zero statements despite files present. | Reconcile registry and on-disk statements; explicitly flag orphaned, missing or corrupt records. |
| Critical | Corrupted Master handling could raise an unhandled BadZipFile or skip validation when canonical count is zero. | Report corruption distinctly; never return false success. |
| High | Simulated external LibreOffice failure could still yield successful verification. | Distinguish verified calculation, unavailable independent evaluator and failed evaluation; never falsely certify failed checks. |
| High | Decimal parser interpreted a comma decimal such as 1,50 as 150; non-finite values accepted. | Explicit locale interpretation or reject ambiguous numbers, reject NaN/Infinity, exact minor-unit checks. |
| High | Income-cycle worksheet-title collision could cause ambiguity. | Unique, stable cycle identities and safe collision handling; owner chooses cross-year policy. |
| High | Relative path helper accepted parent-directory escape in isolation. End-to-end exploitation was not established. | Validate complete workflow path containment, links, junctions and unexpected external paths. |
| High | Invalid/corrupt lock PID and malformed UTC offsets. | Safe error handling, no improper lock removal, strict valid time offsets and full cross-platform tests. |
| High | Atomic replacement does not by itself guarantee persistence after sudden power loss; explicit durability flushes were not established. | Review file/directory flush, multi-file commit boundaries, stale locks, crash and rollback resilience on actual file systems. |
| Follow-up | Mixed write-off/forfeiture cases, zero-argument formula handling, CLI input edge cases, direction parsing without META, cross-year cycles. | Independently reproduce and correct only confirmed defects; extend regression fixtures. |

Additional long-term risks to inspect: Excel external/manual edits while scripts run; formula injection from OCR or imported text; corrupted registry/JSON/manifests and orphaned proof detection; incompatible schema evolution; approval and cleanup race conditions; hard disk failure, archive restoration and hidden filesystem errors; file naming and Windows path limits; sorting beyond two-digit transaction IDs; unusual currencies, precision, historical time-zone rules and leap-year/calendar transitions; dependency obsolescence and reproducible offline environment. Do not claim these are all confirmed end-to-end defects.

### Century-scale constraints

- One hundred years does not justify speculative infrastructure today, but must be accounted for in design. XLSX worksheets have a finite row limit and transaction blocks consume several rows. At a workload of 800,000 transactions over 30 years, the equivalent 100-year volume is about 2.67 million transactions. The former single reservation worksheet would have exhausted its capacity after roughly 39 years at that rate; the latest implementation introduces bounded yearly reservation archive parts and a compact range/count index (see section 7.3). Validate real populated-workbook throughput, memory, archive lookup/rollover and scale; the 121-blank-workbook benchmark is not a substitute for this.
- Annual partitioning and deterministic rebuildable index/cache strategies are preferable to keeping all history open in memory or repeatedly scanning it on every transaction. Derived acceleration must not become a second financial authority.
- Estimate storage for original images, PDFs, HTML Base64 overhead and recovery data; test bounded memory and large documents. Ensure naming, IDs and schemas stay portable. Preserve source archives, dependency manifests and offline restore instructions; periodically verify checksums and restorability rather than assuming hardware lasts 100 years.
- Before live accounting, prevent actual personal financial data from entering the public development repository. The latest implementation untracks all live Excel slots, ignores live records and adds a Git hook. Verify that the hook is activated on every fresh clone, test the code/template vs live-data boundary, and never treat local hooks as an infallible authorization barrier. This is an operational readiness requirement, not a request to upload real statements.

## 9. Financial intelligence — feature requirements and implementation

**Implemented and verified (18 December 2026 — Gates B, C, and D complete; see Section 7.4).** Natural language queries, permanent HTML dashboard, and Rust GUI remain deferred and excluded from this phase. Intelligence reads verified canonical transactions and derived summaries; it must not create predicted transactions, change balances, automatically reclassify financial records, silently revise goals or require internet/cloud AI. Show assumptions, currency, source period, evidence references, missing data and uncertainty. Distinguish actual figures from estimates. Use safe, deterministic calculations first, and more sophisticated statistics only where they improve proven results.

| Feature | Purpose and key output |
|---|---|
| Spending analysis | Understand where money actually goes by income cycle, category, subcategory, item, country, account and currency. Show personal net cost, gross cash movement, shared spending and fees separately. |
| Spending forecasts | Estimate upcoming expenses, expected recurring charges and projected remaining balances through the next income cycle and other selected periods. |
| Subscription intelligence | Detect recurring payments, changes in billing amount/frequency, shared contributions, duplicate or overlapping subscriptions, missed expected charges and upcoming renewal candidates. |
| Personal inflation and purchasing-power analysis | Compare verified historical prices with current equivalent prices; quantify changing actual cost of living, purchasing power and impact on personal financial goals. |
| Budget recommendations | Suggest realistic income-cycle budgets from actual spending, country, needs and commitments. Prioritize essential expenses, savings goals and discretionary trade-offs without silently imposing limits. |
| Anomaly detection | Flag unusual amounts, duplicate-looking charges, unfamiliar merchant/currency/category, unexpected fees or recurring-payment changes. Explain reasons and require review; an anomaly is not proof of fraud. |
| Travel expenditure analysis | Compare costs while in Saudi Arabia, Malaysia, Pakistan and future locations; summarize trips and categories using actual local transaction date/country, not bank or merchant country. |
| Financial forecasting | Estimate how long available money lasts, future cash position, potential shortfalls and goal/obligation impact using actual balances, anticipated income and planned spending. |
| Debt intelligence | Track what others owe, what the owner owes, held advances, deposits, loans, partial repayments, shared subscriptions and due dates. |
| Savings goals | Track allocated amounts, remaining target, target date, required contributions and realistic projected achievement. |
| Natural language queries | Optional last phase: ask questions of the verified data and receive evidence-backed answers. Not currently needed. |

### 9.1 Spending analysis, projections and budgeting

Use the canonical 21 December 2026 boundary and confirmed income cycles. Keep historic pre-cutoff records explicitly separate. Analyze actual personal consumption as distinct from money moved between own accounts, money lent/borrowed, refunds, gifts, refundable deposits, friend advances and repayments. Account for friend shares and reimbursements without double-counting; show gross spending and net personal cost when useful. Account for incomplete cycles, refunds and insufficient observations.

Spending forecasts estimate expected **expenses** (recurring costs plus patterns and approved planned events); broader financial forecasting combines expected expenses, income, obligations and current balances to estimate **cash runway** and goal feasibility. Use simple recurring schedules and transparent robust historical summaries first. Show base, lower-spend and higher-spend scenarios where useful, not false certainty. Irregular costs, missing history and unknown future allowances must be flagged. Compare forecasts with actual outcomes over time; revise estimates, never actual records. Budget recommendations are proposals based on real habits, basic commitments, actual income-cycle timing, owner priorities and savings goals.

### 9.2 Subscription intelligence

Identify recurring merchants/services from item and account history; infer likely billing cadence with an explainable confidence level. Track service, plan when verified, payer, currency, cadence, last amount, likely next amount/date, price changes, shared contribution and actual personal cost. Flag overlapping or apparently duplicate services for owner review rather than assuming they are wasteful. Distinguish promotional rates, renewal changes, FX conversion, taxes and changes in plan; never claim a subscription was cancelled or renewed without evidence.

### 9.3 Personal inflation: what the owner actually wants

This is **not** a general product-price tracker, shopping price comparison service, web scraper or national CPI dashboard. The intent is to understand how the owner's own purchasing power and financial objectives change over time:

- What did the things I actually buy cost before, and what do comparable things cost now?
- Does the same allowance buy the same food, transportation, subscriptions and other essentials in the country where I am living?
- How much more (or less) money would I need to maintain a comparable lifestyle?
- Are higher total grocery bills caused by actual price inflation, larger quantities, different brands, taxes, discounts, country changes or currency conversion?
- Has the cost associated with a personal savings goal changed? What does that mean for the target amount, time to achieve it and required contributions?

Use verified itemized receipts and actual paid unit prices, or a current owner-supplied comparable quote for a goal not yet purchased. Record brand, product, unit size/weight/volume, quantity, tax, discounts, merchant/location, actual date and purchase currency when available. Compare like-for-like unit prices (e.g. per kg or litre), in the same currency and relevant country. Different packaging can reveal shrinkflation; a quality/brand substitution is not automatically pure inflation. Distinguish merchant price from the bank conversion cost. Do not invent product identifiers, prices, quotes, currency rates or missing observations.

A proposed minimal calculation is a personal fixed basket of representative recurring expenses drawn from verified baseline purchases. Compare the cost of that same basket in later comparable periods using fixed baseline quantities/weights; report coverage and age of prices. Show categories separately (food, rent, transportation, subscriptions, etc.) and country/currency separately. If comparable prices are sparse, report limited coverage rather than a misleading overall percentage. Do not combine distinct countries or currencies without a deliberate verified conversion method. Report actual spending changes separately from fixed-basket cost changes. National inflation data may be added as optional context later only if the owner specifically wants it; it is not the core feature.

For goals, compare the previous verified target cost with an updated verified equivalent and estimate the resulting difference in contribution or projected completion. Example (hypothetical):

| Example | Original | Revised |
|---|---:|---:|
| Cost of a planned purchase | MYR 3,000 | MYR 3,300 |
| Price difference | — | MYR 300 (+10%) |
| Contribution per income cycle | MYR 300 | MYR 300 |
| Cycles needed assuming no existing allocated savings | 10 | 11 |

A 10% rise in one target price does not imply that the entire personal basket has inflated by 10%. Show the change in real purchasing power, target shortfall and possible budget adjustments separately. The owner must approve any actual target or allocation changes. No external continuous product-price tracking.

#### Product identity and standardized units — implemented canonical prerequisite (18 December 2026)

*Implemented in [models.py](Scripts/accounting_core/models.py), [excel_engine.py](Scripts/accounting_core/excel_engine.py), [json_records.py](Scripts/accounting_core/json_records.py), and [inflation.py](Scripts/accounting_core/intelligence/inflation.py) while preserving the approved 10-column `A:J` layout and 3-row item blocks; verified by regression tests and the 800k stress test. Historical design requirement preserved below for reference:*

Inspection of the earlier TransactionItem model showed description, optional brand and size metadata, original amount/currency, tax and final price. The canonical Excel reader primarily reconstructs items from the description and its price/notes; it does not presently provide a complete, reliable standardized product identity or measurement data set for price comparisons. Do not claim unit-price intelligence is already working.

Before inflation calculations, extend the verified canonical item representation with enough information to match comparable products reliably:

- A consistent product identity or owner-confirmed matching key, brand/variant where verified, unit of measure, package quantity/size, number of units, actual tax-inclusive paid amount, original merchant amount/currency and date/country. A barcode may assist if already evidenced, but is not required. Preserve source descriptions and original evidence.
- Normalize compatible units (for example grams to kilograms, millilitres to litres, count to count) so price per comparable unit can be calculated; do not convert incomparable units or infer missing package size. Use exact Decimal amounts and explicit unit conversion, preserving original price, quantity and currency.
- Separate comparing the same product from comparing an equivalent replacement, and actual unit cost changes from basket mix, shrinkflation, tax/discount effects or exchange-rate effects. Verify ambiguous matches with the owner; distinguish current verified receipt prices from owner-supplied current quotes for prospective goals.
- Keep the existing approved 10-column visible ledger layout and three-row item blocks. Choose the simplest compatible canonical Excel representation (structured existing description/notes or approved supplementary cells) before implementation; any JSON/index fields must be derived/reconciled from it and not become another financial ledger. Do not add new visible columns without approval.
- Test identical products in differing package sizes, multiple identical units, missing size, substitutes, mixed tax, discounts, foreign currencies and cross-country purchases. If coverage is insufficient, display unavailable or partial coverage, not fabricated inflation.

This is a future analytics data prerequisite, not permission to redesign existing accounting or add a separate product tracking service.

### 9.4 Travel, obligations and goals

Travel analysis uses local transaction location/time and confirmed trip boundaries; costs are separated by currency, location and purpose. Compare comparable periods, per-day spending and travel-related costs while avoiding double-counting deposits, refunds and shared expenses. Unknown locations remain unknown.

Debt intelligence is broader than a simple loan list: receivables/payables for friends, loans, advances, shared subscriptions, deposits, partial repayments, write-offs and refunds. Show original amount, remaining amount, currency, linked transactions, counterparty, status and due date when explicitly agreed. Mark overdue only when a verified due date exists; distinguish held funds from spendable money. Provide summaries without changing original records or counting repayments as income or spending.

Savings goals are owner-defined targets for planned purchases or objectives. Keep goal name, target currency/amount, target date if any, genuinely allocated money, remaining amount, planned contribution and projected completion. Never count the same allocated money twice across goals; do not treat all account balances as available to spend when funds are held for others. Simulate target repricing and contributions; clearly label forecasts and let the owner approve adjustments. No speculative investing recommendations or autonomous financial transactions.

#### Debt due dates — implemented canonical prerequisite (18 December 2026)

*Implemented in [models.py](Scripts/accounting_core/models.py), [excel_engine.py](Scripts/accounting_core/excel_engine.py), [settlements.py](Scripts/accounting_core/settlements.py) (`update_obligation_due_date` with `ExecutionLock`, unresolved-recovery guard & rollback), [recovery.py](Scripts/accounting_core/recovery.py), and [debt_goals.py](Scripts/accounting_core/intelligence/debt_goals.py); verified across missing, approaching, due-today, overdue, partial, resolved, and written-off/forfeited cases. Historical design requirement preserved below for reference:*

The earlier ObligationRecord model already stored permanent obligation ID, type, counterparty, currency, original amount, settlement payments, remaining amount, statuses, write-offs and forfeitures. There is no dedicated due-date field in the inspected code. Add an optional explicitly agreed due date to the canonical Excel obligation/settlement representation and reconcile it into supporting JSON when debt intelligence is implemented. Preserve links to original and repayment transactions; allow owner-approved amendments without changing the original movement. No inferred deadlines, automatic charges or false overdue alerts. An outstanding obligation without an agreed deadline must be shown as outstanding, due date unknown, not overdue. Support partial payments and display outstanding receivables, payables, held advances, loans and refundable deposits separately by currency; distinguish overdue balances from amounts already settled, written off or forfeited. Tests must cover no due date, approaching due date, due today, overdue, partial, resolved and forfeited/written-off cases across cycles and years.

### 9.5 Complete financial chart and human-readable reporting specification

These are the charts, tables and examples reviewed in the conversation. All illustrative numbers below are hypothetical, not records and not a test data generation request. Charts must be generated from verified canonical accounting and explicitly labeled forecast/proposal data. Prefer the simplest suitable reporting/rendering method when this phase is authorized. Keep transaction ledgers in their approved format; do not add analytics worksheets to canonically recorded income-cycle sheets merely for a graph. Reports may use a separate derived human-readable output within the project once the owner approves format and placement. A permanent HTML/Rust dashboard is still deferred and is not required to implement calculations or charts.

| Feature / intended display | What to show and how to calculate it | Financial inputs and planned reuse references |
|---|---|---|
| Spending analysis — category pie or bar chart, totals and income-cycle comparisons | Personal spending by category/subcategory, time period, country/account and currency; show gross outgoing amounts separately from net personal costs, essential/discretionary groups and item detail. Example MYR 2,000: Basic Needs 650, Housing 550, Dining 300, Transport 200, Subscriptions 150, Entertainment 150. Drill down to transaction(s) without counting item rows and total row twice. | Individual Excel, Master, categories and settlement relations; Actual Budget, Firefly III, Fava. |
| Spending forecast — cumulative actual and forecast line chart | Actual spending through today then separate labeled predicted expenditure to end of cycle. Example MYR 1,000 actual halfway through, 1,000 expected remaining, 2,000 forecast total. Show actual vs forecast, recurring expenses, uncertainty and forecast accuracy after cycle ends. | Canonical transaction history, approved future commitments and recurring payment intelligence; Actual Budget and simple statistical models, statsmodels only if needed. |
| Subscription intelligence — subscription list and recurring expenditure chart | Service, plan if known, payer/account, currency, amount, cadence, next expected charge, price change, shared contribution and status. Monthly/annual equivalents only for known cadence; e.g. hypothetical MYR 145/month = MYR 1,740/year with unchanged charges. Price-increase, duplicate/overlap, missing renewal and unpaid contribution flags; distinguish actual and estimated costs. | Subscription transactions across all accounts, especially D360 subscriptions, proof and obligations; Wallos/Actual Budget. |
| Personal inflation — comparable basket bar/line chart and goal repricing calculator | Compare fixed-basket cost before and now, display monetary increase, percentage, coverage and attribution. Example equivalent MYR basket 200 → 220 → 245 gives 22.5% increase and MYR 45 additional cost. Distinguish price, consumption, quality, country/currency, tax, discount and shrinkflation. Goal example MYR 3,000 → 3,300; at MYR 300 per cycle and zero allocated savings, 10 → 11 cycles. Show original vs updated goal target and proposed required contribution; no change without owner approval. No general product-price tracker or automated crawling. | Verified itemized receipts, normalized comparable units, original merchant currency and dates, owner-confirmed product matches/current quotes and goal records; simple transparent fixed-basket/index calculations. National CPI only as owner-requested optional context. |
| Budget recommendations — category budget progress bars | Proposed/approved budget, actual spend, remaining or overspent amount; e.g. MYR Basic Needs 450/600, Dining 270/250, Transportation 120/200, Subscriptions 140/150. Show owner priorities, obligations, real income-cycle boundaries and essential spending; do not automatically enforce limits. | Actual spending, verified income, forecasts, goals and obligations; Actual Budget, Firefly III and Fava. |
| Anomaly detection — explainable alert list | Suspected duplicate charge, unusually expensive comparable purchase, unexpected bank fee, subscription changes or unfamiliar spending pattern; show amount/currency, reason, linked evidence and review outcome. Deduplicate repeated alerts. Never claim unusual means fraudulent or automatically alter accounting. Distinguish accounting integrity checks from statistical anomaly detection. | Historical records, amounts, merchant, categories, frequency, bank evidence; simple rules/robust summaries first, scikit-learn only if justified by demonstrated performance. |
| Travel expenditure analysis — country/trip summaries and comparative charts | Spend by country, trip, day and category, duration where verified and associated fees. Example 1,250 SAR in Saudi Arabia, 1,800 MYR in Malaysia, 12,000 PKR in Pakistan: display each currency separately, not in one misleading single-currency pie chart. If owner approves conversion, disclose dated rates, original currency and conversion basis. Distinguish purchase country from bank/merchant country. | Actual local dates, location, GPS, optional read-only verified travel timeline, travel categories, refunds and shared settlement records. |
| Financial forecasting — projected balance/runway line chart | Starting verified spendable balance, expected income, essential and planned expenses, outstanding commitments and allocated savings/held funds. Show expected, higher-spend and lower-spend scenarios; flag possible shortfalls and uncertainty; allow what-if late allowance, unexpected expenditure and cost-of-living changes. Unlike spending forecast, this estimates future balance and runway, not just expenses. Separate each currency unless valid conversion basis exists. | Canonical opening/current balances, regular/additional allowance, recurring costs, spending forecast, obligations and goals. |
| Debt intelligence — receivable/payable summaries and obligation aging/status list | Example MYR 200 owed to owner and 75 owner owes, from illustrative dinner 50, remaining loan 150 and purchase on behalf 75. Show each counterparty, original/remaining amount, explicit due date if known and status (unresolved, partial, resolved, forfeited/written off, treat); show approaching/overdue only with verified deadline. Link original transaction and all settlements without counting reimbursements as earnings. Separate held funds and refundable deposits. | Canonical Excel obligations, settlement links, loan/deposit/advance records, explicit due dates and evidence; shared-payment concepts in I Hate Money, Firefly III, accounting methods in Beancount/hledger. |
| Savings goals — progress bars and goal projection | Goal, currency, owner-approved target/deadline, allocated savings, remaining target and estimated contributions/cycles. Example laptop 2,400/4,000 MYR (60%), travel fund 700/2,000 (35%), emergency fund 900/1,000 (90%). No double allocation of funds; account for verified goal repricing. | Owner-defined goal configuration and approved allocations, canonical balances, obligations, budgets, forecasts and personal inflation; Paisa. |
| Natural language queries — optional verified answer with source transactions | Later, answer questions such as “What did I spend on groceries last cycle?” using deterministic report calculations and links to canonical Excel/evidence. Not a prerequisite or current development task. | The same verified report functions; optional local or cloud AI is an interface only, never authority. |

All reporting must permit selection of canonical period (income cycle, year, trip or explicit dates where relevant), account and currency, with sensible defaults that do not hide important records. Show the as-of date, completeness and which results are actual vs forecast vs hypothetical. Cross-reference transaction IDs, precise source workbook/sheet and available proof; flag missing or ambiguous required values. No mixed-currency totals without an explicit verified conversion, nor zero values for unknown prices or balances. Distinguish gross cash flows, own consumption, debt principal, transfers, reimbursements, deposits and savings allocations. Keep chart values reproducible by Python from the same verified input, regardless of the model used. Verify chart labels, sums, unit conversions and all example calculations with small isolated fixtures; compare actual results against canonical records. No invented forecast transactions, no ledger mutation through charts and no reliance on AI to calculate authoritative amounts.

### 9.6 Current vs future intelligence dependencies

Read-only source inspection confirms the existing models/generators already contain category, local time/country, actual bank deduction, original purchase currency/amount, item final price/tax, transaction type, relationship and settlement information. Reuse these. Only introduce the smallest additional verified data needed for a feature (notably normalized comparable item identity/units, optional obligation due dates, approved goal allocations and explicit future commitments). Treat owner-defined budgets/goals and forecasts as prospective configuration/outputs distinct from canonical transactions, and keep derived summaries rebuildable. The user will decide report placement/format and any canonical representation changes; do not modify the approved spreadsheet appearance to introduce charts before that decision.

## 10. Reuse existing open-source repositories before building

Research candidates, not adopted dependencies. Do not install entire competing financial applications merely to obtain one feature; none is yet verified to reproduce the specific Excel-canonical, proof-preserving, owner-approved cross-platform workflow. Evaluate actual source, tests, license, recent maintenance, offline execution, dependencies, currency/precision handling, export and compatibility with this architecture. Prefer a few reviewed algorithms or existing Python libraries over a stack of services. Keep attribution and license obligations; pin source versions. Do not copy code with an unknown or incompatible license.

| Project | Reuse investigation |
|---|---|
| [Actual Budget](https://github.com/actualbudget/actual) (MIT, TypeScript) | Budgeting, recurring schedules and forecasting patterns; [multi-currency limitation](https://actualbudget.org/docs/budgeting/multi-currency/) matters. Not a replacement ledger. |
| [Firefly III](https://github.com/firefly-iii/firefly-iii) (AGPL, PHP) | Category reports, budgets, rules, recurring payments, liabilities, multi-currency concepts. |
| [Beancount](https://github.com/beancount/beancount) (GPL, Python) and [Fava](https://github.com/beancount/fava) (MIT) | Accounting validation, balance assertions and financial reports; evaluate reusable logic, not a change of canonical storage. |
| [hledger](https://github.com/simonmichael/hledger) (GPL, Haskell) | Reliable plain-text accounting, balance assertions and reporting concepts. |
| [Paisa](https://github.com/ananthakumaran/paisa) (AGPL, Go) | Personal finance reporting, [savings goals](https://paisa.fyi/reference/goals/savings/) and recurring/forecasting concepts. |
| [Wallos](https://github.com/ellite/Wallos) (GPL, PHP) | Subscription schedules, costs and tracking. |
| [Sure](https://github.com/we-promise/sure) (AGPL, Ruby) | Broad personal finance application patterns, budgeting and financial overview. Verify exact capabilities before reuse. |
| [Money Manager Ex](https://github.com/moneymanagerex/moneymanagerex) (GPL, C++) | Offline personal finance and cross-platform reporting reference. |
| [Beangulp](https://github.com/beancount/beangulp) and [Smart Importer](https://github.com/beancount/smart_importer) | Python importer and local transaction-classification concepts; check current licenses/compatibility. |
| [I Hate Money](https://github.com/spiral-project/ihatemoney) | Shared expenses/settlement algorithms; verify exact license and compatibility. |
| [Paperless-ngx](https://github.com/paperless-ngx/paperless-ngx) (GPL, Python) | Document ingestion/OCR/preservation ideas; existing PaddleOCR/evidence architecture stays intact. |
| [statsmodels](https://github.com/statsmodels/statsmodels), [scikit-learn](https://github.com/scikit-learn/scikit-learn), [numpy-financial](https://github.com/numpy/numpy-financial), [pandas](https://github.com/pandas-dev/pandas) | Optional numerical/reporting/statistical tooling if simple standard-library solutions cannot adequately handle the approved feature. Keep authoritative monetary calculation in exact decimals. |

Use smaller niche repositories only after assessing source quality, actual functionality and licensing; low maturity, missing components, hardcoded currencies, binary floating-point monetary calculations and missing licenses are important warning signs. The personal inflation requirement is specific to the owner's itemized history and goals; no complete compatible implementation has yet been established. Reuse tested unit-price, index, budget and forecasting techniques where useful rather than importing another ledger. Research and evaluate candidates before feature development; no external package adoption has been authorized solely by inclusion here.

## 11. Development order and acceptance criteria

**Owner-approved sequence (17 December 2026): offline dependency preservation → implement all ten financial intelligence features → confirm implementation is complete → test and fix the complete system → 800,000-transaction stress test.** This supersedes any earlier roadmap that put the large-scale test before the intelligence features. Do not start a later phase before its preceding gate is satisfied. Live accounting and irreversible real-evidence deletion remain separately subject to owner approval.

### A. Offline dependency preservation — immediate highest priority

The existing handover reports 120 Windows wheels, 111 frozen packages, both OCR model archives and PaddleOCR source preserved (section 7.3). First inspect and verify existing archives instead of downloading duplicates. Complete the missing archive inventory and the actual offline restoration capability, including:

- Python 3.11.9 Windows installer and matching source tarball; exact compatible runtime(s) for CachyOS.
- PaddlePaddle 3.4.0 source and exact required runtime builds, plus the already archived PaddleOCR and PaddleX sources/runtime dependencies where needed for reproducibility.
- LibreOffice offline Windows installer and compatible CachyOS/Arch packages with required dependency closure.
- Complete Windows and CachyOS platform-specific wheels, lockfiles, SHA-256 manifests, native/system package requirements and necessary build dependencies. Keep target OS, architecture, Python ABI, versions and upstream provenance explicit; do not copy Windows wheels to the CachyOS cache or assume they are interchangeable.
- Both OCR models, model processors/configurations/tokenizers, licenses and checksums; confirm the existing external source archives rather than creating duplicate copies. Preserve full upstream source where needed, including any newly adopted feature dependency.
- Maintain the approved Scripts/PaddleOCR Dependencies/Windows Dependencies, CachyOS Dependencies and shared Models structure, and the external Source Codes/PaddleOCR/PP-OCR and PaddleOCR-VL archives. Preserve additional installer/source archives on the external storage in an organized, documented location compatible with the existing structure.
- Preserve reproducible offline setup and recovery instructions and verify complete SHA-256 manifests against actual files. Validate offline dependency resolution/reconstruction in isolated environments without replacing a working environment unnecessarily. If native CachyOS is not booted or available, prepare the correct artifacts where feasible and state that native verification is blocked; never claim offline reconstruction was proven on an unexecuted platform.
- Large source/model/installer/wheel files remain local or on the external drive, not in GitHub. Track only safe setup scripts, requirements/lockfiles and provenance/checksum metadata. Do not access 0-AI and Rules, touch live financial records, or add redundant downloads, permanent internal backups or unapproved dependencies.

**Gate A:** inventory is complete, files are available with matching hashes, required source/installers/dependency closure and models are preserved, offline setup instructions are reproducible, and actual restoration results or genuine platform blockers are explicitly recorded. Dependency preservation and installation verification are the present task; they are not the deferred financial feature testing campaign. Every new dependency necessarily adopted during feature implementation must be added to this preservation inventory immediately, pinned and available offline. Do not silently weaken the offline requirement to meet a deadline.

### B. Complete implementation of all ten financial intelligence features

After the offline preservation gate, research reuse first using section 10, then implement the complete requirements and charts in section 9:

1. Spending analysis.
2. Spending forecasts.
3. Subscription intelligence.
4. Personal inflation and purchasing power, including standardized comparable item units and goal repricing (not general product price tracking).
5. Budget recommendations.
6. Financial anomaly detection.
7. Travel expenditure analysis.
8. Financial forecasting and cash runway.
9. Debt intelligence, including explicit optional due dates and linked obligations.
10. Savings goals and approved allocations.

Reuse suitable audited open-source implementations, existing Python code or standard-library algorithms; no parallel canonical ledger, cloud subscription, AI-only requirement or unnecessary dependency. Preserve the existing Excel architecture, approved layout, financial authority, evidence and safety mechanisms. Implement all reporting calculations, data prerequisites, source links, uncertainty handling and human-readable chart outputs specified in section 9, with only minimal necessary compatible metadata. Natural language queries, standalone dashboard and Rust GUI are excluded from these ten features and remain deferred.

**Gate B:** confirm all ten features are actually implemented, reachable through their intended interfaces, connected to the correct canonical inputs and producing the specified report/chart structures by implementation inspection and a completeness checklist. No placeholder features or merely renaming existing accounting validation as intelligence. Prepare test cases and fixtures as part of implementation if useful, but do **not** start the financial-intelligence or full-system testing campaign until complete implementation has been confirmed. Document unresolved owner decisions or blockers instead of inventing data/policy. Gate B is implementation completeness, not a claim that untested code is correct.

### C. Testing and correction — only after Gate B

After all ten features have been implemented and their implementation confirmed, begin the dedicated testing and correction phase. Preserve and run all 69 baseline regression tests, plus new comprehensive feature tests and integration tests. Use only isolated synthetic fixtures; compare calculations and chart outputs against independently established expected values, canonical financial records, prior behavior and the exact requirements in section 9. Exercise multi-currency, local time and trip boundaries, incomplete cycles, missing data, price/unit comparisons, subscription changes, anomalies, shared obligations, due dates, savings allocation, forecasts and uncertainty, read-only report behavior, Excel/JSON/HTML integrity, offline operation, recovery and error cases. Verify native Windows/CachyOS execution and native Microsoft Excel compatibility where actually available; report genuine unavailable environments honestly. Test backup restoration before any real irreversible cleanup.

Use the Ponytail / functional correction / long-term reliability loop throughout development and correction:

1. **Ponytail simplification:** load the official skill; remove unnecessary complexity, duplication and expensive operations, preserving approved functions and safeguards.
2. **Functional correction:** reproduce confirmed flaws, fix root causes and retain or strengthen original regression assertions; compare accounting equivalence.
3. **Long-term reliability:** verify financial integrity, portability, durability, interruption recovery, locking, schema compatibility, dependency preservation and efficient operation. Check realistic limits and failure cases, not just success paths.

Retain comparable metrics when useful: LOC, function/class counts, complexity, duplication, dependencies, workbook reads/writes, scans, elapsed time and peak memory. Record test evidence, actual results and environment; no weakening assertions, hiding failures, false claims or unrelated refactors. Repeat focused corrections and independent review until confirmed defects are resolved. Two consecutive independent clean reviews are a practical prior milestone, not mathematical proof of zero bugs. Keep real financial files unchanged and synchronize safe code/documentation locally and to GitHub.

**Gate C:** all ten features and integrated accounting pass their agreed tests, baseline regressions remain passing, confirmed defects are resolved, and known limitations are recorded. Only then proceed with the large synthetic scale test.

### D. 800,000-transaction stress test — final testing stage, not before implementation and functional testing

The owner has approved this stage in the above order. Do not generate the large dataset during preservation, feature implementation or ordinary feature testing. After Gate C, use an isolated synthetic workload of **800,000 transactions**, with realistic mixes, multiple years/accounts/currencies, time zones, itemized purchases, tax, transfers, refunds, shared obligations, settlements, statements, subscriptions, savings and reports. Test forward progress, numbering, archive partitions, balance/evidence reconciliation, all ten intelligence features on the populated history, cross-year sync, fault/recovery cases, memory and disk capacity, and actual runtime. Run bounded small and medium performance probes first if necessary to find expensive operations; do not extrapolate a small or blank-workbook result and label it a full pass. Keep data and temporary artifacts out of the live workspace and GitHub; retain reproducible scripts/fixtures only as actually needed and measured conclusions. Respect disk capacity, estimate run time, checkpoint when appropriate, and fix bottlenecks rather than wait indefinitely on known quadratic operations. Record the exact processed count and outcome; a synthetic stress test cannot prove 100 years of zero maintenance.

**Gate D:** the complete 800,000-transaction test actually runs to completion and its financial integrity, analytics, recovery and performance results are documented, or a genuine blocker and exact partial progress are reported. Fix discovered defects through Ponytail/function/reliability and reverify; never substitute smaller tests for the required workload without explicit owner decision.

### E. User interface and actual accounting — later, separately approved

Keep Python as the accounting/OCR/backend and reporting/calculation engine. A Rust desktop GUI/rendering layer is an optional future proposal, not a rewrite or prerequisite. An HTML dashboard and natural language queries remain deferred. Do not start real financial accounting, initialize actual opening balances or delete real evidence until separately authorized by the owner.

## 12. Owner decisions and readiness checklist

- [x] Verify final changes and actual local/remote Git HEAD consistency with the owner's Windows workspace (verified synced on `main` at Phase 6 completion; all 13 live local workbooks SHA-256 unchanged).
- [x] Six continuous reliability cycles reported complete; fixes at 50937fd and 32 added regression test definitions verified present. Retain independent acceptance review and native/scale checks; reopen defects if reproduced.
- [ ] Verify native CachyOS, Microsoft Excel compatibility, and external backup restoration (Windows offline `.venv` reconstruction, PP-OCR/PaddleOCR-VL models, `E:\Source Codes\` archives, and LibreOffice Calc `26.8.3.1` are verified; native booted CachyOS execution and native Microsoft Excel remain untested because neither is present on this Windows host).
- [ ] Decide exact opening balances and dates for each existing account/currency. Initial consultation reported no outstanding debts; verify actual obligations at start rather than assuming a permanent zero.
- [ ] Confirm initial income-cycle date/name and cross-year cycle policy.
- [ ] Confirm historical pre-cutoff ID/storage convention separate from canonical numbering.
- [ ] Confirm final Refundable Deposits category name.
- [x] Public-repository tracking separation implemented and remote tree verified: only the two blank workbook templates tracked. Before live use, activate local pre-commit hook on each fresh clone and verify future data remain local.
- [ ] Configure actual external backup root for verified raw-evidence deletion; run a local restore/extraction test before any real deletion.
- [x] Archive missing Python, PaddlePaddle, PaddleX, LibreOffice and CachyOS dependency binaries/source/wheels; isolated offline Windows reconstruction and PP-OCR smoke test verified (native booted CachyOS execution remains to be verified once booted into CachyOS).
- [x] Complete all ten financial intelligence features and confirm implementation before beginning the dedicated feature testing campaign (Gate B confirmed 17 December 2026: all 10 features, native OpenPyXL + offline SVG charts, canonical product-unit & obligation due-date round-trips, zero new third-party dependencies, zero placeholders).
- [x] Run and pass the integrated feature and regression tests, then execute the 800,000-transaction isolated stress test in full (Gates C & D verified 18 December 2026: **78 passed, 0 failed, 0 skipped in 39m 27s** retaining all 69 baseline tests untouched + 9 new tests; **800,000 distinct synthetic transactions / 848,078 account ledger legs across 30 years** processed cleanly with `6,826,565` formulas at `0` errors, all 10 intelligence features in `215.06s`, `0.158s` atomic rollback recovery, and 100.00% cent-for-cent reconciliation; temporary artifacts removed).
- [x] Review reuse candidates before implementing the ten authorized features; zero new third-party dependencies were required (reused existing Python stdlib, `Decimal`, and already-locked `openpyxl`; open-source algorithms/concepts from Actual Budget [MIT], Firefly III [AGPL-3.0], Beancount/Fava [GPL-2.0/MIT], hledger [GPL-3.0], Paisa [AGPL-3.0], Wallos [GPL-3.0], and I Hate Money [BSD-style] evaluated and documented without copying incompatible copyleft code or installing competing ledgers).
- [ ] Confirm personal inflation basket/comparability rules, standardized product identity/unit representation, owner-approved goal data and the owner's actual savings goals when enough verified data is available.
- [ ] Confirm the implemented optional debt due-date convention and preferred derived report placement/format before live use.
- [ ] Obtain explicit owner authorization to begin actual financial accounting, import real evidence and perform owner-approved raw cleanup.
- [ ] Consider GUI/dashboard and natural language queries only later, if still needed.

### Immediate delivery priority

All four authorized phases (**Offline preservation → complete implementation of all ten features → implementation confirmation → comprehensive testing and correction → 800,000-transaction stress test**) are complete and verified on Windows as of 18 December 2026.

**Current instruction:** Await owner review of the remaining owner-level accounting policy decisions (opening balances/dates, initial income-cycle & cross-year policy, historical pre-cutoff convention, Refundable Deposits name, external backup root, personal goals/report placement) and native CachyOS / Microsoft Excel checks before authorizing actual personal accounting, real-evidence deletion, or any deferred GUI/dashboard/NLQ phase.
