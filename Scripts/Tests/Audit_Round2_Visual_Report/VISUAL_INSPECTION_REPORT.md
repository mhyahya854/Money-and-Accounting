# Audit Round 2 — Synthetic Visual Inspection & LibreOffice Calc Report

> **Note:** All workbooks and screenshots below were generated strictly from synthetic test data inside an isolated temporary sandbox. Zero actual personal transactions exist in the live repository.

## LibreOffice Calc Recalculation & Manual Usability Verification

- **LibreOffice Binary:** `C:\Program Files\LibreOffice\program\soffice.exe`
- **Maybank 2026.xlsx:** `ok=True`, `libreoffice_checked=True`, `formula_count=57`, Final Cycle 2 Balance = `4,175.80 MYR`
- **Touch 'n Go 2026.xlsx:** `ok=True`, `libreoffice_checked=True`, `formula_count=9`, Cycle 2 Carry-Forward Balance = `250.00 MYR`
- **Master Records 2026.xlsx:** `ok=True`, `libreoffice_checked=True`, `formula_count=57`, Sheets = `['25 Dec 2026 - 25 Jan 2027', '26 Jan 2027 - 25 Feb 2027']` (chronologically sorted)
- **Manual Editability Without Python/AI:** Editing `Tx 02` total (`+10.00 MYR`) directly inside `Maybank/2026/2026.xlsx` automatically recalculated every downstream running balance and cross-sheet Cycle 2 carry-forward (`4,175.80` -> `4,165.80 MYR`) in LibreOffice Calc with zero formula errors.

## Representative Workbook Screenshots

### 01_Maybank_2026_page1

![01_Maybank_2026_page1](./01_Maybank_2026_page1.png)

### 01_Maybank_2026_page2

![01_Maybank_2026_page2](./01_Maybank_2026_page2.png)

### 01_Maybank_2026_page3

![01_Maybank_2026_page3](./01_Maybank_2026_page3.png)

### 02_TouchNGo_2026_page1

![02_TouchNGo_2026_page1](./02_TouchNGo_2026_page1.png)

### 02_TouchNGo_2026_page2

![02_TouchNGo_2026_page2](./02_TouchNGo_2026_page2.png)

### 03_Master_2026_page1

![03_Master_2026_page1](./03_Master_2026_page1.png)

### 03_Master_2026_page2

![03_Master_2026_page2](./03_Master_2026_page2.png)

### 03_Master_2026_page3

![03_Master_2026_page3](./03_Master_2026_page3.png)

### 04_Account_Registry_page1

![04_Account_Registry_page1](./04_Account_Registry_page1.png)

### 04_Account_Registry_page2

![04_Account_Registry_page2](./04_Account_Registry_page2.png)
