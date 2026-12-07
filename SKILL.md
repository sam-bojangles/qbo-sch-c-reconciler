---
name: qbo-sch-c-reconciler
description: Converts QuickBooks Online (QBO) 'Prep for taxes' workpaper packs into audited Form 1040 Schedule C cash-basis tax workpapers. Features whole-dollar accounting formatting ($#,##0;($#,##0);"-"), universal 31-line Schedule C master mapping, full 10-line Schedule M-1 Book-to-Tax Reconciliation on Tab 2 (with dedicated lines for 50% meals IRC § 274(n), book vs tax Form 4562 depreciation, interest reclassification, standard mileage, home office, etc.), live Part III COGS (Line 42 -> Line 4) and Part V Other Expenses (Line 48 -> Line 27a) formulas, and loud out-of-balance alerting. Strictly enforces human-only Step 1 (no AI QBO access).
---

# QBO to Form 1040 Schedule C Book-to-Tax Reconciler

This skill guides and automates the preparation of audited Form 1040 Schedule C cash-basis tax workpapers from QuickBooks Online (QBO) "Prep for taxes" (formerly ProConnect Books-to-Tax) export packs.

---

## 1. Safety & Architecture Mandates

- **Step 1 is Strictly Human-Only**: The AI agent must **NEVER** attempt to access, scrape, or authenticate into QuickBooks Online (QBO). The practitioner exports the "Prep for taxes" workbook pack from QBO and places it into a local workstation folder.
- **Strict Local Execution**: All parsing, calculations, and Excel workbook generation execute locally offline on the workstation via `qbo_sch_c_reconciler.py` or the desktop GUI app `qbo_sch_c_app.py`.
- **Whole-Dollar Accounting Standard**: All monetary figures are rounded to the nearest whole dollar and formatted in Excel accounting style `_($* #,##0_);_($* (#,##0);_($* "-"_);_(@_)` to match IRS tax return conventions.
- **Universal Line Structure**: The lead sheet always displays **all 31+ statutory Schedule C lines** (Lines 1 to 31, including Part I Income, Cost of Goods Sold Line 4, Part II Expenses, and Part V Other Expenses) even if an account has a `$0` balance.
- **Positive Returns & Allowances**: Line 2 Returns and Allowances is displayed as a positive deduction, with Line 3 Balance calculated dynamically as `=Line 1 - Line 2`.
- **Loud Out-of-Balance Alerting**: Any non-zero variance between the Lead Sheet Net Profit and the M-1 Reconciliation Waterfall is flagged prominently in the terminal and formatted in **BRIGHT RED** (`#FFC7CE` / `#9C0006`).
- **Privacy Preservation**: No client financial records, transaction details, or tax numbers may be transmitted to external cloud services or APIs.

---

## 2. Tab 2: Standard Schedule M-1 Reconciliation Structure

Tab 2 provides the statutory 10-line Schedule M-1 book-to-tax waterfall so practitioners can review automatic adjustments or drop in manual adjustments:

### PART I — ADDITIONS TO BOOK INCOME
* **Line 1**: Net Income (Loss) per Books (from QBO Cash-Basis P&L / Lead Sheet Line 31 Book)
* **Line 2a**: Income Subject to Tax Not Recorded on Books (IRC § 451 — prepaid customer deposits)
* **Line 2b**: Other Taxable Income Not on Books (IRC § 61)
* **Line 3a**: 50% Non-Deductible Meals (IRC § 274(n) — automatic statutory 50% disallowance)
* **Line 3b**: 100% Non-Deductible Entertainment (IRC § 274(a))
* **Line 3c**: Fines, Penalties & Political Expenses (IRC § 162(f))
* **Line 3d**: Book Depreciation over Tax Depreciation (when book > tax)
* **Line 3e**: Self-Employed Health Insurance (IRC § 162(l) — reclassified to Form 1040 Schedule 1, Line 17)
* **Line 3f**: Owner Personal Expenses & Non-Deductible Draws (IRC § 262)
* **Line 3g**: Other Non-Deductible Book Expenses
* **Line 4**: **TOTAL ADDITIONS** `[Formula: =Line 1 + SUM(Line 2a:Line 3g)]`

### PART II — SUBTRACTIONS FROM BOOK INCOME
* **Line 5a**: Non-Business Interest Reclassified to Schedule B (IRC § 61 — removes bank interest from Sch C / SE tax)
* **Line 5b**: Non-Taxable Income & Grants Recorded on Books (IRC § 101/108)
* **Line 6a**: Tax Depreciation over Book Depreciation (Form 4562 MACRS / § 179 / Bonus depreciation excess)
* **Line 6b**: Standard Mileage Deduction (IRC § 274(d) — excess over actual vehicle expenses)
* **Line 6c**: Business Use of Home Deduction (IRC § 280A — Form 8829 or Simplified method, Line 30)
* **Line 6d**: Other Statutory Deductions Not on Books
* **Line 7**: **TOTAL SUBTRACTIONS** `[Formula: =SUM(Line 5a:Line 6d)]`

### PART III — RECONCILED TAXABLE NET PROFIT
* **Line 8**: **TAXABLE NET PROFIT (Schedule C Line 31)** `[Formula: =Line 4 - Line 7]`
* **Audit Tie-Out**: Compares Lead Sheet Line 31 to M-1 Line 8. Cell displays `TIED OUT TO PENNY ($0 VARIANCE)` or flashes `*** OUT OF BALANCE: $X — INVESTIGATION REQUIRED ***`.

---

## 3. Workflow Procedures

### Step 1: Human Practitioner Export (Manual)
1. In QuickBooks Online Accountant, open client company.
2. Navigate to **Books to Tax** / **Prep for taxes**.
3. Verify accounting method is **Cash**.
4. In upper-right corner, click **Export** → **Export workpapers to Excel (.zip)**.
5. Extract the zip file into your local client directory.

### Step 2: Execution Options (Local & Offline)

#### Option A: Desktop App (GUI)
1. Run in PaletteShell: `Start-QBO-Sch-C-Reconciler`
2. Or double-click `run_app.bat` from the reconciler skill folder.
3. Browse for the extracted client folder or `*Tax_mapping*.xlsx` file.
4. (Optional) Enter Form 4562 Tax Depreciation, Standard Mileage, or Home Office deduction.
5. Click **⚡ Run Reconciliation Workpaper**, then **📊 Open Workpaper in Excel**.

#### Option B: Terminal Command (CLI)
```powershell
python qbo_sch_c_reconciler.py -i "C:\path\to\Prep_For_Taxes_Folder"
```
*Optional flags:*
- Form 4562 Tax Depreciation: `--depr 4500`
- Standard Mileage: `--mileage 1250`
- Home Office Deduction: `--home-office 1500`

### Step 3: Review the Generated 3-Tab Workpaper
The tool generates `<ClientName>_Sch_C_Reconciliation_Workpaper.xlsx`:
1. **`Sch C Lead Sheet`**: Whole-dollar 31-line master map with live formulas linking Part III (Line 42 -> Line 4) and Part V (Line 48 -> Line 27a).
2. **`Book to Tax Reconciliation`**: Complete 10-line Schedule M-1 waterfall with audit tie-out.
3. **`Account Mapping & Adjustments`**: Complete General Ledger account-level Dr/Cr audit trail.
