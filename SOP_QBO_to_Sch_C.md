# Standard Operating Procedure (SOP)
## QBO to Form 1040 Schedule C Book-to-Tax Reconciliation

**Document Version:** 4.0  
**Effective Date:** October 8, 2026  
**Audience:** Tax Preparers, Reviewers, and CPAs  
**Scope:** Sole Proprietorships & Single-Member LLCs (Cash Basis)

---

### 1. Purpose & Standards
This SOP governs the conversion of QuickBooks Online (QBO) "Prep for taxes" workpaper packages into audited Form 1040 Schedule C tax workpapers. The standard requires:
- **Whole-Dollar Accounting Format**: All numbers rounded to nearest integer with accounting format `_($* #,##0_);_($* (#,##0);_($* "-"_);_(@_)`.
- **Universal 31-Line Master Lead Sheet**: Every line from Line 1 to Line 31 always displayed, even if `$0`.
- **Positive Returns & Allowances**: Line 2 displayed positive, subtracted from Line 1 to calculate Line 3 Balance.
- **Statutory Schedule M-1 Reconciliation**: Full 10-line waterfall on Tab 2 for additions (50% meals, entertainment, penalties, book depreciation) and subtractions (non-business interest, Form 4562 tax depreciation, mileage, home office).
- **Zero-Variance Audit Standard**: Lead Sheet Line 31 and M-1 Line 8 must balance to `$0` variance.

---

### 2. Privacy & Security Rules (Human-in-the-Loop)
1. **No AI Access to QBO**: Practitioners must manually export the workpaper pack from QBO Accountant. AI tools and agents are strictly forbidden from logging into client QBO accounts.
2. **Local Workstation Processing**: All tax adjustments and Excel workpaper generation are performed offline using `qbo_sch_c_reconciler.py` or the desktop GUI app `qbo_sch_c_app.py`. Client figures never touch external LLM cloud APIs.

---

### 3. Step-by-Step Procedure

#### Phase 1: Manual QBO Workpaper Export (Human Practitioner)
1. In QuickBooks Online Accountant, open client company.
2. Navigate to **Books to Tax** / **Prep for taxes**.
3. Verify accounting method is **Cash**.
4. In upper-right corner, click **Export** → **Export workpapers to Excel (.zip)**.
5. Extract the zip file into your local client directory.

#### Phase 2: Launching the Reconciler

**Option 1: PaletteShell / Desktop GUI App**
- Command in PaletteShell: `Start-QBO-Sch-C-Reconciler`
- Or launch `run_app.bat` from the reconciler skill folder.
- Browse to the client folder or `*Tax_mapping*.xlsx` file.
- (Optional) Enter Form 4562 Tax Depreciation, Standard Mileage, or Home Office deduction.
- Click **⚡ Run Reconciliation Workpaper**, then **📊 Open Workpaper in Excel**.

**Option 2: Terminal Command (CLI)**
```powershell
python qbo_sch_c_reconciler.py -i "C:\path\to\Prep_For_Taxes_Folder"
```
*Optional CLI flags:*
- `--depr 4500` (Form 4562 Tax Depreciation)
- `--mileage 1250` (Standard Mileage Deduction)
- `--home-office 1500` (Business Use of Home Deduction)

#### Phase 3: Reviewing the 3-Tab Audited Workpaper
1. **Tab 1: `Sch C Lead Sheet`**
   - Verify Column C reflects Unadjusted Book balances (Line 2 Returns shown positive).
   - Verify Column D shows adjustments (50% meals disallowance, contractor reclasses, interest removal).
   - Confirm Column E (`=C + D`) represents final tax return inputs.
   - Part III COGS (Line 42) feeds Line 4; Part V Other Expenses (Line 48) feeds Line 27a.
2. **Tab 2: `Book to Tax Reconciliation`**
   - Verify Schedule M-1 structure:
     * Line 1: Book Net Income
     * Line 4: Total Additions (3a Meals, 3b Entertainment, 3c Penalties, 3d Book Depr)
     * Line 7: Total Subtractions (5a Interest to Sch B, 6a Tax Depr Form 4562, 6b Mileage, 6c Home Office)
     * Line 8: Taxable Net Profit (Line 4 minus Line 7)
   - Confirm Out of Balance Variance shows `$0` in Green.
3. **Tab 3: `Account Mapping & Adjustments`**
   - Full trial balance detail mapping every QBO account with debit/credit audit trail.

---

### 4. Quality Control & Sign-Off Checklist
- [ ] QBO cash basis verified.
- [ ] Bank interest removed from Schedule C and confirmed on Schedule B Line 2.
- [ ] 50% meals disallowance confirmed on Line 24b and M-1 Line 3a.
- [ ] 1099 contractor expenses verified on Line 11 (not Line 26).
- [ ] Returns and allowances positive on Line 2; Line 3 Balance correct.
- [ ] Form 4562 depreciation entered (if applicable) on Line 13 and M-1 Line 6a.
- [ ] Out of balance variance confirmed at `$0` (Green Banner).
- [ ] Workpaper saved in client permanent engagement binder.
