# QBO to Schedule C Reconciler

Offline tool for converting a QuickBooks Online **"Prep for taxes"** workpaper export into an audited Form 1040 Schedule C workpaper.

The tool:
- Maps QBO accounts to the universal 31-line Schedule C structure
- Produces whole-dollar workpaper amounts
- Creates a 10-line book-to-tax reconciliation
- Links COGS and other expenses to the lead sheet
- Adds out-of-balance alerts
- Keeps client workpaper processing on the local workstation

## Requirements

- Windows
- Python 3.10 or newer
- Microsoft Excel for reviewing the generated workbook
- `openpyxl`

Install the dependency:

```powershell
python -m pip install -r requirements.txt
```

## Run the Desktop App

```powershell
.\run_app.bat
```

Or run it directly:

```powershell
python qbo_sch_c_app.py
```

## Run from the Terminal

```powershell
python qbo_sch_c_reconciler.py -i "C:\path\to\Prep_For_Taxes_Folder"
```

Optional adjustments:

```powershell
python qbo_sch_c_reconciler.py -i "C:\path\to\Prep_For_Taxes_Folder" --depr 4500 --mileage 1250 --home-office 1500
```

## Workflow

1. A practitioner manually exports the workpaper package from QuickBooks Online Accountant.
2. The tool processes the exported `Tax_mapping*.xlsx` file locally.
3. The practitioner reviews the generated three-tab workbook:
   - `Sch C Lead Sheet`
   - `Book to Tax Reconciliation`
   - `Account Mapping & Adjustments`

The AI or automation must not access or authenticate into client QBO accounts. See [SOP_QBO_to_Sch_C.md](SOP_QBO_to_Sch_C.md) for the operating procedure.

## Testing

The regression suite uses Hamilton-family mock personas only and contains no live client PII.

```powershell
python evals\eval_qbo_sch_c.py
```

## Privacy

Do not place client exports, generated workpapers, tax IDs, or transaction-level files in this repository. The repository defaults should remain free of client PII. Use mock data or synthetic fixtures for testing.
