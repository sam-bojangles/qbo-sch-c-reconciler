#!/usr/bin/env python3
"""
QBO to Schedule C — Regression Eval Suite
- Uses Hamilton mock personas exclusively (zero live client PII).
- Tests outcome + trajectory + boundary values + Excel formula generation + repeated-run stability.
- Zero external test dependencies (runs with stdlib unittest + openpyxl).
"""

import os
import sys
import time
import tempfile
import unittest
from decimal import Decimal
import openpyxl

REPO_DIR = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
if REPO_DIR not in sys.path:
    sys.path.insert(0, REPO_DIR)

import qbo_sch_c_reconciler as recon


def make_tax_mapping_xlsx(path, client_name, mapped_rows, unmapped_rows=None, sheet_name="Tax mapping"):
    """Helper to build a realistic QBO 'Tax mapping' workbook fixture."""
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = sheet_name
    ws["A1"] = client_name
    ws["A2"] = "1040 Schedule C"
    ws["A3"] = "CASH BASIS"
    ws["A4"] = "TAX LINE"
    ws["B4"] = "ACCOUNTS"
    ws["C4"] = "TOTAL"

    r = 5
    for tax_line, account, amount in mapped_rows:
        ws.cell(r, 1, tax_line)
        ws.cell(r, 2, account)
        ws.cell(r, 3, amount)
        r += 1

    if unmapped_rows:
        ws.cell(r, 1, "Not mapped")
        r += 1
        for account, amount in unmapped_rows:
            ws.cell(r, 2, account)
            ws.cell(r, 3, amount)
            r += 1

    wb.save(path)
    return path


def make_parsed(client_name, mapped_tuples, unmapped_tuples=None):
    """Build in-memory parsed_data matching parse_qbo_tax_mapping() output."""
    mapped = [
        {
            "raw_tax_line": raw_line,
            "account": acct,
            "amount": recon.round_curr(amt),
            "is_unmapped": False,
        }
        for raw_line, acct, amt in mapped_tuples
    ]
    unmapped = [
        {
            "raw_tax_line": "Not mapped",
            "account": acct,
            "amount": recon.round_curr(amt),
            "is_unmapped": True,
        }
        for acct, amt in (unmapped_tuples or [])
    ]
    return {
        "client_name": client_name,
        "form_type": "1040 Schedule C",
        "accounting_method": "CASH BASIS",
        "mapped_lines": mapped,
        "unmapped_lines": unmapped,
    }


class TestQboToSchCEvals(unittest.TestCase):
    """20 deterministic regression evals for QBO -> Schedule C reconciliation."""

    # --- Category 1: Rounding & Parsing (E01-E04) ---

    def test_E01_round_curr_whole_dollar_standards(self):
        self.assertEqual(recon.round_curr(1234.50), Decimal("1235"))
        self.assertEqual(recon.round_curr(1234.49), Decimal("1234"))
        self.assertEqual(recon.round_curr("$2,500.00"), Decimal("2500"))
        self.assertEqual(recon.round_curr("-450.50"), Decimal("-451"))
        self.assertEqual(recon.round_curr("--"), Decimal("0"))
        self.assertEqual(recon.round_curr(None), Decimal("0"))

    def test_E02_parse_qbo_tax_mapping_fixture(self):
        with tempfile.TemporaryDirectory() as tmp:
            xlsx_path = os.path.join(tmp, "Alexander_Hamilton_Tax_mapping.xlsx")
            make_tax_mapping_xlsx(
                xlsx_path,
                "Alexander Hamilton Consulting",
                mapped_rows=[
                    ("1, Gross receipts or sales", "Consulting Revenue", 125000.40),
                    ("24b, Meals", "Client Meals", 1800.60),
                ],
                unmapped_rows=[
                    ("Relay Checking", 42000),
                    ("Software Subscriptions", 950),
                ],
            )
            parsed = recon.parse_qbo_tax_mapping(xlsx_path)
            self.assertEqual(parsed["client_name"], "Alexander Hamilton Consulting")
            self.assertEqual(len(parsed["mapped_lines"]), 2)
            self.assertEqual(len(parsed["unmapped_lines"]), 2)
            self.assertEqual(parsed["mapped_lines"][0]["amount"], Decimal("125000"))
            self.assertEqual(parsed["mapped_lines"][1]["amount"], Decimal("1801"))

    def test_E03_missing_tax_mapping_sheet_raises(self):
        with tempfile.TemporaryDirectory() as tmp:
            xlsx_path = os.path.join(tmp, "Bad_Sheet.xlsx")
            make_tax_mapping_xlsx(
                xlsx_path,
                "Aaron Burr Advisory",
                mapped_rows=[("1, Gross receipts", "Revenue", 50000)],
                sheet_name="Profit and Loss",
            )
            with self.assertRaises(ValueError):
                recon.parse_qbo_tax_mapping(xlsx_path)

    def test_E04_suspicious_unmapped_pl_detection(self):
        parsed = make_parsed(
            "Eliza Hamilton Design",
            mapped_tuples=[("1, Gross receipts or sales", "Design Fees", 80000)],
            unmapped_tuples=[
                ("Relay Checking", 15000),
                ("Chase Ink Card", 3200),
                ("Owner's Pay & Personal Expenses", 20000),
                ("Software Subscriptions", 1450),
                ("Zero Balance Misc", 0),
            ],
        )
        res = recon.run_reconciliation(parsed)
        flagged = [u["account"] for u in res["suspicious_unmapped"]]
        self.assertEqual(flagged, ["Software Subscriptions"])

    # --- Category 2: Tax Line Classification (E05-E08) ---

    def test_E05_classify_strict_numeric_prefixes(self):
        self.assertEqual(recon.classify_qbo_tax_line("1, Gross receipts or sales"), "Line 1")
        self.assertEqual(recon.classify_qbo_tax_line("16a, Mortgage interest"), "Line 16a")
        self.assertEqual(recon.classify_qbo_tax_line("16b, Other interest"), "Line 16b")
        self.assertEqual(recon.classify_qbo_tax_line("20a, Rent - vehicles/machinery"), "Line 20a")
        self.assertEqual(recon.classify_qbo_tax_line("20b, Rent - other business property"), "Line 20b")
        self.assertEqual(recon.classify_qbo_tax_line("24a, Travel"), "Line 24a")
        self.assertEqual(recon.classify_qbo_tax_line("24b, Meals"), "Line 24b")
        self.assertEqual(recon.classify_qbo_tax_line("30, Expenses for business use of home"), "Line 30")

    def test_E06_classify_text_fallback_without_numbers(self):
        self.assertEqual(recon.classify_qbo_tax_line("Gross Receipts"), "Line 1")
        self.assertEqual(recon.classify_qbo_tax_line("Returns and Allowances"), "Line 2")
        self.assertEqual(recon.classify_qbo_tax_line("Cost of Goods Sold"), "Line 39")
        self.assertEqual(recon.classify_qbo_tax_line("Repairs & Maintenance"), "Line 21")
        self.assertEqual(recon.classify_qbo_tax_line("Legal and Professional Fees"), "Line 17")

    def test_E07_unrecognized_expense_defaults_to_line_27a(self):
        self.assertEqual(recon.classify_qbo_tax_line("Unusual Custom Bucket"), "Line 27a")

    def test_E08_rebates_and_cashback_stay_on_line_6(self):
        parsed = make_parsed(
            "Hercules Mulligan Tailoring",
            mapped_tuples=[
                ("1, Gross receipts or sales", "Tailoring Sales", 90000),
                ("6, Other income", "Credit Card Cash-Back Rewards", 1250),
                ("22, Supplies", "Fabric & Thread", 10000),
            ],
        )
        res = recon.run_reconciliation(parsed)
        self.assertEqual(res["tax_totals"]["Line 6"], Decimal("1250"))
        self.assertEqual(res["tax_totals"]["Line 7"], Decimal("91250"))
        self.assertEqual(res["variance"], Decimal("0"))

    # --- Category 3: Core Reconciliation Scenarios (E09-E14) ---

    def test_E09_alexander_hamilton_baseline_meals_50pct(self):
        parsed = make_parsed(
            "Alexander Hamilton Consulting",
            mapped_tuples=[
                ("1, Gross receipts or sales", "Advisory Revenue", 150000),
                ("8, Advertising", "Digital Ads", 4000),
                ("17, Legal and professional", "CPA Fees", 3500),
                ("24b, Meals", "Business Meals", 2400),
            ],
        )
        res = recon.run_reconciliation(parsed)
        self.assertEqual(res["book_totals"]["Line 31"], Decimal("140100"))
        self.assertEqual(res["m1_items"]["3a_meals_50"]["amount"], Decimal("1200"))
        self.assertEqual(res["tax_totals"]["Line 24b"], Decimal("1200"))
        self.assertEqual(res["tax_totals"]["Line 31"], Decimal("141300"))
        self.assertEqual(res["variance"], Decimal("0"))

    def test_E10_eliza_hamilton_negative_returns_and_part3_cogs(self):
        parsed = make_parsed(
            "Eliza Hamilton Design",
            mapped_tuples=[
                ("1, Gross receipts or sales", "Product Sales", 200000),
                ("2, Returns and allowances", "Customer Refunds", -4500),
                ("35, Inventory at beginning of year", "Beg Inventory", 10000),
                ("36, Purchases", "Wholesale Purchases", 65000),
                ("37, Cost of labor", "Production Labor", 12000),
                ("38, Materials and supplies", "Packaging Materials", 3000),
                ("39, Other costs", "Inbound Freight", 2000),
                ("41, Inventory at end of year", "End Inventory", 15000),
            ],
        )
        res = recon.run_reconciliation(parsed)
        self.assertEqual(res["tax_totals"]["Line 2"], Decimal("4500"))
        self.assertEqual(res["tax_totals"]["Line 3"], Decimal("195500"))
        self.assertEqual(res["tax_totals"]["Line 40"], Decimal("92000"))
        self.assertEqual(res["tax_totals"]["Line 42"], Decimal("77000"))
        self.assertEqual(res["tax_totals"]["Line 4"], Decimal("77000"))
        self.assertEqual(res["tax_totals"]["Line 5"], Decimal("118500"))
        self.assertEqual(res["variance"], Decimal("0"))

    def test_E11_aaron_burr_contractor_and_schedule_b_interest_reclass(self):
        parsed = make_parsed(
            "Aaron Burr Advisory",
            mapped_tuples=[
                ("1, Gross receipts or sales", "Consulting Income", 100000),
                ("1, Gross receipts or sales", "Bank Interest Income", 1800),
                ("26, Wages", "Independent Contractors", 22000),
            ],
        )
        res = recon.run_reconciliation(parsed)
        self.assertEqual(res["book_totals"]["Line 1"], Decimal("101800"))
        self.assertEqual(res["tax_totals"]["Line 1"], Decimal("100000"))
        self.assertEqual(res["tax_totals"]["Line 26"], Decimal("0"))
        self.assertEqual(res["tax_totals"]["Line 11"], Decimal("22000"))
        self.assertEqual(res["m1_items"]["5a_interest_sch_b"]["amount"], Decimal("1800"))
        self.assertEqual(res["tax_totals"]["Line 31"], Decimal("78000"))
        self.assertEqual(res["variance"], Decimal("0"))

    def test_E12_hercules_mulligan_tax_depr_exceeds_book_depr(self):
        parsed = make_parsed(
            "Hercules Mulligan Tailoring",
            mapped_tuples=[
                ("1, Gross receipts or sales", "Sales", 120000),
                ("13, Depreciation and section 179", "Book Depreciation", 6200),
            ],
        )
        res = recon.run_reconciliation(parsed, custom_adjustments={"tax_depreciation": 18500})
        self.assertEqual(res["m1_items"]["6a_tax_depr_excess"]["amount"], Decimal("12300"))
        self.assertEqual(res["m1_items"]["3d_book_depr_excess"]["amount"], Decimal("0"))
        self.assertEqual(res["tax_totals"]["Line 13"], Decimal("18500"))
        self.assertEqual(res["tax_totals"]["Line 31"], Decimal("101500"))
        self.assertEqual(res["variance"], Decimal("0"))

    def test_E13_lafayette_book_depr_exceeds_tax_depr(self):
        parsed = make_parsed(
            "Marquis de Lafayette Logistics",
            mapped_tuples=[
                ("1, Gross receipts or sales", "Freight Revenue", 180000),
                ("13, Depreciation and section 179", "Book Depreciation", 9400),
            ],
        )
        res = recon.run_reconciliation(parsed, custom_adjustments={"tax_depreciation": 3100})
        self.assertEqual(res["m1_items"]["3d_book_depr_excess"]["amount"], Decimal("6300"))
        self.assertEqual(res["m1_items"]["6a_tax_depr_excess"]["amount"], Decimal("0"))
        self.assertEqual(res["tax_totals"]["Line 13"], Decimal("3100"))
        self.assertEqual(res["tax_totals"]["Line 31"], Decimal("176900"))
        self.assertEqual(res["variance"], Decimal("0"))

    def test_E14_john_laurens_synthetic_depr_mileage_and_home_office(self):
        parsed = make_parsed(
            "John Laurens Field Services",
            mapped_tuples=[
                ("1, Gross receipts or sales", "Field Revenue", 95000),
                ("18, Office expense", "Office Supplies", 2000),
            ],
        )
        res = recon.run_reconciliation(
            parsed,
            custom_adjustments={"tax_depreciation": 4200, "mileage": 3650, "home_office": 1500},
        )
        self.assertEqual(res["tax_totals"]["Line 13"], Decimal("4200"))
        self.assertEqual(res["tax_totals"]["Line 9"], Decimal("3650"))
        self.assertEqual(res["tax_totals"]["Line 30"], Decimal("1500"))
        self.assertEqual(res["m1_items"]["6a_tax_depr_excess"]["amount"], Decimal("4200"))
        self.assertEqual(res["m1_items"]["6b_mileage"]["amount"], Decimal("3650"))
        self.assertEqual(res["m1_items"]["6c_home_office"]["amount"], Decimal("1500"))
        self.assertEqual(res["tax_totals"]["Line 31"], Decimal("83650"))
        self.assertEqual(res["variance"], Decimal("0"))

    # --- Category 4: Boundary & Stress Cases (E15-E17) ---

    def test_E15_odd_dollar_meals_rounding_ties_within_1_dollar(self):
        parsed = make_parsed(
            "Phillip Hamilton Media",
            mapped_tuples=[
                ("1, Gross receipts or sales", "Media Revenue", 50000),
                ("24b, Meals", "Team Meals", 1001),
            ],
        )
        res = recon.run_reconciliation(parsed)
        self.assertEqual(res["m1_items"]["3a_meals_50"]["amount"], Decimal("501"))
        self.assertEqual(res["tax_totals"]["Line 24b"], Decimal("500"))
        self.assertLessEqual(abs(res["variance"]), Decimal("1"))
        self.assertEqual(res["variance"], Decimal("0"))

    def test_E16_zero_dollar_meals_and_empty_adjustments(self):
        parsed = make_parsed(
            "Alexander Hamilton Consulting",
            mapped_tuples=[
                ("1, Gross receipts or sales", "Consulting Revenue", 60000),
                ("24b, Meals", "Business Meals", 0),
            ],
        )
        res = recon.run_reconciliation(parsed, custom_adjustments={})
        self.assertEqual(len(res["adjustments"]), 0)
        self.assertEqual(res["tax_totals"]["Line 31"], Decimal("60000"))
        self.assertEqual(res["variance"], Decimal("0"))

    def test_E17_angelica_schuyler_full_stack_stress_test(self):
        parsed = make_parsed(
            "Angelica Schuyler Studio",
            mapped_tuples=[
                ("1, Gross receipts or sales", "Studio Sales", 310000),
                ("1, Gross receipts or sales", "Savings Interest Income", 950),
                ("2, Returns and allowances", "Client Credits", -6000),
                ("36, Purchases", "Art Materials", 42000),
                ("6, Other income", "Manufacturer Rebates", 1400),
                ("13, Depreciation and section 179", "Book Depreciation", 5000),
                ("24b, Meals", "Client Lunches", 3333),
                ("26, Wages", "1099 Sub-Contractors", 28000),
                ("27a, Other expenses", "Studio Software", 4800),
            ],
        )
        res = recon.run_reconciliation(
            parsed,
            custom_adjustments={"tax_depreciation": 12400, "mileage": 2150, "home_office": 1800},
        )
        expected_net_adj = sum(a["impact_on_net_income"] for a in res["adjustments"])
        self.assertEqual(res["reconciled_net"], res["book_totals"]["Line 31"] + expected_net_adj)
        self.assertEqual(res["variance"], Decimal("0"))
        self.assertEqual(res["tax_totals"]["Line 11"], Decimal("28000"))
        self.assertEqual(res["tax_totals"]["Line 6"], Decimal("1400"))

    # --- Category 5: Workbook Generation & Stability Gate (E18-E20) ---

    def test_E18_excel_workpaper_tabs_formulas_and_balanced_banner(self):
        parsed = make_parsed(
            "Alexander Hamilton Consulting",
            mapped_tuples=[
                ("1, Gross receipts or sales", "Advisory Fees", 175000),
                ("2, Returns and allowances", "Refunds", -2500),
                ("24b, Meals", "Business Meals", 2000),
                ("27a, Other expenses", "Cloud Hosting", 3600),
            ],
        )
        res = recon.run_reconciliation(parsed, custom_adjustments={"home_office": 1500})
        with tempfile.TemporaryDirectory() as tmp:
            out_path = os.path.join(tmp, "Hamilton_Workpaper.xlsx")
            saved = recon.generate_excel_workpaper(parsed, res, out_path)
            self.assertTrue(os.path.exists(saved))
            wb = openpyxl.load_workbook(saved, data_only=False)
            self.assertEqual(
                wb.sheetnames,
                ["Sch C Lead Sheet", "Book to Tax Reconciliation", "Account Mapping & Adjustments"],
            )
            ws_lead = wb["Sch C Lead Sheet"]
            self.assertIn("STATUS: BALANCED", str(ws_lead["A3"].value))
            # Verify live Excel formulas exist on Tab 1
            formulas = [
                cell.value
                for row in ws_lead.iter_rows()
                for cell in row
                if isinstance(cell.value, str) and cell.value.startswith("=")
            ]
            self.assertGreaterEqual(len(formulas), 10)

    def test_E19_excel_workpaper_out_of_balance_alert_banner(self):
        parsed = make_parsed(
            "Aaron Burr Advisory",
            mapped_tuples=[("1, Gross receipts or sales", "Fees", 50000)],
        )
        res = recon.run_reconciliation(parsed)
        res["variance"] = Decimal("250")  # Simulate corrupted tie-out
        with tempfile.TemporaryDirectory() as tmp:
            out_path = os.path.join(tmp, "Burr_OOB.xlsx")
            saved = recon.generate_excel_workpaper(parsed, res, out_path)
            wb = openpyxl.load_workbook(saved, data_only=False)
            banner = str(wb["Sch C Lead Sheet"]["A3"].value)
            self.assertIn("CRITICAL AUDIT ALERT: OUT OF BALANCE BY $250", banner)

    def test_E20_repeated_run_stability_gate(self):
        parsed = make_parsed(
            "Angelica Schuyler Studio",
            mapped_tuples=[
                ("1, Gross receipts or sales", "Sales", 240000),
                ("24b, Meals", "Client Meals", 1777),
                ("13, Depreciation and section 179", "Book Depr", 4000),
            ],
        )
        snapshots = []
        for _ in range(5):
            res = recon.run_reconciliation(
                parsed,
                custom_adjustments={"tax_depreciation": 9500, "mileage": 1200, "home_office": 900},
            )
            self.assertEqual(res["variance"], Decimal("0"))
            snapshots.append((res["tax_totals"]["Line 31"], res["reconciled_net"], res["variance"]))
        self.assertEqual(len(set(snapshots)), 1)

    # --- Category 6: Hardening Regression Cases (E21-E23) ---

    def test_E21_meals_word_boundary_ignores_oatmeal_and_cornmeal(self):
        parsed = make_parsed(
            "Eliza Hamilton Bakery",
            mapped_tuples=[
                ("1, Gross receipts or sales", "Bakery Sales", 110000),
                ("22, Supplies", "Oatmeal Supplies", 2000),
                ("38, Materials and supplies", "Cornmeal Ingredients", 3000),
                ("27a, Other expenses", "Client Meal Hosting", 800),
            ],
        )
        res = recon.run_reconciliation(parsed)
        self.assertEqual(res["tax_totals"]["Line 22"], Decimal("2000"))
        self.assertEqual(res["tax_totals"]["Line 38"], Decimal("3000"))
        self.assertEqual(res["m1_items"]["3a_meals_50"]["amount"], Decimal("400"))
        self.assertEqual(res["tax_totals"]["Line 27a"], Decimal("400"))
        self.assertEqual(res["variance"], Decimal("0"))

    def test_E22_omitted_tax_depr_preserves_book_depreciation(self):
        parsed = make_parsed(
            "Hercules Mulligan Tailoring",
            mapped_tuples=[
                ("1, Gross receipts or sales", "Tailoring Sales", 100000),
                ("13, Depreciation and section 179", "Book Depreciation", 5500),
            ],
        )
        res = recon.run_reconciliation(parsed, custom_adjustments={})
        self.assertEqual(res["tax_totals"]["Line 13"], Decimal("5500"))
        self.assertEqual(res["m1_items"]["3d_book_depr_excess"]["amount"], Decimal("0"))
        self.assertEqual(res["m1_items"]["6a_tax_depr_excess"]["amount"], Decimal("0"))
        self.assertEqual(res["tax_totals"]["Line 31"], Decimal("94500"))
        self.assertEqual(res["variance"], Decimal("0"))

    def test_E23_explicit_zero_tax_depr_adds_back_book_depreciation(self):
        parsed = make_parsed(
            "Hercules Mulligan Tailoring",
            mapped_tuples=[
                ("1, Gross receipts or sales", "Tailoring Sales", 100000),
                ("13, Depreciation and section 179", "Book Depreciation", 5500),
            ],
        )
        res = recon.run_reconciliation(parsed, custom_adjustments={"tax_depreciation": 0})
        self.assertEqual(res["tax_totals"]["Line 13"], Decimal("0"))
        self.assertEqual(res["m1_items"]["3d_book_depr_excess"]["amount"], Decimal("5500"))
        self.assertEqual(res["tax_totals"]["Line 31"], Decimal("100000"))
        self.assertEqual(res["variance"], Decimal("0"))


def run_eval_scorecard():
    start = time.perf_counter()
    loader = unittest.TestLoader()
    suite = loader.loadTestsFromTestCase(TestQboToSchCEvals)
    runner = unittest.TextTestRunner(verbosity=2)
    result = runner.run(suite)
    elapsed_ms = (time.perf_counter() - start) * 1000

    total = result.testsRun
    failed = len(result.failures) + len(result.errors)
    passed = total - failed
    pass_rate = (passed / total * 100.0) if total else 0.0

    print("\n" + "=" * 72)
    print("  QBO TO SCHEDULE C EVAL SCORECARD (HAMILTON MOCKS)")
    print("=" * 72)
    print(f"  Cases Run:               {total}")
    print(f"  Passed / Failed:         {passed} / {failed}")
    print(f"  Overall Pass Rate:       {pass_rate:.1f}%  (Gate >= 95.0%)")
    print(f"  Critical Tie-Out Gate:   {'PASS (100%)' if failed == 0 else 'FAIL'}")
    print(f"  Runtime:                 {elapsed_ms:.1f} ms")
    print("=" * 72)

    sys.exit(0 if failed == 0 else 1)


if __name__ == "__main__":
    run_eval_scorecard()
