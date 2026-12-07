#!/usr/bin/env python3
"""
Universal QBO to Schedule C Book-to-Tax Reconciliation Engine (v4.0)
- Whole-dollar accounting formatting ($#,##0;($#,##0);"-") matching Form 1040 Schedule C.
- Fixed Line 2/3 Returns & Allowances math: Returns displayed as positive deduction, Line 3 = Line 1 - Line 2.
- Full 10-line Schedule M-1 Book-to-Tax Reconciliation on Tab 2 with dedicated lines for:
  * 50% Non-deductible meals (§ 274(n))
  * 100% Non-deductible entertainment (§ 274(a))
  * Fines, penalties, political expenses (§ 162(f))
  * Book depreciation over tax depreciation
  * Self-employed health insurance reclass (§ 162(l))
  * Non-business interest reclass to Schedule B (§ 61)
  * Tax depreciation over book depreciation (Form 4562)
  * Standard mileage deduction (§ 274(d))
  * Home office deduction (Line 30)
- Part III COGS (Line 42 -> Line 4) and Part V Other Expenses (Line 48 -> Line 27a) live Excel formulas.
- Loud out-of-balance alerting and collision-safe auto-versioning.
"""

import os
import sys
import re
import argparse
from decimal import Decimal, ROUND_HALF_UP
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

ACCOUNTING_FORMAT = '_($* #,##0_);_($* (#,##0);_($* "-"_);_(@_)'

def round_curr(val):
    """Rounds all numbers to whole dollars (nearest integer) per tax return standards."""
    if val is None:
        return Decimal("0")
    if isinstance(val, (int, float, str)):
        cleaned = str(val).replace("$", "").replace(",", "").strip()
        if not cleaned or cleaned in ["--", "-", "None"]:
            return Decimal("0")
        try:
            return Decimal(cleaned).quantize(Decimal("1"), rounding=ROUND_HALF_UP)
        except Exception:
            return Decimal("0")
    if isinstance(val, Decimal):
        return val.quantize(Decimal("1"), rounding=ROUND_HALF_UP)
    return Decimal("0")

def classify_qbo_tax_line(tax_line_str, account_name=""):
    """
    Accurately maps any QBO tax line string to standard Schedule C line codes.
    Uses strict numeric prefix matching first to prevent substring false-positives.
    """
    s = (tax_line_str or "").strip().lower()
    acct = (account_name or "").lower()

    # 1. Strict numeric prefix regex (e.g. '1,', '16b,', '20a,', '27b,', '37,')
    m = re.match(r'^(\d+[a-z]?)[,\s]', s)
    if m:
        prefix = m.group(1)
        prefix_map = {
            "1": "Line 1",
            "2": "Line 2",
            "4": "Line 4",
            "6": "Line 6",
            "8": "Line 8",
            "9": "Line 9",
            "10": "Line 10",
            "11": "Line 11",
            "12": "Line 12",
            "13": "Line 13",
            "14": "Line 14",
            "15": "Line 15",
            "16a": "Line 16a",
            "16b": "Line 16b",
            "16": "Line 16b",
            "17": "Line 17",
            "18": "Line 18",
            "19": "Line 19",
            "20a": "Line 20a",
            "20b": "Line 20b",
            "20": "Line 20b",
            "21": "Line 21",
            "22": "Line 22",
            "23": "Line 23",
            "24a": "Line 24a",
            "24b": "Line 24b",
            "24": "Line 24b",
            "25": "Line 25",
            "26": "Line 26",
            "27a": "Line 27a",
            "27b": "Line 27a",
            "27": "Line 27a",
            "30": "Line 30",
            "35": "Line 35",
            "36": "Line 36",
            "37": "Line 37",
            "38": "Line 38",
            "39": "Line 39",
            "41": "Line 41"
        }
        if prefix in prefix_map:
            return prefix_map[prefix]

    # 2. Text-based fallback matching if numbers were omitted in QBO
    if "gross receipts" in s or "sales" in s:
        return "Line 1"
    if "returns" in s or "allowance" in s or "discounts" in s:
        return "Line 2"
    if "cost of good" in s or "cogs" in s or "cost of sales" in s:
        return "Line 39"
    if "other income" in s:
        return "Line 6"
    if "advertising" in s:
        return "Line 8"
    if "car and truck" in s or "vehicle" in s or "auto" in s:
        return "Line 9"
    if "commissions" in s:
        return "Line 10"
    if "contract labor" in s:
        return "Line 11"
    if "depletion" in s:
        return "Line 12"
    if "depreciation" in s or "section 179" in s:
        return "Line 13"
    if "employee benefit" in s:
        return "Line 14"
    if "insurance" in s:
        return "Line 15"
    if "mortgage interest" in s:
        return "Line 16a"
    if "interest" in s and "earned" not in s and "income" not in s:
        return "Line 16b"
    if "legal" in s or "professional" in s:
        return "Line 17"
    if "office expense" in s or "office supplies" in s or "postage" in s:
        return "Line 18"
    if "pension" in s:
        return "Line 19"
    if "rent" in s or "lease" in s:
        return "Line 20b"
    if "repairs" in s or "maintenance" in s:
        return "Line 21"
    if "supplies" in s:
        return "Line 22"
    if "taxes and licenses" in s or "taxes & licenses" in s:
        return "Line 23"
    if "travel" in s and "meal" not in s:
        return "Line 24a"
    if "meals" in s or "meal" in s:
        return "Line 24b"
    if "utilities" in s:
        return "Line 25"
    if "wages" in s or "salaries" in s:
        return "Line 26"
    if "home office" in s:
        return "Line 30"

    # Default unrecognized expense to Line 27a (Part V) so no dollar is lost
    return "Line 27a"

def parse_qbo_tax_mapping(filepath):
    """Parses QBO Tax Mapping sheet and captures all mapped & unmapped accounts."""
    wb = openpyxl.load_workbook(filepath, data_only=True)
    if "Tax mapping" not in wb.sheetnames:
        raise ValueError(f"Workbook {filepath} does not contain 'Tax mapping' sheet. Sheets found: {wb.sheetnames}")
    
    sheet = wb["Tax mapping"]
    client_name = sheet.cell(1, 1).value or "Taxpayer"
    form_type = sheet.cell(2, 1).value or "1040 Schedule C"
    accounting_method = sheet.cell(3, 1).value or "CASH BASIS"

    mapped_lines = []
    unmapped_lines = []
    current_tax_line = None
    in_unmapped_section = False

    for r in range(5, sheet.max_row + 1):
        col1 = sheet.cell(r, 1).value
        col2 = sheet.cell(r, 2).value
        col3 = sheet.cell(r, 3).value

        col1_str = str(col1).strip() if col1 is not None else ""
        col2_str = str(col2).strip() if col2 is not None else ""

        if col1_str in ["Not mapped", "Unmapped"]:
            in_unmapped_section = True
            current_tax_line = col1_str
            continue

        if col1_str and col1_str not in ["TAX LINE", "Schedule C"]:
            current_tax_line = col1_str

        if col2_str and col2_str not in ["ACCOUNTS", "TOTAL"]:
            amt = round_curr(col3)
            entry = {
                "raw_tax_line": current_tax_line or "Unassigned",
                "account": col2_str,
                "amount": amt,
                "is_unmapped": in_unmapped_section
            }
            if in_unmapped_section:
                unmapped_lines.append(entry)
            else:
                mapped_lines.append(entry)

    return {
        "client_name": str(client_name).strip(),
        "form_type": str(form_type).strip(),
        "accounting_method": str(accounting_method).strip(),
        "mapped_lines": mapped_lines,
        "unmapped_lines": unmapped_lines
    }

def run_reconciliation(parsed_data, custom_adjustments=None):
    """Performs universal Schedule C classification and applies statutory cash-basis adjustments."""
    if custom_adjustments is None:
        custom_adjustments = {}

    accounts = []
    for item in parsed_data["mapped_lines"]:
        target_line = classify_qbo_tax_line(item["raw_tax_line"], item["account"])
        is_income = target_line in ["Line 1", "Line 2", "Line 6"]
        is_cogs = target_line in ["Line 4", "Line 35", "Line 36", "Line 37", "Line 38", "Line 39", "Line 41"]

        # Ensure Line 2 Returns & Allowances are stored as a positive balance for deduction display
        book_amt = item["amount"]
        if target_line == "Line 2":
            book_amt = abs(book_amt)

        accounts.append({
            "account": item["account"],
            "raw_tax_line": item["raw_tax_line"],
            "original_line_code": target_line,
            "adjusted_line_code": target_line,
            "book_amount": book_amt,
            "tax_adj_dr": Decimal("0"),
            "tax_adj_cr": Decimal("0"),
            "adj_reason": "",
            "is_income": is_income,
            "is_cogs": is_cogs
        })

    # Standard Schedule M-1 Tracking Buckets
    m1_items = {
        # Part I: Additions to Book Income
        "3a_meals_50": {"amount": Decimal("0"), "desc": "50% Non-deductible meals (IRC § 274(n))"},
        "3b_entertainment": {"amount": Decimal("0"), "desc": "100% Non-deductible entertainment (IRC § 274(a))"},
        "3c_penalties": {"amount": Decimal("0"), "desc": "Fines, penalties & political contributions (IRC § 162(f))"},
        "3d_book_depr_excess": {"amount": Decimal("0"), "desc": "Book depreciation over tax depreciation"},
        "3e_health_ins": {"amount": Decimal("0"), "desc": "Owner health insurance (reclassified to Sch 1 Line 17)"},
        "3f_personal_draws": {"amount": Decimal("0"), "desc": "Owner personal expenses & non-deductible draws"},
        "3g_other_nondeduct": {"amount": Decimal("0"), "desc": "Other non-deductible book expenses"},

        # Part II: Deductions / Subtractions from Book Income
        "5a_interest_sch_b": {"amount": Decimal("0"), "desc": "Non-business interest reclassified to Schedule B (IRC § 61)"},
        "5b_nontaxable_income": {"amount": Decimal("0"), "desc": "Non-taxable income & refunds"},
        "6a_tax_depr_excess": {"amount": Decimal("0"), "desc": "Tax depreciation over book depreciation (Form 4562)"},
        "6b_mileage": {"amount": Decimal("0"), "desc": "Standard mileage deduction (IRC § 274(d))"},
        "6c_home_office": {"amount": Decimal("0"), "desc": "Business use of home deduction (Form 8829/Simplified, Line 30)"},
        "6d_other_tax_deduct": {"amount": Decimal("0"), "desc": "Other statutory tax deductions not on books"}
    }

    adjustments_log = []

    # 1. 50% Meals Disallowance (§ 274(n))
    for acct in accounts:
        if acct["original_line_code"] == "Line 24b" or re.search(r"\bmeals?\b", acct["account"], re.IGNORECASE):
            book_meals = acct["book_amount"]
            if book_meals > 0:
                disallowance = round_curr(book_meals * Decimal("0.50"))
                acct["tax_adj_cr"] += disallowance  # Cr reduces expense deduction
                acct["adj_reason"] = "IRC § 274(n) 50% non-deductible meals disallowance"
                m1_items["3a_meals_50"]["amount"] += disallowance
                adjustments_log.append({
                    "m1_line": "3a",
                    "code": "IRC § 274(n)",
                    "description": f"50% Disallowance on {acct['account']} (${book_meals:,.0f})",
                    "amount": disallowance,
                    "impact_on_net_income": +disallowance # Addition to book income
                })

    # 2. Contractor Reclassification (Line 26 Wages -> Line 11 Contract Labor)
    for acct in accounts:
        if "contractor" in acct["account"].lower() and acct["original_line_code"] == "Line 26":
            acct["adjusted_line_code"] = "Line 11"
            acct["adj_reason"] = "Reclassified from Line 26 (Wages) to Line 11 (Contract labor) for 1099 compliance"
            adjustments_log.append({
                "m1_line": "Reclass",
                "code": "Form 1040 Sch C",
                "description": f"Reclass {acct['account']} from Wages (Line 26) to Contract Labor (Line 11)",
                "amount": acct["book_amount"],
                "impact_on_net_income": Decimal("0")
            })

    # 3. Non-Business Interest Reclassification (Line 1 Gross Receipts -> Form 1040 Schedule B)
    for acct in accounts:
        if "interest" in acct["account"].lower() and acct["original_line_code"] == "Line 1":
            interest_amt = acct["book_amount"]
            acct["tax_adj_dr"] += interest_amt  # Dr reduces income
            acct["adjusted_line_code"] = "Schedule B"
            acct["adj_reason"] = "Reclassified to Form 1040 Schedule B (Interest Income); excludes from SE tax"
            m1_items["5a_interest_sch_b"]["amount"] += interest_amt
            adjustments_log.append({
                "m1_line": "5a",
                "code": "IRC § 61 / Schedule B",
                "description": f"Reclass {acct['account']} from Sch C Gross Receipts to Schedule B (exempt from SE tax)",
                "amount": interest_amt,
                "impact_on_net_income": -interest_amt # Subtraction from book income
            })

    # 4. Tax Depreciation vs Book Depreciation (Form 4562)
    raw_tax_depr = custom_adjustments.get("tax_depreciation", None)
    has_tax_depr_override = raw_tax_depr is not None
    tax_depr = round_curr(raw_tax_depr) if has_tax_depr_override else Decimal("0")
    book_depr_acct = next((a for a in accounts if a["original_line_code"] == "Line 13" or "depreciation" in a["account"].lower()), None)
    
    if has_tax_depr_override and (tax_depr > 0 or book_depr_acct is not None):
        book_depr_val = book_depr_acct["book_amount"] if book_depr_acct else Decimal("0")
        diff = tax_depr - book_depr_val
        if book_depr_acct:
            if diff > 0:
                book_depr_acct["tax_adj_dr"] += diff
                book_depr_acct["adj_reason"] = f"Tax MACRS/179 excess over book depr (${tax_depr:,.0f} tax vs ${book_depr_val:,.0f} book)"
                m1_items["6a_tax_depr_excess"]["amount"] += diff
                adjustments_log.append({
                    "m1_line": "6a",
                    "code": "IRC §§ 167/168/179",
                    "description": f"Tax Depreciation MACRS/179 (${tax_depr:,.0f}) over Book (${book_depr_val:,.0f})",
                    "amount": diff,
                    "impact_on_net_income": -diff
                })
            elif diff < 0:
                book_depr_acct["tax_adj_cr"] += abs(diff)
                book_depr_acct["adj_reason"] = f"Book depr exceeds tax MACRS (${book_depr_val:,.0f} book vs ${tax_depr:,.0f} tax)"
                m1_items["3d_book_depr_excess"]["amount"] += abs(diff)
                adjustments_log.append({
                    "m1_line": "3d",
                    "code": "IRC §§ 167/168/179",
                    "description": f"Book Depreciation (${book_depr_val:,.0f}) over Tax MACRS/179 (${tax_depr:,.0f})",
                    "amount": abs(diff),
                    "impact_on_net_income": +abs(diff)
                })
        else:
            accounts.append({
                "account": "Form 4562 Tax Depreciation",
                "raw_tax_line": "13, Depreciation and section 179",
                "original_line_code": "Line 13",
                "adjusted_line_code": "Line 13",
                "book_amount": Decimal("0"),
                "tax_adj_dr": tax_depr,
                "tax_adj_cr": Decimal("0"),
                "adj_reason": "Form 4562 Tax MACRS / Section 179 Depreciation",
                "is_income": False,
                "is_cogs": False
            })
            m1_items["6a_tax_depr_excess"]["amount"] += tax_depr
            adjustments_log.append({
                "m1_line": "6a",
                "code": "IRC §§ 167/168/179",
                "description": f"Form 4562 Tax Depreciation (${tax_depr:,.0f})",
                "amount": tax_depr,
                "impact_on_net_income": -tax_depr
            })

    # 5. Optional Standard Mileage Deduction
    tax_mileage = round_curr(custom_adjustments.get("mileage", None))
    if tax_mileage > 0:
        car_acct = next((a for a in accounts if a["original_line_code"] == "Line 9"), None)
        if car_acct:
            car_acct["tax_adj_dr"] += tax_mileage
            car_acct["adj_reason"] += f"; Standard mileage deduction added (${tax_mileage:,.0f})"
        else:
            accounts.append({
                "account": "Standard Mileage Deduction",
                "raw_tax_line": "9, Car and truck expenses",
                "original_line_code": "Line 9",
                "adjusted_line_code": "Line 9",
                "book_amount": Decimal("0"),
                "tax_adj_dr": tax_mileage,
                "tax_adj_cr": Decimal("0"),
                "adj_reason": "Standard mileage deduction (IRC § 274(d))",
                "is_income": False,
                "is_cogs": False
            })
        m1_items["6b_mileage"]["amount"] += tax_mileage
        adjustments_log.append({
            "m1_line": "6b",
            "code": "IRC § 274(d)",
            "description": f"Standard Mileage Deduction (${tax_mileage:,.0f})",
            "amount": tax_mileage,
            "impact_on_net_income": -tax_mileage
        })

    # 6. Optional Home Office Deduction (Line 30)
    tax_home_office = round_curr(custom_adjustments.get("home_office", None))
    if tax_home_office > 0:
        ho_acct = next((a for a in accounts if a["original_line_code"] == "Line 30"), None)
        if ho_acct:
            ho_acct["tax_adj_dr"] += tax_home_office
        else:
            accounts.append({
                "account": "Business Use of Home (Line 30)",
                "raw_tax_line": "30, Expenses for business use of your home",
                "original_line_code": "Line 30",
                "adjusted_line_code": "Line 30",
                "book_amount": Decimal("0"),
                "tax_adj_dr": tax_home_office,
                "tax_adj_cr": Decimal("0"),
                "adj_reason": "Form 8829 / Simplified home office deduction",
                "is_income": False,
                "is_cogs": False
            })
        m1_items["6c_home_office"]["amount"] += tax_home_office
        adjustments_log.append({
            "m1_line": "6c",
            "code": "IRC § 280A",
            "description": f"Business Use of Home Deduction (${tax_home_office:,.0f})",
            "amount": tax_home_office,
            "impact_on_net_income": -tax_home_office
        })

    # Compute Final Tax Amounts per Account
    for acct in accounts:
        if acct["is_income"]:
            acct["tax_amount"] = acct["book_amount"] - acct["tax_adj_dr"] + acct["tax_adj_cr"]
        else:
            acct["tax_amount"] = acct["book_amount"] + acct["tax_adj_dr"] - acct["tax_adj_cr"]

    # Compute Line Summaries
    def sum_line_book(code):
        return sum(a["book_amount"] for a in accounts if a["original_line_code"] == code)

    def sum_line_tax(code):
        return sum(a["tax_amount"] for a in accounts if a["adjusted_line_code"] == code)

    # 1. Income lines
    b_l1 = sum_line_book("Line 1")
    t_l1 = sum_line_tax("Line 1")
    b_l2 = sum_line_book("Line 2")
    t_l2 = sum_line_tax("Line 2")
    b_l6 = sum_line_book("Line 6")
    t_l6 = sum_line_tax("Line 6")

    # 2. Part III COGS Lines
    b_l35 = sum_line_book("Line 35")
    t_l35 = sum_line_tax("Line 35")
    b_l36 = sum_line_book("Line 36")
    t_l36 = sum_line_tax("Line 36")
    b_l37 = sum_line_book("Line 37")
    t_l37 = sum_line_tax("Line 37")
    b_l38 = sum_line_book("Line 38")
    t_l38 = sum_line_tax("Line 38")
    b_l39 = sum_line_book("Line 39") + sum_line_book("Line 4")
    t_l39 = sum_line_tax("Line 39") + sum_line_tax("Line 4")
    b_l41 = sum_line_book("Line 41")
    t_l41 = sum_line_tax("Line 41")

    b_l40 = b_l35 + b_l36 + b_l37 + b_l38 + b_l39
    t_l40 = t_l35 + t_l36 + t_l37 + t_l38 + t_l39

    b_l42 = b_l40 - b_l41
    t_l42 = t_l40 - t_l41

    b_l4 = b_l42
    t_l4 = t_l42

    b_l3 = b_l1 - b_l2
    t_l3 = t_l1 - t_l2

    b_l5 = b_l3 - b_l4
    t_l5 = t_l3 - t_l4

    b_l7 = b_l5 + b_l6
    t_l7 = t_l5 + t_l6

    # 3. Part II Expense Lines (8 to 27a)
    exp_codes = [
        "Line 8", "Line 9", "Line 10", "Line 11", "Line 12", "Line 13", "Line 14", "Line 15",
        "Line 16a", "Line 16b", "Line 17", "Line 18", "Line 19", "Line 20a", "Line 20b",
        "Line 21", "Line 22", "Line 23", "Line 24a", "Line 24b", "Line 25", "Line 26", "Line 27a"
    ]
    b_exp_vals = {c: sum_line_book(c) for c in exp_codes}
    t_exp_vals = {c: sum_line_tax(c) for c in exp_codes}

    b_l28 = sum(b_exp_vals.values())
    t_l28 = sum(t_exp_vals.values())

    b_l29 = b_l7 - b_l28
    t_l29 = t_l7 - t_l28

    b_l30 = sum_line_book("Line 30")
    t_l30 = sum_line_tax("Line 30")

    b_l31 = b_l29 - b_l30
    t_l31 = t_l29 - t_l30

    # Net Adjustments & Tie-Out
    book_net_income = b_l31
    net_adjustments = sum(adj["impact_on_net_income"] for adj in adjustments_log)
    reconciled_net = book_net_income + net_adjustments
    variance = t_l31 - reconciled_net

    # Diagnostic checks for potential unmapped P&L accounts
    suspicious_unmapped = []
    bs_exclusions = ["checking", "savings", "relay", "bank", "credit card", "card", "ink", "owner's pay", "owner's investment", "retained earnings", "distribution", "draw", "equity", "payable", "receivable", "undeposited"]
    for u in parsed_data["unmapped_lines"]:
        if u["amount"] != 0:
            acct_lower = u["account"].lower()
            is_bs = any(k in acct_lower for k in bs_exclusions)
            if not is_bs:
                suspicious_unmapped.append(u)

    return {
        "accounts": accounts,
        "adjustments": adjustments_log,
        "m1_items": m1_items,
        "book_totals": {
            "Line 1": b_l1, "Line 2": b_l2, "Line 3": b_l3, "Line 4": b_l4, "Line 5": b_l5, "Line 6": b_l6, "Line 7": b_l7,
            "Line 28": b_l28, "Line 29": b_l29, "Line 30": b_l30, "Line 31": b_l31,
            "Line 35": b_l35, "Line 36": b_l36, "Line 37": b_l37, "Line 38": b_l38, "Line 39": b_l39, "Line 40": b_l40, "Line 41": b_l41, "Line 42": b_l42,
            **b_exp_vals
        },
        "tax_totals": {
            "Line 1": t_l1, "Line 2": t_l2, "Line 3": t_l3, "Line 4": t_l4, "Line 5": t_l5, "Line 6": t_l6, "Line 7": t_l7,
            "Line 28": t_l28, "Line 29": t_l29, "Line 30": t_l30, "Line 31": t_l31,
            "Line 35": t_l35, "Line 36": t_l36, "Line 37": t_l37, "Line 38": t_l38, "Line 39": t_l39, "Line 40": t_l40, "Line 41": t_l41, "Line 42": t_l42,
            **t_exp_vals
        },
        "variance": variance,
        "reconciled_net": reconciled_net,
        "suspicious_unmapped": suspicious_unmapped
    }

def generate_excel_workpaper(parsed_data, recon_result, output_path):
    """Generates an audited 3-tab Excel workpaper with whole-dollar accounting format and standard Schedule M-1 layout."""
    wb = openpyxl.Workbook()
    ws_lead = wb.active
    ws_lead.title = "Sch C Lead Sheet"
    ws_recon = wb.create_sheet(title="Book to Tax Reconciliation")
    ws_detail = wb.create_sheet(title="Account Mapping & Adjustments")

    # Styling Palette
    navy_header_fill = PatternFill(start_color="1F4E79", end_color="1F4E79", fill_type="solid")
    steel_sub_fill = PatternFill(start_color="D9E1F2", end_color="D9E1F2", fill_type="solid")
    green_balanced_fill = PatternFill(start_color="E2EFDA", end_color="E2EFDA", fill_type="solid")
    red_alert_fill = PatternFill(start_color="FFC7CE", end_color="FFC7CE", fill_type="solid")

    font_title = Font(name="Calibri", size=15, bold=True, color="1F4E79")
    font_sub = Font(name="Calibri", size=10, italic=True, color="595959")
    font_header = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
    font_section = Font(name="Calibri", size=11, bold=True, color="1F4E79")
    font_bold = Font(name="Calibri", size=11, bold=True)
    font_green_status = Font(name="Calibri", size=11, bold=True, color="276A3C")
    font_red_status = Font(name="Calibri", size=12, bold=True, color="9C0006")

    thin_border_side = Side(border_style="thin", color="D9D9D9")
    double_bottom_side = Side(border_style="double", color="000000")
    top_thin_side = Side(border_style="thin", color="000000")
    thick_red_side = Side(border_style="medium", color="9C0006")

    border_cell = Border(left=thin_border_side, right=thin_border_side, top=thin_border_side, bottom=thin_border_side)
    border_subtotal = Border(top=top_thin_side, bottom=top_thin_side)
    border_total = Border(top=top_thin_side, bottom=double_bottom_side)
    border_alert = Border(left=thick_red_side, right=thick_red_side, top=thick_red_side, bottom=thick_red_side)

    is_tied = (recon_result["variance"] == Decimal("0"))

    # -------------------------------------------------------------
    # TAB 1: SCHEDULE C LEAD SHEET
    # -------------------------------------------------------------
    ws_lead.views.sheetView[0].showGridLines = True
    ws_lead["A1"] = f"{parsed_data['client_name']} — Form 1040 Schedule C Lead Sheet"
    ws_lead["A1"].font = font_title
    ws_lead["A2"] = f"Tax Year: 2025 | Method: {parsed_data['accounting_method']} | Whole Dollar Accounting Standard"
    ws_lead["A2"].font = font_sub

    # Status Banner (Row 3)
    ws_lead.merge_cells("A3:F3")
    banner_cell = ws_lead["A3"]
    if is_tied:
        banner_cell.value = "STATUS: BALANCED — ZERO VARIANCE ($0) TIES PERFECTLY TO BOOK NET INCOME"
        banner_cell.fill = green_balanced_fill
        banner_cell.font = font_green_status
        banner_cell.alignment = Alignment(horizontal="center", vertical="center")
    else:
        banner_cell.value = f"*** CRITICAL AUDIT ALERT: OUT OF BALANCE BY ${abs(recon_result['variance']):,.0f} — REVIEW TAB 2 DIAGNOSTICS ***"
        banner_cell.fill = red_alert_fill
        banner_cell.font = font_red_status
        banner_cell.alignment = Alignment(horizontal="center", vertical="center")

    lead_headers = ["Sch C Line", "Line Description", "Unadjusted Book ($)", "Tax Adjustments ($)", "Tax Return Balance ($)", "Notes / Guidance"]
    for c_idx, h in enumerate(lead_headers, 1):
        cell = ws_lead.cell(5, c_idx, h)
        cell.fill = navy_header_fill
        cell.font = font_header
        cell.alignment = Alignment(horizontal="center" if c_idx in [1, 3, 4, 5] else "left", vertical="center")

    row_map = {}
    cur_r = 6

    def get_line_notes(code):
        notes = []
        for a in recon_result["accounts"]:
            if (a["original_line_code"] == code or a["adjusted_line_code"] == code) and a["adj_reason"]:
                if a["adj_reason"] not in notes:
                    notes.append(a["adj_reason"])
        return "; ".join(notes)

    # --- PART I: INCOME ---
    ws_lead.cell(cur_r, 1, "PART I — INCOME").font = font_section
    ws_lead.merge_cells(start_row=cur_r, start_column=1, end_row=cur_r, end_column=6)
    cur_r += 1

    part1_specs = [
        ("Line 1", "Gross receipts or sales", "input"),
        ("Line 2", "Returns and allowances", "input"),
        ("Line 3", "Balance (Line 1 minus Line 2)", "subtotal"),
        ("Line 4", "Cost of goods sold (from Line 42)", "linked_cogs"),
        ("Line 5", "Gross profit (Line 3 minus Line 4)", "subtotal"),
        ("Line 6", "Other income", "input"),
        ("Line 7", "GROSS INCOME", "total")
    ]

    for code, desc, ltype in part1_specs:
        row_map[code] = cur_r
        ws_lead.cell(cur_r, 1, code).alignment = Alignment(horizontal="center")
        ws_lead.cell(cur_r, 2, desc)
        c_cell = ws_lead.cell(cur_r, 3)
        d_cell = ws_lead.cell(cur_r, 4)
        e_cell = ws_lead.cell(cur_r, 5)

        b_val = recon_result["book_totals"].get(code, Decimal("0"))
        t_val = recon_result["tax_totals"].get(code, Decimal("0"))
        a_val = t_val - b_val

        if ltype == "input":
            c_cell.value = int(b_val) if b_val != 0 else ""
            d_cell.value = int(a_val) if a_val != 0 else ""
            e_cell.value = f"=C{cur_r}+D{cur_r}"
            ws_lead.cell(cur_r, 6, get_line_notes(code))
            for c in range(1, 7):
                ws_lead.cell(cur_r, c).border = border_cell
        elif ltype == "subtotal" and code == "Line 3":
            # Line 1 minus Line 2: Returns entered as positive deduction
            r1 = row_map["Line 1"]
            r2 = row_map["Line 2"]
            c_cell.value = f"=C{r1}-C{r2}"
            d_cell.value = f"=D{r1}-D{r2}"
            e_cell.value = f"=C{cur_r}+D{cur_r}"
            c_cell.font = font_bold
            d_cell.font = font_bold
            e_cell.font = font_bold
            for c in range(1, 7):
                ws_lead.cell(cur_r, c).fill = steel_sub_fill
                ws_lead.cell(cur_r, c).border = border_subtotal
        elif ltype == "linked_cogs":
            c_cell.value = int(b_val) if b_val != 0 else ""
            d_cell.value = int(a_val) if a_val != 0 else ""
            e_cell.value = f"=C{cur_r}+D{cur_r}"
            for c in range(1, 7):
                ws_lead.cell(cur_r, c).border = border_cell
        elif ltype == "subtotal" and code == "Line 5":
            r3 = row_map["Line 3"]
            r4 = row_map["Line 4"]
            c_cell.value = f"=C{r3}-C{r4}"
            d_cell.value = f"=D{r3}-D{r4}"
            e_cell.value = f"=C{cur_r}+D{cur_r}"
            c_cell.font = font_bold
            d_cell.font = font_bold
            e_cell.font = font_bold
            for c in range(1, 7):
                ws_lead.cell(cur_r, c).fill = steel_sub_fill
                ws_lead.cell(cur_r, c).border = border_subtotal
        elif ltype == "total" and code == "Line 7":
            r5 = row_map["Line 5"]
            r6 = row_map["Line 6"]
            c_cell.value = f"=C{r5}+C{r6}"
            d_cell.value = f"=D{r5}+D{r6}"
            e_cell.value = f"=C{cur_r}+D{cur_r}"
            c_cell.font = font_bold
            d_cell.font = font_bold
            e_cell.font = font_bold
            for c in range(1, 7):
                ws_lead.cell(cur_r, c).fill = steel_sub_fill
                ws_lead.cell(cur_r, c).border = border_subtotal

        c_cell.number_format = ACCOUNTING_FORMAT
        d_cell.number_format = ACCOUNTING_FORMAT
        e_cell.number_format = ACCOUNTING_FORMAT
        cur_r += 1

    # --- PART II: EXPENSES ---
    cur_r += 1
    ws_lead.cell(cur_r, 1, "PART II — EXPENSES").font = font_section
    ws_lead.merge_cells(start_row=cur_r, start_column=1, end_row=cur_r, end_column=6)
    cur_r += 1

    part2_specs = [
        ("Line 8", "Advertising", "input"),
        ("Line 9", "Car and truck expenses", "input"),
        ("Line 10", "Commissions and fees", "input"),
        ("Line 11", "Contract labor", "input"),
        ("Line 12", "Depletion", "input"),
        ("Line 13", "Depreciation and section 179 expense deduction", "input"),
        ("Line 14", "Employee benefit programs (other than line 19)", "input"),
        ("Line 15", "Insurance (other than health)", "input"),
        ("Line 16a", "Mortgage interest (paid to banks, etc.)", "input"),
        ("Line 16b", "Other interest", "input"),
        ("Line 17", "Legal and professional services", "input"),
        ("Line 18", "Office expense", "input"),
        ("Line 19", "Pension and profit-sharing plans", "input"),
        ("Line 20a", "Rent or lease: Vehicles, machinery, and equipment", "input"),
        ("Line 20b", "Rent or lease: Other business property", "input"),
        ("Line 21", "Repairs and maintenance", "input"),
        ("Line 22", "Supplies (not included in Part III)", "input"),
        ("Line 23", "Taxes and licenses", "input"),
        ("Line 24a", "Travel", "input"),
        ("Line 24b", "Deductible meals (50%)", "input"),
        ("Line 25", "Utilities", "input"),
        ("Line 26", "Wages (less employment credits)", "input"),
        ("Line 27a", "Other expenses (from Part V, Line 48)", "linked_part_v"),
        ("Line 28", "TOTAL EXPENSES", "total_exp"),
        ("Line 29", "Tentative profit or (loss) (Line 7 minus Line 28)", "subtotal"),
        ("Line 30", "Expenses for business use of your home (Form 8829/Simplified)", "input"),
        ("Line 31", "NET PROFIT OR (LOSS)", "grand_total")
    ]

    for code, desc, ltype in part2_specs:
        row_map[code] = cur_r
        ws_lead.cell(cur_r, 1, code).alignment = Alignment(horizontal="center")
        ws_lead.cell(cur_r, 2, desc)
        c_cell = ws_lead.cell(cur_r, 3)
        d_cell = ws_lead.cell(cur_r, 4)
        e_cell = ws_lead.cell(cur_r, 5)

        b_val = recon_result["book_totals"].get(code, Decimal("0"))
        t_val = recon_result["tax_totals"].get(code, Decimal("0"))
        a_val = t_val - b_val

        if ltype in ["input", "linked_part_v"]:
            c_cell.value = int(b_val) if b_val != 0 else ""
            d_cell.value = int(a_val) if a_val != 0 else ""
            e_cell.value = f"=C{cur_r}+D{cur_r}"
            ws_lead.cell(cur_r, 6, get_line_notes(code))
            for c in range(1, 7):
                ws_lead.cell(cur_r, c).border = border_cell
        elif ltype == "total_exp":
            r8 = row_map["Line 8"]
            r27a = row_map["Line 27a"]
            c_cell.value = f"=SUM(C{r8}:C{r27a})"
            d_cell.value = f"=SUM(D{r8}:D{r27a})"
            e_cell.value = f"=SUM(E{r8}:E{r27a})"
            c_cell.font = font_bold
            d_cell.font = font_bold
            e_cell.font = font_bold
            for c in range(1, 7):
                ws_lead.cell(cur_r, c).fill = steel_sub_fill
                ws_lead.cell(cur_r, c).border = border_subtotal
        elif ltype == "subtotal" and code == "Line 29":
            r7 = row_map["Line 7"]
            r28 = row_map["Line 28"]
            c_cell.value = f"=C{r7}-C{r28}"
            d_cell.value = f"=D{r7}-D{r28}"
            e_cell.value = f"=C{cur_r}+D{cur_r}"
            c_cell.font = font_bold
            d_cell.font = font_bold
            e_cell.font = font_bold
            for c in range(1, 7):
                ws_lead.cell(cur_r, c).fill = steel_sub_fill
                ws_lead.cell(cur_r, c).border = border_subtotal
        elif ltype == "grand_total" and code == "Line 31":
            r29 = row_map["Line 29"]
            r30 = row_map["Line 30"]
            c_cell.value = f"=C{r29}-C{r30}"
            d_cell.value = f"=D{r29}-D{r30}"
            e_cell.value = f"=C{cur_r}+D{cur_r}"
            c_cell.font = font_bold
            d_cell.font = font_bold
            e_cell.font = font_bold
            ws_lead.cell(cur_r, 6, "Report on Form 1040 Schedule 1 Line 3 & Schedule SE")
            for c in range(1, 7):
                ws_lead.cell(cur_r, c).fill = green_balanced_fill if is_tied else red_alert_fill
                ws_lead.cell(cur_r, c).border = border_total

        c_cell.number_format = ACCOUNTING_FORMAT
        d_cell.number_format = ACCOUNTING_FORMAT
        e_cell.number_format = ACCOUNTING_FORMAT
        cur_r += 1

    # --- PART III: COST OF GOODS SOLD ---
    cur_r += 2
    ws_lead.cell(cur_r, 1, "PART III — COST OF GOODS SOLD (Lines 35 through 42)").font = font_section
    ws_lead.merge_cells(start_row=cur_r, start_column=1, end_row=cur_r, end_column=6)
    cur_r += 1

    part3_specs = [
        ("Line 35", "Inventory at beginning of year", "input"),
        ("Line 36", "Purchases less cost of items withdrawn for personal use", "input"),
        ("Line 37", "Cost of labor", "input"),
        ("Line 38", "Materials and supplies", "input"),
        ("Line 39", "Other costs", "input"),
        ("Line 40", "Add lines 35 through 39", "subtotal"),
        ("Line 41", "Inventory at end of year", "input"),
        ("Line 42", "Cost of goods sold (Line 40 minus Line 41. Enters on Line 4)", "total_cogs")
    ]

    for code, desc, ltype in part3_specs:
        row_map[code] = cur_r
        ws_lead.cell(cur_r, 1, code).alignment = Alignment(horizontal="center")
        ws_lead.cell(cur_r, 2, desc)
        c_cell = ws_lead.cell(cur_r, 3)
        d_cell = ws_lead.cell(cur_r, 4)
        e_cell = ws_lead.cell(cur_r, 5)

        b_val = recon_result["book_totals"].get(code, Decimal("0"))
        t_val = recon_result["tax_totals"].get(code, Decimal("0"))
        a_val = t_val - b_val

        if ltype == "input":
            c_cell.value = int(b_val) if b_val != 0 else ""
            d_cell.value = int(a_val) if a_val != 0 else ""
            e_cell.value = f"=C{cur_r}+D{cur_r}"
            ws_lead.cell(cur_r, 6, get_line_notes(code))
            for c in range(1, 7):
                ws_lead.cell(cur_r, c).border = border_cell
        elif ltype == "subtotal" and code == "Line 40":
            r35 = row_map["Line 35"]
            r39 = row_map["Line 39"]
            c_cell.value = f"=SUM(C{r35}:C{r39})"
            d_cell.value = f"=SUM(D{r35}:D{r39})"
            e_cell.value = f"=SUM(E{r35}:E{r39})"
            c_cell.font = font_bold
            d_cell.font = font_bold
            e_cell.font = font_bold
            for c in range(1, 7):
                ws_lead.cell(cur_r, c).fill = steel_sub_fill
                ws_lead.cell(cur_r, c).border = border_subtotal
        elif ltype == "total_cogs" and code == "Line 42":
            r40 = row_map["Line 40"]
            r41 = row_map["Line 41"]
            c_cell.value = f"=C{r40}-C{r41}"
            d_cell.value = f"=D{r40}-D{r41}"
            e_cell.value = f"=E{r40}-E{r41}"
            c_cell.font = font_bold
            d_cell.font = font_bold
            e_cell.font = font_bold
            for c in range(1, 7):
                ws_lead.cell(cur_r, c).fill = steel_sub_fill
                ws_lead.cell(cur_r, c).border = border_subtotal

        c_cell.number_format = ACCOUNTING_FORMAT
        d_cell.number_format = ACCOUNTING_FORMAT
        e_cell.number_format = ACCOUNTING_FORMAT
        cur_r += 1

    # Link Part I Line 4 to Part III Line 42
    r4 = row_map["Line 4"]
    r42 = row_map["Line 42"]
    ws_lead.cell(r4, 3, f"=C{r42}")
    ws_lead.cell(r4, 4, f"=D{r42}")
    ws_lead.cell(r4, 5, f"=E{r42}")

    # --- PART V: OTHER EXPENSES BREAKDOWN ---
    cur_r += 2
    ws_lead.cell(cur_r, 1, "PART V — OTHER EXPENSES (Line 48 Supporting Detail for Line 27a)").font = font_section
    ws_lead.merge_cells(start_row=cur_r, start_column=1, end_row=cur_r, end_column=6)
    cur_r += 1

    part_v_accounts = [a for a in recon_result["accounts"] if a["original_line_code"] == "Line 27a"]
    part_v_start = cur_r
    if part_v_accounts:
        for a in part_v_accounts:
            ws_lead.cell(cur_r, 1, "Part V").alignment = Alignment(horizontal="center")
            ws_lead.cell(cur_r, 2, a["account"])
            ws_lead.cell(cur_r, 3, int(a["book_amount"]) if a["book_amount"] != 0 else "").number_format = ACCOUNTING_FORMAT
            net_adj = a["tax_adj_dr"] - a["tax_adj_cr"]
            ws_lead.cell(cur_r, 4, int(net_adj) if net_adj != 0 else "").number_format = ACCOUNTING_FORMAT
            ws_lead.cell(cur_r, 5, f"=C{cur_r}+D{cur_r}").number_format = ACCOUNTING_FORMAT
            ws_lead.cell(cur_r, 6, a["adj_reason"])
            for c in range(1, 7):
                ws_lead.cell(cur_r, c).border = border_cell
            cur_r += 1
    else:
        ws_lead.cell(cur_r, 1, "Part V").alignment = Alignment(horizontal="center")
        ws_lead.cell(cur_r, 2, "None reported")
        ws_lead.cell(cur_r, 3, "").number_format = ACCOUNTING_FORMAT
        ws_lead.cell(cur_r, 4, "").number_format = ACCOUNTING_FORMAT
        ws_lead.cell(cur_r, 5, f"=C{cur_r}+D{cur_r}").number_format = ACCOUNTING_FORMAT
        for c in range(1, 7):
            ws_lead.cell(cur_r, c).border = border_cell
        cur_r += 1
    part_v_end = cur_r - 1

    # Total Part V / Line 48
    row_map["Line 48"] = cur_r
    ws_lead.cell(cur_r, 1, "Line 48").alignment = Alignment(horizontal="center")
    ws_lead.cell(cur_r, 2, "TOTAL OTHER EXPENSES (Enters on Line 27a)").font = font_bold
    ws_lead.cell(cur_r, 3, f"=SUM(C{part_v_start}:C{part_v_end})").font = font_bold
    ws_lead.cell(cur_r, 3).number_format = ACCOUNTING_FORMAT
    ws_lead.cell(cur_r, 4, f"=SUM(D{part_v_start}:D{part_v_end})").font = font_bold
    ws_lead.cell(cur_r, 4).number_format = ACCOUNTING_FORMAT
    ws_lead.cell(cur_r, 5, f"=SUM(E{part_v_start}:E{part_v_end})").font = font_bold
    ws_lead.cell(cur_r, 5).number_format = ACCOUNTING_FORMAT
    for c in range(1, 7):
        ws_lead.cell(cur_r, c).fill = steel_sub_fill
        ws_lead.cell(cur_r, c).border = border_subtotal

    # Link Part II Line 27a to Part V Line 48
    r27a = row_map["Line 27a"]
    r48 = row_map["Line 48"]
    ws_lead.cell(r27a, 3, f"=C{r48}")
    ws_lead.cell(r27a, 4, f"=D{r48}")
    ws_lead.cell(r27a, 5, f"=E{r48}")

    # -------------------------------------------------------------
    # TAB 2: STANDARD SCHEDULE M-1 BOOK-TO-TAX RECONCILIATION
    # -------------------------------------------------------------
    ws_recon.views.sheetView[0].showGridLines = True
    ws_recon["A1"] = f"{parsed_data['client_name']} — Schedule M-1 Book-to-Tax Reconciliation"
    ws_recon["A1"].font = font_title
    ws_recon["A2"] = "Statutory Schedule M-1 Reconciliation: Book Net Income to Form 1040 Schedule C Line 31 Net Profit"
    ws_recon["A2"].font = font_sub

    ws_recon.merge_cells("A3:F3")
    rec_banner = ws_recon["A3"]
    if is_tied:
        rec_banner.value = "STATUS: AUDITED & BALANCED — ZERO VARIANCE ($0) TIES TO SCHEDULE C LEAD SHEET"
        rec_banner.fill = green_balanced_fill
        rec_banner.font = font_green_status
        rec_banner.alignment = Alignment(horizontal="center", vertical="center")
    else:
        rec_banner.value = f"*** STATUS: OUT OF BALANCE BY ${abs(recon_result['variance']):,.0f} — ACTION REQUIRED ***"
        rec_banner.fill = red_alert_fill
        rec_banner.font = font_red_status
        rec_banner.alignment = Alignment(horizontal="center", vertical="center")

    recon_headers = ["M-1 Line", "Reconciliation Category", "Statutory Authority", "Line Description / Itemization", "Adjustment ($)", "Cumulative ($)"]
    for c_idx, h in enumerate(recon_headers, 1):
        cell = ws_recon.cell(5, c_idx, h)
        cell.fill = navy_header_fill
        cell.font = font_header
        cell.alignment = Alignment(horizontal="center" if c_idx in [1, 5, 6] else "left", vertical="center")

    r_idx = 6
    lead_l31_row = row_map["Line 31"]

    # Line 1: Net Income (Loss) per Books
    ws_recon.cell(r_idx, 1, "Line 1").alignment = Alignment(horizontal="center")
    ws_recon.cell(r_idx, 2, "Net Income (Loss) per Books").font = font_bold
    ws_recon.cell(r_idx, 3, "General Ledger / P&L")
    ws_recon.cell(r_idx, 4, "Net income per QBO Cash-Basis Profit & Loss")
    ws_recon.cell(r_idx, 5, f"='Sch C Lead Sheet'!C{lead_l31_row}").number_format = ACCOUNTING_FORMAT
    ws_recon.cell(r_idx, 6, f"=E{r_idx}").number_format = ACCOUNTING_FORMAT
    ws_recon.cell(r_idx, 5).font = font_bold
    ws_recon.cell(r_idx, 6).font = font_bold
    for c in range(1, 7):
        ws_recon.cell(r_idx, c).fill = steel_sub_fill
        ws_recon.cell(r_idx, c).border = border_cell
    m1_l1_row = r_idx
    r_idx += 1

    # PART I: ADDITIONS TO BOOK INCOME
    ws_recon.cell(r_idx, 1, "PART I").alignment = Alignment(horizontal="center")
    ws_recon.cell(r_idx, 2, "ADDITIONS TO BOOK INCOME").font = font_section
    ws_recon.merge_cells(start_row=r_idx, start_column=2, end_row=r_idx, end_column=6)
    r_idx += 1

    additions_specs = [
        ("Line 2a", "Income Subject to Tax Not Recorded on Books", "IRC § 451", "Cash basis timing additions (e.g. prepaid customer deposits)"),
        ("Line 2b", "Other Taxable Income Not on Books", "IRC § 61", "Unrecorded gross receipts or barter income"),
        ("Line 3a", "50% Non-Deductible Meals", "IRC § 274(n)", "50% Disallowance on business meals & dining"),
        ("Line 3b", "100% Non-Deductible Entertainment", "IRC § 274(a)", "Entertainment, sporting events & amusement"),
        ("Line 3c", "Fines, Penalties & Political Expenses", "IRC § 162(f)", "Government penalties, traffic fines & political dues"),
        ("Line 3d", "Book Depreciation over Tax Depreciation", "IRC §§ 167/168", "Excess of book depreciation over tax MACRS / § 179"),
        ("Line 3e", "Self-Employed Health Insurance", "IRC § 162(l)", "Owner health insurance deducted in QBO (reclass to Sch 1 Line 17)"),
        ("Line 3f", "Owner Personal Expenses / Non-Deductible Draws", "IRC § 262", "Personal owner expenses booked to business accounts"),
        ("Line 3g", "Other Non-Deductible Book Expenses", "IRC § 162", "Other expenses recorded on books not deductible on return")
    ]

    additions_start = r_idx
    m1_items = recon_result["m1_items"]
    m1_mapping = {
        "Line 3a": m1_items["3a_meals_50"]["amount"],
        "Line 3b": m1_items["3b_entertainment"]["amount"],
        "Line 3c": m1_items["3c_penalties"]["amount"],
        "Line 3d": m1_items["3d_book_depr_excess"]["amount"],
        "Line 3e": m1_items["3e_health_ins"]["amount"],
        "Line 3f": m1_items["3f_personal_draws"]["amount"],
        "Line 3g": m1_items["3g_other_nondeduct"]["amount"],
    }

    for code, cat, auth, desc in additions_specs:
        ws_recon.cell(r_idx, 1, code).alignment = Alignment(horizontal="center")
        ws_recon.cell(r_idx, 2, cat)
        ws_recon.cell(r_idx, 3, auth)
        ws_recon.cell(r_idx, 4, desc)
        amt = m1_mapping.get(code, Decimal("0"))
        ws_recon.cell(r_idx, 5, int(amt) if amt != 0 else "").number_format = ACCOUNTING_FORMAT
        ws_recon.cell(r_idx, 6, f"=F{r_idx-1}+E{r_idx}").number_format = ACCOUNTING_FORMAT
        for c in range(1, 7):
            ws_recon.cell(r_idx, c).border = border_cell
        r_idx += 1
    additions_end = r_idx - 1

    # Line 4: Total of Additions (Line 1 + Lines 2 & 3)
    ws_recon.cell(r_idx, 1, "Line 4").alignment = Alignment(horizontal="center")
    ws_recon.cell(r_idx, 2, "TOTAL ADDITIONS (Line 1 plus Lines 2 and 3)").font = font_bold
    ws_recon.cell(r_idx, 3, "Schedule M-1")
    ws_recon.cell(r_idx, 4, "Subtotal of book net income and non-deductible items")
    ws_recon.cell(r_idx, 5, f"=E{m1_l1_row}+SUM(E{additions_start}:E{additions_end})").font = font_bold
    ws_recon.cell(r_idx, 5).number_format = ACCOUNTING_FORMAT
    ws_recon.cell(r_idx, 6, f"=E{r_idx}").font = font_bold
    ws_recon.cell(r_idx, 6).number_format = ACCOUNTING_FORMAT
    for c in range(1, 7):
        ws_recon.cell(r_idx, c).fill = steel_sub_fill
        ws_recon.cell(r_idx, c).border = border_subtotal
    m1_l4_row = r_idx
    r_idx += 2

    # PART II: DEDUCTIONS / SUBTRACTIONS FROM BOOK INCOME
    ws_recon.cell(r_idx, 1, "PART II").alignment = Alignment(horizontal="center")
    ws_recon.cell(r_idx, 2, "SUBTRACTIONS FROM BOOK INCOME").font = font_section
    ws_recon.merge_cells(start_row=r_idx, start_column=2, end_row=r_idx, end_column=6)
    r_idx += 1

    subtraction_specs = [
        ("Line 5a", "Non-Business Interest Reclassified to Schedule B", "IRC § 61", "Bank interest income exempt from Schedule C / SE tax"),
        ("Line 5b", "Non-Taxable Income & Grants Recorded on Books", "IRC § 101/108", "Exempt refunds, insurance recoveries, non-taxable income"),
        ("Line 6a", "Tax Depreciation over Book Depreciation", "IRC §§ 167/168/179", "Form 4562 MACRS, § 179 & Bonus depreciation excess over books"),
        ("Line 6b", "Standard Mileage Deduction", "IRC § 274(d)", "IRS standard mileage rate deduction in excess of actual expenses"),
        ("Line 6c", "Business Use of Home Deduction", "IRC § 280A", "Form 8829 or Simplified method home office deduction (Line 30)"),
        ("Line 6d", "Other Statutory Deductions Not on Books", "IRC § 162", "Other statutory tax deductions not charged against book income")
    ]

    subtractions_start = r_idx
    sub_mapping = {
        "Line 5a": m1_items["5a_interest_sch_b"]["amount"],
        "Line 5b": m1_items["5b_nontaxable_income"]["amount"],
        "Line 6a": m1_items["6a_tax_depr_excess"]["amount"],
        "Line 6b": m1_items["6b_mileage"]["amount"],
        "Line 6c": m1_items["6c_home_office"]["amount"],
        "Line 6d": m1_items["6d_other_tax_deduct"]["amount"],
    }

    for code, cat, auth, desc in subtraction_specs:
        ws_recon.cell(r_idx, 1, code).alignment = Alignment(horizontal="center")
        ws_recon.cell(r_idx, 2, cat)
        ws_recon.cell(r_idx, 3, auth)
        ws_recon.cell(r_idx, 4, desc)
        amt = sub_mapping.get(code, Decimal("0"))
        ws_recon.cell(r_idx, 5, int(amt) if amt != 0 else "").number_format = ACCOUNTING_FORMAT
        ws_recon.cell(r_idx, 6, f"=F{r_idx-1}-E{r_idx}").number_format = ACCOUNTING_FORMAT
        for c in range(1, 7):
            ws_recon.cell(r_idx, c).border = border_cell
        r_idx += 1
    subtractions_end = r_idx - 1

    # Line 7: Total Subtractions (Lines 5 and 6)
    ws_recon.cell(r_idx, 1, "Line 7").alignment = Alignment(horizontal="center")
    ws_recon.cell(r_idx, 2, "TOTAL SUBTRACTIONS (Lines 5 and 6)").font = font_bold
    ws_recon.cell(r_idx, 3, "Schedule M-1")
    ws_recon.cell(r_idx, 4, "Subtotal of tax deductions not on books and exempt income")
    ws_recon.cell(r_idx, 5, f"=SUM(E{subtractions_start}:E{subtractions_end})").font = font_bold
    ws_recon.cell(r_idx, 5).number_format = ACCOUNTING_FORMAT
    ws_recon.cell(r_idx, 6, f"=E{r_idx}").font = font_bold
    ws_recon.cell(r_idx, 6).number_format = ACCOUNTING_FORMAT
    for c in range(1, 7):
        ws_recon.cell(r_idx, c).fill = steel_sub_fill
        ws_recon.cell(r_idx, c).border = border_subtotal
    m1_l7_row = r_idx
    r_idx += 2

    # Line 8 / Line 31: Taxable Net Profit (Line 4 minus Line 7)
    final_tax_r = r_idx
    ws_recon.cell(r_idx, 1, "Line 8").alignment = Alignment(horizontal="center")
    ws_recon.cell(r_idx, 2, "TAXABLE NET PROFIT (Schedule C Line 31)").font = font_bold
    ws_recon.cell(r_idx, 3, "IRC § 63 / Form 1040")
    ws_recon.cell(r_idx, 4, "Reconciled Tax Net Profit (Line 4 minus Line 7)")
    ws_recon.cell(r_idx, 5, f"=E{m1_l4_row}-E{m1_l7_row}").font = font_bold
    ws_recon.cell(r_idx, 5).number_format = ACCOUNTING_FORMAT
    ws_recon.cell(r_idx, 6, f"=E{r_idx}").font = font_bold
    ws_recon.cell(r_idx, 6).number_format = ACCOUNTING_FORMAT
    for c in range(1, 7):
        ws_recon.cell(r_idx, c).fill = green_balanced_fill if is_tied else red_alert_fill
        ws_recon.cell(r_idx, c).border = border_total
    r_idx += 2

    # TIE-OUT & AUDIT VALIDATION BLOCK
    ws_recon.cell(r_idx, 2, "TIE-OUT & AUDIT VALIDATION BLOCK").font = font_section
    r_idx += 1

    ws_recon.cell(r_idx, 2, "Schedule C Line 31 per Lead Sheet:")
    ws_recon.cell(r_idx, 5, f"='Sch C Lead Sheet'!E{lead_l31_row}").number_format = ACCOUNTING_FORMAT
    r_idx += 1

    ws_recon.cell(r_idx, 2, "Schedule C Line 31 per Schedule M-1 (Line 8):")
    ws_recon.cell(r_idx, 5, f"=E{final_tax_r}").number_format = ACCOUNTING_FORMAT
    r_idx += 1

    var_row = r_idx
    ws_recon.cell(r_idx, 2, "Out of Balance Variance (Must be $0):").font = font_bold
    ws_recon.cell(r_idx, 5, f"=ROUND(E{r_idx-2}-E{r_idx-1}, 0)").font = font_bold
    ws_recon.cell(r_idx, 5).number_format = ACCOUNTING_FORMAT
    ws_recon.cell(r_idx, 6, f'=IF(ROUND(ABS(E{r_idx}), 0)=0, "TIED OUT TO PENNY ($0 VARIANCE)", "*** OUT OF BALANCE: $" & TEXT(E{r_idx}, "#,##0") & " — INVESTIGATION REQUIRED ***")').font = font_bold
    for c in range(2, 7):
        ws_recon.cell(r_idx, c).fill = green_balanced_fill if is_tied else red_alert_fill
        ws_recon.cell(r_idx, c).border = border_alert if not is_tied else border_total

    # Diagnostic Block if out of balance or suspicious unmapped
    r_idx += 2
    if not is_tied or recon_result["suspicious_unmapped"]:
        ws_recon.cell(r_idx, 2, "DIAGNOSTIC ALERTS & UNMAPPED P&L INVESTIGATION").font = font_section
        r_idx += 1
        if not is_tied:
            ws_recon.cell(r_idx, 2, "WARNING: The Lead Sheet net profit does not equal Schedule M-1 Line 8.")
            ws_recon.cell(r_idx, 2).font = font_red_status
            r_idx += 1
        if recon_result["suspicious_unmapped"]:
            ws_recon.cell(r_idx, 2, "The following accounts were in QBO 'Not mapped' or 'Unmapped' but appear to be P&L accounts:").font = font_bold
            r_idx += 1
            for u in recon_result["suspicious_unmapped"]:
                ws_recon.cell(r_idx, 2, f"• {u['account']}")
                ws_recon.cell(r_idx, 5, int(u['amount'])).number_format = ACCOUNTING_FORMAT
                ws_recon.cell(r_idx, 6, "Review in QBO Books-to-Tax mapping")
                r_idx += 1

    # -------------------------------------------------------------
    # TAB 3: ACCOUNT MAPPING & ADJUSTMENTS DETAIL
    # -------------------------------------------------------------
    ws_detail.views.sheetView[0].showGridLines = True
    ws_detail["A1"] = f"{parsed_data['client_name']} — General Ledger Account Mapping"
    ws_detail["A1"].font = font_title
    ws_detail["A2"] = "Detailed QBO Trial Balance lines with specific Dr/Cr tax adjustments"
    ws_detail["A2"].font = font_sub

    det_headers = ["QBO Account Name", "QBO Raw Tax Line", "Assigned Sch C Line", "Book Balance ($)", "Tax Dr ($)", "Tax Cr ($)", "Tax Return ($)", "Adjustment Notes"]
    for c_idx, h in enumerate(det_headers, 1):
        cell = ws_detail.cell(4, c_idx, h)
        cell.fill = navy_header_fill
        cell.font = font_header
        cell.alignment = Alignment(horizontal="center" if c_idx in [4, 5, 6, 7] else "left", vertical="center")

    d_r = 5
    for a in recon_result["accounts"]:
        ws_detail.cell(d_r, 1, a["account"])
        ws_detail.cell(d_r, 2, a["raw_tax_line"])
        ws_detail.cell(d_r, 3, a["adjusted_line_code"])
        ws_detail.cell(d_r, 4, int(a["book_amount"]) if a["book_amount"] != 0 else "").number_format = ACCOUNTING_FORMAT
        ws_detail.cell(d_r, 5, int(a["tax_adj_dr"]) if a["tax_adj_dr"] != 0 else "").number_format = ACCOUNTING_FORMAT
        ws_detail.cell(d_r, 6, int(a["tax_adj_cr"]) if a["tax_adj_cr"] != 0 else "").number_format = ACCOUNTING_FORMAT
        
        if a["is_income"]:
            ws_detail.cell(d_r, 7, f"=D{d_r}-E{d_r}+F{d_r}").number_format = ACCOUNTING_FORMAT
        else:
            ws_detail.cell(d_r, 7, f"=D{d_r}+E{d_r}-F{d_r}").number_format = ACCOUNTING_FORMAT
        
        ws_detail.cell(d_r, 8, a["adj_reason"])
        for c in range(1, 9):
            ws_detail.cell(d_r, c).border = border_cell
        d_r += 1

    # Auto-fit Column Widths across all sheets
    for ws in [ws_lead, ws_recon, ws_detail]:
        for col in ws.columns:
            max_len = max(len(str(cell.value or '')) for cell in col)
            col_letter = get_column_letter(col[0].column)
            ws.column_dimensions[col_letter].width = min(max(max_len + 3, 12), 52)

    # Safe Save with Excel Collision Handling
    try:
        wb.save(output_path)
        final_save_path = output_path
    except PermissionError:
        counter = 2
        base, ext = os.path.splitext(output_path)
        while True:
            alt_path = f"{base}_v{counter}{ext}"
            try:
                wb.save(alt_path)
                final_save_path = alt_path
                print(f"  [NOTE] Target file '{os.path.basename(output_path)}' is currently open in Excel.")
                print(f"  [AUTO-VERSION] Saved updated workpaper to '{os.path.basename(alt_path)}' instead.")
                break
            except PermissionError:
                counter += 1

    return final_save_path

def main():
    parser = argparse.ArgumentParser(description="Universal QBO to Schedule C Book-to-Tax Reconciler (v4.0)")
    parser.add_argument("-i", "--input", required=True, help="Path to QBO Tax mapping .xlsx file or exported pack folder")
    parser.add_argument("-o", "--output", help="Output path for reconciliation workpaper (.xlsx)")
    parser.add_argument("--depr", type=float, default=None, help="Form 4562 Tax Depreciation amount")
    parser.add_argument("--mileage", type=float, default=None, help="Standard mileage deduction amount")
    parser.add_argument("--home-office", type=float, default=None, help="Business use of home deduction amount")
    args = parser.parse_args()

    input_path = args.input
    if os.path.isdir(input_path):
        tax_map_file = None
        for root, dirs, files in os.walk(input_path):
            for f in files:
                if "Tax_mapping" in f and f.endswith(".xlsx"):
                    tax_map_file = os.path.join(root, f)
                    break
            if tax_map_file:
                break
        if not tax_map_file:
            print(f"Error: Could not find a 'Tax_mapping*.xlsx' file in {input_path}")
            sys.exit(1)
        input_path = tax_map_file

    parsed = parse_qbo_tax_mapping(input_path)
    custom_adjs = {}
    if args.depr is not None:
        custom_adjs["tax_depreciation"] = args.depr
    if args.mileage is not None:
        custom_adjs["mileage"] = args.mileage
    if args.home_office is not None:
        custom_adjs["home_office"] = args.home_office

    recon = run_reconciliation(parsed, custom_adjs)

    if not args.output:
        base_name = os.path.basename(input_path).replace(".xlsx", "")
        output_path = os.path.join(os.path.dirname(input_path), f"{base_name}_Sch_C_Reconciliation_Workpaper.xlsx")
    else:
        output_path = args.output

    out_file = generate_excel_workpaper(parsed, recon, output_path)

    is_tied = (recon['variance'] == Decimal("0"))
    b = recon['book_totals']
    t = recon['tax_totals']
    
    print("================================================================================")
    print(f"  UNIVERSAL QBO TO SCHEDULE C RECONCILIATION: {parsed['client_name']}")
    print(f"  Source: {input_path}")
    print(f"  Method: {parsed['accounting_method']} | Return: {parsed['form_type']} | Whole Dollar")
    print("================================================================================")
    print(f"  Book Gross Receipts (Line 1):      ${int(b['Line 1']):>14,d}")
    if b['Line 2'] != 0:
        print(f"  Book Returns & Allowances (Line 2):(${int(b['Line 2']):>14,d})")
    if b['Line 4'] != 0:
        print(f"  Book Cost of Goods Sold (Line 4): (${int(b['Line 4']):>14,d})")
        print(f"  Book Gross Profit (Line 5):        ${int(b['Line 5']):>14,d}")
    print(f"  Book Total Expenses (Line 28):    (${int(b['Line 28']):>14,d})")
    print(f"  -------------------------------------------------------------")
    print(f"  Book Net Profit/Income (Line 31):  ${int(b['Line 31']):>14,d}")
    print(f"")
    print(f"  SCHEDULE M-1 STATUTORY TAX ADJUSTMENTS:")
    if recon['adjustments']:
        for adj in recon['adjustments']:
            sign = "+" if adj['impact_on_net_income'] >= 0 else "-"
            print(f"    • [{adj['code']}] {adj['description']:<50} {sign}${int(abs(adj['impact_on_net_income'])):>9,d}")
    else:
        print("    • None identified.")
    print(f"  -------------------------------------------------------------")
    print(f"  Tax Gross Receipts (Sch C Line 1):   ${int(t['Line 1']):>14,d}")
    if t['Line 2'] != 0:
        print(f"  Tax Returns & Allowances (Line 2):  (${int(t['Line 2']):>14,d})")
    if t['Line 4'] != 0:
        print(f"  Tax Cost of Goods Sold (Line 4):   (${int(t['Line 4']):>14,d})")
        print(f"  Tax Gross Profit (Line 5):          ${int(t['Line 5']):>14,d}")
    print(f"  Tax Total Expenses (Sch C Line 28): (${int(t['Line 28']):>14,d})")
    print(f"  -------------------------------------------------------------")
    print(f"  Tax Net Profit (Sch C Line 31):      ${int(t['Line 31']):>14,d}")
    print(f"  Schedule M-1 Reconciled Net:         ${int(recon['reconciled_net']):>14,d}")
    
    if is_tied:
        print(f"  OUT OF BALANCE VARIANCE:             ${int(recon['variance']):>14,d}  [STATUS: TIED OUT TO THE DOLLAR]")
        print("================================================================================")
        print(f"  Workpaper saved: {out_file}")
        print("================================================================================")
    else:
        print("!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!")
        print(f"  [CRITICAL AUDIT ALERT] SCHEDULE C OUT OF BALANCE BY ${int(abs(recon['variance'])):,d}!")
        print(f"  Variance = Tax Net Profit (${int(t['Line 31']):,d}) - Reconciled Net (${int(recon['reconciled_net']):,d})")
        print("--------------------------------------------------------------------------------")
        print("  DIAGNOSTIC INVESTIGATION:")
        if recon['suspicious_unmapped']:
            print("  The following accounts are in QBO 'Not mapped' or 'Unmapped' but appear to be P&L:")
            for u in recon['suspicious_unmapped']:
                print(f"    • {u['account']}: ${u['amount']:,d}")
        else:
            print("  Check Tab 3 in the generated Excel workpaper to verify all P&L lines were mapped.")
        print("!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!")
        print(f"  Workpaper saved with RED alert banner: {out_file}")
        print("================================================================================")

if __name__ == "__main__":
    main()
