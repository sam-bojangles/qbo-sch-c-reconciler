#!/usr/bin/env python3
"""
QBO to Schedule C Desktop Application
GUI wrapper for the Universal QBO to Schedule C Book-to-Tax Reconciler.
Enables offline, 1-click execution without terminal commands.
"""

import os
import sys
import tkinter as tk
from tkinter import ttk, filedialog, messagebox
from decimal import Decimal

# Add directory to sys.path to import reconciler engine
script_dir = os.path.dirname(os.path.abspath(__file__))
if script_dir not in sys.path:
    sys.path.insert(0, script_dir)

try:
    from qbo_sch_c_reconciler import parse_qbo_tax_mapping, run_reconciliation, generate_excel_workpaper, round_curr
except ImportError:
    messagebox.showerror(
        "Missing module",
        "qbo_sch_c_reconciler.py must remain beside qbo_sch_c_app.py."
    )
    raise

class QboSchCApp(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("QBO to Form 1040 Schedule C Reconciler")
        self.geometry("820x680")
        self.minsize(780, 620)
        
        # Color Palette
        self.navy = "#1F4E79"
        self.light_bg = "#F4F6F9"
        self.green_bg = "#E2EFDA"
        self.green_fg = "#276A3C"
        self.red_bg = "#FFC7CE"
        self.red_fg = "#9C0006"
        self.white = "#FFFFFF"

        self.configure(bg=self.light_bg)
        self.last_output_path = None

        self.build_ui()

    def build_ui(self):
        # 1. Header Frame
        header_frame = tk.Frame(self, bg=self.navy, height=75)
        header_frame.pack(fill="x", side="top")
        header_frame.pack_propagate(False)

        title_lbl = tk.Label(
            header_frame,
            text="QBO to Form 1040 Schedule C Reconciler",
            font=("Segoe UI", 16, "bold"),
            bg=self.navy,
            fg="white"
        )
        title_lbl.pack(anchor="w", padx=20, pady=(12, 2))

        sub_lbl = tk.Label(
            header_frame,
            text="100% Offline Local Engine · Universal 31-Line Master Map · Zero-Variance Audit Standard",
            font=("Segoe UI", 9),
            bg=self.navy,
            fg="#BDD7EE"
        )
        sub_lbl.pack(anchor="w", padx=20)

        # Main Scrollable Content
        main_frame = tk.Frame(self, bg=self.light_bg, padx=20, pady=15)
        main_frame.pack(fill="both", expand=True)

        # 2. File Selection Card
        file_card = tk.LabelFrame(
            main_frame,
            text=" 1. Select QBO 'Prep for Taxes' Workpaper ",
            font=("Segoe UI", 10, "bold"),
            bg=self.white,
            padx=15,
            pady=12
        )
        file_card.pack(fill="x", pady=(0, 10))

        path_row = tk.Frame(file_card, bg=self.white)
        path_row.pack(fill="x")

        self.path_var = tk.StringVar()
        self.path_entry = ttk.Entry(path_row, textvariable=self.path_var, font=("Segoe UI", 9))
        self.path_entry.pack(side="left", fill="x", expand=True, padx=(0, 8))

        btn_browse_folder = ttk.Button(path_row, text="Browse Folder...", command=self.browse_folder)
        btn_browse_folder.pack(side="right", padx=(4, 0))

        btn_browse_file = ttk.Button(path_row, text="Browse File...", command=self.browse_file)
        btn_browse_file.pack(side="right")

        tip_lbl = tk.Label(
            file_card,
            text="Select an extracted QBO export folder or the specific '*Tax_mapping*.xlsx' file.",
            font=("Segoe UI", 8, "italic"),
            bg=self.white,
            fg="#666666"
        )
        tip_lbl.pack(anchor="w", pady=(6, 0))

        # 3. Optional Adjustments Card
        opts_card = tk.LabelFrame(
            main_frame,
            text=" 2. Optional Tax Adjustments ",
            font=("Segoe UI", 10, "bold"),
            bg=self.white,
            padx=15,
            pady=12
        )
        opts_card.pack(fill="x", pady=(0, 10))

        opts_grid = tk.Frame(opts_card, bg=self.white)
        opts_grid.pack(fill="x")

        # Form 4562 Depreciation
        tk.Label(opts_grid, text="Form 4562 Tax Depreciation ($):", font=("Segoe UI", 9), bg=self.white).grid(row=0, column=0, sticky="w", pady=4)
        self.depr_var = tk.StringVar()
        self.depr_entry = ttk.Entry(opts_grid, textvariable=self.depr_var, width=14)
        self.depr_entry.grid(row=0, column=1, sticky="w", padx=(6, 18), pady=4)

        # Standard Mileage
        tk.Label(opts_grid, text="Standard Mileage ($):", font=("Segoe UI", 9), bg=self.white).grid(row=0, column=2, sticky="w", pady=4)
        self.mileage_var = tk.StringVar()
        self.mileage_entry = ttk.Entry(opts_grid, textvariable=self.mileage_var, width=14)
        self.mileage_entry.grid(row=0, column=3, sticky="w", padx=(6, 18), pady=4)

        # Home Office
        tk.Label(opts_grid, text="Home Office Deduction ($):", font=("Segoe UI", 9), bg=self.white).grid(row=0, column=4, sticky="w", pady=4)
        self.home_office_var = tk.StringVar()
        self.home_office_entry = ttk.Entry(opts_grid, textvariable=self.home_office_var, width=14)
        self.home_office_entry.grid(row=0, column=5, sticky="w", padx=(6, 0), pady=4)

        # 4. Action Buttons
        action_row = tk.Frame(main_frame, bg=self.light_bg)
        action_row.pack(fill="x", pady=(0, 10))

        self.btn_run = tk.Button(
            action_row,
            text="⚡ Run Reconciliation Workpaper",
            command=self.run_reconcile,
            font=("Segoe UI", 11, "bold"),
            bg=self.navy,
            fg="white",
            activebackground="#153654",
            activeforeground="white",
            padx=18,
            pady=7,
            relief="raised",
            cursor="hand2"
        )
        self.btn_run.pack(side="left")

        self.btn_open_excel = tk.Button(
            action_row,
            text="📊 Open Workpaper in Excel",
            command=self.open_excel,
            font=("Segoe UI", 10, "bold"),
            bg="#2E7D32",
            fg="white",
            activebackground="#1B5E20",
            activeforeground="white",
            padx=14,
            pady=6,
            relief="raised",
            cursor="hand2",
            state="disabled"
        )
        self.btn_open_excel.pack(side="left", padx=12)

        # 5. Status & Results Card
        self.results_card = tk.LabelFrame(
            main_frame,
            text=" 3. Reconciliation Results & Audit Tie-Out ",
            font=("Segoe UI", 10, "bold"),
            bg=self.white,
            padx=15,
            pady=12
        )
        self.results_card.pack(fill="both", expand=True)

        # Dynamic Status Banner
        self.banner_lbl = tk.Label(
            self.results_card,
            text="Ready to reconcile. Select a client QBO workpaper file above.",
            font=("Segoe UI", 10, "bold"),
            bg="#EAECEE",
            fg="#555555",
            pady=6
        )
        self.banner_lbl.pack(fill="x", pady=(0, 10))

        # Text output box for audit details
        self.text_output = tk.Text(
            self.results_card,
            font=("Consolas", 9),
            bg="#F8F9FA",
            fg="#222222",
            relief="solid",
            borderwidth=1,
            wrap="none"
        )
        self.text_output.pack(fill="both", expand=True)

    def browse_file(self):
        f = filedialog.askopenfilename(
            title="Select QBO Tax Mapping File",
            filetypes=[("Excel Files", "*.xlsx"), ("All Files", "*.*")]
        )
        if f:
            self.path_var.set(f)

    def browse_folder(self):
        d = filedialog.askdirectory(title="Select Extracted QBO Workpaper Folder")
        if d:
            self.path_var.set(d)

    def run_reconcile(self):
        raw_input = self.path_var.get().strip()
        if not raw_input:
            messagebox.showwarning("Missing Input", "Please select a QBO file or folder first.")
            return

        input_path = raw_input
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
                messagebox.showerror("File Not Found", f"Could not find a 'Tax_mapping*.xlsx' file in:\n{input_path}")
                return
            input_path = tax_map_file

        if not os.path.exists(input_path):
            messagebox.showerror("Error", f"Path does not exist:\n{input_path}")
            return

        # Parse custom inputs
        custom_adjs = {}
        depr_str = self.depr_var.get().strip()
        if depr_str:
            try:
                custom_adjs["tax_depreciation"] = float(depr_str)
            except ValueError:
                messagebox.showerror("Invalid Input", "Tax Depreciation must be a valid number.")
                return

        mileage_str = self.mileage_var.get().strip()
        if mileage_str:
            try:
                custom_adjs["mileage"] = float(mileage_str)
            except ValueError:
                messagebox.showerror("Invalid Input", "Mileage deduction must be a valid number.")
                return

        # Execute Engine
        try:
            # Parse home office input
            ho_str = self.home_office_var.get().strip()
            if ho_str:
                try:
                    custom_adjs["home_office"] = float(ho_str)
                except ValueError:
                    messagebox.showerror("Invalid Input", "Home Office deduction must be a valid number.")
                    return

            parsed = parse_qbo_tax_mapping(input_path)
            recon = run_reconciliation(parsed, custom_adjs)
            
            base_name = os.path.basename(input_path).replace(".xlsx", "")
            default_out = os.path.join(os.path.dirname(input_path), f"{base_name}_Sch_C_Reconciliation_Workpaper.xlsx")
            
            out_file = generate_excel_workpaper(parsed, recon, default_out)
            self.last_output_path = out_file
            self.btn_open_excel.config(state="normal")

            # Update UI Banner
            is_tied = (recon["variance"] == Decimal("0"))
            if is_tied:
                self.banner_lbl.config(
                    text="✓ BALANCED: ZERO VARIANCE ($0) TIES TO BOOK NET INCOME",
                    bg=self.green_bg,
                    fg=self.green_fg
                )
            else:
                self.banner_lbl.config(
                    text=f"⚠ CRITICAL AUDIT ALERT: OUT OF BALANCE BY ${int(abs(recon['variance'])):,d}",
                    bg=self.red_bg,
                    fg=self.red_fg
                )

            # Format Audit Summary Text
            b = recon["book_totals"]
            t = recon["tax_totals"]
            lines = []
            lines.append(f"Client: {parsed['client_name']} | Method: {parsed['accounting_method']} | Form: {parsed['form_type']} | Whole Dollar")
            lines.append(f"Workpaper Saved: {out_file}")
            lines.append("-" * 75)
            lines.append(f"{'SCHEDULE C LINE':<38} | {'BOOK AMOUNT':>15} | {'TAX RETURN':>15}")
            lines.append("-" * 75)
            lines.append(f"{'Line 1: Gross receipts or sales':<38} | ${int(b['Line 1']):>14,d} | ${int(t['Line 1']):>14,d}")
            if b['Line 2'] != 0 or t['Line 2'] != 0:
                lines.append(f"{'Line 2: Returns and allowances':<38} | (${int(b['Line 2']):>13,d}) | (${int(t['Line 2']):>13,d})")
            if b['Line 4'] != 0 or t['Line 4'] != 0:
                lines.append(f"{'Line 4: Cost of goods sold (Part III)':<38} | (${int(b['Line 4']):>13,d}) | (${int(t['Line 4']):>13,d})")
                lines.append(f"{'Line 5: Gross profit':<38} | ${int(b['Line 5']):>14,d} | ${int(t['Line 5']):>14,d}")
            if b['Line 6'] != 0 or t['Line 6'] != 0:
                lines.append(f"{'Line 6: Other income':<38} | ${int(b['Line 6']):>14,d} | ${int(t['Line 6']):>14,d}")
            lines.append(f"{'Line 7: GROSS INCOME':<38} | ${int(b['Line 7']):>14,d} | ${int(t['Line 7']):>14,d}")
            lines.append(f"{'Line 28: TOTAL EXPENSES':<38} | (${int(b['Line 28']):>13,d}) | (${int(t['Line 28']):>13,d})")
            lines.append(f"{'Line 31: NET PROFIT OR (LOSS)':<38} | ${int(b['Line 31']):>14,d} | ${int(t['Line 31']):>14,d}")
            lines.append("-" * 75)
            lines.append("SCHEDULE M-1 STATUTORY ADJUSTMENTS:")
            if recon["adjustments"]:
                for adj in recon["adjustments"]:
                    sign = "+" if adj["impact_on_net_income"] >= 0 else "-"
                    lines.append(f"  • [{adj['code']}] {adj['description'][:42]:<42} {sign}${int(abs(adj['impact_on_net_income'])):>9,d}")
            else:
                lines.append("  • None required.")
            lines.append("-" * 75)
            lines.append(f"OUT-OF-BALANCE VARIANCE: ${int(recon['variance']):,d}  [{'TIED OUT' if is_tied else 'ACTION REQUIRED'}]")
            
            if recon["suspicious_unmapped"]:
                lines.append("\nPOTENTIAL UNMAPPED P&L ACCOUNTS IN QBO:")
                for u in recon["suspicious_unmapped"]:
                    lines.append(f"  • {u['account']}: ${int(u['amount']):,d}")

            self.text_output.delete("1.0", "end")
            self.text_output.insert("1.0", "\n".join(lines))

        except Exception as e:
            messagebox.showerror("Error", f"An error occurred while reconciling:\n{str(e)}")

    def open_excel(self):
        if self.last_output_path and os.path.exists(self.last_output_path):
            try:
                os.startfile(self.last_output_path)
            except Exception as e:
                messagebox.showerror("Cannot Open File", f"Could not launch Excel:\n{str(e)}")
        else:
            messagebox.showwarning("File Missing", "No generated workpaper found to open.")

if __name__ == "__main__":
    app = QboSchCApp()
    app.mainloop()
