import os
import re
import tkinter as tk
from datetime import datetime
from decimal import Decimal
from tkinter import filedialog, messagebox

import pandas as pd
from openpyxl import load_workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

import casparser


class CAMSCASConverter:
    def __init__(self, root):
        self.root = root
        self.root.title("CAMS CAS → Professional Portfolio Excel")
        self.root.geometry("700x480")
        self.file = ""

        tk.Label(
            root,
            text="CAMS CAS Portfolio Converter",
            font=("Arial", 18, "bold"),
        ).pack(pady=15)

        tk.Button(
            root,
            text="Select CAMS CAS PDF",
            width=45,
            command=self.select_file,
        ).pack(pady=10)

        self.lbl = tk.Label(root, text="No file selected", wraplength=600)
        self.lbl.pack(pady=5)

        tk.Label(root, text="PDF Password (leave blank if none)").pack(pady=5)
        self.password = tk.Entry(root, show="*", width=45)
        self.password.pack()

        tk.Button(
            root,
            text="Generate Professional Excel",
            width=45,
            command=self.convert,
            bg="#1F4E79",
            fg="white",
        ).pack(pady=25)

        self.status = tk.Label(root, text="", fg="blue")
        self.status.pack()

    def select_file(self):
        self.file = filedialog.askopenfilename(filetypes=[("PDF Files", "*.pdf")])
        if self.file:
            self.lbl.config(text=os.path.basename(self.file))

    @staticmethod
    def safe_float(value):
        if value is None:
            return 0.0
        try:
            if isinstance(value, Decimal):
                return float(value)
            if isinstance(value, str):
                value = value.replace(",", "").strip()
            return float(value)
        except (ValueError, TypeError):
            return 0.0

    @staticmethod
    def clean_text(value):
        return re.sub(r"\s+", " ", str(value or "")).strip()

    @staticmethod
    def title_name(name):
        name = CAMSCASConverter.clean_text(name)
        if not name:
            return ""
        return " ".join(part if part.isupper() and len(part) <= 4 else part.capitalize() for part in name.split())

    @staticmethod
    def normalize_amc(amc):
        amc = CAMSCASConverter.clean_text(amc)
        if not amc:
            return "Unknown AMC"

        lookup = {
            "AXIS MUTUAL FUND": "Axis Mutual Fund",
            "FRANKLIN TEMPLETON MUTUAL FUND": "Franklin Templeton Mutual Fund",
            "HDFC MUTUAL FUND": "HDFC Mutual Fund",
            "ICICI PRUDENTIAL MUTUAL FUND": "ICICI Prudential Mutual Fund",
            "MOTILAL OSWAL MUTUAL FUND": "Motilal Oswal Mutual Fund",
            "PGIM INDIA MUTUAL FUND": "PGIM India Mutual Fund",
            "PPFAS MUTUAL FUND": "PPFAS Mutual Fund",
            "QUANT MF": "Quant Mutual Fund",
            "SBI MUTUAL FUND": "SBI Mutual Fund",
        }
        return lookup.get(amc.upper(), amc)

    @staticmethod
    def clean_folio(folio):
        folio = CAMSCASConverter.clean_text(folio)
        # Remove display-only suffixes like / 0 while preserving meaningful branch suffixes.
        folio = re.sub(r"\s*/\s*0+$", "", folio)
        return folio

    @staticmethod
    def clean_scheme(scheme):
        scheme = CAMSCASConverter.clean_text(scheme)
        if not scheme:
            return ""

        # Remove registrar / advisor / KYC / PAN tail content.
        scheme = re.sub(r"\bRegistrar\b\s*:?.*$", "", scheme, flags=re.I)
        scheme = re.sub(r"\bAdvisor\b\s*:?.*$", "", scheme, flags=re.I)
        scheme = re.sub(r"\bPAN\b\s*:?.*$", "", scheme, flags=re.I)
        scheme = re.sub(r"\bKYC\b\s*:?.*$", "", scheme, flags=re.I)

        # Remove legacy merger notes from scheme title when they appear in brackets.
        scheme = re.sub(
            r"\s*\((?:[^)]*(?:formerly|erstwhile|merged)[^)]*)\)",
            "",
            scheme,
            flags=re.I,
        )

        # Remove stray slash-number tails sometimes appended to scheme labels.
        scheme = re.sub(r"\s+/\s+\d+$", "", scheme)
        scheme = re.sub(r"\s+", " ", scheme).strip(" -:;,/")
        return scheme

    @staticmethod
    def extract_date_range(file_path):
        filename = os.path.basename(file_path)
        match = re.search(r"(\d{2})(\d{2})(\d{4})-(\d{2})(\d{2})(\d{4})", filename)
        if not match:
            return ""
        d1, m1, y1, d2, m2, y2 = match.groups()
        try:
            start = datetime(int(y1), int(m1), int(d1)).strftime("%d-%b-%Y")
            end = datetime(int(y2), int(m2), int(d2)).strftime("%d-%b-%Y")
            return f"{start} To {end}"
        except ValueError:
            return ""

    @staticmethod
    def excel_date(value):
        if not value:
            return None
        if hasattr(value, "year") and hasattr(value, "month") and hasattr(value, "day"):
            return value
        return value

    @staticmethod
    def first_non_blank(series):
        for value in series:
            if str(value or "").strip():
                return value
        return ""

    def build_dataframes(self, data):
        investor = getattr(data, "investor_info", None)
        investor_rows = [
            {"Field": "Name", "Value": self.title_name(getattr(investor, "name", ""))},
            {"Field": "Email", "Value": self.clean_text(getattr(investor, "email", ""))},
            {"Field": "Mobile", "Value": self.clean_text(getattr(investor, "mobile", ""))},
            {"Field": "Address", "Value": self.clean_text(getattr(investor, "address", ""))},
            {"Field": "Date Range", "Value": self.extract_date_range(self.file)},
        ]
        investor_df = pd.DataFrame(investor_rows)

        holdings = []
        transactions = []
        sip = []

        for folio in getattr(data, "folios", []):
            amc_name = self.normalize_amc(getattr(folio, "amc", ""))
            folio_no = self.clean_folio(getattr(folio, "folio", ""))

            for scheme_obj in getattr(folio, "schemes", []):
                scheme_name = self.clean_scheme(getattr(scheme_obj, "scheme", ""))
                valuation = getattr(scheme_obj, "valuation", None)

                market_val = self.safe_float(getattr(valuation, "value", 0))
                cost_val = self.safe_float(getattr(valuation, "cost", 0))
                nav_val = self.safe_float(getattr(valuation, "nav", 0))
                nav_date = self.excel_date(getattr(valuation, "date", None))
                closing_units = self.safe_float(getattr(scheme_obj, "close", 0))

                holdings.append(
                    {
                        "AMC": amc_name,
                        "Scheme": scheme_name,
                        "Folio": folio_no,
                        "ISIN": getattr(scheme_obj, "isin", "") or "",
                        "Closing Units": closing_units,
                        "Cost Value": cost_val,
                        "Market Value": market_val,
                        "NAV": nav_val,
                        "NAV Date": nav_date,
                        "Gain/Loss": market_val - cost_val,
                    }
                )

                for tx in getattr(scheme_obj, "transactions", []) or []:
                    tx_desc = self.clean_text(getattr(tx, "description", ""))
                    tx_type = str(getattr(tx, "type", "") or "")
                    tx_row = {
                        "AMC": amc_name,
                        "Scheme": scheme_name,
                        "Folio": folio_no,
                        "Date": self.excel_date(getattr(tx, "date", None)),
                        "Transaction": tx_desc,
                        "Type": tx_type,
                        "Amount": self.safe_float(getattr(tx, "amount", None)),
                        "Units": self.safe_float(getattr(tx, "units", None)),
                        "NAV": self.safe_float(getattr(tx, "nav", None)),
                        "Balance Units": self.safe_float(getattr(tx, "balance", None)),
                    }
                    transactions.append(tx_row)

                    if "SIP" in tx_desc.upper() or "SYSTEMATIC" in tx_desc.upper():
                        sip.append(
                            {
                                "AMC": amc_name,
                                "Scheme": scheme_name,
                                "Folio": folio_no,
                                "Date": tx_row["Date"],
                                "Amount": tx_row["Amount"],
                                "Type": tx_type,
                            }
                        )

        if not holdings:
            raise ValueError("No holdings found. Check password or file validity.")

        holdings_df = pd.DataFrame(holdings)
        holdings_df = holdings_df.sort_values(["AMC", "Scheme", "Folio"], kind="stable").reset_index(drop=True)

        scheme_summary_df = (
            holdings_df.groupby(["AMC", "Scheme"], as_index=False)
            .agg(
                {
                    "Folio": lambda s: ", ".join(sorted({x for x in s if str(x).strip()})),
                    "ISIN": self.first_non_blank,
                    "Closing Units": "sum",
                    "Cost Value": "sum",
                    "Market Value": "sum",
                    "NAV": "last",
                    "NAV Date": "max",
                }
            )
            .sort_values(["AMC", "Scheme"], kind="stable")
            .reset_index(drop=True)
        )
        scheme_summary_df["Gain/Loss"] = scheme_summary_df["Market Value"] - scheme_summary_df["Cost Value"]

        portfolio_summary_df = (
            scheme_summary_df.groupby("AMC", as_index=False)
            .agg(
                {
                    "Scheme": "count",
                    "Closing Units": "sum",
                    "Cost Value": "sum",
                    "Market Value": "sum",
                    "Gain/Loss": "sum",
                }
            )
            .rename(columns={"Scheme": "No. of Schemes"})
            .sort_values(["AMC"], kind="stable")
            .reset_index(drop=True)
        )

        transactions_df = pd.DataFrame(transactions)
        if transactions_df.empty:
            transactions_df = pd.DataFrame(
                columns=["AMC", "Scheme", "Folio", "Date", "Transaction", "Type", "Amount", "Units", "NAV", "Balance Units"]
            )
        else:
            transactions_df = transactions_df.sort_values(["AMC", "Scheme", "Date"], kind="stable").reset_index(drop=True)

        sip_df = pd.DataFrame(sip)
        if sip_df.empty:
            sip_df = pd.DataFrame(columns=["AMC", "Scheme", "Folio", "Date", "Amount", "Type"])
        else:
            sip_df = sip_df.sort_values(["AMC", "Scheme", "Date"], kind="stable").reset_index(drop=True)

        summary_df = pd.DataFrame(
            {
                "Metric": [
                    "Investor Name",
                    "Total Portfolio Value",
                    "Total Cost",
                    "Total Unrealized Gain/Loss",
                    "Number of AMCs",
                    "Number of Schemes",
                    "Number of Folios",
                ],
                "Value": [
                    self.title_name(getattr(investor, "name", "")),
                    round(float(holdings_df["Market Value"].sum()), 2),
                    round(float(holdings_df["Cost Value"].sum()), 2),
                    round(float(holdings_df["Gain/Loss"].sum()), 2),
                    int(portfolio_summary_df["AMC"].nunique()),
                    int(scheme_summary_df.shape[0]),
                    int(holdings_df["Folio"].nunique()),
                ],
            }
        )

        return {
            "Investor Details": investor_df,
            "Portfolio Summary": portfolio_summary_df,
            "Scheme Summary": scheme_summary_df,
            "Holdings": holdings_df,
            "Transactions": transactions_df,
            "SIP Tracker": sip_df,
            "Summary": summary_df,
        }

    def convert(self):
        try:
            if not self.file:
                raise ValueError("Please select a PDF file")

            self.status.config(text="Parsing PDF... Please wait")
            self.root.update_idletasks()

            pwd = self.password.get().strip() or None
            data = casparser.read_cas_pdf(self.file, password=pwd)
            frames = self.build_dataframes(data)

            output = os.path.splitext(self.file)[0] + "_PROFESSIONAL_Portfolio.xlsx"
            with pd.ExcelWriter(output, engine="openpyxl") as writer:
                for sheet_name, df in frames.items():
                    df.to_excel(writer, sheet_name=sheet_name, index=False)

            self.format_excel(output)
            self.status.config(text="Completed!")
            messagebox.showinfo("Success", f"Professional Excel generated!\n\n{output}")

            if os.name == "nt":
                os.startfile(output)

        except Exception as exc:
            self.status.config(text="")
            messagebox.showerror("Error", f"Failed:\n{exc}")

    def format_excel(self, file_path):
        wb = load_workbook(file_path)
        header_fill = PatternFill(start_color="1F4E79", end_color="1F4E79", fill_type="solid")
        header_font = Font(color="FFFFFF", bold=True, size=12)
        alt_fill = PatternFill(start_color="F0F4F8", end_color="F0F4F8", fill_type="solid")
        border = Border(
            left=Side(style="thin"),
            right=Side(style="thin"),
            top=Side(style="thin"),
            bottom=Side(style="thin"),
        )
        positive_fill = PatternFill("solid", fgColor="E2F0D9")
        negative_fill = PatternFill("solid", fgColor="FFCCCC")
        date_columns = {"Date", "NAV Date"}
        money_keywords = {"Value", "Amount", "Cost", "Gain", "NAV"}
        unit_keywords = {"Units"}

        for ws in wb.worksheets:
            ws.freeze_panes = "A2"
            if ws.max_row > 1:
                ws.auto_filter.ref = ws.dimensions

            for cell in ws[1]:
                cell.fill = header_fill
                cell.font = header_font
                cell.alignment = Alignment(horizontal="center", vertical="center")
                cell.border = border

            headers = [cell.value for cell in ws[1]]
            for idx, col in enumerate(ws.columns, 1):
                col_letter = get_column_letter(idx)
                header = str(headers[idx - 1] or "")
                max_len = len(header)

                for cell in col:
                    if cell.row > 1 and cell.row % 2 == 0:
                        cell.fill = alt_fill

                    cell.border = border

                    if cell.value not in (None, ""):
                        max_len = max(max_len, len(str(cell.value)))

                    if cell.row == 1:
                        continue

                    if header in date_columns and cell.value:
                        cell.number_format = "DD-MMM-YYYY"
                        cell.alignment = Alignment(horizontal="center", vertical="center")
                    elif any(keyword in header for keyword in money_keywords):
                        cell.number_format = "#,##0.00"
                        cell.alignment = Alignment(horizontal="right", vertical="center")
                    elif any(keyword in header for keyword in unit_keywords):
                        cell.number_format = "#,##0.000"
                        cell.alignment = Alignment(horizontal="right", vertical="center")
                    else:
                        cell.alignment = Alignment(vertical="center")

                width = min(max(max_len + 4, 14), 45)
                ws.column_dimensions[col_letter].width = width

            if ws.title in {"Holdings", "Scheme Summary", "Portfolio Summary"}:
                gain_col = None
                for cell in ws[1]:
                    if cell.value == "Gain/Loss":
                        gain_col = cell.column
                        break
                if gain_col:
                    for row in range(2, ws.max_row + 1):
                        gain_cell = ws.cell(row=row, column=gain_col)
                        gain_val = self.safe_float(gain_cell.value)
                        if gain_val < 0:
                            gain_cell.fill = negative_fill
                        elif gain_val > 0:
                            gain_cell.fill = positive_fill

            if ws.title == "Investor Details":
                ws.freeze_panes = None
                ws.column_dimensions["A"].width = 20
                ws.column_dimensions["B"].width = 70

            if ws.title == "Summary":
                ws.freeze_panes = None
                ws.column_dimensions["A"].width = 35
                ws.column_dimensions["B"].width = 30

        wb.save(file_path)


if __name__ == "__main__":
    root = tk.Tk()
    app = CAMSCASConverter(root)
    root.mainloop()