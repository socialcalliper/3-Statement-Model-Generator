import streamlit as st
import requests
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.formatting.rule import Rule
from openpyxl.styles.differential import DifferentialStyle
from io import BytesIO
import zipfile
from datetime import datetime

API_KEY = "YourAPIKey"
BASE_URL = "https://financialmodelingprep.com/stable"

# ==============================
# STRUCTURES
# ==============================

INCOME_STRUCTURE = [
    ("Revenue", "revenue"),
    ("Cost of Revenue", "costOfRevenue"),
    ("Gross Profit", "grossProfit"),
    ("", None),
    ("Operating Expenses", None),
    ("SG&A", "sellingGeneralAdministrativeExpenses"),
    ("R&D", "researchAndDevelopmentExpenses"),
    ("Depreciation & Amortization", "depreciationAndAmortization"),
    ("", None),
    ("Operating Income (EBIT)", "operatingIncome"),
    ("", None),
    ("Interest Expense", "interestExpense"),
    ("Pre-Tax Income (EBT)", "incomeBeforeTax"),
    ("Income Tax Expense", "incomeTaxExpense"),
    ("Net Income", "netIncome")
]

BALANCE_STRUCTURE = [
    ("ASSETS", None),
    ("Cash & Equivalents", "cashAndCashEquivalents"),
    ("Accounts Receivable", "netReceivables"),
    ("Inventory", "inventory"),
    ("Total Current Assets", "totalCurrentAssets"),
    ("", None),
    ("Property Plant & Equipment", "propertyPlantEquipmentNet"),
    ("Total Non-Current Assets", "totalNonCurrentAssets"),
    ("Total Assets", "totalAssets"),
    ("", None),
    ("LIABILITIES", None),
    ("Accounts Payable", "accountPayables"),
    ("Short-Term Debt", "shortTermDebt"),
    ("Total Current Liabilities", "totalCurrentLiabilities"),
    ("Long-Term Debt", "longTermDebt"),
    ("Total Liabilities", "totalLiabilities"),
    ("", None),
    ("EQUITY", None),
    ("Common Stock", "commonStock"),
    ("Retained Earnings", "retainedEarnings"),
    ("Total Equity", "totalStockholdersEquity")
]

CASHFLOW_STRUCTURE = [
    ("OPERATING ACTIVITIES", None),
    ("Net Income", "netIncome"),
    ("Depreciation & Amortization", "depreciationAndAmortization"),
    ("Change in Working Capital", "changeInWorkingCapital"),
    ("Net Cash from Operations", "netCashProvidedByOperatingActivities"),
    ("", None),
    ("INVESTING ACTIVITIES", None),
    ("Capital Expenditure", "capitalExpenditure"),
    ("Net Cash from Investing", "netCashUsedForInvestingActivities"),
    ("", None),
    ("FINANCING ACTIVITIES", None),
    ("Debt Issued / Repaid", "netDebtIssuance"),
    ("Dividends Paid", "dividendsPaid"),
    ("Net Cash from Financing", "netCashUsedProvidedByFinancingActivities")
]

# ==============================
# API FUNCTIONS
# ==============================

def fetch(endpoint, ticker):
    url = f"{BASE_URL}/{endpoint}"
    params = {"symbol": ticker, "apikey": API_KEY, "limit": 3, "period": "annual"}
    r = requests.get(url, params=params)
    return r.json() if r.status_code == 200 else None

def fetch_profile(ticker):
    url = f"{BASE_URL}/profile"
    r = requests.get(url, params={"symbol": ticker, "apikey": API_KEY})
    return r.json()[0] if r.status_code == 200 and r.json() else {}

# ==============================
# STYLING
# ==============================

def style_sheet(ws, hist_years):

    header_fill = PatternFill("solid", fgColor="DDDDDD")
    forecast_fill = PatternFill("solid", fgColor="D9E1F2")
    bold = Font(bold=True)

    header_row = 3

    for col in range(1, 1 + 1 + len(hist_years) + 5):
        cell = ws.cell(row=header_row, column=col)
        cell.font = bold
        cell.fill = header_fill
        cell.alignment = Alignment(horizontal="center")

    forecast_start = 2 + len(hist_years)

    for col in range(forecast_start, forecast_start + 5):
        for row in range(header_row + 1, ws.max_row + 1):
            ws.cell(row=row, column=col).fill = forecast_fill

    ws.freeze_panes = "B4"

    for col in ws.columns:
        ws.column_dimensions[col[0].column_letter].width = 16

# ==============================
# BUILD FINANCIAL SHEETS
# ==============================

def build_sheet(wb, title, structure, data, company, currency):

    ws = wb.create_sheet(title)

    ws["A1"] = company
    ws["A1"].font = Font(size=14, bold=True)

    ws["A2"] = f"All figures in {currency} millions"
    ws["A2"].font = Font(italic=True)

    data = sorted(data, key=lambda x: x.get("date", ""))[-3:]
    hist_years = [d["date"][:4] for d in data]

    headers = ["Line Item"] + hist_years + ["1","2","3","4","5"]
    ws.append([])
    ws.append([])
    ws.append(headers)

    for name, key in structure:

        if name == "":
            ws.append([""])
            continue

        if key is None:
            ws.append([name] + [""]*(len(hist_years)+5))
            ws.cell(row=ws.max_row, column=1).font = Font(bold=True)
            continue

        row = [name]

        for d in data:
            val = d.get(key)
            if isinstance(val, (int, float)):
                val = val / 1_000_000
            else:
                val = ""
            row.append(val)

        row += [""]*5
        ws.append(row)

    for row in ws.iter_rows(min_row=4, min_col=2):
        for cell in row:
            if isinstance(cell.value, (int, float)):
                cell.number_format = '#,##0'

    style_sheet(ws, hist_years)

    return ws

# ==============================
# ASSUMPTIONS SHEET
# ==============================

def build_assumptions_sheet(wb, hist_years, company, currency):

    ws = wb.create_sheet("Assumptions", 0)

    ws["A1"] = company
    ws["A1"].font = Font(size=14, bold=True)

    ws["A2"] = f"All figures in {currency} millions (Forecast Inputs Editable)"
    ws["A2"].font = Font(italic=True)

    headers = ["Driver"] + hist_years + ["1","2","3","4","5"]

    ws.append([])
    ws.append([])
    ws.append(headers)

    drivers = [
        "INCOME STATEMENT DRIVERS",
        "Revenue Growth",
        "Gross Margin",
        "SG&A % Revenue",
        "R&D % Revenue",
        "Depreciation % Revenue",
        "Tax Rate",
        "",
        "WORKING CAPITAL DRIVERS",
        "DSO (Days)",
        "DIO (Days)",
        "DPO (Days)",
        "",
        "CAPITAL STRUCTURE DRIVERS",
        "Capex % Revenue",
        "Dividend % Net Income"
    ]

    for d in drivers:
        if d == "":
            ws.append([""])
            continue

        if "DRIVERS" in d:
            ws.append([d] + [""]*(len(hist_years)+5))
            ws.cell(row=ws.max_row, column=1).font = Font(bold=True)
            continue

        ws.append([d] + [""]*(len(hist_years)+5))

    style_sheet(ws, hist_years)

    return ws

# ==============================
# BALANCE CHECK
# ==============================

def add_balance_check(ws):

    last_row = ws.max_row + 2
    ws[f"A{last_row}"] = "Balance Check"
    ws[f"A{last_row}"].font = Font(bold=True)

    red_fill = PatternFill(start_color="FFC7CE", end_color="FFC7CE", fill_type="solid")
    dxf = DifferentialStyle(fill=red_fill)

    for col in range(2, ws.max_column + 1):
        col_letter = get_column_letter(col)
        formula = f"={col_letter}10-({col_letter}16+{col_letter}20)"
        cell = ws[f"{col_letter}{last_row}"]
        cell.value = formula
        cell.number_format = '#,##0'

        rule = Rule(type="expression", dxf=dxf)
        rule.formula = [f"{col_letter}{last_row}<>0"]
        ws.conditional_formatting.add(f"{col_letter}{last_row}", rule)

# ==============================
# MODEL GENERATOR
# ==============================

def generate_models(tickers):

    zip_buffer = BytesIO()
    timestamp = datetime.now().strftime("%Y%m%d")

    with zipfile.ZipFile(zip_buffer, "w") as zf:

        for ticker in tickers:

            income = fetch("income-statement", ticker)
            balance = fetch("balance-sheet-statement", ticker)
            cashflow = fetch("cash-flow-statement", ticker)
            profile = fetch_profile(ticker)

            if not income or not balance or not cashflow:
                continue

            company = profile.get("companyName", ticker)
            currency = profile.get("currency", "USD")

            wb = Workbook()
            wb.remove(wb.active)

            income_sorted = sorted(income, key=lambda x: x.get("date", ""))[-3:]
            hist_years = [d["date"][:4] for d in income_sorted]

            build_assumptions_sheet(wb, hist_years, company, currency)
            build_sheet(wb, "Income Statement", INCOME_STRUCTURE, income, company, currency)
            balance_ws = build_sheet(wb, "Balance Sheet", BALANCE_STRUCTURE, balance, company, currency)
            build_sheet(wb, "Cash Flow", CASHFLOW_STRUCTURE, cashflow, company, currency)

            add_balance_check(balance_ws)

            file_buffer = BytesIO()
            wb.save(file_buffer)
            file_buffer.seek(0)

            zf.writestr(f"{ticker}_3StatementModel_{timestamp}.xlsx", file_buffer.read())

    zip_buffer.seek(0)
    return zip_buffer

# ==============================
# STREAMLIT UI
# ==============================

st.set_page_config(page_title="IB Model Generator", layout="wide")
st.title("🏦 Institutional 3-Statement Model Generator")

tickers_input = st.text_input("Enter tickers separated by comma", "AAPL")
tickers = [t.strip().upper() for t in tickers_input.split(",")]

if st.button("Generate Models"):

    with st.spinner("Building models..."):
        zip_file = generate_models(tickers)

    st.download_button(
        label="📥 Download All Models (ZIP)",
        data=zip_file,
        file_name="Financial_Models.zip",
        mime="application/zip"
    )
