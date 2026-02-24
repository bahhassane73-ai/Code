#!/usr/bin/env python3
"""Generate AI_Financial_Intelligence_System.xlsx"""

import openpyxl
from openpyxl.styles import (
    Font, PatternFill, Alignment, Border, Side, numbers
)
from openpyxl.utils import get_column_letter
from copy import copy

wb = openpyxl.Workbook()

# ── Color palette ──────────────────────────────────────────────
DARK_NAVY  = "1B2A4A"
MID_NAVY   = "2C3E6B"
ACCENT     = "3A7CA5"
LIGHT_GRAY = "F2F2F2"
WHITE      = "FFFFFF"
BORDER_CLR = "B0B0B0"

# ── Reusable styles ───────────────────────────────────────────
title_font    = Font(name="Calibri", size=16, bold=True, color=WHITE)
section_font  = Font(name="Calibri", size=12, bold=True, color=WHITE)
header_font   = Font(name="Calibri", size=10, bold=True, color=WHITE)
label_font    = Font(name="Calibri", size=10, color="1B2A4A")
value_font    = Font(name="Calibri", size=10, bold=True, color="1B2A4A")
desc_font     = Font(name="Calibri", size=9, italic=True, color="666666")
normal_font   = Font(name="Calibri", size=10, color="333333")

title_fill    = PatternFill("solid", fgColor=DARK_NAVY)
section_fill  = PatternFill("solid", fgColor=MID_NAVY)
header_fill   = PatternFill("solid", fgColor=ACCENT)
alt_fill      = PatternFill("solid", fgColor=LIGHT_GRAY)
white_fill    = PatternFill("solid", fgColor=WHITE)

thin_border = Border(
    left=Side(style="thin", color=BORDER_CLR),
    right=Side(style="thin", color=BORDER_CLR),
    top=Side(style="thin", color=BORDER_CLR),
    bottom=Side(style="thin", color=BORDER_CLR),
)

center_align = Alignment(horizontal="center", vertical="center", wrap_text=True)
left_align   = Alignment(horizontal="left", vertical="center", wrap_text=True)
right_align  = Alignment(horizontal="right", vertical="center")


def set_col_widths(ws, widths):
    for i, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(i)].width = w


def write_title(ws, row, text, cols=5):
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=cols)
    c = ws.cell(row=row, column=1, value=text)
    c.font = title_font
    c.fill = title_fill
    c.alignment = Alignment(horizontal="center", vertical="center")
    for col in range(1, cols + 1):
        ws.cell(row=row, column=col).fill = title_fill
    ws.row_dimensions[row].height = 36


def write_section(ws, row, text, cols=5):
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=cols)
    c = ws.cell(row=row, column=1, value=text)
    c.font = section_font
    c.fill = section_fill
    c.alignment = Alignment(horizontal="left", vertical="center")
    for col in range(1, cols + 1):
        ws.cell(row=row, column=col).fill = section_fill
    ws.row_dimensions[row].height = 28


def write_headers(ws, row, headers):
    for i, h in enumerate(headers, 1):
        c = ws.cell(row=row, column=i, value=h)
        c.font = header_font
        c.fill = header_fill
        c.alignment = center_align
        c.border = thin_border
    ws.row_dimensions[row].height = 22


def write_input_row(ws, row, data, is_alt=False):
    """data = [variable, description, value, unit]"""
    fills = [alt_fill if is_alt else white_fill] * 5
    fonts = [label_font, desc_font, value_font, normal_font]
    aligns = [left_align, left_align, right_align, center_align]
    for i, val in enumerate(data):
        c = ws.cell(row=row, column=i + 1, value=val)
        c.font = fonts[i] if i < len(fonts) else normal_font
        c.fill = fills[i]
        c.alignment = aligns[i] if i < len(aligns) else center_align
        c.border = thin_border
    ws.row_dimensions[row].height = 20


def apply_pct_format(ws, row, col):
    ws.cell(row=row, column=col).number_format = '0.00%'


def apply_dollar_format(ws, row, col):
    ws.cell(row=row, column=col).number_format = '#,##0'


def apply_ratio_format(ws, row, col):
    ws.cell(row=row, column=col).number_format = '0.00'


# ═══════════════════════════════════════════════════════════════
# SHEET 1: INPUTS
# ═══════════════════════════════════════════════════════════════
ws_inputs = wb.active
ws_inputs.title = "Inputs"
ws_inputs.sheet_properties.tabColor = DARK_NAVY
set_col_widths(ws_inputs, [30, 38, 18, 10])

r = 1
write_title(ws_inputs, r, "AI FINANCIAL INTELLIGENCE SYSTEM — INPUT PARAMETERS", 4)

# ─── A. Macroeconomic Assumptions ─────────────────────────────
r = 3
write_section(ws_inputs, r, "A. Macroeconomic Assumptions", 4)
r = 4
write_headers(ws_inputs, r, ["Variable", "Description", "Value", "Unit"])

macro_data = [
    ["Risk-Free Rate",       "10-year government bond yield",          0.0350, "%"],
    ["Inflation Rate",       "Annual consumer price index change",     0.0250, "%"],
    ["GDP Growth",           "Real gross domestic product growth",     0.0220, "%"],
    ["Market Risk Premium",  "Excess return over risk-free rate",     0.0550, "%"],
    ["Central Bank Rate",    "Benchmark interest rate",               0.0425, "%"],
]

for i, d in enumerate(macro_data):
    r = 5 + i
    write_input_row(ws_inputs, r, d, is_alt=(i % 2 == 1))
    apply_pct_format(ws_inputs, r, 3)

# ─── B. Company Assumptions ───────────────────────────────────
r = 11
write_section(ws_inputs, r, "B. Company Assumptions", 4)
r = 12
write_headers(ws_inputs, r, ["Variable", "Description", "Value", "Unit"])

company_data = [
    ["Revenue Growth",   "Year-over-year revenue increase",       0.0800, "%"],
    ["EBITDA Margin",    "EBITDA as percentage of revenue",       0.2200, "%"],
    ["Tax Rate",         "Effective corporate tax rate",          0.2500, "%"],
    ["Cost of Debt",     "After-tax cost of borrowed capital",    0.0450, "%"],
    ["Cost of Equity",   "Required return on equity (CAPM)",     0.0900, "%"],
    ["WACC",             "Weighted average cost of capital",      None,   "%"],
]

for i, d in enumerate(company_data):
    r_row = 13 + i
    write_input_row(ws_inputs, r_row, d, is_alt=(i % 2 == 1))
    if d[0] == "WACC":
        # WACC = 60% equity + 40% debt (simplified)
        ws_inputs.cell(row=r_row, column=3).value = None
        ws_inputs.cell(row=r_row, column=3, value=None)
        # Formula: =0.6*CostOfEquity + 0.4*CostOfDebt*(1-TaxRate)
        ws_inputs.cell(row=r_row, column=3).value = "=0.6*C17+0.4*C16*(1-C15)"
        ws_inputs.cell(row=r_row, column=3).font = value_font
        ws_inputs.cell(row=r_row, column=3).number_format = '0.00%'
    else:
        apply_pct_format(ws_inputs, r_row, 3)

# ─── C. Portfolio Assumptions ─────────────────────────────────
r = 20
write_section(ws_inputs, r, "C. Portfolio Assumptions", 4)
r = 21
write_headers(ws_inputs, r, ["Variable", "Description", "Value", "Unit"])

portfolio_data = [
    ["Expected Return",     "Annualized expected portfolio return",  0.1000,  "%"],
    ["Volatility",          "Annualized standard deviation",         0.1500,  "%"],
    ["Correlation",         "Average inter-asset correlation",       0.35,    "ratio"],
    ["Equity Weight",       "Allocation to equities",                0.60,    "%"],
    ["Fixed Income Weight", "Allocation to fixed income",            0.30,    "%"],
    ["Alternatives Weight", "Allocation to alternative assets",      0.10,    "%"],
    ["Investment Horizon",  "Target holding period in years",        5,       "years"],
]

for i, d in enumerate(portfolio_data):
    r_row = 22 + i
    write_input_row(ws_inputs, r_row, d, is_alt=(i % 2 == 1))
    if d[3] == "%":
        apply_pct_format(ws_inputs, r_row, 3)
    elif d[3] == "ratio":
        apply_ratio_format(ws_inputs, r_row, 3)

# ─── D. Forecast Assumptions ─────────────────────────────────
r = 30
write_section(ws_inputs, r, "D. Forecast Assumptions", 4)
r = 31
write_headers(ws_inputs, r, ["Variable", "Description", "Value", "Unit"])

forecast_data = [
    ["Optimistic Growth Rate",  "High-case revenue growth",       0.1200,  "%"],
    ["Base Case Growth Rate",   "Most likely revenue growth",     0.0800,  "%"],
    ["Pessimistic Growth Rate", "Low-case revenue growth",        0.0300,  "%"],
    ["Discount Rate",           "Rate used for present value",    0.1000,  "%"],
]

for i, d in enumerate(forecast_data):
    r_row = 32 + i
    write_input_row(ws_inputs, r_row, d, is_alt=(i % 2 == 1))
    apply_pct_format(ws_inputs, r_row, 3)

# Freeze pane
ws_inputs.freeze_panes = "A2"


# ═══════════════════════════════════════════════════════════════
# SHEET 2: COMPANY ANALYSIS
# ═══════════════════════════════════════════════════════════════
ws_company = wb.create_sheet("Company Analysis")
ws_company.sheet_properties.tabColor = MID_NAVY
set_col_widths(ws_company, [28, 20, 20, 20, 20, 20])

r = 1
write_title(ws_company, r, "COMPANY FINANCIAL ANALYSIS", 6)

r = 3
write_section(ws_company, r, "Income Statement Summary (in $000s)", 6)
r = 4
write_headers(ws_company, r, ["Metric", "Year 1", "Year 2", "Year 3", "Year 4", "Year 5"])

# Base revenue
base_revenue = 100000

company_metrics = [
    # Row 5: Revenue
    {
        "label": "Revenue",
        "formulas": [
            base_revenue,
            f"=B5*(1+Inputs!C13)",
            f"=C5*(1+Inputs!C13)",
            f"=D5*(1+Inputs!C13)",
            f"=E5*(1+Inputs!C13)",
        ],
        "fmt": "#,##0",
    },
    # Row 6: EBITDA
    {
        "label": "EBITDA",
        "formulas": [
            f"=B5*Inputs!C14",
            f"=C5*Inputs!C14",
            f"=D5*Inputs!C14",
            f"=E5*Inputs!C14",
            f"=F5*Inputs!C14",
        ],
        "fmt": "#,##0",
    },
    # Row 7: Depreciation & Amortization (assume 5% of revenue)
    {
        "label": "Depreciation & Amortization",
        "formulas": [
            f"=B5*0.05",
            f"=C5*0.05",
            f"=D5*0.05",
            f"=E5*0.05",
            f"=F5*0.05",
        ],
        "fmt": "#,##0",
    },
    # Row 8: EBIT
    {
        "label": "EBIT",
        "formulas": [
            f"=B6-B7",
            f"=C6-C7",
            f"=D6-D7",
            f"=E6-E7",
            f"=F6-F7",
        ],
        "fmt": "#,##0",
    },
    # Row 9: Interest Expense (assume 3% of revenue)
    {
        "label": "Interest Expense",
        "formulas": [
            f"=B5*0.03",
            f"=C5*0.03",
            f"=D5*0.03",
            f"=E5*0.03",
            f"=F5*0.03",
        ],
        "fmt": "#,##0",
    },
    # Row 10: Pre-Tax Income
    {
        "label": "Pre-Tax Income",
        "formulas": [
            f"=B8-B9",
            f"=C8-C9",
            f"=D8-D9",
            f"=E8-E9",
            f"=F8-F9",
        ],
        "fmt": "#,##0",
    },
    # Row 11: Tax
    {
        "label": "Tax",
        "formulas": [
            f"=B10*Inputs!C15",
            f"=C10*Inputs!C15",
            f"=D10*Inputs!C15",
            f"=E10*Inputs!C15",
            f"=F10*Inputs!C15",
        ],
        "fmt": "#,##0",
    },
    # Row 12: Net Income
    {
        "label": "Net Income",
        "formulas": [
            f"=B10-B11",
            f"=C10-C11",
            f"=D10-D11",
            f"=E10-E11",
            f"=F10-F11",
        ],
        "fmt": "#,##0",
    },
]

for i, m in enumerate(company_metrics):
    row = 5 + i
    c = ws_company.cell(row=row, column=1, value=m["label"])
    c.font = label_font
    c.alignment = left_align
    c.border = thin_border
    c.fill = alt_fill if i % 2 == 1 else white_fill
    for j, formula in enumerate(m["formulas"]):
        c = ws_company.cell(row=row, column=2 + j, value=formula)
        c.font = value_font
        c.alignment = right_align
        c.border = thin_border
        c.number_format = m["fmt"]
        c.fill = alt_fill if i % 2 == 1 else white_fill

# ─── Key Ratios ───────────────────────────────────────────────
r = 14
write_section(ws_company, r, "Key Financial Ratios", 6)
r = 15
write_headers(ws_company, r, ["Ratio", "Year 1", "Year 2", "Year 3", "Year 4", "Year 5"])

ratios = [
    # Row 16: ROE (Net Income / Equity, assume equity = 40% of revenue)
    {
        "label": "ROE (Return on Equity)",
        "formulas": [f"=B12/(B5*0.4)", f"=C12/(C5*0.4)", f"=D12/(D5*0.4)", f"=E12/(E5*0.4)", f"=F12/(F5*0.4)"],
        "fmt": "0.00%",
    },
    # Row 17: ROA (Net Income / Total Assets, assume assets = 80% of revenue)
    {
        "label": "ROA (Return on Assets)",
        "formulas": [f"=B12/(B5*0.8)", f"=C12/(C5*0.8)", f"=D12/(D5*0.8)", f"=E12/(E5*0.8)", f"=F12/(F5*0.8)"],
        "fmt": "0.00%",
    },
    # Row 18: EBITDA Margin
    {
        "label": "EBITDA Margin",
        "formulas": [f"=B6/B5", f"=C6/C5", f"=D6/D5", f"=E6/E5", f"=F6/F5"],
        "fmt": "0.00%",
    },
    # Row 19: Net Margin
    {
        "label": "Net Profit Margin",
        "formulas": [f"=B12/B5", f"=C12/C5", f"=D12/D5", f"=E12/E5", f"=F12/F5"],
        "fmt": "0.00%",
    },
    # Row 20: Debt/EBITDA (assume debt = 30% of revenue)
    {
        "label": "Debt / EBITDA",
        "formulas": [f"=(B5*0.3)/B6", f"=(C5*0.3)/C6", f"=(D5*0.3)/D6", f"=(E5*0.3)/E6", f"=(F5*0.3)/F6"],
        "fmt": "0.00x",
    },
]

for i, m in enumerate(ratios):
    row = 16 + i
    c = ws_company.cell(row=row, column=1, value=m["label"])
    c.font = label_font
    c.alignment = left_align
    c.border = thin_border
    c.fill = alt_fill if i % 2 == 1 else white_fill
    for j, formula in enumerate(m["formulas"]):
        c = ws_company.cell(row=row, column=2 + j, value=formula)
        c.font = value_font
        c.alignment = right_align
        c.border = thin_border
        c.number_format = m["fmt"]
        c.fill = alt_fill if i % 2 == 1 else white_fill

ws_company.freeze_panes = "B2"


# ═══════════════════════════════════════════════════════════════
# SHEET 3: PORTFOLIO
# ═══════════════════════════════════════════════════════════════
ws_portfolio = wb.create_sheet("Portfolio")
ws_portfolio.sheet_properties.tabColor = ACCENT
set_col_widths(ws_portfolio, [28, 20, 20, 20, 20])

r = 1
write_title(ws_portfolio, r, "PORTFOLIO ANALYTICS", 5)

# ─── Portfolio Summary ────────────────────────────────────────
r = 3
write_section(ws_portfolio, r, "Portfolio Performance Metrics", 5)
r = 4
write_headers(ws_portfolio, r, ["Metric", "Value", "Formula", "", ""])

portfolio_metrics = [
    ["Expected Return",     "=Inputs!C22",                                   "Weighted average of asset returns"],
    ["Portfolio Volatility", "=Inputs!C23",                                  "Annualized standard deviation"],
    ["Sharpe Ratio",        "=(Inputs!C22-Inputs!C5)/Inputs!C23",           "(E[R] - Rf) / Volatility"],
    ["Risk-Free Rate",      "=Inputs!C5",                                    "From macroeconomic inputs"],
    ["Investment Horizon",  "=Inputs!C28",                                   "Target holding period"],
]

for i, d in enumerate(portfolio_metrics):
    row = 5 + i
    c = ws_portfolio.cell(row=row, column=1, value=d[0])
    c.font = label_font; c.alignment = left_align; c.border = thin_border
    c.fill = alt_fill if i % 2 == 1 else white_fill

    c = ws_portfolio.cell(row=row, column=2, value=d[1])
    c.font = value_font; c.alignment = right_align; c.border = thin_border
    c.fill = alt_fill if i % 2 == 1 else white_fill
    if "%" in d[0] or "Return" in d[0] or "Volatility" in d[0] or "Rate" in d[0]:
        c.number_format = "0.00%"
    elif "Sharpe" in d[0]:
        c.number_format = "0.00"

    c = ws_portfolio.cell(row=row, column=3, value=d[2])
    c.font = desc_font; c.alignment = left_align; c.border = thin_border
    c.fill = alt_fill if i % 2 == 1 else white_fill

# ─── Asset Allocation Table ──────────────────────────────────
r = 11
write_section(ws_portfolio, r, "Asset Allocation", 5)
r = 12
write_headers(ws_portfolio, r, ["Asset Class", "Weight", "Expected Return", "Volatility", "Contribution"])

assets = [
    ["Equities",       "=Inputs!C25", 0.10,  0.18],
    ["Fixed Income",   "=Inputs!C26", 0.04,  0.05],
    ["Alternatives",   "=Inputs!C27", 0.08,  0.12],
]

for i, a in enumerate(assets):
    row = 13 + i
    c = ws_portfolio.cell(row=row, column=1, value=a[0])
    c.font = label_font; c.alignment = left_align; c.border = thin_border
    c.fill = alt_fill if i % 2 == 1 else white_fill

    c = ws_portfolio.cell(row=row, column=2, value=a[1])
    c.font = value_font; c.alignment = right_align; c.border = thin_border
    c.number_format = "0.00%"
    c.fill = alt_fill if i % 2 == 1 else white_fill

    c = ws_portfolio.cell(row=row, column=3, value=a[2])
    c.font = value_font; c.alignment = right_align; c.border = thin_border
    c.number_format = "0.00%"
    c.fill = alt_fill if i % 2 == 1 else white_fill

    c = ws_portfolio.cell(row=row, column=4, value=a[3])
    c.font = value_font; c.alignment = right_align; c.border = thin_border
    c.number_format = "0.00%"
    c.fill = alt_fill if i % 2 == 1 else white_fill

    # Contribution = Weight * Expected Return
    c = ws_portfolio.cell(row=row, column=5, value=f"=B{row}*C{row}")
    c.font = value_font; c.alignment = right_align; c.border = thin_border
    c.number_format = "0.00%"
    c.fill = alt_fill if i % 2 == 1 else white_fill

# Total row
row = 16
c = ws_portfolio.cell(row=row, column=1, value="TOTAL")
c.font = Font(name="Calibri", size=10, bold=True, color=DARK_NAVY)
c.alignment = left_align; c.border = thin_border; c.fill = PatternFill("solid", fgColor="D9E2F3")

c = ws_portfolio.cell(row=row, column=2, value="=SUM(B13:B15)")
c.font = Font(name="Calibri", size=10, bold=True, color=DARK_NAVY)
c.alignment = right_align; c.border = thin_border; c.number_format = "0.00%"
c.fill = PatternFill("solid", fgColor="D9E2F3")

for col in [3, 4]:
    c = ws_portfolio.cell(row=row, column=col, value="")
    c.border = thin_border; c.fill = PatternFill("solid", fgColor="D9E2F3")

c = ws_portfolio.cell(row=row, column=5, value="=SUM(E13:E15)")
c.font = Font(name="Calibri", size=10, bold=True, color=DARK_NAVY)
c.alignment = right_align; c.border = thin_border; c.number_format = "0.00%"
c.fill = PatternFill("solid", fgColor="D9E2F3")

ws_portfolio.freeze_panes = "A2"


# ═══════════════════════════════════════════════════════════════
# SHEET 4: FORECAST
# ═══════════════════════════════════════════════════════════════
ws_forecast = wb.create_sheet("Forecast")
ws_forecast.sheet_properties.tabColor = "2E8B57"
set_col_widths(ws_forecast, [28, 20, 20, 20, 20])

r = 1
write_title(ws_forecast, r, "3-YEAR REVENUE FORECAST — SCENARIO ANALYSIS", 5)

# ─── Base Revenue ─────────────────────────────────────────────
r = 3
write_section(ws_forecast, r, "Revenue Projections ($000s)", 5)
r = 4
write_headers(ws_forecast, r, ["Scenario", "Base Year", "Year 1", "Year 2", "Year 3"])

# Row 5: Optimistic
scenarios = [
    ["Optimistic",   "Inputs!C32"],
    ["Base Case",    "Inputs!C33"],
    ["Pessimistic",  "Inputs!C34"],
]

base_rev = 100000
for i, (name, rate_ref) in enumerate(scenarios):
    row = 5 + i
    c = ws_forecast.cell(row=row, column=1, value=name)
    c.font = label_font; c.alignment = left_align; c.border = thin_border
    c.fill = alt_fill if i % 2 == 1 else white_fill

    c = ws_forecast.cell(row=row, column=2, value=base_rev)
    c.font = value_font; c.alignment = right_align; c.border = thin_border
    c.number_format = "#,##0"; c.fill = alt_fill if i % 2 == 1 else white_fill

    for yr in range(3):
        col = 3 + yr
        prev_col = get_column_letter(col - 1)
        c = ws_forecast.cell(row=row, column=col, value=f"={prev_col}{row}*(1+{rate_ref})")
        c.font = value_font; c.alignment = right_align; c.border = thin_border
        c.number_format = "#,##0"; c.fill = alt_fill if i % 2 == 1 else white_fill

# ─── Growth Rates Reference ──────────────────────────────────
r = 9
write_section(ws_forecast, r, "Growth Rate Assumptions", 5)
r = 10
write_headers(ws_forecast, r, ["Scenario", "Growth Rate", "Source", "", ""])

growth_refs = [
    ["Optimistic",  "=Inputs!C32", "From Inputs sheet"],
    ["Base Case",   "=Inputs!C33", "From Inputs sheet"],
    ["Pessimistic", "=Inputs!C34", "From Inputs sheet"],
    ["Discount Rate","=Inputs!C35", "From Inputs sheet"],
]

for i, d in enumerate(growth_refs):
    row = 11 + i
    c = ws_forecast.cell(row=row, column=1, value=d[0])
    c.font = label_font; c.alignment = left_align; c.border = thin_border
    c.fill = alt_fill if i % 2 == 1 else white_fill

    c = ws_forecast.cell(row=row, column=2, value=d[1])
    c.font = value_font; c.alignment = right_align; c.border = thin_border
    c.number_format = "0.00%"; c.fill = alt_fill if i % 2 == 1 else white_fill

    c = ws_forecast.cell(row=row, column=3, value=d[2])
    c.font = desc_font; c.alignment = left_align; c.border = thin_border
    c.fill = alt_fill if i % 2 == 1 else white_fill

# ─── Present Value Analysis ──────────────────────────────────
r = 16
write_section(ws_forecast, r, "Present Value of Year 3 Revenue", 5)
r = 17
write_headers(ws_forecast, r, ["Scenario", "Year 3 Revenue", "Discount Rate", "PV (Year 3)", ""])

pv_rows = [
    ["Optimistic",  f"=E5",  "=Inputs!C35"],
    ["Base Case",   f"=E6",  "=Inputs!C35"],
    ["Pessimistic", f"=E7",  "=Inputs!C35"],
]

for i, d in enumerate(pv_rows):
    row = 18 + i
    c = ws_forecast.cell(row=row, column=1, value=d[0])
    c.font = label_font; c.alignment = left_align; c.border = thin_border
    c.fill = alt_fill if i % 2 == 1 else white_fill

    c = ws_forecast.cell(row=row, column=2, value=d[1])
    c.font = value_font; c.alignment = right_align; c.border = thin_border
    c.number_format = "#,##0"; c.fill = alt_fill if i % 2 == 1 else white_fill

    c = ws_forecast.cell(row=row, column=3, value=d[2])
    c.font = value_font; c.alignment = right_align; c.border = thin_border
    c.number_format = "0.00%"; c.fill = alt_fill if i % 2 == 1 else white_fill

    # PV = FV / (1+r)^3
    c = ws_forecast.cell(row=row, column=4, value=f"=B{row}/((1+C{row})^3)")
    c.font = value_font; c.alignment = right_align; c.border = thin_border
    c.number_format = "#,##0"; c.fill = alt_fill if i % 2 == 1 else white_fill

ws_forecast.freeze_panes = "A2"


# ═══════════════════════════════════════════════════════════════
# SHEET 5: AI
# ═══════════════════════════════════════════════════════════════
ws_ai = wb.create_sheet("AI")
ws_ai.sheet_properties.tabColor = "8B5CF6"
set_col_widths(ws_ai, [40, 40, 30])

r = 1
write_title(ws_ai, r, "AI-POWERED ANALYSIS", 3)

r = 3
write_section(ws_ai, r, "AI Analysis Output", 3)
r = 4
write_headers(ws_ai, r, ["Analysis Type", "Result", "Confidence"])

ai_placeholders = [
    ["Market Sentiment Analysis",       "[Awaiting AI Input]", "[—]"],
    ["Risk Assessment",                 "[Awaiting AI Input]", "[—]"],
    ["Investment Recommendation",       "[Awaiting AI Input]", "[—]"],
    ["Anomaly Detection",              "[Awaiting AI Input]", "[—]"],
    ["Earnings Forecast (AI-driven)",  "[Awaiting AI Input]", "[—]"],
    ["Portfolio Optimization Suggestion","[Awaiting AI Input]", "[—]"],
]

for i, d in enumerate(ai_placeholders):
    row = 5 + i
    c = ws_ai.cell(row=row, column=1, value=d[0])
    c.font = label_font; c.alignment = left_align; c.border = thin_border
    c.fill = alt_fill if i % 2 == 1 else white_fill

    c = ws_ai.cell(row=row, column=2, value=d[1])
    c.font = Font(name="Calibri", size=10, italic=True, color="999999")
    c.alignment = center_align; c.border = thin_border
    c.fill = alt_fill if i % 2 == 1 else white_fill

    c = ws_ai.cell(row=row, column=3, value=d[2])
    c.font = Font(name="Calibri", size=10, italic=True, color="999999")
    c.alignment = center_align; c.border = thin_border
    c.fill = alt_fill if i % 2 == 1 else white_fill

r = 12
write_section(ws_ai, r, "Notes", 3)
r = 13
ws_ai.merge_cells(start_row=r, start_column=1, end_row=r+3, end_column=3)
c = ws_ai.cell(row=r, column=1, value="This section is reserved for AI-generated financial analysis. Connect your AI model to populate the fields above with real-time insights, risk scoring, and portfolio optimization recommendations.")
c.font = Font(name="Calibri", size=10, color="666666")
c.alignment = Alignment(horizontal="left", vertical="top", wrap_text=True)
c.border = thin_border

ws_ai.freeze_panes = "A2"


# ═══════════════════════════════════════════════════════════════
# SAVE
# ═══════════════════════════════════════════════════════════════
output_path = "/home/user/Code/AI_Financial_Intelligence_System.xlsx"
wb.save(output_path)
print(f"Workbook saved to {output_path}")
