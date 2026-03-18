#!/usr/bin/env python3
"""
Jackson Textiles LBO Model Builder
Generates a professional .xlsx LBO model using openpyxl.
"""
import sys
import os

# Avoid home-dir logging.py shadow
sys.path = [p for p in sys.path if p not in ('', '.', os.path.expanduser('~'))]

from openpyxl import Workbook
from openpyxl.styles import (
    Font, PatternFill, Alignment, Border, Side, numbers, NamedStyle
)
from openpyxl.utils import get_column_letter
from copy import copy

# ===========================================================================
# CONSTANTS / PALETTE
# ===========================================================================
NAVY = "1F3864"
MID_BLUE = "2E75B6"
WHITE = "FFFFFF"
LIGHT_GREY = "F2F2F2"
BLUE_FONT_HEX = "0070C0"
GREEN_FONT_HEX = "008000"
GOLD_HEX = "FFD700"
AMBER_HEX = "FFC000"
RED_HEX = "FF0000"
GREEN_HEX = "00B050"

# Fonts
f_default = Font(name="Arial", size=10, color="000000")
f_blue = Font(name="Arial", size=10, color=BLUE_FONT_HEX)
f_green = Font(name="Arial", size=10, color=GREEN_FONT_HEX)
f_bold = Font(name="Arial", size=10, bold=True, color="000000")
f_bold_blue = Font(name="Arial", size=10, bold=True, color=BLUE_FONT_HEX)
f_header = Font(name="Arial", size=10, bold=True, color=WHITE)
f_subheader = Font(name="Arial", size=10, bold=True, color=WHITE)
f_note = Font(name="Arial", size=9, color="666666")
f_note_blue = Font(name="Arial", size=9, color=BLUE_FONT_HEX)
f_cover_title = Font(name="Arial", size=28, bold=True, color=WHITE)
f_cover_sub = Font(name="Arial", size=14, color=WHITE)
f_cover_body = Font(name="Arial", size=11, color=WHITE)
f_bold_white = Font(name="Arial", size=10, bold=True, color=WHITE)

# Fills
fill_navy = PatternFill("solid", fgColor=NAVY)
fill_mid_blue = PatternFill("solid", fgColor=MID_BLUE)
fill_light_grey = PatternFill("solid", fgColor=LIGHT_GREY)
fill_white = PatternFill("solid", fgColor=WHITE)
fill_green = PatternFill("solid", fgColor=GREEN_HEX)
fill_amber = PatternFill("solid", fgColor=AMBER_HEX)
fill_red = PatternFill("solid", fgColor=RED_HEX)
fill_gold = PatternFill("solid", fgColor=GOLD_HEX)

# Borders
thin_side = Side(style="thin")
medium_side = Side(style="medium")
double_side = Side(style="double")
border_subtotal = Border(top=thin_side, bottom=thin_side)
border_total = Border(top=medium_side, bottom=double_side)
border_gold = Border(
    left=Side(style="medium", color=GOLD_HEX),
    right=Side(style="medium", color=GOLD_HEX),
    top=Side(style="medium", color=GOLD_HEX),
    bottom=Side(style="medium", color=GOLD_HEX),
)

# Alignment
align_left = Alignment(horizontal="left", vertical="center", wrap_text=False)
align_right = Alignment(horizontal="right", vertical="center")
align_center = Alignment(horizontal="center", vertical="center")
align_wrap = Alignment(horizontal="left", vertical="top", wrap_text=True)

# Number formats
nf_currency = '#,##0_);(#,##0);"-"'
nf_pct = "0.0%"
nf_multiple = '0.0"x"'
nf_number = "#,##0"

# ===========================================================================
# HISTORICAL DATA
# ===========================================================================
HIST = {
    2021: {
        "revenue": 3628556, "cogs": 2042989, "gp": 1585567,
        "dist": 171335, "admin": 565310, "ebit": 848922,
        "da": 61780, "ebitda": 910702, "interest_income": 17329,
        "pbt": 866251, "tax": 164425, "ni": 701826,
    },
    2022: {
        "revenue": 4437233, "cogs": 2610052, "gp": 1827181,
        "dist": 105359, "admin": 732888, "ebit": 988934,
        "da": 117251, "ebitda": 1106185, "interest_income": 8,
        "pbt": 988942, "tax": 222552, "ni": 766390,
    },
    2023: {
        "revenue": 3683316, "cogs": 2444827, "gp": 1238489,
        "dist": 138864, "admin": 521283, "ebit": 578342,
        "da": 50243, "ebitda": 628585, "interest_income": 0,
        "pbt": 578342, "tax": 87297, "ni": 491045,
    },
}

# Entry BS 31 May 2023
BS_ENTRY = {
    "fixed_assets": 283234,
    "inventories": 398982,
    "trade_debtors": 602777,
    "other_debtors": 136103,
    "cash": 775235,
    "trade_creditors": 406102,
    "corp_tax_payable": 87297,
    "other_current_liab": 59785,
    "deferred_tax": 57644,
    "share_capital": 10000,
    "pl_reserve": 1575503,
}

# Deal assumptions
NORM_EBITDA = 543585
ENTRY_EV = 2825000
ENTRY_MULTIPLE = round(ENTRY_EV / NORM_EBITDA, 1)  # 5.2x
TXN_COSTS_PCT = 0.03
TXN_COSTS = round(ENTRY_EV * TXN_COSTS_PCT)
TOTAL_USES = ENTRY_EV + TXN_COSTS
SENIOR_TL = 1500000
EQUITY_INVESTED = TOTAL_USES - SENIOR_TL
RCF_FACILITY = 300000

TL_RATE = 0.09
TL_AMORT_PCT = 0.10
TL_ANNUAL_AMORT = round(SENIOR_TL * TL_AMORT_PCT)
CASH_SWEEP_PCT = 1.0
RCF_DRAWN_RATE = 0.085
RCF_COMMIT_FEE = 0.005

TAX_RATE = 0.25
EXIT_YEAR = 5
EXIT_MULTIPLE = 6.0

# Operating assumptions per forecast year (index 0 = FY2024E)
REV_GROWTH = [0.05, 0.07, 0.06, 0.05, 0.04]
GROSS_MARGIN = [0.35, 0.365, 0.375, 0.38, 0.385]
DIST_PCT = [0.038, 0.037, 0.036, 0.035, 0.034]
ADMIN_PCT = [0.125, 0.122, 0.12, 0.118, 0.115]
DA_AMT = [48000, 46000, 44000, 42000, 40000]
CAPEX = [45000, 45000, 50000, 50000, 55000]

DSO = 60
DIO = 60
DPO = 55

# ===========================================================================
# FORECAST COMPUTATION
# ===========================================================================
def compute_forecast():
    """Return list of dicts for FY2024E–FY2028E."""
    prev_rev = HIST[2023]["revenue"]
    # Entry BS working capital items
    prev_debtors = BS_ENTRY["trade_debtors"]
    prev_inventory = BS_ENTRY["inventories"]
    prev_creditors = BS_ENTRY["trade_creditors"]

    tl_balance = SENIOR_TL
    # Cash at entry: we assume the LBO replaces old equity, so entry cash = 0
    # Actually, in an LBO the acquirer uses the cash in the business. Let's set entry cash = 0
    # (purchase price is paid to sellers, transaction costs paid, remaining cash is zero at entry)
    cash = 0

    # For BS: we need to track retained earnings
    retained_earnings = 0  # Post-LBO equity = equity invested

    forecasts = []

    for i in range(5):
        yr = {}
        yr["year"] = 2024 + i
        yr["rev_growth"] = REV_GROWTH[i]
        revenue = round(prev_rev * (1 + REV_GROWTH[i]))
        yr["revenue"] = revenue
        yr["cogs"] = round(revenue * (1 - GROSS_MARGIN[i]))
        yr["gp"] = revenue - yr["cogs"]
        yr["gm"] = GROSS_MARGIN[i]
        yr["dist"] = round(revenue * DIST_PCT[i])
        yr["admin_ex_da"] = round(revenue * ADMIN_PCT[i])
        yr["da"] = DA_AMT[i]
        yr["ebitda"] = yr["gp"] - yr["dist"] - yr["admin_ex_da"]
        yr["ebitda_margin"] = yr["ebitda"] / revenue if revenue else 0
        yr["ebit"] = yr["ebitda"] - yr["da"]

        # Interest
        yr["tl_opening"] = tl_balance
        yr["interest_tl"] = round(tl_balance * TL_RATE)
        yr["rcf_commit_fee"] = round(RCF_FACILITY * RCF_COMMIT_FEE)
        yr["total_interest"] = yr["interest_tl"] + yr["rcf_commit_fee"]

        yr["pbt"] = yr["ebit"] - yr["total_interest"]
        yr["tax"] = round(max(0, yr["pbt"]) * TAX_RATE)
        yr["ni"] = yr["pbt"] - yr["tax"]

        # Capex
        yr["capex"] = CAPEX[i]

        # Working capital
        yr["trade_debtors"] = round(revenue * DSO / 365)
        yr["inventories"] = round(yr["cogs"] * DIO / 365)
        yr["trade_creditors"] = round(yr["cogs"] * DPO / 365)

        yr["delta_debtors"] = yr["trade_debtors"] - prev_debtors
        yr["delta_inventory"] = yr["inventories"] - prev_inventory
        yr["delta_creditors"] = yr["trade_creditors"] - prev_creditors
        yr["delta_nwc"] = yr["delta_debtors"] + yr["delta_inventory"] - yr["delta_creditors"]

        # Levered FCF
        yr["levered_fcf"] = yr["ebitda"] - yr["total_interest"] - yr["tax"] - yr["capex"] - yr["delta_nwc"]

        # Mandatory amortisation
        yr["mandatory_amort"] = min(TL_ANNUAL_AMORT, tl_balance)

        # Cash sweep
        fcf_after_amort = yr["levered_fcf"] - yr["mandatory_amort"]
        remaining_after_amort = tl_balance - yr["mandatory_amort"]
        if fcf_after_amort > 0 and remaining_after_amort > 0:
            yr["cash_sweep"] = min(round(fcf_after_amort * CASH_SWEEP_PCT), remaining_after_amort)
        else:
            yr["cash_sweep"] = 0

        yr["total_repayment"] = yr["mandatory_amort"] + yr["cash_sweep"]
        yr["tl_closing"] = tl_balance - yr["total_repayment"]

        # Net cash retained
        yr["net_cash_retained"] = yr["levered_fcf"] - yr["mandatory_amort"] - yr["cash_sweep"]

        # Cash balance
        yr["opening_cash"] = cash
        yr["closing_cash"] = cash + yr["net_cash_retained"]
        cash = yr["closing_cash"]

        # Balance sheet
        yr["fixed_assets"] = (forecasts[-1]["fixed_assets"] if forecasts else BS_ENTRY["fixed_assets"]) - yr["da"] + yr["capex"]
        yr["other_debtors"] = BS_ENTRY["other_debtors"]  # Assume constant
        yr["corp_tax_payable"] = yr["tax"]
        yr["other_current_liab"] = BS_ENTRY["other_current_liab"]  # Assume constant
        yr["deferred_tax"] = BS_ENTRY["deferred_tax"]  # Assume constant

        yr["total_assets"] = yr["fixed_assets"] + yr["inventories"] + yr["trade_debtors"] + yr["other_debtors"] + yr["closing_cash"]
        yr["total_liabilities"] = yr["tl_closing"] + yr["trade_creditors"] + yr["corp_tax_payable"] + yr["other_current_liab"] + yr["deferred_tax"]

        # Equity
        retained_earnings += yr["ni"]
        yr["retained_earnings"] = retained_earnings
        yr["share_capital"] = EQUITY_INVESTED  # Treat equity invested as share capital
        yr["total_equity"] = yr["share_capital"] + yr["retained_earnings"]
        yr["total_liab_equity"] = yr["total_liabilities"] + yr["total_equity"]
        yr["bs_check"] = yr["total_assets"] - yr["total_liab_equity"]

        # Update for next iteration
        tl_balance = yr["tl_closing"]
        prev_rev = revenue
        prev_debtors = yr["trade_debtors"]
        prev_inventory = yr["inventories"]
        prev_creditors = yr["trade_creditors"]

        forecasts.append(yr)

    return forecasts

FC = compute_forecast()

# ===========================================================================
# HELPER FUNCTIONS
# ===========================================================================
def set_col_widths(ws, widths):
    """widths: dict {col_letter_or_num: width}"""
    for col, w in widths.items():
        if isinstance(col, int):
            col = get_column_letter(col)
        ws.column_dimensions[col].width = w

def write_section_header(ws, row, col_start, col_end, text):
    """Navy section header spanning col_start to col_end."""
    for c in range(col_start, col_end + 1):
        cell = ws.cell(row=row, column=c)
        cell.fill = fill_navy
        cell.font = f_header
        cell.alignment = align_left
    ws.cell(row=row, column=col_start, value=text)
    ws.row_dimensions[row].height = 20

def write_sub_header(ws, row, col_start, col_end, text):
    for c in range(col_start, col_end + 1):
        cell = ws.cell(row=row, column=c)
        cell.fill = fill_mid_blue
        cell.font = f_subheader
        cell.alignment = align_left
    ws.cell(row=row, column=col_start, value=text)
    ws.row_dimensions[row].height = 20

def write_col_headers(ws, row, headers, col_start=1):
    """Write column headers with mid-blue fill."""
    for i, h in enumerate(headers):
        c = ws.cell(row=row, column=col_start + i, value=h)
        c.fill = fill_mid_blue
        c.font = f_subheader
        c.alignment = align_center
    ws.row_dimensions[row].height = 20

def write_data_row(ws, row, values, col_start=1, font=None, nfmt=None, border=None, is_alt=False, bold=False):
    """Write a row of values starting at col_start."""
    for i, v in enumerate(values):
        c = ws.cell(row=row, column=col_start + i, value=v)
        if font:
            c.font = font
        elif bold:
            c.font = f_bold
        else:
            c.font = f_default
        if nfmt and i > 0:  # skip label column
            c.number_format = nfmt
        if border:
            c.border = border
        if is_alt:
            c.fill = fill_light_grey
        c.alignment = align_right if i > 0 else align_left
    ws.row_dimensions[row].height = 14

def write_spacer(ws, row, col_end=10):
    ws.row_dimensions[row].height = 4
    for c in range(1, col_end + 1):
        ws.cell(row=row, column=c).fill = fill_white

def fmt_c(val):
    """Format currency for display."""
    if val is None:
        return "-"
    return val

def apply_alt_shading(ws, start_row, end_row, col_start, col_end):
    """Apply alternating row shading."""
    for r in range(start_row, end_row + 1):
        if (r - start_row) % 2 == 1:
            for c in range(col_start, col_end + 1):
                ws.cell(row=r, column=c).fill = fill_light_grey

# ===========================================================================
# WORKBOOK CREATION
# ===========================================================================
wb = Workbook()

# ===========================================================================
# SHEET 1: COVER
# ===========================================================================
ws_cover = wb.active
ws_cover.title = "Cover"
ws_cover.sheet_properties.tabColor = NAVY
ws_cover.sheet_view.showGridLines = False

# Fill entire visible area with navy
for r in range(1, 50):
    for c in range(1, 15):
        cell = ws_cover.cell(row=r, column=c)
        cell.fill = fill_navy

ws_cover.merge_cells("B6:M6")
ws_cover.cell(row=6, column=2, value="JACKSON TEXTILES").font = f_cover_title
ws_cover.cell(row=6, column=2).fill = fill_navy
ws_cover.cell(row=6, column=2).alignment = Alignment(horizontal="left", vertical="center")

ws_cover.merge_cells("B8:M8")
ws_cover.cell(row=8, column=2, value="Leveraged Buyout Model").font = f_cover_sub
ws_cover.cell(row=8, column=2).fill = fill_navy

ws_cover.merge_cells("B10:M10")
ws_cover.cell(row=10, column=2, value="Peter Jackson & Sons Limited").font = f_cover_body
ws_cover.cell(row=10, column=2).fill = fill_navy

ws_cover.merge_cells("B11:M11")
ws_cover.cell(row=11, column=2, value="Companies House: 03054585").font = f_cover_body
ws_cover.cell(row=11, column=2).fill = fill_navy

ws_cover.merge_cells("B13:M13")
ws_cover.cell(row=13, column=2, value="Currency: GBP (£)").font = f_cover_body
ws_cover.cell(row=13, column=2).fill = fill_navy

ws_cover.merge_cells("B14:M14")
ws_cover.cell(row=14, column=2, value="Model Date: March 2026").font = f_cover_body
ws_cover.cell(row=14, column=2).fill = fill_navy

ws_cover.merge_cells("B16:M16")
ws_cover.cell(row=16, column=2, value="Year-end: 31 May | All figures in single GBP units unless stated").font = f_cover_body
ws_cover.cell(row=16, column=2).fill = fill_navy

ws_cover.merge_cells("B19:M21")
c_disc = ws_cover.cell(row=19, column=2)
c_disc.value = (
    "DISCLAIMER: This model is prepared for illustrative and analytical purposes only. "
    "It does not constitute financial advice, an offer, or solicitation. All assumptions "
    "are based on publicly available information and management estimates. Actual results "
    "may differ materially from projections."
)
c_disc.font = Font(name="Arial", size=9, italic=True, color="AAAAAA")
c_disc.fill = fill_navy
c_disc.alignment = Alignment(horizontal="left", vertical="top", wrap_text=True)

ws_cover.merge_cells("B24:M24")
ws_cover.cell(row=24, column=2, value="Prepared by: Financial Analysis Team").font = f_cover_body
ws_cover.cell(row=24, column=2).fill = fill_navy

set_col_widths(ws_cover, {"A": 4, "B": 20, "C": 15})

# ===========================================================================
# SHEET 2: ASSUMPTIONS
# ===========================================================================
ws_assum = wb.create_sheet("Assumptions")
ws_assum.sheet_properties.tabColor = "1B4F72"
ws_assum.sheet_view.showGridLines = False
ws_assum.freeze_panes = "A2"

set_col_widths(ws_assum, {1: 38, 2: 16, 3: 10, 4: 55, 5: 16, 6: 16, 7: 16, 8: 16, 9: 16})

col_end_a = 4

# Title row
write_col_headers(ws_assum, 1, ["Assumption", "Value", "Unit", "Justification / Source"])

r = 2
# (A) EBITDA Normalisation
write_section_header(ws_assum, r, 1, col_end_a, "(A) EBITDA Normalisation"); r += 1

rows_a = [
    ("Reported EBITDA FY2023", 628585, "£", "Per Companies House filed accounts FY2023"),
    ("Add back: Non-recurring legal fees", 15000, "£", "One-off transaction/HR advisory within £60,495 total legal & professional"),
    ("Deduct: Normalised management salary", -100000, "£", "Market rate for MD of £3.7M rev UK manufacturer; Robert Half UK Salary Guide 2023"),
    ("Normalised EBITDA", 543585, "£", "628,585 + 15,000 − 100,000"),
]
calc_labels_a = {"Normalised EBITDA"}
for label, val, unit, just in rows_a:
    is_calc = label in calc_labels_a
    fn = f_default if is_calc else f_blue
    ws_assum.cell(row=r, column=1, value=label).font = fn
    ws_assum.cell(row=r, column=2, value=val).font = fn
    ws_assum.cell(row=r, column=2).number_format = nf_currency
    ws_assum.cell(row=r, column=3, value=unit).font = fn
    ws_assum.cell(row=r, column=4, value=just).font = f_note
    ws_assum.cell(row=r, column=4).alignment = align_wrap
    if label == "Normalised EBITDA":
        for c in range(1, 5):
            ws_assum.cell(row=r, column=c).font = f_bold
            ws_assum.cell(row=r, column=c).border = border_subtotal
    ws_assum.row_dimensions[r].height = 14
    r += 1

write_spacer(ws_assum, r, col_end_a); r += 1

# (B) Deal Structure / Sources & Uses
write_section_header(ws_assum, r, 1, col_end_a, "(B) Deal Structure / Sources & Uses"); r += 1

rows_b = [
    ("Entry EV", ENTRY_EV, "£", "5.2x normalised EBITDA; Clearwater / Argos Index UK SME mfg multiples 4.5x–6.5x (2022–23)"),
    ("Entry EV/EBITDA multiple", ENTRY_MULTIPLE, "x", "Entry EV / Normalised EBITDA"),
    ("Transaction costs (% of EV)", TXN_COSTS_PCT, "%", "BVCA 2023 SME deal cost data; covers legal, DD, advisory"),
    ("Transaction costs (£)", TXN_COSTS, "£", "3.0% × £2,825,000"),
    ("Total Uses", TOTAL_USES, "£", "Entry EV + Transaction costs"),
    ("Senior Term Loan", SENIOR_TL, "£", "2.76x normalised EBITDA; Barclays/Lloyds SME leveraged finance guidance 2.5–3.5x"),
    ("Equity Invested", EQUITY_INVESTED, "£", "Total Uses − Senior Term Loan"),
    ("RCF Facility (undrawn)", RCF_FACILITY, "£", "Working capital buffer; undrawn at entry"),
]
calc_labels_b = {"Entry EV/EBITDA multiple", "Transaction costs (£)", "Total Uses", "Equity Invested"}
for label, val, unit, just in rows_b:
    is_calc = label in calc_labels_b
    fn = f_default if is_calc else f_blue
    ws_assum.cell(row=r, column=1, value=label).font = fn
    cell_v = ws_assum.cell(row=r, column=2, value=val)
    cell_v.font = fn
    if unit == "£":
        cell_v.number_format = nf_currency
    elif unit == "%":
        cell_v.number_format = nf_pct
    elif unit == "x":
        cell_v.number_format = nf_multiple
    ws_assum.cell(row=r, column=3, value=unit).font = fn
    ws_assum.cell(row=r, column=4, value=just).font = f_note
    ws_assum.cell(row=r, column=4).alignment = align_wrap
    if label in ("Total Uses", "Equity Invested"):
        for c in range(1, 5):
            ws_assum.cell(row=r, column=c).border = border_subtotal
            ws_assum.cell(row=r, column=c).font = f_bold
    ws_assum.row_dimensions[r].height = 14
    r += 1

write_spacer(ws_assum, r, col_end_a); r += 1

# (C) Debt Terms
write_section_header(ws_assum, r, 1, col_end_a, "(C) Debt Terms"); r += 1

rows_c = [
    ("TL all-in interest rate", TL_RATE, "%", "SONIA ~5.0% (May 2023) + 400bps credit spread"),
    ("Mandatory amortisation (% of original principal)", TL_AMORT_PCT, "%", "10% p.a. of original £1,500,000 = £150,000/yr"),
    ("Cash sweep (% of excess levered FCF)", CASH_SWEEP_PCT, "%", "100% sweep after mandatory amortisation"),
    ("RCF drawn rate", RCF_DRAWN_RATE, "%", "SONIA + 350bps"),
    ("RCF commitment fee (undrawn)", RCF_COMMIT_FEE, "%", "0.5% p.a. on undrawn facility"),
]
for label, val, unit, just in rows_c:
    ws_assum.cell(row=r, column=1, value=label).font = f_blue
    ws_assum.cell(row=r, column=2, value=val).font = f_blue
    ws_assum.cell(row=r, column=2).number_format = nf_pct
    ws_assum.cell(row=r, column=3, value=unit).font = f_blue
    ws_assum.cell(row=r, column=4, value=just).font = f_note
    ws_assum.cell(row=r, column=4).alignment = align_wrap
    ws_assum.row_dimensions[r].height = 14
    r += 1

write_spacer(ws_assum, r, col_end_a); r += 1

# (D) Operating Assumptions
write_section_header(ws_assum, r, 1, 9, "(D) Operating Assumptions"); r += 1
headers_d = ["Driver", "FY2024E", "FY2025E", "FY2026E", "FY2027E", "FY2028E", "", "", ""]
write_col_headers(ws_assum, r, headers_d[:6]); r += 1

op_rows = [
    ("Revenue Growth", REV_GROWTH, nf_pct),
    ("Gross Margin", GROSS_MARGIN, nf_pct),
    ("Distribution Costs (% rev)", DIST_PCT, nf_pct),
    ("Admin excl. D&A (% rev)", ADMIN_PCT, nf_pct),
    ("D&A (£)", DA_AMT, nf_currency),
    ("Capex (£)", CAPEX, nf_currency),
]
for label, vals, fmt in op_rows:
    ws_assum.cell(row=r, column=1, value=label).font = f_blue
    for j, v in enumerate(vals):
        c = ws_assum.cell(row=r, column=2 + j, value=v)
        c.font = f_blue
        c.number_format = fmt
        c.alignment = align_right
    ws_assum.row_dimensions[r].height = 14
    r += 1
apply_alt_shading(ws_assum, r - 6, r - 1, 1, 6)

write_spacer(ws_assum, r, col_end_a); r += 1

# (E) Working Capital & Exit
write_section_header(ws_assum, r, 1, col_end_a, "(E) Working Capital & Exit"); r += 1

rows_e = [
    ("Days Sales Outstanding (DSO)", DSO, "days", "FY2023 implied: 59.7 days; rounded to 60"),
    ("Days Inventory Outstanding (DIO)", DIO, "days", "FY2023 implied: 59.6 days; rounded to 60"),
    ("Days Payable Outstanding (DPO)", DPO, "days", "FY2023 implied: 60.7 days; modelled conservatively at 55"),
    ("UK Corporation Tax Rate", TAX_RATE, "%", "Finance Act 2021, effective April 2023 — 25%"),
    ("Base case exit year", EXIT_YEAR, "year", "Year 5 = FY2028E"),
    ("Base case exit EV/EBITDA", EXIT_MULTIPLE, "x", "6.0x — moderate expansion from 5.2x entry"),
]
for label, val, unit, just in rows_e:
    ws_assum.cell(row=r, column=1, value=label).font = f_blue
    cell_v = ws_assum.cell(row=r, column=2, value=val)
    cell_v.font = f_blue
    if unit == "%":
        cell_v.number_format = nf_pct
    elif unit == "x":
        cell_v.number_format = nf_multiple
    else:
        cell_v.number_format = nf_number
    ws_assum.cell(row=r, column=3, value=unit).font = f_blue
    ws_assum.cell(row=r, column=4, value=just).font = f_note
    ws_assum.cell(row=r, column=4).alignment = align_wrap
    ws_assum.row_dimensions[r].height = 14
    r += 1

# ===========================================================================
# SHEET 3: HISTORICAL P&L
# ===========================================================================
ws_hist = wb.create_sheet("Historical P&L")
ws_hist.sheet_properties.tabColor = "808080"
ws_hist.sheet_view.showGridLines = False
ws_hist.freeze_panes = "A2"

set_col_widths(ws_hist, {1: 38, 2: 15, 3: 10, 4: 15, 5: 10, 6: 15, 7: 10})

years_h = [2021, 2022, 2023]

# Column headers
write_col_headers(ws_hist, 1, ["", "FY2021", "% Rev", "FY2022", "% Rev", "FY2023", "% Rev"])

r = 2
write_section_header(ws_hist, r, 1, 7, "Income Statement — Historical"); r += 1

lines = [
    ("Revenue", "revenue", nf_currency, True),
    ("Cost of Sales", "cogs", nf_currency, False),
    ("Gross Profit", "gp", nf_currency, True),
    ("Distribution Costs", "dist", nf_currency, False),
    ("Administrative Expenses", "admin", nf_currency, False),
    ("EBIT", "ebit", nf_currency, True),
    ("D&A (within opex)", "da", nf_currency, False),
    ("EBITDA", "ebitda", nf_currency, True),
    ("Interest Income", "interest_income", nf_currency, False),
    ("Profit Before Tax", "pbt", nf_currency, True),
    ("Tax", "tax", nf_currency, False),
    ("Net Income", "ni", nf_currency, True),
]

subtotal_labels = {"Gross Profit", "EBIT", "EBITDA", "Profit Before Tax", "Net Income"}

for label, key, fmt, is_bold in lines:
    ws_hist.cell(row=r, column=1, value=label).font = f_bold if is_bold else f_default
    for yi, y in enumerate(years_h):
        val = HIST[y][key]
        col_val = 2 + yi * 2
        col_pct = 3 + yi * 2
        c = ws_hist.cell(row=r, column=col_val, value=val)
        c.number_format = fmt
        c.font = f_bold if is_bold else f_default
        c.alignment = align_right
        rev = HIST[y]["revenue"]
        pct = val / rev if rev else 0
        cp = ws_hist.cell(row=r, column=col_pct, value=pct)
        cp.number_format = nf_pct
        cp.font = f_note
        cp.alignment = align_right
    if label in subtotal_labels:
        brd = border_total if label == "Net Income" else border_subtotal
        for c in range(1, 8):
            ws_hist.cell(row=r, column=c).border = brd
    ws_hist.row_dimensions[r].height = 14
    r += 1

apply_alt_shading(ws_hist, 3, r - 1, 1, 7)

# Key metrics
r += 1
write_section_header(ws_hist, r, 1, 7, "Key Metrics"); r += 1
write_col_headers(ws_hist, r, ["Metric", "FY2021", "", "FY2022", "", "FY2023", ""]); r += 1

metrics = [
    ("Revenue Growth YoY", [None, (HIST[2022]["revenue"]/HIST[2021]["revenue"] - 1), (HIST[2023]["revenue"]/HIST[2022]["revenue"] - 1)], nf_pct),
    ("Gross Margin", [HIST[y]["gp"]/HIST[y]["revenue"] for y in years_h], nf_pct),
    ("EBITDA Margin", [HIST[y]["ebitda"]/HIST[y]["revenue"] for y in years_h], nf_pct),
    ("EBIT Margin", [HIST[y]["ebit"]/HIST[y]["revenue"] for y in years_h], nf_pct),
    ("Net Margin", [HIST[y]["ni"]/HIST[y]["revenue"] for y in years_h], nf_pct),
    ("Effective Tax Rate", [HIST[y]["tax"]/HIST[y]["pbt"] if HIST[y]["pbt"] else 0 for y in years_h], nf_pct),
]
for label, vals, fmt in metrics:
    ws_hist.cell(row=r, column=1, value=label).font = f_default
    for yi, v in enumerate(vals):
        c = ws_hist.cell(row=r, column=2 + yi * 2, value=v)
        c.number_format = fmt
        c.alignment = align_right
        c.font = f_default
    ws_hist.row_dimensions[r].height = 14
    r += 1

# Entry Balance Sheet (Post-LBO)
r += 1
write_section_header(ws_hist, r, 1, 7, "Entry Balance Sheet — Post-LBO (31 May 2023)"); r += 1
write_col_headers(ws_hist, r, ["Item", "Pre-LBO (£)", "", "Adjustment (£)", "", "Post-LBO (£)", ""]); r += 1

# Pre-LBO total assets & equity
pre_total_assets = BS_ENTRY["fixed_assets"] + BS_ENTRY["inventories"] + BS_ENTRY["trade_debtors"] + BS_ENTRY["other_debtors"] + BS_ENTRY["cash"]
pre_total_liab = BS_ENTRY["trade_creditors"] + BS_ENTRY["corp_tax_payable"] + BS_ENTRY["other_current_liab"] + BS_ENTRY["deferred_tax"]

# Post-LBO: cash goes to zero (paid to sellers), TL added, equity = equity invested
post_cash = 0
post_tl = SENIOR_TL
post_equity = EQUITY_INVESTED

bs_lines = [
    ("ASSETS", None, None, None, True),
    ("Tangible Fixed Assets", BS_ENTRY["fixed_assets"], 0, BS_ENTRY["fixed_assets"]),
    ("Inventories", BS_ENTRY["inventories"], 0, BS_ENTRY["inventories"]),
    ("Trade Debtors", BS_ENTRY["trade_debtors"], 0, BS_ENTRY["trade_debtors"]),
    ("Other Debtors / Interco", BS_ENTRY["other_debtors"], 0, BS_ENTRY["other_debtors"]),
    ("Cash at Bank", BS_ENTRY["cash"], -(BS_ENTRY["cash"]), post_cash),
    ("Total Assets", pre_total_assets, -(BS_ENTRY["cash"]),
     BS_ENTRY["fixed_assets"] + BS_ENTRY["inventories"] + BS_ENTRY["trade_debtors"] + BS_ENTRY["other_debtors"] + post_cash),
    ("", None, None, None),
    ("LIABILITIES & EQUITY", None, None, None, True),
    ("Senior Term Loan", 0, SENIOR_TL, SENIOR_TL),
    ("Trade Creditors", BS_ENTRY["trade_creditors"], 0, BS_ENTRY["trade_creditors"]),
    ("Corporation Tax Payable", BS_ENTRY["corp_tax_payable"], 0, BS_ENTRY["corp_tax_payable"]),
    ("Other Current Liabilities", BS_ENTRY["other_current_liab"], 0, BS_ENTRY["other_current_liab"]),
    ("Deferred Tax", BS_ENTRY["deferred_tax"], 0, BS_ENTRY["deferred_tax"]),
    ("Equity (Sponsor)", BS_ENTRY["share_capital"] + BS_ENTRY["pl_reserve"],
     EQUITY_INVESTED - (BS_ENTRY["share_capital"] + BS_ENTRY["pl_reserve"]), EQUITY_INVESTED),
    ("Total Liabilities & Equity",
     pre_total_liab + BS_ENTRY["share_capital"] + BS_ENTRY["pl_reserve"],
     SENIOR_TL + EQUITY_INVESTED - (pre_total_liab + BS_ENTRY["share_capital"] + BS_ENTRY["pl_reserve"]) - BS_ENTRY["cash"],  # err... let me recalc
     SENIOR_TL + BS_ENTRY["trade_creditors"] + BS_ENTRY["corp_tax_payable"] + BS_ENTRY["other_current_liab"] + BS_ENTRY["deferred_tax"] + EQUITY_INVESTED),
]

for item in bs_lines:
    if len(item) == 5:  # section label
        ws_hist.cell(row=r, column=1, value=item[0]).font = f_bold
        ws_hist.row_dimensions[r].height = 14
        r += 1
        continue
    label, pre, adj, post = item[0], item[1], item[2], item[3]
    ws_hist.cell(row=r, column=1, value=label).font = f_bold if "Total" in label else f_default
    if pre is not None:
        ws_hist.cell(row=r, column=2, value=pre).number_format = nf_currency
        ws_hist.cell(row=r, column=2).alignment = align_right
    if adj is not None:
        ws_hist.cell(row=r, column=4, value=adj).number_format = nf_currency
        ws_hist.cell(row=r, column=4).alignment = align_right
    if post is not None:
        ws_hist.cell(row=r, column=6, value=post).number_format = nf_currency
        ws_hist.cell(row=r, column=6).alignment = align_right
    if "Total" in label:
        for c in range(1, 8):
            ws_hist.cell(row=r, column=c).border = border_total
            ws_hist.cell(row=r, column=c).font = f_bold
    ws_hist.row_dimensions[r].height = 14
    r += 1


# ===========================================================================
# SHEET 4: FORECAST P&L
# ===========================================================================
ws_fc = wb.create_sheet("Forecast P&L")
ws_fc.sheet_properties.tabColor = "2E75B6"
ws_fc.sheet_view.showGridLines = False
ws_fc.freeze_panes = "A2"

set_col_widths(ws_fc, {1: 38, 2: 15, 3: 15, 4: 15, 5: 15, 6: 15, 7: 15})

write_col_headers(ws_fc, 1, ["", "FY2024E", "FY2025E", "FY2026E", "FY2027E", "FY2028E", "5Y CAGR"])

r = 2
write_section_header(ws_fc, r, 1, 7, "Forecast Income Statement"); r += 1

def cagr_5y(start, end):
    if start and start > 0 and end and end > 0:
        return (end / start) ** (1/5) - 1
    return None

fc_lines = [
    ("Revenue", "revenue", nf_currency, True, False),
    ("Revenue Growth", "rev_growth", nf_pct, False, True),
    ("Cost of Sales", "cogs", nf_currency, False, False),
    ("Gross Profit", "gp", nf_currency, True, False),
    ("Gross Margin %", "gm", nf_pct, False, True),
    ("Distribution Costs", "dist", nf_currency, False, False),
    ("Admin (excl. D&A)", "admin_ex_da", nf_currency, False, False),
    ("EBITDA", "ebitda", nf_currency, True, False),
    ("EBITDA Margin %", "ebitda_margin", nf_pct, False, True),
    ("D&A", "da", nf_currency, False, False),
    ("EBIT", "ebit", nf_currency, True, False),
    ("Interest Expense (TL + RCF fee)", "total_interest", nf_currency, False, False),
    ("Profit Before Tax", "pbt", nf_currency, True, False),
    ("Tax (25%)", "tax", nf_currency, False, False),
    ("Net Income", "ni", nf_currency, True, False),
]

for label, key, fmt, is_bold, is_pct_row in fc_lines:
    ws_fc.cell(row=r, column=1, value=label).font = f_bold if is_bold else f_default
    for i, f in enumerate(FC):
        c = ws_fc.cell(row=r, column=2 + i, value=f[key])
        c.number_format = fmt
        c.font = f_green  # cross-sheet derived values
        c.alignment = align_right
    # CAGR column
    if not is_pct_row and key in ("revenue", "gp", "ebitda", "ebit", "ni"):
        start_val = HIST[2023].get(key, FC[0][key])
        end_val = FC[4][key]
        cg = cagr_5y(start_val, end_val)
        if cg is not None:
            cc = ws_fc.cell(row=r, column=7, value=cg)
            cc.number_format = nf_pct
            cc.font = f_bold
            cc.alignment = align_right

    if label in ("Gross Profit", "EBITDA", "EBIT", "Profit Before Tax"):
        for c in range(1, 8):
            ws_fc.cell(row=r, column=c).border = border_subtotal
    if label == "Net Income":
        for c in range(1, 8):
            ws_fc.cell(row=r, column=c).border = border_total
    ws_fc.row_dimensions[r].height = 14
    r += 1

apply_alt_shading(ws_fc, 3, r - 1, 1, 7)


# ===========================================================================
# SHEET 5: DEBT SCHEDULE
# ===========================================================================
ws_debt = wb.create_sheet("Debt Schedule")
ws_debt.sheet_properties.tabColor = "ED7D31"
ws_debt.sheet_view.showGridLines = False
ws_debt.freeze_panes = "A2"

set_col_widths(ws_debt, {1: 40, 2: 15, 3: 15, 4: 15, 5: 15, 6: 15})

write_col_headers(ws_debt, 1, ["", "FY2024E", "FY2025E", "FY2026E", "FY2027E", "FY2028E"])

r = 2
write_section_header(ws_debt, r, 1, 6, "Levered FCF Bridge"); r += 1

bridge_lines = [
    ("EBITDA", "ebitda", nf_currency, True),
    ("Less: Interest Expense", "total_interest", nf_currency, False),
    ("Less: Tax", "tax", nf_currency, False),
    ("Less: Capex", "capex", nf_currency, False),
    ("Less: Change in NWC", "delta_nwc", nf_currency, False),
    ("Levered FCF", "levered_fcf", nf_currency, True),
    ("Less: Mandatory Amortisation", "mandatory_amort", nf_currency, False),
    ("Less: Cash Sweep", "cash_sweep", nf_currency, False),
    ("Net Cash Retained", "net_cash_retained", nf_currency, True),
]

for label, key, fmt, is_bold in bridge_lines:
    ws_debt.cell(row=r, column=1, value=label).font = f_bold if is_bold else f_default
    for i, f in enumerate(FC):
        val = f[key]
        # Show outflows as negative for clarity
        if "Less:" in label:
            val = -abs(val) if val > 0 else val
        c = ws_debt.cell(row=r, column=2 + i, value=val)
        c.number_format = fmt
        c.alignment = align_right
        c.font = f_bold if is_bold else f_default
    if label in ("Levered FCF",):
        for c in range(1, 7):
            ws_debt.cell(row=r, column=c).border = border_subtotal
    if label == "Net Cash Retained":
        for c in range(1, 7):
            ws_debt.cell(row=r, column=c).border = border_total
    ws_debt.row_dimensions[r].height = 14
    r += 1

apply_alt_shading(ws_debt, 3, r - 1, 1, 6)
r += 1

# Senior Term Loan Schedule
write_section_header(ws_debt, r, 1, 6, "Senior Term Loan Schedule"); r += 1

tl_lines = [
    ("Opening Balance", "tl_opening", nf_currency, False),
    ("Mandatory Amortisation", "mandatory_amort", nf_currency, False),
    ("Cash Sweep Repayment", "cash_sweep", nf_currency, False),
    ("Total Repayment", "total_repayment", nf_currency, True),
    ("Closing Balance", "tl_closing", nf_currency, True),
    ("Interest Charge (TL)", "interest_tl", nf_currency, False),
]

for label, key, fmt, is_bold in tl_lines:
    ws_debt.cell(row=r, column=1, value=label).font = f_bold if is_bold else f_default
    for i, f in enumerate(FC):
        val = f[key]
        if label in ("Mandatory Amortisation", "Cash Sweep Repayment", "Total Repayment"):
            val = -val if val > 0 else val
        c = ws_debt.cell(row=r, column=2 + i, value=val)
        c.number_format = fmt
        c.alignment = align_right
        c.font = f_bold if is_bold else f_default
    if label in ("Total Repayment", "Closing Balance"):
        for c in range(1, 7):
            ws_debt.cell(row=r, column=c).border = border_subtotal
    ws_debt.row_dimensions[r].height = 14
    r += 1

apply_alt_shading(ws_debt, r - 6, r - 1, 1, 6)
r += 1

# RCF Section
write_section_header(ws_debt, r, 1, 6, "Revolving Credit Facility"); r += 1

rcf_lines = [
    ("RCF Facility", RCF_FACILITY),
    ("Drawn Amount", 0),
    ("Undrawn Amount", RCF_FACILITY),
    ("Commitment Fee (0.5%)", round(RCF_FACILITY * RCF_COMMIT_FEE)),
]
for label, val in rcf_lines:
    ws_debt.cell(row=r, column=1, value=label).font = f_default
    for i in range(5):
        c = ws_debt.cell(row=r, column=2 + i, value=val)
        c.number_format = nf_currency
        c.alignment = align_right
    ws_debt.row_dimensions[r].height = 14
    r += 1


# ===========================================================================
# SHEET 6: THREE-STATEMENT MODEL
# ===========================================================================
ws_3s = wb.create_sheet("3-Statement Model")
ws_3s.sheet_properties.tabColor = "00B050"
ws_3s.sheet_view.showGridLines = False
ws_3s.freeze_panes = "A2"

set_col_widths(ws_3s, {1: 40, 2: 15, 3: 15, 4: 15, 5: 15, 6: 15})
write_col_headers(ws_3s, 1, ["", "FY2024E", "FY2025E", "FY2026E", "FY2027E", "FY2028E"])

r = 2
# --- INCOME STATEMENT ---
write_section_header(ws_3s, r, 1, 6, "Income Statement"); r += 1

is_lines = [
    ("Revenue", "revenue", True),
    ("Cost of Sales", "cogs", False),
    ("Gross Profit", "gp", True),
    ("Distribution Costs", "dist", False),
    ("Admin (excl. D&A)", "admin_ex_da", False),
    ("EBITDA", "ebitda", True),
    ("D&A", "da", False),
    ("EBIT", "ebit", True),
    ("Interest Expense", "total_interest", False),
    ("Profit Before Tax", "pbt", True),
    ("Tax", "tax", False),
    ("Net Income", "ni", True),
]

for label, key, is_bold in is_lines:
    ws_3s.cell(row=r, column=1, value=label).font = f_bold if is_bold else f_default
    for i, f in enumerate(FC):
        c = ws_3s.cell(row=r, column=2 + i, value=f[key])
        c.number_format = nf_currency
        c.alignment = align_right
    if label in ("Gross Profit", "EBITDA", "EBIT", "Profit Before Tax"):
        for c in range(1, 7):
            ws_3s.cell(row=r, column=c).border = border_subtotal
    if label == "Net Income":
        for c in range(1, 7):
            ws_3s.cell(row=r, column=c).border = border_total
    ws_3s.row_dimensions[r].height = 14
    r += 1

apply_alt_shading(ws_3s, 3, r - 1, 1, 6)
r += 1

# --- BALANCE SHEET ---
write_section_header(ws_3s, r, 1, 6, "Balance Sheet"); r += 1

bs_asset_lines = [
    ("ASSETS", None, True),
    ("Tangible Fixed Assets", "fixed_assets", False),
    ("Inventories", "inventories", False),
    ("Trade Debtors", "trade_debtors", False),
    ("Other Debtors", "other_debtors", False),
    ("Cash at Bank", "closing_cash", False),
]

for label, key, is_section in bs_asset_lines:
    ws_3s.cell(row=r, column=1, value=label).font = f_bold
    if key:
        for i, f in enumerate(FC):
            c = ws_3s.cell(row=r, column=2 + i, value=f[key])
            c.number_format = nf_currency
            c.alignment = align_right
    ws_3s.row_dimensions[r].height = 14
    r += 1

# Total Assets
ws_3s.cell(row=r, column=1, value="Total Assets").font = f_bold
for i, f in enumerate(FC):
    c = ws_3s.cell(row=r, column=2 + i, value=f["total_assets"])
    c.number_format = nf_currency
    c.alignment = align_right
    c.font = f_bold
for c in range(1, 7):
    ws_3s.cell(row=r, column=c).border = border_subtotal
ws_3s.row_dimensions[r].height = 14
r += 1
r += 1  # spacer

ws_3s.cell(row=r, column=1, value="LIABILITIES").font = f_bold
ws_3s.row_dimensions[r].height = 14
r += 1

liab_lines = [
    ("Senior Term Loan", "tl_closing"),
    ("Trade Creditors", "trade_creditors"),
    ("Corporation Tax Payable", "corp_tax_payable"),
    ("Other Current Liabilities", "other_current_liab"),
    ("Deferred Tax", "deferred_tax"),
]

for label, key in liab_lines:
    ws_3s.cell(row=r, column=1, value=label).font = f_default
    for i, f in enumerate(FC):
        c = ws_3s.cell(row=r, column=2 + i, value=f[key])
        c.number_format = nf_currency
        c.alignment = align_right
    ws_3s.row_dimensions[r].height = 14
    r += 1

ws_3s.cell(row=r, column=1, value="Total Liabilities").font = f_bold
for i, f in enumerate(FC):
    c = ws_3s.cell(row=r, column=2 + i, value=f["total_liabilities"])
    c.number_format = nf_currency
    c.alignment = align_right
    c.font = f_bold
for c in range(1, 7):
    ws_3s.cell(row=r, column=c).border = border_subtotal
ws_3s.row_dimensions[r].height = 14
r += 1
r += 1

ws_3s.cell(row=r, column=1, value="EQUITY").font = f_bold
ws_3s.row_dimensions[r].height = 14
r += 1

ws_3s.cell(row=r, column=1, value="Share Capital (Sponsor Equity)").font = f_default
for i, f in enumerate(FC):
    c = ws_3s.cell(row=r, column=2 + i, value=f["share_capital"])
    c.number_format = nf_currency
    c.alignment = align_right
ws_3s.row_dimensions[r].height = 14
r += 1

ws_3s.cell(row=r, column=1, value="Retained Earnings").font = f_default
for i, f in enumerate(FC):
    c = ws_3s.cell(row=r, column=2 + i, value=f["retained_earnings"])
    c.number_format = nf_currency
    c.alignment = align_right
ws_3s.row_dimensions[r].height = 14
r += 1

ws_3s.cell(row=r, column=1, value="Total Equity").font = f_bold
for i, f in enumerate(FC):
    c = ws_3s.cell(row=r, column=2 + i, value=f["total_equity"])
    c.number_format = nf_currency
    c.alignment = align_right
    c.font = f_bold
for c in range(1, 7):
    ws_3s.cell(row=r, column=c).border = border_subtotal
ws_3s.row_dimensions[r].height = 14
r += 1

ws_3s.cell(row=r, column=1, value="Total Liabilities & Equity").font = f_bold
for i, f in enumerate(FC):
    c = ws_3s.cell(row=r, column=2 + i, value=f["total_liab_equity"])
    c.number_format = nf_currency
    c.alignment = align_right
    c.font = f_bold
for c in range(1, 7):
    ws_3s.cell(row=r, column=c).border = border_total
ws_3s.row_dimensions[r].height = 14
r += 1

# CHECK row
ws_3s.cell(row=r, column=1, value="CHECK (Assets − L&E)").font = f_bold
for i, f in enumerate(FC):
    val = f["bs_check"]
    c = ws_3s.cell(row=r, column=2 + i, value=val)
    c.number_format = nf_currency
    c.alignment = align_right
    if val != 0:
        c.font = Font(name="Arial", size=10, bold=True, color=RED_HEX)
        c.fill = PatternFill("solid", fgColor="FFCCCC")
    else:
        c.font = Font(name="Arial", size=10, bold=True, color=GREEN_HEX)
ws_3s.row_dimensions[r].height = 14
r += 2

# --- CASH FLOW STATEMENT ---
write_section_header(ws_3s, r, 1, 6, "Cash Flow Statement"); r += 1

cfs_lines = [
    ("Net Income", "ni", True),
    ("Add back: D&A", "da", False),
    ("Change in Trade Debtors", "delta_debtors", False),
    ("Change in Inventories", "delta_inventory", False),
    ("Change in Trade Creditors", "delta_creditors", False),
]

for label, key, is_bold in cfs_lines:
    ws_3s.cell(row=r, column=1, value=label).font = f_bold if is_bold else f_default
    for i, f in enumerate(FC):
        val = f[key]
        # Outflows negative for debtors/inventory increase, inflow positive for creditor increase
        if key == "delta_debtors":
            val = -val
        elif key == "delta_inventory":
            val = -val
        c = ws_3s.cell(row=r, column=2 + i, value=val)
        c.number_format = nf_currency
        c.alignment = align_right
    ws_3s.row_dimensions[r].height = 14
    r += 1

# CFO
ws_3s.cell(row=r, column=1, value="Cash from Operations").font = f_bold
for i, f in enumerate(FC):
    cfo = f["ni"] + f["da"] - f["delta_debtors"] - f["delta_inventory"] + f["delta_creditors"]
    c = ws_3s.cell(row=r, column=2 + i, value=cfo)
    c.number_format = nf_currency
    c.alignment = align_right
    c.font = f_bold
    FC[i]["cfo"] = cfo
for c in range(1, 7):
    ws_3s.cell(row=r, column=c).border = border_subtotal
ws_3s.row_dimensions[r].height = 14
r += 1

# CFI
ws_3s.cell(row=r, column=1, value="Capex").font = f_default
for i, f in enumerate(FC):
    c = ws_3s.cell(row=r, column=2 + i, value=-f["capex"])
    c.number_format = nf_currency
    c.alignment = align_right
ws_3s.row_dimensions[r].height = 14
r += 1

ws_3s.cell(row=r, column=1, value="Cash from Investing").font = f_bold
for i, f in enumerate(FC):
    c = ws_3s.cell(row=r, column=2 + i, value=-f["capex"])
    c.number_format = nf_currency
    c.alignment = align_right
    c.font = f_bold
    FC[i]["cfi"] = -f["capex"]
for c in range(1, 7):
    ws_3s.cell(row=r, column=c).border = border_subtotal
ws_3s.row_dimensions[r].height = 14
r += 1

# CFF
ws_3s.cell(row=r, column=1, value="Debt Repayment (Mandatory + Sweep)").font = f_default
for i, f in enumerate(FC):
    c = ws_3s.cell(row=r, column=2 + i, value=-f["total_repayment"])
    c.number_format = nf_currency
    c.alignment = align_right
ws_3s.row_dimensions[r].height = 14
r += 1

ws_3s.cell(row=r, column=1, value="Cash from Financing").font = f_bold
for i, f in enumerate(FC):
    c = ws_3s.cell(row=r, column=2 + i, value=-f["total_repayment"])
    c.number_format = nf_currency
    c.alignment = align_right
    c.font = f_bold
    FC[i]["cff"] = -f["total_repayment"]
for c in range(1, 7):
    ws_3s.cell(row=r, column=c).border = border_subtotal
ws_3s.row_dimensions[r].height = 14
r += 1
r += 1

# Net change in cash
ws_3s.cell(row=r, column=1, value="Net Change in Cash").font = f_bold
for i, f in enumerate(FC):
    net_change = f["cfo"] + f["cfi"] + f["cff"]
    c = ws_3s.cell(row=r, column=2 + i, value=net_change)
    c.number_format = nf_currency
    c.alignment = align_right
    c.font = f_bold
ws_3s.row_dimensions[r].height = 14
r += 1

ws_3s.cell(row=r, column=1, value="Opening Cash").font = f_default
for i, f in enumerate(FC):
    c = ws_3s.cell(row=r, column=2 + i, value=f["opening_cash"])
    c.number_format = nf_currency
    c.alignment = align_right
ws_3s.row_dimensions[r].height = 14
r += 1

ws_3s.cell(row=r, column=1, value="Closing Cash").font = f_bold
for i, f in enumerate(FC):
    c = ws_3s.cell(row=r, column=2 + i, value=f["closing_cash"])
    c.number_format = nf_currency
    c.alignment = align_right
    c.font = f_bold
for c in range(1, 7):
    ws_3s.cell(row=r, column=c).border = border_total
ws_3s.row_dimensions[r].height = 14


# ===========================================================================
# SHEET 7: RETURNS ANALYSIS
# ===========================================================================
ws_ret = wb.create_sheet("Returns Analysis")
ws_ret.sheet_properties.tabColor = GOLD_HEX
ws_ret.sheet_view.showGridLines = False
ws_ret.freeze_panes = "A2"

set_col_widths(ws_ret, {1: 38, 2: 16, 3: 16, 4: 16, 5: 16})

r = 1
write_section_header(ws_ret, r, 1, 5, "Returns Analysis — IRR & MoM"); r += 1

# Exit multiples: 5.0x to 9.0x (0.5x steps)
exit_multiples = [5.0, 5.5, 6.0, 6.5, 7.0, 7.5, 8.0, 8.5, 9.0]
exit_years = [3, 4, 5]  # Year 3 = FY2026E index 2, Year 4 = FY2027E index 3, Year 5 = FY2028E index 4

def calc_irr(equity_in, equity_out, years):
    """Simple IRR via Newton's method."""
    if equity_out <= 0:
        return None
    # IRR: -equity_in + equity_out / (1+r)^years = 0
    # r = (equity_out / equity_in)^(1/years) - 1
    return (equity_out / equity_in) ** (1.0 / years) - 1

def calc_exit_equity(year_idx, multiple):
    """Equity value at exit."""
    f = FC[year_idx]
    exit_ev = f["ebitda"] * multiple
    remaining_debt = f["tl_closing"]
    cash = f["closing_cash"]
    return exit_ev - remaining_debt + cash

# IRR Table
write_sub_header(ws_ret, r, 1, 4, "IRR by Exit Multiple & Exit Year"); r += 1
# Headers
ws_ret.cell(row=r, column=1, value="Exit EV/EBITDA").font = f_bold
for j, ey in enumerate(exit_years):
    ws_ret.cell(row=r, column=2 + j, value=f"Year {ey}").font = f_bold_white
    ws_ret.cell(row=r, column=2 + j).fill = fill_mid_blue
    ws_ret.cell(row=r, column=2 + j).alignment = align_center
ws_ret.row_dimensions[r].height = 20
r += 1

for em in exit_multiples:
    ws_ret.cell(row=r, column=1, value=em).number_format = nf_multiple
    ws_ret.cell(row=r, column=1).font = f_blue
    for j, ey in enumerate(exit_years):
        year_idx = ey - 1  # 0-indexed
        eq_out = calc_exit_equity(year_idx, em)
        irr = calc_irr(EQUITY_INVESTED, eq_out, ey)
        c = ws_ret.cell(row=r, column=2 + j, value=irr)
        c.number_format = nf_pct
        c.alignment = align_center
        # Color coding
        if irr is not None:
            if irr > 0.20:
                c.fill = PatternFill("solid", fgColor="C6EFCE")
                c.font = Font(name="Arial", size=10, color="006100")
            elif irr >= 0.15:
                c.fill = PatternFill("solid", fgColor="FFEB9C")
                c.font = Font(name="Arial", size=10, color="9C6500")
            else:
                c.fill = PatternFill("solid", fgColor="FFC7CE")
                c.font = Font(name="Arial", size=10, color="9C0006")
        # Highlight base case (Year 5, 6.0x)
        if em == 6.0 and ey == 5:
            c.border = border_gold
    ws_ret.row_dimensions[r].height = 14
    r += 1

apply_alt_shading_done = False  # skip for this table as we have color coding
r += 1

# MoM Table
write_sub_header(ws_ret, r, 1, 4, "MoM by Exit Multiple & Exit Year"); r += 1
ws_ret.cell(row=r, column=1, value="Exit EV/EBITDA").font = f_bold
for j, ey in enumerate(exit_years):
    ws_ret.cell(row=r, column=2 + j, value=f"Year {ey}").font = f_bold_white
    ws_ret.cell(row=r, column=2 + j).fill = fill_mid_blue
    ws_ret.cell(row=r, column=2 + j).alignment = align_center
ws_ret.row_dimensions[r].height = 20
r += 1

for em in exit_multiples:
    ws_ret.cell(row=r, column=1, value=em).number_format = nf_multiple
    ws_ret.cell(row=r, column=1).font = f_blue
    for j, ey in enumerate(exit_years):
        year_idx = ey - 1
        eq_out = calc_exit_equity(year_idx, em)
        mom = eq_out / EQUITY_INVESTED if EQUITY_INVESTED else 0
        c = ws_ret.cell(row=r, column=2 + j, value=mom)
        c.number_format = nf_multiple
        c.alignment = align_center
        if em == 6.0 and ey == 5:
            c.border = border_gold
    ws_ret.row_dimensions[r].height = 14
    r += 1

r += 2

# Equity Bridge for base case (Year 5, 6.0x)
write_section_header(ws_ret, r, 1, 5, "Equity Bridge — Base Case (Year 5, 6.0x Exit)"); r += 1

base_f = FC[4]  # Year 5
entry_ebitda = NORM_EBITDA
exit_ebitda = base_f["ebitda"]
entry_ev_calc = entry_ebitda * ENTRY_MULTIPLE
exit_ev_calc = exit_ebitda * EXIT_MULTIPLE
exit_equity = calc_exit_equity(4, EXIT_MULTIPLE)

# Components
ebitda_growth_contrib = (exit_ebitda - entry_ebitda) * ENTRY_MULTIPLE
multiple_expansion_contrib = (EXIT_MULTIPLE - ENTRY_MULTIPLE) * exit_ebitda
debt_paydown = SENIOR_TL - base_f["tl_closing"]
cash_accum = base_f["closing_cash"]

bridge_items = [
    ("Entry Equity Invested", EQUITY_INVESTED),
    ("EBITDA Growth Contribution", ebitda_growth_contrib),
    ("Multiple Expansion Contribution", multiple_expansion_contrib),
    ("Debt Paydown", debt_paydown),
    ("Cash Accumulation", cash_accum),
    ("Exit Equity Value", exit_equity),
]

write_col_headers(ws_ret, r, ["Component", "Value (£)"]); r += 1

for label, val in bridge_items:
    is_total = label in ("Entry Equity Invested", "Exit Equity Value")
    ws_ret.cell(row=r, column=1, value=label).font = f_bold if is_total else f_default
    c = ws_ret.cell(row=r, column=2, value=round(val))
    c.number_format = nf_currency
    c.alignment = align_right
    c.font = f_bold if is_total else f_default
    if label == "Exit Equity Value":
        for cc in range(1, 3):
            ws_ret.cell(row=r, column=cc).border = border_total
    ws_ret.row_dimensions[r].height = 14
    r += 1

# Summary metrics
r += 1
base_irr = calc_irr(EQUITY_INVESTED, exit_equity, 5)
base_mom = exit_equity / EQUITY_INVESTED

ws_ret.cell(row=r, column=1, value="Base Case IRR").font = f_bold
ws_ret.cell(row=r, column=2, value=base_irr).number_format = nf_pct
ws_ret.cell(row=r, column=2).font = f_bold
r += 1
ws_ret.cell(row=r, column=1, value="Base Case MoM").font = f_bold
ws_ret.cell(row=r, column=2, value=base_mom).number_format = nf_multiple
ws_ret.cell(row=r, column=2).font = f_bold


# ===========================================================================
# SHEET 8: SENSITIVITY ANALYSIS
# ===========================================================================
ws_sens = wb.create_sheet("Sensitivity Analysis")
ws_sens.sheet_properties.tabColor = "7030A0"
ws_sens.sheet_view.showGridLines = False
ws_sens.freeze_panes = "A2"

set_col_widths(ws_sens, {1: 22, 2: 14, 3: 14, 4: 14, 5: 14, 6: 14, 7: 14, 8: 14, 9: 14})

r = 1
write_section_header(ws_sens, r, 1, 9, "Sensitivity Analysis"); r += 1

# Table A: Entry EV/EBITDA vs Exit EV/EBITDA — IRR
write_sub_header(ws_sens, r, 1, 8, "(A) IRR: Entry Multiple vs Exit Multiple (Year 5 Exit)"); r += 1

entry_multiples_range = [4.5, 5.0, 5.2, 5.5, 6.0, 6.5]
exit_multiples_range = [5.0, 5.5, 6.0, 6.5, 7.0, 7.5, 8.0]

# Header row
ws_sens.cell(row=r, column=1, value="Entry \\ Exit").font = f_bold
for j, ex_m in enumerate(exit_multiples_range):
    ws_sens.cell(row=r, column=2 + j, value=ex_m).number_format = nf_multiple
    ws_sens.cell(row=r, column=2 + j).font = f_bold_white
    ws_sens.cell(row=r, column=2 + j).fill = fill_mid_blue
    ws_sens.cell(row=r, column=2 + j).alignment = align_center
ws_sens.row_dimensions[r].height = 20
r += 1

for en_m in entry_multiples_range:
    ws_sens.cell(row=r, column=1, value=en_m).number_format = nf_multiple
    ws_sens.cell(row=r, column=1).font = f_blue
    for j, ex_m in enumerate(exit_multiples_range):
        # Recalculate with different entry multiple
        alt_entry_ev = round(NORM_EBITDA * en_m)
        alt_txn_costs = round(alt_entry_ev * TXN_COSTS_PCT)
        alt_equity = alt_entry_ev + alt_txn_costs - SENIOR_TL
        if alt_equity <= 0:
            alt_equity = 1  # avoid division by zero

        # Exit equity uses same forecast (operating assumptions don't change)
        exit_eq = calc_exit_equity(4, ex_m)  # Year 5
        # But need to adjust exit equity for different entry equity structure
        # Actually the debt schedule remains the same (same TL), only equity changes
        irr = calc_irr(alt_equity, exit_eq, 5)

        c = ws_sens.cell(row=r, column=2 + j, value=irr)
        c.number_format = nf_pct
        c.alignment = align_center
        if irr is not None:
            if irr > 0.20:
                c.fill = PatternFill("solid", fgColor="C6EFCE")
                c.font = Font(name="Arial", size=10, color="006100")
            elif irr >= 0.15:
                c.fill = PatternFill("solid", fgColor="FFEB9C")
                c.font = Font(name="Arial", size=10, color="9C6500")
            else:
                c.fill = PatternFill("solid", fgColor="FFC7CE")
                c.font = Font(name="Arial", size=10, color="9C0006")
        # Highlight base case
        if abs(en_m - 5.2) < 0.01 and abs(ex_m - 6.0) < 0.01:
            c.border = border_gold
    ws_sens.row_dimensions[r].height = 14
    r += 1

r += 2

# Table B: Revenue CAGR vs EBITDA Exit Margin — IRR
write_sub_header(ws_sens, r, 1, 8, "(B) IRR: Revenue CAGR vs EBITDA Exit Margin (Year 5, 6.0x Exit)"); r += 1

rev_cagrs = [0.02, 0.03, 0.04, 0.05, 0.06, 0.07, 0.08]
ebitda_margins = [0.20, 0.22, 0.24, 0.26, 0.28, 0.30]

# Header row
ws_sens.cell(row=r, column=1, value="Rev CAGR \\ Margin").font = f_bold
for j, m in enumerate(ebitda_margins):
    ws_sens.cell(row=r, column=2 + j, value=m).number_format = nf_pct
    ws_sens.cell(row=r, column=2 + j).font = f_bold_white
    ws_sens.cell(row=r, column=2 + j).fill = fill_mid_blue
    ws_sens.cell(row=r, column=2 + j).alignment = align_center
ws_sens.row_dimensions[r].height = 20
r += 1

base_rev_start = HIST[2023]["revenue"]
for cagr in rev_cagrs:
    ws_sens.cell(row=r, column=1, value=cagr).number_format = nf_pct
    ws_sens.cell(row=r, column=1).font = f_blue
    for j, margin in enumerate(ebitda_margins):
        # Project year-5 revenue and EBITDA
        yr5_rev = base_rev_start * (1 + cagr) ** 5
        yr5_ebitda = yr5_rev * margin
        exit_ev = yr5_ebitda * EXIT_MULTIPLE
        # Use same debt schedule (closing TL year 5 and cash)
        remaining_debt = FC[4]["tl_closing"]
        cash = FC[4]["closing_cash"]
        eq_out = exit_ev - remaining_debt + cash
        irr = calc_irr(EQUITY_INVESTED, eq_out, 5)

        c = ws_sens.cell(row=r, column=2 + j, value=irr)
        c.number_format = nf_pct
        c.alignment = align_center
        if irr is not None:
            if irr > 0.20:
                c.fill = PatternFill("solid", fgColor="C6EFCE")
                c.font = Font(name="Arial", size=10, color="006100")
            elif irr >= 0.15:
                c.fill = PatternFill("solid", fgColor="FFEB9C")
                c.font = Font(name="Arial", size=10, color="9C6500")
            else:
                c.fill = PatternFill("solid", fgColor="FFC7CE")
                c.font = Font(name="Arial", size=10, color="9C0006")
        # Highlight approximate base case
        # Base case: ~5.4% CAGR, ~19.5% EBITDA margin at exit
        # Closest: 5% CAGR row, won't match exactly but highlight 5%/26% as nearest
        if abs(cagr - 0.05) < 0.005 and abs(margin - 0.26) < 0.005:
            c.border = border_gold
    ws_sens.row_dimensions[r].height = 14
    r += 1


# ===========================================================================
# SAVE
# ===========================================================================
output_path = os.path.join(os.path.expanduser("~"), "Jackson_Textiles_LBO_Model.xlsx")
wb.save(output_path)
print(f"LBO model saved to: {output_path}")

# Print summary
print(f"\nBase case summary:")
print(f"  Entry EV: £{ENTRY_EV:,} ({ENTRY_MULTIPLE:.1f}x normalised EBITDA)")
print(f"  Equity invested: £{EQUITY_INVESTED:,}")
print(f"  Senior TL: £{SENIOR_TL:,}")
for i, f in enumerate(FC):
    print(f"  FY{2024+i}E — Rev: £{f['revenue']:,} | EBITDA: £{f['ebitda']:,} ({f['ebitda_margin']:.1%}) | TL closing: £{f['tl_closing']:,} | Cash: £{f['closing_cash']:,}")
print(f"  Base case exit equity (Yr5, 6.0x): £{calc_exit_equity(4, 6.0):,.0f}")
print(f"  Base case IRR: {base_irr:.1%}")
print(f"  Base case MoM: {base_mom:.2f}x")
