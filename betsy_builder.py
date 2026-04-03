#!/usr/bin/env python3
"""
betsy_builder.py — Builds Excel budget spreadsheets + Etsy listing copy.
Usage: python3 betsy_builder.py "<niche string>"
"""

import re
import sys
import json
from copy import copy
from datetime import datetime
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import PatternFill, Font, Alignment, Border, Side
from openpyxl.utils import get_column_letter

# ── Color palette ──────────────────────────────────────────────────────────────
TEAL_DARK  = "1A6B6B"
TEAL_MID   = "2A9D8F"
MINT       = "D4F1F4"
ACCENT     = "E9C46A"
WHITE      = "FFFFFF"

# ── Style helpers ──────────────────────────────────────────────────────────────
def _fill(hex_color):
    return PatternFill("solid", fgColor=hex_color)

def _thin_border():
    side = Side(style="thin", color="CCCCCC")
    return Border(left=side, right=side, top=side, bottom=side)

def _header_row(ws, row, cols, bg=TEAL_DARK):
    for col, label in enumerate(cols, 1):
        c = ws.cell(row=row, column=col, value=label)
        c.fill = _fill(bg)
        c.font = Font(bold=True, color=WHITE, size=10, name="Calibri")
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        c.border = _thin_border()

def _data_row(ws, row, values, shade=False):
    bg = MINT if shade else WHITE
    for col, val in enumerate(values, 1):
        c = ws.cell(row=row, column=col, value=val)
        c.fill = _fill(bg)
        c.font = Font(color="333333", name="Calibri", size=10)
        c.border = _thin_border()
        c.alignment = Alignment(vertical="center", wrap_text=True)

def _title(ws, cell_ref, text, bg=TEAL_MID, span_end=None):
    if span_end:
        ws.merge_cells(f"{cell_ref}:{span_end}")
    c = ws[cell_ref]
    c.value = text
    c.fill = _fill(bg)
    c.font = Font(bold=True, color=WHITE, size=14, name="Calibri")
    c.alignment = Alignment(horizontal="center", vertical="center")

def _accent(ws, cell_ref, text, span_end=None):
    if span_end:
        ws.merge_cells(f"{cell_ref}:{span_end}")
    c = ws[cell_ref]
    c.value = text
    c.fill = _fill(ACCENT)
    c.font = Font(bold=True, color="333333", name="Calibri", size=11)
    c.alignment = Alignment(horizontal="center", vertical="center")
    c.border = _thin_border()

def _summary_row(ws, row, values):
    for col, val in enumerate(values, 1):
        c = ws.cell(row=row, column=col, value=val)
        c.fill = _fill(MINT)
        c.font = Font(bold=True, color=TEAL_DARK, name="Calibri", size=11)
        c.border = _thin_border()
        c.alignment = Alignment(horizontal="center", vertical="center")

def _col_widths(ws, widths):
    for i, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(i)].width = w


# ══════════════════════════════════════════════════════════════════════════════
# NICHE BUILDERS — each receives an empty Workbook, populates it, returns it
# ══════════════════════════════════════════════════════════════════════════════

def build_budget(wb: Workbook) -> Workbook:
    ws = wb.active
    ws.title = "Monthly Budget"

    ws.merge_cells("A1:F1")
    _title(ws, "A1", "Monthly Budget Tracker")
    ws.row_dimensions[1].height = 34

    _accent(ws, "A3", "INCOME", span_end="F3")
    _header_row(ws, 4, ["Source", "Projected", "Actual", "Difference", "Notes", "Category"])
    for i, item in enumerate(["Primary Job", "Side Hustle", "Freelance", "Other Income"], 5):
        _data_row(ws, i, [item, 0, 0, f"=C{i}-B{i}", "", "Income"], shade=(i % 2 == 0))

    _accent(ws, "A10", "FIXED EXPENSES", span_end="F10")
    _header_row(ws, 11, ["Expense", "Projected", "Actual", "Difference", "Due Date", "Category"])
    for i, item in enumerate(["Rent / Mortgage", "Car Payment", "Insurance", "Subscriptions", "Phone", "Internet"], 12):
        _data_row(ws, i, [item, 0, 0, f"=C{i}-B{i}", "", "Fixed"], shade=(i % 2 == 0))

    _accent(ws, "A19", "VARIABLE EXPENSES", span_end="F19")
    _header_row(ws, 20, ["Expense", "Projected", "Actual", "Difference", "Priority", "Category"])
    for i, item in enumerate(["Groceries", "Dining Out", "Gas / Transport", "Entertainment", "Clothing", "Personal Care"], 21):
        _data_row(ws, i, [item, 0, 0, f"=C{i}-B{i}", "Medium", "Variable"], shade=(i % 2 == 0))

    _accent(ws, "A28", "SUMMARY", span_end="F28")
    _header_row(ws, 29, ["Item", "Projected", "Actual", "Surplus/Deficit", "", ""])
    for i, (label, proj, actual) in enumerate([
        ("Total Income",    "=SUM(B5:B8)",         "=SUM(C5:C8)"),
        ("Total Expenses",  "=SUM(B12:B17,B21:B26)","=SUM(C12:C17,C21:C26)"),
        ("Net Balance",     "=B30-B31",             "=C30-C31"),
    ], 30):
        _summary_row(ws, i, [label, proj, actual, f"=C{i}-B{i}", "", ""])

    _col_widths(ws, [22, 13, 13, 14, 14, 14])
    ws.freeze_panes = ws["A2"]
    return wb


def build_biweekly(wb: Workbook) -> Workbook:
    ws = wb.active
    ws.title = "Biweekly Budget"

    ws.merge_cells("A1:G1")
    _title(ws, "A1", "Biweekly Paycheck Budget Planner")
    ws.row_dimensions[1].height = 34

    _accent(ws, "A3", "PAYCHECK TRACKER (26 PAY PERIODS)", span_end="G3")
    _header_row(ws, 4, ["Period #", "Pay Date", "Gross Pay", "Taxes/Deductions", "Net Pay", "Carry-Over", "Available"])
    for i in range(1, 27):
        row = i + 4
        _data_row(ws, row, [i, "", 0, 0, f"=C{row}-D{row}", 0, f"=E{row}+F{row}"], shade=(i % 2 == 0))

    _accent(ws, "A32", "BILL ASSIGNMENT BY PAYCHECK", span_end="G32")
    _header_row(ws, 33, ["Bill", "Amount", "Due Date", "Paycheck #", "Paid?", "Confirmation #", "Notes"])
    for i, bill in enumerate(["Rent/Mortgage","Electric","Water","Internet","Phone",
                               "Car Insurance","Health Insurance","Car Payment","Groceries","Gas"], 34):
        _data_row(ws, i, [bill, 0, "", "", "No", "", ""], shade=(i % 2 == 0))

    _accent(ws, "A45", "ANNUAL OVERVIEW", span_end="G45")
    _header_row(ws, 46, ["Total Gross (26)", "Total Net (26)", "Total Bills", "Annual Surplus", "", "", ""])
    _summary_row(ws, 47, ["=SUM(C5:C30)", "=SUM(E5:E30)", "=SUM(B34:B43)", "=B47-C47", "", "", ""])

    _col_widths(ws, [20, 13, 13, 13, 13, 16, 16])
    ws.freeze_panes = ws["A2"]
    return wb


def build_wedding(wb: Workbook) -> Workbook:
    ws = wb.active
    ws.title = "Wedding Budget"

    ws.merge_cells("A1:H1")
    _title(ws, "A1", "Wedding Budget Planner")
    ws.row_dimensions[1].height = 34

    categories = [
        ("VENUE & CATERING", ["Venue Rental", "Catering (per head)", "Wedding Cake", "Bar / Drinks", "Rehearsal Dinner"]),
        ("FLOWERS & DECOR",  ["Bridal Bouquet", "Bridesmaid Bouquets", "Centerpieces", "Ceremony Decor", "Reception Decor"]),
        ("ATTIRE",           ["Wedding Dress", "Alterations", "Veil / Accessories", "Groom Suit/Tux", "Bridal Party Attire"]),
        ("PHOTOGRAPHY",      ["Photographer", "Videographer", "Photo Booth", "Albums/Prints", ""]),
        ("MUSIC",            ["DJ / Band", "Ceremony Musicians", "Sound Equipment", "", ""]),
        ("STATIONERY",       ["Invitations", "Programs", "Place Cards", "Thank You Cards", ""]),
        ("OTHER",            ["Officiant", "Transportation", "Honeymoon Deposit", "Favors", "Miscellaneous"]),
    ]

    current_row = 3
    for cat_name, items in categories:
        ws.merge_cells(f"A{current_row}:H{current_row}")
        _accent(ws, f"A{current_row}", cat_name)
        current_row += 1
        _header_row(ws, current_row, ["Item", "Budget", "Actual Cost", "Deposit Paid",
                                      "Balance Due", "Vendor", "Paid?", "Notes"])
        current_row += 1
        for i, item in enumerate(items):
            if item:
                r = current_row
                _data_row(ws, r, [item, 0, 0, 0, f"=C{r}-D{r}", "", "No", ""], shade=(i % 2 == 0))
            current_row += 1
        current_row += 1

    ws.merge_cells(f"A{current_row}:H{current_row}")
    _accent(ws, f"A{current_row}", "GRAND TOTALS")
    current_row += 1
    _header_row(ws, current_row, ["", "Total Budget", "Total Actual", "Total Deposits",
                                   "Total Balance", "", "", ""])
    current_row += 1
    _summary_row(ws, current_row, ["", "=SUM(B:B)", "=SUM(C:C)", "=SUM(D:D)", "=SUM(E:E)", "", "", ""])

    _col_widths(ws, [22, 12, 12, 12, 12, 18, 8, 16])
    ws.freeze_panes = ws["A2"]
    return wb


def build_business(wb: Workbook) -> Workbook:
    ws = wb.active
    ws.title = "Business Budget"

    ws.merge_cells("A1:G1")
    _title(ws, "A1", "Small Business Budget & P&L Tracker")
    ws.row_dimensions[1].height = 34

    _accent(ws, "A3", "REVENUE STREAMS", span_end="G3")
    _header_row(ws, 4, ["Revenue Source", "Jan–Mar", "Apr–Jun", "Jul–Sep", "Oct–Dec", "Annual Total", "% of Revenue"])
    for i, item in enumerate(["Product Sales", "Service Revenue", "Consulting Fees", "Subscriptions/Recurring", "Other Income"], 5):
        r = i
        _data_row(ws, r, [item, 0, 0, 0, 0, f"=SUM(B{r}:E{r})", ""], shade=(i % 2 == 0))

    _accent(ws, "A11", "OPERATING EXPENSES", span_end="G11")
    _header_row(ws, 12, ["Expense Category", "Jan–Mar", "Apr–Jun", "Jul–Sep", "Oct–Dec", "Annual Total", "Tax Deductible?"])
    expenses = ["Rent / Office Space", "Payroll / Contractors", "Software & Tools",
                "Marketing / Advertising", "Inventory / COGS", "Shipping & Fulfillment",
                "Professional Services", "Equipment", "Travel & Entertainment",
                "Insurance", "Utilities", "Miscellaneous"]
    for i, item in enumerate(expenses, 13):
        r = i
        _data_row(ws, r, [item, 0, 0, 0, 0, f"=SUM(B{r}:E{r})", "Yes"], shade=(i % 2 == 0))

    _accent(ws, "A26", "P&L SUMMARY", span_end="G26")
    _header_row(ws, 27, ["Metric", "Jan–Mar", "Apr–Jun", "Jul–Sep", "Oct–Dec", "Annual", ""])
    for i, (label, q1, q2, q3, q4) in enumerate([
        ("Gross Revenue",  "=SUM(B5:B9)",    "=SUM(C5:C9)",    "=SUM(D5:D9)",    "=SUM(E5:E9)"),
        ("Total Expenses", "=SUM(B13:B24)",  "=SUM(C13:C24)",  "=SUM(D13:D24)",  "=SUM(E13:E24)"),
        ("Net Profit",     "=B28-B29",       "=C28-C29",       "=D28-D29",       "=E28-E29"),
        ("Profit Margin",  "=IF(B28=0,0,B30/B28)", "=IF(C28=0,0,C30/C28)", "=IF(D28=0,0,D30/D28)", "=IF(E28=0,0,E30/E28)"),
    ], 28):
        r = i
        _summary_row(ws, r, [label, q1, q2, q3, q4, f"=SUM(B{r}:E{r})", ""])

    _col_widths(ws, [24, 12, 12, 12, 12, 13, 14])
    ws.freeze_panes = ws["A2"]
    return wb


def build_debt(wb: Workbook) -> Workbook:
    ws = wb.active
    ws.title = "Debt Payoff"

    ws.merge_cells("A1:H1")
    _title(ws, "A1", "Debt Payoff Tracker — Avalanche & Snowball")
    ws.row_dimensions[1].height = 34

    _accent(ws, "A3", "DEBT INVENTORY", span_end="H3")
    _header_row(ws, 4, ["Debt Name", "Lender", "Balance", "Interest Rate", "Min Payment",
                         "Priority (Avalanche)", "Priority (Snowball)", "Notes"])
    for i, debt in enumerate(["Credit Card 1","Credit Card 2","Student Loan","Car Loan",
                               "Personal Loan","Medical Bill","Store Card","Other Debt"], 5):
        _data_row(ws, i, [debt, "", 0, "0%", 0, "", "", ""], shade=(i % 2 == 0))

    _accent(ws, "A14", "MONTHLY PAYOFF TRACKING", span_end="H14")
    _header_row(ws, 15, ["Month", "Starting Balance", "Payments Made", "Interest Charged",
                          "Ending Balance", "Extra Payment", "Debt Freed?", "Morale Note"])
    months = ["January","February","March","April","May","June",
              "July","August","September","October","November","December"]
    for i, month in enumerate(months, 16):
        r = i
        _data_row(ws, r, [month, 0, 0, 0, f"=B{r}+D{r}-C{r}", 0, "No", ""], shade=(i % 2 == 0))

    _accent(ws, "A29", "PAYOFF SUMMARY", span_end="H29")
    _header_row(ws, 30, ["Total Debt", "Total Paid (YTD)", "Total Interest", "Remaining Balance", "", "", "", ""])
    _summary_row(ws, 31, ["=SUM(C5:C12)", "=SUM(C16:C27)", "=SUM(D16:D27)", "=SUM(E5:E12)", "", "", "", ""])

    _col_widths(ws, [18, 16, 13, 13, 13, 16, 16, 18])
    ws.freeze_panes = ws["A2"]
    return wb


def build_savings(wb: Workbook) -> Workbook:
    ws = wb.active
    ws.title = "Savings Goals"

    ws.merge_cells("A1:G1")
    _title(ws, "A1", "Savings Goal & Sinking Fund Tracker")
    ws.row_dimensions[1].height = 34

    _accent(ws, "A3", "SAVINGS GOALS", span_end="G3")
    _header_row(ws, 4, ["Goal Name", "Target Amount", "Saved So Far", "% Complete",
                         "Monthly Contribution", "Target Date", "Notes"])
    for i, goal in enumerate(["Emergency Fund","Vacation","New Car","Home Down Payment",
                               "Holiday Gifts","New Electronics","Wedding Fund","Investment Seed"], 5):
        r = i
        _data_row(ws, r, [goal, 0, 0, f"=IF(B{r}=0,0,C{r}/B{r})", 0, "", ""], shade=(i % 2 == 0))
        ws.cell(row=r, column=4).number_format = "0%"

    _accent(ws, "A14", "MONTHLY CONTRIBUTION LOG", span_end="G14")
    _header_row(ws, 15, ["Month", "Income", "Total Saved", "Savings Rate", "Emergency", "Vacation", "Other Goals"])
    months = ["January","February","March","April","May","June",
              "July","August","September","October","November","December"]
    for i, month in enumerate(months, 16):
        r = i
        _data_row(ws, r, [month, 0, 0, f"=IF(B{r}=0,0,C{r}/B{r})", 0, 0, 0], shade=(i % 2 == 0))
        ws.cell(row=r, column=4).number_format = "0%"

    _accent(ws, "A29", "ANNUAL SUMMARY", span_end="G29")
    _header_row(ws, 30, ["Total Income", "Total Saved", "Avg Savings Rate", "Largest Goal", "", "", ""])
    _summary_row(ws, 31, ["=SUM(B16:B27)", "=SUM(C16:C27)", "=IF(B31=0,0,C31/B31)", "", "", "", ""])
    ws.cell(row=31, column=3).number_format = "0%"

    _col_widths(ws, [22, 13, 13, 13, 14, 14, 14])
    ws.freeze_panes = ws["A2"]
    return wb


# ══════════════════════════════════════════════════════════════════════════════
# NICHE REGISTRY
# ══════════════════════════════════════════════════════════════════════════════

NICHES = {
    "budget":   {"builder": build_budget,   "price": 11, "keywords": ["budget", "monthly", "tracker", "personal"]},
    "biweekly": {"builder": build_biweekly, "price": 9,  "keywords": ["biweekly", "bi-weekly", "paycheck", "payroll", "twice"]},
    "wedding":  {"builder": build_wedding,  "price": 14, "keywords": ["wedding", "bride", "groom", "ceremony", "bridal"]},
    "business": {"builder": build_business, "price": 12, "keywords": ["business", "small biz", "startup", "profit", "revenue", "p&l"]},
    "debt":     {"builder": build_debt,     "price": 9,  "keywords": ["debt", "payoff", "avalanche", "snowball", "loan", "credit"]},
    "savings":  {"builder": build_savings,  "price": 9,  "keywords": ["savings", "save", "goal", "sinking", "fund", "emergency"]},
}


NICHE_SHEET_TITLES = {
    "budget":   "Monthly Budget",
    "biweekly": "Biweekly Budget",
    "wedding":  "Wedding Budget",
    "business": "Business Budget",
    "debt":     "Debt Payoff",
    "savings":  "Savings Goals",
}

NICHE_DISPLAY_NAMES = {
    "budget":   "Monthly Budget Planner",
    "biweekly": "Biweekly Paycheck Budget",
    "wedding":  "Wedding Budget Planner",
    "business": "Small Business Budget & P&L",
    "debt":     "Debt Payoff Tracker",
    "savings":  "Savings Goal Tracker",
}


def detect_niche(niche_str: str) -> str:
    lower = niche_str.lower()
    scores = {key: 0 for key in NICHES}
    for key, data in NICHES.items():
        for kw in data["keywords"]:
            if kw in lower:
                scores[key] += 1
    best_key = max(scores, key=lambda k: scores[k])
    if scores[best_key] > 0:
        return best_key
    return "budget"


# ══════════════════════════════════════════════════════════════════════════════
# ETSY LISTING COPY
# ══════════════════════════════════════════════════════════════════════════════

LISTINGS = {
    "budget": {
        "title": "Monthly Budget Planner Spreadsheet | Editable Excel Template | Personal Finance Tracker | Instant Download",
        "price": 11,
        "tags": ["budget spreadsheet", "monthly budget", "excel budget", "personal finance", "budget template",
                 "money tracker", "expense tracker", "financial planner", "instant download", "google sheets"],
        "description": (
            "Take control of your finances with this beautifully designed Monthly Budget Planner Spreadsheet!\n\n"
            "✅ WHAT'S INCLUDED:\n"
            "• Income tracking (multiple sources)\n"
            "• Fixed & variable expense categories\n"
            "• Auto-calculating net balance\n"
            "• Color-coded teal/mint design\n\n"
            "✅ FEATURES:\n"
            "• Pre-built formulas — just enter your numbers\n"
            "• Fully editable in Excel (.xlsx) or Google Sheets\n"
            "• Projected vs. actual comparison\n"
            "• Printable layout\n\n"
            "✅ INSTANT DIGITAL DOWNLOAD — no waiting!\n\n"
            "Perfect for households, students, and anyone ready to get their money organized. ⭐"
        ),
    },
    "biweekly": {
        "title": "Biweekly Paycheck Budget Spreadsheet | Excel Planner | 26 Pay Periods | Bill Tracker | Instant Download",
        "price": 9,
        "tags": ["biweekly budget", "paycheck planner", "biweekly spreadsheet", "bill tracker", "pay period budget",
                 "excel template", "budget planner", "personal finance", "instant download", "money organizer"],
        "description": (
            "Finally — a budget built around YOUR paycheck schedule!\n\n"
            "This Biweekly Paycheck Budget Spreadsheet covers all 26 pay periods and maps your bills to each one.\n\n"
            "✅ WHAT'S INCLUDED:\n"
            "• 26-row paycheck tracker with net pay calculator\n"
            "• Bill assignment by paycheck number\n"
            "• Carry-over balance tracking\n"
            "• Annual gross & net overview\n\n"
            "✅ FEATURES:\n"
            "• Auto-calculating formulas\n"
            "• Clean teal/mint design\n"
            "• Works in Excel or Google Sheets\n\n"
            "✅ INSTANT DIGITAL DOWNLOAD\n\n"
            "Stop guessing which paycheck covers which bill. Get organized today! 💰"
        ),
    },
    "wedding": {
        "title": "Wedding Budget Planner Spreadsheet | Editable Excel Template | Vendor Tracker | Bride & Groom Finance Tool",
        "price": 14,
        "tags": ["wedding budget", "wedding planner", "wedding spreadsheet", "bride budget", "wedding finance",
                 "vendor tracker", "excel wedding", "wedding template", "wedding checklist", "wedding organizer"],
        "description": (
            "Plan your dream wedding without the financial stress! 💍\n\n"
            "Tracks every vendor, deposit, and balance across all major categories.\n\n"
            "✅ CATEGORIES: Venue & Catering, Flowers & Decor, Attire, Photography, Music, Stationery, and more!\n\n"
            "✅ FEATURES:\n"
            "• Budget vs. actual cost comparison\n"
            "• Deposit & balance due tracking\n"
            "• Vendor name fields\n"
            "• Grand total auto-calculator\n"
            "• Elegant teal design\n\n"
            "✅ INSTANT DOWNLOAD — Excel (.xlsx) + Google Sheets compatible 🌿"
        ),
    },
    "business": {
        "title": "Small Business Budget Spreadsheet | P&L Tracker | Quarterly Revenue & Expense Excel Template | Instant Download",
        "price": 12,
        "tags": ["business budget", "small business spreadsheet", "profit and loss", "p&l tracker", "business finance",
                 "expense tracker", "revenue tracker", "entrepreneur spreadsheet", "excel business", "instant download"],
        "description": (
            "Run your small business like a pro with this all-in-one Budget & P&L Tracker! 📊\n\n"
            "✅ WHAT'S INCLUDED:\n"
            "• Revenue stream tracker (4 quarters)\n"
            "• Operating expense categories\n"
            "• Quarterly & annual profit/loss summary\n"
            "• Profit margin auto-calculator\n"
            "• Tax-deductible expense flagging\n\n"
            "✅ IDEAL FOR: Freelancers, Etsy sellers, service businesses, LLCs\n\n"
            "✅ INSTANT DIGITAL DOWNLOAD — Excel + Google Sheets 🚀"
        ),
    },
    "debt": {
        "title": "Debt Payoff Tracker Spreadsheet | Avalanche & Snowball Method | Excel Template | Debt Free Journey Planner",
        "price": 9,
        "tags": ["debt payoff", "debt tracker", "debt snowball", "debt avalanche", "debt free", "credit card payoff",
                 "loan tracker", "budget spreadsheet", "financial freedom", "instant download"],
        "description": (
            "Your path to debt freedom starts here! 🎯\n\n"
            "Supports BOTH Avalanche (highest interest first) and Snowball (lowest balance first) methods.\n\n"
            "✅ WHAT'S INCLUDED:\n"
            "• Debt inventory with interest rates & minimums\n"
            "• Priority columns for both payoff strategies\n"
            "• Month-by-month balance tracker\n"
            "• Interest paid running total\n"
            "• Annual payoff summary\n\n"
            "✅ Auto-calculating balances • Motivating teal design • Excel + Google Sheets\n\n"
            "✅ INSTANT DIGITAL DOWNLOAD — Every payment is a step closer to freedom. 💪"
        ),
    },
    "savings": {
        "title": "Savings Goal Tracker Spreadsheet | Sinking Fund Planner | Excel Template | Emergency Fund | Instant Download",
        "price": 9,
        "tags": ["savings tracker", "savings goal", "sinking fund", "emergency fund", "savings planner",
                 "excel savings", "money goals", "financial goals", "budget spreadsheet", "instant download"],
        "description": (
            "Make every dollar work toward your goals! 🌱\n\n"
            "✅ WHAT'S INCLUDED:\n"
            "• 8 savings goal slots (fully customizable)\n"
            "• Auto-calculated % complete\n"
            "• Monthly contribution log (12 months)\n"
            "• Savings rate tracker\n"
            "• Annual summary\n\n"
            "✅ PERFECT FOR: Emergency funds, vacation savings, home down payment, holiday & gift funds\n\n"
            "✅ Beautiful teal/mint design • Pre-built formulas • Excel + Google Sheets\n\n"
            "✅ INSTANT DIGITAL DOWNLOAD — Dream it. Plan it. Save it. ✨"
        ),
    },
}


def generate_listing(niche_key: str, niche_str: str) -> str:
    data = LISTINGS[niche_key]
    lines = [
        f"NICHE: {niche_key.upper()}",
        f"INPUT STRING: {niche_str}",
        "=" * 60,
        f"TITLE:\n{data['title']}",
        "",
        f"PRICE: ${data['price']}.00",
        "",
        f"TAGS ({len(data['tags'])}):\n{', '.join(data['tags'])}",
        "",
        "DESCRIPTION:",
        data["description"],
        "=" * 60,
    ]
    return "\n".join(lines)


# ══════════════════════════════════════════════════════════════════════════════
# BUNDLE BUILDER
# ══════════════════════════════════════════════════════════════════════════════

def _copy_sheet(src_ws, dest_wb: Workbook) -> None:
    """Copy a worksheet cell-by-cell (with styles) into dest_wb as a new sheet."""
    dest_ws = dest_wb.create_sheet(title=src_ws.title)

    # Merge ranges first so merged cells exist before values are written
    for merge_range in src_ws.merged_cells.ranges:
        dest_ws.merge_cells(str(merge_range))

    for row in src_ws.iter_rows():
        for cell in row:
            new_cell = dest_ws.cell(row=cell.row, column=cell.column, value=cell.value)
            if cell.has_style:
                new_cell.fill      = copy(cell.fill)
                new_cell.font      = copy(cell.font)
                new_cell.border    = copy(cell.border)
                new_cell.alignment = copy(cell.alignment)
                new_cell.number_format = cell.number_format

    for col_letter, col_dim in src_ws.column_dimensions.items():
        if col_dim.width:
            dest_ws.column_dimensions[col_letter].width = col_dim.width

    for row_num, row_dim in src_ws.row_dimensions.items():
        if row_dim.height:
            dest_ws.row_dimensions[row_num].height = row_dim.height

    if src_ws.freeze_panes:
        dest_ws.freeze_panes = src_ws.freeze_panes


def _build_cover_sheet(ws, bundle_name: str, niche_keys: list, bundle_price: int,
                        individual_total: int) -> None:
    """Populate ws as a styled cover sheet for the bundle."""
    # ── Title ──────────────────────────────────────────────────────────────────
    ws.merge_cells("A1:F1")
    _title(ws, "A1", bundle_name, span_end=None)
    ws.row_dimensions[1].height = 42

    ws.merge_cells("A2:F2")
    sub = ws["A2"]
    sub.value = "Digital Spreadsheet Bundle  |  Excel + Google Sheets  |  Instant Download"
    sub.fill      = _fill(TEAL_MID)
    sub.font      = Font(color=WHITE, name="Calibri", size=11, italic=True)
    sub.alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[2].height = 22

    # ── Included products ──────────────────────────────────────────────────────
    _accent(ws, "A4", "WHAT'S INCLUDED IN THIS BUNDLE", span_end="F4")
    _header_row(ws, 5, ["#", "Product Name", "Sheet Tab", "Individual Price", "Key Features", "Category"])

    for i, key in enumerate(niche_keys, 1):
        row = i + 5
        listing  = LISTINGS[key]
        tags_preview = ", ".join(listing["tags"][:4])
        _data_row(ws, row, [
            i,
            NICHE_DISPLAY_NAMES.get(key, key.capitalize()),
            NICHE_SHEET_TITLES.get(key, key),
            f"${NICHES[key]['price']}.00",
            tags_preview,
            key.capitalize(),
        ], shade=(i % 2 == 0))

    # ── Price block ────────────────────────────────────────────────────────────
    price_row = len(niche_keys) + 7
    ws.merge_cells(f"A{price_row}:B{price_row}")
    _accent(ws, f"A{price_row}", "INDIVIDUAL TOTAL")
    ws.merge_cells(f"C{price_row}:F{price_row}")
    c = ws[f"C{price_row}"]
    c.value     = f"${individual_total}.00 if purchased separately"
    c.fill      = _fill(MINT)
    c.font      = Font(color="333333", name="Calibri", size=11)
    c.alignment = Alignment(horizontal="center", vertical="center")
    c.border    = _thin_border()

    bp_row = price_row + 1
    ws.merge_cells(f"A{bp_row}:B{bp_row}")
    _accent(ws, f"A{bp_row}", "BUNDLE PRICE")
    ws.merge_cells(f"C{bp_row}:F{bp_row}")
    c = ws[f"C{bp_row}"]
    c.value     = f"${bundle_price}.00  —  Save ${individual_total - bundle_price}!"
    c.fill      = _fill(ACCENT)
    c.font      = Font(bold=True, color="333333", name="Calibri", size=13)
    c.alignment = Alignment(horizontal="center", vertical="center")
    c.border    = _thin_border()
    ws.row_dimensions[bp_row].height = 26

    # ── Instructions ───────────────────────────────────────────────────────────
    instr_row = bp_row + 2
    _accent(ws, f"A{instr_row}", "HOW TO USE YOUR BUNDLE", span_end=f"F{instr_row}")

    instructions = [
        ("1.", "Click any sheet tab at the bottom of the file to switch between spreadsheets."),
        ("2.", "Each sheet is fully editable — click any white or yellow cell and type your numbers."),
        ("3.", "Formulas calculate automatically. Never edit cells with =formula in them."),
        ("4.", "To use in Google Sheets: open Google Drive → New → File Upload → select this .xlsx file."),
        ("5.", "To print: File → Print, then set orientation to Landscape for best results."),
        ("6.", "Questions? Contact the seller via Etsy messages — we respond within 24 hours!"),
    ]
    for j, (num, text) in enumerate(instructions, instr_row + 1):
        _data_row(ws, j, [num, text, "", "", "", ""], shade=(j % 2 == 0))
        ws.merge_cells(f"B{j}:F{j}")

    _col_widths(ws, [4, 32, 18, 16, 22, 14])


def generate_bundle_listing(bundle_name: str, niche_keys: list, bundle_price: int) -> str:
    """Generate combined Etsy listing copy for a bundle."""
    # Title — Etsy max 140 chars
    display_parts = [NICHE_DISPLAY_NAMES.get(k, k.capitalize()) for k in niche_keys]
    joined = " + ".join(display_parts)
    suffix = " | Instant Download"
    variable = f"{bundle_name} | {joined} | Excel Spreadsheet Bundle"
    if len(variable + suffix) > 140:
        short_joined = " + ".join(k.capitalize() for k in niche_keys)
        variable = f"{bundle_name} | {short_joined} Budget Spreadsheets | Excel Bundle"
    if len(variable + suffix) > 140:
        max_var = 140 - len(suffix)
        cut = variable.rfind(" ", 0, max_var)
        variable = variable[:cut if cut != -1 else max_var]
    title = variable + suffix

    # Tags — combine, deduplicate, prioritise bundle tags, cap at 13
    seen: set = set()
    all_tags: list = []
    for priority_tag in ["spreadsheet bundle", "excel bundle", "budget bundle", "instant download"]:
        if priority_tag not in seen:
            seen.add(priority_tag)
            all_tags.append(priority_tag)
    for k in niche_keys:
        for tag in LISTINGS[k]["tags"]:
            if tag not in seen and len(all_tags) < 13:
                seen.add(tag)
                all_tags.append(tag)

    # Description
    desc_parts = [
        f"🎉 Get MORE for LESS with the {bundle_name}!\n",
        "This bundle combines premium, professionally designed spreadsheet templates "
        "into a single convenient file.\n",
        "━" * 40,
        "\n✅ WHAT'S INCLUDED:\n",
    ]
    for i, k in enumerate(niche_keys, 1):
        listing = LISTINGS[k]
        product_title = listing["title"].split("|")[0].strip()
        desc_parts.append(f"📊 {i}. {product_title}")
        # Pull the first three lines of the individual description as a teaser
        teaser_lines = [ln for ln in listing["description"].splitlines() if ln.strip()][:4]
        desc_parts.append("\n".join(f"   {ln}" for ln in teaser_lines))
        desc_parts.append("")

    desc_parts += [
        "━" * 40,
        "\n✅ ALL TEMPLATES INCLUDED IN ONE XLSX FILE",
        "✅ Works in Excel 2016+ and Google Sheets",
        "✅ Pre-built formulas — just enter your numbers",
        "✅ Colour-coded teal/mint design throughout",
        "✅ INSTANT DIGITAL DOWNLOAD — no waiting!\n",
        "Questions? Message us on Etsy — we respond within 24 hours. ⭐",
    ]
    description = "\n".join(desc_parts)

    lines = [
        f"BUNDLE: {bundle_name}",
        f"NICHES: {', '.join(niche_keys)}",
        "=" * 60,
        f"TITLE ({len(title)} chars):\n{title}",
        "",
        f"PRICE: ${bundle_price}.00",
        "",
        f"TAGS ({len(all_tags)}):\n{', '.join(all_tags)}",
        "",
        "DESCRIPTION:",
        description,
        "=" * 60,
    ]
    return "\n".join(lines)


def build_bundle(bundle_name: str, niche_keys: list) -> dict:
    """Build a multi-niche bundle workbook with cover sheet + Etsy listing copy."""
    valid_keys = [k for k in niche_keys if k in NICHES]
    if not valid_keys:
        raise ValueError(f"No valid niches in {niche_keys}. Valid: {list(NICHES)}")

    individual_total = sum(NICHES[k]["price"] for k in valid_keys)
    # 15% bundle discount, rounded to nearest dollar
    bundle_price = round(individual_total * 0.85)

    output_dir = Path.home() / "betsy_data" / "output"
    output_dir.mkdir(parents=True, exist_ok=True)

    timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    safe_name = re.sub(r"[^A-Za-z0-9_-]", "_", bundle_name)
    xlsx_name = f"Betsy_Bundle_{safe_name}_{timestamp}.xlsx"
    txt_name  = f"Betsy_Bundle_{safe_name}_{timestamp}_listing.txt"
    xlsx_path = output_dir / xlsx_name
    txt_path  = output_dir / txt_name

    bundle_wb = Workbook()

    # Cover sheet is the first tab (uses the default active sheet)
    cover_ws = bundle_wb.active
    cover_ws.title = "Bundle Cover"
    _build_cover_sheet(cover_ws, bundle_name, valid_keys, bundle_price, individual_total)

    # Append each niche sheet
    for key in valid_keys:
        temp_wb = Workbook()
        NICHES[key]["builder"](temp_wb)
        _copy_sheet(temp_wb.active, bundle_wb)

    bundle_wb.save(xlsx_path)

    listing = generate_bundle_listing(bundle_name, valid_keys, bundle_price)
    txt_path.write_text(listing)

    return {
        "xlsx_path":      str(xlsx_path),
        "listing_path":   str(txt_path),
        "bundle_name":    bundle_name,
        "niches":         valid_keys,
        "individual_total": individual_total,
        "bundle_price":   bundle_price,
        "timestamp":      timestamp,
    }


# ══════════════════════════════════════════════════════════════════════════════
# MAIN
# ══════════════════════════════════════════════════════════════════════════════

def build(niche_str: str) -> dict:
    """Build a single-niche xlsx and return paths + listing data for Etsy upload."""
    niche_key = detect_niche(niche_str)
    niche_data = NICHES[niche_key]
    listing = LISTINGS[niche_key]

    output_dir = Path.home() / "betsy_data" / "output"
    output_dir.mkdir(parents=True, exist_ok=True)

    timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    xlsx_name = f"betsy_{niche_key}_{timestamp}.xlsx"
    txt_name  = f"betsy_{niche_key}_{timestamp}_listing.txt"
    xlsx_path = output_dir / xlsx_name
    txt_path  = output_dir / txt_name

    wb = Workbook()
    niche_data["builder"](wb)
    wb.save(xlsx_path)
    txt_path.write_text(generate_listing(niche_key, niche_str))

    return {
        "xlsx_path":    str(xlsx_path),
        "listing_path": str(txt_path),
        "niche_key":    niche_key,
        "title":        listing["title"],
        "description":  listing["description"],
        "price":        listing["price"],
        "tags":         listing["tags"],
    }


def main():
    niche_str = sys.argv[1] if len(sys.argv) > 1 else "budget"
    niche_key = detect_niche(niche_str)
    niche_data = NICHES[niche_key]

    output_dir = Path.home() / "betsy_data" / "output"
    output_dir.mkdir(parents=True, exist_ok=True)

    timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    xlsx_name = f"betsy_{niche_key}_{timestamp}.xlsx"
    txt_name  = f"betsy_{niche_key}_{timestamp}_listing.txt"
    xlsx_path = output_dir / xlsx_name
    txt_path  = output_dir / txt_name

    wb = Workbook()
    niche_data["builder"](wb)
    wb.save(xlsx_path)

    txt_path.write_text(generate_listing(niche_key, niche_str))

    result = {
        "xlsx_path":    str(xlsx_path),
        "listing_path": str(txt_path),
        "niche":        niche_str,
        "niche_key":    niche_key,
        "timestamp":    timestamp,
    }
    print(json.dumps(result, indent=2))


if __name__ == "__main__":
    main()
