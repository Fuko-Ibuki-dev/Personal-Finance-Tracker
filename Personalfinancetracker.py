from openpyxl import Workbook
from openpyxl.styles import (Font, PatternFill, Alignment, Border, Side,
                              GradientFill)
from openpyxl.utils import get_column_letter, column_index_from_string
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.chart import BarChart, LineChart, PieChart, Reference
from openpyxl.chart.series import DataPoint
from openpyxl.formatting.rule import ColorScaleRule, CellIsRule, FormulaRule
from openpyxl.worksheet.table import Table, TableStyleInfo
from openpyxl.styles.numbers import FORMAT_PERCENTAGE_00
import datetime

wb = Workbook()

# ── Colour palette ────────────────────────────────────────────────────────────
C_BG        = "F7F8FA"   # page background
C_HEADER    = "1E3A5F"   # dark navy header
C_ACCENT1   = "2E86AB"   # teal accent
C_ACCENT2   = "A8DADC"   # light teal
C_GREEN     = "2D6A4F"
C_LIGHTGRN  = "D8F3DC"
C_RED       = "C1121F"
C_LIGHTRED  = "FFE5E5"
C_AMBER     = "E9C46A"
C_LIGHTAMB  = "FFF3CD"
C_WHITE     = "FFFFFF"
C_LGRAY     = "F0F2F5"
C_MGRAY     = "D0D4DC"
C_DGRAY     = "6B7280"
C_TEXT      = "1A1A2E"

# ── Style helpers ─────────────────────────────────────────────────────────────
def fill(hex_color):
    return PatternFill("solid", fgColor=hex_color)

def font(bold=False, size=11, color=C_TEXT, italic=False, name="Arial"):
    return Font(bold=bold, size=size, color=color, italic=italic, name=name)

def align(h="left", v="center", wrap=False):
    return Alignment(horizontal=h, vertical=v, wrap_text=wrap)

def border_thin():
    s = Side(style="thin", color=C_MGRAY)
    return Border(left=s, right=s, top=s, bottom=s)

def border_bottom():
    s = Side(style="thin", color=C_MGRAY)
    return Border(bottom=s)

def border_thick_bottom():
    s = Side(style="medium", color=C_HEADER)
    return Border(bottom=s)

def style_header_cell(cell, text, bg=C_HEADER, fg=C_WHITE, sz=11, bold=True, h="center"):
    cell.value = text
    cell.font = font(bold=bold, size=sz, color=fg)
    cell.fill = fill(bg)
    cell.alignment = align(h=h, v="center")
    cell.border = Border(bottom=Side(style="thin", color=C_ACCENT2))

def style_title(ws, row, col, text, sz=14, color=C_HEADER, bold=True, merge_to=None):
    cell = ws.cell(row=row, column=col, value=text)
    cell.font = font(bold=bold, size=sz, color=color)
    cell.alignment = align(h="left", v="center")
    if merge_to:
        ws.merge_cells(start_row=row, start_column=col,
                       end_row=row, end_column=merge_to)
    return cell

def style_kpi_card(ws, row, col, label, value_formula, bg=C_HEADER, sz_val=18):
    # Background block
    for r in range(row, row+3):
        for c in range(col, col+3):
            ws.cell(r, c).fill = fill(bg)
    ws.cell(row, col).value = label
    ws.cell(row, col).font = font(bold=False, size=9, color=C_ACCENT2)
    ws.cell(row, col).alignment = align("left", "center")
    ws.cell(row+1, col).value = value_formula
    ws.cell(row+1, col).font = font(bold=True, size=sz_val, color=C_WHITE)
    ws.cell(row+1, col).alignment = align("left", "center")
    ws.cell(row+1, col).number_format = '#,##0.00'
    ws.merge_cells(start_row=row, start_column=col, end_row=row, end_column=col+2)
    ws.merge_cells(start_row=row+1, start_column=col, end_row=row+1, end_column=col+2)
    ws.merge_cells(start_row=row+2, start_column=col, end_row=row+2, end_column=col+2)

def set_col_widths(ws, widths_dict):
    for col_letter, width in widths_dict.items():
        ws.column_dimensions[col_letter].width = width

def zebra_row(ws, row, cols, is_even):
    bg = C_LGRAY if is_even else C_WHITE
    for c in range(1, cols+1):
        ws.cell(row, c).fill = fill(bg)

# ═════════════════════════════════════════════════════════════════════════════
# SHEET 1 – CATEGORIES
# ═════════════════════════════════════════════════════════════════════════════
ws_cat = wb.active
ws_cat.title = "Categories"
ws_cat.sheet_view.showGridLines = False
ws_cat.sheet_properties.tabColor = C_ACCENT1

# Header
ws_cat.merge_cells("A1:F1")
ws_cat["A1"] = "⚙  CATEGORIES & SETUP"
ws_cat["A1"].font = font(bold=True, size=16, color=C_WHITE)
ws_cat["A1"].fill = fill(C_HEADER)
ws_cat["A1"].alignment = align("left", "center")
ws_cat.row_dimensions[1].height = 36
ws_cat["A2"] = "Edit these lists to customise your tracker. Dropdowns in Transactions will update automatically."
ws_cat["A2"].font = font(italic=True, size=10, color=C_DGRAY)
ws_cat.merge_cells("A2:F2")
ws_cat.row_dimensions[2].height = 22

# -- Categories table --
cat_headers = ["Category", "Subcategory", "Type", "Budget Currency", "", ""]
for ci, h in enumerate(cat_headers[:4], 1):
    c = ws_cat.cell(4, ci)
    style_header_cell(c, h, bg=C_ACCENT1)

categories_data = [
    ("Food",         "Groceries",      "Expense", "SGD"),
    ("Food",         "Dining Out",     "Expense", "SGD"),
    ("Food",         "Coffee & Drinks","Expense", "SGD"),
    ("Food",         "Delivery",       "Expense", "SGD"),
    ("Transport",    "Public Transit", "Expense", "SGD"),
    ("Transport",    "Taxi / Grab",    "Expense", "SGD"),
    ("Transport",    "Petrol",         "Expense", "SGD"),
    ("Transport",    "Parking",        "Expense", "SGD"),
    ("Subscription", "Streaming",      "Expense", "SGD"),
    ("Subscription", "Software",       "Expense", "SGD"),
    ("Subscription", "News / Mag",     "Expense", "SGD"),
    ("Shopping",     "Electronics",    "Expense", "SGD"),
    ("Shopping",     "Home & Living",  "Expense", "SGD"),
    ("Shopping",     "Personal Care",  "Expense", "SGD"),
    ("Clothes",      "Casual Wear",    "Expense", "SGD"),
    ("Clothes",      "Formal Wear",    "Expense", "SGD"),
    ("Clothes",      "Shoes",          "Expense", "SGD"),
    ("Investment",   "Stocks",         "Expense", "SGD"),
    ("Investment",   "ETF",            "Expense", "SGD"),
    ("Investment",   "Crypto",         "Expense", "SGD"),
    ("Investment",   "Savings",        "Expense", "SGD"),
    ("Others",       "Medical",        "Expense", "SGD"),
    ("Others",       "Education",      "Expense", "SGD"),
    ("Others",       "Gifts",          "Expense", "SGD"),
    ("Others",       "Miscellaneous",  "Expense", "SGD"),
    ("Salary",       "Monthly Salary", "Income",  "SGD"),
    ("Salary",       "Bonus",          "Income",  "SGD"),
    ("Side Income",  "Freelance",      "Income",  "SGD"),
    ("Side Income",  "Part-time",      "Income",  "SGD"),
    ("Investment",   "Dividends",      "Income",  "SGD"),
    ("Investment",   "Interest",       "Income",  "SGD"),
]

for ri, row_data in enumerate(categories_data, 5):
    for ci, val in enumerate(row_data, 1):
        c = ws_cat.cell(ri, ci, val)
        c.font = font(size=10)
        c.alignment = align("left", "center")
        c.border = border_bottom()
        if ri % 2 == 1:
            c.fill = fill(C_LGRAY)

# Unique category list (column F) for dropdown use
unique_cats = sorted(set(r[0] for r in categories_data))
ws_cat.cell(4, 6, "Unique Categories").font = font(bold=True, size=10, color=C_ACCENT1)
ws_cat.cell(4, 6).fill = fill(C_LGRAY)
for i, cat in enumerate(unique_cats, 5):
    ws_cat.cell(i, 6, cat).font = font(size=10)

# Type list in col G
ws_cat.cell(4, 7, "Type List").font = font(bold=True, size=10, color=C_ACCENT1)
ws_cat.cell(4, 7).fill = fill(C_LGRAY)
for i, t in enumerate(["Income", "Expense"], 5):
    ws_cat.cell(i, 7, t).font = font(size=10)

# Currency list col H
ws_cat.cell(4, 8, "Currency List").font = font(bold=True, size=10, color=C_ACCENT1)
ws_cat.cell(4, 8).fill = fill(C_LGRAY)
for i, cur in enumerate(["SGD", "RMB"], 5):
    ws_cat.cell(i, 8, cur).font = font(size=10)

# Payment methods col I
ws_cat.cell(4, 9, "Payment Methods").font = font(bold=True, size=10, color=C_ACCENT1)
ws_cat.cell(4, 9).fill = fill(C_LGRAY)
for i, pm in enumerate(["Cash", "Credit Card", "Debit Card",
                         "PayNow/PayLah", "WeChat Pay", "Alipay", "Others"], 5):
    ws_cat.cell(i, 9, pm).font = font(size=10)

set_col_widths(ws_cat, {"A":16,"B":20,"C":10,"D":15,"E":2,"F":18,"G":12,"H":14,"I":16})

# ═════════════════════════════════════════════════════════════════════════════
# SHEET 2 – EXCHANGE RATES
# ═════════════════════════════════════════════════════════════════════════════
ws_fx = wb.create_sheet("Exchange Rates")
ws_fx.sheet_view.showGridLines = False
ws_fx.sheet_properties.tabColor = C_ACCENT2[:6] if len(C_ACCENT2)==6 else C_ACCENT2

ws_fx.merge_cells("A1:E1")
ws_fx["A1"] = "💱  EXCHANGE RATES"
ws_fx["A1"].font = font(bold=True, size=16, color=C_WHITE)
ws_fx["A1"].fill = fill(C_HEADER)
ws_fx["A1"].alignment = align("left","center")
ws_fx.row_dimensions[1].height = 36

ws_fx["A2"] = "Update the rates below monthly. All transactions convert to SGD for analysis."
ws_fx["A2"].font = font(italic=True, size=10, color=C_DGRAY)
ws_fx.merge_cells("A2:E2")

fx_headers = ["Currency Pair", "Rate (to SGD)", "Last Updated", "Source", "Notes"]
for ci, h in enumerate(fx_headers, 1):
    style_header_cell(ws_fx.cell(4, ci), h, bg=C_ACCENT1)

fx_data = [
    ("RMB → SGD", 0.186, "2025-01-01", "MAS / XE.com", "1 RMB = 0.186 SGD"),
    ("SGD → SGD", 1.000, "—",          "Base Currency", "Always 1.000"),
]
for ri, row_data in enumerate(fx_data, 5):
    for ci, val in enumerate(row_data, 1):
        c = ws_fx.cell(ri, ci, val)
        c.font = font(size=10, color=(C_ACCENT1 if ci==2 else C_TEXT),
                      bold=(ci==2))
        c.alignment = align("center" if ci in [2,3] else "left", "center")
        c.border = border_thin()
        if ri % 2 == 1:
            c.fill = fill(C_LGRAY)
    ws_fx.cell(ri, 2).number_format = '0.000'

# Named reference block
ws_fx["A8"] = "Quick Reference"
ws_fx["A8"].font = font(bold=True, size=11, color=C_HEADER)
ws_fx["A9"] = "SGD Base Rate:"
ws_fx["B9"] = "=B5"
ws_fx["A10"] = "RMB to SGD Rate:"
ws_fx["B10"] = "=B6"
for r in [9,10]:
    ws_fx.cell(r,1).font = font(size=10)
    ws_fx.cell(r,2).font = font(bold=True, size=11, color=C_ACCENT1)
    ws_fx.cell(r,2).number_format = '0.000'

set_col_widths(ws_fx, {"A":18,"B":16,"C":16,"D":18,"E":30})

# ═════════════════════════════════════════════════════════════════════════════
# SHEET 3 – TRANSACTIONS
# ═════════════════════════════════════════════════════════════════════════════
ws_tx = wb.create_sheet("Transactions")
ws_tx.sheet_view.showGridLines = False
ws_tx.sheet_properties.tabColor = "2E86AB"
ws_tx.freeze_panes = "A6"

ws_tx.merge_cells("A1:K1")
ws_tx["A1"] = "📋  TRANSACTIONS"
ws_tx["A1"].font = font(bold=True, size=16, color=C_WHITE)
ws_tx["A1"].fill = fill(C_HEADER)
ws_tx["A1"].alignment = align("left","center")
ws_tx.row_dimensions[1].height = 36

ws_tx["A2"] = "Log every transaction below. Use dropdowns for Type, Category, Currency & Payment Method."
ws_tx["A2"].font = font(italic=True, size=10, color=C_DGRAY)
ws_tx.merge_cells("A2:K2")

# Summary bar row 3-4
summary_labels = [
    ("A3","Total Income (SGD)","=SUMPRODUCT((D6:D2000=\"Income\")*H6:H2000)"),
    ("D3","Total Expenses (SGD)","=SUMPRODUCT((D6:D2000=\"Expense\")*H6:H2000)"),
    ("G3","Net Savings (SGD)","=A3-D3"),
    ("J3","Transactions","=COUNTA(A6:A2000)"),
]
for addr_lbl, lbl, formula in summary_labels:
    r = int(addr_lbl[1:])
    c = column_index_from_string(addr_lbl[0])
    ws_tx.cell(r, c, lbl).font = font(size=9, color=C_DGRAY, bold=False)
    cell_val = ws_tx.cell(r+1, c, formula)
    cell_val.font = font(bold=True, size=13, color=C_ACCENT1)
    cell_val.number_format = '#,##0.00'
    ws_tx.cell(r, c).alignment = align("left","center")

ws_tx.row_dimensions[3].height = 18
ws_tx.row_dimensions[4].height = 22

# Column headers row 5
tx_headers = [
    ("A","Date","DATE"),
    ("B","Type","TYPE"),
    ("C","Category","CAT"),
    ("D","Subcategory","SUBCAT"),
    ("E","Amount","AMT_ORIG"),
    ("F","Currency","CUR"),
    ("G","FX Rate","FX"),
    ("H","Amount (SGD)","AMT_SGD"),
    ("I","Payment Method","PAY"),
    ("J","Notes","NOTES"),
    ("K","Month-Year","MONTHYR"),
]
for col_letter, header, _ in tx_headers:
    ci = column_index_from_string(col_letter)
    style_header_cell(ws_tx.cell(5, ci), header, bg=C_HEADER, sz=10)

ws_tx.row_dimensions[5].height = 22

# Sample data + formulas for rows 6-2000
sample_transactions = [
    ("2025-01-03","Expense","Food","Groceries",45.80,"SGD","Fairprice",""),
    ("2025-01-05","Income","Salary","Monthly Salary",5500.00,"SGD","","Jan salary"),
    ("2025-01-07","Expense","Food","Dining Out",28.50,"SGD","CIMB","Lunch with team"),
    ("2025-01-10","Expense","Transport","Taxi / Grab",12.30,"SGD","GrabPay","Late night"),
    ("2025-01-12","Expense","Subscription","Streaming",16.98,"SGD","Credit Card","Netflix"),
    ("2025-01-15","Expense","Shopping","Electronics",199.00,"SGD","Credit Card","Keyboard"),
    ("2025-01-18","Expense","Investment","ETF",500.00,"SGD","Bank Transfer","VWRA monthly"),
    ("2025-01-20","Expense","Food","Coffee & Drinks",6.50,"SGD","PayNow/PayLah",""),
    ("2025-01-22","Income","Side Income","Freelance",800.00,"SGD","PayNow/PayLah","Design project"),
    ("2025-01-25","Expense","Clothes","Casual Wear",89.00,"SGD","Credit Card","Uniqlo"),
    ("2025-01-28","Expense","Others","Medical",35.00,"SGD","Cash","Clinic visit"),
    ("2025-02-01","Expense","Food","Groceries",52.40,"SGD","Debit Card",""),
    ("2025-02-03","Income","Salary","Monthly Salary",5500.00,"SGD","","Feb salary"),
    ("2025-02-07","Expense","Transport","Public Transit",48.00,"SGD","EZ-Link","Monthly card"),
    ("2025-02-10","Expense","Food","Dining Out",42.00,"SGD","Credit Card","Team dinner"),
    ("2025-02-14","Expense","Shopping","Home & Living",320.00,"SGD","Credit Card","Bedding"),
    ("2025-02-18","Expense","Investment","Stocks",1000.00,"SGD","Bank Transfer","AAPL"),
    ("2025-02-22","Expense","Food","Delivery",18.90,"RMB","WeChat Pay","Meituan"),
    ("2025-02-25","Income","Investment","Dividends",120.00,"SGD","","Q1 dividend"),
    ("2025-02-28","Expense","Subscription","Software",12.99,"SGD","Credit Card","Adobe"),
    ("2025-03-03","Expense","Food","Groceries",61.20,"SGD","Debit Card",""),
    ("2025-03-05","Income","Salary","Monthly Salary",5500.00,"SGD","","Mar salary"),
    ("2025-03-08","Expense","Clothes","Shoes",149.00,"SGD","Credit Card","New Balance"),
    ("2025-03-12","Expense","Food","Coffee & Drinks",24.00,"SGD","PayNow/PayLah","Week of coffees"),
    ("2025-03-15","Expense","Investment","ETF",500.00,"SGD","Bank Transfer","VWRA monthly"),
    ("2025-03-18","Expense","Others","Education",299.00,"SGD","Credit Card","Online course"),
    ("2025-03-22","Expense","Transport","Taxi / Grab",22.50,"SGD","GrabPay",""),
    ("2025-03-26","Expense","Shopping","Personal Care",45.00,"SGD","Debit Card",""),
    ("2025-03-28","Income","Side Income","Freelance",1200.00,"SGD","Bank Transfer","Consulting"),
    ("2025-03-31","Expense","Others","Gifts",80.00,"SGD","Cash","Birthday gift"),
]

for ri, (date_str, tx_type, cat, subcat, amt, cur, payment, notes) in enumerate(sample_transactions, 6):
    ws_tx.cell(ri, 1, datetime.datetime.strptime(date_str, "%Y-%m-%d").date())
    ws_tx.cell(ri, 1).number_format = "DD-MMM-YYYY"
    ws_tx.cell(ri, 2, tx_type)
    ws_tx.cell(ri, 3, cat)
    ws_tx.cell(ri, 4, subcat)
    ws_tx.cell(ri, 5, amt)
    ws_tx.cell(ri, 5).number_format = '#,##0.00'
    ws_tx.cell(ri, 6, cur)
    # FX formula
    ws_tx.cell(ri, 7, f'=IF(F{ri}="SGD",1,IF(F{ri}="RMB",\'Exchange Rates\'!$B$10,1))')
    ws_tx.cell(ri, 7).number_format = '0.000'
    # SGD amount
    ws_tx.cell(ri, 8, f'=IFERROR(E{ri}*G{ri},0)')
    ws_tx.cell(ri, 8).number_format = '#,##0.00'
    ws_tx.cell(ri, 9, payment if payment else "")
    ws_tx.cell(ri, 10, notes)
    ws_tx.cell(ri, 11, f'=IFERROR(TEXT(A{ri},"MMM-YYYY"),"")')

    for c in range(1, 12):
        ws_tx.cell(ri, c).alignment = align("left" if c in [3,4,9,10] else "center", "center")
        ws_tx.cell(ri, c).font = font(size=10)
        ws_tx.cell(ri, c).border = border_bottom()
        if ri % 2 == 0:
            ws_tx.cell(ri, c).fill = fill(C_LGRAY)

# Formulas for empty rows 36-2000
for ri in range(len(sample_transactions)+6, 2001):
    ws_tx.cell(ri, 7, f'=IF(F{ri}="","",IF(F{ri}="SGD",1,IF(F{ri}="RMB",\'Exchange Rates\'!$B$10,1)))')
    ws_tx.cell(ri, 7).number_format = '0.000'
    ws_tx.cell(ri, 8, f'=IFERROR(IF(E{ri}="","",E{ri}*G{ri}),"")')
    ws_tx.cell(ri, 8).number_format = '#,##0.00'
    ws_tx.cell(ri, 11, f'=IFERROR(IF(A{ri}="","",TEXT(A{ri},"MMM-YYYY")),"")')

# Data Validations
# Type
dv_type = DataValidation(type="list", formula1='"Income,Expense"', allow_blank=True)
dv_type.sqref = "B6:B2000"
ws_tx.add_data_validation(dv_type)

# Category (from Categories sheet)
dv_cat = DataValidation(type="list",
    formula1="=Categories!$F$5:$F$" + str(4+len(unique_cats)), allow_blank=True)
dv_cat.sqref = "C6:C2000"
ws_tx.add_data_validation(dv_cat)

# Currency
dv_cur = DataValidation(type="list", formula1='"SGD,RMB"', allow_blank=True)
dv_cur.sqref = "F6:F2000"
ws_tx.add_data_validation(dv_cur)

# Payment
dv_pay = DataValidation(type="list",
    formula1='"Cash,Credit Card,Debit Card,PayNow/PayLah,WeChat Pay,Alipay,Others"',
    allow_blank=True)
dv_pay.sqref = "I6:I2000"
ws_tx.add_data_validation(dv_pay)

# Conditional formatting – colour type column
red_rule = CellIsRule(operator="equal", formula=['"Expense"'],
                       fill=fill(C_LIGHTRED), font=Font(color=C_RED, name="Arial", size=10))
grn_rule = CellIsRule(operator="equal", formula=['"Income"'],
                       fill=fill(C_LIGHTGRN), font=Font(color=C_GREEN, name="Arial", size=10))
ws_tx.conditional_formatting.add("B6:B2000", red_rule)
ws_tx.conditional_formatting.add("B6:B2000", grn_rule)

set_col_widths(ws_tx, {"A":14,"B":10,"C":14,"D":18,"E":12,"F":9,"G":9,"H":13,"I":16,"J":28,"K":12})

# ═════════════════════════════════════════════════════════════════════════════
# SHEET 4 – BUDGET PLAN
# ═════════════════════════════════════════════════════════════════════════════
ws_bud = wb.create_sheet("Budget Plan")
ws_bud.sheet_view.showGridLines = False
ws_bud.sheet_properties.tabColor = C_GREEN

ws_bud.merge_cells("A1:G1")
ws_bud["A1"] = "🎯  MONTHLY BUDGET PLAN"
ws_bud["A1"].font = font(bold=True, size=16, color=C_WHITE)
ws_bud["A1"].fill = fill(C_GREEN)
ws_bud["A1"].alignment = align("left","center")
ws_bud.row_dimensions[1].height = 36

ws_bud["A2"] = "Set monthly budget limits per category. The tracker will alert you when you exceed them."
ws_bud["A2"].font = font(italic=True, size=10, color=C_DGRAY)
ws_bud.merge_cells("A2:G2")

# Month selector
ws_bud["A3"] = "Analysis Month:"
ws_bud["A3"].font = font(bold=True, size=10, color=C_HEADER)
ws_bud["B3"] = "Jan-2025"
ws_bud["B3"].font = font(bold=True, size=11, color=C_ACCENT1)
ws_bud["B3"].fill = fill(C_LGRAY)
ws_bud["B3"].border = border_thin()
ws_bud["C3"] = "← Type month in MMM-YYYY format"
ws_bud["C3"].font = font(italic=True, size=9, color=C_DGRAY)

bud_headers = ["Category","Monthly Budget (SGD)","Actual Spent (SGD)","Remaining (SGD)","% Used","Status","Recommended"]
for ci, h in enumerate(bud_headers, 1):
    style_header_cell(ws_bud.cell(5, ci), h, bg=C_GREEN)

expense_cats = ["Food","Transport","Subscription","Shopping","Clothes","Investment","Others"]
default_budgets = {"Food":600,"Transport":200,"Subscription":50,"Shopping":300,"Clothes":150,"Investment":800,"Others":200}

for ri, cat in enumerate(expense_cats, 6):
    bud = default_budgets.get(cat, 200)
    ws_bud.cell(ri, 1, cat).font = font(bold=True, size=10)
    ws_bud.cell(ri, 2, bud)
    ws_bud.cell(ri, 2).number_format = '#,##0.00'
    ws_bud.cell(ri, 2).font = font(size=10, color="0000FF")  # Blue = user input
    # Actual spent formula
    ws_bud.cell(ri, 3, f'=SUMPRODUCT((Transactions!$B$6:$B$2000="Expense")*(Transactions!$C$6:$C$2000=A{ri})*(Transactions!$K$6:$K$2000=$B$3)*Transactions!$H$6:$H$2000)')
    ws_bud.cell(ri, 3).number_format = '#,##0.00'
    # Remaining
    ws_bud.cell(ri, 4, f'=B{ri}-C{ri}')
    ws_bud.cell(ri, 4).number_format = '#,##0.00'
    # % used
    ws_bud.cell(ri, 5, f'=IFERROR(C{ri}/B{ri},0)')
    ws_bud.cell(ri, 5).number_format = '0.0%'
    # Status
    ws_bud.cell(ri, 6, f'=IF(C{ri}>B{ri},"⚠ OVER BUDGET",IF(C{ri}>B{ri}*0.85,"⚡ Near Limit","✓ On Track"))')
    # Recommended
    ws_bud.cell(ri, 7, f'=IF(C{ri}>B{ri},C{ri}*1.1,B{ri})')
    ws_bud.cell(ri, 7).number_format = '#,##0.00'
    ws_bud.cell(ri, 7).font = font(size=10, color=C_DGRAY, italic=True)

    for c in range(1, 8):
        ws_bud.cell(ri, c).alignment = align("center" if c > 1 else "left", "center")
        ws_bud.cell(ri, c).border = border_thin()
        if ri % 2 == 0:
            ws_bud.cell(ri, c).fill = fill(C_LGRAY)

# Totals row
tr = 6 + len(expense_cats)
ws_bud.cell(tr, 1, "TOTAL").font = font(bold=True, size=11, color=C_WHITE)
ws_bud.cell(tr, 1).fill = fill(C_HEADER)
for c in [2,3,4]:
    ws_bud.cell(tr, c, f'=SUM({get_column_letter(c)}6:{get_column_letter(c)}{tr-1})')
    ws_bud.cell(tr, c).number_format = '#,##0.00'
    ws_bud.cell(tr, c).font = font(bold=True, size=11, color=C_WHITE)
    ws_bud.cell(tr, c).fill = fill(C_HEADER)
    ws_bud.cell(tr, c).alignment = align("center","center")

# CF for status col
over_rule = CellIsRule(operator="equal", formula=['"⚠ OVER BUDGET"'],
    fill=fill(C_LIGHTRED), font=Font(color=C_RED, bold=True, name="Arial", size=10))
near_rule = CellIsRule(operator="equal", formula=['"⚡ Near Limit"'],
    fill=fill(C_LIGHTAMB), font=Font(color="B45309", bold=True, name="Arial", size=10))
ok_rule   = CellIsRule(operator="equal", formula=['"✓ On Track"'],
    fill=fill(C_LIGHTGRN), font=Font(color=C_GREEN, bold=True, name="Arial", size=10))
ws_bud.conditional_formatting.add("F6:F13", over_rule)
ws_bud.conditional_formatting.add("F6:F13", near_rule)
ws_bud.conditional_formatting.add("F6:F13", ok_rule)

# % used colour scale
ws_bud.conditional_formatting.add("E6:E13",
    ColorScaleRule(start_type="num", start_value=0, start_color="D8F3DC",
                   mid_type="num", mid_value=0.85, mid_color="FFF3CD",
                   end_type="num", end_value=1, end_color="FFE5E5"))

set_col_widths(ws_bud, {"A":16,"B":20,"C":20,"D":18,"E":12,"F":18,"G":22})

# ═════════════════════════════════════════════════════════════════════════════
# SHEET 5 – MONTHLY SUMMARY
# ═════════════════════════════════════════════════════════════════════════════
ws_mon = wb.create_sheet("Monthly Summary")
ws_mon.sheet_view.showGridLines = False
ws_mon.sheet_properties.tabColor = C_AMBER

ws_mon.merge_cells("A1:H1")
ws_mon["A1"] = "📅  MONTHLY SUMMARY"
ws_mon["A1"].font = font(bold=True, size=16, color=C_WHITE)
ws_mon["A1"].fill = fill(C_HEADER)
ws_mon["A1"].alignment = align("left","center")
ws_mon.row_dimensions[1].height = 36

months = ["Jan-2025","Feb-2025","Mar-2025","Apr-2025","May-2025","Jun-2025",
          "Jul-2025","Aug-2025","Sep-2025","Oct-2025","Nov-2025","Dec-2025"]

mon_headers = ["Month","Total Income","Total Expenses","Net Savings","Savings Rate %",
               "Biggest Category","Top Category Spend","vs Prior Month"]
for ci, h in enumerate(mon_headers, 1):
    style_header_cell(ws_mon.cell(3, ci), h, bg=C_HEADER)

for ri, month in enumerate(months, 4):
    ws_mon.cell(ri, 1, month).font = font(bold=True, size=10)
    ws_mon.cell(ri, 1).fill = fill(C_LGRAY if ri%2==0 else C_WHITE)
    # Income
    ws_mon.cell(ri, 2, f'=SUMPRODUCT((Transactions!$B$6:$B$2000="Income")*(Transactions!$K$6:$K$2000=A{ri})*Transactions!$H$6:$H$2000)')
    ws_mon.cell(ri, 2).number_format = '#,##0.00'
    # Expenses
    ws_mon.cell(ri, 3, f'=SUMPRODUCT((Transactions!$B$6:$B$2000="Expense")*(Transactions!$K$6:$K$2000=A{ri})*Transactions!$H$6:$H$2000)')
    ws_mon.cell(ri, 3).number_format = '#,##0.00'
    # Net savings
    ws_mon.cell(ri, 4, f'=B{ri}-C{ri}')
    ws_mon.cell(ri, 4).number_format = '#,##0.00'
    # Savings rate
    ws_mon.cell(ri, 5, f'=IFERROR(D{ri}/B{ri},0)')
    ws_mon.cell(ri, 5).number_format = '0.0%'
    # Biggest cat – use LARGE/INDEX approach simplified
    ws_mon.cell(ri, 6, f'=IFERROR(INDEX(Categories!$F$5:$F${4+len(unique_cats)},MATCH(MAXIFS(Transactions!$H$6:$H$2000,Transactions!$K$6:$K$2000,A{ri},Transactions!$B$6:$B$2000,"Expense",Transactions!$C$6:$C$2000,Categories!$F$5:$F${4+len(unique_cats)}),IFERROR(SUMPRODUCT((Transactions!$K$6:$K$2000=A{ri})*(Transactions!$B$6:$B$2000="Expense")*(Transactions!$C$6:$C$2000=Categories!$F$5:$F${4+len(unique_cats)})*Transactions!$H$6:$H$2000),0),0)),"—")')
    ws_mon.cell(ri, 7, f'=IFERROR(MAXIFS(Transactions!$H$6:$H$2000,Transactions!$K$6:$K$2000,A{ri},Transactions!$B$6:$B$2000,"Expense"),0)')
    ws_mon.cell(ri, 7).number_format = '#,##0.00'
    # vs prior month
    if ri > 4:
        ws_mon.cell(ri, 8, f'=IFERROR(C{ri}-C{ri-1},0)')
        ws_mon.cell(ri, 8).number_format = '+#,##0.00;-#,##0.00;-'
    else:
        ws_mon.cell(ri, 8, "—")

    for c in range(1, 9):
        ws_mon.cell(ri, c).alignment = align("center" if c>1 else "left","center")
        ws_mon.cell(ri, c).font = font(size=10)
        ws_mon.cell(ri, c).border = border_thin()

# CF savings rate
ws_mon.conditional_formatting.add("E4:E15",
    ColorScaleRule(start_type="percentile", start_value=0, start_color="FFE5E5",
                   mid_type="percentile", mid_value=50, mid_color="FFF3CD",
                   end_type="percentile", end_value=100, end_color="D8F3DC"))

set_col_widths(ws_mon, {"A":12,"B":16,"C":16,"D":14,"E":14,"F":20,"G":18,"H":16})

# ═════════════════════════════════════════════════════════════════════════════
# SHEET 6 – WEEKLY SUMMARY
# ═════════════════════════════════════════════════════════════════════════════
ws_wk = wb.create_sheet("Weekly Summary")
ws_wk.sheet_view.showGridLines = False
ws_wk.sheet_properties.tabColor = "E9C46A"

ws_wk.merge_cells("A1:G1")
ws_wk["A1"] = "📆  WEEKLY SUMMARY"
ws_wk["A1"].font = font(bold=True, size=16, color=C_WHITE)
ws_wk["A1"].fill = fill(C_HEADER)
ws_wk["A1"].alignment = align("left","center")
ws_wk.row_dimensions[1].height = 36

ws_wk["A2"] = "Auto-generated weekly view. Weeks run Mon–Sun. Update the start dates below for your needs."
ws_wk["A2"].font = font(italic=True, size=10, color=C_DGRAY)
ws_wk.merge_cells("A2:G2")

wk_headers = ["Week","Week Start","Week End","Income (SGD)","Expenses (SGD)","Savings","vs Prev Week"]
for ci, h in enumerate(wk_headers, 1):
    style_header_cell(ws_wk.cell(4, ci), h, bg=C_HEADER)

# Seed start date – Jan 1 2025 (Wednesday, adjust to Mon Jan 6 for week 1)
week_start = datetime.date(2025, 1, 6)
for ri in range(5, 31):  # 26 weeks
    wk_num = ri - 4
    ws_wk.cell(ri, 1, f"Week {wk_num}").font = font(bold=True, size=10)
    ws_wk.cell(ri, 2, week_start)
    ws_wk.cell(ri, 2).number_format = "DD-MMM-YYYY"
    ws_wk.cell(ri, 3, week_start + datetime.timedelta(days=6))
    ws_wk.cell(ri, 3).number_format = "DD-MMM-YYYY"
    # Income in week
    ws_wk.cell(ri, 4, f'=SUMPRODUCT((Transactions!$B$6:$B$2000="Income")*(Transactions!$A$6:$A$2000>=B{ri})*(Transactions!$A$6:$A$2000<=C{ri})*Transactions!$H$6:$H$2000)')
    ws_wk.cell(ri, 4).number_format = '#,##0.00'
    # Expenses
    ws_wk.cell(ri, 5, f'=SUMPRODUCT((Transactions!$B$6:$B$2000="Expense")*(Transactions!$A$6:$A$2000>=B{ri})*(Transactions!$A$6:$A$2000<=C{ri})*Transactions!$H$6:$H$2000)')
    ws_wk.cell(ri, 5).number_format = '#,##0.00'
    # Savings
    ws_wk.cell(ri, 6, f'=D{ri}-E{ri}')
    ws_wk.cell(ri, 6).number_format = '#,##0.00'
    # vs prev week
    if ri > 5:
        ws_wk.cell(ri, 7, f'=E{ri}-E{ri-1}')
        ws_wk.cell(ri, 7).number_format = '+#,##0.00;-#,##0.00;-'
    for c in range(1, 8):
        ws_wk.cell(ri, c).alignment = align("center" if c>1 else "left","center")
        ws_wk.cell(ri, c).font = font(size=10)
        ws_wk.cell(ri, c).border = border_thin()
        if ri % 2 == 0:
            ws_wk.cell(ri, c).fill = fill(C_LGRAY)
    week_start += datetime.timedelta(weeks=1)

# CF for col7 vs prev week
pos_rule = FormulaRule(formula=["G5>0"], fill=fill(C_LIGHTRED))
neg_rule = FormulaRule(formula=["G5<0"], fill=fill(C_LIGHTGRN))
ws_wk.conditional_formatting.add("G5:G30", pos_rule)
ws_wk.conditional_formatting.add("G5:G30", neg_rule)

set_col_widths(ws_wk, {"A":10,"B":14,"C":14,"D":16,"E":16,"F":14,"G":14})

# ═════════════════════════════════════════════════════════════════════════════
# SHEET 7 – FORECASTING
# ═════════════════════════════════════════════════════════════════════════════
ws_fc = wb.create_sheet("Forecasting")
ws_fc.sheet_view.showGridLines = False
ws_fc.sheet_properties.tabColor = "6B48FF"

ws_fc.merge_cells("A1:G1")
ws_fc["A1"] = "🔮  SPENDING FORECAST"
ws_fc["A1"].font = font(bold=True, size=16, color=C_WHITE)
ws_fc["A1"].fill = fill(C_HEADER)
ws_fc["A1"].alignment = align("left","center")
ws_fc.row_dimensions[1].height = 36

ws_fc["A2"] = "3-month rolling average used to forecast next month. Green = savings improving. Red = overspending trend."
ws_fc["A2"].font = font(italic=True, size=10, color=C_DGRAY)
ws_fc.merge_cells("A2:G2")

fc_headers = ["Month","Actual Income","Actual Expenses","Actual Savings","Savings Rate",
              "3M Avg Expenses","Projected Savings"]
for ci, h in enumerate(fc_headers, 1):
    style_header_cell(ws_fc.cell(4, ci), h, bg=C_HEADER)

months_fc = months + ["Apr-2025","May-2025","Jun-2025"]  # + 3 forecast months

for ri, month in enumerate(months_fc, 5):
    is_forecast = ri >= 17  # after 12 months of data
    bg = "EDE9FE" if is_forecast else (C_LGRAY if ri%2==0 else C_WHITE)
    ws_fc.cell(ri, 1, month).font = font(bold=True, size=10,
                                          color="6B48FF" if is_forecast else C_TEXT)
    ws_fc.cell(ri, 1).fill = fill(bg)
    if is_forecast:
        ws_fc.cell(ri, 1).value = month + " (Forecast)"

    if not is_forecast:
        ws_fc.cell(ri, 2, f'=SUMPRODUCT((Transactions!$B$6:$B$2000="Income")*(Transactions!$K$6:$K$2000="{month}")*Transactions!$H$6:$H$2000)')
        ws_fc.cell(ri, 3, f'=SUMPRODUCT((Transactions!$B$6:$B$2000="Expense")*(Transactions!$K$6:$K$2000="{month}")*Transactions!$H$6:$H$2000)')
        ws_fc.cell(ri, 4, f'=B{ri}-C{ri}')
        ws_fc.cell(ri, 5, f'=IFERROR(D{ri}/B{ri},0)')
        ws_fc.cell(ri, 5).number_format = '0.0%'
    else:
        # Forecast income = avg of last 3 months income
        ws_fc.cell(ri, 2, f'=IFERROR(AVERAGE(B{ri-3}:B{ri-1}),0)')
        # Forecast expenses = 3m rolling avg
        ws_fc.cell(ri, 3, f'=IFERROR(AVERAGE(C{ri-3}:C{ri-1}),0)')
        ws_fc.cell(ri, 4, f'=B{ri}-C{ri}')
        ws_fc.cell(ri, 5, f'=IFERROR(D{ri}/B{ri},0)')
        ws_fc.cell(ri, 5).number_format = '0.0%'

    if ri >= 8:
        ws_fc.cell(ri, 6, f'=IFERROR(AVERAGE(C{ri-3}:C{ri-1}),C{ri})')
        ws_fc.cell(ri, 6).number_format = '#,##0.00'
    else:
        ws_fc.cell(ri, 6, f'=C{ri}')
        ws_fc.cell(ri, 6).number_format = '#,##0.00'

    ws_fc.cell(ri, 7, f'=IFERROR(B{ri}-F{ri},0)')
    ws_fc.cell(ri, 7).number_format = '#,##0.00'

    for c in [2,3,4,6,7]:
        ws_fc.cell(ri, c).number_format = '#,##0.00'
    for c in range(1, 8):
        ws_fc.cell(ri, c).alignment = align("center" if c>1 else "left","center")
        ws_fc.cell(ri, c).font = font(size=10)
        ws_fc.cell(ri, c).border = border_thin()
        ws_fc.cell(ri, c).fill = fill(bg)

# CF savings
ws_fc.conditional_formatting.add("D5:D19",
    ColorScaleRule(start_type="percentile", start_value=0, start_color="FFE5E5",
                   mid_type="percentile", mid_value=50, mid_color="FFFFFF",
                   end_type="percentile", end_value=100, end_color="D8F3DC"))

# Summary box
ws_fc["A21"] = "📊  Forecast Summary"
ws_fc["A21"].font = font(bold=True, size=13, color=C_HEADER)
ws_fc.merge_cells("A21:G21")

labels_fc = [
    ("A22","Avg Monthly Income (last 3 months):", "=IFERROR(AVERAGE(B14:B16),0)"),
    ("A23","Avg Monthly Expenses (last 3 months):","=IFERROR(AVERAGE(C14:C16),0)"),
    ("A24","Projected Next Month Savings:",         "=IFERROR(B22-B23,0)"),
    ("A25","Projected Savings Rate:",               "=IFERROR(B24/B22,0)"),
]
for addr, lbl, formula in labels_fc:
    r = int(addr[1:])
    ws_fc.cell(r, 1, lbl).font = font(size=10, color=C_DGRAY)
    ws_fc.cell(r, 2, formula).font = font(bold=True, size=11, color=C_ACCENT1)
    ws_fc.cell(r, 2).number_format = '0.0%' if r==25 else '#,##0.00'
    ws_fc.cell(r, 2).alignment = align("center","center")

set_col_widths(ws_fc, {"A":22,"B":16,"C":18,"D":16,"E":13,"F":18,"G":18})

# ═════════════════════════════════════════════════════════════════════════════
# SHEET 8 – DASHBOARD
# ═════════════════════════════════════════════════════════════════════════════
ws_db = wb.create_sheet("Dashboard")
ws_db.sheet_view.showGridLines = False
ws_db.sheet_properties.tabColor = C_ACCENT1

# Title banner
ws_db.merge_cells("A1:N1")
ws_db["A1"] = "💰  PERSONAL FINANCE DASHBOARD"
ws_db["A1"].font = font(bold=True, size=20, color=C_WHITE)
ws_db["A1"].fill = fill(C_HEADER)
ws_db["A1"].alignment = align("center","center")
ws_db.row_dimensions[1].height = 44

# Subtitle
ws_db.merge_cells("A2:N2")
ws_db["A2"] = "Your complete financial overview — income, expenses, savings & trends at a glance"
ws_db["A2"].font = font(italic=True, size=11, color=C_DGRAY)
ws_db["A2"].fill = fill(C_BG)
ws_db["A2"].alignment = align("center","center")
ws_db.row_dimensions[2].height = 24

# Month filter
ws_db.merge_cells("A3:C3")
ws_db["A3"] = "📅  Selected Month:"
ws_db["A3"].font = font(bold=True, size=10, color=C_DGRAY)
ws_db["A3"].fill = fill(C_BG)
ws_db["D3"] = "Jan-2025"
ws_db["D3"].font = font(bold=True, size=12, color=C_ACCENT1)
ws_db["D3"].fill = fill(C_LGRAY)
ws_db["D3"].border = border_thin()
ws_db["E3"] = "← Change month here"
ws_db["E3"].font = font(italic=True, size=9, color=C_DGRAY)
ws_db["E3"].fill = fill(C_BG)
ws_db.row_dimensions[3].height = 24

# bg all
for row in ws_db.iter_rows(min_row=1, max_row=80, min_col=1, max_col=16):
    for cell in row:
        if cell.fill.fgColor.rgb == "00000000":
            cell.fill = fill(C_BG)

# ── KPI CARDS (row 5-7) ───────────────────────────────────────────────────────
ws_db.row_dimensions[4].height = 12

kpi_data = [
    ("A",  "TOTAL INCOME",    f'=SUMPRODUCT((Transactions!$B$6:$B$2000="Income")*(Transactions!$K$6:$K$2000=$D$3)*Transactions!$H$6:$H$2000)', C_HEADER),
    ("E",  "TOTAL EXPENSES",  f'=SUMPRODUCT((Transactions!$B$6:$B$2000="Expense")*(Transactions!$K$6:$K$2000=$D$3)*Transactions!$H$6:$H$2000)', "C1121F"),
    ("I",  "NET SAVINGS",     "=A6-E6", "2D6A4F"),
    ("M",  "SAVINGS RATE",    "=IFERROR(I6/A6,0)", C_ACCENT1),
]

for col_letter, label, formula, color in kpi_data:
    ci = column_index_from_string(col_letter)
    for r in [5,6,7]:
        for c in range(ci, ci+3):
            ws_db.cell(r, c).fill = fill(color)
    ws_db.merge_cells(start_row=5, start_column=ci, end_row=5, end_column=ci+2)
    ws_db.merge_cells(start_row=6, start_column=ci, end_row=6, end_column=ci+2)
    ws_db.merge_cells(start_row=7, start_column=ci, end_row=7, end_column=ci+2)

    lbl_cell = ws_db.cell(5, ci, label)
    lbl_cell.font = font(size=9, color="AABDD8", bold=False)
    lbl_cell.alignment = align("left","center")

    val_cell = ws_db.cell(6, ci, formula)
    val_cell.font = font(bold=True, size=20, color=C_WHITE)
    val_cell.alignment = align("left","center")
    val_cell.number_format = '0.0%' if label == "SAVINGS RATE" else '#,##0.00'

    ws_db.row_dimensions[5].height = 18
    ws_db.row_dimensions[6].height = 36
    ws_db.row_dimensions[7].height = 8

# ── CATEGORY BREAKDOWN TABLE (row 9–18, cols A–D) ────────────────────────────
ws_db.row_dimensions[8].height = 14
style_title(ws_db, 9, 1, "📊  Category Breakdown", sz=12, merge_to=4)
ws_db.row_dimensions[9].height = 26

cat_tbl_headers = ["Category","Budget","Actual","% Budget"]
for ci, h in enumerate(cat_tbl_headers, 1):
    style_header_cell(ws_db.cell(10, ci), h, bg=C_ACCENT1, sz=9)

for ri, cat in enumerate(expense_cats, 11):
    row_offset = ri - 11
    ws_db.cell(ri, 1, cat).font = font(bold=True, size=10)
    ws_db.cell(ri, 1).fill = fill(C_LGRAY if row_offset%2==0 else C_WHITE)
    ws_db.cell(ri, 2, f'=IFERROR(VLOOKUP(A{ri},\'Budget Plan\'!$A$6:$B$12,2,FALSE),0)')
    ws_db.cell(ri, 2).number_format = '#,##0'
    ws_db.cell(ri, 3, f'=SUMPRODUCT((Transactions!$B$6:$B$2000="Expense")*(Transactions!$C$6:$C$2000=A{ri})*(Transactions!$K$6:$K$2000=$D$3)*Transactions!$H$6:$H$2000)')
    ws_db.cell(ri, 3).number_format = '#,##0.00'
    ws_db.cell(ri, 4, f'=IFERROR(C{ri}/B{ri},0)')
    ws_db.cell(ri, 4).number_format = '0%'
    for c in range(1,5):
        ws_db.cell(ri, c).border = border_bottom()
        ws_db.cell(ri, c).alignment = align("center" if c>1 else "left","center")
        ws_db.cell(ri, c).font = font(size=10)
        ws_db.cell(ri, c).fill = fill(C_LGRAY if row_offset%2==0 else C_WHITE)

ws_db.conditional_formatting.add("D11:D17",
    ColorScaleRule(start_type="num", start_value=0, start_color="D8F3DC",
                   mid_type="num", mid_value=0.75, mid_color="FFF3CD",
                   end_type="num", end_value=1, end_color="FFE5E5"))

# ── ALERTS PANEL (row 9–18, cols F–H) ────────────────────────────────────────
style_title(ws_db, 9, 6, "⚠  Smart Alerts", sz=12, merge_to=9)
alert_items = [
    (f'=IF(SUMPRODUCT((Transactions!$B$6:$B$2000="Expense")*(Transactions!$K$6:$K$2000=$D$3)*Transactions!$H$6:$H$2000)>SUMPRODUCT((Transactions!$B$6:$B$2000="Income")*(Transactions!$K$6:$K$2000=$D$3)*Transactions!$H$6:$H$2000),"🔴 OVERSPENDING THIS MONTH","🟢 Within budget this month")',),
    (f'=IF(SUMPRODUCT((Transactions!$B$6:$B$2000="Income")*(Transactions!$K$6:$K$2000=$D$3)*Transactions!$H$6:$H$2000)=0,"⚠ No income logged this month","✅ Income logged for month")',),
    (f'="📦 Most spent category: "&IFERROR(INDEX({"{"}{",".join([chr(34)+c+chr(34) for c in expense_cats])}{"}"},MATCH(MAX(SUMPRODUCT((Transactions!$B$6:$B$2000=""&"Expense"&"")*(Transactions!$C$6:$C$2000={chr(34)+expense_cats[0]+chr(34)})*(Transactions!$K$6:$K$2000=$D$3)*Transactions!$H$6:$H$2000)),{{0}},0)),"—")',),
]

for ri, (formula,) in enumerate(alert_items, 11):
    if ri == 13:
        # Simpler text for most spent category
        ws_db.cell(ri, 6, f'="Most spent: "&IFERROR(INDEX({{"Food","Transport","Subscription","Shopping","Clothes","Investment","Others"}},MATCH(LARGE(MMULT((Transactions!$C$6:$C$2000={{"Food","Transport","Subscription","Shopping","Clothes","Investment","Others"}})*((Transactions!$K$6:$K$2000=$D$3)*(Transactions!$B$6:$B$2000="Expense")),Transactions!$H$6:$H$2000),1),MMULT((Transactions!$C$6:$C$2000={{"Food","Transport","Subscription","Shopping","Clothes","Investment","Others"}})*((Transactions!$K$6:$K$2000=$D$3)*(Transactions!$B$6:$B$2000="Expense")),Transactions!$H$6:$H$2000),0)),"—")')
    else:
        ws_db.cell(ri, 6, formula)
    ws_db.cell(ri, 6).font = font(size=10)
    ws_db.merge_cells(start_row=ri, start_column=6, end_row=ri, end_column=9)
    ws_db.cell(ri, 6).alignment = align("left","center")
    ws_db.cell(ri, 6).fill = fill(C_LGRAY if ri%2==0 else C_WHITE)
    ws_db.cell(ri, 6).border = border_bottom()

# Savings target
ws_db.cell(14, 6, "🎯  Savings Target (20% of income):")
ws_db.cell(14, 6).font = font(bold=True, size=10, color=C_HEADER)
ws_db.merge_cells("F14:I14")
ws_db.cell(15, 6, "=IFERROR(A6*0.2,0)")
ws_db.cell(15, 6).number_format = '#,##0.00'
ws_db.cell(15, 6).font = font(bold=True, size=14, color=C_GREEN)
ws_db.merge_cells("F15:G15")
ws_db.cell(15, 8, '=IF(I6>=F15,"✅ TARGET MET!","⚠ "&TEXT(F15-I6,"#,##0.00")&" short of target")')
ws_db.cell(15, 8).font = font(bold=True, size=10)
ws_db.merge_cells("H15:I15")

# ── MONTHLY TREND TABLE (row 20–33, cols A–G) ────────────────────────────────
ws_db.row_dimensions[19].height = 14
style_title(ws_db, 20, 1, "📈  12-Month Trend", sz=12, merge_to=7)
ws_db.row_dimensions[20].height = 26
trend_headers = ["Month","Income","Expenses","Savings","Rate%","vs Prev Exp","vs Prev Sav"]
for ci, h in enumerate(trend_headers, 1):
    style_header_cell(ws_db.cell(21, ci), h, bg=C_HEADER, sz=9)

for ri, month in enumerate(months, 22):
    row_offset = ri - 22
    ws_db.cell(ri, 1, month).font = font(bold=True, size=9)
    ws_db.cell(ri, 2, f'=\'Monthly Summary\'!B{row_offset+4}')
    ws_db.cell(ri, 2).number_format = '#,##0'
    ws_db.cell(ri, 3, f'=\'Monthly Summary\'!C{row_offset+4}')
    ws_db.cell(ri, 3).number_format = '#,##0'
    ws_db.cell(ri, 4, f'=\'Monthly Summary\'!D{row_offset+4}')
    ws_db.cell(ri, 4).number_format = '#,##0'
    ws_db.cell(ri, 5, f'=\'Monthly Summary\'!E{row_offset+4}')
    ws_db.cell(ri, 5).number_format = '0%'
    if ri > 22:
        ws_db.cell(ri, 6, f'=C{ri}-C{ri-1}')
        ws_db.cell(ri, 6).number_format = '+#,##0;-#,##0;-'
        ws_db.cell(ri, 7, f'=D{ri}-D{ri-1}')
        ws_db.cell(ri, 7).number_format = '+#,##0;-#,##0;-'
    for c in range(1,8):
        ws_db.cell(ri, c).alignment = align("center" if c>1 else "left","center")
        ws_db.cell(ri, c).font = font(size=9)
        ws_db.cell(ri, c).border = border_bottom()
        ws_db.cell(ri, c).fill = fill(C_LGRAY if row_offset%2==0 else C_WHITE)

ws_db.conditional_formatting.add("F23:F33",
    ColorScaleRule(start_type="percentile", start_value=0, start_color="D8F3DC",
                   mid_type="percentile", mid_value=50, mid_color="FFFFFF",
                   end_type="percentile", end_value=100, end_color="FFE5E5"))
ws_db.conditional_formatting.add("G23:G33",
    ColorScaleRule(start_type="percentile", start_value=0, start_color="FFE5E5",
                   mid_type="percentile", mid_value=50, mid_color="FFFFFF",
                   end_type="percentile", end_value=100, end_color="D8F3DC"))

# ── CHARTS ────────────────────────────────────────────────────────────────────

# 1. Bar chart: Income vs Expenses by month
bar = BarChart()
bar.type = "col"
bar.title = "Monthly Income vs Expenses (SGD)"
bar.style = 10
bar.y_axis.title = "SGD"
bar.x_axis.title = "Month"
bar.grouping = "clustered"
bar.shape = 4
bar.width = 18
bar.height = 12

cats_ref = Reference(ws_db, min_col=1, min_row=22, max_row=33)
data_inc = Reference(ws_db, min_col=2, min_row=21, max_row=33)
data_exp = Reference(ws_db, min_col=3, min_row=21, max_row=33)
bar.add_data(data_inc, titles_from_data=True)
bar.add_data(data_exp, titles_from_data=True)
bar.set_categories(cats_ref)
bar.series[0].graphicalProperties.solidFill = "2E86AB"
bar.series[1].graphicalProperties.solidFill = "C1121F"
ws_db.add_chart(bar, "I20")

# 2. Line chart: Savings trend
line = LineChart()
line.title = "Monthly Savings Trend"
line.style = 10
line.y_axis.title = "SGD"
line.x_axis.title = "Month"
line.width = 18
line.height = 12

data_sav = Reference(ws_db, min_col=4, min_row=21, max_row=33)
line.add_data(data_sav, titles_from_data=True)
line.set_categories(cats_ref)
line.series[0].graphicalProperties.line.solidFill = "2D6A4F"
line.series[0].graphicalProperties.line.width = 20000
ws_db.add_chart(line, "I36")

# 3. Pie chart: Category breakdown
# Build a small helper area for the pie
ws_db.cell(50, 1, "Category").font = font(bold=True, size=9)
ws_db.cell(50, 2, "Spend").font = font(bold=True, size=9)
for pi, cat in enumerate(expense_cats, 51):
    ws_db.cell(pi, 1, cat).font = font(size=9)
    ws_db.cell(pi, 2, f'=SUMPRODUCT((Transactions!$B$6:$B$2000="Expense")*(Transactions!$C$6:$C$2000="{cat}")*(Transactions!$K$6:$K$2000=$D$3)*Transactions!$H$6:$H$2000)')
    ws_db.cell(pi, 2).number_format = '#,##0.00'

pie = PieChart()
pie.title = "Expense Category Breakdown"
pie.style = 10
pie.width = 16
pie.height = 14
pie_data  = Reference(ws_db, min_col=2, min_row=50, max_row=57)
pie_cats  = Reference(ws_db, min_col=1, min_row=51, max_row=57)
pie.add_data(pie_data, titles_from_data=True)
pie.set_categories(pie_cats)
pie.dataLabels = None
ws_db.add_chart(pie, "A36")

# column widths for Dashboard
set_col_widths(ws_db, {
    "A":14,"B":11,"C":12,"D":11,"E":9,"F":10,"G":10,
    "H":2,"I":13,"J":13,"K":13,"L":13,"M":13,"N":2
})
for r in range(1, 60):
    ws_db.row_dimensions[r].height = ws_db.row_dimensions[r].height or 18

# ═════════════════════════════════════════════════════════════════════════════
# REORDER SHEETS
# ═════════════════════════════════════════════════════════════════════════════
sheet_order = ["Dashboard","Transactions","Budget Plan","Monthly Summary",
               "Weekly Summary","Forecasting","Exchange Rates","Categories"]
for idx, name in enumerate(sheet_order):
    wb.move_sheet(name, offset=idx - wb.sheetnames.index(name))

# Set Dashboard as active
wb.active = wb["Dashboard"]

# ── Final global row heights ──────────────────────────────────────────────────
for ws in wb.worksheets:
    for r in range(1, 5):
        if ws.row_dimensions[r].height is None or ws.row_dimensions[r].height < 16:
            ws.row_dimensions[r].height = 18

OUT = "/home/claude/PersonalFinanceTracker.xlsx"
wb.save(OUT)
print("Saved:", OUT)