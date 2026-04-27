from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter, column_index_from_string
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.chart import BarChart, LineChart, PieChart, Reference
from openpyxl.formatting.rule import ColorScaleRule, CellIsRule, FormulaRule
import datetime

wb = Workbook()

# ── Palette ───────────────────────────────────────────────────────────────────
C_BG      = "F7F8FA"
C_HEADER  = "1E3A5F"
C_ACCENT  = "2E86AB"
C_ACCENT2 = "A8DADC"
C_GREEN   = "2D6A4F"
C_LGREEN  = "D8F3DC"
C_RED     = "C1121F"
C_LRED    = "FFE5E5"
C_AMBER   = "E9C46A"
C_LAMBER  = "FFF3CD"
C_WHITE   = "FFFFFF"
C_LGRAY   = "F0F2F5"
C_MGRAY   = "D0D4DC"
C_DGRAY   = "6B7280"
C_TEXT    = "1A1A2E"
C_PURPLE  = "6B48FF"

def fl(h):  return PatternFill("solid", fgColor=h)
def fn(bold=False, sz=10, col=C_TEXT, italic=False):
    return Font(bold=bold, size=sz, color=col, italic=italic, name="Arial")
def al(h="left", v="center", wrap=False):
    return Alignment(horizontal=h, vertical=v, wrap_text=wrap)
def bd_thin():
    s = Side(style="thin", color=C_MGRAY)
    return Border(left=s, right=s, top=s, bottom=s)
def bd_btm():
    return Border(bottom=Side(style="thin", color=C_MGRAY))

def hdr(cell, text, bg=C_HEADER, fg=C_WHITE, sz=10, h="center"):
    cell.value = text
    cell.font  = fn(bold=True, sz=sz, col=fg)
    cell.fill  = fl(bg)
    cell.alignment = al(h=h, v="center")

def banner(ws, row, text, end_col=10, bg=C_HEADER, fg=C_WHITE, sz=16):
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=end_col)
    c = ws.cell(row, 1, text)
    c.font = fn(bold=True, sz=sz, col=fg)
    c.fill = fl(bg)
    c.alignment = al("left", "center")
    ws.row_dimensions[row].height = 38

def subtitle(ws, row, text, end_col=10):
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=end_col)
    c = ws.cell(row, 1, text)
    c.font = fn(italic=True, sz=10, col=C_DGRAY)
    c.fill = fl(C_BG)
    c.alignment = al("left", "center")
    ws.row_dimensions[row].height = 20

def col_widths(ws, d):
    for k, v in d.items():
        ws.column_dimensions[k].width = v

def zebra(ws, row, ncols, even):
    bg = C_LGRAY if even else C_WHITE
    for c in range(1, ncols+1):
        ws.cell(row, c).fill = fl(bg)

# ── SUMIFS helpers ────────────────────────────────────────────────────────────
# All cross-sheet totals use SUMIFS(sum_rng, crit_rng1, crit1, ...)
TX_AMT  = "Transactions!$H$6:$H$2000"
TX_TYPE = "Transactions!$B$6:$B$2000"
TX_CAT  = "Transactions!$C$6:$C$2000"
TX_MON  = "Transactions!$K$6:$K$2000"
TX_DATE = "Transactions!$A$6:$A$2000"

def sumifs_income(month_ref):
    return f'=SUMIFS({TX_AMT},{TX_TYPE},"Income",{TX_MON},{month_ref})'

def sumifs_expense(month_ref):
    return f'=SUMIFS({TX_AMT},{TX_TYPE},"Expense",{TX_MON},{month_ref})'

def sumifs_cat(cat, month_ref):
    return f'=SUMIFS({TX_AMT},{TX_TYPE},"Expense",{TX_CAT},"{cat}",{TX_MON},{month_ref})'

def sumifs_cat_ref(cat_cell, month_ref):
    return f'=SUMIFS({TX_AMT},{TX_TYPE},"Expense",{TX_CAT},{cat_cell},{TX_MON},{month_ref})'

def sumifs_date_range(tx_type, start_ref, end_ref):
    return (f'=SUMIFS({TX_AMT},{TX_TYPE},"{tx_type}",'
            f'{TX_DATE},">="&{start_ref},{TX_DATE},"<="&{end_ref})')

# ─────────────────────────────────────────────────────────────────────────────
# CATEGORIES SHEET
# ─────────────────────────────────────────────────────────────────────────────
ws_cat = wb.active
ws_cat.title = "Categories"
ws_cat.sheet_view.showGridLines = False
ws_cat.sheet_properties.tabColor = C_ACCENT

banner(ws_cat, 1, "⚙  CATEGORIES & SETUP", end_col=9)
subtitle(ws_cat, 2, "Edit these lists freely. Dropdowns in Transactions update automatically.", end_col=9)

cat_hdrs = ["Category","Subcategory","Type","","","Unique Categories","Type List","Currency","Payment Method"]
for ci, h in enumerate(cat_hdrs, 1):
    if h:
        hdr(ws_cat.cell(4, ci), h, bg=C_ACCENT)

categories_data = [
    ("Food",         "Groceries",       "Expense"),
    ("Food",         "Dining Out",      "Expense"),
    ("Food",         "Coffee & Drinks", "Expense"),
    ("Food",         "Delivery",        "Expense"),
    ("Transport",    "Public Transit",  "Expense"),
    ("Transport",    "Taxi / Grab",     "Expense"),
    ("Transport",    "Petrol",          "Expense"),
    ("Transport",    "Parking",         "Expense"),
    ("Subscription", "Streaming",       "Expense"),
    ("Subscription", "Software",        "Expense"),
    ("Subscription", "News / Magazine", "Expense"),
    ("Shopping",     "Electronics",     "Expense"),
    ("Shopping",     "Home & Living",   "Expense"),
    ("Shopping",     "Personal Care",   "Expense"),
    ("Clothes",      "Casual Wear",     "Expense"),
    ("Clothes",      "Formal Wear",     "Expense"),
    ("Clothes",      "Shoes",           "Expense"),
    ("Investment",   "Stocks",          "Expense"),
    ("Investment",   "ETF",             "Expense"),
    ("Investment",   "Crypto",          "Expense"),
    ("Investment",   "Savings",         "Expense"),
    ("Others",       "Medical",         "Expense"),
    ("Others",       "Education",       "Expense"),
    ("Others",       "Gifts",           "Expense"),
    ("Others",       "Miscellaneous",   "Expense"),
    ("Salary",       "Monthly Salary",  "Income"),
    ("Salary",       "Bonus",           "Income"),
    ("Side Income",  "Freelance",       "Income"),
    ("Side Income",  "Part-time",       "Income"),
    ("Investment",   "Dividends",       "Income"),
    ("Investment",   "Interest",        "Income"),
]

for ri, (cat, sub, typ) in enumerate(categories_data, 5):
    ws_cat.cell(ri, 1, cat).font = fn(sz=10)
    ws_cat.cell(ri, 2, sub).font = fn(sz=10)
    ws_cat.cell(ri, 3, typ).font = fn(sz=10)
    for c in range(1, 4):
        ws_cat.cell(ri, c).alignment = al("left", "center")
        ws_cat.cell(ri, c).border = bd_btm()
        if ri % 2 == 1:
            ws_cat.cell(ri, c).fill = fl(C_LGRAY)

unique_cats = sorted(set(r[0] for r in categories_data))
expense_cats = ["Food","Transport","Subscription","Shopping","Clothes","Investment","Others"]

# F col: unique cats
for i, cat in enumerate(unique_cats, 5):
    ws_cat.cell(i, 6, cat).font = fn(sz=10)
# G col: type list
for i, t in enumerate(["Income","Expense"], 5):
    ws_cat.cell(i, 7, t).font = fn(sz=10)
# H col: currency
for i, c in enumerate(["SGD","RMB"], 5):
    ws_cat.cell(i, 8, c).font = fn(sz=10)
# I col: payment methods
pay_methods = ["Cash","Credit Card","Debit Card","PayNow/PayLah","WeChat Pay","Alipay","Others"]
for i, pm in enumerate(pay_methods, 5):
    ws_cat.cell(i, 9, pm).font = fn(sz=10)

col_widths(ws_cat, {"A":16,"B":20,"C":10,"D":2,"E":2,"F":18,"G":12,"H":12,"I":16})

# ─────────────────────────────────────────────────────────────────────────────
# EXCHANGE RATES SHEET
# ─────────────────────────────────────────────────────────────────────────────
ws_fx = wb.create_sheet("Exchange Rates")
ws_fx.sheet_view.showGridLines = False
ws_fx.sheet_properties.tabColor = C_ACCENT2

banner(ws_fx, 1, "💱  EXCHANGE RATES", end_col=5, bg=C_HEADER)
subtitle(ws_fx, 2, "Update rates monthly. All transactions auto-convert to SGD for analysis.", end_col=5)

fx_hdrs = ["Currency Pair","Rate (to SGD)","Last Updated","Source","Notes"]
for ci, h in enumerate(fx_hdrs, 1):
    hdr(ws_fx.cell(4, ci), h, bg=C_ACCENT)

fx_data = [
    ("RMB → SGD", 0.186, "2025-01-01", "MAS / XE.com", "1 RMB = 0.186 SGD"),
    ("SGD → SGD", 1.000, "—",          "Base Currency", "Always 1.000"),
]
for ri, (pair, rate, upd, src, note) in enumerate(fx_data, 5):
    ws_fx.cell(ri, 1, pair).font = fn(sz=10)
    ws_fx.cell(ri, 2, rate).font = fn(bold=True, sz=11, col=C_ACCENT)
    ws_fx.cell(ri, 2).number_format = "0.000"
    ws_fx.cell(ri, 3, upd).font = fn(sz=10)
    ws_fx.cell(ri, 4, src).font = fn(sz=10)
    ws_fx.cell(ri, 5, note).font = fn(sz=10)
    for c in range(1, 6):
        ws_fx.cell(ri, c).border = bd_thin()
        ws_fx.cell(ri, c).alignment = al("center" if c==2 else "left","center")
        if ri % 2 == 1:
            ws_fx.cell(ri, c).fill = fl(C_LGRAY)

ws_fx["A8"] = "RMB Rate (used in formulas):"
ws_fx["A8"].font = fn(bold=True, sz=10, col=C_HEADER)
ws_fx["B8"] = "=B5"
ws_fx["B8"].font = fn(bold=True, sz=12, col=C_ACCENT)
ws_fx["B8"].number_format = "0.000"
# Named cell reference note
ws_fx["A9"] = "↑ This cell (B8) is referenced by Transactions FX column"
ws_fx["A9"].font = fn(italic=True, sz=9, col=C_DGRAY)

col_widths(ws_fx, {"A":18,"B":15,"C":15,"D":18,"E":28})

# ─────────────────────────────────────────────────────────────────────────────
# TRANSACTIONS SHEET
# ─────────────────────────────────────────────────────────────────────────────
ws_tx = wb.create_sheet("Transactions")
ws_tx.sheet_view.showGridLines = False
ws_tx.sheet_properties.tabColor = C_ACCENT
ws_tx.freeze_panes = "A6"

banner(ws_tx, 1, "📋  TRANSACTIONS", end_col=11)
subtitle(ws_tx, 2, "Log every transaction here. Use dropdowns for Type, Category, Currency & Payment.", end_col=11)

# Quick summary bar rows 3-4
ws_tx.merge_cells("A3:C3"); ws_tx.cell(3,1,"Total Income (SGD)").font = fn(sz=9,col=C_DGRAY)
ws_tx.merge_cells("A4:C4")
inc_cell = ws_tx.cell(4, 1)
inc_cell.value = '=SUMIFS(H6:H2000,B6:B2000,"Income")'
inc_cell.font = fn(bold=True, sz=13, col=C_ACCENT)
inc_cell.number_format = "#,##0.00"

ws_tx.merge_cells("D3:F3"); ws_tx.cell(3,4,"Total Expenses (SGD)").font = fn(sz=9,col=C_DGRAY)
ws_tx.merge_cells("D4:F4")
exp_cell = ws_tx.cell(4, 4)
exp_cell.value = '=SUMIFS(H6:H2000,B6:B2000,"Expense")'
exp_cell.font = fn(bold=True, sz=13, col=C_RED)
exp_cell.number_format = "#,##0.00"

ws_tx.merge_cells("G3:I3"); ws_tx.cell(3,7,"Net Savings (SGD)").font = fn(sz=9,col=C_DGRAY)
ws_tx.merge_cells("G4:I4")
sav_cell = ws_tx.cell(4, 7)
sav_cell.value = "=A4-D4"
sav_cell.font = fn(bold=True, sz=13, col=C_GREEN)
sav_cell.number_format = "#,##0.00"

ws_tx.merge_cells("J3:K3"); ws_tx.cell(3,10,"Transactions").font = fn(sz=9,col=C_DGRAY)
ws_tx.cell(4,10, "=COUNTA(A6:A2000)").font = fn(bold=True, sz=13, col=C_HEADER)
ws_tx.row_dimensions[3].height = 16
ws_tx.row_dimensions[4].height = 24

# Column headers row 5
tx_cols = ["Date","Type","Category","Subcategory","Amount","Currency","FX Rate","Amount (SGD)","Payment","Notes","Month-Year"]
for ci, h in enumerate(tx_cols, 1):
    hdr(ws_tx.cell(5, ci), h, bg=C_HEADER, sz=10)
ws_tx.row_dimensions[5].height = 22

# Sample transactions
sample = [
    ("2025-01-03","Expense","Food","Groceries",45.80,"SGD","Debit Card","Fairprice"),
    ("2025-01-05","Income","Salary","Monthly Salary",5500.00,"SGD","Bank Transfer","Jan salary"),
    ("2025-01-07","Expense","Food","Dining Out",28.50,"SGD","Credit Card","Lunch with team"),
    ("2025-01-10","Expense","Transport","Taxi / Grab",12.30,"SGD","GrabPay","Late night"),
    ("2025-01-12","Expense","Subscription","Streaming",16.98,"SGD","Credit Card","Netflix"),
    ("2025-01-15","Expense","Shopping","Electronics",199.00,"SGD","Credit Card","Keyboard"),
    ("2025-01-18","Expense","Investment","ETF",500.00,"SGD","Bank Transfer","VWRA monthly"),
    ("2025-01-20","Expense","Food","Coffee & Drinks",6.50,"SGD","PayNow/PayLah",""),
    ("2025-01-22","Income","Side Income","Freelance",800.00,"SGD","Bank Transfer","Design project"),
    ("2025-01-25","Expense","Clothes","Casual Wear",89.00,"SGD","Credit Card","Uniqlo"),
    ("2025-01-28","Expense","Others","Medical",35.00,"SGD","Cash","Clinic visit"),
    ("2025-02-01","Expense","Food","Groceries",52.40,"SGD","Debit Card",""),
    ("2025-02-03","Income","Salary","Monthly Salary",5500.00,"SGD","Bank Transfer","Feb salary"),
    ("2025-02-07","Expense","Transport","Public Transit",48.00,"SGD","EZ-Link","Monthly card"),
    ("2025-02-10","Expense","Food","Dining Out",42.00,"SGD","Credit Card","Team dinner"),
    ("2025-02-14","Expense","Shopping","Home & Living",320.00,"SGD","Credit Card","Bedding"),
    ("2025-02-18","Expense","Investment","Stocks",1000.00,"SGD","Bank Transfer","AAPL"),
    ("2025-02-22","Expense","Food","Delivery",18.90,"RMB","WeChat Pay","Meituan"),
    ("2025-02-25","Income","Investment","Dividends",120.00,"SGD","Bank Transfer","Q1 dividend"),
    ("2025-02-28","Expense","Subscription","Software",12.99,"SGD","Credit Card","Adobe"),
    ("2025-03-03","Expense","Food","Groceries",61.20,"SGD","Debit Card",""),
    ("2025-03-05","Income","Salary","Monthly Salary",5500.00,"SGD","Bank Transfer","Mar salary"),
    ("2025-03-08","Expense","Clothes","Shoes",149.00,"SGD","Credit Card","New Balance"),
    ("2025-03-12","Expense","Food","Coffee & Drinks",24.00,"SGD","PayNow/PayLah","Week of coffees"),
    ("2025-03-15","Expense","Investment","ETF",500.00,"SGD","Bank Transfer","VWRA monthly"),
    ("2025-03-18","Expense","Others","Education",299.00,"SGD","Credit Card","Online course"),
    ("2025-03-22","Expense","Transport","Taxi / Grab",22.50,"SGD","GrabPay",""),
    ("2025-03-26","Expense","Shopping","Personal Care",45.00,"SGD","Debit Card",""),
    ("2025-03-28","Income","Side Income","Freelance",1200.00,"SGD","Bank Transfer","Consulting"),
    ("2025-03-31","Expense","Others","Gifts",80.00,"SGD","Cash","Birthday gift"),
]

for ri, (dt, typ, cat, sub, amt, cur, pay, notes) in enumerate(sample, 6):
    ws_tx.cell(ri, 1, datetime.datetime.strptime(dt,"%Y-%m-%d").date())
    ws_tx.cell(ri, 1).number_format = "DD-MMM-YYYY"
    ws_tx.cell(ri, 2, typ)
    ws_tx.cell(ri, 3, cat)
    ws_tx.cell(ri, 4, sub)
    ws_tx.cell(ri, 5, amt)
    ws_tx.cell(ri, 5).number_format = "#,##0.00"
    ws_tx.cell(ri, 6, cur)
    ws_tx.cell(ri, 7, f'=IF(F{ri}="SGD",1,IF(F{ri}="RMB",\'Exchange Rates\'!$B$8,1))')
    ws_tx.cell(ri, 7).number_format = "0.000"
    ws_tx.cell(ri, 8, f"=IF(E{ri}=\"\",\"\",E{ri}*G{ri})")
    ws_tx.cell(ri, 8).number_format = "#,##0.00"
    ws_tx.cell(ri, 9, pay)
    ws_tx.cell(ri, 10, notes)
    ws_tx.cell(ri, 11, f'=IFERROR(IF(A{ri}="","",TEXT(A{ri},"mmm-yyyy")),"")')
    for c in range(1, 12):
        ws_tx.cell(ri, c).font = fn(sz=10)
        ws_tx.cell(ri, c).alignment = al("left" if c in [3,4,9,10] else "center","center")
        ws_tx.cell(ri, c).border = bd_btm()
        if ri % 2 == 0:
            ws_tx.cell(ri, c).fill = fl(C_LGRAY)

# Empty rows with formulas
for ri in range(len(sample)+6, 2001):
    ws_tx.cell(ri, 7, f'=IF(F{ri}="","",IF(F{ri}="SGD",1,IF(F{ri}="RMB",\'Exchange Rates\'!$B$8,1)))')
    ws_tx.cell(ri, 7).number_format = "0.000"
    ws_tx.cell(ri, 8, f'=IF(E{ri}="","",E{ri}*G{ri})')
    ws_tx.cell(ri, 8).number_format = "#,##0.00"
    ws_tx.cell(ri, 11, f'=IFERROR(IF(A{ri}="","",TEXT(A{ri},"mmm-yyyy")),"")')

# Data validations
for dv_spec in [
    ("list", '"Income,Expense"',    "B6:B2000"),
    ("list", '"SGD,RMB"',           "F6:F2000"),
    ("list", f'"{"","".join(pay_methods)}"',  "I6:I2000"),
]:
    dv = DataValidation(type=dv_spec[0], formula1=dv_spec[1], allow_blank=True)
    dv.sqref = dv_spec[2]
    ws_tx.add_data_validation(dv)

dv_cat = DataValidation(type="list",
    formula1=f"=Categories!$F$5:$F${4+len(unique_cats)}", allow_blank=True)
dv_cat.sqref = "C6:C2000"
ws_tx.add_data_validation(dv_cat)

# CF: colour Type column
ws_tx.conditional_formatting.add("B6:B2000",
    CellIsRule("equal", ['"Expense"'], fill=fl(C_LRED),
               font=Font(color=C_RED, name="Arial", size=10)))
ws_tx.conditional_formatting.add("B6:B2000",
    CellIsRule("equal", ['"Income"'], fill=fl(C_LGREEN),
               font=Font(color=C_GREEN, name="Arial", size=10)))

col_widths(ws_tx, {"A":14,"B":10,"C":14,"D":18,"E":11,"F":9,"G":9,"H":13,"I":16,"J":28,"K":12})

# ─────────────────────────────────────────────────────────────────────────────
# BUDGET PLAN SHEET
# ─────────────────────────────────────────────────────────────────────────────
ws_bud = wb.create_sheet("Budget Plan")
ws_bud.sheet_view.showGridLines = False
ws_bud.sheet_properties.tabColor = C_GREEN

banner(ws_bud, 1, "🎯  MONTHLY BUDGET PLAN", end_col=7, bg=C_GREEN)
subtitle(ws_bud, 2, "Set monthly budget limits per category. Update the month in B3.", end_col=7)

ws_bud["A3"] = "Analysis Month:"
ws_bud["A3"].font = fn(bold=True, sz=10, col=C_HEADER)
ws_bud["B3"] = "Jan-2025"
ws_bud["B3"].font = fn(bold=True, sz=11, col=C_ACCENT)
ws_bud["B3"].fill = fl(C_LGRAY)
ws_bud["B3"].border = bd_thin()
ws_bud["C3"] = "← Type month as mmm-yyyy (e.g. Mar-2025)"
ws_bud["C3"].font = fn(italic=True, sz=9, col=C_DGRAY)
ws_bud.merge_cells("C3:G3")

bud_hdrs = ["Category","Monthly Budget (SGD)","Actual Spent (SGD)","Remaining (SGD)","% Used","Status","Recommended"]
for ci, h in enumerate(bud_hdrs, 1):
    hdr(ws_bud.cell(5, ci), h, bg=C_GREEN)

default_budgets = {"Food":600,"Transport":200,"Subscription":50,"Shopping":300,
                   "Clothes":150,"Investment":800,"Others":200}

for ri, cat in enumerate(expense_cats, 6):
    bud = default_budgets[cat]
    ws_bud.cell(ri, 1, cat).font = fn(bold=True, sz=10)
    ws_bud.cell(ri, 2, bud)
    ws_bud.cell(ri, 2).number_format = "#,##0.00"
    ws_bud.cell(ri, 2).font = fn(sz=10, col="0000FF")  # Blue = user input
    # SUMIFS for actual spend
    ws_bud.cell(ri, 3).value = (
        f'=SUMIFS({TX_AMT},{TX_TYPE},"Expense",{TX_CAT},A{ri},{TX_MON},$B$3)'
    )
    ws_bud.cell(ri, 3).number_format = "#,##0.00"
    ws_bud.cell(ri, 4).value = f"=B{ri}-C{ri}"
    ws_bud.cell(ri, 4).number_format = "#,##0.00"
    ws_bud.cell(ri, 5).value = f"=IFERROR(C{ri}/B{ri},0)"
    ws_bud.cell(ri, 5).number_format = "0.0%"
    ws_bud.cell(ri, 6).value = (
        f'=IF(C{ri}>B{ri},"⚠ OVER BUDGET",'
        f'IF(C{ri}>B{ri}*0.85,"⚡ Near Limit","✓ On Track"))'
    )
    ws_bud.cell(ri, 7).value = f"=IF(C{ri}>B{ri},ROUND(C{ri}*1.1,0),B{ri})"
    ws_bud.cell(ri, 7).number_format = "#,##0.00"
    ws_bud.cell(ri, 7).font = fn(sz=10, col=C_DGRAY, italic=True)
    for c in range(1, 8):
        ws_bud.cell(ri, c).alignment = al("center" if c>1 else "left","center")
        ws_bud.cell(ri, c).border = bd_thin()
        if ri % 2 == 0:
            ws_bud.cell(ri, c).fill = fl(C_LGRAY)

# Totals
tr = 6 + len(expense_cats)
ws_bud.cell(tr, 1, "TOTAL").font = fn(bold=True, sz=11, col=C_WHITE)
ws_bud.cell(tr, 1).fill = fl(C_HEADER)
for c in [2, 3, 4]:
    ws_bud.cell(tr, c).value = f"=SUM({get_column_letter(c)}6:{get_column_letter(c)}{tr-1})"
    ws_bud.cell(tr, c).number_format = "#,##0.00"
    ws_bud.cell(tr, c).font = fn(bold=True, sz=11, col=C_WHITE)
    ws_bud.cell(tr, c).fill = fl(C_HEADER)
    ws_bud.cell(tr, c).alignment = al("center","center")

# CF status
ws_bud.conditional_formatting.add(f"F6:F{tr-1}",
    CellIsRule("equal", ['"⚠ OVER BUDGET"'], fill=fl(C_LRED),
               font=Font(color=C_RED, bold=True, name="Arial", size=10)))
ws_bud.conditional_formatting.add(f"F6:F{tr-1}",
    CellIsRule("equal", ['"⚡ Near Limit"'], fill=fl(C_LAMBER),
               font=Font(color="B45309", bold=True, name="Arial", size=10)))
ws_bud.conditional_formatting.add(f"F6:F{tr-1}",
    CellIsRule("equal", ['"✓ On Track"'], fill=fl(C_LGREEN),
               font=Font(color=C_GREEN, bold=True, name="Arial", size=10)))
ws_bud.conditional_formatting.add(f"E6:E{tr-1}",
    ColorScaleRule(start_type="num", start_value=0, start_color="D8F3DC",
                   mid_type="num", mid_value=0.85, mid_color="FFF3CD",
                   end_type="num", end_value=1, end_color="FFE5E5"))

col_widths(ws_bud, {"A":16,"B":20,"C":20,"D":18,"E":10,"F":18,"G":22})

# ─────────────────────────────────────────────────────────────────────────────
# MONTHLY SUMMARY SHEET
# ─────────────────────────────────────────────────────────────────────────────
ws_mon = wb.create_sheet("Monthly Summary")
ws_mon.sheet_view.showGridLines = False
ws_mon.sheet_properties.tabColor = C_AMBER

banner(ws_mon, 1, "📅  MONTHLY SUMMARY", end_col=8, bg=C_HEADER)
subtitle(ws_mon, 2, "Auto-generated monthly report. All figures in SGD.", end_col=8)

mon_hdrs = ["Month","Total Income","Total Expenses","Net Savings","Savings Rate %",
            "Biggest Category","Top Category Spend","vs Prior Month"]
for ci, h in enumerate(mon_hdrs, 1):
    hdr(ws_mon.cell(3, ci), h, bg=C_HEADER)

months = [f"{m}-2025" for m in ["Jan","Feb","Mar","Apr","May","Jun",
                                  "Jul","Aug","Sep","Oct","Nov","Dec"]]

# Hidden scratch block cols J-P: per-cat monthly totals
for ci, cat in enumerate(expense_cats):
    col = 10 + ci
    ws_mon.column_dimensions[get_column_letter(col)].hidden = True
    ws_mon.cell(3, col, cat).font = fn(sz=8, col="AAAAAA")

for ri, month in enumerate(months, 4):
    ws_mon.cell(ri, 1, month).font = fn(bold=True, sz=10)
    ws_mon.cell(ri, 2).value = f'=SUMIFS({TX_AMT},{TX_TYPE},"Income",{TX_MON},A{ri})'
    ws_mon.cell(ri, 3).value = f'=SUMIFS({TX_AMT},{TX_TYPE},"Expense",{TX_MON},A{ri})'
    ws_mon.cell(ri, 4).value = f"=B{ri}-C{ri}"
    ws_mon.cell(ri, 5).value = f"=IFERROR(D{ri}/B{ri},0)"
    ws_mon.cell(ri, 5).number_format = "0.0%"
    # Per-cat scratch (cols J-P)
    for ci, cat in enumerate(expense_cats):
        col = 10 + ci
        ws_mon.cell(ri, col).value = (
            f'=SUMIFS({TX_AMT},{TX_TYPE},"Expense",{TX_CAT},"{cat}",{TX_MON},A{ri})'
        )
        ws_mon.cell(ri, col).number_format = "#,##0.00"
        ws_mon.cell(ri, col).font = fn(sz=8, col="AAAAAA")
    # Biggest category via INDEX/MATCH on scratch
    j = get_column_letter(10); p = get_column_letter(10+len(expense_cats)-1)
    cats_arr = '{"' + '","'.join(expense_cats) + '"}'
    ws_mon.cell(ri, 6).value = (
        f'=IFERROR(INDEX({cats_arr},MATCH(MAX({j}{ri}:{p}{ri}),{j}{ri}:{p}{ri},0)),"—")'
    )
    ws_mon.cell(ri, 7).value = f"=IFERROR(MAX({j}{ri}:{p}{ri}),0)"
    ws_mon.cell(ri, 7).number_format = "#,##0.00"
    if ri > 4:
        ws_mon.cell(ri, 8).value = f"=IFERROR(C{ri}-C{ri-1},0)"
        ws_mon.cell(ri, 8).number_format = "+#,##0.00;-#,##0.00;-"
    else:
        ws_mon.cell(ri, 8).value = "—"
    for c in [2, 3, 4]:
        ws_mon.cell(ri, c).number_format = "#,##0.00"
    for c in range(1, 9):
        ws_mon.cell(ri, c).font = fn(sz=10)
        ws_mon.cell(ri, c).alignment = al("center" if c>1 else "left","center")
        ws_mon.cell(ri, c).border = bd_thin()
        if ri % 2 == 0:
            ws_mon.cell(ri, c).fill = fl(C_LGRAY)

ws_mon.conditional_formatting.add("E4:E15",
    ColorScaleRule(start_type="percentile", start_value=0,  start_color="FFE5E5",
                   mid_type="percentile",   mid_value=50,   mid_color="FFFFFF",
                   end_type="percentile",   end_value=100,  end_color="D8F3DC"))

col_widths(ws_mon, {"A":12,"B":15,"C":15,"D":13,"E":13,"F":20,"G":18,"H":16})

# ─────────────────────────────────────────────────────────────────────────────
# WEEKLY SUMMARY SHEET
# ─────────────────────────────────────────────────────────────────────────────
ws_wk = wb.create_sheet("Weekly Summary")
ws_wk.sheet_view.showGridLines = False
ws_wk.sheet_properties.tabColor = C_AMBER

banner(ws_wk, 1, "📆  WEEKLY SUMMARY", end_col=7, bg=C_HEADER)
subtitle(ws_wk, 2, "26-week view. Weeks run Mon–Sun. Uses date-range SUMIFS.", end_col=7)

wk_hdrs = ["Week","Week Start","Week End","Income (SGD)","Expenses (SGD)","Savings","vs Prev Week"]
for ci, h in enumerate(wk_hdrs, 1):
    hdr(ws_wk.cell(4, ci), h, bg=C_HEADER)

week_start = datetime.date(2025, 1, 6)
for ri in range(5, 31):
    wk_num = ri - 4
    ws_wk.cell(ri, 1, f"Week {wk_num}").font = fn(bold=True, sz=10)
    ws_wk.cell(ri, 2, week_start)
    ws_wk.cell(ri, 2).number_format = "DD-MMM-YYYY"
    ws_wk.cell(ri, 3, week_start + datetime.timedelta(days=6))
    ws_wk.cell(ri, 3).number_format = "DD-MMM-YYYY"
    ws_wk.cell(ri, 4).value = sumifs_date_range("Income", f"B{ri}", f"C{ri}")
    ws_wk.cell(ri, 4).number_format = "#,##0.00"
    ws_wk.cell(ri, 5).value = sumifs_date_range("Expense", f"B{ri}", f"C{ri}")
    ws_wk.cell(ri, 5).number_format = "#,##0.00"
    ws_wk.cell(ri, 6).value = f"=D{ri}-E{ri}"
    ws_wk.cell(ri, 6).number_format = "#,##0.00"
    if ri > 5:
        ws_wk.cell(ri, 7).value = f"=E{ri}-E{ri-1}"
        ws_wk.cell(ri, 7).number_format = "+#,##0.00;-#,##0.00;-"
    for c in range(1, 8):
        ws_wk.cell(ri, c).font = fn(sz=10)
        ws_wk.cell(ri, c).alignment = al("center" if c>1 else "left","center")
        ws_wk.cell(ri, c).border = bd_thin()
        if ri % 2 == 0:
            ws_wk.cell(ri, c).fill = fl(C_LGRAY)
    week_start += datetime.timedelta(weeks=1)

ws_wk.conditional_formatting.add("G6:G30",
    FormulaRule(formula=["G6>0"], fill=fl(C_LRED)))
ws_wk.conditional_formatting.add("G6:G30",
    FormulaRule(formula=["G6<0"], fill=fl(C_LGREEN)))

col_widths(ws_wk, {"A":10,"B":14,"C":14,"D":15,"E":15,"F":13,"G":13})

# ─────────────────────────────────────────────────────────────────────────────
# FORECASTING SHEET
# ─────────────────────────────────────────────────────────────────────────────
ws_fc = wb.create_sheet("Forecasting")
ws_fc.sheet_view.showGridLines = False
ws_fc.sheet_properties.tabColor = C_PURPLE

banner(ws_fc, 1, "🔮  SPENDING FORECAST", end_col=7, bg=C_HEADER)
subtitle(ws_fc, 2, "3-month rolling average forecast. Forecast months shown in purple.", end_col=7)

fc_hdrs = ["Month","Actual Income","Actual Expenses","Actual Savings","Savings Rate",
           "3M Avg Expenses","Projected Savings"]
for ci, h in enumerate(fc_hdrs, 1):
    hdr(ws_fc.cell(4, ci), h, bg=C_HEADER)

forecast_months = ["Apr-2025","May-2025","Jun-2025"]
all_fc_months = months + forecast_months

for ri, month in enumerate(all_fc_months, 5):
    is_fc = ri >= 17
    bg = "EDE9FE" if is_fc else (C_LGRAY if ri%2==0 else C_WHITE)
    ws_fc.cell(ri, 1, month + (" (Forecast)" if is_fc else ""))
    ws_fc.cell(ri, 1).font = fn(bold=True, sz=10, col=C_PURPLE if is_fc else C_TEXT)
    ws_fc.cell(ri, 1).fill = fl(bg)
    a_ref = f"A{ri}"
    if not is_fc:
        ws_fc.cell(ri, 2).value = f'=SUMIFS({TX_AMT},{TX_TYPE},"Income",{TX_MON},{a_ref})'
        ws_fc.cell(ri, 3).value = f'=SUMIFS({TX_AMT},{TX_TYPE},"Expense",{TX_MON},{a_ref})'
    else:
        ws_fc.cell(ri, 2).value = f"=IFERROR(AVERAGE(B{ri-3}:B{ri-1}),0)"
        ws_fc.cell(ri, 3).value = f"=IFERROR(AVERAGE(C{ri-3}:C{ri-1}),0)"
    ws_fc.cell(ri, 4).value = f"=B{ri}-C{ri}"
    ws_fc.cell(ri, 5).value = f"=IFERROR(D{ri}/B{ri},0)"
    ws_fc.cell(ri, 5).number_format = "0.0%"
    if ri >= 8:
        ws_fc.cell(ri, 6).value = f"=IFERROR(AVERAGE(C{max(5,ri-3)}:C{ri-1}),C{ri})"
    else:
        ws_fc.cell(ri, 6).value = f"=C{ri}"
    ws_fc.cell(ri, 7).value = f"=IFERROR(B{ri}-F{ri},0)"
    for c in [2,3,4,6,7]:
        ws_fc.cell(ri, c).number_format = "#,##0.00"
        ws_fc.cell(ri, c).fill = fl(bg)
    ws_fc.cell(ri, 5).fill = fl(bg)
    for c in range(1, 8):
        ws_fc.cell(ri, c).alignment = al("center" if c>1 else "left","center")
        ws_fc.cell(ri, c).border = bd_thin()

# Summary box
ws_fc.merge_cells("A21:G21")
ws_fc["A21"] = "📊  Forecast Summary"
ws_fc["A21"].font = fn(bold=True, sz=13, col=C_HEADER)
summary = [
    (22,"Avg Monthly Income (last 3 months):",  "=IFERROR(AVERAGE(B13:B15),0)", "#,##0.00"),
    (23,"Avg Monthly Expenses (last 3 months):", "=IFERROR(AVERAGE(C13:C15),0)", "#,##0.00"),
    (24,"Projected Next Month Savings:",          "=IFERROR(B22-B23,0)",           "#,##0.00"),
    (25,"Projected Savings Rate:",                "=IFERROR(B24/B22,0)",           "0.0%"),
]
for row, lbl, formula, nf in summary:
    ws_fc.cell(row, 1, lbl).font = fn(sz=10, col=C_DGRAY)
    ws_fc.cell(row, 2, formula).font = fn(bold=True, sz=12, col=C_ACCENT)
    ws_fc.cell(row, 2).number_format = nf
    ws_fc.cell(row, 2).alignment = al("center","center")

ws_fc.conditional_formatting.add("D5:D19",
    ColorScaleRule(start_type="percentile", start_value=0,  start_color="FFE5E5",
                   mid_type="percentile",   mid_value=50,   mid_color="FFFFFF",
                   end_type="percentile",   end_value=100,  end_color="D8F3DC"))

col_widths(ws_fc, {"A":22,"B":16,"C":18,"D":15,"E":13,"F":18,"G":18})

# ─────────────────────────────────────────────────────────────────────────────
# DASHBOARD SHEET
# ─────────────────────────────────────────────────────────────────────────────
ws_db = wb.create_sheet("Dashboard")
ws_db.sheet_view.showGridLines = False
ws_db.sheet_properties.tabColor = C_ACCENT

# BG fill all cells
for row in ws_db.iter_rows(min_row=1, max_row=80, min_col=1, max_col=16):
    for cell in row:
        cell.fill = fl(C_BG)

# Title banner
ws_db.merge_cells("A1:N1")
ws_db["A1"] = "💰  PERSONAL FINANCE DASHBOARD"
ws_db["A1"].font = fn(bold=True, sz=20, col=C_WHITE)
ws_db["A1"].fill = fl(C_HEADER)
ws_db["A1"].alignment = al("center","center")
ws_db.row_dimensions[1].height = 46

ws_db.merge_cells("A2:N2")
ws_db["A2"] = "Your complete financial overview — income, expenses, savings & trends at a glance"
ws_db["A2"].font = fn(italic=True, sz=11, col=C_DGRAY)
ws_db["A2"].fill = fl(C_BG)
ws_db["A2"].alignment = al("center","center")
ws_db.row_dimensions[2].height = 22

# Month selector row 3
ws_db.merge_cells("A3:C3")
ws_db["A3"] = "📅  Selected Month:"
ws_db["A3"].font = fn(bold=True, sz=10, col=C_DGRAY)
ws_db["A3"].fill = fl(C_BG)
ws_db["D3"] = "Jan-2025"
ws_db["D3"].font = fn(bold=True, sz=12, col=C_ACCENT)
ws_db["D3"].fill = fl(C_LGRAY)
ws_db["D3"].border = bd_thin()
ws_db["D3"].alignment = al("center","center")
ws_db.merge_cells("E3:G3")
ws_db["E3"] = "← Change month here (mmm-yyyy)"
ws_db["E3"].font = fn(italic=True, sz=9, col=C_DGRAY)
ws_db["E3"].fill = fl(C_BG)
ws_db.row_dimensions[3].height = 24

# ── KPI CARDS (rows 5-8) ──────────────────────────────────────────────────────
ws_db.row_dimensions[4].height = 10

# Helper formulas: put ALL SUMIFS in unmerged col R so merged display cells
# only contain simple = references (avoids LibreOffice merged-cell SUMIFS bug)
HELPER = 18  # column R

# R2 = Total Income this month
ws_db.cell(2, HELPER).value = (
    f'=SUMIFS({TX_AMT},{TX_TYPE},"Income",{TX_MON},$D$3)'
)
# R3 = Total Expenses this month
ws_db.cell(3, HELPER).value = (
    f'=SUMIFS({TX_AMT},{TX_TYPE},"Expense",{TX_MON},$D$3)'
)
# R4 = Net Savings
ws_db.cell(4, HELPER).value = "=R2-R3"
# R5 = Savings Rate
ws_db.cell(5, HELPER).value = "=IFERROR(R4/R2,0)"
# R6 = Overspend alert
ws_db.cell(6, HELPER).value = (
    '=IF(R3>R2,"🔴 OVERSPENDING THIS MONTH","🟢 Within budget this month")'
)
# R7 = Income check
ws_db.cell(7, HELPER).value = (
    '=IF(R2=0,"⚠ No income logged this month","✅ Income logged for month")'
)
# R11:R17 = per-cat spend; R18:R24 = cat names (for MATCH)
for i, cat in enumerate(expense_cats):
    r = 11 + i
    ws_db.cell(r, HELPER).value = (
        f'=SUMIFS({TX_AMT},{TX_TYPE},"Expense",{TX_CAT},"{cat}",{TX_MON},$D$3)'
    )
    ws_db.cell(r, HELPER).number_format = "#,##0.00"
    ws_db.cell(r, 19).value = cat  # col S

# R8 = Most spent (uses R11:R17 + S11:S17)
ws_db.cell(8, HELPER).value = (
    '=IFERROR("Most spent: "&INDEX($S$11:$S$17,'
    'MATCH(MAX($R$11:$R$17),$R$11:$R$17,0)),"—")'
)
# R9 = Savings target amount
ws_db.cell(9, HELPER).value = "=IFERROR(R2*0.2,0)"
ws_db.cell(9, HELPER).number_format = "#,##0.00"
# R10 = Savings target status
ws_db.cell(10, HELPER).value = (
    '=IF(R4>=R9,"✅ TARGET MET!",'
    '"⚠ "&TEXT(R9-R4,"#,##0.00")&" short of target")'
)

# Hide helper columns
for col_l in ["R","S","T"]:
    ws_db.column_dimensions[col_l].hidden = True

# KPI display - 4 cards, each 3 cols wide
kpi_specs = [
    ("A", "TOTAL INCOME",   "=R2",  C_HEADER,  "#,##0.00"),
    ("E", "TOTAL EXPENSES", "=R3",  "C1121F",  "#,##0.00"),
    ("I", "NET SAVINGS",    "=R4",  "2D6A4F",  "#,##0.00"),
    ("M", "SAVINGS RATE",   "=R5",  C_ACCENT,  "0.0%"),
]
for col_l, label, formula, bg, nf in kpi_specs:
    ci = column_index_from_string(col_l)
    for r in range(5, 9):
        for c in range(ci, ci+3):
            ws_db.cell(r, c).fill = fl(bg)
    # Label row 5
    ws_db.merge_cells(start_row=5, start_column=ci, end_row=5, end_column=ci+2)
    lbl = ws_db.cell(5, ci, label)
    lbl.font = fn(sz=9, col="AABBD0")
    lbl.alignment = al("left","center")
    # Value row 6
    ws_db.merge_cells(start_row=6, start_column=ci, end_row=6, end_column=ci+2)
    val = ws_db.cell(6, ci, formula)
    val.font = fn(bold=True, sz=20, col=C_WHITE)
    val.alignment = al("left","center")
    val.number_format = nf
    # Spacer rows
    ws_db.merge_cells(start_row=7, start_column=ci, end_row=7, end_column=ci+2)
    ws_db.merge_cells(start_row=8, start_column=ci, end_row=8, end_column=ci+2)

ws_db.row_dimensions[5].height = 18
ws_db.row_dimensions[6].height = 38
ws_db.row_dimensions[7].height = 8
ws_db.row_dimensions[8].height = 6

# ── CATEGORY TABLE (rows 10-18, cols A-D) ────────────────────────────────────
ws_db.row_dimensions[9].height = 12
ws_db.merge_cells("A10:D10")
ws_db["A10"] = "📊  Category Breakdown"
ws_db["A10"].font = fn(bold=True, sz=12, col=C_HEADER)
ws_db["A10"].fill = fl(C_BG)
ws_db.row_dimensions[10].height = 26

for ci, h in enumerate(["Category","Budget","Actual","% Budget"], 1):
    hdr(ws_db.cell(11, ci), h, bg=C_ACCENT, sz=9)

for ri, cat in enumerate(expense_cats, 12):
    row_offset = ri - 12
    ws_db.cell(ri, 1, cat).font = fn(bold=True, sz=10)
    # Budget: VLOOKUP from Budget Plan
    ws_db.cell(ri, 2).value = (
        f"=IFERROR(VLOOKUP(A{ri},'Budget Plan'!$A$6:$B$12,2,FALSE),0)"
    )
    ws_db.cell(ri, 2).number_format = "#,##0"
    # Actual: simple ref to helper column R
    ws_db.cell(ri, 3).value = f"=R{11+(ri-12)}"
    ws_db.cell(ri, 3).number_format = "#,##0.00"
    # % of budget
    ws_db.cell(ri, 4).value = f"=IFERROR(C{ri}/B{ri},0)"
    ws_db.cell(ri, 4).number_format = "0%"
    for c in range(1, 5):
        ws_db.cell(ri, c).font = fn(sz=10)
        ws_db.cell(ri, c).alignment = al("center" if c>1 else "left","center")
        ws_db.cell(ri, c).border = bd_btm()
        ws_db.cell(ri, c).fill = fl(C_LGRAY if row_offset%2==0 else C_WHITE)

ws_db.conditional_formatting.add("D12:D18",
    ColorScaleRule(start_type="num", start_value=0,    start_color="D8F3DC",
                   mid_type="num",   mid_value=0.75,   mid_color="FFF3CD",
                   end_type="num",   end_value=1,       end_color="FFE5E5"))

# ── ALERTS PANEL (rows 10-18, cols F-I) ──────────────────────────────────────
ws_db.merge_cells("F10:I10")
ws_db["F10"] = "⚠  Smart Alerts"
ws_db["F10"].font = fn(bold=True, sz=12, col=C_HEADER)
ws_db["F10"].fill = fl(C_BG)

for ri, r_ref in enumerate(["R6","R7","R8"], 12):
    ws_db.merge_cells(start_row=ri, start_column=6, end_row=ri, end_column=9)
    ws_db.cell(ri, 6).value = f"={r_ref}"
    ws_db.cell(ri, 6).font = fn(sz=10)
    ws_db.cell(ri, 6).alignment = al("left","center")
    ws_db.cell(ri, 6).fill = fl(C_LGRAY if ri%2==0 else C_WHITE)
    ws_db.cell(ri, 6).border = bd_btm()

# Savings target display
ws_db.merge_cells("F15:I15")
ws_db["F15"] = "🎯  Savings Target (20% of income):"
ws_db["F15"].font = fn(bold=True, sz=10, col=C_HEADER)
ws_db["F15"].fill = fl(C_BG)

ws_db.merge_cells("F16:G16")
ws_db["F16"] = "=R9"
ws_db["F16"].number_format = "#,##0.00"
ws_db["F16"].font = fn(bold=True, sz=14, col=C_GREEN)
ws_db["F16"].alignment = al("left","center")
ws_db["F16"].fill = fl(C_BG)

ws_db.merge_cells("H16:I16")
ws_db["H16"] = "=R10"
ws_db["H16"].font = fn(bold=True, sz=10)
ws_db["H16"].alignment = al("left","center")
ws_db["H16"].fill = fl(C_BG)

# ── 12-MONTH TREND TABLE (rows 20-34, cols A-G) ───────────────────────────────
ws_db.row_dimensions[19].height = 14
ws_db.merge_cells("A20:G20")
ws_db["A20"] = "📈  12-Month Income & Expense Trend"
ws_db["A20"].font = fn(bold=True, sz=12, col=C_HEADER)
ws_db["A20"].fill = fl(C_BG)
ws_db.row_dimensions[20].height = 26

for ci, h in enumerate(["Month","Income","Expenses","Savings","Rate%","vs Prev Exp","vs Prev Sav"], 1):
    hdr(ws_db.cell(21, ci), h, bg=C_HEADER, sz=9)

for ri, mon_row in enumerate(range(4, 16), 22):
    ws_db.cell(ri, 1).value = f"='Monthly Summary'!A{mon_row}"
    ws_db.cell(ri, 2).value = f"='Monthly Summary'!B{mon_row}"
    ws_db.cell(ri, 2).number_format = "#,##0"
    ws_db.cell(ri, 3).value = f"='Monthly Summary'!C{mon_row}"
    ws_db.cell(ri, 3).number_format = "#,##0"
    ws_db.cell(ri, 4).value = f"='Monthly Summary'!D{mon_row}"
    ws_db.cell(ri, 4).number_format = "#,##0"
    ws_db.cell(ri, 5).value = f"='Monthly Summary'!E{mon_row}"
    ws_db.cell(ri, 5).number_format = "0%"
    if ri > 22:
        ws_db.cell(ri, 6).value = f"=C{ri}-C{ri-1}"
        ws_db.cell(ri, 6).number_format = "+#,##0;-#,##0;-"
        ws_db.cell(ri, 7).value = f"=D{ri}-D{ri-1}"
        ws_db.cell(ri, 7).number_format = "+#,##0;-#,##0;-"
    for c in range(1, 8):
        ws_db.cell(ri, c).font = fn(sz=9)
        ws_db.cell(ri, c).alignment = al("center" if c>1 else "left","center")
        ws_db.cell(ri, c).border = bd_btm()
        ws_db.cell(ri, c).fill = fl(C_LGRAY if (ri-22)%2==0 else C_WHITE)

# CF: expense trend col 6 (green if spending fell)
ws_db.conditional_formatting.add("F23:F33",
    ColorScaleRule(start_type="percentile", start_value=0,  start_color="D8F3DC",
                   mid_type="percentile",   mid_value=50,   mid_color="FFFFFF",
                   end_type="percentile",   end_value=100,  end_color="FFE5E5"))
# CF: savings trend col 7 (green if savings rose)
ws_db.conditional_formatting.add("G23:G33",
    ColorScaleRule(start_type="percentile", start_value=0,  start_color="FFE5E5",
                   mid_type="percentile",   mid_value=50,   mid_color="FFFFFF",
                   end_type="percentile",   end_value=100,  end_color="D8F3DC"))

# ── PIE CHART data helper (rows 50-57, cols A-B, hidden) ─────────────────────
ws_db.cell(50, 1, "Category").font = fn(sz=8, col="AAAAAA")
ws_db.cell(50, 2, "Spend").font    = fn(sz=8, col="AAAAAA")
for pi, cat in enumerate(expense_cats, 51):
    ws_db.cell(pi, 1, cat).font = fn(sz=8, col="AAAAAA")
    ws_db.cell(pi, 2).value = f"=R{11+(pi-51)}"
    ws_db.cell(pi, 2).number_format = "#,##0.00"
    ws_db.cell(pi, 2).font = fn(sz=8, col="AAAAAA")

# ── CHARTS ────────────────────────────────────────────────────────────────────

# 1. Clustered bar: Income vs Expenses by month
bar = BarChart()
bar.type = "col"; bar.grouping = "clustered"
bar.title = "Monthly Income vs Expenses (SGD)"
bar.style = 10; bar.width = 18; bar.height = 12
cats_ref = Reference(ws_db, min_col=1, min_row=22, max_row=33)
bar.add_data(Reference(ws_db, min_col=2, min_row=21, max_row=33), titles_from_data=True)
bar.add_data(Reference(ws_db, min_col=3, min_row=21, max_row=33), titles_from_data=True)
bar.set_categories(cats_ref)
bar.series[0].graphicalProperties.solidFill = "2E86AB"
bar.series[1].graphicalProperties.solidFill = "C1121F"
ws_db.add_chart(bar, "I20")

# 2. Line: Savings trend
line = LineChart()
line.title = "Monthly Savings Trend"; line.style = 10
line.width = 18; line.height = 12
line.add_data(Reference(ws_db, min_col=4, min_row=21, max_row=33), titles_from_data=True)
line.set_categories(cats_ref)
line.series[0].graphicalProperties.line.solidFill = "2D6A4F"
line.series[0].graphicalProperties.line.width = 20000
ws_db.add_chart(line, "I36")

# 3. Pie: Category breakdown
pie = PieChart()
pie.title = "Expense Category Breakdown"; pie.style = 10
pie.width = 16; pie.height = 14
pie.add_data(Reference(ws_db, min_col=2, min_row=50, max_row=57), titles_from_data=True)
pie.set_categories(Reference(ws_db, min_col=1, min_row=51, max_row=57))
ws_db.add_chart(pie, "A36")

col_widths(ws_db, {
    "A":14,"B":11,"C":12,"D":11,"E":9,"F":12,"G":12,
    "H":2,"I":13,"J":13,"K":13,"L":13,"M":13,"N":2
})

# ─────────────────────────────────────────────────────────────────────────────
# REORDER SHEETS & SAVE
# ─────────────────────────────────────────────────────────────────────────────
sheet_order = ["Dashboard","Transactions","Budget Plan","Monthly Summary",
               "Weekly Summary","Forecasting","Exchange Rates","Categories"]
for idx, name in enumerate(sheet_order):
    wb.move_sheet(name, offset=idx - wb.sheetnames.index(name))

wb.active = wb["Dashboard"]

OUT = "PersonalFinanceTracker.xlsx"
wb.save(OUT)
print("Saved:", OUT)
