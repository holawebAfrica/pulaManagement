#!/usr/bin/env python3
"""
Pula Financial Management Tool — workbook generator.

Builds a multi-sheet Excel workbook (also Google-Sheets compatible) that maps to
the modules of an early-stage SME financial-management course. SMEs enter their
own real transactions in simple logs; statements, budgets, ratios and the
dashboard calculate automatically.

Run:  python3 build_workbook.py
Out:  SME_Financial_Management_Tool.xlsx
"""

from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side, NamedStyle
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.utils import get_column_letter
from openpyxl.workbook.defined_name import DefinedName

# ---------------------------------------------------------------------------
# Palette & shared styles
# ---------------------------------------------------------------------------
TEAL      = "1F6F6B"   # primary header
DARK      = "0F4C4A"   # titles
GOLD      = "F2A900"   # accent (Pula gold)
INPUT     = "FFF7D6"   # cells the user fills in (light yellow)
CALC      = "E8EEF1"   # auto-calculated cells (light blue-grey)
SECTION   = "D6E4E3"   # section bands
WHITE     = "FFFFFF"
GREY      = "6B7280"
GOOD      = "DCFCE7"
WARN      = "FEF3C7"

CURRENCY_FMT = '#,##0.00'
PCT_FMT      = '0.0%'
DATE_FMT     = 'yyyy-mm-dd'

thin = Side(style="thin", color="C9D4D3")
BORDER = Border(left=thin, right=thin, top=thin, bottom=thin)

MAX_ROWS = 300  # capacity of each transaction log


def fill(hex_):
    return PatternFill("solid", fgColor=hex_)


def style_title(cell, text, size=16):
    cell.value = text
    cell.font = Font(bold=True, size=size, color=WHITE)
    cell.fill = fill(DARK)
    cell.alignment = Alignment(vertical="center", horizontal="left", indent=1)


def style_header(cell, text):
    cell.value = text
    cell.font = Font(bold=True, color=WHITE, size=11)
    cell.fill = fill(TEAL)
    cell.alignment = Alignment(vertical="center", horizontal="center", wrap_text=True)
    cell.border = BORDER


def style_section(cell, text):
    cell.value = text
    cell.font = Font(bold=True, color=DARK, size=12)
    cell.fill = fill(SECTION)


def label(cell, text, bold=False):
    cell.value = text
    cell.font = Font(bold=bold, color=DARK)
    cell.alignment = Alignment(vertical="center", horizontal="left")


def note(cell, text):
    cell.value = text
    cell.font = Font(italic=True, color=GREY, size=9)
    cell.alignment = Alignment(vertical="center", wrap_text=True)


def input_cell(cell, fmt=None):
    cell.fill = fill(INPUT)
    cell.border = BORDER
    cell.font = Font(color="000000")
    if fmt:
        cell.number_format = fmt


def calc_cell(cell, fmt=None, bold=False):
    cell.fill = fill(CALC)
    cell.border = BORDER
    cell.font = Font(color=DARK, bold=bold)
    if fmt:
        cell.number_format = fmt


def set_widths(ws, widths):
    for col, w in widths.items():
        ws.column_dimensions[col].width = w


MONTHS = ["Jan", "Feb", "Mar", "Apr", "May", "Jun",
          "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"]

# Category master lists (used for dropdowns and report rows)
INCOME_CATEGORIES = ["Product sales", "Service income", "Other income"]
COGS_CATEGORIES   = ["Raw materials", "Stock/Inventory purchases", "Direct labour",
                     "Packaging", "Delivery to customer"]
OPEX_CATEGORIES   = ["Rent", "Salaries & wages", "Electricity & water", "Airtime & data",
                     "Transport & fuel", "Marketing", "Bank charges", "Loan interest",
                     "Repairs & maintenance", "Stationery", "Licenses & permits", "Other"]


# ---------------------------------------------------------------------------
wb = Workbook()


# =====================  0. START HERE  =====================================
def build_start(ws):
    ws.sheet_view.showGridLines = False
    set_widths(ws, {"A": 2, "B": 30, "C": 70, "D": 18})
    ws.merge_cells("B2:D2")
    style_title(ws["B2"], "PULA — Financial Management Tool for Small Businesses", 16)
    ws.row_dimensions[2].height = 28

    ws.merge_cells("B4:D4")
    note(ws["B4"], "A hands-on workbook to use alongside your financial-management course. "
                   "Enter your own real business numbers and watch your reports build themselves.")
    ws.row_dimensions[4].height = 30

    style_section(ws["B6"], "How to use this workbook")
    ws.merge_cells("B6:D6")
    steps = [
        "1.  Start on the 'Business Profile' tab and fill in your business details.",
        "2.  Every day/week, record money IN on 'Income Log' and money OUT on 'Expense Log'.",
        "3.  The reports (Cash Flow, Profit & Loss, Balance Sheet, Dashboard) update automatically.",
        "4.  Yellow cells = you type here.   Blue cells = calculated for you (don't type over them).",
        "5.  Work through one tab per course module — the index below shows which is which.",
    ]
    r = 7
    for s in steps:
        ws.merge_cells(f"B{r}:D{r}")
        label(ws[f"B{r}"], s)
        r += 1

    r += 1
    style_section(ws[f"B{r}"], "Course module index")
    ws.merge_cells(f"B{r}:D{r}")
    r += 1
    style_header(ws[f"B{r}"], "Tab")
    style_header(ws[f"C{r}"], "What it teaches / does")
    style_header(ws[f"D{r}"], "Module")
    index = [
        ("Business Profile",  "Set up your business, currency and reporting year. Separating business from personal money.", "Getting started"),
        ("Income Log",        "Record every sale / money received. The habit of bookkeeping.", "Record keeping"),
        ("Expense Log",       "Record every cost. Fixed vs variable, COGS vs operating costs.", "Record keeping"),
        ("Products & Pricing","Work out your true unit cost and a price that makes a profit.", "Costing & pricing"),
        ("Break-even",        "How many sales you need just to cover your costs.", "Break-even analysis"),
        ("Cash Flow",         "Track and forecast cash in vs cash out, month by month.", "Cash flow management"),
        ("Profit & Loss",     "See if the business is actually making a profit.", "Income statement"),
        ("Balance Sheet",     "What you own vs what you owe at a point in time.", "Balance sheet"),
        ("Budget vs Actual",  "Plan your year and compare against what really happened.", "Budgeting"),
        ("Loans & Debt",      "Track borrowing and calculate loan repayments.", "Financing & debt"),
        ("Savings Goals",     "Set money-aside goals and track progress.", "Saving & growth"),
        ("Dashboard",         "Your key numbers and ratios on one screen.", "Financial analysis"),
    ]
    r += 1
    for tab, desc, mod in index:
        label(ws[f"B{r}"], tab, bold=True)
        ws[f"B{r}"].fill = fill(CALC); ws[f"B{r}"].border = BORDER
        label(ws[f"C{r}"], desc); ws[f"C{r}"].border = BORDER
        ws[f"C{r}"].alignment = Alignment(wrap_text=True, vertical="center")
        label(ws[f"D{r}"], mod); ws[f"D{r}"].border = BORDER
        ws[f"D{r}"].alignment = Alignment(wrap_text=True, vertical="center")
        ws.row_dimensions[r].height = 28
        r += 1

    r += 1
    ws.merge_cells(f"B{r}:D{r}")
    note(ws[f"B{r}"], "Note: This tool is for learning and day-to-day management. It is not a "
                      "substitute for professional accounting or tax advice. For official "
                      "financial statements and tax returns, consult a qualified accountant.")
    ws.row_dimensions[r].height = 30


# =====================  1. BUSINESS PROFILE  ===============================
def build_profile(ws):
    ws.sheet_view.showGridLines = False
    set_widths(ws, {"A": 2, "B": 30, "C": 32, "D": 6, "E": 30, "F": 20})
    ws.merge_cells("B2:F2")
    style_title(ws["B2"], "Business Profile & Settings")
    ws.row_dimensions[2].height = 26
    ws.merge_cells("B3:F3")
    note(ws["B3"], "Fill in the yellow cells. Tip from the course: keep business money separate "
                   "from personal money — open a dedicated business account.")

    fields_left = [
        ("Business name", "My Business"),
        ("Owner name", ""),
        ("Type of business", "e.g. Retail / Service / Manufacturing"),
        ("Currency symbol", "P"),
        ("Currency name", "Pula (BWP)"),
        ("Financial year starts", "January"),
    ]
    r = 5
    for lbl, default in fields_left:
        label(ws[f"B{r}"], lbl, bold=True)
        input_cell(ws[f"C{r}"])
        ws[f"C{r}"] = default
        r += 1

    # Named cell for currency symbol -> B-profile C8
    wb.defined_names.add(DefinedName("CurrencySymbol", attr_text="'Business Profile'!$C$8"))

    fields_right = [
        ("Reporting year", 2026),
        ("Opening cash on hand", 0),
        ("Opening bank balance", 0),
    ]
    r2 = 5
    for lbl, default in fields_right:
        label(ws[f"E{r2}"], lbl, bold=True)
        input_cell(ws[f"F{r2}"])
        ws[f"F{r2}"] = default
        if "cash" in lbl.lower() or "bank" in lbl.lower():
            ws[f"F{r2}"].number_format = CURRENCY_FMT
        r2 += 1

    # Opening cash named ranges for cash flow
    wb.defined_names.add(DefinedName("OpeningCash", attr_text="'Business Profile'!$F$6"))
    wb.defined_names.add(DefinedName("OpeningBank", attr_text="'Business Profile'!$F$7"))

    r = 13
    style_section(ws[f"B{r}"], "Reminder: the money-management rules")
    ws.merge_cells(f"B{r}:F{r}")
    rules = [
        "Pay yourself a salary — don't just take cash from the till.",
        "Record EVERY transaction, even the small ones.",
        "Keep receipts and invoices for everything.",
        "Review your numbers at the end of every week and every month.",
        "Set money aside for tax and for emergencies before spending profit.",
    ]
    r += 1
    for rule in rules:
        ws.merge_cells(f"B{r}:F{r}")
        label(ws[f"B{r}"], "•  " + rule)
        r += 1


# ---- helpers for transaction logs -----------------------------------------
def add_list_validation(ws, items, col_letter, first_row, last_row):
    formula = '"' + ",".join(items) + '"'
    dv = DataValidation(type="list", formula1=formula, allow_blank=True)
    ws.add_data_validation(dv)
    dv.add(f"{col_letter}{first_row}:{col_letter}{last_row}")


# =====================  2. INCOME LOG  =====================================
def build_income(ws):
    ws.sheet_view.showGridLines = False
    set_widths(ws, {"A": 2, "B": 13, "C": 30, "D": 20, "E": 20, "F": 15,
                    "G": 15, "H": 12, "I": 8})
    ws.merge_cells("B2:H2")
    style_title(ws["B2"], "Income Log — money coming IN")
    ws.row_dimensions[2].height = 26
    ws.merge_cells("B3:H3")
    note(ws["B3"], "Record every sale or payment you receive. 'Received?' = has the cash "
                   "actually reached you yet (used for the cash-flow report).")

    headers = ["Date", "Description", "Category", "Customer",
               "Amount", "Payment method", "Received?", "Month"]
    hr = 5
    for i, h in enumerate(headers):
        style_header(ws.cell(row=hr, column=2 + i), h)
    ws.row_dimensions[hr].height = 24
    ws.freeze_panes = f"B{hr+1}"

    first = hr + 1
    last = hr + MAX_ROWS
    for r in range(first, last + 1):
        input_cell(ws.cell(row=r, column=2), DATE_FMT)        # B Date
        input_cell(ws.cell(row=r, column=3))                  # C Description
        input_cell(ws.cell(row=r, column=4))                  # D Category
        input_cell(ws.cell(row=r, column=5))                  # E Customer
        input_cell(ws.cell(row=r, column=6), CURRENCY_FMT)    # F Amount
        input_cell(ws.cell(row=r, column=7))                  # G Payment method
        input_cell(ws.cell(row=r, column=8))                  # H Received?
        # I Month (calculated helper)
        c = ws.cell(row=r, column=9)
        c.value = f'=IF($B{r}="","",MONTH($B{r}))'
        calc_cell(c)
        c.font = Font(color=GREY, size=9)

    add_list_validation(ws, INCOME_CATEGORIES, "D", first, last)
    add_list_validation(ws, ["Cash", "Bank transfer", "Card", "Mobile money", "Cheque"], "G", first, last)
    add_list_validation(ws, ["Yes", "No"], "H", first, last)

    # Example rows
    examples = [
        ("=DATE(CurrencyYear,1,5)", "Sold 10 loaves of bread", "Product sales", "Walk-in", 150, "Cash", "Yes"),
        ("=DATE(CurrencyYear,1,8)", "Catering for event", "Service income", "Mrs. Dube", 1200, "Bank transfer", "Yes"),
    ]
    # CurrencyYear named range
    wb.defined_names.add(DefinedName("CurrencyYear", attr_text="'Business Profile'!$F$5"))
    for j, ex in enumerate(examples):
        rr = first + j
        ws.cell(row=rr, column=2).value = ex[0]
        ws.cell(row=rr, column=3).value = ex[1] + "  (example — delete)"
        ws.cell(row=rr, column=4).value = ex[2]
        ws.cell(row=rr, column=5).value = ex[3]
        ws.cell(row=rr, column=6).value = ex[4]
        ws.cell(row=rr, column=7).value = ex[5]
        ws.cell(row=rr, column=8).value = ex[6]


# =====================  3. EXPENSE LOG  ====================================
def build_expense(ws):
    ws.sheet_view.showGridLines = False
    set_widths(ws, {"A": 2, "B": 13, "C": 30, "D": 22, "E": 18, "F": 15,
                    "G": 14, "H": 13, "I": 12, "J": 8})
    ws.merge_cells("B2:I2")
    style_title(ws["B2"], "Expense Log — money going OUT")
    ws.row_dimensions[2].height = 26
    ws.merge_cells("B3:I3")
    note(ws["B3"], "Record every cost. 'Cost type' = COGS (cost of making/buying what you sell) "
                   "or Operating (running costs). 'Paid?' = has the money actually left you yet.")

    headers = ["Date", "Description", "Category", "Supplier",
               "Amount", "Cost type", "Fixed/Variable", "Paid?", "Month"]
    hr = 5
    for i, h in enumerate(headers):
        style_header(ws.cell(row=hr, column=2 + i), h)
    ws.row_dimensions[hr].height = 24
    ws.freeze_panes = f"B{hr+1}"

    first = hr + 1
    last = hr + MAX_ROWS
    for r in range(first, last + 1):
        input_cell(ws.cell(row=r, column=2), DATE_FMT)        # B Date
        input_cell(ws.cell(row=r, column=3))                  # C Description
        input_cell(ws.cell(row=r, column=4))                  # D Category
        input_cell(ws.cell(row=r, column=5))                  # E Supplier
        input_cell(ws.cell(row=r, column=6), CURRENCY_FMT)    # F Amount
        input_cell(ws.cell(row=r, column=7))                  # G Cost type
        input_cell(ws.cell(row=r, column=8))                  # H Fixed/Variable
        input_cell(ws.cell(row=r, column=9))                  # I Paid?
        c = ws.cell(row=r, column=10)                         # J Month
        c.value = f'=IF($B{r}="","",MONTH($B{r}))'
        calc_cell(c)
        c.font = Font(color=GREY, size=9)

    add_list_validation(ws, COGS_CATEGORIES + OPEX_CATEGORIES, "D", first, last)
    add_list_validation(ws, ["COGS", "Operating"], "G", first, last)
    add_list_validation(ws, ["Fixed", "Variable"], "H", first, last)
    add_list_validation(ws, ["Yes", "No"], "I", first, last)

    examples = [
        ("=DATE(CurrencyYear,1,2)", "Flour & ingredients", "Raw materials", "Wholesaler", 400, "COGS", "Variable", "Yes"),
        ("=DATE(CurrencyYear,1,1)", "Shop rent", "Rent", "Landlord", 1500, "Operating", "Fixed", "Yes"),
    ]
    for j, ex in enumerate(examples):
        rr = first + j
        ws.cell(row=rr, column=2).value = ex[0]
        ws.cell(row=rr, column=3).value = ex[1] + "  (example — delete)"
        ws.cell(row=rr, column=4).value = ex[2]
        ws.cell(row=rr, column=5).value = ex[3]
        ws.cell(row=rr, column=6).value = ex[4]
        ws.cell(row=rr, column=7).value = ex[5]
        ws.cell(row=rr, column=8).value = ex[6]
        ws.cell(row=rr, column=9).value = ex[7]


# Range references used by reports
INC = "'Income Log'"
EXP = "'Expense Log'"
INC_AMT   = f"{INC}!$F$6:$F${5+MAX_ROWS}"
INC_MONTH = f"{INC}!$I$6:$I${5+MAX_ROWS}"
INC_CAT   = f"{INC}!$D$6:$D${5+MAX_ROWS}"
INC_RECV  = f"{INC}!$H$6:$H${5+MAX_ROWS}"
EXP_AMT   = f"{EXP}!$F$6:$F${5+MAX_ROWS}"
EXP_MONTH = f"{EXP}!$J$6:$J${5+MAX_ROWS}"
EXP_CAT   = f"{EXP}!$D$6:$D${5+MAX_ROWS}"
EXP_TYPE  = f"{EXP}!$G$6:$G${5+MAX_ROWS}"
EXP_PAID  = f"{EXP}!$I$6:$I${5+MAX_ROWS}"


# =====================  4. PRODUCTS & PRICING  =============================
def build_pricing(ws):
    ws.sheet_view.showGridLines = False
    set_widths(ws, {"A": 2, "B": 26, "C": 14, "D": 14, "E": 14, "F": 16,
                    "G": 14, "H": 16, "I": 16, "J": 14})
    ws.merge_cells("B2:I2")
    style_title(ws["B2"], "Products & Pricing — what does it really cost, what should I charge?")
    ws.row_dimensions[2].height = 26
    ws.merge_cells("B3:I3")
    note(ws["B3"], "For each product/service, enter what it costs YOU to make one unit. The tool "
                   "suggests a price from your target profit margin, and checks your actual price.")

    headers = ["Product / service", "Materials", "Labour", "Other direct",
               "Unit cost", "Target margin %", "Suggested price",
               "Your price", "Profit / unit", "Actual margin %"]
    hr = 5
    for i, h in enumerate(headers):
        style_header(ws.cell(row=hr, column=2 + i), h)
    ws.row_dimensions[hr].height = 30

    first = hr + 1
    last = hr + 25
    for r in range(first, last + 1):
        input_cell(ws.cell(row=r, column=2))                    # B name
        for col in (3, 4, 5):                                   # C,D,E inputs
            input_cell(ws.cell(row=r, column=col), CURRENCY_FMT)
        # F unit cost
        c = ws.cell(row=r, column=6); c.value = f"=SUM(C{r}:E{r})"; calc_cell(c, CURRENCY_FMT, True)
        input_cell(ws.cell(row=r, column=7), PCT_FMT)           # G target margin
        # H suggested price = cost / (1 - margin)
        c = ws.cell(row=r, column=8)
        c.value = f'=IF(OR(F{r}=0,G{r}=""),"",F{r}/(1-G{r}))'
        calc_cell(c, CURRENCY_FMT)
        input_cell(ws.cell(row=r, column=9), CURRENCY_FMT)      # I your price
        # J profit/unit
        c = ws.cell(row=r, column=10); c.value = f'=IF(I{r}="","",I{r}-F{r})'; calc_cell(c, CURRENCY_FMT)
        # K actual margin
        c = ws.cell(row=r, column=11)
        c.value = f'=IF(OR(I{r}="",I{r}=0),"",(I{r}-F{r})/I{r})'
        calc_cell(c, PCT_FMT)

    ws.cell(row=first, column=2).value = "Loaf of bread (example)"
    ws.cell(row=first, column=3).value = 6
    ws.cell(row=first, column=4).value = 3
    ws.cell(row=first, column=5).value = 1
    ws.cell(row=first, column=7).value = 0.35
    ws.cell(row=first, column=9).value = 15

    r = last + 2
    ws.merge_cells(f"B{r}:I{r}")
    note(ws[f"B{r}"], "Key idea: PRICE must cover unit cost AND a profit margin. "
                      "Margin % = profit ÷ selling price. If your actual margin is lower than "
                      "your target, raise the price or cut the cost.")


# =====================  5. BREAK-EVEN  =====================================
def build_breakeven(ws):
    ws.sheet_view.showGridLines = False
    set_widths(ws, {"A": 2, "B": 40, "C": 20, "D": 4, "E": 44, "F": 20})
    ws.merge_cells("B2:F2")
    style_title(ws["B2"], "Break-even — how much must I sell to cover my costs?")
    ws.row_dimensions[2].height = 26
    ws.merge_cells("B3:F3")
    note(ws["B3"], "Break-even is the point where you make neither profit nor loss. "
                   "Below it you lose money; above it you make profit.")

    rows = [
        ("Average selling price per unit", 15, CURRENCY_FMT, True),
        ("Average variable cost per unit", 10, CURRENCY_FMT, True),
        ("Contribution per unit", "=C5-C6", CURRENCY_FMT, False),
        ("Total fixed costs per month", 4500, CURRENCY_FMT, True),
    ]
    r = 5
    for lbl, val, fmt, is_input in rows:
        label(ws[f"B{r}"], lbl, bold=True)
        c = ws[f"C{r}"]; c.value = val
        if is_input:
            input_cell(c, fmt)
        else:
            calc_cell(c, fmt, True)
        r += 1

    style_section(ws["B10"], "Results")
    ws.merge_cells("B10:C10")
    label(ws["B11"], "Break-even (units per month)", bold=True)
    c = ws["C11"]; c.value = '=IF(C7<=0,"check prices",ROUNDUP(C8/C7,0))'; calc_cell(c, '#,##0', True)
    label(ws["B12"], "Break-even (sales value per month)", bold=True)
    c = ws["C12"]; c.value = '=IF(C7<=0,"check prices",C11*C5)'; calc_cell(c, CURRENCY_FMT, True)
    label(ws["B13"], "Contribution margin ratio", bold=True)
    c = ws["C13"]; c.value = '=IF(C5=0,"",C7/C5)'; calc_cell(c, PCT_FMT, True)

    # Right side: profit target
    style_section(ws["E5"], "Bonus: hit a profit target")
    ws.merge_cells("E5:F5")
    label(ws["E6"], "Desired monthly profit", bold=True)
    input_cell(ws["F6"], CURRENCY_FMT); ws["F6"] = 3000
    label(ws["E7"], "Units needed for that profit", bold=True)
    c = ws["F7"]; c.value = '=IF(C7<=0,"check prices",ROUNDUP((C8+F6)/C7,0))'; calc_cell(c, '#,##0', True)
    label(ws["E8"], "Sales value needed", bold=True)
    c = ws["F8"]; c.value = '=IF(C7<=0,"check prices",F7*C5)'; calc_cell(c, CURRENCY_FMT, True)

    ws.merge_cells("E10:F13")
    note(ws["E10"], "Formula: Break-even units = Fixed costs ÷ (Price − Variable cost per unit). "
                    "The bottom part is your 'contribution' — what each sale contributes "
                    "towards covering fixed costs and then profit.")


# =====================  6. CASH FLOW  ======================================
def build_cashflow(ws):
    ws.sheet_view.showGridLines = False
    widths = {"A": 2, "B": 30}
    for i in range(12):
        widths[get_column_letter(3 + i)] = 11
    widths[get_column_letter(15)] = 13  # total col O
    set_widths(ws, widths)
    ws.merge_cells("B2:O2")
    style_title(ws["B2"], "Cash Flow — actual cash in and out, month by month")
    ws.row_dimensions[2].height = 26
    ws.merge_cells("B3:O3")
    note(ws["B3"], "This uses only money actually received/paid (Received?/Paid? = Yes). "
                   "Watch the closing balance — a profitable business can still run out of cash!")

    hr = 5
    style_header(ws.cell(row=hr, column=2), "Cash flow")
    for i, m in enumerate(MONTHS):
        style_header(ws.cell(row=hr, column=3 + i), m)
    style_header(ws.cell(row=hr, column=15), "Year")

    def row_label(r, text, bold=True, section=False):
        if section:
            style_section(ws.cell(row=r, column=2), text)
        else:
            label(ws.cell(row=r, column=2), text, bold=bold)

    # Opening balance
    r_open, r_in, r_out, r_net, r_close = 6, 7, 8, 9, 10
    row_label(r_open, "Opening cash balance")
    row_label(r_in, "Cash received (in)")
    row_label(r_out, "Cash paid (out)")
    row_label(r_net, "Net cash movement", bold=True)
    row_label(r_close, "Closing cash balance", bold=True)

    for i in range(12):
        col = 3 + i
        cl = get_column_letter(col)
        m = i + 1
        # opening = previous closing, first month = opening cash + bank
        c = ws.cell(row=r_open, column=col)
        if i == 0:
            c.value = "=OpeningCash+OpeningBank"
        else:
            c.value = f"={get_column_letter(col-1)}{r_close}"
        calc_cell(c, CURRENCY_FMT)
        # cash in (received = Yes)
        c = ws.cell(row=r_in, column=col)
        c.value = f'=SUMIFS({INC_AMT},{INC_MONTH},{m},{INC_RECV},"Yes")'
        calc_cell(c, CURRENCY_FMT)
        # cash out (paid = Yes)
        c = ws.cell(row=r_out, column=col)
        c.value = f'=SUMIFS({EXP_AMT},{EXP_MONTH},{m},{EXP_PAID},"Yes")'
        calc_cell(c, CURRENCY_FMT)
        # net
        c = ws.cell(row=r_net, column=col)
        c.value = f"={cl}{r_in}-{cl}{r_out}"
        calc_cell(c, CURRENCY_FMT, True)
        # close
        c = ws.cell(row=r_close, column=col)
        c.value = f"={cl}{r_open}+{cl}{r_net}"
        calc_cell(c, CURRENCY_FMT, True)

    # Year totals (col O = 15)
    for r in (r_in, r_out, r_net):
        c = ws.cell(row=r, column=15)
        c.value = f"=SUM(C{r}:N{r})"
        calc_cell(c, CURRENCY_FMT, True)
    ws.cell(row=r_close, column=15).value = f"=N{r_close}"
    calc_cell(ws.cell(row=r_close, column=15), CURRENCY_FMT, True)

    ws.merge_cells("B12:O12")
    note(ws["B12"], "If a closing balance goes negative, you will run short of cash that month — "
                    "plan ahead: chase unpaid invoices, delay a purchase, or arrange financing.")


# =====================  7. PROFIT & LOSS  ==================================
def build_pl(ws):
    ws.sheet_view.showGridLines = False
    widths = {"A": 2, "B": 30}
    for i in range(12):
        widths[get_column_letter(3 + i)] = 11
    widths[get_column_letter(15)] = 13
    set_widths(ws, widths)
    ws.merge_cells("B2:O2")
    style_title(ws["B2"], "Profit & Loss (Income Statement) — am I making a profit?")
    ws.row_dimensions[2].height = 26
    ws.merge_cells("B3:O3")
    note(ws["B3"], "Counts all income and expenses by date (whether paid yet or not). "
                   "Revenue − Cost of goods = Gross profit. Minus operating costs = Net profit.")

    hr = 5
    style_header(ws.cell(row=hr, column=2), "Profit & Loss")
    for i, m in enumerate(MONTHS):
        style_header(ws.cell(row=hr, column=3 + i), m)
    style_header(ws.cell(row=hr, column=15), "Year")

    r = 6
    def monthly(formula_for_month, fmt=CURRENCY_FMT, bold=False, total=True):
        nonlocal r
        for i in range(12):
            col = 3 + i
            c = ws.cell(row=r, column=col)
            c.value = formula_for_month(i + 1)
            calc_cell(c, fmt, bold)
        if total:
            c = ws.cell(row=r, column=15)
            c.value = f"=SUM(C{r}:N{r})"
            calc_cell(c, fmt, True)
        cur = r
        r += 1
        return cur

    # Revenue
    label(ws.cell(row=r, column=2), "Revenue (sales)", bold=True)
    r_rev = monthly(lambda m: f"=SUMIFS({INC_AMT},{INC_MONTH},{m})", bold=True)

    label(ws.cell(row=r, column=2), "Cost of goods sold (COGS)", bold=True)
    r_cogs = monthly(lambda m: f'=SUMIFS({EXP_AMT},{EXP_MONTH},{m},{EXP_TYPE},"COGS")', bold=True)

    label(ws.cell(row=r, column=2), "Gross profit", bold=True)
    rr = r
    for i in range(12):
        col = 3 + i; cl = get_column_letter(col)
        c = ws.cell(row=r, column=col); c.value = f"={cl}{r_rev}-{cl}{r_cogs}"; calc_cell(c, CURRENCY_FMT, True)
    ws.cell(row=r, column=15).value = f"=SUM(C{r}:N{r})"; calc_cell(ws.cell(row=r, column=15), CURRENCY_FMT, True)
    r_gp = r; r += 1

    label(ws.cell(row=r, column=2), "Gross margin %")
    for i in range(12):
        col = 3 + i; cl = get_column_letter(col)
        c = ws.cell(row=r, column=col)
        c.value = f'=IF({cl}{r_rev}=0,"",{cl}{r_gp}/{cl}{r_rev})'
        calc_cell(c, PCT_FMT)
    c = ws.cell(row=r, column=15); c.value = f'=IF(O{r_rev}=0,"",O{r_gp}/O{r_rev})'; calc_cell(c, PCT_FMT)
    r += 1

    # Operating expenses (section)
    style_section(ws.cell(row=r, column=2), "Operating expenses")
    r += 1
    opex_first = r
    for cat in OPEX_CATEGORIES:
        label(ws.cell(row=r, column=2), "   " + cat)
        for i in range(12):
            col = 3 + i; m = i + 1
            c = ws.cell(row=r, column=col)
            c.value = f'=SUMIFS({EXP_AMT},{EXP_MONTH},{m},{EXP_TYPE},"Operating",{EXP_CAT},"{cat}")'
            calc_cell(c, CURRENCY_FMT)
        c = ws.cell(row=r, column=15); c.value = f"=SUM(C{r}:N{r})"; calc_cell(c, CURRENCY_FMT)
        r += 1
    opex_last = r - 1

    label(ws.cell(row=r, column=2), "Total operating expenses", bold=True)
    for i in range(12):
        col = 3 + i; cl = get_column_letter(col)
        c = ws.cell(row=r, column=col); c.value = f"=SUM({cl}{opex_first}:{cl}{opex_last})"; calc_cell(c, CURRENCY_FMT, True)
    ws.cell(row=r, column=15).value = f"=SUM(C{r}:N{r})"; calc_cell(ws.cell(row=r, column=15), CURRENCY_FMT, True)
    r_opex = r; r += 1

    label(ws.cell(row=r, column=2), "NET PROFIT / (LOSS)", bold=True)
    for i in range(12):
        col = 3 + i; cl = get_column_letter(col)
        c = ws.cell(row=r, column=col); c.value = f"={cl}{r_gp}-{cl}{r_opex}"
        calc_cell(c, CURRENCY_FMT, True); c.fill = fill(GOOD)
    c = ws.cell(row=r, column=15); c.value = f"=O{r_gp}-O{r_opex}"; calc_cell(c, CURRENCY_FMT, True); c.fill = fill(GOOD)
    r_net = r; r += 1

    label(ws.cell(row=r, column=2), "Net margin %")
    for i in range(12):
        col = 3 + i; cl = get_column_letter(col)
        c = ws.cell(row=r, column=col); c.value = f'=IF({cl}{r_rev}=0,"",{cl}{r_net}/{cl}{r_rev})'; calc_cell(c, PCT_FMT)
    c = ws.cell(row=r, column=15); c.value = f'=IF(O{r_rev}=0,"",O{r_net}/O{r_rev})'; calc_cell(c, PCT_FMT)

    # Save key cells for dashboard
    ws._refs = {"rev": r_rev, "cogs": r_cogs, "gp": r_gp, "opex": r_opex, "net": r_net}
    return ws._refs


# =====================  8. BALANCE SHEET  ==================================
def build_balance(ws):
    ws.sheet_view.showGridLines = False
    set_widths(ws, {"A": 2, "B": 38, "C": 20, "D": 4, "E": 38, "F": 20})
    ws.merge_cells("B2:F2")
    style_title(ws["B2"], "Balance Sheet — what I own vs what I owe")
    ws.row_dimensions[2].height = 26
    ws.merge_cells("B3:F3")
    note(ws["B3"], "A snapshot on one date. Assets = Liabilities + Owner's equity. "
                   "Fill the yellow cells with your balances as at the reporting date.")

    # ASSETS
    style_section(ws["B5"], "ASSETS (what I own)")
    ws.merge_cells("B5:C5")
    assets = ["Cash on hand", "Money in bank", "Money owed to me (debtors)",
              "Stock / inventory value", "Equipment & tools", "Vehicles",
              "Property", "Other assets"]
    r = 6
    a_first = r
    for a in assets:
        label(ws[f"B{r}"], a)
        input_cell(ws[f"C{r}"], CURRENCY_FMT); ws[f"C{r}"] = 0
        r += 1
    a_last = r - 1
    label(ws[f"B{r}"], "TOTAL ASSETS", bold=True)
    c = ws[f"C{r}"]; c.value = f"=SUM(C{a_first}:C{a_last})"; calc_cell(c, CURRENCY_FMT, True)
    r_assets = r

    # LIABILITIES
    style_section(ws["E5"], "LIABILITIES (what I owe)")
    ws.merge_cells("E5:F5")
    liabs = ["Suppliers I owe (creditors)", "Bank loan", "Other loans",
             "Tax owed", "Other money owed"]
    r = 6
    l_first = r
    for l in liabs:
        label(ws[f"E{r}"], l)
        input_cell(ws[f"F{r}"], CURRENCY_FMT); ws[f"F{r}"] = 0
        r += 1
    l_last = r - 1
    label(ws[f"E{r}"], "TOTAL LIABILITIES", bold=True)
    c = ws[f"F{r}"]; c.value = f"=SUM(F{l_first}:F{l_last})"; calc_cell(c, CURRENCY_FMT, True)
    r_liab = r

    # EQUITY
    r2 = r_liab + 2
    style_section(ws[f"E{r2}"], "OWNER'S EQUITY")
    ws.merge_cells(f"E{r2}:F{r2}")
    label(ws[f"E{r2+1}"], "Owner's equity (Assets − Liabilities)", bold=True)
    c = ws[f"F{r2+1}"]; c.value = f"=C{r_assets}-F{r_liab}"; calc_cell(c, CURRENCY_FMT, True)
    label(ws[f"E{r2+2}"], "Check: Assets = Liab + Equity")
    c = ws[f"F{r2+2}"]; c.value = f'=IF(C{r_assets}=F{r_liab}+F{r2+1},"Balanced ✓","Check figures")'
    calc_cell(c)

    ws._refs = {"assets": r_assets, "liab": r_liab, "equity": r2 + 1,
                "cash_row": a_first, "bank_row": a_first + 1,
                "debtors_row": a_first + 2, "stock_row": a_first + 3}
    return ws._refs


# =====================  9. BUDGET VS ACTUAL  ===============================
def build_budget(ws, pl_refs):
    ws.sheet_view.showGridLines = False
    set_widths(ws, {"A": 2, "B": 32, "C": 18, "D": 18, "E": 18, "F": 14})
    ws.merge_cells("B2:F2")
    style_title(ws["B2"], "Budget vs Actual — plan the year, then compare")
    ws.row_dimensions[2].height = 26
    ws.merge_cells("B3:F3")
    note(ws["B3"], "Set your annual budget (plan) in the yellow column. 'Actual' pulls from your "
                   "real logs via the Profit & Loss tab. 'Variance' shows the difference.")

    hr = 5
    for i, h in enumerate(["Item", "Annual budget", "Actual (this year)", "Variance", "Used %"]):
        style_header(ws.cell(row=hr, column=2 + i), h)

    PL = "'Profit & Loss'"
    rows = [
        ("Revenue (sales)", f"={PL}!O{pl_refs['rev']}"),
        ("Cost of goods sold", f"={PL}!O{pl_refs['cogs']}"),
        ("Gross profit", f"={PL}!O{pl_refs['gp']}"),
        ("Operating expenses", f"={PL}!O{pl_refs['opex']}"),
        ("Net profit", f"={PL}!O{pl_refs['net']}"),
    ]
    r = hr + 1
    for name, actual in rows:
        label(ws[f"B{r}"], name, bold=True)
        input_cell(ws[f"C{r}"], CURRENCY_FMT); ws[f"C{r}"] = 0     # budget
        c = ws[f"D{r}"]; c.value = actual; calc_cell(c, CURRENCY_FMT)  # actual
        c = ws[f"E{r}"]; c.value = f"=D{r}-C{r}"; calc_cell(c, CURRENCY_FMT, True)  # variance
        c = ws[f"F{r}"]; c.value = f'=IF(C{r}=0,"",D{r}/C{r})'; calc_cell(c, PCT_FMT)  # used %
        r += 1

    r += 1
    ws.merge_cells(f"B{r}:F{r}")
    note(ws[f"B{r}"], "For costs, a positive variance means you spent MORE than planned. "
                      "For revenue/profit, a positive variance is GOOD (you beat the plan).")


# =====================  10. LOANS & DEBT  ==================================
def build_loans(ws):
    ws.sheet_view.showGridLines = False
    set_widths(ws, {"A": 2, "B": 22, "C": 16, "D": 14, "E": 14, "F": 16,
                    "G": 16, "H": 16})
    ws.merge_cells("B2:H2")
    style_title(ws["B2"], "Loans & Debt — track borrowing and repayments")
    ws.row_dimensions[2].height = 26
    ws.merge_cells("B3:H3")
    note(ws["B3"], "List your loans. The monthly repayment is calculated for you. "
                   "Understand the difference between the amount borrowed and the total you repay.")

    hr = 5
    headers = ["Loan / lender", "Amount borrowed", "Annual interest %",
               "Term (months)", "Monthly repayment", "Total repaid", "Total interest"]
    for i, h in enumerate(headers):
        style_header(ws.cell(row=hr, column=2 + i), h)
    ws.row_dimensions[hr].height = 30

    first = hr + 1
    last = hr + 12
    for r in range(first, last + 1):
        input_cell(ws.cell(row=r, column=2))                     # B name
        input_cell(ws.cell(row=r, column=3), CURRENCY_FMT)       # C amount
        input_cell(ws.cell(row=r, column=4), PCT_FMT)            # D rate
        input_cell(ws.cell(row=r, column=5), '#,##0')            # E term
        # F monthly payment via PMT
        c = ws.cell(row=r, column=6)
        c.value = (f'=IF(OR(C{r}="",E{r}=""),"",'
                   f'IF(D{r}=0,C{r}/E{r},PMT(D{r}/12,E{r},-C{r})))')
        calc_cell(c, CURRENCY_FMT, True)
        # G total repaid
        c = ws.cell(row=r, column=7); c.value = f'=IF(F{r}="","",F{r}*E{r})'; calc_cell(c, CURRENCY_FMT)
        # H total interest
        c = ws.cell(row=r, column=8); c.value = f'=IF(G{r}="","",G{r}-C{r})'; calc_cell(c, CURRENCY_FMT)

    ws.cell(row=first, column=2).value = "Example micro-loan"
    ws.cell(row=first, column=3).value = 10000
    ws.cell(row=first, column=4).value = 0.18
    ws.cell(row=first, column=5).value = 12

    r = last + 2
    ws.merge_cells(f"B{r}:H{r}")
    note(ws[f"B{r}"], "Lesson: borrowing has a cost. 'Total interest' is what the loan costs you "
                      "on top of what you borrowed. Only borrow when the money will earn you more "
                      "than the interest you pay.")


# =====================  11. SAVINGS GOALS  =================================
def build_savings(ws):
    ws.sheet_view.showGridLines = False
    set_widths(ws, {"A": 2, "B": 26, "C": 16, "D": 16, "E": 18, "F": 16, "G": 14})
    ws.merge_cells("B2:G2")
    style_title(ws["B2"], "Savings Goals — set money aside on purpose")
    ws.row_dimensions[2].height = 26
    ws.merge_cells("B3:G3")
    note(ws["B3"], "Saving is a habit, not what's left over. Set goals (emergency fund, new "
                   "equipment, tax) and track your progress.")

    hr = 5
    headers = ["Goal", "Target amount", "Saved so far",
               "Monthly saving", "Still needed", "Months to go", "Progress"]
    for i, h in enumerate(headers):
        style_header(ws.cell(row=hr, column=2 + i), h)
    ws.row_dimensions[hr].height = 26

    first = hr + 1
    last = hr + 10
    for r in range(first, last + 1):
        input_cell(ws.cell(row=r, column=2))                     # goal
        input_cell(ws.cell(row=r, column=3), CURRENCY_FMT)       # target
        input_cell(ws.cell(row=r, column=4), CURRENCY_FMT)       # saved
        input_cell(ws.cell(row=r, column=5), CURRENCY_FMT)       # monthly
        c = ws.cell(row=r, column=6); c.value = f'=IF(C{r}="","",MAX(C{r}-D{r},0))'; calc_cell(c, CURRENCY_FMT)
        c = ws.cell(row=r, column=7)
        c.value = f'=IF(OR(E{r}="",E{r}=0),"",ROUNDUP(F{r}/E{r},0))'; calc_cell(c, '#,##0')
        c = ws.cell(row=r, column=8); c.value = f'=IF(OR(C{r}="",C{r}=0),"",MIN(D{r}/C{r},1))'; calc_cell(c, PCT_FMT)

    ws.cell(row=first, column=2).value = "Emergency fund (example)"
    ws.cell(row=first, column=3).value = 12000
    ws.cell(row=first, column=4).value = 3000
    ws.cell(row=first, column=5).value = 1000


# =====================  12. DASHBOARD  =====================================
def build_dashboard(ws, pl_refs, bs_refs):
    ws.sheet_view.showGridLines = False
    set_widths(ws, {"A": 2, "B": 36, "C": 22, "D": 6, "E": 36, "F": 22})
    ws.merge_cells("B2:F2")
    style_title(ws["B2"], "Dashboard — your key numbers at a glance")
    ws.row_dimensions[2].height = 26
    ws.merge_cells("B3:F3")
    note(ws["B3"], "Everything here is calculated from your other tabs. Review it every month.")

    PL = "'Profit & Loss'"
    BS = "'Balance Sheet'"
    CF = "'Cash Flow'"

    style_section(ws["B5"], "Performance (this year)")
    ws.merge_cells("B5:C5")
    perf = [
        ("Total revenue", f"={PL}!O{pl_refs['rev']}", CURRENCY_FMT),
        ("Total cost of goods sold", f"={PL}!O{pl_refs['cogs']}", CURRENCY_FMT),
        ("Gross profit", f"={PL}!O{pl_refs['gp']}", CURRENCY_FMT),
        ("Total operating expenses", f"={PL}!O{pl_refs['opex']}", CURRENCY_FMT),
        ("Net profit / (loss)", f"={PL}!O{pl_refs['net']}", CURRENCY_FMT),
        ("Gross margin %", f'=IF({PL}!O{pl_refs["rev"]}=0,"",{PL}!O{pl_refs["gp"]}/{PL}!O{pl_refs["rev"]})', PCT_FMT),
        ("Net margin %", f'=IF({PL}!O{pl_refs["rev"]}=0,"",{PL}!O{pl_refs["net"]}/{PL}!O{pl_refs["rev"]})', PCT_FMT),
    ]
    r = 6
    for lbl, f, fmt in perf:
        label(ws[f"B{r}"], lbl, bold=True)
        c = ws[f"C{r}"]; c.value = f; calc_cell(c, fmt, True)
        r += 1

    style_section(ws["E5"], "Position & health")
    ws.merge_cells("E5:F5")
    health = [
        ("Total assets", f"={BS}!C{bs_refs['assets']}", CURRENCY_FMT),
        ("Total liabilities", f"={BS}!F{bs_refs['liab']}", CURRENCY_FMT),
        ("Owner's equity", f"={BS}!F{bs_refs['equity']}", CURRENCY_FMT),
        ("Cash + bank now",
         f"={BS}!C{bs_refs['cash_row']}+{BS}!C{bs_refs['bank_row']}", CURRENCY_FMT),
        ("Current ratio (liquidity)",
         f'=IF({BS}!F{bs_refs["liab"]}=0,"n/a",'
         f'({BS}!C{bs_refs["cash_row"]}+{BS}!C{bs_refs["bank_row"]}+'
         f'{BS}!C{bs_refs["debtors_row"]}+{BS}!C{bs_refs["stock_row"]})/{BS}!F{bs_refs["liab"]})', '0.00'),
        ("Year-end cash balance", f"={CF}!O10", CURRENCY_FMT),
    ]
    r = 6
    for lbl, f, fmt in health:
        label(ws[f"E{r}"], lbl, bold=True)
        c = ws[f"F{r}"]; c.value = f; calc_cell(c, fmt, True)
        r += 1

    r = 14
    style_section(ws[f"B{r}"], "What the numbers are telling you")
    ws.merge_cells(f"B{r}:F{r}")
    r += 1
    msgs = [
        (f'=IF({PL}!O{pl_refs["net"]}>=0,"✓ The business is profitable this year.",'
         f'"⚠ The business is making a loss — raise prices, lift sales, or cut costs.")'),
        (f'=IF({PL}!O{pl_refs["rev"]}=0,"Enter sales to see your margins.",'
         f'IF({PL}!O{pl_refs["gp"]}/{PL}!O{pl_refs["rev"]}<0.2,'
         f'"⚠ Gross margin is thin (<20%) — your pricing or costs need attention.",'
         f'"✓ Healthy gross margin."))'),
        (f'=IF({CF}!O10<0,"⚠ You end the year short of cash — manage cash flow carefully.",'
         f'"✓ You end the year with cash in hand.")'),
    ]
    for m in msgs:
        ws.merge_cells(f"B{r}:F{r}")
        c = ws[f"B{r}"]; c.value = m
        c.font = Font(bold=True, color=DARK); c.fill = fill(WARN); c.border = BORDER
        c.alignment = Alignment(wrap_text=True, vertical="center")
        ws.row_dimensions[r].height = 22
        r += 1


# ---------------------------------------------------------------------------
# Assemble workbook
# ---------------------------------------------------------------------------
start = wb.active
start.title = "Start Here"
build_start(start)

profile = wb.create_sheet("Business Profile")
build_profile(profile)

income = wb.create_sheet("Income Log")
build_income(income)

expense = wb.create_sheet("Expense Log")
build_expense(expense)

pricing = wb.create_sheet("Products & Pricing")
build_pricing(pricing)

be = wb.create_sheet("Break-even")
build_breakeven(be)

cf = wb.create_sheet("Cash Flow")
build_cashflow(cf)

pl = wb.create_sheet("Profit & Loss")
pl_refs = build_pl(pl)

bs = wb.create_sheet("Balance Sheet")
bs_refs = build_balance(bs)

budget = wb.create_sheet("Budget vs Actual")
build_budget(budget, pl_refs)

loans = wb.create_sheet("Loans & Debt")
build_loans(loans)

savings = wb.create_sheet("Savings Goals")
build_savings(savings)

dash = wb.create_sheet("Dashboard")
build_dashboard(dash, pl_refs, bs_refs)

# Tab colours
start.sheet_properties.tabColor = DARK
for s in (profile,):
    s.sheet_properties.tabColor = GOLD
for s in (income, expense):
    s.sheet_properties.tabColor = TEAL
for s in (pricing, be):
    s.sheet_properties.tabColor = "7C9A2E"
for s in (cf, pl, bs):
    s.sheet_properties.tabColor = "2563EB"
for s in (budget, loans, savings):
    s.sheet_properties.tabColor = "9333EA"
dash.sheet_properties.tabColor = "B91C1C"

OUT = "SME_Financial_Management_Tool.xlsx"
wb.save(OUT)
print(f"Saved {OUT} with {len(wb.sheetnames)} sheets: {wb.sheetnames}")
