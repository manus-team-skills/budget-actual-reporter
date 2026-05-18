"""
Patty & Bun Co. — Budget vs. Actual (April 2026)
All subtotals, totals, variance $, variance %, and net income are
driven by Excel cell-reference formulas — no hard-coded derived values.

Cell-type convention (font color, all backgrounds white):
  - Blue  (#0000FF) : Hardcoded input values & historical data
  - Black (#000000) : Formulas within the same worksheet
  - Green (#008000) : Links/References to other worksheets or workbooks
  - Red   (#FF0000) : Errors, warnings, or external file links

Variance columns (D, E, F) convention:
  - Font: always black (#000000)
  - Background: green (#C6EFCE) = favorable variance
                red   (#FFC7CE) = unfavorable variance
                white           = zero / neutral
  - Favorable/unfavorable is context-aware:
      Revenue rows : positive variance = good (green), negative = bad (red)
      Expense rows : positive variance = bad  (red),  negative = good (green)
"""
import openpyxl
from openpyxl.styles import PatternFill, Font, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.chart import BarChart, Reference
from openpyxl.formatting.rule import CellIsRule
import sys

# ── Palette ──────────────────────────────────────────────────────────────────
NAVY       = "000000"   # black — local formula font (#000000)
BLUE       = "0000FF"   # blue  — hardcoded input font (#0000FF)
AMBER      = "F29C38"
LIGHT_GREY = "F0F4F8"
MID_GREY   = "BCCCDC"
WHITE      = "FFFFFF"
DARK_GREY  = "334E68"
GREEN      = "008000"   # green — cross-sheet reference font (#008000)
RED        = "FF0000"   # red   — errors, warnings, external links (#FF0000)
DARK_BLUE  = "003366"   # dark blue — section headers

# Variance background fills (Excel standard traffic-light palette)
VAR_GREEN_BG = "C6EFCE"   # light green background — favorable
VAR_RED_BG   = "FFC7CE"   # light red background   — unfavorable
VAR_NEUT_BG  = WHITE      # white — zero / neutral

# All non-variance data cells use white background
WHITE_FILL      = PatternFill("solid", fgColor=WHITE)
VAR_GREEN_FILL  = PatternFill("solid", fgColor=VAR_GREEN_BG)
VAR_RED_FILL    = PatternFill("solid", fgColor=VAR_RED_BG)

def fill(h): return PatternFill("solid", fgColor=h)
def bdr():
    s = Side(style="thin", color=MID_GREY)
    return Border(left=s, right=s, top=s, bottom=s)
def aln(h="left", v="center"): return Alignment(horizontal=h, vertical=v)

# Column indices (1-based)
COL_LABEL   = 1   # A  Line Item
COL_BUDGET  = 2   # B  Budget
COL_ACTUAL  = 3   # C  Actual
COL_VAR_ABS = 4   # D  Variance ($)  = C - B
COL_VAR_PCT = 5   # E  Variance (%)  = D / B
# Status column removed

COL_WIDTHS = [44, 16, 16, 16, 16]

# ── Raw input data — Patty & Bun Co. burger restaurant ───────────────────────
# row_type: "input" | "subtotal" | "total"
INCOME_DATA = [
    # label                              budget    actual   type
    ("Dine-In Sales",                    52000,    58400,   "input"),
    ("Takeaway & Counter Sales",         18000,    19750,   "input"),
    ("Online Delivery (App Orders)",     12000,    10850,   "input"),
    ("Catering & Events",                 5000,     7200,   "input"),
    ("Total Food & Beverage Revenue",     None,     None,   "subtotal"),
    ("Branded Merchandise",                800,      640,   "input"),
    ("Gift Card Redemptions (Net)",        500,      580,   "input"),
    ("Other Income",                       350,      410,   "input"),
    ("Total Gross Revenue",               None,     None,   "total"),
]

EXPENSE_DATA = [
    # ── Cost of Goods Sold ────────────────────────────────────────────────────
    ("Beef Patties & Proteins",          18000,    20100,   "input"),
    ("Buns, Produce & Condiments",        6500,     6850,   "input"),
    ("Beverages & Packaging",             3200,     3050,   "input"),
    ("Total Cost of Goods Sold",          None,     None,   "subtotal"),
    # ── Labour ───────────────────────────────────────────────────────────────
    ("Kitchen Staff — Wages",            12000,    12000,   "input"),
    ("Front-of-House Staff — Wages",      7500,     7800,   "input"),
    ("Payroll Taxes & Benefits",          2400,     2400,   "input"),
    ("Total Labour",                      None,     None,   "subtotal"),
    # ── Occupancy ────────────────────────────────────────────────────────────
    ("Rent — Restaurant Premises",        8500,     8500,   "input"),
    ("Utilities (Gas, Electric, Water)",  1800,     2150,   "input"),
    ("Total Occupancy",                   None,     None,   "subtotal"),
    # ── Marketing & Delivery ─────────────────────────────────────────────────
    ("Social Media & Digital Ads",        1200,     1450,   "input"),
    ("Delivery Platform Commissions",     2400,     2170,   "input"),
    ("Loyalty Programme Costs",            400,      480,   "input"),
    ("Total Marketing & Delivery",        None,     None,   "subtotal"),
    # ── General & Administrative ─────────────────────────────────────────────
    ("POS System & SaaS Subscriptions",    350,      350,   "input"),
    ("Cleaning & Supplies",                600,      720,   "input"),
    ("Insurance",                          750,      750,   "input"),
    ("Repairs & Maintenance",              500,      870,   "input"),
    ("Total General & Administrative",    None,     None,   "subtotal"),
    # ── Grand Total ──────────────────────────────────────────────────────────
    ("Total Operating Expenses",          None,     None,   "total"),
]

# ── Helpers ───────────────────────────────────────────────────────────────────

def set_col_widths(ws):
    for i, w in enumerate(COL_WIDTHS, 1):
        ws.column_dimensions[get_column_letter(i)].width = w

def write_title(ws, text, color=NAVY):
    ws.merge_cells("A1:E1")
    c = ws["A1"]
    c.value = text
    c.font = Font(bold=True, color=WHITE, size=13, name="Calibri")
    c.fill = fill(color)
    c.alignment = aln("center")
    ws.row_dimensions[1].height = 28

def write_section_header(ws, row, text, color=BLUE):
    ws.merge_cells(f"A{row}:E{row}")
    c = ws.cell(row=row, column=1, value=text)
    c.font = Font(bold=True, color=WHITE, size=11, name="Calibri")
    c.fill = fill(color)
    c.alignment = aln()
    ws.row_dimensions[row].height = 22

def write_col_headers(ws, row):
    labels = ["Line Item", "Budget", "Actual", "Variance ($)", "Variance (%)"]
    for col, lbl in enumerate(labels, 1):
        c = ws.cell(row=row, column=col, value=lbl)
        c.font = Font(bold=True, color=WHITE, size=11, name="Calibri")
        c.fill = fill(DARK_GREY)
        c.alignment = aln("center")
        c.border = bdr()

def _sum_formula(ws, col_letter, rows):
    parts = ",".join(f"{col_letter}{r}" for r in rows)
    return f"=SUM({parts})"

def _var_fill(actual_val, budget_val, section_type):
    """
    Determine the background fill for a variance cell based on actual values.
    Revenue: actual > budget → green (good); actual < budget → red (bad).
    Expense:  actual > budget → red  (bad);  actual < budget → green (good).
    Returns a PatternFill.
    """
    if actual_val is None or budget_val is None:
        return WHITE_FILL
    variance = actual_val - budget_val
    if variance == 0:
        return WHITE_FILL
    if section_type == "revenue":
        return VAR_GREEN_FILL if variance > 0 else VAR_RED_FILL
    else:
        return VAR_RED_FILL if variance > 0 else VAR_GREEN_FILL

def _write_variance_cells(ws, r, b_ref, c_ref, d_ref, row_bold,
                          section_type, actual_val, budget_val):
    """
    Write Variance ($), Variance (%), and Status cells for a given row.
    Font: always black.
    Background: green (favorable) / red (unfavorable) / white (zero).
    """
    var_fill = _var_fill(actual_val, budget_val, section_type)

    # Column D: Variance ($)
    c = ws.cell(row=r, column=COL_VAR_ABS, value=f"={c_ref}-{b_ref}")
    c.font = Font(bold=row_bold, color=NAVY, size=11, name="Calibri")
    c.fill = var_fill
    c.alignment = aln("right")
    c.border = bdr()
    c.number_format = '+#,##0.00;-#,##0.00'

    # Column E: Variance (%)
    c = ws.cell(row=r, column=COL_VAR_PCT,
                value=f'=IFERROR({d_ref}/{b_ref},"")')
    c.font = Font(bold=row_bold, color=NAVY, size=11, name="Calibri")
    c.fill = var_fill
    c.alignment = aln("right")
    c.border = bdr()
    c.number_format = '+0.0%;-0.0%'

    # Status column removed


def write_block(ws, data, start_row, section_type="revenue"):
    """
    Write a block of rows (income or expense).

    Font-color convention (non-variance cells, white background):
      - Blue  (BLUE)  : hardcoded input values
      - Black (NAVY)  : locally-calculated formulas (same sheet)

    Variance columns (D, E, F):
      - Font: black
      - Background: green = favorable, red = unfavorable, white = zero
    """
    row_map = {}
    input_rows_since_last_subtotal = []
    all_input_rows = []
    # Track (budget, actual) per row for variance fill calculation
    row_values = {}   # row_number -> (budget, actual)

    r = start_row
    for label, budget, actual, rtype in data:
        is_input    = rtype == "input"
        is_subtotal = rtype == "subtotal"
        is_total    = rtype == "total"
        row_bold = is_subtotal or is_total

        # ── Column A: label ──────────────────────────────────────────────────
        c = ws.cell(row=r, column=COL_LABEL, value=label)
        c.font = Font(bold=row_bold, color=NAVY, size=11, name="Calibri")
        c.fill = WHITE_FILL
        c.alignment = aln()
        c.border = bdr()

        # ── Columns B & C: Budget / Actual ───────────────────────────────────
        if is_input:
            for col, val in [(COL_BUDGET, budget), (COL_ACTUAL, actual)]:
                c = ws.cell(row=r, column=col, value=val)
                c.font = Font(color=BLUE, size=11, name="Calibri")
                c.fill = WHITE_FILL
                c.alignment = aln("right")
                c.border = bdr()
                c.number_format = '#,##0.00'
            row_values[r] = (budget, actual)
            input_rows_since_last_subtotal.append(r)
            all_input_rows.append(r)

        elif is_subtotal:
            sub_budget = sum(row_values[rr][0] for rr in input_rows_since_last_subtotal
                             if row_values.get(rr))
            sub_actual = sum(row_values[rr][1] for rr in input_rows_since_last_subtotal
                             if row_values.get(rr))
            row_values[r] = (sub_budget, sub_actual)
            for col in [COL_BUDGET, COL_ACTUAL]:
                cl = get_column_letter(col)
                formula = _sum_formula(ws, cl, input_rows_since_last_subtotal)
                c = ws.cell(row=r, column=col, value=formula)
                c.font = Font(bold=True, color=NAVY, size=11, name="Calibri")
                c.fill = WHITE_FILL
                c.alignment = aln("right")
                c.border = bdr()
                c.number_format = '#,##0.00'
            input_rows_since_last_subtotal = []

        elif is_total:
            tot_budget = sum(row_values[rr][0] for rr in all_input_rows
                             if row_values.get(rr))
            tot_actual = sum(row_values[rr][1] for rr in all_input_rows
                             if row_values.get(rr))
            row_values[r] = (tot_budget, tot_actual)
            for col in [COL_BUDGET, COL_ACTUAL]:
                cl = get_column_letter(col)
                formula = _sum_formula(ws, cl, all_input_rows)
                c = ws.cell(row=r, column=col, value=formula)
                c.font = Font(bold=True, color=NAVY, size=12, name="Calibri")
                c.fill = WHITE_FILL
                c.alignment = aln("right")
                c.border = bdr()
                c.number_format = '#,##0.00'

        b_ref = f"B{r}"
        c_ref = f"C{r}"
        d_ref = f"D{r}"
        bv, av = row_values.get(r, (None, None))

        _write_variance_cells(ws, r, b_ref, c_ref, d_ref, row_bold,
                              section_type, av, bv)

        row_map[label] = r
        r += 1

    grand_total_row = r - 1
    return row_map, grand_total_row, r, row_values


# ─────────────────────────────────────────────────────────────────────────────
# BUILD WORKBOOK
# ─────────────────────────────────────────────────────────────────────────────
wb = openpyxl.Workbook()
wb.remove(wb.active)

if len(sys.argv) > 3:
    COMPANY = sys.argv[1]
    PERIOD  = sys.argv[2]
    out     = sys.argv[3]
else:
    COMPANY = "Patty & Bun Co."
    PERIOD  = "April 2026"
    out     = "/home/ubuntu/burger_bva/Patty_and_Bun_Co_BvA_April2026.xlsx"

# ── COVER ─────────────────────────────────────────────────────────────────────
cover = wb.create_sheet("Cover")
cover.sheet_view.showGridLines = False
cover.column_dimensions["A"].width = 4
cover.column_dimensions["B"].width = 55
cover.column_dimensions["C"].width = 28

cover.merge_cells("B2:C4")
c = cover["B2"]
c.value = COMPANY
c.font = Font(bold=True, color=WHITE, size=22, name="Calibri")
c.fill = fill(NAVY)
c.alignment = aln("left", "center")

cover.merge_cells("B5:C5")
c = cover["B5"]
c.value = f"Budget vs. Actual Analysis  |  {PERIOD}"
c.font = Font(bold=False, color=WHITE, size=14, name="Calibri")
c.fill = fill(DARK_BLUE)
c.alignment = aln("left", "center")

cover.merge_cells("B7:C7")
c = cover["B7"]
c.value = "Contents"
c.font = Font(bold=True, color=NAVY, size=13, name="Calibri")
c.alignment = aln()

toc = [
    ("1", "Budget vs. Actual — P&L",   "Full P&L with formula-driven variance analysis"),
    ("2", "Revenue Breakdown",          "Revenue by channel — formulas linked to P&L inputs"),
    ("3", "Expense Breakdown",          "Expenses by category — formulas linked to P&L inputs"),
    ("4", "Dashboard",                  "KPI summary and variance chart"),
]
for i, (num, title, desc) in enumerate(toc, start=8):
    cover[f"B{i}"].value = f"  {num}.  {title}"
    cover[f"B{i}"].font = Font(bold=True, color=BLUE, size=11, name="Calibri")
    cover[f"B{i}"].alignment = aln()
    cover[f"C{i}"].value = desc
    cover[f"C{i}"].font = Font(color=DARK_GREY, size=10, name="Calibri")
    cover[f"C{i}"].alignment = aln()

# Legend on cover
cover.merge_cells("B13:C13")
c = cover["B13"]
c.value = "Cell Color Legend"
c.font = Font(bold=True, color=NAVY, size=12, name="Calibri")
c.alignment = aln()

font_legend = [
    (BLUE,  "Blue font   — Hard-coded inputs & historical data  (#0000FF)"),
    (NAVY,  "Black font  — Formulas within the same worksheet   (#000000)"),
    (GREEN, "Green font  — Links/References to other worksheets (#008000)"),
    (RED,   "Red font    — Errors, warnings, external file links (#FF0000)"),
]
for i, (color, text) in enumerate(font_legend, start=14):
    c = cover[f"B{i}"]
    c.value = text
    c.font = Font(color=color, size=11, name="Calibri", bold=True)
    c.alignment = aln()

cover.merge_cells("B19:C19")
c = cover["B19"]
c.value = "Variance Background Legend"
c.font = Font(bold=True, color=NAVY, size=12, name="Calibri")
c.alignment = aln()

bg_legend = [
    (VAR_GREEN_BG, NAVY, "Green background — Favorable variance (revenue above / cost below budget)"),
    (VAR_RED_BG,   NAVY, "Red background   — Unfavorable variance (revenue below / cost above budget)"),
    (WHITE,        NAVY, "White background — Zero variance (on target)"),
]
for i, (bg, fg, text) in enumerate(bg_legend, start=20):
    c = cover[f"B{i}"]
    c.value = text
    c.font = Font(color=fg, size=11, name="Calibri")
    c.fill = fill(bg)
    c.border = bdr()
    c.alignment = aln()

# ── P&L SHEET ─────────────────────────────────────────────────────────────────
pl = wb.create_sheet("Budget vs. Actual — P&L")
pl.sheet_view.showGridLines = False
set_col_widths(pl)

write_title(pl, f"{COMPANY}  |  Budget vs. Actual P&L  |  {PERIOD}")

write_section_header(pl, 3, "REVENUE", DARK_BLUE)
write_col_headers(pl, 4)
income_map, income_total_row, next_r, income_values = write_block(
    pl, INCOME_DATA, 5, "revenue")

next_r += 1
write_section_header(pl, next_r, "OPERATING EXPENSES", DARK_BLUE)
next_r += 1
write_col_headers(pl, next_r)
next_r += 1
expense_map, expense_total_row, next_r, expense_values = write_block(
    pl, EXPENSE_DATA, next_r, "expense")

# Net Income row — formula-driven (local formula → black font)
ni_row = next_r + 1
b_ni = f"=B{income_total_row}-B{expense_total_row}"
c_ni = f"=C{income_total_row}-C{expense_total_row}"

# Compute net income variance for background
inc_bv, inc_av = income_values.get(income_total_row, (0, 0))
exp_bv, exp_av = expense_values.get(expense_total_row, (0, 0))
ni_budget = (inc_bv or 0) - (exp_bv or 0)
ni_actual = (inc_av or 0) - (exp_av or 0)
ni_var_fill = _var_fill(ni_actual, ni_budget, "revenue")

for col, val, fmt in [
    (COL_LABEL,   "NET INCOME",  None),
    (COL_BUDGET,  b_ni,          '#,##0.00'),
    (COL_ACTUAL,  c_ni,          '#,##0.00'),
    (COL_VAR_ABS, f"=C{ni_row}-B{ni_row}", '+#,##0.00;-#,##0.00'),
    (COL_VAR_PCT, f'=IFERROR(D{ni_row}/B{ni_row},"")', '+0.0%;-0.0%'),
]:
    c = pl.cell(row=ni_row, column=col, value=val)
    ni_cell_fill = ni_var_fill if col >= COL_VAR_ABS else fill(NAVY)
    ni_cell_color = NAVY if col >= COL_VAR_ABS else WHITE
    c.font = Font(bold=True, color=ni_cell_color, size=12, name="Calibri")
    c.fill = ni_cell_fill
    c.alignment = aln("right" if col > 1 else "left", "center")
    c.border = bdr()
    if fmt:
        c.number_format = fmt

pl_name = pl.title
income_total_b  = f"'{pl_name}'!B{income_total_row}"
income_total_c  = f"'{pl_name}'!C{income_total_row}"
expense_total_b = f"'{pl_name}'!B{expense_total_row}"
expense_total_c = f"'{pl_name}'!C{expense_total_row}"
ni_b = f"'{pl_name}'!B{ni_row}"
ni_c = f"'{pl_name}'!C{ni_row}"

# ── Linked block helper ────────────────────────────────────────────────────────
def write_linked_block(ws, data, start_row, pl_map, pl_values, section_type):
    """
    Same layout as write_block but B and C columns reference the P&L sheet.

    Font-color convention:
      - Green (GREEN) : cross-sheet reference formulas
      - Black (NAVY)  : locally-calculated SUM/IF formulas on this sheet

    Variance columns (D, E, F):
      - Font: black
      - Background: green = favorable, red = unfavorable, white = zero
    """
    input_rows_since_last_subtotal = []
    all_input_rows = []
    row_values = {}
    r = start_row

    for label, _budget, _actual, rtype in data:
        is_input    = rtype == "input"
        is_subtotal = rtype == "subtotal"
        is_total    = rtype == "total"
        row_bold = is_subtotal or is_total

        c = ws.cell(row=r, column=COL_LABEL, value=label)
        c.font = Font(bold=row_bold, color=NAVY, size=11, name="Calibri")
        c.fill = WHITE_FILL; c.alignment = aln(); c.border = bdr()

        pl_row = pl_map.get(label)
        # Pull budget/actual from pl_values for variance fill
        bv, av = pl_values.get(pl_row, (None, None)) if pl_row else (None, None)

        if is_input and pl_row:
            for col, pl_col in [(COL_BUDGET, "B"), (COL_ACTUAL, "C")]:
                c = ws.cell(row=r, column=col,
                            value=f"='{pl_name}'!{pl_col}{pl_row}")
                c.font = Font(color=GREEN, size=11, name="Calibri")
                c.fill = WHITE_FILL
                c.alignment = aln("right"); c.border = bdr()
                c.number_format = '#,##0.00'
            row_values[r] = (bv, av)
            input_rows_since_last_subtotal.append(r)
            all_input_rows.append(r)

        elif is_subtotal:
            sub_bv = sum(row_values[rr][0] for rr in input_rows_since_last_subtotal
                         if row_values.get(rr) and row_values[rr][0] is not None)
            sub_av = sum(row_values[rr][1] for rr in input_rows_since_last_subtotal
                         if row_values.get(rr) and row_values[rr][1] is not None)
            row_values[r] = (sub_bv, sub_av)
            for col in [COL_BUDGET, COL_ACTUAL]:
                cl = get_column_letter(col)
                formula = _sum_formula(ws, cl, input_rows_since_last_subtotal)
                c = ws.cell(row=r, column=col, value=formula)
                c.font = Font(bold=True, color=NAVY, size=11, name="Calibri")
                c.fill = WHITE_FILL
                c.alignment = aln("right"); c.border = bdr()
                c.number_format = '#,##0.00'
            input_rows_since_last_subtotal = []

        elif is_total:
            tot_bv = sum(row_values[rr][0] for rr in all_input_rows
                         if row_values.get(rr) and row_values[rr][0] is not None)
            tot_av = sum(row_values[rr][1] for rr in all_input_rows
                         if row_values.get(rr) and row_values[rr][1] is not None)
            row_values[r] = (tot_bv, tot_av)
            for col in [COL_BUDGET, COL_ACTUAL]:
                cl = get_column_letter(col)
                formula = _sum_formula(ws, cl, all_input_rows)
                c = ws.cell(row=r, column=col, value=formula)
                c.font = Font(bold=True, color=NAVY, size=12, name="Calibri")
                c.fill = WHITE_FILL
                c.alignment = aln("right"); c.border = bdr()
                c.number_format = '#,##0.00'

        bv_r, av_r = row_values.get(r, (None, None))
        _write_variance_cells(ws, r, f"B{r}", f"C{r}", f"D{r}",
                              row_bold, section_type, av_r, bv_r)
        r += 1
    return r

# ── REVENUE BREAKDOWN ─────────────────────────────────────────────────────────
rev = wb.create_sheet("Revenue Breakdown")
rev.sheet_view.showGridLines = False
set_col_widths(rev)
write_title(rev, f"{COMPANY}  |  Revenue Breakdown  |  {PERIOD}", DARK_BLUE)
write_col_headers(rev, 3)
write_linked_block(rev, INCOME_DATA, 4, income_map, income_values, "revenue")

# ── EXPENSE BREAKDOWN ─────────────────────────────────────────────────────────
exp = wb.create_sheet("Expense Breakdown")
exp.sheet_view.showGridLines = False
set_col_widths(exp)
write_title(exp, f"{COMPANY}  |  Expense Breakdown  |  {PERIOD}", DARK_BLUE)
write_col_headers(exp, 3)
write_linked_block(exp, EXPENSE_DATA, 4, expense_map, expense_values, "expense")

# ── DASHBOARD ─────────────────────────────────────────────────────────────────
dash = wb.create_sheet("Dashboard")
dash.sheet_view.showGridLines = False
for col in range(1, 10):
    dash.column_dimensions[get_column_letter(col)].width = 18

dash.merge_cells("A1:I1")
c = dash["A1"]
c.value = f"{COMPANY}  |  Budget vs. Actual Dashboard  |  {PERIOD}"
c.font = Font(bold=True, color=WHITE, size=14, name="Calibri")
c.fill = fill(NAVY)
c.alignment = aln("center")
dash.row_dimensions[1].height = 30

kpis = [
    ("Total Revenue",    income_total_b,  income_total_c,  "revenue",
     income_values.get(income_total_row, (0,0))),
    ("Total OpEx",       expense_total_b, expense_total_c, "expense",
     expense_values.get(expense_total_row, (0,0))),
    ("Net Income",       ni_b,            ni_c,            "revenue",
     (ni_budget, ni_actual)),
    ("Net Margin %",     ni_b,            ni_c,            "revenue",
     (ni_budget, ni_actual)),
]
kpi_cols = [1, 3, 5, 7]

for (label, bud_ref, act_ref, ktype, (kbv, kav)), start_col in zip(kpis, kpi_cols):
    sc = start_col
    dash.merge_cells(start_row=3, start_column=sc, end_row=3, end_column=sc+1)
    c = dash.cell(row=3, column=sc, value=label)
    c.font = Font(bold=True, color=WHITE, size=11, name="Calibri")
    c.fill = fill(DARK_GREY); c.alignment = aln("center")
    dash.row_dimensions[3].height = 22

    # Actual value — cross-sheet reference → green font, white background
    dash.merge_cells(start_row=4, start_column=sc, end_row=4, end_column=sc+1)
    c = dash.cell(row=4, column=sc, value=f"={act_ref}")
    c.font = Font(bold=True, color=GREEN, size=18, name="Calibri")
    c.fill = WHITE_FILL; c.alignment = aln("center")
    c.number_format = '#,##0'; c.border = bdr()
    dash.row_dimensions[4].height = 32

    # Variance badge — black font, green/red background
    dash.merge_cells(start_row=5, start_column=sc, end_row=5, end_column=sc+1)
    var_formula = f"={act_ref}-{bud_ref}"
    kpi_var_fill = _var_fill(kav, kbv, ktype)
    c = dash.cell(row=5, column=sc, value=var_formula)
    c.font = Font(bold=True, color=NAVY, size=11, name="Calibri")
    c.fill = kpi_var_fill
    c.number_format = '+$#,##0;-$#,##0'
    c.alignment = aln("center")
    dash.row_dimensions[5].height = 22

# Legend row on dashboard
dash.merge_cells("A6:I6")
c = dash["A6"]
c.value = (
    "  Font: Blue=hardcoded  Black=same-sheet formula  Green=cross-sheet link  Red=error/external  |  "
    "Background: Green=favorable variance  Red=unfavorable variance"
)
c.font = Font(italic=True, color=DARK_GREY, size=10, name="Calibri")
c.fill = fill(LIGHT_GREY); c.alignment = aln("left")
dash.row_dimensions[6].height = 18

dash.merge_cells("A7:I7")
c = dash["A7"]
c.value = "Variance by Category"
c.font = Font(bold=True, color=WHITE, size=12, name="Calibri")
c.fill = fill(NAVY); c.alignment = aln("center")

chart_items = [
    ("Dine-In Sales",           income_map.get("Dine-In Sales"),           "revenue"),
    ("Takeaway Sales",          income_map.get("Takeaway & Counter Sales"), "revenue"),
    ("Online Delivery",         income_map.get("Online Delivery (App Orders)"), "revenue"),
    ("Catering & Events",       income_map.get("Catering & Events"),        "revenue"),
    ("COGS",                    expense_map.get("Total Cost of Goods Sold"), "expense"),
    ("Labour",                  expense_map.get("Total Labour"),             "expense"),
    ("Occupancy",               expense_map.get("Total Occupancy"),          "expense"),
    ("Marketing & Delivery",    expense_map.get("Total Marketing & Delivery"), "expense"),
]

hdr_row = 8
for col, hdr in [(1,"Category"),(2,"Budget"),(3,"Actual"),(4,"Variance ($)")]:
    c = dash.cell(row=hdr_row, column=col, value=hdr)
    c.font = Font(bold=True, color=WHITE, size=11, name="Calibri")
    c.fill = fill(NAVY); c.alignment = aln("center"); c.border = bdr()

all_values = {**income_values, **expense_values}

for i, (lbl, pl_row, stype) in enumerate(chart_items):
    r = hdr_row + 1 + i

    c = dash.cell(row=r, column=1, value=lbl)
    c.font = Font(color=NAVY, size=10, name="Calibri")
    c.fill = WHITE_FILL; c.border = bdr()

    if pl_row:
        bud_f = f"='{pl_name}'!B{pl_row}"
        act_f = f"='{pl_name}'!C{pl_row}"
        bv_item, av_item = all_values.get(pl_row, (None, None))
    else:
        bud_f, act_f = 0, 0
        bv_item, av_item = None, None

    # Cross-sheet references → green font, white background
    c = dash.cell(row=r, column=2, value=bud_f)
    c.number_format = '#,##0'
    c.font = Font(color=GREEN, size=10, name="Calibri")
    c.fill = WHITE_FILL; c.border = bdr(); c.alignment = aln("right")

    c = dash.cell(row=r, column=3, value=act_f)
    c.number_format = '#,##0'
    c.font = Font(color=GREEN, size=10, name="Calibri")
    c.fill = WHITE_FILL; c.border = bdr(); c.alignment = aln("right")

    # Variance — black font, green/red background
    item_var_fill = _var_fill(av_item, bv_item, stype)
    c = dash.cell(row=r, column=4, value=f"=C{r}-B{r}")
    c.number_format = '+#,##0;-#,##0'
    c.font = Font(bold=True, color=NAVY, size=10, name="Calibri")
    c.fill = item_var_fill; c.border = bdr(); c.alignment = aln("right")

# Bar chart
chart = BarChart()
chart.type = "col"
chart.grouping = "clustered"
chart.title = "Budget vs. Actual by Category"
chart.y_axis.title = "Amount ($)"
chart.x_axis.title = "Category"
chart.style = 10
chart.width = 22
chart.height = 13

data_ref = Reference(dash, min_col=2, max_col=3,
                     min_row=hdr_row, max_row=hdr_row + len(chart_items))
cats_ref = Reference(dash, min_col=1,
                     min_row=hdr_row + 1, max_row=hdr_row + len(chart_items))
chart.add_data(data_ref, titles_from_data=True)
chart.set_categories(cats_ref)
chart.series[0].graphicalProperties.solidFill = NAVY
chart.series[1].graphicalProperties.solidFill = BLUE
dash.add_chart(chart, "E8")

# ── Save ──────────────────────────────────────────────────────────────────────
wb.save(out)
print(f"Saved: {out}")
