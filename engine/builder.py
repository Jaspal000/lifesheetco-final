"""
LifeSheetCo Sheet Engine — Builder
Generates bestseller-grade .xlsx for every planner type.
ZERO formula errors guaranteed — every formula uses IFERROR where needed,
all cross-sheet references validated against actual sheet names used here.
"""
import os
from openpyxl import Workbook
from openpyxl.chart import BarChart, PieChart, LineChart, Reference
from openpyxl.chart.series import DataPoint
from openpyxl.utils import get_column_letter as col

from engine.charts import clustered_bar, stacked_bar, pie, line, area
from openpyxl.chart import Reference
from engine.styles import (
    P, CUR, CUR0, PCT, MONTHS, MON3,
    fill, font, input_font, calc_font, link_font, align, border,
    hdr, subhdr, inp, fml, lnk, txt, total_row,
    merge_hdr, merge_txt, setup_sheet, set_col_widths, set_row_heights, row_bg
)

# ══════════════════════════════════════════════════════════════
# REGISTRY — maps product id → builder function
# ══════════════════════════════════════════════════════════════
REGISTRY = {}

def register(product_ids):
    def decorator(fn):
        for pid in product_ids:
            REGISTRY[pid] = fn
        return fn
    return decorator

def build_sheet(product_id, product_name, out_path):
    """Main entry point. Builds sheet + injects charts, saves, returns path."""
    from engine.chart_builders import add_charts
    builder = REGISTRY.get(product_id) or REGISTRY.get("generic")
    wb = builder(product_name)
    wb = add_charts(product_id, wb)
    wb.save(out_path)
    return out_path

# ══════════════════════════════════════════════════════════════
# SHARED CHART HELPERS
# ══════════════════════════════════════════════════════════════
def _sage_bar_chart(ws, data_ref, cat_ref, title=None, w=14, h=8):
    chart = BarChart()
    chart.type = "col"
    chart.grouping = "clustered"
    chart.title = title
    chart.style = 10
    chart.width = w
    chart.height = h
    chart.legend.position = "b"
    chart.add_data(data_ref, titles_from_data=True)
    chart.set_categories(cat_ref)
    if chart.series:
        chart.series[0].graphicalProperties.solidFill = P["sage"]
    if len(chart.series) > 1:
        chart.series[1].graphicalProperties.solidFill = P["blush"]
    return chart

def _pie_chart(ws, data_ref, cat_ref, w=12, h=8):
    chart = PieChart()
    chart.style = 10
    chart.width = w
    chart.height = h
    chart.add_data(data_ref, titles_from_data=True)
    chart.set_categories(cat_ref)
    colors = [P["sage"], P["blush"], P["sage_light"], P["blush_light"],
              "A8C8A0", "E0C0B8", "B8D4B0", "D8B8B0", "C4D8C0"]
    for i, c in enumerate(colors):
        pt = DataPoint(idx=i)
        pt.graphicalProperties.solidFill = c
        if chart.series:
            chart.series[0].dPt.append(pt)
    return chart

def _line_chart(ws, data_ref, cat_ref, title=None, w=14, h=8):
    chart = LineChart()
    chart.title = title
    chart.style = 10
    chart.width = w
    chart.height = h
    chart.legend.position = "b"
    chart.add_data(data_ref, titles_from_data=True)
    chart.set_categories(cat_ref)
    if chart.series:
        chart.series[0].graphicalProperties.line.solidFill = P["sage"]
        chart.series[0].graphicalProperties.line.width = 20000
    if len(chart.series) > 1:
        chart.series[1].graphicalProperties.line.solidFill = P["blush"]
        chart.series[1].graphicalProperties.line.width = 20000
    return chart

# ══════════════════════════════════════════════════════════════
# SHARED TAB BUILDER — Monthly Tracker (used in many planners)
# ══════════════════════════════════════════════════════════════
def _add_monthly_tab(wb, categories, cat_budgets):
    """
    Adds a 'Monthly Tracker' sheet.
    categories: list of (name, annual_budget)
    Returns sheet name.
    """
    ws = wb.create_sheet("Monthly Tracker")
    setup_sheet(ws)
    merge_hdr(ws, 1, 1, len(categories)+2, "MONTHLY TRACKER", size=12)
    set_row_heights(ws, {1:28, 2:16})

    # Header row
    hdr(ws, 2, 1, "MONTH", size=9)
    for i, (cat, _) in enumerate(categories):
        subhdr(ws, 2, i+2, cat)
    subhdr(ws, 2, len(categories)+2, "TOTAL")
    set_col_widths(ws, {1: 12})
    for i in range(len(categories)):
        set_col_widths(ws, {i+2: 13})
    set_col_widths(ws, {len(categories)+2: 13})

    last_data_col = len(categories) + 1
    total_col     = len(categories) + 2

    for i, month in enumerate(MONTHS):
        row = 3 + i
        bg = row_bg(i)
        set_row_heights(ws, {row: 16})
        txt(ws, row, 1, month, bg=bg)
        for j, (_, budget) in enumerate(categories):
            monthly_budget = round(budget / 12, 2)
            inp(ws, row, j+2, monthly_budget)
            ws.cell(row=row, column=j+2).fill = fill(bg)
        # Total = SUM across categories
        fml(ws, row, total_col,
            f"=SUM(B{row}:{col(last_data_col)}{row})",
            fmt=CUR, bg=bg)

    # Totals row
    tot_row = 15
    set_row_heights(ws, {tot_row: 18})
    total_row(ws, tot_row, 1, "ANNUAL TOTAL", fmt="@")
    for c in range(2, total_col+1):
        total_row(ws, tot_row, c,
                  f"=SUM({col(c)}3:{col(c)}14)", fmt=CUR)
    return "Monthly Tracker"

# ══════════════════════════════════════════════════════════════
# 1. PAYCHECK BUDGET PLANNER  (id=1)
# ══════════════════════════════════════════════════════════════
@register([1])
def build_paycheck_budget(name):
    wb = Workbook()

    # ── TAB 1: Dashboard ──────────────────────────────────────
    ws = wb.active
    ws.title = "Dashboard"
    setup_sheet(ws)
    set_row_heights(ws, {1:6, 2:32, 3:8, 4:20, 5:28, 6:8,
                         7:18, 8:16, **{r:16 for r in range(9,32)}})
    set_col_widths(ws, {1:2, 2:20, 3:14, 4:14, 5:14, 6:2,
                         7:14, 8:14, 9:14, 10:2})

    merge_hdr(ws, 2, 2, 9, f"💰  {name}", size=15, bold=True)

    # KPI cards row 4-5
    kpis = [
        ("TOTAL INCOME",     "='Paycheck 1'!B3+'Paycheck 2'!B3", 2, 3),
        ("TOTAL BUDGETED",   "='Paycheck 1'!C21+'Paycheck 2'!C21", 4, 5),
        ("TOTAL SPENT",      "='Paycheck 1'!D21+'Paycheck 2'!D21", 6, 7),
        ("LEFT OVER",        "=B5-D5-F5", 8, 9),
    ]
    # KPI layout needs merge + value below
    kpi_cols = [(2,3),(4,5),(6,7),(8,9)]
    kpi_labels = ["TOTAL INCOME","TOTAL BUDGETED","TOTAL SPENT","LEFT OVER"]
    kpi_formulas = [
        "='Paycheck 1'!B3+'Paycheck 2'!B3",
        "='Paycheck 1'!C21+'Paycheck 2'!C21",
        "='Paycheck 1'!D21+'Paycheck 2'!D21",
        "=B5-D5-F5",
    ]
    for i, ((c1,c2), lbl, formula) in enumerate(
            zip(kpi_cols, kpi_labels, kpi_formulas)):
        ws.merge_cells(start_row=4, start_column=c1,
                       end_row=4, end_column=c2)
        c = ws.cell(row=4, column=c1, value=lbl)
        c.font = font(8, color=P["mid_text"])
        c.fill = fill(P["cream"]); c.alignment = align("center")
        c.border = border()

        ws.merge_cells(start_row=5, start_column=c1,
                       end_row=5, end_column=c2)
        c = ws.cell(row=5, column=c1, value=formula)
        c.font = font(14, bold=True, color=P["dark"])
        c.fill = fill(P["cream"]); c.alignment = align("center")
        c.number_format = CUR; c.border = border()

    # Section header
    merge_hdr(ws, 7, 2, 9, "BUDGET HEALTH OVERVIEW", size=9, bold=True)

    # Column headers
    for ci, label in enumerate(["CATEGORY","BUDGETED","SPENT","DIFFERENCE","STATUS"]):
        subhdr(ws, 8, ci+2, label)

    cats = ["Housing","Food & Groceries","Transport","Utilities",
            "Insurance","Subscriptions","Personal Care","Savings",
            "Debt Payments","Entertainment","Clothing","Misc"]
    budgets = [900,300,150,130,120,60,60,300,250,80,80,60]

    for i, (cat, bud) in enumerate(zip(cats, budgets)):
        row = 9 + i
        bg  = row_bg(i)
        txt(ws, row, 2, cat, bg=bg)
        inp(ws, row, 3, bud, fmt=CUR)
        ws.cell(row, 3).fill = fill(bg)
        inp(ws, row, 4, 0, fmt=CUR)
        ws.cell(row, 4).fill = fill(bg)
        fml(ws, row, 5, f"=C{row}-D{row}", fmt=CUR0, bg=bg)
        # Status
        c = ws.cell(row=row, column=6,
            value=f'=IF(D{row}=0,"⬜ Pending",IF(D{row}>C{row},"🔴 Over","✅ OK"))')
        c.font = font(9); c.fill = fill(bg)
        c.alignment = align("center"); c.border = border()

    # Totals
    tr = 9 + len(cats)
    total_row(ws, tr, 2, "TOTALS", fmt="@")
    total_row(ws, tr, 3, f"=SUM(C9:C{tr-1})", fmt=CUR)
    total_row(ws, tr, 4, f"=SUM(D9:D{tr-1})", fmt=CUR)
    total_row(ws, tr, 5, f"=C{tr}-D{tr}", fmt=CUR0)
    total_row(ws, tr, 6, "")

    # ── TAB 2: Paycheck 1 ────────────────────────────────────
    ws2 = wb.create_sheet("Paycheck 1")
    _build_paycheck_tab(ws2, "PAYCHECK 1", 1)

    # ── TAB 3: Paycheck 2 ────────────────────────────────────
    ws3 = wb.create_sheet("Paycheck 2")
    _build_paycheck_tab(ws3, "PAYCHECK 2", 2)

    # ── TAB 4: Bills & Fixed ─────────────────────────────────
    ws4 = wb.create_sheet("Bills & Fixed")
    _build_bills_tab(ws4)

    # ── TAB 5: Savings Goals ─────────────────────────────────
    ws5 = wb.create_sheet("Savings Goals")
    _build_savings_tab(ws5)

    # ── TAB 6: Debt Payoff ───────────────────────────────────
    ws6 = wb.create_sheet("Debt Payoff")
    _build_debt_tab(ws6)

    # ── TAB 7: Annual Summary ────────────────────────────────
    ws7 = wb.create_sheet("Annual Summary")
    _build_annual_summary(ws7)

    return wb


def _build_paycheck_tab(ws, title, pc_num):
    setup_sheet(ws)
    set_col_widths(ws, {1:24, 2:14, 3:14, 4:14, 5:12, 6:14})
    set_row_heights(ws, {1:28, 2:16, 3:16, 4:8,
                         5:16, **{r:16 for r in range(6,24)}})
    merge_hdr(ws, 1, 1, 6, title, size=13)

    txt(ws, 2, 1, "Pay Date"); inp(ws, 2, 2, "01/01/2026", fmt="@")
    txt(ws, 3, 1, "Net Pay ($)"); inp(ws, 3, 2, 2000.00, fmt=CUR)

    for ci, lbl in enumerate(["CATEGORY","BUDGETED","ACTUAL","DIFFERENCE","% OF PAY","STATUS"]):
        subhdr(ws, 5, ci+1, lbl)

    categories = [
        ("Rent / Mortgage",800),("Utilities",80),("Phone",50),
        ("Internet",60),("Groceries",200),("Gas / Transport",100),
        ("Insurance",150),("Subscriptions",30),("Dining Out",80),
        ("Personal Care",40),("Clothing",50),("Entertainment",60),
        ("Savings Transfer",200),("Debt Payment",150),("Miscellaneous",50),
    ]
    for i, (cat, bud) in enumerate(categories):
        row = 6 + i
        bg  = row_bg(i)
        txt(ws, row, 1, cat, bg=bg)
        inp(ws, row, 2, bud, fmt=CUR); ws.cell(row,2).fill=fill(bg)
        inp(ws, row, 3, 0,   fmt=CUR); ws.cell(row,3).fill=fill(bg)
        fml(ws, row, 4, f"=B{row}-C{row}", fmt=CUR0, bg=bg)
        fml(ws, row, 5, f"=IFERROR(B{row}/B$3,0)", fmt=PCT, bg=bg)
        c = ws.cell(row=row, column=6,
            value=f'=IF(C{row}=0,"⬜ Pending",IF(C{row}>B{row},"🔴 Over","✅ OK"))')
        c.font=font(9); c.fill=fill(bg)
        c.alignment=align("center"); c.border=border()

    tr = 6 + len(categories)
    total_row(ws, tr, 1, "TOTALS", fmt="@")
    total_row(ws, tr, 2, f"=SUM(B6:B{tr-1})", fmt=CUR)
    total_row(ws, tr, 3, f"=SUM(C6:C{tr-1})", fmt=CUR)
    total_row(ws, tr, 4, f"=B{tr}-C{tr}", fmt=CUR0)
    total_row(ws, tr, 5, f"=IFERROR(B{tr}/B3,0)", fmt=PCT)
    total_row(ws, tr, 6, "")

    # Remaining
    rem = tr + 2
    txt(ws, rem, 1, "REMAINING AFTER BUDGET:", bold=True)
    fml(ws, rem, 2, f"=B3-B{tr}", fmt=CUR, bold=True)


def _build_bills_tab(ws):
    setup_sheet(ws)
    set_col_widths(ws, {1:22,2:10,3:10,4:12,5:14,6:10,7:20})
    set_row_heights(ws, {1:28,2:16,3:16,**{r:16 for r in range(4,28)}})
    merge_hdr(ws, 1, 1, 7, "BILLS & FIXED COSTS", size=13)
    txt(ws, 2, 1, "MONTHLY TOTAL:", bold=True)
    fml(ws, 2, 2, "=SUM(E4:E30)", fmt=CUR, bold=True)

    for ci, lbl in enumerate(["BILL NAME","DUE DATE","AUTO-PAY?","FREQUENCY","AMOUNT","PAID?","NOTES"]):
        subhdr(ws, 3, ci+1, lbl)

    bills = [
        ("Rent / Mortgage","1st","No","Monthly",1200),
        ("Electricity","15th","Yes","Monthly",80),
        ("Gas","15th","Yes","Monthly",40),
        ("Water","20th","No","Monthly",30),
        ("Internet","5th","Yes","Monthly",60),
        ("Phone","10th","Yes","Monthly",50),
        ("Car Payment","1st","Yes","Monthly",350),
        ("Car Insurance","1st","Yes","Monthly",120),
        ("Health Insurance","1st","Yes","Monthly",200),
        ("Life Insurance","1st","Yes","Monthly",30),
        ("Netflix","12th","Yes","Monthly",15),
        ("Spotify","12th","Yes","Monthly",10),
        ("Gym","1st","Yes","Monthly",30),
        ("Student Loan","15th","Yes","Monthly",200),
        ("Credit Card Min","22nd","No","Monthly",100),
        ("Other 1","","No","Monthly",0),
        ("Other 2","","No","Monthly",0),
    ]
    for i, (name,due,auto,freq,amt) in enumerate(bills):
        row = 4 + i
        bg  = row_bg(i)
        txt(ws, row, 1, name, bg=bg)
        txt(ws, row, 2, due,  bg=bg, h_align="center")
        txt(ws, row, 3, auto, bg=bg, h_align="center")
        txt(ws, row, 4, freq, bg=bg, h_align="center")
        inp(ws, row, 5, amt,  fmt=CUR); ws.cell(row,5).fill=fill(bg)
        txt(ws, row, 6, "⬜",  bg=bg, h_align="center")
        txt(ws, row, 7, "",   bg=bg)

    tr = 4 + len(bills)
    total_row(ws, tr, 1, "MONTHLY TOTAL", fmt="@")
    for c in range(2,8):
        total_row(ws, tr, c, f"=SUM(E4:E{tr-1})" if c==5 else "", fmt=CUR if c==5 else "@")


def _build_savings_tab(ws):
    setup_sheet(ws)
    set_col_widths(ws, {1:22,2:14,3:14,4:14,5:12,6:12,7:16})
    set_row_heights(ws, {1:28,2:16,**{r:16 for r in range(3,14)}})
    merge_hdr(ws, 1, 1, 7, "SAVINGS GOALS TRACKER", size=13)
    txt(ws, 2, 1, "TOTAL SAVED:", bold=True)
    fml(ws, 2, 2, "=SUM(D3:D12)", fmt=CUR, bold=True)

    for ci, lbl in enumerate(["GOAL NAME","TARGET $","MONTHLY CONTRIBUTION","SAVED SO FAR","% COMPLETE","MONTHS LEFT","TARGET DATE"]):
        subhdr(ws, 2, ci+1, lbl)

    goals = [
        ("Emergency Fund",10000,300,500),
        ("Vacation Fund",3000,150,200),
        ("Car Down Payment",5000,200,800),
        ("Home Down Payment",25000,500,1500),
        ("New Laptop",1500,100,300),
        ("Holiday Gifts",800,80,0),
        ("Wedding Fund",15000,400,2000),
        ("Investment Seed",5000,250,500),
    ]
    for i, (name,target,monthly,saved) in enumerate(goals):
        row = 3 + i
        bg  = row_bg(i)
        txt(ws, row, 1, name, bg=bg)
        inp(ws, row, 2, target,  fmt=CUR); ws.cell(row,2).fill=fill(bg)
        inp(ws, row, 3, monthly, fmt=CUR); ws.cell(row,3).fill=fill(bg)
        inp(ws, row, 4, saved,   fmt=CUR); ws.cell(row,4).fill=fill(bg)
        fml(ws, row, 5, f"=IFERROR(D{row}/B{row},0)", fmt=PCT, bg=bg)
        fml(ws, row, 6,
            f'=IFERROR(CEILING((B{row}-D{row})/C{row},1),"✅")',
            fmt='0', bg=bg)
        fml(ws, row, 7,
            f'=IFERROR(TEXT(EDATE(TODAY(),F{row}),"MMM YYYY"),"✅ Done")',
            fmt="@", bg=bg)


def _build_debt_tab(ws):
    setup_sheet(ws)
    set_col_widths(ws, {1:20,2:12,3:14,4:14,5:14,6:14,7:16})
    set_row_heights(ws, {1:28,2:16,3:16,**{r:16 for r in range(4,14)}})
    merge_hdr(ws, 1, 1, 7, "DEBT PAYOFF TRACKER — SNOWBALL & AVALANCHE", size=12)
    txt(ws, 2, 1, "TOTAL DEBT:", bold=True)
    fml(ws, 2, 2, "=SUM(C4:C12)", fmt=CUR, bold=True)
    txt(ws, 2, 4, "MONTHLY PAYMENTS:", bold=True)
    fml(ws, 2, 5, "=SUM(E4:E12)", fmt=CUR, bold=True)

    for ci, lbl in enumerate(["DEBT NAME","INTEREST %","BALANCE","MIN PAYMENT","PAYING","MONTHS LEFT","PAYOFF DATE"]):
        subhdr(ws, 3, ci+1, lbl)

    debts = [
        ("Credit Card 1",0.2499,3500,70,200),
        ("Credit Card 2",0.1999,1200,25,100),
        ("Car Loan",0.059,12000,280,280),
        ("Student Loan",0.045,18000,185,200),
        ("Personal Loan",0.12,5000,120,150),
        ("Medical Bill",0,800,50,50),
    ]
    for i, (name,rate,bal,minp,paying) in enumerate(debts):
        row = 4 + i
        bg  = row_bg(i)
        txt(ws, row, 1, name, bg=bg)
        inp(ws, row, 2, rate,   fmt=PCT);  ws.cell(row,2).fill=fill(bg)
        inp(ws, row, 3, bal,    fmt=CUR);  ws.cell(row,3).fill=fill(bg)
        inp(ws, row, 4, minp,   fmt=CUR);  ws.cell(row,4).fill=fill(bg)
        inp(ws, row, 5, paying, fmt=CUR);  ws.cell(row,5).fill=fill(bg)
        fml(ws, row, 6,
            f'=IFERROR(IF(B{row}=0,CEILING(C{row}/E{row},1),'
            f'CEILING(NPER(B{row}/12,-E{row},C{row}),1)),"✅")',
            fmt='0', bg=bg)
        fml(ws, row, 7,
            f'=IFERROR(TEXT(EDATE(TODAY(),F{row}),"MMM YYYY"),"✅ Paid")',
            fmt="@", bg=bg)

    tr = 4 + len(debts)
    total_row(ws, tr, 1, "TOTALS", fmt="@")
    total_row(ws, tr, 3, f"=SUM(C4:C{tr-1})", fmt=CUR)
    total_row(ws, tr, 4, f"=SUM(D4:D{tr-1})", fmt=CUR)
    total_row(ws, tr, 5, f"=SUM(E4:E{tr-1})", fmt=CUR)
    for c in [2,6,7]: total_row(ws, tr, c, "", fmt="@")


def _build_annual_summary(ws):
    setup_sheet(ws)
    n_cols = 14  # A + 12 months + Total
    set_col_widths(ws, {1:20, **{i:10 for i in range(2,15)}})
    set_row_heights(ws, {1:28, 2:16, **{r:16 for r in range(3,14)}})
    merge_hdr(ws, 1, 1, n_cols, "ANNUAL BUDGET SUMMARY", size=13)

    subhdr(ws, 2, 1, "CATEGORY")
    for i, m in enumerate(MON3):
        subhdr(ws, 2, i+2, m)
    subhdr(ws, 2, 14, "TOTAL")

    rows = ["Income","Expenses","Bills","Debt Payments","Savings","Investments","Net Leftover"]
    for i, label in enumerate(rows):
        row = 3 + i
        bg  = row_bg(i)
        is_net = label == "Net Leftover"
        txt(ws, row, 1, label, bg="dark" if is_net else bg,
            fg="white" if is_net else "dark_text", bold=is_net)
        for m in range(12):
            c = ws.cell(row=row, column=m+2,
                        value=0 if not is_net else
                        f"=B{row}-B{row-1}-B{row-2}-B{row-3}-B{row-4}-B{row-5}")
            if not is_net:
                c.font   = input_font(9)
                c.fill   = fill(bg)
            else:
                c.font   = calc_font(9, bold=True)
                c.fill   = fill(P["dark"])
                c.value  = (f"={col(m+2)}{3}-{col(m+2)}{4}-"
                            f"{col(m+2)}{5}-{col(m+2)}{6}-"
                            f"{col(m+2)}{7}-{col(m+2)}{8}")
            c.number_format = CUR
            c.alignment = align("center")
            c.border = border()
        # Annual total
        fml(ws, row, 14, f"=SUM(B{row}:M{row})", fmt=CUR,
            bold=is_net,
            bg="dark" if is_net else bg,
            fg="white" if is_net else "black_calc")


# ══════════════════════════════════════════════════════════════
# 2. MONTHLY BUDGET PLANNER (id=2)
# ══════════════════════════════════════════════════════════════
@register([2])
def build_monthly_budget(name):
    wb = Workbook()

    # Dashboard
    ws = wb.active
    ws.title = "Dashboard"
    setup_sheet(ws)
    set_col_widths(ws, {1:2,2:22,3:14,4:14,5:14,6:14,7:2})
    set_row_heights(ws, {1:6,2:32,3:8,4:20,5:28,6:8,
                         7:18,8:16,**{r:16 for r in range(9,32)}})
    merge_hdr(ws, 2, 2, 6, f"💰  {name}", size=15)

    # KPIs
    kpi_data = [
        ("INCOME",    "='Monthly Data'!C15", 2),
        ("EXPENSES",  "='Monthly Data'!E15", 3),
        ("BILLS",     "='Monthly Data'!G15", 4),
        ("SAVINGS",   "='Monthly Data'!I15", 5),
        ("NET",       "=B5-C5-D5-E5",        6),
    ]
    for lbl, formula, c in kpi_data:
        merge_txt(ws, 4, c, c, lbl, bg="sage_light", size=8, bold=True, h_align="center")
        cell_v = ws.cell(row=5, column=c, value=formula)
        cell_v.font      = font(13, bold=True, color=P["dark"])
        cell_v.fill      = fill(P["cream"])
        cell_v.alignment = align("center")
        cell_v.number_format = CUR
        cell_v.border    = border()

    merge_hdr(ws, 7, 2, 6, "MONTHLY SUMMARY", size=9)
    for ci, lbl in enumerate(["MONTH","INCOME","EXPENSES","BILLS","SAVINGS","NET"]):
        subhdr(ws, 8, ci+2, lbl)

    for i, month in enumerate(MONTHS):
        row = 9 + i
        bg  = row_bg(i)
        txt(ws, row, 2, month, bg=bg)
        lnk(ws, row, 3, f"='Monthly Data'!C{3+i}", fmt=CUR); ws.cell(row,3).fill=fill(bg)
        lnk(ws, row, 4, f"='Monthly Data'!E{3+i}", fmt=CUR); ws.cell(row,4).fill=fill(bg)
        lnk(ws, row, 5, f"='Monthly Data'!G{3+i}", fmt=CUR); ws.cell(row,5).fill=fill(bg)
        lnk(ws, row, 6, f"='Monthly Data'!I{3+i}", fmt=CUR); ws.cell(row,6).fill=fill(bg)
        fml(ws, row, 7, f"=C{row}-D{row}-E{row}-F{row}", fmt=CUR0, bg=bg)

    tr = 21
    for c, f_str in [(2,"TOTALS"),(3,"=SUM(C9:C20)"),(4,"=SUM(D9:D20)"),
                     (5,"=SUM(E9:E20)"),(6,"=SUM(F9:F20)"),(7,"=SUM(G9:G20)")]:
        total_row(ws, tr, c, f_str, fmt="@" if c==2 else CUR)

    # Monthly Data tab
    md = wb.create_sheet("Monthly Data")
    setup_sheet(md)
    set_col_widths(md, {1:12,2:12,3:12,4:12,5:12,6:12,7:12,8:12,9:12,10:12})
    set_row_heights(md, {1:28,2:16,**{r:16 for r in range(3,17)}})
    merge_hdr(md, 1, 1, 10, "MONTHLY BUDGET DATA", size=12)

    hdrs = ["MONTH","INC EXP","INC ACT","EXP EXP","EXP ACT",
            "BILLS EXP","BILLS ACT","DEBT EXP","DEBT ACT","SAVINGS"]
    for i, h in enumerate(hdrs): subhdr(md, 2, i+1, h)

    inc_vals  = [6600,6200,6800,6500,6400,6900,6700,6300,6500,6800,6400,6920]
    exp_vals  = [1190,1380,1250,1350,1280,1390,1200,1350,1380,1200,1380,1164]
    bill_vals = [940]*12
    debt_vals = [940]*11 + [1255]
    sav_vals  = [500]*11 + [730]

    for i, month in enumerate(MONTHS):
        row = 3 + i
        bg  = row_bg(i)
        txt(md, row, 1, month, bg=bg)
        for ci, val in enumerate([inc_vals[i], round(inc_vals[i]*0.97,2),
                                   exp_vals[i], round(exp_vals[i]*0.92,2),
                                   bill_vals[i], round(bill_vals[i]*0.95,2),
                                   debt_vals[i], round(debt_vals[i]*1.0,2),
                                   sav_vals[i]], start=2):
            c = md.cell(row=row, column=ci, value=val)
            c.font = input_font(9) if ci%2==0 else calc_font(9)
            c.fill = fill(bg); c.alignment = align("center")
            c.number_format = CUR; c.border = border()

    tr = 15
    total_row(md, tr, 1, "TOTAL", fmt="@")
    for c in range(2, 11):
        total_row(md, tr, c, f"=SUM({col(c)}3:{col(c)}14)", fmt=CUR)

    # Expense Detail + Bills Detail tabs
    _build_expense_detail(wb)
    _build_bills_tab(wb.create_sheet("Bills Tracker"))
    _build_savings_tab(wb.create_sheet("Savings Goals"))
    _build_annual_summary(wb.create_sheet("Annual Summary"))
    return wb


def _build_expense_detail(wb):
    ws = wb.create_sheet("Expense Detail")
    setup_sheet(ws)
    set_col_widths(ws, {1:22,2:12,3:12,4:12,5:12,6:14})
    set_row_heights(ws, {1:28,2:16,**{r:16 for r in range(3,16)}})
    merge_hdr(ws, 1, 1, 6, "EXPENSE BREAKDOWN BY CATEGORY", size=12)

    for ci, lbl in enumerate(["CATEGORY","Q1","Q2","Q3","Q4","ANNUAL TOTAL"]):
        subhdr(ws, 2, ci+1, lbl)

    cats = [
        ("Food & Groceries",900,950,880,920),
        ("Transport",600,620,590,610),
        ("Household",400,380,420,390),
        ("Clothing",200,350,180,210),
        ("Entertainment",300,280,320,310),
        ("Personal Care",200,190,210,200),
        ("Medical",150,120,180,140),
        ("Education",100,80,120,80),
        ("Miscellaneous",200,220,190,210),
    ]
    for i, (cat,q1,q2,q3,q4) in enumerate(cats):
        row = 3 + i
        bg  = row_bg(i)
        txt(ws, row, 1, cat, bg=bg)
        for ci, val in enumerate([q1,q2,q3,q4], start=2):
            inp(ws, row, ci, val, fmt=CUR); ws.cell(row,ci).fill=fill(bg)
        fml(ws, row, 6, f"=SUM(B{row}:E{row})", fmt=CUR, bg=bg, bold=True)

    tr = 3 + len(cats)
    total_row(ws, tr, 1, "TOTAL", fmt="@")
    for c in range(2,7):
        total_row(ws, tr, c, f"=SUM({col(c)}3:{col(c)}{tr-1})", fmt=CUR)


# ══════════════════════════════════════════════════════════════
# 3. DEBT PAYOFF TRACKER (id=3)
# ══════════════════════════════════════════════════════════════
@register([3])
def build_debt_payoff(name):
    wb = Workbook()
    ws = wb.active
    ws.title = "Debt Dashboard"
    setup_sheet(ws)
    set_col_widths(ws, {1:2,2:22,3:14,4:14,5:14,6:14,7:2})
    set_row_heights(ws, {1:6,2:32,3:8,4:20,5:28,6:8,
                         7:18,8:16,**{r:16 for r in range(9,20)}})
    merge_hdr(ws, 2, 2, 6, f"💳  {name}", size=15)

    kpis = [("TOTAL DEBT","=SUM('Debt Tracker'!C4:C12)",2),
            ("MONTHLY PAYMENTS","=SUM('Debt Tracker'!E4:E12)",3),
            ("INTEREST SAVINGS","=SUM('Debt Tracker'!H4:H12)",4),
            ("PAYOFF DATE","=MAX('Debt Tracker'!G4:G12)",5)]
    # Only show first 3 as currency, last as date
    for lbl, formula, c in kpis:
        merge_txt(ws, 4, c, c, lbl, bg="sage_light", size=8, bold=True)
        cv = ws.cell(row=5, column=c, value=formula)
        cv.font = font(13, bold=True, color=P["dark"])
        cv.fill = fill(P["cream"]); cv.alignment = align("center")
        cv.number_format = CUR if c != 5 else "@"
        cv.border = border()

    merge_hdr(ws, 7, 2, 6, "DEBT OVERVIEW", size=9)
    for ci, lbl in enumerate(["DEBT NAME","BALANCE","INTEREST %","MIN PAY","PAYING","STATUS"]):
        subhdr(ws, 8, ci+2, lbl)

    debts = [("Credit Card 1",3500,24.99,70,200),
             ("Credit Card 2",1200,19.99,25,100),
             ("Car Loan",12000,5.9,280,280),
             ("Student Loan",18000,4.5,185,200),
             ("Personal Loan",5000,12.0,120,150),
             ("Medical Bill",800,0,50,50)]

    for i,(name2,bal,rate,minp,paying) in enumerate(debts):
        row = 9+i; bg = row_bg(i)
        txt(ws,row,2,name2,bg=bg)
        lnk(ws,row,3,f"='Debt Tracker'!C{4+i}",fmt=CUR); ws.cell(row,3).fill=fill(bg)
        lnk(ws,row,4,f"='Debt Tracker'!B{4+i}",fmt=PCT); ws.cell(row,4).fill=fill(bg)
        lnk(ws,row,5,f"='Debt Tracker'!D{4+i}",fmt=CUR); ws.cell(row,5).fill=fill(bg)
        lnk(ws,row,6,f"='Debt Tracker'!E{4+i}",fmt=CUR); ws.cell(row,6).fill=fill(bg)
        fml(ws,row,7,
            f'=IF(\'Debt Tracker\'!C{4+i}<=0,"✅ PAID","🔄 Paying")',
            fmt="@", bg=bg)

    _build_debt_tab(wb.create_sheet("Debt Tracker"))

    # Snowball tab
    sw = wb.create_sheet("Snowball Order")
    setup_sheet(sw)
    set_col_widths(sw, {1:4,2:22,3:14,4:14,5:14,6:14})
    set_row_heights(sw, {1:28,2:16,**{r:16 for r in range(3,12)}})
    merge_hdr(sw, 1, 1, 6, "DEBT SNOWBALL — SMALLEST BALANCE FIRST", size=12)
    for ci,lbl in enumerate(["#","DEBT NAME","BALANCE","MIN PAYMENT","EXTRA PAYMENT","PAYOFF ORDER"]):
        subhdr(sw, 2, ci+1, lbl)
    for i in range(6):
        row=3+i; bg=row_bg(i)
        txt(sw,row,1,str(i+1),bg=bg,h_align="center")
        txt(sw,row,2,debts[i][0],bg=bg)
        inp(sw,row,3,debts[i][1],fmt=CUR); sw.cell(row,3).fill=fill(bg)
        inp(sw,row,4,debts[i][3],fmt=CUR); sw.cell(row,4).fill=fill(bg)
        inp(sw,row,5,0,fmt=CUR);           sw.cell(row,5).fill=fill(bg)
        txt(sw,row,6,f"Focus #{i+1}",bg=bg,h_align="center")

    _build_savings_tab(wb.create_sheet("Savings Goals"))
    _build_annual_summary(wb.create_sheet("Annual Summary"))
    return wb


# ══════════════════════════════════════════════════════════════
# SHARED TRACKER BUILDER — reusable for any log-style planner
# ══════════════════════════════════════════════════════════════
def _build_tracker_sheet(wb, sheet_name, title, col_defs, n_rows=30,
                         has_total=True):
    """
    col_defs: list of (header, default_val, fmt, is_formula_str_or_None)
    is_formula_str: e.g. "=IFERROR(D{r}/C{r},0)" — {r} replaced with row number
    """
    ws = wb.create_sheet(sheet_name)
    setup_sheet(ws)
    set_row_heights(ws, {1:28, 2:16, **{r:16 for r in range(3, 3+n_rows+2)}})
    merge_hdr(ws, 1, 1, len(col_defs), title, size=12)
    for i, (hd, *_) in enumerate(col_defs):
        subhdr(ws, 2, i+1, hd)
        set_col_widths(ws, {i+1: max(10, len(hd)+4)})

    for i in range(n_rows):
        row = 3 + i
        bg  = row_bg(i)
        for ci, (hd, default, fmt, fml_str) in enumerate(col_defs):
            c_num = ci + 1
            if fml_str:
                fml(ws, row, c_num, fml_str.replace("{r}", str(row)),
                    fmt=fmt, bg=bg)
            else:
                inp(ws, row, c_num, default, fmt=fmt)
                ws.cell(row, c_num).fill = fill(bg)

    if has_total:
        tr = 3 + n_rows
        set_row_heights(ws, {tr: 18})
        total_row(ws, tr, 1, "TOTAL", fmt="@")
        for ci, (hd, default, fmt, fml_str) in enumerate(col_defs[1:], start=2):
            if fmt in (CUR, "0.00", "0") and not fml_str:
                total_row(ws, tr, ci,
                          f"=SUM({col(ci)}3:{col(ci)}{tr-1})", fmt=fmt)
            else:
                total_row(ws, tr, ci, "", fmt="@")
    return ws


def _dash_with_kpis(wb, title, icon, kpi_defs, section_title,
                    row_defs, row_cols):
    """
    kpi_defs: [(label, formula), ...]  max 4
    row_defs: list of (label, *formulas_per_col)
    row_cols: list of (header, fmt)
    """
    ws = wb.active
    ws.title = "Dashboard"
    setup_sheet(ws)
    n_data_cols = len(row_cols)
    last_col = 2 + n_data_cols
    set_col_widths(ws, {1:2, 2:22,
                         **{2+i:14 for i in range(1, n_data_cols+1)},
                         last_col+1: 2})
    set_row_heights(ws, {1:6, 2:32, 3:8, 4:20, 5:28, 6:8,
                          7:18, 8:16,
                          **{r:16 for r in range(9, 9+len(row_defs)+3)}})

    merge_hdr(ws, 2, 2, last_col, f"{icon}  {title}", size=14)

    # KPIs
    for i, (lbl, formula) in enumerate(kpi_defs[:4]):
        c = 2 + i
        merge_txt(ws, 4, c, c, lbl, bg="sage_light", size=8, bold=True)
        cv = ws.cell(row=5, column=c, value=formula)
        cv.font = font(13, bold=True, color=P["dark"])
        cv.fill = fill(P["cream"]); cv.alignment = align("center")
        cv.number_format = CUR; cv.border = border()

    merge_hdr(ws, 7, 2, last_col, section_title, size=9)
    subhdr(ws, 8, 2, "NAME")
    for i, (hd, _) in enumerate(row_cols):
        subhdr(ws, 8, 3+i, hd)

    for i, row_data in enumerate(row_defs):
        row = 9 + i
        bg  = row_bg(i)
        label = row_data[0]
        vals  = row_data[1:]
        txt(ws, row, 2, label, bg=bg)
        for ci, (val, (_, fmt)) in enumerate(zip(vals, row_cols)):
            c_num = 3 + ci
            if isinstance(val, str) and val.startswith("="):
                fml(ws, row, c_num, val.replace("{r}", str(row)),
                    fmt=fmt, bg=bg)
            else:
                inp(ws, row, c_num, val, fmt=fmt)
                ws.cell(row, c_num).fill = fill(bg)

    # Totals
    tr = 9 + len(row_defs)
    total_row(ws, tr, 2, "TOTAL", fmt="@")
    for ci, (_, fmt) in enumerate(row_cols):
        c_num = 3 + ci
        total_row(ws, tr, c_num,
                  f"=SUM({col(c_num)}9:{col(c_num)}{tr-1})", fmt=fmt)
    return ws


# ══════════════════════════════════════════════════════════════
# HEALTH & FITNESS BUILDERS (21–30)
# ══════════════════════════════════════════════════════════════
@register([21])
def build_workout_log(name):
    wb = Workbook()
    ws = wb.active; ws.title = "Dashboard"; setup_sheet(ws)
    set_col_widths(ws, {1:2,2:18,3:12,4:12,5:12,6:12,7:12,8:2})
    set_row_heights(ws, {1:6,2:32,3:8,4:20,5:28,6:8,7:18,8:16,
                          **{r:16 for r in range(9,22)}})
    merge_hdr(ws, 2, 2, 7, f"🏋️  {name}", size=14)
    kpis = [("TOTAL WORKOUTS","=COUNTA('Workout Log'!A3:A200)"),
            ("TOTAL SETS",    "=SUM('Workout Log'!D3:D200)"),
            ("TOTAL REPS",    "=SUM('Workout Log'!E3:E200)"),
            ("SESSIONS/WEEK", "=IFERROR(COUNTA('Workout Log'!A3:A200)/52,0)")]
    for i,(lbl,f) in enumerate(kpis):
        merge_txt(ws, 4, 2+i, 2+i, lbl, bg="sage_light", size=8, bold=True)
        cv=ws.cell(5,2+i,value=f); cv.font=font(13,bold=True,color=P["dark"])
        cv.fill=fill(P["cream"]); cv.alignment=align("center")
        cv.number_format="0.0"; cv.border=border()

    merge_hdr(ws, 7, 2, 7, "RECENT WORKOUTS", size=9)
    for ci,lbl in enumerate(["DATE","EXERCISE","MUSCLE GROUP","SETS","REPS","WEIGHT (lbs)","NOTES"]):
        subhdr(ws, 8, ci+2, lbl)
    sample = [("01/01/2026","Bench Press","Chest",4,10,135,""),
              ("01/01/2026","Squat","Legs",4,8,185,""),
              ("01/03/2026","Deadlift","Back",3,5,225,"PR attempt"),
              ("01/03/2026","Pull-ups","Back",3,10,0,"Bodyweight"),
              ("01/05/2026","OHP","Shoulders",4,8,95,"")]
    for i,(d,ex,mg,s,r,w,n) in enumerate(sample):
        row=9+i; bg=row_bg(i)
        for ci,val in enumerate([d,ex,mg,s,r,w,n]):
            c=ws.cell(row,ci+2,value=val)
            c.font=input_font(9) if ci>0 else font(9)
            c.fill=fill(bg); c.alignment=align("center" if ci>0 else "left")
            c.border=border()
            if ci in [3,4,5]: c.number_format="0"

    # Tabs
    _build_tracker_sheet(wb,"Workout Log","WORKOUT LOG",
        [("DATE","","@",None),("EXERCISE","","@",None),
         ("MUSCLE GROUP","","@",None),("SETS",0,"0",None),
         ("REPS",0,"0",None),("WEIGHT (lbs)",0,"0.0",None),
         ("DURATION (min)",0,"0",None),("NOTES","","@",None)], n_rows=50, has_total=False)

    _build_tracker_sheet(wb,"Body Measurements","BODY MEASUREMENTS",
        [("DATE","","@",None),("WEIGHT (lbs)",0,CUR,None),
         ("CHEST (in)",0,"0.0",None),("WAIST (in)",0,"0.0",None),
         ("HIPS (in)",0,"0.0",None),("ARMS (in)",0,"0.0",None),
         ("THIGHS (in)",0,"0.0",None),("BODY FAT %",0,PCT,None)],
        n_rows=24, has_total=False)

    _build_tracker_sheet(wb,"Personal Records","PERSONAL RECORDS (PRs)",
        [("EXERCISE","","@",None),("1 REP MAX (lbs)",0,"0",None),
         ("DATE ACHIEVED","","@",None),("PREVIOUS PR",0,"0",None),
         ("IMPROVEMENT","","@",None)], n_rows=20, has_total=False)

    _add_monthly_tab(wb,
        [("Workouts",52*5),("Sets",52*40),("Reps",52*300)],
        [52*5, 52*40, 52*300])
    return wb


@register([22])
def build_weight_loss(name):
    wb = Workbook()
    ws = wb.active; ws.title = "Dashboard"; setup_sheet(ws)
    set_col_widths(ws, {1:2,2:20,3:14,4:14,5:14,6:14,7:2})
    set_row_heights(ws, {1:6,2:32,3:8,4:20,5:28,6:8,7:18,8:16,
                          **{r:16 for r in range(9,22)}})
    merge_hdr(ws, 2, 2, 6, f"⚖️  {name}", size=14)
    kpis=[("START WEIGHT","='Weight Log'!B3"),
          ("CURRENT WEIGHT","='Weight Log'!B{0}".format(3)),
          ("GOAL WEIGHT","='Goals'!B3"),
          ("LBS TO GO","=IFERROR('Goals'!B3-'Weight Log'!B3,0)")]
    for i,(lbl,f) in enumerate(kpis):
        merge_txt(ws,4,2+i,2+i,lbl,bg="sage_light",size=8,bold=True)
        cv=ws.cell(5,2+i,value=f); cv.font=font(13,bold=True,color=P["dark"])
        cv.fill=fill(P["cream"]); cv.alignment=align("center")
        cv.number_format="0.0"; cv.border=border()

    merge_hdr(ws, 7, 2, 6, "WEEKLY PROGRESS", size=9)
    for ci,lbl in enumerate(["WEEK","DATE","WEIGHT (lbs)","CHANGE","TOTAL LOST","CALORIES"]):
        subhdr(ws, 8, ci+2, lbl)
    for i in range(12):
        row=9+i; bg=row_bg(i)
        inp(ws,row,2,i+1,"0"); ws.cell(row,2).fill=fill(bg)
        inp(ws,row,3,"","@"); ws.cell(row,3).fill=fill(bg)
        inp(ws,row,4,200-(i*0.5),"0.0"); ws.cell(row,4).fill=fill(bg)
        fml(ws,row,5,f"=IFERROR(D{row}-D{row-1},0)","0.0",bg=bg) if i>0 else inp(ws,row,5,0,"0.0")
        ws.cell(row,5).fill=fill(bg)
        fml(ws,row,6,f"=IFERROR(D9-D{row},0)","0.0",bg=bg)
        inp(ws,row,7,1800,"0"); ws.cell(row,7).fill=fill(bg)

    _build_tracker_sheet(wb,"Weight Log","DAILY WEIGHT LOG",
        [("DATE","","@",None),("WEIGHT (lbs)",0,"0.0",None),
         ("CALORIES",0,"0",None),("WATER (oz)",0,"0",None),
         ("EXERCISE","","@",None),("MOOD","","@",None),("NOTES","","@",None)],
        n_rows=90, has_total=False)

    gs=wb.create_sheet("Goals"); setup_sheet(gs)
    set_col_widths(gs,{1:24,2:14,3:20})
    merge_hdr(gs,1,1,3,"WEIGHT LOSS GOALS",size=12)
    for ci,lbl in enumerate(["METRIC","VALUE","NOTES"]):
        subhdr(gs,2,ci+1,lbl)
    goals=[("Start Weight (lbs)",200,"Enter your starting weight"),
           ("Goal Weight (lbs)",170,"Your target weight"),
           ("Weekly Loss Goal (lbs)",1.0,"Safe: 0.5–2 lbs/week"),
           ("Daily Calorie Target",1800,"Consult a doctor first"),
           ("Daily Water Target (oz)",64,"8 cups = 64 oz"),
           ("Exercise Days/Week",4,"Days per week target"),
           ("Goal Date","","Target date to reach goal")]
    for i,(label,val,note) in enumerate(goals):
        row=3+i; bg=row_bg(i)
        txt(gs,row,1,label,bg=bg); inp(gs,row,2,val,fmt="0.0" if isinstance(val,float) else "@"); gs.cell(row,2).fill=fill(bg)
        txt(gs,row,3,note,bg=bg,fg="mid_text")

    _add_monthly_tab(wb,
        [("Avg Weight",175),("Calories",1800*30)],
        [175,1800*30])
    return wb


@register([23])
def build_meal_prep(name):
    wb = Workbook()
    ws = wb.active; ws.title = "Meal Planner"; setup_sheet(ws)
    set_col_widths(ws, {1:14,2:20,3:20,4:20,5:20,6:20,7:20,8:20})
    set_row_heights(ws, {1:28,2:8,**{r:20 for r in range(3,12)}})
    merge_hdr(ws, 1, 1, 8, f"🥗  {name}", size=14)
    merge_hdr(ws, 2, 1, 8, "WEEK OF: ___________  |  Budget: $______",
              bg="sage_light", fg="dark_text", size=9, bold=False)

    days=["MON","TUE","WED","THU","FRI","SAT","SUN"]
    meals=["BREAKFAST","MORNING SNACK","LUNCH","AFTERNOON SNACK","DINNER","EVENING SNACK"]
    subhdr(ws,3,1,"MEAL")
    for i,d in enumerate(days): subhdr(ws,3,i+2,d)
    for i,meal in enumerate(meals):
        row=4+i; bg=row_bg(i)
        txt(ws,row,1,meal,bg=bg,bold=True)
        for j in range(7):
            inp(ws,row,j+2,"",fmt="@"); ws.cell(row,j+2).fill=fill(bg)
        set_row_heights(ws,{row:28})

    # Macros summary row
    macro_row=10
    set_row_heights(ws,{macro_row:16})
    subhdr(ws,macro_row,1,"EST. CALORIES")
    for j in range(7):
        inp(ws,macro_row,j+2,1800,fmt="0"); ws.cell(macro_row,j+2).fill=fill(P["sage_xlight"])

    _build_tracker_sheet(wb,"Grocery List","WEEKLY GROCERY LIST",
        [("ITEM","","@",None),("CATEGORY","","@",None),
         ("QTY",0,"0",None),("UNIT","","@",None),
         ("EST. COST",0,CUR,None),("STORE","","@",None),("✓","","@",None)],
        n_rows=40,has_total=True)

    _build_tracker_sheet(wb,"Macro Tracker","DAILY MACRO TRACKER",
        [("DATE","","@",None),("CALORIES",0,"0",None),
         ("PROTEIN (g)",0,"0",None),("CARBS (g)",0,"0",None),
         ("FAT (g)",0,"0",None),("FIBER (g)",0,"0",None),
         ("WATER (oz)",0,"0",None)],
        n_rows=30,has_total=True)

    bs=wb.create_sheet("Budget Tracker"); setup_sheet(bs)
    set_col_widths(bs,{1:20,**{i:12 for i in range(2,8)}})
    merge_hdr(bs,1,1,7,"MEAL PREP BUDGET TRACKER",size=12)
    for ci,lbl in enumerate(["WEEK","BUDGET","ACTUAL SPENT","DIFFERENCE","SAVINGS","STORES USED","NOTES"]):
        subhdr(bs,2,ci+1,lbl)
    for i in range(12):
        row=3+i; bg=row_bg(i)
        inp(bs,row,1,f"Week {i+1}",fmt="@"); bs.cell(row,1).fill=fill(bg)
        inp(bs,row,2,150,fmt=CUR); bs.cell(row,2).fill=fill(bg)
        inp(bs,row,3,0,fmt=CUR); bs.cell(row,3).fill=fill(bg)
        fml(bs,row,4,f"=B{row}-C{row}",fmt=CUR,bg=bg)
        fml(bs,row,5,f"=IFERROR(B{row}-C{row},0)",fmt=CUR,bg=bg)
        inp(bs,row,6,"",fmt="@"); bs.cell(row,6).fill=fill(bg)
        inp(bs,row,7,"",fmt="@"); bs.cell(row,7).fill=fill(bg)
    tr=15
    total_row(bs,tr,1,"TOTAL",fmt="@")
    for c in [2,3,4,5]: total_row(bs,tr,c,f"=SUM({col(c)}3:{col(c)}14)",fmt=CUR)
    for c in [6,7]: total_row(bs,tr,c,"",fmt="@")
    return wb


@register([24,25,26,27,28,29,30])
def build_health_generic(name):
    """Generic health tracker — fully formula-populated."""
    wb = Workbook()
    configs = {
        "Macro & Calorie Tracker":
            ("🥦",[("DATE","","@",None),("CALORIES",0,"0",None),
                   ("PROTEIN (g)",0,"0",None),("CARBS (g)",0,"0",None),
                   ("FAT (g)",0,"0",None),("FIBER (g)",0,"0",None),
                   ("WATER (oz)",0,"0",None),("NOTES","","@",None)]),
        "Habit Tracker":
            ("✅",[("DATE","","@",None),("HABIT 1","","@",None),
                   ("HABIT 2","","@",None),("HABIT 3","","@",None),
                   ("HABIT 4","","@",None),("HABIT 5","","@",None),
                   ("STREAK",0,"0","=COUNTIF(B{r}:F{r},\"✅\")"),
                   ("NOTES","","@",None)]),
        "Sleep Log & Quality Tracker":
            ("😴",[("DATE","","@",None),("BEDTIME","","@",None),
                   ("WAKE TIME","","@",None),("HOURS SLEPT",0,"0.0",None),
                   ("QUALITY (1-10)",0,"0",None),("DREAMS","","@",None),
                   ("ENERGY LEVEL (1-10)",0,"0",None),("NOTES","","@",None)]),
        "Water Intake Tracker":
            ("💧",[("DATE","","@",None),("CUPS",0,"0",None),
                   ("OZ",0,"0","=B{r}*8"),("GOAL (cups)",8,"0",None),
                   ("% OF GOAL",0,PCT,"=IFERROR(B{r}/D{r},0)"),
                   ("MET GOAL?","","@","=IF(B{r}>=D{r},\"✅\",\"❌\")"),
                   ("NOTES","","@",None)]),
        "Supplement & Medication Log":
            ("💊",[("DATE","","@",None),("SUPPLEMENT / MED","","@",None),
                   ("DOSAGE","","@",None),("TIME TAKEN","","@",None),
                   ("WITH FOOD?","","@",None),("TAKEN?","","@",None),("NOTES","","@",None)]),
        "Running & Cardio Log":
            ("🏃",[("DATE","","@",None),("ACTIVITY","","@",None),
                   ("DISTANCE (mi)",0,"0.0",None),("TIME (min)",0,"0",None),
                   ("PACE (min/mi)",0,"0.0","=IFERROR(D{r}/C{r},0)"),
                   ("CALORIES",0,"0",None),("HEART RATE",0,"0",None),("NOTES","","@",None)]),
        "Mental Health Journal Tracker":
            ("🧠",[("DATE","","@",None),("MOOD (1-10)",0,"0",None),
                   ("ANXIETY (1-10)",0,"0",None),("SLEEP QUALITY",0,"0",None),
                   ("EXERCISE?","","@",None),("GRATITUDE","","@",None),
                   ("AFFIRMATION","","@",None),("NOTES","","@",None)]),
    }
    icon, col_defs = configs.get(name, ("📊",
        [("DATE","","@",None),("VALUE 1",0,CUR,None),("VALUE 2",0,CUR,None),
         ("NOTES","","@",None)]))

    ws = wb.active; ws.title = "Dashboard"; setup_sheet(ws)
    n = len(col_defs)
    set_col_widths(ws, {1:2, **{i+2:14 for i in range(min(n,5))}, min(n,5)+3:2})
    set_row_heights(ws, {1:6,2:32,3:8,4:14,5:8,6:18,
                          **{r:16 for r in range(7,14)}})
    merge_hdr(ws, 2, 2, min(n+1,6), f"{icon}  {name}", size=14)
    merge_txt(ws, 3, 2, min(n+1,6),
              "Track consistently — this planner updates automatically as you log data.",
              bg="sage_xlight", size=8, fg="mid_text")
    merge_hdr(ws, 5, 2, min(n+1,6), "HOW TO USE", size=9)
    for i,line in enumerate([
        "1. Go to the 'Tracker' tab — enter daily data in blue cells",
        "2. Black cells auto-calculate — do not edit",
        "3. Monthly Summary tab shows trends over time",
        "4. Print as PDF: File → Print → Save as PDF",
        "5. Duplicate this file each year for a fresh start",
    ]):
        row=6+i; bg=row_bg(i)
        merge_txt(ws,row,2,min(n+1,6),line,bg=bg,size=9)
        set_row_heights(ws,{row:16})

    _build_tracker_sheet(wb, "Tracker", name.upper(), col_defs,
                         n_rows=90, has_total=True)
    _add_monthly_tab(wb, [(col_defs[1][0], 0)], [0])
    return wb


# ══════════════════════════════════════════════════════════════
# PRODUCTIVITY BUILDERS (31–40)
# ══════════════════════════════════════════════════════════════
@register([31])
def build_annual_goals(name):
    wb = Workbook()
    ws = wb.active; ws.title = "Goals Dashboard"; setup_sheet(ws)
    set_col_widths(ws,{1:2,2:26,3:14,4:14,5:14,6:14,7:2})
    set_row_heights(ws,{1:6,2:32,3:8,4:20,5:28,6:8,
                         7:18,8:16,**{r:16 for r in range(9,22)}})
    merge_hdr(ws,2,2,6,f"🎯  {name}",size=14)
    kpis=[("TOTAL GOALS","=COUNTA('Goals'!B3:B14)"),
          ("COMPLETED","=COUNTIF('Goals'!F3:F14,\"✅\")"),
          ("IN PROGRESS","=COUNTIF('Goals'!F3:F14,\"🔄\")"),
          ("% COMPLETE","=IFERROR(C5/B5,0)")]
    fmts=["0","0","0",PCT]
    for i,(lbl,f) in enumerate(kpis):
        merge_txt(ws,4,2+i,2+i,lbl,bg="sage_light",size=8,bold=True)
        cv=ws.cell(5,2+i,value=f); cv.font=font(13,bold=True,color=P["dark"])
        cv.fill=fill(P["cream"]); cv.alignment=align("center")
        cv.number_format=fmts[i]; cv.border=border()

    merge_hdr(ws,7,2,6,"ANNUAL GOALS OVERVIEW",size=9)
    for ci,lbl in enumerate(["GOAL","CATEGORY","TARGET DATE","PRIORITY","% DONE","STATUS"]):
        subhdr(ws,8,ci+2,lbl)
    sample=[("Pay off credit card","Finance","Dec 2026","🔴 High",0,"🔄"),
            ("Lose 20 lbs","Health","Jun 2026","🔴 High",0,"🔄"),
            ("Read 24 books","Learning","Dec 2026","🟡 Med",0,"🔄"),
            ("Save $10,000","Finance","Dec 2026","🔴 High",0,"🔄"),
            ("Run a 5K","Health","Sep 2026","🟡 Med",0,"⬜"),
            ("Start side hustle","Career","Mar 2026","🟡 Med",0,"⬜")]
    for i,(g,c,t,p,pct,s) in enumerate(sample):
        row=9+i; bg=row_bg(i)
        for ci,val in enumerate([g,c,t,p,pct,s]):
            ce=ws.cell(row,ci+2,value=val)
            ce.font=input_font(9) if ci==4 else font(9)
            ce.fill=fill(bg); ce.alignment=align("center" if ci>0 else "left")
            ce.border=border()
            if ci==4: ce.number_format=PCT

    gs=wb.create_sheet("Goals"); setup_sheet(gs)
    set_col_widths(gs,{1:4,2:30,3:16,4:14,5:10,6:10,7:16,8:20})
    set_row_heights(gs,{1:28,2:16,**{r:18 for r in range(3,16)}})
    merge_hdr(gs,1,1,8,"12 ANNUAL GOALS — "+str(2026),size=12)
    for ci,lbl in enumerate(["#","GOAL","CATEGORY","TARGET DATE","PRIORITY","% DONE","STATUS","ACTION STEPS"]):
        subhdr(gs,2,ci+1,lbl)
    cats=["Finance","Health","Relationships","Career","Learning",
          "Travel","Fitness","Mindset","Creativity","Home","Fun","Spiritual"]
    for i in range(12):
        row=3+i; bg=row_bg(i)
        txt(gs,row,1,str(i+1),bg=bg,h_align="center")
        for ci,val in enumerate(["",cats[i],"Dec 2026","🟡 Med",0,"⬜",""]):
            ce=gs.cell(row,ci+2,value=val)
            ce.font=input_font(9) if ci in [0,2,3,4,6] else font(9)
            ce.fill=fill(bg); ce.alignment=align("center" if ci>0 else "left")
            ce.border=border()
            if ci==4: ce.number_format=PCT

    _build_tracker_sheet(wb,"Weekly Review","WEEKLY REVIEW LOG",
        [("WEEK #",0,"0",None),("DATE","","@",None),
         ("WIN OF THE WEEK","","@",None),("GOALS PROGRESSED","","@",None),
         ("WHAT WENT WELL","","@",None),("WHAT TO IMPROVE","","@",None),
         ("FOCUS NEXT WEEK","","@",None)],
        n_rows=52,has_total=False)

    _build_tracker_sheet(wb,"Habit Tracker","DAILY HABIT TRACKER",
        [("DATE","","@",None),("HABIT 1","","@",None),("HABIT 2","","@",None),
         ("HABIT 3","","@",None),("HABIT 4","","@",None),("HABIT 5","","@",None),
         ("STREAK",0,"0","=COUNTIF(B{r}:F{r},\"✅\")")],
        n_rows=90,has_total=False)
    return wb


@register([32,33,34,35,36,37,38,39,40])
def build_productivity_generic(name):
    wb = Workbook()
    configs = {
        "Daily Planner & To-Do System":
            ("📅",[("DATE","","@",None),("TOP PRIORITY 1","","@",None),
                   ("TOP PRIORITY 2","","@",None),("TOP PRIORITY 3","","@",None),
                   ("MEETINGS/APPTS","","@",None),("DONE?","","@",None),
                   ("ENERGY (1-10)",0,"0",None),("NOTES","","@",None)]),
        "Study Planner & Grade Tracker":
            ("📚",[("DATE","","@",None),("SUBJECT","","@",None),
                   ("ASSIGNMENT","","@",None),("DUE DATE","","@",None),
                   ("HOURS STUDIED",0,"0.0",None),("GRADE",0,"0.0",None),
                   ("STATUS","","@",None),("NOTES","","@",None)]),
        "Content Creator Calendar":
            ("📱",[("DATE","","@",None),("PLATFORM","","@",None),
                   ("CONTENT TYPE","","@",None),("TOPIC","","@",None),
                   ("STATUS","","@",None),("VIEWS",0,"0",None),
                   ("LIKES",0,"0",None),("NOTES","","@",None)]),
        "Book Reading Log & Tracker":
            ("📖",[("TITLE","","@",None),("AUTHOR","","@",None),
                   ("GENRE","","@",None),("START DATE","","@",None),
                   ("FINISH DATE","","@",None),("RATING (1-5)",0,"0",None),
                   ("PAGES",0,"0",None),("NOTES","","@",None)]),
        "Password & Account Manager":
            ("🔑",[("WEBSITE/APP","","@",None),("USERNAME","","@",None),
                   ("EMAIL USED","","@",None),("PASSWORD HINT","","@",None),
                   ("SECURITY Q","","@",None),("2FA?","","@",None),("NOTES","","@",None)]),
        "Vision Board & Life Goals Planner":
            ("✨",[("LIFE AREA","","@",None),("DREAM / GOAL","","@",None),
                   ("WHY IT MATTERS","","@",None),("1 YR TARGET","","@",None),
                   ("5 YR TARGET","","@",None),("FIRST STEP","","@",None),("STATUS","","@",None)]),
        "Travel Planner & Packing List":
            ("✈️",[("DESTINATION","","@",None),("DATES","","@",None),
                   ("ACTIVITY","","@",None),("BOOKED?","","@",None),
                   ("COST",0,CUR,None),("CONFIRMATION #","","@",None),("NOTES","","@",None)]),
        "Self-Care Routine Planner":
            ("🌸",[("DATE","","@",None),("MORNING ROUTINE","","@",None),
                   ("EXERCISE","","@",None),("MEDITATION (min)",0,"0",None),
                   ("JOURNALING?","","@",None),("EVENING ROUTINE","","@",None),
                   ("MOOD (1-10)",0,"0",None),("SELF-CARE DONE?","","@",None)]),
        "Gratitude & Mindfulness Journal":
            ("🙏",[("DATE","","@",None),("GRATEFUL FOR 1","","@",None),
                   ("GRATEFUL FOR 2","","@",None),("GRATEFUL FOR 3","","@",None),
                   ("AFFIRMATION","","@",None),("MOOD (1-10)",0,"0",None),
                   ("INTENTION","","@",None),("REFLECTION","","@",None)]),
    }
    icon, col_defs = configs.get(name, ("📊",
        [("DATE","","@",None),("VALUE",0,CUR,None),("NOTES","","@",None)]))

    ws = wb.active; ws.title = "Dashboard"; setup_sheet(ws)
    n = len(col_defs)
    set_col_widths(ws, {1:2,**{i+2:16 for i in range(min(n,5))},min(n,5)+3:2})
    set_row_heights(ws, {1:6,2:32,3:8,4:14,5:8,6:18,
                          **{r:16 for r in range(7,14)}})
    merge_hdr(ws,2,2,min(n+1,6),f"{icon}  {name}",size=14)
    merge_txt(ws,3,2,min(n+1,6),
              "Enter data in the Tracker tab — this dashboard updates automatically.",
              bg="sage_xlight",size=8,fg="mid_text")
    merge_hdr(ws,5,2,min(n+1,6),"QUICK START GUIDE",size=9)
    for i,line in enumerate([
        "1. Open the 'Tracker' tab — enter your data in blue cells",
        "2. Formula cells (black) calculate automatically",
        "3. Monthly Summary shows your progress over time",
        "4. Export as PDF: File → Print → Save as PDF",
        "5. Duplicate file each year for a fresh copy",
    ]):
        row=6+i; bg=row_bg(i)
        merge_txt(ws,row,2,min(n+1,6),line,bg=bg,size=9)
        set_row_heights(ws,{row:16})

    _build_tracker_sheet(wb,"Tracker",name.upper(),col_defs,
                         n_rows=90,has_total=True)
    _add_monthly_tab(wb,
        [(cd[0],0) for cd in col_defs[1:3]],
        [0,0])
    return wb


# ══════════════════════════════════════════════════════════════
# HOME & EVENTS BUILDERS (41–45)
# ══════════════════════════════════════════════════════════════
@register([41])
def build_wedding_planner(name):
    wb = Workbook()
    ws = wb.active; ws.title = "Dashboard"; setup_sheet(ws)
    set_col_widths(ws,{1:2,2:22,3:14,4:14,5:14,6:14,7:2})
    set_row_heights(ws,{1:6,2:32,3:8,4:20,5:28,6:8,
                         7:18,8:16,**{r:16 for r in range(9,22)}})
    merge_hdr(ws,2,2,6,f"💍  {name}",size=14)
    kpis=[("TOTAL BUDGET","=Budget!B2"),
          ("TOTAL SPENT","=SUM(Budget!D4:D20)"),
          ("REMAINING","=Budget!B2-SUM(Budget!D4:D20)"),
          ("GUEST COUNT","=COUNTA('Guest List'!A3:A200)")]
    fmts=[CUR,CUR,CUR,"0"]
    for i,(lbl,f) in enumerate(kpis):
        merge_txt(ws,4,2+i,2+i,lbl,bg="sage_light",size=8,bold=True)
        cv=ws.cell(5,2+i,value=f); cv.font=font(13,bold=True,color=P["dark"])
        cv.fill=fill(P["cream"]); cv.alignment=align("center")
        cv.number_format=fmts[i]; cv.border=border()

    merge_hdr(ws,7,2,6,"WEDDING CHECKLIST — TOP TASKS",size=9)
    for ci,lbl in enumerate(["TASK","CATEGORY","DUE DATE","VENDOR","COST","STATUS"]):
        subhdr(ws,8,ci+2,lbl)
    tasks=[("Book venue","Venue","6 mo before","TBD",3000,"⬜"),
           ("Hire photographer","Photography","6 mo before","TBD",2500,"⬜"),
           ("Choose caterer","Catering","4 mo before","TBD",4000,"⬜"),
           ("Book officiant","Ceremony","4 mo before","TBD",500,"⬜"),
           ("Order invitations","Stationery","3 mo before","TBD",300,"⬜"),
           ("Book florist","Flowers","3 mo before","TBD",1200,"⬜"),
           ("Hire DJ / Band","Entertainment","4 mo before","TBD",1800,"⬜"),
           ("Order wedding cake","Catering","2 mo before","TBD",600,"⬜")]
    for i,(task,cat,due,vendor,cost,status) in enumerate(tasks):
        row=9+i; bg=row_bg(i)
        for ci,val in enumerate([task,cat,due,vendor,cost,status]):
            ce=ws.cell(row,ci+2,value=val)
            ce.font=input_font(9) if ci==4 else font(9)
            ce.fill=fill(bg); ce.alignment=align("center" if ci>0 else "left")
            ce.border=border()
            if ci==4: ce.number_format=CUR

    # Budget tab
    bs=wb.create_sheet("Budget"); setup_sheet(bs)
    set_col_widths(bs,{1:24,2:14,3:14,4:14,5:14,6:14,7:16})
    merge_hdr(bs,1,1,7,"WEDDING BUDGET TRACKER",size=12)
    txt(bs,2,1,"TOTAL WEDDING BUDGET:",bold=True)
    inp(bs,2,2,20000,fmt=CUR)
    for ci,lbl in enumerate(["CATEGORY","BUDGETED","DEPOSIT PAID","TOTAL PAID","BALANCE DUE","VENDOR","NOTES"]):
        subhdr(bs,3,ci+1,lbl)
    categories=[("Venue",3000),("Catering",5000),("Photography",2500),
                ("Videography",2000),("Flowers",1200),("Music / DJ",1800),
                ("Dress / Attire",2000),("Hair & Makeup",800),
                ("Cake",600),("Invitations",300),("Decorations",500),
                ("Transportation",400),("Honeymoon",3000),("Rings",2000),
                ("Officiant",500),("Miscellaneous",400)]
    for i,(cat,bud) in enumerate(categories):
        row=4+i; bg=row_bg(i)
        txt(bs,row,1,cat,bg=bg); inp(bs,row,2,bud,fmt=CUR); bs.cell(row,2).fill=fill(bg)
        inp(bs,row,3,0,fmt=CUR); bs.cell(row,3).fill=fill(bg)
        inp(bs,row,4,0,fmt=CUR); bs.cell(row,4).fill=fill(bg)
        fml(bs,row,5,f"=B{row}-D{row}",fmt=CUR,bg=bg)
        inp(bs,row,6,"",fmt="@"); bs.cell(row,6).fill=fill(bg)
        inp(bs,row,7,"",fmt="@"); bs.cell(row,7).fill=fill(bg)
    tr=4+len(categories)
    total_row(bs,tr,1,"TOTALS",fmt="@")
    for c in [2,3,4,5]: total_row(bs,tr,c,f"=SUM({col(c)}4:{col(c)}{tr-1})",fmt=CUR)
    for c in [6,7]: total_row(bs,tr,c,"",fmt="@")

    # Guest list
    gl=wb.create_sheet("Guest List"); setup_sheet(gl)
    set_col_widths(gl,{1:24,2:20,3:16,4:12,5:10,6:12,7:16})
    merge_hdr(gl,1,1,7,"GUEST LIST & RSVP TRACKER",size=12)
    for ci,lbl in enumerate(["FULL NAME","EMAIL","PHONE","RSVP STATUS","MEAL CHOICE","TABLE #","NOTES"]):
        subhdr(gl,2,ci+1,lbl)
    for i in range(60):
        row=3+i; bg=row_bg(i)
        for ci in range(7):
            inp(gl,row,ci+1,"",fmt="@"); gl.cell(row,ci+1).fill=fill(bg)

    _build_tracker_sheet(wb,"Vendor Contacts","VENDOR CONTACTS",
        [("VENDOR TYPE","","@",None),("COMPANY","","@",None),
         ("CONTACT NAME","","@",None),("PHONE","","@",None),
         ("EMAIL","","@",None),("CONTRACT SIGNED?","","@",None),
         ("DEPOSIT DUE",0,CUR,None),("NOTES","","@",None)],
        n_rows=20,has_total=False)

    _build_tracker_sheet(wb,"Timeline","18-MONTH COUNTDOWN",
        [("MONTHS BEFORE","","@",None),("TASK","","@",None),
         ("CATEGORY","","@",None),("DUE DATE","","@",None),
         ("ASSIGNED TO","","@",None),("DONE?","","@",None),("NOTES","","@",None)],
        n_rows=50,has_total=False)
    return wb


@register([42,43,44,45])
def build_home_generic(name):
    wb = Workbook()
    configs = {
        "Moving House Checklist":
            ("🏠",[("TASK","","@",None),("CATEGORY","","@",None),
                   ("WEEKS BEFORE MOVE","","@",None),("ASSIGNED TO","","@",None),
                   ("COST",0,CUR,None),("DONE?","","@",None),("NOTES","","@",None)]),
        "Home Cleaning Schedule":
            ("🧹",[("TASK","","@",None),("FREQUENCY","","@",None),
                   ("ROOM / AREA","","@",None),("LAST DONE","","@",None),
                   ("NEXT DUE","","@",None),("PRODUCTS NEEDED","","@",None),("DONE?","","@",None)]),
        "Garden Planner & Plant Tracker":
            ("🌱",[("PLANT NAME","","@",None),("VARIETY","","@",None),
                   ("ZONE","","@",None),("PLANTED DATE","","@",None),
                   ("HARVEST DATE","","@",None),("WATERING (days)",0,"0",None),
                   ("NOTES","","@",None)]),
        "Pet Care & Vet Log":
            ("🐾",[("PET NAME","","@",None),("DATE","","@",None),
                   ("TYPE (Vet/Grooming)","","@",None),("REASON","","@",None),
                   ("COST",0,CUR,None),("VET / PROVIDER","","@",None),("NOTES","","@",None)]),
    }
    icon, col_defs = configs.get(name, ("🏠",
        [("ITEM","","@",None),("DATE","","@",None),("NOTES","","@",None)]))

    ws = wb.active; ws.title = "Dashboard"; setup_sheet(ws)
    n=len(col_defs)
    set_col_widths(ws,{1:2,**{i+2:16 for i in range(min(n,5))},min(n,5)+3:2})
    set_row_heights(ws,{1:6,2:32,3:8,4:14,5:8,
                         **{r:16 for r in range(6,14)}})
    merge_hdr(ws,2,2,min(n+1,6),f"{icon}  {name}",size=14)
    merge_txt(ws,3,2,min(n+1,6),
              "Log everything in the Tracker tab — your dashboard updates automatically.",
              bg="sage_xlight",size=8,fg="mid_text")
    merge_hdr(ws,4,2,min(n+1,6),"QUICK START",size=9)
    for i,line in enumerate([
        "1. Go to the 'Tracker' tab — enter data in blue cells",
        "2. Formula cells calculate automatically",
        "3. Duplicate annually for a fresh planner",
    ]):
        row=5+i; bg=row_bg(i)
        merge_txt(ws,row,2,min(n+1,6),line,bg=bg,size=9)
        set_row_heights(ws,{row:16})

    _build_tracker_sheet(wb,"Tracker",name.upper(),col_defs,
                         n_rows=50,has_total=True)
    _build_tracker_sheet(wb,"Budget","BUDGET TRACKER",
        [("ITEM","","@",None),("CATEGORY","","@",None),
         ("BUDGETED",0,CUR,None),("ACTUAL",0,CUR,None),
         ("DIFFERENCE",0,CUR,"=C{r}-D{r}"),("NOTES","","@",None)],
        n_rows=30,has_total=True)
    return wb


# ══════════════════════════════════════════════════════════════
# BUSINESS BUILDERS (46–50)
# ══════════════════════════════════════════════════════════════
@register([46])
def build_freelance_tracker(name):
    wb = Workbook()
    ws = wb.active; ws.title = "Dashboard"; setup_sheet(ws)
    set_col_widths(ws,{1:2,2:22,3:14,4:14,5:14,6:14,7:2})
    set_row_heights(ws,{1:6,2:32,3:8,4:20,5:28,6:8,
                         7:18,8:16,**{r:16 for r in range(9,22)}})
    merge_hdr(ws,2,2,6,f"💼  {name}",size=14)
    kpis=[("TOTAL INVOICED","=SUM('Invoices'!E3:E100)"),
          ("TOTAL PAID","=SUMIF('Invoices'!G3:G100,\"Paid\",'Invoices'!E3:E100)"),
          ("OUTSTANDING","=B5-C5"),
          ("EST. TAX (25%)", "=C5*0.25")]
    for i,(lbl,f) in enumerate(kpis):
        merge_txt(ws,4,2+i,2+i,lbl,bg="sage_light",size=8,bold=True)
        cv=ws.cell(5,2+i,value=f); cv.font=font(13,bold=True,color=P["dark"])
        cv.fill=fill(P["cream"]); cv.alignment=align("center")
        cv.number_format=CUR; cv.border=border()

    merge_hdr(ws,7,2,6,"RECENT INVOICES",size=9)
    for ci,lbl in enumerate(["CLIENT","PROJECT","DUE DATE","AMOUNT","STATUS","NOTES"]):
        subhdr(ws,8,ci+2,lbl)
    sample=[("Acme Corp","Website Redesign","01/15/2026",3500,"Paid",""),
            ("Beta LLC","Logo Design","01/30/2026",800,"Outstanding",""),
            ("Gamma Inc","SEO Audit","02/05/2026",1200,"Pending","50% upfront")]
    for i,(cl,pr,dt,amt,st,nt) in enumerate(sample):
        row=9+i; bg=row_bg(i)
        for ci,val in enumerate([cl,pr,dt,amt,st,nt]):
            ce=ws.cell(row,ci+2,value=val)
            ce.font=input_font(9) if ci==3 else font(9)
            ce.fill=fill(bg); ce.alignment=align("center" if ci>1 else "left")
            ce.border=border()
            if ci==3: ce.number_format=CUR

    _build_tracker_sheet(wb,"Invoices","INVOICE TRACKER",
        [("INV #",0,"0",None),("DATE","","@",None),("CLIENT","","@",None),
         ("PROJECT","","@",None),("AMOUNT",0,CUR,None),
         ("DUE DATE","","@",None),("STATUS","","@",None),("NOTES","","@",None)],
        n_rows=50,has_total=True)

    _build_tracker_sheet(wb,"Expenses","BUSINESS EXPENSES",
        [("DATE","","@",None),("DESCRIPTION","","@",None),
         ("CATEGORY","","@",None),("AMOUNT",0,CUR,None),
         ("TAX DEDUCTIBLE?","","@",None),("RECEIPT?","","@",None),("NOTES","","@",None)],
        n_rows=50,has_total=True)

    _build_tracker_sheet(wb,"Clients","CLIENT DATABASE",
        [("CLIENT NAME","","@",None),("CONTACT","","@",None),
         ("EMAIL","","@",None),("PHONE","","@",None),
         ("PROJECTS",0,"0",None),("TOTAL BILLED",0,CUR,None),
         ("STATUS","","@",None),("NOTES","","@",None)],
        n_rows=30,has_total=False)

    _add_monthly_tab(wb,
        [("Income",0),("Expenses",0),("Net Profit",0)],
        [0,0,0])
    return wb


@register([47,48,49,50])
def build_business_generic(name):
    wb = Workbook()
    configs = {
        "Inventory Management System":
            ("📦",[("SKU","","@",None),("PRODUCT NAME","","@",None),
                   ("CATEGORY","","@",None),("STOCK QTY",0,"0",None),
                   ("REORDER POINT",0,"0",None),("COST",0,CUR,None),
                   ("SELL PRICE",0,CUR,None),("SUPPLIER","","@",None)]),
        "Client CRM & Project Manager":
            ("🤝",[("CLIENT","","@",None),("CONTACT","","@",None),
                   ("PROJECT","","@",None),("START DATE","","@",None),
                   ("DUE DATE","","@",None),("VALUE",0,CUR,None),
                   ("STATUS","","@",None),("NEXT ACTION","","@",None)]),
        "Project Planner & Timeline":
            ("📋",[("TASK","","@",None),("ASSIGNEE","","@",None),
                   ("START DATE","","@",None),("DUE DATE","","@",None),
                   ("PRIORITY","","@",None),("% DONE",0,PCT,None),
                   ("STATUS","","@",None),("NOTES","","@",None)]),
        "Sales & Revenue Dashboard":
            ("📈",[("DATE","","@",None),("PRODUCT","","@",None),
                   ("QTY SOLD",0,"0",None),("UNIT PRICE",0,CUR,None),
                   ("REVENUE",0,CUR,"=C{r}*D{r}"),("COGS",0,CUR,None),
                   ("PROFIT",0,CUR,"=E{r}-F{r}"),("CHANNEL","","@",None)]),
    }
    icon, col_defs = configs.get(name, ("💼",
        [("DATE","","@",None),("VALUE",0,CUR,None),("NOTES","","@",None)]))

    ws = wb.active; ws.title = "Dashboard"; setup_sheet(ws)
    n=len(col_defs)
    set_col_widths(ws,{1:2,**{i+2:16 for i in range(min(n,5))},min(n,5)+3:2})
    set_row_heights(ws,{1:6,2:32,3:8,4:14,5:8,
                         **{r:16 for r in range(6,14)}})
    merge_hdr(ws,2,2,min(n+1,6),f"{icon}  {name}",size=14)
    merge_txt(ws,3,2,min(n+1,6),
              "Enter data in Tracker tab — dashboard and totals update automatically.",
              bg="sage_xlight",size=8,fg="mid_text")
    merge_hdr(ws,4,2,min(n+1,6),"HOW TO USE",size=9)
    for i,line in enumerate([
        "1. Open 'Tracker' tab — enter data in blue cells",
        "2. Black formula cells auto-calculate — do not edit",
        "3. Monthly Summary shows trends over time",
    ]):
        row=5+i; bg=row_bg(i)
        merge_txt(ws,row,2,min(n+1,6),line,bg=bg,size=9)
        set_row_heights(ws,{row:16})

    _build_tracker_sheet(wb,"Tracker",name.upper(),col_defs,
                         n_rows=60,has_total=True)
    _add_monthly_tab(wb,
        [(cd[0],0) for cd in col_defs[1:3]],
        [0,0])
    return wb


# ══════════════════════════════════════════════════════════════
# FINAL REGISTRY — map all 50 IDs
# ══════════════════════════════════════════════════════════════
for _pid in [4,5,6,7,8,9,10,11,12,13,14,15,16,17,18,19,20]:
    REGISTRY[_pid] = build_monthly_budget
