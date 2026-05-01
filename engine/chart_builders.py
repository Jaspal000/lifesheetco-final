"""
LifeSheetCo — Chart-enriched builders.
Each function takes a completed wb (already has data tabs) and ADDS charts.
Call after the base builder has run.
"""
from openpyxl.chart import Reference
from engine.charts import clustered_bar, stacked_bar, pie, line, area


def add_charts_paycheck_budget(wb):
    """
    Charts for Paycheck Budget Planner:
    1. Dashboard — clustered bar: Budgeted vs Spent per category
    2. Paycheck 1 — pie: spending breakdown
    3. Paycheck 2 — pie: spending breakdown
    4. Annual Summary — line: monthly income vs expenses
    """
    # ── Dashboard: Budgeted vs Actual bar chart ───────────────
    ws = wb["Dashboard"]
    # Category labels col B rows 9..20, Budgeted col C, Spent col D
    last_cat_row = 20
    cat_ref  = Reference(ws, min_col=2, min_row=9, max_row=last_cat_row)
    data_ref = Reference(ws, min_col=3, max_col=4,
                         min_row=8, max_row=last_cat_row)
    clustered_bar(ws, data_ref, cat_ref,
                  title="Budgeted vs Actual Spending",
                  w=16, h=12, anchor="H7")

    # ── Paycheck 1: Pie — spending by category ────────────────
    ws2 = wb["Paycheck 1"]
    # Categories col A rows 6..20, Actual col C
    n_cats = 15
    pie_cats = Reference(ws2, min_col=1, min_row=6, max_row=6+n_cats-1)
    pie_data = Reference(ws2, min_col=3, min_row=5, max_row=5+n_cats)
    pie(ws2, pie_data, pie_cats,
        title="Spending Breakdown — Paycheck 1",
        w=13, h=11, anchor="H5", n_slices=n_cats)

    # ── Paycheck 2: Pie ───────────────────────────────────────
    ws3 = wb["Paycheck 2"]
    pie_cats3 = Reference(ws3, min_col=1, min_row=6, max_row=6+n_cats-1)
    pie_data3 = Reference(ws3, min_col=3, min_row=5, max_row=5+n_cats)
    pie(ws3, pie_data3, pie_cats3,
        title="Spending Breakdown — Paycheck 2",
        w=13, h=11, anchor="H5", n_slices=n_cats)

    # ── Annual Summary: Line — income vs expenses trend ───────
    ws7 = wb["Annual Summary"]
    # Months col B..M row headers row 2, data rows 3-9
    mon_ref  = Reference(ws7, min_col=2, max_col=13, min_row=2, max_row=2)
    data_ref7 = Reference(ws7, min_col=2, max_col=13,
                          min_row=2, max_row=8)   # includes header
    line(ws7, data_ref7, mon_ref,
         title="Annual Budget vs Actual by Category",
         w=20, h=12, anchor="A11")


def add_charts_monthly_budget(wb):
    """
    Charts for Monthly Budget Planner:
    1. Dashboard — line: monthly income vs expenses over 12 months
    2. Dashboard — pie: expense breakdown
    3. Expense Detail — horizontal bar: expenses by category
    """
    ws = wb["Dashboard"]
    # Months col C rows 9-20, values cols C-G
    mon_ref  = Reference(ws, min_col=2, min_row=9, max_row=20)
    data_ref = Reference(ws, min_col=3, max_col=7,
                         min_row=8, max_row=20)
    line(ws, data_ref, mon_ref,
         title="Monthly Budget Trend",
         w=18, h=12, anchor="H7")

    # Expense Detail pie
    if "Expense Detail" in wb.sheetnames:
        ex = wb["Expense Detail"]
        cat_ref  = Reference(ex, min_col=1, min_row=3, max_row=11)
        data_ref_ex = Reference(ex, min_col=6, min_row=2, max_row=11)
        pie(ex, data_ref_ex, cat_ref,
            title="Annual Expenses by Category",
            w=14, h=10, anchor="H3", n_slices=9)

        # Stacked bar: Q1-Q4 per category
        cat_ref2  = Reference(ex, min_col=1, min_row=3, max_row=11)
        data_ref2 = Reference(ex, min_col=2, max_col=5,
                              min_row=2, max_row=11)
        stacked_bar(ex, data_ref2, cat_ref2,
                    title="Quarterly Expense Breakdown",
                    w=16, h=10, anchor="H14")


def add_charts_debt_payoff(wb):
    """
    Charts for Debt Payoff Tracker:
    1. Debt Tracker — horizontal bar: balance by debt
    2. Debt Tracker — line: payoff timeline
    3. Dashboard — pie: debt breakdown
    """
    if "Debt Tracker" not in wb.sheetnames:
        return
    dt = wb["Debt Tracker"]
    n_debts = 6
    # Balances: col C rows 4..9, debt names col A
    cat_ref  = Reference(dt, min_col=1, min_row=4, max_row=4+n_debts-1)
    data_ref = Reference(dt, min_col=3, min_row=3, max_row=3+n_debts)
    horizontal_bar_wrap(dt, data_ref, cat_ref,
                        title="Current Debt Balances",
                        w=14, h=10, anchor="I3")

    # Pie breakdown on dashboard
    ws = wb["Debt Dashboard"]
    pie_data = Reference(dt, min_col=3, min_row=3, max_row=3+n_debts)
    pie_cats = Reference(dt, min_col=1, min_row=4, max_row=4+n_debts-1)
    pie(ws, pie_data, pie_cats,
        title="Debt Breakdown",
        w=13, h=10, anchor="H7", n_slices=n_debts)


def horizontal_bar_wrap(ws, data_ref, cat_ref, title="", w=14, h=10, anchor="I3"):
    """Wrapper to avoid circular import — uses BarChart directly."""
    from openpyxl.chart import BarChart
    from engine.charts import PALETTE, _apply_palette
    chart = BarChart()
    chart.type = "bar"
    chart.grouping = "clustered"
    chart.title = title or None
    chart.style = 10
    chart.width = w; chart.height = h
    chart.legend.position = "b"
    chart.add_data(data_ref, titles_from_data=True)
    chart.set_categories(cat_ref)
    _apply_palette(chart.series)
    ws.add_chart(chart, anchor)


def add_charts_workout(wb):
    """
    Charts for Workout Log:
    1. Workout Log — bar: sets per workout
    2. Body Measurements — line: weight over time
    """
    if "Workout Log" in wb.sheetnames:
        wl = wb["Workout Log"]
        # Date col A rows 3-52, Sets col D
        cat_ref  = Reference(wl, min_col=1, min_row=3, max_row=52)
        data_ref = Reference(wl, min_col=4, min_row=2, max_row=52)
        clustered_bar(wl, data_ref, cat_ref,
                      title="Sets Per Session",
                      w=16, h=10, anchor="J3")

    if "Body Measurements" in wb.sheetnames:
        bm = wb["Body Measurements"]
        cat_ref  = Reference(bm, min_col=1, min_row=3, max_row=26)
        data_ref = Reference(bm, min_col=2, min_row=2, max_row=26)
        line(bm, data_ref, cat_ref,
             title="Weight Over Time",
             w=16, h=10, anchor="J3")


def add_charts_weight_loss(wb):
    """
    Charts for Weight Loss Tracker:
    1. Weight Log — line: weight trend
    2. Dashboard — bar: weekly progress
    """
    if "Weight Log" in wb.sheetnames:
        wl = wb["Weight Log"]
        cat_ref  = Reference(wl, min_col=1, min_row=3, max_row=92)
        data_ref = Reference(wl, min_col=2, min_row=2, max_row=92)
        line(wl, data_ref, cat_ref,
             title="Daily Weight Trend",
             w=18, h=11, anchor="J3")

    ws = wb["Dashboard"]
    # Weekly weight col D rows 9-20
    cat_ref  = Reference(ws, min_col=2, min_row=9, max_row=20)
    data_ref = Reference(ws, min_col=4, min_row=8, max_row=20)
    line(ws, data_ref, cat_ref,
         title="Weekly Weight Progress",
         w=16, h=11, anchor="H7")


def add_charts_meal_prep(wb):
    """
    Charts for Meal Prep Planner:
    1. Macro Tracker — line: calories over time
    2. Budget Tracker — bar: budget vs spent weekly
    """
    if "Macro Tracker" in wb.sheetnames:
        mt = wb["Macro Tracker"]
        cat_ref  = Reference(mt, min_col=1, min_row=3, max_row=32)
        data_ref = Reference(mt, min_col=2, max_col=5,
                             min_row=2, max_row=32)
        line(mt, data_ref, cat_ref,
             title="Daily Macros Trend",
             w=18, h=11, anchor="J3")

    if "Budget Tracker" in wb.sheetnames:
        bt = wb["Budget Tracker"]
        cat_ref  = Reference(bt, min_col=1, min_row=3, max_row=14)
        data_ref = Reference(bt, min_col=2, max_col=3,
                             min_row=2, max_row=14)
        clustered_bar(bt, data_ref, cat_ref,
                      title="Budget vs Spent — Weekly",
                      w=16, h=10, anchor="J3")


def add_charts_annual_goals(wb):
    """
    Charts for Annual Goal Planner:
    1. Goals — bar: % complete per goal
    2. Weekly Review — line: cumulative goals progressed
    """
    if "Goals" not in wb.sheetnames:
        return
    gs = wb["Goals"]
    cat_ref  = Reference(gs, min_col=2, min_row=3, max_row=14)
    data_ref = Reference(gs, min_col=6, min_row=2, max_row=14)
    horizontal_bar_wrap(gs, data_ref, cat_ref,
                        title="Goal Completion %",
                        w=14, h=12, anchor="J3")


def add_charts_wedding(wb):
    """
    Charts for Wedding Planner:
    1. Budget — pie: spending by category
    2. Budget — bar: budgeted vs paid
    """
    if "Budget" not in wb.sheetnames:
        return
    bs = wb["Budget"]
    n_cats = 16
    cat_ref  = Reference(bs, min_col=1, min_row=4, max_row=4+n_cats-1)
    pie_data = Reference(bs, min_col=2, min_row=3, max_row=3+n_cats)
    pie(bs, pie_data, cat_ref,
        title="Budget by Category",
        w=14, h=11, anchor="I4", n_slices=n_cats)

    bar_data = Reference(bs, min_col=2, max_col=4,
                         min_row=3, max_row=3+n_cats)
    clustered_bar(bs, bar_data, cat_ref,
                  title="Budgeted vs Paid",
                  w=16, h=11, anchor="I16")


def add_charts_freelance(wb):
    """
    Charts for Freelance Tracker:
    1. Invoices — bar: monthly revenue
    2. Expenses — pie: expenses by category
    """
    if "Monthly Tracker" in wb.sheetnames:
        mt = wb["Monthly Tracker"]
        cat_ref  = Reference(mt, min_col=1, min_row=3, max_row=14)
        data_ref = Reference(mt, min_col=2, max_col=3,
                             min_row=2, max_row=14)
        clustered_bar(mt, data_ref, cat_ref,
                      title="Monthly Income vs Expenses",
                      w=16, h=11, anchor="F3")

    if "Expenses" in wb.sheetnames:
        ex = wb["Expenses"]
        cat_ref  = Reference(ex, min_col=3, min_row=3, max_row=52)
        data_ref = Reference(ex, min_col=4, min_row=2, max_row=52)
        pie(ex, data_ref, cat_ref,
            title="Expenses by Category",
            w=13, h=10, anchor="J3", n_slices=10)


def add_charts_sales(wb):
    """
    Charts for Sales Dashboard:
    1. Tracker — line: daily revenue trend
    2. Tracker — bar: revenue by product
    """
    if "Tracker" not in wb.sheetnames:
        return
    tr = wb["Tracker"]
    cat_ref  = Reference(tr, min_col=1, min_row=3, max_row=62)
    rev_ref  = Reference(tr, min_col=5, min_row=2, max_row=62)
    line(tr, rev_ref, cat_ref,
         title="Daily Revenue Trend",
         w=18, h=11, anchor="J3")

    prod_ref  = Reference(tr, min_col=2, min_row=3, max_row=62)
    data_ref2 = Reference(tr, min_col=5, min_row=2, max_row=62)
    horizontal_bar_wrap(tr, data_ref2, prod_ref,
                        title="Revenue by Product",
                        w=16, h=11, anchor="J16")


def add_charts_habit(wb):
    """
    Charts for Habit Tracker:
    1. Tracker — bar: daily streak count
    """
    if "Tracker" not in wb.sheetnames:
        return
    tr = wb["Tracker"]
    cat_ref  = Reference(tr, min_col=1, min_row=3, max_row=92)
    data_ref = Reference(tr, min_col=7, min_row=2, max_row=92)
    line(tr, data_ref, cat_ref,
         title="Daily Habit Streak",
         w=18, h=11, anchor="J3")


def add_charts_running(wb):
    """
    Charts for Running & Cardio Log:
    1. Tracker — line: distance over time
    2. Tracker — bar: pace trend
    """
    if "Tracker" not in wb.sheetnames:
        return
    tr = wb["Tracker"]
    cat_ref   = Reference(tr, min_col=1, min_row=3, max_row=92)
    dist_ref  = Reference(tr, min_col=3, min_row=2, max_row=92)
    line(tr, dist_ref, cat_ref,
         title="Distance Over Time",
         w=18, h=10, anchor="J3")

    pace_ref = Reference(tr, min_col=5, min_row=2, max_row=92)
    line(tr, pace_ref, cat_ref,
         title="Pace Trend (min/mi)",
         w=18, h=10, anchor="J16")


# ── CHART DISPATCHER ──────────────────────────────────────────
CHART_MAP = {
    1:  add_charts_paycheck_budget,
    2:  add_charts_monthly_budget,
    3:  add_charts_debt_payoff,
    21: add_charts_workout,
    22: add_charts_weight_loss,
    23: add_charts_meal_prep,
    25: add_charts_habit,
    29: add_charts_running,
    31: add_charts_annual_goals,
    41: add_charts_wedding,
    46: add_charts_freelance,
    50: add_charts_sales,
}

# Money planners 4-20 get monthly budget charts
for _i in range(4, 21):
    CHART_MAP[_i] = add_charts_monthly_budget


def add_charts_generic_tracker(wb):
    """
    Universal chart for any planner with a Tracker tab.
    Adds a line chart on columns 2-3 and a bar on column 2.
    """
    if "Tracker" not in wb.sheetnames:
        return
    tr = wb["Tracker"]
    max_r = min(tr.max_row, 92)
    if max_r < 4:
        return
    max_c = min(tr.max_column, 8)

    # Line chart — first numeric column over rows
    cat_ref  = Reference(tr, min_col=1, min_row=3, max_row=max_r)
    data_ref = Reference(tr, min_col=2, max_col=min(3, max_c),
                         min_row=2, max_row=max_r)
    line(tr, data_ref, cat_ref,
         title="Progress Over Time",
         w=18, h=11, anchor="J3")

    # Bar chart — second numeric column
    if max_c >= 3:
        bar_data = Reference(tr, min_col=2, max_col=min(4, max_c),
                             min_row=2, max_row=max_r)
        clustered_bar(tr, bar_data, cat_ref,
                      title="Category Breakdown",
                      w=16, h=10, anchor="J16")


CHART_MAP.update({
    24: add_charts_generic_tracker,
    26: add_charts_generic_tracker,
    28: add_charts_generic_tracker,
    30: add_charts_generic_tracker,
    32: add_charts_generic_tracker,
    33: add_charts_generic_tracker,
    34: add_charts_generic_tracker,
    35: add_charts_generic_tracker,
    36: add_charts_generic_tracker,
    37: add_charts_generic_tracker,
    38: add_charts_generic_tracker,
    39: add_charts_generic_tracker,
    40: add_charts_generic_tracker,
    42: add_charts_generic_tracker,
    43: add_charts_generic_tracker,
    44: add_charts_generic_tracker,
    45: add_charts_generic_tracker,
    47: add_charts_generic_tracker,
    48: add_charts_generic_tracker,
    49: add_charts_generic_tracker,
})


def add_charts_water(wb):
    """Water Intake Tracker — bar chart on cups and % of goal."""
    if "Tracker" not in wb.sheetnames:
        return
    tr = wb["Tracker"]
    max_r = min(tr.max_row, 92)
    cat_ref  = Reference(tr, min_col=1, min_row=3, max_row=max_r)
    # Cups col 2, OZ col 3
    data_ref = Reference(tr, min_col=2, max_col=3,
                         min_row=2, max_row=max_r)
    clustered_bar(tr, data_ref, cat_ref,
                  title="Daily Water Intake (Cups & Oz)",
                  w=18, h=11, anchor="J3")
    # % of goal col 5
    pct_ref = Reference(tr, min_col=5, min_row=2, max_row=max_r)
    line(tr, pct_ref, cat_ref,
         title="% of Daily Hydration Goal",
         w=18, h=10, anchor="J16")


CHART_MAP[27] = add_charts_water


def add_charts(product_id, wb):
    fn = CHART_MAP.get(product_id)
    if fn:
        try:
            fn(wb)
        except Exception as e:
            pass
    return wb
