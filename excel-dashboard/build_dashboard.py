"""Build an operations sales dashboard workbook with synthetic data.

The workbook is formula-driven: change the Location / Channel dropdowns on the
Dashboard sheet and the KPI cards and monthly trend recalculate. Summary
tables use SUMIFS / COUNTIFS / AVERAGEIFS over the Data table, in the style of
pivot tables, so every number can be traced back to a formula.

Run:  python3 build_dashboard.py
Outputs (next to this script):
    operations_sales_dashboard.xlsx
    dashboard.svg          (preview image, also embedded in the README)
    sales_data.csv         (the synthetic source data)
"""
import csv
import random
from datetime import date, timedelta
from pathlib import Path

from openpyxl import Workbook
from openpyxl.chart import BarChart, LineChart, Reference
from openpyxl.chart.marker import DataPoint
from openpyxl.formatting.rule import CellIsRule, ColorScaleRule, DataBarRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.worksheet.table import Table, TableStyleInfo

HERE = Path(__file__).resolve().parent
SEED = 42

LOCATIONS = ["Downtown", "Riverside", "Airport", "Suburban"]
LOCATION_WEIGHT = {"Downtown": 1.45, "Riverside": 1.0, "Airport": 1.2, "Suburban": 0.8}
CHANNELS = ["In-store", "Online", "Catering"]
CATEGORIES = ["Coffee & Tea", "Bakery", "Sandwiches", "Retail Beans", "Merchandise"]
CATEGORY_PRICE = {
    "Coffee & Tea": 6.50, "Bakery": 5.25, "Sandwiches": 11.75,
    "Retail Beans": 17.50, "Merchandise": 14.00,
}
LABOR_RATE = 16.50  # $/hour, fully loaded
CATEGORY_WEIGHT = {"Coffee & Tea": 3.0, "Bakery": 1.6, "Sandwiches": 1.0,
                   "Retail Beans": 0.35, "Merchandise": 0.30}
# Labor hours per unit by category, scaled by location efficiency:
# Downtown runs lean, Suburban is over the 30% labor target.
LABOR_HOURS_PER_UNIT = {"Coffee & Tea": 0.11, "Bakery": 0.10, "Sandwiches": 0.19,
                        "Retail Beans": 0.06, "Merchandise": 0.06}
LOCATION_EFFICIENCY = {"Downtown": 0.85, "Riverside": 1.05,
                       "Airport": 0.95, "Suburban": 1.35}

NAVY = "1F3864"
TEAL = "0E7C7B"
LIGHT = "D9E2F3"
GREY = "F2F2F2"
WHITE = "FFFFFF"
RED_FILL = PatternFill("solid", fgColor="F8CBAD")
THIN = Side(style="thin", color="B4C6E7")
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
TITLE_FONT = Font(name="Calibri", size=18, bold=True, color=WHITE)
SUB_FONT = Font(name="Calibri", size=10, italic=True, color=WHITE)
HEAD_FONT = Font(name="Calibri", size=11, bold=True, color=WHITE)
KPI_LABEL = Font(name="Calibri", size=10, bold=True, color=NAVY)
KPI_VALUE = Font(name="Calibri", size=16, bold=True, color=NAVY)
BODY = Font(name="Calibri", size=11)
MONEY = '"$"#,##0'
MONEY2 = '"$"#,##0.00'
PCT = "0.0%"
NUM = "#,##0"


def generate_rows():
    """Deterministic synthetic daily sales by location/channel/category."""
    rng = random.Random(SEED)
    rows = []
    start = date(2026, 1, 1)
    for offset in range(181):  # Jan 1 - Jun 30, 2026
        day = start + timedelta(days=offset)
        weekend = 1.35 if day.weekday() >= 5 else 1.0
        growth = 1.0 + 0.035 * (day.month - 1)  # gentle upward trend
        for loc in LOCATIONS:
            for channel in CHANNELS:
                chan_w = {"In-store": 1.0, "Online": 0.55, "Catering": 0.22}[channel]
                for cat in CATEGORIES:
                    base = 7 * LOCATION_WEIGHT[loc] * chan_w * weekend * growth * CATEGORY_WEIGHT[cat]
                    orders = max(0, round(rng.gauss(base, base * 0.35)))
                    if orders == 0:
                        continue
                    units = round(orders * rng.uniform(1.1, 1.9))
                    gross = round(units * CATEGORY_PRICE[cat] * rng.uniform(0.94, 1.06), 2)
                    discount_rate = rng.choice([0, 0, 0.03, 0.05, 0.08, 0.12])
                    discounts = round(gross * discount_rate, 2)
                    labor_hours = round(units * LABOR_HOURS_PER_UNIT[cat] * LOCATION_EFFICIENCY[loc] * rng.uniform(0.85, 1.15), 2)
                    rows.append([day, loc, channel, cat, orders, units,
                                 gross, discounts, labor_hours])
    return rows


def style_header(ws, row, cols, fill=NAVY):
    for c in range(1, cols + 1):
        cell = ws.cell(row=row, column=c)
        cell.font = HEAD_FONT
        cell.fill = PatternFill("solid", fgColor=fill)
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = BORDER


def build(rows):
    wb = Workbook()

    # ---------------- Data ----------------
    data = wb.active
    data.title = "Data"
    headers = ["Date", "Month", "Location", "Channel", "Category", "Orders",
               "Units", "Gross Sales", "Discounts", "Net Sales",
               "Avg Order", "Labor Hours", "Labor Cost", "Labor %"]
    data.append(headers)
    for r in rows:
        data.append([r[0], None, r[1], r[2], r[3], r[4], r[5], r[6], r[7],
                     None, None, r[8], None, None])
    n = len(rows)
    last = n + 1
    for i in range(2, last + 1):
        data.cell(row=i, column=2).value = f"=DATE(YEAR(A{i}),MONTH(A{i}),1)"
        data.cell(row=i, column=10).value = f"=H{i}-I{i}"
        data.cell(row=i, column=11).value = f"=IF(F{i}=0,0,J{i}/F{i})"
        data.cell(row=i, column=13).value = f"=L{i}*{LABOR_RATE}"
        data.cell(row=i, column=14).value = f"=IF(J{i}=0,0,M{i}/J{i})"
    widths = [12, 12, 13, 11, 15, 9, 9, 13, 11, 13, 11, 12, 12, 10]
    for i, w in enumerate(widths, 1):
        data.column_dimensions[get_column_letter(i)].width = w
    for col, fmt in [(1, "yyyy-mm-dd"), (2, "mmm yyyy"), (6, NUM), (7, NUM),
                     (8, MONEY2), (9, MONEY2), (10, MONEY2), (11, MONEY2),
                     (12, "0.00"), (13, MONEY2), (14, PCT)]:
        for i in range(2, last + 1):
            data.cell(row=i, column=col).number_format = fmt
    table = Table(displayName="SalesData", ref=f"A1:N{last}")
    table.tableStyleInfo = TableStyleInfo(name="TableStyleMedium2", showRowStripes=True)
    data.add_table(table)
    data.freeze_panes = "A2"
    data.auto_filter.ref = f"A1:N{last}"
    data.sheet_properties.tabColor = TEAL

    # Column letters on Data: A Date B Month C Loc D Chan E Cat F Orders
    # G Units H Gross I Disc J Net K Avg L Hours M LaborCost N Labor%
    def rng(col):
        return f"Data!${col}$2:${col}${last}"

    # ---------------- Summary (pivot-style) ----------------
    summ = wb.create_sheet("Summary")
    summ.sheet_properties.tabColor = NAVY
    summ["A1"] = "Pivot-style summaries (all values are formulas over the Data table)"
    summ["A1"].font = Font(name="Calibri", size=13, bold=True, color=NAVY)

    def summary_block(title, start_row, labels, criteria_col):
        summ.cell(row=start_row, column=1, value=title).font = Font(
            name="Calibri", size=12, bold=True, color=TEAL)
        heads = [title.split(" by ")[-1], "Net Sales", "Orders", "Avg Order",
                 "Share of Sales", "Labor %"]
        for c, h in enumerate(heads, 1):
            summ.cell(row=start_row + 1, column=c, value=h)
        style_header(summ, start_row + 1, len(heads))
        r = start_row + 2
        for label in labels:
            summ.cell(row=r, column=1, value=label).font = BODY
            crit = f"$A{r}"
            summ.cell(row=r, column=2).value = f"=SUMIFS({rng('J')},{rng(criteria_col)},{crit})"
            summ.cell(row=r, column=3).value = f"=SUMIFS({rng('F')},{rng(criteria_col)},{crit})"
            summ.cell(row=r, column=4).value = f"=IF(C{r}=0,0,B{r}/C{r})"
            summ.cell(row=r, column=5).value = f"=IF(SUM({rng('J')})=0,0,B{r}/SUM({rng('J')}))"
            summ.cell(row=r, column=6).value = (
                f"=IF(B{r}=0,0,SUMIFS({rng('M')},{rng(criteria_col)},{crit})/B{r})")
            for c, fmt in [(2, MONEY), (3, NUM), (4, MONEY2), (5, PCT), (6, PCT)]:
                summ.cell(row=r, column=c).number_format = fmt
            for c in range(1, 7):
                summ.cell(row=r, column=c).border = BORDER
            r += 1
        total = r
        summ.cell(row=total, column=1, value="Total").font = Font(bold=True)
        summ.cell(row=total, column=2).value = f"=SUM(B{start_row+2}:B{r-1})"
        summ.cell(row=total, column=3).value = f"=SUM(C{start_row+2}:C{r-1})"
        summ.cell(row=total, column=4).value = f"=IF(C{total}=0,0,B{total}/C{total})"
        summ.cell(row=total, column=5).value = f"=SUM(E{start_row+2}:E{r-1})"
        summ.cell(row=total, column=6).value = f"=SUM({rng('M')})/B{total}"
        for c, fmt in [(2, MONEY), (3, NUM), (4, MONEY2), (5, PCT), (6, PCT)]:
            cell = summ.cell(row=total, column=c)
            cell.number_format = fmt
            cell.font = Font(bold=True)
            cell.fill = PatternFill("solid", fgColor=LIGHT)
            cell.border = BORDER
        return start_row + 2, r - 1, total

    loc_first, loc_last, loc_total = summary_block("Sales by Location", 3, LOCATIONS, "C")
    chan_first, chan_last, _ = summary_block("Sales by Channel", 12, CHANNELS, "D")
    cat_first, cat_last, _ = summary_block("Sales by Category", 20, CATEGORIES, "E")

    # Conditional formatting on the summaries
    summ.conditional_formatting.add(
        f"B{loc_first}:B{loc_last}",
        ColorScaleRule(start_type="min", start_color="F2F2F2",
                       end_type="max", end_color="63BE7B"))
    summ.conditional_formatting.add(
        f"B{cat_first}:B{cat_last}",
        DataBarRule(start_type="num", start_value=0,
                    end_type="max", color=TEAL))
    for first, last_r in [(loc_first, loc_last), (chan_first, chan_last),
                          (cat_first, cat_last)]:
        summ.conditional_formatting.add(
            f"F{first}:F{last_r}",
            CellIsRule(operator="greaterThan", formula=["0.30"], fill=RED_FILL))
    for col, w in zip("ABCDEF", [18, 15, 11, 12, 15, 11]):
        summ.column_dimensions[col].width = w
    summ.freeze_panes = "A2"

    # ---------------- Dashboard ----------------
    dash = wb.create_sheet("Dashboard", 0)
    dash.sheet_properties.tabColor = NAVY
    dash.sheet_properties.pageSetUpPr.fitToPage = True
    dash.page_setup.orientation = "landscape"
    dash.page_setup.paperSize = dash.PAPERSIZE_A3
    dash.page_setup.fitToWidth = 1
    dash.page_setup.fitToHeight = 1
    dash.print_area = "A1:L42"
    for col in range(1, 13):
        dash.column_dimensions[get_column_letter(col)].width = 13
    dash.column_dimensions["A"].width = 16

    dash.merge_cells("A1:L1")
    c = dash["A1"]
    c.value = "Operations Sales Dashboard"
    c.font = TITLE_FONT
    c.fill = PatternFill("solid", fgColor=NAVY)
    c.alignment = Alignment(vertical="center")
    dash.row_dimensions[1].height = 30
    dash.merge_cells("A2:L2")
    c = dash["A2"]
    c.value = ("Four-location cafe group  ·  Jan-Jun 2026  ·  Synthetic data  ·  "
               "Anne Giorno — Excel dashboard portfolio project")
    c.font = SUB_FONT
    c.fill = PatternFill("solid", fgColor=TEAL)
    c.alignment = Alignment(vertical="center")
    dash.row_dimensions[2].height = 20

    # Slicer-style dropdown filters
    dash["A4"] = "Location filter:"
    dash["A5"] = "Channel filter:"
    for cell in ("A4", "A5"):
        dash[cell].font = KPI_LABEL
    dash["B4"] = "All"
    dash["B5"] = "All"
    for cell in ("B4", "B5"):
        dash[cell].font = Font(name="Calibri", size=12, bold=True, color=TEAL)
        dash[cell].fill = PatternFill("solid", fgColor="FFF2CC")
        dash[cell].border = BORDER
        dash[cell].alignment = Alignment(horizontal="center")
    dv_loc = DataValidation(type="list", formula1='"All,' + ",".join(LOCATIONS) + '"',
                            allow_blank=False, showDropDown=False)
    dv_loc.prompt = "Pick a location, or All"
    dv_loc.promptTitle = "Location filter"
    dash.add_data_validation(dv_loc)
    dv_loc.add("B4")
    dv_chan = DataValidation(type="list", formula1='"All,' + ",".join(CHANNELS) + '"',
                             allow_blank=False, showDropDown=False)
    dv_chan.prompt = "Pick a channel, or All"
    dv_chan.promptTitle = "Channel filter"
    dash.add_data_validation(dv_chan)
    dv_chan.add("B5")
    dash.merge_cells("C4:L4")
    dash["C4"] = "Change the yellow dropdowns — KPI cards and the monthly trend recalculate."
    dash["C4"].font = Font(name="Calibri", size=10, italic=True, color="595959")
    dash.merge_cells("C5:L5")
    dash["C5"] = "Location / category charts show all locations (see Summary sheet for the formulas)."
    dash["C5"].font = Font(name="Calibri", size=10, italic=True, color="595959")

    # Filtered-sum helper: SUMPRODUCT with All-or-match logic for both filters
    def filtered(col, extra=""):
        return (f"=SUMPRODUCT((($B$4=\"All\")+({rng('C')}=$B$4)>0)"
                f"*(($B$5=\"All\")+({rng('D')}=$B$5)>0){extra}*{rng(col)})")

    kpis = [
        ("Net Sales", filtered("J"), MONEY),
        ("Orders", filtered("F"), NUM),
        ("Avg Order", "=IF(B9=0,0,B8/B9)", MONEY2),      # filled below by address
        ("Labor % of Sales", None, PCT),
        ("Discount Rate", None, PCT),
        ("Units Sold", filtered("G"), NUM),
    ]
    # KPI cards in B8, D8, F8, H8, J8, L8 style pairs starting row 7 labels
    kpi_cols = [1, 3, 5, 7, 9, 11]  # A C E G I K, each 2 cols wide
    formulas = [
        filtered("J"),
        filtered("F"),
        None,  # avg order, set after addresses known
        None,  # labor %
        None,  # discount rate
        filtered("G"),
    ]
    value_cells = []
    for (label, _, fmt), col in zip(kpis, kpi_cols):
        letter = get_column_letter(col)
        letter2 = get_column_letter(col + 1)
        dash.merge_cells(f"{letter}7:{letter2}7")
        dash.merge_cells(f"{letter}8:{letter2}8")
        lab = dash[f"{letter}7"]
        lab.value = label
        lab.font = KPI_LABEL
        lab.alignment = Alignment(horizontal="center")
        lab.fill = PatternFill("solid", fgColor=LIGHT)
        lab.border = BORDER
        val = dash[f"{letter}8"]
        val.font = KPI_VALUE
        val.alignment = Alignment(horizontal="center")
        val.number_format = fmt
        val.border = BORDER
        value_cells.append(f"{letter}8")
    dash.row_dimensions[8].height = 26
    dash[value_cells[0]].value = formulas[0]
    dash[value_cells[1]].value = formulas[1]
    dash[value_cells[2]].value = f"=IF({value_cells[1]}=0,0,{value_cells[0]}/{value_cells[1]})"
    dash[value_cells[3]].value = (
        f"=IF({value_cells[0]}=0,0,{filtered('M')[1:]}/{value_cells[0]})")
    dash[value_cells[4]].value = (
        f"=IF({filtered('H')[1:]}=0,0,{filtered('I')[1:]}/{filtered('H')[1:]})")
    dash[value_cells[5]].value = formulas[5]
    # Flag labor % above the 30% target
    dash.conditional_formatting.add(
        value_cells[3],
        CellIsRule(operator="greaterThan", formula=["0.30"], fill=RED_FILL,
                   font=Font(color="9C0006", bold=True, size=16)))

    # Monthly trend table (filtered) hidden in plain sight below charts
    dash["A24"] = "Monthly net sales (filtered)"
    dash["A24"].font = Font(name="Calibri", size=12, bold=True, color=TEAL)
    dash["A25"] = "Month"
    dash["B25"] = "Net Sales"
    dash["C25"] = "Orders"
    dash["D25"] = "MoM Growth"
    style_header(dash, 25, 4)
    months = [date(2026, m, 1) for m in range(1, 7)]
    for i, month in enumerate(months):
        r = 26 + i
        dash.cell(row=r, column=1, value=month).number_format = "mmm yyyy"
        extra = f"*({rng('B')}=$A{r})"
        dash.cell(row=r, column=2).value = filtered("J", extra)
        dash.cell(row=r, column=2).number_format = MONEY
        dash.cell(row=r, column=3).value = filtered("F", extra)
        dash.cell(row=r, column=3).number_format = NUM
        if i == 0:
            dash.cell(row=r, column=4, value="—")
        else:
            dash.cell(row=r, column=4).value = f"=IF(B{r-1}=0,0,B{r}/B{r-1}-1)"
            dash.cell(row=r, column=4).number_format = PCT
        for c in range(1, 5):
            dash.cell(row=r, column=c).border = BORDER
            dash.cell(row=r, column=c).font = BODY
    dash.conditional_formatting.add(
        "D27:D31",
        CellIsRule(operator="lessThan", formula=["0"], fill=RED_FILL,
                   font=Font(color="9C0006")))
    dash.conditional_formatting.add(
        "B26:B31",
        DataBarRule(start_type="num", start_value=0, end_type="max", color=NAVY))

    dash.merge_cells("A36:L36")
    dash["A36"] = ("How to read this: labor % above 30% is flagged pink. "
                   "Every KPI and table cell is a live formula over the Data sheet — "
                   "no hard-coded totals. See the Checks sheet for reconciliation.")
    dash["A36"].font = Font(name="Calibri", size=10, italic=True, color="595959")
    dash.merge_cells("A37:L37")
    dash["A37"] = "Data is synthetic (generated for this portfolio project); no employer or customer data."
    dash["A37"].font = Font(name="Calibri", size=10, italic=True, color="595959")

    # Charts
    line = LineChart()
    line.title = "Monthly Net Sales (filtered)"
    line.style = 2
    line.height = 6.2
    line.width = 12.5
    line.y_axis.numFmt = MONEY
    line.add_data(Reference(dash, min_col=2, min_row=25, max_row=31), titles_from_data=True)
    line.set_categories(Reference(dash, min_col=1, min_row=26, max_row=31))
    line.series[0].graphicalProperties.line.solidFill = TEAL
    line.series[0].graphicalProperties.line.width = 32000
    line.series[0].smooth = True
    line.legend = None
    dash.add_chart(line, "A10")

    bar = BarChart()
    bar.type = "col"
    bar.title = "Net Sales by Location (all channels)"
    bar.style = 2
    bar.height = 6.2
    bar.width = 12.5
    bar.y_axis.numFmt = MONEY
    bar.add_data(Reference(summ, min_col=2, min_row=loc_first - 1, max_row=loc_last),
                 titles_from_data=True)
    bar.set_categories(Reference(summ, min_col=1, min_row=loc_first, max_row=loc_last))
    bar.series[0].graphicalProperties.solidFill = NAVY
    bar.legend = None
    bar.dataLabels = None
    dash.add_chart(bar, "G10")

    cat_bar = BarChart()
    cat_bar.type = "bar"
    cat_bar.title = "Net Sales by Category"
    cat_bar.style = 2
    cat_bar.height = 5.6
    cat_bar.width = 12.5
    cat_bar.x_axis.numFmt = MONEY
    cat_bar.add_data(Reference(summ, min_col=2, min_row=cat_first - 1, max_row=cat_last),
                     titles_from_data=True)
    cat_bar.set_categories(Reference(summ, min_col=1, min_row=cat_first, max_row=cat_last))
    cat_bar.series[0].graphicalProperties.solidFill = TEAL
    cat_bar.legend = None
    dash.add_chart(cat_bar, "G24")

    # ---------------- Checks ----------------
    checks = wb.create_sheet("Checks")
    checks.sheet_properties.tabColor = "548235"
    checks["A1"] = "Reconciliation checks (formulas — all should read PASS)"
    checks["A1"].font = Font(name="Calibri", size=13, bold=True, color=NAVY)
    for c, h in enumerate(["Check", "Expected (Data)", "Actual (Summary/Dashboard)", "Result"], 1):
        checks.cell(row=3, column=c, value=h)
    style_header(checks, 3, 4)
    check_rows = [
        ("Location summary net sales = Data net sales",
         f"=SUM({rng('J')})", f"=Summary!B{loc_total}"),
        ("Channel summary net sales = Data net sales",
         f"=SUM({rng('J')})", f"=Summary!B{chan_last+1}"),
        ("Category summary net sales = Data net sales",
         f"=SUM({rng('J')})", f"=Summary!B{cat_last+1}"),
        ("Monthly trend (All/All) = Data net sales",
         f"=SUM({rng('J')})", "=SUM(Dashboard!B26:B31)"),
        ("Dashboard KPI net sales (All/All) = Data net sales",
         f"=SUM({rng('J')})", f"=Dashboard!{value_cells[0]}"),
        ("Net = Gross - Discounts",
         f"=SUM({rng('H')})-SUM({rng('I')})", f"=SUM({rng('J')})"),
    ]
    for i, (label, expected, actual) in enumerate(check_rows):
        r = 4 + i
        checks.cell(row=r, column=1, value=label).font = BODY
        checks.cell(row=r, column=2).value = expected
        checks.cell(row=r, column=3).value = actual
        checks.cell(row=r, column=4).value = (
            f'=IF(ABS(B{r}-C{r})<0.01,"PASS","FAIL")')
        for c in (2, 3):
            checks.cell(row=r, column=c).number_format = MONEY2
        for c in range(1, 5):
            checks.cell(row=r, column=c).border = BORDER
    checks.conditional_formatting.add(
        f"D4:D{3+len(check_rows)}",
        CellIsRule(operator="equal", formula=['"FAIL"'], fill=RED_FILL,
                   font=Font(color="9C0006", bold=True)))
    checks.merge_cells(f"A{5+len(check_rows)}:D{5+len(check_rows)}")
    checks.cell(row=5 + len(check_rows), column=1).value = (
        "Note: the monthly/KPI checks assume both dashboard filters are set to All.")
    checks.cell(row=5 + len(check_rows), column=1).font = Font(italic=True, size=10)
    for col, w in zip("ABCD", [52, 20, 26, 12]):
        checks.column_dimensions[col].width = w

    # ---------------- How to use ----------------
    how = wb.create_sheet("How_to_use")
    how.sheet_properties.tabColor = "BF8F00"
    lines = [
        ("Operations Sales Dashboard — how to use", 14, True),
        ("", 11, False),
        ("1. Dashboard: change the yellow Location / Channel dropdowns. KPI cards", 11, False),
        ("   and the monthly trend table + line chart recalculate from formulas.", 11, False),
        ("2. Summary: pivot-style tables by location, channel, and category, built", 11, False),
        ("   with SUMIFS so each cell can be traced. Labor % over 30% flags pink.", 11, False),
        ("3. Data: the synthetic source table (Jan-Jun 2026). Net Sales, Avg Order,", 11, False),
        ("   Labor Cost, and Labor % are formula columns.", 11, False),
        ("4. Checks: reconciliation formulas proving summaries tie to the data.", 11, False),
        ("", 11, False),
        ("Skills shown: SUMPRODUCT filtered KPIs, SUMIFS/COUNTIFS summaries,", 11, False),
        ("data-validation dropdown filters, conditional formatting (color scale,", 11, False),
        ("data bars, threshold flags), native Excel charts, tables, print setup.", 11, False),
        ("", 11, False),
        ("All data is synthetic, generated by build_dashboard.py (seed 42).", 11, False),
        ("Anne Giorno · Bristol, TN · linkedin.com/in/agiorno · github.com/amgiorno", 11, False),
    ]
    for i, (text, size, bold) in enumerate(lines, 1):
        cell = how.cell(row=i, column=1, value=text)
        cell.font = Font(name="Calibri", size=size, bold=bold,
                         color=NAVY if bold else "000000")
    how.column_dimensions["A"].width = 95

    wb.active = wb["Dashboard"]
    return wb


def write_csv(rows):
    with open(HERE / "sales_data.csv", "w", newline="") as f:
        w = csv.writer(f)
        w.writerow(["date", "location", "channel", "category", "orders",
                    "units", "gross_sales", "discounts", "labor_hours"])
        for r in rows:
            w.writerow([r[0].isoformat()] + r[1:])


def write_svg_preview(rows):
    """Simple SVG preview of the dashboard KPIs for the README."""
    net = sum(r[6] - r[7] for r in rows)
    orders = sum(r[4] for r in rows)
    labor = sum(r[8] for r in rows) * LABOR_RATE
    by_loc = {loc: sum(r[6] - r[7] for r in rows if r[1] == loc) for loc in LOCATIONS}
    by_month = {}
    for r in rows:
        by_month[r[0].month] = by_month.get(r[0].month, 0) + r[6] - r[7]
    max_loc = max(by_loc.values())
    max_month = max(by_month.values())
    kpis = [("Net Sales", f"${net:,.0f}"), ("Orders", f"{orders:,}"),
            ("Avg Order", f"${net/orders:,.2f}"),
            ("Labor %", f"{labor/net:.1%}")]
    parts = [
        '<svg xmlns="http://www.w3.org/2000/svg" width="1000" height="560" '
        'font-family="Calibri, Arial, sans-serif">',
        '<rect width="1000" height="560" fill="#ffffff"/>',
        '<rect width="1000" height="64" fill="#1F3864"/>',
        '<text x="28" y="42" font-size="28" font-weight="bold" fill="#ffffff">'
        'Operations Sales Dashboard</text>',
        '<rect y="64" width="1000" height="30" fill="#0E7C7B"/>',
        '<text x="28" y="85" font-size="15" font-style="italic" fill="#ffffff">'
        'Four-location cafe group · Jan-Jun 2026 · Synthetic data · Anne Giorno</text>',
    ]
    for i, (label, value) in enumerate(kpis):
        x = 28 + i * 240
        parts.append(f'<rect x="{x}" y="116" width="220" height="86" fill="#D9E2F3" '
                     f'stroke="#B4C6E7"/>')
        parts.append(f'<text x="{x+110}" y="146" font-size="15" font-weight="bold" '
                     f'fill="#1F3864" text-anchor="middle">{label}</text>')
        parts.append(f'<text x="{x+110}" y="184" font-size="27" font-weight="bold" '
                     f'fill="#1F3864" text-anchor="middle">{value}</text>')
    parts.append('<text x="28" y="248" font-size="17" font-weight="bold" '
                 'fill="#0E7C7B">Net Sales by Location</text>')
    for i, loc in enumerate(LOCATIONS):
        y = 268 + i * 44
        w = 560 * by_loc[loc] / max_loc
        parts.append(f'<text x="28" y="{y+18}" font-size="14">{loc}</text>')
        parts.append(f'<rect x="140" y="{y}" width="{w:.0f}" height="24" fill="#1F3864"/>')
        parts.append(f'<text x="{150+w:.0f}" y="{y+18}" font-size="14">'
                     f'${by_loc[loc]:,.0f}</text>')
    parts.append('<text x="28" y="478" font-size="17" font-weight="bold" '
                 'fill="#0E7C7B">Monthly Net Sales</text>')
    points = []
    for m in range(1, 7):
        x = 60 + (m - 1) * 170
        y = 540 - 42 * by_month[m] / max_month
        points.append(f"{x},{y:.0f}")
        parts.append(f'<circle cx="{x}" cy="{y:.0f}" r="5" fill="#0E7C7B"/>')
        parts.append(f'<text x="{x}" y="556" font-size="13" text-anchor="middle">'
                     f'{date(2026, m, 1):%b}</text>')
    parts.insert(len(parts) - 12,
                 f'<polyline points="{" ".join(points)}" fill="none" '
                 f'stroke="#0E7C7B" stroke-width="3"/>')
    parts.append("</svg>")
    (HERE / "dashboard.svg").write_text("\n".join(parts))


def main():
    rows = generate_rows()
    wb = build(rows)
    out = HERE / "operations_sales_dashboard.xlsx"
    wb.save(out)
    write_csv(rows)
    write_svg_preview(rows)
    net = sum(r[6] - r[7] for r in rows)
    orders = sum(r[4] for r in rows)
    print(f"rows={len(rows)} net_sales={net:,.2f} orders={orders} "
          f"avg_order={net/orders:.2f}")
    print(f"wrote {out.name}, sales_data.csv, dashboard.svg")


if __name__ == "__main__":
    main()
