"""Step 3 - write the processed workbook (the 5-sheet structure from the project
notes, plus a Data Quality sheet)."""
from __future__ import annotations

from pathlib import Path

from openpyxl import Workbook
from openpyxl.chart import BarChart, Reference
from openpyxl.formatting.rule import FormulaRule
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

HEADER_FILL = PatternFill("solid", fgColor="1C5CAB")
HEADER_FONT = Font(bold=True, color="FFFFFF")
TITLE_FONT = Font(bold=True, size=16, color="0D366B")
SUB_FONT = Font(bold=True, size=12, color="1C5CAB")
CLASS_FILL = {"A": "DCE9FA", "B": "FCE3D8", "C": "D6F2E7"}
STATUS_FILL = {"Reorder now": "F6D5D5", "Watch": "FEF0CC", "Overstock": "FBE3D9", "Healthy": "DDF2DD"}


def _money_fmt(sym: str) -> str:
    return f'"{sym}"#,##0'


def _table(ws, top_row: int, headers: list[str], rows: list[list], formats: dict[int, str] | None = None,
           left: int = 1):
    """Write a header + rows block. ``formats`` keys are 1-based positions within the table."""
    for c, h in enumerate(headers, start=1):
        cell = ws.cell(row=top_row, column=left + c - 1, value=h)
        cell.fill, cell.font = HEADER_FILL, HEADER_FONT
        cell.alignment = Alignment(wrap_text=True, vertical="center")
    for r_off, row in enumerate(rows, start=1):
        for c, v in enumerate(row, start=1):
            cell = ws.cell(row=top_row + r_off, column=left + c - 1, value=v)
            if formats and c in formats:
                cell.number_format = formats[c]
    return top_row + len(rows)


def _widths(ws, widths: list[int]):
    for i, w in enumerate(widths, start=1):
        ws.column_dimensions[get_column_letter(i)].width = w


def _status_rules(ws, col_letter: str, first: int, last: int):
    rng = f"{col_letter}{first}:{col_letter}{last}"
    for status, color in STATUS_FILL.items():
        ws.conditional_formatting.add(
            rng,
            FormulaRule(formula=[f'${col_letter}{first}="{status}"'], fill=PatternFill("solid", fgColor=color)),
        )


def _class_rules(ws, col_letter: str, first: int, last: int):
    rng = f"{col_letter}{first}:{col_letter}{last}"
    for cls, color in CLASS_FILL.items():
        ws.conditional_formatting.add(
            rng,
            FormulaRule(formula=[f'${col_letter}{first}="{cls}"'], fill=PatternFill("solid", fgColor=color)),
        )


def write_workbook(path: Path, items, summary, kpis, recs, issues, meta, cfg):
    sym = cfg["currency_symbol"]
    money = _money_fmt(sym)
    wb = Workbook()

    # 1. Raw Data (cleaned inputs) -------------------------------------------
    ws = wb.active
    ws.title = "Raw Data"
    by_sku = sorted(items, key=lambda x: x["sku"])
    headers = ["SKU", "Product Name", "Category", "Supplier", "MRP", "Unit Cost", "Annual Demand",
               "Lead Time (days)", "Current Stock", "Ordering Cost", "Holding Cost %", "Safety Days"]
    rows = [[x["sku"], x["name"], x["category"], x["supplier"], x["mrp"], x["unit_cost"], x["annual_demand"],
             x["lead_time_days"], x["current_stock"], x["ordering_cost"], x["holding_cost_pct"], x["safety_days"]]
            for x in by_sku]
    last = _table(ws, 1, headers, rows, {5: money, 6: '#,##0.00', 7: "#,##0", 9: "#,##0", 10: money, 11: "0%"})
    _widths(ws, [14, 42, 18, 16, 10, 11, 13, 11, 12, 12, 12, 10])
    ws.freeze_panes = "C2"
    ws.auto_filter.ref = f"A1:L{last}"

    # 2. Calculations ----------------------------------------------------------
    ws = wb.create_sheet("Calculations")
    headers = ["SKU", "Product Name", "Category", "ABC Class", "Daily Demand", "Annual Consumption Value",
               "Inventory Value", "Holding Cost / Unit", "EOQ (units)", "Safety Stock", "Reorder Point",
               "Max Stock (SS + EOQ)", "Days of Cover", "Inventory Turnover", "Inventory Status",
               "Suggested Order Qty", "Order Value", "Excess Units", "Excess Value"]
    rows = [[x["sku"], x["name"], x["category"], x["abc_class"], x["daily_demand"], x["annual_consumption_value"],
             x["inventory_value"], x["holding_cost_unit"], x["eoq"], x["safety_stock"], x["reorder_point"],
             x["max_stock"], x["days_of_cover"], x["turnover"], x["status"], x["order_qty"], x["order_value"],
             x["excess_units"], x["excess_value"]] for x in by_sku]
    last = _table(ws, 1, headers, rows, {5: "0.0", 6: money, 7: money, 8: '#,##0.00', 13: "0.0", 14: "0.0",
                                         17: money, 19: money})
    _widths(ws, [14, 42, 18, 9, 9, 15, 14, 11, 9, 9, 9, 11, 9, 10, 14, 11, 12, 9, 12])
    ws.freeze_panes = "C2"
    ws.auto_filter.ref = f"A1:S{last}"
    _class_rules(ws, "D", 2, last)
    _status_rules(ws, "O", 2, last)

    # 3. ABC Analysis ----------------------------------------------------------
    ws = wb.create_sheet("ABC Analysis")
    ws["A1"], ws["A1"].font = "ABC Analysis - ranked by annual consumption value", TITLE_FONT
    ws["A2"] = (f"A = top {cfg['abc_thresholds']['A']:.0%} of cumulative value, "
                f"B = up to {cfg['abc_thresholds']['B']:.0%}, C = the rest")
    headers = ["Class", "SKUs", "% of SKUs", "Annual Consumption Value", "% of Value", "Inventory Value",
               "% of Inventory Value"]
    rows = [[s["class"], s["skus"], s["pct_skus"], s["annual_consumption_value"], s["pct_value"],
             s["inventory_value"], s["pct_inventory_value"]] for s in summary]
    _table(ws, 4, headers, rows, {3: "0.0%", 4: money, 5: "0.0%", 6: money, 7: "0.0%"})
    _class_rules(ws, "A", 5, 7)
    top = 10
    headers = ["Rank", "SKU", "Product Name", "Category", "Annual Demand", "Unit Cost",
               "Annual Consumption Value", "% of Total", "Cumulative %", "ABC Class"]
    rows = [[x["rank"], x["sku"], x["name"], x["category"], x["annual_demand"], x["unit_cost"],
             x["annual_consumption_value"], x["pct_value"], x["cumulative_pct"], x["abc_class"]] for x in items]
    last = _table(ws, top, headers, rows, {5: "#,##0", 6: "#,##0.00", 7: money, 8: "0.0%", 9: "0.0%"})
    _class_rules(ws, "J", top + 1, last)
    _widths(ws, [8, 14, 42, 18, 13, 11, 16, 10, 12, 10])
    ws.freeze_panes = f"A{top + 1}"

    # 4. Dashboard -------------------------------------------------------------
    ws = wb.create_sheet("Dashboard")
    ws["A1"], ws["A1"].font = "Inventory Dashboard", TITLE_FONT
    ws["A2"] = f"Source: {meta['source_file']}  |  Generated: {meta['generated_at']}"
    kpi_rows = [
        ["Total SKUs", kpis["total_skus"], "#,##0"],
        ["Total inventory value", kpis["inventory_value"], money],
        ["Annual consumption value", kpis["annual_consumption_value"], money],
        ["A-class SKUs", kpis["a_skus"], "0"],
        ["B-class SKUs", kpis["b_skus"], "0"],
        ["C-class SKUs", kpis["c_skus"], "0"],
        ["Items to reorder", kpis["reorder_skus"], "0"],
        ["Cash needed for reorders", kpis["reorder_value"], money],
        ["Avg inventory days (days of cover)", kpis["avg_days_of_cover"], "0.0"],
        ["Excess stock value", kpis["excess_value"], money],
    ]
    ws["A4"], ws["A4"].font = "Key figures", SUB_FONT
    for i, (label, value, fmt) in enumerate(kpi_rows, start=5):
        ws.cell(row=i, column=1, value=label)
        c = ws.cell(row=i, column=2, value=value)
        c.number_format, c.font = fmt, Font(bold=True)
    # Tables sit to the right of the key figures, starting in column D.
    ws["D4"], ws["D4"].font = "Inventory value by ABC class", SUB_FONT
    _table(ws, 5, ["Class", "Inventory Value", "Annual Consumption Value", "SKUs"],
           [[s["class"], s["inventory_value"], s["annual_consumption_value"], s["skus"]] for s in summary],
           {2: money, 3: money}, left=4)
    ws["D10"], ws["D10"].font = "Top 10 SKUs by annual consumption value", SUB_FONT
    top10 = items[:10]
    _table(ws, 11, ["SKU", "Product Name", "Annual Consumption Value", "Class"],
           [[x["sku"], x["name"], x["annual_consumption_value"], x["abc_class"]] for x in top10], {3: money}, left=4)
    reorder = sorted([x for x in items if x["status"] == "Reorder now"], key=lambda x: (x["abc_class"], x["sku"]))
    ws["D23"], ws["D23"].font = "Reorder alert", SUB_FONT
    _table(ws, 24, ["SKU", "Product Name", "Current Stock", "Reorder Point", "Order Qty", "Order Value", "Class"],
           [[x["sku"], x["name"], x["current_stock"], x["reorder_point"], x["order_qty"], x["order_value"],
             x["abc_class"]] for x in reorder], {6: money}, left=4)
    _widths(ws, [34, 16, 4, 14, 40, 18, 12, 12, 14, 8])

    chart = BarChart()
    chart.type = "col"
    chart.title = "Inventory value by ABC class"
    chart.y_axis.title = f"Inventory value ({sym})"
    chart.legend = None
    chart.add_data(Reference(ws, min_col=5, min_row=5, max_row=8), titles_from_data=True)
    chart.set_categories(Reference(ws, min_col=4, min_row=6, max_row=8))
    chart.height, chart.width = 7, 12
    ws.add_chart(chart, "L4")

    chart2 = BarChart()
    chart2.type = "bar"
    chart2.title = "Top 10 SKUs by annual consumption value"
    chart2.legend = None
    chart2.add_data(Reference(ws, min_col=6, min_row=11, max_row=21), titles_from_data=True)
    chart2.set_categories(Reference(ws, min_col=5, min_row=12, max_row=21))
    chart2.x_axis.scaling.orientation = "maxMin"
    chart2.height, chart2.width = 9, 16
    ws.add_chart(chart2, "L20")

    # 5. Recommendations -------------------------------------------------------
    ws = wb.create_sheet("Recommendations")
    ws["A1"], ws["A1"].font = "Recommendations", TITLE_FONT
    _table(ws, 3, ["#", "Priority", "Recommendation", "Details"],
           [[i, r["severity"].title(), r["title"], r["detail"]] for i, r in enumerate(recs, start=1)])
    for row in ws.iter_rows(min_row=4, max_row=3 + len(recs)):
        for cell in row:
            cell.alignment = Alignment(wrap_text=True, vertical="top")
    _widths(ws, [4, 10, 38, 110])

    # 6. Data Quality ----------------------------------------------------------
    ws = wb.create_sheet("Data Quality")
    ws["A1"], ws["A1"].font = "Data quality report", TITLE_FONT
    ws["A2"] = f"Sheet '{meta['sheet']}', header row {meta['header_row']}"
    _table(ws, 4, ["Level", "SKU", "Message"], [[i["level"].title(), i["sku"] or "", i["message"]] for i in issues])
    nxt = 6 + len(issues)
    ws.cell(row=nxt, column=1, value="Columns used").font = SUB_FONT
    _table(ws, nxt + 1, ["Field", "Raw column header"], [[k, v] for k, v in meta["columns_used"].items()])
    _widths(ws, [18, 34, 120])

    for sheet in wb.worksheets:
        sheet.sheet_view.showGridLines = sheet.title not in ("Dashboard", "Recommendations")
    wb.active = wb.sheetnames.index("Dashboard")
    path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(path)
