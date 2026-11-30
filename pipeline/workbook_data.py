"""Step 4 - turn the workbook's formula results into the website's data (inventory.json).

Every number the dashboard shows is read from a formula cell of Inventory_Analysis.xlsx:
products from Calculations (+ inputs from Raw Data), KPIs from Dashboard, the class split
from ABC Analysis, the sentences from Recommendations and the checks from Data Quality.
Columns and rows are found by their header/label text, not by position.
"""
from __future__ import annotations

from metrics import STATUS_ORDER, rounded_for_json

RAW_FIELDS = {
    "SKU": "sku", "Supplier": "supplier", "MRP": "mrp", "Unit Cost": "unit_cost", "Annual Demand": "annual_demand",
    "Lead Time (days)": "lead_time_days", "Current Stock": "current_stock",
    "Ordering Cost (per order)": "ordering_cost", "Holding Cost %": "holding_cost_pct", "Safety Days": "safety_days",
}
CALC_FIELDS = {
    "SKU": "sku", "Product Name": "name", "Category": "category", "Daily Demand": "daily_demand",
    "Annual Consumption Value": "annual_consumption_value", "% of Total Value": "pct_value", "Rank": "rank",
    "Cumulative %": "cumulative_pct", "ABC Class": "abc_class", "Inventory Value": "inventory_value",
    "Holding Cost / Unit": "holding_cost_unit", "EOQ (units)": "eoq", "Safety Stock": "safety_stock",
    "Reorder Point": "reorder_point", "Max Stock (SS + EOQ)": "max_stock", "Days of Cover": "days_of_cover",
    "Inventory Turnover": "turnover", "Inventory Status": "status", "Suggested Order Qty": "order_qty",
    "Order Value": "order_value", "Excess Units": "excess_units", "Excess Value": "excess_value",
    "Data Check": "data_check",
}
KPI_LABELS = {
    "Total SKUs": "total_skus", "Total inventory value": "inventory_value",
    "Annual consumption value": "annual_consumption_value", "A-class SKUs": "a_skus", "B-class SKUs": "b_skus",
    "C-class SKUs": "c_skus", "Items to reorder": "reorder_skus", "Items on watch": "watch_skus",
    "Overstocked items": "overstock_skus", "Cash needed for reorders": "reorder_value",
    "Avg inventory days (days of cover)": "avg_days_of_cover", "Excess stock value": "excess_value",
}
SETTING_NAMES = {"WorkingDays": "working_days_per_year", "CutoffA": "A", "CutoffB": "B",
                 "WatchBuffer": "watch_buffer_pct", "OverstockDays": "overstock_days"}
INT_FIELDS = ("rank", "eoq", "safety_stock", "reorder_point", "max_stock", "order_qty")


class WorkbookError(Exception):
    """The workbook is missing a sheet, column or label the website needs."""


def _sheet(wb, name):
    if name not in wb.sheetnames:
        raise WorkbookError(f"The workbook has no '{name}' sheet")
    return wb[name]


def _header_map(ws, header_row: int, wanted: dict[str, str]) -> dict[str, int]:
    found = {}
    for idx, cell in enumerate(ws[header_row], start=1):
        if isinstance(cell.value, str) and cell.value.strip() in wanted:
            found[wanted[cell.value.strip()]] = idx
    missing = [h for h, key in wanted.items() if key not in found]
    if missing:
        raise WorkbookError(f"'{ws.title}' sheet is missing column(s): {', '.join(missing)}")
    return found


def _table_after(ws, first_header: str, second_header: str, max_row: int = 400):
    """Yield the rows under a header row whose first two cells are the given labels."""
    for r in range(1, max_row):
        if ws.cell(r, 1).value == first_header and ws.cell(r, 2).value == second_header:
            row = r + 1
            while ws.cell(row, 1).value not in (None, ""):
                yield [ws.cell(row, c).value for c in range(1, 5)]
                row += 1
            return


def _blank_to_none(v):
    return None if v == "" else v


def extract(wb, cfg: dict) -> dict:
    """``wb`` is an openpyxl workbook loaded with data_only=True (formula results)."""
    raw_ws, calc_ws = _sheet(wb, "Raw Data"), _sheet(wb, "Calculations")
    raw_cols = _header_map(raw_ws, 1, RAW_FIELDS)
    calc_cols = _header_map(calc_ws, 1, CALC_FIELDS)

    items = []
    for r in range(2, calc_ws.max_row + 1):
        sku = calc_ws.cell(r, calc_cols["sku"]).value
        if sku in (None, ""):
            continue
        item = {key: _blank_to_none(calc_ws.cell(r, col).value) for key, col in calc_cols.items()}
        for key, col in raw_cols.items():
            if key != "sku":
                item[key] = _blank_to_none(raw_ws.cell(r, col).value)
        item["sku"] = str(item["sku"])
        item["supplier"] = item["supplier"] or ""
        for key in INT_FIELDS:
            if isinstance(item[key], float):
                item[key] = int(round(item[key]))
        items.append(item)
    if not items:
        if calc_ws.max_row > 1:
            raise WorkbookError("The workbook has no saved formula results. Open it in Excel and save it, "
                                "or install LibreOffice so the pipeline can recalculate it.")
        raise WorkbookError("The Calculations sheet has no products")
    items.sort(key=lambda x: x["rank"])

    dash = _sheet(wb, "Dashboard")
    kpis = {}
    for r in range(1, 40):
        label = dash.cell(r, 1).value
        if label in KPI_LABELS:
            kpis[KPI_LABELS[label]] = dash.cell(r, 2).value
    missing = [label for label, key in KPI_LABELS.items() if key not in kpis]
    if missing:
        raise WorkbookError(f"'Dashboard' sheet is missing key figure(s): {', '.join(missing)}")

    abc_ws = _sheet(wb, "ABC Analysis")
    abc_summary = []
    for r in range(1, 20):
        if abc_ws.cell(r, 1).value in ("A", "B", "C") and isinstance(abc_ws.cell(r, 2).value, (int, float)):
            v = [abc_ws.cell(r, c).value for c in range(1, 8)]
            abc_summary.append({"class": v[0], "skus": v[1], "pct_skus": v[2], "annual_consumption_value": v[3],
                                "pct_value": v[4], "inventory_value": v[5], "pct_inventory_value": v[6]})

    rec_ws = _sheet(wb, "Recommendations")
    recommendations = [
        {"severity": str(priority or "Info").lower(), "title": title or "", "detail": detail or ""}
        for _n, priority, title, detail in _table_after(rec_ws, "#", "Priority")
    ]

    issues = [
        {"level": "warning", "sku": x["sku"], "message": f"SKU {x['sku']} ({x['name']}): {x['data_check']}"}
        for x in items if x.get("data_check") not in (None, "OK")
    ]
    dq = _sheet(wb, "Data Quality")
    for message, level, sku, _ in _table_after(dq, "Message", "Level"):
        issues.append({"level": str(level or "info").lower(), "sku": sku or None, "message": str(message)})

    settings = {}
    for name, key in SETTING_NAMES.items():
        if name not in wb.defined_names:
            raise WorkbookError(f"The workbook has no named cell '{name}' (Settings sheet)")
        sheet, ref = next(wb.defined_names[name].destinations)
        settings[key] = wb[sheet][ref.replace("$", "")].value
    settings = {
        "working_days_per_year": settings["working_days_per_year"],
        "abc_thresholds": {"A": settings["A"], "B": settings["B"]},
        "watch_buffer_pct": settings["watch_buffer_pct"],
        "overstock_days": settings["overstock_days"],
    }

    return {
        "kpis": kpis,
        "abc_summary": abc_summary,
        "recommendations": recommendations,
        "issues": issues,
        "items": rounded_for_json(items),
        "settings": settings,
        "status_order": STATUS_ORDER,
    }
