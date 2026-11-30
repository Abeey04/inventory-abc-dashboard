"""Step 1 - read the raw Excel file and turn it into clean, validated rows.

The reader matches columns by *header name*, not by position, so the raw sheet
can have its columns in any order, extra columns, or units in brackets
("Unit Cost (₹)", "Modeled Unit Cost", ... all map to ``unit_cost``).
Any pre-calculated columns in the raw file are ignored: every metric is
recalculated by ``metrics.py`` so the numbers are always consistent.
"""
from __future__ import annotations

import re
from collections import Counter
from pathlib import Path

import openpyxl

# field key -> (accepted header names after normalisation, required?, kind)
FIELDS: dict[str, tuple[list[str], bool, str]] = {
    "sku": (["sku", "sku code", "sku id", "item code", "product code"], True, "text"),
    "name": (["product name", "product", "item name", "item", "name", "description"], True, "text"),
    "category": (["category", "product category"], True, "text"),
    "supplier": (["supplier", "vendor"], False, "text"),
    "mrp": (["mrp", "selling price"], False, "number"),
    "unit_cost": (["unit cost", "cost per unit", "unit price"], True, "number"),
    "annual_demand": (["annual demand", "yearly demand"], True, "number"),
    "lead_time_days": (["lead time", "lead time days"], True, "number"),
    "current_stock": (["current stock", "current inventory", "stock on hand", "on hand"], True, "number"),
    "ordering_cost": (["ordering cost", "order cost", "ordering cost per order"], True, "number"),
    "holding_cost_pct": (
        ["holding cost %", "holding cost pct", "holding cost percent", "holding %", "holding cost rate"],
        True,
        "number",
    ),
    "safety_days": (["safety days", "safety stock days"], False, "number"),
}

LABELS = {
    "sku": "SKU",
    "name": "Product Name",
    "category": "Category",
    "supplier": "Supplier",
    "mrp": "MRP",
    "unit_cost": "Unit Cost",
    "annual_demand": "Annual Demand",
    "lead_time_days": "Lead Time (days)",
    "current_stock": "Current Stock",
    "ordering_cost": "Ordering Cost",
    "holding_cost_pct": "Holding Cost %",
    "safety_days": "Safety Days",
}


class IngestError(Exception):
    """A problem that makes the file unusable (missing file / columns / rows)."""


def normalise_header(value) -> str:
    text = str(value).lower()
    text = re.sub(r"\(.*?\)", " ", text)  # drop units such as (₹) or (units)
    text = re.sub(r"\b(modeled|modelled|published)\b", " ", text)
    text = text.replace("_", " ")
    return re.sub(r"\s+", " ", text).strip()


def _match_headers(row) -> dict[str, int]:
    found: dict[str, int] = {}
    for idx, cell in enumerate(row):
        if cell is None:
            continue
        key = normalise_header(cell)
        for field, (aliases, _required, _kind) in FIELDS.items():
            if field not in found and key in aliases:
                found[field] = idx
                break
    return found


def _to_number(value):
    """Convert Excel cell content to float. Returns None when not numeric."""
    if value is None or value == "":
        return None
    if isinstance(value, bool):
        return None
    if isinstance(value, (int, float)):
        return float(value)
    text = str(value).strip()
    is_pct = text.endswith("%")
    text = re.sub(r"[^0-9.\-]", "", text)
    if text in ("", "-", ".", "-."):
        return None
    try:
        number = float(text)
    except ValueError:
        return None
    return number / 100 if is_pct else number


def read_raw(path: Path, default_safety_days: float):
    """Return (rows, issues, meta)."""
    if not path.exists():
        raise IngestError(f"Input file not found: {path}")

    workbook = openpyxl.load_workbook(path, data_only=True, read_only=True)
    issues: list[dict] = []

    sheet = header_idx = columns = None
    all_rows: list[tuple] = []
    for ws in workbook.worksheets:
        rows = list(ws.iter_rows(values_only=True))
        for i, row in enumerate(rows[:15]):
            matched = _match_headers(row)
            required_hits = sum(1 for f in matched if FIELDS[f][1])
            if required_hits >= 3:
                sheet, header_idx, columns, all_rows = ws, i, matched, rows
                break
        if sheet is not None:
            break

    if sheet is None:
        raise IngestError(
            "Could not find a header row. The first sheet must have column headers such as "
            "'SKU', 'Product Name', 'Unit Cost', 'Annual Demand'."
        )

    missing = [LABELS[f] for f, (_a, req, _k) in FIELDS.items() if req and f not in columns]
    if missing:
        raise IngestError("Missing required column(s): " + ", ".join(missing))

    header_row = all_rows[header_idx]
    used = set(columns.values())
    ignored = [str(h) for i, h in enumerate(header_row) if h is not None and i not in used]

    if "safety_days" not in columns:
        issues.append(
            {
                "level": "info",
                "sku": None,
                "message": f"No 'Safety Days' column found - using the default of {default_safety_days} days for every SKU.",
            }
        )

    rows: list[dict] = []
    seen: set[str] = set()
    pct_rescaled = 0
    for excel_row_no, raw in enumerate(all_rows[header_idx + 1 :], start=header_idx + 2):
        if raw is None or all(v is None or str(v).strip() == "" for v in raw):
            continue

        def cell(field):
            idx = columns.get(field)
            return raw[idx] if idx is not None and idx < len(raw) else None

        sku_raw = cell("sku")
        if sku_raw is None or str(sku_raw).strip() == "":
            issues.append({"level": "warning", "sku": None, "message": f"Row {excel_row_no}: no SKU code - row skipped."})
            continue
        if isinstance(sku_raw, float) and sku_raw.is_integer():
            sku_raw = int(sku_raw)
        sku = str(sku_raw).strip().upper()
        if isinstance(cell("sku"), (int, float)):
            issues.append(
                {
                    "level": "info",
                    "sku": sku,
                    "message": f"Row {excel_row_no}: SKU {sku} was stored as a number in Excel - converted to text.",
                }
            )
        if sku in seen:
            issues.append(
                {"level": "warning", "sku": sku, "message": f"Row {excel_row_no}: duplicate SKU {sku} - only the first row is used."}
            )
            continue

        record: dict = {"sku": sku, "row": excel_row_no}
        problems: list[str] = []
        for field, (_aliases, required, kind) in FIELDS.items():
            if field == "sku":
                continue
            value = cell(field)
            if kind == "text":
                record[field] = str(value).strip() if value not in (None, "") else ""
                if required and not record[field]:
                    problems.append(f"missing {LABELS[field]}")
            else:
                number = _to_number(value)
                if number is None and field == "safety_days":
                    number = float(default_safety_days)
                if number is None and required:
                    problems.append(f"{LABELS[field]} is not a number ({value!r})")
                record[field] = number

        if not problems:
            if record["unit_cost"] <= 0:
                problems.append("Unit Cost must be greater than 0")
            for f in ("annual_demand", "lead_time_days", "current_stock", "ordering_cost"):
                if record[f] < 0:
                    problems.append(f"{LABELS[f]} cannot be negative")
            if record["holding_cost_pct"] is not None and record["holding_cost_pct"] > 1:
                record["holding_cost_pct"] /= 100  # 25 -> 0.25
                pct_rescaled += 1
            if record["holding_cost_pct"] is not None and record["holding_cost_pct"] <= 0:
                problems.append("Holding Cost % must be greater than 0")

        if problems:
            issues.append(
                {"level": "warning", "sku": sku, "message": f"Row {excel_row_no}: {'; '.join(problems)} - row skipped."}
            )
            continue

        seen.add(sku)
        rows.append(record)

    if pct_rescaled:
        issues.append(
            {
                "level": "info",
                "sku": None,
                "message": f"{pct_rescaled} Holding Cost % value(s) were written as whole numbers (e.g. 25) and were read as percentages (25%).",
            }
        )

    if not rows:
        raise IngestError("No valid product rows found in the input file.")

    # SKU codes whose length differs from the usual length are likely typos.
    lengths = Counter(len(r["sku"]) for r in rows)
    usual_len, usual_count = lengths.most_common(1)[0]
    if usual_count >= len(rows) * 0.6:
        for r in rows:
            if len(r["sku"]) != usual_len:
                issues.append(
                    {
                        "level": "warning",
                        "sku": r["sku"],
                        "message": f"Row {r['row']}: SKU {r['sku']} has {len(r['sku'])} characters; most SKUs have {usual_len}. Check for a typo.",
                    }
                )

    meta = {
        "sheet": sheet.title,
        "header_row": header_idx + 1,
        "columns_used": {LABELS[f]: str(header_row[i]) for f, i in columns.items()},
        "columns_ignored": ignored,
    }
    if ignored:
        issues.append(
            {
                "level": "info",
                "sku": None,
                "message": f"{len(ignored)} pre-calculated column(s) in the raw file were ignored; all metrics are recalculated from the input columns.",
            }
        )
    workbook.close()
    return rows, issues, meta
