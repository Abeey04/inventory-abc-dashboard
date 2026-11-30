"""Step 3 - write the processed workbook with live Excel formulas.

Sheets: Raw Data (inputs) -> Calculations -> ABC Analysis -> Dashboard -> Recommendations,
plus Data Quality and Settings. Only Raw Data and Settings hold typed-in values; every
other number is an Excel formula, so editing an input in Excel (a SKU, a stock level,
a threshold) updates every sheet.

Each formula is saved together with its current result (worked out in Python with the
same arithmetic as the formula), so the file shows correct numbers as soon as it opens,
even in Excel's Protected View. pipeline/verify_workbook.py recalculates the file with
LibreOffice and checks that every saved result matches what the formula really gives.
"""
from __future__ import annotations

import math
from collections import Counter
from pathlib import Path

import xlsxwriter

HEADER_BG = "#1C5CAB"
TITLE_COLOR = "#0D366B"
INPUT_BLUE = "#0000FF"
LINK_GREEN = "#008000"
CLASS_COLOR = {"A": "#2A78D6", "B": "#EB6834", "C": "#1BAF7A"}
CLASS_FILL = {"A": "#DCE9FA", "B": "#FCE3D8", "C": "#D6F2E7"}
STATUS_FILL = {"Reorder now": "#F6D5D5", "Watch": "#FEF0CC", "Overstock": "#FBE3D9", "Healthy": "#DDF2DD"}
EPS = "0.000000001"  # same tolerance as metrics.compute (1e-9)
RD = "'Raw Data'"
CA = "Calculations"


# ---- Python look-alikes of Excel text functions (for the saved results) ----------------
def _round_half_up(x: float, nd: int) -> float:
    f = 10 ** nd
    return math.copysign(math.floor(round(abs(x) * f, 6) + 0.5) / f, x)


def text_fixed2(x: float) -> str:  # TEXT(x, "0.00")
    return f"{_round_half_up(x, 2):.2f}"


def text_pct0(x: float) -> str:  # TEXT(x, "0%")
    return f"{_round_half_up(x * 100, 0):.0f}%"


def as_text(v) -> str:  # a number joined into text with &
    v = float(v)
    return str(int(v)) if v.is_integer() else repr(v)


class Book:
    """Thin wrapper around xlsxwriter with cached formats and formula+result writes."""

    def __init__(self, path: Path, sym: str):
        self.wb = xlsxwriter.Workbook(str(path), {"default_format_properties": {"font_name": "Arial", "font_size": 10}})
        self.money = f'"{sym}"#,##0'
        self.nums = {
            "money": self.money,
            "money2": f'"{sym}"#,##0.00',
            "int": "#,##0",
            "dec1": "#,##0.0",
            "dec2": "#,##0.00",
            "pct": "0.0%",
            "pct0": "0%",
            "gen": "General",
        }
        self._formats: dict = {}

    def fmt(self, kind: str = "formula", num: str | None = None, **extra):
        key = (kind, num, tuple(sorted(extra.items())))
        if key not in self._formats:
            props = {"font_name": "Arial", "font_size": 10}
            if kind == "input":
                props["font_color"] = INPUT_BLUE
            elif kind == "link":
                props["font_color"] = LINK_GREEN
            elif kind == "assumption":
                props.update(font_color=INPUT_BLUE, bg_color="#FFFF00", border=1, border_color="#BFBFBF")
            elif kind == "header":
                props.update(bold=True, font_color="#FFFFFF", bg_color=HEADER_BG, text_wrap=True, valign="vcenter")
            elif kind == "title":
                props.update(bold=True, font_size=16, font_color=TITLE_COLOR)
            elif kind == "sub":
                props.update(bold=True, font_size=12, font_color=HEADER_BG)
            if num:
                props["num_format"] = self.nums.get(num, num)
            props.update(extra)
            self._formats[key] = self.wb.add_format(props)
        return self._formats[key]

    @staticmethod
    def fx(ws, ref: str, formula: str, value, fmt):
        """Write a formula and its current result."""
        ws.write_formula(ref, formula, fmt, "" if value is None else value)

    def headers(self, ws, row: int, col: int, labels: list[str]):
        for i, label in enumerate(labels):
            ws.write_string(row, col + i, label, self.fmt("header"))

    def text(self, ws, ref: str, value: str, kind: str = "formula", **extra):
        ws.write_string(ref, value, self.fmt(kind, **extra))


def _class_rules(book: Book, ws, rng: str):
    for cls, color in CLASS_FILL.items():
        ws.conditional_format(rng, {"type": "cell", "criteria": "==", "value": f'"{cls}"',
                                    "format": book.wb.add_format({"bg_color": color, "bold": True})})


def _status_rules(book: Book, ws, rng: str):
    for status, color in STATUS_FILL.items():
        ws.conditional_format(rng, {"type": "cell", "criteria": "==", "value": f'"{status}"',
                                    "format": book.wb.add_format({"bg_color": color})})


def write_workbook(path: Path, items, summary, kpis, recs, issues, meta, cfg):  # noqa: C901 - one sheet per block
    sym = cfg["currency_symbol"]
    path.parent.mkdir(parents=True, exist_ok=True)
    book = Book(path, sym)
    wb = book.wb
    F = book.fmt

    order = sorted(items, key=lambda x: x["source_row"])  # raw-file order = sheet row order
    n = len(order)
    last = n + 1  # last data row in Raw Data / Calculations
    pos = {x["sku"]: i for i, x in enumerate(order, start=1)}  # 1-based position inside the ranges
    sku_len = Counter(len(x["sku"]) for x in order).most_common(1)[0][0]
    sku_counts = Counter(x["sku"] for x in order)
    reorder = sorted([x for x in order if x["status"] == "Reorder now"], key=lambda x: (x["abc_class"], x["source_row"]))
    reorder_seq = {x["sku"]: i for i, x in enumerate(reorder, start=1)}
    by_rank = sorted(items, key=lambda x: x["rank"])

    def col(sheet: str, letter: str) -> str:
        return f"{sheet}!${letter}$2:${letter}${last}"

    s = cfg
    settings = [
        # label, value, defined name, number format, note
        ("Working days per year", s["working_days_per_year"], "WorkingDays", "gen", "Daily demand = annual demand ÷ working days"),
        ("A-class cut-off", s["abc_thresholds"]["A"], "CutoffA", "pct0", "Cumulative share of annual consumption value"),
        ("B-class cut-off", s["abc_thresholds"]["B"], "CutoffB", "pct0", "Cumulative share of annual consumption value"),
        ("Watch buffer", s["watch_buffer_pct"], "WatchBuffer", "pct0", "'Watch' = stock within this % above the reorder point"),
        ("Overstock threshold (days of cover)", s["overstock_days"], "OverstockDays", "gen", "'Overstock' = more days of stock than this"),
        ("Expected SKU length", sku_len, "SkuLength", "gen", "Most common SKU length in the raw data; used by the data checks"),
    ]

    # ------------------------------------------------------------------ Raw Data
    ws = wb.add_worksheet("Raw Data")
    raw_headers = ["SKU", "Product Name", "Category", "Supplier", "MRP", "Unit Cost", "Annual Demand",
                   "Lead Time (days)", "Current Stock", "Ordering Cost (per order)", "Holding Cost %", "Safety Days"]
    book.headers(ws, 0, 0, raw_headers)
    for i, x in enumerate(order, start=1):
        ws.write_string(i, 0, x["sku"], F("input"))
        ws.write_string(i, 1, x["name"], F("input"))
        ws.write_string(i, 2, x["category"], F("input"))
        ws.write_string(i, 3, x["supplier"], F("input")) if x["supplier"] else ws.write_blank(i, 3, None, F("input"))
        if x["mrp"] is None:
            ws.write_blank(i, 4, None, F("input", "money"))
        else:
            ws.write_number(i, 4, x["mrp"], F("input", "money"))
        ws.write_number(i, 5, x["unit_cost"], F("input", "money2"))
        ws.write_number(i, 6, x["annual_demand"], F("input", "int"))
        ws.write_number(i, 7, x["lead_time_days"], F("input", "gen"))
        ws.write_number(i, 8, x["current_stock"], F("input", "int"))
        ws.write_number(i, 9, x["ordering_cost"], F("input", "money"))
        ws.write_number(i, 10, x["holding_cost_pct"], F("input", "pct"))
        ws.write_number(i, 11, x["safety_days"], F("input", "gen"))
    ws.set_row(0, 30)
    for c, w in enumerate([14, 42, 18, 14, 10, 11, 13, 10, 12, 13, 11, 10]):
        ws.set_column(c, c, w)
    ws.freeze_panes(1, 2)
    ws.autofilter(0, 0, n, len(raw_headers) - 1)

    # ------------------------------------------------------------------ Calculations
    ws = wb.add_worksheet(CA)
    calc_headers = ["SKU", "Product Name", "Category", "Daily Demand", "Annual Consumption Value", "% of Total Value",
                    "Rank", "Cumulative %", "ABC Class", "Inventory Value", "Holding Cost / Unit", "EOQ (units)",
                    "Safety Stock", "Reorder Point", "Max Stock (SS + EOQ)", "Days of Cover", "Inventory Turnover",
                    "Inventory Status", "Suggested Order Qty", "Order Value", "Excess Units", "Excess Value",
                    "Class # (helper)", "Reorder # (helper)", "Data Check"]
    book.headers(ws, 0, 0, calc_headers)
    E_ = f"$E$2:$E${last}"
    for i, x in enumerate(order, start=1):
        r = i + 1
        sk = x["sku"]
        problems = []
        if sku_counts[sk] > 1:
            problems.append("Duplicate SKU.")
        if len(sk) != sku_len:
            problems.append("Check SKU length.")
        if x["unit_cost"] <= 0:
            problems.append("Unit cost must be > 0.")
        check = " ".join(problems) if problems else "OK"
        cells = [
            ("A", f"={RD}!A{r}", sk, F("link")),
            ("B", f"={RD}!B{r}", x["name"], F("link")),
            ("C", f"={RD}!C{r}", x["category"], F("link")),
            ("D", f"={RD}!G{r}/WorkingDays", x["daily_demand"], F(num="dec2")),
            ("E", f"={RD}!G{r}*{RD}!F{r}", x["annual_consumption_value"], F(num="money")),
            ("F", f"=E{r}/SUM({E_})", x["pct_value"], F(num="pct")),
            ("G", f"=RANK(E{r},{E_},0)+COUNTIF($E$2:E{r},E{r})-1", x["rank"], F(num="gen")),
            ("H", f'=SUMIF($G$2:$G${last},"<="&G{r},{E_})/SUM({E_})', x["cumulative_pct"], F(num="pct")),
            ("I", f'=IF(OR(G{r}=1,H{r}<=CutoffA+{EPS}),"A",IF(H{r}<=CutoffB+{EPS},"B","C"))', x["abc_class"], F(align="center")),
            ("J", f"={RD}!I{r}*{RD}!F{r}", x["inventory_value"], F(num="money")),
            ("K", f"={RD}!F{r}*{RD}!K{r}", x["holding_cost_unit"], F(num="money2")),
            ("L", f"=IF(AND({RD}!G{r}>0,K{r}>0),ROUND(SQRT(2*{RD}!G{r}*{RD}!J{r}/K{r}),0),0)", x["eoq"], F(num="int")),
            ("M", f"=ROUNDUP(D{r}*{RD}!L{r},0)", x["safety_stock"], F(num="int")),
            ("N", f"=ROUNDUP(D{r}*{RD}!H{r},0)+M{r}", x["reorder_point"], F(num="int")),
            ("O", f"=M{r}+L{r}", x["max_stock"], F(num="int")),
            ("P", f'=IF(D{r}>0,{RD}!I{r}/D{r},"")', x["days_of_cover"], F(num="dec1")),
            ("Q", f'=IF({RD}!I{r}>0,{RD}!G{r}/{RD}!I{r},"")', x["turnover"], F(num="dec1")),
            ("R", f'=IF(AND(D{r}>0,{RD}!I{r}<=N{r}),"Reorder now",IF(AND(D{r}>0,{RD}!I{r}<=N{r}*(1+WatchBuffer)),'
                  f'"Watch",IF(D{r}=0,"Overstock",IF(P{r}>OverstockDays,"Overstock","Healthy"))))', x["status"], F()),
            ("S", f'=IF(R{r}="Reorder now",ROUNDUP(N{r}+L{r}-{RD}!I{r},0),0)', x["order_qty"], F(num="int")),
            ("T", f"=S{r}*{RD}!F{r}", x["order_value"], F(num="money")),
            ("U", f"=MAX(0,{RD}!I{r}-O{r})", x["excess_units"], F(num="int")),
            ("V", f"=U{r}*{RD}!F{r}", x["excess_value"], F(num="money")),
            ("W", f'=IF(I{r}="A",1,IF(I{r}="B",2,3))', "ABC".index(x["abc_class"]) + 1, F(num="gen", font_color="#7F7F7F")),
            ("X", f'=IF(R{r}="Reorder now",COUNTIFS($R$2:$R${last},"Reorder now",$W$2:$W${last},"<"&W{r})'
                  f'+COUNTIFS($R$2:R{r},"Reorder now",$W$2:W{r},W{r}),"")', reorder_seq.get(sk), F(num="gen", font_color="#7F7F7F")),
            ("Y", f'=IF(AND(COUNTIF($A$2:$A${last},A{r})=1,LEN(A{r})=SkuLength,{RD}!F{r}>0),"OK",'
                  f'TRIM(IF(COUNTIF($A$2:$A${last},A{r})>1,"Duplicate SKU. ","")&IF(LEN(A{r})<>SkuLength,"Check SKU length. ","")'
                  f'&IF({RD}!F{r}<=0,"Unit cost must be > 0. ","")))', check, F()),
        ]
        for letter, formula, value, fmt in cells:
            book.fx(ws, f"{letter}{r}", formula, value, fmt)
    ws.set_row(0, 30)
    for c, w in enumerate([14, 40, 18, 9, 15, 9, 7, 11, 8, 14, 11, 9, 9, 9, 11, 9, 10, 14, 11, 12, 9, 12, 8, 9, 18]):
        ws.set_column(c, c, w)
    ws.freeze_panes(1, 3)
    ws.autofilter(0, 0, n, len(calc_headers) - 1)
    _class_rules(book, ws, f"I2:I{last}")
    _status_rules(book, ws, f"R2:R{last}")
    ws.conditional_format(f"Y2:Y{last}", {"type": "cell", "criteria": "!=", "value": '"OK"',
                                          "format": wb.add_format({"bg_color": "#F6D5D5"})})

    # ------------------------------------------------------------------ ABC Analysis
    ws = wb.add_worksheet("ABC Analysis")
    book.text(ws, "A1", "ABC Analysis - products ranked by annual consumption value", "title")
    book.fx(ws, "A2", '="A = top "&TEXT(CutoffA,"0%")&" of cumulative value, B = up to "&TEXT(CutoffB,"0%")&", C = the rest"',
            f"A = top {text_pct0(s['abc_thresholds']['A'])} of cumulative value, B = up to {text_pct0(s['abc_thresholds']['B'])}, C = the rest",
            F())
    book.headers(ws, 3, 0, ["Class", "SKUs", "% of SKUs", "Annual Consumption Value", "% of Value", "Inventory Value",
                            "% of Inventory Value"])
    tot = {"n": sum(c["skus"] for c in summary),
           "acv": sum(x["annual_consumption_value"] for x in items),
           "inv": sum(x["inventory_value"] for x in items)}
    for j, cls in enumerate("ABC"):
        r = 5 + j
        grp = [x for x in items if x["abc_class"] == cls]
        acv = sum(x["annual_consumption_value"] for x in grp)
        inv = sum(x["inventory_value"] for x in grp)
        book.text(ws, f"A{r}", cls, align="center")
        book.fx(ws, f"B{r}", f"=COUNTIF({col(CA, 'I')},$A{r})", len(grp), F(num="int"))
        book.fx(ws, f"C{r}", f"=B{r}/SUM($B$5:$B$7)", len(grp) / tot["n"], F(num="pct"))
        book.fx(ws, f"D{r}", f"=SUMIF({col(CA, 'I')},$A{r},{col(CA, 'E')})", acv, F(num="money"))
        book.fx(ws, f"E{r}", f"=D{r}/SUM($D$5:$D$7)", acv / tot["acv"], F(num="pct"))
        book.fx(ws, f"F{r}", f"=SUMIF({col(CA, 'I')},$A{r},{col(CA, 'J')})", inv, F(num="money"))
        book.fx(ws, f"G{r}", f"=F{r}/SUM($F$5:$F$7)", inv / tot["inv"], F(num="pct"))
    book.text(ws, "A8", "Total", bold=True)
    for letter, value, num in [("B", tot["n"], "int"), ("C", 1.0, "pct"), ("D", tot["acv"], "money"),
                               ("E", 1.0, "pct"), ("F", tot["inv"], "money"), ("G", 1.0, "pct")]:
        book.fx(ws, f"{letter}8", f"=SUM({letter}5:{letter}7)", value, F(num=num, bold=True, top=1))
    _class_rules(book, ws, "A5:A7")

    book.headers(ws, 10, 0, ["Rank", "SKU", "Product Name", "Category", "Annual Demand", "Unit Cost",
                             "Annual Consumption Value", "% of Total", "Cumulative %", "ABC Class", "Calc row (helper)"])
    for k, x in enumerate(by_rank, start=1):
        r = 11 + k
        book.fx(ws, f"A{r}", "=ROW()-ROW($A$11)", k, F(num="gen"))
        book.fx(ws, f"K{r}", f"=MATCH($A{r},{col(CA, 'G')},0)", pos[x["sku"]], F(num="gen", font_color="#7F7F7F"))
        for letter, src, value, fmt in [
            ("B", col(CA, "A"), x["sku"], F("link")),
            ("C", col(CA, "B"), x["name"], F("link")),
            ("D", col(CA, "C"), x["category"], F("link")),
            ("E", col(RD, "G"), x["annual_demand"], F("link", "int")),
            ("F", col(RD, "F"), x["unit_cost"], F("link", "money2")),
            ("G", col(CA, "E"), x["annual_consumption_value"], F("link", "money")),
            ("H", col(CA, "F"), x["pct_value"], F("link", "pct")),
            ("I", col(CA, "H"), x["cumulative_pct"], F("link", "pct")),
            ("J", col(CA, "I"), x["abc_class"], F("link", align="center")),
        ]:
            book.fx(ws, f"{letter}{r}", f"=INDEX({src},$K{r})", value, fmt)
    _class_rules(book, ws, f"J12:J{11 + n}")
    for c, w in enumerate([8, 14, 42, 18, 13, 11, 16, 10, 12, 9, 10]):
        ws.set_column(c, c, w)
    ws.set_row(3, 30)
    ws.set_row(10, 30)
    ws.freeze_panes(11, 0)

    # ------------------------------------------------------------------ Dashboard
    ws = wb.add_worksheet("Dashboard")
    book.text(ws, "A1", "Inventory Dashboard", "title")
    book.text(ws, "A2", f"Source: {meta['source_file']}  |  Generated: {meta['generated_at']}  |  "
                        "All figures are formulas and update when Raw Data or Settings change", font_color="#595959")
    book.text(ws, "A4", "Key figures", "sub")
    covers = [x["days_of_cover"] for x in items if x["days_of_cover"] is not None]
    counts = Counter(x["status"] for x in items)
    cls_counts = Counter(x["abc_class"] for x in items)
    kpi_rows = [
        ("Total SKUs", f"=COUNTA({col(CA, 'A')})", n, "int"),
        ("Total inventory value", f"=SUM({col(CA, 'J')})", tot["inv"], "money"),
        ("Annual consumption value", f"=SUM({col(CA, 'E')})", tot["acv"], "money"),
        ("A-class SKUs", f'=COUNTIF({col(CA, "I")},"A")', cls_counts["A"], "int"),
        ("B-class SKUs", f'=COUNTIF({col(CA, "I")},"B")', cls_counts["B"], "int"),
        ("C-class SKUs", f'=COUNTIF({col(CA, "I")},"C")', cls_counts["C"], "int"),
        ("Items to reorder", f'=COUNTIF({col(CA, "R")},"Reorder now")', counts["Reorder now"], "int"),
        ("Items on watch", f'=COUNTIF({col(CA, "R")},"Watch")', counts["Watch"], "int"),
        ("Overstocked items", f'=COUNTIF({col(CA, "R")},"Overstock")', counts["Overstock"], "int"),
        ("Cash needed for reorders", f"=SUM({col(CA, 'T')})", sum(x["order_value"] for x in items), "money"),
        ("Avg inventory days (days of cover)", f"=IFERROR(AVERAGE({col(CA, 'P')}),0)",
         sum(covers) / len(covers) if covers else 0, "dec1"),
        ("Excess stock value", f"=SUM({col(CA, 'V')})", sum(x["excess_value"] for x in items), "money"),
    ]
    for i, (label, formula, value, num) in enumerate(kpi_rows):
        r = 5 + i
        book.text(ws, f"A{r}", label)
        book.fx(ws, f"B{r}", formula, value, F(num=num, bold=True))
    KPI = {"reorder": "Dashboard!$B$11", "watch": "Dashboard!$B$12", "over": "Dashboard!$B$13",
           "cash": "Dashboard!$B$14", "excess": "Dashboard!$B$16", "a": "Dashboard!$B$8", "c": "Dashboard!$B$10"}

    book.text(ws, "D4", "Inventory value by ABC class", "sub")
    book.headers(ws, 4, 3, ["Class", "Inventory Value", "Annual Consumption Value", "SKUs"])
    for j, cls in enumerate("ABC"):
        r = 6 + j
        grp = [x for x in items if x["abc_class"] == cls]
        book.text(ws, f"D{r}", cls, align="center")
        book.fx(ws, f"E{r}", f"=SUMIF({col(CA, 'I')},$D{r},{col(CA, 'J')})", sum(x["inventory_value"] for x in grp), F(num="money"))
        book.fx(ws, f"F{r}", f"=SUMIF({col(CA, 'I')},$D{r},{col(CA, 'E')})", sum(x["annual_consumption_value"] for x in grp), F(num="money"))
        book.fx(ws, f"G{r}", f"=COUNTIF({col(CA, 'I')},$D{r})", len(grp), F(num="int"))
    _class_rules(book, ws, "D6:D8")

    top_n = min(10, n)
    book.text(ws, "D10", "Top 10 SKUs by annual consumption value", "sub")
    book.headers(ws, 10, 3, ["Rank", "SKU", "Product Name", "Annual Consumption Value", "Class"])
    for k in range(1, top_n + 1):
        r = 11 + k
        x = by_rank[k - 1]
        book.fx(ws, f"D{r}", "=ROW()-ROW($D$11)", k, F(num="gen", align="center"))
        match = f"MATCH($D{r},{col(CA, 'G')},0)"
        book.fx(ws, f"E{r}", f"=INDEX({col(CA, 'A')},{match})", x["sku"], F("link"))
        book.fx(ws, f"F{r}", f"=INDEX({col(CA, 'B')},{match})", x["name"], F("link"))
        book.fx(ws, f"G{r}", f"=INDEX({col(CA, 'E')},{match})", x["annual_consumption_value"], F("link", "money"))
        book.fx(ws, f"H{r}", f"=INDEX({col(CA, 'I')},{match})", x["abc_class"], F("link", align="center"))
    _class_rules(book, ws, f"H12:H{11 + top_n}")

    cats = sorted({x["category"] for x in items})
    cat_top = 11 + top_n + 2  # sub-title row
    cat_first, cat_last = cat_top + 2, cat_top + 1 + len(cats)
    book.text(ws, f"D{cat_top}", "Value by category", "sub")
    book.headers(ws, cat_top, 3, ["Category", "SKUs", "Annual Consumption Value", "Inventory Value", "Items to Reorder"])
    for j, cat in enumerate(cats):
        r = cat_first + j
        grp = [x for x in items if x["category"] == cat]
        book.text(ws, f"D{r}", cat)
        book.fx(ws, f"E{r}", f"=COUNTIF({col(CA, 'C')},$D{r})", len(grp), F(num="int"))
        book.fx(ws, f"F{r}", f"=SUMIF({col(CA, 'C')},$D{r},{col(CA, 'E')})", sum(x["annual_consumption_value"] for x in grp), F(num="money"))
        book.fx(ws, f"G{r}", f"=SUMIF({col(CA, 'C')},$D{r},{col(CA, 'J')})", sum(x["inventory_value"] for x in grp), F(num="money"))
        book.fx(ws, f"H{r}", f'=COUNTIFS({col(CA, "C")},$D{r},{col(CA, "R")},"Reorder now")',
                sum(1 for x in grp if x["status"] == "Reorder now"), F(num="int"))

    alert_top = cat_last + 2
    hdr = alert_top + 1  # header row (1-based)
    book.text(ws, f"D{alert_top}", "Reorder alert (A-class first)", "sub")
    book.headers(ws, hdr - 1, 3, ["#", "SKU", "Product Name", "Current Stock", "Reorder Point", "Order Qty",
                                  "Order Value", "Class"])
    for k in range(1, n + 1):
        r = hdr + k
        x = reorder[k - 1] if k <= len(reorder) else None
        book.fx(ws, f"D{r}", f'=IF(ROW()-ROW($D${hdr})<=$B$11,ROW()-ROW($D${hdr}),"")', k if x else "", F(num="gen", align="center"))
        match = f"MATCH($D{r},{col(CA, 'X')},0)"
        for letter, src, key, fmt in [
            ("E", col(CA, "A"), "sku", F("link")),
            ("F", col(CA, "B"), "name", F("link")),
            ("G", col(RD, "I"), "current_stock", F("link", "int")),
            ("H", col(CA, "N"), "reorder_point", F("link", "int")),
            ("I", col(CA, "S"), "order_qty", F("link", "int")),
            ("J", col(CA, "T"), "order_value", F("link", "money")),
            ("K", col(CA, "I"), "abc_class", F("link", align="center")),
        ]:
            book.fx(ws, f"{letter}{r}", f'=IF($D{r}="","",INDEX({src},{match}))', x[key] if x else "", fmt)
    _class_rules(book, ws, f"K{hdr + 1}:K{hdr + n}")

    for c, w in [(0, 34), (1, 16), (2, 3), (3, 18), (4, 16), (5, 40), (6, 18), (7, 14), (8, 11), (9, 14), (10, 8)]:
        ws.set_column(c, c, w)
    ws.set_row(4, 30)
    ws.set_row(10, 30)
    ws.set_row(cat_top, 30)
    ws.set_row(hdr - 1, 30)

    chart = wb.add_chart({"type": "column"})
    for col_letter, name, color in [("C", "% of SKUs", "#2A78D6"), ("E", "% of consumption value", "#EB6834"),
                                    ("G", "% of inventory value", "#1BAF7A")]:
        chart.add_series({"name": name, "categories": "='ABC Analysis'!$A$5:$A$7",
                          "values": f"='ABC Analysis'!${col_letter}$5:${col_letter}$7",
                          "fill": {"color": color}, "gap": 80})
    chart.set_title({"name": "ABC classification: share of SKUs vs value", "name_font": {"size": 11}})
    chart.set_y_axis({"num_format": "0%", "major_gridlines": {"visible": True, "line": {"color": "#E1E0D9"}}})
    chart.set_legend({"position": "bottom"})
    chart.set_size({"width": 560, "height": 300})
    ws.insert_chart("M4", chart)

    chart = wb.add_chart({"type": "bar"})
    chart.add_series({"name": "Inventory value", "categories": "=Dashboard!$D$6:$D$8", "values": "=Dashboard!$E$6:$E$8",
                      "points": [{"fill": {"color": CLASS_COLOR[c]}} for c in "ABC"], "gap": 60,
                      "data_labels": {"value": True, "num_format": book.money}})
    chart.set_title({"name": "Inventory value by ABC class", "name_font": {"size": 11}})
    chart.set_x_axis({"num_format": book.money, "major_gridlines": {"visible": True, "line": {"color": "#E1E0D9"}}})
    chart.set_y_axis({"reverse": True})
    chart.set_legend({"none": True})
    chart.set_size({"width": 560, "height": 260})
    ws.insert_chart("M20", chart)

    chart = wb.add_chart({"type": "bar"})
    chart.add_series({"name": "Annual consumption value", "categories": f"=Dashboard!$F$12:$F${11 + top_n}",
                      "values": f"=Dashboard!$G$12:$G${11 + top_n}", "fill": {"color": "#2A78D6"}, "gap": 50})
    chart.set_title({"name": "Top 10 SKUs by annual consumption value", "name_font": {"size": 11}})
    chart.set_x_axis({"num_format": book.money, "major_gridlines": {"visible": True, "line": {"color": "#E1E0D9"}}})
    chart.set_y_axis({"reverse": True})
    chart.set_legend({"none": True})
    chart.set_size({"width": 560, "height": 380})
    ws.insert_chart("M34", chart)

    # ------------------------------------------------------------------ Recommendations
    ws = wb.add_worksheet("Recommendations")
    book.text(ws, "A1", "Recommendations", "title")
    book.text(ws, "A2", "Every sentence below is a formula, so the numbers follow the data.", font_color="#595959")
    book.headers(ws, 2, 0, ["#", "Priority", "Recommendation", "Details"])

    n_re, n_w, n_o = counts["Reorder now"], counts["Watch"], counts["Overstock"]
    cash = sum(x["order_value"] for x in items)
    a_re = sum(1 for x in items if x["status"] == "Reorder now" and x["abc_class"] == "A")
    a_long = sum(1 for x in items if x["abc_class"] == "A" and x["lead_time_days"] >= 10)
    over_val = sum(x["inventory_value"] for x in items if x["status"] == "Overstock")
    ex_n = sum(1 for x in items if x["excess_units"] > 0)
    ex_val = sum(x["excess_value"] for x in items)
    a_pct_sku, a_pct_val = cls_counts["A"] / n, sum(x["annual_consumption_value"] for x in items if x["abc_class"] == "A") / tot["acv"]
    c_pct_sku, c_pct_val = cls_counts["C"] / n, sum(x["annual_consumption_value"] for x in items if x["abc_class"] == "C") / tot["acv"]
    watch_txt = text_pct0(s["watch_buffer_pct"])
    od = as_text(s["overstock_days"])
    cat_acv = {c: sum(x["annual_consumption_value"] for x in items if x["category"] == c) for c in cats}
    top_cat = max(cats, key=lambda c: cat_acv[c])  # first max in table order, like MATCH(MAX(...))
    cat_d, cat_f = f"Dashboard!$D${cat_first}:$D${cat_last}", f"Dashboard!$F${cat_first}:$F${cat_last}"
    top_cat_f = f"INDEX({cat_d},MATCH(MAX({cat_f}),{cat_f},0))"
    R_, W_, O_ = KPI["reorder"], KPI["watch"], KPI["over"]

    def plural(k, one, many):
        return one if k == 1 else many

    rec_rows = [
        ("Critical",
         (f'=IF({R_}=0,"No SKUs need reordering","Reorder "&{R_}&" SKU"&IF({R_}=1,"","s")&" now")',
          "No SKUs need reordering" if n_re == 0 else f"Reorder {n_re} SKU{plural(n_re, '', 's')} now"),
         (f'=IF({R_}=0,"Every SKU is above its reorder point.",{R_}&IF({R_}=1," SKU is"," SKUs are")&" at or below the reorder point ("'
          f'&COUNTIFS({col(CA, "R")},"Reorder now",{col(CA, "I")},"A")&" A-class). The suggested orders need about {sym}"'
          f'&TEXT({KPI["cash"]}/100000,"0.00")&" L - see the Reorder alert on the Dashboard sheet.")',
          "Every SKU is above its reorder point." if n_re == 0 else
          f"{n_re}{plural(n_re, ' SKU is', ' SKUs are')} at or below the reorder point ({a_re} A-class). The suggested "
          f"orders need about {sym}{text_fixed2(cash / 100000)} L - see the Reorder alert on the Dashboard sheet.")),
        ("Warning",
         (f'=IF({W_}=0,"No SKUs on watch","Plan orders for "&{W_}&" SKU"&IF({W_}=1,"","s")&" on watch")',
          "No SKUs on watch" if n_w == 0 else f"Plan orders for {n_w} SKU{plural(n_w, '', 's')} on watch"),
         (f'=IF({W_}=0,"No SKU is within "&TEXT(WatchBuffer,"0%")&" of its reorder point.",{W_}&IF({W_}=1," SKU is"," SKUs are")'
          f'&" within "&TEXT(WatchBuffer,"0%")&" of the reorder point and will need an order soon.")',
          f"No SKU is within {watch_txt} of its reorder point." if n_w == 0 else
          f"{n_w}{plural(n_w, ' SKU is', ' SKUs are')} within {watch_txt} of the reorder point and will need an order soon.")),
        ("Info",
         (None, "Focus control on A-class items"),
         (f'={KPI["a"]}&" A-class SKUs ("&TEXT(\'ABC Analysis\'!$C$5,"0%")&" of products) drive "&TEXT(\'ABC Analysis\'!$E$5,"0%")'
          f'&" of annual consumption value. Review them weekly and negotiate supplier terms on these first; "'
          f'&COUNTIFS({col(CA, "I")},"A",{col(RD, "H")},">=10")&" of them have lead times of 10+ days."',
          f"{cls_counts['A']} A-class SKUs ({text_pct0(a_pct_sku)} of products) drive {text_pct0(a_pct_val)} of annual "
          f"consumption value. Review them weekly and negotiate supplier terms on these first; {a_long} of them have "
          f"lead times of 10+ days.")),
        ("Serious",
         (f'=IF({O_}=0,"No overstocked SKUs","Release cash from "&{O_}&" overstocked SKU"&IF({O_}=1,"","s"))',
          "No overstocked SKUs" if n_o == 0 else f"Release cash from {n_o} overstocked SKU{plural(n_o, '', 's')}"),
         (f'=IF({O_}=0,"No SKU holds more than "&OverstockDays&" days of stock.",{O_}&IF({O_}=1," SKU holds"," SKUs hold")'
          f'&" more than "&OverstockDays&" days of stock, tying up {sym}"'
          f'&TEXT(SUMIF({col(CA, "R")},"Overstock",{col(CA, "J")})/100000,"0.00")&" L. Pause reorders and consider promotions or transfers.")',
          f"No SKU holds more than {od} days of stock." if n_o == 0 else
          f"{n_o}{plural(n_o, ' SKU holds', ' SKUs hold')} more than {od} days of stock, tying up "
          f"{sym}{text_fixed2(over_val / 100000)} L. Pause reorders and consider promotions or transfers.")),
        ("Serious",
         (None, "Bring stock down to EOQ-based levels"),
         (f'=COUNTIF({col(CA, "U")},">0")&" SKUs hold more than their maximum level (safety stock + EOQ). The extra stock is '
          f'worth {sym}"&TEXT({KPI["excess"]}/100000,"0.00")&" L - money that could fund A-class reorders."',
          f"{ex_n} SKUs hold more than their maximum level (safety stock + EOQ). The extra stock is worth "
          f"{sym}{text_fixed2(ex_val / 100000)} L - money that could fund A-class reorders.")),
        ("Info",
         (None, "Simplify C-class purchasing"),
         (f'={KPI["c"]}&" C-class SKUs ("&TEXT(\'ABC Analysis\'!$C$7,"0%")&" of products) are only "'
          f'&TEXT(\'ABC Analysis\'!$E$7,"0%")&" of consumption value. Order them less often in combined orders and use '
          f'simple min/max rules."',
          f"{cls_counts['C']} C-class SKUs ({text_pct0(c_pct_sku)} of products) are only {text_pct0(c_pct_val)} of "
          f"consumption value. Order them less often in combined orders and use simple min/max rules.")),
        ("Info",
         (f'={top_cat_f}&" is the biggest category"', f"{top_cat} is the biggest category"),
         (f'={top_cat_f}&" accounts for "&TEXT(MAX({cat_f})/SUM({cat_f}),"0%")&" of annual consumption value. Supplier '
          f'performance and price negotiations here have the largest effect on inventory cost."',
          f"{top_cat} accounts for {text_pct0(cat_acv[top_cat] / tot['acv'])} of annual consumption value. Supplier "
          f"performance and price negotiations here have the largest effect on inventory cost.")),
    ]
    wrap = F(text_wrap=True, valign="top")
    for i, (priority, (t_formula, t_value), (d_formula, d_value)) in enumerate(rec_rows, start=1):
        r = 3 + i
        ws.write_number(f"A{r}", i, F(valign="top"))
        ws.write_string(f"B{r}", priority, F(valign="top"))
        if t_formula:
            book.fx(ws, f"C{r}", t_formula, t_value, F(bold=True, text_wrap=True, valign="top"))
        else:
            ws.write_string(f"C{r}", t_value, F(bold=True, text_wrap=True, valign="top"))
        book.fx(ws, f"D{r}", d_formula, d_value, wrap)
        ws.set_row(r - 1, 42)
    for c, w in [(0, 4), (1, 10), (2, 36), (3, 110)]:
        ws.set_column(c, c, w)

    # ------------------------------------------------------------------ Data Quality
    ws = wb.add_worksheet("Data Quality")
    book.text(ws, "A1", "Data quality report", "title")
    book.text(ws, "A3", "Live checks (formulas - update when Raw Data changes)", "sub")
    book.headers(ws, 3, 0, ["Check", "Count"])
    live = [
        ("Rows flagged in Calculations › Data Check (column Y)", f'=COUNTIF({col(CA, "Y")},"<>OK")',
         sum(1 for x in order if sku_counts[x["sku"]] > 1 or len(x["sku"]) != sku_len or x["unit_cost"] <= 0)),
        ("Duplicate SKUs", f"=SUMPRODUCT(--(COUNTIF({col(CA, 'A')},{col(CA, 'A')})>1))",
         sum(1 for x in order if sku_counts[x["sku"]] > 1)),
        ("SKUs whose length differs from Settings › Expected SKU length", f"=SUMPRODUCT(--(LEN({col(RD, 'A')})<>SkuLength))",
         sum(1 for x in order if len(x["sku"]) != sku_len)),
        ("Products with a unit cost of 0 or less", f'=COUNTIF({col(RD, "F")},"<=0")', sum(1 for x in order if x["unit_cost"] <= 0)),
    ]
    for i, (label, formula, value) in enumerate(live):
        r = 5 + i
        book.text(ws, f"A{r}", label)
        book.fx(ws, f"B{r}", formula, value, F(num="int", bold=True))
    ws.conditional_format("B5:B8", {"type": "cell", "criteria": ">", "value": 0,
                                    "format": wb.add_format({"bg_color": "#F6D5D5"})})
    log_top = 11
    book.text(ws, f"A{log_top}", f"Import log (pipeline run {meta['generated_at']}, sheet '{meta['sheet']}', "
                                 f"header row {meta['header_row']})", "sub")
    book.headers(ws, log_top, 0, ["Message", "Level", "SKU"])
    for i, issue in enumerate(issues):
        r = log_top + 1 + i
        ws.write_string(r, 0, issue["message"], F(text_wrap=True, valign="top"))
        ws.write_string(r, 1, issue["level"].title(), F(valign="top"))
        ws.write_string(r, 2, issue["sku"] or "", F(valign="top"))
    used_top = log_top + 3 + len(issues)
    book.text(ws, f"A{used_top}", "Raw columns used", "sub")
    book.headers(ws, used_top, 0, ["Raw column header", "Field"])
    for i, (field, header) in enumerate(meta["columns_used"].items()):
        ws.write_string(used_top + 1 + i, 0, header, F())
        ws.write_string(used_top + 1 + i, 1, field, F())
    for c, w in [(0, 90), (1, 14), (2, 16)]:
        ws.set_column(c, c, w)

    # ------------------------------------------------------------------ Settings
    ws = wb.add_worksheet("Settings")
    book.text(ws, "A1", "Settings & how this workbook works", "title")
    book.text(ws, "A3", "Blue text = typed-in input. Edit inputs on the Raw Data sheet and in the yellow cells below.", "input")
    book.text(ws, "A4", "Black text = formula. Green text = formula that pulls from another sheet. Both update automatically.")
    ws.write_string("A5", "Green example: Calculations column A shows the SKU from Raw Data, so fixing a SKU there fixes it everywhere.",
                    F("link"))
    book.text(ws, "A6", f"Formulas cover Raw Data rows 2-{last}. To add or remove products, update "
                        "data/raw/inventory_raw.xlsx and rerun the pipeline (or push it to GitHub).")
    book.headers(ws, 7, 0, ["Setting", "Value", "Name used in formulas", "Notes"])
    for i, (label, value, name, num, note) in enumerate(settings):
        r = 9 + i
        book.text(ws, f"A{r}", label)
        ws.write_number(f"B{r}", value, F("assumption", num))
        book.text(ws, f"C{r}", name, font_name="Consolas")
        book.text(ws, f"D{r}", note, font_color="#595959")
        wb.define_name(name, f"=Settings!$B${r}")
    for c, w in [(0, 38), (1, 10), (2, 22), (3, 70)]:
        ws.set_column(c, c, w)

    wb.set_properties({"title": "Inventory Optimization & ABC Analysis", "comments": "Generated by pipeline/process.py"})
    wb.worksheets()[3].activate()  # open on the Dashboard
    wb.close()
