"""Step 2 - calculate every inventory metric, the ABC class and recommendations.

Formulas (D = annual demand, S = ordering cost per order, H = holding cost per unit):
    Daily demand              = D / working days per year
    Annual consumption value  = D x unit cost
    Inventory value           = current stock x unit cost
    Holding cost per unit (H) = unit cost x holding cost %
    EOQ                       = sqrt(2 x D x S / H)
    Safety stock              = daily demand x safety days
    Reorder point (ROP)       = daily demand x lead time + safety stock
    Max stock level           = safety stock + EOQ
    Days of cover             = current stock / daily demand
    Inventory turnover        = D / current stock
ABC class: sort by annual consumption value (high -> low), then
    A = cumulative share <= A threshold (80%), B <= B threshold (95%), C = rest.
Status:
    Reorder now -> stock <= ROP
    Watch       -> stock <= ROP x (1 + watch buffer)
    Overstock   -> days of cover > overstock days (or no demand at all)
    Healthy     -> everything else
"""
from __future__ import annotations

import math
from collections import defaultdict

STATUS_ORDER = ["Reorder now", "Watch", "Overstock", "Healthy"]


def _r(x, nd=2):
    return None if x is None else round(x, nd)


def xl_round(x: float) -> int:
    """Excel ROUND(x, 0) for x >= 0: halves round up (Python's round() rounds half to even).
    The value is first snapped to 9 decimals, like Excel's 15-significant-digit arithmetic."""
    return math.floor(round(x, 9) + 0.5)


def xl_roundup(x: float) -> int:
    """Excel ROUNDUP(x, 0) for x >= 0."""
    return math.ceil(round(x, 9))


def compute(rows: list[dict], cfg: dict) -> list[dict]:
    """Return one dict per product with every metric at full precision.

    The arithmetic mirrors the formulas written into the Excel workbook cell for cell,
    so the workbook's formulas and this Python code always give the same numbers
    (checked in CI by pipeline/verify_workbook.py)."""
    days = cfg["working_days_per_year"]
    t_a = cfg["abc_thresholds"]["A"]
    t_b = cfg["abc_thresholds"]["B"]
    watch = cfg["watch_buffer_pct"]
    over_days = cfg["overstock_days"]

    items = []
    for r in rows:
        d, cost, stock = r["annual_demand"], r["unit_cost"], r["current_stock"]
        daily = d / days
        h = cost * r["holding_cost_pct"]
        eoq = xl_round(math.sqrt(2 * d * r["ordering_cost"] / h)) if d > 0 and h > 0 else 0
        ss = xl_roundup(daily * r["safety_days"])
        rop = xl_roundup(daily * r["lead_time_days"]) + ss
        max_stock = ss + eoq
        cover = stock / daily if daily > 0 else None
        turnover = d / stock if stock > 0 else None

        if d > 0 and stock <= rop:
            status = "Reorder now"
        elif d > 0 and stock <= rop * (1 + watch):
            status = "Watch"
        elif d == 0 or cover > over_days:
            status = "Overstock"
        else:
            status = "Healthy"

        order_qty = xl_roundup(rop + eoq - stock) if status == "Reorder now" else 0
        excess_units = max(0, stock - max_stock)

        items.append(
            {
                "sku": r["sku"],
                "source_row": r["row"],
                "name": r["name"],
                "category": r["category"] or "Uncategorised",
                "supplier": r.get("supplier") or "",
                "mrp": r.get("mrp"),
                "unit_cost": cost,
                "annual_demand": d,
                "lead_time_days": r["lead_time_days"],
                "current_stock": stock,
                "ordering_cost": r["ordering_cost"],
                "holding_cost_pct": r["holding_cost_pct"],
                "safety_days": r["safety_days"],
                "daily_demand": daily,
                "annual_consumption_value": d * cost,
                "inventory_value": stock * cost,
                "holding_cost_unit": h,
                "eoq": eoq,
                "safety_stock": ss,
                "reorder_point": rop,
                "max_stock": max_stock,
                "days_of_cover": cover,
                "turnover": turnover,
                "status": status,
                "order_qty": order_qty,
                "order_value": order_qty * cost,
                "excess_units": excess_units,
                "excess_value": excess_units * cost,
            }
        )

    # ABC classification on annual consumption value. Ties keep the raw-file order,
    # matching the workbook's RANK(...) + COUNTIF(...) - 1 tie-break.
    items.sort(key=lambda x: x["annual_consumption_value"], reverse=True)
    total = sum(x["annual_consumption_value"] for x in items) or 1.0
    running = 0.0
    for rank, x in enumerate(items, start=1):
        running += x["annual_consumption_value"]
        cum = running / total
        x["rank"] = rank
        x["pct_value"] = x["annual_consumption_value"] / total
        x["cumulative_pct"] = cum
        if rank == 1 or cum <= t_a + 1e-9:
            x["abc_class"] = "A"
        elif cum <= t_b + 1e-9:
            x["abc_class"] = "B"
        else:
            x["abc_class"] = "C"
    return items


# Decimal places used when the items are written to inventory.json for the website.
JSON_DECIMALS = {
    "mrp": 2, "unit_cost": 2, "annual_demand": 2, "lead_time_days": 2, "current_stock": 2,
    "ordering_cost": 2, "holding_cost_pct": 4, "safety_days": 2, "daily_demand": 2,
    "annual_consumption_value": 2, "inventory_value": 2, "holding_cost_unit": 2,
    "days_of_cover": 1, "turnover": 2, "order_value": 2, "excess_units": 2, "excess_value": 2,
    "pct_value": 5, "cumulative_pct": 5,
}


def rounded_for_json(items: list[dict]) -> list[dict]:
    out = []
    for x in items:
        y = {k: v for k, v in x.items() if k != "source_row"}
        for key, nd in JSON_DECIMALS.items():
            y[key] = _r(y.get(key), nd)
        out.append(y)
    return out


def class_summary(items: list[dict]) -> list[dict]:
    total_n = len(items) or 1
    total_acv = sum(x["annual_consumption_value"] for x in items) or 1
    total_inv = sum(x["inventory_value"] for x in items) or 1
    out = []
    for cls in "ABC":
        group = [x for x in items if x["abc_class"] == cls]
        acv = sum(x["annual_consumption_value"] for x in group)
        inv = sum(x["inventory_value"] for x in group)
        out.append(
            {
                "class": cls,
                "skus": len(group),
                "pct_skus": round(len(group) / total_n, 4),
                "annual_consumption_value": round(acv, 2),
                "pct_value": round(acv / total_acv, 4),
                "inventory_value": round(inv, 2),
                "pct_inventory_value": round(inv / total_inv, 4),
            }
        )
    return out


def _money(v: float, sym: str) -> str:
    """Indian-style compact money: 1.2 Cr, 3.4 L, 56.7K."""
    a = abs(v)
    if a >= 1e7:
        return f"{sym}{v / 1e7:.2f} Cr"
    if a >= 1e5:
        return f"{sym}{v / 1e5:.2f} L"
    if a >= 1e3:
        return f"{sym}{v / 1e3:.1f}K"
    return f"{sym}{v:,.0f}"


def _n(count: int, word: str = "SKU") -> str:
    return f"{count} {word}{'' if count == 1 else 's'}"


def _names(group: list[dict], n: int = 3) -> str:
    names = [x["name"] for x in group[:n]]
    more = len(group) - n
    return ", ".join(names) + (f" and {more} more" if more > 0 else "")


def recommendations(items: list[dict], summary: list[dict], cfg: dict) -> list[dict]:
    sym = cfg["currency_symbol"]
    recs: list[dict] = []
    by_cls = {s["class"]: s for s in summary}

    reorder = sorted(
        [x for x in items if x["status"] == "Reorder now"],
        key=lambda x: (x["abc_class"], -(x["order_value"] or 0)),
    )
    if reorder:
        cash = sum(x["order_value"] for x in reorder)
        a_count = sum(1 for x in reorder if x["abc_class"] == "A")
        recs.append(
            {
                "severity": "critical",
                "title": f"Reorder {_n(len(reorder))} now",
                "detail": (
                    f"{_n(len(reorder))} {'is' if len(reorder) == 1 else 'are'} at or below their reorder point ({a_count} of them A-class). "
                    f"Placing the suggested orders needs about {_money(cash, sym)}. "
                    f"Start with: {_names(reorder)}."
                ),
            }
        )

    watch = sorted([x for x in items if x["status"] == "Watch"], key=lambda x: x["abc_class"])
    if watch:
        recs.append(
            {
                "severity": "warning",
                "title": f"Plan orders for {_n(len(watch))} on watch",
                "detail": (
                    f"{_n(len(watch))} {'is' if len(watch) == 1 else 'are'} within {round(cfg['watch_buffer_pct'] * 100)}% of their reorder point "
                    f"and will need an order soon: {_names(watch)}."
                ),
            }
        )

    a = by_cls["A"]
    if a["skus"]:
        long_lead = [x for x in items if x["abc_class"] == "A" and x["lead_time_days"] >= 10]
        detail = (
            f"{a['skus']} A-class SKUs ({a['pct_skus']:.0%} of products) drive {a['pct_value']:.0%} of annual "
            f"consumption value. Review their stock weekly, keep safety stock tight and negotiate supplier terms on these first."
        )
        if long_lead:
            detail += f" {len(long_lead)} of them have lead times of 10+ days - ask suppliers for shorter lead times."
        recs.append({"severity": "info", "title": "Focus control on A-class items", "detail": detail})

    over = sorted([x for x in items if x["status"] == "Overstock"], key=lambda x: -(x["inventory_value"] or 0))
    if over:
        tied = sum(x["inventory_value"] for x in over)
        recs.append(
            {
                "severity": "serious",
                "title": f"Release cash from {_n(len(over), 'overstocked SKU')}",
                "detail": (
                    f"{_n(len(over))} {'holds' if len(over) == 1 else 'hold'} more than {cfg['overstock_days']} days of stock, tying up "
                    f"{_money(tied, sym)}. Pause reorders and consider promotions or transfers: {_names(over)}."
                ),
            }
        )

    excess_total = sum(x["excess_value"] for x in items)
    if excess_total > 0:
        heavy = sorted(items, key=lambda x: -(x["excess_value"] or 0))
        heavy = [x for x in heavy if x["excess_value"] > 0]
        recs.append(
            {
                "severity": "serious",
                "title": "Bring stock down to EOQ-based levels",
                "detail": (
                    f"{_n(len(heavy))} {'holds' if len(heavy) == 1 else 'hold'} more than their maximum level (safety stock + EOQ). The extra stock is worth "
                    f"{_money(excess_total, sym)} - money that could fund A-class reorders. Largest: {_names(heavy)}."
                ),
            }
        )

    c = by_cls["C"]
    if c["skus"]:
        recs.append(
            {
                "severity": "info",
                "title": "Simplify C-class purchasing",
                "detail": (
                    f"{c['skus']} C-class SKUs ({c['pct_skus']:.0%} of products) are only {c['pct_value']:.0%} of consumption value. "
                    f"Order them less often in combined orders and use simple min/max rules instead of close monitoring."
                ),
            }
        )

    cat_acv: dict[str, float] = defaultdict(float)
    for x in items:
        cat_acv[x["category"]] += x["annual_consumption_value"]
    if cat_acv:
        top_cat, top_val = max(cat_acv.items(), key=lambda kv: kv[1])
        share = top_val / (sum(cat_acv.values()) or 1)
        recs.append(
            {
                "severity": "info",
                "title": f"{top_cat} is the biggest category",
                "detail": (
                    f"{top_cat} accounts for {share:.0%} of annual consumption value. Supplier performance and price "
                    f"negotiations in this category have the largest effect on inventory cost."
                ),
            }
        )
    return recs
