"""Inventory Optimization & ABC Analysis - data pipeline.

    python pipeline/process.py                 # uses config.json -> input_file
    python pipeline/process.py --input my.xlsx # process another file

Reads the raw Excel file, validates it, recalculates all inventory metrics and writes
    site/data/inventory.json           (read by the web dashboard)
    site/data/Inventory_Analysis.xlsx  (processed workbook, downloadable from the dashboard)

Exit code 1 means the input could not be used (the GitHub Action then stops and the
live dashboard keeps showing the last good data).
"""
from __future__ import annotations

import argparse
import json
import sys
from datetime import datetime, timezone
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))

from excel_report import write_workbook  # noqa: E402
from ingest import IngestError, read_raw  # noqa: E402
from metrics import STATUS_ORDER, class_summary, compute, recommendations, rounded_for_json  # noqa: E402

ROOT = Path(__file__).resolve().parent.parent


def kpis_for(items: list[dict]) -> dict:
    with_demand = [x["days_of_cover"] for x in items if x["days_of_cover"] is not None]
    reorder = [x for x in items if x["status"] == "Reorder now"]
    return {
        "total_skus": len(items),
        "inventory_value": round(sum(x["inventory_value"] for x in items), 2),
        "annual_consumption_value": round(sum(x["annual_consumption_value"] for x in items), 2),
        "a_skus": sum(1 for x in items if x["abc_class"] == "A"),
        "b_skus": sum(1 for x in items if x["abc_class"] == "B"),
        "c_skus": sum(1 for x in items if x["abc_class"] == "C"),
        "reorder_skus": len(reorder),
        "watch_skus": sum(1 for x in items if x["status"] == "Watch"),
        "overstock_skus": sum(1 for x in items if x["status"] == "Overstock"),
        "reorder_value": round(sum(x["order_value"] for x in reorder), 2),
        "avg_days_of_cover": round(sum(with_demand) / len(with_demand), 1) if with_demand else None,
        "excess_value": round(sum(x["excess_value"] for x in items), 2),
    }


def main() -> int:
    parser = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    parser.add_argument("--input", help="Raw Excel file (default: config.json input_file)")
    parser.add_argument("--config", default=str(ROOT / "config.json"))
    args = parser.parse_args()

    cfg = json.loads(Path(args.config).read_text(encoding="utf-8"))
    src = Path(args.input) if args.input else ROOT / cfg["input_file"]
    out_dir = ROOT / cfg["output_dir"]

    try:
        rows, issues, meta = read_raw(src, cfg["default_safety_days"])
    except IngestError as exc:
        print(f"ERROR: {exc}", file=sys.stderr)
        return 1

    items = compute(rows, cfg)
    summary = class_summary(items)
    kpis = kpis_for(items)
    recs = recommendations(items, summary, cfg)

    meta.update(
        {
            "source_file": src.name,
            "generated_at": datetime.now(timezone.utc).strftime("%Y-%m-%d %H:%M UTC"),
            "currency_symbol": cfg["currency_symbol"],
            "settings": {k: cfg[k] for k in ("working_days_per_year", "abc_thresholds", "default_safety_days",
                                             "watch_buffer_pct", "overstock_days")},
            "status_order": STATUS_ORDER,
        }
    )

    out_dir.mkdir(parents=True, exist_ok=True)
    payload = {"meta": meta, "kpis": kpis, "abc_summary": summary, "recommendations": recs,
               "issues": issues, "items": rounded_for_json(items)}
    (out_dir / "inventory.json").write_text(json.dumps(payload, ensure_ascii=False, indent=1), encoding="utf-8")
    write_workbook(out_dir / "Inventory_Analysis.xlsx", items, summary, kpis, recs, issues, meta, cfg)

    levels = {lvl: sum(1 for i in issues if i["level"] == lvl) for lvl in ("warning", "info")}
    print(f"Processed {len(items)} SKUs from {src.name} (sheet '{meta['sheet']}')")
    print(f"  A/B/C: {kpis['a_skus']}/{kpis['b_skus']}/{kpis['c_skus']}  |  reorder now: {kpis['reorder_skus']}"
          f"  |  watch: {kpis['watch_skus']}  |  overstock: {kpis['overstock_skus']}")
    print(f"  data issues: {levels['warning']} warning(s), {levels['info']} info")
    for issue in issues:
        if issue["level"] == "warning":
            print(f"  WARNING: {issue['message']}")
    print(f"  wrote {out_dir / 'inventory.json'}")
    print(f"  wrote {out_dir / 'Inventory_Analysis.xlsx'}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
