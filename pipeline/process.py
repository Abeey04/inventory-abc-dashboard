"""Inventory Optimization & ABC Analysis - data pipeline.

    python pipeline/process.py            # normal run (what GitHub Actions does)
    python pipeline/process.py --import   # force a rebuild of the workbook from the raw file

The Excel workbook data/Inventory_Analysis.xlsx is the master. Its formulas do all the
calculations, and the website shows their results:

1. Import (only when data/raw/inventory_raw.xlsx has changed since the last import, or the
   workbook doesn't exist): read + validate the raw file and write a fresh formula workbook.
   Otherwise the workbook is used exactly as committed, including edits made in Excel.
2. Recalculate every formula with LibreOffice (when installed) and check the results. Without
   LibreOffice, the results Excel saved in the workbook are used.
3. Export the formula results to site/data/inventory.json and copy the workbook next to it.

Exit code 1 means the data could not be used (the GitHub Action then stops and the live
dashboard keeps showing the last good data).
"""
from __future__ import annotations

import argparse
import hashlib
import json
import shutil
import subprocess
import sys
import tempfile
from datetime import datetime, timezone
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))

import openpyxl  # noqa: E402
from excel_report import write_workbook  # noqa: E402
from ingest import IngestError, read_raw  # noqa: E402
from metrics import compute  # noqa: E402
from recalc import compare, find_soffice, recalculate_copy  # noqa: E402
from workbook_data import WorkbookError, extract  # noqa: E402

ROOT = Path(__file__).resolve().parent.parent


def sha256(path: Path) -> str:
    return hashlib.sha256(path.read_bytes()).hexdigest()


def now() -> str:
    return datetime.now(timezone.utc).strftime("%Y-%m-%d %H:%M UTC")


def import_raw(raw: Path, book: Path, stamp: Path, cfg: dict) -> int:
    rows, issues, meta = read_raw(raw, cfg["default_safety_days"])
    meta.update({"source_file": raw.name, "generated_at": now()})
    items = compute(rows, cfg)
    write_workbook(book, items, issues, meta, cfg)
    stamp.write_text(json.dumps({"raw_file": raw.name, "sha256": sha256(raw), "imported_at": meta["generated_at"],
                                 "skus": len(items)}, indent=1) + "\n", encoding="utf-8")
    warnings = [i for i in issues if i["level"] == "warning"]
    print(f"Imported {len(items)} SKUs from {raw.name} into {book.name} ({len(warnings)} warning(s))")
    for w in warnings:
        print(f"  WARNING: {w['message']}")
    return len(items)


def main() -> int:
    parser = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    parser.add_argument("--import", dest="force_import", action="store_true",
                        help="rebuild the workbook from the raw file even if the raw file has not changed")
    parser.add_argument("--no-recalc", action="store_true", help="skip LibreOffice; use the results saved in the workbook")
    parser.add_argument("--config", default=str(ROOT / "config.json"))
    args = parser.parse_args()

    cfg = json.loads(Path(args.config).read_text(encoding="utf-8"))
    raw = ROOT / cfg["input_file"]
    book = ROOT / cfg["workbook_file"]
    stamp = raw.parent / "last_import.json"
    out_dir = ROOT / cfg["output_dir"]

    # 1. Import the raw file if it changed --------------------------------------------
    last = json.loads(stamp.read_text(encoding="utf-8")) if stamp.exists() else {}
    raw_changed = raw.exists() and last.get("sha256") != sha256(raw)
    imported = args.force_import or not book.exists() or raw_changed
    if imported:
        reason = "forced" if args.force_import else "workbook missing" if not book.exists() else "raw file changed"
        print(f"Importing raw data ({reason})")
        try:
            import_raw(raw, book, stamp, cfg)
        except IngestError as exc:
            print(f"ERROR: {exc}", file=sys.stderr)
            return 1
        last = json.loads(stamp.read_text(encoding="utf-8"))
    else:
        print(f"Raw file unchanged since its import on {last.get('imported_at')} - using {book.name} as it is "
              "(including any edits made in Excel)")

    # 2 + 3. Recalculate the formulas and export their results --------------------------
    soffice = None if args.no_recalc else find_soffice()
    with tempfile.TemporaryDirectory(prefix="inventory-") as tmp:
        if soffice:
            try:
                values_path = recalculate_copy(book, Path(tmp), soffice)
            except (RuntimeError, subprocess.SubprocessError, OSError) as exc:
                print(f"ERROR: LibreOffice could not recalculate the workbook: {exc}", file=sys.stderr)
                return 1
            checked, errors, mismatches = compare(book, values_path)
            if errors:
                print(f"ERROR: {len(errors)} formula(s) in {book.name} give an Excel error:", file=sys.stderr)
                for line in errors[:30]:
                    print("  " + line, file=sys.stderr)
                return 1
            if mismatches and imported:
                # Freshly written workbook: saved results come from metrics.compute and must match.
                print(f"ERROR: {len(mismatches)} formula(s) disagree with the pipeline's results:", file=sys.stderr)
                for line in mismatches[:30]:
                    print("  " + line, file=sys.stderr)
                return 1
            if mismatches:
                print(f"NOTE: {len(mismatches)} result(s) saved in {book.name} were out of date; "
                      "the website uses the freshly recalculated values.")
            calculated_by = f"LibreOffice recalculation of all {checked} formulas"
            print(f"Recalculated {checked} formulas with LibreOffice: no errors")
        else:
            values_path = book
            calculated_by = "results saved in the workbook (LibreOffice not available)"
            print("LibreOffice not found - using the results saved in the workbook")

        values = openpyxl.load_workbook(values_path, data_only=True)
        try:
            data = extract(values, cfg)
        except WorkbookError as exc:
            print(f"ERROR: {exc}", file=sys.stderr)
            return 1
        if any(v is None for v in data["kpis"].values()):
            print("ERROR: the workbook has no saved results. Open it in Excel and save it, or install LibreOffice.",
                  file=sys.stderr)
            return 1

    out_dir.mkdir(parents=True, exist_ok=True)
    payload = {
        "meta": {
            "source_file": book.name,
            "raw_file": last.get("raw_file"),
            "raw_imported_at": last.get("imported_at"),
            "generated_at": now(),
            "calculated_by": calculated_by,
            "currency_symbol": cfg["currency_symbol"],
            "settings": data.pop("settings"),
            "status_order": data.pop("status_order"),
        },
        **data,
    }
    (out_dir / "inventory.json").write_text(json.dumps(payload, ensure_ascii=False, indent=1), encoding="utf-8")
    shutil.copyfile(book, out_dir / book.name)

    k = payload["kpis"]
    print(f"Exported {k['total_skus']} SKUs from {book.name} formulas -> {out_dir / 'inventory.json'}")
    print(f"  A/B/C: {k['a_skus']}/{k['b_skus']}/{k['c_skus']}  |  reorder now: {k['reorder_skus']}  |  "
          f"watch: {k['watch_skus']}  |  overstock: {k['overstock_skus']}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
