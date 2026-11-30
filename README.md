# Inventory Optimization & ABC Analysis Dashboard

An automated inventory analytics project. Drop a raw Excel file in, and a Python pipeline cleans it, runs the
ABC analysis and inventory calculations (EOQ, safety stock, reorder point, inventory status), builds a processed
Excel workbook and publishes an interactive web dashboard on GitHub Pages.

**Live dashboard:** https://abeey04.github.io/inventory-abc-dashboard/

```
data/raw/inventory_raw.xlsx  ──►  pipeline/process.py  ──►  site/data/inventory.json  ──►  GitHub Pages dashboard
        (you edit this)            (GitHub Actions)          site/data/Inventory_Analysis.xlsx  (download link)
```

## The business problem

- Some products are very expensive and need close monitoring.
- Some are cheap but sold in huge quantities.
- Some sit in the warehouse for months, while others keep going out of stock.
- The money available for inventory is limited.

The dashboard answers: how many SKUs, total inventory value, how many A/B/C items, what to reorder now and how
much cash that needs, average inventory days, and where cash is tied up in excess stock.

## Updating the data (the automated part)

1. Edit or replace `data/raw/inventory_raw.xlsx`. You can do this straight on github.com: open the
   `data/raw` folder, click **Add file → Upload files**, upload the new file with the same name and commit.
2. The **Process data & deploy dashboard** GitHub Action runs automatically. It recalculates everything and
   redeploys the site, usually within a minute or two.
3. If the file has a problem (for example a required column is missing), the Action fails and the live
   dashboard keeps showing the last good data. Row-level problems (bad numbers, duplicate SKUs, odd SKU codes)
   don't stop the run. They are listed in the dashboard's **Data quality checks** panel.

### Raw file format

The first sheet needs one header row. Columns are matched by name, so their order doesn't matter, and units in
brackets or "Modeled"/"Published" prefixes are ignored.

| Field | Required | Accepted headers (examples) |
|---|---|---|
| SKU | yes | `SKU`, `SKU Code`, `Item Code` |
| Product name | yes | `Product Name`, `Item Name` |
| Category | yes | `Category` |
| Unit cost | yes | `Unit Cost (₹)` |
| Annual demand | yes | `Annual Demand (units)` |
| Lead time | yes | `Lead Time (days)` |
| Current stock | yes | `Current Stock`, `Current Inventory` |
| Ordering cost | yes | `Ordering Cost (₹/order)` |
| Holding cost % | yes | `Holding Cost %` (0.25 or 25 both work) |
| Safety days | no | `Safety Days` (defaults to `default_safety_days`) |
| Supplier, MRP | no | `Supplier`, `MRP` |

Any other columns, including pre-calculated ones, are ignored. All metrics are recalculated.

## Calculations

| Metric | Formula |
|---|---|
| Daily demand | Annual demand ÷ working days (300) |
| Annual consumption value | Annual demand × unit cost |
| ABC class | Sort by consumption value; A = cumulative ≤ 80%, B ≤ 95%, C = rest |
| Holding cost per unit (H) | Unit cost × holding cost % |
| EOQ | √(2 × D × S ÷ H), where D = annual demand and S = ordering cost |
| Safety stock | Daily demand × safety days |
| Reorder point (ROP) | Daily demand × lead time + safety stock |
| Max stock level | Safety stock + EOQ |
| Days of cover | Current stock ÷ daily demand |
| Inventory turnover | Annual demand ÷ current stock |
| Status | **Reorder now** if stock ≤ ROP, **Watch** if ≤ ROP + 25%, **Overstock** if > 90 days of cover, else **Healthy** |
| Suggested order qty | ROP + EOQ − current stock (for "Reorder now" items) |

The thresholds live in [`config.json`](config.json): working days, ABC cut-offs, default safety days, watch
buffer and overstock days.

## Outputs

- **Web dashboard** (`site/`) with KPI tiles, five charts (ABC classification, inventory value by class, top 10
  SKUs, reorder alert, inventory value vs demand), slicers (category, class, status, search), a sortable product
  table, auto-generated recommendations and data-quality checks. Supports light and dark mode.
- **Processed workbook** `Inventory_Analysis.xlsx` with the sheets Raw Data, Calculations, ABC Analysis, Dashboard
  (with charts), Recommendations and Data Quality. Download it from the dashboard header or from the Action run's
  artifacts.

## Run locally

```powershell
pip install -r requirements.txt
python pipeline/process.py
python -m http.server 8000 -d site
```

Then open http://localhost:8000. To try a different file without replacing the default one, run
`python pipeline/process.py --input path\to\file.xlsx`.

## Notes on the original spreadsheet

The pipeline recalculates everything instead of trusting the raw file's calculated columns, because the original
sheet had a few errors:

- From the *Annual Consumption Value* column onwards, the data sits one column to the right of its header (there's
  an empty column and an extra `Column1` header).
- *Holding Cost/Unit* was calculated as unit cost × **safety days** instead of unit cost × **holding cost %**, so
  every EOQ value in the sheet was too small.
- *Safety Stock* was 0 for every SKU, so the reorder points were too low and fewer items showed as needing a
  reorder.
- Two SKU codes were stored as numbers, and `11057AT76122` has an extra character (probably a typo for
  `1057AT76122`). These are flagged in the data-quality panel.

## Project structure

```
config.json                  settings (thresholds, input file)
data/raw/inventory_raw.xlsx  raw input - replace this to update the dashboard
pipeline/ingest.py           read + validate the Excel file (header matching, cleaning)
pipeline/metrics.py          ABC analysis, EOQ, safety stock, ROP, status, recommendations
pipeline/excel_report.py     processed Excel workbook
pipeline/process.py          runs the steps above and writes site/data/
site/                        static dashboard (HTML/CSS/JS + Chart.js)
.github/workflows/           GitHub Action: process data and deploy to Pages
```

*Unit costs, demand, stock, lead times and order costs in the sample data are modeled for analysis. Product names
and MRPs are as published. This project is not affiliated with any manufacturer.*
