---
name: csv-to-dashboard
description: Turn any CSV or Excel file (sales, orders, leads, expenses, survey results, website or ad exports, inventory) into a single interactive HTML dashboard that opens offline in any browser - KPI tiles, a trend chart by day/week/month, top-10 breakdowns, live filters, click-to-filter bars, a searchable sortable table and a filtered-CSV download - plus a short written summary of what the data shows. Use when the user shares a spreadsheet and wants a dashboard, charts, a report, a quick analysis, or something to send to a client or boss; no Power BI, Tableau or internet needed.
---

# CSV / Excel -> interactive dashboard

Script: `scripts/dashboard.py` (Python 3.8+, standard library; `openpyxl` for .xlsx). The output is
one `.html` file with the data inside it - it works offline, by email, or on any static host. Because
the data is embedded, warn the user before they share it if it contains personal or confidential data.

## 1. Profile the data

```
python scripts/dashboard.py profile data.csv [--sheet "Sheet1"]
```
Shows every column's detected type (date with its format, number, id, category, text), blanks, ranges
and a suggested setup. Check with the user, especially:
- **Dates**: `03/04/2026` - is it 3 April or March 4? The script picks the first format that fits all
  rows; confirm with the user when every day is 12 or less.
- **What one row is** (an order, a line item, a day) - it decides whether to sum or average.
- Columns that look numeric but are labels (ZIP codes, phone numbers, years) - leave them out of metrics.

## 2. Build

```
python scripts/dashboard.py build data.csv --out dashboard.html --title "Sales 2026" \
    --date "Order Date" --metrics Revenue,Units --dims Region,Product,Channel \
    --agg sum --currency "$" [--money Revenue] [--grain month]
```
- `--metrics` - up to ~4 numeric columns (switchable in the dashboard). No metrics = counts rows.
- `--agg` - `sum` for amounts, `avg` for scores/ratings/prices, `count` for "how many".
- `--dims` - 2-4 category columns with a few to ~30 values (region, product, status, source).
- `--currency` is shown only on money metrics (auto-detected by name, or list them with `--money`).
- Trend grain is picked from the date span (day / week / month); override with `--grain`.

Open the file and check it yourself (or take a screenshot): the numbers in the KPI tiles should match a
quick sum of the source. Note a partial last period (e.g. a month that has just started) when you
describe the trend - it will look like a drop.

## 3. Write the summary

Add 4-6 plain bullets the user can paste into an email or report - only what the numbers show:
- the headline total and the change over the period (first vs last full period),
- the biggest and smallest segments and their share,
- anything unusual (a spike, a drop, a segment growing fast, many blanks),
- one or two questions worth checking next.
Don't claim causes the data can't show ("sales fell *because of*..."). Give the numbers you used.

## 4. Deliver

The `.html` file (double-click to open; filters, click-to-filter bars, search, sort and "Download filtered
CSV" all work offline), plus the summary. For very large files (100k+ rows) suggest aggregating first
(e.g. one row per day per product) to keep the file small.
