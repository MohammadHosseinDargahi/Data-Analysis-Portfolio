<div dir="ltr">

# 04. Northwind Sales Analytics

<p align="center">
  <img src="https://img.shields.io/badge/Excel-365%20%7C%202021-217346?logo=microsoftexcel&logoColor=white" alt="Excel 365 | 2021">
  <img src="https://img.shields.io/badge/XLOOKUP-8697%20formulas-blue" alt="8,697 XLOOKUP formulas">
  <img src="https://img.shields.io/badge/PivotTables-7%20%2B%207%20PivotCharts-6C5B7B" alt="7 PivotTables + 7 PivotCharts">
  <img src="https://img.shields.io/badge/Dashboard-4%20KPIs%20%2B%205%20charts-6C5B7B" alt="4 KPIs + 5 charts">
  <img src="https://img.shields.io/badge/Tests-47%20passed-brightgreen" alt="47 tests passed">
  <img src="https://img.shields.io/badge/Font-Vazirmatn%20%7C%20Tahoma-6C5B7B" alt="Vazirmatn | Tahoma">
  <img src="https://img.shields.io/badge/License-MIT-blue" alt="MIT License">
</p>

<p align="center">
  <img src="screenshots/dashboard.png" alt="Northwind sales dashboard with four KPI cards, a category filter and five live charts" width="100%">
</p>

<p align="center"><strong>English</strong> · <a href="README.fa.md">نسخهٔ فارسی</a></p>

A live Excel sales-performance workbook built on the classic Northwind
sample database — and verified end-to-end in **Microsoft Excel**. A
row-level `XLOOKUP` model enriches 2,155 order lines with customer,
date, product and category; seven `PivotTable` analyses turn them into
seasonal and monthly trends, rankings and category matrices; and a KPI
dashboard reacts instantly to a category filter. The presentation layer
uses the Persian font **Vazirmatn** (Tahoma fallback) and Persian number
formats (`[$-fa-IR,16]`), every sheet has correct freeze panes, and
helper columns/sheets are hidden so the visible workbook stays clean.
A Persian guide sheet (`راهنما`) documents the model, the refresh
workflow, and the data disclaimer.

### Why this project stands out

| | What it gives you |
|---|---|
| 🔎 **A live, relational model** | 8,697 `XLOOKUP` formulas join Orders, Products and Categories onto 2,155 order lines by key — change a price or discount and every report follows. |
| 📊 **Seven analyses, zero manual aggregation** | Seasonal and monthly trends, product/category/customer rankings, and category-by-season/month matrices — each a PivotTable + PivotChart with a written takeaway. |
| 🎛️ **An interactive KPI dashboard** | Pick a category and all four KPI cards (net sales, distinct orders, distinct customers, average order value) recalculate instantly; five live charts show the full picture. |
| 🇮🇷 **Presentation-grade Persian layer** | Vazirmatn typography, Persian number/date formats, correct freeze panes on all 16 sheets, and hidden helpers — the workbook looks like a product, not a worksheet dump. |
| 🔁 **Reproducible & verified** | A Python builder regenerates the workbook, a validator recomputes every total independently, **47 automated tests** guard the model, and the file was refreshed and error-scanned in real Excel. |

---

## Contents

- [A closer look](#a-closer-look)
- [Quick start](#quick-start)
- [Workbook at a glance](#workbook-at-a-glance)
- [Data model and formulas](#data-model-and-formulas)
- [The seven analyses](#the-seven-analyses)
- [Dashboard and KPI filter](#dashboard-and-kpi-filter)
- [Formatting: font, Persian numbers, freeze panes](#formatting-font-persian-numbers-freeze-panes)
- [Why transaction prices differ from reference prices](#why-transaction-prices-differ-from-reference-prices)
- [Data quality](#data-quality)
- [Rebuild, validate and test](#rebuild-validate-and-test)
- [Project layout](#project-layout)
- [Disclaimer](#disclaimer)
- [License](#license)

## 📸 A closer look

### Monthly trend — growth with a partial final month

![Monthly sales trend with pivot table](screenshots/monthly.png)

### Quarterly trend — 1998 Q1 stands out

![Quarterly sales trend with pivot table](screenshots/quarterly.png)

### Category ranking — Beverages and Dairy lead

![Categories ranked by net sales](screenshots/category-rank.png)

### Order details — the enriched fact table

![OrderDetails table with XLOOKUP columns, Persian dates and net sales per line](screenshots/order-details.png)

### Guide sheet — Persian documentation inside the workbook

![Persian guide sheet, part 1](screenshots/guide.png)

![Persian guide sheet, part 2 — quality controls, disclaimer and navigation](screenshots/guide-continued.png)

---

## 🚀 Quick start

**Excel only:** open [`Northwind_Sales_Analytics.xlsx`](Northwind_Sales_Analytics.xlsx)
in Microsoft Excel 365 / 2021. The workbook opens on the dashboard:
pick a category in the KPI box to filter the four KPI cards, browse the
seven report sheets, and read the `راهنما` (guide) sheet for the model
and refresh rules. After editing data, run **Data ▸ Refresh All**.

**Python (rebuild, validate, test):** see
[Rebuild, validate and test](#rebuild-validate-and-test) below.

---

## Workbook at a glance

| Sheet | Contents |
|---|---|
| `Dashboard` | KPI cards (net sales, distinct orders, distinct customers, average order value) with a category filter, plus five live charts |
| `راهنما` | Persian workbook guide: model, refresh rules, freeze-pane map, formatting notes, synthetic-data disclaimer |
| `Quarterly` | Seasonal (quarterly) sales trend |
| `Monthly` | Monthly sales trend |
| `Product Rank` | Products ranked by net sales (77) |
| `Category Rank` | Categories ranked by net sales (8) |
| `Customer Rank` | Customers ranked by purchase value (89) |
| `Category Quarter` | Category sales in each quarter (8 × 8 matrix) |
| `Category Month` | Monthly trend of each category (8 × 23 matrix) |
| `Category` | Table `Categories` (A1:C9) |
| `Product` | Table `Products` (A1:G78) with category lookup |
| `OrderDetails` | Table `OrderDetails` (A1:L2156) — the analytical fact table |
| `Orders` | Table `Orders` (A1:C831) |
| `Price Review` | Transaction price vs. reference price analysis |
| `Data Validation` | Control totals and live reconciliation (all must read `PASS`) |
| `Metrics` | Hidden helper sheet that powers the filtered KPIs |

Key figures (full period, 4 Jul 1996 – 6 May 1998):

- Net sales **1,265,793.04** (source currency units)
- **830** distinct orders · **89** distinct customers · average order value **1,525.05**
- Peak month: April 1998 (123,798.68) · Peak quarter: 1998 Q1 (298,491.55)
- Top product: Côte de Blaye (141,396.73) · Top category: Beverages (267,868.18)
- Top customer: QUICK (110,277.30); the top three customers account for 25.2% of sales

> The first and last months/quarters are partial (the data start on
> 4 Jul 1996 and end on 6 May 1998), so the drop at the right edge of the
> trend charts is a coverage artefact, not a performance signal.

## Data model and formulas

Four Excel Tables keep the relational structure intact:
`Categories` (8 rows) → `Products` (77 rows); `Orders` (830 rows) and
`OrderDetails` (2,155 rows) joined by `OrderID`/`ProductID`.

Row-level model in `OrderDetails`:

| Column | Formula | Meaning |
|---|---|---|
| F `Customer` | `=XLOOKUP(A2, Orders!$A$2:$A$831, Orders!$B$2:$B$831)` | Customer ID by OrderID |
| G `OrderDate` | `=XLOOKUP(A2, Orders!$A$2:$A$831, Orders!$C$2:$C$831)` | Order date by OrderID |
| H `Sales` | `=C2*D2*(1-E2)` | Net line sales: UnitPrice × Quantity × (1 − Discount) |
| I `CategoryName` | `=XLOOKUP(B2, Product!$A$2:$A$78, Product!$G$2:$G$78)` | Category name via Products |
| J `ProductName` | `=XLOOKUP(B2, Product!$A$2:$A$78, Product!$B$2:$B$78)` | Product name by ProductID |
| K `Month` | `=YEAR(G2)&"-"&RIGHT("0"&MONTH(G2),2)` | ISO year-month pivot key (hidden) |
| L `Quarter` | `=YEAR(G2)&" Q"&ROUNDUP(MONTH(G2)/3,0)` | Year-quarter pivot key (hidden) |

`Product!G` (`CategoryName`) is itself an `XLOOKUP` of `CategoryID` in
`Categories`. Column counts: 8,697 `XLOOKUP` formulas and 2,155 line-sales
formulas. Discounts are stored as fractions (0–0.25) and sales are summed
unrounded; rounding is display-only.

## The seven analyses

Each report sheet holds one PivotTable over `OrderDetails`, one
PivotChart, a headline takeaway, and a link back to the dashboard.

| # | Question | Sheet | Headline result |
|---|---|---|---|
| 1 | Seasonal sales trend | `Quarterly` | 1998 Q1 led with 298,491.55, up 64.3% from 1997 Q4 |
| 2 | Monthly sales trend | `Monthly` | April 1998 set the monthly high at 123,798.68 |
| 3 | Best-selling products | `Product Rank` | Côte de Blaye earned 141,396.73 — about 1.76× the runner-up |
| 4 | Best-selling categories | `Category Rank` | Beverages + Dairy Products = 39.7% of net sales |
| 5 | Customers with the largest purchases | `Customer Rank` | QUICK led at 110,277.30; top three = 25.2% |
| 6 | Category sales by season | `Category Quarter` | Beverages reached 89,606.12 in 1998 Q1 (30.0% of that quarter) |
| 7 | Category trend by month | `Category Month` | Dairy Products peaked at 34,679.90 in April 1998 |

Rank charts label every bar (no skipped category labels).

## Dashboard and KPI filter

KPI cards on `Dashboard`:

- **Net sales** — `=SUM(Metrics!B2:B2156)`
- **Distinct orders / customers** — counted once per order/customer by
  the hidden `Metrics` helper (first-occurrence flags)
- **Average order value** — net sales ÷ distinct orders

Pick a category in the `KPI CATEGORY` box (data-validated list) and all
four cards recalculate for that category. Example — `Beverages`:
sales 267,868.18 · 354 orders · 83 customers · average order 756.69.
Charts and written commentary always cover the full dataset. After any
data edit, run **Data ▸ Refresh All** with automatic calculation on.

## Formatting: font, Persian numbers, freeze panes

- **Font:** every sheet uses **Vazirmatn**; where it is not installed,
  Excel substitutes Tahoma automatically. The workbook theme fonts are
  also set to Vazirmatn, so PivotTables keep the font after Refresh All.
- **Number formats:** quantities, money, percents and dates use Persian
  formats (`[$-fa-IR,16]…`) for display only — stored values and formulas
  are untouched. Note that in a Persian locale the date format displays
  the stored Gregorian dates in the Jalali calendar (e.g. 1996-07-04 is
  shown as 1375/04/14) and digits follow the system digit setting.
  The `Month`/`Quarter` pivot keys deliberately stay ISO text
  (`1996-07`, `1998 Q1`) so grouping remains stable in any locale.
  On an English-locale Excel the format code is stored as the equivalent
  numeric locale (`[$-160429]`).
- **Freeze panes** are set on every sheet:

  | Sheets | Freeze | What stays visible |
  |---|---|---|
  | `Category`, `Product`, `Orders` | `A2` | header row |
  | `OrderDetails` | `C2` | header row + OrderID/ProductID keys |
  | Report sheets (`Quarterly` …) | `B7` | title, takeaway, pivot headers, row labels |
  | `Dashboard` | `A8` | title, category filter, KPI cards |
  | `راهنما`, `Price Review`, `Data Validation` | `A4` | title + navigation row |

- Hidden helpers: `OrderDetails` columns K–L and the `Metrics` sheet are
  hidden (formulas and pivots still use them). Unhide via right-click on
  column headers / sheet tabs when auditing.

## Why transaction prices differ from reference prices

`OrderDetails.UnitPrice` is the price recorded for the sale, while
`Product.UnitPrice` is a single current reference price per product.
Of the 2,155 lines, **658 (30.5%)** were transacted at a price different
from the reference price; the last mismatch is dated 4 Apr 1997.
Examples: product 11 (Queso Cabrales) sold at 14.00 in order 10248
(4 Jul 1996) versus its 21.00 reference price, and at 21.00 later.
Discount is a separate factor — e.g. order 10944 at the reference price
21.00 with a 25% discount gives an effective 15.75 per unit. Price-list
changes or negotiated terms can explain the gaps, but the data alone
cannot prove a cause. See the `Price Review` sheet.

## Data quality

- Primary keys unique: 8 categories, 77 products, 830 orders, and all
  2,155 OrderID+ProductID pairs.
- No orphan references: every OrderID, ProductID and CategoryID resolves.
- `Data Validation` reconciles all seven report totals against the sum
  of line sales (each must read `PASS`).
- The same totals are recomputed independently in Python by
  `scripts/validate_workbook.py` and the pytest suite.

## Rebuild, validate and test

Requirements: Python 3.11+ with `openpyxl` and `pytest`
(`pip install -r requirements.txt`). Microsoft Excel 365 / 2021 or newer
is required to open the workbook (for `XLOOKUP`), to recalculate it, and
for the PowerShell verification/screenshot scripts (Windows only).

```bash
# 1. Rebuild the workbook from the source snapshot in data/
python scripts/build_workbook.py

# 2. Validate structure, formulas, style and independently recomputed data
python scripts/validate_workbook.py

# 3. Automated tests (against the workbook in the project root,
#    or set WORKBOOK_PATH to point at another build)
python -m pytest -q
```

```powershell
# 4. Windows + Excel: Refresh All, error scan, interactive filter test, save
powershell -ExecutionPolicy Bypass -File scripts\verify_with_excel.ps1

# 5. Windows + Excel: regenerate the PNG screenshots used above
powershell -ExecutionPolicy Bypass -File scripts\make_screenshots.ps1
```

The build is deterministic: `build_workbook.py` applies the presentation
layer (fonts, Persian formats, freeze panes, hidden helpers, Persian
guide sheet, theme and pivot-cache formats) on top of the preserved
source structure in `data/northwind_source_snapshot.xlsx`. PivotTables,
PivotCharts and table/field names from the source are kept unchanged, so
Excel Refresh All works exactly as in the source model.

## Project layout

```
Northwind_Sales_Analytics.xlsx   finished workbook (Excel-verified)
data/
  northwind_source_snapshot.xlsx  preserved source structure for rebuilds
scripts/
  build_workbook.py               rebuild the presentation layer (openpyxl)
  validate_workbook.py            structural + data validation CLI
  verify_with_excel.ps1           Excel Refresh All / filter / error checks
  make_screenshots.ps1            capture README screenshots via Excel
  scrub_paths.py                  strip local paths Excel embeds on save
tests/                            pytest suite (structure, formulas, data, style)
screenshots/                      PNG captures of the finished workbook
.github/workflows/ci.yml          build + validate + test on Ubuntu
```

## Disclaimer

The data in this workbook are **synthetic sample data for demonstration
only**: names, prices, dates and amounts are fabricated for illustration
and do not describe a real business. Do not use them for operational or
commercial decisions. Northwind is a long-standing sample dataset
distributed for learning and demonstration purposes.

## License

MIT — see [LICENSE](LICENSE).

</div>
