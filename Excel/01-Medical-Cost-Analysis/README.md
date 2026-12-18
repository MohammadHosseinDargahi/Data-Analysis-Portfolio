<div dir="ltr">

# 01. Medical Cost Analysis — Insurance Charges by Region, BMI & Smoking

<p align="center">
  <img src="https://img.shields.io/badge/Excel-2019%20%7C%20365-217346?logo=microsoftexcel&logoColor=white" alt="Excel 2019 | 365">
  <img src="https://img.shields.io/badge/PivotTables-4%20live-6C5B7B" alt="4 live PivotTables">
  <img src="https://img.shields.io/badge/Dashboard-KPIs%20%2B%20Segment%20Explorer-6C5B7B" alt="Dashboard with KPIs and Segment Explorer">
  <img src="https://img.shields.io/badge/Records-1338-blue" alt="1338 records">
  <img src="https://img.shields.io/badge/Tests-51%20passed-brightgreen" alt="51 tests passed">
  <img src="https://img.shields.io/badge/Python-3.11%2B-3776AB?logo=python&logoColor=white" alt="Python 3.11+">
  <img src="https://img.shields.io/badge/License-MIT-blue" alt="MIT License">
</p>

<p align="center">
  <img src="screenshots/dashboard.png" alt="Dashboard with KPI cards, headline answers, an interactive Segment Explorer, key findings and three live charts" width="100%">
</p>

<p align="center"><strong>English</strong> · <a href="README.fa.md">نسخهٔ فارسی</a></p>

A live Excel analysis of **1,338 insured individuals** — age, sex, BMI,
children, smoker status, region and annual insurance charges. Three
formula columns group every person (North/South, East/West, BMI band);
eight live formula tables and **four real PivotTables** then summarise
the same `MedicalData` table two independent ways, a smoker × BMI matrix
pinpoints where the charges concentrate, and a macro-free Dashboard —
KPI cards, headline answers, an interactive Segment Explorer and three
native charts — presents the story. The workbook was built and polished
**inside Microsoft Excel itself** (COM automation) so the PivotTables
survive intact, refreshed and error-checked in Excel afterwards, and is
guarded by a **93-check validator** plus **51 automated tests** that
recompute every headline figure from the raw inputs in Python.

### Why this project stands out

| | What it gives you |
|---|---|
| 🔎 **Two engines, one truth** | The `Analysis` formula tables and the four PivotTables aggregate the same data independently — and must agree: nine live reconciliation checks on the Analysis sheet, plus a Python validator that recomputes every figure from columns A:G. |
| 🧬 **Hardened derivation logic** | North/South and East/West use explicit branches with a `Check` flag for unknown regions (no silent catch-all), and the BMI band is a plain nested `IF` — the original `_xlfn.IFS` array formula was replaced for compatibility and clarity. Dropdown lists on Sex/Smoker/Region keep future edits clean. |
| 🎛️ **A macro-free Segment Explorer** | Pick a dimension (Region, North–South, East–West, BMI Group, Smoker, Sex, Children) and a group; the Group list itself follows the dimension via `INDIRECT` over `dim_*` named ranges, and results are `INDEX`/`MATCH` lookups into per-dimension COUNTIF/SUMIF/AVERAGEIF blocks on the hidden Calc sheet. |
| 📊 **An honest dashboard** | Six KPI cards, three headline-answer cards (including the two smoking benchmarks), key findings and three clustered-column charts whose value axes start at 0 — all live formulas over `MedicalData`. |
| 🧪 **Verified end-to-end** | `scripts/build_workbook.ps1` rebuilds the workbook through Excel COM (openpyxl would break the PivotTable layout on refresh — verified), `verify_with_excel.ps1` Refresh-Alls, switches the Explorer through four segments and error-scans the result, and pytest guards the shipped file. |

---

## Contents

- [A closer look](#a-closer-look)
- [Quick start](#quick-start)
- [Workbook at a glance](#workbook-at-a-glance)
- [Core questions and answers](#core-questions-and-answers)
- [How the formulas work](#how-the-formulas-work)
- [Segment Explorer](#segment-explorer)
- [Data quality and known limitations](#data-quality-and-known-limitations)
- [Rebuild, validate and test](#rebuild-validate-and-test)
- [Project layout](#project-layout)
- [Disclaimer](#disclaimer)
- [License](#license)

## 📸 A closer look

### Dashboard — KPIs, headline answers, Segment Explorer, findings, charts

![Dashboard with six KPI cards, three headline-answer cards, the Segment Explorer set to BMI Group / Over 30, key findings and three clustered charts](screenshots/dashboard.png)

The shipped defaults (Dimension = BMI Group, Group = Over 30) already tell
the central story: 705 people (52.7%) sit in the highest BMI band, and the
smokers among them average $41,692.81.

### Analysis — eight live formula tables plus reconciliation checks

![Analysis sheet with live tables by region, North/South, East/West, BMI group, smoker status, the smoker x BMI matrix with the obese-smoker cell highlighted, sex and children](screenshots/analysis.png)

Every figure is a `COUNTIF` / `SUMIF` / `AVERAGEIF`(S) formula over
`MedicalData` — edit the inputs and the tables follow. The smoker × BMI
matrix (section 6) highlights the costliest cell in the dataset.

![Reconciliation checks section: records, region / North-South / East-West / BMI / smoker / matrix sums, blank inputs and unknown region labels - all PASS](screenshots/analysis-continued.png)

### Pivot Tables — the same answers, aggregated a second way

![Four PivotTables by North/South, East/West, BMI group and smoker status x BMI group with formatted totals and averages](screenshots/pivots.png)

Real PivotTables over `MedicalData` (refresh with **Data ▸ Refresh All**).
Their value-field number formats are set on the data fields themselves, so
currency formatting survives refreshes.

### Data — the MedicalData table with derived columns and highlights

![MedicalData table with blue input columns, derived North South / East West / BMI Group columns, BMI over 30 highlighted in red and smokers highlighted in amber](screenshots/data.png)

Columns A:G are the only inputs to edit. H:J are formulas; BMI ≥ 30 and
`Smoker = yes` are highlighted by conditional formatting.

### Guide — definitions, refresh rules and limitations inside the workbook

![Guide sheet with sheet map, region and BMI definitions, update steps, formula logic, data-quality notes and disclaimer](screenshots/guide.png)

---

## 🚀 Quick start

**Excel only:** open [`Medical_Cost_Analysis.xlsx`](Medical_Cost_Analysis.xlsx)
in Microsoft Excel 2019 / 365. The workbook opens on the `Dashboard` —
read the KPIs and findings, try the Segment Explorer dropdowns, then
follow the sheet tabs. To change data, edit only columns A:G on the
`Data` sheet (the `MedicalData` table); H:J, the Analysis tables, the
Dashboard and the charts update automatically. After editing, run
**Data ▸ Refresh All** for the four PivotTables and confirm every check
on the `Analysis` sheet reads `PASS` (see the `Guide` sheet).

**Python (validate and test):** see [Rebuild, validate and test](#rebuild-validate-and-test)
below — validation is read-only and never modifies the workbook.

---

## Workbook at a glance

| Sheet | Contents |
|---|---|
| `Dashboard` | KPI cards, headline-answer cards, Segment Explorer (dimension + group dropdowns), key findings, three live charts |
| `Guide` | Definitions (region mapping, BMI bands), sheet map, refresh rules, formula logic, limitations, disclaimer |
| `Data` | Table `MedicalData` (A1:J1339): inputs A:G, derived H:J; dropdown lists, conditional formatting, print titles |
| `Analysis` | Eight live formula tables + smoker × BMI matrix + 9 reconciliation checks |
| `Pivot Tables` | Four live PivotTables (North/South, East/West, BMI group, smoker × BMI) |
| `Calc` (hidden) | One COUNTIF/SUMIF/AVERAGEIF block per grouping dimension; powers the Segment Explorer |

Key figures from the shipped data:

- **1,338 records** · total charges **$17,755,825** · average charge **$13,270.42** · average BMI **30.66**
- Smokers: **274 people (20.5%)** but **49.5%** of all charges
- Smokers with BMI over 30: **144 people (10.8%)**, averaging **$41,692.81** — roughly a third of all charges
- Southeast is the most expensive region (average $14,735.41; average BMI 33.36; 25.0% smokers)

> Freeze panes (Dashboard `A4`, Guide `A3`, Analysis `A4`, Pivot Tables
> `A3`, Data `A2`), fitted column widths, currency/percent/BMI number
> formats and fit-to-page print setup are applied throughout. The
> Dashboard and Pivot Tables print on a single page each; Analysis and
> Guide paginate tall.

## Core questions and answers

The five analyses this workbook was built to answer — each figure is a
live formula (Analysis sheet), cross-checked by a PivotTable:

| # | Question | Answer |
|---|---|---|
| 1 | North vs South — records, total charges, average BMI | **North:** 649 · $8,379,381 · BMI 29.19 · avg $12,911.22&nbsp;&nbsp;**South:** 689 · $9,376,444 · BMI 32.05 · avg $13,608.77 |
| 2 | East vs West — records, total charges, average BMI | **East:** 688 · $9,707,358 · BMI 31.39 · avg $14,109.53&nbsp;&nbsp;**West:** 650 · $8,048,467 · BMI 29.90 · avg $12,382.26 |
| 3 | BMI bands — records and average charges | **Under 20:** 41 · $8,838.56&nbsp;&nbsp;**20 to 30:** 592 · $10,849.65&nbsp;&nbsp;**Over 30:** 705 · $15,560.93 |
| 4 | Average charges for non-smokers | **$8,434.27** (n = 1,064) — vs $32,050.23 for smokers (3.8×) |
| 5 | Average charges for smokers with BMI over 30 | **$41,692.81** (n = 144) — 4.7× non-smokers in the same BMI band ($8,853.28) |

## How the formulas work

| Piece | Logic |
|---|---|
| Data H — North South Group | `=IF(OR(Region="southwest", Region="southeast"), "South", IF(OR(Region="northwest", Region="northeast"), "North", "Check"))` |
| Data I — East West Group | Mirror image for `southeast`/`northeast` = East, `southwest`/`northwest` = West, otherwise `Check` |
| Data J — BMI Group | `=IF(BMI<20, "Under 20", IF(BMI<=30, "20 to 30", "Over 30"))` — BMI exactly 30 (2 records) counts as *20 to 30* |
| Analysis tables | `COUNTIF` (records + share), `SUMIF` (total charges), `AVERAGEIF` (average charges/BMI), `COUNTIFS`/`AVERAGEIFS` (smoker × BMI matrix), `COUNTIF(…,"yes")` (smoker %) |
| Dashboard KPIs | `COUNTA` / `SUM` / `AVERAGE` / `COUNTIF` / `AVERAGEIFS` directly over `MedicalData` columns |
| Segment Explorer | Group list: `=INDIRECT("dim_"&key)` over named ranges on Calc; results: `INDEX`/`MATCH` into the Calc blocks, switched by the dimension key cell |
| Reconciliation checks | Count sums vs `COUNTA(MedicalData[Age])`, `COUNTBLANK` over A:G, `COUNTIF(…,"Check")` — each reads PASS/FAIL live |

## Segment Explorer

Two dropdowns on the Dashboard (`Dimension`, then `Group`) explore any
segment without macros:

- Dimensions: **Region** (4) · **North–South** (2) · **East–West** (2) ·
  **BMI Group** (3) · **Smoker** (2) · **Sex** (2) · **Children** (0–5)
- The Group list is data validation `=INDIRECT("dim_"&$N$16)`: changing
  the dimension swaps the list (named ranges `dim_Region`,
  `dim_NorthSouth`, `dim_EastWest`, `dim_BMIGroup`, `dim_Smoker`,
  `dim_Sex`, `dim_Children` → label columns on the hidden Calc sheet).
- Results (records, share, total charges, average charges, average BMI,
  smoker %) are `INDEX`/`MATCH` formulas branching on a helper key cell —
  e.g. Region = southeast returns 364 records, $14,735.41 average charges,
  33.36 average BMI, 25.0% smokers. `verify_with_excel.ps1` exercises
  four combinations (BMI/Over 30 → Region/southeast → Smoker/yes →
  Children/2) on every run.

## Data quality and known limitations

Checked by the validator and the test suite, and documented on the
Guide sheet:

- **One exact duplicate record** is kept faithful to the source data
  (19, male, BMI 30.59, 0 children, non-smoker, northwest, $1,639.56,
  twice). Removing or keeping it changes no headline figure at the
  shown precision.
- **Averages are means and are skewed by very high charges** (maximum
  $63,770.43; overall median $9,382.03 vs mean $13,270.42). North vs
  South *reverses* at the median (North $9,644.25 > South $8,978.19):
  the South's higher mean is driven by high-charge smokers. Read means
  together with counts and shares.
- **Small cells are unstable:** smokers with BMI under 20 (n = 9) and
  the 4-/5-children groups (n = 25, n = 18). The workbook keeps them
  visible and flags them rather than hiding them.
- **BMI boundary:** exactly 30 counts as *20 to 30* (2 records); no
  record has BMI exactly 20.
- Comparisons are descriptive only — no causal modelling or significance
  testing is performed.

## Rebuild, validate and test

Requirements: Python 3.11+ with `openpyxl` and `pytest`
(`pip install -r requirements.txt`). Microsoft Excel 2019 / 365 or newer
and Windows are required to *build* the workbook (COM automation) and to
regenerate screenshots; validation and tests are read-only Python.

```powershell
# 1. Rebuild the workbook from data\medical_cost_source.xlsx via Excel COM
#    (renames sheets, hardens H:J, builds Analysis/Calc/Dashboard/Guide,
#     formats the PivotTables, adds charts + print setup, saves)
powershell -ExecutionPolicy Bypass -File scripts\build_workbook.ps1

# 2. Verify in real Excel: Refresh All, KPI + Explorer assertions,
#    Analysis checks, error scan; saves cached values, scrubs local
#    paths, and applies fit-to-page + clustered-chart package fixes
powershell -ExecutionPolicy Bypass -File scripts\verify_with_excel.ps1
```

```bash
# 3. Standalone validation (93 checks: structure, formulas,
#    independent recomputation of every table/KPI/PivotTable)
python scripts/validate_workbook.py

# 4. Automated tests (51 tests)
python -m pytest tests/ -q
```

```powershell
# 5. Regenerate the high-resolution PNG screenshots above
#    (Excel PDF export at 300 DPI; requires PyMuPDF + Pillow)
pip install PyMuPDF Pillow
powershell -ExecutionPolicy Bypass -File scripts\make_screenshots.ps1
```

> **Why build through Excel COM instead of openpyxl?** The source
> workbook carries four real PivotTables. Rebuilding it with openpyxl
> preserves the pivot parts on disk but **breaks their layout on
> refresh** (verified against this file: values shift after
> Refresh All). Polishing inside Excel — the same approach as
> 06-Customer-Data-Cleaning's Power Query preservation — keeps every
> PivotTable intact. A few settings that PowerShell COM cannot set
> reliably (fit-to-page flags, chart grouping, axis minimum) are applied
> afterwards at package level by `scripts/fix_print_setup.py`, which
> `verify_with_excel.ps1` runs automatically.

## Project layout

```
Medical_Cost_Analysis.xlsx         finished workbook (Excel-verified, pivots intact)
data/
  medical_cost_source.xlsx         pristine source snapshot (builder input)
scripts/
  build_workbook.ps1               COM builder: source -> finished workbook
  verify_with_excel.ps1            Refresh All + KPI/Explorer assertions + save/scrub/fix
  validate_workbook.py             read-only validation CLI (exit 0 = all PASS)
  fix_print_setup.py               package-level fit-to-page + chart-grouping fixes
  scrub_paths.py                   strip local paths/user names from the package
  make_screenshots.ps1             capture README screenshots via Excel PDF export
  render_screenshots.py            render the exported PDFs to PNG (300 DPI)
tests/
  test_workbook.py                 pytest suite (51 tests)
screenshots/                       PNG captures of the finished workbook
  dashboard.png  analysis.png  analysis-continued.png
  pivots.png  data.png  guide.png
```

## Disclaimer

All figures describe the shipped 1,338-record sample only. The charges
in this public sample dataset are simulated values created for analysis
practice; regional, BMI and smoking comparisons are descriptive. Do
not use this workbook for insurance pricing, underwriting, healthcare
or financial decisions.

## License

MIT — see [LICENSE](LICENSE).

</div>
