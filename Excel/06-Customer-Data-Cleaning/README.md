<div dir="ltr">

# 06. Customer Data Cleaning — Excel Formulas vs Power Query

<p align="center">
  <img src="https://img.shields.io/badge/Excel-2019%20%7C%20365-217346?logo=microsoftexcel&logoColor=white" alt="Excel 2019 | 365">
  <img src="https://img.shields.io/badge/Power%20Query-tbl%5FPQ%5FCleaned-6C5B7B" alt="Power Query tbl_PQ_Cleaned">
  <img src="https://img.shields.io/badge/Records-200-blue" alt="200 records">
  <img src="https://img.shields.io/badge/Tests-22%20passed-brightgreen" alt="22 tests passed">
  <img src="https://img.shields.io/badge/Python-3.11%2B-3776AB?logo=python&logoColor=white" alt="Python 3.11+">
  <img src="https://img.shields.io/badge/License-MIT-blue" alt="MIT License">
</p>

<p align="center">
  <img src="screenshots/dashboard.png" alt="Dashboard with live KPI figures, a sheet guide, the cleaning logic and known limitations" width="100%">
</p>

<p align="center"><strong>English</strong> · <a href="README.fa.md">نسخهٔ فارسی</a></p>

The sixth project in this Excel portfolio: one messy customer table cleaned
**twice** — once with live Excel formulas and once with a real Power Query
(M) query — so the two results can be compared cell by cell. Both routes
start from the same raw table (`RawData`, 200 records) and must produce
identical derived values: full names, split phone numbers, street names,
customer IDs, house numbers, dates and years. The Power Query definition is
stored inside the workbook (DataMashup) and was **preserved exactly**: the
workbook was polished inside Microsoft Excel itself (COM automation), never
rebuilt with a library, and the query was refreshed in Excel afterwards to
prove it still works. A Python validator recomputes every derived value
independently, and **22 automated tests** guard the result.

### Why this project stands out

| | What it gives you |
|---|---|
| 🔎 **Two routes, one truth** | The formula route (`Data_Cleaning`, 2,200 live formula cells) and the Power Query route (`PQ_Output`) produce identical derived values for all 200 rows — proven by independent recomputation, not by eyeballing. |
| 🔁 **Real, refreshable Power Query** | `tbl_PQ_Cleaned` reads `tbl_RawData` via `Excel.CurrentWorkbook()`; the full M code is extracted to `power_query/clean_customers.pq`, and Refresh was verified in real Excel after formatting (the extracted M is byte-identical before and after). |
| 🧪 **Verified cell by cell** | `scripts/validate_output.py` recomputes every column from the raw data — mirroring both the M steps and the spreadsheet formulas — plus package-integrity checks (DataMashup, connection, queryTable) and the live-formula dashboard. |
| 📊 **A dashboard that explains the workbook** | Live KPI formulas (records, date range, records by year, unique/duplicate IDs, leading-zero zipcodes, `St.` counts) plus an in-workbook guide to the sheets, the cleaning logic and the known limitations. |
| 🧹 **Presentation-grade polish** | Uniform Calibri typography, teal headers, freeze panes on every sheet, fitted column widths, `yyyy-mm-dd` dates, text zipcodes with leading zeros kept, print titles and print zoom — applied through Excel COM so the query survives. |

---

## Contents

- [A closer look](#a-closer-look)
- [Quick start](#quick-start)
- [Workbook at a glance](#workbook-at-a-glance)
- [Cleaning logic: formulas vs M](#cleaning-logic-formulas-vs-m)
- [Power Query](#power-query)
- [Preserving the Power Query connection](#preserving-the-power-query-connection)
- [Data quality and known limitations](#data-quality-and-known-limitations)
- [Validate and test](#validate-and-test)
- [Project layout](#project-layout)
- [Disclaimer](#disclaimer)
- [License](#license)

## 📸 A closer look

### The starting point — raw source table (`RawData`)

![RawData source table with formatted phones like (383) 835-9398 and zipcodes with leading zeros](screenshots/raw_data.png)

Six raw columns, 200 records: names, formatted phones `(NNN) NNN-NNNN`, street
addresses, 5-digit text zipcodes and request dates. This is the only sheet
you should edit — both cleaning routes read from it.

### Power Query output — `tbl_PQ_Cleaned` (`PQ_Output`)

![PQ_Output table with cleaned phones, split area codes, customer IDs and normalized Street addresses](screenshots/pq_output.png)

Phones are digits-only, the area code is split into its own column, `St.` is
normalized in the Street Address, and zipcodes keep their leading zeros
(`03249`). Refresh this table from its query — never type over it.

### Formula cleaning — `tblCustomers` (`Data_Cleaning`)

![Data_Cleaning table with live formulas, Clean Phone and Clean Address columns](screenshots/data_cleaning.png)

The same cleaning with live Excel formulas in columns G:Q. Originals are
kept; `Clean Phone` (J) and `Clean Address` (N) are extra columns the Power
Query route does not have (it cleans `Phone` and `Street Address` in place).

---

## 🚀 Quick start

**Excel only:** open [`Cleaning.xlsx`](Cleaning.xlsx) in Microsoft Excel
2019 / 365. The workbook opens on the `Dashboard` sheet — read the key
figures there, then follow the sheet links. To change data, edit only
`RawData` (`tbl_RawData`). After editing raw rows, refresh the cleaning with
**Data ▸ Queries & Connections ▸ right-click `tbl_PQ_Cleaned` ▸ Refresh**
(or right-click the `PQ_Output` table ▸ Refresh). Refresh only this query —
the workbook also carries Data Model connections that are not part of this
cleaning flow. Never type over `PQ_Output`; a refresh overwrites it.

**Python (validate and test):** see [Validate and test](#validate-and-test)
below — no rebuild step: the workbook is verified as shipped, in read-only
mode, so validation can never damage the Power Query connection.

---

## Workbook at a glance

| Sheet | Excel table | Contents |
|---|---|---|
| `Dashboard` | — | Live KPI formulas, sheet navigation, cleaning logic, known limitations and disclaimer |
| `RawData` | `tbl_RawData` | Untouched source (A1:F201): first/last name, formatted phone, street address, zipcode, request date |
| `Data_Cleaning` | `tblCustomers` | Formula route (A1:Q201): originals plus 11 derived columns (G:Q) as live formulas |
| `PQ_Output` | `tbl_PQ_Cleaned` | Power Query route (A1:O201): 6 source columns (cleaned in place) plus 9 derived columns |

Key figures from the sample data:

- **200 records** · request dates **2013-11-30 → 2014-07-19**
- Records by year: **2013 = 66**, **2014 = 134**
- **26 zipcodes with a leading zero** — preserved because the column is text
- **41** `St.` occurrences in raw Street Address → **0** left in PQ_Output Street Address (but 41 kept in Street Name — see limitations)
- **0** duplicate IDs, **0** duplicate cleaned phones, **0** blank cells

> Freeze panes (`A2` on the three data sheets, `A6` on the Dashboard),
> uniform Calibri 11, fitted widths (phones widened so `(NNN) NNN-NNNN`
> never wraps), `yyyy-mm-dd` dates and repeating print titles are applied
> to every sheet.

## Cleaning logic: formulas vs M

Both routes implement the identical logic; only the layout differs
(the formula route keeps originals and adds cleaned copies, the query
cleans `Phone`/`Street Address` in place):

| Derived column | Excel formulas (`Data_Cleaning`) | Power Query M (`tbl_PQ_Cleaned`) |
|---|---|---|
| Full Name | `=TRIM(CONCAT([@[First Name]]," ",[@[Last Name]]))` | merged column: `Text.Combine({[First Name],[Last Name]}," ")` |
| Area Code | `=MID([@[Phone]],2,3)` | `Text.BetweenDelimiters([Phone],"(",")")` |
| Phone Number | `=RIGHT([@[Phone]],8)` | `Text.AfterDelimiter([Phone]," ")` |
| Clean Phone *(formulas)* / cleaned Phone *(PQ)* | nested `SUBSTITUTE` removing `(`, `)`, `-` and space | four `Table.ReplaceValue` steps removing `)`, `(`, space, `-` |
| Street Name | text after the first space (`MID` + `SEARCH`) | `Text.AfterDelimiter([Street Address]," ")` |
| Street & Zipcode | `=CONCAT([@[Street Name]]," - ",[@[Zipcode]])` | `Text.Combine({[Street Name],[Zipcode]}," - ")` |
| ID | `=UPPER(CONCAT(LEFT(First,3),LEFT(Last,3),AreaCode))` | `Text.Upper(Text.Start([First Name],3)) & … & [Area Code]` |
| Clean Address *(formulas)* / normalized Street Address *(PQ)* | `=SUBSTITUTE([@[Street Address]],"St.","Street")` | `Table.ReplaceValue(...,"St.","Street",...)` |
| House Number | `=IFERROR(LEFT(Street,SEARCH(" ",Street)-1),"")` | `Text.BeforeDelimiter([Street Address]," ")` |
| Date Only / Year | `=INT([@[Req Date]])` / `=YEAR([@[Req Date]])` | `DateTime.Date([Req Date])` / `Date.Year([Date])` |

Example — raw `(383) 835-9398`, `41839 Franti Drive`, `03249` becomes
Full Name `Naomi Rev`, Area Code `383`, Phone Number `835-9398`, cleaned
phone `3838359398`, Street Name `Franti Drive`, Street & Zipcode
`Franti Drive - 03249`, ID `NAOREV383`, House Number `41839`, Year `2014`.

## Power Query

- Query: **`tbl_PQ_Cleaned`** — source
  `Excel.CurrentWorkbook(){[Name="tbl_RawData"]}[Content]`; the full M code
  is in [`power_query/clean_customers.pq`](power_query/clean_customers.pq)
  and can be re-extracted any time with
  `python scripts/extract_power_query.py`.
- Steps: change types → merge Full Name → extract Area Code and Phone
  Number → strip phone punctuation → extract Street Name → build
  Street & Zipcode and ID → replace `St.` in Street Address → extract
  House Number → add Date Only and Year.

```powerquery
shared tbl_PQ_Cleaned = let
    Source = Excel.CurrentWorkbook(){[Name="tbl_RawData"]}[Content],
    #"Changed Type" = Table.TransformColumnTypes(Source,
        {{"First Name", type text}, {"Last Name", type text}, {"Phone", type text},
         {"Street Address", type text}, {"Zipcode", type text}, {"Req Date", type datetime}}),
    #"Inserted Merged Column" = Table.AddColumn(#"Changed Type", "Full Name",
        each Text.Combine({[First Name], [Last Name]}, " "), type text),
    // … area code, phone number, phone cleanup, street name, ID …
    #"Renamed Columns5" = Table.RenameColumns(#"Inserted Year",{{"Date", "Date Only"}})
in
    #"Renamed Columns5"
```

- Refresh: **Data ▸ Queries & Connections ▸ right-click `tbl_PQ_Cleaned` ▸
  Refresh** (or right-click the `PQ_Output` table ▸ Refresh). Refresh only
  this query; the workbook's Data Model connections are unrelated to this
  cleaning flow and are left untouched.

## Preserving the Power Query connection

> **Why no openpyxl rebuild?** The Power Query definition lives in the
> workbook's DataMashup part (`customXml/item22.xml`). Rebuilding the file
> with openpyxl would silently delete that connection, so this copy was
> polished *inside Microsoft Excel* — uniform font, header colours, freeze
> panes, column widths, print titles/zoom and the Dashboard sheet — via
> [`scripts/format_workbook.ps1`](scripts/format_workbook.ps1) (Excel COM),
> which first refreshes `tbl_PQ_Cleaned` in place
> (`ListObject.QueryTable.Refresh` with `BackgroundQuery=$false`) and only
> then formats. The extracted M code is byte-identical before and after
> polishing, and `scripts/validate_output.py` verifies the DataMashup part,
> the `Query - tbl_PQ_Cleaned` connection, its queryTable and table
> definition on every run. The Python tooling is read-only for the same
> reason: openpyxl only reads values/formulas, and the package is inspected
> directly as ZIP/XML.

## Data quality and known limitations

Data quality (all checked by the validator and the test suite):

- No blank cells in any sheet; every raw phone matches `(NNN) NNN-NNNN`
  and every zipcode is 5-digit text (leading zeros preserved).
- All derived values in both routes equal an independent Python
  recomputation of the M/formula logic, row by row, column by column.
- IDs and cleaned phones are unique (200/200); `Data_Cleaning` columns
  G:Q contain 2,200 live formulas (not pasted values).

Known limitations — kept faithful to the original logic, documented here
and on the Dashboard sheet:

- **Street Name keeps `St.` in 41 rows.** Street Name is extracted
  *before* the `St.` → `Street` replacement in both routes, so the Street
  Address is normalized (0 `St.` left) while Street Name and
  Street & Zipcode still contain it.
- **House Number is just the first token.** 8 rows therefore keep
  hyphenated or `P.O. Box` style tokens (e.g. `627-8645`, `P.O.`) instead
  of a pure number.
- **Short names make short IDs.** IDs take the first 3 characters of each
  name, so the two 2-letter first names in the sample (`Bo`, `Hu`) produce
  8-character IDs (`BOROA971`, `HUDAL848`) instead of 9.
- Only `St.` is normalized; `Ave.`, `Rd.`, `Blvd.` etc. are intentionally
  left unchanged.

## Validate and test

Requirements: Python 3.11+ with `openpyxl` and `pytest`
(`pip install -r requirements.txt`). Microsoft Excel 2019 / 365 or newer is
required to open the workbook and refresh the query; the PowerShell
maintainer scripts additionally require Windows.

```bash
# 1. Validate the shipped workbook (structure, formulas, PQ package,
#    independently recomputed data, dashboard formulas)
python scripts/validate_output.py

# 2. Automated tests (22 tests: formats, recomputation, formula-vs-PQ
#    equivalence, Power Query package integrity, dashboard)
python -m pytest tests/ -q

# 3. Re-extract the M code from the workbook's DataMashup part
python scripts/extract_power_query.py
```

```powershell
# 4. Windows + Excel: refresh the query, re-apply formatting + Dashboard
powershell -ExecutionPolicy Bypass -File scripts\format_workbook.ps1

# 5. Windows + Excel: regenerate the high-resolution PNG screenshots above
#    (Excel PDF export at 300 DPI; requires PyMuPDF + Pillow)
pip install PyMuPDF Pillow
powershell -ExecutionPolicy Bypass -File scripts\export_screenshots.ps1
```

## Project layout

```
Cleaning.xlsx                    finished workbook (Excel-verified, PQ intact)
power_query/
  clean_customers.pq             extracted M code for tbl_PQ_Cleaned
scripts/
  validate_output.py             read-only validation CLI (exit 0 = all PASS)
  extract_power_query.py         extract M from the DataMashup part
  format_workbook.ps1            polish via Excel COM + in-place PQ refresh
  export_screenshots.ps1         capture README screenshots via Excel PDF export
  render_screenshots.py          render the exported PDFs to PNG (300 DPI)
tests/
  test_cleaning.py               pytest suite (22 tests)
screenshots/                     PNG captures of the finished workbook
  dashboard.png  pq_output.png  data_cleaning.png  raw_data.png
```

## Disclaimer

All names, phone numbers, addresses and zipcodes in this workbook are
**synthetic sample values** created to demonstrate cleaning techniques.
They do not describe real people or businesses and must not be used as
contact data or for operational decisions.

## License

MIT — see [LICENSE](LICENSE).

</div>
