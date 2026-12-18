# Data Analysis Portfolio

Welcome to my data analysis portfolio. This repository showcases practical projects in data analysis, data cleaning, reporting, and workflow automation using Microsoft Excel and Google Sheets.

Each project folder contains the workbook, screenshots, and documentation. Click any preview to explore the project.

## Excel Projects

| Preview | Project | Highlights |
| :---: | --- | --- |
| [<img src="./Excel/01-Medical-Cost-Analysis/screenshots/dashboard.png" width="300" alt="Medical cost analysis dashboard with KPI cards, a segment explorer and live charts">](./Excel/01-Medical-Cost-Analysis) | **[01. Medical Cost Analysis](./Excel/01-Medical-Cost-Analysis)** | Live insurance-charge analysis of 1,338 individuals: hardened North/South, East/West and BMI grouping columns, eight formula tables cross-checked against four PivotTables, a smoker×BMI risk matrix, an interactive macro-free Segment Explorer and a KPI dashboard with three live charts — presentation in English and Persian, rebuilt inside Microsoft Excel so the PivotTables survive, verified by Refresh All and guarded by 51 automated tests plus a 93-check validator. |
| [<img src="./Excel/02-Excel-Data-Cleaning/screenshots/cleaning-results.png" width="300" alt="Excel data cleaning results">](./Excel/02-Excel-Data-Cleaning) | **[02. Excel Data Cleaning](./Excel/02-Excel-Data-Cleaning)** | End-to-end data cleaning, text manipulation, and formatting with standard Excel formulas: extracts keys, cleans phone numbers, handles dates, and standardises addresses. |
| [<img src="./Excel/03-Global-Economic-Analysis/screenshots/global-economic-results.png" width="300" alt="Global economic analysis results">](./Excel/03-Global-Economic-Analysis) | **[03. Global Economic Analysis](./Excel/03-Global-Economic-Analysis)** | Advanced Excel analysis with `XLOOKUP`, dynamic array functions (`FILTER`, `SORT`), and GDP ranking — including an interactive country lookup, proximity analysis, and filtered indicator reports. |
| [<img src="./Excel/04-Northwind-Sales-Analytics/screenshots/dashboard.png" width="300" alt="Northwind sales dashboard with KPI cards and live charts">](./Excel/04-Northwind-Sales-Analytics) | **[04. Northwind Sales Analytics](./Excel/04-Northwind-Sales-Analytics)** | Live sales-performance workbook on the Northwind sample data: an `XLOOKUP` row model over 2,155 order lines, seven PivotTable analyses with PivotCharts, and an interactive KPI dashboard (category filter, 4 KPIs, 5 charts) presented in Persian number formats — rebuilt and independently validated by Python (47 automated tests) and refreshed and error-checked in Microsoft Excel. |
| [<img src="./Excel/05-User-Registration-System/screenshots/dashboard.png" width="300" alt="User registration and validation system dashboard">](./Excel/05-User-Registration-System) | **[05. User Registration & Validation System](./Excel/05-User-Registration-System)** | A complete, macro-free registration system: protected data-entry form, 10 validation rules (mobile, national ID mod-11 checksum, Jalali leap-year dates, dependent province/city dropdowns), automatic status detection, and a live dashboard with 6 KPIs and 4 charts. Backed by a reproducible Python builder, 120 synthetic sample records, and 100 automated tests. |
| [<img src="./Excel/06-Customer-Data-Cleaning/screenshots/dashboard.png" width="300" alt="Customer data cleaning dashboard with live KPI figures">](./Excel/06-Customer-Data-Cleaning) | **[06. Customer Data Cleaning — Formulas vs Power Query](./Excel/06-Customer-Data-Cleaning)** | The same 200 messy customer records cleaned twice — with 2,200 live Excel formulas and a refreshable Power Query (M) query (`tbl_PQ_Cleaned`) — producing identical derived values (full names, split phones, street names, customer IDs, house numbers, dates and years), with a live KPI dashboard, the extracted M code, and independent Python validation (22 automated tests); the Power Query connection is preserved intact and verified by Refresh in Microsoft Excel. |

## Google Sheets Projects

### [Study Challenge Tracker](./Google-Sheets/Study-Challenge-Tracker)
- A Google Sheets and Google Apps Script system designed to support a 40-day study challenge for 50 participants.
- Includes participant profiles, daily study tracking, and a performance dashboard.
- Features a web app for submitting daily study reports and using recovery tokens.
- Includes source code, screenshots, and links to the demonstration spreadsheet and web app.
