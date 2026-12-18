# 05. User Registration & Validation System

<p align="center">
  <img src="https://img.shields.io/badge/Excel-2019%20%7C%20365-217346?logo=microsoftexcel&logoColor=white" alt="Excel 2019 | 365">
  <img src="https://img.shields.io/badge/VBA%20%2F%20Macros-None-brightgreen" alt="No macros">
  <img src="https://img.shields.io/badge/Input%20validation-10%20rules-blue" alt="10 validation rules">
  <img src="https://img.shields.io/badge/Dashboard-6%20KPIs%20%2B%204%20charts-6C5B7B" alt="6 KPIs + 4 charts">
  <img src="https://img.shields.io/badge/Tests-100%20passed-brightgreen" alt="100 tests passed">
  <img src="https://img.shields.io/badge/Font-Vazirmatn%20FD%20%7C%20Tahoma-6C5B7B" alt="Vazirmatn FD | Tahoma">
  <img src="https://img.shields.io/badge/License-MIT-blue" alt="MIT License">
</p>

<p align="center">
  <img src="screenshots/dashboard.png" alt="Live user registration dashboard with six KPI cards and four charts" width="100%">
</p>

<p align="center"><strong>English</strong> · <a href="README.fa.md">نسخهٔ فارسی</a></p>

A complete, **macro-free Excel registration system** for Persian-speaking teams. It turns a
spreadsheet into a dependable data-entry application: users fill a protected, fully validated
Persian form, and the workbook checks every entry as it is typed, builds the birth date and age
automatically, flags problems in colour, and feeds a live management dashboard with six KPIs and
four charts. Everything works with native Excel features — formulas, Excel Tables, data validation
and conditional formatting — and the whole workbook can be rebuilt, validated and tested from Python.

### Why this project stands out

| | What it gives you |
|---|---|
| 🛡️ **Clean data at the source** | 10 validation rules block bad mobile numbers, invalid national IDs (mod-11 checksum), impossible Jalali dates (including leap years) and cities that do not belong to the selected province. |
| ⚡ **Instant insight, zero manual work** | The dashboard recalculates on every edit: total and valid records, validity rate, average age, top province, duplicate IDs, plus four live charts. |
| 🧑‍💼 **Ready for real users** | Only the input cells `B:K` are unlocked; formulas, headers and dashboard are protected (no password). A 300-row Excel Table keeps formatting, filters and formulas intact as rows are added. No macros, no security warnings. |
| 🇮🇷 **Designed for Persian data** | Right-to-left layout, dependent province → city dropdowns covering **31 provinces and 1,132 cities**, Jalali birth dates, and uniform **Vazirmatn FD** typography that displays every number with Persian digits. |
| 🔁 **Reproducible & tested** | A Python builder regenerates the workbook from source, a validation CLI audits CSV/XLSX data with the same rules, and **100 automated tests** cover the formulas, validation rules, charts, fonts and edge cases. |

---

## 📸 A closer look

### Registration sheet — a clean form with only the needed columns

![Registration sheet with validated records and Persian digits](screenshots/data-entry.png)

### Live validation sandbox — 16 ready-to-run tests show every rule working

![Live validation sandbox on the Guide sheet](screenshots/validation-sandbox.png)

### Built-in guide — documentation, formulas and rules in Persian

![Guide and documentation sheet](screenshots/guide.png)

---

## 🚀 Quick start

### Option 1 — Excel only (no Python required)

1. Open [`User_Registration_Form.xlsx`](User_Registration_Form.xlsx) in **Microsoft Excel 2019 or Microsoft 365**.
2. The workbook opens on the **داشبورد** (Dashboard). 120 synthetic sample records are already loaded.
3. Go to **ثبت‌نام** (Registration) and fill columns `B`–`K` in the first empty table row (row 122 onwards).
   Columns `A`, `L`, `M` and `Q` are calculated automatically; helper columns `N`–`P` are hidden and
   column `Q` shows the final record status.
4. To start with your own data, select rows 2–121 in columns `B:K` and press `Delete`. Formulas,
   validation rules and table formatting remain intact.

> **Notes**
> - For the intended look and **Persian digits**, install **Vazirmatn FD** (the *Farsi-Digits* files in
>   `misc/Farsi-Digits` of the [Vazirmatn release](https://github.com/rastikerdar/vazirmatn)). If it is
>   not installed, Excel shows a substitute font and Latin digits may appear. To build the workbook with
>   Tahoma baked in instead: `python scripts/build_workbook.py --font Tahoma`.
> - Sheets are protected **without a password** so that formulas and the dashboard cannot be changed
>   accidentally; only input cells `B:K` on the registration sheet are unlocked. Use
>   **Review → Unprotect Sheet** to edit the structure.
> - Helper columns `N`–`P` are hidden for presentation only. Select columns `M:Q` and use
>   **Home → Format → Hide & Unhide → Unhide Columns** to inspect them.
> - The **محاسبات** (Calculations) sheet is hidden and holds the helper tables behind the KPIs and charts
>   (right-click a sheet tab → **Unhide**).
> - If automatic calculation is turned off, press `F9`.

### Option 2 — Python (rebuild, validate, test)

```bash
# Install dependencies (Python 3.11+)
pip install -r requirements.txt

# Rebuild the workbook from source
python scripts/build_workbook.py

# Validate the sample CSV and the generated workbook
python scripts/validate_data.py
python scripts/validate_data.py User_Registration_Form.xlsx

# Run the test suite
python -m pytest -q          # 100 passed
```

More options:

```bash
python scripts/build_workbook.py --samples 50 --capacity 200 --output MyForm.xlsx
python scripts/build_workbook.py --font Tahoma
python scripts/validate_data.py --json
```

---

## 🗂 Workbook at a glance

| Sheet | Purpose | State |
|---|---|---|
| **داشبورد** (Dashboard) | 6 KPI cards, 4 live charts and a quick guide | Visible (start sheet) |
| **ثبت‌نام** (Registration) | Main `tblUsers` table (capacity 300), 120 sample rows and 7 computed columns; `N`–`P` hidden | Visible |
| **لیست‌ها** (Lists) | Dropdown sources: gender, 31 provinces, 1,132 cities, months, years (1300–1405), days, `RefYear`, `Capacity` | Visible |
| **راهنما** (Guide) | Full documentation, validation rules, key formulas, 16-case live sandbox and disclaimer | Visible |
| **محاسبات** (Calculations) | Helper tables for charts and KPI cards | Hidden |

### Columns of the «ثبت‌نام» sheet

| Column | Header | Type | Notes |
|---|---|---|---|
| `A` | ردیف (row) | Formula | `=IF(COUNTA($B2:$K2)=0,"",ROW()-1)` |
| `B` | نام (first name) | Text `@` | Up to 20 characters |
| `C` | نام خانوادگی (last name) | Text `@` | Up to 30 characters |
| `D` | شماره تماس (mobile) | Text `@` | 11 digits, starts with `09`, prefixes `090/091/092/093/099` |
| `E` | کد ملی (national ID) | Text `@` | 10 digits + mod-11 check digit |
| `F` | جنسیت (gender) | Dropdown | مرد / زن |
| `G` | استان (province) | Dropdown | 31 provinces |
| `H` | شهر (city) | Dependent dropdown | Only the cities of the selected province |
| `I` | سال تولد (birth year) | Dropdown | 1300 to `RefYear` (currently 1405) |
| `J` | ماه تولد (birth month) | Dropdown | 1–12 |
| `K` | روز تولد (birth day) | Dropdown | 1–31 |
| `L` | تاریخ تولد (birth date) | `TEXTJOIN` formula | e.g. `1356/02/12` |
| `M` | سن (age) | Formula | `RefYear − birth year` |
| `N` | کد ملی معتبر | Formula — **hidden** | `✓ معتبر` / `✗ نامعتبر` |
| `O` | شماره تماس معتبر | Formula — **hidden** | `✓ معتبر` / `✗ نامعتبر` |
| `P` | تاریخ تولد معتبر | Formula — **hidden** | `✓ معتبر` / `✗ نامعتبر` |
| `Q` | وضعیت رکورد (status) | Formula | `معتبر` / `ناقص` / `نیازمند اصلاح` |

### Validation rules

- **Mobile number:** exactly 11 digits, starts with `09`, prefix one of `090/091/092/093/099`;
  valid `09123456789`, invalid `08123456789` (prefix) or `0912345678` (length).
- **National ID (mod-11):** exactly 10 digits, not all identical (e.g. `1111111111` is invalid).
  Multiply the first 9 digits by weights `10, 9, …, 2`, sum, take the remainder mod 11; if it is
  0 or 1 it is the check digit, otherwise the check digit is `11 − remainder`.
  Example: `049937089` → weighted sum 108 → remainder 9 → check digit 9 → **`0499370899`**.
- **Persian birth date:** year 1300 to `RefYear`, month 1–12, day 1–31 limited by month length
  (months 1–6: 31; 7–11: 30; month 12: 30 in a leap year, otherwise 29). A year is leap when
  `year % 33` is one of `{1, 5, 9, 13, 17, 22, 26, 30}` — e.g. `1403/12/30` is valid, `1404/12/30` is not.
- **Province & city:** the city must belong to the selected province; the city dropdown lists only
  that province's cities (`OFFSET / MATCH / COUNTIF`).
- **Record status (`Q`):** blank when `B:K` is empty → **ناقص** if any input is missing →
  **نیازمند اصلاح** if any of `N`, `O`, `P` is invalid → otherwise **معتبر**. Duplicate national
  IDs are highlighted in orange and counted on the dashboard, separately from status.
- **Formatting cues:** invalid input cells turn red, duplicate national IDs turn orange, and status
  badges appear in green / amber / red.

### Key formulas

```excel
# Birth date (column L; stored with the _xlfn prefix, shown as TEXTJOIN in Excel)
=IF(COUNTA($I2:$K2)<3,"",_xlfn.TEXTJOIN("/",TRUE,$I2,TEXT($J2,"00"),TEXT($K2,"00")))

# Age (column M)
=IF($I2="","",RefYear-$I2)

# Reference year (لیست‌ها!Q2)
=YEAR(TODAY())-621

# Dependent city dropdown source (column H)
=OFFSET('لیست‌ها'!$F$1,MATCH($G2,'لیست‌ها'!$E:$E,0)-1,0,COUNTIF('لیست‌ها'!$E:$E,$G2),1)

# Validity rate and duplicate national IDs (Dashboard)
=IFERROR(D5/B5,0)
=SUMPRODUCT(('ثبت‌نام'!$E$2:$E$301<>"")*(COUNTIF('ثبت‌نام'!$E$2:$E$301,'ثبت‌نام'!$E$2:$E$301)>1))
```

### Live dashboard

| KPI card (with bundled samples) | Value | | Chart | Type |
|---|---|---|---|---|
| Total registrations | 120 | | Top 10 provinces | Horizontal bar |
| Valid records | 120 | | Gender distribution | Doughnut |
| Validity rate | 100.0% | | Age groups | Column |
| Average age | 29.5 years | | Table capacity | Doughnut |
| Top province | Tehran (19) | | | |
| Duplicate national IDs | 0 | | | |

Every KPI and chart is fed live from the «ثبت‌نام» sheet through the hidden «محاسبات» helper tables.

---

## 🗃 Sample data

- `data/sample_users.csv` (UTF-8 with BOM) contains **120 deterministic synthetic records** generated
  with `seed=1405`; the same records are pre-loaded in the workbook.
- Every mobile number and national ID is unique and valid. Summary: 120 valid / 0 incomplete /
  0 needs correction; 67 female / 53 male; average age 29.5; age groups under 20: 38, 20–29: 23,
  30–39: 20, 40–49: 26, 50+: 13; top provinces Tehran 19, Isfahan 17, Khuzestan 8, Mazandaran 7,
  West Azerbaijan 7; 29 of 31 provinces covered; birth years 1350–1402.
- `data/provinces_cities.csv` is the reference list of 31 provinces and 1,132 cities behind the dropdowns.
- **All sample values are synthetic** — see the disclaimer below.

---

## 🐍 Python toolchain

| File | Purpose |
|---|---|
| `scripts/validators.py` | Shared rules for mobile numbers, national ID (mod 11), Persian dates and leap years, digit/text normalisation and age |
| `scripts/sample_data.py` | Deterministic synthetic dataset generator (`data/sample_users.csv`) |
| `scripts/build_workbook.py` | Fully reproducible builder for `User_Registration_Form.xlsx` (openpyxl; fonts, hidden columns, charts, protection, theme) |
| `scripts/validate_data.py` | CLI that validates CSV or XLSX data with the same rules; text or JSON output and meaningful exit codes |
| `tests/test_validators.py` | Tests for normalisation, mobile rules, mod-11 algorithm, leap years, dataset integrity and CLI behaviour |
| `tests/test_workbook.py` | Builds the real workbook and checks sheets, tables, formulas, all 10 validation rules, comments, conditional formatting, protection, hidden columns, KPIs, charts, typography, the 16-case sandbox and the disclaimer |

The workbook was also opened and recalculated in **Microsoft Excel** to confirm there are no formula
errors and that values, KPIs, charts, dropdowns and validation rules behave as intended.

---

## 📁 What's in this folder

```text
05-User-Registration-System/
├── User_Registration_Form.xlsx      # ready-to-use workbook (5 sheets)
├── README.md                        # English documentation (this file)
├── README.fa.md                     # Persian documentation
├── LICENSE                          # MIT license
├── requirements.txt                 # openpyxl and pytest
├── .gitignore
├── screenshots/
│   ├── dashboard.png                # live KPI cards + 4 charts (hero image)
│   ├── data-entry.png               # registration sheet
│   ├── validation-sandbox.png       # 16-case live validation sandbox
│   └── guide.png                    # guide & documentation sheet
├── data/
│   ├── provinces_cities.csv         # 31 provinces and 1,132 cities
│   └── sample_users.csv             # 120 synthetic records (seed=1405)
├── scripts/
│   ├── build_workbook.py
│   ├── sample_data.py
│   ├── validate_data.py
│   └── validators.py
└── tests/
    ├── conftest.py
    ├── test_validators.py
    └── test_workbook.py
```

---

## 🖥 Requirements & compatibility

- **Excel:** Microsoft Excel 2019 or Microsoft 365 (for `TEXTJOIN` and dynamic behaviour). Pure
  `.xlsx`, no macros; Excel 2016 or LibreOffice may not render every function or chart correctly.
- **Font:** [Vazirmatn FD](https://github.com/rastikerdar/vazirmatn) (*Farsi-Digits*) for Persian
  digits everywhere; **Tahoma** is the automatic fallback when Vazirmatn FD is not installed.
- **Python (optional, for rebuilding and tests):** Python 3.11+, `openpyxl>=3.1,<4`, `pytest>=8.0`.
- **Language / layout:** Persian, right-to-left on every sheet.

---

## ⚠️ Disclaimer — Synthetic Data

> **All sample records in this project are synthetic.**
>
> Every sample record shipped here — in `data/sample_users.csv` and in the «ثبت‌نام» sheet of
> `User_Registration_Form.xlsx` — was **generated randomly by script** (`scripts/sample_data.py`,
> deterministic seed `1405`). Names, mobile numbers, national IDs, provinces, cities and birth dates
> are **fictitious** and **do not belong to any real person**. They exist only to demonstrate the
> dashboard, charts and validation rules; any resemblance to actual individuals is purely
> coincidental. Do not use this sample data to contact anyone or for real-world decisions. If you
> replace it with real data, you are responsible for complying with applicable privacy and
> data-protection rules.

---

## 📄 License

Released under the [MIT License](LICENSE). Use, modify and distribute freely with attribution.
