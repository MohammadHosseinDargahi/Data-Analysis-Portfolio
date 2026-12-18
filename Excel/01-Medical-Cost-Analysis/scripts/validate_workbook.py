#!/usr/bin/env python3
"""Validate the finished workbook without needing Microsoft Excel.

Checks, using openpyxl only:

* sheet/tab structure, hidden Calc sheet, freeze panes, print setup,
* the MedicalData table and its three derived formula columns
  (explicit branches, no catch-all ELSE, no _xlfn.IFS array formula),
* independent recomputation from the raw input columns A:G — every
  Analysis table, the smoker x BMI matrix, the Dashboard KPIs, the
  headline cards and the Segment Explorer defaults must match a
  from-scratch Python aggregation of the shipped data,
* the nine Analysis reconciliation checks (cached PASS),
* PivotTables (4 parts, cached values vs recomputation) and charts
  (3 parts, clustered grouping in the chart XML),
* data-validation lists and the dim_* named ranges.

Exit code 0 means every check passed. Run against the Excel-saved
workbook for the strongest result (cached values are then present);
against a freshly COM-built workbook the same structural checks run
and cached-value comparisons are skipped where Excel has not
calculated yet (the builder recalculates before saving, so in
practice caches are present).

Usage::

    python scripts/validate_workbook.py [path-to-workbook.xlsx]
"""

from __future__ import annotations

import argparse
import re
import statistics
import zipfile
from collections import Counter, defaultdict
from pathlib import Path

from openpyxl import load_workbook

ROOT = Path(__file__).resolve().parent.parent
DEFAULT_WORKBOOK = ROOT / "Medical_Cost_Analysis.xlsx"

EXPECTED_SHEETS = ["Dashboard", "Guide", "Data", "Analysis", "Pivot Tables", "Calc"]
EXPECTED_FREEZE = {
    "Dashboard": "A4",
    "Guide": "A3",
    "Data": "A2",
    "Analysis": "A4",
    "Pivot Tables": "A3",
}
EXPECTED_HEADERS = [
    "Age", "Sex", "BMI", "Children", "Smoker", "Region", "Charges",
    "North South Group", "East West Group", "BMI Group",
]
TOL_MONEY = 0.05
TOL_AVG = 0.01


# ------------------------------------------------------------------ helpers
def formula_text(cell) -> str:
    value = cell.value
    return getattr(value, "text", value) or ""


def ns_group(region: str) -> str:
    if region in ("southwest", "southeast"):
        return "South"
    if region in ("northwest", "northeast"):
        return "North"
    return "Check"


def ew_group(region: str) -> str:
    if region in ("southeast", "northeast"):
        return "East"
    if region in ("southwest", "northwest"):
        return "West"
    return "Check"


def bmi_group(bmi: float) -> str:
    if bmi < 20:
        return "Under 20"
    if bmi <= 30:
        return "20 to 30"
    return "Over 30"


def load_raw_rows(wb_values) -> list[dict]:
    """Raw input rows (A:G) as dicts, from the cached-values workbook."""
    ws = wb_values["Data"]
    rows = []
    for r in range(2, ws.max_row + 1):
        age = ws.cell(row=r, column=1).value
        if age is None:
            continue
        rows.append({
            "Age": age,
            "Sex": ws.cell(row=r, column=2).value,
            "BMI": ws.cell(row=r, column=3).value,
            "Children": ws.cell(row=r, column=4).value,
            "Smoker": ws.cell(row=r, column=5).value,
            "Region": ws.cell(row=r, column=6).value,
            "Charges": ws.cell(row=r, column=7).value,
        })
    return rows


def aggregate(rows: list[dict], keyfn) -> dict[str, dict]:
    """Group rows by keyfn; return per-group n/share/total/avg/smoker%."""
    groups: dict[str, list[dict]] = defaultdict(list)
    for row in rows:
        groups[keyfn(row)].append(row)
    total_n = len(rows)
    out = {}
    for key, members in groups.items():
        charges = [m["Charges"] for m in members]
        out[key] = {
            "n": len(members),
            "share": len(members) / total_n if total_n else 0.0,
            "total": sum(charges),
            "avg_charges": statistics.mean(charges),
            "avg_bmi": statistics.mean(m["BMI"] for m in members),
            "smoker_share": sum(1 for m in members if m["Smoker"] == "yes") / len(members),
        }
    return out


def section_data_rows(ws, prefix: str) -> dict[str, int]:
    """Map group label -> row number inside an Analysis section.

    The section is located by its title bar text (col A, e.g. "4 - By BMI
    group"); data rows run until the next numbered section title.
    """
    start = None
    for r in range(1, ws.max_row + 1):
        v = ws.cell(row=r, column=1).value
        if isinstance(v, str) and v.startswith(prefix):
            start = r
            break
    if start is None:
        raise KeyError(f"section {prefix!r} not found")
    rows: dict[str, int] = {}
    for r in range(start + 2, ws.max_row + 1):  # skip section title + header row
        v = ws.cell(row=r, column=1).value
        if isinstance(v, str) and re.match(r"^\d+ - ", v):
            break
        if v is not None and not (isinstance(v, str) and v in ("Group", "BMI group")):
            rows.setdefault(v, r)
    return rows


class Report:
    def __init__(self):
        self.failures: list[str] = []
        self.passes = 0
        self.skips = 0

    def check(self, ok: bool, label: str, detail: str = "") -> None:
        status = "PASS" if ok else "FAIL"
        suffix = f" — {detail}" if detail else ""
        print(f"[{status}] {label}{suffix}")
        if ok:
            self.passes += 1
        else:
            self.failures.append(label)

    def skip(self, label: str, detail: str = "") -> None:
        suffix = f" — {detail}" if detail else ""
        print(f"[SKIP] {label}{suffix}")
        self.skips += 1

    def summary(self) -> int:
        print(f"\n{self.passes} passed, {len(self.failures)} failed, {self.skips} skipped")
        return 1 if self.failures else 0


def close(a, b, tol) -> bool:
    try:
        return a is not None and b is not None and abs(float(a) - float(b)) <= tol
    except (TypeError, ValueError):
        return False


# ------------------------------------------------------------------ checks
def main() -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("workbook", type=Path, nargs="?", default=DEFAULT_WORKBOOK)
    args = parser.parse_args()
    path: Path = args.workbook
    rep = Report()

    wb_f = load_workbook(path, data_only=False)
    wb_v = load_workbook(path, data_only=True)
    has_cache = wb_v["Dashboard"]["A6"].value is not None

    # --- structure ---------------------------------------------------
    rep.check(wb_f.sheetnames == EXPECTED_SHEETS, "sheet order", ", ".join(wb_f.sheetnames))
    rep.check(wb_f["Calc"].sheet_state in ("hidden", "veryHidden"), "Calc sheet is hidden")
    rep.check(wb_f.active.title == "Dashboard", "workbook opens on Dashboard", wb_f.active.title)
    for sheet, freeze in EXPECTED_FREEZE.items():
        rep.check(wb_f[sheet].freeze_panes == freeze, f"freeze panes {sheet} = {freeze}", str(wb_f[sheet].freeze_panes))

    data_ws = wb_f["Data"]
    rep.check("MedicalData" in data_ws.tables, "MedicalData table exists")
    if "MedicalData" in data_ws.tables:
        rep.check(str(data_ws.tables["MedicalData"].ref) == "A1:J1339", "MedicalData ref", str(data_ws.tables["MedicalData"].ref))
    headers = [data_ws.cell(row=1, column=c).value for c in range(1, 11)]
    rep.check(headers == EXPECTED_HEADERS, "Data headers")

    # --- derived-column formulas -------------------------------------
    h2 = formula_text(data_ws["H2"]); i2 = formula_text(data_ws["I2"]); j2 = formula_text(data_ws["J2"])
    rep.check('"Check"' in h2 and "northeast" in h2, "H formula: explicit North branch + Check flag")
    rep.check('"Check"' in i2 and "northwest" in i2, "I formula: explicit West branch + Check flag")
    rep.check("IFS" not in j2 and "_xlfn" not in j2, "J formula: plain nested IF (no _xlfn.IFS array)")
    rep.check("Under 20" in j2 and "20 to 30" in j2 and "Over 30" in j2, "J formula: three BMI bands")
    rep.check(formula_text(data_ws["H1339"]) == h2, "H formula consistent to last row")
    rep.check(formula_text(data_ws["J1339"]) == j2, "J formula consistent to last row")

    # --- named ranges + validations -----------------------------------
    for key in ("Region", "NorthSouth", "EastWest", "BMIGroup", "Smoker", "Sex", "Children"):
        rep.check(f"dim_{key}" in wb_f.defined_names, f"named range dim_{key}")
    dv_formulas = " | ".join(str(dv.formula1) for dv in data_ws.data_validations.dataValidation)
    rep.check("female" in dv_formulas and "yes" in dv_formulas and "northeast" in dv_formulas,
              "Data sheet list validations (Sex/Smoker/Region)")
    dash_dv = " | ".join(str(dv.formula1) for dv in wb_f["Dashboard"].data_validations.dataValidation)
    rep.check("INDIRECT" in dash_dv and "dim_" in dash_dv, "Explorer Group validation is INDIRECT-driven")

    # --- package parts -------------------------------------------------
    with zipfile.ZipFile(path) as z:
        names = z.namelist()
        rep.check(sum(1 for n in names if re.match(r"xl/pivotTables/pivotTable\d+\.xml$", n)) == 4,
                  "4 PivotTable parts")
        chart_parts = [n for n in names if re.match(r"xl/charts/chart\d+\.xml$", n)]
        rep.check(len(chart_parts) == 3, "3 chart parts", str(len(chart_parts)))
        for part in chart_parts:
            text = z.read(part).decode("utf-8")
            rep.check('grouping val="clustered"' in text or "<c:grouping" not in text,
                      f"{part}: clustered grouping")

    # --- independent recomputation -------------------------------------
    rows = load_raw_rows(wb_v)
    rep.check(len(rows) == 1338, "1338 raw records", str(len(rows)))
    blanks = sum(1 for r in rows for v in r.values() if v is None)
    rep.check(blanks == 0, "no blank input cells", str(blanks))
    dupes = [k for k, c in Counter(
        (r["Age"], r["Sex"], r["BMI"], r["Children"], r["Smoker"], r["Region"], r["Charges"]) for r in rows
    ).items() if c > 1]
    rep.check(len(dupes) == 1, "exactly one duplicated source record (documented)", str(len(dupes)))

    if not has_cache:
        rep.skip("cached-value comparisons", "open the workbook in Excel (or run scripts\\verify_with_excel.ps1) to store cached values")
        return rep.summary()

    by_region = aggregate(rows, lambda r: r["Region"])
    by_ns = aggregate(rows, lambda r: ns_group(r["Region"]))
    by_ew = aggregate(rows, lambda r: ew_group(r["Region"]))
    by_bmi = aggregate(rows, lambda r: bmi_group(r["BMI"]))
    by_smoker = aggregate(rows, lambda r: r["Smoker"])
    by_sex = aggregate(rows, lambda r: r["Sex"])
    by_children = aggregate(rows, lambda r: str(r["Children"]))

    # cached derived columns agree with recomputation, row by row
    ws_v = wb_v["Data"]
    mismatch = 0
    for idx, row in enumerate(rows, start=2):
        if ws_v.cell(row=idx, column=8).value != ns_group(row["Region"]):
            mismatch += 1
        if ws_v.cell(row=idx, column=9).value != ew_group(row["Region"]):
            mismatch += 1
        if ws_v.cell(row=idx, column=10).value != bmi_group(row["BMI"]):
            mismatch += 1
    rep.check(mismatch == 0, "cached H:J labels match recomputation for all 1,338 rows", f"{mismatch} mismatches")

    # --- Analysis tables ------------------------------------------------
    ana = wb_v["Analysis"]
    sections = {
        "1 -": by_region, "2 -": by_ns, "3 -": by_ew, "4 -": by_bmi,
        "5 -": by_smoker, "7 -": by_sex, "8 -": by_children,
    }
    for prefix, expected in sections.items():
        try:
            found = section_data_rows(ana, prefix)
        except KeyError as exc:
            rep.check(False, f"Analysis section {prefix}", str(exc))
            continue
        for label, exp in expected.items():
            # children labels are numeric in-sheet; normalise the lookup
            key = int(label) if prefix == "8 -" else label
            r = found.get(key, found.get(label))
            if r is None:
                rep.check(False, f"Analysis {prefix} row for {label!r}")
                continue
            got_n = ana.cell(row=r, column=2).value
            got_total = ana.cell(row=r, column=4).value
            got_avg = ana.cell(row=r, column=5).value
            got_bmi = ana.cell(row=r, column=6).value
            ok = (got_n == exp["n"] and close(got_total, exp["total"], TOL_MONEY)
                  and close(got_avg, exp["avg_charges"], TOL_AVG)
                  and close(got_bmi, exp["avg_bmi"], TOL_AVG))
            rep.check(ok, f"Analysis {prefix} {label}: n={exp['n']}", f"sheet n={got_n} avg={got_avg}")

    # smoker x BMI matrix: counts table under "Records (n)", averages
    # table under "Average charges ($)" — locate both by their labels
    try:
        mrows = section_data_rows(ana, "6 -")
        smoker_bmi = aggregate(rows, lambda r: (r["Smoker"], bmi_group(r["BMI"])))
        bands = ("Under 20", "20 to 30", "Over 30")
        avg_label_row = next(
            r for r in range(1, ana.max_row + 1)
            if ana.cell(row=r, column=1).value == "Average charges ($)"
        )
        avg_first = avg_label_row + 2  # label row, header row, first data row
        for i, band in enumerate(bands):
            r = mrows[band]
            ra = avg_first + i
            rep.check(ana.cell(row=ra, column=1).value == band,
                      f"matrix avg table row order ({band})")
            for col, smoker in ((2, "no"), (3, "yes")):
                exp = smoker_bmi[(smoker, band)]
                got_n = ana.cell(row=r, column=col).value
                rep.check(got_n == exp["n"], f"matrix count {smoker}/{band}", f"{got_n} vs {exp['n']}")
                got_avg = ana.cell(row=ra, column=col).value
                rep.check(close(got_avg, exp["avg_charges"], TOL_AVG),
                          f"matrix avg {smoker}/{band}", f"{got_avg} vs {exp['avg_charges']:.2f}")
    except (KeyError, IndexError, StopIteration) as exc:
        rep.check(False, "smoker x BMI matrix", str(exc))

    # reconciliation checks: column F statuses below the section-9 header
    statuses = []
    for r in range(1, ana.max_row + 1):
        v = ana.cell(row=r, column=1).value
        if isinstance(v, str) and v.startswith("9 -"):
            for rr in range(r + 1, ana.max_row + 1):
                s = ana.cell(row=rr, column=6).value
                if s in ("PASS", "FAIL"):
                    statuses.append(s)
            break
    rep.check(len(statuses) == 9 and all(s == "PASS" for s in statuses),
              "9 Analysis reconciliation checks PASS", f"{statuses.count('PASS')} PASS, {statuses.count('FAIL')} FAIL")

    # --- Dashboard --------------------------------------------------------
    dash = wb_v["Dashboard"]
    total_charges = sum(r["Charges"] for r in rows)
    rep.check(dash["A6"].value == 1338, "Dashboard KPI records")
    rep.check(close(dash["C6"].value, total_charges, TOL_MONEY), "Dashboard KPI total charges")
    rep.check(close(dash["E6"].value, total_charges / len(rows), TOL_AVG), "Dashboard KPI average charge")
    rep.check(close(dash["G6"].value, statistics.mean(r["BMI"] for r in rows), 0.001), "Dashboard KPI average BMI")
    rep.check(dash["I6"].value == by_smoker["yes"]["n"], "Dashboard KPI smokers")
    obese_smoker_avg = statistics.mean(
        r["Charges"] for r in rows if r["Smoker"] == "yes" and bmi_group(r["BMI"]) == "Over 30")
    rep.check(close(dash["K6"].value, obese_smoker_avg, TOL_AVG),
              "Dashboard KPI smokers with BMI over 30 (avg)")
    rep.check(close(dash["A11"].value, by_smoker["no"]["avg_charges"], TOL_AVG), "Headline non-smoker average")
    rep.check(close(dash["E11"].value, by_smoker["yes"]["avg_charges"], TOL_AVG), "Headline smoker average")

    exp_over30 = by_bmi["Over 30"]
    rep.check(wb_f["Dashboard"]["A16"].value == "BMI Group" and wb_f["Dashboard"]["D16"].value == "Over 30",
              "Explorer defaults: BMI Group / Over 30")
    rep.check(dash["I16"].value == exp_over30["n"], "Explorer records (Over 30)")
    rep.check(close(dash["I17"].value, exp_over30["share"], 1e-9), "Explorer share (Over 30)")
    rep.check(close(dash["I19"].value, exp_over30["avg_charges"], TOL_AVG), "Explorer avg charges (Over 30)")
    rep.check(close(dash["I20"].value, exp_over30["avg_bmi"], TOL_AVG), "Explorer avg BMI (Over 30)")
    expl_f = formula_text(wb_f["Dashboard"]["I16"])
    rep.check("INDEX" in expl_f and "MATCH" in expl_f and "Calc" in expl_f,
              "Explorer formulas are INDEX/MATCH over Calc blocks")

    # --- PivotTables (cached) ---------------------------------------------
    piv = wb_v["Pivot Tables"]
    rep.check(piv["B4"].value == by_ns["North"]["n"], "Pivot North count")
    rep.check(close(piv["C5"].value, by_ns["South"]["total"], TOL_MONEY), "Pivot South total charges")
    rep.check(piv["B28"].value == 1338, "Pivot grand total count")
    rep.check(close(piv["C28"].value, total_charges, TOL_MONEY), "Pivot grand total charges")
    # smoker x BMI pivot block (rows 20-27): Yes total row 24, Over-30 row 27
    rep.check(piv["B24"].value == by_smoker["yes"]["n"], "Pivot smokers count")
    rep.check(close(piv["E27"].value, statistics.mean(
        r["Charges"] for r in rows if r["Smoker"] == "yes" and bmi_group(r["BMI"]) == "Over 30"), TOL_AVG),
        "Pivot smokers with BMI over 30 (avg)")

    # --- no cached formula errors anywhere --------------------------------
    err_cells = 0
    for ws in wb_v.worksheets:
        for row in ws.iter_rows():
            for cell in row:
                if isinstance(cell.value, str) and cell.value.startswith("#"):
                    err_cells += 1
    rep.check(err_cells == 0, "no cached error values", f"{err_cells} cells")

    return rep.summary()


if __name__ == "__main__":
    raise SystemExit(main())
