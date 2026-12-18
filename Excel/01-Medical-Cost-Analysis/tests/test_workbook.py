"""Automated tests for the finished Medical Cost Analysis workbook.

Expected values are recomputed independently in Python from the raw
input columns (see conftest.Expected) — the workbook must agree with
a from-scratch aggregation, not merely with itself.
"""

from __future__ import annotations

import re
import zipfile
from collections import Counter
from pathlib import Path

import pytest

from conftest import WORKBOOK, analysis_row
from validate_workbook import EXPECTED_FREEZE, EXPECTED_HEADERS, EXPECTED_SHEETS, formula_text

MONEY_TOL = 0.05
AVG_TOL = 0.01


def close(actual, expected, tol=AVG_TOL):
    return actual is not None and abs(float(actual) - float(expected)) <= tol


# --------------------------------------------------------------- structure
def test_sheet_order(wb_formulas):
    assert wb_formulas.sheetnames == EXPECTED_SHEETS


def test_calc_sheet_hidden(wb_formulas):
    assert wb_formulas["Calc"].sheet_state in ("hidden", "veryHidden")


def test_opens_on_dashboard(wb_formulas):
    assert wb_formulas.active.title == "Dashboard"


@pytest.mark.parametrize("sheet,freeze", sorted(EXPECTED_FREEZE.items()))
def test_freeze_panes(wb_formulas, sheet, freeze):
    assert wb_formulas[sheet].freeze_panes == freeze


def test_table_shape(wb_formulas):
    tables = wb_formulas["Data"].tables
    assert "MedicalData" in tables
    assert str(tables["MedicalData"].ref) == "A1:J1339"


def test_headers(wb_formulas):
    headers = [wb_formulas["Data"].cell(row=1, column=c).value for c in range(1, 11)]
    assert headers == EXPECTED_HEADERS


def test_record_count_and_no_blanks(raw_rows):
    assert len(raw_rows) == 1338
    assert all(v is not None for row in raw_rows for v in row.values())


def test_one_documented_duplicate_record(raw_rows):
    keys = [(r["Age"], r["Sex"], r["BMI"], r["Children"], r["Smoker"], r["Region"], r["Charges"])
            for r in raw_rows]
    dupes = [k for k, c in Counter(keys).items() if c > 1]
    assert dupes == [(19, "male", 30.59, 0, "no", "northwest", 1639.5631)]


# ------------------------------------------------------------- derived cols
def test_h_formula_explicit_branches(wb_formulas):
    h = formula_text(wb_formulas["Data"]["H2"])
    assert '"Check"' in h and "northeast" in h and "northwest" in h


def test_i_formula_explicit_branches(wb_formulas):
    i = formula_text(wb_formulas["Data"]["I2"])
    assert '"Check"' in i and "southwest" in i and "northwest" in i


def test_j_formula_plain_nested_if(wb_formulas):
    j = formula_text(wb_formulas["Data"]["J2"])
    assert "IFS" not in j and "_xlfn" not in j
    assert '"Under 20"' in j and '"20 to 30"' in j and '"Over 30"' in j


def test_derived_formulas_consistent_to_last_row(wb_formulas):
    data = wb_formulas["Data"]
    assert formula_text(data["H1339"]) == formula_text(data["H2"])
    assert formula_text(data["I1339"]) == formula_text(data["I2"])
    assert formula_text(data["J1339"]) == formula_text(data["J2"])


def test_no_check_labels_in_cached_derived_columns(wb_values):
    ws = wb_values["Data"]
    labels = set()
    for r in range(2, 1340):
        labels.add(ws.cell(row=r, column=8).value)
        labels.add(ws.cell(row=r, column=9).value)
    assert "Check" not in labels
    assert labels <= {"North", "South", "East", "West"}


# ------------------------------------------------------------ Analysis sheet
def _section_values(wb_values, prefix, label):
    r = analysis_row(wb_values, prefix, label)
    ana = wb_values["Analysis"]
    return {
        "n": ana.cell(row=r, column=2).value,
        "share": ana.cell(row=r, column=3).value,
        "total": ana.cell(row=r, column=4).value,
        "avg_charges": ana.cell(row=r, column=5).value,
        "avg_bmi": ana.cell(row=r, column=6).value,
        "smoker_share": ana.cell(row=r, column=7).value,
    }


def _assert_group(wb_values, prefix, label, exp):
    got = _section_values(wb_values, prefix, label)
    assert got["n"] == exp["n"]
    assert close(got["total"], exp["total"], MONEY_TOL)
    assert close(got["avg_charges"], exp["avg_charges"])
    assert close(got["avg_bmi"], exp["avg_bmi"])


@pytest.mark.parametrize("label", ["northeast", "northwest", "southeast", "southwest"])
def test_analysis_by_region(wb_values, expected, label):
    _assert_group(wb_values, "1 -", label, expected.by_region[label])


@pytest.mark.parametrize("label", ["North", "South"])
def test_analysis_north_south(wb_values, expected, label):
    _assert_group(wb_values, "2 -", label, expected.by_ns[label])


@pytest.mark.parametrize("label", ["East", "West"])
def test_analysis_east_west(wb_values, expected, label):
    _assert_group(wb_values, "3 -", label, expected.by_ew[label])


@pytest.mark.parametrize("label", ["Under 20", "20 to 30", "Over 30"])
def test_analysis_bmi_groups(wb_values, expected, label):
    _assert_group(wb_values, "4 -", label, expected.by_bmi[label])


@pytest.mark.parametrize("label", ["no", "yes"])
def test_analysis_smoker(wb_values, expected, label):
    _assert_group(wb_values, "5 -", label, expected.by_smoker[label])


@pytest.mark.parametrize("label", ["female", "male"])
def test_analysis_sex(wb_values, expected, label):
    _assert_group(wb_values, "7 -", label, expected.by_sex[label])


@pytest.mark.parametrize("label", [0, 1, 2, 3, 4, 5])
def test_analysis_children(wb_values, expected, label):
    _assert_group(wb_values, "8 -", int(label), expected.by_children[str(label)])


def test_matrix_obese_smokers(wb_values, expected):
    exp = expected.smoker_bmi[("yes", "Over 30")]
    ana = wb_values["Analysis"]
    # counts table: band rows under section 6; averages table below it
    from validate_workbook import section_data_rows
    count_rows = section_data_rows(ana, "6 -")
    assert ana.cell(row=count_rows["Over 30"], column=3).value == exp["n"] == 144
    avg_label = next(r for r in range(1, ana.max_row + 1)
                     if ana.cell(row=r, column=1).value == "Average charges ($)")
    got = ana.cell(row=avg_label + 4, column=3).value  # Over 30 is the 3rd avg row
    assert close(got, exp["avg_charges"])  # 41,692.81
    assert close(got, 41692.81, MONEY_TOL)


def test_matrix_non_smoker_over30_average(wb_values, expected):
    ana = wb_values["Analysis"]
    avg_label = next(r for r in range(1, ana.max_row + 1)
                     if ana.cell(row=r, column=1).value == "Average charges ($)")
    got = ana.cell(row=avg_label + 4, column=2).value
    assert close(got, expected.smoker_bmi[("no", "Over 30")]["avg_charges"])


def test_reconciliation_checks_all_pass(wb_values):
    ana = wb_values["Analysis"]
    statuses = []
    for r in range(1, ana.max_row + 1):
        v = ana.cell(row=r, column=1).value
        if isinstance(v, str) and v.startswith("9 -"):
            statuses = [ana.cell(row=rr, column=6).value
                        for rr in range(r + 1, ana.max_row + 1)
                        if ana.cell(row=rr, column=6).value in ("PASS", "FAIL")]
            break
    assert statuses == ["PASS"] * 9


# --------------------------------------------------------------- Dashboard
def test_dashboard_kpis(wb_values, expected, raw_rows):
    dash = wb_values["Dashboard"]
    total = sum(r["Charges"] for r in raw_rows)
    assert dash["A6"].value == 1338
    assert close(dash["C6"].value, total, MONEY_TOL)
    assert close(dash["E6"].value, total / len(raw_rows))
    assert dash["I6"].value == expected.by_smoker["yes"]["n"]


def test_headline_cards(wb_values, expected):
    dash = wb_values["Dashboard"]
    assert close(dash["A11"].value, expected.by_smoker["no"]["avg_charges"])   # 8,434.27
    assert close(dash["E11"].value, expected.by_smoker["yes"]["avg_charges"])  # 32,050.23
    assert close(dash["I11"].value, expected.smoker_bmi[("yes", "Over 30")]["avg_charges"])


def test_explorer_defaults(wb_values, expected):
    dash = wb_values["Dashboard"]
    exp = expected.by_bmi["Over 30"]
    assert dash["I16"].value == exp["n"]
    assert close(dash["I17"].value, exp["share"], 1e-9)
    assert close(dash["I19"].value, exp["avg_charges"])
    assert close(dash["I20"].value, exp["avg_bmi"])
    assert close(dash["I21"].value, exp["smoker_share"], 1e-9)


def test_explorer_formulas_and_named_ranges(wb_formulas):
    f = formula_text(wb_formulas["Dashboard"]["I16"])
    assert "INDEX" in f and "MATCH" in f and "Calc" in f
    for key in ("Region", "NorthSouth", "EastWest", "BMIGroup", "Smoker", "Sex", "Children"):
        assert f"dim_{key}" in wb_formulas.defined_names


def test_dashboard_validations(wb_formulas):
    dv = " | ".join(str(d.formula1) for d in wb_formulas["Dashboard"].data_validations.dataValidation)
    assert "INDIRECT" in dv and "dim_" in dv
    assert "BMI Group" in dv


def test_data_validations(wb_formulas):
    dv = " | ".join(str(d.formula1) for d in wb_formulas["Data"].data_validations.dataValidation)
    assert "female" in dv and "yes" in dv and "northeast" in dv


# ------------------------------------------------------------ pivots/charts
def test_pivot_parts_and_cached_values(wb_values, expected, raw_rows):
    with zipfile.ZipFile(WORKBOOK) as z:
        pivots = [n for n in z.namelist() if re.fullmatch(r"xl/pivotTables/pivotTable\d+\.xml", n)]
    assert len(pivots) == 4
    piv = wb_values["Pivot Tables"]
    assert piv["B4"].value == expected.by_ns["North"]["n"]
    assert piv["B28"].value == 1338
    assert close(piv["C28"].value, sum(r["Charges"] for r in raw_rows), MONEY_TOL)
    assert close(piv["E27"].value, expected.smoker_bmi[("yes", "Over 30")]["avg_charges"])


def test_charts_clustered_with_zero_axis():
    with zipfile.ZipFile(WORKBOOK) as z:
        charts = [n for n in z.namelist() if re.fullmatch(r"xl/charts/chart\d+\.xml", n)]
        assert len(charts) == 3
        for part in charts:
            text = z.read(part).decode("utf-8")
            assert 'grouping val="clustered"' in text
            assert '<c:min val="0"/>' in text


def test_print_setup_fit_to_page():
    with zipfile.ZipFile(WORKBOOK) as z:
        wb_text = z.read("xl/workbook.xml").decode("utf-8")
        assert "Dashboard" in wb_text
        # Dashboard sheet part carries fitToWidth=1/fitToHeight=1; find via rels map order is
        # overkill here - assert at least one sheet part is fitted 1x1 landscape A3.
        found = False
        for name in z.namelist():
            if re.fullmatch(r"xl/worksheets/sheet\d+\.xml", name):
                text = z.read(name).decode("utf-8")
                if 'fitToWidth="1"' in text and 'fitToHeight="1"' in text and 'paperSize="8"' in text:
                    found = True
        assert found


def test_no_cached_error_values(wb_values):
    for ws in wb_values.worksheets:
        for row in ws.iter_rows():
            for cell in row:
                assert not (isinstance(cell.value, str) and cell.value.startswith("#")), \
                    f"{ws.title}!{cell.coordinate} = {cell.value}"
