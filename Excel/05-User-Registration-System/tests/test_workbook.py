"""Structural tests for the generated ``User_Registration_Form.xlsx`` workbook."""
from __future__ import annotations

import re
import zipfile

import pytest
from openpyxl import load_workbook
from openpyxl.chart import BarChart, DoughnutChart

import build_workbook as bw
from sample_data import load_provinces


@pytest.fixture(scope="module")
def workbook_path(tmp_path_factory):
    out = tmp_path_factory.mktemp("workbook") / "User_Registration_Form.xlsx"
    return bw.build(out)


@pytest.fixture(scope="module")
def wb(workbook_path):
    workbook = load_workbook(workbook_path)
    yield workbook
    workbook.close()


# --------------------------------------------------------------------------- #
# Workbook level
# --------------------------------------------------------------------------- #
def test_sheet_order_visibility_and_rtl(wb):
    assert wb.sheetnames == [bw.SHEET_DASH, bw.SHEET_DATA, bw.SHEET_LISTS, bw.SHEET_GUIDE, bw.SHEET_CALC]
    assert wb.active.title == bw.SHEET_DASH
    assert wb[bw.SHEET_CALC].sheet_state == "hidden"
    for name in (bw.SHEET_DASH, bw.SHEET_DATA, bw.SHEET_LISTS, bw.SHEET_GUIDE):
        assert wb[name].sheet_view.rightToLeft is True
    assert wb[bw.SHEET_DASH].sheet_view.showGridLines is False
    assert wb.calculation.fullCalcOnLoad is True


def test_defined_names(wb):
    assert "RefYear" in wb.defined_names
    assert "Capacity" in wb.defined_names
    assert wb.defined_names["RefYear"].attr_text == f"{bw.L}!$Q$2"
    assert wb.defined_names["Capacity"].attr_text == f"{bw.L}!$Q$3"


def test_document_properties(wb):
    assert wb.properties.title == "سامانه ثبت‌نام کاربران"
    assert wb.properties.creator == "User Registration Workbook"
    assert wb.properties.category == "User Registration"


# --------------------------------------------------------------------------- #
# ثبت‌نام (data sheet)
# --------------------------------------------------------------------------- #
def test_data_helper_columns_are_hidden(wb):
    ws = wb[bw.SHEET_DATA]
    for col in ("N", "O", "P"):
        assert ws.column_dimensions[col].hidden is True, col
    for col in ("A", "B", "C", "D", "E", "F", "G", "H", "I", "J", "K", "L", "M", "Q"):
        assert not ws.column_dimensions[col].hidden, col
    # the status column Q is the last visible column of the table
    assert ws.column_dimensions["Q"].hidden is False


def test_data_table_layout_and_sample_rows(wb):
    ws = wb[bw.SHEET_DATA]
    assert set(ws.tables) == {"tblUsers"}
    assert ws.tables["tblUsers"].ref == "A1:Q301"
    assert ws.freeze_panes == "B2"
    assert [ws.cell(row=1, column=col).value for col in range(1, 18)] == bw.HEADERS

    filled = [row for row in range(2, 302) if ws.cell(row=row, column=2).value not in (None, "")]
    assert filled == list(range(2, 122))  # 120 sample records
    assert all(ws.cell(row=122, column=col).value in (None, "") for col in range(2, 12))
    # formula-only cells keep working on empty template rows
    for ref in ("A122", "L122", "M122", "N122", "O122", "P122", "Q122"):
        assert str(ws[ref].value).startswith("="), ref
    for ref in ("A301", "L301", "Q301"):
        assert str(ws[ref].value).startswith("="), ref


def test_data_cell_types_and_number_formats(wb):
    ws = wb[bw.SHEET_DATA]
    for row in range(2, 122):
        assert isinstance(ws[f"B{row}"].value, str)
        assert isinstance(ws[f"D{row}"].value, str) and len(ws[f"D{row}"].value) == 11
        assert isinstance(ws[f"E{row}"].value, str) and len(ws[f"E{row}"].value) == 10
        assert ws[f"F{row}"].value in ("مرد", "زن")
        assert isinstance(ws[f"I{row}"].value, int)
        assert isinstance(ws[f"J{row}"].value, int)
        assert isinstance(ws[f"K{row}"].value, int)
    for col in ("B", "C", "D", "E", "F", "G", "H"):
        assert ws[f"{col}2"].number_format == "@", col
        assert ws[f"{col}301"].number_format == "@", col
    for col in ("I", "J", "K"):
        assert ws[f"{col}2"].number_format == "0", col
        assert ws[f"{col}301"].number_format == "0", col


def test_data_formulas(wb):
    ws = wb[bw.SHEET_DATA]
    assert ws["A2"].value == '=IF(COUNTA($B2:$K2)=0,"",ROW()-1)'
    expected_l2 = (
        '=IF(COUNTA($I2:$K2)<3,"",'
        '_xlfn.TEXTJOIN("/",TRUE,$I2,TEXT($J2,"00"),TEXT($K2,"00")))'
    )
    assert ws["L2"].value == expected_l2
    assert '_xlfn.TEXTJOIN("/",TRUE,$I301' in ws["L301"].value
    assert ws["M2"].value == '=IF($I2="","",RefYear-$I2)'
    # helper checks reference the correct input cells
    assert ws["N2"].value.startswith('=IF($E2="","",IF(') and "SUMPRODUCT" in ws["N2"].value
    assert ws["O2"].value.startswith('=IF($D2="","",IF(') and 'LEFT($D2,3)="099"' in ws["O2"].value
    assert ws["P2"].value.startswith('=IF(COUNTA($I2:$K2)=0,"",IF(') and "RefYear" in ws["P2"].value
    assert "COUNTBLANK($B2:$K2)>0" in ws["Q2"].value
    assert 'LEFT($N2,1)="✓"' in ws["Q2"].value
    assert 'IF(AND(LEFT($N2,1)="✓",LEFT($O2,1)="✓",LEFT($P2,1)="✓"),"معتبر","نیازمند اصلاح")' in ws["Q2"].value


def test_data_validations_cover_all_input_columns(wb):
    ws = wb[bw.SHEET_DATA]
    dvs = ws.data_validations.dataValidation
    assert len(dvs) == 10
    by_range = {str(dv.sqref): dv for dv in dvs}
    expected_ranges = [f"{col}2:{col}301" for col in "BCDEFGHIJK"]
    assert set(by_range) == set(expected_ranges)

    for dv in dvs:
        assert dv.showErrorMessage is True
        assert dv.errorStyle == "stop"
        assert dv.allow_blank is True
        assert dv.promptTitle and dv.errorTitle
        assert len(dv.formula1) <= 255  # Excel hard limit

    def get(col):
        return by_range[f"{col}2:{col}301"]

    assert get("B").type == "custom" and get("B").formula1 == "AND(ISTEXT(B2),LEN(B2)<=20)"
    assert get("C").type == "custom" and get("C").formula1 == "AND(ISTEXT(C2),LEN(C2)<=30)"
    assert get("D").type == "custom"
    assert "LEN(D2)=11" in get("D").formula1
    assert 'LEFT(D2,3)="090"' in get("D").formula1
    assert 'LEFT(D2,3)="099"' in get("D").formula1
    assert get("E").type == "custom" and get("E").formula1 == 'LEFT(N2,1)="✓"'

    assert get("F").type == "list" and get("F").formula1 == f"{bw.L}!$A$2:$A$3"
    assert get("G").type == "list" and get("G").formula1 == f"{bw.L}!$C$2:$C$32"
    assert get("H").type == "list"
    assert get("H").formula1 == (
        f"OFFSET({bw.L}!$F$1,MATCH($G2,{bw.L}!$E:$E,0)-1,0,"
        f"COUNTIF({bw.L}!$E:$E,$G2),1)"
    )
    assert get("I").type == "list" and get("I").formula1 == f"{bw.L}!$L$2:$L$107"
    assert get("J").type == "list" and get("J").formula1 == f"{bw.L}!$J$2:$J$13"
    assert get("K").type == "list" and get("K").formula1 == f"{bw.L}!$N$2:$N$32"


def test_data_comments_and_conditional_formatting(wb):
    ws = wb[bw.SHEET_DATA]
    for ref in ("C1", "D1", "H1", "K1", "L1", "M1", "N1", "O1", "P1", "Q1"):
        assert ws[ref].comment is not None, ref
    phone_note = ws["C1"].comment.text
    assert "09" in phone_note and "۱۱" in phone_note and "090" in phone_note
    id_note = ws["D1"].comment.text
    assert "۱۰" in id_note and "mod 11" in id_note

    rules = [rule for cf in ws.conditional_formatting for rule in cf.rules]
    assert len(rules) == 9
    needle_ranges = {str(cf.sqref) for cf in ws.conditional_formatting}
    assert "Q2:Q301" in needle_ranges
    assert "N2:P301" in needle_ranges


def test_data_sheet_protection(wb):
    ws = wb[bw.SHEET_DATA]
    assert ws.protection.sheet is True
    for row in (2, 150, 301):
        for col in "BCDEFGHIJK":
            assert ws[f"{col}{row}"].protection.locked is False, f"{col}{row}"
        for col in ("A", "L", "M", "N", "O", "P", "Q"):
            assert ws[f"{col}{row}"].protection.locked is True, f"{col}{row}"
    assert ws["B1"].protection.locked is True
    # allowed user actions: format, sort, filter, insert rows/columns
    assert ws.protection.autoFilter is False
    assert ws.protection.sort is False
    assert ws.protection.formatCells is False
    assert ws.protection.insertRows is False
    assert ws.protection.deleteRows is True
    for name in (bw.SHEET_DASH, bw.SHEET_LISTS, bw.SHEET_GUIDE, bw.SHEET_CALC):
        assert wb[name].protection.sheet is True, name


# --------------------------------------------------------------------------- #
# لیست‌ها (lists)
# --------------------------------------------------------------------------- #
def test_lists_tables_and_dropdown_sources(wb):
    ws = wb[bw.SHEET_LISTS]
    assert set(ws.tables) == {"tblGender", "tblProvince", "tblCities", "tblMonth", "tblYear", "tblDay"}
    assert [ws["A2"].value, ws["A3"].value] == ["مرد", "زن"]

    provinces = [ws[f"C{row}"].value for row in range(2, 33)]
    assert len(provinces) == 31
    assert provinces == list(load_provinces())  # same order as data/provinces_cities.csv
    assert "یزد" in provinces and "تهران" in provinces
    assert ws["C33"].value is None

    assert [ws[f"J{row}"].value for row in range(2, 14)] == list(range(1, 13))
    assert [ws[f"N{row}"].value for row in range(2, 33)] == list(range(1, 32))
    years = [ws[f"L{row}"].value for row in range(2, 108)]
    assert years == list(range(1300, 1406))  # 106 values, 1300..1405
    assert ws["L108"].value is None
    assert ws["Q2"].value == "=YEAR(TODAY())-621"
    assert ws["Q3"].value == 300


def test_lists_cities_are_grouped_by_province(wb):
    ws = wb[bw.SHEET_LISTS]
    provinces = load_provinces()
    rows = [(ws[f"E{row}"].value, ws[f"F{row}"].value) for row in range(2, 1134)]
    assert len(rows) == 1132
    assert ws["E1134"].value is None

    block_order: list[str] = []
    for province, _city in rows:
        if not block_order or block_order[-1] != province:
            block_order.append(province)
    # each province appears in exactly one contiguous block, in the same order as column C
    assert block_order == list(provinces)
    assert block_order == [ws[f"C{row}"].value for row in range(2, 33)]

    # and every block holds exactly the expected cities
    cursor = 0
    for province, cities in provinces.items():
        block = rows[cursor:cursor + len(cities)]
        assert [p for p, _ in block] == [province] * len(cities)
        assert [c for _, c in block] == cities
        cursor += len(cities)


# --------------------------------------------------------------------------- #
# محاسبات (hidden calculations)
# --------------------------------------------------------------------------- #
def test_calc_sheet_blocks(wb):
    ws = wb[bw.SHEET_CALC]
    d, l = bw.D, bw.L
    assert ws["A2"].value == f"={l}!C2"
    assert ws["A32"].value == f"={l}!C32"
    assert ws["B2"].value == f"=COUNTIF({d}!$G$2:$G$301,$A2)"
    assert ws["C2"].value == "=B2+ROW()/100000"
    for row in range(2, 12):
        assert "LARGE($C$2:$C$32,12-ROW())" in ws[f"E{row}"].value
        assert f"=IFERROR(LARGE($B$2:$B$32,12-ROW()),0)" == ws[f"F{row}"].value

    assert (ws["H2"].value, ws["H3"].value) == ("مرد", "زن")
    assert ws["I2"].value == f"=COUNTIF({d}!$F$2:$F$301,$H2)"
    assert ws["I3"].value == f"=COUNTIF({d}!$F$2:$F$301,$H3)"

    assert [ws[f"K{row}"].value for row in range(2, 7)] == [
        "زیر ۲۰", "۲۰ تا ۲۹", "۳۰ تا ۳۹", "۴۰ تا ۴۹", "۵۰ سال و بیشتر",
    ]
    assert ws["L2"].value == f"=COUNTIFS({d}!$M$2:$M$301,\">=0\",{d}!$M$2:$M$301,\"<20\")"
    assert ws["L6"].value == f"=COUNTIFS({d}!$M$2:$M$301,\">=50\")"

    assert (ws["N2"].value, ws["N3"].value) == ("ثبت‌شده", "ظرفیت خالی")
    assert ws["O2"].value == f"=COUNTA({d}!$B$2:$B$301)"
    assert ws["O3"].value == "=MAX(0,Capacity-O2)"

    assert (ws["Q2"].value, ws["Q3"].value, ws["Q4"].value) == ("معتبر", "ناقص", "نیازمند اصلاح")
    for row in range(2, 5):
        assert ws[f"R{row}"].value == f"=COUNTIF({d}!$Q$2:$Q$301,$Q{row})"

    assert "SUMPRODUCT" in ws["U2"].value and f"{d}!$E$2:$E$301" in ws["U2"].value
    assert "SUMPRODUCT" in ws["U3"].value


# --------------------------------------------------------------------------- #
# داشبورد (dashboard)
# --------------------------------------------------------------------------- #
def test_dashboard_kpi_cards(wb):
    ws = wb[bw.SHEET_DASH]
    d, c = bw.D, bw.C
    assert ws["B1"].value == "داشبورد ثبت‌نام کاربران"
    labels = [ws[f"{col}4"].value for col in ("B", "D", "F", "H", "J", "L")]
    assert labels == [
        "کل ثبت‌نام‌ها", "رکوردهای معتبر", "نرخ اعتبار", "میانگین سن", "بیشترین استان", "کد ملی تکراری",
    ]
    assert ws["B5"].value == f"=COUNTA({d}!$B$2:$B$301)"
    assert ws["D5"].value == f'=COUNTIF({d}!$Q$2:$Q$301,"معتبر")'
    assert ws["F5"].value == "=IFERROR(D5/B5,0)"
    assert ws["H5"].value == f"=IFERROR(ROUND(AVERAGE({d}!$M$2:$M$301),1),0)"
    assert ws["J5"].value == f'=IFERROR({c}!$E$11,"—")'
    assert ws["L5"].value == (
        f'=SUMPRODUCT(({d}!$E$2:$E$301<>"")*'
        f'(COUNTIF({d}!$E$2:$E$301,{d}!$E$2:$E$301)>1))'
    )
    assert ws["F5"].number_format == "0.0%"
    assert ws["B5"].number_format == "#,##0"
    merged = {str(rng) for rng in ws.merged_cells.ranges}
    for ref in ("B1:M1", "B2:M2", "B4:C4", "B5:C6", "L5:M6", "B32:M32", "B36:M36"):
        assert ref in merged, ref


def test_dashboard_charts(wb):
    ws = wb[bw.SHEET_DASH]
    charts = ws._charts
    assert len(charts) == 4
    bar, gender, age, capacity = charts
    assert isinstance(bar, BarChart) and bar.type == "bar"
    assert isinstance(gender, DoughnutChart)
    assert isinstance(age, BarChart) and age.type == "col"
    assert isinstance(capacity, DoughnutChart)

    calc = f"'{bw.SHEET_CALC}'"
    assert bar.series[0].val.numRef.f == f"{calc}!$F$2:$F$11"

    def category_ref(chart):
        # openpyxl stores Reference-based categories as numRef (Excel resolves the cell text)
        cat = chart.series[0].cat
        ref = cat.strRef or cat.numRef
        assert ref is not None
        return ref.f

    assert category_ref(bar) == f"{calc}!$E$2:$E$11"
    assert gender.series[0].val.numRef.f == f"{calc}!$I$2:$I$3"
    assert category_ref(gender) == f"{calc}!$H$2:$H$3"
    assert age.series[0].val.numRef.f == f"{calc}!$L$2:$L$6"
    assert category_ref(age) == f"{calc}!$K$2:$K$6"
    assert capacity.series[0].val.numRef.f == f"{calc}!$O$2:$O$3"
    assert category_ref(capacity) == f"{calc}!$N$2:$N$3"

    # the 10 province bars use a navy -> teal gradient
    assert len(bar.series[0].data_points) == 10
    assert len(gender.series[0].data_points) == 2
    assert len(age.series[0].data_points) == 5
    assert len(capacity.series[0].data_points) == 2
    # value-only labels (no series/category names leaking into the chart)
    assert bar.dataLabels.showVal is True and bar.dataLabels.showSerName is False
    assert bar.dataLabels.showCatName is False and bar.dataLabels.showLegendKey is False
    assert gender.dataLabels.showPercent is True and gender.dataLabels.showVal is False


def test_dashboard_guide_footer(wb):
    ws = wb[bw.SHEET_DASH]
    assert ws["B32"].value == "راهنمای سریع"
    for row in range(33, 37):
        text = ws[f"B{row}"].value
        assert text and ("ثبت‌نام" in text or "داشبورد" in text or "لیست‌ها" in text or "کد ملی" in text)


# --------------------------------------------------------------------------- #
# راهنما (guide + live sandbox)
# --------------------------------------------------------------------------- #
def test_guide_sandbox_matches_expectations(wb):
    ws = wb[bw.SHEET_GUIDE]
    live_formulas = []
    expected = []
    for row in range(1, ws.max_row + 1):
        cell_h = ws.cell(row=row, column=8).value
        if isinstance(cell_h, str) and cell_h.startswith("=") and "✓ معتبر" in cell_h:
            live_formulas.append(cell_h)
            expected.append(ws.cell(row=row, column=6).value)

    assert len(live_formulas) == 16
    assert expected.count("✓ معتبر") == 6
    assert expected.count("✗ نامعتبر") == 10
    # 5 phone cases, 5 national-ID cases, 6 date cases – each calling the matching rule
    assert sum("LEFT($C" in f and "REPT(LEFT" in f and '="090"' in f for f in live_formulas) == 5
    assert sum("SUMPRODUCT" in f and "ROW(INDIRECT(" in f for f in live_formulas) == 5
    assert sum("RefYear" in f and "MOD($C" in f for f in live_formulas) == 6
    # expected-column values must all be one of the two badges
    assert set(expected) == {"✓ معتبر", "✗ نامعتبر"}


def test_guide_documents_key_behaviours(wb):
    ws = wb[bw.SHEET_GUIDE]
    text = "\n".join(
        str(cell.value) for row in ws.iter_rows() for cell in row if cell.value is not None
    )
    assert "_xlfn.TEXTJOIN" in text and 'TEXTJOIN("/",TRUE,$I2' in text
    assert "OFFSET" in text and "COUNTIF" in text
    assert "TEXTJOIN" in ws["A1"].value or "راهنما" in ws["A1"].value


def test_guide_contains_synthetic_data_disclaimer(wb):
    ws = wb[bw.SHEET_GUIDE]
    text = "\n".join(
        str(cell.value) for row in ws.iter_rows() for cell in row if cell.value is not None
    )
    assert "سلب مسئولیت" in text
    assert "Synthetic Data" in text
    assert "ساختگی" in text and "تصادفی" in text
    assert "افراد واقعی" in text


# --------------------------------------------------------------------------- #
# Typography (Vazirmatn FD — Persian digits) & standalone project checks
# --------------------------------------------------------------------------- #
def test_workbook_uses_vazirmatn_fd_font_for_persian_digits(wb, workbook_path):
    assert bw.DEFAULT_FONT_NAME == "Vazirmatn FD"
    assert bw.FALLBACK_FONT == "Tahoma"
    name = bw.DEFAULT_FONT_NAME
    assert wb._named_styles["Normal"].font.name == name

    fonts = set()
    for ws in wb.worksheets:
        for row in ws.iter_rows():
            for cell in row:
                if cell.value is not None:
                    fonts.add(cell.font.name)
    assert fonts == {name}, fonts

    # every chart uses the same font for titles, axes, labels and legends
    for chart in wb[bw.SHEET_DASH]._charts:
        for paragraph in chart.title.tx.rich.p:
            assert paragraph.pPr.defRPr.latin.typeface == name
        assert chart.dataLabels.txPr.p[0].pPr.defRPr.latin.typeface == name
        if isinstance(chart, DoughnutChart):
            assert chart.legend.txPr.p[0].pPr.defRPr.latin.typeface == name
        else:
            assert chart.x_axis.txPr.p[0].pPr.defRPr.latin.typeface == name
            assert chart.y_axis.txPr.p[0].pPr.defRPr.latin.typeface == name

    # the workbook theme (chart defaults, new cells/tables) points at Vazirmatn FD too
    with zipfile.ZipFile(workbook_path) as archive:
        theme = archive.read("xl/theme/theme1.xml").decode("utf-8")
    assert re.findall(r'<a:(?:major|minor)Font>\s*<a:latin typeface="([^"]*)"', theme) == [name, name]


def test_resolve_font_name_prefers_requested_then_fallback(monkeypatch):
    requested = bw.DEFAULT_FONT_NAME
    assert requested == "Vazirmatn FD"
    monkeypatch.setattr(bw, "is_font_installed", lambda name: True)
    assert bw.resolve_font_name(requested, "Tahoma") == requested
    monkeypatch.setattr(bw, "is_font_installed", lambda name: False)
    assert bw.resolve_font_name(requested, "Tahoma") == "Tahoma"
    monkeypatch.setattr(bw, "is_font_installed", lambda name: None)  # e.g. Linux CI
    assert bw.resolve_font_name(requested, "Tahoma") == requested


def test_build_can_force_fallback_font(tmp_path):
    out = tmp_path / "tahoma.xlsx"
    bw.build(out, font_name="Tahoma")
    forced = load_workbook(out)
    try:
        assert forced._named_styles["Normal"].font.name == "Tahoma"
        assert forced[bw.SHEET_DATA]["B1"].font.name == "Tahoma"
        with zipfile.ZipFile(out) as archive:
            theme = archive.read("xl/theme/theme1.xml").decode("utf-8")
        assert 'typeface="Tahoma"' in theme and 'typeface="Vazirmatn FD"' not in theme
    finally:
        forced.close()
    # the module-level font is resolved again on the next default build
    fresh = tmp_path / "fresh.xlsx"
    bw.build(fresh)
    reopened = load_workbook(fresh)
    try:
        assert reopened[bw.SHEET_DATA]["B1"].font.name == bw.resolve_font_name(bw.DEFAULT_FONT_NAME, "Tahoma")
    finally:
        reopened.close()


def test_project_is_standalone_without_educational_references(wb):
    chunks = [
        wb.properties.title or "", wb.properties.subject or "", wb.properties.creator or "",
        wb.properties.description or "", wb.properties.category or "", wb.properties.keywords or "",
    ]
    for ws in wb.worksheets:
        for row in ws.iter_rows():
            for cell in row:
                if isinstance(cell.value, str):
                    chunks.append(cell.value)
                if cell.comment is not None:
                    chunks.append(cell.comment.text)
                    chunks.append(cell.comment.author)
    blob = "\n".join(chunks)
    # Escaped so this test file itself stays free of the literal phrases.
    forbidden = (
        "\u062a\u0645\u0631\u06cc\u0646",                                    # training task
        "\u062f\u0648\u0631\u0647 \u062c\u0627\u0645\u0639",                 # comprehensive program
        "\u062a\u062d\u0644\u06cc\u0644\u200c\u06af\u0631 \u062f\u0627\u062f\u0647",
        "\u062a\u062d\u0644\u06cc\u0644\u06af\u0631 \u062f\u0627\u062f\u0647",
        "\u0622\u0645\u0648\u0632\u0634",                                    # education
        "\u0645\u0624\u0633\u0633\u0647",                                    # institute
        "exer" + "cise",
        "cour" + "se",
    )
    for term in forbidden:
        assert term not in blob, term
