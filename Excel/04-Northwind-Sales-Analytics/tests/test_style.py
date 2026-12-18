"""Presentation layer: Persian font, Persian number formats, charts."""

import re

FA_RE = re.compile(r"\[\$-(fa-IR,16|160429)\]")


def test_font_samples(wb):
    samples = [
        ("Dashboard", "B2"), ("Dashboard", "B6"), ("Orders", "C2"),
        ("OrderDetails", "H2"), ("OrderDetails", "A2"),
        ("Quarterly", "B7"), ("Product", "F2"), ("راهنما", "A1"),
    ]
    for sheet, coord in samples:
        assert wb[sheet][coord].font.name == "Vazirmatn", (sheet, coord)


def test_persian_number_formats(wb):
    samples = [
        ("Dashboard", "B6"), ("Dashboard", "F6"), ("Dashboard", "N6"),
        ("Orders", "A2"), ("Orders", "C2"),
        ("OrderDetails", "C2"), ("OrderDetails", "D2"),
        ("OrderDetails", "E2"), ("OrderDetails", "G2"), ("OrderDetails", "H2"),
        ("Product", "F2"), ("Category", "A2"),
        ("Quarterly", "B7"), ("Monthly", "B7"), ("Category Rank", "B7"),
    ]
    for sheet, coord in samples:
        fmt = wb[sheet][coord].number_format or ""
        assert FA_RE.search(fmt), (sheet, coord, fmt)


def test_date_format_is_persian_calendar_format(wb):
    fmt = wb["Orders"]["C2"].number_format or ""
    assert FA_RE.search(fmt)
    assert "yyyy" in fmt and "dd" in fmt


def test_discount_format_is_percent(wb):
    fmt = wb["OrderDetails"]["E2"].number_format or ""
    assert fmt.endswith("%")
    assert FA_RE.search(fmt)


def test_pivot_data_field_format_is_persian(wb):
    """Pivot value fields carry the Persian format after Refresh All."""
    for ws in wb.worksheets:
        for pivot in ws._pivots:
            data_fields = pivot.dataFields
            if hasattr(data_fields, "dataField"):
                data_fields = data_fields.dataField
            for df in data_fields:
                assert df.numFmtId not in (None, 0, 4), (ws.title, pivot.name)


def test_rank_charts_label_every_bar():
    """Product/customer rank PivotCharts must not skip category labels."""
    import zipfile

    from conftest import workbook_path

    with zipfile.ZipFile(workbook_path()) as zf:
        for name in zf.namelist():
            if not name.startswith("xl/charts/"):
                continue
            text = zf.read(name).decode("utf-8", "ignore")
            if "NorthwindPivot3" in text or "NorthwindPivot5" in text:
                skips = re.findall(r"tickLblSkip[^>]*", text)
                # Excel may normalise the element away (auto = 1 here);
                # an explicit skip of 1 is also acceptable.
                assert all('val="1"' in s for s in skips), (name, skips)


def test_dashboard_charts_have_persian_axis_format():
    import zipfile

    from conftest import workbook_path

    with zipfile.ZipFile(workbook_path()) as zf:
        found = False
        for name in zf.namelist():
            if name.startswith("xl/charts/"):
                text = zf.read(name).decode("utf-8", "ignore")
                if 'formatCode="[$-fa-IR,16]0,&quot;k&quot;"' in text or \
                   'formatCode="[$-160429]0,&quot;k&quot;"' in text:
                    found = True
        assert found
