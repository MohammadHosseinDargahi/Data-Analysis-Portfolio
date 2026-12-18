"""Workbook structure: sheets, tables, pivots, charts, visibility."""

import re

EXPECTED_SHEETS = [
    "Dashboard", "راهنما", "Quarterly", "Monthly", "Product Rank",
    "Category Rank", "Customer Rank", "Category Quarter",
    "Category Month", "Category", "Product", "OrderDetails", "Orders",
    "Price Review", "Data Validation", "Metrics",
]

EXPECTED_FREEZE = {
    "Dashboard": "A8", "راهنما": "A4", "Quarterly": "B7", "Monthly": "B7",
    "Product Rank": "B7", "Category Rank": "B7", "Customer Rank": "B7",
    "Category Quarter": "B7", "Category Month": "B7", "Category": "A2",
    "Product": "A2", "Orders": "A2", "OrderDetails": "C2",
    "Price Review": "A4", "Data Validation": "A4", "Metrics": "A2",
}


def test_sheet_order_and_names(wb):
    assert wb.sheetnames == EXPECTED_SHEETS


def test_database_tables_preserved(wb):
    tables = {}
    for sheet in ("Category", "Product", "Orders", "OrderDetails"):
        for table in wb[sheet].tables.values():
            tables[table.name] = table.ref
    assert tables == {
        "Categories": "A1:C9",
        "Products": "A1:G78",
        "Orders": "A1:C831",
        "OrderDetails": "A1:L2156",
    }


def test_seven_pivot_tables(wb):
    names = [p.name for ws in wb.worksheets for p in ws._pivots]
    assert names == [f"NorthwindPivot{i}" for i in range(1, 8)]


def test_twelve_charts(wb):
    total = sum(len(ws._charts) for ws in wb.worksheets)
    assert total == 12
    assert len(wb["Dashboard"]._charts) == 5


def test_helper_sheet_and_columns_hidden(wb):
    assert wb["Metrics"].sheet_state == "hidden"
    details = wb["OrderDetails"]
    assert details.column_dimensions["K"].hidden
    assert details.column_dimensions["L"].hidden
    # Helpers are hidden, not deleted: headers remain for the pivots.
    assert details["K1"].value == "Month"
    assert details["L1"].value == "Quarter"


def test_freeze_panes_every_sheet(wb):
    for sheet, expected in EXPECTED_FREEZE.items():
        assert str(wb[sheet].freeze_panes or "") == expected, sheet


def test_no_broken_formula_references(wb):
    bad = []
    for ws in wb.worksheets:
        for cell in ws._cells.values():
            text = getattr(cell.value, "text", cell.value) or ""
            if "#REF!" in str(text):
                bad.append(f"{ws.title}!{cell.coordinate}")
    assert bad == []


def test_guide_sheet_is_persian_with_disclaimer(wb):
    ws = wb["راهنما"]
    assert ws.sheet_view.rightToLeft is True
    text = " ".join(str(c.value) for row in ws.iter_rows() for c in row if c.value)
    assert "مصنوعی" in text
    assert "synthetic" in text.lower()
    links = {
        c.hyperlink.location
        for row in ws.iter_rows(min_row=1, max_row=40)
        for c in row if c.hyperlink and c.hyperlink.location
    }
    assert any("Dashboard" in loc for loc in links)
    assert any("Monthly" in loc for loc in links)


def test_workbook_package_has_no_dated_references():
    """The delivered package must not carry source-file references."""
    import zipfile

    from conftest import workbook_path

    # Tokens are assembled dynamically so this file stays clean itself.
    tokens = [b"Exer" + b"cise", "ت".encode() + "مرین".encode(),
              "تک".encode() + "لیف".encode()]
    with zipfile.ZipFile(workbook_path()) as zf:
        for name in zf.namelist():
            data = zf.read(name)
            # No absolute local paths embedded by Excel on save.
            assert b"absPath" not in data, name
            if name.startswith("xl/charts/"):
                for token in tokens:
                    assert token not in data, (name, token)
