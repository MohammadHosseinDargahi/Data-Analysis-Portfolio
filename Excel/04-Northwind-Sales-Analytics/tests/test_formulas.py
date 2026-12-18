"""Row-level formula model: XLOOKUP lookups and line sales."""

import pytest


def ftext(cell):
    return str(getattr(cell.value, "text", cell.value) or "")


def test_customer_and_date_lookups(wb):
    ws = wb["OrderDetails"]
    assert "XLOOKUP" in ftext(ws["F2"]).upper()
    assert "Orders!$A$2:$A$831" in ftext(ws["F2"])
    assert "Orders!$B$2:$B$831" in ftext(ws["F2"])
    assert "XLOOKUP" in ftext(ws["G2"]).upper()
    assert "Orders!$C$2:$C$831" in ftext(ws["G2"])


def test_line_sales_formula(wb):
    ws = wb["OrderDetails"]
    assert ftext(ws["H2"]) == "=C2*D2*(1-E2)"
    assert ftext(ws["H2156"]) == "=C2156*D2156*(1-E2156)"


def test_product_category_lookup(wb):
    ws = wb["Product"]
    assert "XLOOKUP" in ftext(ws["G2"]).upper()
    assert "Category!$A$2:$A$9" in ftext(ws["G2"])
    assert "Category!$B$2:$B$9" in ftext(ws["G2"])


def test_detail_category_and_product_lookups(wb):
    ws = wb["OrderDetails"]
    assert "XLOOKUP" in ftext(ws["I2"]).upper()
    assert "Product!$G$2:$G$78" in ftext(ws["I2"])
    assert "XLOOKUP" in ftext(ws["J2"]).upper()
    assert "Product!$B$2:$B$78" in ftext(ws["J2"])


def test_month_quarter_keys(wb):
    ws = wb["OrderDetails"]
    assert 'YEAR(G2)&"-"&RIGHT("0"&MONTH(G2),2)' in ftext(ws["K2"])
    assert 'YEAR(G2)&" Q"&ROUNDUP(MONTH(G2)/3,0)' in ftext(ws["L2"])


@pytest.mark.parametrize("sheet,col,expected", [
    ("OrderDetails", "F", 2155),
    ("OrderDetails", "G", 2155),
    ("OrderDetails", "I", 2155),
    ("OrderDetails", "J", 2155),
    ("Product", "G", 77),
])
def test_lookup_coverage(wb, sheet, col, expected):
    ws = wb[sheet]
    count = sum(1 for c in ws[col][1:] if "XLOOKUP" in ftext(c).upper())
    assert count == expected


def test_sales_formula_coverage(wb):
    ws = wb["OrderDetails"]
    count = sum(1 for c in ws["H"][1:] if ftext(c).startswith("="))
    assert count == 2155


def test_dashboard_kpi_formulas(wb):
    dash = wb["Dashboard"]
    assert ftext(dash["B6"]) == "=SUM(Metrics!B2:B2156)"
    assert ftext(dash["F6"]) == "=SUM(Metrics!C2:C2156)"
    assert ftext(dash["J6"]) == "=SUM(Metrics!D2:D2156)"
    assert ftext(dash["N6"]) == "=IFERROR(B6/F6,0)"
    assert dash["E4"].value == "All"
    validations = list(dash.data_validations.dataValidation)
    assert any("Beverages" in (dv.formula1 or "") for dv in validations)


def test_metrics_helper_formulas(wb):
    ws = wb["Metrics"]
    assert "Dashboard!$E$4" in ftext(ws["A2"])
    assert ftext(ws["B2"]) == "=A2*OrderDetails!H2"


def test_reconciliation_formulas(wb):
    ws = wb["Data Validation"]
    for row in range(11, 18):
        assert "SUM(OrderDetails!H2:H2156)" in ftext(ws.cell(row=row, column=2))


def test_cached_kpis_when_present(wb_values):
    sales = wb_values["Dashboard"]["B6"].value
    if not isinstance(sales, (int, float)):
        pytest.skip("cached values not stored yet (open in Excel and save)")
    assert abs(sales - 1265793.03828717) < 1e-4
    assert wb_values["Dashboard"]["F6"].value == 830
    assert wb_values["Dashboard"]["J6"].value == 89
    assert abs(wb_values["Dashboard"]["N6"].value - 1525.05185335804) < 1e-6


def test_cached_validation_when_present(wb_values):
    values = [wb_values["Data Validation"][f"B{r}"].value for r in range(11, 18)]
    if not all(isinstance(v, str) for v in values):
        pytest.skip("cached values not stored yet (open in Excel and save)")
    assert values == ["PASS"] * 7
