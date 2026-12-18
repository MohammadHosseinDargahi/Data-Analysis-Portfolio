#!/usr/bin/env python3
"""Validate the finished workbook without needing Microsoft Excel.

Checks, using openpyxl only:

* sheet/tab structure, tables, hidden helper sheet and columns,
* freeze panes on every sheet,
* Persian font and Persian number formats on sampled cells,
* XLOOKUP / sales formula coverage and shape,
* independent recomputation from the raw columns (totals, keys,
  relationships, examples and the seven report aggregates).

Exit code 0 means every check passed.  Run against the Excel-saved
workbook for the strongest result (cached values are then present);
against a freshly Python-built workbook the same structural checks
run and cached-value comparisons are skipped where Excel has not
calculated yet.

Usage::

    python scripts/validate_workbook.py [path-to-workbook.xlsx]
"""

from __future__ import annotations

import argparse
import re
import sys
from collections import defaultdict
from datetime import date, datetime
from pathlib import Path

from openpyxl import load_workbook

GUIDE = "راهنما"
EXPECTED_SHEETS = [
    "Dashboard", GUIDE, "Quarterly", "Monthly", "Product Rank",
    "Category Rank", "Customer Rank", "Category Quarter",
    "Category Month", "Category", "Product", "OrderDetails", "Orders",
    "Price Review", "Data Validation", "Metrics",
]
EXPECTED_FREEZE = {
    "Dashboard": "A8", GUIDE: "A4", "Quarterly": "B7", "Monthly": "B7",
    "Product Rank": "B7", "Category Rank": "B7", "Customer Rank": "B7",
    "Category Quarter": "B7", "Category Month": "B7", "Category": "A2",
    "Product": "A2", "Orders": "A2", "OrderDetails": "C2",
    "Price Review": "A4", "Data Validation": "A4", "Metrics": "A2",
}
FA_FORMAT_RE = re.compile(r"\[\$-(fa-IR,16|160429)\]")
TOL = 1e-6


def formula_text(cell) -> str:
    value = cell.value
    return getattr(value, "text", value) or ""


class Report:
    def __init__(self):
        self.failures: list[str] = []
        self.passes = 0

    def check(self, ok: bool, label: str, detail: str = "") -> None:
        status = "PASS" if ok else "FAIL"
        suffix = f" — {detail}" if detail else ""
        print(f"[{status}] {label}{suffix}")
        if ok:
            self.passes += 1
        else:
            self.failures.append(label)

    def summary(self) -> int:
        print(f"\n{self.passes} passed, {len(self.failures)} failed")
        return 1 if self.failures else 0


def load_tables(wb):
    def rows(sheet):
        ws = wb[sheet]
        headers = [c.value for c in ws[1]]
        data = []
        for row in ws.iter_rows(min_row=2, values_only=True):
            if any(v is not None for v in row):
                data.append(dict(zip(headers, row)))
        return data

    return rows("Category"), rows("Product"), rows("Orders"), rows("OrderDetails")


def recompute(categories, products, orders, details):
    """Independent recomputation from raw columns only."""
    order_by_id = {o["OrderID"]: o for o in orders}
    product_by_id = {p["ProductID"]: p for p in products}
    category_by_id = {c["ID"]: c for c in categories}
    enriched = []
    for d in details:
        order = order_by_id[d["OrderID"]]
        product = product_by_id[d["ProductID"]]
        category_name = category_by_id[product["CategoryID"]]["CategoryName"]
        sales = d["UnitPrice"] * d["Quantity"] * (1 - d["Discount"])
        order_date = order["OrderDate"]
        month = f"{order_date.year:04d}-{order_date.month:02d}"
        quarter = f"{order_date.year} Q{(order_date.month - 1) // 3 + 1}"
        enriched.append({
            **d, "Customer": order["CustomerID"], "OrderDate": order_date,
            "Sales": sales, "CategoryName": category_name,
            "ProductName": product["ProductName"], "Month": month,
            "Quarter": quarter,
        })
    return enriched


def aggregate(enriched, *keys):
    totals = defaultdict(float)
    for row in enriched:
        totals[tuple(row[k] for k in keys)] += row["Sales"]
    return totals


def main() -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    root = Path(__file__).resolve().parent.parent
    parser.add_argument("workbook", nargs="?", type=Path,
                        default=root / "Northwind_Sales_Analytics.xlsx")
    args = parser.parse_args()
    path: Path = args.workbook
    report = Report()
    print(f"Validating {path}\n")

    wb = load_workbook(path, data_only=False)
    wb_values = load_workbook(path, data_only=True)

    # --- Structure -------------------------------------------------------
    report.check(wb.sheetnames == EXPECTED_SHEETS, "sheet order and names",
                 ", ".join(wb.sheetnames))
    report.check(wb["Metrics"].sheet_state == "hidden", "Metrics helper sheet hidden")
    details_ws = wb["OrderDetails"]
    report.check(bool(details_ws.column_dimensions["K"].hidden)
                 and bool(details_ws.column_dimensions["L"].hidden),
                 "OrderDetails helper columns K/L hidden")
    for sheet, expected in EXPECTED_FREEZE.items():
        actual = str(wb[sheet].freeze_panes or "")
        report.check(actual == expected, f"freeze panes {sheet}", f"{actual or '(none)'} == {expected}")
    tables = {}
    for sheet in ("Category", "Product", "Orders", "OrderDetails"):
        for table in wb[sheet].tables.values():
            tables[table.name] = table.ref
    report.check(tables.get("Categories") == "A1:C9", "Categories table", str(tables.get("Categories")))
    report.check(tables.get("Products") == "A1:G78", "Products table", str(tables.get("Products")))
    report.check(tables.get("Orders") == "A1:C831", "Orders table", str(tables.get("Orders")))
    report.check(tables.get("OrderDetails") == "A1:L2156", "OrderDetails table", str(tables.get("OrderDetails")))
    pivot_count = sum(len(ws._pivots) for ws in wb.worksheets)
    chart_count = sum(len(ws._charts) for ws in wb.worksheets)
    report.check(pivot_count == 7, "seven PivotTables", str(pivot_count))
    report.check(chart_count == 12, "twelve charts (7 pivot + 5 dashboard)", str(chart_count))

    # --- Formulas --------------------------------------------------------
    def col_formula_count(sheet, col):
        ws = wb[sheet]
        return sum(1 for c in ws[col][1:] if "XLOOKUP" in str(formula_text(c)).upper())

    report.check("XLOOKUP" in str(formula_text(wb["OrderDetails"]["F2"])).upper(),
                 "OrderDetails.Customer uses XLOOKUP")
    report.check("XLOOKUP" in str(formula_text(wb["OrderDetails"]["G2"])).upper(),
                 "OrderDetails.OrderDate uses XLOOKUP")
    report.check("XLOOKUP" in str(formula_text(wb["Product"]["G2"])).upper(),
                 "Product.CategoryName uses XLOOKUP")
    report.check("XLOOKUP" in str(formula_text(wb["OrderDetails"]["I2"])).upper(),
                 "OrderDetails.CategoryName uses XLOOKUP")
    report.check("=C2*D2*(1-E2)" in str(formula_text(wb["OrderDetails"]["H2"])),
                 "OrderDetails.Sales formula", str(formula_text(wb["OrderDetails"]["H2"])))
    report.check(col_formula_count("OrderDetails", "F") == 2155, "2155 customer lookups")
    report.check(col_formula_count("OrderDetails", "I") == 2155, "2155 category lookups")
    report.check(col_formula_count("Product", "G") == 77, "77 product category lookups")
    bad_refs = []
    for ws in wb.worksheets:
        for cell in ws._cells.values():
            if "#REF!" in str(formula_text(cell)):
                bad_refs.append(f"{ws.title}!{cell.coordinate}")
    report.check(not bad_refs, "no #REF! formulas", "; ".join(bad_refs[:5]))

    # --- Style -----------------------------------------------------------
    def font_of(sheet, coord):
        return wb[sheet][coord].font.name

    def fmt_of(sheet, coord):
        return wb[sheet][coord].number_format or ""

    style_samples = [
        ("Orders", "C2"), ("OrderDetails", "H2"), ("OrderDetails", "G2"),
        ("Dashboard", "B6"), ("Quarterly", "B7"), ("Product", "F2"),
    ]
    for sheet, coord in style_samples:
        report.check(font_of(sheet, coord) == "Vazirmatn",
                     f"font {sheet}!{coord}", str(font_of(sheet, coord)))
    for sheet, coord in style_samples:
        report.check(bool(FA_FORMAT_RE.search(fmt_of(sheet, coord))),
                     f"Persian number format {sheet}!{coord}", fmt_of(sheet, coord))
    report.check(fmt_of("OrderDetails", "E2").endswith("%") and bool(FA_FORMAT_RE.search(fmt_of("OrderDetails", "E2"))),
                 "discount percent format", fmt_of("OrderDetails", "E2"))

    # --- Data (independent recomputation) --------------------------------
    categories, products, orders, details = load_tables(wb_values)
    report.check(len(categories) == 8, "8 categories", str(len(categories)))
    report.check(len(products) == 77, "77 products", str(len(products)))
    report.check(len(orders) == 830, "830 orders", str(len(orders)))
    report.check(len(details) == 2155, "2155 detail lines", str(len(details)))
    report.check(len({p["ProductID"] for p in products}) == 77, "product IDs unique")
    report.check(len({o["OrderID"] for o in orders}) == 830, "order IDs unique")
    report.check(len({(d["OrderID"], d["ProductID"]) for d in details}) == 2155,
                 "order+product pairs unique")
    order_ids = {o["OrderID"] for o in orders}
    product_ids = {p["ProductID"] for p in products}
    category_ids = {c["ID"] for c in categories}
    report.check(all(d["OrderID"] in order_ids for d in details), "no orphan OrderID")
    report.check(all(d["ProductID"] in product_ids for d in details), "no orphan ProductID")
    report.check(all(p["CategoryID"] in category_ids for p in products), "no orphan CategoryID")
    dates = [o["OrderDate"] for o in orders if isinstance(o["OrderDate"], (date, datetime))]
    report.check(min(dates) == datetime(1996, 7, 4) and max(dates) == datetime(1998, 5, 6),
                 "date range 1996-07-04..1998-05-06", f"{min(dates).date()}..{max(dates).date()}")
    report.check(all(0 <= d["Discount"] <= 0.25 for d in details), "discounts within 0..25%")

    enriched = recompute(categories, products, orders, details)
    total = sum(r["Sales"] for r in enriched)
    report.check(abs(total - 1265793.03828717) < 1e-4, "total net sales",
                 f"{total:,.2f}")

    # Worked example from the source material: order 10248.
    ex = [r for r in enriched if r["OrderID"] == 10248][:3]
    report.check([round(r["Sales"], 2) for r in ex] == [168.0, 98.0, 174.0],
                 "order 10248 line sales 168/98/174",
                 str([round(r["Sales"], 2) for r in ex]))
    report.check(all(r["Customer"] == "VINET" for r in ex), "order 10248 customer VINET")

    # The seven report aggregates.
    by_quarter = aggregate(enriched, "Quarter")
    report.check(abs(by_quarter[("1998 Q1",)] - 298491.5527764279) < 1e-4,
                 "quarterly peak 1998 Q1", f"{by_quarter[('1998 Q1',)]:,.2f}")
    by_month = aggregate(enriched, "Month")
    report.check(abs(by_month[("1998-04",)] - 123798.6824212195) < 1e-4,
                 "monthly peak 1998-04", f"{by_month[('1998-04',)]:,.2f}")
    by_product = aggregate(enriched, "ProductName")
    top_product = max(by_product, key=by_product.get)
    report.check(top_product[0] == "Côte de Blaye" and abs(by_product[top_product] - 141396.7349034484) < 1e-4,
                 "top product", f"{top_product[0]} {by_product[top_product]:,.2f}")
    by_category = aggregate(enriched, "CategoryName")
    top_category = max(by_category, key=by_category.get)
    report.check(top_category[0] == "Beverages" and abs(by_category[top_category] - 267868.1797437187) < 1e-4,
                 "top category", f"{top_category[0]} {by_category[top_category]:,.2f}")
    by_customer = aggregate(enriched, "Customer")
    top_customer = max(by_customer, key=by_customer.get)
    report.check(top_customer[0] == "QUICK" and abs(by_customer[top_customer] - 110277.3048835089) < 1e-4,
                 "top customer", f"{top_customer[0]} {by_customer[top_customer]:,.2f}")
    by_cat_quarter = aggregate(enriched, "CategoryName", "Quarter")
    report.check(abs(by_cat_quarter[("Beverages", "1998 Q1")] - 89606.12) < 0.01,
                 "Beverages 1998 Q1", f"{by_cat_quarter[('Beverages', '1998 Q1')]:,.2f}")
    by_cat_month = aggregate(enriched, "CategoryName", "Month")
    report.check(abs(by_cat_month[("Dairy Products", "1998-04")] - 34679.90) < 0.01,
                 "Dairy Products 1998-04", f"{by_cat_month[('Dairy Products', '1998-04')]:,.2f}")

    # Transaction price vs reference price (the pricing question).
    ref_price = {p["ProductID"]: p["UnitPrice"] for p in products}
    mismatches = sum(1 for d in details if abs(d["UnitPrice"] - ref_price[d["ProductID"]]) > 1e-9)
    report.check(mismatches == 658, "658 lines differ from reference price", str(mismatches))

    # Cached dashboard KPIs, when Excel has calculated the file.
    kpi_sales = wb_values["Dashboard"]["B6"].value
    if isinstance(kpi_sales, (int, float)):
        report.check(abs(kpi_sales - total) < 1e-4, "dashboard KPI net sales (cached)",
                     f"{kpi_sales:,.2f}")
        report.check(wb_values["Dashboard"]["F6"].value == 830, "dashboard KPI distinct orders (cached)")
        report.check(wb_values["Dashboard"]["J6"].value == 89, "dashboard KPI distinct customers (cached)")
    else:
        print("[SKIP] dashboard cached KPIs (open in Excel and save to populate)")

    dv_values = [wb_values["Data Validation"][f"B{r}"].value for r in range(11, 18)]
    if all(isinstance(v, str) for v in dv_values):
        report.check(all(v == "PASS" for v in dv_values), "Data Validation sheet all PASS",
                     ", ".join(dv_values))
    else:
        print("[SKIP] Data Validation cached results (open in Excel and save to populate)")

    # Synthetic-data disclaimer present in the guide sheet.
    guide_text = " ".join(
        str(c.value) for row in wb[GUIDE].iter_rows() for c in row if c.value
    )
    report.check("مصنوعی" in guide_text and "synthetic" in guide_text.lower(),
                 "guide sheet carries synthetic-data disclaimer")

    return report.summary()


if __name__ == "__main__":
    sys.exit(main())
