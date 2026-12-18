"""Data quality and independent recomputation of every report total."""

from collections import defaultdict
from datetime import datetime

import pytest


@pytest.fixture(scope="module")
def enriched(tables):
    orders = {o["OrderID"]: o for o in tables["orders"]}
    products = {p["ProductID"]: p for p in tables["products"]}
    cats = {c["ID"]: c for c in tables["categories"]}
    out = []
    for d in tables["details"]:
        order = orders[d["OrderID"]]
        product = products[d["ProductID"]]
        when = order["OrderDate"]
        out.append({
            **d,
            "Customer": order["CustomerID"],
            "OrderDate": when,
            "Sales": d["UnitPrice"] * d["Quantity"] * (1 - d["Discount"]),
            "CategoryName": cats[product["CategoryID"]]["CategoryName"],
            "ProductName": product["ProductName"],
            "Month": f"{when.year:04d}-{when.month:02d}",
            "Quarter": f"{when.year} Q{(when.month - 1) // 3 + 1}",
        })
    return out


def total_by(rows, *keys):
    totals = defaultdict(float)
    for row in rows:
        totals[tuple(row[k] for k in keys)] += row["Sales"]
    return totals


def test_counts(tables):
    assert len(tables["categories"]) == 8
    assert len(tables["products"]) == 77
    assert len(tables["orders"]) == 830
    assert len(tables["details"]) == 2155


def test_primary_keys_unique(tables):
    assert len({c["ID"] for c in tables["categories"]}) == 8
    assert len({p["ProductID"] for p in tables["products"]}) == 77
    assert len({o["OrderID"] for o in tables["orders"]}) == 830
    assert len({(d["OrderID"], d["ProductID"]) for d in tables["details"]}) == 2155


def test_relationships_complete(tables):
    order_ids = {o["OrderID"] for o in tables["orders"]}
    product_ids = {p["ProductID"] for p in tables["products"]}
    category_ids = {c["ID"] for c in tables["categories"]}
    assert all(d["OrderID"] in order_ids for d in tables["details"])
    assert all(d["ProductID"] in product_ids for d in tables["details"])
    assert all(p["CategoryID"] in category_ids for p in tables["products"])
    assert {o["CustomerID"] for o in tables["orders"]} and len({o["CustomerID"] for o in tables["orders"]}) == 89


def test_date_range_and_discount_bounds(tables):
    dates = [o["OrderDate"] for o in tables["orders"]]
    assert min(dates) == datetime(1996, 7, 4)
    assert max(dates) == datetime(1998, 5, 6)
    assert len({(d.year, d.month) for d in dates}) == 23
    assert all(0 <= d["Discount"] <= 0.25 for d in tables["details"])
    assert all(d["Quantity"] > 0 for d in tables["details"])


def test_total_net_sales(enriched):
    assert abs(sum(r["Sales"] for r in enriched) - 1265793.03828717) < 1e-4


def test_worked_example_order_10248(enriched):
    rows = [r for r in enriched if r["OrderID"] == 10248]
    assert [round(r["Sales"], 2) for r in rows[:3]] == [168.0, 98.0, 174.0]
    assert all(r["Customer"] == "VINET" for r in rows)
    assert all(r["OrderDate"] == datetime(1996, 7, 4) for r in rows)


def test_quarterly_report(enriched):
    by_q = total_by(enriched, "Quarter")
    assert len(by_q) == 8
    assert abs(by_q[("1998 Q1",)] - 298491.5527764279) < 1e-4
    assert abs(sum(by_q.values()) - sum(r["Sales"] for r in enriched)) < 1e-6


def test_monthly_report(enriched):
    by_m = total_by(enriched, "Month")
    assert len(by_m) == 23
    assert abs(by_m[("1998-04",)] - 123798.6824212195) < 1e-4


def test_top_product(enriched):
    by_p = total_by(enriched, "ProductName")
    assert len(by_p) == 77
    top = max(by_p, key=by_p.get)
    assert top[0] == "Côte de Blaye"
    assert abs(by_p[top] - 141396.7349034484) < 1e-4


def test_top_category(enriched):
    by_c = total_by(enriched, "CategoryName")
    assert len(by_c) == 8
    top = max(by_c, key=by_c.get)
    assert top[0] == "Beverages"
    assert abs(by_c[top] - 267868.1797437187) < 1e-4
    assert abs(by_c[("Dairy Products",)] - 234507.2847417593) < 1e-4


def test_top_customers(enriched):
    by_cust = total_by(enriched, "Customer")
    assert len(by_cust) == 89
    ranked = sorted(by_cust.items(), key=lambda kv: kv[1], reverse=True)
    assert ranked[0][0] == ("QUICK",)
    assert abs(ranked[0][1] - 110277.3048835089) < 1e-4
    total = sum(r["Sales"] for r in enriched)
    top3_share = sum(v for _, v in ranked[:3]) / total
    assert abs(top3_share - 0.252) < 0.001


def test_category_quarter_matrix(enriched):
    matrix = total_by(enriched, "CategoryName", "Quarter")
    assert len(matrix) == 64
    assert abs(matrix[("Beverages", "1998 Q1")] - 89606.12) < 0.01


def test_category_month_matrix(enriched):
    matrix = total_by(enriched, "CategoryName", "Month")
    assert len(matrix) == 184
    assert abs(matrix[("Dairy Products", "1998-04")] - 34679.90) < 0.01


def test_filter_expectations(enriched):
    """Expected KPI values when the dashboard filter selects a category."""
    bev = [r for r in enriched if r["CategoryName"] == "Beverages"]
    assert abs(sum(r["Sales"] for r in bev) - 267868.179743719) < 1e-4
    assert len({r["OrderID"] for r in bev}) == 354
    assert len({r["Customer"] for r in bev}) == 83


def test_transaction_vs_reference_prices(tables):
    ref = {p["ProductID"]: p["UnitPrice"] for p in tables["products"]}
    mismatches = [d for d in tables["details"] if abs(d["UnitPrice"] - ref[d["ProductID"]]) > 1e-9]
    assert len(mismatches) == 658
    last = max(d["OrderID"] for d in mismatches)
    assert last == 10497
    order_dates = {o["OrderID"]: o["OrderDate"] for o in tables["orders"]}
    assert order_dates[last] == datetime(1997, 4, 4)
    # Worked examples: order 10248 product 11 at 14.00 vs reference 21.00.
    ex = next(d for d in tables["details"] if d["OrderID"] == 10248 and d["ProductID"] == 11)
    assert ex["UnitPrice"] == 14.0 and ref[11] == 21.0 and ex["Discount"] == 0
