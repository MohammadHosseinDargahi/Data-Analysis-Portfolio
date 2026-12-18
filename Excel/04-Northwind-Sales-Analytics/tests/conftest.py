"""Shared fixtures: load the workbook once per test session.

The workbook under test is Northwind_Sales_Analytics.xlsx in the
project root, or $WORKBOOK_PATH when set (CI builds to a temp path).
Two loads are provided: formulas (data_only=False) and cached values
(data_only=True; cached values are present after Excel has calculated
and saved the file, and may be missing in a freshly built file).
"""

import os
from pathlib import Path

import pytest
from openpyxl import load_workbook

ROOT = Path(__file__).resolve().parent.parent
GUIDE = "راهنما"


def workbook_path() -> Path:
    return Path(os.environ.get("WORKBOOK_PATH", ROOT / "Northwind_Sales_Analytics.xlsx"))


@pytest.fixture(scope="session")
def wb():
    return load_workbook(workbook_path(), data_only=False)


@pytest.fixture(scope="session")
def wb_values():
    return load_workbook(workbook_path(), data_only=True)


@pytest.fixture(scope="session")
def tables(wb_values):
    def rows(sheet):
        ws = wb_values[sheet]
        headers = [c.value for c in ws[1]]
        out = []
        for row in ws.iter_rows(min_row=2, values_only=True):
            if any(v is not None for v in row):
                out.append(dict(zip(headers, row)))
        return out

    return {
        "categories": rows("Category"),
        "products": rows("Product"),
        "orders": rows("Orders"),
        "details": rows("OrderDetails"),
    }
