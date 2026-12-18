"""Shared fixtures: load the finished workbook once, recompute expectations."""

from __future__ import annotations

import sys
from pathlib import Path

import pytest
from openpyxl import load_workbook

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT / "scripts"))

from validate_workbook import (  # noqa: E402
    aggregate,
    bmi_group,
    ew_group,
    load_raw_rows,
    ns_group,
    section_data_rows,
)

WORKBOOK = ROOT / "Medical_Cost_Analysis.xlsx"


@pytest.fixture(scope="session")
def wb_formulas():
    return load_workbook(WORKBOOK, data_only=False)


@pytest.fixture(scope="session")
def wb_values():
    return load_workbook(WORKBOOK, data_only=True)


@pytest.fixture(scope="session")
def raw_rows(wb_values):
    return load_raw_rows(wb_values)


class Expected:
    """Independent Python recomputation from the raw input columns."""

    def __init__(self, rows):
        self.rows = rows
        self.by_region = aggregate(rows, lambda r: r["Region"])
        self.by_ns = aggregate(rows, lambda r: ns_group(r["Region"]))
        self.by_ew = aggregate(rows, lambda r: ew_group(r["Region"]))
        self.by_bmi = aggregate(rows, lambda r: bmi_group(r["BMI"]))
        self.by_smoker = aggregate(rows, lambda r: r["Smoker"])
        self.by_sex = aggregate(rows, lambda r: r["Sex"])
        self.by_children = aggregate(rows, lambda r: str(r["Children"]))
        self.smoker_bmi = aggregate(rows, lambda r: (r["Smoker"], bmi_group(r["BMI"])))


@pytest.fixture(scope="session")
def expected(raw_rows):
    return Expected(raw_rows)


def analysis_row(wb_values, section_prefix: str, label) -> int:
    """Row number of `label` inside an Analysis section (see validator)."""
    return section_data_rows(wb_values["Analysis"], section_prefix)[label]
