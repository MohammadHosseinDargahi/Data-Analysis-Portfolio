"""Tests for Cleaning.xlsx (customer data cleaning: formulas vs Power Query).

Run from the project root:

    python -m pytest tests/ -q

The workbook is only ever *read* here (openpyxl read-only mode, plus raw
ZIP inspection). Nothing rewrites the file, so the embedded Power Query
connection stays intact.
"""

from __future__ import annotations

import re
import sys
import warnings
import zipfile
from datetime import datetime
from pathlib import Path

import openpyxl
import pytest

warnings.filterwarnings("ignore", message="Unknown extension.*")

pytestmark = pytest.mark.filterwarnings("ignore::UserWarning")

PROJECT_ROOT = Path(__file__).resolve().parent.parent
XLSX = PROJECT_ROOT / "Cleaning.xlsx"
PQ_FILE = PROJECT_ROOT / "power_query" / "clean_customers.pq"
SCRIPTS_DIR = PROJECT_ROOT / "scripts"
sys.path.insert(0, str(SCRIPTS_DIR))

from validate_output import (  # noqa: E402
    FORMULA_HEADERS,
    PQ_HEADERS,
    RAW_HEADERS,
    expected_formula_row,
    expected_pq_row,
    extract_section_m,
    rows_equal,
)


@pytest.fixture(scope="module")
def wb_values():
    yield openpyxl.load_workbook(XLSX, data_only=True, read_only=True)


@pytest.fixture(scope="module")
def wb_formulas():
    yield openpyxl.load_workbook(XLSX, data_only=False, read_only=True)


def rows(wb, sheet):
    ws = wb[sheet]
    data = list(ws.iter_rows(values_only=True))
    return list(data[0]), [tuple(r) for r in data[1:] if any(c is not None for c in r)]


@pytest.fixture(scope="module")
def raw(wb_values):
    return rows(wb_values, "RawData")[1]


@pytest.fixture(scope="module")
def pq(wb_values):
    return rows(wb_values, "PQ_Output")[1]


@pytest.fixture(scope="module")
def dc(wb_values):
    return rows(wb_values, "Data_Cleaning")[1]


# ---------------------------------------------------------------------------
# Structure
# ---------------------------------------------------------------------------

def test_required_sheets_exist(wb_values):
    for sheet in ("RawData", "Data_Cleaning", "PQ_Output", "Dashboard"):
        assert sheet in wb_values.sheetnames


def test_headers(wb_values):
    assert rows(wb_values, "RawData")[0] == RAW_HEADERS
    assert rows(wb_values, "PQ_Output")[0] == PQ_HEADERS
    assert rows(wb_values, "Data_Cleaning")[0] == FORMULA_HEADERS


def test_row_counts_equal(raw, pq, dc):
    assert len(raw) == len(pq) == len(dc) == 200


@pytest.mark.parametrize("sheet", ["RawData", "PQ_Output", "Data_Cleaning"])
def test_no_blank_cells(wb_values, sheet):
    _, data = rows(wb_values, sheet)
    blanks = [c for r in data for c in r if c is None or (isinstance(c, str) and c.strip() == "")]
    assert blanks == []


# ---------------------------------------------------------------------------
# Raw data formats
# ---------------------------------------------------------------------------

def test_raw_phone_format(raw):
    assert all(re.match(r"^\(\d{3}\) \d{3}-\d{4}$", r[2]) for r in raw)


def test_zipcodes_are_five_digit_text(raw):
    assert all(isinstance(r[4], str) and re.match(r"^\d{5}$", r[4]) for r in raw)
    # Leading zeros survive only because the column is text (26 in this sample).
    assert sum(1 for r in raw if r[4].startswith("0")) == 26


def test_req_dates_are_midnight_datetimes(raw):
    assert all(isinstance(r[5], datetime) and r[5].time().hour == 0 for r in raw)
    assert min(r[5] for r in raw).date().isoformat() == "2013-11-30"
    assert max(r[5] for r in raw).date().isoformat() == "2014-07-19"


# ---------------------------------------------------------------------------
# Power Query output recomputed from raw data (the M logic, step by step)
# ---------------------------------------------------------------------------

def test_pq_output_matches_recomputed_m_logic(raw, pq):
    for raw_row, pq_row in zip(raw, pq):
        assert rows_equal(pq_row, expected_pq_row(raw_row))


def test_pq_derived_columns(raw, pq):
    for raw_row, pq_row in zip(raw, pq):
        first, last, phone, street, zipcode, req = raw_row
        assert pq_row[6] == f"{first} {last}"                       # Full Name
        assert pq_row[7] == phone[1:4]                              # Area Code
        assert pq_row[8] == phone.split(" ", 1)[1]                  # Phone Number
        assert pq_row[2] == re.sub(r"[() \-]", "", phone)           # cleaned Phone
        assert pq_row[9] == street.split(" ", 1)[1]                 # Street Name
        assert pq_row[10] == f"{pq_row[9]} - {zipcode}"             # Street & Zipcode
        assert pq_row[12] == pq_row[3].split(" ", 1)[0]             # House Number
        assert pq_row[14] == req.year                               # Year


def test_pq_ids_unique_and_built_from_names(raw, pq):
    ids = [r[11] for r in pq]
    assert len(set(ids)) == 200
    for raw_row, pq_row in zip(raw, pq):
        expected = (raw_row[0][:3] + raw_row[1][:3] + raw_row[2][1:4]).upper()
        assert pq_row[11] == expected
    # Two 2-letter first names in the sample produce 8-character IDs.
    assert sorted(i for i in ids if len(i) == 8) == ["BOROA971", "HUDAL848"]


def test_street_st_normalisation(raw, pq):
    # Street Address: every "St." becomes "Street" in PQ_Output.
    assert sum(1 for r in raw if "St." in r[3]) == 41
    assert all("St." not in r[3] for r in pq)
    # Street Name is extracted *before* that replacement in the M code,
    # so the 41 "St." survive there (documented, faithful behaviour).
    assert sum(1 for r in pq if "St." in r[9]) == 41


def test_house_number_is_first_token(raw, pq):
    for pq_row in pq:
        assert pq_row[12] == pq_row[3].split(" ", 1)[0]
    # 192 pure numbers; 8 tokens are hyphenated / "P.O." style addresses.
    assert sum(1 for r in pq if not str(r[12]).isdigit()) == 8


def test_pq_dates_and_years(raw, pq):
    for raw_row, pq_row in zip(raw, pq):
        assert pq_row[13].date() == raw_row[5].date()   # Date Only
        assert pq_row[14] == raw_row[5].year            # Year
    assert sum(1 for r in pq if r[14] == 2013) == 66
    assert sum(1 for r in pq if r[14] == 2014) == 134


# ---------------------------------------------------------------------------
# Formula sheet: cached values, live formulas, equivalence with PQ
# ---------------------------------------------------------------------------

def test_formula_sheet_matches_recomputed_formula_logic(raw, dc):
    for raw_row, dc_row in zip(raw, dc):
        assert rows_equal(dc_row, expected_formula_row(raw_row))


def test_formula_sheet_has_live_formulas(wb_formulas):
    ws = wb_formulas["Data_Cleaning"]
    formula_cells = sum(
        1
        for row in ws.iter_rows(min_row=2, max_col=17, values_only=True)
        for c in row[6:17]
        if isinstance(c, str) and c.startswith("=")
    )
    assert formula_cells == 200 * 11


def test_formula_and_pq_routes_agree(dc, pq):
    # (Data_Cleaning column index, PQ_Output column index) for shared fields.
    shared = [(6, 6), (7, 7), (8, 8), (9, 2), (10, 9), (11, 10),
              (12, 11), (13, 3), (14, 12), (16, 14)]
    for dc_idx, pq_idx in shared:
        assert all(d[dc_idx] == p[pq_idx] for d, p in zip(dc, pq))
    # Date Only: INT() vs DateTime.Date() - compare calendar dates.
    assert all(d[15].date() == p[13].date() for d, p in zip(dc, pq))


def test_no_duplicate_records(raw, pq):
    assert len(set(raw)) == 200
    assert len({r[11] for r in pq}) == 200          # IDs
    assert len({r[2] for r in pq}) == 200           # cleaned phones


# ---------------------------------------------------------------------------
# Power Query storage inside the workbook package
# ---------------------------------------------------------------------------

@pytest.fixture(scope="module")
def package_texts():
    with zipfile.ZipFile(XLSX) as zf:
        names = zf.namelist()
        connections = zf.read("xl/connections.xml").decode("utf-8", errors="ignore")
        tables = "".join(
            zf.read(n).decode("utf-8", errors="ignore")
            for n in names
            if n.startswith("xl/tables/table") and n.endswith(".xml")
        )
        query_tables = [n for n in names if n.startswith("xl/queryTables/queryTable")]
        mashup = any(
            "<DataMashup" in zf.read(n).decode("utf-16", errors="ignore")
            for n in names
            if n.startswith("customXml/item") and n.endswith(".xml") and "itemProps" not in n
        )
    return connections, tables, query_tables, mashup


def test_power_query_connection_survives(package_texts):
    connections, tables, query_tables, mashup = package_texts
    assert mashup, "DataMashup part missing - Power Query definition would be lost"
    assert "Query - tbl_PQ_Cleaned" in connections
    assert "tbl_PQ_Cleaned" in connections
    assert 'name="tbl_PQ_Cleaned"' in tables
    assert query_tables


def test_extracted_m_matches_stored_m():
    stored = extract_section_m(XLSX)
    assert "shared tbl_PQ_Cleaned" in stored
    assert 'Excel.CurrentWorkbook(){[Name="tbl_RawData"]}[Content]' in stored

    on_disk = PQ_FILE.read_text(encoding="utf-8")
    # The .pq file is the stored Section1.m preceded by a short // header.
    # (Compare with normalized line endings: the stored M uses CRLF.)
    def _norm(text: str) -> str:
        return text.replace("\r\n", "\n").replace("\r", "\n")

    assert _norm(stored).strip() in _norm(on_disk)
    for step in (
        '"Full Name"', '"Area Code"', '"Phone Number"', '"Street Name"',
        '"Street & Zipcode"', '"ID"', '"House Number"', '"Date Only"', '"Year"',
        '"St."', '"Street"',
    ):
        assert step in on_disk


# ---------------------------------------------------------------------------
# Dashboard
# ---------------------------------------------------------------------------

def test_dashboard_has_live_kpi_formulas(wb_formulas):
    ws = wb_formulas["Dashboard"]
    formulas = [
        c.value
        for row in ws.iter_rows(values_only=False)
        for c in row
        if isinstance(c.value, str) and c.value.startswith("=")
    ]
    pq_refs = [f for f in formulas if "PQ_Output" in f]
    assert len(pq_refs) >= 8
    joined = " | ".join(formulas)
    assert "COUNTIF" in joined
    assert "MIN" in joined and "MAX" in joined
