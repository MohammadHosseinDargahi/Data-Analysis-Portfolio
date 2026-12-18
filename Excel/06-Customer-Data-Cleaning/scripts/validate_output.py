#!/usr/bin/env python3
"""Validate Cleaning.xlsx: RawData vs formula cleaning vs Power Query output.

This is a *read-only* checker (openpyxl is only used to read values and
formulas, never to write the workbook), so it cannot damage the embedded
Power Query connection (DataMashup) in the file.

What it checks
--------------
1. Sheets ``RawData``, ``Data_Cleaning`` and ``PQ_Output`` exist with the
   expected headers and the same number of data rows (200 sample records).
2. No blank cells in the used data ranges.
3. Raw phones match ``(NNN) NNN-NNNN`` and zipcodes are 5-digit *text*
   (leading zeros preserved).
4. Every derived value is recomputed independently in Python, mirroring
   the M steps of ``tbl_PQ_Cleaned`` and the Excel formulas of
   ``Data_Cleaning``, then compared cell by cell with the workbook:
   Full Name, Area Code, Phone Number, Clean Phone, Street Name,
   Street & Zipcode, ID, Clean/Normalized Street Address, House Number,
   Date Only and Year.
5. The formula sheet really contains formulas (not pasted values).
6. The Power Query storage is intact: DataMashup part present, the
   ``Query - tbl_PQ_Cleaned`` connection, its query table and table
   definition are present in the package, and the extracted M code
   contains the ``tbl_PQ_Cleaned`` query reading ``tbl_RawData``.
7. A ``Dashboard`` sheet with live formulas referencing ``PQ_Output``
   is present.

Exit code is 0 when every check passes, 1 otherwise.

Usage:
    python scripts/validate_output.py [--xlsx PATH]
"""

from __future__ import annotations

import argparse
import base64
import io
import re
import struct
import sys
import warnings
import xml.etree.ElementTree as ET
import zipfile
from collections import Counter
from datetime import date, datetime
from pathlib import Path

warnings.filterwarnings("ignore", message="Unknown extension.*")

RAW_HEADERS = ["First Name", "Last Name", "Phone", "Street Address", "Zipcode", "Req Date"]
PQ_HEADERS = [
    "First Name", "Last Name", "Phone", "Street Address", "Zipcode", "Req Date",
    "Full Name", "Area Code", "Phone Number", "Street Name", "Street & Zipcode",
    "ID", "House Number", "Date Only", "Year",
]
FORMULA_HEADERS = [
    "First Name", "Last Name", "Phone", "Street Address", "Zipcode", "Req Date",
    "Full Name", "Area Code", "Phone Number", "Clean Phone", "Street Name",
    "Street & Zipcode", "ID", "Clean Address", "House Number", "Date Only", "Year",
]
EXPECTED_ROWS = 200

PHONE_RAW_RE = re.compile(r"^\(\d{3}\) \d{3}-\d{4}$")
ZIP_RE = re.compile(r"^\d{5}$")


# --------------------------------------------------------------------------
# Independent re-implementation of the cleaning logic
# --------------------------------------------------------------------------

def clean_phone(phone: str) -> str:
    """M: replace ) ( space - with "" (four Replacer.ReplaceText steps)."""
    out = phone
    for ch in (")", "(", " ", "-"):
        out = out.replace(ch, "")
    return out


def expected_pq_row(raw: tuple) -> tuple:
    """Recompute one PQ_Output row from one RawData row, following the M steps
    in order (note: Street Name is taken *before* the St. -> Street
    replacement, exactly like the query)."""
    first, last, phone, street, zipcode, req = raw
    full_name = f"{first} {last}"
    area_code = phone[phone.index("(") + 1 : phone.index(")")]
    phone_number = phone.split(" ", 1)[1]           # Text.AfterDelimiter(Phone, " ")
    cleaned_phone = clean_phone(phone)
    street_name = street.split(" ", 1)[1]           # before St. replacement
    street_zip = f"{street_name} - {zipcode}"
    customer_id = (first[:3] + last[:3] + area_code).upper()
    pq_street = street.replace("St.", "Street")     # Replaced Value4
    house_number = pq_street.split(" ", 1)[0]       # Text.BeforeDelimiter
    date_only = req.date() if isinstance(req, datetime) else req
    year = date_only.year
    return (
        first, last, cleaned_phone, pq_street, zipcode, req,
        full_name, area_code, phone_number, street_name, street_zip,
        customer_id, house_number, date_only, year,
    )


def expected_formula_row(raw: tuple) -> tuple:
    """Recompute one Data_Cleaning row from one RawData row, mirroring the
    cell formulas (originals kept, cleaned values in extra columns)."""
    first, last, phone, street, zipcode, req = raw
    full_name = f"{first} {last}".strip()           # TRIM(CONCAT(...))
    area_code = phone[1:4]                          # MID(Phone, 2, 3)
    phone_number = phone[-8:]                       # RIGHT(Phone, 8)
    cleaned_phone = clean_phone(phone)              # nested SUBSTITUTE
    street_name = street.split(" ", 1)[1] if " " in street else ""
    street_zip = f"{street_name} - {zipcode}"
    customer_id = (first[:3] + last[:3] + area_code).upper()
    clean_address = street.replace("St.", "Street")
    house_number = street.split(" ", 1)[0] if " " in street else ""
    date_only = req.date() if isinstance(req, datetime) else req  # INT(Req Date)
    year = date_only.year
    return (
        first, last, phone, street, zipcode, req,
        full_name, area_code, phone_number, cleaned_phone, street_name,
        street_zip, customer_id, clean_address, house_number, date_only, year,
    )


def _as_date(value):
    return value.date() if isinstance(value, datetime) else value


def rows_equal(actual: tuple, expected: tuple) -> bool:
    if len(actual) != len(expected):
        return False
    for a, e in zip(actual, expected):
        if isinstance(e, date) and not isinstance(e, datetime):
            if _as_date(a) != e:
                return False
        elif a != e:
            return False
    return True


# --------------------------------------------------------------------------
# Workbook / package inspection helpers
# --------------------------------------------------------------------------

def sheet_rows(wb, name: str):
    ws = wb[name]
    rows = list(ws.iter_rows(values_only=True))
    return list(rows[0]), [tuple(r) for r in rows[1:] if any(c is not None for c in r)]


def extract_section_m(xlsx_path: Path) -> str:
    """Read Formulas/Section1.m out of the DataMashup package (read-only)."""
    with zipfile.ZipFile(xlsx_path) as zf:
        mashup_text = None
        for name in zf.namelist():
            if name.startswith("customXml/item") and name.endswith(".xml") and "itemProps" not in name:
                text = zf.read(name).decode("utf-16", errors="ignore")
                if "<DataMashup" in text:
                    mashup_text = text
                    break
    if mashup_text is None:
        raise ValueError("DataMashup part not found")
    root = ET.fromstring(mashup_text)
    decoded = base64.b64decode("".join(root.itertext()).strip())
    _zero, zip_len = struct.unpack("<ii", decoded[:8])
    package = decoded[8 : 8 + zip_len] if zip_len > 0 else decoded[8:]
    with zipfile.ZipFile(io.BytesIO(package)) as inner:
        return inner.read("Formulas/Section1.m").decode("utf-8-sig")


# --------------------------------------------------------------------------
# Validation
# --------------------------------------------------------------------------

class Report:
    def __init__(self) -> None:
        self.failures = 0

    def check(self, name: str, ok: bool, detail: str = "") -> bool:
        status = "PASS" if ok else "FAIL"
        if not ok:
            self.failures += 1
        line = f"[{status}] {name}"
        if detail:
            line += f"  ({detail})"
        print(line)
        return ok


def validate(xlsx_path: Path) -> int:
    import openpyxl

    report = Report()
    print(f"Validating: {xlsx_path}\n")

    if not report.check("workbook exists", xlsx_path.is_file(), str(xlsx_path)):
        return 1

    wb = openpyxl.load_workbook(xlsx_path, data_only=True, read_only=True)
    wb_formulas = openpyxl.load_workbook(xlsx_path, data_only=False, read_only=True)

    for sheet in ("RawData", "Data_Cleaning", "PQ_Output"):
        report.check(f"sheet '{sheet}' present", sheet in wb.sheetnames)
    if report.failures:
        print("\nAborting: required sheet(s) missing.")
        return 1

    raw_h, raw = sheet_rows(wb, "RawData")
    pq_h, pq = sheet_rows(wb, "PQ_Output")
    dc_h, dc = sheet_rows(wb, "Data_Cleaning")

    report.check("RawData headers", raw_h == RAW_HEADERS, ", ".join(raw_h))
    report.check("PQ_Output headers", pq_h == PQ_HEADERS, ", ".join(pq_h))
    report.check("Data_Cleaning headers", dc_h == FORMULA_HEADERS, ", ".join(dc_h))
    report.check(
        "row counts are equal (200 data rows)",
        len(raw) == len(pq) == len(dc) == EXPECTED_ROWS,
        f"RawData={len(raw)}, PQ_Output={len(pq)}, Data_Cleaning={len(dc)}",
    )

    # -- blanks -------------------------------------------------------------
    for label, rows in (("RawData", raw), ("PQ_Output", pq), ("Data_Cleaning", dc)):
        blanks = sum(1 for r in rows for c in r if c is None or (isinstance(c, str) and c.strip() == ""))
        report.check(f"{label}: no blank cells", blanks == 0, f"{blanks} blank(s)")

    # -- raw formats ---------------------------------------------------------
    bad_phone = sum(1 for r in raw if not isinstance(r[2], str) or not PHONE_RAW_RE.match(r[2]))
    report.check("RawData phones match (NNN) NNN-NNNN", bad_phone == 0, f"{bad_phone} mismatch(es)")

    bad_zip = sum(1 for r in raw if not isinstance(r[4], str) or not ZIP_RE.match(r[4]))
    report.check("RawData zipcodes are 5-digit text", bad_zip == 0, f"{bad_zip} mismatch(es)")
    leading_zero = sum(1 for r in raw if isinstance(r[4], str) and r[4].startswith("0"))
    print(f"       info: {leading_zero} zipcodes keep a leading zero (stored as text)")

    # -- recompute PQ_Output --------------------------------------------------
    exp_pq = [expected_pq_row(r) for r in raw]
    mismatched = [i + 2 for i, (a, e) in enumerate(zip(pq, exp_pq)) if not rows_equal(a, e)]
    report.check(
        "PQ_Output matches independently recomputed M logic (all rows/columns)",
        not mismatched,
        "all 200 rows identical" if not mismatched else f"mismatch at sheet rows {mismatched[:10]}",
    )

    # -- recompute Data_Cleaning ---------------------------------------------
    exp_dc = [expected_formula_row(r) for r in raw]
    mismatched_dc = [i + 2 for i, (a, e) in enumerate(zip(dc, exp_dc)) if not rows_equal(a, e)]
    report.check(
        "Data_Cleaning cached values match recomputed formula logic",
        not mismatched_dc,
        "all 200 rows identical" if not mismatched_dc else f"mismatch at sheet rows {mismatched_dc[:10]}",
    )

    # -- real formulas on the formula sheet -----------------------------------
    ws_f = wb_formulas["Data_Cleaning"]
    formula_cells = 0
    expected_formula_cells = EXPECTED_ROWS * 11  # columns G..Q
    for row in ws_f.iter_rows(min_row=2, max_col=17, values_only=True):
        formula_cells += sum(1 for c in row[6:17] if isinstance(c, str) and c.startswith("="))
    report.check(
        "Data_Cleaning columns G:Q contain live formulas",
        formula_cells == expected_formula_cells,
        f"{formula_cells} formula cell(s), expected {expected_formula_cells}",
    )

    # -- Power Query package integrity ----------------------------------------
    with zipfile.ZipFile(xlsx_path) as zf:
        names = zf.namelist()
        has_mashup = False
        for n in names:
            if n.startswith("customXml/item") and n.endswith(".xml") and "itemProps" not in n:
                if "<DataMashup" in zf.read(n).decode("utf-16", errors="ignore"):
                    has_mashup = True
                    break
        connections = zf.read("xl/connections.xml").decode("utf-8", errors="ignore") if "xl/connections.xml" in names else ""
        table_defs = ""
        for n in names:
            if n.startswith("xl/tables/table") and n.endswith(".xml"):
                table_defs += zf.read(n).decode("utf-8", errors="ignore")
        has_query_table = any(n.startswith("xl/queryTables/queryTable") for n in names)

    report.check("DataMashup part present (Power Query definition stored)", has_mashup)
    report.check(
        "connection 'Query - tbl_PQ_Cleaned' present",
        "Query - tbl_PQ_Cleaned" in connections and "tbl_PQ_Cleaned" in connections,
    )
    report.check("queryTable part present for PQ_Output", has_query_table)
    report.check("table definition tbl_PQ_Cleaned present", 'name="tbl_PQ_Cleaned"' in table_defs)

    try:
        section_m = extract_section_m(xlsx_path)
        m_ok = "shared tbl_PQ_Cleaned" in section_m and 'Name="tbl_RawData"' in section_m
        m_detail = "tbl_PQ_Cleaned reads tbl_RawData" if m_ok else "unexpected M content"
    except Exception as exc:  # noqa: BLE001 - report as a failed check, not a crash
        m_ok, m_detail = False, f"extraction failed: {exc}"
    report.check("extracted M defines tbl_PQ_Cleaned from tbl_RawData", m_ok, m_detail)

    # -- dashboard --------------------------------------------------------------
    if "Dashboard" in wb_formulas.sheetnames:
        ws_d = wb_formulas["Dashboard"]
        dash_formulas = [
            c.value
            for row in ws_d.iter_rows(values_only=False)
            for c in row
            if isinstance(c.value, str) and c.value.startswith("=") and "PQ_Output" in c.value
        ]
        report.check(
            "Dashboard sheet has live KPI formulas referencing PQ_Output",
            len(dash_formulas) >= 5,
            f"{len(dash_formulas)} formula(s) found",
        )
    else:
        report.check("Dashboard sheet present", False, "sheet missing")

    # -- summary statistics (informational, also guards known quirks) ----------
    years = Counter(r[14] for r in pq)
    st_raw = sum(1 for r in raw if "St." in str(r[3]))
    st_pq_street = sum(1 for r in pq if "St." in str(r[3]))
    st_pq_name = sum(1 for r in pq if "St." in str(r[9]))
    non_numeric_house = [i + 2 for i, r in enumerate(pq) if not str(r[12]).isdigit()]
    short_ids = [r[11] for r in pq if len(str(r[11])) != 9]
    dup_ids = len(pq) - len({r[11] for r in pq})
    dates = [r[5] for r in raw if isinstance(r[5], datetime)]

    print("\nSummary of the sample data:")
    print(f"  records            : {len(pq)}")
    if dates:
        print(f"  Req Date range     : {min(dates).date()} .. {max(dates).date()}")
    print(f"  records by year    : 2013={years.get(2013, 0)}, 2014={years.get(2014, 0)}")
    print(f"  'St.' occurrences  : RawData={st_raw}, PQ_Output Street Address={st_pq_street}, Street Name={st_pq_name}")
    print(f"  duplicate IDs      : {dup_ids}")
    print(f"  non-numeric House Number tokens (first-token logic): {len(non_numeric_house)} at rows {non_numeric_house}")
    print(f"  IDs shorter than 9 chars (first/last name < 3 chars): {short_ids}")

    print(f"\n{'ALL CHECKS PASSED' if report.failures == 0 else str(report.failures) + ' CHECK(S) FAILED'}")
    return 0 if report.failures == 0 else 1


def main(argv: list[str] | None = None) -> int:
    # Safe on Windows consoles with non-UTF-8 code pages (paths may contain
    # non-ASCII characters).
    for stream in (sys.stdout, sys.stderr):
        try:
            stream.reconfigure(encoding="utf-8", errors="replace")
        except Exception:
            pass
    project_root = Path(__file__).resolve().parent.parent
    parser = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    parser.add_argument(
        "--xlsx",
        type=Path,
        default=project_root / "Cleaning.xlsx",
        help="Workbook to validate (default: %(default)s)",
    )
    args = parser.parse_args(argv)
    return validate(args.xlsx)


if __name__ == "__main__":
    raise SystemExit(main())
