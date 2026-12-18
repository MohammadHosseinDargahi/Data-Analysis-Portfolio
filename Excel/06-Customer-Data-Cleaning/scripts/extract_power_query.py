#!/usr/bin/env python3
"""Extract the Power Query (M) code stored inside Cleaning.xlsx.

The workbook keeps its Power Query definition in the ``DataMashup``
customXml part (``customXml/item22.xml`` in the shipped file). That part
holds a base64-encoded package: two little-endian int32 values followed
by a ZIP archive containing ``Formulas/Section1.m``.

This script only *reads* the workbook (via ``zipfile``); it never writes
the workbook, so the live Power Query connection cannot be damaged by
running it.

Usage:
    python scripts/extract_power_query.py [--xlsx PATH] [--out PATH]
"""

from __future__ import annotations

import argparse
import base64
import io
import struct
import sys
import xml.etree.ElementTree as ET
import zipfile
from pathlib import Path

QUERY_NAME = "tbl_PQ_Cleaned"

HEADER = """\
// Extracted from the DataMashup part of Cleaning.xlsx (query: tbl_PQ_Cleaned).
// Source table inside the same workbook: tbl_RawData (sheet: RawData),
// loaded with Excel.CurrentWorkbook(). Target: PQ_Output (tbl_PQ_Cleaned).
// Re-extract at any time with: python scripts/extract_power_query.py
"""


def find_mashup_xml(zf: zipfile.ZipFile) -> str:
    """Return the decoded DataMashup XML text from the workbook package."""
    for name in zf.namelist():
        if name.startswith("customXml/item") and not name.startswith(
            "customXml/itemProps"
        ) and name.endswith(".xml"):
            raw = zf.read(name)
            # Excel stores these parts as UTF-16 (with BOM); be permissive.
            text = raw.decode("utf-16", errors="ignore")
            if "<DataMashup" in text:
                return text
    raise ValueError("No DataMashup part found in workbook")


def extract_section_m(xlsx_path: Path) -> str:
    """Return the Formulas/Section1.m text stored in the DataMashup part."""
    with zipfile.ZipFile(xlsx_path) as zf:
        mashup_xml = find_mashup_xml(zf)

    root = ET.fromstring(mashup_xml)
    payload = "".join(root.itertext()).strip()
    decoded = base64.b64decode(payload)

    # Layout: int32 zero, int32 zip_length, then the ZIP package itself.
    if len(decoded) < 8:
        raise ValueError("DataMashup payload too short")
    _zero, zip_len = struct.unpack("<ii", decoded[:8])
    package = decoded[8 : 8 + zip_len] if zip_len > 0 else decoded[8:]

    with zipfile.ZipFile(io.BytesIO(package)) as inner:
        section = inner.read("Formulas/Section1.m").decode("utf-8-sig")
    return section


def main(argv: list[str] | None = None) -> int:
    # Safe on Windows consoles with non-UTF-8 code pages (paths may contain
    # non-ASCII characters).
    for stream in (sys.stdout, sys.stderr):
        try:
            stream.reconfigure(encoding="utf-8", errors="replace")
        except Exception:
            pass
    project_root = Path(__file__).resolve().parent.parent
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument(
        "--xlsx",
        type=Path,
        default=project_root / "Cleaning.xlsx",
        help="Workbook to extract the M code from (default: %(default)s)",
    )
    parser.add_argument(
        "--out",
        type=Path,
        default=project_root / "power_query" / "clean_customers.pq",
        help="Output .pq file (default: %(default)s)",
    )
    args = parser.parse_args(argv)

    if not args.xlsx.is_file():
        print(f"ERROR: workbook not found: {args.xlsx}", file=sys.stderr)
        return 1

    section = extract_section_m(args.xlsx)
    if QUERY_NAME not in section:
        print(f"ERROR: query {QUERY_NAME!r} not found in extracted M code", file=sys.stderr)
        return 1

    args.out.parent.mkdir(parents=True, exist_ok=True)
    # Normalize to LF so the file is identical on every platform (writing
    # the raw CRLF text through Windows text mode would double the breaks).
    normalized = section.replace("\r\n", "\n").replace("\r", "\n")
    args.out.write_text(HEADER + "\n" + normalized.rstrip() + "\n", encoding="utf-8", newline="\n")
    print(f"Wrote {args.out} ({len(section)} chars of M code extracted)")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
