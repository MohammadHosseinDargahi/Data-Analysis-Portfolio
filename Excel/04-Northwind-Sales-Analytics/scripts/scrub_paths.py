#!/usr/bin/env python3
"""Remove local-machine paths from a finished workbook package.

When Excel saves a workbook it embeds the absolute save path
(``x15ac:absPath``) and the Windows user name (``refreshedBy`` on pivot
caches).  Neither belongs in a distributable file, so this script
strips both from the .xlsx package in place.  It is run automatically
at the end of ``scripts/verify_with_excel.ps1`` and can also be run
manually:

    python scripts/scrub_paths.py Northwind_Sales_Analytics.xlsx
"""

from __future__ import annotations

import argparse
import re
import zipfile
from pathlib import Path


def scrub_text(text: str) -> str:
    # Drop AlternateContent blocks that carry an absolute file path.
    def _drop(match):
        return "" if "absPath" in match.group(0) else match.group(0)

    text = re.sub(r"<mc:AlternateContent[^>]*>.*?</mc:AlternateContent>",
                  _drop, text, flags=re.S)
    text = re.sub(r"<x15ac:absPath[^>]*/>", "", text)
    # Blank the pivot-cache refreshedBy user name.
    text = re.sub(r'refreshedBy="[^"]*"', 'refreshedBy=""', text)
    return text


def scrub_package(path: Path) -> Path:
    tmp = path.with_suffix(".scrubbed.xlsx")
    with zipfile.ZipFile(path, "r") as zin, \
            zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as zout:
        for item in zin.infolist():
            content = zin.read(item.filename)
            try:
                text = content.decode("utf-8")
            except UnicodeDecodeError:
                text = None
            if text is not None and ("absPath" in text or "refreshedBy=" in text):
                content = scrub_text(text).encode("utf-8")
            zout.writestr(item, content)
    tmp.replace(path)
    return path


def main() -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("workbook", type=Path)
    args = parser.parse_args()
    scrub_package(args.workbook)
    print(f"Scrubbed local paths from {args.workbook}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
