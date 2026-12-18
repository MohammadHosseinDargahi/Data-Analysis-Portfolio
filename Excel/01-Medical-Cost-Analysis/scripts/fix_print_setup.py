#!/usr/bin/env python3
"""Apply authoritative print setup (fit-to-page, paper, margins) at XML level.

Excel's COM ``PageSetup.FitToPage`` / ``FitToWidth`` setters are unreliable
through PowerShell late binding (the properties silently fail to resolve),
which leaves the ``fitToPage`` flag off and sheets printing at 100% across
multiple pages. This script therefore edits only the relevant attributes
inside the sheet XML parts of the .xlsx package — with surgical text
replacements that preserve every other byte (namespace declarations such
as ``mc:Ignorable`` included; a full XML parse/re-serialise would rename
prefixes and make Excel reject the file):

    Dashboard     A3 landscape, fit 1 x 1 (single-page hero sheet)
    Guide         A4 portrait,  fit 1 x 0 (wide, paginate tall)
    Data          A4 landscape, fit 1 x 0
    Analysis      A4 landscape, fit 1 x 0
    Pivot Tables  A4 landscape, fit 1 x 1
    Calc          untouched (hidden helper sheet)

The same package-level pass also corrects the Dashboard charts: through
PowerShell COM the ``ChartType`` setter silently fails, which leaves the
native charts saved as percent-stacked (every bar normalised to 100% and
a 0-1 axis). The script rewrites ``<c:grouping val="percentStacked"/>``
to ``clustered`` (and the matching overlap) in every chart part.

Run automatically at the end of ``scripts/verify_with_excel.ps1`` (after
Excel saves and ``scrub_paths.py`` runs), or manually:

    python scripts/fix_print_setup.py Medical_Cost_Analysis.xlsx
"""

from __future__ import annotations

import argparse
import re
import zipfile
import xml.etree.ElementTree as ET
from pathlib import Path

NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
RNS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"

# sheet name -> (paperSize, orientation, fitToWidth, fitToHeight)
CONFIG = {
    "Dashboard": ("8", "landscape", "1", "1"),     # A3
    "Guide": ("9", "portrait", "1", "0"),          # A4
    "Data": ("9", "landscape", "1", "0"),          # A4
    "Analysis": ("9", "landscape", "1", "0"),      # A4
    "Pivot Tables": ("9", "landscape", "1", "1"),  # A4
}

MARGINS = {
    "left": "0.25", "right": "0.25", "top": "0.35", "bottom": "0.35",
    "header": "0.15", "footer": "0.15",
}

# Successor elements (CT_Worksheet sequence): a newly created pageSetup
# must be inserted before the first of these that is present.
SUCCESSOR_TAGS = [
    "<headerFooter", "<rowBreaks", "<colBreaks", "<customSheetProperties",
    "<dataValidations", "<drawing", "<legacyDrawing", "<drawingHF",
    "<picture", "<oleObjects", "<controls", "<webPublishItems",
    "<tableParts", "<extLst", "</worksheet>",
]


def set_attrs(tag_text: str, attrs: dict[str, str], remove: tuple[str, ...] = ()) -> str:
    """Set/remove attributes on a single raw XML tag string."""
    for name in remove:
        tag_text = re.sub(rf"\s{re.escape(name)}\s*=\s*\"[^\"]*\"", "", tag_text)
    for name, value in attrs.items():
        pat = rf"(\b{re.escape(name)}\s*=\s*\")[^\"]*(\")"
        if re.search(pat, tag_text):
            tag_text = re.sub(pat, rf"\g<1>{value}\g<2>", tag_text, count=1)
        elif tag_text.endswith("/>"):
            tag_text = tag_text[:-2] + f' {name}="{value}"/>'
        else:
            tag_text = tag_text[:-1] + f' {name}=">'
    return tag_text


def fix_sheet_xml(text: str, cfg: tuple[str, str, str, str]) -> str:
    paper, orientation, fit_w, fit_h = cfg

    # --- <pageSetUpPr fitToPage="1"/> inside <sheetPr>
    m = re.search(r"<pageSetUpPr\b[^>]*(?:/>|>)", text)
    if m:
        new_tag = set_attrs(m.group(0), {"fitToPage": "1"})
        text = text[: m.start()] + new_tag + text[m.end():]
    else:
        snippet = '<pageSetUpPr fitToPage="1"/>'
        m_close = re.search(r"</sheetPr>", text)
        m_self = re.search(r"<sheetPr\b[^>]*/>", text)
        if m_close:
            text = text[: m_close.start()] + snippet + text[m_close.start():]
        elif m_self:
            inner = m_self.group(0)[:-2] + ">"  # <sheetPr .../> -> <sheetPr ...>
            text = text[: m_self.start()] + inner + snippet + "</sheetPr>" + text[m_self.end():]
        else:
            m_ws = re.search(r"<worksheet\b[^>]*>", text)
            if not m_ws:
                raise ValueError("worksheet opening tag not found")
            text = text[: m_ws.end()] + f"<sheetPr>{snippet}</sheetPr>" + text[m_ws.end():]

    # --- <pageSetup paperSize orientation fitToWidth fitToHeight/>
    page_setup_attrs = {
        "paperSize": paper,
        "orientation": orientation,
        "fitToWidth": fit_w,
        "fitToHeight": fit_h,
    }
    m = re.search(r"<pageSetup\b[^>]*/>", text)
    if m:
        new_tag = set_attrs(m.group(0), page_setup_attrs, remove=("scale",))
        text = text[: m.start()] + new_tag + text[m.end():]
        setup_pos = m.start()
    else:
        attr_str = " ".join(f'{k}="{v}"' for k, v in page_setup_attrs.items())
        snippet = f"<pageSetup {attr_str}/>"
        positions = [text.find(tag) for tag in SUCCESSOR_TAGS]
        positions = [p for p in positions if p >= 0]
        setup_pos = min(positions) if positions else len(text)
        text = text[:setup_pos] + snippet + text[setup_pos:]

    # --- <pageMargins .../> (must precede pageSetup)
    m = re.search(r"<pageMargins\b[^>]*/>", text)
    if m:
        new_tag = set_attrs(m.group(0), MARGINS)
        text = text[: m.start()] + new_tag + text[m.end():]
    else:
        attr_str = " ".join(f'{k}="{v}"' for k, v in MARGINS.items())
        snippet = f"<pageMargins {attr_str}/>"
        text = text[:setup_pos] + snippet + text[setup_pos:]

    return text


def sheet_part_map(zin: zipfile.ZipFile) -> dict[str, str]:
    """Map sheet name -> worksheet part path inside the package."""
    wb = ET.fromstring(zin.read("xl/workbook.xml"))
    rels = ET.fromstring(zin.read("xl/_rels/workbook.xml.rels"))
    rel_map = {rel.get("Id"): rel.get("Target") for rel in rels}
    out: dict[str, str] = {}
    sheets = wb.find(f"{{{NS}}}sheets")
    for sh in sheets.findall(f"{{{NS}}}sheet"):
        name = sh.get("name")
        rid = sh.get(f"{{{RNS}}}id")
        target = rel_map[rid].lstrip("/")
        if not target.startswith("xl/"):
            target = "xl/" + target
        out[name] = target
    return out


def main() -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument(
        "workbook", type=Path,
        nargs="?", default=Path(__file__).resolve().parent.parent / "Medical_Cost_Analysis.xlsx",
    )
    args = parser.parse_args()
    path: Path = args.workbook

    with zipfile.ZipFile(path, "r") as zin:
        part_map = sheet_part_map(zin)
        targets = {name: part_map[name] for name in CONFIG if name in part_map}
        missing = [n for n in CONFIG if n not in part_map]
        if missing:
            print(f"WARNING: sheets not found, skipped: {', '.join(missing)}")
        patched = {}
        for name, part in targets.items():
            raw = zin.read(part).decode("utf-8")
            patched[part] = fix_sheet_xml(raw, CONFIG[name]).encode("utf-8")
            print(f"{name}: {part} -> paper={CONFIG[name][0]} "
                  f"{CONFIG[name][1]} fit={CONFIG[name][2]}x{CONFIG[name][3]}")

        # --- charts: percentStacked -> clustered (see module docstring),
        #     and pin the value axis minimum to 0 (Excel otherwise starts
        #     e.g. the region chart at 11,000, exaggerating differences)
        for item in zin.infolist():
            if re.fullmatch(r"xl/charts/chart\d+\.xml", item.filename):
                raw = zin.read(item.filename).decode("utf-8")
                fixed = re.sub(r'<c:grouping val="(?:percentStacked|stacked)"/>',
                               '<c:grouping val="clustered"/>', raw)
                fixed = re.sub(r'<c:overlap val="100"/>',
                               '<c:overlap val="-27"/>', fixed)

                def _pin_axis_min(m: re.Match) -> str:
                    block = m.group(0)
                    if "<c:min " in block:
                        return block
                    return block.replace("</c:scaling>",
                                         '<c:min val="0"/></c:scaling>', 1)

                fixed = re.sub(r"<c:valAx>.*?</c:valAx>", _pin_axis_min,
                               fixed, flags=re.S)
                if fixed != raw:
                    patched[item.filename] = fixed.encode("utf-8")
                    print(f"{item.filename}: grouping -> clustered, value axis min -> 0")

        tmp = path.with_suffix(".printfix.xlsx")
        with zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as zout:
            for item in zin.infolist():
                content = patched.get(item.filename)
                if content is None:
                    content = zin.read(item.filename)
                zout.writestr(item, content)
    tmp.replace(path)
    print(f"Print setup fixed in {path}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
