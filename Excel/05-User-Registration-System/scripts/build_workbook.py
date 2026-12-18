#!/usr/bin/env python3
"""
Build the upgraded ``User_Registration_Form.xlsx`` workbook.

The generated workbook contains:
  * داشبورد            – live KPI cards + four charts fed by the data sheet
  * ثبتنام             – the registration table (300 rows capacity, 120 samples);
                         helper columns N–P are hidden and Q («وضعیت رکورد») is the
                         last visible column
  * لیستها             – dropdown lists: gender, 31 provinces, 1132 cities, months, years, days
  * راهنما             – documentation, synthetic-data disclaimer + live validation sandbox
  * محاسبات (hidden)   – helper tables for the charts

Every cell, chart text element and the workbook theme use Vazirmatn FD, the
Farsi-Digits variant of Vazirmatn, so every number (typed values, formulas,
KPIs and chart labels) renders with Persian digits. When Vazirmatn FD is not
installed on the build machine, the script falls back to Tahoma (override
with ``--font`` / ``--fallback-font``).

Usage::

    python scripts/build_workbook.py
    python scripts/build_workbook.py --output dist/User_Registration_Form.xlsx
"""
from __future__ import annotations

import argparse
import datetime as dt
import math
import os
import re
import zipfile
from pathlib import Path

from openpyxl import Workbook
from openpyxl.chart import BarChart, DoughnutChart, Reference
from openpyxl.chart.axis import ChartLines
from openpyxl.chart.label import DataLabelList
from openpyxl.chart.layout import Layout, ManualLayout
from openpyxl.chart.legend import Legend
from openpyxl.chart.marker import DataPoint
from openpyxl.chart.shapes import GraphicalProperties
from openpyxl.chart.text import RichText
from openpyxl.comments import Comment
from openpyxl.drawing.line import LineProperties
from openpyxl.drawing.text import CharacterProperties, Font as DrawingFont, Paragraph, ParagraphProperties
from openpyxl.formatting.rule import FormulaRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Protection, Side
from openpyxl.utils import get_column_letter
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.worksheet.page import PageMargins
from openpyxl.worksheet.properties import PageSetupProperties
from openpyxl.worksheet.protection import SheetProtection
from openpyxl.worksheet.table import Table, TableStyleInfo

from sample_data import DEFAULT_COUNT, generate_records, load_provinces
from validators import (
    MOBILE_PREFIXES,
    generate_national_id,
    is_valid_mobile,
    is_valid_national_id,
    is_valid_persian_date,
    persian_month_days,
)

ROOT = Path(__file__).resolve().parent.parent
DEFAULT_OUTPUT = ROOT / "User_Registration_Form.xlsx"

# --------------------------------------------------------------------------- #
# Workbook constants
# --------------------------------------------------------------------------- #
SHEET_DASH = "داشبورد"
SHEET_DATA = "ثبتنام"
SHEET_LISTS = "لیستها"
SHEET_GUIDE = "راهنما"
SHEET_CALC = "محاسبات"

D = f"'{SHEET_DATA}'"
L = f"'{SHEET_LISTS}'"
C = f"'{SHEET_CALC}'"

CAPACITY = 300
FIRST_ROW = 2
LAST_ROW = FIRST_ROW + CAPACITY - 1          # 301
REFERENCE_YEAR = max(1405, dt.date.today().year - 621)
MIN_YEAR = 1300

# Palette
NAVY = "1F3864"
NAVY_LIGHT = "2F5597"
TEAL = "2A9D8F"
TEAL_DARK = "1B6E66"
GOLD = "E9C46A"
GOLD_DARK = "8A6D1F"
CORAL = "E76F51"
PURPLE = "6C5B7B"
GREEN = "2D6A4F"
SLATE = "475569"
TEXT = "1F2937"
MUTED = "6B7280"
BORDER = "DCE3ED"
SOFT_BG = "F5F7FB"
CARD_HINT_BG = "F8FAFC"
OK_FILL = "DCFCE7"
OK_FONT = "166534"
WARN_FILL = "FEF3C7"
WARN_FONT = "92400E"
ERR_FILL = "FEE2E2"
ERR_FONT = "991B1B"
DUP_FILL = "FFEDD5"
DUP_FONT = "9A3412"

DEFAULT_FONT_NAME = "Vazirmatn FD"
FALLBACK_FONT = "Tahoma"
FONT_NAME = DEFAULT_FONT_NAME


# --------------------------------------------------------------------------- #
# Font helpers
# --------------------------------------------------------------------------- #
def is_font_installed(name: str) -> bool | None:
    """Best-effort check for an installed font family.

    Returns ``None`` on non-Windows platforms (where the check is not
    meaningful) and ``True``/``False`` on Windows.
    """
    if os.name != "nt":
        return None
    try:
        import winreg
    except ImportError:  # pragma: no cover - Windows always ships winreg
        return None
    key_path = r"Software\Microsoft\Windows NT\CurrentVersion\Fonts"
    needle = name.lower()
    for hive in (winreg.HKEY_CURRENT_USER, winreg.HKEY_LOCAL_MACHINE):
        try:
            with winreg.OpenKey(hive, key_path) as key:
                index = 0
                while True:
                    try:
                        value_name, _value, _kind = winreg.EnumValue(key, index)
                    except OSError:
                        break
                    if needle in value_name.lower():
                        return True
                    index += 1
        except OSError:
            continue
    return False


def resolve_font_name(requested: str = DEFAULT_FONT_NAME, fallback: str = FALLBACK_FONT) -> str:
    """Use the requested font when it is installed, otherwise its fallback."""
    installed = is_font_installed(requested)
    if installed is False:
        print(f"Font '{requested}' is not installed; using fallback '{fallback}'.")
        return fallback
    return requested


def apply_theme_font(path: Path, font_name: str) -> None:
    """Point the workbook theme's major/minor Latin fonts at ``font_name``.

    openpyxl writes its stock theme (Cambria / Calibri); updating the theme
    keeps chart defaults, table styles and any new content the user adds in
    Excel on the same typeface as the rest of the workbook.
    """
    tmp = path.with_name(path.stem + ".tmp" + path.suffix)
    pattern_major = re.compile(r'(<a:majorFont>\s*<a:latin typeface=")[^"]*(")')
    pattern_minor = re.compile(r'(<a:minorFont>\s*<a:latin typeface=")[^"]*(")')
    with zipfile.ZipFile(path, "r") as src, zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as dst:
        for item in src.infolist():
            data = src.read(item.filename)
            if item.filename == "xl/theme/theme1.xml":
                xml = data.decode("utf-8")
                xml = pattern_major.sub(rf"\g<1>{font_name}\g<2>", xml, count=1)
                xml = pattern_minor.sub(rf"\g<1>{font_name}\g<2>", xml, count=1)
                data = xml.encode("utf-8")
            dst.writestr(item, data)
    tmp.replace(path)


# --------------------------------------------------------------------------- #
# Small styling helpers
# --------------------------------------------------------------------------- #
def font(size=10, bold=False, color=TEXT, name=None, italic=False) -> Font:
    return Font(name=name or FONT_NAME, size=size, bold=bold, color=color, italic=italic)


def solid(color: str) -> PatternFill:
    return PatternFill(fill_type="solid", start_color=color, end_color=color)


def border(color=BORDER, style="thin") -> Border:
    side = Side(style=style, color=color)
    return Border(left=side, right=side, top=side, bottom=side)


def center(wrap=False, v="center") -> Alignment:
    return Alignment(horizontal="center", vertical=v, wrap_text=wrap, readingOrder=2)


def right(wrap=False, v="center") -> Alignment:
    return Alignment(horizontal="right", vertical=v, wrap_text=wrap, readingOrder=2)


def left(wrap=False, v="center") -> Alignment:
    return Alignment(horizontal="left", vertical=v, wrap_text=wrap)


def write_merged(ws, ref, value=None, *, font=None, fill_color=None, align=None,
                 border=None, number_format=None):
    """Style every cell of ``ref``, set the value on the top-left cell and merge."""
    rows = ws[ref]
    if not isinstance(rows, tuple):
        rows = ((rows,),)
    elif rows and not isinstance(rows[0], tuple):
        rows = (rows,)
    for row in rows:
        for cell in row:
            if fill_color:
                cell.fill = solid(fill_color)
            if border:
                cell.border = border
    top_left = rows[0][0]
    if value is not None:
        top_left.value = value
    if font:
        top_left.font = font
    if align:
        top_left.alignment = align
    if number_format:
        top_left.number_format = number_format
    first, _, last = ref.partition(":")
    if last and first != last:
        ws.merge_cells(ref)


def paint(ws, ref, *, fill_color=None, border_color=None, border_style="thin"):
    """Fill and/or add a box border to every cell in ``ref`` (no merging)."""
    rows = ws[ref]
    if not isinstance(rows, tuple):
        rows = ((rows,),)
    elif rows and not isinstance(rows[0], tuple):
        rows = (rows,)
    for row in rows:
        for cell in row:
            if fill_color:
                cell.fill = solid(fill_color)
            if border_color:
                cell.border = border(border_color, border_style)


def configure_sheet(ws, *, rtl=True, gridlines=False, tab_color=None, zoom=None):
    ws.sheet_view.rightToLeft = rtl
    ws.sheet_view.showGridLines = gridlines
    if zoom:
        ws.sheet_view.zoomScale = zoom
    if tab_color:
        ws.sheet_properties.tabColor = tab_color


def protect_sheet(ws):
    ws.protection = SheetProtection(
        sheet=True, objects=True, scenarios=True,
        formatCells=True, formatColumns=True, formatRows=True,
        insertColumns=True, insertRows=True, insertHyperlinks=True,
        deleteColumns=True, deleteRows=True,
        selectLockedCells=False, selectUnlockedCells=False,
        sort=True, autoFilter=True, pivotTables=True,
    )


def lerp_color(start: str, end: str, t: float) -> str:
    a = tuple(int(start[i:i + 2], 16) for i in (0, 2, 4))
    b = tuple(int(end[i:i + 2], 16) for i in (0, 2, 4))
    return "".join(f"{round(a[i] + (b[i] - a[i]) * t):02X}" for i in range(3))


def chart_text(size=800, color="4B5563", bold=False) -> RichText:
    props = CharacterProperties(sz=size, b=bold, solidFill=color,
                                latin=DrawingFont(typeface=FONT_NAME))
    return RichText(p=[Paragraph(pPr=ParagraphProperties(defRPr=props), endParaRPr=props)])


def set_chart_title(chart, text, color=NAVY, size=1300):
    """Set the chart title and give it explicit typography."""
    chart.title = text
    for paragraph in chart.title.tx.rich.p:
        if paragraph.pPr is None:
            paragraph.pPr = ParagraphProperties()
        paragraph.pPr.defRPr = CharacterProperties(
            sz=size, b=True, solidFill=color, latin=DrawingFont(typeface=FONT_NAME))
        for run in paragraph.r:
            run.rPr = CharacterProperties(
                sz=size, b=True, solidFill=color, latin=DrawingFont(typeface=FONT_NAME))


def set_plot_layout(chart, x, y, w, h):
    """Place the inner plot area explicitly so titles/legends never overlap the plot."""
    chart.layout = Layout(manualLayout=ManualLayout(
        layoutTarget="inner", xMode="edge", yMode="edge", wMode="factor", hMode="factor",
        x=x, y=y, w=w, h=h))


def chart_labels(*, show_val=False, show_pct=False, position=None,
                 size=850, color="374151", bold=True) -> DataLabelList:
    """Build clean data labels (values only, no series/category/legend noise)."""
    labels = DataLabelList()
    labels.showVal = show_val
    labels.showPercent = show_pct
    labels.showCatName = False
    labels.showSerName = False
    labels.showLegendKey = False
    labels.showBubbleSize = False
    labels.txPr = chart_text(size=size, color=color, bold=bold)
    if position:
        labels.position = position
    return labels


# --------------------------------------------------------------------------- #
# Validation expressions (shared by helper columns, DV and the guide sandbox)
# --------------------------------------------------------------------------- #
def id_core(ref: str) -> str:
    """Boolean Excel expression: TRUE when ``ref`` holds a valid national ID."""
    weighted = f'SUMPRODUCT(--MID({ref},ROW(INDIRECT("1:9")),1),11-ROW(INDIRECT("1:9")))'
    return (
        f'AND(LEN({ref})=10,ISNUMBER(--{ref}),{ref}<>REPT(LEFT({ref},1),10),'
        f'IF(MOD({weighted},11)<2,--RIGHT({ref})=MOD({weighted},11),'
        f'--RIGHT({ref})=11-MOD({weighted},11)))'
    )


def phone_core(ref: str) -> str:
    """Boolean Excel expression: TRUE when ``ref`` holds a valid mobile number."""
    prefix_checks = ",".join(f'LEFT({ref},3)="{p}"' for p in MOBILE_PREFIXES)
    return (
        f'AND(LEN({ref})=11,ISNUMBER(--{ref}),{ref}<>REPT(LEFT({ref},1),11),'
        f'OR({prefix_checks}))'
    )


def date_core(year_ref: str, month_ref: str, day_ref: str) -> str:
    """Boolean Excel expression: TRUE for a valid Persian date (leap aware)."""
    leap = ",".join(f"MOD({year_ref},33)={r}" for r in (1, 5, 9, 13, 17, 22, 26, 30))
    max_day = f'IF({month_ref}<=6,31,IF({month_ref}<=11,30,IF(OR({leap}),30,29)))'
    return (
        f'AND(ISNUMBER({year_ref}),ISNUMBER({month_ref}),ISNUMBER({day_ref}),'
        f'{year_ref}>={MIN_YEAR},{year_ref}<=RefYear,'
        f'{month_ref}>=1,{month_ref}<=12,{day_ref}>=1,{day_ref}<={max_day})'
    )


# --------------------------------------------------------------------------- #
# Sheet: لیستها (lists)
# --------------------------------------------------------------------------- #
def build_lists(wb, reference_year: int) -> None:
    ws = wb.create_sheet(SHEET_LISTS)
    configure_sheet(ws, tab_color="94A3B8", zoom=90)

    widths = {"A": 11, "B": 3, "C": 21, "D": 3, "E": 21, "F": 24, "G": 3, "H": 3,
              "I": 3, "J": 8, "K": 3, "L": 8, "M": 3, "N": 8, "O": 3, "P": 16, "Q": 16}
    for col, width in widths.items():
        ws.column_dimensions[col].width = width

    header_font = font(10, True, "FFFFFF")
    header_align = center()

    def header(cell: str, text: str):
        c = ws[cell]
        c.value = text
        c.font = header_font
        c.fill = solid(NAVY)
        c.alignment = header_align
        c.border = border("FFFFFF")

    def add_table(name: str, ref: str, style="TableStyleMedium2"):
        table = Table(displayName=name, ref=ref)
        table.tableStyleInfo = TableStyleInfo(name=style, showFirstColumn=False,
                                              showLastColumn=False, showRowStripes=True,
                                              showColumnStripes=False)
        ws.add_table(table)

    # Gender (A)
    header("A1", "جنسیت")
    for i, value in enumerate(("مرد", "زن"), start=2):
        ws[f"A{i}"] = value
        ws[f"A{i}"].alignment = right()
    add_table("tblGender", "A1:A3")

    # Provinces (C) – all 31, sorted
    provinces = list(load_provinces())
    header("C1", "استان")
    for i, province in enumerate(provinces, start=2):
        ws[f"C{i}"] = province
        ws[f"C{i}"].alignment = right()
    add_table("tblProvince", f"C1:C{1 + len(provinces)}")

    # Cities (E:F) grouped by province so the dependent dropdown can use OFFSET
    header("E1", "استان")
    header("F1", "شهر")
    row = 2
    for province in provinces:
        for city in load_provinces()[province]:
            ws[f"E{row}"] = province
            ws[f"F{row}"] = city
            ws[f"E{row}"].alignment = right()
            ws[f"F{row}"].alignment = right()
            row += 1
    city_last_row = row - 1
    add_table("tblCities", f"E1:F{city_last_row}")

    # Month (J)
    header("J1", "ماه")
    for month in range(1, 13):
        ws[f"J{month + 1}"] = month
        ws[f"J{month + 1}"].alignment = center()
    add_table("tblMonth", "J1:J13")

    # Year (L)
    header("L1", "سال")
    years = list(range(MIN_YEAR, reference_year + 1))
    for i, year in enumerate(years, start=2):
        ws[f"L{i}"] = year
        ws[f"L{i}"].alignment = center()
    year_last_row = 1 + len(years)
    add_table("tblYear", f"L1:L{year_last_row}")

    # Day (N)
    header("N1", "روز")
    for day in range(1, 32):
        ws[f"N{day + 1}"] = day
        ws[f"N{day + 1}"].alignment = center()
    add_table("tblDay", "N1:N32")

    # Settings (P:Q)
    write_merged(ws, "P1:Q1", "تنظیمات", font=header_font, fill_color=TEAL_DARK,
                 align=center(), border=border("FFFFFF"))
    settings = [
        ("سال مرجع (خودکار)", "=YEAR(TODAY())-621", "0"),
        ("ظرفیت جدول ثبتنام", CAPACITY, "#,##0"),
    ]
    ws["P2"] = settings[0][0]
    ws["Q2"] = settings[0][1]
    ws["Q2"].number_format = "0"
    ws["P3"] = settings[1][0]
    ws["Q3"] = settings[1][1]
    ws["Q3"].number_format = "#,##0"
    for r in (2, 3):
        ws[f"P{r}"].font = font(9)
        ws[f"P{r}"].alignment = right()
        ws[f"Q{r}"].font = font(10, True, TEAL_DARK)
        ws[f"Q{r}"].alignment = center()
        ws[f"P{r}"].border = border()
        ws[f"Q{r}"].border = border()

    ws["P5"] = "توجه: شهرها به ترتیب استان مرتب شدهاند تا فهرست کشویی شهر به استان وابسته باشد."
    ws["P5"].font = font(8, color=MUTED)
    ws["P5"].alignment = right(wrap=True)
    ws.merge_cells("P5:Q7")

    ws.freeze_panes = "A2"
    protect_sheet(ws)


# --------------------------------------------------------------------------- #
# Sheet: ثبتنام (data)
# --------------------------------------------------------------------------- #
HEADERS = [
    "ردیف", "نام", "نام خانوادگی", "شماره تماس", "کد ملی", "جنسیت", "استان", "شهر",
    "سال تولد", "ماه تولد", "روز تولد", "تاریخ تولد", "سن",
    "کد ملی معتبر", "شماره تماس معتبر", "تاریخ تولد معتبر", "وضعیت رکورد",
]
TEXT_INPUT_COLS = ("B", "C", "D", "E", "F", "G", "H")
NUM_INPUT_COLS = ("I", "J", "K")


def build_data(wb, records, capacity: int) -> None:
    ws = wb.create_sheet(SHEET_DATA)
    configure_sheet(ws, tab_color=NAVY, zoom=95)
    last_row = FIRST_ROW + capacity - 1
    ws.freeze_panes = "B2"

    widths = {"A": 6.5, "B": 13, "C": 16, "D": 14.5, "E": 13, "F": 8.5, "G": 13, "H": 13,
              "I": 9.5, "J": 9.5, "K": 9.5, "L": 12.5, "M": 7.5, "N": 14, "O": 15,
              "P": 15, "Q": 15.5}
    for col, width in widths.items():
        ws.column_dimensions[col].width = width

    # Helper checks N..P stay in the sheet (formulas and dashboard depend on
    # them) but are hidden so the visible table ends with «وضعیت رکورد» (Q).
    for hidden_col in ("N", "O", "P"):
        ws.column_dimensions[hidden_col].hidden = True

    # --- header row ------------------------------------------------------- #
    input_header_fill = NAVY
    calc_header_fill = TEAL_DARK
    for idx, title in enumerate(HEADERS, start=1):
        cell = ws.cell(row=1, column=idx, value=title)
        cell.font = font(9.5, True, "FFFFFF")
        cell.fill = solid(input_header_fill if idx <= 11 else calc_header_fill)
        cell.alignment = center(wrap=True)
        cell.border = border("FFFFFF")
    ws.row_dimensions[1].height = 40

    comments = {
        "C1": "شماره تماس باید متنی و دقیقاً ۱۱ رقم باشد و با 09 شروع شود.\n"
              "پیش‌شماره‌های مجاز: 090، 091، 092، 093، 099\nمثال: 09123456789",
        "D1": "کد ملی باید متنی و دقیقاً ۱۰ رقم باشد و رقم کنترل آن (الگوریتم mod 11) معتبر باشد.\n"
              "مثال: 0499370899",
        "H1": "فهرست شهرها به استان انتخاب‌شده در ستون «استان» وابسته است؛ ابتدا استان را انتخاب کنید.",
        "K1": "روز تولد باید با تعداد روزهای ماه و سال (کبیسه) سازگار باشد؛ در غیر این صورت ستون «تاریخ تولد معتبر» هشدار می‌دهد.",
        "L1": "تاریخ تولد با فرمول TEXTJOIN از سال، ماه (دو رقمی) و روز (دو رقمی) ساخته می‌شود.",
        "M1": "سن تقریبی = سال مرجع (لیست‌ها!Q2) منهای سال تولد",
        "N1": "بررسی خودکار کد ملی: ۱۰ رقم + رقم کنترل mod 11 + رد کدهای تکراری رقمی مثل 1111111111",
        "O1": "بررسی خودکار شماره تماس: ۱۱ رقم، شروع با 09 و پیش‌شماره مجاز (090/091/092/093/099)",
        "P1": "بررسی خودکار تاریخ تولد: بازه سال ۱۳۰۰ تا سال مرجع، ماه ۱ تا ۱۲ و تعداد روزهای ماه (با احتساب سال کبیسه)",
        "Q1": "معتبر = همه فیلدها پر و سه بررسی معتبر | ناقص = فیلد خالی | نیازمند اصلاح = مقدار نامعتبر",
    }
    for ref, text in comments.items():
        ws[ref].comment = Comment(text, "راهنمای ثبت‌نام کاربران", width=340, height=150)

    # --- data rows -------------------------------------------------------- #
    sample_count = len(records)
    for offset in range(capacity):
        r = FIRST_ROW + offset

        ws[f"A{r}"] = f'=IF(COUNTA($B{r}:$K{r})=0,"",ROW()-1)'
        ws[f"A{r}"].alignment = center()
        ws[f"A{r}"].font = font(9, color=MUTED)

        if offset < sample_count:
            rec = records[offset]
            ws[f"B{r}"] = rec.first_name
            ws[f"C{r}"] = rec.last_name
            ws[f"D{r}"] = rec.phone
            ws[f"E{r}"] = rec.national_id
            ws[f"F{r}"] = rec.gender
            ws[f"G{r}"] = rec.province
            ws[f"H{r}"] = rec.city
            ws[f"I{r}"] = rec.birth_year
            ws[f"J{r}"] = rec.birth_month
            ws[f"K{r}"] = rec.birth_day

        for col in TEXT_INPUT_COLS:
            cell = ws[f"{col}{r}"]
            cell.number_format = "@"
            cell.alignment = center() if col in ("D", "E", "F") else right()
        for col in NUM_INPUT_COLS:
            cell = ws[f"{col}{r}"]
            cell.number_format = "0"
            cell.alignment = center()

        ws[f"L{r}"] = (
            f'=IF(COUNTA($I{r}:$K{r})<3,"",'
            f'_xlfn.TEXTJOIN("/",TRUE,$I{r},TEXT($J{r},"00"),TEXT($K{r},"00")))'
        )
        ws[f"M{r}"] = f'=IF($I{r}="","",RefYear-$I{r})'
        ws[f"N{r}"] = f'=IF($E{r}="","",IF({id_core(f"$E{r}")},"✓ معتبر","✗ نامعتبر"))'
        ws[f"O{r}"] = f'=IF($D{r}="","",IF({phone_core(f"$D{r}")},"✓ معتبر","✗ نامعتبر"))'
        ws[f"P{r}"] = (
            f'=IF(COUNTA($I{r}:$K{r})=0,"",IF({date_core(f"$I{r}", f"$J{r}", f"$K{r}")},'
            f'"✓ معتبر","✗ نامعتبر"))'
        )
        ws[f"Q{r}"] = (
            f'=IF(COUNTA($B{r}:$K{r})=0,"",IF(COUNTBLANK($B{r}:$K{r})>0,"ناقص",'
            f'IF(AND(LEFT($N{r},1)="✓",LEFT($O{r},1)="✓",LEFT($P{r},1)="✓"),'
            f'"معتبر","نیازمند اصلاح")))'
        )
        for col in ("L", "M", "N", "O", "P", "Q"):
            cell = ws[f"{col}{r}"]
            cell.alignment = center()
            cell.font = font(9)
        ws.row_dimensions[r].height = 21

    # Calculate columns look slightly muted
    for r in range(FIRST_ROW, last_row + 1):
        ws[f"M{r}"].number_format = "0"
        ws[f"L{r}"].font = font(9, bold=True, color=NAVY)

    # --- table ------------------------------------------------------------ #
    table = Table(displayName="tblUsers", ref=f"A1:Q{last_row}")
    table.tableStyleInfo = TableStyleInfo(
        name="TableStyleMedium2", showFirstColumn=False, showLastColumn=False,
        showRowStripes=True, showColumnStripes=False,
    )
    ws.add_table(table)

    # --- data validation -------------------------------------------------- #
    def add_dv(type_, formula1, *, ranges, prompt_title=None, prompt=None,
               error_title=None, error=None, allow_blank=True):
        dv = DataValidation(
            type=type_, formula1=formula1, allow_blank=allow_blank,
            showErrorMessage=True, showInputMessage=True, errorStyle="stop",
            promptTitle=prompt_title, prompt=prompt,
            errorTitle=error_title, error=error,
        )
        ws.add_data_validation(dv)
        for rng in ranges:
            dv.add(rng)
        return dv

    add_dv("custom", "AND(ISTEXT(B2),LEN(B2)<=20)", ranges=[f"B2:B{last_row}"],
           prompt_title="نام", prompt="نام باید متنی و حداکثر ۲۰ حرف باشد.",
           error_title="نام نامعتبر",
           error="نام باید متن باشد و طول آن حداکثر ۲۰ حرف باشد.")
    add_dv("custom", "AND(ISTEXT(C2),LEN(C2)<=30)", ranges=[f"C2:C{last_row}"],
           prompt_title="نام خانوادگی", prompt="نام خانوادگی باید متنی و حداکثر ۳۰ حرف باشد.",
           error_title="نام خانوادگی نامعتبر",
           error="نام خانوادگی باید متن باشد و طول آن حداکثر ۳۰ حرف باشد.")
    add_dv("custom", phone_core("D2"), ranges=[f"D2:D{last_row}"],
           prompt_title="شماره تماس", prompt="شماره باید ۱۱ رقم و با 09 شروع شود (090، 091، 092، 093، 099).",
           error_title="شماره تماس نامعتبر",
           error="شماره موبایل معتبر نیست؛ باید دقیقاً ۱۱ رقم باشد، با 09 شروع شود و پیش‌شماره آن 090، 091، 092، 093 یا 099 باشد. مثال: 09123456789")
    add_dv("custom", 'LEFT(N2,1)="✓"', ranges=[f"E2:E{last_row}"],
           prompt_title="کد ملی", prompt="کد ملی باید ۱۰ رقم متنی با رقم کنترل معتبر باشد (مثال: 0499370899).",
           error_title="کد ملی نامعتبر",
           error="کد ملی معتبر نیست؛ باید دقیقاً ۱۰ رقم باشد و رقم کنترل آن (الگوریتم mod 11) درست باشد. مثال: 0499370899")
    add_dv("list", f"{L}!$A$2:$A$3", ranges=[f"F2:F{last_row}"],
           prompt_title="جنسیت", prompt="جنسیت را از فهرست انتخاب کنید (مرد / زن).",
           error_title="جنسیت نامعتبر", error="فقط گزینه‌های «مرد» یا «زن» از فهرست قابل انتخاب است.")
    add_dv("list", f"{L}!$C$2:$C$32", ranges=[f"G2:G{last_row}"],
           prompt_title="استان", prompt="استان را از فهرست کشویی ۳۱ استان انتخاب کنید.",
           error_title="استان نامعتبر", error="استان باید از فهرست کشویی برگه «لیست‌ها» انتخاب شود.")
    add_dv("list",
           f"OFFSET({L}!$F$1,MATCH($G2,{L}!$E:$E,0)-1,0,COUNTIF({L}!$E:$E,$G2),1)",
           ranges=[f"H2:H{last_row}"],
           prompt_title="شهر", prompt="ابتدا استان را انتخاب کنید، سپس شهر را از فهرست همان استان انتخاب کنید.",
           error_title="شهر نامعتبر",
           error="شهر در فهرست شهرهای استان انتخاب‌شده وجود ندارد. ابتدا استان را درست انتخاب کنید و سپس شهر را از فهرست برگزینید.")
    add_dv("list", f"{L}!$L$2:$L${REFERENCE_YEAR - MIN_YEAR + 2}", ranges=[f"I2:I{last_row}"],
           prompt_title="سال تولد", prompt="سال تولد را از فهرست (۱۳۰۰ تا سال جاری) انتخاب کنید.",
           error_title="سال تولد نامعتبر", error="سال تولد باید از فهرست کشویی (۱۳۰۰ تا سال جاری) انتخاب شود.")
    add_dv("list", f"{L}!$J$2:$J$13", ranges=[f"J2:J{last_row}"],
           prompt_title="ماه تولد", prompt="ماه تولد را از فهرست (۱ تا ۱۲) انتخاب کنید.",
           error_title="ماه تولد نامعتبر", error="ماه تولد باید عددی بین ۱ تا ۱۲ انتخاب شود.")
    add_dv("list", f"{L}!$N$2:$N$32", ranges=[f"K2:K{last_row}"],
           prompt_title="روز تولد", prompt="روز تولد را از فهرست (۱ تا ۳۱) انتخاب کنید.",
           error_title="روز تولد نامعتبر", error="روز تولد باید عددی بین ۱ تا ۳۱ باشد.")

    # --- conditional formatting ------------------------------------------- #
    bad_fill = solid(ERR_FILL)
    dup_fill = solid(DUP_FILL)
    ok_fill = solid(OK_FILL)
    warn_fill_obj = solid(WARN_FILL)
    red_text = font(9, True, ERR_FONT)
    green_text = font(9, True, OK_FONT)

    # Invalid phone / national ID / birth date
    ws.conditional_formatting.add(
        f"D2:D{last_row}",
        FormulaRule(formula=['AND($D2<>"",LEFT($O2,1)="✗")'], fill=bad_fill, font=red_text))
    ws.conditional_formatting.add(
        f"E2:E{last_row}",
        FormulaRule(formula=['AND($E2<>"",LEFT($N2,1)="✗")'], fill=bad_fill, font=red_text))
    ws.conditional_formatting.add(
        f"K2:K{last_row}",
        FormulaRule(formula=['AND($K2<>"",LEFT($P2,1)="✗")'], fill=bad_fill, font=red_text))
    # Duplicate national IDs (lower priority than the invalid rule)
    ws.conditional_formatting.add(
        f"E2:E{last_row}",
        FormulaRule(formula=[f'AND($E2<>"",COUNTIF($E$2:$E${last_row},$E2)>1)'], fill=dup_fill))
    # Helper columns ✓ / ✗ colours
    ws.conditional_formatting.add(
        f"N2:P{last_row}",
        FormulaRule(formula=['LEFT(N2,1)="✓"'], font=green_text))
    ws.conditional_formatting.add(
        f"N2:P{last_row}",
        FormulaRule(formula=['LEFT(N2,1)="✗"'], font=red_text))
    # Row status badges
    ws.conditional_formatting.add(
        f"Q2:Q{last_row}",
        FormulaRule(formula=['$Q2="معتبر"'], fill=ok_fill, font=green_text))
    ws.conditional_formatting.add(
        f"Q2:Q{last_row}",
        FormulaRule(formula=['$Q2="ناقص"'], fill=warn_fill_obj, font=font(9, True, WARN_FONT)))
    ws.conditional_formatting.add(
        f"Q2:Q{last_row}",
        FormulaRule(formula=['$Q2="نیازمند اصلاح"'], fill=bad_fill, font=red_text))

    # --- protection: only the ten input columns stay editable ------------- #
    for r in range(FIRST_ROW, last_row + 1):
        for col in ("B", "C", "D", "E", "F", "G", "H", "I", "J", "K"):
            ws[f"{col}{r}"].protection = Protection(locked=False)
    ws.protection = SheetProtection(
        sheet=True, objects=True, scenarios=True,
        formatCells=False, formatColumns=False, formatRows=False,
        insertColumns=False, insertRows=False, insertHyperlinks=True,
        deleteColumns=True, deleteRows=True,
        selectLockedCells=False, selectUnlockedCells=False,
        sort=False, autoFilter=False, pivotTables=True,
    )

    # --- print setup ------------------------------------------------------ #
    ws.page_setup.orientation = "landscape"
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.sheet_properties.pageSetUpPr = PageSetupProperties(fitToPage=True)
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.print_title_rows = "1:1"


# --------------------------------------------------------------------------- #
# Sheet: محاسبات (hidden helper tables for the dashboard)
# --------------------------------------------------------------------------- #
def build_calc(wb, capacity: int) -> None:
    ws = wb.create_sheet(SHEET_CALC)
    configure_sheet(ws, rtl=False, tab_color="CBD5E1")
    last_row = FIRST_ROW + capacity - 1

    prov_rng = f"{D}!$G${FIRST_ROW}:$G${last_row}"
    gender_rng = f"{D}!$F${FIRST_ROW}:$F${last_row}"
    age_rng = f"{D}!$M${FIRST_ROW}:$M${last_row}"
    status_rng = f"{D}!$Q${FIRST_ROW}:$Q${last_row}"
    name_rng = f"{D}!$B${FIRST_ROW}:$B${last_row}"
    id_rng = f"{D}!$E${FIRST_ROW}:$E${last_row}"

    bold = font(10, True, NAVY)

    # A:C – province counts + ranking key
    ws["A1"], ws["B1"], ws["C1"] = "استان", "تعداد", "کلید رتبه‌بندی"
    for i in range(31):
        r = i + 2
        ws[f"A{r}"] = f"={L}!C{r}"
        ws[f"B{r}"] = f"=COUNTIF({prov_rng},$A{r})"
        ws[f"C{r}"] = f"=B{r}+ROW()/100000"

    # E:F – top 10 provinces. Rows run from rank 10 (row 2) up to rank 1 (row 11)
    # so the horizontal bar chart naturally shows the largest bar on top.
    ws["E1"], ws["F1"] = "استان برتر", "تعداد"
    for r in range(2, 12):
        ws[f"E{r}"] = (
            f'=IFERROR(INDEX($A$2:$A$32,MATCH(LARGE($C$2:$C$32,12-ROW()),$C$2:$C$32,0)),"")'
        )
        ws[f"F{r}"] = f'=IFERROR(LARGE($B$2:$B$32,12-ROW()),0)'

    # H:I – gender
    ws["H1"], ws["I1"] = "جنسیت", "تعداد"
    ws["H2"], ws["I2"] = "مرد", f"=COUNTIF({gender_rng},$H2)"
    ws["H3"], ws["I3"] = "زن", f"=COUNTIF({gender_rng},$H3)"

    # K:L – age buckets
    ws["K1"], ws["L1"] = "گروه سنی", "تعداد"
    buckets = [
        ("زیر ۲۰", '">=0"', '"<20"'),
        ("۲۰ تا ۲۹", '">=20"', '"<30"'),
        ("۳۰ تا ۳۹", '">=30"', '"<40"'),
        ("۴۰ تا ۴۹", '">=40"', '"<50"'),
        ("۵۰ سال و بیشتر", '">=50"', None),
    ]
    for i, (label, low, high) in enumerate(buckets):
        r = i + 2
        ws[f"K{r}"] = label
        if high is None:
            ws[f"L{r}"] = f"=COUNTIFS({age_rng},{low})"
        else:
            ws[f"L{r}"] = f"=COUNTIFS({age_rng},{low},{age_rng},{high})"

    # N:O – table capacity
    ws["N1"], ws["O1"] = "ظرفیت جدول", "تعداد"
    ws["N2"], ws["O2"] = "ثبت‌شده", f"=COUNTA({name_rng})"
    ws["N3"], ws["O3"] = "ظرفیت خالی", f"=MAX(0,Capacity-O2)"

    # Q:R – record status
    ws["Q1"], ws["R1"] = "وضعیت رکورد", "تعداد"
    ws["Q2"], ws["R2"] = "معتبر", f"=COUNTIF({status_rng},$Q2)"
    ws["Q3"], ws["R3"] = "ناقص", f"=COUNTIF({status_rng},$Q3)"
    ws["Q4"], ws["R4"] = "نیازمند اصلاح", f"=COUNTIF({status_rng},$Q4)"

    # T:U – national ID quality
    ws["T1"], ws["U1"] = "کیفیت کد ملی", "تعداد"
    ws["T2"], ws["U2"] = "ردیف‌های دارای کد تکراری", f'=SUMPRODUCT(({id_rng}<>"")*(COUNTIF({id_rng},{id_rng})>1))'
    ws["T3"], ws["U3"] = "کد ملی یکتا", f'=SUMPRODUCT(({id_rng}<>"")/COUNTIF({id_rng},{id_rng}&""))'

    for cell in ("A1", "B1", "C1", "E1", "F1", "H1", "I1", "K1", "L1", "N1", "O1",
                 "Q1", "R1", "T1", "U1"):
        ws[cell].font = bold
        ws[cell].fill = solid("EEF2F8")
    for col, width in {"A": 22, "B": 10, "C": 16, "E": 20, "F": 10, "H": 12, "I": 10,
                       "K": 18, "L": 10, "N": 16, "O": 10, "Q": 18, "R": 10, "T": 30,
                       "U": 10}.items():
        ws.column_dimensions[col].width = width

    ws.sheet_state = "hidden"
    protect_sheet(ws)


# --------------------------------------------------------------------------- #
# Sheet: داشبورد (dashboard)
# --------------------------------------------------------------------------- #
def build_dashboard(wb, capacity: int) -> None:
    ws = wb.create_sheet(SHEET_DASH)
    configure_sheet(ws, tab_color=TEAL, zoom=90)
    last_row = FIRST_ROW + capacity - 1

    ws.column_dimensions["A"].width = 2
    for i in range(2, 14):
        ws.column_dimensions[get_column_letter(i)].width = 11.6
    ws.column_dimensions["N"].width = 2

    # Row heights
    heights = {1: 46, 2: 24, 3: 8, 4: 22, 5: 25, 6: 25, 7: 18, 8: 8, 31: 8, 32: 24}
    for r in range(9, 20):
        heights[r] = 18
    for r in range(20, 31):
        heights[r] = 18
    for r in range(33, 37):
        heights[r] = 21
    heights[37] = 6
    for r, h in heights.items():
        ws.row_dimensions[r].height = h

    # --- title ------------------------------------------------------------- #
    write_merged(ws, "B1:M1", "داشبورد ثبت‌نام کاربران",
                 font=font(22, True, "FFFFFF"), fill_color=NAVY, align=center())
    write_merged(ws, "B2:M2",
                 "سامانه ثبت‌نام کاربران   |   گزارش پویا بر اساس برگه «ثبت‌نام»",
                 font=font(10, False, MUTED), fill_color="EEF2F8", align=center())

    # --- KPI cards ---------------------------------------------------------- #
    cards = [
        dict(label="کل ثبت‌نام‌ها",
             value=f"=COUNTA({D}!$B${FIRST_ROW}:$B${last_row})",
             fmt="#,##0", color=NAVY, size=24, hint="از ظرفیت ۳۰۰ ردیف"),
        dict(label="رکوردهای معتبر",
             value=f'=COUNTIF({D}!$Q${FIRST_ROW}:$Q${last_row},"معتبر")',
             fmt="#,##0", color=TEAL, size=24, hint="همه فیلدها معتبر"),
        dict(label="نرخ اعتبار",
             value="=IFERROR(D5/B5,0)",
             fmt="0.0%", color=GOLD, header_text="3B2F0B", value_color=GOLD_DARK, size=24,
             hint="درصد رکوردهای معتبر"),
        dict(label="میانگین سن",
             value=f'=IFERROR(ROUND(AVERAGE({D}!$M${FIRST_ROW}:$M${last_row}),1),0)',
             fmt="0.0", color=CORAL, size=24, hint="سال (تقریبی)"),
        dict(label="بیشترین استان",
             value=f'=IFERROR({C}!$E$11,"—")',
             fmt="@", color=PURPLE, size=13, hint="بیشترین تعداد ثبت‌نام"),
        dict(label="کد ملی تکراری",
             value=f'=SUMPRODUCT(({D}!$E${FIRST_ROW}:$E${last_row}<>"")*'
                   f'(COUNTIF({D}!$E${FIRST_ROW}:$E${last_row},{D}!$E${FIRST_ROW}:$E${last_row})>1))',
             fmt="#,##0", color=SLATE, size=24, hint="ردیف‌های درگیر تکرار"),
    ]
    # Cards are laid out in RTL reading order: B:C (right-most) is the first card.
    card_cols = [2, 4, 6, 8, 10, 12]  # B, D, F, H, J, L

    for card, start_col in zip(cards, card_cols):
        c1 = get_column_letter(start_col)
        c2 = get_column_letter(start_col + 1)
        accent = card["color"]
        header_text = card.get("header_text", "FFFFFF")
        value_color = card.get("value_color", accent)

        for rng in (f"{c1}4:{c2}4", f"{c1}5:{c2}6", f"{c1}7:{c2}7"):
            for row in ws[rng]:
                for cell in row:
                    cell.border = border(BORDER)
        write_merged(ws, f"{c1}4:{c2}4", card["label"], font=font(9, True, header_text),
                     fill_color=accent, align=center())
        write_merged(ws, f"{c1}5:{c2}6", card["value"],
                     font=font(card["size"], True, value_color), fill_color="FFFFFF",
                     align=center(), number_format=card["fmt"])
        write_merged(ws, f"{c1}7:{c2}7", card["hint"], font=font(8, False, MUTED),
                     fill_color=CARD_HINT_BG, align=center())

    # --- charts ------------------------------------------------------------- #
    calc = wb[SHEET_CALC]

    def style_axes(chart):
        chart.x_axis.delete = False
        chart.y_axis.delete = False
        chart.x_axis.txPr = chart_text(800)
        chart.y_axis.txPr = chart_text(800)
        chart.x_axis.majorTickMark = "out"
        chart.y_axis.majorTickMark = "out"

    # 1) Top 10 provinces – horizontal bar chart
    bar = BarChart()
    bar.type = "bar"
    bar.grouping = "clustered"
    bar.gapWidth = 45
    bar.roundedCorners = False
    set_chart_title(bar, "۱۰ استان برتر")
    bar.width = 12.6
    bar.height = 6.9
    data = Reference(calc, min_col=6, min_row=1, max_row=11)
    cats = Reference(calc, min_col=5, min_row=2, max_row=11)
    bar.add_data(data, titles_from_data=True)
    bar.set_categories(cats)
    bar.legend = None
    bar.dataLabels = chart_labels(show_val=True, position="outEnd")
    set_plot_layout(bar, x=0.17, y=0.19, w=0.80, h=0.72)
    style_axes(bar)
    bar.y_axis.majorGridlines = None
    bar.y_axis.numFmt = "0"
    bar.y_axis.title = None
    series = bar.series[0]
    series.graphicalProperties = GraphicalProperties(ln=LineProperties(noFill=True))
    for i in range(10):
        point = DataPoint(idx=i)
        point.graphicalProperties = GraphicalProperties(
            solidFill=lerp_color(NAVY, TEAL, i / 9 * 0.9))
        series.data_points.append(point)
    ws.add_chart(bar, "B9")

    # 2) Gender doughnut
    gender = DoughnutChart(holeSize=58)
    set_chart_title(gender, "توزیع جنسیت")
    gender.width = 12.4
    gender.height = 6.9
    data = Reference(calc, min_col=9, min_row=1, max_row=3)
    cats = Reference(calc, min_col=8, min_row=2, max_row=3)
    gender.add_data(data, titles_from_data=True)
    gender.set_categories(cats)
    gender.dataLabels = chart_labels(show_pct=True, size=950, color="FFFFFF")
    set_plot_layout(gender, x=0.25, y=0.17, w=0.50, h=0.61)
    gender.legend = Legend(legendPos="b")
    gender.legend.txPr = chart_text(800)
    series = gender.series[0]
    for i, color in enumerate((NAVY, CORAL)):
        point = DataPoint(idx=i)
        point.graphicalProperties = GraphicalProperties(solidFill=color)
        series.data_points.append(point)
    ws.add_chart(gender, "H9")

    # 3) Age distribution – column chart
    age = BarChart()
    age.type = "col"
    age.grouping = "clustered"
    age.gapWidth = 55
    age.roundedCorners = False
    set_chart_title(age, "توزیع گروه‌های سنی")
    age.width = 12.6
    age.height = 6.9
    data = Reference(calc, min_col=12, min_row=1, max_row=6)
    cats = Reference(calc, min_col=11, min_row=2, max_row=6)
    age.add_data(data, titles_from_data=True)
    age.set_categories(cats)
    age.legend = None
    age.dataLabels = chart_labels(show_val=True, position="outEnd")
    set_plot_layout(age, x=0.09, y=0.19, w=0.89, h=0.70)
    style_axes(age)
    age.y_axis.majorGridlines = ChartLines(
        spPr=GraphicalProperties(ln=LineProperties(solidFill="E5E7EB")))
    age.y_axis.numFmt = "0"
    series = age.series[0]
    series.graphicalProperties = GraphicalProperties(ln=LineProperties(noFill=True))
    for i in range(5):
        point = DataPoint(idx=i)
        point.graphicalProperties = GraphicalProperties(
            solidFill=lerp_color(GOLD, CORAL, i / 4))
        series.data_points.append(point)
    ws.add_chart(age, "B20")

    # 4) Table capacity doughnut
    capacity_chart = DoughnutChart(holeSize=62)
    set_chart_title(capacity_chart, "ظرفیت جدول ثبت‌نام")
    capacity_chart.width = 12.4
    capacity_chart.height = 6.9
    data = Reference(calc, min_col=15, min_row=1, max_row=3)
    cats = Reference(calc, min_col=14, min_row=2, max_row=3)
    capacity_chart.add_data(data, titles_from_data=True)
    capacity_chart.set_categories(cats)
    capacity_chart.dataLabels = chart_labels(show_pct=True, size=950, color="1F2937")
    set_plot_layout(capacity_chart, x=0.25, y=0.17, w=0.50, h=0.61)
    capacity_chart.legend = Legend(legendPos="b")
    capacity_chart.legend.txPr = chart_text(800)
    series = capacity_chart.series[0]
    for i, color in enumerate((TEAL, "E5E7EB")):
        point = DataPoint(idx=i)
        point.graphicalProperties = GraphicalProperties(solidFill=color)
        series.data_points.append(point)
    ws.add_chart(capacity_chart, "H20")

    # --- footer guide ------------------------------------------------------ #
    write_merged(ws, "B32:M32", "راهنمای سریع", font=font(11, True, NAVY),
                 fill_color="EEF2F8", align=right())
    tips = [
        "۱) برای افزودن رکورد، در نخستین ردیف خالی جدول «ثبت‌نام» (ستون‌های B تا K) مقادیر را وارد کنید؛ ستون‌های تاریخ تولد، سن و وضعیت به‌صورت خودکار محاسبه می‌شوند.",
        "۲) ستون‌های کمکی «کد ملی معتبر»، «شماره تماس معتبر» و «تاریخ تولد معتبر» (مخفی در ستون‌های N تا P) هر ورودی را بلافاصله بررسی می‌کنند؛ ستون «وضعیت رکورد» (Q) نتیجه را نشان می‌دهد و ردیف‌های نامعتبر با رنگ قرمز و کدهای ملی تکراری با رنگ نارنجی مشخص می‌شوند.",
        "۳) داشبورد، نمودارها و شاخص‌ها به‌صورت زنده از جدول «ثبت‌نام» و برگه «محاسبات» تغذیه می‌شوند و با هر تغییر به‌روز می‌شوند.",
        "۴) فهرست استان‌ها، شهرها و سایر گزینه‌های کشویی در برگه «لیست‌ها»، آزمون‌های اعتبارسنجی و توضیحات کامل در برگه «راهنما» قرار دارد.",
    ]
    for i, tip in enumerate(tips):
        write_merged(ws, f"B{33 + i}:M{33 + i}", tip, font=font(9, False, "334155"),
                     fill_color=CARD_HINT_BG, align=right(), border=border(BORDER))
    ws.row_dimensions[33].height = 26

    # --- print & protection -------------------------------------------------- #
    ws.page_setup.orientation = "landscape"
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.sheet_properties.pageSetUpPr = PageSetupProperties(fitToPage=True)
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 1
    ws.print_area = "B1:M37"
    ws.page_margins = PageMargins(left=0.3, right=0.3, top=0.3, bottom=0.3)
    protect_sheet(ws)


# --------------------------------------------------------------------------- #
# Sheet: راهنما (guide + validation sandbox)
# --------------------------------------------------------------------------- #
class GuideWriter:
    """Tiny cursor-based writer for the documentation sheet."""

    def __init__(self, ws):
        self.ws = ws
        self.row = 1
        self.widths = {"A": 30, "B": 18, "C": 16, "D": 12, "E": 14, "F": 18, "G": 12, "H": 16}
        self.total_width = sum(self.widths.values())

    def ref(self, first_col=1, last_col=8):
        return f"{get_column_letter(first_col)}{self.row}:{get_column_letter(last_col)}{self.row}"

    def spacer(self, height=8):
        self.ws.row_dimensions[self.row].height = height
        self.row += 1

    def title(self, text, subtitle):
        write_merged(self.ws, self.ref(), text, font=font(18, True, "FFFFFF"),
                     fill_color=NAVY, align=right())
        self.ws.row_dimensions[self.row].height = 42
        self.row += 1
        write_merged(self.ws, self.ref(), subtitle, font=font(10, False, MUTED),
                     fill_color="EEF2F8", align=right())
        self.ws.row_dimensions[self.row].height = 24
        self.row += 1
        self.spacer()

    def section(self, text):
        write_merged(self.ws, self.ref(), text, font=font(11, True, "FFFFFF"),
                     fill_color=TEAL_DARK, align=right())
        self.ws.row_dimensions[self.row].height = 26
        self.row += 1

    def paragraph(self, text, *, size=10, color=TEXT, fill=None, bold=False, height=None):
        write_merged(self.ws, self.ref(), text, font=font(size, bold, color),
                     fill_color=fill, align=Alignment(horizontal="right", vertical="center",
                                                      wrap_text=True, readingOrder=2),
                     border=border(BORDER) if fill else None)
        lines = max(1, math.ceil(len(text) / 112))
        self.ws.row_dimensions[self.row].height = height or (lines * 18 + 8)
        self.row += 1

    def bullets(self, items):
        for item in items:
            self.paragraph("•  " + item, fill="FBFCFE")

    def grid(self, headers, rows, spans, aligns=None):
        """Write a simple table whose logical columns span several sheet columns."""
        starts, col = [], 1
        for span in spans:
            starts.append((col, col + span - 1))
            col += span

        def put(values, is_header=False, zebra=False):
            for (c1, c2), value in zip(starts, values):
                if c1 == c2:
                    cell = self.ws.cell(row=self.row, column=c1, value=value)
                    cells = [cell]
                else:
                    cells = [self.ws.cell(row=self.row, column=c) for c in range(c1, c2 + 1)]
                    self.ws.cell(row=self.row, column=c1, value=value)
                    for c in range(c1, c2 + 1):
                        self.ws.cell(row=self.row, column=c).border = border(BORDER)
                    self.ws.merge_cells(start_row=self.row, start_column=c1,
                                        end_row=self.row, end_column=c2)
                for cell in cells:
                    cell.border = border(BORDER)
                    if is_header:
                        cell.fill = solid(NAVY)
                    elif zebra:
                        cell.fill = solid("F8FAFC")
                top = self.ws.cell(row=self.row, column=c1)
                if is_header:
                    top.font = font(9.5, True, "FFFFFF")
                    top.alignment = center(wrap=True)
                else:
                    top.font = font(9.5)
                    top.alignment = right(wrap=True)
            # dynamic row height based on the widest wrapped cell
            lines = 1
            widths = [sum(self.widths[get_column_letter(c)] for c in range(c1, c2 + 1))
                      for c1, c2 in starts]
            for value, width in zip(values, widths):
                if value:
                    lines = max(lines, math.ceil(len(str(value)) / max(10, width * 1.08)))
            self.ws.row_dimensions[self.row].height = max(24, lines * 15 + 8)
            self.row += 1

        put(headers, is_header=True)
        for i, values in enumerate(rows):
            put(values, zebra=(i % 2 == 1))

    def formula_row(self, label, formula, note=""):
        # label spans A:B, formula spans C:H
        for c in range(1, 3):
            cell = self.ws.cell(row=self.row, column=c)
            cell.border = border(BORDER)
            cell.fill = solid("F8FAFC")
        self.ws.merge_cells(start_row=self.row, start_column=1, end_row=self.row, end_column=2)
        self.ws.cell(row=self.row, column=1).value = label
        self.ws.cell(row=self.row, column=1).font = font(9.5, True, NAVY)
        self.ws.cell(row=self.row, column=1).alignment = right(wrap=True)
        for c in range(3, 9):
            cell = self.ws.cell(row=self.row, column=c)
            cell.border = border(BORDER)
            cell.fill = solid("FFFFFF")
        self.ws.merge_cells(start_row=self.row, start_column=3, end_row=self.row, end_column=8)
        top = self.ws.cell(row=self.row, column=3)
        # Explicit line breaks keep the (long) formulas tidy and fully visible.
        lines = ["  " + part for part in formula.split("\n")]
        if note:
            lines.append("  // " + note)
        top.value = "\n".join(lines)
        top.font = font(8.5, False, "0F172A")
        top.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True,
                                  readingOrder=1)
        self.ws.row_dimensions[self.row].height = max(26, len(lines) * 13 + 14)
        self.row += 1


def build_guide(wb, reference_year: int) -> None:
    ws = wb.create_sheet(SHEET_GUIDE)
    configure_sheet(ws, tab_color="64748B", zoom=100)

    g = GuideWriter(ws)
    for col, width in g.widths.items():
        ws.column_dimensions[col].width = width

    g.title("راهنمای استفاده و مستندات",
            "ساختار، فرمول‌ها و قواعد اعتبارسنجی workbook ثبت‌نام کاربران")
    g.spacer(10)

    # 1) Overview ---------------------------------------------------------- #
    g.section("۱) این workbook چه می‌کند؟")
    g.paragraph(
        "این فایل یک سامانه ثبت‌نام کامل در اکسل است: کاربران در برگه «ثبت‌نام» اطلاعات خود را وارد می‌کنند، "
        "اعتبارسنجی‌های هوشمند (نام، شماره تماس، کد ملی، استان/شهر وابسته و تاریخ تولد شمسی) از ورود داده نامعتبر جلوگیری می‌کنند "
        "و داشبورد به‌صورت زنده شاخص‌ها و نمودارها را به‌روز می‌کند. همه فرمول‌ها با توابع سازگار با Excel 2019/365 نوشته شده‌اند.",
        fill="FBFCFE")
    g.spacer()

    # 2) Sheets ------------------------------------------------------------ #
    g.section("۲) برگه‌های workbook")
    g.grid(
        ["برگه", "نقش", "نکته کلیدی"],
        [
            ["داشبورد", "شش شاخص کلیدی و چهار نمودار پویا", "محافظت‌شده؛ فقط برای مشاهده"],
            ["ثبت‌نام", "جدول اصلی tblUsers با ظرفیت ۳۰۰ ردیف و ۱۲۰ رکورد نمونه", "فقط ستون‌های B تا K قابل ویرایش‌اند (N تا P مخفی)"],
            ["لیست‌ها", "گزینه‌های کشویی: جنسیت، ۳۱ استان، ۱۱۳۲ شهر، ماه، سال و روز", "شهرها به ترتیب استان مرتب شده‌اند"],
            ["راهنما", "همین برگه: مستندات، فرمول‌ها و آزمون سریع اعتبارسنجی", "محافظت‌شده"],
            ["محاسبات", "جداول کمکی نمودارها و شاخص‌ها (۱۰ استان برتر، گروه سنی و ...)", "مخفی؛ برای دیدن: Unhide"],
        ],
        spans=[2, 3, 3],
    )
    g.spacer(10)

    # 3) Columns & rules --------------------------------------------------- #
    g.section("۳) ستون‌های برگه «ثبت‌نام» و قواعد اعتبارسنجی")
    g.grid(
        ["ستون", "قاعده اعتبارسنجی", "پیام / توضیح"],
        [
            ["ردیف (A)", "خودکار: در ردیف‌های دارای داده، شماره ردیف نمایش داده می‌شود", "نیازی به ورود دستی نیست"],
            ["نام (B)", "متن، حداکثر ۲۰ حرف", "ISTEXT + LEN ≤ 20"],
            ["نام خانوادگی (C)", "متن، حداکثر ۳۰ حرف", "ISTEXT + LEN ≤ 30"],
            ["شماره تماس (D)", "متن ۱۱ رقمی، شروع با 09 و پیش‌شماره مجاز 090/091/092/093/099", "مثال: 09123456789"],
            ["کد ملی (E)", "متن ۱۰ رقمی با رقم کنترل معتبر (الگوریتم mod 11)", "مثال: 0499370899"],
            ["جنسیت (F)", "فهرست کشویی: مرد / زن", "لیست‌ها (A2:A3)"],
            ["استان (G)", "فهرست کشویی ۳۱ استان (از جمله یزد)", "لیست‌ها (C2:C32)"],
            ["شهر (H)", "فهرست وابسته به استان انتخاب‌شده", "OFFSET + MATCH + COUNTIF"],
            ["سال تولد (I)", "فهرست کشویی ۱۳۰۰ تا سال جاری", f"لیست‌ها (L2:L{reference_year - MIN_YEAR + 2})"],
            ["ماه تولد (J)", "فهرست کشویی ۱ تا ۱۲", "لیست‌ها (J2:J13)"],
            ["روز تولد (K)", "فهرست کشویی ۱ تا ۳۱", "سازگاری با طول ماه در ستون P بررسی می‌شود"],
            ["تاریخ تولد (L)", "خودکار با TEXTJOIN به قالب YYYY/MM/DD", "ماه و روز دو رقمی می‌شوند"],
            ["سن (M)", "خودکار: سال مرجع منهای سال تولد", "RefYear برابر لیست‌ها Q2"],
            ["N، O و P (مخفی)", "بررسی خودکار کد ملی، شماره تماس و تاریخ تولد", "✓ معتبر یا ✗ نامعتبر (برای دیدن: Unhide)"],
            ["وضعیت رکورد (Q)", "معتبر / ناقص / نیازمند اصلاح", "جمع‌بندی سه بررسی بالا (تنها ستون نمایش‌داده‌شده)"],
        ],
        spans=[2, 3, 3],
    )
    g.spacer(10)

    # 4) Formulas ---------------------------------------------------------- #
    g.section("۴) فرمول‌های کلیدی (برای دیدن کامل، ستون C:H را باز کنید)")
    g.paragraph("توجه: در فایل xlsx توابع جدید مانند TEXTJOIN به‌صورت _xlfn.TEXTJOIN ذخیره می‌شوند؛ اکسل آن را TEXTJOIN نمایش می‌دهد و نیازی به تغییر نیست.",
                size=9, color=MUTED)
    g.formula_row(
        "تاریخ تولد (TEXTJOIN)",
        '=IF(COUNTA($I2:$K2)<3,"",TEXTJOIN("/",TRUE,$I2,TEXT($J2,"00"),TEXT($K2,"00")))',
    )
    g.formula_row("سن", '=IF($I2="","",RefYear-$I2)')
    g.formula_row(
        "وضعیت رکورد",
        '=IF(COUNTA($B2:$K2)=0,"",IF(COUNTBLANK($B2:$K2)>0,"ناقص",\n'
        'IF(AND(LEFT($N2,1)="✓",LEFT($O2,1)="✓",LEFT($P2,1)="✓"),\n'
        '"معتبر","نیازمند اصلاح")))')
    g.formula_row(
        "کد ملی معتبر (N — مخفی)",
        '=IF($E2="","",IF(AND(LEN($E2)=10,ISNUMBER(--$E2),$E2<>REPT(LEFT($E2,1),10),\n'
        'IF(MOD(SUMPRODUCT(--MID($E2,ROW(INDIRECT("1:9")),1),11-ROW(INDIRECT("1:9"))),11)<2,\n'
        '--RIGHT($E2)=MOD(SUMPRODUCT(--MID($E2,ROW(INDIRECT("1:9")),1),\n'
        '11-ROW(INDIRECT("1:9"))),11),--RIGHT($E2)=11-MOD(SUMPRODUCT(--MID($E2,\n'
        'ROW(INDIRECT("1:9")),1),11-ROW(INDIRECT("1:9"))),11))),"✓ معتبر","✗ نامعتبر"))')
    g.formula_row(
        "شماره تماس معتبر (O — مخفی)",
        '=IF($D2="","",IF(AND(LEN($D2)=11,ISNUMBER(--$D2),$D2<>REPT(LEFT($D2,1),11),\n'
        'OR(LEFT($D2,3)="090",LEFT($D2,3)="091",LEFT($D2,3)="092",LEFT($D2,3)="093",\n'
        'LEFT($D2,3)="099")),"✓ معتبر","✗ نامعتبر"))')
    g.formula_row(
        "تاریخ تولد معتبر (P — مخفی)",
        '=IF(COUNTA($I2:$K2)=0,"",IF(AND(ISNUMBER($I2),ISNUMBER($J2),ISNUMBER($K2),\n'
        '$I2>=1300,$I2<=RefYear,$J2>=1,$J2<=12,$K2>=1,\n'
        '$K2<=IF($J2<=6,31,IF($J2<=11,30,IF(OR(MOD($I2,33)=1,MOD($I2,33)=5,MOD($I2,33)=9,\n'
        'MOD($I2,33)=13,MOD($I2,33)=17,MOD($I2,33)=22,MOD($I2,33)=26,MOD($I2,33)=30),\n'
        '30,29)))),"✓ معتبر","✗ نامعتبر"))')
    g.formula_row(
        "شهر وابسته به استان (منبع لیست کشویی ستون H)",
        f"=OFFSET({L}!$F$1,MATCH($G2,{L}!$E:$E,0)-1,0,\nCOUNTIF({L}!$E:$E,$G2),1)",
        "OFFSET از F1 به اندازه جایگاه استان در ستون E جابه‌جا می‌شود",
    )
    g.formula_row(
        "۱۰ استان برتر داشبورد (برگه محاسبات؛ ردیف ۱۱ = رتبه ۱ برای نمایش در بالای نمودار)",
        '=IFERROR(INDEX($A$2:$A$32,MATCH(LARGE($C$2:$C$32,12-ROW()),$C$2:$C$32,0)),"")',
        "کلید رتبه‌بندی = تعداد + شماره ردیف / 100000 برای شکستن تساوی‌ها",
    )
    g.spacer(10)

    # 5) Validation sandbox ------------------------------------------------- #
    g.section("۵) آزمون سریع اعتبارسنجی (نتایج زنده از همان فرمول‌های برگه ثبت‌نام)")
    g.paragraph("مقادیر ستون «نتیجه زنده» با فرمول‌های واقعی workbook محاسبه می‌شوند و باید با ستون «انتظار» یکسان باشند. "
                "برای آزمودن دستی، می‌توانید مقادیر ستون‌های ورودی را تغییر دهید.",
                size=9.5, color=MUTED, fill="FBFCFE")
    g.spacer(4)

    valid_id_1 = generate_national_id("001234567")
    valid_id_2 = generate_national_id("049937089")
    bad_check = valid_id_2[:9] + str((int(valid_id_2[9]) + 1) % 10)

    tests = [
        ("شماره تماس", "09123456789", None, None, "phone"),
        ("شماره تماس", "09011234567", None, None, "phone"),
        ("شماره تماس", "08123456789", None, None, "phone"),
        ("شماره تماس", "0912345678", None, None, "phone"),
        ("شماره تماس", "0912345678a", None, None, "phone"),
        ("کد ملی", valid_id_1, None, None, "id"),
        ("کد ملی", valid_id_2, None, None, "id"),
        ("کد ملی", bad_check, None, None, "id"),
        ("کد ملی", "1111111111", None, None, "id"),
        ("کد ملی", "123456789", None, None, "id"),
        ("تاریخ تولد", 1403, 12, 30, "date"),
        ("تاریخ تولد", 1370, 5, 12, "date"),
        ("تاریخ تولد", 1404, 12, 30, "date"),
        ("تاریخ تولد", 1400, 8, 31, "date"),
        ("تاریخ تولد", 1405, 13, 1, "date"),
        ("تاریخ تولد", 1299, 1, 1, "date"),
    ]

    # header row of the sandbox table (spans: 2,1,1,1,2,1)
    g.grid(["آزمون", "ورودی ۱", "ورودی ۲", "ورودی ۳", "انتظار", "نتیجه زنده"],
           [], spans=[2, 1, 1, 1, 2, 1])

    first_test_row = g.row
    for i, (label, v1, v2, v3, kind) in enumerate(tests):
        r = g.row
        if kind == "phone":
            ok = is_valid_mobile(v1)
            live = f'=IF($C{r}="","",IF({phone_core(f"$C{r}")},"✓ معتبر","✗ نامعتبر"))'
        elif kind == "id":
            ok = is_valid_national_id(v1)
            live = f'=IF($C{r}="","",IF({id_core(f"$C{r}")},"✓ معتبر","✗ نامعتبر"))'
        else:
            ok = is_valid_persian_date(v1, v2, v3, reference_year)
            live = (f'=IF(COUNT($C{r}:$E{r})<3,"",IF({date_core(f"$C{r}", f"$D{r}", f"$E{r}")},'
                    f'"✓ معتبر","✗ نامعتبر"))')
        expected = "✓ معتبر" if ok else "✗ نامعتبر"

        values = [label, v1 if v1 is not None else "", v2 if v2 is not None else "",
                  v3 if v3 is not None else "", expected, live]
        spans = [2, 1, 1, 1, 2, 1]
        col = 1
        for (span, value) in zip(spans, values):
            c1, c2 = col, col + span - 1
            if span > 1:
                ws.merge_cells(start_row=r, start_column=c1, end_row=r, end_column=c2)
            top = ws.cell(row=r, column=c1, value=value)
            for c in range(c1, c2 + 1):
                cell = ws.cell(row=r, column=c)
                cell.border = border(BORDER)
                if i % 2 == 1:
                    cell.fill = solid("F8FAFC")
            top.font = font(9.5, bold=(c1 == 7), color=TEXT)
            top.alignment = center() if c1 >= 3 else right()
            if c1 == 3 and kind in ("phone", "id"):
                top.number_format = "@"
            col = c2 + 1
        ws.row_dimensions[r].height = 21
        g.row += 1

    last_test_row = g.row - 1
    ws.conditional_formatting.add(
        f"H{first_test_row}:H{last_test_row}",
        FormulaRule(formula=[f'LEFT(H{first_test_row},1)="✓"'], fill=solid(OK_FILL),
                    font=font(9.5, True, OK_FONT)))
    ws.conditional_formatting.add(
        f"H{first_test_row}:H{last_test_row}",
        FormulaRule(formula=[f'LEFT(H{first_test_row},1)="✗"'], fill=solid(ERR_FILL),
                    font=font(9.5, True, ERR_FONT)))
    g.spacer(10)

    # 6) How to use ---------------------------------------------------------- #
    g.section("۶) افزودن رکورد و کار با workbook")
    g.bullets([
        "برای ثبت کاربر جدید، به برگه «ثبت‌نام» بروید؛ نخستین ردیف خالی (در فایل نمونه، ردیف ۱۲۲ به بعد) را از ستون نام (B) تا روز تولد (K) پر کنید. ستون‌های ردیف، تاریخ تولد، سن، سه بررسی اعتبار (N تا P، مخفی) و وضعیت رکورد از پیش فرمول‌گذاری شده‌اند.",
        "اگر به بیش از ۳۰۰ ردیف نیاز دارید، در انتهای جدول (ردیف ۳۰۱) یک ردیف اضافه کنید یا محدوده جدول tblUsers را از تب Table Design گسترش دهید و فرمول‌های ستون‌های A و L تا Q را به ردیف جدید بکشید.",
        "برای پاک‌کردن داده‌های نمونه و شروع کار واقعی، ستون‌های B تا K را در ردیف‌های داده انتخاب و کلید Delete را بزنید؛ فرمول‌ها و قالب‌بندی‌ها دست‌نخورده می‌مانند.",
        "برای افزودن یا ویرایش استان و شهر، برگه «لیست‌ها» را از حالت محافظت خارج کنید (Review › Unprotect Sheet). شهرهای هر استان باید پشت سر هم و در ستون F باشند.",
        "سال مرجع در خانه Q2 برگه «لیست‌ها» به‌صورت خودکار از تاریخ سیستم محاسبه می‌شود (YEAR(TODAY())-621) و ظرفیت جدول در Q3 قابل تنظیم است.",
    ])
    g.spacer(10)

    # 7) Technical notes ------------------------------------------------------ #
    g.section("۷) نکات فنی و توسعه")
    g.bullets([
        "الگوریتم کد ملی: مجموع حاصل‌ضرب ۹ رقم اول در وزن‌های ۱۰ تا ۲ محاسبه و باقی‌مانده تقسیم بر ۱۱ گرفته می‌شود؛ اگر باقی‌مانده کمتر از ۲ باشد، رقم کنترل خودِ باقی‌مانده و در غیر این صورت ۱۱ منهای باقی‌مانده است. کدهای با ارقام یکسان (مانند 1111111111) نامعتبر محسوب می‌شوند.",
        "شماره تماس: ۱۱ رقم، شروع با 09، پیش‌شماره مجاز 090، 091، 092، 093 یا 099. ستون‌های ورودی متنی با قالب «@» تنظیم شده‌اند تا صفرهای ابتدایی حفظ شوند.",
        "تاریخ شمسی: ماه‌های ۱ تا ۶ سی‌ویک روز، ماه‌های ۷ تا ۱۱ سی روز و اسفند در سال کبیسه (باقی‌مانده تقسیم سال بر ۳۳ برابر ۱، ۵، ۹، ۱۳، ۱۷، ۲۲، ۲۶ یا ۳۰) سی روز است.",
        "برگه‌های «ثبت‌نام»، «داشبورد»، «لیست‌ها»، «راهنما» و «محاسبات» محافظت شده‌اند (بدون رمز)؛ در برگه «ثبت‌نام» فقط ستون‌های B تا K باز هستند.",
        "همه داده‌ها و نمودارها بدون ماکرو (xlsx) و بدون نیاز به افزونه کار می‌کنند. با تغییر هر ورودی، اکسل فرمول‌ها، شاخص‌ها و نمودارها را به‌صورت خودکار به‌روز می‌کند.",
        "این فایل با اسکریپت scripts/build_workbook.py به‌صورت بازتولیدپذیر ساخته می‌شود؛ برای مطالعه کد یا ساخت نسخه شخصی‌سازی‌شده به مخزن پروژه مراجعه کنید.",
    ])
    g.spacer(10)

    # 8) Disclaimer ---------------------------------------------------------- #
    g.section("۸) سلب مسئولیت — داده‌های نمونه (Synthetic Data)")
    g.paragraph(
        "تمام داده‌های نمونهٔ این فایل (برگهٔ «ثبت‌نام» و فایل data/sample_users.csv) به‌صورت تصادفی و ساختگی "
        "(Synthetic Data) با اسکریپت scripts/sample_data.py تولید شده‌اند و هیچ ارتباطی با افراد واقعی ندارند. "
        "نام‌ها، شماره تماس‌ها، کدهای ملی، استان‌ها و تاریخ‌های تولد صرفاً برای نمایش داشبورد و آزمون قواعد اعتبارسنجی هستند؛ "
        "هرگونه تشابه با افراد حقیقی کاملاً تصادفی است. از این داده‌ها نباید برای تصمیم‌گیری واقعی، تماس با افراد یا مقاصد حقوقی استفاده کرد.",
        fill="FBFCFE")

    # protect + print
    ws.page_setup.orientation = "portrait"
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.sheet_properties.pageSetUpPr = PageSetupProperties(fitToPage=True)
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    protect_sheet(ws)


# --------------------------------------------------------------------------- #
# Main
# --------------------------------------------------------------------------- #
def build(output: Path, samples: int = DEFAULT_COUNT, capacity: int = CAPACITY,
          reference_year: int = REFERENCE_YEAR, font_name: str | None = None) -> Path:
    global FONT_NAME
    FONT_NAME = font_name or resolve_font_name(DEFAULT_FONT_NAME, FALLBACK_FONT)
    records = generate_records(count=samples, seed=1405, reference_year=1405)

    wb = Workbook()
    wb.remove(wb.active)
    # Workbook default font: every cell (styled, unstyled or newly added by the
    # user) inherits Vazirmatn FD (Persian digits) instead of Calibri.
    default_font = Font(name=FONT_NAME, size=10)
    wb._fonts[0] = default_font
    wb._named_styles["Normal"].font = default_font

    build_lists(wb, reference_year)        # lists first: validation rules reference them
    build_calc(wb, capacity)               # hidden helper tables for the charts
    build_guide(wb, reference_year)
    build_data(wb, records, capacity)
    build_dashboard(wb, capacity)          # charts read the hidden calc sheet

    # Final tab order: dashboard, form, lists, guide, hidden calc
    wb._sheets = [wb[SHEET_DASH], wb[SHEET_DATA], wb[SHEET_LISTS], wb[SHEET_GUIDE], wb[SHEET_CALC]]

    # Defined names used by formulas and data validation
    wb.defined_names.add(DefinedName("RefYear", attr_text=f"{L}!$Q$2"))
    wb.defined_names.add(DefinedName("Capacity", attr_text=f"{L}!$Q$3"))

    # Workbook metadata
    wb.properties.title = "سامانه ثبت‌نام کاربران"
    wb.properties.subject = "فرم ثبت‌نام، اعتبارسنجی داده و داشبورد تحلیلی در اکسل"
    wb.properties.creator = "User Registration Workbook"
    wb.properties.keywords = "Excel, Dashboard, Data Validation, National ID, Persian Date, TEXTJOIN"
    wb.properties.description = (
        "سامانه ثبت‌نام کاربران با داشبورد پویا، نمودارها، اعتبارسنجی کد ملی و شماره تماس، "
        "فهرست وابسته استان/شهر و تاریخ تولد شمسی"
    )
    wb.properties.category = "User Registration"
    wb.calculation.fullCalcOnLoad = True
    wb.active = 0

    output.parent.mkdir(parents=True, exist_ok=True)
    wb.save(output)
    apply_theme_font(output, FONT_NAME)
    return output


def main() -> None:
    parser = argparse.ArgumentParser(description="Build the user registration workbook.")
    parser.add_argument("--output", type=Path, default=DEFAULT_OUTPUT)
    parser.add_argument("--samples", type=int, default=DEFAULT_COUNT)
    parser.add_argument("--capacity", type=int, default=CAPACITY)
    parser.add_argument("--year", type=int, default=REFERENCE_YEAR)
    parser.add_argument("--font", default=DEFAULT_FONT_NAME,
                        help="Workbook font family (default: Vazirmatn FD, Persian digits)")
    parser.add_argument("--fallback-font", default=FALLBACK_FONT,
                        help="Font used when --font is not installed (default: Tahoma)")
    args = parser.parse_args()

    chosen_font = resolve_font_name(args.font, args.fallback_font)
    path = build(args.output, args.samples, args.capacity, args.year, font_name=chosen_font)
    print(f"Workbook written: {path.name} ({path.stat().st_size / 1024:.0f} KB, font: {chosen_font})")


if __name__ == "__main__":
    main()
