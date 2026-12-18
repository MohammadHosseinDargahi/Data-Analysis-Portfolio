#!/usr/bin/env python3
"""Build the finished sales-analytics workbook from the source snapshot.

The source snapshot in ``data/northwind_source_snapshot.xlsx`` holds the
standard database structure (Categories / Products / Orders / OrderDetails
tables), the row-level XLOOKUP model, seven PivotTables and their charts,
and the KPI dashboard.  This script copies that structure unchanged and
applies the presentation layer:

* Persian font (Vazirmatn, with Tahoma as the automatic fallback),
* Persian number formats (``[$-fa-IR,16]``) for numbers, money, percents
  and dates -- display only, stored values and formulas are untouched,
* correct freeze panes on every sheet,
* hidden helper columns / helper sheet (no visual clutter),
* a Persian workbook guide sheet (``راهنما``) with a permanent
  synthetic-data disclaimer,
* theme and pivot-cache number formats set inside the package so that
  PivotTables keep the Persian format and font after Excel Refresh All.

Usage::

    python scripts/build_workbook.py
    python scripts/build_workbook.py --source data/northwind_source_snapshot.xlsx \
        --output Northwind_Sales_Analytics.xlsx
"""

from __future__ import annotations

import argparse
import copy
import re
import zipfile
from pathlib import Path
import xml.etree.ElementTree as ET

from openpyxl import load_workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import coordinate_to_tuple, get_column_letter
from openpyxl.worksheet.hyperlink import Hyperlink
from openpyxl.worksheet.views import Pane, Selection

FONT_NAME = "Vazirmatn"
GUIDE_SHEET = "راهنما"
SOURCE_SHEET = "Read Me"

FA_INT = "[$-fa-IR,16]#,##0"
FA_MONEY = "[$-fa-IR,16]#,##0.00"
FA_PCT = "[$-fa-IR,16]0.00%"
FA_DATE = "[$-fa-IR,16]yyyy/mm/dd"
FA_AXIS_K = '[$-fa-IR,16]0,"k"'

# Freeze panes: header rows stay visible; key columns stay visible only
# where the sheet is wide enough to need them (OrderDetails, reports).
FREEZE_PANES = {
    "Dashboard": "A8",          # title + filter + KPI cards
    "Quarterly": "B7",
    "Monthly": "B7",
    "Product Rank": "B7",
    "Category Rank": "B7",
    "Customer Rank": "B7",
    "Category Quarter": "B7",
    "Category Month": "B7",
    "Category": "A2",           # header row only
    "Product": "A2",            # header row only
    "Orders": "A2",             # header row only
    "OrderDetails": "C2",       # header + OrderID / ProductID keys
    "Price Review": "A4",       # title + navigation row
    "Data Validation": "A4",    # title + navigation row
    "Metrics": "A2",            # header row (helper sheet, hidden)
    GUIDE_SHEET: "A4",          # title + navigation row
}

# Persian number format per column for the data tables (by sheet title).
COLUMN_FORMATS = {
    "Category": {"A": FA_INT},
    "Product": {"A": FA_INT, "C": FA_INT, "D": FA_INT, "F": FA_MONEY},
    "Orders": {"A": FA_INT, "C": FA_DATE},
    "OrderDetails": {
        "A": FA_INT, "B": FA_INT, "C": FA_MONEY, "D": FA_INT,
        "E": FA_PCT, "G": FA_DATE, "H": FA_MONEY,
    },
    "Metrics": {"A": FA_INT, "B": FA_MONEY, "C": FA_INT, "D": FA_INT},
}

REPORT_SHEETS = [
    "Quarterly", "Monthly", "Product Rank", "Category Rank",
    "Customer Rank", "Category Quarter", "Category Month",
]
# Rank charts must label every bar (no skipped category labels).
FULL_LABEL_CHART_SHEETS = {"Product Rank", "Customer Rank"}

DARK = "142C43"
TEAL = "168A91"
BLUE = "365B80"
LIGHT = "F1F5F9"
LIGHT_GREEN = "E2F4F3"
AMBER = "FFF3CD"


def set_font_everywhere(wb) -> None:
    """Set the workbook font, preserving size / weight / colour per cell."""
    for ws in wb.worksheets:
        for cell in ws._cells.values():
            if cell.font is not None:
                new_font = copy.copy(cell.font)
                new_font.name = FONT_NAME
                cell.font = new_font
    try:
        normal = wb.named_styles["Normal"]
        font = copy.copy(normal.font)
        font.name = FONT_NAME
        normal.font = font
    except Exception:
        pass


def apply_number_formats(wb) -> None:
    for sheet, columns in COLUMN_FORMATS.items():
        ws = wb[sheet]
        for col_letter, fmt in columns.items():
            for cell in ws[f"{col_letter}2:{col_letter}{ws.max_row}"]:
                for c in cell:
                    c.number_format = fmt
    # Pivot report areas: every numeric cell is a sales amount.
    for sheet in REPORT_SHEETS:
        ws = wb[sheet]
        for row in ws.iter_rows(min_row=5, max_col=ws.max_column):
            for cell in row:
                if isinstance(cell.value, (int, float)) and not isinstance(cell.value, bool):
                    cell.number_format = FA_MONEY
    # Dashboard KPI cards.
    dash = wb["Dashboard"]
    dash["B6"].number_format = FA_MONEY
    dash["F6"].number_format = FA_INT
    dash["J6"].number_format = FA_INT
    dash["N6"].number_format = FA_MONEY


def _set_freeze_panes(ws, freeze_cell: str) -> None:
    """Set frozen panes by replacing the pane/selection elements directly.

    Assigning ``ws.freeze_panes`` on a sheet that already has frozen panes
    makes openpyxl append empty duplicate ``<selection>`` elements, which
    Excel rejects.  Rebuilding the pane and its selections from scratch
    keeps the sheet valid on every sheet, frozen or not.
    """
    row, col = coordinate_to_tuple(freeze_cell)
    x_split, y_split = col - 1, row - 1
    view = ws.sheet_view
    if x_split and y_split:
        active_pane = "bottomRight"
        selections = [
            Selection(pane="topRight", activeCell=f"{get_column_letter(col)}1",
                      sqref=f"{get_column_letter(col)}1"),
            Selection(pane="bottomLeft", activeCell=f"A{row}", sqref=f"A{row}"),
            Selection(pane="bottomRight", activeCell=freeze_cell, sqref=freeze_cell),
        ]
    elif y_split:
        active_pane = "bottomLeft"
        selections = [
            Selection(pane="bottomLeft", activeCell=freeze_cell, sqref=freeze_cell),
        ]
    else:
        active_pane = "topRight"
        selections = [
            Selection(pane="topRight", activeCell=freeze_cell, sqref=freeze_cell),
        ]
    view.pane = Pane(
        xSplit=x_split or None, ySplit=y_split or None,
        topLeftCell=freeze_cell, activePane=active_pane, state="frozen",
    )
    view.selection = selections


def apply_freeze_and_visibility(wb) -> None:
    for title, cell in FREEZE_PANES.items():
        if title in wb.sheetnames:
            _set_freeze_panes(wb[title], cell)
    details = wb["OrderDetails"]
    # Month / Quarter are pivot keys; hidden so the table stays readable.
    details.column_dimensions["K"].hidden = True
    details.column_dimensions["L"].hidden = True
    # Helper sheet stays hidden from the sheet-tab bar.
    wb["Metrics"].sheet_state = "hidden"


def _guide_cell(ws, row, col, value, *, bold=False, size=11, fill=None,
                font_color="142C43", align_right=True, height=None):
    cell = ws.cell(row=row, column=col, value=value)
    cell.font = Font(name=FONT_NAME, size=size, bold=bold, color=font_color)
    if fill:
        cell.fill = PatternFill(start_color=fill, end_color=fill, fill_type="solid")
    cell.alignment = Alignment(
        horizontal="right" if align_right else "left",
        vertical="center", wrap_text=True, readingOrder=2 if align_right else 0,
    )
    if height:
        ws.row_dimensions[row].height = height
    return cell


def _est_height(text: str, chars_per_line: int = 78) -> float:
    lines = max(1, -(-len(text) // chars_per_line))
    return max(24.0, lines * 19.5 + 8)


GUIDE_SECTIONS = [
    ("دامنهٔ داده‌ها",
     "داده‌ها بازهٔ ۴ ژوئیهٔ ۱۹۹۶ تا ۶ مهٔ ۱۹۹۸ را پوشش می‌دهند: ۸۳۰ سفارش، ۸۹ مشتری، "
     "۷۷ محصول و ۸ دسته. ماه‌ها و فصل‌های ابتدا و انتهای بازه ناقص‌اند؛ بنابراین پایین‌بودن "
     "فروش در انتهای نمودار به معنای افت عملکرد نیست. مبالغ با واحد پولی منبع ثبت شده‌اند و "
     "شناسهٔ مشتری، تنها برچسب مشتری در دادهٔ ورودی است."),
    ("مدل داده و فرمول‌های ردیفی",
     "در OrderDetails، ستون‌های F و G با XLOOKUP بر اساس OrderID از Orders نام مشتری و تاریخ "
     "سفارش را می‌آورند. ستون H فروش خالص هر ردیف است: UnitPrice × Quantity × (1 − Discount). "
     "در Product، ستون G نام دسته را بر اساس CategoryID از Category می‌آورد. سپس در OrderDetails، "
     "ستون‌های I و J با XLOOKUP بر اساس ProductID از Product نام دسته و نام محصول را می‌آورند. "
     "ستون‌های K و L کلید سال‑ماه و سال‑فصل‌اند و فقط برای Pivot استفاده می‌شوند."),
    ("تحلیل‌های هفت‌گانه",
     "هفت PivotTable روی جدول OrderDetails ساخته شده است: روند فروش فصلی، روند فروش ماهانه، "
     "پرفروش‌ترین محصول‌ها، پرفروش‌ترین دسته‌های محصول، مشتریانی با بیشترین خرید، فروش دسته‌های "
     "مختلف در فصل‌های مختلف، و روند فروش هر دسته در ماه‌های مختلف. هر برگهٔ گزارش یک PivotChart "
     "و یک برداشت کلیدی دارد. مجموع فروش خالص مبنا ۱٬۲۶۵٬۷۹۳٫۰۴ واحد پولی است."),
    ("داشبورد مدیریتی و فیلتر دسته",
     "در کادر KPI CATEGORY در داشبورد یک دسته انتخاب کنید تا چهار شاخص — فروش خالص، تعداد سفارش "
     "یکتا، تعداد مشتری یکتا و متوسط ارزش سفارش — برای همان دسته محاسبه شود (برگهٔ مخفی Metrics هر "
     "سفارش و مشتری را فقط یک‌بار می‌شمارد). نمودارهای داشبورد از خروجی Pivotها تغذیه می‌شوند و کل "
     "داده را نشان می‌دهند. پس از هر تغییر داده، Data ▸ Refresh All را اجرا کنید."),
    ("قواعد به‌روزرسانی",
     "محاسبه را روی Automatic بگذارید. پس از افزودن یا ویرایش ردیف در جدول‌های داده، Refresh All "
     "را اجرا کنید و ترتیب نزولی رتبه‌بندی‌ها را بازبینی کنید. محدوده‌های منبع ثابت و بر اساس دادهٔ "
     "تحویلی تعریف شده‌اند؛ برای افزودن رکورد جدید، محدودهٔ جدول‌ها، فرمول‌ها و ارجاع Pivotها را "
     "هم‌گام به‌روزرسانی کنید."),
    ("چرا قیمت‌ها متفاوت‌اند؟",
     "قیمت واحد در OrderDetails قیمت ثبت‌شدهٔ معامله است، اما Product فقط یک قیمت مرجع برای هر "
     "محصول نگه می‌دارد. در ۶۵۸ ردیف (۳۰٫۵٪) قیمت معامله با قیمت مرجع فرق دارد و آخرین اختلاف "
     "مربوط به ۴ آوریل ۱۹۹۷ است. تخفیف عامل جداگانه‌ای است: در سفارش ۱۰۹۴۴ قیمت ۲۱ با تخفیف ۲۵٪ به "
     "۱۵٫۷۵ برای هر واحد می‌رسد. تغییر فهرست قیمت یا شرایط مذاکره‌شده می‌تواند علت باشد، اما داده‌ها "
     "علت قطعی را اثبات نمی‌کنند. جزئیات و مثال‌ها در برگهٔ Price Review آمده است."),
    ("برگه‌ها و ستون‌های کمکی مخفی",
     "ستون‌های K و L در OrderDetails (کلیدهای ماه و فصل) و برگهٔ Metrics مخفی‌اند تا نمای اصلی "
     "شلوغ نشود؛ فرمول‌ها و Pivotها همچنان از آن‌ها استفاده می‌کنند. برای مشاهدهٔ ستون‌ها روی "
     "سرستون‌ها راست‌کلیک و Unhide را بزنید؛ برای برگهٔ Metrics روی زبانهٔ برگه‌ها راست‌کلیک و "
     "Unhide را انتخاب کنید."),
    ("تثبیت سطر و ستون برگه‌ها",
     "جدول‌های داده فقط ردیف عنوان را ثابت می‌کنند (A2). در OrderDetails ردیف عنوان به‌همراه "
     "ستون‌های کلیدی OrderID و ProductID ثابت‌اند (C2). در برگه‌های گزارش، عنوان برگه و برداشت "
     "کلیدی و ردیف‌های عنوان Pivot ثابت می‌مانند و برچسب ردیف‌ها نیز ثابت است (B7). در داشبورد، "
     "عنوان، فیلتر دسته و کارت‌های KPI ثابت می‌مانند (A8)."),
    ("فونت و قالب فارسی اعداد و تاریخ‌ها",
     "فونت همهٔ برگه‌ها Vazirmatn است و در نبود آن، Excel به‌صورت خودکار Tahoma را جایگزین "
     "می‌کند. قالب‌های عددی و تاریخی با قالب منطقه‌ای فارسی (fa-IR) تنظیم شده‌اند؛ فقط نمایش عوض "
     "می‌شود و مقدارها و فرمول‌ها دست‌نخورده‌اند. توجه: این قالب در منطقهٔ فارسی، تاریخ ذخیره‌شده را در "
     "تقویم جلالی نمایش می‌دهد (برای مثال تاریخ ۱۹۹۶/۰۷/۰۴ به‌صورت ۱۳۷۵/۰۴/۱۴ دیده می‌شود). "
     "کلیدهای ماه و فصل در ستون‌های K و L برای پایداری گروه‌بندی Pivot به‌صورت متن ISO مانند "
     "1996-07 باقی مانده‌اند."),
    ("کنترل کیفیت و انطباق جمع‌ها",
     "برگهٔ Data Validation کلیدهای اصلی، روابط بین جدول‌ها، پوشش فرمول‌ها و انطباق هر هفت "
     "گزارش با مجموع فروش ردیفی را کنترل می‌کند؛ همهٔ کنترل‌ها باید PASS باشند. پس از هر "
     "Refresh می‌توانید این برگه را بازبینی کنید."),
    ("سلب مسئولیت — دادهٔ نمونهٔ مصنوعی",
     "داده‌های این فایل، دادهٔ نمونه و مصنوعی برای نمایش هستند و با مقادیر تصادفی و بازسازی‌شده "
     "ساخته شده‌اند؛ نام‌ها، قیمت‌ها، تاریخ‌ها و مبالغ، دادهٔ واقعی یک کسب‌وکار نیستند و نباید "
     "مبنای تصمیم‌گیری تجاری قرار گیرند. این سلب مسئولیت در مستندات پروژه نیز تکرار شده است. "
     "Sample data are synthetic and for demonstration only."),
    ("بازتولید و اعتبارسنجی با پایتون",
     "بازسازی فایل از روی دادهٔ پایه: scripts/build_workbook.py — اعتبارسنجی ساختار و داده‌ها: "
     "scripts/validate_workbook.py — تست‌های خودکار: python -m pytest. برای بازمحاسبه و بررسی در "
     "Excel ویندوز از scripts/verify_with_excel.ps1 و برای گرفتن تصویر از برگه‌ها از "
     "scripts/make_screenshots.ps1 استفاده کنید."),
]

GUIDE_NAV = [
    ("Dashboard", "داشبورد مدیریتی؛ کارت‌های KPI و پنج نمودار زنده."),
    ("Quarterly", "روند فروش فصلی؛ بیشینه در فصل اول ۱۹۹۸ با ۲۹۸٬۴۹۱٫۵۵."),
    ("Monthly", "روند فروش ماهانه؛ بیشینه در آوریل ۱۹۹۸ با ۱۲۳٬۷۹۸٫۶۸."),
    ("Product Rank", "پرفروش‌ترین محصول‌ها؛ در صدر: Côte de Blaye با ۱۴۱٬۳۹۶٫۷۳."),
    ("Category Rank", "پرفروش‌ترین دسته‌ها؛ Beverages و Dairy Products در دو جایگاه نخست‌اند."),
    ("Customer Rank", "مشتریان برتر؛ در صدر: QUICK با ۱۱۰٬۲۷۷٫۳۰."),
    ("Category Quarter", "فروش هر دسته در فصل‌های مختلف؛ پیک Beverages در فصل اول ۱۹۹۸."),
    ("Category Month", "روند ماهانهٔ هر دسته؛ بیشینه برای Dairy Products در آوریل ۱۹۹۸."),
    ("OrderDetails", "دادهٔ ردیفی؛ فرمول‌های XLOOKUP و فروش خالص هر ردیف."),
    ("Orders", "شناسهٔ سفارش، مشتری و تاریخ هر سفارش."),
    ("Product", "مشخصات محصول و نام دسته با XLOOKUP."),
    ("Category", "فهرست دسته‌های محصول و توضیح هر دسته."),
    ("Price Review", "بررسی اختلاف قیمت معامله و قیمت مرجع محصول."),
    ("Data Validation", "کنترل کلیدها، روابط و انطباق جمع‌های گزارش‌ها."),
]


def build_guide_sheet(wb) -> None:
    ws = wb[GUIDE_SHEET]
    # Remove every existing row below the navigation row; the guide is
    # rewritten completely instead of patching individual cells.
    for row in list(ws.iter_rows(min_row=5, max_row=ws.max_row)):
        for cell in row:
            cell.value = None
            cell.hyperlink = None
    ws.sheet_view.rightToLeft = True
    ws.sheet_view.showGridLines = False
    ws.sheet_view.zoomScale = 90
    ws.column_dimensions["A"].width = 30
    ws.column_dimensions["B"].width = 108

    title = ws["A1"]
    title.value = "راهنما    /    NORTHWIND SALES ANALYTICS"
    title.font = Font(name=FONT_NAME, size=17, bold=True, color="FFFFFF")
    title.fill = PatternFill(start_color=DARK, end_color=DARK, fill_type="solid")
    title.alignment = Alignment(horizontal="right", vertical="center", readingOrder=2)
    for r in (1, 2):
        ws.row_dimensions[r].height = 26

    nav_a = _guide_cell(ws, 3, 1, "داشبورد مدیریتی", bold=True, size=10,
                        fill=BLUE, font_color="FFFFFF")
    nav_a.hyperlink = Hyperlink(ref=nav_a.coordinate, location="'Dashboard'!A1")
    nav_b = _guide_cell(ws, 3, 2, "راهنما", bold=True, size=10,
                        fill=BLUE, font_color="FFFFFF")
    nav_b.hyperlink = Hyperlink(ref=nav_b.coordinate, location=f"'{GUIDE_SHEET}'!A1")
    ws.row_dimensions[3].height = 22
    ws.row_dimensions[4].height = 8

    row = 5
    for label, text in GUIDE_SECTIONS:
        is_disclaimer = label.startswith("سلب مسئولیت")
        fill_a = AMBER if is_disclaimer else TEAL
        fill_b = AMBER if is_disclaimer else (LIGHT if row % 2 == 1 else "FFFFFF")
        _guide_cell(ws, row, 1, label, bold=True, size=10, fill=fill_a,
                    font_color="142C43" if is_disclaimer else "FFFFFF")
        _guide_cell(ws, row, 2, text, size=11, fill=fill_b,
                    height=_est_height(text))
        row += 1

    _guide_cell(ws, row, 1, "ناوبری سریع", bold=True, size=10, fill=BLUE,
                font_color="FFFFFF")
    _guide_cell(ws, row, 2, "برای رفتن به هر برگه، روی نام آن کلیک کنید.", size=11,
                fill=LIGHT, height=24)
    row += 1
    nav_start = row
    for i, (sheet, desc) in enumerate(GUIDE_NAV):
        fill_b = LIGHT if i % 2 == 0 else "FFFFFF"
        link = _guide_cell(ws, row, 1, sheet, bold=True, size=10, fill=fill_b,
                           font_color=BLUE, align_right=False)
        link.hyperlink = Hyperlink(ref=link.coordinate, location=f"'{sheet}'!A1")
        link.alignment = Alignment(horizontal="left", vertical="center")
        _guide_cell(ws, row, 2, desc, size=11, fill=fill_b, height=_est_height(desc))
        row += 1

    ws.print_area = f"A1:B{row - 1}"
    ws.print_title_rows = "1:3"
    ws.page_setup.orientation = "landscape"
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.oddHeader.center.text = "Northwind Sales Analytics — راهنما"
    ws.oddHeader.center.size = 10
    _ = nav_start


def update_cross_links(wb) -> None:
    """Point every 'Read Me' hyperlink at the renamed guide sheet."""
    for ws in wb.worksheets:
        for cell in ws._cells.values():
            link = cell.hyperlink
            if link is not None and link.location and SOURCE_SHEET in link.location:
                link.location = link.location.replace(SOURCE_SHEET, GUIDE_SHEET)
    for title in ("Price Review", "Data Validation"):
        if title in wb.sheetnames:
            wb[title]["B3"].value = GUIDE_SHEET
    dash = wb["Dashboard"]
    # Append the synthetic-data note to the dashboard footer line.
    footer = dash["B40"].value
    note = "  •  Sample data are synthetic demonstration data — see the guide sheet (Disclaimer)."
    if isinstance(footer, str) and "synthetic" not in footer.lower():
        dash["B40"].value = footer.rstrip() + note
    dash["B40"].alignment = Alignment(
        horizontal="left", vertical="center", wrap_text=True, indent=1)
    dash.row_dimensions[40].height = 34
    # Price Review follows the seven analyses in reading order.
    price = wb["Price Review"]
    if isinstance(price["A1"].value, str):
        price["A1"].value = price["A1"].value.replace("06", "08", 1)


def rename_guide(wb) -> None:
    ws = wb[SOURCE_SHEET]
    ws.title = GUIDE_SHEET


# --------------------------------------------------------------------------
# Package-level rewrites (theme fonts, pivot number formats, chart fonts).
# These make the Persian presentation survive an Excel Refresh All, which
# otherwise restores pivot cell fonts/formats from the pivot definition.
# --------------------------------------------------------------------------
DRAWING_NS = "http://schemas.openxmlformats.org/drawingml/2006/main"


def _rewrite_theme(xml_bytes: bytes) -> bytes:
    ET.register_namespace("a", DRAWING_NS)
    root = ET.fromstring(xml_bytes)
    ns = {"a": DRAWING_NS}
    for tag in ("majorFont", "minorFont"):
        el = root.find(f".//a:{tag}", ns)
        if el is None:
            continue
        for child_tag in ("latin", "cs"):
            child = el.find(f"a:{child_tag}", ns)
            if child is not None:
                child.set("typeface", FONT_NAME)
    return (b'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n'
            + ET.tostring(root, encoding="UTF-8"))


def _allocate_fa_money_format(styles_xml: str) -> tuple[str, int]:
    existing = re.findall(r'numFmtId="(\d+)"', styles_xml)
    custom_ids = [int(i) for i in existing if int(i) >= 164]
    fmt_id = (max(custom_ids) + 1) if custom_ids else 164
    entry = f'<numFmt numFmtId="{fmt_id}" formatCode="{FA_MONEY}"/>'
    match = re.search(r'<numFmts count="(\d+)">', styles_xml)
    if match:
        count = int(match.group(1))
        styles_xml = styles_xml.replace(
            match.group(0), f'<numFmts count="{count + 1}">{entry}', 1)
    elif "<numFmts" in styles_xml:
        styles_xml = re.sub(r'<numFmts[^>]*/>', f'<numFmts count="1">{entry}</numFmts>', styles_xml, count=1)
    else:
        styles_xml = styles_xml.replace(
            "</styleSheet>", f'<numFmts count="1">{entry}</numFmts></styleSheet>', 1)
    return styles_xml, fmt_id


def _chart_signature(text: str) -> tuple:
    # Source charts use the ``c:`` prefix; openpyxl writes the chart
    # namespace as the default namespace, so the prefix is optional here.
    pivot = re.search(r"<(?:c:)?pivotSource><(?:c:)?name>\[[^\]]+\.xlsx\]([^<]+)</(?:c:)?name>", text)
    title = re.search(r"<(?:c:)?title>.*?<a:t[^>]*>([^<]*)</a:t>", text, re.S)
    refs = re.findall(r"<(?:c:)?f>([^<]+)</(?:c:)?f>", text)
    return (
        pivot.group(1) if pivot else "",
        title.group(1).strip() if title else "",
        refs[0] if refs else "",
        refs[1] if len(refs) > 1 else "",
    )


def _stitched_chart_xml(source_text: str, output_name: str) -> str:
    """Targeted edits on an original chart part (font, formats, labels)."""
    text = source_text
    text = text.replace('typeface="Calibri Light"', f'typeface="{FONT_NAME}"')
    text = text.replace('typeface="Calibri"', f'typeface="{FONT_NAME}"')
    # PivotChart source names embed the workbook file name.
    text = re.sub(r"\[[^\]]+\.xlsx\]", f"[{output_name}]", text)
    # Persian axis / data-label number formats.
    text = text.replace('formatCode="0,&quot;k&quot;"', f'formatCode="{FA_AXIS_K.replace(chr(34), "&quot;")}"')
    text = text.replace('formatCode="#,##0"', f'formatCode="{FA_INT}"')
    # Rank charts: show every category label.
    if "NorthwindPivot3" in text or "NorthwindPivot5" in text:
        text = re.sub(r'<c:tickLblSkip val="\d+"/>', '<c:tickLblSkip val="1"/>', text)
    # Horizontal bar charts: Vazirmatn labels are taller than the
    # originals, so Excel auto-skips alternate labels at 10pt.  Shrinking
    # the category-axis font keeps every label visible.
    if '<c:barDir val="bar"/>' in text:
        text = re.sub(
            r"<c:catAx>.*?</c:catAx>",
            lambda m: m.group(0).replace('sz="1000"', 'sz="800"'),
            text, flags=re.S,
        )
    return text


def _load_package(path: Path) -> tuple[dict, list]:
    with zipfile.ZipFile(path, "r") as zin:
        parts = {name: zin.read(name) for name in zin.namelist()}
        order = zin.infolist()
    return parts, order


def _sheet_part_map(parts: dict) -> dict:
    """Sheet name -> worksheet part path, from workbook.xml + its rels."""
    wb_xml = parts["xl/workbook.xml"].decode("utf-8")
    rels_xml = parts["xl/_rels/workbook.xml.rels"].decode("utf-8")
    rel_map = {}
    for tag in re.findall(r"<Relationship[^>]+>", rels_xml):
        mid = re.search(r'Id="(rId\d+)"', tag)
        mtg = re.search(r'Target="([^"]+)"', tag)
        if mid and mtg:
            rel_map[mid.group(1)] = mtg.group(1)
    mapping = {}
    for name, rid in re.findall(r'<sheet name="([^"]+)"[^>]*r:id="(rId\d+)"', wb_xml):
        target = rel_map.get(rid, "")
        if target.startswith("/"):
            part = target[1:]
        elif target.startswith("xl/"):
            part = target
        else:
            part = "xl/" + target
        mapping[name] = part
    return mapping


def _part_identity_maps(src_parts: dict, trn_parts: dict) -> dict:
    """Identity -> source part path, for drawings/tables/pivots."""
    def chart_sig_of_drawing(parts, drawing_part):
        rels_part = "xl/drawings/_rels/" + Path(drawing_part).name + ".rels"
        if rels_part not in parts:
            return None
        rels_xml = parts[rels_part].decode("utf-8")
        mtg = re.search(r'Target="([^"]*charts/chart\d+\.xml)"', rels_xml)
        if not mtg:
            return None
        chart_part = "xl/charts/" + Path(mtg.group(1)).name
        if chart_part not in parts:
            return None
        return _chart_signature(parts[chart_part].decode("utf-8"))

    def drawing_by_signature(parts):
        result = {}
        for name in parts:
            if re.match(r"xl/drawings/drawing\d+\.xml$", name):
                sig = chart_sig_of_drawing(parts, name)
                if sig:
                    result[sig] = name
        return result

    def by_regex_name(parts, pattern, name_regex):
        result = {}
        for name in parts:
            if re.match(pattern, name):
                m = re.search(name_regex, parts[name].decode("utf-8", "ignore"))
                if m:
                    result[m.group(1)] = name
        return result

    return {
        "drawing": drawing_by_signature(src_parts),
        "drawing_trn": drawing_by_signature(trn_parts),
        "table": by_regex_name(src_parts, r"xl/tables/table\d+\.xml$", r'<table[^>]*\bname="([^"]+)"'),
        "pivot": by_regex_name(src_parts, r"xl/pivotTables/pivotTable\d+\.xml$", r'name="(NorthwindPivot\d+)"'),
    }


def _remap_worksheet_rels(rels_xml: str, trn_parts: dict, identities: dict) -> str:
    """Point transformed worksheet rels at the matching source parts."""
    def resolve(kind, target):
        part = target[1:] if target.startswith("/") else "xl/" + target.replace("../", "", 1) if target.startswith("../") else target
        part = re.sub(r"^xl/xl/", "xl/", part)
        if part not in trn_parts:
            part = "xl/" + Path(target).name if False else part
        return part

    def replace_target(old_target, new_target):
        nonlocal rels_xml
        rels_xml = rels_xml.replace(f'Target="{old_target}"', f'Target="{new_target}"', 1)

    for tag in re.findall(r"<Relationship[^>]+>", rels_xml):
        mid = re.search(r'Type="([^"]+)"', tag)
        mtg = re.search(r'Target="([^"]+)"', tag)
        if not (mid and mtg):
            continue
        rtype, target = mid.group(1), mtg.group(1)
        # Normalise the transformed part path for identity lookups.
        tpart = target[1:] if target.startswith("/") else target
        tpart = re.sub(r"^xl/drawings/", "xl/drawings/", tpart)
        if tpart.startswith("../"):
            tpart = "xl/" + tpart[3:]
        if rtype.endswith("/drawing") and tpart in trn_parts:
            # Signature of the chart embedded in the transformed drawing.
            rels_part = "xl/drawings/_rels/" + Path(tpart).name + ".rels"
            sig = None
            if rels_part in trn_parts:
                m2 = re.search(r'Target="([^"]*charts/chart\d+\.xml)"', trn_parts[rels_part].decode("utf-8"))
                if m2:
                    cpart = "xl/charts/" + Path(m2.group(1)).name
                    if cpart in trn_parts:
                        sig = _chart_signature(trn_parts[cpart].decode("utf-8"))
            src_drawing = identities["drawing"].get(sig) if sig else None
            if src_drawing:
                replace_target(target, "/" + src_drawing)
        elif rtype.endswith("/pivotTable") and tpart in trn_parts:
            m2 = re.search(r'name="(NorthwindPivot\d+)"', trn_parts[tpart].decode("utf-8", "ignore"))
            if m2 and m2.group(1) in identities["pivot"]:
                replace_target(target, "/" + identities["pivot"][m2.group(1)])
        elif rtype.endswith("/table") and tpart in trn_parts:
            m2 = re.search(r'<table[^>]*\bname="([^"]+)"', trn_parts[tpart].decode("utf-8", "ignore"))
            if m2 and m2.group(1) in identities["table"]:
                replace_target(target, "/" + identities["table"][m2.group(1)])
    return rels_xml


def _edit_workbook_xml(xml_text: str, guide_last_row: int) -> str:
    """Rename/move the guide sheet in the source workbook.xml.

    The source workbook.xml is kept (openpyxl's version makes Excel
    render charts with default styling); only the guide tab is renamed
    to its Persian name, moved behind the dashboard, and the local
    print-area indexes are remapped to the new tab order.
    """
    sheet_tags = re.findall(r"<sheet [^>]*/>", xml_text)
    if len(sheet_tags) != 16:
        return xml_text
    guide_index = next(i for i, t in enumerate(sheet_tags) if SOURCE_SHEET in t)
    new_order = [0, guide_index] + [i for i in range(len(sheet_tags)) if i not in (0, guide_index)]
    reordered = [sheet_tags[i] for i in new_order]
    reordered[1] = reordered[1].replace(f'name="{SOURCE_SHEET}"', f'name="{GUIDE_SHEET}"')
    xml_text = re.sub(r"<sheets>.*?</sheets>", "<sheets>" + "".join(reordered) + "</sheets>", xml_text, flags=re.S)
    index_map = {old: new for new, old in enumerate(new_order)}
    xml_text = re.sub(
        r'localSheetId="(\d+)"',
        lambda m: f'localSheetId="{index_map[int(m.group(1))]}"',
        xml_text,
    )
    guide_defs = (
        f'<definedName name="_xlnm.Print_Titles" localSheetId="1">\'{GUIDE_SHEET}\'!$1:$3</definedName>'
        f'<definedName name="_xlnm.Print_Area" localSheetId="1">\'{GUIDE_SHEET}\'!$A$1:$B${guide_last_row}</definedName>'
    )
    if "<definedNames>" in xml_text:
        xml_text = xml_text.replace("<definedNames>", "<definedNames>" + guide_defs, 1)
    return xml_text


def assemble_package(source: Path, transformed: Path, output: Path, guide_last_row: int) -> Path:
    """Assemble the final package from source parts + transformed sheets.

    openpyxl re-serialises the workbook, charts, drawings and pivot
    definitions lossily in ways Excel renders incorrectly (charts lose
    axis labels and gain default data labels, pivot headers revert).
    The finished package therefore keeps every source part — workbook,
    charts, drawings, pivot caches/tables, theme base, metadata — and
    takes only the parts openpyxl handles reliably from the transformed
    file: worksheet contents, worksheet relationships, the style table
    and the document properties.  Targeted edits (theme fonts, Persian
    pivot number formats, chart fonts/labels) are applied at package
    level so they survive an Excel Refresh All.
    """
    src_parts, src_order = _load_package(source)
    trn_parts, _ = _load_package(transformed)
    out = dict(src_parts)

    src_sheets = _sheet_part_map(src_parts)
    trn_sheets = _sheet_part_map(trn_parts)
    identities = _part_identity_maps(src_parts, trn_parts)

    # Worksheets (by sheet name; the guide maps onto the old guide part).
    sheet_pairs = []
    for name, src_part in src_sheets.items():
        trn_name = GUIDE_SHEET if name == SOURCE_SHEET else name
        if trn_name in trn_sheets:
            sheet_pairs.append((src_part, trn_sheets[trn_name]))
    for src_part, trn_part in sheet_pairs:
        out[src_part] = trn_parts[trn_part]
        src_rels = "xl/worksheets/_rels/" + Path(src_part).name + ".rels"
        trn_rels = "xl/worksheets/_rels/" + Path(trn_part).name + ".rels"
        if trn_rels in trn_parts:
            rels_text = trn_parts[trn_rels].decode("utf-8")
            out[src_rels] = _remap_worksheet_rels(rels_text, trn_parts, identities).encode("utf-8")
        else:
            out.pop(src_rels, None)

    # Styles and tables follow the transformed sheets.
    if "xl/styles.xml" in trn_parts:
        out["xl/styles.xml"] = trn_parts["xl/styles.xml"]
    for table_name, src_part in identities["table"].items():
        # Transformed table with the same name, found via trn identities.
        trn_table = _part_identity_maps(trn_parts, trn_parts)["table"].get(table_name)
        if trn_table and trn_table in trn_parts:
            out[src_part] = trn_parts[trn_table]

    # Document properties from the transformed file; app.xml from the
    # source with the guide tab renamed.
    if "docProps/core.xml" in trn_parts:
        out["docProps/core.xml"] = trn_parts["docProps/core.xml"]
    if "docProps/app.xml" in out:
        app_text = out["docProps/app.xml"].decode("utf-8")
        out["docProps/app.xml"] = app_text.replace(SOURCE_SHEET, GUIDE_SHEET).encode("utf-8")

    # Workbook.xml: source structure with guide tab renamed/moved.
    wb_text = src_parts["xl/workbook.xml"].decode("utf-8")
    out["xl/workbook.xml"] = _edit_workbook_xml(wb_text, guide_last_row).encode("utf-8")

    # Styles: allocate the Persian money format used by pivot data fields,
    # and make every font record explicitly Vazirmatn.  Records that keep
    # a theme ``scheme`` element are reported by Excel as the theme font
    # (Calibri) instead of the stored name, so the scheme is dropped.
    styles_text = out["xl/styles.xml"].decode("utf-8")
    styles_text, fmt_id = _allocate_fa_money_format(styles_text)
    styles_text = re.sub(r'<name val="[^"]*"\s*/>', f'<name val="{FONT_NAME}"/>', styles_text)
    styles_text = re.sub(r'<scheme val="(?:minor|major)"\s*/>', "", styles_text)
    out["xl/styles.xml"] = styles_text.encode("utf-8")

    for name in list(out):
        if re.match(r"xl/theme/theme\d*\.xml$", name):
            out[name] = _rewrite_theme(out[name])
        elif re.match(r"xl/pivotTables/pivotTable\d+\.xml$", name):
            text = out[name].decode("utf-8")
            text = re.sub(r'(<dataField[^>]*\bnumFmtId=")\d+(")', rf"\g<1>{fmt_id}\g<2>", text)
            out[name] = text.encode("utf-8")
        elif re.match(r"xl/charts/chart\d+\.xml$", name):
            text = _stitched_chart_xml(out[name].decode("utf-8"), output.name)
            out[name] = text.encode("utf-8")

    tmp = output.with_suffix(".tmp.xlsx")
    with zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as zout:
        written = set()
        for item in src_order:
            if item.filename in out:
                zout.writestr(item.filename, out[item.filename])
                written.add(item.filename)
        for name, content in out.items():
            if name not in written:
                zout.writestr(name, content)
    tmp.replace(output)
    return output


def build(source: Path, output: Path) -> Path:
    wb = load_workbook(source)
    rename_guide(wb)
    # Move the guide right after the dashboard tab for discoverability.
    wb.move_sheet(GUIDE_SHEET, offset=-(wb.sheetnames.index(GUIDE_SHEET) - 1))
    build_guide_sheet(wb)
    update_cross_links(wb)
    apply_freeze_and_visibility(wb)
    apply_number_formats(wb)
    set_font_everywhere(wb)

    wb.properties.creator = "Northwind Sales Analytics contributors"
    wb.properties.lastModifiedBy = "Northwind Sales Analytics contributors"
    wb.properties.title = "Northwind Sales Analytics"
    wb.properties.subject = "Sales performance analysis with live PivotTables and KPI dashboard"
    wb.properties.keywords = "excel,pivot,dashboard,sales,northwind,xlookup"
    wb.properties.category = "Sales analytics"
    wb.properties.description = (
        "Live sales-performance workbook: XLOOKUP row model, seven PivotTable "
        "analyses, KPI dashboard with category filter. Sample data are synthetic "
        "and for demonstration only."
    )
    wb.calculation.fullCalcOnLoad = True
    wb.active = wb.sheetnames.index("Dashboard")
    guide_last_row = wb[GUIDE_SHEET].max_row

    output.parent.mkdir(parents=True, exist_ok=True)
    transformed = output.with_suffix(".transformed.xlsx")
    wb.save(transformed)
    try:
        assemble_package(source, transformed, output, guide_last_row)
    finally:
        transformed.unlink(missing_ok=True)
    return output


def main() -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    root = Path(__file__).resolve().parent.parent
    parser.add_argument("--source", type=Path,
                        default=root / "data" / "northwind_source_snapshot.xlsx")
    parser.add_argument("--output", type=Path,
                        default=root / "Northwind_Sales_Analytics.xlsx")
    args = parser.parse_args()
    built = build(args.source, args.output)
    print(f"Built {built} ({built.stat().st_size/1024:.0f} KB) from {args.source}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
