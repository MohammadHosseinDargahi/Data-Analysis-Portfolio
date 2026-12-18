<div dir="rtl">

# ۰۶. پالایش داده‌های مشتری — فرمول‌های اکسل در برابر Power Query

<p align="center">
  <img src="https://img.shields.io/badge/Excel-2019%20%7C%20365-217346?logo=microsoftexcel&logoColor=white" alt="Excel 2019 | 365">
  <img src="https://img.shields.io/badge/Power%20Query-tbl%5FPQ%5FCleaned-6C5B7B" alt="Power Query ‏tbl_PQ_Cleaned">
  <img src="https://img.shields.io/badge/Records-200-blue" alt="۲۰۰ رکورد">
  <img src="https://img.shields.io/badge/Tests-22%20passed-brightgreen" alt="۲۲ تست موفق">
  <img src="https://img.shields.io/badge/Python-3.11%2B-3776AB?logo=python&logoColor=white" alt="Python 3.11+">
  <img src="https://img.shields.io/badge/License-MIT-blue" alt="مجوز MIT">
</p>

<p align="center">
  <img src="screenshots/dashboard.png" alt="داشبورد با شاخص‌های کلیدی زنده، راهنمای برگه‌ها، منطق پالایش و محدودیت‌های شناخته‌شده" width="100%">
</p>

<p align="center"><a href="README.md">English</a> · <strong>نسخهٔ فارسی</strong></p>

پروژهٔ ششم از مجموعه پروژه‌های اکسل این مخزن: یک جدول مشتریِ ناخالص، **دو بار** پالایش می‌شود — یک بار با فرمول‌های زندهٔ اکسل و یک بار با یک کوئری واقعی Power Query (کد M) — تا دو نتیجه خانه‌به‌خانه با هم مقایسه شوند. هر دو مسیر از یک جدول خام (`RawData`، ۲۰۰ رکورد) شروع می‌کنند و باید مقادیر مشتق‌شدهٔ یکسانی بسازند: نام کامل، اجزای شماره تلفن، نام خیابان، شناسهٔ مشتری، شماره خانه، تاریخ و سال. تعریف Power Query داخل فایل ذخیره شده است (بخش DataMashup) و **دقیقاً حفظ شده است**: فایل داخل خود Microsoft Excel پرداخت شد (اتوماسیون COM)، نه با بازسازی کتاب‌کاری توسط کتابخانه، و پس از آن کوئری در اکسل Refresh شد تا سلامت آن ثابت شود. یک اعتبارسنج پایتون همهٔ مقادیر مشتق را مستقل بازمحاسبه می‌کند و **۲۲ تست خودکار** نتیجه را نگه می‌دارند.

### چرا این پروژه ارزشمند است؟

| | چه چیزی به شما می‌دهد |
|---|---|
| 🔎 **دو مسیر، یک حقیقت** | مسیر فرمولی (`Data_Cleaning`، ‏۲٬۲۰۰ سلول فرمول زنده) و مسیر Power Query (`PQ_Output`) در هر ۲۰۰ ردیف مقادیر مشتق یکسانی می‌دهند — اثبات‌شده با بازمحاسبهٔ مستقل، نه با چشم. |
| 🔁 **Power Query واقعی و قابل Refresh** | کوئری ‏`tbl_PQ_Cleaned` از مسیر `Excel.CurrentWorkbook()` جدول ‏`tbl_RawData` را می‌خواند؛ کد کامل M در ‏`power_query/clean_customers.pq` استخراج شده و Refresh آن پس از قالب‌بندی در Excel واقعی تأیید شده است (کد M قبل و بعد، بایت‌به‌بایت یکسان). |
| 🧪 **تأیید خانه‌به‌خانه** | اسکریپت ‏`scripts/validate_output.py` هر ستون را از دادهٔ خام بازمحاسبه می‌کند — با تقلید هم از گام‌های M و هم از فرمول‌های صفحه‌گسترده — به‌همراه بررسی سلامت بسته (DataMashup، اتصال و queryTable) و فرمول‌های زندهٔ داشبورد. |
| 📊 **داشبوردی که ساختار فایل را توضیح می‌دهد** | فرمول‌های زندهٔ شاخص‌ها (تعداد رکورد، بازهٔ تاریخ، رکورد برحسب سال، شناسهٔ یکتا/تکراری، کدپستی‌های صفر‌ابتدایی و شمارش‌های `St.`) به‌همراه راهنمای درون‌فایلی برگه‌ها، منطق پالایش و محدودیت‌های شناخته‌شده. |
| 🧹 **پرداخت ارائه‌درجه** | تایپوگرافی یکدست Calibri، سربرگ‌های فیروزه‌ای، Freeze Panes در همهٔ برگه‌ها، عرض مناسب ستون‌ها، تاریخ‌های `yyyy-mm-dd`، کدپستی متنی با حفظ صفر ابتدایی، ردیف برتر چاپ و Zoom چاپ — اعمال‌شده از مسیر COM اکسل تا کوئری سالم بماند. |

---

## فهرست

- [نگاهی نزدیک‌تر](#نگاهی-نزدیک‌تر)
- [شروع سریع](#شروع-سریع)
- [نمای کلی فایل](#نمای-کلی-فایل)
- [منطق پالایش: فرمول‌ها در برابر M](#منطق-پالایش-فرمول‌ها-در-برابر-m)
- [Power Query](#power-query)
- [حفظ اتصال Power Query](#حفظ-اتصال-power-query)
- [کیفیت داده و محدودیت‌های شناخته‌شده](#کیفیت-داده-و-محدودیت‌های-شناخته‌شده)
- [اعتبارسنجی و تست](#اعتبارسنجی-و-تست)
- [ساختار پروژه](#ساختار-پروژه)
- [سلب مسئولیت](#سلب-مسئولیت)
- [مجوز](#مجوز)

## 📸 نگاهی نزدیک‌تر

### نقطهٔ شروع — جدول خام (`RawData`)

![جدول منبع RawData با شماره‌های قالب‌بندی‌شده مثل (383) 835-9398 و کدپستی‌های صفر‌ابتدایی](screenshots/raw_data.png)

شش ستون خام و ۲۰۰ رکورد: نام و نام خانوادگی، تلفن قالب‌بندی‌شدهٔ `(NNN) NNN-NNNN`، نشانی، کدپستی پنج‌رقمی متنی و تاریخ درخواست. این تنها برگه‌ای است که باید ویرایش شود — هر دو مسیر پالایش از آن می‌خوانند.

### خروجی Power Query — جدول ‏`tbl_PQ_Cleaned` در برگهٔ ‏`PQ_Output`

![جدول PQ_Output با تلفن‌های پالایش‌شده، کد منطقهٔ جدا، شناسهٔ مشتری و نشانی‌های نرمال‌شده](screenshots/pq_output.png)

تلفن‌ها فقط رقم‌اند، کد منطقه ستون خودش را دارد، مقدار `St.` در نشانی نرمال شده و کدپستی‌ها صفر ابتدایی خود را حفظ کرده‌اند (`03249`). این جدول را از مسیر کوئری‌اش Refresh کنید — روی آن چیزی تایپ نکنید.

### پالایش با فرمول — جدول ‏`tblCustomers` در برگهٔ ‏`Data_Cleaning`

![جدول Data_Cleaning با فرمول‌های زنده و ستون‌های Clean Phone و Clean Address](screenshots/data_cleaning.png)

همان پالایش با فرمول‌های زنده در ستون‌های G تا Q. مقادیر اصلی حفظ می‌شوند؛ ستون‌های `Clean Phone` (ستون J) و `Clean Address` (ستون N) اضافه‌اند و مسیر Power Query آن‌ها را ندارد (چون آن مسیر ستون‌های Phone و Street Address را درجا پالایش می‌کند).

---

## 🚀 شروع سریع

**فقط Excel:** فایل [`Cleaning.xlsx`](Cleaning.xlsx) را در Microsoft Excel 2019 / 365 باز کنید. فایل روی برگهٔ ‏`Dashboard` باز می‌شود — شاخص‌های کلیدی را آنجا ببینید و با پیوندهای برگه‌ها حرکت کنید. برای تغییر داده فقط ‏`RawData` (جدول ‏`tbl_RawData`) را ویرایش کنید. پس از تغییر ردیف‌های خام، پالایش را با **Data ▸ Queries & Connections ▸ راست‌کلیک روی ‏`tbl_PQ_Cleaned` ▸ Refresh** به‌روز کنید (یا روی جدول ‏`PQ_Output` راست‌کلیک ← Refresh). فقط همین کوئری را Refresh کنید — فایل اتصال‌های Data Model هم دارد که جزئی از این جریان پالایش نیستند. روی ‏`PQ_Output` چیزی تایپ نکنید؛ Refresh آن را بازنویسی می‌کند.

**پایتون (اعتبارسنجی و تست):** به بخش [اعتبارسنجی و تست](#اعتبارسنجی-و-تست) در پایین مراجعه کنید — هیچ گام بازسازی‌ای نیست: فایل همان‌طور که هست، فقط‌خواندنی تأیید می‌شود تا اعتبارسنجی هرگز به اتصال Power Query آسیب نزند.

---

## نمای کلی فایل

| برگه | جدول اکسل | محتوا |
|---|---|---|
| ‏`Dashboard` | — | فرمول‌های زندهٔ شاخص‌ها، ناوبری برگه‌ها، منطق پالایش، محدودیت‌های شناخته‌شده و سلب مسئولیت |
| ‏`RawData` | ‏`tbl_RawData` | منبع دست‌نخورده (A1:F201): نام، نام خانوادگی، تلفن قالب‌بندی‌شده، نشانی، کدپستی و تاریخ درخواست |
| ‏`Data_Cleaning` | ‏`tblCustomers` | مسیر فرمولی (A1:Q201): مقادیر اصلی به‌همراه ۱۱ ستون مشتق در G تا Q با فرمول زنده |
| ‏`PQ_Output` | ‏`tbl_PQ_Cleaned` | مسیر Power Query ‏(A1:O201): ‏۶ ستون منبع (درجا پالایش‌شده) به‌همراه ۹ ستون مشتق |

شاخص‌های کلیدی دادهٔ نمونه:

- **۲۰۰ رکورد** · تاریخ‌های درخواست **2013-11-30 تا 2014-07-19**
- رکورد برحسب سال: **۲۰۱۳ = ۶۶**، **۲۰۱۴ = ۱۳۴**
- **۲۶ کدپستی با صفر ابتدایی** — چون ستون متنی است حفظ شده‌اند
- ‏۴۱ مورد `St.` در نشانی خام ← ‏۰ مورد مانده در Street Address خروجی PQ (ولی ۴۱ مورد «St.» در نام خیابان مانده است — بخش محدودیت‌ها)
- ‏۰ شناسهٔ تکراری، ۰ تلفن پالایش‌شدهٔ تکراری و ۰ خانهٔ خالی

> ‏Freeze Panes‏ (‏`A2` در سه برگهٔ داده و ‏`A6` در داشبورد)، فونت یکدست Calibri 11، عرض مناسب ستون‌ها (پهنای بیشتر ستون تلفن تا قالب `(NNN) NNN-NNNN` دولینه نشود)، تاریخ‌های `yyyy-mm-dd`، ردیف‌های برتر چاپ و Zoom چاپ در همهٔ برگه‌ها اعمال شده است.

## منطق پالایش: فرمول‌ها در برابر M

هر دو مسیر یک منطق یکسان دارند؛ فقط چیدمان فرق می‌کند (مسیر فرمولی مقادیر اصلی را نگه می‌دارد و نسخهٔ پالایش‌شده را اضافه می‌کند، کوئری ‏`Phone` و ‏`Street Address` را درجا پالایش می‌کند):

| ستون مشتق | فرمول‌های اکسل (`Data_Cleaning`) | کد ‏M در Power Query (`tbl_PQ_Cleaned`) |
|---|---|---|
| Full Name | ‏`=TRIM(CONCAT([@[First Name]]," ",[@[Last Name]]))` | ستون ادغامی: `Text.Combine({[First Name],[Last Name]}," ")` |
| Area Code | ‏`=MID([@[Phone]],2,3)` | ‏`Text.BetweenDelimiters([Phone],"(",")")` |
| Phone Number | ‏`=RIGHT([@[Phone]],8)` | ‏`Text.AfterDelimiter([Phone]," ")` |
| Clean Phone *(فرمول‌ها)* / تلفن پالایش‌شده *(PQ)* | ‏`SUBSTITUTE` تو‌در‌تو برای حذف `(`, `)`، خط‌تیره و فاصله | چهار گام ‏`Table.ReplaceValue` برای حذف `)`, `(`, فاصله و `-` |
| Street Name | متن بعد از اولین فاصله (‏`MID` + ‏`SEARCH`) | ‏`Text.AfterDelimiter([Street Address]," ")` |
| Street & Zipcode | ‏`=CONCAT([@[Street Name]]," - ",[@[Zipcode]])` | ‏`Text.Combine({[Street Name],[Zipcode]}," - ")` |
| ID | ‏`=UPPER(CONCAT(LEFT(First,3),LEFT(Last,3),AreaCode))` | ‏`Text.Upper(Text.Start([First Name],3)) & … & [Area Code]` |
| Clean Address *(فرمول‌ها)* / نشانی نرمال‌شده *(PQ)* | ‏`=SUBSTITUTE([@[Street Address]],"St.","Street")` | ‏`Table.ReplaceValue(...,"St.","Street",...)` |
| House Number | ‏`=IFERROR(LEFT(Street,SEARCH(" ",Street)-1),"")` | ‏`Text.BeforeDelimiter([Street Address]," ")` |
| Date Only / Year | ‏`=INT([@[Req Date]])` / ‏`=YEAR([@[Req Date]])` | ‏`DateTime.Date([Req Date])` / ‏`Date.Year([Date])` |

مثال — مقدار خام `(383) 835-9398` و `41839 Franti Drive` و `03249` می‌شود: نام کامل ‏`Naomi Rev`، کد منطقه ‏`383`، شماره ‏`835-9398`، تلفن پالایش‌شدهٔ ‏`3838359398`، نام خیابان ‏`Franti Drive`، ترکیب خیابان و کدپستی ‏`Franti Drive - 03249`، شناسهٔ ‏`NAOREV383`، شماره خانهٔ ‏`41839` و سال ‏`2014`.

## Power Query

- کوئری: **`tbl_PQ_Cleaned`** — منبع:
  `Excel.CurrentWorkbook(){[Name="tbl_RawData"]}[Content]`؛ کد کامل M در فایل [`power_query/clean_customers.pq`](power_query/clean_customers.pq) است و در هر زمان با `python scripts/extract_power_query.py` از فایل دوباره استخراج می‌شود.
- گام‌ها: تغییر نوع داده‌ها ← ساخت Full Name ← استخراج Area Code و Phone Number ← حذف نشانه‌های تلفن ← استخراج Street Name ← ساخت Street & Zipcode و ID ← تبدیل `St.` در Street Address ← استخراج House Number ← ساخت Date Only و Year.

```powerquery
shared tbl_PQ_Cleaned = let
    Source = Excel.CurrentWorkbook(){[Name="tbl_RawData"]}[Content],
    #"Changed Type" = Table.TransformColumnTypes(Source,
        {{"First Name", type text}, {"Last Name", type text}, {"Phone", type text},
         {"Street Address", type text}, {"Zipcode", type text}, {"Req Date", type datetime}}),
    #"Inserted Merged Column" = Table.AddColumn(#"Changed Type", "Full Name",
        each Text.Combine({[First Name], [Last Name]}, " "), type text),
    // … کد منطقه، شماره تلفن، پالایش تلفن، نام خیابان، شناسه …
    #"Renamed Columns5" = Table.RenameColumns(#"Inserted Year",{{"Date", "Date Only"}})
in
    #"Renamed Columns5"
```

- به‌روزرسانی: **Data ▸ Queries & Connections ▸ راست‌کلیک روی ‏`tbl_PQ_Cleaned` ▸ Refresh** (یا روی جدول ‏`PQ_Output` راست‌کلیک ← Refresh). فقط همین کوئری را Refresh کنید؛ اتصال‌های Data Model فایل به این جریان پالایش ربطی ندارند و دست‌نخورده می‌مانند.

## حفظ اتصال Power Query

> **چرا بازسازی با openpyxl انجام نشده است؟** تعریف Power Query در بخش DataMashup فایل ذخیره می‌شود (`customXml/item22.xml`). بازسازی فایل با openpyxl آن اتصال را بی‌صدا حذف می‌کرد؛ پس این نسخه *داخل خود Microsoft Excel* پرداخت شد — فونت یکدست، رنگ سربرگ‌ها، Freeze Panes، عرض ستون‌ها، ردیف برتر و Zoom چاپ و برگهٔ داشبورد — با [`scripts/format_workbook.ps1`](scripts/format_workbook.ps1) (اتوماسیون COM اکسل) که اول کوئری ‏`tbl_PQ_Cleaned` را درجا Refresh می‌کند (`ListObject.QueryTable.Refresh` با ‏`BackgroundQuery=$false`) و بعد قالب‌بندی را اعمال می‌کند. کد M استخراج‌شده قبل و بعد از پرداخت بایت‌به‌بایت یکسان است و اسکریپت ‏`scripts/validate_output.py` در هر اجرا بخش DataMashup، اتصال ‏`Query - tbl_PQ_Cleaned`، ‏queryTable و تعریف جدول آن را بررسی می‌کند. ابزار پایتون نیز به همین دلیل فقط‌خواندنی است: openpyxl فقط مقادیر و فرمول‌ها را می‌خواند و بسته مستقیم به‌صورت ZIP/XML بررسی می‌شود.

## کیفیت داده و محدودیت‌های شناخته‌شده

کیفیت داده (همه با اعتبارسنج و مجموعهٔ تست بررسی می‌شوند):

- هیچ خانهٔ خالی‌ای در هیچ برگه‌ای نیست؛ همهٔ تلفن‌های خام الگوی `(NNN) NNN-NNNN` دارند و همهٔ کدپستی‌ها متن پنج‌رقمی‌اند (صفر ابتدایی حفظ شده).
- همهٔ مقادیر مشتق در هر دو مسیر، ردیف‌به‌ردیف و ستون‌به‌ستون، با بازمحاسبهٔ مستقل پایتون از منطق M/فرمول برابرند.
- شناسه‌ها و تلفن‌های پالایش‌شده یکتا هستند (۲۰۰ از ۲۰۰)؛ ستون‌های G تا Q در ‏`Data_Cleaning` شامل ۲٬۲۰۰ فرمول زنده‌اند (نه مقادیر چسبانده‌شده).

محدودیت‌های شناخته‌شده — وفادار به منطق اصلی، مستند در همین‌جا و در برگهٔ ‏`Dashboard`:

- **در نام خیابان، ‏`St.` در ۴۱ ردیف می‌ماند.** در هر دو مسیر Street Name *قبل از* گام تبدیل `St.` به `Street` استخراج می‌شود؛ پس نشانی نرمال شده است (۰ مورد `St.` مانده) ولی Street Name و Street & Zipcode هنوز آن را دارند.
- **شمارهٔ خانه فقط اولین توکن است.** به همین دلیل در ۸ ردیف، توکن‌های خط‌تیره‌دار یا به سبک صندوق پستی (مثل ‏`627-8645` و ‏`P.O.`) به‌جای عدد خالص باقی مانده‌اند.
- **نام‌های کوتاه، شناسهٔ کوتاه می‌سازند.** شناسه از سه حرف اول هر نام ساخته می‌شود؛ پس دو نام دولختی نمونه (‏`Bo` و ‏`Hu`‏) شناسه‌های ۸کاراکتری (‏`BOROA971` و ‏`HUDAL848`‏) می‌سازند، نه ۹کاراکتری.
- فقط ‏`St.` نرمال می‌شود؛ پسوندهایی مثل ‏`Ave.` و ‏`Rd.` و ‏`Blvd.` عمداً بدون تغییر می‌مانند.

## اعتبارسنجی و تست

نیازمندی‌ها: Python 3.11 یا بالاتر با ‏`openpyxl` و ‏`pytest` ‏(`pip install -r requirements.txt`). برای بازکردن فایل و Refresh کوئری Microsoft Excel 2019 / 365 یا بالاتر لازم است؛ اسکریپت‌های نگهداری PowerShell نیز به ویندوز نیاز دارند.

```bash
# ۱. اعتبارسنجی فایل نهایی (ساختار، فرمول‌ها، بستهٔ PQ،
#    بازمحاسبهٔ مستقل داده‌ها، فرمول‌های داشبورد)
python scripts/validate_output.py

# ۲. تست‌های خودکار (۲۲ تست: قالب‌ها، بازمحاسبه، برابری مسیر فرمول و PQ،
#    سلامت بستهٔ Power Query، داشبورد)
python -m pytest tests/ -q

# ۳. استخراج دوبارهٔ کد M از بخش DataMashup فایل
python scripts/extract_power_query.py
```

```powershell
# ۴. ویندوز + Excel:‏ Refresh کوئری، اعمال دوبارهٔ قالب‌بندی و داشبورد
powershell -ExecutionPolicy Bypass -File scripts\format_workbook.ps1

# ۵. ویندوز + Excel:‏ ساخت دوبارهٔ تصاویر PNG بالای صفحه با وضوح بالا
#    (خروجی PDF اکسل در ۳۰۰ DPI؛ نیازمند PyMuPDF و Pillow)
pip install PyMuPDF Pillow
powershell -ExecutionPolicy Bypass -File scripts\export_screenshots.ps1
```

## ساختار پروژه

```
Cleaning.xlsx                    فایل نهایی (تأییدشده در Excel، کوئری PQ سالم)
power_query/
  clean_customers.pq             کد M استخراج‌شدهٔ tbl_PQ_Cleaned
scripts/
  validate_output.py             اعتبارسنجی فقط‌خواندنی (خروجی ۰ = همه PASS)
  extract_power_query.py         استخراج M از بخش DataMashup
  format_workbook.ps1            پرداخت با COM اکسل + Refresh درجا‌ی کوئری
  export_screenshots.ps1         تصویربرداری از برگه‌ها با خروجی PDF اکسل
  render_screenshots.py          تبدیل PDFها به PNG ‏(۳۰۰ DPI)
tests/
  test_cleaning.py               مجموعهٔ pytest (۲۲ تست)
screenshots/                     تصاویر PNG از فایل نهایی
  dashboard.png  pq_output.png  data_cleaning.png  raw_data.png
```

## سلب مسئولیت

همهٔ نام‌ها، شماره‌های تلفن، نشانی‌ها و کدپستی‌های این فایل **مقادیر نمونهٔ ساختگی** هستند که برای نمایش تکنیک‌های پالایش ساخته شده‌اند. آن‌ها هیچ شخص یا کسب‌وکار واقعی را توصیف نمی‌کنند و نباید به‌عنوان دادهٔ تماس یا برای تصمیم‌گیری عملیاتی استفاده شوند.

## مجوز

MIT — فایل [LICENSE](LICENSE) را ببینید.

</div>
