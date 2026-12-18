#!/usr/bin/env python3
"""
Validate registration data against the same rules used inside the workbook.

Supported inputs
----------------
* ``.csv``  – UTF-8 CSV with the Persian headers of ``data/sample_users.csv``
* ``.xlsx`` – the ``ثبت‌نام`` sheet of ``User_Registration_Form.xlsx``

Examples
--------
Validate the bundled sample CSV::

    python scripts/validate_data.py

Validate the workbook itself::

    python scripts/validate_data.py User_Registration_Form.xlsx

Machine-readable report (useful in CI)::

    python scripts/validate_data.py --json

Exit status is ``0`` only when every record is valid and no national ID / phone
number is duplicated.  Nothing is ever written back to the source files.
"""
from __future__ import annotations

import argparse
import csv
import datetime as dt
import io
import json
import sys
from collections import Counter
from dataclasses import dataclass, field
from decimal import Decimal, ROUND_HALF_UP
from pathlib import Path
from typing import Iterable

from sample_data import load_provinces
from validators import (
    MIN_BIRTH_YEAR,
    age_from_birth_year,
    is_valid_mobile,
    is_valid_national_id,
    is_valid_persian_date,
    normalize_digits,
    normalize_text,
    persian_month_days,
)

ROOT = Path(__file__).resolve().parent.parent
DEFAULT_CSV = ROOT / "data" / "sample_users.csv"
DEFAULT_REFERENCE_YEAR = 1405

GENDERS = ("مرد", "زن")
STATUS_VALID = "معتبر"
STATUS_INCOMPLETE = "ناقص"
STATUS_NEEDS_FIX = "نیازمند اصلاح"

#: Logical field order = columns B..K of the ``ثبت‌نام`` sheet.
FIELDS = (
    "first_name", "last_name", "phone", "national_id", "gender",
    "province", "city", "birth_year", "birth_month", "birth_day",
)

#: CSV header -> logical field name.
CSV_TO_FIELD = {
    "نام": "first_name",
    "نام خانوادگی": "last_name",
    "شماره تماس": "phone",
    "کد ملی": "national_id",
    "جنسیت": "gender",
    "استان": "province",
    "شهر": "city",
    "سال تولد": "birth_year",
    "ماه تولد": "birth_month",
    "روز تولد": "birth_day",
}

FIELD_LABELS = {
    "first_name": "نام",
    "last_name": "نام خانوادگی",
    "phone": "شماره تماس",
    "national_id": "کد ملی",
    "gender": "جنسیت",
    "province": "استان",
    "city": "شهر",
    "birth_year": "سال تولد",
    "birth_month": "ماه تولد",
    "birth_day": "روز تولد",
}

AGE_BUCKETS = (
    ("زیر ۲۰", 0, 20),
    ("۲۰ تا ۲۹", 20, 30),
    ("۳۰ تا ۳۹", 30, 40),
    ("۴۰ تا ۴۹", 40, 50),
    ("۵۰ سال و بیشتر", 50, None),
)


def default_reference_year() -> int:
    """Mirror ``لیست‌ها!Q2`` (``=YEAR(TODAY())-621``) with a stable floor of 1405."""
    return max(DEFAULT_REFERENCE_YEAR, dt.date.today().year - 621)


def _as_digits(value: object) -> str:
    """Convert Excel numbers/strings (including Persian digits) to ASCII digit text."""
    if value is None:
        return ""
    if isinstance(value, bool):
        return str(value)
    if isinstance(value, (int, float)):
        if float(value).is_integer():
            return str(int(value))
        return str(value)
    return normalize_digits(value)


def _clean_text(value: object) -> str:
    if value is None:
        return ""
    if isinstance(value, float) and value.is_integer():
        value = int(value)
    return normalize_text(value)


# --------------------------------------------------------------------------- #
# Readers
# --------------------------------------------------------------------------- #
def read_csv_records(path: Path) -> list[dict]:
    """Read a UTF-8 (optionally BOM) CSV with the project's Persian headers."""
    records: list[dict] = []
    with io.open(path, encoding="utf-8-sig", newline="") as handle:
        reader = csv.DictReader(handle)
        missing = [h for h in CSV_TO_FIELD if h not in (reader.fieldnames or [])]
        if missing:
            raise ValueError("CSV header is missing columns: " + "، ".join(missing))
        for index, raw in enumerate(reader, start=1):
            record: dict = {"row": index}
            for header, key in CSV_TO_FIELD.items():
                value = raw.get(header, "")
                if key in ("birth_year", "birth_month", "birth_day"):
                    record[key] = _as_digits(value)
                elif key in ("phone", "national_id"):
                    record[key] = _as_digits(value)
                else:
                    record[key] = _clean_text(value)
            records.append(record)
    return records


def read_xlsx_records(path: Path) -> list[dict]:
    """Read the input columns (B..K) of the ``ثبت‌نام`` sheet of the workbook."""
    try:
        from openpyxl import load_workbook
    except ImportError as exc:  # pragma: no cover - dependency hint
        raise SystemExit("openpyxl is required to validate .xlsx files (pip install -r requirements.txt)") from exc

    wb = load_workbook(path, data_only=False, read_only=True)
    # Accept both «ثبت‌نام» (with ZWNJ) and «ثبتنام» (the name used in the workbook).
    def sheet_key(name: str) -> str:
        return name.replace("\u200c", "").replace("\u200d", "").replace(" ", "").strip()

    sheet_name = next((n for n in wb.sheetnames if sheet_key(n) == sheet_key("ثبت‌نام")), None)
    if sheet_name is None:
        wb.close()
        raise ValueError("workbook has no 'ثبت‌نام' sheet")
    ws = wb[sheet_name]
    records: list[dict] = []
    row_number = 0
    for row in ws.iter_rows(min_row=2, max_col=11, values_only=True):
        row_number += 1
        values = list(row) + [None] * 11
        first_name, last_name, phone, nid, gender, province, city, year, month, day = (
            values[1], values[2], values[3], values[4], values[5],
            values[6], values[7], values[8], values[9], values[10],
        )
        raw = [first_name, last_name, phone, nid, gender, province, city, year, month, day]
        if all(v is None or str(v).strip() == "" for v in raw):
            continue  # blank template row
        records.append({
            "row": int(values[0]) if isinstance(values[0], (int, float)) else row_number,
            "excel_row": row_number + 1,
            "first_name": _clean_text(first_name),
            "last_name": _clean_text(last_name),
            "phone": _as_digits(phone),
            "national_id": _as_digits(nid),
            "gender": _clean_text(gender),
            "province": _clean_text(province),
            "city": _clean_text(city),
            "birth_year": _as_digits(year),
            "birth_month": _as_digits(month),
            "birth_day": _as_digits(day),
        })
    wb.close()
    return records


# --------------------------------------------------------------------------- #
# Validation engine
# --------------------------------------------------------------------------- #
@dataclass
class Issue:
    field: str
    message: str

    def as_dict(self) -> dict:
        return {"field": self.field, "label": FIELD_LABELS.get(self.field, self.field),
                "message": self.message}


@dataclass
class RowResult:
    row: int
    status: str
    issues: list[Issue] = field(default_factory=list)
    birth_date: str = ""
    age: int | None = None
    duplicate_national_id: bool = False
    duplicate_phone: bool = False
    record: dict = field(default_factory=dict)

    def as_dict(self) -> dict:
        return {
            "row": self.row,
            "status": self.status,
            "birth_date": self.birth_date,
            "age": self.age,
            "issues": [i.as_dict() for i in self.issues],
            "duplicate_national_id": self.duplicate_national_id,
            "duplicate_phone": self.duplicate_phone,
        }


def validate_record(record: dict, provinces: dict[str, list[str]], reference_year: int) -> RowResult:
    """Validate a single record using exactly the rules of the Excel workbook."""
    issues: list[Issue] = []
    row = int(record.get("row", 0))

    values = {key: ("" if record.get(key) is None else str(record.get(key)).strip()) for key in FIELDS}
    for key in ("first_name", "last_name", "phone", "national_id", "gender", "province", "city"):
        values[key] = _clean_text(values[key])
    for key in ("phone", "national_id", "birth_year", "birth_month", "birth_day"):
        values[key] = _as_digits(values[key])

    missing = [key for key in FIELDS if values[key] == ""]

    # --- names ------------------------------------------------------------- #
    if values["first_name"] and len(values["first_name"]) > 20:
        issues.append(Issue("first_name", "نام باید حداکثر ۲۰ حرف باشد."))
    if values["last_name"] and len(values["last_name"]) > 30:
        issues.append(Issue("last_name", "نام خانوادگی باید حداکثر ۳۰ حرف باشد."))

    # --- mobile phone ------------------------------------------------------ #
    if values["phone"]:
        phone = values["phone"]
        if not phone.isascii() or not phone.isdigit():
            issues.append(Issue("phone", "شماره تماس باید فقط شامل رقم باشد."))
        elif len(phone) != 11:
            issues.append(Issue("phone", "شماره تماس باید دقیقاً ۱۱ رقم باشد."))
        elif not phone.startswith("09"):
            issues.append(Issue("phone", "شماره تماس باید با 09 شروع شود."))
        elif len(set(phone)) == 1:
            issues.append(Issue("phone", "شماره تماس نمی‌تواند از ارقام تکراری یکسان باشد."))
        elif not is_valid_mobile(phone):
            issues.append(Issue("phone", "پیش‌شماره مجاز نیست؛ پیش‌شماره‌های مجاز: 090، 091، 092، 093، 099."))

    # --- national ID ------------------------------------------------------- #
    if values["national_id"]:
        nid = values["national_id"]
        if not nid.isascii() or not nid.isdigit():
            issues.append(Issue("national_id", "کد ملی باید فقط شامل رقم باشد."))
        elif len(nid) != 10:
            issues.append(Issue("national_id", "کد ملی باید دقیقاً ۱۰ رقم باشد."))
        elif len(set(nid)) == 1:
            issues.append(Issue("national_id", "کد ملی با ارقام یکسان (مانند 1111111111) نامعتبر است."))
        elif not is_valid_national_id(nid):
            issues.append(Issue("national_id", "رقم کنترل کد ملی (الگوریتم mod 11) معتبر نیست."))

    # --- gender / province / city ----------------------------------------- #
    if values["gender"] and values["gender"] not in GENDERS:
        issues.append(Issue("gender", "جنسیت باید یکی از گزینه‌های «مرد» یا «زن» باشد."))
    if values["province"] and values["province"] not in provinces:
        issues.append(Issue("province", "استان باید یکی از ۳۱ استان ایران باشد."))
    if values["city"]:
        if values["province"] in provinces:
            if values["city"] not in provinces[values["province"]]:
                issues.append(Issue("city", "شهر باید متعلق به استان انتخاب‌شده باشد."))
        elif values["province"]:
            issues.append(Issue("city", "تا زمانی که استان معتبر انتخاب نشود، شهر قابل بررسی نیست."))

    # --- birth date -------------------------------------------------------- #
    year, month, day = values["birth_year"], values["birth_month"], values["birth_day"]
    numeric = all(part.isascii() and part.isdigit() for part in (year, month, day) if part)
    if year:
        if not (year.isascii() and year.isdigit()):
            issues.append(Issue("birth_year", "سال تولد باید عدد باشد."))
        elif not (MIN_BIRTH_YEAR <= int(year) <= reference_year):
            issues.append(Issue("birth_year", f"سال تولد باید بین {MIN_BIRTH_YEAR} تا {reference_year} باشد."))
    if month:
        if not (month.isascii() and month.isdigit()):
            issues.append(Issue("birth_month", "ماه تولد باید عدد باشد."))
        elif not 1 <= int(month) <= 12:
            issues.append(Issue("birth_month", "ماه تولد باید بین ۱ تا ۱۲ باشد."))
    if day:
        if not (day.isascii() and day.isdigit()):
            issues.append(Issue("birth_day", "روز تولد باید عدد باشد."))
        elif not 1 <= int(day) <= 31:
            issues.append(Issue("birth_day", "روز تولد باید بین ۱ تا ۳۱ باشد."))
        elif numeric and year.isdigit() and month.isdigit() and 1 <= int(month) <= 12:
            max_day = persian_month_days(int(year), int(month)) if year.isdigit() else 31
            if int(day) > max_day:
                issues.append(Issue(
                    "birth_day",
                    f"روز {int(day)} برای ماه {int(month)} سال {int(year)} معتبر نیست؛ حداکثر روز این ماه {max_day} است.",
                ))
    # Guard against contradictions when one of the parts is malformed.
    if not issues and all((year, month, day)) and not is_valid_persian_date(year, month, day, reference_year):
        issues.append(Issue("birth_day", "تاریخ تولد شمسی معتبر نیست."))

    # --- derived values & status ------------------------------------------ #
    birth_date = ""
    age = None
    if year.isdigit() and month.isdigit() and day.isdigit():
        birth_date = f"{int(year)}/{int(month):02d}/{int(day):02d}"
        candidate = age_from_birth_year(year, reference_year)
        age = candidate

    if missing:
        status = STATUS_INCOMPLETE
        missing_labels = "، ".join(FIELD_LABELS[key] for key in missing)
        issues.insert(0, Issue(missing[0], f"فیلدهای خالی: {missing_labels}"))
    elif issues:
        status = STATUS_NEEDS_FIX
    else:
        status = STATUS_VALID

    return RowResult(row=row, status=status, issues=issues, birth_date=birth_date, age=age,
                     record=dict(values))


def validate_records(records: Iterable[dict], reference_year: int | None = None) -> dict:
    """Validate many records and build a summary report (dict, JSON-serialisable)."""
    reference_year = reference_year or default_reference_year()
    provinces = load_provinces()
    results = [validate_record(rec, provinces, reference_year) for rec in records]
    results.sort(key=lambda item: item.row)

    id_counts = Counter(r.record["national_id"] for r in results if r.record["national_id"])
    phone_counts = Counter(r.record["phone"] for r in results if r.record["phone"])
    duplicate_ids = {key: count for key, count in id_counts.items() if count > 1}
    duplicate_phones = {key: count for key, count in phone_counts.items() if count > 1}
    for result in results:
        result.duplicate_national_id = result.record["national_id"] in duplicate_ids
        result.duplicate_phone = result.record["phone"] in duplicate_phones

    status_counts = Counter(r.status for r in results)
    gender_counts = Counter(r.record["gender"] for r in results if r.record["gender"] in GENDERS)
    province_counts = Counter(r.record["province"] for r in results if r.record["province"])
    ages = [r.age for r in results if isinstance(r.age, int)]
    age_buckets = {label: 0 for label, _, _ in AGE_BUCKETS}
    for age in ages:
        for label, low, high in AGE_BUCKETS:
            if age >= low and (high is None or age < high):
                age_buckets[label] += 1
                break

    total = len(results)
    valid = status_counts.get(STATUS_VALID, 0)
    issue_count = sum(len(r.issues) for r in results) + sum(
        1 for r in results if r.duplicate_national_id) + sum(1 for r in results if r.duplicate_phone)

    return {
        "reference_year": reference_year,
        "total": total,
        "valid": valid,
        "incomplete": status_counts.get(STATUS_INCOMPLETE, 0),
        "needs_fix": status_counts.get(STATUS_NEEDS_FIX, 0),
        "validity_rate": (valid / total) if total else 0.0,
        "issue_count": issue_count,
        "ok": total > 0 and valid == total and not duplicate_ids and not duplicate_phones,
        "duplicates": {
            "national_id": [{"value": k, "count": v} for k, v in duplicate_ids.items()],
            "phone": [{"value": k, "count": v} for k, v in duplicate_phones.items()],
        },
        "by_gender": dict(gender_counts),
        "by_province_top": [[name, count] for name, count in province_counts.most_common(10)],
        # ROUND_HALF_UP mirrors Excel's ROUND(AVERAGE(...), 1) used on the dashboard.
        "average_age": (
            float((Decimal(sum(ages)) / Decimal(len(ages))).quantize(Decimal("0.1"), rounding=ROUND_HALF_UP))
            if ages else None
        ),
        "age_buckets": age_buckets,
        "rows_with_issues": [r.as_dict() for r in results if r.issues or r.duplicate_national_id or r.duplicate_phone],
    }


# --------------------------------------------------------------------------- #
# CLI
# --------------------------------------------------------------------------- #
def _configure_stdout() -> None:
    try:
        sys.stdout.reconfigure(encoding="utf-8")
    except (AttributeError, ValueError):  # pragma: no cover - exotic consoles
        pass


def format_report(report: dict, source: str) -> str:
    lines = [
        f"منبع بررسی‌شده: {source}",
        f"سال مرجع: {report['reference_year']}",
        "",
        "── خلاصه وضعیت ──",
        f"کل رکوردها: {report['total']}",
        f"معتبر: {report['valid']}  |  ناقص: {report['incomplete']}  |  نیازمند اصلاح: {report['needs_fix']}",
        f"نرخ اعتبار: {report['validity_rate'] * 100:.1f}%",
        f"کد ملی تکراری: {len(report['duplicates']['national_id'])} مقدار  |  "
        f"شماره تماس تکراری: {len(report['duplicates']['phone'])} مقدار",
        "",
        "── شاخص‌های توصیفی ──",
        "جنسیت: " + "، ".join(f"{k}: {v}" for k, v in report["by_gender"].items()),
        f"میانگین سن: {report['average_age']}",
        "گروه‌های سنی: " + "، ".join(f"{k}: {v}" for k, v in report["age_buckets"].items()),
        "استان‌های برتر: " + "، ".join(f"{k}: {v}" for k, v in report["by_province_top"][:5]),
    ]
    if report["duplicates"]["national_id"] or report["duplicates"]["phone"]:
        lines.append("")
        lines.append("── مقادیر تکراری ──")
        for item in report["duplicates"]["national_id"]:
            lines.append(f"کد ملی {item['value']} → {item['count']} رکورد")
        for item in report["duplicates"]["phone"]:
            lines.append(f"شماره تماس {item['value']} → {item['count']} رکورد")

    if report["rows_with_issues"]:
        lines.append("")
        lines.append("── ردیف‌های دارای مشکل ──")
        for row in report["rows_with_issues"]:
            flags = []
            if row["duplicate_national_id"]:
                flags.append("کد ملی تکراری")
            if row["duplicate_phone"]:
                flags.append("شماره تماس تکراری")
            details = "؛ ".join(issue["message"] for issue in row["issues"] if not issue["message"].startswith("فیلدهای خالی"))
            head = f"ردیف {row['row']}: {row['status']}"
            extra = "، ".join(flags + ([details] if details else []))
            lines.append(f"{head}" + (f" — {extra}" if extra else ""))
    else:
        lines.append("")
        lines.append("هیچ ردیف دارای مشکلی یافت نشد. ✅")

    lines.append("")
    lines.append("نتیجه نهایی: " + ("قبول ✅" if report["ok"] else "نیازمند بازبینی ❌"))
    return "\n".join(lines)


def load_records(source: Path) -> tuple[list[dict], str]:
    suffix = source.suffix.lower()
    if suffix == ".xlsx":
        return read_xlsx_records(source), "xlsx"
    if suffix == ".csv":
        return read_csv_records(source), "csv"
    raise ValueError("Only .csv and .xlsx files are supported")


def main(argv: list[str] | None = None) -> int:
    _configure_stdout()
    parser = argparse.ArgumentParser(
        description="Validate registration CSV/XLSX data against the workbook rules.",
    )
    parser.add_argument("source", nargs="?", type=Path, default=DEFAULT_CSV,
                        help="CSV or XLSX file (default: data/sample_users.csv)")
    parser.add_argument("--year", type=int, default=None,
                        help="Reference year for age/date checks (default: 1405 or YEAR(TODAY())-621)")
    parser.add_argument("--json", action="store_true", help="Print the report as JSON")
    args = parser.parse_args(argv)

    if not args.source.exists():
        print(f"File not found: {args.source}", file=sys.stderr)
        return 2
    try:
        records, kind = load_records(args.source)
    except Exception as exc:  # noqa: BLE001 - user-facing CLI error
        print(f"Could not read {args.source}: {exc}", file=sys.stderr)
        return 2

    reference_year = args.year or default_reference_year()
    report = validate_records(records, reference_year)

    if args.json:
        payload = {"source": args.source.name, **report}
        print(json.dumps(payload, ensure_ascii=False, indent=2))
    else:
        print(format_report(report, args.source.name))
    return 0 if report["ok"] else 1


if __name__ == "__main__":
    raise SystemExit(main())
