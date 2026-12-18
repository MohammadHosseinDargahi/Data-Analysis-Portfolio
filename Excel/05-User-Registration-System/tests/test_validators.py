"""Tests for the shared validation rules, the sample data and the CLI validator."""
from __future__ import annotations

import csv
import io
from pathlib import Path

import pytest

import validate_data
from sample_data import (
    DEFAULT_COUNT,
    DEFAULT_REFERENCE_YEAR,
    SAMPLE_FILE,
    generate_records,
    load_provinces,
    write_csv,
)
from validators import (
    LEAP_REMAINDERS,
    MOBILE_OPERATORS,
    MOBILE_PREFIXES,
    age_from_birth_year,
    generate_national_id,
    is_persian_leap_year,
    is_valid_mobile,
    is_valid_national_id,
    is_valid_persian_date,
    mobile_operator,
    national_id_check_digit,
    normalize_digits,
    normalize_text,
    persian_month_days,
)


# --------------------------------------------------------------------------- #
# Normalisation helpers
# --------------------------------------------------------------------------- #
def test_normalize_digits_converts_persian_and_arabic_digits():
    assert normalize_digits("۰۹۱۲۳۴۵۶۷۸۹") == "09123456789"
    assert normalize_digits("٠٩١٢٣٤٥٦٧٨٩") == "09123456789"
    assert normalize_digits("  0912  ") == "0912"
    assert normalize_digits(None) == ""
    assert normalize_digits(1405) == "1405"


def test_normalize_text_fixes_arabic_characters():
    assert normalize_text("علي  كريمي") == "علی کریمی"
    assert normalize_text("  تهران  ") == "تهران"
    assert normalize_text(None) == ""


# --------------------------------------------------------------------------- #
# Mobile phone
# --------------------------------------------------------------------------- #
@pytest.mark.parametrize("phone", [
    "09123456789",
    "09011234567",
    "09211234567",
    "09351234567",
    "09901234567",
    "۰۹۱۲۳۴۵۶۷۸۹",  # Persian digits are normalised first
])
def test_valid_mobile_numbers(phone):
    assert is_valid_mobile(phone) is True


@pytest.mark.parametrize("phone", [
    "",
    None,
    "08123456789",       # wrong prefix
    "0912345678",        # too short
    "091234567890",      # too long
    "0912345678a",       # non-digit
    "0912 345 6789",     # spaces
    "11111111111",       # does not start with 09
    "0901234567",        # 10 digits
])
def test_invalid_mobile_numbers(phone):
    assert is_valid_mobile(phone) is False


def test_mobile_prefixes_match_the_excel_rule():
    assert MOBILE_PREFIXES == ("090", "091", "092", "093", "099")
    # every operator prefix is accepted
    for prefix in ("090", "091", "092", "093", "099"):
        assert is_valid_mobile(prefix + "12345678")


def test_mobile_operator():
    assert mobile_operator("09123456789") == "همراه اول"
    assert mobile_operator("09351234567") == "ایرانسل"
    assert mobile_operator("09011234567") == "ایرانسل"
    assert mobile_operator("09901234567") == "همراه اول"
    assert mobile_operator("08123456789") == ""
    assert set(MOBILE_OPERATORS) >= {"0912", "0935", "0901", "0990"}


# --------------------------------------------------------------------------- #
# National ID (mod 11)
# --------------------------------------------------------------------------- #
def test_national_id_check_digit_known_values():
    assert national_id_check_digit("049937089") == 9
    assert national_id_check_digit("001234567") == 9


def test_national_id_check_digit_rejects_bad_input():
    with pytest.raises(ValueError):
        national_id_check_digit("12345")
    with pytest.raises(ValueError):
        national_id_check_digit("12345678a")


def test_generate_national_id_is_always_valid_and_keeps_leading_zeros():
    code = generate_national_id("001234567")
    assert code == "0012345679"
    assert len(code) == 10
    assert is_valid_national_id(code)

    padded = generate_national_id("12345")
    assert padded.startswith("000012345")
    assert len(padded) == 10
    assert is_valid_national_id(padded)


@pytest.mark.parametrize("code,expected", [
    ("0012345679", True),
    ("0499370899", True),
    ("۰۴۹۹۳۷۰۸۹۹", True),        # Persian digits
    ("0499370890", False),        # wrong check digit
    ("1111111111", False),        # all digits equal
    ("0000000000", False),
    ("123456789", False),         # 9 digits
    ("12345678901", False),       # 11 digits
    ("123456789a", False),        # non-digit
    ("abcdefghij", False),
    ("", False),
    (None, False),
])
def test_is_valid_national_id(code, expected):
    assert is_valid_national_id(code) is expected


def test_generate_national_id_rejects_degenerate_seeds():
    # 0000000000 / 1111111111 / ... are invalid no matter the check digit
    for seed in ("000000000", "111111111", "999999999"):
        with pytest.raises(ValueError):
            generate_national_id(seed)
    with pytest.raises(ValueError):
        generate_national_id("12345678a")


def test_generated_national_ids_are_valid_for_many_seeds():
    for number in range(1, 500, 7):
        code = generate_national_id(f"{number:09d}")
        assert len(code) == 10
        assert is_valid_national_id(code), code


# --------------------------------------------------------------------------- #
# Persian (Jalali) date
# --------------------------------------------------------------------------- #
def test_persian_leap_years_follow_the_33_year_cycle():
    assert LEAP_REMAINDERS == {1, 5, 9, 13, 17, 22, 26, 30}
    for year in (1370, 1375, 1383, 1387, 1391, 1395, 1399, 1403, 1408):
        assert is_persian_leap_year(year) is True, year
    for year in (1351, 1355, 1359, 1360, 1377, 1400, 1401, 1402, 1404, 1405, 1406, 1407):
        assert is_persian_leap_year(year) is False, year


def test_persian_month_days():
    assert persian_month_days(1403, 1) == 31
    assert persian_month_days(1403, 6) == 31
    assert persian_month_days(1403, 7) == 30
    assert persian_month_days(1403, 11) == 30
    assert persian_month_days(1403, 12) == 30   # leap year
    assert persian_month_days(1404, 12) == 29   # non-leap year
    with pytest.raises(ValueError):
        persian_month_days(1403, 0)
    with pytest.raises(ValueError):
        persian_month_days(1403, 13)


@pytest.mark.parametrize("year,month,day,expected", [
    (1403, 12, 30, True),    # leap year -> Esfand has 30 days
    (1404, 12, 30, False),   # non-leap -> Esfand has 29 days
    (1399, 12, 30, True),
    (1400, 8, 31, False),    # month 8 has 30 days
    (1400, 7, 31, False),
    (1400, 6, 31, True),
    (1400, 1, 1, True),
    (1405, 12, 29, True),    # last day of the reference year
    (1405, 12, 30, False),
    (1405, 13, 1, False),    # invalid month
    (1405, 0, 1, False),
    (1405, 1, 0, False),
    (1405, 1, 32, False),
    (1299, 1, 1, False),     # before 1300
    (1406, 1, 1, False),     # after the reference year
])
def test_is_valid_persian_date(year, month, day, expected):
    assert is_valid_persian_date(year, month, day, max_year=1405) is expected


def test_is_valid_persian_date_accepts_strings_and_persian_digits():
    assert is_valid_persian_date("1403", "12", "30", max_year=1405) is True
    assert is_valid_persian_date("۱۴۰۳", "۱۲", "۳۰", max_year=1405) is True
    assert is_valid_persian_date("1403", "12", "x", max_year=1405) is False
    assert is_valid_persian_date("1403", "12", None, max_year=1405) is False
    # reference year is configurable
    assert is_valid_persian_date(1406, 1, 1, max_year=1406) is True
    assert is_valid_persian_date(1406, 1, 1, max_year=1405) is False


def test_age_from_birth_year():
    assert age_from_birth_year("1370", 1405) == 35
    assert age_from_birth_year("۱۴۰۰", 1405) == 5
    assert age_from_birth_year("", 1405) is None
    assert age_from_birth_year("abc", 1405) is None


# --------------------------------------------------------------------------- #
# Sample data & provinces
# --------------------------------------------------------------------------- #
def test_provinces_dataset_is_complete_and_grouped():
    provinces = load_provinces()
    assert len(provinces) == 31
    assert "یزد" in provinces  # was missing from the original dropdown
    assert "تهران" in provinces["تهران"]
    assert "یزد" in provinces["یزد"]
    assert all(len(cities) > 0 for cities in provinces.values())
    assert sum(len(cities) for cities in provinces.values()) == 1132
    # no duplicate city inside a province
    for province, cities in provinces.items():
        assert len(cities) == len(set(cities)), province


def test_sample_generator_is_deterministic_and_valid():
    first = generate_records(DEFAULT_COUNT, seed=1405, reference_year=DEFAULT_REFERENCE_YEAR)
    second = generate_records(DEFAULT_COUNT, seed=1405, reference_year=DEFAULT_REFERENCE_YEAR)
    assert first == second
    assert len(first) == DEFAULT_COUNT == 120

    provinces = load_provinces()
    phones, national_ids = set(), set()
    for record in first:
        assert record.gender in ("مرد", "زن")
        assert 1 <= len(record.first_name) <= 20
        assert 1 <= len(record.last_name) <= 30
        assert is_valid_mobile(record.phone) and record.phone.startswith("09")
        assert len(record.phone) == 11
        assert is_valid_national_id(record.national_id) and len(record.national_id) == 10
        assert record.province in provinces
        assert record.city in provinces[record.province]
        assert 1300 <= record.birth_year <= 1405
        assert is_valid_persian_date(record.birth_year, record.birth_month, record.birth_day, 1405)
        phones.add(record.phone)
        national_ids.add(record.national_id)
    assert len(phones) == DEFAULT_COUNT
    assert len(national_ids) == DEFAULT_COUNT


def test_sample_csv_file_matches_the_generator(tmp_path: Path):
    rows = list(csv.reader(io.open(SAMPLE_FILE, encoding="utf-8-sig", newline="")))
    assert len(rows) == DEFAULT_COUNT + 1
    assert rows[0][0] == "ردیف" and "کد ملی" in rows[0] and "تاریخ تولد" in rows[0]

    records = generate_records(DEFAULT_COUNT, seed=1405, reference_year=DEFAULT_REFERENCE_YEAR)
    custom = tmp_path / "sample.csv"
    write_csv(records, custom)
    assert custom.read_text(encoding="utf-8-sig").splitlines()[1:] == [
        ",".join(str(v) for v in record.as_csv_row()) for record in records
    ]


# --------------------------------------------------------------------------- #
# Excel rules and Python rules must agree (live sandbox cases)
# --------------------------------------------------------------------------- #
@pytest.mark.parametrize("phone,expected", [
    ("09123456789", True),
    ("09011234567", True),
    ("08123456789", False),
    ("0912345678", False),
    ("0912345678a", False),
])
def test_sandbox_phone_cases(phone, expected):
    assert is_valid_mobile(phone) is expected


@pytest.mark.parametrize("code,expected", [
    ("0012345679", True),
    ("0499370899", True),
    ("0499370890", False),
    ("1111111111", False),
    ("123456789", False),
])
def test_sandbox_national_id_cases(code, expected):
    assert is_valid_national_id(code) is expected


@pytest.mark.parametrize("year,month,day,expected", [
    (1403, 12, 30, True),
    (1370, 5, 12, True),
    (1404, 12, 30, False),
    (1400, 8, 31, False),
    (1405, 13, 1, False),
    (1299, 1, 1, False),
])
def test_sandbox_date_cases(year, month, day, expected):
    assert is_valid_persian_date(year, month, day, max_year=1405) is expected


# --------------------------------------------------------------------------- #
# validate_data module
# --------------------------------------------------------------------------- #
def test_validate_sample_csv_report():
    records = validate_data.read_csv_records(SAMPLE_FILE)
    report = validate_data.validate_records(records, reference_year=1405)
    assert report["ok"] is True
    assert report["total"] == 120
    assert report["valid"] == 120
    assert report["incomplete"] == 0 and report["needs_fix"] == 0
    assert report["validity_rate"] == 1.0
    assert report["average_age"] == 29.5
    assert report["by_gender"] == {"زن": 67, "مرد": 53}
    assert report["by_province_top"][0] == ["تهران", 19]
    assert report["by_province_top"][1] == ["اصفهان", 17]
    assert report["age_buckets"] == {
        "زیر ۲۰": 38, "۲۰ تا ۲۹": 23, "۳۰ تا ۳۹": 20, "۴۰ تا ۴۹": 26, "۵۰ سال و بیشتر": 13,
    }
    assert report["duplicates"] == {"national_id": [], "phone": []}
    assert report["rows_with_issues"] == []


def _base_record(**overrides):
    record = {
        "row": 1, "first_name": "علی", "last_name": "آزمون", "phone": "09121234567",
        "national_id": "0012345679", "gender": "مرد", "province": "تهران", "city": "تهران",
        "birth_year": "1370", "birth_month": "5", "birth_day": "12",
    }
    record.update(overrides)
    return record


def test_validate_records_classifies_statuses_and_duplicates():
    records = [
        _base_record(row=1),
        _base_record(row=2),                                           # duplicate ID + phone
        _base_record(row=3, phone="08123456789", national_id="0499370890"),  # two invalid fields
        _base_record(row=4, birth_year="1404", birth_month="12", birth_day="30"),  # non-leap Esfand
        _base_record(row=5, first_name="", city=""),                   # incomplete
        _base_record(row=6, first_name="ا" * 21, province="یزد", city="تهران"),  # long name, wrong city
        _base_record(row=7, birth_year="1403", birth_month="12", birth_day="30", province="یزد", city="یزد"),
    ]
    report = validate_data.validate_records(records, reference_year=1405)
    assert report["total"] == 7
    assert report["valid"] == 3           # rows 1, 2 (duplicates do not change status) and 7
    assert report["incomplete"] == 1      # row 5
    assert report["needs_fix"] == 3       # rows 3, 4, 6
    assert report["ok"] is False
    assert report["duplicates"]["national_id"] == [{"value": "0012345679", "count": 6}]
    assert report["duplicates"]["phone"] == [{"value": "09121234567", "count": 6}]

    rows = {row["row"]: row for row in report["rows_with_issues"]}
    assert rows[5]["status"] == "ناقص"
    assert rows[3]["status"] == "نیازمند اصلاح"
    assert {issue["field"] for issue in rows[3]["issues"]} == {"phone", "national_id"}
    assert rows[4]["issues"][0]["field"] == "birth_day"
    assert "29" in rows[4]["issues"][0]["message"]
    assert {issue["field"] for issue in rows[6]["issues"]} == {"first_name", "city"}
    assert rows[7]["issues"] == []
    assert rows[7]["birth_date"] == "1403/12/30"


def test_cli_returns_zero_for_valid_csv_and_one_for_invalid(tmp_path: Path, capsys):
    assert validate_data.main([str(SAMPLE_FILE), "--year", "1405"]) == 0
    out = capsys.readouterr().out
    assert "قبول" in out and "120" in out

    bad = tmp_path / "bad.csv"
    with io.open(bad, "w", encoding="utf-8-sig", newline="") as handle:
        writer = csv.writer(handle)
        writer.writerow(list(validate_data.CSV_TO_FIELD))
        writer.writerow([1, "علی", "آزمون", "08123456789", "1111111111", "مرد",
                         "تهران", "تهران", 1404, 12, 30, ""])
    assert validate_data.main([str(bad), "--year", "1405"]) == 1
    out = capsys.readouterr().out
    assert "نیازمند اصلاح" in out
    assert validate_data.main([str(bad), "--year", "1405", "--json"]) == 1
    out = capsys.readouterr().out
    assert '"ok": false' in out
