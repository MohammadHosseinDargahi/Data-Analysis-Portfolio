"""
Core validation rules shared by the workbook generator, the CLI validator and the tests.

Keeping the rules in one place guarantees that the Python tooling and the Excel
formulas (data validation / helper columns) always agree with each other.
"""
from __future__ import annotations

import re

# --------------------------------------------------------------------------- #
# Constants
# --------------------------------------------------------------------------- #
PERSIAN_DIGITS = "۰۱۲۳۴۵۶۷۸۹"
ARABIC_DIGITS = "٠١٢٣٤٥٦٧٨٩"
LATIN_DIGITS = "0123456789"
_DIGIT_TRANS = str.maketrans(PERSIAN_DIGITS + ARABIC_DIGITS, LATIN_DIGITS * 2)

#: Valid Iranian mobile prefixes (first three digits). All start with 09.
MOBILE_PREFIXES = ("090", "091", "092", "093", "099")
MOBILE_LENGTH = 11

#: Iranian national ID (10 digits, mod-11 check digit).
NATIONAL_ID_LENGTH = 10

#: Persian (Jalali) calendar helpers.
MIN_BIRTH_YEAR = 1300
#: Persian leap years follow a 33-year cycle; these remainders are leap years.
LEAP_REMAINDERS = frozenset({1, 5, 9, 13, 17, 22, 26, 30})

#: Iranian mobile operators (used in the README / prompts).
MOBILE_OPERATORS = {
    "0901": "ایرانسل",
    "0902": "ایرانسل",
    "0903": "ایرانسل",
    "0904": "ایرانسل",
    "0905": "ایرانسل",
    "0910": "همراه اول",
    "0911": "همراه اول",
    "0912": "همراه اول",
    "0913": "همراه اول",
    "0914": "همراه اول",
    "0915": "همراه اول",
    "0916": "همراه اول",
    "0917": "همراه اول",
    "0918": "همراه اول",
    "0919": "همراه اول",
    "0920": "همراه اول",
    "0921": "همراه اول",
    "0922": "همراه اول",
    "0930": "ایرانسل",
    "0933": "ایرانسل",
    "0935": "ایرانسل",
    "0936": "ایرانسل",
    "0937": "ایرانسل",
    "0938": "ایرانسل",
    "0939": "ایرانسل",
    "0990": "همراه اول",
    "0991": "همراه اول",
    "0992": "همراه اول",
    "0993": "همراه اول",
    "0994": "همراه اول",
}


# --------------------------------------------------------------------------- #
# Helpers
# --------------------------------------------------------------------------- #
def normalize_digits(value: object) -> str:
    """Convert Persian/Arabic digits to Latin digits and strip whitespace."""
    if value is None:
        return ""
    return str(value).translate(_DIGIT_TRANS).strip()


def normalize_text(value: object) -> str:
    """Normalise Arabic Yeh/Kaf and collapse double spaces (for names/cities)."""
    if value is None:
        return ""
    text = str(value).replace("ي", "ی").replace("ك", "ک").replace("  ", " ")
    return text.strip()


# --------------------------------------------------------------------------- #
# Mobile phone
# --------------------------------------------------------------------------- #
def is_valid_mobile(phone: object) -> bool:
    """Return True for an 11-digit Iranian mobile number starting with 09.

    Rules
    -----
    * exactly 11 digits (after converting Persian digits),
    * starts with one of the operator prefixes 090, 091, 092, 093, 099,
    * not all identical digits (a defensive check; already impossible once
      the first three digits are one of 090, 091, 092, 093, 099).
    """
    text = normalize_digits(phone)
    if len(text) != MOBILE_LENGTH or not text.isascii() or not text.isdigit():
        return False
    if text[:3] not in MOBILE_PREFIXES:
        return False
    if len(set(text)) == 1:
        return False
    return True


def mobile_operator(phone: object) -> str:
    """Return the operator name for a valid phone number, otherwise ''."""
    text = normalize_digits(phone)
    if not is_valid_mobile(text):
        return ""
    return MOBILE_OPERATORS.get(text[:4], "نامشخص")


# --------------------------------------------------------------------------- #
# Iranian national ID (کد ملی)
# --------------------------------------------------------------------------- #
def national_id_check_digit(first_nine: str) -> int:
    """Compute the mod-11 check digit for the first nine digits of a national ID.

    ``sum(d[i] * (10 - i) for i in 0..8) % 11`` -> if the remainder is lower
    than 2 it is the check digit, otherwise ``11 - remainder``.
    """
    first_nine = normalize_digits(first_nine)
    if len(first_nine) != 9 or not first_nine.isdigit():
        raise ValueError("first_nine must contain exactly 9 digits")
    total = sum(int(digit) * (10 - index) for index, digit in enumerate(first_nine))
    remainder = total % 11
    return remainder if remainder < 2 else 11 - remainder


def is_valid_national_id(code: object) -> bool:
    """Validate a 10-digit Iranian national ID including its check digit."""
    text = normalize_digits(code)
    if len(text) != NATIONAL_ID_LENGTH or not text.isascii() or not text.isdigit():
        return False
    if len(set(text)) == 1:  # 0000000000, 1111111111, ... are invalid
        return False
    return int(text[9]) == national_id_check_digit(text[:9])


def generate_national_id(seed9: str) -> str:
    """Build a complete valid national ID from 9 leading digits.

    Raises ``ValueError`` when the nine digits are all identical, because the
    resulting code (``1111111111``, ``2222222222``, ...) is rejected by
    :func:`is_valid_national_id` regardless of its check digit.
    """
    seed9 = normalize_digits(seed9).zfill(9)[:9]
    if not (seed9.isascii() and seed9.isdigit()):
        raise ValueError("seed9 must contain digits only")
    if len(set(seed9)) == 1:
        raise ValueError("seed9 must not consist of a single repeated digit")
    return seed9 + str(national_id_check_digit(seed9))


# --------------------------------------------------------------------------- #
# Persian (Jalali) date
# --------------------------------------------------------------------------- #
def is_persian_leap_year(year: int) -> bool:
    """Return True when ``year`` is a leap year in the Persian calendar."""
    return year % 33 in LEAP_REMAINDERS


def persian_month_days(year: int, month: int) -> int:
    """Number of days of a Persian month (months 1-6: 31, 7-11: 30, 12: 29/30)."""
    if not 1 <= month <= 12:
        raise ValueError("month must be between 1 and 12")
    if month <= 6:
        return 31
    if month <= 11:
        return 30
    return 30 if is_persian_leap_year(year) else 29


def is_valid_persian_date(year: object, month: object, day: object,
                          max_year: int = 1405) -> bool:
    """Validate a Persian birth date, including month length and leap years."""
    y = normalize_digits(year)
    m = normalize_digits(month)
    d = normalize_digits(day)
    if not (y.isdigit() and m.isdigit() and d.isdigit()):
        return False
    yi, mi, di = int(y), int(m), int(d)
    if not (MIN_BIRTH_YEAR <= yi <= max_year):
        return False
    if not 1 <= mi <= 12:
        return False
    return 1 <= di <= persian_month_days(yi, mi)


def age_from_birth_year(birth_year: object, reference_year: int = 1405) -> int | None:
    """Approximate age (in Persian years) from the year of birth."""
    text = normalize_digits(birth_year)
    if not text.isdigit():
        return None
    return reference_year - int(text)
