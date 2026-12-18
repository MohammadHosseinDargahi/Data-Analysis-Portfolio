"""
Deterministic generator for the sample registration dataset.

Run directly to regenerate ``data/sample_users.csv``::

    python scripts/sample_data.py
"""
from __future__ import annotations

import argparse
import csv
import io
import random
from dataclasses import dataclass, asdict
from pathlib import Path

from validators import (
    generate_national_id,
    is_valid_mobile,
    is_valid_national_id,
    is_valid_persian_date,
    normalize_digits,
    persian_month_days,
)

ROOT = Path(__file__).resolve().parent.parent
DATA_FILE = ROOT / "data" / "provinces_cities.csv"
SAMPLE_FILE = ROOT / "data" / "sample_users.csv"

DEFAULT_REFERENCE_YEAR = 1405
DEFAULT_COUNT = 120

MALE_NAMES = [
    "علی", "محمد", "حسین", "رضا", "امیرحسین", "مهدی", "حسن", "سعید", "محمدرضا", "ابوالفضل",
    "امیرعلی", "آرش", "بهرام", "پویا", "داریوش", "سینا", "فرهاد", "کاوه", "مسعود", "نوید",
    "هومن", "یاسر", "ایمان", "پیمان", "شهرام", "کیوان", "بابک", "فرزاد", "مجید", "وحید",
]
FEMALE_NAMES = [
    "فاطمه", "زهرا", "مریم", "سارا", "نرگس", "الهام", "زینب", "معصومه", "نگار", "نازنین",
    "شیرین", "پریسا", "مینا", "لیلا", "سمیرا", "آزاده", "بهاره", "تینا", "حدیث", "رعنا",
    "سمانه", "شقایق", "غزاله", "فرشته", "کیمیا", "گلناز", "مهسا", "نیلوفر", "هستی", "یاسمن",
]
LAST_NAMES = [
    "محمدی", "حسینی", "احمدی", "رضایی", "موسوی", "کریمی", "صادقی", "جعفری", "مرادی", "نوری",
    "شریفی", "اکبری", "قاسمی", "هاشمی", "امینی", "طاهری", "فرهادی", "کاظمی", "یوسفی", "عباسی",
    "زارع", "سلطانی", "بهرامی", "نجفی", "خسروی", "رحیمی", "صالحی", "غفاری", "ملکی", "شفیعی",
    "اسدی", "قربانی", "حیدری", "فتحی", "لطفی", "نعمتی", "یزدانی", "دهقان", "پورمحمدی", "سلیمانی",
]

MOBILE_PREFIXES = [
    "0912", "0915", "0919", "0911", "0913", "0917", "0935", "0936", "0937",
    "0938", "0930", "0990", "0991", "0901", "0902", "0921", "0933", "0939",
]

#: Relative weight of each province in the sample (bigger provinces -> more records).
PROVINCE_WEIGHTS = {
    "تهران": 16, "اصفهان": 10, "خراسان رضوی": 9, "فارس": 8, "خوزستان": 6,
    "آذربایجان شرقی": 6, "البرز": 5, "مازندران": 5, "گیلان": 4, "کرمان": 3,
    "آذربایجان غربی": 3, "کرمانشاه": 3, "قم": 3, "یزد": 3, "هرمزگان": 2,
    "سیستان و بلوچستان": 2, "گلستان": 2, "اردبیل": 2, "همدان": 2, "زنجان": 2,
    "قزوین": 2, "مرکزی": 2, "لرستان": 2, "بوشهر": 2, "کردستان": 2,
    "سمنان": 1, "چهارمحال و بختیاری": 1, "خراسان شمالی": 1, "خراسان جنوبی": 1,
    "ایلام": 1, "کهگیلویه و بویراحمد": 1,
}

CSV_HEADERS = [
    "ردیف", "نام", "نام خانوادگی", "شماره تماس", "کد ملی", "جنسیت",
    "استان", "شهر", "سال تولد", "ماه تولد", "روز تولد", "تاریخ تولد",
]


@dataclass(frozen=True)
class Record:
    row: int
    first_name: str
    last_name: str
    phone: str
    national_id: str
    gender: str
    province: str
    city: str
    birth_year: int
    birth_month: int
    birth_day: int

    @property
    def birth_date(self) -> str:
        return f"{self.birth_year}/{self.birth_month:02d}/{self.birth_day:02d}"

    def as_csv_row(self) -> list[object]:
        return [
            self.row, self.first_name, self.last_name, self.phone, self.national_id,
            self.gender, self.province, self.city, self.birth_year,
            self.birth_month, self.birth_day, self.birth_date,
        ]


def load_provinces(path: Path = DATA_FILE) -> dict[str, list[str]]:
    """Return an ordered mapping ``province -> [cities]`` from the CSV file."""
    provinces: dict[str, list[str]] = {}
    with io.open(path, encoding="utf-8-sig", newline="") as handle:
        for row in csv.DictReader(handle):
            provinces.setdefault(row["province"].strip(), []).append(row["city"].strip())
    return provinces


def generate_records(count: int = DEFAULT_COUNT, seed: int = 1405,
                     reference_year: int = DEFAULT_REFERENCE_YEAR) -> list[Record]:
    """Generate ``count`` unique, fully valid sample records."""
    rng = random.Random(seed)
    provinces = load_provinces()
    province_names = list(provinces)
    weights = [PROVINCE_WEIGHTS.get(name, 1) for name in province_names]

    used_phones: set[str] = set()
    used_ids: set[str] = set()
    records: list[Record] = []
    row = 0

    while len(records) < count:
        row += 1
        gender = rng.choice(("مرد", "زن"))
        first_name = rng.choice(MALE_NAMES if gender == "مرد" else FEMALE_NAMES)
        last_name = rng.choice(LAST_NAMES)

        # Phone: operator prefix + 7 random digits, unique in the dataset.
        while True:
            phone = rng.choice(MOBILE_PREFIXES) + "".join(str(rng.randrange(10)) for _ in range(7))
            if phone not in used_phones and is_valid_mobile(phone):
                used_phones.add(phone)
                break

        # National ID: 9 random digits + mod-11 check digit, unique in the dataset.
        while True:
            seed9 = str(rng.randrange(1, 10)) + "".join(str(rng.randrange(10)) for _ in range(8))
            national_id = generate_national_id(seed9)
            if national_id not in used_ids and is_valid_national_id(national_id):
                used_ids.add(national_id)
                break

        province = rng.choices(province_names, weights=weights, k=1)[0]
        city = rng.choice(provinces[province])

        birth_year = rng.randint(1350, reference_year - 3)
        birth_month = rng.randint(1, 12)
        birth_day = rng.randint(1, persian_month_days(birth_year, birth_month))
        assert is_valid_persian_date(birth_year, birth_month, birth_day, reference_year)

        records.append(Record(
            row=len(records) + 1,
            first_name=first_name,
            last_name=last_name,
            phone=phone,
            national_id=national_id,
            gender=gender,
            province=province,
            city=city,
            birth_year=birth_year,
            birth_month=birth_month,
            birth_day=birth_day,
        ))

    return records


def write_csv(records: list[Record], path: Path = SAMPLE_FILE) -> None:
    """Write the sample records to a UTF-8 (BOM) CSV file that Excel opens cleanly."""
    with io.open(path, "w", encoding="utf-8-sig", newline="") as handle:
        writer = csv.writer(handle)
        writer.writerow(CSV_HEADERS)
        for record in records:
            writer.writerow(record.as_csv_row())


def main() -> None:
    parser = argparse.ArgumentParser(description="Generate the sample dataset CSV.")
    parser.add_argument("--count", type=int, default=DEFAULT_COUNT)
    parser.add_argument("--seed", type=int, default=1405)
    parser.add_argument("--year", type=int, default=DEFAULT_REFERENCE_YEAR)
    args = parser.parse_args()

    records = generate_records(args.count, args.seed, args.year)
    write_csv(records)
    print(f"{len(records)} records written to data/sample_users.csv")


if __name__ == "__main__":
    main()
