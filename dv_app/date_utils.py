"""Надійний парсер дат і нормалізатор ПІБ / ІНН для таблиць ДВ."""

from __future__ import annotations

import calendar
import re
from datetime import date, datetime
from typing import Any, List, Optional, Tuple


_DATE_RE = re.compile(r"(\d{1,2})[./-](\d{1,2})[./-](\d{4})")
_RNOKPP_RE = re.compile(r"^\d{10}$")
_FILENAME_YM_RE = re.compile(r"(?<!\d)(20\d{2})[._-](0[1-9]|1[0-2])(?!\d)")
_FILENAME_MY_RE = re.compile(r"(?<!\d)(0[1-9]|1[0-2])[._-](20\d{2})(?!\d)")
_SPACES_RE = re.compile(r"\s+")
_APOSTROPHES = str.maketrans({
    "\u2019": "'",  # ’
    "\u2018": "'",  # ‘
    "\u02bc": "'",  # ʼ
    "`": "'",
    "\u00a0": " ",  # non-breaking space
})


def clean_text(value: Any) -> str:
    """Очищує рядок від зайвих пробілів і нерозривних пробілів."""
    if value is None:
        return ""
    s = str(value).translate(_APOSTROPHES)
    s = _SPACES_RE.sub(" ", s).strip()
    return s


def norm_pib(value: Any) -> str:
    """Нормалізація ПІБ для надійного порівняння (у т.ч. `_` у іноземних прізвищах)."""
    return _SPACES_RE.sub(" ", clean_text(value).replace("_", " ")).strip().lower()


def norm_inn(value: Any) -> str:
    """Нормалізація ІНН (РНОКПП) або серії/номера паспорта.

    Видаляє пробіли та хвости `.0` після читання чисел з Excel.
    """
    if value is None:
        return ""
    if isinstance(value, bool):
        return ""
    if isinstance(value, int):
        return str(value)
    if isinstance(value, float):
        if value.is_integer():
            return str(int(value))
        return str(value).strip()
    s = clean_text(value)
    if s.endswith(".0") and s[:-2].isdigit():
        s = s[:-2]
    # Для паспортних номерів на кшталт "ТТ 190619" прибираємо внутрішні пробіли при порівнянні
    return s


def inn_compare_key(value: Any) -> str:
    """Ключ для порівняння ІНН/паспортів (прибирає пробіли та ведучі нулі якщо потрібно)."""
    s = norm_inn(value).lower().replace(" ", "")
    return s


def is_valid_rnokpp(value: Any) -> bool:
    """Перевіряє, чи відповідає значення стандартному 10-значному РНОКПП (ІПН)."""
    s = norm_inn(value)
    return bool(_RNOKPP_RE.fullmatch(s))


def detect_period_from_filename(file_path: str) -> Optional[Tuple[int, int]]:
    """Намагається визначити `(місяць, рік)` із назви файлу (напр. `..._2026_10.xlsx` -> `(10, 2026)`)."""
    if not file_path:
        return None
    name = re.split(r"[\\/]", str(file_path))[-1]
    m_ym = _FILENAME_YM_RE.search(name)
    if m_ym:
        y, m = int(m_ym.group(1)), int(m_ym.group(2))
        if 1 <= m <= 12 and 2020 <= y <= 2100:
            return m, y
    m_my = _FILENAME_MY_RE.search(name)
    if m_my:
        m, y = int(m_my.group(1)), int(m_my.group(2))
        if 1 <= m <= 12 and 2020 <= y <= 2100:
            return m, y
    return None


def format_date(d: date) -> str:
    return d.strftime("%d.%m.%Y")


def parse_single_date(value: Any) -> Optional[date]:
    """Парсить одне значення дати з Excel або рядка."""
    if value is None:
        return None
    if isinstance(value, datetime):
        return value.date()
    if isinstance(value, date):
        return value
    s = clean_text(value)
    if not s:
        return None
    m = _DATE_RE.search(s)
    if not m:
        return None
    day, month, year = int(m.group(1)), int(m.group(2)), int(m.group(3))
    try:
        return date(year, month, day)
    except ValueError:
        return None


def extract_dates(value: Any) -> List[date]:
    """Витягує всі дати в порядку появи з комірки (datetime, багаторядковий рядок, через пробіл)."""
    if value is None:
        return []
    if isinstance(value, datetime):
        return [value.date()]
    if isinstance(value, date):
        return [value]
    s = str(value).replace("\u00a0", " ").strip()
    if not s:
        return []
    result: List[date] = []
    for m in _DATE_RE.finditer(s):
        day, month, year = int(m.group(1)), int(m.group(2)), int(m.group(3))
        try:
            result.append(date(year, month, day))
        except ValueError:
            continue
    return result


def parse_period_cells(
    start_val: Any,
    end_val: Any,
    control_month: int,
    control_year: int,
    category: str,
) -> Tuple[List[Tuple[date, date]], List[str]]:
    """Парсить дві комірки `з` / `по` у список валідних пар `(start, end)` та список помилок."""
    starts = extract_dates(start_val)
    ends = extract_dates(end_val)
    errors: List[str] = []

    raw_s = clean_text(start_val)
    raw_e = clean_text(end_val)

    # Перевірка, що не було тексту з нерозпізнаними "кривими" датами (напр. 31.02.2025 або .01.2023)
    if raw_s and not starts:
        errors.append(f"{category}: не розпізнано дату 'з' ({raw_s!r})")
    if raw_e and not ends:
        errors.append(f"{category}: не розпізнано дату 'по' ({raw_e!r})")

    if not starts and not ends:
        return [], errors

    if len(starts) != len(ends):
        errors.append(
            f"{category}: різна кількість дат 'з' ({len(starts)}) та 'по' ({len(ends)})"
        )

    pairs: List[Tuple[date, date]] = []
    last_day = calendar.monthrange(control_year, control_month)[1]
    month_start = date(control_year, control_month, 1)
    month_end = date(control_year, control_month, last_day)

    for idx in range(min(len(starts), len(ends))):
        sd, ed = starts[idx], ends[idx]
        if sd > ed:
            errors.append(
                f"{category}: початок {format_date(sd)} пізніше кінця {format_date(ed)}"
            )
            continue
        if sd.month != control_month or sd.year != control_year:
            errors.append(
                f"{category}: дата 'з' ({format_date(sd)}) не належить до {control_month:02d}.{control_year}"
            )
        if ed.month != control_month or ed.year != control_year:
            errors.append(
                f"{category}: дата 'по' ({format_date(ed)}) не належить до {control_month:02d}.{control_year}"
            )
        # Якщо період частково в межах місяця — зберігаємо його, помилку вже зафіксовано
        if sd <= month_end and ed >= month_start:
            pairs.append((sd, ed))
        else:
            pairs.append((sd, ed))

    return pairs, errors


def merge_period_cell_values(val1: Any, val2: Any) -> str:
    """Акуратно об'єднує значення двох комірок періодів або приміток під час злиття дублів."""
    def _to_str(v: Any) -> str:
        if v is None:
            return ""
        if isinstance(v, datetime):
            return format_date(v.date())
        if isinstance(v, date):
            return format_date(v)
        return str(v).strip()

    s1 = _to_str(val1)
    s2 = _to_str(val2)
    if s1 and s2:
        return f"{s1}\n{s2}"
    return s1 or s2


def dates_overlap(s1: date, e1: date, s2: date, e2: date, strict_vba: bool = True) -> bool:
    """Перевіряє перетин інтервалів `[s1, e1]` та `[s2, e2]`.

    У VBA використовувалася умова `(PL < KPD) And (KL > PPD) And (KL - PL > 1)`,
    яка ігнорує дотики по граничних датах (день виїзду/повернення) та одноденні записи.
    """
    if strict_vba:
        return (s2 < e1) and (e2 > s1) and ((e2 - s2).days > 1)
    return (s2 <= e1) and (e2 >= s1)
