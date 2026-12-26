"""Читання вхідних Excel-файлів (`.xlsm`/`.xlsx`) та форматований експорт результатів."""

from __future__ import annotations

import calendar
from collections import Counter
from pathlib import Path
from typing import Any, Callable, Dict, List, Optional, Tuple

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import column_index_from_string, get_column_letter

from .date_utils import (
    clean_text,
    detect_period_from_filename,
    extract_dates,
    format_date,
    norm_inn,
    parse_single_date,
)
from .models import (
    ALL_PERIOD_CATEGORIES,
    GZ_CATEGORIES,
    AbsenceRow,
    AbsenceSourceConfig,
    DvRecord,
    ProcessingResult,
    ShtatkaRow,
    SzchAlkoRow,
)
from .processor import get_period_layout_bounds

LogFn = Callable[[str], None]


def _noop_log(_msg: str) -> None:
    pass


# --- Кольорова палітра для експорту Excel ---
_FILL_HEADER = PatternFill("solid", fgColor="1F4E78")
_FILL_SUBHEADER = PatternFill("solid", fgColor="D9E1F2")
_FILL_OK = PatternFill("solid", fgColor="E2EFDA")
_FILL_WARN = PatternFill("solid", fgColor="FFF2CC")
_FILL_ERR = PatternFill("solid", fgColor="FCE4D6")
_FILL_CRIT = PatternFill("solid", fgColor="F8CBAD")
_FILL_10K = PatternFill("solid", fgColor="D9E1F2")
_FILL_30K = PatternFill("solid", fgColor="DDEBF7")
_FILL_50K = PatternFill("solid", fgColor="E2EFDA")
_FILL_100K = PatternFill("solid", fgColor="FCE4D6")
_FILL_100KP = PatternFill("solid", fgColor="E4DFEC")

_FONT_HEADER = Font(name="Calibri", size=10, bold=True, color="FFFFFF")
_FONT_BOLD = Font(name="Calibri", size=10, bold=True)
_FONT_REG = Font(name="Calibri", size=10)
_THIN = Side(border_style="thin", color="BFBFBF")
_BORDER = Border(left=_THIN, right=_THIN, top=_THIN, bottom=_THIN)


def _find_sheet_name(sheetnames: List[str], preferred: str, fallbacks: List[str] = None) -> Optional[str]:
    """Знаходить аркуш без урахування регістру та зайвих пробілів."""
    lower_map = {s.strip().lower(): s for s in sheetnames}
    candidates = [preferred] + (fallbacks or [])
    for c in candidates:
        if not c:
            continue
        found = lower_map.get(c.strip().lower())
        if found:
            return found
    return None


def _detect_period_from_pamyatka(wb: openpyxl.Workbook) -> Optional[Tuple[int, int]]:
    """Намагається прочитати період контролю (`C32` = `.07.2025`) із аркуша `пам'ятка`."""
    name = _find_sheet_name(wb.sheetnames, "пам'ятка", ["память", "памятка"])
    if not name:
        return None
    ws = wb[name]
    for row in ws.iter_rows(min_row=32, max_row=32, min_col=3, max_col=3, values_only=True):
        val = clean_text(row[0] if row else "")
        if val.startswith(".") and len(val) == 8:
            try:
                m = int(val[1:3])
                y = int(val[4:8])
                if 1 <= m <= 12 and 2020 <= y <= 2100:
                    return m, y
            except ValueError:
                pass
    return None


def _cell(row: Tuple[Any, ...], idx_1based: int) -> Any:
    pos = idx_1based - 1
    if 0 <= pos < len(row):
        return row[pos]
    return None


def _col_idx(letter: str) -> int:
    return column_index_from_string(letter.strip().upper())


def _is_template_2026_headers(header_rows: List[Tuple[Any, ...]]) -> bool:
    """Розпізнає новий формат зведеного шаблону (`шаблон ДВ`: заголовки R1..R3, E=ПІБ, F=ІПН, дані з R4)."""
    if not header_rows:
        return False
    r1 = header_rows[0] if len(header_rows) >= 1 else ()
    r3 = header_rows[2] if len(header_rows) >= 3 else ()
    e1 = clean_text(_cell(r1, 5)).lower()
    f1 = clean_text(_cell(r1, 6)).lower()
    g3 = clean_text(_cell(r3, 7)).lower()
    k3 = clean_text(_cell(r3, 11)).lower()
    if ("прізвище" in e1 or "піб" in e1) and ("іпн" in f1 or "інн" in f1 or "рно" in f1):
        return True
    g1 = clean_text(_cell(r1, 7)).lower()
    if ("10 000" in g1 or "додаток 1" in g1) and g3 == "з" and k3 == "з":
        return True
    return False


def _detect_main_sheet_and_format(wb: openpyxl.Workbook) -> Tuple[str, str]:
    """Знаходить головний аркуш ДВ незалежно від назви та визначає формат (`template_2026` або `legacy`)."""
    # 1. Спочатку перевіряємо всі аркуші на новий шаблон 2026 за заголовками R1..R3
    for name in wb.sheetnames:
        low = name.strip().lower()
        if low in ("штатка", "двійники", "сзч_алко", "основне", "пам'ятка", "память", "памятка", "періоди", "контроль"):
            continue
        if low.startswith("протокол") or low.startswith("помилки"):
            continue
        ws = wb[name]
        rows = list(ws.iter_rows(min_row=1, max_row=4, values_only=True))
        if _is_template_2026_headers(rows):
            return name, "template_2026"

    # 2. Інакше шукаємо класичний аркуш `Аркуш1` / фолбек
    main_sheet = _find_sheet_name(wb.sheetnames, "Аркуш1", ["Лист1", "Основна ДВ", "Sheet1"])
    if not main_sheet:
        main_sheet = wb.sheetnames[0]
    return main_sheet, "legacy"


def _detect_period_from_records(records: List[DvRecord]) -> Optional[Tuple[int, int]]:
    """Визначає найчастіший `(місяць, рік)` із дат періодів у завантажених записах."""
    counter: Counter[Tuple[int, int]] = Counter()
    for rec in records:
        for cat in ALL_PERIOD_CATEGORIES:
            s_val, e_val = rec.raw_periods.get(cat, (None, None))
            for d in extract_dates(s_val):
                if 2020 <= d.year <= 2100:
                    counter[(d.month, d.year)] += 1
            for d in extract_dates(e_val):
                if 2020 <= d.year <= 2100:
                    counter[(d.month, d.year)] += 1
    if not counter:
        return None
    return counter.most_common(1)[0][0]


def _format_no_pay_cell(row: Tuple[Any, ...]) -> str:
    """Формує короткий опис запису `Додаток 10 — не виплачувати` (AR..AV)."""
    violation_dt = _cell(row, 44)  # AR
    violation_type = clean_text(_cell(row, 45))  # AS
    s_val = _cell(row, 46)  # AT
    e_val = _cell(row, 47)  # AU
    note = clean_text(_cell(row, 48))  # AV
    if all(v is None or not clean_text(v) for v in (violation_dt, violation_type, s_val, e_val, note)):
        return ""

    parts: List[str] = []
    dt_p = parse_single_date(violation_dt)
    if dt_p:
        parts.append(f"дата: {format_date(dt_p)}")
    elif clean_text(violation_dt):
        parts.append(f"дата: {clean_text(violation_dt)}")
    if violation_type:
        parts.append(violation_type)
    s_dt = parse_single_date(s_val)
    e_dt = parse_single_date(e_val)
    if s_dt or e_dt:
        s_str = format_date(s_dt) if s_dt else clean_text(s_val)
        e_str = format_date(e_dt) if e_dt else clean_text(e_val)
        parts.append(f"період: {s_str}-{e_str}")
    if note:
        parts.append(note)
    return " | ".join(parts)


def _format_date_or_text(val: Any) -> str:
    dt = parse_single_date(val)
    if dt:
        return format_date(dt)
    return clean_text(val)


def load_main_workbook(
    file_path: str,
    log: LogFn = _noop_log,
) -> Tuple[
    List[DvRecord],
    List[List[Any]],
    List[ShtatkaRow],
    List[Any],
    List[List[Any]],
    List[SzchAlkoRow],
    List[Any],
    Optional[Tuple[int, int]],
]:
    """Читає основний файл (`.xlsm` або `.xlsx`) у режимі `read_only=True` для максимальної швидкості."""
    log(f"Читання файлу: {Path(file_path).name} ...")
    wb = openpyxl.load_workbook(file_path, data_only=True, read_only=True)
    try:
        detected_period = _detect_period_from_pamyatka(wb)
        period_source = "пам'ятка"
        if not detected_period:
            detected_period = detect_period_from_filename(file_path)
            period_source = "назва файлу"

        # --- Головний аркуш (автовизначення формату за заголовками) ---
        main_sheet, fmt = _detect_main_sheet_and_format(wb)
        ws = wb[main_sheet]
        records: List[DvRecord] = []

        if fmt == "template_2026":
            log(f"Розпізнано формат нового шаблону (R4+, E=ПІБ, F=ІПН) на аркуші `{main_sheet}`.")
            for r_idx, row in enumerate(ws.iter_rows(min_row=4, values_only=True), 4):
                if not row or all(v is None for v in row[:48]):
                    continue
                pib = clean_text(_cell(row, 5))
                if not pib:
                    continue
                inn = norm_inn(_cell(row, 6))
                note_100p_parts = [clean_text(_cell(row, 27)), clean_text(_cell(row, 28))]
                note_100p = " | ".join(p for p in note_100p_parts if p)

                rec = DvRecord(
                    row_index=r_idx,
                    unit_or_flag=_cell(row, 1),
                    unit=clean_text(_cell(row, 2)),
                    position=clean_text(_cell(row, 3)),
                    rank=clean_text(_cell(row, 4)),
                    pib=pib,
                    inn_str=inn,
                    inn_fes=inn,
                    template_format="template_2026",
                    raw_periods={
                        "10K": (_cell(row, 7), _cell(row, 8)),
                        "30K": (_cell(row, 11), _cell(row, 12)),
                        "50K": (_cell(row, 15), _cell(row, 16)),
                        "100K": (_cell(row, 19), _cell(row, 20)),
                        "100KP": (_cell(row, 24), _cell(row, 25)),
                        "100K_BZ": (_cell(row, 34), _cell(row, 35)),
                        "30K_INSTR": (_cell(row, 40), _cell(row, 41)),
                    },
                    note_10=clean_text(_cell(row, 10)),
                    note_30=clean_text(_cell(row, 14)),
                    note_50=clean_text(_cell(row, 18)),
                    note_100=clean_text(_cell(row, 22)),
                    note_100p=note_100p,
                    note_bz=clean_text(_cell(row, 37)),
                    note_instr=clean_text(_cell(row, 43)),
                    wound_date=_format_date_or_text(_cell(row, 23)),
                    missing_date=_format_date_or_text(_cell(row, 33)),
                    death_date=_format_date_or_text(_cell(row, 38)),
                    no_pay_info=_format_no_pay_cell(row),
                )
                # Зберігаємо 20100 (AC..AF) та смерть/примітки (AL..AM) у raw_extra_cols
                for dst_idx, src_idx in ((22, 29), (23, 30), (25, 32), (26, 38), (27, 39)):
                    val = _cell(row, src_idx)
                    if val is not None and clean_text(val):
                        rec.raw_extra_cols[dst_idx] = val
                records.append(rec)
        else:
            # Класичний формат (.xlsm / Аркуш1, R5+)
            has_fes_col = False
            header_row4 = None
            for r_idx, row in enumerate(ws.iter_rows(min_row=1, max_row=4, values_only=True), 1):
                if r_idx == 4:
                    header_row4 = row
            if header_row4:
                e_hdr = clean_text(_cell(header_row4, 5)).lower()
                f_hdr = clean_text(_cell(header_row4, 6)).lower()
                if "фес" in e_hdr or "інн" in e_hdr or "іпн" in e_hdr or f_hdr == "з":
                    has_fes_col = True

            shift = 0 if has_fes_col else -1
            if not has_fes_col:
                log("Увага: колонка E (ФЕС) не знайдена — буде додана автоматично (режим шаблону).")

            for r_idx, row in enumerate(ws.iter_rows(min_row=5, values_only=True), 5):
                if not row or all(v is None for v in row[:35]):
                    continue
                pib = clean_text(_cell(row, 3))
                if not pib:
                    continue
                inn_str = norm_inn(_cell(row, 4))
                inn_fes = norm_inn(_cell(row, 5)) if has_fes_col else ""

                rec = DvRecord(
                    row_index=r_idx,
                    unit_or_flag=_cell(row, 1),
                    rank=clean_text(_cell(row, 2)),
                    pib=pib,
                    inn_str=inn_str,
                    inn_fes=inn_fes,
                    template_format="legacy",
                    raw_periods={
                        "30K": (_cell(row, 6 + shift), _cell(row, 7 + shift)),
                        "50K": (_cell(row, 10 + shift), _cell(row, 11 + shift)),
                        "100K": (_cell(row, 14 + shift), _cell(row, 15 + shift)),
                        "100KP": (_cell(row, 18 + shift), _cell(row, 19 + shift)),
                    },
                    note_30=clean_text(_cell(row, 9 + shift)),
                    note_50=clean_text(_cell(row, 13 + shift)),
                    note_100=clean_text(_cell(row, 17 + shift)),
                    note_100p=clean_text(_cell(row, 21 + shift)),
                )
                # Додаткові колонки V..AF (22..30, крім підсумкових)
                for c_idx in range(22, 31):
                    if c_idx in (24, 28):
                        continue
                    val = _cell(row, c_idx + shift)
                    if val is not None and clean_text(val):
                        rec.raw_extra_cols[c_idx] = val

                if has_fes_col:
                    ai_raw = _cell(row, 35)
                    if ai_raw in (1, 2, 3, 4):
                        rec.inn_match_code = int(ai_raw)

                records.append(rec)

        log(f"Завантажено `{main_sheet}`: {len(records)} записів.")

        if not detected_period and records:
            detected_period = _detect_period_from_records(records)
            period_source = "дати таблиці"

        if detected_period:
            log(f"Виявлено період контролю ({period_source}): {detected_period[0]:02d}.{detected_period[1]}")

        # --- Двійники ---
        twins_list: List[List[Any]] = []
        t_sheet = _find_sheet_name(wb.sheetnames, "Двійники", ["двійники"])
        if t_sheet:
            for row in wb[t_sheet].iter_rows(min_row=2, values_only=True):
                if row and any(v is not None for v in row):
                    twins_list.append(list(row))
            log(f"Завантажено `{t_sheet}`: {len(twins_list)} записів.")

        # --- штатка ---
        shtatka_rows: List[ShtatkaRow] = []
        shtatka_headers: List[Any] = []
        s_sheet = _find_sheet_name(wb.sheetnames, "штатка", ["Штатка"])
        if s_sheet:
            shtatka_rows, shtatka_headers = _parse_shtatka_sheet(wb[s_sheet])
            s_fmt = shtatka_rows[0].shtatka_format if shtatka_rows else "legacy"
            s_fmt_label = "новий формат ГЗ" if s_fmt == "gz_2026" else "класичний формат"
            log(f"Завантажено `{s_sheet}` ({s_fmt_label}): {len(shtatka_rows)} записів.")

        # --- ОСНОВНЕ ---
        osnovne_rows: List[List[Any]] = []
        o_sheet = _find_sheet_name(wb.sheetnames, "ОСНОВНЕ", ["основне"])
        if o_sheet:
            for row in wb[o_sheet].iter_rows(min_row=2, values_only=True):
                if row and any(v is not None for v in row):
                    osnovne_rows.append(list(row))
            log(f"Завантажено `{o_sheet}`: {len(osnovne_rows)} записів.")

        # --- сзч_алко ---
        szch_rows: List[SzchAlkoRow] = []
        szch_headers: List[Any] = []
        z_sheet = _find_sheet_name(wb.sheetnames, "сзч_алко", ["СЗЧ_АЛКО", "Догани", "Догана"])
        if z_sheet:
            szch_rows, szch_headers = _parse_szch_sheet(wb[z_sheet])
            log(f"Завантажено `{z_sheet}`: {len(szch_rows)} записів.")

        return (
            records,
            twins_list,
            shtatka_rows,
            shtatka_headers,
            osnovne_rows,
            szch_rows,
            szch_headers,
            detected_period,
        )
    finally:
        wb.close()


def _find_header_col(headers: List[Any], keywords: Tuple[str, ...]) -> Optional[int]:
    """Шукає 1-based індекс колонки за точним або частковим збігом заголовка."""
    normed = [clean_text(h).lower() for h in headers]
    for kw in keywords:
        for idx, h in enumerate(normed, 1):
            if h == kw:
                return idx
    for kw in keywords:
        for idx, h in enumerate(normed, 1):
            if kw in h:
                return idx
    return None


def _detect_shtatka_format(headers: List[Any]) -> str:
    """Розпізнає формат штатного розпису: `gz_2026` (`11.11 штатка.xlsx`) або `legacy` (аркуш `.xlsm`)."""
    a1 = clean_text(_cell(tuple(headers), 1)).lower()
    b1 = clean_text(_cell(tuple(headers), 2)).lower()
    c1 = clean_text(_cell(tuple(headers), 3)).lower()
    g1 = clean_text(_cell(tuple(headers), 7)).lower()
    w1 = clean_text(_cell(tuple(headers), 23)).lower()
    if ("фізична особа" in a1 or "піб" in a1) and (
        "призначення" in b1 or "звільнення" in c1 or "№ п/п" in g1 or "статус" in w1
    ):
        return "gz_2026"
    return "legacy"


def _clean_shtatka_inn(value: Any) -> str:
    """Нормалізує ІНН зі штатки та відсіває фіктивний нуль (`0` / `0000...`)."""
    s = norm_inn(value)
    if s and s.isdigit() and int(s) == 0:
        return ""
    return s


def _parse_shtatka_sheet(ws) -> Tuple[List[ShtatkaRow], List[Any]]:
    headers: List[Any] = []
    rows: List[ShtatkaRow] = []
    fmt = "legacy"
    c_tab = 1
    c_pib = 2
    c_hire = 3
    c_fire = 4
    c_unit_code: Optional[int] = None
    c_inn = 5
    c_pos = 6
    c_rank = 9
    c_pass_ser = 10
    c_pass_no = 11
    c_reason = 16
    c_status: Optional[int] = None
    c_dept = 19
    stpd_cols: List[int] = []

    for r_idx, row in enumerate(ws.iter_rows(min_row=1, values_only=True), 1):
        if r_idx == 1:
            headers = list(row)
            fmt = _detect_shtatka_format(headers)
            if fmt == "gz_2026":
                c_pib = _find_header_col(headers, ("фізична особа", "піб", "прізвище")) or 1
                c_hire = _find_header_col(headers, ("дата призначення",)) or 2
                c_fire = _find_header_col(headers, ("дата звільнення",)) or 3
                c_unit_code = _find_header_col(headers, ("підрозділ",)) or 4
                c_inn = _find_header_col(headers, ("інд. код", "іпн", "інн", "рнокпп")) or 5
                c_pos = _find_header_col(headers, ("посада",)) or 6
                c_tab = _find_header_col(headers, ("№ п/п", "таб №", "таб")) or 7
                c_rank = _find_header_col(headers, ("військове звання", "звання")) or 10
                c_pass_ser = _find_header_col(headers, ("паспорт серія",)) or 11
                c_pass_no = _find_header_col(headers, ("паспорт №",)) or 12
                c_reason = _find_header_col(headers, ("причина звільнення",)) or 17
                c_status = _find_header_col(headers, ("статус",)) or 23
                c_dept = _find_header_col(headers, ("примітка", "stpdd")) or 26
                stpd_cols = [
                    idx
                    for idx, h in enumerate(headers, 1)
                    if clean_text(h).upper().startswith("STPD")
                    and clean_text(h).upper() != "STPDD"
                ]
            else:
                c_tab = _find_header_col(headers, ("таб №", "таб", "№ п/п")) or 1
                c_pib = _find_header_col(headers, ("фізична особа", "піб")) or 2
                c_hire = _find_header_col(headers, ("дата призначення",)) or 3
                c_fire = _find_header_col(headers, ("дата звільнення",)) or 4
                c_inn = _find_header_col(headers, ("інд. код", "іпн", "інн", "рнокпп")) or 5
                c_pos = _find_header_col(headers, ("посада",)) or 6
                c_rank = _find_header_col(headers, ("військове звання", "звання")) or 9
                c_pass_ser = _find_header_col(headers, ("паспорт серія",)) or 10
                c_pass_no = _find_header_col(headers, ("паспорт №",)) or 11
                c_reason = _find_header_col(headers, ("причина звільнення",)) or 16
                c_dept = _find_header_col(headers, ("stpdd", "примітка")) or 19
                c_status = _find_header_col(headers, ("статус",))
                c_unit_code = _find_header_col(headers, ("підрозділ",))
            continue
        if not row or all(v is None for v in row):
            continue
        pib = clean_text(_cell(row, c_pib))
        if not pib:
            continue
        fire_raw = _cell(row, c_fire)
        fire_dt = parse_single_date(fire_raw)
        dept = clean_text(_cell(row, c_dept))
        if not dept and stpd_cols:
            dept = "\\".join(
                part for sc in stpd_cols if (part := clean_text(_cell(row, sc)))
            )
        unit_code = clean_text(_cell(row, c_unit_code)) if c_unit_code else ""
        if not dept and unit_code:
            dept = unit_code

        rows.append(
            ShtatkaRow(
                row_index=r_idx,
                raw_values=list(row),
                tab_no=_cell(row, c_tab),
                pib=pib,
                hire_date=parse_single_date(_cell(row, c_hire)),
                fire_date=fire_dt,
                fire_date_raw=format_date(fire_dt) if fire_dt else clean_text(fire_raw),
                unit_code=unit_code,
                inn=_clean_shtatka_inn(_cell(row, c_inn)),
                position=clean_text(_cell(row, c_pos)),
                rank=clean_text(_cell(row, c_rank)),
                passport_series=clean_text(_cell(row, c_pass_ser)),
                passport_no=norm_inn(_cell(row, c_pass_no)),
                fire_reason=clean_text(_cell(row, c_reason)),
                status=clean_text(_cell(row, c_status)) if c_status else "",
                department=dept,
                shtatka_format=fmt,
            )
        )
    return rows, headers


def _is_szch_headers(headers: List[Any]) -> bool:
    """Розпізнає аркуш доган / СЗЧ / алко за заголовками (`Працівник`, `Лишити...`, `Тип догани`, `Не діє`)."""
    if not headers:
        return False
    normed = [clean_text(h).lower() for h in headers]
    has_pib = any("працівник" in h or "піб" in h or "фізична особа" in h for h in normed)
    has_marker = any(
        "лишити" in h or "тип догани" in h or "догана" in h or "не діє" in h or "наказ №" in h
        for h in normed
    )
    return has_pib and has_marker


def _format_order_no(value: Any) -> str:
    """Нормалізує номер наказу (зберігає рядки типу `5900;590`, прибирає `.0` у числових значень)."""
    if value is None or isinstance(value, bool):
        return ""
    if isinstance(value, int):
        return str(value)
    if isinstance(value, float):
        return str(int(value)) if value.is_integer() else clean_text(value)
    s = clean_text(value)
    if s.endswith(".0") and s[:-2].isdigit():
        return s[:-2]
    return s


def _parse_szch_sheet(ws) -> Tuple[List[SzchAlkoRow], List[Any]]:
    headers: List[Any] = []
    rows: List[SzchAlkoRow] = []
    c_pib, c_pos, c_dep, c_ord, c_dt, c_type, c_inact = 1, 2, 3, 4, 5, 6, 7

    for r_idx, row in enumerate(ws.iter_rows(min_row=1, values_only=True), 1):
        if r_idx == 1:
            headers = list(row)
            if _is_szch_headers(headers):
                c_pib = _find_header_col(headers, ("працівник", "піб", "прізвище", "фізична особа")) or 1
                c_pos = _find_header_col(headers, ("посада",)) or 2
                c_dep = _find_header_col(headers, ("лишити додаткової винагороди", "лишити дв", "лишити")) or 3
                c_ord = _find_header_col(headers, ("наказ №", "наказ", "№ наказу")) or 4
                c_dt = _find_header_col(headers, ("від", "дата наказу", "дата")) or 5
                c_type = _find_header_col(headers, ("тип догани", "причина", "тип")) or 6
                c_inact = _find_header_col(headers, ("не діє", "недіє", "скасовано")) or 7
            continue
        if not row or all(v is None for v in row):
            continue
        pib = clean_text(_cell(row, c_pib))
        if not pib:
            continue
        rows.append(
            SzchAlkoRow(
                row_index=r_idx,
                raw_values=list(row),
                pib=pib,
                position=clean_text(_cell(row, c_pos)),
                deprive_dv=_cell(row, c_dep),
                order_no=_format_order_no(_cell(row, c_ord)),
                order_date=_format_date_or_text(_cell(row, c_dt)),
                reprimand_type=clean_text(_cell(row, c_type)),
                inactive=_cell(row, c_inact),
            )
        )
    return rows, headers


def load_shtatka_file(file_path: str, log: LogFn = _noop_log) -> Tuple[List[ShtatkaRow], List[Any]]:
    wb = openpyxl.load_workbook(file_path, data_only=True, read_only=True)
    try:
        name = _find_sheet_name(wb.sheetnames, "штатка", ["Штатка", "Sheet1", "Аркуш1"]) or wb.sheetnames[0]
        rows, headers = _parse_shtatka_sheet(wb[name])
        s_fmt = rows[0].shtatka_format if rows else "legacy"
        s_fmt_label = (
            "новий формат ГЗ (A=ПІБ, C=дата звільн., W=статус)"
            if s_fmt == "gz_2026"
            else "класичний формат (A=Таб №, B=ПІБ, D=дата звільн.)"
        )
        log(f"Завантажено зовнішню штатку ({Path(file_path).name} / {name}, {s_fmt_label}): {len(rows)} записів.")
        return rows, headers
    finally:
        wb.close()


def load_szch_file(file_path: str, log: LogFn = _noop_log) -> Tuple[List[SzchAlkoRow], List[Any]]:
    wb = openpyxl.load_workbook(file_path, data_only=True, read_only=True)
    try:
        name = _find_sheet_name(wb.sheetnames, "сзч_алко", ["СЗЧ_АЛКО", "Догани", "Догана"])
        if not name:
            for sname in wb.sheetnames:
                first_row = next(wb[sname].iter_rows(min_row=1, max_row=1, values_only=True), ())
                if _is_szch_headers(list(first_row)):
                    name = sname
                    break
        if not name:
            name = _find_sheet_name(wb.sheetnames, "Sheet1", ["Аркуш1"]) or wb.sheetnames[0]
        rows, headers = _parse_szch_sheet(wb[name])
        dep_cnt = sum(
            1
            for r in rows
            if clean_text(r.deprive_dv) in ("1", "1.0", "так", "Так", "True", "true")
        )
        inact_cnt = sum(
            1
            for r in rows
            if clean_text(r.inactive).lower() not in ("", "0", "false", "ні", "-")
        )
        log(
            f"Завантажено зовнішні догани ({Path(file_path).name} / {name}): "
            f"{len(rows)} записів (лишити ДВ=1: {dep_cnt}, не діє: {inact_cnt})."
        )
        return rows, headers
    finally:
        wb.close()


def _is_medical_treatment_headers(headers: List[Any]) -> bool:
    """Розпізнає загальний файл лікування (`fmMedicalTreatment` або перебудований аркуш `Лікування`)."""
    if not headers:
        return False
    normed = [clean_text(h).lower() for h in headers]
    has_pib = any("особа" in h or "піб" in h or "прізвище" in h for h in normed)
    has_start = any("дата початку" in h for h in normed)
    has_end = any("дата закінчення" in h for h in normed)
    has_type = any("тип відправлення" in h for h in normed)
    return has_pib and has_start and (has_type or has_end)


def _is_vacation_headers(headers: List[Any]) -> bool:
    """Розпізнає загальний файл відпусток (`fmVacation` або похідні аркуші `Щорічна 2024` / `За сімейними` / `Для лікування`)."""
    if not headers:
        return False
    normed = [clean_text(h).lower() for h in headers]
    has_pib = any("піб" in h or "прізвище" in h or "особа" in h for h in normed)
    has_start = any("дата початку" in h for h in normed)
    has_vac_marker = any(
        "тип відпустки" in h
        or "останній день відпустки" in h
        or "фактична дата повернення" in h
        for h in normed
    )
    return has_pib and has_start and has_vac_marker


def _vacation_type_matches(source_key: str, vac_type: str) -> bool:
    """Фільтрує тип відпустки для відповідного джерела у зведеному аркуші `fmVacation`."""
    if source_key == "vidpustky" or not vac_type:
        return True
    t_low = vac_type.lower()
    if source_key == "vidp_simeyni":
        return "сімейн" in t_low
    if source_key == "vidp_likuvannya":
        return "лікуван" in t_low
    if source_key == "vidp_shorichna":
        # Окрім «Щорічна», підхоплюємо тут і рідкісні типи (Після звільнення з полону,
        # Додаткова УБД, вагітність, догляд за дитиною), щоб жоден запис не загубився.
        return ("сімейн" not in t_low) and ("лікуван" not in t_low)
    return True


_VACATION_KEYS = ("vidpustky", "vidp_shorichna", "vidp_simeyni", "vidp_likuvannya")


def _resolve_absence_sheet(
    wb: openpyxl.Workbook,
    source_key: str,
    preferred_sheet: str,
    fallback_sheet_names: Optional[List[str]] = None,
) -> Optional[str]:
    """Знаходить аркуш відривів за назвою або за заголовками (для відпусток і лікування)."""
    sheet = _find_sheet_name(wb.sheetnames, preferred_sheet, fallback_sheet_names or [])
    if not sheet and source_key == "likuvannya":
        for sname in wb.sheetnames:
            first_row = next(wb[sname].iter_rows(min_row=1, max_row=1, values_only=True), ())
            if _is_medical_treatment_headers(list(first_row)):
                sheet = sname
                break
    if not sheet and source_key in _VACATION_KEYS:
        for sname in wb.sheetnames:
            first_row = next(wb[sname].iter_rows(min_row=1, max_row=1, values_only=True), ())
            if _is_vacation_headers(list(first_row)):
                sheet = sname
                break
    return sheet


def _detect_absence_header_cols(
    headers: List[Any],
    fallback_cols: Dict[str, int],
) -> Dict[str, Any]:
    """Визначає індекси стовпців (1-based) за заголовками для файлів лікування й відпусток."""
    c_s = fallback_cols["start"]
    c_e = fallback_cols["end"]
    c_pib = fallback_cols["pib"]
    c_unit = fallback_cols["unit"]
    c_rank = fallback_cols["rank"]
    c_rank_fallback: Optional[int] = None
    c_planned_end: Optional[int] = None
    c_type: Optional[int] = None
    c_pos: Optional[int] = None
    c_place: Optional[int] = None
    mode = ""

    if _is_medical_treatment_headers(headers):
        mode = "medical"
        c_pib = _find_header_col(headers, ("особа", "піб", "прізвище")) or c_pib
        c_unit = _find_header_col(headers, ("поточний підрозділ", "підрозділ")) or c_unit
        c_rank = _find_header_col(headers, ("звання на дату початку", "військове звання", "звання")) or c_rank
        c_s = _find_header_col(headers, ("дата початку",)) or c_s
        c_e = _find_header_col(headers, ("дата закінчення",)) or c_e
        c_type = _find_header_col(headers, ("тип відправлення",))
        c_pos = _find_header_col(headers, ("посада",))
        c_place = _find_header_col(headers, ("місце лікування",))
    elif _is_vacation_headers(headers):
        mode = "vacation"
        c_pib = _find_header_col(headers, ("піб", "прізвище", "особа")) or c_pib
        c_unit = _find_header_col(headers, ("підрозділ", "поточний підрозділ")) or c_unit
        c_rank = _find_header_col(headers, ("звання на дату початку", "військове звання", "звання")) or c_rank
        c_rank_fallback = _find_header_col(headers, ("звання",))
        c_s = _find_header_col(headers, ("дата початку",)) or c_s
        c_actual = _find_header_col(headers, ("фактична дата повернення",))
        c_planned_end = _find_header_col(headers, ("останній день відпустки",))
        if c_actual is not None:
            c_e = c_actual
        elif c_planned_end is not None:
            c_e = c_planned_end
            c_planned_end = None
        c_type = _find_header_col(headers, ("тип відпустки",))
        c_place = _find_header_col(headers, ("адреса, куди їде", "адреса"))

    return {
        "mode": mode,
        "start": c_s,
        "end": c_e,
        "pib": c_pib,
        "unit": c_unit,
        "rank": c_rank,
        "rank_fallback": c_rank_fallback,
        "planned_end": c_planned_end,
        "type": c_type,
        "pos": c_pos,
        "place": c_place,
    }


def detect_absence_columns(
    file_path: str,
    source_key: str,
    preferred_sheet: str = "",
    fallback_sheet_names: Optional[List[str]] = None,
) -> Dict[str, Any]:
    """Автовизначає аркуш і літери стовпців для файлів відпусток та лікування."""
    p = Path(file_path)
    if not file_path or not p.exists():
        return {"detected": False, "note": "Файл не знайдено"}

    wb = openpyxl.load_workbook(str(p), data_only=True, read_only=True)
    try:
        sheet = _resolve_absence_sheet(
            wb,
            source_key,
            preferred_sheet,
            fallback_sheet_names,
        )
        if not sheet:
            return {
                "detected": False,
                "note": f"Не знайдено відповідний аркуш (доступні: {', '.join(wb.sheetnames)})",
            }
        header_row = next(wb[sheet].iter_rows(min_row=1, max_row=1, values_only=True), ())
        headers = list(header_row)
        detected = _detect_absence_header_cols(
            headers,
            {"start": 0, "end": 0, "pib": 0, "unit": 0, "rank": 0},
        )
        if not detected["mode"]:
            return {
                "detected": False,
                "sheet_name": sheet,
                "note": f"На аркуші «{sheet}» не розпізнано стандартні заголовки",
            }
        def _let(idx: int) -> str:
            return get_column_letter(idx) if idx and idx > 0 else ""

        return {
            "detected": True,
            "mode": detected["mode"],
            "sheet_name": sheet,
            "col_start": _let(detected["start"]),
            "col_end": _let(detected["end"]),
            "col_pib": _let(detected["pib"]),
            "col_unit": _let(detected["unit"]),
            "col_rank": _let(detected["rank"]),
            "note": f"Автовизначено ({sheet})",
        }
    finally:
        wb.close()


def load_absence_file(cfg: AbsenceSourceConfig, log: LogFn = _noop_log) -> List[AbsenceRow]:
    """Читає вказаний файл відривів за заголовками (для загальних файлів лікування й відпусток) або за колонками."""
    if not cfg.enabled or not cfg.file_path:
        return []
    p = Path(cfg.file_path)
    if not p.exists():
        log(f"Увага: файл для «{cfg.title}» не знайдено: {cfg.file_path}")
        return []
    wb = openpyxl.load_workbook(str(p), data_only=True, read_only=True)
    try:
        sheet = _resolve_absence_sheet(
            wb,
            cfg.key,
            cfg.sheet_name,
            cfg.fallback_sheet_names,
        )
        if not sheet:
            log(
                f"Увага: у файлі {p.name} не знайдено аркуш «{cfg.sheet_name}» "
                f"(доступні: {', '.join(wb.sheetnames)})"
            )
            return []
        ws = wb[sheet]
        header_row = next(ws.iter_rows(min_row=1, max_row=1, values_only=True), ())
        headers = list(header_row)
        cols = _detect_absence_header_cols(
            headers,
            {
                "start": _col_idx(cfg.col_start),
                "end": _col_idx(cfg.col_end),
                "pib": _col_idx(cfg.col_pib),
                "unit": _col_idx(cfg.col_unit),
                "rank": _col_idx(cfg.col_rank),
            },
        )
        c_s = cols["start"]
        c_e = cols["end"]
        c_pib = cols["pib"]
        c_unit = cols["unit"]
        c_rank = cols["rank"]
        c_rank_fallback: Optional[int] = cols["rank_fallback"]
        c_planned_end: Optional[int] = cols["planned_end"]
        c_type: Optional[int] = cols["type"]
        c_pos: Optional[int] = cols["pos"]
        c_place: Optional[int] = cols["place"]
        auto_mode = bool(cols["mode"])
        vacation_mode = cols["mode"] == "vacation"

        rows: List[AbsenceRow] = []
        type_counts: Counter[str] = Counter()
        open_count = 0
        planned_count = 0
        skipped_type_count = 0
        for row in ws.iter_rows(min_row=2, values_only=True):
            if not row:
                continue
            pib = clean_text(_cell(row, c_pib))
            if not pib:
                continue
            abs_type = clean_text(_cell(row, c_type)) if c_type else ""
            if vacation_mode and cfg.key in _VACATION_KEYS and abs_type:
                if not _vacation_type_matches(cfg.key, abs_type):
                    skipped_type_count += 1
                    continue
            s_raw = _cell(row, c_s)
            e_raw = _cell(row, c_e)
            s_dt = parse_single_date(s_raw)
            if s_dt is None:
                continue
            e_dt = parse_single_date(e_raw)
            end_is_planned = False
            if e_dt is None and c_planned_end is not None:
                plan_dt = parse_single_date(_cell(row, c_planned_end))
                if plan_dt is not None:
                    e_dt = plan_dt
                    end_is_planned = True
                    planned_count += 1
            if e_dt is None:
                open_count += 1
            if abs_type:
                type_counts[abs_type] += 1
            rank_val = clean_text(_cell(row, c_rank))
            if not rank_val and c_rank_fallback is not None:
                rank_val = clean_text(_cell(row, c_rank_fallback))
            rows.append(
                AbsenceRow(
                    source_key=cfg.key,
                    source_title=cfg.title,
                    unit=clean_text(_cell(row, c_unit)),
                    rank=rank_val,
                    pib=pib,
                    start=s_dt,
                    end=e_dt,
                    start_raw=format_date(s_dt),
                    end_raw=format_date(e_dt) if e_dt else clean_text(e_raw),
                    absence_type=abs_type,
                    position=clean_text(_cell(row, c_pos)) if c_pos else "",
                    place=clean_text(_cell(row, c_place)) if c_place else "",
                    end_is_planned=end_is_planned,
                )
            )
        extra_parts: List[str] = []
        if auto_mode:
            extra_parts.append("автовизначення колонок")
        if type_counts:
            types_str = ", ".join(f"{k}: {v}" for k, v in type_counts.most_common())
            extra_parts.append(f"типи: {types_str}")
        if skipped_type_count:
            extra_parts.append(f"пропущено ін. типів: {skipped_type_count}")
        if planned_count:
            extra_parts.append(f"за планом: {planned_count}")
        if open_count:
            extra_parts.append(f"відкритих: {open_count}")
        extra_sfx = f" [{'; '.join(extra_parts)}]" if extra_parts else ""
        log(f"Завантажено «{cfg.title}» ({p.name} / {sheet}): {len(rows)} записів{extra_sfx}.")
        return rows
    finally:
        wb.close()


# --- Експорт результатів ---

def _style_header_row(ws, row_num: int, max_col: int) -> None:
    for c in range(1, max_col + 1):
        cell = ws.cell(row_num, c)
        cell.fill = _FILL_HEADER
        cell.font = _FONT_HEADER
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = _BORDER


def _autofit_columns(ws, max_col: int, min_w: int = 10, max_w: int = 42, sample_rows: int = 80) -> None:
    for c in range(1, max_col + 1):
        col_let = get_column_letter(c)
        best = min_w
        for r in range(1, min(ws.max_row, sample_rows) + 1):
            val = ws.cell(r, c).value
            if val is None:
                continue
            s = str(val)
            longest = max((len(line) for line in s.splitlines()), default=0)
            best = max(best, min(max_w, longest + 3))
        ws.column_dimensions[col_let].width = best


def _write_periods_sheet(ws, result: ProcessingResult) -> None:
    """Формує аркуш `періоди`, повністю сумісний із імпортом у ГЗ (`втяжка період.xlsx`)."""
    bounds = get_period_layout_bounds(result.records)

    ws.cell(1, 1, "ПІБ")
    ws.cell(1, 2, "IHH")
    ws.cell(1, 3, "кількість днів")

    fill_by_cat = {
        "30K": _FILL_30K,
        "50K": _FILL_50K,
        "100K": _FILL_100K,
        "100KP": _FILL_100KP,
        "10K": _FILL_10K,
    }
    label_by_cat = {
        "30K": "30K",
        "50K": "50K",
        "100K": "100K",
        "100KP": "100KP",
        "10K": "10K",
    }

    max_col = 3
    for cat in GZ_CATEGORIES:
        sc, ec = bounds[cat]
        max_col = max(max_col, ec)
        lbl = label_by_cat[cat]
        for c in range(sc, ec + 1, 2):
            c_z = ws.cell(1, c, f"{lbl} З:")
            c_p = ws.cell(1, c + 1, f"{lbl} ПО:")
            c_z.fill = fill_by_cat[cat]
            c_p.fill = fill_by_cat[cat]
            c_z.font = _FONT_BOLD
            c_p.font = _FONT_BOLD
            c_z.alignment = Alignment(horizontal="center")
            c_p.alignment = Alignment(horizontal="center")

    for c in range(1, 4):
        cell = ws.cell(1, c)
        cell.fill = _FILL_HEADER
        cell.font = _FONT_HEADER
        cell.alignment = Alignment(horizontal="center", vertical="center")

    # Рядок 3 — адресні рядки (як у Module5)
    for col_idx, cat in ((4, "30K"), (5, "50K"), (6, "100K"), (7, "100KP"), (8, "10K")):
        ws.cell(3, col_idx, result.gz_ranges_semicolon.get(cat, ""))
        ws.cell(4, col_idx, result.gz_ranges.get(cat, ""))

    # Рядок 2 — підказки для користувача ГЗ
    ws.cell(2, 1, "Адреси ГЗ →")
    ws.cell(2, 4, f"30: {result.gz_ranges.get('30K', '')}")
    ws.cell(2, 5, f"50: {result.gz_ranges.get('50K', '')}")
    ws.cell(2, 6, f"100: {result.gz_ranges.get('100K', '')}")
    ws.cell(2, 7, f"ШПИТАЛЬ: {result.gz_ranges.get('100KP', '')}")
    ws.cell(2, 8, f"10: {result.gz_ranges.get('10K', '')}")

    # Дані починаються з рядка 5 — 1-в-1 як у старому Excel-файлі!
    for idx, rec in enumerate(result.records):
        r = 5 + idx
        ws.cell(r, 1, rec.pib)
        inn_cell = ws.cell(r, 2, rec.inn_fes)
        inn_cell.number_format = "@"
        ws.cell(r, 3, rec.gz_total_days)
        for cat in GZ_CATEGORIES:
            sc, _ec = bounds[cat]
            for p_idx, pp in enumerate(rec.periods.get(cat, [])):
                col = sc + p_idx * 2
                cz = ws.cell(r, col, pp.raw_start)
                cp = ws.cell(r, col + 1, pp.raw_end)
                cz.number_format = "@"
                cp.number_format = "@"

    ws.freeze_panes = "D5"
    ws.column_dimensions["A"].width = 34
    ws.column_dimensions["B"].width = 14
    ws.column_dimensions["C"].width = 14
    for c in range(4, max_col + 1):
        ws.column_dimensions[get_column_letter(c)].width = 12


def export_gz_import_file(result: ProcessingResult, out_path: str) -> str:
    """Експортує окремий файл `втяжка_період_ГЗ.xlsx` (аркуш `періоди`)."""
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "періоди"
    _write_periods_sheet(ws, result)
    wb.save(out_path)
    return out_path


def _write_main_sheet(ws, result: ProcessingResult) -> None:
    has_extra = (
        result.template_format == "template_2026"
        or result.total_days_by_cat.get("10K", 0) > 0
        or any(result.extra_days_by_cat.values())
        or bool(result.no_pay_records)
    )
    headers = [
        "двійник", "Військове звання", "Прізвище ім'я по батькові",
        "ІНН (стройова)", "ІНН (ФЕС)",
        "30000 З", "30000 ПО", "30K дн.", "30K Примітка",
        "50000 З", "50000 ПО", "50K дн.", "50K Примітка",
        "100000 З", "100000 ПО", "100K дн.", "100K Примітка",
        "100K поран. З", "100K поран. ПО", "100KP дн.", "100KP Примітка",
        "Всього днів", "Статус календаря", "Двійники (AG)",
        "!УВАГА!ДУБЛІ (AH)", "Код ІНН (AI)", "Примітка перевірки ІНН",
    ]
    has_shtatka_status = any(r.shtatka_status for r in result.records)
    if has_extra:
        headers.extend([
            "10000 З", "10000 ПО", "10K дн.", "10K Примітка",
            "100K БЗ З", "100K БЗ ПО", "100K БЗ дн.", "100K БЗ Примітка",
            "30K інстр. З", "30K інстр. ПО", "30K інстр. дн.", "30K інстр. Примітка",
            "Не виплачувати (Дод. 10)", "Підрозділ", "Посада",
        ])
    if has_shtatka_status:
        headers.append("Статус (штатка)")
    for c, h in enumerate(headers, 1):
        ws.cell(1, c, h)
    _style_header_row(ws, 1, len(headers))

    for idx, rec in enumerate(result.records, 2):
        ws.cell(idx, 1, rec.unit_or_flag)
        ws.cell(idx, 2, rec.rank)
        ws.cell(idx, 3, rec.pib)
        c_d = ws.cell(idx, 4, rec.inn_str)
        c_e = ws.cell(idx, 5, rec.inn_fes)
        c_d.number_format = "@"
        c_e.number_format = "@"

        for base_col, cat, note in (
            (6, "30K", rec.note_30),
            (10, "50K", rec.note_50),
            (14, "100K", rec.note_100),
            (18, "100KP", rec.note_100p),
        ):
            plist = rec.periods.get(cat, [])
            starts = "\n".join(p.raw_start for p in plist)
            ends = "\n".join(p.raw_end for p in plist)
            cs = ws.cell(idx, base_col, starts)
            ce = ws.cell(idx, base_col + 1, ends)
            cs.alignment = Alignment(wrap_text=True, vertical="top")
            ce.alignment = Alignment(wrap_text=True, vertical="top")
            ws.cell(idx, base_col + 2, rec.days_by_cat.get(cat, 0) or None)
            ws.cell(idx, base_col + 3, note)

        ws.cell(idx, 22, rec.total_days)
        st_cell = ws.cell(idx, 23, rec.calendar_status)
        if rec.calendar_status != "OK":
            st_cell.fill = _FILL_ERR
        else:
            st_cell.fill = _FILL_OK
        ws.cell(idx, 24, rec.is_duplicate_name)
        dup_cell = ws.cell(idx, 25, rec.duplicate_alert)
        if rec.duplicate_alert:
            dup_cell.fill = _FILL_CRIT
        ws.cell(idx, 26, rec.inn_match_code)
        note_cell = ws.cell(idx, 27, rec.inn_check_note)
        if rec.inn_check_note:
            note_cell.fill = _FILL_WARN

        if has_extra:
            for base_col, cat, note in (
                (28, "10K", rec.note_10),
                (32, "100K_BZ", rec.note_bz),
                (36, "30K_INSTR", rec.note_instr),
            ):
                plist = rec.periods.get(cat, [])
                starts = "\n".join(p.raw_start for p in plist)
                ends = "\n".join(p.raw_end for p in plist)
                cs = ws.cell(idx, base_col, starts)
                ce = ws.cell(idx, base_col + 1, ends)
                cs.alignment = Alignment(wrap_text=True, vertical="top")
                ce.alignment = Alignment(wrap_text=True, vertical="top")
                ws.cell(idx, base_col + 2, rec.days_by_cat.get(cat, 0) or None)
                ws.cell(idx, base_col + 3, note)
            np_cell = ws.cell(idx, 40, rec.no_pay_info)
            if rec.no_pay_info:
                np_cell.fill = _FILL_WARN
            ws.cell(idx, 41, rec.unit)
            ws.cell(idx, 42, rec.position)
        if has_shtatka_status:
            st_col = 43 if has_extra else 28
            sh_cell = ws.cell(idx, st_col, rec.shtatka_status)
            if rec.shtatka_status.upper() in ("СЗЧ", "200", "АРШ") and rec.total_days > 0:
                sh_cell.fill = _FILL_CRIT
            elif rec.shtatka_status.upper() in ("БЗВ", "ПЛН", "НЗ"):
                sh_cell.fill = _FILL_WARN

    ws.freeze_panes = "D2"
    ws.auto_filter.ref = f"A1:{get_column_letter(len(headers))}{max(1, ws.max_row)}"
    _autofit_columns(ws, len(headers), max_w=36)


def _write_control_sheet(ws, result: ProcessingResult) -> None:
    last_day = calendar.monthrange(result.config.control_year, result.config.control_month)[1]
    has_extra = any(result.extra_days_by_cat.values())
    has_10k = result.total_days_by_cat.get("10K", 0) > 0 or has_extra
    max_col = 46 if has_extra else (44 if has_10k else 43)
    ws.cell(1, 1, "ПІБ")
    ws.cell(1, 2, "IHH")
    ws.cell(1, 3, "кількість днів")
    for d in range(1, 32):
        ws.cell(1, d + 3, d)
    ws.cell(1, 36, "помилки")
    ws.cell(1, 37, "деталі помилок")
    ws.cell(1, 40, "кількість днів 30K")
    ws.cell(1, 41, "кількість днів 50K")
    ws.cell(1, 42, "кількість днів 100K")
    ws.cell(1, 43, "кількість днів 100KP")
    if has_10k:
        ws.cell(1, 44, "кількість днів 10K")
    if has_extra:
        ws.cell(1, 45, "кількість днів 100K БЗ")
        ws.cell(1, 46, "кількість днів 30K інстр.")
    _style_header_row(ws, 1, max_col)

    last_row = 4 + len(result.records)
    if result.records:
        sum_cols = [40, 41, 42, 43] + ([44] if has_10k else []) + ([45, 46] if has_extra else [])
        for col in sum_cols:
            col_let = get_column_letter(col)
            ws.cell(2, col, f"=SUM({col_let}5:{col_let}{last_row})")
            ws.cell(2, col).font = _FONT_BOLD

    for idx, rec in enumerate(result.records):
        r = 5 + idx
        ws.cell(r, 1, rec.pib)
        c_inn = ws.cell(r, 2, rec.inn_fes)
        c_inn.number_format = "@"
        ws.cell(r, 3, rec.total_days)
        for d in range(1, last_day + 1):
            tags = rec.calendar_days.get(d)
            if tags:
                cell = ws.cell(r, d + 3, " ".join(tags))
                if len(tags) > 1:
                    cell.fill = PatternFill("solid", fgColor="FFFF00")
                elif tags[0] == "30K":
                    cell.fill = _FILL_30K
                elif tags[0] == "50K":
                    cell.fill = _FILL_50K
                elif tags[0] == "100K":
                    cell.fill = _FILL_100K
                elif tags[0] == "100K_P":
                    cell.fill = _FILL_100KP
                elif tags[0] == "10K":
                    cell.fill = _FILL_10K
                elif tags[0] == "100K_BZ":
                    cell.fill = _FILL_WARN
                elif tags[0] == "30K_I":
                    cell.fill = _FILL_30K
        st = ws.cell(r, 36, rec.calendar_status)
        st.fill = _FILL_OK if rec.calendar_status == "OK" else _FILL_CRIT
        ws.cell(r, 37, rec.calendar_error_detail)
        ws.cell(r, 40, rec.days_by_cat.get("30K", 0) or None)
        ws.cell(r, 41, rec.days_by_cat.get("50K", 0) or None)
        ws.cell(r, 42, rec.days_by_cat.get("100K", 0) or None)
        ws.cell(r, 43, rec.days_by_cat.get("100KP", 0) or None)
        if has_10k:
            ws.cell(r, 44, rec.days_by_cat.get("10K", 0) or None)
        if has_extra:
            ws.cell(r, 45, rec.days_by_cat.get("100K_BZ", 0) or None)
            ws.cell(r, 46, rec.days_by_cat.get("30K_INSTR", 0) or None)

    ws.freeze_panes = "D5"
    ws.auto_filter.ref = f"A1:{get_column_letter(max_col)}{max(1, ws.max_row)}"
    ws.column_dimensions["A"].width = 34
    ws.column_dimensions["B"].width = 14
    ws.column_dimensions["C"].width = 12
    for d in range(1, 32):
        ws.column_dimensions[get_column_letter(d + 3)].width = 7
    ws.column_dimensions["AJ"].width = 11
    ws.column_dimensions["AK"].width = 36


def _write_shtatka_sheet(ws, result: ProcessingResult) -> None:
    has_ext_fields = any(r.status or r.unit_code for r in result.shtatka_rows)
    headers = [
        "Таб №", "Фізична особа", "Дата призначення", "Дата звільнення",
        "Інд. Код", "Посада", "Військове звання", "Причина звільнення",
        "Підрозділ", "Двійники (L)", "Результат перевірки (M)", "Статус звільнення",
    ]
    if has_ext_fields:
        headers.extend(["Код підр.", "Статус (штатка)"])
    for c, h in enumerate(headers, 1):
        ws.cell(1, c, h)
    _style_header_row(ws, 1, len(headers))
    for idx, sr in enumerate(result.shtatka_rows, 2):
        ws.cell(idx, 1, sr.tab_no)
        ws.cell(idx, 2, sr.pib)
        ws.cell(idx, 3, format_date(sr.hire_date) if sr.hire_date else "")
        ws.cell(idx, 4, sr.fire_date_raw)
        c_inn = ws.cell(idx, 5, sr.inn)
        c_inn.number_format = "@"
        ws.cell(idx, 6, sr.position)
        ws.cell(idx, 7, sr.rank)
        ws.cell(idx, 8, sr.fire_reason)
        ws.cell(idx, 9, sr.department)
        ws.cell(idx, 10, sr.twin_alert)
        ws.cell(idx, 11, sr.order_status)
        st = ws.cell(idx, 12, sr.fire_check_level)
        if sr.fire_check_level == "КРИТИЧНО":
            st.fill = _FILL_CRIT
        elif sr.fire_check_level.startswith("НОРМА"):
            st.fill = _FILL_OK
        if has_ext_fields:
            ws.cell(idx, 13, sr.unit_code)
            sc = ws.cell(idx, 14, sr.status)
            if sr.order_total_days > 0 and sr.status.upper() in ("СЗЧ", "200", "АРШ"):
                sc.fill = _FILL_CRIT
            elif sr.order_status and sr.status.upper() in ("БЗВ", "ПЛН", "НЗ"):
                sc.fill = _FILL_WARN
    ws.freeze_panes = "C2"
    ws.auto_filter.ref = f"A1:{get_column_letter(len(headers))}{max(1, ws.max_row)}"
    _autofit_columns(ws, len(headers))


def _write_szch_sheet(ws, result: ProcessingResult) -> None:
    headers = [
        "Працівник", "Посада", "Лишити ДВ", "Наказ №",
        "від", "Тип догани", "Не діє", "Результат перевірки (H)",
    ]
    for c, h in enumerate(headers, 1):
        ws.cell(1, c, h)
    _style_header_row(ws, 1, len(headers))
    for idx, row in enumerate(result.szch_rows, 2):
        ws.cell(idx, 1, row.pib)
        ws.cell(idx, 2, row.position)
        ws.cell(idx, 3, row.deprive_dv)
        c_ord = ws.cell(idx, 4, _format_order_no(row.order_no))
        c_ord.number_format = "@"
        c_dt = ws.cell(idx, 5, _format_date_or_text(row.order_date))
        c_dt.number_format = "@"
        ws.cell(idx, 6, row.reprimand_type)
        ws.cell(idx, 7, row.inactive)
        res_cell = ws.cell(idx, 8, row.result)
        if row.result:
            res_cell.fill = _FILL_CRIT
    ws.freeze_panes = "B2"
    ws.auto_filter.ref = f"A1:H{max(1, ws.max_row)}"
    _autofit_columns(ws, len(headers))


def _write_absence_protocol_sheet(ws, conflicts) -> None:
    has_ext = any(
        cf.absence_type or cf.absence_position or cf.absence_place
        for cf in conflicts
    )
    headers = [
        "Ознака", "Звання", "ПІБ", "ІНН", "Двійник",
        "Підрозділ у відриві", "Звання у відриві", "Помилка", "Може бути (OK)",
    ]
    if has_ext:
        is_vacation = bool(conflicts) and all(
            cf.source_key.startswith("vidp") for cf in conflicts
        )
        if is_vacation:
            headers.extend(["Тип відпустки", "Посада у відриві", "Адреса перебування"])
        else:
            headers.extend(["Тип відправлення", "Посада у відриві", "Місце лікування"])
    for c, h in enumerate(headers, 1):
        ws.cell(1, c, h)
    _style_header_row(ws, 1, len(headers))
    for idx, cf in enumerate(conflicts, 2):
        ws.cell(idx, 1, cf.unit_or_flag)
        ws.cell(idx, 2, cf.rank)
        ws.cell(idx, 3, cf.pib)
        c_inn = ws.cell(idx, 4, cf.inn)
        c_inn.number_format = "@"
        if cf.is_twin > 0:
            twin_lbl = "!УВАГА! ДВІЙНИК!!!"
        elif cf.is_probable_twin:
            twin_lbl = "ТЕЗКА? (різні ІПН)"
        else:
            twin_lbl = ""
        ws.cell(idx, 5, twin_lbl)
        ws.cell(idx, 6, cf.absence_unit)
        ws.cell(idx, 7, cf.absence_rank)
        ec = ws.cell(idx, 8, cf.error_text)
        oc = ws.cell(idx, 9, cf.maybe_ok_text)
        if cf.error_text:
            ec.fill = _FILL_ERR
        if cf.maybe_ok_text:
            oc.fill = _FILL_OK
        if has_ext:
            ws.cell(idx, 10, cf.absence_type)
            ws.cell(idx, 11, cf.absence_position)
            ws.cell(idx, 12, cf.absence_place)
    ws.freeze_panes = "D2"
    ws.auto_filter.ref = f"A1:{get_column_letter(len(headers))}{max(1, ws.max_row)}"
    _autofit_columns(ws, len(headers), max_w=55)


def _write_error_summary_sheet(ws, result: ProcessingResult) -> None:
    headers = ["Категорія перевірки", "ПІБ", "ІНН", "Звання", "Опис проблеми", "Днів у наказі"]
    for c, h in enumerate(headers, 1):
        ws.cell(1, c, h)
    _style_header_row(ws, 1, len(headers))

    r = 2
    for rec in result.calendar_error_records:
        ws.cell(r, 1, "Календар / перетин")
        ws.cell(r, 2, rec.pib)
        c_inn = ws.cell(r, 3, rec.inn_fes or rec.inn_str)
        c_inn.number_format = "@"
        ws.cell(r, 4, rec.rank)
        ws.cell(r, 5, rec.calendar_error_detail)
        ws.cell(r, 6, rec.total_days)
        ws.cell(r, 1).fill = _FILL_ERR
        r += 1

    for rec in result.records:
        if rec.duplicate_alert:
            ws.cell(r, 1, "Колізія ІНН (AH)")
            ws.cell(r, 2, rec.pib)
            c_inn = ws.cell(r, 3, rec.inn_fes or rec.inn_str)
            c_inn.number_format = "@"
            ws.cell(r, 4, rec.rank)
            ws.cell(r, 5, rec.duplicate_alert)
            ws.cell(r, 6, rec.total_days)
            ws.cell(r, 1).fill = _FILL_CRIT
            r += 1
        elif not rec.inn_fes or rec.inn_check_note:
            ws.cell(r, 1, "Перевірка ІНН / ПІБ")
            ws.cell(r, 2, rec.pib)
            c_inn = ws.cell(r, 3, rec.inn_fes or rec.inn_str)
            c_inn.number_format = "@"
            ws.cell(r, 4, rec.rank)
            ws.cell(r, 5, rec.inn_check_note or "Порожній ІНН ФЕС")
            ws.cell(r, 6, rec.total_days)
            ws.cell(r, 1).fill = _FILL_WARN
            r += 1

    for sr in result.fired_critical_rows:
        ws.cell(r, 1, "Звільнений у/до місяця ДВ")
        ws.cell(r, 2, sr.pib)
        c_inn = ws.cell(r, 3, sr.inn)
        c_inn.number_format = "@"
        ws.cell(r, 4, sr.rank)
        status_sfx = f", статус={sr.status}" if sr.status else ""
        ws.cell(r, 5, f"Дата звільнення: {sr.fire_date_raw} ({sr.fire_reason}{status_sfx}); {sr.order_status}")
        ws.cell(r, 6, sr.order_total_days or "")
        ws.cell(r, 1).fill = _FILL_CRIT
        r += 1

    for sr in result.shtatka_critical_status_rows:
        ws.cell(r, 1, f"Статус у штатці: {sr.status}")
        ws.cell(r, 2, sr.pib)
        c_inn = ws.cell(r, 3, sr.inn)
        c_inn.number_format = "@"
        ws.cell(r, 4, sr.rank)
        ws.cell(
            r,
            5,
            f"Статус «{sr.status}» у штатці разом із {sr.order_total_days} нарахованими дн. "
            f"(перевірте дату зміни статусу)",
        )
        ws.cell(r, 6, sr.order_total_days)
        ws.cell(r, 1).fill = _FILL_WARN
        r += 1

    for zr in result.szch_matched_rows:
        ws.cell(r, 1, "СЗЧ / Алко / Догана")
        ws.cell(r, 2, zr.pib)
        ws.cell(r, 3, "")
        ws.cell(r, 4, zr.position)
        ord_no = _format_order_no(zr.order_no)
        ord_dt = _format_date_or_text(zr.order_date)
        ord_parts: List[str] = []
        if ord_no:
            ord_parts.append(f"наказ №{ord_no}")
        if ord_dt:
            ord_parts.append(f"від {ord_dt}")
        ord_info = f" ({' '.join(ord_parts)})" if ord_parts else ""
        head = f"{zr.reprimand_type}{ord_info}".strip()
        desc = f"{head}; {zr.result}" if head else zr.result
        ws.cell(r, 5, desc)
        ws.cell(r, 6, zr.order_total_days or "")
        ws.cell(r, 1).fill = _FILL_CRIT
        r += 1

    for cfg in result.config.absence_sources:
        for cf in result.absence_conflicts.get(cfg.key, []):
            if cf.error_text:
                ws.cell(r, 1, f"Відрив: {cfg.title}")
                ws.cell(r, 2, cf.pib)
                c_inn = ws.cell(r, 3, cf.inn)
                c_inn.number_format = "@"
                ws.cell(r, 4, cf.rank)
                ws.cell(r, 5, cf.error_text)
                ws.cell(r, 6, "")
                ws.cell(r, 1).fill = _FILL_ERR
                r += 1

    ws.freeze_panes = "B2"
    ws.auto_filter.ref = f"A1:F{max(1, ws.max_row)}"
    _autofit_columns(ws, len(headers), max_w=60)


def export_full_workbook(result: ProcessingResult, out_path: str) -> str:
    """Експортує повний зведений файл з усіма аркушами та кольоровим форматуванням."""
    wb = openpyxl.Workbook()
    ws_summary = wb.active
    ws_summary.title = "Зведення"
    _write_summary_dashboard(ws_summary, result)

    _write_main_sheet(wb.create_sheet("Аркуш1"), result)
    _write_periods_sheet(wb.create_sheet("періоди"), result)
    _write_control_sheet(wb.create_sheet("контроль"), result)
    _write_error_summary_sheet(wb.create_sheet("Звіт_помилок"), result)
    _write_shtatka_sheet(wb.create_sheet("штатка"), result)
    _write_szch_sheet(wb.create_sheet("сзч_алко"), result)

    for cfg in result.config.absence_sources:
        sheet_title = cfg.protocol_sheet_name[:31] or f"прот_{cfg.key}"[:31]
        conflicts = result.absence_conflicts.get(cfg.key, [])
        _write_absence_protocol_sheet(wb.create_sheet(sheet_title), conflicts)

    wb.save(out_path)
    return out_path


def export_errors_report(result: ProcessingResult, out_path: str) -> str:
    """Експортує компактний звіт помилок для відправки в ГКтА."""
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Звіт_помилок_ГКтА"
    _write_error_summary_sheet(ws, result)
    ws_sum = wb.create_sheet("Зведення", 0)
    _write_summary_dashboard(ws_sum, result)
    wb.save(out_path)
    return out_path


def _write_summary_dashboard(ws, result: ProcessingResult) -> None:
    ws.cell(1, 1, f"ЗВЕДЕННЯ «ОСНОВНА ДВ» за {result.config.control_month:02d}.{result.config.control_year}")
    ws.cell(1, 1).font = Font(name="Calibri", size=14, bold=True, color="1F4E78")

    totals = result.total_days_by_cat
    extras = result.extra_days_by_cat
    fmt_label = "Новий шаблон 2026 (R4+)" if result.template_format == "template_2026" else "Класичний .xlsm (R5+)"
    shtatka_label = "Ні (звірку зі штаткою пропущено)"
    if result.has_shtatka:
        sh_fmt = "Новий формат ГЗ (A=ПІБ, W=Статус)" if result.shtatka_format == "gz_2026" else "Класичний формат (.xlsm)"
        shtatka_label = f"Так — {sh_fmt} ({len(result.shtatka_rows)} зап.)"
    rows_data = [
        ("Показник", "Значення"),
        ("Вхідний файл", Path(result.config.main_file).name if result.config.main_file else "—"),
        ("Формат таблиці", fmt_label),
        ("Штатка підключена", shtatka_label),
        ("Початково рядків", result.initial_row_count),
        ("Видалено порожніх рядків", result.empty_rows_removed),
        ("Об'єднано дублів", result.merged_rows_count),
        ("Унікальних військовослужбовців", len(result.records)),
        ("Днів 10 000 (Дод. 1)", totals["10K"]),
        ("Днів 30 000 штат (30K)", totals["30K"]),
        ("Днів 50 000 штат (50K)", totals["50K"]),
        ("Днів 100 000 штат (100K)", totals["100K"]),
        ("Днів 100 000 поранені (100KP)", totals["100KP"]),
        ("Всього днів (ГЗ: 10/30/50/100/100KP)", sum(totals.values())),
    ]
    if any(extras.values()):
        rows_data.extend([
            ("Днів 100 000 БЗ/полон (Дод. 7)", extras["100K_BZ"]),
            ("Днів 30 000 інстр. (Дод. 9)", extras["30K_INSTR"]),
            ("Всього днів (разом із дод. додатками)", sum(totals.values()) + sum(extras.values())),
        ])
    if result.no_pay_records:
        rows_data.append(("Записів 'не виплачувати' (Дод. 10)", len(result.no_pay_records)))
    rows_data.extend([
        ("Помилок календаря / перетинів", len(result.calendar_error_records)),
        ("Зауважень по ІНН / ПІБ / двійниках", len(result.inn_issue_records)),
        ("Ймовірних пар тезок (різні ІПН)", result.probable_twin_pairs_count),
        ("Звільнених у/до місяця ДВ (КРИТИЧНО)", len(result.fired_critical_rows)),
        ("Звільнених пізніше (НОРМА)", len(result.fired_next_month_rows)),
        ("Статус СЗЧ/АРШ у штатці з днями ДВ", len(result.shtatka_critical_status_rows)),
        ("СЗЧ / Алко / Догани у наказі", len(result.szch_matched_rows)),
        ("Діапазон ГЗ [30]", result.gz_ranges.get("30K", "")),
        ("Діапазон ГЗ [50]", result.gz_ranges.get("50K", "")),
        ("Діапазон ГЗ [100]", result.gz_ranges.get("100K", "")),
        ("Діапазон ГЗ [ШПИТАЛЬ]", result.gz_ranges.get("100KP", "")),
        ("Діапазон ГЗ [10]", result.gz_ranges.get("10K", "")),
    ])
    for r_idx, (k, v) in enumerate(rows_data, 3):
        ck = ws.cell(r_idx, 1, k)
        cv = ws.cell(r_idx, 2, v)
        ck.border = _BORDER
        cv.border = _BORDER
        if r_idx == 3:
            ck.fill = _FILL_HEADER
            cv.fill = _FILL_HEADER
            ck.font = _FONT_HEADER
            cv.font = _FONT_HEADER
        else:
            ck.font = _FONT_BOLD if "Всього" in k or "КРИТИЧНО" in k else _FONT_REG
            cv.font = _FONT_REG
    ws.column_dimensions["A"].width = 40
    ws.column_dimensions["B"].width = 65
