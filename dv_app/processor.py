"""Оптимізований рушій обробки, перевірки та зведення таблиць «ОСНОВНА ДВ»."""

from __future__ import annotations

import calendar
from collections import defaultdict
from datetime import date
from typing import Callable, Dict, List, Optional, Tuple

from openpyxl.utils import get_column_letter

from .date_utils import (
    clean_text,
    dates_overlap,
    format_date,
    inn_compare_key,
    is_valid_rnokpp,
    merge_period_cell_values,
    norm_inn,
    norm_pib,
    parse_period_cells,
    parse_single_date,
)
from .models import (
    ALL_PERIOD_CATEGORIES,
    GZ_CATEGORIES,
    PERIOD_SHEET_LAYOUT,
    AbsenceConflict,
    AbsenceRow,
    AbsenceSourceConfig,
    DvRecord,
    PeriodPair,
    PipelineConfig,
    ProcessingResult,
    ShtatkaRow,
    SzchAlkoRow,
)

LogFn = Callable[[str], None]


def _noop_log(_msg: str) -> None:
    pass


def _col_letter_pair_string(start_col: int, end_col: int) -> Tuple[str, str]:
    """Повертає дві строки адрес: `(для ГЗ 'D,E;F,G;', для рядка 3 ';D;E;F;G')`."""
    gz_pairs: List[str] = []
    semi_parts: List[str] = []
    for c in range(start_col, end_col + 1, 2):
        c1 = get_column_letter(c)
        c2 = get_column_letter(c + 1)
        gz_pairs.append(f"{c1},{c2}")
        semi_parts.append(c1)
        semi_parts.append(c2)
    gz_str = ";".join(gz_pairs) + (";" if gz_pairs else "")
    semi_str = (";" + ";".join(semi_parts)) if semi_parts else ""
    return gz_str, semi_str


def step_prepare(
    records: List[DvRecord],
    twins_list: List[List],
    log: LogFn = _noop_log,
) -> Tuple[List[DvRecord], int, int]:
    """Етап 1 (Модуль 17): очищення порожніх рядків та перевірка `Двійники` (колонка AG)."""
    cleaned: List[DvRecord] = []
    removed = 0
    twin_pibs: Dict[str, int] = defaultdict(int)
    twin_inns: set[str] = set()

    for row in twins_list:
        if not row:
            continue
        pib_t = norm_pib(row[0] if len(row) > 0 else "")
        if pib_t:
            twin_pibs[pib_t] += 1
        inn_t = inn_compare_key(row[1] if len(row) > 1 else "")
        if inn_t:
            twin_inns.add(inn_t)

    # Автопошук ймовірних двійників (однаковий ПІБ, але різні непорожні ІНН/ІПН)
    pib_to_inns: Dict[str, set[str]] = defaultdict(set)
    for rec in records:
        p_norm = norm_pib(rec.pib)
        ik = inn_compare_key(rec.inn_fes or rec.inn_str)
        if p_norm and ik:
            pib_to_inns[p_norm].add(ik)
    probable_twin_pibs = {p for p, inns in pib_to_inns.items() if len(inns) > 1}

    for rec in records:
        if not clean_text(rec.pib):
            removed += 1
            continue
        p_norm = norm_pib(rec.pib)
        rec.is_duplicate_name = twin_pibs.get(p_norm, 0)
        # Додатковий сигнал, якщо РНОКПП фігурує у списку двійників (але ПІБ могло відрізнятися пробілами)
        d_key = inn_compare_key(rec.inn_str)
        e_key = inn_compare_key(rec.inn_fes)
        if rec.is_duplicate_name == 0 and (
            (d_key and d_key in twin_inns) or (e_key and e_key in twin_inns)
        ):
            rec.inn_check_note = _append_note(
                rec.inn_check_note, "ІНН є у вкладці Двійники (перевірте ПІБ)"
            )
        if p_norm in probable_twin_pibs:
            rec.is_probable_twin = True
        if rec.is_duplicate_name == 0 and p_norm in probable_twin_pibs:
            other_count = len(pib_to_inns[p_norm])
            rec.inn_check_note = _append_note(
                rec.inn_check_note,
                f"Ймовірний двійник (тезка з {other_count} різними ІПН)",
            )
        cleaned.append(rec)

    log(
        f"Етап 1 (Підготовка): залишено {len(cleaned)} рядків, видалено порожніх: {removed}, "
        f"двійників (за вкладкою) знайдено: {sum(1 for r in cleaned if r.is_duplicate_name > 0)}, "
        f"ймовірних пар тезок (різні ІПН): {len(probable_twin_pibs)}"
    )
    return cleaned, removed, len(probable_twin_pibs)


def _append_note(existing: str, addition: str) -> str:
    if not addition:
        return existing
    if addition in existing:
        return existing
    return f"{existing}; {addition}" if existing else addition


def step_match_inn(
    records: List[DvRecord],
    shtatka_rows: List[ShtatkaRow],
    osnovne_rows: List[List],
    log: LogFn = _noop_log,
) -> None:
    """Етап 2 (Модуль 1): підстановка ІНН із `штатка` та `ОСНОВНЕ` зі статусами 1/2/3/4."""
    # Індекси O(1) для `штатка`
    pib_to_shtatka: Dict[str, List[ShtatkaRow]] = defaultdict(list)
    inn_to_shtatka: Dict[str, List[ShtatkaRow]] = defaultdict(list)

    for sr in shtatka_rows:
        p = norm_pib(sr.pib)
        if p:
            pib_to_shtatka[p].append(sr)
        k = inn_compare_key(sr.inn)
        if k:
            inn_to_shtatka[k].append(sr)

    # Індекс для `ОСНОВНЕ` (E = індекс 4 ПІБ, G = індекс 6 ІНН)
    osnovne_map: Dict[str, str] = {}
    for row in osnovne_rows:
        if len(row) > 6:
            p = norm_pib(row[4])
            i_val = norm_inn(row[6])
            if p and i_val and p not in osnovne_map:
                osnovne_map[p] = i_val

    has_shtatka = bool(shtatka_rows)
    counts = {1: 0, 2: 0, 3: 0, 4: 0, "empty_fes": 0, "mismatch": 0, "nonstandard": 0}

    for rec in records:
        p_norm = norm_pib(rec.pib)
        d_raw = norm_inn(rec.inn_str)
        d_key = inn_compare_key(d_raw)
        e_raw = norm_inn(rec.inn_fes)
        matched_sr: Optional[ShtatkaRow] = None

        # Якщо ІНН ФЕС вже заповнено у вихідному файлі, ми його НЕ затираємо,
        # але перевіряємо відповідність зі штаткою та фіксуємо код AI.
        if not e_raw:
            matched_code: Optional[int] = None
            found_inn = ""

            if has_shtatka:
                # Пошук кандидатів по ПІБ або ПІБ+"1" (як у VBA Module1)
                candidates = list(pib_to_shtatka.get(p_norm, []))
                if not candidates:
                    candidates = list(pib_to_shtatka.get(p_norm + "1", []))

                if candidates:
                    for sr in candidates:
                        sr_inn = norm_inn(sr.inn)
                        sr_key = inn_compare_key(sr_inn)
                        if d_key and sr_key and d_key == sr_key:
                            found_inn = sr_inn
                            matched_code = 1
                            matched_sr = sr
                            break
                    if matched_code is None and rec.is_duplicate_name == 0:
                        # ПІБ співпало, але ІНН різні (або D порожнє) і це не двійник
                        matched_sr = candidates[0]
                        found_inn = norm_inn(matched_sr.inn)
                        matched_code = 2
                        if d_key and inn_compare_key(found_inn) != d_key:
                            rec.inn_check_note = _append_note(
                                rec.inn_check_note, f"Різні ІНН: стройова={d_raw}, штатка={found_inn}"
                            )
                        elif not d_key:
                            rec.inn_check_note = _append_note(
                                rec.inn_check_note, "Порожній ІНН стройової, підставлено зі штатки"
                            )

                # Пошук по ІНН (тільки якщо d_key НЕ порожній — виправлення бага VBA!)
                if matched_code is None and d_key and d_key in inn_to_shtatka:
                    matched_sr = inn_to_shtatka[d_key][0]
                    found_inn = norm_inn(matched_sr.inn)
                    matched_code = 3
                    rec.inn_check_note = _append_note(
                        rec.inn_check_note, f"ПІБ у штатці відрізняється: {matched_sr.pib}"
                    )

            # Резервний пошук у вкладці `ОСНОВНЕ`
            if not found_inn and p_norm in osnovne_map:
                found_inn = osnovne_map[p_norm]
                matched_code = 4
                rec.inn_check_note = _append_note(rec.inn_check_note, "Підставлено з ОСНОВНЕ")

            if found_inn:
                rec.inn_fes = found_inn
                rec.inn_match_code = matched_code
            else:
                rec.inn_check_note = _append_note(
                    rec.inn_check_note,
                    "Відсутній ІНН ФЕС (можливо іноземець або помилка ПІБ)",
                )
        else:
            # Перевірка вже існуючого E (ФЕС) проти `штатка`
            e_key = inn_compare_key(e_raw)
            pib_candidates = (
                list(pib_to_shtatka.get(p_norm, []))
                + list(pib_to_shtatka.get(p_norm + "1", []))
                if has_shtatka
                else []
            )
            inn_candidates = inn_to_shtatka.get(e_key, []) if (has_shtatka and e_key) else []

            if has_shtatka:
                exact_pib_inn = next(
                    (sr for sr in pib_candidates if inn_compare_key(sr.inn) == e_key),
                    None,
                )
                if exact_pib_inn is not None:
                    matched_sr = exact_pib_inn
                elif inn_candidates:
                    matched_sr = inn_candidates[0]
                elif pib_candidates:
                    matched_sr = pib_candidates[0]

            if has_shtatka and rec.inn_match_code is None:
                if d_key and d_key == e_key and any(
                    inn_compare_key(sr.inn) == e_key for sr in pib_candidates
                ):
                    rec.inn_match_code = 1
                elif pib_candidates and rec.is_duplicate_name == 0:
                    rec.inn_match_code = 2
                elif inn_candidates:
                    rec.inn_match_code = 3
                elif p_norm in osnovne_map:
                    rec.inn_match_code = 4
            elif not has_shtatka and rec.inn_match_code is None and p_norm in osnovne_map:
                rec.inn_match_code = 4

            if d_key and e_key and d_key != e_key:
                counts["mismatch"] += 1
                rec.inn_check_note = _append_note(
                    rec.inn_check_note, f"ІНН стройової ({d_raw}) ≠ ФЕС ({e_raw})"
                )
            if not d_key:
                rec.inn_check_note = _append_note(
                    rec.inn_check_note, "Порожній ІНН стройової"
                )
            # Додаткова VLOOKUP-звірка ПІБ зі штаткою (лише якщо штатка завантажена!)
            if has_shtatka and not pib_candidates:
                if inn_candidates:
                    rec.inn_check_note = _append_note(
                        rec.inn_check_note, f"ПІБ у штатці: {inn_candidates[0].pib}"
                    )
                else:
                    rec.inn_check_note = _append_note(
                        rec.inn_check_note, "ПІБ не знайдено у штатці (#Н/Д)"
                    )

        if matched_sr is not None and matched_sr.status:
            rec.shtatka_status = matched_sr.status

        # М'яка перевірка формату ІПН (стандартний РНОКПП = 10 цифр)
        fes_final = norm_inn(rec.inn_fes)
        if fes_final and not is_valid_rnokpp(fes_final):
            counts["nonstandard"] += 1
            rec.inn_check_note = _append_note(
                rec.inn_check_note,
                f"Нестандартний формат ІПН/коду ({fes_final} — не 10 цифр)",
            )
        elif d_raw and not is_valid_rnokpp(d_raw) and inn_compare_key(d_raw) != inn_compare_key(fes_final):
            counts["nonstandard"] += 1
            rec.inn_check_note = _append_note(
                rec.inn_check_note,
                f"Нестандартний формат ІНН стройової ({d_raw} — не 10 цифр)",
            )

        if not fes_final:
            counts["empty_fes"] += 1
        elif rec.inn_match_code in (1, 2, 3, 4):
            counts[rec.inn_match_code] += 1

    if not has_shtatka:
        log(
            "Етап 2 (ІНН): вкладка `штатка` відсутня/порожня — звірку зі штаткою пропущено "
            f"(порожній ФЕС={counts['empty_fes']}, розбіжностей D≠E={counts['mismatch']}, "
            f"нестандартних ІПН={counts['nonstandard']})"
        )
    else:
        log(
            "Етап 2 (ІНН): "
            f"код 1={counts[1]}, код 2={counts[2]}, код 3={counts[3]}, код 4={counts[4]}, "
            f"порожній ФЕС={counts['empty_fes']}, розбіжностей D≠E={counts['mismatch']}, "
            f"нестандартних ІПН={counts['nonstandard']}"
        )


def step_merge_duplicates(
    records: List[DvRecord],
    log: LogFn = _noop_log,
) -> Tuple[List[DvRecord], int]:
    """Етап 3 (Модуль 11): злиття дубльованих рядків одного в/с та виявлення колізій ІНН."""
    # Перевірка колізій: один і той самий НЕПОРОЖНІЙ ІНН для різних ПІБ
    inn_to_pibs: Dict[str, List[str]] = defaultdict(list)
    for rec in records:
        ik = inn_compare_key(rec.inn_fes)
        if not ik:
            continue
        p = norm_pib(rec.pib)
        if p and p not in inn_to_pibs[ik]:
            inn_to_pibs[ik].append(p)

    merged_list: List[DvRecord] = []
    key_to_record: Dict[Tuple[str, str], DvRecord] = {}
    merged_count = 0

    for rec in records:
        ik = inn_compare_key(rec.inn_fes)
        p = norm_pib(rec.pib)
        if not p:
            continue

        # Позначка колізій (різні ПІБ з однаковим непорожнім ІНН)
        if ik and len(inn_to_pibs[ik]) > 1:
            others = " та ".join(inn_to_pibs[ik])
            rec.duplicate_alert = f"{rec.inn_fes} відповідає різним ПІБ: {others}"

        # Ключ злиття: (ІНН_ФЕС, ПІБ). Якщо ІНН порожній (іноземець), не зливаємо з іншими порожніми ІНН!
        merge_key = (ik, p)
        if merge_key in key_to_record:
            target = key_to_record[merge_key]
            target.merged_from_rows.append(rec.row_index)
            merged_count += 1
            for cat in ALL_PERIOD_CATEGORIES:
                s1, e1 = target.raw_periods.get(cat, (None, None))
                s2, e2 = rec.raw_periods.get(cat, (None, None))
                target.raw_periods[cat] = (
                    merge_period_cell_values(s1, s2),
                    merge_period_cell_values(e1, e2),
                )
            target.note_10 = merge_period_cell_values(target.note_10, rec.note_10).replace("\n", " ")
            target.note_30 = merge_period_cell_values(target.note_30, rec.note_30).replace("\n", " ")
            target.note_50 = merge_period_cell_values(target.note_50, rec.note_50).replace("\n", " ")
            target.note_100 = merge_period_cell_values(target.note_100, rec.note_100).replace("\n", " ")
            target.note_100p = merge_period_cell_values(target.note_100p, rec.note_100p).replace("\n", " ")
            target.note_bz = merge_period_cell_values(target.note_bz, rec.note_bz).replace("\n", " ")
            target.note_instr = merge_period_cell_values(target.note_instr, rec.note_instr).replace("\n", " ")
            if rec.wound_date:
                target.wound_date = merge_period_cell_values(target.wound_date, rec.wound_date).replace("\n", " ")
            if rec.missing_date:
                target.missing_date = merge_period_cell_values(target.missing_date, rec.missing_date).replace("\n", " ")
            if rec.death_date:
                target.death_date = merge_period_cell_values(target.death_date, rec.death_date).replace("\n", " ")
            if rec.no_pay_info:
                target.no_pay_info = merge_period_cell_values(target.no_pay_info, rec.no_pay_info).replace("\n", " | ")
            if not target.unit and rec.unit:
                target.unit = rec.unit
            if not target.position and rec.position:
                target.position = rec.position
            for col_idx, val in rec.raw_extra_cols.items():
                if val is not None and str(val).strip():
                    prev = target.raw_extra_cols.get(col_idx)
                    target.raw_extra_cols[col_idx] = merge_period_cell_values(prev, val)
            if rec.duplicate_alert:
                target.duplicate_alert = _append_note(target.duplicate_alert, rec.duplicate_alert)
            if rec.inn_check_note:
                target.inn_check_note = _append_note(target.inn_check_note, rec.inn_check_note)
        else:
            key_to_record[merge_key] = rec
            merged_list.append(rec)

    collision_count = sum(1 for r in merged_list if r.duplicate_alert)
    log(
        f"Етап 3 (Злиття дублів): об'єднано {merged_count} дубльованих рядків, "
        f"унікальних записів: {len(merged_list)}, колізій ІНН (AH): {collision_count}"
    )
    return merged_list, merged_count


def step_build_calendar(
    records: List[DvRecord],
    control_month: int,
    control_year: int,
    deduplicate_identical: bool = True,
    log: LogFn = _noop_log,
) -> None:
    """Етап 4 (Модуль 3): розбивка періодів по днях місяця, виявлення дублів і перетинів."""
    last_day = calendar.monthrange(control_year, control_month)[1]
    dedup_removed = 0
    err_rows = 0
    totals = {c: 0 for c in ALL_PERIOD_CATEGORIES}

    tag_map = {
        "10K": "10K",
        "30K": "30K",
        "50K": "50K",
        "100K": "100K",
        "100KP": "100K_P",
        "100K_BZ": "100K_BZ",
        "30K_INSTR": "30K_I",
    }

    for rec in records:
        rec.periods = {c: [] for c in ALL_PERIOD_CATEGORIES}
        rec.parse_errors = []
        rec.calendar_days = {}
        rec.days_by_cat = {c: 0 for c in ALL_PERIOD_CATEGORIES}
        error_notes: List[str] = []

        for cat in ALL_PERIOD_CATEGORIES:
            s_val, e_val = rec.raw_periods.get(cat, (None, None))
            pairs, parse_errs = parse_period_cells(
                s_val, e_val, control_month, control_year, cat
            )
            rec.parse_errors.extend(parse_errs)
            error_notes.extend(parse_errs)

            if deduplicate_identical and len(pairs) > 1:
                seen: set[Tuple[date, date]] = set()
                unique_pairs: List[Tuple[date, date]] = []
                for p in pairs:
                    if p in seen:
                        dedup_removed += 1
                    else:
                        seen.add(p)
                        unique_pairs.append(p)
                pairs = unique_pairs

            pairs.sort(key=lambda x: (x[0], x[1]))
            for sd, ed in pairs:
                pp = PeriodPair(
                    category=cat,
                    start=sd,
                    end=ed,
                    raw_start=format_date(sd),
                    raw_end=format_date(ed),
                )
                rec.periods[cat].append(pp)

                # Підрахунок днів (обмежений календарним місяцем)
                d_from = max(1, sd.day) if (sd.year == control_year and sd.month == control_month) else (
                    1 if (sd.year, sd.month) < (control_year, control_month) else last_day + 1
                )
                d_to = min(last_day, ed.day) if (ed.year == control_year and ed.month == control_month) else (
                    last_day if (ed.year, ed.month) > (control_year, control_month) else 0
                )
                if d_from <= d_to:
                    days_in_month = d_to - d_from + 1
                    rec.days_by_cat[cat] += days_in_month
                    totals[cat] += days_in_month
                    tag = tag_map[cat]
                    for day_num in range(d_from, d_to + 1):
                        rec.calendar_days.setdefault(day_num, []).append(tag)

        # Виявлення дублів / перетинів у календарі
        conflict_days: List[str] = []
        conflict_types: set[str] = set()
        for day_num in sorted(rec.calendar_days):
            tags = rec.calendar_days[day_num]
            if len(tags) > 1:
                combo = "".join(tags)
                conflict_days.append(f"{day_num}({combo})")
                conflict_types.add(combo)

        if conflict_days:
            error_notes.append(
                "Перетин/дубль днів: " + ", ".join(conflict_days[:10])
                + (f" ... (всього {len(conflict_days)} дн.)" if len(conflict_days) > 10 else "")
            )

        # Контроль Додатку 10 ("не виплачувати") разом із нарахованими днями
        if rec.no_pay_info and rec.total_days > 0:
            error_notes.append(
                f"Є відмітка 'не виплачувати' (Дод. 10: {rec.no_pay_info}) разом із {rec.total_days} нарахованими дн."
            )

        if error_notes:
            rec.calendar_status = "помилка"
            rec.calendar_error_detail = "; ".join(error_notes)
            err_rows += 1
        else:
            rec.calendar_status = "OK"
            rec.calendar_error_detail = ""

    extra_msg = ""
    if any(totals[c] > 0 for c in ("100K_BZ", "30K_INSTR")):
        extra_msg = (
            f", 100K_BZ={totals['100K_BZ']} дн., "
            f"30K_INSTR={totals['30K_INSTR']} дн."
        )
    log(
        f"Етап 4 (Календар {control_month:02d}.{control_year}): "
        f"10K={totals['10K']} дн., 30K={totals['30K']} дн., 50K={totals['50K']} дн., "
        f"100K={totals['100K']} дн., 100KP={totals['100KP']} дн.{extra_msg}, "
        f"рядків з помилками: {err_rows}, видалено однакових дублів періодів: {dedup_removed}"
    )


_DEFAULT_PERIOD_SLOTS = {"30K": 17, "50K": 16, "100K": 16, "100KP": 2, "10K": 3}


def get_period_layout_bounds(records: List[DvRecord]) -> Dict[str, Tuple[int, int]]:
    """Повертає `(start_col, end_col)` для кожної категорії в аркуші `періоди`."""
    bounds: Dict[str, Tuple[int, int]] = {}
    cursor = 4
    for cat in GZ_CATEGORIES:
        needed = max((len(r.periods.get(cat, [])) for r in records), default=0)
        slots = max(_DEFAULT_PERIOD_SLOTS[cat], needed)
        end_col = cursor + slots * 2 - 1
        bounds[cat] = (cursor, end_col)
        cursor = end_col + 1
    return bounds


def step_compute_gz_ranges(
    records: List[DvRecord],
    log: LogFn = _noop_log,
) -> Tuple[Dict[str, str], Dict[str, str]]:
    """Етап 5 (Модуль 4 + 5): розрахунок меж парних колонок для аркуша `періоди` та ГЗ."""
    max_counts = {
        cat: max((len(r.periods.get(cat, [])) for r in records), default=0)
        for cat in GZ_CATEGORIES
    }

    # Зберігаємо сумісність із фіксованими межами D..AK, AL..BQ, BR..CW, CX..DA (+ 10K DB..DG)
    # Але якщо пар більше — автоматично розширюємо (щоб не було втрат даних!)
    layout_starts = get_period_layout_bounds(records)

    gz_ranges: Dict[str, str] = {}
    gz_semi: Dict[str, str] = {}
    for cat, (sc, ec) in layout_starts.items():
        gz_str, semi_str = _col_letter_pair_string(sc, ec)
        gz_ranges[cat] = gz_str
        gz_semi[cat] = semi_str

    log(
        f"Етап 5 (Діапазони періодів для ГЗ): макс. пар "
        f"10K={max_counts['10K']}, 30K={max_counts['30K']}, 50K={max_counts['50K']}, "
        f"100K={max_counts['100K']}, 100KP={max_counts['100KP']}"
    )
    return gz_ranges, gz_semi


def step_check_absences(
    records: List[DvRecord],
    absences_by_source: Dict[str, List[AbsenceRow]],
    source_configs: List[AbsenceSourceConfig],
    log: LogFn = _noop_log,
) -> Dict[str, List[AbsenceConflict]]:
    """Етап 6 (Модулі 2, 7, 9, 14, 15): звірка періодів ДВ із відрядженнями, відпустками, лікуванням."""
    conflicts_map: Dict[str, List[AbsenceConflict]] = {}
    today = date.today()

    for cfg in source_configs:
        rows = absences_by_source.get(cfg.key, [])
        conflicts_map[cfg.key] = []
        if not cfg.enabled or not rows:
            continue

        # Індексуємо відриви за нормалізованим ПІБ
        pib_index: Dict[str, List[AbsenceRow]] = defaultdict(list)
        for ar in rows:
            p = norm_pib(ar.pib)
            if p:
                pib_index[p].append(ar)

        found_err = 0
        found_ok = 0

        for rec in records:
            p = norm_pib(rec.pib)
            matches = pib_index.get(p)
            if not matches:
                continue

            err_parts: List[str] = []
            ok_parts: List[str] = []
            units_hit: List[str] = []
            ranks_hit: List[str] = []
            types_hit: List[str] = []
            positions_hit: List[str] = []
            places_hit: List[str] = []
            has_dov_note = "дов" in rec.all_notes.lower()
            is_prob_twin = rec.is_probable_twin

            cat_labels = {
                "10K": "10K",
                "30K": "30K",
                "50K": "50K",
                "100K": "100K",
                "100KP": "100K_поранення",
                "100K_BZ": "100K_БЗ/полон",
                "30K_INSTR": "30K_інструкторам",
            }
            for cat in ALL_PERIOD_CATEGORIES:
                cat_label = cat_labels.get(cat, cat)
                for pp in rec.periods.get(cat, []):
                    for ar in matches:
                        if ar.start is None:
                            continue
                        kl = ar.end or today
                        if not dates_overlap(pp.start, pp.end, ar.start, kl, strict_vba=True):
                            continue
                        if ar.end is None:
                            end_label = f"{format_date(kl)} (відкрито)"
                        elif ar.end_is_planned:
                            end_label = f"{format_date(ar.end)} (за планом)"
                        else:
                            end_label = format_date(ar.end)
                        src_label = cfg.title
                        if ar.absence_type:
                            t_low = ar.absence_type.lower()
                            if cfg.key == "vidpustky":
                                src_label = f"{cfg.title} ({ar.absence_type})"
                            elif cfg.key == "vidp_shorichna" and t_low != "щорічна":
                                src_label = f"Відпустка ({ar.absence_type})"
                            elif t_low != cfg.title.lower() and not (
                                (cfg.key == "vidp_shorichna" and t_low == "щорічна")
                                or (cfg.key == "vidp_simeyni" and "сімейн" in t_low)
                                or (cfg.key == "vidp_likuvannya" and "лікуван" in t_low)
                            ):
                                src_label = f"{cfg.title} ({ar.absence_type})"
                        msg = (
                            f"період {cat_label} з:{pp.raw_start} по:{pp.raw_end} "
                            f"перетинається з {src_label} з:{format_date(ar.start)} по:{end_label}"
                        )
                        if ar.unit and ar.unit not in units_hit:
                            units_hit.append(ar.unit)
                        if ar.rank and ar.rank not in ranks_hit:
                            ranks_hit.append(ar.rank)
                        if ar.absence_type and ar.absence_type not in types_hit:
                            types_hit.append(ar.absence_type)
                        if ar.position and ar.position not in positions_hit:
                            positions_hit.append(ar.position)
                        if ar.place and ar.place not in places_hit:
                            places_hit.append(ar.place)

                        allow_100kp = cfg.allow_on_100kp or (
                            cfg.key == "vidpustky" and "лікуван" in ar.absence_type.lower()
                        )
                        if (cat == "100KP" and allow_100kp) or (cat == "10K" and cfg.allow_on_10k):
                            ok_parts.append("OK! " + msg)
                            found_ok += 1
                        else:
                            if is_prob_twin and rec.is_duplicate_name == 0:
                                msg += " (!УВАГА! Тезка/двійник — перевірте підрозділ/посаду)"
                            err_parts.append(msg)
                            found_err += 1
                            if cfg.key == "vidryadzhennya" and has_dov_note:
                                ok_parts.append(f"Довідка у примітках: {rec.all_notes}")

            if err_parts or ok_parts:
                conflicts_map[cfg.key].append(
                    AbsenceConflict(
                        source_key=cfg.key,
                        source_title=cfg.title,
                        unit_or_flag=rec.unit_or_flag,
                        rank=rec.rank,
                        pib=rec.pib,
                        inn=rec.inn_fes or rec.inn_str,
                        is_twin=rec.is_duplicate_name,
                        absence_unit="; ".join(units_hit),
                        absence_rank="; ".join(ranks_hit),
                        error_text=" | ".join(err_parts),
                        maybe_ok_text=" | ".join(ok_parts),
                        absence_type="; ".join(types_hit),
                        absence_position="; ".join(positions_hit),
                        absence_place="; ".join(places_hit),
                        is_probable_twin=is_prob_twin,
                    )
                )

        allowed_parts: List[str] = []
        if cfg.allow_on_100kp:
            allowed_parts.append("100KP")
        elif cfg.key == "vidpustky":
            allowed_parts.append("100KP лікув.")
        if cfg.allow_on_10k:
            allowed_parts.append("10K")
        allowed_lbl = "/".join(allowed_parts) if allowed_parts else "100KP"
        log(
            f"Етап 6 ({cfg.title}): перевірено {len(rows)} записів, "
            f"конфліктів={found_err}, допустимо ({allowed_lbl})={found_ok}"
        )
    return conflicts_map


def step_check_fired(
    records: List[DvRecord],
    shtatka_rows: List[ShtatkaRow],
    control_month: int,
    control_year: int,
    log: LogFn = _noop_log,
) -> None:
    """Етап 7 (Модуль 6, виправлена версія): контроль звільнених у `штатка` (колонки E, L, M)."""
    # Словник ІНН -> (загальна к-ть днів, чи двійник, no_pay_info)
    # + резервний словник по ПІБ для випадків, коли ІНН у штатці порожній (іноземці / паспорти)
    inn_info: Dict[str, Tuple[int, int, str]] = {}
    pib_recs: Dict[str, List[DvRecord]] = defaultdict(list)
    for rec in records:
        p = norm_pib(rec.pib)
        if p:
            pib_recs[p].append(rec)
        ik = inn_compare_key(rec.inn_fes)
        if not ik:
            continue
        prev_days, prev_twin, prev_np = inn_info.get(ik, (0, 0, ""))
        np_val = prev_np or rec.no_pay_info
        inn_info[ik] = (prev_days + rec.total_days, max(prev_twin, rec.is_duplicate_name), np_val)

    last_day = calendar.monthrange(control_year, control_month)[1]
    month_end = date(control_year, control_month, last_day)

    # Множина ІНН зі штатки, які реально присутні у наказі ДВ (захист від хибного fallback по ПІБ на тезок!)
    shtatka_inns_present = {
        inn_compare_key(sr.inn) for sr in shtatka_rows if inn_compare_key(sr.inn)
    }

    in_order_count = 0
    critical_count = 0
    next_month_count = 0
    status_crit_count = 0
    status_any_count = 0

    for sr in shtatka_rows:
        sr.twin_alert = ""
        sr.order_status = ""
        sr.order_total_days = 0
        sr.order_no_pay = ""
        sr.fire_check_level = ""

        info: Optional[Tuple[int, int, str]] = None
        ik = inn_compare_key(sr.inn)
        if ik and ik in inn_info:
            info = inn_info[ik]
        elif not ik:
            p = norm_pib(sr.pib)
            cands = pib_recs.get(p)
            if not cands and p.endswith("1"):
                cands = pib_recs.get(p[:-1])
            if cands and len(cands) == 1:
                r0 = cands[0]
                r0_ik = inn_compare_key(r0.inn_fes)
                # Не прив'язуємо порожній ІНН штатки до в/с, чий ІНН вже прив'язаний до іншого рядка штатки (тезки!)
                if not r0_ik or r0_ik not in shtatka_inns_present:
                    info = (r0.total_days, r0.is_duplicate_name, r0.no_pay_info)

        if info is None:
            continue

        days, is_twin, np_val = info
        sr.order_total_days = days
        sr.order_no_pay = np_val
        if days == 0 and np_val:
            sr.order_status = "Дод. 10 (не виплачувати)"
        else:
            sr.order_status = f"є в наказі на 30К100К днів: {days}"
        in_order_count += 1
        if sr.status:
            status_any_count += 1
            if days > 0 and sr.status.upper() in ("СЗЧ", "АРШ"):
                status_crit_count += 1
        if is_twin > 0:
            sr.twin_alert = "!УВАГА!Двійник"
        if sr.fire_date is not None:
            if sr.fire_date <= month_end:
                sr.fire_check_level = "КРИТИЧНО"
                critical_count += 1
            else:
                sr.fire_check_level = "НОРМА (наст. місяць)"
                next_month_count += 1

    st_msg = ""
    if status_any_count:
        st_msg = f", зі статусом у штатці={status_any_count} (СЗЧ/АРШ з днями ДВ={status_crit_count})"
    log(
        f"Етап 7 (Контроль звільнених): знайдено в штатці={in_order_count}, "
        f"звільнені у/до {control_month:02d}.{control_year} (КРИТИЧНО)={critical_count}, "
        f"звільнені пізніше (НОРМА)={next_month_count}{st_msg}"
    )


def step_check_szch(
    records: List[DvRecord],
    szch_rows: List[SzchAlkoRow],
    only_deprive_1: bool = True,
    exclude_inactive: bool = True,
    log: LogFn = _noop_log,
) -> List[SzchAlkoRow]:
    """Етап 8 (Модуль 10): контроль СЗЧ / Алко / сувора догана (колонка H)."""
    # Індексуємо всіх у наказі з кількістю днів > 0 за нормалізованим ПІБ + рахуємо унікальні ІПН (ризик тезок)
    pib_days: Dict[str, int] = defaultdict(int)
    pib_cat_days: Dict[str, Dict[str, int]] = defaultdict(lambda: defaultdict(int))
    pib_inns: Dict[str, set[str]] = defaultdict(set)
    pib_has_twin_flag: Dict[str, bool] = defaultdict(bool)
    for rec in records:
        p = norm_pib(rec.pib)
        if not p:
            continue
        ik = inn_compare_key(rec.inn_fes or rec.inn_str)
        if ik:
            pib_inns[p].add(ik)
        if rec.is_duplicate_name > 0:
            pib_has_twin_flag[p] = True
        if rec.total_days > 0:
            pib_days[p] += rec.total_days
            for cat in ALL_PERIOD_CATEGORIES:
                cd = rec.days_by_cat.get(cat, 0)
                if cd > 0:
                    pib_cat_days[p][cat] += cd

    filtered: List[SzchAlkoRow] = []
    matched = 0
    twin_warnings = 0
    skipped_no_dep = 0
    skipped_inactive = 0

    for row in szch_rows:
        p = norm_pib(row.pib)
        if not p:
            continue
        if only_deprive_1:
            dep_str = clean_text(row.deprive_dv)
            if dep_str not in ("1", "1.0", "так", "Так", "True", "true"):
                skipped_no_dep += 1
                continue
        if exclude_inactive:
            inact_str = clean_text(row.inactive).lower()
            if inact_str and inact_str not in ("0", "false", "ні", "-"):
                skipped_inactive += 1
                continue

        days = pib_days.get(p, 0)
        row.order_total_days = days
        if days > 0:
            cat_map = pib_cat_days.get(p, {})
            breakdown = ", ".join(
                f"{cat}: {cat_map[cat]}"
                for cat in ALL_PERIOD_CATEGORIES
                if cat_map.get(cat, 0) > 0
            )
            row.order_days_breakdown = breakdown
            bd_sfx = f" ({breakdown})" if breakdown else ""
            n_inns = len(pib_inns.get(p, set()))
            if n_inns > 1 or pib_has_twin_flag.get(p, False):
                twin_warnings += 1
                row.result = (
                    f"є в наказі на премію :{days} днів{bd_sfx} "
                    f"(!УВАГА! Тезка/двійник: {max(n_inns, 2)} різних ІПН — перевірте вручну)"
                )
            else:
                row.result = f"є в наказі на премію :{days} днів{bd_sfx}"
            matched += 1
        else:
            row.order_days_breakdown = ""
            row.result = ""
        filtered.append(row)

    skip_parts: List[str] = []
    if skipped_no_dep:
        skip_parts.append(f"без позначки '1'={skipped_no_dep}")
    if skipped_inactive:
        skip_parts.append(f"не діє={skipped_inactive}")
    skip_msg = f" (пропущено: {', '.join(skip_parts)})" if skip_parts else ""
    warn_msg = f", попереджень про тезок/двійників={twin_warnings}" if twin_warnings else ""
    log(
        f"Етап 8 (СЗЧ/Алко/Догани): активних записів={len(filtered)}{skip_msg}, "
        f"потрапили в наказ на ДВ={matched}{warn_msg}"
    )
    return filtered


def run_full_pipeline(
    cfg: PipelineConfig,
    records: List[DvRecord],
    twins_list: List[List],
    shtatka_rows: List[ShtatkaRow],
    shtatka_headers: List,
    osnovne_rows: List[List],
    szch_rows: List[SzchAlkoRow],
    szch_headers: List,
    absences_by_source: Dict[str, List[AbsenceRow]],
    log: LogFn = _noop_log,
) -> ProcessingResult:
    """Виконує повний конвеєр зведення та перевірок."""
    res = ProcessingResult(
        config=cfg,
        initial_row_count=len(records),
        template_format=records[0].template_format if records else "legacy",
        shtatka_format=shtatka_rows[0].shtatka_format if shtatka_rows else "",
        twins_list=twins_list,
        shtatka_rows=shtatka_rows,
        shtatka_headers=shtatka_headers,
        szch_headers=szch_headers,
    )

    def _log(msg: str) -> None:
        res.logs.append(msg)
        log(msg)

    _log(
        f"=== Старт обробки «ОСНОВНА ДВ» за {cfg.control_month:02d}.{cfg.control_year} ==="
    )

    # 1. Підготовка
    records, removed, twin_pairs_cnt = step_prepare(records, twins_list, _log)
    res.empty_rows_removed = removed
    res.probable_twin_pairs_count = twin_pairs_cnt

    # 2. Підстановка та перевірка ІНН
    step_match_inn(records, shtatka_rows, osnovne_rows, _log)

    # 3. Злиття дублів
    records, merged_cnt = step_merge_duplicates(records, _log)
    res.merged_rows_count = merged_cnt
    res.records = records

    # 4. Заповнення календаря та перевірка перетинів/дублів
    step_build_calendar(
        records,
        cfg.control_month,
        cfg.control_year,
        deduplicate_identical=cfg.deduplicate_identical_periods,
        log=_log,
    )

    # 5. Адресні діапазони для `періоди` та ГЗ
    res.gz_ranges, res.gz_ranges_semicolon = step_compute_gz_ranges(records, _log)

    # 6. Звірка з відривами
    res.absence_conflicts = step_check_absences(
        records, absences_by_source, cfg.absence_sources, _log
    )

    # 7. Контроль звільнених
    step_check_fired(
        records, shtatka_rows, cfg.control_month, cfg.control_year, _log
    )

    # 8. Контроль СЗЧ / Алко / Догани
    res.szch_rows = step_check_szch(
        records,
        szch_rows,
        only_deprive_1=cfg.filter_szch_only_deprive_1,
        exclude_inactive=cfg.filter_szch_exclude_inactive,
        log=_log,
    )

    _log("=== Обробку успішно завершено! ===")
    return res
