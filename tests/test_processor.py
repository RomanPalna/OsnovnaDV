"""Автотести для рушія обробки «ОСНОВНА ДВ»."""

from __future__ import annotations

import json
import os
import tempfile
import unittest
from datetime import date

import openpyxl

from dv_app.config import load_config, save_config
from dv_app.date_utils import (
    detect_period_from_filename,
    is_valid_rnokpp,
    norm_inn,
    norm_pib,
    parse_period_cells,
    parse_single_date,
)
from dv_app.excel_io import (
    detect_absence_columns,
    export_errors_report,
    export_full_workbook,
    export_gz_import_file,
    load_absence_file,
    load_main_workbook,
    load_shtatka_file,
    load_szch_file,
)
from dv_app.models import (
    AbsenceRow,
    AbsenceSourceConfig,
    DvRecord,
    PipelineConfig,
    ShtatkaRow,
    SzchAlkoRow,
    default_absence_configs,
)
from dv_app.processor import run_full_pipeline


class TestDateUtils(unittest.TestCase):
    def test_multiline_and_space_dates(self):
        pairs, errs = parse_period_cells(
            "01.07.2025\n05.07.2025 15.07.2025",
            "03.07.2025 12.07.2025\n24.07.2025",
            control_month=7,
            control_year=2025,
            category="30K",
        )
        self.assertEqual(errs, [])
        self.assertEqual(
            pairs,
            [
                (date(2025, 7, 1), date(2025, 7, 3)),
                (date(2025, 7, 5), date(2025, 7, 12)),
                (date(2025, 7, 15), date(2025, 7, 24)),
            ],
        )

    def test_glued_dates_without_separator(self):
        pairs, errs = parse_period_cells(
            "01.07.202520.07.2025",
            "16.07.202520.07.2025",
            control_month=7,
            control_year=2025,
            category="30K",
        )
        self.assertEqual(errs, [])
        self.assertEqual(
            pairs,
            [
                (date(2025, 7, 1), date(2025, 7, 16)),
                (date(2025, 7, 20), date(2025, 7, 20)),
            ],
        )

    def test_invalid_range_and_wrong_month(self):
        pairs, errs = parse_period_cells(
            "10.07.2025", "05.07.2025", control_month=7, control_year=2025, category="100K"
        )
        self.assertEqual(pairs, [])
        self.assertTrue(any("пізніше кінця" in e for e in errs))

        _, errs2 = parse_period_cells(
            "28.06.2025", "05.07.2025", control_month=7, control_year=2025, category="30K"
        )
        self.assertTrue(any("не належить" in e for e in errs2))

    def test_parse_single_date(self):
        self.assertEqual(parse_single_date("07.08.2025"), date(2025, 8, 7))
        self.assertIsNone(parse_single_date(""))

    def test_inn_helpers_and_filename_period(self):
        self.assertEqual(norm_inn("\t1000000001 "), "1000000001")
        self.assertTrue(is_valid_rnokpp("1000000001"))
        self.assertFalse(is_valid_rnokpp("X000001"))
        self.assertFalse(is_valid_rnokpp(""))
        self.assertEqual(
            detect_period_from_filename("C:/data/ДВ_зведений_шаблон_2026_10.xlsx"),
            (10, 2026),
        )
        self.assertEqual(
            detect_period_from_filename("report_07.2025.xlsm"),
            (7, 2025),
        )
        self.assertIsNone(detect_period_from_filename("no_date_here.xlsx"))

    def test_norm_pib_underscore(self):
        self.assertEqual(
            norm_pib("ПЕРЕС_ГАРСІЯ Карлос Антоніо"),
            norm_pib("ПЕРЕС ГАРСІЯ Карлос Антоніо"),
        )


class TestPipeline(unittest.TestCase):
    def _build_sample_inputs(self):
        records = [
            DvRecord(
                row_index=5,
                unit_or_flag=0,
                rank="солдат",
                pib="Іваненко Петро Олексійович",
                inn_str="1234567890",
                raw_periods={"30K": ("01.07.2025", "10.07.2025"), "50K": (None, None), "100K": (None, None), "100KP": (None, None)},
            ),
            # Дубль Іваненка для злиття
            DvRecord(
                row_index=6,
                unit_or_flag=0,
                rank="солдат",
                pib="Іваненко Петро Олексійович",
                inn_str="1234567890",
                raw_periods={"30K": ("01.07.2025", "10.07.2025"), "50K": (None, None), "100K": ("11.07.2025", "20.07.2025"), "100KP": (None, None)},
            ),
            # Іноземець 1 (порожній ІНН)
            DvRecord(
                row_index=7,
                unit_or_flag=0,
                rank="солдат",
                pib="СІЛВА ФЕРРЕЙРА Лукас",
                inn_str="",
                raw_periods={"30K": ("01.07.2025", "05.07.2025"), "50K": (None, None), "100K": (None, None), "100KP": (None, None)},
            ),
            # Іноземець 2 (порожній ІНН — НЕ має давати колізію з Іноземцем 1!)
            DvRecord(
                row_index=8,
                unit_or_flag=0,
                rank="солдат",
                pib="ГОМЕС РОДРІГЕС Даніель Матео",
                inn_str="",
                raw_periods={"30K": ("01.07.2025", "05.07.2025"), "50K": (None, None), "100K": (None, None), "100KP": (None, None)},
            ),
            # Поранений з перетином у лікуванні (має бути OK!)
            DvRecord(
                row_index=9,
                unit_or_flag=0,
                rank="сержант",
                pib="Коваленко Ігор Степанович",
                inn_str="9999999999",
                raw_periods={"30K": (None, None), "50K": (None, None), "100K": (None, None), "100KP": ("01.07.2025", "15.07.2025")},
            ),
            # Звільнений у липні (КРИТИЧНО)
            DvRecord(
                row_index=10,
                unit_or_flag=0,
                rank="солдат",
                pib="Петренко Олег Іванович",
                inn_str="5555555555",
                raw_periods={"30K": ("01.07.2025", "20.07.2025"), "50K": (None, None), "100K": (None, None), "100KP": (None, None)},
            ),
        ]
        shtatka = [
            ShtatkaRow(row_index=2, raw_values=[], pib="Іваненко Петро Олексійович", inn="1234567890"),
            ShtatkaRow(row_index=3, raw_values=[], pib="Коваленко Ігор Степанович", inn="9999999999"),
            ShtatkaRow(
                row_index=4,
                raw_values=[],
                pib="Петренко Олег Іванович",
                inn="5555555555",
                fire_date=date(2025, 7, 25),
                fire_date_raw="25.07.2025",
                fire_reason="Звільнений",
            ),
        ]
        szch = [
            SzchAlkoRow(row_index=2, raw_values=[], pib="Іваненко Петро Олексійович", deprive_dv=1, inactive=""),
            SzchAlkoRow(row_index=3, raw_values=[], pib="Коваленко Ігор Степанович", deprive_dv=1, inactive="Не діє"),
        ]
        absences = {
            "likuvannya": [
                AbsenceRow(
                    source_key="likuvannya",
                    source_title="Лікування",
                    unit="1 мб",
                    rank="сержант",
                    pib="Коваленко Ігор Степанович",
                    start=date(2025, 7, 3),
                    end=date(2025, 7, 12),
                    start_raw="03.07.2025",
                    end_raw="12.07.2025",
                ),
                AbsenceRow(
                    source_key="likuvannya",
                    source_title="Лікування",
                    unit="2 мб",
                    rank="солдат",
                    pib="Іваненко Петро Олексійович",
                    start=date(2025, 7, 2),
                    end=date(2025, 7, 8),
                    start_raw="02.07.2025",
                    end_raw="08.07.2025",
                ),
            ]
        }
        return records, shtatka, szch, absences

    def test_full_pipeline_and_exports(self):
        cfg = PipelineConfig(
            control_month=7,
            control_year=2025,
            absence_sources=default_absence_configs(),
        )
        records, shtatka, szch, absences = self._build_sample_inputs()
        res = run_full_pipeline(cfg, records, [], shtatka, [], [], szch, [], absences)

        # Після злиття дублів: 6 - 1 = 5 унікальних записів
        self.assertEqual(len(res.records), 5)
        self.assertEqual(res.merged_rows_count, 1)

        # Іноземці НЕ мають хибної колізії ІНН
        for r in res.records:
            self.assertEqual(r.duplicate_alert, "")

        # Іваненко: 10 дн 30K + 10 дн 100K (дубль 01.07-10.07 автоматично дедупліковано!)
        ivan = next(r for r in res.records if "Іваненко" in r.pib)
        self.assertEqual(ivan.days_by_cat["30K"], 10)
        self.assertEqual(ivan.days_by_cat["100K"], 10)
        self.assertEqual(ivan.calendar_status, "OK")

        # Звільнений у липні знайдений як КРИТИЧНО
        self.assertEqual(len(res.fired_critical_rows), 1)
        self.assertIn("Петренко", res.fired_critical_rows[0].pib)

        # СЗЧ: Іваненко знайдений, а Коваленко відфільтрований як «Не діє»
        self.assertEqual(len(res.szch_rows), 1)
        self.assertEqual(len(res.szch_matched_rows), 1)
        self.assertIn("Іваненко", res.szch_matched_rows[0].pib)

        # Відриви: Іваненко — помилка, Коваленко (100KP) — OK!
        lik_conflicts = res.absence_conflicts["likuvannya"]
        ivan_cf = next(c for c in lik_conflicts if "Іваненко" in c.pib)
        kov_cf = next(c for c in lik_conflicts if "Коваленко" in c.pib)
        self.assertTrue(bool(ivan_cf.error_text))
        self.assertFalse(bool(kov_cf.error_text))
        self.assertTrue(kov_cf.maybe_ok_text.startswith("OK!"))

        # Перевірка експорту всіх 3 файлів
        with tempfile.TemporaryDirectory() as tmp:
            p_gz = export_gz_import_file(res, os.path.join(tmp, "gz.xlsx"))
            p_full = export_full_workbook(res, os.path.join(tmp, "full.xlsx"))
            p_err = export_errors_report(res, os.path.join(tmp, "err.xlsx"))
            for p in (p_gz, p_full, p_err):
                self.assertTrue(os.path.exists(p))
            wb_gz = openpyxl.load_workbook(p_gz)
            self.assertEqual(wb_gz.sheetnames, ["періоди"])
            self.assertEqual(wb_gz["періоди"].cell(5, 1).value, "Іваненко Петро Олексійович")
            wb_gz.close()

    def test_no_shtatka_no_nd_spam_and_nonstandard_inn_and_twins(self):
        records = [
            DvRecord(
                row_index=4,
                rank="солдат",
                pib="Тест Звичайний Іванович",
                inn_str="1234567890",
                inn_fes="1234567890",
                template_format="template_2026",
                raw_periods={"10K": ("01.10.2026", "05.10.2026"), "30K": ("06.10.2026", "10.10.2026")},
            ),
            DvRecord(
                row_index=5,
                rank="солдат",
                pib="Тест Нестандартний Петрович",
                inn_str="X000001",
                inn_fes="X000001",
                template_format="template_2026",
                raw_periods={"100K_BZ": ("01.10.2026", "10.10.2026")},
            ),
            DvRecord(
                row_index=6,
                rank="солдат",
                pib="Сидоренко Олег Сергійович",
                inn_str="1111111111",
                inn_fes="1111111111",
                template_format="template_2026",
                raw_periods={"30K_INSTR": ("01.10.2026", "04.10.2026")},
            ),
            DvRecord(
                row_index=7,
                rank="сержант",
                pib="Сидоренко Олег Сергійович",
                inn_str="2222222222",
                inn_fes="2222222222",
                template_format="template_2026",
                raw_periods={"30K": ("01.10.2026", "03.10.2026")},
            ),
            DvRecord(
                row_index=8,
                rank="солдат",
                pib="Конфлікт Порушник Андрійович",
                inn_str="3333333333",
                inn_fes="3333333333",
                template_format="template_2026",
                raw_periods={"30K": ("01.10.2026", "05.10.2026")},
                no_pay_info="дата: 03.10.2026 | СЗЧ",
            ),
        ]
        szch = [
            SzchAlkoRow(row_index=2, raw_values=[], pib="Сидоренко Олег Сергійович", deprive_dv=1, inactive=""),
        ]
        cfg = PipelineConfig(control_month=10, control_year=2026, absence_sources=[])
        res = run_full_pipeline(cfg, records, [], [], [], [], szch, [], {})

        # Без штатки НЕ має бути "#Н/Д"
        for r in res.records:
            self.assertNotIn("#Н/Д", r.inn_check_note)

        # Нормальний запис без помилок і без зауважень ІНН
        normal = next(r for r in res.records if "Звичайний" in r.pib)
        self.assertEqual(normal.inn_check_note, "")
        self.assertEqual(normal.days_by_cat["10K"], 5)
        self.assertEqual(normal.days_by_cat["30K"], 5)
        self.assertEqual(normal.gz_total_days, 10)
        self.assertEqual(normal.total_days, 10)

        # Нестандартний ІПН м'яко позначений
        nonstd = next(r for r in res.records if "Нестандартний" in r.pib)
        self.assertIn("Нестандартний формат ІПН", nonstd.inn_check_note)
        self.assertEqual(nonstd.days_by_cat["100K_BZ"], 10)
        self.assertEqual(nonstd.calendar_status, "OK")

        # Без штатки `inn_issue_records` НЕ містить звичайні записи (лише нестандартний ІПН + пара двійників)
        self.assertEqual(len(res.inn_issue_records), 3)

        # Ймовірні двійники знайдені і попереджені у СЗЧ
        self.assertEqual(res.probable_twin_pairs_count, 1)
        self.assertEqual(len(res.szch_matched_rows), 1)
        self.assertIn("Тезка/двійник", res.szch_matched_rows[0].result)

        # NO_PAY + оплачені дні фіксуються як помилка календаря
        conf = next(r for r in res.records if "Конфлікт" in r.pib)
        self.assertEqual(conf.calendar_status, "помилка")
        self.assertIn("не виплачувати", conf.calendar_error_detail)

    def test_load_template_2026_autodetect(self):
        with tempfile.TemporaryDirectory() as tmp:
            path = os.path.join(tmp, "custom_dv_2026_10.xlsx")
            wb = openpyxl.Workbook()
            ws = wb.active
            ws.title = "Довільна назва"
            ws.cell(1, 1, "Ознака")
            ws.cell(1, 2, "Підрозділ")
            ws.cell(1, 3, "Посада")
            ws.cell(1, 4, "Військове звання")
            ws.cell(1, 5, "Прізвище Ім'я По-батькові")
            ws.cell(1, 6, "ОБОВ'ЯЗКОВО\nІПН")
            ws.cell(1, 7, "Додаток 1 \n10 000 грн.")
            ws.cell(3, 7, "з")
            ws.cell(3, 8, "по")
            ws.cell(3, 11, "з")
            ws.cell(3, 12, "по")
            ws.cell(4, 1, "Управління")
            ws.cell(4, 2, "1 бат")
            ws.cell(4, 3, "стрілець")
            ws.cell(4, 4, "солдат")
            ws.cell(4, 5, "Ткаченко Владислав Васильович")
            ws.cell(4, 6, "\t1000000001")
            ws.cell(4, 7, "01.10.2026")
            ws.cell(4, 8, "05.10.2026")
            ws.cell(4, 11, "06.10.2026")
            ws.cell(4, 12, "10.10.2026")
            ws.cell(4, 40, "11.10.2026")
            ws.cell(4, 41, "12.10.2026")
            ws.cell(4, 44, "15.10.2026")
            ws.cell(4, 45, "СЗЧ")
            wb.save(path)
            wb.close()

            records, twins, shtatka, _, _, szch, _, detected = load_main_workbook(path)
            self.assertEqual(detected, (10, 2026))
            self.assertEqual(len(records), 1)
            rec = records[0]
            self.assertEqual(rec.template_format, "template_2026")
            self.assertEqual(rec.pib, "Ткаченко Владислав Васильович")
            self.assertEqual(rec.inn_fes, "1000000001")
            self.assertEqual(rec.unit, "1 бат")
            self.assertEqual(rec.position, "стрілець")
            self.assertEqual(rec.raw_periods["10K"], ("01.10.2026", "05.10.2026"))
            self.assertEqual(rec.raw_periods["30K"], ("06.10.2026", "10.10.2026"))
            self.assertEqual(rec.raw_periods["30K_INSTR"], ("11.10.2026", "12.10.2026"))
            self.assertIn("СЗЧ", rec.no_pay_info)
            self.assertEqual(twins, [])
            self.assertEqual(shtatka, [])
            self.assertEqual(szch, [])

    def test_load_shtatka_gz_2026_and_legacy_formats(self):
        with tempfile.TemporaryDirectory() as tmp:
            # --- Новий формат (11.11 штатка.xlsx) ---
            p_new = os.path.join(tmp, "11.11 штатка.xlsx")
            wb = openpyxl.Workbook()
            ws = wb.active
            ws.title = "Sheet1"
            headers = [
                "Фізична особа", "Дата призначення", "Дата звільнення", "Підрозділ",
                "Інд. Код", "Посада", "№ п/п", "ТР", "ВОС", "Військове звання",
                "Паспорт серія", "Паспорт №", "Вислуга", "% Премії", "ПО", "Моб",
                "Причина звільнення", "Банк", "Рахунок", "ГДО", "МД", "1 Контракт",
                "Статус", "ДЗВП", "% таємності", "Примітка", "STPD1", "STPD2",
            ]
            for c, h in enumerate(headers, 1):
                ws.cell(1, c, h)
            # Звичайний рядок зі статусом СЗЧ і STPD1/STPD2 (Z порожнє — перевіряємо fallback)
            ws.cell(2, 1, "Іваненко Петро Олексійович")
            ws.cell(2, 2, date(2024, 1, 10))
            ws.cell(2, 4, "UNIT002")
            ws.cell(2, 5, 1234567890)
            ws.cell(2, 6, "Стрілець")
            ws.cell(2, 7, 15)
            ws.cell(2, 10, "солдат")
            ws.cell(2, 23, "СЗЧ")
            ws.cell(2, 27, "ВЧ Новий")
            ws.cell(2, 28, "1 батальйон")
            # Звільнений з фіктивним ІНН = 0 (має очиститись у "")
            ws.cell(3, 1, "Петренко Ігор Васильович")
            ws.cell(3, 2, date(2023, 5, 1))
            ws.cell(3, 3, date(2026, 10, 20))
            ws.cell(3, 4, "UNIT003")
            ws.cell(3, 5, 0)
            ws.cell(3, 11, "АА")
            ws.cell(3, 12, "100001")
            ws.cell(3, 17, "ЗВІЛЬНЕНИЙ")
            ws.cell(3, 26, "ВЧ Стара\\штаб")
            # Тезка з суфіксом "1"
            ws.cell(4, 1, "МАРЧЕНКО Юрій Михайлович1")
            ws.cell(4, 2, date(2024, 2, 1))
            ws.cell(4, 5, 2000000002)
            ws.cell(4, 10, "сержант")
            ws.cell(4, 23, "ВЩ")
            wb.save(p_new)
            wb.close()

            rows_new, _ = load_shtatka_file(p_new)
            self.assertEqual(len(rows_new), 3)
            self.assertEqual(rows_new[0].shtatka_format, "gz_2026")
            self.assertEqual(rows_new[0].pib, "Іваненко Петро Олексійович")
            self.assertEqual(rows_new[0].tab_no, 15)
            self.assertEqual(rows_new[0].unit_code, "UNIT002")
            self.assertEqual(rows_new[0].inn, "1234567890")
            self.assertEqual(rows_new[0].rank, "солдат")
            self.assertEqual(rows_new[0].status, "СЗЧ")
            self.assertEqual(rows_new[0].department, "ВЧ Новий\\1 батальйон")

            self.assertEqual(rows_new[1].inn, "")
            self.assertEqual(rows_new[1].passport_series, "АА")
            self.assertEqual(rows_new[1].passport_no, "100001")
            self.assertEqual(rows_new[1].fire_date, date(2026, 10, 20))
            self.assertEqual(rows_new[1].fire_reason, "ЗВІЛЬНЕНИЙ")
            self.assertEqual(rows_new[1].department, "ВЧ Стара\\штаб")

            # --- Запуск конвеєра з новою штаткою ---
            dv_recs = [
                DvRecord(
                    row_index=4,
                    pib="Іваненко Петро Олексійович",
                    inn_str="1234567890",
                    inn_fes="1234567890",
                    raw_periods={"30K": ("01.10.2026", "10.10.2026")},
                ),
                DvRecord(
                    row_index=5,
                    pib="Петренко Ігор Васильович",
                    inn_str="X001234",
                    inn_fes="X001234",
                    raw_periods={"30K": ("01.10.2026", "05.10.2026")},
                ),
                DvRecord(
                    row_index=6,
                    pib="МАРЧЕНКО Юрій Михайлович",
                    inn_str="2000000002",
                    inn_fes="2000000002",
                    raw_periods={"30K": ("01.10.2026", "31.10.2026")},
                ),
            ]
            cfg = PipelineConfig(control_month=10, control_year=2026, absence_sources=[])
            res = run_full_pipeline(cfg, dv_recs, [], rows_new, [], [], [], [], {})
            self.assertEqual(res.shtatka_format, "gz_2026")

            # Тезка з суфіксом "1" і тим самим ІНН -> код 1 (точний збіг)
            ol = next(r for r in res.records if "МАРЧЕНКО" in r.pib)
            self.assertEqual(ol.inn_match_code, 1)
            self.assertEqual(ol.shtatka_status, "ВЩ")

            # СЗЧ із нарахованими днями потрапляє у shtatka_critical_status_rows
            self.assertEqual(len(res.shtatka_critical_status_rows), 1)
            self.assertIn("Іваненко", res.shtatka_critical_status_rows[0].pib)

            # Звільнений без ІНН у штатці знайдений через безпечний fallback по ПІБ
            self.assertEqual(len(res.fired_critical_rows), 1)
            self.assertIn("Петренко", res.fired_critical_rows[0].pib)

            # Перевірка експорту із новими колонками
            p_full = export_full_workbook(res, os.path.join(tmp, "full.xlsx"))
            wb_out = openpyxl.load_workbook(p_full)
            self.assertEqual(wb_out["штатка"].cell(1, 14).value, "Статус (штатка)")
            self.assertEqual(wb_out["штатка"].cell(2, 14).value, "СЗЧ")
            self.assertEqual(wb_out["Аркуш1"].cell(1, 28).value, "Статус (штатка)")
            wb_out.close()

            # --- Класичний формат (.xlsm `штатка`) ---
            p_leg = os.path.join(tmp, "legacy_shtatka.xlsx")
            wb_l = openpyxl.Workbook()
            ws_l = wb_l.active
            ws_l.title = "штатка"
            leg_headers = [
                "Таб №", "Фізична особа", "Дата призначення", "Дата звільнення",
                "Інд. Код", "Посада", "ТР", "ВОС", "Військове звання",
                "Паспорт серія", "Паспорт №", "", "% Премії", "ПО", "Моб",
                "Причина звільнення", "Банк", "Рахунок", "STPDD",
            ]
            for c, h in enumerate(leg_headers, 1):
                ws_l.cell(1, c, h)
            ws_l.cell(3, 1, 7)
            ws_l.cell(3, 2, "Коваль Іван Іванович")
            ws_l.cell(3, 4, "30.08.2023")
            ws_l.cell(3, 5, "3000000003")
            ws_l.cell(3, 9, "майор")
            ws_l.cell(3, 16, "Звільнений")
            ws_l.cell(3, 19, "ВЧ Стара\\управління")
            wb_l.save(p_leg)
            wb_l.close()

            rows_leg, _ = load_shtatka_file(p_leg)
            self.assertEqual(len(rows_leg), 1)
            self.assertEqual(rows_leg[0].shtatka_format, "legacy")
            self.assertEqual(rows_leg[0].tab_no, 7)
            self.assertEqual(rows_leg[0].pib, "Коваль Іван Іванович")
            self.assertEqual(rows_leg[0].fire_date, date(2023, 8, 30))
            self.assertEqual(rows_leg[0].inn, "3000000003")
            self.assertEqual(rows_leg[0].status, "")

    def test_fired_empty_inn_fallback_skips_already_matched_twin(self):
        # Синтетичний кейс: звільнений тезка з порожнім ІНН
        # НЕ повинен чіплятись до активного тезки, чий ІНН уже є у штатці.
        sh = [
            ShtatkaRow(
                row_index=2,
                raw_values=[],
                pib="Кравченко Юрій Григорович",
                inn="",
                fire_date=date(2026, 9, 3),
                fire_date_raw="03.09.2026",
                fire_reason="ПЕРЕВЕДЕНИЙ",
                shtatka_format="gz_2026",
            ),
            ShtatkaRow(
                row_index=3,
                raw_values=[],
                pib="КРАВЧЕНКО Юрій Григорович1",
                inn="4000000004",
                fire_date=None,
                shtatka_format="gz_2026",
            ),
        ]
        dv = [
            DvRecord(
                row_index=4,
                pib="КРАВЧЕНКО Юрій Григорович",
                inn_str="4000000004",
                inn_fes="4000000004",
                raw_periods={"30K": ("01.10.2026", "31.10.2026")},
            ),
        ]
        cfg = PipelineConfig(control_month=10, control_year=2026, absence_sources=[])
        res = run_full_pipeline(cfg, dv, [], sh, [], [], [], [], {})
        self.assertEqual(res.fired_critical_rows, [])
        self.assertEqual(res.records[0].inn_match_code, 1)

    def test_load_szch_reprimand_file_dates_and_export(self):
        with tempfile.TemporaryDirectory() as tmp:
            p_sz = os.path.join(tmp, "догана за жовтень.xlsx")
            wb = openpyxl.Workbook()
            ws = wb.active
            ws.title = "Sheet1"
            ws.append([
                "Працівник", "Посада", "Лишити додаткової винагороди",
                "Наказ №", "від", "Тип догани", "Не діє",
            ])
            ws.append([
                "ЛОПЕС_ТОРРЕС Хорхе Луїс", "Розпорядження", 1,
                "101;202", date(2026, 10, 31), "сувора догана алко", None,
            ])
            ws.append([
                "ГРИЦЕНКО Валентин Вячеславович", "Номер обслуги", 1,
                None, None, "згідно ГА", None,
            ])
            ws.append([
                "САВЧЕНКО Алла Григорівна", "Кухар", 1,
                None, None, "відсутній ГА (доїхав)", 1,
            ])
            ws.append([
                "Лисенко Олексій Миколайович", "Заряджаючий", None,
                105, date(2026, 10, 2), "сувора догана", None,
            ])
            wb.save(p_sz)
            wb.close()

            rows, _ = load_szch_file(p_sz)
            self.assertEqual(len(rows), 4)
            self.assertEqual(rows[0].order_no, "101;202")
            self.assertEqual(rows[0].order_date, "31.10.2026")
            self.assertEqual(rows[1].order_no, "")
            self.assertEqual(rows[1].order_date, "")
            self.assertEqual(rows[3].order_no, "105")
            self.assertEqual(rows[3].order_date, "02.10.2026")

            dv = [
                DvRecord(
                    row_index=4,
                    pib="ЛОПЕС ТОРРЕС Хорхе Луїс",
                    inn_str="X000111",
                    inn_fes="X000111",
                    raw_periods={"30K": ("01.10.2026", "05.10.2026"), "10K": ("06.10.2026", "08.10.2026")},
                ),
                DvRecord(
                    row_index=5,
                    pib="ГРИЦЕНКО Валентин Вячеславович",
                    inn_str="1234567890",
                    inn_fes="1234567890",
                    raw_periods={"10K": ("10.10.2026", "31.10.2026")},
                ),
                DvRecord(
                    row_index=6,
                    pib="САВЧЕНКО Алла Григорівна",
                    inn_str="2345678901",
                    inn_fes="2345678901",
                    raw_periods={"10K": ("01.10.2026", "06.10.2026")},
                ),
            ]
            cfg = PipelineConfig(control_month=10, control_year=2026, absence_sources=[])
            res = run_full_pipeline(cfg, dv, [], [], [], [], rows, [], {})
            self.assertEqual(len(res.szch_rows), 2)
            self.assertEqual(len(res.szch_matched_rows), 2)
            ponce = res.szch_matched_rows[0]
            self.assertEqual(ponce.order_total_days, 8)
            self.assertIn("30K: 5", ponce.result)
            self.assertIn("10K: 3", ponce.result)

            p_err = export_errors_report(res, os.path.join(tmp, "err.xlsx"))
            wb_err = openpyxl.load_workbook(p_err)
            ws_err = wb_err["Звіт_помилок_ГКтА"]
            sz_descs = []
            for r in range(2, ws_err.max_row + 1):
                if ws_err.cell(r, 1).value == "СЗЧ / Алко / Догана":
                    sz_descs.append((ws_err.cell(r, 5).value, ws_err.cell(r, 6).value))
            wb_err.close()
            self.assertEqual(len(sz_descs), 2)
            self.assertIn("наказ №101;202 від 31.10.2026", sz_descs[0][0])
            self.assertEqual(sz_descs[0][1], 8)
            self.assertNotIn("None", sz_descs[1][0])
            self.assertEqual(sz_descs[1][1], 22)

    def test_load_general_treatment_file_both_layouts_and_types(self):
        with tempfile.TemporaryDirectory() as tmp:
            p_med = os.path.join(tmp, "ЛІКУВАННЯ.xlsx")
            wb = openpyxl.Workbook()
            ws1 = wb.active
            ws1.title = "fmMedicalTreatment"
            ws1.append([
                "ID", "Особа", "Поточний підрозділ", "Посада", "Тип відправлення",
                "Дата початку", "Дата закінчення", "Місце лікування",
                *[""] * 19,
                "Звання на дату початку",
            ])
            ws1.append([
                1, "Коваленко Ігор Степанович", "1 МБ", "Стрілець", "Лікування",
                date(2026, 10, 2), date(2026, 10, 12), "ВМКЦ",
                *[""] * 19,
                "сержант",
            ])
            ws1.append([
                2, "Бондар Петро Васильович", "2 МБ", "Водій", "Проходження ВЛК",
                date(2026, 10, 5), date(2026, 10, 15), "Госпіталь",
                *[""] * 19,
                "солдат",
            ])
            ws1.append([
                3, "Іванов Олег Олегович", "3 МБ", "Оператор", "Консультація",
                date(2026, 10, 10), date(2026, 10, 14), "А0358",
                *[""] * 19,
                "солдат",
            ])
            ws1.append([
                4, "Сидоров Іван Іванович", "РЗ", "Снайпер", "МСЕК",
                date(2026, 10, 20), None, "ОблМСЕК",
                *[""] * 19,
                "старший солдат",
            ])
            # Другий аркуш — перебудований `Лікування` (Особа=C, Звання=B, Дата закінчення=Q)
            ws2 = wb.create_sheet("Лікування")
            ws2.append([
                "Поточний підрозділ", "Звання на дату початку", "Особа", "Посада",
                "Тип відправлення", "Дата початку", "", "Місце лікування",
                *[""] * 8,
                "Дата закінчення",
            ])
            ws2.append([
                "2 МБ", "солдат", "Бондар Петро Васильович", "Водій",
                "Проходження ВЛК", date(2026, 10, 5), None, "Госпіталь",
                *[""] * 8,
                date(2026, 10, 15),
            ])
            wb.save(p_med)
            wb.close()

            cfg_src = next(c for c in default_absence_configs() if c.key == "likuvannya")
            cfg_src.file_path = p_med
            rows_fm = load_absence_file(cfg_src)
            self.assertEqual(len(rows_fm), 4)
            self.assertEqual(
                {r.absence_type for r in rows_fm},
                {"Лікування", "Проходження ВЛК", "Консультація", "МСЕК"},
            )
            self.assertEqual(rows_fm[0].rank, "сержант")
            self.assertEqual(rows_fm[0].place, "ВМКЦ")
            self.assertEqual(rows_fm[3].end, None)

            # Перевіряємо перебудований аркуш `Лікування` через ту ж автодетекцію
            cfg_rearranged = next(c for c in default_absence_configs() if c.key == "likuvannya")
            cfg_rearranged.file_path = p_med
            cfg_rearranged.sheet_name = "Лікування"
            rows_re = load_absence_file(cfg_rearranged)
            self.assertEqual(len(rows_re), 1)
            self.assertEqual(rows_re[0].pib, "Бондар Петро Васильович")
            self.assertEqual(rows_re[0].rank, "солдат")
            self.assertEqual(rows_re[0].end, date(2026, 10, 15))
            self.assertEqual(rows_re[0].absence_type, "Проходження ВЛК")

            # Запускаємо конвеєр: 100KP і 10K -> OK!, 100K/30K -> помилка, двійник позначений
            dv = [
                DvRecord(
                    row_index=4,
                    pib="Коваленко Ігор Степанович",
                    inn_str="1111111111",
                    inn_fes="1111111111",
                    raw_periods={"100KP": ("01.10.2026", "15.10.2026")},
                ),
                DvRecord(
                    row_index=5,
                    pib="Бондар Петро Васильович",
                    inn_str="2222222222",
                    inn_fes="2222222222",
                    raw_periods={"10K": ("01.10.2026", "20.10.2026")},
                ),
                DvRecord(
                    row_index=6,
                    pib="Іванов Олег Олегович",
                    inn_str="3333333333",
                    inn_fes="3333333333",
                    raw_periods={"100K": ("01.10.2026", "20.10.2026")},
                ),
                DvRecord(
                    row_index=7,
                    pib="Іванов Олег Олегович",
                    inn_str="4444444444",
                    inn_fes="4444444444",
                    raw_periods={"30K": ("01.10.2026", "05.10.2026")},
                ),
                DvRecord(
                    row_index=8,
                    pib="Сидоров Іван Іванович",
                    inn_str="5555555555",
                    inn_fes="5555555555",
                    raw_periods={"30K": ("15.10.2026", "31.10.2026")},
                ),
            ]
            pcfg = PipelineConfig(
                control_month=10,
                control_year=2026,
                absence_sources=[cfg_src],
            )
            res = run_full_pipeline(pcfg, dv, [], [], [], [], [], [], {"likuvannya": rows_fm})
            cfs = res.absence_conflicts["likuvannya"]
            kov = next(c for c in cfs if "Коваленко" in c.pib)
            bon = next(c for c in cfs if "Бондар" in c.pib)
            iva = next(c for c in cfs if "Іванов" in c.pib)
            sid = next(c for c in cfs if "Сидоров" in c.pib)

            self.assertFalse(kov.error_text)
            self.assertTrue(kov.maybe_ok_text.startswith("OK!"))
            self.assertFalse(bon.error_text)
            self.assertTrue(bon.maybe_ok_text.startswith("OK!"))
            self.assertIn("Проходження ВЛК", bon.maybe_ok_text)

            self.assertIn("Консультація", iva.error_text)
            self.assertTrue(iva.is_probable_twin)
            self.assertIn("Тезка/двійник", iva.error_text)

            self.assertIn("МСЕК", sid.error_text)
            self.assertIn("відкрито", sid.error_text)

            # Перевірка експорту розширеного протоколу лікування
            p_full = export_full_workbook(res, os.path.join(tmp, "full_med.xlsx"))
            wb_out = openpyxl.load_workbook(p_full)
            ws_p = wb_out["протокол_лікування"]
            self.assertEqual(ws_p.cell(1, 10).value, "Тип відправлення")
            self.assertEqual(ws_p.cell(1, 11).value, "Посада у відриві")
            self.assertEqual(ws_p.cell(1, 12).value, "Місце лікування")
            wb_out.close()

    def test_load_legacy_treatment_sheet_without_type_column(self):
        with tempfile.TemporaryDirectory() as tmp:
            p_leg = os.path.join(tmp, "old_med.xlsx")
            wb = openpyxl.Workbook()
            ws = wb.active
            ws.title = "Аркуш"
            # Без заголовка "Тип відправлення" та "Дата початку" (старий фіксований формат A/B/C/F/Q)
            ws.cell(1, 1, "Підрозділ")
            ws.cell(1, 2, "Звання")
            ws.cell(1, 3, "ПІБ")
            ws.cell(1, 6, "Поч")
            ws.cell(1, 17, "Кін")
            ws.cell(2, 1, "1 мб")
            ws.cell(2, 2, "солдат")
            ws.cell(2, 3, "Тест Старий Іванович")
            ws.cell(2, 6, date(2025, 7, 2))
            ws.cell(2, 17, date(2025, 7, 10))
            wb.save(p_leg)
            wb.close()

            cfg_leg = next(c for c in default_absence_configs() if c.key == "likuvannya")
            cfg_leg.file_path = p_leg
            cfg_leg.sheet_name = "Аркуш"
            cfg_leg.col_start = "F"
            cfg_leg.col_end = "Q"
            cfg_leg.col_pib = "C"
            cfg_leg.col_unit = "A"
            cfg_leg.col_rank = "B"
            rows = load_absence_file(cfg_leg)
            self.assertEqual(len(rows), 1)
            self.assertEqual(rows[0].pib, "Тест Старий Іванович")
            self.assertEqual(rows[0].start, date(2025, 7, 2))
            self.assertEqual(rows[0].end, date(2025, 7, 10))
            self.assertEqual(rows[0].absence_type, "")

    def test_config_roundtrip_preserves_absence_sources(self):
        with tempfile.TemporaryDirectory() as tmp:
            cfg_path = os.path.join(tmp, "settings.json")
            orig = PipelineConfig(
                main_file="C:/test/main.xlsx",
                control_month=10,
                control_year=2026,
                absence_sources=default_absence_configs(),
            )
            orig.absence_sources[-1].file_path = "C:/test/ЛІКУВАННЯ.xlsx"
            save_config(orig, cfg_path)
            loaded = load_config(cfg_path)
            self.assertEqual(loaded.main_file, "C:/test/main.xlsx")
            self.assertEqual([c.key for c in loaded.absence_sources], ["vidryadzhennya", "vidpustky", "likuvannya"])
            lik = next(c for c in loaded.absence_sources if c.key == "likuvannya")
            self.assertEqual(lik.file_path, "C:/test/ЛІКУВАННЯ.xlsx")
            self.assertEqual(lik.sheet_name, "fmMedicalTreatment")
            self.assertTrue(lik.allow_on_10k)

    def test_config_migrates_legacy_three_vacation_rows(self):
        with tempfile.TemporaryDirectory() as tmp:
            cfg_path = os.path.join(tmp, "settings.json")
            legacy_data = {
                "main_file": "C:/test/main.xlsx",
                "control_month": 10,
                "control_year": 2026,
                "absence_sources": [
                    {"key": "vidryadzhennya", "title": "Відрядження", "file_path": "", "enabled": True},
                    {"key": "vidp_shorichna", "title": "Відпустка щорічна", "file_path": "C:/test/ВІДПУСТКИ.xlsx", "sheet_name": "fmVacation", "enabled": False},
                    {"key": "vidp_simeyni", "title": "Відпустка за сімейними", "file_path": "C:/test/ВІДПУСТКИ.xlsx", "sheet_name": "fmVacation", "enabled": True},
                    {"key": "vidp_likuvannya", "title": "Відпустка для лікування", "file_path": "C:/test/ВІДПУСТКИ.xlsx", "sheet_name": "fmVacation", "enabled": True},
                    {"key": "likuvannya", "title": "Лікування", "file_path": "C:/test/ЛІКУВАННЯ.xlsx", "enabled": True},
                ],
            }
            with open(cfg_path, "w", encoding="utf-8") as f:
                json.dump(legacy_data, f, ensure_ascii=False)
            loaded = load_config(cfg_path)
            self.assertEqual([c.key for c in loaded.absence_sources], ["vidryadzhennya", "vidpustky", "likuvannya"])
            vac = loaded.absence_sources[1]
            self.assertEqual(vac.title, "Відпустки")
            self.assertTrue(vac.enabled)
            self.assertEqual(vac.file_path, "C:/test/ВІДПУСТКИ.xlsx")
            self.assertEqual(vac.protocol_sheet_name, "протокол_відпустки")

    def test_load_general_vacation_file_fmvacation_and_derived_sheets(self):
        with tempfile.TemporaryDirectory() as tmp:
            p_vac = os.path.join(tmp, "ВІДПУСТКИ.xlsx")
            wb = openpyxl.Workbook()
            ws = wb.active
            ws.title = "fmVacation"
            ws.append([
                "Підрозділ", "Категорія звання", "Звання", "ПІБ", "Тип відпустки",
                "Дата початку", "Тривалість", "Кількість днів на дорогу",
                "Останній день відпустки", "Фактична дата повернення",
                "ID", *[""] * 12, "Адреса, куди їде", *[""] * 10, "Звання на дату початку",
            ])
            # 1. Щорічна з фактичною датою повернення
            ws.append([
                "1 МБ", "Солдат", "старший солдат", "Іваненко Петро Олексійович", "Щорічна",
                date(2026, 10, 1), 10, 0, date(2026, 10, 10), date(2026, 10, 11),
                1, *[""] * 12, "м. Київ", *[""] * 10, "солдат",
            ])
            # 2. За сімейними обставинами (без фактичної дати повернення -> fallback на плановий день)
            ws.append([
                "2 МБ", "Сержант", "сержант", "Бондар Олег Іванович", "За сімейними обставинами",
                date(2026, 10, 5), 10, 0, date(2026, 10, 14), None,
                2, *[""] * 12, "м. Львів", *[""] * 10, "",
            ])
            # 3. На лікування (100KP має бути OK!, без фактичної дати -> за планом)
            ws.append([
                "3 МБ", "Офіцер", "лейтенант", "Коваленко Ігор Степанович", "На лікування",
                date(2026, 10, 10), 30, 0, date(2026, 11, 8), None,
                3, *[""] * 12, "м. Одеса", *[""] * 10, "лейтенант",
            ])
            # 4. Рідкісний тип (не має загубитись!)
            ws.append([
                "4 МБ", "Солдат", "солдат", "Петренко Андрій Сергійович", "Після звільнення з полону",
                date(2026, 10, 2), 14, 0, date(2026, 10, 15), date(2026, 10, 16),
                4, *[""] * 12, "м. Суми", *[""] * 10, "солдат",
            ])
            # 5. Без жодної дати закінчення -> відкритий запис
            ws.append([
                "1 МБ", "Солдат", "солдат", "Сидоров Іван Іванович", "Щорічна",
                date(2026, 10, 18), None, None, None, None,
                5, *[""] * 12, "м. Дніпро", *[""] * 10, "солдат",
            ])

            # Похідний аркуш `Для лікування` (Q = текст "Вибув з", T = фактична дата повернення, I = плановий)
            ws_med = wb.create_sheet("Для лікування")
            ws_med.append([
                "Підрозділ", "Звання", "ПІБ", "", "Тип відпустки", "", "Тривалість",
                "Дата початку", "Останній день відпустки", "", "ID", "", "", "", "", "",
                "Вибув з", "Тип закриття", "Новий тип відриву", "Фактична дата повернення",
            ])
            ws_med.append([
                "3 МБ", "лейтенант", "Коваленко Ігор Степанович", None, "На лікування", None, 30,
                date(2026, 10, 10), date(2026, 11, 8), None, 3, None, None, None, None, None,
                "РВБЗ Суми", None, None, None,
            ])
            wb.save(p_vac)
            wb.close()

            # Автовизначення колонок для fmVacation та похідного аркуша `Для лікування`
            det_main = detect_absence_columns(p_vac, "vidpustky")
            self.assertTrue(det_main["detected"])
            self.assertEqual(det_main["sheet_name"], "fmVacation")
            self.assertEqual(
                (det_main["col_start"], det_main["col_end"], det_main["col_pib"], det_main["col_unit"], det_main["col_rank"]),
                ("F", "J", "D", "A", "AI"),
            )
            det_derived = detect_absence_columns(p_vac, "vidpustky", preferred_sheet="Для лікування")
            self.assertTrue(det_derived["detected"])
            self.assertEqual(det_derived["sheet_name"], "Для лікування")
            self.assertEqual(
                (det_derived["col_start"], det_derived["col_end"], det_derived["col_pib"], det_derived["col_unit"], det_derived["col_rank"]),
                ("H", "T", "C", "A", "B"),
            )

            # Завантаження єдиного джерела `Відпустки` (усі 5 записів разом!)
            vac_cfg = next(c for c in default_absence_configs() if c.key == "vidpustky")
            vac_cfg.file_path = p_vac
            abs_data = {"vidpustky": load_absence_file(vac_cfg)}
            self.assertEqual(len(abs_data["vidpustky"]), 5)

            bon_row = next(r for r in abs_data["vidpustky"] if "Бондар" in r.pib)
            # Fallback на `Звання` якщо `Звання на дату початку` порожнє
            self.assertEqual(bon_row.rank, "сержант")
            # Fallback на `Останній день відпустки`
            self.assertTrue(bon_row.end_is_planned)
            self.assertEqual(bon_row.end, date(2026, 10, 14))
            # Відкритий запис без жодної дати закінчення
            sid_row = next(r for r in abs_data["vidpustky"] if "Сидоров" in r.pib)
            self.assertIsNone(sid_row.end)
            self.assertFalse(sid_row.end_is_planned)

            # Похідний аркуш `Для лікування` (Q = текст, T = None, I = 08.11.2026)
            cfg_derived = AbsenceSourceConfig(
                key="vidpustky",
                title="Відпустки",
                file_path=p_vac,
                sheet_name="Для лікування",
            )
            rows_derived = load_absence_file(cfg_derived)
            self.assertEqual(len(rows_derived), 1)
            self.assertEqual(rows_derived[0].end, date(2026, 11, 8))
            self.assertTrue(rows_derived[0].end_is_planned)

            # Запуск конвеєра
            dv = [
                DvRecord(
                    row_index=4,
                    pib="Іваненко Петро Олексійович",
                    inn_str="1111111111",
                    inn_fes="1111111111",
                    raw_periods={"30K": ("01.10.2026", "15.10.2026")},
                ),
                DvRecord(
                    row_index=5,
                    pib="Бондар Олег Іванович",
                    inn_str="2222222222",
                    inn_fes="2222222222",
                    raw_periods={"30K": ("01.10.2026", "20.10.2026")},
                ),
                DvRecord(
                    row_index=6,
                    pib="Коваленко Ігор Степанович",
                    inn_str="3333333333",
                    inn_fes="3333333333",
                    raw_periods={"100KP": ("01.10.2026", "31.10.2026")},
                ),
                DvRecord(
                    row_index=7,
                    pib="Петренко Андрій Сергійович",
                    inn_str="4444444444",
                    inn_fes="4444444444",
                    raw_periods={"30K": ("01.10.2026", "20.10.2026")},
                ),
                DvRecord(
                    row_index=8,
                    pib="Сидоров Іван Іванович",
                    inn_str="5555555555",
                    inn_fes="5555555555",
                    raw_periods={"30K": ("15.10.2026", "31.10.2026")},
                ),
            ]
            pcfg = PipelineConfig(
                control_month=10,
                control_year=2026,
                absence_sources=[vac_cfg],
            )
            res = run_full_pipeline(pcfg, dv, [], [], [], [], [], [], abs_data)

            cfs = {c.pib: c for c in res.absence_conflicts["vidpustky"]}
            self.assertIn("Відпустки (Щорічна)", cfs["Іваненко Петро Олексійович"].error_text)
            self.assertIn("Відпустки (Після звільнення з полону)", cfs["Петренко Андрій Сергійович"].error_text)
            self.assertIn("відкрито", cfs["Сидоров Іван Іванович"].error_text)

            sim_cf = cfs["Бондар Олег Іванович"]
            self.assertIn("Відпустки (За сімейними обставинами)", sim_cf.error_text)
            self.assertIn("14.10.2026 (за планом)", sim_cf.error_text)

            # Відпустка "На лікування" має бути OK! для 100KP навіть у спільному рядку `Відпустки`
            lik_cf = cfs["Коваленко Ігор Степанович"]
            self.assertFalse(lik_cf.error_text)
            self.assertTrue(lik_cf.maybe_ok_text.startswith("OK!"))
            self.assertIn("Відпустки (На лікування)", lik_cf.maybe_ok_text)
            self.assertIn("08.11.2026 (за планом)", lik_cf.maybe_ok_text)

            # Перевірка заголовків протоколу відпусток у повній книзі
            p_full = export_full_workbook(res, os.path.join(tmp, "full_vac.xlsx"))
            wb_out = openpyxl.load_workbook(p_full)
            ws_p = wb_out["протокол_відпустки"]
            self.assertEqual(ws_p.cell(1, 10).value, "Тип відпустки")
            self.assertEqual(ws_p.cell(1, 12).value, "Адреса перебування")
            wb_out.close()

    def test_detect_absence_columns_for_medical_treatment(self):
        with tempfile.TemporaryDirectory() as tmp:
            p_med = os.path.join(tmp, "ЛІКУВАННЯ.xlsx")
            wb = openpyxl.Workbook()
            ws = wb.active
            ws.title = "fmMedicalTreatment"
            ws.append([
                "ID", "Особа", "Поточний підрозділ", "Посада", "Тип відправлення",
                "Дата початку", "Дата закінчення", "Місце лікування",
                *[""] * 19, "Звання на дату початку",
            ])
            ws_alt = wb.create_sheet("Лікування")
            ws_alt.append([
                "Поточний підрозділ", "Звання на дату початку", "Особа", "Посада",
                "Тип відправлення", "Дата початку", "", "Місце лікування",
                *[""] * 8, "Дата закінчення",
            ])
            wb.save(p_med)
            wb.close()

            d1 = detect_absence_columns(p_med, "likuvannya")
            self.assertTrue(d1["detected"])
            self.assertEqual(d1["sheet_name"], "fmMedicalTreatment")
            self.assertEqual(
                (d1["col_start"], d1["col_end"], d1["col_pib"], d1["col_unit"], d1["col_rank"]),
                ("F", "G", "B", "C", "AB"),
            )

            d2 = detect_absence_columns(p_med, "likuvannya", preferred_sheet="Лікування")
            self.assertTrue(d2["detected"])
            self.assertEqual(d2["sheet_name"], "Лікування")
            self.assertEqual(
                (d2["col_start"], d2["col_end"], d2["col_pib"], d2["col_unit"], d2["col_rank"]),
                ("F", "Q", "C", "A", "B"),
            )

    def test_10k_gz_ranges_periods_sheet_and_dynamic_expansion(self):
        # 4 пари 10K (більше стандартних 3 слотів DB..DG -> авторозширення до DB..DI)
        records = [
            DvRecord(
                row_index=4,
                rank="солдат",
                pib="Тест Десятка Іванович",
                inn_str="1234567890",
                inn_fes="1234567890",
                template_format="template_2026",
                raw_periods={
                    "10K": (
                        "01.10.2026\n05.10.2026\n10.10.2026\n15.10.2026",
                        "02.10.2026\n06.10.2026\n11.10.2026\n16.10.2026",
                    ),
                    "30K": ("20.10.2026", "22.10.2026"),
                },
            ),
        ]
        cfg = PipelineConfig(control_month=10, control_year=2026, absence_sources=[])
        res = run_full_pipeline(cfg, records, [], [], [], [], [], [], {})

        self.assertEqual(res.total_days_by_cat["10K"], 8)
        self.assertEqual(res.total_days_by_cat["30K"], 3)
        self.assertEqual(res.records[0].gz_total_days, 11)
        # Старі діапазони 30K/50K/100K/100KP не зсунуті
        self.assertTrue(res.gz_ranges["30K"].startswith("D,E;"))
        self.assertTrue(res.gz_ranges["100KP"].startswith("CX,CY;"))
        # 10K іде одразу після 100KP (DB) і розширюється під 4 пари
        self.assertEqual(res.gz_ranges["10K"], "DB,DC;DD,DE;DF,DG;DH,DI;")
        self.assertEqual(res.gz_ranges_semicolon["10K"], ";DB;DC;DD;DE;DF;DG;DH;DI")

        with tempfile.TemporaryDirectory() as tmp:
            p_gz = export_gz_import_file(res, os.path.join(tmp, "gz_10k.xlsx"))
            wb = openpyxl.load_workbook(p_gz)
            ws = wb["періоди"]
            self.assertEqual(ws.cell(1, 106).value, "10K З:")
            self.assertEqual(ws.cell(1, 107).value, "10K ПО:")
            self.assertEqual(ws.cell(1, 112).value, "10K З:")
            self.assertEqual(ws.cell(1, 113).value, "10K ПО:")
            self.assertEqual(ws.cell(2, 8).value, "10: DB,DC;DD,DE;DF,DG;DH,DI;")
            self.assertEqual(ws.cell(3, 8).value, ";DB;DC;DD;DE;DF;DG;DH;DI")
            self.assertEqual(ws.cell(4, 8).value, "DB,DC;DD,DE;DF,DG;DH,DI;")
            # Рядок 5: загальні дні ГЗ = 8 + 3 = 11, перша й четверта пари 10K
            self.assertEqual(ws.cell(5, 3).value, 11)
            self.assertEqual(ws.cell(5, 106).value, "01.10.2026")
            self.assertEqual(ws.cell(5, 107).value, "02.10.2026")
            self.assertEqual(ws.cell(5, 112).value, "15.10.2026")
            self.assertEqual(ws.cell(5, 113).value, "16.10.2026")
            wb.close()

            p_full = export_full_workbook(res, os.path.join(tmp, "full_10k.xlsx"))
            wb_f = openpyxl.load_workbook(p_full)
            ws_sum = wb_f["Зведення"]
            summary_map = {
                ws_sum.cell(r, 1).value: ws_sum.cell(r, 2).value
                for r in range(1, ws_sum.max_row + 1)
            }
            self.assertEqual(summary_map["Днів 10 000 (Дод. 1)"], 8)
            self.assertEqual(summary_map["Діапазон ГЗ [10]"], "DB,DC;DD,DE;DF,DG;DH,DI;")
            self.assertEqual(wb_f["контроль"].cell(1, 44).value, "кількість днів 10K")
            self.assertEqual(wb_f["контроль"].cell(5, 44).value, 8)
            wb_f.close()

    def test_load_legacy_vacation_sheet_without_modern_headers(self):
        with tempfile.TemporaryDirectory() as tmp:
            p_leg = os.path.join(tmp, "old_vac.xlsx")
            wb = openpyxl.Workbook()
            ws = wb.active
            ws.title = "Щорічна 2024"
            ws.cell(1, 1, "Підрозділ")
            ws.cell(1, 2, "Звання")
            ws.cell(1, 3, "ПІБ")
            ws.cell(1, 8, "Поч")
            ws.cell(1, 17, "Кін")
            ws.cell(2, 1, "1 мб")
            ws.cell(2, 2, "солдат")
            ws.cell(2, 3, "Тест Стара Відпустка")
            ws.cell(2, 8, date(2025, 7, 2))
            ws.cell(2, 17, date(2025, 7, 10))
            wb.save(p_leg)
            wb.close()

            cfg_leg = next(c for c in default_absence_configs() if c.key == "vidpustky")
            cfg_leg.file_path = p_leg
            cfg_leg.sheet_name = "Щорічна 2024"
            cfg_leg.col_start = "H"
            cfg_leg.col_end = "Q"
            cfg_leg.col_pib = "C"
            cfg_leg.col_unit = "A"
            cfg_leg.col_rank = "B"
            rows = load_absence_file(cfg_leg)
            self.assertEqual(len(rows), 1)
            self.assertEqual(rows[0].pib, "Тест Стара Відпустка")
            self.assertEqual(rows[0].start, date(2025, 7, 2))
            self.assertEqual(rows[0].end, date(2025, 7, 10))


if __name__ == "__main__":
    unittest.main()
