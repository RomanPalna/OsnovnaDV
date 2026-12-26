"""Структури даних та конфігурація для обробки «ОСНОВНА ДВ»."""

from __future__ import annotations

from dataclasses import dataclass, field
from datetime import date
from typing import Any, Dict, List, Optional


GZ_CATEGORIES = ("30K", "50K", "100K", "100KP", "10K")
EXTRA_CATEGORIES = ("100K_BZ", "30K_INSTR")
ALL_PERIOD_CATEGORIES = GZ_CATEGORIES + EXTRA_CATEGORIES

CATEGORY_LABELS = {
    "30K": "30 000 штат",
    "50K": "50 000 штат",
    "100K": "100 000 штат",
    "100KP": "100 000 поранені",
    "10K": "10 000 (Дод. 1)",
}

EXTRA_CATEGORY_LABELS = {
    "100K_BZ": "100 000 БЗ/полон (Дод. 7)",
    "30K_INSTR": "30 000 інстр. (Дод. 9)",
}

ALL_CATEGORY_LABELS = {**CATEGORY_LABELS, **EXTRA_CATEGORY_LABELS}

# Базові діапазони колонок у листі `періоди` (1-indexed), як у Module4/Module5 (+10K після 100KP)
PERIOD_SHEET_LAYOUT = {
    "30K": (4, 37, "30K"),        # D..AK  (17 пар)
    "50K": (38, 69, "50K"),       # AL..BQ (16 пар)
    "100K": (70, 101, "100K"),    # BR..CW (16 пар)
    "100KP": (102, 105, "100KP"), # CX..DA (2 пари, динамічно)
    "10K": (106, 111, "10K"),     # DB..DG (3 пари, динамічно)
}


@dataclass
class AbsenceSourceConfig:
    """Налаштування джерела відривів (відпустки, лікування, відрядження)."""

    key: str
    title: str
    file_path: str = ""
    sheet_name: str = ""
    fallback_sheet_names: List[str] = field(default_factory=list)
    col_start: str = "H"
    col_end: str = "Q"
    col_pib: str = "C"
    col_unit: str = "A"
    col_rank: str = "B"
    allow_on_100kp: bool = False
    allow_on_10k: bool = False
    protocol_sheet_name: str = ""
    enabled: bool = True


def default_absence_configs() -> List[AbsenceSourceConfig]:
    """Стандартні налаштування відривів відповідно до аркуша `пам'ятка`."""
    return [
        AbsenceSourceConfig(
            key="vidryadzhennya",
            title="Відрядження",
            sheet_name="відрядження",
            fallback_sheet_names=["Відрядження", "Аркуш1"],
            col_start="K",
            col_end="L",
            col_pib="C",
            col_unit="A",
            col_rank="B",
            allow_on_100kp=False,
            protocol_sheet_name="протокол_відрядження",
        ),
        AbsenceSourceConfig(
            key="vidpustky",
            title="Відпустки",
            sheet_name="fmVacation",
            fallback_sheet_names=[
                "Щорічна 2024",
                "Щорічна",
                "Щорічна 2025",
                "Щорічна 2026",
                "За сімейними",
                "Сімейними",
                "Для лікування",
                "На лікування",
            ],
            col_start="F",
            col_end="J",
            col_pib="D",
            col_unit="A",
            col_rank="AI",
            allow_on_100kp=False,
            protocol_sheet_name="протокол_відпустки",
        ),
        AbsenceSourceConfig(
            key="likuvannya",
            title="Лікування",
            sheet_name="fmMedicalTreatment",
            fallback_sheet_names=["Лікування", "лікування", "Аркуш", "Аркуш1"],
            col_start="F",
            col_end="G",
            col_pib="B",
            col_unit="C",
            col_rank="AB",
            allow_on_100kp=True,
            allow_on_10k=True,
            protocol_sheet_name="протокол_лікування",
        ),
    ]


@dataclass
class PeriodPair:
    """Один період виплати (з .. по) певної категорії."""

    category: str  # '30K', '50K', '100K', '100KP', '10K', ...
    start: date
    end: date
    raw_start: str = ""
    raw_end: str = ""

    @property
    def days(self) -> int:
        return (self.end - self.start).days + 1


@dataclass
class DvRecord:
    """Один рядок основної таблиці ДВ (`Аркуш1` або новий шаблон `шаблон ДВ`)."""

    row_index: int  # оригінальний рядок
    unit_or_flag: Any = None       # A (Ознака / двійник)
    rank: str = ""                 # B (старий) / D (новий шаблон)
    pib: str = ""                  # C (старий) / E (новий шаблон)
    inn_str: str = ""              # D (стройова) / F (новий шаблон)
    inn_fes: str = ""              # E (ФЕС) / F (новий шаблон)
    unit: str = ""                 # B (новий шаблон — Підрозділ)
    position: str = ""             # C (новий шаблон — Посада)
    note_10: str = ""              # J (новий шаблон — 10K)
    note_30: str = ""              # I (старий) / N (новий)
    note_50: str = ""              # M (старий) / R (новий)
    note_100: str = ""             # Q (старий) / V (новий)
    note_100p: str = ""            # U (старий) / AB (новий)
    note_bz: str = ""              # AK (новий шаблон — БЗ/полон)
    note_instr: str = ""           # AQ (новий шаблон — 30K інстр.)
    wound_date: str = ""           # W (новий шаблон — дата поранення)
    missing_date: str = ""         # AG (новий шаблон — дата БЗ/полону)
    death_date: str = ""           # AL (новий шаблон — дата загибелі)
    no_pay_info: str = ""          # AR..AV (новий шаблон — Додаток 10 не виплачувати)
    template_format: str = "legacy"  # 'legacy' або 'template_2026'
    raw_periods: Dict[str, tuple[Any, Any]] = field(default_factory=dict)
    raw_extra_cols: Dict[int, Any] = field(default_factory=dict)  # V..AF
    periods: Dict[str, List[PeriodPair]] = field(
        default_factory=lambda: {c: [] for c in ALL_PERIOD_CATEGORIES}
    )
    is_duplicate_name: int = 0     # AG (Двійники)
    is_probable_twin: bool = False # Автопошук: однаковий ПІБ, різні ІПН
    duplicate_alert: str = ""      # AH (!УВАГА!ДУБЛІ)
    inn_match_code: Optional[int] = None  # AI (1, 2, 3, 4)
    inn_check_note: str = ""       # Додаткова примітка (іноземець, різні ІНН, опечатка тощо)
    shtatka_status: str = ""       # Статус із нової штатки (СЗЧ, БЗВ, 200, ВЩ, ЛЛ тощо)
    merged_from_rows: List[int] = field(default_factory=list)
    parse_errors: List[str] = field(default_factory=list)

    # Результат календарного контролю
    calendar_days: Dict[int, List[str]] = field(default_factory=dict)
    calendar_status: str = "OK"    # 'OK' або 'помилка'
    calendar_error_detail: str = ""
    days_by_cat: Dict[str, int] = field(
        default_factory=lambda: {c: 0 for c in ALL_PERIOD_CATEGORIES}
    )

    @property
    def gz_total_days(self) -> int:
        """Сума днів за 5 основними категоріями імпорту ГЗ (`30K`, `50K`, `100K`, `100KP`, `10K`)."""
        return sum(self.days_by_cat.get(c, 0) for c in GZ_CATEGORIES)

    @property
    def total_days(self) -> int:
        return sum(self.days_by_cat.values())

    @property
    def all_notes(self) -> str:
        parts = [
            self.note_10,
            self.note_30,
            self.note_50,
            self.note_100,
            self.note_100p,
            self.note_bz,
            self.note_instr,
        ]
        return " | ".join(p.strip() for p in parts if p and str(p).strip())


@dataclass
class ShtatkaRow:
    """Рядок із вкладки `штатка`."""

    row_index: int
    raw_values: List[Any]
    tab_no: Any = None
    pib: str = ""
    hire_date: Optional[date] = None
    fire_date: Optional[date] = None
    fire_date_raw: str = ""
    unit_code: str = ""            # D (новий формат штатки ГЗ: BCO0002 тощо)
    inn: str = ""
    position: str = ""
    rank: str = ""
    passport_series: str = ""      # J (старий) / K (новий)
    passport_no: str = ""          # K (старий) / L (новий)
    fire_reason: str = ""
    status: str = ""               # W (новий формат: СЗЧ, БЗВ, 200, ВЩ, ЛЛ тощо)
    department: str = ""
    shtatka_format: str = "legacy" # 'legacy' або 'gz_2026'
    # Результати перевірки (L, M)
    twin_alert: str = ""
    order_status: str = ""
    order_total_days: int = 0
    order_no_pay: str = ""
    fire_check_level: str = ""  # '', 'КРИТИЧНО', 'НОРМА (наст. місяць)'


@dataclass
class SzchAlkoRow:
    """Рядок із вкладки `сзч_алко` (догани)."""

    row_index: int
    raw_values: List[Any]
    pib: str = ""
    position: str = ""
    deprive_dv: Any = None
    order_no: Any = None
    order_date: Any = None
    reprimand_type: str = ""
    inactive: Any = None
    result: str = ""  # H
    order_total_days: int = 0
    order_days_breakdown: str = ""


@dataclass
class AbsenceRow:
    """Рядок із файлу відривів."""

    source_key: str
    source_title: str
    unit: str
    rank: str
    pib: str
    start: Optional[date]
    end: Optional[date]
    start_raw: str
    end_raw: str
    absence_type: str = ""
    position: str = ""
    place: str = ""
    end_is_planned: bool = False


@dataclass
class AbsenceConflict:
    """Виявлений перетин ДВ із відривом."""

    source_key: str
    source_title: str
    unit_or_flag: Any
    rank: str
    pib: str
    inn: str
    is_twin: int
    absence_unit: str
    absence_rank: str
    error_text: str
    maybe_ok_text: str
    absence_type: str = ""
    absence_position: str = ""
    absence_place: str = ""
    is_probable_twin: bool = False


@dataclass
class PipelineConfig:
    """Загальні параметри запуску обробки."""

    main_file: str = ""
    shtatka_file: str = ""       # необов'язково, якщо аркуш `штатка` є в main_file
    szch_file: str = ""          # необов'язково, якщо аркуш `сзч_алко` є в main_file
    control_month: int = 7
    control_year: int = 2025
    insert_fes_column_if_missing: bool = True
    deduplicate_identical_periods: bool = True
    filter_szch_only_deprive_1: bool = True
    filter_szch_exclude_inactive: bool = True
    absence_sources: List[AbsenceSourceConfig] = field(default_factory=default_absence_configs)
    output_dir: str = ""

    @property
    def month_suffix(self) -> str:
        return f".{self.control_month:02d}.{self.control_year}"

    @property
    def year_suffix(self) -> str:
        return f".{self.control_year}"


@dataclass
class ProcessingResult:
    """Повний результат виконання конвеєра перевірок і зведення."""

    config: PipelineConfig
    records: List[DvRecord] = field(default_factory=list)
    initial_row_count: int = 0
    empty_rows_removed: int = 0
    merged_rows_count: int = 0
    probable_twin_pairs_count: int = 0
    template_format: str = "legacy"
    shtatka_format: str = ""
    twins_list: List[List[Any]] = field(default_factory=list)
    shtatka_rows: List[ShtatkaRow] = field(default_factory=list)
    shtatka_headers: List[Any] = field(default_factory=list)
    szch_rows: List[SzchAlkoRow] = field(default_factory=list)
    szch_headers: List[Any] = field(default_factory=list)
    absence_conflicts: Dict[str, List[AbsenceConflict]] = field(default_factory=dict)
    gz_ranges: Dict[str, str] = field(default_factory=dict)  # формат D,E;F,G;
    gz_ranges_semicolon: Dict[str, str] = field(default_factory=dict)  # формат ;D;E;...
    logs: List[str] = field(default_factory=list)

    @property
    def calendar_error_records(self) -> List[DvRecord]:
        return [r for r in self.records if r.calendar_status != "OK"]

    @property
    def inn_issue_records(self) -> List[DvRecord]:
        check_match_code = self.has_shtatka
        return [
            r
            for r in self.records
            if not r.inn_fes
            or not r.inn_str
            or (check_match_code and r.inn_match_code in (2, 3, 4, None))
            or r.duplicate_alert
            or r.is_duplicate_name > 0
            or r.inn_check_note
        ]

    @property
    def fired_critical_rows(self) -> List[ShtatkaRow]:
        return [r for r in self.shtatka_rows if r.fire_check_level == "КРИТИЧНО"]

    @property
    def fired_next_month_rows(self) -> List[ShtatkaRow]:
        return [r for r in self.shtatka_rows if r.fire_check_level == "НОРМА (наст. місяць)"]

    @property
    def shtatka_status_in_order_rows(self) -> List[ShtatkaRow]:
        """Записи зі штатки, які є у файлі ДВ (або мають дні/невиплату) і мають заповнений статус (`W`)."""
        return [r for r in self.shtatka_rows if r.status and r.order_status]

    @property
    def shtatka_critical_status_rows(self) -> List[ShtatkaRow]:
        """Записи зі штатки зі статусом СЗЧ/АРШ, у яких є нараховані дні ДВ (> 0)."""
        return [
            r
            for r in self.shtatka_rows
            if r.order_total_days > 0 and r.status.upper() in ("СЗЧ", "АРШ")
        ]

    @property
    def szch_matched_rows(self) -> List[SzchAlkoRow]:
        return [r for r in self.szch_rows if r.result]

    @property
    def total_days_by_cat(self) -> Dict[str, int]:
        totals = {c: 0 for c in GZ_CATEGORIES}
        for r in self.records:
            for k in GZ_CATEGORIES:
                totals[k] += r.days_by_cat.get(k, 0)
        return totals

    @property
    def extra_days_by_cat(self) -> Dict[str, int]:
        totals = {c: 0 for c in EXTRA_CATEGORIES}
        for r in self.records:
            for k in EXTRA_CATEGORIES:
                totals[k] += r.days_by_cat.get(k, 0)
        return totals

    @property
    def no_pay_records(self) -> List[DvRecord]:
        return [r for r in self.records if r.no_pay_info]

    @property
    def has_shtatka(self) -> bool:
        return bool(self.shtatka_rows)
