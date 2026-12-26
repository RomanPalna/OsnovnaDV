"""Сучасний графічний інтерфейс для Windows 11 (CustomTkinter) — «ОСНОВНА ДВ»."""

from __future__ import annotations

import os
import threading
import tkinter as tk
from datetime import datetime
from pathlib import Path
from tkinter import filedialog, messagebox, ttk
from typing import Any, Dict, List, Optional, Tuple

import customtkinter as ctk

from .config import get_app_dir, get_resource_path, load_config, save_config
from .excel_io import (
    detect_absence_columns,
    export_errors_report,
    export_full_workbook,
    export_gz_import_file,
    load_absence_file,
    load_main_workbook,
    load_shtatka_file,
    load_szch_file,
)
from .models import (
    GZ_CATEGORIES,
    AbsenceRow,
    AbsenceSourceConfig,
    PipelineConfig,
    ProcessingResult,
    default_absence_configs,
)
from .processor import run_full_pipeline


class DVApp(ctk.CTk):
    """Головне вікно застосунку «ОСНОВНА ДВ — Зведення таблиць»."""

    def __init__(self) -> None:
        super().__init__()

        ctk.set_appearance_mode("System")
        ctk.set_default_color_theme("blue")

        self.title("ОСНОВНА ДВ — Зведення та перевірка таблиць")
        self.geometry("1260x820")
        self.minsize(1060, 680)

        icon_path = get_resource_path("assets", "osnovna_dv.ico")
        if os.path.isfile(icon_path):
            try:
                self.iconbitmap(icon_path)
            except Exception:
                pass

        self.cfg: PipelineConfig = load_config()
        self.result: Optional[ProcessingResult] = None
        self._is_running = False
        self._abs_widgets: List[Tuple[AbsenceSourceConfig, Dict[str, Any]]] = []
        self._current_rows: List[Tuple[str, Tuple[Any, ...]]] = []

        app_dir = Path(get_app_dir())
        # Якщо поруч із програмою є Source/ДВ_07_за_липень_ОСНОВНА.xlsm і шлях порожній — підставимо для зручності
        if not self.cfg.main_file:
            candidate = app_dir / "Source" / "ДВ_07_за_липень_ОСНОВНА.xlsm"
            if candidate.exists():
                self.cfg.main_file = str(candidate)
        if not self.cfg.output_dir:
            self.cfg.output_dir = str(app_dir / "Output")

        self._build_header()
        self._build_tabs()
        self._populate_config_to_ui()
        self._apply_treeview_style()

    # =========================================================================
    # Інтерфейс: заголовок та вкладки
    # =========================================================================

    def _build_header(self) -> None:
        header = ctk.CTkFrame(self, corner_radius=0, height=58)
        header.pack(fill="x", side="top")
        header.pack_propagate(False)

        title_lbl = ctk.CTkLabel(
            header,
            text="ОСНОВНА ДВ  •  Зведення та перевірка таблиць",
            font=ctk.CTkFont(family="Segoe UI", size=18, weight="bold"),
        )
        title_lbl.pack(side="left", padx=20)

        self.period_badge = ctk.CTkLabel(
            header,
            text=f"Період: {self.cfg.control_month:02d}.{self.cfg.control_year}",
            font=ctk.CTkFont(family="Segoe UI", size=13, weight="bold"),
            fg_color=("#D9E1F2", "#1F4E78"),
            text_color=("#1F4E78", "#FFFFFF"),
            corner_radius=8,
            padx=12,
            pady=4,
        )
        self.period_badge.pack(side="left", padx=10)

        self.theme_switch = ctk.CTkOptionMenu(
            header,
            values=["Система", "Світла", "Темна"],
            width=110,
            command=self._on_theme_change,
        )
        self.theme_switch.set("Система")
        self.theme_switch.pack(side="right", padx=20)

        ctk.CTkLabel(
            header,
            text="Тема:",
            font=ctk.CTkFont(family="Segoe UI", size=12),
        ).pack(side="right")

    def _build_tabs(self) -> None:
        self.tabs = ctk.CTkTabview(self, corner_radius=10)
        self.tabs.pack(fill="both", expand=True, padx=14, pady=(8, 12))

        self.tab_files = self.tabs.add("1. Файли та параметри")
        self.tab_run = self.tabs.add("2. Обробка")
        self.tab_results = self.tabs.add("3. Результати")
        self.tab_export = self.tabs.add("4. Експорт (ГЗ / ГКтА)")

        self._build_files_tab()
        self._build_run_tab()
        self._build_results_tab()
        self._build_export_tab()

    # =========================================================================
    # Вкладка 1: Файли та параметри
    # =========================================================================

    def _build_files_tab(self) -> None:
        scroll = ctk.CTkScrollableFrame(self.tab_files)
        scroll.pack(fill="both", expand=True, padx=4, pady=4)

        # --- Основні файли ---
        card_main = ctk.CTkFrame(scroll, corner_radius=10)
        card_main.pack(fill="x", padx=8, pady=(4, 10))
        ctk.CTkLabel(
            card_main,
            text="Основні вхідні файли",
            font=ctk.CTkFont(family="Segoe UI", size=14, weight="bold"),
        ).pack(anchor="w", padx=14, pady=(10, 6))

        self.main_file_var = tk.StringVar()
        self.shtatka_file_var = tk.StringVar()
        self.szch_file_var = tk.StringVar()

        self._add_file_row(
            card_main,
            "Робочий файл ДВ (.xlsm/.xlsx)*:",
            self.main_file_var,
            "Обов'язково: містить Аркуш1 (а також опц. Двійники, штатка, сзч_алко, ОСНОВНЕ)",
        )
        self._add_file_row(
            card_main,
            "Зовнішня штатка (опц.):",
            self.shtatka_file_var,
            "Автовизначення формату: новий штатний розпис (напр. 11.11 штатка.xlsx) або класичний аркуш «штатка»",
        )
        self._add_file_row(
            card_main,
            "Зовнішні догани / сзч_алко (опц.):",
            self.szch_file_var,
            "Автовизначення аркуша та дат (напр. догана за жовтень.xlsx) — замінить аркуш «сзч_алко»",
        )

        # --- Період та опції ---
        card_opts = ctk.CTkFrame(scroll, corner_radius=10)
        card_opts.pack(fill="x", padx=8, pady=(0, 10))
        ctk.CTkLabel(
            card_opts,
            text="Період контролю та параметри обробки",
            font=ctk.CTkFont(family="Segoe UI", size=14, weight="bold"),
        ).pack(anchor="w", padx=14, pady=(10, 6))

        row_p = ctk.CTkFrame(card_opts, fg_color="transparent")
        row_p.pack(fill="x", padx=14, pady=(0, 6))
        ctk.CTkLabel(row_p, text="Місяць:", width=65, anchor="w").pack(side="left")
        self.month_var = tk.StringVar(value=f"{self.cfg.control_month:02d}")
        ctk.CTkOptionMenu(
            row_p,
            variable=self.month_var,
            values=[f"{m:02d}" for m in range(1, 13)],
            width=80,
            command=lambda _v: self._update_period_badge(),
        ).pack(side="left", padx=(0, 18))

        ctk.CTkLabel(row_p, text="Рік:", width=40, anchor="w").pack(side="left")
        self.year_var = tk.StringVar(value=str(self.cfg.control_year))
        ctk.CTkOptionMenu(
            row_p,
            variable=self.year_var,
            values=[str(y) for y in range(2023, 2031)],
            width=95,
            command=lambda _v: self._update_period_badge(),
        ).pack(side="left", padx=(0, 18))

        ctk.CTkLabel(
            row_p,
            text="(період підхоплюється автоматично з «пам'ятка», назви файлу або дат у таблиці)",
            font=ctk.CTkFont(family="Segoe UI", size=11),
            text_color="gray",
        ).pack(side="left")

        self.dedup_var = tk.BooleanVar(value=self.cfg.deduplicate_identical_periods)
        self.szch_dep_var = tk.BooleanVar(value=self.cfg.filter_szch_only_deprive_1)
        self.szch_inact_var = tk.BooleanVar(value=self.cfg.filter_szch_exclude_inactive)

        ctk.CTkCheckBox(
            card_opts,
            text="Автоматично видаляти однакові дублі періодів після злиття (напр. 100K100K за ті самі дати)",
            variable=self.dedup_var,
        ).pack(anchor="w", padx=14, pady=3)
        ctk.CTkCheckBox(
            card_opts,
            text="Фільтр сзч_алко: залишати лише записи з «Лишити додаткової винагороди» = 1",
            variable=self.szch_dep_var,
        ).pack(anchor="w", padx=14, pady=3)
        ctk.CTkCheckBox(
            card_opts,
            text="Фільтр сзч_алко: виключати записи, де догана «Не діє»",
            variable=self.szch_inact_var,
        ).pack(anchor="w", padx=14, pady=(3, 12))

        # --- Джерела відривів ---
        card_abs = ctk.CTkFrame(scroll, corner_radius=10)
        card_abs.pack(fill="x", padx=8, pady=(0, 10))
        ctk.CTkLabel(
            card_abs,
            text="Додаткові файли для звірки відривів (опціонально)",
            font=ctk.CTkFont(family="Segoe UI", size=14, weight="bold"),
        ).pack(anchor="w", padx=14, pady=(10, 2))
        ctk.CTkLabel(
            card_abs,
            text="Для «Відпусток» («ВІДПУСТКИ.xlsx»: «fmVacation» або аркуші «Щорічна 2024» / «За сімейними» / "
                 "«Для лікування») та «Лікування» («ЛІКУВАННЯ.xlsx»: «fmMedicalTreatment» / «Лікування») аркуш і "
                 "стовпці визначаються автоматично при виборі файлу або кнопкою «Авто». Якщо фактичної дати повернення "
                 "з відпустки немає — використовується «Останній день відпустки» (за планом); відпустки на лікування "
                 "автоматично дозволяються для 100KP.",
            font=ctk.CTkFont(family="Segoe UI", size=11),
            text_color="gray",
            wraplength=980,
            justify="left",
        ).pack(anchor="w", padx=14, pady=(0, 8))

        hdr = ctk.CTkFrame(card_abs, fg_color="transparent")
        hdr.pack(fill="x", padx=14, pady=(0, 2))
        for txt, w in [
            ("Вкл / Джерело", 170),
            ("Файл Excel", 340),
            ("Аркуш", 130),
            ("З:", 44),
            ("ПО:", 44),
            ("ПІБ:", 44),
            ("Підр:", 46),
            ("Зван:", 46),
            ("Стовпці", 60),
        ]:
            ctk.CTkLabel(hdr, text=txt, width=w, anchor="w", font=ctk.CTkFont(size=11, weight="bold")).pack(
                side="left", padx=2
            )

        self._abs_widgets.clear()
        for src in self.cfg.absence_sources:
            self._add_absence_row(card_abs, src)

        self.abs_detect_status = ctk.CTkLabel(
            card_abs,
            text="",
            font=ctk.CTkFont(family="Segoe UI", size=11),
            text_color="gray",
            anchor="w",
        )
        self.abs_detect_status.pack(anchor="w", padx=14, pady=(2, 8))

        # --- Кнопки дій ---
        btns = ctk.CTkFrame(scroll, fg_color="transparent")
        btns.pack(fill="x", padx=8, pady=(6, 12))
        ctk.CTkButton(
            btns,
            text="Зберегти налаштування",
            width=190,
            command=self._save_settings_clicked,
        ).pack(side="left", padx=(0, 10))
        ctk.CTkButton(
            btns,
            text="Скинути колонки за замовчуванням",
            fg_color="transparent",
            border_width=1,
            text_color=("gray10", "gray90"),
            width=240,
            command=self._reset_absence_defaults,
        ).pack(side="left")
        ctk.CTkButton(
            btns,
            text="Перейти до обробки →",
            width=200,
            fg_color="#1F6AA5",
            command=lambda: self.tabs.set("2. Обробка"),
        ).pack(side="right")

    def _add_file_row(self, parent, label: str, var: tk.StringVar, hint: str) -> None:
        wrapper = ctk.CTkFrame(parent, fg_color="transparent")
        wrapper.pack(fill="x", padx=14, pady=4)
        top = ctk.CTkFrame(wrapper, fg_color="transparent")
        top.pack(fill="x")
        ctk.CTkLabel(top, text=label, width=240, anchor="w").pack(side="left")
        ctk.CTkEntry(top, textvariable=var).pack(side="left", fill="x", expand=True, padx=(0, 8))
        ctk.CTkButton(
            top, text="Огляд...", width=90, command=lambda v=var: self._browse_excel(v)
        ).pack(side="left", padx=(0, 6))
        ctk.CTkButton(
            top,
            text="✕",
            width=32,
            fg_color="transparent",
            border_width=1,
            text_color=("gray20", "gray85"),
            command=lambda v=var: v.set(""),
        ).pack(side="left")
        ctk.CTkLabel(
            wrapper, text=hint, font=ctk.CTkFont(size=10), text_color="gray", anchor="w"
        ).pack(anchor="w", padx=(240, 0))

    _AUTO_DETECT_KEYS = ("vidpustky", "likuvannya")

    def _add_absence_row(self, parent, src: AbsenceSourceConfig) -> None:
        row = ctk.CTkFrame(parent, fg_color="transparent")
        row.pack(fill="x", padx=14, pady=3)
        en_var = tk.BooleanVar(value=src.enabled)
        fp_var = tk.StringVar(value=src.file_path)
        sh_var = tk.StringVar(value=src.sheet_name)
        cs_var = tk.StringVar(value=src.col_start)
        ce_var = tk.StringVar(value=src.col_end)
        cp_var = tk.StringVar(value=src.col_pib)
        cu_var = tk.StringVar(value=src.col_unit)
        cr_var = tk.StringVar(value=src.col_rank)

        w_map = {
            "enabled": en_var,
            "file_path": fp_var,
            "sheet_name": sh_var,
            "col_start": cs_var,
            "col_end": ce_var,
            "col_pib": cp_var,
            "col_unit": cu_var,
            "col_rank": cr_var,
        }

        supports_auto = src.key in self._AUTO_DETECT_KEYS

        def _on_browse() -> None:
            self._browse_excel(fp_var)
            if supports_auto and fp_var.get().strip():
                self._auto_detect_absence_row(src, w_map, use_preferred_sheet=False)

        ctk.CTkCheckBox(row, text=src.title, variable=en_var, width=170).pack(side="left", padx=2)
        ctk.CTkEntry(row, textvariable=fp_var, width=255).pack(side="left", padx=2)
        ctk.CTkButton(
            row, text="...", width=36, command=_on_browse
        ).pack(side="left", padx=2)
        ctk.CTkButton(
            row,
            text="✕",
            width=28,
            fg_color="transparent",
            border_width=1,
            text_color=("gray20", "gray85"),
            command=lambda v=fp_var: v.set(""),
        ).pack(side="left", padx=(2, 8))
        ctk.CTkEntry(row, textvariable=sh_var, width=130).pack(side="left", padx=2)
        for v, w in [(cs_var, 44), (ce_var, 44), (cp_var, 44), (cu_var, 46), (cr_var, 46)]:
            ctk.CTkEntry(row, textvariable=v, width=w).pack(side="left", padx=2)
        if supports_auto:
            ctk.CTkButton(
                row,
                text="Авто",
                width=58,
                command=lambda s=src, wm=w_map: self._auto_detect_absence_row(
                    s, wm, use_preferred_sheet=True
                ),
            ).pack(side="left", padx=(4, 2))
        else:
            ctk.CTkLabel(row, text="", width=60).pack(side="left", padx=(4, 2))

        self._abs_widgets.append((src, w_map))

    def _auto_detect_absence_row(
        self,
        src: AbsenceSourceConfig,
        w_map: Dict[str, Any],
        use_preferred_sheet: bool = True,
    ) -> None:
        fp = w_map["file_path"].get().strip()
        if not fp:
            self.abs_detect_status.configure(
                text=f"«{src.title}»: спочатку оберіть файл Excel.",
                text_color="#C55A11",
            )
            return
        if not os.path.exists(fp):
            self.abs_detect_status.configure(
                text=f"«{src.title}»: файл не знайдено — {fp}",
                text_color="#C00000",
            )
            return
        preferred = w_map["sheet_name"].get().strip() if use_preferred_sheet else ""
        try:
            info = detect_absence_columns(
                fp,
                src.key,
                preferred_sheet=preferred,
                fallback_sheet_names=src.fallback_sheet_names,
            )
        except Exception as exc:
            self.abs_detect_status.configure(
                text=f"«{src.title}»: помилка читання заголовків — {exc}",
                text_color="#C00000",
            )
            return
        if info.get("detected"):
            w_map["sheet_name"].set(info["sheet_name"])
            for field_key in ("col_start", "col_end", "col_pib", "col_unit", "col_rank"):
                if info.get(field_key):
                    w_map[field_key].set(info[field_key])
            self.abs_detect_status.configure(
                text=(
                    f"«{src.title}»: автовизначено аркуш «{info['sheet_name']}» — "
                    f"З:{info['col_start']}, ПО:{info['col_end']}, ПІБ:{info['col_pib']}, "
                    f"Підр:{info['col_unit']}, Зван:{info['col_rank']}"
                ),
                text_color=("#2E7D32", "#66BB6A"),
            )
        else:
            self.abs_detect_status.configure(
                text=f"«{src.title}»: {info.get('note', 'не вдалося визначити стовпці')}",
                text_color="#C55A11",
            )

    # =========================================================================
    # Вкладка 2: Обробка
    # =========================================================================

    def _build_run_tab(self) -> None:
        top = ctk.CTkFrame(self.tab_run, corner_radius=10)
        top.pack(fill="x", padx=8, pady=(6, 10))

        self.run_btn = ctk.CTkButton(
            top,
            text="▶  Запустити повне зведення та перевірку",
            font=ctk.CTkFont(family="Segoe UI", size=15, weight="bold"),
            height=46,
            fg_color="#1F6AA5",
            command=self._start_processing,
        )
        self.run_btn.pack(side="left", padx=14, pady=12)

        self.status_lbl = ctk.CTkLabel(
            top,
            text="Готово до запуску",
            font=ctk.CTkFont(family="Segoe UI", size=13),
        )
        self.status_lbl.pack(side="left", padx=12)

        self.progress = ctk.CTkProgressBar(top, mode="indeterminate", width=220)
        self.progress.pack(side="right", padx=14)
        self.progress.set(0)

        # Індикатори 8 модулів
        steps_card = ctk.CTkFrame(self.tab_run, corner_radius=10)
        steps_card.pack(fill="x", padx=8, pady=(0, 10))
        ctk.CTkLabel(
            steps_card,
            text="Етапи конвеєра («ОСНОВНА ДВ»)",
            font=ctk.CTkFont(family="Segoe UI", size=13, weight="bold"),
        ).pack(anchor="w", padx=14, pady=(8, 4))

        grid = ctk.CTkFrame(steps_card, fg_color="transparent")
        grid.pack(fill="x", padx=14, pady=(0, 10))
        step_names = [
            "1. Підготовка та двійники (Модуль 17)",
            "2. Підстановка ІНН (Модуль 1)",
            "3. Злиття дублів (Модуль 11)",
            "4. Календар контролю (Модуль 3)",
            "5. Періоди та адреси ГЗ (Модуль 4, 5)",
            "6. Звірка з відривами (Модулі 2, 7, 9, 14, 15)",
            "7. Контроль звільнених (Модуль 6)",
            "8. Контроль СЗЧ / Алко (Модуль 10)",
        ]
        self._step_labels: List[ctk.CTkLabel] = []
        for idx, text in enumerate(step_names):
            lbl = ctk.CTkLabel(
                grid,
                text=f"○  {text}",
                font=ctk.CTkFont(family="Segoe UI", size=12),
                anchor="w",
            )
            lbl.grid(row=idx % 4, column=idx // 4, sticky="w", padx=(0, 36), pady=3)
            self._step_labels.append(lbl)

        # Журнал виконання
        log_card = ctk.CTkFrame(self.tab_run, corner_radius=10)
        log_card.pack(fill="both", expand=True, padx=8, pady=(0, 6))
        log_hdr = ctk.CTkFrame(log_card, fg_color="transparent")
        log_hdr.pack(fill="x", padx=14, pady=(8, 4))
        ctk.CTkLabel(
            log_hdr,
            text="Журнал виконання",
            font=ctk.CTkFont(family="Segoe UI", size=13, weight="bold"),
        ).pack(side="left")
        ctk.CTkButton(
            log_hdr,
            text="Очистити журнал",
            width=130,
            height=26,
            fg_color="transparent",
            border_width=1,
            text_color=("gray15", "gray85"),
            command=self._clear_log,
        ).pack(side="right")

        self.log_box = ctk.CTkTextbox(
            log_card,
            font=ctk.CTkFont(family="Consolas", size=12),
            wrap="word",
        )
        self.log_box.pack(fill="both", expand=True, padx=14, pady=(0, 12))

    # =========================================================================
    # Вкладка 3: Результати
    # =========================================================================

    def _build_results_tab(self) -> None:
        # KPI картки
        kpi_frame = ctk.CTkFrame(self.tab_results, fg_color="transparent")
        kpi_frame.pack(fill="x", padx=6, pady=(6, 8))
        self.kpi_vars: Dict[str, tk.StringVar] = {}
        kpi_defs = [
            ("people", "Всього в/с", "#1F6AA5"),
            ("d10", "Днів 10K", "#4472C4"),
            ("d30", "Днів 30K", "#2E75B6"),
            ("d50", "Днів 50K", "#548235"),
            ("d100", "Днів 100K", "#C55A11"),
            ("d100p", "Днів 100KP", "#7030A0"),
            ("errors", "Критичні / Помилки", "#C00000"),
        ]
        for key, title, color in kpi_defs:
            card = ctk.CTkFrame(kpi_frame, corner_radius=10)
            card.pack(side="left", fill="x", expand=True, padx=4)
            ctk.CTkLabel(
                card,
                text=title,
                font=ctk.CTkFont(family="Segoe UI", size=11),
                text_color="gray",
            ).pack(anchor="w", padx=12, pady=(8, 0))
            v = tk.StringVar(value="—")
            self.kpi_vars[key] = v
            ctk.CTkLabel(
                card,
                textvariable=v,
                font=ctk.CTkFont(family="Segoe UI", size=20, weight="bold"),
                text_color=color,
            ).pack(anchor="w", padx=12, pady=(0, 8))

        # Панель фільтрів і пошуку
        bar = ctk.CTkFrame(self.tab_results, corner_radius=10)
        bar.pack(fill="x", padx=6, pady=(0, 6))

        self.view_var = tk.StringVar(value="Зведення ДВ")
        self.view_menu = ctk.CTkOptionMenu(
            bar,
            variable=self.view_var,
            values=[
                "Зведення ДВ",
                "Помилки календаря",
                "ІНН / ПІБ / Двійники",
                "Звільнені (критично)",
                "Звільнені (наст. міс.)",
                "Статуси штатки (у наказі)",
                "СЗЧ / Алко у наказі",
                "Відриви (конфлікти)",
            ],
            width=210,
            command=lambda _v: self._refresh_table(),
        )
        self.view_menu.pack(side="left", padx=10, pady=8)

        self.search_var = tk.StringVar()
        self.search_var.trace_add("write", lambda *_: self._apply_table_filter())
        ctk.CTkEntry(
            bar,
            textvariable=self.search_var,
            placeholder_text="Пошук за ПІБ, ІНН або текстом помилки...",
            width=320,
        ).pack(side="left", padx=6, pady=8)

        self.count_lbl = ctk.CTkLabel(bar, text="Записів: 0", font=ctk.CTkFont(size=12))
        self.count_lbl.pack(side="right", padx=14)

        # Таблиця Treeview
        tbl_wrap = ctk.CTkFrame(self.tab_results, corner_radius=10)
        tbl_wrap.pack(fill="both", expand=True, padx=6, pady=(0, 6))

        self.tree = ttk.Treeview(tbl_wrap, show="headings", selectmode="browse")
        vsb = ttk.Scrollbar(tbl_wrap, orient="vertical", command=self.tree.yview)
        hsb = ttk.Scrollbar(tbl_wrap, orient="horizontal", command=self.tree.xview)
        self.tree.configure(yscrollcommand=vsb.set, xscrollcommand=hsb.set)

        self.tree.grid(row=0, column=0, sticky="nsew", padx=(6, 0), pady=(6, 0))
        vsb.grid(row=0, column=1, sticky="ns", pady=(6, 0), padx=(0, 6))
        hsb.grid(row=1, column=0, sticky="ew", padx=(6, 0), pady=(0, 6))
        tbl_wrap.grid_rowconfigure(0, weight=1)
        tbl_wrap.grid_columnconfigure(0, weight=1)

    # =========================================================================
    # Вкладка 4: Експорт
    # =========================================================================

    def _build_export_tab(self) -> None:
        scroll = ctk.CTkScrollableFrame(self.tab_export)
        scroll.pack(fill="both", expand=True, padx=4, pady=4)

        # Папка збереження
        out_card = ctk.CTkFrame(scroll, corner_radius=10)
        out_card.pack(fill="x", padx=8, pady=(6, 10))
        ctk.CTkLabel(
            out_card,
            text="Папка для збереження результатів",
            font=ctk.CTkFont(family="Segoe UI", size=14, weight="bold"),
        ).pack(anchor="w", padx=14, pady=(10, 6))

        row = ctk.CTkFrame(out_card, fg_color="transparent")
        row.pack(fill="x", padx=14, pady=(0, 12))
        self.output_dir_var = tk.StringVar(value=self.cfg.output_dir)
        ctk.CTkEntry(row, textvariable=self.output_dir_var).pack(
            side="left", fill="x", expand=True, padx=(0, 8)
        )
        ctk.CTkButton(row, text="Огляд...", width=100, command=self._browse_output_dir).pack(
            side="left", padx=(0, 8)
        )
        ctk.CTkButton(
            row,
            text="Відкрити папку",
            width=130,
            fg_color="transparent",
            border_width=1,
            text_color=("gray15", "gray85"),
            command=self._open_output_dir,
        ).pack(side="left")

        # 3 картки експорту
        cards = ctk.CTkFrame(scroll, fg_color="transparent")
        cards.pack(fill="x", padx=4, pady=(0, 10))

        self._build_export_card(
            cards,
            "1. Файл для імпорту в ГЗ",
            "Окремий аркуш «періоди» (втяжка_період_ГЗ.xlsx), повністю готовий до імпорту в ООС.",
            "Експортувати для ГЗ",
            "#1F6AA5",
            self._export_gz,
        )
        self._build_export_card(
            cards,
            "2. Повний зведений файл",
            "Усі аркуші: Зведення, Аркуш1, періоди, контроль, Звіт_помилок, штатка, сзч_алко, протоколи відривів.",
            "Експортувати повну книгу",
            "#548235",
            self._export_full,
        )
        self._build_export_card(
            cards,
            "3. Звіт помилок для ГКтА",
            "Компактний файл лише з проблемними записами (перетини, ІНН, звільнені, СЗЧ/алко, відриви).",
            "Експортувати звіт ГКтА",
            "#C55A11",
            self._export_errors,
        )

        # Адреси колонок для ГЗ
        gz_card = ctk.CTkFrame(scroll, corner_radius=10)
        gz_card.pack(fill="x", padx=8, pady=(0, 10))
        ctk.CTkLabel(
            gz_card,
            text="Адреси парних колонок для імпорту в ГЗ (шаблон 1, ІПН = B, ПІБ = A)",
            font=ctk.CTkFont(family="Segoe UI", size=14, weight="bold"),
        ).pack(anchor="w", padx=14, pady=(10, 4))
        ctk.CTkLabel(
            gz_card,
            text="Натисніть «Копіювати», щоб вставити діапазон прямо у вікно «Імпорт з Excel 100+ 30+Шпиталь».",
            font=ctk.CTkFont(size=11),
            text_color="gray",
        ).pack(anchor="w", padx=14, pady=(0, 8))

        self.gz_vars: Dict[str, tk.StringVar] = {}
        for cat, title in [
            ("30K", "30 000 штат:"),
            ("50K", "50 000 штат:"),
            ("100K", "100 000 штат:"),
            ("100KP", "ШПИТАЛЬ (100KP):"),
            ("10K", "10 000 (Дод. 1):"),
        ]:
            r = ctk.CTkFrame(gz_card, fg_color="transparent")
            r.pack(fill="x", padx=14, pady=3)
            ctk.CTkLabel(r, text=title, width=150, anchor="w", font=ctk.CTkFont(weight="bold")).pack(
                side="left"
            )
            v = tk.StringVar(value="— виконайте обробку —")
            self.gz_vars[cat] = v
            ctk.CTkEntry(r, textvariable=v, state="readonly").pack(
                side="left", fill="x", expand=True, padx=(0, 8)
            )
            ctk.CTkButton(
                r, text="Копіювати", width=100, command=lambda var=v: self._copy_to_clipboard(var.get())
            ).pack(side="left")

        ctk.CTkLabel(gz_card, text="").pack(pady=2)

    def _build_export_card(
        self, parent, title: str, desc: str, btn_text: str, color: str, cmd
    ) -> None:
        c = ctk.CTkFrame(parent, corner_radius=10)
        c.pack(side="left", fill="both", expand=True, padx=4)
        ctk.CTkLabel(
            c, text=title, font=ctk.CTkFont(family="Segoe UI", size=13, weight="bold")
        ).pack(anchor="w", padx=14, pady=(12, 4))
        ctk.CTkLabel(
            c,
            text=desc,
            font=ctk.CTkFont(family="Segoe UI", size=11),
            text_color="gray",
            wraplength=310,
            justify="left",
            anchor="w",
        ).pack(anchor="w", fill="x", padx=14, pady=(0, 12))
        ctk.CTkButton(c, text=btn_text, fg_color=color, command=cmd).pack(
            fill="x", padx=14, pady=(0, 12), side="bottom"
        )

    # =========================================================================
    # Логіка взаємодії
    # =========================================================================

    def _on_theme_change(self, choice: str) -> None:
        mapping = {"Система": "System", "Світла": "Light", "Темна": "Dark"}
        ctk.set_appearance_mode(mapping.get(choice, "System"))
        self.after(50, self._apply_treeview_style)

    def _apply_treeview_style(self) -> None:
        dark = ctk.get_appearance_mode().lower() == "dark"
        bg = "#232629" if dark else "#FFFFFF"
        fg = "#F0F0F0" if dark else "#1A1A1A"
        hdr_bg = "#1F4E78"
        hdr_fg = "#FFFFFF"
        sel_bg = "#2E75B6"

        style = ttk.Style(self)
        style.theme_use("clam")
        style.configure(
            "Treeview",
            background=bg,
            foreground=fg,
            fieldbackground=bg,
            rowheight=25,
            font=("Segoe UI", 9),
            borderwidth=0,
        )
        style.configure(
            "Treeview.Heading",
            background=hdr_bg,
            foreground=hdr_fg,
            font=("Segoe UI", 9, "bold"),
            relief="flat",
        )
        style.map("Treeview", background=[("selected", sel_bg)], foreground=[("selected", "#FFFFFF")])
        style.map("Treeview.Heading", background=[("active", "#2E75B6")])

        if dark:
            self.tree.tag_configure("crit", background="#5A2A27", foreground="#FFFFFF")
            self.tree.tag_configure("warn", background="#594A1E", foreground="#FFFFFF")
            self.tree.tag_configure("ok", background="#244028", foreground="#E8F5E9")
            self.tree.tag_configure("normal", background=bg, foreground=fg)
        else:
            self.tree.tag_configure("crit", background="#F8CBAD", foreground="#1A1A1A")
            self.tree.tag_configure("warn", background="#FFF2CC", foreground="#1A1A1A")
            self.tree.tag_configure("ok", background="#E2EFDA", foreground="#1A1A1A")
            self.tree.tag_configure("normal", background=bg, foreground=fg)

    def _browse_excel(self, var: tk.StringVar) -> None:
        path = filedialog.askopenfilename(
            title="Виберіть файл Excel",
            filetypes=[("Excel файли", "*.xlsm *.xlsx *.xls"), ("Усі файли", "*.*")],
        )
        if path:
            var.set(path)

    def _browse_output_dir(self) -> None:
        path = filedialog.askdirectory(title="Виберіть папку для збереження результатів")
        if path:
            self.output_dir_var.set(path)

    def _open_output_dir(self) -> None:
        d = self.output_dir_var.get().strip()
        if not d:
            return
        os.makedirs(d, exist_ok=True)
        try:
            os.startfile(d)  # Windows
        except Exception as exc:
            messagebox.showerror("Помилка", f"Не вдалося відкрити папку:\n{exc}")

    def _copy_to_clipboard(self, text: str) -> None:
        if not text or text.startswith("—"):
            return
        self.clipboard_clear()
        self.clipboard_append(text)
        self.update()
        messagebox.showinfo("Скопійовано", f"Діапазон скопійовано у буфер обміну:\n{text}")

    def _update_period_badge(self) -> None:
        self.period_badge.configure(text=f"Період: {self.month_var.get()}.{self.year_var.get()}")

    def _populate_config_to_ui(self) -> None:
        self.main_file_var.set(self.cfg.main_file)
        self.shtatka_file_var.set(self.cfg.shtatka_file)
        self.szch_file_var.set(self.cfg.szch_file)
        self.month_var.set(f"{self.cfg.control_month:02d}")
        self.year_var.set(str(self.cfg.control_year))
        self.dedup_var.set(self.cfg.deduplicate_identical_periods)
        self.szch_dep_var.set(self.cfg.filter_szch_only_deprive_1)
        self.szch_inact_var.set(self.cfg.filter_szch_exclude_inactive)
        self.output_dir_var.set(self.cfg.output_dir)
        self._update_period_badge()

    def _collect_config_from_ui(self) -> PipelineConfig:
        self.cfg.main_file = self.main_file_var.get().strip()
        self.cfg.shtatka_file = self.shtatka_file_var.get().strip()
        self.cfg.szch_file = self.szch_file_var.get().strip()
        self.cfg.control_month = int(self.month_var.get())
        self.cfg.control_year = int(self.year_var.get())
        self.cfg.deduplicate_identical_periods = self.dedup_var.get()
        self.cfg.filter_szch_only_deprive_1 = self.szch_dep_var.get()
        self.cfg.filter_szch_exclude_inactive = self.szch_inact_var.get()
        self.cfg.output_dir = self.output_dir_var.get().strip()

        for src, w in self._abs_widgets:
            src.enabled = w["enabled"].get()
            src.file_path = w["file_path"].get().strip()
            src.sheet_name = w["sheet_name"].get().strip()
            src.col_start = w["col_start"].get().strip().upper()
            src.col_end = w["col_end"].get().strip().upper()
            src.col_pib = w["col_pib"].get().strip().upper()
            src.col_unit = w["col_unit"].get().strip().upper()
            src.col_rank = w["col_rank"].get().strip().upper()

        return self.cfg

    def _save_settings_clicked(self) -> None:
        cfg = self._collect_config_from_ui()
        save_config(cfg)
        messagebox.showinfo("Налаштування", "Налаштування збережено у settings.json.")

    def _reset_absence_defaults(self) -> None:
        defaults = {d.key: d for d in default_absence_configs()}
        for src, w in self._abs_widgets:
            d = defaults.get(src.key)
            if not d:
                continue
            w["sheet_name"].set(d.sheet_name)
            w["col_start"].set(d.col_start)
            w["col_end"].set(d.col_end)
            w["col_pib"].set(d.col_pib)
            w["col_unit"].set(d.col_unit)
            w["col_rank"].set(d.col_rank)
            if src.key in self._AUTO_DETECT_KEYS and w["file_path"].get().strip() and os.path.exists(w["file_path"].get().strip()):
                self._auto_detect_absence_row(src, w, use_preferred_sheet=False)

    def _log(self, msg: str) -> None:
        ts = datetime.now().strftime("%H:%M:%S")
        line = f"[{ts}] {msg}\n"

        def _append():
            self.log_box.insert("end", line)
            self.log_box.see("end")
            for idx, lbl in enumerate(self._step_labels):
                prefix = f"Етап {idx + 1} "
                if msg.startswith(prefix):
                    txt = lbl.cget("text").lstrip("○●✓ ")
                    lbl.configure(text=f"✓  {txt}", text_color="#2E8B57")

        self.after(0, _append)

    def _clear_log(self) -> None:
        self.log_box.delete("1.0", "end")

    def _reset_step_badges(self) -> None:
        for lbl in self._step_labels:
            txt = lbl.cget("text").lstrip("○●✓ ")
            lbl.configure(text=f"○  {txt}", text_color=("gray15", "gray85"))

    # =========================================================================
    # Запуск обробки у фоновому потоці
    # =========================================================================

    def _start_processing(self) -> None:
        if self._is_running:
            return
        cfg = self._collect_config_from_ui()
        if not cfg.main_file or not os.path.exists(cfg.main_file):
            messagebox.showwarning("Файл не знайдено", "Оберіть дійсний робочий файл ДВ (.xlsm або .xlsx).")
            self.tabs.set("1. Файли та параметри")
            return

        save_config(cfg)
        self._is_running = True
        self.run_btn.configure(state="disabled")
        self.status_lbl.configure(text="Виконується обробка...")
        self.progress.start()
        self._reset_step_badges()
        self._clear_log()
        self.tabs.set("2. Обробка")

        thread = threading.Thread(target=self._worker_run, args=(cfg,), daemon=True)
        thread.start()

    def _worker_run(self, cfg: PipelineConfig) -> None:
        try:
            (
                records,
                twins,
                shtatka_rows,
                shtatka_headers,
                osnovne_rows,
                szch_rows,
                szch_headers,
                detected_period,
            ) = load_main_workbook(cfg.main_file, log=self._log)

            if detected_period and detected_period != (cfg.control_month, cfg.control_year):
                cfg.control_month, cfg.control_year = detected_period
                self._log(
                    f"Період контролю автоматично синхронізовано: "
                    f"{cfg.control_month:02d}.{cfg.control_year}"
                )
                self.after(0, lambda: self.month_var.set(f"{cfg.control_month:02d}"))
                self.after(0, lambda: self.year_var.set(str(cfg.control_year)))
                self.after(0, self._update_period_badge)

            if cfg.shtatka_file and os.path.exists(cfg.shtatka_file):
                shtatka_rows, shtatka_headers = load_shtatka_file(cfg.shtatka_file, log=self._log)

            if cfg.szch_file and os.path.exists(cfg.szch_file):
                szch_rows, szch_headers = load_szch_file(cfg.szch_file, log=self._log)

            absences: Dict[str, List[AbsenceRow]] = {}
            for src in cfg.absence_sources:
                if src.enabled and src.file_path:
                    absences[src.key] = load_absence_file(src, log=self._log)

            res = run_full_pipeline(
                cfg=cfg,
                records=records,
                twins_list=twins,
                shtatka_rows=shtatka_rows,
                shtatka_headers=shtatka_headers,
                osnovne_rows=osnovne_rows,
                szch_rows=szch_rows,
                szch_headers=szch_headers,
                absences_by_source=absences,
                log=self._log,
            )
            self.after(0, lambda: self._on_processing_done(res))
        except Exception as exc:
            err_msg = str(exc)
            self._log(f"ПОМИЛКА: {err_msg}")
            self.after(0, lambda: self._on_processing_error(err_msg))

    def _on_processing_done(self, res: ProcessingResult) -> None:
        self._is_running = False
        self.progress.stop()
        self.progress.set(1)
        self.run_btn.configure(state="normal")
        self.result = res
        self.status_lbl.configure(
            text=f"Завершено: {len(res.records)} в/с, помилок календаря: {len(res.calendar_error_records)}"
        )
        self._update_kpis_and_gz()
        self._refresh_table()
        self.tabs.set("3. Результати")

    def _on_processing_error(self, err_msg: str) -> None:
        self._is_running = False
        self.progress.stop()
        self.progress.set(0)
        self.run_btn.configure(state="normal")
        self.status_lbl.configure(text="Помилка обробки")
        messagebox.showerror("Помилка під час обробки", err_msg)

    # =========================================================================
    # Оновлення KPI і таблиці результатів
    # =========================================================================

    def _update_kpis_and_gz(self) -> None:
        if not self.result:
            return
        res = self.result
        totals = res.total_days_by_cat
        abs_errs = sum(
            1
            for clist in res.absence_conflicts.values()
            for cf in clist
            if cf.error_text
        )
        total_errs = (
            len(res.calendar_error_records)
            + len(res.fired_critical_rows)
            + len(res.szch_matched_rows)
            + abs_errs
        )
        self.kpi_vars["people"].set(f"{len(res.records):,}".replace(",", " "))
        self.kpi_vars["d10"].set(f"{totals['10K']:,}".replace(",", " "))
        self.kpi_vars["d30"].set(f"{totals['30K']:,}".replace(",", " "))
        self.kpi_vars["d50"].set(f"{totals['50K']:,}".replace(",", " "))
        self.kpi_vars["d100"].set(f"{totals['100K']:,}".replace(",", " "))
        self.kpi_vars["d100p"].set(f"{totals['100KP']:,}".replace(",", " "))
        self.kpi_vars["errors"].set(str(total_errs))

        for cat in GZ_CATEGORIES:
            self.gz_vars[cat].set(res.gz_ranges.get(cat, ""))

    def _refresh_table(self) -> None:
        if not self.result:
            return
        res = self.result
        view = self.view_var.get()

        cols: List[Tuple[str, str, int]] = []
        rows: List[Tuple[str, Tuple[Any, ...]]] = []

        if view == "Зведення ДВ":
            has_extra = any(res.extra_days_by_cat.values()) or bool(res.no_pay_records)
            has_sh_status = any(r.shtatka_status for r in res.records)
            cols = [
                ("pib", "ПІБ", 250),
                ("rank", "Звання", 140),
                ("inn_d", "ІНН (стройова)", 110),
                ("inn_e", "ІНН (ФЕС)", 110),
                ("d10", "10K", 50),
                ("d30", "30K", 55),
                ("d50", "50K", 55),
                ("d100", "100K", 55),
                ("d100p", "100KP", 55),
            ]
            if has_extra:
                cols.extend([
                    ("dbz", "БЗ", 50),
                    ("dinstr", "Інстр.", 55),
                ])
            cols.extend([
                ("tot", "Всього", 65),
                ("cal", "Календар", 85),
                ("ai", "Код AI", 60),
                ("twin", "Двійник", 65),
            ])
            if has_sh_status:
                cols.append(("sh_st", "Статус", 65))
            cols.append(("note", "Примітка / Колізія", 280))
            for r in res.records:
                tag = "normal"
                if r.calendar_status != "OK" or r.duplicate_alert:
                    tag = "crit"
                elif r.shtatka_status.upper() in ("СЗЧ", "200", "АРШ") and r.total_days > 0:
                    tag = "crit"
                elif not r.inn_fes or r.inn_check_note or r.is_duplicate_name > 0:
                    tag = "warn"
                np_note = f"Не виплачувати: {r.no_pay_info}" if r.no_pay_info else ""
                note = " | ".join(x for x in (r.duplicate_alert, r.inn_check_note, r.calendar_error_detail, np_note) if x)
                vals: List[Any] = [
                    r.pib, r.rank, r.inn_str, r.inn_fes,
                    r.days_by_cat.get("10K", 0) or "",
                    r.days_by_cat.get("30K", 0) or "", r.days_by_cat.get("50K", 0) or "",
                    r.days_by_cat.get("100K", 0) or "", r.days_by_cat.get("100KP", 0) or "",
                ]
                if has_extra:
                    vals.extend([
                        r.days_by_cat.get("100K_BZ", 0) or "",
                        r.days_by_cat.get("30K_INSTR", 0) or "",
                    ])
                vals.extend([
                    r.total_days, r.calendar_status, r.inn_match_code or "",
                    "ТАК" if r.is_duplicate_name > 0 else "",
                ])
                if has_sh_status:
                    vals.append(r.shtatka_status)
                vals.append(note)
                rows.append((tag, tuple(vals)))

        elif view == "Помилки календаря":
            cols = [
                ("pib", "ПІБ", 260),
                ("inn", "ІНН", 115),
                ("d10", "10K", 50),
                ("d30", "30K", 55),
                ("d50", "50K", 55),
                ("d100", "100K", 55),
                ("d100p", "100KP", 55),
                ("err", "Деталі помилки / перетину", 520),
            ]
            for r in res.calendar_error_records:
                rows.append((
                    "crit",
                    (
                        r.pib, r.inn_fes or r.inn_str,
                        r.days_by_cat["10K"] or "",
                        r.days_by_cat["30K"] or "", r.days_by_cat["50K"] or "",
                        r.days_by_cat["100K"] or "", r.days_by_cat["100KP"] or "",
                        r.calendar_error_detail,
                    ),
                ))

        elif view == "ІНН / ПІБ / Двійники":
            cols = [
                ("pib", "ПІБ", 250),
                ("inn_d", "ІНН (стройова)", 115),
                ("inn_e", "ІНН (ФЕС)", 115),
                ("ai", "Код AI", 60),
                ("twin", "Двійник", 70),
                ("dup", "Колізія ІНН (AH)", 260),
                ("note", "Примітка перевірки", 320),
            ]
            for r in res.inn_issue_records:
                tag = "crit" if (r.duplicate_alert or not r.inn_fes) else "warn"
                rows.append((
                    tag,
                    (
                        r.pib, r.inn_str, r.inn_fes, r.inn_match_code or "",
                        "ТАК" if r.is_duplicate_name > 0 else "", r.duplicate_alert, r.inn_check_note,
                    ),
                ))

        elif view in ("Звільнені (критично)", "Звільнені (наст. міс.)"):
            src_rows = (
                res.fired_critical_rows
                if view == "Звільнені (критично)"
                else res.fired_next_month_rows
            )
            tag = "crit" if view == "Звільнені (критично)" else "ok"
            cols = [
                ("pib", "ПІБ", 250),
                ("inn", "ІНН", 110),
                ("rank", "Звання", 130),
                ("fire_dt", "Дата звільн.", 100),
                ("reason", "Причина", 170),
                ("sh_st", "Статус", 75),
                ("status", "Статус у наказі (M)", 210),
                ("twin", "Двійник (L)", 110),
            ]
            for sr in src_rows:
                rows.append((
                    tag,
                    (sr.pib, sr.inn, sr.rank, sr.fire_date_raw, sr.fire_reason, sr.status, sr.order_status, sr.twin_alert),
                ))

        elif view == "Статуси штатки (у наказі)":
            cols = [
                ("sh_st", "Статус", 80),
                ("pib", "ПІБ", 250),
                ("inn", "ІНН", 110),
                ("rank", "Звання", 130),
                ("days", "Днів ДВ", 75),
                ("order", "Статус у наказі (M)", 210),
                ("fire_dt", "Дата звільн.", 100),
                ("dept", "Підрозділ", 260),
            ]
            priority = {"СЗЧ": 0, "АРШ": 1, "200": 2, "БЗВ": 3, "ПЛН": 4, "НЗ": 5}
            sorted_rows = sorted(
                res.shtatka_status_in_order_rows,
                key=lambda s: (
                    0 if s.order_total_days > 0 and s.status.upper() in ("СЗЧ", "АРШ") else 1,
                    priority.get(s.status.upper(), 9),
                    -s.order_total_days,
                    s.pib.lower(),
                ),
            )
            for sr in sorted_rows:
                st_up = sr.status.upper()
                if sr.order_total_days > 0 and st_up in ("СЗЧ", "АРШ", "200"):
                    tag = "crit"
                elif st_up in ("БЗВ", "ПЛН", "НЗ"):
                    tag = "warn"
                else:
                    tag = "normal"
                rows.append((
                    tag,
                    (
                        sr.status, sr.pib, sr.inn, sr.rank,
                        sr.order_total_days, sr.order_status, sr.fire_date_raw, sr.department,
                    ),
                ))

        elif view == "СЗЧ / Алко у наказі":
            cols = [
                ("pib", "ПІБ", 250),
                ("pos", "Посада", 170),
                ("ord", "Наказ №", 95),
                ("dt", "Дата", 95),
                ("type", "Тип догани", 200),
                ("days", "Днів", 55),
                ("res", "Результат (H)", 320),
            ]
            for zr in res.szch_matched_rows:
                rows.append((
                    "crit",
                    (
                        zr.pib, zr.position, zr.order_no or "",
                        zr.order_date or "", zr.reprimand_type,
                        zr.order_total_days or "", zr.result,
                    ),
                ))

        elif view == "Відриви (конфлікти)":
            all_cfs = [
                cf
                for cfg in res.config.absence_sources
                for cf in res.absence_conflicts.get(cfg.key, [])
            ]
            has_type = any(cf.absence_type or cf.absence_position for cf in all_cfs)
            cols = [
                ("src", "Джерело", 130),
                ("pib", "ПІБ", 220),
                ("inn", "ІНН", 105),
                ("twin", "Двійник", 85),
            ]
            if has_type:
                cols.append(("atype", "Тип", 135))
            cols.extend([
                ("err", "Помилка перетину", 350),
                ("ok", "Може бути (OK)", 280),
            ])
            if has_type:
                cols.append(("pos_unit", "Підрозділ / Посада (відрив)", 220))
            for cf in all_cfs:
                tag = "crit" if cf.error_text else "ok"
                twin_lbl = "ТАК" if cf.is_twin > 0 else ("ТЕЗКА?" if cf.is_probable_twin else "")
                vals_cf: List[Any] = [cf.source_title, cf.pib, cf.inn, twin_lbl]
                if has_type:
                    vals_cf.append(cf.absence_type)
                vals_cf.extend([cf.error_text, cf.maybe_ok_text])
                if has_type:
                    vals_cf.append(
                        " / ".join(p for p in (cf.absence_unit, cf.absence_position) if p)
                    )
                rows.append((tag, tuple(vals_cf)))

        self.tree["columns"] = [c[0] for c in cols]
        for col_id, col_title, col_w in cols:
            self.tree.heading(
                col_id, text=col_title, command=lambda cid=col_id: self._sort_tree(cid, False)
            )
            self.tree.column(col_id, width=col_w, anchor="w")

        self._current_rows = rows
        self._apply_table_filter()

    def _apply_table_filter(self) -> None:
        q = self.search_var.get().strip().lower()
        self.tree.delete(*self.tree.get_children())
        shown = 0
        for tag, vals in self._current_rows:
            if q and not any(q in str(v).lower() for v in vals):
                continue
            self.tree.insert("", "end", values=vals, tags=(tag,))
            shown += 1
        self.count_lbl.configure(text=f"Записів: {shown} / {len(self._current_rows)}")

    def _sort_tree(self, col_id: str, reverse: bool) -> None:
        items = [(self.tree.set(k, col_id), k) for k in self.tree.get_children("")]

        def _sort_key(item):
            val = item[0]
            try:
                return (0, float(val))
            except ValueError:
                return (1, str(val).lower())

        items.sort(key=_sort_key, reverse=reverse)
        for index, (_, k) in enumerate(items):
            self.tree.move(k, "", index)
        self.tree.heading(col_id, command=lambda: self._sort_tree(col_id, not reverse))

    # =========================================================================
    # Експорт файлів
    # =========================================================================

    def _ensure_result_and_dir(self) -> Optional[str]:
        if not self.result:
            messagebox.showinfo("Немає даних", "Спочатку запустіть обробку на вкладці «2. Обробка».")
            return None
        out_dir = self.output_dir_var.get().strip() or str(Path(get_app_dir()) / "Output")
        os.makedirs(out_dir, exist_ok=True)
        self.cfg.output_dir = out_dir
        save_config(self.cfg)
        return out_dir

    def _export_gz(self) -> None:
        out_dir = self._ensure_result_and_dir()
        if not out_dir:
            return
        m, y = self.result.config.control_month, self.result.config.control_year
        path = os.path.join(out_dir, f"втяжка_період_{m:02d}_{y}.xlsx")
        try:
            export_gz_import_file(self.result, path)
            messagebox.showinfo("Експорт завершено", f"Файл для імпорту в ГЗ збережено:\n{path}")
        except Exception as exc:
            messagebox.showerror("Помилка експорту", str(exc))

    def _export_full(self) -> None:
        out_dir = self._ensure_result_and_dir()
        if not out_dir:
            return
        m, y = self.result.config.control_month, self.result.config.control_year
        path = os.path.join(out_dir, f"ДВ_{m:02d}_{y}_зведений_результат.xlsx")
        try:
            export_full_workbook(self.result, path)
            messagebox.showinfo("Експорт завершено", f"Повну зведену книгу збережено:\n{path}")
        except Exception as exc:
            messagebox.showerror("Помилка експорту", str(exc))

    def _export_errors(self) -> None:
        out_dir = self._ensure_result_and_dir()
        if not out_dir:
            return
        m, y = self.result.config.control_month, self.result.config.control_year
        path = os.path.join(out_dir, f"Звіт_помилок_ГКтА_{m:02d}_{y}.xlsx")
        try:
            export_errors_report(self.result, path)
            messagebox.showinfo("Експорт завершено", f"Звіт помилок для ГКтА збережено:\n{path}")
        except Exception as exc:
            messagebox.showerror("Помилка експорту", str(exc))


def launch_app() -> None:
    app = DVApp()
    app.mainloop()
