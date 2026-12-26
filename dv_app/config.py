"""Збереження та завантаження налаштувань програми (`settings.json`)."""

from __future__ import annotations

import json
import os
import sys
from dataclasses import asdict, fields
from typing import Optional

from .models import AbsenceSourceConfig, PipelineConfig, default_absence_configs


CONFIG_FILENAME = "settings.json"


def get_app_dir() -> str:
    """Повертає каталог програми (поруч з .exe у зібраному вигляді або корінь проєкту)."""
    if getattr(sys, "frozen", False):
        return os.path.dirname(os.path.abspath(sys.executable))
    return os.path.dirname(os.path.dirname(os.path.abspath(__file__)))


def get_resource_path(*parts: str) -> str:
    """Повертає шлях до вбудованого ресурсу (працює і в режимі PyInstaller)."""
    base_dir = getattr(sys, "_MEIPASS", None) or os.path.dirname(
        os.path.dirname(os.path.abspath(__file__))
    )
    return os.path.join(base_dir, *parts)


def _default_config_path() -> str:
    return os.path.join(get_app_dir(), CONFIG_FILENAME)


_LEGACY_VACATION_KEYS = ("vidp_shorichna", "vidp_simeyni", "vidp_likuvannya")


def _migrate_legacy_vacation_sources(sources: list[AbsenceSourceConfig]) -> list[AbsenceSourceConfig]:
    """Об'єднує старі 3 рядки відпусток із settings.json в один рядок «Відпустки»."""
    if any(s.key == "vidpustky" for s in sources):
        return [s for s in sources if s.key not in _LEGACY_VACATION_KEYS]

    legacy = [s for s in sources if s.key in _LEGACY_VACATION_KEYS]
    if not legacy:
        return sources

    default_vac = next(d for d in default_absence_configs() if d.key == "vidpustky")
    picked = (
        next((s for s in legacy if s.enabled and s.file_path), None)
        or next((s for s in legacy if s.file_path), None)
        or legacy[0]
    )
    unified = AbsenceSourceConfig(
        key="vidpustky",
        title="Відпустки",
        file_path=picked.file_path,
        sheet_name=picked.sheet_name or default_vac.sheet_name,
        fallback_sheet_names=list(default_vac.fallback_sheet_names),
        col_start=picked.col_start or default_vac.col_start,
        col_end=picked.col_end or default_vac.col_end,
        col_pib=picked.col_pib or default_vac.col_pib,
        col_unit=picked.col_unit or default_vac.col_unit,
        col_rank=picked.col_rank or default_vac.col_rank,
        allow_on_100kp=False,
        allow_on_10k=False,
        protocol_sheet_name=default_vac.protocol_sheet_name,
        enabled=any(s.enabled for s in legacy),
    )

    migrated: list[AbsenceSourceConfig] = []
    inserted = False
    for s in sources:
        if s.key in _LEGACY_VACATION_KEYS:
            if not inserted:
                migrated.append(unified)
                inserted = True
        else:
            migrated.append(s)
    return migrated


def load_config(path: Optional[str] = None) -> PipelineConfig:
    cfg_path = path or _default_config_path()
    if not os.path.exists(cfg_path):
        return PipelineConfig()
    try:
        with open(cfg_path, "r", encoding="utf-8") as f:
            data = json.load(f)
        raw_abs = data.pop("absence_sources", None)
        pc_fields = {f.name for f in fields(PipelineConfig)}
        abs_fields = {f.name for f in fields(AbsenceSourceConfig)}
        cfg = PipelineConfig(**{k: v for k, v in data.items() if k in pc_fields})
        if raw_abs and isinstance(raw_abs, list):
            loaded = []
            for item in raw_abs:
                loaded.append(
                    AbsenceSourceConfig(
                        **{k: v for k, v in item.items() if k in abs_fields}
                    )
                )
            cfg.absence_sources = _migrate_legacy_vacation_sources(loaded)
        else:
            cfg.absence_sources = default_absence_configs()
        return cfg
    except Exception:
        return PipelineConfig()


def save_config(cfg: PipelineConfig, path: Optional[str] = None) -> None:
    cfg_path = path or _default_config_path()
    with open(cfg_path, "w", encoding="utf-8") as f:
        json.dump(asdict(cfg), f, ensure_ascii=False, indent=2)
