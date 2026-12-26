"""Точка входу програми «ОСНОВНА ДВ — Зведення та перевірка таблиць»."""

import io
import os
import sys

# У віконному режимі PyInstaller (--windowed) sys.stdout та sys.stderr дорівнюють None.
# customtkinter пише попередження через sys.stderr.write(), що без цієї заглушки
# спричиняє AttributeError при старті (якщо реєстрація системного шрифту недоступна).
def _ensure_std_streams() -> None:
    if sys.stdout is None:
        try:
            sys.stdout = open(os.devnull, "w", encoding="utf-8")
        except Exception:
            sys.stdout = io.StringIO()
    if sys.stderr is None:
        try:
            sys.stderr = open(os.devnull, "w", encoding="utf-8")
        except Exception:
            sys.stderr = io.StringIO()


_ensure_std_streams()

from dv_app.gui import launch_app  # noqa: E402


if __name__ == "__main__":
    launch_app()
