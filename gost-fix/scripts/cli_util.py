#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Общие мелочи для командной строки."""
from __future__ import annotations

import sys


def utf8_console() -> None:
    """Вывод в UTF-8: в Windows консоль и перенаправленный вывод по умолчанию в cp1251/cp866, и символы
    вроде «→», «≥», «—» в отчётах приводят к UnicodeEncodeError."""
    for s in (sys.stdout, sys.stderr):
        try:
            s.reconfigure(encoding="utf-8", errors="replace")
        except Exception:
            pass
