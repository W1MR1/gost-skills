#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Проверка готового .docx на соответствие профилю ГОСТ.

    python gost_validator.py doc.docx --standard 7.32 [--set margin_left_mm=25] [--json] [--out report.md]

Правило конфликтов: ожидания берутся из профиля (ГОСТ + переопределения пользователя). Параметры, заданные
пользователем в отличие от ГОСТ, не считаются ошибками, но выводятся отдельным списком «Заявленные отклонения».
Уровни: error - нарушение требования стандарта; warning - вероятное нарушение / плохая практика;
info - нельзя проверить автоматически или рекомендация.
"""
from __future__ import annotations

import argparse
import json
import os
import re
import sys
from collections import Counter, defaultdict
from dataclasses import dataclass, field, asdict

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

from docx import Document  # noqa: E402
from docx.oxml.ns import qn  # noqa: E402

import docx_inspect as di  # noqa: E402
from gost_profiles import get_profile, russian_letters_for_lists, RANGES, MIN_ONLY, ALLOWED_VALUES, Profile  # noqa: E402

try:
    from biblio import lint_record_text  # noqa: E402
except Exception:  # pragma: no cover
    lint_record_text = lambda s: []  # noqa: E731

SEV_ORDER = {"error": 0, "warning": 1, "info": 2}
FORBIDDEN_APP_LETTERS = set("ЁЗЙОЧЬЫЪ")
LIST_FORBIDDEN_LETTERS = set("ёзйочъыь")
MONTHS = "января|февраля|марта|апреля|мая|июня|июля|августа|сентября|октября|ноября|декабря"

# Пункты стандартов по кодам замечаний (сверено с текстами стандартов на 2026-10-16).
# Ключи: код замечания -> {профиль: пункт}. Если для профиля нет записи, берётся ГОСТ 7.32 «по аналогии».
CL: dict[str, dict[str, str]] = {
    "PAGE_NUM_FIRST": {"7.32": "ГОСТ 7.32 п. 6.3.2: титульный лист входит в нумерацию, номер на нём не проставляют"},
    "COLOR": {"7.32": "ГОСТ 7.32 п. 6.1.1: цвет шрифта чёрный"},
    "BODY_BOLD": {"7.32": "ГОСТ 7.32 п. 6.1.1: полужирный шрифт - только для заголовков"},
    "FIRST_INDENT": {"7.32": "ГОСТ 7.32 п. 6.1.1: абзацный отступ 1,25 см, одинаковый по всему тексту",
                     "2.105": "ГОСТ Р 2.105 п. 5.1.4: абзацный отступ - пять знаков (12,5-17 мм), одинаковый по документу",
                     "7.0.97": "ГОСТ Р 7.0.97 - абзацный отступ 1,25 см"},
    "LEADING_SPACES": {"7.32": "ГОСТ 7.32 п. 6.1.1: абзацный отступ задаётся форматом абзаца (1,25 см), а не пробелами"},
    "EMPTY_PARAGRAPHS": {"7.32": "ГОСТ 7.32: интервалы задаёт форматирование; пустая строка предусмотрена только до и после формул (п. 6.8.1)"},
    "HEADING_PERIOD": {"7.32": "ГОСТ 7.32 пп. 6.2.1, 6.2.3: без точки в конце", "2.105": "ГОСТ Р 2.105 п. 6.6.2: без точки в конце",
                       "19.106": "ГОСТ 19.106 п. 2.1.7: точку в конце заголовка не ставят"},
    "HEADING_ALIGN": {"7.32": "ГОСТ 7.32 п. 6.2.1: структурные элементы - в середине строки; п. 6.2.3: разделы - с абзацного отступа",
                      "19.106": "ГОСТ 19.106 п. 2.1.7: заголовки разделов - симметрично границам текста; подразделов - с абзаца"},
    "HEADING_BOLD": {"7.32": "ГОСТ 7.32 пп. 6.1.1, 6.2.3: заголовки - полужирным", "2.105": "ГОСТ Р 2.105 п. 6.6.2: заголовки - полужирным шрифтом"},
    "HEADING_CAPS": {"7.32": "ГОСТ 7.32 п. 6.2.1: заголовки структурных элементов - прописными буквами",
                     "19.106": "ГОСТ 19.106 п. 2.1.7: заголовки разделов - прописными буквами"},
    "HEADING_UNDERLINE": {"7.32": "ГОСТ 7.32 пп. 6.2.1, 6.2.3: не подчёркивая; п. 6.2.4: переносы слов в заголовках не допускаются"},
    "HEADING_PAGE_BREAK": {"7.32": "ГОСТ 7.32 п. 6.2.1: каждый структурный элемент и каждый раздел начинают с новой страницы",
                           "2.105": "ГОСТ Р 2.105 п. 6.6.5: каждый раздел рекомендуется начинать с нового листа",
                           "19.106": "ГОСТ 19.106 п. 2.1.7: каждый раздел рекомендуется начинать с нового листа"},
    "HEADING_NUM_PERIOD": {"7.32": "ГОСТ 7.32 п. 6.4.1: номера разделов - арабскими цифрами без точки", "2.105": "ГОСТ Р 2.105 п. 6.5.4: номера без точки",
                           "19.106": "ГОСТ 19.106 п. 2.1.9: нумеруют арабскими цифрами с точкой"},
    "HEADING_NUM_FMT": {"7.32": "ГОСТ 7.32 п. 6.4.1: нумерация арабскими цифрами"},
    "HEADING_NO_NUM": {"7.32": "ГОСТ 7.32 п. 6.4.1: разделы имеют порядковые номера"},
    "STRUCT_NUMBERED": {"7.32": "ГОСТ 7.32 п. 6.2.1: структурные элементы не нумеруются"},
    "NO_SECTIONS": {"7.32": "ГОСТ 7.32 п. 6.2.2: основную часть делят на разделы и подразделы"},
    "FIG_DASH": {"7.32": "ГОСТ 7.32 п. 6.5.7: «Рисунок N — Наименование»", "2.105": "ГОСТ Р 2.105 п. 6.9.4: «Рисунок 1 - Детали прибора»"},
    "FIG_PERIOD": {"7.32": "ГОСТ 7.32 пп. 6.5.7, 6.5.8: без точки в конце"},
    "FIG_POSITION": {"7.32": "ГОСТ 7.32 п. 6.5.7: слово «Рисунок», номер и наименование - под рисунком по центру",
                     "2.105": "ГОСТ Р 2.105 п. 6.9.4: наименование - после пояснительных данных (под рисунком)"},
    "FIG_ALIGN": {"7.32": "ГОСТ 7.32 п. 6.5.7: по центру под рисунком"},
    "FIG_NO_CAPTION": {"7.32": "ГОСТ 7.32 пп. 6.5.4, 6.5.7: иллюстрации нумеруют; наименование при необходимости"},
    "FIG_NOT_REFERENCED": {"7.32": "ГОСТ 7.32 п. 6.5.1: на все иллюстрации должны быть ссылки", "2.105": "ГОСТ Р 2.105 п. 6.9.1: на графический материал даются ссылки"},
    "FIG_SEQ": {"7.32": "ГОСТ 7.32 пп. 6.5.4-6.5.6: сквозная нумерация (в приложении - с буквой, допускается по разделам)",
                "19.106": "ГОСТ 19.106 п. 2.3.1: в пределах документа; в приложениях - в пределах каждого приложения"},
    "TBL_SEQ": {"7.32": "ГОСТ 7.32 п. 6.6.4: сквозная нумерация (в приложении - с буквой, допускается по разделам)", "2.105": "ГОСТ Р 2.105 п. 6.8.2"},
    "TBL_DASH": {"7.32": "ГОСТ 7.32 п. 6.6.3: «Таблица N — Наименование таблицы»"},
    "TBL_PERIOD": {"7.32": "ГОСТ 7.32 п. 6.6.3: наименование без точки в конце"},
    "TBL_CAP_ALIGN": {"7.32": "ГОСТ 7.32 п. 6.6.3: наименование над таблицей слева, без абзацного отступа"},
    "TBL_NO_CAPTION": {"7.32": "ГОСТ 7.32 пп. 6.6.2-6.6.3: таблицы нумеруют; наименование отражает содержание"},
    "TBL_NOT_REFERENCED": {"7.32": "ГОСТ 7.32 п. 6.6.2: на все таблицы должны быть ссылки", "2.105": "ГОСТ Р 2.105 п. 6.8.3"},
    "TBL_BORDERS": {"7.32": "ГОСТ 7.32 п. 6.6.6: таблицы ограничивают линиями слева, справа, сверху и снизу",
                    "2.105": "ГОСТ Р 2.105 п. 6.8.5: таблицы слева, справа и снизу, как правило, ограничивают линиями"},
    "TBL_FONT": {"7.32": "ГОСТ 7.32 п. 6.6.7: в таблице допускается шрифт меньше, чем в тексте"},
    "TBL_HEADER_REPEAT": {"7.32": "ГОСТ 7.32 п. 6.6.3: при переносе часть таблицы подписывают «Продолжение таблицы N» (повтор шапки - рекомендация)"},
    "TBL_WIDTH": {"7.32": "ГОСТ 7.32 п. 6.1.1: поля 30/15/20/20 мм - таблица не должна выходить за поля"},
    "LIST_DASH": {"7.32": "ГОСТ 7.32 п. 6.4.6: перед элементом перечисления - тире", "2.105": "ГОСТ Р 2.105 п. 6.7.2: перед позицией перечисления - дефис",
                  "19.106": "ГОСТ 19.106 п. 2.1.6: перечисления - арабские цифры со скобкой; допускается дефис"},
    "LIST_BULLET": {"7.32": "ГОСТ 7.32 п. 6.4.6: перед элементом перечисления - тире", "2.105": "ГОСТ Р 2.105 п. 6.7.2: дефис"},
    "LIST_AUTO_BULLET": {"7.32": "ГОСТ 7.32 п. 6.4.6: тире", "2.105": "ГОСТ Р 2.105 п. 6.7.2: дефис"},
    "LIST_LETTER": {"7.32": "ГОСТ 7.32 п. 6.4.6: буквы а), б)... кроме ё, з, й, о, ч, ъ, ы, ь"},
    "LIST_END": {"7.32": "ГОСТ 7.32 п. 6.4.6 (примеры): простые элементы - запятая, сложные - точка с запятой, последний - точка"},
    "LIST_MID_PERIOD": {"7.32": "ГОСТ 7.32 п. 6.4.6: простые перечисления отделяются запятой, сложные - точкой с запятой"},
    "APP_ALIGN": {"7.32": "ГОСТ 7.32 п. 6.17.3: слово «ПРИЛОЖЕНИЕ» - в центре верхней части страницы",
                  "2.105": "ГОСТ Р 2.105 п. 6.3.4: наверху посередине страницы", "19.106": "ГОСТ 19.106: заголовок приложения - у правого поля (форма приложения)"},
    "APP_NUM_STYLE": {"7.32": "ГОСТ 7.32 п. 6.17.4: прописные буквы кириллицы (кроме Ё, З, Й, О, Ч, Ъ, Ы, Ь)", "2.105": "ГОСТ Р 2.105 п. 6.3.5",
                      "19.106": "ГОСТ 19.106 п. 2.9.2: приложения нумеруют арабскими цифрами"},
    "APP_LETTER": {"7.32": "ГОСТ 7.32 п. 6.17.4: кроме Ё, З, Й, О, Ч, Ъ, Ы, Ь", "2.105": "ГОСТ Р 2.105 п. 6.3.5"},
    "APP_PAGE_BREAK": {"7.32": "ГОСТ 7.32 п. 6.17.3: каждое приложение - с новой страницы", "2.105": "ГОСТ Р 2.105 п. 6.3.4"},
    "APP_NOT_REFERENCED": {"7.32": "ГОСТ 7.32 п. 6.17.2: на все приложения должны быть ссылки", "2.105": "ГОСТ Р 2.105 п. 6.3.3"},
    "NO_SOURCES": {"7.32": "ГОСТ 7.32 п. 5.10: «СПИСОК ИСПОЛЬЗОВАННЫХ ИСТОЧНИКОВ»", "2.105": "ГОСТ Р 2.105 п. 6.4: «Библиография»"},
    "SRC_NOT_NUMBERED": {"7.32": "ГОСТ 7.32 п. 6.16: источники нумеруют арабскими цифрами с точкой"},
    "SRC_SEQ": {"7.32": "ГОСТ 7.32 п. 6.16"},
    "SRC_REF_OUT": {"7.32": "ГОСТ 7.32 п. 6.9.1: номер ссылки соответствует номеру источника в списке"},
    "SRC_UNUSED": {"7.32": "ГОСТ 7.32 п. 6.9.1: рекомендуется ссылаться на использованные источники"},
    "SRC_ORDER": {"7.32": "ГОСТ 7.32 п. 6.16: в порядке появления ссылок в тексте"},
    "SRC_NO_CITATIONS": {"7.32": "ГОСТ 7.32 п. 6.9.1; ГОСТ Р 7.0.5-2008: ссылки в квадратных скобках"},
    "NO_TOC": {"7.32": "ГОСТ 7.32 пп. 5.4.1, 5.4.3: содержание обязательно (кроме отчёта до 10 страниц)", "2.105": "ГОСТ Р 2.105 п. 6.2.1: содержание - в документе большого объёма",
               "19.106": "ГОСТ 19.106 пп. 1.6, 2.1.4: лист содержания - после аннотации"},
    "MANY_FONTS": {"7.32": "ГОСТ 7.32 п. 6.1.1: единая гарнитура основного текста", "2.105": "ГОСТ Р 2.105 п. 5.1.1: разные гарнитуры не рекомендуются"},
    "HYPHEN_AS_DASH": {"7.32": "ГОСТ 7.32 п. 6.5.7 и др.: тире, а не дефис"},
    "PAGE_SIZE": {"7.32": "ГОСТ 7.32 п. 6.1.1: формат А4 (допускается А3)", "19.106": "ГОСТ 19.106 п. 1.5: листы А4 (допускается А3)",
                  "7.0.97": "ГОСТ Р 7.0.97 п. 6.1: бумага А4 или А5"},
    "PAGE_NUM_POS": {"7.32": "ГОСТ 7.32 п. 6.3.1: номер - в центре нижней части листа",
                     "19.106": "ГОСТ 19.106 п. 2.1.2, форма 1: номер страницы - в верхней части листа",
                     "7.0.97": "ГОСТ Р 7.0.97 п. 3.2: посередине верхнего поля, 10 мм от верхнего края"},
    "PAGE_NUM_ALIGN": {"7.32": "ГОСТ 7.32 п. 6.3.1: номер - в центре", "7.0.97": "ГОСТ Р 7.0.97 п. 3.2: посередине верхнего поля"},
    "PAGE_NUM_MISSING": {"7.32": "ГОСТ 7.32 п. 6.3.1: страницы нумеруют арабскими цифрами", "7.0.97": "ГОСТ Р 7.0.97 п. 3.2: вторую и последующие страницы нумеруют",
                         "2.105": "ГОСТ Р 2.105 п. 6.5.10: нумерация страниц сквозная", "19.106": "ГОСТ 19.106 п. 2.1.2: поле 1 - порядковый номер страницы"},
    "LINE_SPACING": {"7.32": "ГОСТ 7.32 п. 6.1.1: через полтора интервала", "2.105": "ГОСТ Р 2.105 п. 5.1.2: полуторный (допускается двойной)",
                     "19.106": "ГОСТ 19.106 п. 1.2: два интервала, допускается один или полтора", "7.0.97": "ГОСТ Р 7.0.97 п. 3.4: 1-1,5 интервала"},
    "FONT_SIZE": {"7.32": "ГОСТ 7.32 п. 6.1.1: не менее 12 пт", "2.105": "ГОСТ Р 2.105 п. 5.1.1: 14 (допускается 13 и 11)",
                  "7.0.97": "ГОСТ Р 7.0.97 п. 3.3: рекомендуются 12, 13, 14"},
    "FONT_NAME": {"7.32": "ГОСТ 7.32 п. 6.1.1: рекомендуется Times New Roman", "2.105": "ГОСТ Р 2.105 п. 5.1.1: Times New Roman или Arial",
                  "7.0.97": "ГОСТ Р 7.0.97 п. 3.3: гарнитуру устанавливает организация"},
    "ALIGNMENT": {"7.0.97": "ГОСТ Р 7.0.97 п. 3.5: текст выравнивается по ширине"},
    "HEADING_SIZE": {"2.105": "ГОСТ Р 2.105 п. 6.6.2: заголовки разделов - увеличенным шрифтом; подразделов - меньше, чем разделов"},
    "STRUCT_ORDER": {"7.32": "ГОСТ 7.32 разд. 4: список использованных источников - перед приложениями",
                     "2.105": "ГОСТ Р 2.105 пп. 6.1.1, 6.4.2: «Библиография» - после приложений, перед листом регистрации изменений",
                     "19.106": "ГОСТ 19.106 п. 1.6: перечень ссылочных документов - после приложений"},
    "TOC_LEADER": {"7.32": "ГОСТ 7.32 пп. 5.4.1, 6.13: номер страницы соединяют с наименованием отточием",
                   "2.105": "ГОСТ Р 2.105 п. 6.2.2: после заголовка ставят отточие, затем номер страницы"},
    "TBL_HEADER_LINE": {"2.105": "ГОСТ Р 2.105 п. 6.8.5: головка таблицы отделяется двойной линией"},
    "TBL_ROW_HEIGHT": {"2.105": "ГОСТ Р 2.105 п. 6.8.5: высота строк таблицы не менее 8 мм"},
    "TBL_NOTE_OUTSIDE": {"2.105": "ГОСТ Р 2.105 п. 6.12.3: примечание к таблице - в конце таблицы над линией её окончания"},
    "TBL_NPP": {"2.105": "ГОСТ Р 2.105 п. 6.8.8: графу «Номер по порядку» в таблицу включать не допускается"},
}


@dataclass
class Issue:
    code: str
    severity: str
    message: str
    clause: str = ""
    where: str = ""
    snippet: str = ""
    expected: str = ""
    actual: str = ""
    fixable: bool = False

    def line(self) -> str:
        parts = [f"[{self.severity}] {self.code}: {self.message}"]
        if self.expected or self.actual:
            parts.append(f"(ожидается: {self.expected or '—'}; в документе: {self.actual or '—'})")
        if self.where:
            parts.append(f"— {self.where}")
        if self.snippet:
            parts.append(f"«{self.snippet}»")
        if self.clause:
            parts.append(f"[{self.clause}]")
        return " ".join(parts)


@dataclass
class Report:
    standard: str
    profile_title: str
    file: str
    issues: list[Issue] = field(default_factory=list)
    declared_deviations: list[str] = field(default_factory=list)
    manual_checks: list[str] = field(default_factory=list)
    stats: dict = field(default_factory=dict)

    def counts(self) -> dict:
        c = Counter(i.severity for i in self.issues)
        return {"error": c.get("error", 0), "warning": c.get("warning", 0), "info": c.get("info", 0)}

    @property
    def ok(self) -> bool:
        return self.counts()["error"] == 0

    def to_dict(self) -> dict:
        return {"standard": self.standard, "profile": self.profile_title, "file": self.file,
                "counts": self.counts(), "stats": self.stats,
                "declared_deviations": self.declared_deviations,
                "issues": [asdict(i) for i in self.issues], "manual_checks": self.manual_checks}

    def to_markdown(self, max_per_code: int = 8) -> str:
        c = self.counts()
        out = [f"# Отчёт проверки по {self.profile_title}", "", f"Файл: `{os.path.basename(self.file)}`",
               f"Итог: ошибок — {c['error']}, предупреждений — {c['warning']}, замечаний — {c['info']}.", ""]
        if self.stats:
            out.append("Статистика: " + ", ".join(f"{k}: {v}" for k, v in self.stats.items()))
            out.append("")
        if self.declared_deviations:
            out.append("## Заявленные отклонения от ГОСТ (по требованиям пользователя)")
            out += [f"- {d}" for d in self.declared_deviations]
            out.append("")
        groups: dict[str, list[Issue]] = defaultdict(list)
        for i in sorted(self.issues, key=lambda x: (SEV_ORDER[x.severity], x.code)):
            groups[i.code].append(i)
        for sev, title in (("error", "Ошибки"), ("warning", "Предупреждения"), ("info", "Замечания")):
            codes = [k for k, v in groups.items() if v[0].severity == sev]
            if not codes:
                continue
            out.append(f"## {title}")
            for code in codes:
                items = groups[code]
                out.append(f"- **{code}** ({len(items)}): {items[0].message}" +
                           (f" _[{items[0].clause}]_" if items[0].clause else ""))
                for it in items[:max_per_code]:
                    extra = []
                    if it.expected or it.actual:
                        extra.append(f"ожидается {it.expected or '—'}, в документе {it.actual or '—'}")
                    if it.where:
                        extra.append(it.where)
                    if it.snippet:
                        extra.append(f"«{it.snippet}»")
                    if extra:
                        out.append(f"    - " + "; ".join(extra))
                if len(items) > max_per_code:
                    out.append(f"    - … и ещё {len(items) - max_per_code}")
            out.append("")
        if self.manual_checks:
            out.append("## Проверить вручную (автоматически не определяется)")
            out += [f"- {m}" for m in self.manual_checks]
        return "\n".join(out)


# ======================================================================================
class Validator:
    def __init__(self, path: str, standard: str = "7.32", overrides: dict | None = None):
        self.path = path
        self.doc = Document(path)
        self.profile: Profile = get_profile(standard, overrides)
        self.P = self.profile.data
        self.key = self.P["id"]
        self.unspec = set(self.profile.gost.get("unspecified", []))
        self.clauses = self.profile.gost.get("clauses", {})
        self.report = Report(self.key, self.P["title"], path)
        self.infos = di.classify_document(self.doc)
        self.body_fonts: Counter = Counter()

    # ------------------------------------------------------------------ helpers --
    def add(self, code, sev, msg, *, param=None, clause="", where="", snippet="", expected="", actual="",
            fixable=False):
        if code in CL:
            m = CL[code]
            if self.key in m:
                clause = m[self.key]
            elif "7.32" in m and not clause:
                clause = m["7.32"].replace("ГОСТ 7.32", "ГОСТ 7.32 (по аналогии)", 1)
        if not clause and param:
            clause = self.clauses.get(param, "")
        if (clause and self.key != "7.32" and clause.startswith("ГОСТ 7.32") and "по аналогии" not in clause
                and not any(x in clause for x in ("2.105", "19.106", "7.0.97", "7.0.5", "7.1-"))):
            clause = clause.replace("ГОСТ 7.32", "ГОСТ 7.32 (по аналогии)", 1)
        if len(snippet) > 70:
            snippet = snippet[:67] + "…"
        self.report.issues.append(Issue(code, sev, msg, clause, where, snippet, str(expected), str(actual), fixable))

    def is_unspec(self, param: str) -> bool:
        return param in self.unspec and param not in self.profile.overrides

    def in_range(self, param: str, val: float) -> bool:
        rng = RANGES.get(self.key, {}).get(param)
        ok = bool(rng and rng[0] - 1e-6 <= val <= rng[1] + 1e-6)
        allowed = ALLOWED_VALUES.get(self.key, {}).get(param)
        if ok and allowed:
            ok = any(abs(val - a) < 0.05 for a in allowed)
        return ok

    def loc(self, pi) -> str:
        return f"абз. {pi.index}"

    # --------------------------------------------------------------------- run --
    def run(self) -> Report:
        self.report.declared_deviations = [d.as_text() for d in self.profile.deviations]
        self.check_page()
        self.check_page_numbers()
        self.check_paragraphs()
        self.check_headings()
        self.check_heading_sequence()
        self.check_captions_and_refs()
        self.check_tables()
        self.check_lists()
        self.check_appendices()
        self.check_sources()
        self.check_structure_order()
        self.check_toc()
        self.check_formulas()
        self.check_text_quality()
        self.check_duplicates()
        self.check_document_level()
        if self.key == "7.0.97":
            self.check_office()
        self.manual()
        self.report.stats = {
            "абзацев": len(self.infos), "таблиц": len(self.doc.tables), "разделов Word": len(self.doc.sections),
            "рисунков": sum(1 for i in self.infos if i.has_drawing),
        }
        return self.report

    # ----------------------------------------------------------------- страница --
    def check_page(self):
        pg = self.P["page"]
        for s in di.section_info(self.doc):
            w, h = s["width_mm"], s["height_mm"]
            ex_w, ex_h = pg["width_mm"], pg["height_mm"]
            if s["orientation"] == "landscape":
                w, h = h, w
            if w is None or abs(w - ex_w) > 1.5 or abs(h - ex_h) > 1.5:
                self.add("PAGE_SIZE", "error", "формат страницы не A4", param=None,
                         clause="ГОСТ 7.32 п. 6.1.1; ГОСТ 19.106 п. 1.5; ГОСТ Р 7.0.97 п. 6.1 (А4/А5)", where=f"раздел {s['index'] + 1}",
                         expected=f"{ex_w}×{ex_h} мм", actual=f"{w}×{h} мм")
            for name, par in (("left", "page.margin_left_mm"), ("right", "page.margin_right_mm"),
                              ("top", "page.margin_top_mm"), ("bottom", "page.margin_bottom_mm")):
                if s["orientation"] == "landscape" and name in ("top", "bottom", "left", "right") and s["index"] > 0:
                    continue  # альбомные листы: поля ориентированы иначе, не проверяем
                if self.is_unspec(par):
                    continue
                exp = pg[par.split(".")[1]]
                act = s[f"{name}_mm"]
                if act is None:
                    continue
                if self.key in MIN_ONLY and par in MIN_ONLY[self.key]:
                    if act + 0.6 < exp:
                        self.add("MARGIN", "error", f"поле «{name}» меньше допустимого", param=par,
                                 where=f"раздел {s['index'] + 1}", expected=f"≥ {exp} мм", actual=f"{act} мм",
                                 fixable=True)
                elif abs(act - exp) > 0.6:
                    self.add("MARGIN", "error", f"поле «{name}» не соответствует профилю", param=par,
                             where=f"раздел {s['index'] + 1}", expected=f"{exp} мм", actual=f"{act} мм", fixable=True)

    def check_page_numbers(self):
        pn = self.P["page_numbers"]
        if not pn.get("enabled", True) or pn["position"] == "none":
            return
        where, al = pn["position"].split("_")
        secs = self.doc.sections
        any_field = False
        for i, s in enumerate(secs):
            f = di.header_footer_page_fields(s)
            key = "header" if where == "top" else "footer"
            other = "footer" if where == "top" else "header"
            if f[key]:
                any_field = True
                if f[key] not in (al, "in_table"):
                    self.add("PAGE_NUM_ALIGN", "error", "номер страницы выровнен не по профилю",
                             param="page_numbers.position", where=f"раздел {i + 1}", expected=al, actual=f[key],
                             fixable=True)
            elif f[other] and not f[key]:
                any_field = True
                self.add("PAGE_NUM_POS", "error", "номер страницы расположен не в той части листа",
                         param="page_numbers.position", where=f"раздел {i + 1}",
                         expected="верх" if where == "top" else "низ", actual="низ" if where == "top" else "верх",
                         fixable=True)
            if pn.get("skip_first_page", True) and i == 0:
                if not secs[0]._sectPr.find(qn("w:titlePg")) is not None and (f[key] or f[other]):
                    self.add("PAGE_NUM_FIRST", "warning", "номер выводится на первой (титульной) странице",
                             param="page_numbers.position", where="раздел 1",
                             clause="ГОСТ 7.32 п. 6.3.1: титульный лист включают в общую нумерацию, номер не ставят",
                             fixable=True)
                fk = "first_" + key
                if secs[0]._sectPr.find(qn("w:titlePg")) is not None and f[fk]:
                    self.add("PAGE_NUM_FIRST", "warning", "в колонтитуле первой страницы есть номер страницы",
                             where="раздел 1", clause="ГОСТ 7.32 п. 6.3.1", fixable=True)
        if not any_field:
            self.add("PAGE_NUM_MISSING", "error", "поле номера страницы (PAGE) не найдено в колонтитулах",
                     param="page_numbers.position", expected=pn["position"], fixable=True)

    # ---------------------------------------------------------- основной текст --
    def check_paragraphs(self):
        P = self.P
        b = P["body"]
        exp_font = P["font"]["name"]
        exp_size = P["font"]["size_pt"]
        minsz = P.get("min_font_size_pt", 12)
        reported = Counter()
        empties = []
        title_empties = []
        prev_empty = False
        in_app = False
        app_size = P["appendix"].get("text_size_pt")
        for pi in self.infos:
            p = pi.paragraph
            if pi.kind == "code":
                continue   # листинг программы: моноширинный шрифт и свои интервалы - не основной текст
            if pi.kind == "appendix_head":
                in_app = True
            elif pi.kind in ("heading_struct", "heading") and not pi.text.upper().startswith("ПРИЛОЖЕНИЕ"):
                in_app = in_app and pi.kind == "heading"  # заголовки разделов приложения остаются внутри него
            if pi.kind == "empty":
                if not pi.has_drawing and p._p.find(".//" + qn("w:sectPr")) is None \
                        and not any(br.get(qn("w:type")) == "page" for br in p._p.iter(qn("w:br"))):
                    (title_empties if pi.extra.get("title_page") else empties).append(pi.index)
                continue
            fs = di.paragraph_font_summary(self.doc, p)
            # гарнитуры
            for nm, n in fs["names"].items():
                self.body_fonts[nm] += n
            if pi.kind in ("toc",):
                continue
            # шрифт
            if not self.is_unspec("font.name") and fs["names"]:
                allowed = {exp_font}
                if self.key == "2.105":
                    allowed |= {"Arial"}
                bad = [n for n in fs["names"] if n and n not in allowed and not n.startswith(("Cambria Math", "Symbol", "Wingdings"))]
                if bad and reported["FONT_NAME"] < 50:
                    reported["FONT_NAME"] += 1
                    self.add("FONT_NAME", "error", "используется гарнитура, не предусмотренная профилем",
                             param="font.name", where=self.loc(pi), snippet=pi.text,
                             expected=" / ".join(sorted(allowed)), actual=", ".join(map(str, bad)), fixable=True)
            # размер
            for sz in fs["sizes"]:
                if sz is None:
                    continue
                if sz < minsz - 0.01 and pi.kind not in ("note",):
                    self.add("FONT_SIZE_MIN", "error", "размер шрифта меньше минимально допустимого",
                             param="font.size_pt", where=self.loc(pi), snippet=pi.text,
                             expected=f"≥ {minsz} пт", actual=f"{sz} пт", fixable=True)
                    break
            if pi.extra.get("title_page"):
                continue   # титульный лист: форма задаётся стандартом/вузом (пп. 6.10, прил. А 7.32), а не правилами текста
            if pi.kind == "body" and fs["sizes"]:
                main = max(fs["sizes"].items(), key=lambda kv: kv[1])[0]
                want = app_size if (in_app and app_size) else exp_size
                if main is not None and not self.is_unspec("font.size_pt") and abs(main - want) > 0.01 \
                        and (in_app and app_size or not self.in_range("font.size_pt", main)):
                    self.add("FONT_SIZE", "error", "размер текста приложения отличается от профиля" if (in_app and app_size)
                             else "размер основного текста отличается от профиля",
                             param="font.size_pt", where=self.loc(pi), snippet=pi.text,
                             expected=f"{want} пт", actual=f"{main} пт", fixable=True)
            # цвет, подчёркивание
            if fs["colors"]:
                self.add("COLOR", "warning", "цветной текст (по ГОСТ текст чёрный)", where=self.loc(pi),
                         snippet=pi.text, actual=",".join(sorted(fs["colors"])), fixable=True,
                         clause="ГОСТ 7.32 п. 6.1.1: текст черного цвета")
            if fs["underline_frac"] > 0.05 and pi.kind != "toc":
                self.add("UNDERLINE", "warning", "подчёркнутый текст (подчёркивание не используют для выделения)",
                         where=self.loc(pi), snippet=pi.text, fixable=True)
            if di.has_highlight(p):
                self.add("HIGHLIGHT", "warning", "текст выделен маркером/заливкой", where=self.loc(pi),
                         snippet=pi.text, fixable=True)
            if pi.kind == "body" and fs["bold_frac"] > 0.5 and not b.get("bold_allowed_in_body") and len(pi.text) > 60:
                self.add("BODY_BOLD", "warning", "абзац основного текста набран полужирным", where=self.loc(pi),
                         snippet=pi.text, fixable=True)
            # форматирование абзаца
            if pi.kind in ("body", "numbered_item", "where"):
                self._check_body_paragraph(pi, b)
            if di.manual_line_breaks(p) and pi.kind in ("body", "list_item", "numbered_item"):
                self.add("MANUAL_BREAK", "warning", "ручной перенос строки (Shift+Enter) внутри абзаца",
                         where=self.loc(pi), snippet=pi.text, fixable=True)
            raw = di.para_text_raw(p)
            if pi.kind in ("body", "list_item", "numbered_item") and (raw.startswith((" ", "\t", "  "))):
                self.add("LEADING_SPACES", "warning", "абзацный отступ или выравнивание сделаны пробелами/табуляцией",
                         where=self.loc(pi), snippet=pi.text, fixable=True,
                         clause="ГОСТ 7.32 п. 6.1.1: абзацный отступ - 1,25 см (задаётся форматом абзаца)")
            if pi.kind in ("body", "list_item", "numbered_item") and "\t" in raw and not pi.text.startswith("\t") \
                    and pi.kind == "body":
                self.add("TAB_IN_TEXT", "info", "табуляция внутри абзаца (выравнивание «на глаз»?)",
                         where=self.loc(pi), snippet=pi.text)
        if len(title_empties) > 3:
            self.add("EMPTY_TITLE", "info", f"на титульном листе {len(title_empties)} пустых строк: расположение лучше задать "
                     "интервалами (исправитель делает это сам)", fixable=True)
        # пустые абзацы
        if empties:
            runs = 0
            for a, c in zip(empties, empties[1:] + [None]):
                if c == a + 1:
                    runs += 1
            self.add("EMPTY_PARAGRAPHS", "warning" if len(empties) > 3 or runs else "info",
                     f"пустые абзацы ({len(empties)}); интервалы задают форматом абзаца, а не пустыми строками",
                     where="абз. " + ", ".join(map(str, empties[:12])) + ("…" if len(empties) > 12 else ""),
                     fixable=True, clause="ГОСТ 7.32 п. 6.1: отступы и интервалы - средствами форматирования")

    def _check_body_paragraph(self, pi, b):
        d, p = self.doc, pi.paragraph
        ls, rule = di.eff_line_spacing(d, p)
        if not self.is_unspec("body.line_spacing"):
            if rule != "auto":
                self.add("LINE_SPACING_RULE", "warning", "межстрочный интервал задан в пунктах (точно/минимум), а не множителем",
                         param="body.line_spacing", where=self.loc(pi), snippet=pi.text,
                         expected=f"множитель {b['line_spacing']}", actual=f"{ls} пт ({rule})", fixable=True)
            else:
                exp = b["line_spacing"]
                if abs(ls - exp) > 0.04 and not self.in_range("body.line_spacing", ls):
                    self.add("LINE_SPACING", "error", "межстрочный интервал не соответствует профилю",
                             param="body.line_spacing", where=self.loc(pi), snippet=pi.text,
                             expected=exp, actual=round(ls, 2), fixable=True)
        if pi.kind == "body":
            ind = di.eff_indent_cm(d, p, "first_line_indent")
            exp = b["first_line_indent_cm"]
            left = di.eff_indent_cm(d, p, "left_indent")
            requisite_line = self.key == "7.0.97" and len(pi.text) < 100 and ls <= 1.01  # реквизит: одинарный интервал, без отступа
            centered = di.eff_alignment(d, p) in ("center", "right")  # у центрированной/правой строки абзацный отступ не определён (титул, реквизиты)
            if pi.kind == "body" and not pi.has_drawing and len(pi.text) > 40 and not pi.text.isupper() and not requisite_line and not centered:
                if abs(ind - exp) > 0.06 and not self.in_range("body.first_line_indent_cm", ind):
                    self.add("FIRST_INDENT", "error", "абзацный отступ не соответствует профилю",
                             param="body.first_line_indent_cm", where=self.loc(pi), snippet=pi.text,
                             expected=f"{exp} см", actual=f"{ind} см", fixable=True)
                if left > 0.06 and not pi.has_num:
                    self.add("LEFT_INDENT", "warning", "левый отступ абзаца (текст должен начинаться от границы поля)",
                             where=self.loc(pi), snippet=pi.text, expected="0 см", actual=f"{left} см", fixable=True)
        if not self.is_unspec("body.alignment") and pi.kind == "body" and len(pi.text) > 100 and not pi.has_drawing:
            al = di.eff_alignment(d, p)
            if al != b["alignment"]:
                self.add("ALIGNMENT", "warning", "выравнивание основного текста не соответствует профилю",
                         param="body.alignment", where=self.loc(pi), snippet=pi.text, expected=b["alignment"],
                         actual=al, fixable=True)
        if self.key == "7.0.97" and len(pi.text) < 100:
            return  # короткие строки реквизитов: интервалы между реквизитами стандарт задаёт отдельно
        if len(pi.text) < 80 and di.eff_alignment(d, p) in ("center", "right") and not pi.text.endswith("."):
            return  # заголовок-подобная строка (название приложения, подпись и т. п.)
        sb = p.paragraph_format.space_before or di.eff_pf(d, p, "space_before")
        sa = p.paragraph_format.space_after or di.eff_pf(d, p, "space_after")
        prev_el = p._p.getprevious()
        after_table = prev_el is not None and prev_el.tag == qn("w:tbl")
        if p.style is not None and p.style.name == "Пояснение формулы":
            return  # расшифровка формулы: после неё - свободная строка (7.32 п. 6.8.1)
        for nm, v, exp in (("до", sb, b["space_before_pt"]), ("после", sa, b["space_after_pt"])):
            if nm == "до" and after_table and v is not None and v.pt <= self.P["table"].get("space_after_pt", 12) + 0.5:
                continue  # зазор после таблицы (его делает генератор)
            if v is not None and pi.kind == "body" and abs(v.pt - exp) > 0.5:
                self.add("PARA_SPACING", "warning", f"интервал {nm} абзаца не соответствует профилю (в Word по умолчанию 8-10 пт)",
                         where=self.loc(pi), snippet=pi.text, expected=f"{exp} пт", actual=f"{v.pt:g} пт", fixable=True)
                break

    # --------------------------------------------------------------- заголовки --
    def check_headings(self):
        P = self.P
        d = self.doc
        prev_heading_level = 0
        n_h1 = 0
        for pi in self.infos:
            if pi.kind not in ("heading", "heading_struct"):
                continue
            p = pi.paragraph
            if pi.kind == "heading_struct":
                cfg, lvl_name = P["struct_heading"], "структурного элемента"
            else:
                lvl = min(max(pi.level, 1), 3)
                cfg, lvl_name = P[f"heading{lvl}"], f"уровня {lvl}"
            txt = pi.text
            fs = di.paragraph_font_summary(d, p)
            if txt.endswith("."):
                self.add("HEADING_PERIOD", "error", f"точка в конце заголовка {lvl_name}", where=self.loc(pi),
                         snippet=txt, fixable=True, clause="ГОСТ 7.32 пп. 6.2.1, 6.2.3: точку в конце заголовка не ставят")
            if re.search(r"[-‐]\s*$", txt) or "­" in txt:
                self.add("HEADING_HYPHEN", "warning", "перенос слов в заголовке", where=self.loc(pi), snippet=txt)
            al = di.eff_alignment(d, p)
            if al != cfg["alignment"] and not (al == "justify" and cfg["alignment"] == "left"):
                self.add("HEADING_ALIGN", "error", f"выравнивание заголовка {lvl_name}",
                         where=self.loc(pi), snippet=txt, expected=cfg["alignment"], actual=al, fixable=True,
                         clause="ГОСТ 7.32 п. 6.2.1: структурные элементы - по центру; п. 6.2.3: разделы - с абзацного отступа")
            bold_ok = (fs["bold_frac"] > 0.8) == bool(cfg["bold"]) or fs["total"] == 0
            if not bold_ok:
                self.add("HEADING_BOLD", "error", f"начертание заголовка {lvl_name}",
                         where=self.loc(pi), snippet=txt, expected="полужирный" if cfg["bold"] else "обычный",
                         actual="полужирный" if fs["bold_frac"] > 0.8 else "обычный", fixable=True)
            if cfg.get("caps") and not (txt.isupper() or fs["caps"]):
                self.add("HEADING_CAPS", "error", f"заголовок {lvl_name} должен быть прописными буквами",
                         where=self.loc(pi), snippet=txt, fixable=True)
            if not cfg.get("caps") and txt.isupper() and len(txt) > 3 and pi.kind == "heading" \
                    and self.key != "2.105" and not txt.startswith("ПРИЛОЖЕНИЕ"):
                self.add("HEADING_CAPS_EXTRA", "warning", f"заголовок {lvl_name} набран прописными, профиль этого не требует",
                         where=self.loc(pi), snippet=txt, fixable=True)
            if txt and txt[0].islower():
                self.add("HEADING_LOWER", "warning", "заголовок начинается со строчной буквы", where=self.loc(pi),
                         snippet=txt, fixable=True)
            sizes = [s for s in fs["sizes"] if s]
            if sizes:
                sz = max(sizes)
                key = "struct_heading.size_pt" if pi.kind == "heading_struct" else f"heading{min(max(pi.level, 1), 2)}.size_pt"
                if not self.is_unspec(key) and abs(sz - cfg["size_pt"]) > 0.01:
                    self.add("HEADING_SIZE", "error", f"размер шрифта заголовка {lvl_name}", param=key,
                             where=self.loc(pi), snippet=txt, expected=f"{cfg['size_pt']} пт", actual=f"{sz} пт",
                             fixable=True)
            if fs["underline_frac"] > 0:
                self.add("HEADING_UNDERLINE", "error", "подчёркивание в заголовке", where=self.loc(pi), snippet=txt,
                         fixable=True, clause="ГОСТ 7.32 пп. 6.2.1, 6.2.3, 6.2.4: без подчёркивания и переносов")
            # номер раздела
            if pi.kind == "heading":
                self._check_heading_number(pi, cfg)
                if pi.level - prev_heading_level > 1 and prev_heading_level:
                    self.add("HEADING_LEVEL_SKIP", "warning", "пропущен уровень заголовков", where=self.loc(pi),
                             snippet=txt)
                prev_heading_level = pi.level
                if pi.level == 1:
                    n_h1 += 1
            else:
                if re.match(r"^\s*\d", txt):
                    self.add("STRUCT_NUMBERED", "error", "структурный элемент не нумеруют", where=self.loc(pi),
                             snippet=txt, clause="ГОСТ 7.32 п. 6.2.1: структурные элементы (СОДЕРЖАНИЕ, ВВЕДЕНИЕ и т. п.) не нумеруют")
            # новая страница
            need_break = cfg.get("page_break_before") and (pi.kind == "heading_struct" or pi.level == 1)
            if need_break and not (pi.page_break_before or di.previous_break(p)):
                is_first = pi.index == min(i.index for i in self.infos if i.kind != "empty")
                if not is_first and not (pi.kind == "heading_struct" and pi.text.upper().startswith("СОДЕРЖАНИЕ")
                                          and False):
                    self.add("HEADING_PAGE_BREAK", "warning", f"заголовок {lvl_name} должен начинаться с новой страницы",
                             where=self.loc(pi), snippet=txt, fixable=True,
                             clause="ГОСТ 7.32 п. 6.2.1: структурные элементы и разделы начинают с новой страницы")
            # interval after
            if pi.kind == "heading" and not p.paragraph_format.keep_with_next and not di.eff_pf(d, p, "keep_with_next"):
                self.add("HEADING_KEEP_NEXT", "info", "у заголовка не включено «не отрывать от следующего»",
                         where=self.loc(pi), snippet=txt, fixable=True)
        if n_h1 == 0 and self.key in ("7.32", "2.105", "19.106"):
            self.add("NO_SECTIONS", "warning", "не найдено ни одного заголовка раздела (стили Заголовок 1-3 / нумерация)",
                     clause="ГОСТ 7.32 п. 6.2.2: основную часть делят на разделы")

    def _check_heading_number(self, pi, cfg):
        hn = self.P["heading_numbering"]
        if not hn.get("enabled", True):
            return   # нумерация разделов отключена переопределением (заявленное отклонение)
        want_period = hn["trailing_period"]
        p = pi.paragraph
        lv = di.numbering_level(self.doc, p)
        numbered = pi.has_num
        if lv and lv["fmt"] == "none":
            lv, numbered = None, False   # нумерация стиля «без номера» (pandoc и др.) - заголовок фактически без номера
        m = di.RE_HNUM.match(pi.text)
        if lv and lv["fmt"] == "decimal":
            has_period = (lv["text"] or "").rstrip().endswith(".")
            if has_period != want_period:
                self.add("HEADING_NUM_PERIOD", "error",
                         "точка после номера раздела " + ("отсутствует" if want_period else "не нужна"),
                         param="heading_numbering.trailing_period", where=self.loc(pi), snippet=pi.text,
                         expected="с точкой" if want_period else "без точки",
                         actual="с точкой" if has_period else "без точки", fixable=True)
        elif lv and lv["fmt"] != "decimal":
            self.add("HEADING_NUM_FMT", "error", "нумерация заголовков должна быть арабскими цифрами",
                     where=self.loc(pi), snippet=pi.text, expected="1, 1.1 (арабские цифры)", actual=lv["fmt"],
                     clause="ГОСТ 7.32 п. 6.4.1: нумерация арабскими цифрами")
        elif m:
            if (m.group(2) == ".") != want_period:
                self.add("HEADING_NUM_PERIOD", "error",
                         "точка после номера раздела " + ("отсутствует" if want_period else "не нужна"),
                         param="heading_numbering.trailing_period", where=self.loc(pi), snippet=pi.text,
                         fixable=True)
            self.add("HEADING_MANUAL_NUM", "info", "номер раздела набран вручную (лучше — автонумерация Word)",
                     where=self.loc(pi), snippet=pi.text, fixable=True)
        else:
            if not numbered and di.RE_NAMED_HEADING.match(pi.text):
                # «Лабораторная работа № 1», «Этап 2»: своё обозначение вместо номера раздела - допустимо, если так
                # требует методичка, но по ГОСТ 7.32 п. 6.4.1 разделы нумеруют
                self.add("HEADING_NO_NUM", "info", "заголовок с собственным обозначением без номера раздела",
                         where=self.loc(pi), snippet=pi.text,
                         clause="ГОСТ 7.32 п. 6.4.1: разделы нумеруют арабскими цифрами")
            elif not numbered:
                self.add("HEADING_NO_NUM", "warning", "заголовок раздела без номера", where=self.loc(pi),
                         snippet=pi.text, clause="ГОСТ 7.32 п. 6.4.1: разделы нумеруют арабскими цифрами")

    # ---------------------------------------------------- подписи, ссылки, рисунки --
    def check_captions_and_refs(self):
        cap = self.P["caption"]
        dash = cap["dash"]
        infos = self.infos
        figs, tbls = [], []
        fig_groups, tbl_groups = defaultdict(list), defaultdict(list)
        app_idx = 0
        per_app = self.P["appendix"]["number_style"] == "digit"  # ЕСПД: нумерация в приложении своя (19.106 п. 2.3.1)
        for idx, pi in enumerate(infos):
            if pi.kind == "appendix_head":
                app_idx += 1
            if pi.kind == "caption_fig":
                m = di.RE_FIG.match(pi.text)
                if m is None:   # «Риунок 3 – …»
                    mt = di.fig_typo(pi.text)
                    self.add("FIG_WORD", "error", "опечатка в слове «Рисунок»", where=self.loc(pi), snippet=pi.text,
                             expected="Рисунок", actual=mt.group(1) if mt else pi.text[:10], fixable=True)
                    if mt is None:
                        continue
                    label, num, rest = "Рисунок", mt.group(2), "— " + mt.group(3)
                    figs.append(num)
                    fig_groups[app_idx if per_app else 0].append(num)
                    continue
                label, num, rest = m.group(1), m.group(2), m.group(3)
                figs.append(num)
                fig_groups[app_idx if per_app else 0].append(num)
                is19 = self.key == "19.106"
                want_word = "Рис." if is19 else "Рисунок"
                if label != want_word:
                    self.add("FIG_WORD", "error", "слово в подписи рисунка", where=self.loc(pi), snippet=pi.text,
                             expected=want_word, actual=label, fixable=True)
                if not is19:
                    mm = re.match(r"^\s*[  ]*([–—−\-])\s", rest + " ")
                    rest_clean = rest.strip()
                    if not rest_clean:
                        self.add("FIG_NO_TITLE", "info", "у рисунка нет наименования (допускается: «при необходимости»)",
                                 where=self.loc(pi), snippet=pi.text,
                                 clause="ГОСТ 7.32 п. 6.5.7; Р 2.105 п. 6.9.4")
                    else:
                        d0 = rest_clean[0]
                        if d0 not in "–—−-":
                            self.add("FIG_DASH", "error", "между номером и наименованием рисунка нужно тире",
                                     where=self.loc(pi), snippet=pi.text, expected=f"Рисунок N {dash} Название",
                                     fixable=True, clause=self.clauses.get("caption.dash", ""))
                        elif d0 != dash:
                            self.add("FIG_DASH", "error" if d0 == "-" else "warning", "вид тире в подписи рисунка",
                                     where=self.loc(pi),
                                     snippet=pi.text, expected=repr(dash), actual=repr(d0), param="caption.dash",
                                     fixable=True)
                        title = rest_clean.lstrip("–—−- ").strip()
                        if title.endswith("."):
                            self.add("FIG_PERIOD", "error", "точка в конце подписи рисунка", where=self.loc(pi),
                                     snippet=pi.text, fixable=True, clause="ГОСТ 7.32 п. 6.5.7: точку в конце не ставят")
                        if title and title[0].islower():
                            self.add("FIG_LOWER", "warning", "наименование рисунка начинают с прописной", where=self.loc(pi),
                                     snippet=pi.text, fixable=True)
                al = di.eff_alignment(self.doc, pi.paragraph)
                if al != cap["figure"]["alignment"]:
                    self.add("FIG_ALIGN", "error", "подпись рисунка выровнена не по профилю", where=self.loc(pi),
                             snippet=pi.text, expected=cap["figure"]["alignment"], actual=al, fixable=True)
                if idx > 0 and not (infos[idx - 1].has_drawing or infos[idx - 1].kind == "empty" and idx > 1
                                     and infos[idx - 2].has_drawing) and not is19:
                    self.add("FIG_POSITION", "warning", "подпись рисунка должна стоять под рисунком",
                             where=self.loc(pi), snippet=pi.text, clause="ГОСТ 7.32 п. 6.5.7")
            elif pi.kind == "caption_tbl":
                m = di.RE_TBL.match(pi.text)
                num, rest = m.group(1), m.group(2).strip()
                tbls.append(num)
                tbl_groups[app_idx if per_app else 0].append(num)
                if not rest:
                    self.add("TBL_NO_TITLE", "info", "у таблицы нет наименования (допускается: «при её наличии»)",
                             where=self.loc(pi), snippet=pi.text, clause="ГОСТ 7.32 п. 6.6.3; ГОСТ 19.106 п. 2.6.2")
                else:
                    d0 = rest[0]
                    if d0 not in "–—−-":
                        self.add("TBL_DASH", "error", "между номером и наименованием таблицы нужно тире",
                                 where=self.loc(pi), snippet=pi.text, expected=f"Таблица N {dash} Название",
                                 fixable=True)
                    elif d0 != dash:
                        self.add("TBL_DASH", "error" if d0 == "-" else "warning", "вид тире в названии таблицы",
                                 where=self.loc(pi),
                                 snippet=pi.text, expected=repr(dash), actual=repr(d0), param="caption.dash",
                                 fixable=True)
                    title = rest.lstrip("–—−- ").strip()
                    if title.endswith("."):
                        self.add("TBL_PERIOD", "error", "точка в конце названия таблицы", where=self.loc(pi),
                                 snippet=pi.text, fixable=True, clause="ГОСТ 7.32 п. 6.6.3")
                    if title and title[0].islower():
                        self.add("TBL_LOWER", "warning", "название таблицы начинают с прописной", where=self.loc(pi),
                                 snippet=pi.text, fixable=True)
                al = di.eff_alignment(self.doc, pi.paragraph)
                if al != cap["table"]["alignment"]:
                    self.add("TBL_CAP_ALIGN", "error", "название таблицы выровнено не по профилю", where=self.loc(pi),
                             snippet=pi.text, expected=cap["table"]["alignment"], actual=al, fixable=True,
                             clause="ГОСТ 7.32 п. 6.6.3: название — слева, без абзацного отступа")
                if di.eff_indent_cm(self.doc, pi.paragraph, "first_line_indent") > 0.06:
                    self.add("TBL_CAP_INDENT", "warning", "у названия таблицы есть абзацный отступ", where=self.loc(pi),
                             snippet=pi.text, fixable=True)
        for g in fig_groups.values():
            self._check_sequence(g, "FIG_SEQ", "Рисунок")
        for g in tbl_groups.values():
            self._check_sequence(g, "TBL_SEQ", "Таблица")
        # таблицы: перед каждой должно быть название
        body = self.doc.element.body
        prev = None
        info_by_el = {i.paragraph._p: i for i in infos}
        for ch in body.iterchildren():
            if ch.tag == qn("w:tbl"):
                pinf = info_by_el.get(prev) if prev is not None else None
                if self._is_layout_table(ch):
                    if pinf and pinf.kind in ("caption_tbl", "caption_tbl_cont"):
                        self.add("TBL_BORDERS", "warning", "у таблицы с названием нет границ (графы и строки таблицы разделяют линиями)",
                                 where=f"после абз. {pinf.index}", fixable=True,
                                 clause="ГОСТ 7.32 п. 6.6.6; ГОСТ Р 2.105 п. 6.8.5")
                    prev = ch
                    continue
                if pinf and pinf.kind == "heading_struct" and "РЕГИСТРАЦИИ ИЗМЕНЕНИЙ" in pinf.text.upper():
                    prev = ch
                    continue   # форма листа регистрации изменений (ГОСТ 2.503, 19.604) - не таблица данных
                if not pinf or pinf.kind not in ("caption_tbl", "caption_tbl_cont"):
                    # допускаем «Продолжение таблицы» и пустой абзац
                    self.add("TBL_NO_CAPTION", "warning", "перед таблицей нет названия «Таблица N — …»",
                             clause="ГОСТ 7.32 пп. 6.6.3, 6.6.4: таблицы нумеруют («Таблица N — наименование»)",
                             where=f"после абз. {pinf.index if pinf else '—'}")
            prev = ch
        # рисунки без подписи
        for idx, pi in enumerate(infos):
            if pi.has_drawing and not pi.in_table and not pi.extra.get("title_page"):
                nxt = infos[idx + 1] if idx + 1 < len(infos) else None
                nxt2 = infos[idx + 2] if idx + 2 < len(infos) else None
                if self._is_frame_anchor(pi):
                    continue
                ok = False
                for j in range(idx + 1, min(idx + 5, len(infos))):
                    q = infos[j]
                    if q.kind == "caption_fig":
                        ok = True
                        break
                    # пустая строка или подрисуночный текст (пояснительные данные) по центру
                    if q.kind == "empty" or (q.kind in ("body", "figure") and len(q.text) < 300
                                             and di.eff_alignment(self.doc, q.paragraph) == "center"):
                        continue
                    break
                if self.key == "19.106" and nxt and nxt.kind in ("body",):
                    ok = True   # 19.106 п. 2.3.1: единственную иллюстрацию допускается не нумеровать
                if not ok:
                    self.add("FIG_NO_CAPTION", "warning", "под рисунком нет подписи «Рисунок N — …»",
                             where=self.loc(pi), clause="ГОСТ 7.32 п. 6.5.7: рисунки нумеруют и подписывают")
        # ссылки (в том числе в тексте сносок)
        body_text = "\n".join(i.text for i in infos if i.kind not in ("caption_fig", "caption_tbl", "toc", "source",
                                                                        "caption_tbl_cont", "code"))
        body_text += "\n" + "\n".join(di.footnote_texts(self.doc).values())
        fig_first, fig_more = self._refs(body_text, r"(?:[Рр]исун\w*|[Рр]ис\.)")
        tbl_first, tbl_more = self._refs(body_text, r"(?:[Тт]аблиц\w*|[Тт]абл\.)")
        fig_refs, tbl_refs = fig_first | fig_more, tbl_first | tbl_more
        if self.key in ("7.32", "2.105"):
            # 7.32 пп. 6.5.1, 6.6.2; Р 2.105 пп. 6.8.3, 6.9.3: при ссылке пишут слово «рисунок» / «таблица»
            abbr = re.findall(r"(?<![А-Яа-яЁё])(?:[Рр]ис|[Тт]абл)\.\s*(?:[A-ZА-ЯЁ]\.)?\d+", body_text)
            if abbr:
                self.add("REF_ABBR", "info", "в ссылке сокращение «рис.»/«табл.»; стандарт требует слово «рисунок» / "
                         "«таблица» («в соответствии с рисунком 2», «в таблице 1»)", snippet=", ".join(abbr[:5]),
                         clause="ГОСТ 7.32 пп. 6.5.1, 6.6.2" if self.key == "7.32" else "ГОСТ Р 2.105 пп. 6.8.3, 6.9.3")
        for f in figs:
            if f not in fig_refs:
                self.add("FIG_NOT_REFERENCED", "warning", f"на рисунок {f} нет ссылки в тексте",
                         clause="ГОСТ 7.32 п. 6.5.1: на все иллюстрации должны быть ссылки")
        for t in tbls:
            if t not in tbl_refs:
                self.add("TBL_NOT_REFERENCED", "warning", f"на таблицу {t} нет ссылки в тексте",
                         clause="ГОСТ 7.32 п. 6.6.2: на все таблицы должны быть ссылки")
        # «несуществующий» - только по первому номеру ссылки: продолжение перечня («рисунок 1, 2018 г.») может
        # оказаться не номером рисунка
        for r in sorted(fig_first - set(figs)):
            self.add("FIG_REF_MISSING", "error", f"ссылка на несуществующий рисунок {r}")
        for r in sorted(tbl_first - set(tbls)):
            self.add("TBL_REF_MISSING", "error", f"ссылка на несуществующую таблицу {r}")

    _NUM = r"(?:[A-ZА-ЯЁ]\.)?\d+(?:\.\d+)?"

    @classmethod
    def _refs(cls, text: str, word_rx: str) -> tuple[set, set]:
        """Номера в ссылках «рисунок 2», «на рисунках 1 и 2», «рисунки 3–5», «таблицы А.1, А.2».
        Возвращает (первые номера ссылок, остальные номера перечней и диапазонов)."""
        first, more = set(), set()
        rx = re.compile(word_rx + r"\s*(" + cls._NUM + r"(?:\s*(?:,|\bи\b|–|—|-)\s*" + cls._NUM + r")*)")
        for m in rx.finditer(text):
            parts = re.split(r"\s*(,|\bи\b|–|—|-)\s*", m.group(1))
            nums, seps = parts[0::2], parts[1::2]
            first.add(nums[0])
            for k in range(1, len(nums)):
                more.add(nums[k])
                if seps[k - 1] in ("–", "—", "-"):
                    a = re.fullmatch(r"(.*?)(\d+)", nums[k - 1])
                    b = re.fullmatch(r"(.*?)(\d+)", nums[k])
                    if a and b and a.group(1) == b.group(1) and int(a.group(2)) < int(b.group(2)) <= int(a.group(2)) + 100:
                        more |= {f"{a.group(1)}{n}" for n in range(int(a.group(2)), int(b.group(2)) + 1)}
        return first, more

    def _is_layout_table(self, tbl_el) -> bool:
        """Служебные таблицы (подписи, перечни, рамка) - без границ. Таблица с границами - таблица данных."""
        return not self._has_borders(tbl_el)

    def _has_borders(self, tbl_el) -> bool:
        """Таблица данных: сетка (внутренние горизонтальные и вертикальные линии) либо стиль «Сетка таблицы»,
        либо большинство ячеек обведено с трёх и более сторон."""
        pr = tbl_el.find(qn("w:tblPr"))
        def live(b, side):
            e = b.find(qn(side)) if b is not None else None
            return e is not None and e.get(qn("w:val")) not in (None, "nil", "none")
        if pr is not None:
            b = pr.find(qn("w:tblBorders"))
            if b is not None and live(b, "w:insideH") and live(b, "w:insideV"):
                return True
            st = pr.find(qn("w:tblStyle"))
            if st is not None and st.get(qn("w:val")) in ("TableGrid", "a3", "Tablegrid", "TableGrid1", "af", "a5"):
                return True
            if b is not None and all(live(b, s) for s in ("w:top", "w:bottom", "w:left", "w:right")):
                return True
        cells = list(tbl_el.iter(qn("w:tc")))
        if not cells:
            return False
        good = 0
        for tc in cells:
            tb = tc.find(qn("w:tcPr") + "/" + qn("w:tcBorders"))
            if tb is not None and sum(1 for s in ("w:top", "w:bottom", "w:left", "w:right") if live(tb, s)) >= 3:
                good += 1
        return good >= max(1, len(cells) * 0.5)

    @staticmethod
    def _is_form_table(tbl_el) -> bool:
        """Бланк-форма (лист регистрации изменений), а не таблица данных."""
        prev = tbl_el.getprevious()
        txt = "".join(t.text or "" for t in prev.iter(qn("w:t"))) if prev is not None else ""
        return "РЕГИСТРАЦИИ ИЗМЕНЕНИЙ" in txt.upper()

    def _is_frame_anchor(self, pi) -> bool:
        return False

    def _check_sequence(self, nums, code, word):
        seen = set()
        last = None
        for n in nums:
            if n in seen:
                self.add(code, "error", f"повторяющийся номер: {word} {n}")
            seen.add(n)
            m = re.match(r"^(?:([A-ZА-ЯЁ])\.)?(\d+)(?:\.(\d+))?$", n)
            if not m:
                continue
            key = (m.group(1), m.group(2) if m.group(3) else None)
            val = int(m.group(3) or m.group(2))
            if last is not None and last[0] == key and val != last[1] + 1:
                self.add(code, "warning", f"нарушена сквозная нумерация: {word} {n} после номера {last[1]}")
            last = (key, val)

    # ----------------------------------------------------------------- таблицы --
    def check_tables(self):
        T = self.P["table"]
        tw_cm = (self.P["page"]["width_mm"] - self.P["page"]["margin_left_mm"] - self.P["page"]["margin_right_mm"]) / 10
        minsz = 8.0
        for n, tbl in enumerate(self.doc.tables, 1):
            if self._is_layout_table(tbl._tbl) or self._is_form_table(tbl._tbl):
                continue
            where = f"таблица {n}"
            # ширина (на альбомной странице - её область текста)
            grid = tbl._tbl.find(qn("w:tblGrid"))
            if grid is not None:
                limit = di.landscape_text_width_cm(self.doc, tbl._tbl) or tw_cm
                total = sum(int(g.get(qn("w:w"), 0)) for g in grid) / di.TWIP_PER_CM
                if total > limit + 0.3:
                    self.add("TBL_WIDTH", "error", "таблица шире области текста", where=where,
                             expected=f"≤ {limit:.1f} см", actual=f"{total:.1f} см", fixable=True,
                             clause="ГОСТ 7.32 п. 6.1.1: таблица - в пределах полей")
            # шрифт и интервалы в ячейках
            sizes, spacings, indents, aligns_hdr = Counter(), Counter(), Counter(), []
            for ri, row in enumerate(tbl.rows):
                for cell in row.cells:
                    for p in cell.paragraphs:
                        if not p.text.strip():
                            continue
                        fs = di.paragraph_font_summary(self.doc, p)
                        for s, c in fs["sizes"].items():
                            sizes[s] += c
                        ls, rule = di.eff_line_spacing(self.doc, p)
                        spacings[(round(ls, 2), rule)] += 1
                        if not re.match(r"^\s*(\d+\s+)?(Примечани|Пример)", p.text):  # примечание внутри таблицы - с отступа
                            indents[round(di.eff_indent_cm(self.doc, p, "first_line_indent"), 2)] += 1
                        if ri == 0:
                            aligns_hdr.append(di.eff_alignment(self.doc, p))
            if sizes:
                main = max(sizes.items(), key=lambda kv: kv[1])[0]
                if main and main < minsz:
                    self.add("TBL_FONT_MIN", "warning", "очень мелкий шрифт в таблице", where=where,
                             actual=f"{main} пт", expected=f"≥ {minsz} пт", fixable=True)
                if main and main > self.P["font"]["size_pt"] + 0.01:
                    self.add("TBL_FONT_BIG", "warning", "шрифт в таблице крупнее основного", where=where,
                             actual=f"{main} пт", fixable=True)
                if not self.is_unspec("table.font_size_pt") and main and abs(main - T["font_size_pt"]) > 0.01 \
                        and main <= self.P["font"]["size_pt"]:
                    self.add("TBL_FONT", "info", "размер шрифта в таблице отличается от профиля", where=where,
                             param="table.font_size_pt", expected=f"{T['font_size_pt']} пт", actual=f"{main} пт")
            if spacings:
                (ls, rule), _ = spacings.most_common(1)[0]
                if rule == "auto" and ls > 1.3 and self.key != "7.0.97":
                    self.add("TBL_SPACING", "info", "в таблице стоит полуторный интервал (обычно одинарный)",
                             where=where, expected=T["line_spacing"], actual=ls, fixable=True,
                             clause="интервал в таблицах стандарт не задаёт; одинарный - общепринятая практика")
            if indents and max(indents) > 0.06:
                self.add("TBL_INDENT", "warning", "в ячейках таблицы стоит абзацный отступ", where=where, fixable=True)
            if len(tbl.rows) > 12 and tbl.rows[0]._tr.find(qn("w:trPr")) is not None \
                    and tbl.rows[0]._tr.find(qn("w:trPr")).find(qn("w:tblHeader")) is None:
                self.add("TBL_HEADER_REPEAT", "info", "шапка длинной таблицы не повторяется на следующих страницах",
                         where=where, fixable=True, clause="ГОСТ 7.32 п. 6.6.3: при переносе - «Продолжение таблицы N» (повтор головки допустим); Р 2.105 п. 6.8.7")
            elif len(tbl.rows) > 12 and tbl.rows[0]._tr.find(qn("w:trPr")) is None:
                self.add("TBL_HEADER_REPEAT", "info", "шапка длинной таблицы не повторяется на следующих страницах",
                         where=where, fixable=True)
            self._check_table_eskd(tbl, where)

    def _check_table_eskd(self, tbl, where: str):
        """Р 2.105 п. 6.8.5, 6.8.8, 6.12.3: двойная линия под головкой, строки >= 8 мм, без графы «№ п/п»,
        примечание - внутри таблицы."""
        T = self.P["table"]
        rows = tbl.rows
        if not rows:
            return
        if T.get("header_double_line"):
            def bottom_double(tc):
                b = tc.find(qn("w:tcPr") + "/" + qn("w:tcBorders") + "/" + qn("w:bottom"))
                return b is not None and b.get(qn("w:val")) in ("double", "thinThickSmallGap", "thickThinSmallGap")
            def top_double(tc):
                b = tc.find(qn("w:tcPr") + "/" + qn("w:tcBorders") + "/" + qn("w:top"))
                return b is not None and b.get(qn("w:val")) in ("double", "thinThickSmallGap", "thickThinSmallGap")
            trs = tbl._tbl.findall(qn("w:tr"))
            k = max(di.table_header_rows(tbl._tbl), 1) - 1
            last_hdr = trs[k]
            nxt = trs[k + 1] if k + 1 < len(trs) else None
            ok = all(bottom_double(tc) for tc in last_hdr.findall(qn("w:tc"))) or \
                (nxt is not None and all(top_double(tc) for tc in nxt.findall(qn("w:tc"))))
            if not ok and len(rows) > 1:
                self.add("TBL_HEADER_LINE", "warning", "головка таблицы не отделена двойной линией", where=where,
                         fixable=True)
        mh = T.get("row_min_height_mm")
        if mh:
            low = 0
            for tr in tbl._tbl.findall(qn("w:tr")):
                trh = tr.find(qn("w:trPr") + "/" + qn("w:trHeight"))
                v = int(trh.get(qn("w:val"), 0)) if trh is not None else 0
                if v < mh * 56.69 - 5:
                    low += 1
            if low:
                self.add("TBL_ROW_HEIGHT", "warning", f"высота строк не задана не менее {mh} мм (строк: {low})",
                         where=where, fixable=True)
        if self.key == "2.105":
            first = rows[0].cells[0].text.strip().lower()
            if re.match(r"^(№\s*п\s*/?\s*п|номер по порядку|п/п)", first):
                self.add("TBL_NPP", "warning", "графа «№ п/п» в таблице не допускается (номер ставят в боковике перед "
                         "наименованием)", where=where)
        if T.get("note_inside"):
            nxt = tbl._tbl.getnext()
            info_by_el = getattr(self, "_info_by_el", None)
            if info_by_el is None:
                info_by_el = self._info_by_el = {i.paragraph._p: i for i in self.infos}
            ni = info_by_el.get(nxt) if nxt is not None else None
            if ni is not None and ni.kind == "note":
                self.add("TBL_NOTE_OUTSIDE", "info", "примечание к таблице стоит после таблицы, а не внутри неё "
                         "(над нижней линией)", where=where, snippet=ni.text)

    # -------------------------------------------------------------- перечисления --
    def check_lists(self):
        L = self.P["lists"]
        want_dash = L["dash"]
        groups, cur = [], []
        for pi in self.infos:
            if pi.kind == "list_item":
                cur.append(pi)
            else:
                if cur and pi.kind != "empty":
                    groups.append(cur)
                    cur = []
        if cur:
            groups.append(cur)
        for g in groups:
            for pi in g:
                m = di.RE_LIST.match(pi.text)
                if not m:
                    continue   # автоматический список Word: маркер проверяется ниже (LIST_AUTO_BULLET)
                mk = m.group(1)
                if mk in "-–—−" and mk != want_dash:
                    self.add("LIST_DASH", "warning", "маркер перечисления отличается от профиля",
                             param="lists.dash", where=self.loc(pi), snippet=pi.text, expected=repr(want_dash),
                             actual=repr(mk), fixable=True)
                if mk in ("•", "·"):
                    self.add("LIST_BULLET", "error", "перед элементом перечисления ставят тире, а не точку/маркер",
                             where=self.loc(pi), snippet=pi.text, fixable=True,
                             clause="ГОСТ 7.32 п. 6.4.6; Р 2.105 п. 6.7.2")
                if re.match(r"^[а-я]\)", mk) and mk[0] in LIST_FORBIDDEN_LETTERS:
                    self.add("LIST_LETTER", "error", f"буква «{mk[0]}» не используется для нумерации перечислений",
                             where=self.loc(pi), snippet=pi.text, clause="ГОСТ 7.32 п. 6.4.6: не используют ё, з, й, о, ч, ъ, ы, ь")
                if re.match(r"^[a-z]\)", mk):
                    self.add("LIST_LATIN", "warning", "для перечислений используют строчные буквы русского алфавита",
                             where=self.loc(pi), snippet=pi.text, fixable=True)
            # знаки в конце
            for i, pi in enumerate(g):
                t = pi.text.rstrip()
                last = i == len(g) - 1
                if last and not t.endswith("."):
                    self.add("LIST_END", "warning", "последний элемент перечисления должен заканчиваться точкой",
                             where=self.loc(pi), snippet=pi.text, fixable=True,
                             clause="ГОСТ 7.32 п. 6.4.6; ГОСТ Р 2.105 п. 6.7")
                if not last and t.endswith("."):
                    self.add("LIST_MID_PERIOD", "warning", "внутри перечисления точку не ставят (запятая или точка с запятой)",
                             where=self.loc(pi), snippet=pi.text, fixable=True)
        # автоматические списки Word
        for pi in self.infos:
            if pi.has_num and pi.kind not in ("heading", "heading_struct", "appendix_head", "toc", "numbered_item"):
                lv = di.numbering_level(self.doc, pi.paragraph)
                if lv and lv["fmt"] == "bullet":
                    ch = lv["text"] or ""
                    if ch not in ("-", "–", "—", "−"):
                        self.add("LIST_AUTO_BULLET", "error", "маркированный список Word с символом-точкой; нужно тире",
                                 where=self.loc(pi), snippet=pi.text, actual=repr(ch), expected=repr(want_dash),
                                 fixable=True, clause="ГОСТ 7.32 п. 6.4.6")

    # --------------------------------------------------------------- приложения --
    def check_appendices(self):
        A = self.P["appendix"]
        letters_seen = []
        for pi in self.infos:
            if pi.kind != "appendix_head":
                continue
            num = pi.number
            letters_seen.append(num)
            al = di.eff_alignment(self.doc, pi.paragraph)
            if al != A["alignment"]:
                self.add("APP_ALIGN", "error", "расположение слова «Приложение»", where=self.loc(pi), snippet=pi.text,
                         expected=A["alignment"], actual=al, fixable=True)
            word = pi.text.strip().split()[0]
            if A["word_caps"] and word != word.upper():
                self.add("APP_CASE", "error", "слово «ПРИЛОЖЕНИЕ» пишут прописными", where=self.loc(pi), snippet=pi.text,
                         fixable=True)
            if not A["word_caps"] and word != word.capitalize():
                self.add("APP_CASE", "warning", "слово «Приложение» пишут с прописной буквы", where=self.loc(pi),
                         snippet=pi.text, fixable=True)
            if not num:
                n_apps = sum(1 for i in self.infos if i.kind == "appendix_head")
                if A["number_style"] != "digit" or n_apps > 1:
                    self.add("APP_NUM_STYLE", "error", "приложение без обозначения (одно приложение обозначают "
                             + ("«ПРИЛОЖЕНИЕ А»" if A["number_style"] == "letter" else "номером, если приложений больше одного")
                             + ")", where=self.loc(pi), snippet=pi.text)
            elif A["number_style"] == "letter":
                if num.isdigit():
                    self.add("APP_NUM_STYLE", "error", "приложения обозначают заглавными буквами, а не цифрами",
                             where=self.loc(pi), snippet=pi.text, clause="ГОСТ 7.32 п. 6.17.4; Р 2.105 п. 6.3.5")
                elif num in FORBIDDEN_APP_LETTERS:
                    self.add("APP_LETTER", "error", f"буква «{num}» не используется для обозначения приложений",
                             where=self.loc(pi), snippet=pi.text,
                             clause="ГОСТ 7.32 п. 6.17.4: кроме Ё, З, Й, О, Ч, Ь, Ы, Ъ")
            else:
                if not num.isdigit():
                    self.add("APP_NUM_STYLE", "error", "приложения нумеруют арабскими цифрами", where=self.loc(pi),
                             snippet=pi.text, clause="ГОСТ 19.106 п. 2.9.2")
            if not (pi.page_break_before or di.previous_break(pi.paragraph)):
                self.add("APP_PAGE_BREAK", "warning", "каждое приложение начинают с новой страницы", where=self.loc(pi),
                         snippet=pi.text, fixable=True)
        for k, pi in enumerate(self.infos):
            if pi.kind == "appendix_title" and not pi.extra.get("status"):
                al = di.eff_alignment(self.doc, pi.paragraph)
                if al != "center":
                    self.add("APP_TITLE_ALIGN", "warning", "наименование приложения записывают по центру строки",
                             where=self.loc(pi), snippet=pi.text, expected="center", actual=al, fixable=True,
                             clause={"7.32": "ГОСТ 7.32 п. 6.17.3", "2.105": "ГОСТ Р 2.105 п. 6.3.4: заголовок симметрично тексту",
                                     "19.106": "ГОСТ 19.106 разд. 2.9: тематический заголовок симметрично тексту"}.get(self.key, ""))
        if A["number_style"] == "letter" and letters_seen:
            allowed = [c for c in A["letters"]]
            exp = allowed[:len(letters_seen)]
            real = [x for x in letters_seen if not x.isdigit()]
            if real and real != exp[:len(real)] and not set(real) & FORBIDDEN_APP_LETTERS:
                self.add("APP_SEQ", "warning", "порядок букв приложений нарушен", expected=",".join(exp[:len(real)]),
                         actual=",".join(real))
        body_text = "\n".join(i.text for i in self.infos if i.kind not in ("appendix_head", "toc"))
        for l in letters_seen:
            pat = (r"[Пп]риложени\w*\s+" + re.escape(l) + r"\b") if l else r"[Пп]риложени\w*"
            if not re.search(pat, body_text):
                self.add("APP_NOT_REFERENCED", "warning", f"на приложение {l} нет ссылки в тексте",
                         clause="ГОСТ 7.32 п. 6.17.2: на все приложения должны быть ссылки")

    # ---------------------------------------------------------------- источники --
    def check_sources(self):
        S = self.P["sources"]
        src = [i for i in self.infos if i.kind == "source"]
        head = [i for i in self.infos if i.kind == "heading_struct" and i.text.upper().rstrip(". ") in di.SOURCES_NAMES]
        if not head:
            if self.key in ("7.32", "2.105") and len(self.infos) > 40:
                self.add("NO_SOURCES", "warning", "не найден раздел со списком источников",
                         clause="ГОСТ 7.32 п. 5.10; Р 2.105 п. 6.4: «Список использованных источников» / «Библиография»")
            return
        t = head[0].text.upper().rstrip(". ")
        if self.key == "7.32" and t != "СПИСОК ИСПОЛЬЗОВАННЫХ ИСТОЧНИКОВ":
            self.add("SRC_TITLE", "info", "по ГОСТ 7.32 структурный элемент называется «Список использованных "
                     "источников» (другое название допустимо, если его требует методичка вуза)",
                     where=self.loc(head[0]), snippet=head[0].text, expected="СПИСОК ИСПОЛЬЗОВАННЫХ ИСТОЧНИКОВ",
                     clause="ГОСТ 7.32 п. 5.10")
        # в профилях ЕСКД допустимо «Библиография»
        if not src:
            self.add("SOURCES_EMPTY", "warning", "список источников пуст", where=self.loc(head[0]))
            return
        pos = 0
        auto_numbered = 0
        manual_nums = []
        for pi in src:
            lv = di.numbering_level(self.doc, pi.paragraph) if pi.has_num else None
            m = re.match(r"^\s*(\d+)\s*([.)]?)\s+", pi.text)
            body = pi.text
            if lv:
                auto_numbered += 1
                txt = lv["text"] or ""
                has_dot = txt.rstrip().endswith(".")
                want_dot = S["number_format"].endswith(".")
                if has_dot != want_dot and S["number_format"] in ("{n}.", "{n}"):
                    self.add("SRC_NUM_FORMAT", "warning", "формат номера в списке источников отличается от профиля",
                             param="sources.number_format", where=self.loc(pi), expected=S["number_format"],
                             actual=txt, fixable=True)
            elif m:
                manual_nums.append(int(m.group(1)))
                body = pi.text[m.end():]
                if (m.group(2) == ".") != S["number_format"].endswith("."):
                    self.add("SRC_NUM_FORMAT", "warning", "формат номера в списке источников отличается от профиля",
                             param="sources.number_format", where=self.loc(pi), snippet=pi.text,
                             expected=S["number_format"], actual=m.group(0).strip(), fixable=True)
            else:
                self.add("SRC_NOT_NUMBERED", "warning", "источник без номера", where=self.loc(pi), snippet=pi.text,
                         fixable=True, clause="ГОСТ 7.32 п. 6.16: источники нумеруют арабскими цифрами")
            for msg in lint_record_text(body):
                self.add("SRC_FORMAT", "warning", msg, where=self.loc(pi), snippet=pi.text,
                         clause="ГОСТ 7.1-2003, ГОСТ Р 7.0.100-2018")
        if manual_nums and manual_nums != list(range(1, len(manual_nums) + 1)):
            self.add("SRC_SEQ", "error", "номера в списке источников идут не подряд", actual=str(manual_nums[:12]))
        n_src = len(src)
        # порядок: по алфавиту или по порядку упоминания
        if S["order"] == "alphabetical":
            keys = [re.sub(r"^\s*\d+[.)]?\s+", "", i.text).lower() for i in src]
            if keys != sorted(keys):
                self.add("SRC_ORDER", "info", "список источников не в алфавитном порядке (если выбран алфавитный)",
                         clause="ГОСТ 7.32 п. 6.16")
        # ссылки [N]
        body_infos = [i for i in self.infos if i.kind not in ("source", "toc") and i.index != src[0].index
                      and not (src[0].index <= i.index <= src[-1].index)]
        cited_order = []
        notes = di.footnote_texts(self.doc)   # ссылки [N] бывают и в подстрочных сносках
        for pi in body_infos:
            cited_order.extend(self._parse_citations(di.text_with_footnotes(pi.paragraph, notes) if notes else pi.text))
        if cited_order:
            bad = sorted({n for n in cited_order if n < 1 or n > n_src})
            if bad:
                self.add("SRC_REF_OUT", "error", f"ссылки на несуществующие источники: {bad[:10]}", clause="ГОСТ 7.32 п. 6.16")
            unused = sorted(set(range(1, n_src + 1)) - set(cited_order))
            if unused:
                self.add("SRC_UNUSED", "warning", f"источники без ссылок в тексте: {unused[:15]}",
                         clause="ГОСТ 7.32 п. 6.16: на все источники должны быть ссылки")
            if S["order"] == "citation":
                first_seen = []
                for n in cited_order:
                    if n not in first_seen:
                        first_seen.append(n)
                if first_seen != sorted(first_seen):
                    self.add("SRC_ORDER", "warning", "источники пронумерованы не в порядке первого упоминания в тексте",
                             actual=str(first_seen[:12]), clause="ГОСТ 7.32 п. 6.16: в порядке появления ссылок в тексте")
        else:
            self.add("SRC_NO_CITATIONS", "warning", "в тексте нет ссылок на источники вида [N]",
                     clause="ГОСТ Р 7.0.5-2008: затекстовые ссылки в квадратных скобках")

    @staticmethod
    def _parse_citations(txt: str) -> list[int]:
        """Номера источников из затекстовых ссылок в порядке появления:
        [3], [3, с. 15], [1, 5], [1–3], [1, с. 15; 2], [1]—[4] (пример ГОСТ 7.32 п. 6.9.3)."""
        found: list[tuple[int, list[int]]] = []
        spans = []
        for m in re.finditer(r"\[(\d{1,3})\]\s*[—–-]\s*\[(\d{1,3})\]", txt):
            a, b = int(m.group(1)), int(m.group(2))
            if a < b <= a + 300:
                found.append((m.start(), list(range(a, b + 1))))
                spans.append(m.span())
        for m in re.finditer(r"\[([^\[\]]{1,160})\]", txt):
            if any(a <= m.start() < b for a, b in spans):
                continue
            inner = m.group(1)
            if not re.match(r"\s*\d", inner):
                continue
            nums: list[int] = []
            for grp in inner.split(";"):
                grp = re.split(r",?\s*(?:с\.|c\.|С\.|p\.|pp\.|стб\.|л\.)", grp)[0]
                for part in re.split(r"\s*,\s*", grp):
                    part = part.strip()
                    rng = re.fullmatch(r"(\d{1,3})\s*[–—\-]\s*(\d{1,3})", part)
                    if rng and int(rng.group(1)) <= int(rng.group(2)):
                        nums.extend(range(int(rng.group(1)), int(rng.group(2)) + 1))
                    elif re.fullmatch(r"\d{1,3}", part):
                        nums.append(int(part))
            found.append((m.start(), nums))
        out: list[int] = []
        for _, nums in sorted(found, key=lambda x: x[0]):
            out.extend(nums)
        return out

    def check_structure_order(self):
        """Место списка источников относительно приложений (7.32 - до, Р 2.105 / 19.106 - после)."""
        src_head = [i for i in self.infos if i.kind == "heading_struct" and i.text.upper().rstrip(". ") in di.SOURCES_NAMES]
        apps = [i for i in self.infos if i.kind == "appendix_head"]
        if not src_head or not apps:
            return
        si = src_head[0].index
        if self.key == "7.32" and si > apps[0].index:
            self.add("STRUCT_ORDER", "error", "список использованных источников стоит после приложений (должен - перед ними)",
                     where=self.loc(src_head[0]), snippet=src_head[0].text)
        elif self.key in ("2.105", "19.106") and si < apps[-1].index:
            self.add("STRUCT_ORDER", "warning", "список (библиография / перечень ссылочных документов) стоит перед "
                     "приложениями (должен - после них)", where=self.loc(src_head[0]), snippet=src_head[0].text)

    # -------------------------------------------------------------- содержание --
    def check_toc(self):
        toc_title = [i for i in self.infos if i.kind == "heading_struct"
                     and di.unspace(i.text).upper().rstrip(". ") in ("СОДЕРЖАНИЕ", "ОГЛАВЛЕНИЕ")]
        heads = [i for i in self.infos if i.kind in ("heading", "heading_struct") and i not in toc_title]
        has_field = di.has_toc_field(self.doc)
        if len(heads) >= 5 and not toc_title and not has_field and self.key in ("7.32", "2.105", "19.106"):
            self.add("NO_TOC", "info" if self.key == "2.105" else "warning",
                     "в документе нет содержания" + (" (для отчёта до 10 страниц допускается)" if self.key == "7.32" else
                                                     " (как правило, включают при объёме более 24 листов)" if self.key == "2.105" else ""),
                     clause="ГОСТ 7.32 пп. 5.4.1, 5.4.3")
        if toc_title:
            t = di.unspace(toc_title[0].text)
            if t.upper().rstrip(". ") == "ОГЛАВЛЕНИЕ" and self.key in ("7.32", "2.105", "19.106"):
                self.add("TOC_TITLE", "warning", "структурный элемент называется «Содержание», а не «Оглавление»",
                         where=self.loc(toc_title[0]), snippet=t, expected=self.P["toc"]["title"], fixable=True,
                         clause={"7.32": "ГОСТ 7.32 пп. 5.4.1, 6.2.1", "2.105": "ГОСТ Р 2.105 п. 6.2",
                                 "19.106": "ГОСТ 19.106 п. 2.1.4"}[self.key])
            case = self.P["toc"]["structural_case"]
            ok = (case == "upper" and t == t.upper()) or (case == "capitalize" and t == t.capitalize()) \
                 or (case == "lower" and t == t.lower() or t == t.upper() and self.key == "19.106")
            if not ok:
                self.add("TOC_TITLE", "info", "написание слова «Содержание» отличается от профиля", snippet=t,
                         expected=self.P["toc"]["title"])
            if not has_field:
                self.add("TOC_STATIC", "info", "содержание набрано вручную (не поле Word) — номера страниц не обновятся",
                         fixable=True)
            self._check_toc_stale(toc_title[0])
            if self.key in ("7.32", "2.105"):
                entries = [i for i in self.infos if i.kind == "toc" and i.text.strip()]
                no_leader = 0
                for i in entries:
                    leader = any(tab.get(qn("w:leader")) in ("dot", "middleDot") for tab in i.paragraph._p.iter(qn("w:tab"))
                                 if tab.getparent().tag == qn("w:tabs"))
                    if not leader:
                        st = i.paragraph.style
                        while st is not None and not leader:
                            pp = st.element.find(qn("w:pPr"))
                            if pp is not None:
                                leader = any(t.get(qn("w:leader")) in ("dot", "middleDot") for t in pp.iter(qn("w:tab")))
                            st = st.base_style
                    if not leader and not re.search(r"\.{4,}|…{2,}", i.text):
                        no_leader += 1
                if entries and no_leader:
                    self.add("TOC_LEADER", "warning", f"в содержании нет отточия перед номером страницы (строк: {no_leader})",
                             fixable=False)

    def _check_toc_stale(self, toc_title):
        """Поле содержания не обновлялось: в нём нет части заголовков или есть заголовки, которых уже нет."""
        entries = [i for i in self.infos if i.kind == "toc" and i.text.strip()]
        if not entries:
            return

        def norm(t):
            t = re.sub(r"[\t ]*\.{2,}[\t ]*\d+\s*$|\t\s*\d+\s*$", "", t)
            t = re.sub(r"^\s*(\d+(?:\.\d+)*\.?|[А-ЯA-Z]\.\d+)\s+", "", t)
            return re.sub(r"\s+", " ", t).strip().lower().rstrip(".")
        toc_texts = [norm(e.text) for e in entries]
        levels = self.P["toc"]["levels"]
        heads = []
        for i in self.infos:
            if i.index <= toc_title.index:
                continue   # элементы до содержания (реферат, аннотация, список исполнителей) в него не входят
            if i.kind not in ("heading", "heading_struct", "appendix_head"):
                continue
            if i.kind == "heading" and (i.level or 1) > levels:
                continue
            t = norm(di.unspace(i.text).split("\n")[0] if i.kind == "appendix_head" else di.unspace(i.text))
            if t == "лист регистрации изменений":
                continue   # служебный последний лист (ГОСТ 19.603, 2.503) - сборка в содержание его не включает
            if t:
                heads.append((i, t))
        missing = [i for i, t in heads if not any(x == t or x.startswith(t[:40]) or t.startswith(x[:40]) for x in toc_texts if x)]
        if missing and len(missing) >= max(1, len(heads) // 10):
            self.add("TOC_STALE", "warning", f"содержание устарело: нет заголовков ({len(missing)} из {len(heads)})",
                     where=", ".join(f"абз. {i.index}" for i in missing[:6]), snippet=missing[0].text,
                     fixable=True, clause="ГОСТ 7.32 п. 5.4.1: в содержании приводят все заголовки")

    def check_heading_sequence(self):
        """Ручные номера разделов идут не по порядку (1, 1.1, 1.3, 3 ...)."""
        c = [0, 0, 0, 0]
        for pi in self.infos:
            if pi.kind == "appendix_head":
                break
            if pi.kind != "heading":
                continue
            m = di.RE_HNUM.match(pi.text)
            if not m:
                continue
            parts = [int(x) for x in m.group(1).split(".")]
            lvl = len(parts)
            exp = c[:lvl - 1] + [c[lvl - 1] + 1]
            if parts != exp:
                self.add("HEADING_SEQ", "warning", "номера разделов идут не по порядку", where=self.loc(pi),
                         snippet=pi.text, expected=".".join(map(str, exp)), actual=m.group(1),
                         clause="ГОСТ 7.32 п. 6.4.1: разделы нумеруют последовательно в пределах основной части")
                return
            c = parts + [0] * (4 - lvl)

    # ---------------------------------------------------------------- повторы --
    def check_duplicates(self):
        """Повторяющиеся крупные фрагменты (вставка одного и того же текста дважды)."""
        seen: dict[str, int] = {}
        dups = []
        for pi in self.infos:
            t = re.sub(r"\s+", " ", pi.text).strip()
            if len(t) < 120 or pi.kind not in ("body", "list_item", "numbered_item"):
                continue
            if t in seen:
                dups.append((seen[t], pi.index))
            else:
                seen[t] = pi.index
        if len(dups) >= 2:
            self.add("DUPLICATE_TEXT", "warning", f"повторяющиеся абзацы ({len(dups)}): похоже, фрагмент вставлен дважды",
                     where="; ".join(f"абз. {a} = абз. {b}" for a, b in dups[:5]) + ("…" if len(dups) > 5 else ""),
                     fixable=False)

    # ---------------------------------------------------------------- формулы --
    def check_formulas(self):
        nums = []
        for i, pi in enumerate(self.infos):
            p = pi.paragraph
            if di.paragraph_has_math(p):
                m = re.search(r"\((\d+(?:\.\d+)?|[A-ZА-ЯЁ]\.\d+)\)\s*$", pi.text)
                if m:
                    nums.append(m.group(1))
        for tbl in self.doc.tables:
            if di.paragraph_has_math(tbl.rows[0].cells[0].paragraphs[0]) or "oMath" in tbl._tbl.xml[:200000]:
                for row in tbl.rows:
                    t = row.cells[-1].text.strip()
                    m = re.fullmatch(r"\((\d+(?:\.\d+)?|[A-ZА-ЯЁ]\.\d+)\)", t)
                    if m:
                        nums.append(m.group(1))
        self._check_sequence(nums, "EQ_SEQ", "Формула")
        # формулы-картинки
        for pi in self.infos:
            if pi.has_drawing and ("формул" in pi.text.lower()):
                self.add("EQ_IMAGE", "info", "формула, похоже, вставлена картинкой; используйте редактор формул Word",
                         where=self.loc(pi))

    # ------------------------------------------------------------- типографика --
    def check_text_quality(self):
        dash = self.P["caption"]["dash"]
        dbl = 0
        for pi in self.infos:
            if pi.kind in ("toc", "source", "empty", "code"):
                continue
            t = di.para_text_raw(pi.paragraph)
            if re.search(r"\S {2,}\S", t) and "__" not in t and not di.paragraph_has_math(pi.paragraph):
                dbl += 1
                if dbl <= 15:
                    self.add("DOUBLE_SPACE", "warning", "двойные пробелы", where=self.loc(pi), snippet=pi.text, fixable=True)
            if "??" in t or "Ошибка! Источник ссылки не найден" in t or "Error! Reference source not found" in t:
                self.add("UNRESOLVED_REF", "error", "неразрешённая ссылка («??» / «Ошибка! Источник ссылки не найден»)",
                         where=self.loc(pi), snippet=pi.text)
            if re.search(r"\s[-‐]\s", t) and pi.kind in ("body", "list_item", "numbered_item", "note"):
                self.add("HYPHEN_AS_DASH", "warning", "дефис вместо тире (между словами — « – » / « — »)",
                         where=self.loc(pi), snippet=pi.text, fixable=True)
            if '"' in t and pi.kind in ("body", "list_item", "numbered_item", "note", "heading", "heading_struct"):
                self.add("STRAIGHT_QUOTES", "warning", "прямые кавычки \"…\" (в русском тексте — «ёлочки», внутри — „лапки“)",
                         where=self.loc(pi), snippet=pi.text, fixable=True)
            if re.search(r"\s[,.;:!?)]", t) and not re.search(r"\.{3}", t):
                self.add("SPACE_BEFORE_PUNCT", "warning", "пробел перед знаком препинания", where=self.loc(pi),
                         snippet=pi.text, fixable=True)
            if re.search(r"[,;:][А-Яа-яA-Za-z]", t) and not re.search(r"https?://|\d[,;:]\d", t):
                self.add("NO_SPACE_AFTER_PUNCT", "info", "нет пробела после знака препинания", where=self.loc(pi), snippet=pi.text)
            if re.search(r"\d\s?(?:мм|см|км|кг|мг|%|°C|руб\.)", t) is None and re.search(r"\d(?:мм|см|кг|км)\b", t):
                self.add("NO_SPACE_UNIT", "info", "между числом и единицей измерения ставят неразрывный пробел",
                         where=self.loc(pi), snippet=pi.text, fixable=True)
            if re.search(r"(?<=\s)([А-ЯЁ])\.\s?([А-ЯЁ])\.\s?[А-ЯЁ][а-яё]+", t) and " " not in t and pi.kind == "body":
                self.add("INITIALS_NBSP", "info", "между инициалами и фамилией — неразрывный пробел", where=self.loc(pi),
                         snippet=pi.text, fixable=True)

    # -------------------------------------------------------------- документ в целом --
    def check_document_level(self):
        fonts = {k: v for k, v in self.body_fonts.items() if k and not k.startswith(("Cambria Math", "Symbol"))}
        if len(fonts) > 2:
            self.add("MANY_FONTS", "warning", "в документе больше двух гарнитур", actual=", ".join(sorted(fonts)),
                     clause="ГОСТ 7.32 п. 6.1.1: одна гарнитура по всему тексту")
        tc = di.count_tracked_changes(self.doc)
        if tc:
            self.add("TRACKED_CHANGES", "warning", f"в документе остались непринятые исправления ({tc})", fixable=False)
        if di.has_comments(self.doc):
            self.add("COMMENTS", "info", "в документе есть примечания (комментарии)")
        lang = self.doc.core_properties.language
        if not lang:
            self.add("LANG", "info", "не задан язык документа (для автопроверки правописания и переносов)", fixable=True)
        if not self.doc.core_properties.title:
            self.add("PROP_TITLE", "info", "не заполнено свойство «Название» документа", fixable=True)

    # ---------------------------------------------------------------- ГОСТ Р 7.0.97 --
    def check_office(self):
        text = "\n".join(i.text for i in self.infos)
        for m in re.finditer(r"\b(\d{1,2})\.(\d{1,2})\.(\d{2,4})\b", text):
            d, mo, y = m.groups()
            if len(y) == 2 or len(d) == 1 or len(mo) == 1:
                self.add("DATE_FORMAT", "warning", "числовая дата: день, месяц — двумя цифрами, год — четырьмя (ДД.ММ.ГГГГ)",
                         snippet=m.group(0), fixable=True, clause="ГОСТ Р 7.0.97-2025 п. 5.10: «05.06.2024»")
        for m in re.finditer(r"\b\d{1,2}\.\d{2}\.\d{4}\s?г\.", text):
            self.add("DATE_G", "info", "после числовой даты «г.» не ставят", snippet=m.group(0), fixable=True)
        for m in re.finditer(r"\b(\d{1,2})\s+(" + MONTHS + r")\s+(\d{4})\b(?!\s?г)", text):
            self.add("DATE_VERBAL", "info", "словесно-цифровая дата записывается с «г.»: «05 июня 2024 г.»", snippet=m.group(0),
                     clause="ГОСТ Р 7.0.97-2025 п. 5.10")
        for m in re.finditer(r"(?<![\d.])([1-9])\s+(" + MONTHS + r")\s+\d{4}\s?г", text):
            self.add("DATE_VERBAL_ZERO", "info", "в словесно-цифровой дате день записывают двумя цифрами: «05 июня 2024 г.» (ред. 2025 г.)",
                     snippet=m.group(0), clause="ГОСТ Р 7.0.97-2025 п. 5.10")
        head_text = "".join(t.text or "" for t in self.doc.element.body.iter(qn("w:t")))[:3000]
        has_no = "№" in head_text
        if not has_no:
            self.add("NO_REG_NUMBER", "info", "на первой странице не найден знак «№» (регистрационный номер)",
                     clause="ГОСТ Р 7.0.97 пп. 5.10, 5.11: дата и регистрационный номер документа")
        sizes = []
        for pi in self.infos:
            if pi.kind == "empty":
                continue
            fs = di.paragraph_font_summary(self.doc, pi.paragraph)
            sizes += [s for s in fs["sizes"] if s]
        if sizes and (min(sizes) < 8):
            self.add("SMALL_FONT", "warning", "шрифт меньше 8 пт", actual=f"{min(sizes)} пт")
        for pi in self.infos:
            if pi.kind == "executor":
                fs = di.paragraph_font_summary(self.doc, pi.paragraph)
                base = self.P["font"]["size_pt"]
                if fs["sizes"] and max(fs["sizes"]) > base - 2 + 0.01:
                    self.add("EXECUTOR_SIZE", "info", "отметку об исполнителе рекомендуется печатать кеглем на два пункта "
                             "меньше основного текста", where=self.loc(pi), snippet=pi.text,
                             expected=f"{base - 2:g} пт", actual=f"{max(fs['sizes']):g} пт", clause="ГОСТ Р 7.0.97 п. 5.25")
                if re.match(r"^\s*[А-ЯЁ][а-яё-]+\s+[А-ЯЁ]\.\s?[А-ЯЁ]\.", pi.text):
                    self.add("EXECUTOR_NAME", "info", "в отметке об исполнителе указывают фамилию, имя и отчество полностью",
                             where=self.loc(pi), snippet=pi.text, clause="ГОСТ Р 7.0.97 п. 5.25")

    def manual(self):
        m = self.report.manual_checks
        if di.has_toc_field(self.doc):
            m.append("Номера страниц в содержании: обновите поля (Ctrl+A, F9) в Word — значения в файле могут быть вычислены приблизительно.")
        m.append("Разрывы страниц, «висячие» заголовки, положение таблиц и рисунков относительно полей: проверьте PDF-просмотром.")
        if self.key in ("7.32", "2.105", "19.106"):
            m.append("Соответствие содержания структуре: наличие реферата, списка исполнителей, определений, сокращений — по требованиям задания.")
        if self.key == "2.105" and self.P["frame"].get("enabled"):
            m.append("Геометрия рамки и основной надписи (формы 2, 2а) восстановлена по ГОСТ 2.104/2.301 — сверьте с действующей редакцией.")
        if self.key == "7.0.97":
            m.append("Состав и расположение реквизитов (строка реквизита углового бланка ≤ 8 см, продольного ≤ 12 см - п. 3.5; "
                     "подпись, визы, отметка об исполнителе) — по ГОСТ Р 7.0.97-2025, разд. 3, 5, 6. Автоматически не проверяется.")
        m.append("Пользовательские требования вуза/организации (методичка) имеют приоритет: передавайте их параметрами --set, отклонения попадут в отчёт.")


def detect_frame(path: str) -> bool:
    """Есть ли в колонтитулах рамка (прямоугольник DrawingML/VML, привязанный к странице)."""
    try:
        d = Document(path)
        for s in d.sections:
            for hf in (s.header, s.first_page_header):
                x = hf._element.xml
                if ("wp:anchor" in x and 'prst="rect"' in x) or "Рамка" in x or "v:rect" in x:
                    return True
    except Exception:
        pass
    return False


def validate(path: str, standard: str = "7.32", overrides: dict | None = None) -> Report:
    ov = dict(overrides or {})
    note = None
    if standard in ("2.105", "eskd") and "frame" not in ov and "frame.enabled" not in ov and detect_frame(path):
        ov["frame"] = True
        note = "Обнаружена рамка ЕСКД в колонтитулах: проверка выполнена по профилю с рамкой (номер страницы - в основной надписи)."
    rep = Validator(path, standard, ov).run()
    if note:
        rep.manual_checks.insert(0, note)
    return rep


def parse_overrides(items: list[str]) -> dict:
    ov = {}
    for item in items or []:
        k, v = item.split("=", 1)
        try:
            ov[k.strip()] = json.loads(v)
        except Exception:
            ov[k.strip()] = v
    return ov


def main(argv=None) -> int:
    ap = argparse.ArgumentParser(description="Проверка .docx на соответствие ГОСТ")
    ap.add_argument("docx")
    ap.add_argument("--standard", "-s", default="7.32", help="7.32 | 2.105 | 19.106 | 7.0.97")
    ap.add_argument("--set", action="append", default=[], metavar="KEY=VALUE")
    ap.add_argument("--json", action="store_true")
    ap.add_argument("--out", help="сохранить отчёт в файл")
    ap.add_argument("--max-per-code", type=int, default=8)
    a = ap.parse_args(argv)
    rep = validate(a.docx, a.standard, parse_overrides(a.set))
    out = json.dumps(rep.to_dict(), ensure_ascii=False, indent=2) if a.json else rep.to_markdown(a.max_per_code)
    if a.out:
        with open(a.out, "w", encoding="utf-8") as f:
            f.write(out)
    print(out)
    return 0 if rep.ok else 2


if __name__ == "__main__":
    from cli_util import utf8_console; utf8_console()
    sys.exit(main())
