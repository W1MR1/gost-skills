#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Профили оформления по ГОСТ: машиночитаемые наборы параметров.

Профили:
  "7.32"   - ГОСТ 7.32-2017 (отчёт о НИР; на нём же основано большинство вузовских
             требований к курсовым, ВКР, рефератам, диссертациям)
  "7.0.97" - ГОСТ Р 7.0.97-2025 (организационно-распорядительные документы)
  "2.105"  - ГОСТ Р 2.105-2019 (ЕСКД: общие требования к текстовым документам,
             пояснительные записки, ТЗ, технические описания)
  "19.106" - ГОСТ 19.106-78 с Изм. 1 (ЕСПД: программные документы)

Правило конфликтов (решение пользователя): ГОСТ по умолчанию; если пользователь задал
свои параметры, они применяются, а каждое отличие от ГОСТ фиксируется в списке
отклонений (Profile.deviations), чтобы сообщить его пользователю.

Единицы: поля - мм, шрифт - пт, отступы - см, интервал - множитель (1.5 = полуторный).
"""
from __future__ import annotations

import copy
import json
import re
import sys
from dataclasses import dataclass, field
from typing import Any

STANDARDS_STATUS_DATE = "2026-10-16"

# --------------------------------------------------------------------------------------
# Допустимые "рамки" параметров (если стандарт задаёт диапазон, а не точное значение,
# значение внутри диапазона НЕ считается отклонением).
# --------------------------------------------------------------------------------------
PARAM_SPECS: dict[str, dict[str, Any]] = {
    "page.margin_left_mm": {"label": "Левое поле, мм"},
    "page.margin_right_mm": {"label": "Правое поле, мм"},
    "page.margin_top_mm": {"label": "Верхнее поле, мм"},
    "page.margin_bottom_mm": {"label": "Нижнее поле, мм"},
    "font.name": {"label": "Гарнитура основного шрифта"},
    "font.size_pt": {"label": "Размер основного шрифта, пт"},
    "body.line_spacing": {"label": "Межстрочный интервал (множитель)"},
    "body.first_line_indent_cm": {"label": "Абзацный отступ, см"},
    "body.alignment": {"label": "Выравнивание основного текста"},
    "struct_heading.size_pt": {"label": "Размер шрифта заголовков структурных элементов, пт"},
    "heading1.size_pt": {"label": "Размер шрифта заголовков разделов, пт"},
    "heading1.page_break_before": {"label": "Каждый раздел - с новой страницы"},
    "heading2.size_pt": {"label": "Размер шрифта заголовков подразделов, пт"},
    "heading_numbering.trailing_period": {"label": "Точка после номера раздела"},
    "heading_numbering.enabled": {"label": "Нумерация разделов и подразделов"},
    "page_numbers.position": {"label": "Положение номера страницы"},
    "caption.dash": {"label": "Тире в подписях рисунков и таблиц"},
    "caption.figure.size_pt": {"label": "Размер шрифта подписей рисунков, пт"},
    "caption.table.size_pt": {"label": "Размер шрифта названий таблиц, пт"},
    "table.font_size_pt": {"label": "Размер шрифта в таблицах, пт"},
    "table.line_spacing": {"label": "Межстрочный интервал в таблицах"},
    "lists.dash": {"label": "Маркер перечисления"},
    "sources.number_format": {"label": "Формат номера в списке источников"},
    "toc.dot_leader": {"label": "Отточие в содержании"},
    "toc.levels": {"label": "Число уровней заголовков в содержании"},
}

# ----------------------------- Базовый шаблон профиля ---------------------------------
_BASE: dict[str, Any] = {
    "page": {
        "size": "A4", "width_mm": 210, "height_mm": 297, "orientation": "portrait",
        "margin_left_mm": 30, "margin_right_mm": 15, "margin_top_mm": 20, "margin_bottom_mm": 20,
        "header_distance_mm": 12.5, "footer_distance_mm": 12.5,
    },
    "font": {"name": "Times New Roman", "size_pt": 14, "color": "000000"},
    "body": {
        "line_spacing": 1.5, "first_line_indent_cm": 1.25, "alignment": "justify",
        "space_before_pt": 0, "space_after_pt": 0, "widow_control": True,
        "bold_allowed_in_body": False,
    },
    "struct_heading": {  # СОДЕРЖАНИЕ, ВВЕДЕНИЕ, ЗАКЛЮЧЕНИЕ, СПИСОК ... (не нумеруются)
        "caps": True, "bold": True, "alignment": "center", "size_pt": 14,
        "first_line_indent_cm": 0, "page_break_before": True,
        "space_before_pt": 0, "space_after_pt": 18, "line_spacing": 1.5,
    },
    "heading1": {  # раздел
        "caps": False, "bold": True, "alignment": "left", "size_pt": 14,
        "first_line_indent_cm": 1.25, "page_break_before": True,
        "space_before_pt": 0, "space_after_pt": 18, "line_spacing": 1.5,
    },
    "heading2": {  # подраздел
        "caps": False, "bold": True, "alignment": "left", "size_pt": 14,
        "first_line_indent_cm": 1.25, "page_break_before": False,
        "space_before_pt": 12, "space_after_pt": 12, "line_spacing": 1.5,
    },
    "heading3": {
        "caps": False, "bold": True, "alignment": "left", "size_pt": 14,
        "first_line_indent_cm": 1.25, "page_break_before": False,
        "space_before_pt": 6, "space_after_pt": 6, "line_spacing": 1.5,
    },
    "heading_numbering": {
        "enabled": True,            # разделы и подразделы нумеруются
        "trailing_period": False,   # "1", "1.1", "1.1.1"
        "separator": "space",       # пробел между номером и текстом
        "numbered_paragraph_levels": 4,
    },
    "page_numbers": {
        "enabled": True, "position": "bottom_center", "skip_first_page": True,
        "format": "{n}", "size_pt": 12,
    },
    "caption": {
        "dash": "—",
        "figure": {"template": "Рисунок {n} {dash} {title}", "alignment": "center",
                   "position": "below", "first_line_indent_cm": 0, "line_spacing": 1.0,
                   "space_before_pt": 6, "space_after_pt": 14, "size_pt": None},
        "table": {"template": "Таблица {n} {dash} {title}", "alignment": "left",
                  "position": "above", "first_line_indent_cm": 0, "line_spacing": 1.0,
                  "space_before_pt": 12, "space_after_pt": 6, "size_pt": None},
        "table_continuation": "Продолжение таблицы {n}",
        "number_in_section": False,       # нумерация рисунков/таблиц в пределах раздела (2.1)
        "appendix_prefix": True,          # "Рисунок А.1"
        "title_capital_first": True, "title_trailing_period": False,
    },
    "table": {
        "font_size_pt": 12, "line_spacing": 1.0, "borders": "all",
        "header_alignment": "center", "header_bold": False, "first_col_alignment": "left",
        "cell_alignment": "left", "cell_first_line_indent_cm": 0,
        "repeat_header": True, "cell_margin_mm": 1.5, "row_min_height_mm": None,
        "header_double_line": False, "autofit": False, "space_after_pt": 12,
        "header_capital_first": True,
        "note_inside": False,             # примечание к таблице - внутри таблицы над нижней линией (Р 2.105 п. 6.12.3)
    },
    "formula": {
        "alignment": "center", "number_format": "({n})", "number_in_section": False,
        "where_word": "где", "where_colon": False, "where_first_line_indent_cm": 1.25,
        "where_items_indent_cm": 0, "space_before_pt": 12, "space_after_pt": 12,  # "line" = одна свободная строка
        "use_omml": True, "line_spacing": 1.0,
    },
    "lists": {
        "dash": "–", "levels": ["dash", "digit"],   # буквы а), б) - вместо тире, когда на элементы ссылаются
        "first_line_indent_cm": 1.25, "left_indent_cm": 0.0, "paren": ")",
        "excluded_letters": "ёзйочъыь",
        "item_end_simple": ",", "item_end_complex": ";", "item_end_last": ".",
    },
    "note": {
        "word_single": "Примечание", "word_multi": "Примечания", "dash": "—",
        "single_suffix": " {dash} ", "multi_numbering": "{n} ", "size_pt": None,
        "first_line_indent_cm": 1.25,
        "word_letter_spacing_pt": 0,      # разрядка слова «Примечание» (Р 2.105 п. 6.12.2)
        "example_bold_italic": False,     # примеры - полужирным курсивом (Р 2.105 п. 6.14.2)
    },
    "appendix": {
        "word": "ПРИЛОЖЕНИЕ", "word_caps": True, "alignment": "center",
        "letters": "АБВГДЕЖИКЛМНПРСТУФХЦШЩЭЮЯ", "status_line": False,
        "title_bold": True, "title_alignment": "center", "page_break_before": True,
        "number_style": "letter",   # letter: А, Б; digit: 1, 2 (ЕСПД)
        "section_numbering": "{L}.{n}",
    },
    "toc": {
        "title": "СОДЕРЖАНИЕ", "levels": 2, "dot_leader": True,
        "line_spacing": 1.5, "structural_case": "upper",  # upper | capitalize | lower
        "level_indent_cm": [0.0, 0.5, 1.0], "number_gap_cm": 1.0,
        "include_structural": True, "size_pt": None,
        "appendix_status": True,          # статус приложения в содержании (7.32 п. 6.17.7)
    },
    "sources": {
        "title": "СПИСОК ИСПОЛЬЗОВАННЫХ ИСТОЧНИКОВ", "order": "citation",  # citation | alphabetical
        "number_format": "{n}.", "citation_format": "[{n}]", "first_line_indent_cm": 1.25,
        "biblio_standard": "7.1-2003", "surname_comma": True, "initials_space": True,
        "dash": "–", "line_spacing": None,
        "citation_group_sep": "; ",      # несколько источников со страницами: [1, с. 15; 2]
        "citation_range": "inner",       # inner: [1–4]; outer: [1]—[4] (пример ГОСТ 7.32 п. 6.9.3)
    },
    "footnotes": {"restart_each_page": False, "marker_paren": False},
    "title_page": {"line_spacing": 1.0, "counted_in_pagination": True, "numbered": False},
    "frame": {"enabled": False},
    "language": "ru-RU",
}


def _merge(base: dict, patch: dict) -> dict:
    out = copy.deepcopy(base)
    for k, v in patch.items():
        if isinstance(v, dict) and isinstance(out.get(k), dict):
            out[k] = _merge(out[k], v)
        else:
            out[k] = copy.deepcopy(v)
    return out


# ------------------------------- ГОСТ 7.32-2017 ---------------------------------------
PROFILE_732 = _merge(_BASE, {
    "id": "7.32",
    "title": "ГОСТ 7.32-2017. Отчёт о научно-исследовательской работе. Структура и правила оформления",
    "status": "действует (переиздание февр. 2018 г.)",
    "min_font_size_pt": 12,
    "clauses": {
        "page.margin_left_mm": "п. 6.1.1: левое поле 30 мм",
        "page.margin_right_mm": "п. 6.1.1: правое поле 15 мм",
        "page.margin_top_mm": "п. 6.1.1: верхнее поле 20 мм",
        "page.margin_bottom_mm": "п. 6.1.1: нижнее поле 20 мм",
        "font.name": "п. 6.1.1: рекомендуемый тип шрифта - Times New Roman",
        "font.size_pt": "п. 6.1.1: размер шрифта не менее 12 пт",
        "body.line_spacing": "п. 6.1.1: полуторный интервал (одинарный допустим для отчётов от 500 страниц)",
        "body.first_line_indent_cm": "п. 6.1.1: абзацный отступ 1,25 см",
        "body.alignment": "ГОСТ 7.32 не нормирует выравнивание; по ширине - общепринятая практика",
        "heading_numbering.trailing_period": "п. 6.4.1: в конце номера точка не ставится",
        "heading_numbering.enabled": "п. 6.4.1: разделы и подразделы нумеруют арабскими цифрами",
        "heading1.page_break_before": "п. 6.2.1: каждый структурный элемент и каждый раздел основной части начинают с новой страницы",
        "page_numbers.position": "п. 6.3.1: номер в центре нижней части листа без точки",
        "caption.dash": "пп. 6.5.7, 6.6.3: наименование через тире",
        "caption.figure.size_pt": "п. 6.1.1: размер шрифта не менее 12 пт (отдельно для подписей не задан)",
        "caption.table.size_pt": "п. 6.1.1: размер шрифта не менее 12 пт (отдельно для названий таблиц не задан)",
        "table.font_size_pt": "п. 6.6.7: в таблице допускается шрифт меньше, чем в тексте",
        "lists.dash": "п. 6.4.6: перед элементом перечисления - тире",
        "sources.number_format": "п. 6.16: нумеровать арабскими цифрами с точкой (в примере Д - без точки)",
        "toc.dot_leader": "пп. 5.4.1, 6.13: номер страницы соединяют с наименованием отточием",
        "toc.levels": "п. 5.4.1: в содержание включают разделы, подразделы и пункты (если они имеют наименование)",
    },
    # п. 5.4.1: содержание - введение, разделы, подразделы, пункты с наименованиями (уровень 3), заключение...
    "toc": {"levels": 3},
    "formula": {"space_before_pt": "line", "space_after_pt": "line"},  # п. 6.8.1: не менее одной свободной строки
    "sources": {"citation_range": "outer"},                             # п. 6.9.3, пример: [1]—[4]
    "unspecified": ["body.alignment", "table.font_size_pt", "table.line_spacing", "toc.line_spacing"],
})

# ------------------------------- ГОСТ Р 2.105-2019 ------------------------------------
PROFILE_2105 = _merge(_BASE, {
    "id": "2.105",
    "title": "ГОСТ Р 2.105-2019 ЕСКД. Общие требования к текстовым документам",
    "status": "действует (заменил ГОСТ 2.105-95)",
    "min_font_size_pt": 10,
    "page": {"margin_left_mm": 20, "margin_right_mm": 10, "margin_top_mm": 20, "margin_bottom_mm": 20},
    "body": {"line_spacing": 1.5},
    # п. 6.6.3: между заголовком и текстом (и между заголовками раздела и подраздела) - не менее четырёх
    # высот шрифта основного текста; 43 пт (~15 мм) покрывает и «4 высоты», и «не менее 15 мм» (рукописный)
    "struct_heading": {"caps": False, "bold": True, "alignment": "center", "size_pt": 16,
                       "page_break_before": True, "space_after_pt": 43},
    "heading1": {"caps": False, "bold": True, "size_pt": 16, "page_break_before": True,
                 "space_before_pt": 0, "space_after_pt": 43},
    "heading2": {"bold": True, "size_pt": 14, "space_before_pt": 43, "space_after_pt": 43},
    "heading3": {"bold": True, "size_pt": 14, "space_before_pt": 12, "space_after_pt": 12},
    "caption": {"dash": "—"},
    "table": {"header_double_line": True, "row_min_height_mm": 8, "borders": "all", "note_inside": True},
    "lists": {"dash": "-", "excluded_letters": "ёзйочъыь"},
    "note": {"size_pt": 12, "dash": "—", "word_letter_spacing_pt": 2, "example_bold_italic": True},
    "footnotes": {"restart_each_page": True, "marker_paren": True},
    "appendix": {"word": "Приложение", "word_caps": False, "status_line": True,
                 "title_bold": True, "text_size_pt": 12},
    "toc": {"title": "Содержание", "structural_case": "capitalize", "appendix_status": False},
    "sources": {"title": "Библиография", "dash": "–"},
    "page_numbers": {"position": "bottom_center", "skip_first_page": True},
    "frame": {"enabled": False, "left_mm": 20, "right_mm": 5, "top_mm": 5, "bottom_mm": 5,
              "text_gap_mm": 3, "text_gap_vertical_mm": 10,
              "inscription_first_height_mm": 40, "inscription_next_height_mm": 15,
              "inscription_width_mm": 185},
    "clauses": {
        "page.margin_left_mm": "ГОСТ Р 2.105-2019 не задаёт поля текста явно (рамка 20/5/5/5 мм по ГОСТ 2.301/2.104); значение - параметр",
        "font.name": "п. 5.1.1: Times New Roman или Arial",
        "font.size_pt": "п. 5.1.1: 14 пт для основного текста и 12 для приложений, примечаний, сносок, примеров; допускается 13 и 11 (12 и 10 соответственно); разные сочетания размеров в одном документе не допускаются",
        "body.line_spacing": "п. 5.1.2: полуторный интервал (допускается двойной)",
        "body.first_line_indent_cm": "п. 5.1.4: абзацный отступ - пять знаков (12,5-17 мм)",
        "heading_numbering.trailing_period": "п. 6.5.4: номера разделов - арабскими цифрами без точки",
        "heading_numbering.enabled": "п. 6.5.4: разделы нумеруют арабскими цифрами",
        "caption.dash": "п. 6.9.4: «Рисунок 1 — Детали прибора»",
        "caption.figure.size_pt": "п. 5.1.1: шрифт 14 пт, допускаются 13 и 11 пт",
        "caption.table.size_pt": "п. 5.1.1: шрифт 14 пт, допускаются 13 и 11 пт",
        "table.line_spacing": "п. 6.8.5: высота строк таблицы не менее 8 мм",
        "lists.dash": "п. 6.7.2: перед позицией перечисления - дефис",
        "page_numbers.position": "ГОСТ Р 2.105-2019 расположение номера не нормирует; при рамке номер - в основной надписи",
    },
    "unspecified": ["page.margin_left_mm", "page.margin_right_mm", "page.margin_top_mm",
                    "page.margin_bottom_mm", "body.alignment", "page_numbers.position",
                    "heading1.size_pt", "heading2.size_pt", "struct_heading.size_pt",
                    "frame.enabled"],
})
# первый бесконечный размер заголовков раздела = "увеличенный" (п. 6.6.2) => любое > основного

# ------------------------------- ГОСТ 19.106-78 ---------------------------------------
PROFILE_19106 = _merge(_BASE, {
    "id": "19.106",
    "title": "ГОСТ 19.106-78 ЕСПД. Требования к программным документам, выполненным печатным способом",
    "status": "действует (издание 2010 г. с Изм. 1); не распространяется на «Текст программы»",
    "min_font_size_pt": 12,
    "page": {"margin_left_mm": 30, "margin_right_mm": 10, "margin_top_mm": 20, "margin_bottom_mm": 20},
    "body": {"line_spacing": 1.5},
    # п. 2.1.8 (машинный способ): заголовок -> текст и раздел -> подраздел не менее трёх высот шрифта
    # (рукописно 10 мм), текст -> следующий заголовок на той же странице не менее четырёх высот (15 мм)
    "struct_heading": {"caps": True, "bold": False, "alignment": "center", "size_pt": 14,
                       "page_break_before": True, "space_after_pt": 29},
    "heading1": {"caps": True, "bold": False, "alignment": "center",
                 "first_line_indent_cm": 0, "page_break_before": True, "space_after_pt": 29},
    "heading2": {"caps": False, "bold": False, "alignment": "left", "first_line_indent_cm": 1.25,
                 "space_before_pt": 43, "space_after_pt": 29},
    "heading3": {"caps": False, "bold": False, "alignment": "left", "first_line_indent_cm": 1.25,
                 "space_before_pt": 43, "space_after_pt": 29},
    "heading_numbering": {"trailing_period": True},
    "caption": {
        "dash": "—",   # п. 2.6.2: таблицы оформляют по ГОСТ 1.5 («Таблица 1 — Наименование»)
        # п. 2.3.1: тематический заголовок - над иллюстрацией, подрисуночный текст - под ней,
        # номер «Рис. N» - под поясняющими данными
        "figure": {"template": "Рис. {n}", "alignment": "center", "position": "below_number_only",
                   "title_position": "above"},
        "table": {"template": "Таблица {n} {dash} {title}", "alignment": "left", "position": "above"},
    },
    "lists": {"dash": "-", "levels": ["digit", "dash"], "digit_first": True},
    "footnotes": {"restart_each_page": False, "marker_paren": True},
    # форма 1: поле 1 - номер страницы (вверху, над текстом), поле 2 - обозначение документа
    "page_numbers": {"enabled": True, "position": "top_center", "skip_first_page": True},
    "note": {"word_single": "Примечание.", "word_multi": "Примечания:", "single_suffix": " ",
             "multi_numbering": "{n}. "},
    "appendix": {"word": "ПРИЛОЖЕНИЕ", "word_caps": True, "alignment": "right",
                 "number_style": "digit", "status_line": False, "title_alignment": "center",
                 "title_bold": False, "title_caps": True},
    "toc": {"title": "СОДЕРЖАНИЕ", "structural_case": "lower", "levels": 3, "appendix_status": False},
    "sources": {"title": "ПЕРЕЧЕНЬ ССЫЛОЧНЫХ ДОКУМЕНТОВ"},
    "clauses": {
        "page.margin_left_mm": "ГОСТ 19.106-78 не нормирует поля (рамка допускается не наносить, п. 2.1.2) - параметр",
        "body.line_spacing": "п. 1.2: машинописный способ - через два интервала, допускается один или полтора",
        "heading_numbering.trailing_period": "п. 2.1.9: разделы, подразделы, пункты нумеруют арабскими цифрами с точкой",
        "heading_numbering.enabled": "п. 2.1.9: разделы, подразделы, пункты нумеруют арабскими цифрами с точкой",
        "caption.dash": "п. 2.3.1: номер иллюстрации помещают под пояснительными данными; ссылки «рис. 12»",
        "appendix.number_style": "п. 2.9.2: приложения нумеруют арабскими цифрами (Приложение 1)",
        "lists.dash": "п. 2.1.6: перечисления - арабские цифры со скобкой; допускается дефис",
        "toc.structural_case": "п. 2.1.4: наименования в содержании записывают строчными буквами",
        "page_numbers.position": "п. 2.1.2, форма 1: поле 1 - номер страницы в верхней части листа (над текстом)",
    },
    "unspecified": ["page.margin_left_mm", "page.margin_right_mm", "page.margin_top_mm",
                    "page.margin_bottom_mm", "font.name", "font.size_pt", "body.alignment"],
})

# ------------------------------- ГОСТ Р 7.0.97-2025 -----------------------------------
PROFILE_70097 = _merge(_BASE, {
    "id": "7.0.97",
    "title": "ГОСТ Р 7.0.97-2025. Организационно-распорядительная документация. Требования к оформлению документов",
    "status": "действует с 18.08.2025 (заменил ГОСТ Р 7.0.97-2016)",
    "min_font_size_pt": 12,
    "page": {"margin_left_mm": 20, "margin_right_mm": 10, "margin_top_mm": 20, "margin_bottom_mm": 20,
             "header_distance_mm": 10, "footer_distance_mm": 10},
    "font": {"size_pt": 14},
    "body": {"line_spacing": 1.15, "first_line_indent_cm": 1.25, "alignment": "justify"},
    "page_numbers": {"enabled": True, "position": "top_center", "skip_first_page": True},
    "retention_over_10_years": False,
    "requisite_line_spacing": 1.0,
    "requisite_gap_pt": 12,
    "corner_zone_max_width_cm": 8.0,
    "longitudinal_zone_max_width_cm": 12.0,
    "date_format": "dotted",       # dotted: 05.06.2024 | verbal: 05 июня 2024 г.
    "blank": "corner",              # corner | longitudinal
    "clauses": {
        "page.margin_left_mm": "п. 6.1: левое поле не менее 20 мм (не менее 30 мм при сроке хранения свыше 10 лет)",
        "page.margin_right_mm": "п. 6.1: правое поле не менее 10 мм",
        "page.margin_top_mm": "п. 6.1: верхнее поле не менее 20 мм",
        "page.margin_bottom_mm": "п. 6.1: нижнее поле не менее 20 мм",
        "font.size_pt": "п. 3.3: рекомендуются размеры 12, 13, 14; гарнитуру устанавливает организация",
        "body.line_spacing": "п. 3.4: текст печатается через 1-1,5 межстрочных интервала",
        "body.first_line_indent_cm": "п. 3.4: абзацный отступ 1,25 см",
        "body.alignment": "п. 3.5: текст выравнивается по ширине",
        "page_numbers.position": "п. 3.2: номера страниц - посередине верхнего поля на расстоянии 10 мм от верхнего края; вторая и последующие страницы",
    },
    "unspecified": ["font.name"],
})

PROFILES: dict[str, dict] = {
    "7.32": PROFILE_732, "7.32-2017": PROFILE_732, "report": PROFILE_732,
    "2.105": PROFILE_2105, "eskd": PROFILE_2105,
    "19.106": PROFILE_19106, "espd": PROFILE_19106,
    "7.0.97": PROFILE_70097, "office": PROFILE_70097,
}

# Диапазоны допустимых значений (значение внутри диапазона - не отклонение)
RANGES: dict[str, dict[str, tuple[float, float]]] = {
    "7.32": {"font.size_pt": (12, 72), "body.line_spacing": (1.5, 1.5),
             "caption.figure.size_pt": (12, 72), "caption.table.size_pt": (12, 72)},     # п. 6.1.1: не менее 12 пт
    "2.105": {"font.size_pt": (11, 14), "body.line_spacing": (1.5, 2.0),
              "body.first_line_indent_cm": (1.25, 1.7),
              "caption.figure.size_pt": (11, 14), "caption.table.size_pt": (11, 14)},
    "19.106": {"font.size_pt": (12, 72), "body.line_spacing": (1.0, 2.0),
               "caption.figure.size_pt": (12, 72), "caption.table.size_pt": (12, 72)},
    "7.0.97": {"font.size_pt": (12, 14), "body.line_spacing": (1.0, 1.5),
               "page.margin_left_mm": (20, 500), "page.margin_right_mm": (10, 500),
               "page.margin_top_mm": (20, 500), "page.margin_bottom_mm": (20, 500)},
}
# стандарт допускает только перечисленные значения (внутри RANGES); иное - отклонение
ALLOWED_VALUES: dict[str, dict[str, list[float]]] = {
    "2.105": {"font.size_pt": [11, 13, 14], "body.line_spacing": [1.5, 2.0],   # п. 5.1.1, 5.1.2
              "caption.figure.size_pt": [11, 13, 14], "caption.table.size_pt": [11, 13, 14]},
}
# где стандарт задаёт именно минимум
MIN_ONLY = {
    "7.0.97": ["page.margin_left_mm", "page.margin_right_mm", "page.margin_top_mm", "page.margin_bottom_mm"],
}

# Короткие алиасы для переопределений: "margin_left_mm=30" вместо "page.margin_left_mm"
ALIASES: dict[str, str] = {
    "margin_left_mm": "page.margin_left_mm", "margin_right_mm": "page.margin_right_mm",
    "margin_top_mm": "page.margin_top_mm", "margin_bottom_mm": "page.margin_bottom_mm",
    "margin_left": "page.margin_left_mm", "margin_right": "page.margin_right_mm",
    "margin_top": "page.margin_top_mm", "margin_bottom": "page.margin_bottom_mm",
    "font": "font.name", "font_name": "font.name", "font_size": "font.size_pt", "font_size_pt": "font.size_pt",
    "line_spacing": "body.line_spacing", "interval": "body.line_spacing",
    "indent_cm": "body.first_line_indent_cm", "first_line_indent_cm": "body.first_line_indent_cm",
    "alignment": "body.alignment", "align": "body.alignment",
    "heading1_size_pt": "heading1.size_pt", "heading2_size_pt": "heading2.size_pt",
    "struct_heading_size_pt": "struct_heading.size_pt",
    "table_font_size_pt": "table.font_size_pt", "table_line_spacing": "table.line_spacing",
    "page_number_position": "page_numbers.position", "page_numbers": "page_numbers.position",
    "numbering_trailing_period": "heading_numbering.trailing_period",
    "number_headings": "heading_numbering.enabled", "numbering": "heading_numbering.enabled",
    "caption_dash": "caption.dash", "list_dash": "lists.dash",
    "figure_caption_size_pt": "caption.figure.size_pt", "table_caption_size_pt": "caption.table.size_pt",
    "source_number_format": "sources.number_format", "sources_order": "sources.order",
    "h1_page_break": "heading1.page_break_before",
    "toc_levels": "toc.levels", "frame": "frame.enabled",
    "biblio_standard": "sources.biblio_standard", "biblio_style": "sources.biblio_standard",
    "retention_over_10_years": "retention_over_10_years",
}


def _get(d: dict, path: str, default=None):
    cur: Any = d
    for p in path.split("."):
        if not isinstance(cur, dict) or p not in cur:
            return default
        cur = cur[p]
    return cur


def _set(d: dict, path: str, value) -> None:
    cur = d
    parts = path.split(".")
    for p in parts[:-1]:
        cur = cur.setdefault(p, {})
    cur[parts[-1]] = value


def _flatten(d: dict, prefix: str = "") -> dict:
    out = {}
    for k, v in d.items():
        key = f"{prefix}{k}"
        if isinstance(v, dict):
            out.update(_flatten(v, key + "."))
        else:
            out[key] = v
    return out


@dataclass
class Deviation:
    path: str
    label: str
    gost_value: Any
    user_value: Any
    clause: str

    def as_text(self) -> str:
        return (f"{self.label}: по ГОСТ - {self.gost_value!r}, по требованию пользователя - "
                f"{self.user_value!r} ({self.clause})")


@dataclass
class Profile:
    """Профиль = ГОСТ-значения + переопределения пользователя + список отклонений."""
    key: str
    data: dict
    gost: dict
    deviations: list[Deviation] = field(default_factory=list)
    overrides: dict = field(default_factory=dict)
    unknown: list[str] = field(default_factory=list)   # ключи переопределений, которых нет в профиле (опечатки)

    def g(self, path: str, default=None):
        return _get(self.data, path, default)

    def __getitem__(self, k):
        return self.data[k]

    @property
    def id(self) -> str:
        return self.data["id"]

    def deviations_report(self) -> str:
        unk = (["Неизвестные параметры (не применены - проверьте написание): " + ", ".join(self.unknown)]
               if self.unknown else [])
        if not self.deviations:
            return "\n".join(["Отклонений от ГОСТ нет: все параметры соответствуют стандарту."] + unk)
        lines = [f"Отклонения от {self.data['title']} (по требованиям пользователя):"]
        for d in self.deviations:
            lines.append(f"  - {d.as_text()}")
        return "\n".join(lines + unk)

    def to_json(self) -> str:
        return json.dumps({"id": self.id, "data": self.data,
                           "deviations": [d.__dict__ for d in self.deviations]},
                          ensure_ascii=False, indent=2)


def _normalize_key(k: str) -> str:
    return ALIASES.get(k, k)


def _has(d: dict, path: str) -> bool:
    cur: Any = d
    for p in path.split("."):
        if not isinstance(cur, dict) or p not in cur:
            return False
        cur = cur[p]
    return True


def _coerce(v):
    """«1,15» / «25» / «true» из командной строки или JSON -> число / логическое значение."""
    if isinstance(v, str):
        s = v.strip()
        if re.fullmatch(r"-?\d+(?:[.,]\d+)?", s):
            s = s.replace(",", ".")
            return float(s) if "." in s else int(s)
        if s.lower() in ("true", "да", "yes"):
            return True
        if s.lower() in ("false", "нет", "no"):
            return False
    return v


def _is_deviation(key: str, path: str, gost_val, user_val, unspecified: set[str]) -> bool:
    if gost_val == user_val:
        return False
    if path == "sources.biblio_standard" and str(user_val) in ("7.1-2003", "7.0.100-2018"):
        return False   # оба допустимы: ГОСТ 7.1-2003 (межгосударственный) и ГОСТ Р 7.0.100-2018 (национальный)
    if path in unspecified:
        return False
    rng = RANGES.get(key, {}).get(path)
    if rng and isinstance(user_val, (int, float)) and not isinstance(user_val, bool):
        lo, hi = rng
        allowed = ALLOWED_VALUES.get(key, {}).get(path)
        if lo <= float(user_val) <= hi and (not allowed or any(abs(float(user_val) - a) < 1e-6 for a in allowed)):
            return False
    return True


def get_profile(name: str, overrides: dict | None = None) -> Profile:
    """Вернуть профиль по имени ('7.32', '2.105', '19.106', '7.0.97') с переопределениями.

    overrides: плоские ключи-алиасы ('margin_left_mm': 25) или полные пути ('page.margin_left_mm': 25)
               или вложенные словари. Все отличия от ГОСТ попадут в Profile.deviations.
    """
    if name not in PROFILES:
        raise KeyError(f"Неизвестный профиль {name!r}. Доступны: 7.32, 2.105, 19.106, 7.0.97")
    gost = copy.deepcopy(PROFILES[name])
    data = copy.deepcopy(gost)
    key = gost["id"]
    unspecified = set(gost.get("unspecified", []))
    clauses = gost.get("clauses", {})
    devs: list[Deviation] = []

    flat_over: dict[str, Any] = {}
    for k, v in (overrides or {}).items():
        if isinstance(v, dict) and k not in ALIASES:
            flat_over.update(_flatten(v, _normalize_key(k) + "."))
        else:
            flat_over[_normalize_key(k)] = v

    for both in ("caption_size_pt", "caption.size_pt"):   # один ключ - для подписей рисунков и таблиц
        if both in flat_over:
            v = flat_over.pop(both)
            flat_over.setdefault("caption.figure.size_pt", v)
            flat_over.setdefault("caption.table.size_pt", v)

    unknown = []
    for path in list(flat_over):
        flat_over[path] = _coerce(flat_over[path])
        if not _has(gost, path) and path not in ("caption.figure.size_pt", "caption.table.size_pt"):
            unknown.append(path)
            del flat_over[path]

    for path, val in flat_over.items():
        old = _get(gost, path, None)
        _set(data, path, val)
        if _is_deviation(key, path, old, val, unspecified):
            # для «минимумов» (7.0.97 поля) значение выше нормы не является отклонением
            if path in MIN_ONLY.get(key, []) and isinstance(val, (int, float)) and val >= old:
                continue
            label = PARAM_SPECS.get(path, {}).get("label", path)
            if old is None and path.endswith("size_pt"):
                old = "как основной текст"
            devs.append(Deviation(path, label, old, val, clauses.get(path, "см. текст стандарта")))

    # согласованность: ЕСКД - при включении рамки задаём поля внутри рамки
    if data.get("frame", {}).get("enabled") and key == "2.105":
        fr = data["frame"]
        if "page.margin_left_mm" not in flat_over:
            data["page"]["margin_left_mm"] = fr["left_mm"] + fr["text_gap_mm"] + 2
        if "page.margin_right_mm" not in flat_over:
            data["page"]["margin_right_mm"] = fr["right_mm"] + fr["text_gap_mm"]
        if "page.margin_top_mm" not in flat_over:
            data["page"]["margin_top_mm"] = fr["top_mm"] + fr["text_gap_vertical_mm"]
        if "page.margin_bottom_mm" not in flat_over:
            data["page"]["margin_bottom_mm"] = (fr["bottom_mm"] + fr["inscription_next_height_mm"]
                                                + fr["text_gap_vertical_mm"])
            data["page"]["footer_distance_mm"] = fr["bottom_mm"]
            data["page"]["header_distance_mm"] = fr["top_mm"]
        data["page_numbers"]["enabled"] = False  # номер страницы - в основной надписи

    # 7.0.97: при хранении свыше 10 лет левое поле >= 30 мм
    if key == "7.0.97" and data.get("retention_over_10_years") and "page.margin_left_mm" not in flat_over:
        data["page"]["margin_left_mm"] = 30

    return Profile(key=name, data=data, gost=gost, deviations=devs, overrides=flat_over, unknown=unknown)


def russian_letters_for_lists(excluded: str = "ёзйочъыь") -> list[str]:
    alphabet = "абвгдеёжзийклмнопрстуфхцчшщъыьэюя"
    return [c for c in alphabet if c not in excluded]


def appendix_letters(profile: Profile | dict | None = None) -> list[str]:
    if profile is None:
        return list(PROFILE_732["appendix"]["letters"])
    data = profile.data if isinstance(profile, Profile) else profile
    return list(data["appendix"]["letters"])


def main(argv: list[str]) -> int:
    import argparse
    ap = argparse.ArgumentParser(description="Показать профиль ГОСТ и отклонения от него")
    ap.add_argument("profile", choices=sorted(set(PROFILES)))
    ap.add_argument("--set", action="append", default=[], metavar="KEY=VALUE",
                    help="переопределить параметр, напр. margin_left_mm=25")
    ap.add_argument("--json", action="store_true")
    a = ap.parse_args(argv)
    ov = {}
    for item in a.set:
        k, v = item.split("=", 1)
        try:
            ov[k] = json.loads(v)
        except Exception:
            ov[k] = v
    p = get_profile(a.profile, ov)
    print(p.to_json() if a.json else p.deviations_report())
    return 0


if __name__ == "__main__":
    from cli_util import utf8_console; utf8_console()
    sys.exit(main(sys.argv[1:]))
