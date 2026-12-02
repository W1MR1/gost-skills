#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Чтение .docx: эффективные (с учётом наследования стилей) свойства абзацев и классификация абзацев."""
from __future__ import annotations

import re
from dataclasses import dataclass, field
from typing import Iterator

from docx import Document
from docx.enum.text import WD_LINE_SPACING
from docx.oxml.ns import qn

import docx_compat  # noqa: E402,F401  (выравнивание «start»/«end» из pandoc, Google Docs)
from docx.shared import Length

STRUCT_NAMES = {
    "СОДЕРЖАНИЕ", "ОГЛАВЛЕНИЕ", "ВВЕДЕНИЕ", "ЗАКЛЮЧЕНИЕ", "РЕФЕРАТ", "АННОТАЦИЯ", "СПИСОК ИСПОЛНИТЕЛЕЙ",
    "ТЕРМИНЫ И ОПРЕДЕЛЕНИЯ", "ПЕРЕЧЕНЬ СОКРАЩЕНИЙ И ОБОЗНАЧЕНИЙ", "ОПРЕДЕЛЕНИЯ, ОБОЗНАЧЕНИЯ И СОКРАЩЕНИЯ",
    "ОБОЗНАЧЕНИЯ И СОКРАЩЕНИЯ", "СПИСОК ИСПОЛЬЗОВАННЫХ ИСТОЧНИКОВ", "СПИСОК ИСПОЛЬЗОВАННОЙ ЛИТЕРАТУРЫ",
    "СПИСОК ЛИТЕРАТУРЫ", "БИБЛИОГРАФИЧЕСКИЙ СПИСОК", "БИБЛИОГРАФИЯ", "ЛИТЕРАТУРА", "ПРЕДИСЛОВИЕ",
    "ПЕРЕЧЕНЬ ССЫЛОЧНЫХ ДОКУМЕНТОВ", "ССЫЛОЧНЫЕ ДОКУМЕНТЫ", "ТЕРМИНЫ", "СОКРАЩЕНИЯ", "ПЕРЕЧЕНЬ ТЕРМИНОВ",
    "ПЕРЕЧЕНЬ СОКРАЩЕНИЙ", "ЛИСТ РЕГИСТРАЦИИ ИЗМЕНЕНИЙ", "ПЕРЕЧЕНЬ РИСУНКОВ", "ПЕРЕЧЕНЬ ТАБЛИЦ",
}
SOURCES_NAMES = {"СПИСОК ИСПОЛЬЗОВАННЫХ ИСТОЧНИКОВ", "СПИСОК ИСПОЛЬЗОВАННОЙ ЛИТЕРАТУРЫ", "СПИСОК ЛИТЕРАТУРЫ",
                 "БИБЛИОГРАФИЧЕСКИЙ СПИСОК", "БИБЛИОГРАФИЯ", "ЛИТЕРАТУРА", "ПЕРЕЧЕНЬ ССЫЛОЧНЫХ ДОКУМЕНТОВ"}

RE_FIG = re.compile(r"^\s*(Рисунок|Рис\.)\s*([A-ZА-ЯЁ]\.\d+|\d+(?:\.\d+)?)\s*(.*)$", re.S)
RE_TBL = re.compile(r"^\s*Таблица\s*([A-ZА-ЯЁ]\.\d+|\d+(?:\.\d+)?)\s*(.*)$", re.S)
RE_TBL_CONT = re.compile(r"^\s*Продолжение\s+таблицы\s+(\S+)", re.I)
RE_LST = re.compile(r"^\s*Листинг\s*([A-ZА-ЯЁ]\.\d+|\d+(?:\.\d+)?)\s*[–—−-]?\s*(.*)$", re.S)
# стили текста программы: моноширинный код не проверяется и не переформатируется как основной текст
CODE_STYLES = {"листинг", "code", "html preformatted", "стандартный html", "код", "программный код", "listing",
               "source code", "текст программы", "код программы"}
# «ПРИЛОЖЕНИЕ А», «Приложение 2»; единственное приложение ЕСПД - просто «ПРИЛОЖЕНИЕ» (19.106 п. 2.9.2)
RE_APP = re.compile(r"^\s*(ПРИЛОЖЕНИЕ|Приложение)(?:\s+([A-ZА-ЯЁ]|\d+)\b|\s*(?:\n|\(|$))")
RE_HNUM = re.compile(r"^\s*(\d+(?:\.\d+){0,3})(\.?)\s+(\S.*)$", re.S)
# заголовки с собственным обозначением вместо номера раздела: сборники лабораторных/практических работ,
# этапы, выводы по работе. Исправитель не ставит им автономер, валидатор не требует номера.
RE_NAMED_HEADING = re.compile(
    r"^\s*(?:(?:лабораторная|практическая|контрольная|самостоятельная|расч[её]тно-графическая|курсовая)\s+работа"
    r"\s*№?\s*\d+|задание\s*№?\s*\d+|этап\s+\d+|часть\s+\d+|глава\s+\d+|выводы?(?:\s+по\s+(?:лабораторной\s+)?работе)?"
    r"\s*$)", re.I)
# «Риунок 3 – …», «Рисуонк 2 - …»: слово с опечаткой, похожее на «Рисунок»
RE_FIG_TYPO = re.compile(r"^\s*(Р[а-яё]{3,7})\s+(\d+(?:\.\d+)?)\s*[–—−-]\s*(\S.*)$", re.S)


def _edit_distance(a: str, b: str) -> int:
    prev = list(range(len(b) + 1))
    for i, ca in enumerate(a, 1):
        cur = [i]
        for j, cb in enumerate(b, 1):
            cur.append(min(prev[j] + 1, cur[j - 1] + 1, prev[j - 1] + (ca != cb)))
        prev = cur
    return prev[-1]


def fig_typo(txt: str) -> re.Match | None:
    """Подпись с опечаткой в слове «Рисунок» (расстояние правки 1-2)."""
    m = RE_FIG_TYPO.match(txt)
    if m and m.group(1).lower() != "рисунок" and _edit_distance(m.group(1).lower(), "рисунок") <= 2:
        return m
    return None


def unspace(txt: str) -> str:
    """«О Г Л А В Л Е Н И Е» -> «ОГЛАВЛЕНИЕ» (заголовок, набранный разрядкой пробелами)."""
    if re.fullmatch(r"(?:\S ){3,}\S", txt.strip()):
        return txt.strip().replace(" ", "")
    return txt
RE_LIST = re.compile(r"^\s*([\-–—−•·]|[а-яa-z]\)|\d+\))\s+\S")
RE_NOTE = re.compile(r"^\s*(Примечани[ея]|Пример(?:ы)?)\b")
RE_CONTACT = re.compile(r"(?:\+7|\b8)[\s(\-]*\d{3}|\(\d{3,5}\)\s*\d|[\w.\-]+@[\w\-]+\.\w+")
RE_TOC_LINE = re.compile(r"\.{4,}\s*\d+\s*$|\t\d+\s*$")

EMU_PER_CM = 360000
TWIP_PER_CM = 567.0


@dataclass
class ParInfo:
    index: int
    paragraph: object
    text: str
    kind: str
    in_table: bool = False
    level: int = 0
    number: str | None = None
    page_break_before: bool = False
    has_drawing: bool = False
    has_num: bool = False
    style: str = ""
    section_index: int = 0
    extra: dict = field(default_factory=dict)


_T, _BR, _TAB = qn("w:t"), qn("w:br"), qn("w:tab")


def para_text(p) -> str:
    """Текст абзаца: w:br -> перевод строки, w:tab -> табуляция, неразрывный пробел -> обычный."""
    out = []
    for el in p._p.iter(_T, _BR, _TAB):
        if el.tag == _T:
            out.append(el.text or "")
        elif el.tag == _BR:
            if el.get(qn("w:type")) in (None, "textWrapping"):
                out.append("\n")
        elif el.getparent() is not None and el.getparent().tag == qn("w:r"):
            out.append("\t")
    return "".join(out).replace("\u00a0", " ")


def para_text_raw(p) -> str:
    return "".join(t.text or "" for t in p._p.iter(qn("w:t")))


def has_drawing(p) -> bool:
    el = p._p
    return bool(list(el.iter(qn("w:drawing"))) or list(el.iter(qn("w:pict"))) or list(el.iter(qn("w:object"))))


def _style_chain(style):
    seen = 0
    while style is not None and seen < 20:
        yield style
        style = style.base_style
        seen += 1


def _docdefaults(document):
    root = document.styles.element
    dd = root.find(qn("w:docDefaults"))
    return dd


def eff_pf(document, paragraph, attr: str):
    """Эффективное значение параметра абзаца: direct -> стиль (+цепочка) -> docDefaults."""
    pf = paragraph.paragraph_format
    val = getattr(pf, attr)
    if val is not None:
        return val
    for st in _style_chain(paragraph.style):
        v = getattr(st.paragraph_format, attr)
        if v is not None:
            return v
    return None


def eff_line_spacing(document, paragraph) -> tuple[float | None, str]:
    """Возвращает (значение, правило): ('auto' -> множитель, 'exact'/'atLeast' -> пункты)."""
    ls = eff_pf(document, paragraph, "line_spacing")
    rule = eff_pf(document, paragraph, "line_spacing_rule")
    if ls is None:
        # docDefaults
        dd = _docdefaults(document)
        if dd is not None:
            sp = dd.find(".//" + qn("w:pPrDefault") + "/" + qn("w:pPr") + "/" + qn("w:spacing"))
            if sp is not None and sp.get(qn("w:line")):
                line = int(sp.get(qn("w:line")))
                lr = sp.get(qn("w:lineRule")) or "auto"
                if lr == "auto":
                    return line / 240.0, "auto"
                return line / 20.0, lr
        return 1.0, "auto"
    if isinstance(ls, Length) or rule in (WD_LINE_SPACING.EXACTLY, WD_LINE_SPACING.AT_LEAST):
        pts = ls.pt if isinstance(ls, Length) else float(ls)
        return pts, "exact" if rule == WD_LINE_SPACING.EXACTLY else "atLeast"
    return float(ls), "auto"


def eff_indent_cm(document, paragraph, attr: str) -> float:
    pf = paragraph.paragraph_format
    if getattr(pf, attr) is None:
        # «нумерация отключена» (numId 0) у самого абзаца: Word не берёт отступы из стиля - абзац у левого поля
        ni = paragraph._p.find(qn("w:pPr") + "/" + qn("w:numPr") + "/" + qn("w:numId"))
        if ni is not None and ni.get(qn("w:val")) == "0":
            return 0.0
    v = eff_pf(document, paragraph, attr)
    return round(v.cm, 3) if v is not None else 0.0


def eff_alignment(document, paragraph) -> str:
    a = paragraph.alignment
    if a is None:
        for st in _style_chain(paragraph.style):
            if st.paragraph_format.alignment is not None:
                a = st.paragraph_format.alignment
                break
    names = {0: "left", 1: "center", 2: "right", 3: "justify", 4: "distribute"}
    return names.get(int(a), "left") if a is not None else "left"


def _rfonts_name(rpr) -> str | None:
    if rpr is None:
        return None
    rf = rpr.find(qn("w:rFonts"))
    if rf is None:
        return None
    for att in ("w:ascii", "w:hAnsi", "w:cs", "w:eastAsia"):
        v = rf.get(qn(att))
        if v:
            return v
    for att in ("w:asciiTheme", "w:hAnsiTheme"):
        if rf.get(qn(att)):
            return "theme:" + rf.get(qn(att))
    return None


def default_font(document) -> tuple[str | None, float | None]:
    dd = _docdefaults(document)
    name = size = None
    if dd is not None:
        rpr = dd.find(".//" + qn("w:rPrDefault") + "/" + qn("w:rPr"))
        if rpr is not None:
            name = _rfonts_name(rpr)
            sz = rpr.find(qn("w:sz"))
            if sz is not None:
                size = int(sz.get(qn("w:val"))) / 2.0
    return name, size


def style_font(document, style) -> tuple[str | None, float | None, bool | None, bool | None, bool | None]:
    """Наследуемые (name, size_pt, bold, italic, caps) стиля."""
    name = size = bold = italic = caps = None
    for st in _style_chain(style):
        rpr = st.element.rPr if hasattr(st.element, "rPr") else None
        if rpr is None:
            continue
        if name is None:
            name = _rfonts_name(rpr)
        if size is None:
            sz = rpr.find(qn("w:sz"))
            if sz is not None:
                size = int(sz.get(qn("w:val"))) / 2.0
        if bold is None:
            b = rpr.find(qn("w:b"))
            if b is not None:
                bold = b.get(qn("w:val")) not in ("0", "false")
        if italic is None:
            i = rpr.find(qn("w:i"))
            if i is not None:
                italic = i.get(qn("w:val")) not in ("0", "false")
        if caps is None:
            c = rpr.find(qn("w:caps"))
            if c is not None:
                caps = c.get(qn("w:val")) not in ("0", "false")
    dn, ds = default_font(document)
    return (name or dn, size or ds or 10.0, bold, italic, caps)


def char_style(document, run):
    """Стиль символов run (w:rStyle) или None."""
    rpr = run._r.rPr
    rs = rpr.find(qn("w:rStyle")) if rpr is not None else None
    if rs is None:
        return None
    sid = rs.get(qn("w:val"))
    for st in document.styles:
        if st.style_id == sid:
            return st
    return None


def char_style_font(document, run) -> tuple[str | None, float | None]:
    """(гарнитура, размер) из стиля символов run - с учётом его базовых стилей."""
    cs = char_style(document, run)
    name = size = None
    for st in _style_chain(cs):
        rpr = st.element.rPr if hasattr(st.element, "rPr") else None
        if rpr is None:
            continue
        name = name or _rfonts_name(rpr)
        sz = rpr.find(qn("w:sz"))
        if size is None and sz is not None:
            size = int(sz.get(qn("w:val"))) / 2.0
    return name, size


def run_font(document, paragraph, run) -> dict:
    """Эффективные свойства run: name, size, bold, italic, underline, caps, color (прямое форматирование ->
    стиль символов -> стиль абзаца)."""
    sname, ssize, sbold, sitalic, scaps = style_font(document, paragraph.style)
    rpr = run._r.rPr
    cname, csize = char_style_font(document, run) if rpr is not None and rpr.find(qn("w:rStyle")) is not None \
        else (None, None)
    name = _rfonts_name(rpr) or cname or sname
    size = run.font.size.pt if run.font.size else None
    if size is None:
        size = csize or ssize
    bold = run.font.bold if run.font.bold is not None else sbold
    italic = run.font.italic if run.font.italic is not None else sitalic
    caps = run.font.all_caps if run.font.all_caps is not None else scaps
    color = None
    if rpr is not None:
        c = rpr.find(qn("w:color"))
        if c is not None:
            color = c.get(qn("w:val"))
    under = run.font.underline
    return {"name": name, "size": size, "bold": bool(bold), "italic": bool(italic), "caps": bool(caps),
            "underline": bool(under), "color": color,
            "sup": bool(run.font.superscript), "sub": bool(run.font.subscript)}


def paragraph_font_summary(document, paragraph) -> dict:
    """Сводка по абзацу: множество гарнитур/размеров с весом (число символов)."""
    names: dict = {}
    sizes: dict = {}
    bold_chars = italic_chars = under_chars = total = 0
    colors = set()
    caps_all = True
    for r in paragraph.runs:
        t = r.text or ""
        n = len(t.strip())
        if not n:
            continue
        f = run_font(document, paragraph, r)
        total += n
        names[f["name"]] = names.get(f["name"], 0) + n
        sizes[f["size"]] = sizes.get(f["size"], 0) + n
        if f["bold"]:
            bold_chars += n
        if f["italic"]:
            italic_chars += n
        if f["underline"]:
            under_chars += n
        if f["color"] and f["color"].lower() not in ("000000", "auto"):
            colors.add(f["color"])
        if not f["caps"]:
            caps_all = False
    return {"names": names, "sizes": sizes, "bold_frac": (bold_chars / total) if total else 0,
            "italic_frac": (italic_chars / total) if total else 0,
            "underline_frac": (under_chars / total) if total else 0, "colors": colors, "total": total,
            "caps": caps_all}


def has_numpr(paragraph) -> bool:
    ppr = paragraph._p.pPr
    if ppr is not None and ppr.find(qn("w:numPr")) is not None:
        n = ppr.find(qn("w:numPr")).find(qn("w:numId"))
        if n is not None and n.get(qn("w:val")) != "0":
            return True
    for st in _style_chain(paragraph.style):
        sp = st.element.pPr
        if sp is not None and sp.find(qn("w:numPr")) is not None:
            n = sp.find(qn("w:numPr")).find(qn("w:numId"))
            if n is not None and n.get(qn("w:val")) != "0":
                return True
    return False


def outline_level(paragraph) -> int | None:
    ppr = paragraph._p.pPr
    if ppr is not None:
        ol = ppr.find(qn("w:outlineLvl"))
        if ol is not None:
            v = int(ol.get(qn("w:val")))
            return v if v < 9 else None
    for st in _style_chain(paragraph.style):
        sp = st.element.pPr
        if sp is not None:
            ol = sp.find(qn("w:outlineLvl"))
            if ol is not None:
                v = int(ol.get(qn("w:val")))
                return v if v < 9 else None
    return None


def heading_level_by_style(paragraph) -> int | None:
    name = (paragraph.style.name or "").lower()
    m = re.match(r"(heading|заголовок)\s*(\d)", name)
    if m:
        return int(m.group(2))
    return None


def has_page_break_before(paragraph) -> bool:
    if paragraph.paragraph_format.page_break_before:
        return True
    for st in _style_chain(paragraph.style):
        if st.paragraph_format.page_break_before:
            return True
    return False


def previous_break(paragraph) -> bool:
    """В предыдущем абзаце есть ручной разрыв страницы или разрыв раздела."""
    prev = paragraph._p.getprevious()
    while prev is not None and prev.tag != qn("w:p"):
        prev = prev.getprevious()
    if prev is None:
        return False
    for br in prev.iter(qn("w:br")):
        if br.get(qn("w:type")) == "page":
            return True
    if prev.find(".//" + qn("w:sectPr")) is not None:
        return True
    return False


def iter_body_items(document) -> Iterator[tuple[str, object]]:
    """Элементы тела в порядке документа: ('p', paragraph) / ('tbl', table)."""
    from docx.table import Table
    from docx.text.paragraph import Paragraph
    body = document.element.body

    def walk(parent):
        for ch in parent.iterchildren():
            if ch.tag == qn("w:p"):
                yield "p", Paragraph(ch, document._body)
            elif ch.tag == qn("w:tbl"):
                yield "tbl", Table(ch, document._body)
            elif ch.tag == qn("w:sdt"):   # элемент управления содержимым (оглавление Word, титул из коллекции)
                content = ch.find(qn("w:sdtContent"))
                if content is not None:
                    yield from walk(content)
    yield from walk(body)


def classify_document(document) -> list[ParInfo]:
    """Список ParInfo по абзацам верхнего уровня (вне таблиц) с классами."""
    infos: list[ParInfo] = []
    idx = 0
    section_idx = 0
    seen_first_heading = False
    in_sources = False
    in_toc = False
    prev_note = False
    app_window = 0     # абзацы сразу после «ПРИЛОЖЕНИЕ А»: статус и наименование приложения
    for kind, obj in iter_body_items(document):
        if kind == "tbl":
            continue
        p = obj
        idx += 1
        txt = para_text(p).strip()
        style = p.style.name if p.style is not None else ""
        pi = ParInfo(index=idx, paragraph=p, text=txt, kind="body", style=style,
                     has_drawing=has_drawing(p), has_num=has_numpr(p),
                     page_break_before=has_page_break_before(p), section_index=section_idx)
        if p._p.find(".//" + qn("w:sectPr")) is not None:
            section_idx += 1
        sl = style.lower()
        if sl in CODE_STYLES:
            pi.kind = "code"
            infos.append(pi)
            prev_note = False
            continue
        has_math = paragraph_has_math(p)
        if has_math:
            if not txt.strip("()  0123456789.,;"):
                pi.kind = "formula"
            elif txt.startswith("где") or (infos and infos[-1].kind in ("formula", "where")
                                           and re.match(r"^\S{0,12}\s*[—–-]\s+\S", txt)):
                pi.kind = "where"      # «где …» и строки расшифровки «η — КПД;» (символ - формулой Word)
            else:
                pi.kind = "body"       # формула в строке обычного текста
            infos.append(pi)
            prev_note = False
            continue
        if not txt and not pi.has_drawing:
            pi.kind = "empty"
        elif app_window and not pi.has_drawing and _is_app_title(document, p, txt):
            pi.kind = "appendix_title"
            if RE_APP_STATUS.fullmatch(txt):
                pi.extra["status"] = True
                app_window = 1
            else:
                app_window = 0
        elif sl in ("рисунок", "figure") or (txt.startswith("[") and txt.endswith("]") and "рисунк" in txt.lower()):
            pi.kind = "figure"
            pi.has_drawing = True
        elif sl.startswith(("toc", "оглавление", "содержание")) and not sl.startswith("toc heading"):
            pi.kind = "toc"
        elif RE_TOC_LINE.search(txt) and len(txt) < 200 and in_toc:
            pi.kind = "toc"
        elif RE_APP.match(txt) and len(txt) < 200 and (
                eff_alignment(document, p) in ("center", "right") or txt.isupper()
                or heading_level_by_style(p) is not None or outline_level(p) is not None
                or re.fullmatch(r"\s*(ПРИЛОЖЕНИЕ|Приложение)(\s+([A-ZА-ЯЁ]|\d+))?\s*(\([а-яё]+\))?\s*",
                                txt.split("\n")[0])):
            pi.kind = "appendix_head"
            m = RE_APP.match(txt)
            pi.number = m.group(2) or ""
            lines = [x for x in txt.split("\n") if x.strip()]
            # наименование уже в том же абзаце (через разрыв строки) - отдельной строки не ждём
            app_window = 0 if len(lines) >= 2 and not RE_APP_STATUS.fullmatch(lines[-1].strip()) else 2
            seen_first_heading = True
            in_toc = False
            in_sources = False
        elif (unspace(txt).upper().rstrip(". ") in STRUCT_NAMES
              and unspace(txt) != txt and len(txt) < 90):
            pi.kind = "heading_struct"
            pi.extra["spaced"] = True
            seen_first_heading = True
            up = unspace(txt).upper().rstrip(". ")
            in_toc = up in ("СОДЕРЖАНИЕ", "ОГЛАВЛЕНИЕ")
            in_sources = up in SOURCES_NAMES
        elif (txt.upper().rstrip(". ") in STRUCT_NAMES
              or (RE_HNUM.match(txt) and RE_HNUM.match(txt).group(3).upper().rstrip(". ") in STRUCT_NAMES)) \
                and len(txt) < 90:
            pi.kind = "heading_struct"
            if RE_HNUM.match(txt) and txt.upper().rstrip(". ") not in STRUCT_NAMES:
                pi.extra["numbered"] = True
                txt = RE_HNUM.match(txt).group(3)
            seen_first_heading = True
            up = txt.upper().rstrip(". ")
            in_toc = up in ("СОДЕРЖАНИЕ", "ОГЛАВЛЕНИЕ")
            in_sources = up in SOURCES_NAMES
        elif RE_LST.match(txt) and len(txt) < 300 and not pi.has_drawing:
            pi.kind = "caption_lst"
            pi.number = RE_LST.match(txt).group(1)
        elif RE_FIG.match(txt) and len(txt) < 300 and not pi.has_drawing:
            pi.kind = "caption_fig"
            pi.number = RE_FIG.match(txt).group(2)
        elif fig_typo(txt) and len(txt) < 300 and not pi.has_drawing:
            pi.kind = "caption_fig"
            pi.number = fig_typo(txt).group(2)
            pi.extra["typo"] = fig_typo(txt).group(1)
        elif RE_TBL_CONT.match(txt):
            pi.kind = "caption_tbl_cont"
        elif RE_TBL.match(txt) and len(txt) < 300:
            pi.kind = "caption_tbl"
            pi.number = RE_TBL.match(txt).group(1)
        else:
            lvl = heading_level_by_style(p)
            ol = outline_level(p)
            fs = paragraph_font_summary(document, p) if txt else {"bold_frac": 0}
            m = RE_HNUM.match(txt)
            if lvl is not None or (ol is not None and len(txt) < 200 and not in_sources):
                pi.kind = "heading"
                pi.level = lvl or ((ol or 0) + 1)
                pi.number = m.group(1) if m and RE_HNUM.match(txt) else None
                seen_first_heading = True
                in_toc = False
                in_sources = False
            elif m and fs["bold_frac"] > 0.8 and len(txt) < 150 and not in_sources:
                pi.kind = "heading"
                pi.level = m.group(1).count(".") + 1
                pi.number = m.group(1)
                seen_first_heading = True
                in_toc = False
            elif RE_CONTACT.search(txt) and len(txt) < 300 and (sl.startswith("исполнитель") or fs["sizes"] and
                                                                  max((x for x in fs["sizes"] if x), default=99) <= 12):
                pi.kind = "executor"
            elif RE_NOTE.match(txt) or sl in ("примечание", "note") or (prev_note and re.match(r"^\d+\s+\S", txt) and len(txt) < 400):
                pi.kind = "note"
            elif in_sources:
                pi.kind = "source"
            elif RE_LIST.match(txt):
                pi.kind = "list_item"
            elif pi.has_num and _auto_list_level(document, p, style):
                pi.kind = "list_item"          # список Word с автоматическим маркером / номером «1)»
                pi.extra["auto_list"] = _auto_list_level(document, p, style)
            elif m and not in_sources and len(txt) > 20:
                pi.kind = "numbered_item"
                pi.number = m.group(1)
            elif txt.startswith("где ") or txt == "где":
                pi.kind = "where"
            elif infos and infos[-1].kind == "where" and RE_WHERE_ITEM.match(txt):
                pi.kind = "where"      # следующая строка расшифровки: «m — масса, кг;»
            else:
                pi.kind = "body"
        if not seen_first_heading and pi.kind in ("body", "empty", "list_item", "numbered_item"):
            pi.extra["pre_heading"] = True
        prev_note = pi.kind == "note" and (txt.startswith("Примечания") or prev_note)
        if pi.kind not in ("empty", "appendix_head", "appendix_title") and app_window:
            app_window = 0
        infos.append(pi)
    _mark_title_zone(infos)
    _mark_figure_titles(infos, document)
    return infos


def _mark_figure_titles(infos: list, document) -> None:
    """Тематический заголовок над иллюстрацией (ЕСПД 19.106 п. 2.3.1): короткая строка по центру без точки
    непосредственно перед рисунком - не основной текст."""
    for k, pi in enumerate(infos[:-1]):
        nxt = infos[k + 1]
        if pi.kind == "body" and pi.text and len(pi.text) < 200 and not pi.text.endswith((".", ":", ";")) \
                and (nxt.kind == "figure" or (nxt.has_drawing and not nxt.text)) \
                and eff_alignment(document, pi.paragraph) == "center" and not pi.extra.get("title_page"):
            pi.kind = "figure_title"


RE_WHERE_ITEM = re.compile(r"^\S{1,12}(?:\s\S{1,6})?\s+[—–-]\s+\S.{0,250}[;.,]$", re.S)
RE_APP_STATUS = re.compile(r"\(\s*(обязательное|рекомендуемое|справочное|информационное)\s*\)", re.I)


def _is_app_title(document, p, txt: str) -> bool:
    """Строка статуса «(обязательное)» или наименование приложения (короткая строка без точки,
    по центру / полужирная / стилем заголовка приложения) сразу после «ПРИЛОЖЕНИЕ А»."""
    if RE_APP_STATUS.fullmatch(txt):
        return True
    if len(txt) > 200 or txt.endswith((".", ":", ";")) or RE_FIG.match(txt) or RE_TBL.match(txt):
        return False
    sname = (p.style.name if p.style is not None else "").lower()
    if "приложени" in sname or "appendix" in sname or heading_level_by_style(p) is not None:
        return True
    fs = paragraph_font_summary(document, p)
    return eff_alignment(document, p) == "center" or fs["bold_frac"] > 0.8 or (txt.isupper() and len(txt) > 3)


def _has_page_break_inside(p) -> bool:
    return any(b.get(qn("w:type")) == "page" for b in p._p.iter(qn("w:br")))


def _mark_title_zone(infos: list) -> None:
    """Титульный лист: абзацы до первого заголовка / содержания / разрыва страницы или раздела.
    Его вёрстку (выравнивание, интервалы, размеры) задаёт форма титула, а не правила основного текста.
    Зона признаётся, только если после неё документ продолжается (есть заголовок или разрыв)."""
    end = None
    for k, pi in enumerate(infos):
        if pi.kind in ("heading", "heading_struct", "appendix_head", "toc"):
            end = k
            break
        if k > 0 and pi.page_break_before:
            end = k
            break
        if _has_page_break_inside(pi.paragraph) or pi.paragraph._p.find(".//" + qn("w:sectPr")) is not None:
            end = k + 1
            break
    if not end or end > 80:
        return
    if not any(i.text for i in infos[:end]):
        return
    # титул без разрыва страницы: он кончается строкой «Город год» (ГОСТ 7.32 п. 6.10 - место и год внизу листа);
    # текст после неё («Цель работы: …») - уже не титул, даже если до первого заголовка нет разрыва
    if not any(_has_page_break_inside(i.paragraph) or i.page_break_before for i in infos[1:end]):
        for j in range(end - 1, -1, -1):
            if RE_CITY_YEAR.match(infos[j].text.strip()):
                if any(i.text.strip() for i in infos[j + 1:end]):
                    end = j + 1
                break
    for pi in infos[:end]:
        pi.extra["title_page"] = True


RE_CITY_YEAR = re.compile(r"^[А-ЯЁ][А-Яа-яЁё.\- ]{1,40}?[ ,–—-]+(?:19|20)\d{2}(?:\s*г\.?)?$")


def table_header_rows(tbl_el) -> int:
    """Число строк головки: строки с признаком «повторять как заголовок»; иначе первая строка плюс строки,
    продолжающие вертикальное объединение, начатое в головке (двухъярусная шапка)."""
    trs = tbl_el.findall(qn("w:tr"))
    if not trs:
        return 0
    marked = [k for k, tr in enumerate(trs) if tr.find(qn("w:trPr") + "/" + qn("w:tblHeader")) is not None]
    if marked:
        return marked[-1] + 1
    n = 1
    while n < len(trs):
        cont = [vm for vm in trs[n].iter(qn("w:vMerge")) if (vm.get(qn("w:val")) or "continue") == "continue"]
        if not cont:
            break
        n += 1
    return n if n < len(trs) else 1


def section_info(document) -> list[dict]:
    out = []
    for i, s in enumerate(document.sections):
        out.append({
            "index": i,
            "width_mm": round(s.page_width.mm, 1) if s.page_width else None,
            "height_mm": round(s.page_height.mm, 1) if s.page_height else None,
            "left_mm": round(s.left_margin.mm, 1) if s.left_margin is not None else None,
            "right_mm": round(s.right_margin.mm, 1) if s.right_margin is not None else None,
            "top_mm": round(s.top_margin.mm, 1) if s.top_margin is not None else None,
            "bottom_mm": round(s.bottom_margin.mm, 1) if s.bottom_margin is not None else None,
            "header_mm": round(s.header_distance.mm, 1) if s.header_distance is not None else None,
            "footer_mm": round(s.footer_distance.mm, 1) if s.footer_distance is not None else None,
            "title_pg": s._sectPr.find(qn("w:titlePg")) is not None,
            "orientation": "landscape" if (s.page_width and s.page_height and s.page_width > s.page_height) else "portrait",
        })
    return out


def element_section_index(document, el) -> int:
    """Номер раздела Word (с 0), в котором стоит элемент тела (абзац, таблица): раздел заканчивается абзацем
    с w:sectPr."""
    body = document.element.body
    top = el
    while top.getparent() is not None and top.getparent() is not body:
        top = top.getparent()
    idx = 0
    for ch in body.iterchildren():
        if ch is top:
            break
        if ch.tag == qn("w:p") and ch.find(qn("w:pPr") + "/" + qn("w:sectPr")) is not None:
            idx += 1
    return min(idx, len(document.sections) - 1)


def landscape_text_width_cm(document, el) -> float | None:
    """Ширина области текста альбомного раздела, в котором стоит элемент; None - раздел книжный."""
    s = document.sections[element_section_index(document, el)]
    if not (s.page_width and s.page_height and s.page_width > s.page_height):
        return None
    return (s.page_width - (s.left_margin or 0) - (s.right_margin or 0)) / 360000


def header_footer_page_fields(section) -> dict:
    """Где в колонтитулах есть поле PAGE и каково выравнивание содержащего абзаца."""
    res = {"header": None, "footer": None, "first_header": None, "first_footer": None}
    for key, hf in (("header", section.header), ("footer", section.footer),
                    ("first_header", section.first_page_header), ("first_footer", section.first_page_footer)):
        try:
            for p in hf.paragraphs:
                xml = p._p.xml
                if "PAGE" in xml and ("instrText" in xml or "fldSimple" in xml):
                    a = p.alignment
                    res[key] = {0: "left", 1: "center", 2: "right", 3: "justify"}.get(int(a), "left") if a is not None else "left"
                    break
            else:
                # поле может быть внутри таблицы колонтитула
                if "PAGE" in hf._element.xml and "instrText" in hf._element.xml:
                    res[key] = "in_table"
        except Exception:
            pass
    return res


# ------------------------------------------------------------------ нумерация (numbering.xml) --
def _numbering_root(document):
    try:
        return document.part.numbering_part.element
    except Exception:
        return None


def _para_numpr(paragraph):
    """(numId, ilvl) абзаца с учётом стиля или None."""
    ppr = paragraph._p.pPr
    num_id = ilvl = None
    if ppr is not None and ppr.find(qn("w:numPr")) is not None:
        np_ = ppr.find(qn("w:numPr"))
        n = np_.find(qn("w:numId"))
        l = np_.find(qn("w:ilvl"))
        if n is not None:
            num_id = n.get(qn("w:val"))
        if l is not None:
            ilvl = int(l.get(qn("w:val")))
    if num_id is None or ilvl is None:
        for st in _style_chain(paragraph.style):
            sp = st.element.pPr
            if sp is not None and sp.find(qn("w:numPr")) is not None:
                np_ = sp.find(qn("w:numPr"))
                n = np_.find(qn("w:numId"))
                l = np_.find(qn("w:ilvl"))
                if num_id is None and n is not None:
                    num_id = n.get(qn("w:val"))
                if ilvl is None and l is not None:
                    ilvl = int(l.get(qn("w:val")))
                if num_id is not None:
                    break
    if num_id is None or num_id == "0":
        return None
    return num_id, (ilvl or 0)


def numbering_level(document, paragraph) -> dict | None:
    """{'fmt': 'decimal'|'bullet'|..., 'text': '%1.%2', 'suff': 'space'|'tab'|'nothing'} для автонумерованного абзаца."""
    npr = _para_numpr(paragraph)
    root = _numbering_root(document)
    if npr is None or root is None:
        return None
    num_id, ilvl = npr
    abs_id = None
    for num in root.findall(qn("w:num")):
        if num.get(qn("w:numId")) == num_id:
            a = num.find(qn("w:abstractNumId"))
            abs_id = a.get(qn("w:val")) if a is not None else None
            # переопределение уровня
            for lo in num.findall(qn("w:lvlOverride")):
                if lo.get(qn("w:ilvl")) == str(ilvl) and lo.find(qn("w:lvl")) is not None:
                    return _lvl_dict(lo.find(qn("w:lvl")))
            break
    if abs_id is None:
        return None
    for an in root.findall(qn("w:abstractNum")):
        if an.get(qn("w:abstractNumId")) == abs_id:
            for lvl in an.findall(qn("w:lvl")):
                if lvl.get(qn("w:ilvl")) == str(ilvl):
                    return _lvl_dict(lvl)
    return None


def _auto_list_level(document, paragraph, style_name: str = "") -> dict | None:
    """Автоматический список Word, похожий на перечисление: маркер (bullet), «1)», «а)», либо «1.» в стиле списка."""
    lv = numbering_level(document, paragraph)
    if not lv:
        return None
    fmt, text = lv.get("fmt") or "", lv.get("text") or ""
    if fmt == "bullet":
        return lv
    if ")" in text:
        return lv
    if re.fullmatch(r"%\d\.", text) and (re.search(r"list|спис|compact", style_name, re.I)
                                         or not re.search(r"heading|заголов", style_name, re.I)):
        return lv      # «1.», «2.» - нумерованный список Word (в т. ч. стиль Compact из pandoc)
    return None


def _lvl_dict(lvl) -> dict:
    def val(tag):
        e = lvl.find(qn(tag))
        return e.get(qn("w:val")) if e is not None else None
    ind = lvl.find(qn("w:pPr") + "/" + qn("w:ind"))
    left = int(ind.get(qn("w:left")) or ind.get(qn("w:start")) or 0) / TWIP_PER_CM if ind is not None else 0.0
    return {"fmt": val("w:numFmt"), "text": val("w:lvlText"), "suff": val("w:suff") or "tab",
            "ilvl": int(lvl.get(qn("w:ilvl")) or 0), "left_cm": round(left, 2)}


# ----------------------------------------------------------------- прочие признаки --
def footnote_texts(document) -> dict[str, str]:
    """{id сноски: текст} из footnotes.xml (пусто, если сносок нет)."""
    out: dict[str, str] = {}
    try:
        for rel in document.part.rels.values():
            if not rel.reltype.endswith("/footnotes"):
                continue
            part = rel.target_part
            root = getattr(part, "_element", None)
            if root is None:
                from lxml import etree
                root = etree.fromstring(part.blob)
            for fn in root.iter(qn("w:footnote")):
                if fn.get(qn("w:type")) in ("separator", "continuationSeparator", "continuationNotice"):
                    continue
                out[fn.get(qn("w:id"))] = "".join(t.text or "" for t in fn.iter(qn("w:t"))).replace(" ", " ")
    except Exception:
        pass
    return out


def text_with_footnotes(p, notes: dict[str, str]) -> str:
    """Текст абзаца, в котором на месте знака сноски вставлен текст сноски (порядок упоминания источников)."""
    if not notes:
        return para_text(p)
    parts = []
    for el in p._p.iter(_T, qn("w:footnoteReference")):
        parts.append(el.text or "" if el.tag == _T else f" {notes.get(el.get(qn('w:id')), '')} ")
    return "".join(parts).replace(" ", " ")


def count_tracked_changes(document) -> int:
    root = document.element
    return len(list(root.iter(qn("w:ins")))) + len(list(root.iter(qn("w:del"))))


def has_comments(document) -> bool:
    try:
        for rel in document.part.rels.values():
            if rel.reltype.endswith("/comments"):
                return True
    except Exception:
        pass
    return False


def has_toc_field(document) -> bool:
    for it in document.element.iter(qn("w:instrText")):
        if (it.text or "").strip().upper().startswith("TOC"):
            return True
    for it in document.element.iter(qn("w:fldSimple")):
        if (it.get(qn("w:instr")) or "").strip().upper().startswith("TOC"):
            return True
    return False


def paragraph_has_math(p) -> bool:
    return bool(list(p._p.iter("{http://schemas.openxmlformats.org/officeDocument/2006/math}oMath")))


def manual_line_breaks(p) -> int:
    n = 0
    for br in p._p.iter(qn("w:br")):
        if br.get(qn("w:type")) in (None, "textWrapping"):
            n += 1
    return n


def has_highlight(p) -> bool:
    return bool(list(p._p.iter(qn("w:highlight"))))


# ------------------------------------------------------------------------- CLI: дамп --
def dump(path: str, limit: int | None = None, only: str | None = None) -> str:
    d = Document(path)
    lines = []
    for s in section_info(d):
        lines.append(f"[раздел {s['index'] + 1}] {s['width_mm']}x{s['height_mm']} мм {s['orientation']}; поля л/п/в/н = "
                     f"{s['left_mm']}/{s['right_mm']}/{s['top_mm']}/{s['bottom_mm']} мм; титульная-страница-особо={s['title_pg']}; "
                     f"номер страницы: {header_footer_page_fields(d.sections[s['index']])}")
    nm, sz = default_font(d)
    lines.append(f"[по умолчанию] шрифт {nm}, {sz} пт")
    n = 0
    for pi in classify_document(d):
        if only and pi.kind != only:
            continue
        p = pi.paragraph
        fs = paragraph_font_summary(d, p) if pi.text else {"names": {}, "sizes": {}}
        ls, rule = eff_line_spacing(d, p)
        font = ",".join(str(k) for k in fs["names"]) or "-"
        size = ",".join(str(k) for k in fs["sizes"]) or "-"
        lines.append(f"{pi.index:>4} {pi.kind:<16} стиль={pi.style[:22]:<22} {eff_alignment(d, p):<7} "
                     f"отст={eff_indent_cm(d, p, 'first_line_indent')} инт={ls:.2f}/{rule} {font} {size}пт  {pi.text[:60]!r}")
        n += 1
        if limit and n >= limit:
            lines.append("…")
            break
    lines.append(f"[таблиц: {len(d.tables)}]")
    return "\n".join(lines)


if __name__ == "__main__":
    from cli_util import utf8_console; utf8_console()
    import argparse
    ap = argparse.ArgumentParser(description="Структура и фактическое форматирование .docx (для анализа перед правкой)")
    ap.add_argument("docx")
    ap.add_argument("--limit", type=int)
    ap.add_argument("--kind", help="показывать только этот тип абзацев (heading, body, caption_fig, ...)")
    a = ap.parse_args()
    print(dump(a.docx, a.limit, a.kind))
