#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Генератор Word-документов по ГОСТ (7.32-2017, Р 2.105-2019, 19.106-78) на python-docx.

    from gost_builder import GostDocument
    doc = GostDocument("7.32", overrides={"margin_left_mm": 25})   # ГОСТ по умолчанию + ваши параметры
    doc.title_page_work(...)                                        # титульный лист (см. builder_titles.py)
    doc.toc()
    doc.structural_heading("ВВЕДЕНИЕ"); doc.paragraph("Текст ... рисунок {fig:scheme} ... [{src:ivanov}]")
    doc.heading("Анализ предметной области", 1)
    doc.figure("scheme.png", "Схема установки", key="scheme")
    doc.table(["Показатель", "Значение"], [["A", "1"]], "Результаты", key="res")
    doc.formula("E = m c^2", key="e", where=[("E", "энергия, Дж"), ("m", "масса, кг")])
    doc.sources([{"key": "ivanov", "record": {...}}, {"key": "gost", "text": "ГОСТ 7.32–2017 ..."}])
    doc.appendix("Исходные данные")
    doc.save("report.docx")

Токены в тексте (подставляются при сохранении, поддерживают ссылки «вперёд»):
    {fig:key} -> 1 / А.1   {tbl:key}   {eq:key} -> (1)   {app:key} -> А   {sec:key} -> 2.1
    {src:a} -> [1]   {src:a,b} -> [1, 2]   {src:a|с. 15} -> [1, с. 15]
Разметка: *курсив*, **жирный**, ^верхний^, ~нижний~.   Экранирование: \\*  \\^  \\~
"""
from __future__ import annotations

import os
import re
import shutil
import subprocess
import sys
from typing import Any, Iterable

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

from docx import Document
from docx.enum.style import WD_STYLE_TYPE
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Mm, Pt

import biblio
import ooxml as ox
from gost_profiles import Profile, get_profile, russian_letters_for_lists

TOKEN_RE = re.compile(r"\{(fig|tbl|eq|app|sec|src|lst):([^}]+)\}")
MARK_RE = re.compile(r"(\*\*.+?\*\*|(?<!\\)\*.+?(?<!\\)\*|\^.+?\^|~.+?~)")
CODE_STYLE = "Листинг"   # стиль текста программы (моноширинный); валидатор и исправитель его не трогают


def split_footnotes(text: str) -> list[tuple[str, str]]:
    """«Текст{fn:сноска {src:a|15}} дальше» -> [("text", "Текст"), ("fn", "сноска {src:a|15}"), ("text", " дальше")].
    Внутри сноски допускаются токены в фигурных скобках (учитывается вложенность)."""
    out, i, n = [], 0, len(text)
    while True:
        j = text.find("{fn:", i)
        if j < 0:
            break
        depth, k = 0, j
        while k < n:
            if text[k] == "{":
                depth += 1
            elif text[k] == "}":
                depth -= 1
                if depth == 0:
                    break
            k += 1
        if k >= n:
            break   # нет закрывающей скобки - оставляем как текст
        if j > i:
            out.append(("text", text[i:j]))
        out.append(("fn", text[j + 4:k].strip()))
        i = k + 1
    if i < n:
        out.append(("text", text[i:]))
    return out


def text_width_cm(p: dict) -> float:
    return (p["width_mm"] - p["margin_left_mm"] - p["margin_right_mm"]) / 10.0


def ensure_heading_styles(doc) -> None:
    """Стили «Heading 1-3» есть не в каждом файле: Word хранит в styles.xml только использованные стили,
    и в документе без заголовков их нет. Создаём недостающие как встроенные (не пользовательские)."""
    for i in (1, 2, 3):
        name = f"Heading {i}"
        try:
            doc.styles[name]
            continue
        except KeyError:
            pass
        st = doc.styles.add_style(name, WD_STYLE_TYPE.PARAGRAPH)
        st.element.attrib.pop(qn("w:customStyle"), None)   # встроенный стиль, а не «пользовательский heading 1»
        st.base_style = doc.styles["Normal"]
        st.quick_style = True


class GostDocument:
    def __init__(self, standard: str = "7.32", overrides: dict | None = None,
                 title: str | None = None, author: str | None = None, document=None):
        """document - существующий docx.Document: стили, нумерация, поля и колонтитулы настраиваются в нём
        (режим исправления готового файла, см. gost_fixer.py)."""
        self.profile: Profile = get_profile(standard, overrides)
        self.P = self.profile.data
        self.std = self.P["id"]
        self.doc = document if document is not None else Document()
        if document is None or title:
            self.doc.core_properties.title = title or ""
        if document is None or author:
            self.doc.core_properties.author = author or ""
        self.doc.core_properties.language = self.P.get("language", "ru-RU")
        # реестр нумерации
        self.counters = {"fig": 0, "tbl": 0, "eq": 0, "lst": 0}
        self.h = [0, 0, 0, 0]
        self.reg: dict[str, dict[str, str]] = {"fig": {}, "tbl": {}, "eq": {}, "app": {}, "sec": {}, "lst": {}}
        self._landscape = False
        self.sources_defs: dict[str, dict] = {}
        self.sources_order: list[str] = []
        self.sources_anchor = None
        self._toc_entries: list[dict] = []
        self._toc_placeholder = None
        self._toc_elements: list = []
        self._bm_id = 1000
        self._app_letters: list[str] = []
        self._cur_app: str | None = None
        self._app_num_id: int | None = None
        self._after_table = False
        self._footnotes: ox.FootnoteManager | None = None
        self._first_in_app = {"fig": False, "tbl": False, "eq": False}
        self.warnings: list[str] = []
        if self.profile.unknown:
            self.warnings.append("неизвестные параметры профиля (не применены, проверьте написание): "
                                 + ", ".join(self.profile.unknown))
        self._setup()

    # ===================================================================== настройка ==
    def _setup(self):
        P = self.P
        d = self.doc
        ensure_heading_styles(d)
        fname = P["font"]["name"]; fsize = P["font"]["size_pt"]
        ox.set_doc_defaults(d, fname, fsize, P.get("language", "ru-RU"))
        sec = d.sections[0]
        ox.section_setup(sec, P["page"])
        # Normal
        normal = d.styles["Normal"]
        ox.style_set_font(normal, fname, fsize)
        b = P["body"]
        pf = normal.paragraph_format
        pf.line_spacing = b["line_spacing"]
        pf.first_line_indent = Cm(b["first_line_indent_cm"])
        pf.space_before = Pt(b["space_before_pt"]); pf.space_after = Pt(b["space_after_pt"])
        pf.alignment = ox.ALIGN[b["alignment"]]
        pf.widow_control = bool(b["widow_control"])
        # заголовок структурного элемента
        sh = P["struct_heading"]
        self.st_struct = self._mk_style("Заголовок структурного элемента", size=sh["size_pt"], bold=sh["bold"],
                                        align=sh["alignment"], before=sh["space_before_pt"], after=sh["space_after_pt"],
                                        line=sh["line_spacing"], first=sh["first_line_indent_cm"], keep_next=True,
                                        page_break=sh["page_break_before"])
        self.st_toc_title = self._mk_style("Заголовок содержания", size=sh["size_pt"], bold=sh["bold"],
                                           align=sh["alignment"], before=sh["space_before_pt"], after=sh["space_after_pt"],
                                           line=sh["line_spacing"], first=sh["first_line_indent_cm"], keep_next=True,
                                           page_break=sh["page_break_before"])
        # заголовки разделов (встроенные Heading 1-3) + многоуровневая нумерация
        for i, key in ((1, "heading1"), (2, "heading2"), (3, "heading3")):
            cfg = P[key]
            st = d.styles[f"Heading {i}"]
            ox.style_set_font(st, fname, cfg["size_pt"], bold=cfg["bold"], italic=False)
            st.base_style = normal
            pfh = st.paragraph_format
            pfh.alignment = ox.ALIGN[cfg["alignment"]]
            pfh.line_spacing = cfg["line_spacing"]
            pfh.space_before = Pt(cfg["space_before_pt"]); pfh.space_after = Pt(cfg["space_after_pt"])
            pfh.first_line_indent = Cm(cfg["first_line_indent_cm"])
            pfh.keep_with_next = True; pfh.keep_together = True
            pfh.page_break_before = bool(cfg["page_break_before"])
            ox.style_set_outline_level(st, i - 1)
            if cfg.get("caps"):
                st.element.get_or_add_rPr().append(OxmlElement("w:caps"))
        hn = P["heading_numbering"]
        tp = "." if hn["trailing_period"] else ""
        lv_cfg = []
        for i in range(4):
            key = ("heading1", "heading2", "heading3", "heading3")[i]
            cfg = P[key]
            lv_cfg.append({
                "text": ".".join(f"%{j + 1}" for j in range(i + 1)) + tp,
                "fmt": "decimal", "style_id": (d.styles[f"Heading {i + 1}"].style_id if i < 3 else None),
                "suff": "space", "first_line_cm": cfg["first_line_indent_cm"] if i < 3 else b["first_line_indent_cm"],
                # начертание номера - как у абзаца (заголовок - полужирный, пункт без заголовка - обычный)
                "left_cm": 0, "bold": None,
            })
        self.num_head = ox.add_multilevel_numbering(d, lv_cfg, "ГОСТ нумерация разделов")
        for i in range(3):
            ox.style_link_numbering(d.styles[f"Heading {i + 1}"], self.num_head, i)
        # подписи
        cp = P["caption"]
        self.st_cap_fig = self._mk_style("Подпись рисунка", size=cp["figure"].get("size_pt"), align=cp["figure"]["alignment"],
                                         before=cp["figure"].get("space_before_pt", 6), after=cp["figure"].get("space_after_pt", 14),
                                         line=cp["figure"].get("line_spacing", 1.0), first=0)
        self.st_cap_tbl = self._mk_style("Название таблицы", size=cp["table"].get("size_pt"), align=cp["table"]["alignment"],
                                         before=cp["table"].get("space_before_pt", 12), after=cp["table"].get("space_after_pt", 6),
                                         line=cp["table"].get("line_spacing", 1.0), first=0, keep_next=True)
        tb = P["table"]
        self.st_cell = self._mk_style("Текст таблицы", size=tb["font_size_pt"], align="left", before=0, after=0,
                                      line=tb["line_spacing"], first=tb["cell_first_line_indent_cm"])
        self.st_figure = self._mk_style("Рисунок", align="center", before=6, after=0, line=1.0, first=0, keep_next=True)
        self.st_formula_where = self._mk_style("Пояснение формулы", align="justify",
                                               line=b["line_spacing"], first=P["formula"]["where_first_line_indent_cm"])
        self.st_list = self._mk_style("Перечисление", align="justify", line=b["line_spacing"],
                                      first=P["lists"]["first_line_indent_cm"], left=P["lists"]["left_indent_cm"])
        note_size = P["note"].get("size_pt")
        self.st_note = self._mk_style("Примечание", size=note_size, align="justify", line=b["line_spacing"],
                                      first=P["note"]["first_line_indent_cm"])
        self.st_source = self._mk_style("Источник", align="justify", line=P["sources"].get("line_spacing") or b["line_spacing"],
                                        first=0)
        self.st_app = self._mk_style("Заголовок приложения", size=sh["size_pt"], bold=P["appendix"]["title_bold"],
                                     align=P["appendix"]["alignment"], before=0, after=sh["space_after_pt"],
                                     line=sh["line_spacing"], first=0, keep_next=True,
                                     page_break=P["appendix"]["page_break_before"])
        self.st_plain = self._mk_style("Без отступа", align="justify", first=0)
        for i in (1, 2, 3):
            self._mk_toc_style(i)
        # номера пунктов (ЕСКД/ЕСПД/7.32 «1.1.1» без заголовка)
        self._setup_header_footer(sec)
        if P["frame"].get("enabled"):
            self._setup_frame(sec)
        self._fn_marker_paren = self.std in ("2.105", "19.106")

    def _mk_style(self, name, base="Normal", size=None, bold=None, align=None, before=None, after=None,
                  line=None, first=None, left=None, keep_next=None, page_break=None, outline=None, caps=None,
                  italic=None):
        styles = self.doc.styles
        try:
            st = styles[name]
        except KeyError:
            st = styles.add_style(name, WD_STYLE_TYPE.PARAGRAPH)
        st.base_style = styles[base]
        st.quick_style = True
        if size is not None or bold is not None or caps or italic is not None:
            ox.style_set_font(st, self.P["font"]["name"], size or self.P["font"]["size_pt"], bold=bold,
                              italic=italic, caps=caps)
        pf = st.paragraph_format
        if align:
            pf.alignment = ox.ALIGN[align]
        if before is not None:
            pf.space_before = Pt(before)
        if after is not None:
            pf.space_after = Pt(after)
        if line is not None:
            pf.line_spacing = line
        if first is not None:
            pf.first_line_indent = Cm(first)
        if left is not None:
            pf.left_indent = Cm(left)
        if keep_next is not None:
            pf.keep_with_next = keep_next
        if page_break is not None:
            pf.page_break_before = bool(page_break)
        if outline is not None:
            ox.style_set_outline_level(st, outline)
        return st

    def _mk_toc_style(self, level: int):
        T = self.P["toc"]
        st = self._mk_style(f"toc {level}", line=T["line_spacing"], first=0, align="left", before=0, after=0,
                            size=T.get("size_pt"))
        return st

    # ---------------------------------------------------------- колонтитулы, рамка -----
    def _setup_header_footer(self, sec):
        pn = self.P["page_numbers"]
        P = self.P
        if not pn.get("enabled", True) or pn["position"] == "none":
            return
        pos = pn["position"]
        where, al = pos.split("_")
        skip_first = pn.get("skip_first_page", True)
        ox.section_title_pg(sec, skip_first)
        target = sec.header if where == "top" else sec.footer
        target.is_linked_to_previous = False
        p = target.paragraphs[0] if target.paragraphs else target.add_paragraph()
        p.style = self.doc.styles["Normal"]
        ox.para_fmt(p, align=al, first_line_cm=0, line_spacing=1.0, before_pt=0, after_pt=0)
        fmt = pn.get("format", "{n}")
        pre, post = fmt.split("{n}")
        if pre:
            r = p.add_run(pre)
        ox.add_field(p, "PAGE", "1", font_name=P["font"]["name"], size_pt=pn.get("size_pt") or P["font"]["size_pt"])
        if post:
            p.add_run(post)
        if skip_first:
            first = sec.first_page_header if where == "top" else sec.first_page_footer
            first.is_linked_to_previous = False

    def _setup_frame(self, sec):
        """Рамка ЕСКД (20/5/5/5 мм) + основная надпись: форма 2 на первом листе, 2а - далее."""
        fr = self.P["frame"]
        pg = self.P["page"]
        w = pg["width_mm"] - fr["left_mm"] - fr["right_mm"]
        h = pg["height_mm"] - fr["top_mm"] - fr["bottom_mm"]
        ox.section_title_pg(sec, True)
        for hdr in (sec.header, sec.first_page_header):
            hdr.is_linked_to_previous = False
            ox.add_page_frame(hdr, fr["left_mm"], fr["top_mm"], w, h)
        self.frame_info = {"designation": "", "name": "", "organization": "", "developer": "", "checker": "",
                           "norm": "", "approver": "", "tcontrol": "", "lit": ""}

    def end_title_section(self) -> bool:
        """Титульный лист - отдельным разделом без рамки и основной надписи (ЕСКД: титул - лист 1, но штампа на нём
        нет). Колонтитулы с рамкой переходят в раздел текста: форма 2 - на его первом листе (обычно «Содержание»),
        2а - далее; нумерация листов продолжается. Без рамки ничего не делает (False)."""
        if not self.P["frame"].get("enabled"):
            return False
        from docx.enum.section import WD_SECTION
        from docx.enum.text import WD_LINE_SPACING
        self.doc.add_section(WD_SECTION.NEW_PAGE)
        body = self.doc.element.body
        sentinel = body.find(qn("w:sectPr"))
        carrier = None
        for p in reversed(body.findall(qn("w:p"))):
            if p.find(qn("w:pPr") + "/" + qn("w:sectPr")) is not None:
                carrier = p
                break
        title_sp = carrier.find(qn("w:pPr") + "/" + qn("w:sectPr"))
        for k, ref in enumerate(title_sp.xpath("w:headerReference|w:footerReference")):
            sentinel.insert(k, ref)          # ссылки на колонтитулы с рамкой - разделу текста
        for e in title_sp.findall(qn("w:titlePg")):
            title_sp.remove(e)
        # абзац-носитель разрыва раздела - крошечный, чтобы не вытолкнуть титул на второй лист
        from docx.text.paragraph import Paragraph
        cp = Paragraph(carrier, self.doc._body)
        ox.para_fmt(cp, first_line_cm=0, before_pt=0, after_pt=0)
        cp.paragraph_format.line_spacing = Pt(1)
        cp.paragraph_format.line_spacing_rule = WD_LINE_SPACING.EXACTLY
        self._title_section = True
        return True

    def set_main_inscription(self, designation: str = "", name: str = "", organization: str = "",
                             developer: str = "", checker: str = "", norm_controller: str = "",
                             approver: str = "", tech_controller: str = "", literal: str = ""):
        """Заполнить основную надпись (формы 2 / 2а ГОСТ 2.104). Вызывать до save()."""
        if not self.P["frame"].get("enabled"):
            self.warnings.append("set_main_inscription: рамка выключена (overrides={'frame': True} для профиля 2.105)")
            return
        self.frame_info.update(designation=designation, name=name, organization=organization,
                               developer=developer, checker=checker, norm=norm_controller, approver=approver,
                               tcontrol=tech_controller, lit=literal)

    def _build_inscription(self):
        sec = self.doc.sections[-1]
        fr = self.P["frame"]
        info = self.frame_info
        fname = self.P["font"]["name"]
        gap_mm = fr["text_gap_vertical_mm"]
        for kind, footer in (("2", sec.first_page_footer), ("2a", sec.footer)):
            footer.is_linked_to_previous = False
            for p in list(footer.paragraphs)[1:]:
                p._p.getparent().remove(p._p)
            p0 = footer.paragraphs[0]
            for r in list(p0.runs):
                r._r.getparent().remove(r._r)
            ox.para_fmt(p0, line_spacing=1.0, before_pt=0, after_pt=0, first_line_cm=0)
            p0.paragraph_format.line_spacing = Pt(gap_mm * 2.835)
            from docx.enum.text import WD_LINE_SPACING
            p0.paragraph_format.line_spacing_rule = WD_LINE_SPACING.EXACTLY
            self._inscription_table(footer, kind, info, fname, fr)
            # таблица должна быть последней, абзац-распорка - первым
        # нижняя граница текста: распорка + таблица 2a
        # (верхнее поле уже задано профилем)

    def _inscription_table(self, footer, kind, info, fname, fr):
        # Реконструкция геометрии форм 2 и 2а ГОСТ 2.104-2006 (185 мм): сверять с действующей редакцией
        if kind == "2":
            cols = [7, 10, 23, 15, 10, 70, 5, 5, 5, 15, 20]
            rows = 8
        else:
            cols = [7, 10, 23, 15, 10, 110, 10]
            rows = 3
        t = footer.add_table(rows, len(cols), Mm(sum(cols)))
        ox.set_table_borders(t, "all", sz=8)
        ox.set_table_width(t, [c / 10 for c in cols])
        ox.set_cell_margins(t, 0.3)
        ox.table_alignment(t, "left")
        # основная надпись должна начинаться от левой линии рамки (поле текста шире рамки на text_gap + 2 мм)
        ox.set_table_indent(t, -(self.P["page"]["margin_left_mm"] - fr["left_mm"]))
        for r in t.rows:
            ox.set_row_height(r, 5, exact=True)

        def put(cell, text, size=9, align="center", italic=True):
            cell.text = ""
            p = cell.paragraphs[0]
            p.style = self.doc.styles["Normal"]
            ox.para_fmt(p, align=align, first_line_cm=0, line_spacing=1.0, before_pt=0, after_pt=0)
            if text:
                r = p.add_run(text)
                ox.apply_run_font(r, fname, size, italic=italic)
            ox.set_cell_valign(cell, "center")
            return p

        def put_field(cell, instr, cached="1", size=11):
            cell.text = ""
            p = cell.paragraphs[0]
            p.style = self.doc.styles["Normal"]
            ox.para_fmt(p, align="center", first_line_cm=0, line_spacing=1.0, before_pt=0, after_pt=0)
            ox.add_field(p, instr, cached, font_name=fname, size_pt=size)
            ox.set_cell_valign(cell, "center")

        for ri in range(rows):
            for ci in range(len(cols)):
                put(t.cell(ri, ci), "")
        labels = ["Изм.", "Лист", "№ докум.", "Подп.", "Дата"]
        if kind == "2a":
            for ci, lab in enumerate(labels):
                put(t.cell(2, ci), lab, size=8)
            a = t.cell(0, 5).merge(t.cell(2, 5))
            put(a, info.get("designation", ""), size=14, italic=False)
            t.cell(0, 6).text = ""
            put(t.cell(0, 6), "Лист", size=8)
            m = t.cell(1, 6).merge(t.cell(2, 6))
            put_field(m, "PAGE", "2")
            return
        # форма 2
        for ci, lab in enumerate(labels):
            put(t.cell(2, ci), lab, size=8)
        names = [(3, "Разраб.", info.get("developer", "")), (4, "Пров.", info.get("checker", "")),
                 (5, "Т.контр.", info.get("tcontrol", "")), (6, "Н.контр.", info.get("norm", "")),
                 (7, "Утв.", info.get("approver", ""))]
        for ri, lab, who in names:
            m = t.cell(ri, 0).merge(t.cell(ri, 1))
            put(m, lab, size=8, align="left")
            put(t.cell(ri, 2), who, size=8, align="left")
        d = t.cell(0, 5).merge(t.cell(2, 10))
        put(d, info.get("designation", ""), size=14, italic=False)
        n = t.cell(3, 5).merge(t.cell(7, 5))
        put(n, info.get("name", ""), size=12, italic=False)
        lit = t.cell(3, 6).merge(t.cell(3, 8))
        put(lit, "Лит.", size=8)
        put(t.cell(3, 9), "Лист", size=8)
        put(t.cell(3, 10), "Листов", size=8)
        for k, ci in enumerate((6, 7, 8)):
            put(t.cell(4, ci), (info.get("lit", "") + "  ")[k:k + 1].strip(), size=8)
        put_field(t.cell(4, 9), "PAGE", "2", size=8)
        put_field(t.cell(4, 10), "NUMPAGES", "1", size=8)
        org = t.cell(5, 6).merge(t.cell(7, 10))
        put(org, info.get("organization", ""), size=11, italic=False)

    # ================================================================ вспомогательное ==
    def _tw(self) -> float:
        """Ширина области текста текущего раздела, см (на альбомных страницах - шире)."""
        if self._landscape:
            sec = self.doc.sections[-1]
            return (sec.page_width - sec.left_margin - sec.right_margin) / 360000
        return text_width_cm(self.P["page"])

    def _next_bm(self) -> int:
        self._bm_id += 1
        return self._bm_id

    def _runs(self, paragraph, text: str, **font_kw):
        """Добавить runs с поддержкой *курсива*, **жирного**, ^верх^, ~низ~ и сносок {fn:текст сноски}."""
        if "{fn:" in text:
            for kind, part in split_footnotes(text):
                if kind == "text":
                    self._runs(paragraph, part, **font_kw)
                elif part:
                    self.footnote(paragraph, ox.non_breaking(part))
            return paragraph
        text = text.replace("\\*", "\u0001").replace("\\^", "\u0002").replace("\\~", "\u0003")
        parts = MARK_RE.split(text)
        for part in parts:
            if not part:
                continue
            kw = dict(font_kw)
            if part.startswith("**") and part.endswith("**") and len(part) > 4:
                part = part[2:-2]; kw["bold"] = True
            elif part.startswith("*") and part.endswith("*") and len(part) > 2:
                part = part[1:-1]; kw["italic"] = True
            elif part.startswith("^") and part.endswith("^") and len(part) > 2:
                part = part[1:-1]; kw["sup"] = True
            elif part.startswith("~") and part.endswith("~") and len(part) > 2:
                part = part[1:-1]; kw["sub"] = True
            part = part.replace("\u0001", "*").replace("\u0002", "^").replace("\u0003", "~")
            r = paragraph.add_run(part)
            asz = self.P["appendix"].get("text_size_pt")
            if self._cur_app and asz and font_kw.get("size_pt") is None and not (
                    paragraph.style is not None and paragraph.style.name in (
                        "Подпись рисунка", "Название таблицы", "Заголовок приложения", "Heading 1", "Heading 2",
                        "Heading 3")):
                r.font.size = Pt(asz)  # ЕСКД п. 5.1.1: текст приложений - 12 пт (подписи и заголовки - по своему стилю)
            if kw.get("bold") is not None:
                r.font.bold = kw["bold"]
            if kw.get("italic") is not None:
                r.font.italic = kw["italic"]
            if kw.get("sup"):
                r.font.superscript = True
            if kw.get("sub"):
                r.font.subscript = True
        return paragraph

    def _para(self, text: str = "", style=None, align=None, first_cm=None, left_cm=None, before=None, after=None,
              keep_next=None, line=None, page_break=None, **font_kw):
        p = self.doc.add_paragraph(style=style)
        if text:
            self._runs(p, text, **font_kw)
        ox.para_fmt(p, align=align, first_line_cm=first_cm, left_cm=left_cm, before_pt=before, after_pt=after,
                    keep_next=keep_next, line_spacing=line, page_break_before=page_break)
        if self._after_table and before is None and style in (None, self.doc.styles["Normal"]):
            p.paragraph_format.space_before = Pt(self.P["table"].get("space_after_pt", 12))
        self._after_table = False
        return p

    def _bookmark(self, paragraph, name: str) -> str:
        """Закладка с уникальным именем (в ЕСПД нумерация таблиц/рисунков в каждом приложении своя -
        «_Tbl1» встречается несколько раз)."""
        used = self.__dict__.setdefault("_bm_names", set())
        base, k = name, 2
        while name in used:
            name = f"{base}_{k}"
            k += 1
        used.add(name)
        ox.add_bookmark(paragraph, name, self._next_bm())
        return name

    # ============================================================== структура текста ==
    def paragraph(self, text: str, *, indent: bool = True, align: str | None = None, style: str | None = None,
                  keep_next: bool | None = None):
        """Абзац основного текста (абзацный отступ из профиля)."""
        st = self.doc.styles[style] if style else None
        p = self._para(ox.non_breaking(text) if " " not in text else text, style=st, align=align,
                       first_cm=None if indent else 0, keep_next=keep_next)
        return p

    def _nb(self, text: str) -> str:
        return ox.non_breaking(text, initials="tight" if self.std == "7.0.97" else None)

    def paragraphs(self, texts: Iterable[str]):
        return [self.paragraph(t) for t in texts]

    def page_break(self):
        return ox.page_break_paragraph(self.doc)

    def structural_heading(self, text: str, key: str | None = None, in_toc: bool = True,
                           page_break: bool | None = None, keep_case: bool = False):
        """Заголовок структурного элемента (ВВЕДЕНИЕ, ЗАКЛЮЧЕНИЕ ...): по центру, без номера, без точки."""
        cfg = self.P["struct_heading"]
        self._cur_app = None  # структурный элемент завершает приложение
        t = text.strip().rstrip(".")
        if cfg["caps"] and not keep_case:
            t = t.upper()
        p = self.doc.add_paragraph(style=self.st_struct)
        p.add_run(t)
        if page_break is not None:
            p.paragraph_format.page_break_before = page_break
        name = f"_Toc{self._next_bm()}"
        self._bookmark(p, name)
        if in_toc:
            ox.paragraph_set_outline_level(p, 0)
            self._toc_entries.append({"level": 1, "label": "", "text": t, "bm": name, "kind": "struct"})
        self._after_table = False
        return p

    def heading(self, text: str, level: int = 1, key: str | None = None, page_break: bool | None = None,
                numbered: bool = True):
        """Заголовок раздела (1), подраздела (2) или пункта-с-заголовком (3). Номер ставится автоматически;
        numbered=False - без номера (только если этого требует методичка: по ГОСТ 7.32 разделы нумеруют)."""
        level = max(1, min(3, level))
        t = text.strip().rstrip(".")
        if self.P[f"heading{level}"].get("caps"):
            t = t.upper()
        elif t and t[0].islower():
            t = t[0].upper() + t[1:]
        p = self.doc.add_paragraph(style=self.doc.styles[f"Heading {level}"])
        p.add_run(t)
        if page_break is not None:
            p.paragraph_format.page_break_before = page_break
        # заголовок сразу за заголовком: интервал задаёт «после» предыдущего, «до» не добавляем (иначе удвоится)
        prev = p._p.getprevious()
        if prev is not None and prev.tag == qn("w:p"):
            ps = prev.find(qn("w:pPr"))
            ps = ps.find(qn("w:pStyle")) if ps is not None else None
            heading_ids = {self.doc.styles[f"Heading {i}"].style_id for i in (1, 2, 3)} | {
                self.st_struct.style_id, self.st_app.style_id}
            if ps is not None and ps.get(qn("w:val")) in heading_ids:
                p.paragraph_format.space_before = Pt(0)
        # учёт номера
        numbered = numbered and self.P["heading_numbering"].get("enabled", True)
        if not numbered:
            # без номера (по требованию методички; по ГОСТ 7.32 п. 6.4.1 разделы нумеруют): автономер стиля
            # отключаем, абзацный отступ заголовка задаём явно - без нумерации отступ уровня списка не действует
            ox.paragraph_set_num(p, 0, 0)
            ox.para_fmt(p, first_line_cm=self.P[f"heading{level}"]["first_line_indent_cm"], left_cm=0)
            label = ""
        elif self._cur_app:
            label = self._app_heading_label(level)
            if self._app_num_id:
                ox.paragraph_set_num(p, self._app_num_id, level - 1)
        else:
            self.h[level - 1] += 1
            for j in range(level, 4):
                self.h[j] = 0
            label = ".".join(str(x) for x in self.h[:level])
        tp = "." if (self.P["heading_numbering"]["trailing_period"] and label) else ""
        if label and level > 1 and "0" in label.split(".")[:-1]:
            self.warnings.append(f"heading: «{t[:40]}» уровня {level} стоит без заголовка уровня {level - 1} "
                                 f"(получится номер {label}); добавьте раздел или понизьте уровень")
        name = f"_Toc{self._next_bm()}"
        self._bookmark(p, name)
        if key:
            self.reg["sec"][key] = label
        toc_levels = self.P["toc"]["levels"]
        if level <= toc_levels:
            self._toc_entries.append({"level": level, "label": label + tp, "text": t, "bm": name,
                                      "kind": f"h{level}", "orig": text.strip().rstrip(".")})
        ox.paragraph_set_outline_level(p, level - 1)
        self._after_table = False
        return p

    def _app_heading_label(self, level: int) -> str:
        c = self._app_h
        c[level - 1] += 1
        for j in range(level, 4):
            c[j] = 0
        nums = ".".join(str(x) for x in c[:level])
        if self.P["appendix"]["number_style"] == "letter":
            return f"{self._cur_app}.{nums}"
        return nums

    def numbered_paragraph(self, text: str, level: int = 3):
        """Пункт/подпункт без заголовка (1.1.1, 1.1.1.1): номер ставится автоматически, с абзацного отступа."""
        level = max(2, min(4, level))
        p = self.doc.add_paragraph(style=self.doc.styles["Normal"])
        self._runs(p, ox.non_breaking(text))
        if self._cur_app and self._app_num_id:
            ox.paragraph_set_num(p, self._app_num_id, level - 1)
            self._app_h[level - 1] += 1
            for j in range(level, 4):
                self._app_h[j] = 0
        else:
            ox.paragraph_set_num(p, self.num_head, level - 1)
            self.h[level - 1] += 1
            for j in range(level, 4):
                self.h[j] = 0
        # номер пункта без заголовка - не полужирный (формат номера берётся из знака абзаца)
        rpr = OxmlElement("w:rPr")
        bb = OxmlElement("w:b"); bb.set(qn("w:val"), "0"); rpr.append(bb)
        p._p.get_or_add_pPr().append(rpr)
        self._after_table = False
        return p

    # ------------------------------------------------------------------ перечисления --
    def _marker(self, kind: str, idx: int, level: int = 0) -> str:
        L = self.P["lists"]
        if kind == "dash":
            return L["dash"]
        if kind == "letter":
            letters = russian_letters_for_lists(L["excluded_letters"])
            if idx >= len(letters):
                self.warnings.append("перечисление: закончились буквы алфавита; используйте цифры")
                return f"{idx + 1}{L['paren']}"
            return f"{letters[idx]}{L['paren']}"
        return f"{idx + 1}{L['paren']}"

    def bullet_list(self, items: list, kind: str | None = None, complex_items: bool = False,
                    _level: int = 0, _tail: bool = True):
        """Перечисление «в столбик» с абзацного отступа. items: ["текст", ("текст", [вложенные]), ...].
        kind: dash | letter | digit; по умолчанию - по уровню: тире -> 1) (7.32 п. 6.4.6, пример 4; Р 2.105 п. 6.7.2:
        дефис -> 1)); для 19.106: 1) -> дефис. kind="letter" (а), б) ...) - когда на элементы ссылаются в тексте.
        Знаки в конце: запятая (простые) или точка с запятой (сложные, а также при вложенных перечислениях);
        после последнего - точка (у вложенного перечисления, за которым продолжается внешнее, - точка с запятой)."""
        L = self.P["lists"]
        seq = L["levels"]
        kind = kind or seq[min(_level, len(seq) - 1)]
        if any(not isinstance(it, str) for it in items):
            complex_items = True   # элемент с вложенным перечислением - сложный
        texts = [it if isinstance(it, str) else it[0] for it in items]
        if not complex_items and any(len(t) > 60 or re.search(r",|;|\s[—–]\s", t.rstrip(" .,;:")) for t in texts):
            complex_items = True   # 7.32 п. 6.4.6: элементы со своими знаками препинания - через точку с запятой
        sep = L["item_end_complex"] if complex_items else L["item_end_simple"]
        n = len(items)
        for i, it in enumerate(items):
            text, subs = (it, None) if isinstance(it, str) else (it[0], it[1])
            last = i == n - 1
            text = text.rstrip().rstrip(".,;:")
            end = (sep if not last else (L["item_end_last"] if _tail else L["item_end_complex"])) if not subs else ":"
            marker = self._marker(kind, i, _level)
            p = self.doc.add_paragraph(style=self.st_list)
            self._runs(p, f"{marker} " + ox.non_breaking(text) + end)
            first = L["first_line_indent_cm"] + 0.75 * _level
            p.paragraph_format.first_line_indent = Cm(first)
            p.paragraph_format.left_indent = Cm(L["left_indent_cm"])
            if subs:
                self.bullet_list(subs, None, True, _level + 1, _tail=last and _tail)
        self._after_table = False

    # ----------------------------------------------------------------- примечания -----
    def note(self, text: str | list[str], kind: str = "note"):
        """Примечание (одно - без номера, несколько - с номерами) или пример (kind="example")."""
        return self._note_into(self.doc, text, kind)[0]

    def _note_into(self, container, text: str | list[str], kind: str = "note") -> list:
        """Абзацы примечания/примера в контейнере (документ или ячейка таблицы).
        Р 2.105: слово «Примечание» - разрядкой (п. 6.12.2); примеры - полужирным курсивом (п. 6.14.2)."""
        N = self.P["note"]
        dash = N["dash"]
        items = [text] if isinstance(text, str) else list(text)
        example = kind == "example"
        if example:
            w1, wn, single_suffix, numbering = "Пример", "Примеры", f" {dash} ", "{n} "
        else:
            w1, wn = N["word_single"], N["word_multi"]
            single_suffix, numbering = N["single_suffix"].format(dash=dash), N["multi_numbering"]
        spacing = 0 if example else N.get("word_letter_spacing_pt", 0)
        state = {"first": True}

        def new_par():
            if (state["first"] and hasattr(container, "paragraphs") and container is not self.doc
                    and len(container.paragraphs) == 1 and not container.paragraphs[0].text):
                p = container.paragraphs[0]
                p.style = self.st_note
            else:
                p = container.add_paragraph(style=self.st_note)
            state["first"] = False
            return p

        def word_run(p, word):
            r = p.add_run(word)
            if spacing:
                rpr = r._r.get_or_add_rPr()
                sp = OxmlElement("w:spacing"); sp.set(qn("w:val"), str(int(spacing * 20)))
                rpr.append(sp)
            return r

        out = []
        if len(items) == 1:
            p = new_par()
            word_run(p, w1)
            self._runs(p, single_suffix + items[0])
            out.append(p)
        else:
            p = new_par()
            word_run(p, wn)
            out.append(p)
            for i, t in enumerate(items, 1):
                q = new_par()
                self._runs(q, numbering.format(n=i) + t)
                out.append(q)
        if example and N.get("example_bold_italic"):
            for p in out:
                for r in p.runs:
                    r.font.bold = True
                    r.font.italic = True
        return out

    def footnote(self, paragraph, text: str):
        """Настоящая сноска Word внизу страницы. paragraph - абзац, в конец которого ставится знак сноски."""
        if self._footnotes is None:
            fcfg = self.P.get("footnotes", {})
            self._footnotes = ox.FootnoteManager(self.doc, self.P["font"]["name"],
                                                 self.P["note"].get("size_pt") or max(10, self.P["font"]["size_pt"] - 2),
                                                 self.P["body"]["first_line_indent_cm"],
                                                 marker_paren=fcfg.get("marker_paren", self._fn_marker_paren),
                                                 restart_each_page=fcfg.get("restart_each_page", False))
        return self._footnotes.add(paragraph, text)

    # ===================================================================== подписи ====
    def _caption_label(self, kind: str) -> tuple[str, bool]:
        """Вернуть (номер-строку, это первый элемент приложения?)."""
        if self._cur_app:
            self.app_counters[kind] += 1
            if kind == "fig":
                self._app_fig_total += 1
            elif kind == "tbl":
                self._app_tbl_total += 1
            n = self.app_counters[kind]
            first = n == 1
            if self.P["appendix"]["number_style"] == "letter":
                return f"{self._cur_app}.{n}", first
            return f"{n}", first
        if self.P["caption"].get("number_in_section"):
            sec = self.h[0] or 1
            self._sec_counters.setdefault((kind, sec), 0)
            self._sec_counters[(kind, sec)] += 1
            return f"{sec}.{self._sec_counters[(kind, sec)]}", False
        self.counters[kind] += 1
        return str(self.counters[kind]), False

    # ===================================================================== таблицы ====
    def table(self, header: list | list[list], rows: list[list], caption: str | None = None,
              key: str | None = None, widths_cm: list[float] | None = None, col_align: list[str] | None = None,
              note: str | list[str] | None = None, merges: list[tuple] | None = None,
              font_size: float | None = None, numbered_columns: bool = False, split_after_rows: list[int] | None = None,
              _continuation: str | None = None):
        """Таблица с названием над ней («Таблица N — Название»). header - строка (или несколько строк) заголовков.
        split_after_rows=[10, 25] - принудительно разбить таблицу на части после указанных строк тела (индексы с 1):
        перед каждой следующей частью ставится «Продолжение таблицы N» (ГОСТ 7.32 п. 6.6; Р 2.105 п. 6.8),
        шапка повторяется. Автоматически по границам страниц «Продолжение» не вставляется (Word решает это при
        открытии): для длинных таблиц задайте точки разбиения по результату render_check."""
        if split_after_rows:
            if merges:
                raise ValueError("table: merges нельзя сочетать с split_after_rows")
            cuts = sorted({k for k in split_after_rows if 0 < k < len(rows)})
            bounds = [0] + cuts + [len(rows)]
            self._in_manual_split = True
            tbl = self.table(header, rows[bounds[0]:bounds[1]], caption, key, widths_cm, col_align,
                             None if len(bounds) > 2 else note, None, font_size, numbered_columns)
            label = self._last_tbl_label
            for i in range(1, len(bounds) - 1):
                last = i == len(bounds) - 2
                tbl = self.table(header, rows[bounds[i]:bounds[i + 1]], None, None, widths_cm, col_align,
                                 note if last else None, None, font_size, numbered_columns, _continuation=label)
            self._in_manual_split = False
            return tbl
        P = self.P
        tb = P["table"]
        cp = P["caption"]["table"]
        hdr_rows = header if header and isinstance(header[0], (list, tuple)) else [header]
        ncols = len(hdr_rows[0])
        if _continuation is not None:
            label, first_in_app = _continuation, False
            p = self.doc.add_paragraph(style=self.st_cap_tbl)
            p.add_run(P["caption"].get("table_continuation", "Продолжение таблицы {n}").replace("{n}", label))
            p.paragraph_format.keep_with_next = True
            caption = None
        else:
            label, first_in_app = self._caption_label("tbl")
            self._last_tbl_label = label
        if key:
            self.reg["tbl"][key] = label
        if caption:
            p = self.doc.add_paragraph(style=self.st_cap_tbl)
            word = cp["template"].split("{n}")[0].strip()
            p.add_run(word + " ")
            if self._cur_app or cp.get("seq", True) and not P["caption"].get("number_in_section"):
                prefix = f"{self._cur_app}." if (self._cur_app and P["appendix"]["number_style"] == "letter") else ""
                if prefix:
                    p.add_run(prefix)
                instr = f"SEQ Таблица \\* ARABIC" + (" \\r 1" if first_in_app else "")
                num_cached = label.split(".")[-1]
                ox.add_field(p, instr, num_cached, font_name=P["font"]["name"])
            else:
                p.add_run(label)
            title = caption.strip().rstrip(".")
            if P["caption"]["title_capital_first"] and title and title[0].islower():
                title = title[0].upper() + title[1:]
            p.add_run(f" {P['caption']['dash']} ")
            self._runs(p, title)
            self._bookmark(p, f"_Tbl{label.replace('.', '_')}")
            p.paragraph_format.keep_with_next = True
        tw = self._tw()
        widths = widths_cm or [tw / ncols] * ncols
        if abs(sum(widths) - tw) > 0.05:
            s = sum(widths)
            widths = [w * tw / s for w in widths]
        n_hdr = len(hdr_rows) + (1 if numbered_columns else 0)
        tbl = self.doc.add_table(rows=n_hdr + len(rows), cols=ncols)
        tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
        ox.set_table_borders(tbl, tb["borders"])
        ox.set_table_width(tbl, widths)
        ox.set_cell_margins(tbl, tb["cell_margin_mm"])
        fs = font_size or tb["font_size_pt"]
        col_align = col_align or ([tb["first_col_alignment"]] + [tb["cell_alignment"]] * (ncols - 1))
        ri = 0
        allrows = [(True, r) for r in hdr_rows]
        if numbered_columns:
            allrows.append((True, [str(i + 1) for i in range(ncols)]))
        allrows += [(False, r) for r in rows]
        for ri, (is_h, r) in enumerate(allrows):
            row = tbl.rows[ri]
            ox.set_cant_split(row)
            if tb.get("row_min_height_mm"):
                ox.set_row_height(row, tb["row_min_height_mm"])
            if is_h and tb["repeat_header"]:
                ox.set_repeat_header(row)
            for ci in range(ncols):
                cell = row.cells[ci]
                val = r[ci] if ci < len(r) else ""
                cell.text = ""
                para = cell.paragraphs[0]
                para.style = self.st_cell
                text = "" if val is None else str(val)
                # 7.32 п. 6.6.5, Р 2.105 п. 6.8: заголовки граф - с прописной буквы; подзаголовки нижнего яруса
                # могут быть со строчной (одно предложение с заголовком) - их не трогаем
                if is_h and ri == 0 and tb.get("header_capital_first") and text and text[0].islower():
                    text = text[0].upper() + text[1:]
                self._runs(para, text, bold=True if (is_h and tb["header_bold"]) else None)
                if font_size:
                    for rr in para.runs:
                        rr.font.size = Pt(font_size)
                para.alignment = ox.ALIGN[tb["header_alignment"] if is_h else col_align[ci]]
                ox.set_cell_valign(cell, "center")
        # двойная линия под головкой (ЕСКД)
        if tb.get("header_double_line"):
            last_h = n_hdr - 1
            for ci in range(ncols):
                ox.set_cell_border(tbl.cell(last_h, ci), bottom={"val": "double", "sz": 6})
        if merges:
            for (r1, c1, r2, c2) in merges:
                ox.merge_cells(tbl, r1, c1, r2, c2)
        self._last_table = tbl
        self._after_table = True
        if note:
            if tb.get("note_inside"):
                # Р 2.105 п. 6.12.3: примечание к таблице - в конце таблицы над линией, обозначающей её окончание
                row = tbl.add_row()
                ox.set_cant_split(row)
                if tb.get("row_min_height_mm"):
                    ox.set_row_height(row, tb["row_min_height_mm"])
                cell = row.cells[0].merge(row.cells[ncols - 1]) if ncols > 1 else row.cells[0]
                cell.text = ""
                for np_ in self._note_into(cell, note):
                    np_.paragraph_format.line_spacing = 1.0
                    np_.alignment = ox.ALIGN["justify"]
            else:
                self.note(note)
            self._after_table = True
        self._table_log.append({"label": label, "caption": caption, "rows": len(rows), "tbl": tbl._tbl,
                                "n_hdr": n_hdr, "row_texts": [[("" if v is None else str(v)) for v in r] for r in rows],
                                "manual": bool(_continuation) or self._in_manual_split})
        return tbl

    # ===================================================================== рисунки =====
    def figure(self, image_path: str | None = None, caption: str | None = None, key: str | None = None,
               width_cm: float | None = None, explanation: str | None = None, placeholder: str | None = None):
        """Рисунок по центру, подпись «Рисунок N — Название» под ним (ГОСТ 7.32 п. 6.5)."""
        P = self.P
        cp = P["caption"]["figure"]
        label, first_in_app = self._caption_label("fig")
        if key:
            self.reg["fig"][key] = label
        title = (caption or "").strip().rstrip(".")
        if title and P["caption"]["title_capital_first"] and title[0].islower():
            title = title[0].upper() + title[1:]
        title_above = cp.get("title_position") == "above"
        if title_above and title:
            # ГОСТ 19.106 п. 2.3.1: тематический заголовок (наименование) - над иллюстрацией
            th = self.doc.add_paragraph(style=self.st_cap_fig)
            self._runs(th, title)
            th.paragraph_format.keep_with_next = True
            th.paragraph_format.space_after = Pt(6)
        pic = self.doc.add_paragraph(style=self.st_figure)
        if image_path and os.path.exists(image_path):
            w = min(width_cm or self._tw(), self._tw())
            pic.add_run().add_picture(image_path, width=Cm(w))
        else:
            if image_path:
                self.warnings.append(f"figure: файл {image_path!r} не найден, вставлен placeholder")
            pic.add_run(placeholder if isinstance(placeholder, str) and placeholder else "[Место для рисунка]")
            pic.paragraph_format.space_before = Pt(24); pic.paragraph_format.space_after = Pt(24)
        pic.paragraph_format.keep_with_next = True
        if explanation:
            ex = self.doc.add_paragraph(style=self.st_figure)
            self._runs(ex, explanation)
            ex.paragraph_format.keep_with_next = True
        p = self.doc.add_paragraph(style=self.st_cap_fig)
        word = cp["template"].split("{n}")[0].strip()
        p.add_run(word + " ")
        use_seq = not P["caption"].get("number_in_section")
        if use_seq:
            prefix = f"{self._cur_app}." if (self._cur_app and P["appendix"]["number_style"] == "letter") else ""
            if prefix:
                p.add_run(prefix)
            ox.add_field(p, "SEQ Рисунок \\* ARABIC" + (" \\r 1" if first_in_app else ""), label.split(".")[-1],
                         font_name=P["font"]["name"])
        else:
            p.add_run(label)
        if title:
            tail = cp["template"].split("{n}", 1)[1]
            if "{title}" in tail:
                p.add_run(" " + P["caption"]["dash"] + " ")
                self._runs(p, title)
        self._bookmark(p, f"_Fig{label.replace('.', '_')}")
        self._after_table = False
        return p

    # ============================================================ альбомные страницы ==
    def landscape(self, on: bool = True):
        """Начать (on=True) или закончить (on=False) страницы альбомной ориентации - для широких таблиц и
        рисунков. Альбомную страницу читают, поворачивая документ по часовой стрелке, поэтому поле подшивки
        (левое) становится верхним: поля 30/20/15/20 мм -> верхнее 30, правое 20, нижнее 15, левое 20 (для 7.32).
        Нумерация страниц сквозная; таблицы и рисунки на альбомной странице получают её ширину."""
        if bool(on) == self._landscape:
            return
        if self.P["frame"].get("enabled"):
            self.warnings.append("landscape: с рамкой ЕСКД альбомные листы не поддерживаются (рамка рассчитана на "
                                 "книжный лист) - используйте лист формата А3 или уменьшите таблицу")
            return
        from docx.enum.section import WD_ORIENT, WD_SECTION
        sec = self.doc.add_section(WD_SECTION.NEW_PAGE)
        # абзац-носитель разрыва раздела не должен занимать строку (иначе возможна пустая страница)
        holder = self.doc.element.body.findall(qn("w:p"))[-1]
        from docx.text.paragraph import Paragraph
        hp = Paragraph(holder, self.doc._body)
        ox.para_fmt(hp, first_line_cm=0, before_pt=0, after_pt=0, exact_line_pt=1)
        pg = self.P["page"]
        if on:
            sec.orientation = WD_ORIENT.LANDSCAPE
            sec.page_width, sec.page_height = Mm(pg["height_mm"]), Mm(pg["width_mm"])
            sec.top_margin, sec.right_margin = Mm(pg["margin_left_mm"]), Mm(pg["margin_top_mm"])
            sec.bottom_margin, sec.left_margin = Mm(pg["margin_right_mm"]), Mm(pg["margin_bottom_mm"])
        else:
            sec.orientation = WD_ORIENT.PORTRAIT
            ox.section_setup(sec, pg)
        ox.section_title_pg(sec, False)   # первая страница нового раздела - с номером
        self._landscape = bool(on)
        self._after_table = False
        return sec

    # ===================================================================== листинги ====
    def _code_style(self, font: str, size: float):
        try:
            return self.doc.styles[CODE_STYLE]
        except KeyError:
            pass
        st = self._mk_style(CODE_STYLE, align="left", before=0, after=0, line=1.0, first=0)
        ox.style_set_font(st, font, size)
        st.paragraph_format.widow_control = True
        rpr = st.element.get_or_add_rPr()
        rpr.append(OxmlElement("w:noProof"))   # без проверки орфографии
        ppr = st.element.get_or_add_pPr()
        ppr.append(OxmlElement("w:suppressAutoHyphens"))
        return st

    def code(self, text: str, caption: str | None = None, key: str | None = None, font: str = "Courier New",
             size_pt: float | None = None):
        """Листинг (фрагмент текста программы): моноширинный шрифт, одинарный интервал, без абзацного отступа и
        переносов; отступы и пустые строки сохраняются. Наименование «Листинг N — Название» - над листингом слева,
        как у таблицы; ссылка в тексте - {lst:key}. ГОСТ 7.32 и Р 2.105 листинги не регламентируют - это
        общепринятая вузовская практика (полный текст программы по ЕСПД - ГОСТ 19.401, в приложении)."""
        P = self.P
        size = size_pt or P["table"]["font_size_pt"]
        st = self._code_style(font, size)
        label = ""
        if caption:
            label, first_in_app = self._caption_label("lst")
            if key:
                self.reg["lst"][key] = label
            p = self.doc.add_paragraph(style=self.st_cap_tbl)
            p.add_run("Листинг ")
            if self._cur_app and P["appendix"]["number_style"] == "letter":
                p.add_run(f"{self._cur_app}.")
            if P["caption"].get("number_in_section") and not self._cur_app:
                p.add_run(label)
            else:
                ox.add_field(p, "SEQ Листинг \\* ARABIC" + (" \\r 1" if first_in_app else ""), label.split(".")[-1],
                             font_name=P["font"]["name"])
            title = caption.strip().rstrip(".")
            if title and title[0].islower():
                title = title[0].upper() + title[1:]
            p.add_run(f" {P['caption']['dash']} ")
            self._runs(p, title)
            self._bookmark(p, f"_Lst{label.replace('.', '_')}")
            p.paragraph_format.keep_with_next = True
        elif key:
            self.warnings.append(f"code: листинг без наименования не нумеруется - ссылка {{lst:{key}}} не сработает")
        body = self.doc.add_paragraph(style=st)
        lines = text.replace("\r\n", "\n").strip("\n").expandtabs(4).split("\n")
        for i, ln in enumerate(lines):
            r = body.add_run(ln)
            if i < len(lines) - 1:
                r.add_break()
        body.paragraph_format.space_after = Pt(P["table"].get("space_after_pt", 12))
        self._after_table = False
        return body

    # ===================================================================== формулы =====
    def formula(self, expr: str, key: str | None = None, where: list[tuple[str, str]] | None = None,
                latex: bool | None = None, intro_text: str | None = None, numbered: bool = True):
        """Формула по центру, номер (N) справа в скобках. expr - LaTeX (по умолчанию) или обычный текст.
        where=[("m", "масса образца, кг"), ...] - расшифровка: «где m — ..., V — ...»."""
        P = self.P
        F = P["formula"]
        if intro_text:
            self.paragraph(intro_text)
        label = ""
        if numbered:
            label, first = self._caption_label("eq")
            if key:
                self.reg["eq"][key] = f"({label})"
        tw = self._tw()
        t = self.doc.add_table(rows=1, cols=3)
        ox.set_table_borders(t, "none")
        widths = [1.2, tw - 2.4 - 0.4, 1.2 + 0.4]
        ox.set_table_width(t, widths)
        ox.set_cell_margins(t, 0)
        cmid = t.cell(0, 1); cr = t.cell(0, 2)
        sp_before = self._free_line_pt(F["space_before_pt"])
        sp_after = self._free_line_pt(F["space_after_pt"])
        # 7.32 п. 6.8.1-6.8.2: свободная строка выше и ниже формулы; расшифровка «где» - непосредственно под
        # формулой, поэтому при расшифровке свободная строка ставится после неё
        sp_after_formula = min(sp_after, 6) if where else sp_after
        for c in (t.cell(0, 0), cmid, cr):
            c.text = ""
            c.paragraphs[0].style = self.doc.styles["Normal"]
            ox.para_fmt(c.paragraphs[0], first_line_cm=0, line_spacing=1.0, before_pt=sp_before,
                        after_pt=sp_after_formula)
            ox.set_cell_valign(c, "center")
        pm = cmid.paragraphs[0]
        pm.alignment = WD_ALIGN_PARAGRAPH.CENTER
        use_latex = F["use_omml"] if latex is None else latex
        om = ox.latex_to_omml(expr) if use_latex else None
        if om is not None:
            ox.insert_omml(pm, om)
        else:
            if use_latex:
                why = ox.LAST_OMML_ERROR or "ошибка LaTeX"
                self.warnings.append(f"formula: не удалось преобразовать «{expr[:40]}» в формулу Word ({why}) - вставлено "
                                     "текстом; упростите запись (список поддерживаемого - latex_omml.py) или установите pandoc")
            self._runs(pm, expr, italic=None)
        pr = cr.paragraphs[0]
        pr.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        if numbered:
            pr.add_run("(")
            if F.get("number_in_section") or self._cur_app or P["caption"].get("number_in_section"):
                pr.add_run(label)
            else:
                ox.add_field(pr, "SEQ Формула \\* ARABIC", label, font_name=P["font"]["name"])
            pr.add_run(")")
            self._bookmark(pr, f"_Eq{label.replace('.', '_')}")
        # расшифровка
        if where:
            for i, (sym, desc) in enumerate(where):
                last = i == len(where) - 1
                p = self.doc.add_paragraph(style=self.st_formula_where)
                if i == 0:
                    p.add_run(F["where_word"] + (":" if F["where_colon"] else "") + " ")
                self._where_symbol(p, sym)
                end = "." if last else ";"
                desc = desc.rstrip(".;,")
                self._runs(p, f" {P['caption']['dash']} {desc}{end}")
                if i == 0:
                    p.paragraph_format.first_line_indent = Cm(F["where_first_line_indent_cm"])
                else:
                    p.paragraph_format.first_line_indent = Cm(F["where_items_indent_cm"])
                if last:
                    p.paragraph_format.space_after = Pt(sp_after)
        self._after_table = False
        return t

    def _free_line_pt(self, v) -> float:
        """'line' - одна свободная строка основного текста (размер шрифта x интервал x 1,15)."""
        if v == "line":
            P = self.P
            return round(P["font"]["size_pt"] * P["body"]["line_spacing"] * 1.15)
        return float(v)

    def _where_symbol(self, p, sym: str):
        if any(ch in sym for ch in "\\_^{") and self.P["formula"]["use_omml"]:
            om = ox.latex_to_omml(sym)
            if om is not None:
                ox.insert_omml(p, om)
                return
        self._runs(p, f"*{sym}*" if sym.strip() and "*" not in sym else sym)

    # =================================================================== приложения ====
    def appendix(self, title: str, key: str | None = None, status: str | None = None, letter: str | None = None):
        """Новое приложение: «ПРИЛОЖЕНИЕ А» (центр/справа) + название. Начинается с новой страницы."""
        A = self.P["appendix"]
        letters = list(A["letters"])
        idx = len(self._app_letters)
        if A["number_style"] == "letter":
            if letter is None:
                if idx >= len(letters):
                    self.warnings.append("закончились буквы приложений; допускаются арабские цифры (7.32 п. 6.17.4)")
                    letter = str(idx + 1)
                else:
                    letter = letters[idx]
            elif letter in "ЁЗЙОЧЪЫЬ":
                self.warnings.append(f"буква приложения {letter!r} запрещена стандартом")
        else:
            letter = str(idx + 1)
        self._app_letters.append(letter)
        self._cur_app = letter
        self._app_h = [0, 0, 0, 0]
        self.app_counters = {"fig": 0, "tbl": 0, "eq": 0, "lst": 0}
        # нумерация подразделов приложения
        pre = f"{letter}." if A["number_style"] == "letter" else ""
        tp = "." if self.P["heading_numbering"]["trailing_period"] else ""
        lv = []
        for i in range(4):
            lv.append({"text": pre + ".".join(f"%{j + 1}" for j in range(i + 1)) + tp, "fmt": "decimal", "suff": "space",
                       "first_line_cm": self.P["heading%d" % min(i + 1, 3)]["first_line_indent_cm"] if i < 3 else self.P["body"]["first_line_indent_cm"],
                       "left_cm": 0, "bold": None})
        self._app_num_id = ox.add_multilevel_numbering(self.doc, lv, f"Приложение {letter}")
        word = A["word"]
        head = f"{word} {letter}"
        p = self.doc.add_paragraph(style=self.st_app)
        run = p.add_run(head)
        if A.get("title_caps") or A["word_caps"]:
            pass
        lines = []
        if status and A["number_style"] == "digit":
            self.warnings.append(f"приложение {letter}: в ЕСПД (ГОСТ 19.106 п. 2.9) статус приложения не указывают - "
                                 f"«{status}» не выведен")
            status = None
        if A.get("status_line") or status:
            if not status:
                self.warnings.append(f"приложение {letter}: статус не указан, принято «обязательное» "
                                     "(по ГОСТ Р 2.105 п. 6.3.4: обязательное / рекомендуемое / справочное) - уточните")
            st = status or "обязательное"
            lines.append(f"({st})")
        for ln in lines:
            br = OxmlElement("w:br"); run._r.append(br)
            run2 = p.add_run(ln)
            run2.font.bold = False
        t = title.strip().rstrip(".")
        if A.get("title_caps"):
            t = t.upper()
        elif t and t[0].islower():
            t = t[0].upper() + t[1:]
        br = OxmlElement("w:br"); p.runs[-1]._r.append(br)
        rt = p.add_run(t)
        rt.font.bold = bool(A["title_bold"])
        if A["title_alignment"] != A["alignment"]:
            # заголовок отдельной строкой симметрично тексту: делаем отдельным абзацем
            br_el = p.runs[-1]._r
            p._p.remove(rt._r)
            # убрать последний br
            for b in list(p._p.iter(qn("w:br")))[-1:]:
                b.getparent().remove(b)
            q = self.doc.add_paragraph(style=self.st_app)
            q.paragraph_format.page_break_before = False
            q.alignment = ox.ALIGN[A["title_alignment"]]
            q.add_run(t).font.bold = bool(A["title_bold"])
            ox.paragraph_set_outline_level(q, 9)
        name = f"_Toc{self._next_bm()}"
        self._bookmark(p, name)
        ox.paragraph_set_outline_level(p, 0)
        stat = f" ({status})" if (status and self.P["toc"].get("appendix_status", True)) else ""
        if self.std == "7.32" and not status:
            self.warnings.append(f"приложение {letter}: не указан статус; по ГОСТ 7.32 п. 6.17.7 в содержании приводят "
                                 "обозначение, статус и наименование (обязательное / рекомендуемое / справочное)")
        toc_text = f"{head}{stat} {t}"
        self._toc_entries.append({"level": 1, "label": "", "text": toc_text, "bm": name, "kind": "app",
                                  "head": head + stat, "title": t, "orig_title": title.strip().rstrip("."),
                                  "find": head, "par": p._p})
        if key:
            self.reg["app"][key] = letter
        self._after_table = False
        return p

    # ====================================================================== источники ==
    def sources(self, records: list[dict], title: str | None = None, order: str | None = None,
                biblio_opts: dict | None = None, heading: bool = True):
        """Список использованных источников. records: [{"key": "ivanov", "record": {...}} | {"key": .., "text": ".."}].
        Порядок: по первой ссылке в тексте (ГОСТ 7.32 п. 6.16) или по алфавиту (order='alphabetical')."""
        S = self.P["sources"]
        self._src_opts = {"surname_comma": S["surname_comma"], "initials_space": S["initials_space"], "dash": S["dash"],
                          "style": S.get("biblio_standard", "7.1-2003"), **(biblio_opts or {})}
        self._src_order_mode = order or S["order"]
        for r in records:
            k = r["key"]
            text = r.get("text") or biblio.format_record(r["record"], **self._src_opts)
            self.sources_defs[k] = {"key": k, "text": text}
        if heading:
            self.structural_heading(title or S["title"], in_toc=True)
        ph = self.doc.add_paragraph(style=self.st_source)
        self.sources_anchor = ph._p
        return ph

    def cite(self, *keys: str, pages: str | None = None) -> str:
        """Токен ссылки на источник(и) для вставки в текст: doc.cite('a','b') -> '{src:a,b}'."""
        return "{src:" + ",".join(keys) + (f"|{pages}" if pages else "") + "}"

    # ======================================================================= финал ====
    def _all_paragraph_elements(self):
        """Абзацы тела и сносок (токены {src:...}, {fig:...} бывают и в тексте сносок)."""
        yield from self.doc.element.body.iter(qn("w:p"))
        if self._footnotes is not None:
            yield from self._footnotes._root.iter(qn("w:p"))

    def _footnote_texts(self) -> dict[str, str]:
        notes = {}
        if self._footnotes is not None:
            for fn in self._footnotes._root.findall(qn("w:footnote")):
                notes[fn.get(qn("w:id"))] = "".join(t.text or "" for t in fn.iter(qn("w:t")))
        return notes

    @staticmethod
    def _text_in_order(p, notes: dict[str, str]) -> str:
        """Текст абзаца с текстом его сносок в месте знака сноски (для порядка первого упоминания источников)."""
        parts = []
        for el in p.iter(qn("w:t"), qn("w:footnoteReference")):
            parts.append(el.text or "" if el.tag == qn("w:t") else f" {notes.get(el.get(qn('w:id')), '')} ")
        return "".join(parts)

    def _finalize_sources(self):
        _saved_app, self._cur_app = self._cur_app, None  # список источников - не текст приложения
        try:
            self._finalize_sources_impl()
        finally:
            self._cur_app = _saved_app

    def _finalize_sources_impl(self):
        if not self.sources_defs:
            return
        order: list[str] = []
        notes = self._footnote_texts()
        for p in self.doc.element.body.iter(qn("w:p")):
            txt = self._text_in_order(p, notes)
            for m in TOKEN_RE.finditer(txt):
                if m.group(1) == "src":
                    for k in m.group(2).split("|")[0].split(","):
                        k = k.strip()
                        if k in self.sources_defs and k not in order:
                            order.append(k)
        uncited = [k for k in self.sources_defs if k not in order]
        if self._src_order_mode == "alphabetical":
            keys = [k for k in self.sources_defs]
            keys.sort(key=lambda k: biblio.sort_key(self.sources_defs[k]["text"]))
            order = keys
        else:
            if uncited:
                self.warnings.append("источники без ссылок в тексте (добавлены в конец списка): " + ", ".join(uncited))
            order += uncited
        self.sources_order = order
        S = self.P["sources"]
        fmt = S["number_format"]
        tail = fmt.split("{n}")[1]
        lv = [{"text": "%1" + tail, "fmt": "decimal", "suff": "space", "first_line_cm": S["first_line_indent_cm"],
               "left_cm": 0}]
        num_id = ox.add_multilevel_numbering(self.doc, lv, "Список источников")
        anchor = self.sources_anchor
        for k in order:
            p = self.doc.add_paragraph(style=self.st_source)
            self._runs(p, ox.non_breaking(self.sources_defs[k]["text"]))
            ox.paragraph_set_num(p, num_id, 0)
            anchor.addprevious(p._p)
        anchor.getparent().remove(anchor)

    def _resolve_tokens(self):
        src_no = {k: i + 1 for i, k in enumerate(self.sources_order)}
        cfg = self.P["sources"]["citation_format"]
        missing = set()

        def repl(m):
            kind, arg = m.group(1), m.group(2).strip()
            if kind == "src":
                keys, _, pages = arg.partition("|")
                nums = []
                for k in keys.split(","):
                    k = k.strip()
                    if k in src_no:
                        nums.append(src_no[k])
                    else:
                        missing.add(("src", k))
                if not nums:
                    return "[?]"
                S = self.P["sources"]
                return biblio.cite(nums, pages.strip() or None, cfg, group_sep=S.get("citation_group_sep", "; "),
                                   range_mode=S.get("citation_range", "inner"))
            val = self.reg.get(kind, {}).get(arg)
            if val is None:
                missing.add((kind, arg))
                return "??"
            return val

        for p in self._all_paragraph_elements():
            for t in p.iter(qn("w:t")):
                if t.text and "{" in t.text:
                    new = TOKEN_RE.sub(repl, t.text)
                    if "{app:" in t.text and "" in self.reg.get("app", {}).values():
                        # единственное приложение ЕСПД без номера: «приложение {app:x}, ...» -> «приложение, ...»
                        new = re.sub(r"[ \u00a0]+(?=[,.;:)\]])", "", new)
                        new = re.sub(r"(?<=\S)[ \u00a0]{2,}(?=\S)", " ", new)
                    t.text = new
        if missing:
            self.warnings.append("неразрешённые ссылки: " + ", ".join(f"{a}:{b}" for a, b in sorted(missing)))

    # ---------------------------------------------------------------- содержание -------
    def toc(self, title: str | None = None):
        """Поставить «СОДЕРЖАНИЕ» (поле TOC Word с уже заполненными номерами страниц)."""
        T = self.P["toc"]
        text = title or T["title"]
        p = self.doc.add_paragraph(style=self.st_toc_title)
        p.add_run(text.upper() if self.P["struct_heading"]["caps"] else text)
        self._toc_placeholder = p._p  # записи содержания вставляются сразу после заголовка

    def _toc_style_id(self, level: int) -> str:
        try:
            return self.doc.styles[f"toc {level}"].style_id
        except KeyError:
            return f"TOC{level}"

    @staticmethod
    def _sentence_case(t: str) -> str:
        """«НАЗНАЧЕНИЕ ПРОГРАММЫ» -> «Назначение программы»; смешанный регистр (аббревиатуры) не трогаем."""
        t = t.strip()
        if t.isupper():
            t = t.lower()
        return t[:1].upper() + t[1:]

    def _toc_text(self, e: dict) -> str:
        T = self.P["toc"]
        t = e["text"]
        case = T["structural_case"]
        if e["kind"] == "struct":
            if case == "capitalize":
                t = t.capitalize() if t.isupper() else t
            elif case == "lower":
                t = t.lower().capitalize()
        elif e["kind"] == "app":
            if case in ("capitalize", "lower"):
                parts = e["head"].split(" ", 1)  # «ПРИЛОЖЕНИЕ А»: регистр меняем только у слова, буква-обозначение остаётся
                word = parts[0].lower().capitalize()
                head = word + (" " + parts[1] if len(parts) > 1 else "")
                title = e.get("orig_title", e["title"])
                if case == "lower":  # 19.106 п. 2.1.4: наименования в содержании - строчными (кроме заглавных и аббревиатур)
                    title = self._sentence_case(title)
                t = f"{head} {title}".strip()
        elif case == "lower":  # заголовки разделов ЕСПД набраны прописными - в содержании строчными
            t = self._sentence_case(e.get("orig", t))
        return t

    def _build_toc(self, page_map: dict | None = None):
        if self._toc_placeholder is None:
            return
        T = self.P["toc"]
        W = text_width_cm(self.P["page"])   # содержание - на книжной странице
        for el in self._toc_elements:
            if el.getparent() is not None:
                el.getparent().remove(el)
        self._toc_elements = []
        entries = [e for e in self._toc_entries if T["include_structural"] or e["kind"] != "struct"]
        entries = [e for e in entries if e["level"] <= T["levels"]]
        if not entries:
            return
        levels = max(e["level"] for e in entries)
        instr = f'TOC \\o "1-{max(levels, 1)}" \\h \\z \\u'
        anchor = self._toc_placeholder
        paras = []
        # место под номер «1.1.1» (у каждого уровня - по самому широкому номеру): цифра ~0,5 em, точка ~0,25 em
        em_cm = (T.get("size_pt") or self.P["font"]["size_pt"]) * 0.0353
        gaps: dict[int, float] = {}
        for e in entries:
            if e["label"]:
                w = (sum(1 for c in e["label"] if c.isdigit()) * 0.5 + e["label"].count(".") * 0.25) * em_cm
                gaps[e["level"]] = max(gaps.get(e["level"], T["number_gap_cm"]), round(w + 0.35, 2))
        for i, e in enumerate(entries):
            gap = gaps.get(e["level"], T["number_gap_cm"])
            p = OxmlElement("w:p")
            ppr = OxmlElement("w:pPr")
            ps = OxmlElement("w:pStyle"); ps.set(qn("w:val"), self._toc_style_id(min(e['level'], 3))); ppr.append(ps)
            tabs = OxmlElement("w:tabs")
            if e["label"]:
                tn = OxmlElement("w:tab"); tn.set(qn("w:val"), "left"); tn.set(qn("w:pos"), str(int(round((T["level_indent_cm"][e["level"] - 1] + gap) * 567))))
                tabs.append(tn)
            tr = OxmlElement("w:tab"); tr.set(qn("w:val"), "right")
            if T["dot_leader"]:
                tr.set(qn("w:leader"), "dot")
            tr.set(qn("w:pos"), str(int(round(W * 567))))
            tabs.append(tr)
            ppr.append(tabs)
            ind = OxmlElement("w:ind")
            base = T["level_indent_cm"][min(e["level"], len(T["level_indent_cm"])) - 1]
            if e["label"]:
                ind.set(qn("w:left"), str(int(round((base + gap) * 567))))
                ind.set(qn("w:hanging"), str(int(round(gap * 567))))
            else:
                ind.set(qn("w:left"), str(int(round(base * 567))))
                ind.set(qn("w:firstLine"), "0")
            ind.set(qn("w:right"), str(int(round(0.8 * 567))))
            ppr.append(ind)
            jc = OxmlElement("w:jc"); jc.set(qn("w:val"), "left"); ppr.append(jc)
            p.append(ppr)
            if i == 0:
                p.append(ox._fld_char("begin"))
                p.append(ox._instr_run(instr))
                p.append(ox._fld_char("separate"))
            h = OxmlElement("w:hyperlink")
            h.set(qn("w:anchor"), e["bm"]); h.set(qn("w:history"), "1")

            def run_with(text=None, tab=False):
                r = OxmlElement("w:r")
                if tab:
                    r.append(OxmlElement("w:tab"))
                else:
                    t = OxmlElement("w:t"); t.set(qn("xml:space"), "preserve"); t.text = text; r.append(t)
                return r
            if e["label"]:
                h.append(run_with(e["label"])); h.append(run_with(tab=True))
            h.append(run_with(self._toc_text(e)))
            h.append(run_with(tab=True))
            h.append(ox._fld_char("begin"))
            h.append(ox._instr_run(f"PAGEREF {e['bm']} \\h"))
            h.append(ox._fld_char("separate"))
            pg = str((page_map or {}).get(e["bm"], 0) or 0)
            h.append(run_with(pg))
            h.append(ox._fld_char("end"))
            p.append(h)
            if i == len(entries) - 1:
                p.append(ox._fld_char("end"))
            paras.append(p)
        prev = anchor
        for p in paras:
            prev.addnext(p)
            prev = p
        self._toc_elements = paras

    def toc_entries(self) -> list[dict]:
        return list(self._toc_entries)

    # ------------------------------------------------------------------- сохранение ----
    def save(self, path: str, two_pass: bool = True) -> str:
        """Сохранить .docx. Двухпроходная сборка: после первого сохранения документ рендерится
        (LibreOffice), по PDF вычисляются страницы заголовков и объём -> заполняются «Содержание» и «Реферат»."""
        self._check_structure_order()
        self._espd_single_appendix()
        self._finalize_sources()
        self._resolve_tokens()
        if self.P["frame"].get("enabled"):
            self._build_inscription()
        self._build_toc()
        if getattr(self, "_abstract_stats", None) is not None:
            self._fill_abstract_stats()
        if self._footnotes:
            self._footnotes.flush()
        sheets_run = getattr(self, "_espd_sheets_run", None)
        long_tables = self.std in ("7.32", "19.106") and any(t["rows"] >= 2 and not t.get("manual")
                                                              for t in self._table_log)
        need = (self._toc_placeholder is not None or (getattr(self, "_abstract_stats", {}) or {}).get("pages") == "auto"
                or sheets_run is not None or long_tables)
        if need and two_pass:
            from render_check import render_info
            info = None
            for _ in range(4):   # таблицы, перешедшие на новую страницу, делятся с «Продолжение таблицы N»
                ox.normalize_document(self.doc)
                self.doc.save(path)
                info = render_info(path, self._toc_entries, with_text=True)
                if not info or not self._split_tables_by_pages(info["pages_text"]):
                    break
            if info:
                if self._toc_placeholder is not None:
                    self._build_toc(info["heading_pages"])
                if getattr(self, "_abstract_stats", None) is not None:
                    self._fill_abstract_stats(info["pages"])
                if sheets_run is not None:
                    lu = 1 if getattr(self, "_espd_lu", False) else 0
                    for t in sheets_run.iter(qn("w:t")):
                        t.text = str(max(1, info["pages"] - lu))
            else:
                self.warnings.append("нет средства рендера (Microsoft Word или LibreOffice): номера страниц в содержании "
                                     "и объём не вычислены; в Word нажмите F9 / «Обновить поле» (включено обновление "
                                     "полей при открытии)")
                if self._toc_placeholder is not None:
                    ox.set_update_fields_on_open(self.doc, True)
        elif self._toc_placeholder is not None:
            ox.set_update_fields_on_open(self.doc, True)
        ox.normalize_document(self.doc)
        self.doc.save(path)
        return path

    _in_manual_split = False

    def _split_tables_by_pages(self, pages: list[str]) -> bool:
        """ГОСТ 7.32 п. 6.6.3 (и ГОСТ 1.5 для ЕСПД): над каждой перенесённой частью таблицы пишут
        «Продолжение таблицы N». По тексту отрендеренных страниц находим строки, с которых таблица
        переходит на новую страницу, и делим её там на части с этой надписью. True - если что-то изменилось."""
        if self.std not in ("7.32", "19.106"):
            return False
        from render_check import _norm
        norm = [_norm(p) for p in pages]
        dash = self.P["caption"]["dash"]
        changed = False
        for t in self._table_log:
            if t.get("done") or t.get("manual") or t["rows"] < 2 or t["tbl"].getparent() is None:
                continue
            t["done"] = True
            data_trs = t["tbl"].findall(qn("w:tr"))[t["n_hdr"]:]
            if any(tr.find(".//" + qn("w:vMerge")) is not None for tr in data_trs):
                self.warnings.append(f"таблица {t['label']}: есть вертикально объединённые ячейки - «Продолжение таблицы» "
                                     "автоматически не ставится; проверьте перенос (split_after_rows)")
                continue
            start = 0
            if t.get("caption"):
                cap = _norm(f"Таблица {t['label']} {dash} {t['caption']}")[:60]
                for k, pg in enumerate(norm):
                    if cap and cap in pg:
                        start = k
                        break
            cur, breaks = None, []
            for i, cells in enumerate(t["row_texts"]):
                cands = [_norm(" ".join(c for c in cells if c.strip()))]
                cands += [_norm(c) for c in cells if len(c.strip()) >= 3][:1]
                found = None
                for c in cands:
                    if len(c) < 2:
                        continue
                    for k in range(cur if cur is not None else start, len(norm)):
                        if c in norm[k]:
                            found = k
                            break
                    if found is not None:
                        break
                if found is None:
                    continue
                if cur is None:
                    cur = found
                elif found > cur:
                    breaks.append(i)
                    cur = found
            if breaks:
                self._split_table_xml(t, breaks)
                changed = True
        return changed

    def _split_table_xml(self, t: dict, breaks: list[int]):
        import copy as _copy
        tbl = t["tbl"]
        trs = tbl.findall(qn("w:tr"))
        n_hdr = t["n_hdr"]
        hdr, data = trs[:n_hdr], trs[n_hdr:]
        n_rows = t["rows"]
        tail = data[n_rows:]          # строка примечания внутри таблицы (Р 2.105) - в последнюю часть
        data = data[:n_rows]
        bounds = breaks + [n_rows]
        anchor = tbl
        for a, b in zip(bounds[:-1], bounds[1:]):
            new = _copy.deepcopy(tbl)
            for tr in new.findall(qn("w:tr")):
                new.remove(tr)
            for h in hdr:
                new.append(_copy.deepcopy(h))
            for tr in data[a:b]:
                new.append(tr)
            if b == n_rows:
                for tr in tail:
                    new.append(tr)
            p = self.doc.add_paragraph(style=self.st_cap_tbl)
            p.add_run(self.P["caption"].get("table_continuation", "Продолжение таблицы {n}").replace("{n}", t["label"]))
            p.paragraph_format.keep_with_next = True
            anchor.addnext(p._p)
            p._p.addnext(new)
            anchor = new
        self.warnings.append(f"таблица {t['label']}: перенесена на следующую страницу - добавлено «Продолжение "
                             f"таблицы {t['label']}» ({len(breaks)} шт.)")

    def _check_structure_order(self):
        """Порядок «источники / приложения»: 7.32 (разд. 4) - список источников ПЕРЕД приложениями;
        Р 2.105 (п. 6.1.1) и 19.106 (п. 1.6) - библиография / перечень ссылочных документов ПОСЛЕ приложений."""
        if self.sources_anchor is None or not self._toc_entries:
            return
        body = list(self.doc.element.body.iterchildren())
        pos = {el: i for i, el in enumerate(body)}
        src_i = pos.get(self.sources_anchor)
        app_i = [pos.get(e.get("par")) for e in self._toc_entries if e["kind"] == "app" and e.get("par") in pos]
        if src_i is None or not app_i:
            return
        if self.std == "7.32" and src_i > min(app_i):
            self.warnings.append("структура: по ГОСТ 7.32 (разд. 4) «Список использованных источников» идёт ПЕРЕД "
                                 "приложениями - вызовите sources(...) до первого appendix(...)")
        if self.std in ("2.105", "19.106") and src_i < max(app_i):
            what = "«Библиография» (Р 2.105 п. 6.1.1, 6.4.2)" if self.std == "2.105" else \
                "«Перечень ссылочных документов» (19.106 п. 1.6)"
            self.warnings.append(f"структура: {what} размещают ПОСЛЕ приложений - вызовите sources(...) после "
                                 "последнего appendix(...)")

    def _espd_single_appendix(self):
        """ГОСТ 19.106 п. 2.9.2: приложения нумеруют, только если их больше одного."""
        if self.P["appendix"]["number_style"] != "digit" or len(self._app_letters) != 1:
            return
        word = self.P["appendix"]["word"]
        for e in self._toc_entries:
            if e["kind"] != "app":
                continue
            par = e.get("par")
            if par is not None:
                for t in par.iter(qn("w:t")):
                    if t.text and t.text.strip() == e["find"]:
                        t.text = word
                        break
            e["head"] = word + e["head"][len(e["find"]):]
            e["find"] = word
        for k in self.reg["app"]:
            self.reg["app"][k] = ""

    # необходимые внутренние структуры
    _app_fig_total = 0
    _app_tbl_total = 0
    _sec_counters: dict = {}
    _table_log: list = []
    app_counters: dict = {"fig": 0, "tbl": 0, "eq": 0, "lst": 0}
    _app_h: list = [0, 0, 0, 0]


# Инициализация изменяемых атрибутов уровня экземпляра
_orig_init = GostDocument.__init__


def _init(self, *a, **kw):
    self._sec_counters = {}
    self._table_log = []
    self.app_counters = {"fig": 0, "tbl": 0, "eq": 0, "lst": 0}
    self._app_h = [0, 0, 0, 0]
    _orig_init(self, *a, **kw)


GostDocument.__init__ = _init  # type: ignore

try:  # подмешиваем титульные листы и офисные документы, если модули есть
    from builder_titles import TitlesMixin
    for _n, _f in TitlesMixin.__dict__.items():
        if not _n.startswith("__"):
            setattr(GostDocument, _n, _f)
except ImportError:
    pass
