#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Титульные листы и служебные структурные элементы (подмешивается в GostDocument).

Титульный лист отчёта о НИР - по ГОСТ 7.32-2017 (п. 6.10, прил. А, Г). Титульные листы курсовых,
ВКР, рефератов ГОСТ 7.32 прямо не регламентирует: их состав задают вузы -> title_page_work()
реализует типовую компоновку, все строки задаются параметрами.
"""
from __future__ import annotations

import re

from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Mm, Pt

import ooxml as ox

DATE_LINE = "«____» ____________ 20__ г."


class TitlesMixin:
    # ------------------------------------------------------------------ служебные -----
    def _tp_par(self, container, text: str = "", align: str = "center", size: float | None = None,
                bold: bool | None = None, italic: bool | None = None, before: float = 0, after: float = 0,
                caps: bool = False, left_cm: float | None = None, keep: bool = False, first=True):
        """Абзац титульного листа: одинарный интервал, без абзацного отступа."""
        if first and hasattr(container, "paragraphs") and len(container.paragraphs) == 1 \
                and not container.paragraphs[0].text and not getattr(container, "_tp_used", False):
            p = container.paragraphs[0]
            container._tp_used = True
        else:
            p = container.add_paragraph()
        p.style = self.doc.styles["Normal"]
        ox.para_fmt(p, align=align, first_line_cm=0, line_spacing=1.0, before_pt=before, after_pt=after,
                    left_cm=left_cm)
        if text:
            self._runs(p, self._nb(text.upper() if caps else text))
            for r in p.runs:
                if size:
                    r.font.size = Pt(size)
                if bold is not None and r.font.bold is None:
                    r.font.bold = bold
                if italic is not None and r.font.italic is None:
                    r.font.italic = italic
        return p

    def _tp_layout(self, top_fn, bottom_fn, bottom_mm: float = 30):
        """Страница-таблица: верхняя часть заполняется top_fn(cell), нижняя - bottom_fn(cell) (внизу листа)."""
        pg = self.P["page"]
        text_h = pg["height_mm"] - pg["margin_top_mm"] - pg["margin_bottom_mm"] - 4
        tw = self._tw()
        t = self.doc.add_table(rows=2, cols=1)
        ox.set_table_borders(t, "none")
        ox.set_table_width(t, [tw])
        ox.set_cell_margins(t, 0)
        ox.set_row_height(t.rows[0], text_h - bottom_mm)
        ox.set_row_height(t.rows[1], bottom_mm)
        top, bot = t.cell(0, 0), t.cell(1, 0)
        ox.set_cell_valign(top, "top")
        ox.set_cell_valign(bot, "bottom")
        top_fn(top)
        bottom_fn(bot)
        return t

    def _tp_two_col(self, container, left_lines: list[str], right_lines: list[str], widths=None,
                    left_align="left", right_align="left", before=0, after=0, size=None):
        tw = self._tw()
        widths = widths or [tw / 2, tw / 2]
        t = container.add_table(rows=1, cols=2)
        ox.set_table_borders(t, "none")
        ox.set_table_width(t, widths)
        ox.set_cell_margins(t, 0, left_mm=0)
        for cell, lines, al in ((t.cell(0, 0), left_lines, left_align), (t.cell(0, 1), right_lines, right_align)):
            cell.text = ""
            for i, ln in enumerate(lines):
                p = cell.paragraphs[0] if i == 0 else cell.add_paragraph()
                p.style = self.doc.styles["Normal"]
                ox.para_fmt(p, align=al, first_line_cm=0, line_spacing=1.0, before_pt=0, after_pt=0)
                self._runs(p, self._nb(ln))
                if size:
                    for r in p.runs:
                        r.font.size = Pt(size)
        return t

    def _tp_sign_block(self, container, title: str | None, position_lines: list[str], name: str,
                       date_line: str = DATE_LINE, width_cm: float | None = None, align_left=True):
        """Блок «УТВЕРЖДАЮ / СОГЛАСОВАНО»: должность, подпись, расшифровка, дата."""
        lines = []
        if title:
            lines.append(title)
        lines += position_lines
        lines.append(f"__________ {name}")
        lines.append(date_line)
        return lines

    # ====================================================== титульный лист НИР (7.32) ====
    def title_page_report(self, ministry: str = "", organization_full: str = "", organization_short: str = "",
                          udc: str = "", reg_nioktr: str = "", reg_ikrbs: str = "",
                          approve: dict | None = None, agree: dict | None = None,
                          report_kind_line1: str = "ОТЧЕТ", report_kind_line2: str = "О НАУЧНО-ИССЛЕДОВАТЕЛЬСКОЙ РАБОТЕ",
                          nir_title: str = "", report_title: str = "", report_type: str = "заключительный",
                          stage: str = "", program: str = "", book: str | int | None = None,
                          supervisors: list[dict] | None = None, city: str = "", year: str | int = ""):
        """Титульный лист отчёта о НИР по ГОСТ 7.32-2017 (прил. А/Г).
        approve/agree: {"position": ["Директор ВИНИТИ РАН,", "академик РАН"], "name": "Ю.М. Арский", "date": "«__» ___ 2015 г."}
        supervisors: [{"position": ["Руководитель НИР,", "директор ВИНИТИ РАН,"], "name": "Ю.М. Арский"}]"""
        P = self.P

        def top(cell):
            first = True
            if ministry:
                self._tp_par(cell, ministry, "center"); first = False
            if organization_full:
                self._tp_par(cell, organization_full, "center", caps=True)
            if organization_short:
                self._tp_par(cell, f"({organization_short})", "center", caps=True)
            self._tp_par(cell, "", "left", before=0)
            self._tp_par(cell, "", "left")
            for ln in (f"УДК {udc}" if udc else "", f"Рег. № НИОКТР {reg_nioktr}" if reg_nioktr else "",
                       f"Рег. № ИКРБС {reg_ikrbs}" if reg_ikrbs else ""):
                if ln:
                    self._tp_par(cell, ln, "left")
            self._tp_par(cell, "", "left"); self._tp_par(cell, "", "left")
            # грифы
            tw = self._tw()
            left_lines, right_lines = [], []
            if agree:
                left_lines = ["СОГЛАСОВАНО"] + agree.get("position", []) + [f"__________ {agree.get('name', '')}",
                                                                           agree.get("date", DATE_LINE)]
            if approve:
                right_lines = ["УТВЕРЖДАЮ"] + approve.get("position", []) + [f"__________ {approve.get('name', '')}",
                                                                            approve.get("date", DATE_LINE)]
            if left_lines or right_lines:
                self._tp_two_col(cell, left_lines, right_lines, [tw * 0.5, tw * 0.5],
                                 left_align="left", right_align="left")
            self._tp_par(cell, "", "left"); self._tp_par(cell, "", "left")
            self._tp_par(cell, report_kind_line1, "center")
            self._tp_par(cell, report_kind_line2, "center")
            self._tp_par(cell, "", "center")
            # п. 6.10.1: наименование НИР - строчными с первой прописной; наименование отчёта - прописными,
            # над ним «по теме:»; если наименования совпадают (или задано одно) - одно наименование прописными
            nir_t, rep_t = (nir_title or "").strip(), (report_title or "").strip()
            if nir_t and rep_t and nir_t.lower() != rep_t.lower():
                self._tp_par(cell, nir_t, "center")
                self._tp_par(cell, "по теме:", "center")
                self._tp_par(cell, rep_t, "center", caps=True)
            elif nir_t or rep_t:
                self._tp_par(cell, rep_t or nir_t, "center", caps=True)
            if report_type or stage:
                inner = report_type + (f", {stage}" if stage else "")
                self._tp_par(cell, f"({inner})", "center", before=6)
            if program:
                self._tp_par(cell, program, "center", before=6)
            if book:
                self._tp_par(cell, f"Книга {book}", "center", before=6)
            self._tp_par(cell, "", "left"); self._tp_par(cell, "", "left")
            for s in supervisors or []:
                pos = list(s.get("position", []))
                if pos:
                    pos[-1] = pos[-1]
                self._tp_two_col(cell, pos, [f"{s.get('signature', 'подпись, дата')}   {s.get('name', '')}"],
                                 [tw * 0.55, tw * 0.45], left_align="left", right_align="left")
                self._tp_par(cell, "", "left")

        def bottom(cell):
            self._tp_par(cell, f"{city} {year}".strip(), "center")

        self._tp_layout(top, bottom)
        return self

    # ================================================= титульный лист учебной работы ======
    def title_page_work(self, ministry: str = "", organization: str = "", faculty: str = "", department: str = "",
                        work_type: str = "КУРСОВАЯ РАБОТА", discipline: str = "", topic: str = "",
                        author_lines: list[str] | None = None, supervisor_lines: list[str] | None = None,
                        extra_right_lines: list[str] | None = None, city: str = "", year: str | int = "",
                        bold_work_type: bool = False, top_lines: list[str] | None = None):
        """Типовой титульный лист курсовой/дипломной/реферата. ГОСТ 7.32 его состав не нормирует,
        поэтому все строки берутся из аргументов (требования вуза имеют приоритет)."""
        tw = self._tw()

        def top(cell):
            if ministry:
                self._tp_par(cell, ministry, "center", caps=True)
            if organization:
                self._tp_par(cell, organization, "center", before=6)
            for ln in top_lines or []:
                self._tp_par(cell, ln, "center")
            if faculty:
                self._tp_par(cell, faculty, "center", before=12)
            if department:
                self._tp_par(cell, department, "center", before=6)
            self._tp_par(cell, "", "center"); self._tp_par(cell, "", "center"); self._tp_par(cell, "", "center")
            self._tp_par(cell, work_type, "center", bold=bold_work_type or None, caps=True, before=24)
            if discipline:
                disc = re.sub(r"^\s*по\s+дисциплине\s*", "", discipline.strip(), flags=re.I).strip("«» ")
                self._tp_par(cell, f"по дисциплине «{disc}»", "center", before=12)
            if topic:
                tp = re.sub(r"^\s*на\s+тему:?\s*", "", topic.strip(), flags=re.I).strip("«» ")
                self._tp_par(cell, f"на тему: «{tp}»", "center", before=12)
            self._tp_par(cell, "", "center"); self._tp_par(cell, "", "center"); self._tp_par(cell, "", "center")
            right = []
            for ln in (author_lines or []):
                right.append(ln)
            if author_lines and supervisor_lines:
                right.append("")
            for ln in (supervisor_lines or []):
                right.append(ln)
            for ln in (extra_right_lines or []):
                right.append(ln)
            if right:
                self._tp_two_col(cell, [""], right, [tw * 0.45, tw * 0.55], left_align="left", right_align="left")

        def bottom(cell):
            self._tp_par(cell, f"{city} {year}".strip(), "center")

        self._tp_layout(top, bottom)
        return self

    def title_page_custom(self, top_blocks: list[dict], bottom_text: str = ""):
        """Произвольный титульный лист: top_blocks=[{"text": "...", "align": "center", "caps": False,
        "bold": None, "before": 0, "after": 0, "size": None}, ...] + строка внизу (город, год)."""
        def top(cell):
            for b in top_blocks:
                self._tp_par(cell, b.get("text", ""), b.get("align", "center"), size=b.get("size"),
                             bold=b.get("bold"), italic=b.get("italic"), before=b.get("before", 0),
                             after=b.get("after", 0), caps=b.get("caps", False), left_cm=b.get("left_cm"))

        def bottom(cell):
            self._tp_par(cell, bottom_text, "center")
        self._tp_layout(top, bottom)
        return self

    # ============================================= ЕСПД: лист утверждения / титул ========
    def title_page_espd(self, organization: str = "", approve: dict | None = None, program_name: str = "",
                        doc_name: str = "", designation: str = "", approval_sheet: bool = True,
                        city_year: str = "", agree: dict | None = None, developers: list[dict] | None = None):
        """Титульная часть программного документа (ГОСТ 19.106 п. 1.6; компоновка - по ГОСТ 19.104-78, типовая).
        approval_sheet=True: лист утверждения (ЛУ) - отдельным разделом, в общее количество листов не входит
        (п. 1.6), затем титульный лист - первый лист документа (номер на нём не ставится).
        approve/agree: {"position": [...], "name": "И.О. Фамилия", "date": "..."};
        developers: [{"position": "Руководитель разработки", "name": "И.О. Фамилия"}, ...] - подписи на ЛУ.
        designation («RU.12345678.00001-01 34 01») выводится и в верхнем колонтитуле под номером страницы
        (форма 1: поле 2 - обозначение документа)."""
        tw = self._tw()
        self._espd_designation = designation
        self._espd_lu = bool(approval_sheet)

        def grifs(cell):
            left = ["СОГЛАСОВАНО"] + agree.get("position", []) + [f"__________ {agree.get('name', '')}",
                                                                 agree.get("date", DATE_LINE)] if agree else [""]
            right = ["УТВЕРЖДАЮ"] + approve.get("position", []) + [f"__________ {approve.get('name', '')}",
                                                                  approve.get("date", DATE_LINE)] if approve else [""]
            if agree or approve:
                self._tp_two_col(cell, left, right, [tw * 0.5, tw * 0.5])

        def lu_top(cell):
            if organization:
                self._tp_par(cell, organization, "center", caps=True)
            self._tp_par(cell, "", "center")
            grifs(cell)
            for _ in range(3):
                self._tp_par(cell, "", "center")
            if program_name:
                self._tp_par(cell, program_name, "center", caps=True)
            if doc_name:
                self._tp_par(cell, doc_name, "center", caps=True, before=12)
            self._tp_par(cell, "ЛИСТ УТВЕРЖДЕНИЯ", "center", before=12)
            if designation:
                self._tp_par(cell, f"{designation}-ЛУ", "center", before=12)
            if developers:
                for _ in range(2):
                    self._tp_par(cell, "", "center")
                lines = ["Представители", "предприятия-разработчика"]
                for d in developers:
                    lines += [""] + ([d["position"]] if isinstance(d.get("position"), str) else d.get("position", []))
                    lines += [f"__________ {d.get('name', '')}", d.get("date", DATE_LINE)]
                self._tp_two_col(cell, [""], lines, [tw * 0.5, tw * 0.5])

        def bottom(cell):
            self._tp_par(cell, city_year, "center")

        if approval_sheet:
            self._tp_layout(lu_top, bottom)
            # ЛУ - отдельный раздел: титульный лист начинает нумерацию с 1 (ЛУ в количество листов не входит)
            from docx.enum.section import WD_SECTION
            new_sec = self.doc.add_section(WD_SECTION.NEW_PAGE)
            for p in self.doc.paragraphs[::-1]:   # абзац-носитель sectPr предыдущего раздела - крошечный
                if p._p.find(qn("w:pPr")) is not None and p._p.find(qn("w:pPr")).find(qn("w:sectPr")) is not None:
                    ox.para_fmt(p, first_line_cm=0, before_pt=0, after_pt=0)
                    p.paragraph_format.line_spacing = Pt(1)
                    from docx.enum.text import WD_LINE_SPACING
                    p.paragraph_format.line_spacing_rule = WD_LINE_SPACING.EXACTLY
                    break
            pg = new_sec._sectPr.find(qn("w:pgNumType"))
            if pg is None:
                pg = OxmlElement("w:pgNumType")
                new_sec._sectPr.append(pg)
            pg.set(qn("w:start"), "1")
            new_sec.different_first_page_header_footer = True

        def tl_top(cell):
            if approval_sheet and designation:
                self._tp_two_col(cell, ["УТВЕРЖДЕН", f"{designation}-ЛУ"], [""], [tw * 0.5, tw * 0.5])
            for _ in range(5):
                self._tp_par(cell, "", "center")
            if program_name:
                self._tp_par(cell, program_name, "center", caps=True)
            if doc_name:
                self._tp_par(cell, doc_name, "center", caps=True, before=12)
            if designation:
                self._tp_par(cell, designation, "center", before=12)
            p = self._tp_par(cell, "Листов ", "center", before=12)
            # число листов документа без ЛУ: поле SECTIONPAGES (страницы текущего раздела), уточняется при сборке
            self._espd_sheets_run = ox.add_field(p, "SECTIONPAGES", "1", font_name=self.P["font"]["name"])

        self._tp_layout(tl_top, bottom)
        if designation:
            self._espd_header_designation(designation)
        return self

    def _espd_header_designation(self, designation: str):
        """Форма 1 ГОСТ 19.106: поле 1 - номер страницы, поле 2 - обозначение документа (в верхней части листа)."""
        sec = self.doc.sections[0]
        hdr = sec.header
        hdr.is_linked_to_previous = False
        q = hdr.add_paragraph()
        q.style = self.doc.styles["Normal"]
        ox.para_fmt(q, align="center", first_line_cm=0, line_spacing=1.0, before_pt=0, after_pt=0)
        r = q.add_run(designation)
        r.font.size = Pt(self.P["page_numbers"].get("size_pt") or 12)

    # ================================================================ служебные блоки ====
    def performers_list(self, rows: list[dict], title: str = "СПИСОК ИСПОЛНИТЕЛЕЙ"):
        """Список исполнителей (7.32, п. 6.11, прил. Б). rows: {"role": "Руководитель НИР, ...", "name": "А. Кабакович",
        "sections": "(введение, заключение)"} или {"group": "Исполнители:"}.
        В содержание не входит (7.32 п. 5.4.1: содержание - от введения до приложений)."""
        self.structural_heading(title, in_toc=False)
        tw = self._tw()
        widths = [tw * 0.50, tw * 0.28, tw * 0.22]
        t = self.doc.add_table(rows=0, cols=3)
        ox.set_table_borders(t, "none")
        ox.set_table_width(t, widths)
        ox.set_cell_margins(t, 0.5, left_mm=0)
        for r in rows:
            row = t.add_row()
            if "group" in r:
                m = row.cells[0].merge(row.cells[2])
                m.text = ""
                p = m.paragraphs[0]; p.style = self.st_plain
                p.paragraph_format.space_before = Pt(10)
                self._runs(p, r["group"])
                continue
            c0, c1, c2 = row.cells
            for c in (c0, c1, c2):
                c.text = ""
                c.paragraphs[0].style = self.st_cell
                ox.set_cell_valign(c, "bottom")
            self._runs(c0.paragraphs[0], r["role"])
            c0.paragraphs[0].paragraph_format.line_spacing = 1.0
            for pp in (c0.paragraphs[0], c1.paragraphs[0], c2.paragraphs[0]):
                for rr in pp.runs:
                    rr.font.size = Pt(self.P["font"]["size_pt"])
            ox.set_cell_border(c1, bottom={"val": "single", "sz": 4})
            cap = c1.add_paragraph(); cap.style = self.st_cell
            cap.alignment = WD_ALIGN_PARAGRAPH.CENTER
            rr = cap.add_run("подпись, дата" + (f" {r['sections']}" if r.get("sections") else ""))
            rr.font.size = Pt(9)
            self._runs(c2.paragraphs[0], r["name"])
            c2.paragraphs[0].paragraph_format.left_indent = Cm(0.3)
            c2.paragraphs[0].runs[0].font.size = Pt(self.P["font"]["size_pt"]) if c2.paragraphs[0].runs else None
        return t

    def abstract(self, keywords: list[str], text: str | list[str], stats: dict | None = None,
                 title: str = "РЕФЕРАТ", report_word: str = "Отчет"):
        """Реферат (7.32 п. 5.3, 6.12): сведения об объёме, ключевые слова (5-15, ПРОПИСНЫЕ), текст.
        stats: {"pages": 85|"auto", "books": 1, "figures": "auto", "tables": "auto", "sources": "auto", "appendices": "auto"}"""
        if not (5 <= len(keywords) <= 15):
            self.warnings.append(f"реферат: ключевых слов {len(keywords)}, требуется от 5 до 15 (7.32 п. 5.3.2.1)")
        self.structural_heading(title, in_toc=False)   # 7.32 п. 5.4.1: реферат в содержание не входит
        self._abstract_stats = stats or {}
        self._abstract_report_word = report_word
        p = self.doc.add_paragraph(style=self.doc.styles["Normal"])
        self._abstract_par = p
        self._fill_abstract_stats()
        kw = ", ".join(k.strip().upper() for k in keywords)
        q = self.doc.add_paragraph(style=self.doc.styles["Normal"])
        q.alignment = ox.ALIGN["left"]  # п. 6.12.2: ключевые слова в строку, прописными, без абзацного отступа
        q.paragraph_format.first_line_indent = Cm(0)
        q.add_run(kw)
        for t in ([text] if isinstance(text, str) else text):
            self.paragraph(t)

    def _fill_abstract_stats(self, pages: int | None = None):
        s = getattr(self, "_abstract_stats", None)
        if s is None:
            return
        p = self._abstract_par
        for r in list(p.runs):
            r._r.getparent().remove(r._r)
        parts = []
        pg = s.get("pages")
        if pg == "auto":
            pg = pages or "XX"
        if pg:
            parts.append(f"{self._abstract_report_word} {pg} с.")
        if s.get("books"):
            parts.append(f"{s['books']} кн.")

        def val(k, default):
            v = s.get(k)
            if v == "auto":
                return default
            return v
        # «auto» - все рисунки/таблицы, включая приложения; явное число берётся как есть
        figs = val("figures", self.counters["fig"] + getattr(self, "_app_fig_total", 0))
        tabs = val("tables", self.counters["tbl"] + getattr(self, "_app_tbl_total", 0))
        srcs = val("sources", len(self.sources_defs))
        apps = val("appendices", len(self._app_letters))
        if figs:
            parts.append(f"{figs} рис.")
        if tabs:
            parts.append(f"{tabs} табл.")
        if srcs:
            parts.append(f"{srcs} источн.")
        if apps:
            parts.append(f"{apps} прил.")
        p.add_run(", ".join(parts))

    def terms(self, items: list[tuple[str, str]], title: str = "ТЕРМИНЫ И ОПРЕДЕЛЕНИЯ",
              intro: str | None = "В настоящем отчете о НИР применяют следующие термины с соответствующими определениями:",
              sort: bool = True):
        """Термины и определения: слева термин, справа через тире определение, по алфавиту (7.32 п. 6.14)."""
        self.structural_heading(title)
        self._glossary(items, intro, sort)

    def abbreviations(self, items: list[tuple[str, str]], title: str = "ПЕРЕЧЕНЬ СОКРАЩЕНИЙ И ОБОЗНАЧЕНИЙ",
                      intro: str | None = "В настоящем отчете о НИР применяют следующие сокращения и обозначения:",
                      sort: bool = True):
        """Перечень сокращений и обозначений (7.32 п. 5.6, 6.15). Если обозначений < 3, перечень не нужен."""
        if len(items) < 3:
            self.warnings.append("перечень сокращений: менее трёх обозначений - перечень не составляют (7.32 п. 5.6.3)")
        self.structural_heading(title)
        self._glossary(items, intro, sort)

    def _glossary(self, items, intro, sort):
        if intro:
            self.paragraph(intro)
        if sort:
            items = sorted(items, key=lambda x: x[0].lower().replace("ё", "е"))
        tw = self._tw()
        t = self.doc.add_table(rows=0, cols=3)
        ox.set_table_borders(t, "none")
        w = [tw * 0.25, 0.9, tw * 0.75 - 0.9]
        ox.set_table_width(t, w)
        ox.set_cell_margins(t, 0.8, left_mm=0)
        dash = self.P["caption"]["dash"]
        for term, defin in items:
            row = t.add_row()
            for c, txt in zip(row.cells, (term, dash, defin.rstrip("."))):
                c.text = ""
                c.paragraphs[0].style = self.st_plain
                c.paragraphs[0].paragraph_format.line_spacing = self.P["body"]["line_spacing"]
                c.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.LEFT
                self._runs(c.paragraphs[0], txt)
            row.cells[1].paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER
        self._after_table = True

    def annotation(self, text: str | list[str], title: str = "АННОТАЦИЯ"):
        """Аннотация (ЕСПД, ГОСТ 19.106 п. 2.1.3): отдельная пронумерованная страница, не нумеруется как раздел;
        стоит перед содержанием, поэтому в содержание не включается (п. 2.1.4)."""
        self.structural_heading(title, in_toc=False)
        for t in ([text] if isinstance(text, str) else text):
            self.paragraph(t)

    def change_registration_sheet(self, rows: int = 10, title: str = "ЛИСТ РЕГИСТРАЦИИ ИЗМЕНЕНИЙ"):
        """Лист регистрации изменений (ГОСТ 19.603/2.503; для 7.32 не требуется)."""
        self.structural_heading(title, in_toc=False)
        tw = self._tw()
        cols = [1.2, 1.6, 1.6, 1.6, 1.7, 1.8, 2.0, 2.4, 1.4, 1.4]
        scale = tw / sum(cols)
        cols = [c * scale for c in cols]
        t = self.doc.add_table(rows=2 + rows, cols=len(cols))
        ox.set_table_borders(t, "all")
        ox.set_table_width(t, cols)
        ox.set_cell_margins(t, 0.8)
        heads = ["Изм.", "Номера листов (страниц)", "", "", "", "Всего листов (страниц) в докум.",
                 "№ докум.", "Входящий № сопроводительного докум. и дата", "Подп.", "Дата"]
        sub = ["", "измененных", "замененных", "новых", "аннулированных", "", "", "", "", ""]
        for ci in range(len(cols)):
            for ri, txt in ((0, heads[ci]), (1, sub[ci])):
                c = t.cell(ri, ci)
                c.text = ""
                c.paragraphs[0].style = self.st_cell
                c.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER
                if txt:
                    c.paragraphs[0].add_run(txt).font.size = Pt(10)
        t.cell(0, 1).merge(t.cell(0, 4))
        for ci in (0, 5, 6, 7, 8, 9):
            t.cell(0, ci).merge(t.cell(1, ci))
        for r in t.rows:
            ox.set_row_height(r, 8)
        return t
