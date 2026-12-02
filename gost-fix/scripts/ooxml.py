#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Низкоуровневые помощники для python-docx / OOXML (поля, нумерация, границы, сноски, рамка)."""
from __future__ import annotations

import copy
import os
import re
import shutil
import subprocess
import tempfile
import zipfile
from typing import Iterable

from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.opc.constants import RELATIONSHIP_TYPE as RT
from docx.opc.packuri import PackURI
from docx.opc.part import Part
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.shared import Cm, Mm, Pt

import docx_compat  # noqa: E402,F401  (выравнивание «start»/«end» из pandoc, Google Docs)

ALIGN = {
    "left": WD_ALIGN_PARAGRAPH.LEFT, "center": WD_ALIGN_PARAGRAPH.CENTER,
    "right": WD_ALIGN_PARAGRAPH.RIGHT, "justify": WD_ALIGN_PARAGRAPH.JUSTIFY,
}

W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"


# ------------------------------------------------------------------ шрифты / стили -----
def set_rfonts(rpr, name: str) -> None:
    """Задать гарнитуру для всех скриптов (ascii, hAnsi, cs, eastAsia) и убрать theme-ссылки."""
    rfonts = rpr.find(qn("w:rFonts"))
    if rfonts is None:
        rfonts = OxmlElement("w:rFonts")
        rpr.insert(0, rfonts)
    for att in list(rfonts.attrib):
        del rfonts.attrib[att]
    for att in ("ascii", "hAnsi", "cs", "eastAsia"):
        rfonts.set(qn(f"w:{att}"), name)


def clear_children(el) -> None:
    for ch in list(el):
        el.remove(ch)


def style_set_font(style, name: str, size_pt: float | None, bold=None, italic=None,
                   color: str | None = "000000", caps=None) -> None:
    el = style.element
    rpr = el.get_or_add_rPr()
    clear_children(rpr)
    set_rfonts(rpr, name)
    if bold is True:
        rpr.append(OxmlElement("w:b")); rpr.append(OxmlElement("w:bCs"))
    elif bold is False:
        b = OxmlElement("w:b"); b.set(qn("w:val"), "0"); rpr.append(b)
        bcs = OxmlElement("w:bCs"); bcs.set(qn("w:val"), "0"); rpr.append(bcs)
    if italic is True:
        rpr.append(OxmlElement("w:i")); rpr.append(OxmlElement("w:iCs"))
    elif italic is False:
        i = OxmlElement("w:i"); i.set(qn("w:val"), "0"); rpr.append(i)
        ics = OxmlElement("w:iCs"); ics.set(qn("w:val"), "0"); rpr.append(ics)
    if caps:
        rpr.append(OxmlElement("w:caps"))
    if color:
        c = OxmlElement("w:color"); c.set(qn("w:val"), color); rpr.append(c)
    if size_pt:
        sz = OxmlElement("w:sz"); sz.set(qn("w:val"), str(int(round(size_pt * 2)))); rpr.append(sz)
        szcs = OxmlElement("w:szCs"); szcs.set(qn("w:val"), str(int(round(size_pt * 2)))); rpr.append(szcs)


def set_doc_defaults(document, font_name: str, size_pt: float, lang: str = "ru-RU") -> None:
    styles_el = document.styles.element
    dd = styles_el.find(qn("w:docDefaults"))
    if dd is None:
        dd = OxmlElement("w:docDefaults")
        styles_el.insert(0, dd)
    clear_children(dd)
    rpr_default = OxmlElement("w:rPrDefault")
    rpr = OxmlElement("w:rPr")
    set_rfonts(rpr, font_name)
    sz = OxmlElement("w:sz"); sz.set(qn("w:val"), str(int(size_pt * 2))); rpr.append(sz)
    szcs = OxmlElement("w:szCs"); szcs.set(qn("w:val"), str(int(size_pt * 2))); rpr.append(szcs)
    lg = OxmlElement("w:lang"); lg.set(qn("w:val"), lang); lg.set(qn("w:eastAsia"), lang); lg.set(qn("w:bidi"), "ar-SA")
    rpr.append(lg)
    rpr_default.append(rpr)
    dd.append(rpr_default)
    ppr_default = OxmlElement("w:pPrDefault")
    ppr = OxmlElement("w:pPr")
    sp = OxmlElement("w:spacing"); sp.set(qn("w:after"), "0"); sp.set(qn("w:line"), "240"); sp.set(qn("w:lineRule"), "auto")
    ppr.append(sp)
    ppr_default.append(ppr)
    dd.append(ppr_default)


def style_set_outline_level(style, level: int | None) -> None:
    ppr = style.element.get_or_add_pPr()
    for e in ppr.findall(qn("w:outlineLvl")):
        ppr.remove(e)
    if level is not None:
        ol = OxmlElement("w:outlineLvl"); ol.set(qn("w:val"), str(level))
        ppr.append(ol)


def paragraph_set_outline_level(paragraph, level: int) -> None:
    ppr = paragraph._p.get_or_add_pPr()
    for e in ppr.findall(qn("w:outlineLvl")):
        ppr.remove(e)
    ol = OxmlElement("w:outlineLvl"); ol.set(qn("w:val"), str(level))
    ppr.append(ol)


def apply_run_font(run, name: str | None = None, size_pt: float | None = None, bold=None,
                   italic=None, caps=None, color: str | None = None, underline=None) -> None:
    rpr = run._r.get_or_add_rPr()
    if name:
        set_rfonts(rpr, name)
    if size_pt:
        run.font.size = Pt(size_pt)
    if bold is not None:
        run.font.bold = bold
    if italic is not None:
        run.font.italic = italic
    if caps is not None:
        run.font.all_caps = caps
    if underline is not None:
        run.font.underline = underline
    if color:
        from docx.shared import RGBColor
        run.font.color.rgb = RGBColor.from_string(color)


# -------------------------------------------------------------------------- поля -------
def _fld_char(kind: str, dirty: bool = False):
    r = OxmlElement("w:r")
    fc = OxmlElement("w:fldChar")
    fc.set(qn("w:fldCharType"), kind)
    if dirty and kind == "begin":
        fc.set(qn("w:dirty"), "true")
    r.append(fc)
    return r


def _instr_run(instr: str):
    r = OxmlElement("w:r")
    it = OxmlElement("w:instrText")
    it.set(qn("xml:space"), "preserve")
    it.text = f" {instr} "
    r.append(it)
    return r


def add_field(paragraph, instr: str, cached: str = "", font_name: str | None = None,
              size_pt: float | None = None, bold=None, dirty: bool = False):
    """Простое составное поле (PAGE, SEQ, REF ...) с кэшированным результатом."""
    p = paragraph._p
    begin = _fld_char("begin", dirty)
    p.append(begin)
    p.append(_instr_run(instr))
    p.append(_fld_char("separate"))
    res = OxmlElement("w:r")
    rpr = OxmlElement("w:rPr")
    if font_name:
        set_rfonts(rpr, font_name)
    if bold:
        rpr.append(OxmlElement("w:b"))
    if size_pt:
        sz = OxmlElement("w:sz"); sz.set(qn("w:val"), str(int(size_pt * 2))); rpr.append(sz)
    if len(rpr):
        res.append(rpr)
    t = OxmlElement("w:t"); t.text = cached; t.set(qn("xml:space"), "preserve")
    res.append(t)
    p.append(res)
    p.append(_fld_char("end"))
    return res


def add_bookmark(paragraph, name: str, bm_id: int):
    p = paragraph._p
    start = OxmlElement("w:bookmarkStart"); start.set(qn("w:id"), str(bm_id)); start.set(qn("w:name"), name)
    end = OxmlElement("w:bookmarkEnd"); end.set(qn("w:id"), str(bm_id))
    # вставляем start после pPr, end в конец
    ppr = p.find(qn("w:pPr"))
    if ppr is not None:
        ppr.addnext(start)
    else:
        p.insert(0, start)
    p.append(end)


# --------------------------------------------------------------------- абзац ----------
def para_fmt(paragraph, *, align=None, line_spacing=None, first_line_cm=None, left_cm=None,
             right_cm=None, before_pt=None, after_pt=None, keep_next=None, keep_lines=None,
             page_break_before=None, widow=None, exact_line_pt=None) -> None:
    pf = paragraph.paragraph_format
    if align:
        paragraph.alignment = ALIGN[align]
    if line_spacing is not None:
        pf.line_spacing = line_spacing
    if exact_line_pt is not None:
        from docx.enum.text import WD_LINE_SPACING
        pf.line_spacing_rule = WD_LINE_SPACING.EXACTLY
        pf.line_spacing = Pt(exact_line_pt)
    if first_line_cm is not None:
        if first_line_cm >= 0:
            pf.first_line_indent = Cm(first_line_cm)
        else:
            pf.first_line_indent = Cm(first_line_cm)
    if left_cm is not None:
        pf.left_indent = Cm(left_cm)
    if right_cm is not None:
        pf.right_indent = Cm(right_cm)
    if before_pt is not None:
        pf.space_before = Pt(before_pt)
    if after_pt is not None:
        pf.space_after = Pt(after_pt)
    if keep_next is not None:
        pf.keep_with_next = keep_next
    if keep_lines is not None:
        pf.keep_together = keep_lines
    if page_break_before is not None:
        pf.page_break_before = page_break_before
    if widow is not None:
        pf.widow_control = widow


def add_tab_stop(paragraph, pos_cm: float, align: str = "right", leader: str | None = None) -> None:
    from docx.enum.text import WD_TAB_ALIGNMENT, WD_TAB_LEADER
    al = {"left": WD_TAB_ALIGNMENT.LEFT, "center": WD_TAB_ALIGNMENT.CENTER,
          "right": WD_TAB_ALIGNMENT.RIGHT}[align]
    ld = {None: WD_TAB_LEADER.SPACES, "dot": WD_TAB_LEADER.DOTS, "dots": WD_TAB_LEADER.DOTS}[leader]
    paragraph.paragraph_format.tab_stops.add_tab_stop(Cm(pos_cm), al, ld)


def paragraph_set_num(paragraph, num_id: int, ilvl: int) -> None:
    ppr = paragraph._p.get_or_add_pPr()
    for e in ppr.findall(qn("w:numPr")):
        ppr.remove(e)
    numpr = OxmlElement("w:numPr")
    il = OxmlElement("w:ilvl"); il.set(qn("w:val"), str(ilvl))
    ni = OxmlElement("w:numId"); ni.set(qn("w:val"), str(num_id))
    numpr.append(il); numpr.append(ni)
    # numPr должен идти после pStyle/keepNext/keepLines/pageBreakBefore/framePr/widowControl
    anchor = None
    for tag in ("w:widowControl", "w:pageBreakBefore", "w:keepLines", "w:keepNext", "w:pStyle"):
        anchor = ppr.find(qn(tag))
        if anchor is not None:
            break
    if anchor is not None:
        anchor.addnext(numpr)
    else:
        ppr.insert(0, numpr)


# ------------------------------------------------------------------- нумерация ---------
def _numbering_el(document):
    return document.part.numbering_part.numbering_definitions._numbering


def next_ids(document) -> tuple[int, int]:
    numbering = _numbering_el(document)
    abs_ids = [int(a.get(qn("w:abstractNumId"))) for a in numbering.findall(qn("w:abstractNum"))]
    num_ids = [int(n.get(qn("w:numId"))) for n in numbering.findall(qn("w:num"))]
    return (max(abs_ids, default=-1) + 1, max(num_ids, default=0) + 1)


def add_multilevel_numbering(document, levels: list[dict], name: str = "gost") -> int:
    """Создать многоуровневый список. levels: [{text:'%1', fmt:'decimal', style:'Heading 1',
    suff:'space', first_line_cm:1.25, left_cm:0, restart:True, start:1}]. Возвращает numId."""
    numbering = _numbering_el(document)
    abs_id, num_id = next_ids(document)
    abstract = OxmlElement("w:abstractNum")
    abstract.set(qn("w:abstractNumId"), str(abs_id))
    mlt = OxmlElement("w:multiLevelType"); mlt.set(qn("w:val"), "multilevel"); abstract.append(mlt)
    nm = OxmlElement("w:name"); nm.set(qn("w:val"), name); abstract.append(nm)
    for i, lv in enumerate(levels):
        lvl = OxmlElement("w:lvl"); lvl.set(qn("w:ilvl"), str(i))
        st = OxmlElement("w:start"); st.set(qn("w:val"), str(lv.get("start", 1))); lvl.append(st)
        nf = OxmlElement("w:numFmt"); nf.set(qn("w:val"), lv.get("fmt", "decimal")); lvl.append(nf)
        if lv.get("style_id"):
            ps = OxmlElement("w:pStyle"); ps.set(qn("w:val"), lv["style_id"]); lvl.append(ps)
        sf = OxmlElement("w:suff"); sf.set(qn("w:val"), lv.get("suff", "space")); lvl.append(sf)
        lt = OxmlElement("w:lvlText"); lt.set(qn("w:val"), lv["text"]); lvl.append(lt)
        jc = OxmlElement("w:lvlJc"); jc.set(qn("w:val"), "left"); lvl.append(jc)
        ppr = OxmlElement("w:pPr")
        ind = OxmlElement("w:ind")
        ind.set(qn("w:left"), str(int(round(lv.get("left_cm", 0) * 567))))
        fl = lv.get("first_line_cm", 1.25)
        if fl >= 0:
            ind.set(qn("w:firstLine"), str(int(round(fl * 567))))
        else:
            ind.set(qn("w:hanging"), str(int(round(-fl * 567))))
        ppr.append(ind)
        lvl.append(ppr)
        rpr = OxmlElement("w:rPr")
        if lv.get("bold") is not None:
            if lv["bold"]:
                rpr.append(OxmlElement("w:b"))
            else:
                b = OxmlElement("w:b"); b.set(qn("w:val"), "0"); rpr.append(b)
        if lv.get("font"):
            set_rfonts(rpr, lv["font"])
        if lv.get("size_pt"):
            sz = OxmlElement("w:sz"); sz.set(qn("w:val"), str(int(lv["size_pt"] * 2))); rpr.append(sz)
        if len(rpr):
            lvl.append(rpr)
        abstract.append(lvl)
    first_num = numbering.find(qn("w:num"))
    if first_num is not None:
        first_num.addprevious(abstract)
    else:
        numbering.append(abstract)
    num = OxmlElement("w:num"); num.set(qn("w:numId"), str(num_id))
    an = OxmlElement("w:abstractNumId"); an.set(qn("w:val"), str(abs_id)); num.append(an)
    numbering.append(num)
    return num_id


def style_link_numbering(style, num_id: int, ilvl: int) -> None:
    ppr = style.element.get_or_add_pPr()
    for e in ppr.findall(qn("w:numPr")):
        ppr.remove(e)
    numpr = OxmlElement("w:numPr")
    il = OxmlElement("w:ilvl"); il.set(qn("w:val"), str(ilvl))
    ni = OxmlElement("w:numId"); ni.set(qn("w:val"), str(num_id))
    numpr.append(il); numpr.append(ni)
    ppr.insert(0, numpr)


# ----------------------------------------------------------------------- таблицы -------
def set_table_borders(table, kind: str = "all", sz: int = 4, color: str = "000000") -> None:
    tbl = table._tbl
    tblPr = tbl.tblPr
    for e in tblPr.findall(qn("w:tblBorders")):
        tblPr.remove(e)
    borders = OxmlElement("w:tblBorders")
    names = ["top", "left", "bottom", "right", "insideH", "insideV"]
    for n in names:
        el = OxmlElement(f"w:{n}")
        on = kind == "all" or (kind == "outer" and n in ("top", "left", "bottom", "right")) \
            or (kind == "horizontal" and n in ("top", "bottom", "insideH"))
        el.set(qn("w:val"), "single" if on else "nil")
        if on:
            el.set(qn("w:sz"), str(sz)); el.set(qn("w:space"), "0"); el.set(qn("w:color"), color)
        borders.append(el)
    tblPr.append(borders)


def set_cell_border(cell, **kwargs) -> None:
    """set_cell_border(cell, bottom={'val':'double','sz':4}) - границы отдельной ячейки."""
    tcPr = cell._tc.get_or_add_tcPr()
    borders = tcPr.find(qn("w:tcBorders"))
    if borders is None:
        borders = OxmlElement("w:tcBorders")
        tcPr.append(borders)
    for edge, attrs in kwargs.items():
        el = borders.find(qn(f"w:{edge}"))
        if el is None:
            el = OxmlElement(f"w:{edge}")
            borders.append(el)
        for k, v in attrs.items():
            el.set(qn(f"w:{k}"), str(v))
        if "color" not in attrs and attrs.get("val") not in ("nil", "none"):
            el.set(qn("w:color"), "000000")
        if "space" not in attrs:
            el.set(qn("w:space"), "0")


def set_cell_margins(table, mm: float = 1.5, left_mm: float | None = None) -> None:
    tblPr = table._tbl.tblPr
    for e in tblPr.findall(qn("w:tblCellMar")):
        tblPr.remove(e)
    mar = OxmlElement("w:tblCellMar")
    tw = str(int(round(mm * 56.7)))
    for side in ("top", "left", "bottom", "right"):
        el = OxmlElement(f"w:{side}")
        v = tw
        if side in ("left", "right") and left_mm is not None:
            v = str(int(round(left_mm * 56.7)))
        el.set(qn("w:w"), v); el.set(qn("w:type"), "dxa")
        mar.append(el)
    tblPr.append(mar)


def set_table_width(table, widths_cm: list[float], fixed: bool = True) -> None:
    tbl = table._tbl
    tblPr = tbl.tblPr
    for e in tblPr.findall(qn("w:tblW")):
        tblPr.remove(e)
    total = sum(widths_cm)
    w = OxmlElement("w:tblW"); w.set(qn("w:w"), str(int(round(total * 567)))); w.set(qn("w:type"), "dxa")
    tblPr.append(w)
    if fixed:
        for e in tblPr.findall(qn("w:tblLayout")):
            tblPr.remove(e)
        lay = OxmlElement("w:tblLayout"); lay.set(qn("w:type"), "fixed"); tblPr.append(lay)
    grid = tbl.tblGrid
    for gc, wc in zip(grid.findall(qn("w:gridCol")), widths_cm):
        gc.set(qn("w:w"), str(int(round(wc * 567))))
    for row in table.rows:
        for cell, wc in zip(row.cells, widths_cm):
            cell.width = Cm(wc)


def set_table_indent(table, mm: float) -> None:
    """Отступ таблицы слева от границы поля (может быть отрицательным): w:tblInd."""
    tblPr = table._tbl.tblPr
    for e in tblPr.findall(qn("w:tblInd")):
        tblPr.remove(e)
    ind = OxmlElement("w:tblInd")
    ind.set(qn("w:w"), str(int(round(mm * 56.7))))
    ind.set(qn("w:type"), "dxa")
    # порядок в tblPr: ... tblW, jc, tblCellSpacing, tblInd, tblBorders ...
    anchor = tblPr.find(qn("w:tblBorders"))
    if anchor is None:
        anchor = tblPr.find(qn("w:tblLayout"))
    if anchor is None:
        anchor = tblPr.find(qn("w:tblCellMar"))
    if anchor is not None:
        anchor.addprevious(ind)
    else:
        tblPr.append(ind)


def set_repeat_header(row) -> None:
    trPr = row._tr.get_or_add_trPr()
    if trPr.find(qn("w:tblHeader")) is None:
        trPr.append(OxmlElement("w:tblHeader"))


def set_cant_split(row) -> None:
    trPr = row._tr.get_or_add_trPr()
    if trPr.find(qn("w:cantSplit")) is None:
        trPr.append(OxmlElement("w:cantSplit"))


def set_row_height(row, mm: float, exact: bool = False) -> None:
    trPr = row._tr.get_or_add_trPr()
    for e in trPr.findall(qn("w:trHeight")):
        trPr.remove(e)
    h = OxmlElement("w:trHeight")
    h.set(qn("w:val"), str(int(round(mm * 56.7))))
    h.set(qn("w:hRule"), "exact" if exact else "atLeast")
    trPr.append(h)


def set_cell_valign(cell, v: str = "center") -> None:
    tcPr = cell._tc.get_or_add_tcPr()
    for e in tcPr.findall(qn("w:vAlign")):
        tcPr.remove(e)
    va = OxmlElement("w:vAlign"); va.set(qn("w:val"), v); tcPr.append(va)


def set_cell_text_direction(cell, direction: str = "btLr") -> None:
    tcPr = cell._tc.get_or_add_tcPr()
    td = OxmlElement("w:textDirection"); td.set(qn("w:val"), direction); tcPr.append(td)


def merge_cells(table, r1: int, c1: int, r2: int, c2: int):
    a = table.cell(r1, c1); b = table.cell(r2, c2)
    return a.merge(b)


def table_alignment(table, align: str = "center") -> None:
    tblPr = table._tbl.tblPr
    for e in tblPr.findall(qn("w:jc")):
        tblPr.remove(e)
    jc = OxmlElement("w:jc"); jc.set(qn("w:val"), align); tblPr.append(jc)


# ------------------------------------------------------------------------ секции -------
def section_setup(section, page: dict) -> None:
    section.page_width = Mm(page["width_mm"]); section.page_height = Mm(page["height_mm"])
    section.left_margin = Mm(page["margin_left_mm"]); section.right_margin = Mm(page["margin_right_mm"])
    section.top_margin = Mm(page["margin_top_mm"]); section.bottom_margin = Mm(page["margin_bottom_mm"])
    section.header_distance = Mm(page.get("header_distance_mm", 12.5))
    section.footer_distance = Mm(page.get("footer_distance_mm", 12.5))
    section.gutter = Mm(0)


def section_title_pg(section, on: bool = True) -> None:
    sectPr = section._sectPr
    for e in sectPr.findall(qn("w:titlePg")):
        sectPr.remove(e)
    if on:
        sectPr.append(OxmlElement("w:titlePg"))


def section_page_start(section, start: int | None) -> None:
    sectPr = section._sectPr
    for e in sectPr.findall(qn("w:pgNumType")):
        sectPr.remove(e)
    if start is not None:
        pg = OxmlElement("w:pgNumType"); pg.set(qn("w:start"), str(start)); sectPr.append(pg)


# ------------------------------------------------------------------------ сноски -------
_FOOTNOTES_XML = (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
    '<w:footnotes xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" '
    'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
    '<w:footnote w:type="separator" w:id="-1"><w:p><w:pPr><w:spacing w:after="0" w:line="240" w:lineRule="auto"/></w:pPr>'
    '<w:r><w:separator/></w:r></w:p></w:footnote>'
    '<w:footnote w:type="continuationSeparator" w:id="0"><w:p><w:pPr><w:spacing w:after="0" w:line="240" w:lineRule="auto"/></w:pPr>'
    '<w:r><w:continuationSeparator/></w:r></w:p></w:footnote>'
    '</w:footnotes>'
)


class FootnoteManager:
    """Добавляет настоящие сноски Word (внизу страницы, знак сноски надстрочный)."""

    def __init__(self, document, font_name: str, size_pt: float, first_line_cm: float = 1.25,
                 marker_paren: bool = False, restart_each_page: bool = False):
        self.doc = document
        self.font = font_name
        self.size = size_pt
        self.first_line_cm = first_line_cm
        self.marker_paren = marker_paren   # ЕСКД/ЕСПД: "2)"
        self.restart_each_page = restart_each_page  # Р 2.105 п. 6.13.5: своя нумерация сносок на каждой странице
        self._root = None
        self._part = None
        self._next_id = 1
        self._ensure_part()
        self._ensure_styles()
        if restart_each_page:
            self._set_restart_each_page()

    def _set_restart_each_page(self):
        """numRestart=eachPage в настройках документа и во всех разделах."""
        containers = [self.doc.settings.element.find(qn("w:footnotePr"))]
        for sec in self.doc.sections:
            fp = sec._sectPr.find(qn("w:footnotePr"))
            if fp is None:
                fp = OxmlElement("w:footnotePr")
                sec._sectPr.append(fp)   # порядок восстановит normalize_document
            containers.append(fp)
        for fp in containers:
            if fp is None:
                continue
            for old in fp.findall(qn("w:numRestart")):
                fp.remove(old)
            nr = OxmlElement("w:numRestart"); nr.set(qn("w:val"), "eachPage")
            refs = fp.findall(qn("w:footnote"))
            if refs:
                refs[0].addprevious(nr)
            else:
                fp.append(nr)

    def _ensure_part(self):
        pkg = self.doc.part.package
        for rel in self.doc.part.rels.values():
            if rel.reltype == RT.FOOTNOTES:
                self._part = rel.target_part
                self._root = parse_xml(self._part.blob)
                ids = [int(f.get(qn("w:id"))) for f in self._root.findall(qn("w:footnote"))]
                self._next_id = max(ids + [0]) + 1
                return
        self._root = parse_xml(_FOOTNOTES_XML.encode("utf-8"))
        self._part = Part(PackURI("/word/footnotes.xml"),
                          "application/vnd.openxmlformats-officedocument.wordprocessingml.footnotes+xml",
                          b"", pkg)
        self.doc.part.relate_to(self._part, RT.FOOTNOTES)
        # settings: footnotePr со ссылками на разделители
        settings = self.doc.settings.element
        if settings.find(qn("w:footnotePr")) is None:
            fp = parse_xml(
                f'<w:footnotePr {nsdecls("w")}><w:footnote w:id="-1"/><w:footnote w:id="0"/></w:footnotePr>')
            # порядок схемы: ... updateFields, hdrShapeDefaults, footnotePr, endnotePr, compat ...
            settings_insert(settings, fp, _SETTINGS_AFTER_UPDATE[2:])

    def _ensure_styles(self):
        styles = self.doc.styles
        names = [s.name for s in styles]
        from docx.enum.style import WD_STYLE_TYPE
        if "Footnote Text" not in names:
            st = styles.add_style("Footnote Text", WD_STYLE_TYPE.PARAGRAPH)
            st.base_style = styles["Normal"]
            style_set_font(st, self.font, self.size)
            st.paragraph_format.line_spacing = 1.0
            st.paragraph_format.first_line_indent = Cm(self.first_line_cm)
            st.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        if "Footnote Reference" not in names:
            st = styles.add_style("Footnote Reference", WD_STYLE_TYPE.CHARACTER)
            st.element.get_or_add_rPr().append(parse_xml(f'<w:vertAlign {nsdecls("w")} w:val="superscript"/>'))

    def add(self, paragraph, text: str) -> int:
        fid = self._next_id
        self._next_id += 1
        # ссылка в тексте
        r = OxmlElement("w:r")
        rpr = OxmlElement("w:rPr")
        rs = OxmlElement("w:rStyle"); rs.set(qn("w:val"), "FootnoteReference"); rpr.append(rs)
        va = OxmlElement("w:vertAlign"); va.set(qn("w:val"), "superscript"); rpr.append(va)
        r.append(rpr)
        ref = OxmlElement("w:footnoteReference"); ref.set(qn("w:id"), str(fid)); r.append(ref)
        paragraph._p.append(r)
        if self.marker_paren:
            t = OxmlElement("w:r")
            rp = OxmlElement("w:rPr"); va2 = OxmlElement("w:vertAlign"); va2.set(qn("w:val"), "superscript"); rp.append(va2)
            t.append(rp)
            tt = OxmlElement("w:t"); tt.text = ")"; t.append(tt)
            paragraph._p.append(t)
        # тело сноски
        fn = OxmlElement("w:footnote"); fn.set(qn("w:id"), str(fid))
        p = OxmlElement("w:p")
        ppr = OxmlElement("w:pPr")
        ps = OxmlElement("w:pStyle"); ps.set(qn("w:val"), "FootnoteText"); ppr.append(ps)
        p.append(ppr)
        r1 = OxmlElement("w:r")
        rp1 = OxmlElement("w:rPr")
        rs1 = OxmlElement("w:rStyle"); rs1.set(qn("w:val"), "FootnoteReference"); rp1.append(rs1)
        va1 = OxmlElement("w:vertAlign"); va1.set(qn("w:val"), "superscript"); rp1.append(va1)
        r1.append(rp1)
        r1.append(OxmlElement("w:footnoteRef"))
        p.append(r1)
        if self.marker_paren:
            rb = OxmlElement("w:r")
            rpb = OxmlElement("w:rPr"); vab = OxmlElement("w:vertAlign"); vab.set(qn("w:val"), "superscript"); rpb.append(vab)
            rb.append(rpb); tb = OxmlElement("w:t"); tb.text = ")"; rb.append(tb)
            p.append(rb)
        r2 = OxmlElement("w:r")
        t2 = OxmlElement("w:t"); t2.set(qn("xml:space"), "preserve"); t2.text = " " + text
        r2.append(t2)
        p.append(r2)
        fn.append(p)
        self._root.append(fn)
        return fid

    def flush(self):
        from lxml import etree
        self._part._blob = etree.tostring(self._root, xml_declaration=True, encoding="UTF-8", standalone=True)


# ----------------------------------------------------------------- рамка ЕСКД -----------
def add_page_frame(header, left_mm: float, top_mm: float, width_mm: float, height_mm: float,
                   frame_id: int = 100, line_pt: float = 1.0) -> None:
    """Прямоугольная рамка (DrawingML), привязанная к странице. Вставляется в колонтитул.
    Левое поле 20 мм, остальные 5 мм - параметры профиля 2.105 (frame)."""
    emu = lambda mm: int(round(mm * 36000))
    w = emu(width_mm); h = emu(height_mm)
    xml = f'''
<w:r {nsdecls("w")} xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
 xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
 xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape">
 <w:drawing>
  <wp:anchor distT="0" distB="0" distL="0" distR="0" simplePos="0" relativeHeight="251659264"
    behindDoc="1" locked="0" layoutInCell="1" allowOverlap="1">
   <wp:simplePos x="0" y="0"/>
   <wp:positionH relativeFrom="page"><wp:posOffset>{emu(left_mm)}</wp:posOffset></wp:positionH>
   <wp:positionV relativeFrom="page"><wp:posOffset>{emu(top_mm)}</wp:posOffset></wp:positionV>
   <wp:extent cx="{w}" cy="{h}"/>
   <wp:effectExtent l="0" t="0" r="0" b="0"/>
   <wp:wrapNone/>
   <wp:docPr id="{frame_id}" name="Рамка ГОСТ"/>
   <wp:cNvGraphicFramePr/>
   <a:graphic>
    <a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape">
     <wps:wsp>
      <wps:cNvSpPr/>
      <wps:spPr>
       <a:xfrm><a:off x="0" y="0"/><a:ext cx="{w}" cy="{h}"/></a:xfrm>
       <a:prstGeom prst="rect"><a:avLst/></a:prstGeom>
       <a:noFill/>
       <a:ln w="{int(line_pt * 12700)}"><a:solidFill><a:srgbClr val="000000"/></a:solidFill></a:ln>
      </wps:spPr>
      <wps:bodyPr/>
     </wps:wsp>
    </a:graphicData>
   </a:graphic>
  </wp:anchor>
 </w:drawing>
</w:r>'''
    for dp in header._element.iter("{http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing}docPr"):
        if dp.get("name") == "Рамка ГОСТ":
            return   # рамка уже есть (повторная обработка документа) - не дублируем
    # id объекта рисования должен быть уникален во всём документе (основной текст и все колонтитулы)
    used = set()
    try:
        for part in header.part.package.iter_parts():
            el = getattr(part, "_element", None)
            if el is not None:
                used |= {int(x) for x in el.xpath(".//wp:docPr/@id") if str(x).isdigit()}
    except Exception:
        pass
    new_id = frame_id
    while new_id in used:
        new_id += 1
    xml = xml.replace(f'<wp:docPr id="{frame_id}"', f'<wp:docPr id="{new_id}"', 1)
    p = header.paragraphs[0] if header.paragraphs else header.add_paragraph()
    p._p.append(parse_xml(xml))


# ------------------------------------------------------------------- формулы (OMML) -----
LAST_OMML_ERROR: str | None = None


def latex_to_omml(latex: str):
    """LaTeX -> элемент m:oMath. Сначала pandoc (если установлен), иначе встроенный преобразователь
    (latex_omml.py). Возвращает lxml-элемент или None; причина отказа - в LAST_OMML_ERROR.
    GOST_OMML=builtin - не использовать pandoc."""
    global LAST_OMML_ERROR
    LAST_OMML_ERROR = None
    if os.environ.get("GOST_OMML", "").lower() != "builtin":
        el = _latex_to_omml_pandoc(latex)
        if el is not None:
            return el
    try:
        from latex_omml import latex_to_omml as _builtin
        return _builtin(latex)
    except ValueError as e:
        LAST_OMML_ERROR = str(e)
    except Exception as e:  # pragma: no cover
        LAST_OMML_ERROR = f"{type(e).__name__}: {e}"
    return None


def _latex_to_omml_pandoc(latex: str):
    """LaTeX -> m:oMath через pandoc или None."""
    if not shutil.which("pandoc"):
        return None
    tmp = tempfile.mkdtemp(prefix="omml_")
    try:
        src = os.path.join(tmp, "f.md")
        out = os.path.join(tmp, "f.docx")
        with open(src, "w", encoding="utf-8") as f:
            f.write(f"${latex}$\n")
        r = subprocess.run(["pandoc", src, "-f", "markdown+tex_math_dollars", "-o", out],
                           capture_output=True, timeout=60)
        if r.returncode != 0:
            return None
        with zipfile.ZipFile(out) as z:
            xml = z.read("word/document.xml")
        from lxml import etree
        root = etree.fromstring(xml)
        ns = {"m": "http://schemas.openxmlformats.org/officeDocument/2006/math"}
        el = root.find(".//m:oMath", ns)
        return copy.deepcopy(el) if el is not None else None
    except Exception:
        return None
    finally:
        shutil.rmtree(tmp, ignore_errors=True)


def insert_omml(paragraph, omath) -> None:
    paragraph._p.append(omath)


# --------------------------------------------------------------------- прочее ----------
# элементы settings.xml, которые по схеме идут ПОСЛЕ updateFields (CT_Settings - строгая последовательность)
_SETTINGS_AFTER_UPDATE = ("hdrShapeDefaults", "footnotePr", "endnotePr", "compat", "docVars", "rsids", "mathPr",
                          "attachedSchema", "themeFontLang", "clrSchemeMapping", "doNotIncludeSubdocsInStats",
                          "doNotAutoCompressPictures", "forceUpgrade", "captions", "readModeInkLockDown",
                          "smartTagType", "schemaLibrary", "shapeDefaults", "doNotEmbedSmartTags", "decimalSymbol",
                          "listSeparator")


def settings_insert(settings, el, after_names: tuple[str, ...]) -> None:
    """Вставить элемент в settings перед первым из элементов after_names (порядок схемы OOXML)."""
    names = set(after_names)
    for ch in settings:
        if isinstance(ch.tag, str) and ch.tag.startswith(f"{{{W_NS}}}") and ch.tag.split("}")[1] in names:
            ch.addprevious(el)
            return
    settings.append(el)


def set_update_fields_on_open(document, on: bool = True) -> None:
    settings = document.settings.element
    for e in settings.findall(qn("w:updateFields")):
        settings.remove(e)
    if on:
        uf = OxmlElement("w:updateFields"); uf.set(qn("w:val"), "true")
        settings_insert(settings, uf, _SETTINGS_AFTER_UPDATE)


def set_even_and_odd_off(document) -> None:
    settings = document.settings.element
    for e in settings.findall(qn("w:evenAndOddHeaders")):
        settings.remove(e)


def page_break_paragraph(document):
    p = document.add_paragraph()
    r = p.add_run()
    br = OxmlElement("w:br"); br.set(qn("w:type"), "page")
    r._r.append(br)
    return p


def non_breaking(text: str, initials: str | None = None) -> str:
    """Неразрывные пробелы: между инициалами и фамилией, после «№», «с.», «г.», перед единицами.
    initials: None - сохранить написание «И.О.»/«И. О.»; "tight" - «И.О.» (ГОСТ Р 7.0.97: между инициалами
    пробела нет); "spaced" - «И. О.»."""
    nb = "\u00a0"
    def fix(m):
        a, sp1, b, sp2 = m.group(1), m.group(2), m.group(3), m.group(4)
        if initials == "tight":
            sp1 = ""
        elif initials == "spaced":
            sp1 = " "
        sp1 = nb if sp1 else ""
        sp2 = nb if sp2 else ""
        return f"{a}.{sp1}{b}.{sp2}"
    text = re.sub(r"(?<![А-ЯЁA-Za-zа-яё])([А-ЯЁA-Z])\.([ \u00a0]?)([А-ЯЁA-Z])\.([ \u00a0]?)(?=[А-ЯЁA-Z][а-яёa-z])",
                  fix, text)
    text = re.sub(r"(?<![А-ЯЁA-Za-zа-яё])([А-ЯЁA-Z])\. (?=[А-ЯЁA-Z][а-яёa-z])",
                  lambda m: f"{m.group(1)}.{nb}", text)
    text = re.sub(r"(№|с\.|С\.|г\.|гг\.|рис\.|табл\.|п\.|пп\.)[ ]+(?=\d)", lambda m: f"{m.group(1)}{nb}", text)
    text = re.sub(r"(\d) +(%|°C|°|кг|мм|см|км|Гц|кГц|МГц|кВт|Вт|шт\.|руб\.|тыс\.|млн|млрд)(?![а-яёА-ЯЁ])",
                  lambda m: f"{m.group(1)}{nb}{m.group(2)}", text)
    return text


# ------------------------------------------------- нормализация порядка дочерних элементов --
_ORDER = {
    "pPr": "pStyle keepNext keepLines pageBreakBefore framePr widowControl numPr suppressLineNumbers pBdr shd tabs "
           "suppressAutoHyphens kinsoku wordWrap overflowPunct topLinePunct autoSpaceDE autoSpaceDN bidi "
           "adjustRightInd snapToGrid spacing ind contextualSpacing mirrorIndents suppressOverlap jc textDirection "
           "textAlignment textboxTightWrap outlineLvl divId cnfStyle rPr sectPr pPrChange".split(),
    "rPr": "rStyle rFonts b bCs i iCs caps smallCaps strike dstrike outline shadow emboss imprint noProof snapToGrid "
           "vanish webHidden color spacing w kern position sz szCs highlight u effect bdr shd fitText vertAlign rtl "
           "cs em lang eastAsianLayout specVanish oMath".split(),
    "tblPr": "tblStyle tblpPr tblOverlap bidiVisual tblStyleRowBandSize tblStyleColBandSize tblW jc tblCellSpacing "
             "tblInd tblBorders shd tblLayout tblCellMar tblLook tblCaption tblDescription".split(),
    "tcPr": "cnfStyle tcW gridSpan hMerge vMerge tcBorders shd noWrap tcMar textDirection tcFitText vAlign hideMark".split(),
    "trPr": "cnfStyle divId gridBefore gridAfter wBefore wAfter cantSplit trHeight tblHeader tblCellSpacing jc hidden "
            "ins del trPrChange".split(),
    "tcBorders": "top start left bottom end right insideH insideV tl2br tr2bl".split(),
    "tblBorders": "top start left bottom end right insideH insideV".split(),
    "footnotePr": "pos numFmt numStart numRestart footnote".split(),
    "sectPr": "headerReference footerReference footnotePr endnotePr type pgSz pgMar paperSrc pgBorders lnNumType "
              "pgNumType cols formProt vAlign noEndnote titlePg textDirection bidi rtlGutter docGrid printerSettings".split(),
    "lvl": "start numFmt lvlRestart pStyle isLgl suff lvlText lvlPicBulletId legacy lvlJc pPr rPr".split(),
}
_W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"


def normalize_order(root) -> int:
    """Привести порядок дочерних элементов pPr/rPr/tblPr/tcPr/sectPr/lvl к порядку схемы OOXML
    (Word бывает строг к порядку). Возвращает число переставленных контейнеров."""
    fixed = 0
    for name, order in _ORDER.items():
        idx = {t: i for i, t in enumerate(order)}
        for el in root.iter(f"{{{_W_NS}}}{name}"):
            kids = list(el)
            if len(kids) < 2:
                continue
            keyed = [(idx.get(k.tag.split("}")[1], 999) if isinstance(k.tag, str) else 999, n, k)
                     for n, k in enumerate(kids)]
            srt = sorted(keyed, key=lambda t: (t[0], t[1]))
            if [k for _, _, k in srt] != kids:
                for k in kids:
                    el.remove(k)
                for _, _, k in srt:
                    el.append(k)
                fixed += 1
    return fixed


def normalize_document(document) -> int:
    """normalize_order для всех XML-частей документа (тело, колонтитулы, стили, нумерация, сноски)."""
    total = 0
    seen = set()
    try:
        parts = list(document.part.package.iter_parts())
    except Exception:
        parts = [document.part]
    for part in parts:
        el = getattr(part, "_element", None)
        if el is None or id(el) in seen:
            continue
        seen.add(id(el))
        try:
            total += normalize_order(el)
        except Exception:
            pass
    return total
