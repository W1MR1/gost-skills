#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Приведение существующего .docx к профилю ГОСТ (результат - НОВЫЙ файл, оригинал не меняется).

    python gost_fixer.py in.docx out.docx --standard 7.32 [--set margin_left_mm=25] [--keep-empty]
                         [--no-renumber] [--report fixlog.md]

Что делает: страница и поля; стили (Обычный, Заголовок 1-3, подписи, перечни, примечания, источники);
сброс «ручного» форматирования (гарнитура, размер, цвет, подчёркивание, интервалы, отступы);
заголовки (стиль, автонумерация, точка в конце, прописные, новая страница); подписи рисунков и таблиц
(тире, точка, выравнивание); перечни (маркер, знаки в конце); границы, шрифт и ширина таблиц;
номера страниц; пробелы, дефисы-вместо-тире, кавычки; пустые абзацы.
Чего НЕ делает (только сообщает): содержание вручную, смысловые ошибки в источниках, ссылки на рисунки/таблицы.
После исправления файл проверяется валидатором, итоги «до/после» выводятся в отчёт.
"""
from __future__ import annotations

import argparse
import copy
import os
import re
import sys
from collections import Counter
from dataclasses import dataclass, field

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

from docx import Document  # noqa: E402
from docx.oxml import OxmlElement  # noqa: E402
from docx.oxml.ns import qn  # noqa: E402
from docx.shared import Cm, Mm, Pt  # noqa: E402

import docx_inspect as di  # noqa: E402
import ooxml as ox  # noqa: E402
from gost_builder import GostDocument  # noqa: E402
from gost_profiles import MIN_ONLY  # noqa: E402
from gost_validator import validate, parse_overrides  # noqa: E402

KEEP_RPR = {"b", "bCs", "i", "iCs", "vertAlign", "rStyle", "lang", "noProof", "webHidden", "position"}
DROP_PPR = {"spacing", "ind", "jc", "contextualSpacing", "pBdr", "shd", "textAlignment", "snapToGrid",
            "mirrorIndents", "adjustRightInd", "autoSpaceDE", "autoSpaceDN", "kinsoku", "wordWrap", "overflowPunct"}


@dataclass
class FixResult:
    out_path: str
    log: Counter = field(default_factory=Counter)
    notes: list[str] = field(default_factory=list)
    before: dict = field(default_factory=dict)
    after: dict = field(default_factory=dict)
    remaining_report: object = None
    deviations: list[str] = field(default_factory=list)

    def to_markdown(self) -> str:
        lines = ["# Журнал исправлений", ""]
        if self.deviations:
            lines += ["## Заявленные отклонения от ГОСТ (по требованиям пользователя)"]
            lines += [f"- {d}" for d in self.deviations] + [""]
        lines += ["## Что изменено"]
        if not self.log:
            lines.append("- изменений не потребовалось")
        for k, v in sorted(self.log.items(), key=lambda kv: -kv[1]):
            lines.append(f"- {k}: {v}")
        if self.notes:
            lines += ["", "## Требует внимания"] + [f"- {n}" for n in self.notes]
        lines += ["", "## Результат проверки",
                  f"- до исправления: ошибок {self.before.get('error', '?')}, предупреждений {self.before.get('warning', '?')}",
                  f"- после исправления: ошибок {self.after.get('error', '?')}, предупреждений {self.after.get('warning', '?')}"]
        if self.remaining_report is not None:
            left = [i for i in self.remaining_report.issues if i.severity in ("error", "warning")]
            if left:
                lines += ["", "## Остаётся исправить вручную"]
                seen = set()
                for i in left:
                    if i.code in seen:
                        continue
                    seen.add(i.code)
                    n = sum(1 for x in left if x.code == i.code)
                    lines.append(f"- {i.code} ({n}): {i.message}")
        return "\n".join(lines)


# ------------------------------------------------------------------------ утилиты --
def _drop_mark_rpr(p):
    """Свойства знака абзаца (pPr/rPr) задают вид автономера: убираем, чтобы номер заголовка не отличался от текста."""
    ppr = p._p.pPr
    if ppr is not None:
        for e in ppr.findall(qn("w:rPr")):
            ppr.remove(e)


def _clean_ppr(p, drop=DROP_PPR):
    ppr = p._p.pPr
    if ppr is None:
        return
    for ch in list(ppr):
        name = ch.tag.split("}")[1]
        if name in drop:
            ppr.remove(ch)


def _clean_runs(p, keep=KEEP_RPR):
    for r in p._p.iter(qn("w:r")):
        rpr = r.find(qn("w:rPr"))
        if rpr is None:
            continue
        for ch in list(rpr):
            name = ch.tag.split("}")[1]
            # явное «не полужирный / не курсив» у части заголовка (статус приложения и т. п.) - смысловое, оставляем
            if name in ("b", "bCs", "i", "iCs") and ch.get(qn("w:val")) in ("0", "false"):
                continue
            if name not in keep:
                rpr.remove(ch)
        if len(rpr) == 0:
            r.remove(rpr)


def _xml(el) -> str:
    from lxml import etree
    return etree.tostring(el, encoding="unicode")


def _runs_with_text(p):
    return [r for r in p.runs if r.text]


def _drop_whole_off(p, tags=("b", "bCs")):
    """Явное «не полужирный» на ВСЁМ тексте заголовка - не смысловое (остаток ручного форматирования), его
    снимаем, чтобы действовал стиль заголовка. Если «не полужирный» только у части (статус приложения) - оставляем."""
    runs = [r for r in p._p.iter(qn("w:r")) if "".join(t.text or "" for t in r.iter(qn("w:t"))).strip()]

    def off(r):
        rpr = r.find(qn("w:rPr"))
        return rpr is not None and any(e.get(qn("w:val")) in ("0", "false") for e in rpr.findall(qn(f"w:{tags[0]}")))
    if runs and all(off(r) for r in runs):
        for r in runs:
            rpr = r.find(qn("w:rPr"))
            for t in tags:
                for e in rpr.findall(qn(f"w:{t}")):
                    rpr.remove(e)


def _set_para_text(p, text: str):
    """Заменить текст абзаца, сохранив форматирование первого run."""
    runs = p.runs
    if not runs:
        p.add_run(text)
        return
    first = runs[0]
    for t in list(first._r.findall(qn("w:t"))):
        first._r.remove(t)
    for br in list(first._r.findall(qn("w:br"))) + list(first._r.findall(qn("w:tab"))):
        first._r.remove(br)
    first.text = text
    for r in runs[1:]:
        if r._r.find(qn("w:fldChar")) is not None or r._r.find(qn("w:instrText")) is not None:
            continue
        r._r.getparent().remove(r._r)


def _para_has_special(p) -> bool:
    el = p._p
    return bool(el.findall(".//" + qn("w:fldChar")) or el.findall(".//" + qn("w:fldSimple"))
                or el.findall(".//" + qn("w:hyperlink")) or el.findall(".//" + qn("w:footnoteReference"))
                or di.paragraph_has_math(p) or di.has_drawing(p))


def _map_runs_text(p, fn) -> bool:
    """Применить fn(str)->str к тексту каждого run, не трогая поля. Возвращает True, если что-то изменилось."""
    changed = False
    for r in p.runs:
        for t in r._r.findall(qn("w:t")):
            new = fn(t.text or "")
            if new != (t.text or ""):
                t.text = new
                t.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
                changed = True
    return changed


QUOTES_OPEN = re.compile(r'(^|[\s(\[—–-])"(?=\S)')


def _fix_quotes(s: str) -> str:
    s = QUOTES_OPEN.sub(lambda m: m.group(1) + "«", s)
    return s.replace('"', "»")


class Fixer:
    def __init__(self, path_in: str, standard: str, overrides: dict | None, keep_empty: bool = False,
                 renumber: bool = True, update_fields: bool = True, keep_named: bool = False):
        self.path_in = path_in
        self.std_name = standard
        self.overrides = dict(overrides or {})
        self.keep_empty = keep_empty
        self.renumber = renumber
        self.update_fields = update_fields
        self.keep_named = keep_named
        self.doc = Document(path_in)
        if standard == "2.105" and "frame" not in self.overrides and "frame.enabled" not in self.overrides \
                and self._has_eskd_frame():
            self.overrides["frame"] = True   # рамка и основная надпись уже есть - поля внутри рамки, номер в штампе
        self._orig_margins = [(s.left_margin, s.right_margin, s.top_margin, s.bottom_margin, s.page_width, s.page_height)
                              for s in self.doc.sections]
        self.res = FixResult(out_path="")
        self.infos = di.classify_document(self.doc)
        self.G: GostDocument | None = None

    @staticmethod
    def _section_has_frame(s) -> bool:
        """Рамка ЕСКД с основной надписью в колонтитулах раздела: графы «Изм.», «№ докум.», «Подп.»."""
        for hf in (s.header, s.footer, s.first_page_header, s.first_page_footer):
            try:
                if hf.is_linked_to_previous:
                    continue
                xml = _xml(hf._element)
            except Exception:
                continue
            if "Изм" in xml and "докум" in xml:
                return True
        return False

    def _has_eskd_frame(self) -> bool:
        return any(self._section_has_frame(s) for s in self.doc.sections)

    def n(self, what: str, k: int = 1):
        self.res.log[what] += k

    # --------------------------------------------------------------------- шаги --
    def run(self, out_path: str) -> FixResult:
        before = validate(self.path_in, self.std_name, self.overrides)
        self.res.before = before.counts()
        self.res.deviations = before.declared_deviations
        self._snapshot_title_page()
        self.setup_styles_and_page()
        self._cancel_inherited_heading_numbering()
        self.fix_sections()
        self.move_captions()
        self.fix_appendix_letters()
        self._drop_font_char_styles()
        self.fix_paragraphs()
        self.notes_into_tables()
        self.fix_tables()
        self.fix_empty()
        self.fix_title_page()
        if self.renumber:
            self.renumber_captions()
        toc_entries = self.rebuild_toc()
        ox.normalize_document(self.doc)
        self.doc.save(out_path)
        filled = False
        if toc_entries:
            filled = self._fill_toc_pages(out_path, toc_entries)
        if self.update_fields and di.has_toc_field(self.doc) and not filled:
            ox.set_update_fields_on_open(self.doc, True)
            ox.normalize_document(self.doc)
            self.doc.save(out_path)
            self.res.notes.append("Содержание — поле Word: при открытии файла согласитесь на обновление полей "
                                  "(или Ctrl+A, F9), чтобы номера страниц стали точными.")
        elif filled:
            from render_check import LAST_RENDERER, renderer_label
            tail = ("" if LAST_RENDERER == "word" else
                    " В Word после открытия обновите поля (Ctrl+A, F9): метрики шрифтов могут немного отличаться.")
            self.res.notes.append(f"Содержание пересобрано по заголовкам, номера страниц взяты из рендера "
                                  f"{renderer_label()}." + tail)
        self.res.out_path = out_path
        after = validate(out_path, self.std_name, self.overrides)
        self.res.after = after.counts()
        self.res.remaining_report = after
        for i in after.issues:
            if i.code == "TOC_STATIC":
                self.res.notes.append("Содержание набрано вручную (не поле Word) — пересоберите его: Ссылки → Оглавление.")
        return self.res

    def setup_styles_and_page(self):
        # колонтитулы: убрать старые номера страниц, чтобы не дублировать. Номер бывает и внутри элемента
        # управления содержимым (w:sdt «Номера страниц» из коллекции Word, pandoc) - там абзац не виден в hf.paragraphs
        for s in self.doc.sections:
            for hf in (s.header, s.footer, s.first_page_header, s.first_page_footer):
                try:
                    if hf.is_linked_to_previous:
                        continue
                    root = hf._element

                    def in_table(el):    # основная надпись ЕСКД (таблица в колонтитуле) - не трогаем
                        return any(a.tag == qn("w:tbl") for a in el.iterancestors())
                    for sdt in list(root.iter(qn("w:sdt"))):
                        if " PAGE" in _xml(sdt) and sdt.getparent() is not None and not in_table(sdt):
                            parent = sdt.getparent()
                            parent.remove(sdt)
                            if parent is root and not root.findall(qn("w:p")) and not root.findall(qn("w:tbl")):
                                root.append(OxmlElement("w:p"))   # колонтитул не может быть совсем пустым
                            self.n("удалены старые номера страниц в колонтитулах")
                    for p_el in list(root.iter(qn("w:p"))):
                        if "PAGE" in _xml(p_el) and not in_table(p_el):
                            for ch in list(p_el):
                                if ch.tag != qn("w:pPr"):
                                    p_el.remove(ch)
                            self.n("удалены старые номера страниц в колонтитулах")
                except Exception:
                    pass
        old_ids = set()
        for i in (1, 2, 3):
            try:
                ppr = self.doc.styles[f"Heading {i}"].element.pPr
            except KeyError:
                continue
            ni = ppr.find(qn("w:numPr") + "/" + qn("w:numId")) if ppr is not None else None
            if ni is not None and ni.get(qn("w:val")) not in (None, "0"):
                old_ids.add(ni.get(qn("w:val")))
        # документ с рамкой ЕСКД: колонтитулы каждого раздела (титул без рамки, текст с рамкой и штампом) сохраняем
        # как есть - генератор при настройке добавил бы свою рамку в первый раздел
        frame_snap = None
        if self._has_eskd_frame():
            frame_snap = [(sec._sectPr,
                           [copy.deepcopy(r) for r in sec._sectPr.xpath("w:headerReference|w:footerReference")],
                           sec._sectPr.find(qn("w:titlePg")) is not None) for sec in self.doc.sections]
        self.G = GostDocument(self.std_name, self.overrides, document=self.doc)
        if frame_snap:
            for sp, refs, title_pg in frame_snap:
                for r in sp.xpath("w:headerReference|w:footerReference"):
                    sp.remove(r)
                for k, r in enumerate(refs):
                    sp.insert(k, r)
                tp = sp.find(qn("w:titlePg"))
                if title_pg and tp is None:
                    sp.append(OxmlElement("w:titlePg"))
                elif not title_pg and tp is not None:
                    sp.remove(tp)
            self.keep_section_headers = True
            self.n("рамка и основная надпись сохранены в своих разделах")
        if old_ids:   # пункты без заголовка («2.1.1 Текст») были в той же многоуровневой нумерации, что и заголовки
            moved = 0
            for el in self.doc.element.body.iter(qn("w:numId")):
                if el.get(qn("w:val")) in old_ids and el.getparent().getparent().tag == qn("w:pPr"):
                    el.set(qn("w:val"), str(self.G.num_head))
                    moved += 1
            if moved:
                self.n("нумерация пунктов без заголовка привязана к нумерации разделов", moved)
        self.P = self.G.P
        self.n("настроены стили документа по профилю")

    # ---------------------------------------------------------- титульный лист -------
    def _snapshot_title_page(self):
        """До смены стилей запоминаем фактическую вёрстку титула: стиль Normal станет 1,5 интервала / 14 пт,
        а форму титульного листа это ломать не должно."""
        self._title_snap = {}
        dd = di._docdefaults(self.doc)
        dsp = dd.find(".//" + qn("w:pPrDefault") + "/" + qn("w:pPr") + "/" + qn("w:spacing")) if dd is not None else None
        dflt = {"before": int(dsp.get(qn("w:before")) or 0) / 20 if dsp is not None else 0.0,
                "after": int(dsp.get(qn("w:after")) or 0) / 20 if dsp is not None else 0.0}
        dsize = di.default_font(self.doc)[1] or 10

        def space(p, attr):
            v = di.eff_pf(self.doc, p, "space_" + attr)
            return v.pt if v is not None else dflt[attr]

        for pi in self.infos:
            if not pi.extra.get("title_page"):
                continue
            p = pi.paragraph
            ls, rule = di.eff_line_spacing(self.doc, p)
            pf = {
                "ls": ls, "rule": rule, "align": di.eff_alignment(self.doc, p),
                "before": space(p, "before"), "after": space(p, "after"),
                "first": di.eff_indent_cm(self.doc, p, "first_line_indent"), "left": di.eff_indent_cm(self.doc, p, "left_indent"),
                "right": di.eff_indent_cm(self.doc, p, "right_indent"),
                "runs": [(r, di.run_font(self.doc, p, r)) for r in p.runs],
                "size": None,
            }
            for _, f in pf["runs"]:
                f["size"] = f.get("size") or dsize
            sizes = [f["size"] for _, f in pf["runs"]]
            if sizes:
                pf["size"] = max(set(sizes), key=sizes.count)
            else:   # пустой абзац: размер знака абзаца / стиля / по умолчанию
                mark = p._p.pPr.find(qn("w:rPr")) if p._p.pPr is not None else None
                sz = mark.find(qn("w:sz")) if mark is not None else None
                pf["size"] = int(sz.get(qn("w:val"))) / 2 if sz is not None else (di.style_font(self.doc, p.style)[1] or dsize)
            self._title_snap[id(p._p)] = pf

    def _line_height_pt(self, snap) -> float:
        size = snap.get("size") or di.default_font(self.doc)[1] or 12
        if snap["rule"] == "auto" and snap["ls"]:
            return size * 1.15 * snap["ls"]
        if snap["ls"]:
            return float(snap["ls"])
        return size * 1.15

    def _fix_title_par(self, pi):
        """Титульный лист: гарнитура и цвет - по профилю, расположение - как было."""
        p = pi.paragraph
        snap = self._title_snap.get(id(p._p))
        _clean_runs(p, KEEP_RPR | {"sz", "szCs", "caps", "smallCaps", "spacing", "u"})
        # гарнитура из стиля абзаца титула (например, Arial в шаблоне вуза) - тоже по профилю
        fname = self.P["font"]["name"]
        for r in p.runs:
            if (r.text or "").strip() and (di.run_font(self.doc, p, r).get("name") or fname) != fname:
                ox.apply_run_font(r, name=fname)
        if snap is None:
            return
        pf = p.paragraph_format
        if snap["align"] in ox.ALIGN:
            p.alignment = ox.ALIGN[snap["align"]]
        if snap["rule"] == "auto" and snap["ls"]:
            pf.line_spacing = snap["ls"]
        elif snap["ls"]:
            pf.line_spacing = Pt(snap["ls"])
        for attr in ("before", "after"):
            setattr(pf, "space_" + attr, Pt(snap[attr] or 0))
        pf.first_line_indent = Cm(snap["first"] or 0)
        pf.left_indent = Cm(snap["left"] or 0) if snap["left"] else None
        pf.right_indent = Cm(snap["right"] or 0) if snap["right"] else None
        minsz = self.P.get("min_font_size_pt", 12)
        for r, f in snap["runs"]:
            sz = f.get("size")
            if sz and sz < minsz - 0.01:   # шрифт Word по умолчанию (11 пт) - меньше допустимого
                r.font.size = Pt(self.P["font"]["size_pt"])
            elif sz and r.font.size is None:
                r.font.size = Pt(sz)
            if f.get("bold") and r.bold is None:
                r.bold = True
        self.n("титульный лист: гарнитура и цвет приведены, расположение сохранено")

    def fix_title_page(self):
        """Пустые строки на титуле -> интервал перед следующим абзацем; «хвост» пустых строк, выталкивающий
        следующий элемент на новую страницу, -> разрыв страницы."""
        if self.keep_empty or self.P["id"] == "7.0.97":
            return
        zone = [pi for pi in self.infos if pi.extra.get("title_page") and pi.paragraph._p.getparent() is not None]
        if not zone:
            return
        last_text = max((k for k, pi in enumerate(zone) if pi.kind != "empty"), default=-1)
        pending = 0.0
        converted = removed_tail = 0
        for k, pi in enumerate(zone):
            el = pi.paragraph._p
            special = el.find(".//" + qn("w:sectPr")) is not None or di.has_drawing(pi.paragraph) \
                or el.find(".//" + qn("w:fldChar")) is not None or el.find(".//" + qn("w:bookmarkStart")) is not None \
                or any(b.get(qn("w:type")) == "page" for b in el.iter(qn("w:br")))
            if pi.kind == "empty" and not special:
                snap = self._title_snap.get(id(el)) or {"rule": "auto", "ls": 1.0, "size": None}
                if k > last_text:
                    el.getparent().remove(el)
                    removed_tail += 1
                else:
                    pending += self._line_height_pt(snap)
                    el.getparent().remove(el)
                    converted += 1
                continue
            if pending:
                pf = pi.paragraph.paragraph_format
                cur = pf.space_before.pt if pf.space_before is not None else 0
                pf.space_before = Pt(round(cur + pending, 1))
                pending = 0.0
        if converted:
            self.n("титульный лист: пустые строки заменены интервалами", converted)
        if removed_tail:
            self.n("титульный лист: пустые строки в конце заменены разрывом страницы", removed_tail)
        # следующий за титулом элемент - с новой страницы, если титул не кончается разрывом страницы или раздела
        # (пустые строки в конце убраны; титул «по высоте листа» без разрыва тоже бывает - шаблоны вузов, pandoc)
        left = [pi for pi in zone if pi.paragraph._p.getparent() is not None]
        last = left[-1].paragraph._p if left else None
        ends_with_break = last is not None and (
            last.find(".//" + qn("w:sectPr")) is not None
            or any(b.get(qn("w:type")) == "page" for b in last.iter(qn("w:br"))))
        if not ends_with_break:
            nxt = None
            for pi in self.infos:
                if not pi.extra.get("title_page") and pi.paragraph._p.getparent() is not None:
                    nxt = pi
                    break
            if nxt is not None and not di.has_page_break_before(nxt.paragraph):
                nxt.paragraph.paragraph_format.page_break_before = True
                if not removed_tail:
                    self.n("после титульного листа поставлен разрыв страницы")

    def _cancel_inherited_heading_numbering(self):
        """Стили, основанные на «Заголовок 1-3» (например «Заголовок оглавления»), наследуют автонумерацию
        разделов и получают номер «1 ОГЛАВЛЕНИЕ». Отключаем её явно (numId 0)."""
        heads = {self.doc.styles[f"Heading {i}"].style_id for i in (1, 2, 3)}
        n = 0
        for st in self.doc.styles:
            if st.type != 1 or st.style_id in heads:
                continue
            base = st.base_style
            inherits = False
            while base is not None:
                if base.style_id in heads:
                    inherits = True
                    break
                base = base.base_style
            if not inherits:
                continue
            ppr = st.element.get_or_add_pPr()
            if ppr.find(qn("w:numPr")) is not None:
                continue
            numpr = OxmlElement("w:numPr")
            ni = OxmlElement("w:numId"); ni.set(qn("w:val"), "0"); numpr.append(ni)
            ppr.insert(0, numpr)
            n += 1
        if n:
            self.n("отключена унаследованная нумерация у стилей на основе заголовков", n)

    # --------------------------------------------------------- подписи: номера -------
    def renumber_captions(self):
        """Ручные номера подписей идут не по порядку (повторы/пропуски) и в тексте нет ссылок на них ->
        сквозная перенумерация. Если ссылки есть - только замечание (номера в ссылках сами не поменяются)."""
        infos = di.classify_document(self.doc)
        body_text = "\n".join(i.text for i in infos if i.kind not in ("caption_fig", "caption_tbl", "caption_tbl_cont", "toc"))
        for kind, word, rx_ref in (("caption_fig", "Рисунок", r"(?:[Рр]исун\w*|[Рр]ис\.)\s*(\d+)"),
                                   ("caption_tbl", "Таблица", r"(?:[Тт]аблиц\w*|[Тт]абл\.)\s*(\d+)")):
            caps = []
            for pi in infos:
                if pi.kind == "appendix_head":
                    break
                if pi.kind == kind and pi.number and re.fullmatch(r"\d+", pi.number):
                    caps.append(pi)
            nums = [int(c.number) for c in caps]
            if not caps or nums == list(range(1, len(nums) + 1)):
                continue
            if any(_para_has_special(c.paragraph) for c in caps):
                continue   # номера - поля SEQ: Word пересчитает сам
            refs = set(re.findall(rx_ref, body_text))
            what = "рисунков" if kind == "caption_fig" else "таблиц"
            if refs:
                self.res.notes.append(f"Нумерация {what} не сквозная ({', '.join(map(str, nums[:12]))}), но в тексте есть "
                                      f"ссылки на них — перенумеруйте подписи и ссылки вручную.")
                continue
            for k, c in enumerate(caps, 1):
                t = c.paragraph.text
                new = re.sub(r"^(\s*" + word + r"\s+)\d+", lambda m: m.group(1) + str(k), t, count=1)
                if new != t:
                    _set_para_text(c.paragraph, new)
            self.n(f"подписи {what}: сквозная нумерация (повторы/пропуски, ссылок в тексте нет)", len(caps))

    # -------------------------------------------------------------- содержание -------
    def _toc_field_paragraphs(self):
        """Абзацы поля TOC (от begin до end) в порядке документа."""
        body = self.doc.element.body
        paras = list(body.iter(qn("w:p")))
        start = None
        depth = 0
        for k, p in enumerate(paras):
            for el in p.iter(qn("w:fldChar"), qn("w:instrText")):
                if start is None:
                    if el.tag == qn("w:instrText") and re.match(r"\s*TOC\b", el.text or ""):
                        start = k
                        depth = 1
                    continue
                if el.tag == qn("w:fldChar"):
                    t = el.get(qn("w:fldCharType"))
                    if t == "begin":
                        depth += 1
                    elif t == "end":
                        depth -= 1
                        if depth == 0:
                            return paras[start:k + 1]
        return None

    def rebuild_toc(self) -> list | None:
        """Пересобрать содержание по фактическим заголовкам (поле TOC с закладками и отточием).
        Работает и для поля Word (в т. ч. внутри элемента управления содержимым), и для набранного вручную."""
        G, P, T = self.G, self.P, self.P["toc"]
        if P["id"] == "7.0.97":
            return None
        infos = di.classify_document(self.doc)
        title = next((i for i in infos if i.kind == "heading_struct"
                      and di.unspace(i.text).upper().rstrip(". ") in ("СОДЕРЖАНИЕ", "ОГЛАВЛЕНИЕ")), None)
        if title is None:
            return None
        field = self._toc_field_paragraphs()
        if field:
            if any(e is title.paragraph._p for e in field):
                return None   # заголовок внутри поля - нестандартная конструкция, не трогаем
            old = field
        else:
            old = []
            started = False
            for i in infos:
                if i is title:
                    started = True
                    continue
                if started:
                    if i.kind == "toc" or (i.kind == "empty" and not old):
                        old.append(i.paragraph._p)
                        continue
                    break
            # набранные вручную строки содержания (если их нет - только заголовок «СОДЕРЖАНИЕ», например
            # вставленный планом правок, - содержание строится сразу после него)
            old = [e for e in old if "".join(t.text or "" for t in e.iter(qn("w:t"))).strip()] and old
        # записи по заголовкам
        heads_ids = {self.doc.styles[f"Heading {i}"].style_id: i for i in (1, 2, 3)}
        tp = "." if P["heading_numbering"]["trailing_period"] else ""
        entries = []
        h = [0, 0, 0]
        in_app = False
        bm = max([int(x) for x in self.doc.element.body.xpath(".//w:bookmarkStart/@w:id")] + [0]) + 1
        after_title = False
        for i in infos:
            p = i.paragraph
            if p._p is title.paragraph._p:
                after_title = True    # реферат, аннотация и т. п. до содержания в него не входят
                continue
            if not after_title or p._p.getparent() is None:
                continue
            sid = p.style.style_id if p.style is not None else ""
            kind = None
            extra = {}
            if i.kind == "appendix_head":
                in_app = True
                lines = [x.strip() for x in i.text.split("\n") if x.strip()]
                head = lines[0] if lines else ""
                rest = lines[1:]
                if rest and rest[0].startswith("("):
                    st_ = rest.pop(0)
                    if T.get("appendix_status", True):   # Р 2.105 п. 6.3.8, ЕСПД: статус в содержании не указывают
                        head += " " + st_
                title_txt = " ".join(rest)
                if not title_txt:   # наименование - отдельным абзацем (ЕСПД)
                    k_ = infos.index(i)
                    nx = infos[k_ + 1] if k_ + 1 < len(infos) else None
                    if nx is not None and nx.paragraph.style is not None and nx.paragraph.style.style_id == G.st_app.style_id \
                            and nx.kind != "appendix_head":
                        title_txt = nx.text.strip()
                text = f"{head} {title_txt}".strip()
                kind, level, label = "app", 1, ""
                extra = {"head": head, "title": title_txt, "orig_title": title_txt, "find": lines[0] if lines else head}
            elif sid == G.st_app.style_id:
                continue   # строка наименования приложения
            elif sid == G.st_struct.style_id or (i.kind == "heading_struct" and sid not in heads_ids):
                in_app = False
                kind, level, label, text = "struct", 1, "", di.unspace(i.text).strip()
                if not T["include_structural"]:
                    continue
            elif sid in heads_ids and not in_app:
                level = heads_ids[sid]
                h[level - 1] += 1
                for j in range(level, 3):
                    h[j] = 0
                label = ".".join(str(x) for x in h[:level]) + tp
                ppr = p._p.pPr
                np_ = ppr.find(qn("w:numPr")) if ppr is not None else None
                if np_ is not None and np_.find(qn("w:numId")) is not None and np_.find(qn("w:numId")).get(qn("w:val")) == "0":
                    label = ""   # ручной номер оставлен в тексте
                kind, text = f"h{level}", i.text.strip()
                if level > T["levels"]:
                    continue
            if kind is None or not text:
                continue
            name = f"_TocFix{len(entries) + 1}"
            for e in p._p.findall(qn("w:bookmarkStart")):
                if (e.get(qn("w:name")) or "").startswith("_TocFix"):
                    p._p.remove(e)
            ox.add_bookmark(p, name, bm + len(entries))
            e = {"level": level, "label": label, "text": text, "bm": name, "kind": kind, "orig": text}
            e.update(extra)
            entries.append(e)
        if not entries:
            return None
        anchor = title.paragraph._p
        for e in old:
            if e.getparent() is not None:
                e.getparent().remove(e)
        G._toc_placeholder = anchor
        G._toc_elements = []
        G._toc_entries = entries
        G._build_toc({})
        self.n("содержание пересобрано по заголовкам (поле TOC, отточие, закладки)")
        return entries

    def _fill_toc_pages(self, out_path: str, entries: list) -> bool:
        try:
            from render_check import render_info
        except Exception:
            return False
        info = render_info(out_path, entries)
        if not info or not info.get("heading_pages"):
            return False
        self.G._build_toc(info["heading_pages"])
        ox.normalize_document(self.doc)
        self.doc.save(out_path)
        missing = [e["text"][:40] for e in entries if e["bm"] not in info["heading_pages"]]
        if missing:
            self.res.notes.append("Не удалось определить страницу для: " + "; ".join(missing) + " — обновите поля в Word.")
        return True

    def fix_sections(self):
        P = self.P
        pg = P["page"]
        key = P["id"]
        for i, s in enumerate(self.doc.sections):
            orig = self._orig_margins[i]
            landscape = orig[4] > orig[5]
            w, h = pg["width_mm"], pg["height_mm"]
            if landscape:
                s.page_width, s.page_height = Mm(h), Mm(w)
                s.orientation = 1
            else:
                s.page_width, s.page_height = Mm(w), Mm(h)
            names = ("left", "right", "top", "bottom")
            for j, nm in enumerate(names):
                prm = f"page.margin_{nm}_mm"
                target = pg[f"margin_{nm}_mm"]
                cur = orig[j]
                if key in MIN_ONLY and prm in MIN_ONLY[key] and cur is not None and cur.mm >= target - 0.5 \
                        and prm not in self.G.profile.overrides:
                    setattr(s, f"{nm}_margin", cur)  # минимум соблюдён - поле пользователя оставляем
                elif not landscape:
                    setattr(s, f"{nm}_margin", Mm(target))
            s.header_distance = Mm(pg.get("header_distance_mm", 12.5))
            s.footer_distance = Mm(pg.get("footer_distance_mm", 12.5))
            if i > 0 and not getattr(self, "keep_section_headers", False):
                for hf in (s.header, s.footer, s.first_page_header, s.first_page_footer):
                    try:
                        hf.is_linked_to_previous = True
                    except Exception:
                        pass
                pgn = s._sectPr.find(qn("w:pgNumType"))
                if not (pgn is not None and pgn.get(qn("w:start"))):
                    # «особый первый лист» в середине документа прячет номер страницы (типичная ошибка);
                    # раздел, с которого нумерация начинается заново (титул после листа утверждения ЕСПД), не трогаем
                    ox.section_title_pg(s, False)
        self.n("страница A4 и поля по профилю", len(self.doc.sections))

    # --------------------------------------------------------------- абзацы -------
    def fix_paragraphs(self):
        P, G, d = self.P, self.G, self.doc
        self._keep_caption_sizes()
        # нумерация заголовков: проверим совпадение ручных номеров с автоматическими
        manual_ok = self._manual_numbers_consistent()
        counters = [0, 0, 0]
        prev_el = None
        groups: list[list] = []
        cur_group: list = []
        in_app = False
        asz = P["appendix"].get("text_size_pt")
        app_paras: list = []
        for pi in self.infos:
            p = pi.paragraph
            k = pi.kind
            if k == "appendix_head":
                in_app = True
            elif k == "heading_struct":
                in_app = False
            elif in_app and asz and k in ("body", "list_item", "where", "numbered_item"):
                app_paras.append(p)
            if k == "empty":
                if cur_group:
                    groups.append(cur_group); cur_group = []
                continue
            if k == "list_item":
                cur_group.append(pi)
            else:
                if cur_group:
                    groups.append(cur_group); cur_group = []
            if k in ("toc",):
                continue
            if pi.extra.get("title_page") and k != "empty":
                self._fix_title_par(pi)
                continue
            if k in ("body", "numbered_item", "executor"):
                self._fix_body(pi)
            elif k == "figure":
                p.style = G.st_figure
                # «[Место для рисунка]» - интервалы задают место под будущий рисунок, их сохраняем
                _clean_ppr(p, DROP_PPR - ({"spacing"} if pi.text.startswith("[") else set()))
                _clean_runs(p, KEEP_RPR)
                self.n("выровнены абзацы с рисунками")
            elif k == "formula":
                continue
            elif k == "where":
                self._style_clean(p, G.st_formula_where)
                _clean_runs(p)
            elif k == "heading_struct" and self._espd_numbered_struct(pi):
                pi.level = di.heading_level_by_style(p) or 1
                self._fix_heading(pi, manual_ok)
            elif k == "heading_struct":
                self._fix_struct(pi)
            elif k == "heading":
                self._fix_heading(pi, manual_ok)
            elif k == "appendix_head":
                self._fix_appendix(pi)
            elif k == "appendix_title":
                self._fix_appendix_title(pi)
            elif k == "figure_title":
                self._style_clean(p, G.st_cap_fig)
                _clean_runs(p)
                p.alignment = ox.ALIGN["center"]
                p.paragraph_format.keep_with_next = True
                self.n("наименования рисунков над иллюстрацией оформлены")
            elif k in ("caption_fig", "caption_tbl", "caption_tbl_cont", "caption_lst"):
                self._fix_caption(pi)
            elif k == "note":
                self._style_clean(p, G.st_note)
                _clean_runs(p, (KEEP_RPR - {"sz"}) | {"spacing"})   # разрядка слова «Примечание» (Р 2.105 п. 6.12.2)
                self._note_spacing(p)
                self._text_hygiene(p)
            elif k == "source":
                self._fix_source(pi)
            elif k == "list_item":
                pass  # ниже по группам
        if cur_group:
            groups.append(cur_group)
        for g in groups:
            self._fix_list_group(g)
        self._fix_where_groups()
        # заголовок сразу за заголовком: интервал задаёт «после» предыдущего, «до» не добавляем (как в генераторе)
        hk = ("heading", "heading_struct", "appendix_head")
        for a, b in zip(self.infos, self.infos[1:]):
            if a.kind in hk and b.kind == "heading" and b.paragraph._p.getprevious() is a.paragraph._p:
                b.paragraph.paragraph_format.space_before = Pt(0)
        for p in app_paras:  # ЕСКД п. 5.1.1: текст приложений - 12 пт
            for r in p.runs:
                r.font.size = Pt(asz)
        # автоматические маркированные списки Word -> тире
        for pi in self.infos:
            if pi.has_num and pi.kind in ("body", "numbered_item") and not (pi.kind == "numbered_item"):
                lv = di.numbering_level(d, pi.paragraph)
                if lv and lv["fmt"] == "bullet":
                    ppr = pi.paragraph._p.pPr
                    np_ = ppr.find(qn("w:numPr")) if ppr is not None else None
                    if np_ is not None:
                        ppr.remove(np_)
                    self._style_clean(pi.paragraph, G.st_list)
                    runs = pi.paragraph.runs
                    if runs:
                        runs[0].text = f"{P['lists']['dash']} " + runs[0].text
                    self.n("автоматические маркеры заменены на тире")

    def _drop_font_char_styles(self):
        """Стили символов, меняющие гарнитуру или кегль («HTML Code» - Courier New 10 пт из скопированного
        веб-текста и т. п.), в основном тексте снимаются: шрифт - единый, не менее минимального (7.32 п. 6.1.1).
        Листинги и титульный лист не трогаются."""
        skip = {id(i.paragraph._p) for i in self.infos if i.kind in ("code", "toc") or i.extra.get("title_page")}
        bad: dict[str, bool] = {}
        n = 0
        for p in self.doc.element.body.iter(qn("w:p")):
            if id(p) in skip:
                continue
            for rs in p.iter(qn("w:rStyle")):
                sid = rs.get(qn("w:val"))
                if sid not in bad:
                    st = next((s for s in self.doc.styles if s.style_id == sid), None)
                    name = (st.name or "").lower() if st is not None else ""
                    changes = False
                    chain = st
                    while chain is not None:
                        rpr = chain.element.rPr if hasattr(chain.element, "rPr") else None
                        if rpr is not None and (rpr.find(qn("w:rFonts")) is not None or rpr.find(qn("w:sz")) is not None):
                            changes = True
                        chain = chain.base_style
                    bad[sid] = changes and not any(x in name for x in ("footnote", "endnote", "сноск"))
                if bad[sid]:
                    rs.getparent().remove(rs)
                    n += 1
        if n:
            names = ", ".join(s for s, b in bad.items() if b)
            self.n(f"сняты стили символов, менявшие шрифт или кегль ({names})", n)

    def _note_spacing(self, p):
        """Р 2.105 п. 6.12.2: слово «Примечание» - разрядкой. Если разрядки нет, ставим её на первом слове."""
        sp_pt = self.P["note"].get("word_letter_spacing_pt")
        if not sp_pt or not p.runs:
            return
        r0 = p.runs[0]
        m = re.match(r"^(Примечани[ея])", r0.text or "")
        if not m:
            return
        rpr = r0._r.find(qn("w:rPr"))
        if rpr is not None and rpr.find(qn("w:spacing")) is not None:
            return
        word, tail = m.group(1), r0.text[len(m.group(1)):]
        r0.text = word
        rpr = r0._r.get_or_add_rPr()
        sp = OxmlElement("w:spacing"); sp.set(qn("w:val"), str(int(sp_pt * 20))); rpr.append(sp)
        if tail:
            nr = copy.deepcopy(r0._r)
            for e in nr.findall(qn("w:rPr") + "/" + qn("w:spacing")):
                e.getparent().remove(e)
            for t in nr.findall(qn("w:t")):
                t.text = tail
                t.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
            r0._r.addnext(nr)
        self.n("примечания: слово «Примечание» разрядкой")

    def _fix_where_groups(self):
        """Расшифровка формулы: «где ...» - с абзацного отступа, следующие строки - по профилю, после последней -
        свободная строка (7.32 пп. 6.8.1, 6.8.2) - так же, как делает генератор."""
        F = self.P["formula"]
        groups, cur = [], []
        for pi in self.infos:
            if pi.kind == "where":
                cur.append(pi)
            else:
                if cur:
                    groups.append(cur)
                cur = []
        if cur:
            groups.append(cur)
        for g in groups:
            if not g[0].text.lstrip().startswith(F.get("where_word", "где")):
                continue
            for k, pi in enumerate(g):
                pf = pi.paragraph.paragraph_format
                pf.first_line_indent = Cm(F["where_first_line_indent_cm"] if k == 0 else F["where_items_indent_cm"])
            g[-1].paragraph.paragraph_format.space_after = Pt(self.G._free_line_pt(F["space_after_pt"]))

    def _manual_numbers_consistent(self) -> bool:
        counters = [0, 0, 0]
        ok = True
        for pi in self.infos:
            if pi.kind != "heading" or not pi.number:
                continue
            lvl = min(max(pi.level, 1), 3)
            counters[lvl - 1] += 1
            for j in range(lvl, 3):
                counters[j] = 0
            exp = ".".join(str(c) for c in counters[:lvl])
            if exp != pi.number.rstrip("."):
                ok = False
        return ok

    def _style_clean(self, p, style, keep_align=False):
        p.style = style
        _clean_ppr(p, DROP_PPR - ({"jc"} if keep_align else set()))
        ppr = p._p.pPr
        if ppr is not None:
            for ch in ppr.findall(qn("w:pageBreakBefore")) + ppr.findall(qn("w:keepNext")):
                pass

    def _spaces_to_tab(self, p):
        """«Директор            П.П. Петров»: выравнивание пробелами в короткой строке -> табуляция с
        позицией у правого поля (подпись, дата и номер, «Выполнил ... Иванов»)."""
        if len(p.text) > 120 or _para_has_special(p):
            return
        hits = [r for r in p.runs if re.search(r"\S {3,}\S|\S\t+\S", r.text or "")]
        if len(hits) != 1 or len(re.findall(r" {3,}|\t+", p.text.strip())) != 1:
            return
        r = hits[0]
        m = re.search(r"(\S)( {3,}|\t+)(\S)", r.text)
        left, right = r.text[:m.start(2)], r.text[m.end(2):]
        for t in r._r.findall(qn("w:t")) + r._r.findall(qn("w:tab")):
            r._r.remove(t)
        t1 = OxmlElement("w:t"); t1.text = left; t1.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
        t2 = OxmlElement("w:t"); t2.text = right; t2.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
        r._r.append(t1); r._r.append(OxmlElement("w:tab")); r._r.append(t2)
        from docx.enum.text import WD_TAB_ALIGNMENT
        sec = self.doc.sections[0]
        for s_ in self.doc.sections:   # раздел, в котором стоит абзац: первый sectPr после абзаца
            sec = s_
            if s_._sectPr.getparent() is not None and s_._sectPr.getparent().tag == qn("w:pPr"):
                holder = s_._sectPr.getparent().getparent()
                if holder is p._p or holder in list(p._p.itersiblings()):
                    break
        width = (sec.page_width - sec.left_margin - sec.right_margin) / 360000
        p.paragraph_format.tab_stops.add_tab_stop(Cm(width - 0.01), WD_TAB_ALIGNMENT.RIGHT)
        p.paragraph_format.first_line_indent = Cm(0)
        p.alignment = ox.ALIGN["left"]
        self.n("выравнивание пробелами заменено табуляцией")

    def _text_hygiene(self, p, keep_breaks: bool = False):
        """Двойные пробелы, пробелы-отступы, дефис вместо тире, кавычки, пробел перед знаками."""
        P = self.P
        dash = P["caption"]["dash"]
        # ведущие табуляции/пробелы
        runs = p.runs
        if runs:
            first = runs[0]._r
            for tab in first.findall(qn("w:tab")):
                first.remove(tab)
                self.n("убраны ведущие табуляции")
            if first.findall(qn("w:t")):
                t = first.findall(qn("w:t"))[0]
                s = t.text or ""
                st = s.lstrip(" \t ")
                if st != s:
                    t.text = st
                    self.n("убраны пробельные отступы в начале абзаца")
        self._spaces_to_tab(p)

        def fn(s: str) -> str:
            o = s
            s = re.sub(r"(?<=[^\s_]) {2,}(?=[^\s_])", " ", s)   # у линеек «______» (места подписи) пробелы не трогаем
            s = re.sub(r"(?<=\S)\s+([,.;:!?)])(?!\.\.)", r"\1", s) if not re.search(r"\.{2}", s) else s
            # неразрывный пробел между инициалами и фамилией: «И.И. Иванов», «Иванов И.И.»
            s = re.sub(r"(?<![А-ЯЁа-яё])([А-ЯЁ]\.\s?[А-ЯЁ]\.) +(?=[А-ЯЁ][а-яё]{2,})", "\\1\u00a0", s)
            s = re.sub(r"(?<![А-ЯЁа-яё])([А-ЯЁ][а-яё]{2,}) +(?=[А-ЯЁ]\.\s?[А-ЯЁ]\.(?![\s\u00a0]*[А-ЯЁ][а-яё]))", "\\1\u00a0", s)
            s = re.sub(r"(?<=\s)[-‐‒]\s", f"{dash} ", s)
            if '"' in s:
                s = _fix_quotes(s)
            if s != o:
                self.n("типографика: пробелы, тире, кавычки")
            return s
        _map_runs_text(p, fn)
        # ручные переносы строки внутри абзаца основного текста
        for br in ([] if keep_breaks else list(p._p.iter(qn("w:br")))):
            if br.get(qn("w:type")) in (None, "textWrapping"):
                parent = br.getparent()
                t = OxmlElement("w:t"); t.text = " "
                t.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
                parent.replace(br, t)
                self.n("ручные переносы строки заменены пробелом")

    def _fix_body(self, pi):
        p, G, P = pi.paragraph, self.G, self.P
        if pi.has_drawing and not pi.text:
            # абзац с рисунком: по центру, без отступа
            p.style = G.st_figure
            _clean_ppr(p)
            self.n("выровнены абзацы с рисунками")
            return
        if di.paragraph_has_math(p) and not pi.text.strip("() 0123456789."):
            return  # строка формулы - не трогаем
        keep_align = False
        if P["id"] == "7.0.97" and (pi.kind == "executor" or (len(pi.text) < 100 and not pi.text.endswith("."))):
            # реквизиты служебного документа (адресат, подпись, виза, исполнитель...): расположение не трогаем,
            # приводим только шрифт
            p.style = self.doc.styles["Normal"] if p.style is None or p.style.name.startswith(("Heading", "Заголовок")) else p.style
            _clean_runs(p, KEEP_RPR | {"sz", "szCs"} if pi.kind == "executor" else KEEP_RPR)
            self._text_hygiene(p, keep_breaks=True)
            self.n("реквизиты: приведён шрифт (расположение сохранено)")
            return
        if pi.text.isupper() and len(pi.text) < 400 and not pi.text.endswith("."):
            # ключевые слова реферата и т. п.: прописными в строку, выравнивание влево
            p.style = self.doc.styles["Normal"]
            _clean_ppr(p)
            _clean_runs(p)
            p.alignment = ox.ALIGN["left"]
            p.paragraph_format.first_line_indent = Cm(0)  # ГОСТ 7.32 п. 6.12.2: без абзацного отступа
            self._text_hygiene(p)
            self.n("основной текст: шрифт, интервал, отступ, выравнивание")
            return
        # абзацы пустого "ряда" (одна строка по центру/справа короче 60 знаков) без точки - не основной текст
        al = di.eff_alignment(self.doc, p)
        short_special = len(pi.text) < 60 and al in ("center", "right") and not pi.text.endswith(".")
        if short_special:
            keep_align = True
        p.style = self.doc.styles["Normal"]
        _clean_ppr(p, DROP_PPR - ({"jc"} if keep_align else set()))
        _clean_runs(p)
        if not short_special:
            pass
        else:
            ppr = p._p.get_or_add_pPr()
            for e in ppr.findall(qn("w:ind")):
                ppr.remove(e)
            p.paragraph_format.first_line_indent = Cm(0)
        self._text_hygiene(p)
        self.n("основной текст: шрифт, интервал, отступ, выравнивание")

    ESPD_STRUCT = {"АННОТАЦИЯ", "СОДЕРЖАНИЕ", "ОГЛАВЛЕНИЕ", "ПЕРЕЧЕНЬ ССЫЛОЧНЫХ ДОКУМЕНТОВ",
                   "ЛИСТ РЕГИСТРАЦИИ ИЗМЕНЕНИЙ"}

    def _espd_numbered_struct(self, pi) -> bool:
        """ЕСПД: «Введение», «Заключение» и т. п. - обычные нумеруемые разделы (ГОСТ 19.201 и др.), если автор
        оформил их стилем заголовка; безномерные элементы - только аннотация, содержание, перечни, лист регистрации."""
        if self.P["id"] != "19.106" or di.heading_level_by_style(pi.paragraph) is None:
            return False
        return di.unspace(pi.text).upper().rstrip(". ") not in self.ESPD_STRUCT

    def _fix_struct(self, pi):
        p, G, P = pi.paragraph, self.G, self.P
        up = (di.RE_HNUM.match(pi.text.strip()).group(3) if pi.extra.get("numbered") else di.unspace(pi.text)).upper().rstrip(". ")
        style = G.st_toc_title if up in ("СОДЕРЖАНИЕ", "ОГЛАВЛЕНИЕ") else G.st_struct
        p.style = style
        _clean_ppr(p)
        _drop_mark_rpr(p)
        ppr = p._p.pPr
        if ppr is not None:
            np_ = ppr.find(qn("w:numPr"))
            if np_ is not None:
                ppr.remove(np_)
        _clean_runs(p, KEEP_RPR - {"b", "bCs"})
        _drop_whole_off(p)
        txt = pi.text.strip()
        mnum = di.RE_HNUM.match(txt)
        new = (mnum.group(3) if mnum and pi.extra.get("numbered") else di.unspace(txt)).rstrip(". ")
        if new != txt and pi.extra.get("spaced"):
            self.n("заголовки: разрядка пробелами убрана")
        if new.upper() == "ОГЛАВЛЕНИЕ":
            new = "СОДЕРЖАНИЕ"   # 7.32 п. 5.4, Р 2.105 п. 6.2, 19.106 п. 2.1.4: структурный элемент «Содержание»
            self.n("«Оглавление» переименовано в «Содержание»")
        if P["struct_heading"]["caps"]:
            new = new.upper()
        elif P["toc"]["structural_case"] == "capitalize" and new.isupper():
            new = new.capitalize()
        if new != txt:
            _set_para_text(p, new)
            self.n("заголовки структурных элементов: регистр, точка")
        p.paragraph_format.page_break_before = None  # стиль задаёт разрыв страницы
        self._drop_prev_pagebreak(p)
        # outline level для навигации
        ox.paragraph_set_outline_level(p, 0)
        self.n("заголовки структурных элементов оформлены")

    def _drop_prev_pagebreak(self, p):
        prev = p._p.getprevious()
        if prev is None or prev.tag != qn("w:p"):
            return
        brs = [b for b in prev.iter(qn("w:br")) if b.get(qn("w:type")) == "page"]
        text = "".join(t.text or "" for t in prev.iter(qn("w:t"))).strip()
        if brs and not text and prev.find(".//" + qn("w:sectPr")) is None:
            prev.getparent().remove(prev)
            self.n("удалены лишние ручные разрывы страницы перед заголовками")

    def _fix_heading(self, pi, manual_ok):
        p, G, P = pi.paragraph, self.G, self.P
        lvl = min(max(pi.level, 1), 3)
        p.style = self.doc.styles[f"Heading {lvl}"]
        _clean_ppr(p)
        _drop_mark_rpr(p)
        _clean_runs(p, KEEP_RPR - {"b", "bCs"})
        _drop_whole_off(p)
        ppr = p._p.pPr
        if ppr is not None:
            for e in ppr.findall(qn("w:numPr")):
                ppr.remove(e)
        txt = pi.text.strip()
        m = di.RE_HNUM.match(txt)
        if m and self.renumber:
            if manual_ok:
                txt = m.group(3).strip()
                self.n("ручные номера заголовков заменены автонумерацией")
            elif not getattr(self, "_noted_manual", False):
                self._noted_manual = True
                self.res.notes.append(f"Номера разделов идут не по порядку (первый сбой около абз. {pi.index}, "
                                      f"«{pi.text[:40]}») — ручная нумерация оставлена: проверьте и перенумеруйте "
                                      "вручную (автонумерация для этих заголовков отключена, двойных номеров не будет).")
        no_auto = False
        if m and not (self.renumber and manual_ok):
            ox.paragraph_set_num(p, 0, 0)   # номер уже в тексте: автономер стиля отключаем, иначе «1 1.2 …»
            no_auto = True
        elif not m and self.keep_named and di.RE_NAMED_HEADING.match(txt):
            # --keep-named (так требует методичка): «Лабораторная работа № 1», «Этап 2. …», «Вывод» - обозначение
            # уже в тексте, автономер не ставим (иначе «1 Лабораторная работа № 1»). По ГОСТ 7.32 п. 6.4.1 разделы
            # нумеруют, поэтому по умолчанию такие заголовки получают обычный номер раздела.
            ox.paragraph_set_num(p, 0, 0)
            no_auto = True
            self.n("заголовки с собственным обозначением («Лабораторная работа № N», «Этап N») - без автономера")
        if no_auto:   # без нумерации отступ уровня списка не действует - абзацный отступ заголовка задаём явно
            cfg = P[f"heading{lvl}"]
            ox.para_fmt(p, first_line_cm=cfg["first_line_indent_cm"], left_cm=0)
        txt = txt.rstrip(". ")
        if P[f"heading{lvl}"].get("caps"):
            txt = txt.upper()
        elif txt and txt[0].islower():
            txt = txt[0].upper() + txt[1:]
        if txt != pi.text.strip():
            _set_para_text(p, txt)
        p.paragraph_format.page_break_before = None
        if lvl == 1:
            self._drop_prev_pagebreak(p)
        ox.paragraph_set_outline_level(p, lvl - 1)
        self.n("заголовки разделов оформлены")

    def _fix_appendix(self, pi):
        p, G, P = pi.paragraph, self.G, self.P
        p.style = G.st_app
        _clean_ppr(p)
        _clean_runs(p, KEEP_RPR - {"b", "bCs"})
        A = P["appendix"]
        # слово «ПРИЛОЖЕНИЕ» в нужном регистре
        def fn(s):
            return re.sub(r"(?i)приложение", A["word"].upper() if A["word_caps"] else A["word"].capitalize(), s, count=1)
        _map_runs_text(p, fn)
        p.paragraph_format.page_break_before = None
        self._drop_prev_pagebreak(p)
        self.n("заголовки приложений оформлены")

    def _fix_appendix_title(self, pi):
        """Статус и наименование приложения отдельными строками: по центру, без точки (7.32 п. 6.17.3,
        Р 2.105 п. 6.3.4, 19.106 разд. 2.9); наименование - с прописной буквы (в ЕСПД - прописными)."""
        p, G = pi.paragraph, self.G
        p.style = G.st_app
        _clean_ppr(p)
        _clean_runs(p, KEEP_RPR)
        p.alignment = ox.ALIGN["center"]
        p.paragraph_format.page_break_before = False
        if pi.extra.get("status"):
            for r in p.runs:
                r.bold = False   # статус - обычным шрифтом
        else:
            t = pi.text.strip()
            new = t.rstrip(".")
            if self.P["id"] == "19.106":
                new = new.upper()
            elif new and new[0].islower():
                new = new[0].upper() + new[1:]
            if new != t and not _para_has_special(p):
                _set_para_text(p, new)
        self.n("наименования и статусы приложений оформлены")

    def _keep_caption_sizes(self):
        """Размер подписей стандарт не задаёт отдельно (7.32: весь текст не менее 12 пт). Если профиль/пользователь
        размер не указали, а в документе подписи набраны одним допустимым размером (например 12 пт), он сохраняется."""
        from gost_profiles import RANGES, ALLOWED_VALUES
        cap = self.P["caption"]
        for kind, key, st in (("caption_fig", "figure", self.G.st_cap_fig), ("caption_tbl", "table", self.G.st_cap_tbl)):
            if cap[key].get("size_pt") is not None:
                continue
            sizes: dict = {}
            for pi in self.infos:
                if pi.kind == kind:
                    for sz, n in di.paragraph_font_summary(self.doc, pi.paragraph)["sizes"].items():
                        if sz:
                            sizes[sz] = sizes.get(sz, 0) + n
            if not sizes:
                continue
            sz, n = max(sizes.items(), key=lambda kv: kv[1])
            if n < 0.9 * sum(sizes.values()) or abs(sz - self.P["font"]["size_pt"]) < 0.01:
                continue
            lo, hi = RANGES.get(self.P["id"], {}).get(f"caption.{key}.size_pt", (None, None))
            if lo is None or not (lo <= sz <= hi):
                continue
            allowed = ALLOWED_VALUES.get(self.P["id"], {}).get(f"caption.{key}.size_pt")
            if allowed and not any(abs(sz - v) < 0.01 for v in allowed):
                continue
            ox.style_set_font(st, self.P["font"]["name"], sz)
            what = "подписей рисунков" if key == "figure" else "названий таблиц"
            self.res.notes.append(f"Размер {what} {sz:g} пт сохранён из документа: стандарт допускает его "
                                  f"(не менее {lo:g} пт); чтобы задать другой — caption_size_pt=N.")

    def _fix_caption(self, pi):
        p, G, P = pi.paragraph, self.G, self.P
        cap = P["caption"]
        dash = cap["dash"]
        txt = pi.text.replace("\n", " ").strip()
        if pi.kind == "caption_fig":
            p.style = G.st_cap_fig
            _clean_ppr(p)
            _clean_runs(p, KEEP_RPR - {"b", "bCs", "i", "iCs"})
            m = di.RE_FIG.match(txt)
            mt = di.fig_typo(txt) if not m else None
            if mt:
                m = mt
                self.n("подписи рисунков: опечатка в слове «Рисунок» исправлена")
            if m and self.std_name not in ("19.106", "espd") and P["id"] != "19.106":
                num = m.group(2)
                title = (m.group(3) if not mt else mt.group(3)).strip().lstrip("–—−-.: ").strip()
                title = title.rstrip(".").strip()
                if title and title[0].islower():
                    title = title[0].upper() + title[1:]
                new = f"Рисунок {num} {dash} {title}" if title else f"Рисунок {num}"
                if new != txt and not _para_has_special(p):
                    _set_para_text(p, new)
                    self.n("подписи рисунков: тире, точка, регистр")
            self.n("подписи рисунков оформлены")
        elif pi.kind == "caption_tbl":
            p.style = G.st_cap_tbl
            _clean_ppr(p)
            _clean_runs(p, KEEP_RPR - {"b", "bCs", "i", "iCs"})
            m = di.RE_TBL.match(txt)
            if m:
                num, title = m.group(1), m.group(2).strip().lstrip("–—−-.: ").strip()
                title = title.rstrip(".").strip()
                if title and title[0].islower():
                    title = title[0].upper() + title[1:]
                new = f"Таблица {num} {dash} {title}" if title else f"Таблица {num}"
                if new != txt and not _para_has_special(p):
                    _set_para_text(p, new)
                    self.n("названия таблиц: тире, точка, регистр")
            self.n("названия таблиц оформлены")
        else:
            p.style = G.st_cap_tbl
            _clean_ppr(p)
            _clean_runs(p, KEEP_RPR - {"b", "bCs", "i", "iCs"})

    def _fix_source(self, pi):
        p, G, P = pi.paragraph, self.G, self.P
        S = P["sources"]
        p.style = G.st_source
        keep_num = pi.has_num
        _clean_ppr(p)
        _clean_runs(p)
        if not keep_num:
            m = re.match(r"^\s*(\d+)\s*([.)]?)\s+", p.text)
            if m:
                want_dot = S["number_format"].endswith(".")
                num = m.group(1) + ("." if want_dot else "")
                rest = p.text[m.end():]
                rest = re.sub(r"\s+-\s+", f" {S['dash']} ", rest)
                new = f"{num} {rest}"
                if new != p.text and not _para_has_special(p):
                    _set_para_text(p, new)
                    self.n("список источников: формат номеров, тире")
            p.paragraph_format.first_line_indent = Cm(S["first_line_indent_cm"])
        self.n("записи списка источников оформлены")

    def _list_levels(self, g) -> list[int]:
        """Уровень вложенности элементов перечисления: по фактическому отступу (до очистки) либо по смене вида
        маркера после элемента, оканчивающегося двоеточием («– анализ:» → «1) графики;»)."""
        inds = []
        for pi in g:
            p = pi.paragraph
            auto = pi.extra.get("auto_list")
            ind = di.eff_indent_cm(self.doc, p, "first_line_indent") + di.eff_indent_cm(self.doc, p, "left_indent")
            if auto:
                ind = max(ind, (auto.get("left_cm") or 0))
                ind += 0.75 * (auto.get("ilvl") or 0)
            inds.append(ind)
        base = min(inds) if inds else 0
        levels = [min(2, int(round((x - base) / 0.75))) if x - base >= 0.3 else 0 for x in inds]
        if not any(levels):
            def mtype(pi):
                m = di.RE_LIST.match(pi.text.strip())
                if not m:
                    return "auto"
                mk = m.group(1)
                return "dash" if mk in ("-", "–", "—", "−", "•", "·") else ("digit" if mk[0].isdigit() else "letter")
            first = mtype(g[0])
            lvl = 0
            for k in range(1, len(g)):
                t = mtype(g[k])
                if t != first and g[k - 1].text.rstrip().endswith(":"):
                    lvl = 1
                elif t == first:
                    lvl = 0
                levels[k] = lvl
        return levels

    def _fix_list_group(self, g):
        P, G = self.P, self.G
        L = P["lists"]
        n = len(g)
        auto_idx = 0
        levels = self._list_levels(g)
        for i, pi in enumerate(g):
            p = pi.paragraph
            auto = pi.extra.get("auto_list")
            p.style = G.st_list
            _clean_ppr(p)
            ppr = p._p.pPr
            if ppr is not None:   # автоматическая нумерация Word -> маркер текстом (как в образцах ГОСТ)
                for np_ in ppr.findall(qn("w:numPr")):
                    ppr.remove(np_)
            if auto:
                np0 = OxmlElement("w:numPr")   # отключить нумерацию, унаследованную от стиля
                il = OxmlElement("w:ilvl"); il.set(qn("w:val"), "0"); np0.append(il)
                ni = OxmlElement("w:numId"); ni.set(qn("w:val"), "0"); np0.append(ni)
                p._p.get_or_add_pPr().append(np0)
                # при numId=0 Word не берёт отступы из стиля абзаца (элемент встаёт к левому полю) - задаём явно
                p.paragraph_format.first_line_indent = Cm(L.get("first_line_indent_cm", 1.25))
                p.paragraph_format.left_indent = Cm(L.get("left_indent_cm", 0) or 0)
            _clean_runs(p)
            txt = pi.text.strip()
            m = di.RE_LIST.match(txt)
            if m:
                mk = m.group(1)
                rest = txt[len(mk):].strip()
            else:
                fmt = (auto or {}).get("fmt") or "bullet"
                if fmt == "bullet":
                    mk = "•"
                elif fmt in ("russianLower", "lowerLetter"):
                    letters = [c for c in "абвгдежиклмнпрстуфхцшщэюя"]
                    mk = f"{letters[auto_idx % len(letters)]})"
                else:
                    mk = f"{auto_idx + 1})"
                auto_idx += 1
                rest = txt
                txt = ""   # маркер дописывается
            if mk in ("-", "–", "—", "−", "•", "·"):
                newmk = L["dash"]
            else:
                newmk = mk
            last = i == n - 1
            body = rest.rstrip()
            if not last:
                if body.endswith("."):
                    body = body[:-1] + ";"
                elif not body.endswith((",", ";", ":")):
                    body += ";"
            else:
                if body.endswith((";", ",")):
                    body = body[:-1] + "."
                elif not body.endswith((".", ":")):
                    body += "."
            new = f"{newmk} {body}"
            if auto and _para_has_special(p):
                if p.runs:
                    p.runs[0].text = f"{newmk} " + p.runs[0].text
                self.n("перечни: автоматические маркеры Word заменены маркерами по ГОСТ")
            elif new != txt and not _para_has_special(p):
                _set_para_text(p, new)
                self.n("перечни: маркер и знаки в конце элементов")
            self._text_hygiene(p)
            if levels[i]:
                p.paragraph_format.first_line_indent = Cm(L.get("first_line_indent_cm", 1.25) + 0.75 * levels[i])
        if any(levels):
            self.n("перечни: вложенные уровни сохранены отступом")
        self.n("перечни оформлены", n)

    # ---------------------------------------------------------------- таблицы ----
    def move_captions(self):
        """Название таблицы, набранное ПОД таблицей, - над ней; подпись рисунка, набранная НАД рисунком, - под ним
        (7.32 пп. 6.5.7, 6.6.3; Р 2.105 пп. 6.8.2, 6.9.4). Только однозначные случаи; 19.106 не трогаем
        (там наименование рисунка - над иллюстрацией)."""
        if self.P["id"] in ("19.106", "7.0.97"):
            return
        from docx.text.paragraph import Paragraph
        body = self.doc.element.body
        info_by_el = {i.paragraph._p: i for i in di.classify_document(self.doc)}

        def kind(el):
            i = info_by_el.get(el)
            return i.kind if i is not None else ("tbl" if el is not None and el.tag == qn("w:tbl") else None)

        def prev_sig(el):
            q = el.getprevious()
            while q is not None and q.tag == qn("w:p") and kind(q) == "empty":
                q = q.getprevious()
            return q

        def next_sig(el):
            q = el.getnext()
            while q is not None and q.tag == qn("w:p") and kind(q) == "empty":
                q = q.getnext()
            return q

        def is_pic(el):
            return el is not None and el.tag == qn("w:p") and di.has_drawing(Paragraph(el, self.doc._body)) \
                and not "".join(t.text or "" for t in el.iter(qn("w:t"))).strip()
        moved_t = moved_f = 0
        for el in list(body.iterchildren()):
            if el.tag != qn("w:p") or el.getparent() is None:
                continue
            k = kind(el)
            if k == "caption_tbl":
                before = prev_sig(el)
                if before is not None and before.tag == qn("w:tbl"):
                    above = prev_sig(before)
                    if above is None or kind(above) not in ("caption_tbl", "caption_tbl_cont"):
                        nxt = next_sig(el)
                        if nxt is None or nxt.tag != qn("w:tbl"):   # не название следующей таблицы
                            before.addprevious(el)
                            moved_t += 1
            elif k == "caption_fig":
                after = next_sig(el)
                if is_pic(after):
                    below = next_sig(after)
                    if (below is None or kind(below) != "caption_fig") and not is_pic(prev_sig(el)):
                        after.addnext(el)
                        moved_f += 1
        if moved_t:
            self.n("названия таблиц перенесены из-под таблицы на место над ней", moved_t)
        if moved_f:
            self.n("подписи рисунков перенесены под рисунок", moved_f)

    def notes_into_tables(self):
        """Р 2.105 п. 6.12.3: примечание к таблице - в конце таблицы над линией её окончания.
        Примечание, набранное сразу после таблицы, переносится в последнюю (объединённую) строку."""
        if not self.P["table"].get("note_inside"):
            return
        from docx.table import Table
        infos = di.classify_document(self.doc)
        by_el = {i.paragraph._p: i for i in infos}
        moved = 0
        for tbl_el in list(self.doc.element.body.iterchildren(qn("w:tbl"))):
            notes = []
            q = tbl_el.getnext()
            while q is not None and q.tag == qn("w:p"):
                i = by_el.get(q)
                if i is None or i.kind not in ("note", "empty"):
                    break
                if i.kind == "note":
                    notes.append(i)
                elif notes:
                    break
                q = q.getnext()
            if not notes:
                continue
            texts = []
            for i in notes:
                t = i.text.strip()
                t = re.sub(r"^Примечани[ея]\s*[:—–-]?\s*", "", t)
                t = re.sub(r"^\d+[.)]?\s+", "", t)
                if t:
                    texts.append(t)
            if not texts:
                continue
            tbl = Table(tbl_el, self.doc._body)
            ncols = len(tbl.columns)
            row = tbl.add_row()
            ox.set_cant_split(row)
            if self.P["table"].get("row_min_height_mm"):
                ox.set_row_height(row, self.P["table"]["row_min_height_mm"])
            cell = row.cells[0].merge(row.cells[ncols - 1]) if ncols > 1 else row.cells[0]
            cell.text = ""
            for np_ in self.G._note_into(cell, texts if len(texts) > 1 else texts[0]):
                np_.paragraph_format.line_spacing = 1.0
                np_.alignment = ox.ALIGN["justify"]
            for i in notes:
                if i.paragraph._p.getparent() is not None:
                    i.paragraph._p.getparent().remove(i.paragraph._p)
            moved += 1
        if moved:
            self.n("примечания к таблицам перенесены внутрь таблицы (Р 2.105 п. 6.12.3)", moved)

    def fix_appendix_letters(self):
        """Обозначения приложений: 7.32 / Р 2.105 - буквы (А, Б, В, Г, Д, Е, Ж, И, К...), 19.106 - цифры.
        Меняются заголовки «ПРИЛОЖЕНИЕ 1» и ссылки «приложение 1», «(приложение 1)» в тексте."""
        A = self.P["appendix"]
        if self.P["id"] == "7.0.97":
            return
        infos = di.classify_document(self.doc)
        heads = [i for i in infos if i.kind == "appendix_head"]
        if not heads:
            return
        want_letters = A["number_style"] == "letter"
        letters = [c for c in A["letters"]] if want_letters else []
        mapping = {}
        for k, h in enumerate(heads):
            num = h.number or ""
            if want_letters and num.isdigit() and k < len(letters):
                mapping[num] = letters[k]
            elif not want_letters and num and not num.isdigit() and len(heads) > 1:
                mapping[num] = str(k + 1)
        if not mapping or len(mapping) != len([h for h in heads if h.number]):
            return   # смешанные обозначения - не трогаем
        rx_head = re.compile(r"((?:ПРИЛОЖЕНИЕ|Приложение)\s+)(" + "|".join(map(re.escape, mapping)) + r")\b")
        rx_ref = re.compile(r"((?:[Пп]риложени[еяиюйм]\w*|[Пп]рил\.)\s+)(" + "|".join(map(re.escape, mapping)) + r")\b")
        for h in heads:
            _map_runs_text(h.paragraph, lambda s: rx_head.sub(lambda m: m.group(1) + mapping[m.group(2)], s, count=1))
        refs = 0
        for i in infos:
            if i.kind in ("appendix_head", "toc"):
                continue
            if rx_ref.search(i.text):
                if _map_runs_text(i.paragraph, lambda s: rx_ref.sub(lambda m: m.group(1) + mapping[m.group(2)], s)):
                    refs += 1
        pairs = ", ".join(f"{a}→{b}" for a, b in mapping.items())
        self.n(f"обозначения приложений приведены к профилю ({pairs})")
        if refs:
            self.n("ссылки на приложения в тексте исправлены", refs)
        self.res.notes.append(f"Обозначения приложений изменены ({pairs}). Проверьте ссылки, разорванные между "
                              "фрагментами текста, и номера рисунков, таблиц и формул внутри приложений («А.1», «Б.2»).")

    def fix_tables(self):
        P, G = self.P, self.G
        T = P["table"]
        tw_cm = (P["page"]["width_mm"] - P["page"]["margin_left_mm"] - P["page"]["margin_right_mm"]) / 10
        body = self.doc.element.body
        info_by_el = {i.paragraph._p: i for i in self.infos}
        prev = None
        for ch in body.iterchildren():
            if ch.tag == qn("w:tbl"):
                from docx.table import Table
                tbl = Table(ch, self.doc._body)
                pinf = info_by_el.get(prev) if prev is not None else None
                captioned = bool(pinf and pinf.kind in ("caption_tbl", "caption_tbl_cont"))
                has_b = self._has_borders(ch)
                if captioned and not has_b:
                    ox.set_table_borders(tbl, "all")
                    self.n("таблицы: добавлены границы")
                    has_b = True
                if captioned or has_b:
                    self._fix_table(tbl, T, di.landscape_text_width_cm(self.doc, ch) or tw_cm)
            prev = ch

    def _has_borders(self, tbl_el):
        from gost_validator import Validator
        return Validator._has_borders(None, tbl_el)  # метод не использует self

    def _fix_table(self, tbl, T, tw_cm):
        P, G = self.P, self.G
        size = T["font_size_pt"]
        for ri, row in enumerate(tbl.rows):
            for cell in row.cells:
                for p in cell.paragraphs:
                    if p.style is not None and p.style.name == G.st_note.name:
                        continue   # примечание внутри таблицы (Р 2.105 п. 6.12.3) - своим стилем
                    jc = p.alignment
                    p.style = G.st_cell
                    _clean_ppr(p, DROP_PPR - {"jc"})
                    p.paragraph_format.first_line_indent = Cm(0)
                    p.paragraph_format.line_spacing = T["line_spacing"]
                    p.paragraph_format.space_before = Pt(0)
                    p.paragraph_format.space_after = Pt(0)
                    if jc is None:
                        p.alignment = ox.ALIGN["center" if ri == 0 and T["header_alignment"] == "center" else "left"]
                    for r in p.runs:
                        r.font.size = Pt(size)
                        r.font.name = None
                        rpr = r._r.find(qn("w:rPr"))
                        if rpr is not None:
                            for tag in ("w:color", "w:u", "w:highlight", "w:rFonts"):
                                for e in rpr.findall(qn(tag)):
                                    rpr.remove(e)
                    self._text_hygiene_table(p)
        # ширина
        grid = tbl._tbl.find(qn("w:tblGrid"))
        if grid is not None:
            cols = [int(g.get(qn("w:w"), 0)) for g in grid]
            total = sum(cols) / di.TWIP_PER_CM
            if total > tw_cm + 0.1 and total > 0:
                k = tw_cm / total
                ox.set_table_width(tbl, [c / di.TWIP_PER_CM * k for c in cols], fixed=True)
                self.n("таблицы: ширина приведена к области текста")
        n_hdr = max(di.table_header_rows(tbl._tbl), 1)
        if len(tbl.rows) > 6:
            trpr = tbl.rows[0]._tr.find(qn("w:trPr"))
            if trpr is None or trpr.find(qn("w:tblHeader")) is None:
                for r in list(tbl.rows)[:n_hdr]:
                    ox.set_repeat_header(r)
                self.n("таблицы: шапка повторяется на следующих страницах")
        if T.get("header_double_line") and len(tbl.rows) > n_hdr:
            for tc in tbl.rows[n_hdr - 1]._tr.findall(qn("w:tc")):   # каждая ячейка строки (без дублей объединённых)
                from docx.table import _Cell
                ox.set_cell_border(_Cell(tc, tbl), bottom={"val": "double", "sz": 6})
            if n_hdr > 1:   # ячейки, объединённые по вертикали из верхнего яруса, - тоже нижняя двойная граница
                for tc in tbl.rows[0]._tr.findall(qn("w:tc")):
                    vm = tc.find(qn("w:tcPr") + "/" + qn("w:vMerge"))
                    if vm is not None and vm.get(qn("w:val")) == "restart":
                        from docx.table import _Cell
                        ox.set_cell_border(_Cell(tc, tbl), bottom={"val": "double", "sz": 6})
            self.n("таблицы: головка отделена двойной линией (Р 2.105 п. 6.8.5)")
        mh = T.get("row_min_height_mm")
        if mh:
            fixed = 0
            for r in tbl.rows:
                trpr = r._tr.find(qn("w:trPr"))
                trh = trpr.find(qn("w:trHeight")) if trpr is not None else None
                if trh is None or int(trh.get(qn("w:val"), 0)) < mh * 56.69 - 5:
                    ox.set_row_height(r, mh)
                    fixed += 1
            if fixed:
                self.n(f"таблицы: высота строк не менее {mh} мм (Р 2.105 п. 6.8.5)")
        self.n("таблицы: шрифт, интервал, отступы в ячейках")

    def _text_hygiene_table(self, p):
        def fn(s):
            o = s
            s = re.sub(r"(?<=\S) {2,}(?=\S)", " ", s)
            if '"' in s:
                s = _fix_quotes(s)
            if s != o:
                self.n("типографика: пробелы, тире, кавычки")
            return s
        _map_runs_text(p, fn)

    # -------------------------------------------------------- пустые абзацы -------
    def fix_empty(self):
        if self.keep_empty or self.P["id"] == "7.0.97":
            if self.P["id"] == "7.0.97":
                self.res.notes.append("Пустые абзацы между реквизитами оставлены: составные части реквизитов отделяются "
                                      "дополнительным интервалом (ГОСТ Р 7.0.97 п. 3.4).")
            return
        removed = 0
        for pi in self.infos:
            if pi.kind != "empty" or pi.extra.get("pre_heading") or pi.extra.get("title_page"):
                continue
            p = pi.paragraph
            el = p._p
            if el.getparent() is None:
                continue
            if el.find(".//" + qn("w:sectPr")) is not None or di.has_drawing(p) \
                    or any(b.get(qn("w:type")) == "page" for b in el.iter(qn("w:br"))) \
                    or el.find(".//" + qn("w:fldChar")) is not None or el.find(".//" + qn("w:bookmarkStart")) is not None:
                continue
            # ячейка таблицы не должна остаться без абзацев (здесь только абзацы верхнего уровня)
            el.getparent().remove(el)
            removed += 1
        if removed:
            self.n("удалены пустые абзацы", removed)
        if any(pi.kind == "empty" and pi.extra.get("pre_heading") and not pi.extra.get("title_page") for pi in self.infos):
            self.res.notes.append("Пустые абзацы до первого заголовка (титульный лист) оставлены: проверьте, что отступы там заданы форматом абзаца, а не пустыми строками.")


def fix(path_in: str, path_out: str, standard: str = "7.32", overrides: dict | None = None, **opts) -> FixResult:
    return Fixer(path_in, standard, overrides, **opts).run(path_out)


def main(argv=None) -> int:
    ap = argparse.ArgumentParser(description="Привести .docx к ГОСТ (создаёт новый файл)")
    ap.add_argument("input")
    ap.add_argument("output")
    ap.add_argument("--standard", "-s", default="7.32")
    ap.add_argument("--set", action="append", default=[], metavar="KEY=VALUE")
    ap.add_argument("--keep-empty", action="store_true", help="не удалять пустые абзацы")
    ap.add_argument("--no-renumber", action="store_true", help="не заменять ручные номера разделов автонумерацией")
    ap.add_argument("--no-update-fields", action="store_true")
    ap.add_argument("--keep-named", action="store_true",
                    help="заголовки «Лабораторная работа № N», «Этап N», «Вывод» оставить без номера раздела "
                         "(по ГОСТ 7.32 разделы нумеруют - только если так требует методичка)")
    ap.add_argument("--report", help="сохранить журнал исправлений в файл (.md)")
    a = ap.parse_args(argv)
    if os.path.abspath(a.input) == os.path.abspath(a.output):
        print("Выходной файл должен отличаться от исходного", file=sys.stderr)
        return 1
    res = fix(a.input, a.output, a.standard, parse_overrides(a.set), keep_empty=a.keep_empty,
              renumber=not a.no_renumber, update_fields=not a.no_update_fields, keep_named=a.keep_named)
    md = res.to_markdown()
    if a.report:
        with open(a.report, "w", encoding="utf-8") as f:
            f.write(md)
    print(md)
    return 0


if __name__ == "__main__":
    from cli_util import utf8_console; utf8_console()
    sys.exit(main())
