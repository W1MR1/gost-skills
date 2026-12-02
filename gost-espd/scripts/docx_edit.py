#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Безопасные приёмы правки СОДЕРЖАНИЯ существующего .docx (форматирование сохраняется).

    from docx import Document
    import docx_edit as e
    d = Document("in.docx")
    e.replace_text(d, "старый текст", "новый текст")          # через границы run'ов, с сохранением форматирования
    p = e.find_paragraph(d, "ВВЕДЕНИЕ")
    q = e.insert_paragraph_after(p, "Новый абзац", like=e.find_paragraph(d, "Существующий абзац"))
    e.delete_paragraph(q)
    e.accept_all_changes(d); e.remove_comments(d)            # только по просьбе пользователя
    d.save("out.docx")                                       # затем: gost_fixer.py out.docx final.docx / gost_validator.py

Правило: правим текст и структуру, а оформление потом приводим к ГОСТ исправителем.
"""
from __future__ import annotations

import copy
from typing import Iterable

from docx.oxml.ns import qn
from docx.text.paragraph import Paragraph


def iter_paragraphs(doc, include_tables: bool = True) -> Iterable[Paragraph]:
    """Все абзацы тела (и ячеек таблиц), в порядке документа."""
    body = doc.element.body
    for p in body.iter(qn("w:p")):
        if not include_tables:
            anc = p.getparent()
            in_tbl = False
            while anc is not None:
                if anc.tag == qn("w:tc"):
                    in_tbl = True
                    break
                anc = anc.getparent()
            if in_tbl:
                continue
        yield Paragraph(p, doc._body)


def iter_header_footer_paragraphs(doc) -> Iterable[Paragraph]:
    """Абзацы всех колонтитулов (каждый колонтитул - один раз, связанные с предыдущим разделом пропускаются)."""
    seen = set()
    for s in doc.sections:
        for hf in (s.header, s.footer, s.first_page_header, s.first_page_footer, s.even_page_header,
                   s.even_page_footer):
            try:
                if hf.is_linked_to_previous:
                    continue
                el = hf._element
            except Exception:
                continue
            if id(el) in seen:
                continue
            seen.add(id(el))
            for p in el.iter(qn("w:p")):
                yield Paragraph(p, hf)


def find_paragraph(doc, text: str, exact: bool = False, start: int = 0) -> Paragraph | None:
    n = 0
    for p in iter_paragraphs(doc):
        n += 1
        if n <= start:
            continue
        t = p.text.replace(" ", " ").strip()
        if (t == text) if exact else (text in t):
            return p
    return None


def _replace_in_paragraph(p: Paragraph, old: str, new: str, limit: int) -> int:
    done, start = 0, 0
    while not limit or done < limit:
        runs = list(p.runs)
        texts = [r.text for r in runs]
        full = "".join(texts)
        i = full.find(old, start)
        if i < 0:
            break
        j = i + len(old)
        pos, first = 0, True
        for r, t in zip(runs, texts):
            a, b = pos, pos + len(t)
            pos = b
            if b <= i or a >= j:
                continue
            s, e = max(i, a) - a, min(j, b) - a
            if first:
                r.text = t[:s] + new + t[e:]
                first = False
            else:
                r.text = t[:s] + t[e:]
        done += 1
        start = i + len(new)    # искать дальше после вставленного текста (new может содержать old)
    return done


def replace_text(doc, old: str, new: str, count: int = 0, headers: bool = True) -> int:
    """Заменить текст во всех абзацах (и в колонтитулах при headers=True), даже если он разбит на несколько
    run'ов. Форматирование первого затронутого run сохраняется. Текст внутри гиперссылок и полей не меняется.
    Возвращает число замен."""
    if not old:
        return 0
    done = 0
    pars = list(iter_paragraphs(doc)) + (list(iter_header_footer_paragraphs(doc)) if headers else [])
    for p in pars:
        if old not in "".join(r.text for r in p.runs):
            continue
        done += _replace_in_paragraph(p, old, new, (count - done) if count else 0)
        if count and done >= count:
            break
    return done


def insert_paragraph_after(par: Paragraph, text: str = "", like: Paragraph | None = None, style: str | None = None) -> Paragraph:
    """Вставить абзац после par. like - абзац-образец (копируются свойства абзаца и первого run)."""
    new_p = copy.deepcopy((like or par)._p)
    for ch in list(new_p):
        if ch.tag != qn("w:pPr"):
            new_p.remove(ch)
    ppr = new_p.find(qn("w:pPr"))
    if ppr is not None:
        for tag in ("w:sectPr", "w:pageBreakBefore"):
            for e in ppr.findall(qn(tag)):
                ppr.remove(e)
    par._p.addnext(new_p)
    q = Paragraph(new_p, par._parent)
    src_runs = (like or par).runs
    run = q.add_run(text)
    if src_runs and src_runs[0]._r.rPr is not None:
        run._r.insert(0, copy.deepcopy(src_runs[0]._r.rPr))
    if style:
        q.style = style
    return q


def insert_paragraph_before(par: Paragraph, text: str = "", like: Paragraph | None = None, style: str | None = None) -> Paragraph:
    prev = par._p.getprevious()
    if prev is not None and prev.tag == qn("w:p"):
        return insert_paragraph_after(Paragraph(prev, par._parent), text, like or par, style)
    q = insert_paragraph_after(par, text, like or par, style)
    par._p.addprevious(q._p)  # переставляем q перед par
    return q


def delete_paragraph(par: Paragraph) -> None:
    el = par._p
    if el.getparent() is not None:
        el.getparent().remove(el)


def move_paragraph_after(par: Paragraph, anchor: Paragraph) -> None:
    anchor._p.addnext(par._p)


def set_cell_text(cell, text: str) -> None:
    """Записать текст в ячейку, сохранив формат первого абзаца и первого run."""
    p = cell.paragraphs[0]
    runs = p.runs
    if runs:
        runs[0].text = text
        for r in runs[1:]:
            r._r.getparent().remove(r._r)
    else:
        p.add_run(text)
    for extra in cell.paragraphs[1:]:
        extra._p.getparent().remove(extra._p)


def add_table_row(table, values: list[str]):
    """Добавить строку в конец таблицы, копируя форматирование последней строки."""
    last = table.rows[-1]._tr
    new_tr = copy.deepcopy(last)
    last.addnext(new_tr)
    from docx.table import _Row
    row = _Row(new_tr, table)
    for cell, v in zip(row.cells, values):
        set_cell_text(cell, str(v))
    return row


_PR_CHANGES = ("w:rPrChange", "w:pPrChange", "w:sectPrChange", "w:tblPrChange", "w:tblPrExChange", "w:trPrChange",
               "w:tcPrChange", "w:tblGridChange", "w:numberingChange")


def _accept_in(root) -> int:
    n = 0
    # удалённые строки таблиц
    for tr in list(root.iter(qn("w:tr"))):
        trpr = tr.find(qn("w:trPr"))
        if trpr is not None and trpr.find(qn("w:del")) is not None and tr.getparent() is not None:
            tr.getparent().remove(tr)
            n += 1
    # удалённые знаки абзаца: абзац сливается со следующим
    for p in list(root.iter(qn("w:p"))):
        mark = p.find(qn("w:pPr") + "/" + qn("w:rPr") + "/" + qn("w:del"))
        nxt = p.getnext()
        if mark is None or nxt is None or nxt.tag != qn("w:p") or p.getparent() is None:
            continue
        nppr = nxt.find(qn("w:pPr"))
        anchor = nppr
        for ch in [c for c in p if c.tag != qn("w:pPr")]:
            if anchor is None:
                nxt.insert(0, ch)
            else:
                anchor.addnext(ch)
            anchor = ch
        p.getparent().remove(p)
        n += 1
    # удалённый и перемещённый «отсюда» текст
    for tag in ("w:del", "w:moveFrom", "w:cellDel"):
        for d in list(root.iter(qn(tag))):
            parent = d.getparent()
            if parent is not None:     # удалённый фрагмент либо отметка у знака абзаца / строки / ячейки
                parent.remove(d)
                n += 1
    # вставленный и перемещённый «сюда» текст - оставить содержимое
    for tag in ("w:ins", "w:moveTo", "w:cellIns"):
        for ins in list(root.iter(qn(tag))):
            parent = ins.getparent()
            if parent is None:
                continue
            idx = parent.index(ins)
            for ch in list(ins):
                parent.insert(idx, ch)
                idx += 1
            parent.remove(ins)
            n += 1
    # границы перемещений и прежние свойства форматирования
    for tag in ("w:moveFromRangeStart", "w:moveFromRangeEnd", "w:moveToRangeStart", "w:moveToRangeEnd") + _PR_CHANGES:
        for e in list(root.iter(qn(tag))):
            if e.getparent() is not None:
                e.getparent().remove(e)
                n += 1
    return n


def accept_all_changes(doc) -> int:
    """Принять все исправления рецензирования в теле и колонтитулах: вставки остаются, удаления удаляются,
    перемещения применяются, прежнее форматирование (*PrChange) отбрасывается. Возвращает число изменений."""
    n = _accept_in(doc.element)
    seen = set()
    for s in doc.sections:
        for hf in (s.header, s.footer, s.first_page_header, s.first_page_footer):
            try:
                el = hf._element
            except Exception:
                continue
            if id(el) not in seen:
                seen.add(id(el))
                n += _accept_in(el)
    return n


def remove_comments(doc) -> int:
    """Удалить примечания рецензентов (комментарии): метки в тексте и сами части comments*.xml."""
    n = 0
    for tag in ("w:commentRangeStart", "w:commentRangeEnd"):
        for e in list(doc.element.iter(qn(tag))):
            e.getparent().remove(e)
    for ref in list(doc.element.iter(qn("w:commentReference"))):
        r = ref.getparent()
        if r is not None and r.tag == qn("w:r") and r.getparent() is not None:
            r.getparent().remove(r)
        n += 1
    for rid, rel in list(doc.part.rels.items()):
        if "comments" in rel.reltype:
            try:
                doc.part.drop_rel(rid)
            except Exception:
                pass
    return n
