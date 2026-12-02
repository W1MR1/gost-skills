#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Структурные правки .docx по плану (JSON) перед исправителем: удалить повтор, сделать строку заголовком,
присоединить подзаголовок к заголовку, вставить содержание, перенести, заменить текст. Оригинал не меняется.

    python apply_plan.py in.docx plan.json prepared.docx [--confirmed] [--dry-run]

План пишет diagnose.py (черновик), его правят и согласуют с пользователем. Номера абзацев («at», «from»,
«to», «before», «after») - номера абз. ИСХОДНОГО файла из diagnose.py / docx_inspect.py; все правки
привязываются к абзацам до применения, поэтому удаление не сдвигает остальные номера.

Операции («op»):
  delete            {"from": N, "to": M} или {"at": N} - удалить абзацы (и таблицы между ними)
  heading           {"at": N, "level": 1-3, "text"?: "..."} - сделать заголовком раздела/подраздела/пункта
  structural        {"at": N, "text"?: "ВВЕДЕНИЕ"} - заголовок структурного элемента (без номера)
  body              {"at": N} - снять стиль заголовка (ложный заголовок) - станет основным текстом
  merge_into_heading {"at": N, "with": [N1, N2], "sep"?: ". "} - дописать строки к заголовку и удалить их
  set_text          {"at": N, "text": "..."} - заменить текст абзаца (форматирование первого фрагмента)
  replace           {"find": "...", "repl": "...", "at"?: N, "count"?: K} - замена текста (в абзаце или везде)
  insert_toc        {"before": N} - вставить заголовок «СОДЕРЖАНИЕ» (исправитель соберёт содержание)
  insert_after / insert_before {"at": N, "text": "...", "style"?: "..."} - новый абзац
  move              {"from": N, "to"?: M, "after"|"before": K} - перенести абзацы
  page_break        {"before": N} - начать абзац N с новой страницы (например, после титульного листа)
  strip_label       {"at": N, "text": "Цель работы: "} - убрать подпись в начале абзаца (она стала заголовком)
Поле "confirm": true - правка содержания: без --confirmed (пользователь согласовал план) скрипт не применяет
ничего и перечисляет такие правки. Поля "why", "preview" - пояснения, скрипт их не читает.
"""
from __future__ import annotations

import argparse
import copy
import json
import os
import sys

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

from docx import Document  # noqa: E402
from docx.oxml.ns import qn  # noqa: E402
from docx.text.paragraph import Paragraph  # noqa: E402

import docx_inspect as di  # noqa: E402
import docx_edit as de  # noqa: E402
from diagnose import fingerprint  # noqa: E402
from gost_builder import ensure_heading_styles  # noqa: E402

KNOWN = {"delete", "heading", "structural", "body", "merge_into_heading", "set_text", "replace", "insert_toc",
         "insert_after", "insert_before", "move", "page_break", "strip_label"}


class PlanError(Exception):
    pass


def _set_text(p, text: str) -> None:
    """Заменить текст абзаца, сохранив форматирование первого фрагмента, поля, рисунки и сноски."""
    runs = [r for r in p.runs if r._r.find(qn("w:fldChar")) is None and r._r.find(qn("w:instrText")) is None
            and r._r.find(qn("w:drawing")) is None and r._r.find(qn("w:footnoteReference")) is None]
    if not runs:
        p.add_run(text)
        return
    first = runs[0]
    for el in list(first._r):
        if el.tag in (qn("w:t"), qn("w:br"), qn("w:tab")):
            first._r.remove(el)
    first.text = text
    for r in runs[1:]:
        r._r.getparent().remove(r._r)


def _ppr_drop(p, *names):
    ppr = p._p.pPr
    if ppr is None:
        return
    for n in names:
        for e in ppr.findall(qn(f"w:{n}")):
            ppr.remove(e)


def _remove_element(el) -> None:
    """Удалить абзац/таблицу. Абзац с разрывом раздела (w:sectPr) не удаляется - очищается, иначе разделы
    (ориентация, колонтитулы) склеятся."""
    if el.getparent() is None:
        return
    if el.tag == qn("w:p") and el.find(qn("w:pPr") + "/" + qn("w:sectPr")) is not None:
        for ch in list(el):
            if ch.tag != qn("w:pPr"):
                el.remove(ch)
        return
    el.getparent().remove(el)


class Plan:
    def __init__(self, src: str, plan: dict, confirmed: bool = False):
        self.src = src
        self.doc = Document(src)
        self.plan = plan
        self.confirmed = confirmed
        self.infos = di.classify_document(self.doc)
        self.el = {i.index: i.paragraph._p for i in self.infos}
        self.log: list[str] = []
        self.warn: list[str] = []

    # --------------------------------------------------------------- проверка --
    def _idx(self, op, key, required=True):
        v = op.get(key)
        if v is None:
            if required:
                raise PlanError(f"{self._name(op)}: нет поля «{key}»")
            return None
        if not isinstance(v, int) or v not in self.el:
            raise PlanError(f"{self._name(op)}: «{key}»: {v!r} - нет такого абзаца (1..{len(self.infos)})")
        return v

    @staticmethod
    def _name(op):
        return f"операция {op.get('_n')} ({op.get('op')})"

    def check(self) -> list[dict]:
        ops = self.plan.get("ops")
        if not isinstance(ops, list):
            raise PlanError("в плане нет списка «ops»")
        fp = self.plan.get("fingerprint")
        if fp and fp != fingerprint(self.infos):
            raise PlanError("план составлен для другого файла или файл изменён после диагностики: номера абзацев "
                            "не совпадут. Перезапустите diagnose.py для этого файла")
        if not fp and self.plan.get("paragraphs") not in (None, len(self.infos)):
            raise PlanError(f"в плане абзацев {self.plan['paragraphs']}, в файле {len(self.infos)} - план от другого файла")
        deleted: dict[int, int] = {}
        for n, op in enumerate(ops, 1):
            op["_n"] = n
            kind = op.get("op")
            if kind not in KNOWN:
                raise PlanError(f"операция {n}: неизвестная «{kind}» (есть: {', '.join(sorted(KNOWN))})")
            if kind == "delete":
                a = self._idx(op, "from", False) or self._idx(op, "at")
                b = self._idx(op, "to", False) or a
                if b < a:
                    raise PlanError(f"{self._name(op)}: «to» меньше «from»")
                for k in range(a, b + 1):
                    deleted.setdefault(k, n)
            elif kind == "merge_into_heading":
                self._idx(op, "at")
                w = op.get("with")
                if not isinstance(w, list) or not w:
                    raise PlanError(f"{self._name(op)}: «with» - список номеров абзацев")
                for k in w:
                    if k not in self.el:
                        raise PlanError(f"{self._name(op)}: абзаца {k} нет")
                    deleted.setdefault(k, n)
            elif kind == "replace":
                if not op.get("find"):
                    raise PlanError(f"{self._name(op)}: пустое «find»")
                if "repl" not in op:
                    raise PlanError(f"{self._name(op)}: нет «repl»")
                self._idx(op, "at", False)
            elif kind == "insert_toc":
                self._idx(op, "before")
            elif kind == "page_break":
                self._idx(op, "before")
            elif kind == "move":
                a = self._idx(op, "from")
                b = self._idx(op, "to", False) or a
                anchor = self._idx(op, "after", False) or self._idx(op, "before", False)
                if anchor is None:
                    raise PlanError(f"{self._name(op)}: нужен «after» или «before»")
                if a <= anchor <= b:
                    raise PlanError(f"{self._name(op)}: якорь внутри переносимого фрагмента")
            else:
                self._idx(op, "at")
                if kind == "heading" and op.get("level") not in (1, 2, 3):
                    raise PlanError(f"{self._name(op)}: «level» - 1, 2 или 3")
                if kind in ("set_text", "insert_after", "insert_before", "strip_label") and not isinstance(op.get("text"), str):
                    raise PlanError(f"{self._name(op)}: нет «text»")
        # правка абзаца, который удаляется другой операцией, - план противоречив
        for op in ops:
            if op["op"] in ("delete",):
                continue
            targets = [op.get(k) for k in ("at", "before", "after") if isinstance(op.get(k), int)]
            if op["op"] == "move":
                targets += list(range(op["from"], (op.get("to") or op["from"]) + 1))
            for t in targets:
                if t in deleted and deleted[t] != op["_n"]:
                    raise PlanError(f"{self._name(op)}: абзац {t} удаляет операция {deleted[t]} - уберите одну из них")
        pending = [op for op in ops if op.get("confirm")]
        if pending and not self.confirmed:
            lines = [f"  {op['_n']}. {op['op']} {self._where(op)}: {op.get('why', '')[:150]}" for op in pending]
            raise PlanError("правки содержания ждут согласия пользователя (confirm: true):\n" + "\n".join(lines) +
                            "\nПокажите их пользователю одним сообщением. Отклонённые удалите из плана, затем запустите "
                            "с --confirmed")
        return ops

    @staticmethod
    def _where(op):
        if "from" in op:
            return f"абз. {op['from']}-{op.get('to', op['from'])}"
        for k in ("at", "before", "after"):
            if k in op:
                return f"абз. {op[k]}"
        return "весь документ"

    # --------------------------------------------------------------- операции --
    def P(self, idx) -> Paragraph:
        return Paragraph(self.el[idx], self.doc._body)

    def _range(self, a: int, b: int) -> list:
        """Элементы тела от абзаца a до абзаца b включительно (с таблицами между ними)."""
        first, last = self.el[a], self.el[b]
        out, cur = [], first
        while cur is not None:
            out.append(cur)
            if cur is last:
                break
            cur = cur.getnext()
        if not out or out[-1] is not last:
            raise PlanError(f"абз. {a}-{b}: не удалось выделить фрагмент (абзацы в разных ячейках?)")
        return out

    def op_delete(self, op):
        a = op.get("from") or op["at"]
        b = op.get("to") or a
        els = self._range(a, b)
        pics = sum(1 for e in els if e.tag == qn("w:p") and e.find(".//" + qn("w:drawing")) is not None)
        tbls = sum(1 for e in els if e.tag == qn("w:tbl"))
        for e in els:
            _remove_element(e)
        return f"удалены абз. {a}-{b} ({len(els)} элементов" + (f", рисунков {pics}" if pics else "") + \
            (f", таблиц {tbls}" if tbls else "") + ")"

    def op_heading(self, op):
        p = self.P(op["at"])
        lvl = op["level"]
        p.style = self.doc.styles[f"Heading {lvl}"]
        _ppr_drop(p, "numPr", "outlineLvl")
        if op.get("text"):
            _set_text(p, op["text"].strip())
        return f"абз. {op['at']}: заголовок уровня {lvl} «{di.para_text(p).strip()[:60]}»"

    def op_structural(self, op):
        p = self.P(op["at"])
        p.style = self.doc.styles["Heading 1"]
        _ppr_drop(p, "numPr", "outlineLvl")
        text = (op.get("text") or di.para_text(p)).strip().rstrip(".").upper()
        _set_text(p, text)
        return f"абз. {op['at']}: структурный элемент «{text}»"

    def op_body(self, op):
        p = self.P(op["at"])
        p.style = self.doc.styles["Normal"]
        _ppr_drop(p, "numPr", "outlineLvl")
        return f"абз. {op['at']}: стиль заголовка снят"

    def op_merge_into_heading(self, op):
        p = self.P(op["at"])
        sep = op.get("sep", ". ")
        parts = [di.para_text(p).strip().rstrip(".")]
        for k in op["with"]:
            q = self.P(k)
            t = di.para_text(q).strip().rstrip(".")
            if t:
                parts.append(t)
            _remove_element(q._p)
        text = sep.join(parts)
        _set_text(p, text)
        return f"абз. {op['at']}: к заголовку присоединены абз. {', '.join(map(str, op['with']))} -> «{text[:80]}»"

    def op_set_text(self, op):
        p = self.P(op["at"])
        old = di.para_text(p).strip()
        _set_text(p, op["text"])
        return f"абз. {op['at']}: «{old[:40]}» -> «{op['text'][:60]}»"

    def op_replace(self, op):
        cnt = int(op.get("count") or 0)
        if op.get("at"):
            n = de._replace_in_paragraph(self.P(op["at"]), op["find"], op["repl"], cnt)
        else:
            n = de.replace_text(self.doc, op["find"], op["repl"], cnt)
        if not n:
            self.warn.append(f"операция {op['_n']}: «{op['find'][:40]}» не найдено")
        return f"замена «{op['find'][:30]}» -> «{op['repl'][:30]}»: {n}"

    def op_strip_label(self, op):
        p = self.P(op["at"])
        n = de._replace_in_paragraph(p, op["text"], "", 1)
        if not n:
            self.warn.append(f"операция {op['_n']}: подпись «{op['text'][:30]}» не найдена в абз. {op['at']}")
            return f"абз. {op['at']}: подпись не найдена"
        for r in p.runs:      # первая буква оставшегося текста - прописная
            t = r.text
            if t.strip():
                k = len(t) - len(t.lstrip())
                r.text = t[:k] + t[k].upper() + t[k + 1:]
                break
        return f"абз. {op['at']}: убрана подпись «{op['text'].strip()[:40]}»"

    def op_insert_toc(self, op):
        anchor = self.P(op["before"])
        q = de.insert_paragraph_before(anchor, "СОДЕРЖАНИЕ", like=anchor)
        q.style = self.doc.styles["Normal"]
        _ppr_drop(q, "numPr", "outlineLvl")
        q.paragraph_format.page_break_before = True
        return f"перед абз. {op['before']} вставлен заголовок «СОДЕРЖАНИЕ» (содержание соберёт исправитель)"

    def op_insert_after(self, op, before=False):
        anchor = self.P(op["at"])
        like = anchor
        if not anchor.text.strip():
            like = None
        fn = de.insert_paragraph_before if before else de.insert_paragraph_after
        q = fn(anchor, op["text"], like=like)
        # новый абзац - копия свойств соседнего, но без рисунка и номера списка
        _ppr_drop(q, "numPr", "outlineLvl")
        if op.get("style"):
            q.style = self.doc.styles[op["style"]]
        elif anchor.style is not None and anchor.style.name.lower().startswith(("heading", "заголовок")):
            q.style = self.doc.styles["Normal"]
        return f"{'перед' if before else 'после'} абз. {op['at']} вставлено «{op['text'][:60]}»"

    def op_move(self, op):
        a, b = op["from"], op.get("to") or op["from"]
        els = self._range(a, b)
        if op.get("after"):
            anchor = self.el[op["after"]]
            for e in reversed(els):
                anchor.addnext(e)
            where = f"после абз. {op['after']}"
        else:
            anchor = self.el[op["before"]]
            for e in els:
                anchor.addprevious(e)
            where = f"перед абз. {op['before']}"
        return f"абз. {a}-{b} перенесены {where}"

    def op_page_break(self, op):
        p = self.P(op["before"])
        p.paragraph_format.page_break_before = True
        return f"абз. {op['before']} - с новой страницы"

    def run(self, out: str | None, dry: bool = False) -> list[str]:
        ops = self.check()
        ensure_heading_styles(self.doc)
        for op in ops:
            fn = getattr(self, "op_" + op["op"], None)
            if op["op"] == "insert_before":
                msg = self.op_insert_after(op, before=True)
            else:
                msg = fn(op)
            self.log.append(f"{op['_n']}. {msg}")
        if out and not dry:
            self.doc.save(out)
        return self.log


def main(argv=None) -> int:
    from cli_util import utf8_console
    utf8_console()
    ap = argparse.ArgumentParser(description="Структурные правки .docx по плану (до исправителя)")
    ap.add_argument("docx")
    ap.add_argument("plan")
    ap.add_argument("out", nargs="?")
    ap.add_argument("--confirmed", action="store_true", help="пользователь согласовал правки с confirm: true")
    ap.add_argument("--dry-run", action="store_true", help="только проверить план")
    a = ap.parse_args(argv)
    if not a.out and not a.dry_run:
        ap.error("укажите файл результата или --dry-run")
    if a.out and os.path.abspath(a.out) == os.path.abspath(a.docx):
        ap.error("результат пишется в НОВЫЙ файл - укажите другое имя")
    with open(a.plan, encoding="utf-8") as f:
        plan = json.load(f)
    try:
        pl = Plan(a.docx, plan, confirmed=a.confirmed)
        log = pl.run(a.out, dry=a.dry_run)
    except PlanError as e:
        print(f"План не применён: {e}")
        return 2
    print("\n".join(log) if log else "операций нет")
    for w in pl.warn:
        print(f"Внимание: {w}")
    if a.dry_run:
        print("Проверка плана: ошибок нет (файл не записан)")
    else:
        std = plan.get("standard", "7.32")
        print(f"\nГотово: {a.out}\nДальше: python scripts/gost_fixer.py \"{a.out}\" результат.docx -s {std}"
              + (" --keep-named" if plan.get("keep_named") else ""))
    return 0


if __name__ == "__main__":
    sys.exit(main())
