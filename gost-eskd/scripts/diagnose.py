#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Диагностика готового .docx перед приведением к ГОСТ: что исправитель сделает сам, а что требует
решения (структура и содержание). Пишет черновик плана правок для apply_plan.py.

    python diagnose.py in.docx [--plan plan.json] [-s 7.32] [--json]

Находит: формат страницы и поля, границы титульного листа, состояние содержания, заголовки стилями,
строки, похожие на заголовки, но набранные обычным текстом («Этап 1. …», «Вывод», полужирные строки,
«1.2 Название»), подзаголовки под заголовком (тема работы), повторно вставленные фрагменты, подписи
рисунков и таблиц (опечатки, нумерация заново), рисунки без подписи, стили символов с другим шрифтом,
пустые строки. Номера абзацев («абз. N») - те же, что в docx_inspect.py и в плане правок.
"""
from __future__ import annotations

import argparse
import json
import os
import re
import sys
from collections import Counter, defaultdict

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

from docx import Document  # noqa: E402
from docx.oxml.ns import qn  # noqa: E402

import docx_inspect as di  # noqa: E402

PAGE_SIZES = {(210, 297): "A4", (215.9, 279.4): "Letter", (148, 210): "A5", (297, 420): "A3"}
STRUCT_UPPER = {"ВВЕДЕНИЕ", "ЗАКЛЮЧЕНИЕ", "СОДЕРЖАНИЕ", "РЕФЕРАТ", "АННОТАЦИЯ", "СПИСОК ИСПОЛЬЗОВАННЫХ ИСТОЧНИКОВ",
                "СПИСОК ЛИТЕРАТУРЫ", "СПИСОК ИСПОЛЬЗОВАННОЙ ЛИТЕРАТУРЫ", "ТЕРМИНЫ И ОПРЕДЕЛЕНИЯ",
                "ПЕРЕЧЕНЬ СОКРАЩЕНИЙ И ОБОЗНАЧЕНИЙ", "БИБЛИОГРАФИЧЕСКИЙ СПИСОК"}
RE_STAGE = re.compile(r"^\s*(?:этап|шаг|задание|часть)\s*№?\s*(\d+)\s*[.:)—–-]?\s*(.*)$", re.I)
RE_LABWORK = re.compile(r"^\s*(?:лабораторная|практическая|контрольная|самостоятельная)\s+работа\s*№?\s*(\d+)", re.I)
RE_CONCL = re.compile(r"^\s*(?:вывод|выводы|вывод по работе|выводы по работе|заключение по работе)\s*$", re.I)


def _norm(t: str) -> str:
    return re.sub(r"\s+", " ", t.replace(" ", " ")).strip().lower().replace("ё", "е")


def fingerprint(infos) -> str:
    """Отпечаток текста абзацев: план правок применим только к тому файлу, для которого составлен."""
    import hashlib
    return hashlib.sha1("\n".join(i.text for i in infos).encode("utf-8")).hexdigest()[:16]


def page_name(w, h) -> str:
    for (a, b), name in PAGE_SIZES.items():
        if w and h and abs(min(w, h) - a) < 1.5 and abs(max(w, h) - b) < 1.5:
            return name
    return f"{w}×{h} мм"


class Diagnosis:
    def __init__(self, path: str, standard: str = "7.32", keep_named: bool = False):
        self.path = path
        self.std = standard
        self.keep_named = keep_named
        self.doc = Document(path)
        self.infos = di.classify_document(self.doc)
        self.by_index = {i.index: i for i in self.infos}
        self.ops: list[dict] = []
        self.facts: list[str] = []      # что исправитель сделает сам
        self.decisions: list[str] = []  # что требует решения
        self.notes: list[str] = []

    # ------------------------------------------------------------------ помощники --
    def nonempty(self):
        return [i for i in self.infos if i.text.strip() or i.has_drawing]

    def next_nonempty(self, pi):
        k = self.infos.index(pi) + 1
        while k < len(self.infos) and not (self.infos[k].text.strip() or self.infos[k].has_drawing):
            k += 1
        return self.infos[k] if k < len(self.infos) else None

    def prev_nonempty(self, pi):
        k = self.infos.index(pi) - 1
        while k >= 0 and not (self.infos[k].text.strip() or self.infos[k].has_drawing):
            k -= 1
        return self.infos[k] if k >= 0 else None

    # ---------------------------------------------------------------------- шаги --
    def run(self):
        self.check_page()
        self.check_title()
        dups = self.check_duplicates()
        self.check_headings(dups)
        self.check_toc()
        self.check_captions()
        self.check_char_styles()
        self.check_misc()
        return self

    def check_page(self):
        try:
            from gost_profiles import get_profile
            from gost_fixer import Fixer
            frame = self.std == "2.105" and any(Fixer._section_has_frame(sec) for sec in self.doc.sections)
            if frame:
                self.facts.append("рамка ЕСКД с основной надписью найдена - сохранится в своих разделах, поля - внутри "
                                  "рамки (исправитель)")
            pg = get_profile(self.std, {"frame": True} if frame else None)["page"]
            want = [pg[k] for k in ("margin_left_mm", "margin_right_mm", "margin_top_mm", "margin_bottom_mm")]
        except Exception:
            want = None
        for s in di.section_info(self.doc):
            name = page_name(s["width_mm"], s["height_mm"])
            have = [s["left_mm"], s["right_mm"], s["top_mm"], s["bottom_mm"]]
            margins = "/".join(f"{x:g}" if x is not None else "?" for x in have)
            if name != "A4":
                self.facts.append(f"раздел {s['index'] + 1}: формат {name} -> A4 (исправитель)")
            if s["orientation"] == "landscape":
                self.notes.append(f"раздел {s['index'] + 1} альбомный - поля в нём исправитель не трогает")
            elif want is None or any(h is None or abs(h - w) > 0.6 for h, w in zip(have, want)):
                target = "/".join(f"{w:g}" for w in want) if want else f"по профилю {self.std}"
                self.facts.append(f"раздел {s['index'] + 1}: поля л/п/в/н {margins} мм -> {target} мм (исправитель)")

    def check_title(self):
        zone = [i for i in self.infos if i.extra.get("title_page")]
        if zone:
            self.title_end = zone[-1].index
            empties = sum(1 for i in zone if i.kind == "empty")
            self.facts.append(f"титульный лист: абз. {zone[0].index}-{zone[-1].index}; вёрстка сохраняется, пустые строки "
                              f"({empties}) станут интервалами, шрифт - по профилю (исправитель)")
            for i in zone:
                if re.search(r"\b[А-ЯЁ][а-яё]+[аеиоуыэюя][аеиоуыэюя]?\s[А-ЯЁ]\.\s?[А-ЯЁ]\.", i.text):
                    pass
        else:
            self.title_end = 0
            self.decisions.append("титульный лист не распознан (нет разрыва страницы или заголовка после него): "
                                  "если титул есть, поставьте после него разрыв страницы (или поручите это плану)")

    def check_duplicates(self):
        """Повторно вставленные фрагменты: последовательности одинаковых абзацев (с рисунками)."""
        seq = []
        for i in self.infos:
            if i.extra.get("title_page"):
                continue
            if i.kind == "empty" and not i.has_drawing:
                continue
            sig = _norm(i.text) if i.text.strip() else "[рисунок]"
            seq.append((i.index, sig, len(i.text)))
        pos = defaultdict(list)
        for k, (_, sig, _) in enumerate(seq):
            pos[sig].append(k)
        found = []
        covered = set()
        for k in range(len(seq)):
            if k in covered:
                continue
            for k2 in pos[seq[k][1]]:
                if k2 <= k or k2 in covered:
                    continue
                n = 0
                while k + n < k2 and k2 + n < len(seq) and seq[k + n][1] == seq[k2 + n][1]:
                    n += 1
                chars = sum(seq[k + x][2] for x in range(n))
                if n >= 3 and chars >= 200:
                    found.append((k, k2, n, chars))
                    covered.update(range(k, k + n))
                    covered.update(range(k2, k2 + n))
                    break
        dups = []
        for k, k2, n, chars in found:
            a0, a1 = seq[k][0], seq[k + n - 1][0]
            b0, b1 = seq[k2][0], seq[k2 + n - 1][0]
            pa, pb = self.by_index[a0], self.by_index[b0]
            # оставляем копию, оформленную лучше (заголовок стилем), иначе - первую
            a_styled = pa.kind in ("heading", "heading_struct")
            b_styled = pb.kind in ("heading", "heading_struct")
            delete_first = b_styled and not a_styled
            d0, d1 = (a0, a1) if delete_first else (b0, b1)
            keep = (b0, b1) if delete_first else (a0, a1)
            # пустые строки сразу за удаляемым фрагментом - тоже
            nxt = d1 + 1
            while nxt in self.by_index and self.by_index[nxt].kind == "empty":
                d1 = nxt
                nxt += 1
            pics = sum(1 for x in range(d0, d1 + 1) if x in self.by_index and self.by_index[x].has_drawing)
            preview = [self.by_index[x].text[:70] for x in range(d0, d1 + 1)
                       if x in self.by_index and self.by_index[x].text.strip()][:3]
            self.ops.append({"op": "delete", "from": d0, "to": d1, "confirm": True,
                             "why": f"повтор: абз. {a0}-{a1} совпадают с абз. {b0}-{b1} ({n} абз., {chars} знаков, "
                                    f"рисунков {pics}); остаётся копия абз. {keep[0]}-{keep[1]}"
                                    + (" (она оформлена заголовком)" if delete_first else ""),
                             "preview": preview})
            self.decisions.append(f"фрагмент вставлен дважды: абз. {a0}-{a1} = абз. {b0}-{b1} - удалить копию "
                                  f"абз. {d0}-{d1}? (в плане: delete, нужно подтверждение)")
            dups.append((d0, d1))
        return dups

    def _in_deleted(self, idx, dups):
        return any(a <= idx <= b for a, b in dups)

    def check_headings(self, dups):
        heads = [i for i in self.infos if i.kind in ("heading", "heading_struct", "appendix_head")
                 and not i.extra.get("title_page")]
        self.styled_heads = heads
        cands = []
        for pi in self.infos:
            if pi.extra.get("title_page") or pi.kind not in ("body", "numbered_item") or pi.has_drawing:
                continue
            if self._in_deleted(pi.index, dups):
                continue
            t = pi.text.strip()
            if not t or len(t) > 160 or t.endswith((":", ";", ",")) or "\n" in t:
                continue
            nxt = self.next_nonempty(pi)
            if nxt is None or nxt.kind in ("heading", "heading_struct", "appendix_head"):
                follow_ok = nxt is not None
            else:
                follow_ok = nxt.kind in ("body", "list_item", "numbered_item", "figure", "caption_tbl", "formula") \
                    or nxt.has_drawing
            fs = di.paragraph_font_summary(self.doc, pi.paragraph)
            al = di.eff_alignment(self.doc, pi.paragraph)
            reason, level, text = None, None, t.rstrip(".")
            m_lab = RE_LABWORK.match(t)
            m_stage = RE_STAGE.match(t)
            m_num = di.RE_HNUM.match(t)
            if t.upper().rstrip(". ") in STRUCT_UPPER:
                reason, level, text = "название структурного элемента", 0, t.upper().rstrip(". ")
            elif m_lab:
                reason, level = "«… работа № N»", 1
            elif m_stage and follow_ok and not t.endswith("."):
                reason, level = "«Этап/Шаг/Задание N»", 2
            elif RE_CONCL.match(t):
                reason, level = "«Вывод(ы)»", 2
            elif m_num and len(t) < 120 and not t.endswith(".") and follow_ok and (fs["bold_frac"] > 0.5 or al == "center"
                                                                                   or len(t) < 80):
                reason, level = "номер раздела в тексте", m_num.group(1).count(".") + 1
            elif fs["bold_frac"] > 0.8 and len(t) < 120 and follow_ok and not t.endswith("."):
                reason, level = "полужирная строка перед текстом", None
            elif al == "center" and len(t) < 100 and follow_ok and not t.endswith(".") and pi.kind == "body":
                prev = self.prev_nonempty(pi)
                if prev is not None and prev.kind not in ("heading", "heading_struct") and not prev.has_drawing:
                    reason, level = "строка по центру перед текстом", None
            if reason:
                cands.append((pi, reason, level, text))
        # уровни: внутри «работы № N» этапы - второй уровень; прочие - по соседям
        last_l1 = None
        self.cand_heads = []
        all_heads = sorted([(h.index, "styled", h) for h in heads] + [(c[0].index, "cand", c) for c in cands])
        for _, kind, obj in all_heads:
            if kind == "styled":
                if obj.kind == "heading" and (obj.level or 1) == 1:
                    last_l1 = obj
                continue
            pi, reason, level, text = obj
            if level is None:
                level = 2 if last_l1 is not None else 1
            if level == 1:
                last_l1 = pi
            self.cand_heads.append((pi, reason, level, text))
        # подзаголовки темы: строки по центру сразу под заголовком (стилем или кандидатом)
        merges = {}
        for h in [x for x in heads if x.kind == "heading"] + [c[0] for c in self.cand_heads if c[2] == 1]:
            k = self.infos.index(h) + 1
            subs = []
            while k < len(self.infos) and len(subs) < 3:
                q = self.infos[k]
                if q.kind == "empty":
                    k += 1
                    continue
                if q.kind == "body" and not q.has_drawing and len(q.text) < 200 and \
                        di.eff_alignment(self.doc, q.paragraph) == "center" and not di.RE_FIG.match(q.text):
                    subs.append(q)
                    k += 1
                    continue
                break
            if subs and not self._in_deleted(h.index, dups):
                merges[h.index] = subs
        # строка-тема под заголовком присоединяется к нему - отдельным заголовком её не предлагаем
        sub_idx = {s.index for subs in merges.values() for s in subs}
        self.cand_heads = [c for c in self.cand_heads if c[0].index not in sub_idx]
        # операции
        for pi, reason, level, text in self.cand_heads:
            if level == 0:
                self.ops.append({"op": "structural", "at": pi.index, "text": text,
                                 "why": f"«{pi.text[:60]}» - {reason}, набрано обычным текстом"})
                continue
            new = text
            m_stage = RE_STAGE.match(text)
            if m_stage and m_stage.group(2) and not self.keep_named:
                new = m_stage.group(2).strip().rstrip(".")   # «Этап 1. Создание …» -> «Создание …» (номер ставит Word)
            if RE_CONCL.match(text):
                new = text.strip().rstrip(".").capitalize()
            m_num = di.RE_HNUM.match(text)
            op = {"op": "heading", "at": pi.index, "level": level,
                  "why": f"«{pi.text[:60]}» - {reason}, набрано обычным текстом"}
            if new != pi.text.strip() and not m_num:
                op["text"] = new
                op["confirm"] = True
            self.ops.append(op)
        for hidx, subs in merges.items():
            self.ops.append({"op": "merge_into_heading", "at": hidx, "with": [s.index for s in subs], "sep": ". ",
                             "why": "строки по центру под заголовком - продолжение названия (тема работы)",
                             "preview": [s.text[:70] for s in subs], "confirm": True})
        # заголовки «Лабораторная работа № N» стилем: нумерация разделов по ГОСТ
        named = [h for h in heads if h.kind == "heading" and di.RE_NAMED_HEADING.match(h.text)]
        named += [c[0] for c in self.cand_heads if di.RE_NAMED_HEADING.match(c[0].text)]
        if named and self.keep_named:
            self.notes.append("режим --keep-named: «Лабораторная работа № N», «Этап N», «Вывод» остаются без автономера, "
                              "обозначения - в тексте (отклонение от ГОСТ 7.32 п. 6.4.1 по требованию методички); "
                              "исправитель запускайте тоже с --keep-named")
        elif named:
            self.decisions.append(
                "заголовки с собственным обозначением («Лабораторная работа № N», «Этап N», «Вывод»): по ГОСТ 7.32 "
                "п. 6.4.1 разделы нумеруют - получится «1 Лабораторная работа № 1 …», «2.1 Создание …» (слово «Этап N.» "
                "уберётся, номер поставит автонумерация). Если методичка требует оставить «Этап 1.» без номеров - "
                "перезапустите diagnose.py с --keep-named и исправитель тоже с --keep-named")
        for h in heads:
            if self.keep_named:
                break
            if h.kind == "heading" and RE_STAGE.match(h.text) and RE_STAGE.match(h.text).group(2):
                st = RE_STAGE.match(h.text)
                self.ops.append({"op": "set_text", "at": h.index, "text": st.group(2).strip().rstrip("."), "confirm": True,
                                 "why": f"«{h.text[:50]}»: номер подраздела поставит автонумерация - «Этап N.» лишнее"})
        if self.cand_heads:
            self.decisions.append(f"строк, похожих на заголовки, но набранных обычным текстом: {len(self.cand_heads)} "
                                  "(в плане: heading/structural) - проверьте уровни")
        if not heads and not self.cand_heads:
            self.decisions.append("в документе нет ни одного заголовка - содержание собрать не из чего; разметьте "
                                  "разделы в плане (heading) или отдельной правкой")
        self._check_orphans(heads, dups)

    def _check_orphans(self, heads, dups):
        """Текст между титулом (или содержанием) и первым заголовком - вне разделов («Цель работы: …»)."""
        firsts = [h.index for h in heads if h.kind in ("heading", "heading_struct")
                  and di.unspace(h.text).upper().rstrip(". ") not in ("СОДЕРЖАНИЕ", "ОГЛАВЛЕНИЕ")]
        firsts += [c[0].index for c in self.cand_heads]
        if not firsts:
            return
        first = min(firsts)
        orphans = [i for i in self.infos if i.index < first and not i.extra.get("title_page")
                   and i.kind in ("body", "list_item", "numbered_item") and i.text.strip() and not self._in_deleted(i.index, dups)]
        if not orphans:
            return
        o = orphans[0]
        m = re.match(r"^\s*(Цель(?: работы)?|Задание|Тема(?: работы)?|Вариант(?: №\s*\d+)?)\s*[:.—–-]\s*(\S.*)$", o.text, re.S)
        if m:
            label = m.group(1).strip()
            label = label[0].upper() + label[1:]
            self.ops.append({"op": "insert_before", "at": o.index, "text": label, "style": "Heading 1", "confirm": True,
                             "why": f"«{o.text[:50]}» стоит вне разделов (до первого заголовка): сделать раздел «{label}»"})
            self.ops.append({"op": "strip_label", "at": o.index, "text": o.text[:m.start(2)], "confirm": True,
                             "why": f"подпись «{label}:» уйдёт в заголовок раздела, текст начнётся с прописной"})
        self.decisions.append(f"текст вне разделов между титулом и первым заголовком: абз. "
                              f"{', '.join(str(i.index) for i in orphans[:5])} («{o.text[:50]}») - по ГОСТ 7.32 текст "
                              "основной части делят на разделы: сделать его разделом" +
                              (f" «{m.group(1)}» (в плане: insert_before + strip_label)" if m else " (heading/insert_before в плане)")
                              + " или перенести во введение?")

    def check_toc(self):
        toc_title = [i for i in self.infos if i.kind == "heading_struct"
                     and di.unspace(i.text).upper().rstrip(". ") in ("СОДЕРЖАНИЕ", "ОГЛАВЛЕНИЕ")]
        has_field = di.has_toc_field(self.doc)
        entries = [i for i in self.infos if i.kind == "toc" and i.text.strip()]
        n_heads = len(self.styled_heads) + len(self.cand_heads)
        if toc_title:
            t = toc_title[0]
            self.facts.append(f"содержание: абз. {t.index}, строк {len(entries)}, {'поле Word' if has_field else 'набрано вручную'}"
                              " -> будет пересобрано по заголовкам с номерами страниц (исправитель)")
            if di.unspace(t.text) != t.text or t.text.strip().upper().startswith("ОГЛАВ"):
                self.facts.append(f"«{t.text.strip()}» -> «СОДЕРЖАНИЕ» (исправитель)")
        elif n_heads >= 3:
            # содержание - сразу после титула (перед текстом вне разделов, если он есть)
            first = None
            for i in self.infos:
                if i.index > getattr(self, "title_end", 0) and (i.text.strip() or i.has_drawing) \
                        and not i.extra.get("title_page"):
                    first = i
                    break
            if first is not None:
                self.ops.insert(0, {"op": "insert_toc", "before": first.index,   # первым: до вставок перед тем же абзацем
                                 "why": f"содержания нет, а заголовков {n_heads}: ГОСТ 7.32 п. 5.4 (не нужно только для "
                                        "отчёта до 10 страниц)"})
                self.decisions.append("содержания нет - вставить автоматическое (в плане: insert_toc)?")

    def check_captions(self):
        figs = [i for i in self.infos if i.kind == "caption_fig"]
        tbls = [i for i in self.infos if i.kind == "caption_tbl"]
        typos = [i for i in figs if i.extra.get("typo")]
        for i in typos:
            self.facts.append(f"абз. {i.index}: «{i.extra['typo']}» -> «Рисунок» (исправитель)")
        for name, caps in (("рисунков", figs), ("таблиц", tbls)):
            nums = [c.number for c in caps if c.number and re.fullmatch(r"\d+", c.number)]
            if nums and [int(x) for x in nums] != list(range(1, len(nums) + 1)):
                self.facts.append(f"нумерация {name} не сквозная ({', '.join(nums[:12])}) -> исправитель перенумерует, если "
                                  "в тексте нет ссылок на номера; иначе - вручную")
        drawings = [i for i in self.infos if i.has_drawing and not i.extra.get("title_page") and i.kind != "figure_title"]
        no_cap = []
        for d in drawings:
            k = self.infos.index(d)
            ok = False
            for q in self.infos[k + 1:k + 4]:
                if q.kind == "caption_fig":
                    ok = True
                    break
                if q.kind not in ("empty",) and not (q.kind == "body" and len(q.text) < 300):
                    break
            back = self.infos[k - 1] if k else None
            if not ok and back is not None and back.kind == "caption_fig":
                self.decisions.append(f"абз. {back.index}: подпись стоит НАД рисунком - исправитель перенесёт её вниз")
                ok = True
            if not ok:
                no_cap.append(d.index)
        if no_cap:
            self.decisions.append(f"рисунки без подписи «Рисунок N — …»: абз. {', '.join(map(str, no_cap[:10]))} - "
                                  "добавьте подписи (в плане: insert_after с текстом «Рисунок N — Название»)")
        body_text = " ".join(i.text for i in self.infos if i.kind not in ("caption_fig", "caption_tbl", "toc"))
        refs = re.findall(r"(?:[Рр]исун\w*|[Рр]ис\.)\s*\d", body_text)
        if figs and not refs:
            self.decisions.append("в тексте нет ссылок на рисунки (ГОСТ 7.32 п. 6.5.1 требует ссылку на каждый): "
                                  "дописать «(рисунок N)» в абзацы перед рисунками - содержательная правка, спросите")

    def check_char_styles(self):
        cnt = Counter()
        names = {}
        for i in self.infos:
            if i.kind == "code" or i.extra.get("title_page"):
                continue
            for r in i.paragraph.runs:
                cs = di.char_style(self.doc, r)
                if cs is None:
                    continue
                cname, csize = di.char_style_font(self.doc, r)
                if cname or csize:
                    cnt[cs.style_id] += 1
                    names[cs.style_id] = f"{cs.name} ({cname or ''} {csize or ''} пт)".replace("  ", " ")
        for sid, n in cnt.items():
            self.facts.append(f"стиль символов {names[sid]} в {n} фрагментах текста -> снимается, шрифт основной (исправитель)")

    def check_misc(self):
        empties = sum(1 for i in self.infos if i.kind == "empty" and not i.extra.get("title_page"))
        if empties:
            self.facts.append(f"пустых абзацев вне титула: {empties} -> удаляются (исправитель)")
        lists = sum(1 for i in self.infos if i.kind == "list_item")
        if lists:
            self.facts.append(f"элементов перечислений: {lists} -> маркер и знаки препинания по профилю (исправитель)")
        if di.count_tracked_changes(self.doc):
            self.decisions.append("в документе есть непринятые исправления рецензирования - принять? (docx_edit.accept_all_changes)")
        if di.has_comments(self.doc):
            self.decisions.append("в документе есть примечания рецензентов - удалить? (docx_edit.remove_comments)")
        codes = [i for i in self.infos if i.kind == "code"]
        if codes:
            self.notes.append(f"листинги программ (стиль кода): {len(codes)} абз. - не переформатируются")

    # ------------------------------------------------------------------- вывод --
    def plan(self) -> dict:
        return {"source": os.path.abspath(self.path), "standard": self.std, "keep_named": self.keep_named,
                "paragraphs": len(self.infos), "fingerprint": fingerprint(self.infos), "ops": self.ops,
                "help": "Номера абз. - из diagnose.py/docx_inspect.py исходного файла. confirm: true - правка "
                        "содержания: перед применением подтвердите её у пользователя. Удалите ненужные операции, "
                        "поправьте уровни и тексты, затем: python scripts/apply_plan.py исходный.docx план.json "
                        "подготовленный.docx"}

    def report(self) -> str:
        out = [f"Документ: {os.path.basename(self.path)} - абзацев {len(self.infos)}, таблиц {len(self.doc.tables)}, "
               f"рисунков {sum(1 for i in self.infos if i.has_drawing)}, разделов Word {len(self.doc.sections)}"]
        if self.styled_heads:
            out.append("Заголовки стилями:")
            for h in self.styled_heads[:40]:
                lvl = "С" if h.kind == "heading_struct" else ("П" if h.kind == "appendix_head" else h.level)
                out.append(f"  абз. {h.index} [{lvl}] {h.text[:90]}")
        if self.cand_heads:
            out.append("Похоже на заголовки, но набрано обычным текстом:")
            for pi, reason, level, _ in self.cand_heads:
                out.append(f"  абз. {pi.index} [уровень {level or 'С'}] {pi.text[:80]}  ({reason})")
        out.append("Сделает исправитель (gost_fixer.py) сам:")
        out += [f"  - {x}" for x in self.facts] or ["  - ничего особенного"]
        out.append("Нужно решение (план правок / вопрос пользователю):")
        out += [f"  - {x}" for x in self.decisions] or ["  - ничего: можно сразу запускать исправитель"]
        if self.notes:
            out.append("Заметки:")
            out += [f"  - {x}" for x in self.notes]
        if self.ops:
            out.append(f"Черновик плана: операций {len(self.ops)}, из них требуют подтверждения "
                       f"{sum(1 for o in self.ops if o.get('confirm'))}")
            for o in self.ops:
                where = f"абз. {o.get('at', o.get('from', o.get('before')))}" + (f"-{o['to']}" if 'to' in o else "")
                extra = f" -> «{o['text'][:60]}»" if o.get("text") else ""
                lvl = f" уровень {o['level']}" if o.get("level") else ""
                out.append(f"  {o['op']}{lvl} {where}{extra}{' [подтвердить]' if o.get('confirm') else ''}: {o['why'][:120]}")
        return "\n".join(out)


def main(argv=None) -> int:
    from cli_util import utf8_console
    utf8_console()
    ap = argparse.ArgumentParser(description="Диагностика .docx перед приведением к ГОСТ (черновик плана правок)")
    ap.add_argument("docx")
    ap.add_argument("--plan", help="записать черновик плана правок (JSON)")
    ap.add_argument("--standard", "-s", default="7.32")
    ap.add_argument("--json", action="store_true", help="вывести всё в JSON")
    ap.add_argument("--keep-named", action="store_true",
                    help="методичка требует «Лабораторная работа № N», «Этап N» без номеров разделов")
    a = ap.parse_args(argv)
    dg = Diagnosis(a.docx, a.standard, keep_named=a.keep_named).run()
    if a.plan:
        with open(a.plan, "w", encoding="utf-8") as f:
            json.dump(dg.plan(), f, ensure_ascii=False, indent=2)
    if a.json:
        print(json.dumps({"facts": dg.facts, "decisions": dg.decisions, "notes": dg.notes, "plan": dg.plan()},
                         ensure_ascii=False, indent=2))
    else:
        print(dg.report())
        if a.plan:
            print(f"\nЧерновик плана записан: {a.plan}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
