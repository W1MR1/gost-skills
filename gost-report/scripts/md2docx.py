#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Сборка .docx по ГОСТ из Markdown: нейросеть пишет текст, оформление делает скрипт.

    python md2docx.py work.md [--out work.docx] [--templates DIR] [--no-render] [--no-check]

Шапка файла (YAML между строками «---») задаёт стандарт, титульный лист, содержание и параметры;
тело - обычный Markdown с соглашениями из references/markdown.md (заголовки #/##/###, рисунки ![…](…),
таблицы с подписью «Таблица: …», формулы $$…$$ с расшифровкой «где …», листинги, сноски [^1],
ссылки на источники [@ключ], на рисунки/таблицы/формулы @fig:ключ, @tbl:ключ, @eq:ключ).
Номера разделов, рисунков, таблиц, формул и источников, содержание с номерами страниц, «Продолжение
таблицы», титул - делает сборка. После сборки файл проверяется валидатором.
"""
from __future__ import annotations

import argparse
import os
import re
import sys

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

import ooxml as ox  # noqa: E402
from front_matter import FrontMatterError, split_front_matter  # noqa: E402

# ----------------------------------------------------------------------------- имена --
def _norm(t: str) -> str:
    t = re.sub(r"\s+", " ", t.replace("ё", "е").replace("Ё", "Е")).strip().upper()
    return t.rstrip(".:;")


STRUCT = {  # нормализованное имя заголовка -> вид раздела
    "СОДЕРЖАНИЕ": "toc", "ОГЛАВЛЕНИЕ": "toc",
    "РЕФЕРАТ": "abstract", "АННОТАЦИЯ": "annotation",
    "СПИСОК ИСПОЛНИТЕЛЕЙ": "performers",
    "ТЕРМИНЫ И ОПРЕДЕЛЕНИЯ": "terms", "ОПРЕДЕЛЕНИЯ": "terms",
    "ПЕРЕЧЕНЬ СОКРАЩЕНИЙ И ОБОЗНАЧЕНИЙ": "abbrevs", "ПЕРЕЧЕНЬ СОКРАЩЕНИЙ": "abbrevs",
    "СПИСОК СОКРАЩЕНИЙ": "abbrevs", "ОБОЗНАЧЕНИЯ И СОКРАЩЕНИЯ": "abbrevs",
    "ПЕРЕЧЕНЬ СОКРАЩЕНИЙ, УСЛОВНЫХ ОБОЗНАЧЕНИЙ, СИМВОЛОВ, ЕДИНИЦ И ТЕРМИНОВ": "abbrevs",
    "ОПРЕДЕЛЕНИЯ, ОБОЗНАЧЕНИЯ И СОКРАЩЕНИЯ": "abbrevs",
    "ВВЕДЕНИЕ": "struct", "ЗАКЛЮЧЕНИЕ": "struct", "ПРЕДИСЛОВИЕ": "struct",
    "СПИСОК ИСПОЛЬЗОВАННЫХ ИСТОЧНИКОВ": "sources", "СПИСОК ЛИТЕРАТУРЫ": "sources",
    "СПИСОК ИСПОЛЬЗОВАННОЙ ЛИТЕРАТУРЫ": "sources", "БИБЛИОГРАФИЧЕСКИЙ СПИСОК": "sources",
    "БИБЛИОГРАФИЯ": "sources", "ЛИТЕРАТУРА": "sources", "СПИСОК ИСТОЧНИКОВ": "sources",
    "ПЕРЕЧЕНЬ ССЫЛОЧНЫХ ДОКУМЕНТОВ": "sources", "ССЫЛОЧНЫЕ НОРМАТИВНЫЕ ДОКУМЕНТЫ": "sources",
    "ЛИСТ РЕГИСТРАЦИИ ИЗМЕНЕНИЙ": "changes",
}
# элементы, которые идут ДО содержания (содержание вставляется после них)
BEFORE_TOC = {"performers", "abstract", "annotation"}
RE_APPENDIX = re.compile(
    r"^(?:ПРИЛОЖЕНИЕ|Приложение|приложение)(?:\s+([A-ZА-ЯЁ]|\d{1,2})(?![\wа-яё]))?\s*"
    r"(?:\((обязательное|рекомендуемое|справочное|информационное)\))?\s*[.:—–-]?\s*(.*)$")
RE_ATTRS = re.compile(r"\s*\{([^{}]*)\}\s*$")
RE_HEADING = re.compile(r"^(#{1,6})\s+(.*?)\s*#*\s*$")
RE_IMAGE = re.compile(r"^!\[(.*?)\]\(\s*(<[^>]+>|[^)\s]+)(?:\s+\"[^\"]*\")?\s*\)\s*(\{[^{}]*\})?\s*$")
RE_LIST = re.compile(r"^(\s*)([-*+•–—]|\d{1,3}[.)]|[а-яё]\)|[a-z]\))\s+(.*)$")
RE_TABLE_CAP = re.compile(r"^(?::\s*)?(?:Таблица|Table)(?:\s+[\dА-ЯA-Z.]*)?\s*[:.—–-]\s*(.+)$")
RE_LISTING_CAP = re.compile(r"^(?:Листинг|Listing)(?:\s+[\dА-ЯA-Z.]*)?\s*[:.—–-]\s*(.+)$")
RE_FOOTDEF = re.compile(r"^\[\^([^\]\s]+)\]:\s*(.*)$")


def parse_attrs(s: str | None) -> dict:
    """«#fig:key width=12 .unnumbered -» -> {"key": "key", "kind": "fig", "width": "12", "unnumbered": True}"""
    out: dict = {}
    if not s:
        return out
    s = s.strip().strip("{}").strip()
    for tok in re.findall(r'[\w.#:-]+="[^"]*"|[\w.#:-]+=\S+|\S+', s):
        if tok.startswith("#"):
            kind, _, key = tok[1:].partition(":")
            if key:
                out["kind"], out["key"] = kind, key
            else:
                out["key"] = kind
        elif tok in ("-", ".unnumbered", ".nonumber"):
            out["unnumbered"] = True
        elif tok.startswith("."):
            out[tok[1:]] = True
        elif "=" in tok:
            k, v = tok.split("=", 1)
            out[k] = v.strip('"')
        else:
            out[tok] = True
    return out


def split_attrs(text: str) -> tuple[str, dict]:
    m = RE_ATTRS.search(text)
    if m and ("#" in m.group(1) or "=" in m.group(1) or m.group(1).strip() in ("-", ".unnumbered")
              or m.group(1).strip().startswith(".")):
        return text[:m.start()].rstrip(), parse_attrs(m.group(1))
    return text, {}


# ------------------------------------------------------------------------- инлайн --
class Inline:
    """Преобразование строки Markdown в разметку генератора: ссылки, сноски, кавычки, тире."""

    def __init__(self, footnotes: dict[str, str], warnings: list[str]):
        self.footnotes = footnotes
        self.used_notes: set[str] = set()
        self.warnings = warnings

    def __call__(self, text: str, line: int = 0) -> str:
        text = text.strip()
        # сноски: [^id] -> {fn:текст}; ^[текст] -> {fn:текст}
        def fn_ref(m):
            fid = m.group(1)
            if fid not in self.footnotes:
                self.warnings.append(f"строка {line}: нет текста сноски [^{fid}]")
                return ""
            self.used_notes.add(fid)
            return "{fn:" + self(self.footnotes[fid], line) + "}"
        text = re.sub(r"\[\^([^\]\s]+)\](?!:)", fn_ref, text)
        text = re.sub(r"\^\[([^\]]+)\]", lambda m: "{fn:" + m.group(1) + "}", text)
        # ссылки на источники: [@a], [@a, с. 15], [@a; @b], [@a; @b, с. 5]
        def cite(m):
            keys, pages = [], None
            for part in m.group(1).split(";"):
                part = part.strip()
                mm = re.match(r"@([\w:.-]+)\s*(?:,\s*(.+))?$", part)
                if not mm:
                    return m.group(0)
                keys.append(mm.group(1))
                if mm.group(2) and pages is None:
                    pages = re.sub(r"^(?:с|стр|p|pp|c)\.?\s*", "", mm.group(2).strip())
            return "{src:" + ",".join(keys) + (f"|{pages}" if pages else "") + "}"
        text = re.sub(r"\[(@[^\[\]]+)\]", cite, text)
        # перекрёстные ссылки @fig:ключ -> {fig:ключ}
        text = re.sub(r"(?<![\w@{])@(fig|tbl|eq|lst|app|sec):([\w.-]*[\w])", r"{\1:\2}", text)
        # ссылки Markdown [текст](url) -> «текст (url)»; голые <url> -> url
        text = re.sub(r"\[([^\]]+)\]\((https?://[^)\s]+)\)",
                      lambda m: m.group(1) if m.group(1).strip() == m.group(2) else f"{m.group(1)} ({m.group(2)})", text)
        text = re.sub(r"<(https?://[^>\s]+)>", r"\1", text)
        # `код` в тексте: по ГОСТ шрифт один - оставляем текст без моноширинного начертания
        text = re.sub(r"`([^`]+)`", r"\1", text)
        # __жирный__ -> **жирный**
        text = re.sub(r"(?<![\w_])__(\S(?:.*?\S)?)__(?![\w_])", r"**\1**", text)
        return typography(text)


def typography(text: str) -> str:
    """Кавычки «ёлочки», тире между словами, многоточие. Не трогает формулы $…$, URL и токены {…}."""
    parts = re.split(r"(\$[^$]+\$|https?://\S+|\{[^{}]*\})", text)
    for i in range(0, len(parts), 2):
        s = parts[i]
        s = re.sub(r'(^|[\s(\[«„—–-])"(?=\S)', r"\1«", s)
        s = re.sub(r'(?<=\S)"', "»", s)
        s = s.replace('"', "»")
        s = re.sub(r"(?<=\S) - (?=\S)", " — ", s)
        s = re.sub(r"(?<=\S) -- (?=\S)", " — ", s)
        s = s.replace("...", "…")
        parts[i] = s
    return "".join(parts)


def split_inline_math(text: str) -> list[tuple[str, str]]:
    """[(«text»|«math», строка)] - формулы $…$ в строке (правило pandoc: после «$» и перед закрывающим
    «$» нет пробела, за закрывающим не цифра)."""
    out, pos = [], 0
    for m in re.finditer(r"(?<![\\$])\$(?=\S)([^$\n]*?\S)\$(?!\d)", text):
        if m.start() > pos:
            out.append(("text", text[pos:m.start()]))
        out.append(("math", m.group(1)))
        pos = m.end()
    if pos < len(text):
        out.append(("text", text[pos:]))
    return out or [("text", "")]


# ------------------------------------------------------------------------- блоки --
class Block:
    __slots__ = ("kind", "data", "line")

    def __init__(self, kind: str, line: int, **data):
        self.kind, self.line, self.data = kind, line, data

    def __repr__(self):
        return f"Block({self.kind}@{self.line}, {self.data!r})"


def parse_blocks(body: str, first_line: int, warnings: list[str]) -> tuple[list[Block], dict[str, str]]:
    lines = body.replace("\r\n", "\n").replace("\t", "    ").split("\n")
    footnotes: dict[str, str] = {}
    keep: list[tuple[int, str]] = []
    k = 0
    while k < len(lines):   # определения сносок [^id]: текст (+ строки продолжения с отступом)
        m = RE_FOOTDEF.match(lines[k])
        if m:
            txt = [m.group(2)]
            k += 1
            while k < len(lines) and lines[k].startswith(("    ", "  ")) and lines[k].strip():
                txt.append(lines[k].strip())
                k += 1
            footnotes[m.group(1)] = " ".join(txt)
            continue
        keep.append((first_line + k, lines[k]))
        k += 1

    blocks: list[Block] = []
    para: list[str] = []
    para_line = 0
    pending_caption: tuple[str, str, dict, int] | None = None   # ("tbl"|"lst", заголовок, атрибуты, строка)

    def flush():
        nonlocal para
        if para:
            text = " ".join(x.strip() for x in para)
            blocks.append(Block("para", para_line, text=text))
            para = []

    i = 0
    n = len(keep)
    while i < n:
        ln, raw = keep[i]
        s = raw.strip()
        if not s:
            flush()
            i += 1
            continue
        # комментарии и директивы
        if s.startswith("<!--"):
            flush()
            j, buf = i, s
            while "-->" not in buf and j + 1 < n:
                j += 1
                buf += " " + keep[j][1].strip()
            d = buf[4:buf.find("-->")].strip().lower()
            if d in ("landscape", "альбомная", "landscape on"):
                blocks.append(Block("landscape", ln, on=True))
            elif d in ("/landscape", "portrait", "книжная", "landscape off", "end landscape"):
                blocks.append(Block("landscape", ln, on=False))
            elif d in ("pagebreak", "newpage", "разрыв страницы"):
                blocks.append(Block("pagebreak", ln))
            i = j + 1
            continue
        if s in ("\\newpage", "\\pagebreak", "\\clearpage"):
            flush()
            blocks.append(Block("pagebreak", ln))
            i += 1
            continue
        # листинг / код
        if s.startswith(("```", "~~~")):
            flush()
            fence = s[:3]
            lang = s[3:].strip()
            code, j = [], i + 1
            while j < n and not keep[j][1].strip().startswith(fence):
                code.append(keep[j][1])
                j += 1
            if j >= n:
                warnings.append(f"строка {ln}: блок кода не закрыт «{fence}»")
            cap = pending_caption if pending_caption and pending_caption[0] == "lst" else None
            pending_caption = None
            if lang.lower() in ("biblio", "sources", "источники"):
                blocks.append(Block("biblio", ln, text="\n".join(code)))
            else:
                blocks.append(Block("code", ln, text="\n".join(code), lang=lang,
                                    caption=cap[1] if cap else None, attrs=cap[2] if cap else {}))
            i = j + 1
            continue
        # формула $$ … $$
        if s.startswith("$$"):
            flush()
            rest = s[2:]
            buf, j = [], i
            if "$$" in rest:
                expr, tail = rest.split("$$", 1)
                buf.append(expr)
            else:
                buf.append(rest)
                j = i + 1
                tail = ""
                while j < n:
                    t = keep[j][1]
                    if "$$" in t:
                        expr, tail = t.split("$$", 1)
                        buf.append(expr)
                        break
                    buf.append(t)
                    j += 1
                if j >= n:
                    warnings.append(f"строка {ln}: формула $$ не закрыта")
            _, attrs = split_attrs(tail) if tail.strip() else ("", {})
            blocks.append(Block("formula", ln, latex="\n".join(x.strip() for x in buf).strip(), attrs=attrs, where=None))
            i = j + 1
            continue
        # заголовок
        m = RE_HEADING.match(s)
        if m and not raw.startswith("    "):
            flush()
            text, attrs = split_attrs(m.group(2))
            blocks.append(Block("heading", ln, level=len(m.group(1)), text=text.strip(), attrs=attrs))
            i += 1
            continue
        # рисунок
        m = RE_IMAGE.match(s)
        if m:
            flush()
            path = m.group(2).strip("<>")
            blocks.append(Block("image", ln, caption=m.group(1).strip(), path=path, attrs=parse_attrs(m.group(3))))
            i += 1
            continue
        # подпись таблицы / листинга перед таблицей / блоком кода
        m_t = RE_TABLE_CAP.match(s)
        m_l = RE_LISTING_CAP.match(s)
        if (m_t or m_l) and not para:
            j = i + 1
            while j < n and not keep[j][1].strip():
                j += 1
            nxt = keep[j][1].strip() if j < n else ""
            if m_t and nxt.startswith("|"):
                text, attrs = split_attrs(m_t.group(1))
                pending_caption = ("tbl", text, attrs, ln)
                i = j
                continue
            if m_l and nxt.startswith(("```", "~~~")):
                text, attrs = split_attrs(m_l.group(1))
                pending_caption = ("lst", text, attrs, ln)
                i = j
                continue
        # таблица
        if s.startswith("|"):
            flush()
            rows_raw, j = [], i
            while j < n and keep[j][1].strip().startswith("|"):
                rows_raw.append(keep[j][1].strip())
                j += 1
            cap = pending_caption if pending_caption and pending_caption[0] == "tbl" else None
            pending_caption = None
            blk = _parse_table(rows_raw, ln, cap, warnings)
            if blk:
                blocks.append(blk)
            i = j
            continue
        # примечание / пример: «> Примечание — …»
        if s.startswith(">"):
            flush()
            quote, j = [], i
            while j < n and keep[j][1].strip().startswith(">"):
                quote.append(keep[j][1].strip()[1:].strip())
                j += 1
            blocks.append(_parse_note(quote, ln))
            i = j
            continue
        # перечисление
        m = RE_LIST.match(raw)
        if m and not para:
            flush()
            items_raw, j = [], i
            while j < n:
                r = keep[j][1]
                if not r.strip():
                    # пустая строка внутри списка допустима, если дальше снова элемент
                    k2 = j + 1
                    while k2 < n and not keep[k2][1].strip():
                        k2 += 1
                    if k2 < n and RE_LIST.match(keep[k2][1]):
                        j = k2
                        continue
                    break
                mm = RE_LIST.match(r)
                if mm:
                    items_raw.append([len(mm.group(1)), mm.group(2), mm.group(3).strip(), keep[j][0]])
                elif items_raw and (r.startswith("  ") or not RE_HEADING.match(r.strip())):
                    if r.strip().startswith(("|", "![", "$$", "```", ">", "#")):
                        break
                    items_raw[-1][2] += " " + r.strip()
                else:
                    break
                j += 1
            blocks.append(_build_list(items_raw, ln))
            i = j
            continue
        # обычный текст
        if not para:
            para_line = ln
        para.append(s)
        i += 1
    flush()

    # «где …» сразу после формулы - расшифровка символов
    out: list[Block] = []
    for b in blocks:
        if b.kind == "para" and out and out[-1].kind == "formula" and out[-1].data["where"] is None \
                and re.match(r"^где\b", b.data["text"]):
            out[-1].data["where"] = parse_where(b.data["text"])
            continue
        if b.kind == "list" and out and out[-1].kind == "formula" and out[-1].data.get("where") == []:
            out[-1].data["where"] = [parse_where_item(t) for t, _ in b.data["items"]]
            continue
        out.append(b)
    # элементы перечисления после вводной фразы с двоеточием - со строчной буквы (7.32 п. 6.4.6, примеры)
    for k, b in enumerate(out):
        if b.kind == "list" and k and out[k - 1].kind == "para" and out[k - 1].data["text"].rstrip().endswith(":"):
            caps = [t for t, _ in b.data["items"] if re.match(r"^[А-ЯЁ][а-яё]", t)]
            if caps:
                warnings.append(f"строка {b.line}: элементы перечисления после двоеточия пишут со строчной буквы "
                                f"(«{caps[0][:40]}») - исправьте в тексте, если это не имя собственное")
    return out, footnotes


def parse_where(text: str) -> list[tuple[str, str]]:
    body = re.sub(r"^где\s*:?\s*", "", text.strip())
    if not body:
        return []    # «где» отдельной строкой, элементы - следующим списком
    items = [x.strip() for x in re.split(r";\s*", body) if x.strip()]
    return [parse_where_item(x) for x in items]


def parse_where_item(x: str) -> tuple[str, str]:
    x = x.strip().rstrip(".;,")
    m = re.match(r"^(\$[^$]+\$|\S+(?:\s\S+)??)\s+[—–-]\s+(.+)$", x)
    if not m:
        return x, ""
    sym = m.group(1).strip()
    if sym.startswith("$") and sym.endswith("$"):
        sym = sym[1:-1]
    return sym, m.group(2).strip()


def _parse_table(rows_raw: list[str], ln: int, cap, warnings) -> Block | None:
    def cells(r):
        r = r.strip()
        if r.startswith("|"):
            r = r[1:]
        if r.endswith("|") and not r.endswith("\\|"):
            r = r[:-1]
        parts = re.split(r"(?<!\\)\|", r)
        return [p.strip().replace("\\|", "|") for p in parts]
    rows = [cells(r) for r in rows_raw]
    sep = None
    for k, r in enumerate(rows):
        if r and all(re.fullmatch(r":?-{2,}:?", c.replace(" ", "")) for c in r if c):
            sep = k
            break
    if sep is None:
        warnings.append(f"строка {ln}: у таблицы нет строки-разделителя «|---|---|» после шапки - первая строка "
                        "считается шапкой")
        sep = 1
        rows.insert(1, ["---"] * len(rows[0]))
    header = rows[:sep]
    aligns = []
    for c in rows[sep]:
        c = c.replace(" ", "")
        aligns.append("center" if c.startswith(":") and c.endswith(":") else "right" if c.endswith(":") else "left")
    body = rows[sep + 1:]
    ncols = max(len(r) for r in rows)
    for r in header + body:
        while len(r) < ncols:
            r.append("")
    while len(aligns) < ncols:
        aligns.append("left")
    caption, attrs = (cap[1], cap[2]) if cap else (None, {})
    if not caption:
        warnings.append(f"строка {ln}: у таблицы нет подписи (строка «Таблица: Название» перед таблицей); "
                        "по ГОСТ 7.32 п. 6.6.3 таблицы нумеруют и называют")
    return Block("table", ln, caption=caption, attrs=attrs, header=header, rows=body, aligns=aligns, note=None)


def _parse_note(quote: list[str], ln: int) -> Block:
    text = " ".join(q for q in quote if q)
    kind = "example" if re.match(r"^Пример", text) else "note"
    text = re.sub(r"^(?:Примечани[ея]|Пример(?:ы)?)\s*[:.—–-]?\s*", "", text)
    # несколько примечаний: «1 …», «2 …» с новой строки
    items = []
    for q in quote:
        q2 = re.sub(r"^(?:Примечани[ея]|Пример(?:ы)?)\s*[:.—–-]?\s*", "", q)
        mm = re.match(r"^(\d+)[.)]?\s+(.+)$", q2)
        if mm:
            items.append(mm.group(2))
        elif items and q2:
            items[-1] += " " + q2
    return Block("note", ln, texts=items if len(items) > 1 else [text], note_kind=kind)


def _build_list(items_raw, ln) -> Block:
    """[[отступ, маркер, текст, строка]] -> Block(list, items=[(текст, вложенные)], kind)"""
    def marker_kind(mk):
        if mk[0].isdigit():
            return "digit"
        if mk[0].isalpha():
            return "letter"
        return "dash"

    def build(start, indent):
        out, k = [], start
        while k < len(items_raw):
            ind, mk, text, _ = items_raw[k]
            if ind < indent:
                break
            if ind > indent:
                k += 1   # лишний отступ без родителя - считаем элементом этого уровня
                continue
            sub, k2 = [], k + 1
            if k2 < len(items_raw) and items_raw[k2][0] > ind:
                sub, k2 = build(k2, items_raw[k2][0])
            out.append((text, sub))
            k = k2
        return out, k
    base = min(x[0] for x in items_raw)
    items, _ = build(0, base)
    kinds = {marker_kind(x[1]) for x in items_raw if x[0] == base}
    return Block("list", ln, items=items, marker=kinds.pop() if len(kinds) == 1 else "dash",
                 sub_kind=next((marker_kind(x[1]) for x in items_raw if x[0] > base), None))


# --------------------------------------------------------------------- сборка docx --
class Builder:
    def __init__(self, meta: dict, md_path: str, templates_dir: str | None, warnings: list[str]):
        self.meta = meta
        self.md_dir = os.path.dirname(os.path.abspath(md_path))
        self.templates_dir = templates_dir
        self.warnings = warnings
        self.std = _std(meta.get("standard", "7.32"))
        self.work = str(meta.get("work", "") or "").lower()
        ov = dict(meta.get("overrides") or {})
        if meta.get("number_headings") is False:
            ov["number_headings"] = False
        # список источников: ГОСТ Р 7.0.100-2018 (действует в РФ вместо 7.1-2003); 7.1-2003 - если требует методичка
        ov["biblio_standard"] = str(meta.get("biblio") or "7.0.100-2018")
        if meta.get("sources_order"):
            ov["sources_order"] = meta["sources_order"]
        if meta.get("frame"):
            ov["frame"] = True
        if meta.get("sections_new_page") is False:
            ov["h1_page_break"] = False   # по ГОСТ 7.32 п. 6.2.1 раздел - с новой страницы: попадёт в отклонения
        self.title_present = False
        self.title_section = False
        self.unnumbered: list[str] = []
        self.doc = self._make_document(ov)
        self.inline: Inline | None = None
        self.toc_done = False
        from docx.oxml.ns import qn
        # сколько элементов тела занимает титул: тело работы начинается после них
        self.body_start = len([el for el in self.doc.doc.element.body.iterchildren() if el.tag != qn("w:sectPr")])

    # ------------------------------------------------------------------ документ --
    def _make_document(self, ov):
        from gost_builder import GostDocument
        tp = self.meta.get("title_page")
        fields = dict(self.meta.get("title") or {})
        if isinstance(tp, str) and tp and tp not in BUILTIN_TITLES and tp != "none":
            import title_templates as tt
            if tp.lower().endswith(".docx") and not os.path.isabs(tp):
                tp = os.path.join(self.md_dir, tp)      # путь к шаблону - относительно .md
            path, entry = tt.find_template(tp, self.templates_dir)
            if path is None:
                avail = ", ".join(tt.available(self.templates_dir)) or "нет"
                raise SystemExit(f"Шаблон титульного листа «{tp}» не найден. Доступны: {avail}; встроенные: "
                                 f"{', '.join(sorted(BUILTIN_TITLES))}")
            filled, missing = tt.fill(path, fields, entry)
            for f in missing:
                self.warnings.append(f"титульный лист: не задано поле «{f}» - на титуле стоит метка [{f}]; "
                                     "заполните его в шапке (title:) и пересоберите")
            doc = GostDocument(self.std, ov or None, title=str(self.meta.get("doc_title") or fields.get("topic") or ""),
                               author=str(fields.get("student") or ""), document=filled)
            self.title_present = True
            self.title_section = doc.end_title_section()
        else:
            doc = GostDocument(self.std, ov or None, title=str(self.meta.get("doc_title") or fields.get("topic") or ""),
                               author=str(fields.get("student") or ""))
            if tp in BUILTIN_TITLES:
                BUILTIN_TITLES[tp](doc, fields, self.warnings)
                self.title_present = True
                if tp != "espd":     # у ЕСПД лист утверждения и титул уже разделены
                    self.title_section = doc.end_title_section()
        if self.meta.get("frame") and self.meta.get("inscription"):
            ins = dict(self.meta["inscription"])
            doc.set_main_inscription(**{k: str(v) for k, v in ins.items()})
        return doc

    def _toc_now(self):
        if not self.toc_done and self._want_toc():
            self.doc.toc()
            self.toc_done = True

    def _want_toc(self) -> bool:
        t = self.meta.get("toc")
        if t is not None:
            return bool(t)
        return self.work not in ("lab", "лабораторная", "control", "контрольная", "letter")

    # ------------------------------------------------------------------- проход --
    def build(self, blocks: list[Block], footnotes: dict[str, str]):
        """Блоки по порядку. Содержание (если нужно) - перед первым блоком, который не относится к списку
        исполнителей, реферату или аннотации (ГОСТ 7.32 разд. 4, ГОСТ 19.106 п. 1.6)."""
        self.inline = Inline(footnotes, self.warnings)
        d = self.doc
        k = 0
        unnum_level = None
        while k < len(blocks):
            b = blocks[k]
            if b.kind != "heading":
                self._toc_now()
                self._emit(b)
                k += 1
                continue
            kind, text, level = self._classify(b)
            if kind == "toc":
                self._toc_now()
                k += 1
                continue
            if kind not in BEFORE_TOC:
                self._toc_now()
            whole = kind in ("abstract", "annotation", "terms", "abbrevs", "sources", "performers", "changes")
            body, k2 = self._section_blocks(blocks, k + 1) if whole else ([], k + 1)
            if kind == "abstract":
                self._abstract(text, body)
            elif kind == "annotation":
                paras = [self.inline(x.data["text"], x.line) for x in body if x.kind == "para"]
                d.annotation(paras or [""], title=text.upper())
                rest = [x for x in body if x.kind != "para"]
                self._emit_blocks(rest)
            elif kind == "performers":
                d.performers_list(self.meta.get("performers") or [], title=text.upper())
                self._emit_blocks(body)
            elif kind in ("terms", "abbrevs"):
                self._glossary(kind, text, body)
            elif kind == "sources":
                self._sources(text, body, b.line)
            elif kind == "changes":
                d.change_registration_sheet()
            elif kind == "struct":
                d.structural_heading(text, key=b.data["attrs"].get("key"))
            elif kind == "appendix":
                self._appendix(b, text)
            else:
                # {-} у заголовка снимает номер и у его подразделов: иначе вышло бы «0.1», «0.2»
                if unnum_level is not None and level <= unnum_level:
                    unnum_level = None
                own = bool(b.data["attrs"].get("unnumbered"))
                if own and unnum_level is None:
                    unnum_level = level
                if own or unnum_level is not None:
                    self.unnumbered.append(text)
                d.heading(text, level, key=b.data["attrs"].get("key"),
                          numbered=not (own or unnum_level is not None),
                          page_break=False if b.data["attrs"].get("nopagebreak") else None)
            if kind != "h":
                unnum_level = None
            k = k2
        unused = set(footnotes) - self.inline.used_notes
        if unused:
            self.warnings.append("тексты сносок без ссылок в тексте: " + ", ".join(sorted(unused)))
        if self.unnumbered and self.doc.P["heading_numbering"].get("enabled", True):
            clause = {"7.32": "ГОСТ 7.32 п. 6.4.1", "2.105": "ГОСТ Р 2.105 п. 6.5.4",
                      "19.106": "ГОСТ 19.106 п. 2.1.9"}.get(self.std, "стандарт")
            self.warnings.append(f"заголовки без номера ({{-}}): {len(self.unnumbered)} («{self.unnumbered[0][:40]}»…) - "
                                 f"отклонение от {clause} (разделы нумеруют); оставьте, только если так требует методичка")
        if self.title_present and not self.title_section:
            self._break_after_title()

    def _break_after_title(self):
        """Тело работы - с новой страницы после титульного листа (у первого абзаца - «с новой страницы»)."""
        from docx.oxml import OxmlElement
        from docx.oxml.ns import qn
        from docx.text.paragraph import Paragraph
        body = self.doc.doc.element.body
        kids = [el for el in body.iterchildren() if el.tag != qn("w:sectPr")]
        for el in kids[self.body_start:]:
            if el.tag == qn("w:p"):
                Paragraph(el, self.doc.doc._body).paragraph_format.page_break_before = True
                return
            if el.tag == qn("w:tbl"):
                p = OxmlElement("w:p")
                ppr = OxmlElement("w:pPr")
                ppr.append(OxmlElement("w:pageBreakBefore"))
                p.append(ppr)
                el.addprevious(p)
                return

    def _section_blocks(self, blocks, start):
        out, k = [], start
        while k < len(blocks) and not (blocks[k].kind == "heading" and blocks[k].data["level"] == 1):
            out.append(blocks[k])
            k += 1
        return out, k

    def _classify(self, b: Block) -> tuple[str, str, int]:
        text = b.data["text"].strip()
        level = b.data["level"]
        nt = _norm(text)
        nt = re.sub(r"^\d+(?:\.\d+)*\.?\s+", "", nt)   # «1 ВВЕДЕНИЕ» - номер ставит сборка
        if level == 1 and RE_APPENDIX.match(text.strip()):
            return "appendix", text, 1
        kind = STRUCT.get(nt)
        if kind and level <= 2:
            if kind == "struct" and self.std == "19.106" and nt in ("ВВЕДЕНИЕ", "ЗАКЛЮЧЕНИЕ"):
                return "h", _strip_num(text), level      # в ЕСПД введение - обычный нумеруемый раздел
            if kind == "annotation" and self.std != "19.106" and self.work not in ("vkr", "вкр"):
                kind = "struct"
            return kind, re.sub(r"^\d+(?:\.\d+)*\.?\s+", "", text), level
        if level > 3:
            self.warnings.append(f"строка {b.line}: заголовок уровня {level} - по ГОСТ не глубже трёх уровней "
                                 "с наименованием; сделан уровнем 3")
            level = 3
        return "h", _strip_num(text), level

    # ---------------------------------------------------------------- элементы --
    def _emit_blocks(self, blocks):
        for b in blocks:
            if b.kind == "heading":
                self.warnings.append(f"строка {b.line}: заголовок «{b.data['text'][:40]}» внутри служебного раздела "
                                     "пропущен")
                continue
            self._emit(b)

    def _body_len(self) -> int:
        from docx.oxml.ns import qn
        return sum(1 for el in self.doc.doc.element.body.iterchildren() if el.tag != qn("w:sectPr"))

    def _math_fixup(self, start: int, line: int):
        """Формулы $…$ в ячейках таблиц, элементах перечислений и примечаниях: текст -> формула Word (OMML)."""
        import copy
        from docx.oxml.ns import qn
        from docx.text.paragraph import Paragraph
        kids = [el for el in self.doc.doc.element.body.iterchildren() if el.tag != qn("w:sectPr")]
        for el in kids[start:]:
            for pel in ([el] if el.tag == qn("w:p") else list(el.iter(qn("w:p")))):
                txt = "".join(t.text or "" for t in pel.iter(qn("w:t")))
                if "$" not in txt:
                    continue
                segs = split_inline_math(txt)
                if len(segs) == 1 and segs[0][0] == "text":
                    continue
                if any(pel.find(".//" + qn(t)) is not None for t in ("w:fldChar", "w:fldSimple", "w:footnoteReference",
                                                                      "w:hyperlink", "w:drawing")):
                    self.warnings.append(f"строка {line}: формула ${segs[1][1] if len(segs) > 1 else ''}$ рядом со сноской "
                                         "или ссылкой оставлена текстом - вынесите её в отдельное предложение")
                    continue
                runs = pel.findall(qn("w:r"))
                rpr = runs[0].find(qn("w:rPr")) if runs else None
                for r in runs:
                    pel.remove(r)
                p = Paragraph(pel, self.doc.doc._body)
                for kind, s in segs:
                    om = ox.latex_to_omml(s) if kind == "math" else None
                    if kind == "math" and om is not None:
                        ox.insert_omml(p, om)
                        continue
                    if kind == "math":
                        self.warnings.append(f"строка {line}: формула ${s}$ не преобразована "
                                             f"({ox.LAST_OMML_ERROR or 'ошибка LaTeX'}) - вставлена текстом")
                    if s:
                        r = p.add_run(s)
                        if rpr is not None:
                            r._r.insert(0, copy.deepcopy(rpr))

    def _emit(self, b: Block):
        if b.kind in ("list", "table", "note"):
            start = self._body_len()
            self._emit_inner(b)
            self._math_fixup(start, b.line)
        else:
            self._emit_inner(b)

    def _emit_inner(self, b: Block):
        d, inline = self.doc, self.inline
        if b.kind == "para":
            self._paragraph(b.data["text"], b.line)
        elif b.kind == "list":
            items = self._list_items(b.data["items"], b.line)
            kind = b.data["marker"] if b.data["marker"] != "dash" else None
            d.bullet_list(items, kind=kind)
        elif b.kind == "image":
            self._figure(b)
        elif b.kind == "table":
            self._table(b)
        elif b.kind == "formula":
            a = b.data["attrs"]
            where = b.data.get("where") or None
            where = [(s, inline(t, b.line)) for s, t in where] if where else None
            d.formula(b.data["latex"], key=a.get("key"), where=where, numbered=not a.get("unnumbered"))
        elif b.kind == "code":
            a = b.data["attrs"]
            size = float(a["size"]) if a.get("size") else None
            d.code(b.data["text"], caption=b.data["caption"], key=a.get("key"), size_pt=size)
        elif b.kind == "note":
            texts = [inline(t, b.line) for t in b.data["texts"]]
            d.note(texts if len(texts) > 1 else texts[0], kind=b.data["note_kind"])
        elif b.kind == "pagebreak":
            d.page_break()
        elif b.kind == "landscape":
            d.landscape(b.data["on"])
        elif b.kind == "biblio":
            self.warnings.append(f"строка {b.line}: блок ```biblio вне раздела списка источников пропущен")

    def _paragraph(self, text: str, line: int):
        d = self.doc
        text = self.inline(text, line)
        segs = split_inline_math(text)
        if len(segs) == 1 and segs[0][0] == "text":
            d.paragraph(segs[0][1])
            return
        p = d._para("")
        for kind, s in segs:
            if kind == "text":
                d._runs(p, ox.non_breaking(s))
            else:
                om = ox.latex_to_omml(s)
                if om is None:
                    self.warnings.append(f"строка {line}: формула ${s}$ в тексте не преобразована "
                                         f"({ox.LAST_OMML_ERROR or 'ошибка LaTeX'}) - вставлена текстом")
                    d._runs(p, s)
                else:
                    ox.insert_omml(p, om)

    def _list_items(self, items, line):
        out = []
        for text, sub in items:
            t = self.inline(text, line)
            out.append((t, self._list_items(sub, line)) if sub else t)
        return out

    def _figure(self, b: Block):
        a = b.data["attrs"]
        path = b.data["path"]
        full = path if os.path.isabs(path) else os.path.join(self.md_dir, path)
        width = None
        if a.get("width"):
            w = str(a["width"]).strip()
            try:
                width = float(w[:-1]) / 100 * self.doc._tw() if w.endswith("%") else float(w.rstrip("cm").rstrip("см"))
            except ValueError:
                self.warnings.append(f"строка {b.line}: не понята ширина рисунка «{w}» (нужно 12 или 80%)")
        if not os.path.exists(full):
            self.warnings.append(f"строка {b.line}: файл рисунка не найден: {path} - вставлено место для рисунка")
        caption = self.inline(b.data["caption"], b.line) if b.data["caption"] else None
        caption = re.sub(r"^Рисунок\s+[\dА-ЯA-Z.]+\s*[—–-]\s*", "", caption or "") or None
        expl = self.inline(a["explanation"], b.line) if a.get("explanation") else None
        self.doc.figure(full if os.path.exists(full) else None, caption, key=a.get("key"), width_cm=width,
                        explanation=expl, placeholder=f"[Место для рисунка: {os.path.basename(path)}]")

    def _table(self, b: Block):
        a = b.data["attrs"]
        cap = b.data["caption"]
        if cap:
            cap = re.sub(r"^Таблица\s+[\dА-ЯA-Z.]+\s*[—–-]\s*", "", self.inline(cap, b.line))
        hdr_rows = int(a.get("header_rows", 0) or 0)
        header = [[self.inline(c, b.line) for c in r] for r in b.data["header"]]
        rows = [[self.inline(c, b.line) for c in r] for r in b.data["rows"]]
        if hdr_rows > len(header):
            header, rows = header + rows[:hdr_rows - len(header)], rows[hdr_rows - len(header):]
        widths = None
        if a.get("widths"):
            try:
                widths = [float(x) for x in str(a["widths"]).replace(";", ",").split(",")]
            except ValueError:
                self.warnings.append(f"строка {b.line}: widths таблицы - числа через запятую (см)")
        self.doc.table(header if len(header) > 1 else header[0], rows, cap, key=a.get("key"), widths_cm=widths,
                       col_align=b.data["aligns"], font_size=float(a["font"]) if a.get("font") else None,
                       numbered_columns=bool(a.get("numbered_columns")))

    def _appendix(self, b: Block, text: str):
        m = RE_APPENDIX.match(text.strip())
        letter, status, title = m.group(1), m.group(2), (m.group(3) or "").strip()
        if not title:
            self.warnings.append(f"строка {b.line}: у приложения нет наименования (# Приложение А. Наименование)")
            title = "[Наименование приложения]"
        self.doc.appendix(title, key=b.data["attrs"].get("key"), status=status)

    def _abstract(self, text: str, body: list[Block]):
        keywords, paras = [], []
        for b in body:
            if b.kind == "para":
                t = b.data["text"]
                m = re.match(r"^(?:\*\*)?Ключевые слова(?:\*\*)?\s*[:—–-]\s*(.+)$", t, re.I)
                if m:
                    keywords = [x.strip().rstrip(".") for x in re.split(r",\s*", m.group(1)) if x.strip()]
                    continue
                if re.match(r"^(?:Отчет|Отчёт|Пояснительная записка|Работа)\s+(?:\{\{PAGES\}\}|\d+|XX)\s*с\.", t):
                    continue   # строку объёма делает сборка
                paras.append(self.inline(t, b.line))
            elif b.kind == "list":
                paras += [self.inline(t, b.line) for t, _ in b.data["items"]]
        if not keywords:
            self.warnings.append("реферат: нет строки «Ключевые слова: …» (5-15 слов, ГОСТ 7.32 п. 5.3.2.1)")
        word = "Отчет" if self.work in ("nir", "нир", "") else "Пояснительная записка" if self.work in (
            "vkr", "вкр", "course", "курсовая", "diploma") else "Работа"
        self.doc.abstract(keywords, paras, stats={"pages": "auto", "figures": "auto", "tables": "auto",
                                                  "sources": "auto", "appendices": "auto"},
                          title=_norm(text) if self.doc.P["struct_heading"]["caps"] else text, report_word=word)

    def _glossary(self, kind: str, text: str, body: list[Block]):
        items, intro = [], None
        for b in body:
            lines = []
            if b.kind == "list":
                lines = [t for t, _ in b.data["items"]]
            elif b.kind == "para":
                lines = [b.data["text"]]
            elif b.kind == "table":
                lines = [" — ".join(r[:2]) for r in b.data["rows"]]
            for t in lines:
                m = re.match(r"^(.+?)\s+[—–-]\s+(.+)$", t.strip())
                if m:
                    items.append((self.inline(m.group(1), b.line), self.inline(m.group(2), b.line)))
                elif intro is None and not items:
                    intro = self.inline(t, b.line)
                else:
                    self.warnings.append(f"строка {b.line}: в «{text}» не понята строка «{t[:50]}» (нужно «термин — "
                                         "определение»)")
        fn = self.doc.terms if kind == "terms" else self.doc.abbreviations
        kw = {"title": text.upper() if self.doc.P["struct_heading"]["caps"] else text}
        if intro is not None:
            kw["intro"] = intro
        fn(items, **kw)

    def _sources(self, text: str, body: list[Block], line: int):
        import biblio
        from front_matter import parse_yaml
        records = []
        n = 0
        for b in body:
            if b.kind == "list":
                for t, _ in b.data["items"]:
                    n += 1
                    m = re.match(r"^\[@([\w:.-]+)\]\s*(.+)$", t) or re.match(r"^\{#src:([\w:.-]+)\}\s*(.+)$", t)
                    key, rec = (m.group(1), m.group(2)) if m else (f"src{n}", t)
                    rec = typography(rec.strip())
                    for msg in biblio.lint_record_text(rec):
                        self.warnings.append(f"источник «{rec[:40]}…»: {msg}")
                    records.append({"key": key, "text": rec})
            elif b.kind == "biblio":
                try:
                    data = parse_yaml(b.data["text"])
                except Exception as e:
                    self.warnings.append(f"строка {b.line}: блок biblio не разобран: {e}")
                    continue
                for item in data if isinstance(data, list) else []:
                    n += 1
                    key = str(item.pop("key", f"src{n}"))
                    if "text" in item:
                        records.append({"key": key, "text": item["text"]})
                    else:
                        records.append({"key": key, "record": item})
            elif b.kind == "para":
                self.warnings.append(f"строка {b.line}: абзац в списке источников пропущен (записи - элементами "
                                     "списка «1. …» или «- [@ключ] …»)")
        if not records:
            self.warnings.append(f"строка {line}: список источников пуст")
        S = self.doc.P["sources"]
        title = text.upper() if self.doc.P["struct_heading"]["caps"] else text
        if _norm(text) != _norm(S["title"]):
            self.warnings.append(f"раздел «{text}» назван не как в стандарте («{S['title']}») - оставлено как в тексте")
        opts = {}
        if self.meta.get("content_type"):
            opts["content_type"] = True
        self.doc.sources(records, title=title, biblio_opts=opts or None)


def _strip_num(text: str) -> str:
    return re.sub(r"^\d+(?:\.\d+)*\.?\s+(?=\S)", "", text.strip())


def _std(v) -> str:
    s = str(v).strip()
    return {"7.32": "7.32", "7.32-2017": "7.32", "2.105": "2.105", "2.105-2019": "2.105", "19.106": "19.106",
            "19.106-78": "19.106", "eskd": "2.105", "espd": "19.106", "ескд": "2.105", "еспд": "19.106"}.get(s.lower(), s)


# ----------------------------------------------------------------- встроенные титулы --
def _lines(v) -> list[str]:
    if v is None:
        return []
    if isinstance(v, list):
        return [str(x) for x in v]
    return [x for x in str(v).split("\n")]


def _title_work(doc, f: dict, warnings):
    doc.title_page_work(ministry=str(f.get("ministry", "")), organization=str(f.get("organization", "")),
                        faculty=str(f.get("faculty", "")), department=str(f.get("department", "")),
                        work_type=str(f.get("work_type", "КУРСОВАЯ РАБОТА")), discipline=str(f.get("discipline", "")),
                        topic=str(f.get("topic", "")), author_lines=_lines(f.get("author_lines")),
                        supervisor_lines=_lines(f.get("supervisor_lines")),
                        extra_right_lines=_lines(f.get("extra_right_lines")), city=str(f.get("city", "")),
                        year=str(f.get("year", "")), top_lines=_lines(f.get("top_lines")))


def _title_report(doc, f: dict, warnings):
    kw = {k: f[k] for k in ("ministry", "organization_full", "organization_short", "udc", "reg_nioktr", "reg_ikrbs",
                            "nir_title", "report_title", "report_type", "stage", "program", "book", "city", "year",
                            "approve", "agree", "supervisors") if k in f}
    doc.title_page_report(**kw)


def _title_espd(doc, f: dict, warnings):
    kw = {k: f[k] for k in ("organization", "approve", "program_name", "doc_name", "designation", "city_year",
                            "agree", "developers") if k in f}
    kw["approval_sheet"] = bool(f.get("approval_sheet", True))
    doc.title_page_espd(**kw)


def _title_custom(doc, f: dict, warnings):
    doc.title_page_custom(f.get("blocks") or [], str(f.get("bottom", "")))


BUILTIN_TITLES = {"work": _title_work, "report": _title_report, "nir": _title_report, "espd": _title_espd,
                  "custom": _title_custom}


# ------------------------------------------------------------------------- запуск --
def convert(md_path: str, out_path: str, templates_dir: str | None = None, render: bool = True):
    from gost_builder import GostDocument  # noqa: F401  (проверка импорта до работы)
    warnings: list[str] = []
    text = open(md_path, encoding="utf-8-sig").read()
    try:
        meta, body, first = split_front_matter(text)
    except FrontMatterError as e:
        raise SystemExit(f"Шапка файла: {e}")
    blocks, footnotes = parse_blocks(body, first, warnings)
    b = Builder(meta, md_path, templates_dir, warnings)
    b.build(blocks, footnotes)
    b.doc.save(out_path, two_pass=render)
    return b.doc, warnings


def main(argv=None) -> int:
    from cli_util import utf8_console
    utf8_console()
    ap = argparse.ArgumentParser(description="Markdown -> .docx по ГОСТ (7.32, Р 2.105, 19.106)")
    ap.add_argument("md")
    ap.add_argument("--out")
    ap.add_argument("--templates", help="папка шаблонов титульных листов (по умолчанию templates/title_pages "
                                        "рядом со scripts/)")
    ap.add_argument("--no-render", action="store_true", help="не вычислять номера страниц (без Word/LibreOffice)")
    ap.add_argument("--no-check", action="store_true", help="не запускать валидатор")
    a = ap.parse_args(argv)
    out = a.out or os.path.splitext(a.md)[0] + ".docx"
    tdir = a.templates or os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))),
                                       "templates", "title_pages")
    doc, warnings = convert(a.md, out, tdir, render=not a.no_render)
    warnings += doc.warnings
    print("Файл:", out)
    print(doc.profile.deviations_report())
    for w in warnings:
        print("Предупреждение:", w)
    rc = 0
    if not a.no_check:
        from gost_validator import validate
        rep = validate(out, doc.std, doc.profile.overrides)
        c = rep.counts()
        print(f"Проверка ГОСТ: ошибок {c['error']}, предупреждений {c['warning']}, замечаний {c['info']}")
        for i in rep.issues:
            if i.severity in ("error", "warning"):
                print("  ", i.line())
        rc = 0 if c["error"] == 0 else 2
    print("Дальше: посмотрите страницы - python scripts/render_check.py", f'"{out}"', "--png")
    return rc


if __name__ == "__main__":
    sys.exit(main())
