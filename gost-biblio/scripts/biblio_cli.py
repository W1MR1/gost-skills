#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Список литературы по ГОСТ из командной строки.

    python biblio_cli.py format sources.yaml [--style 7.0.100-2018|7.1-2003] [--content-type]
                         [--order mention|alpha] [--docx список.docx]
    python biblio_cli.py normalize list.txt [--style 7.0.100-2018|7.1-2003]
    python biblio_cli.py lint list.txt

format    - записи-словари (YAML или JSON: type, authors, title, city, publisher, year, pages, …;
            см. references/biblio.md) -> пронумерованный список готовых строк; --docx - ещё и файл Word.
normalize - готовые строки (по одной на строку, номера «1.» допустимы) -> исправленная пунктуация:
            « . – » между областями, « : » перед издательством, « / », « // », «с.», город по стилю,
            «URL:»; затем проверка. Смысловые поля (авторы, год, издательство) скрипт не трогает.
lint      - только замечания к каждой строке.
"""
from __future__ import annotations

import argparse
import json
import os
import re
import sys

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

import biblio  # noqa: E402

CITY_FULL = {"М.": "Москва", "СПб.": "Санкт-Петербург", "Л.": "Ленинград", "Н. Новгород": "Нижний Новгород",
             "Ростов н/Д": "Ростов-на-Дону", "Екатеринбург": "Екатеринбург"}
CITY_ABBR = {"Москва": "М.", "Санкт-Петербург": "СПб.", "Ленинград": "Л."}
RE_URL = re.compile(r"(?:https?|ftp)://\S+|www\.\S+")


def load_records(path: str) -> list[dict]:
    text = open(path, encoding="utf-8-sig").read()
    if path.lower().endswith(".json"):
        data = json.loads(text)
    else:
        from front_matter import parse_yaml
        data = parse_yaml(text)
    if isinstance(data, dict):
        data = data.get("sources") or data.get("records") or [data]
    if not isinstance(data, list):
        raise SystemExit("ожидается список записей")
    return data


def _protect_urls(s: str):
    urls = []

    def keep(m):
        urls.append(m.group(0))
        return f"\x00{len(urls) - 1}\x00"
    return RE_URL.sub(keep, s), urls


def _restore(s: str, urls) -> str:
    return re.sub(r"\x00(\d+)\x00", lambda m: urls[int(m.group(1))], s)


def normalize(line: str, style: str = "7.0.100-2018") -> str:
    s = re.sub(r"^\s*(?:\[\d+\]|\d+[.)])\s*", "", line.strip())
    if not s:
        return s
    s, urls = _protect_urls(s)
    s = re.sub(r"\s+", " ", s)
    # разделитель областей « . – »: «Леликов - М.», «2009 – 496 с.», «Леликов. — М.»
    s = re.sub(r"(?<=\.)\s*[-—–]\s+(?=\S)", " – ", s)
    s = re.sub(r"(?<=[^\s.])\s+[-–]\s+(?=\S)", ". – ", s)
    s = re.sub(r"\s*//\s*", " // ", s)
    s = re.sub(r"(?<![/\x00])\s*/\s*(?![/\x00])", " / ", s)
    # заголовок записи: «Дунаев П. Ф. Название» -> «Дунаев, П. Ф. Название»
    s = re.sub(r"^([А-ЯЁ][а-яё]+(?:-[А-ЯЁ][а-яё]+)?)\s+([А-ЯЁ]\.\s?(?:[А-ЯЁ]\.)?)\s", r"\1, \2 ", s)
    s = re.sub(r"^([A-Z][a-z]+(?:-[A-Z][a-z]+)?)\s+([A-Z]\.\s?(?:[A-Z]\.)?)\s", r"\1, \2 ", s)
    # сведения, относящиеся к заглавию: «Название: учебник» -> «Название : учебник» (до « / »)
    head, sep, tail = s.partition(" / ")
    head = re.sub(r"(?<=\w)\s*:\s+(?=[а-яёa-z])", " : ", head)
    s = head + sep + tail
    # двоеточие перед издательством: «– М.: Наука» -> «– М. : Наука»
    s = re.sub(r"((?:^|\.\s–\s)[^:–/\x00]{1,40}?)\s*:\s*(?=[«\"A-ZА-ЯЁ])", r"\1 : ", s)
    s = re.sub(r"\bТекст\s*:\s*(электронный|непосредственный)", r"Текст : \1", s)
    s = re.sub(r"(\d)\s*(с|p)\.(?=\s|$)", r"\1 \2.", s)                # «320с.» -> «320 с.»
    s = re.sub(r"\b([СP])\.\s*(\d+)\s*[-—–]\s*(\d+)", r"\1. \2–\3", s)   # «С.8-19» -> «С. 8–19»
    s = re.sub(r"\b([А-ЯЁ])\.(?=[А-ЯЁ]\.)", r"\1. ", s)                # «И.И.» -> «И. И.»
    cities = CITY_FULL if style == "7.0.100-2018" else CITY_ABBR
    for a, b in cities.items():
        s = re.sub(rf"(–\s){re.escape(a)}(\s:)", rf"\g<1>{b}\2", s)
    s = re.sub(r"\(\s*дата обращения\s*:?\s*", "(дата обращения: ", s)
    s = _restore(s, urls)
    if re.search(r"https?://", s) and not re.search(r"URL:|Режим доступа", s):
        s = re.sub(r"(?<!URL: )((?:https?)://\S+)", r"URL: \1", s, count=1)
    s = re.sub(r"(?<=[^\s.–])\.?\s+(URL:|Режим доступа:)", r". – \1", s)   # «Название URL:» -> «Название. – URL:»
    s = s.rstrip()
    if not s.endswith((".", ")")) and not re.search(r"https?://\S+$", s):
        s += "."
    return s


def cmd_format(a) -> int:
    recs = load_records(a.file)
    opts = {"style": a.style}
    if a.content_type:
        opts["content_type"] = True
    items = []
    for k, r in enumerate(recs, 1):
        r = dict(r)
        key = r.pop("key", f"src{k}")
        text = r.get("text") or biblio.format_record(r, **opts)
        items.append({"key": key, "text": text, "rec": r})
    if a.order == "alpha":
        items.sort(key=lambda it: biblio.sort_key(it["text"]))
    for n, it in enumerate(items, 1):
        print(f"{n}. {it['text']}")
        for msg in biblio.lint_record_text(it["text"]):
            print(f"   ! {msg}")
    if a.docx:
        from gost_builder import GostDocument
        doc = GostDocument("7.32", {"biblio_standard": a.style}, title="Список использованных источников")
        recs_out = [{"key": it["key"], "text": it["text"]} for it in items]
        doc.sources(recs_out, order="given" if a.order != "alpha" else "alphabetical")
        doc.save(a.docx, two_pass=False)
        print(f"\nФайл: {a.docx}")
    return 0


def _lines(path: str) -> list[str]:
    return [ln for ln in open(path, encoding="utf-8-sig").read().splitlines() if ln.strip()]


def cmd_normalize(a) -> int:
    for n, ln in enumerate(_lines(a.file), 1):
        new = normalize(ln, a.style)
        print(f"{n}. {new}")
        for msg in biblio.lint_record_text(new):
            print(f"   ! {msg}")
    return 0


def cmd_lint(a) -> int:
    bad = 0
    for n, ln in enumerate(_lines(a.file), 1):
        rec = re.sub(r"^\s*(?:\[\d+\]|\d+[.)])\s*", "", ln.strip())
        msgs = biblio.lint_record_text(rec)
        if msgs:
            bad += 1
            print(f"{n}. {rec[:90]}")
            for m in msgs:
                print(f"   ! {m}")
    print(f"Записей с замечаниями: {bad}")
    return 1 if bad else 0


def main(argv=None) -> int:
    from cli_util import utf8_console
    utf8_console()
    ap = argparse.ArgumentParser(description="Список литературы по ГОСТ 7.0.100-2018 / 7.1-2003")
    sub = ap.add_subparsers(dest="cmd", required=True)
    f = sub.add_parser("format", help="записи (YAML/JSON) -> строки по ГОСТ")
    f.add_argument("file")
    f.add_argument("--style", default="7.0.100-2018", choices=["7.0.100-2018", "7.1-2003"])
    f.add_argument("--content-type", action="store_true", help="«– Текст : непосредственный / электронный»")
    f.add_argument("--order", default="mention", choices=["mention", "alpha"])
    f.add_argument("--docx", help="сохранить список в .docx (оформление по ГОСТ 7.32)")
    nz = sub.add_parser("normalize", help="исправить пунктуацию готовых строк")
    nz.add_argument("file")
    nz.add_argument("--style", default="7.0.100-2018", choices=["7.0.100-2018", "7.1-2003"])
    li = sub.add_parser("lint", help="проверить готовые строки")
    li.add_argument("file")
    a = ap.parse_args(argv)
    return {"format": cmd_format, "normalize": cmd_normalize, "lint": cmd_lint}[a.cmd](a)


if __name__ == "__main__":
    sys.exit(main())
