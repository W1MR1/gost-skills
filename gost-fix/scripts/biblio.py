#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Библиографические записи по ГОСТ 7.1-2003 (с учётом ГОСТ Р 7.0.100-2018 как параметров) и
библиографические ссылки по ГОСТ Р 7.0.5-2008.

    from biblio import format_record, sort_records, cite
    format_record({"type": "book", "authors": ["Иванов Иван Иванович"], "title": "Основы ...",
                   "city": "Москва", "publisher": "Юрайт", "year": 2020, "pages": 320})

Параметры оформления (opts):
    style          "7.1-2003" (по умолчанию) | "7.0.100-2018" - набор правил, см. STYLES
    surname_comma  True  -> «Иванов, И. И.» (заголовок записи по 7.1-2003 и Р 7.0.100-2018)
                   False -> «Иванов И. И.» (так допускают многие методички и примеры ссылок Р 7.0.5-2008)
    initials_space True  -> «И. И.»                           False -> «И.И.»
    dash           "–" (7.1-2003) или "—" (как в примерах ГОСТ 7.32-2017)
    web_style      "url" -> «URL: ... (дата обращения: ...)»  | "access_mode" -> «Режим доступа: ...»
    repeat_responsibility  True -> повторять сведения об ответственности при одном авторе
    full_city      True -> место издания полностью («Москва», Р 7.0.100-2018), False -> «М.», «СПб.» (7.1-2003)
    content_type   True -> область вида содержания: «– Текст : непосредственный.» / «– Текст : электронный.»
                   (Р 7.0.100-2018; многие вузы её требуют, в ссылках допускается опускать)
"""
from __future__ import annotations

import re
from typing import Any

CITY_ABBR = {"москва": "М.", "санкт-петербург": "СПб.", "ленинград": "Л.", "новосибирск": "Новосибирск",
             "london": "London", "new york": "New York"}

DEFAULT_OPTS = {"surname_comma": True, "initials_space": True, "dash": "–", "web_style": "url",
                "repeat_responsibility": True, "access_label": "дата обращения", "style": "7.1-2003",
                "full_city": None, "content_type": False, "authors_all_upto": None, "etal_after": None}

# Различия наборов правил (сверено с методическими пособиями вузов по ГОСТ 7.1-2003 и ГОСТ Р 7.0.100-2018):
#   7.1-2003:     1-3 автора - заголовок по первому; 4 и более - запись под заглавием, «И. И. Иванов [и др.]»;
#                 Москва, Санкт-Петербург сокращаются (М., СПб.)
#   7.0.100-2018: 1-3 автора - заголовок по первому; 4 автора - под заглавием, перечисляют всех;
#                 5 и более - первые три «[и др.]»; место издания полностью («Москва»)
STYLES = {
    "7.1-2003": {"full_city": False, "authors_all_upto": 3, "etal_after": 1},
    "7.0.100-2018": {"full_city": True, "authors_all_upto": 4, "etal_after": 3},
}


def _opts(opts: dict) -> dict:
    o = {**DEFAULT_OPTS, **opts}
    st = STYLES.get(str(o.get("style") or "7.1-2003").replace("Р ", "").replace("ГОСТ ", ""), STYLES["7.1-2003"])
    for k, v in st.items():
        if o.get(k) is None:
            o[k] = v
    return o

_CYR = re.compile(r"[А-Яа-яЁё]")
_INIT = re.compile(r"^[А-ЯЁA-Z]\.?(?:\s*-?[А-ЯЁA-Z]\.?)*$")


def is_cyrillic(s: str) -> bool:
    return bool(_CYR.search(s))


def parse_name(raw: str) -> tuple[str, list[str]]:
    """Вернуть (фамилия, [инициалы]) из любой привычной записи."""
    raw = raw.strip().replace(" ", " ")
    if "," in raw:
        sur, rest = [x.strip() for x in raw.split(",", 1)]
        given = re.sub(r"\.(?!-)", ". ", rest).split()
        return sur, [_initial(g) for g in given if g and g[0].isalpha()]
    toks = re.sub(r"\.(?!-)", ". ", raw).split()
    if not toks:
        return "", []
    # «И. И. Иванов» / «И.И. Иванов» / «К. Дж. Дейт»
    if len(toks) >= 2 and all(_tok_is_initial(t) for t in toks[:-1]) and not _tok_is_initial(toks[-1]):
        return toks[-1], [_initial(t) for t in toks[:-1]]
    # «Иванов И. И.», «Дейт К. Дж.»
    if len(toks) >= 2 and all(_tok_is_initial(t) for t in toks[1:]):
        return toks[0], [_initial(t) for t in toks[1:]]
    # «Иванов Иван Иванович», «Сартр Жан-Поль»
    return toks[0], [_initial(t) for t in toks[1:] if t[0].isalpha()]


def _tok_is_initial(t: str) -> bool:
    """«И.», «И», «Ж.-П.», «Дж.» (сокращение из нескольких букв - обязательно с точкой)."""
    return bool(re.fullmatch(r"[А-ЯЁA-Z]\.?(-[А-ЯЁA-Z]\.?)?|[А-ЯЁA-Z][a-zа-яё]{1,2}\.", t))


def _initial(t: str) -> str:
    """Инициал без конечной точки: «Иван» -> «И», «Дж.» -> «Дж», «Жан-Поль» / «Ж.-П.» -> «Ж.-П»."""
    t = t.strip()
    if re.fullmatch(r"[А-ЯЁA-Z][a-zа-яё]{1,2}\.", t):
        return t[:-1]
    parts = [x for x in t.replace(".", "").split("-") if x]
    if len(parts) > 1:
        return ".-".join(x[0].upper() for x in parts)
    return t[0].upper()


def fmt_initials(inits: list[str], space: bool) -> str:
    return (" " if space else "").join(f"{i}." for i in inits)


def head_name(raw: str, o: dict) -> str:
    sur, ini = parse_name(raw)
    ini_s = fmt_initials(ini, o["initials_space"])
    if not ini_s:
        return sur
    return f"{sur}, {ini_s}" if o["surname_comma"] else f"{sur} {ini_s}"


def resp_name(raw: str, o: dict) -> str:
    sur, ini = parse_name(raw)
    ini_s = fmt_initials(ini, o["initials_space"])
    return f"{ini_s} {sur}".strip()


def full_name(raw: str) -> str:
    return raw.strip()


_MONTHS = ["января", "февраля", "марта", "апреля", "мая", "июня", "июля", "августа", "сентября", "октября",
           "ноября", "декабря"]


def _parse_date(d) -> tuple[int, int, int] | None:
    """'2006-07-27' | '27.07.2006' -> (27, 7, 2006)"""
    m = re.fullmatch(r"\s*(\d{4})-(\d{2})-(\d{2})\s*", str(d))
    if m:
        return int(m.group(3)), int(m.group(2)), int(m.group(1))
    m = re.fullmatch(r"\s*(\d{1,2})\.(\d{1,2})\.(\d{4})\s*", str(d))
    if m:
        return int(m.group(1)), int(m.group(2)), int(m.group(3))
    return None


def _end(s: str) -> str:
    s = s.rstrip()
    return s if s.endswith((".", "!", "?")) else s + "."


def _city(c: str | None, latin: bool, full: bool = False) -> str:
    if not c:
        return ""
    c = c.strip()
    if full or latin:
        return {"м.": "Москва", "спб.": "Санкт-Петербург", "л.": "Ленинград"}.get(c.lower(), c) if not latin else c
    return CITY_ABBR.get(c.lower(), c)


def _join(parts: list[str], dash: str) -> str:
    """Области описания разделяются «. – » (точка, пробел, тире, пробел)."""
    parts = [p for p in parts if p]
    out = ""
    for i, p in enumerate(parts):
        if i:
            out += ("" if out.endswith(".") else ".") + f" {dash} "
        out += p
    return out


def _title_block(rec: dict, o: dict, with_responsibility=True) -> tuple[str, str]:
    """Возвращает (заголовок записи, область заглавия и сведений об ответственности)."""
    authors = rec.get("authors") or []
    editors = rec.get("editors") or []
    title = rec["title"].strip()
    sub = rec.get("subtitle")
    kind = rec.get("kind")  # учебник, монография и т.п. (сведения, относящиеся к заглавию)
    t = title
    if sub:
        t += f" : {sub.strip()}"
    if kind:
        t += f" : {kind.strip()}"
    head = ""
    resp = ""
    if authors:
        if len(authors) <= 3:
            head = head_name(authors[0], o)
            if with_responsibility and (len(authors) > 1 or o["repeat_responsibility"]):
                resp = ", ".join(resp_name(a, o) for a in authors)
        elif len(authors) <= (o.get("authors_all_upto") or 3):
            resp = ", ".join(resp_name(a, o) for a in authors)       # Р 7.0.100: четыре автора - все
        else:
            k = max(1, o.get("etal_after") or 1)
            resp = ", ".join(resp_name(a, o) for a in authors[:k]) + " [и др.]"
    if editors:
        ed = ", ".join(resp_name(e, o) for e in editors)
        resp = (resp + "; " if resp else "") + f"под ред. {ed}" if is_cyrillic(title) else \
            (resp + "; " if resp else "") + f"ed. by {ed}"
    if rec.get("translators"):
        tr = ", ".join(resp_name(e, o) for e in rec["translators"])
        pref = "пер. с " + rec["translated_from"] + " " if rec.get("translated_from") else "пер. "
        resp = (resp + "; " if resp else "") + pref + tr
    if rec.get("responsibility"):
        resp = rec["responsibility"]
    return head, (t + (f" / {resp}" if resp else ""))


def _pages_total(rec: dict, latin: bool) -> str:
    n = rec.get("pages")
    if not n:
        return ""
    return f"{n} p." if latin else f"{n} с."


def _pages_range(rec: dict, latin: bool, dash: str) -> str:
    pr = rec.get("pages_range") or rec.get("pages_in")
    if not pr:
        return ""
    pr = str(pr).replace("-", dash).replace("—", dash).replace("–", dash)
    return f"{'P.' if latin else 'С.'} {pr}"


def _vol_issue(rec: dict, latin: bool) -> str:
    out = []
    if rec.get("volume"):
        out.append(f"{'Vol.' if latin else 'Т.'} {rec['volume']}")
    if rec.get("issue"):
        out.append(f"{'No.' if latin else '№'} {rec['issue']}")
    return ", ".join(out)


def _publication(rec: dict, latin: bool, dash: str, full_city: bool = False) -> str:
    city = _city(rec.get("city"), latin, full_city)
    pub = rec.get("publisher", "")
    year = rec.get("year", "")
    if city and pub:
        s = f"{city} : {pub}"
    else:
        s = city or pub
    if year:
        s = f"{s}, {year}" if s else str(year)
    return s


def _web_tail(rec: dict, o: dict) -> str:
    url = rec.get("url")
    if not url:
        return ""
    ad = rec.get("access_date")
    lab = o["access_label"]
    if o["web_style"] == "access_mode":
        tail = f"Режим доступа: {url}"
    else:
        tail = f"URL: {url}"
    if ad:
        tail += f" ({lab}: {ad})"
    return tail


def format_record(rec: dict, **opts) -> str:
    """Библиографическая запись по ГОСТ 7.1-2003 (или Р 7.0.100-2018: style="7.0.100-2018") для словаря rec."""
    o = _opts(opts)
    s = _format_core(rec, o)
    if o.get("content_type") and "raw" not in rec:
        electronic = bool(rec.get("url")) or (rec.get("type") or "").lower() in ("web", "website", "electronic", "online")
        s = _end(s) + f" {o['dash']} Текст : {'электронный' if electronic else 'непосредственный'}."
    return s


def _format_core(rec: dict, o: dict) -> str:
    dash = o["dash"]
    t = (rec.get("type") or "book").lower()
    if "raw" in rec:
        return rec["raw"].strip()
    latin = rec.get("lang") == "en" or (not is_cyrillic(rec.get("title", "")) and
                                         not any(is_cyrillic(a) for a in rec.get("authors", [])))

    if t in ("book", "multivolume", "textbook", "monograph"):
        head, body = _title_block(rec, o)
        area = []
        if t == "multivolume" and rec.get("volume_title"):
            body += f". {rec.get('volume_label', 'Т.')} {rec.get('volume', '')}. {rec['volume_title']}"
        if rec.get("edition"):
            area.append(rec["edition"])
        area.append(_publication(rec, latin, dash, o["full_city"]))
        area.append(_pages_total(rec, latin))
        if rec.get("series"):
            tail_series = f"({rec['series']})"
        else:
            tail_series = ""
        if rec.get("isbn"):
            tail_isbn = f"ISBN {rec['isbn']}"
        else:
            tail_isbn = ""
        s = (_end(head) + " " if head else "") + _end(body)
        s += " " + dash + " " + _join(area, dash)
        s = _end(s)
        if tail_series:
            s += f" {dash} {tail_series}" + ("." if tail_isbn else "")
        if tail_isbn:
            s += f" {dash} {tail_isbn}"
        if tail_series or tail_isbn:
            s = _end(s) if not s.endswith(")") else s + "."
        web = _web_tail(rec, o)
        if web:
            s += f" {dash} " + _end(web)
        return s

    if t == "article":
        head, body = _title_block(rec, o)
        src = rec["journal"].strip()
        if rec.get("series_journal"):
            src += f". {rec['series_journal']}"
        parts = [str(rec.get("year", "")) if rec.get("year") else "", _vol_issue(rec, latin), _pages_range(rec, latin, dash)]
        parts = [p for p in parts if p]
        s = (_end(head) + " " if head else "") + body + f" // {src}"
        tail = _join(parts, dash)
        s = _end(s) + (f" {dash} " + tail if tail else "")
        s = _end(s)
        web = _web_tail(rec, o)
        if web:
            s += f" {dash} " + _end(web)
        if rec.get("doi"):
            s += f" DOI: {rec['doi']}."
        return s

    if t in ("chapter", "book_chapter", "collection_article"):
        head, body = _title_block(rec, o)
        book = rec["book_title"].strip()
        if rec.get("book_responsibility"):
            # «под ред. П. П. Петрова» требует родительного падежа - его задаёт вызывающий код
            book += " / " + rec["book_responsibility"].strip()
        elif rec.get("book_editors"):
            book += " / " + ("под ред. " if not latin else "ed. by ") + ", ".join(resp_name(e, o) for e in rec["book_editors"])
        area = [_publication(rec, latin, dash, o["full_city"]), _pages_range(rec, latin, dash)]
        s = (_end(head) + " " if head else "") + body + f" // {book}"
        s = _end(s) + f" {dash} " + _join(area, dash)
        return _end(s)

    if t in ("conference", "proceedings_paper"):
        head, body = _title_block(rec, o)
        conf = rec["conference"].strip()
        where = ""
        if rec.get("conf_city") or rec.get("conf_date"):
            where = " (" + ", ".join(x for x in [rec.get("conf_city"), rec.get("conf_date")] if x) + ")"
        area = [_publication(rec, latin, dash, o["full_city"]), _pages_range(rec, latin, dash)]
        s = (_end(head) + " " if head else "") + body + f" // {conf}{where}"
        s = _end(s) + f" {dash} " + _join(area, dash)
        return _end(s)

    if t in ("dissertation", "autoref", "dissertation_abstract"):
        authors = rec.get("authors") or []
        a = authors[0] if authors else ""
        head = head_name(a, o) if a else ""
        degree = rec["degree"]
        spec = rec.get("specialty", "")
        label = "дис. ... " if t == "dissertation" else "автореф. дис. ... "
        body = f"{rec['title'].strip()} : {label}{degree}"
        if spec:
            body += f" : {spec}"
        if a:
            body += f" / {rec.get('full_name') or full_name(a)}"
        place = ", ".join(x for x in [_city(rec.get("city"), latin, o["full_city"]), str(rec.get("year", ""))] if x)
        area = [place, _pages_total(rec, latin)]
        s = (_end(head) + " " if head else "") + body
        s = _end(s) + f" {dash} " + _join(area, dash)
        return _end(s)

    if t in ("standard", "gost"):
        s = f"{rec['number'].strip()} {rec['title'].strip()}"
        s = _end(s)
        area = []
        pub = _publication({**rec, "year": rec.get("year")}, latin, dash, o["full_city"])
        if pub:
            area.append(pub)
        pg = _pages_total(rec, latin)
        if pg:
            area.append(pg)
        if area:
            s += f" {dash} " + _end(_join(area, dash))
        web = _web_tail(rec, o)
        if web:
            s += f" {dash} " + _end(web)
        return s

    if t in ("law", "act", "legal"):
        s = rec["title"].strip()
        act = rec.get("act", "")
        d = rec.get("date")
        if d:
            pd = _parse_date(d)
            dtxt = f"{pd[0]} {_MONTHS[pd[1] - 1]} {pd[2]} г." if pd else str(d)
            act = (act + " " if act else "") + f"от {dtxt}"
        if rec.get("number") and not rec.get("source"):
            act = (act + " " if act else "") + f"№ {rec['number']}"
        elif rec.get("number") and rec.get("law_number", True) and d:
            act = act + f" № {rec['number']}"
        if act:
            s += f" : {act}"
        if rec.get("adopted"):
            s += f" : [{rec['adopted']}]"
        if rec.get("edition"):
            s += f" ({rec['edition']})"
        if rec.get("source"):
            s += f" // {rec['source']}"
            tail = [str(rec.get("year", "")) if rec.get("year") else "",
                    rec.get("issue_text", ""),
                    f"Ст. {rec['article']}" if rec.get("article") else ""]
            tail = [x for x in tail if x]
            if tail:
                s = _end(s) + f" {dash} " + _join(tail, dash)
        s = _end(s)
        web = _web_tail(rec, o)
        if web:
            s += f" {dash} " + _end(web)
        return s

    if t == "patent":
        s = f"Пат. {rec['number']} {rec.get('country', 'Российская Федерация')}"
        if rec.get("ipc"):
            s += f", {rec['ipc']}"
        s = _end(s) + f" {rec['title'].strip()}"
        if rec.get("applicant"):
            s += f" / {rec['applicant']}"
        s = _end(s)
        tail = []
        if rec.get("application_no"):
            seg = f"№ {str(rec['application_no']).lstrip('№ ')}"
            if rec.get("filed"):
                seg += f" ; заявл. {rec['filed']}"
            if rec.get("published"):
                seg += f" ; опубл. {rec['published']}"
            if rec.get("bulletin"):
                seg += f", Бюл. № {str(rec['bulletin']).lstrip('№ ')}"
            tail.append(seg)
        pg = _pages_total(rec, latin)
        if pg:
            tail.append(pg)
        if tail:
            s += f" {dash} " + _end(_join(tail, dash))
        return s

    if t in ("web", "website", "electronic", "online"):
        authors = rec.get("authors") or []
        head = head_name(authors[0], o) if authors and len(authors) <= 3 else ""
        title = rec["title"].strip()
        if rec.get("kind"):                       # «официальный сайт», «сайт» (Р 7.0.100-2018)
            title += f" : {rec['kind'].strip()}"
        if rec.get("site") and rec.get("site") != title:
            title = f"{title} // {rec['site']}"
        marker = " [Электронный ресурс]" if rec.get("electronic_label", False) else ""
        s = (_end(head) + " " if head else "") + title + marker
        s = _end(s)
        place = ", ".join(x for x in [_city(rec.get("city"), latin, o["full_city"]),
                                      str(rec["year"]) if rec.get("year") else ""] if x)
        if place:
            s += f" {dash} " + _end(place)
        web = _web_tail(rec, o)
        if web:
            s += f" {dash} " + _end(web)
        return s

    raise ValueError(f"Неизвестный тип записи: {t!r}")


def sort_key(rec_or_text: Any, o: dict | None = None) -> tuple:
    o = {**DEFAULT_OPTS, **(o or {})}
    if isinstance(rec_or_text, dict):
        text = rec_or_text.get("raw") or format_record(rec_or_text, **o)
    else:
        text = str(rec_or_text)
    t = text.strip()
    cyr = is_cyrillic(t[:30])
    norm = t.lower().replace("ё", "е")
    return (0 if cyr else 1, norm)


def sort_records(items: list[Any], **opts) -> list[Any]:
    """Алфавитный порядок: сначала кириллица, затем латиница (ГОСТ 7.1-2003, п. 6.2/прил.)."""
    return sorted(items, key=lambda r: sort_key(r, opts))


# ---------------------------- ссылки (ГОСТ Р 7.0.5-2008) ------------------------------
def cite(nums: int | list[int], pages: str | None = None, style: str = "[{}]", group_sep: str = "; ",
         range_mode: str = "inner", range_dash: str = "–") -> str:
    """Затекстовая ссылка (ГОСТ Р 7.0.5-2008, ГОСТ 7.32 п. 6.9): [3], [3, с. 15], [1, 5], [1–3].
    pages относится к ПЕРВОМУ номеру: [1, с. 15; 2] (группы сведений разделяют точкой с запятой).
    range_mode="outer" - диапазон отдельными отсылками, как в примере ГОСТ 7.32 п. 6.9.3: [1]—[4]."""
    if isinstance(nums, int):
        nums = [nums]
    if pages:
        pages = re.sub(r"^\s*[сСcC]\.\s*", "", str(pages))
    first = nums[0]
    if pages and len(nums) > 1:
        rest = [n for n in dict.fromkeys(nums[1:]) if n != first]
        inner = f"{first}, с. {pages}" + "".join(f"{group_sep}{n}" for n in rest)
        return style.replace("{n}", inner).replace("{}", inner)
    nums = sorted(set(nums))
    # сжать подряд идущие диапазоны (3+ подряд)
    parts, i = [], 0
    while i < len(nums):
        j = i
        while j + 1 < len(nums) and nums[j + 1] == nums[j] + 1:
            j += 1
        if j - i >= 2:
            parts.append((nums[i], nums[j]))
        else:
            parts.extend((n, n) for n in nums[i:j + 1])
        i = j + 1
    if range_mode == "outer":
        def one(a):
            return style.replace("{n}", str(a)).replace("{}", str(a))
        chunks = [one(a) if a == b else f"{one(a)}—{one(b)}" for a, b in parts]
        out = ", ".join(chunks)
        if pages:
            out = style.replace("{n}", f"{nums[0]}, с. {pages}").replace("{}", f"{nums[0]}, с. {pages}")
        return out
    inner = ", ".join(str(a) if a == b else f"{a}{range_dash}{b}" for a, b in parts)
    if pages:
        inner += f", с. {pages}"
    return style.replace("{n}", inner).replace("{}", inner)


def footnote_first(record_text: str, pages: str | None = None, dash: str = "–") -> str:
    """Первичная подстрочная ссылка (Р 7.0.5-2008): запись + конкретная страница. Общий объём («– 320 с.»)
    при ссылке на страницу не приводят: «Михайлов С.А. Изучение улиц Москвы. М., 2002. С. 21.»"""
    s = record_text.strip().rstrip(".")
    if pages:
        s = re.sub(r"\.?\s*[–—-]\s*\d+\s*(?:с|p)\s*$", "", s).rstrip(".")
    return s + (f". {dash} С. {pages}." if pages else ".")


def footnote_repeat(kind: str = "ibid", pages: str | None = None, short_title: str | None = None,
                    author: str | None = None, dash: str | None = None) -> str:
    """Повторные подстрочные ссылки (Р 7.0.5-2008, разд. 8), по образцам стандарта: «Там же. С. 250.»,
    «Мигунова Т.Л. Указ. соч. С. 364.». dash="–" даст «Там же. – С. 250.» (разделитель областей по 7.1)."""
    sep = f" {dash} " if dash else " "
    if kind == "ibid":
        return "Там же." if not pages else f"Там же.{sep}С. {pages}."
    if kind == "op_cit":
        base = f"{author} " if author else ""
        return f"{base}Указ. соч.{sep}С. {pages}." if pages else f"{base}Указ. соч."
    if kind == "short":
        return f"{author}. {short_title}.{sep}С. {pages}." if pages else f"{author}. {short_title}."
    raise ValueError(kind)


# --------------------- простая проверка готовой строки записи --------------------------
def lint_record_text(s: str) -> list[str]:
    """Эвристики для уже готовой строки списка источников (для валидатора)."""
    issues = []
    t = s.strip()
    if not t:
        return issues
    if not t.endswith((".", ")")) and "URL" not in t:
        issues.append("запись не заканчивается точкой")
    if re.search(r"https?://", t) and "URL" not in t and "Режим доступа" not in t:
        issues.append("для электронного ресурса нужно «URL: ...» (или «Режим доступа: ...»)")
    if re.search(r"https?://", t) and "обращения" not in t:
        issues.append("для электронного ресурса указывают дату обращения: «(дата обращения: дд.мм.гггг)»")
    if " - " in t and " – " not in t and " — " not in t:
        issues.append("области описания разделяют « – » (тире с пробелами), а не дефисом")
    no_url = re.sub(r"(?:https?|ftp)://\S+|www\.\S+", "", t)
    if "//" in no_url and not re.search(r"\s//\s", no_url):
        issues.append("перед «//» и после него нужны пробелы")
    if re.search(r"(?:\bМ\.|\bСПб\.|\bЛ\.|\b[А-ЯЁ][а-яё]{2,})(?<!обращения)(?<!доступа):\s*[«\"]?[А-ЯЁA-Z]", no_url):
        issues.append("двоеточие перед издательством отделяют пробелами с обеих сторон: «М. : Наука»")
    if re.search(r"\b\w+,\s*[А-ЯЁA-Z]\.[А-ЯЁA-Z]\.", t) is None and re.search(r"[А-ЯЁ][а-яё]+\s+[А-ЯЁ][а-яё]+\s+[А-ЯЁ][а-яё]+\.", t[:60]):
        issues.append("похоже, ФИО автора записано полностью: нужны инициалы «Фамилия, И. О.»")
    return issues


if __name__ == "__main__":
    from cli_util import utf8_console; utf8_console()
    demo = [
        {"type": "book", "authors": ["Иванов Иван Иванович", "Петров П. П."], "title": "Основы теории управления",
         "kind": "учебник для вузов", "edition": "3-е изд., перераб. и доп.", "city": "Москва", "publisher": "Юрайт",
         "year": 2020, "pages": 320},
        {"type": "article", "authors": ["Гуреев В. Н.", "Мазов Н. А."], "title": "Использование библиометрии для оценки значимости журналов",
         "journal": "Научно-техническая информация. Сер. 1", "year": 2015, "issue": 2, "pages_range": "8-19"},
        {"type": "web", "title": "Росстандарт", "url": "https://www.rst.gov.ru", "access_date": "15.10.2026"},
        {"type": "standard", "number": "ГОСТ 7.32–2017", "title": "Система стандартов по информации, библиотечному и издательскому делу. Отчет о научно-исследовательской работе. Структура и правила оформления",
         "city": "Москва", "publisher": "Стандартинформ", "year": 2018, "pages": 32},
    ]
    for r in sort_records(demo):
        print(format_record(r))
