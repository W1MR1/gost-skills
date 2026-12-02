#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Титульные листы вузов: шаблоны .docx с полями {{поле}}.

Заполнение (используется md2docx.py):
    filled_doc, missing = fill(path, {"student": "Козлов Н. С.", "group": "2бИТС3", ...})

Новый шаблон из заполненного титула вуза (один раз на вуз и вид работы):
    python title_templates.py make sample.docx --id madi_lab --university МАДИ --work лабораторная \\
        --map "Козлов Н.С.=student" --map "2бИТС3=group" --map "2026=year" ...
    python title_templates.py list                       # какие шаблоны есть
    python title_templates.py fields madi_lab            # какие поля у шаблона

Поля пишутся в шаблоне как {{поле}} (значение как есть) или {{поле|upper}} (прописными).
Вёрстка титула при создании шаблона «замораживается»: выравнивание, интервалы, отступы, шрифт и размер
каждого абзаца записываются прямо в абзац, поэтому стили ГОСТ основного текста титул не сдвигают.
"""
from __future__ import annotations

import argparse
import copy
import json
import os
import re
import sys

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

from docx import Document  # noqa: E402
from docx.oxml import OxmlElement  # noqa: E402
from docx.oxml.ns import qn  # noqa: E402
from docx.shared import Cm, Pt  # noqa: E402
from docx.text.paragraph import Paragraph  # noqa: E402

PH = re.compile(r"\{\{\s*([\w-]+)\s*(?:\|\s*(upper|lower))?\s*\}\}")


def default_dir() -> str:
    return os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))), "templates", "title_pages")


def load_registry(tdir: str | None = None) -> dict:
    tdir = tdir or default_dir()
    path = os.path.join(tdir, "registry.json")
    if not os.path.exists(path):
        return {}
    with open(path, encoding="utf-8") as f:
        return json.load(f)


def save_registry(reg: dict, tdir: str | None = None) -> None:
    tdir = tdir or default_dir()
    os.makedirs(tdir, exist_ok=True)
    with open(os.path.join(tdir, "registry.json"), "w", encoding="utf-8") as f:
        json.dump(reg, f, ensure_ascii=False, indent=2)
        f.write("\n")


def _dirs(tdir: str | None) -> list[str]:
    """Папка пользователя (если задана), затем шаблоны навыка."""
    out = [d for d in (tdir, default_dir()) if d]
    return list(dict.fromkeys(os.path.abspath(d) for d in out))


def available(tdir: str | None = None) -> list[str]:
    names: set[str] = set()
    for d in _dirs(tdir):
        names.update(load_registry(d))
    return sorted(names)


def find_template(tid: str, tdir: str | None = None):
    """(путь к .docx, запись реестра) или (None, None). Ищет в tdir, затем в шаблонах навыка;
    tid может быть и путём к .docx с полями {{…}}."""
    if tid.lower().endswith(".docx") and os.path.exists(tid):
        return tid, {}
    for d in _dirs(tdir):
        entry = load_registry(d).get(tid)
        if entry is None:
            continue
        path = os.path.join(d, entry.get("file", f"{tid}.docx"))
        if os.path.exists(path):
            return path, entry
    return None, None


# ---------------------------------------------------------------------- заполнение --
def _all_paragraphs(doc):
    yield from doc.element.body.iter(qn("w:p"))
    for s in doc.sections:
        for hf in (s.header, s.footer, s.first_page_header, s.first_page_footer):
            try:
                if not hf.is_linked_to_previous:
                    yield from hf._element.iter(qn("w:p"))
            except Exception:
                pass


def template_fields(path: str) -> list[str]:
    doc = Document(path)
    out = []
    for p in _all_paragraphs(doc):
        txt = "".join(t.text or "" for t in p.iter(qn("w:t")))
        for m in PH.finditer(txt):
            if m.group(1) not in out:
                out.append(m.group(1))
    return out


def fill(path: str, fields: dict, entry: dict | None = None):
    """Документ с заполненным титулом и список незаполненных полей (на их месте - «[поле]»)."""
    doc = Document(path)
    values = {}
    for k, v in ((entry or {}).get("defaults") or {}).items():
        values[k] = v
    for k, v in (fields or {}).items():
        if v is not None:
            values[k] = v
    missing: list[str] = []

    def repl(m, before: str, after: str):
        key, mode = m.group(1), m.group(2)
        if key not in values or values[key] in ("", None):
            if key not in missing:
                missing.append(key)
            return f"[{key}]"
        v = str(values[key])
        # «{{discipline}}» в шаблоне уже в кавычках - кавычки из значения убираем
        if before.endswith("«") and after.startswith("»"):
            v = v.strip().strip("«»\"")
        if mode == "upper":
            v = v.upper()
        elif mode == "lower":
            v = v.lower()
        return v

    for p in _all_paragraphs(doc):
        for t in p.iter(qn("w:t")):
            if t.text and "{{" in t.text:
                s = t.text
                out, pos = [], 0
                for m in PH.finditer(s):
                    out.append(s[pos:m.start()])
                    out.append(repl(m, s[:m.start()], s[m.end():]))
                    pos = m.end()
                out.append(s[pos:])
                new = "".join(out)
                if "\n" in new:   # многострочное значение - разрывы строк
                    r = t.getparent()
                    parts = new.split("\n")
                    t.text = parts[0]
                    anchor = t
                    for part in parts[1:]:
                        br = OxmlElement("w:br")
                        anchor.addnext(br)
                        nt = OxmlElement("w:t")
                        nt.set(qn("xml:space"), "preserve")
                        nt.text = part
                        br.addnext(nt)
                        anchor = nt
                    del r
                else:
                    t.text = new
                t.set(qn("xml:space"), "preserve")
    return doc, missing


# ------------------------------------------------------------------- создание шаблона --
def _title_zone(doc) -> list:
    """Элементы тела, образующие титульный лист (до первого заголовка, содержания, разрыва страницы или
    раздела)."""
    import docx_inspect as di
    infos = di.classify_document(doc)
    zone_ps = [i.paragraph._p for i in infos if i.extra.get("title_page")]
    body = doc.element.body
    kids = [el for el in body.iterchildren() if el.tag != qn("w:sectPr")]
    if not zone_ps:
        # нет признаков конца титула - берём всё до первого разрыва страницы
        out = []
        for el in kids:
            out.append(el)
            if any(b.get(qn("w:type")) == "page" for b in el.iter(qn("w:br"))) or el.find(".//" + qn("w:sectPr")) is not None:
                break
        return out
    last = zone_ps[-1]
    top = last
    while top.getparent() is not body:
        top = top.getparent()
    end = kids.index(top)
    return kids[:end + 1]


def _freeze_paragraph(doc, p: Paragraph, dsize: float, dfont: str | None):
    """Записать в абзац его фактическое (с учётом стилей) форматирование."""
    import docx_inspect as di
    pf = p.paragraph_format
    al = di.eff_alignment(doc, p)
    ls, rule = di.eff_line_spacing(doc, p)
    dd = di._docdefaults(doc)
    dsp = dd.find(".//" + qn("w:pPrDefault") + "/" + qn("w:pPr") + "/" + qn("w:spacing")) if dd is not None else None

    def space(attr):
        v = di.eff_pf(doc, p, "space_" + attr)
        if v is not None:
            return v.pt
        if dsp is not None and dsp.get(qn(f"w:{attr}")):
            return int(dsp.get(qn(f"w:{attr}"))) / 20
        return 0.0
    before, after = space("before"), space("after")
    first = di.eff_indent_cm(doc, p, "first_line_indent")
    left = di.eff_indent_cm(doc, p, "left_indent")
    right = di.eff_indent_cm(doc, p, "right_indent")
    sname, ssize, sbold, sitalic, scaps = di.style_font(doc, p.style)
    runs = [(r, di.run_font(doc, p, r)) for r in p.runs]
    # стиль абзаца -> Normal, всё фактическое - прямо в абзац
    try:
        p.style = doc.styles["Normal"]
    except KeyError:
        pass
    ppr = p._p.get_or_add_pPr()
    for tag in ("w:outlineLvl", "w:numPr"):
        for e in ppr.findall(qn(tag)):
            ppr.remove(e)
    from ooxml import ALIGN
    if al in ALIGN:
        p.alignment = ALIGN[al]
    if rule == "auto":
        pf.line_spacing = ls
    else:
        from docx.enum.text import WD_LINE_SPACING
        pf.line_spacing_rule = WD_LINE_SPACING.EXACTLY if rule == "exact" else WD_LINE_SPACING.AT_LEAST
        pf.line_spacing = Pt(ls)
    pf.space_before, pf.space_after = Pt(before), Pt(after)
    pf.first_line_indent = Cm(first)
    pf.left_indent = Cm(left)
    pf.right_indent = Cm(right)
    for r, f in runs:
        rpr = r._r.get_or_add_rPr()
        from ooxml import set_rfonts
        if f.get("name") and not str(f["name"]).startswith("theme:"):
            set_rfonts(rpr, f["name"])
        elif dfont:
            set_rfonts(rpr, dfont)
        r.font.size = Pt(f.get("size") or ssize or dsize)
        r.font.bold = bool(f.get("bold"))
        r.font.italic = bool(f.get("italic"))
        if f.get("caps"):
            r.font.all_caps = True
    # знак абзаца (высота пустой строки) - тем же шрифтом
    mark = ppr.find(qn("w:rPr"))
    if mark is None:
        mark = OxmlElement("w:rPr")
        ppr.append(mark)
    from ooxml import set_rfonts
    set_rfonts(mark, (sname if sname and not str(sname).startswith("theme:") else dfont) or "Times New Roman")
    for e in mark.findall(qn("w:sz")):
        mark.remove(e)
    sz = OxmlElement("w:sz")
    sz.set(qn("w:val"), str(int(round((ssize or dsize) * 2))))
    mark.append(sz)


def _replace_span(p: Paragraph, literal: str, placeholder: str) -> int:
    """Заменить literal (может быть разбит на несколько run) на placeholder одним run с форматированием
    первого затронутого run. Возвращает число замен."""
    n = 0
    while True:
        runs = list(p.runs)
        texts = [r.text for r in runs]
        full = "".join(texts)
        i = full.find(literal)
        if i < 0:
            return n
        j = i + len(literal)
        pos, first = 0, True
        for r, t in zip(runs, texts):
            a, b = pos, pos + len(t)
            pos = b
            if b <= i or a >= j:
                continue
            s, e = max(i, a) - a, min(j, b) - a
            if first:
                r.text = t[:s] + placeholder + t[e:]
                first = False
            else:
                r.text = t[:s] + t[e:]
        n += 1


def make_template(sample: str, out: str, mapping: list[tuple[str, str]]) -> dict:
    """Шаблон из заполненного титула: зона титула, замороженная вёрстка, поля вместо значений."""
    import docx_inspect as di
    doc = Document(sample)
    dfont, dsize = di.default_font(doc)
    dsize = dsize or 10.0
    if dfont and str(dfont).startswith("theme:"):
        dfont = None
    zone = _title_zone(doc)
    zone_set = set(id(e) for e in zone)
    body = doc.element.body
    # 1) заморозить вёрстку абзацев титула (и в таблицах титула)
    for el in zone:
        ps = [el] if el.tag == qn("w:p") else list(el.iter(qn("w:p")))
        for pe in ps:
            _freeze_paragraph(doc, Paragraph(pe, doc._body), dsize, dfont)
    # 2) удалить всё после титула (последний sectPr тела остаётся)
    for el in list(body.iterchildren()):
        if el.tag != qn("w:sectPr") and id(el) not in zone_set:
            body.remove(el)
    # разрыв страницы и разрыв раздела в конце титула не нужны: тело начнётся с новой страницы само
    for el in zone:
        for br in list(el.iter(qn("w:br"))):
            if br.get(qn("w:type")) == "page":
                br.getparent().remove(br)
        for sp in list(el.iter(qn("w:sectPr"))):
            if sp.getparent() is not None and sp.getparent().tag == qn("w:pPr"):
                sp.getparent().remove(sp)
        for lr in list(el.iter(qn("w:lastRenderedPageBreak"))):
            lr.getparent().remove(lr)
    # хвостовые пустые абзацы титула убрать (они выталкивали тело на следующую страницу)
    kids = [el for el in body.iterchildren() if el.tag != qn("w:sectPr")]
    while kids and kids[-1].tag == qn("w:p") and not "".join(t.text or "" for t in kids[-1].iter(qn("w:t"))).strip() \
            and kids[-1].find(".//" + qn("w:drawing")) is None:
        body.remove(kids[-1])
        kids.pop()
    # 3) значения -> поля
    found = {}
    for literal, field in mapping:
        ph = "{{" + field + "}}"
        cnt = 0
        for pe in body.iter(qn("w:p")):
            cnt += _replace_span(Paragraph(pe, doc._body), literal, ph)
        found[field] = cnt
    os.makedirs(os.path.dirname(os.path.abspath(out)), exist_ok=True)
    doc.save(out)
    return found


def main(argv=None) -> int:
    from cli_util import utf8_console
    utf8_console()
    ap = argparse.ArgumentParser(description="Шаблоны титульных листов: list | fields ID | make SAMPLE ...")
    sub = ap.add_subparsers(dest="cmd", required=True)
    sub.add_parser("list")
    f = sub.add_parser("fields")
    f.add_argument("id")
    mk = sub.add_parser("make", help="шаблон из .docx с заполненным титулом вуза")
    mk.add_argument("sample")
    mk.add_argument("--id", required=True, help="латиницей: вуз_вид, например madi_lab, mgu_course")
    mk.add_argument("--map", action="append", default=[], metavar="ЗНАЧЕНИЕ=поле",
                    help="значение с титула и имя поля: «Козлов Н.С.=student»; повторяется")
    mk.add_argument("--university", default="")
    mk.add_argument("--work", default="", help="лабораторная | курсовая | ВКР | практика | реферат | ...")
    mk.add_argument("--notes", default="")
    mk.add_argument("--dir", default=None, help="папка шаблонов (по умолчанию templates/title_pages навыка)")
    a = ap.parse_args(argv)
    tdir = getattr(a, "dir", None) or default_dir()
    if a.cmd == "list":
        found = False
        for d in _dirs(getattr(a, "dir", None)):
            for k, v in load_registry(d).items():
                found = True
                print(f"{k}: {v.get('university', '')}, {v.get('work', '')}; поля: {', '.join(v.get('fields', []))}"
                      f"  [{d}]")
        if not found:
            print("Шаблонов нет")
        return 0
    if a.cmd == "fields":
        path, entry = find_template(a.id, tdir)
        if not path:
            print("Нет шаблона", a.id, file=sys.stderr)
            return 1
        print(", ".join(template_fields(path)))
        if entry and entry.get("notes"):
            print("Заметки:", entry["notes"])
        if entry and entry.get("defaults"):
            print("По умолчанию:", json.dumps(entry["defaults"], ensure_ascii=False))
        return 0
    mapping = []
    for m in a.map:
        if "=" not in m:
            print("--map: нужно «значение=поле»:", m, file=sys.stderr)
            return 1
        lit, _, field = m.rpartition("=")
        mapping.append((lit, field.strip()))
    if not getattr(a, "dir", None):
        try:
            os.makedirs(tdir, exist_ok=True)
            writable = os.access(tdir, os.W_OK)
        except OSError:
            writable = False
        if not writable:   # папка навыка только для чтения (песочница): шаблон - в рабочую папку
            tdir = os.path.abspath("title_templates")
            print(f"Папка навыка недоступна для записи - шаблон сохраняется в {tdir}; "
                  "при сборке передайте --templates с этой папкой")
    out = os.path.join(tdir, f"{a.id}.docx")
    found = make_template(a.sample, out, mapping)
    reg = load_registry(tdir)
    reg[a.id] = {"file": f"{a.id}.docx", "university": a.university, "work": a.work,
                 "fields": template_fields(out), "notes": a.notes}
    save_registry(reg, tdir)
    print("Шаблон:", out)
    for field, cnt in found.items():
        print(f"  {{{{{field}}}}}: {'заменено ' + str(cnt) if cnt else 'НЕ НАЙДЕНО в титуле - проверьте значение'}")
    print("Поля шаблона:", ", ".join(reg[a.id]["fields"]))
    print("Дальше: соберите пробный документ с этими полями и сравните титул с оригиналом (render_check --png)")
    return 0


if __name__ == "__main__":
    sys.exit(main())
