#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Шапка Markdown-файла (YAML front matter) без внешних библиотек.

    from front_matter import split_front_matter, parse_yaml
    meta, body, body_line = split_front_matter(text)   # body_line - номер строки, с которой начинается тело

Поддерживается подмножество YAML, которого хватает для шапки работы: «ключ: значение», вложенные словари
по отступам, списки «- …» (из значений и из словарей), «[a, b]» и «{a: 1}» в строку, многострочные
значения «|» и «>», строки в кавычках, комментарии «# …», true/false, числа. Если установлен PyYAML,
используется он.
"""
from __future__ import annotations

import re


class FrontMatterError(ValueError):
    pass


def split_front_matter(text: str) -> tuple[dict, str, int]:
    """(метаданные, тело, номер первой строки тела с 1). Шапка - между строками «---» в начале файла."""
    text = text.lstrip("﻿")
    lines = text.split("\n")
    if not lines or lines[0].strip() != "---":
        return {}, text, 1
    for k in range(1, len(lines)):
        if lines[k].strip() in ("---", "..."):
            meta = parse_yaml("\n".join(lines[1:k]))
            if not isinstance(meta, dict):
                raise FrontMatterError("шапка должна быть словарём «ключ: значение»")
            return meta, "\n".join(lines[k + 1:]), k + 2
    raise FrontMatterError("шапка начинается с «---», но не закрыта второй строкой «---»")


def parse_yaml(text: str):
    try:
        import yaml  # type: ignore
        return yaml.safe_load(text) or {}
    except ImportError:
        pass
    except Exception as e:  # синтаксическая ошибка - сообщаем понятно
        raise FrontMatterError(f"ошибка в шапке: {e}") from e
    lines = []
    for n, raw in enumerate(text.split("\n"), 1):
        line = _strip_comment(raw.rstrip())
        if line.strip():
            lines.append((n, len(line) - len(line.lstrip(" ")), line.strip(), raw))
        else:
            lines.append((n, -1, "", raw))   # пустая строка (важна внутри «|»)
    obj, _ = _parse_block(lines, 0, 0)
    return obj if obj is not None else {}


# --------------------------------------------------------------------------- внутреннее --
def _strip_comment(line: str) -> str:
    out, q = [], None
    for i, ch in enumerate(line):
        if q:
            out.append(ch)
            if ch == q:
                q = None
            continue
        if ch in "\"'" and (i == 0 or line[i - 1] in " :[{,-"):
            q = ch
        elif ch == "#" and (i == 0 or line[i - 1] == " "):
            break
        out.append(ch)
    return "".join(out)


def _next_content(lines, i):
    while i < len(lines) and lines[i][1] < 0:
        i += 1
    return i


def _parse_block(lines, i, indent):
    i = _next_content(lines, i)
    if i >= len(lines):
        return None, i
    _, ind, s, _ = lines[i]
    if ind < indent:
        return None, i
    if s.startswith("- ") or s == "-":
        return _parse_list(lines, i, ind)
    return _parse_map(lines, i, ind)


_KEY = re.compile(r"^((?:\"[^\"]*\"|'[^']*'|[^:#\[\]{}]+?))\s*:(?:\s+(.*))?$")


def _parse_map(lines, i, indent):
    out: dict = {}
    while True:
        i = _next_content(lines, i)
        if i >= len(lines):
            break
        n, ind, s, _ = lines[i]
        if ind < indent:
            break
        if ind > indent:
            raise FrontMatterError(f"строка {n}: лишний отступ")
        if s.startswith("- "):
            break
        m = _KEY.match(s)
        if not m:
            raise FrontMatterError(f"строка {n}: ожидалось «ключ: значение», а не «{s}»")
        key = _unquote(m.group(1).strip())
        rest = (m.group(2) or "").strip()
        i += 1
        if rest in ("|", "|-", ">", ">-", "|+", ">+"):
            val, i = _block_scalar(lines, i, indent, folded=rest.startswith(">"))
        elif rest == "":
            j = _next_content(lines, i)
            if j < len(lines) and (lines[j][1] > indent or (lines[j][1] == indent and lines[j][2].startswith("- "))):
                val, i = _parse_block(lines, j, lines[j][1])
            else:
                val = None
        else:
            val = _scalar(rest, n)
        out[key] = val
    return out, i


def _parse_list(lines, i, indent):
    out: list = []
    while True:
        i = _next_content(lines, i)
        if i >= len(lines):
            break
        n, ind, s, raw = lines[i]
        if ind < indent or not (s.startswith("- ") or s == "-"):
            break
        if ind > indent:
            raise FrontMatterError(f"строка {n}: лишний отступ в списке")
        item = s[1:].strip()
        if not item:
            val, i = _parse_block(lines, i + 1, indent + 1)
            out.append(val)
            continue
        if _KEY.match(item) and not item.startswith(("\"", "'", "[", "{")):
            # элемент-словарь: «- ключ: значение» и следующие строки с отступом элемента
            sub_indent = ind + (len(s) - len(item))
            fake = list(lines)
            fake[i] = (n, sub_indent, item, raw)
            val, i = _parse_map(fake, i, sub_indent)
            out.append(val)
            continue
        out.append(_scalar(item, n))
        i += 1
    return out, i


def _block_scalar(lines, i, parent_indent, folded):
    body = []
    block_indent = None
    while i < len(lines):
        n, ind, s, raw = lines[i]
        if ind >= 0 and ind <= parent_indent:
            break
        if ind < 0:
            body.append("")
            i += 1
            continue
        if block_indent is None:
            block_indent = ind
        body.append(raw[block_indent:].rstrip())
        i += 1
    while body and not body[-1]:
        body.pop()
    if folded:
        paras, cur = [], []
        for ln in body:
            if ln:
                cur.append(ln.strip())
            else:
                paras.append(" ".join(cur))
                cur = []
        paras.append(" ".join(cur))
        return "\n".join(p for p in paras), i
    return "\n".join(body), i


def _unquote(s: str) -> str:
    if len(s) >= 2 and s[0] == s[-1] == '"':
        return bytes(s[1:-1], "utf-8").decode("unicode_escape").encode("latin-1").decode("utf-8") \
            if "\\" in s else s[1:-1]
    if len(s) >= 2 and s[0] == s[-1] == "'":
        return s[1:-1].replace("''", "'")
    return s


def _split_flow(s: str) -> list[str]:
    parts, cur, depth, q = [], [], 0, None
    for ch in s:
        if q:
            cur.append(ch)
            if ch == q:
                q = None
            continue
        if ch in "\"'":
            q = ch
        elif ch in "[{":
            depth += 1
        elif ch in "]}":
            depth -= 1
        elif ch == "," and depth == 0:
            parts.append("".join(cur).strip())
            cur = []
            continue
        cur.append(ch)
    if "".join(cur).strip():
        parts.append("".join(cur).strip())
    return parts


def _scalar(s: str, n: int = 0):
    s = s.strip()
    if s.startswith("[") and s.endswith("]"):
        return [_scalar(x, n) for x in _split_flow(s[1:-1])]
    if s.startswith("{") and s.endswith("}"):
        out = {}
        for part in _split_flow(s[1:-1]):
            m = _KEY.match(part)
            if not m:
                raise FrontMatterError(f"строка {n}: не разобран элемент «{part}»")
            out[_unquote(m.group(1).strip())] = _scalar(m.group(2) or "", n)
        return out
    if (s.startswith('"') and s.endswith('"')) or (s.startswith("'") and s.endswith("'")):
        return _unquote(s)
    low = s.lower()
    if low in ("true", "yes", "on"):
        return True
    if low in ("false", "no", "off"):
        return False
    if low in ("null", "~", ""):
        return None
    if re.fullmatch(r"-?\d+", s):
        return int(s)
    if re.fullmatch(r"-?\d+\.\d+", s):
        return float(s)
    return s


if __name__ == "__main__":
    import json
    import sys
    from cli_util import utf8_console
    utf8_console()
    meta, body, line = split_front_matter(open(sys.argv[1], encoding="utf-8").read())
    print(json.dumps(meta, ensure_ascii=False, indent=2))
    print("тело начинается со строки", line)
