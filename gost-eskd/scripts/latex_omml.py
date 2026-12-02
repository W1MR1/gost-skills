#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Встроенный преобразователь LaTeX -> OMML (формулы Word) без pandoc.

    from latex_omml import latex_to_omml
    el = latex_to_omml(r"\\rho = \\frac{m}{V}")      # lxml-элемент m:oMath; ValueError, если запись не поддерживается

Поддерживается то, что обычно встречается в отчётах и курсовых: индексы и степени (^ _), дроби (\\frac,
\\dfrac, \\tfrac, \\binom), корни (\\sqrt, \\sqrt[n]), суммы, произведения и интегралы с пределами (\\sum,
\\prod, \\int, \\iint, \\oint ...), \\lim и функции (\\sin, \\ln, \\log_2, \\max ...), греческие буквы, знаки
операций и отношений, скобки \\left( ... \\right), акценты (\\hat, \\bar, \\vec, \\dot, \\tilde, \\overline),
\\text{...}, \\mathrm / \\mathbf / \\operatorname, матрицы (pmatrix, bmatrix, vmatrix, matrix), cases,
aligned / gathered (несколько строк). Кириллица в формуле (индексы «ср», «max» по-русски) - прямым шрифтом.
"""
from __future__ import annotations

import re

from lxml import etree

M = "http://schemas.openxmlformats.org/officeDocument/2006/math"
W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
NSMAP = {"m": M, "w": W}

GREEK = {
    "alpha": "α", "beta": "β", "gamma": "γ", "delta": "δ", "epsilon": "ϵ", "varepsilon": "ε", "zeta": "ζ",
    "eta": "η", "theta": "θ", "vartheta": "ϑ", "iota": "ι", "kappa": "κ", "lambda": "λ", "mu": "μ", "nu": "ν",
    "xi": "ξ", "pi": "π", "varpi": "ϖ", "rho": "ρ", "varrho": "ϱ", "sigma": "σ", "varsigma": "ς", "tau": "τ",
    "upsilon": "υ", "phi": "ϕ", "varphi": "φ", "chi": "χ", "psi": "ψ", "omega": "ω",
    "Gamma": "Γ", "Delta": "Δ", "Theta": "Θ", "Lambda": "Λ", "Xi": "Ξ", "Pi": "Π", "Sigma": "Σ",
    "Upsilon": "Υ", "Phi": "Φ", "Psi": "Ψ", "Omega": "Ω",
}
SYMBOLS = {
    "cdot": "⋅", "times": "×", "div": "÷", "pm": "±", "mp": "∓", "ast": "∗", "star": "⋆", "circ": "∘",
    "bullet": "∙", "leq": "≤", "le": "≤", "geq": "≥", "ge": "≥", "neq": "≠", "ne": "≠", "approx": "≈",
    "equiv": "≡", "sim": "∼", "simeq": "≃", "cong": "≅", "propto": "∝", "ll": "≪", "gg": "≫",
    "infty": "∞", "partial": "∂", "nabla": "∇", "to": "→", "rightarrow": "→", "leftarrow": "←",
    "Rightarrow": "⇒", "Leftarrow": "⇐", "Leftrightarrow": "⇔", "leftrightarrow": "↔", "mapsto": "↦",
    "uparrow": "↑", "downarrow": "↓", "ldots": "…", "cdots": "⋯", "dots": "…", "vdots": "⋮", "ddots": "⋱",
    "in": "∈", "notin": "∉", "ni": "∋", "subset": "⊂", "supset": "⊃", "subseteq": "⊆", "supseteq": "⊇",
    "cup": "∪", "cap": "∩", "setminus": "∖", "emptyset": "∅", "varnothing": "∅", "forall": "∀", "exists": "∃",
    "neg": "¬", "lnot": "¬", "land": "∧", "wedge": "∧", "lor": "∨", "vee": "∨", "oplus": "⊕", "otimes": "⊗",
    "perp": "⊥", "parallel": "∥", "angle": "∠", "degree": "°", "prime": "′", "hbar": "ℏ", "ell": "ℓ",
    "Re": "ℜ", "Im": "ℑ", "aleph": "ℵ", "triangle": "△", "square": "□", "therefore": "∴", "because": "∵",
    "langle": "⟨", "rangle": "⟩", "lfloor": "⌊", "rfloor": "⌋", "lceil": "⌈", "rceil": "⌉",
    "vert": "|", "mid": "∣", "Vert": "‖", "|": "‖", "{": "{", "}": "}", "%": "%", "$": "$", "#": "#", "&": "&",
    "_": "_", "lbrace": "{", "rbrace": "}", "backslash": "∖", "colon": ":",
    ",": "\u2009", ":": "\u205f", ";": "\u2004", " ": " ", "quad": "\u2003", "qquad": "\u2003\u2003", "!": "",
    "enspace": "\u2002",
}
NARY = {"sum": ("∑", "undOvr"), "prod": ("∏", "undOvr"), "coprod": ("∐", "undOvr"),
        "bigcup": ("⋃", "undOvr"), "bigcap": ("⋂", "undOvr"), "bigoplus": ("⨁", "undOvr"),
        "int": ("∫", "subSup"), "iint": ("∬", "subSup"), "iiint": ("∭", "subSup"), "oint": ("∮", "subSup")}
FUNCS = {"sin", "cos", "tan", "tg", "cot", "ctg", "sec", "csc", "cosec", "arcsin", "arccos", "arctan", "arctg",
         "arcctg", "sinh", "cosh", "tanh", "coth", "sh", "ch", "th", "cth", "ln", "lg", "log", "exp", "max", "min",
         "sup", "inf", "lim", "limsup", "liminf", "det", "dim", "ker", "deg", "arg", "gcd", "Pr", "sgn", "sign",
         "mod"}
LIM_FUNCS = {"lim", "limsup", "liminf", "max", "min", "sup", "inf"}   # пределы - под знаком
ACCENTS = {"hat": "\u0302", "widehat": "\u0302", "tilde": "\u0303", "widetilde": "\u0303", "bar": "\u0305",
           "vec": "\u20d7", "dot": "\u0307", "ddot": "\u0308", "check": "\u030c", "breve": "\u0306",
           "acute": "\u0301", "grave": "\u0300"}
DELIMS = {"(": "(", ")": ")", "[": "[", "]": "]", "\\{": "{", "\\}": "}", "|": "|", "\\|": "‖", ".": "",
          "\\langle": "⟨", "\\rangle": "⟩", "\\lfloor": "⌊", "\\rfloor": "⌋", "\\lceil": "⌈", "\\rceil": "⌉",
          "\\vert": "|", "\\Vert": "‖", "\\lbrace": "{", "\\rbrace": "}"}
SIZE_CMDS = {"big", "Big", "bigg", "Bigg", "bigl", "bigr", "Bigl", "Bigr", "biggl", "biggr", "Biggl", "Biggr",
             "displaystyle", "textstyle", "scriptstyle", "limits", "nolimits", "left.", "middle"}
MATRIX_ENVS = {"matrix": ("", ""), "pmatrix": ("(", ")"), "bmatrix": ("[", "]"), "Bmatrix": ("{", "}"),
               "vmatrix": ("|", "|"), "Vmatrix": ("‖", "‖"), "smallmatrix": ("", "")}
# после этих знаков кончается операнд суммы/интеграла: ∑ x_i + y -> операнд x_i
BREAKS = set("+-=<>,;&") | {"−", "≤", "≥", "≠", "≈", "≡", "∼", "±", "∓", "→", "⇒", "⇔", "∈", "∝"}
CYR = re.compile(r"[А-Яа-яЁё]")


def _m(tag, *children, **attrs):
    el = etree.Element(f"{{{M}}}{tag}", nsmap=NSMAP)
    for k, v in attrs.items():
        el.set(f"{{{M}}}{k}", str(v))
    for ch in children:
        if ch is None:
            continue
        if isinstance(ch, list):
            for c in ch:
                el.append(c)
        else:
            el.append(ch)
    return el


def _run(text: str, sty: str | None = None, normal: bool = False, bold: bool = False, italic: bool = False):
    """m:r. normal=True - обычный текст (m:nor, шрифт абзаца: кириллица, \\text); иначе - Cambria Math."""
    r = _m("r")
    if normal:
        r.append(_m("rPr", _m("nor")))          # по схеме m:nor и m:sty взаимоисключающие
    elif sty:
        r.append(_m("rPr", _m("sty", val=sty)))
    wrpr = etree.SubElement(r, f"{{{W}}}rPr")
    if not normal:
        f = etree.SubElement(wrpr, f"{{{W}}}rFonts")
        f.set(f"{{{W}}}ascii", "Cambria Math")
        f.set(f"{{{W}}}hAnsi", "Cambria Math")
    if bold:
        etree.SubElement(wrpr, f"{{{W}}}b")
    if italic:
        etree.SubElement(wrpr, f"{{{W}}}i")
    if len(wrpr) == 0:
        r.remove(wrpr)
    t = etree.SubElement(r, f"{{{M}}}t")
    t.text = text
    if text != text.strip():
        t.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
    return r


def _wrap(tag, items):
    """m:e / m:num / m:sub ... с содержимым (список элементов)."""
    el = _m(tag)
    for it in items:
        el.append(it)
    return el


# ------------------------------------------------------------------------- токены --
_TOKEN = re.compile(r"\\[A-Za-z]+\*?|\\.|\s+|[0-9]+(?:[.,][0-9]+)*|.", re.S)


class _Tok:
    def __init__(self, src: str):
        self.toks = [t for t in _TOKEN.findall(src)]
        self.i = 0

    def peek(self, skip_ws=True):
        j = self.i
        while skip_ws and j < len(self.toks) and self.toks[j].isspace():
            j += 1
        return self.toks[j] if j < len(self.toks) else None

    def next(self, skip_ws=True):
        while skip_ws and self.i < len(self.toks) and self.toks[self.i].isspace():
            self.i += 1
        if self.i >= len(self.toks):
            return None
        t = self.toks[self.i]
        self.i += 1
        return t

    def raw_group(self) -> str:
        """Содержимое {...} как есть (для \\text, имён окружений)."""
        t = self.next()
        if t != "{":
            raise ValueError("ожидалась «{»")
        depth, out = 1, []
        while True:
            if self.i >= len(self.toks):
                raise ValueError("нет закрывающей «}»")
            t = self.toks[self.i]
            self.i += 1
            if t == "{":
                depth += 1
            elif t == "}":
                depth -= 1
                if depth == 0:
                    return "".join(out)
            out.append(t)


# ------------------------------------------------------------------------- разбор --
class _Parser:
    def __init__(self, src: str):
        self.t = _Tok(src)

    def parse(self):
        items = self.seq(stop={None})
        if self.t.peek() is not None:
            raise ValueError(f"лишний символ «{self.t.peek()}»")
        return items

    # последовательность атомов со степенями/индексами
    def seq(self, stop: set, term: bool = False):
        out = []
        while True:
            p = self.t.peek()
            if p in stop or p is None:
                break
            if term and out and self._is_break(p):
                break
            if p == "}":
                raise ValueError("лишняя «}»")
            atom = self.atom()
            if atom is None:
                continue
            out.extend(atom if isinstance(atom, list) else [atom])
        return out

    @staticmethod
    def _is_break(tok: str) -> bool:
        if tok in BREAKS:
            return True
        if tok.startswith("\\"):
            name = tok[1:]
            ch = SYMBOLS.get(name)
            return bool(ch and ch in BREAKS) or name in ("right", "end", "\\")
        return tok == "\\\\"

    def group_or_atom(self):
        """Аргумент команды: {группа} или один атом (без индексов)."""
        p = self.t.peek()
        if p == "{":
            self.t.next()
            items = self.seq(stop={"}"})
            if self.t.next() != "}":
                raise ValueError("нет закрывающей «}»")
            return items
        if p is None:
            raise ValueError("нет аргумента команды")
        a = self.base()
        return a if isinstance(a, list) else [a]

    def scripts(self, base_items):
        """Степень/индекс после атома."""
        sub = sup = None
        while self.t.peek() in ("^", "_", "'"):
            op = self.t.next()
            if op == "'":
                sup = (sup or []) + [_run("′")]
                continue
            arg = self.group_or_atom()
            if op == "^":
                if sup is not None:
                    raise ValueError("двойная степень")
                sup = arg
            else:
                if sub is not None:
                    raise ValueError("двойной индекс")
                sub = arg
        return sub, sup

    def _attach(self, base, sub, sup):
        e = _wrap("e", base)
        if sub is not None and sup is not None:
            return _m("sSubSup", e, _wrap("sub", sub), _wrap("sup", sup))
        if sub is not None:
            return _m("sSub", e, _wrap("sub", sub))
        if sup is not None:
            return _m("sSup", e, _wrap("sup", sup))
        return None

    def atom(self):
        p = self.t.peek()
        if p in ("^", "_"):
            # индекс без основы: {}_a или в начале - пустая основа
            sub, sup = self.scripts([])
            return self._attach([], sub, sup)
        name = p[1:] if p and p.startswith("\\") else None
        if name in NARY:
            return self.nary()
        if name in FUNCS or name == "operatorname":
            return self.func()
        b = self.base()
        if b is None:
            return None
        base = b if isinstance(b, list) else [b]
        sub, sup = self.scripts(base)
        if sub is None and sup is None:
            return base
        return self._attach(base, sub, sup)

    def base(self):
        tok = self.t.next()
        if tok is None:
            return None
        if tok == "{":
            items = self.seq(stop={"}"})
            if self.t.next() != "}":
                raise ValueError("нет закрывающей «}»")
            return items
        if tok == "\\\\" or tok == "&":
            raise ValueError("«\\\\» и «&» допускаются только в matrix / cases / aligned")
        if tok.startswith("\\"):
            return self.command(tok[1:])
        if tok == "-":
            return _run("−")
        if tok == "*":
            return _run("∗")
        if tok == "~":
            return _run("\u00a0")
        if CYR.match(tok):
            word = tok
            while self.t.peek(skip_ws=False) and CYR.match(self.t.peek(skip_ws=False)):
                word += self.t.next(skip_ws=False)
            return _run(word, normal=True)
        return _run(tok)

    def command(self, name: str):
        if name in GREEK:
            # прописные греческие - прямым шрифтом (ГОСТ 8.417, ISO 80000-2), строчные - курсивом
            return _run(GREEK[name], sty="p" if name[0].isupper() else None)
        if name in SYMBOLS:
            ch = SYMBOLS[name]
            return _run(ch) if ch else None
        if name in SIZE_CMDS:
            return None
        if name in ("frac", "dfrac", "tfrac", "cfrac"):
            num, den = self.group_or_atom(), self.group_or_atom()
            fr = _m("f", _wrap("num", num), _wrap("den", den))
            if name == "tfrac":
                fr.insert(0, _m("fPr", _m("type", val="skw")))
            return fr
        if name in ("binom", "dbinom", "tbinom"):
            num, den = self.group_or_atom(), self.group_or_atom()
            fr = _m("f", _m("fPr", _m("type", val="noBar")), _wrap("num", num), _wrap("den", den))
            return _m("d", _wrap("e", [fr]))
        if name == "sqrt":
            deg = None
            if self.t.peek() == "[":
                self.t.next()
                deg = self.seq(stop={"]"})
                self.t.next()
            arg = self.group_or_atom()
            if deg:
                return _m("rad", _wrap("deg", deg), _wrap("e", arg))
            return _m("rad", _m("radPr", _m("degHide", val="1")), _m("deg"), _wrap("e", arg))
        if name in ACCENTS:
            arg = self.group_or_atom()
            return _m("acc", _m("accPr", _m("chr", val=ACCENTS[name])), _wrap("e", arg))
        if name in ("overline", "underline"):
            arg = self.group_or_atom()
            return _m("bar", _m("barPr", _m("pos", val="top" if name == "overline" else "bot")), _wrap("e", arg))
        if name in ("overbrace", "underbrace"):
            arg = self.group_or_atom()
            top = name == "overbrace"
            return _m("groupChr", _m("groupChrPr", _m("chr", val="⏞" if top else "⏟"),
                                     _m("pos", val="top" if top else "bot"),
                                     _m("vertJc", val="bot" if top else "top")), _wrap("e", arg))
        if name in ("overset", "stackrel", "underset"):
            over, body = self.group_or_atom(), self.group_or_atom()
            if name == "underset":
                return _m("limLow", _wrap("e", body), _wrap("lim", over))
            return _m("limUpp", _wrap("e", body), _wrap("lim", over))
        if name in ("text", "textrm", "mbox", "textnormal", "textit", "textbf"):
            txt = self.t.raw_group()
            return _run(txt, normal=True, bold=name == "textbf", italic=name == "textit")
        if name in ("mathrm", "mathbf", "mathit", "mathsf", "mathtt", "mathbb", "mathcal", "boldsymbol", "bm"):
            items = self.group_or_atom()
            sty = {"mathrm": "p", "mathsf": "p", "mathtt": "p", "mathbf": "b", "boldsymbol": "bi", "bm": "bi",
                   "mathit": "i"}.get(name)
            for r in items:
                for rr in ([r] if r.tag == f"{{{M}}}r" else r.iter(f"{{{M}}}r")):
                    self._set_sty(rr, sty, name)
            return items
        if name == "left":
            return self.delimited()
        if name == "right":
            raise ValueError("\\right без \\left")
        if name == "begin":
            return self.environment()
        if name in ("limits", "nolimits"):
            return None
        raise ValueError(f"команда \\{name} не поддерживается")

    @staticmethod
    def _set_sty(r, sty, name):
        rpr = r.find(f"{{{M}}}rPr")
        if rpr is not None and rpr.find(f"{{{M}}}nor") is not None:
            return   # обычный текст (\text, кириллица) - стиль математики к нему не применяется
        if rpr is None:
            rpr = _m("rPr")
            r.insert(0, rpr)
        for old in rpr.findall(f"{{{M}}}sty"):
            rpr.remove(old)
        if name in ("mathbb", "mathcal"):
            rpr.append(_m("scr", val="double-struck" if name == "mathbb" else "script"))
            return
        if sty:
            rpr.append(_m("sty", val=sty))

    def _delim_char(self) -> str:
        tok = self.t.next()
        if tok is None:
            raise ValueError("нет ограничителя после \\left / \\right")
        if tok in DELIMS:
            return DELIMS[tok]
        raise ValueError(f"неизвестный ограничитель «{tok}»")

    def delimited(self):
        beg = self._delim_char()
        items = []
        while True:
            p = self.t.peek()
            if p is None:
                raise ValueError("\\left без \\right")
            if p == "\\right":
                self.t.next()
                break
            if p == "\\middle":
                self.t.next()
                items.append(_run(self._delim_char()))
                continue
            items.extend(self.seq(stop={"\\right", "\\middle"}))
        end = self._delim_char()
        dpr = _m("dPr", _m("begChr", val=beg), _m("endChr", val=end))
        return _m("d", dpr, _wrap("e", items))

    def environment(self):
        env = self.t.raw_group().strip()
        rows, row, cell = [], [], []
        aln = [False]   # aligned: следующий знак после «&» - точка выравнивания строк (m:aln)

        def flush_cell():
            row.append(cell[:])
            cell.clear()

        while True:
            p = self.t.peek()
            if p is None:
                raise ValueError(f"нет \\end{{{env}}}")
            if p == "\\end":
                self.t.next()
                if self.t.raw_group().strip() != env:
                    raise ValueError("\\end не совпадает с \\begin")
                break
            if p == "&":
                self.t.next()
                if env in MATRIX_ENVS:
                    flush_cell()
                elif env in ("cases", "dcases"):
                    cell.append(_run(" "))   # значение и условие разделяет пробел
                else:
                    aln[0] = True
                continue
            if p == "\\\\":
                self.t.next()
                flush_cell()
                rows.append(row[:])
                row.clear()
                continue
            new = self.seq(stop={"&", "\\\\", "\\end"})
            if aln[0]:
                cell.append(_run("&"))   # точка выравнивания строк массива уравнений (так её хранит Word)
                aln[0] = False
            cell.extend(new)
        if cell or row:
            flush_cell()
            rows.append(row[:])
        rows = [r for r in rows if any(c for c in r)]
        if env in MATRIX_ENVS:
            ncols = max((len(r) for r in rows), default=1)
            mpr = _m("mPr", _m("mcs", _m("mc", _m("mcPr", _m("count", val=ncols), _m("mcJc", val="center")))))
            m = _m("m", mpr, [_m("mr", [_wrap("e", c) for c in r + [[]] * (ncols - len(r))]) for r in rows])
            beg, end = MATRIX_ENVS[env]
            if not beg:
                return m
            return _m("d", _m("dPr", _m("begChr", val=beg), _m("endChr", val=end)), _wrap("e", [m]))
        if env in ("cases", "dcases"):
            # «&» в начале каждой строки - строки выравниваются по левому краю, как в LaTeX
            arr = _m("eqArr", [_wrap("e", [_run("&")] + sum(r, [])) for r in rows])
            return _m("d", _m("dPr", _m("begChr", val="{"), _m("endChr", val="")), _wrap("e", [arr]))
        if env in ("aligned", "align", "align*", "gathered", "gather", "gather*", "split", "array"):
            return _m("eqArr", [_wrap("e", sum(r, [])) for r in rows])
        raise ValueError(f"окружение {env} не поддерживается")

    def nary(self):
        name = self.t.next()[1:]
        ch, loc = NARY[name]
        while self.t.peek() in ("\\limits", "\\nolimits"):
            loc = "undOvr" if self.t.next() == "\\limits" else "subSup"
        sub, sup = self.scripts([])
        operand = self.seq(stop={None, "}", "\\right", "&", "\\\\", "\\end", "]"}, term=True)
        pr = _m("naryPr", _m("chr", val=ch), _m("limLoc", val=loc))
        if sub is None:
            pr.append(_m("subHide", val="1"))
        if sup is None:
            pr.append(_m("supHide", val="1"))
        return _m("nary", pr, _wrap("sub", sub or []), _wrap("sup", sup or []), _wrap("e", operand))

    def func(self):
        tok = self.t.next()
        if tok == "\\operatorname":
            fname = self.t.raw_group().strip()
        else:
            fname = tok[1:]
        name_run = _run(fname, sty="p")
        sub, sup = self.scripts([name_run])
        if fname in LIM_FUNCS and sub is not None and sup is None:
            fn = _m("limLow", _wrap("e", [name_run]), _wrap("lim", sub))
        else:
            fn = self._attach([name_run], sub, sup)
            if fn is None:
                fn = name_run
        arg = []
        p = self.t.peek()
        if p is not None and not self._is_break(p) and p not in ("}", "\\right", "&", "\\\\", "\\end"):
            if fname in LIM_FUNCS:
                arg = self.seq(stop={None, "}", "\\right", "&", "\\\\", "\\end"}, term=True)
            else:
                a = self.atom()
                arg = a if isinstance(a, list) else ([a] if a is not None else [])
                if arg and arg[-1].tag == f"{{{M}}}r" and (arg[-1].findtext(f"{{{M}}}t") == "("):
                    arg += self.seq(stop={")"})
                    if self.t.peek() == ")":
                        self.t.next()
                        arg.append(_run(")"))
        return _m("func", _wrap("fName", [fn]), _wrap("e", arg))


def latex_to_omml(latex: str):
    """LaTeX -> m:oMath (lxml-элемент). ValueError, если конструкция не поддерживается."""
    src = (latex or "").strip()
    if src.startswith("$") and src.endswith("$"):
        src = src.strip("$")
    for a, b in (("\\[", "\\]"), ("\\(", "\\)")):
        if src.startswith(a) and src.endswith(b):
            src = src[2:-2]
    if not src.strip():
        raise ValueError("пустая формула")
    items = _Parser(src).parse()
    om = _m("oMath")
    for it in items:
        om.append(it)
    return om


if __name__ == "__main__":
    from cli_util import utf8_console; utf8_console()
    import sys
    for expr in sys.argv[1:] or [r"\rho = \frac{m}{V}"]:
        print(etree.tostring(latex_to_omml(expr), encoding="unicode"))
