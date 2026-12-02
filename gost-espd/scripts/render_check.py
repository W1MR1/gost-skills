#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Рендер .docx -> PDF -> PNG и вычисление страниц заголовков для содержания.

    python render_check.py report.docx --out DIR --png        # PDF + PNG страниц
    python render_check.py --check                              # какие средства рендера доступны
    from render_check import compute_heading_pages, render_info

Средства рендера (по порядку): Microsoft Word (Windows, через COM: pywin32 или PowerShell) и LibreOffice
(soffice). Порядок и выбор задаёт переменная окружения GOST_RENDERER: «word», «libreoffice»,
«word,libreoffice» или «none» (рендер отключён). Word даёт ровно те номера страниц, которые увидит
пользователь; LibreOffice может немного отличаться из-за метрик шрифтов.
Текст страниц PDF: pdftotext (poppler) или PyMuPDF / pypdf; картинки страниц: pdftoppm или PyMuPDF.
"""
from __future__ import annotations

import argparse
import atexit
import os
import re
import shutil
import subprocess
import sys
import tempfile
import zipfile

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

RENDERER_NAMES = {"word": "Microsoft Word", "libreoffice": "LibreOffice"}
LAST_RENDERER: str | None = None   # каким средством получен последний PDF


# ------------------------------------------------------------------ поиск средств рендера --
def have_soffice() -> str | None:
    exe = shutil.which("soffice") or shutil.which("libreoffice")
    if exe:
        return exe
    cands = []
    if os.name == "nt":
        for base in (os.environ.get("ProgramFiles"), os.environ.get("ProgramFiles(x86)"), r"C:\Program Files"):
            if base:
                cands.append(os.path.join(base, "LibreOffice", "program", "soffice.exe"))
    elif sys.platform == "darwin":
        cands.append("/Applications/LibreOffice.app/Contents/MacOS/soffice")
    return next((c for c in cands if os.path.exists(c)), None)


def have_word() -> bool:
    """Установлен ли Microsoft Word (Windows, зарегистрирован Word.Application)."""
    if os.name != "nt":
        return False
    try:
        import winreg
        with winreg.OpenKey(winreg.HKEY_CLASSES_ROOT, r"Word.Application\CLSID"):
            return True
    except Exception:
        return False


def renderer_order() -> list[str]:
    env = (os.environ.get("GOST_RENDERER") or "").strip().lower()
    if env in ("none", "off", "0"):
        return []
    if env:
        return [x.strip() for x in env.split(",") if x.strip() in RENDERER_NAMES]
    return ["word", "libreoffice"] if os.name == "nt" else ["libreoffice"]


def available_renderers() -> list[str]:
    out = []
    for r in renderer_order():
        if (r == "word" and have_word()) or (r == "libreoffice" and have_soffice()):
            out.append(r)
    return out


def renderer_label(key: str | None = None) -> str:
    key = key or LAST_RENDERER or (available_renderers() or [None])[0]
    return RENDERER_NAMES.get(key or "", "средство рендера")


# ---------------------------------------------------------------------- подготовка копии --
def _prepared_copy(docx_path: str, tmp: str) -> str:
    """Копия для рендера: без флага «обновить поля при открытии» (иначе Word показывает диалог) и
    под коротким ASCII-именем (не мешает файлу, открытому пользователем)."""
    dst = os.path.join(tmp, "render.docx")
    with zipfile.ZipFile(docx_path) as zin, zipfile.ZipFile(dst, "w", zipfile.ZIP_DEFLATED) as zout:
        for item in zin.infolist():
            data = zin.read(item.filename)
            if item.filename == "word/settings.xml":
                data = re.sub(rb"<w:updateFields\b[^>]*/>", b"", data)
            zout.writestr(item, data)
    return dst


# ------------------------------------------------------------------------------ Word --
_WORD = None


def _quit_word():
    global _WORD
    app, _WORD = _WORD, None
    if app is None:
        return
    try:
        if app.Documents.Count == 0:   # чужие документы (если COM вернул открытый Word пользователя) не трогаем
            app.Quit(0)
    except Exception:
        pass


def _word_app():
    global _WORD
    if _WORD is not None:
        try:
            _ = _WORD.Version
            return _WORD
        except Exception:
            _WORD = None
    import pythoncom
    import win32com.client
    pythoncom.CoInitialize()
    app = win32com.client.DispatchEx("Word.Application")
    app.Visible = False
    app.DisplayAlerts = 0          # wdAlertsNone
    try:
        app.AutomationSecurity = 3  # msoAutomationSecurityForceDisable: макросы не выполняются
    except Exception:
        pass
    _WORD = app
    atexit.register(_quit_word)
    return app


def _word_pdf_com(src: str, pdf: str) -> bool:
    app = _word_app()
    d = app.Documents.Open(FileName=src, ConfirmConversions=False, ReadOnly=True, AddToRecentFiles=False,
                           Visible=False, NoEncodingDialog=True)
    try:
        d.ExportAsFixedFormat(OutputFileName=pdf, ExportFormat=17, OpenAfterExport=False)  # wdExportFormatPDF
    finally:
        d.Close(SaveChanges=0)
    return os.path.exists(pdf)


_PS_SCRIPT = r"""
param([string]$src, [string]$pdf)
$ErrorActionPreference = 'Stop'
$w = New-Object -ComObject Word.Application
try {
  $w.Visible = $false; $w.DisplayAlerts = 0
  try { $w.AutomationSecurity = 3 } catch {}
  $d = $w.Documents.Open($src, $false, $true, $false)
  $d.ExportAsFixedFormat($pdf, 17)
  $d.Close(0)
} finally {
  if ($w.Documents.Count -eq 0) { $w.Quit(0) }
  [System.Runtime.InteropServices.Marshal]::ReleaseComObject($w) | Out-Null
}
"""


def _word_pdf_powershell(src: str, pdf: str, timeout: int) -> bool:
    tmp = os.path.dirname(src)
    ps1 = os.path.join(tmp, "export.ps1")
    with open(ps1, "w", encoding="utf-8-sig") as f:
        f.write(_PS_SCRIPT)
    subprocess.run(["powershell", "-NoProfile", "-NonInteractive", "-ExecutionPolicy", "Bypass", "-File", ps1,
                    "-src", src, "-pdf", pdf], capture_output=True, timeout=timeout)
    return os.path.exists(pdf)


def _word_pdf(src: str, pdf: str, timeout: int) -> bool:
    try:
        import win32com.client  # noqa: F401
        return _word_pdf_com(src, pdf)
    except ImportError:
        pass
    except Exception:
        global _WORD
        _WORD = None   # экземпляр Word «умер» или завис - следующая попытка через PowerShell
    try:
        return _word_pdf_powershell(src, pdf, timeout)
    except Exception:
        return False


# ----------------------------------------------------------------------- LibreOffice --
LO_FAILED = False   # LibreOffice уже не смог отрендерить в этом процессе - не ждём таймаут повторно


def soffice_wrapper() -> str | None:
    """Обёртка запуска soffice из встроенного навыка docx песочницы claude.ai (если она есть в окружении):
    она умеет работать там, где сокеты AF_UNIX запрещены. Код обёртки не копируется - она только вызывается.
    Путь можно задать переменной GOST_SOFFICE_WRAPPER."""
    env = os.environ.get("GOST_SOFFICE_WRAPPER")
    if env:
        return env if os.path.exists(env) else None
    if os.name == "nt":
        return None
    import glob
    for pat in ("/mnt/skills/public/docx/scripts/office/soffice.py", "/mnt/skills/*/docx/scripts/office/soffice.py",
                "/mnt/skills/*/*/docx/scripts/office/soffice.py"):
        hits = sorted(glob.glob(pat))
        if hits:
            return hits[0]
    return None


def _run_tree(cmd: list[str], timeout: int, env: dict) -> None:
    """Запуск с ограничением времени; по таймауту снимается всё дерево процессов (soffice запускает
    soffice.bin - если убить только родителя, зависший рендер останется в фоне)."""
    kw = {"stdout": subprocess.DEVNULL, "stderr": subprocess.DEVNULL, "stdin": subprocess.DEVNULL, "env": env}
    if os.name == "nt":
        kw["creationflags"] = getattr(subprocess, "CREATE_NEW_PROCESS_GROUP", 0)
    else:
        kw["start_new_session"] = True
    proc = subprocess.Popen(cmd, **kw)
    try:
        proc.wait(timeout=timeout)
    except subprocess.TimeoutExpired:
        try:
            if os.name == "nt":
                subprocess.run(["taskkill", "/T", "/F", "/PID", str(proc.pid)], capture_output=True, timeout=30)
            else:
                import signal
                os.killpg(proc.pid, signal.SIGKILL)
        except Exception:
            proc.kill()
        try:
            proc.wait(timeout=10)
        except Exception:
            pass
        raise


def _lo_pdf(src: str, out_dir: str, timeout: int) -> bool:
    """docx -> PDF через LibreOffice. Песочница: отдельный профиль пользователя (без него soffice не стартует:
    «User installation could not be completed»), безголовый режим SAL_USE_VCLPLUGIN=svp, обёртка навыка docx
    (если есть) - для запрещённых сокетов. Сбой запоминается, чтобы следующие проходы не ждали таймаут."""
    global LO_FAILED
    exe = have_soffice()
    if not exe or LO_FAILED:
        return False
    from pathlib import Path
    pdf = os.path.join(out_dir, os.path.splitext(os.path.basename(src))[0] + ".pdf")
    env = {**os.environ, "SAL_USE_VCLPLUGIN": "svp"}
    if os.name != "nt" and not os.environ.get("HOME"):
        env["HOME"] = tempfile.gettempdir()
    wrapper = soffice_wrapper()
    launchers = ([[sys.executable, wrapper]] if wrapper else []) + [[exe]]
    for launcher in launchers:
        profile = tempfile.mkdtemp(prefix="lo_profile_")
        try:
            args = [f"-env:UserInstallation={Path(profile).as_uri()}", "--headless", "--norestore", "--nolockcheck",
                    "--convert-to", "pdf", "--outdir", out_dir, src]
            _run_tree([*launcher, *args], timeout, env)
        except Exception:
            pass
        finally:
            shutil.rmtree(profile, ignore_errors=True)
        if os.path.exists(pdf):
            return True
    LO_FAILED = True
    return False


# ---------------------------------------------------------------------------- PDF --
def docx_to_pdf(docx_path: str, out_dir: str | None = None, timeout: int = 180,
                renderer: str | None = None) -> str | None:
    """PDF документа (имя - как у .docx) или None, если рендер недоступен."""
    global LAST_RENDERER
    order = [renderer] if renderer else renderer_order()
    out_dir = out_dir or tempfile.mkdtemp(prefix="gostpdf_")
    os.makedirs(out_dir, exist_ok=True)
    final = os.path.join(out_dir, os.path.splitext(os.path.basename(docx_path))[0] + ".pdf")
    for r in order:
        if (r == "word" and not have_word()) or (r == "libreoffice" and not have_soffice()):
            continue
        tmp = tempfile.mkdtemp(prefix="gostr_")
        try:
            src = _prepared_copy(os.path.abspath(docx_path), tmp)
            pdf = os.path.join(tmp, "render.pdf")
            ok = _word_pdf(src, pdf, timeout) if r == "word" else _lo_pdf(src, tmp, timeout)
            if ok and os.path.exists(pdf):
                shutil.move(pdf, final)
                LAST_RENDERER = r
                return final
        except Exception:
            pass
        finally:
            shutil.rmtree(tmp, ignore_errors=True)
    return None


def _lines_from_words(words) -> str:
    """Строки страницы из слов PyMuPDF (x0, y0, x1, y1, слово, ...): слова одной строки - по вертикали."""
    lines: list[list] = []
    for w in sorted(words, key=lambda w: ((w[1] + w[3]) / 2, w[0])):
        yc, h = (w[1] + w[3]) / 2, max(1.0, w[3] - w[1])
        if lines and abs(lines[-1][0] - yc) <= max(2.0, 0.35 * h):
            lines[-1][1].append(w)
        else:
            lines.append([yc, [w]])
    return "\n".join(" ".join(x[4] for x in sorted(ws, key=lambda q: q[0])) for _, ws in lines)


def pdf_pages_text(pdf: str) -> list[str]:
    """Текст по страницам (строки - в порядке чтения)."""
    if shutil.which("pdftotext"):
        r = subprocess.run(["pdftotext", "-layout", "-enc", "UTF-8", pdf, "-"], capture_output=True, text=True, encoding="utf-8",
                           errors="replace")
        pages = r.stdout.split("\f")
        if pages and not pages[-1].strip():
            pages = pages[:-1]
        if pages:
            return pages
    try:
        import fitz  # PyMuPDF
        with fitz.open(pdf) as d:
            return [_lines_from_words(p.get_text("words")) for p in d]
    except ImportError:
        pass
    try:
        from pypdf import PdfReader
        return [(p.extract_text() or "") for p in PdfReader(pdf).pages]
    except Exception:
        return []


def pdf_to_png(pdf: str, out_dir: str, dpi: int = 70) -> list[str]:
    os.makedirs(out_dir, exist_ok=True)
    base = os.path.join(out_dir, "page")
    if shutil.which("pdftoppm"):
        subprocess.run(["pdftoppm", "-r", str(dpi), "-png", pdf, base], capture_output=True)
    else:
        try:
            import fitz
            with fitz.open(pdf) as d:
                width = len(str(len(d)))
                for i, p in enumerate(d, 1):
                    p.get_pixmap(dpi=dpi).save(f"{base}-{i:0{width}d}.png")
        except ImportError:
            return []
    return sorted(os.path.join(out_dir, f) for f in os.listdir(out_dir) if f.startswith("page") and f.endswith(".png"))


def can_render() -> bool:
    """Есть ли средство рендера и способ прочитать текст PDF (нужны для номеров страниц)."""
    if not available_renderers():
        return False
    if shutil.which("pdftotext"):
        return True
    for mod in ("fitz", "pypdf"):
        try:
            __import__(mod)
            return True
        except ImportError:
            pass
    return False


# ---------------------------------------------------------------- страницы заголовков --
def _norm(s: str) -> str:
    s = s.replace("\u00a0", " ").replace("\u2011", "-").replace("\u00ad", "")
    return re.sub(r"\s+", " ", s).strip().lower()


def render_info(docx_path: str, entries: list[dict], with_text: bool = False) -> dict | None:
    """{'pages': N, 'heading_pages': {bookmark: page}, 'renderer': 'word'|'libreoffice'[, 'pages_text']}
    либо None, если рендер невозможен."""
    pdf = docx_to_pdf(docx_path)
    if not pdf:
        return None
    pages = pdf_pages_text(pdf)
    shutil.rmtree(os.path.dirname(pdf), ignore_errors=True)
    if not pages:
        return None
    out = {"pages": len(pages), "heading_pages": _heading_pages(pages, entries), "renderer": LAST_RENDERER}
    if with_text:
        out["pages_text"] = pages
    return out


def compute_heading_pages(docx_path: str, entries: list[dict]) -> dict[str, int]:
    info = render_info(docx_path, entries)
    return info["heading_pages"] if info else {}


def _heading_pages(pages: list[str], entries: list[dict]) -> dict[str, int]:
    # страницы содержания: содержат >= 3 строк с отточием
    toc_pages = {i for i, t in enumerate(pages) if len(re.findall(r"\.{5,}\s*\d+", t)) >= 3}
    res: dict[str, int] = {}
    cur = 0
    for e in entries:
        full = _norm(e.get("find") or e["text"])
        label = _norm(e.get("label", ""))
        found = None
        for pi in range(cur, len(pages)):
            if pi in toc_pages:
                continue
            for line in pages[pi].splitlines():
                nl = _norm(line)
                if not nl or re.search(r"\.{5,}", nl):
                    continue
                cand = nl
                if label and cand.startswith(label):
                    cand = cand[len(label):].strip()
                cand = cand.rstrip(".:;,")
                # строка заголовка целиком либо первая строка перенесённого заголовка; строка основного текста,
                # которая лишь начинается с тех же слов, не подходит
                if cand == full.rstrip(".:;,") or (len(cand) >= min(len(full), 12) and full.startswith(cand)):
                    found = pi
                    break
            if found is not None:
                break
        if found is not None:
            res[e["bm"]] = found + 1
            cur = found
    return res


# ------------------------------------------------------------------------------- CLI --
def main(argv=None):
    from cli_util import utf8_console
    utf8_console()
    ap = argparse.ArgumentParser(description="Рендер .docx в PDF/PNG (Word или LibreOffice)")
    ap.add_argument("docx", nargs="?")
    ap.add_argument("--out", default=None)
    ap.add_argument("--png", action="store_true")
    ap.add_argument("--dpi", type=int, default=70)
    ap.add_argument("--renderer", choices=sorted(RENDERER_NAMES), help="принудительно выбрать средство рендера")
    ap.add_argument("--check", action="store_true", help="показать доступные средства рендера и выйти")
    a = ap.parse_args(argv)
    if a.check or not a.docx:
        print("Средства рендера:", ", ".join(RENDERER_NAMES[r] for r in available_renderers()) or "нет")
        print("  Word:", "есть" if have_word() else "нет", "| LibreOffice:", have_soffice() or "нет")
        if have_soffice() and os.name != "nt":
            print("  обёртка soffice для песочницы (навык docx):", soffice_wrapper() or "нет - запуск напрямую")
        print("Текст PDF:", "pdftotext" if shutil.which("pdftotext") else next(
            (m for m in ("fitz", "pypdf") if _importable(m)), "нет"))
        print("PNG страниц:", "pdftoppm" if shutil.which("pdftoppm") else ("PyMuPDF" if _importable("fitz") else "нет"))
        print("Формулы: pandoc" if shutil.which("pandoc") else "Формулы: встроенный преобразователь LaTeX -> OMML")
        if not can_render():
            print("Рендера нет: документы собираются и проверяются, но номера страниц в содержании посчитает Word "
                  "при открытии (обновление полей включено), а страницы нельзя посмотреть картинками - скажите об этом "
                  "пользователю. Для просмотра нужен Microsoft Word (Windows) или LibreOffice (soffice).")
        return 0      # справочная команда: отсутствие рендера - не ошибка
    out = a.out or tempfile.mkdtemp(prefix="gostrender_")
    pdf = docx_to_pdf(a.docx, out, renderer=a.renderer)
    if not pdf:
        print("Не удалось получить PDF: нет Microsoft Word (Windows) или LibreOffice", file=sys.stderr)
        return 1
    print(f"PDF ({renderer_label()}):", pdf)
    pages = pdf_pages_text(pdf)
    print("Страниц:", len(pages))
    if a.png:
        pngs = pdf_to_png(pdf, out, a.dpi)
        if not pngs:
            print("PNG не созданы: нужен pdftoppm (poppler) или PyMuPDF (pip install pymupdf)", file=sys.stderr)
        for f in pngs:
            print(f)
    return 0


def _importable(mod: str) -> bool:
    try:
        __import__(mod)
        return True
    except ImportError:
        return False


if __name__ == "__main__":
    sys.exit(main())
