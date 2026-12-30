#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Medya & Belge Stüdyosu — Dual-Engine Office & OpenDocument Converter.

Supports:
  - Word / Rich Documents : docx, doc, docm, dotx, dotm, rtf, odt, eml, msg
  - Excel / Spreadsheets  : xlsx, xls, xlsm, xlsb, xltx, xltm, ods, csv, tsv, json, xml
  - Databases             : accdb, mdb (via Access DAO COM when installed)
  - PowerPoint / Slides   : pptx, ppt, pptm, ppsx, pps, ppsm, potx, potm, odp
  - Cross-family          : PDF <-> Word/Excel/PPT, Images -> PPTX, Office -> PNG/JPG/MD/HTML/TXT/TEX

Also runnable directly as an isolated short-lived COM helper subprocess:
  python office_engine.py --com-task <req.json> <res.json>
"""

import argparse
import base64
import contextlib
import csv
import email
import email.policy
import html
import io
import json
import os
import re
import shutil
import subprocess
import sys
import tempfile
import traceback
import xml.etree.ElementTree as ET
from defusedxml.ElementTree import fromstring as safe_xml_fromstring
import zipfile
from datetime import datetime, date
from pathlib import Path

# ---------------------------------------------------------------------------
# Safe optional library imports
# ---------------------------------------------------------------------------
try:
    import pymupdf as fitz
except Exception:
    try:
        import fitz
    except Exception:
        fitz = None

try:
    from PIL import Image, ImageOps
except Exception:
    Image = None
    ImageOps = None

try:
    import docx as _docx_mod
    from docx import Document as DocxDocument
    from docx.shared import Pt as DocxPt, Inches as DocxInches
except Exception:
    _docx_mod = None
    DocxDocument = None

try:
    import openpyxl
    from openpyxl.styles import Font as XlFont, PatternFill as XlFill, Alignment as XlAlign, Border as XlBorder, Side as XlSide
    from openpyxl.utils import get_column_letter
except Exception:
    openpyxl = None

try:
    import xlrd
except Exception:
    xlrd = None

try:
    import xlwt
except Exception:
    xlwt = None

try:
    import pptx as _pptx_mod
    from pptx import Presentation as PptxPresentation
    from pptx.util import Inches as PptxInches, Pt as PptxPt
    from pptx.dml.color import RGBColor as PptxRGB
except Exception:
    _pptx_mod = None
    PptxPresentation = None

try:
    import odf
    from odf.opendocument import load as odf_load, OpenDocumentText, OpenDocumentSpreadsheet, OpenDocumentPresentation
    from odf import text as odf_text, table as odf_table, style as odf_style, draw as odf_draw
    from odf.namespaces import TEXTNS, TABLENS, DRAWNS
except Exception:
    odf = None
    odf_load = None

try:
    from striprtf.striprtf import rtf_to_text
except Exception:
    rtf_to_text = None

try:
    import olefile
except Exception:
    olefile = None

try:
    import win32com.client as _win32_client
except Exception:
    _win32_client = None


# ---------------------------------------------------------------------------
# Extension Sets
# ---------------------------------------------------------------------------
WORD_EXTS = {"docx", "doc", "docm", "dotx", "dotm", "rtf", "odt", "eml", "msg"}
SHEET_EXTS = {"xlsx", "xls", "xlsm", "xlsb", "xltx", "xltm", "ods", "accdb", "mdb"}
SLIDE_EXTS = {"pptx", "ppt", "pptm", "ppsx", "pps", "ppsm", "potx", "potm", "odp"}
DATA_EXTS = {"csv", "tsv", "json", "xml"}
TEXT_EXTS = {"md", "markdown", "html", "htm", "txt", "tex"}
IMAGE_EXTS = {"png", "jpg", "jpeg", "webp", "bmp", "tif", "tiff", "gif"}

OFFICE_EXTS = WORD_EXTS | SHEET_EXTS | SLIDE_EXTS

ALL_MERGEABLE_EXTS = OFFICE_EXTS | DATA_EXTS | {"md", "markdown", "html", "htm", "txt"}

_FONT_CACHE = {}


# ---------------------------------------------------------------------------
# Office Detection & Health
# ---------------------------------------------------------------------------
def _find_office_exe(exe_name: str) -> str | None:
    roots = [
        Path(os.environ.get("ProgramFiles", r"C:\Program Files")) / "Microsoft Office",
        Path(os.environ.get("ProgramFiles(x86)", r"C:\Program Files (x86)")) / "Microsoft Office",
    ]
    for root in roots:
        if not root.is_dir():
            continue
        direct = [
            root / "root" / "Office16" / exe_name,
            root / "Office16" / exe_name,
            root / "Office15" / exe_name,
            root / "Office14" / exe_name,
        ]
        for c in direct:
            if c.is_file():
                return str(c)
    return shutil.which(exe_name)


def detect_office_apps() -> list[str]:
    apps = []
    if _find_office_exe("WINWORD.EXE"):
        apps.append("word")
    if _find_office_exe("EXCEL.EXE"):
        apps.append("excel")
    if _find_office_exe("POWERPNT.EXE"):
        apps.append("powerpoint")
    if _find_office_exe("MSACCESS.EXE"):
        apps.append("access")
    return apps


def get_office_libs_status() -> dict:
    return {
        "openpyxl": openpyxl is not None,
        "xlrd": xlrd is not None,
        "xlwt": xlwt is not None,
        "pptx": PptxPresentation is not None,
        "odfpy": odf_load is not None,
        "striprtf": rtf_to_text is not None,
        "olefile": olefile is not None,
        "pywin32": _win32_client is not None,
    }


def can_handle(src_ext: str, dst_fmt: str, operation: str = "") -> bool:
    s = (src_ext or "").lower().strip(".")
    d = (dst_fmt or "").lower().strip(".")
    if operation == "images_to_pptx":
        return True
    if s in OFFICE_EXTS or d in OFFICE_EXTS:
        return True
    if s == "pdf" and d in ("xlsx", "xls", "ods", "csv", "tsv", "json", "xml", "pptx", "ppt", "odp", "rtf", "odt", "doc"):
        return True
    if s in IMAGE_EXTS and d in ("pdf", "pptx", "ppt", "odp", "docx", "doc", "rtf", "odt", "html", "md", "png", "jpg", "jpeg"):
        return True
    if s in DATA_EXTS and d in ("csv", "tsv", "json", "xml", "md", "html", "pdf", "txt", "tex", "png", "jpg", "jpeg"):
        return True
    if s in TEXT_EXTS and d in ("tex", "csv", "tsv", "json", "xml", "png", "jpg", "jpeg", "txt", "md", "html", "pdf"):
        return True
    return False


def _normalize_image_png(img_bytes: bytes) -> tuple[bytes, int, int]:
    if Image is None:
        return img_bytes, 600, 400
    with Image.open(io.BytesIO(img_bytes)) as im:
        if ImageOps is not None:
            im = ImageOps.exif_transpose(im)
        if im.mode in ("RGBA", "LA") or (im.mode == "P" and "transparency" in im.info):
            out_im = im.convert("RGBA")
        else:
            out_im = im.convert("RGB")
        w, h = out_im.size
        buf = io.BytesIO()
        out_im.save(buf, format="PNG")
        return buf.getvalue(), max(1, w), max(1, h)


def _clean_bullet(text: str) -> str:
    return re.sub(r"^[•●▪◦]\s*", "", (text or "").strip())


# ---------------------------------------------------------------------------
# Generic Utilities
# ---------------------------------------------------------------------------
def _ensure_parent(path_str: str):
    Path(path_str).parent.mkdir(parents=True, exist_ok=True)


def _unique_path_with_ext(base_output_path: str, new_ext: str) -> str:
    p = Path(base_output_path)
    ext = new_ext if new_ext.startswith(".") else "." + new_ext
    stem = p.stem
    parent = p.parent
    cand = parent / f"{stem}{ext}"
    if not cand.exists() and str(cand).lower() != str(p).lower():
        return str(cand)
    if str(cand).lower() == str(p).lower():
        return str(cand)
    for i in range(2, 9999):
        c2 = parent / f"{stem}_{i}{ext}"
        if not c2.exists():
            return str(c2)
    return str(cand)


def _find_font_file(family: str = "serif", bold: bool = False, italic: bool = False) -> str | None:
    key = (family, bool(bold), bool(italic))
    if key in _FONT_CACHE:
        return _FONT_CACHE[key]
    win_fonts = Path(os.environ.get("WINDIR", r"C:\Windows")) / "Fonts"
    table = {
        ("serif", False, False): ["times.ttf", "georgia.ttf"],
        ("serif", True, False): ["timesbd.ttf", "georgiab.ttf"],
        ("serif", False, True): ["timesi.ttf", "georgiai.ttf"],
        ("serif", True, True): ["timesbi.ttf", "georgiaz.ttf"],
        ("sans", False, False): ["arial.ttf", "calibri.ttf"],
        ("sans", True, False): ["arialbd.ttf", "calibrib.ttf"],
        ("sans", False, True): ["ariali.ttf", "calibrii.ttf"],
        ("sans", True, True): ["arialbi.ttf", "calibriz.ttf"],
        ("mono", False, False): ["consola.ttf", "cour.ttf"],
        ("mono", True, False): ["consolab.ttf", "courbd.ttf"],
        ("mono", False, True): ["consolai.ttf", "couri.ttf"],
        ("mono", True, True): ["consolaz.ttf", "courbi.ttf"],
    }
    for name in table.get(key, ["times.ttf", "arial.ttf"]):
        fp = win_fonts / name
        if fp.exists():
            _FONT_CACHE[key] = str(fp)
            return str(fp)
    _FONT_CACHE[key] = None
    return None


def _safe_sheet_name(name: str, used: set[str], max_len: int = 31) -> str:
    clean = re.sub(r"[:\\/?*\[\]]", "_", (name or "Sayfa")).strip() or "Sayfa"
    clean = clean[:max_len]
    cand = clean
    idx = 2
    while cand.lower() in used:
        suffix = f"_{idx}"
        cand = clean[: max_len - len(suffix)] + suffix
        idx += 1
    used.add(cand.lower())
    return cand


def _coerce_cell(val):
    if val is None:
        return ""
    if isinstance(val, (int, float, bool)):
        return val
    if isinstance(val, datetime):
        return val.strftime("%Y-%m-%d %H:%M") if (val.hour or val.minute) else val.strftime("%Y-%m-%d")
    if isinstance(val, date):
        return val.strftime("%Y-%m-%d")
    return str(val)


def _escape_latex(text: str) -> str:
    mp = {
        "\\": r"\textbackslash{}",
        "{": r"\{",
        "}": r"\}",
        "#": r"\#",
        "$": r"\$",
        "%": r"\%",
        "&": r"\&",
        "_": r"\_",
        "~": r"\textasciitilde{}",
        "^": r"\textasciicircum{}",
    }
    return "".join(mp.get(ch, ch) for ch in text)


def _wrap_html(title: str, body_html: str, landscape: bool = False) -> str:
    page_css = "@page { size: A4 landscape; margin: 14mm; }" if landscape else "@page { size: A4; margin: 18mm; }"
    return f"""<!DOCTYPE html>
<html lang="tr">
<head>
<meta charset="utf-8" />
<title>{html.escape(title)}</title>
<style>
  {page_css}
  body {{ font-family: 'Times New Roman', Georgia, serif; font-size: 11pt; line-height: 1.48; color: #111827; max-width: 960px; margin: 20px auto; padding: 0 16px; }}
  h1 {{ font-size: 18pt; margin: 14px 0 6px; border-bottom: 1px solid #cbd5e1; padding-bottom: 3px; }}
  h2 {{ font-size: 14pt; margin: 12px 0 5px; }}
  h3 {{ font-size: 11.5pt; margin: 10px 0 4px; }}
  p {{ margin: 0 0 8px; }}
  table {{ border-collapse: collapse; width: 100%; margin: 10px 0 16px; }}
  th, td {{ border: 0.7pt solid #94a3b8; padding: 4px 6px; text-align: left; font-size: 9pt; vertical-align: top; }}
  th {{ background: #eef2ff; font-weight: bold; }}
  .meta-box {{ background: #f8fafc; border: 1px solid #cbd5e1; padding: 8px 12px; border-radius: 6px; margin-bottom: 12px; font-size: 9.8pt; }}
  .slide-card {{ border: 1px solid #cbd5e1; padding: 14px 18px; margin-bottom: 16px; border-radius: 8px; page-break-after: always; }}
  .slide-card h1 {{ margin-top: 0; color: #1e1b4b; }}
  .slide-notes {{ margin-top: 10px; font-size: 9pt; color: #475569; border-top: 1px dashed #cbd5e1; padding-top: 6px; }}
</style>
</head>
<body>
{body_html}
</body>
</html>"""


def _render_html_to_pdf(html_content: str, output_path: str, landscape: bool = False):
    if fitz is None:
        raise RuntimeError("PyMuPDF yüklü değil.")
    _ensure_parent(output_path)
    rect = fitz.paper_rect("a4")
    mediabox = fitz.Rect(0, 0, rect.height, rect.width) if landscape else rect
    margin = 38 if landscape else 48
    where = mediabox + (margin, margin, -margin, -margin)

    css_fonts = []
    archive = fitz.Archive()
    serif_r = _find_font_file("serif", False, False)
    serif_b = _find_font_file("serif", True, False)
    serif_i = _find_font_file("serif", False, True)
    sans_r = _find_font_file("sans", False, False)
    mono_r = _find_font_file("mono", False, False)
    if serif_r:
        css_fonts.append(f"@font-face {{ font-family: 'DocSerif'; src: url('{Path(serif_r).name}'); font-weight: normal; font-style: normal; }}")
        archive.add(str(Path(serif_r).parent))
    if serif_b:
        css_fonts.append(f"@font-face {{ font-family: 'DocSerif'; src: url('{Path(serif_b).name}'); font-weight: bold; font-style: normal; }}")
    if serif_i:
        css_fonts.append(f"@font-face {{ font-family: 'DocSerif'; src: url('{Path(serif_i).name}'); font-weight: normal; font-style: italic; }}")
    if sans_r:
        css_fonts.append(f"@font-face {{ font-family: 'DocSans'; src: url('{Path(sans_r).name}'); }}")
    if mono_r:
        css_fonts.append(f"@font-face {{ font-family: 'DocMono'; src: url('{Path(mono_r).name}'); }}")

    user_css = "\n".join(css_fonts) + """
    body { font-family: 'DocSerif', serif; font-size: 10pt; line-height: 1.42; color: #111827; }
    h1 { font-size: 16pt; margin-top: 10pt; margin-bottom: 5pt; }
    h2 { font-size: 13pt; margin-top: 9pt; margin-bottom: 4pt; }
    h3 { font-size: 11pt; margin-top: 8pt; margin-bottom: 3pt; }
    p { margin-top: 0; margin-bottom: 6pt; }
    table { border-collapse: collapse; width: 100%; margin: 6pt 0 10pt; }
    th, td { border: 0.5pt solid #94a3b8; padding: 3pt 5pt; font-size: 8.5pt; }
    th { background-color: #eef2ff; font-weight: bold; }
    """
    story = fitz.Story(html=html_content, user_css=user_css, archive=archive)
    writer = fitz.DocumentWriter(output_path)
    more = 1
    while more:
        dev = writer.begin_page(mediabox)
        more, _ = story.place(where)
        story.draw(dev)
        writer.end_page()
    writer.close()


def _render_pdf_to_images(pdf_path: str, output_path: str, img_fmt: str = "png", dpi: int = 180, prefix: str = "sayfa") -> dict:
    if fitz is None:
        raise RuntimeError("PyMuPDF yüklü değil.")
    ext = "jpg" if img_fmt in ("jpg", "jpeg") else "png"
    save_fmt = "jpeg" if ext == "jpg" else "png"
    doc = fitz.open(pdf_path)
    try:
        n = len(doc)
        if n == 0:
            raise RuntimeError("Belgede sayfa bulunamadı.")
        if n == 1:
            final_path = _unique_path_with_ext(output_path, f".{ext}")
            pix = doc[0].get_pixmap(dpi=dpi, alpha=False)
            pix.save(final_path)
            if Path(final_path).resolve() != Path(output_path).resolve() and Path(output_path).exists():
                try:
                    os.remove(output_path)
                except Exception:
                    pass
            return {"ok": True, "outputPath": final_path, "outputSize": os.path.getsize(final_path)}
        final_zip = _unique_path_with_ext(output_path, ".zip")
        with zipfile.ZipFile(final_zip, "w", zipfile.ZIP_DEFLATED) as zf:
            for i in range(n):
                pix = doc[i].get_pixmap(dpi=dpi, alpha=False)
                zf.writestr(f"{prefix}_{i + 1:03d}.{ext}", pix.tobytes(output=save_fmt))
        if Path(final_zip).resolve() != Path(output_path).resolve() and Path(output_path).exists():
            try:
                os.remove(output_path)
            except Exception:
                pass
        return {
            "ok": True,
            "outputPath": final_zip,
            "outputSize": os.path.getsize(final_zip),
            "engine": f"{n} görsel (ZIP)",
        }
    finally:
        doc.close()


# ---------------------------------------------------------------------------
# Isolated Headless Microsoft Office COM Runner (Subprocess)
# ---------------------------------------------------------------------------
@contextlib.contextmanager
def _acquire_com_lock(timeout_ms: int = 120_000):
    if os.name != "nt":
        yield True
        return
    import ctypes
    from ctypes import wintypes

    k32 = ctypes.WinDLL("kernel32", use_last_error=True)
    k32.CreateMutexW.argtypes = [wintypes.LPVOID, wintypes.BOOL, wintypes.LPCWSTR]
    k32.CreateMutexW.restype = wintypes.HANDLE
    k32.WaitForSingleObject.argtypes = [wintypes.HANDLE, wintypes.DWORD]
    k32.WaitForSingleObject.restype = wintypes.DWORD
    k32.ReleaseMutex.argtypes = [wintypes.HANDLE]
    k32.ReleaseMutex.restype = wintypes.BOOL
    k32.CloseHandle.argtypes = [wintypes.HANDLE]
    k32.CloseHandle.restype = wintypes.BOOL

    h = k32.CreateMutexW(None, False, "Local\\MedyaStudyosu_OfficeComLock")
    if not h:
        yield False
        return
    acquired = False
    try:
        rc = k32.WaitForSingleObject(h, timeout_ms)
        acquired = rc in (0x00000000, 0x00000080)  # WAIT_OBJECT_0 or WAIT_ABANDONED
        yield acquired
    finally:
        if acquired:
            k32.ReleaseMutex(h)
        k32.CloseHandle(h)


def _list_exe_pids(exe_name: str) -> set[int]:
    if os.name != "nt":
        return set()
    try:
        out = subprocess.check_output(
            ["tasklist", "/FI", f"IMAGENAME eq {exe_name}", "/FO", "CSV", "/NH"],
            text=True,
            errors="ignore",
            timeout=5,
            creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0),
        )
        pids: set[int] = set()
        for ln in out.splitlines():
            parts = [p.strip('"') for p in ln.split('","')]
            if len(parts) >= 2 and parts[1].isdigit():
                pids.add(int(parts[1]))
        return pids
    except Exception:
        return set()


def _pid_from_hwnd(hwnd: int) -> int | None:
    if os.name != "nt" or not hwnd:
        return None
    try:
        import ctypes
        from ctypes import wintypes

        u32 = ctypes.WinDLL("user32", use_last_error=True)
        u32.GetWindowThreadProcessId.argtypes = [wintypes.HWND, ctypes.POINTER(wintypes.DWORD)]
        u32.GetWindowThreadProcessId.restype = wintypes.DWORD
        pid = wintypes.DWORD(0)
        u32.GetWindowThreadProcessId(wintypes.HWND(int(hwnd)), ctypes.byref(pid))
        return int(pid.value) if pid.value > 0 else None
    except Exception:
        return None


def _wait_pid_exit(pid: int, timeout_sec: float = 3.0) -> bool:
    if os.name != "nt" or not pid or pid <= 0:
        return True
    try:
        import ctypes
        from ctypes import wintypes

        k32 = ctypes.WinDLL("kernel32", use_last_error=True)
        k32.OpenProcess.argtypes = [wintypes.DWORD, wintypes.BOOL, wintypes.DWORD]
        k32.OpenProcess.restype = wintypes.HANDLE
        k32.WaitForSingleObject.argtypes = [wintypes.HANDLE, wintypes.DWORD]
        k32.WaitForSingleObject.restype = wintypes.DWORD
        k32.CloseHandle.argtypes = [wintypes.HANDLE]
        k32.CloseHandle.restype = wintypes.BOOL

        h = k32.OpenProcess(0x00100000, False, int(pid))  # SYNCHRONIZE
        if not h:
            return True
        try:
            rc = k32.WaitForSingleObject(h, max(0, int(timeout_sec * 1000)))
            return rc == 0x00000000
        finally:
            k32.CloseHandle(h)
    except Exception:
        return True


def _terminate_pid_and_wait(pid: int, timeout_sec: float = 3.0):
    if os.name != "nt" or not pid or pid <= 0:
        return
    try:
        subprocess.run(
            ["taskkill", "/F", "/T", "/PID", str(int(pid))],
            stdout=subprocess.DEVNULL,
            stderr=subprocess.DEVNULL,
            timeout=5,
            creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0),
        )
    except Exception:
        pass
    _wait_pid_exit(pid, timeout_sec=timeout_sec)


def _read_recorded_pid(pid_path: Path) -> int | None:
    try:
        if pid_path.exists():
            raw = pid_path.read_text(encoding="utf-8").strip()
            if raw.isdigit() and int(raw) > 0:
                return int(raw)
    except Exception:
        pass
    return None


def _run_com_subprocess(req: dict, timeout_sec: int = 45) -> dict:
    if os.name != "nt" or _win32_client is None:
        return {"ok": False, "error": "COM kullanılamıyor."}
    lock_wait_ms = max(120_000, (timeout_sec + 15) * 1000)
    with _acquire_com_lock(timeout_ms=lock_wait_ms) as locked:
        if not locked:
            return {"ok": False, "error": "Office COM kilidi zaman aşımına uğradı."}
        with tempfile.TemporaryDirectory() as tmpdir:
            req_p = Path(tmpdir) / "com_req.json"
            res_p = Path(tmpdir) / "com_res.json"
            pid_p = Path(tmpdir) / "com_pid.txt"
            com_req = dict(req)
            com_req["_pidPath"] = str(pid_p)
            req_p.write_text(json.dumps(com_req, ensure_ascii=False), encoding="utf-8")
            proc = None
            try:
                proc = subprocess.Popen(
                    [sys.executable, str(Path(__file__).resolve()), "--com-task", str(req_p), str(res_p)],
                    stdout=subprocess.PIPE,
                    stderr=subprocess.PIPE,
                    creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0),
                )
                _, stderr = proc.communicate(timeout=timeout_sec)
                spawned_pid = _read_recorded_pid(pid_p)
                if spawned_pid and not _wait_pid_exit(spawned_pid, timeout_sec=3.0):
                    _terminate_pid_and_wait(spawned_pid, timeout_sec=2.0)
                if res_p.exists():
                    return json.loads(res_p.read_text(encoding="utf-8"))
                err = (stderr or b"").decode("utf-8", errors="replace").strip()
                return {"ok": False, "error": err or f"COM çıkış kodu {proc.returncode}"}
            except subprocess.TimeoutExpired:
                if proc is not None:
                    _terminate_pid_and_wait(proc.pid, timeout_sec=2.0)
                    try:
                        proc.kill()
                    except Exception:
                        pass
                spawned_pid = _read_recorded_pid(pid_p)
                if spawned_pid:
                    _terminate_pid_and_wait(spawned_pid, timeout_sec=3.0)
                return {"ok": False, "error": "Office COM zaman aşımına uğradı."}
            except Exception as ex:
                spawned_pid = _read_recorded_pid(pid_p)
                if spawned_pid and not _wait_pid_exit(spawned_pid, timeout_sec=2.0):
                    _terminate_pid_and_wait(spawned_pid, timeout_sec=2.0)
                return {"ok": False, "error": str(ex)}


def _exec_com_task(req: dict) -> dict:
    import pythoncom
    import win32com.client

    pid_path = req.get("_pidPath")

    def record_pid(pid: int | None):
        if pid and pid > 0 and pid_path:
            try:
                Path(pid_path).write_text(str(int(pid)), encoding="utf-8")
            except Exception:
                pass

    pythoncom.CoInitialize()
    try:
        app_kind = (req.get("app") or "").lower()
        src = str(Path(req["inputPath"]).resolve())
        dst = str(Path(req["outputPath"]).resolve())
        fmt = (req.get("targetFormat") or "").lower().strip(".")
        _ensure_parent(dst)

        if app_kind == "word":
            before_pids = _list_exe_pids("WINWORD.EXE")
            word = win32com.client.DispatchEx("Word.Application")
            doc = None
            try:
                word_pid = None
                try:
                    if getattr(word, "Windows", None) is not None and word.Windows.Count > 0:
                        word_pid = _pid_from_hwnd(int(word.ActiveWindow.Hwnd))
                except Exception:
                    word_pid = None
                if not word_pid:
                    new_pids = _list_exe_pids("WINWORD.EXE") - before_pids
                    word_pid = next(iter(new_pids), None)
                record_pid(word_pid)

                word.Visible = False
                word.DisplayAlerts = 0
                try:
                    word.AutomationSecurity = 3  # msoAutomationSecurityForceDisable
                except Exception:
                    pass
                doc = word.Documents.Open(
                    src,
                    ConfirmConversions=False,
                    ReadOnly=True,
                    AddToRecentFiles=False,
                    NoEncodingDialog=True,
                    Visible=False,
                )
                if not word_pid:
                    try:
                        word_pid = _pid_from_hwnd(int(doc.ActiveWindow.Hwnd))
                        record_pid(word_pid)
                    except Exception:
                        pass
                if fmt == "pdf":
                    doc.ExportAsFixedFormat(OutputFileName=dst, ExportFormat=17)  # wdExportFormatPDF
                else:
                    fmt_map = {
                        "docx": 12,
                        "doc": 0,
                        "rtf": 6,
                        "odt": 23,
                        "html": 10,
                        "txt": 7,
                    }
                    if fmt not in fmt_map:
                        return {"ok": False, "error": f"Word COM desteklemiyor: {fmt}"}
                    doc.SaveAs2(FileName=dst, FileFormat=fmt_map[fmt])
                ok = os.path.exists(dst) and os.path.getsize(dst) > 0
                return {"ok": ok, "engine": "Microsoft Word"}
            finally:
                try:
                    if doc is not None:
                        doc.Close(SaveChanges=0)
                except Exception:
                    pass
                doc = None
                try:
                    word.Quit(SaveChanges=0)
                except Exception:
                    pass
                word = None

        if app_kind == "excel":
            before_pids = _list_exe_pids("EXCEL.EXE")
            excel = win32com.client.DispatchEx("Excel.Application")
            wb = None
            try:
                excel_pid = None
                try:
                    excel_pid = _pid_from_hwnd(int(excel.Hwnd))
                except Exception:
                    excel_pid = None
                if not excel_pid:
                    new_pids = _list_exe_pids("EXCEL.EXE") - before_pids
                    excel_pid = next(iter(new_pids), None)
                record_pid(excel_pid)

                excel.Visible = False
                excel.DisplayAlerts = False
                try:
                    excel.AutomationSecurity = 3
                except Exception:
                    pass
                wb = excel.Workbooks.Open(src, UpdateLinks=0, ReadOnly=True, AddToMru=False)
                if fmt == "pdf":
                    for ws in wb.Worksheets:
                        try:
                            ws.PageSetup.Zoom = False
                            ws.PageSetup.FitToPagesWide = 1
                            ws.PageSetup.FitToPagesTall = False
                            used = ws.UsedRange
                            if used and used.Columns.Count > 6:
                                ws.PageSetup.Orientation = 2  # xlLandscape
                        except Exception:
                            pass
                    wb.ExportAsFixedFormat(0, dst)  # xlTypePDF
                else:
                    fmt_map = {
                        "xlsx": 51,
                        "xls": 56,
                        "ods": 60,
                        "html": 44,
                        "csv": 62,  # xlCSVUTF8
                    }
                    if fmt not in fmt_map:
                        return {"ok": False, "error": f"Excel COM desteklemiyor: {fmt}"}
                    wb.SaveAs(Filename=dst, FileFormat=fmt_map[fmt])
                return {"ok": os.path.exists(dst) and os.path.getsize(dst) > 0, "engine": "Microsoft Excel"}
            finally:
                try:
                    if wb is not None:
                        wb.Close(SaveChanges=False)
                except Exception:
                    pass
                wb = None
                try:
                    excel.Quit()
                except Exception:
                    pass
                excel = None

        if app_kind == "powerpoint":
            before_pids = _list_exe_pids("POWERPNT.EXE")
            ppt = win32com.client.Dispatch("PowerPoint.Application")
            had_open = bool(before_pids)
            pres = None
            try:
                try:
                    if ppt.Presentations.Count > 0:
                        had_open = True
                except Exception:
                    pass
                if not had_open:
                    ppt_pid = None
                    try:
                        ppt_pid = _pid_from_hwnd(int(ppt.HWND))
                    except Exception:
                        ppt_pid = None
                    if not ppt_pid:
                        new_pids = _list_exe_pids("POWERPNT.EXE") - before_pids
                        ppt_pid = next(iter(new_pids), None)
                    record_pid(ppt_pid)
                    try:
                        ppt.DisplayAlerts = 1  # ppAlertsNone
                    except Exception:
                        pass
                pres = ppt.Presentations.Open(src, ReadOnly=-1, Untitled=0, WithWindow=0)
                if fmt == "pdf":
                    pres.SaveAs(dst, 32)  # ppSaveAsPDF
                elif fmt == "pptx":
                    pres.SaveAs(dst, 24)  # ppSaveAsOpenXMLPresentation
                elif fmt == "ppt":
                    pres.SaveAs(dst, 1)  # ppSaveAsPresentation
                elif fmt == "odp":
                    pres.SaveAs(dst, 35)  # ppSaveAsOpenDocumentPresentation
                elif fmt == "rtf":
                    pres.SaveAs(dst, 6)  # ppSaveAsRTF
                elif fmt in ("png", "jpg", "jpeg"):
                    with tempfile.TemporaryDirectory() as slide_tmp:
                        slide_dir = Path(slide_tmp)
                        ext_img = "JPG" if fmt in ("jpg", "jpeg") else "PNG"
                        pres.Export(str(slide_dir), ext_img)
                        imgs = sorted(slide_dir.glob(f"*.{ext_img.lower()}"))
                        if not imgs:
                            imgs = sorted(slide_dir.glob("*.*"))
                        if not imgs:
                            return {"ok": False, "error": "PowerPoint slayt görseli üretemedi."}
                        if len(imgs) == 1:
                            final_img = _unique_path_with_ext(dst, f".{ext_img.lower()}")
                            shutil.copyfile(str(imgs[0]), final_img)
                            return {"ok": True, "outputPath": final_img, "engine": "Microsoft PowerPoint"}
                        final_zip = _unique_path_with_ext(dst, ".zip")
                        with zipfile.ZipFile(final_zip, "w", zipfile.ZIP_DEFLATED) as zf:
                            for idx, im_p in enumerate(imgs, 1):
                                zf.writestr(f"slayt_{idx:03d}.{ext_img.lower()}", im_p.read_bytes())
                        return {"ok": True, "outputPath": final_zip, "engine": f"Microsoft PowerPoint ({len(imgs)} slayt)"}
                else:
                    return {"ok": False, "error": f"PowerPoint COM desteklemiyor: {fmt}"}
                return {"ok": os.path.exists(dst) and os.path.getsize(dst) > 0, "engine": "Microsoft PowerPoint"}
            finally:
                try:
                    if pres is not None:
                        pres.Close()
                except Exception:
                    pass
                pres = None
                try:
                    if not had_open and ppt.Presentations.Count == 0:
                        ppt.Quit()
                except Exception:
                    pass
                ppt = None

        if app_kind == "access":
            db_engine = win32com.client.Dispatch("DAO.DBEngine.120")
            db = db_engine.OpenDatabase(src, False, True)  # read-only
            tables = []
            try:
                for tdef in db.TableDefs:
                    tname = str(tdef.Name)
                    if tname.startswith("MSys") or tname.startswith("~"):
                        continue
                    rs = db.OpenRecordset(tname)
                    try:
                        headers = [str(f.Name) for f in rs.Fields]
                        rows = [headers]
                        while not rs.EOF:
                            row = []
                            for f in rs.Fields:
                                v = f.Value
                                if isinstance(v, (datetime, date)):
                                    row.append(v.isoformat())
                                elif isinstance(v, (bytes, bytearray)):
                                    row.append(f"[{len(v)} bayt]")
                                elif v is None:
                                    row.append("")
                                else:
                                    row.append(v)
                            rows.append(row)
                            rs.MoveNext()
                        tables.append({"name": tname, "rows": rows})
                    finally:
                        rs.Close()
            finally:
                db.Close()
            Path(dst).write_text(json.dumps({"tables": tables}, ensure_ascii=False), encoding="utf-8")
            return {"ok": True, "outputPath": dst, "engine": f"Microsoft Access ({len(tables)} tablo)"}

        return {"ok": False, "error": f"Bilinmeyen COM uygulaması: {app_kind}"}
    except Exception as ex:
        return {"ok": False, "error": str(ex), "trace": traceback.format_exc()}
    finally:
        pythoncom.CoUninitialize()


# ---------------------------------------------------------------------------
# Intermediate Document Model: {"title", "blocks": [...]}
# Block types:
#   {"type": "heading", "level": 1..3, "text": "..."}
#   {"type": "para", "runs": [{"text", "bold", "italic", "mono"}]}
#   {"type": "table", "rows": [[...]]}
#   {"type": "image", "data": bytes, "ext": "png"}
#   {"type": "pagebreak"}
# ---------------------------------------------------------------------------
def _extract_ole_strings(data: bytes) -> list[str]:
    """Extract readable Unicode/Turkish text runs from legacy binary OLE streams."""
    lines = []
    # UTF-16LE sequences
    for m in re.finditer(rb"(?:[\x20-\x7e\x00-\xff]\x00|\xc0-\xff\x00|[\x1e\x1f\x30\x31\x5e\x5f]\x01){5,}", data):
        try:
            s = m.group(0).decode("utf-16le", errors="ignore")
            s = re.sub(r"[\x00-\x08\x0b\x0c\x0e-\x1f]+", " ", s).strip()
            if len(s) >= 4 and any(ch.isalpha() for ch in s):
                lines.append(s)
        except Exception:
            pass
    if not lines:
        for m in re.finditer(rb"[\x20-\x7e\xc7\xd6\xdc\xe7\xf6\xfc\xd0\xf0\xdd\xfd\xde\xfe]{6,}", data):
            try:
                s = m.group(0).decode("cp1254", errors="ignore").strip()
                if len(s) >= 5 and any(ch.isalpha() for ch in s):
                    lines.append(s)
            except Exception:
                pass
    # Deduplicate consecutive noise
    cleaned = []
    seen_recent = set()
    for ln in lines:
        if ln in seen_recent:
            continue
        cleaned.append(ln)
        seen_recent.add(ln)
        if len(seen_recent) > 8:
            seen_recent.clear()
    return cleaned


def _read_doc_model(src_path: str, src_ext: str) -> dict:
    ext = src_ext.lower().strip(".")
    title = Path(src_path).stem
    blocks = []

    if ext in ("docx", "docm", "dotx", "dotm"):
        if DocxDocument is None:
            raise RuntimeError("python-docx yüklü değil.")
        d = DocxDocument(src_path)
        from docx.oxml.ns import qn
        from docx.table import Table
        from docx.text.paragraph import Paragraph

        for child in d.element.body.iterchildren():
            if child.tag == qn("w:p"):
                # Extract embedded images before skipping empty text paragraphs
                p_images = []
                try:
                    for blip in child.xpath(".//*[local-name()='blip']"):
                        rid = blip.get("{http://schemas.openxmlformats.org/officeDocument/2006/relationships}embed")
                        if rid and rid in d.part.related_parts:
                            blob = d.part.related_parts[rid].blob
                            if blob:
                                p_images.append(blob)
                except Exception:
                    pass

                p = Paragraph(child, d)
                txt = p.text.strip()
                if txt:
                    st = (p.style.name or "").lower() if p.style else ""
                    if "title" in st or "heading 1" in st:
                        blocks.append({"type": "heading", "level": 1, "text": txt})
                    elif "heading 2" in st:
                        blocks.append({"type": "heading", "level": 2, "text": txt})
                    elif "heading 3" in st or "heading 4" in st:
                        blocks.append({"type": "heading", "level": 3, "text": txt})
                    else:
                        runs = [
                            {
                                "text": r.text,
                                "bold": bool(r.bold),
                                "italic": bool(r.italic),
                                "mono": bool(r.font and r.font.name and any(k in r.font.name.lower() for k in ("mono", "cour", "consol"))),
                            }
                            for r in p.runs
                            if r.text
                        ]
                        if not runs:
                            runs = [{"text": txt, "bold": False, "italic": False, "mono": False}]
                        blocks.append({"type": "para", "runs": runs})
                for img_blob in p_images:
                    blocks.append({"type": "image", "data": img_blob, "ext": "png"})
            elif child.tag == qn("w:tbl"):
                tb = Table(child, d)
                rows = [[c.text.strip() for c in r.cells] for r in tb.rows]
                if rows:
                    blocks.append({"type": "table", "rows": rows})
        return {"title": title, "blocks": blocks}

    if ext == "odt":
        if odf_load is None:
            raise RuntimeError("odfpy yüklü değil.")
        doc = odf_load(src_path)
        def elem_text(el):
            parts = []
            for n in el.childNodes:
                if hasattr(n, "data"):
                    parts.append(n.data)
                elif hasattr(n, "childNodes"):
                    parts.append(elem_text(n))
            return "".join(parts)

        for node in doc.text.childNodes:
            tag = getattr(node, "tagName", "")
            if tag == "text:h":
                txt = elem_text(node).strip()
                if txt:
                    lvl_raw = node.getAttribute("outlinelevel") or "1"
                    try:
                        lvl = max(1, min(3, int(lvl_raw)))
                    except Exception:
                        lvl = 1
                    blocks.append({"type": "heading", "level": lvl, "text": txt})
            elif tag == "text:p":
                txt = elem_text(node).strip()
                if txt:
                    blocks.append({"type": "para", "runs": [{"text": txt, "bold": False, "italic": False, "mono": False}]})
            elif tag == "table:table":
                rows = []
                for tr in node.getElementsByType(odf_table.TableRow):
                    r_vals = []
                    for tc in tr.getElementsByType(odf_table.TableCell):
                        rep = tc.getAttribute("numbercolumnsrepeated")
                        rep_n = int(rep) if rep and str(rep).isdigit() else 1
                        val = elem_text(tc).strip()
                        if rep_n > 20 and not val:
                            continue
                        for _ in range(min(rep_n, 20)):
                            r_vals.append(val)
                    if any(v for v in r_vals):
                        rows.append(r_vals)
                if rows:
                    blocks.append({"type": "table", "rows": rows})
        return {"title": title, "blocks": blocks}

    if ext == "rtf":
        raw_bytes = Path(src_path).read_bytes()
        m_cp = re.search(rb"\\ansicpg(\d+)", raw_bytes[:256])
        cp = m_cp.group(1).decode("ascii") if m_cp else ""
        rtf_enc = "utf-8" if cp == "65001" else ("cp1252" if cp == "1252" else "cp1254")
        raw = raw_bytes.decode(rtf_enc, errors="replace")
        if rtf_to_text is not None:
            txt = rtf_to_text(raw, encoding=rtf_enc, errors="replace")
        else:
            txt = re.sub(r"\\[a-zA-Z]+-?\d* ?", "", raw).replace("{", "").replace("}", "")
        for ln in txt.splitlines():
            st = ln.strip()
            if st:
                blocks.append({"type": "para", "runs": [{"text": st, "bold": False, "italic": False, "mono": False}]})
        return {"title": title, "blocks": blocks}

    if ext == "doc":
        raw_head = Path(src_path).read_bytes()[:16]
        if raw_head.startswith(b"{\\rtf"):
            return _read_doc_model(src_path, "rtf")
        # Try Word COM -> temp docx first for lossless legacy .doc reading
        if _find_office_exe("WINWORD.EXE") and _win32_client is not None:
            with tempfile.TemporaryDirectory() as tmpdir:
                tmp_docx = str(Path(tmpdir) / "conv.docx")
                cres = _run_com_subprocess({"app": "word", "inputPath": src_path, "outputPath": tmp_docx, "targetFormat": "docx"})
                if cres.get("ok") and os.path.exists(tmp_docx):
                    return _read_doc_model(tmp_docx, "docx")
        # Fallback OLE text extraction
        if olefile is not None and olefile.isOleFile(src_path):
            with olefile.OleFileIO(src_path) as ole:
                stream = ole.openstream("WordDocument").read() if ole.exists("WordDocument") else Path(src_path).read_bytes()
        else:
            stream = Path(src_path).read_bytes()
        for ln in _extract_ole_strings(stream):
            blocks.append({"type": "para", "runs": [{"text": ln, "bold": False, "italic": False, "mono": False}]})
        return {"title": title, "blocks": blocks}

    if ext == "eml":
        raw = Path(src_path).read_bytes()
        msg = email.message_from_bytes(raw, policy=email.policy.default)
        hdrs = [
            ["Alan", "Değer"],
            ["Konu", str(msg.get("Subject", ""))],
            ["Kimden", str(msg.get("From", ""))],
            ["Kime", str(msg.get("To", ""))],
            ["Tarih", str(msg.get("Date", ""))],
        ]
        blocks.append({"type": "heading", "level": 1, "text": str(msg.get("Subject") or title)})
        blocks.append({"type": "table", "rows": hdrs})
        body_part = msg.get_body(preferencelist=("plain", "html"))
        if body_part:
            body_text = body_part.get_content()
            if body_part.get_content_type() == "text/html":
                body_text = re.sub(r"<(script|style)[^>]*>.*?</\1>", "", body_text, flags=re.DOTALL | re.IGNORECASE)
                body_text = re.sub(r"<br\s*/?>", "\n", body_text, flags=re.IGNORECASE)
                body_text = re.sub(r"</(p|div|li|tr)>", "\n", body_text, flags=re.IGNORECASE)
                body_text = html.unescape(re.sub(r"<[^>]+>", "", body_text))
            for ln in str(body_text).splitlines():
                if ln.strip():
                    blocks.append({"type": "para", "runs": [{"text": ln.strip(), "bold": False, "italic": False, "mono": False}]})
        atts = [p.get_filename() for p in msg.iter_attachments() if p.get_filename()]
        if atts:
            blocks.append({"type": "heading", "level": 2, "text": "Ekler"})
            for a in atts:
                blocks.append({"type": "para", "runs": [{"text": f"• {a}", "bold": False, "italic": False, "mono": False}]})
        return {"title": str(msg.get("Subject") or title), "blocks": blocks}

    if ext == "msg":
        subj, sender, to_addr, body_txt = title, "", "", ""
        if olefile is not None and olefile.isOleFile(src_path):
            with olefile.OleFileIO(src_path) as ole:
                def read_prop(hex_id: str) -> str:
                    for enc, suf in (("utf-16le", "001F"), ("cp1254", "001E")):
                        s_name = f"__substg1.0_{hex_id}{suf}"
                        if ole.exists(s_name):
                            return ole.openstream(s_name).read().decode(enc, errors="ignore").strip("\x00 ")
                    return ""
                subj = read_prop("0037") or title
                sender = read_prop("0C1A") or read_prop("0042")
                to_addr = read_prop("0E04")
                body_txt = read_prop("1000")
        blocks.append({"type": "heading", "level": 1, "text": subj})
        blocks.append({"type": "table", "rows": [["Alan", "Değer"], ["Konu", subj], ["Kimden", sender], ["Kime", to_addr]]})
        for ln in body_txt.splitlines():
            if ln.strip():
                blocks.append({"type": "para", "runs": [{"text": ln.strip(), "bold": False, "italic": False, "mono": False}]})
        return {"title": subj, "blocks": blocks}

    if ext in ("md", "markdown", "txt", "html", "htm", "tex"):
        raw = Path(src_path).read_text(encoding="utf-8-sig", errors="replace")
        if ext in ("html", "htm"):
            raw = re.sub(r"<(script|style)[^>]*>.*?</\1>", "", raw, flags=re.DOTALL | re.IGNORECASE)
            raw = re.sub(r"<br\s*/?>", "\n", raw, flags=re.IGNORECASE)
            raw = re.sub(r"</(p|div|h[1-6]|li|tr)>", "\n", raw, flags=re.IGNORECASE)
            raw = html.unescape(re.sub(r"<[^>]+>", "", raw))
        is_md = ext in ("md", "markdown")
        table_buf = []

        def _flush_md_table():
            if not table_buf:
                return
            rows = []
            for idx, tbl_ln in enumerate(table_buf):
                cells = [c.strip() for c in tbl_ln.strip().strip("|").split("|")]
                if idx == 1 and all(re.match(r"^:?-{2,}:?$", c) for c in cells if c):
                    continue
                rows.append(cells)
            if rows:
                blocks.append({"type": "table", "rows": rows})
            table_buf.clear()

        for ln in raw.splitlines():
            st = ln.strip()
            if is_md and st.startswith("|") and "|" in st[1:]:
                table_buf.append(st)
                continue
            if is_md:
                _flush_md_table()
            if not st:
                continue
            m = re.match(r"^(#{1,3})\s+(.*)$", st)
            if m and is_md:
                blocks.append({"type": "heading", "level": len(m.group(1)), "text": m.group(2)})
            elif is_md and re.match(r"^[-*+]\s+", st):
                blocks.append({"type": "para", "runs": [{"text": st, "bold": False, "italic": False, "mono": False}], "bullet": True})
            else:
                blocks.append({"type": "para", "runs": [{"text": st, "bold": False, "italic": False, "mono": False}]})
        if is_md:
            _flush_md_table()
        return {"title": title, "blocks": blocks}

    if ext == "pdf":
        if fitz is None:
            raise RuntimeError("PyMuPDF yüklü değil.")
        d = fitz.open(src_path)
        try:
            for pno in range(len(d)):
                if pno > 0:
                    blocks.append({"type": "pagebreak"})
                txt = d[pno].get_text("text").replace("\xa0", " ")
                for ln in txt.splitlines():
                    if ln.strip():
                        blocks.append({"type": "para", "runs": [{"text": ln.strip(), "bold": False, "italic": False, "mono": False}]})
        finally:
            d.close()
        return {"title": title, "blocks": blocks}

    raise ValueError(f"Okunamayan belge formatı: {ext}")


# ---------------------------------------------------------------------------
# Document Writers (DOCX / RTF / ODT / HTML / MD / TXT / TEX / PDF)
# ---------------------------------------------------------------------------
def _write_docx_from_model(model: dict, output_path: str):
    if DocxDocument is None:
        raise RuntimeError("python-docx yüklü değil.")
    _ensure_parent(output_path)
    doc = DocxDocument()
    for blk in model.get("blocks", []):
        bt = blk.get("type")
        if bt == "heading":
            doc.add_heading(blk.get("text", ""), level=max(1, min(3, int(blk.get("level", 1)))))
        elif bt == "para":
            if blk.get("bullet"):
                text = re.sub(r"^[-*+]\s+", "", "".join(r.get("text", "") for r in blk.get("runs", [])))
                doc.add_paragraph(text, style="List Bullet")
                continue
            p = doc.add_paragraph()
            for r in blk.get("runs", []):
                run = p.add_run(r.get("text", ""))
                run.bold = bool(r.get("bold"))
                run.italic = bool(r.get("italic"))
                if r.get("mono"):
                    run.font.name = "Consolas"
        elif bt == "table":
            rows = blk.get("rows") or []
            if not rows:
                continue
            ncols = max(len(r) for r in rows)
            tb = doc.add_table(rows=len(rows), cols=ncols)
            tb.style = "Table Grid"
            for r_idx, row in enumerate(rows):
                for c_idx in range(ncols):
                    val = str(row[c_idx]) if c_idx < len(row) and row[c_idx] is not None else ""
                    cell = tb.cell(r_idx, c_idx)
                    cell.text = val
                    if r_idx == 0 and cell.paragraphs and cell.paragraphs[0].runs:
                        cell.paragraphs[0].runs[0].bold = True
        elif bt == "image":
            try:
                img_bytes = blk.get("data")
                if img_bytes:
                    png_bytes, _, _ = _normalize_image_png(img_bytes)
                    doc.add_picture(io.BytesIO(png_bytes), width=DocxInches(5.6))
            except Exception:
                pass
        elif bt == "pagebreak":
            doc.add_page_break()
    doc.save(output_path)


def _rtf_escape(text: str) -> str:
    out = []
    for ch in str(text or ""):
        code = ord(ch)
        if ch == "\\":
            out.append("\\\\")
        elif ch == "{":
            out.append("\\{")
        elif ch == "}":
            out.append("\\}")
        elif ch == "\n":
            out.append("\\line ")
        elif code < 128:
            out.append(ch)
        else:
            # Signed 16-bit integer for RTF \uN?
            s_code = code if code <= 32767 else code - 65536
            out.append(f"\\u{s_code}?")
    return "".join(out)


def _write_rtf_from_model(model: dict, output_path: str):
    _ensure_parent(output_path)
    parts = [
        r"{\rtf1\ansi\ansicpg1254\deff0\uc1",
        r"{\fonttbl{\f0 Times New Roman;}{\f1 Calibri;}{\f2 Consolas;}}",
        r"\f0\fs22 ",
    ]
    for blk in model.get("blocks", []):
        bt = blk.get("type")
        if bt == "heading":
            lvl = int(blk.get("level", 1))
            fs = 34 if lvl == 1 else (28 if lvl == 2 else 24)
            parts.append(r"\pard\sb180\sa80\b\fs" + str(fs) + " " + _rtf_escape(blk.get("text", "")) + r"\b0\fs22\par" + "\n")
        elif bt == "para":
            line = []
            for r in blk.get("runs", []):
                t = _rtf_escape(r.get("text", ""))
                if r.get("mono"):
                    t = r"\f2 " + t + r"\f0 "
                if r.get("bold"):
                    t = r"\b " + t + r"\b0 "
                if r.get("italic"):
                    t = r"\i " + t + r"\i0 "
                line.append(t)
            parts.append(r"\pard\sa100 " + "".join(line) + r"\par" + "\n")
        elif bt == "table":
            rows = blk.get("rows") or []
            if not rows:
                continue
            ncols = max(len(r) for r in rows)
            col_w = max(1200, int(9000 / max(1, ncols)))
            for r_idx, row in enumerate(rows):
                parts.append(r"\trowd\trgaph70")
                for c_idx in range(ncols):
                    parts.append(rf"\clbrdrt\brdrs\clbrdrl\brdrs\clbrdrb\brdrs\clbrdrr\brdrs\cellx{(c_idx + 1) * col_w}")
                parts.append(" ")
                for c_idx in range(ncols):
                    val = _rtf_escape(row[c_idx] if c_idx < len(row) and row[c_idx] is not None else "")
                    if r_idx == 0:
                        val = r"\b " + val + r"\b0 "
                    parts.append(r"\intbl " + val + r"\cell ")
                parts.append(r"\row" + "\n")
        elif bt == "image":
            try:
                img_bytes = blk.get("data")
                if img_bytes:
                    png_bytes, iw, ih = _normalize_image_png(img_bytes)
                    tw_w = min(8400, iw * 15)
                    tw_h = max(120, int(round(tw_w * (ih / float(iw)))))
                    parts.append(
                        rf"{{\pard\sa100{{\pict\pngblip\picw{iw}\pich{ih}\picwgoal{tw_w}\pichgoal{tw_h} "
                        + png_bytes.hex()
                        + r"}\par}" + "\n"
                    )
            except Exception:
                pass
        elif bt == "pagebreak":
            parts.append(r"\page " + "\n")
    parts.append("}")
    Path(output_path).write_text("".join(parts), encoding="ascii")


def _write_odt_from_model(model: dict, output_path: str):
    if odf is None:
        raise RuntimeError("odfpy yüklü değil.")
    _ensure_parent(output_path)
    doc = OpenDocumentText()
    for blk in model.get("blocks", []):
        bt = blk.get("type")
        if bt == "heading":
            lvl = max(1, min(3, int(blk.get("level", 1))))
            doc.text.addElement(odf_text.H(outlinelevel=lvl, text=blk.get("text", "")))
        elif bt == "para":
            txt = "".join(r.get("text", "") for r in blk.get("runs", []))
            doc.text.addElement(odf_text.P(text=txt))
        elif bt == "image":
            try:
                img_bytes = blk.get("data")
                if img_bytes:
                    png_bytes, iw, ih = _normalize_image_png(img_bytes)
                    href = doc.addPictureFromString(png_bytes, "image/png")
                    w_cm = min(15.0, max(2.0, iw * 0.0264583))
                    h_cm = max(1.0, w_cm * (ih / float(iw)))
                    p = odf_text.P()
                    fr = odf_draw.Frame(width=f"{w_cm:.2f}cm", height=f"{h_cm:.2f}cm", anchortype="as-char")
                    fr.addElement(odf_draw.Image(href=href))
                    p.addElement(fr)
                    doc.text.addElement(p)
            except Exception:
                pass
        elif bt == "table":
            rows = blk.get("rows") or []
            if not rows:
                continue
            ncols = max(len(r) for r in rows)
            tb = odf_table.Table()
            for _ in range(ncols):
                tb.addElement(odf_table.TableColumn())
            for row in rows:
                tr = odf_table.TableRow()
                for c_idx in range(ncols):
                    val = str(row[c_idx]) if c_idx < len(row) and row[c_idx] is not None else ""
                    tc = odf_table.TableCell(valuetype="string")
                    tc.addElement(odf_text.P(text=val))
                    tr.addElement(tc)
                tb.addElement(tr)
            doc.text.addElement(tb)
    doc.save(output_path)


def _model_to_html_body(model: dict) -> str:
    out = []
    for blk in model.get("blocks", []):
        bt = blk.get("type")
        if bt == "heading":
            lvl = max(1, min(3, int(blk.get("level", 1))))
            out.append(f"<h{lvl}>{html.escape(blk.get('text', ''))}</h{lvl}>")
        elif bt == "para":
            spans = []
            for r in blk.get("runs", []):
                t = html.escape(r.get("text", ""))
                if r.get("mono"):
                    t = f"<code>{t}</code>"
                if r.get("bold"):
                    t = f"<strong>{t}</strong>"
                if r.get("italic"):
                    t = f"<em>{t}</em>"
                spans.append(t)
            out.append(f"<p>{''.join(spans)}</p>")
        elif bt == "table":
            rows = blk.get("rows") or []
            if not rows:
                continue
            out.append("<table>")
            for r_idx, row in enumerate(rows):
                tag = "th" if r_idx == 0 else "td"
                out.append("<tr>" + "".join(f"<{tag}>{html.escape(str(c if c is not None else ''))}</{tag}>" for c in row) + "</tr>")
            out.append("</table>")
        elif bt == "image":
            try:
                img_bytes = blk.get("data")
                if img_bytes:
                    png_bytes, _, _ = _normalize_image_png(img_bytes)
                    b64 = base64.b64encode(png_bytes).decode("ascii")
                    out.append(f'<p><img src="data:image/png;base64,{b64}" style="max-width:100%;max-height:420px;" alt="image"/></p>')
            except Exception:
                pass
        elif bt == "pagebreak":
            out.append('<div style="page-break-before:always;"></div>')
    return "\n".join(out)


def _model_to_md(model: dict) -> str:
    out = []
    for blk in model.get("blocks", []):
        bt = blk.get("type")
        if bt == "heading":
            out.append("#" * max(1, min(3, int(blk.get("level", 1)))) + " " + blk.get("text", ""))
        elif bt == "para":
            parts = []
            for r in blk.get("runs", []):
                t = r.get("text", "")
                if r.get("bold"):
                    t = f"**{t.strip()}**" if t.strip() else t
                elif r.get("italic"):
                    t = f"*{t.strip()}*" if t.strip() else t
                parts.append(t)
            out.append("".join(parts))
        elif bt == "table":
            rows = blk.get("rows") or []
            if not rows:
                continue
            ncols = max(len(r) for r in rows)
            def fr(r):
                return "| " + " | ".join(str(r[i] if i < len(r) and r[i] is not None else "").replace("\n", " ") for i in range(ncols)) + " |"
            out.append(fr(rows[0]))
            out.append("| " + " | ".join("---" for _ in range(ncols)) + " |")
            for r in rows[1:]:
                out.append(fr(r))
        elif bt == "pagebreak":
            out.append("---")
    return "\n\n".join(out) + "\n"


def _model_to_txt(model: dict) -> str:
    out = []
    for blk in model.get("blocks", []):
        bt = blk.get("type")
        if bt == "heading":
            out.append(blk.get("text", ""))
        elif bt == "para":
            out.append("".join(r.get("text", "") for r in blk.get("runs", [])))
        elif bt == "table":
            for r in blk.get("rows") or []:
                out.append("\t".join(str(c if c is not None else "").replace("\n", " ") for c in r))
        elif bt == "pagebreak":
            out.append("\n---\n")
    return "\n\n".join(out) + "\n"


def _model_to_tex(model: dict) -> str:
    lines = [
        r"\documentclass[11pt,a4paper]{article}",
        r"\usepackage[utf8]{inputenc}",
        r"\usepackage[T1]{fontenc}",
        r"\usepackage[turkish]{babel}",
        r"\usepackage{amsmath,amssymb,geometry}",
        r"\geometry{margin=2.2cm}",
        r"\title{" + _escape_latex(model.get("title", "Belge")) + r"}",
        r"\author{}",
        r"\date{\today}",
        r"\begin{document}",
        r"\maketitle",
        "",
    ]
    for blk in model.get("blocks", []):
        bt = blk.get("type")
        if bt == "heading":
            cmd = "section" if blk.get("level", 1) == 1 else "subsection"
            lines.append(f"\\{cmd}{{{_escape_latex(blk.get('text', ''))}}}\n")
        elif bt == "para":
            txt = "".join(_escape_latex(r.get("text", "")) for r in blk.get("runs", []))
            lines.append(txt + "\n")
        elif bt == "table":
            rows = blk.get("rows") or []
            if rows:
                ncols = max(len(r) for r in rows)
                lines.append(r"\begin{tabular}{|" + "|".join("l" for _ in range(ncols)) + r"|}")
                lines.append(r"\hline")
                for r in rows:
                    lines.append(" & ".join(_escape_latex(str(r[i] if i < len(r) and r[i] is not None else "")) for i in range(ncols)) + r" \\ \hline")
                lines.append(r"\end{tabular}" + "\n")
    lines.append(r"\end{document}")
    return "\n".join(lines) + "\n"


def _model_to_sheets(model: dict) -> list[dict]:
    sheets = []
    t_idx = 1
    for blk in model.get("blocks", []):
        if blk.get("type") == "table" and blk.get("rows"):
            sheets.append({"name": f"Tablo_{t_idx}", "rows": blk["rows"]})
            t_idx += 1
    if not sheets:
        rows = [["İçerik"]]
        for blk in model.get("blocks", []):
            if blk.get("type") == "heading":
                rows.append([blk.get("text", "")])
            elif blk.get("type") == "para":
                rows.append(["".join(r.get("text", "") for r in blk.get("runs", []))])
        sheets.append({"name": "Sayfa1", "rows": rows})
    return sheets


def _model_to_deck(model: dict) -> dict:
    slides = []
    cur = None
    for blk in model.get("blocks", []):
        bt = blk.get("type")
        if bt == "heading" and int(blk.get("level", 1)) <= 2:
            if cur:
                slides.append(cur)
            cur = {"title": blk.get("text", ""), "bullets": [], "tables": [], "images": [], "notes": ""}
        elif bt == "pagebreak":
            if cur:
                slides.append(cur)
                cur = None
        else:
            if cur is None:
                cur = {"title": model.get("title", "Slayt"), "bullets": [], "tables": [], "images": [], "notes": ""}
            if bt == "para":
                txt = "".join(r.get("text", "") for r in blk.get("runs", [])).strip()
                if txt:
                    cur["bullets"].append(txt)
                    if len(cur["bullets"]) >= 10:
                        slides.append(cur)
                        cur = None
            elif bt == "table":
                cur["tables"].append(blk.get("rows", []))
            elif bt == "image" and blk.get("data"):
                cur["images"].append(blk["data"])
    if cur:
        slides.append(cur)
    if not slides:
        slides.append({"title": model.get("title", "Slayt"), "bullets": [], "tables": [], "images": [], "notes": ""})
    return {"title": model.get("title", "Sunum"), "slides": slides}


# ---------------------------------------------------------------------------
# Spreadsheet / Workbook Model: [{"name": str, "rows": [[...]]}]
# ---------------------------------------------------------------------------
def _read_workbook(src_path: str, src_ext: str) -> list[dict]:
    ext = src_ext.lower().strip(".")
    sheets = []

    if ext in ("xlsx", "xlsm", "xltx", "xltm"):
        if openpyxl is None:
            raise RuntimeError("openpyxl yüklü değil.")
        wb = openpyxl.load_workbook(src_path, data_only=True, read_only=True)
        try:
            for name in wb.sheetnames:
                ws = wb[name]
                rows = [[_coerce_cell(v) for v in row] for row in ws.iter_rows(values_only=True)]
                # Trim trailing completely empty rows
                while rows and not any(str(c).strip() for c in rows[-1]):
                    rows.pop()
                if rows:
                    sheets.append({"name": name, "rows": rows})
        finally:
            wb.close()
        return sheets or [{"name": "Sayfa1", "rows": []}]

    if ext == "xls":
        if xlrd is not None:
            try:
                wb = xlrd.open_workbook(src_path)
                for sname in wb.sheet_names():
                    sh = wb.sheet_by_name(sname)
                    rows = []
                    for r in range(sh.nrows):
                        row = []
                        for c in range(sh.ncols):
                            ctype = sh.cell_type(r, c)
                            val = sh.cell_value(r, c)
                            if ctype == xlrd.XL_CELL_DATE:
                                try:
                                    dt = xlrd.xldate_as_datetime(val, wb.datemode)
                                    val = dt.strftime("%Y-%m-%d %H:%M") if (dt.hour or dt.minute) else dt.strftime("%Y-%m-%d")
                                except Exception:
                                    pass
                            elif ctype == xlrd.XL_CELL_BOOLEAN:
                                val = bool(val)
                            elif ctype == xlrd.XL_CELL_ERROR:
                                val = ""
                            row.append(_coerce_cell(val))
                        rows.append(row)
                    if rows:
                        sheets.append({"name": sname, "rows": rows})
                return sheets or [{"name": "Sayfa1", "rows": []}]
            except Exception:
                pass
        # Fallback Excel COM -> temp xlsx
        if _find_office_exe("EXCEL.EXE") and _win32_client is not None:
            with tempfile.TemporaryDirectory() as tmpdir:
                tmp_xlsx = str(Path(tmpdir) / "conv.xlsx")
                cres = _run_com_subprocess({"app": "excel", "inputPath": src_path, "outputPath": tmp_xlsx, "targetFormat": "xlsx"})
                if cres.get("ok") and os.path.exists(tmp_xlsx):
                    return _read_workbook(tmp_xlsx, "xlsx")
        raise RuntimeError("XLS dosyası okunamadı.")

    if ext == "xlsb":
        if _find_office_exe("EXCEL.EXE") and _win32_client is not None:
            with tempfile.TemporaryDirectory() as tmpdir:
                tmp_xlsx = str(Path(tmpdir) / "conv.xlsx")
                cres = _run_com_subprocess({"app": "excel", "inputPath": src_path, "outputPath": tmp_xlsx, "targetFormat": "xlsx"})
                if cres.get("ok") and os.path.exists(tmp_xlsx):
                    return _read_workbook(tmp_xlsx, "xlsx")
        raise RuntimeError("XLSB dosyaları için Microsoft Excel gereklidir.")

    if ext == "ods":
        if odf_load is None:
            raise RuntimeError("odfpy yüklü değil.")
        doc = odf_load(src_path)
        def cell_txt(tc):
            out = []
            for p in tc.getElementsByType(odf_text.P):
                buf = []
                for n in p.childNodes:
                    if hasattr(n, "data"):
                        buf.append(n.data)
                    elif hasattr(n, "childNodes"):
                        buf.append("".join(getattr(c, "data", "") for c in n.childNodes))
                out.append("".join(buf))
            return "\n".join(out)

        for tb in doc.spreadsheet.getElementsByType(odf_table.Table):
            sname = tb.getAttribute("name") or "Sayfa"
            rows = []
            for tr in tb.getElementsByType(odf_table.TableRow):
                row_rep = tr.getAttribute("numberrowsrepeated")
                row_rep_n = int(row_rep) if row_rep and str(row_rep).isdigit() else 1
                if row_rep_n > 50:
                    continue
                r_vals = []
                for tc in tr.getElementsByType(odf_table.TableCell):
                    col_rep = tc.getAttribute("numbercolumnsrepeated")
                    col_rep_n = int(col_rep) if col_rep and str(col_rep).isdigit() else 1
                    vtype = tc.getAttribute("valuetype") or ""
                    raw_v = tc.getAttribute("value")
                    if vtype in ("float", "currency", "percentage") and raw_v is not None:
                        try:
                            val = float(raw_v)
                            if val.is_integer():
                                val = int(val)
                        except Exception:
                            val = cell_txt(tc)
                    elif vtype == "date" and tc.getAttribute("datevalue"):
                        val = str(tc.getAttribute("datevalue"))
                    else:
                        val = cell_txt(tc)
                    if col_rep_n > 50 and str(val) == "":
                        continue
                    for _ in range(min(col_rep_n, 50)):
                        r_vals.append(val)
                while r_vals and str(r_vals[-1]) == "":
                    r_vals.pop()
                if r_vals:
                    for _ in range(min(row_rep_n, 20)):
                        rows.append(list(r_vals))
            if rows:
                sheets.append({"name": sname, "rows": rows})
        return sheets or [{"name": "Sayfa1", "rows": []}]

    if ext in ("accdb", "mdb"):
        if not (_find_office_exe("MSACCESS.EXE") and _win32_client is not None):
            raise RuntimeError("Access (.accdb/.mdb) dönüşümü için Microsoft Access / DAO sürücüsü gereklidir.")
        with tempfile.TemporaryDirectory() as tmpdir:
            tmp_json = str(Path(tmpdir) / "access.json")
            cres = _run_com_subprocess({"app": "access", "inputPath": src_path, "outputPath": tmp_json}, timeout_sec=60)
            if not cres.get("ok") or not os.path.exists(tmp_json):
                raise RuntimeError(cres.get("error") or "Access veritabanı okunamadı.")
            parsed = json.loads(Path(tmp_json).read_text(encoding="utf-8"))
            return parsed.get("tables") or [{"name": "Tablo1", "rows": []}]

    if ext in ("csv", "tsv"):
        delim = "\t" if ext == "tsv" else ","
        raw = Path(src_path).read_text(encoding="utf-8-sig", errors="replace")
        rows = [r for r in csv.reader(io.StringIO(raw), delimiter=delim)]
        return [{"name": Path(src_path).stem[:31] or "Veri", "rows": rows}]

    if ext == "json":
        parsed = json.loads(Path(src_path).read_text(encoding="utf-8-sig"))
        if isinstance(parsed, dict) and all(isinstance(v, list) for v in parsed.values()):
            for k, lst in parsed.items():
                sheets.append({"name": str(k)[:31], "rows": _dicts_to_rows(lst)})
            return sheets or [{"name": "Veri", "rows": []}]
        if isinstance(parsed, dict):
            parsed = [parsed]
        return [{"name": Path(src_path).stem[:31] or "Veri", "rows": _dicts_to_rows(parsed)}]

    if ext == "xml":
        root = safe_xml_fromstring(Path(src_path).read_text(encoding="utf-8-sig"))
        def _elems_to_recs(elems):
            out = []
            for child in elems:
                d = {f"@{k}": v for k, v in child.attrib.items()}
                for sub in list(child):
                    d[sub.tag] = sub.text or ""
                if not d and child.text:
                    d["value"] = child.text.strip()
                out.append(d)
            return out
        children = list(root)
        if root.tag == "workbook" and children and all(c.tag == "sheet" for c in children):
            for sh in children:
                sname = (sh.attrib.get("name") or "Sayfa")[:31]
                sheets.append({"name": sname, "rows": _dicts_to_rows(_elems_to_recs(list(sh)))})
            return sheets or [{"name": "Veri", "rows": []}]
        return [{"name": root.tag[:31] or "Veri", "rows": _dicts_to_rows(_elems_to_recs(children))}]

    if ext == "pdf":
        return _pdf_to_sheets(src_path)

    if ext in WORD_EXTS:
        return _model_to_sheets(_read_doc_model(src_path, ext))

    raise ValueError(f"Tablo olarak okunamayan format: {ext}")


def _dicts_to_rows(items: list) -> list[list]:
    if not items:
        return []
    if all(isinstance(x, dict) for x in items):
        headers = []
        seen = set()
        for it in items:
            for k in it.keys():
                ks = str(k)
                if ks not in seen:
                    seen.add(ks)
                    headers.append(ks)
        rows = [headers]
        for it in items:
            rows.append([json.dumps(it.get(h), ensure_ascii=False) if isinstance(it.get(h), (dict, list)) else _coerce_cell(it.get(h, "")) for h in headers])
        return rows
    return [[_coerce_cell(x)] for x in items]


def _pdf_to_sheets(pdf_path: str) -> list[dict]:
    if fitz is None:
        raise RuntimeError("PyMuPDF yüklü değil.")
    sheets = []
    doc = fitz.open(pdf_path)
    try:
        for pno in range(len(doc)):
            page = doc[pno]
            found_any = False
            try:
                tf = page.find_tables()
                if tf and getattr(tf, "tables", None):
                    for t_idx, tb in enumerate(tf.tables, 1):
                        data = tb.extract()
                        if data and any(any(str(c or "").strip() for c in r) for r in data):
                            rows = [[str(c or "").replace("\xa0", " ").replace("\n", " ").strip() for c in r] for r in data]
                            sheets.append({"name": f"Sayfa{pno + 1}_T{t_idx}"[:31], "rows": rows})
                            found_any = True
            except Exception:
                pass
            if not found_any:
                # Fallback: cluster text spans by row baseline y-coordinate
                td = page.get_text("dict")
                line_items = []
                for blk in td.get("blocks", []):
                    if blk.get("type") != 0:
                        continue
                    for ln in blk.get("lines", []):
                        for sp in ln.get("spans", []):
                            t = (sp.get("text") or "").replace("\xa0", " ").strip()
                            if t:
                                bb = sp.get("bbox", [0, 0, 0, 0])
                                line_items.append((bb[1], bb[0], t))
                if line_items:
                    line_items.sort(key=lambda x: (round(x[0] / 4.0), x[1]))
                    grouped = []
                    for y, x, t in line_items:
                        if grouped and abs(y - grouped[-1][0]) <= 4.0:
                            grouped[-1][1].append((x, t))
                        else:
                            grouped.append((y, [(x, t)]))
                    rows = []
                    for _, cols in grouped:
                        cols.sort(key=lambda c: c[0])
                        rows.append([c[1] for c in cols])
                    sheets.append({"name": f"Sayfa{pno + 1}"[:31], "rows": rows})
    finally:
        doc.close()
    return sheets or [{"name": "Sayfa1", "rows": []}]


# ---------------------------------------------------------------------------
# Spreadsheet Writers (XLSX / XLS / ODS / CSV / TSV / JSON / XML / DOCX / PDF)
# ---------------------------------------------------------------------------
def _write_xlsx(sheets: list[dict], output_path: str):
    if openpyxl is None:
        raise RuntimeError("openpyxl yüklü değil.")
    _ensure_parent(output_path)
    wb = openpyxl.Workbook()
    used = set()
    first = True
    hdr_font = XlFont(bold=True, color="1E1B4B")
    hdr_fill = XlFill(fill_type="solid", start_color="EEF2FF", end_color="EEF2FF")
    thin = XlSide(style="thin", color="CBD5E1")
    border = XlBorder(left=thin, right=thin, top=thin, bottom=thin)

    for sh in sheets:
        sname = _safe_sheet_name(sh.get("name", "Sayfa"), used, 31)
        ws = wb.active if first else wb.create_sheet(title=sname)
        if first:
            ws.title = sname
            first = False
        rows = sh.get("rows") or []
        col_widths = {}
        for r_idx, row in enumerate(rows, 1):
            for c_idx, val in enumerate(row, 1):
                cval = _coerce_cell(val)
                cell = ws.cell(row=r_idx, column=c_idx, value=cval)
                cell.border = border
                if r_idx == 1:
                    cell.font = hdr_font
                    cell.fill = hdr_fill
                col_widths[c_idx] = max(col_widths.get(c_idx, 8), min(56, len(str(cval)) + 3))
        for c_idx, w in col_widths.items():
            ws.column_dimensions[get_column_letter(c_idx)].width = w
    wb.save(output_path)


def _write_xls(sheets: list[dict], output_path: str):
    if xlwt is None:
        raise RuntimeError("xlwt yüklü değil.")
    _ensure_parent(output_path)
    wb = xlwt.Workbook(encoding="utf-8")
    used = set()
    hdr_style = xlwt.easyxf("font: bold on; pattern: pattern solid, fore_colour ice_blue;")
    for sh in sheets:
        sname = _safe_sheet_name(sh.get("name", "Sayfa"), used, 31)
        ws = wb.add_sheet(sname)
        rows = sh.get("rows") or []
        for r_idx, row in enumerate(rows[:65535]):
            for c_idx, val in enumerate(row[:255]):
                cval = _coerce_cell(val)
                if r_idx == 0:
                    ws.write(r_idx, c_idx, cval, hdr_style)
                else:
                    ws.write(r_idx, c_idx, cval)
    wb.save(output_path)


def _write_ods(sheets: list[dict], output_path: str):
    if odf is None:
        raise RuntimeError("odfpy yüklü değil.")
    _ensure_parent(output_path)
    doc = OpenDocumentSpreadsheet()
    used = set()
    for sh in sheets:
        sname = _safe_sheet_name(sh.get("name", "Sayfa"), used, 31)
        tb = odf_table.Table(name=sname)
        for row in sh.get("rows") or []:
            tr = odf_table.TableRow()
            for val in row:
                if isinstance(val, bool):
                    tc = odf_table.TableCell(valuetype="boolean", booleanvalue="true" if val else "false")
                    tc.addElement(odf_text.P(text=str(val)))
                elif isinstance(val, (int, float)):
                    tc = odf_table.TableCell(valuetype="float", value=str(val))
                    tc.addElement(odf_text.P(text=str(val)))
                else:
                    s = str(val if val is not None else "")
                    tc = odf_table.TableCell(valuetype="string")
                    tc.addElement(odf_text.P(text=s))
                tr.addElement(tc)
            tb.addElement(tr)
        doc.spreadsheet.addElement(tb)
    doc.save(output_path)


def _write_csv_or_tsv(sheets: list[dict], output_path: str, delim: str = ",", ext: str = "csv") -> dict:
    non_empty = [s for s in sheets if s.get("rows")] or sheets[:1]
    if len(non_empty) <= 1:
        rows = non_empty[0].get("rows", []) if non_empty else []
        buf = io.StringIO()
        w = csv.writer(buf, delimiter=delim)
        for r in rows:
            w.writerow(["" if v is None else v for v in r])
        _ensure_parent(output_path)
        Path(output_path).write_text(buf.getvalue(), encoding="utf-8-sig")
        return {"ok": True, "outputPath": output_path, "outputSize": os.path.getsize(output_path)}

    # Multi-sheet workbook -> ZIP of per-sheet CSV/TSV
    final_zip = _unique_path_with_ext(output_path, ".zip")
    used = set()
    with zipfile.ZipFile(final_zip, "w", zipfile.ZIP_DEFLATED) as zf:
        for s in non_empty:
            sname = _safe_sheet_name(s.get("name", "Sayfa"), used, 40)
            buf = io.StringIO()
            w = csv.writer(buf, delimiter=delim)
            for r in s.get("rows", []):
                w.writerow(["" if v is None else v for v in r])
            zf.writestr(f"{sname}.{ext}", buf.getvalue().encode("utf-8-sig"))
    if Path(final_zip).resolve() != Path(output_path).resolve() and Path(output_path).exists():
        try:
            os.remove(output_path)
        except Exception:
            pass
    return {
        "ok": True,
        "outputPath": final_zip,
        "outputSize": os.path.getsize(final_zip),
        "engine": f"{len(non_empty)} sayfa (ZIP)",
    }


def _sheets_to_model(title: str, sheets: list[dict]) -> dict:
    blocks = []
    for sh in sheets:
        blocks.append({"type": "heading", "level": 2, "text": sh.get("name", "Sayfa")})
        rows = sh.get("rows") or []
        if rows:
            blocks.append({"type": "table", "rows": rows})
    return {"title": title, "blocks": blocks}


def _sheets_to_json(sheets: list[dict]) -> str:
    def sh_to_objs(rows):
        if not rows:
            return []
        headers = [str(h or f"col_{i + 1}") for i, h in enumerate(rows[0])]
        objs = []
        for r in rows[1:]:
            objs.append({headers[i]: (r[i] if i < len(r) else "") for i in range(len(headers))})
        return objs
    if len(sheets) == 1:
        return json.dumps(sh_to_objs(sheets[0].get("rows", [])), ensure_ascii=False, indent=2)
    return json.dumps({s.get("name", f"Sayfa{i + 1}"): sh_to_objs(s.get("rows", [])) for i, s in enumerate(sheets)}, ensure_ascii=False, indent=2)


def _sheets_to_xml(sheets: list[dict], output_path: str):
    root = ET.Element("workbook")
    for s in sheets:
        sh_el = ET.SubElement(root, "sheet", name=str(s.get("name", "Sayfa")))
        rows = s.get("rows") or []
        if not rows:
            continue
        headers = []
        for i, raw_h in enumerate(rows[0]):
            h = re.sub(r"[^a-zA-Z0-9_-]", "_", str(raw_h or f"col_{i + 1}"))
            if not h or (not h[0].isalpha() and h[0] != "_"):
                h = "col_" + h
            headers.append(h)
        for r in rows[1:]:
            rec = ET.SubElement(sh_el, "row")
            for i, h in enumerate(headers):
                el = ET.SubElement(rec, h)
                el.text = str(r[i] if i < len(r) and r[i] is not None else "")
    ET.indent(root, space="  ")
    _ensure_parent(output_path)
    ET.ElementTree(root).write(output_path, encoding="utf-8", xml_declaration=True)


# ---------------------------------------------------------------------------
# Presentation / Deck Model: {"title": str, "slides": [{"title", "bullets", "tables", "images", "notes"}]}
# ---------------------------------------------------------------------------
def _read_deck(src_path: str, src_ext: str) -> dict:
    ext = src_ext.lower().strip(".")
    title = Path(src_path).stem

    if ext in ("pptx", "pptm", "ppsx", "ppsm", "potx", "potm"):
        if PptxPresentation is None:
            raise RuntimeError("python-pptx yüklü değil.")
        prs = PptxPresentation(src_path)
        slides = []
        for idx, sl in enumerate(prs.slides, 1):
            stitle = ""
            bullets = []
            tables = []
            images = []
            notes_txt = ""
            for shp in sl.shapes:
                if shp.has_text_frame:
                    txt = shp.text_frame.text.strip()
                    if not txt:
                        continue
                    if not stitle and shp == getattr(sl.shapes, "title", None):
                        stitle = txt
                    elif not stitle and len(bullets) == 0 and len(txt) < 120:
                        stitle = txt
                    else:
                        for ln in txt.splitlines():
                            cleaned = _clean_bullet(ln)
                            if cleaned:
                                bullets.append(cleaned)
                if shp.has_table:
                    rows = [[c.text.strip() for c in r.cells] for r in shp.table.rows]
                    if rows:
                        tables.append(rows)
                try:
                    if shp.shape_type == 13 and shp.image:  # MSO_SHAPE_TYPE.PICTURE
                        images.append(shp.image.blob)
                except Exception:
                    pass
            try:
                if sl.has_notes_slide and sl.notes_slide.notes_text_frame:
                    notes_txt = sl.notes_slide.notes_text_frame.text.strip()
            except Exception:
                pass
            slides.append({
                "title": stitle or f"Slayt {idx}",
                "bullets": bullets,
                "tables": tables,
                "images": images,
                "notes": notes_txt,
            })
        return {"title": title, "slides": slides}

    if ext in ("ppt", "pps"):
        if _find_office_exe("POWERPNT.EXE") and _win32_client is not None:
            with tempfile.TemporaryDirectory() as tmpdir:
                tmp_pptx = str(Path(tmpdir) / "conv.pptx")
                cres = _run_com_subprocess({"app": "powerpoint", "inputPath": src_path, "outputPath": tmp_pptx, "targetFormat": "pptx"})
                if cres.get("ok") and os.path.exists(tmp_pptx):
                    return _read_deck(tmp_pptx, "pptx")
        # Fallback OLE text extraction
        if olefile is not None and olefile.isOleFile(src_path):
            with olefile.OleFileIO(src_path) as ole:
                data = ole.openstream("PowerPoint Document").read() if ole.exists("PowerPoint Document") else Path(src_path).read_bytes()
        else:
            data = Path(src_path).read_bytes()
        lines = _extract_ole_strings(data)
        slides = []
        for i in range(0, max(1, len(lines)), 8):
            chunk = lines[i:i + 8]
            slides.append({"title": chunk[0] if chunk else title, "bullets": chunk[1:], "tables": [], "images": [], "notes": ""})
        return {"title": title, "slides": slides}

    if ext == "odp":
        if odf_load is None:
            raise RuntimeError("odfpy yüklü değil.")
        doc = odf_load(src_path)
        def get_txt(el):
            buf = []
            for n in el.childNodes:
                if hasattr(n, "data"):
                    buf.append(n.data)
                elif hasattr(n, "childNodes"):
                    buf.append(get_txt(n))
            return "".join(buf)

        slides = []
        for idx, page in enumerate(doc.presentation.getElementsByType(odf_draw.Page), 1):
            texts = []
            tables = []
            for p in page.getElementsByType(odf_text.P):
                t = get_txt(p).strip()
                if t:
                    texts.append(t)
            for tb in page.getElementsByType(odf_table.Table):
                rows = []
                for tr in tb.getElementsByType(odf_table.TableRow):
                    r = [get_txt(tc).strip() for tc in tr.getElementsByType(odf_table.TableCell)]
                    if any(r):
                        rows.append(r)
                if rows:
                    tables.append(rows)
            slides.append({
                "title": texts[0] if texts else f"Slayt {idx}",
                "bullets": [_clean_bullet(t) for t in texts[1:] if _clean_bullet(t)],
                "tables": tables,
                "images": [],
                "notes": "",
            })
        return {"title": title, "slides": slides or [{"title": title, "bullets": [], "tables": [], "images": [], "notes": ""}]}

    if ext in WORD_EXTS or ext in TEXT_EXTS:
        return _model_to_deck(_read_doc_model(src_path, ext))

    raise ValueError(f"Sunum olarak okunamayan format: {ext}")


def _deck_to_model(deck: dict) -> dict:
    blocks = []
    for idx, sl in enumerate(deck.get("slides", []), 1):
        if idx > 1:
            blocks.append({"type": "pagebreak"})
        blocks.append({"type": "heading", "level": 1, "text": f"Slayt {idx}: {sl.get('title', '')}"})
        for b in sl.get("bullets", []):
            blocks.append({"type": "para", "runs": [{"text": f"• {b}", "bold": False, "italic": False, "mono": False}]})
        for rows in sl.get("tables", []):
            if rows:
                blocks.append({"type": "table", "rows": rows})
        for img_b in sl.get("images", []):
            blocks.append({"type": "image", "data": img_b, "ext": "png"})
        if sl.get("notes"):
            blocks.append({"type": "para", "runs": [{"text": f"Notlar: {sl['notes']}", "bold": False, "italic": True, "mono": False}]})
    return {"title": deck.get("title", "Sunum"), "blocks": blocks}


def _expand_deck_slides(slides: list[dict], max_table_rows: int = 15) -> list[dict]:
    expanded: list[dict] = []
    for sl in slides:
        base_title = str(sl.get("title", ""))
        bullets = list(sl.get("bullets") or [])
        notes = str(sl.get("notes") or "")
        table_chunks = [
            rows[i:i + max_table_rows]
            for rows in (sl.get("tables") or [])
            if rows
            for i in range(0, len(rows), max_table_rows)
        ]
        images = list(sl.get("images") or [])
        items = [("table", tc) for tc in table_chunks] + [("image", im) for im in images]
        if not items:
            expanded.append({"title": base_title, "bullets": bullets, "tables": [], "images": [], "notes": notes})
            continue

        first_kind, first_val = items[0]
        can_share_first = (not bullets) or (
            len(bullets) <= 5 and (first_kind == "image" or len(first_val) <= 8)
        )
        if can_share_first:
            expanded.append({
                "title": base_title,
                "bullets": bullets,
                "tables": [first_val] if first_kind == "table" else [],
                "images": [first_val] if first_kind == "image" else [],
                "notes": notes,
            })
            rest = items[1:]
        else:
            expanded.append({"title": base_title, "bullets": bullets, "tables": [], "images": [], "notes": notes})
            rest = items

        cont_title = f"{base_title} (devam)" if base_title else "Devam"
        for kind, val in rest:
            expanded.append({
                "title": cont_title,
                "bullets": [],
                "tables": [val] if kind == "table" else [],
                "images": [val] if kind == "image" else [],
                "notes": "",
            })
    return expanded


def _write_pptx_from_deck(deck: dict, output_path: str):
    if PptxPresentation is None:
        raise RuntimeError("python-pptx yüklü değil.")
    _ensure_parent(output_path)
    prs = PptxPresentation()
    prs.slide_width = PptxInches(13.333)
    prs.slide_height = PptxInches(7.5)
    blank = prs.slide_layouts[6]

    for sl in _expand_deck_slides(deck.get("slides", [])):
        slide = prs.slides.add_slide(blank)
        # Title bar
        tb_title = slide.shapes.add_textbox(PptxInches(0.6), PptxInches(0.45), PptxInches(12.1), PptxInches(0.9))
        tf_t = tb_title.text_frame
        tf_t.word_wrap = True
        p0 = tf_t.paragraphs[0]
        p0.text = str(sl.get("title", ""))
        if p0.runs:
            p0.runs[0].font.size = PptxPt(28)
            p0.runs[0].font.bold = True
            p0.runs[0].font.color.rgb = PptxRGB(0x1E, 0x1B, 0x4B)

        top_in = 1.45
        bullets = sl.get("bullets") or []
        if bullets:
            tb_body = slide.shapes.add_textbox(PptxInches(0.7), PptxInches(top_in), PptxInches(11.9), PptxInches(3.6))
            tf_b = tb_body.text_frame
            tf_b.word_wrap = True
            for i, b in enumerate(bullets):
                p = tf_b.paragraphs[0] if i == 0 else tf_b.add_paragraph()
                p.text = f"• {b}"
                p.space_after = PptxPt(8)
                if p.runs:
                    p.runs[0].font.size = PptxPt(18)
            top_in += min(3.4, 0.48 * len(bullets) + 0.3)

        for rows in sl.get("tables", []):
            if rows:
                nrows = len(rows)
                ncols = max((len(r) for r in rows), default=0)
                if ncols <= 0:
                    continue
                t_height = min(max(1.2, 7.0 - top_in), max(1.0, 0.36 * nrows))
                t_shape = slide.shapes.add_table(nrows, ncols, PptxInches(0.7), PptxInches(top_in), PptxInches(11.9), PptxInches(t_height))
                tb = t_shape.table
                for r_idx in range(nrows):
                    for c_idx in range(ncols):
                        val = str(rows[r_idx][c_idx]) if c_idx < len(rows[r_idx]) and rows[r_idx][c_idx] is not None else ""
                        tb.cell(r_idx, c_idx).text = val

        for img_b in sl.get("images", []):
            try:
                slide.shapes.add_picture(io.BytesIO(img_b), PptxInches(2.5), PptxInches(min(4.2, top_in)), height=PptxInches(3.0))
            except Exception:
                pass

        if sl.get("notes"):
            try:
                slide.notes_slide.notes_text_frame.text = str(sl["notes"])
            except Exception:
                pass

    prs.save(output_path)


def _write_pptx_from_pdf(pdf_path: str, output_path: str):
    if fitz is None or PptxPresentation is None:
        raise RuntimeError("PyMuPDF ve python-pptx gerekli.")
    _ensure_parent(output_path)
    doc = fitz.open(pdf_path)
    prs = PptxPresentation()
    try:
        if len(doc) > 0:
            r0 = doc[0].rect
            # Preserve aspect ratio within reasonable PowerPoint slide bounds
            scale = 13.333 / max(r0.width, r0.height) if r0.width >= r0.height else 7.5 / max(r0.width, r0.height)
            prs.slide_width = PptxInches(max(4.0, r0.width * scale))
            prs.slide_height = PptxInches(max(4.0, r0.height * scale))
        blank = prs.slide_layouts[6]
        for page in doc:
            slide = prs.slides.add_slide(blank)
            pix = page.get_pixmap(dpi=180, alpha=False)
            slide.shapes.add_picture(io.BytesIO(pix.tobytes("png")), 0, 0, width=prs.slide_width, height=prs.slide_height)
            txt = page.get_text("text").replace("\xa0", " ").strip()
            if txt:
                try:
                    slide.notes_slide.notes_text_frame.text = txt
                except Exception:
                    pass
    finally:
        doc.close()
    prs.save(output_path)


def _write_pptx_from_images(image_paths: list[str], output_path: str):
    if PptxPresentation is None or Image is None:
        raise RuntimeError("python-pptx ve Pillow gerekli.")
    _ensure_parent(output_path)
    prs = PptxPresentation()
    prs.slide_width = PptxInches(13.333)
    prs.slide_height = PptxInches(7.5)
    blank = prs.slide_layouts[6]
    sw, sh = 13.333, 7.5
    for ip in image_paths:
        slide = prs.slides.add_slide(blank)
        with Image.open(ip) as im:
            if ImageOps is not None:
                im = ImageOps.exif_transpose(im)
            iw, ih = im.size
            buf = io.BytesIO()
            im.convert("RGB").save(buf, format="PNG")
            buf.seek(0)
        ratio = min(sw / iw, sh / ih)
        fw, fh = iw * ratio, ih * ratio
        left, top = (sw - fw) / 2.0, (sh - fh) / 2.0
        slide.shapes.add_picture(buf, PptxInches(left), PptxInches(top), width=PptxInches(fw), height=PptxInches(fh))
    prs.save(output_path)


def _write_odp_from_deck(deck: dict, output_path: str):
    if odf is None:
        raise RuntimeError("odfpy yüklü değil.")
    _ensure_parent(output_path)
    doc = OpenDocumentPresentation()
    pagelayout = odf_style.PageLayout(name="MyLayout")
    doc.automaticstyles.addElement(pagelayout)
    pagelayout.addElement(odf_style.PageLayoutProperties(pagewidth="29.7cm", pageheight="16.7cm", printorientation="landscape"))
    master = odf_style.MasterPage(name="MyMaster", pagelayoutname=pagelayout)
    doc.masterstyles.addElement(master)

    for idx, sl in enumerate(_expand_deck_slides(deck.get("slides", [])), 1):
        page = odf_draw.Page(name=f"Slayt{idx}", masterpagename=master)
        fr_t = odf_draw.Frame(width="26cm", height="2.4cm", x="1.8cm", y="1.0cm")
        tb_t = odf_draw.TextBox()
        tb_t.addElement(odf_text.P(text=str(sl.get("title", ""))))
        fr_t.addElement(tb_t)
        page.addElement(fr_t)

        bullets = sl.get("bullets") or []
        tables = sl.get("tables") or []
        images = sl.get("images") or []
        if bullets:
            b_h = "4.0cm" if (tables or images) else "11cm"
            fr_b = odf_draw.Frame(width="26cm", height=b_h, x="1.8cm", y="3.8cm")
            tb_b = odf_draw.TextBox()
            for b in bullets:
                tb_b.addElement(odf_text.P(text=f"• {b}"))
            fr_b.addElement(tb_b)
            page.addElement(fr_b)

        for t_idx, rows in enumerate(tables, 1):
            if not rows:
                continue
            ncols = max((len(r) for r in rows), default=0)
            if ncols <= 0:
                continue
            t_y = 8.0 if bullets else 3.8
            t_h = min(16.0 - t_y, max(2.2, 0.72 * len(rows)))
            fr_tb = odf_draw.Frame(width="26cm", height=f"{t_h:.2f}cm", x="1.8cm", y=f"{t_y:.2f}cm")
            tb_el = odf_table.Table(name=f"Tablo_{idx}_{t_idx}")
            for _ in range(ncols):
                tb_el.addElement(odf_table.TableColumn())
            for r in rows:
                tr = odf_table.TableRow()
                for c_idx in range(ncols):
                    val = str(r[c_idx]) if c_idx < len(r) and r[c_idx] is not None else ""
                    tc = odf_table.TableCell()
                    tc.addElement(odf_text.P(text=val))
                    tr.addElement(tc)
                tb_el.addElement(tr)
            fr_tb.addElement(tb_el)
            page.addElement(fr_tb)

        for img_b in images:
            try:
                png_bytes, iw, ih = _normalize_image_png(img_b)
                href = doc.addPictureFromString(png_bytes, "image/png")
                max_w_cm = 24.0
                max_h_cm = 7.5 if bullets else 12.0
                ratio = min(max_w_cm / float(iw), max_h_cm / float(ih))
                w_cm = max(1.0, iw * ratio)
                h_cm = max(1.0, ih * ratio)
                x_cm = (29.7 - w_cm) / 2.0
                y_cm = 8.0 if bullets else (16.7 - h_cm) / 2.0
                fr_i = odf_draw.Frame(width=f"{w_cm:.2f}cm", height=f"{h_cm:.2f}cm", x=f"{x_cm:.2f}cm", y=f"{y_cm:.2f}cm")
                fr_i.addElement(odf_draw.Image(href=href))
                page.addElement(fr_i)
            except Exception:
                pass
        doc.presentation.addElement(page)
    doc.save(output_path)


def _deck_to_pdf(deck: dict, output_path: str):
    parts = []
    for idx, sl in enumerate(deck.get("slides", []), 1):
        b_html = "".join(f"<p>• {html.escape(b)}</p>" for b in sl.get("bullets", []))
        t_html = ""
        for rows in sl.get("tables", []):
            if rows:
                t_html += "<table>" + "".join(
                    "<tr>" + "".join(f"<{'th' if ri == 0 else 'td'}>{html.escape(str(c if c is not None else ''))}</{'th' if ri == 0 else 'td'}>" for c in r) + "</tr>"
                    for ri, r in enumerate(rows)
                ) + "</table>"
        i_html = ""
        for img_b in sl.get("images", []):
            try:
                png_bytes, _, _ = _normalize_image_png(img_b)
                b64 = base64.b64encode(png_bytes).decode("ascii")
                i_html += f'<p><img src="data:image/png;base64,{b64}" style="max-width:100%;max-height:420px;" alt="image"/></p>'
            except Exception:
                pass
        n_html = f'<div class="slide-notes">{html.escape(sl["notes"])}</div>' if sl.get("notes") else ""
        parts.append(f'<div class="slide-card"><h1>{html.escape(str(sl.get("title", f"Slayt {idx}")))}</h1>{b_html}{t_html}{i_html}{n_html}</div>')
    _render_html_to_pdf(_wrap_html(deck.get("title", "Sunum"), "\n".join(parts), landscape=True), output_path, landscape=True)


# ---------------------------------------------------------------------------
# Unified Converter Entrypoint
# ---------------------------------------------------------------------------
def convert_to_temp_pdf(src_path: str, tmp_pdf: str) -> bool:
    ext = Path(src_path).suffix.lower().strip(".")
    res = convert_office(src_path, tmp_pdf, ext, "pdf")
    return bool(res.get("ok")) and os.path.exists(tmp_pdf)


def _save_doc_via_word_or_rtf(model: dict, output_path: str) -> dict:
    if _find_office_exe("WINWORD.EXE") and _win32_client is not None:
        with tempfile.TemporaryDirectory() as tmpdir:
            tmp_rtf = str(Path(tmpdir) / "tmp.rtf")
            _write_rtf_from_model(model, tmp_rtf)
            cres = _run_com_subprocess({"app": "word", "inputPath": tmp_rtf, "outputPath": output_path, "targetFormat": "doc"})
            if cres.get("ok") and os.path.exists(output_path):
                return {"ok": True, "outputPath": output_path, "outputSize": os.path.getsize(output_path), "engine": cres.get("engine")}
    _write_rtf_from_model(model, output_path)
    return {"ok": True, "outputPath": output_path, "outputSize": os.path.getsize(output_path), "engine": "RTF uyumlu DOC"}


def _save_ppt_from_pptx_builder(build_pptx_fn, output_path: str) -> dict:
    if _find_office_exe("POWERPNT.EXE") and _win32_client is not None:
        with tempfile.TemporaryDirectory() as tmpdir:
            tmp_pptx = str(Path(tmpdir) / "tmp.pptx")
            build_pptx_fn(tmp_pptx)
            cres = _run_com_subprocess({"app": "powerpoint", "inputPath": tmp_pptx, "outputPath": output_path, "targetFormat": "ppt"})
            if cres.get("ok") and os.path.exists(output_path):
                return {"ok": True, "outputPath": output_path, "outputSize": os.path.getsize(output_path), "engine": cres.get("engine")}
    raise RuntimeError("PPT (97-2003) çıktısı için Microsoft PowerPoint gereklidir; PPTX seçebilirsiniz.")


_SHEET_TARGETS = ("xlsx", "xls", "ods", "csv", "tsv", "json", "xml")


def _ok(output_path: str, engine: str | None = None) -> dict:
    res = {"ok": True, "outputPath": output_path, "outputSize": os.path.getsize(output_path)}
    if engine:
        res["engine"] = engine
    return res


def _export_sheets(sheets: list[dict], d: str, output_path: str) -> dict | None:
    if d == "xlsx":
        _write_xlsx(sheets, output_path)
    elif d == "xls":
        _write_xls(sheets, output_path)
    elif d == "ods":
        _write_ods(sheets, output_path)
    elif d == "csv":
        return _write_csv_or_tsv(sheets, output_path, ",", "csv")
    elif d == "tsv":
        return _write_csv_or_tsv(sheets, output_path, "\t", "tsv")
    elif d == "json":
        Path(output_path).write_text(_sheets_to_json(sheets), encoding="utf-8")
    elif d == "xml":
        _sheets_to_xml(sheets, output_path)
    else:
        return None
    return _ok(output_path, f"{len(sheets)} sayfa")


def _export_doc_model(model: dict, d: str, output_path: str, landscape: bool = False) -> dict | None:
    if d == "docx":
        _write_docx_from_model(model, output_path)
    elif d == "rtf":
        _write_rtf_from_model(model, output_path)
    elif d == "odt":
        _write_odt_from_model(model, output_path)
    elif d == "doc":
        return _save_doc_via_word_or_rtf(model, output_path)
    elif d == "pdf":
        _render_html_to_pdf(_wrap_html(model["title"], _model_to_html_body(model), landscape=landscape), output_path, landscape=landscape)
    elif d == "html":
        Path(output_path).write_text(_wrap_html(model["title"], _model_to_html_body(model), landscape=landscape), encoding="utf-8")
    elif d == "md":
        Path(output_path).write_text(_model_to_md(model), encoding="utf-8")
    elif d == "txt":
        Path(output_path).write_text(_model_to_txt(model), encoding="utf-8")
    elif d == "tex":
        Path(output_path).write_text(_model_to_tex(model), encoding="utf-8")
    elif d in _SHEET_TARGETS:
        return _export_sheets(_model_to_sheets(model), d, output_path)
    elif d == "pptx":
        _write_pptx_from_deck(_model_to_deck(model), output_path)
    elif d == "ppt":
        return _save_ppt_from_pptx_builder(lambda p: _write_pptx_from_deck(_model_to_deck(model), p), output_path)
    elif d == "odp":
        _write_odp_from_deck(_model_to_deck(model), output_path)
    else:
        return None
    return _ok(output_path)


def convert_office(src_path: str, output_path: str, src_ext: str, dst_fmt: str, req: dict | None = None) -> dict:
    req = req or {}
    s = (src_ext or Path(src_path).suffix).lower().strip(".")
    d = (dst_fmt or Path(output_path).suffix).lower().strip(".")
    if d == "jpeg":
        d = "jpg"
    dpi = max(72, min(400, int(req.get("dpi") or 180)))
    _ensure_parent(output_path)

    # 1. Multi-image -> PPTX shortcut
    if req.get("operation") == "images_to_pptx":
        inputs = req.get("inputs") or [src_path]
        _write_pptx_from_images(inputs, output_path)
        return _ok(output_path, f"{len(inputs)} slayt")

    # 2. PDF -> PowerPoint / Excel / Data / RTF / ODT / DOC
    if s == "pdf":
        if d == "pptx":
            _write_pptx_from_pdf(src_path, output_path)
            return _ok(output_path)
        if d == "ppt":
            return _save_ppt_from_pptx_builder(lambda p: _write_pptx_from_pdf(src_path, p), output_path)
        if d in _SHEET_TARGETS:
            return _export_sheets(_pdf_to_sheets(src_path), d, output_path)
        if d in ("odp", "rtf", "odt", "doc"):
            return _export_doc_model(_read_doc_model(src_path, "pdf"), d, output_path)

    # 3. Single Image -> PPTX / PPT / ODP / PDF / PNG / JPG / DOCX / DOC / RTF / ODT / HTML / MD
    if s in IMAGE_EXTS:
        if d == "pptx":
            _write_pptx_from_images([src_path], output_path)
            return _ok(output_path)
        if d == "ppt":
            return _save_ppt_from_pptx_builder(lambda p: _write_pptx_from_images([src_path], p), output_path)
        if d == "odp":
            img_b = Path(src_path).read_bytes()
            _write_odp_from_deck({"title": Path(src_path).stem, "slides": [{"title": Path(src_path).stem, "bullets": [], "tables": [], "images": [img_b], "notes": ""}]}, output_path)
            return _ok(output_path)
        if d == "pdf":
            if Image is None:
                raise RuntimeError("Pillow yüklü değil.")
            with Image.open(src_path) as im:
                if ImageOps is not None:
                    im = ImageOps.exif_transpose(im)
                if im.mode in ("RGBA", "LA", "P"):
                    rgba = im.convert("RGBA")
                    bg = Image.new("RGB", rgba.size, (255, 255, 255))
                    bg.paste(rgba, mask=rgba.split()[-1])
                    rgb = bg
                else:
                    rgb = im.convert("RGB")
                rgb.save(output_path, format="PDF", resolution=150.0)
            return _ok(output_path)
        if d in ("png", "jpg"):
            if Image is None:
                raise RuntimeError("Pillow yüklü değil.")
            with Image.open(src_path) as im:
                if ImageOps is not None:
                    im = ImageOps.exif_transpose(im)
                if d == "png":
                    out_im = im.convert("RGBA") if (im.mode in ("RGBA", "LA") or (im.mode == "P" and "transparency" in im.info)) else im.convert("RGB")
                    out_im.save(output_path, format="PNG")
                else:
                    if im.mode in ("RGBA", "LA", "P"):
                        rgba = im.convert("RGBA")
                        bg = Image.new("RGB", rgba.size, (255, 255, 255))
                        bg.paste(rgba, mask=rgba.split()[-1])
                        rgb = bg
                    else:
                        rgb = im.convert("RGB")
                    rgb.save(output_path, format="JPEG", quality=90)
            return _ok(output_path)
        if d in ("docx", "doc", "rtf", "odt", "html", "md"):
            img_b = Path(src_path).read_bytes()
            model = {"title": Path(src_path).stem, "blocks": [{"type": "image", "data": img_b, "ext": s}]}
            return _export_doc_model(model, d, output_path)

    # 4. Word / Rich Document Family
    if s in WORD_EXTS:
        # Use native Word COM for high-fidelity PDF and binary legacy .doc conversions
        # Pure Python readers/writers are faster & cleanly preserve Turkish Unicode for DOCX/RTF/ODT!
        if s not in ("eml", "msg") and ((d == "pdf" and s != "pdf") or (d == "doc" and s != "doc") or (s == "doc" and d in ("docx", "rtf", "odt"))):
            if _find_office_exe("WINWORD.EXE") and _win32_client is not None:
                cres = _run_com_subprocess({"app": "word", "inputPath": src_path, "outputPath": output_path, "targetFormat": d})
                if cres.get("ok"):
                    return _ok(output_path, cres.get("engine"))

        if d in ("png", "jpg"):
            with tempfile.TemporaryDirectory() as tmpdir:
                tmp_pdf = str(Path(tmpdir) / "doc.pdf")
                if not convert_to_temp_pdf(src_path, tmp_pdf):
                    raise RuntimeError("Belge görsele dönüştürülemedi.")
                return _render_pdf_to_images(tmp_pdf, output_path, d, dpi, "sayfa")

        model = _read_doc_model(src_path, s)
        res = _export_doc_model(model, d, output_path)
        return res or {"ok": False, "error": f"Desteklenmeyen dönüşüm: {s} -> {d}"}

    # 5. Excel / Spreadsheet / Access Database / Data Family
    if s in SHEET_EXTS or s in DATA_EXTS:
        if s in SHEET_EXTS and s not in ("accdb", "mdb") and d in ("pdf",) and _find_office_exe("EXCEL.EXE") and _win32_client is not None:
            cres = _run_com_subprocess({"app": "excel", "inputPath": src_path, "outputPath": output_path, "targetFormat": "pdf"})
            if cres.get("ok"):
                return _ok(output_path, cres.get("engine"))

        if d in ("png", "jpg"):
            with tempfile.TemporaryDirectory() as tmpdir:
                tmp_pdf = str(Path(tmpdir) / "sheet.pdf")
                if not convert_to_temp_pdf(src_path, tmp_pdf):
                    raise RuntimeError("Tablo görsele dönüştürülemedi.")
                return _render_pdf_to_images(tmp_pdf, output_path, d, dpi, "sayfa")

        sheets = _read_workbook(src_path, s)
        res = _export_sheets(sheets, d, output_path)
        if res is None:
            res = _export_doc_model(_sheets_to_model(Path(src_path).stem, sheets), d, output_path, landscape=True)
        return res or {"ok": False, "error": f"Desteklenmeyen tablo dönüşümü: {s} -> {d}"}

    # 6. PowerPoint / Presentation Family
    if s in SLIDE_EXTS:
        if ((d in ("pdf", "ppt") and s != d) or (s in ("ppt", "pps") and d in ("pptx", "odp", "png", "jpg"))):
            if _find_office_exe("POWERPNT.EXE") and _win32_client is not None:
                cres = _run_com_subprocess({"app": "powerpoint", "inputPath": src_path, "outputPath": output_path, "targetFormat": d})
                if cres.get("ok"):
                    actual = cres.get("outputPath") or output_path
                    return _ok(actual, cres.get("engine"))

        if d in ("png", "jpg"):
            with tempfile.TemporaryDirectory() as tmpdir:
                tmp_pdf = str(Path(tmpdir) / "deck.pdf")
                _deck_to_pdf(_read_deck(src_path, s), tmp_pdf)
                return _render_pdf_to_images(tmp_pdf, output_path, d, dpi, "slayt")

        deck = _read_deck(src_path, s)
        if d == "pptx":
            _write_pptx_from_deck(deck, output_path)
            return _ok(output_path)
        if d == "odp":
            _write_odp_from_deck(deck, output_path)
            return _ok(output_path)
        if d == "pdf":
            _deck_to_pdf(deck, output_path)
            return _ok(output_path)
        if d == "ppt":
            return _save_ppt_from_pptx_builder(lambda p: _write_pptx_from_deck(deck, p), output_path)
        res = _export_doc_model(_deck_to_model(deck), d, output_path)
        return res or {"ok": False, "error": f"Desteklenmeyen sunum dönüşümü: {s} -> {d}"}

    # 7. Text / Markdown / HTML / TeX -> All targets
    if s in TEXT_EXTS:
        if d in ("png", "jpg"):
            with tempfile.TemporaryDirectory() as tmpdir:
                tmp_pdf = str(Path(tmpdir) / "text.pdf")
                if not convert_to_temp_pdf(src_path, tmp_pdf):
                    raise RuntimeError("Metin görsele dönüştürülemedi.")
                return _render_pdf_to_images(tmp_pdf, output_path, d, dpi, "sayfa")

        model = _read_doc_model(src_path, s)
        res = _export_doc_model(model, d, output_path)
        return res or {"ok": False, "error": f"Desteklenmeyen dönüşüm: {s} -> {d}"}

    return {"ok": False, "error": f"Desteklenmeyen Office dönüşümü: {s} -> {d}"}


def main():
    parser = argparse.ArgumentParser()
    parser.add_argument("--com-task", nargs=2, metavar=("REQ", "RES"))
    args = parser.parse_args()
    if args.com_task:
        req_p, res_p = args.com_task
        try:
            req = json.loads(Path(req_p).read_text(encoding="utf-8-sig"))
            res = _exec_com_task(req)
        except Exception as ex:
            res = {"ok": False, "error": str(ex), "trace": traceback.format_exc()}
        Path(res_p).write_text(json.dumps(res, ensure_ascii=False), encoding="utf-8")


if __name__ == "__main__":
    main()
