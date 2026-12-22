#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Medya & Belge Stüdyosu — Python Document, Image, PDF & LaTeX Engine.
Invoked exclusively via JSON files:
  python doc_engine.py --request <req.json> --response <res.json>
"""

import argparse
import base64
import csv
import html
import io
import json
import math
import os
import re
import shutil
import subprocess
import sys
import tempfile
import traceback
import xml.etree.ElementTree as ET
import zipfile
from pathlib import Path

# ---------------------------------------------------------------------------
# Safe optional imports
# ---------------------------------------------------------------------------
try:
    import pymupdf as fitz  # PyMuPDF
except Exception:
    try:
        import fitz  # PyMuPDF fallback
    except Exception:
        fitz = None

try:
    from PIL import Image, ImageOps, ImageDraw, ImageFont
except Exception:
    Image = None
    ImageOps = None
    ImageDraw = None
    ImageFont = None

try:
    import docx as python_docx_mod
    from docx import Document as DocxDocument
    from docx.shared import Pt as DocxPt, Inches as DocxInches, RGBColor as DocxRGBColor
    from docx.enum.text import WD_ALIGN_PARAGRAPH
except Exception:
    python_docx_mod = None
    DocxDocument = None

try:
    from pdf2docx import Converter as Pdf2DocxConverter
except Exception:
    Pdf2DocxConverter = None

try:
    import matplotlib
    matplotlib.use("Agg")
    import matplotlib.pyplot as plt
    matplotlib.rcParams["mathtext.fontset"] = "cm"
    matplotlib.rcParams["text.parse_math"] = True
except Exception:
    matplotlib = None
    plt = None

try:
    import pypdf
except Exception:
    pypdf = None

try:
    import office_engine
except Exception:
    try:
        from engine import office_engine
    except Exception:
        office_engine = None


# ---------------------------------------------------------------------------
# Windows Unicode Font Helpers
# ---------------------------------------------------------------------------
WINDOWS_FONTS = Path(os.environ.get("WINDIR", r"C:\Windows")) / "Fonts"

FONT_MAP = {
    ("serif", False, False): ["times.ttf", "georgia.ttf", "DejaVuSerif.ttf"],
    ("serif", True, False): ["timesbd.ttf", "georgiab.ttf", "DejaVuSerif-Bold.ttf"],
    ("serif", False, True): ["timesi.ttf", "georgiai.ttf", "DejaVuSerif-Italic.ttf"],
    ("serif", True, True): ["timesbi.ttf", "georgiaz.ttf", "DejaVuSerif-BoldItalic.ttf"],
    ("sans", False, False): ["arial.ttf", "calibri.ttf", "DejaVuSans.ttf"],
    ("sans", True, False): ["arialbd.ttf", "calibrib.ttf", "DejaVuSans-Bold.ttf"],
    ("sans", False, True): ["ariali.ttf", "calibrii.ttf", "DejaVuSans-Oblique.ttf"],
    ("sans", True, True): ["arialbi.ttf", "calibriz.ttf", "DejaVuSans-BoldOblique.ttf"],
    ("mono", False, False): ["consola.ttf", "cour.ttf", "DejaVuSansMono.ttf"],
    ("mono", True, False): ["consolab.ttf", "courbd.ttf", "DejaVuSansMono-Bold.ttf"],
    ("mono", False, True): ["consolai.ttf", "couri.ttf", "DejaVuSansMono-Oblique.ttf"],
    ("mono", True, True): ["consolaz.ttf", "courbi.ttf", "DejaVuSansMono-BoldOblique.ttf"],
}


def find_font_file(family: str = "serif", bold: bool = False, italic: bool = False) -> str | None:
    fam = (family or "serif").lower()
    if fam not in ("serif", "sans", "mono"):
        fam = "serif"
    candidates = FONT_MAP.get((fam, bool(bold), bool(italic)), FONT_MAP[("serif", False, False)])
    mpl_font_dir = None
    if matplotlib is not None:
        try:
            mpl_font_dir = Path(matplotlib.get_data_path()) / "fonts" / "ttf"
        except Exception:
            mpl_font_dir = None
    for name in candidates:
        p = WINDOWS_FONTS / name
        if p.exists():
            return str(p)
        if mpl_font_dir and (mpl_font_dir / name).exists():
            return str(mpl_font_dir / name)
    for fallback in ("times.ttf", "arial.ttf", "consola.ttf"):
        p = WINDOWS_FONTS / fallback
        if p.exists():
            return str(p)
    return None


def hex_to_rgb01(h: str, default=(0.0, 0.0, 0.0)):
    if not h or not isinstance(h, str):
        return default
    s = h.strip().lstrip("#")
    if len(s) == 3:
        s = "".join(c * 2 for c in s)
    if len(s) != 6:
        return default
    try:
        return (int(s[0:2], 16) / 255.0, int(s[2:4], 16) / 255.0, int(s[4:6], 16) / 255.0)
    except Exception:
        return default


def int_color_to_hex(c: int) -> str:
    try:
        c = int(c) & 0xFFFFFF
        return f"#{c:06x}"
    except Exception:
        return "#000000"


def classify_font(font_name: str, flags: int = 0):
    fn = (font_name or "").lower()
    bold = bool(flags & 16) or any(k in fn for k in ("bold", "bx", "medi", "demi", "black", "heavy", "-bd", "cmb"))
    italic = bool(flags & 2) or any(k in fn for k in ("italic", "obli", "sl", "cmti", "cmmi", "-it"))
    if any(k in fn for k in ("mono", "cour", "consol", "cmtt", "tt", "fixed", "inconsolata", "sourcecode", "menlo")):
        family = "mono"
    elif any(k in fn for k in ("arial", "helv", "calibri", "segoe", "roboto", "inter", "cmss", "sans", "verdana", "tahoma", "open sans")):
        family = "sans"
    else:
        family = "serif"
    return family, bold, italic


def ensure_parent(path_str: str):
    Path(path_str).parent.mkdir(parents=True, exist_ok=True)


# ---------------------------------------------------------------------------
# External Tool Discovery (Tessdata / TeX)
# ---------------------------------------------------------------------------
def _find_tessdata() -> str | None:
    candidates = []
    env_td = os.environ.get("TESSDATA_PREFIX")
    if env_td:
        candidates.append(Path(env_td))
    project_root = Path(__file__).resolve().parent.parent
    candidates.append(project_root / "tessdata")
    candidates.append(project_root.parent / "tessdata")
    prog_files = os.environ.get("ProgramFiles", r"C:\Program Files")
    candidates.append(Path(prog_files) / "Tesseract-OCR" / "tessdata")
    local_app = os.environ.get("LOCALAPPDATA")
    if local_app:
        candidates.append(Path(local_app) / "Programs" / "Tesseract-OCR" / "tessdata")

    for d in candidates:
        try:
            if d.is_dir() and any(d.glob("*.traineddata")):
                return str(d)
        except Exception:
            pass
    return None


def _find_tex() -> tuple[str | None, str | None]:
    project_root = Path(__file__).resolve().parent.parent
    extra_dirs = []
    local_app = os.environ.get("LOCALAPPDATA")
    if local_app:
        extra_dirs.append(Path(local_app) / "Programs" / "MiKTeX" / "miktex" / "bin" / "x64")
    prog_files = os.environ.get("ProgramFiles", r"C:\Program Files")
    extra_dirs.append(Path(prog_files) / "MiKTeX" / "miktex" / "bin" / "x64")

    texlive_root = Path(r"C:\texlive")
    if texlive_root.is_dir():
        try:
            years = sorted([p for p in texlive_root.iterdir() if p.is_dir()], key=lambda p: p.name, reverse=True)
            for y in years:
                for sub in ("windows", "win64", "win32"):
                    p = y / "bin" / sub
                    if p.is_dir():
                        extra_dirs.append(p)
        except Exception:
            pass

    extra_dirs.append(project_root / "tools")

    for kind in ("xelatex", "pdflatex", "lualatex", "tectonic"):
        found = shutil.which(kind)
        if found:
            return kind, found
        exe_name = f"{kind}.exe" if os.name == "nt" else kind
        for d in extra_dirs:
            try:
                cand = d / exe_name
                if cand.is_file():
                    return kind, str(cand)
            except Exception:
                pass
    return None, None


# ---------------------------------------------------------------------------
# Action: health
# ---------------------------------------------------------------------------
def action_health(_req: dict) -> dict:
    tex_kind, tex_path = _find_tex()
    td = _find_tessdata()
    ocr_langs = []
    if td:
        try:
            ocr_langs = sorted(p.stem for p in Path(td).glob("*.traineddata"))
        except Exception:
            ocr_langs = []
    return {
        "ok": True,
        "python": sys.version,
        "pymupdf": getattr(fitz, "__version__", None) if fitz else None,
        "pillow": getattr(Image, "__version__", None) if Image else None,
        "docx": getattr(python_docx_mod, "__version__", None) if python_docx_mod else None,
        "pdf2docx": Pdf2DocxConverter is not None,
        "matplotlib": getattr(matplotlib, "__version__", None) if matplotlib else None,
        "pypdf": getattr(pypdf, "__version__", None) if pypdf else None,
        "fonts": {
            "serif": find_font_file("serif", False, False),
            "sans": find_font_file("sans", False, False),
            "mono": find_font_file("mono", False, False),
        },
        "texKind": tex_kind,
        "texCompiler": tex_path,
        "tessdata": td,
        "ocrLanguages": ocr_langs,
        "officeApps": office_engine.detect_office_apps() if office_engine else [],
        "officeLibs": office_engine.get_office_libs_status() if office_engine else {},
    }


# ---------------------------------------------------------------------------
# Action: image_process
# ---------------------------------------------------------------------------
_CROP_RATIOS = {
    "1:1": (1, 1),
    "4:3": (4, 3),
    "3:2": (3, 2),
    "16:9": (16, 9),
    "9:16": (9, 16),
    "4:5": (4, 5),
}


def _apply_resize_and_rotate(img, req: dict):
    if ImageOps is not None:
        img = ImageOps.exif_transpose(img)
    rotate = int(req.get("rotate") or 0) % 360
    if rotate == 90:
        img = img.transpose(Image.Transpose.ROTATE_270)
    elif rotate == 180:
        img = img.transpose(Image.Transpose.ROTATE_180)
    elif rotate == 270:
        img = img.transpose(Image.Transpose.ROTATE_90)

    # Center crop by aspect ratio (after rotation, before scaling)
    crop_aspect = (req.get("cropAspect") or "original").strip().lower()
    if crop_aspect in _CROP_RATIOS:
        a, b = _CROP_RATIOS[crop_aspect]
        cw, ch = img.size
        target_ratio = a / float(b)
        cur_ratio = cw / float(ch) if ch > 0 else target_ratio
        if cur_ratio > target_ratio:
            new_cw = max(1, int(round(ch * target_ratio)))
            left = (cw - new_cw) // 2
            img = img.crop((left, 0, left + new_cw, ch))
        elif cur_ratio < target_ratio:
            new_ch = max(1, int(round(cw / target_ratio)))
            top = (ch - new_ch) // 2
            img = img.crop((0, top, cw, top + new_ch))

    w, h = img.size
    scale_percent = req.get("scalePercent")
    max_w = req.get("maxWidth")
    max_h = req.get("maxHeight")

    new_w, new_h = w, h
    if scale_percent is not None:
        sp = max(5.0, min(200.0, float(scale_percent))) / 100.0
        if abs(sp - 1.0) > 1e-3:
            new_w = max(1, int(round(w * sp)))
            new_h = max(1, int(round(h * sp)))

    if max_w and int(max_w) > 0 and new_w > int(max_w):
        ratio = int(max_w) / float(new_w)
        new_w = int(max_w)
        new_h = max(1, int(round(new_h * ratio)))

    if max_h and int(max_h) > 0 and new_h > int(max_h):
        ratio = int(max_h) / float(new_h)
        new_h = int(max_h)
        new_w = max(1, int(round(new_w * ratio)))

    if (new_w, new_h) != (w, h):
        img = img.resize((new_w, new_h), Image.Resampling.LANCZOS)
    return img


def _watermark_xy(img_w: int, img_h: int, wm_w: int, wm_h: int, pos: str, margin: int):
    p = (pos or "br").lower()
    if p == "bl":
        return margin, max(0, img_h - wm_h - margin)
    if p == "tr":
        return max(0, img_w - wm_w - margin), margin
    if p == "tl":
        return margin, margin
    if p == "center":
        return max(0, (img_w - wm_w) // 2), max(0, (img_h - wm_h) // 2)
    return max(0, img_w - wm_w - margin), max(0, img_h - wm_h - margin)


def _apply_watermark(img, req: dict):
    wm_text = (req.get("watermarkText") or "").strip()
    wm_img_path = (req.get("watermarkImagePath") or "").strip()
    if not wm_text and not (wm_img_path and os.path.isfile(wm_img_path)):
        return img

    had_alpha = img.mode in ("RGBA", "LA") or (img.mode == "P" and "transparency" in img.info)
    base = img.convert("RGBA")
    w, h = base.size
    margin = max(8, int(round(min(w, h) * 0.025)))
    pos = (req.get("watermarkPosition") or "br").lower()
    try:
        opacity = max(0.05, min(1.0, float(req.get("watermarkOpacity") if req.get("watermarkOpacity") is not None else 0.6)))
    except Exception:
        opacity = 0.6
    try:
        scale_pct = max(3.0, min(80.0, float(req.get("watermarkScale") if req.get("watermarkScale") is not None else 15.0)))
    except Exception:
        scale_pct = 15.0

    overlay = Image.new("RGBA", (w, h), (0, 0, 0, 0))

    if wm_img_path and os.path.isfile(wm_img_path):
        with Image.open(wm_img_path) as wm_raw:
            wm = wm_raw.convert("RGBA")
            target_w = max(16, int(round(w * scale_pct / 100.0)))
            ratio = target_w / float(wm.size[0]) if wm.size[0] > 0 else 1.0
            target_h = max(1, int(round(wm.size[1] * ratio)))
            wm = wm.resize((target_w, target_h), Image.Resampling.LANCZOS)
            r, g, b, a = wm.split()
            a = a.point(lambda px: int(round(px * opacity)))
            wm = Image.merge("RGBA", (r, g, b, a))
            ox, oy = _watermark_xy(w, h, target_w, target_h, pos, margin)
            overlay.paste(wm, (ox, oy), wm)
    elif wm_text and ImageDraw is not None and ImageFont is not None:
        font_size = max(12, int(round(min(w, h) * 0.045)))
        font_path = find_font_file("sans", True, False)
        font = ImageFont.truetype(font_path, font_size) if font_path else ImageFont.load_default()
        draw = ImageDraw.Draw(overlay)
        bbox = draw.textbbox((0, 0), wm_text, font=font)
        tw = bbox[2] - bbox[0]
        th = bbox[3] - bbox[1]
        ox, oy = _watermark_xy(w, h, tw, th, pos, margin)
        ox -= bbox[0]
        oy -= bbox[1]
        shadow_alpha = int(round(255 * opacity * 0.7))
        text_alpha = int(round(255 * opacity))
        draw.text((ox + 2, oy + 2), wm_text, font=font, fill=(0, 0, 0, shadow_alpha))
        draw.text((ox, oy), wm_text, font=font, fill=(255, 255, 255, text_alpha))

    out = Image.alpha_composite(base, overlay)
    return out if had_alpha else out.convert("RGB")


def _flatten_to_rgb(img, bg=(255, 255, 255)):
    if img.mode in ("RGBA", "LA") or (img.mode == "P" and "transparency" in img.info):
        rgba = img.convert("RGBA")
        canvas = Image.new("RGB", rgba.size, bg)
        canvas.paste(rgba, mask=rgba.split()[3])
        return canvas
    if img.mode != "RGB":
        return img.convert("RGB")
    return img


def _encode_to_target_kb(img, fmt: str, target_kb: int, exif_bytes=None):
    target_bytes = max(1024, int(target_kb) * 1024)
    pil_fmt = "JPEG" if fmt == "jpg" else "WEBP"
    work_img = _flatten_to_rgb(img) if fmt == "jpg" else img
    best_bytes = None
    best_q = 10

    def try_encode(im, q):
        buf = io.BytesIO()
        if pil_fmt == "JPEG":
            kw = {"format": "JPEG", "quality": q, "optimize": True, "progressive": True}
            if exif_bytes:
                kw["exif"] = exif_bytes
            im.save(buf, **kw)
        else:
            kw = {"format": "WEBP", "quality": q, "method": 6}
            if exif_bytes:
                kw["exif"] = exif_bytes
            im.save(buf, **kw)
        return buf.getvalue()

    cur_img = work_img
    for step in range(7):
        lo, hi = 10, 95
        found = None
        found_q = None
        for _ in range(7):
            mid = (lo + hi) // 2
            data = try_encode(cur_img, mid)
            if best_bytes is None or len(data) < len(best_bytes):
                best_bytes = data
                best_q = mid
            if len(data) <= target_bytes:
                found = data
                found_q = mid
                lo = mid + 1
            else:
                hi = mid - 1
        if found is not None:
            return found, f"Hedef {target_kb} KB → kalite {found_q}"
        # Even q=10 too large -> downscale 0.85x and retry
        if step < 6:
            nw = max(32, int(round(cur_img.size[0] * 0.85)))
            nh = max(32, int(round(cur_img.size[1] * 0.85)))
            if (nw, nh) == cur_img.size:
                break
            cur_img = cur_img.resize((nw, nh), Image.Resampling.LANCZOS)

    return best_bytes, "Hedef boyuta ulaşılamadı; en küçük sonuç kaydedildi"


def action_image_process(req: dict) -> dict:
    if Image is None:
        return {"ok": False, "error": "Pillow kütüphanesi yüklü değil."}

    inputs = req.get("inputs") or []
    if not inputs:
        return {"ok": False, "error": "Girdi dosyası verilmedi."}
    output_path = req["outputPath"]
    ensure_parent(output_path)

    fmt = (req.get("format") or "original").lower().strip(".")
    if fmt == "original":
        fmt = Path(inputs[0]).suffix.lower().strip(".") or "png"
    if fmt == "jpeg":
        fmt = "jpg"

    quality = max(1, min(100, int(req.get("quality") if req.get("quality") is not None else 82)))
    strip_meta = bool(req.get("stripMetadata", True))
    target_kb = req.get("targetSizeKb")
    target_kb_int = int(target_kb) if target_kb is not None and int(target_kb) > 0 else None
    engine_note = None

    if fmt == "jxl":
        return {"ok": True, "delegateFfmpeg": True, "format": "jxl"}

    # Multi-image or single-image -> PDF
    if fmt == "pdf":
        processed_imgs = []
        for inp in inputs:
            im = Image.open(inp)
            im = _apply_resize_and_rotate(im, req)
            im = _apply_watermark(im, req)
            processed_imgs.append(_flatten_to_rgb(im))
        if len(processed_imgs) == 1:
            processed_imgs[0].save(output_path, format="PDF", resolution=150.0, quality=quality)
        else:
            processed_imgs[0].save(
                output_path,
                format="PDF",
                save_all=True,
                append_images=processed_imgs[1:],
                resolution=150.0,
                quality=quality,
            )
        return {
            "ok": True,
            "outputPath": output_path,
            "outputSize": os.path.getsize(output_path),
            "width": processed_imgs[0].size[0],
            "height": processed_imgs[0].size[1],
        }

    # Multi-image or single-image -> PPTX (applies resize/rotate/crop/watermark!)
    if fmt == "pptx":
        if office_engine is None or office_engine.PptxPresentation is None:
            return {"ok": False, "error": "python-pptx yüklü değil."}
        prs = office_engine.PptxPresentation()
        sw, sh = 13.333, 7.5
        prs.slide_width = office_engine.PptxInches(sw)
        prs.slide_height = office_engine.PptxInches(sh)
        blank = prs.slide_layouts[6]
        first_w, first_h = 0, 0
        for idx, inp in enumerate(inputs):
            with Image.open(inp) as raw_im:
                im = _apply_resize_and_rotate(raw_im, req)
                im = _apply_watermark(im, req)
                iw, ih = im.size
                if idx == 0:
                    first_w, first_h = iw, ih
                buf = io.BytesIO()
                im.convert("RGB").save(buf, format="PNG")
                buf.seek(0)
            ratio = min(sw / float(iw), sh / float(ih)) if iw > 0 and ih > 0 else 1.0
            fw, fh = iw * ratio, ih * ratio
            left, top = (sw - fw) / 2.0, (sh - fh) / 2.0
            slide = prs.slides.add_slide(blank)
            slide.shapes.add_picture(
                buf,
                office_engine.PptxInches(left),
                office_engine.PptxInches(top),
                width=office_engine.PptxInches(fw),
                height=office_engine.PptxInches(fh),
            )
        prs.save(output_path)
        return {
            "ok": True,
            "outputPath": output_path,
            "outputSize": os.path.getsize(output_path),
            "width": first_w,
            "height": first_h,
            "engine": f"{len(inputs)} slayt",
        }

    src = inputs[0]
    with Image.open(src) as raw_img:
        exif_bytes = None
        if not strip_meta and "exif" in raw_img.info:
            exif_bytes = raw_img.info.get("exif")
        img = _apply_resize_and_rotate(raw_img, req)
        img = _apply_watermark(img, req)
        out_w, out_h = img.size

        if fmt == "favicon_pack":
            rgba = img.convert("RGBA")
            side = max(rgba.size[0], rgba.size[1])
            square = Image.new("RGBA", (side, side), (0, 0, 0, 0))
            square.paste(rgba, ((side - rgba.size[0]) // 2, (side - rgba.size[1]) // 2))
            with zipfile.ZipFile(output_path, "w", zipfile.ZIP_DEFLATED) as zf:
                ico_buf = io.BytesIO()
                square.save(ico_buf, format="ICO", sizes=[(16, 16), (32, 32), (48, 48)])
                zf.writestr("favicon.ico", ico_buf.getvalue())
                for fname, sz in (
                    ("favicon-16x16.png", 16),
                    ("favicon-32x32.png", 32),
                    ("apple-touch-icon.png", 180),
                    ("android-chrome-192x192.png", 192),
                    ("android-chrome-512x512.png", 512),
                ):
                    pbuf = io.BytesIO()
                    square.resize((sz, sz), Image.Resampling.LANCZOS).save(pbuf, format="PNG", optimize=True)
                    zf.writestr(fname, pbuf.getvalue())
                manifest = {
                    "name": "",
                    "short_name": "",
                    "icons": [
                        {"src": "/android-chrome-192x192.png", "sizes": "192x192", "type": "image/png"},
                        {"src": "/android-chrome-512x512.png", "sizes": "512x512", "type": "image/png"},
                    ],
                    "theme_color": "#ffffff",
                    "background_color": "#ffffff",
                    "display": "standalone",
                }
                zf.writestr("site.webmanifest", json.dumps(manifest, indent=2))
            engine_note = "Favicon paketi (ICO + PNG + manifest)"

        elif fmt == "jpg":
            if target_kb_int:
                data, engine_note = _encode_to_target_kb(img, "jpg", target_kb_int, exif_bytes)
                Path(output_path).write_bytes(data)
            else:
                rgb = _flatten_to_rgb(img)
                kwargs = {"format": "JPEG", "quality": quality, "optimize": True, "progressive": True}
                if exif_bytes:
                    kwargs["exif"] = exif_bytes
                rgb.save(output_path, **kwargs)

        elif fmt == "png":
            if target_kb_int:
                engine_note = "Hedef boyut yalnızca JPG/WEBP için uygulanır"
            if quality < 95:
                colors = max(16, min(256, int(round(quality * 2.56))))
                if img.mode in ("RGBA", "LA") or (img.mode == "P" and "transparency" in img.info):
                    rgba = img.convert("RGBA")
                    q_img = rgba.quantize(colors=colors, method=Image.Quantize.FASTOCTREE, dither=Image.Dither.FLOYDSTEINBERG)
                else:
                    rgb = img.convert("RGB")
                    q_img = rgb.quantize(colors=colors, method=Image.Quantize.MEDIANCUT, dither=Image.Dither.FLOYDSTEINBERG)
                q_img.save(output_path, format="PNG", optimize=True, compress_level=9)
                tmp_lossless = output_path + ".lossless.tmp"
                try:
                    img.save(tmp_lossless, format="PNG", optimize=True, compress_level=9)
                    if os.path.getsize(tmp_lossless) < os.path.getsize(output_path):
                        os.replace(tmp_lossless, output_path)
                    else:
                        os.remove(tmp_lossless)
                except Exception:
                    if os.path.exists(tmp_lossless):
                        os.remove(tmp_lossless)
            else:
                img.save(output_path, format="PNG", optimize=True, compress_level=9)

        elif fmt == "webp":
            if target_kb_int:
                data, engine_note = _encode_to_target_kb(img, "webp", target_kb_int, exif_bytes)
                Path(output_path).write_bytes(data)
            else:
                kwargs = {"format": "WEBP", "quality": quality, "method": 6}
                if exif_bytes:
                    kwargs["exif"] = exif_bytes
                img.save(output_path, **kwargs)

        elif fmt == "avif":
            if target_kb_int:
                engine_note = "Hedef boyut yalnızca JPG/WEBP için uygulanır"
            try:
                img.save(output_path, format="AVIF", quality=quality)
            except Exception:
                return {"ok": True, "delegateFfmpeg": True, "format": "avif"}

        elif fmt == "bmp":
            if target_kb_int:
                engine_note = "Hedef boyut yalnızca JPG/WEBP için uygulanır"
            _flatten_to_rgb(img).save(output_path, format="BMP")

        elif fmt in ("tif", "tiff"):
            if target_kb_int:
                engine_note = "Hedef boyut yalnızca JPG/WEBP için uygulanır"
            img.save(output_path, format="TIFF", compression="tiff_deflate")

        elif fmt == "gif":
            if target_kb_int:
                engine_note = "Hedef boyut yalnızca JPG/WEBP için uygulanır"
            if img.mode not in ("P", "RGBA", "RGB"):
                img = img.convert("RGB")
            colors = max(16, min(256, int(round(quality * 2.56))))
            q_img = img.convert("RGB").quantize(colors=colors, method=Image.Quantize.MEDIANCUT)
            q_img.save(output_path, format="GIF", optimize=True)

        elif fmt == "ico":
            if target_kb_int:
                engine_note = "Hedef boyut yalnızca JPG/WEBP için uygulanır"
            rgba = img.convert("RGBA")
            side = max(rgba.size[0], rgba.size[1])
            square = Image.new("RGBA", (side, side), (0, 0, 0, 0))
            square.paste(rgba, ((side - rgba.size[0]) // 2, (side - rgba.size[1]) // 2))
            sizes = [(16, 16), (32, 32), (48, 48), (64, 64), (128, 128), (256, 256)]
            square.save(output_path, format="ICO", sizes=sizes)

        else:
            return {"ok": False, "error": f"Desteklenmeyen resim formatı: {fmt}"}

    res = {
        "ok": True,
        "outputPath": output_path,
        "outputSize": os.path.getsize(output_path),
        "width": out_w,
        "height": out_h,
    }
    if engine_note:
        res["engine"] = engine_note
    return res


# ---------------------------------------------------------------------------
# LaTeX Math Rendering (Matplotlib Computer Modern)
# ---------------------------------------------------------------------------
def _normalize_latex_for_mathtext(expr: str) -> str:
    s = (expr or "").strip()
    # Strip outer math delimiters
    for left, right in (("$$", "$$"), ("\\[", "\\]"), ("\\(", "\\)"), ("$", "$")):
        if s.startswith(left) and s.endswith(right) and len(s) > len(left) + len(right):
            s = s[len(left):-len(right)].strip()
            break
    # Replace unsupported macros with mathtext equivalents
    replacements = [
        (r"\dfrac", r"\frac"),
        (r"\tfrac", r"\frac"),
        (r"\cfrac", r"\frac"),
        (r"\text{", r"\mathrm{"),
        (r"\textbf{", r"\mathbf{"),
        (r"\textit{", r"\mathit{"),
        (r"\operatorname{", r"\mathrm{"),
        (r"\mathbbm{", r"\mathbb{"),
        (r"\implies", r"\Rightarrow"),
        (r"\iff", r"\Leftrightarrow"),
        (r"\to", r"\rightarrow"),
        (r"\gets", r"\leftarrow"),
        (r"\le ", r"\leq "),
        (r"\ge ", r"\geq "),
        (r"\ne ", r"\neq "),
        (r"\varepsilon", r"\epsilon"),
        (r"\varphi", r"\phi"),
        (r"\displaystyle", ""),
        (r"\limits", ""),
        (r"\left.", ""),
        (r"\right.", ""),
        (r"\,", r"\ "),
        (r"\;", r"\ "),
        (r"\!", ""),
    ]
    for old, new in replacements:
        s = s.replace(old, new)
    # Remove trailing double backslashes
    s = s.rstrip("\\ ").strip()
    return s


def _parse_matrix_expr(expr: str):
    m = re.match(
        r"^\s*\\begin\{(pmatrix|bmatrix|vmatrix|Vmatrix|matrix)\}(.*)\\end\{\1\}\s*$",
        expr.strip(),
        re.DOTALL,
    )
    if not m:
        return None
    env = m.group(1)
    body = m.group(2).strip()
    rows = [r.strip() for r in re.split(r"\\\\", body) if r.strip()]
    grid = [[cell.strip() for cell in row.split("&")] for row in rows]
    return env, grid


def render_latex_to_bytes(
    expr: str,
    fmt: str = "png",
    fontsize: float = 18.0,
    color: str = "#000000",
    dpi: int = 240,
):
    if plt is None:
        raise RuntimeError("Matplotlib kütüphanesi yüklü değil; LaTeX render edilemiyor.")
    clean = _normalize_latex_for_mathtext(expr)
    if not clean:
        raise ValueError("Boş LaTeX ifadesi.")

    rgb = hex_to_rgb01(color, (0, 0, 0))
    mat = _parse_matrix_expr(clean)

    fig = plt.figure(figsize=(0.1, 0.1), dpi=dpi)
    fig.patch.set_alpha(0.0)
    try:
        if mat:
            env, grid = mat
            nrows = len(grid)
            ncols = max(len(r) for r in grid) if grid else 1
            fig.set_size_inches(max(1.2, ncols * 0.68), max(0.8, nrows * 0.44))
            ax = fig.add_axes([0.05, 0.05, 0.90, 0.90])
            ax.set_xlim(-0.2, ncols + 0.2)
            ax.set_ylim(-0.2, nrows + 0.2)
            ax.axis("off")
            ax.patch.set_alpha(0.0)
            for r_idx, row in enumerate(grid):
                for c_idx, cell in enumerate(row):
                    y = nrows - 0.5 - r_idx
                    x = c_idx + 0.5
                    cell_tex = _normalize_latex_for_mathtext(cell)
                    ax.text(x, y, f"${cell_tex}$", ha="center", va="center", fontsize=fontsize, color=rgb)
            # Draw brackets
            y0, y1 = 0.05, nrows - 0.05
            if env == "bmatrix":
                for bx, tick in ((0.08, 0.18), (ncols - 0.08, -0.18)):
                    ax.plot([bx + tick, bx, bx, bx + tick], [y0, y0, y1, y1], color=rgb, lw=1.4)
            elif env == "vmatrix":
                ax.plot([0.08, 0.08], [y0, y1], color=rgb, lw=1.3)
                ax.plot([ncols - 0.08, ncols - 0.08], [y0, y1], color=rgb, lw=1.3)
            elif env == "pmatrix":
                ys = [y0 + (y1 - y0) * i / 30.0 for i in range(31)]
                mid = (y0 + y1) / 2.0
                half = (y1 - y0) / 2.0 if y1 > y0 else 1.0
                lxs = [0.14 - 0.14 * math.sqrt(max(0.0, 1.0 - ((y - mid) / half) ** 2)) for y in ys]
                rxs = [ncols - 0.14 + 0.14 * math.sqrt(max(0.0, 1.0 - ((y - mid) / half) ** 2)) for y in ys]
                ax.plot(lxs, ys, color=rgb, lw=1.4)
                ax.plot(rxs, ys, color=rgb, lw=1.4)
        else:
            # Handle plain multiline equations split by \\
            lines = [ln.strip() for ln in re.split(r"\\\\", clean) if ln.strip()]
            rendered_lines = []
            for ln in lines:
                ln_clean = ln.replace("&", "")
                rendered_lines.append(f"${ln_clean}$")
            text_payload = "\n".join(rendered_lines)
            fig.text(
                0.5,
                0.5,
                text_payload,
                ha="center",
                va="center",
                fontsize=fontsize,
                color=rgb,
                usetex=False,
            )

        buf = io.BytesIO()
        save_fmt = fmt.lower()
        fig.savefig(
            buf,
            format=save_fmt,
            dpi=dpi,
            transparent=True,
            bbox_inches="tight",
            pad_inches=0.06,
        )
        data = buf.getvalue()
        return data
    finally:
        plt.close(fig)


def action_latex_preview(req: dict) -> dict:
    expr = req.get("latex") or ""
    fontsize = float(req.get("fontsize") or 20)
    color = req.get("color") or "#000000"
    if not expr.strip():
        return {"ok": False, "error": "Lütfen bir LaTeX formülü girin."}
    try:
        png_bytes = render_latex_to_bytes(expr, fmt="png", fontsize=fontsize, color=color, dpi=220)
        w, h = 200, 60
        if Image is not None:
            with Image.open(io.BytesIO(png_bytes)) as im:
                w, h = im.size
        b64 = base64.b64encode(png_bytes).decode("ascii")
        return {
            "ok": True,
            "dataUrl": f"data:image/png;base64,{b64}",
            "widthPx": w,
            "heightPx": h,
            "widthPt": round(w * 72.0 / 220.0, 2),
            "heightPt": round(h * 72.0 / 220.0, 2),
        }
    except Exception as ex:
        return {"ok": False, "error": f"LaTeX sözdizimi hatası: {ex}"}


# ---------------------------------------------------------------------------
# PDF Helpers & Document Conversions
# ---------------------------------------------------------------------------
def _parse_page_ranges(spec: str, page_count: int) -> list[int]:
    if not spec or not spec.strip():
        return list(range(page_count))
    result = []
    for part in spec.split(","):
        p = part.strip()
        if not p:
            continue
        if "-" in p:
            a_str, b_str = p.split("-", 1)
            a = int(a_str.strip()) if a_str.strip() else 1
            b = int(b_str.strip()) if b_str.strip() else page_count
            if a > b:
                a, b = b, a
            for idx in range(max(1, a), min(page_count, b) + 1):
                result.append(idx - 1)
        else:
            idx = int(p)
            if 1 <= idx <= page_count:
                result.append(idx - 1)
    return result if result else list(range(page_count))


def _escape_latex_text(text: str) -> str:
    # Keep Turkish Unicode intact for UTF-8 / XeLaTeX / internal compiler
    mapping = {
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
    out = []
    for ch in text:
        out.append(mapping.get(ch, ch))
    return "".join(out)


def _extract_pdf_structure(pdf_path: str):
    """Extract ordered paragraphs/headings/tables from a PDF via PyMuPDF."""
    if fitz is None:
        raise RuntimeError("PyMuPDF yüklü değil.")
    doc = fitz.open(pdf_path)
    all_sizes = []
    pages_data = []
    try:
        for pno in range(len(doc)):
            page = doc[pno]
            d = page.get_text("dict")
            blocks = []
            for b in d.get("blocks", []):
                if b.get("type") == 0:
                    lines_out = []
                    for ln in b.get("lines", []):
                        spans_out = []
                        for sp in ln.get("spans", []):
                            txt = sp.get("text", "").replace("\xa0", " ")
                            if not txt:
                                continue
                            sz = float(sp.get("size", 11))
                            if txt.strip():
                                all_sizes.append(sz)
                            fam, bold, italic = classify_font(sp.get("font", ""), int(sp.get("flags", 0)))
                            spans_out.append({
                                "text": txt,
                                "size": sz,
                                "family": fam,
                                "bold": bold,
                                "italic": italic,
                                "color": int_color_to_hex(sp.get("color", 0)),
                            })
                        if spans_out:
                            lines_out.append(spans_out)
                    if lines_out:
                        blocks.append({"type": "text", "bbox": b.get("bbox"), "lines": lines_out})
                elif b.get("type") == 1 and b.get("image"):
                    blocks.append({
                        "type": "image",
                        "bbox": b.get("bbox"),
                        "image": b.get("image"),
                        "ext": b.get("ext", "png"),
                    })

            # Detect tables safely
            tables_out = []
            try:
                finder = page.find_tables()
                if finder and getattr(finder, "tables", None):
                    for tb in finder.tables:
                        data = tb.extract()
                        if data and len(data) >= 2:
                            tables_out.append({"bbox": tb.bbox, "rows": data})
            except Exception:
                pass

            pages_data.append({
                "pageIndex": pno,
                "width": page.rect.width,
                "height": page.rect.height,
                "blocks": blocks,
                "tables": tables_out,
            })
    finally:
        doc.close()

    # Determine median body font size
    body_size = 11.0
    if all_sizes:
        s_sorted = sorted(all_sizes)
        body_size = s_sorted[len(s_sorted) // 2]
    return pages_data, body_size


def _pdf_to_docx_fallback(pdf_path: str, output_path: str):
    if DocxDocument is None:
        raise RuntimeError("python-docx yüklü değil.")
    pages_data, body_size = _extract_pdf_structure(pdf_path)
    docx_doc = DocxDocument()

    for p_idx, pdata in enumerate(pages_data):
        if p_idx > 0:
            docx_doc.add_page_break()
        for blk in pdata["blocks"]:
            if blk["type"] == "text":
                max_sz = max(
                    (sp["size"] for ln in blk["lines"] for sp in ln if sp["text"].strip()),
                    default=body_size,
                )
                full_text = " ".join(
                    "".join(sp["text"] for sp in ln).strip() for ln in blk["lines"]
                ).strip()
                if not full_text:
                    continue
                if max_sz >= body_size * 1.45 and len(full_text) < 160:
                    docx_doc.add_heading(full_text, level=1)
                elif max_sz >= body_size * 1.22 and len(full_text) < 160:
                    docx_doc.add_heading(full_text, level=2)
                else:
                    para = docx_doc.add_paragraph()
                    for l_idx, ln in enumerate(blk["lines"]):
                        if l_idx > 0:
                            para.add_run(" ")
                        for sp in ln:
                            run = para.add_run(sp["text"])
                            run.bold = sp["bold"]
                            run.italic = sp["italic"]
                            if sp["family"] == "mono":
                                run.font.name = "Consolas"
                            elif sp["family"] == "sans":
                                run.font.name = "Calibri"
                            else:
                                run.font.name = "Times New Roman"
                            try:
                                run.font.size = DocxPt(max(7.0, min(36.0, sp["size"])))
                            except Exception:
                                pass
            elif blk["type"] == "image":
                try:
                    img_stream = io.BytesIO(blk["image"])
                    docx_doc.add_picture(img_stream, width=DocxInches(min(5.8, max(1.0, (blk["bbox"][2] - blk["bbox"][0]) / 72.0))))
                except Exception:
                    pass

        for tb in pdata["tables"]:
            rows = tb["rows"]
            ncols = max(len(r) for r in rows)
            table = docx_doc.add_table(rows=len(rows), cols=ncols)
            table.style = "Table Grid"
            for r_idx, row in enumerate(rows):
                for c_idx in range(ncols):
                    val = row[c_idx] if c_idx < len(row) and row[c_idx] is not None else ""
                    table.cell(r_idx, c_idx).text = str(val).strip()

    docx_doc.save(output_path)


def _pdf_to_docx(pdf_path: str, output_path: str):
    if Pdf2DocxConverter is not None:
        try:
            cv = Pdf2DocxConverter(pdf_path)
            cv.convert(output_path)
            cv.close()
            if os.path.exists(output_path) and os.path.getsize(output_path) > 512:
                return "pdf2docx"
        except Exception:
            pass
    _pdf_to_docx_fallback(pdf_path, output_path)
    return "pymupdf-fallback"


def _pdf_to_text_formats(pdf_path: str, target_fmt: str) -> str:
    pages_data, body_size = _extract_pdf_structure(pdf_path)
    if target_fmt == "txt":
        doc = fitz.open(pdf_path)
        try:
            return "\n\n--- Sayfa ---\n\n".join(page.get_text("text").replace("\xa0", " ") for page in doc)
        finally:
            doc.close()

    if target_fmt == "md":
        parts = []
        for p_idx, pdata in enumerate(pages_data):
            if p_idx > 0:
                parts.append("\n---\n")
            for blk in pdata["blocks"]:
                if blk["type"] != "text":
                    continue
                max_sz = max(
                    (sp["size"] for ln in blk["lines"] for sp in ln if sp["text"].strip()),
                    default=body_size,
                )
                plain = " ".join("".join(sp["text"] for sp in ln).strip() for ln in blk["lines"]).strip()
                if not plain:
                    continue
                if max_sz >= body_size * 1.45 and len(plain) < 160:
                    parts.append(f"# {plain}")
                elif max_sz >= body_size * 1.22 and len(plain) < 160:
                    parts.append(f"## {plain}")
                else:
                    md_line = []
                    for l_idx, ln in enumerate(blk["lines"]):
                        if l_idx > 0:
                            md_line.append(" ")
                        for sp in ln:
                            t = sp["text"]
                            if not t.strip():
                                md_line.append(t)
                                continue
                            if sp["bold"] and sp["italic"]:
                                md_line.append(f"***{t.strip()}***")
                            elif sp["bold"]:
                                md_line.append(f"**{t.strip()}**")
                            elif sp["italic"]:
                                md_line.append(f"*{t.strip()}*")
                            elif sp["family"] == "mono":
                                md_line.append(f"`{t.strip()}`")
                            else:
                                md_line.append(t)
                    parts.append("".join(md_line).strip())
            for tb in pdata["tables"]:
                rows = tb["rows"]
                if not rows:
                    continue
                ncols = max(len(r) for r in rows)
                def fmt_row(r):
                    return "| " + " | ".join(str(r[i] if i < len(r) and r[i] else "").replace("\n", " ").strip() for i in range(ncols)) + " |"
                parts.append(fmt_row(rows[0]))
                parts.append("| " + " | ".join("---" for _ in range(ncols)) + " |")
                for r in rows[1:]:
                    parts.append(fmt_row(r))
        return "\n\n".join(parts) + "\n"

    if target_fmt == "html":
        body = []
        for p_idx, pdata in enumerate(pages_data):
            body.append(f'<section class="pdf-page" data-page="{p_idx + 1}">')
            for blk in pdata["blocks"]:
                if blk["type"] != "text":
                    continue
                max_sz = max(
                    (sp["size"] for ln in blk["lines"] for sp in ln if sp["text"].strip()),
                    default=body_size,
                )
                plain = " ".join("".join(sp["text"] for sp in ln).strip() for ln in blk["lines"]).strip()
                if not plain:
                    continue
                if max_sz >= body_size * 1.45 and len(plain) < 160:
                    body.append(f"<h1>{html.escape(plain)}</h1>")
                elif max_sz >= body_size * 1.22 and len(plain) < 160:
                    body.append(f"<h2>{html.escape(plain)}</h2>")
                else:
                    spans_html = []
                    for l_idx, ln in enumerate(blk["lines"]):
                        if l_idx > 0:
                            spans_html.append("<br/>")
                        for sp in ln:
                            t = html.escape(sp["text"])
                            if sp["bold"]:
                                t = f"<strong>{t}</strong>"
                            if sp["italic"]:
                                t = f"<em>{t}</em>"
                            if sp["family"] == "mono":
                                t = f"<code>{t}</code>"
                            spans_html.append(t)
                    body.append(f"<p>{''.join(spans_html)}</p>")
            for tb in pdata["tables"]:
                body.append("<table>")
                for r_idx, row in enumerate(tb["rows"]):
                    tag = "th" if r_idx == 0 else "td"
                    cells = "".join(f"<{tag}>{html.escape(str(c or '').strip())}</{tag}>" for c in row)
                    body.append(f"<tr>{cells}</tr>")
                body.append("</table>")
            body.append("</section>")
        return _wrap_html_doc("PDF Dönüşümü", "\n".join(body))

    if target_fmt == "tex":
        lines = [
            r"\documentclass[11pt,a4paper]{article}",
            r"\usepackage[utf8]{inputenc}",
            r"\usepackage[T1]{fontenc}",
            r"\usepackage[turkish]{babel}",
            r"\usepackage{amsmath,amssymb,graphicx,geometry}",
            r"\geometry{margin=2.2cm}",
            r"",
            r"\title{" + _escape_latex_text(Path(pdf_path).stem) + r"}",
            r"\author{}",
            r"\date{\today}",
            r"",
            r"\begin{document}",
            r"\maketitle",
            r"",
        ]
        for p_idx, pdata in enumerate(pages_data):
            if p_idx > 0:
                lines.append(r"\newpage")
                lines.append("")
            for blk in pdata["blocks"]:
                if blk["type"] != "text":
                    continue
                max_sz = max(
                    (sp["size"] for ln in blk["lines"] for sp in ln if sp["text"].strip()),
                    default=body_size,
                )
                plain = " ".join("".join(sp["text"] for sp in ln).strip() for ln in blk["lines"]).strip()
                if not plain:
                    continue
                if max_sz >= body_size * 1.45 and len(plain) < 160:
                    lines.append(r"\section{" + _escape_latex_text(plain) + r"}")
                    lines.append("")
                elif max_sz >= body_size * 1.22 and len(plain) < 160:
                    lines.append(r"\subsection{" + _escape_latex_text(plain) + r"}")
                    lines.append("")
                else:
                    tex_spans = []
                    for l_idx, ln in enumerate(blk["lines"]):
                        if l_idx > 0:
                            tex_spans.append(" ")
                        for sp in ln:
                            raw = sp["text"]
                            if not raw.strip():
                                tex_spans.append(raw)
                                continue
                            esc = _escape_latex_text(raw)
                            if sp["bold"] and sp["italic"]:
                                tex_spans.append(r"\textbf{\textit{" + esc + r"}}")
                            elif sp["bold"]:
                                tex_spans.append(r"\textbf{" + esc + r"}")
                            elif sp["italic"]:
                                tex_spans.append(r"\textit{" + esc + r"}")
                            elif sp["family"] == "mono":
                                tex_spans.append(r"\texttt{" + esc + r"}")
                            else:
                                tex_spans.append(esc)
                    lines.append("".join(tex_spans).strip())
                    lines.append("")
            for tb in pdata["tables"]:
                rows = tb["rows"]
                if not rows:
                    continue
                ncols = max(len(r) for r in rows)
                col_spec = "|".join("l" for _ in range(ncols))
                lines.append(r"\begin{tabular}{|" + col_spec + r"|}")
                lines.append(r"\hline")
                for row in rows:
                    cells = [
                        _escape_latex_text(str(row[i] if i < len(row) and row[i] is not None else "").replace("\n", " ").strip())
                        for i in range(ncols)
                    ]
                    lines.append(" & ".join(cells) + r" \\ \hline")
                lines.append(r"\end{tabular}")
                lines.append("")
        lines.append(r"\end{document}")
        return "\n".join(lines) + "\n"

    raise ValueError(f"Desteklenmeyen hedef format: {target_fmt}")


def _wrap_html_doc(title: str, body_html: str, extra_css: str = "") -> str:
    return f"""<!DOCTYPE html>
<html lang="tr">
<head>
<meta charset="utf-8" />
<title>{html.escape(title)}</title>
<style>
  body {{ font-family: 'Times New Roman', Georgia, serif; font-size: 11.5pt; line-height: 1.55; color: #111827; max-width: 780px; margin: 28px auto; padding: 0 20px; }}
  h1 {{ font-size: 20pt; margin: 16px 0 8px; border-bottom: 1px solid #d1d5db; padding-bottom: 4px; }}
  h2 {{ font-size: 15pt; margin: 14px 0 6px; }}
  h3 {{ font-size: 12.5pt; margin: 12px 0 4px; }}
  p {{ margin: 0 0 10px; text-align: justify; }}
  pre {{ background: #f3f4f6; padding: 10px; border-radius: 6px; font-family: Consolas, monospace; font-size: 9.5pt; overflow-x: auto; }}
  code {{ font-family: Consolas, monospace; font-size: 9.5pt; background: #f3f4f6; padding: 1px 4px; border-radius: 3px; }}
  table {{ border-collapse: collapse; width: 100%; margin: 12px 0; }}
  th, td {{ border: 1px solid #9ca3af; padding: 6px 8px; text-align: left; font-size: 10pt; }}
  th {{ background: #f3f4f6; font-weight: bold; }}
  blockquote {{ border-left: 3px solid #6366f1; margin: 10px 0; padding: 4px 12px; color: #374151; }}
  .tex-title {{ text-align: center; font-size: 21pt; font-weight: bold; margin: 8px 0 4px; border: none; }}
  .tex-author {{ text-align: center; font-size: 12pt; color: #374151; margin: 0 0 2px; }}
  .tex-date {{ text-align: center; font-size: 10.5pt; color: #6b7280; margin: 0 0 18px; }}
  .tex-eq {{ text-align: center; margin: 12px 0; display: flex; align-items: center; justify-content: center; gap: 16px; }}
  .tex-eq-num {{ color: #374151; font-size: 10.5pt; }}
  .tex-abstract {{ margin: 12px 32px; font-size: 10.5pt; }}
  .tex-abstract-title {{ text-align: center; font-weight: bold; margin-bottom: 4px; }}
  .page-break {{ page-break-before: always; }}
  {extra_css}
</style>
</head>
<body>
{body_html}
</body>
</html>"""


def _render_html_to_pdf(html_content: str, output_path: str):
    if fitz is None:
        raise RuntimeError("PyMuPDF yüklü değil.")
    ensure_parent(output_path)
    mediabox = fitz.paper_rect("a4")
    where = mediabox + (54, 54, -54, -54)  # ~19mm margins

    # Register Windows Unicode fonts so Turkish chars render reliably inside fitz.Story
    css_fonts = []
    serif_r = find_font_file("serif", False, False)
    serif_b = find_font_file("serif", True, False)
    serif_i = find_font_file("serif", False, True)
    sans_r = find_font_file("sans", False, False)
    mono_r = find_font_file("mono", False, False)
    archive = fitz.Archive()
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
    body { font-family: 'DocSerif', serif; font-size: 10.5pt; line-height: 1.48; color: #111827; }
    h1 { font-size: 17pt; margin-top: 14pt; margin-bottom: 6pt; }
    h2 { font-size: 13.5pt; margin-top: 12pt; margin-bottom: 4pt; }
    h3 { font-size: 11.5pt; margin-top: 10pt; margin-bottom: 4pt; }
    p { margin-top: 0; margin-bottom: 7pt; }
    code, pre { font-family: 'DocMono', monospace; font-size: 9pt; }
    table { border-collapse: collapse; width: 100%; margin: 8pt 0; }
    th, td { border: 0.6pt solid #9ca3af; padding: 4pt 6pt; font-size: 9.5pt; }
    th { background-color: #f3f4f6; font-weight: bold; }
    .tex-title { text-align: center; font-size: 19pt; font-weight: bold; margin: 4pt 0 4pt; }
    .tex-author { text-align: center; font-size: 11pt; color: #374151; margin: 0 0 2pt; }
    .tex-date { text-align: center; font-size: 10pt; color: #6b7280; margin: 0 0 14pt; }
    .tex-eq { text-align: center; margin: 10pt 0; }
    .tex-abstract { margin: 8pt 24pt; font-size: 10pt; }
    .tex-abstract-title { text-align: center; font-weight: bold; margin-bottom: 4pt; }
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


def _markdown_to_html_body(md_text: str) -> str:
    lines = md_text.splitlines()
    out = []
    in_code = False
    code_buf = []
    in_ul = False
    in_ol = False
    table_buf = []

    def close_lists():
        nonlocal in_ul, in_ol
        if in_ul:
            out.append("</ul>")
            in_ul = False
        if in_ol:
            out.append("</ol>")
            in_ol = False

    def flush_table():
        nonlocal table_buf
        if not table_buf:
            return
        rows = []
        for idx, line in enumerate(table_buf):
            cells = [c.strip() for c in line.strip().strip("|").split("|")]
            if idx == 1 and all(re.match(r"^:?-{2,}:?$", c) for c in cells if c):
                continue
            rows.append(cells)
        if rows:
            out.append("<table>")
            for r_idx, row in enumerate(rows):
                tag = "th" if r_idx == 0 else "td"
                out.append("<tr>" + "".join(f"<{tag}>{_inline_md(c)}</{tag}>" for c in row) + "</tr>")
            out.append("</table>")
        table_buf = []

    def _inline_md(s: str) -> str:
        # Preserve inline math if Matplotlib is available
        math_tokens = {}
        def repl_math(m):
            key = f"@@MATH{len(math_tokens)}@@"
            expr = m.group(1)
            try:
                png = render_latex_to_bytes(expr, fmt="png", fontsize=12, color="#111827", dpi=180)
                b64 = base64.b64encode(png).decode("ascii")
                math_tokens[key] = f'<img src="data:image/png;base64,{b64}" style="vertical-align:middle;height:1.25em;" alt="{html.escape(expr)}"/>'
            except Exception:
                math_tokens[key] = f"<code>{html.escape(expr)}</code>"
            return key
        s = re.sub(r"\$([^$\n]+)\$", repl_math, s)
        s = html.escape(s)
        s = re.sub(r"`([^`]+)`", r"<code>\1</code>", s)
        s = re.sub(r"\*\*\*([^*]+)\*\*\*", r"<strong><em>\1</em></strong>", s)
        s = re.sub(r"\*\*([^*]+)\*\*", r"<strong>\1</strong>", s)
        s = re.sub(r"\*([^*]+)\*", r"<em>\1</em>", s)
        for k, v in math_tokens.items():
            s = s.replace(k, v)
        return s

    for raw in lines:
        if raw.strip().startswith("```"):
            flush_table()
            close_lists()
            if in_code:
                out.append("<pre><code>" + html.escape("\n".join(code_buf)) + "</code></pre>")
                code_buf = []
                in_code = False
            else:
                in_code = True
            continue
        if in_code:
            code_buf.append(raw)
            continue
        st = raw.strip()
        if st.startswith("|") and "|" in st[1:]:
            close_lists()
            table_buf.append(st)
            continue
        else:
            flush_table()
        if not st:
            close_lists()
            continue
        m_h = re.match(r"^(#{1,6})\s+(.*)$", st)
        if m_h:
            close_lists()
            lvl = len(m_h.group(1))
            out.append(f"<h{lvl}>{_inline_md(m_h.group(2))}</h{lvl}>")
            continue
        if st.startswith("> "):
            close_lists()
            out.append(f"<blockquote>{_inline_md(st[2:])}</blockquote>")
            continue
        if re.match(r"^[-*+]\s+", st):
            if in_ol:
                out.append("</ol>")
                in_ol = False
            if not in_ul:
                out.append("<ul>")
                in_ul = True
            out.append(f"<li>{_inline_md(re.sub(r'^[-*+]\s+', '', st))}</li>")
            continue
        if re.match(r"^\d+\.\s+", st):
            if in_ul:
                out.append("</ul>")
                in_ul = False
            if not in_ol:
                out.append("<ol>")
                in_ol = True
            out.append(f"<li>{_inline_md(re.sub(r'^\d+\.\s+', '', st))}</li>")
            continue
        if re.match(r"^---+$", st):
            close_lists()
            out.append("<hr/>")
            continue
        close_lists()
        out.append(f"<p>{_inline_md(st)}</p>")

    flush_table()
    close_lists()
    if in_code and code_buf:
        out.append("<pre><code>" + html.escape("\n".join(code_buf)) + "</code></pre>")
    return "\n".join(out)


def _docx_to_html_body(docx_path: str) -> str:
    if DocxDocument is None:
        raise RuntimeError("python-docx yüklü değil.")
    d = DocxDocument(docx_path)
    out = []
    # Preserve order of paragraphs and tables via XML body children
    from docx.oxml.ns import qn
    from docx.table import Table
    from docx.text.paragraph import Paragraph

    for child in d.element.body.iterchildren():
        if child.tag == qn("w:p"):
            p = Paragraph(child, d)
            for node in child.iter():
                if node.tag.endswith("}blip"):
                    rid = node.attrib.get("{http://schemas.openxmlformats.org/officeDocument/2006/relationships}embed")
                    if rid:
                        part = d.part.related_parts.get(rid)
                        blob = getattr(part, "blob", None) if part is not None else None
                        if blob:
                            mime = getattr(part, "content_type", None) or "image/png"
                            b64 = base64.b64encode(blob).decode("ascii")
                            out.append(f'<p><img src="data:{html.escape(mime)};base64,{b64}" style="max-width:100%;height:auto;" alt="" /></p>')
            txt = p.text.strip()
            if not txt:
                continue
            style_name = (p.style.name or "").lower() if p.style else ""
            if "heading 1" in style_name or "title" in style_name:
                out.append(f"<h1>{html.escape(txt)}</h1>")
            elif "heading 2" in style_name:
                out.append(f"<h2>{html.escape(txt)}</h2>")
            elif "heading 3" in style_name:
                out.append(f"<h3>{html.escape(txt)}</h3>")
            else:
                runs_html = []
                for r in p.runs:
                    t = html.escape(r.text)
                    if r.bold:
                        t = f"<strong>{t}</strong>"
                    if r.italic:
                        t = f"<em>{t}</em>"
                    runs_html.append(t)
                out.append(f"<p>{''.join(runs_html) if runs_html else html.escape(txt)}</p>")
        elif child.tag == qn("w:tbl"):
            tb = Table(child, d)
            out.append("<table>")
            for r_idx, row in enumerate(tb.rows):
                tag = "th" if r_idx == 0 else "td"
                cells = "".join(f"<{tag}>{html.escape(c.text.strip())}</{tag}>" for c in row.cells)
                out.append(f"<tr>{cells}</tr>")
            out.append("</table>")
    return "\n".join(out)


def _docx_to_md_or_txt(docx_path: str, fmt: str) -> str:
    d = DocxDocument(docx_path)
    out = []
    for p in d.paragraphs:
        txt = p.text.strip()
        if not txt:
            continue
        if fmt == "txt":
            out.append(txt)
        else:
            st = (p.style.name or "").lower() if p.style else ""
            if "heading 1" in st or "title" in st:
                out.append(f"# {txt}")
            elif "heading 2" in st:
                out.append(f"## {txt}")
            elif "heading 3" in st:
                out.append(f"### {txt}")
            else:
                out.append(txt)
    for tb in d.tables:
        if fmt == "txt":
            for r in tb.rows:
                out.append("\t".join(c.text.replace("\n", " ").strip() for c in r.cells))
        else:
            for r_idx, r in enumerate(tb.rows):
                line = "| " + " | ".join(c.text.replace("\n", " ").strip() for c in r.cells) + " |"
                out.append(line)
                if r_idx == 0:
                    out.append("| " + " | ".join("---" for _ in r.cells) + " |")
    return "\n\n".join(out) + "\n"


def _write_text_to_docx(text: str, is_markdown: bool, output_path: str):
    if DocxDocument is None:
        raise RuntimeError("python-docx yüklü değil.")
    d = DocxDocument()
    for line in text.splitlines():
        st = line.strip()
        if not st:
            continue
        if is_markdown:
            m_h = re.match(r"^(#{1,4})\s+(.*)$", st)
            if m_h:
                d.add_heading(m_h.group(2), level=min(4, len(m_h.group(1))))
                continue
            if re.match(r"^[-*+]\s+", st):
                d.add_paragraph(re.sub(r"^[-*+]\s+", "", st), style="List Bullet")
                continue
        d.add_paragraph(st)
    d.save(output_path)


def _html_to_text(html_str: str) -> str:
    txt = re.sub(r"<(script|style)[^>]*>.*?</\1>", "", html_str, flags=re.DOTALL | re.IGNORECASE)
    txt = re.sub(r"<br\s*/?>", "\n", txt, flags=re.IGNORECASE)
    txt = re.sub(r"</(p|div|h[1-6]|li|tr)>", "\n", txt, flags=re.IGNORECASE)
    txt = re.sub(r"<[^>]+>", "", txt)
    return html.unescape(txt).strip() + "\n"


def _pdf_compress(input_path: str, output_path: str, mode: str = "balanced"):
    if fitz is None:
        raise RuntimeError("PyMuPDF yüklü değil.")
    ensure_parent(output_path)

    # First always compute a lossless compressed version as safe floor
    lossless_tmp = output_path + ".lossless.pdf"
    doc0 = fitz.open(input_path)
    try:
        doc0.save(lossless_tmp, garbage=4, deflate=True, deflate_images=True, deflate_fonts=True, clean=True)
    finally:
        doc0.close()

    if mode == "low" or Image is None:
        os.replace(lossless_tmp, output_path)
        return

    max_dim = 1280 if mode == "balanced" else 920
    jpeg_q = 74 if mode == "balanced" else 56

    doc = fitz.open(input_path)
    seen_xrefs = set()
    try:
        for page in doc:
            for info in page.get_images(full=True):
                xref = info[0]
                if xref in seen_xrefs:
                    continue
                seen_xrefs.add(xref)
                try:
                    extracted = doc.extract_image(xref)
                    if not extracted:
                        continue
                    img_bytes = extracted.get("image")
                    if not img_bytes or len(img_bytes) < 12000:
                        continue
                    with Image.open(io.BytesIO(img_bytes)) as im:
                        w, h = im.size
                        if max(w, h) > max_dim:
                            ratio = max_dim / float(max(w, h))
                            im = im.resize((max(1, int(w * ratio)), max(1, int(h * ratio))), Image.Resampling.LANCZOS)
                        rgb = _flatten_to_rgb(im)
                        buf = io.BytesIO()
                        rgb.save(buf, format="JPEG", quality=jpeg_q, optimize=True)
                        new_bytes = buf.getvalue()
                        if len(new_bytes) < len(img_bytes) * 0.9:
                            page.replace_image(xref, stream=new_bytes)
                except Exception:
                    continue
        doc.save(output_path, garbage=4, deflate=True, deflate_images=True, deflate_fonts=True, clean=True)
    finally:
        doc.close()

    # Ensure output is never larger than lossless version
    if os.path.exists(lossless_tmp):
        if os.path.getsize(lossless_tmp) < os.path.getsize(output_path):
            os.replace(lossless_tmp, output_path)
        else:
            os.remove(lossless_tmp)


def _unique_ext_path(base_output_path: str, new_ext: str) -> str:
    if office_engine is not None and hasattr(office_engine, "_unique_path_with_ext"):
        return office_engine._unique_path_with_ext(base_output_path, new_ext)
    p = Path(base_output_path)
    ext = new_ext if new_ext.startswith(".") else "." + new_ext
    cand = p.parent / f"{p.stem}{ext}"
    if str(cand).lower() == str(p).lower() or not cand.exists():
        return str(cand)
    for i in range(2, 9999):
        c2 = p.parent / f"{p.stem}_{i}{ext}"
        if not c2.exists():
            return str(c2)
    return str(cand)


def _tabular_convert(input_path: str, output_path: str, src_fmt: str, dst_fmt: str):
    rows: list[dict] = []
    headers: list[str] = []

    raw_text = Path(input_path).read_text(encoding="utf-8-sig")

    if src_fmt in ("csv", "tsv"):
        delim = "\t" if src_fmt == "tsv" else ","
        reader = csv.DictReader(io.StringIO(raw_text), delimiter=delim)
        headers = list(reader.fieldnames or [])
        rows = [dict(r) for r in reader]
    elif src_fmt == "json":
        parsed = json.loads(raw_text)
        if isinstance(parsed, dict):
            parsed = [parsed]
        if isinstance(parsed, list):
            for item in parsed:
                if isinstance(item, dict):
                    rows.append({str(k): (json.dumps(v, ensure_ascii=False) if isinstance(v, (dict, list)) else str(v)) for k, v in item.items()})
                else:
                    rows.append({"value": str(item)})
            seen = set()
            for r in rows:
                for k in r.keys():
                    if k not in seen:
                        seen.add(k)
                        headers.append(k)
    elif src_fmt == "xml":
        root = ET.fromstring(raw_text)
        for child in list(root):
            row = {}
            if child.attrib:
                row.update({f"@{k}": v for k, v in child.attrib.items()})
            for sub in list(child):
                row[sub.tag] = sub.text or ""
            if not row and child.text:
                row["value"] = child.text.strip()
            rows.append(row)
        seen = set()
        for r in rows:
            for k in r.keys():
                if k not in seen:
                    seen.add(k)
                    headers.append(k)
    else:
        raise ValueError(f"Desteklenmeyen veri kaynak formatı: {src_fmt}")

    ensure_parent(output_path)
    if dst_fmt in ("csv", "tsv"):
        delim = "\t" if dst_fmt == "tsv" else ","
        buf = io.StringIO()
        writer = csv.DictWriter(buf, fieldnames=headers, delimiter=delim, extrasaction="ignore")
        writer.writeheader()
        for r in rows:
            writer.writerow(r)
        Path(output_path).write_text(buf.getvalue(), encoding="utf-8-sig")
    elif dst_fmt == "json":
        Path(output_path).write_text(json.dumps(rows, ensure_ascii=False, indent=2), encoding="utf-8")
    elif dst_fmt == "xml":
        root = ET.Element("records")
        for r in rows:
            rec = ET.SubElement(root, "record")
            for k in headers:
                safe_tag = re.sub(r"[^a-zA-Z0-9_-]", "_", k) or "field"
                el = ET.SubElement(rec, safe_tag)
                el.text = str(r.get(k, ""))
        ET.indent(root, space="  ")
        ET.ElementTree(root).write(output_path, encoding="utf-8", xml_declaration=True)
    elif dst_fmt == "md":
        lines = [
            "| " + " | ".join(headers) + " |",
            "| " + " | ".join("---" for _ in headers) + " |",
        ]
        for r in rows:
            lines.append("| " + " | ".join(str(r.get(k, "")).replace("\n", " ") for k in headers) + " |")
        Path(output_path).write_text("\n".join(lines) + "\n", encoding="utf-8")
    elif dst_fmt == "html":
        th = "".join(f"<th>{html.escape(k)}</th>" for k in headers)
        trs = [
            "<tr>" + "".join(f"<td>{html.escape(str(r.get(k, '')))}</td>" for k in headers) + "</tr>"
            for r in rows
        ]
        body = f"<table><thead><tr>{th}</tr></thead><tbody>{''.join(trs)}</tbody></table>"
        Path(output_path).write_text(_wrap_html_doc("Tablo Dönüşümü", body), encoding="utf-8")
    elif dst_fmt == "pdf":
        th = "".join(f"<th>{html.escape(k)}</th>" for k in headers)
        trs = [
            "<tr>" + "".join(f"<td>{html.escape(str(r.get(k, '')))}</td>" for k in headers) + "</tr>"
            for r in rows
        ]
        body = f"<h1>Tablo Raporu</h1><table><thead><tr>{th}</tr></thead><tbody>{''.join(trs)}</tbody></table>"
        _render_html_to_pdf(_wrap_html_doc("Tablo Raporu", body), output_path)
    else:
        raise ValueError(f"Desteklenmeyen veri hedef formatı: {dst_fmt}")


# ---------------------------------------------------------------------------
# Action: doc_convert
# ---------------------------------------------------------------------------
def action_doc_convert(req: dict) -> dict:
    inputs = req.get("inputs") or []
    if not inputs:
        return {"ok": False, "error": "Girdi dosyası verilmedi."}
    operation = (req.get("operation") or "").lower().strip()
    output_path = req["outputPath"]
    ensure_parent(output_path)

    src = inputs[0]
    src_ext = Path(src).suffix.lower().strip(".")
    dst_fmt = (req.get("targetFormat") or Path(output_path).suffix.lower().strip(".")).lower().strip(".")

    # PDF utilities
    if operation == "pdf_protect":
        if fitz is None:
            return {"ok": False, "error": "PyMuPDF yüklü değil."}
        user_pw = req.get("password") or ""
        if not user_pw:
            return {"ok": False, "error": "Parola girin."}
        owner_pw = req.get("ownerPassword") or user_pw
        doc = fitz.open(src)
        try:
            if doc.needs_pass:
                return {"ok": False, "error": "PDF parolalı; önce 'Şifre Kaldır' işlemini kullanın."}
            perms = int(
                fitz.PDF_PERM_ACCESSIBILITY
                | fitz.PDF_PERM_PRINT
                | fitz.PDF_PERM_COPY
                | fitz.PDF_PERM_ANNOTATE
            )
            doc.save(
                output_path,
                encryption=fitz.PDF_ENCRYPT_AES_256,
                user_pw=user_pw,
                owner_pw=owner_pw,
                permissions=perms,
                garbage=3,
                deflate=True,
            )
        finally:
            doc.close()
        return {"ok": True, "outputPath": output_path, "outputSize": os.path.getsize(output_path)}

    if operation == "pdf_unlock":
        if fitz is None:
            return {"ok": False, "error": "PyMuPDF yüklü değil."}
        pw = req.get("password") or ""
        doc = fitz.open(src)
        note = None
        try:
            if doc.needs_pass:
                if not doc.authenticate(pw):
                    return {"ok": False, "error": "Parola yanlış."}
            else:
                note = "PDF zaten şifresizdi"
            doc.save(output_path, encryption=fitz.PDF_ENCRYPT_NONE, garbage=3, deflate=True)
        finally:
            doc.close()
        res = {"ok": True, "outputPath": output_path, "outputSize": os.path.getsize(output_path)}
        if note:
            res["engine"] = note
        return res

    if operation == "pdf_stamp":
        if fitz is None:
            return {"ok": False, "error": "PyMuPDF yüklü değil."}
        number_pages = bool(req.get("numberPages", False))
        header_text = (req.get("headerText") or "").strip()
        footer_text = (req.get("footerText") or "").strip()
        wm_text = (req.get("watermarkText") or "").strip()
        if not number_pages and not header_text and not footer_text and not wm_text:
            return {"ok": False, "error": "En az bir damga seçin."}

        number_fmt = (req.get("numberFormat") or "{n}").strip() or "{n}"
        number_pos = (req.get("numberPosition") or "bc").lower()
        number_start = int(req.get("numberStart") if req.get("numberStart") is not None else 1)
        try:
            wm_opacity = max(0.05, min(1.0, float(req.get("watermarkOpacity") if req.get("watermarkOpacity") is not None else 0.15)))
        except Exception:
            wm_opacity = 0.15

        font_path = find_font_file("sans", False, False)
        measure_font = fitz.Font(fontfile=font_path) if font_path else fitz.Font("helv")
        bold_font_path = find_font_file("sans", True, False)
        wm_font = fitz.Font(fontfile=bold_font_path) if bold_font_path else measure_font

        doc = fitz.open(src)
        try:
            if doc.needs_pass:
                return {"ok": False, "error": "PDF parolalı; önce 'Şifre Kaldır' işlemini kullanın."}
            indices = _parse_page_ranges(req.get("pageRange") or "", len(doc))
            total = len(doc)
            margin = 28.0
            for idx in indices:
                page = doc[idx]
                if page.rotation:
                    page.remove_rotation()
                pw = float(page.rect.width)
                ph = float(page.rect.height)

                if wm_text:
                    fs_wm = max(16.0, min(pw, ph) / 8.0)
                    tw_len = wm_font.text_length(wm_text, fontsize=fs_wm)
                    cx, cy = pw / 2.0, ph / 2.0
                    writer = fitz.TextWriter(page.rect)
                    writer.append((cx - tw_len / 2.0, cy + fs_wm * 0.3), wm_text, font=wm_font, fontsize=fs_wm)
                    writer.write_text(
                        page,
                        color=(0.5, 0.5, 0.5),
                        opacity=wm_opacity,
                        morph=(fitz.Point(cx, cy), fitz.Matrix(45)),
                    )

                if header_text:
                    fs_h = 9.0
                    hl = measure_font.text_length(header_text, fontsize=fs_h)
                    _insert_unicode_text(page, header_text, max(margin, (pw - hl) / 2.0), margin, page.rect, "sans", False, False, fs_h, "#444444")

                if footer_text:
                    fs_f = 9.0
                    fl = measure_font.text_length(footer_text, fontsize=fs_f)
                    fx = (pw - margin - fl) if (number_pages and number_pos == "bl") else margin
                    _insert_unicode_text(page, footer_text, max(margin, fx), ph - margin + 6.0, page.rect, "sans", False, False, fs_f, "#444444")

                if number_pages:
                    fs_n = 10.0
                    n_val = number_start + idx
                    label = number_fmt.replace("{n}", str(n_val)).replace("{total}", str(total))
                    nl = measure_font.text_length(label, fontsize=fs_n)
                    if number_pos == "tl":
                        nx, ny = margin, margin
                    elif number_pos == "tc":
                        nx, ny = (pw - nl) / 2.0, margin
                    elif number_pos == "tr":
                        nx, ny = pw - margin - nl, margin
                    elif number_pos == "bl":
                        nx, ny = margin, ph - margin + 6.0
                    elif number_pos == "br":
                        nx, ny = pw - margin - nl, ph - margin + 6.0
                    else:
                        nx, ny = (pw - nl) / 2.0, ph - margin + 6.0
                    _insert_unicode_text(page, label, max(6.0, nx), ny, page.rect, "sans", False, False, fs_n, "#222222")

            doc.save(output_path, garbage=3, deflate=True)
        finally:
            doc.close()
        return {"ok": True, "outputPath": output_path, "outputSize": os.path.getsize(output_path)}

    if operation == "pdf_extract_images":
        if fitz is None:
            return {"ok": False, "error": "PyMuPDF yüklü değil."}
        doc = fitz.open(src)
        extracted = 0
        try:
            if doc.needs_pass:
                return {"ok": False, "error": "PDF parolalı; önce 'Şifre Kaldır' işlemini kullanın."}
            seen_xrefs = set()
            with zipfile.ZipFile(output_path, "w", zipfile.ZIP_DEFLATED) as zf:
                for pno in range(len(doc)):
                    page = doc[pno]
                    imgs = page.get_images(full=True)
                    img_idx = 1
                    for im in imgs:
                        xref = im[0]
                        if xref in seen_xrefs:
                            continue
                        seen_xrefs.add(xref)
                        try:
                            info = doc.extract_image(xref)
                        except Exception:
                            continue
                        if not info or not info.get("image"):
                            continue
                        ext_i = info.get("ext") or "png"
                        zf.writestr(f"sayfa{pno + 1:03d}_{img_idx:02d}.{ext_i}", info["image"])
                        img_idx += 1
                        extracted += 1
        finally:
            doc.close()
        if extracted == 0:
            try:
                if os.path.exists(output_path):
                    os.remove(output_path)
            except Exception:
                pass
            return {"ok": False, "error": "PDF'te gömülü görsel bulunamadı."}
        return {
            "ok": True,
            "outputPath": output_path,
            "outputSize": os.path.getsize(output_path),
            "engine": f"{extracted} görsel çıkarıldı",
        }

    if operation == "pdf_metadata":
        if fitz is None:
            return {"ok": False, "error": "PyMuPDF yüklü değil."}
        doc = fitz.open(src)
        try:
            if doc.needs_pass:
                return {"ok": False, "error": "PDF parolalı; önce 'Şifre Kaldır' işlemini kullanın."}
            if req.get("clearMetadata"):
                doc.set_metadata({})
                doc.del_xml_metadata()
                note = "Tüm meta veriler temizlendi"
            else:
                meta = dict(doc.metadata or {})
                for req_k, meta_k in (
                    ("metaTitle", "title"),
                    ("metaAuthor", "author"),
                    ("metaSubject", "subject"),
                    ("metaKeywords", "keywords"),
                ):
                    val = req.get(req_k)
                    if val is not None and str(val).strip() != "":
                        meta[meta_k] = str(val).strip()
                doc.set_metadata(meta)
                note = "Meta veriler güncellendi"
            doc.save(output_path, garbage=3, deflate=True)
        finally:
            doc.close()
        return {
            "ok": True,
            "outputPath": output_path,
            "outputSize": os.path.getsize(output_path),
            "engine": note,
        }

    if operation == "pdf_ocr":
        if fitz is None:
            return {"ok": False, "error": "PyMuPDF yüklü değil."}
        tessdata_dir = _find_tessdata()
        if not tessdata_dir:
            return {
                "ok": False,
                "error": "OCR için Tesseract dil dosyaları bulunamadı. https://github.com/UB-Mannheim/tesseract/wiki adresinden Tesseract'ı (Türkçe dil paketiyle) kurun ya da .traineddata dosyalarını proje içindeki 'tessdata' klasörüne koyun.",
            }
        available_langs = {p.stem for p in Path(tessdata_dir).glob("*.traineddata")}
        req_lang = (req.get("ocrLanguage") or "tur+eng").strip()
        chosen = [part for part in req_lang.split("+") if part in available_langs]
        if chosen:
            lang = "+".join(chosen)
        elif "eng" in available_langs:
            lang = "eng"
        else:
            lang = sorted(available_langs)[0]

        doc = fitz.open(src)
        out_d = fitz.open()
        try:
            if doc.needs_pass:
                return {"ok": False, "error": "PDF parolalı; önce 'Şifre Kaldır' işlemini kullanın."}
            indices = _parse_page_ranges(req.get("pageRange") or "", len(doc))
            for idx in indices:
                pix = doc[idx].get_pixmap(dpi=300)
                os.environ["TESSDATA_PREFIX"] = tessdata_dir
                pdf_bytes = pix.pdfocr_tobytes(compress=True, language=lang, tessdata=tessdata_dir)
                sub = fitz.open("pdf", pdf_bytes)
                try:
                    out_d.insert_pdf(sub)
                finally:
                    sub.close()
            out_d.save(output_path, garbage=3, deflate=True)
        finally:
            out_d.close()
            doc.close()
        return {
            "ok": True,
            "outputPath": output_path,
            "outputSize": os.path.getsize(output_path),
            "engine": f"OCR dili: {lang}",
        }

    if operation == "pdf_compress":
        mode = (req.get("compressMode") or "balanced").lower()
        _pdf_compress(src, output_path, mode)
        return {"ok": True, "outputPath": output_path, "outputSize": os.path.getsize(output_path)}

    if operation == "images_to_pptx":
        if office_engine is None:
            return {"ok": False, "error": "Office motoru yüklenemedi."}
        return office_engine.convert_office(src, output_path, src_ext, "pptx", req)

    if operation == "pdf_merge":
        if fitz is None:
            return {"ok": False, "error": "PyMuPDF yüklü değil."}
        merged = fitz.open()
        try:
            with tempfile.TemporaryDirectory() as tmpdir:
                for idx, inp in enumerate(inputs):
                    ext = Path(inp).suffix.lower()
                    ext_clean = ext.strip(".")
                    if ext == ".pdf":
                        sub = fitz.open(inp)
                        merged.insert_pdf(sub)
                        sub.close()
                    elif ext in (".png", ".jpg", ".jpeg", ".webp", ".bmp", ".tif", ".tiff"):
                        img_doc = fitz.open(inp)
                        pdf_bytes = img_doc.convert_to_pdf()
                        img_doc.close()
                        sub = fitz.open("pdf", pdf_bytes)
                        merged.insert_pdf(sub)
                        sub.close()
                    elif office_engine is not None and ext_clean in office_engine.ALL_MERGEABLE_EXTS:
                        tmp_pdf = str(Path(tmpdir) / f"merge_{idx}.pdf")
                        if office_engine.convert_to_temp_pdf(inp, tmp_pdf):
                            sub = fitz.open(tmp_pdf)
                            merged.insert_pdf(sub)
                            sub.close()
            merged.save(output_path, garbage=3, deflate=True)
        finally:
            merged.close()
        return {"ok": True, "outputPath": output_path, "outputSize": os.path.getsize(output_path)}

    if operation == "pdf_split":
        if fitz is None:
            return {"ok": False, "error": "PyMuPDF yüklü değil."}
        page_range = req.get("pageRange") or ""
        split_individual = bool(req.get("splitIndividual", False))
        src_doc = fitz.open(src)
        try:
            indices = _parse_page_ranges(page_range, len(src_doc))
            if split_individual or dst_fmt == "zip":
                with zipfile.ZipFile(output_path, "w", zipfile.ZIP_DEFLATED) as zf:
                    for idx in indices:
                        out_d = fitz.open()
                        out_d.insert_pdf(src_doc, from_page=idx, to_page=idx)
                        zf.writestr(f"sayfa_{idx + 1:03d}.pdf", out_d.tobytes(garbage=3, deflate=True))
                        out_d.close()
            else:
                out_d = fitz.open()
                for idx in indices:
                    out_d.insert_pdf(src_doc, from_page=idx, to_page=idx)
                out_d.save(output_path, garbage=3, deflate=True)
                out_d.close()
        finally:
            src_doc.close()
        return {"ok": True, "outputPath": output_path, "outputSize": os.path.getsize(output_path)}

    if operation == "pdf_to_images" or (src_ext == "pdf" and dst_fmt in ("png", "jpg", "jpeg")):
        if fitz is None:
            return {"ok": False, "error": "PyMuPDF yüklü değil."}
        dpi = max(72, min(400, int(req.get("dpi") or 180)))
        img_fmt = "jpg" if dst_fmt in ("jpg", "jpeg") else "png"
        split_individual = bool(req.get("splitIndividual", False))
        src_doc = fitz.open(src)
        try:
            indices = _parse_page_ranges(req.get("pageRange") or "", len(src_doc))
            if len(indices) == 1 and not split_individual:
                final_path = _unique_ext_path(output_path, f".{img_fmt}")
                pix = src_doc[indices[0]].get_pixmap(dpi=dpi, alpha=False)
                pix.save(final_path)
                if Path(final_path).resolve() != Path(output_path).resolve() and Path(output_path).exists():
                    try:
                        os.remove(output_path)
                    except Exception:
                        pass
                return {"ok": True, "outputPath": final_path, "outputSize": os.path.getsize(final_path)}
            else:
                final_zip = _unique_ext_path(output_path, ".zip")
                with zipfile.ZipFile(final_zip, "w", zipfile.ZIP_DEFLATED) as zf:
                    for idx in indices:
                        pix = src_doc[idx].get_pixmap(dpi=dpi, alpha=False)
                        ext_save = "jpeg" if img_fmt == "jpg" else "png"
                        zf.writestr(f"sayfa_{idx + 1:03d}.{img_fmt}", pix.tobytes(output=ext_save))
                if Path(final_zip).resolve() != Path(output_path).resolve() and Path(output_path).exists():
                    try:
                        os.remove(output_path)
                    except Exception:
                        pass
                return {
                    "ok": True,
                    "outputPath": final_zip,
                    "outputSize": os.path.getsize(final_zip),
                    "engine": f"{len(indices)} sayfa (ZIP)",
                }
        finally:
            src_doc.close()

    # PDF -> DOCX / TXT / MD / HTML / TEX
    if src_ext == "pdf":
        if dst_fmt == "docx":
            engine_used = _pdf_to_docx(src, output_path)
            return {
                "ok": True,
                "outputPath": output_path,
                "outputSize": os.path.getsize(output_path),
                "engine": engine_used,
            }
        if dst_fmt in ("txt", "md", "html", "tex"):
            content = _pdf_to_text_formats(src, dst_fmt)
            Path(output_path).write_text(content, encoding="utf-8")
            return {
                "ok": True,
                "outputPath": output_path,
                "outputSize": os.path.getsize(output_path),
                "textPreview": content[:15000] if dst_fmt == "tex" else None,
            }

    # DOCX -> HTML / MD / TXT (PDF & Office targets fall through to office_engine for native Word COM)
    if src_ext == "docx":
        if dst_fmt == "html":
            body = _docx_to_html_body(src)
            Path(output_path).write_text(_wrap_html_doc(Path(src).stem, body), encoding="utf-8")
            return {"ok": True, "outputPath": output_path, "outputSize": os.path.getsize(output_path)}
        if dst_fmt in ("md", "txt"):
            txt = _docx_to_md_or_txt(src, dst_fmt)
            Path(output_path).write_text(txt, encoding="utf-8")
            return {"ok": True, "outputPath": output_path, "outputSize": os.path.getsize(output_path)}

    # Markdown / HTML / TXT / TEX conversions (Office targets fall through to office_engine)
    if src_ext in ("md", "markdown", "html", "htm", "txt", "tex"):
        raw = Path(src).read_text(encoding="utf-8-sig")
        if src_ext == "tex":
            if dst_fmt == "pdf":
                return action_latex_compile_doc({"source": raw, "outputPath": output_path})
            if dst_fmt == "html":
                Path(output_path).write_text(_tex_source_to_html(raw), encoding="utf-8")
                return {"ok": True, "outputPath": output_path, "outputSize": os.path.getsize(output_path)}
            if dst_fmt in ("txt", "md"):
                Path(output_path).write_text(_html_to_text(_tex_source_to_html(raw)), encoding="utf-8")
                return {"ok": True, "outputPath": output_path, "outputSize": os.path.getsize(output_path)}
            if dst_fmt in ("png", "jpg", "jpeg"):
                if office_engine is None:
                    return {"ok": False, "error": "Office motoru yüklenemedi."}
                dpi = max(72, min(400, int(req.get("dpi") or 180)))
                with tempfile.TemporaryDirectory() as tmpdir:
                    tmp_pdf = str(Path(tmpdir) / "tex.pdf")
                    cres = action_latex_compile_doc({"source": raw, "outputPath": tmp_pdf})
                    if not cres.get("ok") or not os.path.exists(tmp_pdf):
                        return {"ok": False, "error": cres.get("error") or "LaTeX derlenemedi."}
                    return office_engine._render_pdf_to_images(tmp_pdf, output_path, dst_fmt, dpi, "sayfa")
        if src_ext in ("md", "markdown") and dst_fmt in ("html", "pdf", "docx", "txt"):
            body = _markdown_to_html_body(raw)
            if dst_fmt == "html":
                Path(output_path).write_text(_wrap_html_doc(Path(src).stem, body), encoding="utf-8")
            elif dst_fmt == "pdf":
                _render_html_to_pdf(_wrap_html_doc(Path(src).stem, body), output_path)
            elif dst_fmt == "docx":
                _write_text_to_docx(raw, True, output_path)
            elif dst_fmt == "txt":
                Path(output_path).write_text(_html_to_text(body), encoding="utf-8")
            return {"ok": True, "outputPath": output_path, "outputSize": os.path.getsize(output_path)}

        if src_ext in ("html", "htm") and dst_fmt in ("pdf", "txt", "md", "docx"):
            if dst_fmt == "pdf":
                _render_html_to_pdf(raw, output_path)
            elif dst_fmt in ("txt", "md"):
                Path(output_path).write_text(_html_to_text(raw), encoding="utf-8")
            elif dst_fmt == "docx":
                _write_text_to_docx(_html_to_text(raw), False, output_path)
            return {"ok": True, "outputPath": output_path, "outputSize": os.path.getsize(output_path)}

        if src_ext == "txt" and dst_fmt in ("pdf", "html", "docx", "md"):
            if dst_fmt == "pdf":
                body = "".join(f"<p>{html.escape(ln)}</p>" if ln.strip() else "<br/>" for ln in raw.splitlines())
                _render_html_to_pdf(_wrap_html_doc(Path(src).stem, body), output_path)
            elif dst_fmt == "html":
                body = "".join(f"<p>{html.escape(ln)}</p>" if ln.strip() else "<br/>" for ln in raw.splitlines())
                Path(output_path).write_text(_wrap_html_doc(Path(src).stem, body), encoding="utf-8")
            elif dst_fmt == "docx":
                _write_text_to_docx(raw, False, output_path)
            elif dst_fmt == "md":
                Path(output_path).write_text(raw, encoding="utf-8")
            return {"ok": True, "outputPath": output_path, "outputSize": os.path.getsize(output_path)}

    # Tabular data formats: CSV / TSV / JSON / XML -> non-Office targets
    if src_ext in ("csv", "tsv", "json", "xml") and dst_fmt in ("csv", "tsv", "json", "xml", "md", "html", "pdf"):
        _tabular_convert(src, output_path, src_ext, dst_fmt)
        return {"ok": True, "outputPath": output_path, "outputSize": os.path.getsize(output_path)}

    # Office & OpenDocument dual-engine converter (Word/Excel/PowerPoint/Access/ODF/RTF/EML/MSG)
    if office_engine is not None and office_engine.can_handle(src_ext, dst_fmt, operation):
        return office_engine.convert_office(src, output_path, src_ext, dst_fmt, req)

    return {"ok": False, "error": f"Bu dönüşüm henüz desteklenmiyor: {src_ext} -> {dst_fmt}"}


# ---------------------------------------------------------------------------
# Action: pdf_inspect (Interactive On-PDF Visual & LaTeX Editor)
# ---------------------------------------------------------------------------
def _sample_bg_hex(pix, bbox, scale: float) -> str:
    try:
        x0, y0, x1, y1 = [int(round(v * scale)) for v in bbox]
        w, h = pix.width, pix.height
        pts = [
            (max(0, x0 - 2), max(0, y0 - 2)),
            (min(w - 1, x1 + 2), max(0, y0 - 2)),
            (max(0, x0 - 2), min(h - 1, y1 + 2)),
            (min(w - 1, x1 + 2), min(h - 1, y1 + 2)),
            (max(0, min(w - 1, (x0 + x1) // 2)), max(0, y0 - 2)),
        ]
        rs, gs, bs = [], [], []
        for px, py in pts:
            rgb = pix.pixel(px, py)
            rs.append(rgb[0])
            gs.append(rgb[1])
            bs.append(rgb[2])
        r = sorted(rs)[len(rs) // 2]
        g = sorted(gs)[len(gs) // 2]
        b = sorted(bs)[len(bs) // 2]
        if r > 244 and g > 244 and b > 244:
            return "#ffffff"
        return f"#{r:02x}{g:02x}{b:02x}"
    except Exception:
        return "#ffffff"


def action_pdf_inspect(req: dict) -> dict:
    if fitz is None:
        return {"ok": False, "error": "PyMuPDF yüklü değil."}
    pdf_path = req["pdfPath"]
    session_dir = Path(req["sessionDir"])
    dpi = max(72, min(240, int(req.get("dpi") or 144)))
    session_dir.mkdir(parents=True, exist_ok=True)
    scale = dpi / 72.0

    doc = fitz.open(pdf_path)
    pages_out = []
    try:
        for pno in range(len(doc)):
            page = doc[pno]
            pix = page.get_pixmap(dpi=dpi, alpha=False)
            img_name = f"page_{pno}.png"
            pix.save(str(session_dir / img_name))

            spans = []
            span_id = 0
            text_dict = page.get_text("dict")
            for blk in text_dict.get("blocks", []):
                if blk.get("type") != 0:
                    continue
                for ln in blk.get("lines", []):
                    # Group contiguous spans in the same line if they are very close & same style
                    raw_spans = [s for s in ln.get("spans", []) if s.get("text", "").strip()]
                    if not raw_spans:
                        continue
                    # Merge a line into editable segments (prefer whole line for easy editing when single style)
                    merged = []
                    for sp in raw_spans:
                        fam, bold, italic = classify_font(sp.get("font", ""), int(sp.get("flags", 0)))
                        col = int_color_to_hex(sp.get("color", 0))
                        sz = round(float(sp.get("size", 11.0)), 2)
                        bb = list(sp.get("bbox", [0, 0, 0, 0]))
                        org = list(sp.get("origin", [bb[0], bb[3]]))
                        sp_text = sp.get("text", "").replace("\xa0", " ")
                        if (
                            merged
                            and merged[-1]["family"] == fam
                            and merged[-1]["bold"] == bold
                            and merged[-1]["italic"] == italic
                            and merged[-1]["color"] == col
                            and abs(merged[-1]["fontSize"] - sz) < 0.8
                            and bb[0] - merged[-1]["bbox"][2] < sz * 1.1
                        ):
                            gap = bb[0] - merged[-1]["bbox"][2]
                            sep = " " if gap > sz * 0.16 and not merged[-1]["text"].endswith(" ") else ""
                            merged[-1]["text"] += sep + sp_text
                            merged[-1]["bbox"][2] = max(merged[-1]["bbox"][2], bb[2])
                            merged[-1]["bbox"][1] = min(merged[-1]["bbox"][1], bb[1])
                            merged[-1]["bbox"][3] = max(merged[-1]["bbox"][3], bb[3])
                        else:
                            merged.append({
                                "text": sp_text,
                                "bbox": [round(v, 2) for v in bb],
                                "origin": [round(v, 2) for v in org],
                                "fontSize": sz,
                                "fontName": sp.get("font", ""),
                                "family": fam,
                                "bold": bold,
                                "italic": italic,
                                "color": col,
                            })
                    for m in merged:
                        bg = _sample_bg_hex(pix, m["bbox"], scale)
                        spans.append({
                            "id": f"p{pno}_s{span_id}",
                            "text": m["text"],
                            "bbox": m["bbox"],
                            "origin": m["origin"],
                            "fontSize": m["fontSize"],
                            "fontName": m["fontName"],
                            "family": m["family"],
                            "bold": m["bold"],
                            "italic": m["italic"],
                            "color": m["color"],
                            "bgColor": bg,
                        })
                        span_id += 1

            pages_out.append({
                "pageIndex": pno,
                "widthPt": round(float(page.rect.width), 2),
                "heightPt": round(float(page.rect.height), 2),
                "widthPx": pix.width,
                "heightPx": pix.height,
                "imageFile": img_name,
                "spans": spans,
            })
    finally:
        doc.close()

    manifest = {
        "ok": True,
        "pageCount": len(pages_out),
        "dpi": dpi,
        "pages": pages_out,
    }
    (session_dir / "manifest.json").write_text(json.dumps(manifest, ensure_ascii=False, indent=2), encoding="utf-8")
    return manifest


# ---------------------------------------------------------------------------
# Action: pdf_apply_edits (True Vector PDF Redaction + Unicode + LaTeX Stamp)
# ---------------------------------------------------------------------------
def _insert_unicode_text(page, text: str, x: float, baseline_y: float, rect_box, family: str, bold: bool, italic: bool, fontsize: float, color_hex: str):
    font_path = find_font_file(family, bold, italic)
    font = fitz.Font(fontfile=font_path) if font_path else fitz.Font("helv")
    rgb = hex_to_rgb01(color_hex, (0, 0, 0))
    lines = text.splitlines() if "\n" in text else [text]
    tw = fitz.TextWriter(page.rect)
    y = baseline_y
    line_h = fontsize * 1.22
    for ln in lines:
        if ln:
            tw.append((x, y), ln, font=font, fontsize=fontsize)
        y += line_h
    tw.write_text(page, color=rgb)


def action_pdf_apply_edits(req: dict) -> dict:
    if fitz is None:
        return {"ok": False, "error": "PyMuPDF yüklü değil."}
    src_path = req["sourcePdfPath"]
    output_path = req["outputPdfPath"]
    ensure_parent(output_path)

    page_order = req.get("pageOrder") or []
    span_edits = req.get("spanEdits") or []
    annotations = req.get("annotations") or []

    src_doc = fitz.open(src_path)
    out_doc = fitz.open()
    try:
        if not page_order:
            page_order = [{"originalPageIndex": i, "rotationDelta": 0, "deleted": False} for i in range(len(src_doc))]

        orig_to_new_idx: dict[int, int] = {}
        for item in page_order:
            if item.get("deleted"):
                continue
            orig_idx = int(item["originalPageIndex"])
            if 0 <= orig_idx < len(src_doc):
                new_idx = len(out_doc)
                out_doc.insert_pdf(src_doc, from_page=orig_idx, to_page=orig_idx)
                rot_delta = int(item.get("rotationDelta") or 0)
                if rot_delta % 360 != 0:
                    p = out_doc[new_idx]
                    p.set_rotation((p.rotation + rot_delta) % 360)
                orig_to_new_idx[orig_idx] = new_idx

        if len(out_doc) == 0:
            return {"ok": False, "error": "Tüm sayfalar silindiği için PDF oluşturulamadı."}

        # Group edits by original page index
        edits_by_page: dict[int, list] = {}
        for ed in span_edits:
            pno = int(ed.get("pageIndex", 0))
            edits_by_page.setdefault(pno, []).append(ed)

        annots_by_page: dict[int, list] = {}
        for an in annotations:
            pno = int(an.get("pageIndex", 0))
            annots_by_page.setdefault(pno, []).append(an)

        for orig_idx, new_idx in orig_to_new_idx.items():
            page = out_doc[new_idx]

            # 1. Apply redactions for modified/deleted original spans FIRST
            p_edits = edits_by_page.get(orig_idx, [])
            if p_edits:
                for ed in p_edits:
                    bb = ed.get("origBbox") or [0, 0, 0, 0]
                    # Tiny vertical pad catches ascenders/descenders cleanly
                    rect = fitz.Rect(bb[0] - 0.6, bb[1] - 0.8, bb[2] + 0.6, bb[3] + 0.8)
                    fill = hex_to_rgb01(ed.get("bgColor") or "#ffffff", (1, 1, 1))
                    page.add_redact_annot(rect, fill=fill)
                page.apply_redactions(
                    images=fitz.PDF_REDACT_IMAGE_NONE,
                    graphics=fitz.PDF_REDACT_LINE_ART_NONE,
                )

                # Re-insert updated Unicode text on top
                for ed in p_edits:
                    new_text = ed.get("newText")
                    if not new_text:
                        continue
                    bb = ed.get("origBbox") or [0, 0, 100, 20]
                    origin = ed.get("origin")
                    fs = float(ed.get("fontSize") or 11.0)
                    bx = float(origin[0]) if origin and len(origin) >= 2 else float(bb[0])
                    by = float(origin[1]) if origin and len(origin) >= 2 else float(bb[3] - fs * 0.18)
                    _insert_unicode_text(
                        page,
                        new_text,
                        bx,
                        by,
                        fitz.Rect(bb),
                        ed.get("family") or "serif",
                        bool(ed.get("bold")),
                        bool(ed.get("italic")),
                        fs,
                        ed.get("color") or "#000000",
                    )

            # 2. Apply added annotations (whiteout, highlight, latex, text, image)
            for an in annots_by_page.get(orig_idx, []):
                atype = (an.get("type") or "").lower()
                x = float(an.get("x", 0))
                y = float(an.get("y", 0))
                w = max(4.0, float(an.get("w", 100)))
                h = max(4.0, float(an.get("h", 30)))
                rect = fitz.Rect(x, y, x + w, y + h)

                if atype == "whiteout":
                    fill = hex_to_rgb01(an.get("fillColor") or "#ffffff", (1, 1, 1))
                    page.draw_rect(rect, color=None, fill=fill)

                elif atype == "highlight":
                    fill = hex_to_rgb01(an.get("fillColor") or "#fde047", (1, 0.9, 0.2))
                    page.draw_rect(rect, color=None, fill=fill, fill_opacity=0.32)

                elif atype == "latex":
                    if an.get("maskBackground", True):
                        mask_col = hex_to_rgb01(an.get("bgColor") or "#ffffff", (1, 1, 1))
                        page.draw_rect(rect, color=None, fill=mask_col)
                    expr = an.get("latex") or ""
                    if expr.strip():
                        pdf_bytes = render_latex_to_bytes(
                            expr,
                            fmt="pdf",
                            fontsize=float(an.get("fontSize") or 18),
                            color=an.get("color") or "#000000",
                            dpi=300,
                        )
                        formula_doc = fitz.open("pdf", pdf_bytes)
                        try:
                            page.show_pdf_page(rect, formula_doc, 0, keep_proportion=True)
                        finally:
                            formula_doc.close()

                elif atype == "text":
                    if an.get("maskBackground"):
                        mask_col = hex_to_rgb01(an.get("bgColor") or "#ffffff", (1, 1, 1))
                        page.draw_rect(rect, color=None, fill=mask_col)
                    txt = an.get("text") or ""
                    if txt.strip():
                        fs = float(an.get("fontSize") or 12)
                        _insert_unicode_text(
                            page,
                            txt,
                            x + 2,
                            y + fs * 1.05,
                            rect,
                            an.get("family") or "serif",
                            bool(an.get("bold")),
                            bool(an.get("italic")),
                            fs,
                            an.get("color") or "#000000",
                        )

                elif atype == "image":
                    data_url = an.get("dataUrl") or ""
                    if "," in data_url:
                        b64_part = data_url.split(",", 1)[1]
                        img_bytes = base64.b64decode(b64_part)
                        page.insert_image(rect, stream=img_bytes, keep_proportion=True)

        out_doc.save(output_path, garbage=3, deflate=True)
    finally:
        src_doc.close()
        out_doc.close()

    return {
        "ok": True,
        "outputPath": output_path,
        "outputSize": os.path.getsize(output_path),
    }


# ---------------------------------------------------------------------------
# Action: latex_compile_doc (Offline .tex -> HTML preview + Vector PDF)
# ---------------------------------------------------------------------------
def _tex_inline_to_html(text: str, math_dpi: int = 180) -> str:
    tokens = {}

    def stash_math(m):
        key = f"@@IMATH{len(tokens)}@@"
        expr = m.group(1) if m.group(1) is not None else m.group(2)
        try:
            png = render_latex_to_bytes(expr, fmt="png", fontsize=12.5, color="#111827", dpi=math_dpi)
            b64 = base64.b64encode(png).decode("ascii")
            tokens[key] = f'<img src="data:image/png;base64,{b64}" style="vertical-align:-0.25em;height:1.35em;" alt="math"/>'
        except Exception:
            tokens[key] = f'<code>{html.escape(expr)}</code>'
        return key

    # Inline math: $...$ or \(...\)
    s = re.sub(r"\$([^$\n]+)\$|\\\((.+?)\\\)", stash_math, text)

    # Escape HTML safely
    s = html.escape(s)
    # Restore common LaTeX escapes
    s = s.replace(r"\%", "%").replace(r"\&", "&amp;").replace(r"\$", "$").replace(r"\#", "#").replace(r"\_", "_")
    s = s.replace(r"\\", "<br/>")
    s = s.replace("~", "&nbsp;")

    # Simple inline formatting commands (run twice for simple nesting)
    for _ in range(2):
        s = re.sub(r"\\textbf\{([^{}]*)\}", r"<strong>\1</strong>", s)
        s = re.sub(r"\\textit\{([^{}]*)\}", r"<em>\1</em>", s)
        s = re.sub(r"\\emph\{([^{}]*)\}", r"<em>\1</em>", s)
        s = re.sub(r"\\underline\{([^{}]*)\}", r"<u>\1</u>", s)
        s = re.sub(r"\\texttt\{([^{}]*)\}", r"<code>\1</code>", s)
        s = re.sub(r"\\textsuperscript\{([^{}]*)\}", r"<sup>\1</sup>", s)
        s = re.sub(r"\\textsubscript\{([^{}]*)\}", r"<sub>\1</sub>", s)

    for k, v in tokens.items():
        s = s.replace(k, v)
    return s


def _tex_source_to_html(source: str) -> str:
    # Remove LaTeX comments (unescaped %)
    cleaned_lines = []
    for ln in source.splitlines():
        m = re.search(r"(?<!\\)%", ln)
        cleaned_lines.append(ln[:m.start()] if m else ln)
    src = "\n".join(cleaned_lines)

    # Extract metadata from preamble
    def extract_cmd(cmd_name):
        m = re.search(r"\\" + cmd_name + r"\{([^{}]*(?:\{[^{}]*\}[^{}]*)*)\}", src)
        return m.group(1).strip() if m else ""

    title = extract_cmd("title")
    author = extract_cmd("author")
    date_val = extract_cmd("date")
    if date_val == r"\today":
        from datetime import datetime
        date_val = datetime.now().strftime("%d.%m.%Y")

    # Slice body between \begin{document} and \end{document} if present
    m_doc = re.search(r"\\begin\{document\}(.*)\\end\{document\}", src, re.DOTALL)
    body = m_doc.group(1) if m_doc else src

    # Extract display math & environments with placeholders
    blocks = {}
    eq_counter = 0

    def render_display_eq(expr: str, numbered: bool = False) -> str:
        nonlocal eq_counter
        try:
            png = render_latex_to_bytes(expr, fmt="png", fontsize=15.5, color="#111827", dpi=220)
            b64 = base64.b64encode(png).decode("ascii")
            img_html = f'<img src="data:image/png;base64,{b64}" style="max-width:92%;height:auto;" alt="equation"/>'
        except Exception:
            img_html = f'<code>{html.escape(expr)}</code>'
        if numbered:
            eq_counter += 1
            return f'<div class="tex-eq">{img_html}<span class="tex-eq-num">({eq_counter})</span></div>'
        return f'<div class="tex-eq">{img_html}</div>'

    def stash_block(tag_html: str) -> str:
        key = f"\n\n@@TEXBLOCK{len(blocks)}@@\n\n"
        blocks[f"@@TEXBLOCK{len(blocks)}@@"] = tag_html
        return key

    # equation / equation* / align / align* / gather*
    body = re.sub(
        r"\\begin\{(equation\*?|align\*?|gather\*?)\}(.*?)\\end\{\1\}",
        lambda m: stash_block(render_display_eq(m.group(2).strip(), numbered=m.group(1) in ("equation", "align"))),
        body,
        flags=re.DOTALL,
    )
    body = re.sub(
        r"\\\[(.*?)\\\]",
        lambda m: stash_block(render_display_eq(m.group(1).strip(), numbered=False)),
        body,
        flags=re.DOTALL,
    )
    body = re.sub(
        r"\$\$(.*?)\$\$",
        lambda m: stash_block(render_display_eq(m.group(1).strip(), numbered=False)),
        body,
        flags=re.DOTALL,
    )

    # abstract
    body = re.sub(
        r"\\begin\{abstract\}(.*?)\\end\{abstract\}",
        lambda m: stash_block(f'<div class="tex-abstract"><div class="tex-abstract-title">Özet</div><p>{_tex_inline_to_html(m.group(1).strip())}</p></div>'),
        body,
        flags=re.DOTALL,
    )

    # quote
    body = re.sub(
        r"\\begin\{quote\}(.*?)\\end\{quote\}",
        lambda m: stash_block(f'<blockquote>{_tex_inline_to_html(m.group(1).strip())}</blockquote>'),
        body,
        flags=re.DOTALL,
    )

    # tabular
    def convert_tabular(m):
        inner = m.group(2).strip()
        rows = [r.strip() for r in re.split(r"\\\\", inner) if r.strip()]
        tr_html = []
        for r_idx, row in enumerate(rows):
            row = re.sub(r"\\hline|\\toprule|\\midrule|\\bottomrule", "", row).strip()
            if not row:
                continue
            cells = [_tex_inline_to_html(c.strip()) for c in row.split("&")]
            tag = "th" if r_idx == 0 else "td"
            tr_html.append("<tr>" + "".join(f"<{tag}>{c}</{tag}>" for c in cells) + "</tr>")
        return stash_block("<table>" + "".join(tr_html) + "</table>")

    body = re.sub(r"\\begin\{tabular\}\{([^{}]*)\}(.*?)\\end\{tabular\}", convert_tabular, body, flags=re.DOTALL)

    # itemize / enumerate
    def convert_list(m):
        env = m.group(1)
        items = [it.strip() for it in re.split(r"\\item\s+", m.group(2)) if it.strip()]
        tag = "ol" if env == "enumerate" else "ul"
        li_html = "".join(f"<li>{_tex_inline_to_html(it)}</li>" for it in items)
        return stash_block(f"<{tag}>{li_html}</{tag}>")

    body = re.sub(r"\\begin\{(itemize|enumerate)\}(.*?)\\end\{\1\}", convert_list, body, flags=re.DOTALL)

    # Build title header if \maketitle is used
    title_block = ""
    if title:
        title_block += f'<h1 class="tex-title">{_tex_inline_to_html(title)}</h1>'
    if author:
        title_block += f'<div class="tex-author">{_tex_inline_to_html(author)}</div>'
    if date_val:
        title_block += f'<div class="tex-date">{_tex_inline_to_html(date_val)}</div>'
    body = body.replace(r"\maketitle", stash_block(title_block))
    body = body.replace(r"\newpage", stash_block('<div class="page-break"></div>'))
    body = body.replace(r"\clearpage", stash_block('<div class="page-break"></div>'))

    # Sections
    sec_num = [0, 0, 0]
    def repl_sec(m):
        lvl = m.group(1)
        star = m.group(2)
        caption = m.group(3).strip()
        if lvl == "section":
            if not star:
                sec_num[0] += 1
                sec_num[1] = 0
                sec_num[2] = 0
                prefix = f"{sec_num[0]}. "
            else:
                prefix = ""
            return stash_block(f"<h1>{prefix}{_tex_inline_to_html(caption)}</h1>")
        elif lvl == "subsection":
            if not star:
                sec_num[1] += 1
                sec_num[2] = 0
                prefix = f"{sec_num[0]}.{sec_num[1]}. "
            else:
                prefix = ""
            return stash_block(f"<h2>{prefix}{_tex_inline_to_html(caption)}</h2>")
        else:
            if not star:
                sec_num[2] += 1
                prefix = f"{sec_num[0]}.{sec_num[1]}.{sec_num[2]}. "
            else:
                prefix = ""
            return stash_block(f"<h3>{prefix}{_tex_inline_to_html(caption)}</h3>")

    body = re.sub(r"\\(section|subsection|subsubsection)(\*?)\{([^{}]*)\}", repl_sec, body)

    # Split remaining paragraphs on blank lines
    out_parts = []
    for chunk in re.split(r"\n\s*\n", body):
        c = chunk.strip()
        if not c:
            continue
        if c in blocks:
            out_parts.append(blocks[c])
        elif c.startswith("@@TEXBLOCK") and c.endswith("@@"):
            out_parts.append(blocks.get(c, ""))
        else:
            # Skip leftover layout commands
            c = re.sub(r"\\(centering|noindent|bigskip|medskip|smallskip|vspace\{[^}]*\}|hspace\{[^}]*\})", "", c).strip()
            if not c:
                continue
            out_parts.append(f"<p>{_tex_inline_to_html(c)}</p>")

    return _wrap_html_doc(title or "LaTeX Belgesi", "\n".join(out_parts))


def _parse_tex_log_errors(log_text: str) -> list[dict]:
    errors = []
    seen = set()
    for m in re.finditer(r"^(?:\./)?doc\.tex:(\d+):\s*(.+)$", log_text, flags=re.MULTILINE):
        ln = int(m.group(1))
        msg = m.group(2).strip()
        key = (ln, msg)
        if key not in seen:
            seen.add(key)
            errors.append({"line": ln, "message": msg})
        if len(errors) >= 20:
            return errors
    if not errors:
        lines = log_text.splitlines()
        for i, line in enumerate(lines):
            if line.startswith("! "):
                msg = line[2:].strip()
                ln = 1
                for j in range(i + 1, min(len(lines), i + 12)):
                    lm = re.match(r"l\.(\d+)", lines[j].strip())
                    if lm:
                        ln = int(lm.group(1))
                        break
                key = (ln, msg)
                if key not in seen:
                    seen.add(key)
                    errors.append({"line": ln, "message": msg})
                if len(errors) >= 20:
                    break
    return errors


def _find_aux_tool(name: str, tex_bin: str) -> str | None:
    found = shutil.which(name)
    if found:
        return found
    exe_name = f"{name}.exe" if os.name == "nt" else name
    cand = Path(tex_bin).parent / exe_name
    return str(cand) if cand.is_file() else None


def action_latex_compile_doc(req: dict) -> dict:
    source = req.get("source") or ""
    output_path = req.get("outputPath")
    preview_only = bool(req.get("previewOnly", False))
    bib_files = req.get("bibFiles") or []

    if not source.strip():
        return {"ok": False, "error": "LaTeX kaynak kodu boş."}

    html_preview = _tex_source_to_html(source)

    if preview_only or not output_path:
        return {"ok": True, "html": html_preview, "compiler": "builtin-cm"}

    ensure_parent(output_path)

    tex_kind, tex_bin = _find_tex()
    tex_errors = []
    compiler_note = None

    if tex_bin and tex_kind:
        with tempfile.TemporaryDirectory() as tmpdir:
            tmp_path = Path(tmpdir)
            tex_file = tmp_path / "doc.tex"
            tex_file.write_text(source, encoding="utf-8")

            for bf in bib_files:
                if not isinstance(bf, dict):
                    continue
                raw_name = Path(str(bf.get("name") or "")).name
                safe_name = re.sub(r"[^A-Za-z0-9._-]", "_", raw_name)
                if not safe_name.lower().endswith(".bib"):
                    continue
                (tmp_path / safe_name).write_text(str(bf.get("content") or ""), encoding="utf-8")

            passes = 0
            try:
                if tex_kind == "tectonic":
                    passes = 1
                    subprocess.run(
                        [tex_bin, "--keep-logs", "--keep-intermediates", "doc.tex"],
                        cwd=tmpdir,
                        stdout=subprocess.PIPE,
                        stderr=subprocess.PIPE,
                        timeout=180,
                    )
                else:
                    pass_args = [tex_bin, "-interaction=nonstopmode", "-halt-on-error", "-file-line-error", "doc.tex"]
                    passes = 1
                    subprocess.run(pass_args, cwd=tmpdir, stdout=subprocess.PIPE, stderr=subprocess.PIPE, timeout=60)

                    aux_path = tmp_path / "doc.aux"
                    aux_text = aux_path.read_text(encoding="utf-8", errors="replace") if aux_path.exists() else ""
                    log_path = tmp_path / "doc.log"
                    log_text = log_path.read_text(encoding="utf-8", errors="replace") if log_path.exists() else ""

                    needs_bib = ("\\citation" in aux_text and "\\bibdata" in aux_text)
                    has_biblatex = "\\addbibresource" in source
                    if needs_bib:
                        bibtex_bin = _find_aux_tool("bibtex", tex_bin)
                        if bibtex_bin:
                            subprocess.run([bibtex_bin, "doc"], cwd=tmpdir, stdout=subprocess.PIPE, stderr=subprocess.PIPE, timeout=60)
                    elif has_biblatex:
                        biber_bin = _find_aux_tool("biber", tex_bin)
                        if biber_bin:
                            needs_bib = True
                            subprocess.run([biber_bin, "doc"], cwd=tmpdir, stdout=subprocess.PIPE, stderr=subprocess.PIPE, timeout=60)

                    needs_rerun = (
                        needs_bib
                        or bool(re.search(r"\\(ref|pageref|eqref|autoref|cite|tableofcontents|listoffigures|listoftables)\b", source))
                        or ("Rerun to get" in log_text)
                    )
                    if needs_rerun:
                        passes = 2
                        subprocess.run(pass_args, cwd=tmpdir, stdout=subprocess.PIPE, stderr=subprocess.PIPE, timeout=60)
                        log_text = log_path.read_text(encoding="utf-8", errors="replace") if log_path.exists() else ""
                        if needs_bib or ("Rerun to get" in log_text):
                            passes = 3
                            subprocess.run(pass_args, cwd=tmpdir, stdout=subprocess.PIPE, stderr=subprocess.PIPE, timeout=60)

                compiled = tmp_path / "doc.pdf"
                if compiled.exists() and compiled.stat().st_size > 200:
                    shutil.copyfile(str(compiled), output_path)
                    return {
                        "ok": True,
                        "outputPath": output_path,
                        "outputSize": os.path.getsize(output_path),
                        "html": html_preview,
                        "compiler": Path(tex_bin).name,
                        "passes": passes,
                    }

                log_path = tmp_path / "doc.log"
                if log_path.exists():
                    tex_errors = _parse_tex_log_errors(log_path.read_text(encoding="utf-8", errors="replace"))
                compiler_note = f"{tex_kind} derleme hatası verdi; yerleşik derleyici kullanıldı"
            except Exception as ex:
                compiler_note = f"{tex_kind} derleme hatası verdi; yerleşik derleyici kullanıldı ({ex})"

    # Built-in 100% offline Computer Modern + PyMuPDF Story PDF compiler
    _render_html_to_pdf(html_preview, output_path)
    res = {
        "ok": True,
        "outputPath": output_path,
        "outputSize": os.path.getsize(output_path),
        "html": html_preview,
        "compiler": "builtin-cm",
    }
    if tex_errors:
        res["texErrors"] = tex_errors
    if compiler_note:
        res["compilerNote"] = compiler_note
    return res


# ---------------------------------------------------------------------------
# Entrypoint
# ---------------------------------------------------------------------------
ACTIONS = {
    "health": action_health,
    "image_process": action_image_process,
    "doc_convert": action_doc_convert,
    "latex_preview": action_latex_preview,
    "pdf_inspect": action_pdf_inspect,
    "pdf_apply_edits": action_pdf_apply_edits,
    "latex_compile_doc": action_latex_compile_doc,
}


def serve():
    out = sys.stdout
    sys.stdout = sys.stderr
    try:
        sys.stdin.reconfigure(encoding="utf-8")
    except Exception:
        pass
    try:
        out.reconfigure(encoding="utf-8")
    except Exception:
        pass

    for line in sys.stdin:
        raw = line.strip()
        if not raw:
            continue
        try:
            req = json.loads(raw)
            action = req.get("action")
            handler = ACTIONS.get(action)
            if not handler:
                result = {"ok": False, "error": f"Bilinmeyen işlem: {action}"}
            else:
                result = handler(req)
        except Exception as ex:
            result = {
                "ok": False,
                "error": str(ex),
                "trace": traceback.format_exc(),
            }
        finally:
            if plt is not None:
                try:
                    plt.close("all")
                except Exception:
                    pass

        out.write(json.dumps(result, ensure_ascii=True) + "\n")
        out.flush()


def main():
    parser = argparse.ArgumentParser(description="Medya & Belge Stüdyosu Python Engine")
    parser.add_argument("--serve", action="store_true")
    parser.add_argument("--request")
    parser.add_argument("--response")
    args = parser.parse_args()

    if args.serve:
        serve()
        return

    if not args.request or not args.response:
        parser.error("--serve veya --request ve --response parametreleri gerekli.")

    res_path = Path(args.response)
    try:
        req = json.loads(Path(args.request).read_text(encoding="utf-8-sig"))
        action = req.get("action")
        handler = ACTIONS.get(action)
        if not handler:
            result = {"ok": False, "error": f"Bilinmeyen işlem: {action}"}
        else:
            result = handler(req)
    except Exception as ex:
        result = {
            "ok": False,
            "error": str(ex),
            "trace": traceback.format_exc(),
        }

    ensure_parent(str(res_path))
    res_path.write_text(json.dumps(result, ensure_ascii=False), encoding="utf-8")


if __name__ == "__main__":
    main()
