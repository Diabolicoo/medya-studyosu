import base64
import json
import os
import subprocess
import sys
import tempfile
import unittest
import zipfile
from pathlib import Path

ENGINE_DIR = Path(__file__).resolve().parent.parent
PROJECT_ROOT = ENGINE_DIR.parent
if str(ENGINE_DIR) not in sys.path:
    sys.path.insert(0, str(ENGINE_DIR))

import doc_engine  # noqa: E402
import fitz  # noqa: E402
from docx import Document as DocxDocument  # noqa: E402
from openpyxl import Workbook  # noqa: E402
from PIL import Image, ImageDraw  # noqa: E402
from pptx import Presentation  # noqa: E402


def _make_sample_pdf(path: Path, page_count: int = 3, with_image: bool = False) -> None:
    doc = fitz.open()
    try:
        for i in range(page_count):
            page = doc.new_page(width=595, height=842)
            page.insert_text((72, 90), f"Medya Studyosu PDF Sayfa {i + 1}", fontsize=16)
            page.insert_text((72, 130), "Ornek metin: Turkce test icerigi.", fontsize=12)
            if with_image and i == 0:
                img = Image.new("RGB", (600, 400), color=(40, 110, 190))
                draw = ImageDraw.Draw(img)
                draw.rectangle([40, 40, 560, 360], outline=(255, 220, 80), width=8)
                draw.ellipse([200, 100, 400, 300], fill=(230, 80, 70))
                img_path = path.parent / "_tmp_embed.png"
                img.save(img_path, format="PNG")
                try:
                    page.insert_image(fitz.Rect(72, 180, 472, 446), filename=str(img_path))
                finally:
                    if img_path.exists():
                        img_path.unlink()
        doc.save(str(path))
    finally:
        doc.close()


def _make_sample_docx(path: Path) -> None:
    d = DocxDocument()
    d.add_heading("Hafta 4 Mühendislik Raporu", level=1)
    d.add_paragraph("Türkçe karakter testi: ğüşıöçĞÜŞİÖÇ")
    tbl = d.add_table(rows=2, cols=2)
    tbl.cell(0, 0).text = "Ürün"
    tbl.cell(0, 1).text = "Adet"
    tbl.cell(1, 0).text = "Kalem"
    tbl.cell(1, 1).text = "42"
    d.save(str(path))


def _make_sample_xlsx(path: Path) -> None:
    wb = Workbook()
    ws = wb.active
    ws.title = "Satislar"
    ws.append(["Şehir", "Adet", "Tutar"])
    ws.append(["İstanbul", 15, 1250.5])
    ws.append(["İzmir", 8, 640.25])
    wb.save(str(path))


def _make_sample_pptx(path: Path) -> None:
    prs = Presentation()
    slide = prs.slides.add_slide(prs.slide_layouts[1])
    slide.shapes.title.text = "Giriş Slaytı"
    tf = slide.placeholders[1].text_frame
    tf.text = "Türkçe içerik: ğüşıöçĞÜŞİÖÇ"
    p = tf.add_paragraph()
    p.text = "İkinci madde"
    prs.save(str(path))


class DocAndOfficeEngineTests(unittest.TestCase):
    def setUp(self) -> None:
        self._tmp = tempfile.TemporaryDirectory(prefix="medya_py_test_")
        self.tmp = Path(self._tmp.name)

    def tearDown(self) -> None:
        self._tmp.cleanup()

    def test_01_health_and_cli_protocol(self) -> None:
        health = doc_engine.action_health({})
        self.assertTrue(health.get("ok"), health)
        self.assertIsNotNone(health.get("pymupdf"))
        self.assertIsNotNone(health.get("pillow"))
        self.assertIsNotNone(health.get("docx"))

        req_file = self.tmp / "req.json"
        res_file = self.tmp / "res.json"
        req_file.write_text(json.dumps({"action": "health"}), encoding="utf-8")
        proc = subprocess.run(
            [sys.executable, str(ENGINE_DIR / "doc_engine.py"), "--request", str(req_file), "--response", str(res_file)],
            capture_output=True,
            text=True,
            encoding="utf-8",
            timeout=30,
        )
        self.assertEqual(proc.returncode, 0, proc.stderr)
        self.assertTrue(res_file.exists())
        data = json.loads(res_file.read_text(encoding="utf-8"))
        self.assertTrue(data.get("ok"))

    def test_02_tabular_data_conversions_turkish(self) -> None:
        csv_in = self.tmp / "veri.csv"
        csv_in.write_text("Sehir,Adet,Not\nİstanbul,12,Şişli\nAnkara,7,Çankaya\n", encoding="utf-8-sig")

        for fmt in ("tsv", "json", "xml", "md", "html", "pdf"):
            out_path = self.tmp / f"veri_out.{fmt}"
            res = doc_engine.action_doc_convert({
                "inputs": [str(csv_in)],
                "outputPath": str(out_path),
                "targetFormat": fmt,
            })
            self.assertTrue(res.get("ok"), f"csv->{fmt} failed: {res}")
            self.assertTrue(out_path.exists() and out_path.stat().st_size > 0)
            if fmt == "json":
                parsed = json.loads(out_path.read_text(encoding="utf-8"))
                self.assertEqual(len(parsed), 2)
                self.assertEqual(parsed[0]["Sehir"], "İstanbul")
            elif fmt == "pdf":
                with fitz.open(str(out_path)) as pdf:
                    self.assertGreaterEqual(len(pdf), 1)
                    txt = "".join(p.get_text() for p in pdf)
                    self.assertIn("İstanbul", txt)

    def test_03_word_and_text_conversions_pure_python(self) -> None:
        docx_in = self.tmp / "rapor.docx"
        _make_sample_docx(docx_in)

        for fmt in ("rtf", "odt", "html", "md", "txt", "tex", "pdf"):
            out_path = self.tmp / f"rapor_out.{fmt}"
            res = doc_engine.action_doc_convert({
                "inputs": [str(docx_in)],
                "outputPath": str(out_path),
                "targetFormat": fmt,
            })
            self.assertTrue(res.get("ok"), f"docx->{fmt} failed: {res}")
            self.assertTrue(out_path.exists() and out_path.stat().st_size > 0)
            if fmt == "txt":
                self.assertIn("ğüşıöçĞÜŞİÖÇ", out_path.read_text(encoding="utf-8"))
            elif fmt == "pdf":
                with fitz.open(str(out_path)) as pdf:
                    self.assertGreaterEqual(len(pdf), 1)
                    txt = "".join(p.get_text() for p in pdf)
                    self.assertIn("ğüşıöç", txt)

        md_in = self.tmp / "not.md"
        md_in.write_text("# Başlık\n\n- Madde 1\n- Türkçe: ğüşıöç\n", encoding="utf-8")
        md_docx = self.tmp / "not_out.docx"
        res_md = doc_engine.action_doc_convert({
            "inputs": [str(md_in)],
            "outputPath": str(md_docx),
            "targetFormat": "docx",
        })
        self.assertTrue(res_md.get("ok"), res_md)
        back = DocxDocument(str(md_docx))
        self.assertIn("Başlık", "\n".join(p.text for p in back.paragraphs))

    def test_04_excel_and_pptx_conversions_pure_python(self) -> None:
        xlsx_in = self.tmp / "tablo.xlsx"
        _make_sample_xlsx(xlsx_in)
        for fmt in ("xls", "ods", "csv", "tsv", "json", "xml", "pdf"):
            out_path = self.tmp / f"tablo_out.{fmt}"
            res = doc_engine.action_doc_convert({
                "inputs": [str(xlsx_in)],
                "outputPath": str(out_path),
                "targetFormat": fmt,
            })
            self.assertTrue(res.get("ok"), f"xlsx->{fmt} failed: {res}")
            self.assertTrue(out_path.exists() and out_path.stat().st_size > 0)

        pptx_in = self.tmp / "sunum.pptx"
        _make_sample_pptx(pptx_in)
        for fmt in ("odp", "pdf", "docx", "md", "txt"):
            out_path = self.tmp / f"sunum_out.{fmt}"
            res = doc_engine.action_doc_convert({
                "inputs": [str(pptx_in)],
                "outputPath": str(out_path),
                "targetFormat": fmt,
            })
            self.assertTrue(res.get("ok"), f"pptx->{fmt} failed: {res}")
            self.assertTrue(out_path.exists() and out_path.stat().st_size > 0)

    def test_05_pdf_protect_unlock_merge_split_stamp_metadata_compress(self) -> None:
        pdf_img = self.tmp / "sample_img.pdf"
        _make_sample_pdf(pdf_img, page_count=3, with_image=True)
        pdf_plain = self.tmp / "sample_plain.pdf"
        _make_sample_pdf(pdf_plain, page_count=2, with_image=False)

        # Protect & Unlock
        enc = self.tmp / "enc.pdf"
        res_prot = doc_engine.action_doc_convert({
            "inputs": [str(pdf_img)],
            "outputPath": str(enc),
            "operation": "pdf_protect",
            "password": "sifre123",
        })
        self.assertTrue(res_prot.get("ok"), res_prot)
        with fitz.open(str(enc)) as d:
            self.assertTrue(d.needs_pass)

        bad_unlock = doc_engine.action_doc_convert({
            "inputs": [str(enc)],
            "outputPath": str(self.tmp / "bad_dec.pdf"),
            "operation": "pdf_unlock",
            "password": "yanlis",
        })
        self.assertFalse(bad_unlock.get("ok"))

        dec = self.tmp / "dec.pdf"
        res_unl = doc_engine.action_doc_convert({
            "inputs": [str(enc)],
            "outputPath": str(dec),
            "operation": "pdf_unlock",
            "password": "sifre123",
        })
        self.assertTrue(res_unl.get("ok"), res_unl)
        with fitz.open(str(dec)) as d:
            self.assertFalse(d.needs_pass)
            self.assertEqual(len(d), 3)

        # Merge
        merged = self.tmp / "merged.pdf"
        res_merge = doc_engine.action_doc_convert({
            "inputs": [str(pdf_img), str(pdf_plain)],
            "outputPath": str(merged),
            "operation": "pdf_merge",
        })
        self.assertTrue(res_merge.get("ok"), res_merge)
        with fitz.open(str(merged)) as d:
            self.assertEqual(len(d), 5)

        # Split
        splitted = self.tmp / "split.pdf"
        res_split = doc_engine.action_doc_convert({
            "inputs": [str(merged)],
            "outputPath": str(splitted),
            "operation": "pdf_split",
            "pageRange": "1-2",
        })
        self.assertTrue(res_split.get("ok"), res_split)
        with fitz.open(str(splitted)) as d:
            self.assertEqual(len(d), 2)

        # Stamp
        stamped = self.tmp / "stamped.pdf"
        res_stamp = doc_engine.action_doc_convert({
            "inputs": [str(pdf_plain)],
            "outputPath": str(stamped),
            "operation": "pdf_stamp",
            "numberPages": True,
            "numberFormat": "{n}/{total}",
            "headerText": "Üst Bilgi",
            "footerText": "Alt Bilgi",
            "watermarkText": "TASLAK",
        })
        self.assertTrue(res_stamp.get("ok"), res_stamp)
        with fitz.open(str(stamped)) as d:
            txt0 = d[0].get_text().replace("\xa0", " ")
            self.assertIn("1/2", txt0)
            self.assertIn("Üst Bilgi", txt0)

        # Metadata set & clear
        meta_pdf = self.tmp / "meta.pdf"
        res_meta = doc_engine.action_doc_convert({
            "inputs": [str(pdf_plain)],
            "outputPath": str(meta_pdf),
            "operation": "pdf_metadata",
            "metaTitle": "Türkçe Başlık",
            "metaAuthor": "Medya Stüdyosu",
        })
        self.assertTrue(res_meta.get("ok"), res_meta)
        with fitz.open(str(meta_pdf)) as d:
            self.assertEqual(d.metadata.get("title"), "Türkçe Başlık")
            self.assertEqual(d.metadata.get("author"), "Medya Stüdyosu")

        cleared_pdf = self.tmp / "cleared.pdf"
        res_clr = doc_engine.action_doc_convert({
            "inputs": [str(meta_pdf)],
            "outputPath": str(cleared_pdf),
            "operation": "pdf_metadata",
            "clearMetadata": True,
        })
        self.assertTrue(res_clr.get("ok"), res_clr)
        with fitz.open(str(cleared_pdf)) as d:
            self.assertFalse(d.metadata.get("title"))

        # Compress (low / balanced / max)
        for mode in ("low", "balanced", "max"):
            comp_pdf = self.tmp / f"comp_{mode}.pdf"
            res_comp = doc_engine.action_doc_convert({
                "inputs": [str(pdf_img)],
                "outputPath": str(comp_pdf),
                "operation": "pdf_compress",
                "compressMode": mode,
            })
            self.assertTrue(res_comp.get("ok"), f"compress {mode}: {res_comp}")
            with fitz.open(str(comp_pdf)) as d:
                self.assertEqual(len(d), 3)

        # Extract images (positive & negative)
        img_zip = self.tmp / "extracted_imgs.zip"
        res_ext = doc_engine.action_doc_convert({
            "inputs": [str(pdf_img)],
            "outputPath": str(img_zip),
            "operation": "pdf_extract_images",
        })
        self.assertTrue(res_ext.get("ok"), res_ext)
        with zipfile.ZipFile(str(img_zip), "r") as zf:
            self.assertGreaterEqual(len(zf.namelist()), 1)

        no_img_zip = self.tmp / "no_imgs.zip"
        res_no_ext = doc_engine.action_doc_convert({
            "inputs": [str(pdf_plain)],
            "outputPath": str(no_img_zip),
            "operation": "pdf_extract_images",
        })
        self.assertFalse(res_no_ext.get("ok"))

    def test_06_pdf_inspect_apply_edits_and_to_images(self) -> None:
        src_pdf = self.tmp / "inspect_src.pdf"
        _make_sample_pdf(src_pdf, page_count=2, with_image=False)

        session_dir = self.tmp / "pdf_session"
        insp = doc_engine.action_pdf_inspect({"pdfPath": str(src_pdf), "sessionDir": str(session_dir)})
        self.assertTrue(insp.get("ok"), insp)
        self.assertEqual(len(insp.get("pages", [])), 2)

        edited = self.tmp / "edited.pdf"
        res_edit = doc_engine.action_pdf_apply_edits({
            "sourcePdfPath": str(src_pdf),
            "outputPdfPath": str(edited),
            "pageOrder": [
                {"originalPageIndex": 0, "rotationDelta": 90, "deleted": False},
                {"originalPageIndex": 1, "rotationDelta": 0, "deleted": True},
            ],
            "annotations": [
                {
                    "pageIndex": 0,
                    "type": "text",
                    "x": 72,
                    "y": 200,
                    "width": 200,
                    "height": 30,
                    "text": "Türkçe Not",
                    "fontSize": 12,
                }
            ],
        })
        self.assertTrue(res_edit.get("ok"), res_edit)
        with fitz.open(str(edited)) as d:
            self.assertEqual(len(d), 1)
            self.assertIn("Türkçe Not", d[0].get_text().replace("\xa0", " "))

        pages_zip = self.tmp / "pages.zip"
        res_imgs = doc_engine.action_doc_convert({
            "inputs": [str(src_pdf)],
            "outputPath": str(pages_zip),
            "operation": "pdf_to_images",
            "targetFormat": "png",
            "dpi": 96,
        })
        self.assertTrue(res_imgs.get("ok"), res_imgs)
        with zipfile.ZipFile(str(pages_zip), "r") as zf:
            self.assertEqual(len(zf.namelist()), 2)

    def test_07_latex_preview_and_compile_doc(self) -> None:
        prev = doc_engine.action_latex_preview({"latex": r"\int_0^\infty e^{-x^2} dx = \frac{\sqrt{\pi}}{2}"})
        self.assertTrue(prev.get("ok"), prev)
        data_url = prev["dataUrl"]
        self.assertTrue(data_url.startswith("data:image/png;base64,"))
        img_bytes = base64.b64decode(data_url.split(",", 1)[1])
        self.assertTrue(img_bytes.startswith(b"\x89PNG"))

        tex_src = r"""\documentclass{article}
\title{Türkçe LaTeX Test}
\begin{document}
\section{Giriş}
Bu bir çevrimdışı Türkçe test belgesidir: ğüşıöçĞÜŞİÖÇ.
\[ E = mc^2 \]
\end{document}
"""
        prev_only = doc_engine.action_latex_compile_doc({"source": tex_src, "previewOnly": True})
        self.assertTrue(prev_only.get("ok"), prev_only)
        self.assertIn("ğüşıöçĞÜŞİÖÇ", prev_only.get("html", ""))

        out_pdf = self.tmp / "latex_out.pdf"
        res_pdf = doc_engine.action_latex_compile_doc({"source": tex_src, "outputPath": str(out_pdf)})
        self.assertTrue(res_pdf.get("ok"), res_pdf)
        self.assertTrue(out_pdf.exists() and out_pdf.stat().st_size > 1000)
        with fitz.open(str(out_pdf)) as d:
            self.assertGreaterEqual(len(d), 1)
            self.assertIn("ğüşıöç", d[0].get_text())

        empty_res = doc_engine.action_latex_compile_doc({"source": "   ", "outputPath": str(self.tmp / "e.pdf")})
        self.assertFalse(empty_res.get("ok"))

    def test_08_negative_inputs_and_unknown_action(self) -> None:
        self.assertFalse(doc_engine.action_doc_convert({"inputs": [], "outputPath": str(self.tmp / "x.pdf")}).get("ok"))

        pdf = self.tmp / "neg.pdf"
        _make_sample_pdf(pdf, page_count=1, with_image=False)

        self.assertFalse(doc_engine.action_doc_convert({
            "inputs": [str(pdf)],
            "outputPath": str(self.tmp / "np.pdf"),
            "operation": "pdf_protect",
            "password": "",
        }).get("ok"))

        self.assertFalse(doc_engine.action_doc_convert({
            "inputs": [str(pdf)],
            "outputPath": str(self.tmp / "ns.pdf"),
            "operation": "pdf_stamp",
        }).get("ok"))

        req_file = self.tmp / "bad_req.json"
        res_file = self.tmp / "bad_res.json"
        req_file.write_text(json.dumps({"action": "olmayan_islem"}), encoding="utf-8")
        proc = subprocess.run(
            [sys.executable, str(ENGINE_DIR / "doc_engine.py"), "--request", str(req_file), "--response", str(res_file)],
            capture_output=True,
            text=True,
            encoding="utf-8",
            timeout=30,
        )
        self.assertEqual(proc.returncode, 0, proc.stderr)
        data = json.loads(res_file.read_text(encoding="utf-8"))
        self.assertFalse(data.get("ok"))


if __name__ == "__main__":
    unittest.main()
