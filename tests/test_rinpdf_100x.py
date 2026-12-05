#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Comprehensive Unit & Integration Test Suite for RinPDF Pro v5.2.3 (100x Verification).
Compatible with both standard library `python -m unittest` (zero extra CI deps) and `pytest`.
"""

import base64
import io
import os
import pathlib
import re
import subprocess
import sys
import tempfile
import unittest

ROOT_DIR = pathlib.Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT_DIR / "src"))

import rinpdf_app as app_mod  # noqa: E402
import pymupdf as fitz  # noqa: E402

app_mod._SUPPRESS_RECENT_FILES = True


class RinPDF100xTestSuite(unittest.TestCase):
    def setUp(self):
        self.client = app_mod.app.test_client()
        self.tmpdir = tempfile.TemporaryDirectory()
        self.tmp_path = pathlib.Path(self.tmpdir.name)
        self.opened_doc_ids = []

    def tearDown(self):
        for did in list(self.opened_doc_ids):
            try:
                self.client.post(f"/api/doc/{did}/close")
            except Exception:
                pass
        self.tmpdir.cleanup()

    def _make_sample_pdf(self, filename: str = "Hop_Dong_Mau.pdf", pages: int = 3) -> pathlib.Path:
        p = self.tmp_path / filename
        doc = fitz.open()
        vn_font = app_mod.get_vietnamese_font_path(bold=False)
        for i in range(pages):
            pg = doc.new_page(width=595.28, height=841.89)
            fn = "helv"
            if vn_font:
                pg.insert_font(fontname="vn_t", fontfile=vn_font)
                fn = "vn_t"
            pg.insert_text(fitz.Point(56, 72), f"CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM - Trang {i + 1}", fontname=fn, fontsize=14)
            pg.insert_text(fitz.Point(56, 110), f"Mã bí mật cần bảo vệ: SECRET_CCCD_07509500{i + 1}", fontname=fn, fontsize=12)
            pg.insert_text(fitz.Point(56, 145), "Hạng mục\tĐơn vị\tThành tiền\nCải tạo trụ sở\tGói\t1.250.000.000", fontname=fn, fontsize=11)
        doc.save(p)
        doc.close()
        return p

    def _open_pdf_in_session(self, pdf_path: pathlib.Path) -> dict:
        with open(pdf_path, "rb") as f:
            resp = self.client.post(
                "/api/doc/open",
                data={"file": (f, pdf_path.name)},
                content_type="multipart/form-data",
            )
        self.assertEqual(resp.status_code, 200)
        d = resp.get_json()
        self.assertTrue(d.get("success"), msg=str(d))
        self.opened_doc_ids.append(d["doc_id"])
        return d

    def test_01_mutations_return_updated_doc_and_support_undo_redo(self):
        pdf_p = self._make_sample_pdf("Test_Undo_All.pdf", pages=2)
        info = self._open_pdf_in_session(pdf_p)
        did = info["doc_id"]

        # 1. Bookmarks add + delete
        r_bm = self.client.post(f"/api/doc/{did}/bookmarks", json={"action": "add", "title": "Chương 1: Tổng quan", "page": 1, "level": 1}).get_json()
        self.assertTrue(r_bm["success"])
        self.assertEqual(len(r_bm["toc"]), 1)
        self.assertGreaterEqual(r_bm["history_undo_count"], 1)

        # 2. Attachments add + undo
        r_att = self.client.post(
            f"/api/doc/{did}/attachments",
            data={"action": "add", "file": (io.BytesIO(b"du toan chi tiet"), "du_toan.csv")},
            content_type="multipart/form-data",
        ).get_json()
        self.assertTrue(r_att["success"])
        self.assertEqual(len(r_att["attachments"]), 1)
        self.assertEqual(r_att["history_undo_count"], r_bm["history_undo_count"] + 1)

        # 3. Background, Watermark, Header/Footer all return full updated_doc
        r_bg = self.client.post(f"/api/doc/{did}/apply_background", json={"color": "#FEF9C3", "opacity": 0.25}).get_json()
        self.assertTrue(r_bg["success"])
        self.assertEqual(r_bg["page_count"], 2)
        self.assertIn("history_undo_count", r_bg)

        r_wm = self.client.post(f"/api/doc/{did}/apply_watermark", data={"text": "BẢN LƯU NỘI BỘ", "color": "#DC2626"}).get_json()
        self.assertTrue(r_wm["success"])
        self.assertEqual(r_wm["page_count"], 2)
        self.assertGreater(r_wm["history_undo_count"], r_bg["history_undo_count"])

        r_hf = self.client.post(f"/api/doc/{did}/apply_header_footer", json={"header_text": "UBND TỈNH ĐỒNG NAI", "footer_text": "Lưu hành nội bộ", "add_page_num": True}).get_json()
        self.assertTrue(r_hf["success"])
        self.assertEqual(r_hf["page_count"], 2)

        # 4. Metadata update + undo restores previous metadata!
        r_meta = self.client.post(f"/api/doc/{did}/update_meta", json={"title": "Tiêu đề Mới 100x", "author": "Tiến Phạm"}).get_json()
        self.assertTrue(r_meta["success"])
        self.assertEqual(r_meta["metadata"]["title"], "Tiêu đề Mới 100x")

        r_undo = self.client.post(f"/api/doc/{did}/history_undo").get_json()
        self.assertTrue(r_undo["success"])
        self.assertNotEqual(r_undo["metadata"].get("title"), "Tiêu đề Mới 100x")

        r_redo = self.client.post(f"/api/doc/{did}/history_redo").get_json()
        self.assertTrue(r_redo["success"])
        self.assertEqual(r_redo["metadata"].get("title"), "Tiêu đề Mới 100x")

    def test_02_draw_shapes_vn_underline_save_edits_and_print_booklet_parity(self):
        pdf_p = self._make_sample_pdf("Test_Shapes_Print.pdf", pages=3)
        info = self._open_pdf_in_session(pdf_p)
        did = info["doc_id"]

        tiny_png = "data:image/png;base64," + base64.b64encode(
            base64.b64decode("iVBORw0KGgoAAAANSUhEUgAAAAIAAAACCAYAAABytg0kAAAAEElEQVR4nGP8z8Dwn4EIAAAwSwL9uV5z0wAAAABJRU5ErkJggg==")
        ).decode("ascii")

        anns = {
            "0": [
                {"type": "draw", "points": [[0.12, 0.18], [0.28, 0.22], [0.35, 0.19]], "color": "#DC2626", "width": 2.5},
                {"type": "arrow_shape", "x1": 0.12, "y1": 0.28, "x2": 0.45, "y2": 0.32, "color": "#2563EB", "width": 2.5},
                {"type": "line_shape", "x1": 0.12, "y1": 0.36, "x2": 0.45, "y2": 0.36, "color": "#16A34A", "width": 2.0},
                {"type": "rect_shape", "x": 0.12, "y": 0.40, "w": 0.30, "h": 0.08, "color": "#9333EA", "width": 2.0},
                {"type": "oval_shape", "x": 0.50, "y": 0.40, "w": 0.22, "h": 0.08, "color": "#EA580C", "width": 2.0},
                {"type": "free", "points": [[0.5, 0.18], [0.65, 0.21]], "color": "#111827", "width": 1.5},
                {"type": "stamp", "text": "ĐÃ PHÊ DUYỆT", "sub": "Ngày 02/12/2026", "color": "#DC2626", "x": 0.55, "y": 0.55, "w": 0.32, "h": 0.09},
                {"type": "text", "x": 0.12, "y": 0.68, "text": "Phê duyệt Quyết định số 100/QĐ-UBND — Đồng Nai", "fontFamily": "Times New Roman", "fontSize": 14, "bold": True, "italic": True, "underline": True, "color": "#1D4ED8"},
                {"type": "signature", "src": tiny_png, "x": 0.60, "y": 0.75, "w": 0.24, "h": 0.10},
            ]
        }

        # Test Print Export (Booklet + Markup + Deleted Page 2)
        pr_res = self.client.post(
            f"/api/doc/{did}/print_job",
            json={
                "printer": "In qua trình duyệt (PDF)",
                "paper_size": "F4",
                "layout": "booklet",
                "comments_mode": "markup",
                "footer_stamp": True,
                "export_print_pdf": True,
                "annotations": anns,
                "deleted_pages": [2],
            },
        ).get_json()
        self.assertTrue(pr_res.get("success"), msg=str(pr_res))
        pr_file = pathlib.Path(pr_res["saved_path"])
        try:
            self.assertTrue(pr_file.exists())
            with fitz.open(pr_file) as pdoc:
                # Booklet pads 2 kept pages to 4 slots -> 2 sheet sides (front + back of 1 folded sheet)
                self.assertEqual(len(pdoc), 2)
        finally:
            pr_file.unlink(missing_ok=True)

        # Test Save Edits with deleted page 2 -> resulting PDF has 2 pages and contains our Vietnamese annotation text!
        out_saved = self.tmp_path / "Saved_Edited_Output.pdf"
        sv_res = self.client.post(
            f"/api/doc/{did}/save_edits",
            json={
                "annotations": anns,
                "deleted_pages": [2],
                "save_in_place": False,
                "target_path": str(out_saved),
            },
        ).get_json()
        self.assertTrue(sv_res.get("success"), msg=str(sv_res))
        self.assertEqual(sv_res["updated_doc"]["page_count"], 2)
        with fitz.open(out_saved) as sdoc:
            self.assertEqual(len(sdoc), 2)
            p0_txt = re.sub(r"\s+", " ", sdoc[0].get_text("text").replace("\xad", "-")).strip()
            self.assertIn("Quyết định số 100/QĐ-UBND", p0_txt)
            self.assertIn("ĐÃ PHÊ DUYỆT", p0_txt)

    def test_03_true_redaction_destroys_secret_keywords(self):
        pdf_p = self._make_sample_pdf("Test_Redact.pdf", pages=2)
        info = self._open_pdf_in_session(pdf_p)
        did = info["doc_id"]

        red_res = self.client.post(
            f"/api/doc/{did}/redact",
            json={"mode": "keywords", "keywords": "SECRET_CCCD_075095001, SECRET_CCCD_075095002", "color": "#000000"},
        ).get_json()
        self.assertTrue(red_res.get("success"), msg=str(red_res))

        session_pdf = pathlib.Path(app_mod.OPEN_DOCS[did]["path"])
        with fitz.open(session_pdf) as rdoc:
            full_txt = re.sub(r"\s+", " ", "\n".join(pg.get_text("text") for pg in rdoc).replace("\xad", "-")).strip()
            self.assertNotIn("SECRET_CCCD_075095001", full_txt)
            self.assertNotIn("SECRET_CCCD_075095002", full_txt)
            self.assertIn("VIỆT NAM", full_txt)

    def test_04_tricky_apostrophe_filename_open_by_path_and_notebook_markdown_import(self):
        tricky_pdf = self._make_sample_pdf("Hồ sơ Tien's (2026) [Bản chuẩn].pdf", pages=1)
        r_open = self.client.post("/api/doc/open_path", json={"path": str(tricky_pdf)}).get_json()
        self.assertTrue(r_open.get("success"), msg=str(r_open))
        self.opened_doc_ids.append(r_open["doc_id"])
        self.assertIn("Tien's", r_open["filename"])

        # Test NotebookLM Markdown paste -> DOCX & XLSX
        md_sample = "# BÁO CÁO NGHIỆM THU\n\n| STT | Nội dung | Giá trị |\n|---|---|---|\n| 1 | Hạng mục A | 500.000.000 |\n"
        for fmt in ("docx", "xlsx"):
            r_nb = self.client.post(
                "/api/notebook/import_markdown",
                json={"markdown": md_sample, "format": fmt, "title": "NghiemThu_100x"},
            ).get_json()
            self.assertTrue(r_nb.get("success"), msg=str(r_nb))
            sp = pathlib.Path(r_nb["saved_path"])
            try:
                self.assertTrue(sp.exists() and sp.stat().st_size > 500)
            finally:
                sp.unlink(missing_ok=True)

    def test_05_zero_undefined_js_functions_in_html_template(self):
        html = app_mod.HTML_TEMPLATE
        scripts = "\n".join(re.findall(r"<script[^>]*>(.*?)</script>", html, re.S))
        defined = set(re.findall(r"(?:async\s+)?function\s+([A-Za-z_$][A-Za-z0-9_$]*)", scripts))
        defined |= set(re.findall(r"(?:const|let|var)\s+([A-Za-z_$][A-Za-z0-9_$]*)\s*=", scripts))
        defined |= set(re.findall(r"window\.([A-Za-z_$][A-Za-z0-9_$]*)\s*=", scripts))
        builtins = {
            "alert", "confirm", "prompt", "setTimeout", "clearTimeout", "setInterval", "clearInterval",
            "fetch", "encodeURIComponent", "decodeURIComponent", "parseInt", "parseFloat", "Number",
            "String", "Boolean", "Array", "Object", "Set", "Map", "Math", "Date", "JSON", "Promise",
            "Image", "FileReader", "FormData", "URL", "Blob", "Error", "RegExp", "requestAnimationFrame",
            "cancelAnimationFrame", "getComputedStyle", "eval", "isNaN", "isFinite", "btoa", "atob",
            "AbortController", "TextEncoder", "TextDecoder", "Uint8Array", "DataTransfer", "Event",
            "MouseEvent", "KeyboardEvent", "CustomEvent",
        }
        css_kw = {"var", "rgba", "rgb", "calc", "min", "max", "clamp", "translate", "translateX", "translateY", "scale", "rotate", "grayscale", "brightness", "opacity", "contrast", "url"}
        js_kw = {"if", "for", "while", "return", "catch", "function", "switch", "typeof", "await", "new", "throw", "async", "resolve", "reject"}

        # Check inline HTML handlers
        for attr in re.findall(r'\bon(?:click|change|input|dblclick|keydown|keyup|submit|mousedown|mouseup)\s*=\s*"([^"]+)"', html):
            for fn in re.findall(r"(?<![.\w$])([A-Za-z_$][A-Za-z0-9_$]*)\s*\(", attr):
                if fn not in builtins and fn not in css_kw and fn not in js_kw:
                    self.assertIn(fn, defined, f"Undefined inline handler function: {fn}")

        # Check script body calls
        # Single-pass tokenizer: comments, template literals and quoted strings are consumed in source order,
        # so quotes inside comments (or "//" inside strings) can no longer desynchronise the scanner.
        _tok = re.compile(
            r"//[^\n]*"                      # line comment
            r"|/\*.*?\*/"                    # block comment
            r"|`(?:\\.|[^`\\])*`"            # template literal
            r"|\"(?:\\.|[^\"\\\n])*\""        # double-quoted string (single line)
            r"|'(?:\\.|[^'\\\n])*'",          # single-quoted string (single line)
            re.S,
        )
        clean_js = _tok.sub(lambda mm: "" if mm.group(0).startswith("/") else '""', scripts)
        # Also extract simple ${fnCall(...)} expressions from template literals before full check
        interp_exprs = "\n".join(re.findall(r"\$\{([A-Za-z_$][A-Za-z0-9_$]*\s*\([^}]*\))\}", scripts))
        for m in re.finditer(r"(?<![.\w$])([A-Za-z_$][A-Za-z0-9_$]*)\s*\(", clean_js + "\n" + interp_exprs):
            fn = m.group(1)
            if fn not in builtins and fn not in css_kw and fn not in js_kw:
                self.assertIn(fn, defined, f"Undefined JS function called in <script>: {fn}")


    def test_06_pdf_compression_never_inflates_and_direct_text_edit(self):
        compact_pdf = self._make_sample_pdf("Test_Compact.pdf", pages=2)
        orig_compact_sz = compact_pdf.stat().st_size
        info_c = self._open_pdf_in_session(compact_pdf)
        did_c = info_c["doc_id"]
        for lvl in ("low", "medium", "high"):
            r_cmp = self.client.post(f"/api/doc/{did_c}/compress_doc", json={"level": lvl}).get_json()
            self.assertTrue(r_cmp.get("success"), msg=str(r_cmp))
            out_p = pathlib.Path(r_cmp["saved_path"])
            try:
                self.assertTrue(out_p.exists())
                self.assertLessEqual(out_p.stat().st_size, orig_compact_sz, f"Compression ({lvl}) inflated compact PDF!")
            finally:
                out_p.unlink(missing_ok=True)

        if app_mod.HAS_PIL:
            img_pdf = self.tmp_path / "Test_Heavy_Image.pdf"
            from PIL import Image as PilImg
            raw_im = PilImg.new("RGB", (1800, 2400), (245, 245, 245))
            for y in range(100, 2200, 40):
                for x in range(100, 1700, 4):
                    raw_im.putpixel((x, y), (30, 30, 35))
            png_buf = io.BytesIO()
            raw_im.save(png_buf, format="PNG")
            d_im = fitz.open()
            pg_im = d_im.new_page(width=595, height=842)
            pg_im.insert_image(pg_im.rect, stream=png_buf.getvalue())
            d_im.save(img_pdf)
            d_im.close()
            orig_img_sz = img_pdf.stat().st_size
            info_im = self._open_pdf_in_session(img_pdf)
            r_cmp_im = self.client.post(f"/api/doc/{info_im['doc_id']}/compress_doc", json={"level": "medium"}).get_json()
            self.assertTrue(r_cmp_im.get("success"), msg=str(r_cmp_im))
            out_im = pathlib.Path(r_cmp_im["saved_path"])
            try:
                self.assertLessEqual(out_im.stat().st_size, orig_img_sz)
            finally:
                out_im.unlink(missing_ok=True)

        r_insp = self.client.post(f"/api/doc/{did_c}/inspect_text_at", json={"page_idx": 0, "nx": 0.20, "ny": 0.085}).get_json()
        self.assertTrue(r_insp.get("success") and r_insp.get("found"), msg=str(r_insp))
        self.assertEqual(r_insp.get("source_mode"), "native")
        self.assertIn("VIỆT NAM", re.sub(r"\s+", " ", r_insp.get("text", "")))
        r_ed = self.client.post(
            f"/api/doc/{did_c}/apply_direct_text_edit",
            json={
                "page_idx": 0,
                "bbox_norm": r_insp["bbox_norm"],
                "text": "CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM - ĐÃ SỬA",
                "font_family": r_insp["font_family"],
                "font_size": r_insp["font_size"],
                "bold": True,
                "italic": False,
                "underline": False,
                "color": r_insp["color"],
                "bg_color": r_insp["bg_color"],
                "source_mode": "native",
            },
        ).get_json()
        self.assertTrue(r_ed.get("success"), msg=str(r_ed))
        with fitz.open(app_mod.OPEN_DOCS[did_c]["path"]) as ed_doc:
            ed_txt = re.sub(r"\s+", " ", ed_doc[0].get_text("text").replace("\xad", "-"))
            self.assertIn("ĐÃ SỬA", ed_txt)
        r_undo = self.client.post(f"/api/doc/{did_c}/history_undo").get_json()
        self.assertTrue(r_undo.get("success"))

        self.assertTrue(app_mod._resolve_safe_output_dir("Z:\\NonExistent_RinPDF_Drive_999\\Out").exists())
        self.assertEqual(
            app_mod._parse_sha256sums_for_asset("0123456789abcdef" * 4 + "  Setup_RinPDF_Pro_v5.2.3.exe\n", "Setup_RinPDF_Pro_v5.2.3.exe"),
            "0123456789abcdef" * 4,
        )


if __name__ == "__main__":
    unittest.main()
