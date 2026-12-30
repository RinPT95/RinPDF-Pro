#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Comprehensive Unit & Integration Test Suite for RinPDF Pro v5.6.0 (2026 Prismatic Liquid Glass UI/UX & 100x Verification).
Compatible with both standard library `python -m unittest` (zero extra CI deps) and `pytest`.
"""

import base64
import io
import pathlib
import re
import sys
import tempfile
import time
import unicodedata
import unittest
import warnings

ROOT_DIR = pathlib.Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT_DIR / "src"))

import rinpdf_app as app_mod  # noqa: E402
import pymupdf as fitz  # noqa: E402

app_mod._SUPPRESS_RECENT_FILES = True


class RinPDF100xTestSuite(unittest.TestCase):
    def setUp(self):
        # Werkzeug test client tự spool multipart > 500KB ra TemporaryFile nội bộ và không đóng lại (chỉ xảy ra trong
        # môi trường kiểm thử, không phải lỗi của RinPDF) → ẩn cảnh báo ResourceWarning nhiễu này cho log kiểm thử sạch.
        warnings.filterwarnings("ignore", message=r"unclosed file <_io\.FileIO", category=ResourceWarning)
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
            "MouseEvent", "KeyboardEvent", "CustomEvent", "WeakMap", "WeakSet", "MutationObserver",
            "IntersectionObserver", "ResizeObserver", "ClipboardItem",
        }
        css_kw = {"var", "rgba", "rgb", "calc", "min", "max", "clamp", "translate", "translateX", "translateY", "scale", "rotate", "grayscale", "brightness", "opacity", "contrast", "url"}
        js_kw = {"if", "for", "while", "return", "catch", "function", "switch", "typeof", "await", "new", "throw", "async", "resolve", "reject"}

        # Check inline HTML handlers (including contextmenu / hover handlers)
        for attr in re.findall(r'\bon(?:click|change|input|dblclick|keydown|keyup|submit|mousedown|mouseup|contextmenu|mouseenter|mouseleave)\s*=\s*"([^"]+)"', html):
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
            app_mod._parse_sha256sums_for_asset("0123456789abcdef" * 4 + "  Setup_RinPDF_Pro_v5.4.2.exe\n", "Setup_RinPDF_Pro_v5.4.2.exe"),
            "0123456789abcdef" * 4,
        )

    def test_07_2026_brand_logo_vn_encoding_autosync_tray_and_batch_queue(self):
        # 1. Vietnamese multi-encoding auto-detection & NFC synchronization (NFD, VNI-Windows, TCVN3 .VnTime)
        nfd_src = unicodedata.normalize("NFD", "Cộng hòa Xã hội Chủ nghĩa Việt Nam — Độc lập")
        self.assertEqual(app_mod.detect_vietnamese_encoding(nfd_src), "unicode_nfd")
        self.assertEqual(app_mod.normalize_vietnamese_text(nfd_src), "Cộng hòa Xã hội Chủ nghĩa Việt Nam — Độc lập")

        vni_src = "Coäng hoøa Xaõ hoäi Chuû nghóa Vieät Nam"
        self.assertEqual(app_mod.detect_vietnamese_encoding(vni_src), "vni")
        self.assertEqual(app_mod.normalize_vietnamese_text(vni_src), "Cộng hòa Xã hội Chủ nghĩa Việt Nam")

        tcvn_src = "Céng hßa x· héi chñ nghÜa ViÖt Nam"
        self.assertEqual(app_mod.detect_vietnamese_encoding(tcvn_src, font_hint=".VnTime"), "tcvn3")
        self.assertEqual(app_mod.normalize_vietnamese_text(tcvn_src), "Cộng hòa xã hội chủ nghĩa Việt Nam")

        # Must NEVER corrupt valid Unicode NFC Vietnamese (acute/grave Latin-1 subset) or Latin-1/English strings
        for clean_nfc in (
            "Báo cáo",
            "Chính sách giá vé",
            "Báo cáo dự án",
            "Señor",
            "Résumé café",
            "Standard English PDF Report 2026",
        ):
            self.assertEqual(app_mod.detect_vietnamese_encoding(clean_nfc), "unicode_nfc", f"False-positive encoding on {clean_nfc!r}")
            self.assertEqual(app_mod.normalize_vietnamese_text(clean_nfc), clean_nfc, f"Corrupted valid NFC string {clean_nfc!r}")

        r_vn = self.client.post("/api/text/normalize_vn", json={"text": vni_src}).get_json()
        self.assertTrue(r_vn.get("success"))
        self.assertEqual(r_vn.get("encoding"), "vni")
        self.assertEqual(r_vn.get("text"), "Cộng hòa Xã hội Chủ nghĩa Việt Nam")

        # Verify /api/status telemetry exposes synchronized RAM/cache keys
        st_sys = self.client.get("/api/status").get_json()
        tel = st_sys.get("telemetry") or {}
        self.assertGreater(tel.get("ram_mb", 0), 0)
        self.assertEqual(tel.get("ram_mb"), tel.get("process_ram_mb"))
        self.assertIn("cache_ram_mb", tel)

        # 2. Extracted RGBA Squircle Brand Logo (512x512, transparent corners, zero white background/text)
        r_logo = self.client.get("/api/brand/logo.png")
        try:
            self.assertEqual(r_logo.status_code, 200)
            self.assertEqual(r_logo.mimetype, "image/png")
            if app_mod.HAS_PIL:
                from PIL import Image as PilImg
                im = PilImg.open(io.BytesIO(r_logo.data))
                self.assertEqual(im.mode, "RGBA")
                self.assertEqual(im.size, (512, 512))
                for cx, cy in ((2, 2), (509, 2), (2, 509), (509, 509)):
                    self.assertEqual(im.getpixel((cx, cy))[3], 0, f"Corner ({cx},{cy}) is not transparent!")
                self.assertEqual(im.getpixel((256, 256))[3], 255)
        finally:
            r_logo.close()

        r_ico = self.client.get("/favicon.ico")
        try:
            self.assertEqual(r_ico.status_code, 200)
            self.assertGreater(len(r_ico.data), 1000)
        finally:
            r_ico.close()

        # 3. Standalone System Tray Mini Bento Flyout endpoint (/tray)
        r_tray = self.client.get("/tray")
        self.assertEqual(r_tray.status_code, 200)
        self.assertIn("tray-standalone", r_tray.get_data(as_text=True))

        # 4. Shared Background Batch Queue (enqueue -> status -> done -> pause/resume/clear_done)
        sample_q = self._make_sample_pdf("Queue_Compress_Test.pdf", pages=1)
        with open(sample_q, "rb") as qf:
            r_enq = self.client.post(
                "/api/queue/enqueue",
                data={"action": "compress", "files": (qf, sample_q.name)},
                content_type="multipart/form-data",
            ).get_json()
        self.assertTrue(r_enq.get("success"), msg=str(r_enq))
        qid = r_enq["enqueued_ids"][0]
        saved_q_out = None
        for _ in range(40):
            st = self.client.get("/api/queue/status").get_json()
            hit = next((it for it in st.get("items", []) if it["job_id"] == qid), None)
            if hit and hit["status"] in ("done", "error"):
                self.assertEqual(hit["status"], "done", msg=str(hit))
                saved_q_out = hit.get("saved_path")
                break
            time.sleep(0.1)
        self.assertIsNotNone(saved_q_out, "Batch queue job did not complete in time")
        if saved_q_out:
            pathlib.Path(saved_q_out).unlink(missing_ok=True)
        r_p = self.client.post("/api/queue/control", json={"cmd": "pause"}).get_json()
        self.assertTrue(r_p["paused"])
        r_r = self.client.post("/api/queue/control", json={"cmd": "resume"}).get_json()
        self.assertFalse(r_r["paused"])
        self.client.post("/api/queue/control", json={"cmd": "clear_done"})

        # 5. 96 MB RAM-bounded page cache eviction invariant (both multi-item and single >96MB item)
        app_mod._invalidate_doc_caches("ram_cap_probe")
        big_chunk = b"x" * (36 * 1024 * 1024)  # 36 MB
        oversized_chunk = b"y" * (100 * 1024 * 1024)  # 100 MB (> 96 MB cap)
        try:
            app_mod._cache_put_page_bytes(("ram_cap_probe", 99, 150, 0), oversized_chunk)
            self.assertLessEqual(app_mod.PAGE_RENDER_CACHE_BYTES, app_mod.PAGE_CACHE_MAX_BYTES)
            for idx in range(4):  # 4 * 36 MB = 144 MB > 96 MB cap -> must evict oldest
                app_mod._cache_put_page_bytes(("ram_cap_probe", idx, 150, 0), big_chunk)
            self.assertLessEqual(app_mod.PAGE_RENDER_CACHE_BYTES, app_mod.PAGE_CACHE_MAX_BYTES)
        finally:
            app_mod._invalidate_doc_caches("ram_cap_probe")

        # 6. 2026 UI/UX Design System & 16 3D Glass SVG icons + zero broken <use> refs + concise update label
        html = app_mod.HTML_TEMPLATE
        for tok in ("--bg-base: #0B0E14;", "--bg-surface-1: #131822;", "--bg-surface-2: #1B2230;", "--bg-surface-3: #242D3E;", "--text-primary: #E6EDF3;"):
            self.assertTrue(tok in html, f"Missing 2026 CSS token: {tok}")
        self.assertTrue("Cập nhật phần mềm" in html)
        defined_symbols = set(re.findall(r'<symbol\s+id="(ic3d-[^"]+)"', html))
        expected_16 = {
            "ic3d-viewer", "ic3d-word", "ic3d-excel", "ic3d-ocr", "ic3d-merge", "ic3d-split",
            "ic3d-organize", "ic3d-compress", "ic3d-sign", "ic3d-protect", "ic3d-watermark",
            "ic3d-dropzone", "ic3d-queue", "ic3d-engine", "ic3d-folder", "ic3d-edit",
        }
        self.assertEqual(defined_symbols, expected_16)
        used_symbols = set(re.findall(r'<use\s+href="#(ic3d-[^"]+)"', html))
        self.assertTrue(used_symbols.issubset(defined_symbols), f"Broken 3D SVG <use> refs: {used_symbols - defined_symbols}")

    def test_08_v540_folder_picker_result_save_as_update_cleanup_and_viewer_invariants(self):
        # 1. Folder picker endpoint (/api/win/choose_folder with direct_path)
        custom_out = self.tmp_path / "ThuMuc_LuuKhac_v540"
        prev_out = app_mod.CONFIG.get("output_dir")
        try:
            r_dir = self.client.post(
                "/api/win/choose_folder",
                json={"direct_path": str(custom_out), "apply_now": True},
            ).get_json()
            self.assertTrue(r_dir.get("success"), msg=str(r_dir))
            self.assertTrue(pathlib.Path(r_dir["path"]).is_dir())
        finally:
            if prev_out is not None:
                app_mod.CONFIG["output_dir"] = prev_out

        # 2. Compress result + Save As elsewhere (/api/result/<file_id>/save_as)
        pdf_p = self._make_sample_pdf("Test_SaveAs_Result.pdf", pages=1)
        info = self._open_pdf_in_session(pdf_p)
        r_cmp = self.client.post(f"/api/doc/{info['doc_id']}/compress_doc", json={"level": "low"}).get_json()
        self.assertTrue(r_cmp.get("success"), msg=str(r_cmp))
        fid = r_cmp["file_id"]
        orig_saved = pathlib.Path(r_cmp["saved_path"])
        save_elsewhere = self.tmp_path / "NoiLuuKhac" / "HopDong_NenNhe_Custom"
        try:
            r_sa = self.client.post(
                f"/api/result/{fid}/save_as",
                json={"target_path": str(save_elsewhere), "default_name": "HopDong.pdf"},
            ).get_json()
            self.assertTrue(r_sa.get("success"), msg=str(r_sa))
            dst_saved = pathlib.Path(r_sa["saved_path"])
            self.assertEqual(dst_saved.suffix.lower(), ".pdf")
            self.assertTrue(dst_saved.is_file() and dst_saved.stat().st_size > 100)
            dst_saved.unlink(missing_ok=True)
        finally:
            orig_saved.unlink(missing_ok=True)

        # 3. Old update cleanup endpoint (/api/app/cleanup_old_updates)
        upd_dir = app_mod.TEMP_WORK_DIR / "updates"
        upd_dir.mkdir(parents=True, exist_ok=True)
        dummy_old = upd_dir / "Setup_RinPDF_Pro_v5.3.0_dummy.exe"
        dummy_old.write_bytes(b"OLD_SETUP" * 4096)
        r_cln = self.client.post("/api/app/cleanup_old_updates", json={"force": True}).get_json()
        self.assertTrue(r_cln.get("success"), msg=str(r_cln))
        self.assertFalse(dummy_old.exists())
        self.assertGreaterEqual(r_cln.get("removed_count", 0), 1)

        # 4. v5.6.0 Prismatic Liquid Glass UI, DWM TitleBar/Fullscreen, 2000% Vector ROI Zoom, 21-Version Concise Changelog & Repo invariants
        self.assertEqual(app_mod.APP_VERSION, "5.6.0 Pro")
        self.assertEqual(app_mod.GITHUB_REPO, "RinPDF-Pro")
        self.assertEqual(len(app_mod.APP_CHANGELOG), 21)
        self.assertEqual(app_mod.APP_CHANGELOG[0]["version"], "v5.6.0 Pro")
        self.assertEqual(app_mod.APP_CHANGELOG[-1]["version"], "v1.0.0 Pro")
        self.assertIn("v3.9.0 Pro", [c["version"] for c in app_mod.APP_CHANGELOG])
        html = app_mod.HTML_TEMPLATE
        self.assertIn("--lg-blur-primary:", html)
        self.assertIn("--lg-blur-elevated:", html)
        self.assertIn("--lg-refract-inset:", html)
        self.assertIn("--lg-spring:", html)
        self.assertNotIn("PDF Engine · CPU/OCR", html)
        self.assertNotIn("PDF Engine · 2026", html)
        self.assertIn('id="sefEngineMode">RinPDF<', html)
        self.assertIn('id="vm_continuous"', html)
        self.assertIn('id="vm_two"', html)
        self.assertIn('id="vm_multi"', html)
        self.assertIn('id="rbv_multi"', html)
        # Mục "Một trang" & "Bốn trang" cũ đã thay bằng Cuộn, Hai trang, Đa trang (4/6/8/10/12 trang)
        self.assertNotIn('id="vm_single"', html)
        self.assertNotIn('id="rbv_single"', html)
        self.assertNotIn('id="vm_four"', html)
        self.assertNotIn('id="rbv_four"', html)
        self.assertIn("MULTI_PAGE_OPTIONS = [4, 6, 8, 10, 12]", html)
        self.assertIn('id="aboutAppBrandTitle"', html)
        self.assertIn("function deskewSinglePageQuick(", html)
        self.assertIn('id="btnCadWheelZoom"', html)
        self.assertIn("MAX_PDF_ZOOM = 20.0", html)
        self.assertIn("function toggleCadWheelZoomMode(", html)
        self.assertIn("_stagePanState", html)
        self.assertIn('<option value="6">600%</option>', html)
        self.assertIn('<option value="15">1500%</option>', html)
        self.assertIn('<option value="20">2000%</option>', html)
        self.assertIn('id="btnCollapseRightThumbs"', html)
        self.assertIn('id="rightThumbsExpandTab"', html)
        self.assertIn('class="tf-present-card"', html)
        self.assertIn('id="presentInkCanvas"', html)
        self.assertIn('id="appRibbon"', html)
        self.assertIn('id="ribbonTabs"', html)
        self.assertIn('id="btnRibbonHome"', html)
        self.assertIn('id="btnRibbonPin"', html)
        self.assertIn('id="btnRibbonFlyPin"', html)
        self.assertIn('class="sb-sys-tray"', html)
        self.assertIn('id="docTabsStrip"', html)
        self.assertIn('<option value="1.3">130%</option>', html)
        self.assertNotIn("In kèm chú thích &amp; đánh dấu", html)
        self.assertNotIn('id="realtimeEnginesBody"', html)
        self.assertNotIn("Động cơ lõi xử lý Realtime", html)
        self.assertIn("Ban QLDAĐTXDCTNN - TP.ĐN", html)
        self.assertIn('id="rightThumbsPanel"', html)
        self.assertIn('id="ocrInlineQuickBar"', html)

        # 5. Tự động quy đổi KB -> MB & chuẩn hóa tên tệp khoảng trống (không dấu '_') + 39 động cơ chạy ngầm + bảo mật Host/Origin + API v5.5.1
        self.assertEqual(app_mod.format_file_size_kb(512.0), "512 KB")
        self.assertEqual(app_mod.format_file_size_kb(1023.8), "1 MB")
        self.assertEqual(app_mod.format_file_size_kb(85634.0), "83.63 MB")
        self.assertEqual(app_mod.format_file_size_kb(2048.0), "2 MB")
        self.assertEqual(app_mod.safe_filename("Ho_so_1_DaSua.pdf"), "Ho so 1 DaSua.pdf")
        self.assertNotIn("_", app_mod.unique_output_path("Bao_cao_test_compressed.pdf").name)
        st_res = self.client.get("/api/status").get_json()
        self.assertIn("is_native_webview", st_res)
        self.assertGreaterEqual(len(st_res.get("engines") or {}), 39)
        r_th = self.client.post("/api/win/theme", json={"theme": "dark", "is_dark": True}).get_json()
        self.assertTrue(r_th.get("success") and r_th.get("is_dark") is True)
        r_fs = self.client.post("/api/win/fullscreen", json={"action": "status"}).get_json()
        self.assertTrue("native" in r_fs and "on" in r_fs, msg=str(r_fs))
        self.assertEqual(self.client.get("/api/status", headers={"Host": "evil.example.com"}).status_code, 403)
        self.assertEqual(self.client.post("/api/system/gc_cleanup", headers={"Origin": "https://evil.example.com"}).status_code, 403)

        # 6. 1-Click Windows .bat scripts auto-discover & auto-provision Python 3.11 + run regression locks
        repo_root = pathlib.Path(__file__).resolve().parent.parent
        ps_helper = (repo_root / "tools" / "ensure_python.ps1").read_text(encoding="utf-8")
        self.assertIn("api.nuget.org/v3-flatcontainer/python/3.11.9/python.3.11.9.nupkg", ps_helper)
        self.assertIn("WindowsApps", ps_helper)
        for bat_name in ("CHAY_THU_RINPDF_1CLICK.bat", "BUILD_SETUP_1CLICK.bat", "BUILD_PORTABLE_EXE.bat"):
            bat_txt = (repo_root / bat_name).read_text(encoding="utf-8-sig")
            self.assertIn("v5.6.0", bat_txt, msg=bat_name)
            self.assertIn(r"tools\ensure_python.ps1", bat_txt, msg=bat_name)
            self.assertNotIn("where python", bat_txt, msg=bat_name)

    def test_09_v540_auto_deskew_presentation_and_language(self):
        # 1. Nắn thẳng trang vector nghiêng 3° -> bù chính xác, giữ lớp chữ & khổ giấy
        p = self.tmp_path / "Trang_Nghieng.pdf"
        doc = fitz.open()
        pg = doc.new_page(width=595.28, height=841.89)
        lines = "\n".join(f"Line of sample text number {i} RinPDF deskew check" for i in range(28))
        pg.insert_textbox(fitz.Rect(50, 60, 545, 800), lines, fontsize=11, fontname="helv",
                          morph=(fitz.Point(297.64, 420.95), fitz.Matrix(3)))
        # Trang 2: ảnh scan nghiêng -2°
        src = fitz.open()
        sp = src.new_page(width=595.28, height=841.89)
        sp.insert_textbox(fitz.Rect(50, 60, 545, 800), lines, fontsize=11, fontname="helv")
        pix = sp.get_pixmap(dpi=120)
        from PIL import Image
        im = Image.frombytes("RGB", [pix.width, pix.height], pix.samples).rotate(-2, fillcolor=(255, 255, 255), resample=Image.BICUBIC)
        buf = io.BytesIO()
        im.save(buf, "JPEG", quality=88)
        pg2 = doc.new_page(width=595.28, height=841.89)
        pg2.insert_image(pg2.rect, stream=buf.getvalue())
        doc.save(p)
        doc.close()
        src.close()
        with fitz.open(p) as chk:
            a0, _ = app_mod.estimate_page_skew_deg(chk[0])
            a1, _ = app_mod.estimate_page_skew_deg(chk[1])
        self.assertAlmostEqual(abs(a0), 3.0, delta=0.25)
        self.assertAlmostEqual(abs(a1), 2.0, delta=0.25)

        d = self._open_pdf_in_session(p)
        r = self.client.post(f"/api/doc/{d['doc_id']}/auto_deskew", json={"pages": "all"}).get_json()
        self.assertTrue(r.get("success"), msg=str(r))
        self.assertTrue(r.get("changed"))
        self.assertEqual(sum(1 for x in r["reports"] if x["applied"]), 2)
        with fitz.open(app_mod.OPEN_DOCS[d["doc_id"]]["path"]) as out:
            for page in out:
                self.assertLess(abs(app_mod.estimate_page_skew_deg(page)[0]), 0.25)
                self.assertAlmostEqual(page.rect.width, 595.28, delta=0.5)
                self.assertAlmostEqual(page.rect.height, 841.89, delta=0.5)
            self.assertIn("RinPDF deskew check", out[0].get_text())
        # Lần 2: trang đã thẳng -> không thay đổi
        r2 = self.client.post(f"/api/doc/{d['doc_id']}/auto_deskew", json={"pages": "current", "page_idx": 0}).get_json()
        self.assertTrue(r2.get("success"), msg=str(r2))
        self.assertFalse(r2.get("changed"))

        # 2. Toàn màn hình gốc: chế độ không phải pywebview -> success False (JS dùng Fullscreen API)
        r_fs = self.client.post("/api/win/fullscreen", json={"on": True}).get_json()
        self.assertFalse(r_fs.get("success"))

        # 3. Giao diện: trình chiếu, nắn thẳng, ghim thanh công cụ, chuyển ngôn ngữ VI/EN
        html = app_mod.HTML_TEMPLATE
        for needle in ('id="presentOverlay"', 'id="presentImg"', 'id="presentCounter"', "function startPresentation(",
                       "function exitPresentation(", "function openAutoDeskewModal(", "function toggleUiLanguage(",
                       "function toggleRibbonPin(", 'id="btnLangToggle"', "Lịch sử cập nhật"):
            self.assertIn(needle, html)
        self.assertNotIn("Lịch sử cập nhật gọn", html)
        r_i18n = self.client.get("/api/i18n/en").get_json()
        self.assertTrue(r_i18n.get("success"))
        self.assertGreater(len(r_i18n.get("map", {})), 1500)
        self.assertEqual(r_i18n["map"].get("Trang chủ"), "Home")
        self.assertEqual(r_i18n["map"].get("Công cụ"), "Tools")
        self.assertEqual(r_i18n["map"].get("Tác vụ"), "Tasks")
        self.assertEqual(r_i18n["map"].get("Ghim"), "Pin")
        self.assertEqual(r_i18n["map"].get("Đã ghim"), "Pinned")
        self.assertEqual(r_i18n["map"].get("Đa trang"), "Multi-Page")
        self.assertEqual(r_i18n["map"].get("Bản vẽ"), "CAD")

    def test_10_v552_extract_crop_save_paste_print_textedit_flatten(self):
        import numpy as np
        # 1. Trích xuất trang -> tệp PDF hợp lệ đúng số trang
        d = self._open_pdf_in_session(self._make_sample_pdf("Trich_Xuat.pdf", pages=3))
        did = d["doc_id"]
        e = self.client.post(f"/api/doc/{did}/extract_pages", json={"pages": [0, 2]}).get_json()
        self.assertTrue(e.get("success"), msg=str(e))
        dl = self.client.get(e["download_url"])
        self.assertEqual(dl.status_code, 200)
        self.assertTrue(dl.data.startswith(b"%PDF"))
        with fitz.open(stream=dl.data, filetype="pdf") as xd:
            self.assertEqual(xd.page_count, 2)
        dl.close()

        # 2. Dán trang (nhân bản): Trang 1 dán sau Trang 1 -> +1 trang, nội dung giống hệt
        p = self.client.post(f"/api/doc/{did}/paste_pages", json={"src_doc_id": did, "pages": [0], "after_page": 0}).get_json()
        self.assertTrue(p.get("success"), msg=str(p))
        self.assertEqual((p["page_count"], p["inserted_at"], p["inserted_count"]), (4, 1, 1))
        with fitz.open(app_mod.OPEN_DOCS[did]["path"]) as pd:
            self.assertEqual(pd[0].get_text(), pd[1].get_text())
        bad = self.client.post(f"/api/doc/{did}/paste_pages", json={"pages": [99]})
        self.assertEqual(bad.status_code, 400)

        # 3. Lưu đè tại chỗ (save_in_place) thành công & tệp kết quả hợp lệ
        sv = self.client.post(f"/api/doc/{did}/save_edits", json={"annotations": {}, "deleted_pages": [], "save_in_place": True}).get_json()
        self.assertTrue(sv.get("success"), msg=str(sv))
        with fitz.open(sv.get("path") or app_mod.OPEN_DOCS[did]["path"]) as sd:
            self.assertEqual(sd.page_count, 4)

        # 4. Cắt lề trang đã có CropBox sẵn -> đúng vùng đang nhìn thấy
        cp = self.tmp_path / "Cat_Le.pdf"
        doc = fitz.open()
        pg = doc.new_page(width=600, height=800)
        pg.insert_text((300, 400), "CENTER", fontsize=20)
        pg.insert_text((110, 120), "CORNER", fontsize=12)
        pg.set_cropbox(fitz.Rect(100, 100, 500, 700))
        doc.save(cp)
        doc.close()
        dc = self._open_pdf_in_session(cp)
        rc = self.client.post(f"/api/doc/{dc['doc_id']}/crop_page", json={"page_idx": 0, "x": 0.25, "y": 0.25, "w": 0.5, "h": 0.5}).get_json()
        self.assertTrue(rc.get("success"), msg=str(rc))
        with fitz.open(app_mod.OPEN_DOCS[dc["doc_id"]]["path"]) as cd:
            self.assertAlmostEqual(cd[0].rect.width, 200, delta=1)
            self.assertAlmostEqual(cd[0].rect.height, 300, delta=1)
            txt = cd[0].get_text()
            self.assertIn("CENTER", txt)
            self.assertNotIn("CORNER", txt)

        # 5. In: trang ngang trên giấy A4 dọc -> tự xoay in kín tờ (không còn nửa tờ)
        lp = self.tmp_path / "Scan_Ngang.pdf"
        doc = fitz.open()
        pg = doc.new_page(width=841.89, height=595.28)
        pg.draw_rect(pg.rect, color=(0.4, 0.4, 0.4), fill=(0.4, 0.4, 0.4))
        doc.save(lp)
        doc.close()
        fill = {}
        for rot in (True, False):
            outp = self.tmp_path / f"print_{rot}.pdf"
            app_mod._build_print_sheets_pdf(lp, {"paper_size": "A4", "orientation": "portrait", "layout": "1", "print_dpi": 150, "auto_rotate": rot}, outp)
            with fitz.open(outp) as od:
                self.assertLess(od[0].rect.width, od[0].rect.height)
                pix = od[0].get_pixmap(dpi=36)
                arr = np.frombuffer(pix.samples, dtype=np.uint8).reshape(pix.height, pix.width, pix.n)[:, :, :3]
                fill[rot] = float((arr.mean(axis=2) < 200).mean())
        self.assertGreater(fill[True], 0.9)
        self.assertLess(fill[False], 0.75)

        # 6. Sửa chữ trực tiếp: dòng sát nhau -> giữ cỡ chữ, đường chân chữ, không xóa dòng trên/dưới
        tp = self.tmp_path / "Sua_Chu.pdf"
        doc = fitz.open()
        pg = doc.new_page(width=595, height=842)
        for i, t in enumerate(["Dong tren cung ABC", "Dong giua can sua XYZ", "Dong duoi cung QWE"]):
            pg.insert_text((72, 200 + i * 11.0), t, fontname="tiro", fontsize=10.5)
        doc.save(tp)
        doc.close()
        dt = self._open_pdf_in_session(tp)
        tid = dt["doc_id"]
        r = self.client.post(f"/api/doc/{tid}/inspect_text_at", json={"page_idx": 0, "nx": 100 / 595, "ny": 208 / 842}).get_json()
        self.assertIn("giua", r.get("text", ""))
        self.assertAlmostEqual(r["font_size_exact"], 10.5, delta=0.05)
        a = self.client.post(f"/api/doc/{tid}/apply_direct_text_edit", json={
            "page_idx": 0, "bbox_norm": r["bbox_norm"], "text": "Dong giua DA SUA 123", "font_family": r["font_family"],
            "font_size": r["font_size_exact"], "bold": r["bold"], "italic": r["italic"], "color": r["color"],
            "bg_color": r["bg_color"], "source_mode": r["source_mode"], "font_raw": r.get("font_raw"),
            "origin_norm": r.get("origin_norm"), "orig_font_size": r["font_size_exact"]}).get_json()
        self.assertTrue(a.get("success"), msg=str(a))
        with fitz.open(app_mod.OPEN_DOCS[tid]["path"]) as td:
            txt = td[0].get_text()
            spans = [s for b in td[0].get_text("dict")["blocks"] for ln in b.get("lines", []) for s in ln["spans"]]
        self.assertIn("Dong tren cung ABC", txt)
        self.assertIn("Dong duoi cung QWE", txt)
        new = [s for s in spans if "DA SUA" in s["text"]][0]
        self.assertAlmostEqual(new["size"], 10.5, delta=0.05)
        self.assertAlmostEqual(new["origin"][1], 211.0, delta=0.3)

        # 7. Sao chép vùng chọn: trả về ảnh PNG + chữ gốc
        cap = self.client.post(f"/api/doc/{did}/capture_region", json={"page_idx": 0, "action": "image", "x": 0.05, "y": 0.05, "w": 0.9, "h": 0.2}).get_json()
        self.assertTrue(cap.get("success"), msg=str(cap))
        self.assertIn("CỘNG HÒA", cap.get("text", "").replace("\xa0", " "))

        # 8. Làm phẳng: tỷ lệ thật của tờ A4 chụp nghiêng phối cảnh ≈ 1.414
        def project(rx, ry, dist, f=1500.0, c=(800.0, 1000.0), w=210.0, h=297.0):
            pts = np.array([[-w / 2, -h / 2, 0], [w / 2, -h / 2, 0], [w / 2, h / 2, 0], [-w / 2, h / 2, 0]], float)
            ax, ay = np.radians(rx), np.radians(ry)
            rmx = np.array([[1, 0, 0], [0, np.cos(ax), -np.sin(ax)], [0, np.sin(ax), np.cos(ax)]])
            rmy = np.array([[np.cos(ay), 0, np.sin(ay)], [0, 1, 0], [-np.sin(ay), 0, np.cos(ay)]])
            q = (rmy @ rmx @ pts.T).T + np.array([0, 0, dist])
            return np.array([[f * v[0] / v[2] + c[0], f * v[1] / v[2] + c[1]] for v in q], dtype=np.float32)
        wh, solved = app_mod._true_quad_aspect_wh(project(20, 15, 320), 1600, 2000)
        self.assertTrue(solved)
        self.assertAlmostEqual(1.0 / wh, 297 / 210, delta=0.03)

        # 9. Giao diện: Cập nhật gọn (không ghi chú / GitHub Releases), Giới thiệu tách khỏi Lịch sử cập nhật
        html = app_mod.HTML_TEMPLATE
        for needle in ("function openChangelogModal(", "function copyThumbPages(", "async function pasteThumbPages(",
                       'id="btnThumbCopyPage"', 'id="btnThumbPastePage"', 'id="prAutoRotate"', "function runCropWithScope(",
                       "function copyCaptureImage("):
            self.assertIn(needle, html)
        upd = html[html.index("function renderUpdateModalContent("):html.index("function renderUpdateModalContent(") + 12000]
        self.assertNotIn("Mở GitHub Releases", upd)
        self.assertNotIn("Kênh cập nhật", upd)
        iss = (pathlib.Path(__file__).resolve().parents[1] / "installer" / "RinPDF_Setup.iss").read_text(encoding="utf-8-sig")
        self.assertIn("IsWebView2RuntimeInstalled", iss)
        self.assertIn("MicrosoftEdgeWebview2Setup.exe", iss)

    def test_11_v553_split_every_n_async_compress_eraser_crop_open(self):
        # 1. Tách mỗi N trang thành nhiều tệp: 7 trang, mỗi 3 → 3/3/1, đúng thứ tự
        info = self._open_pdf_in_session(self._make_sample_pdf("Tach Moi N.pdf", pages=7))
        did = info["doc_id"]
        r = self.client.post(f"/api/doc/{did}/split_pages", json={"every": 3}).get_json()
        self.assertTrue(r.get("success"), msg=str(r))
        self.assertEqual(len(r["files"]), 3)
        for f, (cnt, first) in zip(r["files"], ((3, 1), (3, 4), (1, 7))):
            with fitz.open(app_mod.RESULT_FILES[f["file_id"]]["path"]) as d:
                self.assertEqual(len(d), cnt)
                self.assertIn(f"Trang {first}", d[0].get_text().replace("\xa0", " "))
        r2 = self.client.post(f"/api/doc/{did}/split_pages", json={"range": "2-5", "every": 2}).get_json()
        self.assertEqual([f["file_id"] in app_mod.RESULT_FILES for f in r2["files"]], [True, True])
        with fitz.open(app_mod.RESULT_FILES[r2["files"][1]["file_id"]]["path"]) as d:
            self.assertEqual(len(d), 2)
            self.assertIn("Trang 4", d[0].get_text().replace("\xa0", " "))
        self.assertEqual(self.client.post(f"/api/doc/{did}/split_pages", json={"every": 0}).status_code, 400)

        # 2. Nén chạy nền: trả job_id ngay, thăm dò tới khi xong, không bao giờ tăng dung lượng
        rj = self.client.post(f"/api/doc/{did}/compress_doc", json={"level": "low", "async": True}).get_json()
        self.assertTrue(rj.get("success") and rj.get("job_id"), msg=str(rj))
        st = {}
        for _ in range(600):
            st = self.client.get(f"/api/job/{rj['job_id']}/status").get_json()
            if st.get("status") != "running":
                break
            time.sleep(0.1)
        self.assertEqual(st.get("status"), "done", msg=str(st))
        self.assertLessEqual(st["result"]["new_kb"], st["result"]["orig_kb"])
        self.assertFalse(list(app_mod.TEMP_WORK_DIR.glob(f"cmpsnap_{rj['job_id']}.pdf")))

        # 3. Song song hoá nén ảnh cho kết quả giống hệt tuần tự
        from PIL import Image
        import numpy as np
        rng = np.random.default_rng(3)
        src = fitz.open()
        for _k in range(5):
            buf = io.BytesIO()
            Image.fromarray(rng.integers(200, 255, (900, 700, 3), dtype=np.uint8)).save(buf, "JPEG", quality=95)
            pg = src.new_page(width=595, height=842)
            pg.insert_image(pg.rect, stream=buf.getvalue())
        raw = src.tobytes()
        src.close()
        outs = []
        orig_cnt = app_mod.os.cpu_count
        for cores in (1, 4):
            app_mod.os.cpu_count = lambda c=cores: c
            try:
                with fitz.open(stream=raw, filetype="pdf") as d:
                    n = app_mod._recompress_pdf_images_in_doc(d, 600, 60)
                    outs.append((n, [d.extract_image(im[0])["image"] for p in d for im in p.get_images(full=True)]))
            finally:
                app_mod.os.cpu_count = orig_cnt
        self.assertEqual(outs[0][0], 5)
        self.assertEqual(outs[0], outs[1])

        # 4. Giao diện: tẩy hiển thị trên ô HD khi phóng to, canvas phủ giới hạn 16 Mpx, cắt lề không ép tỷ lệ tối thiểu
        html = app_mod.HTML_TEMPLATE
        self.assertRegex(html, r"#overlayCanvas \{[^}]*z-index: 3;")
        self.assertIn("const OVERLAY_MAX_PX = 16e6;", html)
        self.assertLess(html.index("const OVERLAY_MAX_PX"), html.index("function syncOverlaySize("))
        box_fn = html[html.index("function _computeViewerPageBox("):html.index("function _computeViewerPageBox(") + 3000]
        self.assertIn("const pw = Math.max(1, Number((pInfo && pInfo.width_pt)", box_fn)
        self.assertIn("const ph = Math.max(1, Number((pInfo && pInfo.height_pt)", box_fn)
        for needle in ('name="extMode"', 'id="extEvery"', "Tách trang thành tệp mới...", "split_pages", "async: true"):
            self.assertIn(needle, html)

        # 5. Mở tệp nhanh: ghi danh sách tệp gần đây không chặn luồng mở tệp
        saved = []
        orig_save, orig_sup = app_mod.save_config, app_mod._SUPPRESS_RECENT_FILES
        app_mod.save_config = lambda cfg: (time.sleep(0.3), saved.append(cfg))
        app_mod._SUPPRESS_RECENT_FILES = False
        try:
            t0 = time.perf_counter()
            app_mod.add_recent_file(str(self.tmp_path / "Recent Async.pdf"))
            self.assertLess(time.perf_counter() - t0, 0.1)
            app_mod._CONFIG_WRITER.submit(lambda: None).result(timeout=5)
            self.assertTrue(saved and saved[-1]["recent_files"][0]["name"] == "Recent Async.pdf")
        finally:
            app_mod.save_config, app_mod._SUPPRESS_RECENT_FILES = orig_save, orig_sup
            app_mod.CONFIG["recent_files"] = [x for x in app_mod.CONFIG.get("recent_files", []) if x.get("name") != "Recent Async.pdf"]

    def test_12_v560_prismatic_glass_compact_sig_pill_batch_strip_and_crash_guards(self):
        # 1. Rút gọn lịch sử cập nhật 21 phiên bản: mỗi phiên bản <= 3 đầu mục, mỗi đầu mục <= 95 ký tự
        self.assertEqual(len(app_mod.APP_CHANGELOG), 21)
        for entry in app_mod.APP_CHANGELOG:
            items = entry.get("items") or []
            self.assertTrue(1 <= len(items) <= 3, msg=f"{entry['version']} has {len(items)} items")
            for bullet in items:
                self.assertLessEqual(len(bullet), 95, msg=f"{entry['version']} bullet > 95 chars: {bullet}")

        # 2. Prismatic 3D Crystal Liquid Glass, Optical SVG Progress Ring & Compact Top-Left Signature Pill DOM invariants
        html = app_mod.HTML_TEMPLATE
        for needle in (
            "--lg-crystal-bevel:",
            "--lg-prismatic-sheen:",
            "#signedBanner.stage-banner.sig",
            "margin: 0 0 -42px 4px;",
            'id="bentoQueueRingBar"',
            'id="bentoRingCircle"',
            'id="dzt_strip_sig"',
            "function dismissSignedBanner(",
            "function inspectSignaturesQuick(",
            "function _initFrontendCrashShield(",
        ):
            self.assertTrue(needle in html, msg=f"Missing in HTML_TEMPLATE: {needle}")
        py_src = (ROOT_DIR / "src" / "rinpdf_app.py").read_text(encoding="utf-8")
        self.assertTrue("rinpdf_logo_v560.ico" in py_src, msg="Missing rinpdf_logo_v560.ico in rinpdf_app.py")

        # 3. api_doc_strip_signatures: bảo toàn orig_disk_path, xử lý an toàn page="" và giữ 100% nội dung trang
        def _make_signed_pdf(dest_p: pathlib.Path) -> pathlib.Path:
            doc = fitz.open()
            for idx in (1, 2):
                pg = doc.new_page(width=595.28, height=841.89)
                pg.insert_text((72, 120), f"Quyet dinh so 560/QD-UBND Trang {idx} Noi dung bao toan 100%", fontsize=12)
                if idx == 1:
                    w = fitz.Widget()
                    w.field_name = "RinSig_Test_1"
                    w.field_type = fitz.PDF_WIDGET_TYPE_SIGNATURE
                    w.rect = fitz.Rect(360, 700, 525, 780)
                    pg.add_widget(w)
            doc.xref_set_key(doc.pdf_catalog(), "Perms", "<</DocMDP <</Type /Sig>>>>")
            doc.save(dest_p)
            doc.close()
            return dest_p

        sig_pdf = _make_signed_pdf(self.tmp_path / "Ho_So_Ky_So_DocMDP.pdf")
        r_op = self.client.post("/api/doc/open_path", json={"path": str(sig_pdf)}).get_json()
        self.assertTrue(r_op.get("success"), msg=str(r_op))
        did = r_op["doc_id"]
        self.opened_doc_ids.append(did)
        self.assertEqual(r_op.get("orig_disk_path"), str(sig_pdf))
        self.assertGreaterEqual(len(r_op.get("signatures") or []), 1)

        r_st = self.client.post(
            f"/api/doc/{did}/strip_signatures",
            json={"mode": "remove_all", "page": ""},
        ).get_json()
        self.assertTrue(r_st.get("success"), msg=str(r_st))
        self.assertEqual(r_st.get("signatures"), [])
        self.assertEqual(r_st.get("orig_disk_path"), str(sig_pdf))
        with fitz.open(app_mod.OPEN_DOCS[did]["path"]) as clean_d:
            self.assertEqual(len(clean_d), 2)
            self.assertIn("Noi dung bao toan 100%", clean_d[0].get_text())
            self.assertIn("Trang 2", clean_d[1].get_text())
            self.assertEqual(sum(1 for pg in clean_d for _ in (pg.widgets() or [])), 0)

        # 4. Hàng đợi xử lý hàng loạt action="strip_sig" (Gỡ khóa & Xóa CKS 1 chạm)
        batch_sig_pdf = _make_signed_pdf(self.tmp_path / "Batch_KySo_Lock.pdf")
        rq = self.client.post(
            "/api/queue/enqueue",
            json={"action": "strip_sig", "paths": [str(batch_sig_pdf)]},
        ).get_json()
        self.assertTrue(rq.get("enqueued_ids"), msg=str(rq))
        qid = rq["enqueued_ids"][0]
        q_item = {}
        for _ in range(200):
            q_snap = self.client.get("/api/queue/status").get_json()
            q_item = next((it for it in (q_snap.get("items") or []) if it.get("job_id") == qid), {})
            if q_item.get("status") in ("done", "error", "cancelled"):
                break
            time.sleep(0.05)
        self.assertEqual(q_item.get("status"), "done", msg=str(q_item))
        saved_out = pathlib.Path(q_item.get("saved_path") or (q_item.get("result") or {}).get("saved_path") or "")
        try:
            self.assertTrue(saved_out.is_file(), msg=str(q_item))
            with fitz.open(saved_out) as bdoc:
                self.assertEqual(len(bdoc), 2)
                self.assertIn("Noi dung bao toan 100%", bdoc[0].get_text())
                perms = bdoc.xref_get_key(bdoc.pdf_catalog(), "Perms")
                self.assertIn(perms[0], ("null", "none"))
                self.assertEqual(sum(1 for pg in bdoc for _ in (pg.widgets() or [])), 0)
        finally:
            if saved_out.is_file():
                saved_out.unlink(missing_ok=True)

        # 5. _prune_stale_export_jobs: thu hồi job quá hạn/vượt ngưỡng mà KHÔNG BAO GIỜ xóa job đang "running"
        old_ts = time.time() - 7200.0
        test_jids = ["_t560_run"] + [f"_t560_done_{i}" for i in range(5)]
        try:
            with app_mod.EXPORT_JOBS_LOCK:
                app_mod.EXPORT_JOBS["_t560_run"] = {"status": "running", "created_at": old_ts, "updated_at": old_ts}
                for i in range(3):
                    app_mod.EXPORT_JOBS[f"_t560_done_{i}"] = {"status": "done", "created_at": old_ts, "updated_at": old_ts}
                for i in range(3, 5):
                    app_mod.EXPORT_JOBS[f"_t560_done_{i}"] = {"status": "error", "created_at": time.time(), "updated_at": time.time()}
            pruned = app_mod._prune_stale_export_jobs(max_finished=1, ttl_sec=60.0)
            self.assertGreaterEqual(pruned, 4)
            with app_mod.EXPORT_JOBS_LOCK:
                self.assertIn("_t560_run", app_mod.EXPORT_JOBS)
                for i in range(3):
                    self.assertNotIn(f"_t560_done_{i}", app_mod.EXPORT_JOBS)
        finally:
            with app_mod.EXPORT_JOBS_LOCK:
                for k in test_jids:
                    app_mod.EXPORT_JOBS.pop(k, None)


if __name__ == "__main__":
    unittest.main()
