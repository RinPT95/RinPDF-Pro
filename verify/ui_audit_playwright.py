#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
100x-Engineer Real Browser Multi-Viewport & Light/Dark UI Audit for RinPDF Pro.

Launches the real Flask server, drives Chromium via Playwright across Desktop (1440x900,
1366x768), Tablet (1024x768), and Mobile (390x844) in both Light & Dark themes, tests
real user interactions (Open PDF, Draw Shapes, Stamp, Signature Pad, Organize Pages
Delete + Undo, Print Booklet Export, NotebookLM Workspace, 30 Realtime Engines Settings),
captures screenshots to `.100x/screenshots/`, and asserts 0 console/page/5xx errors.
"""

import json
import os
import pathlib
import socket
import sys
import tempfile
import threading
import time
from typing import Dict, List

ROOT_DIR = pathlib.Path(__file__).resolve().parent.parent
SCREENSHOT_DIR = ROOT_DIR / ".100x" / "screenshots"
METRICS_FILE = ROOT_DIR / ".100x" / "ui_audit_metrics.json"

sys.path.insert(0, str(ROOT_DIR / "src"))
import rinpdf_app as app_mod  # noqa: E402
import pymupdf as fitz  # noqa: E402
from playwright.sync_api import sync_playwright  # noqa: E402
from werkzeug.serving import make_server  # noqa: E402

app_mod._SUPPRESS_RECENT_FILES = True


def _find_free_port() -> int:
    with socket.socket(socket.AF_INET, socket.SOCK_STREAM) as s:
        s.bind(("127.0.0.1", 0))
        return int(s.getsockname()[1])


def _build_realistic_vn_pdf(target_path: pathlib.Path) -> None:
    doc = fitz.open()
    vn_reg = app_mod.get_vietnamese_font_path(bold=False)
    vn_bld = app_mod.get_vietnamese_font_path(bold=True)
    titles = [
        "QUYẾT ĐỊNH PHÊ DUYỆT BÁO CÁO KINH TẾ - KỸ THUẬT (TRANG 1)",
        "PHỤ LỤC 01: BẢNG TỔNG HỢP DỰ TOÁN HẠNG MỤC CÔNG TRÌNH (TRANG 2)",
        "PHỤ LỤC 02: TIẾN ĐỘ THI CÔNG & NGHIỆM THU CHẤT LƯỢNG (TRANG 3)",
        "TRANG ĐÍNH KÈM DỰ PHÒNG CẦN KIỂM THỬ XÓA & HOÀN TÁC (TRANG 4)",
    ]
    for idx, heading in enumerate(titles):
        pg = doc.new_page(width=595.28, height=841.89)
        fn_r, fn_b = "helv", "helv"
        if vn_reg:
            pg.insert_font(fontname="vn_r", fontfile=vn_reg)
            fn_r = "vn_r"
        if vn_bld:
            pg.insert_font(fontname="vn_b", fontfile=vn_bld)
            fn_b = "vn_b"
        pg.insert_text(fitz.Point(48, 52), "ỦY BAN NHÂN DÂN TỈNH ĐỒNG NAI", fontname=fn_b, fontsize=11, color=(0.1, 0.2, 0.45))
        pg.insert_text(fitz.Point(310, 52), "CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM", fontname=fn_b, fontsize=11, color=(0.1, 0.1, 0.1))
        pg.insert_text(fitz.Point(342, 68), "Độc lập - Tự do - Hạnh phúc", fontname=fn_r, fontsize=10.5)
        pg.draw_line(fitz.Point(48, 78), fitz.Point(547, 78), color=(0.75, 0.78, 0.84), width=0.8)

        pg.insert_text(fitz.Point(48, 112), heading, fontname=fn_b, fontsize=13.5, color=(0.78, 0.12, 0.12))
        pg.insert_text(
            fitz.Point(48, 140),
            f"Số: 10{idx + 1}/QĐ-BQLDA   •   Ngày ban hành: 02/12/2026   •   Đơn vị lập: Ban QLDA ĐTXD",
            fontname=fn_r,
            fontsize=10.8,
            color=(0.2, 0.24, 0.3),
        )
        # Draw structured table
        top_y = 175
        rows = [
            ("STT", "Nội dung công việc / Hạng mục", "Đơn vị", "Giá trị (VNĐ)"),
            ("1", "Cải tạo hệ thống hạ tầng kỹ thuật khu trung tâm", "Gói thầu", "2.450.000.000"),
            ("2", "Nâng cấp thiết bị số hóa hồ sơ lưu trữ điện tử", "Hệ thống", "980.000.000"),
            ("3", "Chi phí tư vấn giám sát, thẩm tra & dự phòng", "Tổng hợp", "320.000.000"),
        ]
        col_x = [48, 92, 365, 445, 547]
        for r_i, row in enumerate(rows):
            y0 = top_y + r_i * 28
            y1 = y0 + 28
            fill = (0.93, 0.96, 1.0) if r_i == 0 else (1, 1, 1)
            pg.draw_rect(fitz.Rect(col_x[0], y0, col_x[-1], y1), color=(0.7, 0.75, 0.82), fill=fill, width=0.7)
            for c_i in range(1, len(col_x) - 1):
                pg.draw_line(fitz.Point(col_x[c_i], y0), fitz.Point(col_x[c_i], y1), color=(0.7, 0.75, 0.82), width=0.6)
            for c_i, cell in enumerate(row):
                pg.insert_text(
                    fitz.Point(col_x[c_i] + 6, y0 + 18),
                    cell,
                    fontname=(fn_b if r_i == 0 else fn_r),
                    fontsize=10,
                    color=(0.08, 0.1, 0.15),
                )
        pg.insert_text(
            fitz.Point(48, 330),
            "Điều 1. Phê duyệt hồ sơ thiết kế bản vẽ thi công và dự toán xây dựng công trình với đầy đủ các tiêu chuẩn kỹ thuật hiện hành.",
            fontname=fn_r,
            fontsize=10.5,
        )
        pg.insert_text(
            fitz.Point(48, 355),
            "Điều 2. Chánh Văn phòng, Trưởng phòng Kế hoạch - Tài chính và Giám đốc Ban QLDA chịu trách nhiệm thi hành Quyết định này.",
            fontname=fn_r,
            fontsize=10.5,
        )
        pg.insert_text(fitz.Point(375, 430), "KT. CHỦ TỊCH / GIÁM ĐỐC", fontname=fn_b, fontsize=11)
        pg.insert_text(fitz.Point(392, 448), "(Ký, ghi rõ họ tên và đóng dấu)", fontname=fn_r, fontsize=9.5, color=(0.4, 0.45, 0.5))
    doc.save(target_path)
    doc.close()


def _check_dom_health(page, label: str) -> Dict[str, object]:
    info = page.evaluate(
        """() => {
          const vw = window.innerWidth, vh = window.innerHeight;
          const docOverflowX = document.documentElement.scrollWidth - vw;
          const brokenImgs = Array.from(document.querySelectorAll('img')).filter(
            im => im.offsetParent !== null && im.complete && im.naturalWidth === 0 && (im.getAttribute('src') || '').length > 0
          ).map(im => im.id || im.src);
          return { vw, vh, docOverflowX, brokenImgsCount: brokenImgs.length, brokenImgs };
        }"""
    )
    info["step"] = label
    return info


def main() -> None:
    SCREENSHOT_DIR.mkdir(parents=True, exist_ok=True)
    port = _find_free_port()
    srv = make_server("127.0.0.1", port, app_mod.app, threaded=True)
    srv_thread = threading.Thread(target=srv.serve_forever, daemon=True)
    srv_thread.start()
    base_url = f"http://127.0.0.1:{port}"

    console_errors: List[str] = []
    page_errors: List[str] = []
    http_5xx: List[str] = []
    step_metrics: List[Dict[str, object]] = []
    screenshots_taken: List[str] = []

    with tempfile.TemporaryDirectory() as tmpd:
        sample_pdf = pathlib.Path(tmpd) / "Quyet_Dinh_100_UBND_Dong_Nai.pdf"
        _build_realistic_vn_pdf(sample_pdf)

        try:
            with sync_playwright() as p:
                browser = p.chromium.launch(headless=True)
                context = browser.new_context(viewport={"width": 1440, "height": 900}, device_scale_factor=1.5)
                page = context.new_page()
                page.on("console", lambda msg: console_errors.append(msg.text) if msg.type == "error" else None)
                page.on("pageerror", lambda exc: page_errors.append(str(exc)))
                page.on("response", lambda resp: http_5xx.append(f"{resp.status} {resp.url}") if resp.status >= 500 else None)

                # 1. Home Screen — Light Theme (1440x900)
                page.goto(base_url, wait_until="networkidle")
                page.evaluate("applyTheme('light')")
                page.wait_for_timeout(250)
                s1 = SCREENSHOT_DIR / "01_home_light_1440x900.png"
                page.screenshot(path=str(s1))
                screenshots_taken.append(s1.name)
                step_metrics.append(_check_dom_health(page, "01_home_light_1440x900"))

                # 2. Home Screen — Dark Theme (1440x900)
                page.evaluate("applyTheme('dark')")
                page.wait_for_timeout(250)
                s2 = SCREENSHOT_DIR / "02_home_dark_1440x900.png"
                page.screenshot(path=str(s2))
                screenshots_taken.append(s2.name)
                step_metrics.append(_check_dom_health(page, "02_home_dark_1440x900"))

                # 3. Open 4-page Vietnamese PDF & test Draw Shapes + Stamp + Signature Pad (Light Mode)
                page.evaluate("applyTheme('light')")
                page.locator("#openPdfInput").set_input_files(str(sample_pdf))
                page.wait_for_function("() => typeof activeDocId !== 'undefined' && !!activeDocId && document.getElementById('editorPageImg') && document.getElementById('editorPageImg').complete && document.getElementById('editorPageImg').naturalWidth > 100", timeout=10000)
                page.wait_for_timeout(350)

                # Activate Draw tool and draw arrow_shape + rect_shape + oval_shape + freehand draw on #overlayCanvas!
                ov_box = page.locator("#overlayCanvas").bounding_box()
                assert ov_box and ov_box["width"] > 200, f"Invalid overlayCanvas box: {ov_box}"

                for shp, coords in [
                    ("arrow_shape", (0.12, 0.56, 0.42, 0.56)),
                    ("rect_shape", (0.08, 0.20, 0.92, 0.37)),
                    ("oval_shape", (0.62, 0.48, 0.88, 0.60)),
                ]:
                    page.evaluate(f"setTool('draw'); document.getElementById('propDrawShape').value = '{shp}'; document.getElementById('propColor').value = '#DC2626';")
                    x1 = ov_box["x"] + ov_box["width"] * coords[0]
                    y1 = ov_box["y"] + ov_box["height"] * coords[1]
                    x2 = ov_box["x"] + ov_box["width"] * coords[2]
                    y2 = ov_box["y"] + ov_box["height"] * coords[3]
                    page.mouse.move(x1, y1)
                    page.mouse.down()
                    page.mouse.move(x2, y2, steps=6)
                    page.mouse.up()

                # Place official Stamp
                page.evaluate("placeStamp('ĐÃ PHÊ DUYỆT', 'Ngày 02/12/2026', '#16A34A')")
                page.wait_for_timeout(200)

                # Open Signature Pad, draw a realistic signature curve, and insert onto page!
                page.evaluate("openSignatureModal()")
                page.wait_for_selector("#sigModal.open", timeout=5000)
                sig_box = page.locator("#sigCanvas").bounding_box()
                assert sig_box and sig_box["width"] > 100
                sx, sy = sig_box["x"] + 60, sig_box["y"] + 80
                page.mouse.move(sx, sy)
                page.mouse.down()
                for dx, dy in [(35, -28), (65, 10), (95, -22), (135, 5), (175, -14)]:
                    page.mouse.move(sx + dx, sy + dy, steps=4)
                page.mouse.up()
                page.evaluate("applyDrawnSignature(false)")
                page.wait_for_timeout(300)

                ann_count = page.evaluate("getPageAnns().length")
                assert ann_count >= 5, f"Expected >= 5 live canvas annotations, got {ann_count}"

                s3 = SCREENSHOT_DIR / "03_editor_annotations_light_1440x900.png"
                page.screenshot(path=str(s3))
                screenshots_taken.append(s3.name)
                step_metrics.append(_check_dom_health(page, "03_editor_annotations_light_1440x900"))

                # 4. Editor Dark Theme with Comments Sidebar open
                page.evaluate("applyTheme('dark'); openNavTab('comments');")
                page.wait_for_timeout(300)
                s4 = SCREENSHOT_DIR / "04_editor_annotations_dark_1440x900.png"
                page.screenshot(path=str(s4))
                screenshots_taken.append(s4.name)
                step_metrics.append(_check_dom_health(page, "04_editor_annotations_dark_1440x900"))

                # 5. Organize Pages Grid -> Delete Page 4 -> Undo restores 4 pages
                page.evaluate("applyTheme('light'); openOrganizeGrid();")
                page.wait_for_selector("#organizeOverlay.active", timeout=5000)
                page.wait_for_timeout(450)
                s5 = SCREENSHOT_DIR / "05_organize_pages_grid_1440x900.png"
                page.screenshot(path=str(s5))
                screenshots_taken.append(s5.name)
                step_metrics.append(_check_dom_health(page, "05_organize_pages_grid_1440x900"))

                # Delete page index 3 (Page 4) via deletePageImmediate(3) and undo via undoAnn()!
                page.evaluate("window.confirm = () => true;")
                page.evaluate("deletePageImmediate(3)")
                page.wait_for_function("() => getDoc().info.page_count === 3", timeout=6000)
                page.evaluate("closeOrganizeGrid(true); loadPage(1);")
                page.wait_for_timeout(200)
                page.evaluate("undoAnn()")
                page.wait_for_function("() => getDoc().info.page_count === 4", timeout=6000)
                page.evaluate("loadPage(0)")
                page.wait_for_timeout(200)

                # 6. Print Modal -> Booklet + F4 + Export Print-Ready PDF (verifies buildResultBanner fix!)
                page.evaluate("printCurrentPdf()")
                page.wait_for_selector("#prPaperSize", timeout=8000)
                page.wait_for_timeout(350)
                page.select_option("#prPaperSize", "F4")
                page.select_option("#prLayout", "booklet")
                page.evaluate("renderPrintPreview()")
                page.wait_for_timeout(300)
                page.evaluate("executePrintJob(true)")
                page.wait_for_function("() => document.getElementById('prExecMsg').innerText.includes('Đã xuất tệp PDF chuẩn in')", timeout=10000)
                s6 = SCREENSHOT_DIR / "06_print_booklet_export_1440x900.png"
                page.screenshot(path=str(s6))
                screenshots_taken.append(s6.name)
                step_metrics.append(_check_dom_health(page, "06_print_booklet_export_1440x900"))
                page.evaluate("closeModal()")

                # 7. NotebookLM Workspace Modal
                page.evaluate("openNotebookLmWorkspaceModal()")
                page.wait_for_selector("#appModal.open", timeout=5000)
                page.wait_for_timeout(250)
                s7 = SCREENSHOT_DIR / "07_notebooklm_workspace_1440x900.png"
                page.screenshot(path=str(s7))
                screenshots_taken.append(s7.name)
                step_metrics.append(_check_dom_health(page, "07_notebooklm_workspace_1440x900"))
                page.evaluate("closeModal()")

                # 8. Settings Modal with 30 Realtime Engines expanded (Dark Theme)
                page.evaluate("applyTheme('dark'); openSettingsModal();")
                page.wait_for_selector("#appModal.open", timeout=5000)
                page.evaluate("if (document.getElementById('realtimeEnginesBody').style.display === 'none') toggleRealtimeEnginesPanel();")
                page.wait_for_timeout(250)
                s8 = SCREENSHOT_DIR / "08_settings_30_engines_dark_1440x900.png"
                page.screenshot(path=str(s8))
                screenshots_taken.append(s8.name)
                step_metrics.append(_check_dom_health(page, "08_settings_30_engines_dark_1440x900"))
                page.evaluate("closeModal()")

                # 9–11. Multi-Viewport Responsive Checks: 1366x768, 1024x768, 390x844
                page.evaluate("applyTheme('light'); openSuiteTab('convert');")
                for idx_vp, (vw, vh, tag) in enumerate([
                    (1366, 768, "09_laptop_convert_panel_1366x768"),
                    (1024, 768, "10_tablet_workspace_1024x768"),
                    (390, 844, "11_mobile_viewport_390x844"),
                ]):
                    page.set_viewport_size({"width": vw, "height": vh})
                    if vw <= 500:
                        # Close side drawer on narrow mobile viewport for realistic reading check
                        page.evaluate("if (!document.getElementById('navDrawer').classList.contains('collapsed')) toggleNavDrawer();")
                    page.wait_for_timeout(300)
                    sp = SCREENSHOT_DIR / f"{tag}.png"
                    page.screenshot(path=str(sp))
                    screenshots_taken.append(sp.name)
                    step_metrics.append(_check_dom_health(page, tag))

                browser.close()
        finally:
            srv.shutdown()

    summary = {
        "console_errors": console_errors,
        "page_errors": page_errors,
        "http_5xx": http_5xx,
        "screenshots": screenshots_taken,
        "steps": step_metrics,
    }
    METRICS_FILE.write_text(json.dumps(summary, ensure_ascii=False, indent=2), encoding="utf-8")

    assert not console_errors, f"Browser console errors detected: {console_errors}"
    assert not page_errors, f"Uncaught page errors detected: {page_errors}"
    assert not http_5xx, f"HTTP 5xx responses detected: {http_5xx}"
    for m in step_metrics:
        assert m["brokenImgsCount"] == 0, f"Broken images in {m['step']}: {m['brokenImgs']}"

    print(f"[UI AUDIT PASSED] {len(screenshots_taken)} screenshots captured, 0 console errors, 0 page errors, 0 HTTP 5xx, 0 broken images!")


if __name__ == "__main__":
    main()
