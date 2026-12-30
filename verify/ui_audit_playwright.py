#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
100x-Engineer Real Browser 2026 UI/UX, WCAG 2.1 AA Contrast & 3-Surface Sync Audit for RinPDF Pro v5.4.0.

Launches the real Flask server, drives Chromium via Playwright across Desktop (1440x900 @ 150% DPI,
1440x900 @ 200% DPI, 1366x768 @ 100% DPI), Tablet (1024x768), Mobile (390x844), and Standalone
System Tray (/tray @ 380x560) in both Dark Mode-First and Light Mode.

Verifies:
1. Crisp two-tone `RinPDF` wordmark & 512x512 RGBA 3D Glass `RP` squircle logo (0px clipping/overlap).
2. WCAG 2.1 AA luminance contrast ratios (>= 4.5:1 normal text, >= 3.0:1 large display text) & zero #000000 surfaces.
3. All 3 synchronized surfaces: Full Bento Workspace, System Tray Mini Bento Flyout, and Custom Frameless Glass
   Context Menu (triggered near bottom-right viewport edge with horizontal submenu auto-flip and 0px overflow).
4. Live PDF editing (Draw Shapes, Stamp, Signature Pad), Eye-Comfort Paper Modes, Organize Grid Delete+Undo,
   Booklet F4 Print Export, Concise `Cập nhật phần mềm` & Collapsible Changelog, and 32 Realtime Engines.
5. 0 console errors, 0 uncaught page errors, 0 HTTP 5xx responses, and 0 broken images/SVGs.
"""

import json
import pathlib
import socket
import sys
import tempfile
import threading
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
            f"Số: 10{idx + 1}/QĐ-BQLDA   •   Ngày ban hành: 08/12/2026   •   Đơn vị lập: Ban QLDA ĐTXD",
            fontname=fn_r,
            fontsize=10.8,
            color=(0.2, 0.24, 0.3),
        )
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


def _check_dom_health(page, label: str, check_wordmark: bool = True) -> Dict[str, object]:
    info = page.evaluate(
        """(checkWm) => {
          const vw = window.innerWidth, vh = window.innerHeight;
          const docOverflowX = document.documentElement.scrollWidth - vw;
          const brokenImgs = Array.from(document.querySelectorAll('img')).filter(
            im => im.offsetParent !== null && im.complete && im.naturalWidth === 0 && (im.getAttribute('src') || '').length > 0
          ).map(im => im.id || im.className || im.src);

          let wordmarkOk = true;
          let wordmarkDetail = null;
          if (checkWm && !document.body.classList.contains('tray-standalone')) {
            const wm = document.querySelector('.rin-brand-wordmark');
            const lg = document.querySelector('.rin-brand-logo');
            const thBtn = document.getElementById('btnThemeToggle');
            if (!wm || !lg || !thBtn) {
              wordmarkOk = false;
              wordmarkDetail = 'Missing .rin-brand-wordmark, .rin-brand-logo, or #btnThemeToggle';
            } else {
              const wr = wm.getBoundingClientRect();
              const lr = lg.getBoundingClientRect();
              const tr = thBtn.getBoundingClientRect();
              const wmHiddenCompact = document.body.classList.contains('layout-side-ribbon') || vw <= 760;
              const clipped = (!wmHiddenCompact && (wm.scrollWidth > wm.clientWidth + 2 || wr.width < 36 || wr.right > vw)) || lr.width < 18 || tr.right > vw + 1;
              wordmarkOk = !clipped;
              wordmarkDetail = {
                text: wm.textContent,
                width: Math.round(wr.width * 10) / 10,
                height: Math.round(wr.height * 10) / 10,
                scrollWidth: wm.scrollWidth,
                clientWidth: wm.clientWidth,
                logoWidth: Math.round(lr.width * 10) / 10,
                themeBtnRight: Math.round(tr.right * 10) / 10,
              };
            }
          }
          const bodyBg = getComputedStyle(document.body).backgroundColor;
          return { vw, vh, docOverflowX, brokenImgsCount: brokenImgs.length, brokenImgs, wordmarkOk, wordmarkDetail, bodyBg };
        }""",
        check_wordmark,
    )
    info["step"] = label
    return info


def _measure_wcag_contrast(page, theme_label: str) -> Dict[str, object]:
    """Compute real WCAG 2.1 relative luminance contrast ratios across key 2026 UI elements."""
    return page.evaluate(
        """(tLabel) => {
          function parseRgba(str) {
            const m = (str || '').match(/rgba?\\((\\d+),\\s*(\\d+),\\s*(\\d+)(?:,\\s*([0-9.]+))?\\)/);
            if (!m) return [0, 0, 0, 0];
            return [Number(m[1]), Number(m[2]), Number(m[3]), m[4] === undefined ? 1 : Number(m[4])];
          }
          function blend(fg, bg) {
            const a = fg[3];
            if (a >= 0.999) return [fg[0], fg[1], fg[2], 1];
            return [
              fg[0] * a + bg[0] * (1 - a),
              fg[1] * a + bg[1] * (1 - a),
              fg[2] * a + bg[2] * (1 - a),
              1,
            ];
          }
          function effBg(el) {
            const stack = [];
            let cur = el;
            while (cur && cur.nodeType === 1) {
              const c = parseRgba(getComputedStyle(cur).backgroundColor);
              if (c[3] > 0) stack.push(c);
              if (c[3] >= 0.999) break;
              cur = cur.parentElement;
            }
            let base = tLabel === 'dark' ? [11, 14, 20, 1] : [245, 247, 251, 1];
            for (let i = stack.length - 1; i >= 0; i--) {
              base = blend(stack[i], base);
            }
            return base;
          }
          function relLum(rgb) {
            const chan = rgb.slice(0, 3).map(v => {
              const s = v / 255;
              return s <= 0.03928 ? s / 12.92 : Math.pow((s + 0.055) / 1.055, 2.4);
            });
            return 0.2126 * chan[0] + 0.7152 * chan[1] + 0.0722 * chan[2];
          }
          function ratio(c1, c2) {
            const l1 = relLum(c1), l2 = relLum(c2);
            return Math.round(((Math.max(l1, l2) + 0.05) / (Math.min(l1, l2) + 0.05)) * 100) / 100;
          }
          const probes = [
            { name: 'body_primary_text', sel: '.home-hero h1', minRatio: 4.5 },
            { name: 'hero_paragraph', sel: '.home-hero p', minRatio: 4.5 },
            { name: 'wordmark_rin_cyan', sel: '.menubar .rin-w-cyan', minRatio: 3.0 },
            { name: 'wordmark_pdf_ruby', sel: '.menubar .rin-w-ruby', minRatio: 3.0 },
            { name: 'sidebar_tool_item', sel: '.suite-item span:last-child', minRatio: 4.5 },
            { name: 'bento_card_title', sel: '.rec-card .rec-card-title', minRatio: 4.5 },
            { name: 'header_update_pill', sel: '#btnHeaderUpdateTxt', minRatio: 4.5 },
          ];
          const results = [];
          for (const p of probes) {
            const el = document.querySelector(p.sel);
            if (!el) continue;
            const bg = effBg(el);
            const fg = blend(parseRgba(getComputedStyle(el).color), bg);
            const r = ratio(fg, bg);
            results.push({ name: p.name, ratio: r, minRequired: p.minRatio, pass: r >= p.minRatio });
          }
          const bodyBg = getComputedStyle(document.body).backgroundColor;
          return { theme: tLabel, bodyBg, zeroPureBlackBg: bodyBg !== 'rgb(0, 0, 0)', results };
        }""",
        theme_label,
    )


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
    contrast_reports: List[Dict[str, object]] = []
    screenshots_taken: List[str] = []
    context_menu_edge_proof: Dict[str, object] = {}

    with tempfile.TemporaryDirectory() as tmpd:
        sample_pdf = pathlib.Path(tmpd) / "Quyet_Dinh_100_UBND_Dong_Nai.pdf"
        _build_realistic_vn_pdf(sample_pdf)
        signed_pdf = pathlib.Path(tmpd) / "Quyet_Dinh_100_KySo_DocMDP.pdf"
        with fitz.open(sample_pdf) as sdoc:
            sw = fitz.Widget()
            sw.field_name = "VGCA_Sig_UBND_1"
            sw.field_type = fitz.PDF_WIDGET_TYPE_SIGNATURE
            sw.rect = fitz.Rect(350, 700, 535, 785)
            sdoc[0].add_widget(sw)
            sdoc.xref_set_key(sdoc.pdf_catalog(), "Perms", "<</DocMDP <</Type /Sig>>>>")
            sdoc.save(signed_pdf)

        try:
            with sync_playwright() as p:
                browser = p.chromium.launch(headless=True)
                context = browser.new_context(viewport={"width": 1440, "height": 900}, device_scale_factor=1.5)
                page = context.new_page()
                page.on("console", lambda msg: console_errors.append(msg.text) if msg.type == "error" else None)
                page.on("pageerror", lambda exc: page_errors.append(str(exc)))
                page.on("response", lambda resp: http_5xx.append(f"{resp.status} {resp.url}") if resp.status >= 500 else None)

                # 1. 2026 Dark Mode-First Bento Hub (1440x900 @ 150% DPI)
                page.goto(base_url, wait_until="networkidle")
                page.evaluate("applyTheme('dark')")
                page.wait_for_timeout(300)
                contrast_reports.append(_measure_wcag_contrast(page, "dark"))
                s1 = SCREENSHOT_DIR / "01_bento_hub_dark_1440x900.png"
                page.screenshot(path=str(s1))
                screenshots_taken.append(s1.name)
                step_metrics.append(_check_dom_health(page, s1.stem))

                # 2. Adaptive Light Mode + Collapsible 62px Sidebar Icon Rail
                page.evaluate("applyTheme('light'); toggleSidebarRail();")
                page.wait_for_function("document.getElementById('navDrawer').getBoundingClientRect().width < 70", timeout=3000)
                page.wait_for_timeout(120)
                contrast_reports.append(_measure_wcag_contrast(page, "light"))
                rail_w = page.evaluate("Math.round(document.getElementById('navDrawer').getBoundingClientRect().width)")
                assert 56 <= rail_w <= 68, f"Expected 62px collapsible sidebar icon rail, got {rail_w}px"
                s2 = SCREENSHOT_DIR / "02_bento_hub_light_rail_1440x900.png"
                page.screenshot(path=str(s2))
                screenshots_taken.append(s2.name)
                step_metrics.append(_check_dom_health(page, s2.stem))
                page.evaluate("toggleSidebarRail(); applyTheme('dark');")
                page.wait_for_timeout(220)

                # 3. System Tray Mini Bento Flyout with Live Background Queue Job (Surface #2)
                with open(sample_pdf, "rb") as qf:
                    q_bytes = qf.read()
                page.evaluate(
                    """async (b64) => {
                      const bin = Uint8Array.from(atob(b64), c => c.charCodeAt(0));
                      const fd = new FormData();
                      fd.append('action', 'compress');
                      fd.append('files', new Blob([bin], { type: 'application/pdf' }), 'Quyet_Dinh_100_UBND_Dong_Nai.pdf');
                      await fetch('/api/queue/enqueue', { method: 'POST', body: fd });
                    }""",
                    __import__("base64").b64encode(q_bytes).decode("ascii"),
                )
                page.wait_for_timeout(450)
                page.evaluate("toggleTrayFlyout()")
                page.wait_for_selector("#trayFlyoutPanel.open", timeout=5000)
                page.wait_for_timeout(350)
                s5 = SCREENSHOT_DIR / "05_tray_mini_bento_flyout_1440x900.png"
                page.screenshot(path=str(s5))
                screenshots_taken.append(s5.name)
                step_metrics.append(_check_dom_health(page, s5.stem))
                page.evaluate("toggleTrayFlyout()")
                # Clean up any compressed test file created by queue
                q_items = page.evaluate("async () => (await (await fetch('/api/queue/status')).json()).items")
                for qit in q_items or []:
                    if qit.get("saved_path"):
                        pathlib.Path(qit["saved_path"]).unlink(missing_ok=True)

                # 4. Custom Frameless Glass Context Menu near Bottom-Right Screen Edge + Submenu Auto-Flip (Surface #3)
                page.evaluate("openTrayContextMenu({ clientX: 1422, clientY: 878, preventDefault(){}, stopPropagation(){} })")
                page.wait_for_selector("#rinCustomContextMenu.open", timeout=5000)
                page.evaluate("document.querySelector('#rinCustomContextMenu .rin-ctx-subwrap')?.classList.add('sub-open')")
                page.wait_for_timeout(220)
                context_menu_edge_proof = page.evaluate(
                    """() => {
                      const vw = window.innerWidth, vh = window.innerHeight;
                      const m = document.getElementById('rinCustomContextMenu').getBoundingClientRect();
                      const sw = document.querySelector('#rinCustomContextMenu .rin-ctx-subwrap.sub-open .rin-ctx-submenu');
                      const sr = sw ? sw.getBoundingClientRect() : null;
                      return {
                        vw, vh,
                        menuLeft: Math.round(m.left), menuTop: Math.round(m.top),
                        menuRight: Math.round(m.right), menuBottom: Math.round(m.bottom),
                        subLeft: sr ? Math.round(sr.left) : null, subRight: sr ? Math.round(sr.right) : null,
                        zeroOverflow: m.left >= 0 && m.top >= 0 && m.right <= vw && m.bottom <= vh && (!sr || (sr.left >= 0 && sr.right <= vw && sr.bottom <= vh))
                      };
                    }"""
                )
                assert context_menu_edge_proof.get("zeroOverflow") is True, f"Context menu overflowed viewport: {context_menu_edge_proof}"
                s6 = SCREENSHOT_DIR / "06_custom_glass_context_menu_edge_flip_1440x900.png"
                page.screenshot(path=str(s6))
                screenshots_taken.append(s6.name)
                step_metrics.append(_check_dom_health(page, s6.stem))
                page.evaluate("closeCustomContextMenu()")

                # 4b. Verify Sidebar Footer "RinPDF" label & unclipped "Tìm công cụ & lệnh" button on Bento Hub
                hub_ui_check = page.evaluate(
                    """() => {
                      const sef = document.getElementById('sefEngineMode');
                      const cmdBtn = document.querySelector('.cmd-search-btn');
                      const cmdLbl = cmdBtn ? cmdBtn.querySelector('.cmd-txt-wrap') : null;
                      const cr = cmdBtn ? cmdBtn.getBoundingClientRect() : null;
                      return {
                        sefText: sef ? sef.textContent.trim() : '',
                        cmdText: cmdLbl ? cmdLbl.textContent.trim() : '',
                        cmdClipped: cmdLbl ? (cmdLbl.scrollWidth > cmdLbl.clientWidth + 2) : true,
                        cmdBtnWidth: cr ? Math.round(cr.width) : 0,
                      };
                    }"""
                )
                assert hub_ui_check["sefText"] == "RinPDF", f"Expected #sefEngineMode === 'RinPDF', got {hub_ui_check}"
                assert hub_ui_check["cmdText"] == "Tìm công cụ & lệnh" and not hub_ui_check["cmdClipped"], (
                    f"Command search button text clipped: {hub_ui_check}"
                )

                # 5. Open 4-page Vietnamese PDF -> Verify v5.4.0 Auto-Hidden Tool Drawer, Full A4 Fit @ 100%,
                #    3 View Modes (Cuộn default, Hai trang, Bốn trang) & Right-Side Auto-Shrinking Thumbnails!
                page.locator("#openPdfInput").set_input_files(str(sample_pdf))
                page.wait_for_function(
                    """() => typeof activeDocId !== 'undefined' && !!activeDocId
                        && document.querySelectorAll('#multiViewWrap .mv-page img').length >= 1
                        && document.getElementById('editorPageImg')
                        && document.getElementById('editorPageImg').complete
                        && document.getElementById('editorPageImg').naturalWidth > 100""",
                    timeout=12000,
                )
                page.wait_for_timeout(400)

                v540_cont_proof = page.evaluate(
                    """() => {
                      const st = getDoc();
                      const navEl = document.getElementById('navDrawer');
                      const drawerHidden = navEl.classList.contains('hidden') && getComputedStyle(navEl).display === 'none';
                      const toolsHidden = getComputedStyle(document.getElementById('pdfToolsBar')).display === 'none';
                      const docRailEl = document.querySelector('.doc-rail');
                      const docRailW = docRailEl ? Math.round(docRailEl.getBoundingClientRect().width) : 0;
                      const stage = document.getElementById('stageWrap').getBoundingClientRect();
                      const firstPg = document.querySelector('#multiViewWrap .mv-page').getBoundingClientRect();
                      const rtp = document.getElementById('rightThumbsPanel');
                      const rtpRect = rtp.getBoundingClientRect();
                      return {
                        viewMode: st.viewMode,
                        zoom: st.zoom,
                        drawerHidden,
                        toolsHidden,
                        docRailW,
                        hasVmSingle: !!document.getElementById('vm_single'),
                        hasVmFour: !!document.getElementById('vm_four'),
                        hasVmMulti: !!document.getElementById('vm_multi') && !!document.getElementById('rbv_multi'),
                        stageW: Math.round(stage.width),
                        stageH: Math.round(stage.height),
                        pageW: Math.round(firstPg.width),
                        pageH: Math.round(firstPg.height),
                        pageFitsStageAt100: firstPg.height <= stage.height + 2 && firstPg.width <= stage.width + 2,
                        rtpVisible: getComputedStyle(rtp).display !== 'none',
                        rtpOnRight: rtpRect.left >= stage.right - 4,
                        rtpWidth: Math.round(rtpRect.width),
                        rtpCompact: rtp.classList.contains('compact-multi'),
                      };
                    }"""
                )
                assert v540_cont_proof["viewMode"] == "continuous", f"Expected default viewMode 'continuous', got {v540_cont_proof}"
                assert v540_cont_proof["drawerHidden"] is True and v540_cont_proof["toolsHidden"] is True, (
                    f"Expected tool drawers hidden on file open: {v540_cont_proof}"
                )
                assert 86 <= v540_cont_proof["docRailW"] <= 102, (
                    f"Expected ultra-compact .doc-rail width ~92px on PDF view, got: {v540_cont_proof}"
                )
                assert (not v540_cont_proof["hasVmSingle"]) and (not v540_cont_proof["hasVmFour"]) and v540_cont_proof["hasVmMulti"], (
                    f"Expected vm_single/vm_four removed and vm_multi/rbv_multi present: {v540_cont_proof}"
                )
                assert v540_cont_proof["pageFitsStageAt100"] is True, f"A4 page clipped at 100% zoom: {v540_cont_proof}"
                assert v540_cont_proof["rtpVisible"] and v540_cont_proof["rtpOnRight"] and not v540_cont_proof["rtpCompact"], (
                    f"Right thumbnail panel invalid in continuous mode: {v540_cont_proof}"
                )
                assert 160 <= v540_cont_proof["rtpWidth"] <= 180, f"Unexpected normal right thumbs width: {v540_cont_proof}"

                # v5.5.1 Live Proof: Collapsible Right Thumbnails (#btnCollapseRightThumbs -> #rightThumbsExpandTab), 1500% Vector ROI Zoom, & Quick Tray PDF Presenter
                v551_live_proof = page.evaluate(
                    """async () => {
                      const stageBefore = document.getElementById('stageWrap').getBoundingClientRect().width;
                      toggleRightThumbs(true);
                      await new Promise(r => requestAnimationFrame(() => r()));
                      const rtpEl = document.getElementById('rightThumbsPanel');
                      const rtpHidden = rtpEl.classList.contains('rtp-collapsed') || rtpEl.classList.contains('hidden') || Math.round(rtpEl.getBoundingClientRect().width) === 0;
                      const expTab = document.getElementById('rightThumbsExpandTab');
                      const expTabVis = !!expTab && !expTab.classList.contains('hidden') && getComputedStyle(expTab).display !== 'none';
                      const stageCollapsed = document.getElementById('stageWrap').getBoundingClientRect().width;
                      toggleRightThumbs(false);
                      await new Promise(r => requestAnimationFrame(() => r()));
                      const rtpRestored = Math.round(rtpEl.getBoundingClientRect().width) >= 170;

                      setZoomValue(15.0);
                      const z15 = getDoc().zoom;
                      _runHdZoomSharpenNow();
                      await new Promise(r => setTimeout(r, 260));
                      const hasClipTile = !!document.querySelector('#multiViewWrap .rin-hd-clip-tile');
                      setZoomValue(1.0);

                      toggleTrayFlyout();
                      const trayOpen = document.getElementById('trayFlyoutPanel').classList.contains('open');
                      const hasTrayPresentCard = !!document.querySelector('#trayFlyoutPanel .tf-present-card');
                      toggleTrayFlyout();

                      // v5.5.2 Live Checks: Zero truncated text in doc-rail, vertical ribbon, right-thumbs tip, tray presenter & collapsed sidebar-rail; 100% unified font; zero logo box-shadow
                      const docTitleEl = document.querySelector('.doc-rail-title');
                      const docTitleFull = !!docTitleEl && docTitleEl.scrollWidth <= docTitleEl.clientWidth + 1;
                      const paneTipEl = document.querySelector('#rightThumbsPanel .pane-tip');
                      const paneTipFull = !!paneTipEl && paneTipEl.scrollWidth <= paneTipEl.clientWidth + 1;
                      toggleTrayFlyout();
                      const tfPresTxt = document.querySelector('#trayFlyoutPanel .tf-present-info > span');
                      const tfPresFull = !!tfPresTxt && tfPresTxt.scrollWidth <= tfPresTxt.clientWidth + 1;
                      toggleTrayFlyout();
                      const sideRbLabelsOk = Array.from(document.querySelectorAll('.rb-tab .rb-tab-lbl')).every(el => el.scrollWidth <= el.clientWidth + 2);

                      // Test collapsing #navDrawer into sidebar-rail: .drawer-suite-tabs MUST be display:none (zero chopped buttons!)
                      const nd = document.getElementById('navDrawer');
                      const wasNdHidden = nd.classList.contains('hidden');
                      nd.classList.remove('hidden');
                      document.body.classList.add('sidebar-rail');
                      const suiteTabsHiddenInRail = getComputedStyle(document.querySelector('.drawer-suite-tabs')).display === 'none';
                      document.body.classList.remove('sidebar-rail');
                      if (wasNdHidden) nd.classList.add('hidden');

                      // 100% Unified font family across body, .mv-lbl, .fpb-mono, .cmd-kbd, .doc-rail-count
                      const bodyFont = getComputedStyle(document.body).fontFamily;
                      const unifiedFontsOk = ['.mv-lbl', '.fpb-mono', '.cmd-kbd', '.doc-rail-count'].every(sel => {
                        const e = document.querySelector(sel);
                        return !e || getComputedStyle(e).fontFamily === bodyFont;
                      });

                      // Translucent Liquid Glass (< 0.72 alpha on primary dock) & clean corner overflow clipping + zero logo box-shadow
                      const railBg = getComputedStyle(document.querySelector('.doc-rail')).backgroundColor;
                      const alphaMatch = railBg.match(/rgba\\([^,]+,[^,]+,[^,]+,\\s*([0-9.]+)\\)/);
                      const isTranslucentGlass = !!alphaMatch && parseFloat(alphaMatch[1]) <= 0.70;
                      const cleanCornerClip = ['.doc-rail', '#rightThumbsPanel', '.statusbar', '#multiViewWrap .mv-page', '#rightThumbsPanel .thumb-card'].every(sel => {
                        const e = document.querySelector(sel);
                        return !!e && getComputedStyle(e).overflow === 'hidden';
                      });
                      const brandLogo = document.querySelector('.rin-brand-logo');
                      const cleanLogoNoBox = !!brandLogo && getComputedStyle(brandLogo).boxShadow === 'none' && getComputedStyle(brandLogo).borderTopLeftRadius === '0px';

                      return {
                        rtpHidden, expTabVis, rtpRestored,
                        stageGrewOnCollapse: stageCollapsed >= stageBefore + 140,
                        z15, hasClipTile, trayOpen, hasTrayPresentCard,
                        docTitleFull, paneTipFull, tfPresFull, sideRbLabelsOk, suiteTabsHiddenInRail,
                        unifiedFontsOk, isTranslucentGlass, cleanCornerClip, cleanLogoNoBox
                      };
                    }"""
                )
                assert (
                    v551_live_proof["rtpHidden"]
                    and v551_live_proof["expTabVis"]
                    and v551_live_proof["rtpRestored"]
                    and v551_live_proof["stageGrewOnCollapse"]
                    and abs(v551_live_proof["z15"] - 15.0) < 0.01
                    and v551_live_proof["hasClipTile"]
                    and v551_live_proof["trayOpen"]
                    and v551_live_proof["hasTrayPresentCard"]
                    and v551_live_proof["docTitleFull"]
                    and v551_live_proof["paneTipFull"]
                    and v551_live_proof["tfPresFull"]
                    and v551_live_proof["sideRbLabelsOk"]
                    and v551_live_proof["suiteTabsHiddenInRail"]
                    and v551_live_proof["unifiedFontsOk"]
                    and v551_live_proof["isTranslucentGlass"]
                    and v551_live_proof["cleanCornerClip"]
                    and v551_live_proof["cleanLogoNoBox"]
                ), f"v5.5.1 live collapsible right-thumbs / 1500% Vector ROI / Quick Tray Presenter check failed: {v551_live_proof}"

                # v5.4.1 Regression Check A: Going to Trang chủ shows Tất cả công cụ, switching back to open PDF MUST auto-hide Tất cả công cụ!
                cur_doc_for_home_check = page.evaluate("activeDocId")
                page.click("#btnRibbonHome")
                page.wait_for_timeout(180)
                home_drawer_vis = page.evaluate(
                    "() => !document.getElementById('navDrawer').classList.contains('hidden') && getComputedStyle(document.getElementById('navDrawer')).display !== 'none'"
                )
                assert home_drawer_vis is True, "Expected Tất cả công cụ (#navDrawer) visible on Trang chủ!"
                page.evaluate(f"switchDocTab('{cur_doc_for_home_check}')")
                page.wait_for_timeout(200)
                pdf_drawer_auto_hidden = page.evaluate(
                    "() => document.getElementById('navDrawer').classList.contains('hidden') && getComputedStyle(document.getElementById('navDrawer')).display === 'none'"
                )
                assert pdf_drawer_auto_hidden is True, "Expected Tất cả công cụ (#navDrawer) to auto-hide when switching back to PDF!"

                # v5.4.1 Regression Check B: Alt + F4 MUST invoke requestAppExit() and MUST NOT toggle #navDrawer (whereas plain F4 toggles #navDrawer)
                page.evaluate("() => { window._spyAltF4Count = 0; window._origReqExit = requestAppExit; requestAppExit = () => { window._spyAltF4Count++; }; }")
                page.keyboard.press("Alt+F4")
                page.wait_for_timeout(80)
                alt_f4_proof = page.evaluate(
                    """() => ({
                      exitCalls: window._spyAltF4Count,
                      drawerStillHidden: document.getElementById('navDrawer').classList.contains('hidden'),
                    })"""
                )
                assert alt_f4_proof["exitCalls"] == 1 and alt_f4_proof["drawerStillHidden"] is True, (
                    f"Alt+F4 failed to invoke requestAppExit cleanly or toggled #navDrawer: {alt_f4_proof}"
                )
                page.keyboard.press("F4")
                page.wait_for_timeout(80)
                plain_f4_open = page.evaluate("() => !document.getElementById('navDrawer').classList.contains('hidden') && window._spyAltF4Count === 1")
                assert plain_f4_open is True, "Plain F4 should still toggle #navDrawer without exiting"
                page.keyboard.press("F4")
                page.wait_for_timeout(80)
                page.evaluate("() => { requestAppExit = window._origReqExit; delete window._origReqExit; delete window._spyAltF4Count; }")

                # v5.4.1 Regression Check C: Right-click on right thumbnail panel offers Deskew & Flatten for that page
                thumb_ctx_proof = page.evaluate(
                    """() => {
                      openThumbContextMenu({ clientX: 1320, clientY: 260, preventDefault(){}, stopPropagation(){} }, 0);
                      const txt = document.getElementById('rinCustomContextMenu')?.innerText || '';
                      const hasDeskew = txt.includes('Nắn thẳng Trang 1');
                      const hasFlatten = txt.includes('Làm phẳng Trang 1');
                      closeCustomContextMenu();
                      return { hasDeskew, hasFlatten, txt };
                    }"""
                )
                assert thumb_ctx_proof["hasDeskew"] and thumb_ctx_proof["hasFlatten"], (
                    f"Right-click thumbnail menu missing Deskew / Flatten options: {thumb_ctx_proof}"
                )

                # Verify Cuộn defaults to left vertical toolbar (layout-side-ribbon), bottom-right tray sits left of AI Key, and MB formatting works
                tray_and_tabs_proof = page.evaluate(
                    """() => {
                      const tray = document.querySelector('.statusbar .sb-sys-tray');
                      const keyBtn = document.getElementById('sbOcrKeyBtn');
                      const trayR = tray ? tray.getBoundingClientRect() : null;
                      const keyR = keyBtn ? keyBtn.getBoundingClientRect() : null;
                      return {
                        isSideInScroll: document.body.classList.contains('layout-side-ribbon'),
                        homeBtnLbl: document.querySelector('#btnRibbonHome .rb-home-lbl')?.textContent.trim(),
                        tabHomeLbl: document.querySelector('#rbt_home .rb-tab-lbl')?.textContent.trim(),
                        tabToolsLbl: document.querySelector('#rbt_tools .rb-tab-lbl')?.textContent.trim(),
                        trayInStatusbar: !!tray && trayR.width > 120,
                        trayLeftOfKey: !!trayR && !!keyR && trayR.right <= keyR.left + 16,
                        mbSample: formatFileSizeKB(85634),
                        cleanFnSample: cleanAutoFilenameJS('Ho_so_1_DaSua.pdf'),
                      };
                    }"""
                )
                assert tray_and_tabs_proof["isSideInScroll"], f"Cuộn must default to left side-ribbon: {tray_and_tabs_proof}"
                assert (
                    tray_and_tabs_proof["homeBtnLbl"] == "Trang chủ"
                    and tray_and_tabs_proof["tabHomeLbl"] == "Công cụ"
                    and tray_and_tabs_proof["tabToolsLbl"] == "Tác vụ"
                ), f"Home button / Tools / Tasks tab labels mismatch: {tray_and_tabs_proof}"
                assert tray_and_tabs_proof["trayInStatusbar"] and tray_and_tabs_proof["trayLeftOfKey"], (
                    f"Bottom-right statusbar tray not placed left of AI Key button: {tray_and_tabs_proof}"
                )
                assert tray_and_tabs_proof["mbSample"] == "83.63 MB" and tray_and_tabs_proof["cleanFnSample"] == "Ho so 1 DaSua.pdf", (
                    f"MB formatter or space filename cleaner mismatch: {tray_and_tabs_proof}"
                )

                s3a = SCREENSHOT_DIR / "03a_v540_continuous_full_a4_right_thumbs_1440x900.png"
                page.screenshot(path=str(s3a))
                screenshots_taken.append(s3a.name)
                step_metrics.append(_check_dom_health(page, s3a.stem))

                # 5b. Switch to Hai trang -> Keeps left vertical toolbar + Right thumbnail panel auto-shrinks (.compact-multi)
                page.evaluate("setViewMode('two')")
                page.wait_for_timeout(320)
                v540_two_proof = page.evaluate(
                    """() => {
                      const stage = document.getElementById('stageWrap').getBoundingClientRect();
                      const cards = Array.from(document.querySelectorAll('#multiViewWrap .mv-page')).slice(0, 3).map(el => el.getBoundingClientRect());
                      const rtp = document.getElementById('rightThumbsPanel');
                      const rtpRect = rtp.getBoundingClientRect();
                      return {
                        isSideInTwo: document.body.classList.contains('layout-side-ribbon'),
                        cardCount: cards.length,
                        zoom: getDoc().zoom,
                        sideBySide: cards.length >= 2 && Math.abs(cards[0].top - cards[1].top) < 10,
                        exactlyTwoPerRow: cards.length === 3 && cards[2].top >= cards[0].bottom - 2,
                        fitsStage: cards.length >= 2 && (cards[1].right - cards[0].left) <= stage.width + 4,
                        rtpVisible: getComputedStyle(rtp).display !== 'none',
                        rtpCompact: rtp.classList.contains('compact-multi'),
                        rtpWidth: Math.round(rtpRect.width),
                      };
                    }"""
                )
                assert v540_two_proof["isSideInTwo"], f"Hai trang must keep left side-ribbon: {v540_two_proof}"
                assert v540_two_proof["sideBySide"] and v540_two_proof["fitsStage"], f"Two-page layout overflow: {v540_two_proof}"
                assert v540_two_proof["exactlyTwoPerRow"], f"Hai trang must show exactly 2 pages per row: {v540_two_proof}"
                assert abs(v540_two_proof["zoom"] - 1.3) < 0.01, f"Hai trang must auto-zoom to 130%: {v540_two_proof}"
                assert v540_two_proof["rtpVisible"] and v540_two_proof["rtpCompact"] and 105 <= v540_two_proof["rtpWidth"] <= 132, (
                    f"Right thumbnail panel failed to auto-shrink in Hai trang mode: {v540_two_proof}"
                )
                s3b = SCREENSHOT_DIR / "03b_v540_two_page_compact_right_thumbs_1440x900.png"
                page.screenshot(path=str(s3b))
                screenshots_taken.append(s3b.name)
                step_metrics.append(_check_dom_health(page, s3b.stem))

                # 5c. Switch to Đa trang (4, 6, 8, 10, 12 trang) -> Menu offers 4/6/8/10/12, Toolbar returns to TOP Ribbon + compact right thumbnails
                multi_menu_proof = page.evaluate(
                    """() => {
                      openMultiPageMenu(null, document.getElementById('vm_multi'));
                      const txt = document.getElementById('rinCustomContextMenu')?.innerText || '';
                      const optsOk = [4, 6, 8, 10, 12].every(n => txt.includes(n + ' trang'));
                      closeCustomContextMenu();
                      setMultiPageCount(6);
                      const cols6 = document.getElementById('multiViewWrap').style.getPropertyValue('--mv-cols').trim();
                      const lbl6 = document.getElementById('sbMultiCntLbl')?.textContent.trim();
                      setMultiPageCount(8);
                      const cols8 = document.getElementById('multiViewWrap').style.getPropertyValue('--mv-cols').trim();
                      setMultiPageCount(10);
                      const cols10 = document.getElementById('multiViewWrap').style.getPropertyValue('--mv-cols').trim();
                      setMultiPageCount(12);
                      const cols12 = document.getElementById('multiViewWrap').style.getPropertyValue('--mv-cols').trim();
                      setMultiPageCount(4);
                      return { optsOk, cols6, lbl6, cols8, cols10, cols12 };
                    }"""
                )
                assert (
                    multi_menu_proof["optsOk"]
                    and multi_menu_proof["cols6"] == "3"
                    and multi_menu_proof["cols8"] == "4"
                    and multi_menu_proof["cols10"] == "5"
                    and multi_menu_proof["cols12"] == "6"
                ), f"Multi-Page (4/6/8/10/12) selector or grid columns failed: {multi_menu_proof}"
                page.wait_for_timeout(320)
                v540_four_proof = page.evaluate(
                    """() => {
                      const grid = document.getElementById('multiViewWrap');
                      const cards = Array.from(grid.querySelectorAll('.mv-page')).slice(0, 4).map(el => el.getBoundingClientRect());
                      const rtp = document.getElementById('rightThumbsPanel');
                      const rbTop = document.querySelector('#appRibbon .rb-top').getBoundingClientRect();
                      return {
                        viewMode: getDoc().viewMode,
                        isTopRibbon: !document.body.classList.contains('layout-side-ribbon') && rbTop.width > 900,
                        multiGridClass: grid.classList.contains('multi-grid'),
                        cols4: grid.style.getPropertyValue('--mv-cols').trim() === '4',
                        sameRow4: cards.length === 4 && Math.abs(cards[0].top - cards[3].top) < 10,
                        rtpCompact: rtp.classList.contains('compact-multi') && getComputedStyle(rtp).display !== 'none',
                      };
                    }"""
                )
                assert (
                    v540_four_proof["viewMode"] == "multi"
                    and v540_four_proof["isTopRibbon"]
                    and v540_four_proof["multiGridClass"]
                    and v540_four_proof["cols4"]
                    and v540_four_proof["sameRow4"]
                    and v540_four_proof["rtpCompact"]
                ), f"Multi-Page (4-page) top ribbon / 4-col check failed: {v540_four_proof}"
                s3c = SCREENSHOT_DIR / "03c_v540_four_page_compact_right_thumbs_1440x900.png"
                page.screenshot(path=str(s3c))
                screenshots_taken.append(s3c.name)
                step_metrics.append(_check_dom_health(page, s3c.stem))

                # 5c1b. v5.4.2 CAD Blueprint Mode: Focal-Point Cursor Zoom to 350%, Safe-Center 0px Left Clipping,
                #       1:1 0ms Middle-Mouse Button Drag Panning, and Background 4K HD Sharpening!
                page.evaluate("setViewMode('continuous')")
                page.wait_for_timeout(180)
                focal_before = page.evaluate(
                    """() => {
                      const card = document.getElementById('mvPage_0');
                      const r = card.getBoundingClientRect();
                      const fx = Math.round(r.left + r.width * 0.65);
                      const fy = Math.round(r.top + r.height * 0.55);
                      setZoomValue(3.5, fx, fy);
                      const r2 = card.getBoundingClientRect();
                      const mappedX = r2.left + r2.width * 0.65;
                      const mappedY = r2.top + r2.height * 0.55;
                      const stEl = document.getElementById('stageWrap');
                      const savedSL = stEl.scrollLeft, savedST = stEl.scrollTop;
                      // Check safe-center left-edge reachability at scrollLeft = 0 (must NOT clip negative left half!)
                      stEl.scrollLeft = 0;
                      const leftAtZero = card.getBoundingClientRect().left;
                      const stageLeft = stEl.getBoundingClientRect().left;
                      stEl.scrollLeft = savedSL;
                      return {
                        fx, fy,
                        driftX: Math.abs(mappedX - fx),
                        driftY: Math.abs(mappedY - fy),
                        zoom: getDoc().zoom,
                        leftReachable: leftAtZero >= stageLeft - 2,
                        scrollW: stEl.scrollWidth,
                        clientW: stEl.clientWidth,
                        sl0: stEl.scrollLeft,
                        st0: stEl.scrollTop,
                      };
                    }"""
                )
                assert abs(focal_before["zoom"] - 3.5) < 0.01, f"Expected 350% CAD zoom, got {focal_before}"
                assert focal_before["driftX"] <= 4.0 and focal_before["driftY"] <= 4.0, (
                    f"Focal-point cursor zoom drifted away from cursor: {focal_before}"
                )
                assert focal_before["leftReachable"] and focal_before["scrollW"] > focal_before["clientW"] + 300, (
                    f"Zoomed 350% drawing clipped left edge or failed horizontal scroll: {focal_before}"
                )

                # Press & drag Middle Mouse Wheel Button (button='middle') by (-180px, -150px) -> expect (+180px, +150px) 1:1 0ms pan!
                st_box = page.locator("#stageWrap").bounding_box()
                mx0 = st_box["x"] + st_box["width"] * 0.55
                my0 = st_box["y"] + st_box["height"] * 0.50
                page.evaluate("() => { const s = document.getElementById('stageWrap'); s.scrollLeft = 100; s.scrollTop = 120; }")
                page.mouse.move(mx0, my0)
                page.mouse.down(button="middle")
                is_panning_cls = page.evaluate("document.body.classList.contains('is-stage-panning')")
                page.mouse.move(mx0 - 180, my0 - 150, steps=6)
                mmb_pan_proof = page.evaluate(
                    """() => {
                      const s = document.getElementById('stageWrap');
                      return { sl: Math.round(s.scrollLeft), st: Math.round(s.scrollTop) };
                    }"""
                )
                page.mouse.up(button="middle")
                assert is_panning_cls is True, "Expected body.is-stage-panning active immediately on middle-mouse down!"
                assert abs(mmb_pan_proof["sl"] - 280) <= 3 and abs(mmb_pan_proof["st"] - 270) <= 3, (
                    f"Middle-mouse drag did not pan 1:1 with 0ms latency: expected (280, 270), got {mmb_pan_proof}"
                )

                # Verify 1-click CAD Blueprint Wheel-Zoom button (#btnCadWheelZoom) zooms directly on plain mouse.wheel + 4K HD background sharpen
                page.click("#btnCadWheelZoom")
                z_pre_wheel = page.evaluate("getDoc().zoom")
                page.mouse.move(mx0, my0)
                page.mouse.wheel(0, -120)
                page.wait_for_function(
                    "() => parseInt(document.querySelector('#mvPage_0 img')?.dataset.renderedDpi || '0', 10) >= 240",
                    timeout=4000,
                )
                cad_wheel_and_hd_proof = page.evaluate(
                    """() => {
                      const img = document.querySelector('#mvPage_0 img');
                      return {
                        cadBtnActive: document.getElementById('btnCadWheelZoom').classList.contains('active'),
                        zoomAfterWheel: getDoc().zoom,
                        renderedDpi: parseInt(img?.dataset.renderedDpi || '0', 10),
                      };
                    }"""
                )
                assert (
                    cad_wheel_and_hd_proof["cadBtnActive"]
                    and cad_wheel_and_hd_proof["zoomAfterWheel"] > z_pre_wheel + 0.15
                    and cad_wheel_and_hd_proof["renderedDpi"] >= 240
                ), f"CAD direct wheel zoom or background 4K HD sharpen failed: {cad_wheel_and_hd_proof}"
                page.click("#btnCadWheelZoom")
                page.evaluate("setZoomValue(1.0); document.getElementById('stageWrap').scrollLeft = 0; document.getElementById('stageWrap').scrollTop = 0;")
                page.wait_for_timeout(160)

                # 5c2. In Cuộn: clicking a tab opens a COMPACT top-left rectangular card (not stretched wide!), and Pinning shifts PDF down cleanly
                page.evaluate("setViewMode('continuous')")
                page.wait_for_timeout(260)
                page.click("#rbt_pages")
                page.wait_for_timeout(220)
                side_rb_proof = page.evaluate(
                    """() => {
                      const rbTop = document.querySelector('#appRibbon .rb-top').getBoundingClientRect();
                      const isSide = document.body.classList.contains('layout-side-ribbon');
                      const flyOpen = document.getElementById('appRibbon').classList.contains('rb-fly-open');
                      const panelRect = document.getElementById('ribbonPanel').getBoundingClientRect();
                      return {
                        isSide,
                        rbWidth: Math.round(rbTop.width),
                        rbHeight: Math.round(rbTop.height),
                        flyOpen,
                        flyPanelLeft: Math.round(panelRect.left),
                        flyPanelTop: Math.round(panelRect.top),
                        flyPanelW: Math.round(panelRect.width),
                      };
                    }"""
                )
                assert side_rb_proof["isSide"] and side_rb_proof["rbWidth"] <= 74 and side_rb_proof["rbHeight"] >= 500, (
                    f"Left vertical ribbon geometry failed: {side_rb_proof}"
                )
                assert (
                    side_rb_proof["flyOpen"]
                    and 220 <= side_rb_proof["flyPanelW"] <= 480
                    and side_rb_proof["flyPanelLeft"] <= 90
                    and side_rb_proof["flyPanelTop"] <= 24
                ), f"Side ribbon compact top-left flyout box failed (must not stretch horizontally!): {side_rb_proof}"
                s3_side = SCREENSHOT_DIR / "03e_v540_compact_topleft_flyout_1440x900.png"
                page.screenshot(path=str(s3_side))
                screenshots_taken.append(s3_side.name)
                step_metrics.append(_check_dom_health(page, s3_side.stem))

                # Pin the toolbar (#btnRibbonFlyPin) -> Verify PDF stage shifts down and 0px of page content is obscured!
                page.click("#btnRibbonFlyPin")
                page.wait_for_timeout(280)
                pin_proof = page.evaluate(
                    """() => {
                      const panel = document.getElementById('ribbonPanel').getBoundingClientRect();
                      const stage = document.getElementById('stageWrap').getBoundingClientRect();
                      const firstPg = document.querySelector('#multiViewWrap .mv-page').getBoundingClientRect();
                      const parseRgb = s => (s.match(/\\d+(\\.\\d+)?/g) || [0,0,0]).slice(0,3).map(Number);
                      const lum = ([r,g,b]) => 0.2126*r + 0.7152*g + 0.0722*b;
                      const effBg = el => { for (let e = el; e; e = e.parentElement) { const c = getComputedStyle(e).backgroundColor; if (c && !/rgba\\([^)]*,\\s*0\\)$/.test(c) && c !== 'transparent') return c; } return 'rgb(0,0,0)'; };
                      const rbBg = effBg(document.getElementById('ribbonPanel'));
                      const cvBg = effBg(document.getElementById('stageWrap'));
                      return {
                        isPinned: document.body.classList.contains('side-ribbon-pinned') && document.body.classList.contains('ribbon-is-pinned'),
                        panelBottom: Math.round(panel.bottom),
                        stageTop: Math.round(stage.top),
                        firstPgTop: Math.round(firstPg.top),
                        firstPgFits: firstPg.height <= stage.height + 2 && firstPg.width <= stage.width + 2,
                        notCovered: stage.top >= panel.bottom - 2 && firstPg.top >= panel.bottom + 8,
                        rbLum: Math.round(lum(parseRgb(rbBg))),
                        cvLum: Math.round(lum(parseRgb(cvBg))),
                      };
                    }"""
                )
                assert pin_proof["isPinned"] and pin_proof["notCovered"] and pin_proof["firstPgFits"], (
                    f"Pinned toolbar overlapped or clipped PDF page frame: {pin_proof}"
                )
                assert pin_proof["rbLum"] >= pin_proof["cvLum"] + 12, f"Dark mode toolbar/content zoning too subtle: {pin_proof}"
                s3_pin = SCREENSHOT_DIR / "03e2_v540_pinned_toolbar_shifted_pdf_1440x900.png"
                page.screenshot(path=str(s3_pin))
                screenshots_taken.append(s3_pin.name)
                step_metrics.append(_check_dom_health(page, s3_pin.stem))

                # Unpin back to default compact mode & verify 🏠 Trang chủ button opens Home screen and returns to doc
                page.click("#btnRibbonPin")
                page.wait_for_timeout(200)
                cur_doc_before_home = page.evaluate("activeDocId")
                page.click("#btnRibbonHome")
                page.wait_for_timeout(240)
                home_hub_open = page.evaluate("getComputedStyle(document.getElementById('welcomeScreen')).display !== 'none' && !document.body.classList.contains('layout-side-ribbon')")
                assert home_hub_open, "Expected #btnRibbonHome to open Trang chủ Bento Hub with top Ribbon!"
                page.evaluate(f"switchDocTab('{cur_doc_before_home}'); selectRibbonTab('home');")
                page.wait_for_timeout(240)

                # 5c3. Presentation Mode (F5) -> Fullscreen slideshow overlay + step navigation + clean exit
                page.evaluate("startPresentation(0)")
                page.wait_for_selector("#presentOverlay.open", timeout=5000)
                page.wait_for_timeout(320)
                page.evaluate("presentStep(1)")
                page.wait_for_timeout(250)
                pres_proof = page.evaluate(
                    """() => ({
                      open: document.getElementById('presentOverlay').classList.contains('open'),
                      counter: document.getElementById('presentCounter').textContent.trim(),
                      hasSrc: !!document.getElementById('presentImg').getAttribute('src'),
                    })"""
                )
                assert pres_proof["open"] and pres_proof["counter"].startswith("2 /") and pres_proof["hasSrc"], (
                    f"Presentation mode check failed: {pres_proof}"
                )
                s3_pres = SCREENSHOT_DIR / "03f_v540_presentation_mode_1440x900.png"
                page.screenshot(path=str(s3_pres))
                screenshots_taken.append(s3_pres.name)
                step_metrics.append(_check_dom_health(page, s3_pres.stem))
                page.evaluate("exitPresentation(); loadPage(0);")
                page.wait_for_timeout(200)

                # 5c4. Full VI <-> EN system language toggle in statusbar tray (preserving SVG icons, numeric labels & restoring Vietnamese)
                page.evaluate("toggleUiLanguage()")
                page.wait_for_function("() => document.documentElement.lang === 'en' && document.querySelector('#rbt_home .rb-tab-lbl')?.textContent.trim() === 'Tools'", timeout=8000)
                page.click("#rbt_home")
                page.wait_for_timeout(220)
                en_proof = page.evaluate(
                    """() => ({
                      lang: document.documentElement.lang,
                      homeBtn: document.querySelector('#btnRibbonHome .rb-home-lbl')?.textContent.trim(),
                      toolsTab: document.querySelector('#rbt_home .rb-tab-lbl')?.textContent.trim(),
                      tasksTab: document.querySelector('#rbt_tools .rb-tab-lbl')?.textContent.trim(),
                      pagesTab: document.querySelector('#rbt_pages .rb-tab-lbl')?.textContent.trim(),
                      hasSelectSvg: !!document.querySelector('#btnTool_select svg.ic'),
                      cmdTxt: document.querySelector('.cmd-search-btn .cmd-txt-wrap')?.textContent.trim(),
                      tr4Pages: _trTextJS('4 trang'),
                      tr12Pages: _trTextJS('12 trang'),
                      trCadToast: _trTextJS('📐 Đã bật Chế độ Bản vẽ CAD: Lăn chuột để Zoom tại con trỏ · Nhấn giữ con lăn chuột giữa để Kéo bản vẽ!'),
                    })"""
                )
                assert (
                    en_proof["lang"] == "en"
                    and en_proof["homeBtn"] == "Home"
                    and en_proof["toolsTab"] == "Tools"
                    and en_proof["tasksTab"] == "Tasks"
                    and en_proof["pagesTab"] == "Pages"
                    and en_proof["hasSelectSvg"]
                    and en_proof["tr4Pages"] == "4 pages"
                    and en_proof["tr12Pages"] == "12 pages"
                    and "CAD Blueprint Mode ON" in en_proof["trCadToast"]
                ), f"English UI translation or SVG preservation failed: {en_proof}"
                s3_en = SCREENSHOT_DIR / "03g_v540_english_ribbon_ui_1440x900.png"
                page.screenshot(path=str(s3_en))
                screenshots_taken.append(s3_en.name)
                step_metrics.append(_check_dom_health(page, s3_en.stem))
                page.evaluate("_closeRibbonFlyout()")

                # Switch back to Vietnamese default and verify lossless restoration
                page.evaluate("toggleUiLanguage()")
                page.wait_for_function("() => document.documentElement.lang === 'vi'", timeout=5000)
                vi_restored = page.evaluate("document.querySelector('.cmd-search-btn .cmd-txt-wrap')?.textContent.trim()")
                assert vi_restored == "Tìm công cụ & lệnh", f"Vietnamese restore mismatch: {vi_restored}"

                # 5d. Open a scanned image-only PDF -> Pin Công cụ toolbar -> Verify OCR quick bar near "So sánh" + right-side AI Vision strip
                main_doc_id = page.evaluate("activeDocId")
                scan_pdf = pathlib.Path(tmpd) / "Ho_So_Scan_OCR_Test.pdf"
                sdoc = fitz.open()
                spg = sdoc.new_page(width=595.28, height=841.89)
                pix_doc = fitz.open(sample_pdf)
                spix = pix_doc[0].get_pixmap(dpi=110)
                spg.insert_image(spg.rect, stream=spix.tobytes("jpeg"))
                pix_doc.close()
                sdoc.save(scan_pdf)
                sdoc.close()

                page.locator("#openPdfInput").set_input_files(str(scan_pdf))
                page.wait_for_function("() => activeDocId && getDoc() && getDoc().info && getDoc().info.is_scanned_likely === true", timeout=10000)
                page.evaluate("if (!document.body.classList.contains('side-ribbon-pinned')) toggleRibbonPin(); selectRibbonTab('home');")
                page.wait_for_timeout(320)
                ocr_layout_proof = page.evaluate(
                    """() => {
                      const cmp = document.getElementById('btnCompare').getBoundingClientRect();
                      const ocr = document.getElementById('ocrInlineQuickBar');
                      const ocrRect = ocr.getBoundingClientRect();
                      const aiStrip = document.getElementById('aiSmartSuggestStrip');
                      const rtp = document.getElementById('rightThumbsPanel');
                      return {
                        ocrVisible: getComputedStyle(ocr).display !== 'none' && ocrRect.width > 80,
                        nearCompare: Math.abs(ocrRect.top - cmp.top) < 16 && ocrRect.left >= cmp.right - 4,
                        aiInsideRightPanel: rtp.contains(aiStrip),
                        aiVisibleOnRight: getComputedStyle(aiStrip).display !== 'none',
                      };
                    }"""
                )
                assert all(ocr_layout_proof.values()), f"OCR quick bar / Right AI strip placement failed: {ocr_layout_proof}"
                s3d = SCREENSHOT_DIR / "03d_v540_ocr_near_compare_and_right_ai_strip_1440x900.png"
                page.screenshot(path=str(s3d))
                screenshots_taken.append(s3d.name)
                step_metrics.append(_check_dom_health(page, s3d.stem))
                page.evaluate("if (document.body.classList.contains('side-ribbon-pinned')) toggleRibbonPin();")

                # Close scanned test tab and return to main 4-page Vietnamese PDF for interactive canvas annotation tests
                scan_doc_id = page.evaluate("activeDocId")
                page.evaluate(f"closeDocTab('{scan_doc_id}'); switchDocTab('{main_doc_id}'); setTool('draw');")
                page.wait_for_timeout(300)

                ov_box = page.locator("#overlayCanvas").bounding_box()
                assert ov_box and ov_box["width"] > 200, f"Invalid overlayCanvas box: {ov_box}"

                for shp, coords in [
                    ("arrow_shape", (0.12, 0.43, 0.42, 0.43)),
                    ("rect_shape", (0.07, 0.20, 0.93, 0.36)),
                    ("oval_shape", (0.62, 0.40, 0.88, 0.50)),
                ]:
                    page.evaluate(
                        f"setTool('draw'); document.getElementById('propDrawShape').value = '{shp}'; document.getElementById('propColor').value = '#E11D48';"
                    )
                    x1 = ov_box["x"] + ov_box["width"] * coords[0]
                    y1 = ov_box["y"] + ov_box["height"] * coords[1]
                    x2 = ov_box["x"] + ov_box["width"] * coords[2]
                    y2 = ov_box["y"] + ov_box["height"] * coords[3]
                    page.mouse.move(x1, y1)
                    page.mouse.down()
                    page.mouse.move(x2, y2, steps=6)
                    page.mouse.up()

                page.evaluate("placeStamp('ĐÃ PHÊ DUYỆT', 'Ngày 08/12/2026', '#10B981')")
                page.wait_for_timeout(200)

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

                ann_types = page.evaluate("getPageAnns().map(a => a.type)")
                ann_count = len(ann_types)
                assert ann_count >= 5, f"Expected >= 5 live canvas annotations, got {ann_count}: {ann_types}"
                floating_visible = page.evaluate("getComputedStyle(document.getElementById('floatingPdfBar')).display !== 'none'")
                assert floating_visible, "Expected #floatingPdfBar to be visible when document is open!"

                s3 = SCREENSHOT_DIR / "03_viewer_split_dark_floating_bar_1440x900.png"
                page.screenshot(path=str(s3))
                screenshots_taken.append(s3.name)
                step_metrics.append(_check_dom_health(page, s3.stem))

                # 5e. Single-stage editor (#overlayCanvas): Middle-mouse drag while activeTool === 'draw' at 260% zoom MUST pan 1:1 and create ZERO stray draw annotations!
                page.evaluate("setTool('draw'); setZoomValue(2.6);")
                page.wait_for_timeout(120)
                anns_before_mmb = page.evaluate("getPageAnns().length")
                page.evaluate("() => { const s = document.getElementById('stageWrap'); s.scrollLeft = 40; s.scrollTop = 60; }")
                ov_box_z = page.locator("#stageWrap").bounding_box()
                cx0 = ov_box_z["x"] + ov_box_z["width"] * 0.5
                cy0 = ov_box_z["y"] + ov_box_z["height"] * 0.5
                page.mouse.move(cx0, cy0)
                page.mouse.down(button="middle")
                page.mouse.move(cx0 - 140, cy0 - 110, steps=5)
                page.mouse.up(button="middle")
                single_mmb_proof = page.evaluate(
                    """() => {
                      const s = document.getElementById('stageWrap');
                      return { sl: Math.round(s.scrollLeft), st: Math.round(s.scrollTop), anns: getPageAnns().length };
                    }"""
                )
                assert (
                    abs(single_mmb_proof["sl"] - 180) <= 3
                    and abs(single_mmb_proof["st"] - 170) <= 3
                    and single_mmb_proof["anns"] == anns_before_mmb
                ), f"Single-stage middle-mouse pan failed or created stray draw stroke: {single_mmb_proof}"
                page.evaluate("setZoomValue(1.0); document.getElementById('stageWrap').scrollLeft = 0; document.getElementById('stageWrap').scrollTop = 0;")
                page.wait_for_timeout(120)

                # 5f. v5.6.0 Compact Top-Left Digital Signature Pill (#signedBanner): tucked into top-left corner, 0px vertical push-down!
                main_doc_id_before_sig = page.evaluate("activeDocId")
                page.locator("#openPdfInput").set_input_files(str(signed_pdf))
                page.wait_for_function(
                    """(prevId) => typeof activeDocId !== 'undefined' && !!activeDocId && activeDocId !== prevId
                        && document.getElementById('signedBanner')?.classList.contains('open')
                        && document.querySelectorAll('#multiViewWrap .mv-page img').length >= 1
                        && document.querySelector('#multiViewWrap .mv-page img').complete""",
                    arg=main_doc_id_before_sig,
                    timeout=12000,
                )
                page.wait_for_timeout(280)
                sig_pill_proof = page.evaluate(
                    """() => {
                      const bn = document.getElementById('signedBanner');
                      const stg = document.getElementById('stageWrap');
                      const pg0 = document.querySelector('#multiViewWrap .mv-page');
                      const br = bn.getBoundingClientRect();
                      const sr = stg.getBoundingClientRect();
                      const pgTopOpen = pg0 ? pg0.getBoundingClientRect().top : 0;
                      return {
                        signedDocId: activeDocId,
                        pillOpen: bn.classList.contains('open') && getComputedStyle(bn).display !== 'none',
                        pillW: Math.round(br.width),
                        pillH: Math.round(br.height),
                        offsetLeft: Math.round(br.left - sr.left),
                        offsetTop: Math.round(br.top - sr.top),
                        pillText: document.getElementById('signedBannerTxt')?.textContent.trim() || '',
                        pgTopOpen: Math.round(pgTopOpen),
                      };
                    }"""
                )
                assert (
                    sig_pill_proof["pillOpen"]
                    and 24 <= sig_pill_proof["pillH"] <= 36
                    and 130 <= sig_pill_proof["pillW"] <= 390
                    and 0 <= sig_pill_proof["offsetLeft"] <= 26
                    and 0 <= sig_pill_proof["offsetTop"] <= 26
                    and "Chữ ký số" in sig_pill_proof["pillText"]
                ), f"v5.6.0 compact top-left signature pill geometry check failed: {sig_pill_proof}"
                s3h = SCREENSHOT_DIR / "03h_v560_compact_topleft_signature_pill_1440x900.png"
                page.screenshot(path=str(s3h))
                screenshots_taken.append(s3h.name)
                step_metrics.append(_check_dom_health(page, s3h.stem))

                sig_dismiss_proof = page.evaluate(
                    """() => {
                      const pg0 = document.querySelector('#multiViewWrap .mv-page');
                      const topBefore = pg0 ? pg0.getBoundingClientRect().top : 0;
                      dismissSignedBanner();
                      const bn = document.getElementById('signedBanner');
                      const topAfter = pg0 ? pg0.getBoundingClientRect().top : 0;
                      return {
                        dismissed: !bn.classList.contains('open') && getComputedStyle(bn).display === 'none',
                        zeroVerticalShift: Math.abs(topAfter - topBefore) <= 1.5,
                      };
                    }"""
                )
                assert sig_dismiss_proof["dismissed"] and sig_dismiss_proof["zeroVerticalShift"], (
                    f"Dismissing compact signature pill caused vertical shift or failed: {sig_dismiss_proof}"
                )
                page.evaluate(
                    """async (ids) => {
                      await closeDocTab(ids.sigId);
                      if (activeDocId !== ids.mainId) await switchDocTab(ids.mainId);
                    }""",
                    {"sigId": sig_pill_proof["signedDocId"], "mainId": main_doc_id_before_sig},
                )
                page.wait_for_timeout(200)

                # 6. Eye-Comfort Warm Paper Mode + Comments Panel
                page.evaluate("setPaperMode('warm'); openNavTab('comments');")
                page.wait_for_timeout(300)
                s4 = SCREENSHOT_DIR / "04_viewer_paper_warm_comments_1440x900.png"
                page.screenshot(path=str(s4))
                screenshots_taken.append(s4.name)
                step_metrics.append(_check_dom_health(page, s4.stem))
                page.evaluate("setPaperMode('orig'); toggleCommentsPanel();")

                # 7. About & Update History Modal (`RinPDF V5.6.0 Pro` brand title visible + full 21-version concise history + Prismatic Liquid Glass optics)
                page.evaluate("openAboutModal()")
                page.wait_for_selector("#appModal.open", timeout=5000)
                page.wait_for_timeout(250)
                about_proof = page.evaluate(
                    """() => {
                      const brand = document.getElementById('aboutAppBrandTitle');
                      const brRect = brand ? brand.getBoundingClientRect() : null;
                      const txt = brand ? brand.innerText.replace(/\\s+/g, ' ').trim() : '';
                      const aboutHasDonate = !!document.querySelector('#appModal .donate-card');
                      const aboutHasChangelog = document.querySelectorAll('#appModal .cl-entry').length > 0;
                      openChangelogModal();
                      const det = document.querySelector('#appModal details');
                      const cards = document.querySelectorAll('#appModal .cl-entry');
                      const bullets = Array.from(document.querySelectorAll('#appModal .cl-entry li'));
                      const bodyTxt = document.getElementById('modalBody')?.innerText || '';
                      const histHasDonate = !!document.querySelector('#appModal .donate-card');
                      const modalBox = document.querySelector('#appModal .modal-box');
                      const floatBar = document.getElementById('floatingPdfBar');
                      const menuDd = document.querySelector('#menuFile .menu-dropdown');
                      const menuItem = document.querySelector('#menuFile .m-item');
                      const modalBf = modalBox ? (getComputedStyle(modalBox).backdropFilter || getComputedStyle(modalBox).webkitBackdropFilter || '') : '';
                      const floatBf = floatBar ? (getComputedStyle(floatBar).backdropFilter || getComputedStyle(floatBar).webkitBackdropFilter || '') : '';
                      const menuR = menuDd ? parseFloat(getComputedStyle(menuDd).borderTopLeftRadius) : 0;
                      const itemR = menuItem ? parseFloat(getComputedStyle(menuItem).borderTopLeftRadius) : 0;
                      const menuPad = menuDd ? parseFloat(getComputedStyle(menuDd).paddingTop) : 0;
                      return {
                        brandVisible: !!brand && getComputedStyle(brand).display !== 'none' && brRect.width > 120 && brRect.height >= 18,
                        brandText: txt,
                        startsWithRinPDF: txt.startsWith('RinPDF'),
                        hasV560: txt.includes('V5.6.0 Pro'),
                        aboutOnlyCopyrightDonate: aboutHasDonate && !aboutHasChangelog && !histHasDonate,
                        detailsOpen: !!det && det.open === true,
                        changelogCardCount: cards.length,
                        conciseBulletsOk: bullets.length >= 21 && bullets.every(li => li.innerText.trim().length <= 95),
                        hasV390: bodyTxt.includes('v3.9.0 Pro'),
                        hasV100: bodyTxt.includes('v1.0.0 Pro'),
                        modalHasOpticalBlur: modalBf.includes('blur') && modalBf.includes('saturate'),
                        floatBarHasOpticalBlur: floatBf.includes('blur') && floatBf.includes('saturate'),
                        concentricMenuGeometry: Math.abs(menuR - (itemR + menuPad)) <= 1.0,
                      };
                    }"""
                )
                assert (
                    about_proof["brandVisible"]
                    and about_proof["startsWithRinPDF"]
                    and about_proof["hasV560"]
                    and about_proof["aboutOnlyCopyrightDonate"]
                    and about_proof["detailsOpen"]
                    and about_proof["changelogCardCount"] == 21
                    and about_proof["conciseBulletsOk"]
                    and about_proof["hasV390"]
                    and about_proof["hasV100"]
                    and about_proof["modalHasOpticalBlur"]
                    and about_proof["floatBarHasOpticalBlur"]
                    and about_proof["concentricMenuGeometry"]
                ), f"About modal brand title, 21-version concise changelog, or Liquid Glass optical check failed: {about_proof}"
                s7 = SCREENSHOT_DIR / "07_about_concise_changelog_1440x900.png"
                page.screenshot(path=str(s7))
                screenshots_taken.append(s7.name)
                step_metrics.append(_check_dom_health(page, s7.stem))
                page.evaluate("closeModal()")

                # 8. Settings Modal: Realtime Engines card is HIDDEN while 39 silent background engines run active!
                page.evaluate("openSettingsModal()")
                page.wait_for_selector("#appModal.open", timeout=5000)
                page.wait_for_timeout(250)
                silent_eng_proof = page.evaluate(
                    """() => ({
                      hasEngBodyInSettings: !!document.getElementById('realtimeEnginesBody'),
                      modalHasEngCardTitle: (document.getElementById('modalBody')?.innerText || '').includes('Động cơ lõi xử lý Realtime'),
                      rawEngineKeys: Object.keys((sysStatus && sysStatus.engines) || {}).length,
                      readyEngines: countReadyRealtimeEngines((sysStatus && sysStatus.engines) || {}),
                    })"""
                )
                assert (
                    not silent_eng_proof["hasEngBodyInSettings"]
                    and not silent_eng_proof["modalHasEngCardTitle"]
                    and silent_eng_proof["rawEngineKeys"] >= 39
                    and silent_eng_proof["readyEngines"] >= 28
                ), f"Expected Settings engine card hidden and >= 39 silent engines active: {silent_eng_proof}"
                s8 = SCREENSHOT_DIR / "08_settings_32_engines_dark_1440x900.png"
                page.screenshot(path=str(s8))
                screenshots_taken.append(s8.name)
                step_metrics.append(_check_dom_health(page, s8.stem))
                page.evaluate("closeModal()")

                # 9. Organize Pages Grid -> Delete Page 4 -> Undo restores 4 pages
                page.evaluate("openOrganizeGrid()")
                page.wait_for_selector("#organizeOverlay.active", timeout=5000)
                page.wait_for_timeout(450)
                s9 = SCREENSHOT_DIR / "09_organize_pages_grid_1440x900.png"
                page.screenshot(path=str(s9))
                screenshots_taken.append(s9.name)
                step_metrics.append(_check_dom_health(page, s9.stem))

                page.evaluate("window.confirm = () => true;")
                page.evaluate("deletePageImmediate(3)")
                page.wait_for_function("() => getDoc().info.page_count === 3", timeout=6000)
                page.evaluate("closeOrganizeGrid(true); loadPage(1);")
                page.wait_for_timeout(200)
                page.evaluate("undoAnn()")
                page.wait_for_function("() => getDoc().info.page_count === 4", timeout=6000)
                page.evaluate("loadPage(0)")
                page.wait_for_timeout(200)

                # 10. Print Modal -> Default original content only (no markup option) + Booklet + F4 + Export Print-Ready PDF
                page.evaluate("printCurrentPdf()")
                page.wait_for_selector("#prPaperSize", timeout=8000)
                page.wait_for_timeout(350)
                pr_clean = page.evaluate(
                    """() => ({
                      noCommentsSelect: !document.getElementById('prCommentsMode'),
                      noMarkupText: !document.getElementById('appModal').innerText.includes('In kèm chú thích'),
                      hasOrigContent: document.getElementById('appModal').innerText.includes('Nội dung tài liệu gốc'),
                    })"""
                )
                assert all(pr_clean.values()), f"Print modal original-only requirement failed: {pr_clean}"
                page.select_option("#prPaperSize", "F4")
                page.select_option("#prLayout", "booklet")
                page.evaluate("renderPrintPreview()")
                page.wait_for_timeout(300)
                page.evaluate("executePrintJob(true)")
                page.wait_for_function("() => document.getElementById('prExecMsg').innerText.includes('Đã xuất tệp PDF chuẩn in')", timeout=10000)
                s10 = SCREENSHOT_DIR / "10_print_booklet_export_1440x900.png"
                page.screenshot(path=str(s10))
                screenshots_taken.append(s10.name)
                step_metrics.append(_check_dom_health(page, s10.stem))
                # Clean up exported print PDF from RinPDF_Output
                pr_saved = page.evaluate("document.querySelector('#prExecMsg [data-saved-path]')?.getAttribute('data-saved-path') || ''")
                if pr_saved:
                    pathlib.Path(pr_saved).unlink(missing_ok=True)
                page.evaluate("closeModal()")

                # 11–13. Multi-Viewport & Wordmark Zero-Clip Checks: 1366x768, 1024x768, 390x844
                page.evaluate("openSuiteTab('convert')")
                for vw, vh, tag in [
                    (1366, 768, "11_laptop_1366x768"),
                    (1024, 768, "12_tablet_1024x768"),
                    (390, 844, "13_mobile_390x844"),
                ]:
                    page.set_viewport_size({"width": vw, "height": vh})
                    if vw <= 500:
                        page.evaluate("if (!document.getElementById('navDrawer').classList.contains('hidden')) toggleNavDrawer();")
                    page.wait_for_timeout(300)
                    sp = SCREENSHOT_DIR / f"{tag}.png"
                    page.screenshot(path=str(sp))
                    screenshots_taken.append(sp.name)
                    step_metrics.append(_check_dom_health(page, tag))

                # 14. Standalone System Tray Mini Bento Window (/tray @ 380x560, 200% HiDPI)
                tray_ctx = browser.new_context(viewport={"width": 380, "height": 560}, device_scale_factor=2.0)
                tray_page = tray_ctx.new_page()
                tray_page.on("console", lambda msg: console_errors.append(msg.text) if msg.type == "error" else None)
                tray_page.on("pageerror", lambda exc: page_errors.append(str(exc)))
                tray_page.goto(f"{base_url}/tray", wait_until="networkidle")
                tray_page.wait_for_timeout(300)
                s14 = SCREENSHOT_DIR / "14_standalone_tray_380x560.png"
                tray_page.screenshot(path=str(s14))
                screenshots_taken.append(s14.name)
                step_metrics.append(_check_dom_health(tray_page, s14.stem, check_wordmark=False))
                tray_ctx.close()

                # 15. Hiệu ứng mở / tắt ứng dụng phóng to · thu nhỏ (dừng khung hình giữa chừng để xác minh)
                anim_ctx = browser.new_context(viewport={"width": 1440, "height": 900}, device_scale_factor=1.0)
                anim_page = anim_ctx.new_page()
                anim_page.on("console", lambda msg: console_errors.append(msg.text) if msg.type == "error" else None)
                anim_page.on("pageerror", lambda exc: page_errors.append(str(exc)))
                anim_page.goto(base_url, wait_until="domcontentloaded")
                open_proof = anim_page.evaluate(
                    """() => {
                      const a = document.body.getAnimations().find(x => x.animationName === 'rinAppOpen');
                      return { openArmed: document.documentElement.classList.contains('rin-app-opening'), hasOpenAnim: !!a };
                    }"""
                )
                anim_page.wait_for_timeout(1400)
                close_proof = anim_page.evaluate(
                    """async () => {
                      const opened = !document.documentElement.classList.contains('rin-app-opening');
                      const ms = window._rinPlayCloseAnimation();
                      await new Promise(r => requestAnimationFrame(() => r()));
                      const a = document.body.getAnimations().find(x => x.animationName === 'rinAppClose');
                      if (a) { a.pause(); a.currentTime = 150; }
                      const cs = getComputedStyle(document.body);
                      return { openCleaned: opened, closeMs: ms, hasCloseAnim: !!a,
                               midOpacity: parseFloat(cs.opacity), midTransform: cs.transform,
                               secondCallMs: window._rinPlayCloseAnimation() };
                    }"""
                )
                assert open_proof["openArmed"] and open_proof["hasOpenAnim"], f"Open zoom animation missing: {open_proof}"
                assert close_proof["openCleaned"], f"Open animation class not cleaned up: {close_proof}"
                assert close_proof["hasCloseAnim"] and close_proof["closeMs"] > 0 and close_proof["secondCallMs"] == 0, f"Close animation failed: {close_proof}"
                assert 0.05 < close_proof["midOpacity"] < 0.95 and close_proof["midTransform"].startswith("matrix("), f"Close animation mid-frame invalid: {close_proof}"
                s15 = SCREENSHOT_DIR / "15_app_close_zoom_animation_midframe_1440x900.png"
                anim_page.screenshot(path=str(s15))
                screenshots_taken.append(s15.name)
                anim_ctx.close()

                browser.close()
        finally:
            srv.shutdown()

    summary = {
        "version": app_mod.APP_VERSION,
        "console_errors": console_errors,
        "page_errors": page_errors,
        "http_5xx": http_5xx,
        "wcag_contrast": contrast_reports,
        "context_menu_edge_proof": context_menu_edge_proof,
        "screenshots": screenshots_taken,
        "steps": step_metrics,
    }
    METRICS_FILE.write_text(json.dumps(summary, ensure_ascii=False, indent=2), encoding="utf-8")

    assert not console_errors, f"Browser console errors detected: {console_errors}"
    assert not page_errors, f"Uncaught page errors detected: {page_errors}"
    assert not http_5xx, f"HTTP 5xx responses detected: {http_5xx}"
    for m in step_metrics:
        assert m["brokenImgsCount"] == 0, f"Broken images in {m['step']}: {m['brokenImgs']}"
        assert m["wordmarkOk"] is True, f"RinPDF wordmark/header clipped in {m['step']}: {m['wordmarkDetail']}"
        assert m["docOverflowX"] <= 0, f"Horizontal overflow in {m['step']}: {m['docOverflowX']}px"
    for crep in contrast_reports:
        assert crep["zeroPureBlackBg"] is True, f"Pure #000000 background detected in {crep['theme']}"
        assert len(crep["results"]) == 7, f"Expected 7 WCAG probes in {crep['theme']}, got {len(crep['results'])}"
        for item in crep["results"]:
            assert item["pass"] is True, f"WCAG 2.1 AA contrast failure in {crep['theme']} -> {item}"

    print(
        f"[2026 UI & WCAG AA AUDIT PASSED] {len(screenshots_taken)} screenshots captured, "
        f"WCAG 2.1 AA contrast verified (Dark+Light), Context Menu edge-flip 0px overflow, "
        f"RinPDF wordmark 0px clip across 390px..1440px, 0 console/page/5xx errors!"
    )


if __name__ == "__main__":
    main()
