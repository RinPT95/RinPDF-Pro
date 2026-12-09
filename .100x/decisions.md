# Architectural & Verification Decisions Log (`.100x/decisions.md`)

## D1 — Canonical Shape Type Alignment (`#propDrawShape` ↔ Canvas ↔ PyMuPDF)
- **Context:** `<select id="propDrawShape">` in `HTML_TEMPLATE` used option values `"free"`, `"arrow"`, `"line"`, `"rect"`, `"oval"`, whereas `ovCanvas` mouse handlers, `redrawOverlay()`, and `api_doc_save_edits()` expected `"draw"`, `"arrow_shape"`, `"line_shape"`, `"rect_shape"`, `"oval_shape"`. This caused the entire Draw tool (`Ctrl+G`) to push unrecognized annotation types that neither rendered nor saved.
- **Decision:** Standardize `<select id="propDrawShape">` option values to `"draw"`, `"arrow_shape"`, `"line_shape"`, `"rect_shape"`, `"oval_shape"`, AND add backward-compatible normalization (`_normAnnShapeType`) in both JS (`redrawOverlay`) and Python (`api_doc_save_edits` / `api_doc_print_job`) so any legacy/external annotation payload with `"free"`/`"arrow"`/`"line"`/`"rect"`/`"oval"` also renders and saves cleanly.

## D2 — Safe Path & HTML Escaping in Vanilla JS Templates (`encodePathArg` + `escHtml`)
- **Context:** `encodeURIComponent(path)` leaves single quotes `'` unencoded, breaking inline `onclick="openPdfByPath('${encodeURIComponent(p)}', true)"` attributes whenever a Windows username or filename contains `'`. Additionally, unescaped PDF metadata/TOC/attachment/filename strings interpolated into `.innerHTML` could corrupt DOM if they contain `<`, `>`, or `"`.
- **Decision:** Introduce `escHtml(s)` and `encodePathArg(p)` (`encodeURIComponent(String(p || "")).replace(/'/g, "%27")`) in `HTML_TEMPLATE` and apply them across all dynamic path attributes and user/PDF-controlled labels. `decodeURIComponent("%27")` natively returns `"'"`, preserving 100% compatibility with `openPdfByPath` and `openFolderPath`.

## D3 — Complete Snapshot Undo, RWLock Guards, Temp Cleanup & Dirty State Discipline
- **Context:** `api_doc_attachments` and `api_doc_update_meta` mutated the session PDF without calling `_push_doc_snapshot()`, preventing `Ctrl+Z` undo. `api_doc_apply_background`, `api_doc_apply_watermark`, and `api_doc_apply_header_footer` did not return `updated_doc`. Multiple mutation routes read `info["path"]` outside `_RWGuard(DOC_RW_LOCK, write=False)` and could leak `.tmp_*.pdf` on exception. On the frontend, `openInlineTextEditor()` prematurely set `st.isDirty = true` even when cancelled with `Escape`, while 4-point dewarp, bookmarks, and attachments mutated the session PDF without calling `markDocDirty(st)`.
- **Decision:**
  1. Add `_push_doc_snapshot(doc_id, action_label)` to `api_doc_attachments` (add/delete) and `api_doc_update_meta`.
  2. Return `updated_doc` (`_inspect_doc_session(doc_id)`) from `apply_background`, `apply_watermark`, `apply_header_footer`, `attachments`, and `update_meta`, and sync on frontend.
  3. Acquire `_RWGuard(DOC_RW_LOCK, write=False)` when reading `OPEN_DOCS[doc_id]` and wrap temp output files in `try ... finally: tmp_out.unlink(missing_ok=True)`.
  4. Defer `markDocDirty()` in inline text editing until non-empty text is actually committed in `commitInlineText()`, and call `markDocDirty(st)` after 4-pt dewarp, bookmark add/delete, and attachment add/delete.

## D4 — Print Markup Parity, Unicode Underline Safety & Page Deletion Guard
- **Context:** `toggleDeleteCurrentPage()` allowed marking every page of a PDF for deletion on the frontend (failing only on Save). `api_doc_print_job` only rendered `highlight`, `draw`, `text`, `note`, and `image`/`signature`, skipping `underline`, `strike`, `rect_shape`, `oval_shape`, `line_shape`, `arrow_shape`, `stamp`, `eraser`, and `deleted_pages`. `api_doc_save_edits` used `fitz.get_text_length(ln, fontname="helv")` for underlined text, which raises `ValueError` or miscalculates width on Vietnamese characters outside Latin-1.
- **Decision:**
  1. Block marking the last remaining non-deleted page in `toggleDeleteCurrentPage()` with a clear Vietnamese toast.
  2. Extract shared vector/annotation rendering helper `_render_annotations_onto_fitz_page(page, p_anns, font_paths)` used by both `api_doc_save_edits` and `api_doc_print_job`, using `fitz.Font(fontfile=use_font).text_length(ln, fontsize=fs_pt)` for accurate Unicode underline width and adding `LiberationSans-BoldItalic.ttf` / `arialbi.ttf` support. Filter `deleted_pages` during `api_doc_print_job` when `include_markup` is enabled.

## D5 — Version-Agnostic `BUILD_SETUP_1CLICK.bat` & `httpx2` PyInstaller Bundling
- **Context:** `BUILD_SETUP_1CLICK.bat` hardcoded `5.2.1` in `Setup_RinPDF_Pro_v5.2.1.exe`, which breaks after running `PUSH_TO_GITHUB_1CLICK.bat` to bump versions. Also `google-genai >= 1.x` / `httpx2` requires `--hidden-import "httpx2"` alongside `httpx` in PyInstaller.
- **Decision:** Parse `#define MyAppVersion` dynamically in `BUILD_SETUP_1CLICK.bat`, synchronize version strings in `tools/push_github.ps1`, consolidate duplicate `v5.2.1 Pro` entries in `APP_CHANGELOG`, and add `--hidden-import "httpx2"` to `BUILD_SETUP_1CLICK.bat`, `BUILD_PORTABLE_EXE.bat`, and `.github/workflows/build-windows-release.yml`.

## D6 — Fix `ReferenceError: buildResultBanner is not defined` in Print-Ready PDF Export
- **Context:** Static AST/regex call-graph verification across `HTML_TEMPLATE` uncovered that `executePrintJob(true)` ("Xuất PDF chuẩn in") called `buildResultBanner(d)`, which was never defined anywhere in the codebase — causing a runtime `ReferenceError` after the backend had already generated the print sheet PDF.
- **Decision:** Implement `buildResultBanner(d)` right above `executePrintJob()` with HTML-escaped filename/message (`_escapeHtmlSafe`) and single-quote-safe path arguments (`encodePathArg`), providing Download, Open Folder, and Open in Tab actions.

## D7 — Auto-Update Asset Picker Rejects Non-GitHub URLs Up Front
- **Context:** Property `B6.P1` planted a `Setup_RinPDF_Pro_v5.3.0.exe` asset hosted on `evil.example.com` before the genuine GitHub asset. `_pick_best_release_asset` scored both 100 and returned the first (untrusted) one; the download worker later rejected it via `_is_allowed_github_download_url`, so auto-update silently failed instead of using the valid GitHub asset.
- **Decision:** Filter assets through `_is_allowed_github_download_url` inside the picker (defence in depth; the download-time check is kept). `can_auto` remains platform-dependent (Windows only), so the property asserts name + trusted origin rather than `can_auto`.

## D8 — Deprecated `unload` Listener & Print Export Banner Visibility (found by Playwright UI audit)
- **Context:** Real Chromium logged `Permissions policy violation: unload is not allowed in this document` (Chromium/WebView2 are removing `unload`). Screenshot `06_print_booklet_export` showed the export result banner's buttons clipped below the fold of the scrollable settings column. Screenshot `08_settings` showed a duplicated "Chưa nhập … (Chưa nhập — tự nhập tay)" key status label.
- **Decision:** Keep `pagehide` as the primary close signal and register `unload` only when `document.permissionsPolicy/featurePolicy.allowsFeature("unload")` is true; `scrollIntoView` the banner after export; de-duplicate the key status label and HTML-escape the masked key.

## D9 — Robust Single-Pass JS Tokenizer in `test_05`
- **Context:** `test_05_zero_undefined_js_functions_in_html_template` stripped template/double/single-quoted strings and comments in separate passes, so an apostrophe inside a comment or a quote inside a regex literal desynchronised the scanner and reported the phantom call `PDF(`.
- **Decision:** Replace with a single-pass alternation tokenizer (comments, template literals, single-line strings consumed in source order). Mutation check: deleting `function buildResultBanner` still makes `test_05` fail.

## D10 — Independent Code Judge Cold-Review Hardening (`Ready to ship`)
- **Context:** Independent `code_judge` subagent reviewed the working tree against baseline `2ba9478`, verification suite, and screenshots, returning verdict **Ready to ship** (0 BLOCKER, 0 MAJOR) along with defense-in-depth recommendations. Static AST walk across all 27 `DOC_RW_LOCK` writers confirmed **zero** `read -> write` lock nesting anywhere in `src/rinpdf_app.py`.
- **Decision:**
  1. Isolate per-annotation rendering inside `_render_annotations_onto_fitz_page` (`try/except (KeyError, TypeError, ValueError, IndexError)`) and guard `int(idx_s)` in `api_doc_print_job` so a single malformed annotation item never aborts Save or Print.
  2. Always exclude `deleted_pages` in `api_doc_print_job` even when `comments_mode == "document"` (page deletion is structural).
  3. Extend `_RWGuard(DOC_RW_LOCK, write=False)` + `finally: tmp_out.unlink(missing_ok=True)` to `api_doc_rotate_pages` and `api_doc_crop_page`.
  4. Tighten `_is_allowed_github_download_url` on `github.com` URLs to `https://github.com/rinpt95/.../releases/download/...` (still supporting GitHub repo renames + official `githubusercontent.com` CDNs).
  5. Strengthen `S1.P1` (legacy shape alias vector verification), `B5.P2` (real production mutant), `test_02` (exact booklet sheet count after page deletion), and `test_05` (`${fn(...)}` template-literal call scanning).
## D11 — Precision Extraction of New `RP` 3D Glass Squircle Logo (Zero White Background, Zero Bottom Text)
- **Context:** The user provided a high-resolution studio brand image (`image.png`) featuring the rounded-square 3D Glass `RP` mark (Cyan circuit `R` + Ruby folded-page `P`) on a white studio background with `"RinPDF / PDF ENGINE · 2026"` underneath, and asked to remove the background, preserve the rounded corners, and keep ONLY the `RP` icon (excluding all text below). Furthermore, `_get_or_create_app_ico_path()` previously searched `Path(__file__).parent / "rinpdf_logo.ico"` (inside `src/`), missing `assets/rinpdf_logo.ico` in source runs and regenerating the legacy `v5.0` rectangle logo via `generate_app_icon()`.
- **Decision:**
  1. Detect the exact square bounding box of the upper `RP` squircle icon (`y < text_top_row`), fit a 4× supersampled anti-aliased superellipse/rounded-rectangle alpha mask tight to the Cyan–Ruby outer rim, and decontaminate edge pixels against white so zero white halo remains on dark `#0B0E14` or light `#F4F6FA` backgrounds.
  2. Export `assets/rinpdf_logo.png` (`512×512` RGBA), `assets/rinpdf_logo.ico` (`256..16` multi-size RGBA), `assets/rinpdf_logo.svg`, and installer bitmaps `assets/wizard_banner.bmp` & `assets/wizard_small.bmp`.
  3. Update `_get_or_create_app_ico_path()`, `generate_app_icon()`, `/api/brand/logo.png`, and PyInstaller `--add-data` flags so every surface (EXE, Taskbar, System Tray, Header, Bento Hub, Mini Flyout, Context Menu, About Modal) renders the exact new `RP` 3D Glass logo.

## D12 — Universal Vietnamese Auto-Detection & Multi-Encoding Synchronization (`NFC` / `NFD` / `Windows-1258` / `VNI` / `TCVN3`)
- **Context:** Vietnamese PDFs produced across agencies use heterogeneous encodings (`Unicode NFC`, decomposed `Unicode NFD / Windows-1258`, legacy `TCVN3 / .VnTime`, and `VNI-Windows`), causing copy, search, direct text edit (`edit_pdf`), bookmark display, and Word/Excel/Markdown export to render inconsistent or garbled diacritics across different files. Meanwhile, `UI_I18N_MAP` only covered 13 toolbar IDs.
- **Decision:**
  1. Implement `normalize_vietnamese_text(text, font_hint="")` in Python and `normalizeVietnameseTextJS(text)` in JS: automatically detect `.Vn*` (TCVN3) and `VNI-*` font hints as well as statistical TCVN3/VNI byte/digram signatures, transcode to Unicode, normalize combining accents to canonical `NFC`, strip soft-hyphens/zero-width artifacts, and map legacy `.Vn*`/`VNI-*` font names to Unicode `Times New Roman` / `Arial`.
  2. Synchronize 100% of the application UI to unified Vietnamese by default (`ui_lang = "vi"`, `<html lang="vi">`, `vie+eng` OCR auto-pick, and full `data-i18n` coverage when switching language).

## D13 — 2026 Dark Mode-First Design System Tokens & 16 Lightweight 3D Glass SVG Icons
- **Context:** Must implement the 2026 UI/UX Master Prompt (`#0B0E14` / `#131822` / `#1B2230` / `#242D3E` 4-tier surfaces, `#E6EDF3` soft white text, `#0EA5E9→#38BDF8` Cyan + `#E11D48→#FB7185` Ruby accents, `1px` rim lighting, soft ambient shadows, WCAG 2.1 AA contrast, zero `#000000` / `#FFFFFF` / purple-on-dark anti-patterns) and 16 custom 3D Glass tool icons without bloating bundle size or dropping below 60fps.
- **Decision:** Centralize all design tokens in `:root` / `body.theme-dark` / `body.theme-light` + independent PDF Paper Reading Mode (`paper-orig`, `paper-warm`, `paper-dark`), default fresh sessions to Dark Mode-First while preserving 1-click Dark/Light/System switching, and render the 16 3D Glass icons via a single inline `<svg>` gradient/filter sprite + `ic3d()` helper (`< 24 KB`, HiDPI crisp at 100%–300%, 0 external requests).

## D14 — Three Synchronized Surfaces (`Full Workspace` ↔ `System Tray Mini Flyout` ↔ `Custom Glass Context Menu`)
- **Context:** Users need both deep workspace editing and non-intrusive quick batch conversion / progress monitoring, plus a custom frameless glass context menu that never overflows screen edges.
- **Decision:**
  1. Add a thread-safe Background Batch Queue manager (`/api/queue/status`, `/api/queue/enqueue`, `/api/queue/control`) sharing live job progress across Full Workspace, the pinned/popover **Mini Bento Tray Flyout** (`#trayFlyoutPanel` & standalone `/tray` view), and Windows System Tray (`--minimized-tray` / `Minimize to Tray`).
  2. Build a unified `CustomGlassContextMenu` (`border-radius: 12px`, `backdrop-filter: blur(16px)`, viewport collision clamping for both root menu and horizontal `Chuyển đổi nhanh ▸` submenu, keyboard `ArrowUp/Down/Right/Esc/Enter` support) serving PDF canvas, page thumbnails, recent files, and Tray right-click actions.

## D15 — 100x Smoothness, Anti-Lag & Anti-Crash Runtime Optimizations
- **Context:** Rapid scrolling, rapid zooming, or opening multi-hundred-page PDFs can stall the UI if superseded `/page/<idx>` requests pile up or all page images mount eagerly.
- **Decision:**
  1. Cancel superseded single-page & continuous-page HTTP fetches immediately via `AbortController` and decode images off-main-thread (`img.decode()`) before swap.
  2. Virtualize Continuous Scroll and Organize Grid page images with `IntersectionObserver` (`rootMargin: "600px"`), throttle canvas overlay pointer moves via `requestAnimationFrame`, and cap `PAGE_RENDER_CACHE` by both slot count (`160`) and total RAM (`96 MB`).
  3. Guard `requestAppExit()` with active background queue & dirty-document checks so in-flight conversions are never silently killed.

## D16 — Concise Update Action (`Cập nhật phần mềm`) & Scannable Release Changelog (`v5.3.0 Pro`)
- **Context:** User requested shortening update menu/button labels to `"Cập nhật phần mềm"` and making the version history much more concise and scannable.
- **Decision:** Unify update triggers across Menubar, Bento Hub, Tray/Context Menu, Command Palette, and Modal header to `"Cập nhật phần mềm"`, and condense `APP_CHANGELOG` into crisp, single-line bullet highlights with collapsible older versions.
