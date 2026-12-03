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
