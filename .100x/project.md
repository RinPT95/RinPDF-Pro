# RinPDF Pro v5.2.1 — 100x Engineering Specification (`.100x/project.md`)

## 0. Pre-Flight

- **Goal:** Audit, fix all logic/UI/security/concurrency/packaging bugs in **RinPDF Pro v5.2.1** (`src/rinpdf_app.py` + build/release tooling), formally & empirically verify every block with executable properties + mutation checks + multi-viewport Playwright UI tests + independent Judge review, and package a clean GitHub-ready repository (`RinPT95/RinReadPDF-Pro`).
- **User Asks:**
  1. Decompose the system into small controllable blocks (*Chia nhỏ task*).
  2. Fix bugs & execute real automated + property verification with planted-bug checks (*Code & tự xác minh*).
  3. Run independent cross-review via a separate subagent Judge until "Ready to ship" (*Review chéo độc lập*).
  4. Audit real UI & capture multi-viewport Light/Dark screenshots (*Kiểm thử UI & chụp màn hình*).
  5. Deliver a comprehensive verification report, packaged `.zip`, and Vietnamese GitHub deployment & usage guide (*Báo cáo chi tiết & đóng gói*).
- **Riskiest Unknown:** Frontend HTML5 Canvas overlay ↔ Backend PyMuPDF coordinate/type contract (`HTML_TEMPLATE` JS ↔ `/api/doc/<doc_id>/save_edits` & `/api/doc/<doc_id>/print_job`) and Windows path/DOM escaping when filenames or folders contain quotes (`'`, `"`) or HTML metacharacters (`<`, `>`, `&`).
- **Must-Not-Break Invariants:**
  - `APP_NAME == "RinPDF"` and `APP_VERSION` matching `'APP_VERSION\s*=\s*"([0-9]+(?:\.[0-9]+)*)'` (`"5.2.1 Pro"`).
  - Zero leaked API keys (`AIzaSy...` or `AQ....`) anywhere in repository files.
  - `python -W error::SyntaxWarning -m py_compile src/rinpdf_app.py` exits `0`.
  - `python src/rinpdf_app.py --selftest` exits `0` (`100% OK`).
  - Embedded `<script>` in `HTML_TEMPLATE` passes `node --check` with zero syntax errors; `>Cộng đồng<` never appears in `HTML_TEMPLATE`.
  - Author credits (`Tiến Phạm`), repository target (`RinPT95/RinReadPDF-Pro`), and all 30 Realtime Engines remain intact.

---

## 1. Block Decomposition & 6 Formal Properties per Block

### Block B1 — Document Session, RWLock Concurrency & Atomic Snapshot History
- **Scope:** `_ReadWriteLock`, `_RWGuard`, `OPEN_DOCS`, `DOC_HISTORY`, `_next_blank_doc_filename`, `_push_doc_snapshot`, `api_doc_create_blank`, `api_doc_undo`, `api_doc_redo`, `api_doc_mark_dirty`, and all document-mutating Flask routes (`rotate_pages`, `redact`, `apply_background`, `bookmarks`, `attachments`, `insert_pages`, `replace_page`, `reorder_pages`, `enhance_page`, `crop_page`, `apply_watermark`, `apply_header_footer`, `update_meta`, `straighten_page`, `inpaint_erase`, `strip_signatures`, `save_edits`).
- **State:** `OPEN_DOCS: dict[doc_id, DocMeta]`, `DOC_HISTORY: dict[doc_id, {undo: list[Path], redo: list[Path]}]`, `_readers: int`, `_writer: bool`, `_waiting_writers: int`, and session PDF bytes on disk.
- **Transitions:** `create_blank` / `open` → `mutate` (pushes pre-mutation snapshot to `undo`, clears `redo`, atomically replaces session PDF, invalidates `PAGE_RENDER_CACHE`, returns fresh `updated_doc`) → `undo` (moves current state to `redo`, restores top of `undo`) → `redo` (moves current state to `undo`, restores top of `redo`).
- **Preconditions:** `doc_id` exists in `OPEN_DOCS`; session `path` exists on disk; reader/writer lock acquired before accessing or replacing `info["path"]`.
- **Postconditions:** Every mutation route (including `attachments` add/delete and `update_meta`, plus `apply_background`, `apply_watermark`, `apply_header_footer`) records an undo snapshot prior to overwriting `session_path`, cleans up temporary `.tmp_*.pdf` files in `finally`, and returns `updated_doc` with accurate `undo_count`, `redo_count`, `size_kb`, and `page_count`.
- **Invariants:**
  - `not (_writer and _readers > 0)` at all times in `_ReadWriteLock`.
  - `len(DOC_HISTORY[doc_id]["undo"]) <= MAX_DOC_SNAPSHOTS` (15).
  - Sequential blank PDFs never collide with open untitled docs (`Tài liệu mới 1.pdf`, `Tài liệu mới 2.pdf`, ...).
  - No orphaned `.tmp_*.pdf` files remain in `TEMP_DIR` when a mutation raises or returns an error.
- **Liveness:** Writer preference (`_waiting_writers > 0` blocks new readers) prevents writer starvation under heavy concurrent page rendering.

### Block B2 — Structural Page Operations & Non-Destructive PDF Signature Parser
- **Scope:** `toggleDeleteCurrentPage`, `deleteSinglePageQuick`, `api_doc_delete_pages`, `api_doc_reorder_pages`, `api_doc_redact`, `_scan_pdf_signatures_fast`, `api_doc_strip_signatures`.
- **State:** Multi-page PyMuPDF `fitz.Document`, frontend `st.deletedPages: Set<int>`, PDF XRef objects (`/Type /Sig`, `/Subtype /Widget /FT /Sig`, `/ByteRange`).
- **Transitions:** Mark page deleted / delete page immediately / reorder / true-redact / strip digital signatures.
- **Preconditions:** Document has `page_count >= 1`; deleting a subset of pages requires `len(remaining_pages) >= 1`.
- **Postconditions:**
  - Neither frontend `toggleDeleteCurrentPage()` nor backend `api_doc_delete_pages()` / `api_doc_save_edits()` allows deleting 100% of pages (`remaining >= 1`).
  - `_scan_pdf_signatures_fast` detects PKCS#7/CMS signatures via PDF object/XRef parsing without calling `page.get_text()`, preserving raw signed byte ranges.
  - `api_doc_redact` permanently removes underlying text spans inside redacted rectangles via `apply_redactions()`.
- **Invariants:** Valid PDF xref table after every structural edit; `0 <= currentPage < page_count`.
- **Liveness:** `_scan_pdf_signatures_fast` completes in bounded `O(xref_length)` time without full-page rasterization.

### Block B3 — Canvas Overlay Editor, Draw Shapes, Dirty Tracking & Save/Print Pipeline
- **Scope:** `#propDrawShape` (`HTML_TEMPLATE`), `ovCanvas` mouse/pointer handlers, `redrawOverlay()`, `openInlineTextEditor()`, `markDocDirty()`, `api_doc_save_edits()`, `api_doc_print_job()`.
- **State:** `st.annotations: dict[page_idx, list[Ann]]`, `st.redoAnnotations`, `st.deletedPages`, `st.isDirty`, `activeTool`, `#propDrawShape.value`.
- **Transitions:**
  - Select shape in `#propDrawShape` → drag on `ovCanvas` → push normalized annotation `[0..1]` → render preview in `redrawOverlay()` → commit vector/text/image into PDF via `api_doc_save_edits()` or print markup via `api_doc_print_job()`.
  - Mutate document via 4-point dewarp, bookmark add/delete, or attachment add/delete → `markDocDirty(st)` updates `st.isDirty = true`, tab dirty dot `●`, and backend dirty flag.
- **Preconditions:** Coordinates normalized in `[0, 1]`; `type` belongs to canonical set `{"highlight", "underline", "strike", "draw", "line_shape", "arrow_shape", "rect_shape", "oval_shape", "eraser", "text", "note", "stamp", "image", "signature"}`.
- **Postconditions:**
  - Every option in `#propDrawShape` (`draw`, `arrow_shape`, `line_shape`, `rect_shape`, `oval_shape`) produces a visible live stroke on `ovCanvas`, persists in `st.annotations`, renders into saved PDF (`api_doc_save_edits`), and renders when printing with markup (`api_doc_print_job`).
  - Underlined Vietnamese Unicode text in `api_doc_save_edits` computes line width safely without throwing `ValueError` on non-Latin1 glyphs, and bold+italic Vietnamese text selects a valid bold-italic font (`LiberationSans-BoldItalic.ttf` / `arialbi.ttf` fallback).
  - Opening inline text editor (`openInlineTextEditor`) and pressing `Escape` without typing does NOT falsely mark a clean document as dirty.
  - Applying manual 4-pt dewarp, adding/deleting bookmarks, or adding/deleting attachments marks the document dirty so closing the tab prompts to save.
- **Invariants:** Canonical annotation `type` set is identical across `<select id="propDrawShape">`, `ovCanvas` mouse handlers, `redrawOverlay()`, `api_doc_save_edits()`, and `api_doc_print_job()`.
- **Liveness:** All canvas redraws and PDF vector commits finish synchronously per page without external network calls.

### Block B4 — Frontend DOM Escaping & Safe Windows Path Dispatch
- **Scope:** `escHtml()`, `escJsSingleQuote()` / `encodePathArg()`, inline `onclick` handlers (`openPdfByPath`, `openFolderPath`, `pickDiscoveredModel`), dynamic HTML renderers (recent files, tabs, TOC/bookmarks, attachments, digital signatures, metadata, unlock result).
- **State:** Arbitrary file paths and PDF metadata strings containing `'`, `"`, `\`, `<`, `>`, `&`, parentheses, brackets, and Vietnamese Unicode.
- **Transitions:** Server JSON (`recent_files`, `saved_path`, `toc`, `attachments`, `signatures`, `metadata`) → HTML template string → browser DOM & click dispatch.
- **Preconditions:** Any untrusted/filesystem string may contain `'` (e.g. `C:\Users\Tien's PC\Hop_Dong_(2026).pdf`) or `<script>` / `"`.
- **Postconditions:**
  - `encodePathArg(p)` encodes `'` → `%27` in addition to `encodeURIComponent(p)`, guaranteeing zero JS syntax breaks inside single-quoted `onclick="..."` attributes while `decodeURIComponent(...)` recovers the exact original path.
  - `escHtml(s)` escapes `&`, `<`, `>`, `"`, `'` in dynamic labels/titles/filenames, preventing DOM corruption and XSS.
- **Invariants:** `decodeURIComponent(encodePathArg(s)) === String(s)` for all Unicode & punctuation strings `s`, and `encodePathArg(s).includes("'") === false`.
- **Liveness:** Pure `O(n)` string transformation.

### Block B5 — AI / Gemini Resilience, JSON Auto-Repair, LRU Cache & Offline NotebookLM Export
- **Scope:** `_normalize_gemini_model_id`, `_parse_ai_json_safely`, `_ai_cache_get` / `_ai_cache_set`, `_build_local_notebooklm_markdown`, `api_doc_export_notebooklm`.
- **State:** `SETTINGS["gemini_model"]`, `_AI_RESPONSE_CACHE` (OrderedDict, max 96, TTL 1800s), PDF text/tables/headings.
- **Transitions:** Model ID normalization → AI response JSON extraction/repair → cache store/lookup → NotebookLM Markdown / `.docx` / `.xlsx` generation (AI or 100% offline fallback).
- **Preconditions:** Explicit user-chosen valid Gemini model IDs must stay locked unless deprecated/retired (`gemini-1.5-*`, `gemini-2.0-*`, `gemini-pro`).
- **Postconditions:**
  - Valid models (`gemini-2.5-flash`, `gemini-2.5-pro`, `gemini-3-flash-preview`, `gemini-3.1-pro-preview`) are never silently downgraded; legacy `gemini-1.5-*` / `gemini-2.0-*` map cleanly to `gemini-2.5-flash`.
  - `_parse_ai_json_safely` recovers valid dicts from markdown fences, trailing commas, and unescaped inner newlines.
  - Offline NotebookLM export produces structured Vietnamese Markdown, `.docx`, and `.xlsx` without requiring an API key.
- **Invariants:** `len(_AI_RESPONSE_CACHE) <= _AI_CACHE_MAX_ITEMS`.
- **Liveness:** All external HTTP probes enforce explicit socket timeouts (`<= 35s`) and retry bounds.

### Block B6 — Auto-Update Semver/Installer Picker & Windows/GitHub Release Tooling
- **Scope:** `_parse_semver_tuple`, `_pick_best_release_asset`, `APP_CHANGELOG`, `BUILD_SETUP_1CLICK.bat`, `BUILD_PORTABLE_EXE.bat`, `tools/push_github.ps1`, `.github/workflows/build-windows-release.yml`, `.gitignore`.
- **State:** Version strings (`APP_VERSION`, `#define MyAppVersion`, Git tags `vX.Y.Z`), GitHub Release assets list, PyInstaller spec flags.
- **Transitions:** Version bump (`push_github.ps1`) → local 1-click build (`BUILD_SETUP_1CLICK.bat` / `BUILD_PORTABLE_EXE.bat`) or GitHub Actions workflow (`build-windows-release.yml`) → auto-update check (`_pick_best_release_asset`).
- **Preconditions:** `APP_VERSION` in `src/rinpdf_app.py` and `MyAppVersion` in `installer/RinPDF_Setup.iss` share the numeric semver prefix.
- **Postconditions:**
  - `BUILD_SETUP_1CLICK.bat` dynamically reads `MyAppVersion` from `installer/RinPDF_Setup.iss` instead of hardcoding `5.2.1`, so building any future bumped version succeeds without manual `.bat` edits.
  - `tools/push_github.ps1` updates `<title>`, `welcomeVerLbl`, and selftest version assertions consistently when bumping versions.
  - PyInstaller commands include both `--hidden-import "httpx"` and `--hidden-import "httpx2"` for full `google-genai` compatibility.
  - `_pick_best_release_asset` strictly prefers `Setup_*.exe` (`score >= 100`) over `.zip` packages or portable binaries.
- **Invariants:** Zero hardcoded stale version mismatch across `src/rinpdf_app.py`, `installer/RinPDF_Setup.iss`, and `BUILD_SETUP_1CLICK.bat`.
- **Liveness:** CI syntax, secret-scan, selftest, and JS `node --check` complete deterministically in `< 30s`.

---

## 2. Critical Seams Verified

| Seam ID | Producer → Consumer | Contract Checked |
| :--- | :--- | :--- |
| **S1** | `#propDrawShape` (`HTML_TEMPLATE`) → `ovCanvas` `mousedown` → `redrawOverlay()` → `api_doc_save_edits()` & `api_doc_print_job()` | Canonical shape `type` values (`draw`, `arrow_shape`, `line_shape`, `rect_shape`, `oval_shape`) match 1-to-1 across DOM, Canvas preview, PDF vector saver, and Print markup renderer. |
| **S2** | Flask JSON paths (`saved_path`, `recent_files`, `output_dir`) → JS `encodePathArg()` → inline `onclick="openPdfByPath('...')"` | Single quotes `'`, backslashes `\`, spaces, and Unicode survive round-trip encoding without breaking HTML/JS attributes. |
| **S3** | Flask mutation endpoints (`attachments`, `bookmarks`, `update_meta`, `apply_background`, `apply_watermark`, `apply_header_footer`, `enhance_page`) → JS `syncUpdatedDoc()` & `markDocDirty()` | Every disk mutation snapshots undo history, returns fresh `updated_doc`, and marks tab dirty when appropriate. |
| **S4** | `tools/push_github.ps1` → `src/rinpdf_app.py` + `installer/RinPDF_Setup.iss` → `BUILD_SETUP_1CLICK.bat` + `.github/workflows/build-windows-release.yml` | Version regexes, Inno Setup output filename (`Setup_RinPDF_Pro_v<ver>.exe`), and `--selftest` assertions stay synchronized across version bumps. |
