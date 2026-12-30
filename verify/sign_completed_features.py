#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
RinPDF Pro — Automatic Cryptographic Completed-Feature Sign-Lock Engine (`sign_completed_features.py`).

Cryptographically signs (SHA-256 + HMAC-SHA256 deterministic seal) all finalized Python backend
functions, Frontend JS controllers, and Brand RGBA binary assets into `verify/feature_signatures.json`.

Any accidental edit or regression to a signed completed module immediately fails `--verify` and
`LOCK-24` in `verify_regression_locks.py` (invoked by `BUILD_SETUP_1CLICK.bat`, `BUILD_PORTABLE_EXE.bat`,
and GitHub Actions CI) unless explicitly re-signed via `python verify/sign_completed_features.py --sign`.
"""

import argparse
import ast
import hashlib
import hmac
import json
import pathlib
import re
import sys
from typing import Any, Dict, List, Tuple

for _st in (sys.stdout, sys.stderr):
    if hasattr(_st, "reconfigure"):
        try:
            _st.reconfigure(encoding="utf-8", errors="replace")
        except Exception:
            pass

ROOT_DIR = pathlib.Path(__file__).resolve().parent.parent
APP_PY = ROOT_DIR / "src" / "rinpdf_app.py"
MANIFEST_PATH = ROOT_DIR / "verify" / "feature_signatures.json"

# Deterministic project seal domain key (tamper-evident integrity seal across CRLF/LF checkouts)
_SIGN_LOCK_DOMAIN_KEY = b"RinPDF-Pro-Completed-Feature-SignLock-v1::Ban-QLDADTXDCTNN-TP.DN"

# Comprehensive registry of finalized & verified feature modules (75+ locked symbols & assets)
SIGNED_FEATURE_GROUPS: Dict[str, List[Tuple[str, str]]] = {
    "01_win_dwm_titlebar_and_native_fullscreen": [
        ("py", "_win_resolve_dark_theme"),
        ("py", "_win_apply_dwm_titlebar_theme"),
        ("py", "_win_sync_all_rinpdf_titlebars"),
        ("py", "_win_set_hwnd_fullscreen"),
        ("py", "api_win_theme"),
        ("py", "api_win_fullscreen"),
        ("js", "applyTheme"),
        ("js", "_setNativeWindowFullscreen"),
        ("js", "_syncFullscreenUi"),
        ("js", "toggleFullscreen"),
    ],
    "02_direct_open_coldstart_inno_and_safe_cleanup": [
        ("py", "_resolve_cli_pdf_arg"),
        ("py", "_try_forward_to_running_instance"),
        ("py", "_is_valid_frozen_rinpdf_exe"),
        ("py", "cleanup_old_update_artifacts"),
        ("py", "generate_inno_setup_script"),
    ],
    "03_tdi_ribbon_narrow_rail_and_right_thumbs_collapse": [
        ("js", "switchDocTab"),
        ("js", "_setLeftToolDrawerVisible"),
        ("js", "toggleRibbonPin"),
        ("js", "toggleRibbonCollapsed"),
        ("js", "toggleRightThumbs"),
        ("js", "_syncRightThumbsExpandTab"),
        ("js", "_syncFloatingPdfBarCenter"),
        ("js", "toggleSidebarRail"),
        ("js", "openSuiteTab"),
        ("js", "openNavTab"),
        ("js", "openThumbContextMenu"),
        ("js", "orgRotateSelected"),
    ],
    "04_cad_2000_vector_roi_zoom_mmb_pan_and_smooth_swap": [
        ("py", "_compute_effective_render_dpi"),
        ("py", "api_doc_render_page_clip"),
        ("js", "_computeViewerPageBox"),
        ("js", "_getMultiGridDims"),
        ("js", "changeZoom"),
        ("js", "setZoomValue"),
        ("js", "toggleCadWheelZoomMode"),
        ("js", "_upgradeImgToHdSilently"),
        ("js", "_runHdZoomSharpenNow"),
        ("js", "_clearAllVectorClipTiles"),
        ("js", "_applyVectorClipToContainer"),
        ("js", "renderMultiPageView"),
    ],
    "05_pro_pdf_presenter_suite_and_quick_tray": [
        ("js", "startPresentation"),
        ("js", "exitPresentation"),
        ("js", "presentGo"),
        ("js", "presentStep"),
        ("js", "togglePresentLaser"),
        ("js", "togglePresentInk"),
        ("js", "clearPresentInk"),
        ("js", "changePresentZoom"),
        ("js", "resetPresentZoom"),
        ("js", "setPresentAutoPlay"),
        ("js", "togglePresentBlankScreen"),
        ("js", "_guardPresentationOverlayMouse"),
        ("js", "openTrayContextMenu"),
    ],
    "06_vector_deskew_005_and_cad_safe_4corner_flatten": [
        ("py", "_vectorized_dual_axis_skew_deg"),
        ("py", "_estimate_skew_angle"),
        ("py", "estimate_page_skew_deg"),
        ("py", "_is_genuine_photo_sheet_quad"),
        ("py", "_detect_document_quad"),
        ("py", "_flatten_illumination"),
        ("py", "straighten_and_flatten_page_image"),
        ("py", "rotate_page_content_deg"),
        ("py", "auto_deskew_pdf_pages"),
        ("py", "api_doc_detect_page_quad"),
        ("py", "api_doc_auto_deskew"),
        ("py", "api_doc_straighten_page"),
        ("js", "openAutoDeskewModal"),
        ("js", "_onDeskewSliderInput"),
        ("js", "runAutoDeskew"),
        ("js", "deskewSinglePageQuick"),
        ("js", "openStraightenModal"),
        ("js", "runStraightenChoice"),
    ],
    "07_smart_compression_naming_and_original_print": [
        ("py", "_compress_pdf_smart"),
        ("py", "format_file_size_kb"),
        ("py", "safe_filename"),
        ("py", "unique_output_path"),
        ("js", "executePrintJob"),
    ],
    "08_pades_token_signing_squircle_logo_and_inpaint": [
        ("py", "_sign_pdf_bytes_with_windows_token"),
        ("py", "auto_clean_logo_image"),
        ("py", "inpaint_ink_blots_on_page"),
        ("asset", "assets/rinpdf_logo.png"),
        ("asset", "assets/rinpdf_logo.ico"),
    ],
    "09_localhost_security_guards_and_alt_f4_exit": [
        ("py", "_guard_localhost_and_origin"),
        ("py", "_is_allowed_github_download_url"),
        ("js", "requestAppExit"),
    ],
    "10_bilingual_vi_en_i18n_core": [
        ("js", "_splitCoreJS"),
        ("js", "_lookupCoreI18nJS"),
        ("js", "_trOneJS"),
        ("js", "_trTextJS"),
        ("js", "_trDialogJS"),
    ],
    "11_v552_crop_extract_save_paste_print_textedit_flatten": [
        ("py", "api_doc_crop_page"),
        ("py", "api_doc_extract_pages"),
        ("py", "api_doc_save_edits"),
        ("py", "api_doc_paste_pages"),
        ("py", "_build_print_sheets_pdf"),
        ("py", "api_doc_inspect_text_at"),
        ("py", "api_doc_apply_direct_text_edit"),
        ("py", "_full_embedded_font_for_text"),
        ("py", "api_doc_capture_region"),
        ("py", "_true_quad_aspect_wh"),
        ("py", "_warp_perspective_4pts"),
        ("js", "_openCropScopeModal"),
        ("js", "runCropWithScope"),
        ("js", "copyThumbPages"),
        ("js", "pasteThumbPages"),
        ("js", "copyCaptureImage"),
        ("js", "showRegionCaptureModal"),
        ("js", "renderUpdateModalContent"),
        ("js", "openAboutModal"),
        ("js", "openChangelogModal"),
    ],
    "12_v560_prismatic_liquid_glass_compact_sig_and_crash_guards": [
        ("py", "_inspect_doc_session"),
        ("py", "_prune_stale_export_jobs"),
        ("py", "_strip_pdf_signatures_to_file"),
        ("py", "api_doc_strip_signatures"),
        ("py", "api_doc_export_start"),
        ("js", "updateSignedBanner"),
        ("js", "dismissSignedBanner"),
        ("js", "inspectSignaturesQuick"),
        ("js", "setQuickBatchTarget"),
        ("js", "renderBatchQueueViews"),
        ("js", "scheduleQueuePollLoop"),
        ("asset", "assets/rinpdf_logo.svg"),
    ],
}


def _extract_js_function_canonical(src_lf: str, fn_name: str) -> str:
    pat = re.compile(rf"(?:async\s+)?function\s+{re.escape(fn_name)}\s*\([^)]*\)\s*\{{", re.M)
    m = pat.search(src_lf)
    if not m:
        raise KeyError(f"Missing JS function '{fn_name}' in src/rinpdf_app.py")
    start = m.start()
    depth = 0
    started = False
    for idx in range(m.end() - 1, len(src_lf)):
        ch = src_lf[idx]
        if ch == "{":
            depth += 1
            started = True
        elif ch == "}":
            depth -= 1
            if started and depth == 0:
                body = src_lf[start : idx + 1]
                # Normalize per-line trailing spaces & leading indentation for stable cross-OS hashing
                lines = [ln.strip() for ln in body.split("\n") if ln.strip()]
                return "\n".join(lines)
    raise ValueError(f"Unclosed braces in JS function '{fn_name}'")


def _compute_current_records() -> Tuple[str, List[Dict[str, str]]]:
    src_lf = APP_PY.read_text(encoding="utf-8-sig").replace("\r\n", "\n")
    tree = ast.parse(src_lf, filename=str(APP_PY))

    app_version = ""
    py_nodes: Dict[str, ast.AST] = {}
    for node in tree.body:
        if isinstance(node, ast.Assign):
            for t in node.targets:
                if isinstance(t, ast.Name) and t.id == "APP_VERSION" and isinstance(node.value, ast.Constant):
                    app_version = str(node.value.value)
        elif isinstance(node, (ast.FunctionDef, ast.AsyncFunctionDef)):
            py_nodes[node.name] = node

    # Fallback walk for nested/decorated top-level defs if not in direct body
    for node in ast.walk(tree):
        if isinstance(node, (ast.FunctionDef, ast.AsyncFunctionDef)) and node.name not in py_nodes:
            py_nodes[node.name] = node

    records: List[Dict[str, str]] = []
    for group_id, items in sorted(SIGNED_FEATURE_GROUPS.items()):
        for kind, symbol in items:
            if kind == "py":
                if symbol not in py_nodes:
                    raise KeyError(f"Missing Python function '{symbol}' in src/rinpdf_app.py (group {group_id})")
                canonical_bytes = ast.unparse(py_nodes[symbol]).replace("\r\n", "\n").encode("utf-8")
            elif kind == "js":
                canonical_bytes = _extract_js_function_canonical(src_lf, symbol).encode("utf-8")
            elif kind == "asset":
                asset_p = ROOT_DIR / symbol
                if not asset_p.is_file():
                    raise FileNotFoundError(f"Missing signed asset '{symbol}' (group {group_id})")
                canonical_bytes = asset_p.read_bytes()
                if asset_p.suffix.lower() in {".svg", ".xml", ".txt", ".json", ".html", ".css", ".js", ".md"}:
                    canonical_bytes = canonical_bytes.replace(b"\r\n", b"\n")
            else:
                raise ValueError(f"Unsupported sign-lock kind: {kind}")

            digest = hashlib.sha256(canonical_bytes).hexdigest()
            msg = f"{group_id}|{kind}|{symbol}|{digest}".encode("utf-8")
            sig = hmac.new(_SIGN_LOCK_DOMAIN_KEY, msg, hashlib.sha256).hexdigest()
            records.append({
                "group": group_id,
                "kind": kind,
                "symbol": symbol,
                "sha256": digest,
                "signature_hmac_sha256": sig,
            })

    return app_version, records


def _compute_master_seal(records: List[Dict[str, str]]) -> str:
    canonical_rows = "\n".join(
        f"{r['group']}|{r['kind']}|{r['symbol']}|{r['sha256']}|{r['signature_hmac_sha256']}"
        for r in sorted(records, key=lambda x: (x["group"], x["kind"], x["symbol"]))
    )
    return hmac.new(_SIGN_LOCK_DOMAIN_KEY, canonical_rows.encode("utf-8"), hashlib.sha256).hexdigest()


def sign_manifest(manifest_path: pathlib.Path = MANIFEST_PATH) -> Dict[str, Any]:
    app_version, records = _compute_current_records()
    seal = _compute_master_seal(records)
    payload: Dict[str, Any] = {
        "schema": "rinpdf.completed-feature-signlock.v1",
        "signed_app_version": app_version,
        "algorithm": "AST/JS-Canonical-SHA256 + HMAC-SHA256",
        "group_count": len(SIGNED_FEATURE_GROUPS),
        "locked_symbol_count": len(records),
        "manifest_seal_hmac_sha256": seal,
        "records": records,
    }
    manifest_path.write_text(json.dumps(payload, indent=2, ensure_ascii=False) + "\n", encoding="utf-8")
    return payload


def verify_manifest(manifest_path: pathlib.Path = MANIFEST_PATH) -> Tuple[int, int, str]:
    if not manifest_path.is_file():
        raise AssertionError(
            f"Missing cryptographic sign-lock manifest: {manifest_path}. "
            f"Run `python verify/sign_completed_features.py --sign` after authorized changes."
        )
    saved = json.loads(manifest_path.read_text(encoding="utf-8-sig"))
    saved_records = saved.get("records") or []
    expected_seal = _compute_master_seal(saved_records)
    if not hmac.compare_digest(str(saved.get("manifest_seal_hmac_sha256", "")), expected_seal):
        raise AssertionError("Manifest master HMAC-SHA256 seal is invalid (feature_signatures.json was manually edited)!")

    _, live_records = _compute_current_records()
    saved_map = {(r["group"], r["kind"], r["symbol"]): r for r in saved_records}
    live_map = {(r["group"], r["kind"], r["symbol"]): r for r in live_records}

    missing_keys = sorted(set(saved_map) - set(live_map))
    added_keys = sorted(set(live_map) - set(saved_map))
    tampered: List[str] = []

    for key, live_rec in sorted(live_map.items()):
        sav_rec = saved_map.get(key)
        if not sav_rec:
            continue
        if (
            not hmac.compare_digest(sav_rec["sha256"], live_rec["sha256"])
            or not hmac.compare_digest(sav_rec["signature_hmac_sha256"], live_rec["signature_hmac_sha256"])
        ):
            tampered.append(f"{key[0]} :: {key[1]}:{key[2]} (expected {sav_rec['sha256'][:12]}..., got {live_rec['sha256'][:12]}...)")

    if missing_keys or added_keys or tampered:
        details = []
        if tampered:
            details.append("Modified signed features:\n  - " + "\n  - ".join(tampered))
        if missing_keys:
            details.append(f"Removed signed entries: {missing_keys}")
        if added_keys:
            details.append(f"Unsigned new registry entries: {added_keys}")
        raise AssertionError(
            "CRYPTOGRAPHIC FEATURE SIGN-LOCK VIOLATION!\n"
            + "\n".join(details)
            + "\n(Finalized features are sign-locked against accidental edits. Only re-sign via "
            "`python verify/sign_completed_features.py --sign` when an explicit user request modifies that module.)"
        )

    return len(SIGNED_FEATURE_GROUPS), len(live_records), expected_seal[:16]


def main() -> int:
    ap = argparse.ArgumentParser(description="Sign or verify finalized RinPDF Pro features.")
    ap.add_argument("--sign", action="store_true", help="Compute & write verify/feature_signatures.json")
    ap.add_argument("--verify", action="store_true", help="Verify all finalized features match signed hashes (default)")
    args = ap.parse_args()

    if args.sign:
        payload = sign_manifest(MANIFEST_PATH)
        print(
            f"[SIGN-LOCK OK] Signed {payload['locked_symbol_count']} finalized symbols/assets across "
            f"{payload['group_count']} feature groups for RinPDF {payload['signed_app_version']} "
            f"(seal={payload['manifest_seal_hmac_sha256'][:16]}...)"
        )
        return 0

    groups, count, seal_short = verify_manifest(MANIFEST_PATH)
    print(f"[SIGN-LOCK VERIFIED] {count}/{count} signed symbols intact across {groups} feature groups (seal={seal_short}...)")
    return 0


if __name__ == "__main__":
    sys.exit(main())
