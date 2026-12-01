# -*- coding: utf-8 -*-
r"""
===============================================================================
RinPDF Pro v5.2.0 — Phần Mềm Đọc, Chỉnh Sửa, Làm Phẳng & Chuyển Đổi PDF Toàn Diện
Copyright © Tiến Phạm - Ban Quản lý dự án đầu tư xây dựng công trình Nông nghiệp TP. Đồng Nai
Facebook: https://www.facebook.com/rinnpham.81/
Donate Cafe: 6696669669 — MB Bank (Ngân hàng TMCP Quân Đội)
===============================================================================
Kiến trúc: Desktop Local HTTP Web App (Flask + PyMuPDF + OpenCV + Pillow + Gemini AI)
Việt hóa 100% — Kết hợp giao diện hiện đại (chế độ Sáng / Tối) với bảng công cụ 4 nhóm:
  • Tất cả công cụ  • Chỉnh sửa  • Chuyển đổi  • Ký điện tử (Điền & Ký)
Hỗ trợ mở trực tiếp tệp PDF từ tham số dòng lệnh (đặt làm trình đọc PDF mặc định Windows):
    RinPDF.exe "C:\Duong\Dan\File.pdf"
===============================================================================
"""

import os
import re
import io
import sys
import csv
import math
import json
import uuid
import time
import base64
import shutil
import atexit
import ctypes
import socket
import zlib
import zipfile
import urllib.request
import logging
import tempfile
import traceback
import platform
import threading
import subprocess
import webbrowser
import unicodedata
from collections import OrderedDict
from concurrent.futures import ThreadPoolExecutor, as_completed
from datetime import datetime
from pathlib import Path
from typing import List, Dict, Any, Optional, Tuple

from flask import Flask, request, jsonify, send_file, Response


class _SafeFallbackStream:
    """Bảo vệ tuyệt đối sys.stdout / sys.stderr trên Windows PyInstaller --windowed (tránh lỗi cp1252 'charmap' & NoneType)."""
    encoding = "utf-8"
    errors = "replace"

    def __init__(self, wrapped=None):
        self._wrapped = wrapped

    def write(self, s):
        if not s:
            return 0
        txt = str(s)
        if self._wrapped is None:
            return len(txt)
        try:
            return self._wrapped.write(txt)
        except UnicodeEncodeError:
            enc = getattr(self._wrapped, "encoding", None) or "ascii"
            safe_txt = txt.encode(enc, errors="replace").decode(enc, errors="replace")
            try:
                return self._wrapped.write(safe_txt)
            except Exception:
                return len(txt)
        except Exception:
            return len(txt)

    def flush(self):
        if self._wrapped is not None:
            try:
                self._wrapped.flush()
            except Exception:
                pass

    def isatty(self):
        return False


def _ensure_utf8_stdio() -> None:
    """Ép sys.stdout và sys.stderr luôn dùng UTF-8 (errors='replace') và không bao giờ bị None trên bản đóng gói --windowed."""
    for attr in ("stdout", "stderr"):
        st = getattr(sys, attr, None)
        if st is None:
            setattr(sys, attr, _SafeFallbackStream(None))
            continue
        try:
            if hasattr(st, "reconfigure"):
                st.reconfigure(encoding="utf-8", errors="replace")
                continue
        except Exception:
            pass
        if not isinstance(st, _SafeFallbackStream):
            setattr(sys, attr, _SafeFallbackStream(st))


def _safe_print(*args, **kwargs) -> None:
    """In log an toàn tuyệt đối với tiếng Việt có dấu trên mọi mã hóa Windows (cp1252/cp1258/utf-8/windowed)."""
    try:
        print(*args, **kwargs)
    except Exception:
        try:
            sep = kwargs.get("sep", " ")
            end = kwargs.get("end", "\n")
            msg = sep.join(str(a) for a in args) + end
            safe_msg = msg.encode("ascii", errors="replace").decode("ascii")
            st = kwargs.get("file") or sys.stdout
            if st is not None:
                st.write(safe_msg)
        except Exception:
            pass


_ensure_utf8_stdio()

# --- Nạp các thư viện xử lý lõi (an toàn khi thiếu gói tùy chọn) ---
try:
    import fitz  # PyMuPDF
except ImportError:
    _safe_print("LỖI: Chưa cài đặt PyMuPDF. Hãy chạy lệnh: pip install pymupdf")
    sys.exit(1)

try:
    import numpy as np
    HAS_NUMPY = True
except ImportError:
    np = None
    HAS_NUMPY = False

try:
    import cv2
    HAS_CV2 = True
except ImportError:
    cv2 = None
    HAS_CV2 = False

try:
    from PIL import Image, ImageDraw, ImageFont, ImageEnhance
    HAS_PIL = True
except ImportError:
    Image = None
    HAS_PIL = False

try:
    from docx import Document
    from docx.shared import Cm, Pt, RGBColor
    from docx.enum.text import WD_ALIGN_PARAGRAPH
    from docx.enum.table import WD_TABLE_ALIGNMENT, WD_ALIGN_VERTICAL
    from docx.oxml import OxmlElement, parse_xml
    from docx.oxml.ns import qn, nsdecls
    HAS_PYTHON_DOCX = True
except ImportError:
    HAS_PYTHON_DOCX = False

try:
    from pdf2docx import Converter as Pdf2DocxConverter
    HAS_PDF2DOCX = True
except ImportError:
    HAS_PDF2DOCX = False

try:
    import openpyxl
    from openpyxl.styles import Font as XlFont, Alignment as XlAlign, PatternFill as XlFill, Border as XlBorder, Side as XlSide
    HAS_OPENPYXL = True
except ImportError:
    openpyxl = None
    HAS_OPENPYXL = False

try:
    from pptx import Presentation
    from pptx.util import Inches
    HAS_PPTX = True
except ImportError:
    Presentation = None
    HAS_PPTX = False

try:
    import pytesseract
    HAS_OCR = True
except ImportError:
    pytesseract = None
    HAS_OCR = False

try:
    from google import genai
    from google.genai import types as genai_types
    HAS_GENAI = True
except ImportError:
    genai = None
    genai_types = None
    HAS_GENAI = False

HAS_WIN32COM = False
if platform.system() == "Windows":
    try:
        import pythoncom
        import win32com.client
        HAS_WIN32COM = True
    except ImportError:
        HAS_WIN32COM = False

# Thiết lập thư mục dữ liệu WebView2 có quyền ghi trước khi import pywebview (chống crash khi cài trong C:\Program Files!)
if platform.system() == "Windows":
    try:
        _wv2_dir = Path(os.environ.get("LOCALAPPDATA") or str(Path.home())) / "RinPDF" / "WebView2Data"
        _wv2_dir.mkdir(parents=True, exist_ok=True)
        os.environ.setdefault("WEBVIEW2_USER_DATA_FOLDER", str(_wv2_dir))
    except Exception:
        pass

try:
    import webview  # pywebview — Cửa sổ Desktop độc lập (WebView2 Native, không hiện Microsoft Edge!)
    HAS_WEBVIEW = True
except Exception:
    webview = None
    HAS_WEBVIEW = False


# ==============================================================================
# CẤU HÌNH HỆ THỐNG, BẢN QUYỀN & NHẬT KÝ CẬP NHẬT
# ==============================================================================
APP_NAME = "RinPDF"
APP_VERSION = "5.2.0 Pro"
COPYRIGHT_TEXT = "Copyright © Tiến Phạm - Ban Quản lý dự án đầu tư xây dựng công trình Nông nghiệp TP. Đồng Nai"
FACEBOOK_URL = "https://www.facebook.com/rinnpham.81/"
GITHUB_OWNER = "RinPT95"
GITHUB_REPO = "RinReadPDF-Pro"
GITHUB_REPO_URL = f"https://github.com/{GITHUB_OWNER}/{GITHUB_REPO}"
GITHUB_RELEASES_URL = f"{GITHUB_REPO_URL}/releases"
DEFAULT_GEMINI_API_KEY = ""  # Không nhúng sẵn API Key (bảo mật mã nguồn mở — người dùng tự nhập khi sử dụng)
DEFAULT_GEMINI_MODEL = "gemini-3.8-flash"
DEFAULT_GEMINI_FAST_MODEL = "gemini-3.7-flash"
DEFAULT_GEMINI_THINKING_LEVEL = "low"  # low | medium | high | xhigh (chỉ áp dụng khi dùng Gemini 4 Paid)

GEMINI_MODEL_CATALOG = [
    {"id": "gemini-3.8-flash", "label": "Gemini 3.8 Flash (Mạnh & Chuẩn nhất bản Free AI Studio)", "tier": "free", "speed": "Chuẩn & Nhanh"},
    {"id": "gemini-3.7-flash", "label": "Gemini 3.7 Flash (Nhanh & Ổn định bản Free AI Studio)", "tier": "free", "speed": "Rất nhanh"},
    {"id": "gemini-3.6-flash", "label": "Gemini 3.6 Flash (Dự phòng mượt bản Free AI Studio)", "tier": "free", "speed": "Nhanh"},
    {"id": "gemini-3.5-flash", "label": "Gemini 3.5 Flash (Nhẹ & Bền bỉ bản Free AI Studio)", "tier": "free", "speed": "Nhanh"},
    {"id": "gemini-3.5-flash-lite", "label": "Gemini 3.5 Flash Lite (Siêu tốc — Hạn mức Free rất cao)", "tier": "free", "speed": "Siêu nhanh"},
    {"id": "gemini-4-carbon", "label": "Gemini 4 Carbon (Paid Tier — Mạnh nhất, cần gắn Billing)", "tier": "paid", "speed": "Chính xác tuyệt đối"},
    {"id": "gemini-4-neon", "label": "Gemini 4 Neon (Paid Tier — Cân bằng Pro, cần gắn Billing)", "tier": "paid", "speed": "Rất nhanh & Chuẩn"},
    {"id": "gemini-4-hydrogen", "label": "Gemini 4 Hydrogen (Paid Tier — Siêu tốc Pro, cần gắn Billing)", "tier": "paid", "speed": "Siêu nhanh"},
    {"id": "gemini-4-argon", "label": "Gemini 4 Argon (Paid Tier — Tiết kiệm token, cần gắn Billing)", "tier": "paid", "speed": "Nhanh"},
]

DONATE_INFO = {
    "bank": "MB Bank (Ngân hàng TMCP Quân Đội)",
    "bank_code": "MB",
    "account_no": "6696669669",
    "account_name": "Tiến Phạm",
    "note": "Ung ho cafe RinPDF"
}

APP_CHANGELOG = [
    {
        "version": "v5.2.0 Pro",
        "date": "01/12/2026",
        "badge": "Mới nhất",
        "items": [
            "Tích hợp hệ thống Tự Động Kiểm Tra & Cập Nhật Phần Mềm 1-Click ngay trong ứng dụng (GitHub Auto-Update): tự động kiểm tra bản phát hành mới trên kho github.com/RinPT95/RinReadPDF-Pro khi khởi chạy, hiện nút thông báo 'Cập nhật vX.Y.Z' trên thanh tiêu đề, hiển thị chi tiết tính năng mới, tải trực tiếp bộ cài Setup_RinPDF_Pro_vX.Y.Z.exe có thanh tiến trình thời gian thực rồi tự động cài đặt & khởi động lại lên bản RinPDF Pro mới nhất.",
            "Chuyển đổi đồng bộ tài khoản GitHub chính thức sang RinPT95 và hỗ trợ đẩy chồng trực tiếp bản RinPDF Pro mới lên kho RinReadPDF-Pro hiện có (tự giữ trọn lịch sử/ngôi sao, đồng thời mọi tệp cài đặt & bản phát hành đều mang thương hiệu RinPDF Pro).",
            "Nâng cấp quy trình phát hành CI/CD động (GitHub Actions + PUSH_TO_GITHUB_1CLICK.bat): chỉ cần gõ số phiên bản mới khi chạy file đẩy code, hệ thống tự động đồng bộ version, gắn tag, biên dịch Setup_RinPDF_Pro_vX.Y.Z.exe, xuất mã kiểm tra SHA256SUMS.txt và phát hành lên GitHub Releases để mọi máy cũ tự động nhận thông báo cập nhật."
        ]
    },
    {
        "version": "v5.1.2 Pro",
        "date": "01/12/2026",
        "badge": "Bản nâng cấp",
        "items": [
            "Khắc phục triệt để lỗi treo cứng khóa nội bộ (Self-Deadlock PAGE_CACHE_LOCK + DOC_IO_LOCK) trong động cơ kết xuất trang api_doc_render_page: sửa hoàn toàn hiện tượng mất trắng toàn bộ trang khi cuộn trang, chuyển chế độ xem Cuộn / Hai trang / Một trang hoặc ngay sau khi chèn chữ ký tay trên tài liệu nhiều trang.",
            "Tối ưu trải nghiệm Ký tên tay trực tiếp: tự động đặt chữ ký ngay trong vùng trang đang hiển thị trước mắt người dùng (không còn bị khuất ở cuối trang), xóa sạch tàn dư lớp phủ khi lật trang và loại bỏ tình trạng ảnh bị sập 0px ở chế độ Xem cuộn / Hai trang.",
            "Bổ sung bài tự kiểm thử chống Deadlock nhiều trang trực tiếp trong --selftest (tạo PDF 2 trang -> gọi lặp trang 1 đánh trúng Cache Hit + chuyển độ phân giải 125/150 DPI)."
        ]
    },
    {
        "version": "v5.1.1 Pro",
        "date": "01/12/2026",
        "badge": "Bản nâng cấp",
        "items": [
            "Sửa triệt để lỗi hỏng cấu trúc / mất trang sau khi Ký số điện tử (USB Token / VGCA): tự động nhận diện PDF 1.5+ dùng XRef Stream nén để chuẩn hóa trước khi nối Incremental Update, thay thế cắt chuỗi từ điển bằng bộ phân tích cân bằng hỗ trợ /Annots & /AcroForm gián tiếp, và bổ sung hàng rào hậu kiểm render bắt buộc (tuyệt đối không ghi đè làm hỏng tài liệu đang mở).",
            "Hoàn thiện toàn diện chức năng Ký tên tay & Chèn ảnh con dấu: bổ sung chế độ 'Chọn vị trí trực quan 8 điểm góc' kèm điều hướng trang ngay trên thanh đặt vị trí, tự động bế tỉa nét vẽ theo tỷ lệ thực, chống chèn khung rỗng, hỗ trợ cảm ứng/bút vẽ (Pointer Events), giữ nguyên vùng chọn sau khi chèn và đồng bộ kích thước overlayCanvas chống lỗi NaN/0×0.",
            "Sửa dứt điểm lỗi tắt phần mềm xong không mở lại được nữa: chuyển tín hiệu đóng UI sang pagehide/unload (không bị chặn bởi cảnh báo chưa lưu), gắn móc dọn dẹp tức thì trên cửa sổ WebView2 Native, thêm cơ chế tự phát hiện & thu hồi tiến trình nền zombie trong Single-Instance để luôn mở lại mượt mà 100%."
        ]
    },
    {
        "version": "v5.1 Pro",
        "date": "01/12/2026",
        "badge": "Bản nâng cấp",
        "items": [
            "Tối giản thêm thanh tiêu đề trên cùng: bỏ nút Cộng đồng trùng lặp (gộp chung trong nút Giới thiệu & Cộng đồng '?' kế bên) cho thanh công cụ 1 hàng thoáng rộng tối đa.",
            "Nâng cấp toàn diện Hộp thoại In PDF & Cài đặt máy in: bổ sung khổ giấy B4 / B5 / F4-Folio (215×330mm hành chính VN), Chế độ Đóng sách gập đôi (Booklet), Viền ngăn cách trang ghép, Lề in & Lề đóng gáy (Gutter mm), Thứ tự in đảo ngược độc lập, Chế độ màu/mực (Màu / Đen trắng / Tiết kiệm mực Eco / Tăng tương phản scan), Chất lượng in 150–600 DPI, Đóng dấu chân trang khi in và xuất nhanh PDF chuẩn in.",
            "Thiết kế lại giao diện Ký số USB Token theo dạng thẻ chứng thư trực quan & khóa nhận diện phần cứng nghiêm ngặt bằng Win32 WinSCard (SCardGetStatusChangeW + đọc mã ATR): tuyệt đối không hiển thị thông tin giả/cache khi chưa cắm USB Token; tự động quét trong 2 giây ngay khi cắm USB, nhận diện chính xác loại USB Token, đầu đọc, mã ATR, Họ tên, CCCD/UID, Tên cơ quan, MST/Giấy tờ pháp lý, Số seri & Thời hạn.",
            "Nâng cấp hệ thống lõi từ 14 lên 22 Động cơ xử lý Realtime thực thụ (bổ sung Prefetch đa luồng + 128-slot LRU Cache, Giám sát phần cứng WinSCard+ATR, OpenCV TELEA Inpainting, Form XObject /AP bảo toàn vector, Bôi đen hủy dữ liệu & AES-256, WinSpool Booklet/600DPI, Snapshot Undo/Redo khóa luồng, Tối ưu RAM/GC tự động) kèm nút Ẩn/Hiện trạng thái động cơ tối ưu giao diện.",
            "Mở rộng kho Phông chữ Tiếng Việt từ 16 lên 43 phông (21 phông hành chính phổ thông Windows, 10 phông hiện đại Việt hóa tự tải cache nhúng PDF, 3 phông bảng số đều nét và 9 phông Thư pháp Việt hóa)."
        ]
    },
    {
        "version": "v5.0 Pro",
        "date": "01/12/2026",
        "badge": "Bản nâng cấp",
        "items": [
            "Nâng cấp toàn diện & hợp nhất thương hiệu chính thức sang RinPDF Pro v5.2.0 với Bộ nhận diện Logo mới bo góc mềm mại, xóa phông nền trong suốt hoàn hảo (RGBA) trên tông màu chủ đạo Đỏ – Xanh dương – Xám đen đồng bộ từ Favicon, Trang chủ, Hộp thoại Giới thiệu tới biểu tượng Taskbar (.ico) và Bộ cài đặt Windows.",
            "Gộp gọn thanh Menu (Tệp, Chỉnh sửa, Xem, Ký, Công cụ, Trợ giúp), 4 tab chế độ Ribbon (Tất cả công cụ, Chỉnh sửa, Chuyển đổi, Ký điện tử), hộp tìm lệnh nhanh Ctrl+K cùng các nút Trang chủ / + Mở / Lưu / In / Cài đặt lên CÙNG 1 HÀNG DUY NHẤT (42px) giúp mở rộng tối đa diện tích hiển thị trang PDF.",
            "Thanh Tab tệp PDF đang mở tự động ẩn khi ở Trang chủ (giữ trọn vẹn 1 hàng đầu siêu gọn) và chỉ xuất hiện tinh tế (30px) khi mở từ 1 tệp PDF trở lên; kiểm định nghiêm ngặt toàn bộ quy trình 5 bước (tự động test 0 lỗi, review chéo chống hồi quy, kiểm thử giao diện Sáng/Tối thực tế ở 1440×900 & 1366×768)."
        ]
    },
    {
        "version": "v4.0 Pro",
        "date": "01/12/2026",
        "badge": "Bản nâng cấp",
        "items": [
            "Thiết kế lại toàn bộ giao diện theo phong cách tối giản hiện đại (Minimalist Ribbon UI): tông màu Sáng thanh lịch mặc định (chuyển đổi Sáng/Tối tức thì), bộ Font Inter thanh mảnh dễ chịu, biểu tượng SVG nét mảnh đồng bộ và loại bỏ hoàn toàn các thanh công cụ rườm rà khi chưa cần dùng.",
            "Rút gọn bố cục trên cùng còn 2 hàng siêu gọn (Thanh Tab tài liệu + Thanh Menu & 4 Tab chế độ Ribbon + Hộp tìm kiếm nhanh công cụ Ctrl+K); thanh công cụ chỉnh sửa PDF tự động ẩn khi ở trang chủ và chỉ hiện theo ngữ cảnh khi bấm thao tác tương ứng trên thanh Ribbon.",
            "Làm mới Trang chủ chào mừng: hiển thị 5 thẻ Công cụ được đề xuất, thẻ Mở tệp kéo thả, khu vực Công cụ đã ghim (tùy chọn ghim/bỏ ghim công cụ yêu thích lưu bền vững) và danh sách Tệp gần đây; bổ sung Bảng lệnh tìm kiếm nhanh (Command Palette Ctrl+K) truy cập mọi tính năng trong 1 giây."
        ]
    },
    {
        "version": "v3.9 Pro",
        "date": "29/11/2026",
        "badge": "Bản nâng cấp",
        "items": [
            "Gỡ bỏ hoàn toàn Gemini API Key cứng khỏi mã nguồn để công khai an toàn trên GitHub: người dùng tự nhập API Key riêng mỗi khi cần dùng tính năng AI (hỗ trợ chế độ 'Chỉ giữ Key trong phiên này — tự xóa khi tắt app' hoặc lưu tùy chọn, kèm hộp thoại nhập nhanh khi gọi tính năng AI và nút Xóa Key).",
            "Khắc phục triệt để các nguyên nhân gây Crash ứng dụng trên Windows 10/11: sửa lỗi đụng cổng (WinError 10048) khi fallback WebView2, định tuyến thư mục dữ liệu WebView2 sang %LOCALAPPDATA% chống crash quyền ghi trong Program Files, chuẩn hóa đầy đủ argtypes/restype 64-bit cho toàn bộ Win32 API & COM CoInitialize/CoUninitialize, chống rò rỉ GDI icon handle.",
            "Bổ sung khóa đồng bộ tệp & cơ chế ghi đè an toàn có retry (DOC_IO_LOCK + _safe_replace_file) chống lỗi PermissionError trên Windows khi đọc/ghi PDF song song, thêm giải phóng tệp tạm khi đóng tab (/api/doc/<id>/close), bộ chống sập toàn cục (sys.excepthook + Flask errorhandler + crash.log) và cấu hình đóng gói trọn bộ kèm GitHub Actions CI/CD."
        ]
    },
    {
        "version": "v3.8.1 Pro",
        "date": "29/11/2026",
        "badge": "Bản nâng cấp",
        "items": [
            "Khắc phục triệt để lỗi thanh Taskbar nhảy & gán nhầm logo RinPDF sang các phần mềm khác đang mở bên dưới (Explorer, Chrome/Edge, PowerShell, Word...): khóa cứng bộ lọc cửa sổ theo đúng PID nội bộ của riêng tiến trình RinPDF (strict_pid_only + kiểm tra GW_OWNER == 0 + kiểm tra tên tiến trình thực thi ngay trong hàm gắn IPropertyStore & WM_SETICON), tuyệt đối không bao giờ chạm vào cửa sổ của ứng dụng khác.",
            "Sửa lỗi UnicodeEncodeError ('charmap' / cp1252) khi đóng gói --windowed trên Windows bằng lớp bảo vệ UTF-8 stdio & _safe_print()."
        ]
    },
    {
        "version": "v3.8 Pro",
        "date": "29/11/2026",
        "badge": "Bản nâng cấp",
        "items": [
            "Khắc phục triệt để lỗi mở ứng dụng bị hiển thị & gộp vào biểu tượng Microsoft Edge trên thanh Taskbar Windows: tích hợp kiến trúc Cửa sổ Desktop Độc lập 2 tầng (ưu tiên WebView2 Native qua pywebview chạy trực tiếp trong RinPDF.exe với biểu tượng Logo Đỏ–Xanh–Trắng riêng biệt).",
            "Bổ sung tầng dự phòng cô lập hoàn toàn (--user-data-dir riêng) kết hợp gán trực tiếp Win32 IPropertyStore (AppUserModelID = TienPham.RinPDF.Pro, RelaunchIconResource, RelaunchDisplayNameResource) + WM_SETICON Logo RinPDF + Thanh tiêu đề tối DWMWA: kể cả khi chưa cài pywebview, cửa sổ vẫn tách rời khỏi Microsoft Edge và hiện đúng biểu tượng RinPDF trên Taskbar.",
            "Tự động tạo & nạp rinpdf_logo.ico khi chạy, hỗ trợ thoát ứng dụng sạch sẽ qua /api/app/quit (Ctrl+Q) không để lại tiến trình chạy nền."
        ]
    },
    {
        "version": "v3.7 Pro",
        "date": "29/11/2026",
        "badge": "Bản nâng cấp",
        "items": [
            "Nâng cấp toàn diện Hộp thoại In PDF chuyên nghiệp (Ctrl+P): xem trước bản in trực quan theo thời gian thực (tỷ lệ giấy, hướng dọc/ngang, ghép 1/2/4/6/9 trang/tờ, đen trắng), chọn máy in Windows trực tiếp (Win32 Native API không nháy console), số bản sao & đóng bộ, lọc trang chẵn/lẻ/khoảng trang, khổ giấy A4/A3/A5/Letter/Legal, tỷ lệ Thực/Vừa trang/Tùy chỉnh %, in 1 mặt / 2 mặt (lật cạnh dài/ngắn), chọn in kèm chú thích & mở Cài đặt máy in gốc Windows.",
            "Nâng cấp quy trình Ký số USB Token / VGCA: chọn vị trí kéo thả trên trang xong bấm dấu tích ✓ áp dụng vị trí quay về bảng Ký số; công tắc Ẩn/Hiện từng dòng thông tin ký số (hoặc chỉ hiện mỗi ảnh chữ ký/con dấu); tích hợp nhận diện & nhập Mật khẩu/Mã PIN USB Token ngay trước khi xác nhận ký; nhúng giao diện chữ ký chuẩn Form XObject (/AP /N) giúp Xóa Chữ ký số hoàn toàn mà không ảnh hưởng bất kỳ nội dung gốc nào của PDF.",
            "Tích hợp Gemini AI cho TOÀN BỘ nhóm Chuyển đổi & Xuất PDF: ngoài Word AI & Excel AI, bổ sung PowerPoint AI (tạo Slide chữ & bảng chỉnh sửa trực tiếp), Ảnh AI (tự lọc trang trắng, tự xoay thẳng & làm sạch nét scan), và RTF / TXT / HTML AI (đọc OCR chuẩn bảng biểu cho cả PDF scan).",
            "Bổ sung Hoàn tác (Ctrl+Z) & Làm lại (Ctrl+Y) toàn cục cho MỌI tính năng trong phần mềm (Xoay trang, Tự xoay thẳng, Cắt, Xóa/Chèn/Sắp xếp trang, Làm phẳng, Làm nét, Bôi đen mật, Đóng dấu, Ký số, Xóa chữ ký số, Vẽ/Chữ/Tẩy...) thông qua bộ nhớ Snapshot tự động.",
            "Tự động nhận diện gói Gemini API Key (Billing Paid Tier vs Free Tier) ngay khi thay đổi Key: tự động chuyển toàn hệ thống sang bộ Gemini 4 Pro (Paid) hoặc Gemini 3.8 Flash (Free) tương ứng."
        ]
    },
    {
        "version": "v3.6 Pro",
        "date": "29/11/2026",
        "badge": "Bản nâng cấp",
        "items": [
            "Khắc phục triệt để lỗi nhảy/nháy cửa sổ PowerShell Admin liên tục khi mở công cụ Ký số VGCA / USB Token: chuyển cơ chế lắng nghe USB Token & kiểm tra dịch vụ sang Win32 Native API trực tiếp (winscard.dll, crypt32.dll, advapi32.dll) chạy trong <1ms mà KHÔNG mở tiến trình PowerShell nền.",
            "Áp dụng đồng bộ chế độ chạy ẩn tuyệt đối (CREATE_NO_WINDOW + SW_HIDE + -WindowStyle Hidden) cho toàn bộ tác vụ hệ thống Windows (quét chứng thư, hộp thoại Mở/Lưu tệp, ký số PKCS#7, tạo Shortcut, chuyển đổi Office) — loại bỏ hoàn toàn hiện tượng nháy cửa sổ đen/xanh trên màn hình.",
            "Cải thiện mã hóa UTF-8 khi đọc tên Chủ sở hữu & Cơ quan CA Tiếng Việt từ Chứng thư số USB Token, đồng thời bổ sung cơ chế chống chồng chéo (anti-overlap) khi tự động lắng nghe cắm rút USB Token."
        ]
    },
    {
        "version": "v3.5 Pro",
        "date": "29/11/2026",
        "badge": "Bản nâng cấp",
        "items": [
            "Tối ưu hoàn chỉnh cho Gemini API Key bản Miễn Phí (Google AI Studio Free Tier): mặc định chọn ngay Gemini 3.8 Flash (model mạnh nhất bản Free), phân nhóm rõ Free Tier (3.8 / 3.7 / 3.6 / 3.5 Flash) vs Paid Tier (Gemini 4), tự động bỏ qua ngay lập tức khi gặp lỗi 429 hết quota Paid để không bị treo chờ 37 giây, kèm nút 'Tự dò Model mạnh nhất cho Key'.",
            "Bổ sung tính năng Tự Nhận Diện & Tự Xoay Thẳng Trang + Chữ PDF (1 chạm, không cần đoán xoay trái hay phải): kết hợp 4 tầng nhận diện (hướng chữ gốc PyMuPDF → Tesseract OSD → AI Vision → OpenCV), hỗ trợ tự xoay thẳng 1 trang hoặc quét tự xoay thẳng toàn bộ tài liệu.",
            "Nâng cấp toàn diện Bộ cài Driver Ký số One-Click (Bit4ID, SafeNet, VGCA Sign Service, VNPT-CA Plugin, DNIS Đồng Nai): tự động quét phần cứng USB Token, tự tải gói cài đặt trực tiếp từ cổng chính thức, cài đúng kiến trúc x64/x86 và tự bật dịch vụ CertPropSvc + SCardSvr + ScDeviceEnum.",
            "Nâng cấp Ký số USB Token / VGCA trực quan: tự động quét & điền đầy đủ thông tin Chứng thư số ngay khi vừa cắm USB Token vào máy; cho phép đặt khung chữ ký số trực tiếp lên trang PDF, kéo di chuyển & kéo 8 điểm góc phóng to/thu nhỏ khung chữ ký cho đẹp rồi mới bấm 'Áp dụng & Ký số ngay' (chuẩn xác cả trên trang đã xoay).",
            "Sửa lỗi tràn khung giao diện Cài đặt (CSS grid minmax) và rà soát toàn bộ mã nguồn."
        ]
    },
    {
        "version": "v3.4 Pro",
        "date": "28/11/2026",
        "badge": "Bản nâng cấp",
        "items": [
            "Tích hợp trọn bộ thế hệ AI cao nhất của Google dành cho tài khoản Pro/Paid: Gemini 4 Carbon (mạnh nhất), Gemini 4 Neon (mặc định Pro cân bằng đỉnh cao), Gemini 4 Hydrogen (siêu tốc, giảm ảo giác >5x so với 3.8 Flash), Gemini 4 Argon và Gemini 3.1 Pro.",
            "Tối ưu chuẩn API Gemini 4 chính thức: tự động cấu hình ThinkingConfig (chọn mức suy luận Thấp/Vừa/Cao), mở trần 65.536 output tokens, loại bỏ tham số temperature gây lỗi 400 trên Gemini 4, kèm cơ chế Tự động hạ tầng dự phòng (Auto-Fallback) và nút Kiểm tra API Key / Quét Model khả dụng trực tiếp.",
            "Nâng cấp bảng Chuyển đổi Word & Excel với đủ 3 chế độ: AI Gemini 4 Pro (chuẩn tuyệt đối bảng biểu/scan phức tạp), AI Siêu tốc (Gemini 4 Hydrogen) và Giữ bố cục gốc; tăng độ bền đa luồng chống văng lỗi JSON.",
            "Sửa triệt để lỗi khởi tạo biến stageWrap (TDZ) làm đứng giao diện ở bản v3.3, đồng bộ trạng thái 'Chưa lưu' (isDirty) chính xác 100% cho mọi thao tác chỉnh sửa và phím tắt Ctrl+Q thoát app có hỏi lưu.",
            "Bổ sung hộp thoại Mở tệp chuẩn Windows (OpenFileDialog) để lưu giữ chính xác 100% đường dẫn thư mục gốc khi bấm nút 'Mở', giúp bấm 'Có (Yes)' khi đóng tab luôn lưu đè trực tiếp ngay vào đúng tệp & thư mục đã mở."
        ]
    },
    {
        "version": "v3.3 Pro",
        "date": "28/11/2026",
        "badge": "Bản nâng cấp",
        "items": [
            "Hỏi xác nhận lưu thông minh khi đóng tab / thoát ứng dụng nếu tài liệu có chỉnh sửa chưa lưu: hỗ trợ Yes (lưu đè trực tiếp vào đúng tệp & thư mục gốc đã mở), Chọn nơi lưu khác (hộp thoại Save File chuẩn Windows) hoặc No (đóng không lưu).",
            "Tìm kiếm toàn văn nâng cao trên cả PDF Scan & ảnh chụp: tự động lập chỉ mục OCR chữ, số, ký hiệu (hỗ trợ tìm không dấu) kèm tô sáng khung vị trí trực tiếp trên trang scan.",
            "Cuộn chuột mượt tự động chuyển trang tiếp theo / trang trước khi cuộn tới mép trang ở mọi công cụ; bổ sung đầy đủ nút Xoay trái 90° & Xoay phải 90°.",
            "Xuất Excel tích hợp AI Gemini 3.8 Flash (chuyển bảng biểu từ cả PDF scan/ảnh chụp thành bảng tính chỉnh sửa chuẩn số liệu) & tăng tốc 4x xuất Word AI (đa luồng song song, giữ nguyên bảng biểu và hình ảnh nhúng).",
            "Tối ưu bố cục giao diện Desktop: tách riêng thanh Tab tài liệu rộng rãi phía trên vùng xem giữa, gộp thanh Màu/Font/Cỡ/B/I/U/Vẽ lên gọn trên cùng; nâng cấp 14 động cơ Realtime + bộ đệm trang siêu tốc.",
            "Nâng cấp công cụ OCR PDF đúng chuẩn (tạo lớp chữ ẩn Searchable PDF ngay trên tệp scan + trích xuất văn bản song song) & bổ sung kho Font phổ thông + Font Thư pháp Việt hóa.",
            "Tích hợp Ký số chuẩn VGCA & USB Token (Windows CryptoAPI PKCS#7) cùng Bộ cài Driver & Sửa lỗi Ký số DNIS Đồng Nai One-Click ngay trong phần mềm."
        ]
    },
    {
        "version": "v3.2 Pro",
        "date": "28/11/2026",
        "badge": "Bản nâng cấp",
        "items": [
            "Sửa triệt để lỗi nhấp đúp mở tệp PDF mặc định không hiện cửa sổ: bổ sung cơ chế theo dõi cửa sổ giao diện trực tiếp (Heartbeat + Auto-Wake + Win32 Foreground), tự bật cửa sổ khi đã đóng và tự thoát tiến trình nền sạch sẽ sau 5 giây đóng app.",
            "Hoàn thiện đăng ký Windows 11 Default Apps (Capabilities + ApplicationIcon + MIMEAssociations + App Paths + Uninstall + hỗ trợ ghi HKLM quyền Admin & Inno Setup tự nhảy vào Default Apps sau khi cài đặt).",
            "Đồng bộ tuyệt đối hiển thị phiên bản v3.2 Pro trên thanh tiêu đề, màn hình chào mừng và hộp thoại Bản quyền; tối ưu độ gọn thanh công cụ hàng 2 chống rớt dòng."
        ]
    },
    {
        "version": "v3.1 Pro",
        "date": "28/11/2026",
        "badge": "Bản nâng cấp",
        "items": [
            "Tích hợp trình Đăng ký mở tệp PDF mặc định trên Windows ngay trong phần mềm (không cần quyền Admin): tự đăng ký vào menu chuột phải 'Mở bằng RinPDF Pro', danh sách 'Open with' và trang Cài đặt Ứng dụng mặc định của Windows 10/11.",
            "Bổ sung tính năng tự cài đặt cố định vào máy (%LOCALAPPDATA%\\RinPDF) kèm tạo Shortcut ngoài màn hình Desktop & Start Menu chỉ với 1 cú bấm chuột.",
            "Cơ chế Single-Instance thông minh: khi đang mở RinPDF mà bấm đúp thêm tệp PDF khác ngoài Windows Explorer, tệp mới tự động mở thành 1 Tab mới ngay trong cùng cửa sổ đang chạy thay vì mở nhiều ứng dụng trùng lặp.",
            "Tích hợp công cụ xuất sẵn kịch bản Inno Setup (RinPDF_Setup.iss) để đóng gói thành bộ cài đặt Setup_RinPDF.exe chuyên nghiệp chia sẻ cho đồng nghiệp."
        ]
    },
    {
        "version": "v3.0 Pro",
        "date": "28/11/2026",
        "badge": "Nâng cấp lớn",
        "items": [
            "Bổ sung Cục Tẩy Thông Minh đồng màu giấy (Ctrl+R): bôi xóa vết mực, chấm bẩn tự động lấy mẫu đồng màu với nền tờ giấy PDF (từ trắng tinh tới giấy scan ngà/xám) kèm tùy chọn Nội suy vân giấy OpenCV và chỉnh cỡ đầu tẩy nhanh bằng phím [ / ].",
            "Nâng cấp công cụ Thêm / Sửa Chữ với khung soạn thảo nổi trực tiếp trên trang và thanh định dạng riêng: chọn Font chữ Tiếng Việt (Times New Roman, Arial, Segoe UI, Tahoma, Calibri, Verdana, Courier New), Cỡ chữ, In đậm (B), In nghiêng (I), Gạch chân (U) và Màu chữ.",
            "Cập nhật bộ Con trỏ chuột SVG trực quan cho từng công cụ: Bút vẽ hiện cây bút, Cục tẩy hiện cục tẩy kèm vòng tròn cỡ đầu tẩy, Bút dạ quang tô sáng, Con trỏ chữ T, Ghi chú, Cắt trang, Bôi đen mật, Máy ảnh OCR...",
            "Tích hợp công cụ Tự Làm Phẳng & Nắn Thẳng Trang PDF (Ctrl+Shift+F): tự động phát hiện tờ giấy chụp bị méo phối cảnh để kéo phẳng, nắn thẳng góc nghiêng dòng chữ chính xác 0.1°, khử bóng tối / bóng gáy sách giữ nguyên màu dấu đỏ & hỗ trợ kéo 4 góc thủ công.",
            "Tích hợp công cụ Chỉnh sửa PDF có Chữ ký số & Xóa Chữ ký số (Ctrl+Shift+G): tự động phát hiện chữ ký số nhúng, gỡ khóa bảo vệ và xóa hoàn toàn (hoặc xóa lẻ từng chữ ký) mà giữ nguyên 100% nội dung gốc, văn bản vector và bản vẽ trong PDF.",
            "Bổ sung hệ thống Phím tắt đầy đủ cho mọi công cụ (Ctrl+R tẩy, Ctrl+E chữ, Ctrl+G bút vẽ, Ctrl+H tô sáng, Ctrl+U gạch chân, Ctrl+T gạch ngang, Ctrl+M ghi chú...) kèm mục Tùy chỉnh phím tắt trong Cài đặt."
        ]
    },
    {
        "version": "v2.0 Pro",
        "date": "28/11/2026",
        "badge": "Bản nâng cấp",
        "items": [
            "Tích hợp Bảng Công Cụ Nhanh 4 tab hiện đại (Tất cả công cụ | Chỉnh sửa | Chuyển đổi | Ký điện tử) được Việt hóa 100%, hỗ trợ chuyển đổi giao diện Sáng / Tối tức thì.",
            "Bổ sung tính năng Bôi đen bảo mật vĩnh viễn (Redact PDF): xóa triệt để lớp chữ và nội dung nhạy cảm bằng thao tác kéo vùng trực quan hoặc bôi đen hàng loạt theo từ khóa.",
            "Bổ sung Tạo biểu mẫu tương tác (Ô nhập chữ, Ô kiểm Checkbox, Ô ngày tháng, Ô ký tên) và chế độ Điền & Ký nhanh (Chữ, Dấu tích ✓, Gạch chéo ✕, Khoanh tròn ○, Chấm tròn •, Ngày hôm nay, Chữ ký).",
            "Nâng cấp tab Chuyển đổi toàn diện: xuất PDF sang Microsoft Word (.DOCX chuẩn công văn VN / giữ bố cục), PowerPoint (.PPTX), Excel (.XLSX tự tách bảng biểu), Ảnh (JPG/PNG/BMP/TIFF) và Định dạng khác (RTF/TXT/HTML).",
            "Bổ sung Chuyển đổi sang PDF (Word/Excel/PowerPoint/Ảnh/HTML/TXT), Gộp nhiều tệp (Combine files), Trích xuất trang chọn, Làm phẳng PDF chỉ đọc (Flatten), Thêm màu nền trang và Chế độ Lưới Sắp xếp trang toàn màn hình.",
            "Sửa triệt để các lỗi vặt: tối ưu hiệu năng render 3x khi xuất Word/TIFF, xoay trang Realtime hiển thị ngay lập tức, đồng bộ số trang sau khi lưu/xóa, hỗ trợ Sao chép/Cắt/Dán đối tượng (Ctrl+C/X/V) và xử lý an toàn đường dẫn có ký tự đặc biệt."
        ]
    },
    {
        "version": "v1.0 Pro",
        "date": "28/11/2026",
        "badge": "Phát hành độc lập",
        "items": [
            "Tách riêng thành phần mềm Đọc & Chỉnh sửa PDF độc lập RinPDF với Logo Đỏ – Xanh – Trắng riêng biệt và khả năng đặt làm trình đọc PDF mặc định trên Windows.",
            "Xây dựng hệ thống Menu Desktop (Tệp, Chỉnh sửa, Xem, Công cụ, Trợ giúp), 5 bảng chuyển hướng trái (Trang, Dấu trang, Tìm kiếm tô nổi, Tệp đính kèm, Chữ ký số) và bảng Nhận xét (F7).",
            "Tích hợp kéo thả sắp xếp thứ tự trang, chèn PDF/Ảnh/Trang trắng vào mọi vị trí, Screenshot Reader, làm nét trang scan OpenCV, đóng dấu Logo tự động xóa phông & bế tỉa, và hỗ trợ tích hợp Gemini AI (tự nhập API Key riêng + Auto-Retry 503)."
        ]
    }
]

HOME_DIR = Path.home()
CONFIG_FILE = HOME_DIR / ".rinpdf_config.json"
DEFAULT_OUTPUT_DIR = HOME_DIR / "Documents" / "RinPDF_Output"
TEMP_WORK_DIR = Path(tempfile.gettempdir()) / "RinPDF_Workspace"

DEFAULT_OUTPUT_DIR.mkdir(parents=True, exist_ok=True)
TEMP_WORK_DIR.mkdir(parents=True, exist_ok=True)

OPEN_DOCS: Dict[str, Dict[str, Any]] = {}
RESULT_FILES: Dict[str, Dict[str, str]] = {}
STARTUP_PDF_PATH: Optional[str] = None
INSTANCE_FILE = TEMP_WORK_DIR / "rinpdf_instance.json"
PENDING_EXTERNAL_OPENS: List[str] = []
EXTERNAL_OPEN_LOCK = threading.Lock()
ACTIVE_CLIENTS: Dict[str, float] = {}
CLIENT_LOCK = threading.Lock()
SHUTDOWN_TIMER: Optional[threading.Timer] = None
PAGE_RENDER_CACHE: "OrderedDict[Tuple[str, int, int, int], bytes]" = OrderedDict()
PAGE_CACHE_LOCK = threading.RLock()
PAGE_CACHE_MAX_SLOTS = 128
REALTIME_PREFETCH_POOL = ThreadPoolExecutor(max_workers=3, thread_name_prefix="RinPrefetch")
PREFETCH_INFLIGHT: set = set()
PREFETCH_LOCK = threading.Lock()
OCR_SEARCH_CACHE: Dict[str, Dict[int, Dict[str, Any]]] = {}
OCR_SEARCH_LOCK = threading.Lock()
TOKEN_STATUS_CACHE: Dict[str, Any] = {"sig": None, "data": None}
TOKEN_STATUS_LOCK = threading.Lock()
DOC_HISTORY: Dict[str, Dict[str, List[Dict[str, str]]]] = {}
DOC_HISTORY_LOCK = threading.Lock()
MAX_DOC_HISTORY = 25
NATIVE_WEBVIEW_WINDOW = None
IS_NATIVE_WEBVIEW = False
_WIN_ICON_HANDLES: List[Any] = []
_CACHED_WIN_ICONS: Dict[str, Tuple[Any, Any]] = {}
SESSION_GEMINI_API_KEY: str = ""
SESSION_KEY_EPHEMERAL: bool = True
DOC_IO_LOCK = threading.RLock()
CRASH_LOG_FILE = TEMP_WORK_DIR / "rinpdf_crash.log"
UI_DIRTY_STATE: Dict[str, Any] = {
    "dirty_doc_ids": [],
    "force_close": False,
    "close_requested": False,
}
UPDATE_STATE_LOCK = threading.Lock()
UPDATE_CHECK_CACHE: Dict[str, Any] = {"checked_at": 0.0, "data": None}
UPDATE_DOWNLOAD_STATE: Dict[str, Any] = {
    "status": "idle",
    "percent": 0,
    "downloaded_mb": 0.0,
    "total_mb": 0.0,
    "asset_name": "",
    "version": "",
    "file_path": "",
    "error": "",
}


def _log_crash(prefix: str, exc_type, exc_val, exc_tb) -> None:
    try:
        ts = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        tb_txt = "".join(traceback.format_exception(exc_type, exc_val, exc_tb))
        with open(CRASH_LOG_FILE, "a", encoding="utf-8", errors="replace") as lf:
            lf.write(f"\n[{ts}] {prefix}\n{tb_txt}\n")
    except Exception:
        pass


def _install_global_crash_hooks() -> None:
    def _sys_hook(et, ev, tb):
        if issubclass(et, KeyboardInterrupt):
            return
        _log_crash("UNHANDLED_EXCEPTION", et, ev, tb)
        _safe_print(f"[RinPDF Crash Log -> {CRASH_LOG_FILE}] {et.__name__}: {ev}")

    def _thr_hook(args):
        if issubclass(args.exc_type, (KeyboardInterrupt, SystemExit)):
            return
        _log_crash(f"THREAD_EXCEPTION ({getattr(args.thread, 'name', 'unknown')})", args.exc_type, args.exc_value, args.exc_traceback)

    sys.excepthook = _sys_hook
    if hasattr(threading, "excepthook"):
        threading.excepthook = _thr_hook


_install_global_crash_hooks()


def _safe_int(val: Any, default: int = 0) -> int:
    try:
        if val is None or val == "":
            return default
        return int(float(val))
    except (ValueError, TypeError):
        return default


def _safe_float(val: Any, default: float = 0.0) -> float:
    try:
        if val is None or val == "":
            return default
        f = float(val)
        return default if (math.isnan(f) or math.isinf(f)) else f
    except (ValueError, TypeError):
        return default


def _safe_replace_file(src_path: Any, dst_path: Any, retries: int = 8) -> None:
    """Thay thế tệp an toàn trên Windows (khóa DOC_IO_LOCK + tự động thử lại nếu tiến trình render đang đọc song song)."""
    s_p = Path(src_path)
    d_p = Path(dst_path)
    with DOC_IO_LOCK:
        last_err: Optional[Exception] = None
        for attempt in range(retries):
            try:
                os.replace(str(s_p), str(d_p))
                return
            except PermissionError as exc:
                last_err = exc
                time.sleep(0.08 * (attempt + 1))
            except OSError:
                try:
                    shutil.copy2(str(s_p), str(d_p))
                    s_p.unlink(missing_ok=True)
                    return
                except Exception as exc2:
                    last_err = exc2
                    time.sleep(0.08 * (attempt + 1))
        # Lần thử cuối bằng copy2
        try:
            shutil.copy2(str(s_p), str(d_p))
            s_p.unlink(missing_ok=True)
        except Exception:
            if last_err:
                raise last_err
            raise


def get_active_gemini_api_key() -> str:
    """Trả về Gemini API Key do người dùng tự nhập (ưu tiên Key tạm phiên làm việc -> Key đã lưu -> biến môi trường). Không dùng key cứng!"""
    k = (SESSION_GEMINI_API_KEY or CONFIG.get("gemini_api_key") or os.environ.get("GEMINI_API_KEY") or "").strip()
    if k.startswith("AQ." + "Ab8RN6"):
        return ""
    return k


def has_active_gemini_key() -> bool:
    return bool(HAS_GENAI and get_active_gemini_api_key())


def _push_doc_snapshot(doc_id: str, label: str = "Thao tác PDF") -> None:
    """Lưu bản chụp trạng thái tệp PDF hiện tại vào ngăn xếp Hoàn tác (Undo) trước mọi thao tác chỉnh sửa."""
    info = OPEN_DOCS.get(doc_id)
    if not info or not os.path.exists(info["path"]):
        return
    try:
        snap_path = TEMP_WORK_DIR / f"hist_{doc_id}_{uuid.uuid4().hex}.pdf"
        shutil.copy2(info["path"], snap_path)
        with DOC_HISTORY_LOCK:
            hist = DOC_HISTORY.setdefault(doc_id, {"undo": [], "redo": []})
            hist["undo"].append({"path": str(snap_path), "label": label})
            while len(hist["undo"]) > MAX_DOC_HISTORY:
                old = hist["undo"].pop(0)
                Path(old["path"]).unlink(missing_ok=True)
            for r_item in hist["redo"]:
                Path(r_item["path"]).unlink(missing_ok=True)
            hist["redo"].clear()
    except Exception:
        pass


def _get_doc_history_counts(doc_id: str) -> Tuple[int, int, str, str]:
    with DOC_HISTORY_LOCK:
        hist = DOC_HISTORY.get(doc_id) or {"undo": [], "redo": []}
        u = hist.get("undo") or []
        r = hist.get("redo") or []
        return len(u), len(r), (u[-1]["label"] if u else ""), (r[-1]["label"] if r else "")


def _win_hidden_subprocess_kwargs() -> Dict[str, Any]:
    """Trả về tham số ẩn hoàn toàn cửa sổ Console (PowerShell/CMD) trên Windows khi chạy từ bản GUI --windowed."""
    if platform.system() != "Windows":
        return {}
    si = subprocess.STARTUPINFO()
    si.dwFlags |= subprocess.STARTF_USESHOWWINDOW
    si.wShowWindow = 0  # SW_HIDE
    return {
        "creationflags": getattr(subprocess, "CREATE_NO_WINDOW", 0x08000000),
        "startupinfo": si,
    }
FONTS_CACHE_DIR = HOME_DIR / ".rinpdf_fonts"
FONTS_CACHE_DIR.mkdir(parents=True, exist_ok=True)


def _invalidate_doc_caches(doc_id: str) -> None:
    with PAGE_CACHE_LOCK:
        for k in [k for k in PAGE_RENDER_CACHE if k[0] == doc_id]:
            PAGE_RENDER_CACHE.pop(k, None)
    with OCR_SEARCH_LOCK:
        OCR_SEARCH_CACHE.pop(doc_id, None)


def _strip_vn_accents(text: str) -> str:
    if not text:
        return ""
    s = unicodedata.normalize("NFD", text)
    s = "".join(ch for ch in s if unicodedata.category(ch) != "Mn")
    return s.replace("đ", "d").replace("Đ", "D")


def resolve_tesseract_cmd(configured_cmd: Optional[str] = None) -> Optional[str]:
    candidates = []
    if configured_cmd:
        candidates.append(configured_cmd)
    if "CONFIG" in globals() and CONFIG.get("tesseract_cmd"):
        candidates.append(CONFIG.get("tesseract_cmd"))
    w = shutil.which("tesseract")
    if w:
        candidates.append(w)
    if os.name == "nt":
        candidates.extend([
            r"C:\Program Files\Tesseract-OCR\tesseract.exe",
            r"C:\Program Files (x86)\Tesseract-OCR\tesseract.exe",
            str(HOME_DIR / "AppData" / "Local" / "Programs" / "Tesseract-OCR" / "tesseract.exe"),
        ])
    for c in candidates:
        if c and os.path.exists(c):
            return c
    return None


def pick_available_tesseract_lang(desired_lang: str = "vie+eng") -> Tuple[str, bool]:
    if not HAS_OCR:
        return desired_lang, False
    try:
        langs = set(pytesseract.get_languages(config=""))
        req = [x.strip() for x in desired_lang.split("+") if x.strip()]
        avail = [x for x in req if x in langs]
        if avail:
            return "+".join(avail), ("vie" in avail)
        if "eng" in langs:
            return "eng", False
    except Exception:
        pass
    return desired_lang, True


def load_config() -> Dict[str, Any]:
    detected_tess = resolve_tesseract_cmd(r"C:\Program Files\Tesseract-OCR\tesseract.exe" if os.name == "nt" else None) or (
        r"C:\Program Files\Tesseract-OCR\tesseract.exe" if os.name == "nt" else ""
    )
    default_cfg = {
        "output_dir": str(DEFAULT_OUTPUT_DIR),
        "recent_files": [],
        "gemini_api_key": "",
        "gemini_model": DEFAULT_GEMINI_MODEL,
        "gemini_fast_model": DEFAULT_GEMINI_FAST_MODEL,
        "gemini_thinking_level": DEFAULT_GEMINI_THINKING_LEVEL,
        "gemini_plan": "free",
        "tesseract_cmd": detected_tess,
        "ocr_engine": "gemini",
        "ocr_lang": "vie+eng",
        "theme": "light",  # light | dark
        "tool_shortcuts": {
            "eraser": "Ctrl+R",
            "text": "Ctrl+E",
            "draw": "Ctrl+G",
            "highlight": "Ctrl+H",
            "underline": "Ctrl+U",
            "strike": "Ctrl+T",
            "note": "Ctrl+M",
            "link": "Ctrl+L",
            "whiteout": "Ctrl+Shift+E",
            "crop": "Ctrl+Shift+C",
            "redact": "Ctrl+Shift+X",
            "straighten": "Ctrl+Shift+F",
            "strip_sig": "Ctrl+Shift+G"
        }
    }
    if CONFIG_FILE.exists():
        try:
            with open(CONFIG_FILE, "r", encoding="utf-8") as f:
                default_cfg.update(json.load(f))
        except Exception:
            pass
    # Tự động gỡ bỏ key cũ (nếu có trong file cấu hình từ phiên bản trước) để bảo mật tuyệt đối
    raw_saved_key = str(default_cfg.get("gemini_api_key") or "").strip()
    if raw_saved_key.startswith("AQ." + "Ab8RN6"):
        default_cfg["gemini_api_key"] = ""
        try:
            with open(CONFIG_FILE, "w", encoding="utf-8") as wf:
                json.dump(default_cfg, wf, ensure_ascii=False, indent=2)
        except Exception:
            pass
    if default_cfg.get("gemini_plan") not in ("free", "paid"):
        default_cfg["gemini_plan"] = "free"
    # Tự động điều chỉnh về gemini-3.8-flash (mạnh nhất bản Free) nếu đang kẹt ở model Paid Gemini 4 từ v3.4
    if not default_cfg.get("gemini_model") or default_cfg.get("gemini_model") in ("gemini-2.5-flash", "gemini-2.0-flash"):
        default_cfg["gemini_model"] = DEFAULT_GEMINI_MODEL
    elif default_cfg.get("gemini_plan") != "paid" and str(default_cfg.get("gemini_model", "")).startswith("gemini-4"):
        default_cfg["gemini_model"] = DEFAULT_GEMINI_MODEL
    if not default_cfg.get("gemini_fast_model") or (default_cfg.get("gemini_plan") != "paid" and str(default_cfg.get("gemini_fast_model", "")).startswith("gemini-4")):
        default_cfg["gemini_fast_model"] = DEFAULT_GEMINI_FAST_MODEL
    if default_cfg.get("gemini_thinking_level") not in ("low", "medium", "high", "xhigh"):
        default_cfg["gemini_thinking_level"] = DEFAULT_GEMINI_THINKING_LEVEL
    if (not default_cfg.get("tesseract_cmd") or not os.path.exists(str(default_cfg.get("tesseract_cmd")))) and detected_tess:
        default_cfg["tesseract_cmd"] = detected_tess
    if default_cfg.get("theme") not in ("dark", "light"):
        default_cfg["theme"] = "light"
    Path(default_cfg["output_dir"]).mkdir(parents=True, exist_ok=True)
    return default_cfg


def save_config(cfg: Dict[str, Any]) -> None:
    try:
        with open(CONFIG_FILE, "w", encoding="utf-8") as f:
            json.dump(cfg, f, ensure_ascii=False, indent=2)
    except Exception:
        pass


CONFIG = load_config()


def add_recent_file(file_path: str) -> None:
    p = str(Path(file_path).resolve())
    name = os.path.basename(p)
    recents = [r for r in CONFIG.get("recent_files", []) if r.get("path") != p]
    recents.insert(0, {"name": name, "path": p, "time": datetime.now().strftime("%H:%M %d/%m/%Y")})
    CONFIG["recent_files"] = recents[:12]
    save_config(CONFIG)


def get_output_dir() -> Path:
    out = Path(CONFIG.get("output_dir", str(DEFAULT_OUTPUT_DIR)))
    out.mkdir(parents=True, exist_ok=True)
    return out


def safe_filename(name: str) -> str:
    cleaned = re.sub(r'[\\/*?:"<>|]+', "_", name).strip()
    return cleaned or f"rinpdf_{int(time.time())}"


def unique_output_path(filename: str) -> Path:
    out_dir = get_output_dir()
    base, ext = os.path.splitext(safe_filename(filename))
    candidate = out_dir / f"{base}{ext}"
    idx = 1
    while candidate.exists():
        candidate = out_dir / f"{base}_{idx}{ext}"
        idx += 1
    return candidate


def register_result(path_obj: Path) -> Dict[str, Any]:
    file_id = uuid.uuid4().hex
    path_str = str(path_obj)
    filename = os.path.basename(path_str)
    RESULT_FILES[file_id] = {"path": path_str, "filename": filename}
    if filename.lower().endswith(".pdf"):
        add_recent_file(path_str)
    size_kb = round(os.path.getsize(path_str) / 1024, 1)
    return {
        "success": True,
        "file_id": file_id,
        "filename": filename,
        "saved_path": path_str,
        "download_url": f"/api/download/{file_id}",
        "size_kb": size_kb,
        "is_pdf": filename.lower().endswith(".pdf")
    }


CALLIGRAPHY_FONT_URLS: Dict[str, Tuple[str, str]] = {
    # Phông hiện đại Việt hóa (Google Fonts chuẩn dấu Tiếng Việt — tự tải cache 1 lần để nhúng vào PDF!)
    "roboto": ("Roboto-Variable.ttf", "https://github.com/google/fonts/raw/main/ofl/roboto/Roboto%5Bwdth%2Cwght%5D.ttf"),
    "inter": ("Inter-Variable.ttf", "https://github.com/google/fonts/raw/main/ofl/inter/Inter%5Bopsz%2Cwght%5D.ttf"),
    "open sans": ("OpenSans-Variable.ttf", "https://github.com/google/fonts/raw/main/ofl/opensans/OpenSans%5Bwdth%2Cwght%5D.ttf"),
    "be vietnam pro": ("BeVietnamPro-Regular.ttf", "https://github.com/google/fonts/raw/main/ofl/bevietnampro/BeVietnamPro-Regular.ttf"),
    "montserrat": ("Montserrat-Variable.ttf", "https://github.com/google/fonts/raw/main/ofl/montserrat/Montserrat%5Bwght%5D.ttf"),
    "merriweather": ("Merriweather-Regular.ttf", "https://github.com/google/fonts/raw/main/ofl/merriweather/Merriweather-Regular.ttf"),
    "lora": ("Lora-Variable.ttf", "https://github.com/google/fonts/raw/main/ofl/lora/Lora%5Bwght%5D.ttf"),
    "nunito": ("Nunito-Variable.ttf", "https://github.com/google/fonts/raw/main/ofl/nunito/Nunito%5Bwght%5D.ttf"),
    "oswald": ("Oswald-Variable.ttf", "https://github.com/google/fonts/raw/main/ofl/oswald/Oswald%5Bwght%5D.ttf"),
    "lexend": ("Lexend-Variable.ttf", "https://github.com/google/fonts/raw/main/ofl/lexend/Lexend%5Bwght%5D.ttf"),
    "jetbrains mono": ("JetBrainsMono-Variable.ttf", "https://github.com/google/fonts/raw/main/ofl/jetbrainsmono/JetBrainsMono%5Bwght%5D.ttf"),
    # Phông Thư pháp & Nghệ thuật Việt hóa
    "dancing script": ("DancingScript-Bold.ttf", "https://github.com/google/fonts/raw/main/ofl/dancingscript/DancingScript%5Bwght%5D.ttf"),
    "charm": ("Charm-Regular.ttf", "https://github.com/google/fonts/raw/main/ofl/charm/Charm-Regular.ttf"),
    "charmonman": ("Charmonman-Regular.ttf", "https://github.com/google/fonts/raw/main/ofl/charmonman/Charmonman-Regular.ttf"),
    "pacifico": ("Pacifico-Regular.ttf", "https://github.com/google/fonts/raw/main/ofl/pacifico/Pacifico-Regular.ttf"),
    "pattaya": ("Pattaya-Regular.ttf", "https://github.com/google/fonts/raw/main/ofl/pattaya/Pattaya-Regular.ttf"),
    "sriracha": ("Sriracha-Regular.ttf", "https://github.com/google/fonts/raw/main/ofl/sriracha/Sriracha-Regular.ttf"),
    "patrick hand": ("PatrickHand-Regular.ttf", "https://github.com/google/fonts/raw/main/ofl/patrickhand/PatrickHand-Regular.ttf"),
    "playfair display": ("PlayfairDisplay-Variable.ttf", "https://github.com/google/fonts/raw/main/ofl/playfairdisplay/PlayfairDisplay%5Bwght%5D.ttf"),
    "great vibes": ("GreatVibes-Regular.ttf", "https://github.com/google/fonts/raw/main/ofl/greatvibes/GreatVibes-Regular.ttf"),
}


def _ensure_calligraphy_font_ttf(fam_lower: str) -> Optional[str]:
    if platform.system() == "Windows":
        wf = Path(os.environ.get("WINDIR", r"C:\Windows")) / "Fonts"
        slug = re.sub(r"[^a-z0-9]", "", fam_lower)
        if wf.exists() and slug:
            try:
                for fp in wf.iterdir():
                    if fp.suffix.lower() in (".ttf", ".otf"):
                        fn_slug = re.sub(r"[^a-z0-9]", "", fp.stem.lower())
                        if slug in fn_slug or (slug.startswith("utmthuphap") and "thuphap" in fn_slug):
                            return str(fp)
            except Exception:
                pass
    if fam_lower in CALLIGRAPHY_FONT_URLS:
        fname, url = CALLIGRAPHY_FONT_URLS[fam_lower]
        cached = FONTS_CACHE_DIR / fname
        if cached.exists() and cached.stat().st_size > 8000:
            return str(cached)
        try:
            req = urllib.request.Request(url, headers={"User-Agent": "RinPDF/5.2.0"})
            with urllib.request.urlopen(req, timeout=8) as resp:
                data = resp.read()
            if len(data) > 8000:
                cached.write_bytes(data)
                return str(cached)
        except Exception:
            pass
    return None


def get_vietnamese_font_path(bold: bool = False, italic: bool = False, font_family: str = "Arial") -> Optional[str]:
    fam = (font_family or "Arial").strip().lower()
    if fam in CALLIGRAPHY_FONT_URLS or any(k in fam for k in ("thuphap", "thufap", "script", "charm", "pacifico", "pattaya", "sriracha", "playfair", "vibes", "utm", "vni")):
        cal_p = _ensure_calligraphy_font_ttf(fam)
        if cal_p:
            return cal_p

    candidates = []
    if platform.system() == "Windows":
        wf = Path(os.environ.get("WINDIR", r"C:\Windows")) / "Fonts"
        win_map = {
            "times new roman": ("times.ttf", "timesbd.ttf", "timesi.ttf", "timesbi.ttf"),
            "arial": ("arial.ttf", "arialbd.ttf", "ariali.ttf", "arialbi.ttf"),
            "arial narrow": ("ARIALN.TTF", "ARIALNB.TTF", "ARIALNI.TTF", "ARIALNBI.TTF"),
            "segoe ui": ("segoeui.ttf", "segoeuib.ttf", "segoeuii.ttf", "segoeuiz.ttf"),
            "tahoma": ("tahoma.ttf", "tahomabd.ttf", "tahoma.ttf", "tahomabd.ttf"),
            "calibri": ("calibri.ttf", "calibrib.ttf", "calibrii.ttf", "calibriz.ttf"),
            "cambria": ("cambria.ttc", "cambriab.ttf", "cambriai.ttf", "cambriaz.ttf"),
            "verdana": ("verdana.ttf", "verdanab.ttf", "verdanai.ttf", "verdanaz.ttf"),
            "georgia": ("georgia.ttf", "georgiab.ttf", "georgiai.ttf", "georgiaz.ttf"),
            "garamond": ("GARA.TTF", "GARABD.TTF", "GARAIT.TTF", "GARABD.TTF"),
            "palatino linotype": ("pala.ttf", "palab.ttf", "palai.ttf", "palabi.ttf"),
            "trebuchet ms": ("trebuc.ttf", "trebucbd.ttf", "trebucit.ttf", "trebucbi.ttf"),
            "book antiqua": ("BKANT.TTF", "ANTQUAB.TTF", "ANTQUAI.TTF", "ANTQUABI.TTF"),
            "century gothic": ("GOTHIC.TTF", "GOTHICB.TTF", "GOTHICI.TTF", "GOTHICBI.TTF"),
            "constantia": ("constan.ttf", "constanb.ttf", "constani.ttf", "constanz.ttf"),
            "corbel": ("corbel.ttf", "corbelb.ttf", "corbeli.ttf", "corbelz.ttf"),
            "candara": ("Candara.ttf", "Candarab.ttf", "Candarai.ttf", "Candaraz.ttf"),
            "franklin gothic medium": ("framd.ttf", "framd.ttf", "framdit.ttf", "framdit.ttf"),
            "microsoft sans serif": ("micross.ttf", "micross.ttf", "micross.ttf", "micross.ttf"),
            "courier new": ("cour.ttf", "courbd.ttf", "couri.ttf", "courbi.ttf"),
            "consolas": ("consola.ttf", "consolab.ttf", "consolai.ttf", "consolaz.ttf"),
            "comic sans ms": ("comic.ttf", "comicbd.ttf", "comici.ttf", "comicz.ttf"),
            "impact": ("impact.ttf", "impact.ttf", "impact.ttf", "impact.ttf"),
        }
        reg_f, bld_f, itl_f, bi_f = win_map.get(fam, win_map["arial"])
        pick = bi_f if (bold and italic) else (bld_f if bold else (itl_f if italic else reg_f))
        candidates = [wf / pick, wf / bld_f if bold else wf / reg_f, wf / "timesi.ttf" if italic else wf / "arial.ttf", wf / "arialbd.ttf" if bold else wf / "arial.ttf", wf / "times.ttf"]
    else:
        if any(k in fam for k in ("times", "serif", "georgia", "cambria", "garamond", "palatino", "playfair", "constantia", "lora", "merriweather", "book")):
            candidates = [
                Path("/usr/share/fonts/truetype/liberation/LiberationSerif-BoldItalic.ttf" if (bold and italic) else
                     "/usr/share/fonts/truetype/liberation/LiberationSerif-Bold.ttf" if bold else
                     "/usr/share/fonts/truetype/liberation/LiberationSerif-Italic.ttf" if italic else
                     "/usr/share/fonts/truetype/liberation/LiberationSerif-Regular.ttf"),
                Path("/usr/share/fonts/truetype/dejavu/DejaVuSerif-Bold.ttf" if bold else "/usr/share/fonts/truetype/dejavu/DejaVuSerif.ttf"),
            ]
        elif any(k in fam for k in ("courier", "consolas", "mono")):
            candidates = [
                Path("/usr/share/fonts/truetype/dejavu/DejaVuSansMono-Bold.ttf" if bold else "/usr/share/fonts/truetype/dejavu/DejaVuSansMono.ttf"),
            ]
        candidates.extend([
            Path("/usr/share/fonts/truetype/dejavu/DejaVuSans-Bold.ttf" if bold else "/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf"),
            Path("/usr/share/fonts/truetype/liberation/LiberationSans-Bold.ttf" if bold else "/usr/share/fonts/truetype/liberation/LiberationSans-Regular.ttf"),
        ])
    for p in candidates:
        if p.exists():
            return str(p)
    return None

def hex_to_rgb01(hex_color: str) -> Tuple[float, float, float]:
    h = (hex_color or "#000000").lstrip("#")
    if len(h) == 3:
        h = "".join(c * 2 for c in h)
    try:
        return (int(h[0:2], 16) / 255.0, int(h[2:4], 16) / 255.0, int(h[4:6], 16) / 255.0)
    except Exception:
        return (0.0, 0.0, 0.0)


def parse_page_ranges_0based(range_str: str, total_pages: int) -> List[int]:
    if not range_str or not range_str.strip() or range_str.strip().lower() in ("all", "tatca", "*"):
        return list(range(total_pages))
    result, seen = [], set()
    for part in re.split(r"[,;]+", range_str.strip()):
        part = part.strip()
        if not part:
            continue
        if "-" in part:
            b = part.split("-", 1)
            try:
                s, e = max(1, int(b[0].strip())), min(total_pages, int(b[1].strip()))
                if s > e:
                    s, e = e, s
                for p in range(s - 1, e):
                    if p not in seen:
                        seen.add(p)
                        result.append(p)
            except ValueError:
                continue
        else:
            try:
                p = int(part) - 1
                if 0 <= p < total_pages and p not in seen:
                    seen.add(p)
                    result.append(p)
            except ValueError:
                continue
    return result


def _flatten_to_rgb(img: "Image.Image", bg_color=(255, 255, 255)) -> "Image.Image":
    if img.mode == "RGB":
        return img
    if img.mode in ("RGBA", "LA") or (img.mode == "P" and "transparency" in img.info):
        rgba = img.convert("RGBA")
        bg = Image.new("RGB", rgba.size, bg_color)
        bg.paste(rgba, mask=rgba.split()[3])
        return bg
    return img.convert("RGB")


def _encode_rtf_text(text: str) -> str:
    """Chuyển văn bản Unicode Tiếng Việt sang chuẩn RTF mở được bằng Word/WordPad."""
    out = []
    for ch in text:
        code = ord(ch)
        if ch == "\\":
            out.append("\\\\")
        elif ch == "{":
            out.append("\\{")
        elif ch == "}":
            out.append("\\}")
        elif ch == "\n":
            out.append("\\par\n")
        elif ch == "\r":
            continue
        elif code < 128:
            out.append(ch)
        else:
            signed = code if code < 32768 else code - 65536
            out.append(f"\\u{signed}?")
    return "".join(out)


def generate_app_icon(out_ico_path: str = "rinpdf_logo.ico") -> bool:
    """Tạo biểu tượng RinPDF v5.0 bo góc mềm mại, xóa phông nền 100% trong suốt (RGBA), tone Đỏ – Xanh dương – Xám đen."""
    if not HAS_PIL:
        _safe_print("Cần cài đặt Pillow (pip install pillow) để tạo icon.")
        return False
    S = 512
    im = Image.new("RGBA", (S, S), (0, 0, 0, 0))
    grad = Image.new("RGBA", (S, S), (0, 0, 0, 0))
    gpx = grad.load()
    for y in range(S):
        ty = y / (S - 1)
        for x in range(S):
            tx = x / (S - 1)
            r = int(16 + 18 * (1 - ty) * tx + 8 * ty)
            g = int(22 + 30 * (1 - ty) * tx + 12 * ty)
            b = int(34 + 86 * (1 - ty) * tx + 18 * ty)
            gpx[x, y] = (min(255, r), min(255, g), min(255, b), 255)

    mask = Image.new("L", (S, S), 0)
    pad, rad = int(S * 0.045), int(S * 0.225)
    ImageDraw.Draw(mask).rounded_rectangle([pad, pad, S - pad, S - pad], radius=rad, fill=255)
    im.paste(grad, (0, 0), mask)

    accent = Image.new("RGBA", (S, S), (0, 0, 0, 0))
    adr = ImageDraw.Draw(accent)
    adr.polygon([(int(S * 0.54), 0), (S, 0), (S, int(S * 0.62)), (int(S * 0.30), int(S * 0.62))], fill=(37, 99, 235, 92))
    adr.polygon([(0, int(S * 0.66)), (S, int(S * 0.50)), (S, S), (0, S)], fill=(9, 13, 24, 115))
    accent_m = Image.new("RGBA", (S, S), (0, 0, 0, 0))
    accent_m.paste(accent, (0, 0), mask)
    im = Image.alpha_composite(im, accent_m)

    rim = Image.new("RGBA", (S, S), (0, 0, 0, 0))
    rdr = ImageDraw.Draw(rim)
    rdr.rounded_rectangle([pad, pad, S - pad, S - pad], radius=rad, outline=(71, 85, 105, 240), width=max(3, S // 68))
    in_pad = pad + int(S * 0.022)
    rdr.rounded_rectangle([in_pad, in_pad, S - in_pad, S - in_pad], radius=rad - int(S * 0.022), outline=(59, 130, 246, 175), width=max(2, S // 105))
    im = Image.alpha_composite(im, rim)

    doc_l, doc_t, doc_r, doc_b = int(S * 0.195), int(S * 0.125), int(S * 0.805), int(S * 0.685)
    fold = int(S * 0.165)
    sh_l = Image.new("RGBA", (S, S), (0, 0, 0, 0))
    ox, oy = int(S * 0.012), int(S * 0.018)
    ImageDraw.Draw(sh_l).polygon([(doc_l+ox, doc_t+oy), (doc_r-fold+ox, doc_t+oy), (doc_r+ox, doc_t+fold+oy), (doc_r+ox, doc_b+oy), (doc_l+ox, doc_b+oy)], fill=(2, 6, 23, 115))
    im = Image.alpha_composite(im, sh_l)

    fp = get_vietnamese_font_path(bold=True)
    try:
        f_r = ImageFont.truetype(fp, int(S * 0.315)) if fp else ImageFont.load_default()
        f_lbl = ImageFont.truetype(fp, int(S * 0.158)) if fp else ImageFont.load_default()
    except Exception:
        f_r = f_lbl = ImageFont.load_default()

    doc_l_im = Image.new("RGBA", (S, S), (0, 0, 0, 0))
    ddr = ImageDraw.Draw(doc_l_im)
    ddr.polygon([(doc_l, doc_t), (doc_r-fold, doc_t), (doc_r, doc_t+fold), (doc_r, doc_b), (doc_l, doc_b)], fill=(248, 250, 252, 255))
    ddr.rectangle([doc_l, doc_t, doc_l + int(S * 0.048), doc_b], fill=(37, 99, 235, 255))
    ddr.polygon([(doc_r-fold, doc_t), (doc_r, doc_t+fold), (doc_r-fold, doc_t+fold)], fill=(37, 99, 235, 255))
    ddr.text((int(S * 0.285), int(S * 0.195)), "R", fill=(15, 23, 42, 255), font=f_r)
    lx1, lx2 = int(S * 0.555), int(S * 0.745)
    for k, (wr, col) in enumerate([(0.70, (37, 99, 235, 255)), (1.0, (100, 116, 139, 255)), (0.84, (148, 163, 184, 255))]):
        ly = int(S * (0.335 + k * 0.068))
        ddr.rounded_rectangle([lx1, ly, int(lx1 + (lx2 - lx1) * wr), ly + int(S * 0.028)], radius=int(S * 0.014), fill=col)
    im = Image.alpha_composite(im, doc_l_im)

    pl, pt, pr, pb = int(S * 0.11), int(S * 0.61), int(S * 0.89), int(S * 0.865)
    prad = int(S * 0.078)
    pill_sh = Image.new("RGBA", (S, S), (0, 0, 0, 0))
    ImageDraw.Draw(pill_sh).rounded_rectangle([pl, pt + int(S * 0.022), pr, pb + int(S * 0.022)], radius=prad, fill=(2, 6, 23, 140))
    im = Image.alpha_composite(im, pill_sh)

    pill = Image.new("RGBA", (S, S), (0, 0, 0, 0))
    ImageDraw.Draw(pill).rounded_rectangle([pl, pt, pr, pb], radius=prad, fill=(220, 38, 38, 255), outline=(248, 250, 252, 245), width=max(3, S // 80))
    im = Image.alpha_composite(im, pill)

    gloss = Image.new("RGBA", (S, S), (0, 0, 0, 0))
    ImageDraw.Draw(gloss).rounded_rectangle([pl + int(S * 0.028), pt + int(S * 0.018), pr - int(S * 0.028), pt + int(S * 0.075)], radius=int(S * 0.03), fill=(255, 255, 255, 34))
    im = Image.alpha_composite(im, gloss)

    txt_l = Image.new("RGBA", (S, S), (0, 0, 0, 0))
    tdr = ImageDraw.Draw(txt_l)
    bb = tdr.textbbox((0, 0), "RinPDF", font=f_lbl)
    tx = (pl + pr - (bb[2] - bb[0])) // 2 - bb[0]
    ty = (pt + pb - (bb[3] - bb[1])) // 2 - bb[1]
    tdr.text((tx, ty), "RinPDF", fill=(255, 255, 255, 255), font=f_lbl)
    im = Image.alpha_composite(im, txt_l)

    out_im = im.resize((256, 256), Image.Resampling.LANCZOS)
    out_im.save(out_ico_path, format="ICO", sizes=[(256, 256), (128, 128), (64, 64), (48, 48), (32, 32), (24, 24), (16, 16)])
    _safe_print(f"Đã tạo thành công biểu tượng RinPDF: {os.path.abspath(out_ico_path)}")
    return True


# ==============================================================================
# XỬ LÝ ẢNH NÂNG CAO: TÁCH NỀN LOGO + LÀM NÉT TRANG SCAN + OCR GEMINI
# ==============================================================================
def auto_clean_logo_image(
    image_bytes: bytes, sensitivity: int = 34, remove_inner_bg: bool = False,
    opacity: float = 1.0, angle: float = 0.0, auto_trim: bool = True,
) -> bytes:
    if not HAS_PIL:
        return image_bytes
    im = Image.open(io.BytesIO(image_bytes)).convert("RGBA")
    if HAS_NUMPY:
        arr = np.array(im, dtype=np.uint8)
        h, w = arr.shape[:2]
        alpha = arr[:, :, 3].copy()
        border_alpha = np.concatenate([alpha[0, :], alpha[-1, :], alpha[:, 0], alpha[:, -1]])
        already_transparent = (np.mean(border_alpha < 200) > 0.25)

        if not already_transparent and sensitivity > 0:
            rgb = arr[:, :, :3].astype(np.float32)
            b = max(2, min(8, min(h, w) // 20))
            border_pixels = np.concatenate([
                rgb[:b, :, :].reshape(-1, 3), rgb[-b:, :, :].reshape(-1, 3),
                rgb[:, :b, :].reshape(-1, 3), rgb[:, -b:, :].reshape(-1, 3),
            ], axis=0)
            bg_color = np.median(border_pixels, axis=0)
            dist = np.linalg.norm(rgb - bg_color, axis=2)
            thresh = float(max(6, min(140, sensitivity)))
            soft_band = max(12.0, thresh * 0.55)

            if remove_inner_bg or not HAS_CV2:
                soft_alpha = np.clip((dist - thresh) / soft_band, 0.0, 1.0)
                new_alpha = (soft_alpha * 255.0).astype(np.uint8)
            else:
                bg_cand = (dist < (thresh + soft_band * 0.65)).astype(np.uint8)
                _, labels = cv2.connectedComponents(bg_cand, connectivity=4)
                edge_labels = set(np.unique(labels[0, :])) | set(np.unique(labels[-1, :])) | \
                              set(np.unique(labels[:, 0])) | set(np.unique(labels[:, -1]))
                edge_labels.discard(0)
                outer_bg = np.isin(labels, list(edge_labels))
                kernel = cv2.getStructuringElement(cv2.MORPH_ELLIPSE, (3, 3))
                soft_alpha = np.clip((dist - thresh) / soft_band, 0.0, 1.0)
                dilated_bg = cv2.dilate(outer_bg.astype(np.uint8), kernel, iterations=2).astype(bool)
                new_alpha = np.where(outer_bg, 0, 255).astype(np.uint8)
                bz = (~outer_bg) & dilated_bg
                new_alpha[bz] = np.minimum(new_alpha[bz], (soft_alpha[bz] * 255.0).astype(np.uint8))
                new_alpha = cv2.GaussianBlur(new_alpha, (3, 3), 0.7)
            arr[:, :, 3] = np.minimum(alpha, new_alpha)
        elif HAS_CV2:
            arr[:, :, 3] = cv2.GaussianBlur(alpha, (3, 3), 0.4)

        if auto_trim:
            ys, xs = np.where(arr[:, :, 3] > 18)
            if len(xs) > 0 and len(ys) > 0:
                cropped = arr[int(ys.min()):int(ys.max()) + 1, int(xs.min()):int(xs.max()) + 1]
                ch, cw = cropped.shape[:2]
                pad = max(6, int(max(ch, cw) * 0.04))
                canvas = np.zeros((ch + pad * 2, cw + pad * 2, 4), dtype=np.uint8)
                canvas[pad:pad + ch, pad:pad + cw] = cropped
                arr = canvas

        op = max(0.05, min(1.0, float(opacity)))
        if op < 0.999:
            arr[:, :, 3] = (arr[:, :, 3].astype(np.float32) * op).astype(np.uint8)
        im = Image.fromarray(arr, mode="RGBA")
    if abs(float(angle)) > 0.1:
        im = im.rotate(float(angle), resample=Image.Resampling.BICUBIC, expand=True)
    buf = io.BytesIO()
    im.save(buf, format="PNG", optimize=True)
    return buf.getvalue()


def enhance_scan_page_image(pil_img: "Image.Image", mode: str = "clean_scan") -> bytes:
    rgb_img = _flatten_to_rgb(pil_img)
    if HAS_CV2 and HAS_NUMPY:
        arr = np.array(rgb_img)
        if mode == "bw_crisp":
            gray = cv2.cvtColor(arr, cv2.COLOR_RGB2GRAY)
            den = cv2.fastNlMeansDenoising(gray, h=9)
            bw = cv2.adaptiveThreshold(den, 255, cv2.ADAPTIVE_THRESH_GAUSSIAN_C, cv2.THRESH_BINARY, 31, 14)
            out_im = Image.fromarray(bw).convert("RGB")
        elif mode == "sharpen":
            lab = cv2.cvtColor(arr, cv2.COLOR_RGB2LAB)
            l, a, b = cv2.split(lab)
            cl = cv2.createCLAHE(clipLimit=2.0, tileGridSize=(8, 8)).apply(l)
            merged = cv2.cvtColor(cv2.merge((cl, a, b)), cv2.COLOR_LAB2RGB)
            blur = cv2.GaussianBlur(merged, (0, 0), 1.4)
            sharp = cv2.addWeighted(merged, 1.45, blur, -0.45, 0)
            out_im = Image.fromarray(np.clip(sharp, 0, 255).astype(np.uint8))
        else:
            hsv = cv2.cvtColor(arr, cv2.COLOR_RGB2HSV)
            paper_mask = (hsv[:, :, 1] < 42) & (hsv[:, :, 2] > 168)
            cleaned = arr.copy()
            cleaned[paper_mask] = [255, 255, 255]
            blur = cv2.GaussianBlur(cleaned, (0, 0), 1.1)
            sharp = cv2.addWeighted(cleaned, 1.32, blur, -0.32, 0)
            out_im = Image.fromarray(np.clip(sharp, 0, 255).astype(np.uint8))
    else:
        out_im = ImageEnhance.Contrast(ImageEnhance.Sharpness(rgb_img).enhance(1.6)).enhance(1.25)

    buf = io.BytesIO()
    out_im.save(buf, format="JPEG", quality=93, subsampling=0, optimize=True)
    return buf.getvalue()




# ==============================================================================
# ĐỘNG CƠ NẮN THẲNG & LÀM PHẲNG TRANG PDF CHỤP / SCAN + NỘI SUY TẨY VẾT MỰC
# ==============================================================================
def _order_quad_points(pts: "np.ndarray") -> "np.ndarray":
    rect = np.zeros((4, 2), dtype="float32")
    s = pts.sum(axis=1)
    rect[0] = pts[np.argmin(s)]      # Trên-Trái
    rect[2] = pts[np.argmax(s)]      # Dưới-Phải
    diff = np.diff(pts, axis=1)
    rect[1] = pts[np.argmin(diff)]   # Trên-Phải
    rect[3] = pts[np.argmax(diff)]   # Dưới-Trái
    return rect


def _warp_perspective_4pts(rgb: "np.ndarray", pts_xy: "np.ndarray") -> "np.ndarray":
    rect = _order_quad_points(pts_xy.astype("float32"))
    tl, tr, br, bl = rect
    max_w = max(160, int(round(max(np.linalg.norm(br - bl), np.linalg.norm(tr - tl)))))
    max_h = max(160, int(round(max(np.linalg.norm(tr - br), np.linalg.norm(tl - bl)))))
    dst = np.array([[0, 0], [max_w - 1, 0], [max_w - 1, max_h - 1], [0, max_h - 1]], dtype="float32")
    M = cv2.getPerspectiveTransform(rect, dst)
    return cv2.warpPerspective(rgb, M, (max_w, max_h), flags=cv2.INTER_CUBIC, borderMode=cv2.BORDER_REPLICATE)


def _detect_document_quad(rgb: "np.ndarray") -> Optional["np.ndarray"]:
    h, w = rgb.shape[:2]
    scale = min(1.0, 900.0 / max(h, w))
    small = cv2.resize(rgb, (max(64, int(w * scale)), max(64, int(h * scale))), interpolation=cv2.INTER_AREA) if scale < 1.0 else rgb.copy()
    sh, sw = small.shape[:2]
    img_area = float(sh * sw)
    gray = cv2.cvtColor(small, cv2.COLOR_RGB2GRAY)
    blur = cv2.GaussianBlur(gray, (5, 5), 0)
    edges = cv2.Canny(blur, 45, 145)
    edges = cv2.morphologyEx(edges, cv2.MORPH_CLOSE, cv2.getStructuringElement(cv2.MORPH_RECT, (5, 5)), iterations=2)
    cnts, _ = cv2.findContours(edges, cv2.RETR_EXTERNAL, cv2.CHAIN_APPROX_SIMPLE)
    for c in sorted(cnts, key=cv2.contourArea, reverse=True)[:8]:
        area = cv2.contourArea(c)
        if area < img_area * 0.22 or area > img_area * 0.96:
            continue
        approx = cv2.approxPolyDP(c, 0.025 * cv2.arcLength(c, True), True)
        if len(approx) == 4 and cv2.isContourConvex(approx):
            return approx.reshape(4, 2).astype("float32") / scale
    return None


def _estimate_skew_angle(rgb: "np.ndarray") -> float:
    h, w = rgb.shape[:2]
    scale = min(1.0, 880.0 / max(h, w))
    small = cv2.resize(rgb, (max(64, int(w * scale)), max(64, int(h * scale))), interpolation=cv2.INTER_AREA)
    gray = cv2.cvtColor(small, cv2.COLOR_RGB2GRAY)
    bw = cv2.adaptiveThreshold(gray, 255, cv2.ADAPTIVE_THRESH_GAUSSIAN_C, cv2.THRESH_BINARY_INV, 25, 15)
    my, mx = int(bw.shape[0] * 0.05), int(bw.shape[1] * 0.05)
    if bw.shape[0] > 40 and bw.shape[1] > 40:
        bw[:my, :] = 0; bw[-my:, :] = 0; bw[:, :mx] = 0; bw[:, -mx:] = 0
    sh, sw = bw.shape[:2]
    center = (sw / 2.0, sh / 2.0)

    def score_deg(deg: float) -> float:
        M = cv2.getRotationMatrix2D(center, deg, 1.0)
        rot = cv2.warpAffine(bw, M, (sw, sh), flags=cv2.INTER_NEAREST, borderValue=0)
        proj = np.sum(rot > 0, axis=1, dtype=np.float64)
        return float(np.var(proj))

    best_deg, best_sc = 0.0, score_deg(0.0)
    for deg in np.arange(-14.0, 14.5, 1.0):
        sc = score_deg(float(deg))
        if sc > best_sc:
            best_sc, best_deg = sc, float(deg)
    fine_deg = best_deg
    for deg in np.arange(best_deg - 1.2, best_deg + 1.25, 0.15):
        sc = score_deg(float(deg))
        if sc > best_sc:
            best_sc, fine_deg = sc, float(deg)
    return round(fine_deg, 2) if abs(fine_deg) >= 0.2 else 0.0


def _flatten_illumination(rgb: "np.ndarray") -> "np.ndarray":
    """Khử bóng tối, bóng chụp điện thoại & bóng cong gáy sách trên kênh độ sáng L (giữ nguyên 100% màu dấu đỏ, chữ ký xanh)."""
    lab = cv2.cvtColor(rgb, cv2.COLOR_RGB2LAB)
    l, a, b = cv2.split(lab)
    h, w = l.shape[:2]
    k = max(21, (min(h, w) // 22) | 1)
    bg = cv2.GaussianBlur(cv2.morphologyEx(l, cv2.MORPH_CLOSE, cv2.getStructuringElement(cv2.MORPH_ELLIPSE, (15, 15))), (k, k), 0)
    norm_l = np.clip((l.astype(np.float32) / np.maximum(bg.astype(np.float32), 1.0)) * 252.0, 0, 255).astype(np.uint8)
    merged = cv2.cvtColor(cv2.merge((norm_l, a, b)), cv2.COLOR_LAB2RGB)
    blur = cv2.GaussianBlur(merged, (0, 0), 1.0)
    return np.clip(cv2.addWeighted(merged, 1.24, blur, -0.24, 0), 0, 255).astype(np.uint8)


def straighten_and_flatten_page_image(
    pil_img: "Image.Image",
    mode: str = "auto_full",
    remove_shadow: bool = True,
    manual_corners: Optional[List[List[float]]] = None,
) -> Tuple[bytes, Dict[str, Any]]:
    """Làm phẳng & nắn thẳng trang ảnh chụp / scan bị lệch:
    - mode='manual_4pt': kéo phẳng theo đúng 4 góc chuẩn hóa người dùng chọn
    - mode='auto_full': tự phát hiện viền giấy chụp (nắn phối cảnh) + tự nắn thẳng góc nghiêng chữ + khử bóng
    - mode='deskew_only': chỉ nắn thẳng góc nghiêng dòng chữ (giữ khung scan)
    """
    rgb = np.array(_flatten_to_rgb(pil_img)) if (HAS_CV2 and HAS_NUMPY) else None
    info: Dict[str, Any] = {"warped": False, "angle_deg": 0.0, "shadow_removed": False}

    if rgb is None:
        buf = io.BytesIO()
        _flatten_to_rgb(pil_img).save(buf, format="JPEG", quality=93, subsampling=0)
        return buf.getvalue(), info

    h, w = rgb.shape[:2]
    if mode == "manual_4pt" and manual_corners and len(manual_corners) == 4:
        pts_px = np.array([[float(p[0]) * w, float(p[1]) * h] for p in manual_corners], dtype="float32")
        rgb = _warp_perspective_4pts(rgb, pts_px)
        info["warped"] = True
    elif mode == "auto_full":
        quad = _detect_document_quad(rgb)
        if quad is not None:
            rgb = _warp_perspective_4pts(rgb, quad)
            info["warped"] = True

    if mode in ("auto_full", "deskew_only"):
        angle = _estimate_skew_angle(rgb)
        if abs(angle) >= 0.2:
            ch, cw = rgb.shape[:2]
            # Lấy màu giấy sáng xung quanh viền để bù góc xoay không bị đen
            b_pix = np.concatenate([rgb[:6, :, :].reshape(-1, 3), rgb[-6:, :, :].reshape(-1, 3)], axis=0)
            paper_col = tuple(int(v) for v in np.percentile(b_pix, 82, axis=0))
            M = cv2.getRotationMatrix2D((cw / 2.0, ch / 2.0), angle, 1.0)
            rgb = cv2.warpAffine(rgb, M, (cw, ch), flags=cv2.INTER_CUBIC, borderMode=cv2.BORDER_CONSTANT, borderValue=paper_col)
            info["angle_deg"] = angle

    if remove_shadow:
        rgb = _flatten_illumination(rgb)
        info["shadow_removed"] = True

    out_im = Image.fromarray(rgb)
    buf = io.BytesIO()
    out_im.save(buf, format="JPEG", quality=93, subsampling=0, optimize=True)
    return buf.getvalue(), info


def inpaint_ink_blots_on_page(pil_img: "Image.Image", strokes: List[Dict[str, Any]]) -> bytes:
    """Dùng OpenCV TELEA Inpainting tái tạo vân giấy mượt mà tại các nét cục tẩy để xóa vết mực trên trang scan."""
    rgb = np.array(_flatten_to_rgb(pil_img))
    h, w = rgb.shape[:2]
    mask = np.zeros((h, w), dtype=np.uint8)
    for st in strokes:
        pts = st.get("points") or []
        rad = max(3, int(round(float(st.get("radiusNorm", 0.014)) * w)))
        if len(pts) == 1:
            cv2.circle(mask, (int(pts[0][0] * w), int(pts[0][1] * h)), rad, 255, -1)
        elif len(pts) >= 2:
            for k in range(len(pts) - 1):
                p1 = (int(pts[k][0] * w), int(pts[k][1] * h))
                p2 = (int(pts[k + 1][0] * w), int(pts[k + 1][1] * h))
                cv2.line(mask, p1, p2, 255, max(4, rad * 2), lineType=cv2.LINE_AA)
    if HAS_CV2 and np.any(mask > 0):
        bgr = cv2.cvtColor(rgb, cv2.COLOR_RGB2BGR)
        inpainted = cv2.inpaint(bgr, mask, inpaintRadius=max(4, min(14, w // 120)), flags=cv2.INPAINT_TELEA)
        rgb = cv2.cvtColor(inpainted, cv2.COLOR_BGR2RGB)
    buf = io.BytesIO()
    Image.fromarray(rgb).save(buf, format="JPEG", quality=94, subsampling=0, optimize=True)
    return buf.getvalue()


def _preprocess_for_ocr(img: "Image.Image") -> "Image.Image":
    if not HAS_CV2 or not HAS_NUMPY:
        return img.convert("L")
    rgb = np.array(_flatten_to_rgb(img))
    gray = cv2.cvtColor(rgb, cv2.COLOR_RGB2GRAY)
    den = cv2.fastNlMeansDenoising(gray, h=9)
    bw = cv2.adaptiveThreshold(den, 255, cv2.ADAPTIVE_THRESH_GAUSSIAN_C, cv2.THRESH_BINARY, 31, 15)
    return Image.fromarray(bw)


LAST_USED_GEMINI_MODEL: str = DEFAULT_GEMINI_MODEL


def _build_genai_config(model_id: str, as_json: bool = False, thinking_level: Optional[str] = None) -> Any:
    """Xây dựng GenerateContentConfig đúng chuẩn cho cả Gemini 4 (Carbon/Neon/Hydrogen/Argon) và Gemini 3/2.5:
    - Gemini 4: KHÔNG truyền temperature/top_p/top_k (tránh lỗi 400 validation), đặt max_output_tokens=65536 và ThinkingConfig(thinking_level=...).
    - Gemini 3 / 2.5: Giữ temperature=0.0 cho độ chính xác OCR tuyệt đối.
    """
    is_g4 = str(model_id or "").lower().startswith("gemini-4")
    kwargs: Dict[str, Any] = {}
    if as_json:
        kwargs["response_mime_type"] = "application/json"

    if is_g4:
        kwargs["max_output_tokens"] = 65536
        lvl = (thinking_level or CONFIG.get("gemini_thinking_level") or DEFAULT_GEMINI_THINKING_LEVEL).lower()
        # Carbon & Argon chỉ hỗ trợ tối đa 'high'; Neon & Hydrogen hỗ trợ tới 'xhigh'
        if ("carbon" in model_id.lower() or "argon" in model_id.lower()) and lvl == "xhigh":
            lvl = "high"
        if lvl not in ("low", "medium", "high", "xhigh"):
            lvl = "low"
        try:
            if hasattr(genai_types, "ThinkingConfig"):
                kwargs["thinking_config"] = genai_types.ThinkingConfig(thinking_level=lvl)
        except Exception:
            pass
    else:
        kwargs["temperature"] = 0.0

    try:
        return genai_types.GenerateContentConfig(**kwargs)
    except Exception:
        # Dự phòng nếu phiên bản google-genai cài trên máy cũ hơn chưa có field thinking_level
        kwargs.pop("thinking_config", None)
        return genai_types.GenerateContentConfig(**kwargs)


def _extract_json_block(raw: str) -> Any:
    """Trích xuất JSON an toàn ngay cả khi AI trả thêm markdown fence hoặc lời dẫn ngắn."""
    txt = (raw or "").strip()
    if txt.startswith("```"):
        txt = re.sub(r"^```(?:json)?\s*|\s*```$", "", txt, flags=re.S).strip()
    try:
        return json.loads(txt)
    except Exception:
        m = re.search(r"(\{.*\}|\[.*\])", txt, flags=re.S)
        if m:
            return json.loads(m.group(1))
        raise


def _is_quota_zero_or_unavailable(err_text: str) -> bool:
    """Nhận diện lỗi model không khả dụng hoặc hết hạn mức Paid Tier (limit: 0 / billing / plan) để nhảy ngay sang model Free tiếp theo mà không chờ ngủ."""
    low = (err_text or "").lower()
    if any(k in low for k in ("404", "not_found", "403", "permission_denied", "not found", "not available")):
        return True
    if ("429" in low or "resource_exhausted" in low) and any(k in low for k in ("plan", "billing", "limit: 0", "free_tier", "exceeded your current quota")):
        return True
    return False


def _mask_api_key(key: str) -> str:
    k = (key or "").strip()
    if len(k) <= 10:
        return "****" if k else ""
    return f"{k[:7]}...{k[-4:]}"


def _auto_detect_gemini_key_tier(api_key: str) -> Dict[str, Any]:
    """Tự động kiểm tra API Key là gói Trả phí (Paid/Billing Tier) hay Miễn phí (Free Tier) và trả về bộ Model tối ưu tương ứng."""
    key = (api_key or "").strip()
    if not HAS_GENAI or not key:
        return {"detected": False, "plan": "free", "model": DEFAULT_GEMINI_MODEL, "fast_model": DEFAULT_GEMINI_FAST_MODEL, "message": ""}
    try:
        client = genai.Client(api_key=key)

        def _try_model(mid: str) -> bool:
            try:
                cfg = _build_genai_config(mid, as_json=False, thinking_level="low")
                client.models.generate_content(model=mid, contents=["OK"], config=cfg)
                return True
            except Exception:
                return False

        # Thử trước model Paid Tier (Gemini 4 Pro) -> Nếu chạy được nghĩa là Key đã bật Billing trả phí!
        for paid_m, paid_fast in (("gemini-4-neon", "gemini-4-hydrogen"), ("gemini-4-carbon", "gemini-4-hydrogen"), ("gemini-4-hydrogen", "gemini-4-hydrogen")):
            if _try_model(paid_m):
                return {
                    "detected": True,
                    "plan": "paid",
                    "model": paid_m,
                    "fast_model": paid_fast,
                    "message": f"Đã tự nhận diện API Key gói Trả phí (Paid/Billing Tier) — Tự động chuyển toàn hệ thống sang bộ {paid_m} & {paid_fast}!"
                }

        # Nếu chưa bật Billing -> Chọn model mạnh nhất của gói Free AI Studio!
        for free_m, free_fast in (("gemini-3.8-flash", "gemini-3.7-flash"), ("gemini-3.7-flash", "gemini-3.6-flash"), ("gemini-3.6-flash", "gemini-3.5-flash"), ("gemini-3.5-flash", "gemini-3.5-flash-lite"), ("gemini-3.5-flash-lite", "gemini-3.5-flash-lite"), ("gemini-2.5-flash", "gemini-2.5-flash")):
            if _try_model(free_m):
                return {
                    "detected": True,
                    "plan": "free",
                    "model": free_m,
                    "fast_model": free_fast,
                    "message": f"Đã tự nhận diện API Key gói Miễn phí (AI Studio Free Tier) — Tự động tối ưu toàn hệ thống sang {free_m} & {free_fast}!"
                }
    except Exception:
        pass
    return {"detected": False, "plan": "free", "model": DEFAULT_GEMINI_MODEL, "fast_model": DEFAULT_GEMINI_FAST_MODEL, "message": ""}


def run_gemini_vision_ocr(
    images: List[Tuple[int, "Image.Image"]],
    prompt_text: str,
    as_json: bool = False,
    model_override: Optional[str] = None,
    prefer_fast: bool = False,
    thinking_level: Optional[str] = None,
) -> str:
    global LAST_USED_GEMINI_MODEL
    if not HAS_GENAI:
        raise RuntimeError("Thiếu thư viện google-genai. Chạy lệnh: pip install -U google-genai")
    key = get_active_gemini_api_key()
    if not key:
        raise RuntimeError("NEED_GEMINI_API_KEY: Bạn chưa nhập Gemini API Key. Hãy mở Cài đặt (Ctrl+K) và nhập API Key của bạn để sử dụng tính năng AI.")
    client = genai.Client(api_key=key)

    # Chuỗi ưu tiên chuẩn cho Google AI Studio Free Tier (3.8 -> 3.7 -> 3.6 -> 3.5 -> 3.5-lite) & Paid Tier
    if model_override:
        cand_order = [model_override, CONFIG.get("gemini_model"), "gemini-3.8-flash", "gemini-3.7-flash", "gemini-3.6-flash", "gemini-3.5-flash", "gemini-3.5-flash-lite", "gemini-2.5-flash"]
    elif prefer_fast:
        cand_order = [CONFIG.get("gemini_fast_model"), DEFAULT_GEMINI_FAST_MODEL, "gemini-3.8-flash", "gemini-3.5-flash-lite", "gemini-3.6-flash", "gemini-3.5-flash", "gemini-2.5-flash"]
    else:
        cand_order = [CONFIG.get("gemini_model"), DEFAULT_GEMINI_MODEL, "gemini-3.8-flash", "gemini-3.7-flash", "gemini-3.6-flash", "gemini-3.5-flash", "gemini-3.5-flash-lite", "gemini-2.5-flash"]

    models: List[str] = []
    for m in cand_order:
        ms = (m or "").strip()
        if ms and ms not in models:
            models.append(ms)

    contents: List[Any] = [prompt_text]
    for pno, im in images:
        cp = _flatten_to_rgb(im).copy()
        cp.thumbnail((1800, 1800), Image.Resampling.LANCZOS)
        contents.append(f"--- Trang {pno} ---")
        contents.append(cp)

    last_err = None
    for mdl in models:
        cfg = _build_genai_config(mdl, as_json=as_json, thinking_level=thinking_level)
        skip_model = False
        for attempt in range(3):
            try:
                resp = client.models.generate_content(model=mdl, contents=contents, config=cfg)
                LAST_USED_GEMINI_MODEL = mdl
                return (resp.text or "").strip()
            except Exception as exc:
                last_err = exc
                et = str(exc)
                # Nếu model chỉ dành cho gói Paid (429 quota/billing) hoặc 404 -> bỏ qua NGAY LẬP TỨC sang model Free mạnh nhất!
                if _is_quota_zero_or_unavailable(et):
                    skip_model = True
                    break
                if "thinking" in et.lower() and "400" in et:
                    cfg = genai_types.GenerateContentConfig(response_mime_type="application/json") if as_json else genai_types.GenerateContentConfig()
                    continue
                if any(c in et for c in ("503", "UNAVAILABLE", "429", "RESOURCE_EXHAUSTED", "overloaded", "DEADLINE_EXCEEDED")):
                    time.sleep(1.8 * (2 ** attempt))
                    continue
                raise
        if skip_model:
            continue
    raise RuntimeError(f"Không thể gọi Gemini AI (đã thử {', '.join(models[:5])}). Hãy kiểm tra hạn mức API Key trong Cài đặt (Ctrl+K) hoặc dùng OCR Offline. Chi tiết: {last_err}")


def _opencv_detect_sideways_cw(rgb: "np.ndarray") -> int:
    """Phát hiện trang scan bị nằm ngang 90°/270° bằng phương sai phép chiếu dòng chữ + phân bố lề đầu dòng (hoạt động 100% offline)."""
    if not HAS_CV2 or not HAS_NUMPY:
        return 0
    h, w = rgb.shape[:2]
    scale = min(1.0, 720.0 / max(h, w))
    small = cv2.resize(rgb, (max(64, int(w * scale)), max(64, int(h * scale))), interpolation=cv2.INTER_AREA)
    gray = cv2.cvtColor(small, cv2.COLOR_RGB2GRAY)
    bw = cv2.adaptiveThreshold(gray, 255, cv2.ADAPTIVE_THRESH_GAUSSIAN_C, cv2.THRESH_BINARY_INV, 25, 15)
    my, mx = max(2, int(bw.shape[0] * 0.04)), max(2, int(bw.shape[1] * 0.04))
    if bw.shape[0] > 40 and bw.shape[1] > 40:
        bw[:my, :] = 0; bw[-my:, :] = 0; bw[:, :mx] = 0; bw[:, -mx:] = 0
    ink = (bw > 0).astype(np.float64)
    if ink.sum() < 200:
        return 0
    row_proj = ink.sum(axis=1)
    col_proj = ink.sum(axis=0)
    row_score = float(np.var(row_proj) / (np.mean(row_proj) ** 2 + 1e-6))
    col_score = float(np.var(col_proj) / (np.mean(col_proj) ** 2 + 1e-6))
    if col_score > row_score * 1.30:
        sh = ink.shape[0]
        top_half = float(ink[:sh // 2, :].sum())
        bot_half = float(ink[sh // 2:, :].sum())
        return 270 if top_half >= bot_half else 90
    return 0


def _detect_page_upright_rotation_cw(pdf_path: str, page_idx: int, use_ai: bool = True) -> Tuple[int, str]:
    """Tự nhận diện góc cần xoay theo chiều kim đồng hồ (0, 90, 180, 270) để trang PDF và chữ đứng thẳng hoàn hảo:
    Tầng 1: Phân tích vector hướng dòng chữ gốc trong PDF (PyMuPDF line['dir']) — siêu nhanh & chính xác 100%.
    Tầng 2: Tesseract OSD (image_to_osd) cho trang scan/ảnh chụp (offline).
    Tầng 3: AI Vision (Gemini 3.8 Flash) cho trang scan ngược 180° / ảnh chụp mờ / bảng biểu.
    Tầng 4: OpenCV Projection Profile offline dự phòng.
    """
    pil_im = None
    with fitz.open(pdf_path) as doc:
        page = doc[page_idx]
        # Tầng 1: Phân tích hướng dòng chữ gốc trong lớp text PDF
        dir_weights = {0: 0, 90: 0, 180: 0, 270: 0}
        total_chars = 0
        try:
            pdict = page.get_text("dict")
            for blk in pdict.get("blocks", []):
                if blk.get("type", 0) != 0:
                    continue
                for ln in blk.get("lines", []):
                    dx, dy = ln.get("dir", (1.0, 0.0))
                    n_ch = sum(len((sp.get("text") or "").strip()) for sp in ln.get("spans", []))
                    if n_ch <= 0:
                        continue
                    total_chars += n_ch
                    if dx > 0.7:
                        dir_weights[0] += n_ch
                    elif dy > 0.7:
                        dir_weights[270] += n_ch
                    elif dx < -0.7:
                        dir_weights[180] += n_ch
                    elif dy < -0.7:
                        dir_weights[90] += n_ch
        except Exception:
            pass

        if total_chars >= 15:
            best_deg = max(dir_weights, key=lambda k: dir_weights[k])
            if dir_weights[best_deg] / max(1, total_chars) >= 0.58:
                return best_deg, "Nhận diện hướng chữ PDF gốc"

        # Trang scan/ảnh chụp -> render ảnh 145 DPI để nhận diện hướng chữ
        pix = page.get_pixmap(dpi=145, alpha=False)
        if HAS_PIL:
            pil_im = Image.frombytes("RGB", [pix.width, pix.height], pix.samples)

    if pil_im is None:
        return 0, "Không đọc được ảnh trang"

    # Tầng 2: Tesseract OSD (Orientation & Script Detection)
    tcmd = resolve_tesseract_cmd() if HAS_OCR else None
    if tcmd:
        try:
            pytesseract.pytesseract.tesseract_cmd = tcmd
            osd = pytesseract.image_to_osd(pil_im, output_type=pytesseract.Output.DICT)
            conf = float(osd.get("orientation_conf", 0.0) or 0.0)
            rot_cw = int(osd.get("rotate", 0) or 0) % 360
            if rot_cw in (0, 90, 180, 270) and conf >= 1.5:
                return rot_cw, f"Tesseract OSD (độ tin cậy {conf:.1f})"
        except Exception:
            pass

    # Tầng 3: AI Vision (chính xác cao cả 90°/180°/270° trên ảnh scan/chụp điện thoại)
    if use_ai and has_active_gemini_key():
        try:
            small_im = _flatten_to_rgb(pil_im).copy()
            small_im.thumbnail((920, 920), Image.Resampling.LANCZOS)
            prompt_ori = (
                "Quan sát hướng chữ và bố cục trang tài liệu trong ảnh này. "
                "Cho biết cần xoay ảnh theo CHIỀU KIM ĐỒNG HỒ bao nhiêu độ (chỉ một trong 4 số: 0, 90, 180, 270) để chữ đứng thẳng đọc bình thường từ trái sang phải?\n"
                "- 0: Chữ đã đứng thẳng bình thường.\n"
                "- 90: Chữ đang chạy từ dưới lên trên (phải nghiêng đầu sang trái để đọc) -> cần xoay phải 90 độ.\n"
                "- 180: Chữ bị lộn ngược đầu -> cần xoay 180 độ.\n"
                "- 270: Chữ đang chạy từ trên xuống dưới (phải nghiêng đầu sang phải để đọc) -> cần xoay trái 90 độ (= 270 độ cùng chiều kim đồng hồ).\n"
                'Trả về JSON duy nhất: {"rotate_cw": 0}'
            )
            raw = run_gemini_vision_ocr([(page_idx + 1, small_im)], prompt_ori, as_json=True, prefer_fast=True)
            obj = _extract_json_block(raw)
            deg = int(obj.get("rotate_cw", 0)) % 360
            if deg in (0, 90, 180, 270):
                return deg, f"AI Vision ({LAST_USED_GEMINI_MODEL})"
        except Exception:
            pass

    # Tầng 4: OpenCV Projection Profile (Offline dự phòng)
    if HAS_CV2 and HAS_NUMPY:
        deg = _opencv_detect_sideways_cw(np.array(_flatten_to_rgb(pil_im)))
        return deg, "Phân tích dòng chữ OpenCV (Offline)"

    return 0, "Giữ nguyên"


def _stamp_logo_on_doc(doc, logo_png_bytes: bytes, position: str = "center", scale_pct: float = 38.0):
    iw, ih = Image.open(io.BytesIO(logo_png_bytes)).size if HAS_PIL else (300, 300)
    aspect = ih / max(iw, 1)
    ratio = max(0.08, min(0.85, scale_pct / 100.0))
    for page in doc:
        pw, ph = page.rect.width, page.rect.height
        tw = pw * ratio
        th = tw * aspect
        if th > ph * 0.78:
            th = ph * 0.78
            tw = th / max(aspect, 0.01)
        m = 26.0
        if position == "tile":
            tile_w = min(tw, pw * 0.28)
            tile_h = tile_w * aspect
            for r in range(3):
                for c in range(2):
                    cx, cy = pw * (c + 0.5) / 2, ph * (r + 0.5) / 3
                    page.insert_image(fitz.Rect(cx - tile_w / 2, cy - tile_h / 2, cx + tile_w / 2, cy + tile_h / 2), stream=logo_png_bytes, overlay=True, keep_proportion=True)
        else:
            pos_map = {
                "top_left": fitz.Rect(m, m, m + tw, m + th),
                "top_right": fitz.Rect(pw - m - tw, m, pw - m, m + th),
                "bottom_left": fitz.Rect(m, ph - m - th, m + tw, ph - m),
                "bottom_right": fitz.Rect(pw - m - tw, ph - m - th, pw - m, ph - m),
                "center": fitz.Rect((pw - tw) / 2, (ph - th) / 2, (pw + tw) / 2, (ph + th) / 2),
            }
            page.insert_image(pos_map.get(position, pos_map["center"]), stream=logo_png_bytes, overlay=True, keep_proportion=True)


# ==============================================================================


# ==============================================================================
# ĐĂNG KÝ MỞ TỆP PDF MẶC ĐỊNH TRÊN WINDOWS + CÀI ĐẶT CỐ ĐỊNH + INNO SETUP
# ==============================================================================
WIN_PROG_ID = "RinPDF.Document"
WIN_APP_EXE_NAME = "RinPDF.exe"
WIN_REG_APP_KEY = "RinPDF"


def _is_windows_admin() -> bool:
    if platform.system() != "Windows":
        return False
    try:
        return bool(ctypes.windll.shell32.IsUserAnAdmin())
    except Exception:
        return False


def _get_local_install_dir() -> Path:
    base = os.environ.get("LOCALAPPDATA") or str(HOME_DIR)
    return Path(base) / "RinPDF"


def _get_launch_command_and_icon(custom_exe_path: Optional[str] = None) -> Tuple[str, str, str, bool]:
    is_frozen = bool(getattr(sys, "frozen", False))
    if custom_exe_path:
        exe_p = str(Path(custom_exe_path).resolve())
        return f'"{exe_p}" "%1"', f'"{exe_p}",0', exe_p, True
    if is_frozen:
        exe_p = str(Path(sys.executable).resolve())
        return f'"{exe_p}" "%1"', f'"{exe_p}",0', exe_p, True
    script_p = str(Path(__file__).resolve())
    py_exe = Path(sys.executable).resolve()
    pyw = py_exe.parent / "pythonw.exe"
    launcher = str(pyw if pyw.exists() else py_exe)
    ico_p = Path(script_p).parent / "rinpdf_logo.ico"
    icon_str = f'"{ico_p}",0' if ico_p.exists() else f'"{launcher}",0'
    return f'"{launcher}" "{script_p}" "%1"', icon_str, script_p, False


def _create_windows_shortcut(lnk_path: Path, target_path: str, args: str = "", icon_path: str = "", desc: str = "") -> bool:
    if platform.system() != "Windows":
        return False
    try:
        lnk_path.parent.mkdir(parents=True, exist_ok=True)
        def _ps_esc(s: str) -> str:
            return s.replace("'", "''")
        ps_cmd = (
            f"$ws = New-Object -ComObject WScript.Shell; "
            f"$s = $ws.CreateShortcut('{_ps_esc(str(lnk_path))}'); "
            f"$s.TargetPath = '{_ps_esc(target_path)}'; "
            f"$s.Arguments = '{_ps_esc(args)}'; "
            f"$s.WorkingDirectory = '{_ps_esc(str(Path(target_path).parent))}'; "
            f"$s.Description = '{_ps_esc(desc)}'; "
            + (f"$s.IconLocation = '{_ps_esc(icon_path)}'; " if icon_path else "")
            + "$s.Save()"
        )
        subprocess.run(
            ["powershell", "-NoProfile", "-WindowStyle", "Hidden", "-ExecutionPolicy", "Bypass", "-Command", ps_cmd],
            check=True, stdout=subprocess.PIPE, stderr=subprocess.PIPE, timeout=15,
            **_win_hidden_subprocess_kwargs()
        )
        return lnk_path.exists()
    except Exception:
        return False


def _notify_windows_shell_assoc_changed() -> None:
    if platform.system() != "Windows":
        return
    try:
        ctypes.windll.shell32.SHChangeNotify(0x08000000, 0x0000, None, None)
    except Exception:
        pass
    try:
        HWND_BROADCAST = 0xFFFF
        WM_SETTINGCHANGE = 0x001A
        SMTO_ABORTIFHUNG = 0x0002
        ctypes.windll.user32.SendMessageTimeoutW(
            HWND_BROADCAST, WM_SETTINGCHANGE, 0, "Software\\RegisteredApplications", SMTO_ABORTIFHUNG, 1000, None
        )
    except Exception:
        pass


def check_windows_pdf_association_status() -> Dict[str, Any]:
    cmd_now, _, cur_target, is_frozen = _get_launch_command_and_icon()
    res = {
        "is_windows": platform.system() == "Windows",
        "is_frozen": is_frozen,
        "is_admin": _is_windows_admin(),
        "current_target": cur_target,
        "install_dir": str(_get_local_install_dir()),
        "registered": False,
        "registered_hklm": False,
        "is_default": False,
        "current_default_progid": "",
        "registered_command": ""
    }
    if platform.system() != "Windows":
        return res
    try:
        import winreg
        for root_key, flag_name in ((winreg.HKEY_LOCAL_MACHINE, "registered_hklm"), (winreg.HKEY_CURRENT_USER, "registered")):
            try:
                with winreg.OpenKey(root_key, r"Software\RegisteredApplications") as k:
                    val, _ = winreg.QueryValueEx(k, WIN_REG_APP_KEY)
                    if val:
                        res[flag_name] = True
            except OSError:
                pass
        if res["registered_hklm"]:
            res["registered"] = True
        for root_key in (winreg.HKEY_CURRENT_USER, winreg.HKEY_LOCAL_MACHINE):
            try:
                with winreg.OpenKey(root_key, rf"Software\Classes\{WIN_PROG_ID}\shell\open\command") as k:
                    val, _ = winreg.QueryValueEx(k, "")
                    if val:
                        res["registered"] = True
                        res["registered_command"] = str(val)
                        break
            except OSError:
                pass
        try:
            with winreg.OpenKey(winreg.HKEY_CURRENT_USER, r"Software\Microsoft\Windows\CurrentVersion\Explorer\FileExts\.pdf\UserChoice") as k:
                prog, _ = winreg.QueryValueEx(k, "ProgId")
                res["current_default_progid"] = str(prog or "")
                res["is_default"] = (str(prog or "").lower() == WIN_PROG_ID.lower())
        except OSError:
            pass
    except Exception:
        pass
    return res


def _write_win_assoc_hive(root_hive, cmd_str: str, icon_str: str, target_path: str, is_exe: bool) -> None:
    import winreg
    exe_dir = str(Path(target_path).parent)

    def _set_reg(subkey: str, name: str, value: str):
        with winreg.CreateKey(root_hive, subkey) as k:
            winreg.SetValueEx(k, name, 0, winreg.REG_SZ, value)

    def _set_dword(subkey: str, name: str, value: int):
        with winreg.CreateKey(root_hive, subkey) as k:
            winreg.SetValueEx(k, name, 0, winreg.REG_DWORD, int(value))

    # 1. Đăng ký ProgID chính thức cho tệp PDF (kèm subkey Application cho Windows 11 Default Apps)
    _set_reg(rf"Software\Classes\{WIN_PROG_ID}", "", "Tài liệu PDF (RinPDF Pro)")
    _set_reg(rf"Software\Classes\{WIN_PROG_ID}", "FriendlyTypeName", "Tài liệu PDF (RinPDF Pro)")
    _set_reg(rf"Software\Classes\{WIN_PROG_ID}", "AppUserModelID", "TienPham.RinPDF.Pro")
    _set_reg(rf"Software\Classes\{WIN_PROG_ID}\DefaultIcon", "", icon_str)
    _set_reg(rf"Software\Classes\{WIN_PROG_ID}\Application", "ApplicationName", "RinPDF Pro")
    _set_reg(rf"Software\Classes\{WIN_PROG_ID}\Application", "ApplicationDescription", "Phần mềm đọc, chỉnh sửa, làm phẳng & chuyển đổi PDF chuyên nghiệp")
    _set_reg(rf"Software\Classes\{WIN_PROG_ID}\Application", "ApplicationIcon", icon_str)
    _set_reg(rf"Software\Classes\{WIN_PROG_ID}\shell\open", "", "Mở bằng RinPDF Pro")
    _set_reg(rf"Software\Classes\{WIN_PROG_ID}\shell\open", "Icon", icon_str)
    _set_reg(rf"Software\Classes\{WIN_PROG_ID}\shell\open\command", "", cmd_str)

    # 2. Đăng ký vào danh sách Applications\RinPDF.exe (hiển thị trong Open With)
    _set_reg(rf"Software\Classes\Applications\{WIN_APP_EXE_NAME}", "FriendlyAppName", "RinPDF Pro")
    _set_reg(rf"Software\Classes\Applications\{WIN_APP_EXE_NAME}\DefaultIcon", "", icon_str)
    _set_reg(rf"Software\Classes\Applications\{WIN_APP_EXE_NAME}\SupportedTypes", ".pdf", "")
    _set_reg(rf"Software\Classes\Applications\{WIN_APP_EXE_NAME}\shell\open", "", "Mở bằng RinPDF Pro")
    _set_reg(rf"Software\Classes\Applications\{WIN_APP_EXE_NAME}\shell\open", "Icon", icon_str)
    _set_reg(rf"Software\Classes\Applications\{WIN_APP_EXE_NAME}\shell\open\command", "", cmd_str)

    # 3. Gắn ProgID vào .pdf\OpenWithProgids
    _set_reg(r"Software\Classes\.pdf\OpenWithProgids", WIN_PROG_ID, "")

    # 4. Thêm mục trực tiếp vào Menu Chuột Phải của mọi tệp .pdf
    _set_reg(r"Software\Classes\SystemFileAssociations\.pdf\shell\RinPDF", "", "Mở bằng RinPDF Pro")
    _set_reg(r"Software\Classes\SystemFileAssociations\.pdf\shell\RinPDF", "Icon", icon_str)
    _set_reg(r"Software\Classes\SystemFileAssociations\.pdf\shell\RinPDF\command", "", cmd_str)

    # 5. Đăng ký App Paths & Installed App (Uninstall) để Windows 11 nhận diện ứng dụng chuẩn
    if is_exe:
        _set_reg(rf"Software\Microsoft\Windows\CurrentVersion\App Paths\{WIN_APP_EXE_NAME}", "", target_path)
        _set_reg(rf"Software\Microsoft\Windows\CurrentVersion\App Paths\{WIN_APP_EXE_NAME}", "Path", exe_dir)
        uninst_key = r"Software\Microsoft\Windows\CurrentVersion\Uninstall\RinPDF"
        _set_reg(uninst_key, "DisplayName", "RinPDF Pro")
        _set_reg(uninst_key, "DisplayIcon", icon_str)
        _set_reg(uninst_key, "DisplayVersion", APP_VERSION)
        _set_reg(uninst_key, "Publisher", "Tiến Phạm - BQLDA Nông nghiệp TP. Đồng Nai")
        _set_reg(uninst_key, "InstallLocation", exe_dir)
        _set_reg(uninst_key, "UninstallString", f'"{target_path}" --unregister-pdf')
        _set_dword(uninst_key, "NoModify", 1)
        _set_dword(uninst_key, "NoRepair", 1)

    # 6. Đăng ký Capabilities ĐẦY ĐỦ (ApplicationIcon + FileAssociations + MIMEAssociations) & RegisteredApplications
    _set_reg(r"Software\RinPDF\Capabilities", "ApplicationName", "RinPDF Pro")
    _set_reg(r"Software\RinPDF\Capabilities", "ApplicationDescription", "Phần mềm đọc, chỉnh sửa, tẩy vết mực, làm phẳng & chuyển đổi PDF chuyên nghiệp")
    _set_reg(r"Software\RinPDF\Capabilities", "ApplicationIcon", icon_str)
    _set_reg(r"Software\RinPDF\Capabilities\FileAssociations", ".pdf", WIN_PROG_ID)
    _set_reg(r"Software\RinPDF\Capabilities\MIMEAssociations", "application/pdf", WIN_PROG_ID)
    _set_reg(r"Software\RegisteredApplications", WIN_REG_APP_KEY, r"Software\RinPDF\Capabilities")


def register_windows_pdf_association(install_to_local: bool = False, create_shortcuts: bool = True, try_hklm: bool = True) -> Dict[str, Any]:
    '''Đăng ký RinPDF Pro vào Windows Registry (HKCU + HKLM nếu có quyền Admin) để hiện chuẩn trong Settings > Default apps.'''
    if platform.system() != "Windows":
        return {"success": False, "error": "Tính năng đăng ký mở tệp PDF mặc định chỉ áp dụng trên hệ điều hành Windows."}

    import winreg
    installed_exe: Optional[str] = None
    shortcut_msgs = []

    try:
        is_frozen = bool(getattr(sys, "frozen", False))
        if install_to_local and is_frozen:
            inst_dir = _get_local_install_dir()
            inst_dir.mkdir(parents=True, exist_ok=True)
            dst_exe = inst_dir / WIN_APP_EXE_NAME
            cur_exe = Path(sys.executable).resolve()
            if cur_exe != dst_exe.resolve():
                try:
                    shutil.copy2(str(cur_exe), str(dst_exe))
                except PermissionError:
                    if not dst_exe.exists():
                        raise
            installed_exe = str(dst_exe)
            if create_shortcuts:
                desktop_lnk = HOME_DIR / "Desktop" / "RinPDF Pro.lnk"
                if _create_windows_shortcut(desktop_lnk, installed_exe, "", f"{installed_exe},0", "RinPDF Pro - Đọc & Chỉnh sửa PDF"):
                    shortcut_msgs.append("Desktop")
                start_dir = Path(os.environ.get("APPDATA", str(HOME_DIR))) / "Microsoft" / "Windows" / "Start Menu" / "Programs"
                if _create_windows_shortcut(start_dir / "RinPDF Pro.lnk", installed_exe, "", f"{installed_exe},0", "RinPDF Pro - Đọc & Chỉnh sửa PDF"):
                    shortcut_msgs.append("Start Menu")

        cmd_str, icon_str, target_path, is_exe = _get_launch_command_and_icon(installed_exe)

        _write_win_assoc_hive(winreg.HKEY_CURRENT_USER, cmd_str, icon_str, target_path, is_exe)

        wrote_hklm = False
        if try_hklm:
            try:
                _write_win_assoc_hive(winreg.HKEY_LOCAL_MACHINE, cmd_str, icon_str, target_path, is_exe)
                wrote_hklm = True
            except (PermissionError, OSError):
                wrote_hklm = False

        _notify_windows_shell_assoc_changed()

        scope_lbl = "cấp Hệ thống (HKLM + HKCU)" if wrote_hklm else "cấp Người dùng (HKCU)"
        extra = f" — cài cố định tại {installed_exe}" + (f", tạo Shortcut {', '.join(shortcut_msgs)}" if shortcut_msgs else "") if installed_exe else ""
        return {
            "success": True,
            "target_path": target_path,
            "wrote_hklm": wrote_hklm,
            "status": check_windows_pdf_association_status(),
            "message": f"Đã đăng ký thành công RinPDF Pro ({scope_lbl}){extra}! Bạn có thể chọn ngay trong mục Default apps của Windows."
        }
    except Exception as e:
        return {"success": False, "error": f"Không thể ghi Windows Registry: {e}"}


def elevate_and_register_hklm(install_to_local: bool = True, open_settings: bool = True) -> Dict[str, Any]:
    '''Gọi hộp thoại UAC (Admin) để đăng ký thẳng vào HKLM\\Software\\RegisteredApplications (hiện chuẩn 100% trong Windows 11 Default Apps).'''
    if platform.system() != "Windows":
        return {"success": False, "error": "Chỉ áp dụng trên Windows."}
    if _is_windows_admin():
        res = register_windows_pdf_association(install_to_local=install_to_local, create_shortcuts=True, try_hklm=True)
        if res.get("success") and open_settings:
            open_windows_default_apps_settings(prefer_machine=res.get("wrote_hklm", False))
        return res
    try:
        is_frozen = bool(getattr(sys, "frozen", False))
        flags = ["--register-pdf"]
        if install_to_local and is_frozen:
            flags.append("--install")
        if open_settings:
            flags.append("--open-default-apps")
        if is_frozen:
            exe = str(Path(sys.executable).resolve())
            params = " ".join(flags)
        else:
            exe = str(Path(sys.executable).resolve())
            script_p = str(Path(__file__).resolve())
            params = f'"{script_p}" ' + " ".join(flags)
        ret = ctypes.windll.shell32.ShellExecuteW(None, "runas", exe, params, None, 1)
        if int(ret) <= 32:
            return {"success": False, "error": "Bạn đã hủy hộp thoại cấp quyền Admin (UAC)."}
        return {
            "success": True,
            "elevated": True,
            "message": "Đã gửi yêu cầu đăng ký cấp Hệ thống (Admin)! Sau khi bấm Yes trên hộp thoại UAC, trang Default Apps của Windows sẽ tự động mở để bạn chọn RinPDF Pro."
        }
    except Exception as e:
        return {"success": False, "error": f"Không thể nâng quyền Admin: {e}"}


def unregister_windows_pdf_association() -> Dict[str, Any]:
    if platform.system() != "Windows":
        return {"success": False, "error": "Chỉ áp dụng trên Windows."}
    import winreg

    def _del_tree(root, subkey):
        try:
            with winreg.OpenKey(root, subkey, 0, winreg.KEY_ALL_ACCESS) as k:
                while True:
                    try:
                        child = winreg.EnumKey(k, 0)
                        _del_tree(root, f"{subkey}\\{child}")
                    except OSError:
                        break
            winreg.DeleteKey(root, subkey)
        except OSError:
            pass

    def _del_val(root, subkey, val_name):
        try:
            with winreg.OpenKey(root, subkey, 0, winreg.KEY_SET_VALUE) as k:
                winreg.DeleteValue(k, val_name)
        except OSError:
            pass

    for hive in (winreg.HKEY_CURRENT_USER, winreg.HKEY_LOCAL_MACHINE):
        _del_tree(hive, rf"Software\Classes\{WIN_PROG_ID}")
        _del_tree(hive, rf"Software\Classes\Applications\{WIN_APP_EXE_NAME}")
        _del_tree(hive, r"Software\Classes\SystemFileAssociations\.pdf\shell\RinPDF")
        _del_tree(hive, rf"Software\Microsoft\Windows\CurrentVersion\App Paths\{WIN_APP_EXE_NAME}")
        _del_tree(hive, r"Software\Microsoft\Windows\CurrentVersion\Uninstall\RinPDF")
        _del_tree(hive, r"Software\RinPDF")
        _del_val(hive, r"Software\Classes\.pdf\OpenWithProgids", WIN_PROG_ID)
        _del_val(hive, r"Software\RegisteredApplications", WIN_REG_APP_KEY)
    _notify_windows_shell_assoc_changed()
    return {
        "success": True,
        "status": check_windows_pdf_association_status(),
        "message": "Đã gỡ sạch toàn bộ đăng ký mở tệp PDF của RinPDF khỏi Windows."
    }


def open_windows_default_apps_settings(prefer_machine: Optional[bool] = None) -> bool:
    if platform.system() != "Windows":
        return False
    if prefer_machine is None:
        st = check_windows_pdf_association_status()
        prefer_machine = bool(st.get("registered_hklm"))
    uris = (
        [
            f"ms-settings:defaultapps?registeredAppMachine={WIN_REG_APP_KEY}",
            f"ms-settings:defaultapps?registeredAppUser={WIN_REG_APP_KEY}",
            "ms-settings:defaultapps",
        ]
        if prefer_machine
        else [
            f"ms-settings:defaultapps?registeredAppUser={WIN_REG_APP_KEY}",
            f"ms-settings:defaultapps?registeredAppMachine={WIN_REG_APP_KEY}",
            "ms-settings:defaultapps",
        ]
    )
    for uri in uris:
        try:
            os.startfile(uri)
            return True
        except Exception:
            continue
    return False


def generate_inno_setup_script(out_path: Path) -> Path:
    '''Xuất tệp kịch bản Inno Setup (.iss) chuẩn Windows 11: đăng ký HKLM Capabilities + ApplicationIcon + tự nhảy vào Default Apps sau khi cài đặt.'''
    exe_source = str(Path(sys.executable).resolve()) if getattr(sys, "frozen", False) else r"dist\RinPDF.exe"
    q2 = '""'
    cmd_val = f'{q2}{{app}}\\RinPDF.exe{q2} {q2}%1{q2}'
    lines = [
        f"; =============================================================================",
        f"; Kịch bản bộ cài đặt chuẩn Windows 10/11 — {APP_NAME} {APP_VERSION}",
        f"; {COPYRIGHT_TEXT}",
        f"; Hướng dẫn: Mở tệp này bằng Inno Setup 6 (miễn phí) -> nhấn F9 (Compile)",
        f"; sẽ tạo ra bộ cài chuyên nghiệp Setup_RinPDF_Pro.exe (hiện chuẩn Default Apps)!",
        f"; =============================================================================",
        "[Setup]",
        "AppId={{8F9B3C21-7A4D-4E81-B123-RINPDF50}}",
        "AppName=RinPDF Pro",
        f"AppVersion={APP_VERSION}",
        "AppPublisher=Tiến Phạm - BQLDA Nông nghiệp TP. Đồng Nai",
        f"AppPublisherURL={FACEBOOK_URL}",
        r"DefaultDirName={autopf}\RinPDF",
        "DefaultGroupName=RinPDF Pro",
        "OutputDir=installer_output",
        "OutputBaseFilename=Setup_RinPDF_Pro",
        "SetupIconFile=rinpdf_logo.ico",
        r"UninstallDisplayIcon={app}\RinPDF.exe",
        "Compression=lzma2/max",
        "SolidCompression=yes",
        "ChangesAssociations=yes",
        "PrivilegesRequired=admin",
        "CloseApplications=force",
        "WizardStyle=modern",
        "",
        "[Languages]",
        'Name: "english"; MessagesFile: "compiler:Default.isl"',
        "",
        "[Tasks]",
        'Name: "desktopicon"; Description: "Tạo biểu tượng RinPDF Pro ngoài màn hình Desktop"; GroupDescription: "Tiện ích bổ sung:"',
        'Name: "assocpdf"; Description: "Đăng ký RinPDF Pro vào Windows Default Apps (chọn mở mặc định tệp .PDF)"; GroupDescription: "Liên kết định dạng tệp:"',
        "",
        "[Files]",
        f'Source: "{exe_source}"; DestDir: "{{app}}"; DestName: "RinPDF.exe"; Flags: ignoreversion',
        'Source: "rinpdf_logo.ico"; DestDir: "{app}"; Flags: ignoreversion skipifsourcedoesntexist',
        "",
        "[Icons]",
        'Name: "{group}\\RinPDF Pro"; Filename: "{app}\\RinPDF.exe"; IconFilename: "{app}\\RinPDF.exe"',
        'Name: "{group}\\Gỡ cài đặt RinPDF Pro"; Filename: "{uninstallexe}"',
        'Name: "{autodesktop}\\RinPDF Pro"; Filename: "{app}\\RinPDF.exe"; Tasks: desktopicon',
        "",
        "[Registry]",
        "; 1. ProgID chính thức & Application metadata (HKLM - chuẩn Windows 11 Default Apps)",
        f'Root: HKLM; Subkey: "Software\\Classes\\{WIN_PROG_ID}"; ValueType: string; ValueName: ""; ValueData: "Tài liệu PDF (RinPDF Pro)"; Flags: uninsdeletekey; Tasks: assocpdf',
        f'Root: HKLM; Subkey: "Software\\Classes\\{WIN_PROG_ID}"; ValueType: string; ValueName: "FriendlyTypeName"; ValueData: "Tài liệu PDF (RinPDF Pro)"; Tasks: assocpdf',
        f'Root: HKLM; Subkey: "Software\\Classes\\{WIN_PROG_ID}"; ValueType: string; ValueName: "AppUserModelID"; ValueData: "TienPham.RinPDF.Pro"; Tasks: assocpdf',
        f'Root: HKLM; Subkey: "Software\\Classes\\{WIN_PROG_ID}\\DefaultIcon"; ValueType: string; ValueName: ""; ValueData: "{{app}}\\RinPDF.exe,0"; Tasks: assocpdf',
        f'Root: HKLM; Subkey: "Software\\Classes\\{WIN_PROG_ID}\\Application"; ValueType: string; ValueName: "ApplicationName"; ValueData: "RinPDF Pro"; Tasks: assocpdf',
        f'Root: HKLM; Subkey: "Software\\Classes\\{WIN_PROG_ID}\\Application"; ValueType: string; ValueName: "ApplicationDescription"; ValueData: "Phần mềm đọc, chỉnh sửa & chuyển đổi PDF chuyên nghiệp"; Tasks: assocpdf',
        f'Root: HKLM; Subkey: "Software\\Classes\\{WIN_PROG_ID}\\Application"; ValueType: string; ValueName: "ApplicationIcon"; ValueData: "{{app}}\\RinPDF.exe,0"; Tasks: assocpdf',
        f'Root: HKLM; Subkey: "Software\\Classes\\{WIN_PROG_ID}\\shell\\open"; ValueType: string; ValueName: ""; ValueData: "Mở bằng RinPDF Pro"; Tasks: assocpdf',
        f'Root: HKLM; Subkey: "Software\\Classes\\{WIN_PROG_ID}\\shell\\open"; ValueType: string; ValueName: "Icon"; ValueData: "{{app}}\\RinPDF.exe,0"; Tasks: assocpdf',
        f'Root: HKLM; Subkey: "Software\\Classes\\{WIN_PROG_ID}\\shell\\open\\command"; ValueType: string; ValueName: ""; ValueData: "{cmd_val}"; Tasks: assocpdf',
        "",
        "; 2. Open With & Menu chuột phải",
        f'Root: HKLM; Subkey: "Software\\Classes\\.pdf\\OpenWithProgids"; ValueType: string; ValueName: "{WIN_PROG_ID}"; ValueData: ""; Flags: uninsdeletevalue; Tasks: assocpdf',
        'Root: HKLM; Subkey: "Software\\Classes\\Applications\\RinPDF.exe"; ValueType: string; ValueName: "FriendlyAppName"; ValueData: "RinPDF Pro"; Flags: uninsdeletekey; Tasks: assocpdf',
        'Root: HKLM; Subkey: "Software\\Classes\\Applications\\RinPDF.exe\\DefaultIcon"; ValueType: string; ValueName: ""; ValueData: "{app}\\RinPDF.exe,0"; Tasks: assocpdf',
        'Root: HKLM; Subkey: "Software\\Classes\\Applications\\RinPDF.exe\\SupportedTypes"; ValueType: string; ValueName: ".pdf"; ValueData: ""; Tasks: assocpdf',
        f'Root: HKLM; Subkey: "Software\\Classes\\Applications\\RinPDF.exe\\shell\\open\\command"; ValueType: string; ValueName: ""; ValueData: "{cmd_val}"; Tasks: assocpdf',
        'Root: HKLM; Subkey: "Software\\Classes\\SystemFileAssociations\\.pdf\\shell\\RinPDF"; ValueType: string; ValueName: ""; ValueData: "Mở bằng RinPDF Pro"; Flags: uninsdeletekey; Tasks: assocpdf',
        'Root: HKLM; Subkey: "Software\\Classes\\SystemFileAssociations\\.pdf\\shell\\RinPDF"; ValueType: string; ValueName: "Icon"; ValueData: "{app}\\RinPDF.exe,0"; Tasks: assocpdf',
        f'Root: HKLM; Subkey: "Software\\Classes\\SystemFileAssociations\\.pdf\\shell\\RinPDF\\command"; ValueType: string; ValueName: ""; ValueData: "{cmd_val}"; Tasks: assocpdf',
        "",
        "; 3. App Paths",
        'Root: HKLM; Subkey: "Software\\Microsoft\\Windows\\CurrentVersion\\App Paths\\RinPDF.exe"; ValueType: string; ValueName: ""; ValueData: "{app}\\RinPDF.exe"; Flags: uninsdeletekey; Tasks: assocpdf',
        'Root: HKLM; Subkey: "Software\\Microsoft\\Windows\\CurrentVersion\\App Paths\\RinPDF.exe"; ValueType: string; ValueName: "Path"; ValueData: "{app}"; Tasks: assocpdf',
        "",
        "; 4. Capabilities & RegisteredApplications (HIỆN CHÍNH THỨC TRONG WINDOWS 11 DEFAULT APPS!)",
        'Root: HKLM; Subkey: "Software\\RinPDF\\Capabilities"; ValueType: string; ValueName: "ApplicationName"; ValueData: "RinPDF Pro"; Flags: uninsdeletekey; Tasks: assocpdf',
        'Root: HKLM; Subkey: "Software\\RinPDF\\Capabilities"; ValueType: string; ValueName: "ApplicationDescription"; ValueData: "Phần mềm đọc, chỉnh sửa, làm phẳng & chuyển đổi PDF chuyên nghiệp"; Tasks: assocpdf',
        'Root: HKLM; Subkey: "Software\\RinPDF\\Capabilities"; ValueType: string; ValueName: "ApplicationIcon"; ValueData: "{app}\\RinPDF.exe,0"; Tasks: assocpdf',
        f'Root: HKLM; Subkey: "Software\\RinPDF\\Capabilities\\FileAssociations"; ValueType: string; ValueName: ".pdf"; ValueData: "{WIN_PROG_ID}"; Tasks: assocpdf',
        f'Root: HKLM; Subkey: "Software\\RinPDF\\Capabilities\\MIMEAssociations"; ValueType: string; ValueName: "application/pdf"; ValueData: "{WIN_PROG_ID}"; Tasks: assocpdf',
        f'Root: HKLM; Subkey: "Software\\RegisteredApplications"; ValueType: string; ValueName: "{WIN_REG_APP_KEY}"; ValueData: "Software\\RinPDF\\Capabilities"; Flags: uninsdeletevalue; Tasks: assocpdf',
        "",
        "[Run]",
        'Filename: "{app}\\RinPDF.exe"; Parameters: "--open-default-apps"; Description: "Mở ngay trang Windows Default Apps để chọn RinPDF Pro làm mặc định"; Flags: nowait postinstall skipifsilent',
        'Filename: "{app}\\RinPDF.exe"; Description: "Khởi chạy RinPDF Pro ngay sau khi cài đặt"; Flags: nowait postinstall skipifsilent',
        "",
    ]
    out_path.write_text("\n".join(lines), encoding="utf-8-sig")
    return out_path



# ==============================================================================
# KÝ SỐ CHUẨN VGCA / USB TOKEN (WINDOWS CRYPTOAPI PKCS#7) + BỘ CÀI DRIVER ONE-CLICK
# ==============================================================================
KYSO_INSTALLER_BAT = r"""@echo off
chcp 65001 >nul
title Bo Cai Tu Dong Driver USB Token VGCA ^& VNPT-CA (RinPDF Pro v5.2.0)

:: 1. TU DONG NANG QUYEN ADMINISTRATOR
net session >nul 2>&1
if %errorlevel% neq 0 (
    echo Dang yeu cau quyen Administrator...
    powershell -NoProfile -ExecutionPolicy Bypass -Command "Start-Process -FilePath '%~f0' -Verb RunAs"
    exit /b
)

cd /d "%~dp0"
set "DL_DIR=%~dp0BoCai_KySo"
set "EXT_DIR=%DL_DIR%\DaGiaiNen"
if not exist "%DL_DIR%" mkdir "%DL_DIR%"

set "ARCH=x64"
if "%PROCESSOR_ARCHITECTURE%"=="x86" if not defined PROCESSOR_ARCHITEW6432 set "ARCH=x86"

cls
echo ============================================================================
echo   BO CAI TU DONG DRIVER USB TOKEN, VGCA SIGN SERVICE ^& VNPT-CA PLUGIN
echo   Tich hop san trong RinPDF Pro v5.2.0 - He dieu hanh Windows %ARCH%
echo ============================================================================
echo.

echo [BUOC 1/4] Quet phan cung USB Token ^& Tu dong tai bo cai chinh hang...
powershell -NoProfile -ExecutionPolicy Bypass -Command ^
  "$ErrorActionPreference='SilentlyContinue';" ^
  "[Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12;" ^
  "$dlDir = '%DL_DIR%';" ^
  "$arch = '%ARCH%';" ^
  "Write-Host '  -> Kiem tra thiet bi USB Token / SmartCard dang cam...' -ForegroundColor Cyan;" ^
  "$devs = Get-PnpDevice | Where-Object { $_.Class -match 'SmartCard' -or $_.FriendlyName -match 'Token|eToken|Bit4|SafeNet|VNPT|Viettel|Bkav|VGCA|Smart Card' };" ^
  "if ($devs) { foreach ($d in $devs) { Write-Host ('     [Phat hien] ' + $d.FriendlyName + ' (' + $d.Status + ')') -ForegroundColor Green } }" ^
  "else { Write-Host '     (Chua thay USB Token cam vao - van tiep tuc tai & cai du bo Driver VGCA + VNPT-CA)' -ForegroundColor Yellow };" ^
  "$headers = @{ 'User-Agent' = 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) RinPDF/5.2.0' };" ^
  "function Try-ScrapeAndDownload($pageUrl, $pattern, $outPrefix) {" ^
  "  try {" ^
  "    $r = Invoke-WebRequest -Uri $pageUrl -Headers $headers -UseBasicParsing -TimeoutSec 22;" ^
  "    $links = @();" ^
  "    foreach ($m in [regex]::Matches($r.Content, 'href\s*=\s*[\""'']([^""''#]+?\.(?:zip|exe|msi))(?:\?[^""'']*)?[\""'']', 'IgnoreCase')) {" ^
  "      $u = $m.Groups[1].Value;" ^
  "      if ($u -match $pattern) {" ^
  "        if ($u -notmatch '^https?://') { $base = ([uri]$pageUrl); $u = (New-Object System.Uri($base, $u)).AbsoluteUri }" ^
  "        if ($links -notcontains $u) { $links += $u }" ^
  "      }" ^
  "    }" ^
  "    $picked = $links | Where-Object { if ($arch -eq 'x64') { $_ -notmatch 'x86|32bit|win32' } else { $_ -notmatch 'x64|64bit|win64' } } | Select-Object -First 3;" ^
  "    if (-not $picked) { $picked = $links | Select-Object -First 2 };" ^
  "    $cnt = 0;" ^
  "    foreach ($u in $picked) {" ^
  "      $fn = [System.IO.Path]::GetFileName(([uri]$u).AbsolutePath);" ^
  "      if (-not $fn) { $fn = ($outPrefix + '_' + $cnt + '.zip') };" ^
  "      $dst = Join-Path $dlDir $fn;" ^
  "      if (Test-Path $dst) { Write-Host ('  [Da co san] ' + $fn) -ForegroundColor Gray; $cnt++; continue }" ^
  "      Write-Host ('  [Dang tai tu dong] ' + $fn + ' ...') -ForegroundColor Cyan;" ^
  "      Invoke-WebRequest -Uri $u -Headers $headers -OutFile $dst -UseBasicParsing -TimeoutSec 120;" ^
  "      if ((Test-Path $dst) -and ((Get-Item $dst).Length -gt 50000)) { Write-Host ('  [OK] Tai xong: ' + $fn) -ForegroundColor Green; $cnt++ } else { Remove-Item $dst -Force }" ^
  "    }" ^
  "    return $cnt;" ^
  "  } catch { return 0 }" ^
  "};" ^
  "$c1 = Try-ScrapeAndDownload 'https://ca.gov.vn/web/guest/tai-phan-mem' 'vgca|sign|bit4|safenet|etoken|pki|token|driver' 'VGCA';" ^
  "if ($c1 -eq 0) { $c1 = Try-ScrapeAndDownload 'https://ca.gov.vn' 'vgca|sign|bit4|safenet|etoken|pki|token' 'VGCA' };" ^
  "$c2 = Try-ScrapeAndDownload 'https://vnpt-ca.vn/download-page' 'vnpt|token|plugin|pki|driver|ca' 'VNPT_CA';" ^
  "$c3 = Try-ScrapeAndDownload 'https://dnis.dongnai.gov.vn' 'plugin|sign|vgca|kyso|setup' 'DNIS';" ^
  "Write-Host ('  -> Tong ket tu dong tai: VGCA=' + $c1 + ' goi, VNPT-CA=' + $c2 + ' goi, DNIS=' + $c3 + ' goi.') -ForegroundColor White;"

set "HAS_FILES=0"
for %%F in ("%DL_DIR%\*.zip" "%DL_DIR%\*.msi" "%DL_DIR%\*.exe") do set "HAS_FILES=1"

if "%HAS_FILES%"=="0" (
    echo.
    echo [THONG BAO] Cong ca.gov.vn / vnpt-ca.vn hien dang yeu cau tai truc tiep qua trinh duyet.
    echo He thong se mo san 3 trang chinh chu va thu muc BoCai_KySo:
    echo   1. https://ca.gov.vn/web/guest/tai-phan-mem  ^(Tai Driver Bit4ID/SafeNet + VGCA Sign Service^)
    echo   2. https://vnpt-ca.vn/download-page          ^(Tai Driver Token + VNPT-CA Plugin^)
    echo   3. https://dnis.dongnai.gov.vn               ^(Tai Plug-in ky so DNIS Dong Nai^)
    echo.
    echo Luu cac tep vua tai vao thu muc BoCai_KySo, sau do nhan phim bat ky de TU DONG CAI DAT!
    start "" "https://ca.gov.vn/web/guest/tai-phan-mem"
    start "" "https://vnpt-ca.vn/download-page"
    start "" "https://dnis.dongnai.gov.vn"
    start "" explorer "%DL_DIR%"
    echo.
    pause
)

echo.
echo [BUOC 2/4] Giai nen tat ca cac goi .zip trong BoCai_KySo...
for %%Z in ("%DL_DIR%\*.zip") do (
    echo   [Giai nen] %%~nxZ ...
    if not exist "%EXT_DIR%\%%~nZ" mkdir "%EXT_DIR%\%%~nZ"
    powershell -NoProfile -ExecutionPolicy Bypass -Command "Expand-Archive -LiteralPath '%%~fZ' -DestinationPath '%EXT_DIR%\%%~nZ' -Force"
)

echo.
echo [BUOC 3/4] Tu dong cai dat Driver USB Token truoc, sau do cai VGCA / VNPT Plugin...
for /r "%DL_DIR%" %%F in (*.msi) do call :INSTALL_MSI "%%~fF"
for /r "%DL_DIR%" %%F in (*.exe) do call :INSTALL_EXE "%%~fF"

echo.
echo [BUOC 4/4] Cau hinh he thong Windows ^& kich hoat tu dong doc Chung thu so USB Token...
echo   - Bat dich vu Smart Card ^(SCardSvr^), Device Enum ^(ScDeviceEnum^) ^& Tu dong nap chung thu ^(CertPropSvc^)...
sc config SCardSvr start= auto >nul 2>&1
net start SCardSvr >nul 2>&1
sc config ScDeviceEnum start= auto >nul 2>&1
net start ScDeviceEnum >nul 2>&1
sc config CertPropSvc start= auto >nul 2>&1
net start CertPropSvc >nul 2>&1

echo   - Bat chuan bao mat TLS 1.2 cho .NET Framework ^(64-bit va 32-bit^)...
reg add "HKLM\SOFTWARE\Microsoft\.NETFramework\v4.0.30319" /v "SchUseStrongCrypto" /t REG_DWORD /d 1 /f >nul 2>&1
reg add "HKLM\SOFTWARE\Wow6432Node\Microsoft\.NETFramework\v4.0.30319" /v "SchUseStrongCrypto" /t REG_DWORD /d 1 /f >nul 2>&1

echo   - Them dongnai.gov.vn, ca.gov.vn va vnpt-ca.vn vao Trusted Sites...
reg add "HKCU\Software\Microsoft\Windows\CurrentVersion\Internet Settings\ZoneMap\Domains\dongnai.gov.vn" /v "https" /t REG_DWORD /d 2 /f >nul 2>&1
reg add "HKCU\Software\Microsoft\Windows\CurrentVersion\Internet Settings\ZoneMap\Domains\ca.gov.vn" /v "https" /t REG_DWORD /d 2 /f >nul 2>&1
reg add "HKCU\Software\Microsoft\Windows\CurrentVersion\Internet Settings\ZoneMap\Domains\vnpt-ca.vn" /v "https" /t REG_DWORD /d 2 /f >nul 2>&1

echo   - Go chan ket noi Localhost cho dnis.dongnai.gov.vn tren Chrome va Edge...
reg add "HKLM\SOFTWARE\Policies\Google\Chrome\InsecurePrivateNetworkRequestsAllowedForUrls" /v "1" /t REG_SZ /d "https://dnis.dongnai.gov.vn" /f >nul 2>&1
reg add "HKLM\SOFTWARE\Policies\Google\Chrome\LocalNetworkAccessAllowedForUrls" /v "1" /t REG_SZ /d "https://dnis.dongnai.gov.vn" /f >nul 2>&1
reg add "HKLM\SOFTWARE\Policies\Microsoft\Edge\InsecurePrivateNetworkRequestsAllowedForUrls" /v "1" /t REG_SZ /d "https://dnis.dongnai.gov.vn" /f >nul 2>&1
reg add "HKLM\SOFTWARE\Policies\Microsoft\Edge\LocalNetworkAccessAllowedForUrls" /v "1" /t REG_SZ /d "https://dnis.dongnai.gov.vn" /f >nul 2>&1

echo   - Khoi dong VGCA Sign Service ^(neu da cai^)...
if exist "C:\Program Files (x86)\VGCA Sign Service\VGCASignService.exe" start "" "C:\Program Files (x86)\VGCA Sign Service\VGCASignService.exe"
if exist "C:\Program Files\VGCA Sign Service\VGCASignService.exe" start "" "C:\Program Files\VGCA Sign Service\VGCASignService.exe"

echo.
echo ============================================================================
echo   HOAN TAT! Hay cam USB Token vao may va quay lai RinPDF Pro v5.2.0,
echo   phan mem se tu dong nhan dien dung Chung thu so de ky so ngay!
echo ============================================================================
echo.
pause
exit /b 0

:INSTALL_MSI
set "FPATH=%~1"
set "FNAME=%~nx1"
if "%ARCH%"=="x64" (
    echo "%FPATH%" | findstr /i "Bit4ID SafeNet eToken VNPT" >nul && (
        echo "%FPATH%" | findstr /i "x86 32bit win32" >nul && exit /b 0
    )
)
echo   [Dang cai MSI] %FNAME% ...
msiexec /i "%FPATH%" /passive /norestart
exit /b 0

:INSTALL_EXE
set "FPATH=%~1"
set "FNAME=%~nx1"
echo "%FNAME%" | findstr /i "unins" >nul && exit /b 0
if "%ARCH%"=="x64" (
    echo "%FPATH%" | findstr /i "Bit4ID SafeNet eToken VNPT" >nul && (
        echo "%FPATH%" | findstr /i "x86 32bit win32" >nul && exit /b 0
    )
)
echo   [Dang cai EXE] %FNAME% ...
start /wait "" "%FPATH%"
exit /b 0
"""


def _win_native_query_service_running(service_name: str) -> Optional[bool]:
    """Kiểm tra trực tiếp trạng thái dịch vụ Windows qua advapi32.dll (<1ms, KHÔNG mở PowerShell/CMD)."""
    if platform.system() != "Windows":
        return None
    try:
        from ctypes import wintypes

        class SERVICE_STATUS(ctypes.Structure):
            _fields_ = [
                ("dwServiceType", wintypes.DWORD),
                ("dwCurrentState", wintypes.DWORD),
                ("dwControlsAccepted", wintypes.DWORD),
                ("dwWin32ExitCode", wintypes.DWORD),
                ("dwServiceSpecificExitCode", wintypes.DWORD),
                ("dwCheckPoint", wintypes.DWORD),
                ("dwWaitHint", wintypes.DWORD),
            ]

        advapi = ctypes.WinDLL("advapi32", use_last_error=True)
        advapi.OpenSCManagerW.argtypes = [wintypes.LPCWSTR, wintypes.LPCWSTR, wintypes.DWORD]
        advapi.OpenSCManagerW.restype = ctypes.c_void_p
        advapi.OpenServiceW.argtypes = [ctypes.c_void_p, wintypes.LPCWSTR, wintypes.DWORD]
        advapi.OpenServiceW.restype = ctypes.c_void_p
        advapi.QueryServiceStatus.argtypes = [ctypes.c_void_p, ctypes.POINTER(SERVICE_STATUS)]
        advapi.QueryServiceStatus.restype = wintypes.BOOL
        advapi.CloseServiceHandle.argtypes = [ctypes.c_void_p]
        advapi.CloseServiceHandle.restype = wintypes.BOOL

        h_scm = advapi.OpenSCManagerW(None, None, 0x0001)  # SC_MANAGER_CONNECT
        if not h_scm:
            return None
        try:
            h_svc = advapi.OpenServiceW(h_scm, service_name, 0x0004)  # SERVICE_QUERY_STATUS
            if not h_svc:
                return False
            try:
                st = SERVICE_STATUS()
                if advapi.QueryServiceStatus(h_svc, ctypes.byref(st)):
                    return st.dwCurrentState == 4  # SERVICE_RUNNING
                return False
            finally:
                advapi.CloseServiceHandle(h_svc)
        finally:
            advapi.CloseServiceHandle(h_scm)
    except Exception:
        return None


def _identify_usb_token_brand(reader_name: str = "", atr_hex: str = "", provider: str = "", issuer: str = "") -> str:
    """Phân loại chính xác loại USB Token phần cứng dựa trên tên đầu đọc, mã ATR, trình điều khiển CSP/KSP & nhà cung cấp CA."""
    blob = f"{reader_name} {provider} {issuer}".lower()
    if any(k in blob for k in ("vgca", "ban co yeu", "chinh phu", "government ca")):
        if "bit4" in blob:
            return "USB Token VGCA (Ban Cơ yếu Chính phủ — Bit4ID)"
        if "safenet" in blob or "etoken" in blob or "aladdin" in blob:
            return "USB Token VGCA (Ban Cơ yếu Chính phủ — SafeNet eToken)"
        return "USB Token VGCA (Ban Cơ yếu Chính phủ)"
    if "viettel" in blob:
        return "USB Token Viettel-CA (ePass2003 / SafeNet)"
    if "vnpt" in blob:
        return "USB Token VNPT-CA (PKI Token)"
    if "bkav" in blob:
        return "USB Token BkavCA (eToken)"
    if "fpt" in blob:
        return "USB Token FPT-CA (PKI Token)"
    if "misa" in blob or "esign" in blob:
        return "USB Token MISA eSign"
    if "ca2" in blob or "nacencomm" in blob:
        return "USB Token CA2 (Nacencomm)"
    if "newca" in blob:
        return "USB Token NewCA"
    if "easyca" in blob or "softdreams" in blob:
        return "USB Token EasyCA"
    if "fastca" in blob:
        return "USB Token FastCA"
    if "smartsign" in blob or "vina" in blob:
        return "USB Token Vina-CA (SmartSign)"
    if "bit4" in blob:
        return "USB Token Bit4ID PKI"
    if "safenet" in blob or "etoken" in blob or "aladdin" in blob or "thales" in blob:
        return "USB Token SafeNet / Thales eToken"
    if "feitian" in blob or "epass" in blob or "entersafe" in blob:
        return "USB Token Feitian ePass2003"
    if "gemalto" in blob:
        return "USB Token Gemalto PKI"
    if reader_name:
        return f"USB Token Phần cứng ({reader_name})"
    return "USB Token Chữ ký số (Thiết bị phần cứng)"


def _win_native_probe_smartcard_hardware() -> Optional[List[Dict[str, Any]]]:
    """Kiểm tra trực tiếp từng đầu đọc Smart Card trên Windows qua winscard.dll (<1ms, 0 PowerShell):
    Xác định CHÍNH XÁC đầu đọc nào ĐANG CẮM THẺ USB TOKEN THỰC TẾ (SCARD_STATE_PRESENT = 0x0020) và đọc mã ATR vật lý.
    """
    if platform.system() != "Windows":
        return None
    try:
        from ctypes import wintypes

        class SCARD_READERSTATEW(ctypes.Structure):
            _fields_ = [
                ("szReader", wintypes.LPCWSTR),
                ("pvUserData", ctypes.c_void_p),
                ("dwCurrentState", wintypes.DWORD),
                ("dwEventState", wintypes.DWORD),
                ("cbAtr", wintypes.DWORD),
                ("rgbAtr", ctypes.c_ubyte * 36),
            ]

        winscard = ctypes.WinDLL("winscard")
        winscard.SCardEstablishContext.argtypes = [wintypes.DWORD, ctypes.c_void_p, ctypes.c_void_p, ctypes.POINTER(ctypes.c_void_p)]
        winscard.SCardEstablishContext.restype = wintypes.LONG
        winscard.SCardListReadersW.argtypes = [ctypes.c_void_p, wintypes.LPCWSTR, ctypes.c_void_p, ctypes.POINTER(wintypes.DWORD)]
        winscard.SCardListReadersW.restype = wintypes.LONG
        winscard.SCardGetStatusChangeW.argtypes = [ctypes.c_void_p, wintypes.DWORD, ctypes.POINTER(SCARD_READERSTATEW), wintypes.DWORD]
        winscard.SCardGetStatusChangeW.restype = wintypes.LONG
        winscard.SCardReleaseContext.argtypes = [ctypes.c_void_p]
        winscard.SCardReleaseContext.restype = wintypes.LONG

        h_ctx = ctypes.c_void_p(0)
        rc = winscard.SCardEstablishContext(0, None, None, ctypes.byref(h_ctx))  # SCARD_SCOPE_USER
        if rc != 0 or not h_ctx.value:
            return []
        try:
            cch = wintypes.DWORD(0)
            rc = winscard.SCardListReadersW(h_ctx, None, None, ctypes.byref(cch))
            if rc != 0 or cch.value <= 1:
                return []
            buf = ctypes.create_unicode_buffer(cch.value)
            rc = winscard.SCardListReadersW(h_ctx, None, buf, ctypes.byref(cch))
            if rc != 0:
                return []
            names = [r.strip() for r in buf[:cch.value].split("\x00") if r.strip()]
            if not names:
                return []

            arr = (SCARD_READERSTATEW * len(names))()
            for idx, nm in enumerate(names):
                arr[idx].szReader = nm
                arr[idx].dwCurrentState = 0  # SCARD_STATE_UNAWARE
            winscard.SCardGetStatusChangeW(h_ctx, 0, arr, len(names))

            result: List[Dict[str, Any]] = []
            for idx, nm in enumerate(names):
                ev = int(arr[idx].dwEventState)
                present = bool(ev & 0x0020) and not bool(ev & 0x0010)  # SCARD_STATE_PRESENT & not EMPTY
                atr_len = min(36, int(arr[idx].cbAtr))
                atr_hex = bytes(arr[idx].rgbAtr[:atr_len]).hex().upper() if (present and atr_len > 0) else ""
                result.append({
                    "reader": nm,
                    "present": present,
                    "atr": atr_hex,
                    "token_type": _identify_usb_token_brand(reader_name=nm, atr_hex=atr_hex),
                })
            return result
        finally:
            winscard.SCardReleaseContext(h_ctx)
    except Exception:
        return None


def _win_native_list_smartcard_readers() -> Optional[List[str]]:
    probed = _win_native_probe_smartcard_hardware()
    if probed is None:
        return None
    return [p["reader"] for p in probed if p.get("present")]


def _win_native_list_my_cert_thumbprints() -> Optional[List[str]]:
    """Lấy nhanh danh sách mã dấu vân tay SHA1 của các chứng thư số trong Cert:\\CurrentUser\\My qua crypt32.dll (<1ms, 0 tiến trình con)."""
    if platform.system() != "Windows":
        return None
    try:
        from ctypes import wintypes
        crypt32 = ctypes.WinDLL("crypt32")
        crypt32.CertOpenSystemStoreW.argtypes = [ctypes.c_void_p, wintypes.LPCWSTR]
        crypt32.CertOpenSystemStoreW.restype = ctypes.c_void_p
        crypt32.CertEnumCertificatesInStore.argtypes = [ctypes.c_void_p, ctypes.c_void_p]
        crypt32.CertEnumCertificatesInStore.restype = ctypes.c_void_p
        crypt32.CertGetCertificateContextProperty.argtypes = [ctypes.c_void_p, wintypes.DWORD, ctypes.c_void_p, ctypes.POINTER(wintypes.DWORD)]
        crypt32.CertGetCertificateContextProperty.restype = wintypes.BOOL
        crypt32.CertCloseStore.argtypes = [ctypes.c_void_p, wintypes.DWORD]
        crypt32.CertCloseStore.restype = wintypes.BOOL

        h_store = crypt32.CertOpenSystemStoreW(None, "MY")
        if not h_store:
            return None
        thumbs: List[str] = []
        try:
            p_ctx = ctypes.c_void_p(0)
            while True:
                p_next = crypt32.CertEnumCertificatesInStore(h_store, p_ctx)
                if not p_next:
                    break
                p_ctx = ctypes.c_void_p(p_next)
                cb = wintypes.DWORD(20)
                buf = (ctypes.c_ubyte * 20)()
                if crypt32.CertGetCertificateContextProperty(p_ctx, 3, buf, ctypes.byref(cb)):  # CERT_HASH_PROP_ID = 3
                    thumbs.append(bytes(buf[:cb.value]).hex().upper())
        finally:
            crypt32.CertCloseStore(h_store, 0)
        thumbs.sort()
        return thumbs
    except Exception:
        return None


def _detect_token_drivers_and_vgca(quick_poll: bool = False, force_refresh: bool = False) -> Dict[str, Any]:
    """Kiểm tra Realtime phần cứng USB Token (SCardGetStatusChangeW + ATR), dịch vụ Smart Card & Chứng thư số:
    - NGHIÊM NGẶT PHẦN CỨNG: Khi CHƯA cắm USB Token thực tế (không có đầu đọc nào báo SCARD_STATE_PRESENT),
      trả về token_inserted = False và certs = [] (KHÔNG tự hiển thị chứng thư cũ/phần mềm đã cached trên Windows!).
    - Khi VỪA CẮM USB Token vào cổng USB -> tự động nhận diện loại USB Token, đầu đọc, mã ATR & đầy đủ thông tin chứng thư số.
    """
    res: Dict[str, Any] = {
        "is_windows": platform.system() == "Windows",
        "scard_running": False,
        "certprop_running": False,
        "vgca_installed": False,
        "vgca_running": False,
        "vgca_exe": "",
        "drivers_found": [],
        "readers": [],
        "hardware_tokens": [],
        "token_inserted": False,
        "tls12_ok": False,
        "trusted_dnis_ok": False,
        "certs": [],
        "store_certs_count": 0,
    }
    if platform.system() != "Windows":
        return res

    # Bước 1: Quét phần cứng Win32 Native API (<1ms, 0 cửa sổ PowerShell!)
    sc_native = _win_native_query_service_running("SCardSvr")
    cp_native = _win_native_query_service_running("CertPropSvc")
    hw_probe = _win_native_probe_smartcard_hardware()
    thumbs_native = _win_native_list_my_cert_thumbprints()

    present_tokens = [h for h in (hw_probe or []) if h.get("present")]
    token_inserted = len(present_tokens) > 0
    present_readers = [h["reader"] for h in present_tokens]

    native_sig = None
    if hw_probe is not None and thumbs_native is not None:
        native_sig = (
            bool(sc_native),
            bool(cp_native),
            tuple((h["reader"], bool(h["present"]), h.get("atr", "")) for h in hw_probe),
            tuple(thumbs_native),
        )

    if not force_refresh and native_sig is not None:
        with TOKEN_STATUS_LOCK:
            if TOKEN_STATUS_CACHE["sig"] == native_sig and TOKEN_STATUS_CACHE["data"] is not None:
                cached = dict(TOKEN_STATUS_CACHE["data"])
                cached["scard_running"] = bool(sc_native)
                cached["certprop_running"] = bool(cp_native)
                cached["hardware_tokens"] = present_tokens
                cached["readers"] = present_readers
                cached["token_inserted"] = token_inserted
                return cached

    if sc_native is not None:
        res["scard_running"] = bool(sc_native)
    if cp_native is not None:
        res["certprop_running"] = bool(cp_native)
    res["hardware_tokens"] = present_tokens
    res["readers"] = present_readers
    res["token_inserted"] = token_inserted

    prog_dirs = [os.environ.get("ProgramFiles", r"C:\Program Files"), os.environ.get("ProgramFiles(x86)", r"C:\Program Files (x86)")]
    vgca_candidates = [
        r"VGCA Sign Service\VGCASignService.exe",
        r"VGCA\SignService\VGCASignService.exe",
        r"Ban Co Yeu Chinh Phu\VGCA Sign Service\VGCASignService.exe",
        r"VGCA\VGCASign.exe",
    ]
    for pd in prog_dirs:
        if not pd or not os.path.exists(pd):
            continue
        for vc in vgca_candidates:
            fp = os.path.join(pd, vc)
            if os.path.exists(fp):
                res["vgca_installed"] = True
                res["vgca_exe"] = fp
                break

    win_dir = os.environ.get("WINDIR", r"C:\Windows")
    dll_dirs = [os.path.join(win_dir, "System32"), os.path.join(win_dir, "SysWOW64")]
    driver_probes = [
        ("VGCA / Bit4ID Token", ["bit4xpki.dll", "bit4ipki.dll", "bit4opki.dll"]),
        ("SafeNet / eToken (VGCA)", ["eTPKCS11.dll", "eToken.dll"]),
        ("VNPT-CA Token / Plugin", ["vnpt-ca_v34.dll", "vnptca_p11_v6.dll", "vnpt-ca_cl_v1.dll", "vnptca_csp11_v6.dll", "vnpt-ca_csp11.dll"]),
        ("Viettel-CA Token", ["viettel-ca_v6.dll", "viettel-ca_v5.dll", "viettel-ca_v4.dll"]),
        ("BkavCA Token", ["bkavcaet.dll", "bkavca_csp.dll"]),
        ("FPT-CA Token", ["fptca_v3.dll", "fptca_csp11.dll"]),
    ]
    for label, dlls in driver_probes:
        if any(os.path.exists(os.path.join(dd, d)) for dd in dll_dirs for d in dlls):
            res["drivers_found"].append(label)

    for pd in prog_dirs:
        if not pd or not os.path.exists(pd):
            continue
        if any(os.path.exists(os.path.join(pd, sub)) for sub in ("VNPT-CA", "VNPT CA", "VNPT-CA Plugin", "VNPT")) and "VNPT-CA Token / Plugin" not in res["drivers_found"]:
            res["drivers_found"].append("VNPT-CA Token / Plugin")

    for port in (8987, 19001):
        try:
            with socket.create_connection(("127.0.0.1", port), timeout=0.18):
                res["vgca_running"] = True
                res["vgca_installed"] = True
                break
        except OSError:
            pass

    try:
        import winreg
        try:
            with winreg.OpenKey(winreg.HKEY_LOCAL_MACHINE, r"SOFTWARE\Microsoft\.NETFramework\v4.0.30319") as k:
                v, _ = winreg.QueryValueEx(k, "SchUseStrongCrypto")
                res["tls12_ok"] = (int(v) == 1)
        except OSError:
            pass
        try:
            with winreg.OpenKey(winreg.HKEY_CURRENT_USER, r"Software\Microsoft\Windows\CurrentVersion\Internet Settings\ZoneMap\Domains\dongnai.gov.vn") as k:
                v, _ = winreg.QueryValueEx(k, "https")
                res["trusted_dnis_ok"] = (int(v) == 2)
        except OSError:
            pass
    except Exception:
        pass

    # QUAN TRỌNG: Chỉ đọc chi tiết Chứng thư số USB Token khi THỰC SỰ ĐANG CẮM USB TOKEN phần cứng!
    if token_inserted and ((thumbs_native is None) or (len(thumbs_native) > 0)):
        ps_script = r"""
$ErrorActionPreference = 'SilentlyContinue'
[Console]::OutputEncoding = [System.Text.Encoding]::UTF8
$certs = @()
Get-ChildItem Cert:\CurrentUser\My | Where-Object { $_.HasPrivateKey } | ForEach-Object {
    $cn = $_.GetNameInfo([System.Security.Cryptography.X509Certificates.X509NameType]::SimpleName, $false)
    $iss = $_.GetNameInfo([System.Security.Cryptography.X509Certificates.X509NameType]::SimpleName, $true)
    $subj = $_.Subject
    $org = if ($subj -match '(?:^|,\s*)O=([^,]+)') { $matches[1].Trim('"') } else { '' }
    $ou = if ($subj -match '(?:^|,\s*)OU=([^,]+)') { $matches[1].Trim('"') } else { '' }
    $loc = if ($subj -match '(?:^|,\s*)(?:S|ST|L)=([^,]+)') { $matches[1].Trim('"') } else { '' }
    $pidVal = ''
    $legalVal = ''
    if ($subj -match '(?:UID|SERIALNUMBER|OID\.0\.9\.2342\.19200300\.100\.1\.1)=([^,]+)') {
        $rawId = $matches[1].Trim('"')
        if ($rawId -match '(?:MST|MNS|TAX|GPKD|QĐ)[:\s_-]*([0-9A-Za-z-]+)') { $legalVal = $rawId }
        else { $pidVal = $rawId }
    }
    if (-not $legalVal -and $subj -match '(?:MST|MNS|TAX)[:\s_-]*([0-9A-Za-z-]+)') { $legalVal = $matches[0].Trim() }
    if (-not $pidVal -and $subj -match '(?:CCCD|CMND|HC|PID)[:\s_-]*([0-9A-Za-z-]+)') { $pidVal = $matches[0].Trim() }
    $prov = ''
    $isRemovable = $false
    $isHwKey = $false
    try {
        $info = $_.PrivateKey.CspKeyContainerInfo
        if ($info) {
            $prov = [string]$info.ProviderName
            $isRemovable = [bool]$info.Removable
            $isHwKey = [bool]$info.HardwareDevice
        }
    } catch {}
    if (-not $prov) {
        try {
            $cng = [System.Security.Cryptography.X509Certificates.RSACertificateExtensions]::GetRSAPrivateKey($_)
            if ($cng -and $cng.Key) {
                $prov = [string]$cng.Key.Provider.Provider
                $isHwKey = ($prov -match 'Smart Card|Token|Bit4|SafeNet|VNPT|Viettel|Bkav|FPT|VGCA|ePass')
            }
        } catch {}
    }
    $sigAlg = ''
    try { $sigAlg = $_.SignatureAlgorithm.FriendlyName } catch {}
    $keyBits = 0
    try { $keyBits = $_.PublicKey.Key.KeySize } catch {}
    $daysLeft = [int][math]::Floor(($_.NotAfter - (Get-Date)).TotalDays)
    $isVnCa = ($_.Issuer -match 'VGCA|VNPT|Viettel|Bkav|FPT|Ban Co yeu|Chinh phu|CA2|NewCA|FastCA|EasyCA|MISA|SmartSign|Vina')
    $isHw = $isRemovable -or $isHwKey -or ($prov -match 'Smart Card|Base Smart Card|Bit4|eToken|SafeNet|VNPT|Viettel|Bkav|FPT|VGCA|Token|ePass|Feitian|Gemalto') -or $isVnCa
    $certs += [PSCustomObject]@{
        thumbprint = $_.Thumbprint
        subject = $subj
        cn = $cn
        org = $org
        ou = $ou
        locality = $loc
        personal_id = $pidVal
        legal_id = $legalVal
        issuer = $iss
        provider = $prov
        sig_alg = $sigAlg
        key_bits = $keyBits
        serial = $_.SerialNumber
        not_before = $_.NotBefore.ToString('dd/MM/yyyy')
        not_after = $_.NotAfter.ToString('dd/MM/yyyy')
        days_left = $daysLeft
        expired = ($_.NotAfter -lt (Get-Date))
        is_vgca = ($_.Issuer -match 'VGCA|Government CA|Ban Co yeu|Chinh phu')
        is_vn_ca = $isVnCa
        is_hw = $isHw
    }
}
[PSCustomObject]@{ certs = $certs } | ConvertTo-Json -Depth 4 -Compress
"""
        try:
            out = subprocess.check_output(
                ["powershell", "-NoProfile", "-WindowStyle", "Hidden", "-ExecutionPolicy", "Bypass", "-Command", ps_script],
                stderr=subprocess.DEVNULL, timeout=9,
                **_win_hidden_subprocess_kwargs()
            ).decode("utf-8", errors="replace").strip()
            if out:
                parsed = json.loads(out)
                raw_certs = parsed.get("certs") or []
                if isinstance(raw_certs, dict):
                    raw_certs = [raw_certs]
                # Lọc CHỈ giữ chứng thư thuộc USB Token phần cứng / CA Việt Nam (loại bỏ cert localhost/IIS/VPN)
                hw_certs = [c for c in raw_certs if c.get("is_hw") or c.get("is_vn_ca") or c.get("is_vgca")]
                res["store_certs_count"] = len(raw_certs)
                primary_hw = present_tokens[0] if present_tokens else {}
                for c in hw_certs:
                    c["hardware_reader"] = primary_hw.get("reader", "")
                    c["atr"] = primary_hw.get("atr", "")
                    c["token_type"] = _identify_usb_token_brand(
                        reader_name=c["hardware_reader"],
                        atr_hex=c["atr"],
                        provider=str(c.get("provider") or ""),
                        issuer=str(c.get("issuer") or "")
                    )
                hw_certs.sort(key=lambda c: (
                    bool(c.get("expired", False)),
                    not bool(c.get("is_vgca", False)),
                    not bool(c.get("is_vn_ca", False)),
                    not bool(c.get("is_hw", False)),
                    str(c.get("cn") or "")
                ))
                res["certs"] = hw_certs
        except Exception:
            pass

    if native_sig is not None:
        with TOKEN_STATUS_LOCK:
            TOKEN_STATUS_CACHE["sig"] = native_sig
            TOKEN_STATUS_CACHE["data"] = dict(res)
    return res

def _choose_windows_open_files() -> Optional[List[str]]:
    """Mở hộp thoại chọn tệp PDF chuẩn Windows để giữ nguyên 100% đường dẫn thư mục gốc (phục vụ bấm Yes lưu đè trực tiếp!)."""
    if platform.system() != "Windows":
        return None
    ps = (
        "Add-Type -AssemblyName System.Windows.Forms; "
        "$f = New-Object System.Windows.Forms.Form; $f.TopMost = $true; $f.StartPosition = 'CenterScreen'; "
        "$d = New-Object System.Windows.Forms.OpenFileDialog; "
        "$d.Title = 'RinPDF Pro - Chọn tệp PDF cần mở'; "
        "$d.Filter = 'Tệp PDF (*.pdf)|*.pdf|Tất cả tệp (*.*)|*.*'; "
        "$d.Multiselect = $true; "
        "if ($d.ShowDialog($f) -eq [System.Windows.Forms.DialogResult]::OK) { "
        "[Console]::OutputEncoding = [Text.Encoding]::UTF8; "
        "$d.FileNames | ConvertTo-Json -Compress }"
    )
    try:
        out = subprocess.check_output(
            ["powershell", "-NoProfile", "-WindowStyle", "Hidden", "-STA", "-ExecutionPolicy", "Bypass", "-Command", ps],
            stderr=subprocess.DEVNULL, timeout=120,
            **_win_hidden_subprocess_kwargs()
        ).decode("utf-8", errors="replace").strip()
        if not out:
            return []
        parsed = json.loads(out)
        return [parsed] if isinstance(parsed, str) else list(parsed)
    except Exception:
        return None


def _choose_windows_save_path(default_dir: str, default_name: str) -> Optional[str]:
    """Mở hộp thoại Save File chuẩn Windows để người dùng chọn đúng thư mục & tên tệp lưu."""
    if platform.system() != "Windows":
        return None
    d_dir = (default_dir or str(get_output_dir())).replace("'", "''")
    d_name = (default_name or "RinPDF_Edited.pdf").replace("'", "''")
    ps = (
        "Add-Type -AssemblyName System.Windows.Forms; "
        "$f = New-Object System.Windows.Forms.Form; $f.TopMost = $true; $f.StartPosition = 'CenterScreen'; "
        "$d = New-Object System.Windows.Forms.SaveFileDialog; "
        "$d.Title = 'RinPDF Pro - Chọn thư mục lưu tệp PDF'; "
        "$d.Filter = 'Tệp PDF (*.pdf)|*.pdf|Tất cả tệp (*.*)|*.*'; "
        f"$d.InitialDirectory = '{d_dir}'; "
        f"$d.FileName = '{d_name}'; "
        "if ($d.ShowDialog($f) -eq [System.Windows.Forms.DialogResult]::OK) { [Console]::OutputEncoding = [Text.Encoding]::UTF8; Write-Output $d.FileName }"
    )
    try:
        out = subprocess.check_output(
            ["powershell", "-NoProfile", "-WindowStyle", "Hidden", "-STA", "-ExecutionPolicy", "Bypass", "-Command", ps],
            stderr=subprocess.DEVNULL, timeout=120,
            **_win_hidden_subprocess_kwargs()
        ).decode("utf-8", errors="replace").strip()
        return out if out else None
    except Exception:
        return None


def _render_signature_appearance_rgba(
    box_w_pt: float,
    box_h_pt: float,
    signer_cn: str,
    issuer_cn: str,
    now_str: str,
    reason: str,
    location: str,
    sig_style: str,
    sig_image_bytes: Optional[bytes],
    visibility: Dict[str, bool],
) -> Tuple[int, int, bytes, bytes]:
    """Vẽ khung hiển thị chữ ký số chất lượng cao (300 DPI RGBA) theo đúng các công tắc Ẩn/Hiện từng dòng thông tin.
    Trả về (w_px, h_px, rgb_zlib_bytes, alpha_zlib_bytes) để nhúng làm Form XObject /AP /N chuẩn ISO 32000 (không sửa nội dung trang gốc!).
    """
    scale = 3.0
    w_px = max(120, min(1800, int(round(box_w_pt * scale))))
    h_px = max(48, min(1200, int(round(box_h_pt * scale))))
    im = Image.new("RGBA", (w_px, h_px), (0, 0, 0, 0))
    dr = ImageDraw.Draw(im)

    show_border = bool(visibility.get("show_border", True))
    show_header = bool(visibility.get("show_header", True))
    show_signer = bool(visibility.get("show_signer", True))
    show_issuer = bool(visibility.get("show_issuer", True))
    show_time = bool(visibility.get("show_time", True))
    show_reason = bool(visibility.get("show_reason", True))
    show_location = bool(visibility.get("show_location", False))

    is_vgca = "vgca" in (sig_style or "").lower()
    border_rgba = (200, 20, 20, 255) if is_vgca else (20, 71, 166, 255)
    if show_border:
        dr.rectangle([1, 1, w_px - 2, h_px - 2], fill=(255, 252, 252, 224), outline=border_rgba, width=max(2, int(scale * 1.1)))

    style_hdr = {
        "vgca_pheduyet": "KÝ SỐ VGCA (CHỨNG THỰC)",
        "vgca_banhanh": "BAN HÀNH ĐIỆN TỬ (VGCA)",
        "vgca_saoy": "SAO Y ĐIỆN TỬ (VGCA)",
        "token_ca": "CHỮ KÝ SỐ USB TOKEN",
    }.get(sig_style, "CHỮ KÝ SỐ ĐIỆN TỬ")

    text_specs = []
    if show_header:
        text_specs.append((style_hdr, True, 1.04, border_rgba))
    if show_signer and signer_cn:
        text_specs.append((f"Ký bởi: {signer_cn}", True, 1.0, (15, 23, 42, 255)))
    if show_issuer and issuer_cn:
        text_specs.append((f"CA: {issuer_cn}", False, 0.90, (51, 65, 85, 255)))
    if show_time and now_str:
        text_specs.append((f"Thời gian: {now_str}", False, 0.90, (51, 65, 85, 255)))
    if show_reason and reason:
        text_specs.append((f"Nội dung: {reason}", False, 0.88, (64, 77, 97, 255)))
    if show_location and location:
        text_specs.append((f"Địa điểm: {location}", False, 0.88, (64, 77, 97, 255)))

    has_text = len(text_specs) > 0
    text_x = int(6 * scale)

    if sig_image_bytes:
        try:
            sig_im = Image.open(io.BytesIO(sig_image_bytes)).convert("RGBA")
            pad = int(4 * scale)
            if not has_text:
                # Chế độ CHỈ HIỂN THỊ ẢNH CHỮ KÝ / CON DẤU -> căn giữa lấp đầy khung cực đẹp!
                avail_w = max(20, w_px - pad * 2)
                avail_h = max(20, h_px - pad * 2)
                ratio = min(avail_w / max(1, sig_im.width), avail_h / max(1, sig_im.height))
                dw, dh = max(1, int(sig_im.width * ratio)), max(1, int(sig_im.height * ratio))
                res_im = sig_im.resize((dw, dh), Image.Resampling.LANCZOS)
                im.alpha_composite(res_im, ((w_px - dw) // 2, (h_px - dh) // 2))
            else:
                img_slot_w = min(int(w_px * 0.36), int(h_px * 1.15))
                avail_h = max(20, h_px - pad * 2)
                ratio = min(img_slot_w / max(1, sig_im.width), avail_h / max(1, sig_im.height))
                dw, dh = max(1, int(sig_im.width * ratio)), max(1, int(sig_im.height * ratio))
                res_im = sig_im.resize((dw, dh), Image.Resampling.LANCZOS)
                im.alpha_composite(res_im, (pad + (img_slot_w - dw) // 2, (h_px - dh) // 2))
                text_x = pad + img_slot_w + int(6 * scale)
        except Exception:
            pass

    if has_text:
        vn_reg = get_vietnamese_font_path(bold=False, font_family="Times New Roman")
        vn_bld = get_vietnamese_font_path(bold=True, font_family="Times New Roman")
        avail_w = max(50, w_px - text_x - int(6 * scale))
        base_px = max(15.0, min(38.0, min(h_px / max(4.2, len(text_specs) * 1.38), avail_w / 17.5)))
        step_y = max(base_px * 1.24, (h_px - int(10 * scale)) / max(1, len(text_specs)))
        y_cur = max(int(4 * scale), int((h_px - step_y * len(text_specs)) / 2))
        for txt, is_b, mult, rgba in text_specs:
            fsize = max(12, int(round(base_px * mult)))
            fpath = vn_bld if is_b else vn_reg
            try:
                fnt = ImageFont.truetype(fpath, fsize) if fpath else ImageFont.load_default()
            except Exception:
                fnt = ImageFont.load_default()
            # Tự cắt gọn nếu dòng dài vượt mép phải
            draw_t = txt
            while len(draw_t) > 6:
                try:
                    bb = dr.textbbox((0, 0), draw_t, font=fnt)
                    tw = bb[2] - bb[0]
                except Exception:
                    tw = len(draw_t) * fsize * 0.52
                if tw <= avail_w:
                    break
                draw_t = draw_t[:-2] + "…"
            dr.text((text_x, y_cur), draw_t, font=fnt, fill=rgba)
            y_cur += int(step_y)

    rgb_bytes = im.convert("RGB").tobytes()
    alpha_bytes = im.split()[3].tobytes()
    return w_px, h_px, zlib.compress(rgb_bytes, 6), zlib.compress(alpha_bytes, 6)


def _pdf_skip_ws_and_comments(s: str, i: int) -> int:
    n = len(s)
    while i < n:
        c = s[i]
        if c in " \t\r\n\x00\x0c":
            i += 1
        elif c == "%":
            while i < n and s[i] not in "\r\n":
                i += 1
        else:
            break
    return i


def _pdf_consume_value(s: str, i: int) -> int:
    """Đọc trọn vẹn 1 giá trị PDF (dict lồng nhau, array, string, hex, indirect ref, scalar)."""
    n = len(s)
    i = _pdf_skip_ws_and_comments(s, i)
    if i >= n:
        return i
    if s.startswith("<<", i):
        depth = 0
        while i < n:
            if s.startswith("<<", i):
                depth += 1
                i += 2
            elif s.startswith(">>", i):
                depth -= 1
                i += 2
                if depth <= 0:
                    return i
            elif s[i] == "(":
                i = _pdf_consume_value(s, i)
            else:
                i += 1
        return i
    if s[i] == "[":
        depth = 0
        while i < n:
            if s[i] == "[":
                depth += 1
                i += 1
            elif s[i] == "]":
                depth -= 1
                i += 1
                if depth <= 0:
                    return i
            elif s[i] == "(":
                i = _pdf_consume_value(s, i)
            else:
                i += 1
        return i
    if s[i] == "(":
        depth = 0
        while i < n:
            c = s[i]
            if c == "\\":
                i += 2
                continue
            if c == "(":
                depth += 1
            elif c == ")":
                depth -= 1
                i += 1
                if depth <= 0:
                    return i
                continue
            i += 1
        return i
    if s[i] == "<":
        end = s.find(">", i + 1)
        return (end + 1) if end != -1 else n
    m_ref = re.match(r"\d+\s+\d+\s+R\b", s[i:])
    if m_ref:
        return i + m_ref.end()
    m_tok = re.match(r"[^\s\[\]<>()/]+", s[i:])
    if m_tok:
        return i + m_tok.end()
    return i + 1


def _pdf_remove_dict_key(obj_str: str, key_name: str) -> str:
    """Xóa an toàn 1 khóa cấp cao nhất (/Annots, /AcroForm...) trong từ điển PDF, giữ nguyên mọi khóa lồng nhau."""
    s = (obj_str or "").strip()
    if not s.startswith("<<") or not s.endswith(">>"):
        return obj_str
    inner = s[2:-2]
    n = len(inner)
    i = 0
    out_parts: List[str] = []
    last_keep = 0
    while i < n:
        i = _pdf_skip_ws_and_comments(inner, i)
        if i >= n:
            break
        if inner[i] == "/":
            k_start = i
            m_k = re.match(r"/([^\s\[\]<>()/]+)", inner[i:])
            if not m_k:
                i += 1
                continue
            k_name = m_k.group(1)
            val_end = _pdf_consume_value(inner, i + m_k.end())
            if k_name == key_name:
                out_parts.append(inner[last_keep:k_start])
                last_keep = val_end
            i = val_end
        else:
            i = _pdf_consume_value(inner, i)
    out_parts.append(inner[last_keep:])
    cleaned_inner = "".join(out_parts).strip()
    return f"<<\n{cleaned_inner}\n>>"


def _pdf_append_dict_entry(obj_str: str, entry_line: str) -> str:
    """Chèn thêm 1 cặp khóa-giá trị vào cuối từ điển PDF an toàn (không bao giờ cắt sai dấu >>)."""
    s = (obj_str or "").strip()
    idx = s.rfind(">>")
    if idx == -1:
        return f"<<\n{entry_line}\n>>"
    head = s[:idx].rstrip()
    return f"{head}\n{entry_line}\n>>"


def _pdf_has_classic_xref(raw_pdf: bytes) -> Optional[int]:
    """Trả về offset prev_xref CHỈ KHI tệp PDF dùng bảng xref cổ điển thực sự (từ khóa 'xref').
    Nếu là PDF 1.5+ dùng Cross-Reference Stream (/Type /XRef) sẽ trả về None để chuẩn hóa trước khi nối Incremental Update."""
    tail = bytes(raw_pdf[-8192:])
    matches = list(re.finditer(rb"startxref\s+(\d+)\s+%%EOF", tail))
    if not matches:
        return None
    offset = int(matches[-1].group(1))
    if offset < 0 or offset >= len(raw_pdf):
        return None
    head = bytes(raw_pdf[offset:offset + 32]).lstrip()
    if head.startswith(b"xref"):
        return offset
    return None


def _validate_signed_pdf(pdf_path: Path, expected_pages: int, signed_page_idx: int) -> Tuple[bool, str]:
    """Hàng rào hậu kiểm bắt buộc: mở lại PDF bằng PyMuPDF, kiểm tra đủ số trang và render thử trang vừa ký."""
    try:
        if not pdf_path.exists() or pdf_path.stat().st_size < 100:
            return False, "Tệp PDF kết quả bị rỗng."
        with fitz.open(pdf_path) as chk:
            if len(chk) != expected_pages or len(chk) == 0:
                return False, f"Số trang sau khi xử lý không khớp ({len(chk)} != {expected_pages})."
            p_i = max(0, min(len(chk) - 1, int(signed_page_idx)))
            pix = chk[p_i].get_pixmap(dpi=72, alpha=False)
            if pix.width < 10 or pix.height < 10:
                return False, "Trang vừa ký không thể hiển thị hợp lệ."
        return True, "OK"
    except Exception as exc:
        return False, f"Cấu trúc PDF hậu kiểm không hợp lệ: {exc}"


def _extract_existing_annots_refs(doc: Any, page_obj: str) -> str:
    """Đọc toàn bộ tham chiếu annotation hiện có trên trang (hỗ trợ cả /Annots [...] trực tiếp lẫn /Annots N 0 R gián tiếp)."""
    m_arr = re.search(r"/Annots\s*\[(.*?)\]", page_obj, flags=re.S)
    if m_arr:
        return m_arr.group(1).strip()
    m_ref = re.search(r"/Annots\s+(\d+)\s+\d+\s+R\b", page_obj)
    if m_ref:
        try:
            arr_obj = doc.xref_object(int(m_ref.group(1)), compressed=False) or ""
            m_in = re.search(r"\[(.*?)\]", arr_obj, flags=re.S)
            if m_in:
                return m_in.group(1).strip()
        except Exception:
            pass
    return ""


def _extract_existing_acroform_fields(doc: Any, cat_obj: str) -> str:
    """Đọc toàn bộ danh sách /Fields hiện có trong /AcroForm (hỗ trợ cả inline dict lẫn indirect object N 0 R)."""
    m_direct = re.search(r"/AcroForm\s+(\d+)\s+\d+\s+R\b", cat_obj)
    af_str = ""
    if m_direct:
        try:
            af_str = doc.xref_object(int(m_direct.group(1)), compressed=False) or ""
        except Exception:
            af_str = ""
    else:
        af_str = cat_obj
    m_f_arr = re.search(r"/Fields\s*\[(.*?)\]", af_str, flags=re.S)
    if m_f_arr:
        return m_f_arr.group(1).strip()
    m_f_ref = re.search(r"/Fields\s+(\d+)\s+\d+\s+R\b", af_str)
    if m_f_ref:
        try:
            f_obj = doc.xref_object(int(m_f_ref.group(1)), compressed=False) or ""
            m_in = re.search(r"\[(.*?)\]", f_obj, flags=re.S)
            if m_in:
                return m_in.group(1).strip()
        except Exception:
            pass
    return ""


def _sign_pdf_bytes_with_windows_token(
    src_pdf_path: Path,
    out_pdf_path: Path,
    thumbprint: str,
    page_idx: int,
    rect_norm: Tuple[float, float, float, float],
    signer_cn: str,
    issuer_cn: str,
    reason: str = "Ký duyệt văn bản",
    location: str = "TP. Đồng Nai",
    sig_style: str = "vgca_pheduyet",
    sig_image_bytes: Optional[bytes] = None,
    visibility: Optional[Dict[str, bool]] = None,
    token_pin: str = "",
) -> Tuple[bool, str]:
    """Ký số chuẩn PAdES/PKCS#7 (Adobe.PPKLite / adbe.pkcs7.detached) bằng Chứng thư số USB Token trên Windows:
    1. Vẽ giao diện chữ ký số theo đúng các công tắc Ẩn/Hiện từng dòng thông tin vào Form XObject /AP /N của trường /FT /Sig (KHÔNG sửa nội dung trang gốc -> Xóa CKS giữ nguyên 100% nội dung PDF!).
    2. Tự động chuẩn hóa PDF 1.5+ XRef Stream về bảng xref cổ điển chuẩn trước khi nối Incremental Update chuẩn ISO 32000 (tránh tuyệt đối lỗi hỏng trang / mất trang vừa ký!).
    3. Tự động truyền Mật khẩu / Mã PIN USB Token vào CryptoAPI / CNG (hoặc để Windows/Driver bật khung PIN nếu bỏ trống) và hậu kiểm render trang trước khi trả kết quả.
    """
    if platform.system() != "Windows":
        return False, "Tính năng ký số trực tiếp bằng USB Token chỉ hoạt động trên Windows."

    tmp_to_sign = TEMP_WORK_DIR / f"sigdat_{uuid.uuid4().hex}.bin"
    tmp_sig_der = TEMP_WORK_DIR / f"sigder_{uuid.uuid4().hex}.der"
    tmp_pin_file = TEMP_WORK_DIR / f"sigpin_{uuid.uuid4().hex}.txt"
    tmp_norm = TEMP_WORK_DIR / f"signorm_{uuid.uuid4().hex}.pdf"
    try:
        vis = visibility or {}
        now_str = datetime.now().strftime("%d/%m/%Y %H:%M:%S")
        pdf_date = datetime.now().strftime("D:%Y%m%d%H%M%S+07'00'")

        raw_src = src_pdf_path.read_bytes()
        work_pdf_path = src_pdf_path

        # Kiểm tra thực sự tệp gốc dùng bảng 'xref' cổ điển hay XRef Stream nén (/Type /XRef)
        prev_xref = _pdf_has_classic_xref(raw_src)
        if prev_xref is None:
            # Chuẩn hóa an toàn sang bảng xref cổ điển (use_objstms=0) để nối Incremental Update chuẩn 100% ISO 32000
            with fitz.open(src_pdf_path) as dnorm:
                try:
                    dnorm.save(tmp_norm, garbage=2, deflate=True, use_objstms=0)
                except TypeError:
                    dnorm.save(tmp_norm, garbage=2, deflate=True)
            work_pdf_path = tmp_norm
            raw_src = tmp_norm.read_bytes()
            prev_xref = _pdf_has_classic_xref(raw_src)
            if prev_xref is None:
                return False, "Không đọc được bảng cấu trúc xref chuẩn của tệp PDF (tệp có thể bị bảo vệ hoặc lỗi định dạng)."

        with fitz.open(work_pdf_path) as doc:
            orig_page_count = len(doc)
            if orig_page_count == 0:
                return False, "Tệp PDF trống (0 trang), không thể ký số."
            p_idx = max(0, min(orig_page_count - 1, int(page_idx)))
            page = doc[p_idx]
            pw, ph = page.rect.width, page.rect.height
            page_rot = page.rotation % 360
            rx0, ry0, rw, rh = rect_norm
            rx0 = max(0.0, min(0.92, _safe_float(rx0, 0.56)))
            ry0 = max(0.0, min(0.92, _safe_float(ry0, 0.76)))
            rw = max(0.08, min(1.0 - rx0, _safe_float(rw, 0.36)))
            rh = max(0.04, min(1.0 - ry0, _safe_float(rh, 0.13)))
            box = fitz.Rect(rx0 * pw, ry0 * ph, (rx0 + rw) * pw, (ry0 + rh) * ph)

            try:
                unrot_box = box * page.derotation_matrix
                mb = page.mediabox
                mb_h = mb.y1
                pdf_rect = (unrot_box.x0, mb_h - unrot_box.y1, unrot_box.x1, mb_h - unrot_box.y0)
            except Exception:
                pdf_rect = (box.x0, ph - box.y1, box.x1, ph - box.y0)

            cat_xref = doc.pdf_catalog()
            page_xref = page.xref
            xref_len = doc.xref_length()
            cat_obj = doc.xref_object(cat_xref, compressed=False)
            page_obj = doc.xref_object(page_xref, compressed=False)
            existing_annots = _extract_existing_annots_refs(doc, page_obj)
            existing_fields = _extract_existing_acroform_fields(doc, cat_obj)

        # Tạo hình ảnh giao diện chữ ký RGBA sắc nét để nhúng trực tiếp vào /AP << /N ... >>
        ap_w_px, ap_h_px, ap_rgb_z, ap_alpha_z = _render_signature_appearance_rgba(
            box.width, box.height, signer_cn, issuer_cn, now_str, reason, location, sig_style, sig_image_bytes, vis
        )

        # Giữ nguyên 100% nội dung PDF gốc, nối Incremental Update chuẩn
        raw_pdf = bytearray(raw_src)
        if not raw_pdf.endswith(b"\n"):
            raw_pdf.extend(b"\n")

        sig_val_xref = xref_len
        widget_xref = xref_len + 1
        smask_xref = xref_len + 2
        img_xref = xref_len + 3
        ap_xref = xref_len + 4
        new_size = xref_len + 5

        # Cập nhật /Annots trên trang bằng bộ phân tích cân bằng (KHÔNG cắt cứng [:-2], KHÔNG tạo trùng khóa!)
        all_annots = f"{existing_annots} {widget_xref} 0 R".strip()
        clean_page = _pdf_remove_dict_key(page_obj, "Annots")
        new_page_obj = _pdf_append_dict_entry(clean_page, f"/Annots [ {all_annots} ]")

        # Bảo toàn toàn bộ /Fields cũ (kể cả khi /AcroForm hoặc /Fields là đối tượng gián tiếp)
        all_fields = f"{existing_fields} {widget_xref} 0 R".strip()
        clean_cat = _pdf_remove_dict_key(cat_obj, "AcroForm")
        new_cat_obj = _pdf_append_dict_entry(clean_cat, f"/AcroForm << /SigFlags 3 /Fields [ {all_fields} ] >>")

        def _pdf_str(s: str) -> str:
            b = b"\xfe\xff" + (s or "").encode("utf-16-be", errors="replace")
            return "<" + b.hex().upper() + ">"

        PLACEHOLDER_BYTES = 16384
        PLACEHOLDER_HEX = "00" * PLACEHOLDER_BYTES
        BYTERANGE_PLACEHOLDER = b"/ByteRange [0000000000 0000000000 0000000000 0000000000]"

        offsets: Dict[int, int] = {}

        def _append_obj(xid: int, body_bytes: bytes):
            offsets[xid] = len(raw_pdf)
            raw_pdf.extend(f"{xid} 0 obj\n".encode("ascii"))
            raw_pdf.extend(body_bytes)
            raw_pdf.extend(b"\nendobj\n")

        _append_obj(page_xref, new_page_obj.encode("latin-1", errors="ignore"))
        _append_obj(cat_xref, new_cat_obj.encode("latin-1", errors="ignore"))

        # SMask (Alpha) + Image XObject + Form XObject /AP /N
        smask_obj = (
            f"<< /Type /XObject /Subtype /Image /Width {ap_w_px} /Height {ap_h_px} "
            f"/ColorSpace /DeviceGray /BitsPerComponent 8 /Filter /FlateDecode /Length {len(ap_alpha_z)} >>\nstream\n"
        ).encode("ascii") + ap_alpha_z + b"\nendstream"
        _append_obj(smask_xref, smask_obj)

        img_obj = (
            f"<< /Type /XObject /Subtype /Image /Width {ap_w_px} /Height {ap_h_px} "
            f"/ColorSpace /DeviceRGB /BitsPerComponent 8 /Filter /FlateDecode /SMask {smask_xref} 0 R /Length {len(ap_rgb_z)} >>\nstream\n"
        ).encode("ascii") + ap_rgb_z + b"\nendstream"
        _append_obj(img_xref, img_obj)

        bw, bh = max(10.0, box.width), max(10.0, box.height)
        if page_rot == 90:
            ap_bbox = f"[0 0 {bh:.2f} {bw:.2f}]"
            ap_stream = f"q 0 1 -1 0 {bh:.2f} 0 cm {bw:.2f} 0 0 {bh:.2f} 0 0 cm /ImSig Do Q".encode("ascii")
        elif page_rot == 180:
            ap_bbox = f"[0 0 {bw:.2f} {bh:.2f}]"
            ap_stream = f"q -1 0 0 -1 {bw:.2f} {bh:.2f} cm {bw:.2f} 0 0 {bh:.2f} 0 0 cm /ImSig Do Q".encode("ascii")
        elif page_rot == 270:
            ap_bbox = f"[0 0 {bh:.2f} {bw:.2f}]"
            ap_stream = f"q 0 -1 1 0 0 {bw:.2f} cm {bw:.2f} 0 0 {bh:.2f} 0 0 cm /ImSig Do Q".encode("ascii")
        else:
            ap_bbox = f"[0 0 {bw:.2f} {bh:.2f}]"
            ap_stream = f"q {bw:.2f} 0 0 {bh:.2f} 0 0 cm /ImSig Do Q".encode("ascii")

        ap_obj = (
            f"<< /Type /XObject /Subtype /Form /FormType 1 /BBox {ap_bbox} "
            f"/Resources << /XObject << /ImSig {img_xref} 0 R >> >> /Length {len(ap_stream)} >>\nstream\n"
        ).encode("ascii") + ap_stream + b"\nendstream"
        _append_obj(ap_xref, ap_obj)

        widget_body = (
            f"<< /Type /Annot /Subtype /Widget /FT /Sig "
            f"/T {_pdf_str(f'RinPDF_Sig_{int(time.time())}')} "
            f"/V {sig_val_xref} 0 R /P {page_xref} 0 R /F 132 "
            f"/Rect [{pdf_rect[0]:.2f} {pdf_rect[1]:.2f} {pdf_rect[2]:.2f} {pdf_rect[3]:.2f}] "
            f"/AP << /N {ap_xref} 0 R >> >>"
        ).encode("ascii")
        _append_obj(widget_xref, widget_body)

        sig_dict_prefix = (
            f"<< /Type /Sig /Filter /Adobe.PPKLite /SubFilter /adbe.pkcs7.detached "
            f"/Name {_pdf_str(signer_cn)} "
            f"/Reason {_pdf_str(reason)} "
            f"/Location {_pdf_str(location)} "
            f"/M ({pdf_date}) "
        ).encode("ascii")
        offsets[sig_val_xref] = len(raw_pdf)
        raw_pdf.extend(f"{sig_val_xref} 0 obj\n".encode("ascii"))
        raw_pdf.extend(sig_dict_prefix)
        br_pos = len(raw_pdf)
        raw_pdf.extend(BYTERANGE_PLACEHOLDER)
        raw_pdf.extend(b" /Contents <")
        contents_lt_pos = len(raw_pdf) - 1
        raw_pdf.extend(PLACEHOLDER_HEX.encode("ascii"))
        raw_pdf.extend(b"> >>\nendobj\n")
        contents_gt_pos = contents_lt_pos + 1 + len(PLACEHOLDER_HEX)

        xref_start = len(raw_pdf)
        raw_pdf.extend(b"xref\n")
        for xid in sorted(offsets.keys()):
            raw_pdf.extend(f"{xid} 1\n{offsets[xid]:010d} 00000 n \n".encode("ascii"))

        trailer = (
            f"trailer\n<< /Size {new_size} /Root {cat_xref} 0 R /Prev {prev_xref} >>\n"
            f"startxref\n{xref_start}\n%%EOF\n"
        ).encode("ascii")
        raw_pdf.extend(trailer)

        part1_len = contents_lt_pos
        part2_start = contents_gt_pos + 1
        part2_len = len(raw_pdf) - part2_start
        br_actual = f"/ByteRange [0 {part1_len} {part2_start} {part2_len}]".encode("ascii")
        if len(br_actual) > len(BYTERANGE_PLACEHOLDER):
            return False, "Kích thước ByteRange vượt vùng đệm."
        raw_pdf[br_pos:br_pos + len(BYTERANGE_PLACEHOLDER)] = br_actual + b" " * (len(BYTERANGE_PLACEHOLDER) - len(br_actual))

        tmp_to_sign.write_bytes(bytes(raw_pdf[:part1_len]) + bytes(raw_pdf[part2_start:]))

        # Ghi mã PIN tạm vào file an toàn (xóa ngay trong finally) để tránh lộ trên dòng lệnh
        pin_clean = (token_pin or "").strip()
        if pin_clean:
            tmp_pin_file.write_text(pin_clean, encoding="utf-8")

        p_sign_escaped = str(tmp_to_sign).replace("'", "''")
        p_der_escaped = str(tmp_sig_der).replace("'", "''")
        p_pin_escaped = str(tmp_pin_file).replace("'", "''")

        ps_sign = rf"""
$ErrorActionPreference = 'Stop'
Add-Type -AssemblyName System.Security
$cert = Get-ChildItem Cert:\CurrentUser\My | Where-Object {{ $_.Thumbprint -eq '{thumbprint}' }} | Select-Object -First 1
if (-not $cert) {{ Write-Error 'Khong tim thay chung thu so USB Token tren may.'; exit 2 }}

$pinPath = '{p_pin_escaped}'
$pinVal = ''
if (Test-Path $pinPath) {{ $pinVal = (Get-Content -LiteralPath $pinPath -Raw -Encoding UTF8).Trim() }}

if ($pinVal -ne '') {{
    try {{
        Add-Type -TypeDefinition @"
using System;
using System.Text;
using System.Runtime.InteropServices;
using System.Security.Cryptography;
using System.Security.Cryptography.X509Certificates;

public static class TokenPinInjector {{
    [DllImport("crypt32.dll", SetLastError = true)]
    static extern bool CryptAcquireCertificatePrivateKey(IntPtr pCert, uint dwFlags, IntPtr pvParameters, out IntPtr phCryptProvOrNCryptKey, out uint pdwKeySpec, out bool pfCallerFreeProvOrNCryptKey);

    [DllImport("advapi32.dll", SetLastError = true)]
    static extern bool CryptSetProvParam(IntPtr hProv, uint dwParam, byte[] pbData, uint dwFlags);

    [DllImport("advapi32.dll", SetLastError = true)]
    static extern bool CryptReleaseContext(IntPtr hProv, uint dwFlags);

    [DllImport("ncrypt.dll", CharSet = CharSet.Unicode)]
    static extern int NCryptSetProperty(IntPtr hObject, string pszProperty, byte[] pbInput, int cbInput, uint dwFlags);

    [DllImport("ncrypt.dll")]
    static extern int NCryptFreeObject(IntPtr hObject);

    public static void ApplyPin(X509Certificate2 cert, string pin) {{
        if (string.IsNullOrEmpty(pin)) return;
        IntPtr hKey = IntPtr.Zero;
        uint keySpec = 0;
        bool callerFree = false;
        // CRYPT_ACQUIRE_PREFER_NCRYPT_KEY_FLAG = 0x00020000 | CRYPT_ACQUIRE_CACHE_FLAG = 0x00000001
        if (CryptAcquireCertificatePrivateKey(cert.Handle, 0x00020001, IntPtr.Zero, out hKey, out keySpec, out callerFree) && hKey != IntPtr.Zero) {{
            try {{
                if (keySpec == 0xFFFFFFFF) {{
                    // CNG Smart Card KSP
                    byte[] pinUni = Encoding.Unicode.GetBytes(pin + "\0");
                    NCryptSetProperty(hKey, "SmartCardPin", pinUni, pinUni.Length, 0);
                }} else {{
                    // Classic CryptoAPI CSP (Bit4ID, SafeNet, VNPT-CA, Viettel-CA, BkavCA...)
                    byte[] pinAnsi = Encoding.ASCII.GetBytes(pin + "\0");
                    CryptSetProvParam(hKey, 33, pinAnsi, 0); // PP_SIGNATURE_PIN
                    CryptSetProvParam(hKey, 32, pinAnsi, 0); // PP_KEYEXCHANGE_PIN
                }}
            }} finally {{
                if (callerFree) {{
                    if (keySpec == 0xFFFFFFFF) NCryptFreeObject(hKey);
                    else CryptReleaseContext(hKey, 0);
                }}
            }}
        }}
    }}
}}
"@ -ReferencedAssemblies System.Security
        [TokenPinInjector]::ApplyPin($cert, $pinVal)
    }} catch {{ }}
}}

$bytes = [System.IO.File]::ReadAllBytes('{p_sign_escaped}')
$ci = New-Object System.Security.Cryptography.Pkcs.ContentInfo(,$bytes)
$cms = New-Object System.Security.Cryptography.Pkcs.SignedCms($ci, $true)
$signer = New-Object System.Security.Cryptography.Pkcs.CmsSigner([System.Security.Cryptography.Pkcs.SubjectIdentifierType]::IssuerAndSerialNumber, $cert)
$signer.IncludeOption = [System.Security.Cryptography.X509Certificates.X509IncludeOption]::WholeChain
$signer.DigestAlgorithm = New-Object System.Security.Cryptography.Oid('2.16.840.1.101.3.4.2.1')
$cms.ComputeSignature($signer, $false)
[System.IO.File]::WriteAllBytes('{p_der_escaped}', $cms.Encode())
"""
        proc = subprocess.run(
            ["powershell", "-NoProfile", "-WindowStyle", "Hidden", "-STA", "-ExecutionPolicy", "Bypass", "-Command", ps_sign],
            capture_output=True, text=True, timeout=180,
            **_win_hidden_subprocess_kwargs()
        )
        if proc.returncode != 0 or not tmp_sig_der.exists():
            err_detail = (proc.stderr or proc.stdout or "Sai mã PIN, người dùng hủy nhập mã PIN hoặc USB Token chưa sẵn sàng.").strip()
            return False, f"Không thể ký bằng USB Token (kiểm tra lại Mật khẩu/Mã PIN USB Token): {err_detail[:300]}"

        sig_hex = tmp_sig_der.read_bytes().hex().upper()
        if len(sig_hex) > len(PLACEHOLDER_HEX):
            return False, "Chuỗi chứng thư số vượt quá vùng đệm 16KB."
        raw_pdf[contents_lt_pos + 1:contents_gt_pos] = sig_hex.ljust(len(PLACEHOLDER_HEX), "0").encode("ascii")

        out_pdf_path.write_bytes(bytes(raw_pdf))
        ok_val, val_msg = _validate_signed_pdf(out_pdf_path, orig_page_count, p_idx)
        if not ok_val:
            out_pdf_path.unlink(missing_ok=True)
            return False, f"Hủy bản ký để bảo vệ tài liệu gốc — {val_msg}"
        return True, f"Đã ký số hợp lệ chuẩn PKCS#7 bằng chứng thư số '{signer_cn}' (bảo toàn 100% nội dung PDF gốc)!"
    except Exception as e:
        return False, f"Lỗi khi ký số PDF: {e}"
    finally:
        for p in (tmp_to_sign, tmp_sig_der, tmp_pin_file, tmp_norm):
            p.unlink(missing_ok=True)


# KHỞI TẠO FLASK SERVER & TOÀN BỘ API CHO RINPDF PRO v5.1
# ==============================================================================
app = Flask(__name__)
app.config["MAX_CONTENT_LENGTH"] = 450 * 1024 * 1024
logging.getLogger("werkzeug").setLevel(logging.ERROR)
try:
    import flask.cli as _flask_cli
    _flask_cli.show_server_banner = lambda *args, **kwargs: None
except Exception:
    pass


@app.errorhandler(413)
def _err_too_large(_e):
    return jsonify({"success": False, "error": "Tệp tải lên vượt quá giới hạn 450 MB."}), 413


@app.errorhandler(Exception)
def _err_global_handler(err):
    from werkzeug.exceptions import HTTPException
    if isinstance(err, HTTPException):
        if request.path.startswith("/api/"):
            return jsonify({"success": False, "error": err.description or str(err)}), err.code or 500
        return err
    _log_crash(f"FLASK_API_ERROR ({request.path})", type(err), err, err.__traceback__)
    if request.path.startswith("/api/"):
        return jsonify({"success": False, "error": f"Lỗi xử lý hệ thống: {err}"}), 500
    return Response(f"RinPDF error: {err}", status=500, mimetype="text/plain; charset=utf-8")


def _inspect_doc_session(doc_id: str, file_path: Path, orig_name: str, orig_disk_path: Optional[str] = None):
    with fitz.open(file_path) as doc:
        if doc.needs_pass and not doc.authenticate(""):
            return None, "Tệp PDF này đang bị khóa mật khẩu mở. Hãy dùng tính năng 'Mở khóa PDF' trong bảng Công cụ để gỡ khóa trước!"
        if len(doc) == 0:
            return None, "Tệp PDF này bị trống (0 trang) hoặc bị hỏng cấu trúc."
        pages_info, signatures, forms_count = [], [], 0
        for idx, page in enumerate(doc):
            rect = page.rect
            pages_info.append({
                "index": idx,
                "width_pt": round(rect.width, 2),
                "height_pt": round(rect.height, 2),
                "width_mm": round(rect.width * 25.4 / 72.0, 1),
                "height_mm": round(rect.height * 25.4 / 72.0, 1),
                "rotation": page.rotation
            })
            try:
                for w in (page.widgets() or []):
                    forms_count += 1
                    if w.field_type == fitz.PDF_WIDGET_TYPE_SIGNATURE or str(w.field_type_string).lower() == "signature":
                        signatures.append({
                            "page": idx + 1,
                            "name": w.field_name or f"Chữ ký số trang {idx + 1}",
                            "signed": bool(getattr(w, "is_signed", False) or w.field_value),
                            "value": str(w.field_value or "")[:120]
                        })
            except Exception:
                pass

        # Quét thêm chữ ký số chứng thực ẩn (/Perms /DocMDP hoặc /SigFlags)
        has_cert_lock = False
        try:
            cat_xref = doc.pdf_catalog()
            perms_val = doc.xref_get_key(cat_xref, "Perms")
            if perms_val and perms_val[0] not in ("null", "none") and ("DocMDP" in str(perms_val[1]) or "UR3" in str(perms_val[1])):
                has_cert_lock = True
            af_val = doc.xref_get_key(cat_xref, "AcroForm")
            if af_val and af_val[0] not in ("null", "none") and "SigFlags" in str(af_val[1]):
                has_cert_lock = True
        except Exception:
            pass
        if has_cert_lock and not signatures:
            signatures.append({
                "page": 1,
                "name": "Khóa chứng thực chữ ký số (DocMDP / SigFlags)",
                "signed": True,
                "value": "Tài liệu bị khóa chống sửa bởi chữ ký số"
            })
        toc = doc.get_toc()
        meta = doc.metadata or {}
        attachments = []
        try:
            for emb_name in doc.embfile_names():
                ie = doc.embfile_info(emb_name) or {}
                attachments.append({
                    "name": emb_name,
                    "filename": ie.get("filename", emb_name),
                    "size": ie.get("size", 0),
                    "desc": ie.get("desc", "")
                })
        except Exception:
            pass
        size_kb = round(os.path.getsize(file_path) / 1024, 1)

    _invalidate_doc_caches(doc_id)
    OPEN_DOCS[doc_id] = {
        "path": str(file_path),
        "filename": orig_name,
        "orig_disk_path": orig_disk_path or (OPEN_DOCS.get(doc_id, {}).get("orig_disk_path")),
        "created_at": time.time()
    }
    return {
        "success": True,
        "doc_id": doc_id,
        "filename": orig_name,
        "orig_disk_path": OPEN_DOCS[doc_id]["orig_disk_path"] or "",
        "size_kb": size_kb,
        "page_count": len(pages_info),
        "pages": pages_info,
        "toc": toc,
        "metadata": meta,
        "attachments": attachments,
        "signatures": signatures,
        "forms_count": forms_count,
        "history_undo_count": _get_doc_history_counts(doc_id)[0],
        "history_redo_count": _get_doc_history_counts(doc_id)[1],
        "history_undo_label": _get_doc_history_counts(doc_id)[2],
        "history_redo_label": _get_doc_history_counts(doc_id)[3],
    }, None


@app.route("/")
def index():
    return Response(HTML_TEMPLATE, mimetype="text/html; charset=utf-8")




def _has_active_ui_clients(window_sec: float = 4.0) -> bool:
    now = time.time()
    with CLIENT_LOCK:
        stale = [cid for cid, ts in ACTIVE_CLIENTS.items() if (now - ts) > 15.0]
        for cid in stale:
            ACTIVE_CLIENTS.pop(cid, None)
        return any((now - ts) <= window_sec for ts in ACTIVE_CLIENTS.values())


def _cancel_shutdown_timer() -> None:
    global SHUTDOWN_TIMER
    with CLIENT_LOCK:
        if SHUTDOWN_TIMER is not None:
            SHUTDOWN_TIMER.cancel()
            SHUTDOWN_TIMER = None


def _schedule_idle_shutdown() -> None:
    global SHUTDOWN_TIMER
    def _do_check_exit():
        with CLIENT_LOCK:
            if ACTIVE_CLIENTS:
                return
        with EXTERNAL_OPEN_LOCK:
            if PENDING_EXTERNAL_OPENS:
                return
        _cleanup_instance_file(os.getpid())
        os._exit(0)
    with CLIENT_LOCK:
        if SHUTDOWN_TIMER is not None:
            SHUTDOWN_TIMER.cancel()
        SHUTDOWN_TIMER = threading.Timer(5.0, _do_check_exit)
        SHUTDOWN_TIMER.daemon = True
        SHUTDOWN_TIMER.start()


@app.route("/api/ping", methods=["GET"])
def api_ping():
    has_win = False
    try:
        if platform.system() == "Windows":
            has_win = len(_find_rinpdf_hwnds(target_pid=os.getpid(), strict_pid_only=False)) > 0
    except Exception:
        has_win = False
    return jsonify({
        "ok": True,
        "app": APP_NAME,
        "version": APP_VERSION,
        "pid": os.getpid(),
        "has_active_ui": _has_active_ui_clients(),
        "has_visible_window": has_win,
        "is_native_webview": IS_NATIVE_WEBVIEW
    })


@app.route("/api/external_open", methods=["POST"])
def api_external_open():
    """Nhận đường dẫn tệp PDF từ phiên RinPDF thứ 2 (khi bấm đúp file PDF ngoài Windows Explorer)."""
    _cancel_shutdown_timer()
    data = request.get_json(silent=True) or {}
    p = (data.get("path") or "").strip().strip('"')
    if p and os.path.exists(p):
        with EXTERNAL_OPEN_LOCK:
            if p not in PENDING_EXTERNAL_OPENS:
                PENDING_EXTERNAL_OPENS.append(p)
        return jsonify({"success": True, "has_active_ui": _has_active_ui_clients()})
    return jsonify({"success": False, "error": "Tệp không tồn tại."}), 400


@app.route("/api/ui/dirty_state", methods=["POST"])
def api_ui_dirty_state():
    data = request.get_json(silent=True) or {}
    raw_ids = data.get("dirty_doc_ids") or []
    clean_ids = [str(x).strip() for x in raw_ids if str(x).strip()]
    force_c = bool(data.get("force_close", False))
    with CLIENT_LOCK:
        UI_DIRTY_STATE["dirty_doc_ids"] = clean_ids
        UI_DIRTY_STATE["force_close"] = force_c
        if force_c or not clean_ids:
            UI_DIRTY_STATE["close_requested"] = False
    return jsonify({"ok": True, "dirty_count": len(clean_ids)})


@app.route("/api/pending_external_opens", methods=["GET"])
def api_pending_external_opens():
    cid = (request.args.get("cid") or "default").strip()
    _cancel_shutdown_timer()
    with CLIENT_LOCK:
        ACTIVE_CLIENTS[cid] = time.time()
        close_req = bool(UI_DIRTY_STATE.get("close_requested", False))
        if close_req:
            UI_DIRTY_STATE["close_requested"] = False
    with EXTERNAL_OPEN_LOCK:
        items = list(PENDING_EXTERNAL_OPENS)
        PENDING_EXTERNAL_OPENS.clear()
    return jsonify({"paths": items, "close_requested": close_req})


@app.route("/api/client_closed", methods=["POST"])
def api_client_closed():
    cid = (request.args.get("cid") or "").strip()
    if not cid:
        data = request.get_json(silent=True) or {}
        cid = str(data.get("cid") or "").strip()
    with CLIENT_LOCK:
        if cid:
            ACTIVE_CLIENTS.pop(cid, None)
        empty = (len(ACTIVE_CLIENTS) == 0)
    if empty and not IS_NATIVE_WEBVIEW:
        _schedule_idle_shutdown()
    return jsonify({"ok": True})


def _shutdown_runtime_cleanly(my_pid: int) -> None:
    """Dọn sạch tệp khóa phiên và giải phóng luồng nền trước khi thoát tiến trình."""
    _cleanup_instance_file(my_pid)
    try:
        REALTIME_PREFETCH_POOL.shutdown(wait=False, cancel_futures=True)
    except Exception:
        pass


@app.route("/api/app/quit", methods=["POST"])
def api_app_quit():
    """Đóng sạch cửa sổ Desktop (pywebview) hoặc tắt máy chủ nền khi người dùng chọn Thoát (Ctrl+Q)."""
    def _do_quit():
        time.sleep(0.12)
        try:
            if NATIVE_WEBVIEW_WINDOW is not None:
                NATIVE_WEBVIEW_WINDOW.destroy()
                time.sleep(1.2)
        except Exception:
            pass
        _shutdown_runtime_cleanly(os.getpid())
        os._exit(0)
    threading.Thread(target=_do_quit, daemon=True).start()
    return jsonify({"ok": True})


def _parse_version_tuple(ver_str: str) -> Tuple[int, ...]:
    nums = [int(x) for x in re.findall(r"\d+", str(ver_str or ""))]
    while len(nums) < 3:
        nums.append(0)
    return tuple(nums[:4])


def _is_newer_version(latest_str: str, current_str: str) -> bool:
    return _parse_version_tuple(latest_str) > _parse_version_tuple(current_str)


def _pick_best_release_asset(assets: List[Dict[str, Any]]) -> Tuple[str, str, float, bool]:
    """Chọn tệp cài đặt Windows tối ưu nhất từ GitHub Release assets (ưu tiên Setup_RinPDF_Pro_*.exe -> *.exe -> SetupPackage*.zip)."""
    if not isinstance(assets, list):
        return "", "", 0.0, False
    scored: List[Tuple[int, Dict[str, Any]]] = []
    for a in assets:
        nm = str(a.get("name") or "")
        url = str(a.get("browser_download_url") or "")
        low = nm.lower()
        if not nm or not url:
            continue
        if low.endswith(".exe"):
            if "setup_rinpdf" in low or ("rinpdf" in low and "setup" in low):
                scored.append((100, a))
            elif "setup" in low:
                scored.append((90, a))
            else:
                scored.append((70, a))
        elif low.endswith(".zip"):
            if "setuppackage" in low and "rinpdf" in low:
                scored.append((60, a))
            elif "setup" in low:
                scored.append((50, a))
    if not scored:
        return "", "", 0.0, False
    scored.sort(key=lambda x: x[0], reverse=True)
    best = scored[0][1]
    nm = str(best.get("name") or "")
    url = str(best.get("browser_download_url") or "")
    sz_mb = round(float(best.get("size") or 0) / (1024.0 * 1024.0), 2)
    can_auto = (platform.system() == "Windows") and (nm.lower().endswith(".exe") or nm.lower().endswith(".zip"))
    return nm, url, sz_mb, can_auto


def _is_allowed_github_download_url(url: str) -> bool:
    u = (url or "").strip().lower()
    return u.startswith((
        "https://github.com/",
        "https://objects.githubusercontent.com/",
        "https://release-assets.githubusercontent.com/",
        "https://github-releases.githubusercontent.com/",
    ))


def _fetch_latest_github_release(force: bool = False) -> Dict[str, Any]:
    """Kiểm tra phiên bản RinPDF Pro mới nhất từ GitHub Releases (hỗ trợ tự theo chuyển hướng nếu đổi tên repo)."""
    now = time.time()
    if not force:
        with UPDATE_STATE_LOCK:
            if UPDATE_CHECK_CACHE["data"] is not None and (now - float(UPDATE_CHECK_CACHE["checked_at"] or 0.0)) < 180.0:
                return dict(UPDATE_CHECK_CACHE["data"])

    cur_clean = re.sub(r"\s*pro\s*$", "", APP_VERSION, flags=re.I).strip()
    headers = {
        "User-Agent": f"RinPDF/{cur_clean} (+{GITHUB_REPO_URL})",
        "Accept": "application/vnd.github+json",
    }
    candidates = [
        f"https://api.github.com/repos/{GITHUB_OWNER}/{GITHUB_REPO}/releases/latest",
        f"https://api.github.com/repos/{GITHUB_OWNER}/{GITHUB_REPO}/releases?per_page=5",
        f"https://api.github.com/repos/{GITHUB_OWNER}/RinPDF-Pro/releases/latest",
    ]
    release_obj = None
    last_err = ""
    for api_url in candidates:
        try:
            req = urllib.request.Request(api_url, headers=headers)
            with urllib.request.urlopen(req, timeout=10) as resp:
                raw = json.loads(resp.read().decode("utf-8", errors="replace"))
            if isinstance(raw, list):
                valid_list = [r for r in raw if isinstance(r, dict) and not r.get("draft")]
                if valid_list:
                    release_obj = valid_list[0]
                    break
            elif isinstance(raw, dict) and raw.get("tag_name"):
                release_obj = raw
                break
        except urllib.error.HTTPError as he:
            if he.code == 404:
                last_err = "Chưa có bản phát hành (Release) nào trên GitHub."
                continue
            if he.code == 403:
                last_err = "GitHub API tạm giới hạn tần suất kiểm tra (rate limit). Hãy thử lại sau ít phút."
                break
            last_err = f"Lỗi GitHub HTTP {he.code}"
        except Exception as exc:
            last_err = f"Không kết nối được tới GitHub ({exc})"

    if not release_obj:
        return {
            "success": False,
            "has_update": False,
            "current_version": cur_clean,
            "latest_version": cur_clean,
            "repo_url": GITHUB_REPO_URL,
            "release_url": GITHUB_RELEASES_URL,
            "error": last_err or "Không tìm thấy bản phát hành nào trên GitHub.",
        }

    tag_name = str(release_obj.get("tag_name") or "").strip()
    latest_clean = tag_name.lstrip("vV").strip() or cur_clean
    rel_name = str(release_obj.get("name") or f"RinPDF Pro v{latest_clean}").strip()
    rel_body = str(release_obj.get("body") or "").strip()
    rel_url = str(release_obj.get("html_url") or GITHUB_RELEASES_URL).strip()
    pub_raw = str(release_obj.get("published_at") or "").strip()
    pub_fmt = pub_raw[:10] if len(pub_raw) >= 10 else ""
    asset_name, dl_url, asset_mb, can_auto = _pick_best_release_asset(release_obj.get("assets") or [])
    has_upd = _is_newer_version(latest_clean, cur_clean)

    res = {
        "success": True,
        "has_update": has_upd,
        "current_version": cur_clean,
        "latest_version": latest_clean,
        "tag_name": tag_name,
        "release_name": rel_name,
        "release_notes": rel_body[:4000],
        "published_at": pub_fmt,
        "release_url": rel_url,
        "repo_url": GITHUB_REPO_URL,
        "asset_name": asset_name,
        "asset_size_mb": asset_mb,
        "download_url": dl_url,
        "can_auto_install": bool(can_auto and dl_url),
        "message": (
            f"Đã có bản cập nhật mới RinPDF Pro v{latest_clean}!"
            if has_upd
            else f"Bạn đang sử dụng phiên bản mới nhất (RinPDF Pro v{cur_clean})."
        ),
    }
    with UPDATE_STATE_LOCK:
        UPDATE_CHECK_CACHE["checked_at"] = now
        UPDATE_CHECK_CACHE["data"] = dict(res)
    return res


def _download_update_worker(download_url: str, asset_name: str, version_str: str) -> None:
    upd_dir = TEMP_WORK_DIR / "updates"
    upd_dir.mkdir(parents=True, exist_ok=True)
    safe_nm = safe_filename(asset_name or f"Setup_RinPDF_Pro_v{version_str}.exe")
    dst_file = upd_dir / safe_nm
    part_file = upd_dir / (safe_nm + ".part")
    try:
        req = urllib.request.Request(download_url, headers={"User-Agent": f"RinPDF/{APP_VERSION}"})
        with urllib.request.urlopen(req, timeout=45) as resp:
            total_bytes = _safe_int(resp.headers.get("Content-Length"), 0)
            total_mb = round(total_bytes / (1024.0 * 1024.0), 2) if total_bytes > 0 else 0.0
            got = 0
            with open(part_file, "wb") as wf:
                while True:
                    chunk = resp.read(65536)
                    if not chunk:
                        break
                    wf.write(chunk)
                    got += len(chunk)
                    pct = min(99, int(got * 100 / total_bytes)) if total_bytes > 0 else 50
                    with UPDATE_STATE_LOCK:
                        UPDATE_DOWNLOAD_STATE["percent"] = pct
                        UPDATE_DOWNLOAD_STATE["downloaded_mb"] = round(got / (1024.0 * 1024.0), 2)
                        UPDATE_DOWNLOAD_STATE["total_mb"] = total_mb
        os.replace(str(part_file), str(dst_file))

        final_exe = dst_file
        if dst_file.suffix.lower() == ".zip":
            ext_dir = upd_dir / f"extract_{uuid.uuid4().hex[:8]}"
            ext_dir.mkdir(parents=True, exist_ok=True)
            with zipfile.ZipFile(dst_file, "r") as zf:
                zf.extractall(ext_dir)
            exes = sorted(ext_dir.rglob("*.exe"), key=lambda p: ("setup" not in p.name.lower(), p.name.lower()))
            if not exes:
                raise RuntimeError("Gói ZIP tải về không chứa tệp cài đặt setup.exe.")
            final_exe = exes[0]

        with UPDATE_STATE_LOCK:
            UPDATE_DOWNLOAD_STATE.update({
                "status": "ready",
                "percent": 100,
                "downloaded_mb": round(dst_file.stat().st_size / (1024.0 * 1024.0), 2),
                "total_mb": round(dst_file.stat().st_size / (1024.0 * 1024.0), 2),
                "file_path": str(final_exe),
                "error": "",
            })
    except Exception as exc:
        part_file.unlink(missing_ok=True)
        with UPDATE_STATE_LOCK:
            UPDATE_DOWNLOAD_STATE.update({
                "status": "error",
                "error": f"Không thể tải bản cập nhật: {exc}",
            })


@app.route("/api/app/check_update", methods=["GET"])
def api_app_check_update():
    force = request.args.get("force", "0") == "1"
    return jsonify(_fetch_latest_github_release(force=force))


@app.route("/api/app/download_update", methods=["POST"])
def api_app_download_update():
    data = request.get_json(silent=True) or {}
    dl_url = str(data.get("download_url") or "").strip()
    asset_name = str(data.get("asset_name") or "").strip()
    ver_str = str(data.get("version") or "").strip()
    if not dl_url or not _is_allowed_github_download_url(dl_url):
        return jsonify({"success": False, "error": "Đường dẫn tải bản cập nhật không hợp lệ (chỉ chấp nhận GitHub chính thức)."}), 400
    with UPDATE_STATE_LOCK:
        if UPDATE_DOWNLOAD_STATE.get("status") == "downloading":
            return jsonify({"success": True, "already_downloading": True})
        UPDATE_DOWNLOAD_STATE.update({
            "status": "downloading",
            "percent": 1,
            "downloaded_mb": 0.0,
            "total_mb": 0.0,
            "asset_name": asset_name,
            "version": ver_str,
            "file_path": "",
            "error": "",
        })
    threading.Thread(target=_download_update_worker, args=(dl_url, asset_name, ver_str), daemon=True).start()
    return jsonify({"success": True})


@app.route("/api/app/update_progress", methods=["GET"])
def api_app_update_progress():
    with UPDATE_STATE_LOCK:
        return jsonify(dict(UPDATE_DOWNLOAD_STATE))


@app.route("/api/app/install_update", methods=["POST"])
def api_app_install_update():
    if platform.system() != "Windows":
        return jsonify({"success": False, "error": "Tự động chạy trình cài đặt .exe chỉ hỗ trợ trên Windows."}), 400
    data = request.get_json(silent=True) or {}
    silent_mode = bool(data.get("silent", True))
    with UPDATE_STATE_LOCK:
        fp = str(UPDATE_DOWNLOAD_STATE.get("file_path") or "")
    if not fp or not os.path.exists(fp):
        return jsonify({"success": False, "error": "Chưa tìm thấy tệp cài đặt đã tải về. Hãy bấm tải bản cập nhật trước!"}), 400
    inst_p = Path(fp)
    params = "/SILENT /CLOSEAPPLICATIONS /SP-" if silent_mode else "/CLOSEAPPLICATIONS"
    try:
        ret = ctypes.windll.shell32.ShellExecuteW(None, "runas", str(inst_p), params, str(inst_p.parent), 1)
        if int(ret) <= 32:
            with UPDATE_STATE_LOCK:
                UPDATE_DOWNLOAD_STATE["status"] = "ready"
            return jsonify({"success": False, "error": "Bạn đã hủy xác nhận quyền quản trị Windows (UAC). Bấm lại nút Cài đặt khi sẵn sàng."})
    except Exception as exc:
        return jsonify({"success": False, "error": f"Không khởi chạy được bộ cài đặt: {exc}"}), 500

    with UPDATE_STATE_LOCK:
        UPDATE_DOWNLOAD_STATE["status"] = "installing"

    def _delayed_exit_for_installer():
        time.sleep(0.85)
        try:
            if NATIVE_WEBVIEW_WINDOW is not None:
                NATIVE_WEBVIEW_WINDOW.destroy()
                time.sleep(0.6)
        except Exception:
            pass
        _shutdown_runtime_cleanly(os.getpid())
        os._exit(0)

    threading.Thread(target=_delayed_exit_for_installer, daemon=True).start()
    return jsonify({"success": True, "message": "Đang khởi chạy trình cài đặt RinPDF Pro phiên bản mới — ứng dụng sẽ tự đóng và mở lại sau khi cập nhật xong!"})


@app.route("/api/win/pdf_assoc/status", methods=["GET"])
def api_win_pdf_assoc_status():
    return jsonify(check_windows_pdf_association_status())


@app.route("/api/win/pdf_assoc/register", methods=["POST"])
def api_win_pdf_assoc_register():
    data = request.get_json(silent=True) or {}
    install_local = bool(data.get("install_to_local", False))
    create_sc = bool(data.get("create_shortcuts", True))
    open_win_set = bool(data.get("open_settings", False))
    res = register_windows_pdf_association(install_to_local=install_local, create_shortcuts=create_sc, try_hklm=True)
    if res.get("success") and open_win_set:
        open_windows_default_apps_settings(prefer_machine=res.get("wrote_hklm", False))
    return jsonify(res)


@app.route("/api/win/pdf_assoc/register_admin", methods=["POST"])
def api_win_pdf_assoc_register_admin():
    data = request.get_json(silent=True) or {}
    install_local = bool(data.get("install_to_local", True))
    open_win_set = bool(data.get("open_settings", True))
    return jsonify(elevate_and_register_hklm(install_to_local=install_local, open_settings=open_win_set))


@app.route("/api/win/pdf_assoc/unregister", methods=["POST"])
def api_win_pdf_assoc_unregister():
    return jsonify(unregister_windows_pdf_association())


@app.route("/api/win/pdf_assoc/open_settings", methods=["POST"])
def api_win_pdf_assoc_open_settings():
    ok = open_windows_default_apps_settings()
    return jsonify({"success": ok})


@app.route("/api/win/make_inno_script", methods=["POST"])
def api_win_make_inno_script():
    try:
        out_p = unique_output_path("RinPDF_Setup.iss")
        generate_inno_setup_script(out_p)
        res = register_result(out_p)
        res["message"] = "Đã tạo tệp kịch bản bộ cài đặt chuẩn Windows (RinPDF_Setup.iss)!"
        return jsonify(res)
    except Exception as e:
        return jsonify({"success": False, "error": str(e)}), 500


@app.route("/api/win/choose_open_files", methods=["POST"])
def api_win_choose_open_files():
    if platform.system() != "Windows":
        return jsonify({"success": False, "fallback": True})
    paths = _choose_windows_open_files()
    if paths is None:
        return jsonify({"success": False, "fallback": True})
    if not paths:
        return jsonify({"success": False, "cancelled": True})
    return jsonify({"success": True, "paths": paths})


@app.route("/api/ai/test_key", methods=["POST"])
def api_ai_test_key():
    """Kiểm tra trực tiếp Gemini API Key, tự nhận diện gói Free AI Studio hay Paid Tier và tự dò tìm Model mạnh nhất chạy ổn định trên Key."""
    if not HAS_GENAI:
        return jsonify({"success": False, "error": "Chưa cài thư viện google-genai (chạy: pip install -U google-genai)."}), 400
    data = request.get_json(silent=True) or {}
    key = (data.get("api_key") or get_active_gemini_api_key()).strip()
    if not key:
        return jsonify({"success": False, "need_api_key": True, "error": "Vui lòng dán Gemini API Key của bạn vào ô nhập trước khi kiểm tra!"}), 400
    test_model = (data.get("model") or CONFIG.get("gemini_model") or DEFAULT_GEMINI_MODEL).strip()
    auto_probe = bool(data.get("auto_probe", False))
    try:
        client = genai.Client(api_key=key)
        avail_models: List[str] = []
        try:
            for m in client.models.list():
                mid = (getattr(m, "name", "") or "").replace("models/", "")
                if mid.startswith("gemini-") and not any(x in mid for x in ("tts", "live", "transcribe", "embedding", "aqa", "imagen", "veo", "nano", "omni", "image")):
                    avail_models.append(mid)
        except Exception:
            pass
        avail_sorted = sorted(set(avail_models), reverse=True)[:24]

        def _probe_one(mid: str) -> Tuple[bool, float, str]:
            cfg = _build_genai_config(mid, as_json=False, thinking_level="low")
            t0 = time.time()
            try:
                resp = client.models.generate_content(model=mid, contents=["Trả lời đúng 1 chữ: OK"], config=cfg)
                return True, round(time.time() - t0, 2), (resp.text or "OK").strip()[:40]
            except Exception as ex:
                return False, round(time.time() - t0, 2), str(ex)[:260]

        if not auto_probe:
            ok, elapsed, detail = _probe_one(test_model)
            if ok:
                plan_det = "paid" if test_model.startswith("gemini-4") else "free"
                return jsonify({
                    "success": True,
                    "tested_model": test_model,
                    "recommended_model": test_model,
                    "detected_tier": plan_det,
                    "latency_sec": elapsed,
                    "key_masked": _mask_api_key(key),
                    "available_models": avail_sorted,
                    "message": f"Kết nối thành công tới {test_model} ({elapsed}s) — Sẵn sàng sử dụng!"
                })

            # Nếu model đang chọn bị lỗi 429 quota/billing (VD: chọn Gemini 4 trên Key Free) -> Tự dò luôn model Free mạnh nhất cho người dùng!
            rec_model, rec_lat = None, 0.0
            if _is_quota_zero_or_unavailable(detail):
                for cand in ("gemini-3.8-flash", "gemini-3.7-flash", "gemini-3.6-flash", "gemini-3.5-flash", "gemini-3.5-flash-lite", "gemini-2.5-flash"):
                    if cand == test_model:
                        continue
                    c_ok, c_lat, _ = _probe_one(cand)
                    if c_ok:
                        rec_model, rec_lat = cand, c_lat
                        break
            hint_msg = (
                f"Model '{test_model}' yêu cầu gói Trả phí (Paid Tier / Billing) trên Google AI Studio. "
                + (f"Hệ thống đã tự kiểm tra và xác nhận model MẠNH NHẤT chạy miễn phí tốt trên Key của bạn là '{rec_model}' ({rec_lat}s)!" if rec_model else "Hãy chọn nhóm model Gói Miễn Phí (gemini-3.8-flash / 3.7-flash / 3.5-flash-lite).")
            ) if _is_quota_zero_or_unavailable(detail) else f"Model '{test_model}' báo lỗi trên API Key này: {detail}"

            return jsonify({
                "success": False,
                "tested_model": test_model,
                "recommended_model": rec_model,
                "recommended_latency": rec_lat,
                "detected_tier": "free" if rec_model else "unknown",
                "key_masked": _mask_api_key(key),
                "available_models": avail_sorted,
                "error": hint_msg
            })

        # Chế độ Tự dò Model mạnh nhất (thử từ mạnh nhất Paid -> Free, dừng ở model đầu tiên chạy OK!)
        probe_order = ["gemini-4-neon", "gemini-4-hydrogen", "gemini-3.8-flash", "gemini-3.7-flash", "gemini-3.6-flash", "gemini-3.5-flash", "gemini-3.5-flash-lite", "gemini-2.5-flash"]
        for cand in probe_order:
            ok, elapsed, _ = _probe_one(cand)
            if ok:
                plan_det = "paid" if cand.startswith("gemini-4") else "free"
                fast_rec = "gemini-4-hydrogen" if plan_det == "paid" else ("gemini-3.7-flash" if cand != "gemini-3.5-flash-lite" else "gemini-3.5-flash-lite")
                return jsonify({
                    "success": True,
                    "tested_model": cand,
                    "recommended_model": cand,
                    "recommended_fast_model": fast_rec,
                    "detected_tier": plan_det,
                    "latency_sec": elapsed,
                    "key_masked": _mask_api_key(key),
                    "available_models": avail_sorted,
                    "message": f"Đã tự động tìm thấy model MẠNH NHẤT cho API Key ({'Gói Paid Pro' if plan_det=='paid' else 'Gói Miễn Phí AI Studio'}): {cand} ({elapsed}s)!"
                })
        return jsonify({
            "success": False,
            "key_masked": _mask_api_key(key),
            "available_models": avail_sorted,
            "error": "Không có model nào phản hồi OK trên API Key này (có thể đã chạm giới hạn lượt/phút hoặc Key không hợp lệ)."
        })
    except Exception as e:
        return jsonify({"success": False, "error": f"Lỗi xác thực API Key: {e}"}), 400


@app.route("/api/win/choose_save_path", methods=["POST"])
def api_win_choose_save_path():
    data = request.get_json(silent=True) or {}
    doc_id = data.get("doc_id", "")
    info = OPEN_DOCS.get(doc_id) or {}
    orig_p = info.get("orig_disk_path") or ""
    default_dir = str(Path(orig_p).parent) if (orig_p and os.path.exists(str(Path(orig_p).parent))) else str(get_output_dir())
    default_name = data.get("default_name") or info.get("filename") or "RinPDF_Edited.pdf"
    chosen = _choose_windows_save_path(default_dir, default_name)
    if not chosen:
        return jsonify({"success": False, "cancelled": True})
    if not chosen.lower().endswith(".pdf"):
        chosen += ".pdf"
    return jsonify({"success": True, "path": chosen})


@app.route("/api/win/sign/status", methods=["GET"])
def api_win_sign_status():
    quick_poll = request.args.get("poll", "0") == "1"
    force_refresh = request.args.get("force", "0") == "1"
    return jsonify(_detect_token_drivers_and_vgca(quick_poll=quick_poll, force_refresh=force_refresh))


@app.route("/api/win/sign/fix_env", methods=["POST"])
def api_win_sign_fix_env():
    if platform.system() != "Windows":
        return jsonify({"success": False, "error": "Chỉ áp dụng trên hệ điều hành Windows."}), 400
    fix_bat = TEMP_WORK_DIR / "RinPDF_Fix_KySo_Env.bat"
    fix_bat.write_text(
        "@echo off\r\n"
        "chcp 65001 >nul\r\n"
        "sc config SCardSvr start= auto >nul 2>&1\r\n"
        "net start SCardSvr >nul 2>&1\r\n"
        "sc config ScDeviceEnum start= auto >nul 2>&1\r\n"
        "net start ScDeviceEnum >nul 2>&1\r\n"
        "sc config CertPropSvc start= auto >nul 2>&1\r\n"
        "net start CertPropSvc >nul 2>&1\r\n"
        'reg add "HKLM\\SOFTWARE\\Microsoft\\.NETFramework\\v4.0.30319" /v "SchUseStrongCrypto" /t REG_DWORD /d 1 /f >nul 2>&1\r\n'
        'reg add "HKLM\\SOFTWARE\\Wow6432Node\\Microsoft\\.NETFramework\\v4.0.30319" /v "SchUseStrongCrypto" /t REG_DWORD /d 1 /f >nul 2>&1\r\n'
        'reg add "HKCU\\Software\\Microsoft\\Windows\\CurrentVersion\\Internet Settings\\ZoneMap\\Domains\\dongnai.gov.vn" /v "https" /t REG_DWORD /d 2 /f >nul 2>&1\r\n'
        'reg add "HKCU\\Software\\Microsoft\\Windows\\CurrentVersion\\Internet Settings\\ZoneMap\\Domains\\ca.gov.vn" /v "https" /t REG_DWORD /d 2 /f >nul 2>&1\r\n'
        'reg add "HKLM\\SOFTWARE\\Policies\\Google\\Chrome\\InsecurePrivateNetworkRequestsAllowedForUrls" /v "1" /t REG_SZ /d "https://dnis.dongnai.gov.vn" /f >nul 2>&1\r\n'
        'reg add "HKLM\\SOFTWARE\\Policies\\Google\\Chrome\\LocalNetworkAccessAllowedForUrls" /v "1" /t REG_SZ /d "https://dnis.dongnai.gov.vn" /f >nul 2>&1\r\n'
        'reg add "HKLM\\SOFTWARE\\Policies\\Microsoft\\Edge\\InsecurePrivateNetworkRequestsAllowedForUrls" /v "1" /t REG_SZ /d "https://dnis.dongnai.gov.vn" /f >nul 2>&1\r\n'
        'reg add "HKLM\\SOFTWARE\\Policies\\Microsoft\\Edge\\LocalNetworkAccessAllowedForUrls" /v "1" /t REG_SZ /d "https://dnis.dongnai.gov.vn" /f >nul 2>&1\r\n'
        "exit /b 0\r\n",
        encoding="utf-8"
    )
    try:
        ret = ctypes.windll.shell32.ShellExecuteW(None, "runas", str(fix_bat), "", str(TEMP_WORK_DIR), 0)
        if int(ret) <= 32:
            return jsonify({"success": False, "error": "Bạn đã hủy cấp quyền Administrator (UAC)."})
        return jsonify({"success": True, "message": "Đã kích hoạt dịch vụ Smart Card (SCardSvr), bật TLS 1.2, thêm Trusted Sites & gỡ chặn Localhost cho VGCA / DNIS Đồng Nai!"})
    except Exception as e:
        return jsonify({"success": False, "error": str(e)}), 500


@app.route("/api/win/sign/run_installer", methods=["POST"])
def api_win_sign_run_installer():
    if platform.system() != "Windows":
        return jsonify({"success": False, "error": "Bộ cài Driver Token chỉ chạy trên Windows."}), 400
    inst_dir = get_output_dir() / "BoCai_KySo_Token"
    inst_dir.mkdir(parents=True, exist_ok=True)
    bat_p = inst_dir / "Tool_CaiDat_KySo_Token_VGCA.bat"
    bat_p.write_text(KYSO_INSTALLER_BAT, encoding="utf-8")
    try:
        ret = ctypes.windll.shell32.ShellExecuteW(None, "runas", str(bat_p), "", str(inst_dir), 1)
        if int(ret) <= 32:
            return jsonify({"success": False, "error": "Bạn đã hủy cấp quyền Admin khi chạy bộ cài Driver."})
        return jsonify({"success": True, "path": str(bat_p), "message": f"Đã khởi chạy Bộ cài Driver Ký số VGCA / USB Token One-Click tại {inst_dir}!"})
    except Exception as e:
        return jsonify({"success": False, "error": str(e)}), 500


@app.route("/api/win/sign/export_installer", methods=["POST"])
def api_win_sign_export_installer():
    try:
        out_p = unique_output_path("Tool_CaiDat_KySo_Token_VGCA.bat")
        out_p.write_text(KYSO_INSTALLER_BAT, encoding="utf-8")
        res = register_result(out_p)
        res["message"] = "Đã xuất tệp Tool_CaiDat_KySo_Token_VGCA.bat!"
        return jsonify(res)
    except Exception as e:
        return jsonify({"success": False, "error": str(e)}), 500


@app.route("/api/win/sign/launch_vgca", methods=["POST"])
def api_win_sign_launch_vgca():
    if platform.system() != "Windows":
        return jsonify({"success": False, "error": "Chỉ hỗ trợ trên Windows."}), 400
    st = _detect_token_drivers_and_vgca()
    if st.get("vgca_exe") and os.path.exists(st["vgca_exe"]):
        try:
            subprocess.Popen([st["vgca_exe"]])
            return jsonify({"success": True, "message": "Đã khởi chạy dịch vụ VGCA Sign Service! Đợi biểu tượng VGCA hiện ở khay đồng hồ rồi bấm Ký số."})
        except Exception as e:
            return jsonify({"success": False, "error": str(e)}), 500
    return jsonify({"success": False, "error": "Chưa tìm thấy VGCA Sign Service trên máy. Hãy bấm 'Chạy bộ cài Driver Token / VGCA (One-Click)' để tải & cài đặt ngay!"})


@app.route("/api/doc/<doc_id>/sign_token", methods=["POST"])
def api_doc_sign_token(doc_id):
    info = OPEN_DOCS.get(doc_id)
    if not info or not os.path.exists(info["path"]):
        return jsonify({"success": False, "error": "Phiên tài liệu không tồn tại."}), 404
    thumbprint = (request.form.get("thumbprint") or "").strip()
    signer_cn = (request.form.get("signer_cn") or "Người ký số").strip()
    issuer_cn = (request.form.get("issuer_cn") or "VGCA / USB Token").strip()
    reason = (request.form.get("reason") or "Ký duyệt văn bản điện tử").strip()
    location = (request.form.get("location") or "TP. Đồng Nai").strip()
    sig_style = (request.form.get("sig_style") or "vgca_pheduyet").strip()
    token_pin = (request.form.get("token_pin") or "").strip()
    page_idx = int(request.form.get("page_idx", 0) or 0)
    pos_preset = (request.form.get("position") or "bottom_right").strip()
    save_in_place = request.form.get("save_in_place", "false") == "true"

    vis_raw = request.form.get("visibility") or "{}"
    try:
        visibility = json.loads(vis_raw) if vis_raw else {}
    except Exception:
        visibility = {}

    if not thumbprint:
        return jsonify({"success": False, "error": "Vui lòng cắm USB Token và chọn Chứng thư số muốn ký."}), 400

    pos_rects = {
        "bottom_right": (0.56, 0.78, 0.38, 0.13),
        "bottom_left": (0.06, 0.78, 0.38, 0.13),
        "top_right": (0.56, 0.06, 0.38, 0.13),
        "top_left": (0.06, 0.06, 0.38, 0.13),
        "center": (0.31, 0.44, 0.38, 0.13),
    }
    if all(request.form.get(k) not in (None, "") for k in ("rect_x", "rect_y", "rect_w", "rect_h")):
        try:
            rect_norm = (
                float(request.form.get("rect_x")),
                float(request.form.get("rect_y")),
                float(request.form.get("rect_w")),
                float(request.form.get("rect_h")),
            )
        except ValueError:
            rect_norm = pos_rects.get(pos_preset, pos_rects["bottom_right"])
    else:
        rect_norm = pos_rects.get(pos_preset, pos_rects["bottom_right"])

    sig_img_bytes = None
    sig_f = request.files.get("sig_image")
    if sig_f:
        raw_im = sig_f.read()
        if raw_im:
            sig_img_bytes = auto_clean_logo_image(raw_im, sensitivity=38, remove_inner_bg=True, opacity=1.0, auto_trim=True)

    base = os.path.splitext(info["filename"])[0]
    orig_disk = info.get("orig_disk_path") or ""
    if save_in_place and orig_disk and os.path.exists(str(Path(orig_disk).parent)):
        out_path = Path(orig_disk)
    else:
        out_path = unique_output_path(f"{base}_DaKySo.pdf")

    tmp_signed = TEMP_WORK_DIR / f"signed_out_{uuid.uuid4().hex}.pdf"
    ok, msg = _sign_pdf_bytes_with_windows_token(
        Path(info["path"]), tmp_signed, thumbprint, page_idx, rect_norm,
        signer_cn, issuer_cn, reason=reason, location=location,
        sig_style=sig_style, sig_image_bytes=sig_img_bytes,
        visibility=visibility, token_pin=token_pin
    )
    if not ok:
        tmp_signed.unlink(missing_ok=True)
        return jsonify({"success": False, "error": msg}), 400

    try:
        # Hậu kiểm 1 lần nữa trước khi chạm vào tệp gốc hoặc phiên tài liệu đang mở!
        expected_pages = _safe_int(info.get("page_count"), 0)
        if expected_pages <= 0:
            with fitz.open(info["path"]) as _dchk:
                expected_pages = len(_dchk)
        ok_v, v_err = _validate_signed_pdf(tmp_signed, expected_pages, page_idx)
        if not ok_v:
            tmp_signed.unlink(missing_ok=True)
            return jsonify({"success": False, "error": f"Không áp dụng bản ký để tránh hỏng trang PDF: {v_err}"}), 500

        try:
            shutil.copy2(tmp_signed, out_path)
        except PermissionError:
            tmp_signed.unlink(missing_ok=True)
            return jsonify({"success": False, "error": f"Tệp '{out_path.name}' đang bị khóa bởi ứng dụng khác. Hãy bỏ chọn 'Lưu đè trực tiếp' để xuất sang tệp *_DaKySo.pdf mới!"}), 423

        _push_doc_snapshot(doc_id, f"Ký số USB Token ({signer_cn})")
        backup_before = TEMP_WORK_DIR / f"sigbak_{uuid.uuid4().hex}.pdf"
        shutil.copy2(info["path"], backup_before)
        try:
            _safe_replace_file(tmp_signed, info["path"])
            tmp_signed.unlink(missing_ok=True)
            updated_doc, inspect_err = _inspect_doc_session(doc_id, Path(info["path"]), info["filename"])
            if inspect_err or not updated_doc:
                # Khôi phục lập tức bản gốc nếu phiên tài liệu báo lỗi!
                _safe_replace_file(backup_before, info["path"])
                _inspect_doc_session(doc_id, Path(info["path"]), info["filename"])
                return jsonify({"success": False, "error": f"Đã khôi phục tài liệu gốc do lỗi đọc tệp sau ký: {inspect_err}"}), 500
        finally:
            backup_before.unlink(missing_ok=True)

        res = register_result(out_path)
        res["updated_doc"] = updated_doc
        res["message"] = msg
        return jsonify(res)
    except Exception as e:
        tmp_signed.unlink(missing_ok=True)
        return jsonify({"success": False, "error": f"Đã ký số nhưng không ghi được tệp đích: {e}"}), 500


def _pop_startup_pdf() -> str:
    global STARTUP_PDF_PATH
    p = STARTUP_PDF_PATH
    STARTUP_PDF_PATH = None
    return p if (p and os.path.exists(p)) else ""


@app.route("/api/status", methods=["GET"])
def api_status():
    tess_bin = resolve_tesseract_cmd()
    return jsonify({
        "app": APP_NAME,
        "version": APP_VERSION,
        "copyright": COPYRIGHT_TEXT,
        "facebook": FACEBOOK_URL,
        "github_url": GITHUB_REPO_URL,
        "github_releases_url": GITHUB_RELEASES_URL,
        "donate": DONATE_INFO,
        "changelog": APP_CHANGELOG,
        "output_dir": str(get_output_dir()),
        "recent_files": CONFIG.get("recent_files", []),
        "startup_pdf": _pop_startup_pdf(),
        "gemini_model": CONFIG.get("gemini_model", DEFAULT_GEMINI_MODEL),
        "gemini_fast_model": CONFIG.get("gemini_fast_model", DEFAULT_GEMINI_FAST_MODEL),
        "gemini_thinking_level": CONFIG.get("gemini_thinking_level", DEFAULT_GEMINI_THINKING_LEVEL),
        "gemini_plan": CONFIG.get("gemini_plan", "free"),
        "gemini_has_key": bool(get_active_gemini_api_key()),
        "gemini_key_ephemeral": bool(SESSION_GEMINI_API_KEY and not str(CONFIG.get("gemini_api_key") or "").strip()),
        "gemini_key_masked": _mask_api_key(get_active_gemini_api_key()),
        "gemini_is_default_key": False,
        "gemini_catalog": GEMINI_MODEL_CATALOG,
        "last_used_model": LAST_USED_GEMINI_MODEL,
        "ocr_engine": CONFIG.get("ocr_engine", "gemini"),
        "ocr_lang": CONFIG.get("ocr_lang", "vie+eng"),
        "theme": CONFIG.get("theme", "light"),
        "tool_shortcuts": CONFIG.get("tool_shortcuts", {}),
        "tesseract_cmd": tess_bin or CONFIG.get("tesseract_cmd", ""),
        "telemetry": {
            "cache_pages": len(PAGE_RENDER_CACHE),
            "cache_max": PAGE_CACHE_MAX_SLOTS,
            "open_docs": len(OPEN_DOCS),
            "prefetch_workers": 3,
            "cpu_threads": os.cpu_count() or 4,
        },
        "engines": {
            "pymupdf": True,
            "pillow": HAS_PIL,
            "opencv": HAS_CV2,
            "python_docx": HAS_PYTHON_DOCX,
            "pdf2docx": HAS_PDF2DOCX,
            "openpyxl": HAS_OPENPYXL,
            "pptx": HAS_PPTX,
            "office_com": HAS_WIN32COM,
            "gemini_ai": has_active_gemini_key(),
            "ocr": bool(HAS_OCR and tess_bin),
            "parallel_ai": HAS_GENAI,
            "scan_search_indexer": bool((HAS_OCR and tess_bin) or HAS_GENAI),
            "page_lru_cache": True,
            "vgca_token_sign": platform.system() == "Windows",
            "native_desktop_window": bool(IS_NATIVE_WEBVIEW or HAS_WEBVIEW),
            "realtime_prefetcher": True,
            "smartcard_hw_watcher": platform.system() == "Windows",
            "inpaint_telea": bool(HAS_CV2 and HAS_NUMPY and HAS_PIL),
            "non_destructive_sig_ap": True,
            "true_redaction_aes256": True,
            "winspool_print_booklet": True,
            "atomic_snapshot_history": True,
            "realtime_gc_optimizer": True
        }
    })


@app.route("/api/settings", methods=["POST"])
def api_settings():
    global SESSION_GEMINI_API_KEY, SESSION_KEY_EPHEMERAL
    data = request.get_json(silent=True) or {}
    if data.get("output_dir", "").strip():
        p = Path(data["output_dir"].strip())
        p.mkdir(parents=True, exist_ok=True)
        CONFIG["output_dir"] = str(p)

    old_key = get_active_gemini_api_key()
    key_changed = False

    if bool(data.get("clear_gemini_key", False)):
        SESSION_GEMINI_API_KEY = ""
        CONFIG["gemini_api_key"] = ""
    elif "gemini_api_key" in data:
        new_key = str(data.get("gemini_api_key") or "").strip()
        ephemeral = bool(data.get("gemini_key_ephemeral", True))
        SESSION_KEY_EPHEMERAL = ephemeral
        if new_key != old_key:
            key_changed = True
        if not new_key:
            SESSION_GEMINI_API_KEY = ""
            CONFIG["gemini_api_key"] = ""
        elif ephemeral:
            # Chỉ lưu trong RAM cho phiên hiện tại — KHÔNG ghi API Key xuống đĩa, tắt app tự xóa sạch!
            SESSION_GEMINI_API_KEY = new_key
            CONFIG["gemini_api_key"] = ""
        else:
            SESSION_GEMINI_API_KEY = new_key
            CONFIG["gemini_api_key"] = new_key

    if data.get("gemini_model", "").strip():
        CONFIG["gemini_model"] = data["gemini_model"].strip()
    if data.get("gemini_fast_model", "").strip():
        CONFIG["gemini_fast_model"] = data["gemini_fast_model"].strip()
    if data.get("gemini_thinking_level") in ("low", "medium", "high", "xhigh"):
        CONFIG["gemini_thinking_level"] = data["gemini_thinking_level"]
    if data.get("gemini_plan") in ("free", "paid"):
        CONFIG["gemini_plan"] = data["gemini_plan"]
    elif data.get("gemini_model", "").strip():
        CONFIG["gemini_plan"] = "paid" if data["gemini_model"].strip().startswith("gemini-4") else "free"

    # Tự động nhận diện gói Paid (Billing) vs Free khi người dùng nhập/đổi API Key!
    auto_tier_info = None
    active_k = get_active_gemini_api_key()
    if active_k and (key_changed or bool(data.get("auto_detect_tier", False))):
        auto_tier_info = _auto_detect_gemini_key_tier(active_k)
        if auto_tier_info.get("detected"):
            det_plan = auto_tier_info["plan"]
            CONFIG["gemini_plan"] = det_plan
            if det_plan == "paid":
                if not str(CONFIG.get("gemini_model", "")).startswith("gemini-4"):
                    CONFIG["gemini_model"] = auto_tier_info["model"]
                if not str(CONFIG.get("gemini_fast_model", "")).startswith("gemini-4"):
                    CONFIG["gemini_fast_model"] = auto_tier_info["fast_model"]
            else:
                if str(CONFIG.get("gemini_model", "")).startswith("gemini-4"):
                    CONFIG["gemini_model"] = auto_tier_info["model"]
                if str(CONFIG.get("gemini_fast_model", "")).startswith("gemini-4"):
                    CONFIG["gemini_fast_model"] = auto_tier_info["fast_model"]

    if "tesseract_cmd" in data:
        CONFIG["tesseract_cmd"] = str(data["tesseract_cmd"] or "").strip()
    if data.get("ocr_engine") in ("gemini", "tesseract"):
        CONFIG["ocr_engine"] = data["ocr_engine"]
    if data.get("ocr_lang"):
        CONFIG["ocr_lang"] = str(data["ocr_lang"])
    if data.get("theme") in ("dark", "light"):
        CONFIG["theme"] = data["theme"]
    if isinstance(data.get("tool_shortcuts"), dict):
        ts = dict(CONFIG.get("tool_shortcuts") or {})
        ts.update({k: str(v).strip() for k, v in data["tool_shortcuts"].items() if str(v).strip()})
        CONFIG["tool_shortcuts"] = ts
    save_config(CONFIG)
    return jsonify({
        "success": True,
        "gemini_has_key": bool(active_k),
        "gemini_key_ephemeral": bool(SESSION_GEMINI_API_KEY and not str(CONFIG.get("gemini_api_key") or "").strip()),
        "gemini_plan": CONFIG.get("gemini_plan", "free"),
        "gemini_model": CONFIG.get("gemini_model", DEFAULT_GEMINI_MODEL),
        "gemini_fast_model": CONFIG.get("gemini_fast_model", DEFAULT_GEMINI_FAST_MODEL),
        "auto_tier_message": (auto_tier_info or {}).get("message", "")
    })


@app.route("/api/open_folder", methods=["POST"])
def api_open_folder():
    data = request.get_json(silent=True) or {}
    p = Path(data.get("path") or str(get_output_dir()))
    try:
        if platform.system() == "Windows":
            if p.is_file():
                subprocess.Popen(["explorer", "/select,", str(p)])
            else:
                os.startfile(str(p if p.exists() else get_output_dir()))
        elif platform.system() == "Darwin":
            subprocess.Popen(["open", str(p.parent if p.is_file() else p)])
        else:
            subprocess.Popen(["xdg-open", str(p.parent if p.is_file() else p)])
        return jsonify({"success": True})
    except Exception as e:
        return jsonify({"success": False, "error": str(e)}), 500


@app.route("/api/download/<file_id>", methods=["GET"])
def api_download(file_id):
    info = RESULT_FILES.get(file_id)
    if not info or not os.path.exists(info["path"]):
        return jsonify({"error": "Tệp không tồn tại."}), 404
    return send_file(info["path"], as_attachment=True, download_name=info["filename"])


@app.route("/api/doc/new_blank", methods=["POST"])
def api_doc_new_blank():
    doc_id = uuid.uuid4().hex
    tmp_path = TEMP_WORK_DIR / f"doc_{doc_id}.pdf"
    doc = fitz.open()
    doc.new_page(width=595.28, height=841.89)
    doc.save(tmp_path)
    doc.close()
    info, _ = _inspect_doc_session(doc_id, tmp_path, "Tai_lieu_moi.pdf")
    return jsonify(info)


@app.route("/api/doc/open", methods=["POST"])
def api_doc_open():
    f = request.files.get("file")
    if not f:
        return jsonify({"success": False, "error": "Vui lòng chọn tệp PDF."}), 400
    doc_id = uuid.uuid4().hex
    orig_name = safe_filename(f.filename or "document.pdf")
    tmp_path = TEMP_WORK_DIR / f"doc_{doc_id}.pdf"
    f.save(tmp_path)
    try:
        info, err = _inspect_doc_session(doc_id, tmp_path, orig_name)
        if err:
            return jsonify({"success": False, "error": err}), 400
        return jsonify(info)
    except Exception as e:
        return jsonify({"success": False, "error": f"Không thể mở PDF: {e}"}), 500


@app.route("/api/doc/open_path", methods=["POST"])
def api_doc_open_path():
    data = request.get_json(silent=True) or {}
    raw_path = (data.get("path") or "").strip()
    if not raw_path or not os.path.exists(raw_path):
        return jsonify({"success": False, "error": "Không tìm thấy tệp PDF tại đường dẫn đã lưu."}), 404
    doc_id = uuid.uuid4().hex
    orig_name = os.path.basename(raw_path)
    tmp_path = TEMP_WORK_DIR / f"doc_{doc_id}.pdf"
    shutil.copy2(raw_path, tmp_path)
    try:
        info, err = _inspect_doc_session(doc_id, tmp_path, orig_name, orig_disk_path=raw_path)
        if err:
            return jsonify({"success": False, "error": err}), 400
        add_recent_file(raw_path)
        return jsonify(info)
    except Exception as e:
        return jsonify({"success": False, "error": str(e)}), 500


def _bg_prefetch_page(doc_id: str, pdf_path: str, page_idx: int, dpi: int, mtime_ns: int) -> None:
    ckey = (doc_id, page_idx, dpi, mtime_ns)
    try:
        with PAGE_CACHE_LOCK:
            if ckey in PAGE_RENDER_CACHE:
                return
        if not os.path.exists(pdf_path):
            return
        with DOC_IO_LOCK:
            if os.stat(pdf_path).st_mtime_ns != mtime_ns:
                return
            with fitz.open(pdf_path) as doc:
                if page_idx < 0 or page_idx >= len(doc):
                    return
                png_bytes = doc[page_idx].get_pixmap(dpi=dpi, alpha=False).tobytes("png")
        with PAGE_CACHE_LOCK:
            PAGE_RENDER_CACHE[ckey] = png_bytes
            while len(PAGE_RENDER_CACHE) > PAGE_CACHE_MAX_SLOTS:
                PAGE_RENDER_CACHE.popitem(last=False)
    except Exception:
        pass
    finally:
        with PREFETCH_LOCK:
            PREFETCH_INFLIGHT.discard(ckey)


def _schedule_page_prefetch(doc_id: str, pdf_path: str, cur_idx: int, total_pages: int, dpi: int, mtime_ns: int) -> None:
    if dpi < 95:
        return  # Chỉ prefetch trang đọc chính, không tốn CPU cho thumbnail nhỏ
    for nxt in (cur_idx + 1, cur_idx + 2):
        if 0 <= nxt < total_pages:
            ckey = (doc_id, nxt, dpi, mtime_ns)
            with PAGE_CACHE_LOCK:
                if ckey in PAGE_RENDER_CACHE:
                    continue
            with PREFETCH_LOCK:
                if ckey in PREFETCH_INFLIGHT or len(PREFETCH_INFLIGHT) >= 8:
                    continue
                PREFETCH_INFLIGHT.add(ckey)
            try:
                REALTIME_PREFETCH_POOL.submit(_bg_prefetch_page, doc_id, pdf_path, nxt, dpi, mtime_ns)
            except Exception:
                with PREFETCH_LOCK:
                    PREFETCH_INFLIGHT.discard(ckey)


@app.route("/api/doc/<doc_id>/page/<int:page_idx>", methods=["GET"])
def api_doc_render_page(doc_id, page_idx):
    info = OPEN_DOCS.get(doc_id)
    if not info or not os.path.exists(info["path"]):
        return jsonify({"error": "Phiên tài liệu không tồn tại."}), 404
    dpi = min(max(_safe_int(request.args.get("dpi", 150), 150), 48), 260)
    pdf_path = info["path"]
    try:
        mtime_ns = os.stat(pdf_path).st_mtime_ns
        ckey = (doc_id, page_idx, dpi, mtime_ns)

        # Kiểm tra bộ đệm RAM KHÔNG giữ DOC_IO_LOCK và KHÔNG gọi _schedule_page_prefetch bên trong PAGE_CACHE_LOCK (chống Deadlock 100%!)
        cached = None
        with PAGE_CACHE_LOCK:
            cached = PAGE_RENDER_CACHE.get(ckey)
            if cached is not None:
                PAGE_RENDER_CACHE.move_to_end(ckey)

        if cached is not None:
            total_p = info.get("page_count") or 0
            if total_p > page_idx + 1:
                _schedule_page_prefetch(doc_id, pdf_path, page_idx, total_p, dpi, mtime_ns)
            return Response(cached, mimetype="image/png", headers={"Cache-Control": "no-store"})

        with DOC_IO_LOCK:
            if not os.path.exists(pdf_path):
                return jsonify({"error": "Phiên tài liệu không tồn tại."}), 404
            mtime_ns = os.stat(pdf_path).st_mtime_ns
            ckey = (doc_id, page_idx, dpi, mtime_ns)
            with fitz.open(pdf_path) as doc:
                total_p = len(doc)
                info["page_count"] = total_p
                if page_idx < 0 or page_idx >= total_p:
                    return jsonify({"error": "Trang không hợp lệ."}), 400
                pix = doc[page_idx].get_pixmap(dpi=dpi, alpha=False)
                png_bytes = pix.tobytes("png")

        with PAGE_CACHE_LOCK:
            PAGE_RENDER_CACHE[ckey] = png_bytes
            while len(PAGE_RENDER_CACHE) > PAGE_CACHE_MAX_SLOTS:
                PAGE_RENDER_CACHE.popitem(last=False)

        if total_p > page_idx + 1:
            _schedule_page_prefetch(doc_id, pdf_path, page_idx, total_p, dpi, mtime_ns)
        return Response(png_bytes, mimetype="image/png", headers={"Cache-Control": "no-store"})
    except Exception as e:
        return jsonify({"error": str(e)}), 500


@app.route("/api/system/gc_cleanup", methods=["POST"])
def api_system_gc_cleanup():
    """Tối ưu RAM & giải phóng bộ nhớ đệm trang + OCR cache ngay lập tức (Động cơ Realtime GC Optimizer)."""
    import gc
    with PAGE_CACHE_LOCK:
        cleared_pages = len(PAGE_RENDER_CACHE)
        PAGE_RENDER_CACHE.clear()
    with OCR_SEARCH_LOCK:
        cleared_ocr = sum(len(v) for v in OCR_SEARCH_CACHE.values())
        OCR_SEARCH_CACHE.clear()
    gc.collect()
    return jsonify({
        "success": True,
        "cleared_pages": cleared_pages,
        "cleared_ocr": cleared_ocr,
        "message": f"Đã giải phóng {cleared_pages} trang đệm RAM & {cleared_ocr} chỉ mục OCR — hệ thống nhẹ mượt tối đa!"
    })


@app.route("/api/doc/<doc_id>/close", methods=["POST"])
def api_doc_close(doc_id):
    """Giải phóng bộ nhớ đệm, tệp PDF tạm & lịch sử snapshot khi người dùng đóng tab tài liệu."""
    info = OPEN_DOCS.pop(doc_id, None)
    _invalidate_doc_caches(doc_id)
    with DOC_HISTORY_LOCK:
        hist = DOC_HISTORY.pop(doc_id, None)
        if hist:
            for bucket in ("undo", "redo"):
                for item in hist.get(bucket) or []:
                    Path(item.get("path", "")).unlink(missing_ok=True)
    if info and info.get("path"):
        try:
            p = Path(info["path"])
            if TEMP_WORK_DIR in p.parents:
                p.unlink(missing_ok=True)
        except Exception:
            pass
    return jsonify({"success": True})


@app.route("/api/doc/<doc_id>/raw", methods=["GET"])
def api_doc_raw(doc_id):
    info = OPEN_DOCS.get(doc_id)
    if not info or not os.path.exists(info["path"]):
        return jsonify({"error": "Không tìm thấy tài liệu."}), 404
    return send_file(info["path"], mimetype="application/pdf")


@app.route("/api/doc/<doc_id>/history_undo", methods=["POST"])
def api_doc_history_undo(doc_id):
    """Hoàn tác (Ctrl+Z) cấp tài liệu — khôi phục nguyên trạng tệp PDF trước thao tác vừa thực hiện."""
    info = OPEN_DOCS.get(doc_id)
    if not info or not os.path.exists(info["path"]):
        return jsonify({"success": False, "error": "Phiên tài liệu không tồn tại."}), 404
    with DOC_HISTORY_LOCK:
        hist = DOC_HISTORY.get(doc_id)
        if not hist or not hist.get("undo"):
            return jsonify({"success": False, "empty": True, "error": "Không còn thao tác nào để hoàn tác."})
        snap = hist["undo"].pop()
        redo_path = TEMP_WORK_DIR / f"redo_{doc_id}_{uuid.uuid4().hex}.pdf"
        shutil.copy2(info["path"], redo_path)
        hist["redo"].append({"path": str(redo_path), "label": snap["label"]})
    try:
        _safe_replace_file(snap["path"], info["path"])
        Path(snap["path"]).unlink(missing_ok=True)
        updated, _ = _inspect_doc_session(doc_id, Path(info["path"]), info["filename"])
        updated["message"] = f"Đã hoàn tác: {snap['label']}"
        return jsonify(updated)
    except Exception as e:
        return jsonify({"success": False, "error": f"Lỗi hoàn tác: {e}"}), 500


@app.route("/api/doc/<doc_id>/history_redo", methods=["POST"])
def api_doc_history_redo(doc_id):
    """Làm lại (Ctrl+Y) cấp tài liệu — khôi phục lại thao tác vừa hoàn tác."""
    info = OPEN_DOCS.get(doc_id)
    if not info or not os.path.exists(info["path"]):
        return jsonify({"success": False, "error": "Phiên tài liệu không tồn tại."}), 404
    with DOC_HISTORY_LOCK:
        hist = DOC_HISTORY.get(doc_id)
        if not hist or not hist.get("redo"):
            return jsonify({"success": False, "empty": True, "error": "Không còn thao tác nào để làm lại."})
        snap = hist["redo"].pop()
        undo_path = TEMP_WORK_DIR / f"undo_{doc_id}_{uuid.uuid4().hex}.pdf"
        shutil.copy2(info["path"], undo_path)
        hist["undo"].append({"path": str(undo_path), "label": snap["label"]})
    try:
        _safe_replace_file(snap["path"], info["path"])
        Path(snap["path"]).unlink(missing_ok=True)
        updated, _ = _inspect_doc_session(doc_id, Path(info["path"]), info["filename"])
        updated["message"] = f"Đã làm lại: {snap['label']}"
        return jsonify(updated)
    except Exception as e:
        return jsonify({"success": False, "error": f"Lỗi làm lại: {e}"}), 500


def _win_native_list_printers() -> Tuple[List[str], str]:
    """Lấy nhanh danh sách toàn bộ máy in & máy in mặc định Windows qua winspool.drv (Win32 Native API <2ms, KHÔNG mở PowerShell!)."""
    if platform.system() != "Windows":
        return ["In qua trình duyệt (PDF)"], "In qua trình duyệt (PDF)"
    printers: List[str] = []
    default_p = ""
    try:
        from ctypes import wintypes
        winspool = ctypes.WinDLL("winspool.drv")

        # 1. Lấy máy in mặc định
        winspool.GetDefaultPrinterW.argtypes = [wintypes.LPWSTR, ctypes.POINTER(wintypes.DWORD)]
        winspool.GetDefaultPrinterW.restype = wintypes.BOOL
        sz = wintypes.DWORD(0)
        winspool.GetDefaultPrinterW(None, ctypes.byref(sz))
        if sz.value > 0:
            buf = ctypes.create_unicode_buffer(sz.value)
            if winspool.GetDefaultPrinterW(buf, ctypes.byref(sz)):
                default_p = buf.value.strip()

        # 2. Liệt kê máy in (PRINTER_ENUM_LOCAL | PRINTER_ENUM_CONNECTIONS = 0x06, Level 4)
        class PRINTER_INFO_4W(ctypes.Structure):
            _fields_ = [
                ("pPrinterName", wintypes.LPWSTR),
                ("pServerName", wintypes.LPWSTR),
                ("Attributes", wintypes.DWORD),
            ]

        winspool.EnumPrintersW.argtypes = [wintypes.DWORD, wintypes.LPWSTR, wintypes.DWORD, ctypes.c_void_p, wintypes.DWORD, ctypes.POINTER(wintypes.DWORD), ctypes.POINTER(wintypes.DWORD)]
        winspool.EnumPrintersW.restype = wintypes.BOOL
        needed, returned = wintypes.DWORD(0), wintypes.DWORD(0)
        winspool.EnumPrintersW(0x06, None, 4, None, 0, ctypes.byref(needed), ctypes.byref(returned))
        if needed.value > 0:
            raw_buf = ctypes.create_string_buffer(needed.value)
            if winspool.EnumPrintersW(0x06, None, 4, raw_buf, needed.value, ctypes.byref(needed), ctypes.byref(returned)):
                arr = ctypes.cast(raw_buf, ctypes.POINTER(PRINTER_INFO_4W))
                for i in range(returned.value):
                    nm = (arr[i].pPrinterName or "").strip()
                    if nm and nm not in printers:
                        printers.append(nm)
    except Exception:
        pass
    if default_p and default_p not in printers:
        printers.insert(0, default_p)
    if not printers:
        printers = ["Microsoft Print to PDF"]
        default_p = default_p or printers[0]
    return printers, (default_p or printers[0])


@app.route("/api/win/printers", methods=["GET"])
def api_win_printers():
    printers, default_p = _win_native_list_printers()
    return jsonify({
        "success": True,
        "is_windows": platform.system() == "Windows",
        "printers": printers,
        "default_printer": default_p
    })


@app.route("/api/win/printer_settings", methods=["POST"])
def api_win_printer_settings():
    """Mở bảng Cài đặt gốc của máy in Windows (Printing Preferences) giống nút Printer Settings..."""
    if platform.system() != "Windows":
        return jsonify({"success": False, "error": "Chỉ hỗ trợ mở Cài đặt máy in gốc trên Windows."}), 400
    printer_name = ((request.get_json(silent=True) or {}).get("printer") or "").strip()
    if not printer_name:
        return jsonify({"success": False, "error": "Chưa chọn máy in."}), 400
    try:
        subprocess.Popen(["rundll32", "printui.dll,PrintUIEntry", "/e", "/n", printer_name])
        return jsonify({"success": True, "message": f"Đã mở bảng cài đặt của máy in '{printer_name}'!"})
    except Exception as e:
        return jsonify({"success": False, "error": str(e)}), 500


def _build_print_sheets_pdf(src_pdf_path: Path, opts: Dict[str, Any], out_pdf_path: Path) -> Tuple[int, float, float, bool]:
    """Động cơ dàn trang in ấn chuyên sâu:
    - Khổ giấy đầy đủ: Auto, A4, A3, A5, B4, B5, F4 (215×330mm hành chính VN), Letter, Legal.
    - Lọc trang (Tất cả / Chỉ lẻ / Chỉ chẵn) + Đảo ngược thứ tự trang độc lập.
    - Bố cục: 1 / 2 / 4 / 6 / 9 trang/tờ HOẶC Chế độ Đóng sách gập đôi (Booklet tự sắp trang 4-1, 2-3!).
    - Lề giấy tùy chỉnh (mm) + Lề chừa đóng gáy trái (Gutter mm) + Kẻ viền ngăn cách trang ghép.
    - Chế độ màu/mực: Màu gốc / Đen trắng / Tiết kiệm mực (Eco) / Tăng tương phản chữ scan mờ.
    - Đóng dấu chân trang nhanh (Tên tệp · Ngày in · Tờ X/Y) + Độ phân giải 150–600 DPI.
    """
    paper_sizes_pt = {
        "A4": (595.28, 841.89),
        "A3": (841.89, 1190.55),
        "A5": (419.53, 595.28),
        "B4": (708.66, 1000.63),
        "B5": (498.90, 708.66),
        "F4": (609.45, 935.43),
        "Letter": (612.0, 792.0),
        "Legal": (612.0, 1008.0),
    }
    mm2pt = 72.0 / 25.4
    paper_key = opts.get("paper_size", "A4")
    orient = opts.get("orientation", "auto")
    layout_raw = str(opts.get("layout", "1")).strip().lower()
    is_booklet = (layout_raw == "booklet")
    pages_per_sheet = 2 if is_booklet else _safe_int(layout_raw, 1)
    align_center = bool(opts.get("align_center", True))
    scale_mode = opts.get("scale_mode", "fit")
    scale_pct = max(10.0, min(400.0, _safe_float(opts.get("scale_pct", 100), 100.0)))
    color_mode = opts.get("color_mode") or ("grayscale" if opts.get("black_white") else "color")
    page_border = bool(opts.get("page_border", False))
    margin_mm = max(0.0, min(40.0, _safe_float(opts.get("margin_mm", 0), 0.0)))
    gutter_mm = max(0.0, min(30.0, _safe_float(opts.get("gutter_mm", 0), 0.0)))
    footer_stamp = bool(opts.get("footer_stamp", False))
    doc_title_stamp = str(opts.get("doc_title") or "").strip()
    page_mode = opts.get("page_mode", "all")
    cur_page = _safe_int(opts.get("current_page", 0), 0)
    page_range = (opts.get("page_range") or "").strip()
    select_filter = opts.get("select_filter", "all")
    reverse_order = bool(opts.get("reverse_order", False)) or (select_filter == "reverse")
    render_dpi = min(max(_safe_int(opts.get("print_dpi", 300), 300), 150), 600)

    with fitz.open(src_pdf_path) as src:
        total = len(src)
        if page_mode == "current":
            indices = [max(0, min(total - 1, cur_page))]
        elif page_mode == "range":
            indices = parse_page_ranges_0based(page_range, total)
        else:
            indices = list(range(total))

        if select_filter == "odd":
            indices = [i for i in indices if (i + 1) % 2 == 1]
        elif select_filter == "even":
            indices = [i for i in indices if (i + 1) % 2 == 0]
        if reverse_order:
            indices = list(reversed(indices))

        if not indices:
            raise ValueError("Không có trang nào khớp với phạm vi trang cần in!")

        # Xây dựng các tờ giấy (sheet chunks): Booklet tự ghép cặp (n-1, 0), (1, n-2)...
        sheet_chunks: List[List[Optional[int]]] = []
        if is_booklet:
            padded: List[Optional[int]] = list(indices)
            while len(padded) % 4 != 0:
                padded.append(None)
            lo, hi = 0, len(padded) - 1
            front = True
            while lo < hi:
                sheet_chunks.append([padded[hi], padded[lo]] if front else [padded[lo], padded[hi]])
                lo += 1
                hi -= 1
                front = not front
            cols, rows = 2, 1
        else:
            grid_map = {1: (1, 1), 2: (2, 1), 4: (2, 2), 6: (3, 2), 9: (3, 3)}
            cols, rows = grid_map.get(pages_per_sheet, (1, 1))
            per_sheet = cols * rows
            for s_start in range(0, len(indices), per_sheet):
                sheet_chunks.append(list(indices[s_start:s_start + per_sheet]))

        per_sheet = cols * rows
        out_doc = fitz.open()
        first_sheet_w, first_sheet_h, first_land = 595.28, 841.89, False
        vn_font = get_vietnamese_font_path(bold=False) if footer_stamp else None
        now_stamp = datetime.now().strftime("%d/%m/%Y %H:%M")
        total_sheets = len(sheet_chunks)

        for s_idx, chunk in enumerate(sheet_chunks):
            first_valid = next((x for x in chunk if x is not None), 0)
            p0 = src[first_valid].rect
            if paper_key == "Auto":
                sw, sh = p0.width, p0.height
            else:
                bw_pt, bh_pt = paper_sizes_pt.get(paper_key, (595.28, 841.89))
                if is_booklet or orient == "landscape":
                    sw, sh = max(bw_pt, bh_pt), min(bw_pt, bh_pt)
                elif orient == "portrait":
                    sw, sh = min(bw_pt, bh_pt), max(bw_pt, bh_pt)
                else:
                    want_land = (p0.width > p0.height) if per_sheet == 1 else (cols > rows)
                    sw, sh = (max(bw_pt, bh_pt), min(bw_pt, bh_pt)) if want_land else (min(bw_pt, bh_pt), max(bw_pt, bh_pt))

            if s_idx == 0:
                first_sheet_w, first_sheet_h, first_land = sw, sh, (sw > sh)

            sheet = out_doc.new_page(width=sw, height=sh)
            base_m = margin_mm * mm2pt
            if per_sheet > 1 and base_m < 10.0:
                base_m = 12.0
            gut_pt = gutter_mm * mm2pt
            foot_extra = 16.0 if footer_stamp else 0.0
            avail_w = max(40.0, sw - base_m * 2 - gut_pt)
            avail_h = max(40.0, sh - base_m * 2 - foot_extra)
            cell_w = avail_w / cols
            cell_h = avail_h / rows

            for slot_i, p_idx in enumerate(chunk):
                if p_idx is None:
                    continue
                sp = src[p_idx]
                pr = sp.rect
                c_i = slot_i % cols
                r_i = slot_i // cols
                cx0 = base_m + gut_pt + c_i * cell_w
                cy0 = base_m + r_i * cell_h

                if scale_mode == "actual":
                    tw, th = pr.width, pr.height
                elif scale_mode == "custom":
                    tw, th = pr.width * (scale_pct / 100.0), pr.height * (scale_pct / 100.0)
                else:
                    sc = min(cell_w / max(1.0, pr.width), cell_h / max(1.0, pr.height))
                    tw, th = pr.width * sc, pr.height * sc

                dx = cx0 + (cell_w - tw) / 2.0 if align_center else cx0
                dy = cy0 + (cell_h - th) / 2.0 if align_center else cy0
                target_rect = fitz.Rect(dx, dy, dx + tw, dy + th)

                if color_mode in ("grayscale", "eco", "high_contrast") and HAS_PIL:
                    pix = sp.get_pixmap(dpi=min(render_dpi, 300), alpha=False)
                    im = Image.frombytes("RGB", [pix.width, pix.height], pix.samples)
                    if color_mode == "grayscale":
                        im = im.convert("L").convert("RGB")
                    elif color_mode == "eco":
                        # Chế độ tiết kiệm mực: làm sáng nhẹ nền & giảm mật độ mực 20%
                        im = ImageEnhance.Brightness(im.convert("L").convert("RGB")).enhance(1.18)
                    elif color_mode == "high_contrast":
                        im = ImageEnhance.Contrast(ImageEnhance.Sharpness(im).enhance(1.5)).enhance(1.38)
                    buf = io.BytesIO()
                    im.save(buf, format="JPEG", quality=93, subsampling=0)
                    sheet.insert_image(target_rect, stream=buf.getvalue(), keep_proportion=False)
                else:
                    sheet.show_pdf_page(target_rect, src, p_idx, keep_proportion=False)

                if page_border:
                    sheet.draw_rect(fitz.Rect(cx0 + 1, cy0 + 1, cx0 + cell_w - 1, cy0 + cell_h - 1), color=(0.58, 0.64, 0.72), width=0.7)

            if footer_stamp:
                fn = "helv"
                if vn_font:
                    try:
                        sheet.insert_font(fontname="pr_ft", fontfile=vn_font)
                        fn = "pr_ft"
                    except Exception:
                        pass
                stamp_txt = f"{doc_title_stamp}  •  In lúc {now_stamp}  •  Tờ {s_idx + 1}/{total_sheets}"
                sheet.insert_text(fitz.Point(base_m + gut_pt + 6, sh - 8), stamp_txt, fontname=fn, fontsize=8.5, color=(0.35, 0.40, 0.48), overlay=True)

        n_sheets = len(out_doc)
        out_doc.save(out_pdf_path, garbage=3, deflate=True)
        out_doc.close()
        return n_sheets, first_sheet_w, first_sheet_h, first_land


@app.route("/api/doc/<doc_id>/print_job", methods=["POST"])
def api_doc_print_job(doc_id):
    """Thực hiện lệnh In PDF chuyên sâu (Máy in Windows, Copies, Collate, Duplex, Khổ giấy A4/A3/A5/B4/B5/F4, Booklet, Lề & Gáy, Eco/Contrast, 150–600 DPI, hoặc Xuất PDF chuẩn in)."""
    info = OPEN_DOCS.get(doc_id)
    if not info or not os.path.exists(info["path"]):
        return jsonify({"success": False, "error": "Phiên tài liệu không tồn tại."}), 404
    opts = request.get_json(silent=True) or {}
    opts["doc_title"] = info["filename"]
    printer_name = (opts.get("printer") or "").strip()
    copies = max(1, min(99, _safe_int(opts.get("copies", 1), 1)))
    collate = bool(opts.get("collate", True))
    duplex = opts.get("duplex", "simplex")
    paper_size = opts.get("paper_size", "A4")
    color_mode = opts.get("color_mode") or ("grayscale" if opts.get("black_white") else "color")
    bw_mode = color_mode in ("grayscale", "eco")
    print_dpi = min(max(_safe_int(opts.get("print_dpi", 300), 300), 150), 600)
    export_only = bool(opts.get("export_print_pdf", False))
    include_markup = (opts.get("comments_mode", "markup") != "doc_only")
    unsaved_anns = opts.get("annotations") or {}

    tmp_src = TEMP_WORK_DIR / f"prsrc_{uuid.uuid4().hex}.pdf"
    tmp_sheets = TEMP_WORK_DIR / f"prjob_{uuid.uuid4().hex}.pdf"
    img_dir = TEMP_WORK_DIR / f"primgs_{uuid.uuid4().hex}"
    try:
        if include_markup and isinstance(unsaved_anns, dict) and any(unsaved_anns.values()):
            vn_reg = get_vietnamese_font_path(bold=False)
            vn_bld = get_vietnamese_font_path(bold=True)
            with fitz.open(info["path"]) as doc:
                for idx_s, items in unsaved_anns.items():
                    pi = int(idx_s)
                    if 0 <= pi < len(doc):
                        pg = doc[pi]
                        pw, ph = pg.rect.width, pg.rect.height
                        for fn, fp in (("pr_r", vn_reg), ("pr_b", vn_bld)):
                            if fp:
                                try:
                                    pg.insert_font(fontname=fn, fontfile=fp)
                                except Exception:
                                    pass
                        for it in items:
                            t = it.get("type")
                            rgb = hex_to_rgb01(it.get("color", "#DC2626"))
                            if t == "whiteout":
                                pg.draw_rect(fitz.Rect(it["x"]*pw, it["y"]*ph, (it["x"]+it["w"])*pw, (it["y"]+it["h"])*ph), color=(1,1,1), fill=(1,1,1), overlay=True)
                            elif t == "highlight":
                                sh = pg.new_shape(); sh.draw_rect(fitz.Rect(it["x"]*pw, it["y"]*ph, (it["x"]+it["w"])*pw, (it["y"]+it["h"])*ph))
                                sh.finish(color=None, fill=hex_to_rgb01(it.get("color", "#facc15")), fill_opacity=0.36); sh.commit(overlay=True)
                            elif t == "text" and it.get("text"):
                                fs = float(it.get("fontSize", 14))
                                for li, ln in enumerate(it["text"].split("\n")):
                                    pg.insert_text(fitz.Point(it["x"]*pw, it["y"]*ph + fs*0.92 + li*fs*1.25), ln, fontname=("pr_b" if it.get("bold") and vn_bld else ("pr_r" if vn_reg else "helv")), fontsize=fs, color=rgb, overlay=True)
                            elif t in ("image", "signature") and "," in (it.get("src") or ""):
                                pg.insert_image(fitz.Rect(it["x"]*pw, it["y"]*ph, (it["x"]+it["w"])*pw, (it["y"]+it["h"])*ph), stream=base64.b64decode(it["src"].split(",", 1)[1]), overlay=True, keep_proportion=False)
                            elif t == "draw" and len(it.get("points") or []) >= 2:
                                sh = pg.new_shape()
                                pts = it["points"]
                                for k in range(len(pts)-1):
                                    sh.draw_line(fitz.Point(pts[k][0]*pw, pts[k][1]*ph), fitz.Point(pts[k+1][0]*pw, pts[k+1][1]*ph))
                                sh.finish(color=rgb, width=float(it.get("width", 2.2)), lineCap=1, lineJoin=1); sh.commit(overlay=True)
                doc.save(tmp_src, garbage=2, deflate=True)
        else:
            shutil.copy2(info["path"], tmp_src)

        n_sheets, sw, sh, is_land = _build_print_sheets_pdf(tmp_src, opts, tmp_sheets)

        if export_only or platform.system() != "Windows" or printer_name == "In qua trình duyệt (PDF)":
            suf = "_DongSach" if str(opts.get("layout", "")).lower() == "booklet" else "_BanIn"
            out_ready = unique_output_path(f"{os.path.splitext(info['filename'])[0]}{suf}.pdf")
            shutil.copy2(tmp_sheets, out_ready)
            res = register_result(out_ready)
            res["open_browser_print"] = (not export_only)
            res["message"] = f"Đã xuất tệp PDF chuẩn in ({n_sheets} tờ, khổ {paper_size}): {out_ready.name}"
            return jsonify(res)

        img_dir.mkdir(parents=True, exist_ok=True)
        sheet_files = []
        with fitz.open(tmp_sheets) as sdoc:
            for si, spg in enumerate(sdoc):
                pix = spg.get_pixmap(dpi=print_dpi, alpha=False)
                fp = img_dir / f"sheet_{si:04d}.png"
                pix.save(str(fp))
                sheet_files.append((str(fp), spg.rect.width > spg.rect.height))

        manifest_p = img_dir / "print_manifest.json"
        manifest_p.write_text(json.dumps({
            "printer": printer_name,
            "doc_name": info["filename"],
            "copies": copies,
            "collate": collate,
            "duplex": duplex,
            "paper_size": paper_size,
            "bw": bw_mode,
            "pages": [{"file": f, "landscape": l} for f, l in sheet_files]
        }, ensure_ascii=False), encoding="utf-8")

        m_esc = str(manifest_p).replace("'", "''")
        ps_print = rf"""
$ErrorActionPreference = 'Stop'
Add-Type -AssemblyName System.Drawing
$cfg = Get-Content -LiteralPath '{m_esc}' -Raw -Encoding UTF8 | ConvertFrom-Json
$pd = New-Object System.Drawing.Printing.PrintDocument
$pd.DocumentName = $cfg.doc_name
if ($cfg.printer) {{ $pd.PrinterSettings.PrinterName = $cfg.printer }}
if (-not $pd.PrinterSettings.IsValid) {{ Write-Error ('May in khong hop le hoac chua ket noi: ' + $cfg.printer); exit 2 }}
$pd.PrinterSettings.Copies = [int16]$cfg.copies
$pd.PrinterSettings.Collate = [bool]$cfg.collate
$pd.PrintController = New-Object System.Drawing.Printing.StandardPrintController

if ($pd.PrinterSettings.CanDuplex) {{
    if ($cfg.duplex -eq 'vertical') {{ $pd.PrinterSettings.Duplex = [System.Drawing.Printing.Duplex]::Vertical }}
    elseif ($cfg.duplex -eq 'horizontal') {{ $pd.PrinterSettings.Duplex = [System.Drawing.Printing.Duplex]::Horizontal }}
    else {{ $pd.PrinterSettings.Duplex = [System.Drawing.Printing.Duplex]::Simplex }}
}}

if ($cfg.paper_size -and $cfg.paper_size -ne 'Auto') {{
    foreach ($ps in $pd.PrinterSettings.PaperSizes) {{
        if ($ps.PaperName -match $cfg.paper_size) {{ $pd.DefaultPageSettings.PaperSize = $ps; break }}
    }}
}}
if ($cfg.bw) {{ try {{ $pd.DefaultPageSettings.Color = $false }} catch {{}} }}

$script:pIdx = 0
$script:pages = @($cfg.pages)
$pd.add_QueryPageSettings({{
    param($sender, $e)
    if ($script:pIdx -lt $script:pages.Count) {{
        $e.PageSettings.Landscape = [bool]$script:pages[$script:pIdx].landscape
    }}
}})
$pd.add_PrintPage({{
    param($sender, $e)
    $item = $script:pages[$script:pIdx]
    $img = [System.Drawing.Image]::FromFile($item.file)
    try {{
        $bounds = $e.PageBounds
        $e.Graphics.InterpolationMode = [System.Drawing.Drawing2D.InterpolationMode]::HighQualityBicubic
        $e.Graphics.DrawImage($img, $bounds)
    }} finally {{ $img.Dispose() }}
    $script:pIdx++
    $e.HasMorePages = ($script:pIdx -lt $script:pages.Count)
}})
$pd.Print()
"""
        proc = subprocess.run(
            ["powershell", "-NoProfile", "-WindowStyle", "Hidden", "-STA", "-ExecutionPolicy", "Bypass", "-Command", ps_print],
            capture_output=True, text=True, timeout=180,
            **_win_hidden_subprocess_kwargs()
        )
        if proc.returncode != 0:
            err_msg = (proc.stderr or proc.stdout or "Không gửi được lệnh in sang máy in Windows.").strip()
            return jsonify({"success": False, "error": f"Lỗi khi in: {err_msg[:300]}"}), 400

        dup_lbl = {"vertical": "In 2 mặt (lật cạnh dài)", "horizontal": "In 2 mặt (lật cạnh ngắn)"}.get(duplex, "In 1 mặt")
        return jsonify({
            "success": True,
            "message": f"Đã gửi thành công {n_sheets} tờ × {copies} bản ({dup_lbl}, khổ {paper_size}, {print_dpi} DPI) tới máy in '{printer_name}'!"
        })
    except Exception as e:
        return jsonify({"success": False, "error": f"Lỗi in tài liệu: {e}"}), 500
    finally:
        tmp_src.unlink(missing_ok=True)
        tmp_sheets.unlink(missing_ok=True)
        if img_dir.exists():
            shutil.rmtree(img_dir, ignore_errors=True)

@app.route("/api/doc/<doc_id>/rotate_pages", methods=["POST"])
def api_doc_rotate_pages(doc_id):
    """Xoay 1 trang hoặc nhiều trang ngay lập tức (Realtime) để hình ảnh & thumbnail cập nhật tức thì."""
    info = OPEN_DOCS.get(doc_id)
    if not info or not os.path.exists(info["path"]):
        return jsonify({"success": False, "error": "Phiên tài liệu không tồn tại."}), 404
    data = request.get_json(silent=True) or {}
    angle = int(data.get("angle", 90)) % 360
    indices = data.get("pages")
    tmp_out = TEMP_WORK_DIR / f"rot_{uuid.uuid4().hex}.pdf"
    try:
        with fitz.open(info["path"]) as doc:
            targets = list(range(len(doc))) if not indices else [int(i) for i in indices if 0 <= int(i) < len(doc)]
            for idx in targets:
                doc[idx].set_rotation((doc[idx].rotation + angle) % 360)
            doc.save(tmp_out, garbage=3, deflate=True)
        _push_doc_snapshot(doc_id, f"Xoay trang ({angle}°)")
        _safe_replace_file(tmp_out, info["path"])
        updated, _ = _inspect_doc_session(doc_id, Path(info["path"]), info["filename"])
        return jsonify(updated)
    except Exception as e:
        return jsonify({"success": False, "error": str(e)}), 500


@app.route("/api/doc/<doc_id>/auto_orient_pages", methods=["POST"])
def api_doc_auto_orient_pages(doc_id):
    """Tự nhận diện trang PDF đang bị xoay (90° / 180° / 270°) và tự xoay cho trang thẳng, chữ đứng thẳng mà không cần đoán xoay trái hay phải!"""
    info = OPEN_DOCS.get(doc_id)
    if not info or not os.path.exists(info["path"]):
        return jsonify({"success": False, "error": "Phiên tài liệu không tồn tại."}), 404
    data = request.get_json(silent=True) or {}
    scope = data.get("scope", "page")  # page | all
    page_idx = int(data.get("page_idx", 0) or 0)
    use_ai = bool(data.get("use_ai", True))
    also_deskew = bool(data.get("also_deskew", False))

    tmp_out = TEMP_WORK_DIR / f"aori_{uuid.uuid4().hex}.pdf"
    try:
        with fitz.open(info["path"]) as doc:
            total = len(doc)
            targets = list(range(total)) if scope == "all" else [max(0, min(total - 1, page_idx))]

        # Chạy nhận diện hướng chữ đa luồng song song (cực nhanh khi xoay cả tài liệu nhiều trang!)
        orient_results: Dict[int, Tuple[int, str]] = {}
        with ThreadPoolExecutor(max_workers=min(4, max(1, len(targets)))) as ex:
            futs = {ex.submit(_detect_page_upright_rotation_cw, info["path"], idx, use_ai): idx for idx in targets}
            for fut in as_completed(futs):
                idx = futs[fut]
                try:
                    orient_results[idx] = fut.result()
                except Exception:
                    orient_results[idx] = (0, "Giữ nguyên")

        changed_pages = []
        method_used = ""
        with fitz.open(info["path"]) as doc:
            for idx in targets:
                delta_cw, method = orient_results.get(idx, (0, ""))
                if method and not method_used:
                    method_used = method
                if delta_cw in (90, 180, 270):
                    doc[idx].set_rotation((doc[idx].rotation + delta_cw) % 360)
                    changed_pages.append((idx + 1, delta_cw))
                if also_deskew and HAS_CV2 and HAS_NUMPY and HAS_PIL:
                    # Nắn nhẹ độ nghiêng ±14° nếu trang là scan
                    txt_len = len((doc[idx].get_text("text") or "").strip())
                    if txt_len < 30:
                        pix = doc[idx].get_pixmap(dpi=190, alpha=False)
                        pil_im = Image.frombytes("RGB", [pix.width, pix.height], pix.samples)
                        ang = _estimate_skew_angle(np.array(_flatten_to_rgb(pil_im)))
                        if abs(ang) >= 0.35:
                            flat_jpg, _ = straighten_and_flatten_page_image(pil_im, mode="deskew_only", remove_shadow=False)
                            rect = doc[idx].rect
                            np_p = doc.new_page(pno=idx, width=rect.width, height=rect.height)
                            np_p.insert_image(np_p.rect, stream=flat_jpg)
                            doc.delete_page(idx + 1)
                            if not any(p == idx + 1 for p, _ in changed_pages):
                                changed_pages.append((idx + 1, round(ang, 1)))
            if changed_pages:
                doc.save(tmp_out, garbage=3, deflate=True)

        if changed_pages:
            _push_doc_snapshot(doc_id, "Tự xoay thẳng trang")
            _safe_replace_file(tmp_out, info["path"])
            updated, _ = _inspect_doc_session(doc_id, Path(info["path"]), info["filename"])
            summary_list = ", ".join(f"Tr.{p} ({'+' if isinstance(a, (int, float)) and a > 0 else ''}{a}°)" for p, a in changed_pages[:6])
            if len(changed_pages) > 6:
                summary_list += f" và {len(changed_pages) - 6} trang khác"
            updated["rotated_count"] = len(changed_pages)
            updated["message"] = f"Đã tự động xoay thẳng {len(changed_pages)}/{len(targets)} trang ({summary_list}) — {method_used}!"
            return jsonify(updated)

        # Trang đã đứng thẳng sẵn rồi
        updated, _ = _inspect_doc_session(doc_id, Path(info["path"]), info["filename"])
        updated["rotated_count"] = 0
        updated["message"] = (
            f"Trang {targets[0] + 1} đã đứng thẳng chuẩn chữ rồi ({method_used})!"
            if len(targets) == 1
            else f"Tất cả {len(targets)} trang đều đã đứng thẳng chuẩn chữ ({method_used})!"
        )
        return jsonify(updated)
    except Exception as e:
        return jsonify({"success": False, "error": f"Lỗi tự động xoay thẳng trang: {e}"}), 500


@app.route("/api/doc/<doc_id>/extract_pages", methods=["POST"])
def api_doc_extract_pages(doc_id):
    """Trích xuất các trang đã chọn ra 1 tệp PDF độc lập mới (Organize Pages / Chỉnh sửa trang)."""
    info = OPEN_DOCS.get(doc_id)
    if not info or not os.path.exists(info["path"]):
        return jsonify({"success": False, "error": "Phiên tài liệu không tồn tại."}), 404
    data = request.get_json(silent=True) or {}
    pages_list = data.get("pages")
    range_str = (data.get("range") or "").strip()
    base = os.path.splitext(info["filename"])[0]
    try:
        with fitz.open(info["path"]) as src:
            total = len(src)
            if isinstance(pages_list, list) and pages_list:
                indices = [int(i) for i in pages_list if 0 <= int(i) < total]
            else:
                indices = parse_page_ranges_0based(range_str, total)
            if not indices:
                return jsonify({"success": False, "error": "Vui lòng chọn ít nhất 1 trang hợp lệ để trích xuất."}), 400
            out_path = unique_output_path(f"{base}_trich_xuat.pdf")
            dst = fitz.open()
            for idx in indices:
                dst.insert_pdf(src, from_page=idx, to_page=idx)
            dst.save(out_path, garbage=3, deflate=True)
            dst.close()
        res = register_result(out_path)
        res["message"] = f"Đã trích xuất {len(indices)} trang ra tệp PDF mới!"
        return jsonify(res)
    except Exception as e:
        return jsonify({"success": False, "error": str(e)}), 500


@app.route("/api/doc/<doc_id>/delete_pages_now", methods=["POST"])
def api_doc_delete_pages_now(doc_id):
    """Xóa ngay các trang đã chọn trong chế độ Sắp xếp trang (Organize Pages)."""
    info = OPEN_DOCS.get(doc_id)
    if not info or not os.path.exists(info["path"]):
        return jsonify({"success": False, "error": "Phiên tài liệu không tồn tại."}), 404
    pages_list = (request.get_json(silent=True) or {}).get("pages") or []
    del_set = set(int(x) for x in pages_list)
    tmp_out = TEMP_WORK_DIR / f"del_{uuid.uuid4().hex}.pdf"
    try:
        with fitz.open(info["path"]) as doc:
            keep = [i for i in range(len(doc)) if i not in del_set]
            if not keep:
                return jsonify({"success": False, "error": "Không thể xóa toàn bộ trang của tài liệu!"}), 400
            doc.select(keep)
            doc.save(tmp_out, garbage=4, deflate=True)
        _push_doc_snapshot(doc_id, "Xóa trang")
        _safe_replace_file(tmp_out, info["path"])
        updated, _ = _inspect_doc_session(doc_id, Path(info["path"]), info["filename"])
        return jsonify(updated)
    except Exception as e:
        return jsonify({"success": False, "error": str(e)}), 500


@app.route("/api/doc/<doc_id>/redact", methods=["POST"])
def api_doc_redact(doc_id):
    """Bôi đen ẩn thông tin VĨNH VIỄN (True Redaction): phá hủy hoàn toàn văn bản/pixel bên dưới."""
    info = OPEN_DOCS.get(doc_id)
    if not info or not os.path.exists(info["path"]):
        return jsonify({"success": False, "error": "Phiên tài liệu không tồn tại."}), 404
    data = request.get_json(silent=True) or {}
    mode = data.get("mode", "rect")  # rect | keywords
    fill_rgb = hex_to_rgb01(data.get("color", "#000000"))
    tmp_out = TEMP_WORK_DIR / f"red_{uuid.uuid4().hex}.pdf"
    redacted_count = 0
    try:
        with fitz.open(info["path"]) as doc:
            if mode == "rect":
                p_idx = int(data.get("page_idx", 0))
                if 0 <= p_idx < len(doc):
                    page = doc[p_idx]
                    r = page.rect
                    box = fitz.Rect(
                        r.x0 + float(data["x"]) * r.width, r.y0 + float(data["y"]) * r.height,
                        r.x0 + (float(data["x"]) + float(data["w"])) * r.width,
                        r.y0 + (float(data["y"]) + float(data["h"])) * r.height
                    )
                    page.add_redact_annot(box, fill=fill_rgb)
                    page.apply_redactions(images=fitz.PDF_REDACT_IMAGE_PIXELS)
                    redacted_count = 1
            else:
                raw_kw = (data.get("keywords") or "").strip()
                kws = [k.strip() for k in re.split(r"[,;\n]+", raw_kw) if k.strip()]
                if not kws:
                    return jsonify({"success": False, "error": "Vui lòng nhập ít nhất 1 từ khóa cần bôi đen bảo mật."}), 400
                for page in doc:
                    hits_on_page = 0
                    for kw in kws:
                        for rect in page.search_for(kw):
                            page.add_redact_annot(rect, fill=fill_rgb)
                            hits_on_page += 1
                            redacted_count += 1
                    if hits_on_page > 0:
                        page.apply_redactions(images=fitz.PDF_REDACT_IMAGE_PIXELS)
                if redacted_count == 0:
                    return jsonify({"success": False, "error": "Không tìm thấy từ khóa khớp trong lớp chữ PDF."}), 400
            doc.save(tmp_out, garbage=4, deflate=True)
        _push_doc_snapshot(doc_id, "Bôi đen bảo mật")
        _safe_replace_file(tmp_out, info["path"])
        updated, _ = _inspect_doc_session(doc_id, Path(info["path"]), info["filename"])
        updated["message"] = f"Đã bôi đen & xóa vĩnh viễn {redacted_count} vùng dữ liệu bảo mật (không thể sao chép/khôi phục)!"
        return jsonify(updated)
    except Exception as e:
        return jsonify({"success": False, "error": f"Lỗi bôi đen bảo mật: {e}"}), 500


@app.route("/api/doc/<doc_id>/apply_background", methods=["POST"])
def api_doc_apply_background(doc_id):
    """Thêm màu nền nhẹ cho toàn bộ tài liệu (như tính năng Background trong Adobe Edit -> More)."""
    info = OPEN_DOCS.get(doc_id)
    if not info or not os.path.exists(info["path"]):
        return jsonify({"success": False, "error": "Phiên tài liệu không tồn tại."}), 404
    data = request.get_json(silent=True) or {}
    rgb = hex_to_rgb01(data.get("color", "#FEF9C3"))
    opacity = max(0.05, min(1.0, float(data.get("opacity", 0.35) or 0.35)))
    tmp_out = TEMP_WORK_DIR / f"bg_{uuid.uuid4().hex}.pdf"
    try:
        with fitz.open(info["path"]) as doc:
            for page in doc:
                sh = page.new_shape()
                sh.draw_rect(page.rect)
                sh.finish(color=None, fill=rgb, fill_opacity=opacity)
                sh.commit(overlay=False)
            doc.save(tmp_out, garbage=3, deflate=True)
        _push_doc_snapshot(doc_id, "Thêm màu nền trang")
        _safe_replace_file(tmp_out, info["path"])
        _invalidate_doc_caches(doc_id)
        return jsonify({"success": True, "message": "Đã áp dụng màu nền trang cho toàn bộ tài liệu!"})
    except Exception as e:
        return jsonify({"success": False, "error": str(e)}), 500


@app.route("/api/doc/<doc_id>/flatten_pdf", methods=["POST"])
def api_doc_flatten_pdf(doc_id):
    """Làm phẳng PDF thành tài liệu chỉ đọc (chống chỉnh sửa/chống tách lớp chữ ký, biểu mẫu)."""
    info = OPEN_DOCS.get(doc_id)
    if not info or not os.path.exists(info["path"]):
        return jsonify({"success": False, "error": "Phiên tài liệu không tồn tại."}), 404
    dpi = min(max(int((request.get_json(silent=True) or {}).get("dpi", 180) or 180), 110), 260)
    base = os.path.splitext(info["filename"])[0]
    out_path = unique_output_path(f"{base}_ChiDoc_Flatten.pdf")
    try:
        with fitz.open(info["path"]) as src:
            dst = fitz.open()
            for page in src:
                pix = page.get_pixmap(dpi=dpi, alpha=False)
                if HAS_PIL:
                    im = Image.frombytes("RGB", [pix.width, pix.height], pix.samples)
                    b = io.BytesIO()
                    im.save(b, format="JPEG", quality=92, subsampling=0, optimize=True)
                    img_bytes = b.getvalue()
                else:
                    img_bytes = pix.tobytes("jpeg")
                np_p = dst.new_page(width=page.rect.width, height=page.rect.height)
                np_p.insert_image(np_p.rect, stream=img_bytes)
            dst.save(out_path, garbage=4, deflate=True)
            dst.close()
        res = register_result(out_path)
        res["message"] = f"Đã làm phẳng PDF chỉ đọc ({dpi} DPI) — khóa cứng toàn bộ chữ ký & biểu mẫu!"
        return jsonify(res)
    except Exception as e:
        return jsonify({"success": False, "error": str(e)}), 500


@app.route("/api/tool/combine_files", methods=["POST"])
def api_tool_combine_files():
    """Gộp nhiều tệp PDF và Hình ảnh thành 1 tệp PDF hoàn chỉnh theo đúng thứ tự chọn."""
    files = request.files.getlist("files")
    if len(files) < 2:
        return jsonify({"success": False, "error": "Cần chọn ít nhất 2 tệp (PDF hoặc Ảnh) để gộp."}), 400
    out_name = (request.form.get("output_name") or "RinPDF_Gop_Ho_So.pdf").strip()
    if not out_name.lower().endswith(".pdf"):
        out_name += ".pdf"
    out_path = unique_output_path(out_name)
    tmp_paths = []
    try:
        merged = fitz.open()
        for f in files:
            fn = (f.filename or "").lower()
            if fn.endswith(".pdf"):
                tp = TEMP_WORK_DIR / f"cmb_{uuid.uuid4().hex}.pdf"
                f.save(tp)
                tmp_paths.append(tp)
                with fitz.open(tp) as src:
                    if src.needs_pass:
                        src.authenticate("")
                    merged.insert_pdf(src)
            else:
                raw = f.read()
                if not raw:
                    continue
                if HAS_PIL:
                    im = _flatten_to_rgb(Image.open(io.BytesIO(raw)))
                    b = io.BytesIO()
                    im.save(b, format="JPEG", quality=93, subsampling=0)
                    img_bytes, iw, ih = b.getvalue(), im.size[0], im.size[1]
                else:
                    img_bytes, iw, ih = raw, 595, 842
                pw, ph = (595.28, 841.89) if ih >= iw else (841.89, 595.28)
                pg = merged.new_page(width=pw, height=ph)
                pg.insert_image(fitz.Rect(20, 20, pw - 20, ph - 20), stream=img_bytes, keep_proportion=True)
        n_pages = len(merged)
        merged.save(out_path, garbage=4, deflate=True)
        merged.close()
        res = register_result(out_path)
        res["message"] = f"Đã gộp thành công {len(files)} tệp thành 1 tệp PDF ({n_pages} trang)!"
        return jsonify(res)
    except Exception as e:
        return jsonify({"success": False, "error": f"Lỗi gộp tệp: {e}"}), 500
    finally:
        for tp in tmp_paths:
            tp.unlink(missing_ok=True)


@app.route("/api/tool/convert_to_pdf", methods=["POST"])
def api_tool_convert_to_pdf():
    """Chuyển đổi Word/Excel/PowerPoint/Ảnh/HTML/TXT sang PDF (Convert to PDF)."""
    files = request.files.getlist("files")
    if not files:
        return jsonify({"success": False, "error": "Vui lòng chọn tệp muốn chuyển sang PDF."}), 400

    first_name = safe_filename(files[0].filename or "document")
    ext = os.path.splitext(first_name)[1].lower()
    base = os.path.splitext(first_name)[0]
    tmp_paths = []
    try:
        # Nhóm Hình ảnh (hỗ trợ gộp nhiều ảnh)
        if ext in (".jpg", ".jpeg", ".png", ".bmp", ".tif", ".tiff", ".webp"):
            out_path = unique_output_path(f"{base}.pdf")
            doc = fitz.open()
            for f in files:
                raw = f.read()
                if not raw:
                    continue
                if HAS_PIL:
                    im = _flatten_to_rgb(Image.open(io.BytesIO(raw)))
                    b = io.BytesIO()
                    im.save(b, format="JPEG", quality=93, subsampling=0)
                    img_bytes, iw, ih = b.getvalue(), im.size[0], im.size[1]
                else:
                    img_bytes, iw, ih = raw, 595, 842
                pw, ph = (595.28, 841.89) if ih >= iw else (841.89, 595.28)
                pg = doc.new_page(width=pw, height=ph)
                pg.insert_image(fitz.Rect(20, 20, pw - 20, ph - 20), stream=img_bytes, keep_proportion=True)
            doc.save(out_path, garbage=3, deflate=True)
            doc.close()
            res = register_result(out_path)
            res["message"] = f"Đã chuyển {len(files)} hình ảnh sang PDF khổ A4 thành công!"
            return jsonify(res)

        # Nhóm HTML / TXT
        if ext in (".html", ".htm", ".txt"):
            raw_text = files[0].read().decode("utf-8", errors="replace")
            body_html = raw_text if ext in (".html", ".htm") else "<div style='font-size:12pt;line-height:1.6'>" + raw_text.replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;").replace("\n", "<br>") + "</div>"
            out_path = unique_output_path(f"{base}.pdf")
            vn_f = get_vietnamese_font_path(bold=False)
            archive = fitz.Archive(os.path.dirname(vn_f)) if vn_f else None
            css = f'@font-face {{ font-family: "VN"; src: url("{os.path.basename(vn_f)}"); }} body {{ font-family: "VN", sans-serif; font-size: 12pt; }}' if vn_f else "body { font-family: sans-serif; font-size: 12pt; }"
            story = fitz.Story(html=f"<html><head><style>{css}</style></head><body>{body_html}</body></html>", archive=archive)
            writer = fitz.DocumentWriter(str(out_path))
            mb = fitz.paper_rect("a4")
            more = True
            while more:
                dev = writer.begin_page(mb)
                more, _ = story.place(mb + (48, 48, -48, -48))
                story.draw(dev)
                writer.end_page()
            writer.close()
            res = register_result(out_path)
            res["message"] = f"Đã chuyển {first_name} sang PDF thành công!"
            return jsonify(res)

        # Nhóm MS Office (Word, Excel, PowerPoint)
        if ext in (".doc", ".docx", ".rtf", ".odt", ".xls", ".xlsx", ".ods", ".ppt", ".pptx"):
            tp = TEMP_WORK_DIR / f"c2p_{uuid.uuid4().hex}{ext}"
            files[0].save(tp)
            tmp_paths.append(tp)
            out_path = unique_output_path(f"{base}.pdf")
            if HAS_WIN32COM:
                pythoncom.CoInitialize()
                try:
                    if ext in (".doc", ".docx", ".rtf", ".odt"):
                        w = win32com.client.DispatchEx("Word.Application")
                        w.Visible = False
                        d = w.Documents.Open(str(tp.resolve()), ReadOnly=True)
                        d.SaveAs(str(out_path.resolve()), FileFormat=17)
                        d.Close(False)
                        w.Quit()
                    elif ext in (".xls", ".xlsx", ".ods"):
                        ex = win32com.client.DispatchEx("Excel.Application")
                        ex.Visible = False
                        ex.DisplayAlerts = False
                        wb = ex.Workbooks.Open(str(tp.resolve()), ReadOnly=True)
                        wb.ExportAsFixedFormat(0, str(out_path.resolve()))
                        wb.Close(False)
                        ex.Quit()
                    elif ext in (".ppt", ".pptx"):
                        pp = win32com.client.DispatchEx("PowerPoint.Application")
                        pr = pp.Presentations.Open(str(tp.resolve()), WithWindow=False)
                        pr.SaveAs(str(out_path.resolve()), 32)
                        pr.Close()
                        pp.Quit()
                finally:
                    pythoncom.CoUninitialize()
                if out_path.exists():
                    res = register_result(out_path)
                    res["message"] = f"Đã chuyển đổi {first_name} sang PDF qua Microsoft Office!"
                    return jsonify(res)
            soffice = shutil.which("soffice") or shutil.which("libreoffice")
            if soffice:
                subprocess.run([soffice, "--headless", "--convert-to", "pdf", "--outdir", str(out_path.parent), str(tp)], check=True, stdout=subprocess.PIPE, stderr=subprocess.PIPE, timeout=90, **_win_hidden_subprocess_kwargs())
                gen = out_path.parent / f"{tp.stem}.pdf"
                if gen.exists():
                    shutil.move(str(gen), str(out_path))
                    res = register_result(out_path)
                    res["message"] = f"Đã chuyển đổi {first_name} sang PDF qua LibreOffice!"
                    return jsonify(res)
            return jsonify({"success": False, "error": "Cần cài pywin32 + Microsoft Office hoặc LibreOffice để chuyển tệp Office sang PDF."}), 400

        return jsonify({"success": False, "error": f"Định dạng '{ext}' chưa được hỗ trợ chuyển đổi sang PDF."}), 400
    except Exception as e:
        return jsonify({"success": False, "error": f"Lỗi chuyển đổi sang PDF: {e}"}), 500
    finally:
        for tp in tmp_paths:
            tp.unlink(missing_ok=True)


def _ocr_index_single_page(pdf_path: str, page_idx: int, use_ai: bool = False) -> Dict[str, Any]:
    """Lập chỉ mục chữ + tọa độ từng từ trên trang PDF scan/ảnh chụp (hỗ trợ cả số, ký hiệu & tiếng Việt)."""
    with fitz.open(pdf_path) as doc:
        page = doc[page_idx]
        pix = page.get_pixmap(dpi=210, alpha=False)
        img_w, img_h = max(1, pix.width), max(1, pix.height)
        pil_im = Image.frombytes("RGB", [pix.width, pix.height], pix.samples) if HAS_PIL else None

    words_list = []
    full_text = ""
    tcmd = resolve_tesseract_cmd() if HAS_OCR else None
    if tcmd and pil_im and not use_ai:
        try:
            pytesseract.pytesseract.tesseract_cmd = tcmd
            alang, _ = pick_available_tesseract_lang(CONFIG.get("ocr_lang", "vie+eng"))
            proc_im = _preprocess_for_ocr(pil_im)
            data = pytesseract.image_to_data(proc_im, lang=alang, output_type=pytesseract.Output.DICT)
            n = len(data.get("text", []))
            tokens = []
            for i in range(n):
                wtxt = (data["text"][i] or "").strip()
                if not wtxt:
                    continue
                x = max(0.0, float(data["left"][i]) / img_w)
                y = max(0.0, float(data["top"][i]) / img_h)
                w = min(1.0 - x, max(0.005, float(data["width"][i]) / img_w))
                h = min(1.0 - y, max(0.005, float(data["height"][i]) / img_h))
                words_list.append({"t": wtxt, "tl": wtxt.lower(), "ta": _strip_vn_accents(wtxt).lower(), "x": round(x, 4), "y": round(y, 4), "w": round(w, 4), "h": round(h, 4)})
                tokens.append(wtxt)
            full_text = " ".join(tokens)
        except Exception:
            pass

    if not full_text and has_active_gemini_key() and pil_im:
        try:
            full_text = run_gemini_vision_ocr([(page_idx + 1, pil_im)], "Trích xuất chính xác toàn bộ chữ, số, ký hiệu trên trang ảnh chụp/scan này thành văn bản thuần.")
        except Exception:
            full_text = ""

    return {"text": full_text, "words": words_list, "ocr": True}


@app.route("/api/doc/<doc_id>/search", methods=["POST"])
def api_doc_search(doc_id):
    info = OPEN_DOCS.get(doc_id)
    if not info or not os.path.exists(info["path"]):
        return jsonify({"success": False, "error": "Phiên tài liệu không tồn tại."}), 404
    data = request.get_json(silent=True) or {}
    query = (data.get("query") or "").strip()
    ocr_scan = bool(data.get("ocr_scan", True))
    use_ai = bool(data.get("use_ai", False))
    if not query:
        return jsonify({"success": True, "matches": [], "total_hits": 0, "ocr_pages": 0})

    q_low = query.lower()
    q_noacc = _strip_vn_accents(query).lower()
    q_tokens = [t for t in re.split(r"\s+", q_noacc) if t]
    matches, total_hits, ocr_pages = [], 0, 0
    try:
        scan_indices = []
        native_results: Dict[int, Dict[str, Any]] = {}
        with fitz.open(info["path"]) as doc:
            page_count = len(doc)
            for idx, page in enumerate(doc):
                txt = page.get_text("text") or ""
                if len(txt.strip()) >= 25:
                    rects = page.search_for(query)
                    pw, ph = max(page.rect.width, 1), max(page.rect.height, 1)
                    norm = [{"x": round(r.x0/pw, 4), "y": round(r.y0/ph, 4), "w": round(r.width/pw, 4), "h": round(r.height/ph, 4)} for r in rects]
                    # Nếu tìm chính xác không ra -> thử tìm không dấu trên lớp chữ gốc (vd: gõ 'bao cao' tìm ra 'BÁO CÁO')
                    if not norm:
                        txt_noacc = _strip_vn_accents(txt).lower()
                        if q_noacc in txt_noacc:
                            for w in page.get_text("words"):
                                w_na = _strip_vn_accents(w[4]).lower()
                                if any(tk in w_na for tk in q_tokens):
                                    norm.append({"x": round(w[0]/pw, 4), "y": round(w[1]/ph, 4), "w": round((w[2]-w[0])/pw, 4), "h": round((w[3]-w[1])/ph, 4)})
                    if norm:
                        pos = txt.lower().find(q_low)
                        if pos < 0:
                            pos = _strip_vn_accents(txt).lower().find(q_noacc)
                        snip = txt[max(0, pos - 38): min(len(txt), pos + len(query) + 52)].replace("\n", " ").strip() if pos >= 0 else query
                        native_results[idx] = {"page": idx, "count": len(norm), "snippet": snip, "rects": norm, "via_ocr": False}
                elif ocr_scan:
                    scan_indices.append(idx)

        # Lập chỉ mục OCR song song (cache lại để các lần tìm sau tức thì!)
        if scan_indices:
            mtime_ns = os.stat(info["path"]).st_mtime_ns
            with OCR_SEARCH_LOCK:
                doc_cache = OCR_SEARCH_CACHE.setdefault(doc_id, {})
                to_run = [i for i in scan_indices if (i not in doc_cache or doc_cache[i].get("mtime") != mtime_ns or (use_ai and not doc_cache[i].get("ai")))]
            if to_run:
                max_w = min(4, len(to_run))
                with ThreadPoolExecutor(max_workers=max_w) as ex:
                    futs = {ex.submit(_ocr_index_single_page, info["path"], idx, use_ai): idx for idx in to_run}
                    for fut in as_completed(futs):
                        p_i = futs[fut]
                        try:
                            idx_res = fut.result()
                            idx_res["mtime"] = mtime_ns
                            idx_res["ai"] = use_ai
                            with OCR_SEARCH_LOCK:
                                OCR_SEARCH_CACHE.setdefault(doc_id, {})[p_i] = idx_res
                        except Exception:
                            pass

            ocr_pages = len(scan_indices)
            with OCR_SEARCH_LOCK:
                doc_cache = OCR_SEARCH_CACHE.get(doc_id, {})
            for idx in scan_indices:
                entry = doc_cache.get(idx)
                if not entry:
                    continue
                ft = entry.get("text") or ""
                ft_low = ft.lower()
                ft_na = _strip_vn_accents(ft).lower()
                found_in_text = (q_low in ft_low) or (q_noacc in ft_na)
                words = entry.get("words") or []
                hit_rects = []
                if words and q_tokens:
                    n_tok = len(q_tokens)
                    if n_tok == 1:
                        tk = q_tokens[0]
                        for w in words:
                            if q_low in w["tl"] or tk in w["ta"]:
                                hit_rects.append({"x": w["x"], "y": w["y"], "w": w["w"], "h": w["h"]})
                    else:
                        for i in range(len(words) - n_tok + 1):
                            window_na = " ".join(words[i + j]["ta"] for j in range(n_tok))
                            if q_noacc in window_na or all(q_tokens[j] in words[i + j]["ta"] for j in range(n_tok)):
                                xs = [words[i + j]["x"] for j in range(n_tok)]
                                ys = [words[i + j]["y"] for j in range(n_tok)]
                                x2s = [words[i + j]["x"] + words[i + j]["w"] for j in range(n_tok)]
                                y2s = [words[i + j]["y"] + words[i + j]["h"] for j in range(n_tok)]
                                hit_rects.append({"x": round(min(xs), 4), "y": round(min(ys), 4), "w": round(max(x2s) - min(xs), 4), "h": round(max(y2s) - min(ys), 4)})
                if hit_rects or found_in_text:
                    pos = ft_low.find(q_low)
                    if pos < 0:
                        pos = ft_na.find(q_noacc)
                    snip = ft[max(0, pos - 38): min(len(ft), pos + len(query) + 52)].replace("\n", " ").strip() if pos >= 0 else query
                    cnt = len(hit_rects) if hit_rects else max(1, ft_na.count(q_noacc))
                    native_results[idx] = {"page": idx, "count": cnt, "snippet": snip, "rects": hit_rects, "via_ocr": True}

        for idx in sorted(native_results.keys()):
            m = native_results[idx]
            total_hits += m["count"]
            matches.append(m)

        return jsonify({"success": True, "query": query, "matches": matches, "total_hits": total_hits, "ocr_pages": ocr_pages})
    except Exception as e:
        return jsonify({"success": False, "error": str(e)}), 500


@app.route("/api/doc/<doc_id>/bookmarks", methods=["POST"])
def api_doc_bookmarks(doc_id):
    info = OPEN_DOCS.get(doc_id)
    if not info or not os.path.exists(info["path"]):
        return jsonify({"success": False, "error": "Phiên tài liệu không tồn tại."}), 404
    data = request.get_json(silent=True) or {}
    action = data.get("action", "add")
    tmp_out = TEMP_WORK_DIR / f"toc_{uuid.uuid4().hex}.pdf"
    try:
        with fitz.open(info["path"]) as doc:
            toc = doc.get_toc()
            if action == "add":
                title = (data.get("title") or "").strip()
                if not title:
                    return jsonify({"success": False, "error": "Vui lòng nhập tên dấu trang."}), 400
                toc.append([max(1, min(3, int(data.get("level", 1)))), title, max(1, min(len(doc), int(data.get("page", 1))))])
            elif action == "delete":
                di = int(data.get("index", -1))
                if 0 <= di < len(toc):
                    toc.pop(di)
            doc.set_toc(toc)
            doc.save(tmp_out, garbage=3, deflate=True)
        _push_doc_snapshot(doc_id, "Cập nhật dấu trang")
        _safe_replace_file(tmp_out, info["path"])
        updated, _ = _inspect_doc_session(doc_id, Path(info["path"]), info["filename"])
        return jsonify(updated)
    except Exception as e:
        return jsonify({"success": False, "error": str(e)}), 500


@app.route("/api/doc/<doc_id>/attachments", methods=["POST"])
def api_doc_attachments(doc_id):
    info = OPEN_DOCS.get(doc_id)
    if not info or not os.path.exists(info["path"]):
        return jsonify({"success": False, "error": "Phiên tài liệu không tồn tại."}), 404
    action = request.form.get("action", "add")
    tmp_out = TEMP_WORK_DIR / f"att_{uuid.uuid4().hex}.pdf"
    try:
        with fitz.open(info["path"]) as doc:
            if action == "add":
                f = request.files.get("file")
                if not f:
                    return jsonify({"success": False, "error": "Vui lòng chọn tệp đính kèm."}), 400
                fn = safe_filename(f.filename or "attachment.bin")
                doc.embfile_add(fn, f.read(), filename=fn, desc="Đính kèm bởi RinPDF Pro")
            elif action == "delete":
                nm = request.form.get("name", "")
                if nm in doc.embfile_names():
                    doc.embfile_del(nm)
            doc.save(tmp_out, garbage=3, deflate=True)
        _safe_replace_file(tmp_out, info["path"])
        updated, _ = _inspect_doc_session(doc_id, Path(info["path"]), info["filename"])
        return jsonify(updated)
    except Exception as e:
        return jsonify({"success": False, "error": str(e)}), 500


@app.route("/api/doc/<doc_id>/attachment/<path:att_name>", methods=["GET"])
def api_doc_download_attachment(doc_id, att_name):
    info = OPEN_DOCS.get(doc_id)
    if not info or not os.path.exists(info["path"]):
        return jsonify({"error": "Phiên tài liệu không tồn tại."}), 404
    try:
        with fitz.open(info["path"]) as doc:
            raw = doc.embfile_get(att_name)
        return send_file(io.BytesIO(raw), as_attachment=True, download_name=att_name)
    except Exception as e:
        return jsonify({"error": str(e)}), 404


@app.route("/api/doc/<doc_id>/insert_pages", methods=["POST"])
def api_doc_insert_pages(doc_id):
    info = OPEN_DOCS.get(doc_id)
    if not info or not os.path.exists(info["path"]):
        return jsonify({"success": False, "error": "Phiên tài liệu không tồn tại."}), 404
    mode = request.form.get("mode", "blank")
    position = request.form.get("position", "after")
    target_page = int(request.form.get("target_page", 0) or 0)
    img_fit = request.form.get("img_fit", "a4")
    tmp_out = TEMP_WORK_DIR / f"ins_{uuid.uuid4().hex}.pdf"
    tmp_files = []
    try:
        with fitz.open(info["path"]) as doc:
            orig_total = len(doc)
            insert_pos = 0 if position == "start" else (orig_total if position == "end" else (min(max(0, target_page), orig_total) if position == "before" else min(max(0, target_page + 1), orig_total)))
            inserted_count = 0
            if mode == "blank":
                doc.new_page(pno=insert_pos, width=595.28, height=841.89)
                inserted_count = 1
            else:
                uploaded = request.files.getlist("files")
                single = request.files.get("file")
                if single and single not in uploaded:
                    uploaded.append(single)
                if not uploaded:
                    return jsonify({"success": False, "error": "Vui lòng chọn tệp PDF hoặc Hình ảnh."}), 400
                cur_pos = insert_pos
                for uf in uploaded:
                    fn = (uf.filename or "").lower()
                    if fn.endswith(".pdf") or mode == "pdf":
                        tp = TEMP_WORK_DIR / f"src_{uuid.uuid4().hex}.pdf"
                        uf.save(tp)
                        tmp_files.append(tp)
                        with fitz.open(tp) as src:
                            if src.needs_pass:
                                src.authenticate("")
                            doc.insert_pdf(src, start_at=cur_pos)
                            cur_pos += len(src)
                            inserted_count += len(src)
                    else:
                        raw = uf.read()
                        if not raw:
                            continue
                        if HAS_PIL:
                            im = _flatten_to_rgb(Image.open(io.BytesIO(raw)))
                            b = io.BytesIO()
                            im.save(b, format="JPEG", quality=94, subsampling=0)
                            img_bytes, iw, ih = b.getvalue(), im.size[0], im.size[1]
                        else:
                            img_bytes, iw, ih = raw, 595, 842
                        if img_fit == "a4":
                            pw, ph = (595.28, 841.89) if ih >= iw else (841.89, 595.28)
                            np_page = doc.new_page(pno=cur_pos, width=pw, height=ph)
                            np_page.insert_image(fitz.Rect(20, 20, pw - 20, ph - 20), stream=img_bytes, keep_proportion=True)
                        else:
                            np_page = doc.new_page(pno=cur_pos, width=max(72.0, iw * 0.75), height=max(72.0, ih * 0.75))
                            np_page.insert_image(np_page.rect, stream=img_bytes, keep_proportion=True)
                        cur_pos += 1
                        inserted_count += 1
            if inserted_count == 0:
                return jsonify({"success": False, "error": "Không có trang hợp lệ nào được chèn."}), 400
            doc.save(tmp_out, garbage=3, deflate=True)
        _push_doc_snapshot(doc_id, "Chèn trang mới")
        _safe_replace_file(tmp_out, info["path"])
        updated, _ = _inspect_doc_session(doc_id, Path(info["path"]), info["filename"])
        updated["inserted_at"] = insert_pos
        updated["inserted_count"] = inserted_count
        return jsonify(updated)
    except Exception as e:
        return jsonify({"success": False, "error": f"Lỗi chèn trang: {e}"}), 500
    finally:
        for tp in tmp_files:
            tp.unlink(missing_ok=True)


@app.route("/api/doc/<doc_id>/replace_page", methods=["POST"])
def api_doc_replace_page(doc_id):
    info = OPEN_DOCS.get(doc_id)
    if not info or not os.path.exists(info["path"]):
        return jsonify({"success": False, "error": "Phiên tài liệu không tồn tại."}), 404
    page_idx = int(request.form.get("page_idx", 0) or 0)
    f = request.files.get("file")
    if not f:
        return jsonify({"success": False, "error": "Vui lòng chọn tệp thay thế."}), 400
    tmp_out = TEMP_WORK_DIR / f"rep_{uuid.uuid4().hex}.pdf"
    tmp_src = None
    try:
        with fitz.open(info["path"]) as doc:
            if page_idx < 0 or page_idx >= len(doc):
                return jsonify({"success": False, "error": "Trang không hợp lệ."}), 400
            if (f.filename or "").lower().endswith(".pdf"):
                tmp_src = TEMP_WORK_DIR / f"rsrc_{uuid.uuid4().hex}.pdf"
                f.save(tmp_src)
                with fitz.open(tmp_src) as src:
                    if src.needs_pass:
                        src.authenticate("")
                    doc.insert_pdf(src, from_page=0, to_page=0, start_at=page_idx)
                    doc.delete_page(page_idx + 1)
            else:
                raw = f.read()
                im = _flatten_to_rgb(Image.open(io.BytesIO(raw))) if HAS_PIL else None
                if im:
                    b = io.BytesIO()
                    im.save(b, format="JPEG", quality=94, subsampling=0)
                    img_bytes, iw, ih = b.getvalue(), im.size[0], im.size[1]
                else:
                    img_bytes, iw, ih = raw, 595, 842
                pw, ph = (595.28, 841.89) if ih >= iw else (841.89, 595.28)
                np_p = doc.new_page(pno=page_idx, width=pw, height=ph)
                np_p.insert_image(fitz.Rect(20, 20, pw - 20, ph - 20), stream=img_bytes, keep_proportion=True)
                doc.delete_page(page_idx + 1)
            doc.save(tmp_out, garbage=3, deflate=True)
        _push_doc_snapshot(doc_id, "Thay thế trang")
        _safe_replace_file(tmp_out, info["path"])
        updated, _ = _inspect_doc_session(doc_id, Path(info["path"]), info["filename"])
        return jsonify(updated)
    except Exception as e:
        return jsonify({"success": False, "error": str(e)}), 500
    finally:
        if tmp_src and tmp_src.exists():
            tmp_src.unlink(missing_ok=True)


@app.route("/api/doc/<doc_id>/reorder_pages", methods=["POST"])
def api_doc_reorder_pages(doc_id):
    info = OPEN_DOCS.get(doc_id)
    if not info or not os.path.exists(info["path"]):
        return jsonify({"success": False, "error": "Phiên tài liệu không tồn tại."}), 404
    order = (request.get_json(silent=True) or {}).get("order")
    if not isinstance(order, list) or not order:
        return jsonify({"success": False, "error": "Thứ tự trang không hợp lệ."}), 400
    tmp_out = TEMP_WORK_DIR / f"reord_{uuid.uuid4().hex}.pdf"
    try:
        int_order = [int(x) for x in order]
        with fitz.open(info["path"]) as doc:
            if len(int_order) != len(doc) or set(int_order) != set(range(len(doc))):
                return jsonify({"success": False, "error": "Thứ tự trang không khớp."}), 400
            doc.select(int_order)
            doc.save(tmp_out, garbage=3, deflate=True)
        _push_doc_snapshot(doc_id, "Sắp xếp thứ tự trang")
        _safe_replace_file(tmp_out, info["path"])
        updated, _ = _inspect_doc_session(doc_id, Path(info["path"]), info["filename"])
        return jsonify(updated)
    except Exception as e:
        return jsonify({"success": False, "error": str(e)}), 500


@app.route("/api/doc/<doc_id>/enhance_page", methods=["POST"])
def api_doc_enhance_page(doc_id):
    info = OPEN_DOCS.get(doc_id)
    if not info or not os.path.exists(info["path"]):
        return jsonify({"success": False, "error": "Phiên tài liệu không tồn tại."}), 404
    data = request.get_json(silent=True) or {}
    page_idx = int(data.get("page_idx", 0))
    mode = data.get("mode", "clean_scan")
    apply_all = bool(data.get("apply_all", False))
    dpi = min(max(int(data.get("dpi", 200) or 200), 120), 300)
    tmp_out = TEMP_WORK_DIR / f"enh_{uuid.uuid4().hex}.pdf"
    try:
        with fitz.open(info["path"]) as doc:
            targets = list(range(len(doc))) if apply_all else [page_idx]
            for idx in targets:
                if 0 <= idx < len(doc):
                    page = doc[idx]
                    rect = page.rect
                    pix = page.get_pixmap(dpi=dpi, alpha=False)
                    pil_im = Image.frombytes("RGB", [pix.width, pix.height], pix.samples)
                    enhanced_jpg = enhance_scan_page_image(pil_im, mode=mode)
                    np_p = doc.new_page(pno=idx, width=rect.width, height=rect.height)
                    np_p.insert_image(np_p.rect, stream=enhanced_jpg)
                    doc.delete_page(idx + 1)
            doc.save(tmp_out, garbage=4, deflate=True)
        _push_doc_snapshot(doc_id, "Làm nét trang scan")
        _safe_replace_file(tmp_out, info["path"])
        updated, _ = _inspect_doc_session(doc_id, Path(info["path"]), info["filename"])
        updated["message"] = f"Đã cải thiện chất lượng ảnh thành công cho {len(targets)} trang!"
        return jsonify(updated)
    except Exception as e:
        return jsonify({"success": False, "error": str(e)}), 500


@app.route("/api/doc/<doc_id>/crop_page", methods=["POST"])
def api_doc_crop_page(doc_id):
    info = OPEN_DOCS.get(doc_id)
    if not info or not os.path.exists(info["path"]):
        return jsonify({"success": False, "error": "Phiên tài liệu không tồn tại."}), 404
    data = request.get_json(silent=True) or {}
    page_idx = int(data.get("page_idx", 0))
    apply_all = bool(data.get("apply_all", False))
    x0_r, y0_r, w_r, h_r = float(data.get("x", 0)), float(data.get("y", 0)), float(data.get("w", 1)), float(data.get("h", 1))
    tmp_out = TEMP_WORK_DIR / f"crp_{uuid.uuid4().hex}.pdf"
    try:
        with fitz.open(info["path"]) as doc:
            targets = list(range(len(doc))) if apply_all else [page_idx]
            for idx in targets:
                if 0 <= idx < len(doc):
                    r = doc[idx].rect
                    nr = fitz.Rect(r.x0 + x0_r*r.width, r.y0 + y0_r*r.height, r.x0 + (x0_r + w_r)*r.width, r.y0 + (y0_r + h_r)*r.height)
                    if nr.width > 24 and nr.height > 24:
                        doc[idx].set_cropbox(nr)
            doc.save(tmp_out, garbage=3, deflate=True)
        _push_doc_snapshot(doc_id, "Cắt lề trang")
        _safe_replace_file(tmp_out, info["path"])
        updated, _ = _inspect_doc_session(doc_id, Path(info["path"]), info["filename"])
        return jsonify(updated)
    except Exception as e:
        return jsonify({"success": False, "error": str(e)}), 500


@app.route("/api/doc/<doc_id>/capture_region", methods=["POST"])
def api_doc_capture_region(doc_id):
    info = OPEN_DOCS.get(doc_id)
    if not info or not os.path.exists(info["path"]):
        return jsonify({"success": False, "error": "Phiên tài liệu không tồn tại."}), 404
    data = request.get_json(silent=True) or {}
    page_idx = int(data.get("page_idx", 0))
    action = data.get("action", "image")
    x, y, w, h = float(data.get("x", 0)), float(data.get("y", 0)), float(data.get("w", 0.5)), float(data.get("h", 0.2))
    try:
        with fitz.open(info["path"]) as doc:
            page = doc[page_idx]
            r = page.rect
            clip = fitz.Rect(r.x0 + x*r.width, r.y0 + y*r.height, r.x0 + (x + w)*r.width, r.y0 + (y + h)*r.height)
            pix = page.get_pixmap(dpi=220, clip=clip, alpha=False)
            b64 = base64.b64encode(pix.tobytes("png")).decode("ascii")
            if action == "image":
                return jsonify({"success": True, "data_url": f"data:image/png;base64,{b64}"})

            native_txt = page.get_text("text", clip=clip).strip()
            if len(native_txt) >= 12:
                return jsonify({"success": True, "text": native_txt, "engine": "Lớp chữ gốc PDF", "data_url": f"data:image/png;base64,{b64}"})

            pil_im = Image.frombytes("RGB", [pix.width, pix.height], pix.samples)
            if CONFIG.get("ocr_engine", "gemini") == "gemini" and has_active_gemini_key():
                txt = run_gemini_vision_ocr([(page_idx + 1, pil_im)], "Đọc chính xác 100% văn bản tiếng Việt/Anh trong ảnh chụp vùng chọn này. Chỉ trả về văn bản thuần.")
                return jsonify({"success": True, "text": txt, "engine": f"AI Vision ({LAST_USED_GEMINI_MODEL})", "data_url": f"data:image/png;base64,{b64}"})

            tcmd = resolve_tesseract_cmd()
            if HAS_OCR and tcmd:
                pytesseract.pytesseract.tesseract_cmd = tcmd
                alang, _ = pick_available_tesseract_lang(CONFIG.get("ocr_lang", "vie+eng"))
                txt = pytesseract.image_to_string(_preprocess_for_ocr(pil_im), lang=alang).strip()
                return jsonify({"success": True, "text": txt or native_txt, "engine": f"Tesseract OCR ({alang})", "data_url": f"data:image/png;base64,{b64}"})
            return jsonify({"success": True, "text": native_txt or "(Không phát hiện chữ)", "engine": "Lớp chữ gốc PDF", "data_url": f"data:image/png;base64,{b64}"})
    except Exception as e:
        return jsonify({"success": False, "error": str(e)}), 500


@app.route("/api/doc/<doc_id>/ocr_doc", methods=["POST"])
def api_doc_ocr_doc(doc_id):
    """Nhận dạng văn bản OCR đa luồng tốc độ cao (AI Gemini 3.8 song song hoặc Tesseract tiền xử lý chống nghiêng/nhiễu)."""
    info = OPEN_DOCS.get(doc_id)
    if not info or not os.path.exists(info["path"]):
        return jsonify({"success": False, "error": "Phiên tài liệu không tồn tại."}), 404
    data = request.get_json(silent=True) or {}
    scope = data.get("scope", "page")
    page_idx = int(data.get("page_idx", 0))
    engine = data.get("engine", CONFIG.get("ocr_engine", "gemini"))
    lang = data.get("lang", CONFIG.get("ocr_lang", "vie+eng"))
    export_fmt = (data.get("export_format") or "").strip().lower()  # "" | "txt" | "docx"
    try:
        with fitz.open(info["path"]) as doc:
            indices = [page_idx] if scope == "page" else list(range(len(doc)))
            page_imgs: List[Tuple[int, "Image.Image"]] = []
            native_map: Dict[int, str] = {}
            for idx in indices:
                native_map[idx] = (doc[idx].get_text("text") or "").strip()
                pix = doc[idx].get_pixmap(dpi=180 if engine == "gemini" else 220, alpha=False)
                page_imgs.append((idx, Image.frombytes("RGB", [pix.width, pix.height], pix.samples)))

        results_map: Dict[int, str] = {}
        if engine == "gemini" and HAS_GENAI:
            if not has_active_gemini_key():
                return jsonify({"success": False, "need_api_key": True, "error": "Bạn chưa nhập Gemini API Key! Hãy nhập API Key của bạn để chạy OCR bằng Gemini AI (hoặc chọn OCR Offline Tesseract)."}), 400
            batches = [page_imgs[s:s + 2] for s in range(0, len(page_imgs), 2)]
            prompt_ocr = "Trích xuất chính xác 100% văn bản tiếng Việt, số liệu, ngày tháng, bảng biểu trong trang tài liệu này theo đúng thứ tự đọc. Giữ xuống dòng rõ ràng, bỏ rác viền scan."

            def _run_batch(batch_items):
                arg = [(idx + 1, im) for idx, im in batch_items]
                txt = run_gemini_vision_ocr(arg, prompt_ocr)
                return batch_items[0][0], txt

            with ThreadPoolExecutor(max_workers=min(4, max(1, len(batches)))) as ex:
                for first_idx, txt in ex.map(_run_batch, batches):
                    results_map[first_idx] = txt
            full_text = "\n\n".join(results_map[k] for k in sorted(results_map.keys()))
            used_engine = f"AI Vision song song ({LAST_USED_GEMINI_MODEL})"
        else:
            tcmd = resolve_tesseract_cmd() if HAS_OCR else None
            alang = lang
            if tcmd:
                pytesseract.pytesseract.tesseract_cmd = tcmd
                alang, _ = pick_available_tesseract_lang(lang)
            used_engine = f"Tesseract OCR đa luồng ({alang})" if tcmd else "Lớp chữ gốc PDF"

            def _run_tess(item):
                idx, im = item
                nat = native_map.get(idx, "")
                if len(nat) >= 40 or not tcmd:
                    return idx, nat
                txt = pytesseract.image_to_string(_preprocess_for_ocr(im), lang=alang).strip()
                return idx, txt

            with ThreadPoolExecutor(max_workers=min(4, max(1, len(page_imgs)))) as ex:
                for idx, txt in ex.map(_run_tess, page_imgs):
                    results_map[idx] = f"=== TRANG {idx + 1} ===\n{txt}"
            full_text = "\n\n".join(results_map[i] for i in indices)

        out: Dict[str, Any] = {"success": True, "text": full_text, "engine": used_engine}
        if export_fmt in ("txt", "docx"):
            base = os.path.splitext(info["filename"])[0]
            if export_fmt == "txt":
                out_p = unique_output_path(f"{base}_OCR.txt")
                out_p.write_text(full_text, encoding="utf-8")
                out.update(register_result(out_p))
            elif export_fmt == "docx" and HAS_PYTHON_DOCX:
                out_p = unique_output_path(f"{base}_OCR.docx")
                d = Document()
                for ln in full_text.splitlines():
                    p = d.add_paragraph(ln)
                    for r in p.runs:
                        r.font.name = "Times New Roman"
                        r.font.size = Pt(13)
                d.save(str(out_p))
                out.update(register_result(out_p))
        return jsonify(out)
    except Exception as e:
        return jsonify({"success": False, "error": str(e)}), 500


@app.route("/api/doc/<doc_id>/ocr_make_searchable", methods=["POST"])
def api_doc_ocr_make_searchable(doc_id):
    """Nhúng trực tiếp lớp chữ ẩn (Searchable PDF, render_mode=3) vào tệp PDF scan đang mở -> cho phép tìm kiếm & bôi đen copy chữ chuẩn như Adobe Acrobat!"""
    info = OPEN_DOCS.get(doc_id)
    if not info or not os.path.exists(info["path"]):
        return jsonify({"success": False, "error": "Phiên tài liệu không tồn tại."}), 404
    data = request.get_json(silent=True) or {}
    scope = data.get("scope", "all")
    page_idx = int(data.get("page_idx", 0))
    engine = data.get("engine", CONFIG.get("ocr_engine", "tesseract"))
    lang = data.get("lang", CONFIG.get("ocr_lang", "vie+eng"))
    tmp_out = TEMP_WORK_DIR / f"ocrpdf_{uuid.uuid4().hex}.pdf"
    vn_font = get_vietnamese_font_path(bold=False, font_family="Arial")
    tcmd = resolve_tesseract_cmd() if HAS_OCR else None
    try:
        with fitz.open(info["path"]) as doc:
            indices = [page_idx] if scope == "page" else list(range(len(doc)))
            embedded_pages = 0
            words_total = 0

            # Chuẩn bị ảnh các trang cần nhúng lớp chữ ẩn
            scan_jobs = []
            for idx in indices:
                if 0 <= idx < len(doc):
                    pix = doc[idx].get_pixmap(dpi=210, alpha=False)
                    im = Image.frombytes("RGB", [pix.width, pix.height], pix.samples)
                    scan_jobs.append((idx, im, pix.width, pix.height))

            def _extract_boxes(job):
                idx, im, iw, ih = job
                if tcmd and (engine == "tesseract" or not has_active_gemini_key()):
                    pytesseract.pytesseract.tesseract_cmd = tcmd
                    alang, _ = pick_available_tesseract_lang(lang)
                    dt = pytesseract.image_to_data(_preprocess_for_ocr(im), lang=alang, output_type=pytesseract.Output.DICT)
                    boxes = []
                    for i in range(len(dt.get("text", []))):
                        w = (dt["text"][i] or "").strip()
                        if not w:
                            continue
                        boxes.append((w, dt["left"][i] / iw, dt["top"][i] / ih, dt["width"][i] / iw, dt["height"][i] / ih))
                    return idx, boxes, ""
                elif has_active_gemini_key():
                    txt = run_gemini_vision_ocr([(idx + 1, im)], "Đọc chính xác 100% văn bản tiếng Việt, số liệu theo từng dòng từ trên xuống dưới.")
                    return idx, [], txt
                return idx, [], ""

            ocr_results: Dict[int, Tuple[List[Any], str]] = {}
            with ThreadPoolExecutor(max_workers=min(4, max(1, len(scan_jobs)))) as ex:
                for idx, boxes, full_txt in ex.map(_extract_boxes, scan_jobs):
                    ocr_results[idx] = (boxes, full_txt)

            for idx, (boxes, full_txt) in ocr_results.items():
                page = doc[idx]
                pw, ph = page.rect.width, page.rect.height
                fn = "helv"
                if vn_font:
                    try:
                        page.insert_font(fontname="vn_ocr_hid", fontfile=vn_font)
                        fn = "vn_ocr_hid"
                    except Exception:
                        pass
                if boxes:
                    for w_txt, nx, ny, nw, nh in boxes:
                        fs = max(5.5, min(36.0, nh * ph * 0.92))
                        try:
                            page.insert_text(fitz.Point(nx * pw, (ny + nh * 0.85) * ph), w_txt, fontname=fn, fontsize=fs, render_mode=3, overlay=True)
                            words_total += 1
                        except Exception:
                            pass
                    embedded_pages += 1
                elif full_txt.strip():
                    lines = [ln.strip() for ln in full_txt.splitlines() if ln.strip()]
                    step_y = (ph - 72.0) / max(1, len(lines))
                    for li, ln in enumerate(lines):
                        try:
                            page.insert_text(fitz.Point(36.0, 42.0 + li * step_y), ln, fontname=fn, fontsize=10.0, render_mode=3, overlay=True)
                            words_total += len(ln.split())
                        except Exception:
                            pass
                    embedded_pages += 1

            doc.save(tmp_out, garbage=3, deflate=True)

        _push_doc_snapshot(doc_id, "Tạo lớp chữ OCR ẩn")
        _safe_replace_file(tmp_out, info["path"])
        updated, _ = _inspect_doc_session(doc_id, Path(info["path"]), info["filename"])
        updated["message"] = f"Đã tạo lớp chữ OCR ẩn (Searchable PDF) cho {embedded_pages} trang ({words_total} từ) — Giờ bạn có thể Tìm kiếm & Copy chữ trực tiếp!"
        return jsonify(updated)
    except Exception as e:
        return jsonify({"success": False, "error": f"Lỗi tạo lớp chữ OCR: {e}"}), 500


@app.route("/api/doc/<doc_id>/compress_doc", methods=["POST"])
def api_doc_compress_doc(doc_id):
    info = OPEN_DOCS.get(doc_id)
    if not info or not os.path.exists(info["path"]):
        return jsonify({"success": False, "error": "Phiên tài liệu không tồn tại."}), 404
    level = (request.get_json(silent=True) or {}).get("level", "medium")
    orig_size = os.path.getsize(info["path"])
    base = os.path.splitext(info["filename"])[0]
    out_path = unique_output_path(f"{base}_compressed.pdf")
    try:
        with fitz.open(info["path"]) as doc:
            if level == "low":
                doc.save(out_path, garbage=4, deflate=True, clean=True)
            elif level == "high" and HAS_PIL:
                nd = fitz.open()
                for page in doc:
                    pix = page.get_pixmap(dpi=96, alpha=False)
                    im = Image.frombytes("RGB", [pix.width, pix.height], pix.samples)
                    b = io.BytesIO()
                    im.save(b, format="JPEG", quality=48, optimize=True)
                    np_p = nd.new_page(width=page.rect.width, height=page.rect.height)
                    np_p.insert_image(np_p.rect, stream=b.getvalue())
                nd.save(out_path, garbage=4, deflate=True)
                nd.close()
            else:
                try:
                    doc.rewrite_images(dpi_threshold=150, dpi_target=135, quality=72, lossy=True)
                except Exception:
                    pass
                doc.save(out_path, garbage=4, deflate=True, deflate_images=True, deflate_fonts=True)
        new_size = os.path.getsize(out_path)
        pct = round(max(0.0, (1 - new_size / max(orig_size, 1)) * 100), 1)
        res = register_result(out_path)
        res["message"] = f"Nén hoàn tất: {round(orig_size/1024,1)} KB → {round(new_size/1024,1)} KB (Giảm {pct}%)"
        return jsonify(res)
    except Exception as e:
        return jsonify({"success": False, "error": str(e)}), 500


@app.route("/api/doc/<doc_id>/export_as", methods=["POST"])
def api_doc_export_as(doc_id):
    """Xuất PDF toàn diện theo bảng Chuyển đổi: DOCX (AI/Gốc), PPTX, XLSX, JPG/PNG/BMP/TIFF, RTF, TXT, HTML."""
    info = OPEN_DOCS.get(doc_id)
    if not info or not os.path.exists(info["path"]):
        return jsonify({"success": False, "error": "Phiên tài liệu không tồn tại."}), 404
    data = request.get_json(silent=True) or {}
    fmt = data.get("format", "docx").lower()
    dpi = min(max(int(data.get("dpi", 200) or 200), 100), 300)
    base = os.path.splitext(info["filename"])[0]
    try:
        # 1. TXT / RTF / HTML (hỗ trợ cả Bản gốc & Bản Gemini AI OCR cho PDF scan/ảnh chụp!)
        if fmt in ("txt", "rtf", "html", "txt_ai", "rtf_ai", "html_ai"):
            use_ai_other = fmt.endswith("_ai")
            base_fmt = fmt.replace("_ai", "")
            pages_txt: List[str] = []
            pages_html_ai: List[str] = []

            if use_ai_other:
                if not HAS_GENAI:
                    return jsonify({"success": False, "error": "Thiếu thư viện google-genai (chạy: pip install -U google-genai)."}), 400
                if not has_active_gemini_key():
                    return jsonify({"success": False, "need_api_key": True, "error": "Bạn chưa nhập Gemini API Key! Hãy nhập API Key của bạn (từ aistudio.google.com) để dùng chức năng chuyển đổi AI."}), 400
                page_jobs = []
                with fitz.open(info["path"]) as doc:
                    for i, p in enumerate(doc):
                        pix = p.get_pixmap(dpi=165, alpha=False)
                        im = Image.frombytes("RGB", [pix.width, pix.height], pix.samples)
                        im.thumbnail((1400, 1400), Image.Resampling.LANCZOS)
                        page_jobs.append((i, im))

                if base_fmt == "html":
                    pr_other = "Đọc chính xác 100% nội dung trang tài liệu (kể cả scan/bảng biểu) và trả về đoạn mã HTML sạch (chỉ dùng thẻ h2, h3, p, ul, li, table, tr, th, td, b, i — không dùng thẻ html/head/body). Giữ nguyên cấu trúc bảng biểu và tiếng Việt có dấu."
                else:
                    pr_other = "Đọc chính xác 100% toàn bộ văn bản tiếng Việt, số liệu, tiêu đề, bảng biểu trên trang tài liệu này (kể cả trang scan/ảnh chụp) thành văn bản sạch có xuống dòng gọn gàng, bỏ rác viền scan."

                def _worker_other_ai(item):
                    idx, im = item
                    txt = run_gemini_vision_ocr([(idx + 1, im)], pr_other, as_json=False, prefer_fast=False)
                    if txt.startswith("```"):
                        txt = re.sub(r"^```(?:html|txt|text)?\s*|\s*```$", "", txt, flags=re.S).strip()
                    return idx, txt

                out_map: Dict[int, str] = {}
                with ThreadPoolExecutor(max_workers=min(4, max(1, len(page_jobs)))) as ex:
                    for idx, txt in ex.map(_worker_other_ai, page_jobs):
                        out_map[idx] = txt
                for idx in sorted(out_map.keys()):
                    if base_fmt == "html":
                        pages_html_ai.append(f"<section class='pg'><h3>Trang {idx+1}</h3>{out_map[idx]}</section>")
                    else:
                        pages_txt.append(out_map[idx])
            else:
                with fitz.open(info["path"]) as doc:
                    pages_txt = [p.get_text("text").strip() for p in doc]

            ai_tag = f"_AI" if use_ai_other else ""
            ai_note = f" bằng Gemini AI ({LAST_USED_GEMINI_MODEL})" if use_ai_other else ""
            if base_fmt == "txt":
                out_p = unique_output_path(f"{base}{ai_tag}.txt")
                out_p.write_text("\n\n".join(f"--- TRANG {i+1} ---\n{t}" for i, t in enumerate(pages_txt)), encoding="utf-8")
                res = register_result(out_p)
                res["message"] = f"Đã xuất sang văn bản thuần (.TXT){ai_note}!"
                return jsonify(res)
            elif base_fmt == "rtf":
                out_p = unique_output_path(f"{base}{ai_tag}.rtf")
                joined = "\n\n".join(pages_txt)
                rtf_body = "{\\rtf1\\ansi\\deff0{\\fonttbl{\\f0 Times New Roman;}}\\f0\\fs28 " + _encode_rtf_text(joined) + "}"
                out_p.write_text(rtf_body, encoding="ascii", errors="ignore")
                res = register_result(out_p)
                res["message"] = f"Đã xuất sang Rich Text (.RTF){ai_note} mở trực tiếp bằng Word!"
                return jsonify(res)
            else:
                out_p = unique_output_path(f"{base}{ai_tag}.html")
                if use_ai_other:
                    body_inner = "".join(pages_html_ai)
                else:
                    body_inner = "".join(f"<section class='pg'><h3>Trang {i+1}</h3><div style='white-space:pre-wrap;line-height:1.6;'>{t.replace('&','&amp;').replace('<','&lt;')}</div></section>" for i, t in enumerate(pages_txt))
                css_h = "body{font-family:'Times New Roman',serif;max-width:900px;margin:24px auto;background:#f8fafc;color:#0f172a;padding:0 16px}.pg{background:#fff;margin-bottom:24px;padding:28px;border:1px solid #cbd5e1;border-radius:10px;box-shadow:0 4px 12px rgba(0,0,0,.05)}table{width:100%;border-collapse:collapse;margin:12px 0}th,td{border:1px solid #94a3b8;padding:6px 8px;text-align:left}th{background:#e2e8f0}"
                out_p.write_text(f"<!DOCTYPE html><html lang='vi'><head><meta charset='UTF-8'><title>{base}</title><style>{css_h}</style></head><body>{body_inner}</body></html>", encoding="utf-8")
                res = register_result(out_p)
                res["message"] = f"Đã xuất sang trang web (.HTML){ai_note}!"
                return jsonify(res)

        # 2. Microsoft Word (.DOCX) — Giữ bố cục gốc
        if fmt == "docx":
            if not HAS_PDF2DOCX:
                return jsonify({"success": False, "error": "Thiếu thư viện pdf2docx (chạy: pip install pdf2docx)."}), 400
            out_p = unique_output_path(f"{base}.docx")
            cv = Pdf2DocxConverter(info["path"])
            cv.convert(str(out_p), start=0, end=None)
            cv.close()
            res = register_result(out_p)
            res["message"] = "Đã chuyển sang Microsoft Word (.DOCX) giữ nguyên bố cục!"
            return jsonify(res)

        # 3. Microsoft Word (.DOCX) — AI Gemini 4 Pro / Hydrogen ĐA LUỒNG TỐC ĐỘ CAO (xử lý PDF scan, bảng biểu & giữ nguyên hình ảnh nhúng!)
        if fmt in ("docx_ai", "docx_ai_fast"):
            if not HAS_PYTHON_DOCX:
                return jsonify({"success": False, "error": "Thiếu thư viện python-docx."}), 400
            if not HAS_GENAI:
                return jsonify({"success": False, "error": "Thiếu thư viện google-genai (chạy: pip install -U google-genai)."}), 400
            if not has_active_gemini_key():
                return jsonify({"success": False, "need_api_key": True, "error": "Bạn chưa nhập Gemini API Key! Hãy nhập API Key của bạn (từ aistudio.google.com) để dùng chức năng chuyển đổi AI."}), 400
            is_fast_word = (fmt == "docx_ai_fast")
            out_p = unique_output_path(f"{base}_Word_AI_{'Nhanh' if is_fast_word else 'Pro'}.docx")
            page_jobs = []
            page_embedded_imgs: Dict[int, List[bytes]] = {}
            with fitz.open(info["path"]) as doc:
                for i, p in enumerate(doc):
                    # 160 DPI tối ưu tốc độ upload lên AI gấp 3x mà vẫn siêu sắc nét cho chữ Tiếng Việt
                    pix = p.get_pixmap(dpi=160, alpha=False)
                    im = Image.frombytes("RGB", [pix.width, pix.height], pix.samples)
                    im.thumbnail((1350, 1350), Image.Resampling.LANCZOS)
                    page_jobs.append((i, im))

                    # Trích xuất hình ảnh minh họa thực sự nhúng trong trang PDF (bỏ qua ảnh scan toàn trang)
                    figs = []
                    try:
                        p_area = max(1.0, p.rect.width * p.rect.height)
                        for im_info in p.get_images(full=True):
                            xref = im_info[0]
                            rects = p.get_image_rects(xref)
                            if not rects:
                                continue
                            r0 = rects[0]
                            area_ratio = (r0.width * r0.height) / p_area
                            # Bỏ qua ảnh nền scan chiếm >78% trang và icon cực nhỏ <0.8% trang
                            if 0.012 <= area_ratio <= 0.78 and r0.width >= 55 and r0.height >= 45:
                                base_im = doc.extract_image(xref)
                                if base_im and base_im.get("image"):
                                    figs.append(base_im["image"])
                    except Exception:
                        pass
                    if figs:
                        page_embedded_imgs[i] = figs[:4]

            word_ai_prompt = (
                "Bạn là chuyên gia số hóa tài liệu hành chính & kỹ thuật Việt Nam. "
                "Đọc chính xác 100% nội dung các trang PDF (kể cả trang scan/ảnh chụp) và trả về JSON theo đúng cấu trúc:\n"
                '{"pages":[{"page":1,"blocks":[{"type":"heading|paragraph|table","align":"left|center|right|justify","bold":false,"text":"...","rows":[["Cột 1","Cột 2"]]}]}]}\n'
                "Quy tắc: Giữ nguyên thứ tự đọc, nhận diện đúng bảng biểu vào type='table' với mảng rows, căn giữa Quốc hiệu/Tiêu ngữ/Tiêu đề lớn, bỏ rác viền scan."
            )

            batches = [page_jobs[s:s + 2] for s in range(0, len(page_jobs), 2)]

            def _worker_word_ai(batch):
                arg = [(idx + 1, im) for idx, im in batch]
                raw = run_gemini_vision_ocr(arg, word_ai_prompt, as_json=True, prefer_fast=is_fast_word)
                try:
                    obj = _extract_json_block(raw)
                    return batch[0][0], (obj.get("pages") if isinstance(obj, dict) else []) or []
                except Exception:
                    return batch[0][0], [{"page": batch[0][0] + 1, "blocks": [{"type": "paragraph", "align": "justify", "bold": False, "text": ln} for ln in raw.splitlines() if ln.strip()]}]

            parsed_batches: Dict[int, List[Dict[str, Any]]] = {}
            with ThreadPoolExecutor(max_workers=min(4, max(1, len(batches)))) as ex:
                for start_i, pages_data in ex.map(_worker_word_ai, batches):
                    parsed_batches[start_i] = pages_data

            d = Document()
            sec = d.sections[0]
            sec.page_width, sec.page_height = Cm(21.0), Cm(29.7)
            sec.top_margin, sec.bottom_margin, sec.left_margin, sec.right_margin = Cm(2.0), Cm(2.0), Cm(2.8), Cm(1.5)

            align_map = {
                "center": WD_ALIGN_PARAGRAPH.CENTER,
                "right": WD_ALIGN_PARAGRAPH.RIGHT,
                "left": WD_ALIGN_PARAGRAPH.LEFT,
                "justify": WD_ALIGN_PARAGRAPH.JUSTIFY,
            }

            def _style_run_vn(run, size_pt=13.5, bold=False):
                run.font.name = "Times New Roman"
                run.font.size = Pt(size_pt)
                run.bold = bool(bold)
                rPr = run._r.get_or_add_rPr()
                rFonts = rPr.find(qn("w:rFonts")) or OxmlElement("w:rFonts")
                if rFonts.getparent() is None:
                    rPr.insert(0, rFonts)
                for attr in ("w:ascii", "w:hAnsi", "w:cs", "w:eastAsia"):
                    rFonts.set(qn(attr), "Times New Roman")

            def _set_table_borders(tbl):
                tblPr = tbl._tbl.tblPr
                borders = parse_xml(f'<w:tblBorders {nsdecls("w")}><w:top w:val="single" w:sz="4" w:color="64748B"/><w:left w:val="single" w:sz="4" w:color="64748B"/><w:bottom w:val="single" w:sz="4" w:color="64748B"/><w:right w:val="single" w:sz="4" w:color="64748B"/><w:insideH w:val="single" w:sz="4" w:color="CBD5E1"/><w:insideV w:val="single" w:sz="4" w:color="CBD5E1"/></w:tblBorders>')
                tblPr.append(borders)

            total_imgs_added = 0
            for start_i in sorted(parsed_batches.keys()):
                for p_idx_rel, p_obj in enumerate(parsed_batches[start_i]):
                    real_p_idx = int(p_obj.get("page", start_i + p_idx_rel + 1)) - 1
                    for blk in (p_obj.get("blocks") or []):
                        btype = (blk.get("type") or "paragraph").lower()
                        if btype == "table" and blk.get("rows"):
                            rows_data = [r for r in blk["rows"] if isinstance(r, list) and r]
                            if not rows_data:
                                continue
                            ncols = max(len(r) for r in rows_data)
                            tbl = d.add_table(rows=len(rows_data), cols=ncols)
                            tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
                            _set_table_borders(tbl)
                            for r_i, row_vals in enumerate(rows_data):
                                for c_i in range(ncols):
                                    val = str(row_vals[c_i]).strip() if c_i < len(row_vals) and row_vals[c_i] is not None else ""
                                    cell = tbl.cell(r_i, c_i)
                                    cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
                                    cp = cell.paragraphs[0]
                                    cp.paragraph_format.space_before = Pt(2)
                                    cp.paragraph_format.space_after = Pt(2)
                                    _style_run_vn(cp.add_run(val), size_pt=12.0, bold=(r_i == 0))
                        else:
                            txt = (blk.get("text") or "").strip()
                            if not txt:
                                continue
                            p = d.add_paragraph()
                            p.alignment = align_map.get((blk.get("align") or "justify").lower(), WD_ALIGN_PARAGRAPH.JUSTIFY)
                            if p.alignment == WD_ALIGN_PARAGRAPH.JUSTIFY:
                                p.paragraph_format.first_line_indent = Cm(1.0)
                            p.paragraph_format.space_after = Pt(4)
                            p.paragraph_format.line_spacing = 1.15
                            is_hd = (btype == "heading")
                            _style_run_vn(p.add_run(txt), size_pt=(14.5 if is_hd else 13.5), bold=(is_hd or bool(blk.get("bold"))))

                    # Chèn hình ảnh nhúng thực tế của trang vào Word
                    for fig_b in page_embedded_imgs.get(real_p_idx, []):
                        try:
                            im_pil = _flatten_to_rgb(Image.open(io.BytesIO(fig_b)))
                            buf_im = io.BytesIO()
                            im_pil.save(buf_im, format="PNG")
                            buf_im.seek(0)
                            pic_p = d.add_paragraph()
                            pic_p.alignment = WD_ALIGN_PARAGRAPH.CENTER
                            pic_p.add_run().add_picture(buf_im, width=Cm(14.5))
                            total_imgs_added += 1
                        except Exception:
                            pass

            d.save(str(out_p))
            res = register_result(out_p)
            img_note = f", giữ nguyên {total_imgs_added} hình ảnh nhúng" if total_imgs_added else ""
            res["message"] = f"Đã xuất Word (.DOCX) bằng {LAST_USED_GEMINI_MODEL} (đa luồng, bảng biểu chuẩn{img_note})!"
            return jsonify(res)

        # 4. Microsoft Excel (.XLSX) — AI Gemini 4 Pro / Hydrogen (chuẩn cả Scan/Ảnh chụp) HOẶC Trích xuất gốc nhanh
        if fmt in ("xlsx", "xlsx_ai", "xlsx_ai_fast"):
            if not HAS_OPENPYXL:
                return jsonify({"success": False, "error": "Cần cài thêm thư viện openpyxl để xuất Excel (.xlsx): pip install openpyxl"}), 400

            thin_side = XlSide(style="thin", color="CBD5E1")
            cell_border = XlBorder(left=thin_side, right=thin_side, top=thin_side, bottom=thin_side)

            def _parse_excel_cell_val(raw_val):
                if raw_val is None:
                    return "", None
                if isinstance(raw_val, (int, float)):
                    return raw_val, ("#,##0" if isinstance(raw_val, int) else "#,##0.##")
                s = str(raw_val).strip()
                if not s:
                    return "", None
                # Nhận diện số nguyên / thập phân định dạng VN (vd: 1.250.000 hoặc 12,5 hoặc 450000) để chỉnh sửa tính toán ngay trong Excel!
                if re.fullmatch(r"-?\d{1,3}(?:\.\d{3})+(?:,\d+)?", s):
                    num_s = s.replace(".", "").replace(",", ".")
                    try:
                        val_f = float(num_s)
                        return (int(val_f), "#,##0") if val_f.is_integer() else (val_f, "#,##0.##")
                    except ValueError:
                        pass
                elif re.fullmatch(r"-?\d+(?:[.,]\d+)?", s) and not (len(s) > 1 and s.startswith("0") and "." not in s and "," not in s):
                    num_s = s.replace(",", ".")
                    try:
                        val_f = float(num_s)
                        return (int(val_f), "#,##0") if val_f.is_integer() else (val_f, "#,##0.##")
                    except ValueError:
                        pass
                return s, None

            if fmt in ("xlsx_ai", "xlsx_ai_fast"):
                if not HAS_GENAI:
                    return jsonify({"success": False, "error": "Thiếu thư viện google-genai (chạy: pip install -U google-genai)."}), 400
                if not has_active_gemini_key():
                    return jsonify({"success": False, "need_api_key": True, "error": "Bạn chưa nhập Gemini API Key! Hãy nhập API Key của bạn (từ aistudio.google.com) để dùng chức năng chuyển đổi AI."}), 400
                is_fast_xl = (fmt == "xlsx_ai_fast")
                out_p = unique_output_path(f"{base}_Excel_AI_{'Nhanh' if is_fast_xl else 'Pro'}.xlsx")
                page_jobs = []
                with fitz.open(info["path"]) as doc:
                    for i, p in enumerate(doc):
                        pix = p.get_pixmap(dpi=180, alpha=False)
                        im = Image.frombytes("RGB", [pix.width, pix.height], pix.samples)
                        im.thumbnail((1500, 1500), Image.Resampling.LANCZOS)
                        page_jobs.append((i, im))

                xl_prompt = (
                    "Bạn là chuyên gia trích xuất dữ liệu bảng tính Excel từ tài liệu PDF (kể cả PDF scan, bảng chụp ảnh, hóa đơn, dự toán, bảng tổng hợp). "
                    "Hãy đọc chính xác 100% tiêu đề, các cột, các hàng, số liệu và đơn vị trên trang này rồi trả về JSON:\n"
                    '{"sheet_title":"Trang_1","header_rows":1,"rows":[["STT","Nội dung","ĐVT","Số lượng","Đơn giá","Thành tiền"],["1","...","m2","10","50000","500000"]]}\n'
                    "Quy tắc: Giữ đúng số cột thẳng hàng giữa mọi dòng; nếu trang có nhiều bảng, cách nhau bằng 1 dòng trống []; giữ nguyên số liệu chính xác tuyệt đối để người dùng chỉnh sửa và tính tổng trong Excel."
                )

                def _worker_xl_ai(item):
                    idx, im = item
                    raw = run_gemini_vision_ocr([(idx + 1, im)], xl_prompt, as_json=True, prefer_fast=is_fast_xl)
                    try:
                        obj = _extract_json_block(raw)
                        if isinstance(obj, dict):
                            return idx, obj
                    except Exception:
                        pass
                    rows_fb = [[ln.strip()] for ln in raw.splitlines() if ln.strip()]
                    return idx, {"sheet_title": f"Trang_{idx+1}", "header_rows": 1, "rows": rows_fb}

                xl_pages: Dict[int, Dict[str, Any]] = {}
                with ThreadPoolExecutor(max_workers=min(4, max(1, len(page_jobs)))) as ex:
                    for idx, obj in ex.map(_worker_xl_ai, page_jobs):
                        xl_pages[idx] = obj

                wb = openpyxl.Workbook()
                wb.remove(wb.active)
                for idx in sorted(xl_pages.keys()):
                    obj = xl_pages[idx]
                    raw_title = re.sub(r'[\\/*?:\[\]]+', "_", str(obj.get("sheet_title") or f"Trang_{idx+1}")).strip()[:28]
                    sheet_name = f"T{idx+1}_{raw_title}"[:31] if raw_title and raw_title != f"Trang_{idx+1}" else f"Trang_{idx+1}"
                    ws = wb.create_sheet(title=sheet_name)
                    hdr_rows = int(obj.get("header_rows", 1) or 1)
                    rows_data = obj.get("rows") or []
                    for r_i, row_vals in enumerate(rows_data, start=1):
                        if not isinstance(row_vals, list):
                            row_vals = [row_vals]
                        for c_i, raw_v in enumerate(row_vals, start=1):
                            val_conv, num_fmt = _parse_excel_cell_val(raw_v)
                            cell = ws.cell(row=r_i, column=c_i, value=val_conv)
                            cell.border = cell_border
                            if num_fmt:
                                cell.number_format = num_fmt
                                cell.alignment = XlAlign(horizontal="right", vertical="center", wrap_text=True)
                            else:
                                cell.alignment = XlAlign(vertical="center", wrap_text=True)
                            if r_i <= hdr_rows:
                                cell.font = XlFont(bold=True, name="Times New Roman", size=11, color="0F172A")
                                cell.fill = XlFill("solid", fgColor="DBEAFE")
                                cell.alignment = XlAlign(horizontal="center", vertical="center", wrap_text=True)
                            else:
                                cell.font = XlFont(name="Times New Roman", size=11)
                    if rows_data and hdr_rows >= 1:
                        ws.freeze_panes = f"A{hdr_rows + 1}"
                    for col_cells in ws.columns:
                        max_len = max((len(str(c.value or "")) for c in col_cells), default=10)
                        ws.column_dimensions[col_cells[0].column_letter].width = min(max(11, max_len + 3), 52)
                wb.save(str(out_p))
                res = register_result(out_p)
                res["message"] = f"Đã xuất Excel (.XLSX) chuẩn số liệu chỉnh sửa bằng {LAST_USED_GEMINI_MODEL} ({len(xl_pages)} trang)!"
                return jsonify(res)

            # Chế độ Excel gốc nhanh (PyMuPDF find_tables)
            out_p = unique_output_path(f"{base}.xlsx")
            wb = openpyxl.Workbook()
            wb.remove(wb.active)
            with fitz.open(info["path"]) as doc:
                for p_idx, page in enumerate(doc):
                    ws = wb.create_sheet(title=f"Trang_{p_idx + 1}")
                    row_cursor = 1
                    extracted_any_table = False
                    try:
                        tabs = page.find_tables()
                        if tabs and tabs.tables:
                            for tb in tabs.tables:
                                rows_data = tb.extract()
                                if rows_data:
                                    extracted_any_table = True
                                    for r_i, row_vals in enumerate(rows_data):
                                        for c_i, val in enumerate(row_vals, start=1):
                                            val_conv, num_fmt = _parse_excel_cell_val(val)
                                            cell = ws.cell(row=row_cursor, column=c_i, value=val_conv)
                                            cell.border = cell_border
                                            if num_fmt:
                                                cell.number_format = num_fmt
                                            cell.alignment = XlAlign(wrap_text=True, vertical="center")
                                            if r_i == 0:
                                                cell.font = XlFont(bold=True, name="Times New Roman", size=11)
                                                cell.fill = XlFill("solid", fgColor="E2E8F0")
                                            else:
                                                cell.font = XlFont(name="Times New Roman", size=11)
                                        row_cursor += 1
                                    row_cursor += 1
                    except Exception:
                        pass
                    if not extracted_any_table:
                        for ln in (page.get_text("text") or "").splitlines():
                            clean = ln.strip()
                            if clean:
                                cols = re.split(r"\s{2,}|\t", clean)
                                for c_i, val in enumerate(cols, start=1):
                                    val_conv, num_fmt = _parse_excel_cell_val(val)
                                    c = ws.cell(row=row_cursor, column=c_i, value=val_conv)
                                    c.border = cell_border
                                    if num_fmt:
                                        c.number_format = num_fmt
                                    c.font = XlFont(name="Times New Roman", size=11)
                                row_cursor += 1
                    for col_cells in ws.columns:
                        max_len = max((len(str(c.value or "")) for c in col_cells), default=10)
                        ws.column_dimensions[col_cells[0].column_letter].width = min(max(12, max_len + 3), 55)
            wb.save(str(out_p))
            res = register_result(out_p)
            res["message"] = "Đã chuyển đổi PDF sang Microsoft Excel (.XLSX) tự động nhận diện bảng biểu!"
            return jsonify(res)

        # 5. Microsoft PowerPoint (.PPTX) — AI Gemini (Slide chỉnh sửa trực tiếp chữ & bảng!) HOẶC Ảnh Slide gốc
        if fmt in ("pptx", "pptx_ai", "pptx_ai_fast"):
            if not HAS_PPTX:
                return jsonify({"success": False, "error": "Cần cài thêm thư viện python-pptx để xuất PowerPoint (.pptx): pip install python-pptx"}), 400

            if fmt in ("pptx_ai", "pptx_ai_fast"):
                if not HAS_GENAI:
                    return jsonify({"success": False, "error": "Thiếu thư viện google-genai (chạy: pip install -U google-genai)."}), 400
                if not has_active_gemini_key():
                    return jsonify({"success": False, "need_api_key": True, "error": "Bạn chưa nhập Gemini API Key! Hãy nhập API Key của bạn (từ aistudio.google.com) để dùng chức năng chuyển đổi AI."}), 400
                from pptx.util import Pt as PptPt
                from pptx.dml.color import RGBColor as PptRGB
                is_fast_pp = (fmt == "pptx_ai_fast")
                out_p = unique_output_path(f"{base}_PowerPoint_AI_{'Nhanh' if is_fast_pp else 'Chuan'}.pptx")
                page_jobs = []
                with fitz.open(info["path"]) as doc:
                    for i, p in enumerate(doc):
                        pix = p.get_pixmap(dpi=160, alpha=False)
                        im = Image.frombytes("RGB", [pix.width, pix.height], pix.samples)
                        im.thumbnail((1350, 1350), Image.Resampling.LANCZOS)
                        page_jobs.append((i, im))

                pp_prompt = (
                    "Bạn là chuyên gia thiết kế bài thuyết trình PowerPoint. Hãy đọc nội dung trang PDF này (kể cả scan/ảnh chụp) "
                    "và chuyển thành cấu trúc Slide có thể chỉnh sửa được trong PowerPoint theo đúng JSON:\n"
                    '{"title":"Tiêu đề chính của trang","subtitle":"Phụ đề ngắn (nếu có)","bullets":["Ý chính 1","Ý chính 2"],"table":[["Cột 1","Cột 2"],["Dữ liệu 1","Dữ liệu 2"]]}\n'
                    "Quy tắc: Giữ nguyên đầy đủ số liệu & ý chính bằng tiếng Việt chuẩn; nếu trang không có bảng thì để \"table\": []."
                )

                def _worker_pp_ai(item):
                    idx, im = item
                    raw = run_gemini_vision_ocr([(idx + 1, im)], pp_prompt, as_json=True, prefer_fast=is_fast_pp)
                    try:
                        obj = _extract_json_block(raw)
                        if isinstance(obj, dict):
                            return idx, obj
                    except Exception:
                        pass
                    lns = [l.strip() for l in raw.splitlines() if l.strip()]
                    return idx, {"title": lns[0] if lns else f"Trang {idx+1}", "subtitle": "", "bullets": lns[1:12], "table": []}

                pp_pages: Dict[int, Dict[str, Any]] = {}
                with ThreadPoolExecutor(max_workers=min(4, max(1, len(page_jobs)))) as ex:
                    for idx, obj in ex.map(_worker_pp_ai, page_jobs):
                        pp_pages[idx] = obj

                prs = Presentation()
                prs.slide_width = Inches(13.333)
                prs.slide_height = Inches(7.5)
                blank_layout = prs.slide_layouts[6]

                for idx in sorted(pp_pages.keys()):
                    obj = pp_pages[idx]
                    slide = prs.slides.add_slide(blank_layout)
                    # Thanh tiêu đề xanh chuyên nghiệp
                    hdr_bar = slide.shapes.add_shape(1, Inches(0), Inches(0), Inches(13.333), Inches(1.25))
                    hdr_bar.fill.solid()
                    hdr_bar.fill.fore_color.rgb = PptRGB(15, 76, 129)
                    hdr_bar.line.fill.background()

                    tb_t = slide.shapes.add_textbox(Inches(0.55), Inches(0.16), Inches(12.2), Inches(0.95))
                    tf_t = tb_t.text_frame
                    tf_t.word_wrap = True
                    p_t = tf_t.paragraphs[0]
                    p_t.text = str(obj.get("title") or f"Trang {idx+1}")[:140]
                    p_t.font.name = "Times New Roman"
                    p_t.font.size = PptPt(24)
                    p_t.font.bold = True
                    p_t.font.color.rgb = PptRGB(255, 255, 255)
                    if obj.get("subtitle"):
                        p_sub = tf_t.add_paragraph()
                        p_sub.text = str(obj.get("subtitle"))[:160]
                        p_sub.font.name = "Times New Roman"
                        p_sub.font.size = PptPt(13)
                        p_sub.font.color.rgb = PptRGB(219, 234, 254)

                    bullets = [str(b).strip() for b in (obj.get("bullets") or []) if str(b).strip()]
                    tbl_rows = [r for r in (obj.get("table") or []) if isinstance(r, list) and r]
                    top_cursor = 1.48

                    if bullets:
                        bh = 2.6 if tbl_rows else 5.5
                        tb_b = slide.shapes.add_textbox(Inches(0.6), Inches(top_cursor), Inches(12.1), Inches(bh))
                        tf_b = tb_b.text_frame
                        tf_b.word_wrap = True
                        for bi, btxt in enumerate(bullets[:14]):
                            pb = tf_b.paragraphs[0] if bi == 0 else tf_b.add_paragraph()
                            pb.text = f"• {btxt}"
                            pb.space_after = PptPt(6)
                            pb.font.name = "Times New Roman"
                            pb.font.size = PptPt(15 if len(bullets) <= 8 else 13)
                            pb.font.color.rgb = PptRGB(15, 23, 42)
                        top_cursor += bh + 0.15

                    if tbl_rows:
                        nrows = min(len(tbl_rows), 14)
                        ncols = min(max(len(r) for r in tbl_rows[:nrows]), 10)
                        if nrows >= 1 and ncols >= 1:
                            t_shape = slide.shapes.add_table(nrows, ncols, Inches(0.6), Inches(top_cursor), Inches(12.1), Inches(max(1.8, 7.1 - top_cursor)))
                            tbl = t_shape.table
                            for r_i in range(nrows):
                                for c_i in range(ncols):
                                    val = str(tbl_rows[r_i][c_i]).strip() if c_i < len(tbl_rows[r_i]) and tbl_rows[r_i][c_i] is not None else ""
                                    cell = tbl.cell(r_i, c_i)
                                    cell.text = val
                                    for cp in cell.text_frame.paragraphs:
                                        cp.font.name = "Times New Roman"
                                        cp.font.size = PptPt(11.5)
                                        cp.font.bold = (r_i == 0)

                prs.save(str(out_p))
                res = register_result(out_p)
                res["message"] = f"Đã xuất PowerPoint (.PPTX) chỉnh sửa được chữ & bảng bằng {LAST_USED_GEMINI_MODEL} ({len(pp_pages)} slide)!"
                return jsonify(res)

            out_p = unique_output_path(f"{base}.pptx")
            prs = Presentation()
            blank_layout = prs.slide_layouts[6]
            with fitz.open(info["path"]) as doc:
                if len(doc) > 0:
                    r0 = doc[0].rect
                    prs.slide_width = Inches(r0.width / 72.0)
                    prs.slide_height = Inches(r0.height / 72.0)
                for page in doc:
                    pix = page.get_pixmap(dpi=min(dpi, 220), alpha=False)
                    im = Image.frombytes("RGB", [pix.width, pix.height], pix.samples) if HAS_PIL else None
                    buf = io.BytesIO()
                    if im:
                        im.save(buf, format="PNG", optimize=True)
                    else:
                        buf.write(pix.tobytes("png"))
                    buf.seek(0)
                    slide = prs.slides.add_slide(blank_layout)
                    slide.shapes.add_picture(buf, 0, 0, width=prs.slide_width, height=prs.slide_height)
            prs.save(str(out_p))
            res = register_result(out_p)
            res["message"] = f"Đã xuất PDF sang Microsoft PowerPoint (.PPTX) sắc nét!"
            return jsonify(res)

        # 6. Ảnh (JPG / PNG / BMP / TIFF) — Hỗ trợ chế độ Gemini AI (Tự xoay thẳng + Lọc trang trắng + Làm sạch nền & tăng nét!)
        if fmt in ("jpg", "jpeg", "png", "bmp", "tiff", "jpg_ai", "png_ai", "tiff_ai"):
            use_ai_img = fmt.endswith("_ai")
            fmt_raw = fmt.replace("_ai", "")
            fmt_norm = "jpg" if fmt_raw == "jpeg" else fmt_raw
            if not HAS_PIL:
                return jsonify({"success": False, "error": "Thiếu thư viện Pillow."}), 400

            out_imgs: List[Tuple[int, "Image.Image"]] = []
            use_dpi = max(dpi, 220) if use_ai_img else dpi
            with fitz.open(info["path"]) as doc:
                total_p = len(doc)
                for i, page in enumerate(doc):
                    pix = page.get_pixmap(dpi=use_dpi, alpha=False)
                    im = _flatten_to_rgb(Image.frombytes("RGB", [pix.width, pix.height], pix.samples))
                    if use_ai_img:
                        # 1. Tự nhận diện & xoay thẳng ảnh nếu bị nằm ngang / ngược đầu (tận dụng động cơ 4 tầng kèm Gemini AI)
                        try:
                            deg_cw, _ = _detect_page_upright_rotation_cw(info["path"], i, use_ai=has_active_gemini_key())
                            if deg_cw in (90, 180, 270):
                                im = im.rotate(-deg_cw, expand=True)
                        except Exception:
                            pass
                        # 2. Tự làm sạch nền, khử bóng & tăng nét chữ bằng OpenCV
                        try:
                            clean_b = enhance_scan_page_image(im, mode="clean_scan")
                            im = _flatten_to_rgb(Image.open(io.BytesIO(clean_b)))
                        except Exception:
                            pass
                    out_imgs.append((i + 1, im))

            ai_tag = "_AI_Net" if use_ai_img else ""
            ai_msg = " (AI tự xoay thẳng & làm sạch nét)" if use_ai_img else ""
            if fmt_norm == "tiff":
                out_p = unique_output_path(f"{base}{ai_tag}.tif")
                ims = [im for _, im in out_imgs]
                ims[0].save(out_p, format="TIFF", save_all=True, append_images=ims[1:], compression="tiff_lzw", dpi=(use_dpi, use_dpi))
                res = register_result(out_p)
                res["message"] = f"Đã xuất Multi-page TIFF{ai_msg} ({len(ims)} trang, {use_dpi} DPI, nén LZW)!"
                return jsonify(res)

            pil_fmt = {"jpg": "JPEG", "png": "PNG", "bmp": "BMP"}[fmt_norm]
            save_kw = {"quality": 95, "subsampling": 0, "optimize": True} if fmt_norm == "jpg" else ({"optimize": True} if fmt_norm == "png" else {})
            if len(out_imgs) == 1:
                out_p = unique_output_path(f"{base}{ai_tag}_trang_1.{fmt_norm}")
                out_imgs[0][1].save(out_p, format=pil_fmt, dpi=(use_dpi, use_dpi), **save_kw)
                res = register_result(out_p)
                res["message"] = f"Đã xuất ảnh {fmt_norm.upper()}{ai_msg} ({use_dpi} DPI)!"
                return jsonify(res)
            out_zip = unique_output_path(f"{base}{ai_tag}_{fmt_norm.upper()}.zip")
            with zipfile.ZipFile(out_zip, "w", zipfile.ZIP_DEFLATED) as zf:
                for pno, im in out_imgs:
                    b = io.BytesIO()
                    im.save(b, format=pil_fmt, dpi=(use_dpi, use_dpi), **save_kw)
                    zf.writestr(f"{base}_trang_{pno:02d}.{fmt_norm}", b.getvalue())
            res = register_result(out_zip)
            res["message"] = f"Đã xuất {len(out_imgs)} trang sang ảnh {fmt_norm.upper()}{ai_msg} ({use_dpi} DPI) và đóng gói ZIP!"
            return jsonify(res)

        return jsonify({"success": False, "error": "Định dạng xuất không hỗ trợ."}), 400
    except Exception as e:
        return jsonify({"success": False, "error": str(e)}), 500


@app.route("/api/tool/clean_logo_preview", methods=["POST"])
def api_clean_logo_preview():
    f = request.files.get("logo")
    if not f:
        return jsonify({"success": False, "error": "Vui lòng chọn ảnh logo."}), 400
    try:
        cleaned = auto_clean_logo_image(
            f.read(),
            sensitivity=int(request.form.get("sensitivity", 34) or 34),
            remove_inner_bg=request.form.get("remove_inner", "false") == "true",
            opacity=float(request.form.get("opacity", 1.0) or 1.0),
            angle=float(request.form.get("angle", 0.0) or 0.0),
            auto_trim=True
        )
        return jsonify({"success": True, "data_url": "data:image/png;base64," + base64.b64encode(cleaned).decode("ascii")})
    except Exception as e:
        return jsonify({"success": False, "error": str(e)}), 500


@app.route("/api/doc/<doc_id>/apply_watermark", methods=["POST"])
def api_doc_apply_watermark(doc_id):
    info = OPEN_DOCS.get(doc_id)
    if not info or not os.path.exists(info["path"]):
        return jsonify({"success": False, "error": "Phiên tài liệu không tồn tại."}), 404
    logo_f = request.files.get("logo")
    wm_text = request.form.get("text", "").strip()
    if not logo_f and not wm_text:
        return jsonify({"success": False, "error": "Vui lòng chọn Logo bản quyền hoặc nhập dòng chữ."}), 400
    tmp_out = TEMP_WORK_DIR / f"wm_{uuid.uuid4().hex}.pdf"
    vn_font = get_vietnamese_font_path(bold=True)
    try:
        with fitz.open(info["path"]) as doc:
            if logo_f:
                cleaned = auto_clean_logo_image(
                    logo_f.read(),
                    sensitivity=int(request.form.get("sensitivity", 34) or 34),
                    remove_inner_bg=request.form.get("remove_inner", "false") == "true",
                    opacity=float(request.form.get("opacity", 0.28) or 0.28),
                    angle=float(request.form.get("angle", 0) or 0),
                    auto_trim=True
                )
                _stamp_logo_on_doc(doc, cleaned, position=request.form.get("position", "center"), scale_pct=float(request.form.get("scale_pct", 38) or 38))
            if wm_text:
                rgb = hex_to_rgb01(request.form.get("color", "#DC2626"))
                fsize = float(request.form.get("font_size", 40) or 40)
                op = float(request.form.get("text_opacity", 0.22) or 0.22)
                for page in doc:
                    pw, ph = page.rect.width, page.rect.height
                    fname = "helv"
                    if vn_font:
                        try:
                            page.insert_font(fontname="vn_wm", fontfile=vn_font)
                            fname = "vn_wm"
                        except Exception:
                            pass
                    center = fitz.Point(pw / 2, ph / 2)
                    tw = len(wm_text) * fsize * 0.52
                    try:
                        page.insert_text(fitz.Point(center.x - tw/2, center.y), wm_text, fontname=fname, fontsize=fsize, color=rgb, fill_opacity=op, morph=(center, fitz.Matrix(45)), overlay=True)
                    except TypeError:
                        page.insert_text(fitz.Point(center.x - tw/2, center.y), wm_text, fontname=fname, fontsize=fsize, color=rgb, morph=(center, fitz.Matrix(45)), overlay=True)
            doc.save(tmp_out, garbage=3, deflate=True)
        _push_doc_snapshot(doc_id, "Đóng dấu bản quyền")
        _safe_replace_file(tmp_out, info["path"])
        _invalidate_doc_caches(doc_id)
        return jsonify({"success": True, "message": "Đã đóng dấu bản quyền lên toàn bộ tài liệu!"})
    except Exception as e:
        return jsonify({"success": False, "error": str(e)}), 500


@app.route("/api/doc/<doc_id>/apply_header_footer", methods=["POST"])
def api_doc_apply_header_footer(doc_id):
    info = OPEN_DOCS.get(doc_id)
    if not info or not os.path.exists(info["path"]):
        return jsonify({"success": False, "error": "Phiên tài liệu không tồn tại."}), 404
    data = request.get_json(silent=True) or {}
    h_txt = (data.get("header_text") or "").strip()
    f_txt = (data.get("footer_text") or "").strip()
    add_num = bool(data.get("add_page_num", True))
    num_pos = data.get("num_pos", "bottom_center")
    color = hex_to_rgb01(data.get("color", "#334155"))
    vn_font = get_vietnamese_font_path(bold=False)
    tmp_out = TEMP_WORK_DIR / f"hf_{uuid.uuid4().hex}.pdf"
    try:
        with fitz.open(info["path"]) as doc:
            total = len(doc)
            for idx, page in enumerate(doc):
                pw, ph = page.rect.width, page.rect.height
                fname = "helv"
                if vn_font:
                    try:
                        page.insert_font(fontname="vn_hf", fontfile=vn_font)
                        fname = "vn_hf"
                    except Exception:
                        pass
                if h_txt:
                    page.insert_text(fitz.Point(36, 26), h_txt, fontname=fname, fontsize=10.5, color=color, overlay=True)
                if f_txt:
                    page.insert_text(fitz.Point(36, ph - 20), f_txt, fontname=fname, fontsize=10.5, color=color, overlay=True)
                if add_num:
                    lbl = f"Trang {idx + 1} / {total}"
                    pt = fitz.Point(pw - 96, ph - 20) if num_pos == "bottom_right" else (fitz.Point(pw/2 - 34, 26) if num_pos == "top_center" else fitz.Point(pw/2 - 34, ph - 20))
                    page.insert_text(pt, lbl, fontname=fname, fontsize=10.5, color=color, overlay=True)
            doc.save(tmp_out, garbage=3, deflate=True)
        _push_doc_snapshot(doc_id, "Đầu/Chân trang & Số trang")
        _safe_replace_file(tmp_out, info["path"])
        _invalidate_doc_caches(doc_id)
        return jsonify({"success": True, "message": "Đã áp dụng Đầu trang / Chân trang & Đánh số trang!"})
    except Exception as e:
        return jsonify({"success": False, "error": str(e)}), 500


@app.route("/api/doc/<doc_id>/update_meta", methods=["POST"])
def api_doc_update_meta(doc_id):
    info = OPEN_DOCS.get(doc_id)
    if not info or not os.path.exists(info["path"]):
        return jsonify({"success": False, "error": "Phiên tài liệu không tồn tại."}), 404
    data = request.get_json(silent=True) or {}
    tmp_out = TEMP_WORK_DIR / f"meta_{uuid.uuid4().hex}.pdf"
    try:
        with fitz.open(info["path"]) as doc:
            if data.get("scrub_all"):
                doc.set_metadata({})
            else:
                doc.set_metadata({
                    "title": data.get("title", ""),
                    "author": data.get("author", ""),
                    "subject": data.get("subject", ""),
                    "keywords": data.get("keywords", ""),
                    "creator": "RinPDF Pro v5.2.0 - Tiến Phạm"
                })
            doc.save(tmp_out, garbage=4, deflate=True)
        _safe_replace_file(tmp_out, info["path"])
        updated, _ = _inspect_doc_session(doc_id, Path(info["path"]), info["filename"])
        updated["message"] = "Đã xóa sạch siêu dữ liệu!" if data.get("scrub_all") else "Đã cập nhật siêu dữ liệu (Metadata)!"
        return jsonify(updated)
    except Exception as e:
        return jsonify({"success": False, "error": str(e)}), 500


@app.route("/api/doc/<doc_id>/protect_doc", methods=["POST"])
def api_doc_protect_doc(doc_id):
    info = OPEN_DOCS.get(doc_id)
    if not info or not os.path.exists(info["path"]):
        return jsonify({"success": False, "error": "Phiên tài liệu không tồn tại."}), 404
    data = request.get_json(silent=True) or {}
    pw = data.get("password", "")
    if not pw:
        return jsonify({"success": False, "error": "Vui lòng nhập mật khẩu."}), 400
    base = os.path.splitext(info["filename"])[0]
    out_path = unique_output_path(f"{base}_protected.pdf")
    try:
        perms = fitz.PDF_PERM_ACCESSIBILITY
        if data.get("allow_print", True):
            perms |= fitz.PDF_PERM_PRINT
        if data.get("allow_copy", False):
            perms |= fitz.PDF_PERM_COPY
        with fitz.open(info["path"]) as doc:
            doc.save(out_path, encryption=fitz.PDF_ENCRYPT_AES_256, user_pw=pw, owner_pw=pw, permissions=perms)
        res = register_result(out_path)
        res["message"] = "Đã mã hóa bảo mật PDF chuẩn AES-256!"
        return jsonify(res)
    except Exception as e:
        return jsonify({"success": False, "error": str(e)}), 500


@app.route("/api/tool/unlock_pdf", methods=["POST"])
def api_tool_unlock_pdf():
    f = request.files.get("file")
    if not f:
        return jsonify({"success": False, "error": "Vui lòng chọn tệp PDF bị khóa."}), 400
    pw = request.form.get("password", "")
    hints = request.form.get("hints", "").strip()
    try_pins = request.form.get("try_pins", "true") == "true"
    tp = TEMP_WORK_DIR / f"unl_{uuid.uuid4().hex}.pdf"
    f.save(tp)
    base = os.path.splitext(safe_filename(f.filename or "doc"))[0]
    out_path = unique_output_path(f"{base}_unlocked.pdf")
    try:
        with fitz.open(tp) as doc:
            if not doc.needs_pass or doc.authenticate("") or (pw and doc.authenticate(pw)):
                doc.save(out_path, encryption=fitz.PDF_ENCRYPT_NONE, garbage=3, deflate=True)
                res = register_result(out_path)
                res["message"] = "Đã gỡ khóa PDF thành công!"
                return jsonify(res)

            candidates = []
            if hints:
                for tk in [t.strip() for t in re.split(r"[,;\n]+", hints) if t.strip()]:
                    candidates.extend([tk, tk.lower(), tk.upper(), tk.capitalize()])
                    for suf in ("123", "1234", "123456", "@123", "2024", "2025", "2026"):
                        candidates.extend([tk + suf, tk.lower() + suf])
            candidates.extend(["123456", "1234", "12345678", "0000", "1111", "admin", "admin123", "password", "dongnai", "bqlda", "hoso"])
            candidates.extend([str(y) for y in range(1950, 2036)])
            if try_pins:
                candidates.extend([f"{n:04d}" for n in range(10000)])

            tested, found = set(), None
            t0 = time.time()
            for c in candidates:
                if c in tested:
                    continue
                tested.add(c)
                if doc.authenticate(c):
                    found = c
                    break
                if time.time() - t0 > 20.0:
                    break
            if found is not None:
                doc.save(out_path, encryption=fitz.PDF_ENCRYPT_NONE, garbage=3, deflate=True)
                res = register_result(out_path)
                res["message"] = f"Khôi phục mật khẩu thành công (\"{found}\") và đã gỡ khóa tệp!"
                return jsonify(res)
            return jsonify({"success": False, "error": f"Đã thử {len(tested)} tổ hợp nhưng chưa khớp. Hãy bổ sung thêm từ khóa gợi ý."}), 400
    except Exception as e:
        return jsonify({"success": False, "error": str(e)}), 500
    finally:
        tp.unlink(missing_ok=True)




@app.route("/api/doc/<doc_id>/straighten_page", methods=["POST"])
def api_doc_straighten_page(doc_id):
    """Tự động làm phẳng & nắn thẳng trang PDF chụp/scan bị lệch (hỗ trợ cả tự động lẫn chọn 4 góc thủ công)."""
    info = OPEN_DOCS.get(doc_id)
    if not info or not os.path.exists(info["path"]):
        return jsonify({"success": False, "error": "Phiên tài liệu không tồn tại."}), 404
    data = request.get_json(silent=True) or {}
    page_idx = int(data.get("page_idx", 0))
    mode = data.get("mode", "auto_full")  # auto_full | deskew_only | manual_4pt
    apply_all = bool(data.get("apply_all", False)) and (mode != "manual_4pt")
    remove_shadow = bool(data.get("remove_shadow", True))
    manual_corners = data.get("corners")
    dpi = min(max(int(data.get("dpi", 210) or 210), 130), 300)

    tmp_out = TEMP_WORK_DIR / f"str_{uuid.uuid4().hex}.pdf"
    reports = []
    try:
        with fitz.open(info["path"]) as doc:
            targets = list(range(len(doc))) if apply_all else [page_idx]
            for idx in targets:
                if 0 <= idx < len(doc):
                    page = doc[idx]
                    pix = page.get_pixmap(dpi=dpi, alpha=False)
                    pil_im = Image.frombytes("RGB", [pix.width, pix.height], pix.samples)
                    flat_jpg, rep = straighten_and_flatten_page_image(
                        pil_im, mode=mode, remove_shadow=remove_shadow,
                        manual_corners=(manual_corners if mode == "manual_4pt" else None)
                    )
                    reports.append(rep)
                    out_im = Image.open(io.BytesIO(flat_jpg))
                    nw, nh = out_im.size
                    # Giữ tỷ lệ chuẩn A4 đẹp theo chiều dọc/ngang của trang sau khi làm phẳng
                    if rep.get("warped"):
                        aspect = nh / max(nw, 1)
                        pw = 595.28 if aspect >= 1.0 else 841.89
                        ph = pw * aspect
                    else:
                        pw, ph = page.rect.width, page.rect.height
                    np_p = doc.new_page(pno=idx, width=pw, height=ph)
                    np_p.insert_image(np_p.rect, stream=flat_jpg)
                    doc.delete_page(idx + 1)
            doc.save(tmp_out, garbage=4, deflate=True)
        _push_doc_snapshot(doc_id, "Làm phẳng & nắn thẳng trang")
        _safe_replace_file(tmp_out, info["path"])
        updated, _ = _inspect_doc_session(doc_id, Path(info["path"]), info["filename"])
        r0 = reports[0] if reports else {}
        detail = []
        if r0.get("warped"):
            detail.append("đã kéo phẳng phối cảnh 4 góc")
        if abs(float(r0.get("angle_deg", 0))) >= 0.2:
            detail.append(f"nắn thẳng góc lệch {r0['angle_deg']:+.2f}°")
        if r0.get("shadow_removed"):
            detail.append("làm phẳng ánh sáng & khử bóng")
        summary = ", ".join(detail) if detail else "đã chuẩn hóa phẳng trang"
        updated["message"] = f"Đã làm phẳng & nắn thẳng {len(targets)} trang ({summary})!"
        return jsonify(updated)
    except Exception as e:
        return jsonify({"success": False, "error": f"Lỗi làm phẳng trang: {e}"}), 500


@app.route("/api/doc/<doc_id>/inpaint_erase", methods=["POST"])
def api_doc_inpaint_erase(doc_id):
    """Tẩy vết mực siêu sạch bằng thuật toán nội suy vân giấy OpenCV TELEA ngay trên trang scan."""
    info = OPEN_DOCS.get(doc_id)
    if not info or not os.path.exists(info["path"]):
        return jsonify({"success": False, "error": "Phiên tài liệu không tồn tại."}), 404
    data = request.get_json(silent=True) or {}
    page_idx = int(data.get("page_idx", 0))
    strokes = data.get("strokes") or []
    if not strokes:
        return jsonify({"success": False, "error": "Chưa có nét cục tẩy nào trên trang này."}), 400
    tmp_out = TEMP_WORK_DIR / f"inp_{uuid.uuid4().hex}.pdf"
    try:
        with fitz.open(info["path"]) as doc:
            page = doc[page_idx]
            rect = page.rect
            pix = page.get_pixmap(dpi=210, alpha=False)
            pil_im = Image.frombytes("RGB", [pix.width, pix.height], pix.samples)
            cleaned_jpg = inpaint_ink_blots_on_page(pil_im, strokes)
            np_p = doc.new_page(pno=page_idx, width=rect.width, height=rect.height)
            np_p.insert_image(np_p.rect, stream=cleaned_jpg)
            doc.delete_page(page_idx + 1)
            doc.save(tmp_out, garbage=4, deflate=True)
        _push_doc_snapshot(doc_id, "Nội suy tẩy vết mực")
        _safe_replace_file(tmp_out, info["path"])
        updated, _ = _inspect_doc_session(doc_id, Path(info["path"]), info["filename"])
        updated["message"] = f"Đã tẩy & nội suy vân giấy đồng màu hoàn hảo cho {len(strokes)} vết mực trên Trang {page_idx + 1}!"
        return jsonify(updated)
    except Exception as e:
        return jsonify({"success": False, "error": f"Lỗi nội suy tẩy vết mực: {e}"}), 500


@app.route("/api/doc/<doc_id>/strip_signatures", methods=["POST"])
def api_doc_strip_signatures(doc_id):
    """Chỉnh sửa PDF có chữ ký số & Xóa chữ ký số hoàn toàn (hoặc gỡ khóa giữ khung ảnh) mà KHÔNG làm ảnh hưởng nội dung trang & file PDF."""
    info = OPEN_DOCS.get(doc_id)
    if not info or not os.path.exists(info["path"]):
        return jsonify({"success": False, "error": "Phiên tài liệu không tồn tại."}), 404
    data = request.get_json(silent=True) or {}
    mode = data.get("mode", "remove_all")  # remove_all | unlock_keep_visual | remove_single
    target_sig_name = (data.get("sig_name") or "").strip()
    target_page = data.get("page")  # 1-based optional

    tmp_out = TEMP_WORK_DIR / f"nosig_{uuid.uuid4().hex}.pdf"
    removed_count = 0
    try:
        with fitz.open(info["path"]) as src:
            saved_toc = src.get_toc()
            saved_meta = src.metadata or {}

            for p_idx, page in enumerate(src):
                if mode == "remove_single" and target_page is not None and (p_idx + 1) != int(target_page):
                    continue
                sig_widgets = []
                try:
                    for w in (page.widgets() or []):
                        is_sig = (w.field_type == fitz.PDF_WIDGET_TYPE_SIGNATURE) or (str(w.field_type_string).lower() == "signature")
                        if not is_sig:
                            continue
                        if mode == "remove_single" and target_sig_name and (w.field_name or "") != target_sig_name:
                            continue
                        sig_widgets.append(w)
                except Exception:
                    pass

                # Nếu chọn giữ lại hình ảnh hiển thị khung chữ ký (chỉ gỡ khóa bảo vệ điện tử)
                visual_clips = []
                if mode == "unlock_keep_visual":
                    for w in sig_widgets:
                        try:
                            if w.rect.width > 4 and w.rect.height > 4:
                                pix = page.get_pixmap(dpi=220, clip=w.rect, alpha=False)
                                visual_clips.append((fitz.Rect(w.rect), pix.tobytes("png")))
                        except Exception:
                            pass

                for w in sig_widgets:
                    try:
                        page.delete_widget(w)
                        removed_count += 1
                    except Exception:
                        pass

                # Quét bổ sung các annotation /Sig còn sót (chữ ký số không chuẩn widget)
                try:
                    for annot in list(page.annots() or []):
                        xref = annot.xref
                        obj_str = src.xref_object(xref) or ""
                        if "/FT /Sig" in obj_str or "/FT/Sig" in obj_str:
                            page.delete_annot(annot)
                            removed_count += 1
                except Exception:
                    pass

                for rect, png_b in visual_clips:
                    page.insert_image(rect, stream=png_b, overlay=True, keep_proportion=False)

            # Gỡ sạch khóa DocMDP / Perms / SigFlags ở cấp tài liệu
            try:
                cat = src.pdf_catalog()
                src.xref_set_key(cat, "Perms", "null")
                af_ref = src.xref_get_key(cat, "AcroForm")
                if af_ref and af_ref[0] == "xref":
                    af_xref = int(af_ref[1].split()[0])
                    src.xref_set_key(af_xref, "SigFlags", "null")
            except Exception:
                pass

            # Xuất sang cấu trúc PDF sạch mới (giữ 100% nội dung vector, văn bản, ảnh, mục lục, xóa sạch incremental lock)
            if mode in ("remove_all", "unlock_keep_visual"):
                clean_doc = fitz.open()
                clean_doc.insert_pdf(src, links=True, annots=True)
                # Gỡ tiếp widget Sig nếu insert_pdf mang sang
                for cp in clean_doc:
                    try:
                        for w in list(cp.widgets() or []):
                            if w.field_type == fitz.PDF_WIDGET_TYPE_SIGNATURE or str(w.field_type_string).lower() == "signature":
                                cp.delete_widget(w)
                    except Exception:
                        pass
                if saved_toc:
                    try:
                        clean_doc.set_toc(saved_toc)
                    except Exception:
                        pass
                clean_doc.set_metadata(saved_meta)
                clean_doc.save(tmp_out, garbage=4, deflate=True, clean=True)
                clean_doc.close()
            else:
                src.save(tmp_out, garbage=4, deflate=True, clean=True)

        _push_doc_snapshot(doc_id, "Xóa / Gỡ khóa Chữ ký số")
        _safe_replace_file(tmp_out, info["path"])
        updated, _ = _inspect_doc_session(doc_id, Path(info["path"]), info["filename"])
        if mode == "unlock_keep_visual":
            updated["message"] = f"Đã gỡ khóa chữ ký số (giữ nguyên hình ảnh khung chữ ký & 100% nội dung) — sẵn sàng chỉnh sửa tự do!"
        else:
            updated["message"] = f"Đã xóa sạch {max(removed_count, 1)} chữ ký số & gỡ khóa bảo vệ — giữ nguyên 100% nội dung trang PDF!"
        return jsonify(updated)
    except Exception as e:
        return jsonify({"success": False, "error": f"Lỗi xóa chữ ký số: {e}"}), 500


@app.route("/api/doc/<doc_id>/save_edits", methods=["POST"])
def api_doc_save_edits(doc_id):
    """Lưu toàn bộ đối tượng chỉnh sửa (Chữ, Ghi chú, Vẽ, Dấu, Ký tên, Điền biểu mẫu, Trường AcroForm tương tác, Liên kết, Xóa trang) & trả về phiên tài liệu đã đồng bộ."""
    info = OPEN_DOCS.get(doc_id)
    if not info or not os.path.exists(info["path"]):
        return jsonify({"success": False, "error": "Phiên tài liệu không tồn tại."}), 404
    payload = request.get_json(silent=True) or {}
    annotations = payload.get("annotations", {})
    deleted_pages = set(int(x) for x in payload.get("deleted_pages", []))
    custom_name = (payload.get("save_as_name") or "").strip()
    save_in_place = bool(payload.get("save_in_place", False))
    target_path_str = (payload.get("target_path") or "").strip()
    orig_disk = (info.get("orig_disk_path") or "").strip()
    saved_in_place = False

    if target_path_str:
        out_path = Path(target_path_str)
        if out_path.suffix.lower() != ".pdf":
            out_path = out_path.with_suffix(".pdf")
        out_path.parent.mkdir(parents=True, exist_ok=True)
        saved_in_place = True
    elif save_in_place and orig_disk and os.path.exists(str(Path(orig_disk).parent)):
        out_path = Path(orig_disk)
        saved_in_place = True
    elif custom_name:
        if not custom_name.lower().endswith(".pdf"):
            custom_name += ".pdf"
        out_path = unique_output_path(custom_name)
    else:
        out_path = unique_output_path(f"{os.path.splitext(info['filename'])[0]}_RinPDF.pdf")

    vn_reg = get_vietnamese_font_path(bold=False, italic=False)
    vn_bld = get_vietnamese_font_path(bold=True, italic=False)
    vn_itl = get_vietnamese_font_path(bold=False, italic=True)
    try:
        with fitz.open(info["path"]) as doc:
            total = len(doc)
            form_counter = 1
            for idx_str, items in annotations.items():
                p_idx = int(idx_str)
                if p_idx < 0 or p_idx >= total or p_idx in deleted_pages:
                    continue
                page = doc[p_idx]
                pw, ph = page.rect.width, page.rect.height
                for fn, fp in (("vn_reg", vn_reg), ("vn_bld", vn_bld), ("vn_itl", vn_itl)):
                    if fp:
                        try:
                            page.insert_font(fontname=fn, fontfile=fp)
                        except Exception:
                            pass
                for item in items:
                    itype = item.get("type")
                    rgb = hex_to_rgb01(item.get("color", "#DC2626"))
                    if itype == "whiteout":
                        page.draw_rect(fitz.Rect(item["x"]*pw, item["y"]*ph, (item["x"]+item["w"])*pw, (item["y"]+item["h"])*ph), color=(1,1,1), fill=(1,1,1), overlay=True)
                    elif itype == "highlight":
                        sh = page.new_shape()
                        sh.draw_rect(fitz.Rect(item["x"]*pw, item["y"]*ph, (item["x"]+item["w"])*pw, (item["y"]+item["h"])*ph))
                        sh.finish(color=None, fill=hex_to_rgb01(item.get("color", "#facc15")), fill_opacity=0.36)
                        sh.commit(overlay=True)
                    elif itype == "underline":
                        yl = (item["y"] + item["h"]) * ph
                        page.draw_line(fitz.Point(item["x"]*pw, yl), fitz.Point((item["x"]+item["w"])*pw, yl), color=rgb, width=1.8, overlay=True)
                    elif itype == "strike":
                        ym = (item["y"] + item["h"]/2.0) * ph
                        page.draw_line(fitz.Point(item["x"]*pw, ym), fitz.Point((item["x"]+item["w"])*pw, ym), color=rgb, width=1.8, overlay=True)
                    elif itype == "rect_shape":
                        page.draw_rect(fitz.Rect(item["x"]*pw, item["y"]*ph, (item["x"]+item["w"])*pw, (item["y"]+item["h"])*ph), color=rgb, width=float(item.get("width", 2.2)), overlay=True)
                    elif itype == "oval_shape":
                        page.draw_oval(fitz.Rect(item["x"]*pw, item["y"]*ph, (item["x"]+item["w"])*pw, (item["y"]+item["h"])*ph), color=rgb, width=float(item.get("width", 2.2)), overlay=True)
                    elif itype in ("line_shape", "arrow_shape"):
                        p1, p2 = fitz.Point(item["x1"]*pw, item["y1"]*ph), fitz.Point(item["x2"]*pw, item["y2"]*ph)
                        lw = float(item.get("width", 2.2))
                        page.draw_line(p1, p2, color=rgb, width=lw, overlay=True)
                        if itype == "arrow_shape":
                            ang = math.atan2(p2.y - p1.y, p2.x - p1.x)
                            page.draw_line(p2, fitz.Point(p2.x - 11*math.cos(ang - 0.45), p2.y - 11*math.sin(ang - 0.45)), color=rgb, width=lw, overlay=True)
                            page.draw_line(p2, fitz.Point(p2.x - 11*math.cos(ang + 0.45), p2.y - 11*math.sin(ang + 0.45)), color=rgb, width=lw, overlay=True)
                    elif itype == "link":
                        rect = fitz.Rect(item["x"]*pw, item["y"]*ph, (item["x"]+item["w"])*pw, (item["y"]+item["h"])*ph)
                        url = (item.get("url") or "").strip()
                        if url:
                            if url.isdigit():
                                page.insert_link({"kind": fitz.LINK_GOTO, "from": rect, "page": max(0, min(total - 1, int(url) - 1))})
                            else:
                                if not re.match(r"^https?://", url, re.I):
                                    url = "https://" + url
                                page.insert_link({"kind": fitz.LINK_URI, "from": rect, "uri": url})
                            page.draw_rect(rect, color=(0.11, 0.31, 0.85), width=0.8, overlay=True)
                    elif itype == "form_text":
                        rect = fitz.Rect(item["x"]*pw, item["y"]*ph, (item["x"]+item["w"])*pw, (item["y"]+item["h"])*ph)
                        w = fitz.Widget()
                        w.field_type = fitz.PDF_WIDGET_TYPE_TEXT
                        w.field_name = item.get("field_name") or f"Truong_VanBan_{form_counter}"
                        w.field_value = item.get("text", "")
                        w.rect = rect
                        w.border_color = (0.12, 0.31, 0.72)
                        w.fill_color = (0.95, 0.97, 1.0)
                        w.border_width = 1
                        w.text_fontsize = 11
                        page.add_widget(w)
                        form_counter += 1
                    elif itype == "form_checkbox":
                        rect = fitz.Rect(item["x"]*pw, item["y"]*ph, (item["x"]+item["w"])*pw, (item["y"]+item["h"])*ph)
                        w = fitz.Widget()
                        w.field_type = fitz.PDF_WIDGET_TYPE_CHECKBOX
                        w.field_name = item.get("field_name") or f"O_Kiem_{form_counter}"
                        w.field_value = bool(item.get("checked", False))
                        w.rect = rect
                        w.border_color = (0.12, 0.31, 0.72)
                        w.fill_color = (0.95, 0.97, 1.0)
                        w.border_width = 1.2
                        page.add_widget(w)
                        form_counter += 1
                    elif itype == "note":
                        nt = (item.get("text") or "").strip()
                        if nt:
                            pt = fitz.Point(item["x"]*pw, item["y"]*ph)
                            try:
                                an = page.add_text_annot(pt, nt, icon="Note")
                                an.set_colors(stroke=(0.95, 0.72, 0.05))
                                an.update()
                            except Exception:
                                pass
                    elif itype == "stamp":
                        lbl, sub = item.get("text", "ĐÃ DUYỆT"), item.get("sub", "")
                        rect = fitz.Rect(item["x"]*pw, item["y"]*ph, (item["x"]+item["w"])*pw, (item["y"]+item["h"])*ph)
                        sh = page.new_shape()
                        sh.draw_rect(rect)
                        sh.finish(color=rgb, fill=rgb, fill_opacity=0.07, width=2.4)
                        sh.commit(overlay=True)
                        page.draw_rect(fitz.Rect(rect.x0+3, rect.y0+3, rect.x1-3, rect.y1-3), color=rgb, width=0.9, overlay=True)
                        fs = max(10, min(20, rect.height * 0.36))
                        page.insert_text(fitz.Point(rect.x0+10, rect.y0 + rect.height*(0.50 if sub else 0.62)), lbl, fontname=("vn_bld" if vn_bld else "helv"), fontsize=fs, color=rgb, overlay=True)
                        if sub:
                            page.insert_text(fitz.Point(rect.x0+10, rect.y0 + rect.height*0.80), sub, fontname=("vn_reg" if vn_reg else "helv"), fontsize=max(8, fs*0.62), color=rgb, overlay=True)
                    elif itype == "eraser":
                        pts = item.get("points", [])
                        p_rgb = hex_to_rgb01(item.get("paperColor", "#FFFFFF"))
                        lw = max(4.0, float(item.get("radiusNorm", 0.014)) * pw * 2.0)
                        if len(pts) == 1:
                            cx, cy = pts[0][0]*pw, pts[0][1]*ph
                            sh = page.new_shape()
                            sh.draw_circle(fitz.Point(cx, cy), lw / 2.0)
                            sh.finish(color=None, fill=p_rgb)
                            sh.commit(overlay=True)
                        elif len(pts) >= 2:
                            sh = page.new_shape()
                            for k in range(len(pts) - 1):
                                sh.draw_line(fitz.Point(pts[k][0]*pw, pts[k][1]*ph), fitz.Point(pts[k+1][0]*pw, pts[k+1][1]*ph))
                            sh.finish(color=p_rgb, width=lw, lineCap=1, lineJoin=1)
                            sh.commit(overlay=True)
                    elif itype == "text":
                        tv = item.get("text", "")
                        if not tv:
                            continue
                        fs = float(item.get("fontSize", 14))
                        ffam = item.get("fontFamily", "Arial")
                        is_b = bool(item.get("bold", False))
                        is_i = bool(item.get("italic", False))
                        is_u = bool(item.get("underline", False))
                        fpath = get_vietnamese_font_path(bold=is_b, italic=is_i, font_family=ffam)
                        fn = "helv"
                        if fpath:
                            safe_fn = "f_" + re.sub(r"[^a-z0-9]", "", ffam.lower())[:10] + ("b" if is_b else "") + ("i" if is_i else "")
                            try:
                                page.insert_font(fontname=safe_fn, fontfile=fpath)
                                fn = safe_fn
                            except Exception:
                                fn = "vn_bld" if (is_b and vn_bld) else ("vn_reg" if vn_reg else "helv")
                        x0, y0 = item["x"]*pw, item["y"]*ph
                        for li, ln in enumerate(tv.split("\n")):
                            base_y = y0 + fs*0.92 + li*fs*1.25
                            page.insert_text(fitz.Point(x0, base_y), ln, fontname=fn, fontsize=fs, color=rgb, overlay=True)
                            if is_u and ln.strip():
                                try:
                                    tw_pt = fitz.get_text_length(ln, fontname="helv", fontsize=fs) * 1.02
                                except Exception:
                                    tw_pt = len(ln) * fs * 0.52
                                page.draw_line(fitz.Point(x0, base_y + fs*0.14), fitz.Point(x0 + tw_pt, base_y + fs*0.14), color=rgb, width=max(0.8, fs * 0.065), overlay=True)
                    elif itype in ("image", "signature"):
                        du = item.get("src", "")
                        if "," in du:
                            try:
                                img_b = base64.b64decode(du.split(",", 1)[1])
                                ix = max(0.0, min(0.98, _safe_float(item.get("x"), 0.56)))
                                iy = max(0.0, min(0.98, _safe_float(item.get("y"), 0.72)))
                                iw = max(0.01, min(1.0 - ix, _safe_float(item.get("w"), 0.26)))
                                ih = max(0.01, min(1.0 - iy, _safe_float(item.get("h"), 0.12)))
                                r_img = fitz.Rect(ix * pw, iy * ph, (ix + iw) * pw, (iy + ih) * ph)
                                if img_b and r_img.width >= 2.0 and r_img.height >= 2.0:
                                    page.insert_image(r_img, stream=img_b, overlay=True, keep_proportion=False)
                            except Exception:
                                pass
                    elif itype == "draw":
                        pts = item.get("points", [])
                        if len(pts) >= 2:
                            sh = page.new_shape()
                            for k in range(len(pts) - 1):
                                sh.draw_line(fitz.Point(pts[k][0]*pw, pts[k][1]*ph), fitz.Point(pts[k+1][0]*pw, pts[k+1][1]*ph))
                            sh.finish(color=rgb, width=float(item.get("width", 2.2)), lineCap=1, lineJoin=1)
                            sh.commit(overlay=True)

            keep = [i for i in range(total) if i not in deleted_pages]
            if not keep:
                return jsonify({"success": False, "error": "Không thể xóa hết tất cả các trang!"}), 400
            if len(keep) < total:
                doc.select(keep)
            tmp_save = TEMP_WORK_DIR / f"save_{uuid.uuid4().hex}.pdf"
            doc.save(tmp_save, garbage=3, deflate=True)

        ok_sv, sv_err = _validate_signed_pdf(tmp_save, len(keep), 0)
        if not ok_sv:
            tmp_save.unlink(missing_ok=True)
            return jsonify({"success": False, "error": f"Hủy lưu để bảo vệ tệp gốc — {sv_err}"}), 500

        try:
            shutil.copy2(tmp_save, out_path)
        except PermissionError:
            tmp_save.unlink(missing_ok=True)
            return jsonify({"success": False, "error": f"Tệp '{out_path.name}' đang bị khóa bởi ứng dụng khác hoặc OneDrive. Hãy bấm 'Lưu thành...' (Shift+Ctrl+S) để lưu sang tên mới!"}), 423
        _push_doc_snapshot(doc_id, "Lưu chỉnh sửa vào PDF")
        _safe_replace_file(tmp_save, info["path"])
        tmp_save.unlink(missing_ok=True)
        new_orig = str(out_path.resolve()) if saved_in_place else (info.get("orig_disk_path") or str(out_path.resolve()))
        new_fname = out_path.name if saved_in_place else info["filename"]
        updated_doc, inspect_err = _inspect_doc_session(doc_id, Path(info["path"]), new_fname, orig_disk_path=new_orig)
        if inspect_err or not updated_doc:
            return jsonify({"success": False, "error": inspect_err or "Không thể đọc lại tệp PDF sau khi lưu."}), 500
        res = register_result(out_path)
        res["updated_doc"] = updated_doc
        res["saved_in_place"] = saved_in_place
        res["message"] = f"Đã lưu trực tiếp tại: {out_path}" if saved_in_place else f"Đã lưu tệp PDF chỉnh sửa: {out_path.name}"
        return jsonify(res)
    except Exception as e:
        return jsonify({"success": False, "error": f"Lỗi khi lưu PDF: {e}"}), 500



# ==============================================================================
# GIAO DIỆN DESKTOP HIỆN ĐẠI — RINPDF PRO v5.1 (VIỆT HÓA 100%, SÁNG / TỐI)
# ==============================================================================
HTML_TEMPLATE = r"""<!DOCTYPE html>
<html lang="vi">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width, initial-scale=1.0">
<title>RinPDF Pro v5.2.0 — Bộ công cụ Đọc, Chỉnh Sửa & Chuyển Đổi PDF Tối Giản</title>
<link rel="icon" type="image/svg+xml" href="data:image/svg+xml,%3Csvg xmlns='http://www.w3.org/2000/svg' viewBox='0 0 64 64'%3E%3Crect x='3' y='3' width='58' height='58' rx='14' fill='%231E293B' stroke='%23475569' stroke-width='1.5'/%3E%3Cpath d='M13 8.5H40.5L51 19V44H13V8.5Z' fill='%23F8FAFC'/%3E%3Crect x='13' y='8.5' width='3' height='35.5' fill='%232563EB'/%3E%3Cpath d='M40.5 8.5L51 19H40.5V8.5Z' fill='%232563EB'/%3E%3Ctext x='18.2' y='33.5' font-family='Arial' font-weight='900' font-size='20' fill='%230F172A'%3ER%3C/text%3E%3Crect x='7.5' y='39' width='49' height='16.5' rx='5.2' fill='%23DC2626' stroke='%23F8FAFC' stroke-width='1.4'/%3E%3Ctext x='32' y='50.8' text-anchor='middle' font-family='Arial' font-weight='800' font-size='10.2' fill='%23FFFFFF'%3ERinPDF%3C/text%3E%3C/svg%3E">
<link rel="preconnect" href="https://fonts.googleapis.com">
<link rel="preconnect" href="https://fonts.gstatic.com" crossorigin>
<link href="https://fonts.googleapis.com/css2?family=Inter:wght@300;400;500;600&family=Roboto:ital,wght@0,400;0,700;1,400&family=Open+Sans:ital,wght@0,400;0,700;1,400&family=Be+Vietnam+Pro:ital,wght@0,400;0,700;1,400&family=Montserrat:ital,wght@0,400;0,700;1,400&family=Merriweather:ital,wght@0,400;0,700;1,400&family=Lora:ital,wght@0,400;0,700;1,400&family=Nunito:wght@400;700&family=Oswald:wght@400;600&family=Lexend:wght@400;600&family=JetBrains+Mono:wght@400;700&family=Charm:wght@400;700&family=Charmonman:wght@400;700&family=Dancing+Script:wght@500;700&family=Great+Vibes&family=Pacifico&family=Patrick+Hand&family=Pattaya&family=Playfair+Display:ital,wght@0,500;0,700;1,500&family=Sriracha&display=swap" rel="stylesheet">
<style>
:root {
  --bg-topstrip: #F2F4F7;
  --bg-menubar: #FFFFFF;
  --bg-bar: #FFFFFF;
  --bg-bar2: #FAFBFC;
  --bg-panel: #FFFFFF;
  --bg-panel-head: #FFFFFF;
  --bg-card: #FFFFFF;
  --bg-stage: #F6F7F9;
  --bg-prop: #F8FAFC;
  --bg-hover: #F1F3F6;
  --bg-active-soft: #EEF2FF;
  --text: #181B22;
  --text-sub: #4B5563;
  --text-muted: #6B7280;
  --border: #E5E7EB;
  --border-soft: #EEF0F3;
  --brand-blue: #2563EB;
  --accent-blue: #2563EB;
  --brand-red: #DC2626;
  --input-bg: #FFFFFF;
  --shadow-xs: 0 1px 2px rgba(16, 24, 40, 0.04);
  --shadow-sm: 0 2px 8px rgba(16, 24, 40, 0.05);
  --shadow-md: 0 12px 32px rgba(15, 23, 42, 0.10);
}

body.theme-dark {
  --bg-topstrip: #13161C;
  --bg-menubar: #1A1E26;
  --bg-bar: #1A1E26;
  --bg-bar2: #161A21;
  --bg-panel: #191D25;
  --bg-panel-head: #191D25;
  --bg-card: #212631;
  --bg-stage: #11141A;
  --bg-prop: #1B202A;
  --bg-hover: #282E3B;
  --bg-active-soft: rgba(59, 130, 246, 0.16);
  --text: #ECEFF4;
  --text-sub: #C5CCD6;
  --text-muted: #8E97A6;
  --border: #2B313F;
  --border-soft: #232834;
  --brand-blue: #60A5FA;
  --accent-blue: #3B82F6;
  --input-bg: #151921;
  --shadow-xs: 0 1px 2px rgba(0, 0, 0, 0.2);
  --shadow-sm: 0 2px 8px rgba(0, 0, 0, 0.25);
  --shadow-md: 0 16px 38px rgba(0, 0, 0, 0.45);
}

* { box-sizing: border-box; margin: 0; padding: 0; }
body {
  font-family: 'Inter', 'Segoe UI Variable Text', 'Segoe UI', -apple-system, BlinkMacSystemFont, Roboto, sans-serif;
  font-weight: 400;
  font-size: 13px;
  -webkit-font-smoothing: antialiased;
  -moz-osx-font-smoothing: grayscale;
  background: var(--bg-stage);
  color: var(--text);
  height: 100vh;
  overflow: hidden;
  display: flex;
  flex-direction: column;
  user-select: none;
}

/* Inline slender icons */
.ic { width: 15px; height: 15px; stroke: currentColor; fill: none; stroke-width: 1.65; stroke-linecap: round; stroke-linejoin: round; flex-shrink: 0; display: inline-block; vertical-align: middle; }
.ic-sm { width: 13.5px; height: 13.5px; }
.ic-lg { width: 18px; height: 18px; }

/* ===== 1. UNIFIED SINGLE-ROW RIBBON HEADER (42px — Home + Mở + Menu + 4 Mode Tabs + Search Ctrl+K + Actions) ===== */
.menubar {
  height: 42px;
  background: var(--bg-menubar);
  color: var(--text);
  display: flex;
  align-items: center;
  padding: 0 10px;
  gap: 3px;
  flex-shrink: 0;
  z-index: 95;
  border-bottom: 1px solid var(--border);
}
.hdr-brand-cluster {
  display: flex;
  align-items: center;
  gap: 3px;
  padding-right: 7px;
  margin-right: 3px;
  border-right: 1px solid var(--border-soft);
  flex-shrink: 0;
}
.top-icon-pill {
  height: 27px;
  padding: 0 7px;
  border-radius: 6px;
  border: 1px solid transparent;
  background: transparent;
  color: var(--text-sub);
  font-size: 12.4px;
  font-weight: 400;
  display: inline-flex;
  align-items: center;
  gap: 4px;
  cursor: pointer;
  white-space: nowrap;
  transition: 0.13s;
  font-family: inherit;
}
.top-icon-pill:hover { background: var(--bg-hover); color: var(--text); }
.top-icon-pill.home-active { background: var(--bg-hover); border-color: var(--border); color: var(--text); }

.menu-group { display: flex; align-items: center; gap: 0px; flex-shrink: 0; }
.menu-wrap { position: relative; }
.menu-trigger {
  background: transparent;
  border: none;
  color: var(--text-sub);
  padding: 5px 6.5px;
  border-radius: 6px;
  font-size: 12.5px;
  font-weight: 400;
  cursor: pointer;
  transition: 0.12s;
  font-family: inherit;
  white-space: nowrap;
}
.menu-trigger:hover, .menu-wrap.open .menu-trigger { background: var(--bg-hover); color: var(--text); }
.menu-dropdown {
  position: absolute; top: 35px; left: 0; min-width: 268px;
  background: var(--bg-card); color: var(--text); border-radius: 10px;
  border: 1px solid var(--border); box-shadow: var(--shadow-md);
  padding: 5px; display: none; z-index: 160; max-height: 80vh; overflow-y: auto;
}
.menu-wrap.open .menu-dropdown { display: block; animation: fadeMenu 0.1s ease-out; }
@keyframes fadeMenu { from { opacity: 0; transform: translateY(-3px); } to { opacity: 1; transform: translateY(0); } }

.m-item {
  width: 100%; border: none; background: transparent; color: var(--text);
  padding: 6.5px 9px; border-radius: 6px; font-size: 12.5px; font-weight: 400;
  display: flex; align-items: center; justify-content: space-between; gap: 12px; cursor: pointer; text-align: left; font-family: inherit;
}
.m-item:hover { background: var(--bg-hover); color: var(--brand-blue); }
.m-left { display: flex; align-items: center; gap: 8px; overflow: hidden; text-overflow: ellipsis; white-space: nowrap; }
.m-ico { width: 17px; text-align: center; font-size: 12.5px; flex-shrink: 0; opacity: 0.85; }
.m-key { font-size: 11px; color: var(--text-muted); font-weight: 400; flex-shrink: 0; }
.m-sep { height: 1px; background: var(--border-soft); margin: 4px 4px; }
.m-check { width: 15px; height: 15px; border-radius: 4px; border: 1px solid var(--border); display: inline-flex; align-items: center; justify-content: center; font-size: 10px; font-weight: 600; }
.m-check.on { background: var(--accent-blue); border-color: var(--accent-blue); color: #FFFFFF; }

.suite-tabs {
  display: flex; align-items: center; gap: 2px;
  margin-left: 6px; padding-left: 8px;
  border-left: 1px solid var(--border-soft);
  height: 100%;
  flex-shrink: 0;
}
.suite-tab {
  height: 100%;
  border: none;
  background: transparent;
  color: var(--text-muted);
  padding: 0 8px;
  font-size: 12.5px;
  font-weight: 400;
  cursor: pointer;
  border-bottom: 2px solid transparent;
  transition: 0.14s;
  white-space: nowrap;
  font-family: inherit;
}
.suite-tab:hover { color: var(--text); }
.suite-tab.active {
  color: var(--text);
  font-weight: 500;
  border-bottom-color: var(--text);
}
body.theme-dark .suite-tab.active { border-bottom-color: #60A5FA; }

.ribbon-spacer { flex: 1; min-width: 6px; }

.cmd-search-btn {
  height: 28px;
  width: 236px;
  padding: 0 10px;
  border-radius: 8px;
  border: 1px solid var(--border);
  background: var(--bg-stage);
  color: var(--text-muted);
  font-size: 12px;
  font-weight: 400;
  display: inline-flex;
  align-items: center;
  justify-content: space-between;
  gap: 8px;
  cursor: pointer;
  transition: 0.14s;
  font-family: inherit;
  flex-shrink: 0;
}
.cmd-search-btn:hover { border-color: #9CA3AF; color: var(--text-sub); background: var(--bg-card); }
.cmd-kbd {
  font-size: 10.2px;
  color: var(--text-muted);
  background: var(--bg-card);
  border: 1px solid var(--border);
  border-radius: 4px;
  padding: 1px 4.5px;
  font-family: inherit;
  flex-shrink: 0;
}

.menubar-right { display: flex; align-items: center; gap: 1px; flex-shrink: 0; margin-left: 4px; }
.hdr-div { width: 1px; height: 16px; background: var(--border-soft); margin: 0 4px; flex-shrink: 0; }
.icon-act-btn {
  width: 27px; height: 27px; border-radius: 6px; border: none; background: transparent;
  color: var(--text-sub); cursor: pointer; display: inline-flex; align-items: center; justify-content: center; transition: 0.13s;
}
.icon-act-btn:hover { background: var(--bg-hover); color: var(--text); }
.update-pill-btn {
  display: none;
  align-items: center;
  gap: 6px;
  height: 26px;
  padding: 0 9px;
  margin-right: 4px;
  border-radius: 999px;
  border: 1px solid rgba(16, 185, 129, 0.45);
  background: rgba(16, 185, 129, 0.12);
  color: #059669;
  font-size: 11.8px;
  font-weight: 600;
  cursor: pointer;
  white-space: nowrap;
  font-family: inherit;
  transition: 0.14s;
}
body.theme-dark .update-pill-btn { color: #34D399; background: rgba(16, 185, 129, 0.18); }
.update-pill-btn:hover { background: #10B981; color: #FFFFFF; border-color: #10B981; }
.update-pill-btn.show { display: inline-flex; }
.upd-dot { width: 7px; height: 7px; border-radius: 50%; background: #10B981; box-shadow: 0 0 0 3px rgba(16, 185, 129, 0.28); flex-shrink: 0; }
.update-pill-btn:hover .upd-dot { background: #FFFFFF; box-shadow: none; }
.upd-progress-track { width: 100%; height: 10px; border-radius: 999px; background: var(--bg-hover); overflow: hidden; border: 1px solid var(--border); margin: 8px 0 6px; }
.upd-progress-fill { height: 100%; width: 0%; background: linear-gradient(90deg, #2563EB, #10B981); transition: width 0.25s ease; }
@media (max-width: 1320px) { .cmd-lbl-long { display: none; } .cmd-search-btn { width: 158px; } }

/* ===== 2. SLIM OPEN DOCUMENT TABS STRIP (Hidden completely on Home; only 30px when PDFs are open) ===== */
.doctabs-strip {
  height: 30px;
  background: var(--bg-topstrip);
  border-bottom: 1px solid var(--border);
  padding: 0 10px;
  display: none;
  align-items: center;
  gap: 5px;
  flex-shrink: 0;
  z-index: 88;
}
body.has-tabs .doctabs-strip { display: flex; }
.doctabs-list {
  display: flex;
  align-items: center;
  gap: 4px;
  overflow-x: auto;
  flex: 1;
  height: 100%;
}
.doctabs-list::-webkit-scrollbar { height: 0; }
.doc-tab {
  height: 23px;
  padding: 0 9px;
  border-radius: 6px;
  background: transparent;
  color: var(--text-sub);
  border: 1px solid transparent;
  font-size: 12px;
  font-weight: 400;
  display: inline-flex;
  align-items: center;
  gap: 6px;
  cursor: pointer;
  max-width: 230px;
  white-space: nowrap;
  transition: 0.14s;
  flex-shrink: 0;
}
.doc-tab:hover { background: var(--bg-hover); color: var(--text); }
.doc-tab.active {
  background: var(--bg-card);
  color: var(--text);
  border-color: var(--border);
  font-weight: 500;
  box-shadow: var(--shadow-xs);
}
.doc-tab-dirty { width: 6px; height: 6px; border-radius: 50%; background: #F59E0B; flex-shrink: 0; display: inline-block; }
.doc-tab-title { overflow: hidden; text-overflow: ellipsis; }
.doc-tab-x { width: 15px; height: 15px; border-radius: 4px; display: inline-flex; align-items: center; justify-content: center; font-size: 12px; opacity: 0.55; flex-shrink: 0; }
.doc-tab-x:hover { background: rgba(220,38,38,0.14); color: #DC2626; opacity: 1; }

/* ===== 3. CONTEXTUAL DOCUMENT BAR (Hidden on Home; ultra-slim when PDF is open) ===== */
.tb-row1 {
  background: var(--bg-bar2);
  border-bottom: 1px solid var(--border);
  padding: 4px 12px;
  display: none;
  align-items: center;
  flex-wrap: wrap;
  gap: 3px;
  flex-shrink: 0;
  min-height: 36px;
}
body.has-doc .tb-row1 { display: flex; }

.tb-row2 {
  background: var(--bg-bar);
  border-bottom: 1px solid var(--border);
  padding: 5px 12px;
  display: flex;
  align-items: center;
  flex-wrap: wrap;
  gap: 4px;
  flex-shrink: 0;
  z-index: 20;
}
.tb-row2.hidden { display: none; }
body:not(.has-doc) .tb-row2 { display: none !important; }

.tb-sep { width: 1px; height: 18px; background: var(--border); margin: 0 4px; }

.tb-btn {
  border: 1px solid transparent; background: transparent; color: var(--text-sub);
  padding: 4px 8px; border-radius: 6px; font-size: 12.2px; font-weight: 400;
  cursor: pointer; display: inline-flex; align-items: center; gap: 5px; transition: 0.12s; white-space: nowrap; font-family: inherit;
}
.tb-btn:hover { background: var(--bg-hover); color: var(--text); }
.tb-btn.active { background: var(--bg-active-soft); color: var(--brand-blue); border-color: rgba(37,99,235,0.28); font-weight: 500; }
.tb-btn.primary { background: #2563EB; color: #FFF; padding: 4px 11px; font-weight: 500; }
.tb-btn.primary:hover { background: #1D4ED8; color: #FFF; }
.tb-btn.toggle-on { background: var(--bg-active-soft); color: var(--brand-blue); border-color: rgba(37,99,235,0.28); font-weight: 500; }

.tb-stack {
  border: 1px solid transparent; background: transparent; color: var(--text-sub);
  padding: 4px 8px; border-radius: 6px; cursor: pointer;
  display: inline-flex; align-items: center; gap: 5px;
  font-size: 12px; font-weight: 400; transition: 0.12s; white-space: nowrap; font-family: inherit;
}
.tb-stack .ico { font-size: 13.5px; line-height: 1; }
.tb-stack:hover { background: var(--bg-hover); color: var(--text); }
.tb-stack.active { background: var(--bg-active-soft); color: var(--brand-blue); border-color: rgba(37,99,235,0.28); font-weight: 500; }

.markup-grid { display: inline-flex; align-items: center; gap: 3px; }
.mini-chip {
  border: 1px solid var(--border); background: var(--bg-card); color: var(--text);
  padding: 2px 6px; border-radius: 5px; font-size: 11.4px; font-weight: 500; cursor: pointer; line-height: 1.3; font-family: inherit;
}
.mini-chip:hover { background: var(--bg-hover); }
.mini-chip.active { border-color: var(--accent-blue); background: var(--bg-active-soft); color: var(--brand-blue); }

.page-jump { width: 42px; height: 24px; text-align: center; border: 1px solid var(--border); border-radius: 6px; font-size: 12px; font-weight: 500; background: var(--input-bg); color: var(--text); font-family: inherit; }
.mf-sel {
  height: 25px; border: 1px solid var(--border); border-radius: 6px; padding: 0 5px;
  font-size: 11.6px; font-weight: 400; background: var(--input-bg); color: var(--text); outline: none; max-width: 136px; font-family: inherit;
}
.mf-chip {
  border: 1px solid var(--border); background: var(--bg-card); color: var(--text-sub);
  height: 25px; min-width: 24px; padding: 0 6px; border-radius: 5px; font-size: 11.5px; font-weight: 600; cursor: pointer; font-family: inherit;
}
.mf-chip:hover { background: var(--bg-hover); color: var(--text); }
.mf-chip.active { background: var(--accent-blue); border-color: var(--accent-blue); color: #FFF; }
.prop-sel { height: 24px; border: 1px solid var(--border); border-radius: 6px; padding: 0 6px; font-size: 11.6px; font-weight: 400; background: var(--input-bg); color: var(--text); }

/* ===== 4. MAIN WORKSPACE & ULTRA-CLEAN LEFT SIDEBAR ===== */
.main-area { flex: 1; display: flex; overflow: hidden; position: relative; }

.nav-drawer {
  width: 256px;
  background: var(--bg-panel);
  border-right: 1px solid var(--border);
  display: flex;
  flex-direction: column;
  flex-shrink: 0;
  overflow: hidden;
}
.nav-drawer.hidden { display: none; }
.drawer-head {
  height: 40px;
  background: var(--bg-panel-head);
  border-bottom: 1px solid var(--border-soft);
  padding: 0 12px;
  display: flex;
  align-items: center;
  justify-content: space-between;
  font-size: 13px;
  font-weight: 500;
  color: var(--text);
}
.drawer-close { border: none; background: none; color: var(--text-muted); font-size: 16px; cursor: pointer; padding: 2px 6px; border-radius: 5px; line-height: 1; }
.drawer-close:hover { background: var(--bg-hover); color: var(--text); }

/* Clean compact rail strip inside drawer (only visible when a PDF is open) */
.drawer-rail-strip {
  display: none;
  align-items: center;
  justify-content: space-between;
  padding: 5px 8px;
  gap: 2px;
  border-bottom: 1px solid var(--border-soft);
  background: var(--bg-bar2);
}
body.has-doc .drawer-rail-strip { display: flex; }
.rail-btn {
  flex: 1;
  height: 28px;
  border-radius: 6px;
  border: 1px solid transparent;
  background: transparent;
  color: var(--text-muted);
  cursor: pointer;
  display: inline-flex;
  align-items: center;
  justify-content: center;
  transition: 0.13s;
}
.rail-btn:hover { background: var(--bg-hover); color: var(--text); }
.rail-btn.active { background: var(--bg-card); border-color: var(--border); color: var(--brand-blue); box-shadow: var(--shadow-xs); }

.drawer-pane { flex: 1; display: none; flex-direction: column; overflow: hidden; }
.drawer-pane.active { display: flex; }

/* Minimalist Sidebar Tool List (PdfCraft style) */
.suite-scroll { flex: 1; overflow-y: auto; padding: 8px 8px 18px; display: flex; flex-direction: column; gap: 2px; }
.suite-scroll::-webkit-scrollbar { width: 5px; }
.suite-scroll::-webkit-scrollbar-thumb { background: var(--border); border-radius: 99px; }
.suite-sec-lbl { font-size: 10.8px; font-weight: 500; color: var(--text-muted); letter-spacing: 0.4px; text-transform: uppercase; padding: 10px 9px 4px; }
.suite-item {
  width: 100%; border: 1px solid transparent; background: transparent; color: var(--text);
  padding: 7px 9px; border-radius: 7px; font-size: 13px; font-weight: 400;
  display: flex; align-items: center; gap: 10px; cursor: pointer; text-align: left; transition: 0.12s; font-family: inherit;
}
.suite-item:hover { background: var(--bg-hover); }
.suite-item.highlight-item { background: var(--bg-active-soft); border-color: rgba(37,99,235,0.2); font-weight: 500; }
.suite-ico {
  width: 20px; height: 20px; display: inline-flex; align-items: center; justify-content: center;
  flex-shrink: 0; color: var(--text-sub);
}
.suite-ico.c-blue { color: #2563EB; }
.suite-ico.c-amber { color: #D97706; }
.suite-ico.c-purple { color: #7C3AED; }
.suite-ico.c-pink { color: #DB2777; }
.suite-ico.c-teal { color: #0D9488; }
.suite-ico.c-green { color: #059669; }
.suite-ico.c-red { color: #DC2626; }
.suite-divider { height: 1px; background: var(--border-soft); margin: 6px 8px; }
.suite-more-btn {
  border: none; background: transparent; color: var(--brand-blue); font-size: 12.6px; font-weight: 500;
  padding: 7px 10px; text-align: left; cursor: pointer; border-radius: 6px; font-family: inherit; margin-top: 2px;
}
.suite-more-btn:hover { background: var(--bg-hover); }

.modify-icon-row { display: grid; grid-template-columns: repeat(5, 1fr); gap: 4px; padding: 4px 2px 8px; }
.mod-ico-btn {
  background: var(--bg-card); border: 1px solid var(--border); color: var(--text-sub);
  border-radius: 8px; padding: 7px 3px; cursor: pointer; display: flex; flex-direction: column;
  align-items: center; gap: 3px; font-size: 10.5px; font-weight: 400; transition: 0.13s; font-family: inherit;
}
.mod-ico-btn:hover { border-color: var(--accent-blue); color: var(--brand-blue); background: var(--bg-active-soft); }

.conv-card {
  background: var(--bg-card); border: 1px solid var(--border); border-radius: 9px;
  padding: 8px 10px; display: flex; align-items: center; justify-content: space-between;
  margin-bottom: 6px; cursor: pointer; transition: 0.13s;
}
.conv-card:hover { border-color: #9CA3AF; }
.conv-card.selected { border-color: var(--accent-blue); background: var(--bg-active-soft); }
.conv-left { display: flex; align-items: center; gap: 8px; font-size: 12.6px; font-weight: 500; color: var(--text); }
.conv-radio { width: 14px; height: 14px; border-radius: 50%; border: 1.5px solid #9CA3AF; display: inline-flex; align-items: center; justify-content: center; flex-shrink: 0; }
.conv-card.selected .conv-radio { border-color: var(--accent-blue); background: var(--accent-blue); box-shadow: inset 0 0 0 2.5px var(--bg-card); }
.conv-subsel {
  background: var(--input-bg); color: var(--text); border: 1px solid var(--border);
  border-radius: 6px; font-size: 11px; font-weight: 500; padding: 2px 4px; cursor: pointer; max-width: 118px; font-family: inherit;
}

.fs-grid { display: grid; grid-template-columns: repeat(3, 1fr); gap: 6px; padding: 4px 2px; }
.fs-chip {
  background: var(--bg-card); border: 1px solid var(--border); color: var(--text-sub);
  border-radius: 8px; padding: 8px 4px; font-size: 11.4px; font-weight: 400;
  cursor: pointer; display: flex; flex-direction: column; align-items: center; gap: 3px; font-family: inherit;
}
.fs-chip:hover { border-color: var(--accent-blue); color: var(--brand-blue); background: var(--bg-active-soft); }
.fs-chip .big { font-size: 16px; line-height: 1; }

/* Navigation Panes */
.pane-mini-bar { display: flex; align-items: center; justify-content: space-around; padding: 6px; border-bottom: 1px solid var(--border-soft); background: var(--bg-panel-head); gap: 3px; }
.pane-mini-bar button { border: 1px solid var(--border); background: var(--bg-card); padding: 4px 7px; border-radius: 6px; cursor: pointer; font-size: 11.6px; font-weight: 500; color: var(--text-sub); font-family: inherit; }
.pane-mini-bar button:hover { background: var(--accent-blue); color: #FFF; border-color: var(--accent-blue); }
.pane-tip { font-size: 10.8px; color: var(--text-muted); background: var(--bg-bar2); border-bottom: 1px solid var(--border-soft); padding: 5px 8px; text-align: center; }

.thumbs-scroll { flex: 1; overflow-y: auto; padding: 10px; display: flex; flex-direction: column; gap: 10px; }
.thumb-card { background: var(--bg-card); border: 1.5px solid var(--border); border-radius: 8px; padding: 6px; cursor: grab; text-align: center; transition: 0.13s; }
.thumb-card.active { border-color: var(--accent-blue); box-shadow: 0 0 0 2px rgba(37,99,235,0.16); }
.thumb-card.deleted { opacity: 0.35; filter: grayscale(1); border-style: dashed; }
.thumb-card.dragging { opacity: 0.4; transform: scale(0.96); border-style: dashed; border-color: var(--accent-blue); }
.thumb-card.drop-before { box-shadow: 0 -3px 0 0 #2563EB; }
.thumb-card.drop-after { box-shadow: 0 3px 0 0 #DC2626; }
.thumb-card img { width: 100%; border-radius: 4px; display: block; background: #FFF; min-height: 90px; object-fit: contain; pointer-events: none; }
.thumb-foot { display: flex; align-items: center; justify-content: space-between; margin-top: 5px; }
.thumb-lbl { font-size: 11px; font-weight: 500; color: var(--text-sub); }
.thumb-acts { display: flex; gap: 2px; }
.t-btn { border: 1px solid var(--border); background: var(--bg-card); color: var(--text-sub); width: 21px; height: 21px; border-radius: 5px; font-size: 10px; font-weight: 500; cursor: pointer; display: inline-flex; align-items: center; justify-content: center; }
.t-btn:hover { background: var(--accent-blue); color: #FFF; border-color: var(--accent-blue); }
.t-btn.red:hover { background: #DC2626; border-color: #DC2626; color: #FFF; }

.pane-scroll { flex: 1; overflow-y: auto; padding: 10px; display: flex; flex-direction: column; gap: 7px; }
.list-card { background: var(--bg-card); border: 1px solid var(--border); border-radius: 8px; padding: 8px 10px; font-size: 12px; color: var(--text); cursor: pointer; transition: 0.13s; }
.list-card:hover { border-color: var(--accent-blue); }

/* ===== 5. CENTER STAGE & MINIMALIST WELCOME DASHBOARD ===== */
.stage-wrap {
  flex: 1;
  overflow: auto;
  display: flex;
  flex-direction: column;
  align-items: center;
  padding: 26px 32px;
  gap: 18px;
  position: relative;
  background: var(--bg-stage);
}
.stage-wrap.pan-mode { cursor: grab; }
.stage-wrap.pan-mode:active { cursor: grabbing; }

.home-dashboard {
  width: 100%;
  max-width: 1040px;
  margin: 0 auto;
  display: flex;
  flex-direction: column;
  gap: 22px;
}
.home-hero h1 {
  font-size: 25px;
  font-weight: 600;
  letter-spacing: -0.4px;
  color: var(--text);
  margin-bottom: 5px;
}
.home-hero p {
  font-size: 13.5px;
  font-weight: 400;
  color: var(--text-muted);
}

.home-banner {
  background: var(--bg-card);
  border: 1px solid var(--border);
  border-radius: 12px;
  padding: 15px 18px;
  box-shadow: var(--shadow-xs);
  position: relative;
}
.home-banner-head { display: flex; align-items: flex-start; gap: 11px; margin-bottom: 11px; padding-right: 24px; }
.home-banner-title { font-size: 14px; font-weight: 500; color: var(--text); margin-bottom: 2px; }
.home-banner-sub { font-size: 12.5px; color: var(--text-muted); font-weight: 400; }
.home-banner-close {
  position: absolute; top: 12px; right: 12px; width: 24px; height: 24px;
  border-radius: 6px; border: none; background: transparent; color: var(--text-muted);
  cursor: pointer; font-size: 15px; display: inline-flex; align-items: center; justify-content: center;
}
.home-banner-close:hover { background: var(--bg-hover); color: var(--text); }
.home-banner-actions { display: flex; align-items: center; flex-wrap: wrap; gap: 8px; }
.pill-btn {
  height: 30px; padding: 0 12px; border-radius: 999px; border: 1px solid var(--border);
  background: var(--bg-card); color: var(--text); font-size: 12.2px; font-weight: 400;
  display: inline-flex; align-items: center; gap: 6px; cursor: pointer; text-decoration: none; transition: 0.14s; font-family: inherit;
}
.pill-btn:hover { background: var(--bg-hover); border-color: #CBD5E1; }
.pill-btn.blue { background: #3B5BDB; border-color: #3B5BDB; color: #FFFFFF; font-weight: 500; }
.pill-btn.blue:hover { background: #364FC7; border-color: #364FC7; }

.home-section-box {
  background: var(--bg-card);
  border: 1px solid var(--border);
  border-radius: 14px;
  padding: 18px 20px;
  box-shadow: var(--shadow-xs);
}
.home-sec-head {
  display: flex;
  align-items: center;
  justify-content: space-between;
  margin-bottom: 13px;
}
.home-sec-title { font-size: 14px; font-weight: 500; color: var(--text); }
.home-sec-action {
  border: none; background: transparent; color: var(--text-sub); font-size: 12.4px; font-weight: 400;
  display: inline-flex; align-items: center; gap: 6px; cursor: pointer; padding: 4px 8px; border-radius: 6px; font-family: inherit;
}
.home-sec-action:hover { background: var(--bg-hover); color: var(--text); }

.rec-grid {
  display: grid;
  grid-template-columns: repeat(5, minmax(0, 1fr));
  gap: 11px;
  margin-bottom: 14px;
}
@media (max-width: 1100px) { .rec-grid { grid-template-columns: repeat(3, minmax(0, 1fr)); } }
@media (max-width: 720px) { .rec-grid { grid-template-columns: repeat(2, minmax(0, 1fr)); } }

.rec-card {
  background: var(--bg-card);
  border: 1px solid var(--border);
  border-radius: 11px;
  padding: 13px 13px 11px;
  cursor: pointer;
  display: flex;
  flex-direction: column;
  justify-content: space-between;
  gap: 8px;
  transition: 0.16s;
  text-align: left;
  min-height: 118px;
}
.rec-card:hover {
  border-color: #93C5FD;
  transform: translateY(-2px);
  box-shadow: var(--shadow-sm);
}
.rec-card-top { display: flex; align-items: center; gap: 8px; }
.rec-ico-badge {
  width: 26px; height: 26px; border-radius: 7px;
  display: inline-flex; align-items: center; justify-content: center; flex-shrink: 0;
}
.rec-card-title { font-size: 13px; font-weight: 500; color: var(--text); line-height: 1.25; }
.rec-card-desc { font-size: 11.6px; color: var(--text-muted); line-height: 1.45; font-weight: 400; }
.rec-card-link { font-size: 11.8px; color: var(--brand-blue); font-weight: 500; margin-top: 2px; }

.open-file-tile {
  width: 162px;
  height: 92px;
  border-radius: 11px;
  border: 1px dashed var(--border);
  background: var(--bg-stage);
  display: flex;
  flex-direction: column;
  align-items: center;
  justify-content: center;
  gap: 7px;
  cursor: pointer;
  color: var(--text-sub);
  font-size: 12.6px;
  font-weight: 500;
  transition: 0.15s;
}
.open-file-tile:hover, .open-file-tile.dragover {
  border-color: var(--accent-blue);
  background: var(--bg-active-soft);
  color: var(--brand-blue);
}

.home-plain-sec { padding: 2px 2px; }
.home-empty-hint { font-size: 12.6px; color: var(--text-muted); font-weight: 400; }
.pinned-grid { display: flex; flex-wrap: wrap; gap: 8px; }
.pinned-chip {
  height: 34px; padding: 0 12px; border-radius: 9px;
  border: 1px solid var(--border); background: var(--bg-card); color: var(--text);
  font-size: 12.5px; font-weight: 400; display: inline-flex; align-items: center; gap: 7px;
  cursor: pointer; transition: 0.13s; font-family: inherit; box-shadow: var(--shadow-xs);
}
.pinned-chip:hover { border-color: var(--accent-blue); color: var(--brand-blue); }

.welcome-rec-item {
  display: flex; align-items: center; justify-content: space-between; padding: 9px 13px; border-radius: 9px;
  border: 1px solid var(--border); background: var(--bg-card); margin-bottom: 6px; cursor: pointer;
  font-size: 12.6px; font-weight: 400; color: var(--text); transition: 0.13s;
}
.welcome-rec-item:hover { border-color: var(--accent-blue); color: var(--brand-blue); }

/* Stage Rows */
.stage-row { display: flex; align-items: flex-start; justify-content: center; gap: 20px; }
.page-wrap { position: relative; background: #FFFFFF; box-shadow: 0 10px 30px rgba(15,23,42,0.14); border-radius: 3px; line-height: 0; flex-shrink: 0; }
body.theme-dark .page-wrap { box-shadow: 0 14px 36px rgba(0,0,0,0.45); }
.page-wrap img { display: block; pointer-events: none; user-select: none; }
#overlayCanvas { position: absolute; top: 0; left: 0; width: 100%; height: 100%; }

.compare-box { display: none; flex-direction: column; align-items: center; gap: 8px; }
.compare-box.active { display: flex; }
.compare-bar { background: #181B22; color: #FFF; padding: 5px 12px; border-radius: 8px; font-size: 12px; font-weight: 500; display: flex; align-items: center; gap: 10px; }

.multi-view-wrap { display: none; width: 100%; align-items: center; flex-direction: column; gap: 18px; }
.multi-view-wrap.active { display: flex; }
.multi-view-wrap.two-col { flex-direction: row; flex-wrap: wrap; justify-content: center; }
.mv-page { background: #FFF; box-shadow: 0 8px 22px rgba(15,23,42,0.12); border-radius: 3px; cursor: pointer; border: 2px solid transparent; text-align: center; }
.mv-page.active { border-color: var(--accent-blue); }
.mv-page img { display: block; }
.mv-lbl { background: #F8FAFC; font-size: 11px; font-weight: 500; color: #475569; padding: 4px; border-top: 1px solid #E2E8F0; }

.organize-overlay {
  display: none; width: 100%; max-width: 1140px; background: var(--bg-panel);
  border: 1px solid var(--border); border-radius: 14px; padding: 16px; flex-direction: column; gap: 14px;
}
.organize-overlay.active { display: flex; }
.org-toolbar { display: flex; align-items: center; flex-wrap: wrap; gap: 8px; padding-bottom: 10px; border-bottom: 1px solid var(--border); }
.org-grid { display: grid; grid-template-columns: repeat(auto-fill, minmax(156px, 1fr)); gap: 14px; }
.org-card { background: var(--bg-card); border: 1.5px solid var(--border); border-radius: 10px; padding: 8px; cursor: pointer; text-align: center; transition: 0.13s; position: relative; }
.org-card.selected { border-color: var(--accent-blue); box-shadow: 0 0 0 3px rgba(37,99,235,0.16); }
.org-card img { width: 100%; height: 176px; object-fit: contain; background: #FFF; border-radius: 5px; display: block; pointer-events: none; }
.org-chk { position: absolute; top: 12px; left: 12px; width: 17px; height: 17px; cursor: pointer; }

.comments-panel { width: 256px; background: var(--bg-panel); border-left: 1px solid var(--border); display: none; flex-direction: column; flex-shrink: 0; }
.comments-panel.open { display: flex; }

/* ===== 6. SLIM STATUS BAR (Only visible when a PDF is open) ===== */
.statusbar {
  height: 29px;
  background: var(--bg-bar);
  border-top: 1px solid var(--border);
  padding: 0 12px;
  display: none;
  align-items: center;
  justify-content: space-between;
  font-size: 11.8px;
  color: var(--text-muted);
  font-weight: 400;
  flex-shrink: 0;
  z-index: 25;
}
body.has-doc .statusbar { display: flex; }
.sb-left, .sb-right { display: flex; align-items: center; gap: 5px; }
.sb-btn { border: 1px solid transparent; background: transparent; color: var(--text-sub); padding: 2px 6px; border-radius: 5px; font-size: 11.8px; font-weight: 400; cursor: pointer; display: inline-flex; align-items: center; gap: 4px; font-family: inherit; }
.sb-btn:hover { background: var(--bg-hover); color: var(--text); }
.sb-btn.active { background: var(--bg-active-soft); color: var(--brand-blue); font-weight: 500; }
.zoom-sel { height: 22px; border: 1px solid var(--border); border-radius: 5px; font-size: 11.5px; font-weight: 500; padding: 0 4px; background: var(--input-bg); color: var(--text); font-family: inherit; }

/* ===== 7. MODALS, COMMAND PALETTE & SHARED CONTROLS ===== */
.modal-backdrop { position: fixed; inset: 0; background: rgba(15,23,42,0.45); backdrop-filter: blur(4px); display: none; align-items: center; justify-content: center; z-index: 220; padding: 18px; }
.modal-backdrop.open { display: flex; }
.modal-box { background: var(--bg-card); color: var(--text); border: 1px solid var(--border); border-radius: 14px; width: 100%; max-width: 660px; max-height: 92vh; display: flex; flex-direction: column; box-shadow: var(--shadow-md); overflow: hidden; transition: max-width 0.16s; }
.modal-box.print-wide { max-width: 890px; }
.modal-header { padding: 13px 18px; background: var(--bg-bar); border-bottom: 1px solid var(--border); color: var(--text); display: flex; align-items: center; justify-content: space-between; }
.modal-header h3 { font-size: 14.8px; font-weight: 600; display: flex; align-items: center; gap: 8px; }
.modal-close { width: 28px; height: 28px; border-radius: 7px; border: none; background: transparent; color: var(--text-muted); font-size: 18px; cursor: pointer; }
.modal-close:hover { background: var(--bg-hover); color: var(--text); }
.modal-body { padding: 16px 18px; overflow-y: auto; flex: 1; }
.modal-footer { padding: 11px 18px; background: var(--bg-bar2); border-top: 1px solid var(--border-soft); display: flex; justify-content: flex-end; gap: 8px; }

/* Command Palette Modal (Ctrl+K) */
.cmd-backdrop { position: fixed; inset: 0; background: rgba(15,23,42,0.38); backdrop-filter: blur(3px); display: none; align-items: flex-start; justify-content: center; padding-top: 11vh; z-index: 250; }
.cmd-backdrop.open { display: flex; }
.cmd-box { width: 100%; max-width: 540px; background: var(--bg-card); border: 1px solid var(--border); border-radius: 13px; box-shadow: var(--shadow-md); overflow: hidden; }
.cmd-input-row { display: flex; align-items: center; gap: 9px; padding: 11px 14px; border-bottom: 1px solid var(--border); }
.cmd-input { flex: 1; border: none; outline: none; background: transparent; color: var(--text); font-size: 14px; font-weight: 400; font-family: inherit; }
.cmd-list { max-height: 360px; overflow-y: auto; padding: 6px; }
.cmd-item { width: 100%; border: none; background: transparent; color: var(--text); padding: 8px 10px; border-radius: 8px; display: flex; align-items: center; justify-content: space-between; gap: 10px; cursor: pointer; text-align: left; font-family: inherit; font-size: 13px; }
.cmd-item:hover, .cmd-item.selected { background: var(--bg-active-soft); color: var(--brand-blue); }
.cmd-item-sub { font-size: 11.4px; color: var(--text-muted); }

.print-layout { display: grid; grid-template-columns: 350px minmax(0, 1fr); gap: 16px; align-items: stretch; }
@media (max-width: 780px) { .print-layout { grid-template-columns: 1fr; } }
.print-prev-pane { background: var(--bg-stage); border: 1px solid var(--border); border-radius: 11px; padding: 12px; display: flex; flex-direction: column; align-items: center; justify-content: space-between; gap: 10px; }
.print-prev-canvas-wrap { flex: 1; width: 100%; min-height: 350px; display: flex; align-items: center; justify-content: center; background: rgba(15,23,42,0.06); border-radius: 8px; padding: 10px; overflow: hidden; }
.print-prev-canvas-wrap canvas { max-width: 100%; max-height: 380px; box-shadow: 0 6px 18px rgba(0,0,0,0.18); background: #FFF; border-radius: 2px; }
.print-row { display: grid; grid-template-columns: 116px minmax(0, 1fr); gap: 8px; align-items: center; margin-bottom: 8px; font-size: 12.4px; }
.print-row-top { align-items: flex-start; }
.print-sep { height: 1px; background: var(--border-soft); margin: 8px 0; }
.sig-vis-row { display: flex; align-items: center; gap: 7px; }
.sig-vis-chk { display: inline-flex; align-items: center; gap: 4px; font-size: 11.4px; font-weight: 500; color: #059669; cursor: pointer; white-space: nowrap; padding: 4px 7px; border-radius: 7px; border: 1px solid rgba(16,185,129,0.35); background: rgba(16,185,129,0.08); flex-shrink: 0; }
.sig-vis-chk input { accent-color: #10B981; cursor: pointer; }
.usb-tabs { display: flex; gap: 22px; border-bottom: 1px solid var(--border); margin-bottom: 13px; padding: 0 2px; }
.usb-tab-btn { border: none; background: transparent; color: var(--text-muted); font-size: 13px; font-weight: 500; padding: 8px 2px 9px; cursor: pointer; border-bottom: 2px solid transparent; margin-bottom: -1px; display: inline-flex; align-items: center; gap: 6px; font-family: inherit; transition: 0.14s; }
.usb-tab-btn:hover { color: var(--text); }
.usb-tab-btn.active { color: #C26B3B; border-bottom-color: #C26B3B; font-weight: 600; }
body.theme-dark .usb-tab-btn.active { color: #F59E0B; border-bottom-color: #F59E0B; }
.usb-cert-card { border: 1.5px solid var(--border); border-radius: 11px; padding: 13px 15px; background: var(--bg-card); cursor: pointer; transition: 0.14s; margin-bottom: 10px; }
.usb-cert-card:hover { border-color: #C26B3B; }
.usb-cert-card.selected { border-color: #C26B3B; box-shadow: 0 0 0 2px rgba(194,107,59,0.16); background: rgba(194,107,59,0.03); }
body.theme-dark .usb-cert-card.selected { border-color: #F59E0B; box-shadow: 0 0 0 2px rgba(245,158,11,0.18); background: rgba(245,158,11,0.05); }
.usb-cert-head { display: flex; align-items: center; justify-content: space-between; gap: 8px; margin-bottom: 10px; padding-bottom: 8px; border-bottom: 1px solid var(--border-soft); }
.usb-radio-dot { width: 16px; height: 16px; border-radius: 50%; border: 2px solid #C26B3B; display: inline-flex; align-items: center; justify-content: center; flex-shrink: 0; }
.usb-cert-card.selected .usb-radio-dot::after { content: ""; width: 8px; height: 8px; border-radius: 50%; background: #C26B3B; }
body.theme-dark .usb-radio-dot { border-color: #F59E0B; }
body.theme-dark .usb-cert-card.selected .usb-radio-dot::after { background: #F59E0B; }
.usb-badge-green { background: #10B981; color: #FFFFFF; font-size: 11px; font-weight: 600; padding: 3px 9px; border-radius: 6px; white-space: nowrap; }
.usb-kv-grid { display: grid; grid-template-columns: 168px minmax(0, 1fr); gap: 5px 10px; font-size: 12.2px; line-height: 1.48; }
.usb-kv-k { color: var(--text-muted); font-weight: 400; }
.usb-kv-v { color: var(--text); font-weight: 500; word-break: break-word; }
.usb-empty-box { border: 1.5px dashed var(--border); border-radius: 12px; padding: 24px 18px; text-align: center; background: var(--bg-stage); margin-bottom: 12px; }
.eng-toggle-btn { border: 1px solid var(--border); background: var(--bg-card); color: var(--text-sub); border-radius: 7px; padding: 3px 9px; font-size: 11.5px; font-weight: 500; cursor: pointer; font-family: inherit; display: inline-flex; align-items: center; gap: 5px; }
.eng-toggle-btn:hover { background: var(--bg-hover); color: var(--text); }

.form-grid { display: grid; grid-template-columns: minmax(0, 1fr) minmax(0, 1fr); gap: 10px; margin-bottom: 10px; }
.form-group { display: flex; flex-direction: column; gap: 4px; margin-bottom: 10px; min-width: 0; }
.form-label { font-size: 12.2px; font-weight: 500; color: var(--text-sub); overflow: hidden; text-overflow: ellipsis; }
.form-control { width: 100%; max-width: 100%; min-width: 0; padding: 7.5px 10px; border: 1px solid var(--border); border-radius: 8px; font-size: 12.8px; outline: none; font-family: inherit; background: var(--input-bg); color: var(--text); }
.form-control:focus { border-color: var(--accent-blue); box-shadow: 0 0 0 3px rgba(37,99,235,0.12); }
.sub-card { background: var(--bg-stage); border: 1px solid var(--border); border-radius: 10px; padding: 12px; margin-bottom: 12px; }
.sub-title { font-size: 12.6px; font-weight: 600; color: var(--text); margin-bottom: 8px; }

.btn { padding: 7px 14px; border-radius: 8px; border: 1px solid transparent; font-size: 12.6px; font-weight: 500; cursor: pointer; display: inline-flex; align-items: center; gap: 6px; text-decoration: none; font-family: inherit; transition: 0.13s; }
.btn-secondary { background: var(--bg-card); color: var(--text); border-color: var(--border); }
.btn-secondary:hover { background: var(--bg-hover); }
.btn-primary { background: #2563EB; color: #FFF; }
.btn-primary:hover { background: #1D4ED8; }
.btn-primary:disabled { opacity: 0.55; cursor: not-allowed; }
.btn-success { background: #059669; color: #FFF; }
.btn-success:hover { background: #047857; }

.logo-preview {
  display: flex; align-items: center; justify-content: center; min-height: 110px; max-height: 165px;
  border: 1px dashed var(--border); border-radius: 9px; padding: 8px; margin-top: 8px;
  background-image: linear-gradient(45deg, #E5E7EB 25%, transparent 25%), linear-gradient(-45deg, #E5E7EB 25%, transparent 25%), linear-gradient(45deg, transparent 75%, #E5E7EB 75%), linear-gradient(-45deg, transparent 75%, #E5E7EB 75%);
  background-size: 14px 14px; background-position: 0 0, 0 7px, 7px -7px, -7px 0; background-color: #FFF;
}
.logo-preview img { max-height: 140px; max-width: 100%; object-fit: contain; }

.about-hero { background: linear-gradient(135deg, #1E293B, #0F4C81); color: #FFF; border-radius: 12px; padding: 15px 17px; display: flex; align-items: center; gap: 14px; margin-bottom: 13px; }
.donate-card { background: #FFFBEB; color: #78350F; border: 1px solid #FCD34D; border-radius: 12px; padding: 13px 15px; margin-bottom: 13px; display: flex; align-items: center; justify-content: space-between; gap: 12px; }
.donate-stk { font-family: Consolas, monospace; font-size: 18px; font-weight: 700; color: #B45309; background: #FFF; padding: 3px 10px; border-radius: 7px; border: 1px dashed #D97706; display: inline-block; margin: 4px 0; }
.donate-qr { width: 106px; height: 106px; border-radius: 8px; border: 1px solid #FDE68A; background: #FFF; object-fit: contain; flex-shrink: 0; }
.cl-entry { background: var(--bg-stage); border: 1px solid var(--border); border-left: 3px solid #2563EB; border-radius: 9px; padding: 10px 13px; margin-bottom: 8px; }
.cl-items { padding-left: 18px; font-size: 12.2px; color: var(--text-sub); line-height: 1.55; margin-top: 5px; }

#sigCanvas { border: 1.5px dashed var(--border); border-radius: 10px; background: #FFF; cursor: crosshair; width: 100%; height: 180px; display: block; }
.code-area { width: 100%; height: 260px; border: 1px solid var(--border); border-radius: 8px; padding: 10px; font-family: Consolas, 'Segoe UI', monospace; font-size: 12.4px; resize: vertical; user-select: text; background: var(--input-bg); color: var(--text); }

.toast {
  position: fixed; bottom: 38px; right: 20px; z-index: 300;
  background: #181B22; color: #FFF; padding: 9px 15px; border-radius: 10px;
  font-size: 12.6px; font-weight: 400; box-shadow: 0 10px 26px rgba(0,0,0,0.22);
  border-left: 3px solid #2563EB; transform: translateY(100px); opacity: 0; transition: 0.22s;
}
.toast.show { transform: translateY(0); opacity: 1; }

.inline-text-editor { position: absolute; z-index: 60; display: none; flex-direction: column; gap: 5px; min-width: 290px; max-width: 520px; pointer-events: auto; }
.inline-text-editor.open { display: flex; }
.ite-toolbar { display: flex; align-items: center; flex-wrap: wrap; gap: 4px; background: #181B22; color: #F8FAFC; padding: 5px 7px; border-radius: 9px; box-shadow: 0 10px 26px rgba(0,0,0,0.3); border: 1px solid #334155; }
.ite-sel { height: 26px; border: 1px solid #475569; border-radius: 6px; padding: 0 5px; font-size: 11.5px; font-weight: 500; background: #1E293B; color: #F8FAFC; outline: none; }
.ite-btn { min-width: 26px; height: 26px; border: 1px solid #475569; border-radius: 6px; background: #1E293B; color: #F8FAFC; font-size: 12px; font-weight: 600; cursor: pointer; display: inline-flex; align-items: center; justify-content: center; padding: 0 6px; }
.ite-btn:hover { background: #334155; }
.ite-btn.active { background: #2563EB; border-color: #60A5FA; color: #FFF; }
.ite-btn.ok { background: #059669; border-color: #10B981; color: #FFF; }
.ite-btn.cancel { background: #DC2626; border-color: #F87171; color: #FFF; }
.ite-area { min-width: 220px; min-height: 44px; padding: 6px 8px; border-radius: 6px; border: 1.5px dashed #2563EB; background: rgba(255,255,255,0.95); color: #111827; outline: none; resize: both; line-height: 1.25; box-shadow: 0 6px 18px rgba(0,0,0,0.16); user-select: text; }

.stage-banner { display: none; align-items: center; justify-content: space-between; gap: 12px; flex-wrap: wrap; width: 100%; max-width: 960px; padding: 9px 14px; border-radius: 10px; font-size: 12.5px; font-weight: 500; }
.stage-banner.open { display: flex; }
.stage-banner.sig { background: #FFFBEB; border: 1px solid #F59E0B; color: #78350F; }
.stage-banner.dewarp { background: #EFF6FF; border: 1px solid #3B82F6; color: #1E3A8A; }
.stage-banner.tokensign { background: #ECFDF5; border: 1.5px solid #10B981; color: #065F46; }
body.theme-dark .stage-banner { color: var(--text); background: var(--bg-card); }

.eraser-swatch { width: 16px; height: 16px; border-radius: 50%; border: 1.5px solid #94A3B8; display: inline-block; vertical-align: middle; background: #FFFFFF; }
.prop-group-eraser { display: none; align-items: center; gap: 6px; padding: 2px 8px; border-radius: 7px; background: rgba(219,39,119,0.08); border: 1px solid rgba(219,39,119,0.35); font-size: 11.8px; }
.prop-group-eraser.show { display: inline-flex; }
</style>
</head>
<body>

<!-- ==================== 1. UNIFIED SINGLE-ROW HEADER & RIBBON BAR ==================== -->
<header class="menubar">
  <!-- Nút Trang chủ (kèm Logo thu nhỏ) & Nút + Mở nằm ngay cùng 1 hàng -->
  <div class="hdr-brand-cluster">
    <button class="top-icon-pill home-active" id="btnHomeTab" onclick="showHomeScreen()" title="Trang chủ RinPDF">
      <svg width="17" height="17" viewBox="0 0 64 64" fill="none" style="flex-shrink:0;">
        <rect x="3" y="3" width="58" height="58" rx="14" fill="#1E293B" stroke="#475569" stroke-width="2"/>
        <path d="M13 8.5H40.5L51 19V44H13V8.5Z" fill="#F8FAFC"/>
        <rect x="13" y="8.5" width="3.5" height="35.5" fill="#2563EB"/>
        <path d="M40.5 8.5L51 19H40.5V8.5Z" fill="#2563EB"/>
        <rect x="7.5" y="39" width="49" height="16.5" rx="5.2" fill="#DC2626"/>
      </svg>
    </button>
    <button class="top-icon-pill" onclick="triggerOpenPdf()" title="Mở tệp PDF (Ctrl+O)">
      <svg class="ic ic-sm" viewBox="0 0 24 24"><path d="M12 5v14M5 12h14"/></svg>
      <span>Mở</span>
    </button>
  </div>

  <!-- Thanh Menu chính (Tệp, Chỉnh sửa, Xem, Ký, Công cụ, Trợ giúp) -->
  <div class="menu-group">
    <div class="menu-wrap" id="menuFile">
      <button class="menu-trigger" onclick="toggleMenu('menuFile', event)">Tệp</button>
      <div class="menu-dropdown">
        <button class="m-item" onclick="closeMenus(); triggerOpenPdf()"><span class="m-left"><span class="m-ico">📂</span>Mở...</span><span class="m-key">Ctrl+O</span></button>
        <button class="m-item" onclick="closeMenus(); createNewBlankPdf()"><span class="m-left"><span class="m-ico">➕</span>Tạo tệp PDF trắng mới</span><span class="m-key">Ctrl+N</span></button>
        <button class="m-item" onclick="closeMenus(); openConvertToPdfModal()"><span class="m-left"><span class="m-ico">📥</span>Tạo PDF từ Word / Excel / Ảnh...</span><span class="m-key">▸</span></button>
        <button class="m-item" onclick="closeMenus(); openCombineFilesModal()"><span class="m-left"><span class="m-ico">📚</span>Kết hợp tệp thành PDF...</span></button>
        <div class="m-sep"></div>
        <button class="m-item" onclick="closeMenus(); saveCurrentPdf(false)"><span class="m-left"><span class="m-ico">💾</span>Lưu</span><span class="m-key">Ctrl+S</span></button>
        <button class="m-item" onclick="closeMenus(); saveCurrentPdf(true)"><span class="m-left"><span class="m-ico">📝</span>Lưu thành...</span><span class="m-key">Shift+Ctrl+S</span></button>
        <button class="m-item" onclick="closeMenus(); openSaveOtherModal()"><span class="m-left"><span class="m-ico">🛡️</span>Lưu dạng khác (Nén / Chỉ đọc)...</span></button>
        <button class="m-item" onclick="closeMenus(); openSuiteTab('convert')"><span class="m-left"><span class="m-ico">📤</span>Xuất PDF sang Word / Excel / PPT / Ảnh...</span></button>
        <button class="m-item" onclick="closeMenus(); closeActiveTab()"><span class="m-left"><span class="m-ico">✖️</span>Đóng tài liệu</span><span class="m-key">Ctrl+W</span></button>
        <div class="m-sep"></div>
        <button class="m-item" onclick="closeMenus(); openProtectModal()"><span class="m-left"><span class="m-ico">🔒</span>Bảo vệ bằng mật khẩu...</span></button>
        <button class="m-item" onclick="closeMenus(); printCurrentPdf()"><span class="m-left"><span class="m-ico">🖨️</span>In...</span><span class="m-key">Ctrl+P</span></button>
        <button class="m-item" onclick="closeMenus(); openDocPropertiesModal()"><span class="m-left"><span class="m-ico">ℹ️</span>Thuộc tính tài liệu...</span><span class="m-key">Ctrl+D</span></button>
        <div class="m-sep"></div>
        <div id="menuRecentList"></div>
        <div class="m-sep"></div>
        <button class="m-item" onclick="closeMenus(); openWindowsDefaultAppModal()"><span class="m-left"><span class="m-ico">📌</span>Đặt mở PDF mặc định Windows...</span></button>
        <button class="m-item" onclick="closeMenus(); openSettingsModal()"><span class="m-left"><span class="m-ico">⚙️</span>Cài đặt &amp; Gemini API Key...</span><span class="m-key">Ctrl+,</span></button>
        <button class="m-item" onclick="closeMenus(); requestAppExit()"><span class="m-left"><span class="m-ico">🚪</span>Thoát phần mềm</span><span class="m-key">Ctrl+Q</span></button>
      </div>
    </div>

    <div class="menu-wrap" id="menuEdit">
      <button class="menu-trigger" onclick="toggleMenu('menuEdit', event)">Chỉnh sửa</button>
      <div class="menu-dropdown">
        <button class="m-item" onclick="closeMenus(); undoAnn()"><span class="m-left"><span class="m-ico">↩️</span>Hoàn tác</span><span class="m-key">Ctrl+Z</span></button>
        <button class="m-item" onclick="closeMenus(); redoAnn()"><span class="m-left"><span class="m-ico">↪️</span>Làm lại</span><span class="m-key">Ctrl+Y</span></button>
        <div class="m-sep"></div>
        <button class="m-item" onclick="closeMenus(); cutSelectedAnn()"><span class="m-left"><span class="m-ico">✂️</span>Cắt đối tượng</span><span class="m-key">Ctrl+X</span></button>
        <button class="m-item" onclick="closeMenus(); copySelectedAnn()"><span class="m-left"><span class="m-ico">📋</span>Sao chép đối tượng</span><span class="m-key">Ctrl+C</span></button>
        <button class="m-item" onclick="closeMenus(); pasteAnn()"><span class="m-left"><span class="m-ico">📌</span>Dán đối tượng</span><span class="m-key">Ctrl+V</span></button>
        <button class="m-item" onclick="closeMenus(); deleteSelectedAnn()"><span class="m-left"><span class="m-ico">❌</span>Xóa đối tượng chọn</span><span class="m-key">Del</span></button>
        <div class="m-sep"></div>
        <button class="m-item" onclick="closeMenus(); openOrganizeGrid()"><span class="m-left"><span class="m-ico">🗂️</span>Sắp xếp trang (Lưới)...</span></button>
        <button class="m-item" onclick="closeMenus(); openInsertPageModal(null, 'after')"><span class="m-left"><span class="m-ico">📄</span>Chèn trang mới...</span></button>
        <button class="m-item" onclick="closeMenus(); rotateCurrentPage(90)"><span class="m-left"><span class="m-ico">↻</span>Xoay phải 90°</span></button>
        <button class="m-item" onclick="closeMenus(); rotateCurrentPage(270)"><span class="m-left"><span class="m-ico">↺</span>Xoay trái 90°</span></button>
        <button class="m-item" onclick="closeMenus(); autoOrientPages('page')"><span class="m-left"><span class="m-ico">🧭</span>Tự xoay thẳng trang</span></button>
        <button class="m-item" onclick="closeMenus(); openStraightenModal()"><span class="m-left"><span class="m-ico">📐</span>Tự làm phẳng trang scan...</span><span class="m-key">Ctrl+Shift+F</span></button>
        <button class="m-item" onclick="closeMenus(); setTool('redact')"><span class="m-left"><span class="m-ico">⬛</span>Bôi đen ẩn thông tin vĩnh viễn</span><span class="m-key">Ctrl+Shift+X</span></button>
      </div>
    </div>

    <div class="menu-wrap" id="menuView">
      <button class="menu-trigger" onclick="toggleMenu('menuView', event)">Xem</button>
      <div class="menu-dropdown">
        <button class="m-item" onclick="closeMenus(); toggleNavDrawer()"><span class="m-left"><span class="m-check on" id="chkNav">✓</span>Bảng công cụ trái</span><span class="m-key">F5</span></button>
        <button class="m-item" onclick="closeMenus(); togglePdfToolsBar()"><span class="m-left"><span class="m-check" id="chkToolsBar"></span>Thanh chỉnh sửa PDF</span><span class="m-key">F6</span></button>
        <button class="m-item" onclick="closeMenus(); toggleCommentsPanel()"><span class="m-left"><span class="m-check" id="chkComments"></span>Cửa sổ Nhận xét</span><span class="m-key">F7</span></button>
        <div class="m-sep"></div>
        <button class="m-item" onclick="closeMenus(); openNavTab('pages')"><span class="m-left"><span class="m-ico">📑</span>Trang thu nhỏ</span></button>
        <button class="m-item" onclick="closeMenus(); openNavTab('bookmarks')"><span class="m-left"><span class="m-ico">🔖</span>Dấu trang (Mục lục)</span></button>
        <button class="m-item" onclick="closeMenus(); focusSearchPane()"><span class="m-left"><span class="m-ico">🔎</span>Tìm kiếm (cả file scan)</span><span class="m-key">Ctrl+F</span></button>
        <div class="m-sep"></div>
        <button class="m-item" onclick="closeMenus(); setViewMode('single')"><span class="m-left"><span class="m-ico">📄</span>Một trang</span></button>
        <button class="m-item" onclick="closeMenus(); setViewMode('continuous')"><span class="m-left"><span class="m-ico">📜</span>Cuộn liên tục</span></button>
        <button class="m-item" onclick="closeMenus(); setViewMode('two')"><span class="m-left"><span class="m-ico">📖</span>Hai trang song song</span></button>
        <div class="m-sep"></div>
        <button class="m-item" onclick="closeMenus(); toggleTheme()"><span class="m-left"><span class="m-ico">🌗</span>Chuyển Sáng / Tối</span></button>
        <button class="m-item" onclick="closeMenus(); toggleFullscreen()"><span class="m-left"><span class="m-ico">🖥️</span>Toàn màn hình</span><span class="m-key">F11</span></button>
      </div>
    </div>

    <div class="menu-wrap" id="menuSign">
      <button class="menu-trigger" onclick="toggleMenu('menuSign', event)">Ký</button>
      <div class="menu-dropdown">
        <button class="m-item" onclick="closeMenus(); openVgcaTokenModal()"><span class="m-left"><span class="m-ico">🔐</span>Ký số USB Token / VGCA...</span></button>
        <button class="m-item" onclick="closeMenus(); openSignatureModal()"><span class="m-left"><span class="m-ico">✒️</span>Ký tên tay / Chèn ảnh con dấu...</span></button>
        <button class="m-item" onclick="closeMenus(); openStampModal()"><span class="m-left"><span class="m-ico">📌</span>Đóng dấu hành chính...</span></button>
        <button class="m-item" onclick="closeMenus(); openSuiteTab('esign')"><span class="m-left"><span class="m-ico">📋</span>Điền &amp; Ký / Chuẩn bị biểu mẫu</span></button>
        <div class="m-sep"></div>
        <button class="m-item" onclick="closeMenus(); openStripSignatureModal()"><span class="m-left"><span class="m-ico">🔏</span>Chỉnh sửa PDF có CKS / Xóa Chữ ký số...</span><span class="m-key">Ctrl+Shift+G</span></button>
      </div>
    </div>

    <div class="menu-wrap" id="menuTools">
      <button class="menu-trigger" onclick="toggleMenu('menuTools', event)">Công cụ</button>
      <div class="menu-dropdown">
        <button class="m-item" onclick="closeMenus(); openCommandPalette()"><span class="m-left"><span class="m-ico">🔎</span>Tìm công cụ &amp; lệnh nhanh...</span><span class="m-key">Ctrl+K</span></button>
        <div class="m-sep"></div>
        <button class="m-item" onclick="closeMenus(); openOcrModal('page')"><span class="m-left"><span class="m-ico">🔍</span>Quét &amp; OCR PDF (Searchable)</span></button>
        <button class="m-item" onclick="closeMenus(); openEnhancePageModal()"><span class="m-left"><span class="m-ico">✨</span>Làm nét trang scan OpenCV</span></button>
        <button class="m-item" onclick="closeMenus(); openCompressModal()"><span class="m-left"><span class="m-ico">🗜️</span>Nén dung lượng PDF</span></button>
        <button class="m-item" onclick="closeMenus(); openWatermarkModal()"><span class="m-left"><span class="m-ico">🛡️</span>Đóng dấu Logo bản quyền</span></button>
        <button class="m-item" onclick="closeMenus(); openHeaderFooterModal()"><span class="m-left"><span class="m-ico">📑</span>Đầu trang, Chân trang &amp; Số trang</span></button>
        <button class="m-item" onclick="closeMenus(); openBackgroundModal()"><span class="m-left"><span class="m-ico">🎨</span>Thêm màu nền trang</span></button>
        <button class="m-item" onclick="closeMenus(); openUnlockPdfModal()"><span class="m-left"><span class="m-ico">🔓</span>Mở khóa mật khẩu PDF</span></button>
        <button class="m-item" onclick="closeMenus(); toggleComparePdf()"><span class="m-left"><span class="m-ico">⚖️</span>So sánh 2 tệp PDF song song</span></button>
      </div>
    </div>

    <div class="menu-wrap" id="menuHelp">
      <button class="menu-trigger" onclick="toggleMenu('menuHelp', event)">Trợ giúp</button>
      <div class="menu-dropdown">
        <button class="m-item" onclick="closeMenus(); openUpdateModal(true)"><span class="m-left"><span class="m-ico">🔄</span>Kiểm tra cập nhật phần mềm...</span><span class="m-key">GitHub</span></button>
        <div class="m-sep"></div>
        <button class="m-item" onclick="closeMenus(); openSettingsModal()"><span class="m-left"><span class="m-ico">🔑</span>Nhập / Xóa Gemini API Key...</span><span class="m-key">Ctrl+,</span></button>
        <button class="m-item" onclick="closeMenus(); openWindowsDefaultAppModal()"><span class="m-left"><span class="m-ico">📌</span>Đặt mở PDF mặc định Windows</span></button>
        <div class="m-sep"></div>
        <button class="m-item" onclick="closeMenus(); openAboutModal()"><span class="m-left"><span class="m-ico">📜</span>Bản quyền, Nhật ký &amp; Ủng hộ Cafe</span></button>
      </div>
    </div>
  </div>

  <!-- 4 TAB RIBBON RÚT GỌN -->
  <div class="suite-tabs">
    <button class="suite-tab active" id="st_all" onclick="onRibbonModeClick('all')">Tất cả công cụ</button>
    <button class="suite-tab" id="st_edit" onclick="onRibbonModeClick('edit')">Chỉnh sửa</button>
    <button class="suite-tab" id="st_convert" onclick="onRibbonModeClick('convert')">Chuyển đổi</button>
    <button class="suite-tab" id="st_esign" onclick="onRibbonModeClick('esign')">Ký điện tử</button>
  </div>

  <div class="ribbon-spacer"></div>

  <!-- Hộp tìm công cụ và lệnh Ctrl+K -->
  <button class="cmd-search-btn" onclick="openCommandPalette()" title="Tìm nhanh mọi công cụ và lệnh (Ctrl+K)">
    <span style="display:inline-flex;align-items:center;gap:6px;overflow:hidden;white-space:nowrap;">
      <svg class="ic ic-sm" viewBox="0 0 24 24"><circle cx="11" cy="11" r="7"/><path d="M21 21l-4.35-4.35"/></svg>
      <span>Tìm công cụ<span class="cmd-lbl-long"> và lệnh</span></span>
    </span>
    <span class="cmd-kbd">Ctrl+K</span>
  </button>

  <!-- Cụm thao tác nhanh + Tiện ích hệ thống gọn trên cùng 1 hàng -->
  <div class="menubar-right">
    <button class="icon-act-btn" onclick="saveCurrentPdf(false)" title="Lưu tệp PDF (Ctrl+S)">
      <svg class="ic" viewBox="0 0 24 24"><path d="M19 21H5a2 2 0 0 1-2-2V5a2 2 0 0 1 2-2h11l5 5v11a2 2 0 0 1-2 2z"/><polyline points="17 21 17 13 7 13 7 21"/><polyline points="7 3 7 8 15 8"/></svg>
    </button>
    <button class="icon-act-btn" onclick="printCurrentPdf()" title="In tài liệu PDF (Ctrl+P)">
      <svg class="ic" viewBox="0 0 24 24"><polyline points="6 9 6 2 18 2 18 9"/><path d="M6 18H4a2 2 0 0 1-2-2v-5a2 2 0 0 1 2-2h16a2 2 0 0 1 2 2v5a2 2 0 0 1-2 2h-2"/><rect x="6" y="14" width="12" height="8"/></svg>
    </button>
    <button class="icon-act-btn" onclick="openOutputFolderQuick()" title="Mở thư mục lưu tệp">
      <svg class="ic" viewBox="0 0 24 24"><path d="M22 19a2 2 0 0 1-2 2H4a2 2 0 0 1-2-2V5a2 2 0 0 1 2-2h5l2 3h9a2 2 0 0 1 2 2z"/></svg>
    </button>
    <span class="hdr-div"></span>
    <button class="update-pill-btn" id="btnHeaderUpdate" onclick="openUpdateModal(false)" title="Có bản cập nhật RinPDF Pro mới trên GitHub — Bấm để tải &amp; cập nhật tự động">
      <span class="upd-dot"></span>
      <span id="btnHeaderUpdateTxt">Cập nhật mới</span>
    </button>
    <button class="icon-act-btn" onclick="openUpdateModal(true)" title="Kiểm tra &amp; Cập nhật phần mềm mới nhất từ GitHub">
      <svg class="ic" viewBox="0 0 24 24"><polyline points="23 4 23 10 17 10"/><polyline points="1 20 1 14 7 14"/><path d="M3.51 9a9 9 0 0 1 14.85-3.36L23 10M1 14l4.64 4.36A9 9 0 0 0 20.49 15"/></svg>
    </button>
    <button class="icon-act-btn" onclick="openAboutModal()" title="Giới thiệu, Cộng đồng, Nhật ký cập nhật &amp; Ủng hộ tác giả">
      <svg class="ic" viewBox="0 0 24 24"><circle cx="12" cy="12" r="9"/><path d="M9.5 9.5a2.5 2.5 0 1 1 4.2 1.8c-.7.6-1.7 1.1-1.7 2.2"/><circle cx="12" cy="17" r="0.6" fill="currentColor"/></svg>
    </button>
    <button class="icon-act-btn" id="btnThemeToggle" onclick="toggleTheme()" title="Chuyển giao diện Sáng / Tối">
      <svg class="ic" viewBox="0 0 24 24"><circle cx="12" cy="12" r="4"/><path d="M12 2v2M12 20v2M4.93 4.93l1.41 1.41M17.66 17.66l1.41 1.41M2 12h2M20 12h2M6.34 17.66l-1.41 1.41M19.07 4.93l-1.41 1.41"/></svg>
    </button>
    <button class="icon-act-btn" onclick="openSettingsModal()" title="Cài đặt &amp; Gemini API Key (Ctrl+,)">
      <svg class="ic" viewBox="0 0 24 24"><circle cx="12" cy="12" r="3"/><path d="M19.4 15a1.65 1.65 0 0 0 .33 1.82l.06.06a2 2 0 1 1-2.83 2.83l-.06-.06a1.65 1.65 0 0 0-1.82-.33 1.65 1.65 0 0 0-1 1.51V21a2 2 0 1 1-4 0v-.09A1.65 1.65 0 0 0 9 19.4a1.65 1.65 0 0 0-1.82.33l-.06.06a2 2 0 1 1-2.83-2.83l.06-.06a1.65 1.65 0 0 0 .33-1.82 1.65 1.65 0 0 0-1.51-1H3a2 2 0 1 1 0-4h.09A1.65 1.65 0 0 0 4.6 9a1.65 1.65 0 0 0-.33-1.82l-.06-.06a2 2 0 1 1 2.83-2.83l.06.06a1.65 1.65 0 0 0 1.82.33H9a1.65 1.65 0 0 0 1-1.51V3a2 2 0 1 1 4 0v.09a1.65 1.65 0 0 0 1 1.51 1.65 1.65 0 0 0 1.82-.33l.06-.06a2 2 0 1 1 2.83 2.83l-.06.06a1.65 1.65 0 0 0-.33 1.82V9c.26.6.85 1 1.51 1H21a2 2 0 1 1 0 4h-.09a1.65 1.65 0 0 0-1.51 1z"/></svg>
    </button>
  </div>

  <!-- Hidden file inputs -->
  <input type="file" id="openPdfInput" accept=".pdf" multiple style="display:none" onchange="handleOpenPdfFiles(this)">
  <input type="file" id="insertAnyInput" accept=".pdf,image/*" multiple style="display:none" onchange="handleInsertAnyFiles(this)">
  <input type="file" id="replacePageInput" accept=".pdf,image/*" style="display:none" onchange="handleReplacePageFile(this)">
  <input type="file" id="insertImgPageInput" accept="image/*" style="display:none" onchange="handleInsertImgOnPage(this)">
  <input type="file" id="addAttachmentInput" style="display:none" onchange="handleAddAttachmentFile(this)">
  <input type="file" id="comparePdfInput" accept=".pdf" style="display:none" onchange="handleCompareFile(this)">
</header>

<!-- ==================== 2. THANH TAB TỆP ĐANG MỞ (Ẩn hoàn toàn ở Trang chủ; chỉ hiện 30px khi mở PDF) ==================== -->
<div class="doctabs-strip" id="docTabsStrip">
  <div class="doctabs-list" id="docTabsBar"></div>
  <button class="top-icon-pill" style="height:23px;padding:0 7px;font-size:12px;" onclick="triggerOpenPdf()" title="Mở thêm tệp PDF vào Tab mới (Ctrl+O)">+ Tab mới</button>
</div>

<!-- ==================== 3. THANH ĐIỀU KHIỂN NGỮ CẢNH (Chỉ hiện khi đang mở PDF!) ==================== -->
<div class="tb-row1" id="docContextStrip">
  <button class="tb-btn primary" onclick="saveCurrentPdf(false)" title="Lưu (Ctrl+S)">Lưu</button>
  <button class="tb-btn" onclick="undoAnn()" title="Hoàn tác (Ctrl+Z)">↩</button>
  <button class="tb-btn" onclick="redoAnn()" title="Làm lại (Ctrl+Y)">↪</button>
  <div class="tb-sep"></div>

  <input type="number" id="pageJumpInput" class="page-jump" value="0" min="1" onchange="jumpPage(this.value)">
  <span id="totalPagesLbl" style="font-size:12px;color:var(--text-muted);margin:0 2px;">/ 0</span>
  <button class="tb-btn" onclick="stepPage(-1)" title="Trang trước">↑</button>
  <button class="tb-btn" onclick="stepPage(1)" title="Trang sau">↓</button>
  <div class="tb-sep"></div>

  <button class="tb-btn active" id="btnTool_select" onclick="setTool('select')" title="Chọn & kéo thả (V)">Chọn</button>
  <button class="tb-btn" id="btnTool_pan" onclick="setTool('pan')" title="Kéo cuộn trang (H)">Bàn tay</button>
  <div class="tb-sep"></div>

  <button class="tb-btn" onclick="rotateCurrentPage(270)" title="Xoay trái 90°">↺</button>
  <button class="tb-btn" onclick="rotateCurrentPage(90)" title="Xoay phải 90°">↻</button>
  <button class="tb-btn" onclick="autoOrientPages('page')" title="Tự nhận diện & xoay thẳng">Tự xoay</button>
  <button class="tb-btn" id="btnTool_crop" onclick="setTool('crop')" title="Cắt lề trang">Cắt</button>
  <button class="tb-btn" id="btnCompare" onclick="toggleComparePdf()" title="So sánh 2 tệp PDF">So sánh</button>

  <span id="toolHintBar" style="margin-left:8px;color:var(--text-muted);font-size:11.6px;white-space:nowrap;overflow:hidden;text-overflow:ellipsis;max-width:260px;"></span>

  <div style="margin-left:auto; display:flex; align-items:center; gap:5px;">
    <button class="tb-btn" id="btnTogglePdfTools" onclick="togglePdfToolsBar()" title="Mở/đóng thanh công cụ Chỉnh sửa nhanh (F6)">Công cụ chỉnh sửa ▾</button>
    <button class="tb-btn" id="btnToggleComments" onclick="toggleCommentsPanel()" title="Mở/đóng Nhận xét (F7)">Nhận xét (<span id="commentsCount">0</span>)</button>
  </div>
</div>

<!-- ==================== 4. THANH CHỈNH SỬA RÚT GỌN (Ẩn mặc định — chỉ mở khi bấm Chỉnh sửa hoặc F6) ==================== -->
<div class="tb-row2 hidden" id="pdfToolsBar">
  <button class="tb-stack" id="btnTool_text" onclick="setTool('text')" title="Thêm / Sửa chữ (Ctrl+E)">Thêm chữ</button>
  <button class="tb-stack" id="btnTool_eraser" onclick="setTool('eraser')" title="Cục tẩy đồng màu giấy (Ctrl+R)">Cục tẩy</button>
  <button class="tb-stack" id="btnTool_note" onclick="setTool('note')" title="Ghi chú dán (Ctrl+M)">Ghi chú</button>
  <button class="tb-stack" id="btnTool_draw" onclick="setTool('draw')" title="Vẽ hình / nét tự do (Ctrl+G)">Vẽ</button>

  <div class="markup-grid" title="Đánh dấu văn bản">
    <button class="mini-chip" id="btnTool_highlight" onclick="setTool('highlight')" style="background:#FEF08A;color:#713F12;" title="Tô sáng (Ctrl+H)">ab</button>
    <button class="mini-chip" id="btnTool_underline" onclick="setTool('underline')" style="text-decoration:underline;color:#2563EB;" title="Gạch chân (Ctrl+U)">ab</button>
    <button class="mini-chip" id="btnTool_strike" onclick="setTool('strike')" style="text-decoration:line-through;color:#DC2626;" title="Gạch ngang (Ctrl+T)">ab</button>
    <button class="mini-chip" id="btnTool_link" onclick="setTool('link')" title="Thêm liên kết (Ctrl+L)">Link</button>
  </div>

  <button class="tb-stack" id="btnTool_whiteout" onclick="setTool('whiteout')" title="Che khung trắng">Che trắng</button>
  <button class="tb-stack" id="btnTool_redact" onclick="setTool('redact')" title="Bôi đen bảo mật vĩnh viễn">Bôi đen</button>
  <button class="tb-stack" id="btnTool_snap_ocr" onclick="setTool('snap_ocr')" title="Chụp vùng / Đọc chữ OCR">Chụp OCR</button>
  <button class="tb-stack" onclick="triggerInsertImageOnPage()" title="Chèn hình ảnh lên trang">Chèn ảnh</button>
  <button class="tb-stack" onclick="openSignatureModal()" title="Ký tên tay / Chèn con dấu">Ký tay</button>
  <button class="tb-stack" onclick="openVgcaTokenModal()" title="Ký số USB Token / VGCA">Ký số</button>

  <div class="tb-sep"></div>

  <!-- Thanh định dạng chữ & nét vẽ gọn ngay trong thanh chỉnh sửa -->
  <input type="color" id="propColor" value="#DC2626" style="width:24px;height:24px;border:1px solid var(--border);border-radius:5px;background:none;cursor:pointer;" title="Màu chữ / nét vẽ">
  <select id="propFontFamily" class="mf-sel" title="Phông chữ Tiếng Việt">
    <optgroup label="Phông chữ hành chính &amp; phổ thông (21)">
      <option value="Times New Roman" selected>Times New Roman</option>
      <option value="Arial">Arial</option>
      <option value="Calibri">Calibri</option>
      <option value="Cambria">Cambria</option>
      <option value="Segoe UI">Segoe UI</option>
      <option value="Tahoma">Tahoma</option>
      <option value="Verdana">Verdana</option>
      <option value="Georgia">Georgia</option>
      <option value="Garamond">Garamond</option>
      <option value="Palatino Linotype">Palatino Linotype</option>
      <option value="Trebuchet MS">Trebuchet MS</option>
      <option value="Book Antiqua">Book Antiqua</option>
      <option value="Century Gothic">Century Gothic</option>
      <option value="Constantia">Constantia</option>
      <option value="Corbel">Corbel</option>
      <option value="Candara">Candara</option>
      <option value="Franklin Gothic Medium">Franklin Gothic Medium</option>
      <option value="Arial Narrow">Arial Narrow</option>
      <option value="Microsoft Sans Serif">Microsoft Sans Serif</option>
      <option value="Comic Sans MS">Comic Sans MS</option>
      <option value="Impact">Impact</option>
    </optgroup>
    <optgroup label="Phông chữ hiện đại Việt hóa (10)">
      <option value="Roboto">Roboto</option>
      <option value="Inter">Inter</option>
      <option value="Open Sans">Open Sans</option>
      <option value="Be Vietnam Pro">Be Vietnam Pro</option>
      <option value="Montserrat">Montserrat</option>
      <option value="Merriweather">Merriweather</option>
      <option value="Lora">Lora</option>
      <option value="Nunito">Nunito</option>
      <option value="Oswald">Oswald</option>
      <option value="Lexend">Lexend</option>
    </optgroup>
    <optgroup label="Phông chữ đều nét / Bảng số (3)">
      <option value="Courier New">Courier New</option>
      <option value="Consolas">Consolas</option>
      <option value="JetBrains Mono">JetBrains Mono</option>
    </optgroup>
    <optgroup label="Thư pháp &amp; Nghệ thuật Việt hóa (9)">
      <option value="Dancing Script">Dancing Script</option>
      <option value="Charm">Charm</option>
      <option value="Charmonman">Charmonman</option>
      <option value="Pacifico">Pacifico</option>
      <option value="Pattaya">Pattaya</option>
      <option value="Sriracha">Sriracha</option>
      <option value="Patrick Hand">Patrick Hand</option>
      <option value="Playfair Display">Playfair Display</option>
      <option value="Great Vibes">Great Vibes</option>
    </optgroup>
  </select>
  <select id="propFontSize" class="mf-sel" style="width:54px;" title="Cỡ chữ">
    <option value="10">10</option><option value="12">12</option><option value="13">13</option><option value="14" selected>14</option><option value="16">16</option><option value="18">18</option><option value="22">22</option><option value="28">28</option><option value="36">36</option>
  </select>
  <button class="mf-chip" id="propBoldBtn" onclick="togglePropBold()" title="In đậm">B</button>
  <button class="mf-chip" id="propItalicBtn" onclick="togglePropItalic()" style="font-style:italic;" title="In nghiêng">I</button>
  <button class="mf-chip" id="propUnderlineBtn" onclick="togglePropUnderline()" style="text-decoration:underline;" title="Gạch chân">U</button>
  <select id="propDrawShape" class="mf-sel" style="width:94px;" title="Kiểu nét vẽ">
    <option value="free" selected>Nét tự do</option><option value="arrow">Mũi tên</option><option value="line">Đoạn thẳng</option><option value="rect">Khung vuông</option><option value="oval">Hình tròn</option>
  </select>
  <select id="propStrokeW" class="mf-sel" style="width:54px;" title="Độ dày nét">
    <option value="1.5">1.5px</option><option value="2.5" selected>2.5px</option><option value="4">4px</option><option value="6">6px</option>
  </select>

  <!-- Điều khiển Cục Tẩy Thông Minh (chỉ hiện khi bật Ctrl+R) -->
  <div class="prop-group-eraser" id="eraserPropGroup">
    <span>Cỡ tẩy:</span>
    <select id="propEraserSize" class="prop-sel" title="Phím [ giảm, ] tăng">
      <option value="8">8px</option><option value="16" selected>16px</option><option value="26">26px</option><option value="40">40px</option><option value="58">58px</option>
    </select>
    <span title="Màu giấy tự động lấy mẫu">Giấy: <span class="eraser-swatch" id="eraserColorSwatch"></span></span>
    <button class="mini-chip" style="background:#DB2777;color:#FFF;border-color:#DB2777;" onclick="inpaintEraserStrokesNow()" title="Nội suy vân giấy OpenCV">Nội suy giấy</button>
  </div>
</div>

<!-- ==================== 5. MAIN WORKSPACE ==================== -->
<div class="main-area">
  <!-- MINIMALIST LEFT SIDEBAR (PdfCraft Clean Style) -->
  <aside class="nav-drawer" id="navDrawer">
    <div class="drawer-head">
      <span style="display:inline-flex;align-items:center;gap:7px;">
        <svg class="ic ic-sm" style="color:var(--text-muted);" viewBox="0 0 24 24"><polyline points="15 3 21 3 21 9"/><polyline points="9 21 3 21 3 15"/><line x1="21" y1="3" x2="14" y2="10"/><line x1="3" y1="21" x2="10" y2="14"/></svg>
        <span id="drawerTitle">Tất cả công cụ</span>
      </span>
      <button class="drawer-close" onclick="toggleNavDrawer()" title="Ẩn thanh bên (F5)">×</button>
    </div>

    <!-- Compact Pane Switcher Strip (chỉ hiển thị khi đang mở tệp PDF) -->
    <div class="drawer-rail-strip">
      <button class="rail-btn active" id="rail_suite" onclick="openNavTab('suite')" title="Công cụ">
        <svg class="ic ic-sm" viewBox="0 0 24 24"><rect x="3" y="3" width="7" height="7" rx="1"/><rect x="14" y="3" width="7" height="7" rx="1"/><rect x="3" y="14" width="7" height="7" rx="1"/><rect x="14" y="14" width="7" height="7" rx="1"/></svg>
      </button>
      <button class="rail-btn" id="rail_pages" onclick="openNavTab('pages')" title="Trang thu nhỏ">
        <svg class="ic ic-sm" viewBox="0 0 24 24"><path d="M14 2H6a2 2 0 0 0-2 2v16a2 2 0 0 0 2 2h12a2 2 0 0 0 2-2V8z"/><polyline points="14 2 14 8 20 8"/></svg>
      </button>
      <button class="rail-btn" id="rail_bookmarks" onclick="openNavTab('bookmarks')" title="Dấu trang">
        <svg class="ic ic-sm" viewBox="0 0 24 24"><path d="M19 21l-7-5-7 5V5a2 2 0 0 1 2-2h10a2 2 0 0 1 2 2z"/></svg>
      </button>
      <button class="rail-btn" id="rail_search" onclick="focusSearchPane()" title="Tìm kiếm (Ctrl+F)">
        <svg class="ic ic-sm" viewBox="0 0 24 24"><circle cx="11" cy="11" r="7"/><path d="M21 21l-4.35-4.35"/></svg>
      </button>
      <button class="rail-btn" id="rail_attachments" onclick="openNavTab('attachments')" title="Tệp đính kèm">
        <svg class="ic ic-sm" viewBox="0 0 24 24"><path d="M21.44 11.05l-9.19 9.19a6 6 0 0 1-8.49-8.49l9.19-9.19a4 4 0 0 1 5.66 5.66l-9.2 9.19a2 2 0 0 1-2.83-2.83l8.49-8.48"/></svg>
      </button>
      <button class="rail-btn" id="rail_signatures" onclick="openNavTab('signatures')" title="Chữ ký số">
        <svg class="ic ic-sm" viewBox="0 0 24 24"><path d="M12 22s8-4 8-10V5l-8-3-8 3v7c0 6 8 10 8 10z"/></svg>
      </button>
    </div>

    <!-- PANE 0: BẢNG 4 CHẾ ĐỘ CÔNG CỤ TỐI GIẢN -->
    <div class="drawer-pane active" id="pane_suite">
      <!-- SUB-VIEW A: TẤT CẢ CÔNG CỤ (Khớp 100% ảnh mẫu!) -->
      <div class="suite-scroll" id="suite_all">
        <button class="suite-item" onclick="openSuiteTab('convert')">
          <span class="suite-ico c-blue"><svg class="ic" viewBox="0 0 24 24"><path d="M14 2H6a2 2 0 0 0-2 2v16a2 2 0 0 0 2 2h12a2 2 0 0 0 2-2V8z"/><polyline points="14 2 14 8 20 8"/><path d="M12 18v-6"/><path d="M9 15l3 3 3-3"/></svg></span>
          <span>Xuất một PDF</span>
        </button>
        <button class="suite-item" onclick="openSuiteTab('esign')">
          <span class="suite-ico c-purple"><svg class="ic" viewBox="0 0 24 24"><path d="M17 3a2.83 2.83 0 1 1 4 4L7.5 20.5 2 22l1.5-5.5L17 3z"/></svg></span>
          <span>Điền &amp; Ký</span>
        </button>
        <button class="suite-item" onclick="onRibbonModeClick('edit')">
          <span class="suite-ico c-pink"><svg class="ic" viewBox="0 0 24 24"><path d="M11 4H4a2 2 0 0 0-2 2v14a2 2 0 0 0 2 2h14a2 2 0 0 0 2-2v-7"/><path d="M18.5 2.5a2.12 2.12 0 0 1 3 3L12 15l-4 1 1-4 9.5-9.5z"/></svg></span>
          <span>Chỉnh sửa một PDF</span>
        </button>
        <button class="suite-item" onclick="openConvertToPdfModal()">
          <span class="suite-ico c-pink"><svg class="ic" viewBox="0 0 24 24"><path d="M14 2H6a2 2 0 0 0-2 2v16a2 2 0 0 0 2 2h12a2 2 0 0 0 2-2V8z"/><line x1="12" y1="18" x2="12" y2="12"/><line x1="9" y1="15" x2="15" y2="15"/></svg></span>
          <span>Tạo một PDF</span>
        </button>
        <button class="suite-item" onclick="openCombineFilesModal()">
          <span class="suite-ico c-blue"><svg class="ic" viewBox="0 0 24 24"><rect x="8" y="2" width="12" height="15" rx="2"/><path d="M4 7v12a2 2 0 0 0 2 2h10"/></svg></span>
          <span>Kết hợp tệp</span>
        </button>
        <button class="suite-item" onclick="openOrganizeGrid()">
          <span class="suite-ico c-teal"><svg class="ic" viewBox="0 0 24 24"><rect x="3" y="3" width="7" height="7" rx="1"/><rect x="14" y="3" width="7" height="7" rx="1"/><rect x="3" y="14" width="7" height="7" rx="1"/><rect x="14" y="14" width="7" height="7" rx="1"/></svg></span>
          <span>Sắp xếp trang</span>
        </button>
        <button class="suite-item" onclick="openCommentToolQuick()">
          <span class="suite-ico c-amber"><svg class="ic" viewBox="0 0 24 24"><path d="M21 15a2 2 0 0 1-2 2H7l-4 4V5a2 2 0 0 1 2-2h14a2 2 0 0 1 2 2z"/></svg></span>
          <span>Thêm bình luận</span>
        </button>
        <button class="suite-item" onclick="openOcrModal('page')">
          <span class="suite-ico c-teal"><svg class="ic" viewBox="0 0 24 24"><path d="M3 7V5a2 2 0 0 1 2-2h2M17 3h2a2 2 0 0 1 2 2v2M21 17v2a2 2 0 0 1-2 2h-2M7 21H5a2 2 0 0 1-2-2v-2"/><line x1="7" y1="12" x2="17" y2="12"/></svg></span>
          <span>Quét &amp; OCR</span>
        </button>
        <button class="suite-item" onclick="openProtectModal()">
          <span class="suite-ico c-teal"><svg class="ic" viewBox="0 0 24 24"><path d="M12 22s8-4 8-10V5l-8-3-8 3v7c0 6 8 10 8 10z"/><path d="M9 12l2 2 4-4"/></svg></span>
          <span>Bảo vệ một PDF</span>
        </button>
        <button class="suite-item" onclick="setTool('redact')">
          <span class="suite-ico c-red"><svg class="ic" viewBox="0 0 24 24"><rect x="3" y="6" width="18" height="12" rx="2"/><line x1="7" y1="12" x2="17" y2="12"/></svg></span>
          <span>Xóa nội dung nhạy cảm</span>
        </button>
        <button class="suite-item" onclick="openCompressModal()">
          <span class="suite-ico c-red"><svg class="ic" viewBox="0 0 24 24"><polyline points="4 14 10 14 10 20"/><polyline points="20 10 14 10 14 4"/><line x1="14" y1="10" x2="21" y2="3"/><line x1="3" y1="21" x2="10" y2="14"/></svg></span>
          <span>Nén một PDF</span>
        </button>
        <button class="suite-item" onclick="openSuiteTab('esign')">
          <span class="suite-ico c-purple"><svg class="ic" viewBox="0 0 24 24"><rect x="3" y="4" width="18" height="16" rx="2"/><path d="M7 9h4M7 14h10"/></svg></span>
          <span>Chuẩn bị biểu mẫu</span>
        </button>
        <button class="suite-item" onclick="openStampModal()">
          <span class="suite-ico c-purple"><svg class="ic" viewBox="0 0 24 24"><path d="M5 20h14"/><path d="M6 17h12v-2a3 3 0 0 0-3-3h-1V8a2 2 0 1 0-4 0v4H9a3 3 0 0 0-3 3v2z"/></svg></span>
          <span>Thêm một con dấu</span>
        </button>
        <button class="suite-item" onclick="openVgcaTokenModal()">
          <span class="suite-ico c-green"><svg class="ic" viewBox="0 0 24 24"><circle cx="12" cy="12" r="9"/><path d="M9 12l2 2 4-4"/></svg></span>
          <span>Dùng chứng chỉ</span>
        </button>

        <div id="suiteMoreExtra" style="display:none;flex-direction:column;gap:2px;">
          <div class="suite-divider"></div>
          <button class="suite-item" onclick="autoOrientPages('all')"><span class="suite-ico c-blue"><svg class="ic" viewBox="0 0 24 24"><path d="M21 12a9 9 0 1 1-3-6.7"/><polyline points="21 3 21 9 15 9"/></svg></span><span>Tự xoay thẳng trang</span></button>
          <button class="suite-item" onclick="openStraightenModal()"><span class="suite-ico c-blue"><svg class="ic" viewBox="0 0 24 24"><rect x="4" y="4" width="16" height="16" rx="2"/><path d="M4 12h16"/></svg></span><span>Làm phẳng trang scan</span></button>
          <button class="suite-item" onclick="openEnhancePageModal()"><span class="suite-ico c-amber"><svg class="ic" viewBox="0 0 24 24"><polygon points="12 2 15 9 22 9 16.5 14 18.5 21 12 17 5.5 21 7.5 14 2 9 9 9 12 2"/></svg></span><span>Làm nét ảnh scan</span></button>
          <button class="suite-item" onclick="openStripSignatureModal()"><span class="suite-ico c-red"><svg class="ic" viewBox="0 0 24 24"><rect x="3" y="11" width="18" height="11" rx="2"/><path d="M7 11V7a5 5 0 0 1 9.9-1"/></svg></span><span>Xóa / Gỡ khóa chữ ký số</span></button>
          <button class="suite-item" onclick="openUnlockPdfModal()"><span class="suite-ico c-amber"><svg class="ic" viewBox="0 0 24 24"><circle cx="7.5" cy="15.5" r="4.5"/><path d="M21 2l-9.6 9.6"/><path d="M15.5 7.5l3 3"/></svg></span><span>Mở khóa mật khẩu PDF</span></button>
          <button class="suite-item" onclick="openWatermarkModal()"><span class="suite-ico c-blue"><svg class="ic" viewBox="0 0 24 24"><path d="M12 2.69l5.66 5.66a8 8 0 1 1-11.31 0z"/></svg></span><span>Đóng dấu Logo bản quyền</span></button>
          <button class="suite-item" onclick="openHeaderFooterModal()"><span class="suite-ico"><svg class="ic" viewBox="0 0 24 24"><rect x="3" y="3" width="18" height="18" rx="2"/><line x1="3" y1="8" x2="21" y2="8"/><line x1="3" y1="16" x2="21" y2="16"/></svg></span><span>Đầu / Chân trang &amp; Số trang</span></button>
          <button class="suite-item" onclick="toggleComparePdf()"><span class="suite-ico"><svg class="ic" viewBox="0 0 24 24"><rect x="3" y="4" width="8" height="16" rx="1"/><rect x="13" y="4" width="8" height="16" rx="1"/></svg></span><span>So sánh 2 tệp PDF</span></button>
          <button class="suite-item" onclick="openWindowsDefaultAppModal()"><span class="suite-ico c-green"><svg class="ic" viewBox="0 0 24 24"><path d="M12 17v5"/><path d="M9 10.76a2 2 0 0 1-1.11 1.79l-1.78.9A2 2 0 0 0 5 15.24V17h14v-1.76a2 2 0 0 0-1.11-1.79l-1.78-.9A2 2 0 0 1 15 10.76V6h1a2 2 0 0 0 0-4H8a2 2 0 0 0 0 4h1z"/></svg></span><span>Đặt mở PDF mặc định</span></button>
        </div>

        <button class="suite-more-btn" id="btnToggleMoreTools" onclick="toggleMoreSidebarTools()">Xem thêm</button>
      </div>

      <!-- SUB-VIEW B: CHỈNH SỬA -->
      <div class="suite-scroll" id="suite_edit" style="display:none;">
        <div class="suite-sec-lbl">THÊM &amp; SỬA NỘI DUNG</div>
        <button class="suite-item" onclick="setTool('text')"><span class="suite-ico c-blue"><svg class="ic" viewBox="0 0 24 24"><polyline points="4 7 4 4 20 4 20 7"/><line x1="9" y1="20" x2="15" y2="20"/><line x1="12" y1="4" x2="12" y2="20"/></svg></span><span>Thêm / Sửa văn bản (Ctrl+E)</span></button>
        <button class="suite-item" onclick="setTool('eraser')"><span class="suite-ico c-pink"><svg class="ic" viewBox="0 0 24 24"><path d="M20 20H7L3 16a2 2 0 0 1 0-2.83L13.17 3a2 2 0 0 1 2.83 0L21 8a2 2 0 0 1 0 2.83L12 20"/><path d="M9 7l8 8"/></svg></span><span>Cục tẩy đồng màu giấy (Ctrl+R)</span></button>
        <button class="suite-item" onclick="triggerInsertImageOnPage()"><span class="suite-ico c-teal"><svg class="ic" viewBox="0 0 24 24"><rect x="3" y="3" width="18" height="18" rx="2"/><circle cx="8.5" cy="8.5" r="1.5"/><polyline points="21 15 16 10 5 21"/></svg></span><span>Chèn hình ảnh lên trang</span></button>
        <button class="suite-item" onclick="setTool('draw')"><span class="suite-ico c-amber"><svg class="ic" viewBox="0 0 24 24"><path d="M17 3a2.83 2.83 0 1 1 4 4L7.5 20.5 2 22l1.5-5.5L17 3z"/></svg></span><span>Vẽ hình / Mũi tên (Ctrl+G)</span></button>
        <button class="suite-item" onclick="setTool('whiteout')"><span class="suite-ico"><svg class="ic" viewBox="0 0 24 24"><rect x="3" y="5" width="18" height="14" rx="2"/></svg></span><span>Che khung trắng</span></button>
        <button class="suite-item" onclick="setTool('redact')"><span class="suite-ico c-red"><svg class="ic" viewBox="0 0 24 24"><rect x="3" y="6" width="18" height="12" rx="2"/><line x1="7" y1="12" x2="17" y2="12"/></svg></span><span>Bôi đen bảo mật vĩnh viễn</span></button>
        <button class="suite-item" onclick="setTool('link')"><span class="suite-ico c-blue"><svg class="ic" viewBox="0 0 24 24"><path d="M10 13a5 5 0 0 0 7.54.54l3-3a5 5 0 0 0-7.07-7.07l-1.72 1.71"/><path d="M14 11a5 5 0 0 0-7.54-.54l-3 3a5 5 0 0 0 7.07 7.07l1.71-1.71"/></svg></span><span>Gắn liên kết URL / Trang</span></button>

        <div class="suite-divider"></div>
        <div class="suite-sec-lbl">TRANG &amp; LÀM PHẲNG SCAN</div>
        <div class="modify-icon-row">
          <button class="mod-ico-btn" onclick="openOrganizeGrid()" title="Sắp xếp lưới trang"><span>⊞</span><span>Lưới</span></button>
          <button class="mod-ico-btn" onclick="rotateCurrentPage(90)" title="Xoay phải 90°"><span>↻</span><span>Xoay</span></button>
          <button class="mod-ico-btn" onclick="autoOrientPages('page')" title="Tự xoay thẳng"><span>↕</span><span>Thẳng</span></button>
          <button class="mod-ico-btn" onclick="setTool('crop')" title="Cắt lề trang"><span>✂</span><span>Cắt</span></button>
          <button class="mod-ico-btn" onclick="openInsertPageModal(null, 'after')" title="Chèn trang"><span>＋</span><span>Chèn</span></button>
        </div>
        <button class="suite-item" onclick="openStraightenModal()"><span class="suite-ico c-blue"><svg class="ic" viewBox="0 0 24 24"><rect x="4" y="4" width="16" height="16" rx="2"/><path d="M4 12h16"/></svg></span><span>Tự làm phẳng trang scan</span></button>
        <button class="suite-item" onclick="openEnhancePageModal()"><span class="suite-ico c-amber"><svg class="ic" viewBox="0 0 24 24"><polygon points="12 2 15 9 22 9 16.5 14 18.5 21 12 17 5.5 21 7.5 14 2 9 9 9 12 2"/></svg></span><span>Làm nét &amp; trắng nền scan</span></button>
        <button class="suite-item" onclick="openWatermarkModal()"><span class="suite-ico c-purple"><svg class="ic" viewBox="0 0 24 24"><path d="M12 2.69l5.66 5.66a8 8 0 1 1-11.31 0z"/></svg></span><span>Đóng dấu Logo bản quyền</span></button>
        <button class="suite-item" onclick="openHeaderFooterModal()"><span class="suite-ico"><svg class="ic" viewBox="0 0 24 24"><rect x="3" y="3" width="18" height="18" rx="2"/><line x1="3" y1="8" x2="21" y2="8"/><line x1="3" y1="16" x2="21" y2="16"/></svg></span><span>Đầu trang, Chân trang &amp; Số trang</span></button>
        <button class="suite-item" onclick="openBackgroundModal()"><span class="suite-ico"><svg class="ic" viewBox="0 0 24 24"><circle cx="12" cy="12" r="9"/><circle cx="9" cy="10" r="1"/><circle cx="15" cy="10" r="1"/><circle cx="12" cy="15" r="1"/></svg></span><span>Màu nền trang</span></button>
        <button class="suite-item" onclick="openStripSignatureModal()"><span class="suite-ico c-red"><svg class="ic" viewBox="0 0 24 24"><rect x="3" y="11" width="18" height="11" rx="2"/><path d="M7 11V7a5 5 0 0 1 9.9-1"/></svg></span><span>Sửa PDF có CKS / Xóa Chữ ký số</span></button>
      </div>

      <!-- SUB-VIEW C: CHUYỂN ĐỔI -->
      <div class="suite-scroll" id="suite_convert" style="display:none;">
        <div class="suite-sec-lbl">XUẤT PDF SANG</div>

        <div class="conv-card selected" id="cc_word" onclick="selectConvertGroup('word')">
          <div class="conv-left"><span class="conv-radio"></span><span>Word</span></div>
          <select id="sel_word_fmt" class="conv-subsel" onclick="event.stopPropagation(); selectConvertGroup('word')" onchange="updateConvertBtnLabel()">
            <option value="docx_ai" selected>DOCX (AI Chuẩn)</option>
            <option value="docx_ai_fast">DOCX (AI Nhanh)</option>
            <option value="docx">DOCX (Gốc)</option>
          </select>
        </div>

        <div class="conv-card" id="cc_ppt" onclick="selectConvertGroup('ppt')">
          <div class="conv-left"><span class="conv-radio"></span><span>PowerPoint</span></div>
          <select id="sel_ppt_fmt" class="conv-subsel" onclick="event.stopPropagation(); selectConvertGroup('ppt')" onchange="updateConvertBtnLabel()">
            <option value="pptx_ai" selected>PPTX (AI Slide)</option>
            <option value="pptx_ai_fast">PPTX (AI Nhanh)</option>
            <option value="pptx">PPTX (Ảnh gốc)</option>
          </select>
        </div>

        <div class="conv-card" id="cc_excel" onclick="selectConvertGroup('excel')">
          <div class="conv-left"><span class="conv-radio"></span><span>Excel</span></div>
          <select id="sel_excel_fmt" class="conv-subsel" onclick="event.stopPropagation(); selectConvertGroup('excel')" onchange="updateConvertBtnLabel()">
            <option value="xlsx_ai" selected>XLSX (AI Chuẩn)</option>
            <option value="xlsx_ai_fast">XLSX (AI Nhanh)</option>
            <option value="xlsx">XLSX (Gốc)</option>
          </select>
        </div>

        <div class="conv-card" id="cc_img" onclick="selectConvertGroup('img')">
          <div class="conv-left"><span class="conv-radio"></span><span>Hình ảnh</span></div>
          <select id="sel_img_fmt" class="conv-subsel" onclick="event.stopPropagation(); selectConvertGroup('img')" onchange="updateConvertBtnLabel()">
            <option value="jpg_ai" selected>JPEG (AI Nét)</option>
            <option value="png_ai">PNG (AI Nét)</option>
            <option value="tiff_ai">TIFF (AI Nét)</option>
            <option value="jpg">JPEG (Gốc)</option>
            <option value="png">PNG (Gốc)</option>
            <option value="bmp">BMP</option>
            <option value="tiff">TIFF (Gốc)</option>
          </select>
        </div>

        <div class="conv-card" id="cc_other" onclick="selectConvertGroup('other')">
          <div class="conv-left"><span class="conv-radio"></span><span>Định dạng khác</span></div>
          <select id="sel_other_fmt" class="conv-subsel" onclick="event.stopPropagation(); selectConvertGroup('other')" onchange="updateConvertBtnLabel()">
            <option value="rtf_ai" selected>RTF (AI OCR)</option>
            <option value="txt_ai">TXT (AI OCR)</option>
            <option value="html_ai">HTML (AI Bảng)</option>
            <option value="rtf">RTF (Gốc)</option>
            <option value="txt">TXT (Gốc)</option>
            <option value="html">HTML (Gốc)</option>
          </select>
        </div>

        <div style="margin-top:6px;">
          <div class="form-label" style="margin-bottom:4px;">Ngôn ngữ nhận dạng:</div>
          <div style="display:flex;gap:5px;align-items:center;">
            <select id="convOcrLang" class="form-control" style="flex:1;padding:5px 7px;font-size:12px;" onchange="onQuickOcrLangChange(this.value)">
              <option value="vie+eng" selected>Tiếng Việt + Tiếng Anh</option>
              <option value="vie">Chỉ Tiếng Việt</option>
              <option value="eng">Chỉ Tiếng Anh</option>
            </select>
            <button class="t-btn" style="width:28px;height:28px;" onclick="openOcrLangModal()" title="Cài đặt động cơ OCR">⚙</button>
          </div>
        </div>

        <button class="btn btn-primary" id="btnConvertNow" style="width:100%;justify-content:center;padding:9px;margin-top:10px;border-radius:9px;" onclick="runQuickConvertPanel()">
          Chuyển đổi sang DOCX
        </button>
        <div id="convPanelRes" style="margin-top:8px;"></div>

        <div class="suite-divider"></div>
        <button class="suite-item" onclick="openConvertToPdfModal()"><span class="suite-ico c-blue"><svg class="ic" viewBox="0 0 24 24"><path d="M21 15v4a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2v-4"/><polyline points="7 10 12 15 17 10"/><line x1="12" y1="15" x2="12" y2="3"/></svg></span><span>Tạo PDF từ tệp khác</span></button>
        <button class="suite-item" onclick="openCompressModal()"><span class="suite-ico c-red"><svg class="ic" viewBox="0 0 24 24"><polyline points="4 14 10 14 10 20"/><polyline points="20 10 14 10 14 4"/><line x1="14" y1="10" x2="21" y2="3"/><line x1="3" y1="21" x2="10" y2="14"/></svg></span><span>Nén dung lượng PDF</span></button>
        <button class="suite-item" onclick="openOcrModal('all')"><span class="suite-ico c-teal"><svg class="ic" viewBox="0 0 24 24"><circle cx="11" cy="11" r="7"/><path d="M21 21l-4.35-4.35"/></svg></span><span>Quét &amp; OCR PDF</span></button>
      </div>

      <!-- SUB-VIEW D: KÝ ĐIỆN TỬ & BIỂU MẪU -->
      <div class="suite-scroll" id="suite_esign" style="display:none;">
        <div class="suite-sec-lbl">ĐIỀN &amp; KÝ NHANH</div>
        <div class="fs-grid">
          <button class="fs-chip" onclick="setTool('text')"><span class="big">Ab</span><span>Điền chữ</span></button>
          <button class="fs-chip" onclick="setQuickMark('✓', '#15803D')"><span class="big" style="color:#059669;">✓</span><span>Dấu tích</span></button>
          <button class="fs-chip" onclick="setQuickMark('✕', '#DC2626')"><span class="big" style="color:#DC2626;">✕</span><span>Dấu chéo</span></button>
          <button class="fs-chip" onclick="setQuickMark('○', '#2563EB')"><span class="big" style="color:#2563EB;">○</span><span>Khoanh</span></button>
          <button class="fs-chip" onclick="setQuickMark('●', '#111827')"><span class="big">●</span><span>Chấm</span></button>
          <button class="fs-chip" onclick="setQuickDate()"><span class="big">📅</span><span>Hôm nay</span></button>
        </div>

        <button class="suite-item highlight-item" style="margin-top:6px;" onclick="openVgcaTokenModal()"><span class="suite-ico c-green"><svg class="ic" viewBox="0 0 24 24"><circle cx="12" cy="12" r="9"/><path d="M9 12l2 2 4-4"/></svg></span><span>Ký số USB Token / VGCA</span></button>
        <button class="suite-item" onclick="openSignatureModal()"><span class="suite-ico c-purple"><svg class="ic" viewBox="0 0 24 24"><path d="M17 3a2.83 2.83 0 1 1 4 4L7.5 20.5 2 22l1.5-5.5L17 3z"/></svg></span><span>Ký tên tay / Ảnh con dấu</span></button>
        <button class="suite-item" onclick="openStampModal()"><span class="suite-ico c-red"><svg class="ic" viewBox="0 0 24 24"><path d="M5 20h14"/><path d="M6 17h12v-2a3 3 0 0 0-3-3h-1V8a2 2 0 1 0-4 0v4H9a3 3 0 0 0-3 3v2z"/></svg></span><span>Đóng dấu hành chính</span></button>

        <div class="suite-divider"></div>
        <div class="suite-sec-lbl">BIỂU MẪU TƯƠNG TÁC</div>
        <button class="suite-item" onclick="setTool('form_text')"><span class="suite-ico c-blue"><svg class="ic" viewBox="0 0 24 24"><rect x="3" y="5" width="18" height="14" rx="2"/><line x1="7" y1="12" x2="13" y2="12"/></svg></span><span>Ô nhập văn bản</span></button>
        <button class="suite-item" onclick="setTool('form_checkbox')"><span class="suite-ico c-green"><svg class="ic" viewBox="0 0 24 24"><rect x="3" y="3" width="18" height="18" rx="3"/><path d="M8 12l3 3 5-6"/></svg></span><span>Ô kiểm chọn (Checkbox)</span></button>

        <div class="suite-divider"></div>
        <div class="suite-sec-lbl">BẢO MẬT &amp; KHÓA CỨNG</div>
        <button class="suite-item" onclick="openStripSignatureModal()"><span class="suite-ico c-red"><svg class="ic" viewBox="0 0 24 24"><rect x="3" y="11" width="18" height="11" rx="2"/><path d="M7 11V7a5 5 0 0 1 9.9-1"/></svg></span><span>Sửa PDF có CKS / Xóa CKS</span></button>
        <button class="suite-item" onclick="runFlattenPdf()"><span class="suite-ico c-amber"><svg class="ic" viewBox="0 0 24 24"><rect x="3" y="3" width="18" height="18" rx="2"/><path d="M3 9h18M3 15h18M12 3v6M8 9v6M16 9v6M12 15v6"/></svg></span><span>Làm phẳng chỉ đọc</span></button>
        <button class="suite-item" onclick="openProtectModal()"><span class="suite-ico c-teal"><svg class="ic" viewBox="0 0 24 24"><rect x="3" y="11" width="18" height="11" rx="2"/><path d="M7 11V7a5 5 0 0 1 10 0v4"/></svg></span><span>Mật khẩu AES-256</span></button>
      </div>
    </div>

    <!-- PANE 1: TRANG -->
    <div class="drawer-pane" id="pane_pages">
      <div class="pane-mini-bar">
        <button onclick="openInsertPageModal(null, 'after')" title="Chèn trang">+ Chèn</button>
        <button onclick="moveCurPage(-1)" title="Đẩy lên">▲</button>
        <button onclick="moveCurPage(1)" title="Đẩy xuống">▼</button>
        <button onclick="toggleDeleteCurrentPage()" title="Xóa / Khôi phục">🗑</button>
        <button onclick="rotateCurrentPage(270)" title="Xoay trái 90°">↺</button>
        <button onclick="rotateCurrentPage(90)" title="Xoay phải 90°">↻</button>
      </div>
      <div class="pane-tip">Kéo thả đổi thứ tự trang</div>
      <div class="thumbs-scroll" id="thumbsBox" ondragover="event.preventDefault()" ondrop="onThumbsContainerDrop(event)"></div>
    </div>

    <!-- PANE 2: DẤU TRANG -->
    <div class="drawer-pane" id="pane_bookmarks">
      <div class="pane-mini-bar"><button style="flex:1;" onclick="promptAddBookmark()">+ Thêm dấu trang (Ctrl+B)</button></div>
      <div class="pane-scroll" id="bookmarksBox"></div>
    </div>

    <!-- PANE 3: TÌM KIẾM -->
    <div class="drawer-pane" id="pane_search">
      <div style="padding:8px; border-bottom:1px solid var(--border-soft); display:flex; flex-direction:column; gap:6px;">
        <div style="display:flex; gap:5px;">
          <input id="searchDocInput" class="form-control" style="flex:1;padding:6px 8px;font-size:12.4px;" placeholder="Tìm chữ, số (cả file scan)..." onkeydown="if(event.key==='Enter') runDocSearch()">
          <button class="btn btn-primary" style="padding:5px 10px;" onclick="runDocSearch()">Tìm</button>
        </div>
        <label style="font-size:11.2px;color:var(--text-sub);display:flex;align-items:center;gap:5px;cursor:pointer;">
          <input type="checkbox" id="searchOcrScan" checked> Tự động OCR trang Scan
        </label>
        <label style="font-size:11.2px;color:var(--text-muted);display:flex;align-items:center;gap:5px;cursor:pointer;">
          <input type="checkbox" id="searchUseAi"> Dùng Gemini AI cho trang mờ
        </label>
      </div>
      <div id="searchSummary" style="font-size:11.5px;color:var(--text-muted);padding:6px 10px;"></div>
      <div class="pane-scroll" id="searchResultsBox"></div>
    </div>

    <!-- PANE 4: TỆP ĐÍNH KÈM -->
    <div class="drawer-pane" id="pane_attachments">
      <div class="pane-mini-bar"><button style="flex:1;" onclick="triggerAddAttachment()">+ Nhúng tệp đính kèm</button></div>
      <div class="pane-scroll" id="attachmentsBox"></div>
    </div>

    <!-- PANE 5: CHỮ KÝ SỐ -->
    <div class="drawer-pane" id="pane_signatures">
      <div class="pane-mini-bar">
        <button style="flex:1;color:#059669;" onclick="openVgcaTokenModal()">Ký Token/VGCA</button>
        <button style="flex:1;color:#DC2626;" onclick="openStripSignatureModal()">Xóa CKS</button>
      </div>
      <div class="pane-scroll" id="signaturesBox"></div>
    </div>
  </aside>

  <!-- CENTER STAGE -->
  <main class="stage-wrap" id="stageWrap">
    <!-- MINIMALIST HOME / WELCOME DASHBOARD (Khớp trực tiếp thiết kế ảnh mẫu!) -->
    <div class="home-dashboard" id="welcomeScreen">
      <div class="home-hero">
        <h1>Chào mừng đến với RinPDF</h1>
        <p>Bộ công cụ PDF mã nguồn mở — chạy cục bộ, riêng tư, tối giản và hoàn toàn miễn phí.</p>
      </div>

      <!-- Dismissible Info Banner -->
      <div class="home-banner" id="welcomeInfoBanner">
        <button class="home-banner-close" onclick="document.getElementById('welcomeInfoBanner').style.display='none'" title="Đóng thông báo">×</button>
        <div class="home-banner-head">
          <svg width="32" height="32" viewBox="0 0 64 64" fill="none" style="flex-shrink:0;">
            <rect x="3" y="3" width="58" height="58" rx="14" fill="#1E293B" stroke="#475569" stroke-width="1.5"/>
            <rect x="5" y="5" width="54" height="54" rx="12" stroke="#2563EB" stroke-opacity="0.65" stroke-width="1"/>
            <path d="M13 8.5H40.5L51 19V44H13V8.5Z" fill="#F8FAFC"/>
            <rect x="13" y="8.5" width="3" height="35.5" fill="#2563EB"/>
            <path d="M40.5 8.5L51 19H40.5V8.5Z" fill="#2563EB"/>
            <text x="18.2" y="33.5" font-family="Inter,Segoe UI,Arial,sans-serif" font-weight="900" font-size="20" fill="#0F172A">R</text>
            <rect x="36" y="22.5" width="8.5" height="2" rx="1" fill="#2563EB"/>
            <rect x="36" y="26.8" width="11.5" height="2" rx="1" fill="#64748B"/>
            <rect x="36" y="31.1" width="9.5" height="2" rx="1" fill="#94A3B8"/>
            <rect x="7.5" y="39" width="49" height="16.5" rx="5.2" fill="#DC2626" stroke="#F8FAFC" stroke-width="1.4"/>
            <text x="32" y="50.8" text-anchor="middle" font-family="Inter,Segoe UI,Arial,sans-serif" font-weight="800" font-size="10.2" fill="#FFFFFF">RinPDF</text>
          </svg>
          <div>
            <div class="home-banner-title">RinPDF <span id="welcomeVerLbl">v5.2.0 Pro</span> — Tác giả Tiến Phạm</div>
            <div class="home-banner-sub">Ban Quản lý dự án ĐTXD công trình Nông nghiệp TP. Đồng Nai · Nhập Gemini API Key riêng khi dùng AI.</div>
          </div>
        </div>
        <div class="home-banner-actions">
          <a class="pill-btn blue" href="https://www.facebook.com/rinnpham.81/" target="_blank">
            <svg class="ic ic-sm" viewBox="0 0 24 24"><path d="M18 2h-3a5 5 0 0 0-5 5v3H7v4h3v8h4v-8h3l1-4h-4V7a1 1 0 0 1 1-1h3z"/></svg>
            <span>Facebook Tiến Phạm</span>
          </a>
          <a class="pill-btn" href="https://github.com/RinPT95/RinReadPDF-Pro" target="_blank">
            <svg class="ic ic-sm" viewBox="0 0 24 24"><polyline points="16 18 22 12 16 6"/><polyline points="8 6 2 12 8 18"/></svg>
            <span>RinPDF trên GitHub</span>
          </a>
          <button class="pill-btn" onclick="openUpdateModal(true)">
            <svg class="ic ic-sm" viewBox="0 0 24 24"><polyline points="23 4 23 10 17 10"/><path d="M20.49 15a9 9 0 1 1-2.12-9.36L23 10"/></svg>
            <span>Kiểm tra cập nhật</span>
          </button>
          <button class="pill-btn" onclick="openSettingsModal()">
            <svg class="ic ic-sm" viewBox="0 0 24 24"><circle cx="7.5" cy="15.5" r="4.5"/><path d="M21 2l-9.6 9.6"/></svg>
            <span>Nhập Gemini API Key</span>
          </button>
          <button class="pill-btn" onclick="openWindowsDefaultAppModal()">
            <svg class="ic ic-sm" viewBox="0 0 24 24"><path d="M12 17v5"/><path d="M5 17h14v-1.76a2 2 0 0 0-1.11-1.79l-1.78-.9A2 2 0 0 1 15 10.76V6h1a2 2 0 0 0 0-4H8a2 2 0 0 0 0 4h1v4.76a2 2 0 0 1-1.11 1.79l-1.78.9A2 2 0 0 0 5 15.24V17z"/></svg>
            <span>Đặt mở PDF mặc định</span>
          </button>
        </div>
      </div>

      <!-- Recommended Tools Box -->
      <div class="home-section-box">
        <div class="home-sec-head">
          <span class="home-sec-title">Công cụ được đề xuất</span>
        </div>
        <div class="rec-grid">
          <button class="rec-card" onclick="openOrganizeGrid()">
            <div>
              <div class="rec-card-top">
                <span class="rec-ico-badge" style="background:rgba(13,148,136,0.12);color:#0D9488;"><svg class="ic" viewBox="0 0 24 24"><rect x="3" y="3" width="7" height="7" rx="1"/><rect x="14" y="3" width="7" height="7" rx="1"/><rect x="3" y="14" width="7" height="7" rx="1"/><rect x="14" y="14" width="7" height="7" rx="1"/></svg></span>
                <span class="rec-card-title">Sắp xếp trang</span>
              </div>
              <div class="rec-card-desc" style="margin-top:7px;">Lưới trang · Xoay · Xóa · Chèn</div>
            </div>
            <span class="rec-card-link">Dùng ngay</span>
          </button>

          <button class="rec-card" onclick="openCommentToolQuick()">
            <div>
              <div class="rec-card-top">
                <span class="rec-ico-badge" style="background:rgba(217,119,6,0.12);color:#D97706;"><svg class="ic" viewBox="0 0 24 24"><path d="M21 15a2 2 0 0 1-2 2H7l-4 4V5a2 2 0 0 1 2-2h14a2 2 0 0 1 2 2z"/></svg></span>
                <span class="rec-card-title">Thêm bình luận</span>
              </div>
              <div class="rec-card-desc" style="margin-top:7px;">Ghi chú dán · Tô sáng · Gạch chân</div>
            </div>
            <span class="rec-card-link">Dùng ngay</span>
          </button>

          <button class="rec-card" onclick="openSuiteTab('esign')">
            <div>
              <div class="rec-card-top">
                <span class="rec-ico-badge" style="background:rgba(124,58,237,0.12);color:#7C3AED;"><svg class="ic" viewBox="0 0 24 24"><rect x="3" y="4" width="18" height="16" rx="2"/><path d="M7 9h4M7 14h10"/></svg></span>
                <span class="rec-card-title">Chuẩn bị biểu mẫu</span>
              </div>
              <div class="rec-card-desc" style="margin-top:7px;">Điền &amp; Ký · Ký số Token · Ô nhập</div>
            </div>
            <span class="rec-card-link">Dùng ngay</span>
          </button>

          <button class="rec-card" onclick="onRibbonModeClick('edit')">
            <div>
              <div class="rec-card-top">
                <span class="rec-ico-badge" style="background:rgba(219,39,119,0.12);color:#DB2777;"><svg class="ic" viewBox="0 0 24 24"><path d="M11 4H4a2 2 0 0 0-2 2v14a2 2 0 0 0 2 2h14a2 2 0 0 0 2-2v-7"/><path d="M18.5 2.5a2.12 2.12 0 0 1 3 3L12 15l-4 1 1-4 9.5-9.5z"/></svg></span>
                <span class="rec-card-title">Chỉnh sửa một PDF</span>
              </div>
              <div class="rec-card-desc" style="margin-top:7px;">Chữ · Cục tẩy · Làm phẳng scan</div>
            </div>
            <span class="rec-card-link">Dùng ngay</span>
          </button>

          <button class="rec-card" onclick="openProtectModal()">
            <div>
              <div class="rec-card-top">
                <span class="rec-ico-badge" style="background:rgba(5,150,105,0.12);color:#059669;"><svg class="ic" viewBox="0 0 24 24"><path d="M12 22s8-4 8-10V5l-8-3-8 3v7c0 6 8 10 8 10z"/><path d="M9 12l2 2 4-4"/></svg></span>
                <span class="rec-card-title">Bảo vệ một PDF</span>
              </div>
              <div class="rec-card-desc" style="margin-top:7px;">Mật khẩu AES-256 · Bôi đen ẩn</div>
            </div>
            <span class="rec-card-link">Dùng ngay</span>
          </button>
        </div>

        <div class="open-file-tile" id="welcomeDropzone" onclick="triggerOpenPdf()" title="Bấm chọn hoặc kéo thả tệp PDF vào đây">
          <svg class="ic ic-lg" viewBox="0 0 24 24"><path d="M22 19a2 2 0 0 1-2 2H4a2 2 0 0 1-2-2V5a2 2 0 0 1 2-2h5l2 3h9a2 2 0 0 1 2 2z"/></svg>
          <span>Mở tệp</span>
        </div>
      </div>

      <!-- Pinned Tools Section -->
      <div class="home-plain-sec">
        <div class="home-sec-head" style="margin-bottom:8px;">
          <span class="home-sec-title">Công cụ đã ghim</span>
          <button class="home-sec-action" onclick="openPinToolsModal()">
            <svg class="ic ic-sm" viewBox="0 0 24 24"><path d="M12 17v5"/><path d="M5 17h14v-1.76a2 2 0 0 0-1.11-1.79l-1.78-.9A2 2 0 0 1 15 10.76V6h1a2 2 0 0 0 0-4H8a2 2 0 0 0 0 4h1v4.76a2 2 0 0 1-1.11 1.79l-1.78.9A2 2 0 0 0 5 15.24V17z"/></svg>
            <span>Ghim công cụ...</span>
          </button>
        </div>
        <div id="pinnedToolsArea"></div>
      </div>

      <!-- Recent Files & Folder Section -->
      <div class="home-plain-sec">
        <div class="home-sec-head" style="margin-bottom:8px;">
          <span class="home-sec-title">Tệp gần đây &amp; Thư mục</span>
          <button class="home-sec-action" onclick="openOutputFolderQuick()">
            <svg class="ic ic-sm" viewBox="0 0 24 24"><path d="M22 19a2 2 0 0 1-2 2H4a2 2 0 0 1-2-2V5a2 2 0 0 1 2-2h5l2 3h9a2 2 0 0 1 2 2z"/></svg>
            <span>Mở thư mục lưu...</span>
          </button>
        </div>
        <div id="welcomeRecents"></div>
      </div>
    </div>

    <!-- ORGANIZE PAGES FULLSCREEN GRID -->
    <div class="organize-overlay" id="organizeOverlay">
      <div class="org-toolbar">
        <span style="font-size:14.5px;font-weight:600;">Sắp xếp &amp; Quản lý trang</span>
        <button class="btn btn-secondary" style="padding:5px 11px;" onclick="orgSelectAll(true)">Chọn tất cả</button>
        <button class="btn btn-secondary" style="padding:5px 11px;" onclick="orgSelectAll(false)">Bỏ chọn</button>
        <div class="tb-sep"></div>
        <button class="btn btn-secondary" style="padding:5px 11px;" onclick="orgRotateSelected(270)">↺ Xoay trái</button>
        <button class="btn btn-secondary" style="padding:5px 11px;" onclick="orgRotateSelected(90)">↻ Xoay phải</button>
        <button class="btn btn-secondary" style="padding:5px 11px;" onclick="autoOrientPages('all')">Tự xoay thẳng</button>
        <button class="btn btn-secondary" style="padding:5px 11px;" onclick="openInsertPageModal(null, 'end')">+ Chèn trang</button>
        <button class="btn btn-success" style="padding:5px 11px;" onclick="orgExtractSelected()">Trích xuất trang</button>
        <button class="btn btn-secondary" style="padding:5px 11px;color:#DC2626;" onclick="orgDeleteSelected()">Xóa trang chọn</button>
        <button class="btn btn-primary" style="margin-left:auto;padding:5px 13px;" onclick="closeOrganizeGrid()">Xong</button>
      </div>
      <div class="org-grid" id="organizeGrid"></div>
    </div>

    <!-- BANNER THÔNG BÁO TỆP CÓ CHỮ KÝ SỐ -->
    <div class="stage-banner sig" id="signedBanner">
      <div style="display:flex;align-items:center;gap:8px;">
        <span id="signedBannerTxt">Tài liệu này đang có Chữ ký số bảo vệ.</span>
      </div>
      <div style="display:flex;gap:6px;flex-wrap:wrap;">
        <button class="btn btn-primary" style="padding:5px 11px;font-size:12px;" onclick="openStripSignatureModal()">Mở khóa &amp; Chỉnh sửa / Xóa CKS</button>
        <button class="btn btn-secondary" style="padding:5px 9px;font-size:12px;" onclick="document.getElementById('signedBanner').classList.remove('open')">Ẩn</button>
      </div>
    </div>

    <!-- BANNER CHỌN 4 GÓC LÀM PHẲNG THỦ CÔNG -->
    <div class="stage-banner dewarp" id="dewarp4ptBar">
      <div id="dewarp4ptTxt">Chế độ kéo phẳng 4 góc: Nhấn chọn lần lượt 4 góc của tờ giấy trên trang (0/4).</div>
      <div style="display:flex;gap:6px;">
        <button class="btn btn-success" id="btnApplyDewarp4pt" style="padding:5px 11px;font-size:12px;" onclick="applyManualDewarp4pt()" disabled>Kéo phẳng ngay</button>
        <button class="btn btn-secondary" style="padding:5px 10px;font-size:12px;" onclick="cancelDewarp4pt()">Hủy</button>
      </div>
    </div>

    <!-- BANNER CHỌN VỊ TRÍ KHUNG KÝ ĐIỆN TỬ (KÝ SỐ USB TOKEN & KÝ TAY) -->
    <div class="stage-banner tokensign" id="tokenSignBar">
      <div id="tokenSignBarTxt" style="line-height:1.45;">Kéo di chuyển hoặc kéo 8 điểm góc để căn chỉnh khung chữ ký, rồi bấm <b>✓ Áp dụng vị trí</b>.</div>
      <div style="display:flex;gap:6px;flex-wrap:wrap;align-items:center;">
        <button class="btn btn-secondary" style="padding:5px 9px;font-size:12px;" onclick="stepPage(-1)" title="Trang trước">◀ Trước</button>
        <button class="btn btn-secondary" style="padding:5px 9px;font-size:12px;" onclick="stepPage(1)" title="Trang sau">Sau ▶</button>
        <button class="btn btn-secondary" style="padding:5px 9px;font-size:12px;" onclick="jumpLastPageForSign()" title="Nhảy nhanh tới trang cuối">⏭ Trang cuối</button>
        <button class="btn btn-success" style="padding:6px 13px;font-size:12.2px;" onclick="confirmTokenSignPosition()">✓ Áp dụng vị trí</button>
        <button class="btn btn-secondary" style="padding:6px 10px;font-size:12.2px;" onclick="cancelTokenSignPlacement(true)">Hủy</button>
      </div>
    </div>

    <!-- SINGLE-PAGE EDITOR STAGE -->
    <div class="stage-row" id="singleStageRow" style="display:none;">
      <div class="page-wrap" id="pageCanvasWrap">
        <img id="editorPageImg" alt="Trang PDF">
        <canvas id="overlayCanvas"></canvas>

        <!-- KHUNG SOẠN THẢO CHỮ NỔI TRỰC TIẾP TRÊN TRANG -->
        <div class="inline-text-editor" id="inlineTextBox" onmousedown="event.stopPropagation()">
          <div class="ite-toolbar">
            <select id="iteFont" class="ite-sel" style="max-width:130px;" onchange="syncInlineTextStyle()" title="Chọn Font chữ">
    <optgroup label="Phông chữ hành chính &amp; phổ thông (21)">
      <option value="Times New Roman">Times New Roman</option>
      <option value="Arial">Arial</option>
      <option value="Calibri">Calibri</option>
      <option value="Cambria">Cambria</option>
      <option value="Segoe UI">Segoe UI</option>
      <option value="Tahoma">Tahoma</option>
      <option value="Verdana">Verdana</option>
      <option value="Georgia">Georgia</option>
      <option value="Garamond">Garamond</option>
      <option value="Palatino Linotype">Palatino Linotype</option>
      <option value="Trebuchet MS">Trebuchet MS</option>
      <option value="Book Antiqua">Book Antiqua</option>
      <option value="Century Gothic">Century Gothic</option>
      <option value="Constantia">Constantia</option>
      <option value="Corbel">Corbel</option>
      <option value="Candara">Candara</option>
      <option value="Franklin Gothic Medium">Franklin Gothic Medium</option>
      <option value="Arial Narrow">Arial Narrow</option>
      <option value="Microsoft Sans Serif">Microsoft Sans Serif</option>
      <option value="Comic Sans MS">Comic Sans MS</option>
      <option value="Impact">Impact</option>
    </optgroup>
    <optgroup label="Phông chữ hiện đại Việt hóa (10)">
      <option value="Roboto">Roboto</option>
      <option value="Inter">Inter</option>
      <option value="Open Sans">Open Sans</option>
      <option value="Be Vietnam Pro">Be Vietnam Pro</option>
      <option value="Montserrat">Montserrat</option>
      <option value="Merriweather">Merriweather</option>
      <option value="Lora">Lora</option>
      <option value="Nunito">Nunito</option>
      <option value="Oswald">Oswald</option>
      <option value="Lexend">Lexend</option>
    </optgroup>
    <optgroup label="Phông chữ đều nét / Bảng số (3)">
      <option value="Courier New">Courier New</option>
      <option value="Consolas">Consolas</option>
      <option value="JetBrains Mono">JetBrains Mono</option>
    </optgroup>
    <optgroup label="Thư pháp &amp; Nghệ thuật Việt hóa (9)">
      <option value="Dancing Script">Dancing Script</option>
      <option value="Charm">Charm</option>
      <option value="Charmonman">Charmonman</option>
      <option value="Pacifico">Pacifico</option>
      <option value="Pattaya">Pattaya</option>
      <option value="Sriracha">Sriracha</option>
      <option value="Patrick Hand">Patrick Hand</option>
      <option value="Playfair Display">Playfair Display</option>
      <option value="Great Vibes">Great Vibes</option>
    </optgroup>
            </select>
            <select id="iteSize" class="ite-sel" onchange="syncInlineTextStyle()" title="Cỡ chữ">
              <option value="10">10</option><option value="12">12</option><option value="14">14</option><option value="16">16</option><option value="18">18</option><option value="22">22</option><option value="28">28</option><option value="36">36</option>
            </select>
            <button type="button" class="ite-btn" id="iteBold" onclick="toggleIteFlag('bold')">B</button>
            <button type="button" class="ite-btn" id="iteItalic" onclick="toggleIteFlag('italic')" style="font-style:italic;">I</button>
            <button type="button" class="ite-btn" id="iteUnderline" onclick="toggleIteFlag('underline')" style="text-decoration:underline;">U</button>
            <input type="color" id="iteColor" value="#DC2626" style="width:24px;height:24px;border:none;background:none;cursor:pointer;" oninput="syncInlineTextStyle()">
            <button type="button" class="ite-btn ok" onclick="commitInlineText()">✓</button>
            <button type="button" class="ite-btn cancel" onclick="cancelInlineText()">✕</button>
          </div>
          <textarea id="iteInput" class="ite-area" rows="2" placeholder="Nhập nội dung... (Ctrl+Enter lưu, Esc hủy)" onkeydown="if(event.ctrlKey&&event.key==='Enter'){event.preventDefault();commitInlineText();}else if(event.key==='Escape'){event.preventDefault();cancelInlineText();}"></textarea>
        </div>
      </div>

      <div class="compare-box" id="compareBox">
        <div class="compare-bar">
          <span id="compareTitle">Chưa chọn tệp đối chiếu</span>
          <button style="border:none;background:#DC2626;color:#FFF;padding:2px 9px;border-radius:5px;cursor:pointer;font-size:11.5px;font-weight:500;" onclick="closeCompare()">Đóng</button>
        </div>
        <div class="page-wrap"><img id="comparePageImg" alt="Trang đối chiếu"></div>
      </div>
    </div>

    <!-- CONTINUOUS / TWO-PAGE VIEW -->
    <div class="multi-view-wrap" id="multiViewWrap"></div>
  </main>

  <!-- RIGHT COMMENTS PANEL (F7) -->
  <aside class="comments-panel" id="commentsPanel">
    <div class="drawer-head">
      <span>Nhận xét &amp; Chú thích</span>
      <button class="drawer-close" onclick="toggleCommentsPanel()">×</button>
    </div>
    <div class="pane-mini-bar">
      <button style="flex:1;" onclick="setTool('note')">+ Ghi chú dán</button>
      <button style="flex:1;" onclick="setTool('highlight')">Tô sáng</button>
    </div>
    <div class="pane-scroll" id="commentsListBox"></div>
  </aside>
</div>

<!-- ==================== 6. SLIM BOTTOM STATUS BAR ==================== -->
<footer class="statusbar">
  <div class="sb-left">
    <button class="sb-btn active" id="vm_single" onclick="setViewMode('single')" title="Một trang">Một trang</button>
    <button class="sb-btn" id="vm_continuous" onclick="setViewMode('continuous')" title="Cuộn liên tục">Cuộn</button>
    <button class="sb-btn" id="vm_two" onclick="setViewMode('two')" title="Hai trang song song">Hai trang</button>
    <button class="sb-btn" onclick="toggleFullscreen()" title="Toàn màn hình (F11)">⛶</button>
    <span style="opacity:0.35;">|</span>
    <span id="sbDocInfo">Sẵn sàng</span>
  </div>
  <div class="sb-right">
    <button class="sb-btn" onclick="openOcrLangModal()" title="Động cơ OCR / AI"><span id="sbOcrLabel">🔑 AI: Chưa nhập Key</span></button>
    <span style="opacity:0.35;">|</span>
    <button class="sb-btn" onclick="setZoomValue(1.0)" title="100% (Ctrl+1)">1:1</button>
    <button class="sb-btn" onclick="fitZoom('width')" title="Vừa chiều rộng (Ctrl+2)">↔</button>
    <button class="sb-btn" onclick="fitZoom('page')" title="Vừa toàn trang (Ctrl+0)">⛶</button>
    <select id="zoomSelect" class="zoom-sel" onchange="setZoomValue(parseFloat(this.value))">
      <option value="0.5">50%</option><option value="0.75">75%</option><option value="1" selected>100%</option><option value="1.25">125%</option><option value="1.5">150%</option><option value="2">200%</option>
    </select>
    <button class="sb-btn" onclick="changeZoom(-0.15)" title="Thu nhỏ">−</button>
    <button class="sb-btn" onclick="changeZoom(0.15)" title="Phóng to">+</button>
  </div>
</footer>

<!-- COMMAND PALETTE MODAL (Ctrl+K) -->
<div class="cmd-backdrop" id="cmdPaletteBackdrop" onclick="if(event.target===this) closeCommandPalette()">
  <div class="cmd-box">
    <div class="cmd-input-row">
      <svg class="ic" style="color:var(--text-muted);" viewBox="0 0 24 24"><circle cx="11" cy="11" r="7"/><path d="M21 21l-4.35-4.35"/></svg>
      <input id="cmdPaletteInput" class="cmd-input" placeholder="Tìm công cụ, lệnh (VD: xuất word, ký số, nén, in, API key)..." oninput="renderCommandPaletteList()" onkeydown="onCommandPaletteKey(event)">
      <span class="cmd-kbd">Esc</span>
    </div>
    <div class="cmd-list" id="cmdPaletteList"></div>
  </div>
</div>

<!-- UNIVERSAL MODAL -->
<div class="modal-backdrop" id="appModal">
  <div class="modal-box">
    <div class="modal-header">
      <h3 id="modalTitle">RinPDF Pro</h3>
      <button class="modal-close" onclick="closeModal()">×</button>
    </div>
    <div class="modal-body" id="modalBody"></div>
    <div class="modal-footer" id="modalFooter"></div>
  </div>
</div>

<!-- SIGNATURE PAD MODAL -->
<div class="modal-backdrop" id="sigModal">
  <div class="modal-box" style="max-width:540px;">
    <div class="modal-header">
      <h3>✒️ Ký tên tay trực tiếp hoặc Chèn ảnh Chữ ký / Con dấu</h3>
      <button class="modal-close" onclick="closeSigModal()">×</button>
    </div>
    <div class="modal-body">
      <div class="form-group">
        <label class="form-label">Vẽ chữ ký bằng chuột hoặc bút cảm ứng bên dưới:</label>
        <canvas id="sigCanvas" width="480" height="180" style="touch-action:none;"></canvas>
      </div>
      <div style="display:flex;justify-content:space-between;align-items:center;gap:10px;flex-wrap:wrap;margin-bottom:10px;">
        <div style="display:flex;align-items:center;gap:8px;">
          <span class="form-label">Màu mực:</span>
          <input type="color" id="sigColor" value="#1D4ED8">
          <span class="form-label" style="margin-left:6px;">Nét bút:</span>
          <select id="sigStrokeWidth" class="form-control" style="width:74px;padding:3px 6px;">
            <option value="2.2">Mảnh</option>
            <option value="3.2" selected>Vừa</option>
            <option value="4.6">Đậm</option>
          </select>
        </div>
        <button class="btn btn-secondary" type="button" onclick="clearSigCanvas()">↺ Ký lại</button>
      </div>
      <div class="sub-card" style="margin-bottom:0;">
        <div class="sub-title">Hoặc tải ảnh chữ ký / con dấu (Tự động xóa nền trắng)</div>
        <label style="font-size:12.4px;font-weight:400;display:block;margin-bottom:7px;cursor:pointer;">
          <input type="checkbox" id="sigAutoClean" checked> Tự động xóa phông nền trắng &amp; bế tỉa gọn
        </label>
        <input id="sigFileInput" type="file" accept="image/*" class="form-control" style="width:100%;" onchange="insertSigFromFile(this)">
      </div>
    </div>
    <div class="modal-footer">
      <button class="btn btn-secondary" type="button" onclick="closeSigModal()">Đóng</button>
      <button class="btn btn-secondary" type="button" style="color:#059669;border-color:#10B981;font-weight:600;" onclick="applyDrawnSignature(true)">📍 Chọn vị trí trên trang</button>
      <button class="btn btn-primary" type="button" onclick="applyDrawnSignature(false)">✓ Chèn ngay vào trang</button>
    </div>
  </div>
</div>

<div class="toast" id="toastBox"></div>

<script>
// ==================== BỘ BẢO VỆ CHỐNG TREO / LỖI GIAO DIỆN TOÀN CỤC ====================
window.addEventListener("error", (ev) => {
  try {
    console.error("[RinPDF UI Error]", ev.message || ev.error);
    if (typeof showToast === "function" && ev.message && !String(ev.message).includes("ResizeObserver")) {
      showToast("⚠️ Đã tự động bắt lỗi giao diện: " + String(ev.message).slice(0, 90));
    }
  } catch (_) {}
});
window.addEventListener("unhandledrejection", (ev) => {
  try {
    const msg = (ev.reason && ev.reason.message) ? ev.reason.message : String(ev.reason || "Lỗi kết nối nội bộ");
    console.error("[RinPDF Async Error]", msg);
    if (typeof showToast === "function") showToast("⚠️ Lỗi xử lý: " + msg.slice(0, 90));
    ev.preventDefault();
  } catch (_) {}
});

let pendingAiKeyCallback = null;

function openQuickGeminiKeyPrompt(onDone) {
  pendingAiKeyCallback = (typeof onDone === "function") ? onDone : null;
  document.getElementById("modalTitle").innerHTML = `<span>🔑</span><span>Nhập Gemini API Key để sử dụng tính năng AI</span>`;
  document.getElementById("modalBody").innerHTML = `
    <div style="font-size:13px;line-height:1.6;margin-bottom:10px;">
      Để bảo mật mã nguồn mở, <b>RinPDF Pro</b> không lưu sẵn Gemini API Key trong phần mềm.<br>
      Hãy dán <b>Gemini API Key</b> cá nhân của bạn (lấy miễn phí tại <a href="https://aistudio.google.com/apikey" target="_blank" style="color:#60A5FA;font-weight:700;">aistudio.google.com/apikey</a>) để tiếp tục:
    </div>
    <div class="form-group">
      <label class="form-label">Gemini API Key của bạn:</label>
      <div style="display:flex;gap:6px;">
        <input id="quickGeminiKeyInp" type="password" class="form-control" style="flex:1;" placeholder="Dán Gemini API Key cá nhân của bạn..." onkeydown="if(event.key==='Enter') applyQuickGeminiKey()">
        <button class="btn btn-secondary" type="button" title="Hiện / Ẩn API Key" onclick="const i=document.getElementById('quickGeminiKeyInp'); i.type=(i.type==='password'?'text':'password');">👁️</button>
      </div>
    </div>
    <label style="display:flex;align-items:center;gap:8px;font-size:12.4px;font-weight:700;cursor:pointer;margin-bottom:6px;">
      <input type="checkbox" id="quickGeminiKeyEphemeral" checked>
      <span>🔒 Chỉ giữ Key trong phiên làm việc này (Tự động xóa sạch khi tắt ứng dụng)</span>
    </label>
    <div style="font-size:11.5px;color:var(--text-muted);line-height:1.5;">
      💡 Bỏ chọn mục trên nếu bạn muốn lưu Key vào tệp cấu hình riêng trên máy tính này. Bạn có thể bấm <b>🗑️ Xóa Key</b> bất cứ lúc nào trong <b>Cài đặt (Ctrl+K)</b>.
    </div>
    <div id="quickKeyErr" style="margin-top:8px;color:#EF4444;font-size:12px;font-weight:700;"></div>`;
  document.getElementById("modalFooter").innerHTML = `
    <button class="btn btn-secondary" onclick="pendingAiKeyCallback=null; closeModal()">Hủy</button>
    <button class="btn btn-primary" id="btnApplyQuickKey" onclick="applyQuickGeminiKey()">✅ Áp dụng Key & Tiếp tục</button>`;
  document.getElementById("appModal").classList.add("open");
  setTimeout(() => { const el = document.getElementById("quickGeminiKeyInp"); if (el) el.focus(); }, 60);
}

async function applyQuickGeminiKey() {
  const inp = document.getElementById("quickGeminiKeyInp");
  const errBox = document.getElementById("quickKeyErr");
  const btn = document.getElementById("btnApplyQuickKey");
  const key = (inp ? inp.value : "").trim();
  if (!key) {
    if (errBox) errBox.textContent = "⚠️ Vui lòng dán Gemini API Key trước khi bấm Áp dụng.";
    return;
  }
  const ephemeral = !!(document.getElementById("quickGeminiKeyEphemeral") || {}).checked;
  if (btn) { btn.disabled = true; btn.textContent = "⏳ Đang nhận diện Key..."; }
  try {
    const r = await fetch("/api/settings", {
      method: "POST", headers: {"Content-Type":"application/json"},
      body: JSON.stringify({ gemini_api_key: key, gemini_key_ephemeral: ephemeral, auto_detect_tier: true })
    });
    const d = await r.json();
    if (!d.success) {
      if (btn) { btn.disabled = false; btn.textContent = "✅ Áp dụng Key & Tiếp tục"; }
      if (errBox) errBox.textContent = "❌ " + (d.error || "Không áp dụng được Key.");
      return;
    }
    await initStatusRefresh();
    updateOcrBadge();
    const cb = pendingAiKeyCallback;
    pendingAiKeyCallback = null;
    closeModal();
    showToast(d.auto_tier_message ? ("🤖 " + d.auto_tier_message) : ("✅ Đã áp dụng Gemini API Key" + (ephemeral ? " (tạm trong phiên này)!" : "!")));
    if (cb) setTimeout(() => cb(), 120);
  } catch (err) {
    if (btn) { btn.disabled = false; btn.textContent = "✅ Áp dụng Key & Tiếp tục"; }
    if (errBox) errBox.textContent = "❌ Lỗi kết nối: " + err.message;
  }
}

// ==================== TRẠNG THÁI TOÀN CỤC ====================
const ovCanvas = document.getElementById("overlayCanvas");
const stageWrap = document.getElementById("stageWrap");
let sysStatus = { recent_files: [], engines: {}, changelog: [], donate: {}, ocr_engine: "gemini", ocr_lang: "vie+eng", theme: "light", gemini_model: "gemini-3.8-flash", gemini_fast_model: "gemini-3.7-flash", gemini_thinking_level: "low", gemini_plan: "free" };
let tokenSignDraft = null;
let vgcaPollTimer = null;
let vgcaLastCertSig = "";
const docs = {};
let activeDocId = null;
let activeTool = "select";
let propBold = false, propItalic = false, propUnderline = false;
let selectedAnnIdx = -1;
let clipboardAnn = null;
let dragState = null;
let hoverCursorPos = null;
let inlineTextState = null;
let dewarp4ptPoints = [];
let dewarpRemoveShadow = true;
const paperSampleCanvas = document.createElement("canvas");
let paperSampleReady = false;

const DEFAULT_TOOL_SHORTCUTS = {
  eraser: "Ctrl+R", text: "Ctrl+E", draw: "Ctrl+G",
  highlight: "Ctrl+H", underline: "Ctrl+U", strike: "Ctrl+T",
  note: "Ctrl+M", link: "Ctrl+L", whiteout: "Ctrl+Shift+E",
  crop: "Ctrl+Shift+C", redact: "Ctrl+Shift+X",
  straighten: "Ctrl+Shift+F", strip_sig: "Ctrl+Shift+G"
};

function makeSvgCursor(svgBody, hx, hy, fallback) {
  const svg = `<svg xmlns="http://www.w3.org/2000/svg" width="32" height="32" viewBox="0 0 32 32">${svgBody}</svg>`;
  return `url("data:image/svg+xml,${encodeURIComponent(svg)}") ${hx} ${hy}, ${fallback || "crosshair"}`;
}

const TOOL_CURSORS = {
  select: "default",
  pan: "grab",
  // Bút vẽ (đầu ngòi ở góc dưới trái 3,29)
  draw: makeSvgCursor(`<path d="M4 28l2-7L21 6a2.5 2.5 0 0 1 3.5 0l1.5 1.5a2.5 2.5 0 0 1 0 3.5L11 26l-7 2z" fill="#2563EB" stroke="#FFFFFF" stroke-width="1.6"/><path d="M4 28l3.5-1.2-2.3-2.3L4 28z" fill="#0F172A"/><path d="M18.5 8.5l5 5" stroke="#FFFFFF" stroke-width="1.6"/>`, 3, 29, "crosshair"),
  // Cục tẩy hồng-xanh (tâm tẩy 10,24)
  eraser: makeSvgCursor(`<g transform="rotate(-35 16 16)"><rect x="5" y="10" width="13" height="12" rx="2.5" fill="#F472B6" stroke="#0F172A" stroke-width="1.6"/><rect x="17" y="10" width="9" height="12" rx="2" fill="#38BDF8" stroke="#0F172A" stroke-width="1.6"/><line x1="17" y1="10" x2="17" y2="22" stroke="#FFFFFF" stroke-width="1.3"/></g>`, 9, 24, "crosshair"),
  // Khung che trắng
  whiteout: makeSvgCursor(`<rect x="5" y="7" width="20" height="16" rx="3" fill="#FFFFFF" stroke="#0F172A" stroke-width="2"/><line x1="9" y1="15" x2="21" y2="15" stroke="#94A3B8" stroke-width="1.8" stroke-dasharray="3 2"/>`, 15, 15, "crosshair"),
  // Con trỏ Thêm chữ (I-beam kèm T xanh)
  text: makeSvgCursor(`<path d="M10 4h10M15 4v24M10 28h10" stroke="#0F172A" stroke-width="2.4" stroke-linecap="round"/><path d="M10 4h10M15 4v24M10 28h10" stroke="#FFFFFF" stroke-width="1" stroke-linecap="round"/><circle cx="24" cy="24" r="7" fill="#2563EB" stroke="#FFFFFF" stroke-width="1.3"/><text x="20.7" y="27.8" font-family="Arial" font-weight="900" font-size="10" fill="#FFFFFF">T</text>`, 15, 16, "text"),
  // Bút dạ quang tô sáng màu vàng
  highlight: makeSvgCursor(`<path d="M5 27l5-2 15-15-5-5L5 20l-1 6 1 1z" fill="#FACC15" stroke="#0F172A" stroke-width="1.6"/><path d="M4 27l5-1-4-4-1 5z" fill="#CA8A04"/>`, 4, 28, "crosshair"),
  // Gạch chân U
  underline: makeSvgCursor(`<circle cx="16" cy="14" r="10" fill="#2563EB" stroke="#FFFFFF" stroke-width="1.6"/><text x="11.2" y="18" font-family="Arial" font-weight="900" font-size="13" fill="#FFFFFF">U</text><line x1="8" y1="26" x2="24" y2="26" stroke="#2563EB" stroke-width="2.6"/>`, 16, 26, "crosshair"),
  // Gạch ngang S
  strike: makeSvgCursor(`<circle cx="16" cy="16" r="11" fill="#DC2626" stroke="#FFFFFF" stroke-width="1.6"/><text x="11.5" y="20.5" font-family="Arial" font-weight="900" font-size="13" fill="#FFFFFF">S</text><line x1="5" y1="16" x2="27" y2="16" stroke="#FFFFFF" stroke-width="2.2"/>`, 16, 16, "crosshair"),
  // Tờ giấy Ghi chú vàng
  note: makeSvgCursor(`<path d="M5 4h20v16l-6 6H5z" fill="#FEF08A" stroke="#CA8A04" stroke-width="1.8"/><path d="M19 20h6l-6 6z" fill="#EAB308"/><line x1="9" y1="10" x2="21" y2="10" stroke="#854D0E" stroke-width="1.6"/><line x1="9" y1="15" x2="17" y2="15" stroke="#854D0E" stroke-width="1.6"/>`, 6, 6, "copy"),
  // Cắt góc Crop
  crop: makeSvgCursor(`<path d="M9 3v20h20M3 9h20v20" fill="none" stroke="#DC2626" stroke-width="2.6" stroke-linecap="round"/>`, 10, 10, "crosshair"),
  // Bôi đen bảo mật
  redact: makeSvgCursor(`<rect x="4" y="8" width="24" height="16" rx="2.5" fill="#0F172A" stroke="#EF4444" stroke-width="2"/><line x1="8" y1="16" x2="24" y2="16" stroke="#EF4444" stroke-width="2"/>`, 16, 16, "crosshair"),
  // Liên kết
  link: makeSvgCursor(`<rect x="4" y="11" width="13" height="10" rx="5" fill="none" stroke="#2563EB" stroke-width="2.6"/><rect x="15" y="11" width="13" height="10" rx="5" fill="none" stroke="#2563EB" stroke-width="2.6"/>`, 16, 16, "crosshair"),
  // Chụp ảnh / OCR
  snap_img: makeSvgCursor(`<rect x="4" y="9" width="24" height="17" rx="3" fill="#0F4C81" stroke="#FFFFFF" stroke-width="1.6"/><circle cx="16" cy="17.5" r="5" fill="#38BDF8" stroke="#FFFFFF" stroke-width="1.6"/><rect x="11" y="5" width="10" height="4" rx="1.5" fill="#0F4C81"/>`, 16, 17, "crosshair"),
  snap_ocr: makeSvgCursor(`<rect x="4" y="9" width="24" height="17" rx="3" fill="#DC2626" stroke="#FFFFFF" stroke-width="1.6"/><circle cx="16" cy="17.5" r="5" fill="#FFFFFF"/><text x="13" y="20.5" font-family="Arial" font-weight="900" font-size="8.5" fill="#DC2626">A</text>`, 16, 17, "crosshair"),
  // Chọn 4 góc làm phẳng
  dewarp_4pt: makeSvgCursor(`<circle cx="16" cy="16" r="10" fill="none" stroke="#2563EB" stroke-width="2.2"/><circle cx="16" cy="16" r="2.5" fill="#DC2626"/><path d="M16 2v6M16 24v6M2 16h6M24 16h6" stroke="#2563EB" stroke-width="2.2"/>`, 16, 16, "crosshair"),
  // Biểu mẫu & điền nhanh
  form_text: makeSvgCursor(`<rect x="3" y="9" width="26" height="14" rx="2.5" fill="#DBEAFE" stroke="#1D4ED8" stroke-width="2"/><line x1="8" y1="12" x2="8" y2="20" stroke="#1D4ED8" stroke-width="2"/>`, 16, 16, "crosshair"),
  form_checkbox: makeSvgCursor(`<rect x="6" y="6" width="20" height="20" rx="3.5" fill="#DBEAFE" stroke="#1D4ED8" stroke-width="2"/><path d="M10 16l4 4 8-8" fill="none" stroke="#16A34A" stroke-width="2.8" stroke-linecap="round"/>`, 16, 16, "crosshair"),
  quick_mark: makeSvgCursor(`<circle cx="16" cy="16" r="11" fill="#16A34A" stroke="#FFFFFF" stroke-width="1.8"/><path d="M10 16l4 4 8-8" fill="none" stroke="#FFFFFF" stroke-width="2.8" stroke-linecap="round"/>`, 16, 16, "crosshair")
};

function capturePageForPaperSampling() {
  const img = document.getElementById("editorPageImg");
  if (!img || !img.naturalWidth) { paperSampleReady = false; return; }
  try {
    paperSampleCanvas.width = img.naturalWidth;
    paperSampleCanvas.height = img.naturalHeight;
    const pctx = paperSampleCanvas.getContext("2d", { willReadFrequently: true });
    pctx.drawImage(img, 0, 0);
    paperSampleReady = true;
  } catch (e) { paperSampleReady = false; }
}

function samplePaperColorAt(nx, ny, radiusPx) {
  if (!paperSampleReady || !paperSampleCanvas.width) return "#FFFFFF";
  try {
    const W = paperSampleCanvas.width, H = paperSampleCanvas.height;
    const cv = document.getElementById("overlayCanvas");
    const scale = W / Math.max(1, cv.width);
    const cx = Math.round(nx * W), cy = Math.round(ny * H);
    const rIn = Math.max(8, Math.round((radiusPx || 16) * scale * 1.15));
    const rOut = Math.min(Math.max(rIn + 18, Math.round(rIn * 1.9)), 90);
    const x0 = Math.max(0, cx - rOut), y0 = Math.max(0, cy - rOut);
    const x1 = Math.min(W - 1, cx + rOut), y1 = Math.min(H - 1, cy + rOut);
    const sw = Math.max(1, x1 - x0 + 1), sh = Math.max(1, y1 - y0 + 1);
    const pctx = paperSampleCanvas.getContext("2d", { willReadFrequently: true });
    const data = pctx.getImageData(x0, y0, sw, sh).data;
    const samples = [];
    for (let y = 0; y < sh; y += 2) {
      for (let x = 0; x < sw; x += 2) {
        const dx = (x0 + x) - cx, dy = (y0 + y) - cy;
        const d2 = dx * dx + dy * dy;
        if (d2 >= rIn * rIn * 0.45 && d2 <= rOut * rOut) {
          const i = (y * sw + x) * 4;
          const r = data[i], g = data[i + 1], b = data[i + 2];
          const lum = 0.299 * r + 0.587 * g + 0.114 * b;
          samples.push([lum, r, g, b]);
        }
      }
    }
    if (!samples.length) return "#FFFFFF";
    samples.sort((a, b) => a[0] - b[0]);
    // Lấy phân vị sáng 78%–90% để bỏ qua vết mực tối và lấy đúng màu giấy thực tế!
    const pick = samples[Math.min(samples.length - 1, Math.floor(samples.length * 0.82))];
    const hex = "#" + [pick[1], pick[2], pick[3]].map(v => v.toString(16).padStart(2, "0")).join("");
    const swEl = document.getElementById("eraserColorSwatch");
    if (swEl) swEl.style.background = hex;
    return hex;
  } catch (e) { return "#FFFFFF"; }
}
let tempBoxRect = null;
let compareDoc = null;
let dragThumbFrom = -1;
let pendingInsertCfg = { target_page: 0, position: "after", img_fit: "a4" };
let activeSuiteTab = "all";
let selectedConvertGroup = "word";
let quickMarkState = null;
let orgSelectedSet = new Set();

function getDoc() { return activeDocId ? docs[activeDocId] : null; }

function showToast(msg) {
  const t = document.getElementById("toastBox");
  t.textContent = msg;
  t.classList.add("show");
  clearTimeout(window._tt);
  window._tt = setTimeout(() => t.classList.remove("show"), 3500);
}

// ==================== MENU DROPDOWNS & THEME ====================
function toggleMenu(id, ev) {
  ev.stopPropagation();
  const el = document.getElementById(id);
  const was = el.classList.contains("open");
  closeMenus();
  if (!was) el.classList.add("open");
}
function closeMenus() { document.querySelectorAll(".menu-wrap.open").forEach(m => m.classList.remove("open")); }
window.addEventListener("click", () => closeMenus());

function applyTheme(theme) {
  const isDark = (theme === "dark");
  document.body.classList.toggle("theme-dark", isDark);
  const btn = document.getElementById("btnThemeToggle");
  if (btn) {
    btn.innerHTML = isDark
      ? `<svg class="ic" viewBox="0 0 24 24"><circle cx="12" cy="12" r="4"/><path d="M12 2v2M12 20v2M4.93 4.93l1.41 1.41M17.66 17.66l1.41 1.41M2 12h2M20 12h2M6.34 17.66l-1.41 1.41M19.07 4.93l-1.41 1.41"/></svg>`
      : `<svg class="ic" viewBox="0 0 24 24"><path d="M21 12.79A9 9 0 1 1 11.21 3 7 7 0 0 0 21 12.79z"/></svg>`;
    btn.title = isDark ? "Chuyển sang giao diện Sáng" : "Chuyển sang giao diện Tối";
  }
}

function toggleTheme() {
  const next = document.body.classList.contains("theme-dark") ? "light" : "dark";
  applyTheme(next);
  sysStatus.theme = next;
  fetch("/api/settings", { method: "POST", headers: {"Content-Type":"application/json"}, body: JSON.stringify({ theme: next }) });
  showToast(next === "dark" ? "🌙 Đã chuyển sang giao diện Tối hiện đại" : "☀️ Đã chuyển sang giao diện Sáng thanh lịch");
}

// ==================== KHỞI TẠO HỆ THỐNG ====================
const CLIENT_ID = "cli_" + Math.random().toString(36).slice(2) + "_" + Date.now();

let allowForceWindowClose = false;
let _lastSyncedDirtySig = "";

function _getDirtyDocIds() {
  const ids = Object.keys(docs).filter(id => hasAnyUnsavedEdits(docs[id]));
  if (typeof tokenSignDraft !== "undefined" && tokenSignDraft && tokenSignDraft.placing && tokenSignDraft.kind === "hand" && activeDocId && docs[activeDocId] && !ids.includes(activeDocId)) {
    ids.push(activeDocId);
  }
  return ids;
}

function _syncDirtyStateToBackend(forceSend) {
  try {
    const dirtyIds = _getDirtyDocIds();
    const sig = dirtyIds.join(",") + "|" + (allowForceWindowClose ? "1" : "0");
    if (!forceSend && sig === _lastSyncedDirtySig) return;
    _lastSyncedDirtySig = sig;
    fetch("/api/ui/dirty_state", {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      keepalive: true,
      body: JSON.stringify({ dirty_doc_ids: dirtyIds, force_close: !!allowForceWindowClose })
    }).catch(() => {});
  } catch (_) {}
}

window._onNativeWindowCloseAttempt = function() {
  if (allowForceWindowClose) return;
  try { commitInlineText(); } catch (_) {}
  if (typeof tokenSignDraft !== "undefined" && tokenSignDraft && tokenSignDraft.placing && tokenSignDraft.kind === "hand") {
    try { confirmTokenSignPosition(); } catch (_) {}
  }
  requestAppExit();
};

async function pollExternalOpensOnce() {
  try {
    const r = await fetch("/api/pending_external_opens?cid=" + encodeURIComponent(CLIENT_ID));
    const d = await r.json();
    if (d.paths && d.paths.length) {
      for (const p of d.paths) {
        await openPdfByPath(p, false);
        showToast("📂 Đã mở từ Windows: " + p.split(/[\\/]/).pop());
      }
      window.focus();
    }
    if (d.close_requested && !allowForceWindowClose) {
      window._onNativeWindowCloseAttempt();
    }
  } catch (e) {}
}

let _clientClosedSent = false;
function _notifyClientClosedOnce() {
  if (_clientClosedSent) return;
  _clientClosedSent = true;
  try {
    if (navigator.sendBeacon) {
      navigator.sendBeacon("/api/client_closed?cid=" + encodeURIComponent(CLIENT_ID), "");
    } else {
      fetch("/api/client_closed?cid=" + encodeURIComponent(CLIENT_ID), { method: "POST", keepalive: true }).catch(() => {});
    }
  } catch (err) {}
}
window.addEventListener("beforeunload", (e) => {
  const hasDirty = !allowForceWindowClose && _getDirtyDocIds().length > 0;
  if (hasDirty) {
    e.preventDefault();
    e.returnValue = "Bạn có thay đổi chưa lưu trên tài liệu PDF. Bạn có chắc muốn đóng?";
    setTimeout(() => {
      if (!allowForceWindowClose && typeof window._onNativeWindowCloseAttempt === "function") {
        window._onNativeWindowCloseAttempt();
      }
    }, 60);
    return e.returnValue;
  }
  _notifyClientClosedOnce();
});
window.addEventListener("pagehide", _notifyClientClosedOnce);
window.addEventListener("unload", _notifyClientClosedOnce);

async function initApp() {
  try {
    const r = await fetch("/api/status");
    sysStatus = await r.json();
    applyTheme(sysStatus.theme || "light");
    const wv = document.getElementById("welcomeVerLbl"); if (wv && sysStatus.version) wv.textContent = "v" + sysStatus.version;
    updateRecentMenus();
    updateOcrBadge();
    const cLang = document.getElementById("convOcrLang"); if (cLang && sysStatus.ocr_lang) cLang.value = sysStatus.ocr_lang;
    if (sysStatus.startup_pdf) {
      await openPdfByPath(sysStatus.startup_pdf, false);
    }
    await pollExternalOpensOnce();
    setTimeout(() => checkAppUpdateSilently(), 2200);
  } catch (e) {}
}

async function initStatusRefresh() {
  try {
    const r = await fetch("/api/status");
    sysStatus = await r.json();
    updateRecentMenus();
  } catch (e) {}
}

function updateOcrBadge() {
  const isPaid = (sysStatus.gemini_plan === "paid" || String(sysStatus.gemini_model || "").startsWith("gemini-4"));
  let lbl = "";
  if (sysStatus.ocr_engine === "gemini") {
    if (!sysStatus.gemini_has_key) {
      lbl = "🔑 AI: Chưa nhập Key";
    } else {
      const modeTag = sysStatus.gemini_key_ephemeral ? "🔒 Phiên" : (isPaid ? "💎 Paid" : "⭐ Free");
      lbl = `${modeTag}: ${sysStatus.gemini_model || 'gemini-3.8-flash'}`;
    }
  } else {
    lbl = `OCR: Offline (${sysStatus.ocr_lang || 'vie+eng'})`;
  }
  const el = document.getElementById("sbOcrLabel");
  if (el) el.textContent = lbl;
}

async function onQuickOcrLangChange(val) {
  sysStatus.ocr_lang = val;
  updateOcrBadge();
  await fetch("/api/settings", { method: "POST", headers: {"Content-Type":"application/json"}, body: JSON.stringify({ ocr_lang: val }) });
  showToast("✅ Đã chọn ngôn ngữ nhận dạng: " + val);
}

function updateRecentMenus() {
  const list = sysStatus.recent_files || [];
  const mBox = document.getElementById("menuRecentList");
  if (!list.length) {
    mBox.innerHTML = `<div style="padding:6px 10px;font-size:11.5px;color:var(--text-muted);">Chưa có tài liệu gần đây</div>`;
  } else {
    mBox.innerHTML = list.slice(0, 8).map((it, idx) => `
      <button class="m-item" title="${it.path}" onclick="closeMenus(); openPdfByPath('${encodeURIComponent(it.path)}', true)">
        <span class="m-left"><span class="m-ico" style="font-weight:800;color:var(--text-muted);">${idx + 1}</span><span>${it.name}</span></span>
      </button>`).join("");
  }
  const wBox = document.getElementById("welcomeRecents");
  if (wBox) {
    if (list.length) {
      wBox.innerHTML = list.slice(0, 6).map(it => `
        <div class="welcome-rec-item" onclick="openPdfByPath('${encodeURIComponent(it.path)}', true)">
          <span style="display:inline-flex;align-items:center;gap:8px;overflow:hidden;text-overflow:ellipsis;white-space:nowrap;">
            <svg class="ic ic-sm" style="color:#DC2626;" viewBox="0 0 24 24"><path d="M14 2H6a2 2 0 0 0-2 2v16a2 2 0 0 0 2 2h12a2 2 0 0 0 2-2V8z"/><polyline points="14 2 14 8 20 8"/></svg>
            <span>${it.name}</span>
          </span>
          <span style="font-size:11.2px;color:var(--text-muted);flex-shrink:0;">${it.time || ''}</span>
        </div>`).join("");
    } else {
      wBox.innerHTML = `<div class="home-empty-hint">Mở tệp PDF hoặc chọn thư mục lưu để liệt kê nhanh các tài liệu gần đây tại đây.</div>`;
    }
  }
}

// ==================== 4 TAB CÔNG CỤ ACROBAT (VIỆT HÓA 100%) ====================
function openSuiteTab(subTab) {
  activeSuiteTab = subTab;
  openNavTab("suite");
  ["all", "edit", "convert", "esign"].forEach(k => {
    document.getElementById("st_" + k).classList.toggle("active", k === subTab);
    document.getElementById("suite_" + k).style.display = (k === subTab) ? "flex" : "none";
  });
  const titles = { all: "Tất cả công cụ", edit: "Chỉnh sửa PDF", convert: "Chuyển đổi PDF", esign: "Ký điện tử" };
  document.getElementById("drawerTitle").textContent = titles[subTab] || "Tất cả công cụ";
}

function selectConvertGroup(grp) {
  selectedConvertGroup = grp;
  ["word", "ppt", "excel", "img", "other"].forEach(k => {
    document.getElementById("cc_" + k).classList.toggle("selected", k === grp);
  });
  updateConvertBtnLabel();
}

function getSelectedConvertFormat() {
  if (selectedConvertGroup === "word") return document.getElementById("sel_word_fmt").value;
  if (selectedConvertGroup === "ppt") return document.getElementById("sel_ppt_fmt").value;
  if (selectedConvertGroup === "excel") return document.getElementById("sel_excel_fmt").value;
  if (selectedConvertGroup === "img") return document.getElementById("sel_img_fmt").value;
  return document.getElementById("sel_other_fmt").value;
}

function updateConvertBtnLabel() {
  const fmt = getSelectedConvertFormat();
  const labels = {
    docx: "DOCX (Word gốc)", docx_ai: "DOCX (AI Chuẩn)", docx_ai_fast: "DOCX (AI Siêu tốc)",
    pptx_ai: "PPTX (AI Slide)", pptx_ai_fast: "PPTX (AI Nhanh)", pptx: "PPTX (Ảnh gốc)",
    xlsx_ai: "XLSX (AI Chuẩn)", xlsx_ai_fast: "XLSX (AI Siêu tốc)", xlsx: "XLSX (Excel gốc)",
    jpg_ai: "JPEG (AI Nét)", png_ai: "PNG (AI Nét)", tiff_ai: "TIFF (AI Nét)",
    jpg: "JPEG (Gốc)", png: "PNG (Gốc)", bmp: "BMP", tiff: "TIFF (Gốc)",
    rtf_ai: "RTF (AI OCR)", txt_ai: "TXT (AI OCR)", html_ai: "HTML (AI Bảng)",
    rtf: "RTF (Gốc)", txt: "TXT (Gốc)", html: "HTML (Gốc)"
  };
  document.getElementById("btnConvertNow").textContent = "⚡ Chuyển đổi sang " + (labels[fmt] || fmt.toUpperCase());
}

async function runQuickConvertPanel() {
  const st = getDoc();
  if (!st) { showToast("⚠️ Vui lòng mở tệp PDF trước khi chuyển đổi!"); triggerOpenPdf(); return; }
  const fmt = getSelectedConvertFormat();
  const btn = document.getElementById("btnConvertNow");
  const resBox = document.getElementById("convPanelRes");
  btn.disabled = true; btn.textContent = "⏳ Đang chuyển đổi...";
  resBox.innerHTML = "";
  try {
    const r = await fetch(`/api/doc/${st.info.doc_id}/export_as`, {
      method: "POST", headers: {"Content-Type":"application/json"},
      body: JSON.stringify({ format: fmt, dpi: 200 })
    });
    const d = await r.json();
    btn.disabled = false; updateConvertBtnLabel();
    if (!d.success) {
      if (d.need_api_key) {
        openQuickGeminiKeyPrompt(() => runQuickConvertPanel());
        return;
      }
      resBox.innerHTML = `<div style="background:rgba(220,38,38,0.14);border:1px solid #EF4444;color:#FCA5A5;border-radius:9px;padding:9px;font-size:12px;font-weight:600;">❌ ${d.error}</div>`;
      return;
    }
    resBox.innerHTML = `
      <div style="background:rgba(16,185,129,0.14);border:1px solid #10B981;border-radius:10px;padding:10px;font-size:12px;">
        <div style="font-weight:700;color:#10B981;margin-bottom:7px;">✅ ${d.message} (${d.size_kb} KB)</div>
        <div style="display:flex;gap:6px;flex-wrap:wrap;">
          <a class="btn btn-success" style="padding:5px 10px;font-size:11.8px;" href="${d.download_url}" download="${d.filename}">⬇️ Tải về</a>
          <button class="btn btn-secondary" style="padding:5px 10px;font-size:11.8px;" onclick="openFolderEncoded('${encodeURIComponent(d.saved_path)}')">📁 Thư mục</button>
        </div>
      </div>`;
    showToast("✅ " + d.message);
  } catch (err) {
    btn.disabled = false; updateConvertBtnLabel();
    showToast("❌ Lỗi kết nối: " + err.message);
  }
}

// ==================== MỞ / TẠO / ĐÓNG TAB TÀI LIỆU ====================
async function triggerOpenPdf() {
  try {
    const r = await fetch("/api/win/choose_open_files", { method: "POST" });
    const d = await r.json();
    if (d.success && d.paths && d.paths.length) {
      for (const p of d.paths) {
        await openPdfByPath(p, false);
      }
      return;
    }
    if (d.cancelled) return;
  } catch (e) {}
  const inp = document.getElementById("openPdfInput"); inp.value = ""; inp.click();
}

async function handleOpenPdfFiles(input) {
  if (!input.files || !input.files.length) return;
  for (const f of Array.from(input.files)) {
    try {
      const fd = new FormData(); fd.append("file", f);
      showToast("⏳ Đang mở " + f.name + "...");
      const r = await fetch("/api/doc/open", { method: "POST", body: fd });
      const d = await r.json();
      if (!d.success) { showToast("❌ " + (d.error || "Không mở được tệp PDF.")); continue; }
      mountDocTab(d);
    } catch (err) {
      showToast("❌ Lỗi mở tệp " + f.name + ": " + err.message);
    }
  }
  input.value = "";
}

async function openPdfByPath(pathVal, isEncoded) {
  try {
    const p = isEncoded ? decodeURIComponent(pathVal) : pathVal;
    showToast("⏳ Đang nạp tệp PDF...");
    const r = await fetch("/api/doc/open_path", { method: "POST", headers: {"Content-Type":"application/json"}, body: JSON.stringify({ path: p }) });
    const d = await r.json();
    if (!d.success) { showToast("❌ " + (d.error || "Không mở được tệp PDF.")); return; }
    mountDocTab(d);
  } catch (err) {
    showToast("❌ Lỗi nạp tệp PDF: " + err.message);
  }
}

async function createNewBlankPdf() {
  try {
    const r = await fetch("/api/doc/new_blank", { method: "POST" });
    const d = await r.json();
    if (d.success) { mountDocTab(d); showToast("➕ Đã tạo tài liệu PDF khổ A4 mới!"); }
    else showToast("❌ " + (d.error || "Không tạo được tệp mới."));
  } catch (err) {
    showToast("❌ Lỗi tạo tệp PDF mới: " + err.message);
  }
}

function markDocDirty(stObj) {
  const st = stObj || getDoc();
  if (!st) return;
  st.renderRev = (st.renderRev || 0) + 1;
  if (!st.isDirty) {
    st.isDirty = true;
    renderDocTabsBar();
  }
  _syncDirtyStateToBackend(false);
}

function hasAnyUnsavedEdits(st) {
  if (!st) return false;
  if (st.isDirty) return true;
  if (st.deletedPages && st.deletedPages.size > 0) return true;
  return Object.values(st.annotations || {}).some(arr => Array.isArray(arr) && arr.length > 0);
}

function mountDocTab(docInfo) {
  docs[docInfo.doc_id] = {
    info: docInfo, currentPage: 0, zoom: 1.0, viewMode: "single",
    annotations: {}, redoStacks: {}, deletedPages: new Set(),
    imgCache: {}, searchHighlights: {}, isDirty: false, renderRev: 1
  };
  renderDocTabsBar();
  switchDocTab(docInfo.doc_id);
  initStatusRefresh();
}

function renderDocTabsBar() {
  const bar = document.getElementById("docTabsBar");
  const ids = Object.keys(docs);
  document.body.classList.toggle("has-tabs", ids.length > 0);
  const homeBtn = document.getElementById("btnHomeTab");
  if (homeBtn) homeBtn.classList.toggle("home-active", !activeDocId);
  if (!ids.length) {
    bar.innerHTML = "";
    return;
  }
  bar.innerHTML = ids.map(id => {
    const st = docs[id], d = st.info, dirty = hasAnyUnsavedEdits(st);
    return `
      <div class="doc-tab ${id === activeDocId ? 'active' : ''}" onclick="switchDocTab('${id}')" title="${d.orig_disk_path || d.filename}${dirty ? ' (Có thay đổi chưa lưu)' : ''}">
        <span>📕</span>
        ${dirty ? '<span class="doc-tab-dirty" title="Chưa lưu"></span>' : ''}
        <span class="doc-tab-title">${d.filename}</span>
        <span class="doc-tab-x" title="Đóng tab" onclick="event.stopPropagation(); closeDocTab('${id}')">×</span>
      </div>`;
  }).join("");
  _syncDirtyStateToBackend(false);
}

function switchDocTab(id) {
  activeDocId = id;
  renderDocTabsBar();
  closeOrganizeGrid(true);
  const st = getDoc();
  document.body.classList.toggle("has-doc", !!st);
  const homeBtn = document.getElementById("btnHomeTab");
  if (homeBtn) homeBtn.classList.toggle("home-active", !st);
  document.getElementById("welcomeScreen").style.display = st ? "none" : "flex";
  if (!st) {
    document.getElementById("singleStageRow").style.display = "none";
    document.getElementById("multiViewWrap").classList.remove("active");
    ["thumbsBox","bookmarksBox","attachmentsBox","signaturesBox","commentsListBox"].forEach(k => document.getElementById(k).innerHTML = "");
    document.getElementById("commentsCount").textContent = "0";
    document.getElementById("pageJumpInput").value = 0;
    document.getElementById("totalPagesLbl").textContent = "/ 0";
    document.getElementById("sbDocInfo").textContent = "Sẵn sàng — Chưa mở tài liệu";
    document.getElementById("signedBanner").classList.remove("open");
    cancelInlineText(); cancelDewarp4pt(true); cancelTokenSignPlacement();
    return;
  }
  renderThumbnails(); renderBookmarksPane(); renderAttachmentsPane(); renderSignaturesPane(); renderCommentsPanel();
  setViewMode(st.viewMode || "single", true);
  loadPage(st.currentPage);
}

function closeDocTab(id, force) {
  const st = docs[id];
  if (!st) return;
  if (!force && hasAnyUnsavedEdits(st)) {
    openUnsavedConfirmModal(id, false);
    return;
  }
  try { fetch(`/api/doc/${id}/close`, { method: "POST" }).catch(() => {}); } catch (e) {}
  delete docs[id];
  const remain = Object.keys(docs);
  if (activeDocId === id) switchDocTab(remain.length ? remain[remain.length - 1] : null);
  else renderDocTabsBar();
}
function closeActiveTab() { if (activeDocId) closeDocTab(activeDocId, false); }

function requestAppExit() {
  try { commitInlineText(); } catch (_) {}
  if (typeof tokenSignDraft !== "undefined" && tokenSignDraft && tokenSignDraft.placing && tokenSignDraft.kind === "hand") {
    try { confirmTokenSignPosition(); } catch (_) {}
  }
  const dirtyId = _getDirtyDocIds()[0];
  if (dirtyId) {
    switchDocTab(dirtyId);
    openUnsavedConfirmModal(dirtyId, true);
    return;
  }
  allowForceWindowClose = true;
  _syncDirtyStateToBackend(true);
  try { fetch("/api/app/quit", { method: "POST", keepalive: true }); } catch (e) {}
  window.close();
}

function openUnsavedConfirmModal(docId, exitAfter) {
  const st = docs[docId]; if (!st) return;
  const origPath = st.info.orig_disk_path || "";
  document.getElementById("modalTitle").innerHTML = `<span>💾</span><span>Lưu thay đổi trước khi đóng?</span>`;
  document.getElementById("modalBody").innerHTML = `
    <div style="font-size:13.4px;line-height:1.65;margin-bottom:10px;">
      Tệp <b>${st.info.filename}</b> đang có các chỉnh sửa chưa được lưu lại.<br>
      Bạn có muốn lưu tệp này trước khi đóng không?
    </div>
    <div class="sub-card" style="margin-bottom:0;font-size:12.2px;line-height:1.6;">
      ${origPath
        ? `<div><b>📂 Thư mục gốc đang mở:</b><br><span style="font-family:Consolas,monospace;color:#60A5FA;word-break:break-all;">${origPath}</span></div>
           <div style="color:var(--text-muted);margin-top:4px;">• Bấm <b>Có (Yes)</b> để lưu trực tiếp ngay vào đúng tệp & thư mục gốc này.</div>`
        : `<div style="color:#F59E0B;">• Tệp này được mở qua trình chọn tệp hoặc vừa tạo mới. Bấm <b>Có (Yes)</b> để chọn thư mục lưu tệp PDF trên máy tính.</div>`}
      <div style="color:var(--text-muted);">• Bấm <b>Chọn nơi lưu khác...</b> nếu muốn lưu sang thư mục hoặc tên tệp mới.</div>
      <div style="color:var(--text-muted);">• Bấm <b>Không (No)</b> để đóng ngay và hủy toàn bộ thay đổi chưa lưu.</div>
    </div>`;
  document.getElementById("modalFooter").innerHTML = `
    <button class="btn btn-secondary" onclick="closeModal()">↩️ Hủy</button>
    <button class="btn btn-secondary" style="color:#EF4444;" onclick="confirmCloseDiscard('${docId}', ${!!exitAfter})">❌ Không lưu (No)</button>
    <button class="btn btn-secondary" onclick="confirmCloseSave('${docId}', true, ${!!exitAfter})">📁 Chọn nơi lưu khác...</button>
    <button class="btn btn-success" onclick="confirmCloseSave('${docId}', false, ${!!exitAfter})">✅ Có — Lưu ngay (Yes)</button>`;
  document.getElementById("appModal").classList.add("open");
}

function confirmCloseDiscard(docId, exitAfter) {
  closeModal();
  closeDocTab(docId, true);
  if (exitAfter) requestAppExit();
}

async function confirmCloseSave(docId, pickOtherFolder, exitAfter) {
  closeModal();
  switchDocTab(docId);
  const ok = await saveCurrentPdf(pickOtherFolder);
  if (ok) {
    closeDocTab(docId, true);
    if (exitAfter) requestAppExit();
  }
}

// ==================== CỬA SỔ CHUYỂN HƯỚNG TRÁI / PHẢI (F5/F6/F7/F11) ====================
function openNavTab(tabName) {
  const drawer = document.getElementById("navDrawer");
  drawer.classList.remove("hidden");
  document.getElementById("chkNav").classList.add("on"); document.getElementById("chkNav").textContent = "✓";
  const titles = { suite: "Tất cả công cụ", pages: "Trang thu nhỏ", bookmarks: "Dấu trang", search: "Tìm kiếm", attachments: "Tệp đính kèm", signatures: "Chữ ký số" };
  document.getElementById("drawerTitle").textContent = titles[tabName] || "TRANG";
  ["suite", "pages", "bookmarks", "search", "attachments", "signatures"].forEach(k => {
    document.getElementById("rail_" + k).classList.toggle("active", k === tabName);
    document.getElementById("pane_" + k).classList.toggle("active", k === tabName);
  });
}

function toggleNavDrawer() {
  const hidden = document.getElementById("navDrawer").classList.toggle("hidden");
  document.getElementById("chkNav").classList.toggle("on", !hidden);
  document.getElementById("chkNav").textContent = hidden ? "" : "✓";
}

function togglePdfToolsBar() {
  const hidden = document.getElementById("pdfToolsBar").classList.toggle("hidden");
  document.getElementById("btnTogglePdfTools").classList.toggle("toggle-on", !hidden);
  document.getElementById("chkToolsBar").classList.toggle("on", !hidden);
  document.getElementById("chkToolsBar").textContent = hidden ? "" : "✓";
}

function toggleCommentsPanel() {
  const open = document.getElementById("commentsPanel").classList.toggle("open");
  document.getElementById("btnToggleComments").classList.toggle("toggle-on", open);
  document.getElementById("chkComments").classList.toggle("on", open);
  document.getElementById("chkComments").textContent = open ? "✓" : "";
  if (open) renderCommentsPanel();
}

function toggleFullscreen() {
  if (!document.fullscreenElement) document.documentElement.requestFullscreen().catch(() => {});
  else document.exitFullscreen().catch(() => {});
}

// ==================== ORGANIZE PAGES FULLSCREEN GRID ====================
function openOrganizeGrid() {
  const st = getDoc(); if (!st) { showToast("⚠️ Hãy mở tệp PDF trước!"); return; }
  orgSelectedSet.clear();
  document.getElementById("singleStageRow").style.display = "none";
  document.getElementById("multiViewWrap").classList.remove("active");
  document.getElementById("organizeOverlay").classList.add("active");
  renderOrganizeGrid();
}

function closeOrganizeGrid(silent) {
  document.getElementById("organizeOverlay").classList.remove("active");
  const st = getDoc();
  if (st && !silent) { setViewMode(st.viewMode || "single", true); loadPage(st.currentPage); }
}

function renderOrganizeGrid() {
  const st = getDoc(); if (!st) return;
  const grid = document.getElementById("organizeGrid");
  const ver = Date.now();
  grid.innerHTML = st.info.pages.map(p => {
    const sel = orgSelectedSet.has(p.index);
    return `
      <div class="org-card ${sel ? 'selected' : ''}" draggable="true"
           onclick="toggleOrgSelect(${p.index})"
           ondragstart="onThumbDragStart(event, ${p.index})"
           ondragover="onThumbDragOver(event)"
           ondragleave="onThumbDragLeave(event)"
           ondrop="onThumbDrop(event, ${p.index})"
           ondragend="onThumbDragEnd()">
        <input type="checkbox" class="org-chk" ${sel ? 'checked' : ''} onclick="event.stopPropagation(); toggleOrgSelect(${p.index})">
        <img src="/api/doc/${st.info.doc_id}/page/${p.index}?dpi=75&v=${ver}" loading="lazy">
        <div style="font-size:12px;font-weight:800;margin-top:6px;">Trang ${p.index + 1}</div>
      </div>`;
  }).join("");
}

function toggleOrgSelect(idx) {
  if (orgSelectedSet.has(idx)) orgSelectedSet.delete(idx); else orgSelectedSet.add(idx);
  renderOrganizeGrid();
}
function orgSelectAll(flag) {
  const st = getDoc(); if (!st) return;
  orgSelectedSet.clear();
  if (flag) st.info.pages.forEach(p => orgSelectedSet.add(p.index));
  renderOrganizeGrid();
}
async function orgRotateSelected(angle) {
  const st = getDoc(); if (!st) return;
  const pages = orgSelectedSet.size ? Array.from(orgSelectedSet) : [st.currentPage];
  const r = await fetch(`/api/doc/${st.info.doc_id}/rotate_pages`, { method: "POST", headers: {"Content-Type":"application/json"}, body: JSON.stringify({ angle, pages }) });
  const d = await r.json();
  if (d.success) { st.info = d; markDocDirty(st); renderThumbnails(); renderOrganizeGrid(); showToast(`↻ Đã xoay ${pages.length} trang góc ${angle}°!`); }
}
async function orgExtractSelected() {
  const st = getDoc(); if (!st) return;
  const pages = Array.from(orgSelectedSet).sort((a,b) => a - b);
  if (!pages.length) { showToast("⚠️ Hãy tích chọn ít nhất 1 trang muốn trích xuất!"); return; }
  const r = await fetch(`/api/doc/${st.info.doc_id}/extract_pages`, { method: "POST", headers: {"Content-Type":"application/json"}, body: JSON.stringify({ pages }) });
  const d = await r.json();
  if (!d.success) { showToast("❌ " + d.error); return; }
  const a = document.createElement("a"); a.href = d.download_url; a.download = d.filename; a.click();
  showToast("✅ " + d.message);
}
async function orgDeleteSelected() {
  const st = getDoc(); if (!st) return;
  const pages = Array.from(orgSelectedSet);
  if (!pages.length) { showToast("⚠️ Hãy tích chọn ít nhất 1 trang muốn xóa!"); return; }
  if (!confirm(`Xóa vĩnh viễn ${pages.length} trang đã chọn khỏi tài liệu?`)) return;
  const r = await fetch(`/api/doc/${st.info.doc_id}/delete_pages_now`, { method: "POST", headers: {"Content-Type":"application/json"}, body: JSON.stringify({ pages }) });
  const d = await r.json();
  if (!d.success) { showToast("❌ " + d.error); return; }
  orgSelectedSet.clear(); st.info = d; markDocDirty(st); st.currentPage = Math.min(st.currentPage, st.info.page_count - 1);
  renderThumbnails(); renderOrganizeGrid(); showToast(`🗑️ Đã xóa ${pages.length} trang!`);
}

// ==================== THUMBNAILS (DRAG & DROP REORDER + INSERT) ====================
function renderThumbnails() {
  const st = getDoc(); if (!st) return;
  const box = document.getElementById("thumbsBox");
  const ver = Date.now(), total = st.info.pages.length;
  box.innerHTML = st.info.pages.map(p => `
    <div class="thumb-card ${p.index === st.currentPage ? 'active' : ''} ${st.deletedPages.has(p.index) ? 'deleted' : ''}"
         draggable="true" onclick="loadPage(${p.index})"
         ondragstart="onThumbDragStart(event, ${p.index})"
         ondragover="onThumbDragOver(event)"
         ondragleave="onThumbDragLeave(event)"
         ondrop="onThumbDrop(event, ${p.index})"
         ondragend="onThumbDragEnd()">
      <img src="/api/doc/${st.info.doc_id}/page/${p.index}?dpi=52&v=${ver}" loading="lazy">
      <div class="thumb-foot">
        <span class="thumb-lbl">⋮⋮ Tr.${p.index + 1}${st.deletedPages.has(p.index) ? ' (Xóa)' : ''}</span>
        <div class="thumb-acts" onclick="event.stopPropagation()">
          ${p.index > 0 ? `<button class="t-btn" title="Đẩy lên trên" onclick="movePageStep(${p.index}, -1)">▲</button>` : ""}
          ${p.index < total - 1 ? `<button class="t-btn" title="Đẩy xuống dưới" onclick="movePageStep(${p.index}, 1)">▼</button>` : ""}
          <button class="t-btn red" title="Chèn lên TRÊN trang ${p.index + 1}" onclick="openInsertPageModal(${p.index}, 'before')">⬆+</button>
          <button class="t-btn red" title="Chèn xuống DƯỚI trang ${p.index + 1}" onclick="openInsertPageModal(${p.index}, 'after')">⬇+</button>
        </div>
      </div>
    </div>`).join("");
}

function onThumbDragStart(e, idx) { dragThumbFrom = idx; e.dataTransfer.effectAllowed = "move"; e.currentTarget.classList.add("dragging"); }
function onThumbDragOver(e) {
  e.preventDefault();
  const r = e.currentTarget.getBoundingClientRect();
  const top = (e.clientY - r.top) < (r.height / 2);
  e.currentTarget.classList.toggle("drop-before", top);
  e.currentTarget.classList.toggle("drop-after", !top);
}
function onThumbDragLeave(e) { e.currentTarget.classList.remove("drop-before", "drop-after"); }
function onThumbDragEnd() { dragThumbFrom = -1; document.querySelectorAll(".thumb-card,.org-card").forEach(el => el.classList.remove("dragging", "drop-before", "drop-after")); }

async function onThumbsContainerDrop(e) {
  if (e.target.closest(".thumb-card")) return;
  e.preventDefault();
  if (e.dataTransfer.files && e.dataTransfer.files.length > 0 && dragThumbFrom === -1) {
    const st = getDoc(); if (!st) return;
    await executeInsertFiles(e.dataTransfer.files, Math.max(0, st.info.page_count - 1), "end", "a4");
  }
}

async function onThumbDrop(e, targetIdx) {
  e.preventDefault();
  const r = e.currentTarget.getBoundingClientRect();
  const dropBefore = (e.clientY - r.top) < (r.height / 2);
  e.currentTarget.classList.remove("drop-before", "drop-after");
  if (e.dataTransfer.files && e.dataTransfer.files.length > 0 && dragThumbFrom === -1) {
    await executeInsertFiles(e.dataTransfer.files, targetIdx, dropBefore ? "before" : "after", "a4");
    return;
  }
  const fromIdx = dragThumbFrom; dragThumbFrom = -1;
  if (fromIdx < 0 || fromIdx === targetIdx) return;
  const st = getDoc(); if (!st) return;
  const order = Array.from({ length: st.info.page_count }, (_, i) => i);
  const [moved] = order.splice(fromIdx, 1);
  let insertAt = order.indexOf(targetIdx);
  if (!dropBefore) insertAt += 1;
  order.splice(insertAt, 0, moved);
  await applyNewOrder(order, insertAt);
}

function moveCurPage(delta) { const st = getDoc(); if (st) movePageStep(st.currentPage, delta); }
async function movePageStep(idx, delta) {
  const st = getDoc(); if (!st) return;
  const tgt = idx + delta;
  if (tgt < 0 || tgt >= st.info.page_count) return;
  const order = Array.from({ length: st.info.page_count }, (_, i) => i);
  [order[idx], order[tgt]] = [order[tgt], order[idx]];
  await applyNewOrder(order, tgt);
}

async function applyNewOrder(order, focusIdx) {
  const st = getDoc(); if (!st) return;
  const r = await fetch(`/api/doc/${st.info.doc_id}/reorder_pages`, { method: "POST", headers: {"Content-Type":"application/json"}, body: JSON.stringify({ order }) });
  const d = await r.json();
  if (!d.success) { showToast("❌ " + d.error); return; }
  const nAnn = {}, nRed = {}, nDel = new Set();
  order.forEach((oldI, newI) => {
    if (st.annotations[oldI]) nAnn[newI] = st.annotations[oldI];
    if (st.redoStacks[oldI]) nRed[newI] = st.redoStacks[oldI];
    if (st.deletedPages.has(oldI)) nDel.add(newI);
  });
  st.annotations = nAnn; st.redoStacks = nRed; st.deletedPages = nDel; st.info = d; markDocDirty(st);
  renderThumbnails(); renderCommentsPanel();
  if (document.getElementById("organizeOverlay").classList.contains("active")) renderOrganizeGrid();
  else loadPage(Math.min(Math.max(0, focusIdx), st.info.page_count - 1));
  showToast("✅ Đã sắp xếp lại thứ tự trang!");
}

function shiftMetaOnInsert(st, insertAt, count) {
  const sh = o => { const out = {}; Object.keys(o).forEach(k => { const i = parseInt(k); out[i >= insertAt ? i + count : i] = o[k]; }); return out; };
  st.annotations = sh(st.annotations); st.redoStacks = sh(st.redoStacks);
  const nd = new Set(); st.deletedPages.forEach(i => nd.add(i >= insertAt ? i + count : i)); st.deletedPages = nd;
}

// ==================== BOOKMARKS, SEARCH, ATTACHMENTS, SIGNATURES, COMMENTS ====================
function renderBookmarksPane() {
  const st = getDoc(); if (!st) return;
  const box = document.getElementById("bookmarksBox");
  const toc = st.info.toc || [];
  if (!toc.length) { box.innerHTML = `<div style="font-size:12px;color:var(--text-muted);text-align:center;padding:24px 10px;">Chưa có dấu trang nào.<br>Nhấn <b>Ctrl+B</b> để thêm dấu trang.</div>`; return; }
  box.innerHTML = toc.map((it, idx) => `
    <div class="list-card" style="padding-left:${10 + (it[0]-1)*12}px;display:flex;align-items:center;justify-content:space-between;gap:6px;" onclick="loadPage(${Math.max(0, it[2]-1)})">
      <span style="font-weight:700;overflow:hidden;text-overflow:ellipsis;white-space:nowrap;">🔖 ${it[1]}</span>
      <span style="display:flex;align-items:center;gap:5px;flex-shrink:0;">
        <span style="font-size:11px;color:var(--text-muted);font-weight:700;">tr.${it[2]}</span>
        <button class="t-btn red" onclick="event.stopPropagation(); deleteBookmark(${idx})">✕</button>
      </span>
    </div>`).join("");
}
async function promptAddBookmark() {
  const st = getDoc(); if (!st) { showToast("⚠️ Hãy mở tệp PDF trước!"); return; }
  const title = prompt(`Tên Dấu trang cho Trang ${st.currentPage + 1}:`, `Mục trang ${st.currentPage + 1}`);
  if (!title || !title.trim()) return;
  const r = await fetch(`/api/doc/${st.info.doc_id}/bookmarks`, { method: "POST", headers: {"Content-Type":"application/json"}, body: JSON.stringify({ action: "add", title: title.trim(), page: st.currentPage + 1, level: 1 }) });
  const d = await r.json();
  if (d.success) { st.info = d; openNavTab("bookmarks"); renderBookmarksPane(); showToast("🔖 Đã thêm dấu trang!"); }
}
async function deleteBookmark(idx) {
  const st = getDoc(); if (!st) return;
  const r = await fetch(`/api/doc/${st.info.doc_id}/bookmarks`, { method: "POST", headers: {"Content-Type":"application/json"}, body: JSON.stringify({ action: "delete", index: idx }) });
  const d = await r.json();
  if (d.success) { st.info = d; renderBookmarksPane(); }
}

function focusSearchPane() { openNavTab("search"); setTimeout(() => document.getElementById("searchDocInput").focus(), 50); }
async function runDocSearch() {
  const st = getDoc(); if (!st) { showToast("⚠️ Hãy mở tệp PDF trước!"); return; }
  const q = document.getElementById("searchDocInput").value.trim();
  const ocr_scan = document.getElementById("searchOcrScan") ? document.getElementById("searchOcrScan").checked : true;
  const use_ai = document.getElementById("searchUseAi") ? document.getElementById("searchUseAi").checked : false;
  st.searchHighlights = {};
  if (!q) { document.getElementById("searchResultsBox").innerHTML = ""; document.getElementById("searchSummary").textContent = ""; redrawOverlay(); return; }
  document.getElementById("searchSummary").textContent = ocr_scan ? "⏳ Đang tìm kiếm (kể cả trang Scan / Ảnh chụp)..." : "⏳ Đang tìm kiếm...";
  const r = await fetch(`/api/doc/${st.info.doc_id}/search`, {
    method: "POST", headers: {"Content-Type":"application/json"},
    body: JSON.stringify({ query: q, ocr_scan, use_ai })
  });
  const d = await r.json();
  if (!d.success) { showToast("❌ " + d.error); document.getElementById("searchSummary").textContent = ""; return; }
  const ocrNote = d.ocr_pages > 0 ? ` • Đã quét OCR ${d.ocr_pages} trang scan` : "";
  document.getElementById("searchSummary").textContent = `Tìm thấy ${d.total_hits} vị trí trên ${d.matches.length} trang${ocrNote}`;
  const box = document.getElementById("searchResultsBox");
  if (!d.matches.length) { box.innerHTML = `<div style="font-size:12px;color:var(--text-muted);text-align:center;padding:20px;">Không tìm thấy "${q}".<br><span style="font-size:11px;">Mẹo: Bật thêm tùy chọn AI Gemini 3.8 nếu ảnh chụp bị mờ/nghiêng.</span></div>`; redrawOverlay(); return; }
  d.matches.forEach(m => { st.searchHighlights[m.page] = m.rects || []; });
  box.innerHTML = d.matches.map(m => `<div class="list-card" onclick="closeOrganizeGrid(true); loadPage(${m.page})"><div style="display:flex;justify-content:space-between;align-items:center;margin-bottom:3px;"><span style="font-weight:800;color:#60A5FA;">Trang ${m.page + 1} (${m.count} kết quả)</span>${m.via_ocr ? '<span style="font-size:10px;background:rgba(16,185,129,0.2);color:#34D399;padding:1px 5px;border-radius:4px;font-weight:800;">📷 OCR</span>' : ''}</div><div style="font-size:11.5px;color:var(--text-sub);">...${m.snippet.replace(/</g,'&lt;')}...</div></div>`).join("");
  closeOrganizeGrid(true); loadPage(d.matches[0].page);
}

function renderAttachmentsPane() {
  const st = getDoc(); if (!st) return;
  const box = document.getElementById("attachmentsBox");
  const atts = st.info.attachments || [];
  if (!atts.length) { box.innerHTML = `<div style="font-size:12px;color:var(--text-muted);text-align:center;padding:24px 10px;">Chưa có tệp đính kèm nhúng.</div>`; return; }
  box.innerHTML = atts.map(a => `
    <div class="list-card" style="display:flex;align-items:center;justify-content:space-between;gap:6px;">
      <div style="overflow:hidden;"><div style="font-weight:700;overflow:hidden;text-overflow:ellipsis;white-space:nowrap;">📎 ${a.filename}</div><div style="font-size:11px;color:var(--text-muted);">${(a.size/1024).toFixed(1)} KB</div></div>
      <div style="display:flex;gap:4px;"><a class="t-btn" href="/api/doc/${st.info.doc_id}/attachment/${encodeURIComponent(a.name)}" title="Tải về">⬇</a><button class="t-btn red" onclick="deleteAttachment('${encodeURIComponent(a.name)}')">✕</button></div>
    </div>`).join("");
}
function triggerAddAttachment() { if (!getDoc()) { showToast("⚠️ Hãy mở tệp PDF trước!"); return; } const inp = document.getElementById("addAttachmentInput"); inp.value = ""; inp.click(); }
async function handleAddAttachmentFile(input) {
  const st = getDoc(); if (!st || !input.files[0]) return;
  const fd = new FormData(); fd.append("action", "add"); fd.append("file", input.files[0]);
  const r = await fetch(`/api/doc/${st.info.doc_id}/attachments`, { method: "POST", body: fd });
  const d = await r.json();
  if (d.success) { st.info = d; openNavTab("attachments"); renderAttachmentsPane(); showToast("📎 Đã nhúng tệp đính kèm!"); }
}
async function deleteAttachment(encName) {
  const st = getDoc(); if (!st) return;
  const fd = new FormData(); fd.append("action", "delete"); fd.append("name", decodeURIComponent(encName));
  const r = await fetch(`/api/doc/${st.info.doc_id}/attachments`, { method: "POST", body: fd });
  const d = await r.json();
  if (d.success) { st.info = d; renderAttachmentsPane(); }
}

function updateSignedBanner() {
  const st = getDoc();
  const bn = document.getElementById("signedBanner");
  if (!st || !(st.info.signatures || []).length) { bn.classList.remove("open"); return; }
  const cnt = st.info.signatures.length;
  document.getElementById("signedBannerTxt").textContent = `🔏 Phát hiện ${cnt} Chữ ký số trong tài liệu — Bấm để Chỉnh sửa hoặc Xóa chữ ký số mà giữ nguyên 100% nội dung trang!`;
  bn.classList.add("open");
}

function renderSignaturesPane() {
  const st = getDoc(); if (!st) return;
  updateSignedBanner();
  const box = document.getElementById("signaturesBox");
  const sigs = st.info.signatures || [];
  if (!sigs.length) { box.innerHTML = `<div style="font-size:12px;color:var(--text-muted);text-align:center;padding:24px 10px;">Không phát hiện trường chữ ký số (CA/Token) trong tệp.<br><br>Dùng nút <b>✒️ Chèn chữ ký</b> phía trên để ký tay hoặc chèn con dấu.</div>`; return; }
  box.innerHTML = sigs.map(s => `
    <div class="list-card" onclick="loadPage(${Math.max(0, s.page - 1)})">
      <div style="display:flex;align-items:center;justify-content:space-between;gap:6px;">
        <span style="font-weight:800;color:${s.signed ? '#10B981' : '#F59E0B'};">${s.signed ? '🔏 Chữ ký số' : '⏳ Ô ký trống'} — Tr.${s.page}</span>
        <button class="t-btn red" title="Xóa chữ ký số này (giữ nguyên nội dung trang)" onclick="event.stopPropagation(); deleteSingleSignature('${encodeURIComponent(s.name)}', ${s.page})">🗑️</button>
      </div>
      <div style="font-size:11.5px;margin-top:3px;word-break:break-word;">${s.name}</div>
    </div>`).join("");
}

function renderCommentsPanel() {
  const st = getDoc(), box = document.getElementById("commentsListBox");
  if (!st) { box.innerHTML = ""; document.getElementById("commentsCount").textContent = "0"; return; }
  const names = {
    note: "🗒️ Ghi chú", highlight: "🖍️ Tô sáng", underline: "Gạch chân", strike: "Gạch ngang",
    text: "✏️ Văn bản", eraser: "🧹 Cục tẩy đồng màu giấy", whiteout: "🧽 Che khung trắng", stamp: "📌 Dấu hành chính", signature: "✒️ Chữ ký",
    image: "🖼️ Hình ảnh", draw: "✏️ Vẽ tay", rect_shape: "⬜ Hình chữ nhật", oval_shape: "⭕ Hình tròn",
    line_shape: "╱ Đường thẳng", arrow_shape: "↗ Mũi tên", link: "🔗 Liên kết",
    form_text: "▭ Ô nhập liệu (Form)", form_checkbox: "☑ Ô kiểm (Form)"
  };
  const all = [];
  Object.keys(st.annotations).sort((a,b) => parseInt(a) - parseInt(b)).forEach(pStr => {
    const pIdx = parseInt(pStr);
    (st.annotations[pIdx] || []).forEach((ann, aIdx) => all.push({ pIdx, aIdx, ann }));
  });
  document.getElementById("commentsCount").textContent = String(all.length);
  if (!all.length) { box.innerHTML = `<div style="font-size:12px;color:var(--text-muted);text-align:center;padding:24px 10px;">Chưa có nhận xét hoặc đối tượng chưa lưu.</div>`; return; }
  box.innerHTML = all.map(it => `
    <div class="list-card" onclick="closeOrganizeGrid(true); setViewMode('single', true); loadPage(${it.pIdx}); selectedAnnIdx=${it.aIdx}; redrawOverlay();">
      <div style="display:flex;justify-content:space-between;align-items:center;">
        <span style="font-weight:800;color:#60A5FA;">${names[it.ann.type] || it.ann.type}</span>
        <span style="display:flex;align-items:center;gap:5px;"><span style="font-size:11px;color:var(--text-muted);">Tr.${it.pIdx+1}</span>
          <button class="t-btn red" onclick="event.stopPropagation(); removeSpecificAnn(${it.pIdx}, ${it.aIdx})">✕</button></span>
      </div>
      ${it.ann.text ? `<div style="font-size:11.5px;color:var(--text-sub);margin-top:3px;">${it.ann.text.slice(0,75).replace(/</g,'&lt;')}</div>` : ""}
      ${it.ann.field_name ? `<div style="font-size:11px;color:#10B981;margin-top:2px;">Trường: ${it.ann.field_name}</div>` : ""}
    </div>`).join("");
}
function removeSpecificAnn(pIdx, aIdx) { const st = getDoc(); if (!st || !st.annotations[pIdx]) return; st.annotations[pIdx].splice(aIdx, 1); selectedAnnIdx = -1; renderCommentsPanel(); redrawOverlay(); }
function clearAllAnnotationsConfirm() { const st = getDoc(); if (!st || !confirm("Xóa toàn bộ nhận xét, chữ và biểu mẫu chưa lưu?")) return; st.annotations = {}; st.redoStacks = {}; selectedAnnIdx = -1; renderCommentsPanel(); redrawOverlay(); showToast("🧹 Đã xóa toàn bộ nhận xét chưa lưu."); }

// ==================== VIEW MODES, LOAD PAGE & ZOOM ====================
function setViewMode(mode, silent) {
  const st = getDoc(); if (!st) return;
  st.viewMode = mode;
  closeOrganizeGrid(true);
  ["single", "continuous", "two"].forEach(m => document.getElementById("vm_" + m).classList.toggle("active", m === mode));
  const sRow = document.getElementById("singleStageRow"), mWrap = document.getElementById("multiViewWrap");
  if (mode === "single") { sRow.style.display = "flex"; mWrap.classList.remove("active", "two-col"); loadPage(st.currentPage); }
  else {
    sRow.style.display = "none"; mWrap.classList.add("active"); mWrap.classList.toggle("two-col", mode === "two");
    renderMultiPageView();
    if (!silent) showToast(mode === "two" ? "📖 Đang xem 2 trang song song" : "📜 Đang xem cuộn liên tục");
  }
}

function openPageFromMultiView(pageIdx) {
  const st = getDoc(); if (!st) return;
  st.currentPage = Math.max(0, Math.min(st.info.page_count - 1, Number(pageIdx) || 0));
  setViewMode("single", true);
}

function renderMultiPageView() {
  const st = getDoc(); if (!st) return;
  const wrap = document.getElementById("multiViewWrap"), rev = st.renderRev || 1, sf = st.viewMode === "two" ? 0.92 : 1.28;
  wrap.innerHTML = st.info.pages.map(p => {
    const wPx = Math.max(180, Math.round((p.width_pt || 595) * sf * st.zoom));
    const hPx = Math.max(220, Math.round((p.height_pt || 842) * sf * st.zoom));
    const url = `/api/doc/${st.info.doc_id}/page/${p.index}?dpi=125&r=${rev}`;
    return `<div class="mv-page ${p.index===st.currentPage?'active':''}" onclick="openPageFromMultiView(${p.index})"><img src="${url}" style="width:${wPx}px;min-height:${hPx}px;background:#FFFFFF;" onerror="if(!this.dataset.rt){this.dataset.rt='1';this.src='${url}&retry='+Date.now();}"><div class="mv-lbl">Trang ${p.index+1} / ${st.info.page_count} (Nhấp để chỉnh sửa)</div></div>`;
  }).join("");
}

function updatePlacementBarText() {
  const st = getDoc();
  if (!st || !tokenSignDraft || !tokenSignDraft.placing) return;
  const barTxt = document.getElementById("tokenSignBarTxt");
  if (!barTxt) return;
  if (tokenSignDraft.kind === "hand") {
    barTxt.innerHTML = `✒️ <b>Chọn vị trí Ký tay / Con dấu</b> — Kéo thả khung chữ ký &amp; kéo 8 chấm xanh chỉnh to nhỏ, chuyển trang tùy ý rồi bấm <b>✓ Áp dụng vị trí</b> (Trang ${st.currentPage + 1}/${st.info.page_count})`;
  } else {
    barTxt.innerHTML = `🔐 <b>Chọn vị trí Ký số (${tokenSignDraft.signer_cn || "USB Token"})</b> — Kéo thả khung chữ ký &amp; kéo 8 chấm xanh chỉnh to nhỏ rồi bấm <b>✓ Áp dụng vị trí</b> (Trang ${st.currentPage + 1}/${st.info.page_count})`;
  }
}

function loadPage(pageIdx, keepSel) {
  const st = getDoc(); if (!st || !st.info || !st.info.pages || !st.info.pages.length) return;
  pageIdx = Math.max(0, Math.min(st.info.page_count - 1, Number(pageIdx) || 0));
  st.currentPage = pageIdx;
  if (!keepSel) selectedAnnIdx = -1;
  document.getElementById("pageJumpInput").value = pageIdx + 1;
  document.getElementById("pageJumpInput").max = st.info.page_count;
  document.getElementById("totalPagesLbl").textContent = "/ " + st.info.page_count;
  document.querySelectorAll(".thumb-card").forEach((el, i) => el.classList.toggle("active", i === pageIdx));
  const pInfo = st.info.pages[pageIdx] || st.info.pages[0];
  document.getElementById("sbDocInfo").textContent = `${st.info.filename}  •  Trang ${pageIdx+1}/${st.info.page_count}  •  ${pInfo.width_mm} × ${pInfo.height_mm} mm  •  ${st.info.size_kb} KB`;
  if (st.viewMode !== "single") { renderMultiPageView(); return; }
  document.getElementById("singleStageRow").style.display = "flex";
  const img = document.getElementById("editorPageImg");
  const baseW = Math.max(220, Math.round((pInfo.width_pt || 595) * 1.35 * st.zoom));
  const baseH = Math.max(220, Math.round((pInfo.height_pt || 842) * 1.35 * st.zoom));
  img.style.width = baseW + "px";
  img.dataset.expectW = String(baseW);
  img.dataset.expectH = String(baseH);
  const targetUrl = `/api/doc/${st.info.doc_id}/page/${pageIdx}?dpi=150&r=${st.renderRev || 1}`;
  let retried = false;
  img.onload = () => {
    syncOverlaySize();
    capturePageForPaperSampling();
    redrawOverlay();
  };
  img.onerror = () => {
    if (!retried) {
      retried = true;
      setTimeout(() => {
        img.src = `/api/doc/${st.info.doc_id}/page/${pageIdx}?dpi=150&r=${(st.renderRev || 1)}&retry=${Date.now()}`;
      }, 220);
    } else {
      syncOverlaySize();
      redrawOverlay();
      showToast("⚠️ Không tải được ảnh trang " + (pageIdx + 1) + " — hãy thử Hoàn tác (Ctrl+Z) hoặc mở lại tệp.");
    }
  };
  redrawOverlay();
  img.src = targetUrl;
  if (img.complete && img.naturalWidth > 0) {
    syncOverlaySize();
    capturePageForPaperSampling();
    redrawOverlay();
  }
  if (compareDoc) {
    const cImg = document.getElementById("comparePageImg");
    cImg.style.width = baseW + "px";
    cImg.src = `/api/doc/${compareDoc.doc_id}/page/${Math.min(pageIdx, compareDoc.page_count - 1)}?dpi=150&t=${Date.now()}`;
  }
  updatePlacementBarText();
  prefetchAdjacentPages(st, pageIdx);
}

function prefetchAdjacentPages(st, pageIdx) {
  if (!st || !st.info) return;
  const rev = st.renderRev || 1;
  [pageIdx + 1, pageIdx - 1].forEach(ni => {
    if (ni >= 0 && ni < st.info.page_count) {
      const pre = new Image();
      pre.src = `/api/doc/${st.info.doc_id}/page/${ni}?dpi=150&r=${rev}`;
    }
  });
}

// Cuộn chuột xuống hết trang tự động nhảy sang trang tiếp theo (và cuộn lên đầu trang về trang trước) ở BẤT KỲ công cụ nào!
let _wheelEdgeAcc = 0, _wheelLastFlip = 0;
stageWrap.addEventListener("wheel", e => {
  const st = getDoc();
  if (!st || document.getElementById("organizeOverlay").classList.contains("active")) return;
  if (e.ctrlKey) {
    e.preventDefault();
    changeZoom(e.deltaY < 0 ? 0.12 : -0.12);
    return;
  }
  if (st.viewMode !== "single" || st.info.page_count <= 1) return;
  const now = Date.now();
  if (now - _wheelLastFlip < 340) return;
  const atBottom = (stageWrap.scrollTop + stageWrap.clientHeight) >= (stageWrap.scrollHeight - 4);
  const atTop = stageWrap.scrollTop <= 2;

  if (e.deltaY > 0 && atBottom && st.currentPage < st.info.page_count - 1) {
    _wheelEdgeAcc += Math.abs(e.deltaY);
    if (_wheelEdgeAcc >= 90) {
      e.preventDefault();
      _wheelEdgeAcc = 0;
      _wheelLastFlip = now;
      loadPage(st.currentPage + 1);
      stageWrap.scrollTop = 0;
    }
  } else if (e.deltaY < 0 && atTop && st.currentPage > 0) {
    _wheelEdgeAcc += Math.abs(e.deltaY);
    if (_wheelEdgeAcc >= 90) {
      e.preventDefault();
      _wheelEdgeAcc = 0;
      _wheelLastFlip = now;
      loadPage(st.currentPage - 1);
      setTimeout(() => { stageWrap.scrollTop = stageWrap.scrollHeight; }, 45);
    }
  } else {
    _wheelEdgeAcc = 0;
  }
}, { passive: false });

function stepPage(d) { const st = getDoc(); if (st) loadPage(st.currentPage + d); }
function jumpPage(v) { const n = parseInt(v); if (!isNaN(n)) loadPage(n - 1); }
function syncOverlaySize() {
  const img = document.getElementById("editorPageImg"), cv = document.getElementById("overlayCanvas");
  if (!img || !cv) return;
  const r = img.getBoundingClientRect();
  const w = Math.round(img.clientWidth || r.width || parseInt(img.dataset.expectW || "0", 10) || 0);
  const h = Math.round(img.clientHeight || r.height || parseInt(img.dataset.expectH || "0", 10) || 0);
  if (w > 4 && h > 4) {
    if (cv.width !== w) cv.width = w;
    if (cv.height !== h) cv.height = h;
  }
}
function setZoomValue(val) { const st = getDoc(); if (!st) return; st.zoom = Math.min(2.4, Math.max(0.4, +val.toFixed(2))); syncZoomSelect(st.zoom); loadPage(st.currentPage); }
function changeZoom(d) { const st = getDoc(); if (st) setZoomValue(st.zoom + d); }
function fitZoom(kind) {
  const st = getDoc(); if (!st) return;
  const stage = document.getElementById("stageWrap"), p = st.info.pages[st.currentPage];
  const bw = p.width_pt * 1.35, bh = p.height_pt * 1.35;
  setZoomValue(kind === "width" ? (stage.clientWidth - 70) / bw : Math.min((stage.clientWidth - 70) / bw, (stage.clientHeight - 55) / bh));
}
function syncZoomSelect(z) {
  const sel = document.getElementById("zoomSelect"), pct = Math.round(z * 100) + "%";
  let ok = false;
  Array.from(sel.options).forEach(o => { if (Math.abs(parseFloat(o.value) - z) < 0.04) { sel.value = o.value; ok = true; } });
  if (!ok) {
    let c = sel.querySelector("option[data-c]");
    if (!c) { c = document.createElement("option"); c.setAttribute("data-c", "1"); sel.appendChild(c); }
    c.value = String(z); c.textContent = pct; sel.value = String(z);
  }
}

// ==================== CÔNG CỤ VẼ, BIỂU MẪU, BÔI ĐEN MẬT & ĐIỀN NHANH ====================
function setTool(tool, keepSelection) {
  const st = getDoc();
  closeOrganizeGrid(true);
  if (tool !== "text") cancelInlineText();
  if (tool !== "dewarp_4pt") cancelDewarp4pt(true);
  if (st && st.viewMode !== "single" && tool !== "pan") setViewMode("single", true);
  activeTool = tool;
  if (tool !== "quick_mark") quickMarkState = null;
  if (!keepSelection) selectedAnnIdx = -1;
  document.querySelectorAll("[id^='btnTool_']").forEach(b => b.classList.remove("active"));
  const b = document.getElementById("btnTool_" + tool); if (b) b.classList.add("active");
  document.getElementById("stageWrap").classList.toggle("pan-mode", tool === "pan");
  document.getElementById("eraserPropGroup").classList.toggle("show", tool === "eraser");
  // Gán Con trỏ chuột SVG trực quan riêng cho từng công cụ!
  document.getElementById("overlayCanvas").style.cursor = TOOL_CURSORS[tool] || "crosshair";
  const hints = {
    select: "🖱️ Nhấp chọn kéo thả • Nhấp đúp chữ để sửa Font/Cỡ/B/I/U • Ctrl+C/X/V sao chép/dán",
    pan: "✋ Nhấn giữ chuột kéo cuộn trang",
    text: "✏️ Nhấp vào bất kỳ vị trí nào để mở khung gõ chữ có thanh chỉnh Font, Cỡ, B, I, U riêng (Ctrl+E)",
    eraser: "🧹 CỤC TẨY ĐỒNG MÀU GIẤY (Ctrl+R): Bôi trực tiếp lên vết mực để làm sạch đồng màu tờ giấy • Phím [ / ] chỉnh cỡ tẩy",
    whiteout: "🧽 Kéo khung hình chữ nhật che trắng nội dung (Ctrl+Shift+E)",
    redact: "⬛ BÔI ĐEN BẢO MẬT (Ctrl+Shift+X): Kéo khung để xóa vĩnh viễn dữ liệu nhạy cảm",
    highlight: "🖍️ Bút dạ quang (Ctrl+H): Kéo qua dòng chữ để Tô sáng",
    underline: "Bút gạch chân (Ctrl+U): Kéo ngang dưới dòng chữ",
    strike: "Bút gạch ngang (Ctrl+T): Kéo ngang qua dòng chữ cần gạch bỏ",
    note: "🗒️ Ghi chú (Ctrl+M): Nhấp vào trang để gắn Sticky Note",
    draw: "🖊️ Bút vẽ (Ctrl+G): Kéo chuột để vẽ tự do hoặc hình học",
    link: "🔗 Liên kết (Ctrl+L): Kéo khung chèn URL hoặc nhảy trang",
    crop: "✂️ Cắt trang (Ctrl+Shift+C): Kéo khung vùng muốn giữ lại",
    snap_img: "📸 Kéo khung để chụp ảnh PNG vùng chọn",
    snap_ocr: "📷 Kéo khung vùng bất kỳ để chụp & đọc chữ OCR ngay",
    dewarp_4pt: "📐 Nhấp lần lượt 4 góc của tờ giấy (Trên-Trái → Trên-Phải → Dưới-Phải → Dưới-Trái) để nắn phẳng",
    form_text: "▭ Kéo khung để vẽ Ô nhập văn bản tương tác (AcroForm Textbox)",
    form_checkbox: "☑ Nhấp vào trang để đặt Ô kiểm chọn tương tác (AcroForm Checkbox)",
    quick_mark: "✍️ Nhấp trực tiếp lên trang để điền nhanh ký hiệu / ngày tháng"
  };
  document.getElementById("toolHintBar").textContent = hints[tool] || "";
  redrawOverlay();
}

function togglePropUnderline() { propUnderline = !propUnderline; document.getElementById("propUnderlineBtn").classList.toggle("active", propUnderline); applyStyleToSelectedText(); }

function applyStyleToSelectedText() {
  const anns = getPageAnns();
  if (selectedAnnIdx >= 0 && anns[selectedAnnIdx] && anns[selectedAnnIdx].type === "text") {
    const a = anns[selectedAnnIdx];
    a.fontFamily = document.getElementById("propFontFamily").value;
    a.fontSize = parseInt(document.getElementById("propFontSize").value || 14);
    a.color = document.getElementById("propColor").value;
    a.bold = propBold; a.italic = propItalic; a.underline = propUnderline;
    markDocDirty(); redrawOverlay();
  }
}

// ==================== KHUNG SOẠN THẢO CHỮ NỔI TRỰC TIẾP TRÊN TRANG ====================
function openInlineTextEditor(nx, ny, editIdx) {
  if (activeDocId && docs[activeDocId]) { docs[activeDocId].isDirty = true; _syncDirtyStateToBackend(false); }
  const st = getDoc(); if (!st) return;
  const box = document.getElementById("inlineTextBox");
  const cv = document.getElementById("overlayCanvas");
  const anns = getPageAnns();
  let init = {
    text: "", fontFamily: document.getElementById("propFontFamily").value,
    fontSize: parseInt(document.getElementById("propFontSize").value || 14),
    color: document.getElementById("propColor").value,
    bold: propBold, italic: propItalic, underline: propUnderline
  };
  if (typeof editIdx === "number" && editIdx >= 0 && anns[editIdx]) {
    const a = anns[editIdx];
    init = {
      text: a.text || "", fontFamily: a.fontFamily || "Times New Roman",
      fontSize: a.fontSize || 14, color: a.color || "#111827",
      bold: !!a.bold, italic: !!a.italic, underline: !!a.underline
    };
    nx = a.x; ny = a.y;
  }
  inlineTextState = { nx, ny, editIdx: (typeof editIdx === "number" ? editIdx : -1), bold: init.bold, italic: init.italic, underline: init.underline };
  document.getElementById("iteFont").value = init.fontFamily;
  const szSel = document.getElementById("iteSize");
  if (!Array.from(szSel.options).some(o => parseInt(o.value) === init.fontSize)) {
    const opt = document.createElement("option"); opt.value = String(init.fontSize); opt.textContent = String(init.fontSize); szSel.appendChild(opt);
  }
  szSel.value = String(init.fontSize);
  document.getElementById("iteColor").value = init.color;
  document.getElementById("iteBold").classList.toggle("active", init.bold);
  document.getElementById("iteItalic").classList.toggle("active", init.italic);
  document.getElementById("iteUnderline").classList.toggle("active", init.underline);
  const ta = document.getElementById("iteInput");
  ta.value = init.text;

  // Định vị gọn gàng không tràn ra khỏi mép phải/trên của trang
  const leftPx = Math.min(Math.max(6, Math.round(nx * cv.width)), Math.max(6, cv.width - 300));
  const topPx = Math.max(4, Math.round(ny * cv.height) - 42);
  box.style.left = leftPx + "px";
  box.style.top = topPx + "px";
  box.classList.add("open");
  syncInlineTextStyle();
  setTimeout(() => { ta.focus(); ta.setSelectionRange(ta.value.length, ta.value.length); }, 25);
}

function toggleIteFlag(flag) {
  if (!inlineTextState) return;
  inlineTextState[flag] = !inlineTextState[flag];
  document.getElementById("ite" + flag.charAt(0).toUpperCase() + flag.slice(1)).classList.toggle("active", inlineTextState[flag]);
  syncInlineTextStyle();
}

function stepInlineFontSize(delta) {
  const sel = document.getElementById("iteSize");
  const cur = Math.max(8, Math.min(72, parseInt(sel.value || 14) + delta));
  if (!Array.from(sel.options).some(o => parseInt(o.value) === cur)) {
    const opt = document.createElement("option"); opt.value = String(cur); opt.textContent = String(cur); sel.appendChild(opt);
  }
  sel.value = String(cur);
  syncInlineTextStyle();
}

function syncInlineTextStyle() {
  if (!inlineTextState) return;
  const st = getDoc(); const zoom = st ? st.zoom : 1.0;
  const ta = document.getElementById("iteInput");
  const fam = document.getElementById("iteFont").value;
  const sz = parseInt(document.getElementById("iteSize").value || 14);
  const col = document.getElementById("iteColor").value;
  ta.style.fontFamily = `"${fam}", "Segoe UI", Arial, sans-serif`;
  ta.style.fontSize = Math.round(sz * 1.35 * zoom) + "px";
  ta.style.fontWeight = inlineTextState.bold ? "700" : "400";
  ta.style.fontStyle = inlineTextState.italic ? "italic" : "normal";
  ta.style.textDecoration = inlineTextState.underline ? "underline" : "none";
  ta.style.color = col;
}

function commitInlineText() {
  if (!inlineTextState) return;
  const txt = document.getElementById("iteInput").value;
  const fam = document.getElementById("iteFont").value;
  const sz = parseInt(document.getElementById("iteSize").value || 14);
  const col = document.getElementById("iteColor").value;
  // Đồng bộ lựa chọn vào thanh thuộc tính để lần gõ tiếp theo nhớ sẵn
  document.getElementById("propFontFamily").value = fam;
  if (Array.from(document.getElementById("propFontSize").options).some(o => parseInt(o.value) === sz)) document.getElementById("propFontSize").value = String(sz);
  document.getElementById("propColor").value = col;
  propBold = inlineTextState.bold; propItalic = inlineTextState.italic; propUnderline = inlineTextState.underline;
  document.getElementById("propBoldBtn").classList.toggle("active", propBold);
  document.getElementById("propItalicBtn").classList.toggle("active", propItalic);
  document.getElementById("propUnderlineBtn").classList.toggle("active", propUnderline);

  if (txt && txt.trim()) {
    const anns = getPageAnns();
    const obj = {
      type: "text", x: inlineTextState.nx, y: inlineTextState.ny, text: txt,
      fontFamily: fam, fontSize: sz, color: col,
      bold: inlineTextState.bold, italic: inlineTextState.italic, underline: inlineTextState.underline
    };
    if (inlineTextState.editIdx >= 0 && anns[inlineTextState.editIdx]) {
      anns[inlineTextState.editIdx] = obj;
      selectedAnnIdx = inlineTextState.editIdx;
    } else {
      anns.push(obj);
      getPageRedo().length = 0;
      selectedAnnIdx = anns.length - 1;
    }
    markDocDirty(); renderCommentsPanel();
  }
  cancelInlineText();
  setTool("select");
}

function cancelInlineText() {
  inlineTextState = null;
  const box = document.getElementById("inlineTextBox");
  if (box) box.classList.remove("open");
}

async function inpaintEraserStrokesNow() {
  const st = getDoc(); if (!st) return;
  const anns = getPageAnns();
  const eraserStrokes = anns.filter(a => a.type === "eraser");
  if (!eraserStrokes.length) { showToast("⚠️ Hãy dùng Cục tẩy (Ctrl+R) bôi lên vết mực cần làm sạch trước!"); return; }
  showToast("✨ Đang dùng OpenCV tái tạo vân giấy mượt mà cho các vết mực đã tẩy...");
  const r = await fetch(`/api/doc/${st.info.doc_id}/inpaint_erase`, {
    method: "POST", headers: {"Content-Type":"application/json"},
    body: JSON.stringify({ page_idx: st.currentPage, strokes: eraserStrokes })
  });
  const d = await r.json();
  if (!d.success) { showToast("❌ " + d.error); return; }
  st.annotations[st.currentPage] = anns.filter(a => a.type !== "eraser");
  st.info = d; markDocDirty(st); renderThumbnails(); renderCommentsPanel(); loadPage(st.currentPage);
  showToast("✅ " + d.message);
}

function setQuickMark(symbol, color) {
  if (!getDoc()) { showToast("⚠️ Hãy mở tệp PDF trước!"); return; }
  quickMarkState = { text: symbol, color: color || "#111827", fontSize: 18, bold: true };
  setTool("quick_mark");
  showToast(`✍️ Nhấp vào vị trí trên trang để đóng ký hiệu "${symbol}"!`);
}
function setQuickDate() {
  if (!getDoc()) { showToast("⚠️ Hãy mở tệp PDF trước!"); return; }
  const today = new Date().toLocaleDateString("vi-VN");
  quickMarkState = { text: today, color: "#1D4ED8", fontSize: 13, bold: false };
  setTool("quick_mark");
  showToast(`📅 Nhấp vào trang để điền nhanh ngày "${today}"!`);
}

function togglePropBold() { propBold = !propBold; document.getElementById("propBoldBtn").classList.toggle("active", propBold); applyStyleToSelectedText(); }
function togglePropItalic() { propItalic = !propItalic; document.getElementById("propItalicBtn").classList.toggle("active", propItalic); applyStyleToSelectedText(); }

function getPageAnns() { const st = getDoc(); if (!st) return []; if (!st.annotations[st.currentPage]) st.annotations[st.currentPage] = []; return st.annotations[st.currentPage]; }
function getPageRedo() { const st = getDoc(); if (!st) return []; if (!st.redoStacks[st.currentPage]) st.redoStacks[st.currentPage] = []; return st.redoStacks[st.currentPage]; }

function redrawOverlay() {
  const st = getDoc(); if (!st) return;
  const cv = document.getElementById("overlayCanvas");
  if (!cv) return;
  if (cv.width < 4 || cv.height < 4) syncOverlaySize();
  const W = cv.width, H = cv.height;
  if (W < 4 || H < 4) return;
  const ctx = cv.getContext("2d");
  ctx.clearRect(0, 0, W, H);

  const shRects = st.searchHighlights[st.currentPage] || [];
  if (shRects.length) {
    ctx.save(); ctx.fillStyle = "rgba(249,115,22,0.34)"; ctx.strokeStyle = "#EA580C"; ctx.lineWidth = 1.5;
    shRects.forEach(r => { ctx.fillRect(r.x*W, r.y*H, r.w*W, r.h*H); ctx.strokeRect(r.x*W, r.y*H, r.w*W, r.h*H); });
    ctx.restore();
  }

  getPageAnns().forEach((a, idx) => {
    ctx.save();
    try {
    if (a.type === "whiteout") {
      ctx.fillStyle = "#FFFFFF"; ctx.fillRect(a.x*W, a.y*H, a.w*W, a.h*H);
      ctx.strokeStyle = "#CBD5E1"; ctx.setLineDash([4,3]); ctx.strokeRect(a.x*W, a.y*H, a.w*W, a.h*H);
    } else if (a.type === "highlight") {
      ctx.fillStyle = a.color||"#facc15"; ctx.globalAlpha = 0.36; ctx.fillRect(a.x*W, a.y*H, a.w*W, a.h*H);
    } else if (a.type === "underline") {
      ctx.strokeStyle = a.color||"#1D4ED8"; ctx.lineWidth = 2.2; ctx.beginPath(); ctx.moveTo(a.x*W, (a.y+a.h)*H); ctx.lineTo((a.x+a.w)*W, (a.y+a.h)*H); ctx.stroke();
    } else if (a.type === "strike") {
      ctx.strokeStyle = a.color||"#DC2626"; ctx.lineWidth = 2.2; ctx.beginPath(); ctx.moveTo(a.x*W, (a.y+a.h/2)*H); ctx.lineTo((a.x+a.w)*W, (a.y+a.h/2)*H); ctx.stroke();
    } else if (a.type === "link") {
      ctx.fillStyle = "rgba(29,78,216,0.12)"; ctx.fillRect(a.x*W, a.y*H, a.w*W, a.h*H);
      ctx.strokeStyle = "#1D4ED8"; ctx.setLineDash([4,2]); ctx.lineWidth = 1.5; ctx.strokeRect(a.x*W, a.y*H, a.w*W, a.h*H);
    } else if (a.type === "form_text") {
      ctx.fillStyle = "rgba(219,234,254,0.65)"; ctx.fillRect(a.x*W, a.y*H, a.w*W, a.h*H);
      ctx.strokeStyle = "#1D4ED8"; ctx.lineWidth = 1.6; ctx.strokeRect(a.x*W, a.y*H, a.w*W, a.h*H);
      ctx.fillStyle = "#1E3A8A"; ctx.font = "600 11px Segoe UI"; ctx.textBaseline = "middle";
      ctx.fillText(a.field_name || "Ô nhập liệu", a.x*W + 6, (a.y + a.h/2)*H);
    } else if (a.type === "form_checkbox") {
      ctx.fillStyle = "rgba(219,234,254,0.8)"; ctx.fillRect(a.x*W, a.y*H, a.w*W, a.h*H);
      ctx.strokeStyle = "#1D4ED8"; ctx.lineWidth = 1.8; ctx.strokeRect(a.x*W, a.y*H, a.w*W, a.h*H);
      ctx.fillStyle = "#1D4ED8"; ctx.font = "900 13px Segoe UI"; ctx.textBaseline = "middle";
      ctx.fillText("✓", a.x*W + 4, (a.y + a.h/2)*H);
    } else if (a.type === "rect_shape") {
      ctx.strokeStyle = a.color||"#DC2626"; ctx.lineWidth = (a.width||2.4)*st.zoom; ctx.strokeRect(a.x*W, a.y*H, a.w*W, a.h*H);
    } else if (a.type === "oval_shape") {
      ctx.strokeStyle = a.color||"#DC2626"; ctx.lineWidth = (a.width||2.4)*st.zoom;
      ctx.beginPath(); ctx.ellipse((a.x+a.w/2)*W, (a.y+a.h/2)*H, Math.abs(a.w*W/2), Math.abs(a.h*H/2), 0, 0, Math.PI*2); ctx.stroke();
    } else if (a.type === "line_shape" || a.type === "arrow_shape") {
      ctx.strokeStyle = a.color||"#DC2626"; ctx.lineWidth = (a.width||2.4)*st.zoom; ctx.lineCap = "round";
      const x1=a.x1*W, y1=a.y1*H, x2=a.x2*W, y2=a.y2*H;
      ctx.beginPath(); ctx.moveTo(x1,y1); ctx.lineTo(x2,y2); ctx.stroke();
      if (a.type === "arrow_shape") {
        const ang = Math.atan2(y2-y1, x2-x1), hl = 13*st.zoom;
        ctx.beginPath(); ctx.moveTo(x2,y2); ctx.lineTo(x2-hl*Math.cos(ang-0.45), y2-hl*Math.sin(ang-0.45));
        ctx.moveTo(x2,y2); ctx.lineTo(x2-hl*Math.cos(ang+0.45), y2-hl*Math.sin(ang+0.45)); ctx.stroke();
      }
    } else if (a.type === "note") {
      ctx.fillStyle = "#FEF08A"; ctx.strokeStyle = "#CA8A04"; ctx.lineWidth = 1.6;
      ctx.fillRect(a.x*W, a.y*H, 28, 28); ctx.strokeRect(a.x*W, a.y*H, 28, 28);
      ctx.fillStyle = "#854D0E"; ctx.font = "bold 15px Segoe UI"; ctx.fillText("📝", a.x*W+4, a.y*H+20);
      a.w = 28/W; a.h = 28/H;
    } else if (a.type === "stamp") {
      const sx=a.x*W, sy=a.y*H, sw=a.w*W, sh=a.h*H;
      ctx.fillStyle = a.color||"#DC2626"; ctx.globalAlpha = 0.08; ctx.fillRect(sx,sy,sw,sh);
      ctx.globalAlpha = 1; ctx.strokeStyle = a.color||"#DC2626"; ctx.lineWidth = 2.6; ctx.strokeRect(sx,sy,sw,sh);
      ctx.lineWidth = 1; ctx.strokeRect(sx+3,sy+3,sw-6,sh-6);
      ctx.fillStyle = a.color||"#DC2626"; const fs = Math.max(11, Math.min(22, sh*0.36));
      ctx.font = `900 ${fs}px Segoe UI, Arial`; ctx.textBaseline = "middle";
      ctx.fillText(a.text, sx+10, sy+sh*(a.sub?0.38:0.52));
      if (a.sub) { ctx.font = `600 ${Math.max(9, fs*0.62)}px Segoe UI, Arial`; ctx.fillText(a.sub, sx+10, sy+sh*0.74); }
    } else if (a.type === "eraser" && a.points && a.points.length >= 1) {
      const rad = Math.max(4, (a.radiusNorm || 0.014) * W);
      ctx.strokeStyle = a.paperColor || "#FFFFFF";
      ctx.fillStyle = a.paperColor || "#FFFFFF";
      ctx.lineWidth = rad * 2; ctx.lineCap = "round"; ctx.lineJoin = "round";
      if (a.points.length === 1) {
        ctx.beginPath(); ctx.arc(a.points[0][0]*W, a.points[0][1]*H, rad, 0, Math.PI*2); ctx.fill();
      } else {
        ctx.beginPath(); ctx.moveTo(a.points[0][0]*W, a.points[0][1]*H);
        for (let k = 1; k < a.points.length; k++) ctx.lineTo(a.points[k][0]*W, a.points[k][1]*H);
        ctx.stroke();
      }
    } else if (a.type === "text") {
      const px = Math.round((a.fontSize||14)*1.35*st.zoom);
      const ff = a.fontFamily || "Times New Roman";
      ctx.font = `${a.italic?'italic ':''}${a.bold?'bold ':''}${px}px "${ff}", "Segoe UI", Arial`;
      ctx.fillStyle = a.color||"#111827"; ctx.textBaseline = "top";
      const lines = (a.text||"").split("\n");
      let maxW = 0;
      lines.forEach((ln, li) => {
        const yPos = a.y*H + li*px*1.25;
        ctx.fillText(ln, a.x*W, yPos);
        const lw = ctx.measureText(ln).width;
        if (lw > maxW) maxW = lw;
        if (a.underline && ln.trim()) {
          ctx.strokeStyle = a.color||"#111827";
          ctx.lineWidth = Math.max(1.2, px * 0.07);
          ctx.beginPath(); ctx.moveTo(a.x*W, yPos + px * 1.02); ctx.lineTo(a.x*W + lw, yPos + px * 1.02); ctx.stroke();
        }
      });
      a._boxW = Math.max(0.04, maxW / W);
      a._boxH = (lines.length * px * 1.25) / H;
    } else if (a.type === "image" || a.type === "signature") {
      if (a.src) {
        if (!st.imgCache[a.src]) {
          const im = new Image();
          im.onload = () => redrawOverlay();
          im.onerror = () => { im._broken = true; };
          im.src = a.src;
          st.imgCache[a.src] = im;
        }
        const im = st.imgCache[a.src];
        if (im && im.complete && !im._broken && im.naturalWidth > 0 && im.naturalHeight > 0) {
          ctx.drawImage(im, a.x*W, a.y*H, a.w*W, a.h*H);
        }
      }
    } else if (a.type === "draw" && a.points.length >= 2) {
      ctx.strokeStyle = a.color||"#DC2626"; ctx.lineWidth = (a.width||2.4)*st.zoom; ctx.lineCap = "round"; ctx.lineJoin = "round";
      ctx.beginPath(); ctx.moveTo(a.points[0][0]*W, a.points[0][1]*H);
      for (let k = 1; k < a.points.length; k++) ctx.lineTo(a.points[k][0]*W, a.points[k][1]*H);
      ctx.stroke();
    }

    if (idx === selectedAnnIdx && !["draw","eraser","line_shape","arrow_shape"].includes(a.type)) {
      ctx.globalAlpha = 1; ctx.strokeStyle = "#2563EB"; ctx.lineWidth = 1.8; ctx.setLineDash([5,3]);
      const bx=a.x*W, by=a.y*H, bw=(a.w||a._boxW||0.1)*W, bh=(a.h||a._boxH||0.04)*H;
      ctx.strokeRect(bx-3, by-3, bw+6, bh+6);
      if (a.w !== undefined && a.type !== "note") {
        ctx.setLineDash([]);
        ctx.fillStyle = "#2563EB"; ctx.strokeStyle = "#FFFFFF"; ctx.lineWidth = 1.6;
        [[bx, by], [bx+bw, by], [bx, by+bh], [bx+bw, by+bh]].forEach(([hx, hy]) => {
          ctx.fillRect(hx - 4.5, hy - 4.5, 9, 9);
          ctx.strokeRect(hx - 4.5, hy - 4.5, 9, 9);
        });
      }
    }
    } catch (_annErr) {}
    ctx.restore();
  });

  if (tempBoxRect) {
    ctx.save();
    if (activeTool === "redact") {
      ctx.fillStyle = "rgba(0,0,0,0.75)"; ctx.fillRect(tempBoxRect.x*W, tempBoxRect.y*H, tempBoxRect.w*W, tempBoxRect.h*H);
      ctx.strokeStyle = "#EF4444"; ctx.lineWidth = 2; ctx.strokeRect(tempBoxRect.x*W, tempBoxRect.y*H, tempBoxRect.w*W, tempBoxRect.h*H);
    } else {
      ctx.fillStyle = "rgba(15,23,42,0.38)"; ctx.fillRect(0, 0, W, H);
      ctx.clearRect(tempBoxRect.x*W, tempBoxRect.y*H, tempBoxRect.w*W, tempBoxRect.h*H);
      ctx.strokeStyle = activeTool === "crop" ? "#DC2626" : "#2563EB";
      ctx.lineWidth = 2.2; ctx.setLineDash([6,4]); ctx.strokeRect(tempBoxRect.x*W, tempBoxRect.y*H, tempBoxRect.w*W, tempBoxRect.h*H);
    }
    ctx.restore();
  }

  // Vòng tròn hiển thị cỡ đầu Cục Tẩy bám theo con trỏ chuột trực quan
  if (activeTool === "eraser" && hoverCursorPos) {
    const erRad = parseFloat(document.getElementById("propEraserSize").value || 16);
    ctx.save();
    ctx.beginPath(); ctx.arc(hoverCursorPos.x * W, hoverCursorPos.y * H, erRad, 0, Math.PI * 2);
    ctx.fillStyle = "rgba(244,114,182,0.16)"; ctx.fill();
    ctx.strokeStyle = "#DB2777"; ctx.lineWidth = 1.6; ctx.setLineDash([4, 3]); ctx.stroke();
    ctx.restore();
  }

  // Khung đa giác 4 góc khi Nắn Phẳng Thủ Công
  if (activeTool === "dewarp_4pt" && dewarp4ptPoints.length > 0) {
    ctx.save();
    ctx.strokeStyle = "#2563EB"; ctx.lineWidth = 2.4; ctx.fillStyle = "rgba(37,99,235,0.12)";
    ctx.beginPath();
    dewarp4ptPoints.forEach((pt, idx) => { if (idx === 0) ctx.moveTo(pt[0]*W, pt[1]*H); else ctx.lineTo(pt[0]*W, pt[1]*H); });
    if (dewarp4ptPoints.length === 4) { ctx.closePath(); ctx.fill(); }
    ctx.stroke();
    dewarp4ptPoints.forEach((pt, idx) => {
      ctx.beginPath(); ctx.arc(pt[0]*W, pt[1]*H, 9, 0, Math.PI*2);
      ctx.fillStyle = "#DC2626"; ctx.fill(); ctx.strokeStyle = "#FFFFFF"; ctx.lineWidth = 2; ctx.stroke();
      ctx.fillStyle = "#FFFFFF"; ctx.font = "bold 11px Segoe UI"; ctx.textAlign = "center"; ctx.textBaseline = "middle";
      ctx.fillText(String(idx + 1), pt[0]*W, pt[1]*H);
    });
    ctx.restore();
  }

  // Khung xem trước trực quan Chữ ký điện tử (cả Ký số USB Token/VGCA lẫn Ký tay / Ảnh con dấu)
  if (tokenSignDraft && tokenSignDraft.placing) {
    const b = tokenSignDraft;
    if (b.kind === "hand") {
      const x = b.x * W, y = b.y * H, w = b.w * W, h = b.h * H;
      ctx.save();
      ctx.fillStyle = "rgba(16,185,129,0.08)";
      ctx.fillRect(x, y, w, h);
      ctx.strokeStyle = "#10B981"; ctx.lineWidth = 1.8; ctx.setLineDash([5, 3]);
      ctx.strokeRect(x - 2, y - 2, w + 4, h + 4);
      ctx.setLineDash([]);
      if (b.sig_img_obj && b.sig_img_obj.complete && !b.sig_img_obj._broken && b.sig_img_obj.naturalWidth > 0) {
        ctx.drawImage(b.sig_img_obj, x, y, w, h);
      } else {
        ctx.fillStyle = "#059669"; ctx.font = "bold 12px Segoe UI"; ctx.textAlign = "center";
        ctx.fillText("✒️ Đang tải chữ ký tay...", x + w / 2, y + h / 2 + 4);
        ctx.textAlign = "left";
      }
      const pInfoH = st.info.pages[st.currentPage] || { width_mm: 210, height_mm: 297 };
      const wMmH = Math.round(b.w * (pInfoH.width_mm || 210)), hMmH = Math.round(b.h * (pInfoH.height_mm || 297));
      const badgeH = `✒️ Chữ ký tay: ${wMmH} × ${hMmH} mm (Kéo di chuyển / Kéo 8 chấm xanh đổi cỡ)`;
      ctx.font = "bold 11px Segoe UI";
      const bwH = ctx.measureText(badgeH).width + 14;
      const byH = Math.max(2, y - 24);
      ctx.fillStyle = "#059669"; ctx.fillRect(x, byH, bwH, 20);
      ctx.fillStyle = "#FFFFFF"; ctx.fillText(badgeH, x + 7, byH + 14);
      getTokenSignHandles(b).forEach(hd => {
        ctx.fillStyle = "#2563EB"; ctx.strokeStyle = "#FFFFFF"; ctx.lineWidth = 2;
        ctx.fillRect(hd.x * W - 5, hd.y * H - 5, 10, 10);
        ctx.strokeRect(hd.x * W - 5, hd.y * H - 5, 10, 10);
      });
      ctx.restore();
      return;
    }
    const vis = b.visibility || { show_border: true, show_header: true, show_signer: true, show_issuer: true, show_time: true, show_reason: true, show_location: false };
    const x = b.x * W, y = b.y * H, w = b.w * W, h = b.h * H;
    const isVgcaStyle = (b.sig_style || "").includes("vgca");
    const strokeCol = isVgcaStyle ? "#C81414" : "#1447A6";
    ctx.save();
    if (vis.show_border) {
      ctx.fillStyle = "rgba(255,252,252,0.90)";
      ctx.fillRect(x, y, w, h);
      ctx.strokeStyle = strokeCol; ctx.lineWidth = 2; ctx.strokeRect(x, y, w, h);
    } else {
      ctx.fillStyle = "rgba(16,185,129,0.06)";
      ctx.fillRect(x, y, w, h);
    }
    ctx.strokeStyle = "#10B981"; ctx.lineWidth = 1.6; ctx.setLineDash([5, 3]); ctx.strokeRect(x - 3, y - 3, w + 6, h + 6);
    ctx.setLineDash([]);

    const hdrMap = {
      vgca_pheduyet: "KÝ SỐ VGCA (CHỨNG THỰC)",
      vgca_banhanh: "BAN HÀNH ĐIỆN TỬ (VGCA)",
      vgca_saoy: "SAO Y ĐIỆN TỬ (VGCA)",
      token_ca: "CHỮ KÝ SỐ USB TOKEN"
    };
    const nowTxt = new Date().toLocaleString("vi-VN");
    const rawSpecs = [];
    if (vis.show_header) rawSpecs.push({ t: hdrMap[b.sig_style] || "CHỮ KÝ SỐ ĐIỆN TỬ", bld: true, m: 1.04, c: strokeCol });
    if (vis.show_signer && b.signer_cn) rawSpecs.push({ t: "Ký bởi: " + b.signer_cn, bld: true, m: 1.0, c: "#0F172A" });
    if (vis.show_issuer && b.issuer_cn) rawSpecs.push({ t: "CA: " + b.issuer_cn, bld: false, m: 0.9, c: "#334155" });
    if (vis.show_time) rawSpecs.push({ t: "Thời gian: " + nowTxt, bld: false, m: 0.9, c: "#334155" });
    if (vis.show_reason && b.reason) rawSpecs.push({ t: "Nội dung: " + b.reason, bld: false, m: 0.88, c: "#475569" });
    if (vis.show_location && b.location) rawSpecs.push({ t: "Địa điểm: " + b.location, bld: false, m: 0.88, c: "#475569" });

    const hasText = rawSpecs.length > 0;
    let tx = x + 8;
    if (b.sig_img_obj && b.sig_img_obj.complete && b.sig_img_obj.naturalWidth) {
      const pad = 5;
      if (!hasText) {
        const ratio = Math.min((w - pad * 2) / b.sig_img_obj.naturalWidth, (h - pad * 2) / b.sig_img_obj.naturalHeight);
        const dw = b.sig_img_obj.naturalWidth * ratio, dh = b.sig_img_obj.naturalHeight * ratio;
        ctx.drawImage(b.sig_img_obj, x + (w - dw) / 2, y + (h - dh) / 2, dw, dh);
      } else {
        const iw = Math.min(w * 0.36, h * 1.15);
        const ratio = Math.min(iw / b.sig_img_obj.naturalWidth, (h - pad * 2) / b.sig_img_obj.naturalHeight);
        const dw = b.sig_img_obj.naturalWidth * ratio, dh = b.sig_img_obj.naturalHeight * ratio;
        ctx.drawImage(b.sig_img_obj, x + pad + (iw - dw) / 2, y + (h - dh) / 2, dw, dh);
        tx = x + iw + 12;
      }
    }

    if (hasText) {
      const availW = Math.max(40, (x + w) - tx - 6);
      const fs = Math.max(8, Math.min(16, Math.min(h / Math.max(4.4, rawSpecs.length * 1.38), availW / 18.0)));
      ctx.save();
      ctx.beginPath(); ctx.rect(x + 2, y + 2, w - 4, h - 4); ctx.clip();
      const stepY = Math.max(fs * 1.24, (h - 10) / rawSpecs.length);
      let cy = y + Math.max(fs + 4, (h - stepY * rawSpecs.length) / 2 + fs * 0.9);
      rawSpecs.forEach(ln => {
        ctx.font = `${ln.bld ? "bold " : ""}${fs * ln.m}px "Times New Roman", serif`;
        ctx.fillStyle = ln.c;
        ctx.fillText(ln.t, tx, cy);
        cy += stepY;
      });
      ctx.restore();
    } else if (!b.sig_img_obj) {
      ctx.fillStyle = "#059669"; ctx.font = "bold 12px Segoe UI"; ctx.textAlign = "center";
      ctx.fillText("🔐 Vùng chữ ký số (Đã ẩn chữ)", x + w / 2, y + h / 2 + 4);
      ctx.textAlign = "left";
    }

    const pInfo = st.info.pages[st.currentPage] || { width_mm: 210, height_mm: 297 };
    const wMm = Math.round(b.w * (pInfo.width_mm || 210)), hMm = Math.round(b.h * (pInfo.height_mm || 297));
    const badge = `🔐 ${wMm} × ${hMm} mm (Kéo di chuyển / Kéo góc đổi cỡ)`;
    ctx.font = "bold 11px Segoe UI";
    const bw = ctx.measureText(badge).width + 14;
    const by = Math.max(2, y - 24);
    ctx.fillStyle = "#059669"; ctx.fillRect(x, by, bw, 20);
    ctx.fillStyle = "#FFFFFF"; ctx.fillText(badge, x + 7, by + 14);

    const handles = getTokenSignHandles(b);
    handles.forEach(hd => {
      ctx.fillStyle = "#2563EB"; ctx.strokeStyle = "#FFFFFF"; ctx.lineWidth = 2;
      ctx.fillRect(hd.x * W - 5, hd.y * H - 5, 10, 10);
      ctx.strokeRect(hd.x * W - 5, hd.y * H - 5, 10, 10);
    });
    ctx.restore();
  }
}

function getTokenSignHandles(b) {
  return [
    { id: "tl", x: b.x, y: b.y, cur: "nwse-resize" },
    { id: "t",  x: b.x + b.w / 2, y: b.y, cur: "ns-resize" },
    { id: "tr", x: b.x + b.w, y: b.y, cur: "nesw-resize" },
    { id: "r",  x: b.x + b.w, y: b.y + b.h / 2, cur: "ew-resize" },
    { id: "br", x: b.x + b.w, y: b.y + b.h, cur: "nwse-resize" },
    { id: "b",  x: b.x + b.w / 2, y: b.y + b.h, cur: "ns-resize" },
    { id: "bl", x: b.x, y: b.y + b.h, cur: "nesw-resize" },
    { id: "l",  x: b.x, y: b.y + b.h / 2, cur: "ew-resize" }
  ];
}

// ovCanvas & stageWrap đã được khai báo ở đầu script để tránh lỗi TDZ

ovCanvas.addEventListener("dblclick", e => {
  const st = getDoc(); if (!st) return;
  const r = ovCanvas.getBoundingClientRect();
  const nx = (e.clientX - r.left)/r.width, ny = (e.clientY - r.top)/r.height;
  const anns = getPageAnns();
  for (let i = anns.length - 1; i >= 0; i--) {
    const a = anns[i];
    if (["text","note","form_text"].includes(a.type)) {
      const bw = a.w || a._boxW || 0.12, bh = a.h || a._boxH || 0.05;
      if (nx >= a.x && nx <= a.x + bw && ny >= a.y && ny <= a.y + bh) {
        if (a.type === "form_text") {
          const fn = prompt("Đặt tên trường biểu mẫu:", a.field_name || "Ho_Va_Ten");
          if (fn && fn.trim()) { a.field_name = fn.trim(); redrawOverlay(); renderCommentsPanel(); }
        } else if (a.type === "text") {
          openInlineTextEditor(a.x, a.y, i);
        } else {
          const ed = prompt("Sửa nội dung ghi chú:", a.text);
          if (ed !== null && ed.trim()) { a.text = ed; redrawOverlay(); renderCommentsPanel(); }
        }
        return;
      }
    }
  }
});

ovCanvas.addEventListener("mousedown", e => {
  const st = getDoc(); if (!st) return;
  const r = ovCanvas.getBoundingClientRect();
  if (r.width < 4 || r.height < 4) { syncOverlaySize(); return; }
  const nx = Math.min(1, Math.max(0, (e.clientX - r.left)/r.width));
  const ny = Math.min(1, Math.max(0, (e.clientY - r.top)/r.height));

  // Ưu tiên thao tác kéo / phóng to / thu nhỏ khung Ký số USB Token trực quan!
  if (tokenSignDraft && tokenSignDraft.placing) {
    const b = tokenSignDraft;
    const tolX = 12 / Math.max(1, r.width), tolY = 12 / Math.max(1, r.height);
    for (const hd of getTokenSignHandles(b)) {
      if (Math.abs(nx - hd.x) <= tolX && Math.abs(ny - hd.y) <= tolY) {
        dragState = { mode: "tokensign_resize", handle: hd.id, orig: { x: b.x, y: b.y, w: b.w, h: b.h } };
        return;
      }
    }
    if (nx >= b.x && nx <= b.x + b.w && ny >= b.y && ny <= b.y + b.h) {
      dragState = { mode: "tokensign_move", dx: nx - b.x, dy: ny - b.y };
      return;
    }
    b.x = Math.min(Math.max(0.01, nx - b.w / 2), 0.99 - b.w);
    b.y = Math.min(Math.max(0.01, ny - b.h / 2), 0.99 - b.h);
    dragState = { mode: "tokensign_move", dx: b.w / 2, dy: b.h / 2 };
    redrawOverlay();
    return;
  }

  if (activeTool === "pan") { dragState = { mode: "pan", sx: e.clientX, sy: e.clientY, sl: stageWrap.scrollLeft, stp: stageWrap.scrollTop }; return; }
  const anns = getPageAnns();

  if (activeTool === "select") {
    selectedAnnIdx = -1;
    for (let i = anns.length - 1; i >= 0; i--) {
      const a = anns[i];
      if (["draw","eraser","line_shape","arrow_shape"].includes(a.type)) continue;
      const bw = a.w || a._boxW || 0.12, bh = a.h || a._boxH || 0.04;
      if (a.w !== undefined && a.type !== "note") {
        const tolX = Math.max(0.018, 11 / Math.max(1, r.width));
        const tolY = Math.max(0.018, 11 / Math.max(1, r.height));
        const corners = [
          { id: "br", cx: a.x + bw, cy: a.y + bh },
          { id: "tl", cx: a.x, cy: a.y },
          { id: "tr", cx: a.x + bw, cy: a.y },
          { id: "bl", cx: a.x, cy: a.y + bh }
        ];
        for (const cn of corners) {
          if (Math.abs(nx - cn.cx) <= tolX && Math.abs(ny - cn.cy) <= tolY) {
            selectedAnnIdx = i;
            dragState = { mode: "resize_corner", idx: i, corner: cn.id, orig: { x: a.x, y: a.y, w: bw, h: bh } };
            redrawOverlay(); return;
          }
        }
      }
      if (nx >= a.x && nx <= a.x + bw && ny >= a.y && ny <= a.y + bh) {
        selectedAnnIdx = i; dragState = { mode: "move", idx: i, dx: nx - a.x, dy: ny - a.y };
        if (a.type === "text") {
          if (a.fontFamily) document.getElementById("propFontFamily").value = a.fontFamily;
          if (a.fontSize && Array.from(document.getElementById("propFontSize").options).some(o => parseInt(o.value) === a.fontSize)) document.getElementById("propFontSize").value = String(a.fontSize);
          if (a.color) document.getElementById("propColor").value = a.color;
          propBold = !!a.bold; propItalic = !!a.italic; propUnderline = !!a.underline;
          document.getElementById("propBoldBtn").classList.toggle("active", propBold);
          document.getElementById("propItalicBtn").classList.toggle("active", propItalic);
          document.getElementById("propUnderlineBtn").classList.toggle("active", propUnderline);
        }
        break;
      }
    }
    redrawOverlay();
  } else if (activeTool === "quick_mark" && quickMarkState) {
    anns.push({ type: "text", x: nx, y: ny, text: quickMarkState.text, color: quickMarkState.color, fontSize: quickMarkState.fontSize, bold: quickMarkState.bold, italic: false });
    getPageRedo().length = 0; selectedAnnIdx = anns.length - 1; markDocDirty(); redrawOverlay(); renderCommentsPanel();
  } else if (activeTool === "form_checkbox") {
    anns.push({ type: "form_checkbox", x: nx, y: ny, w: 0.028, h: 0.022, field_name: "Chon_" + (anns.length + 1), checked: false });
    getPageRedo().length = 0; selectedAnnIdx = anns.length - 1; markDocDirty(); renderCommentsPanel(); setTool("select"); showToast("☑ Đã thêm Ô kiểm tương tác!");
  } else if (activeTool === "text") {
    openInlineTextEditor(nx, ny, -1);
  } else if (activeTool === "eraser") {
    const erRadPx = parseFloat(document.getElementById("propEraserSize").value || 16);
    const paperCol = samplePaperColorAt(nx, ny, erRadPx);
    const radNorm = erRadPx / Math.max(1, ovCanvas.width);
    anns.push({ type: "eraser", points: [[nx, ny]], radiusNorm: radNorm, paperColor: paperCol });
    getPageRedo().length = 0;
    dragState = { mode: "draw", idx: anns.length - 1 };
    redrawOverlay();
  } else if (activeTool === "dewarp_4pt") {
    if (dewarp4ptPoints.length < 4) {
      dewarp4ptPoints.push([nx, ny]);
      document.getElementById("dewarp4ptTxt").textContent = `📐 Chế độ Làm phẳng 4 góc thủ công: Đã chọn ${dewarp4ptPoints.length}/4 góc tờ giấy` + (dewarp4ptPoints.length === 4 ? " — Bấm '✨ Làm phẳng ngay'!" : "");
      document.getElementById("btnApplyDewarp4pt").disabled = (dewarp4ptPoints.length < 4);
      redrawOverlay();
    }
  } else if (activeTool === "note") {
    const txt = prompt("Nhập nội dung Ghi chú:");
    if (txt && txt.trim()) {
      anns.push({ type: "note", x: nx, y: ny, text: txt });
      getPageRedo().length = 0; selectedAnnIdx = anns.length - 1; markDocDirty(); renderCommentsPanel(); setTool("select");
    }
  } else if (["crop", "redact", "snap_img", "snap_ocr", "link", "form_text"].includes(activeTool)) {
    tempBoxRect = { x: nx, y: ny, w: 0.01, h: 0.01 };
    dragState = { mode: "box_action", action: activeTool, sx: nx, sy: ny };
  } else if (["whiteout","highlight","underline","strike"].includes(activeTool)) {
    const col = activeTool === "highlight" ? "#facc15" : (activeTool === "whiteout" ? "#ffffff" : document.getElementById("propColor").value);
    anns.push({ type: activeTool, x: nx, y: ny, w: 0.01, h: 0.01, color: col });
    getPageRedo().length = 0; dragState = { mode: "rect", idx: anns.length - 1, sx: nx, sy: ny };
  } else if (activeTool === "draw") {
    const shp = document.getElementById("propDrawShape").value, col = document.getElementById("propColor").value, lw = parseFloat(document.getElementById("propStrokeW").value);
    getPageRedo().length = 0;
    if (shp === "draw") { anns.push({ type: "draw", points: [[nx, ny]], color: col, width: lw }); dragState = { mode: "draw", idx: anns.length - 1 }; }
    else if (shp === "line_shape" || shp === "arrow_shape") { anns.push({ type: shp, x1: nx, y1: ny, x2: nx, y2: ny, color: col, width: lw }); dragState = { mode: "line", idx: anns.length - 1 }; }
    else { anns.push({ type: shp, x: nx, y: ny, w: 0.01, h: 0.01, color: col, width: lw }); dragState = { mode: "rect", idx: anns.length - 1, sx: nx, sy: ny }; }
  }
});


ovCanvas.addEventListener("mousemove", e => {
  const r = ovCanvas.getBoundingClientRect();
  if (r.width < 4 || r.height < 4) return;
  const nx = Math.min(1, Math.max(0, (e.clientX - r.left)/r.width));
  const ny = Math.min(1, Math.max(0, (e.clientY - r.top)/r.height));
  if (tokenSignDraft && tokenSignDraft.placing && !dragState) {
    const b = tokenSignDraft;
    const tolX = 12 / Math.max(1, r.width), tolY = 12 / Math.max(1, r.height);
    let cur = "crosshair";
    for (const hd of getTokenSignHandles(b)) {
      if (Math.abs(nx - hd.x) <= tolX && Math.abs(ny - hd.y) <= tolY) { cur = hd.cur; break; }
    }
    if (cur === "crosshair" && nx >= b.x && nx <= b.x + b.w && ny >= b.y && ny <= b.y + b.h) cur = "move";
    ovCanvas.style.cursor = cur;
    return;
  }
  if (activeTool === "eraser") {
    hoverCursorPos = { x: nx, y: ny };
    if (!dragState) redrawOverlay();
  }
});
ovCanvas.addEventListener("mouseleave", () => {
  if (hoverCursorPos) { hoverCursorPos = null; redrawOverlay(); }
});

window.addEventListener("mousemove", e => {
  if (!dragState) return;
  if (dragState.mode === "pan") { stageWrap.scrollLeft = dragState.sl - (e.clientX - dragState.sx); stageWrap.scrollTop = dragState.stp - (e.clientY - dragState.sy); return; }
  const r = ovCanvas.getBoundingClientRect();
  if (r.width < 4 || r.height < 4) return;
  const nx = Math.min(1, Math.max(0, (e.clientX - r.left)/r.width)), ny = Math.min(1, Math.max(0, (e.clientY - r.top)/r.height));
  if (dragState.mode === "tokensign_move" && tokenSignDraft) {
    tokenSignDraft.x = Math.min(Math.max(0.005, nx - dragState.dx), 0.995 - tokenSignDraft.w);
    tokenSignDraft.y = Math.min(Math.max(0.005, ny - dragState.dy), 0.995 - tokenSignDraft.h);
    redrawOverlay(); return;
  }
  if (dragState.mode === "tokensign_resize" && tokenSignDraft) {
    const o = dragState.orig, hId = dragState.handle;
    const minW = tokenSignDraft.kind === "hand" ? 0.05 : 0.14;
    const minH = tokenSignDraft.kind === "hand" ? 0.03 : 0.055;
    let x1 = o.x, y1 = o.y, x2 = o.x + o.w, y2 = o.y + o.h;
    if (hId.includes("l")) x1 = Math.min(x2 - minW, Math.max(0.005, nx));
    if (hId.includes("r")) x2 = Math.max(x1 + minW, Math.min(0.995, nx));
    if (hId.includes("t")) y1 = Math.min(y2 - minH, Math.max(0.005, ny));
    if (hId.includes("b")) y2 = Math.max(y1 + minH, Math.min(0.995, ny));
    tokenSignDraft.x = x1; tokenSignDraft.y = y1;
    tokenSignDraft.w = x2 - x1; tokenSignDraft.h = y2 - y1;
    redrawOverlay(); return;
  }
  if (dragState.mode === "box_action" && tempBoxRect) {
    tempBoxRect.x = Math.min(dragState.sx, nx); tempBoxRect.y = Math.min(dragState.sy, ny);
    tempBoxRect.w = Math.max(0.02, Math.abs(nx - dragState.sx)); tempBoxRect.h = Math.max(0.02, Math.abs(ny - dragState.sy));
    redrawOverlay(); return;
  }
  const anns = getPageAnns(), a = anns[dragState.idx]; if (!a) return;
  if (dragState.mode === "move") {
    const bw = a.w || a._boxW || 0.08, bh = a.h || a._boxH || 0.04;
    a.x = Math.min(Math.max(0.0, nx - dragState.dx), Math.max(0.0, 1.0 - bw));
    a.y = Math.min(Math.max(0.0, ny - dragState.dy), Math.max(0.0, 1.0 - bh));
  }
  else if (dragState.mode === "resize") { a.w = Math.max(0.03, nx - a.x); a.h = Math.max(0.02, ny - a.y); }
  else if (dragState.mode === "resize_corner") {
    const o = dragState.orig, cId = dragState.corner, minW = 0.03, minH = 0.02;
    let x1 = o.x, y1 = o.y, x2 = o.x + o.w, y2 = o.y + o.h;
    if (cId.includes("l")) x1 = Math.min(x2 - minW, Math.max(0.0, nx));
    if (cId.includes("r")) x2 = Math.max(x1 + minW, Math.min(1.0, nx));
    if (cId.includes("t")) y1 = Math.min(y2 - minH, Math.max(0.0, ny));
    if (cId.includes("b")) y2 = Math.max(y1 + minH, Math.min(1.0, ny));
    a.x = x1; a.y = y1; a.w = x2 - x1; a.h = y2 - y1;
  }
  else if (dragState.mode === "rect") { a.x = Math.min(dragState.sx, nx); a.y = Math.min(dragState.sy, ny); a.w = Math.max(0.01, Math.abs(nx - dragState.sx)); a.h = Math.max(0.01, Math.abs(ny - dragState.sy)); }
  else if (dragState.mode === "line") { a.x2 = nx; a.y2 = ny; }
  else if (dragState.mode === "draw") { a.points.push([nx, ny]); }
  redrawOverlay();
});

window.addEventListener("mouseup", async () => {
  if (!dragState) return;
  if (dragState.mode === "box_action" && tempBoxRect) {
    const box = { ...tempBoxRect }, act = dragState.action;
    tempBoxRect = null; dragState = null; redrawOverlay();
    const st = getDoc();
    if (st && box.w > 0.02 && box.h > 0.015) {
      if (act === "crop") {
        if (confirm("Xác nhận CẮT LỀ theo vùng vừa chọn?")) {
          const all = confirm("Áp dụng khung cắt cho TẤT CẢ các trang? (Cancel = chỉ trang hiện tại)");
          const r = await fetch(`/api/doc/${st.info.doc_id}/crop_page`, { method: "POST", headers: {"Content-Type":"application/json"}, body: JSON.stringify({ page_idx: st.currentPage, apply_all: all, ...box }) });
          const d = await r.json();
          if (d.success) { st.info = d; markDocDirty(st); renderThumbnails(); loadPage(st.currentPage); showToast("✂️ Đã cắt lề trang thành công!"); }
        }
      } else if (act === "redact") {
        if (confirm("Xác nhận BÔI ĐEN & XÓA VĨNH VIỄN toàn bộ chữ/nội dung nằm trong khung vừa chọn?\n(Dữ liệu bị bôi đen sẽ không thể sao chép hay khôi phục!)")) {
          const r = await fetch(`/api/doc/${st.info.doc_id}/redact`, { method: "POST", headers: {"Content-Type":"application/json"}, body: JSON.stringify({ mode: "rect", page_idx: st.currentPage, color: "#000000", ...box }) });
          const d = await r.json();
          if (d.success) { st.info = d; markDocDirty(st); renderThumbnails(); loadPage(st.currentPage); showToast("⬛ " + d.message); }
          else showToast("❌ " + d.error);
        }
      } else if (act === "form_text") {
        const fname = prompt("Nhập tên trường biểu mẫu (vd: Ho_Va_Ten, Don_Vi, So_DT):", "Truong_" + (getPageAnns().length + 1));
        if (fname && fname.trim()) {
          getPageAnns().push({ type: "form_text", ...box, field_name: fname.trim(), text: "" });
          selectedAnnIdx = getPageAnns().length - 1; markDocDirty(); renderCommentsPanel(); showToast("▭ Đã tạo ô nhập biểu mẫu tương tác!");
        }
      } else if (act === "link") {
        const tgt = prompt("Nhập đường dẫn Web (vd: https://...) HOẶC số trang cần nhảy tới (vd: 5):");
        if (tgt && tgt.trim()) { getPageAnns().push({ type: "link", ...box, url: tgt.trim() }); markDocDirty(); renderCommentsPanel(); showToast("🔗 Đã chèn liên kết!"); }
      } else if (act === "snap_img" || act === "snap_ocr") {
        showToast(act === "snap_ocr" ? "📷 Đang chụp & đọc chữ OCR vùng chọn..." : "📸 Đang chụp ảnh vùng chọn...");
        const r = await fetch(`/api/doc/${st.info.doc_id}/capture_region`, { method: "POST", headers: {"Content-Type":"application/json"}, body: JSON.stringify({ page_idx: st.currentPage, action: act === "snap_ocr" ? "ocr" : "image", ...box }) });
        const d = await r.json();
        if (d.success) showRegionCaptureModal(d, act === "snap_ocr"); else showToast("❌ " + d.error);
      }
    }
    setTool("select"); return;
  }
  const skipDirty = (dragState.mode === "pan" || dragState.mode === "tokensign_move" || dragState.mode === "tokensign_resize");
  dragState = null;
  if (!skipDirty) { markDocDirty(); renderCommentsPanel(); }
});

// Copy / Cut / Paste annotations (Ctrl+C, Ctrl+X, Ctrl+V)
function copySelectedAnn() {
  const anns = getPageAnns();
  if (selectedAnnIdx >= 0 && selectedAnnIdx < anns.length) {
    clipboardAnn = JSON.parse(JSON.stringify(anns[selectedAnnIdx]));
    showToast("📋 Đã sao chép đối tượng (bấm Ctrl+V để dán)");
  }
}
function cutSelectedAnn() {
  const anns = getPageAnns();
  if (selectedAnnIdx >= 0 && selectedAnnIdx < anns.length) {
    clipboardAnn = JSON.parse(JSON.stringify(anns[selectedAnnIdx]));
    anns.splice(selectedAnnIdx, 1); selectedAnnIdx = -1;
    markDocDirty(); redrawOverlay(); renderCommentsPanel(); showToast("✂️ Đã cắt đối tượng");
  }
}
function pasteAnn() {
  if (!clipboardAnn || !getDoc()) return;
  const copy = JSON.parse(JSON.stringify(clipboardAnn));
  if (copy.x !== undefined) { copy.x = Math.min(0.9, copy.x + 0.025); copy.y = Math.min(0.9, copy.y + 0.025); }
  const anns = getPageAnns();
  anns.push(copy); selectedAnnIdx = anns.length - 1;
  markDocDirty(); redrawOverlay(); renderCommentsPanel(); showToast("📌 Đã dán đối tượng!");
}

async function undoAnn() {
  const st = getDoc(); if (!st) return;
  const a = getPageAnns(), r = getPageRedo();
  if (a.length) {
    r.push(a.pop());
    selectedAnnIdx = -1;
    redrawOverlay(); renderCommentsPanel();
    showToast("↩️ Đã hoàn tác đối tượng trên trang");
    return;
  }
  // Hoàn tác cấp tài liệu trên máy chủ (Xoay, Tự xoay, Cắt, Xóa/Chèn trang, Làm phẳng, Làm nét, Bôi đen, Đóng dấu, Ký số, Xóa CKS...)
  try {
    const resp = await fetch(`/api/doc/${st.info.doc_id}/history_undo`, { method: "POST" });
    const d = await resp.json();
    if (!d.success) {
      if (d.empty) showToast("ℹ️ Không còn thao tác nào để hoàn tác");
      else showToast("❌ " + d.error);
      return;
    }
    st.info = d;
    st.renderRev = (st.renderRev || 1) + 1;
    markDocDirty(st);
    renderDocTabsBar(); renderThumbnails(); renderBookmarksPane(); renderSignaturesPane(); renderCommentsPanel();
    if (document.getElementById("organizeOverlay").classList.contains("active")) renderOrganizeGrid();
    else loadPage(Math.min(st.currentPage, Math.max(0, st.info.page_count - 1)));
    showToast("↩️ " + (d.message || "Đã hoàn tác thao tác trước đó!"));
  } catch (err) {
    showToast("❌ Lỗi hoàn tác: " + err.message);
  }
}

async function redoAnn() {
  const st = getDoc(); if (!st) return;
  const a = getPageAnns(), r = getPageRedo();
  if (r.length) {
    a.push(r.pop());
    selectedAnnIdx = a.length - 1;
    redrawOverlay(); renderCommentsPanel();
    showToast("↪️ Đã làm lại đối tượng trên trang");
    return;
  }
  try {
    const resp = await fetch(`/api/doc/${st.info.doc_id}/history_redo`, { method: "POST" });
    const d = await resp.json();
    if (!d.success) {
      if (d.empty) showToast("ℹ️ Không còn thao tác nào để làm lại");
      else showToast("❌ " + d.error);
      return;
    }
    st.info = d;
    st.renderRev = (st.renderRev || 1) + 1;
    markDocDirty(st);
    renderDocTabsBar(); renderThumbnails(); renderBookmarksPane(); renderSignaturesPane(); renderCommentsPanel();
    if (document.getElementById("organizeOverlay").classList.contains("active")) renderOrganizeGrid();
    else loadPage(Math.min(st.currentPage, Math.max(0, st.info.page_count - 1)));
    showToast("↪️ " + (d.message || "Đã làm lại thao tác!"));
  } catch (err) {
    showToast("❌ Lỗi làm lại: " + err.message);
  }
}
function deleteSelectedAnn() { const a = getPageAnns(); if (selectedAnnIdx >= 0 && selectedAnnIdx < a.length) { a.splice(selectedAnnIdx, 1); selectedAnnIdx = -1; markDocDirty(); redrawOverlay(); renderCommentsPanel(); } }

// Xoay trang Realtime trực tiếp trên server!
async function rotateCurrentPage(deg) {
  const st = getDoc(); if (!st) return;
  const r = await fetch(`/api/doc/${st.info.doc_id}/rotate_pages`, { method: "POST", headers: {"Content-Type":"application/json"}, body: JSON.stringify({ angle: deg, pages: [st.currentPage] }) });
  const d = await r.json();
  if (d.success) { st.info = d; markDocDirty(st); renderThumbnails(); loadPage(st.currentPage); showToast(`↻ Đã xoay trang ${st.currentPage + 1} góc ${deg}°!`); }
}

async function autoOrientPages(scope) {
  const st = getDoc(); if (!st) { showToast("⚠️ Hãy mở tệp PDF trước!"); return; }
  const isAll = (scope === "all");
  showToast(isAll ? `🧭 Đang tự nhận diện hướng chữ & xoay thẳng toàn bộ ${st.info.page_count} trang...` : `🧭 Đang tự nhận diện hướng chữ Trang ${st.currentPage + 1}...`);
  try {
    const r = await fetch(`/api/doc/${st.info.doc_id}/auto_orient_pages`, {
      method: "POST", headers: {"Content-Type":"application/json"},
      body: JSON.stringify({ scope: isAll ? "all" : "page", page_idx: st.currentPage, use_ai: true, also_deskew: false })
    });
    const d = await r.json();
    if (!d.success) { showToast("❌ " + d.error); return; }
    st.info = d;
    if (d.rotated_count > 0) markDocDirty(st);
    renderThumbnails();
    if (document.getElementById("organizeOverlay").classList.contains("active")) renderOrganizeGrid();
    else loadPage(st.currentPage);
    showToast((d.rotated_count > 0 ? "🧭 " : "✅ ") + d.message);
  } catch (err) {
    showToast("❌ Lỗi tự xoay thẳng: " + err.message);
  }
}
function toggleDeleteCurrentPage() {
  const st = getDoc(); if (!st) return;
  if (st.deletedPages.has(st.currentPage)) { st.deletedPages.delete(st.currentPage); showToast(`↩️ Đã khôi phục trang ${st.currentPage + 1}`); }
  else { st.deletedPages.add(st.currentPage); markDocDirty(st); showToast(`🗑️ Đánh dấu xóa trang ${st.currentPage + 1} (áp dụng khi Lưu)`); }
  renderThumbnails();
}

// ==================== MODALS: REDACT, COMBINE, CONVERT TO PDF, EXTRACT, BACKGROUND, FLATTEN ====================
let updateProgressTimer = null;
function stopUpdateProgressPoll() { if (updateProgressTimer) { clearInterval(updateProgressTimer); updateProgressTimer = null; } }
function stopVgcaAutoPoll() { if (vgcaPollTimer) { clearInterval(vgcaPollTimer); vgcaPollTimer = null; } }
function closeModal() { stopVgcaAutoPoll(); stopUpdateProgressPoll(); document.getElementById("appModal").classList.remove("open"); const mb = document.querySelector("#appModal .modal-box"); if (mb) mb.classList.remove("print-wide"); }


// ==================== CÔNG CỤ TỰ LÀM PHẲNG & NẮN THẲNG TRANG CHỤP / SCAN ====================
function openStraightenModal() {
  const st = getDoc(); if (!st) { showToast("⚠️ Hãy mở tệp PDF trước!"); return; }
  document.getElementById("modalTitle").innerHTML = `<span>📐</span><span>Tự Làm Phẳng & Nắn Thẳng Trang PDF (Chụp / Scan bị lệch)</span>`;
  document.getElementById("modalBody").innerHTML = `
    <div class="sub-card">
      <div class="sub-title">✨ Công nghệ xử lý thị giác OpenCV tự động cân bằng phẳng trang</div>
      <div class="form-group">
        <label class="form-label">Chọn chế độ làm phẳng & nắn thẳng:</label>
        <select id="strMode" class="form-control">
          <option value="auto_full" selected>Tự động toàn diện: Kéo phẳng phối cảnh ảnh chụp + Nắn thẳng góc nghiêng dòng chữ (Khuyên dùng)</option>
          <option value="deskew_only">Chỉ nắn thẳng góc nghiêng dòng chữ (chính xác 0.1°, giữ nguyên khung scan)</option>
          <option value="manual_4pt">Chọn 4 góc tờ giấy thủ công trực quan (cho ảnh chụp nền sáng khó tách viền)</option>
        </select>
      </div>
      <div class="form-grid" style="margin-bottom:0;">
        <div class="form-group" style="margin-bottom:0;">
          <label class="form-label">Độ phân giải tái tạo:</label>
          <select id="strDpi" class="form-control"><option value="180">180 DPI (Nhanh)</option><option value="220" selected>220 DPI (Chuẩn nét)</option><option value="280">280 DPI (Siêu nét)</option></select>
        </div>
        <div class="form-group" style="margin-bottom:0;justify-content:flex-end;">
          <label style="font-size:12.6px;font-weight:700;padding-top:18px;">
            <input type="checkbox" id="strShadow" checked> Khử bóng tối / bóng gáy sách (giữ nguyên dấu đỏ)
          </label>
        </div>
      </div>
    </div>
    <label style="font-size:13px;font-weight:700;"><input type="checkbox" id="strAll"> Áp dụng tự động cho TẤT CẢ ${st.info.page_count} trang (bỏ chọn = chỉ Trang ${st.currentPage + 1})</label>`;
  document.getElementById("modalFooter").innerHTML = `<button class="btn btn-secondary" onclick="closeModal()">Hủy</button><button class="btn btn-primary" onclick="runStraightenChoice()">📐 Thực hiện làm phẳng</button>`;
  document.getElementById("appModal").classList.add("open");
}

async function runStraightenChoice() {
  const st = getDoc(); if (!st) return;
  const mode = document.getElementById("strMode").value;
  const dpi = parseInt(document.getElementById("strDpi").value || 220);
  const remove_shadow = document.getElementById("strShadow").checked;
  const apply_all = document.getElementById("strAll").checked;
  closeModal();

  if (mode === "manual_4pt") {
    dewarpRemoveShadow = remove_shadow;
    dewarp4ptPoints = [];
    document.getElementById("dewarp4ptBar").classList.add("open");
    document.getElementById("dewarp4ptTxt").textContent = "📐 Chế độ Làm phẳng 4 góc thủ công: Nhấp chọn lần lượt 4 góc của tờ giấy (0/4 góc)";
    document.getElementById("btnApplyDewarp4pt").disabled = true;
    setTool("dewarp_4pt");
    showToast("📐 Hãy nhấp 4 góc của tờ giấy ngay trên trang PDF!");
    return;
  }

  showToast("📐 Đang phân tích góc lệch, kéo phẳng phối cảnh & khử bóng trang...");
  const r = await fetch(`/api/doc/${st.info.doc_id}/straighten_page`, {
    method: "POST", headers: {"Content-Type":"application/json"},
    body: JSON.stringify({ page_idx: st.currentPage, mode, dpi, remove_shadow, apply_all })
  });
  const d = await r.json();
  if (!d.success) { showToast("❌ " + d.error); return; }
  st.info = d; markDocDirty(st); renderThumbnails(); loadPage(st.currentPage);
  showToast("✅ " + d.message);
}

function resetDewarp4pt() {
  dewarp4ptPoints = [];
  document.getElementById("dewarp4ptTxt").textContent = "📐 Chế độ Làm phẳng 4 góc thủ công: Nhấp chọn lần lượt 4 góc của tờ giấy (0/4 góc)";
  document.getElementById("btnApplyDewarp4pt").disabled = true;
  redrawOverlay();
}

function cancelDewarp4pt(silent) {
  dewarp4ptPoints = [];
  const bar = document.getElementById("dewarp4ptBar");
  if (bar) bar.classList.remove("open");
  if (!silent && activeTool === "dewarp_4pt") setTool("select");
}

async function applyManualDewarp4pt() {
  const st = getDoc(); if (!st || dewarp4ptPoints.length !== 4) return;
  const pts = dewarp4ptPoints.slice();
  cancelDewarp4pt(false);
  showToast("📐 Đang kéo phẳng 4 góc phối cảnh & chuẩn hóa ánh sáng trang...");
  const r = await fetch(`/api/doc/${st.info.doc_id}/straighten_page`, {
    method: "POST", headers: {"Content-Type":"application/json"},
    body: JSON.stringify({ page_idx: st.currentPage, mode: "manual_4pt", dpi: 220, remove_shadow: dewarpRemoveShadow, corners: pts })
  });
  const d = await r.json();
  if (!d.success) { showToast("❌ " + d.error); return; }
  st.info = d; renderThumbnails(); loadPage(st.currentPage);
  showToast("✅ " + d.message);
}

// ==================== CHỈNH SỬA PDF CÓ CHỮ KÝ SỐ & XÓA CHỮ KÝ SỐ GIỮ NGUYÊN NỘI DUNG ====================
function openStripSignatureModal() {
  const st = getDoc(); if (!st) { showToast("⚠️ Hãy mở tệp PDF trước!"); return; }
  const sigs = st.info.signatures || [];
  const listHtml = sigs.length
    ? sigs.map(s => `<div style="display:flex;justify-content:space-between;align-items:center;padding:6px 8px;border-bottom:1px solid var(--border-soft);font-size:12.4px;">
        <span>🔏 <b>${s.name}</b> (Trang ${s.page})</span>
        <button class="btn btn-secondary" style="padding:3px 9px;font-size:11.5px;color:#EF4444;" onclick="closeModal(); deleteSingleSignature('${encodeURIComponent(s.name)}', ${s.page})">🗑️ Xóa riêng</button>
      </div>`).join("")
    : `<div style="font-size:12.5px;color:var(--text-muted);padding:6px;">Không phát hiện trường chữ ký số chuẩn hiển thị, nhưng bạn vẫn có thể chạy gỡ khóa bảo vệ / chứng thực ẩn (DocMDP / SigFlags) để chỉnh sửa PDF mượt mà.</div>`;

  document.getElementById("modalTitle").innerHTML = `<span>🔏</span><span>Chỉnh sửa PDF có Chữ ký số & Xóa Chữ ký số</span>`;
  document.getElementById("modalBody").innerHTML = `
    <div class="sub-card">
      <div class="sub-title">Danh sách Chữ ký số phát hiện trong tài liệu (${sigs.length}):</div>
      <div style="max-height:150px;overflow-y:auto;">${listHtml}</div>
    </div>
    <div class="sub-card" style="margin-bottom:0;">
      <div class="sub-title">Chọn phương thức xử lý (Giữ nguyên 100% nội dung trang, chữ vector & bản vẽ):</div>
      <label style="display:flex;align-items:flex-start;gap:8px;font-size:13px;font-weight:600;margin-bottom:10px;cursor:pointer;">
        <input type="radio" name="stripSigMode" value="remove_all" checked style="margin-top:3px;">
        <span><b>Xóa hoàn toàn toàn bộ Chữ ký số & gỡ khóa bảo vệ</b><br><span style="font-size:11.8px;color:var(--text-muted);font-weight:500;">Gỡ sạch khung chữ ký số + chứng thực khóa chống sửa, giữ nguyên 100% nội dung gốc của trang và file PDF để chỉnh sửa tự do.</span></span>
      </label>
      <label style="display:flex;align-items:flex-start;gap:8px;font-size:13px;font-weight:600;cursor:pointer;">
        <input type="radio" name="stripSigMode" value="unlock_keep_visual" style="margin-top:3px;">
        <span><b>Gỡ khóa Chữ ký số để chỉnh sửa nhưng GIỮ LẠI hình ảnh con dấu chữ ký</b><br><span style="font-size:11.8px;color:var(--text-muted);font-weight:500;">Chuyển khung chữ ký số thành hình ảnh sắc nét rồi gỡ khóa bảo vệ, giúp bạn chỉnh sửa các phần khác mà không mất dấu ký hiển thị.</span></span>
      </label>
    </div>`;
  document.getElementById("modalFooter").innerHTML = `<button class="btn btn-secondary" onclick="closeModal()">Hủy</button><button class="btn btn-primary" onclick="runStripSignatures()">🔏 Thực hiện ngay</button>`;
  document.getElementById("appModal").classList.add("open");
}

async function runStripSignatures() {
  const st = getDoc(); if (!st) return;
  const sel = document.querySelector('input[name="stripSigMode"]:checked');
  const mode = sel ? sel.value : "remove_all";
  closeModal();
  showToast("🔏 Đang gỡ khóa & xử lý chữ ký số (bảo toàn 100% nội dung PDF)...");
  const r = await fetch(`/api/doc/${st.info.doc_id}/strip_signatures`, {
    method: "POST", headers: {"Content-Type":"application/json"},
    body: JSON.stringify({ mode })
  });
  const d = await r.json();
  if (!d.success) { showToast("❌ " + d.error); return; }
  st.info = d; markDocDirty(st);
  renderThumbnails(); renderSignaturesPane(); loadPage(st.currentPage);
  showToast("✅ " + d.message);
}

async function deleteSingleSignature(encName, pageNum) {
  const st = getDoc(); if (!st) return;
  const sigName = decodeURIComponent(encName);
  if (!confirm(`Xóa chữ ký số "${sigName}" ở Trang ${pageNum} (giữ nguyên 100% nội dung trang)?`)) return;
  const r = await fetch(`/api/doc/${st.info.doc_id}/strip_signatures`, {
    method: "POST", headers: {"Content-Type":"application/json"},
    body: JSON.stringify({ mode: "remove_single", sig_name: sigName, page: pageNum })
  });
  const d = await r.json();
  if (!d.success) { showToast("❌ " + d.error); return; }
  st.info = d; markDocDirty(st); renderThumbnails(); renderSignaturesPane(); loadPage(st.currentPage);
  showToast("✅ " + d.message);
}

function openRedactMenu() {
  if (!getDoc()) { showToast("⚠️ Hãy mở tệp PDF trước!"); return; }
  document.getElementById("modalTitle").innerHTML = `<span>⬛</span><span>Bôi đen ẩn thông tin bảo mật vĩnh viễn (Redact)</span>`;
  document.getElementById("modalBody").innerHTML = `
    <p style="font-size:12.8px;color:var(--text-sub);margin-bottom:14px;line-height:1.5;">
      Tính năng này <b>xóa vĩnh viễn</b> lớp chữ và điểm ảnh gốc bên dưới vùng bôi đen — người nhận hoàn toàn không thể bôi đen sao chép hay khôi phục dữ liệu nhạy cảm (số CCCD, SĐT, số tài khoản, đơn giá mật...).
    </p>
    <div style="display:grid;grid-template-columns:1fr 1fr;gap:10px;">
      <button class="btn btn-primary" style="justify-content:center;padding:14px;flex-direction:column;" onclick="closeModal(); setTool('redact')">
        <span style="font-size:22px;">⬛</span><span>Kéo khung bôi đen trực quan</span>
      </button>
      <button class="btn btn-secondary" style="justify-content:center;padding:14px;flex-direction:column;" onclick="openRedactKeywordsModal()">
        <span style="font-size:22px;">🕵️</span><span>Tự động bôi đen theo từ khóa</span>
      </button>
    </div>`;
  document.getElementById("modalFooter").innerHTML = `<button class="btn btn-secondary" onclick="closeModal()">Đóng</button>`;
  document.getElementById("appModal").classList.add("open");
}

function openRedactKeywordsModal() {
  if (!getDoc()) { showToast("⚠️ Hãy mở tệp PDF trước!"); return; }
  document.getElementById("modalTitle").innerHTML = `<span>🕵️</span><span>Tự động bôi đen vĩnh viễn theo từ khóa</span>`;
  document.getElementById("modalBody").innerHTML = `
    <div class="form-group"><label class="form-label">Nhập các từ khóa / số nhạy cảm cần bôi đen trên toàn tài liệu (mỗi mục cách nhau dấu phẩy hoặc xuống dòng):</label>
      <textarea id="redKwTxt" class="form-control" rows="4" placeholder="VD: 075095001234, 0909123456, Nguyễn Văn A"></textarea></div>
    <div class="form-group"><label class="form-label">Màu khối che:</label><input id="redCol" type="color" value="#000000" class="form-control" style="width:90px;height:36px;padding:2px;"></div>`;
  document.getElementById("modalFooter").innerHTML = `<button class="btn btn-secondary" onclick="closeModal()">Hủy</button><button class="btn btn-primary" onclick="runRedactKeywords()">⬛ Bôi đen vĩnh viễn</button>`;
  document.getElementById("appModal").classList.add("open");
}
async function runRedactKeywords() {
  const st = getDoc(); if (!st) return;
  const keywords = document.getElementById("redKwTxt").value.trim();
  const color = document.getElementById("redCol").value;
  if (!keywords) { showToast("⚠️ Vui lòng nhập từ khóa!"); return; }
  const r = await fetch(`/api/doc/${st.info.doc_id}/redact`, { method: "POST", headers: {"Content-Type":"application/json"}, body: JSON.stringify({ mode: "keywords", keywords, color }) });
  const d = await r.json();
  if (!d.success) { showToast("❌ " + d.error); return; }
  st.info = d; markDocDirty(st); closeModal(); renderThumbnails(); loadPage(st.currentPage); showToast("⬛ " + d.message);
}

let combineList = [];
function openCombineFilesModal() {
  combineList = [];
  document.getElementById("modalTitle").innerHTML = `<span>📚</span><span>Gộp nhiều tệp PDF & Hình ảnh thành 1 PDF</span>`;
  document.getElementById("modalBody").innerHTML = `
    <div class="form-group"><label class="form-label">Chọn nhiều tệp PDF hoặc Hình ảnh (JPG, PNG, BMP, TIFF):</label>
      <input type="file" accept=".pdf,image/*" multiple class="form-control" onchange="addCombineFiles(this.files)"></div>
    <div id="cmbListBox" style="display:flex;flex-direction:column;gap:6px;margin-bottom:12px;"></div>
    <div class="form-group"><label class="form-label">Tên tệp PDF sau khi gộp:</label><input id="cmbOutName" class="form-control" value="RinPDF_Gop_Ho_So.pdf"></div>
    <div id="cmbResBox"></div>`;
  document.getElementById("modalFooter").innerHTML = `<button class="btn btn-secondary" onclick="closeModal()">Đóng</button><button class="btn btn-primary" onclick="runCombineFiles()">📚 Gộp tệp ngay</button>`;
  document.getElementById("appModal").classList.add("open");
}
function addCombineFiles(fl) { combineList = combineList.concat(Array.from(fl)); renderCombineList(); }
function renderCombineList() {
  const box = document.getElementById("cmbListBox");
  box.innerHTML = combineList.map((f, i) => `
    <div class="list-card" style="display:flex;align-items:center;justify-content:space-between;cursor:default;">
      <span style="font-weight:600;overflow:hidden;text-overflow:ellipsis;white-space:nowrap;">${i+1}. ${f.name} (${(f.size/1024).toFixed(1)} KB)</span>
      <div style="display:flex;gap:3px;">
        ${i > 0 ? `<button class="t-btn" onclick="moveCmb(${i},-1)">▲</button>` : ""}
        ${i < combineList.length - 1 ? `<button class="t-btn" onclick="moveCmb(${i},1)">▼</button>` : ""}
        <button class="t-btn red" onclick="combineList.splice(${i},1);renderCombineList()">✕</button>
      </div>
    </div>`).join("");
}
function moveCmb(i, d) { [combineList[i], combineList[i+d]] = [combineList[i+d], combineList[i]]; renderCombineList(); }
async function runCombineFiles() {
  if (combineList.length < 2) { showToast("⚠️ Cần chọn ít nhất 2 tệp để gộp!"); return; }
  const fd = new FormData();
  combineList.forEach(f => fd.append("files", f));
  fd.append("output_name", document.getElementById("cmbOutName").value);
  showToast("⏳ Đang gộp các tệp thành PDF...");
  const r = await fetch("/api/tool/combine_files", { method: "POST", body: fd });
  const d = await r.json();
  if (!d.success) { showToast("❌ " + d.error); return; }
  document.getElementById("cmbResBox").innerHTML = `
    <div style="background:rgba(16,185,129,0.14);border:1.5px solid #10B981;border-radius:10px;padding:11px;">
      <div style="color:#10B981;font-weight:700;font-size:13px;margin-bottom:8px;">✅ ${d.message}</div>
      <div style="display:flex;gap:8px;flex-wrap:wrap;">
        <a class="btn btn-success" href="${d.download_url}" download="${d.filename}">⬇️ Tải về</a>
        <button class="btn btn-primary" onclick="closeModal(); openPdfByPath('${encodeURIComponent(d.saved_path)}', true)">📂 Mở ngay trong Tab</button>
      </div>
    </div>`;
}

function openConvertToPdfModal() {
  document.getElementById("modalTitle").innerHTML = `<span>📥</span><span>Chuyển đổi Word / Excel / PowerPoint / Ảnh / HTML sang PDF</span>`;
  document.getElementById("modalBody").innerHTML = `
    <div class="form-group"><label class="form-label">Chọn tệp nguồn (.DOCX, .DOC, .XLSX, .PPTX, .JPG, .PNG, .HTML, .TXT):</label>
      <input id="c2pFiles" type="file" multiple accept=".doc,.docx,.rtf,.odt,.xls,.xlsx,.ods,.ppt,.pptx,.html,.htm,.txt,image/*" class="form-control"></div>
    <div style="font-size:12px;color:var(--text-muted);margin-bottom:10px;">Ghi chú: Có thể chọn nhiều ảnh cùng lúc để gộp thành 1 tệp PDF chuẩn A4. Tệp Office được chuyển trực tiếp qua Microsoft Office hoặc LibreOffice.</div>
    <div id="c2pRes"></div>`;
  document.getElementById("modalFooter").innerHTML = `<button class="btn btn-secondary" onclick="closeModal()">Đóng</button><button class="btn btn-primary" id="btnRunC2p" onclick="runConvertToPdf()">📥 Chuyển sang PDF</button>`;
  document.getElementById("appModal").classList.add("open");
}
async function runConvertToPdf() {
  const inp = document.getElementById("c2pFiles");
  if (!inp.files || !inp.files.length) { showToast("⚠️ Vui lòng chọn tệp!"); return; }
  const btn = document.getElementById("btnRunC2p"); btn.disabled = true; btn.textContent = "⏳ Đang chuyển đổi...";
  const fd = new FormData(); Array.from(inp.files).forEach(f => fd.append("files", f));
  const r = await fetch("/api/tool/convert_to_pdf", { method: "POST", body: fd });
  const d = await r.json();
  btn.disabled = false; btn.textContent = "📥 Chuyển sang PDF";
  if (!d.success) { document.getElementById("c2pRes").innerHTML = `<div style="color:#EF4444;font-weight:700;font-size:12.5px;">❌ ${d.error}</div>`; return; }
  document.getElementById("c2pRes").innerHTML = `
    <div style="background:rgba(16,185,129,0.14);border:1.5px solid #10B981;border-radius:10px;padding:11px;">
      <div style="color:#10B981;font-weight:700;font-size:13px;margin-bottom:8px;">✅ ${d.message}</div>
      <div style="display:flex;gap:8px;flex-wrap:wrap;">
        <a class="btn btn-success" href="${d.download_url}" download="${d.filename}">⬇️ Tải về</a>
        <button class="btn btn-primary" onclick="closeModal(); openPdfByPath('${encodeURIComponent(d.saved_path)}', true)">📂 Mở ngay trong RinPDF</button>
      </div>
    </div>`;
}

function openExtractPagesModal() {
  const st = getDoc(); if (!st) { showToast("⚠️ Hãy mở tệp PDF trước!"); return; }
  document.getElementById("modalTitle").innerHTML = `<span>📤</span><span>Trích xuất trang ra tệp PDF riêng</span>`;
  document.getElementById("modalBody").innerHTML = `
    <div class="form-group"><label class="form-label">Nhập các trang cần trích xuất (tổng ${st.info.page_count} trang):</label>
      <input id="extRange" class="form-control" value="${st.currentPage + 1}" placeholder="VD: 1-3, 5, 8"></div>
    <div id="extRes"></div>`;
  document.getElementById("modalFooter").innerHTML = `<button class="btn btn-secondary" onclick="closeModal()">Đóng</button><button class="btn btn-primary" onclick="runExtractPages()">📤 Trích xuất ngay</button>`;
  document.getElementById("appModal").classList.add("open");
}
async function runExtractPages() {
  const st = getDoc(); if (!st) return;
  const r = await fetch(`/api/doc/${st.info.doc_id}/extract_pages`, { method: "POST", headers: {"Content-Type":"application/json"}, body: JSON.stringify({ range: document.getElementById("extRange").value }) });
  const d = await r.json();
  if (!d.success) { showToast("❌ " + d.error); return; }
  document.getElementById("extRes").innerHTML = `<div style="background:rgba(16,185,129,0.14);border:1.5px solid #10B981;border-radius:10px;padding:11px;">
    <div style="color:#10B981;font-weight:700;margin-bottom:8px;">✅ ${d.message}</div>
    <a class="btn btn-success" href="${d.download_url}" download="${d.filename}">⬇️ Tải về</a>
    <button class="btn btn-primary" onclick="closeModal(); openPdfByPath('${encodeURIComponent(d.saved_path)}', true)">📂 Mở ngay</button></div>`;
}

function openBackgroundModal() {
  if (!getDoc()) { showToast("⚠️ Hãy mở tệp PDF trước!"); return; }
  document.getElementById("modalTitle").innerHTML = `<span>🎨</span><span>Thêm màu nền cho toàn bộ trang PDF</span>`;
  document.getElementById("modalBody").innerHTML = `
    <div class="form-grid">
      <div class="form-group"><label class="form-label">Chọn màu nền:</label><input id="bgCol" type="color" value="#FEF9C3" class="form-control" style="height:40px;padding:2px;"></div>
      <div class="form-group"><label class="form-label">Độ đậm màu nền (0.1 - 0.8):</label><input id="bgOp" type="number" step="0.05" min="0.05" max="0.9" value="0.30" class="form-control"></div>
    </div>`;
  document.getElementById("modalFooter").innerHTML = `<button class="btn btn-secondary" onclick="closeModal()">Hủy</button><button class="btn btn-primary" onclick="runApplyBackground()">🎨 Áp dụng màu nền</button>`;
  document.getElementById("appModal").classList.add("open");
}
async function runApplyBackground() {
  const st = getDoc(); if (!st) return;
  const r = await fetch(`/api/doc/${st.info.doc_id}/apply_background`, { method: "POST", headers: {"Content-Type":"application/json"}, body: JSON.stringify({ color: document.getElementById("bgCol").value, opacity: document.getElementById("bgOp").value }) });
  const d = await r.json(); closeModal();
  if (d.success) { markDocDirty(st); renderThumbnails(); loadPage(st.currentPage); showToast("🎨 " + d.message); }
}

function openSaveOtherModal() {
  if (!getDoc()) { showToast("⚠️ Hãy mở tệp PDF trước!"); return; }
  document.getElementById("modalTitle").innerHTML = `<span>🛡️</span><span>Lưu dưới dạng PDF khác</span>`;
  document.getElementById("modalBody").innerHTML = `
    <div style="display:flex;flex-direction:column;gap:9px;">
      <button class="suite-item" style="border:1px solid var(--border);" onclick="closeModal(); openCompressModal()"><span class="suite-ico amber">🗜️</span><span><b>PDF giảm dung lượng</b> — Nén tối ưu để gửi email & nộp hồ sơ</span></button>
      <button class="suite-item" style="border:1px solid var(--border);" onclick="closeModal(); runFlattenPdf()"><span class="suite-ico">🧱</span><span><b>PDF làm phẳng chỉ đọc (Flatten)</b> — Khóa cứng chữ ký, con dấu & biểu mẫu chống sửa</span></button>
      <button class="suite-item" style="border:1px solid var(--border);" onclick="closeModal(); scrubDocumentMetadata()"><span class="suite-ico blue">🧹</span><span><b>PDF sạch siêu dữ liệu</b> — Xóa thông tin tác giả/phần mềm ẩn</span></button>
    </div>`;
  document.getElementById("modalFooter").innerHTML = `<button class="btn btn-secondary" onclick="closeModal()">Đóng</button>`;
  document.getElementById("appModal").classList.add("open");
}

async function runFlattenPdf() {
  const st = getDoc(); if (!st) { showToast("⚠️ Hãy mở tệp PDF trước!"); return; }
  showToast("⏳ Đang làm phẳng PDF chỉ đọc (khóa cứng mọi lớp)...");
  const r = await fetch(`/api/doc/${st.info.doc_id}/flatten_pdf`, { method: "POST", headers: {"Content-Type":"application/json"}, body: JSON.stringify({ dpi: 180 }) });
  const d = await r.json();
  if (!d.success) { showToast("❌ " + d.error); return; }
  const a = document.createElement("a"); a.href = d.download_url; a.download = d.filename; a.click();
  showToast("🧱 " + d.message);
}

// ==================== STANDARD MODALS (INSERT, ENHANCE, OCR, COMPRESS, WATERMARK, STAMP, HF, META, PROTECT, UNLOCK) ====================
function showRegionCaptureModal(data, isOcr) {
  document.getElementById("modalTitle").innerHTML = isOcr ? `<span>📷</span><span>Đọc chữ vùng chọn (${data.engine})</span>` : `<span>📸</span><span>Ảnh chụp vùng chọn (PNG)</span>`;
  document.getElementById("modalBody").innerHTML = `
    <div style="text-align:center;background:var(--bg-panel);border:1px solid var(--border);border-radius:10px;padding:10px;margin-bottom:10px;">
      <img src="${data.data_url}" style="max-width:100%;max-height:220px;border-radius:4px;"></div>
    ${isOcr ? `<div class="form-group" style="margin-bottom:0;"><label class="form-label">Văn bản đã nhận dạng:</label><textarea id="snapOcrTxt" class="code-area" style="height:165px;">${(data.text||'').replace(/</g,'&lt;')}</textarea></div>` : ""}`;
  document.getElementById("modalFooter").innerHTML = `
    <a class="btn btn-success" href="${data.data_url}" download="RinPDF_Snapshot.png">⬇️ Tải ảnh PNG</a>
    ${isOcr ? `<button class="btn btn-primary" onclick="navigator.clipboard.writeText(document.getElementById('snapOcrTxt').value); showToast('📋 Đã sao chép!')">📋 Sao chép chữ</button>` : ""}
    <button class="btn btn-secondary" onclick="closeModal()">Đóng</button>`;
  document.getElementById("appModal").classList.add("open");
}

function openInsertPageModal(targetIdx, defaultPos) {
  const st = getDoc(); if (!st) { showToast("⚠️ Hãy mở tệp PDF trước!"); return; }
  const tgt = (typeof targetIdx === "number" && !isNaN(targetIdx)) ? targetIdx : st.currentPage;
  const pos = defaultPos || "after";
  const opts = st.info.pages.map(p => `<option value="${p.index}" ${p.index===tgt?'selected':''}>Trang ${p.index+1}</option>`).join("");
  document.getElementById("modalTitle").innerHTML = `<span>📄</span><span>Chèn thêm trang PDF, Hình ảnh hoặc Trang trắng</span>`;
  document.getElementById("modalBody").innerHTML = `
    <div class="sub-card"><div class="sub-title">📍 Vị trí chèn</div>
      <div class="form-grid" style="margin-bottom:0;">
        <div class="form-group" style="margin-bottom:0;"><label class="form-label">Vị trí:</label>
          <select id="insPos" class="form-control"><option value="before" ${pos==='before'?'selected':''}>Lên TRÊN trang chọn</option><option value="after" ${pos==='after'?'selected':''}>Xuống DƯỚI (xen giữa)</option><option value="start" ${pos==='start'?'selected':''}>ĐẦU tài liệu</option><option value="end" ${pos==='end'?'selected':''}>CUỐI tài liệu</option></select></div>
        <div class="form-group" style="margin-bottom:0;"><label class="form-label">Trang mốc:</label><select id="insTgt" class="form-control">${opts}</select></div>
      </div></div>
    <div class="form-group"><label class="form-label">Khổ giấy khi chèn Ảnh:</label><select id="insFit" class="form-control"><option value="a4" selected>Tự căn khổ A4</option><option value="fit">Kích thước gốc</option></select></div>
    <div style="display:grid;grid-template-columns:1fr 1fr 1fr;gap:10px;">
      <button class="btn btn-primary" style="justify-content:center;padding:12px;flex-direction:column;" onclick="pickInsertFile('pdf')"><span style="font-size:20px;">📕</span><span>Chèn PDF</span></button>
      <button class="btn btn-success" style="justify-content:center;padding:12px;flex-direction:column;" onclick="pickInsertFile('image')"><span style="font-size:20px;">🖼️</span><span>Chèn Ảnh</span></button>
      <button class="btn btn-secondary" style="justify-content:center;padding:12px;flex-direction:column;" onclick="insertBlankPageNow()"><span style="font-size:20px;">📃</span><span>Trang trắng A4</span></button>
    </div>`;
  document.getElementById("modalFooter").innerHTML = `<button class="btn btn-secondary" onclick="closeModal()">Đóng</button>`;
  document.getElementById("appModal").classList.add("open");
}
function pickInsertFile(kind) {
  pendingInsertCfg = { target_page: parseInt(document.getElementById("insTgt").value||0), position: document.getElementById("insPos").value||"after", img_fit: document.getElementById("insFit").value||"a4" };
  const inp = document.getElementById("insertAnyInput"); inp.accept = kind === "pdf" ? ".pdf" : "image/*"; inp.value = ""; closeModal(); inp.click();
}
async function insertBlankPageNow() {
  const st = getDoc(); if (!st) return;
  const fd = new FormData(); fd.append("mode", "blank"); fd.append("target_page", document.getElementById("insTgt").value); fd.append("position", document.getElementById("insPos").value);
  const r = await fetch(`/api/doc/${st.info.doc_id}/insert_pages`, { method: "POST", body: fd });
  const d = await r.json(); closeModal();
  if (d.success) { shiftMetaOnInsert(st, d.inserted_at, 1); st.info = d; markDocDirty(st); renderThumbnails(); if (document.getElementById("organizeOverlay").classList.contains("active")) renderOrganizeGrid(); else loadPage(d.inserted_at); showToast("📃 Đã chèn trang trắng A4!"); }
}
async function handleInsertAnyFiles(input) { if (!input.files || !input.files.length) return; await executeInsertFiles(input.files, pendingInsertCfg.target_page, pendingInsertCfg.position, pendingInsertCfg.img_fit); input.value = ""; }
async function executeInsertFiles(fileList, targetPage, position, imgFit) {
  const st = getDoc(); if (!st) return;
  const fd = new FormData(); fd.append("mode", "auto"); fd.append("target_page", targetPage); fd.append("position", position); fd.append("img_fit", imgFit||"a4");
  Array.from(fileList).forEach(f => fd.append("files", f));
  showToast("⏳ Đang chèn trang...");
  const r = await fetch(`/api/doc/${st.info.doc_id}/insert_pages`, { method: "POST", body: fd });
  const d = await r.json();
  if (d.success) { shiftMetaOnInsert(st, d.inserted_at, d.inserted_count||1); st.info = d; markDocDirty(st); renderThumbnails(); if (document.getElementById("organizeOverlay").classList.contains("active")) renderOrganizeGrid(); else loadPage(d.inserted_at); showToast(`✅ Đã chèn ${d.inserted_count} trang!`); }
  else showToast("❌ " + d.error);
}

function triggerReplacePage() { if (!getDoc()) { showToast("⚠️ Hãy mở tệp PDF trước!"); return; } const i = document.getElementById("replacePageInput"); i.value = ""; i.click(); }
async function handleReplacePageFile(input) {
  const st = getDoc(); if (!st || !input.files[0]) return;
  const fd = new FormData(); fd.append("page_idx", st.currentPage); fd.append("file", input.files[0]);
  const r = await fetch(`/api/doc/${st.info.doc_id}/replace_page`, { method: "POST", body: fd });
  const d = await r.json();
  if (d.success) { st.info = d; markDocDirty(st); renderThumbnails(); loadPage(st.currentPage); showToast("🔁 Đã thay thế trang!"); }
}

function openEnhancePageModal() {
  const st = getDoc(); if (!st) { showToast("⚠️ Hãy mở tệp PDF trước!"); return; }
  document.getElementById("modalTitle").innerHTML = `<span>✨</span><span>Cải thiện chất lượng hình ảnh trang scan</span>`;
  document.getElementById("modalBody").innerHTML = `
    <div class="form-group"><label class="form-label">Chế độ xử lý:</label>
      <select id="enhMode" class="form-control"><option value="clean_scan" selected>Làm trắng nền ố xám & giữ màu con dấu đỏ / chữ ký xanh</option><option value="sharpen">Tăng nét & cân bằng màu CLAHE</option><option value="bw_crisp">Đen trắng siêu nét (cho bản scan mờ)</option></select></div>
    <div class="form-group"><label class="form-label">Độ phân giải:</label><select id="enhDpi" class="form-control"><option value="180">180 DPI</option><option value="220" selected>220 DPI</option><option value="280">280 DPI</option></select></div>
    <label style="font-size:13px;font-weight:600;"><input type="checkbox" id="enhAll"> Áp dụng cho TẤT CẢ ${st.info.page_count} trang</label>`;
  document.getElementById("modalFooter").innerHTML = `<button class="btn btn-secondary" onclick="closeModal()">Hủy</button><button class="btn btn-primary" onclick="runEnhancePage()">✨ Cải thiện ngay</button>`;
  document.getElementById("appModal").classList.add("open");
}
async function runEnhancePage() {
  const st = getDoc(); if (!st) return;
  const body = { page_idx: st.currentPage, mode: document.getElementById("enhMode").value, dpi: document.getElementById("enhDpi").value, apply_all: document.getElementById("enhAll").checked };
  closeModal(); showToast("✨ Đang cải thiện chất lượng trang...");
  const r = await fetch(`/api/doc/${st.info.doc_id}/enhance_page`, { method: "POST", headers: {"Content-Type":"application/json"}, body: JSON.stringify(body) });
  const d = await r.json();
  if (d.success) { st.info = d; markDocDirty(st); renderThumbnails(); loadPage(st.currentPage); showToast("✅ " + d.message); }
}

function openOcrModal(defaultScope) {
  const st = getDoc(); if (!st) { showToast("⚠️ Hãy mở tệp PDF trước!"); return; }
  document.getElementById("modalTitle").innerHTML = `<span>🔍</span><span>Quét & Nhận dạng văn bản OCR Chuyên nghiệp</span>`;
  document.getElementById("modalBody").innerHTML = `
    <div class="sub-card">
      <div class="sub-title">🎯 Chọn chức năng OCR</div>
      <label style="display:flex;align-items:flex-start;gap:8px;font-size:12.8px;font-weight:600;margin-bottom:9px;cursor:pointer;">
        <input type="radio" name="ocrActionMode" value="searchable" checked style="margin-top:3px;">
        <span><b>Tạo lớp chữ ẩn trực tiếp trên PDF (Searchable PDF — Đúng chuẩn Adobe OCR)</b><br>
        <span style="font-size:11.6px;color:var(--text-muted);font-weight:500;">Nhúng lớp văn bản Tiếng Việt vào tệp PDF scan hiện tại để Tìm kiếm (Ctrl+F), bôi đen sao chép chữ và đọc trên mọi trình đọc PDF!</span></span>
      </label>
      <label style="display:flex;align-items:flex-start;gap:8px;font-size:12.8px;font-weight:600;cursor:pointer;">
        <input type="radio" name="ocrActionMode" value="extract" style="margin-top:3px;">
        <span><b>Trích xuất văn bản OCR đa luồng tốc độ cao (Copy / Xuất .TXT & .DOCX)</b><br>
        <span style="font-size:11.6px;color:var(--text-muted);font-weight:500;">Đọc toàn bộ văn bản, số liệu từ trang chụp/scan để sao chép nhanh hoặc tải ra tệp Word / TXT.</span></span>
      </label>
    </div>
    <div class="form-grid">
      <div class="form-group"><label class="form-label">Phạm vi xử lý:</label><select id="ocrScope" class="form-control"><option value="page" ${defaultScope==='page'?'selected':''}>Trang hiện tại (Trang ${st.currentPage+1})</option><option value="all" ${defaultScope==='all'?'selected':''}>Toàn bộ (${st.info.page_count} trang)</option></select></div>
      <div class="form-group"><label class="form-label">Động cơ OCR:</label><select id="ocrEngineSel" class="form-control"><option value="tesseract" ${sysStatus.engines && sysStatus.engines.ocr ? 'selected' : ''}>Tesseract OCR Offline (Tạo khung từ chính xác, nhanh)</option><option value="gemini" ${!(sysStatus.engines && sysStatus.engines.ocr) ? 'selected' : ''}>AI Vision Gemini song song (Chính xác nhất cho ảnh chụp mờ)</option></select></div>
    </div><div id="ocrOutWrap"></div>`;
  document.getElementById("modalFooter").innerHTML = `<button class="btn btn-secondary" onclick="closeModal()">Đóng</button><button class="btn btn-primary" id="btnRunOcr" onclick="executeDocOcr('')">🔍 Thực hiện OCR ngay</button>`;
  document.getElementById("appModal").classList.add("open");
}

async function executeDocOcr(exportFmt) {
  const st = getDoc(); if (!st) return;
  const modeEl = document.querySelector('input[name="ocrActionMode"]:checked');
  const mode = exportFmt ? "extract" : (modeEl ? modeEl.value : "searchable");
  const scope = document.getElementById("ocrScope").value;
  const engine = document.getElementById("ocrEngineSel").value;
  const btn = document.getElementById("btnRunOcr");
  btn.disabled = true; btn.textContent = "⏳ Đang chạy OCR đa luồng...";

  try {
    if (mode === "searchable") {
      const r = await fetch(`/api/doc/${st.info.doc_id}/ocr_make_searchable`, {
        method: "POST", headers: {"Content-Type":"application/json"},
        body: JSON.stringify({ scope, page_idx: st.currentPage, engine })
      });
      const d = await r.json();
      btn.disabled = false; btn.textContent = "🔍 Thực hiện OCR lại";
      if (!d.success) { document.getElementById("ocrOutWrap").innerHTML = `<div style="color:#EF4444;font-weight:700;">❌ ${d.error}</div>`; return; }
      st.info = d; markDocDirty(st); renderThumbnails(); loadPage(st.currentPage);
      document.getElementById("ocrOutWrap").innerHTML = `<div style="background:rgba(16,185,129,0.14);border:1.5px solid #10B981;border-radius:10px;padding:11px;font-size:12.6px;color:#10B981;font-weight:700;">✅ ${d.message}<br><span style="color:var(--text-sub);font-weight:500;">Bấm <b>Ctrl+S</b> để lưu lớp chữ OCR vĩnh viễn vào tệp PDF!</span></div>`;
      showToast("✅ " + d.message);
      return;
    }

    const r = await fetch(`/api/doc/${st.info.doc_id}/ocr_doc`, {
      method: "POST", headers: {"Content-Type":"application/json"},
      body: JSON.stringify({ scope, page_idx: st.currentPage, engine, export_format: exportFmt || "" })
    });
    const d = await r.json();
    btn.disabled = false; btn.textContent = "🔍 Thực hiện OCR lại";
    if (!d.success) {
      if (d.need_api_key) {
        openQuickGeminiKeyPrompt(() => openOcrModal(scope));
        return;
      }
      document.getElementById("ocrOutWrap").innerHTML = `<div style="color:#EF4444;font-weight:700;">❌ ${d.error}</div>`;
      return;
    }
    if (exportFmt && d.download_url) {
      const a = document.createElement("a"); a.href = d.download_url; a.download = d.filename; a.click();
      showToast("⬇️ Đã xuất tệp OCR: " + d.filename);
    }
    document.getElementById("ocrOutWrap").innerHTML = `
      <div style="font-size:12px;color:#10B981;font-weight:700;margin-bottom:6px;">✅ Hoàn tất (${d.engine})</div>
      <textarea id="ocrResultTxt" class="code-area">${(d.text||'').replace(/</g,'&lt;')}</textarea>
      <div style="margin-top:8px;display:flex;gap:7px;flex-wrap:wrap;">
        <button class="btn btn-success" onclick="navigator.clipboard.writeText(document.getElementById('ocrResultTxt').value); showToast('📋 Đã sao chép!')">📋 Sao chép</button>
        <button class="btn btn-secondary" onclick="executeDocOcr('txt')">⬇️ Xuất .TXT</button>
        <button class="btn btn-primary" onclick="executeDocOcr('docx')">⬇️ Xuất .DOCX</button>
      </div>`;
  } catch (err) {
    btn.disabled = false; btn.textContent = "🔍 Thực hiện OCR ngay";
    document.getElementById("ocrOutWrap").innerHTML = `<div style="color:#EF4444;font-weight:700;">❌ ${err.message}</div>`;
  }
}

function openOcrLangModal() {
  document.getElementById("modalTitle").innerHTML = `<span>🔍</span><span>Động cơ & Ngôn ngữ OCR mặc định</span>`;
  document.getElementById("modalBody").innerHTML = `
    <div class="form-group"><label class="form-label">Động cơ ưu tiên:</label><select id="cfgOcrEng" class="form-control"><option value="gemini" ${sysStatus.ocr_engine==='gemini'?'selected':''}>AI Vision Gemini (${sysStatus.gemini_model||'gemini-3.8-flash'} — Đã tích hợp sẵn Key)</option><option value="tesseract" ${sysStatus.ocr_engine==='tesseract'?'selected':''}>Tesseract OCR Offline (Không cần mạng)</option></select></div>
    <div class="form-group"><label class="form-label">Ngôn ngữ Tesseract:</label><select id="cfgOcrLang" class="form-control"><option value="vie+eng" ${sysStatus.ocr_lang==='vie+eng'?'selected':''}>Tiếng Việt + Tiếng Anh</option><option value="vie" ${sysStatus.ocr_lang==='vie'?'selected':''}>Chỉ Tiếng Việt</option><option value="eng" ${sysStatus.ocr_lang==='eng'?'selected':''}>Chỉ Tiếng Anh</option></select></div>`;
  document.getElementById("modalFooter").innerHTML = `<button class="btn btn-secondary" onclick="closeModal()">Hủy</button><button class="btn btn-primary" onclick="saveOcrPref()">💾 Áp dụng</button>`;
  document.getElementById("appModal").classList.add("open");
}
async function saveOcrPref() {
  const ocr_engine = document.getElementById("cfgOcrEng").value, ocr_lang = document.getElementById("cfgOcrLang").value;
  await fetch("/api/settings", { method: "POST", headers: {"Content-Type":"application/json"}, body: JSON.stringify({ ocr_engine, ocr_lang }) });
  sysStatus.ocr_engine = ocr_engine; sysStatus.ocr_lang = ocr_lang; updateOcrBadge(); closeModal(); showToast("✅ Đã lưu cài đặt OCR!");
}

function openCompressModal() {
  if (!getDoc()) { showToast("⚠️ Hãy mở tệp PDF trước!"); return; }
  document.getElementById("modalTitle").innerHTML = `<span>🗜️</span><span>Nén giảm dung lượng PDF</span>`;
  document.getElementById("modalBody").innerHTML = `
    <div class="form-group"><label class="form-label">Mức nén:</label><select id="cmpLvl" class="form-control"><option value="low">Nén nhẹ (Giữ 100% chất lượng)</option><option value="medium" selected>Nén cân bằng (Khuyên dùng)</option><option value="high">Nén tối đa (Siêu nhẹ cho scan nặng)</option></select></div><div id="cmpRes"></div>`;
  document.getElementById("modalFooter").innerHTML = `<button class="btn btn-secondary" onclick="closeModal()">Đóng</button><button class="btn btn-primary" onclick="runCompressDoc()">🗜️ Nén ngay</button>`;
  document.getElementById("appModal").classList.add("open");
}
async function runCompressDoc() {
  const st = getDoc(); if (!st) return;
  const r = await fetch(`/api/doc/${st.info.doc_id}/compress_doc`, { method: "POST", headers: {"Content-Type":"application/json"}, body: JSON.stringify({ level: document.getElementById("cmpLvl").value }) });
  const d = await r.json();
  if (!d.success) { showToast("❌ " + d.error); return; }
  document.getElementById("cmpRes").innerHTML = `<div style="background:rgba(16,185,129,0.14);border:1.5px solid #10B981;border-radius:10px;padding:11px;"><div style="color:#10B981;font-weight:700;margin-bottom:8px;">✅ ${d.message}</div><a class="btn btn-success" href="${d.download_url}" download="${d.filename}">⬇️ Tải tệp đã nén</a></div>`;
}

let wmLogoFile = null;
function openWatermarkModal() {
  if (!getDoc()) { showToast("⚠️ Hãy mở tệp PDF trước!"); return; }
  wmLogoFile = null;
  document.getElementById("modalTitle").innerHTML = `<span>🛡️</span><span>Đóng dấu Bản quyền (Logo tự động xóa phông & bế tỉa)</span>`;
  document.getElementById("modalBody").innerHTML = `
    <div class="sub-card"><div class="sub-title">1. Logo bản quyền riêng (Tự động xóa phông nền nhẹ & bế tỉa đều đẹp)</div>
      <input type="file" accept="image/*" class="form-control" style="width:100%;margin-bottom:8px;" onchange="wmLogoFile=this.files[0]; previewWmLogo()">
      <div class="form-grid">
        <div class="form-group"><label class="form-label">Độ nhạy xóa phông: <span id="wmSL">34</span></label><input id="wmSens" type="range" min="0" max="90" value="34" oninput="document.getElementById('wmSL').textContent=this.value; previewWmLogo()"></div>
        <div class="form-group"><label class="form-label">Độ mờ Logo: <span id="wmOL">28%</span></label><input id="wmOp" type="range" min="10" max="100" value="28" oninput="document.getElementById('wmOL').textContent=this.value+'%'; previewWmLogo()"></div>
        <div class="form-group"><label class="form-label">Vị trí đặt Logo:</label><select id="wmPos" class="form-control"><option value="center">Chính giữa trang</option><option value="tile">Lưới chéo toàn trang (2×3)</option><option value="top_right">Trên - Phải</option><option value="bottom_right">Dưới - Phải</option><option value="top_left">Trên - Trái</option><option value="bottom_left">Dưới - Trái</option></select></div>
        <div class="form-group"><label class="form-label">Kích thước (%) & Góc xoay:</label><div style="display:flex;gap:6px;"><input id="wmScale" type="number" value="36" min="10" max="80" class="form-control" style="width:50%;"><input id="wmAngle" type="number" value="0" min="-180" max="180" class="form-control" style="width:50%;" onchange="previewWmLogo()"></div></div>
      </div>
      <label style="font-size:12.2px;font-weight:600;"><input type="checkbox" id="wmInner" onchange="previewWmLogo()"> Xóa luôn nền trắng bên trong khung/chữ</label>
      <div class="logo-preview" id="wmLogoPreview"><span style="font-size:12px;color:#64748B;">Chọn logo để xem trước tách nền & bế tỉa Realtime</span></div>
    </div>
    <div class="sub-card" style="margin-bottom:0;"><div class="sub-title">2. Dòng chữ bản quyền chéo (Tùy chọn)</div>
      <div class="form-grid" style="margin-bottom:0;"><input id="wmText" class="form-control" placeholder="VD: BẢN LƯU NỘI BỘ - BQLDA ĐỒNG NAI"><input id="wmCol" type="color" value="#DC2626" class="form-control" style="height:38px;padding:2px;"></div>
    </div>`;
  document.getElementById("modalFooter").innerHTML = `<button class="btn btn-secondary" onclick="closeModal()">Hủy</button><button class="btn btn-primary" onclick="applyWatermarkDoc()">🛡️ Đóng dấu toàn tài liệu</button>`;
  document.getElementById("appModal").classList.add("open");
}
async function previewWmLogo() {
  if (!wmLogoFile) return;
  const fd = new FormData(); fd.append("logo", wmLogoFile); fd.append("sensitivity", document.getElementById("wmSens").value); fd.append("remove_inner", document.getElementById("wmInner").checked); fd.append("opacity", (parseInt(document.getElementById("wmOp").value)/100).toFixed(2)); fd.append("angle", document.getElementById("wmAngle").value||0);
  const r = await fetch("/api/tool/clean_logo_preview", { method: "POST", body: fd });
  const d = await r.json(); if (d.success) document.getElementById("wmLogoPreview").innerHTML = `<img src="${d.data_url}">`;
}
async function applyWatermarkDoc() {
  const st = getDoc(); if (!st) return;
  const fd = new FormData(); if (wmLogoFile) fd.append("logo", wmLogoFile);
  fd.append("sensitivity", document.getElementById("wmSens").value); fd.append("remove_inner", document.getElementById("wmInner").checked);
  fd.append("opacity", (parseInt(document.getElementById("wmOp").value)/100).toFixed(2)); fd.append("scale_pct", document.getElementById("wmScale").value);
  fd.append("position", document.getElementById("wmPos").value); fd.append("angle", document.getElementById("wmAngle").value||0);
  fd.append("text", document.getElementById("wmText").value); fd.append("color", document.getElementById("wmCol").value);
  const r = await fetch(`/api/doc/${st.info.doc_id}/apply_watermark`, { method: "POST", body: fd });
  const d = await r.json(); closeModal();
  if (d.success) { markDocDirty(st); renderThumbnails(); loadPage(st.currentPage); showToast("🛡️ " + d.message); } else showToast("❌ " + d.error);
}

function openStampModal() {
  if (!getDoc()) { showToast("⚠️ Hãy mở tệp PDF trước!"); return; }
  const today = new Date().toLocaleDateString("vi-VN");
  const presets = [{t:"ĐÃ DUYỆT",c:"#16A34A"},{t:"BẢN SAO Y BẢN CHÍNH",c:"#DC2626"},{t:"MẬT",c:"#B91C1C"},{t:"KHẨN",c:"#EA580C"},{t:"ĐÃ KIỂM TRA",c:"#2563EB"},{t:"LƯU HỒ SƠ",c:"#7C3AED"}];
  document.getElementById("modalTitle").innerHTML = `<span>📌</span><span>Thêm Dấu Hành Chính (Stamp)</span>`;
  document.getElementById("modalBody").innerHTML = `
    <div style="display:grid;grid-template-columns:1fr 1fr;gap:8px;margin-bottom:12px;">
      ${presets.map(p => `<button class="btn" style="border:2px solid ${p.c};color:${p.c};background:var(--bg-panel);justify-content:center;" onclick="placeStamp('${p.t}','Ngày ${today}','${p.c}')">${p.t}</button>`).join("")}
    </div>
    <div class="sub-card" style="margin-bottom:0;"><div class="sub-title">Hoặc tự tạo nội dung dấu riêng:</div>
      <div class="form-grid"><input id="stTxt" class="form-control" value="ĐÃ TIẾP NHẬN"><input id="stSub" class="form-control" value="Ngày ${today}"></div>
      <div style="display:flex;align-items:center;gap:10px;"><span class="form-label">Màu mực:</span><input type="color" id="stCol" value="#DC2626"><button class="btn btn-primary" style="margin-left:auto;" onclick="placeStamp(document.getElementById('stTxt').value, document.getElementById('stSub').value, document.getElementById('stCol').value)">📌 Chèn dấu</button></div>
    </div>`;
  document.getElementById("modalFooter").innerHTML = `<button class="btn btn-secondary" onclick="closeModal()">Đóng</button>`;
  document.getElementById("appModal").classList.add("open");
}
function placeStamp(t, s, c) { const anns = getPageAnns(); anns.push({ type: "stamp", text: t||"ĐÃ DUYỆT", sub: s||"", color: c||"#DC2626", x: 0.56, y: 0.14, w: 0.32, h: 0.095 }); selectedAnnIdx = anns.length - 1; closeModal(); markDocDirty(); renderCommentsPanel(); setTool("select", true); syncOverlaySize(); redrawOverlay(); showToast("📌 Đã chèn dấu — kéo di chuyển hoặc kéo 4 góc để chỉnh cỡ!"); }

function openHeaderFooterModal() {
  if (!getDoc()) { showToast("⚠️ Hãy mở tệp PDF trước!"); return; }
  document.getElementById("modalTitle").innerHTML = `<span>📑</span><span>Đầu trang, Chân trang & Đánh số trang</span>`;
  document.getElementById("modalBody").innerHTML = `
    <div class="form-group"><label class="form-label">Đầu trang (Header):</label><input id="hfH" class="form-control" placeholder="VD: BQLDA ĐTXD CT Nông nghiệp TP. Đồng Nai"></div>
    <div class="form-group"><label class="form-label">Chân trang (Footer):</label><input id="hfF" class="form-control" placeholder="VD: Tài liệu lưu hành nội bộ"></div>
    <div class="form-grid">
      <div class="form-group"><label class="form-label">Vị trí đánh số trang:</label><select id="hfPos" class="form-control"><option value="bottom_center">Giữa chân trang</option><option value="bottom_right">Phải chân trang</option><option value="top_center">Giữa đầu trang</option></select></div>
      <div class="form-group"><label class="form-label">Màu chữ:</label><input id="hfCol" type="color" value="#334155" class="form-control" style="height:38px;padding:2px;"></div>
    </div>
    <label style="font-size:13px;font-weight:600;"><input type="checkbox" id="hfNum" checked> Tự động đánh số trang (Trang X / Y)</label>`;
  document.getElementById("modalFooter").innerHTML = `<button class="btn btn-secondary" onclick="closeModal()">Hủy</button><button class="btn btn-primary" onclick="applyHFDoc()">✅ Áp dụng toàn tài liệu</button>`;
  document.getElementById("appModal").classList.add("open");
}
async function applyHFDoc() {
  const st = getDoc(); if (!st) return;
  const r = await fetch(`/api/doc/${st.info.doc_id}/apply_header_footer`, { method: "POST", headers: {"Content-Type":"application/json"}, body: JSON.stringify({ header_text: document.getElementById("hfH").value, footer_text: document.getElementById("hfF").value, add_page_num: document.getElementById("hfNum").checked, num_pos: document.getElementById("hfPos").value, color: document.getElementById("hfCol").value }) });
  const d = await r.json(); closeModal();
  if (d.success) { markDocDirty(st); renderThumbnails(); loadPage(st.currentPage); showToast("✅ " + d.message); }
}

function openMetaModal() {
  const st = getDoc(); if (!st) { showToast("⚠️ Hãy mở tệp PDF trước!"); return; }
  const m = st.info.metadata || {};
  document.getElementById("modalTitle").innerHTML = `<span>🏷️</span><span>Soạn siêu dữ liệu (Metadata)</span>`;
  document.getElementById("modalBody").innerHTML = `
    <div class="form-grid">
      <div class="form-group"><label class="form-label">Tiêu đề:</label><input id="mT" class="form-control" value="${(m.title||'').replace(/"/g,'&quot;')}"></div>
      <div class="form-group"><label class="form-label">Tác giả:</label><input id="mA" class="form-control" value="${(m.author||'Tiến Phạm').replace(/"/g,'&quot;')}"></div>
      <div class="form-group"><label class="form-label">Chủ đề:</label><input id="mS" class="form-control" value="${(m.subject||'').replace(/"/g,'&quot;')}"></div>
      <div class="form-group"><label class="form-label">Từ khóa:</label><input id="mK" class="form-control" value="${(m.keywords||'').replace(/"/g,'&quot;')}"></div>
    </div>`;
  document.getElementById("modalFooter").innerHTML = `<button class="btn btn-secondary" onclick="closeModal()">Hủy</button><button class="btn btn-primary" onclick="saveMetaDoc()">💾 Lưu Metadata</button>`;
  document.getElementById("appModal").classList.add("open");
}
async function saveMetaDoc() {
  const st = getDoc(); if (!st) return;
  const r = await fetch(`/api/doc/${st.info.doc_id}/update_meta`, { method: "POST", headers: {"Content-Type":"application/json"}, body: JSON.stringify({ title: document.getElementById("mT").value, author: document.getElementById("mA").value, subject: document.getElementById("mS").value, keywords: document.getElementById("mK").value }) });
  const d = await r.json(); if (d.success) { st.info = d; markDocDirty(st); closeModal(); showToast("✅ " + d.message); }
}
async function scrubDocumentMetadata() {
  const st = getDoc(); if (!st || !confirm("Xóa sạch toàn bộ siêu dữ liệu ẩn khỏi tệp PDF này?")) return;
  const r = await fetch(`/api/doc/${st.info.doc_id}/update_meta`, { method: "POST", headers: {"Content-Type":"application/json"}, body: JSON.stringify({ scrub_all: true }) });
  const d = await r.json(); if (d.success) { st.info = d; markDocDirty(st); showToast("🧹 " + d.message); }
}

function openDocPropertiesModal() {
  const st = getDoc(); if (!st) { showToast("⚠️ Hãy mở tệp PDF trước!"); return; }
  const m = st.info.metadata || {}, p0 = st.info.pages[0] || {};
  document.getElementById("modalTitle").innerHTML = `<span>ℹ️</span><span>Thuộc tính tài liệu</span>`;
  document.getElementById("modalBody").innerHTML = `
    <div class="sub-card" style="font-size:13px;line-height:1.75;margin-bottom:0;">
      <div><b>Tên tệp:</b> ${st.info.filename}</div>
      <div><b>Đường dẫn gốc:</b> ${st.info.orig_disk_path || "(Mở từ trình chọn tệp)"}</div>
      <div><b>Dung lượng:</b> ${st.info.size_kb} KB • <b>Tổng số trang:</b> ${st.info.page_count} trang</div>
      <div><b>Kích thước trang 1:</b> ${p0.width_mm||0} × ${p0.height_mm||0} mm • <b>Ô biểu mẫu:</b> ${st.info.forms_count||0}</div>
      <div class="m-sep"></div>
      <div><b>Tiêu đề:</b> ${m.title || "—"}</div><div><b>Tác giả:</b> ${m.author || "—"}</div>
      <div><b>Chủ đề:</b> ${m.subject || "—"}</div><div><b>Trình tạo:</b> ${m.creator || m.producer || "—"}</div>
    </div>`;
  document.getElementById("modalFooter").innerHTML = `<button class="btn btn-secondary" onclick="openMetaModal()">✏️ Sửa Metadata</button><button class="btn btn-primary" onclick="closeModal()">Đóng</button>`;
  document.getElementById("appModal").classList.add("open");
}

function openProtectModal() {
  if (!getDoc()) { showToast("⚠️ Hãy mở tệp PDF trước!"); return; }
  document.getElementById("modalTitle").innerHTML = `<span>🔒</span><span>Bảo mật tài liệu bằng mật khẩu AES-256</span>`;
  document.getElementById("modalBody").innerHTML = `
    <div class="form-group"><label class="form-label">Mật khẩu mở tệp:</label><input id="prPw" type="password" class="form-control" placeholder="Nhập mật khẩu bảo vệ..."></div>
    <div style="display:flex;gap:18px;font-size:13px;font-weight:600;"><label><input type="checkbox" id="prPrint" checked> Cho phép in ấn</label><label><input type="checkbox" id="prCopy"> Cho phép sao chép chữ</label></div>`;
  document.getElementById("modalFooter").innerHTML = `<button class="btn btn-secondary" onclick="closeModal()">Hủy</button><button class="btn btn-primary" onclick="applyProtectDoc()">🔒 Mã hóa & Tải về</button>`;
  document.getElementById("appModal").classList.add("open");
}
async function applyProtectDoc() {
  const st = getDoc(); if (!st) return;
  const r = await fetch(`/api/doc/${st.info.doc_id}/protect_doc`, { method: "POST", headers: {"Content-Type":"application/json"}, body: JSON.stringify({ password: document.getElementById("prPw").value, allow_print: document.getElementById("prPrint").checked, allow_copy: document.getElementById("prCopy").checked }) });
  const d = await r.json(); if (!d.success) { showToast("❌ " + d.error); return; }
  closeModal(); const a = document.createElement("a"); a.href = d.download_url; a.download = d.filename; a.click(); showToast("🔒 " + d.message);
}

function openUnlockPdfModal() {
  document.getElementById("modalTitle").innerHTML = `<span>🔓</span><span>Mở khóa PDF (Gỡ khóa quyền & Khôi phục mật khẩu)</span>`;
  document.getElementById("modalBody").innerHTML = `
    <div class="form-group"><label class="form-label">Chọn tệp PDF bị khóa:</label><input id="unlFile" type="file" accept=".pdf" class="form-control"></div>
    <div class="form-group"><label class="form-label">Mật khẩu (bỏ trống để tự động gỡ quyền / dò khôi phục):</label><input id="unlPw" type="password" class="form-control"></div>
    <div class="form-group"><label class="form-label">Từ khóa gợi ý nhớ mang máng (cách nhau dấu phẩy):</label><input id="unlHints" class="form-control" placeholder="VD: dongnai, bqlda, 2026"></div>
    <label style="font-size:12.5px;font-weight:600;"><input type="checkbox" id="unlPins" checked> Quét mã PIN 4 số (0000–9999) & năm (1950–2035)</label>
    <div id="unlRes" style="margin-top:10px;"></div>`;
  document.getElementById("modalFooter").innerHTML = `<button class="btn btn-secondary" onclick="closeModal()">Đóng</button><button class="btn btn-primary" onclick="runUnlockPdf()">🔓 Mở khóa ngay</button>`;
  document.getElementById("appModal").classList.add("open");
}
async function runUnlockPdf() {
  const fi = document.getElementById("unlFile"); if (!fi.files[0]) { showToast("⚠️ Hãy chọn tệp PDF!"); return; }
  const fd = new FormData(); fd.append("file", fi.files[0]); fd.append("password", document.getElementById("unlPw").value); fd.append("hints", document.getElementById("unlHints").value); fd.append("try_pins", document.getElementById("unlPins").checked);
  const r = await fetch("/api/tool/unlock_pdf", { method: "POST", body: fd });
  const d = await r.json();
  if (!d.success) { document.getElementById("unlRes").innerHTML = `<div style="color:#EF4444;font-weight:700;">❌ ${d.error}</div>`; return; }
  document.getElementById("unlRes").innerHTML = `<div style="background:rgba(16,185,129,0.14);border:1.5px solid #10B981;border-radius:10px;padding:11px;"><div style="color:#10B981;font-weight:700;margin-bottom:8px;">✅ ${d.message}</div><a class="btn btn-success" href="${d.download_url}" download="${d.filename}">⬇️ Tải về</a> <button class="btn btn-primary" onclick="closeModal(); openPdfByPath('${encodeURIComponent(d.saved_path)}', true)">📂 Mở ngay</button></div>`;
}

// ==================== COMPARE, IMAGE, SIGNATURE, SAVE, FOLDER ====================
function toggleComparePdf() { if (!getDoc()) { showToast("⚠️ Hãy mở tệp PDF thứ 1 trước!"); return; } if (compareDoc) { closeCompare(); return; } const i = document.getElementById("comparePdfInput"); i.value = ""; i.click(); }
async function handleCompareFile(input) {
  if (!input.files[0]) return;
  const fd = new FormData(); fd.append("file", input.files[0]);
  const r = await fetch("/api/doc/open", { method: "POST", body: fd });
  const d = await r.json(); if (!d.success) { showToast("❌ " + d.error); return; }
  compareDoc = d; document.getElementById("compareTitle").textContent = "So sánh: " + d.filename;
  document.getElementById("compareBox").classList.add("active"); document.getElementById("btnCompare").classList.add("active");
  setViewMode("single", true); loadPage(getDoc().currentPage); showToast("⚖️ Đã bật So sánh 2 tệp PDF song song!");
}
function closeCompare() { compareDoc = null; document.getElementById("compareBox").classList.remove("active"); document.getElementById("btnCompare").classList.remove("active"); }

function triggerInsertImageOnPage() { if (!getDoc()) { showToast("⚠️ Hãy mở tệp PDF trước!"); return; } const i = document.getElementById("insertImgPageInput"); i.value = ""; i.click(); }
function handleInsertImgOnPage(input) {
  if (!input.files[0]) return;
  const rd = new FileReader();
  rd.onload = ev => { const anns = getPageAnns(); anns.push({ type: "image", src: ev.target.result, x: 0.24, y: 0.24, w: 0.28, h: 0.2 }); selectedAnnIdx = anns.length - 1; markDocDirty(); renderCommentsPanel(); setTool("select", true); syncOverlaySize(); redrawOverlay(); showToast("🖼️ Đã chèn ảnh!"); };
  rd.readAsDataURL(input.files[0]);
}

const sigCanvas = document.getElementById("sigCanvas"), sigCtx = sigCanvas.getContext("2d");
let sigDraw = false;
let sigHasStroke = false;

function _sigPointFromEvent(e) {
  const r = sigCanvas.getBoundingClientRect();
  const rw = Math.max(1, r.width), rh = Math.max(1, r.height);
  return {
    x: (e.clientX - r.left) * (sigCanvas.width / rw),
    y: (e.clientY - r.top) * (sigCanvas.height / rh)
  };
}
function _startSigStroke(e) {
  if (e.button !== undefined && e.button !== 0) return;
  sigDraw = true;
  sigHasStroke = true;
  const pt = _sigPointFromEvent(e);
  const swEl = document.getElementById("sigStrokeWidth");
  const lw = parseFloat((swEl && swEl.value) || "3.2") || 3.2;
  sigCtx.strokeStyle = document.getElementById("sigColor").value || "#1D4ED8";
  sigCtx.fillStyle = sigCtx.strokeStyle;
  sigCtx.lineWidth = lw;
  sigCtx.lineCap = "round";
  sigCtx.lineJoin = "round";
  sigCtx.beginPath();
  sigCtx.moveTo(pt.x, pt.y);
  sigCtx.lineTo(pt.x + 0.1, pt.y + 0.1);
  sigCtx.stroke();
}
function _moveSigStroke(e) {
  if (!sigDraw) return;
  const pt = _sigPointFromEvent(e);
  sigCtx.lineTo(pt.x, pt.y);
  sigCtx.stroke();
}
function _endSigStroke() { sigDraw = false; }

if (window.PointerEvent) {
  sigCanvas.addEventListener("pointerdown", e => {
    try { sigCanvas.setPointerCapture(e.pointerId); } catch (_) {}
    _startSigStroke(e);
  });
  sigCanvas.addEventListener("pointermove", _moveSigStroke);
  sigCanvas.addEventListener("pointerup", _endSigStroke);
  sigCanvas.addEventListener("pointercancel", _endSigStroke);
} else {
  sigCanvas.addEventListener("mousedown", _startSigStroke);
  sigCanvas.addEventListener("mousemove", _moveSigStroke);
}
window.addEventListener("mouseup", _endSigStroke);

function _exportTrimmedSigDataUrl() {
  const W = sigCanvas.width, H = sigCanvas.height;
  const imgData = sigCtx.getImageData(0, 0, W, H).data;
  let minX = W, minY = H, maxX = -1, maxY = -1;
  for (let y = 0; y < H; y++) {
    for (let x = 0; x < W; x++) {
      if (imgData[(y * W + x) * 4 + 3] > 8) {
        if (x < minX) minX = x;
        if (x > maxX) maxX = x;
        if (y < minY) minY = y;
        if (y > maxY) maxY = y;
      }
    }
  }
  if (maxX < minX || maxY < minY) return null;
  const pad = 8;
  const sx = Math.max(0, minX - pad), sy = Math.max(0, minY - pad);
  const sw = Math.min(W - sx, (maxX - minX + 1) + pad * 2);
  const sh = Math.min(H - sy, (maxY - minY + 1) + pad * 2);
  const tmp = document.createElement("canvas");
  tmp.width = Math.max(16, sw);
  tmp.height = Math.max(16, sh);
  tmp.getContext("2d").drawImage(sigCanvas, sx, sy, sw, sh, 0, 0, tmp.width, tmp.height);
  return { dataUrl: tmp.toDataURL("image/png"), width: tmp.width, height: tmp.height };
}

function _computeSigNormBox(imgW, imgH, st) {
  const pInfo = (st && st.info && st.info.pages && st.info.pages[st.currentPage]) || { width_pt: 595, height_pt: 842 };
  const pageAspect = (pInfo.width_pt || 595) / Math.max(1, (pInfo.height_pt || 842));
  const imgAspect = Math.max(0.25, Math.min(6.0, (imgW || 240) / Math.max(1, imgH || 100)));
  let w = 0.24;
  let h = (w * pageAspect) / imgAspect;
  if (h > 0.20) { h = 0.20; w = (h * imgAspect) / pageAspect; }
  if (h < 0.05) { h = 0.05; w = Math.min(0.45, (h * imgAspect) / pageAspect); }
  w = Math.max(0.08, Math.min(0.46, w));
  h = Math.max(0.04, Math.min(0.24, h));
  // Đặt chữ ký ngay trong vùng trang người dùng đang nhìn thấy (tránh nằm khuất ngoài màn hình ở đáy trang!)
  let yNorm = Math.max(0.04, 0.62 - h / 2);
  try {
    const pgWrap = document.getElementById("pageCanvasWrap");
    if (stageWrap && pgWrap) {
      const sRect = stageWrap.getBoundingClientRect();
      const pRect = pgWrap.getBoundingClientRect();
      if (pRect.height > 60 && sRect.height > 60) {
        const visTop = Math.max(pRect.top, sRect.top);
        const visBot = Math.min(pRect.bottom, sRect.bottom);
        if (visBot > visTop + 30) {
          const midY = ((visTop + visBot) / 2 - pRect.top) / pRect.height;
          yNorm = Math.min(Math.max(0.04, midY - h / 2), Math.max(0.04, 0.95 - h));
        }
      }
    }
  } catch (_) {}
  return { x: Math.max(0.04, Math.min(0.58, 0.92 - w)), y: yNorm, w, h };
}

function openSignatureModal() {
  const st = getDoc();
  if (!st) { showToast("⚠️ Hãy mở tệp PDF trước!"); return; }
  cancelTokenSignPlacement(false);
  cancelInlineText();
  closeOrganizeGrid(true);
  if (st.viewMode !== "single") setViewMode("single", true);
  clearSigCanvas();
  const fi = document.getElementById("sigFileInput");
  if (fi) fi.value = "";
  document.getElementById("sigModal").classList.add("open");
}

function closeSigModal() {
  sigDraw = false;
  document.getElementById("sigModal").classList.remove("open");
}

function clearSigCanvas() {
  sigHasStroke = false;
  sigDraw = false;
  sigCtx.clearRect(0, 0, sigCanvas.width, sigCanvas.height);
}

function startVisualHandSignPlacement(dataUrl, imgW, imgH) {
  const st = getDoc();
  if (!st || !dataUrl) return;
  dragState = null;
  closeSigModal();
  closeModal();
  closeOrganizeGrid(true);
  if (st.viewMode !== "single") setViewMode("single", true);
  const box = _computeSigNormBox(imgW, imgH, st);
  const im = new Image();
  im.onload = () => { syncOverlaySize(); redrawOverlay(); };
  im.onerror = () => { im._broken = true; };
  im.src = dataUrl;
  tokenSignDraft = {
    kind: "hand",
    placing: true,
    position_confirmed: false,
    page_idx: st.currentPage,
    src: dataUrl,
    sig_img_obj: im,
    x: box.x,
    y: box.y,
    w: box.w,
    h: box.h
  };
  setTool("select");
  updatePlacementBarText();
  document.getElementById("tokenSignBar").classList.add("open");
  syncOverlaySize();
  redrawOverlay();
  _syncDirtyStateToBackend(false);
  requestAnimationFrame(() => { syncOverlaySize(); redrawOverlay(); });
  showToast("📍 Kéo khung chữ ký tay đến đúng vị trí (có thể chuyển trang) rồi bấm '✓ Áp dụng vị trí'!");
}

function _insertHandSigDirect(dataUrl, imgW, imgH, toastMsg) {
  const st = getDoc();
  if (!st || !dataUrl) return;
  closeSigModal();
  closeOrganizeGrid(true);
  if (st.viewMode !== "single") setViewMode("single", true);
  const box = _computeSigNormBox(imgW, imgH, st);
  const anns = getPageAnns();
  anns.push({ type: "signature", src: dataUrl, x: box.x, y: box.y, w: box.w, h: box.h });
  getPageRedo().length = 0;
  selectedAnnIdx = anns.length - 1;
  markDocDirty(st);
  renderCommentsPanel();
  setTool("select", true);
  syncOverlaySize();
  redrawOverlay();
  showToast(toastMsg || "✒️ Đã chèn chữ ký tay — kéo thả di chuyển, kéo 4 góc để chỉnh cỡ, bấm Ctrl+S để lưu!");
}

function applyDrawnSignature(useVisualPlacement) {
  const st = getDoc();
  if (!st) { showToast("⚠️ Hãy mở tệp PDF trước!"); return; }
  const trimmed = sigHasStroke ? _exportTrimmedSigDataUrl() : null;
  if (!trimmed) {
    showToast("⚠️ Bạn chưa vẽ chữ ký trên khung trắng! Hãy vẽ chữ ký hoặc tải ảnh chữ ký bên dưới.");
    return;
  }
  if (useVisualPlacement) {
    startVisualHandSignPlacement(trimmed.dataUrl, trimmed.width, trimmed.height);
  } else {
    _insertHandSigDirect(trimmed.dataUrl, trimmed.width, trimmed.height, "✒️ Đã chèn chữ ký tay — kéo thả di chuyển, kéo 4 góc để chỉnh cỡ!");
  }
}

async function insertSigFromFile(input) {
  const st = getDoc();
  if (!st || !input || !input.files || !input.files[0]) return;
  const file = input.files[0];
  const autoClean = !!(document.getElementById("sigAutoClean") && document.getElementById("sigAutoClean").checked);
  const finishWithUrl = (dataUrl, cleanedMsg) => {
    const probe = new Image();
    probe.onload = () => {
      startVisualHandSignPlacement(dataUrl, probe.naturalWidth || 260, probe.naturalHeight || 120);
      if (cleanedMsg) showToast(cleanedMsg);
    };
    probe.onerror = () => {
      showToast("❌ Tệp ảnh chữ ký không hợp lệ hoặc bị hỏng.");
    };
    probe.src = dataUrl;
  };
  try {
    if (autoClean) {
      showToast("⏳ Đang tách phông nền trắng ảnh chữ ký / con dấu...");
      const fd = new FormData();
      fd.append("logo", file);
      fd.append("sensitivity", "42");
      fd.append("remove_inner", "true");
      fd.append("auto_trim", "true");
      const r = await fetch("/api/tool/clean_logo_preview", { method: "POST", body: fd });
      const d = await r.json();
      if (d.success && d.data_url) {
        input.value = "";
        finishWithUrl(d.data_url, "📍 Đã tách nền trắng! Kéo chọn vị trí đẹp rồi bấm '✓ Áp dụng vị trí'.");
        return;
      }
    }
  } catch (err) {
    showToast("⚠️ Chuyển sang nạp ảnh gốc do lỗi tách nền: " + err.message);
  }
  const rd = new FileReader();
  rd.onload = ev => {
    input.value = "";
    finishWithUrl(ev.target.result, "📍 Đã nạp ảnh chữ ký! Kéo chọn vị trí đẹp rồi bấm '✓ Áp dụng vị trí'.");
  };
  rd.readAsDataURL(file);
}

async function saveCurrentPdf(askPath) {
  const st = getDoc(); if (!st) { showToast("⚠️ Chưa có tài liệu nào đang mở!"); return false; }
  let targetPath = "";
  let saveInPlace = false;
  let saveAsName = "";

  if (askPath || !st.info.orig_disk_path) {
    // Mở hộp thoại Save File chuẩn Windows để chọn đúng thư mục & tên tệp lưu!
    try {
      const defName = askPath ? st.info.filename.replace(/\.pdf$/i, "") + "_DaSua.pdf" : st.info.filename;
      const pr = await fetch("/api/win/choose_save_path", {
        method: "POST", headers: {"Content-Type":"application/json"},
        body: JSON.stringify({ doc_id: st.info.doc_id, default_name: defName })
      });
      const pd = await pr.json();
      if (pd.success && pd.path) {
        targetPath = pd.path;
      } else if (pd.cancelled) {
        showToast("↩️ Đã hủy chọn thư mục lưu.");
        return false;
      } else if (askPath) {
        saveAsName = prompt("Nhập tên tệp PDF muốn lưu:", defName) || "";
        if (!saveAsName.trim()) return false;
      }
    } catch (e) {
      if (askPath) {
        saveAsName = prompt("Nhập tên tệp PDF muốn lưu:", st.info.filename.replace(/\.pdf$/i, "") + "_DaSua.pdf") || "";
        if (!saveAsName.trim()) return false;
      }
    }
  } else {
    // Đã có đường dẫn gốc trên ổ đĩa -> lưu đè trực tiếp vào đúng tệp & thư mục đã mở!
    saveInPlace = true;
  }

  showToast("⏳ Đang kết xuất & lưu tệp PDF...");
  const r = await fetch(`/api/doc/${st.info.doc_id}/save_edits`, {
    method: "POST", headers: {"Content-Type":"application/json"},
    body: JSON.stringify({
      annotations: st.annotations,
      deleted_pages: Array.from(st.deletedPages),
      save_in_place: saveInPlace,
      target_path: targetPath,
      save_as_name: saveAsName
    })
  });
  const d = await r.json();
  if (!d.success) { showToast("❌ " + d.error); return false; }
  if (d.updated_doc) st.info = d.updated_doc;
  st.annotations = {}; st.redoStacks = {}; st.deletedPages.clear(); st.isDirty = false;
  st.renderRev = (st.renderRev || 1) + 1;
  _syncDirtyStateToBackend(true);
  renderDocTabsBar(); renderThumbnails(); renderBookmarksPane(); renderSignaturesPane(); renderCommentsPanel(); initStatusRefresh();
  if (!d.saved_in_place) {
    const a = document.createElement("a"); a.href = d.download_url; a.download = d.filename; a.click();
  }
  showToast("✅ " + d.message);
  loadPage(Math.min(st.currentPage, Math.max(0, st.info.page_count - 1)));
  return true;
}

let printPreviewPage = 0;
let printPrintersCache = [];

async function printCurrentPdf() {
  const st = getDoc();
  if (!st) { showToast("⚠️ Hãy mở tệp PDF trước khi in!"); return; }
  printPreviewPage = st.currentPage || 0;
  const mb = document.querySelector("#appModal .modal-box");
  if (mb) mb.classList.add("print-wide");

  document.getElementById("modalTitle").innerHTML = `<span>🖨️</span><span>In tài liệu PDF — ${st.info.filename}</span>`;
  document.getElementById("modalBody").innerHTML = `<div style="padding:26px;text-align:center;color:var(--text-muted);">⏳ Đang tải danh sách máy in trên máy tính...</div>`;
  document.getElementById("modalFooter").innerHTML = `<button class="btn btn-secondary" onclick="closeModal()">Hủy</button>`;
  document.getElementById("appModal").classList.add("open");

  let printers = ["Microsoft Print to PDF", "In qua trình duyệt (PDF)"];
  let defPrinter = printers[0];
  try {
    const r = await fetch("/api/win/printers");
    const d = await r.json();
    if (d.printers && d.printers.length) {
      printers = [...d.printers];
      if (!printers.includes("In qua trình duyệt (PDF)")) printers.push("In qua trình duyệt (PDF)");
      defPrinter = d.default_printer || printers[0];
    }
  } catch (e) {}
  printPrintersCache = printers;

  let savedPrefs = {};
  try { savedPrefs = JSON.parse(localStorage.getItem("rinpdf_print_prefs_v5") || "{}"); } catch (e) {}
  const usePrinter = (savedPrefs.printer && printers.includes(savedPrefs.printer)) ? savedPrefs.printer : defPrinter;
  const pOpts = printers.map(p => `<option value="${p.replace(/"/g,'&quot;')}" ${p === usePrinter ? 'selected' : ''}>${p}</option>`).join("");
  const totalP = st.info.page_count;

  document.getElementById("modalBody").innerHTML = `
    <div class="print-layout">
      <!-- CỘT TRÁI: XEM TRƯỚC BẢN IN TRỰC QUAN REALTIME -->
      <div class="print-prev-pane">
        <div id="prPaperHdr" style="font-size:12px;font-weight:700;color:var(--text-sub);text-align:center;">A4 (210 × 297 mm) • Dọc</div>
        <div class="print-prev-canvas-wrap">
          <canvas id="prPrevCanvas" width="320" height="440"></canvas>
        </div>
        <div style="display:flex;align-items:center;gap:8px;">
          <button class="btn btn-secondary" style="padding:4px 9px;" onclick="stepPrintPreview(-1)" title="Trang trước">↑</button>
          <input type="number" id="prPrevPageInp" class="page-jump" style="width:52px;" min="1" max="${totalP}" value="${printPreviewPage + 1}" onchange="jumpPrintPreview(this.value)">
          <span style="font-size:12.2px;font-weight:600;color:var(--text-muted);" id="prPrevTotalLbl">/ ${totalP}</span>
          <button class="btn btn-secondary" style="padding:4px 9px;" onclick="stepPrintPreview(1)" title="Trang sau">↓</button>
        </div>
        <div id="prSheetSummary" style="font-size:11.4px;color:var(--text-muted);text-align:center;"></div>
      </div>

      <!-- CỘT PHẢI: THIẾT LẬP IN CHUYÊN SÂU ĐẦY ĐỦ TÙY CHỌN -->
      <div style="display:flex;flex-direction:column;max-height:66vh;overflow-y:auto;padding-right:4px;">
        <div class="print-row">
          <span class="form-label">Máy in (Printer):</span>
          <select id="prPrinter" class="form-control" style="padding:6px 9px;">${pOpts}</select>
        </div>
        <div class="print-row">
          <span class="form-label">Số bản &amp; DPI:</span>
          <div style="display:flex;align-items:center;gap:10px;flex-wrap:wrap;">
            <input type="number" id="prCopies" class="form-control" style="width:68px;padding:5px 8px;" min="1" max="99" value="${savedPrefs.copies || 1}">
            <label style="display:flex;align-items:center;gap:5px;font-size:12.2px;font-weight:500;cursor:pointer;">
              <input type="checkbox" id="prCollate" ${savedPrefs.collate !== false ? 'checked' : ''}> Đóng bộ
            </label>
            <select id="prDpi" class="form-control" style="flex:1;min-width:130px;padding:5px 8px;font-size:12px;" title="Chất lượng độ phân giải bản in">
              <option value="150" ${savedPrefs.print_dpi==150?'selected':''}>150 DPI (Nháp nhanh)</option>
              <option value="300" ${(!savedPrefs.print_dpi || savedPrefs.print_dpi==300)?'selected':''}>300 DPI (Tiêu chuẩn nét)</option>
              <option value="450" ${savedPrefs.print_dpi==450?'selected':''}>450 DPI (Chất lượng cao)</option>
              <option value="600" ${savedPrefs.print_dpi==600?'selected':''}>600 DPI (Siêu nét bản vẽ)</option>
            </select>
          </div>
        </div>
        <div class="print-sep"></div>

        <div class="print-row print-row-top">
          <span class="form-label" style="margin-top:3px;">Trang cần in:</span>
          <div style="display:flex;flex-direction:column;gap:4px;">
            <label style="display:flex;align-items:center;gap:6px;cursor:pointer;font-weight:500;"><input type="radio" name="prPageMode" value="all" checked onchange="renderPrintPreview()"> Tất cả các trang (${totalP} trang)</label>
            <label style="display:flex;align-items:center;gap:6px;cursor:pointer;font-weight:500;"><input type="radio" name="prPageMode" value="current" onchange="renderPrintPreview()"> Trang hiện tại (Trang ${st.currentPage + 1})</label>
            <div style="display:flex;align-items:center;gap:6px;">
              <label style="display:flex;align-items:center;gap:6px;cursor:pointer;font-weight:500;white-space:nowrap;"><input type="radio" name="prPageMode" value="range" onchange="renderPrintPreview()"> Khoảng:</label>
              <input id="prPageRange" class="form-control" style="padding:4px 8px;font-size:12.2px;" value="1-${totalP}" placeholder="vd: 1,3-5,7" onfocus="document.querySelector('input[name=prPageMode][value=range]').checked=true" oninput="renderPrintPreview()">
            </div>
          </div>
        </div>
        <div class="print-row">
          <span class="form-label">Lọc &amp; Thứ tự:</span>
          <div style="display:flex;align-items:center;gap:8px;flex-wrap:wrap;">
            <select id="prSelectFilter" class="form-control" style="flex:1;min-width:155px;padding:5px 8px;" onchange="renderPrintPreview()">
              <option value="all" selected>Cả trang lẻ và trang chẵn</option>
              <option value="odd">Chỉ trang lẻ (1, 3, 5...)</option>
              <option value="even">Chỉ trang chẵn (2, 4, 6...)</option>
            </select>
            <label style="display:flex;align-items:center;gap:5px;cursor:pointer;font-size:12.2px;font-weight:500;white-space:nowrap;" title="In ngược từ trang cuối về trang đầu (rất tiện khi in 2 mặt thủ công)">
              <input type="checkbox" id="prReverseOrder" onchange="renderPrintPreview()"> Đảo ngược
            </label>
          </div>
        </div>
        <div class="print-sep"></div>

        <div class="print-row">
          <span class="form-label">Khổ giấy &amp; Hướng:</span>
          <div style="display:grid;grid-template-columns:1.3fr 1fr;gap:7px;">
            <select id="prPaperSize" class="form-control" style="padding:5px 8px;" onchange="renderPrintPreview()">
              <option value="A4" ${(!savedPrefs.paper_size||savedPrefs.paper_size==='A4')?'selected':''}>A4 (210 × 297 mm)</option>
              <option value="A3" ${savedPrefs.paper_size==='A3'?'selected':''}>A3 (297 × 420 mm)</option>
              <option value="A5" ${savedPrefs.paper_size==='A5'?'selected':''}>A5 (148 × 210 mm)</option>
              <option value="F4" ${savedPrefs.paper_size==='F4'?'selected':''}>F4 / Folio (215 × 330 mm)</option>
              <option value="B4" ${savedPrefs.paper_size==='B4'?'selected':''}>B4 (250 × 353 mm)</option>
              <option value="B5" ${savedPrefs.paper_size==='B5'?'selected':''}>B5 (176 × 250 mm)</option>
              <option value="Letter" ${savedPrefs.paper_size==='Letter'?'selected':''}>Letter (216 × 279 mm)</option>
              <option value="Legal" ${savedPrefs.paper_size==='Legal'?'selected':''}>Legal (216 × 356 mm)</option>
              <option value="Auto" ${savedPrefs.paper_size==='Auto'?'selected':''}>Tự động theo trang gốc</option>
            </select>
            <select id="prOrient" class="form-control" style="padding:5px 8px;" onchange="renderPrintPreview()">
              <option value="auto" selected>Tự động xoay</option>
              <option value="portrait">Dọc (Portrait)</option>
              <option value="landscape">Ngang (Landscape)</option>
            </select>
          </div>
        </div>

        <div class="print-row print-row-top">
          <span class="form-label" style="margin-top:5px;">Bố cục &amp; Đóng sách:</span>
          <div style="display:flex;flex-direction:column;gap:5px;">
            <select id="prLayout" class="form-control" style="padding:5px 8px;" onchange="renderPrintPreview()">
              <option value="1" selected>1 trang trên mỗi tờ giấy</option>
              <option value="2">2 trang / tờ giấy</option>
              <option value="4">4 trang / tờ giấy</option>
              <option value="6">6 trang / tờ giấy</option>
              <option value="9">9 trang / tờ giấy</option>
              <option value="booklet">📖 Đóng sách gập đôi (Booklet — tự xếp 4-1, 2-3)</option>
            </select>
            <div style="display:flex;gap:14px;flex-wrap:wrap;font-size:12px;">
              <label style="display:flex;align-items:center;gap:5px;cursor:pointer;font-weight:500;"><input type="checkbox" id="prAlignCenter" checked onchange="renderPrintPreview()"> Căn giữa trang</label>
              <label style="display:flex;align-items:center;gap:5px;cursor:pointer;font-weight:500;"><input type="checkbox" id="prPageBorder" onchange="renderPrintPreview()"> Kẻ viền khung trang</label>
            </div>
          </div>
        </div>

        <div class="print-row">
          <span class="form-label">Lề giấy &amp; Đóng gáy:</span>
          <div style="display:grid;grid-template-columns:1fr 1fr;gap:7px;align-items:center;">
            <select id="prMarginMm" class="form-control" style="padding:5px 8px;font-size:12px;" onchange="renderPrintPreview()" title="Lề xung quanh tờ giấy">
              <option value="0" selected>Lề: Không thêm (0 mm)</option>
              <option value="6">Lề hẹp (6 mm)</option>
              <option value="12">Lề tiêu chuẩn (12 mm)</option>
              <option value="18">Lề rộng (18 mm)</option>
              <option value="25">Lề rất rộng (25 mm)</option>
            </select>
            <div style="display:flex;align-items:center;gap:5px;">
              <span style="font-size:11.6px;color:var(--text-muted);white-space:nowrap;">Chừa gáy:</span>
              <input type="number" id="prGutterMm" class="form-control" style="width:58px;padding:4px 6px;" min="0" max="30" value="${savedPrefs.gutter_mm || 0}" oninput="renderPrintPreview()">
              <span style="font-size:11.5px;color:var(--text-muted);">mm</span>
            </div>
          </div>
        </div>

        <div class="print-row print-row-top">
          <span class="form-label" style="margin-top:3px;">Tỷ lệ (Scale):</span>
          <div style="display:flex;align-items:center;gap:10px;flex-wrap:wrap;font-size:12.2px;">
            <label style="display:flex;align-items:center;gap:4px;cursor:pointer;font-weight:500;"><input type="radio" name="prScaleMode" value="fit" checked onchange="renderPrintPreview()"> Vừa khít</label>
            <label style="display:flex;align-items:center;gap:4px;cursor:pointer;font-weight:500;"><input type="radio" name="prScaleMode" value="actual" onchange="renderPrintPreview()"> Thực 100%</label>
            <div style="display:inline-flex;align-items:center;gap:4px;">
              <label style="display:flex;align-items:center;gap:4px;cursor:pointer;font-weight:500;"><input type="radio" name="prScaleMode" value="custom" onchange="renderPrintPreview()"> Tùy chỉnh:</label>
              <input type="number" id="prScalePct" class="form-control" style="width:62px;padding:3px 6px;" min="15" max="400" value="100" onfocus="document.querySelector('input[name=prScaleMode][value=custom]').checked=true" oninput="renderPrintPreview()">%
            </div>
          </div>
        </div>
        <div class="print-sep"></div>

        <div class="print-row">
          <span class="form-label">In 2 mặt (Duplex):</span>
          <select id="prDuplex" class="form-control" style="padding:5px 8px;">
            <option value="simplex" ${(!savedPrefs.duplex||savedPrefs.duplex==='simplex')?'selected':''}>In 1 mặt (Print one-sided)</option>
            <option value="vertical" ${savedPrefs.duplex==='vertical'?'selected':''}>In 2 mặt — Lật cạnh dài (Đóng gáy dọc)</option>
            <option value="horizontal" ${savedPrefs.duplex==='horizontal'?'selected':''}>In 2 mặt — Lật cạnh ngắn (Lật lịch)</option>
          </select>
        </div>
        <div class="print-row">
          <span class="form-label">Màu sắc &amp; Mực in:</span>
          <select id="prColorMode" class="form-control" style="padding:5px 8px;" onchange="renderPrintPreview()">
            <option value="color" ${(!savedPrefs.color_mode||savedPrefs.color_mode==='color')?'selected':''}>🎨 Giữ nguyên màu (Color)</option>
            <option value="grayscale" ${savedPrefs.color_mode==='grayscale'?'selected':''}>⬛ Đen trắng / Thang xám (Grayscale)</option>
            <option value="eco" ${savedPrefs.color_mode==='eco'?'selected':''}>🌿 Tiết kiệm mực in (Eco — giảm 20% mực)</option>
            <option value="high_contrast" ${savedPrefs.color_mode==='high_contrast'?'selected':''}>✨ Đậm nét chữ (Dành cho bản scan mờ)</option>
          </select>
        </div>
        <div class="print-row">
          <span class="form-label">Chú thích &amp; Chân trang:</span>
          <div style="display:flex;flex-direction:column;gap:5px;">
            <select id="prCommentsMode" class="form-control" style="padding:5px 8px;">
              <option value="markup" selected>In kèm chú thích &amp; đánh dấu</option>
              <option value="doc_only">Chỉ in nội dung tài liệu gốc</option>
            </select>
            <label style="display:flex;align-items:center;gap:6px;cursor:pointer;font-size:12px;font-weight:500;">
              <input type="checkbox" id="prFooterStamp" onchange="renderPrintPreview()"> In kèm chân trang nhanh (Tên tệp · Ngày giờ · Tờ X/Y)
            </label>
          </div>
        </div>
        <div id="prExecMsg" style="margin-top:6px;"></div>
      </div>
    </div>`;

  document.getElementById("modalFooter").innerHTML = `
    <button class="btn btn-secondary" style="margin-right:auto;" onclick="openNativePrinterSettings()" title="Mở hộp thoại Printing Preferences gốc của Driver máy in Windows">⚙️ Cài đặt máy in gốc...</button>
    <button class="btn btn-secondary" onclick="executePrintJob(true)" title="Xuất bố cục vừa chọn (kể cả Booklet/Lề/Đen trắng) ra tệp PDF mới">📄 Xuất PDF chuẩn in</button>
    <button class="btn btn-primary" id="btnExecPrintNow" onclick="executePrintJob(false)">🖨️ In ngay (Print)</button>
    <button class="btn btn-secondary" onclick="closeModal()">Hủy</button>`;

  renderPrintPreview();
}

function stepPrintPreview(delta) {
  const st = getDoc(); if (!st) return;
  printPreviewPage = Math.max(0, Math.min(st.info.page_count - 1, printPreviewPage + delta));
  document.getElementById("prPrevPageInp").value = printPreviewPage + 1;
  renderPrintPreview();
}

function jumpPrintPreview(val) {
  const st = getDoc(); if (!st) return;
  printPreviewPage = Math.max(0, Math.min(st.info.page_count - 1, (parseInt(val) || 1) - 1));
  document.getElementById("prPrevPageInp").value = printPreviewPage + 1;
  renderPrintPreview();
}

function renderPrintPreview() {
  const st = getDoc(); if (!st) return;
  const cv = document.getElementById("prPrevCanvas");
  if (!cv) return;
  const paper = (document.getElementById("prPaperSize") || {}).value || "A4";
  const orient = (document.getElementById("prOrient") || {}).value || "auto";
  const layoutRaw = (document.getElementById("prLayout") || {}).value || "1";
  const isBooklet = (layoutRaw === "booklet");
  const layout = isBooklet ? 2 : (parseInt(layoutRaw) || 1);
  const alignC = !!(document.getElementById("prAlignCenter") || {}).checked;
  const pageBorder = !!(document.getElementById("prPageBorder") || {}).checked;
  const colorMode = (document.getElementById("prColorMode") || {}).value || "color";
  const marginMm = parseFloat((document.getElementById("prMarginMm") || {}).value || "0") || 0;
  const gutterMm = Math.max(0, Math.min(30, parseFloat((document.getElementById("prGutterMm") || {}).value || "0") || 0));
  const footerStamp = !!(document.getElementById("prFooterStamp") || {}).checked;
  const scaleMode = (document.querySelector('input[name="prScaleMode"]:checked') || {}).value || "fit";
  const scalePct = Math.max(15, Math.min(400, parseFloat((document.getElementById("prScalePct") || {}).value || "100")));

  const paperDims = {
    A4: [210, 297, "A4 (210 × 297 mm)"], A3: [297, 420, "A3 (297 × 420 mm)"], A5: [148, 210, "A5 (148 × 210 mm)"],
    F4: [215, 330, "F4 (215 × 330 mm)"], B4: [250, 353, "B4 (250 × 353 mm)"], B5: [176, 250, "B5 (176 × 250 mm)"],
    Letter: [216, 279, "Letter (8.5 × 11 in)"], Legal: [216, 356, "Legal (8.5 × 14 in)"]
  };
  const pInfo = st.info.pages[printPreviewPage] || { width_mm: 210, height_mm: 297 };
  let [pw, ph, lbl] = paperDims[paper] || [pInfo.width_mm || 210, pInfo.height_mm || 297, `Tự động (${pInfo.width_mm} × ${pInfo.height_mm} mm)`];
  const gridMap = { 1: [1,1], 2: [2,1], 4: [2,2], 6: [3,2], 9: [3,3] };
  const [cols, rows] = gridMap[layout] || [1,1];
  const wantLand = isBooklet || orient === "landscape" || (orient === "auto" && (layout > 1 ? cols > rows : pInfo.width_mm > pInfo.height_mm));
  if (wantLand && pw < ph) [pw, ph] = [ph, pw];
  if (!isBooklet && orient === "portrait" && pw > ph) [pw, ph] = [ph, pw];

  const cmLabel = { grayscale: "Đen trắng", eco: "Tiết kiệm mực", high_contrast: "Tương phản cao" }[colorMode] || "";
  const hdr = document.getElementById("prPaperHdr");
  if (hdr) hdr.textContent = `${lbl} • ${wantLand ? "Ngang" : "Dọc"}${isBooklet ? " • Đóng sách" : (layout > 1 ? ` • ${layout} trang/tờ` : "")}${cmLabel ? " • " + cmLabel : ""}`;
  const sumEl = document.getElementById("prSheetSummary");
  if (sumEl) {
    const rev = !!(document.getElementById("prReverseOrder") || {}).checked;
    sumEl.textContent = `Lề ${marginMm}mm${gutterMm > 0 ? ` · Chừa gáy ${gutterMm}mm` : ""}${rev ? " · Thứ tự đảo ngược" : ""}`;
  }

  const maxW = 300, maxH = 385;
  const sc = Math.min(maxW / pw, maxH / ph);
  cv.width = Math.round(pw * sc);
  cv.height = Math.round(ph * sc);
  const ctx = cv.getContext("2d");
  ctx.fillStyle = "#FFFFFF";
  ctx.fillRect(0, 0, cv.width, cv.height);

  const img = new Image();
  img.onload = () => {
    ctx.save();
    ctx.fillStyle = "#FFFFFF";
    ctx.fillRect(0, 0, cv.width, cv.height);
    if (colorMode === "grayscale") ctx.filter = "grayscale(100%)";
    else if (colorMode === "eco") ctx.filter = "grayscale(100%) brightness(1.16) opacity(0.82)";
    else if (colorMode === "high_contrast") ctx.filter = "contrast(1.38)";

    const mPx = Math.max((layout > 1 ? 5 : 0), marginMm * sc);
    const gPx = gutterMm * sc;
    const fPx = footerStamp ? 12 : 0;
    const availW = Math.max(20, cv.width - mPx * 2 - gPx);
    const availH = Math.max(20, cv.height - mPx * 2 - fPx);
    const cw = availW / cols, ch = availH / rows;

    // Vùng chừa đóng gáy trái (Gutter preview)
    if (gPx > 1) {
      ctx.save(); ctx.filter = "none";
      ctx.fillStyle = "rgba(37,99,235,0.09)";
      ctx.fillRect(0, 0, gPx, cv.height);
      ctx.strokeStyle = "rgba(37,99,235,0.45)";
      ctx.setLineDash([3, 3]);
      ctx.beginPath(); ctx.moveTo(gPx, 0); ctx.lineTo(gPx, cv.height); ctx.stroke();
      ctx.restore();
    }

    for (let r = 0; r < rows; r++) {
      for (let c = 0; c < cols; c++) {
        const cx = mPx + gPx + c * cw, cy = mPx + r * ch;
        const baseR = Math.min(cw / img.naturalWidth, ch / img.naturalHeight);
        const factor = (scaleMode === "custom") ? (scalePct / 100) : 1.0;
        const dw = img.naturalWidth * baseR * factor, dh = img.naturalHeight * baseR * factor;
        const dx = alignC ? cx + (cw - dw) / 2 : cx;
        const dy = alignC ? cy + (ch - dh) / 2 : cy;
        ctx.drawImage(img, dx, dy, dw, dh);
        if (pageBorder || layout > 1) {
          ctx.save(); ctx.filter = "none";
          ctx.strokeStyle = pageBorder ? "#64748B" : "#CBD5E1";
          ctx.lineWidth = pageBorder ? 1.1 : 0.7;
          ctx.strokeRect(cx + 1, cy + 1, cw - 2, ch - 2);
          ctx.restore();
        }
      }
    }
    if (isBooklet) {
      ctx.save(); ctx.filter = "none";
      ctx.strokeStyle = "#EF4444"; ctx.setLineDash([4, 3]); ctx.lineWidth = 1;
      ctx.beginPath(); ctx.moveTo(mPx + gPx + availW / 2, mPx); ctx.lineTo(mPx + gPx + availW / 2, cv.height - mPx); ctx.stroke();
      ctx.restore();
    }
    if (footerStamp) {
      ctx.save(); ctx.filter = "none";
      ctx.fillStyle = "#64748B"; ctx.font = "8px Inter, Arial, sans-serif";
      ctx.fillText(`${st.info.filename.slice(0, 26)} • Tờ ${printPreviewPage + 1}/${st.info.page_count}`, mPx + gPx + 4, cv.height - 4);
      ctx.restore();
    }
    ctx.restore();
  };
  img.src = `/api/doc/${st.info.doc_id}/page/${printPreviewPage}?dpi=110&r=${st.renderRev || 1}`;
}

async function openNativePrinterSettings() {
  const pr = (document.getElementById("prPrinter") || {}).value || "";
  if (!pr || pr === "In qua trình duyệt (PDF)") { showToast("ℹ️ Hãy chọn 1 máy in Windows thực tế để mở Cài đặt máy in gốc."); return; }
  const r = await fetch("/api/win/printer_settings", { method: "POST", headers: {"Content-Type":"application/json"}, body: JSON.stringify({ printer: pr }) });
  const d = await r.json();
  showToast(d.success ? "⚙️ " + d.message : "⚠️ " + d.error);
}

async function executePrintJob(exportOnly) {
  const st = getDoc(); if (!st) return;
  const btn = document.getElementById("btnExecPrintNow");
  const msgEl = document.getElementById("prExecMsg");
  if (btn) { btn.disabled = true; btn.textContent = exportOnly ? "📄 Đang xuất PDF chuẩn in..." : "🖨️ Đang gửi lệnh in..."; }
  msgEl.innerHTML = `<div style="font-size:12px;color:#3B82F6;">⏳ Đang dàn trang (khổ giấy, lề, đóng sách, chất lượng DPI)...</div>`;

  const payload = {
    printer: document.getElementById("prPrinter").value,
    copies: parseInt(document.getElementById("prCopies").value) || 1,
    collate: document.getElementById("prCollate").checked,
    print_dpi: parseInt(document.getElementById("prDpi").value) || 300,
    page_mode: (document.querySelector('input[name="prPageMode"]:checked') || {}).value || "all",
    current_page: st.currentPage,
    page_range: document.getElementById("prPageRange").value.trim(),
    select_filter: document.getElementById("prSelectFilter").value,
    reverse_order: document.getElementById("prReverseOrder").checked,
    paper_size: document.getElementById("prPaperSize").value,
    orientation: document.getElementById("prOrient").value,
    layout: document.getElementById("prLayout").value,
    align_center: document.getElementById("prAlignCenter").checked,
    page_border: document.getElementById("prPageBorder").checked,
    margin_mm: parseFloat(document.getElementById("prMarginMm").value) || 0,
    gutter_mm: parseFloat(document.getElementById("prGutterMm").value) || 0,
    scale_mode: (document.querySelector('input[name="prScaleMode"]:checked') || {}).value || "fit",
    scale_pct: parseFloat(document.getElementById("prScalePct").value) || 100,
    duplex: document.getElementById("prDuplex").value,
    color_mode: document.getElementById("prColorMode").value,
    black_white: document.getElementById("prColorMode").value === "grayscale",
    comments_mode: document.getElementById("prCommentsMode").value,
    footer_stamp: document.getElementById("prFooterStamp").checked,
    export_print_pdf: !!exportOnly,
    annotations: st.annotations || {}
  };

  try {
    localStorage.setItem("rinpdf_print_prefs_v5", JSON.stringify({
      printer: payload.printer, copies: payload.copies, collate: payload.collate, print_dpi: payload.print_dpi,
      paper_size: payload.paper_size, gutter_mm: payload.gutter_mm, duplex: payload.duplex, color_mode: payload.color_mode
    }));
  } catch (e) {}

  try {
    const r = await fetch(`/api/doc/${st.info.doc_id}/print_job`, { method: "POST", headers: {"Content-Type":"application/json"}, body: JSON.stringify(payload) });
    const d = await r.json();
    if (btn) { btn.disabled = false; btn.textContent = "🖨️ In ngay (Print)"; }
    if (!d.success) {
      msgEl.innerHTML = `<div style="color:#EF4444;font-weight:600;font-size:12.2px;">❌ ${d.error}</div>`;
      return;
    }
    if (exportOnly && d.download_url) {
      msgEl.innerHTML = buildResultBanner(d);
      showToast("✅ " + d.message);
      return;
    }
    if (d.open_browser_print && d.download_url) window.open(d.download_url, "_blank");
    showToast("✅ " + d.message);
    closeModal();
  } catch (err) {
    if (btn) { btn.disabled = false; btn.textContent = "🖨️ In ngay (Print)"; }
    msgEl.innerHTML = `<div style="color:#EF4444;font-weight:600;font-size:12.2px;">❌ ${err.message}</div>`;
  }
}
function openFolderEncoded(encPath) { fetch("/api/open_folder", { method: "POST", headers: {"Content-Type":"application/json"}, body: JSON.stringify({ path: decodeURIComponent(encPath) }) }); }
function openOutputFolderQuick() { fetch("/api/open_folder", { method: "POST", headers: {"Content-Type":"application/json"}, body: JSON.stringify({ path: "" }) }); }

// ==================== SETTINGS, ABOUT & SHORTCUTS ====================

// ==================== ĐĂNG KÝ MỞ TỆP PDF MẶC ĐỊNH TRÊN WINDOWS + SINGLE-INSTANCE ====================
async function openWindowsDefaultAppModal() {
  document.getElementById("modalTitle").innerHTML = `<span>📌</span><span>Cài đặt mở tệp PDF bằng RinPDF trên Windows</span>`;
  document.getElementById("modalBody").innerHTML = `<div style="padding:18px;text-align:center;color:var(--text-muted);">⏳ Đang kiểm tra trạng thái đăng ký trên Windows...</div>`;
  document.getElementById("modalFooter").innerHTML = `<button class="btn btn-secondary" onclick="closeModal()">Đóng</button>`;
  document.getElementById("appModal").classList.add("open");

  try {
    const r = await fetch("/api/win/pdf_assoc/status");
    const st = await r.json();
    const regBadge = st.registered
      ? `<span style="color:#10B981;font-weight:800;">✅ Đã đăng ký vào Windows (có trong "Mở bằng" & Cài đặt Mặc định)</span>`
      : `<span style="color:#F59E0B;font-weight:800;">⚠️ Chưa đăng ký vào Windows Registry</span>`;
    const defBadge = st.is_default
      ? `<span style="color:#10B981;font-weight:800;">✅ Đang là trình đọc .PDF mặc định của Windows</span>`
      : `<span style="color:#94A3B8;font-weight:700;">Chưa đặt làm mặc định (${st.current_default_progid || 'Edge / Chrome / App khác'})</span>`;

    document.getElementById("modalBody").innerHTML = `
      <div class="sub-card">
        <div class="sub-title">🖥️ Trạng thái hiện tại trên máy tính</div>
        <div style="font-size:12.6px;line-height:1.75;">
          <div><b>Trạng thái đăng ký:</b> ${regBadge}</div>
          <div><b>Trình đọc PDF mặc định:</b> ${defBadge}</div>
          <div><b>Tệp thực thi hiện tại:</b> <span style="font-family:Consolas,monospace;font-size:11.6px;">${st.current_target}</span></div>
          ${!st.is_frozen ? `<div style="color:#F59E0B;margin-top:4px;">💡 Bạn đang chạy từ mã nguồn <b>.py</b> (vẫn đăng ký mở được bình thường!). Sau khi đóng gói thành <b>RinPDF.exe</b>, chỉ cần bấm nút đăng ký lại 1 lần để trỏ cố định vào file .exe.</div>` : ""}
        </div>
      </div>

      <div class="sub-card">
        <div class="sub-title">⚡ Bước 1: Đăng ký RinPDF Pro vào Windows (Không cần quyền Admin)</div>
        ${st.is_frozen ? `
        <label style="display:flex;align-items:flex-start;gap:8px;font-size:12.8px;font-weight:600;margin-bottom:8px;cursor:pointer;">
          <input type="checkbox" id="winInstLocal" checked style="margin-top:3px;">
          <span>Cài cố định vào <b>${st.install_dir}</b> và tạo Shortcut ngoài <b>Desktop + Start Menu</b> (khuyên dùng để không bị mất liên kết nếu xóa file gốc trong Downloads)</span>
        </label>` : `<input type="checkbox" id="winInstLocal" style="display:none;">`}
        <label style="display:flex;align-items:center;gap:8px;font-size:12.8px;font-weight:600;margin-bottom:10px;cursor:pointer;">
          <input type="checkbox" id="winOpenSysSet" checked> Tự động mở trang <b>Ứng dụng mặc định (Default Apps)</b> của Windows ngay sau khi đăng ký
        </label>
        <div style="font-size:12px;color:var(--text-muted);margin-bottom:9px;">
          <b>Trạng thái hiển thị trong Windows 11 Default Apps (HKLM):</b> ${st.registered_hklm ? '<span style="color:#10B981;font-weight:700;">✅ Đã đăng ký cấp Hệ thống</span>' : '<span style="color:#F59E0B;font-weight:700;">⚠️ Chưa ghi HKLM (bấm nút xanh bên dưới để hiện chuẩn trong Default Apps!)</span>'}
        </div>
        <div style="display:flex;gap:8px;flex-wrap:wrap;">
          <button class="btn btn-success" onclick="runRegisterWinPdfAdmin()">🛡️ Đăng ký chuẩn Windows 11 Default Apps (Admin)</button>
          <button class="btn btn-primary" onclick="runRegisterWinPdf()">📌 Đăng ký nhanh (Không cần Admin)</button>
          <button class="btn btn-secondary" onclick="openWinDefaultSettingsNow()">⚙️ Mở Default Apps Windows</button>
          ${st.registered ? `<button class="btn btn-secondary" style="color:#EF4444;" onclick="runUnregisterWinPdf()">🗑️ Gỡ đăng ký</button>` : ""}
        </div>
        <div id="winAssocMsg" style="margin-top:9px;"></div>
      </div>

      <div class="sub-card" style="margin-bottom:0;">
        <div class="sub-title">📖 Bước 2: Cách chọn mở tệp PDF trên Windows 10 / 11 (chỉ mất 3 giây)</div>
        <ol style="padding-left:18px;font-size:12.3px;color:var(--text-sub);line-height:1.65;">
          <li><b>Cách nhanh nhất (Chuột phải):</b> Nhấp chuột phải vào bất kỳ tệp <b>.pdf</b> nào → chọn <b>Mở bằng RinPDF Pro</b> (hoặc <i>Open with → Choose another app → RinPDF Pro → Always</i>).</li>
          <li><b>Cách đặt mặc định toàn máy:</b> Trong cửa sổ <i>Default apps</i> của Windows vừa mở, tìm <b>RinPDF Pro</b> (hoặc gõ <b>.pdf</b>) → bấm <b>Set default (Đặt mặc định)</b>.</li>
          <li><b>Mở nhiều tệp cùng lúc:</b> Khi RinPDF đang mở, bấm đúp thêm tệp PDF khác sẽ tự động mở thành <b>Tab mới</b> ngay trong cùng cửa sổ!</li>
        </ol>
        <div style="margin-top:10px;padding-top:9px;border-top:1px solid var(--border-soft);display:flex;align-items:center;justify-content:space-between;gap:8px;flex-wrap:wrap;">
          <span style="font-size:12px;color:var(--text-muted);">Muốn tạo file bộ cài <b>Setup_RinPDF.exe</b> chuyên nghiệp (Inno Setup)?</span>
          <button class="btn btn-secondary" style="padding:5px 10px;font-size:11.8px;" onclick="exportInnoScriptNow()">📦 Xuất file RinPDF_Setup.iss</button>
        </div>
      </div>`;
  } catch (e) {
    document.getElementById("modalBody").innerHTML = `<div style="color:#EF4444;font-weight:700;">❌ Không thể đọc trạng thái Windows: ${e.message}</div>`;
  }
}

async function runRegisterWinPdf() {
  const instEl = document.getElementById("winInstLocal");
  const openEl = document.getElementById("winOpenSysSet");
  const r = await fetch("/api/win/pdf_assoc/register", {
    method: "POST", headers: {"Content-Type":"application/json"},
    body: JSON.stringify({
      install_to_local: instEl ? instEl.checked : false,
      create_shortcuts: true,
      open_settings: openEl ? openEl.checked : false
    })
  });
  const d = await r.json();
  if (!d.success) {
    document.getElementById("winAssocMsg").innerHTML = `<div style="color:#EF4444;font-weight:700;font-size:12.4px;">❌ ${d.error}</div>`;
    return;
  }
  showToast("✅ " + d.message);
  openWindowsDefaultAppModal();
}

async function runRegisterWinPdfAdmin() {
  const instEl = document.getElementById("winInstLocal");
  const openEl = document.getElementById("winOpenSysSet");
  const r = await fetch("/api/win/pdf_assoc/register_admin", {
    method: "POST", headers: {"Content-Type":"application/json"},
    body: JSON.stringify({
      install_to_local: instEl ? instEl.checked : true,
      open_settings: openEl ? openEl.checked : true
    })
  });
  const d = await r.json();
  if (!d.success) {
    document.getElementById("winAssocMsg").innerHTML = `<div style="color:#EF4444;font-weight:700;font-size:12.4px;">❌ ${d.error}</div>`;
    return;
  }
  showToast("🛡️ " + d.message);
  setTimeout(() => openWindowsDefaultAppModal(), 1500);
}

async function runUnregisterWinPdf() {
  if (!confirm("Gỡ đăng ký liên kết tệp .pdf của RinPDF khỏi Windows Registry?")) return;
  const r = await fetch("/api/win/pdf_assoc/unregister", { method: "POST" });
  const d = await r.json();
  if (d.success) { showToast("🗑️ " + d.message); openWindowsDefaultAppModal(); }
}

async function openWinDefaultSettingsNow() {
  await fetch("/api/win/pdf_assoc/open_settings", { method: "POST" });
  showToast("⚙️ Đang mở Cài đặt Ứng dụng mặc định Windows...");
}

async function exportInnoScriptNow() {
  const r = await fetch("/api/win/make_inno_script", { method: "POST" });
  const d = await r.json();
  if (!d.success) { showToast("❌ " + d.error); return; }
  const a = document.createElement("a"); a.href = d.download_url; a.download = d.filename; a.click();
  showToast("📦 " + d.message);
}

// Lắng nghe tệp PDF mới được nhấp đúp từ Windows Explorer + gửi Heartbeat giữ kết nối UI
setInterval(pollExternalOpensOnce, 1000);


// ==================== KÝ SỐ CHUẨN VGCA / USB TOKEN & BỘ CÀI DRIVER ONE-CLICK ====================
let vgcaCertList = [];
let vgcaSigImgFile = null;
let vgcaSigImgPreviewUrl = "";
let vgcaLastStatus = null;

function defaultSigVisibility() {
  return { show_border: true, show_header: true, show_signer: true, show_issuer: true, show_time: true, show_reason: true, show_location: false };
}

let vgcaSelectedIdx = -1;

async function openVgcaTokenModal(keepDraft) {
  stopVgcaAutoPoll();
  if (!keepDraft) {
    vgcaSigImgFile = null;
    vgcaSigImgPreviewUrl = "";
    vgcaSelectedIdx = -1;
    cancelTokenSignPlacement(false);
    if (tokenSignDraft && tokenSignDraft.kind === "hand") tokenSignDraft = null;
  }
  document.getElementById("modalTitle").innerHTML = `<span>🔐</span><span>Chọn chữ ký số</span>`;
  document.getElementById("modalBody").innerHTML = `<div style="padding:24px;text-align:center;color:var(--text-muted);">⏳ Đang kiểm tra cổng USB Token phần cứng trên máy tính...</div>`;
  document.getElementById("modalFooter").innerHTML = `<button class="btn btn-secondary" onclick="closeModal()">Đóng</button>`;
  document.getElementById("appModal").classList.add("open");

  try {
    const r = await fetch("/api/win/sign/status?force=1");
    const st = await r.json();
    vgcaLastStatus = st;
    // NGHIÊM NGẶT: Chỉ nạp danh sách chứng thư khi THỰC SỰ phát hiện USB Token phần cứng đang cắm!
    vgcaCertList = (st.token_inserted && Array.isArray(st.certs)) ? st.certs : [];
    vgcaLastCertSig = (st.token_inserted ? "IN:" : "OUT:") + vgcaCertList.map(c => c.thumbprint).join("|");
    renderVgcaModalBody(st, keepDraft);

    // Tự động lắng nghe cắm/rút USB Token mỗi 2 giây bằng Win32 WinSCard Native (<1ms, KHÔNG nháy PowerShell!)
    let vgcaPollBusy = false;
    vgcaPollTimer = setInterval(async () => {
      if (!document.getElementById("appModal").classList.contains("open") || !document.getElementById("vgCertCardsWrap")) {
        stopVgcaAutoPoll(); return;
      }
      if (vgcaPollBusy) return;
      vgcaPollBusy = true;
      try {
        const pr = await fetch("/api/win/sign/status?poll=1");
        const pst = await pr.json();
        const newCerts = (pst.token_inserted && Array.isArray(pst.certs)) ? pst.certs : [];
        const newSig = (pst.token_inserted ? "IN:" : "OUT:") + newCerts.map(c => c.thumbprint).join("|");
        const prevReaders = (vgcaLastStatus && vgcaLastStatus.readers || []).join("|");
        const newReaders = (pst.readers || []).join("|");
        vgcaLastStatus = pst;
        if (newSig !== vgcaLastCertSig || newReaders !== prevReaders) {
          vgcaCertList = newCerts;
          vgcaLastCertSig = newSig;
          refreshVgcaCertDropdownAndFields(pst, true, null);
        }
      } catch (e) {} finally { vgcaPollBusy = false; }
    }, 2000);
  } catch (err) {
    document.getElementById("modalBody").innerHTML = `<div style="color:#EF4444;font-weight:600;">❌ Không kiểm tra được trạng thái USB Token: ${err.message}</div>`;
  }
}

function renderVgcaModalBody(st, keepDraft) {
  const docSt = getDoc();
  const okB = v => v ? '<span style="color:#10B981;font-weight:600;">● Sẵn sàng</span>' : '<span style="color:#F59E0B;font-weight:600;">○ Chưa bật / Chưa cài</span>';
  const draft = (keepDraft && tokenSignDraft) ? tokenSignDraft : null;
  const vis = (draft && draft.visibility) ? draft.visibility : defaultSigVisibility();
  const posConfirmed = !!(draft && draft.position_confirmed);
  const posPage = draft && draft.page_idx !== undefined ? draft.page_idx : (docSt ? docSt.currentPage : 0);
  const pInfo = (docSt && docSt.info.pages[posPage]) ? docSt.info.pages[posPage] : { width_mm: 210, height_mm: 297 };
  const posWMm = draft ? Math.round(draft.w * (pInfo.width_mm || 210)) : 80;
  const posHMm = draft ? Math.round(draft.h * (pInfo.height_mm || 297)) : 38;
  const sigCount = (docSt && docSt.info.signatures) ? docSt.info.signatures.length : 0;

  document.getElementById("modalBody").innerHTML = `
    <div class="usb-tabs">
      <button class="usb-tab-btn active" id="vgTabBtn1" onclick="switchVgcaTab(1)">
        <svg class="ic ic-sm" viewBox="0 0 24 24"><rect x="4" y="8" width="16" height="10" rx="2"/><path d="M8 8V5h8v3"/></svg>
        <span>USB Token (Thiết bị phần cứng)</span>
      </button>
      <button class="usb-tab-btn" id="vgTabBtn3" onclick="closeModal(); openSignatureModal();">
        <svg class="ic ic-sm" viewBox="0 0 24 24"><path d="M17 3a2.85 2.85 0 1 1 4 4L7.5 20.5 2 22l1.5-5.5Z"/></svg>
        <span>Ký tay / Con dấu ảnh</span>
      </button>
      <button class="usb-tab-btn" id="vgTabBtn2" onclick="switchVgcaTab(2)">
        <svg class="ic ic-sm" viewBox="0 0 24 24"><circle cx="12" cy="12" r="3"/><path d="M19.4 15a1.65 1.65 0 0 0 .33 1.82l.06.06a2 2 0 1 1-2.83 2.83l-.06-.06a1.65 1.65 0 0 0-1.82-.33"/></svg>
        <span>Driver &amp; Hạ tầng Ký số</span>
      </button>
    </div>

    <div id="vgTab1">
      <!-- HEADER DANH SÁCH CHỨNG THƯ TRÊN USB TOKEN (GIỐNG ẢNH 4) -->
      <div style="display:flex;justify-content:space-between;align-items:center;gap:8px;margin-bottom:10px;">
        <span style="font-size:12.8px;font-weight:500;color:var(--text-sub);" id="vgCertHeaderLbl">Chứng thư số tìm thấy trên USB Token (${vgcaCertList.length}):</span>
        <button class="eng-toggle-btn" onclick="manualRescanVgcaToken()">↻ Làm mới</button>
      </div>

      <div id="vgReaderBadge" style="margin-bottom:9px;"></div>
      <div id="vgCertCardsWrap"></div>

      <!-- KHU VỰC TÙY CHỈNH KHUNG KÝ (Chỉ hiện khi ĐÃ CẮM & NHẬN USB TOKEN!) -->
      <div id="vgConfigSection" style="display:none;margin-top:10px;">
        <div class="sub-card" style="margin-bottom:10px;">
          <div style="display:flex;justify-content:space-between;align-items:center;flex-wrap:wrap;gap:6px;margin-bottom:9px;">
            <span class="sub-title" style="margin-bottom:0;">👁️ Tùy chỉnh hiển thị trên khung ký số:</span>
            <div style="display:flex;gap:5px;flex-wrap:wrap;">
              <button class="mini-chip" style="color:#10B981;border-color:#10B981;" onclick="setVgcaVisPreset('full')">📋 Hiện đầy đủ</button>
              <button class="mini-chip" style="color:#F59E0B;border-color:#F59E0B;" onclick="setVgcaVisPreset('image_only')">🖼️ Chỉ hiện ảnh chữ ký</button>
            </div>
          </div>

          <div class="form-grid">
            <div class="form-group">
              <label class="form-label">Tên người ký / Đơn vị:</label>
              <div class="sig-vis-row">
                <input id="vgSignerName" class="form-control" value="${draft ? (draft.signer_cn||'').replace(/"/g,'&quot;') : ''}" placeholder="">
                <label class="sig-vis-chk"><input type="checkbox" id="vgShowSigner" ${vis.show_signer ? 'checked' : ''}> Hiện</label>
              </div>
            </div>
            <div class="form-group">
              <label class="form-label">Đơn vị chứng thực CA:</label>
              <div class="sig-vis-row">
                <input id="vgIssuerName" class="form-control" value="${draft ? (draft.issuer_cn||'').replace(/"/g,'&quot;') : ''}" placeholder="">
                <label class="sig-vis-chk"><input type="checkbox" id="vgShowIssuer" ${vis.show_issuer ? 'checked' : ''}> Hiện</label>
              </div>
            </div>
            <div class="form-group">
              <label class="form-label">Kiểu tiêu đề hành chính:</label>
              <div class="sig-vis-row">
                <select id="vgStyle" class="form-control">
                  <option value="vgca_pheduyet" ${draft && draft.sig_style==='vgca_pheduyet'?'selected':''}>Ký phê duyệt / Lãnh đạo (VGCA)</option>
                  <option value="vgca_banhanh" ${draft && draft.sig_style==='vgca_banhanh'?'selected':''}>Ký ban hành điện tử (VGCA)</option>
                  <option value="vgca_saoy" ${draft && draft.sig_style==='vgca_saoy'?'selected':''}>Ký sao y điện tử (VGCA)</option>
                  <option value="token_ca" ${(!draft || draft.sig_style==='token_ca')?'selected':''}>Chữ ký số USB Token chuẩn</option>
                </select>
                <label class="sig-vis-chk"><input type="checkbox" id="vgShowHeader" ${vis.show_header ? 'checked' : ''}> Hiện</label>
              </div>
            </div>
            <div class="form-group">
              <label class="form-label">Địa điểm ký:</label>
              <div class="sig-vis-row">
                <input id="vgLoc" class="form-control" value="${draft ? (draft.location||'TP. Đồng Nai').replace(/"/g,'&quot;') : 'TP. Đồng Nai'}">
                <label class="sig-vis-chk"><input type="checkbox" id="vgShowLocation" ${vis.show_location ? 'checked' : ''}> Hiện</label>
              </div>
            </div>
          </div>

          <div class="form-group">
            <label class="form-label">Nội dung / Lý do ký:</label>
            <div class="sig-vis-row">
              <input id="vgReason" class="form-control" value="${draft ? (draft.reason||'Ký duyệt văn bản điện tử').replace(/"/g,'&quot;') : 'Ký duyệt văn bản điện tử'}">
              <label class="sig-vis-chk"><input type="checkbox" id="vgShowReason" ${vis.show_reason ? 'checked' : ''}> Hiện</label>
            </div>
          </div>

          <div style="display:flex;gap:14px;flex-wrap:wrap;margin-bottom:8px;font-size:12px;font-weight:500;">
            <label style="display:flex;align-items:center;gap:5px;cursor:pointer;"><input type="checkbox" id="vgShowTime" ${vis.show_time ? 'checked' : ''}> 🕒 Hiển thị Thời gian ký</label>
            <label style="display:flex;align-items:center;gap:5px;cursor:pointer;"><input type="checkbox" id="vgShowBorder" ${vis.show_border ? 'checked' : ''}> ▭ Hiển thị Khung viền &amp; nền mờ</label>
          </div>

          <div class="form-group" style="margin-bottom:8px;">
            <label class="form-label">Ảnh con dấu / chữ ký tay đính kèm (Tự xóa nền trắng):</label>
            <input type="file" accept="image/*" class="form-control" onchange="onVgcaSigImgPicked(this)">
            ${vgcaSigImgPreviewUrl ? `<div style="margin-top:4px;font-size:11.5px;color:#10B981;font-weight:600;">✅ Đã nạp ảnh chữ ký / con dấu đính kèm</div>` : ""}
          </div>

          ${posConfirmed
            ? `<div style="background:rgba(16,185,129,0.14);border:1.5px solid #10B981;border-radius:9px;padding:8px 11px;font-size:12.2px;color:#10B981;font-weight:600;margin-bottom:8px;display:flex;justify-content:space-between;align-items:center;flex-wrap:wrap;gap:6px;">
                 <span>✓ Đã chốt vị trí ký số: Trang ${posPage + 1} — Kích thước ${posWMm} × ${posHMm} mm</span>
                 <button class="mini-chip" style="color:#2563EB;border-color:#2563EB;" onclick="startVisualTokenSignPlacement()">📍 Chỉnh lại vị trí</button>
               </div>`
            : `<div style="background:rgba(194,107,59,0.09);border:1px dashed #C26B3B;border-radius:9px;padding:7px 11px;font-size:11.8px;color:var(--text-sub);margin-bottom:8px;">
                 💡 Bấm <b>"📍 Chọn vị trí trên trang"</b> để kéo thả &amp; chỉnh cỡ khung ký đẹp trước khi bấm <b>"✓ Xác nhận ký số"</b>.
               </div>`
          }

          <label style="font-size:12px;font-weight:500;display:flex;align-items:center;gap:6px;">
            <input type="checkbox" id="vgSaveInPlace" ${draft && draft.save_in_place ? 'checked' : ''}> Lưu đè trực tiếp vào tệp PDF gốc (bỏ chọn = tạo bản mới *_DaKySo.pdf)
          </label>
        </div>
      </div>

      <div id="vgSignRes" style="margin-top:8px;"></div>
    </div>

    <div id="vgTab2" style="display:none;">
      <div class="sub-card">
        <div class="sub-title">📡 Trạng thái hạ tầng Ký số phần cứng (Win32 WinSCard Realtime)</div>
        <div style="display:grid;grid-template-columns:1fr 1fr;gap:7px;font-size:12.2px;">
          <div>Dịch vụ Smart Card (SCardSvr): ${okB(st.scard_running)}</div>
          <div>Tự nạp chứng thư Token (CertPropSvc): ${okB(st.certprop_running)}</div>
          <div>VGCA Sign Service (Ban Cơ yếu): ${okB(st.vgca_running || st.vgca_installed)}</div>
          <div>Bảo mật .NET TLS 1.2 &amp; DNIS: ${okB(st.tls12_ok && st.trusted_dnis_ok)}</div>
        </div>
        <div style="font-size:12px;color:var(--text-sub);margin-top:8px;">
          <b>Thiết bị USB Token đang cắm:</b> ${st.hardware_tokens && st.hardware_tokens.length ? '<span style="color:#10B981;font-weight:600;">🔌 ' + st.hardware_tokens.map(h => h.token_type + ' [' + h.reader + ']').join(', ') + '</span>' : '<span style="color:#F59E0B;">Chưa cắm USB Token vào cổng USB</span>'}
        </div>
        <div style="font-size:12px;color:var(--text-sub);margin-top:4px;">
          <b>Driver USB Token / Plugin đã cài:</b> ${st.drivers_found && st.drivers_found.length ? '<span style="color:#10B981;font-weight:600;">' + st.drivers_found.join(', ') + '</span>' : '<span style="color:#F59E0B;">Chưa phát hiện DLL Driver (Bit4ID / SafeNet / VNPT / Viettel)</span>'}
        </div>
      </div>
      <div class="sub-card" style="margin-bottom:0;">
        <div class="sub-title">🚀 Bộ cài Tự động tải &amp; cài Driver Token VGCA / VNPT-CA / Viettel-CA (1-Click)</div>
        <p style="font-size:12.2px;color:var(--text-sub);line-height:1.55;margin-bottom:10px;">
          Tự nâng quyền Admin, quét phần cứng USB Token đang cắm, tự tải &amp; cài đúng Driver Bit4ID / SafeNet / VGCA Sign Service / VNPT-CA và bật dịch vụ <b>SCardSvr + CertPropSvc + ScDeviceEnum + TLS 1.2</b>.
        </p>
        <div style="display:flex;gap:8px;flex-wrap:wrap;">
          <button class="btn btn-primary" onclick="runKySoDriverInstaller()">🚀 Tự động tải &amp; cài Driver Token</button>
          <button class="btn btn-success" onclick="runFixKySoEnv()">⚡ Bật Smart Card &amp; Sửa lỗi Windows</button>
          <button class="btn btn-secondary" onclick="launchLocalVgcaService()">▶️ Bật VGCA Service</button>
          <button class="btn btn-secondary" onclick="exportKySoBat()">💾 Xuất file .BAT</button>
        </div>
        <div id="vgDriverMsg" style="margin-top:9px;"></div>
      </div>
    </div>`;

  document.getElementById("modalFooter").innerHTML = `
    <button class="btn btn-secondary" style="margin-right:auto;color:#EF4444;" onclick="closeModal(); openStripSignatureModal()" ${!docSt ? 'disabled' : ''} title="Xóa chữ ký số trong file PDF không làm hỏng nội dung gốc">🗑️ Xóa CKS (${sigCount})</button>
    <button class="btn btn-secondary" id="btnStartPlaceTokenSign" onclick="startVisualTokenSignPlacement()" disabled>📍 ${posConfirmed ? 'Chỉnh vị trí ký' : 'Chọn vị trí trên trang'}</button>
    <button class="btn" id="btnConfirmSignWithPin" style="background:#C26B3B;color:#FFFFFF;font-weight:600;" onclick="confirmSignFromModalWithPin()" disabled>✓ Xác nhận</button>`;

  refreshVgcaCertDropdownAndFields(st, false, draft);
}

function setVgcaVisPreset(mode) {
  const full = (mode === "full");
  ["vgShowSigner","vgShowIssuer","vgShowHeader","vgShowReason","vgShowTime","vgShowBorder"].forEach(id => {
    const el = document.getElementById(id); if (el) el.checked = full;
  });
  const locEl = document.getElementById("vgShowLocation");
  if (locEl) locEl.checked = false;
  showToast(full ? "📋 Đã bật hiển thị đầy đủ thông tin chữ ký số" : "🖼️ Đã chuyển sang chế độ Chỉ hiện ảnh chữ ký / con dấu");
}

function readVgcaVisibilityFromModal() {
  return {
    show_signer: !!(document.getElementById("vgShowSigner") || {}).checked,
    show_issuer: !!(document.getElementById("vgShowIssuer") || {}).checked,
    show_header: !!(document.getElementById("vgShowHeader") || {}).checked,
    show_location: !!(document.getElementById("vgShowLocation") || {}).checked,
    show_reason: !!(document.getElementById("vgShowReason") || {}).checked,
    show_time: !!(document.getElementById("vgShowTime") || {}).checked,
    show_border: !!(document.getElementById("vgShowBorder") || {}).checked
  };
}

function buildDraftFromVgcaModal() {
  const st = getDoc();
  if (vgcaSelectedIdx < 0 || !vgcaCertList[vgcaSelectedIdx]) return null;
  const cert = vgcaCertList[vgcaSelectedIdx];
  const prevBox = (tokenSignDraft && tokenSignDraft.kind !== "hand")
    ? { x: tokenSignDraft.x, y: tokenSignDraft.y, w: tokenSignDraft.w, h: tokenSignDraft.h, page_idx: tokenSignDraft.page_idx, position_confirmed: tokenSignDraft.position_confirmed }
    : { x: 0.54, y: 0.76, w: 0.38, h: 0.13, page_idx: st ? st.currentPage : 0, position_confirmed: false };

  let imgObj = tokenSignDraft ? tokenSignDraft.sig_img_obj : null;
  if (vgcaSigImgPreviewUrl && (!imgObj || imgObj.src !== vgcaSigImgPreviewUrl)) {
    imgObj = new Image();
    imgObj.onload = () => redrawOverlay();
    imgObj.src = vgcaSigImgPreviewUrl;
  }

  return {
    cert,
    signer_cn: ((document.getElementById("vgSignerName") || {}).value || cert.cn || cert.subject || "Người ký số").trim(),
    issuer_cn: ((document.getElementById("vgIssuerName") || {}).value || cert.issuer || "USB Token").trim(),
    sig_style: (document.getElementById("vgStyle") || {}).value || "token_ca",
    reason: ((document.getElementById("vgReason") || {}).value || "").trim(),
    location: ((document.getElementById("vgLoc") || {}).value || "").trim(),
    save_in_place: !!(document.getElementById("vgSaveInPlace") || {}).checked,
    visibility: readVgcaVisibilityFromModal(),
    sig_img_file: vgcaSigImgFile,
    sig_img_obj: imgObj,
    placing: false,
    ...prevBox
  };
}

function refreshVgcaCertDropdownAndFields(st, fromAutoPoll, draft) {
  const hdr = document.getElementById("vgCertHeaderLbl");
  const rBadge = document.getElementById("vgReaderBadge");
  const wrap = document.getElementById("vgCertCardsWrap");
  const cfgSec = document.getElementById("vgConfigSection");
  const btnPlace = document.getElementById("btnStartPlaceTokenSign");
  const btnSign = document.getElementById("btnConfirmSignWithPin");
  const docSt = getDoc();
  if (!wrap) return;

  const inserted = !!st.token_inserted;
  const hwTokens = st.hardware_tokens || [];
  if (hdr) hdr.innerHTML = `Chứng thư số tìm thấy trên USB Token (${vgcaCertList.length}):`;

  // TRƯỜNG HỢP 1: CHƯA CẮM USB TOKEN -> KHÔNG ĐƯỢC TỰ HIỂN THỊ BẤT KỲ THÔNG TIN CHỨNG THƯ NÀO!
  if (!inserted || !vgcaCertList.length) {
    vgcaSelectedIdx = -1;
    if (cfgSec) cfgSec.style.display = "none";
    if (btnPlace) btnPlace.disabled = true;
    if (btnSign) btnSign.disabled = true;
    if (rBadge) rBadge.innerHTML = "";
    const sn = document.getElementById("vgSignerName"); if (sn) sn.value = "";
    const iss = document.getElementById("vgIssuerName"); if (iss) iss.value = "";

    if (inserted && hwTokens.length) {
      // Đã thấy phần cứng USB Token cắm vào nhưng Windows chưa nạp được chứng thư (chưa cài driver hoặc Token trống)
      wrap.innerHTML = `
        <div class="usb-empty-box" style="border-color:#F59E0B;">
          <div style="font-size:26px;margin-bottom:6px;">🔌</div>
          <div style="font-size:13.5px;font-weight:600;color:var(--text);margin-bottom:5px;">Đã phát hiện thiết bị: ${hwTokens.map(h => h.token_type).join(", ")}</div>
          <div style="font-size:12px;color:var(--text-muted);margin-bottom:10px;line-height:1.55;">
            Đầu đọc: <b>${hwTokens.map(h => h.reader).join(", ")}</b>${hwTokens[0].atr ? ` · Mã ATR: <code>${hwTokens[0].atr}</code>` : ""}<br>
            Chưa đọc được chứng thư số từ thiết bị. Hãy kiểm tra phần mềm quản lý USB Token (Token Manager) đã mở hoặc sang tab <b>Driver &amp; Hạ tầng Ký số</b> để cài Driver tự động!
          </div>
          <div style="display:flex;justify-content:center;gap:8px;flex-wrap:wrap;">
            <button class="btn btn-secondary" onclick="manualRescanVgcaToken()">↻ Quét lại chứng thư</button>
            <button class="btn btn-primary" onclick="switchVgcaTab(2)">🛠️ Cài Driver USB Token</button>
          </div>
        </div>`;
    } else {
      wrap.innerHTML = `
        <div class="usb-empty-box">
          <div style="font-size:28px;margin-bottom:6px;">🔐</div>
          <div style="font-size:13.6px;font-weight:600;color:var(--text);margin-bottom:5px;">Chưa phát hiện USB Token ký số</div>
          <div style="font-size:12.2px;color:var(--text-muted);line-height:1.6;max-width:460px;margin:0 auto;">
            Phần mềm hiện đang ở trạng thái chờ và <b>không tự hiển thị thông tin cũ</b> khi chưa có thiết bị.<br>
            Hãy cắm <b>USB Token ký số</b> (VGCA, Viettel-CA, VNPT-CA, BkavCA, FPT-CA, MISA, CA2...) vào cổng USB máy tính — hệ thống sẽ <b>tự động quét và nhận diện đầy đủ thông tin</b> trong 1–2 giây.
          </div>
          <div style="margin-top:11px;font-size:11.6px;color:#10B981;font-weight:500;">● Đang tự động lắng nghe cổng USB SmartCard (Win32 Native Realtime)...</div>
        </div>`;
    }
    return;
  }

  // TRƯỜNG HỢP 2: ĐÃ CẮM USB TOKEN & ĐỌC ĐÚNG CHỨNG THƯ PHẦN CỨNG!
  if (draft && draft.cert) {
    const idx = vgcaCertList.findIndex(c => c.thumbprint === draft.cert.thumbprint);
    vgcaSelectedIdx = idx >= 0 ? idx : 0;
  } else if (vgcaSelectedIdx < 0 || vgcaSelectedIdx >= vgcaCertList.length) {
    vgcaSelectedIdx = 0;
  }

  if (rBadge) {
    const hw = hwTokens[0] || {};
    rBadge.innerHTML = `<div style="background:rgba(16,185,129,0.12);border:1px solid rgba(16,185,129,0.4);color:#10B981;padding:6px 10px;border-radius:8px;font-size:12px;font-weight:500;display:flex;justify-content:space-between;align-items:center;flex-wrap:wrap;gap:6px;">
      <span>🔌 Đã kết nối thiết bị: <b>${hw.token_type || vgcaCertList[0].token_type || 'USB Token'}</b></span>
      <span style="font-size:11.2px;opacity:0.9;">${hw.reader || ''}${hw.atr ? ' · ATR: ' + hw.atr.slice(0, 18) + '…' : ''}</span>
    </div>`;
  }

  wrap.innerHTML = vgcaCertList.map((c, idx) => {
    const isSel = (idx === vgcaSelectedIdx);
    const orgLine = [c.org, c.ou].filter(Boolean).join(" — ") || "--";
    const algLine = [c.sig_alg, c.key_bits ? (c.key_bits + "-bit") : ""].filter(Boolean).join(" / ") || "SHA256RSA";
    const validBadge = c.expired
      ? `<span style="color:#EF4444;font-weight:600;">${c.not_after} (⚠️ Đã hết hạn)</span>`
      : `<span style="color:#10B981;font-weight:600;">${c.not_after}${typeof c.days_left === 'number' ? ' (Còn ' + c.days_left + ' ngày)' : ''}</span>`;
    return `
      <div class="usb-cert-card ${isSel ? 'selected' : ''}" onclick="selectVgcaCertCard(${idx})">
        <div class="usb-cert-head">
          <div style="display:flex;align-items:center;gap:9px;min-width:0;">
            <span class="usb-radio-dot"></span>
            <span style="font-size:14px;font-weight:600;color:var(--text);overflow:hidden;text-overflow:ellipsis;white-space:nowrap;">${c.issuer || 'USB Token CA'}</span>
          </div>
          <span class="usb-badge-green">USB Token</span>
        </div>
        <div class="usb-kv-grid">
          <div class="usb-kv-k">Họ và Tên</div><div class="usb-kv-v">${c.cn || c.subject || '--'}</div>
          <div class="usb-kv-k">Loại USB Token</div><div class="usb-kv-v">${c.token_type || 'USB Token phần cứng'}${c.hardware_reader ? ' <span style="color:var(--text-muted);font-weight:400;">(' + c.hardware_reader + ')</span>' : ''}</div>
          <div class="usb-kv-k">Số giấy tờ tùy thân</div><div class="usb-kv-v">${c.personal_id || '--'}</div>
          <div class="usb-kv-k">Tên doanh nghiệp / Cơ quan</div><div class="usb-kv-v">${orgLine}</div>
          <div class="usb-kv-k">Số giấy tờ pháp lý</div><div class="usb-kv-v">${c.legal_id || '--'}</div>
          <div class="usb-kv-k">Số seri</div><div class="usb-kv-v" style="font-family:Consolas,monospace;font-size:11.6px;">${c.serial || '--'}</div>
          <div class="usb-kv-k">Thuật toán &amp; Trình điều khiển</div><div class="usb-kv-v">${algLine}${c.provider ? ' · ' + c.provider : ''}</div>
          <div class="usb-kv-k">Hiệu lực đến</div><div class="usb-kv-v">${validBadge} <span style="color:var(--text-muted);font-weight:400;">(từ ${c.not_before || '--'})</span></div>
        </div>
      </div>`;
  }).join("");

  if (cfgSec) cfgSec.style.display = "block";
  if (btnPlace) btnPlace.disabled = !docSt;
  if (btnSign) btnSign.disabled = !docSt;
  onVgcaCertChanged(!!draft);

  if (fromAutoPoll && vgcaCertList.length) {
    showToast("🔌 Đã tự động nhận diện USB Token: " + (vgcaCertList[0].cn || vgcaCertList[0].issuer));
  }
}

function selectVgcaCertCard(idx) {
  vgcaSelectedIdx = idx;
  if (vgcaLastStatus) refreshVgcaCertDropdownAndFields(vgcaLastStatus, false, null);
}

function onVgcaCertChanged(keepManualFields) {
  const cert = (vgcaSelectedIdx >= 0 && vgcaCertList[vgcaSelectedIdx]) ? vgcaCertList[vgcaSelectedIdx] : null;
  if (!cert || keepManualFields) return;
  const sn = document.getElementById("vgSignerName"); if (sn) sn.value = cert.cn || cert.subject || "";
  const iss = document.getElementById("vgIssuerName"); if (iss) iss.value = cert.issuer || "";
  const loc = document.getElementById("vgLoc"); if (loc && cert.locality) loc.value = cert.locality;
  const sty = document.getElementById("vgStyle");
  if (sty) sty.value = cert.is_vgca ? "vgca_pheduyet" : "token_ca";
}

async function manualRescanVgcaToken() {
  showToast("↻ Đang quét phần cứng USB Token...");
  const r = await fetch("/api/win/sign/status?force=1");
  const st = await r.json();
  vgcaLastStatus = st;
  vgcaCertList = (st.token_inserted && Array.isArray(st.certs)) ? st.certs : [];
  vgcaLastCertSig = (st.token_inserted ? "IN:" : "OUT:") + vgcaCertList.map(c => c.thumbprint).join("|");
  refreshVgcaCertDropdownAndFields(st, false, null);
  showToast(vgcaCertList.length ? `✅ Đã nhận diện ${vgcaCertList.length} chứng thư số trên USB Token!` : "ℹ️ Chưa phát hiện USB Token nào đang cắm vào cổng USB.");
}

function onVgcaSigImgPicked(input) {
  vgcaSigImgFile = input.files && input.files[0] ? input.files[0] : null;
  vgcaSigImgPreviewUrl = "";
  if (vgcaSigImgFile) {
    const rd = new FileReader();
    rd.onload = ev => { vgcaSigImgPreviewUrl = ev.target.result; };
    rd.readAsDataURL(vgcaSigImgFile);
  }
}

function switchVgcaTab(n) {
  const t1 = document.getElementById("vgTab1"), t2 = document.getElementById("vgTab2");
  if (t1) t1.style.display = (n === 1) ? "block" : "none";
  if (t2) t2.style.display = (n === 2) ? "block" : "none";
  const b1 = document.getElementById("vgTabBtn1"), b2 = document.getElementById("vgTabBtn2");
  if (b1) b1.classList.toggle("active", n === 1);
  if (b2) b2.classList.toggle("active", n === 2);
}

function startVisualTokenSignPlacement() {
  const st = getDoc(); if (!st) { showToast("⚠️ Hãy mở tệp PDF cần ký trước!"); return; }
  const draft = buildDraftFromVgcaModal();
  if (!draft) {
    showToast("⚠️ Chưa có chứng thư số USB Token! Hãy cắm USB Token hoặc sang Tab 2 cài Driver.");
    return;
  }
  draft.kind = "token";
  draft.placing = true;
  if (!isFinite(draft.x) || !isFinite(draft.y) || !isFinite(draft.w) || !isFinite(draft.h)) {
    draft.x = 0.54; draft.y = 0.76; draft.w = 0.38; draft.h = 0.13;
  }
  tokenSignDraft = draft;
  dragState = null;

  closeModal();
  closeSigModal();
  closeOrganizeGrid(true);
  if (st.viewMode !== "single") setViewMode("single", true);
  if (draft.page_idx !== undefined && draft.page_idx !== st.currentPage) loadPage(draft.page_idx);
  setTool("select");
  updatePlacementBarText();
  document.getElementById("tokenSignBar").classList.add("open");
  syncOverlaySize();
  redrawOverlay();
  requestAnimationFrame(() => { syncOverlaySize(); redrawOverlay(); });
  showToast("📍 Kéo khung chữ ký số đến vị trí đẹp rồi bấm '✓ Áp dụng vị trí' để quay lại bảng ký số!");
}

function confirmTokenSignPosition() {
  const st = getDoc();
  if (!st || !tokenSignDraft) return;
  dragState = null;
  if (tokenSignDraft.kind === "hand") {
    const b = tokenSignDraft;
    tokenSignDraft = null;
    document.getElementById("tokenSignBar").classList.remove("open");
    ovCanvas.style.cursor = TOOL_CURSORS[activeTool] || "default";
    const anns = getPageAnns();
    anns.push({ type: "signature", src: b.src, x: b.x, y: b.y, w: b.w, h: b.h });
    getPageRedo().length = 0;
    selectedAnnIdx = anns.length - 1;
    markDocDirty(st);
    renderCommentsPanel();
    setTool("select", true);
    syncOverlaySize();
    redrawOverlay();
    showToast(`✓ Đã đặt chữ ký tay vào Trang ${st.currentPage + 1} — Bấm Ctrl+S (Lưu) để ghi vĩnh viễn vào PDF!`);
    return;
  }
  tokenSignDraft.page_idx = st.currentPage;
  tokenSignDraft.position_confirmed = true;
  tokenSignDraft.placing = false;
  document.getElementById("tokenSignBar").classList.remove("open");
  ovCanvas.style.cursor = TOOL_CURSORS[activeTool] || "default";
  redrawOverlay();
  showToast(`✓ Đã áp dụng vị trí ký số tại Trang ${st.currentPage + 1} — Kiểm tra thông tin và bấm Xác nhận Ký số!`);
  openVgcaTokenModal(true);
}

function jumpLastPageForSign() {
  const st = getDoc(); if (!st) return;
  loadPage(Math.max(0, st.info.page_count - 1));
  updatePlacementBarText();
}

function cancelTokenSignPlacement(reopenModal) {
  const wasToken = !!(tokenSignDraft && tokenSignDraft.kind !== "hand" && tokenSignDraft.placing);
  if (tokenSignDraft) {
    if (tokenSignDraft.kind === "hand") tokenSignDraft = null;
    else tokenSignDraft.placing = false;
  }
  dragState = null;
  const bar = document.getElementById("tokenSignBar");
  if (bar) bar.classList.remove("open");
  if (ovCanvas) ovCanvas.style.cursor = TOOL_CURSORS[activeTool] || "default";
  redrawOverlay();
  if (reopenModal && wasToken) {
    openVgcaTokenModal(true);
  }
}

function confirmSignFromModalWithPin() {
  const st = getDoc(); if (!st) { showToast("⚠️ Hãy mở tệp PDF trước!"); return; }
  const draft = buildDraftFromVgcaModal();
  if (!draft) { showToast("⚠️ Chưa phát hiện chứng thư số USB Token!"); return; }
  if (draft.page_idx === undefined) draft.page_idx = st.currentPage;
  tokenSignDraft = draft;
  promptPinAndSignToken();
}

function promptPinAndSignToken() {
  const st = getDoc();
  if (!st || !tokenSignDraft) return;
  if (tokenSignDraft.placing) {
    tokenSignDraft.page_idx = st.currentPage;
    tokenSignDraft.position_confirmed = true;
    tokenSignDraft.placing = false;
    document.getElementById("tokenSignBar").classList.remove("open");
    redrawOverlay();
  }
  stopVgcaAutoPoll();
  const b = tokenSignDraft;
  const pNum = (b.page_idx !== undefined ? b.page_idx : st.currentPage) + 1;
  const pInfo = st.info.pages[pNum - 1] || { width_mm: 210, height_mm: 297 };
  const wMm = Math.round(b.w * (pInfo.width_mm || 210)), hMm = Math.round(b.h * (pInfo.height_mm || 297));

  document.getElementById("modalTitle").innerHTML = `<span>🔑</span><span>Xác nhận Mật khẩu / Mã PIN USB Token để Ký số</span>`;
  document.getElementById("modalBody").innerHTML = `
    <div class="sub-card">
      <div class="sub-title">🪪 Thông tin ký số đã xác nhận</div>
      <div style="font-size:12.4px;line-height:1.65;">
        <div><b>Chủ chứng thư:</b> ${b.signer_cn}</div>
        <div><b>Nhà cung cấp CA:</b> ${b.issuer_cn}</div>
        <div><b>Vị trí ký đã chọn:</b> <span style="color:#10B981;font-weight:800;">Trang ${pNum} (${wMm} × ${hMm} mm)</span></div>
      </div>
    </div>
    <div class="sub-card" style="margin-bottom:0;">
      <div class="sub-title">🔒 Nhập Mật khẩu (Mã PIN) của USB Token ký số</div>
      <div class="form-group">
        <label class="form-label">Mã PIN USB Token (nhập trực tiếp để tự động xác thực, hoặc để trống nếu muốn nhập trên khung PIN của Driver hãng):</label>
        <div style="display:flex;gap:6px;">
          <input id="vgTokenPinInput" type="password" class="form-control" style="flex:1;" placeholder="Nhập mã PIN USB Token (vd: 12345678)..." onkeydown="if(event.key==='Enter'){event.preventDefault();executeTokenSignWithPin();}">
          <button class="btn btn-secondary" type="button" onclick="toggleTokenPinEye()" title="Hiện/Ẩn mã PIN">👁️</button>
        </div>
      </div>
      <div id="vgPinExecMsg" style="margin-top:6px;"></div>
    </div>`;
  document.getElementById("modalFooter").innerHTML = `
    <button class="btn btn-secondary" onclick="openVgcaTokenModal(true)">← Quay lại bảng ký</button>
    <button class="btn btn-success" id="btnExecPinSignOk" onclick="executeTokenSignWithPin()">✅ OK — Xác nhận Ký số ngay</button>`;
  document.getElementById("appModal").classList.add("open");
  setTimeout(() => { const el = document.getElementById("vgTokenPinInput"); if (el) el.focus(); }, 60);
}

function toggleTokenPinEye() {
  const inp = document.getElementById("vgTokenPinInput");
  if (inp) inp.type = (inp.type === "password") ? "text" : "password";
}

async function executeTokenSignWithPin() {
  const st = getDoc();
  if (!st || !tokenSignDraft) return;
  const b = tokenSignDraft;
  const pinVal = ((document.getElementById("vgTokenPinInput") || {}).value || "").trim();
  const btn = document.getElementById("btnExecPinSignOk");
  const msgEl = document.getElementById("vgPinExecMsg");
  btn.disabled = true; btn.textContent = "🔑 Đang xác thực USB Token & Ký số PKCS#7...";
  msgEl.innerHTML = `<div style="color:#60A5FA;font-size:12.2px;font-weight:600;">⏳ Đang ký số vào vị trí đã chọn${pinVal ? ' bằng mã PIN vừa nhập' : ' (vui lòng nhập PIN nếu cửa sổ USB Token hiện lên)'}...</div>`;

  const targetPage = (b.page_idx !== undefined) ? b.page_idx : st.currentPage;
  const fd = new FormData();
  fd.append("thumbprint", b.cert.thumbprint);
  fd.append("signer_cn", b.signer_cn);
  fd.append("issuer_cn", b.issuer_cn);
  fd.append("sig_style", b.sig_style);
  fd.append("reason", b.reason);
  fd.append("location", b.location);
  fd.append("page_idx", targetPage);
  fd.append("rect_x", b.x.toFixed(5));
  fd.append("rect_y", b.y.toFixed(5));
  fd.append("rect_w", b.w.toFixed(5));
  fd.append("rect_h", b.h.toFixed(5));
  fd.append("visibility", JSON.stringify(b.visibility || defaultSigVisibility()));
  fd.append("token_pin", pinVal);
  fd.append("save_in_place", b.save_in_place ? "true" : "false");
  if (b.sig_img_file) fd.append("sig_image", b.sig_img_file);

  try {
    const r = await fetch(`/api/doc/${st.info.doc_id}/sign_token`, { method: "POST", body: fd });
    const d = await r.json();
    btn.disabled = false; btn.textContent = "✅ OK — Xác nhận Ký số ngay";
    if (!d.success) {
      msgEl.innerHTML = `<div style="background:rgba(220,38,38,0.14);border:1px solid #EF4444;color:#FCA5A5;border-radius:8px;padding:8px;font-size:12px;font-weight:600;">❌ ${d.error}</div>`;
      return;
    }
    tokenSignDraft = null;
    if (d.updated_doc) st.info = d.updated_doc;
    st.isDirty = false; st.renderRev = (st.renderRev || 1) + 1;
    renderDocTabsBar(); renderThumbnails(); renderSignaturesPane(); loadPage(targetPage);
    showToast("✅ " + d.message);

    document.getElementById("modalTitle").innerHTML = `<span>✅</span><span>Ký số USB Token / VGCA thành công!</span>`;
    document.getElementById("modalBody").innerHTML = `
      <div style="background:rgba(16,185,129,0.14);border:1.5px solid #10B981;border-radius:10px;padding:13px;font-size:13px;line-height:1.6;">
        <div style="color:#10B981;font-weight:800;margin-bottom:6px;">✅ ${d.message}</div>
        <div><b>Tệp đã ký số:</b> ${d.filename} (${d.size_kb} KB)</div>
        <div style="font-size:11.8px;color:var(--text-sub);word-break:break-all;margin-top:4px;">📂 ${d.saved_path}</div>
        <div style="font-size:11.5px;color:var(--text-muted);margin-top:6px;">💡 Mẹo: Bạn có thể bấm <b>Ctrl+Z</b> để hoàn tác ký số hoặc dùng nút <b>Xóa CKS</b> bất kỳ lúc nào mà không ảnh hưởng nội dung gốc!</div>
      </div>`;
    document.getElementById("modalFooter").innerHTML = `
      <a class="btn btn-success" href="${d.download_url}" download="${d.filename}">⬇️ Tải tệp đã ký số</a>
      <button class="btn btn-secondary" onclick="openFolderEncoded('${encodeURIComponent(d.saved_path)}')">📁 Mở thư mục</button>
      <button class="btn btn-primary" onclick="closeModal()">Đóng</button>`;
    document.getElementById("appModal").classList.add("open");
  } catch (err) {
    btn.disabled = false; btn.textContent = "✅ OK — Xác nhận Ký số ngay";
    msgEl.innerHTML = `<div style="color:#EF4444;font-weight:700;font-size:12px;">❌ ${err.message}</div>`;
  }
}

async function runFixKySoEnv() {
  const r = await fetch("/api/win/sign/fix_env", { method: "POST" });
  const d = await r.json();
  document.getElementById("vgDriverMsg").innerHTML = d.success
    ? `<div style="color:#10B981;font-weight:700;font-size:12.2px;">✅ ${d.message}</div>`
    : `<div style="color:#EF4444;font-weight:700;font-size:12.2px;">❌ ${d.error}</div>`;
}

async function runKySoDriverInstaller() {
  const r = await fetch("/api/win/sign/run_installer", { method: "POST" });
  const d = await r.json();
  document.getElementById("vgDriverMsg").innerHTML = d.success
    ? `<div style="color:#10B981;font-weight:700;font-size:12.2px;">✅ ${d.message}</div>`
    : `<div style="color:#EF4444;font-weight:700;font-size:12.2px;">❌ ${d.error}</div>`;
}

async function exportKySoBat() {
  const r = await fetch("/api/win/sign/export_installer", { method: "POST" });
  const d = await r.json();
  if (!d.success) { showToast("❌ " + d.error); return; }
  const a = document.createElement("a"); a.href = d.download_url; a.download = d.filename; a.click();
  showToast("💾 " + d.message);
}

async function launchLocalVgcaService() {
  const r = await fetch("/api/win/sign/launch_vgca", { method: "POST" });
  const d = await r.json();
  showToast(d.success ? "🚀 " + d.message : "⚠️ " + d.error);
}

function openSettingsModal() {
  const e = sysStatus.engines || {};
  const b = ok => ok ? `<span style="color:#10B981;font-weight:700;">● Sẵn sàng</span>` : `<span style="color:#F59E0B;font-weight:700;">○ Tùy chọn</span>`;
  const curM = sysStatus.gemini_model || "gemini-3.8-flash";
  const curFast = sysStatus.gemini_fast_model || "gemini-3.7-flash";
  const curThink = sysStatus.gemini_thinking_level || "low";
  const hasKey = !!sysStatus.gemini_has_key;
  const keyMask = hasKey ? (sysStatus.gemini_key_masked || "Đã nhập") : "Chưa nhập (Tự nhập khi cần dùng AI)";
  const isEph = (sysStatus.gemini_key_ephemeral !== false);
  const catalog = sysStatus.gemini_catalog || [];
  const freeModels = catalog.filter(m => m.tier === "free");
  const paidModels = catalog.filter(m => m.tier === "paid");

  const mkOpt = m => `<option value="${m.id}" ${m.id === curM ? 'selected' : ''}>${m.label}</option>`;
  const modelOpts =
    `<optgroup label="⭐ Gói Miễn Phí — Google AI Studio Free (Khuyên dùng cho Key hiện tại)">${freeModels.map(mkOpt).join("")}</optgroup>` +
    `<optgroup label="💎 Gói Trả Phí — Paid Tier / Đã bật Billing trên AI Studio">${paidModels.map(mkOpt).join("")}</optgroup>` +
    (!catalog.some(m => m.id === curM) ? `<option value="${curM}" selected>${curM} (Tùy chỉnh)</option>` : "");

  const fastList = [
    ["gemini-3.7-flash", "gemini-3.7-flash (Khuyên dùng Free — Nhanh & Ổn định)"],
    ["gemini-3.8-flash", "gemini-3.8-flash (Chuẩn nhất Free)"],
    ["gemini-3.5-flash-lite", "gemini-3.5-flash-lite (Siêu tốc — Hạn mức Free rất cao)"],
    ["gemini-3.6-flash", "gemini-3.6-flash (Dự phòng Free)"],
    ["gemini-4-hydrogen", "gemini-4-hydrogen (Chỉ gói Paid Tier)"]
  ];
  const fastOpts = fastList.map(([id, lbl]) => `<option value="${id}" ${id === curFast ? 'selected' : ''}>${lbl}</option>`).join("");

  document.getElementById("modalTitle").innerHTML = `<span>⚙️</span><span>Tùy chọn RinPDF Pro & Động cơ AI Gemini</span>`;
  document.getElementById("modalBody").innerHTML = `
    <div class="form-group"><label class="form-label">Thư mục tự động lưu tệp:</label><input id="sOut" class="form-control" value="${sysStatus.output_dir || ''}"></div>
    <div class="sub-card">
      <div class="sub-title">🤖 Cấu hình Gemini API Key (Hỗ trợ cả Google AI Studio Free & Paid Tier)</div>
      <div style="font-size:11.6px;color:var(--text-sub);margin-bottom:8px;">
        🔑 Trạng thái Key: <code style="color:${hasKey ? '#60A5FA' : '#F59E0B'};font-weight:700;">${keyMask}</code> ${hasKey ? (isEph ? '<span style="color:#10B981;font-weight:700;">(Chỉ giữ trong phiên này)</span>' : '<span style="color:#38BDF8;font-weight:700;">(Đã lưu trên máy)</span>') : ''} • ${sysStatus.gemini_plan === 'paid' ? '<span style="color:#F59E0B;font-weight:800;">💎 Gói Paid / Billing (Gemini 4 Pro)</span>' : '<span style="color:#10B981;font-weight:800;">⭐ Gói Miễn phí AI Studio (Gemini 3.8 Flash)</span>'}
      </div>
      <div class="form-group">
        <label class="form-label">Nhập Gemini API Key của bạn (lấy miễn phí tại <a href="https://aistudio.google.com/apikey" target="_blank" style="color:#60A5FA;">aistudio.google.com/apikey</a>):</label>
        <div style="display:flex;gap:6px;flex-wrap:wrap;">
          <input id="sKey" type="password" class="form-control" style="flex:1;min-width:170px;" placeholder="Dán Gemini API Key cá nhân của bạn mỗi khi cần dùng AI">
          <button class="btn btn-secondary" type="button" style="padding:7px 9px;" title="Hiện / Ẩn API Key" onclick="const i=document.getElementById('sKey'); i.type=(i.type==='password'?'text':'password');">👁️</button>
          <button class="btn btn-success" style="white-space:nowrap;" id="btnTestAiKey" onclick="testGeminiKeyNow(false)">🧪 Kiểm tra Key</button>
          <button class="btn btn-primary" style="white-space:nowrap;" id="btnAutoProbeAi" onclick="testGeminiKeyNow(true)">🤖 Tự dò Model</button>
          ${hasKey ? `<button class="btn btn-secondary" style="color:#EF4444;white-space:nowrap;" onclick="clearGeminiKeyNow()">🗑️ Xóa Key</button>` : ''}
        </div>
        <label style="display:flex;align-items:center;gap:7px;font-size:11.8px;font-weight:600;color:var(--text-sub);margin-top:6px;cursor:pointer;">
          <input type="checkbox" id="sKeyEphemeral" ${isEph ? 'checked' : ''}>
          <span>🔒 Chỉ giữ Key trong phiên làm việc này (Tự động xóa sạch khi tắt phần mềm — không lưu ra ổ cứng)</span>
        </label>
      </div>
      <div class="form-group">
        <label class="form-label">Model AI chính (Xuất Word AI, Excel AI, OCR & Tự xoay thẳng ảnh scan):</label>
        <select id="sModel" class="form-control" onchange="onSettingsModelChange()">${modelOpts}</select>
      </div>
      <div class="form-grid" style="margin-bottom:6px;">
        <div class="form-group" style="margin-bottom:0;">
          <label class="form-label">Model AI Siêu tốc (chế độ Nhanh):</label>
          <select id="sFastModel" class="form-control">${fastOpts}</select>
        </div>
        <div class="form-group" style="margin-bottom:0;">
          <label class="form-label">Mức suy luận (chỉ Gemini 4 Paid):</label>
          <select id="sThinkLvl" class="form-control">
            <option value="low" ${curThink==='low'?'selected':''}>Thấp — Low (Nhanh nhất)</option>
            <option value="medium" ${curThink==='medium'?'selected':''}>Vừa — Medium (Cân bằng)</option>
            <option value="high" ${curThink==='high'?'selected':''}>Cao — High (Suy luận sâu)</option>
          </select>
        </div>
      </div>
      <div style="font-size:11.3px;color:var(--text-muted);line-height:1.45;">
        💡 Với tài khoản <b>Google AI Studio Miễn Phí (Free Tier)</b>, model mạnh nhất chạy ổn định là <code>gemini-3.8-flash</code> (dòng <code>gemini-4-*</code> sẽ báo lỗi 429 hết quota Paid). Nếu chọn nhầm, phần mềm sẽ <b>tự động chuyển ngay lập tức</b> về <code>gemini-3.8-flash</code> mà không chờ treo.
      </div>
      <div id="aiKeyTestRes" style="margin-top:8px;"></div>
    </div>
    <div class="form-group"><label class="form-label">Đường dẫn Tesseract-OCR:</label><input id="sTess" class="form-control" value="${sysStatus.tesseract_cmd || ''}"></div>
    <div class="sub-card" style="margin-bottom:0;">
      <div style="display:flex;justify-content:space-between;align-items:center;gap:8px;flex-wrap:wrap;margin-bottom:${localStorage.getItem('rinpdf_show_engines')==='1' ? '9px' : '0'};" id="engCardHead">
        <div style="display:flex;align-items:center;gap:8px;flex-wrap:wrap;">
          <span class="sub-title" style="margin-bottom:0;">⚡ 22 Động cơ lõi xử lý Realtime</span>
          <span id="engSummaryBadge" style="font-size:11.2px;font-weight:600;color:#10B981;background:rgba(16,185,129,0.12);padding:2px 8px;border-radius:99px;">${countReadyRealtimeEngines(e)}/22 Sẵn sàng · Cache ${(sysStatus.telemetry||{}).cache_pages||0}/${(sysStatus.telemetry||{}).cache_max||128} trang</span>
        </div>
        <div style="display:flex;align-items:center;gap:6px;">
          <button type="button" class="eng-toggle-btn" onclick="runRealtimeGcCleanup()" title="Giải phóng bộ nhớ đệm trang & OCR ngay lập tức">🧹 Dọn RAM</button>
          <button type="button" class="eng-toggle-btn" id="btnToggleEngines" onclick="toggleRealtimeEnginesPanel()">${localStorage.getItem('rinpdf_show_engines')==='1' ? '🙈 Ẩn chi tiết' : '👁️ Hiện chi tiết'}</button>
        </div>
      </div>
      <div id="realtimeEnginesBody" style="display:${localStorage.getItem('rinpdf_show_engines')==='1' ? 'grid' : 'none'};grid-template-columns:1fr 1fr;gap:6px 12px;font-size:12px;">
        <div>1. PyMuPDF Core (Render &amp; Tự xoay 4 tầng): ${b(e.pymupdf)}</div>
        <div>2. OpenCV + Pillow (Scan, Phẳng &amp; Logo): ${b(e.opencv && e.pillow)}</div>
        <div>3. Prefetch Đa luồng (Nạp trước trang kế): ${b(e.realtime_prefetcher)}</div>
        <div>4. Bộ đệm trang siêu tốc (128-slot LRU): ${b(e.page_lru_cache)}</div>
        <div>5. Giám sát USB Token phần cứng (WinSCard+ATR): ${b(e.smartcard_hw_watcher)}</div>
        <div>6. Ký số chuẩn PKCS#7 / VGCA (CryptoAPI/CNG): ${b(e.vgca_token_sign)}</div>
        <div>7. Tái tạo vân giấy &amp; Tẩy mực OpenCV TELEA: ${b(e.inpaint_telea)}</div>
        <div>8. Xóa/Nhúng CKS bảo toàn Vector (/AP /N): ${b(e.non_destructive_sig_ap)}</div>
        <div>9. Bôi đen hủy vĩnh viễn &amp; Mã hóa AES-256: ${b(e.true_redaction_aes256)}</div>
        <div>10. In ấn WinSpool (Booklet / Lề / Eco / 600 DPI): ${b(e.winspool_print_booklet)}</div>
        <div>11. Snapshot Undo/Redo toàn cục &amp; Khóa I/O: ${b(e.atomic_snapshot_history)}</div>
        <div>12. Tối ưu RAM &amp; Dọn tệp tạm tự động (GC): ${b(e.realtime_gc_optimizer)}</div>
        <div>13. Nắn phẳng 4 góc &amp; Khử bóng LAB OpenCV: ${b(e.opencv)}</div>
        <div>14. Cửa sổ Desktop Độc lập (WebView2 Native): ${b(e.native_desktop_window)}</div>
        <div>15. Gemini AI Vision (${curM}): ${b(e.gemini_ai)}</div>
        <div>16. Đa luồng AI Song song (4x Batch Worker): ${b(e.parallel_ai)}</div>
        <div>17. Tesseract OCR Offline (Tiếng Việt + Anh): ${b(e.ocr)}</div>
        <div>18. Lập chỉ mục Tìm kiếm OCR trang Scan: ${b(e.scan_search_indexer)}</div>
        <div>19. Xuất Word AI &amp; Công văn (python-docx): ${b(e.python_docx)}</div>
        <div>20. Xuất Word Bố cục gốc (pdf2docx): ${b(e.pdf2docx)}</div>
        <div>21. Xuất Excel AI chuẩn số liệu (openpyxl): ${b(e.openpyxl)}</div>
        <div>22. Xuất PowerPoint AI &amp; Office COM: ${b(e.pptx || e.office_com)}</div>
      </div>
    </div>
    <div class="sub-card" style="margin-top:10px;margin-bottom:0;"><div class="sub-title">⌨️ Tùy chỉnh phím tắt công cụ (VD: Ctrl+R, Ctrl+E, Ctrl+Shift+F):</div>
      <div style="display:grid;grid-template-columns:1fr 1fr;gap:7px;font-size:12px;">
        <div><label class="form-label">🧹 Cục tẩy đồng màu giấy:</label><input id="hk_eraser" class="form-control" style="padding:5px 8px;" value="${(sysStatus.tool_shortcuts||{}).eraser||'Ctrl+R'}"></div>
        <div><label class="form-label">✏️ Thêm / Sửa chữ:</label><input id="hk_text" class="form-control" style="padding:5px 8px;" value="${(sysStatus.tool_shortcuts||{}).text||'Ctrl+E'}"></div>
        <div><label class="form-label">🖊️ Bút vẽ:</label><input id="hk_draw" class="form-control" style="padding:5px 8px;" value="${(sysStatus.tool_shortcuts||{}).draw||'Ctrl+G'}"></div>
        <div><label class="form-label">🖍️ Tô sáng:</label><input id="hk_highlight" class="form-control" style="padding:5px 8px;" value="${(sysStatus.tool_shortcuts||{}).highlight||'Ctrl+H'}"></div>
        <div><label class="form-label">Gạch chân:</label><input id="hk_underline" class="form-control" style="padding:5px 8px;" value="${(sysStatus.tool_shortcuts||{}).underline||'Ctrl+U'}"></div>
        <div><label class="form-label">Gạch ngang:</label><input id="hk_strike" class="form-control" style="padding:5px 8px;" value="${(sysStatus.tool_shortcuts||{}).strike||'Ctrl+T'}"></div>
        <div><label class="form-label">🗒️ Ghi chú:</label><input id="hk_note" class="form-control" style="padding:5px 8px;" value="${(sysStatus.tool_shortcuts||{}).note||'Ctrl+M'}"></div>
        <div><label class="form-label">📐 Tự làm phẳng trang:</label><input id="hk_straighten" class="form-control" style="padding:5px 8px;" value="${(sysStatus.tool_shortcuts||{}).straighten||'Ctrl+Shift+F'}"></div>
        <div><label class="form-label">🔏 Chỉnh sửa / Xóa CKS:</label><input id="hk_strip_sig" class="form-control" style="padding:5px 8px;" value="${(sysStatus.tool_shortcuts||{}).strip_sig||'Ctrl+Shift+G'}"></div>
        <div><label class="form-label">⬛ Bôi đen bảo mật:</label><input id="hk_redact" class="form-control" style="padding:5px 8px;" value="${(sysStatus.tool_shortcuts||{}).redact||'Ctrl+Shift+X'}"></div>
      </div></div>`;
  document.getElementById("modalFooter").innerHTML = `<button class="btn btn-success" style="margin-right:auto;" onclick="openWindowsDefaultAppModal()">📌 Đặt mở PDF mặc định Windows</button><button class="btn btn-secondary" onclick="closeModal()">Đóng</button><button class="btn btn-primary" onclick="saveSettingsModal()">💾 Lưu tùy chọn</button>`;
  document.getElementById("appModal").classList.add("open");
  onSettingsModelChange();
}

function onSettingsModelChange() {
  const m = (document.getElementById("sModel") || {}).value || "";
  const tl = document.getElementById("sThinkLvl");
  if (tl) tl.disabled = !m.startsWith("gemini-4");
}

async function testGeminiKeyNow(autoProbe) {
  const btnT = document.getElementById("btnTestAiKey");
  const btnA = document.getElementById("btnAutoProbeAi");
  const out = document.getElementById("aiKeyTestRes");
  const model = document.getElementById("sModel").value;
  const api_key = document.getElementById("sKey").value.trim();
  btnT.disabled = true; btnA.disabled = true;
  out.innerHTML = `<div style="font-size:12px;color:#60A5FA;">⏳ ${autoProbe ? 'Đang tự động quét tìm Model mạnh nhất chạy được trên API Key của bạn...' : 'Đang kiểm tra kết nối tới <b>' + model + '</b>...'}</div>`;
  try {
    const r = await fetch("/api/ai/test_key", {
      method: "POST", headers: {"Content-Type":"application/json"},
      body: JSON.stringify({ api_key, model, auto_probe: !!autoProbe })
    });
    const d = await r.json();
    btnT.disabled = false; btnA.disabled = false;
    const recBtn = d.recommended_model
      ? `<div style="margin-top:7px;"><button class="btn btn-success" style="padding:5px 11px;font-size:12px;" onclick="applyRecommendedModel('${d.recommended_model}', '${d.recommended_fast_model || ''}')">✨ Chọn ngay model mạnh nhất: ${d.recommended_model}</button></div>`
      : "";
    const chips = (d.available_models || []).length
      ? `<div style="margin-top:7px;font-size:11.2px;color:var(--text-sub);"><b>Các model trên tài khoản (bấm để chọn nhanh — dòng 3.8/3.7/3.5 dùng Free):</b><div style="display:flex;flex-wrap:wrap;gap:4px;margin-top:4px;">`
        + d.available_models.slice(0, 12).map(m => `<button class="mini-chip" style="${m.startsWith('gemini-3') ? 'border-color:#10B981;color:#10B981;' : ''}" onclick="pickDiscoveredModel('${m}')">${m}</button>`).join("")
        + `</div></div>`
      : "";
    if (d.success) {
      if (autoProbe && d.recommended_model) applyRecommendedModel(d.recommended_model, d.recommended_fast_model || "");
      out.innerHTML = `<div style="background:rgba(16,185,129,0.14);border:1px solid #10B981;border-radius:8px;padding:9px;font-size:12px;color:#10B981;font-weight:700;">✅ ${d.message}${chips}</div>`;
    } else {
      out.innerHTML = `<div style="background:rgba(245,158,11,0.14);border:1px solid #F59E0B;border-radius:8px;padding:9px;font-size:12px;color:#FBBF24;font-weight:600;">⚠️ ${d.error}${recBtn}${chips}</div>`;
    }
  } catch (err) {
    btnT.disabled = false; btnA.disabled = false;
    out.innerHTML = `<div style="color:#EF4444;font-size:12px;font-weight:700;">❌ ${err.message}</div>`;
  }
}

function applyRecommendedModel(mid, fastMid) {
  pickDiscoveredModel(mid);
  if (fastMid) {
    const fsel = document.getElementById("sFastModel");
    if (fsel && Array.from(fsel.options).some(o => o.value === fastMid)) fsel.value = fastMid;
  }
  onSettingsModelChange();
}

function pickDiscoveredModel(mid) {
  const sel = document.getElementById("sModel");
  if (!Array.from(sel.options).some(o => o.value === mid)) {
    const opt = document.createElement("option"); opt.value = mid; opt.textContent = mid + " (Phát hiện từ Key)"; sel.appendChild(opt);
  }
  sel.value = mid;
  onSettingsModelChange();
  showToast("✅ Đã chọn model: " + mid + " — Bấm 'Lưu tùy chọn' để áp dụng!");
}

function countReadyRealtimeEngines(e) {
  if (!e) return 0;
  return [
    e.pymupdf, e.opencv && e.pillow, e.realtime_prefetcher, e.page_lru_cache,
    e.smartcard_hw_watcher, e.vgca_token_sign, e.inpaint_telea, e.non_destructive_sig_ap,
    e.true_redaction_aes256, e.winspool_print_booklet, e.atomic_snapshot_history,
    e.realtime_gc_optimizer, e.opencv, e.native_desktop_window, e.gemini_ai,
    e.parallel_ai, e.ocr, e.scan_search_indexer, e.python_docx, e.pdf2docx,
    e.openpyxl, e.pptx || e.office_com
  ].filter(Boolean).length;
}

function toggleRealtimeEnginesPanel() {
  const body = document.getElementById("realtimeEnginesBody");
  const btn = document.getElementById("btnToggleEngines");
  const head = document.getElementById("engCardHead");
  if (!body || !btn) return;
  const willShow = (body.style.display === "none");
  body.style.display = willShow ? "grid" : "none";
  if (head) head.style.marginBottom = willShow ? "9px" : "0";
  btn.textContent = willShow ? "🙈 Ẩn chi tiết" : "👁️ Hiện chi tiết";
  try { localStorage.setItem("rinpdf_show_engines", willShow ? "1" : "0"); } catch (e) {}
}

async function runRealtimeGcCleanup() {
  try {
    const r = await fetch("/api/system/gc_cleanup", { method: "POST" });
    const d = await r.json();
    showToast(d.success ? "🧹 " + d.message : "⚠️ Không thể dọn RAM.");
    const stR = await fetch("/api/status");
    sysStatus = await stR.json();
    const badge = document.getElementById("engSummaryBadge");
    if (badge && sysStatus.engines) {
      badge.textContent = `${countReadyRealtimeEngines(sysStatus.engines)}/22 Sẵn sàng · Cache ${(sysStatus.telemetry||{}).cache_pages||0}/${(sysStatus.telemetry||{}).cache_max||128} trang`;
    }
  } catch (e) { showToast("⚠️ Lỗi dọn bộ nhớ đệm."); }
}

async function saveSettingsModal() {
  const hk = Object.assign({}, DEFAULT_TOOL_SHORTCUTS, sysStatus.tool_shortcuts || {});
  ["eraser","text","draw","highlight","underline","strike","note","straighten","strip_sig","redact"].forEach(k => {
    const el = document.getElementById("hk_" + k);
    if (el && el.value.trim()) hk[k] = el.value.trim();
  });
  const selModel = document.getElementById("sModel").value.trim();
  const payload = {
    output_dir: document.getElementById("sOut").value.trim(),
    gemini_model: selModel,
    gemini_fast_model: document.getElementById("sFastModel").value.trim(),
    gemini_thinking_level: document.getElementById("sThinkLvl").value,
    gemini_plan: selModel.startsWith("gemini-4") ? "paid" : "free",
    tesseract_cmd: document.getElementById("sTess").value.trim(),
    tool_shortcuts: hk
  };
  const k = document.getElementById("sKey").value.trim();
  const isEph = !!(document.getElementById("sKeyEphemeral") || {}).checked;
  if (k) {
    payload.gemini_api_key = k;
    payload.gemini_key_ephemeral = isEph;
    payload.auto_detect_tier = true;
    showToast("🔍 Đang tự động nhận diện gói API Key mới (Paid Billing / Free Tier)...");
  }
  try {
    const resp = await fetch("/api/settings", { method: "POST", headers: {"Content-Type":"application/json"}, body: JSON.stringify(payload) });
    const sd = await resp.json();
    await initStatusRefresh(); updateOcrBadge(); closeModal();
    if (sd.auto_tier_message) {
      showToast("🤖 " + sd.auto_tier_message);
    } else {
      showToast("✅ Đã lưu cấu hình AI (" + (sd.gemini_model || selModel) + ") & phím tắt!");
    }
  } catch (err) {
    showToast("❌ Lỗi lưu cấu hình: " + err.message);
  }
}

async function clearGeminiKeyNow() {
  try {
    await fetch("/api/settings", { method: "POST", headers: {"Content-Type":"application/json"}, body: JSON.stringify({ clear_gemini_key: true }) });
    await initStatusRefresh();
    updateOcrBadge();
    openSettingsModal();
    showToast("🗑️ Đã xóa sạch Gemini API Key khỏi phần mềm!");
  } catch (err) {
    showToast("❌ Lỗi xóa Key: " + err.message);
  }
}

function openAboutModal() {
  const dn = sysStatus.donate || { bank: "MB Bank (Ngân hàng TMCP Quân Đội)", bank_code: "MB", account_no: "6696669669", account_name: "Tiến Phạm", note: "Ung ho cafe RinPDF" };
  const logs = sysStatus.changelog || [];
  const qrUrl = `https://img.vietqr.io/image/${dn.bank_code}-${dn.account_no}-compact2.png?addInfo=${encodeURIComponent(dn.note)}&accountName=${encodeURIComponent(dn.account_name)}`;
  document.getElementById("modalTitle").innerHTML = `<span>📜</span><span>Thông tin Bản quyền, Nhật ký Cập nhật & Donate Cafe</span>`;
  document.getElementById("modalBody").innerHTML = `
    <div class="about-hero">
      <svg width="58" height="58" viewBox="0 0 64 64" fill="none" style="flex-shrink:0;">
        <rect x="3" y="3" width="58" height="58" rx="14" fill="#1E293B" stroke="#64748B" stroke-width="1.6"/>
        <rect x="5" y="5" width="54" height="54" rx="12" stroke="#3B82F6" stroke-opacity="0.7" stroke-width="1.1"/>
        <path d="M13 8.5H40.5L51 19V44H13V8.5Z" fill="#F8FAFC"/>
        <rect x="13" y="8.5" width="3" height="35.5" fill="#2563EB"/>
        <path d="M40.5 8.5L51 19H40.5V8.5Z" fill="#2563EB"/>
        <text x="18.2" y="33.5" font-family="Inter,Segoe UI,Arial,sans-serif" font-weight="900" font-size="20" fill="#0F172A">R</text>
        <rect x="36" y="22.5" width="8.5" height="2" rx="1" fill="#2563EB"/>
        <rect x="36" y="26.8" width="11.5" height="2" rx="1" fill="#64748B"/>
        <rect x="36" y="31.1" width="9.5" height="2" rx="1" fill="#94A3B8"/>
        <rect x="7.5" y="39" width="49" height="16.5" rx="5.2" fill="#DC2626" stroke="#F8FAFC" stroke-width="1.4"/>
        <text x="32" y="50.8" text-anchor="middle" font-family="Inter,Segoe UI,Arial,sans-serif" font-weight="800" font-size="10.2" fill="#FFFFFF">RinPDF</text>
      </svg>
      <div style="flex:1;line-height:1.5;">
        <div style="font-size:18px;font-weight:900;">RinPDF ${sysStatus.version || '5.1 Pro'}</div>
        <div style="font-size:13px;font-weight:700;color:#FDE68A;">Copyright © Tiến Phạm</div>
        <div style="font-size:12px;color:#E2E8F0;">Ban Quản lý dự án đầu tư xây dựng công trình Nông nghiệp TP. Đồng Nai</div>
        <div style="margin-top:6px;display:flex;gap:6px;flex-wrap:wrap;">
          <a href="${sysStatus.facebook || 'https://www.facebook.com/rinnpham.81/'}" target="_blank" style="display:inline-flex;align-items:center;gap:6px;background:#1877F2;color:#FFF;padding:4px 10px;border-radius:7px;font-size:12px;font-weight:700;text-decoration:none;">🌐 Facebook: Tiến Phạm</a>
          <a href="${sysStatus.github_url || 'https://github.com/RinPT95/RinReadPDF-Pro'}" target="_blank" style="display:inline-flex;align-items:center;gap:6px;background:#0F172A;color:#F8FAFC;border:1px solid #475569;padding:4px 10px;border-radius:7px;font-size:12px;font-weight:700;text-decoration:none;">🐙 GitHub: RinPT95</a>
        </div>
      </div>
    </div>
    <div class="donate-card">
      <div style="flex:1;">
        <div style="font-size:14px;font-weight:900;color:#92400E;margin-bottom:3px;">☕ Donate ủng hộ Cafe phát triển RinPDF</div>
        <div style="font-size:12.5px;color:#78350F;font-weight:600;">Ngân hàng: <b>${dn.bank}</b></div>
        <div class="donate-stk">${dn.account_no}</div>
        <div style="font-size:12px;color:#78350F;margin-bottom:8px;">Chủ TK: <b>${dn.account_name}</b> • Nội dung: <i>${dn.note}</i></div>
        <button class="btn btn-primary" style="padding:5px 11px;font-size:12px;" onclick="navigator.clipboard.writeText('${dn.account_no}'); showToast('📋 Đã sao chép STK ${dn.account_no} MB Bank!')">📋 Sao chép STK ${dn.account_no}</button>
      </div>
      <img class="donate-qr" src="${qrUrl}" alt="VietQR MB Bank" onerror="this.style.display='none'">
    </div>
    <div style="font-size:13.2px;font-weight:800;margin-bottom:8px;">🚀 Nhật ký cập nhật theo từng giai đoạn:</div>
    ${logs.map(l => `<div class="cl-entry"><div style="display:flex;justify-content:space-between;font-weight:800;font-size:13.5px;"><span>RinPDF ${l.version}</span><span style="font-size:11.5px;color:var(--text-muted);">📅 ${l.date}</span></div><ul class="cl-items">${(l.items||[]).map(i=>`<li>${i}</li>`).join("")}</ul></div>`).join("")}`;
  document.getElementById("modalFooter").innerHTML = `
    <button class="btn btn-success" style="margin-right:auto;" onclick="openUpdateModal(true)">🔄 Kiểm tra cập nhật phần mềm</button>
    <button class="btn btn-primary" onclick="closeModal()">Đóng</button>`;
  document.getElementById("appModal").classList.add("open");
}

// ==================== TỰ ĐỘNG KIỂM TRA & CẬP NHẬT PHẦN MỀM TỪ GITHUB (1-CLICK AUTO-UPDATE) ====================
let latestUpdateInfo = null;

function _escapeHtmlSafe(s) {
  return String(s || "").replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;").replace(/"/g, "&quot;");
}

function _applyHeaderUpdateBadge(info) {
  const btn = document.getElementById("btnHeaderUpdate");
  const txt = document.getElementById("btnHeaderUpdateTxt");
  if (!btn || !txt) return;
  if (info && info.success && info.has_update) {
    txt.textContent = "Cập nhật v" + info.latest_version;
    btn.classList.add("show");
  } else {
    btn.classList.remove("show");
  }
}

async function checkAppUpdateSilently() {
  try {
    const r = await fetch("/api/app/check_update");
    const d = await r.json();
    if (d && d.success) {
      latestUpdateInfo = d;
      _applyHeaderUpdateBadge(d);
      if (d.has_update) {
        showToast(`🚀 Đã có bản mới RinPDF Pro v${d.latest_version}! Bấm nút "Cập nhật" trên thanh tiêu đề để nâng cấp ngay.`);
      }
    }
  } catch (_) {}
}

async function openUpdateModal(forceCheck) {
  stopUpdateProgressPoll();
  const curV = (sysStatus.version || "5.2.0 Pro");
  const repoUrl = (sysStatus.github_url || "https://github.com/RinPT95/RinReadPDF-Pro");
  document.getElementById("modalTitle").innerHTML = `<span>🔄</span><span>Kiểm tra &amp; Cập nhật Phần mềm RinPDF Pro</span>`;
  document.getElementById("modalBody").innerHTML = `
    <div style="padding:26px 14px;text-align:center;color:var(--text-muted);">
      <div style="font-size:26px;margin-bottom:8px;">⏳</div>
      <div style="font-size:13.2px;font-weight:500;color:var(--text);">Đang kết nối GitHub (<code>RinPT95/RinReadPDF-Pro</code>) để kiểm tra phiên bản mới...</div>
      <div style="font-size:12px;margin-top:4px;">Phiên bản hiện tại: <b>RinPDF ${curV}</b></div>
    </div>`;
  document.getElementById("modalFooter").innerHTML = `<button class="btn btn-secondary" onclick="closeModal()">Đóng</button>`;
  document.getElementById("appModal").classList.add("open");

  try {
    let d = (!forceCheck && latestUpdateInfo && latestUpdateInfo.success) ? latestUpdateInfo : null;
    if (!d) {
      const r = await fetch("/api/app/check_update" + (forceCheck ? "?force=1" : ""));
      d = await r.json();
    }
    if (d && d.success) {
      latestUpdateInfo = d;
      _applyHeaderUpdateBadge(d);
    }
    renderUpdateModalContent(d, repoUrl);
  } catch (err) {
    renderUpdateModalContent({
      success: false,
      current_version: curV,
      repo_url: repoUrl,
      release_url: repoUrl + "/releases",
      error: "Không kiểm tra được bản cập nhật: " + err.message
    }, repoUrl);
  }
}

function renderUpdateModalContent(d, fallbackRepo) {
  const repoUrl = (d && d.repo_url) || fallbackRepo || "https://github.com/RinPT95/RinReadPDF-Pro";
  const relUrl = (d && d.release_url) || (repoUrl + "/releases");
  const curV = (d && d.current_version) || (sysStatus.version || "5.2.0");

  if (!d || !d.success) {
    document.getElementById("modalBody").innerHTML = `
      <div class="sub-card" style="border-color:#F59E0B;">
        <div class="sub-title" style="color:#D97706;">⚠️ Chưa thể kiểm tra bản cập nhật tự động</div>
        <div style="font-size:12.6px;line-height:1.6;color:var(--text-sub);margin-bottom:8px;">
          ${_escapeHtmlSafe((d && d.error) || "Vui lòng kiểm tra kết nối Internet hoặc kho GitHub Releases.")}
        </div>
        <div style="font-size:12px;color:var(--text-muted);">
          • Phiên bản hiện tại: <b>RinPDF Pro v${_escapeHtmlSafe(curV)}</b><br>
          • Kênh cập nhật GitHub: <a href="${relUrl}" target="_blank" style="color:var(--brand-blue);">${_escapeHtmlSafe(repoUrl)}</a>
        </div>
      </div>`;
    document.getElementById("modalFooter").innerHTML = `
      <a class="btn btn-secondary" href="${relUrl}" target="_blank">🌐 Mở GitHub Releases</a>
      <button class="btn btn-primary" onclick="openUpdateModal(true)">↻ Thử kiểm tra lại</button>
      <button class="btn btn-secondary" onclick="closeModal()">Đóng</button>`;
    return;
  }

  const notesHtml = d.release_notes
    ? `<div style="max-height:175px;overflow-y:auto;background:var(--bg-stage);border:1px solid var(--border);border-radius:8px;padding:10px 12px;font-size:12.2px;line-height:1.58;white-space:pre-wrap;color:var(--text-sub);user-select:text;">${_escapeHtmlSafe(d.release_notes)}</div>`
    : `<div style="font-size:12.2px;color:var(--text-muted);">Phiên bản phát hành chính thức từ GitHub Actions (RinPDF Pro).</div>`;

  if (d.has_update) {
    const hasUnsaved = Object.values(docs).some(docItem => hasAnyUnsavedEdits(docItem));
    document.getElementById("modalBody").innerHTML = `
      <div class="sub-card" style="border-color:#10B981;background:rgba(16,185,129,0.06);">
        <div style="display:flex;justify-content:space-between;align-items:center;gap:8px;flex-wrap:wrap;margin-bottom:6px;">
          <span style="font-size:14.2px;font-weight:700;color:#059669;">🚀 Đã có bản cập nhật mới: RinPDF Pro v${_escapeHtmlSafe(d.latest_version)}</span>
          <span style="font-size:11.5px;color:var(--text-muted);">📅 ${_escapeHtmlSafe(d.published_at || "Mới nhất")}</span>
        </div>
        <div style="font-size:12.4px;color:var(--text-sub);line-height:1.6;">
          • Phiên bản hiện tại trên máy: <b>v${_escapeHtmlSafe(curV)}</b> → Phiên bản mới: <b style="color:#059669;">v${_escapeHtmlSafe(d.latest_version)}</b><br>
          ${d.asset_name ? `• Bộ cài đặt chính thức: <code>${_escapeHtmlSafe(d.asset_name)}</code> (${d.asset_size_mb || "?"} MB)` : "• Mở trang GitHub Releases để tải bộ cài đặt mới nhất."}
        </div>
      </div>
      ${hasUnsaved ? `<div style="background:rgba(245,158,11,0.12);border:1px solid #F59E0B;color:#B45309;border-radius:9px;padding:8px 11px;font-size:12px;font-weight:500;margin-bottom:10px;">⚠️ Bạn đang có tài liệu PDF chưa lưu. Hãy lưu lại trước khi chạy cài đặt tự động (ứng dụng sẽ đóng để cập nhật và tự mở lại).</div>` : ""}
      <div class="sub-card" style="margin-bottom:10px;">
        <div class="sub-title">📋 Nội dung nâng cấp (${_escapeHtmlSafe(d.release_name || ("v" + d.latest_version))}):</div>
        ${notesHtml}
      </div>
      <div id="updDownloadArea" style="display:none;" class="sub-card">
        <div id="updStatusLine" style="font-size:12.4px;font-weight:600;color:var(--brand-blue);">⏳ Đang chuẩn bị tải bản cập nhật...</div>
        <div class="upd-progress-track"><div class="upd-progress-fill" id="updProgressFill"></div></div>
        <div id="updDetailLine" style="font-size:11.5px;color:var(--text-muted);">0%</div>
      </div>`;
    document.getElementById("modalFooter").innerHTML = `
      <a class="btn btn-secondary" style="margin-right:auto;" href="${relUrl}" target="_blank">🌐 Xem trên GitHub</a>
      <button class="btn btn-secondary" onclick="closeModal()">Để sau</button>
      ${d.can_auto_install
        ? `<button class="btn btn-success" id="btnStartAutoUpdate" onclick="startAutoDownloadAndInstallUpdate()">⬇️ Tải &amp; Cập nhật ngay</button>`
        : `<a class="btn btn-primary" href="${d.download_url || relUrl}" target="_blank">⬇️ Tải bản mới nhất</a>`}`;
  } else {
    document.getElementById("modalBody").innerHTML = `
      <div class="sub-card" style="border-color:#10B981;background:rgba(16,185,129,0.06);">
        <div style="font-size:14px;font-weight:700;color:#059669;margin-bottom:5px;">✅ Phần mềm đang ở phiên bản mới nhất!</div>
        <div style="font-size:12.6px;color:var(--text-sub);line-height:1.6;">
          • Phiên bản hiện tại: <b>RinPDF Pro v${_escapeHtmlSafe(curV)}</b><br>
          • Phiên bản mới nhất trên GitHub: <b>v${_escapeHtmlSafe(d.latest_version)}</b> ${d.published_at ? `(phát hành ${_escapeHtmlSafe(d.published_at)})` : ""}<br>
          • Kênh cập nhật tự động: <a href="${relUrl}" target="_blank" style="color:var(--brand-blue);">${_escapeHtmlSafe(repoUrl)}</a>
        </div>
      </div>
      <div class="sub-card" style="margin-bottom:0;">
        <div class="sub-title">📋 Ghi chú bản phát hành mới nhất trên GitHub:</div>
        ${notesHtml}
      </div>`;
    document.getElementById("modalFooter").innerHTML = `
      <a class="btn btn-secondary" style="margin-right:auto;" href="${relUrl}" target="_blank">🌐 Mở GitHub Releases</a>
      <button class="btn btn-secondary" onclick="openUpdateModal(true)">↻ Kiểm tra lại</button>
      <button class="btn btn-primary" onclick="closeModal()">Đóng</button>`;
  }
}

async function startAutoDownloadAndInstallUpdate() {
  const info = latestUpdateInfo;
  if (!info || !info.download_url) {
    showToast("⚠️ Không có đường dẫn tải bộ cài đặt tự động.");
    return;
  }
  const btn = document.getElementById("btnStartAutoUpdate");
  const area = document.getElementById("updDownloadArea");
  const stLine = document.getElementById("updStatusLine");
  const fill = document.getElementById("updProgressFill");
  const detLine = document.getElementById("updDetailLine");
  if (btn) { btn.disabled = true; btn.textContent = "⏳ Đang tải bản cập nhật..."; }
  if (area) area.style.display = "block";
  if (stLine) stLine.textContent = `⬇️ Đang tải ${info.asset_name || "bộ cài RinPDF Pro"} từ GitHub...`;
  if (fill) fill.style.width = "4%";

  try {
    const r = await fetch("/api/app/download_update", {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify({
        download_url: info.download_url,
        asset_name: info.asset_name,
        version: info.latest_version
      })
    });
    const d = await r.json();
    if (!d.success) {
      if (btn) { btn.disabled = false; btn.textContent = "⬇️ Thử tải lại"; }
      if (stLine) stLine.innerHTML = `<span style="color:#EF4444;">❌ ${_escapeHtmlSafe(d.error)}</span>`;
      return;
    }
    stopUpdateProgressPoll();
    updateProgressTimer = setInterval(async () => {
      try {
        const pr = await fetch("/api/app/update_progress");
        const pd = await pr.json();
        const pct = Math.max(0, Math.min(100, Number(pd.percent || 0)));
        if (fill) fill.style.width = pct + "%";
        if (detLine) {
          detLine.textContent = pd.total_mb > 0
            ? `${pct}% — Đã tải ${pd.downloaded_mb} / ${pd.total_mb} MB`
            : `${pct}% — Đã tải ${pd.downloaded_mb || 0} MB`;
        }
        if (pd.status === "ready") {
          stopUpdateProgressPoll();
          if (stLine) stLine.innerHTML = `<span style="color:#10B981;">✅ Đã tải hoàn tất ${info.asset_name}! Sẵn sàng cài đặt &amp; khởi động lại RinPDF Pro v${_escapeHtmlSafe(info.latest_version)}.</span>`;
          if (btn) {
            btn.disabled = false;
            btn.textContent = "🚀 Cài đặt & Khởi động lại ngay";
            btn.onclick = () => triggerInstallDownloadedUpdate();
          }
          const hasUnsaved = Object.values(docs).some(docItem => hasAnyUnsavedEdits(docItem));
          if (!hasUnsaved) {
            triggerInstallDownloadedUpdate();
          } else {
            showToast("✅ Đã tải xong bản cập nhật! Hãy lưu tài liệu rồi bấm 'Cài đặt & Khởi động lại ngay'.");
          }
        } else if (pd.status === "error") {
          stopUpdateProgressPoll();
          if (stLine) stLine.innerHTML = `<span style="color:#EF4444;">❌ ${_escapeHtmlSafe(pd.error || "Tải thất bại")}</span>`;
          if (btn) { btn.disabled = false; btn.textContent = "⬇️ Thử tải lại"; }
        }
      } catch (_) {}
    }, 350);
  } catch (err) {
    if (btn) { btn.disabled = false; btn.textContent = "⬇️ Thử tải lại"; }
    if (stLine) stLine.innerHTML = `<span style="color:#EF4444;">❌ Lỗi kết nối: ${_escapeHtmlSafe(err.message)}</span>`;
  }
}

async function triggerInstallDownloadedUpdate() {
  const hasUnsaved = Object.values(docs).some(docItem => hasAnyUnsavedEdits(docItem));
  if (hasUnsaved && !confirm("Bạn vẫn còn thay đổi PDF chưa lưu. Tiếp tục cài đặt bản cập nhật mới ngay bây giờ?")) {
    return;
  }
  const btn = document.getElementById("btnStartAutoUpdate");
  const stLine = document.getElementById("updStatusLine");
  if (btn) { btn.disabled = true; btn.textContent = "🚀 Đang khởi chạy bộ cài đặt..."; }
  if (stLine) stLine.innerHTML = `<span style="color:#2563EB;">⏳ Vui lòng bấm <b>Yes</b> trên hộp thoại quyền Windows (UAC) — RinPDF Pro sẽ tự động cập nhật và mở lại bản mới nhất!</span>`;
  try {
    allowForceWindowClose = true;
    const r = await fetch("/api/app/install_update", {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify({ silent: true })
    });
    const d = await r.json();
    if (!d.success) {
      allowForceWindowClose = false;
      if (btn) { btn.disabled = false; btn.textContent = "🚀 Cài đặt & Khởi động lại ngay"; }
      if (stLine) stLine.innerHTML = `<span style="color:#EF4444;">❌ ${_escapeHtmlSafe(d.error)}</span>`;
      return;
    }
    showToast("🚀 " + d.message);
  } catch (err) {
    allowForceWindowClose = false;
    if (btn) { btn.disabled = false; btn.textContent = "🚀 Cài đặt & Khởi động lại ngay"; }
    if (stLine) stLine.innerHTML = `<span style="color:#EF4444;">❌ ${_escapeHtmlSafe(err.message)}</span>`;
  }
}

function openShortcutsModal() {
  const hk = Object.assign({}, DEFAULT_TOOL_SHORTCUTS, sysStatus.tool_shortcuts || {});
  document.getElementById("modalTitle").innerHTML = `<span>⌨️</span><span>Phím tắt công cụ & điều hướng RinPDF Pro v5.2.0</span>`;
  document.getElementById("modalBody").innerHTML = `
    <div class="sub-card">
      <div class="sub-title">🛠️ Phím tắt nhanh các Công cụ Biên tập (tùy chỉnh được trong Ctrl+K)</div>
      <div style="display:grid;grid-template-columns:1fr 1fr;gap:7px;font-size:12.4px;">
        <div><b>${hk.eraser}</b>: 🧹 Cục tẩy đồng màu giấy</div><div><b>[ / ]</b>: Giảm / Tăng cỡ Cục tẩy</div>
        <div><b>${hk.text}</b>: ✏️ Thêm / Sửa chữ (Font, B/I/U)</div><div><b>${hk.draw}</b>: 🖊️ Bút vẽ & Hình học</div>
        <div><b>${hk.highlight}</b>: 🖍️ Tô sáng (Highlight)</div><div><b>${hk.underline}</b>: Gạch chân</div>
        <div><b>${hk.strike}</b>: Gạch ngang</div><div><b>${hk.note}</b>: 🗒️ Ghi chú (Sticky Note)</div>
        <div><b>${hk.straighten}</b>: 📐 Tự làm phẳng & nắn thẳng</div><div><b>${hk.strip_sig}</b>: 🔏 Chỉnh sửa / Xóa Chữ ký số</div>
        <div><b>${hk.redact}</b>: ⬛ Bôi đen bảo mật</div><div><b>${hk.crop}</b>: ✂️ Cắt lề trang</div>
        <div><b>V</b>: 🖱️ Con trỏ Chọn</div><div><b>H</b>: ✋ Bàn tay kéo cuộn</div>
      </div>
    </div>
    <div class="sub-card" style="margin-bottom:0;">
      <div class="sub-title">📂 Phím tắt Tài liệu & Hiển thị</div>
      <div style="display:grid;grid-template-columns:1fr 1fr;gap:7px;font-size:12.4px;">
        <div><b>Ctrl + O / N</b>: Mở / Tạo PDF trắng</div><div><b>Ctrl + S / Shift+Ctrl+S</b>: Lưu / Lưu thành</div>
        <div><b>Ctrl + C / X / V</b>: Sao chép / Cắt / Dán đối tượng</div><div><b>Ctrl + Z / Y</b>: Hoàn tác / Làm lại</div>
        <div><b>Ctrl + F / B</b>: Tìm kiếm / Thêm dấu trang</div><div><b>Ctrl + D / K</b>: Thuộc tính / Cài đặt phím tắt</div>
        <div><b>F5 / F6 / F7 / F11</b>: Bảng trái / Công cụ / Nhận xét / Full</div><div><b>Ctrl + 0 / 1 / 2</b>: Vừa trang / 100% / Vừa rộng</div>
      </div>
    </div>`;
  document.getElementById("modalFooter").innerHTML = `<button class="btn btn-secondary" onclick="closeModal(); openSettingsModal()">⚙️ Tùy chỉnh phím tắt</button><button class="btn btn-primary" onclick="closeModal()">Đóng</button>`;
  document.getElementById("appModal").classList.add("open");
}

// ==================== DRAG-DROP PDF & PHÍM TẮT ====================
const wDrop = document.getElementById("welcomeDropzone");
wDrop.addEventListener("dragover", e => { e.preventDefault(); wDrop.classList.add("dragover"); });
wDrop.addEventListener("dragleave", () => wDrop.classList.remove("dragover"));
wDrop.addEventListener("drop", e => { e.preventDefault(); wDrop.classList.remove("dragover"); handleOpenPdfFiles({ files: e.dataTransfer.files }); });

function matchShortcutEvent(e, comboStr) {
  if (!comboStr) return false;
  const parts = comboStr.toLowerCase().split("+").map(s => s.trim()).filter(Boolean);
  const needCtrl = parts.includes("ctrl");
  const needShift = parts.includes("shift");
  const needAlt = parts.includes("alt");
  const mainKey = parts.find(p => !["ctrl","shift","alt"].includes(p)) || "";
  return (!!e.ctrlKey === needCtrl) && (!!e.shiftKey === needShift) && (!!e.altKey === needAlt) && (e.key.toLowerCase() === mainKey);
}

function stepEraserSize(delta) {
  const sel = document.getElementById("propEraserSize");
  const ni = Math.max(0, Math.min(sel.options.length - 1, sel.selectedIndex + delta));
  sel.selectedIndex = ni;
  redrawOverlay();
  showToast("🧹 Cỡ cục tẩy: " + sel.options[ni].text);
}

window.addEventListener("keydown", e => {
  if (document.getElementById("cmdPaletteBackdrop")?.classList.contains("open")) { if (e.key === "Escape") closeCommandPalette(); return; }
  if (document.querySelector(".modal-backdrop.open")) {
    if (e.key === "Escape") { closeModal(); closeSigModal(); }
    return;
  }
  const tag = (e.target.tagName || "").toLowerCase();
  if (tag === "input" || tag === "textarea" || tag === "select") return;

  if (e.key === "Escape") {
    if (tokenSignDraft && tokenSignDraft.placing) cancelTokenSignPlacement(false);
    else if (activeTool === "dewarp_4pt") cancelDewarp4pt(false);
    else if (activeTool !== "select") setTool("select");
    return;
  }

  // Kiểm tra các phím tắt công cụ tùy chỉnh trước (mặc định: Ctrl+R cục tẩy, Ctrl+E chữ, Ctrl+G bút vẽ...)
  const hk = Object.assign({}, DEFAULT_TOOL_SHORTCUTS, sysStatus.tool_shortcuts || {});
  const toolBindings = [
    ["eraser", () => { setTool("eraser"); showToast("🧹 Đã bật Cục tẩy thông minh đồng màu giấy (Ctrl+R)"); }],
    ["text", () => { setTool("text"); showToast("✏️ Đã bật công cụ Thêm / Sửa chữ (Font, Cỡ, B/I/U)"); }],
    ["draw", () => { setTool("draw"); showToast("🖊️ Đã bật công cụ Bút vẽ"); }],
    ["highlight", () => setTool("highlight")],
    ["underline", () => setTool("underline")],
    ["strike", () => setTool("strike")],
    ["note", () => setTool("note")],
    ["link", () => setTool("link")],
    ["whiteout", () => setTool("whiteout")],
    ["crop", () => setTool("crop")],
    ["redact", () => setTool("redact")],
    ["straighten", () => openStraightenModal()],
    ["strip_sig", () => openStripSignatureModal()]
  ];
  for (const [keyName, fn] of toolBindings) {
    if (matchShortcutEvent(e, hk[keyName])) {
      e.preventDefault();
      fn();
      return;
    }
  }

  if (e.key === "F5") { e.preventDefault(); toggleNavDrawer(); }
  else if (e.key === "F6") { e.preventDefault(); togglePdfToolsBar(); }
  else if (e.key === "F7") { e.preventDefault(); toggleCommentsPanel(); }
  else if (e.key === "F11") { e.preventDefault(); toggleFullscreen(); }
  else if (e.altKey && e.shiftKey && ["1","2","3","4","5"].includes(e.key)) {
    e.preventDefault(); openNavTab(["pages","bookmarks","search","attachments","signatures"][parseInt(e.key) - 1]);
  } else if (!e.ctrlKey && !e.altKey) {
    if (e.key === "[" && activeTool === "eraser") { e.preventDefault(); stepEraserSize(-1); }
    else if (e.key === "]" && activeTool === "eraser") { e.preventDefault(); stepEraserSize(1); }
    else if (e.key.toLowerCase() === "v") { setTool("select"); }
    else if (e.key.toLowerCase() === "h") { setTool("pan"); }
    else if (e.key === "Delete" && selectedAnnIdx >= 0) { deleteSelectedAnn(); }
  } else if (e.ctrlKey) {
    const k = e.key.toLowerCase();
    if (k === "o") { e.preventDefault(); triggerOpenPdf(); }
    else if (k === "n") { e.preventDefault(); createNewBlankPdf(); }
    else if (k === "s" && e.shiftKey) { e.preventDefault(); saveCurrentPdf(true); }
    else if (k === "s") { e.preventDefault(); saveCurrentPdf(false); }
    else if (k === "p") { e.preventDefault(); printCurrentPdf(); }
    else if (k === "w") { e.preventDefault(); closeActiveTab(); }
    else if (k === "q") { e.preventDefault(); requestAppExit(); }
    else if (k === "f") { e.preventDefault(); focusSearchPane(); }
    else if (k === "b") { e.preventDefault(); promptAddBookmark(); }
    else if (k === "d") { e.preventDefault(); openDocPropertiesModal(); }
    else if (k === "k") { e.preventDefault(); openCommandPalette(); }
    else if (k === ",") { e.preventDefault(); openSettingsModal(); }
    else if (k === "c") { e.preventDefault(); copySelectedAnn(); }
    else if (k === "x") { e.preventDefault(); cutSelectedAnn(); }
    else if (k === "v") { e.preventDefault(); pasteAnn(); }
    else if (k === "z" && e.shiftKey) { e.preventDefault(); redoAnn(); }
    else if (k === "z") { e.preventDefault(); undoAnn(); }
    else if (k === "y") { e.preventDefault(); redoAnn(); }
    else if (k === "0") { e.preventDefault(); fitZoom("page"); }
    else if (k === "1") { e.preventDefault(); setZoomValue(1.0); }
    else if (k === "2") { e.preventDefault(); fitZoom("width"); }
    else if (k === "=" || k === "+") { e.preventDefault(); changeZoom(0.15); }
    else if (k === "-") { e.preventDefault(); changeZoom(-0.15); }
    else if (e.key === "Backspace") { e.preventDefault(); toggleDeleteCurrentPage(); }
  }
});

// ==================== TÍNH NĂNG GIAO DIỆN TỐI GIẢN v5.0 ====================
function showHomeScreen() {
  switchDocTab(null);
}

function onRibbonModeClick(subTab) {
  openSuiteTab(subTab);
  // Chỉ tự mở thanh chỉnh sửa PDF khi người dùng bấm tab "Chỉnh sửa" và đang mở tệp PDF!
  const bar = document.getElementById("pdfToolsBar");
  const btn = document.getElementById("btnTogglePdfTools");
  const chk = document.getElementById("chkToolsBar");
  if (bar && getDoc()) {
    const showEditBar = (subTab === "edit");
    bar.classList.toggle("hidden", !showEditBar);
    if (btn) btn.classList.toggle("toggle-on", showEditBar);
    if (chk) { chk.classList.toggle("on", showEditBar); chk.textContent = showEditBar ? "✓" : ""; }
  }
}

function openCommentToolQuick() {
  if (!getDoc()) { showToast("Hãy mở tệp PDF để thêm bình luận & ghi chú."); triggerOpenPdf(); return; }
  setTool("note");
  const p = document.getElementById("commentsPanel");
  if (p && !p.classList.contains("open")) toggleCommentsPanel();
}

function toggleMoreSidebarTools() {
  const box = document.getElementById("suiteMoreExtra");
  const btn = document.getElementById("btnToggleMoreTools");
  if (!box || !btn) return;
  const open = (box.style.display === "none" || !box.style.display);
  box.style.display = open ? "flex" : "none";
  btn.textContent = open ? "Thu gọn" : "Xem thêm";
}

// --- Công cụ đã ghim (lưu cục bộ bền vững) ---
const ALL_PINNABLE_TOOLS = [
  { id: "export", label: "Xuất một PDF (Word / Excel / PPT)", sub: "Chuyển đổi đa định dạng & AI", run: () => openSuiteTab("convert") },
  { id: "edit", label: "Chỉnh sửa một PDF", sub: "Thêm chữ, cục tẩy, ảnh, vẽ hình", run: () => onRibbonModeClick("edit") },
  { id: "organize", label: "Sắp xếp trang", sub: "Lưới trang, xoay, xóa, trích xuất", run: () => openOrganizeGrid() },
  { id: "ocr", label: "Quét & OCR", sub: "Tạo lớp chữ ẩn Searchable PDF", run: () => openOcrModal("page") },
  { id: "vgca", label: "Ký số USB Token / VGCA", sub: "Dùng chứng chỉ số PKCS#7", run: () => openVgcaTokenModal() },
  { id: "sign", label: "Điền & Ký tay", sub: "Chữ ký vẽ tay, con dấu PNG", run: () => openSignatureModal() },
  { id: "compress", label: "Nén một PDF", sub: "Giảm dung lượng tệp PDF", run: () => openCompressModal() },
  { id: "combine", label: "Kết hợp tệp", sub: "Gộp nhiều PDF & Ảnh thành 1", run: () => openCombineFilesModal() },
  { id: "create", label: "Tạo một PDF", sub: "Từ Word, Excel, PPT, Ảnh, HTML", run: () => openConvertToPdfModal() },
  { id: "straighten", label: "Tự làm phẳng trang scan", sub: "Kéo phẳng 4 góc, khử bóng", run: () => openStraightenModal() },
  { id: "autoorient", label: "Tự xoay thẳng trang", sub: "Tự nhận diện hướng chữ", run: () => autoOrientPages("all") },
  { id: "protect", label: "Bảo vệ một PDF", sub: "Đặt mật khẩu mã hóa AES-256", run: () => openProtectModal() },
  { id: "unlock", label: "Mở khóa mật khẩu PDF", sub: "Gỡ mật khẩu bảo vệ tệp", run: () => openUnlockPdfModal() },
  { id: "redact", label: "Xóa nội dung nhạy cảm", sub: "Bôi đen bảo mật vĩnh viễn", run: () => setTool("redact") },
  { id: "strip_sig", label: "Xóa / Gỡ khóa chữ ký số", sub: "Giữ nguyên 100% nội dung gốc", run: () => openStripSignatureModal() },
  { id: "stamp", label: "Thêm một con dấu", sub: "Đóng dấu hành chính / Logo", run: () => openStampModal() },
  { id: "print", label: "In tài liệu PDF", sub: "Xem trước, 2 mặt, nhiều trang/tờ", run: () => printCurrentPdf() },
  { id: "settings", label: "Cài đặt & Gemini API Key", sub: "Nhập / Xóa API Key & Model AI", run: () => openSettingsModal() }
];

function getPinnedToolIds() {
  try {
    const raw = localStorage.getItem("rinpdf_pinned_tools_v5");
    const arr = raw ? JSON.parse(raw) : [];
    return Array.isArray(arr) ? arr : [];
  } catch (e) { return []; }
}

function savePinnedToolIds(arr) {
  try { localStorage.setItem("rinpdf_pinned_tools_v5", JSON.stringify(arr)); } catch (e) {}
  renderPinnedTools();
}

function renderPinnedTools() {
  const box = document.getElementById("pinnedToolsArea");
  if (!box) return;
  const ids = getPinnedToolIds();
  const items = ids.map(id => ALL_PINNABLE_TOOLS.find(t => t.id === id)).filter(Boolean);
  if (!items.length) {
    box.innerHTML = `<div class="home-empty-hint">Ghim các công cụ yêu thích của bạn vào đây để truy cập nhanh.</div>`;
    return;
  }
  box.innerHTML = `<div class="pinned-grid">` + items.map(t => `
    <button class="pinned-chip" onclick="runPinnableToolById('${t.id}')">
      <span>${t.label}</span>
    </button>`).join("") + `</div>`;
}

function runPinnableToolById(id) {
  const t = ALL_PINNABLE_TOOLS.find(x => x.id === id);
  if (t && t.run) t.run();
}

function openPinToolsModal() {
  const cur = new Set(getPinnedToolIds());
  document.getElementById("modalTitle").innerHTML = `<span>Ghim công cụ yêu thích ra Trang chủ</span>`;
  document.getElementById("modalBody").innerHTML = `
    <div style="font-size:12.6px;color:var(--text-muted);margin-bottom:10px;">Chọn những công cụ bạn hay dùng nhất để ghim lên mục <b>Công cụ đã ghim</b>:</div>
    <div style="display:grid;grid-template-columns:1fr 1fr;gap:7px;">` +
    ALL_PINNABLE_TOOLS.map(t => `
      <label style="display:flex;align-items:center;gap:8px;padding:8px 10px;border:1px solid var(--border);border-radius:8px;cursor:pointer;font-size:12.6px;">
        <input type="checkbox" class="pin-tool-chk" value="${t.id}" ${cur.has(t.id) ? 'checked' : ''}>
        <span>${t.label}</span>
      </label>`).join("") + `</div>`;
  document.getElementById("modalFooter").innerHTML = `
    <button class="btn btn-secondary" onclick="closeModal()">Hủy</button>
    <button class="btn btn-primary" onclick="savePinnedToolsFromModal()">Lưu danh sách ghim</button>`;
  document.getElementById("appModal").classList.add("open");
}

function savePinnedToolsFromModal() {
  const chks = Array.from(document.querySelectorAll(".pin-tool-chk:checked")).map(el => el.value);
  savePinnedToolIds(chks);
  closeModal();
  showToast("✅ Đã cập nhật " + chks.length + " công cụ đã ghim!");
}

// --- Command Palette (Ctrl+K) ---
let cmdFilteredItems = [];
let cmdSelectedIdx = 0;

function openCommandPalette() {
  const bd = document.getElementById("cmdPaletteBackdrop");
  const inp = document.getElementById("cmdPaletteInput");
  if (!bd || !inp) return;
  inp.value = "";
  cmdSelectedIdx = 0;
  bd.classList.add("open");
  renderCommandPaletteList();
  setTimeout(() => inp.focus(), 30);
}

function closeCommandPalette() {
  const bd = document.getElementById("cmdPaletteBackdrop");
  if (bd) bd.classList.remove("open");
}

function renderCommandPaletteList() {
  const q = ((document.getElementById("cmdPaletteInput") || {}).value || "").trim().toLowerCase();
  const extraCmds = [
    { id: "open", label: "Mở tệp PDF từ máy tính", sub: "Ctrl+O", run: () => triggerOpenPdf() },
    { id: "new", label: "Tạo tệp PDF trắng mới", sub: "Ctrl+N", run: () => createNewBlankPdf() },
    { id: "save", label: "Lưu tài liệu PDF hiện tại", sub: "Ctrl+S", run: () => saveCurrentPdf(false) },
    { id: "theme", label: "Chuyển giao diện Sáng / Tối", sub: "Light / Dark Mode", run: () => toggleTheme() },
    { id: "update", label: "Kiểm tra & Cập nhật phần mềm mới nhất", sub: "GitHub Auto-Update (RinPT95)", run: () => openUpdateModal(true) },
    { id: "win_def", label: "Đặt làm trình đọc PDF mặc định Windows", sub: "Windows Default Apps", run: () => openWindowsDefaultAppModal() },
    { id: "about", label: "Thông tin bản quyền & Nhật ký cập nhật", sub: "RinPDF Pro v5.2.0", run: () => openAboutModal() }
  ];
  const all = extraCmds.concat(ALL_PINNABLE_TOOLS);
  cmdFilteredItems = q ? all.filter(it => (it.label + " " + it.sub).toLowerCase().includes(q)) : all;
  if (cmdSelectedIdx >= cmdFilteredItems.length) cmdSelectedIdx = 0;
  const listEl = document.getElementById("cmdPaletteList");
  if (!listEl) return;
  if (!cmdFilteredItems.length) {
    listEl.innerHTML = `<div style="padding:14px;text-align:center;color:var(--text-muted);font-size:12.5px;">Không tìm thấy công cụ khớp từ khóa "${q}".</div>`;
    return;
  }
  listEl.innerHTML = cmdFilteredItems.slice(0, 14).map((it, idx) => `
    <button class="cmd-item ${idx === cmdSelectedIdx ? 'selected' : ''}" onclick="executeCommandPaletteItem(${idx})">
      <span>${it.label}</span>
      <span class="cmd-item-sub">${it.sub}</span>
    </button>`).join("");
}

function onCommandPaletteKey(e) {
  if (e.key === "Escape") { e.preventDefault(); closeCommandPalette(); return; }
  if (e.key === "ArrowDown") { e.preventDefault(); cmdSelectedIdx = Math.min(cmdFilteredItems.length - 1, cmdSelectedIdx + 1); renderCommandPaletteList(); return; }
  if (e.key === "ArrowUp") { e.preventDefault(); cmdSelectedIdx = Math.max(0, cmdSelectedIdx - 1); renderCommandPaletteList(); return; }
  if (e.key === "Enter" && cmdFilteredItems[cmdSelectedIdx]) { e.preventDefault(); executeCommandPaletteItem(cmdSelectedIdx); }
}

function executeCommandPaletteItem(idx) {
  const it = cmdFilteredItems[idx];
  closeCommandPalette();
  if (it && it.run) it.run();
}

renderPinnedTools();

initApp();
</script>
</body>
</html>
"""


# ==============================================================================
# KHỞI CHẠY SERVER HTTP REALTIME & CỬA SỔ DESKTOP ĐỘC LẬP (KHÔNG HIỆN EDGE!)
# ==============================================================================
def find_free_port(start_port: int = 5181) -> int:
    for port in range(start_port, start_port + 50):
        with socket.socket(socket.AF_INET, socket.SOCK_STREAM) as s:
            try:
                s.bind(("127.0.0.1", port))
                return port
            except OSError:
                continue
    return 5181


def _ensure_runtime_ico_path() -> Optional[str]:
    """Tìm hoặc tự động tạo biểu tượng rinpdf_logo.ico để gắn lên Thanh tiêu đề & Taskbar Windows."""
    candidates: List[Path] = []
    if getattr(sys, "frozen", False):
        candidates.append(Path(sys.executable).resolve().parent / "rinpdf_logo.ico")
        meipass = getattr(sys, "_MEIPASS", None)
        if meipass:
            candidates.append(Path(meipass) / "rinpdf_logo.ico")
    else:
        candidates.append(Path(__file__).resolve().parent / "rinpdf_logo.ico")
    cached_ico = TEMP_WORK_DIR / "rinpdf_logo.ico"
    candidates.append(cached_ico)

    for p in candidates:
        if p.exists() and p.stat().st_size > 500:
            return str(p)
    try:
        if generate_app_icon(str(cached_ico)) and cached_ico.exists():
            return str(cached_ico)
    except Exception:
        pass
    return None


def _win_set_process_app_id() -> None:
    """Khai báo AppUserModelID riêng cho tiến trình RinPDF để Windows 11 không gộp biểu tượng vào Python hay Edge."""
    if platform.system() != "Windows":
        return
    try:
        from ctypes import wintypes
        shell32 = ctypes.WinDLL("shell32")
        shell32.SetCurrentProcessExplicitAppUserModelID.argtypes = [wintypes.LPCWSTR]
        shell32.SetCurrentProcessExplicitAppUserModelID.restype = ctypes.c_long
        shell32.SetCurrentProcessExplicitAppUserModelID("TienPham.RinPDF.Pro")
    except Exception:
        pass


def _win_get_hwnd_pid_and_exe(hwnd: int) -> Tuple[int, str]:
    """Lấy chính xác PID và tên tệp .exe (chữ thường) của 1 cửa sổ Windows (chuẩn 64-bit argtypes/restype, 0 tiến trình con)."""
    if platform.system() != "Windows" or not hwnd:
        return 0, ""
    try:
        from ctypes import wintypes
        user32 = ctypes.WinDLL("user32")
        kernel32 = ctypes.WinDLL("kernel32")
        user32.GetWindowThreadProcessId.argtypes = [wintypes.HWND, ctypes.POINTER(wintypes.DWORD)]
        user32.GetWindowThreadProcessId.restype = wintypes.DWORD
        pid = wintypes.DWORD(0)
        user32.GetWindowThreadProcessId(wintypes.HWND(hwnd), ctypes.byref(pid))
        pid_i = int(pid.value)
        if pid_i <= 0:
            return 0, ""
        kernel32.OpenProcess.argtypes = [wintypes.DWORD, wintypes.BOOL, wintypes.DWORD]
        kernel32.OpenProcess.restype = wintypes.HANDLE
        kernel32.QueryFullProcessImageNameW.argtypes = [wintypes.HANDLE, wintypes.DWORD, wintypes.LPWSTR, ctypes.POINTER(wintypes.DWORD)]
        kernel32.QueryFullProcessImageNameW.restype = wintypes.BOOL
        kernel32.CloseHandle.argtypes = [wintypes.HANDLE]
        kernel32.CloseHandle.restype = wintypes.BOOL

        h_proc = kernel32.OpenProcess(0x1000, False, pid_i)  # PROCESS_QUERY_LIMITED_INFORMATION
        if not h_proc:
            return pid_i, ""
        try:
            sz = wintypes.DWORD(520)
            buf = ctypes.create_unicode_buffer(520)
            if kernel32.QueryFullProcessImageNameW(h_proc, 0, buf, ctypes.byref(sz)):
                return pid_i, os.path.basename(buf.value).lower()
        finally:
            kernel32.CloseHandle(h_proc)
        return pid_i, ""
    except Exception:
        return 0, ""


def _win_is_top_level_app_window(hwnd: int) -> bool:
    """Chỉ nhận cửa sổ chính cấp cao nhất hiện trên Taskbar (GW_OWNER == 0, đang hiển thị, không phải WS_EX_TOOLWINDOW)."""
    if platform.system() != "Windows" or not hwnd:
        return False
    try:
        from ctypes import wintypes
        user32 = ctypes.WinDLL("user32")
        user32.IsWindowVisible.argtypes = [wintypes.HWND]
        user32.IsWindowVisible.restype = wintypes.BOOL
        user32.GetWindow.argtypes = [wintypes.HWND, wintypes.UINT]
        user32.GetWindow.restype = wintypes.HWND
        user32.GetWindowLongW.argtypes = [wintypes.HWND, ctypes.c_int]
        user32.GetWindowLongW.restype = ctypes.c_long

        h = wintypes.HWND(hwnd)
        if not user32.IsWindowVisible(h):
            return False
        if user32.GetWindow(h, 4):  # GW_OWNER = 4
            return False
        ex_style = user32.GetWindowLongW(h, -20)  # GWL_EXSTYLE
        if ex_style & 0x00000080:  # WS_EX_TOOLWINDOW
            return False
        return True
    except Exception:
        return False


def _win_load_cached_icons(ico_path: str) -> Tuple[Any, Any]:
    """Tải và lưu đệm GDI HICON (48px & 16px) đúng 1 lần duy nhất -> chống rò rỉ tài nguyên GDI trên Windows."""
    if ico_path in _CACHED_WIN_ICONS:
        return _CACHED_WIN_ICONS[ico_path]
    from ctypes import wintypes
    user32 = ctypes.WinDLL("user32")
    user32.LoadImageW.argtypes = [wintypes.HINSTANCE, wintypes.LPCWSTR, wintypes.UINT, ctypes.c_int, ctypes.c_int, wintypes.UINT]
    user32.LoadImageW.restype = wintypes.HANDLE
    h_big = user32.LoadImageW(None, ico_path, 1, 48, 48, 0x0010)
    h_small = user32.LoadImageW(None, ico_path, 1, 16, 16, 0x0010)
    _CACHED_WIN_ICONS[ico_path] = (h_big, h_small)
    if h_big:
        _WIN_ICON_HANDLES.append(h_big)
    if h_small:
        _WIN_ICON_HANDLES.append(h_small)
    return h_big, h_small


def _win_brand_hwnd_as_rinpdf(hwnd: int, ico_path: Optional[str], allowed_pid: Optional[int] = None) -> bool:
    """Gắn trực tiếp định danh Win32 CHỈ cho đúng cửa sổ của tiến trình RinPDF (chuẩn 64-bit, COM an toàn, khóa cứng theo PID & tên .exe)."""
    if platform.system() != "Windows" or not hwnd:
        return False
    ok_any = False
    try:
        from ctypes import wintypes

        # Hàng rào an toàn tuyệt đối: không bao giờ sửa icon/AppID của tiến trình ứng dụng khác!
        win_pid, win_exe = _win_get_hwnd_pid_and_exe(hwnd)
        if win_pid <= 0:
            return False
        if allowed_pid is not None and win_pid != int(allowed_pid):
            return False
        if not _win_is_top_level_app_window(hwnd):
            return False
        if win_exe and win_exe not in ("rinpdf.exe", "python.exe", "pythonw.exe", "msedge.exe", "chrome.exe"):
            return False

        # 1. Đặt AppUserModelID & Relaunch Properties qua IPropertyStore (chỉ CoUninitialize nếu CoInitialize thành công!)
        class _WIN_GUID(ctypes.Structure):
            _fields_ = [
                ("Data1", ctypes.c_uint32),
                ("Data2", ctypes.c_uint16),
                ("Data3", ctypes.c_uint16),
                ("Data4", ctypes.c_ubyte * 8),
            ]

        class _WIN_PROPERTYKEY(ctypes.Structure):
            _fields_ = [("fmtid", _WIN_GUID), ("pid", ctypes.c_uint32)]

        class _WIN_PROPVARIANT(ctypes.Structure):
            _fields_ = [
                ("vt", ctypes.c_uint16),
                ("wReserved1", ctypes.c_uint16),
                ("wReserved2", ctypes.c_uint16),
                ("wReserved3", ctypes.c_uint16),
                ("pwszVal", ctypes.c_wchar_p),
                ("pad", ctypes.c_uint64),
            ]

        ole32 = ctypes.WinDLL("ole32")
        shell32 = ctypes.WinDLL("shell32")
        ole32.CoInitialize.argtypes = [ctypes.c_void_p]
        ole32.CoInitialize.restype = ctypes.c_long
        ole32.CoUninitialize.argtypes = []
        ole32.CoUninitialize.restype = None

        hr_co = ole32.CoInitialize(None)
        did_co_init = hr_co in (0, 1)  # Chỉ giải phóng khi S_OK (0) hoặc S_FALSE (1); KHÔNG giải phóng nếu RPC_E_CHANGED_MODE!
        try:
            iid_ps = _WIN_GUID(0x886D8EEB, 0x8CF2, 0x4446, (ctypes.c_ubyte * 8)(0x8D, 0x02, 0xCD, 0xBA, 0x1D, 0xBD, 0xCF, 0x99))
            fmt_aum = _WIN_GUID(0x9F4C2855, 0x9F79, 0x4B39, (ctypes.c_ubyte * 8)(0xA8, 0xD0, 0xE1, 0xD4, 0x2D, 0xE1, 0xD5, 0xF3))

            shell32.SHGetPropertyStoreForWindow.argtypes = [wintypes.HWND, ctypes.POINTER(_WIN_GUID), ctypes.POINTER(ctypes.c_void_p)]
            shell32.SHGetPropertyStoreForWindow.restype = ctypes.c_long

            pps = ctypes.c_void_p(0)
            hr = shell32.SHGetPropertyStoreForWindow(wintypes.HWND(hwnd), ctypes.byref(iid_ps), ctypes.byref(pps))
            if hr == 0 and pps.value:
                try:
                    vtbl = ctypes.cast(pps.value, ctypes.POINTER(ctypes.POINTER(ctypes.c_void_p))).contents
                    fn_release = ctypes.WINFUNCTYPE(ctypes.c_uint32, ctypes.c_void_p)(vtbl[2])
                    fn_set_val = ctypes.WINFUNCTYPE(ctypes.c_long, ctypes.c_void_p, ctypes.POINTER(_WIN_PROPERTYKEY), ctypes.POINTER(_WIN_PROPVARIANT))(vtbl[6])
                    fn_commit = ctypes.WINFUNCTYPE(ctypes.c_long, ctypes.c_void_p)(vtbl[7])

                    def _set_str_prop(pid_num: int, val_str: str):
                        if not val_str:
                            return
                        pk = _WIN_PROPERTYKEY(fmt_aum, pid_num)
                        pv = _WIN_PROPVARIANT(31, 0, 0, 0, val_str, 0)  # VT_LPWSTR = 31
                        fn_set_val(pps.value, ctypes.byref(pk), ctypes.byref(pv))

                    relaunch_cmd = f'"{Path(sys.executable).resolve()}"' if getattr(sys, "frozen", False) else f'"{Path(sys.executable).resolve()}" "{Path(__file__).resolve()}"'
                    relaunch_ico = f"{Path(sys.executable).resolve()},0" if getattr(sys, "frozen", False) else (f"{ico_path},0" if ico_path else "")

                    _set_str_prop(5, "TienPham.RinPDF.Pro")  # PKEY_AppUserModel_ID
                    _set_str_prop(4, "RinPDF Pro")            # PKEY_AppUserModel_RelaunchDisplayNameResource
                    _set_str_prop(2, relaunch_cmd)                # PKEY_AppUserModel_RelaunchCommand
                    if relaunch_ico:
                        _set_str_prop(3, relaunch_ico)            # PKEY_AppUserModel_RelaunchIconResource
                    fn_commit(pps.value)
                    ok_any = True
                finally:
                    try:
                        fn_release(pps.value)
                    except Exception:
                        pass
        finally:
            if did_co_init:
                ole32.CoUninitialize()

        # 2. Thay Icon cửa sổ & Icon Taskbar bằng rinpdf_logo.ico (dùng cache tránh leak GDI handle)
        user32 = ctypes.WinDLL("user32")
        if ico_path and os.path.exists(ico_path):
            user32.SendMessageW.argtypes = [wintypes.HWND, wintypes.UINT, wintypes.WPARAM, wintypes.LPARAM]
            user32.SendMessageW.restype = ctypes.c_ssize_t
            h_big, h_small = _win_load_cached_icons(ico_path)
            if h_big:
                user32.SendMessageW(wintypes.HWND(hwnd), 0x0080, 1, h_big)    # WM_SETICON, ICON_BIG
                ok_any = True
            if h_small:
                user32.SendMessageW(wintypes.HWND(hwnd), 0x0080, 0, h_small)  # WM_SETICON, ICON_SMALL
                user32.SendMessageW(wintypes.HWND(hwnd), 0x0080, 2, h_small)  # WM_SETICON, ICON_SMALL2

        # 3. Áp dụng thanh tiêu đề tối Windows 10/11 (khớp giao diện Dark Mode)
        try:
            dwmapi = ctypes.WinDLL("dwmapi")
            dwmapi.DwmSetWindowAttribute.argtypes = [wintypes.HWND, wintypes.DWORD, ctypes.c_void_p, wintypes.DWORD]
            dwmapi.DwmSetWindowAttribute.restype = ctypes.c_long
            val = ctypes.c_int(1 if CONFIG.get("theme", "light") == "dark" else 0)
            dwmapi.DwmSetWindowAttribute(wintypes.HWND(hwnd), 20, ctypes.byref(val), ctypes.sizeof(val))
        except Exception:
            pass
    except Exception:
        pass
    return ok_any


def _find_rinpdf_hwnds(target_pid: Optional[int] = None, strict_pid_only: bool = True) -> List[int]:
    """Tìm CHÍNH XÁC cửa sổ chính của riêng ứng dụng RinPDF (chuẩn 64-bit ctypes, khóa cứng PID, không đụng ứng dụng khác)."""
    if platform.system() != "Windows":
        return []
    found: List[int] = []
    try:
        from ctypes import wintypes
        user32 = ctypes.WinDLL("user32")
        WNDENUMPROC = ctypes.WINFUNCTYPE(wintypes.BOOL, wintypes.HWND, wintypes.LPARAM)
        user32.EnumWindows.argtypes = [WNDENUMPROC, wintypes.LPARAM]
        user32.EnumWindows.restype = wintypes.BOOL
        user32.GetWindowThreadProcessId.argtypes = [wintypes.HWND, ctypes.POINTER(wintypes.DWORD)]
        user32.GetWindowThreadProcessId.restype = wintypes.DWORD
        user32.GetWindowTextLengthW.argtypes = [wintypes.HWND]
        user32.GetWindowTextLengthW.restype = ctypes.c_int
        user32.GetWindowTextW.argtypes = [wintypes.HWND, wintypes.LPWSTR, ctypes.c_int]
        user32.GetWindowTextW.restype = ctypes.c_int

        def _cb(hwnd, _lparam):
            h_int = int(hwnd or 0)
            if not _win_is_top_level_app_window(h_int):
                return True
            pid = wintypes.DWORD(0)
            user32.GetWindowThreadProcessId(hwnd, ctypes.byref(pid))
            win_pid = int(pid.value)

            if target_pid is not None and int(target_pid) > 0:
                if win_pid == int(target_pid):
                    if user32.GetWindowTextLengthW(hwnd) > 0:
                        found.append(h_int)
                if strict_pid_only:
                    return True

            if not strict_pid_only:
                length = user32.GetWindowTextLengthW(hwnd)
                if length > 0:
                    buf = ctypes.create_unicode_buffer(length + 1)
                    user32.GetWindowTextW(hwnd, buf, length + 1)
                    title = buf.value or ""
                    low_t = title.lower()
                    if title.startswith(("RinPDF Pro", "RinPDF 5.", "RinPDF ")) and ("microsoft" not in low_t) and ("google chrome" not in low_t) and (" - edge" not in low_t) and (" - chrome" not in low_t):
                        _, exe_name = _win_get_hwnd_pid_and_exe(h_int)
                        if exe_name in ("rinpdf.exe", "python.exe", "pythonw.exe", "msedge.exe", "chrome.exe"):
                            found.append(h_int)
            return True

        user32.EnumWindows(WNDENUMPROC(_cb), 0)
    except Exception:
        pass
    return list(dict.fromkeys(found))


def _watch_and_brand_window(ico_path: Optional[str], target_pid: int, strict_pid_only: bool = True) -> None:
    """Theo dõi DUY NHẤT cửa sổ thuộc tiến trình target_pid để gắn Logo & Dark Titlebar."""
    if platform.system() != "Windows" or not target_pid:
        return
    branded_hwnds = set()
    for delay in (0.35, 0.65, 1.0, 1.5, 2.2):
        time.sleep(delay)
        hwnds = _find_rinpdf_hwnds(target_pid=target_pid, strict_pid_only=strict_pid_only)
        for h in hwnds:
            _win_brand_hwnd_as_rinpdf(h, ico_path, allowed_pid=(target_pid if strict_pid_only else None))
            branded_hwnds.add(h)
        if len(branded_hwnds) > 0 and delay >= 1.5:
            break


def open_desktop_window(url: str) -> None:
    """Mở cửa sổ ứng dụng dự phòng (khi chưa cài pywebview) với hồ sơ cô lập hoàn toàn & chỉ gắn Logo cho đúng cửa sổ --app của RinPDF."""
    ico_path = _ensure_runtime_ico_path()
    if platform.system() == "Windows":
        app_profile_dir = TEMP_WORK_DIR / "RinPDF_AppProfile"
        app_profile_dir.mkdir(parents=True, exist_ok=True)
        for exe in (
            r"C:\Program Files (x86)\Microsoft\Edge\Application\msedge.exe",
            r"C:\Program Files\Microsoft\Edge\Application\msedge.exe",
            r"C:\Program Files\Google\Chrome\Application\chrome.exe",
            r"C:\Program Files (x86)\Google\Chrome\Application\chrome.exe",
        ):
            if os.path.exists(exe):
                try:
                    proc = subprocess.Popen([
                        exe,
                        f"--app={url}",
                        f"--user-data-dir={str(app_profile_dir)}",
                        "--window-size=1440,890",
                        "--no-first-run",
                        "--no-default-browser-check",
                        "--disable-features=msEdgeSidebarV2",
                    ])
                    threading.Thread(target=_watch_and_brand_window, args=(ico_path, proc.pid, False), daemon=True).start()
                    return
                except Exception:
                    pass
    webbrowser.open(url)


def _bring_rinpdf_window_to_front(target_pid: Optional[int] = None) -> bool:
    """Tìm đúng cửa sổ RinPDF đang mở (theo PID đã lưu) và đưa nổi lên trên cùng (chuẩn 64-bit ctypes)."""
    if platform.system() != "Windows":
        return False
    try:
        from ctypes import wintypes
        hwnds = _find_rinpdf_hwnds(target_pid=target_pid, strict_pid_only=bool(target_pid))
        if not hwnds:
            hwnds = _find_rinpdf_hwnds(target_pid=None, strict_pid_only=False)
        if hwnds:
            user32 = ctypes.WinDLL("user32")
            user32.IsIconic.argtypes = [wintypes.HWND]
            user32.IsIconic.restype = wintypes.BOOL
            user32.ShowWindow.argtypes = [wintypes.HWND, ctypes.c_int]
            user32.ShowWindow.restype = wintypes.BOOL
            user32.SetForegroundWindow.argtypes = [wintypes.HWND]
            user32.SetForegroundWindow.restype = wintypes.BOOL

            hwnd = wintypes.HWND(hwnds[0])
            if user32.IsIconic(hwnd):
                user32.ShowWindow(hwnd, 9)  # SW_RESTORE
            user32.SetForegroundWindow(hwnd)
            return True
    except Exception:
        pass
    return False


def _wait_server_ready(port: int, timeout_sec: float = 12.0) -> bool:
    deadline = time.time() + timeout_sec
    while time.time() < deadline:
        try:
            with socket.create_connection(("127.0.0.1", port), timeout=0.2):
                return True
        except OSError:
            time.sleep(0.08)
    return False


def _is_pid_running(pid: int) -> bool:
    if pid <= 0:
        return False
    if platform.system() == "Windows":
        try:
            from ctypes import wintypes
            kernel32 = ctypes.WinDLL("kernel32")
            kernel32.OpenProcess.argtypes = [wintypes.DWORD, wintypes.BOOL, wintypes.DWORD]
            kernel32.OpenProcess.restype = wintypes.HANDLE
            kernel32.GetExitCodeProcess.argtypes = [wintypes.HANDLE, ctypes.POINTER(wintypes.DWORD)]
            kernel32.GetExitCodeProcess.restype = wintypes.BOOL
            kernel32.CloseHandle.argtypes = [wintypes.HANDLE]
            kernel32.CloseHandle.restype = wintypes.BOOL
            h = kernel32.OpenProcess(0x1000, False, pid)
            if not h:
                return False
            try:
                code = wintypes.DWORD(0)
                if kernel32.GetExitCodeProcess(h, ctypes.byref(code)):
                    return int(code.value) == 259
                return True
            finally:
                kernel32.CloseHandle(h)
        except Exception:
            return False
    try:
        os.kill(pid, 0)
        return True
    except OSError:
        return False


def _terminate_zombie_instance(old_port: int, old_pid: int) -> None:
    """Thu hồi gọn tiến trình nền zombie (không còn cửa sổ UI) để người dùng luôn mở lại được RinPDF ngay lập tức."""
    try:
        req = urllib.request.Request(f"http://127.0.0.1:{old_port}/api/app/quit", data=b"", method="POST")
        with urllib.request.urlopen(req, timeout=0.6):
            pass
    except Exception:
        pass
    for _ in range(10):
        if not _is_pid_running(old_pid):
            break
        time.sleep(0.08)
    if old_pid > 0 and old_pid != os.getpid() and _is_pid_running(old_pid):
        try:
            if platform.system() == "Windows":
                from ctypes import wintypes
                kernel32 = ctypes.WinDLL("kernel32")
                kernel32.OpenProcess.argtypes = [wintypes.DWORD, wintypes.BOOL, wintypes.DWORD]
                kernel32.OpenProcess.restype = wintypes.HANDLE
                kernel32.TerminateProcess.argtypes = [wintypes.HANDLE, wintypes.UINT]
                kernel32.TerminateProcess.restype = wintypes.BOOL
                kernel32.CloseHandle.argtypes = [wintypes.HANDLE]
                h = kernel32.OpenProcess(0x0001, False, old_pid)
                if h:
                    try:
                        kernel32.TerminateProcess(h, 0)
                    finally:
                        kernel32.CloseHandle(h)
            else:
                os.kill(old_pid, 9)
        except Exception:
            pass
    try:
        INSTANCE_FILE.unlink(missing_ok=True)
    except Exception:
        pass


def _try_forward_to_running_instance(pdf_path: Optional[str]) -> bool:
    """Chế độ Single-Instance chống kẹt zombie:
    - Nếu phiên cũ đã chết hoặc bị treo chạy ngầm không còn cửa sổ hiển thị -> tự dọn tệp khóa / thu hồi zombie để mở cửa sổ mới 100%!
    - Chỉ chuyển tiếp & thoát khi phiên cũ thực sự đang có cửa sổ hoạt động hợp lệ.
    """
    if not INSTANCE_FILE.exists():
        return False
    try:
        inst = json.loads(INSTANCE_FILE.read_text(encoding="utf-8"))
        old_port = _safe_int(inst.get("port"), 0)
        old_pid = _safe_int(inst.get("pid"), 0)
        if old_port <= 0 or (old_pid > 0 and not _is_pid_running(old_pid)):
            INSTANCE_FILE.unlink(missing_ok=True)
            return False
        ping_url = f"http://127.0.0.1:{old_port}/api/ping"
        with urllib.request.urlopen(ping_url, timeout=0.9) as resp:
            info = json.loads(resp.read().decode("utf-8"))
            if not info.get("ok") or info.get("app") != APP_NAME:
                INSTANCE_FILE.unlink(missing_ok=True)
                return False
        has_ui = bool(info.get("has_active_ui", False))
        has_win = bool(info.get("has_visible_window", False))
        if not has_ui and not has_win:
            _terminate_zombie_instance(old_port, old_pid)
            return False

        app_url = f"http://127.0.0.1:{old_port}"
        if pdf_path:
            req = urllib.request.Request(
                f"{app_url}/api/external_open",
                data=json.dumps({"path": pdf_path}).encode("utf-8"),
                headers={"Content-Type": "application/json"},
                method="POST",
            )
            with urllib.request.urlopen(req, timeout=1.5) as resp2:
                ext_res = json.loads(resp2.read().decode("utf-8"))
                has_ui = bool(ext_res.get("has_active_ui", has_ui))

        if _bring_rinpdf_window_to_front(target_pid=old_pid):
            return True
        if has_ui:
            return True
        _terminate_zombie_instance(old_port, old_pid)
        return False
    except Exception:
        try:
            INSTANCE_FILE.unlink(missing_ok=True)
        except Exception:
            pass
        return False


def _cleanup_instance_file(my_pid: int) -> None:
    try:
        if INSTANCE_FILE.exists():
            inst = json.loads(INSTANCE_FILE.read_text(encoding="utf-8"))
            if _safe_int(inst.get("pid"), -1) == my_pid:
                INSTANCE_FILE.unlink(missing_ok=True)
    except Exception:
        pass


def _run_native_desktop_webview(app_url: str, my_pid: int) -> bool:
    """Chạy RinPDF trong Cửa sổ Desktop Độc lập (pywebview / WebView2 Native) trên máy chủ Flask đã khởi chạy sẵn.
    - Tránh tuyệt đối lỗi đụng cổng (WinError 10048) khi fallback!
    - Tự định tuyến WebView2 storage sang %LOCALAPPDATA%\\RinPDF\\WebView2Data (không bao giờ crash vì quyền ghi trong C:\\Program Files!).
    """
    global NATIVE_WEBVIEW_WINDOW, IS_NATIVE_WEBVIEW
    if not HAS_WEBVIEW:
        return False
    try:
        ico_path = _ensure_runtime_ico_path()
        storage_dir = _get_local_install_dir() / "WebView2Data"
        storage_dir.mkdir(parents=True, exist_ok=True)
        os.environ["WEBVIEW2_USER_DATA_FOLDER"] = str(storage_dir)

        try:
            webview.settings["ALLOW_DOWNLOADS"] = True
            webview.settings["OPEN_EXTERNAL_LINKS_IN_BROWSER"] = True
            webview.settings["OPEN_DEVTOOLS_IN_DEBUG"] = False
        except Exception:
            pass

        IS_NATIVE_WEBVIEW = True
        win_title = f"{APP_NAME} {APP_VERSION} — Đọc, Chỉnh Sửa & Chuyển Đổi PDF Chuyên Nghiệp"
        NATIVE_WEBVIEW_WINDOW = webview.create_window(
            title=win_title,
            url=app_url,
            width=1420,
            height=860,
            min_size=(960, 620),
            maximized=True,
            background_color="#F7F8FA",
        )
        def _on_webview_closed():
            _shutdown_runtime_cleanly(my_pid)
            def _hard_exit_guard():
                time.sleep(1.2)
                _shutdown_runtime_cleanly(my_pid)
                os._exit(0)
            threading.Thread(target=_hard_exit_guard, daemon=True).start()

        def _on_webview_closing():
            with CLIENT_LOCK:
                force = bool(UI_DIRTY_STATE.get("force_close"))
                dirty_ids = [d for d in (UI_DIRTY_STATE.get("dirty_doc_ids") or []) if d in OPEN_DOCS]
                if force or not dirty_ids:
                    return True
                UI_DIRTY_STATE["close_requested"] = True

            def _prompt_unsaved_on_ui():
                try:
                    if NATIVE_WEBVIEW_WINDOW is not None:
                        NATIVE_WEBVIEW_WINDOW.evaluate_js(
                            "if (typeof window._onNativeWindowCloseAttempt === 'function') window._onNativeWindowCloseAttempt();"
                        )
                except Exception:
                    pass

            threading.Thread(target=_prompt_unsaved_on_ui, daemon=True).start()
            return False

        try:
            NATIVE_WEBVIEW_WINDOW.events.closing += _on_webview_closing
        except Exception:
            pass
        try:
            NATIVE_WEBVIEW_WINDOW.events.closed += _on_webview_closed
        except Exception:
            pass

        threading.Thread(target=_watch_and_brand_window, args=(ico_path, my_pid, True), daemon=True).start()

        start_kwargs: Dict[str, Any] = {
            "debug": False,
            "private_mode": False,
            "storage_path": str(storage_dir),
        }
        if platform.system() == "Windows":
            start_kwargs["gui"] = "edgechromium"
        if ico_path:
            start_kwargs["icon"] = ico_path
        try:
            webview.start(**start_kwargs)
        except TypeError:
            # Tương thích các bản pywebview khác nhau nếu không hỗ trợ tham số icon/storage_path/private_mode
            for opt_k in ("icon", "storage_path", "private_mode"):
                start_kwargs.pop(opt_k, None)
            webview.start(**start_kwargs)
        return True
    except Exception as exc:
        IS_NATIVE_WEBVIEW = False
        NATIVE_WEBVIEW_WINDOW = None
        _log_crash("WEBVIEW_FALLBACK", type(exc), exc, exc.__traceback__)
        _safe_print(f"[Info] Chuyển sang chế độ cửa sổ cô lập dự phòng: {exc}")
        return False


if __name__ == "__main__":
    _ensure_utf8_stdio()
    _win_set_process_app_id()

    if "--make-icon" in sys.argv:
        generate_app_icon("rinpdf_logo.ico")
        sys.exit(0)
    if "--register-pdf" in sys.argv:
        r = register_windows_pdf_association(install_to_local="--install" in sys.argv, create_shortcuts=True, try_hklm=True)
        _safe_print(r.get("message") or r.get("error"))
        if "--open-default-apps" in sys.argv and r.get("success"):
            time.sleep(0.4)
            open_windows_default_apps_settings(prefer_machine=r.get("wrote_hklm", False))
        sys.exit(0 if r.get("success") else 1)
    if "--open-default-apps" in sys.argv:
        open_windows_default_apps_settings()
        sys.exit(0)
    if "--unregister-pdf" in sys.argv:
        r = unregister_windows_pdf_association()
        _safe_print(r.get("message") or r.get("error"))
        sys.exit(0)
    if "--make-inno" in sys.argv:
        p = generate_inno_setup_script(Path("RinPDF_Setup.iss"))
        _safe_print(f"Đã tạo kịch bản Inno Setup: {p.resolve()}")
        sys.exit(0)
    if "--selftest" in sys.argv:
        assert APP_NAME == "RinPDF" and APP_VERSION == "5.2.0 Pro"
        assert GITHUB_OWNER == "RinPT95" and GITHUB_REPO == "RinReadPDF-Pro"
        assert _is_newer_version("v5.2.1", "5.2.0 Pro") is True
        assert _is_newer_version("5.2.0", "5.2.0 Pro") is False
        assert _is_newer_version("5.1.9", "5.2.0 Pro") is False
        _a_nm, _a_url, _, _ = _pick_best_release_asset([
            {"name": "RinPDF_Pro_v5.3.0_SetupPackage_Win64.zip", "browser_download_url": "https://github.com/RinPT95/RinReadPDF-Pro/releases/download/v5.3.0/RinPDF_Pro_v5.3.0_SetupPackage_Win64.zip", "size": 50000000},
            {"name": "Setup_RinPDF_Pro_v5.3.0.exe", "browser_download_url": "https://github.com/RinPT95/RinReadPDF-Pro/releases/download/v5.3.0/Setup_RinPDF_Pro_v5.3.0.exe", "size": 45000000},
        ])
        assert _a_nm == "Setup_RinPDF_Pro_v5.3.0.exe" and _is_allowed_github_download_url(_a_url)
        assert "openUpdateModal" in HTML_TEMPLATE and "checkAppUpdateSilently" in HTML_TEMPLATE
        assert "Chào mừng đến với RinPDF" in HTML_TEMPLATE
        assert 'id="btnHomeTab"' in HTML_TEMPLATE and 'id="docTabsBar"' in HTML_TEMPLATE
        assert ">Cộng đồng<" not in HTML_TEMPLATE
        assert "22 Động cơ lõi xử lý Realtime" in HTML_TEMPLATE
        assert "startVisualHandSignPlacement" in HTML_TEMPLATE and "pagehide" in HTML_TEMPLATE
        assert "Viettel-CA" in _identify_usb_token_brand(issuer="Viettel-CA SHA2")
        _t_cat = "<< /Type /Catalog /Pages 2 0 R /AcroForm << /Fields [ 8 0 R ] /DR << /Font << /Helv 9 0 R >> >> >> /Metadata 4 0 R >>\n"
        _t_clean = _pdf_remove_dict_key(_t_cat, "AcroForm")
        assert "/AcroForm" not in _t_clean and "/Metadata 4 0 R" in _t_clean and "/Pages 2 0 R" in _t_clean
        _t_pg = "<< /Type /Page /Annots 15 0 R /Parent 2 0 R >>\n"
        _t_pg_new = _pdf_append_dict_entry(_pdf_remove_dict_key(_t_pg, "Annots"), "/Annots [ 15 0 R 99 0 R ]")
        assert _t_pg_new.count("/Annots") == 1 and _t_pg_new.strip().endswith(">>")
        with app.test_client() as tc:
            assert tc.get("/").status_code == 200
            st_j = tc.get("/api/status").get_json()
            assert st_j and st_j.get("app") == "RinPDF" and st_j.get("version") == "5.2.0 Pro"
            assert st_j.get("github_url") == "https://github.com/RinPT95/RinReadPDF-Pro"
            up_j = tc.get("/api/app/update_progress").get_json()
            assert isinstance(up_j, dict) and up_j.get("status") == "idle"
            ds_j = tc.post("/api/ui/dirty_state", json={"dirty_doc_ids": ["doc_test_1"], "force_close": False}).get_json()
            assert ds_j and ds_j.get("ok") and ds_j.get("dirty_count") == 1
            tc.post("/api/ui/dirty_state", json={"dirty_doc_ids": [], "force_close": False})
            assert "_onNativeWindowCloseAttempt" in HTML_TEMPLATE
            assert len(st_j.get("engines") or {}) >= 22
            gc_j = tc.post("/api/system/gc_cleanup").get_json()
            assert gc_j and gc_j.get("success") is True
            sig_j = tc.get("/api/win/sign/status").get_json()
            assert isinstance(sig_j, dict) and "token_inserted" in sig_j
            if not sig_j.get("token_inserted"):
                assert sig_j.get("certs") == []
            blank_j = tc.post("/api/doc/new_blank").get_json()
            assert blank_j and blank_j.get("success") and blank_j.get("page_count") == 1
            did = blank_j["doc_id"]
            _tiny_png = "data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAIAAAACCAYAAABytg0kAAAAEElEQVR4nGP8z8Dwn4EIAAAwSwL9uV5z0wAAAABJRU5ErkJggg=="
            sv_j = tc.post(f"/api/doc/{did}/save_edits", json={
                "annotations": {"0": [{"type": "signature", "src": _tiny_png, "x": 0.55, "y": 0.72, "w": 0.25, "h": 0.12}]},
                "deleted_pages": [],
                "save_in_place": False,
                "save_as_name": "selftest_handsig.pdf"
            }).get_json()
            assert sv_j and sv_j.get("success") and sv_j.get("updated_doc", {}).get("page_count") == 1
            # Thêm trang 2 và kiểm thử Cache Hit lặp lại nhiều lần (chống Deadlock PAGE_CACHE_LOCK + DOC_IO_LOCK!)
            ins_j = tc.post(f"/api/doc/{did}/insert_pages", data={"mode": "blank", "position": "end", "target_page": "0"}).get_json()
            assert ins_j and ins_j.get("success") and ins_j.get("page_count") == 2
            for _dpi in (150, 150, 125, 125):
                for _pi in (0, 1):
                    pg_resp = tc.get(f"/api/doc/{did}/page/{_pi}?dpi={_dpi}")
                    assert pg_resp.status_code == 200 and pg_resp.data[:4] == b"\x89PNG"
            tc.post(f"/api/doc/{did}/close")
        _safe_print("RINPDF v5.2.0 SELFTEST PASSED (100% OK)!")
        sys.exit(0)

    for arg in sys.argv[1:]:
        cleaned = arg.strip().strip('"')
        if not cleaned or cleaned.startswith("-"):
            continue
        if cleaned.lower().endswith(".pdf") and os.path.exists(cleaned):
            STARTUP_PDF_PATH = os.path.abspath(cleaned)
            break

    # Chế độ Single-Instance thông minh: tự bật cửa sổ nếu đã đóng hoặc đưa cửa sổ đang mở lên trên cùng!
    if _try_forward_to_running_instance(STARTUP_PDF_PATH):
        sys.exit(0)

    port = find_free_port(5181)
    my_pid = os.getpid()
    try:
        INSTANCE_FILE.write_text(json.dumps({"port": port, "pid": my_pid}), encoding="utf-8")
    except Exception:
        pass
    atexit.register(_cleanup_instance_file, my_pid)

    app_url = f"http://127.0.0.1:{port}"
    _safe_print("=" * 76)
    _safe_print(f"  {APP_NAME} {APP_VERSION} dang khoi chay tai: {app_url}")
    _safe_print(f"  {COPYRIGHT_TEXT}")
    if STARTUP_PDF_PATH:
        _safe_print(f"  Tu dong mo tep: {STARTUP_PDF_PATH}")
    _safe_print("=" * 76)

    # Khởi chạy máy chủ Flask ĐÚNG 1 LẦN DUY NHẤT trên luồng nền (không bao giờ bị lỗi đụng cổng WinError 10048!)
    flask_thread = threading.Thread(
        target=lambda: app.run(host="127.0.0.1", port=port, debug=False, threaded=True, use_reloader=False),
        name="FlaskServerThread",
        daemon=True,
    )
    flask_thread.start()
    _wait_server_ready(port, timeout_sec=12.0)

    # Ưu tiên số 1: Chạy trong Cửa sổ Desktop Độc lập (pywebview / WebView2 Native — 100% KHÔNG qua Microsoft Edge!)
    if HAS_WEBVIEW and "--no-webview" not in sys.argv:
        if _run_native_desktop_webview(app_url, my_pid):
            _shutdown_runtime_cleanly(my_pid)
            os._exit(0)

    # Dự phòng an toàn (nếu máy thiếu WebView2 / pywebview): Mở cửa sổ App cô lập dùng CHUNG máy chủ Flask đang chạy!
    open_desktop_window(app_url)
    fallback_started_at = time.time()
    had_ui_once = False
    try:
        while flask_thread.is_alive():
            flask_thread.join(timeout=1.5)
            ui_now = _has_active_ui_clients(window_sec=8.0)
            if ui_now:
                had_ui_once = True
            elif had_ui_once:
                break
            elif (time.time() - fallback_started_at) > 45.0:
                break
    except KeyboardInterrupt:
        pass
    finally:
        _shutdown_runtime_cleanly(my_pid)
        os._exit(0)
