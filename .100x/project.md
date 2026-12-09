# RinPDF Pro v5.3.0 (PDF Engine · 2026) — Architecture, Brainstorming & 6-Task Execution Plan

## Giai đoạn 1: Động não & Phân tích Kiến trúc (Brainstorming & Technical Risk Matrix)

### 1.1. Kiến trúc phân tách Luồng Giao diện (60fps UI) & Luồng Xử lý Nền (Background Workers)
- **Tech Stack kế thừa & tối ưu hóa:** Python 3 (`Flask` Threaded Local Engine + `PyMuPDF` + `OpenCV` + `Pillow` + `python-docx` / `pdf2docx` / `openpyxl` / `python-pptx` + `Google Gemini Vision` + `Win32 WinSCard/Shell32/DWM`) hiển thị trên **Native Desktop WebView2 (`pywebview`)** với hệ thống giao diện **Vanilla CSS3 Design Tokens + GPU-Accelerated DOM/Canvas**.
- **3 bề mặt tương tác đồng bộ qua 1 Event Bus (`/api/queue/status` + `/api/status`):**
  1. **Full Expanded Workspace:** Custom Header (`RP` 3D Logo + chữ `RinPDF` thích ứng mọi kích thước/zoom, Menu gọn, 4 chế độ công cụ, `Ctrl+K` Command Palette, badge `AI VISION` / `ENGINE READY`, nút `Cập nhật phần mềm`), Sidebar kính mờ thu gọn được thành Icon Rail kèm Card Trạng thái Engine/RAM/Hàng đợi, **Bento Hub** (Smart 3D Dropzone tự nhận diện PDF văn bản vs PDF scan + Lưới công cụ Icon 3D + Tệp gần đây & Hàng đợi nền) và **Workspace Trình đọc/Biên tập** (Thumbnail/Mục lục + Canvas PDF + Thanh điều khiển nổi kính mờ + Chế độ giấy đọc bảo vệ mắt).
  2. **System Tray Engine & Mini Bento Flyout:** Hỗ trợ cả cửa sổ/khung **Mini Bento Flyout** nhanh ngay trên giao diện (`#trayFlyoutPanel`), chế độ độc lập `/tray` (`--tray-flyout`), và biểu tượng **Windows System Tray (`Shell_NotifyIconW`)** chạy nền khi thu nhỏ xuống khay hệ thống lúc đang xử lý hàng loạt.
  3. **Custom Frameless Glass Context Menu:** Menu chuột phải kính mờ bo góc `12px` dùng chung cho Trang PDF, Thumbnail, Tệp gần đây và Khay hệ thống (có submenu ngang `Chuyển đổi nhanh ▸`, tự tính tọa độ chống tràn mép đa màn hình/DPI và điều hướng phím mũi tên/`Esc`).

### 1.2. Ma trận Rủi ro Kỹ thuật trên Windows & Giải pháp Gốc rễ
| Rủi ro kỹ thuật | Nguyên nhân gốc rễ | Giải pháp phòng ngừa triệt để |
| :--- | :--- | :--- |
| **`[WinError 2]` khi khởi động (`Documents\RinPDF_Output`)** | Thư mục `Documents` trên Windows bị trỏ tới junction OneDrive đã gỡ hoặc bị Windows Controlled Folder Access chặn ghi. | Dùng `_resolve_safe_output_dir()` kiểm tra ghi thực tế (`.tmp` probe) qua chuỗi fallback `SHGetFolderPathW` → `OneDrive\Documents` → `%LOCALAPPDATA%\RinPDF\Output` → `%TEMP%`. |
| **Lỗi tiếng Việt không đồng bộ giữa các tệp PDF & giao diện** | Tệp PDF hành chính/kỹ thuật VN tồn tại dưới 4 bảng mã (`Unicode NFC`, `Unicode NFD/Windows-1258`, `VNI-Windows`, `TCVN3/.VnTime`), cộng với `UI_I18N_MAP` trước đây chỉ ánh xạ 13 nút rời rạc. | Xây dựng bộ `normalize_vietnamese_text(text, font_hint)` tự nhận diện & chuyển đổi `TCVN3` / `VNI-Windows` / `Windows-1258 NFD` → `Unicode NFC` trên cả Python & JS; đồng bộ 100% giao diện Tiếng Việt chuẩn mặc định và tự nhận diện font tiếng Việt tương ứng. |
| **Giật lag / nghẽn mạng cục bộ khi cuộn hoặc zoom nhanh PDF lớn** | Cuộn/zoom liên tục bắn hàng chục request `/page/<idx>` làm nghẽn pool kết nối HTTP và render đồng thời hàng trăm thẻ `<img>` trong chế độ cuộn liên tục. | Hủy tức thì request cũ bằng `AbortController`, dùng CSS scale tức thời + `img.decode()` off-thread trước khi swap ảnh nét, ảo hóa trang bằng `IntersectionObserver` (`rootMargin: 600px`), và giới hạn `PAGE_RENDER_CACHE` theo cả số lượng trang lẫn dung lượng RAM (`96 MB`). |
| **Tràn mép Context Menu / vỡ chữ `RinPDF` khi thu phóng (DPI 100%–200%)** | Hard-code tọa độ `(clientX, clientY)` và kích thước chữ cố định. | Dùng `clamp()` + `flex-shrink: 0` cho cụm thương hiệu `RP RinPDF`; thuật toán `positionContextMenuSafely()` tự lật hướng menu chính & submenu ngang khi chạm rìa `window.innerWidth` / `window.innerHeight`. |
| **Thoát nhầm khi đang chạy Batch Queue / OCR nền** | Đóng cửa sổ chính giết luôn worker đang xuất Word/Excel/OCR. | Kiểm tra cả tài liệu chưa lưu (`_getDirtyDocIds()`) lẫn tác vụ nền đang chạy (`active_jobs > 0`) trước khi thoát; cho phép thu xuống khay hệ thống hoặc xác nhận hủy an toàn và dọn sạch tiến trình/RAM. |

---

## Giai đoạn 2: Lập Kế hoạch & Chia nhỏ Nhiệm vụ (6 Tasks — 100x Step 1)

### Sơ đồ Cây Thư mục Dự án (`RinPDF-Pro v5.3.0`)
```text
RinPDF-Pro/
├── .100x/
│   ├── project.md                 # Kiến trúc, phân tích rủi ro & kế hoạch 6 Task
│   ├── decisions.md               # Nhật ký quyết định kỹ thuật (D1–D16)
│   ├── REPORT.html                # Báo cáo nghiệm thu trực quan 2026
│   ├── ui_audit_metrics.json      # Số liệu đo kiểm UI, WCAG AA & hiệu năng
│   └── screenshots/               # Ảnh chụp nghiệm thu UI thực tế qua Playwright
├── .github/workflows/
│   └── build-windows-release.yml  # CI/CD Windows tự động kiểm thử & đóng gói Setup .exe
├── assets/
│   ├── rinpdf_logo.png            # Logo RP 3D Glass Cyan–Ruby xóa nền, bo góc (RGBA 512×512)
│   ├── rinpdf_logo.ico            # Icon đa kích thước chuẩn Windows (256..16px RGBA)
│   ├── rinpdf_logo.svg            # Vector 3D Glass RP đồng bộ
│   ├── wizard_banner.bmp          # Banner bộ cài Inno Setup đồng bộ nhận diện 2026
│   └── wizard_small.bmp           # Logo nhỏ bộ cài Inno Setup
├── installer/
│   └── RinPDF_Setup.iss           # Kịch bản đóng gói Inno Setup v5.3.0
├── src/
│   └── rinpdf_app.py              # Lõi ứng dụng, Design System 2026, 16 Icon 3D, Queue/Tray & 32 Động cơ
├── tests/
│   └── test_rinpdf_100x.py        # Bộ Unit & Integration Test mở rộng cho v5.3.0
├── tools/
│   ├── push_github.ps1            # Script đẩy GitHub & phát hành tự động 1-Click
│   └── Tool_CaiDat_KySo_Token_VGCA.bat
├── verify/
│   ├── check_properties.py        # Bộ kiểm chứng thuộc tính hình thức & Mutation Gate
│   ├── ledger.tsv                 # Sổ cái SHA-256 chống xác minh cũ
│   └── ui_audit_playwright.py     # Kiểm thử UI tự động 6+ trạng thái & đo WCAG 2.1 AA
├── BUILD_PORTABLE_EXE.bat
├── BUILD_SETUP_1CLICK.bat
├── CHAY_THU_RINPDF_1CLICK.bat
├── PUSH_TO_GITHUB_1CLICK.bat
├── HuongDan_CaiDat.txt
├── LICENSE.txt
├── README.md
└── requirements.txt
```

### Danh sách 6 Task & Tiêu chí Nghiệm thu (Acceptance Criteria)
- **Task 1 — Trích xuất Logo `RP` 3D Glass mới, 16 Icon 3D & Design System Tokens 2026:**
  - Cắt chính xác khối vuông bo góc `RP` từ ảnh mẫu (loại bỏ 100% chữ bên dưới và nền trắng, khử răng cưa alpha mượt), xuất `rinpdf_logo.png`, `rinpdf_logo.ico`, `rinpdf_logo.svg`, `wizard_banner.bmp`, `wizard_small.bmp`.
  - Khai báo tập trung hệ Token 2026 (`#0B0E14` / `#131822` / `#1B2230` / `#242D3E`, chữ `#E6EDF3`, nhấn Cyan `#0EA5E9→#38BDF8` & Ruby `#E11D48→#FB7185`, Rim Lighting `1px`, Ambient Shadow, Reduced Motion) + Sprite 16 Icon 3D Glass nhẹ mượt.
- **Task 2 — Đồng bộ Tiếng Việt Toàn diện (App & Mọi loại Tệp PDF) + Tối gọn Cập nhật & Lịch sử:**
  - Xây dựng bộ tự nhận diện & chuẩn hóa tiếng Việt (`Unicode NFC`, `Windows-1258/NFD`, `TCVN3/.Vn*`, `VNI-Windows`) áp dụng đồng bộ cho đọc văn bản, tìm kiếm, sửa chữ PDF trực tiếp, mục lục, tên tệp, clipboard và xuất Word/Excel/Markdown.
  - Chuẩn hóa nhãn menu/nút thành **`Cập nhật phần mềm`** và rút gọn súc tích lịch sử cập nhật (`APP_CHANGELOG` & hộp thoại Giới thiệu).
- **Task 3 — Full Expanded Workspace (Header thương hiệu `RinPDF` co giãn đẹp, Collapsible Glass Sidebar, Bento Hub & Floating Viewer Bar):**
  - Hiển thị cụm `RP` + chữ `RinPDF` sắc nét ở mọi mức thu phóng/kích thước cửa sổ (`390px` → `2560px`, zoom `50%` → `200%`).
  - Nâng cấp Bento Hub (Smart 3D Dropzone tự phát hiện PDF scan/văn bản để gợi ý công cụ 1 chạm, Bento Tool Grid icon 3D, Tệp gần đây & Hàng đợi nền), Sidebar thu gọn thành Icon Rail + Card trạng thái Engine/RAM, và Thanh điều khiển nổi kính mờ kèm 3 chế độ màu giấy đọc (`Giấy gốc`, `Giấy ấm`, `Đảo tối`).
- **Task 4 — Background Batch Queue, System Tray Engine (`Shell_NotifyIconW` / `/tray`) & Mini Bento Flyout + Custom Glass Context Menu:**
  - Hàng đợi xử lý hàng loạt chạy nền (`/api/queue/status`, `/api/queue/enqueue`, `/api/queue/control`) không khóa giao diện.
  - Mini Bento Flyout (Ghim, Mini Dropzone chọn nhanh `Word | Excel | Nén | OCR`, Thanh tiến độ Cyan–Ruby, 4 ô thao tác nhanh, Footer 4 nút) + hỗ trợ chế độ `/tray` và khay hệ thống Windows.
  - Custom Frameless Glass Context Menu (bo góc `12px`, chống tràn mép màn hình, submenu ngang `Chuyển đổi nhanh ▸`, điều hướng bàn phím) cho cả Trang PDF/Thumbnail lẫn Tray.
- **Task 5 — Tăng tốc độ mượt 100x, Chống Giật Lag & Chống Crash:**
  - `AbortController` hủy fetch trang/thumbnail cũ khi lướt nhanh; `IntersectionObserver` ảo hóa chế độ Cuộn liên tục & Lưới trang; `img.decode()` + CSS scale mượt 60fps; giới hạn RAM `PAGE_RENDER_CACHE` (`<= 96 MB`) & thu hồi sạch bộ nhớ khi đóng tab; cảnh báo thoát an toàn khi còn tác vụ nền.
- **Task 6 — Kiểm thử Tự động, Chụp Màn hình UI 6+ Trạng thái, Đo WCAG AA, Review Chéo Độc lập & Đóng gói `v5.3.0`:**
  - Cập nhật `verify/check_properties.py`, `tests/test_rinpdf_100x.py`, `verify/ui_audit_playwright.py`; chụp ảnh thực tế 6+ trạng thái; gọi subagent `code_judge` review chéo độc lập; đóng gói ZIP sạch sẵn sàng đẩy lên GitHub.
