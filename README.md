# RinPDF Pro v5.5.1 — Không Gian Đọc, Xem Bản Vẽ CAD 2000%, Chỉnh Sửa, Ký Số & Chuyển Đổi PDF Chuẩn Liquid Glass UI (120fps Smooth)

Phần mềm xử lý PDF mã nguồn mở chạy cục bộ trên Windows 10/11 — thiết kế **Liquid Glass UI (Optical Refractive Glass)** kính trong mờ khúc xạ đa tầng, đồng bộ hoàn toàn **Thanh tiêu đề Windows (DWM Title Bar)** & thanh cuộn theo giao diện Tối/Sáng, viền ánh sáng **Specular 1px**, bo góc đồng tâm **Squircle**, Logo **RinPDF 3D Crystal RP** tách nền chuẩn RGBA, hệ **Vector SVG Quang học** đồng nhất, tự động đồng bộ Tiếng Việt (`Unicode NFC / NFD / VNI-Windows / TCVN3`) và **39 Động cơ lõi xử lý Realtime chạy ngầm** chống giật lag, chống crash.

*(Kho lưu trữ chính thức trên GitHub: **[github.com/RinPT95/RinPDF-Pro](https://github.com/RinPT95/RinPDF-Pro)**).*

## Điểm mới nổi bật — Phiên bản v5.5.1 Pro
- **Đồng Bộ Toàn Diện Thanh Tiêu Đề Windows (`DWM Title Bar`), Toàn Màn Hình (`F11`) & Tối Đa Hóa Diện Tích Xem PDF:** Đồng bộ tức thì màu Thanh tiêu đề Windows 10/11 (`DWMWA_CAPTION_COLOR` / `Immersive Dark Mode`) và thanh cuộn kính mờ theo chế độ Tối (`#111723`) / Sáng (`#EEF3FA`), xóa bỏ hoàn toàn dải trắng trên đỉnh cửa sổ; sửa triệt để chức năng **Toàn màn hình (`F11` / nút `[ ]`)** trên cửa sổ Desktop gốc; thu gọn sâu cột `Tài liệu` bên trái (`92px`) và bổ sung nút **Thu ẩn / Mở lại** (`»` / `«`) cho thanh `Trang thu nhỏ` bên phải.
- **Thu Phóng Bản Vẽ CAD `2000%` (Ống Kính Vector ROI) & Bộ Trình Chiếu PDF Pro Ngay Trong Khay Tác Vụ Nhanh:** Nâng độ phóng đại tối đa lên **`2000%`** kết hợp cơ chế kết xuất vùng nhìn **Vector ROI Lens** (`page_clip` lên tới `2304 DPI`) giữ chữ và nét bản vẽ nhỏ sắc nét tuyệt đối mà không tốn RAM; tích hợp thẻ **Trình chiếu PDF Pro** trực tiếp vào công cụ màn hình ở Khay tác vụ góc phải dưới kèm **Con trỏ Laser (`L`)**, **Bút vẽ (`D`) & Dạ quang (`H`)**, **Thu phóng slide (`+`/`-`)**, **Tự chạy slide (`3s–15s`)** và màn che **Đen/Trắng (`B`/`W`)**.
- **Hoàn Thiện Mượt Mà `Nắn Thẳng Trang` (`0.05°`) & `Làm Phẳng Trang` (Bảo Vệ Lề Bản Vẽ CAD) + Tự Động Ký Khóa Bảo Vệ Chức Năng (`Sign Lock`):** Nâng cấp đo góc nghiêng hai trục Vector `0.05°` có lưới căn & thanh trượt tinh chỉnh trực quan (`-15°..+15°`), thay ảnh mượt không chớp trắng, nhận diện thông minh bảo vệ 100% khung viền bản vẽ CAD không bị cắt lề khi làm phẳng, kéo thả mượt 4 nút góc trang chụp, và tự động **Ký khóa mật mã SHA-256/HMAC (`feature_signatures.json` — 24/24 Khóa bảo vệ)** cho toàn bộ chức năng đã hoàn thiện.

## Lịch sử các phiên bản trước (18 mốc phát triển đầy đủ)
- **v5.5.0 Pro:** Chuyển đổi toàn diện sang ngôn ngữ **Liquid Glass UI** (kính mờ khúc xạ đa tầng, viền ánh sáng Specular `1px`, bo góc đồng tâm Squircle `120fps`), Logo **RinPDF 3D Crystal RP** tách nền RGBA, đồng bộ 100% Icon Vector SVG quang học & khử viền trắng ảnh chữ ký/con dấu.
- **v5.4.3 Pro:** Tối ưu bộ đệm trang `360 DPI` trúng `100%`, làm nét `4K HD` đồng loạt cho `Đa trang` (`4–12 trang`) / `So sánh` / `Sửa trực tiếp`, kéo-thả PDF toàn cửa sổ, hoàn thiện `100%` dịch thuật `VI ↔ EN` & cổng khóa chức năng tự động `Regression Lock`.
- **v5.4.2 Pro:** Kéo bản vẽ 360° bằng nút con lăn chuột giữa (`0ms delay`), căn tâm `safe center` không cắt lề trái khi zoom lớn, thu phóng bám con trỏ tới `600%`, chế độ `Bản vẽ` CAD & tự động kích hoạt Python 3.11 Portable cho `.bat` 1-Click.
- **v5.4.1 Pro:** Sửa triệt để `Alt + F4` thoát app, tự ẩn `Tất cả công cụ` khi mở/xem PDF, thu gọn cột `Tài liệu`, chế độ `Đa trang` (`4–12 trang`), chuột phải `Nắn thẳng` / `Làm phẳng` trang thu nhỏ, hiển thị rõ `RinPDF` ở Bản quyền & đầy đủ Lịch sử cập nhật.
- **v5.4.0 Pro:** Command Ribbon & TDI, Ghim thanh công cụ không che trang, Trình chiếu `F5`, Tự nắn thẳng Vector `0.05°`, Song ngữ `VI | EN`, quy đổi `MB` & 39 động cơ ngầm.
- **v5.3.0 Pro:** Thiết kế 2026 Dark-First Bento, Logo `RP` 3D Glass RGBA, 16 icon 3D, tự đồng bộ Tiếng Việt (`NFC/NFD/VNI/TCVN3`), Khay tác vụ nhanh và tăng tốc 100x.
- **v5.2.3 Pro:** Sửa chữ trực tiếp tự nhận diện font, nén thông minh theo mục tiêu (`5–10%`, `20–30%`, `40–60%`) và sửa lỗi `WinError 2` OneDrive.
- **v5.2.2 Pro:** Ký số PAdES/PKCS#7 chuẩn 3 tầng `/FRM` tương thích 100% Adobe Acrobat & Foxit; trình xem chuỗi chứng thư số.
- **v5.2.1 Pro:** Tăng tốc chuyển đổi AI song song (`gemini-3.8-flash`), gói tri thức NotebookLM ngoại tuyến & cập nhật tự động 1-Click từ GitHub.
- **v5.2.0 Pro:** Ký số phần cứng USB Token VGCA / Ban Cơ yếu Chính phủ (`WinSCard` + `CryptoAPI/CNG`) và in đóng sách Booklet khổ A4/F4.
- **v5.1.0 – v1.0.0 Pro:** Cục tẩy vân giấy OpenCV TELEA, bôi đen bảo mật AES-256 (`v5.1.0`), kiến trúc Multi-Tab & tìm kiếm PDF Scan (`v5.0.0`), chuyển đổi hai chiều Office & con dấu (`v4.0.0`), phát hành GitHub Inno Setup 6 (`v3.9.0`), lưới trang kéo-thả & Watermark (`v3.0.0`), nắn phẳng 4 góc & OCR (`v2.0.0`), bản khởi tạo (`v1.0.0`).

## Tải bộ cài đặt Windows (RinPDF Pro)
Vào mục **[Releases](https://github.com/RinPT95/RinPDF-Pro/releases)** → chọn phiên bản mới nhất **`v5.5.1`** → tải **`Setup_RinPDF_Pro_v5.5.1.exe`** hoặc **`RinPDF_Pro_v5.5.1_SetupPackage_Win64.zip`**.

## Tự biên dịch & Đẩy bản cập nhật mới lên GitHub (1-Click)
- Chạy thử ngay (tự kiểm thử + mở app): nháy đúp `CHAY_THU_RINPDF_1CLICK.bat`
- Tạo bộ cài đặt Windows `Setup_RinPDF_Pro_v5.5.1.exe`: nháy đúp `BUILD_SETUP_1CLICK.bat`
- Tạo bản chạy 1 file độc lập `dist\RinPDF.exe`: nháy đúp `BUILD_PORTABLE_EXE.bat`
- Đẩy lên GitHub (`RinPT95/RinPDF-Pro`) & phát hành tự động cho Auto-Update: nháy đúp `PUSH_TO_GITHUB_1CLICK.bat`

---
**Tác giả:** Copyright © Tiến Phạm — Ban QLDAĐTXDCTNN - TP.ĐN  
**Facebook:** https://www.facebook.com/rinnpham.81/  
**GitHub:** https://github.com/RinPT95/RinPDF-Pro  
**Ủng hộ Cafe:** MB Bank — STK `6696669669` (Tiến Phạm)
