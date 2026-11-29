# RinReadPDF Pro v3.9

[![Build Windows Installer](https://github.com/duytien19952009-byte/RinReadPDF-Pro/actions/workflows/build-windows-release.yml/badge.svg)](https://github.com/duytien19952009-byte/RinReadPDF-Pro/actions/workflows/build-windows-release.yml)
![Platform](https://img.shields.io/badge/Platform-Windows%2010%20%2F%2011%20x64-0F4C81)
![Python](https://img.shields.io/badge/Python-3.10%2B-3776AB)
![Version](https://img.shields.io/badge/Version-v3.9%20Pro-DC2626)

Phần mềm Đọc, Chỉnh sửa, Làm phẳng, Ký số USB Token / VGCA, In ấn và Chuyển đổi PDF chuyên nghiệp cho Windows — Việt hóa 100%, chạy độc lập trong cửa sổ Desktop WebView2 (tách rời hoàn toàn khỏi Microsoft Edge).

**Tác giả:** Copyright © Tiến Phạm — Ban Quản lý dự án đầu tư xây dựng công trình Nông nghiệp TP. Đồng Nai  
**Facebook:** [https://www.facebook.com/rinnpham.81/](https://www.facebook.com/rinnpham.81/)  
**Ủng hộ Cafe:** MB Bank — STK `6696669669` (Tiến Phạm)

---

## Tính năng nổi bật (v3.9 Pro)

* **Trình đọc & chỉnh sửa PDF toàn diện:** Mở nhiều Tab, Hoàn tác/Làm lại toàn cục (`Ctrl+Z`/`Ctrl+Y`), Cục tẩy thông minh đồng màu giấy & nội suy vân giấy OpenCV (`Ctrl+R`), Thêm/Sửa chữ Unicode hỗ trợ Font Thư pháp Việt hóa, Ghi chú, Vẽ đa hình, Đóng dấu Logo tự tách nền, Bôi đen bảo mật vĩnh viễn (`Redact`), Sắp xếp/Chèn/Xóa/Trích xuất trang.
* **Tự làm phẳng & Tự xoay thẳng trang scan:** Tự động nắn phối cảnh 4 góc, khử bóng gáy sách, tự nhận diện hướng chữ để xoay thẳng trang.
* **Ký số chuẩn VGCA & USB Token (PKCS#7):** Tự nhận diện chứng thư số khi cắm USB Token qua Win32 Native API (không nháy cửa sổ PowerShell), kéo thả chọn vị trí khung ký trực tiếp trên trang, công tắc Ẩn/Hiện từng dòng thông tin, nhập mã PIN trực tiếp & Xóa Chữ ký số giữ nguyên 100% nội dung trang gốc.
* **Hộp thoại In PDF chuyên nghiệp (`Ctrl+P`):** Xem trước bản in trực quan, chọn máy in Windows trực tiếp, in 1 mặt / 2 mặt, ghép 1/2/4/6/9 trang/tờ, đen trắng, tỷ lệ Thực/Vừa trang/Tùy chỉnh %.
* **Chuyển đổi & Xuất PDF đa định dạng + Gemini AI:** Chuyển sang Word (`.docx`), Excel (`.xlsx`), PowerPoint (`.pptx`), Ảnh (`JPG/PNG/BMP/TIFF`), `RTF / TXT / HTML` và chuyển ngược Word/Excel/PPT/Ảnh sang PDF.
* **Bảo mật API Key mã nguồn mở:** Phần mềm **không nhúng sẵn Gemini API Key**. Khi dùng tính năng AI, hộp thoại tự hiện ra để bạn dán API Key cá nhân (lấy miễn phí tại [aistudio.google.com/apikey](https://aistudio.google.com/apikey)), mặc định chỉ giữ trong RAM phiên làm việc và tự xóa sạch khi tắt ứng dụng.

---

## Tải Bộ cài đặt (`setup.exe`)

* **Cách 1 (Khuyên dùng — không cần cài Python):** Tải trực tiếp tệp **`Setup_RinReadPDF_Pro_v3.9.exe`** trong mục [**Releases**](https://github.com/duytien19952009-byte/RinReadPDF-Pro/releases) hoặc tab [**Actions**](https://github.com/duytien19952009-byte/RinReadPDF-Pro/actions) trên GitHub → chạy `Next → Install`.
* **Cách 2 (Tự đóng gói từ mã nguồn trên Windows):**
  1. Cài Python 3.10+ và Inno Setup 6.
  2. Nháy đúp **`BUILD_SETUP_1CLICK.bat`** → nhận ngay bộ cài đặt tại `dist/Setup_RinReadPDF_Pro_v3.9.exe` và thư mục `dist/RinReadPDF_Pro_v3.9_SetupPackage/`.
* **Cách 3 (Chạy trực tiếp từ mã nguồn Python):**
  ```powershell
  pip install -r requirements.txt
  python src/rinreadpdf_app.py
  ```
