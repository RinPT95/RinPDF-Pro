# RinPDF Pro v5.2.0 — Bộ công cụ Đọc, Chỉnh Sửa, Ký Số & Chuyển Đổi PDF Tối Giản

Phần mềm xử lý PDF mã nguồn mở chạy cục bộ trên Windows 10/11 — giao diện **Minimalist Single-Row Ribbon** tối giản, hỗ trợ Sáng / Tối, Font `Inter` thanh mảnh, chạy cửa sổ Desktop độc lập (WebView2 Native) với Logo bo góc Đỏ – Xanh dương – Xám đen riêng biệt.

*(Kho lưu trữ chính thức trên GitHub: **[github.com/RinPT95/RinReadPDF-Pro](https://github.com/RinPT95/RinReadPDF-Pro)** — nâng cấp trực tiếp từ tên cũ `RinReadPDF-Pro` lên thương hiệu mới **RinPDF Pro**).*

## Điểm nổi bật phiên bản v5.2.0 Pro
- **Tự động Kiểm tra & Cập nhật Phần mềm 1-Click (GitHub Auto-Update):** Tự kiểm tra bản phát hành mới trên `RinPT95/RinReadPDF-Pro` khi khởi chạy, hiện nút **`Cập nhật vX.Y.Z`** ngay trên thanh tiêu đề (hoặc vào **Trợ giúp → Kiểm tra cập nhật phần mềm...** / nút 🔄), tự tải trực tiếp `Setup_RinPDF_Pro_vX.Y.Z.exe` có thanh tiến trình thời gian thực, tự chạy cài đặt nâng cấp và khởi động lại bản RinPDF Pro mới nhất.
- **Quy trình phát hành GitHub tự động (CI/CD động):** Chỉ cần nháy đúp `PUSH_TO_GITHUB_1CLICK.bat` và gõ số phiên bản mới (ví dụ `5.2.1`), kịch bản tự cập nhật version, đẩy code chồng lên `RinPT95/RinReadPDF-Pro`, gắn tag để GitHub Actions tự build `Setup_RinPDF_Pro_vX.Y.Z.exe` và phát hành ngay lên Releases cho các máy cũ tự nhận cập nhật.
- **Sửa triệt để các lỗi cốt lõi (v5.1.1 → v5.1.2):** Loại bỏ hoàn toàn lỗi treo cứng Self-Deadlock bộ đệm trang (`PAGE_CACHE_LOCK` + `DOC_IO_LOCK`), sửa triệt để lỗi mất trang khi Ký số điện tử (chuẩn hóa PDF 1.5+ XRef Stream + phân tích từ điển cân bằng `/Annots` & `/AcroForm` + hậu kiểm render), nâng cấp Ký tay có chế độ chọn vị trí 8 điểm góc trực quan và sửa dứt điểm lỗi tắt app không mở lại được.
- **Hộp thoại In PDF & Cài đặt máy in chuyên sâu:** Hỗ trợ A4/A3/A5/B4/B5/F4-Folio (`215×330mm`), Đóng sách gập đôi (Booklet), Kẻ viền, Lề & Chừa đóng gáy (Gutter mm), 150–600 DPI, chế độ Màu / Đen trắng / Eco tiết kiệm mực / Tăng tương phản scan.
- **Ký số USB Token dạng thẻ trực quan & Khóa phần cứng Win32 WinSCard + ATR:** Tuyệt đối không hiện chứng thư cũ/cache khi chưa cắm USB Token; tự nhận diện thiết bị VGCA, Viettel-CA, VNPT-CA, BkavCA, FPT-CA, MISA, CA2, SafeNet, Bit4ID trong 1–2 giây.
- **22 Động cơ lõi Realtime & 43 Phông chữ Tiếng Việt:** Prefetch đa luồng, bộ đệm `128-slot LRU`, OpenCV TELEA Inpainting, Redaction & AES-256, Snapshot Undo/Redo toàn cục và kho 43 phông chữ hành chính + hiện đại + thư pháp Việt hóa.

## Tải bộ cài đặt Windows (RinPDF Pro)
Vào mục **[Releases](https://github.com/RinPT95/RinReadPDF-Pro/releases)** ở cột bên phải → chọn phiên bản mới nhất **`v5.2.0`** → tải **`Setup_RinPDF_Pro_v5.2.0.exe`** hoặc **`RinPDF_Pro_v5.2.0_SetupPackage_Win64.zip`**.

## Tự biên dịch & Đẩy bản cập nhật mới lên GitHub (1-Click)
- Chạy thử ngay (tự kiểm thử + mở app): nháy đúp `CHAY_THU_RINPDF_1CLICK.bat`
- Tạo bộ cài đặt Windows `Setup_RinPDF_Pro_v5.2.0.exe`: nháy đúp `BUILD_SETUP_1CLICK.bat`
- Tạo bản chạy 1 file độc lập `dist\RinPDF.exe`: nháy đúp `BUILD_PORTABLE_EXE.bat`
- Đẩy lên GitHub (`RinPT95/RinReadPDF-Pro`) & phát hành tự động cho Auto-Update: nháy đúp `PUSH_TO_GITHUB_1CLICK.bat`

---
**Tác giả:** Copyright © Tiến Phạm — Ban Quản lý dự án đầu tư xây dựng công trình Nông nghiệp TP. Đồng Nai  
**Facebook:** https://www.facebook.com/rinnpham.81/  
**GitHub:** https://github.com/RinPT95/RinReadPDF-Pro  
**Ủng hộ Cafe:** MB Bank — STK `6696669669` (Tiến Phạm)
