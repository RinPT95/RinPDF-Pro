# RinPDF Pro v5.3.0 — Không Gian Đọc, Chỉnh Sửa, Ký Số & Chuyển Đổi PDF Thế Hệ 2026 (100x Smooth)

Phần mềm xử lý PDF mã nguồn mở chạy cục bộ trên Windows 10/11 — thiết kế **2026 Dark-First Bento & Layered Glassmorphism**, Logo **RP 3D Glass Cyan–Ruby** tách nền chuẩn RGBA, hệ **16 Icon 3D Glass** nhẹ mượt, tự động đồng bộ Tiếng Việt (`Unicode NFC / NFD / VNI-Windows / TCVN3`) và **32 Động cơ lõi xử lý Realtime** chống giật lag, chống crash.

*(Kho lưu trữ chính thức trên GitHub: **[github.com/RinPT95/RinReadPDF-Pro](https://github.com/RinPT95/RinReadPDF-Pro)**).*

## Điểm mới nổi bật — Phiên bản v5.3.0 Pro (2026 UI/UX & 100x Smoothness)
- **Thương hiệu `RinPDF` & Logo `RP` 3D Glass Cyan–Ruby mới:** Tách phông nền trắng và chữ dưới 100% chuẩn kênh Alpha RGBA bo góc squircle sắc nét trên mọi nền Sáng/Tối, đồng bộ toàn bộ Header, Bento Hub, Favicon, Taskbar `.ico` đa kích cỡ (`16px`–`256px`) và bộ cài Inno Setup; chữ **`RinPDF`** co giãn cân đối tuyệt đối ở mọi độ phân giải (`390px` → `2560px`) và mức thu phóng DPI (`50%` → `200%`).
- **Hệ giao diện 2026 Dark-First & 16 Icon 3D Glassmorphism:** Bảng màu 4 lớp chiều sâu Deep Charcoal (`#0B0E14`, `#131822`, `#1B2230`, `#242D3E`) đạt chuẩn tương phản **WCAG 2.1 AA**, viền bắt sáng `1px` tinh tế, hỗ trợ chuyển đổi `Tối / Sáng / Theo hệ thống`, `Reduced Motion` và 3 chế độ giấy đọc bảo vệ mắt (**Giấy trắng gốc / Giấy ấm / Đảo tối**) ngay trên **Thanh điều khiển nổi kính mờ (Floating Glass Control Bar)**.
- **Tự nhận diện & Đồng bộ Tiếng Việt toàn diện:** Tự động phát hiện và chuẩn hóa về Unicode dựng sẵn (`NFC`) cho cả văn bản tổ hợp (`NFD`/Windows-1258), bảng mã cũ **VNI-Windows** và **TCVN3 (`.VnTime`/ABC)** xuyên suốt giao diện, tìm kiếm PDF, sửa chữ trực tiếp, dán Clipboard và xuất Word/Excel/Markdown.
- **3 Bề mặt đồng bộ chung Hàng đợi Batch Queue chạy nền:**
  1. **Không gian Bento Hub mở rộng:** Smart 3D Dropzone hỗ trợ chọn đích xử lý hàng loạt (`Mở đọc`, `→ Word`, `→ Excel`, `Nén PDF`, `AI OCR`), 8 thẻ Bento 3D, Sidebar thu gọn thành **Icon Rail `62px`** kèm thanh đo Engine/RAM thực tế và Banner AI tự nhận diện PDF Scan / bảng mã tiếng Việt.
  2. **System Tray Mini Bento Flyout (`/tray` & `--tray-flyout`):** Khay tác vụ nhanh nhỏ gọn với Mini Dropzone, giám sát tiến độ nền `Tạm dừng / Tiếp tục / Hủy` và 4 ô thao tác 1 chạm.
  3. **Custom Frameless Glass Context Menu:** Menu chuột phải kính mờ bo góc `12px` có thuật toán tự lật chống tràn viền màn hình, submenu ngang `Chuyển đổi nhanh ▸`, điều hướng bàn phím đầy đủ và khóa an toàn trước khi thoát.
- **Tăng tốc mượt 100x — Chống giật lag & Chống crash:** Hủy truy vấn trang thừa tức thì bằng `AbortController`, giải mã ảnh ngoài luồng chính (`img.decode()`), ảo hóa lưới trang lớn bằng `IntersectionObserver`, điều tiết vẽ Canvas theo nhịp màn hình (`requestAnimationFrame`), giới hạn bộ đệm trang `96 MB` RAM và tự động tạo thư mục lưu dự phòng an toàn khi `OneDrive\Documents` bị ngắt kết nối.
- **Tối ưu mục `Cập nhật phần mềm` & Lịch sử cập nhật ngắn gọn:** Thống nhất nhãn **`Cập nhật phần mềm`** ngắn gọn và rút gọn lịch sử phiên bản súc tích, dễ quét mắt trong 3 giây.

## Lịch sử các phiên bản trước (Tóm tắt gọn)
- **v5.2.3 Pro:** Sửa lỗi `WinError 2` khi thư mục `OneDrive\Documents` bị ngắt kết nối; ổn định bộ đệm trang chống deadlock và thu hồi sạch tiến trình khi đóng ứng dụng.
- **v5.2.2 Pro:** Ký số PAdES/PKCS#7 chuẩn 3 tầng `/FRM` tương thích 100% Adobe Acrobat & Foxit; thêm trình xem chứng thư số trực tiếp và đồng bộ 5 kiểu nét vẽ hình học.
- **v5.2.1 Pro:** Tăng tốc chuyển đổi AI song song (`gemini-3.8-flash`), chế độ NotebookLM offline không cần API Key, xóa trang nhanh bằng nút thùng rác `🗑` và tự động cập nhật 1-Click từ GitHub.
- **v5.1.0 Pro:** Hộp thoại in Booklet/F4 `600 DPI`, quét USB Token phần cứng WinSCard + ATR, sửa chữ PDF trực tiếp kèm kiểm tra chính tả và 43 phông chữ Tiếng Việt.

## Tải bộ cài đặt Windows (RinPDF Pro)
Vào mục **[Releases](https://github.com/RinPT95/RinReadPDF-Pro/releases)** → chọn phiên bản mới nhất **`v5.3.0`** → tải **`Setup_RinPDF_Pro_v5.3.0.exe`** hoặc **`RinPDF_Pro_v5.3.0_SetupPackage_Win64.zip`**.

## Tự biên dịch & Đẩy bản cập nhật mới lên GitHub (1-Click)
- Chạy thử ngay (tự kiểm thử + mở app): nháy đúp `CHAY_THU_RINPDF_1CLICK.bat`
- Tạo bộ cài đặt Windows `Setup_RinPDF_Pro_v5.3.0.exe`: nháy đúp `BUILD_SETUP_1CLICK.bat`
- Tạo bản chạy 1 file độc lập `dist\RinPDF.exe`: nháy đúp `BUILD_PORTABLE_EXE.bat`
- Đẩy lên GitHub (`RinPT95/RinReadPDF-Pro`) & phát hành tự động cho Auto-Update: nháy đúp `PUSH_TO_GITHUB_1CLICK.bat`

---
**Tác giả:** Copyright © Tiến Phạm — Ban Quản lý dự án đầu tư xây dựng công trình Nông nghiệp TP. Đồng Nai  
**Facebook:** https://www.facebook.com/rinnpham.81/  
**GitHub:** https://github.com/RinPT95/RinReadPDF-Pro  
**Ủng hộ Cafe:** MB Bank — STK `6696669669` (Tiến Phạm)
