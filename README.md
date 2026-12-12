# RinPDF Pro v5.4.0 — Không Gian Đọc, Chỉnh Sửa, Ký Số & Chuyển Đổi PDF Thế Hệ 2026 (100x Smooth)

Phần mềm xử lý PDF mã nguồn mở chạy cục bộ trên Windows 10/11 — thiết kế **2026 Dark-First Bento & Layered Glassmorphism**, Logo **RP 3D Glass Cyan–Ruby** tách nền chuẩn RGBA, hệ **16 Icon 3D Glass** nhẹ mượt, tự động đồng bộ Tiếng Việt (`Unicode NFC / NFD / VNI-Windows / TCVN3`) và **39 Động cơ lõi xử lý Realtime chạy ngầm** chống giật lag, chống crash.

*(Kho lưu trữ chính thức trên GitHub: **[github.com/RinPT95/RinPDF-Pro](https://github.com/RinPT95/RinPDF-Pro)**).*

## Điểm mới nổi bật — Phiên bản v5.4.0 Pro
- **Ghim Thanh Công Cụ Thông Minh (Không Che Khuất Trang) & Khung Chức Năng Gọn Góc Trên Trái:** Bấm nút **`📌 Ghim`** (`Ctrl+F1`) để cố định thanh công cụ phía trên — khung trang PDF bên dưới lập tức tự dịch xuống và co giãn vừa vặn để hiển thị trọn 100% nội dung không bị che khuất; khi bỏ ghim ở **`Cuộn`** và **`Hai trang`**, thanh công cụ thu gọn thành dải dọc bên trái và khi mở chức năng chỉ bật **khung chữ nhật gọn ở góc trên bên trái** (không kéo dài ngang màn hình).
- **3 Chế độ xem chuẩn xác (`Cuộn` mặc định · `Hai trang` tự zoom `130%` · `Bốn trang` thanh trên) & Nút `🏠 Trang chủ`:** Lược bỏ nút `Một trang` dư thừa; xuyên suốt **`Cuộn`** và **`Hai trang`** dùng thanh công cụ dọc bên trái (vừa trọn A4 ở `100%`, chế độ `Hai trang` luôn đúng 2 trang/hàng tự phóng `130%` kèm cột Trang thu nhỏ phải tự thu gọn), riêng **`Bốn trang`** và **`Trang chủ`** tự trở về thanh Ribbon phía trên; bổ sung nút **`🏠 Trang chủ`** mở nhanh tệp gần đây & tổng quan phần mềm, đồng bộ tên thẻ **`Công cụ`** (`Tools`) và **`Tác vụ`** (`Tasks`).
- **Khay Tiện Ích Góc Dưới Phải, Tự Quy Đổi `KB` → `MB` & Chuẩn Hóa Tên Tệp Khoảng Trống:** Chuyển cụm tiện ích (*Cập nhật phần mềm · Tìm lệnh `Ctrl+K` · Ngôn ngữ `VI | EN` · Khay tác vụ · Giới thiệu · Chủ đề · Cài đặt*) xuống góc dưới bên phải ngay bên trái nút **`🔑 AI Key`**; tự động quy đổi dung lượng từ `KB` sang **`MB`** / `GB` dễ nhận diện; mọi tệp tự động lưu / chuyển đổi / chỉnh sửa đều dùng khoảng trống `" "` thay cho dấu gạch dưới `_`.
- **Trình chiếu PDF toàn màn hình (`F5` / `Shift+F5`), Tự nắn thẳng trang Vector `0.05°`, Song ngữ `VI | EN` & In bản gốc:** Trình chiếu PDF toàn màn hình sắc nét; **Nắn thẳng trang** (`Auto Deskew`) tự cân bằng dòng chữ thẳng hàng không làm méo nội dung và giữ nguyên lớp chữ gốc; chuyển ngôn ngữ toàn hệ thống **Tiếng Việt (mặc định) ↔ English**; mặc định chỉ in nội dung gốc và rút gọn mục **Lịch sử cập nhật**.
- **39 Động Cơ Realtime Đa Nhiệm Chạy Ngầm (Ẩn Gọn Khỏi Bảng Cài Đặt) & Sửa Triệt Để `python311.dll`:** Bổ sung thêm **7 động cơ đa nhiệm thế hệ mới** (tổng cộng **39 động cơ** chạy ngầm hoàn toàn, ẩn khỏi bảng Cài đặt cho giao diện tinh gọn), nhúng đủ DLL VC++ Runtime vào `_internal\`, đồng bộ Logo dưới Taskbar/Tray, nén PDF chuẩn (`5%–10%` / `20%–30%` / `40%–60%`), tự dọn update cũ và hiệu ứng mở/tắt app phóng to · thu nhỏ mượt mà.

## Lịch sử các phiên bản trước (Tóm tắt gọn)
- **v5.3.0 Pro:** Thiết kế 2026 Dark-First Bento, Logo `RP` 3D Glass RGBA, 16 icon 3D, tự đồng bộ Tiếng Việt (`NFC/NFD/VNI/TCVN3`), Khay tác vụ nhanh và tăng tốc 100x.
- **v5.2.3 Pro:** Sửa lỗi `WinError 2` khi thư mục `OneDrive\Documents` bị ngắt kết nối; ổn định bộ đệm trang chống deadlock và thu hồi sạch tiến trình khi đóng ứng dụng.
- **v5.2.2 Pro:** Ký số PAdES/PKCS#7 chuẩn 3 tầng `/FRM` tương thích 100% Adobe Acrobat & Foxit; thêm trình xem chứng thư số trực tiếp và đồng bộ 5 kiểu nét vẽ hình học.
- **v5.2.1 Pro:** Tăng tốc chuyển đổi AI song song (`gemini-3.8-flash`), chế độ NotebookLM offline không cần API Key, xóa trang nhanh bằng nút thùng rác `🗑` và tự động cập nhật 1-Click từ GitHub.

## Tải bộ cài đặt Windows (RinPDF Pro)
Vào mục **[Releases](https://github.com/RinPT95/RinPDF-Pro/releases)** → chọn phiên bản mới nhất **`v5.4.0`** → tải **`Setup_RinPDF_Pro_v5.4.0.exe`** hoặc **`RinPDF_Pro_v5.4.0_SetupPackage_Win64.zip`**.

## Tự biên dịch & Đẩy bản cập nhật mới lên GitHub (1-Click)
- Chạy thử ngay (tự kiểm thử + mở app): nháy đúp `CHAY_THU_RINPDF_1CLICK.bat`
- Tạo bộ cài đặt Windows `Setup_RinPDF_Pro_v5.4.0.exe`: nháy đúp `BUILD_SETUP_1CLICK.bat`
- Tạo bản chạy 1 file độc lập `dist\RinPDF.exe`: nháy đúp `BUILD_PORTABLE_EXE.bat`
- Đẩy lên GitHub (`RinPT95/RinPDF-Pro`) & phát hành tự động cho Auto-Update: nháy đúp `PUSH_TO_GITHUB_1CLICK.bat`

---
**Tác giả:** Copyright © Tiến Phạm — Ban QLDAĐTXDCTNN - TP.ĐN  
**Facebook:** https://www.facebook.com/rinnpham.81/  
**GitHub:** https://github.com/RinPT95/RinPDF-Pro  
**Ủng hộ Cafe:** MB Bank — STK `6696669669` (Tiến Phạm)
