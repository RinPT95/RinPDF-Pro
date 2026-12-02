# RinPDF Pro v5.2.1 — Bộ công cụ Đọc, Chỉnh Sửa, Ký Số & Chuyển Đổi PDF Tối Giản

Phần mềm xử lý PDF mã nguồn mở chạy cục bộ trên Windows 10/11 — giao diện **Minimalist Single-Row Ribbon** tối giản, hỗ trợ Sáng / Tối, Font `Inter` thanh mảnh, chạy cửa sổ Desktop độc lập (WebView2 Native) với Logo bo góc Đỏ – Xanh dương – Xám đen riêng biệt.

*(Kho lưu trữ chính thức trên GitHub: **[github.com/RinPT95/RinReadPDF-Pro](https://github.com/RinPT95/RinReadPDF-Pro)** — nâng cấp trực tiếp từ tên cũ `RinReadPDF-Pro` lên thương hiệu mới **RinPDF Pro**).*

## Điểm nổi bật phiên bản v5.2.1 Pro
- **Nâng cấp lên 30 Động cơ lõi xử lý Realtime (+8 động cơ tăng tốc chuyển đổi PDF chuyên dụng, v5.2.1):** HTTPS Keep-Alive Pool + Gzip (TLS 1.3), Hybrid Native Vector Bypass (0ms AI cho trang số hóa sạch), Parallel Multi-Core C-JPEG Rasterizer, Smart Whitespace ROI Cropper, SHA-256 AI Conversion LRU Cache (256-slot), Producer-Consumer Streaming Pipeline, Dynamic EWMA Batch & Concurrency Auto-Tuner và Zero-Copy Office + Fast JSON Auto-Repair.
- **Xóa trang bất kỳ bằng biểu tượng thùng rác `🗑` (v5.2.1):** Thêm nút thùng rác trực tiếp trên từng trang trong bảng *Trang thu nhỏ*, lưới *Sắp xếp & Quản lý trang* và chế độ *Xem nhiều trang* kèm hộp thoại nhập số/khoảng trang cần xóa (`1, 3, 5-7`), giữ nguyên hoàn tác `Ctrl+Z` và bảo toàn toàn bộ ghi chú của các trang còn lại.
- **Hoàn thiện tự kiểm thử `--selftest` & loại bỏ cảnh báo `fitz` deprecated (v5.2.1):** Sửa dứt điểm lỗi `AssertionError` ở bước tự kiểm thử hệ thống, hiển thị rõ số dòng khi có sự cố, tắt cảnh báo `fitz` cũ từ `pdf2docx` và tăng cường kiểm tra bảo mật 0 API Key khi đẩy lên GitHub.
- **Nhận diện chuẩn API Key ngay cả khi Google 503 cao tải & Tăng tốc 5x–10x Chuyển đổi PDF (v5.2.1):** Tự thử lại nhanh khi gặp HTTP 503, xác nhận & lưu Key + danh sách model sống tức thì ngay khi `/v1beta/models` trả về 200 OK; gộp xử lý đa trang theo lô (**3–4 trang / 1 lượt gọi AI**), chạy song song **3 luồng Free / 6 luồng Paid** với bộ điều tiết thích ứng **0 giây chờ cứng**, rút ngắn thời gian chuyển đổi PDF → Word / Excel / PowerPoint / NotebookLM từ hơn 1 phút xuống còn vài giây.
- **Loại bỏ Key tích hợp sẵn, sửa triệt để lỗi nhập Key mới & mặc định chạy mượt NotebookLM (v5.2.1):** Gỡ hoàn toàn API Key tích hợp sẵn (tự dọn Key cũ trong tệp cấu hình) để người dùng chủ động nhập tay & xóa sạch bất kỳ lúc nào bằng nút **🗑️ Xóa API Key**; lưu Key tức thì (<20ms) không chặn mạng, dò song song AI Studio + Vertex cho khóa `AQ.` có giới hạn thời gian chặt <= 14s (hết hẳn lỗi `Failed to fetch`); bật sẵn chế độ **📓 Gemini Notebook / NotebookLM** hoạt động bình thường cả khi chưa nhập Key (cục bộ + Tesseract) lẫn khi đã nhập Key cá nhân (`gemini-3.8-flash`).
- **Mặc định tuyệt đối Gemini 3.8 Flash & Chống lỗi 429 / NotebookLM (v5.2.1):** Khóa mặc định `gemini-3.8-flash` ngay khi mở phần mềm (tự di trú cấu hình cũ từng kẹt `gemini-4-hydrogen`/`gemini-4-carbon`), bỏ bước probe tốn quota trước chuyển đổi, bổ sung bộ điều tiết tốc độ Free Tier Pacer (1 luồng giãn cách chuẩn 12.5s giữ an toàn dưới trần 5 RPM, giữ 5 luồng cho Paid), đọc đầy đủ `retryDelay` và tối ưu hoàn toàn luồng **Gemini Notebook / NotebookLM**.
- **Dò & Đồng bộ Gemini API Key siêu tốc ~2 giây (v5.2.1):** Kết nối trực tiếp tới nguồn `https://aistudio.google.com/app/api-keys` và tự động nhận diện cả khóa Vertex AI Express (`AQ...`), lấy danh sách model thật từ tài khoản, kiểm thử song song đa luồng và đồng bộ chuẩn xác phiên bản Model vào toàn ứng dụng.
- **Tiến trình Realtime & tăng tốc 3x–5x Chuyển đổi PDF sang Word / Excel / PowerPoint (v5.2.1):** Chạy bất đồng bộ nền kèm thanh tiến trình %, số trang, đồng hồ thời gian thực, ước lượng thời gian còn lại (ETA), nút Hủy tức thì, 6 luồng AI song song và nén ảnh JPEG tối ưu.
- **Kiến trúc chống treo toàn diện (v5.2.1):** Khóa đọc-ghi song song (`RWLock`), máy chủ nội bộ chịu tải 128 kết nối, hộp thoại Mở/Lưu bản địa WebView2 (<50ms), chống chồng chéo polling và bộ đệm ảnh trình duyệt.
- **Sửa triệt để nạp & lưu Gemini API Key (v5.2.1):** Nhận và lưu bền vững mọi Gemini API Key của người dùng vào tệp cấu hình riêng ngay khi bấm Lưu (hết vòng lặp báo nhập lại Key khi chuyển PDF sang Word AI), bổ sung đóng gói `google.genai` vào PyInstaller và động cơ HTTPS REST dự phòng.
- **Khóa đơn thao tác & đơn hộp thoại toàn hệ thống (v5.2.1):** Mỗi lần chỉ mở tối đa 1 hộp thoại Mở/Lưu và chạy 1 thao tác công cụ duy nhất; mở lại tệp đã mở tự chuyển sang đúng tab hiện có.
- **Đặt tên tệp mới thông minh & Đổi tên nhanh `F2` (v5.2.1):** Tự đặt tên `Tài liệu mới.pdf`, `Tài liệu mới_1.pdf`, `Tài liệu mới_2.pdf`... và tự quay về `Tài liệu mới.pdf` ngay khi tệp cũ đã được đổi tên.
- **Thanh tiêu đề tối giản hơn (v5.2.1):** Gỡ bỏ 2 nút Logo Trang chủ & `+ Mở` trùng lặp ở đầu hàng (dùng trực tiếp trong menu `Tệp`).
- **Tự động Kiểm tra & Cập nhật Phần mềm 1-Click (GitHub Auto-Update):** Tự kiểm tra bản phát hành mới trên `RinPT95/RinReadPDF-Pro` khi khởi chạy, hiện nút **`Cập nhật vX.Y.Z`** ngay trên thanh tiêu đề (hoặc vào **Trợ giúp → Kiểm tra cập nhật phần mềm...** / nút 🔄), tự tải trực tiếp `Setup_RinPDF_Pro_vX.Y.Z.exe` có thanh tiến trình thời gian thực, tự chạy cài đặt nâng cấp và khởi động lại bản RinPDF Pro mới nhất.
- **Quy trình phát hành GitHub tự động (CI/CD động):** Chỉ cần nháy đúp `PUSH_TO_GITHUB_1CLICK.bat` và gõ số phiên bản mới (ví dụ `5.2.1`), kịch bản tự cập nhật version, đẩy code chồng lên `RinPT95/RinReadPDF-Pro`, gắn tag để GitHub Actions tự build `Setup_RinPDF_Pro_vX.Y.Z.exe` và phát hành ngay lên Releases cho các máy cũ tự nhận cập nhật.
- **Sửa triệt để các lỗi cốt lõi (v5.1.1 → v5.1.2):** Loại bỏ hoàn toàn lỗi treo cứng Self-Deadlock bộ đệm trang (`PAGE_CACHE_LOCK` + `DOC_IO_LOCK`), sửa triệt để lỗi mất trang khi Ký số điện tử (chuẩn hóa PDF 1.5+ XRef Stream + phân tích từ điển cân bằng `/Annots` & `/AcroForm` + hậu kiểm render), nâng cấp Ký tay có chế độ chọn vị trí 8 điểm góc trực quan và sửa dứt điểm lỗi tắt app không mở lại được.
- **Hộp thoại In PDF & Cài đặt máy in chuyên sâu:** Hỗ trợ A4/A3/A5/B4/B5/F4-Folio (`215×330mm`), Đóng sách gập đôi (Booklet), Kẻ viền, Lề & Chừa đóng gáy (Gutter mm), 150–600 DPI, chế độ Màu / Đen trắng / Eco tiết kiệm mực / Tăng tương phản scan.
- **Ký số USB Token dạng thẻ trực quan & Khóa phần cứng Win32 WinSCard + ATR:** Tuyệt đối không hiện chứng thư cũ/cache khi chưa cắm USB Token; tự nhận diện thiết bị VGCA, Viettel-CA, VNPT-CA, BkavCA, FPT-CA, MISA, CA2, SafeNet, Bit4ID trong 1–2 giây.
- **22 Động cơ lõi Realtime & 43 Phông chữ Tiếng Việt:** Prefetch đa luồng, bộ đệm `128-slot LRU`, OpenCV TELEA Inpainting, Redaction & AES-256, Snapshot Undo/Redo toàn cục và kho 43 phông chữ hành chính + hiện đại + thư pháp Việt hóa.

## Tải bộ cài đặt Windows (RinPDF Pro)
Vào mục **[Releases](https://github.com/RinPT95/RinReadPDF-Pro/releases)** ở cột bên phải → chọn phiên bản mới nhất **`v5.2.1`** → tải **`Setup_RinPDF_Pro_v5.2.1.exe`** hoặc **`RinPDF_Pro_v5.2.1_SetupPackage_Win64.zip`**.

## Tự biên dịch & Đẩy bản cập nhật mới lên GitHub (1-Click)
- Chạy thử ngay (tự kiểm thử + mở app): nháy đúp `CHAY_THU_RINPDF_1CLICK.bat`
- Tạo bộ cài đặt Windows `Setup_RinPDF_Pro_v5.2.1.exe`: nháy đúp `BUILD_SETUP_1CLICK.bat`
- Tạo bản chạy 1 file độc lập `dist\RinPDF.exe`: nháy đúp `BUILD_PORTABLE_EXE.bat`
- Đẩy lên GitHub (`RinPT95/RinReadPDF-Pro`) & phát hành tự động cho Auto-Update: nháy đúp `PUSH_TO_GITHUB_1CLICK.bat`

---
**Tác giả:** Copyright © Tiến Phạm — Ban Quản lý dự án đầu tư xây dựng công trình Nông nghiệp TP. Đồng Nai  
**Facebook:** https://www.facebook.com/rinnpham.81/  
**GitHub:** https://github.com/RinPT95/RinReadPDF-Pro  
**Ủng hộ Cafe:** MB Bank — STK `6696669669` (Tiến Phạm)
