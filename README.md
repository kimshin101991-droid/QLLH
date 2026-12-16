# Auto Ghép Giáo Án Tuần (1-Click)

Ứng dụng tự động ghép các file giáo án môn học (`.docx`) vào một file giáo án tuần hoàn chỉnh theo **định dạng mẫu của Tuần 1** và **thứ tự Thứ Hai → Thứ Sáu của bảng Lịch báo giảng Tuần N**.

## Cách sử dụng nhanh nhất (1-Click)

1. **Chạy trực tiếp file `.exe` độc lập (không cần cài Python):**
   - Nhấp đúp file **`AutoGhepGiaoAnTuan.exe`** (trong thư mục dự án hoặc `dist/AutoGhepGiaoAnTuan.exe`).
   - Ứng dụng tự động nhận diện Tuần 1 mẫu, Lịch báo giảng Tuần N và các file môn học -> bấm **⚡ TẠO GIÁO ÁN TUẦN (1 CLICK)** -> xem bảng kiểm tra Thứ Hai → Thứ Sáu và mở ngay file Word hoàn chỉnh.
2. **Mở giao diện Web 1-Click (tùy chọn):**
   - Nhấp đúp file `Chay_Auto_Ghep_Giao_An.bat` (mở trình duyệt tại `http://127.0.0.1:5055`).
3. **Chạy thẳng 1-Click cho Tuần 2 (không cần giao diện):**
   - Nhấp đúp `Tao_Tuan_2_1Click.bat` để xuất ngay file `C:\Users\kimsh\Documents\TUAN 2 - 2026-2027 (Hoan Chinh).docx`.
4. **Đóng gói lại `.exe` khi chỉnh sửa code:**
   - Nhấp đúp `build_exe.bat`.

## Tính năng chính
- Tự động đọc bảng **Lịch báo giảng** từ trên xuống dưới (Thứ Hai → Thứ Sáu, Sáng → Chiều).
- Tự động tách từng tiết trong các file môn học (`HĐTN`, `Tiếng Việt`, `Toán`, `Lịch sử - Địa lí`, `Khoa học`, `Đạo đức`).
- Khớp thông minh từng tiết trên Lịch báo giảng với đúng tiết bài học (kể cả khi thứ tự tiết trong tuần thay đổi như Tiếng Việt `Bài 4 Đọc Tiết 1-2` dạy vào Thứ Tư trước `Bài 3 Viết Tiết 3` dạy vào Thứ Năm), tự động gộp bài 2 tiết liên tiếp để không bị lặp và giữ nguyên **100% bảng biểu, định dạng chữ, màu sắc, hình ảnh nhúng**.
- Tự động giữ chỗ cho các tiết `ISMART`, `BDĐP`, và các môn `GVBM` giống hệt Tuần 1; kèm Phụ lục Phiếu học tập (Khoa học) và bảng ký duyệt cuối tuần (`Giáo viên chủ nhiệm | Tổ trưởng | BGH`).
