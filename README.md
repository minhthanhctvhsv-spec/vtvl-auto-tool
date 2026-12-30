# VTVL Auto Tool v2.0.3 — Tự động hóa toàn trình xử lý hồ sơ kê khai VTVL trên Windows

Công cụ Windows độc lập (100% Excel cục bộ, **không cần Google Sheets**) tích hợp **3 chế độ hoạt động** trên cùng một giao diện:

1. **Chế độ 1 — Lấy & đổi TK/MK**:
   - Đọc/ghi trực tiếp file Excel cục bộ (`.xlsx`, hỗ trợ cả mẫu gọn mới `A:U` và file `VTVL_Sheet_Mau.xlsx` `A:AA` cũ).
   - Lấy MK tạm qua Chrome Quản trị Debug (`127.0.0.1:9222`), lưu an toàn trước khi đóng popup (*persist-before-close*), tự gom trùng `TK bí thư` theo xã để chỉ reset 1 lần.
   - Đổi MK **TK Bí thư (`pheduyet`)** qua trình duyệt **Web ẩn danh cô lập** và đổi MK **TK Nhập liệu (`kekhai`)** trên **Desktop App (`vtvl-desktop.exe`)** (tự đăng xuất ngay sau khi đổi xong từng tài khoản).
   - Tự xoay hậu tố `!, &, $, #` khi gặp lỗi *trùng 5 mật khẩu gần nhất* và **cập nhật trực tiếp mật khẩu thực tế vào file Excel** (đồng bộ cả `MK đơn vị` / `MK bí thư` lẫn `Bot_Applied_Password` / `BT_Bot_Applied_Password`, lan truyền đủ cho mọi dòng cùng xã).
   - Kèm 2 tiện ích phụ: **`Tự dò TK (F/K)`** và **`Lấy Mã cơ quan (/to-chuc)`**.
2. **Chế độ 2 — Nhập liệu**:
   - Tự động hóa tuần tự 10 bước (hoặc chế độ Desktop-only 2 dòng khi bỏ tích *Dùng TK Bí thư*): kiểm tra đầu vào → trả hồ sơ trên Web → đăng nhập & đồng bộ Desktop App → xóa dữ liệu cũ theo thứ tự ngược 11 biểu → nạp Excel & kết chuyển → kiểm tra dữ liệu → giao nộp ghi biên nhận → phê duyệt trên Web → đóng gói độc lập 2 nhóm (`HĐND + UBND xã` và `Đảng ủy + MTTQ xã`).
   - Hỗ trợ chạy lại tối đa 3 lần khi lỗi rồi chuyển đơn vị kế tiếp, chạy đơn vị đang chọn (kèm chọn bước chạy tiếp), xóa khỏi hàng đợi, quét thêm thư mục mới trong khi đang chạy.
3. **Chế độ 3 — Toàn trình**:
   - Chạy liền mạch 3 pha: **Pha 1–2 (Lấy & đổi TK/MK)** → **Tự đối soát & ghép thư mục Excel kê khai lộn xộn theo Mã hồ sơ (`CP-...`, `QH-...`, `MT-...`, `Đ-...`) vào `DU_LIEU/`** → **Pha 3 (Nhập liệu tuần tự)**.
   - Xuất báo cáo đối soát chi tiết (*Khớp / Thiếu file / Trùng ≥2 file / Thiếu Mã-TK-MK / File dư*) tại `BAO_CAO/doi_soat_ghep_file.xlsx`, không bao giờ chọn bừa khi trùng file.

## An toàn & Bảo mật

- Toàn bộ mật khẩu được che (`***REDACTED***` / `<SET len=N>`) trong log và xóa sạch clipboard ngay sau khi dùng.
- Tự tạo bản sao lưu `*_backup_*.xlsx` trước khi ghi và ép định dạng text `@` (`data_type='s'`) để mật khẩu bắt đầu bằng `=`, `+`, `-` không biến thành công thức Excel.
- Có nút **Cập nhật phần mềm** tự tải bản vá mới từ GitHub Releases, giữ nguyên 100% `DU_LIEU/`, `BAO_CAO/`, `config.json` và `.chrome-debug-profile/`.

## Chạy từ mã nguồn

```powershell
.venv\Scripts\python.exe main.py
```

Hoặc bấm đúp `VTVL_Auto_Tool.exe` trong gói Portable phát hành tại GitHub Releases.
