# VTVL Auto Tool v2.3.1 — Tự động hóa toàn trình xử lý hồ sơ kê khai VTVL trên Windows

Công cụ Windows độc lập (100% Excel cục bộ, **không cần Google Sheets**) tích hợp **3 chế độ hoạt động** trên cùng một giao diện:

1. **Chế độ 1 — Lấy & đổi TK/MK**:
   - Đọc/ghi trực tiếp file Excel cục bộ (`.xlsx`, hỗ trợ cả mẫu gọn mới `A:U` và file `VTVL_Sheet_Mau.xlsx` `A:AA` cũ).
   - Lấy MK tạm qua Chrome Quản trị Debug (`127.0.0.1:9222`), lưu an toàn trước khi đóng popup (*persist-before-close*), tự gom trùng `TK bí thư` theo xã để chỉ reset 1 lần.
   - Đổi MK **TK Bí thư (`pheduyet`)** qua trình duyệt **Web ẩn danh cô lập** và đổi MK **TK Nhập liệu (`kekhai`)** trên **Desktop App (`vtvl-desktop.exe`)** (tự đăng xuất ngay sau khi đổi xong từng tài khoản).
   - Tự xoay hậu tố `!, &, $, #` khi gặp lỗi *trùng 5 mật khẩu gần nhất* và **cập nhật trực tiếp mật khẩu thực tế vào file Excel** (đồng bộ cả `MK đơn vị` / `MK bí thư` lẫn `Bot_Applied_Password` / `BT_Bot_Applied_Password`, lan truyền đủ cho mọi dòng cùng xã).
   - Kèm 2 tiện ích phụ: **`Tự dò TK (F/K)`** và **`Lấy Mã cơ quan (/to-chuc)`**.
2. **Chế độ 2 — Nhập liệu** (hỗ trợ **2 cấp** và **3 cấp**, chọn trực tiếp **2 nguồn đầu vào**):
   - **Nguồn `Thư mục DU_LIEU chuẩn`**: đọc các thư mục con gồm 1 `thong_tin.txt` + 1 file `.xlsx` kê khai.
   - **Nguồn `Excel TK/MK + Thư mục file kê khai`**: chọn trực tiếp **File Excel TK/MK** (đã có mật khẩu) + **Thư mục chứa các file kê khai lộn xộn** (kèm 1 dòng `TK Bí thư Cấp trên` nếu chạy 3 cấp) → bấm **`① Ghép & Kiểm tra`** để tự ghép vào thư mục ghép tạm `DU_LIEU_GHEP` (tách biệt với `DU_LIEU` gốc) và nạp thẳng hàng đợi Nhập liệu (**không chạy bước Lấy/Đổi mật khẩu**).
   - **Loại 2 cấp (`1 Bí thư` — mặc định)**: `thong_tin.txt` gồm **3 dòng** (`TK_bi_thu | MK`, `TK_nhap_lieu | MK`, `Ma_don_vi`). Chạy tuần tự 10 bước: kiểm tra đầu vào → trả hồ sơ trên Web → đăng nhập & đồng bộ Desktop App → xóa dữ liệu cũ theo thứ tự ngược 11 biểu → nạp Excel & kết chuyển → kiểm tra dữ liệu → giao nộp ghi biên nhận → phê duyệt trên Web → đóng gói độc lập 2 nhóm (`HĐND + UBND xã` và `Đảng ủy + MTTQ xã`).
   - **Loại 3 cấp (`2 Bí thư`)**: `thong_tin.txt` gồm **4 dòng** (`TK_bi_thu_cap_tren | MK`, `TK_bi_thu_cap_duoi | MK`, `TK_nhap_lieu | MK`, `Ma_don_vi`). Thêm **Bước 2A** đăng nhập TK Bí thư Cấp trên (Tỉnh) để trả hồ sơ/gói xuống cấp dưới (tự đóng trình duyệt cô lập phiên trước khi vào Bước 2B), sau đó chạy y hệt quy trình rút gọn 2 cấp ở TK Bí thư Cấp dưới và kết thúc sau Bước 10 (duyệt & đóng gói gửi lên cấp trên).
   - Hỗ trợ **`⚡ Tối ưu tốc độ`** (chạy dây chuyền **3 làn song song**: Chrome A trả trước tối đa 1 đơn vị `N+1` ẩn `1920×1080` + App Desktop nhập liệu liên tục + Chrome B duyệt & đóng gói ẩn `1920×1080`, tự khóa chống trùng nếu 2 đơn vị cùng 1 TK Bí thư), chạy lại tối đa 3 lần khi lỗi rồi chuyển đơn vị kế tiếp, chạy đơn vị đang chọn (kèm chọn bước chạy tiếp), xóa khỏi hàng đợi, quét thêm thư mục mới trong khi đang chạy.
3. **Chế độ 3 — Toàn trình**:
   - Chạy liền mạch 3 pha: **Pha 1–2 (Lấy & đổi TK/MK)** → **Tự đối soát & ghép thư mục Excel kê khai lộn xộn theo Mã hồ sơ (`CP-...`, `QH-...`, `MT-...`, `Đ-...`) vào `DU_LIEU/`** → **Pha 3 (Nhập liệu tuần tự)**.
   - Xuất báo cáo đối soát chi tiết (*Khớp / Thiếu file / Trùng ≥2 file / Thiếu Mã-TK-MK / File dư*) tại `BAO_CAO/doi_soat_ghep_file.xlsx`, không bao giờ chọn bừa khi trùng file.

## An toàn & Bảo mật

- Toàn bộ mật khẩu được che (`***REDACTED***` / `<SET len=N>`) trong log và xóa sạch clipboard ngay sau khi dùng.
- Tự tạo bản sao lưu `*_backup_*.xlsx` trước khi ghi và ép định dạng text `@` (`data_type='s'`) để mật khẩu bắt đầu bằng `=`, `+`, `-` không biến thành công thức Excel.
- Có nút **Cập nhật** tự kiểm tra & tải bản mới từ GitHub Releases: **chặn cập nhật khi đang có tiến trình chạy**, sau khi tải xong sẽ **tự động đóng phần mềm**, chờ tiến trình cũ tắt hoàn toàn mới cài bản mới rồi **tự khởi động mở lại phiên bản mới** (giữ nguyên 100% `DU_LIEU/`, `BAO_CAO/`, `config.json` và `.chrome-debug-profile/`).

## Chạy từ mã nguồn

```powershell
.venv\Scripts\python.exe main.py
```

Hoặc bấm đúp `VTVL_Auto_Tool.exe` trong gói Portable phát hành tại GitHub Releases.
