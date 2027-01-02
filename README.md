# VTVL Auto Tool v2.4.0 — Tự động hóa toàn trình xử lý hồ sơ kê khai VTVL trên Windows

Công cụ Windows độc lập (100% Excel cục bộ, **không cần Google Sheets**, **không cần AI đám mây**) với giao diện **Sidebar hồng pastel** gọn gàng, tích hợp **4 quy trình khép kín**:

0. **📦 0. Chuẩn hóa thô (100% Offline, không AI)**:
   - Nhận trực tiếp 1 hoặc nhiều file nén `.zip` (hỗ trợ cả ZIP lồng ZIP & đường dẫn dài `>260` ký tự của Windows `MAX_PATH`) và/hoặc thư mục thô bất kỳ (kể cả chứa `.docx`, `.pdf`, file phụ không chuẩn).
   - Lọc nghiêm ngặt theo cấu trúc **10 sheet VTVL bắt buộc** (chỉ đọc — không bao giờ làm hỏng file gốc), tách riêng file phụ sang thẻ *"File phụ đã loại"*.
   - Tự động đối chiếu mã hóa **SHA-256**: bản sao giống hệt tự gộp về 1; mã trùng nhưng khác nội dung báo **ĐỎ (`Trùng khác nội dung`)** và chặn xuất cho đến khi người dùng tick chọn đúng 1 bản.
   - Tự khôi phục dấu tiếng Việt chuẩn cho đủ **126 xã/phường TP Hà Nội** (Nghị quyết 1656/2025) và hỗ trợ tiếng Việt có dấu trên toàn quốc; cho sửa trực tiếp `Mã hồ sơ`, `Xã/phường`, `Đơn vị` ngay trên bảng.
   - Xuất nguyên bản từng byte (kiểm chứng lại SHA-256 từng file!) ra `EXCEL_KE_KHAI/` + `DS_TaiKhoan_Chuan.xlsx` và tự điền sẵn đường dẫn sang các bước sau.

1. **🔑 1. Đổi TK/MK**:
   - Đọc/ghi trực tiếp file Excel cục bộ (`.xlsx`, hỗ trợ cả mẫu gọn mới `A:U` và file `VTVL_Sheet_Mau.xlsx` `A:AA` cũ).
   - Lấy MK tạm qua Chrome Quản trị Debug (`127.0.0.1:9222`), lưu an toàn trước khi đóng popup (*persist-before-close*), đổi MK Bí thư qua Web ẩn danh cô lập và đổi MK Nhập liệu trên Desktop App (`vtvl-desktop.exe`).
   - **Mới ở v2.4.0**: Nút **`▷ Chạy dòng chọn`** (hỗ trợ chạy lại cả những dòng đã `SUCCESS` với hộp thoại chọn phạm vi: *Toàn bộ / Chỉ TK Bí thư / Chỉ TK Nhập liệu / Chỉ Đổi MK từ MK hiện có / Chỉ Tự dò TK*) và nút **`✕ Bỏ dòng chọn`** (bỏ tạm khỏi lượt chạy, không xóa file Excel gốc) cùng menu chuột phải đầy đủ.

2. **📋 2. Nhập liệu** (hỗ trợ **2 cấp**, **3 cấp**, 2 nguồn đầu vào & **`⚡ Tối ưu tốc độ`** 3 làn song song):
   - Chọn nguồn `📁 DU_LIEU` (thư mục con chuẩn `thong_tin.txt` 3/4 dòng + 1 `.xlsx`) hoặc `📊 Excel TK/MK` (ghép tự động vào thư mục tạm `DU_LIEU_GHEP`, tự lọc bỏ file Excel phụ trùng mã khi ghép).
   - **Mới ở v2.4.0**: Nút **`+ Thêm thủ công`** (và chuột phải **`✏ Sửa TK/MK thủ công`**) cho phép nhập trực tiếp Mã hồ sơ + TK/MK Bí thư + TK/MK Nhập liệu ngay trên giao diện — chọn file `.xlsx` hoặc để trống để tool tự quét đúng 1 file 10 biểu khớp mã, hỗ trợ đồng bộ ngược TK/MK vào file Excel tài khoản.
   - Hỗ trợ **`⚡ Tối ưu tốc độ`** (3 làn song song: Chrome A trả trước tối đa 1 đơn vị `N+1` || App Desktop nhập liệu liên tục || Chrome B duyệt & đóng gói, tự khóa chống trùng khi chung 1 TK Bí thư).

3. **🚀 3. Toàn trình**:
   - Chạy liền mạch **Pha 1–2 (Lấy & đổi TK/MK)** → **Pha 2.5 (Đối soát & ghép file)** → **Pha 3 (Nhập liệu, duyệt & đóng gói)**.

## Giao diện, An toàn & Cập nhật tự động (Chuẩn SSL Windows)

- **Giao diện Sidebar hồng pastel (v2.4.0)**: 1 thanh điều hướng trái gọn gàng, mọi cài đặt phụ đưa vào hộp thoại **`⚙ Cài đặt`** (2 thẻ), nhật ký trực tiếp có nút **`▾ Thu gọn / ▸ Mở rộng`**, nút **`■ DỪNG KHẨN CẤP`** ghim cố định góc trên phải.
- **Sửa dứt điểm lỗi SSL khi bấm `↻ Cập nhật` (v2.4.0)**: Đóng gói sẵn bộ chứng chỉ gốc chuẩn **`certifi/cacert.pem`** trong file `.exe`, kết hợp kho chứng chỉ `ROOT/CA` của Windows và cơ chế dự phòng **Windows WinHTTP/Schannel TLS 1.2** (luôn xác thực chứng chỉ nghiêm ngặt, tuyệt đối không tắt kiểm tra SSL).
- Toàn bộ mật khẩu được che (`***REDACTED***` / `<SET len=N>`) trong log và ép định dạng text `@` khi ghi Excel.

## Chạy từ mã nguồn

```powershell
.venv\Scripts\python.exe main.py
```

Hoặc bấm đúp `VTVL_Auto_Tool.exe` trong gói Portable phát hành tại GitHub Releases.
