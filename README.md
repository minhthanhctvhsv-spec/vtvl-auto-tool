# VTVL Auto Tool — Tự động hóa xử lý hồ sơ kê khai VTVL trên Windows

Công cụ tự động hóa tuần tự 10 bước cho quy trình trả lại – đồng bộ – xóa dữ liệu cũ – nhập file Excel – kiểm tra – giao nộp – phê duyệt – đóng gói hồ sơ kê khai VTVL (tối ưu cho ~1.000 đơn vị, xử lý nghiêm ngặt **1 đơn vị tại một thời điểm**).

## 1. Cấu trúc thư mục đầu vào (`DU_LIEU/`)

```text
DU_LIEU/
├── DON_VI_001/
│   ├── thong_tin.txt          # ĐÚNG 1 file .txt gồm ĐÚNG 3 dòng:
│   │                          #   Dòng 1: TK_bi_thu | MK_bi_thu
│   │                          #   Dòng 2: TK_nhap_lieu | MK_nhap_lieu
│   │                          #   Dòng 3: ma_don_vi (VD: CP-T01X09952.00.U003)
│   └── file_nhap_lieu.xlsx    # ĐÚNG 1 file .xlsx (không mở sẵn trong Excel)
└── DON_VI_002/
    └── ...
```

### Kiểm tra file Excel bắt buộc (đọc chỉ-xem, không bao giờ tự sửa Excel)
- Phải có đủ **10 sheet chính**: `1. A1_NhiemVu`, `6. C1_VTVL`, `2. A2_CongViec`, `3. B1_KhoiLuong`, `4. B2_CT_TacDong`, `7. C2_NangLuc`, `8. C3_NhuCau`, `9. D1_NhanLuc`, `DU_BAO_5_NAM`, `10. D2_PhuongAn`.
- Sheet `HUONG_DAN`, `DM`, `B2 tổng hợp` có thể có hoặc không.
- Tự đọc **Tên đơn vị** tại `1. A1_NhiemVu` cột `C` (từ `C3`) và **Kỳ kê khai** tại cột `E` (từ `E3`), đối chiếu với cấu hình kỳ theo đợt và mã đơn vị.
- Thiếu file, 0 hoặc >1 file `.xlsx`, có file khóa tạm `~$*.xlsx`, sai mã đơn vị hoặc trùng mã đơn vị giữa 2 thư mục -> **Dừng toàn bộ tool trước khi bắt đầu**.

## 2. Cách chạy Tool

1. Bấm đúp vào `run_tool.bat` (hoặc chạy `.venv\Scripts\python.exe main.py`).
2. Chọn đường dẫn `DU_LIEU`, `BAO_CAO`, kiểm tra `vtvl-desktop.exe`, nhập **Kỳ kê khai (theo đợt)** và **Lý do trả lại / Giải trình** (mặc định: `Đề nghị đơn vị rà soát, chỉnh sửa và kê khai lại hồ sơ.`).
3. Bấm **`1. Xem trước & Kiểm tra hàng đợi`** để quét kiểm tra toàn bộ đầu vào và xem trước danh sách.
4. (Khuyến nghị lần đầu) Bấm **`Kiểm tra kết nối Web & App`** để xác nhận Playwright mở được `https://kekhaivtvl.dcs.vn/` và Windows UIA kết nối được vào `vtvl-desktop.exe`.
5. Bấm **`2. Bắt đầu / Tiếp tục chạy`**.
6. Trong lúc tool đang chạy:
   - Có thể copy thêm thư mục con mới vào `DU_LIEU/`. Tool tự chờ thư mục ổn định (mặc định 8 giây) rồi kiểm tra và đưa vào cuối hàng đợi, hoặc bấm **`Quét bổ sung hàng đợi`**.
   - Bấm **`DỪNG KHẨN CẤP`** (hoặc phím tắt `Ctrl+Shift+Q`) bất kỳ lúc nào để dừng an toàn.

## 3. Quy tắc an toàn & Khôi phục sau lỗi

- **Bước 2 (đã trả từ trước):** Nếu hồ sơ đã ở trạng thái trả về đơn vị từ trước, tool đối chiếu mã đơn vị + tên đơn vị + phiên bản hồ sơ; khớp toàn bộ mới coi Bước 2 hoàn tất, nếu thiếu/mơ hồ sẽ dừng toàn bộ.
- **Bước 3 (Desktop App):** Giữ nguyên ứng dụng `vtvl-desktop.exe` mở liên tục giữa các đơn vị, chỉ đăng xuất/đăng nhập lại bên trong app; tự mở khóa nếu gặp màn khóa 15 phút.
- **Bước 5 (Xóa dữ liệu ngược phụ thuộc):** `D2 → Dự báo → D1 → C3 → C2 → B2 tổng hợp (bỏ qua nếu không có nút Xóa dòng) → B2 chi tiết → B1 → A2 → C1 → A1`.
- **Bước 10 (Đóng gói 2 nhóm độc lập cấp xã):**
  - `HĐND + UBND xã` → đóng gói gửi `Khối UBND tỉnh` ngay khi đủ 100% đơn vị nhóm này đã duyệt.
  - `Đảng ủy + MTTQ xã` → đóng gói gửi `Khối Đảng tỉnh` ngay khi đủ 100% đơn vị nhóm này đã duyệt.
- **Tiếp tục sau khi sửa lỗi:** Lưu trạng thái nguyên tử sau từng bước tại `BAO_CAO/trang_thai.json`. Lần chạy tiếp theo tự bỏ qua đơn vị đã hoàn thành và tiếp tục đúng bước bị lỗi (không chạy lại các bước đã xác nhận thành công).

## 4. Báo cáo đầu ra (`BAO_CAO/`)

```text
BAO_CAO/
├── ket_qua.xlsx            # Báo cáo Excel đầy đủ 19 cột trạng thái
├── trang_thai.json         # Trạng thái chi tiết từng bước để Resume
├── nhat_ky_chay.log        # Nhật ký vận hành chi tiết
├── anh_chup_man_hinh/      # Ảnh chụp Web & Desktop App tại thời điểm lỗi
└── loi/                    # Chi tiết lỗi JSON + TXT (gồm sheet/dòng/cột nếu lỗi Excel)
```

## 5. Tùy chỉnh Selector (nếu cổng Web nâng cấp giao diện)

Không cần sửa mã Python: tạo file `selectors_override.json` cùng thư mục `config.json` để ghi đè bất kỳ selector nào trong `src/selectors.py`.
