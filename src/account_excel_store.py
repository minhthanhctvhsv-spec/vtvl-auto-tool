"""100% local Excel (.xlsx) account store & template generator for VTVL Auto Tool v2.0.0.

Key guarantees:
  - Zero Google Sheets / Service Account dependency.
  - Supports BOTH the compact clean template (A:U, no empty filler columns) AND legacy
    SNV_VTVL Mau_Chuan files (A:AA) seamlessly via dynamic Vietnamese header resolution.
  - Atomic saves (.tmp + os.replace) with clear Vietnamese PermissionError if Excel is open.
  - Automatic one-time timestamped backup before first modification.
  - Formula-injection protection: sets number_format='@', assigns value, then forces
    data_type='s' on every code, username, and password cell.
  - PA1 applied-password sync: when a password change succeeds (even with reuse suffix
    '!', '&', '$', '#'), updates BOTH Applied_Password (R/Y or L/P) AND the live
    password column (MK đơn vị / MK bí thư) directly in Excel — propagating pheduyet
    passwords & status across ALL rows sharing that TK bí thư!
"""
from __future__ import annotations

import logging
import os
import re
import shutil
import unicodedata
from datetime import datetime, timedelta, timezone
from pathlib import Path
from typing import Any, Dict, List, Optional, Sequence, Tuple

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

from .account_models import (
    AccountProcessStatus,
    AccountResolveResult,
    AccountRow,
    PasswordChangeAccount,
    PasswordChangeResult,
    TempPwdOutcome,
    TempPwdTarget,
)
from .logger_setup import mask_password_summary

# Closed-syllable-safe Vietnamese tone normalization (never corrupts 'hoàng' -> 'hòang')
_VN_TONE_RULES: Tuple[Tuple[re.Pattern[str], str], ...] = (
    (re.compile(r"oà(?!\w)"), "òa"),
    (re.compile(r"oá(?!\w)"), "óa"),
    (re.compile(r"oả(?!\w)"), "ỏa"),
    (re.compile(r"oã(?!\w)"), "õa"),
    (re.compile(r"oạ(?!\w)"), "ọa"),
    (re.compile(r"oè(?!\w)"), "òe"),
    (re.compile(r"oé(?!\w)"), "óe"),
    (re.compile(r"oẻ(?!\w)"), "ỏe"),
    (re.compile(r"oẽ(?!\w)"), "õe"),
    (re.compile(r"oẹ(?!\w)"), "ọe"),
    (re.compile(r"uỳ(?!\w)"), "ùy"),
    (re.compile(r"uý(?!\w)"), "úy"),
    (re.compile(r"uỷ(?!\w)"), "ủy"),
    (re.compile(r"uỹ(?!\w)"), "ũy"),
    (re.compile(r"uỵ(?!\w)"), "ụy"),
)


def _norm_header(value: Any) -> str:
    text = unicodedata.normalize("NFC", str(value or "")).casefold()
    text = text.replace("–", "-").replace("—", "-")
    text = " ".join(text.split()).strip()
    for pat, repl in _VN_TONE_RULES:
        text = pat.sub(repl, text)
    return text


def _cell_str(value: Any) -> str:
    if value is None:
        return ""
    return str(value).strip()


def now_vn_timestamp(tz_offset_hours: int = 7) -> str:
    tz = timezone(timedelta(hours=tz_offset_hours))
    return datetime.now(tz).strftime("%Y-%m-%d %H:%M:%S")


# Canonical column keys & accepted header aliases
HEADER_ALIASES: Dict[str, Tuple[str, ...]] = {
    "stt": ("stt",),
    "ward": ("xã, phường", "xã/phường", "xã phường", "xa, phuong", "xa/phuong", "địa bàn", "ward"),
    "unit_name": ("đơn vị", "tên đơn vị", "don vi", "ten don vi", "cơ quan", "tên cơ quan", "unit_name"),
    "doc_code": ("mã hồ sơ", "mã đơn vị", "mã cơ quan", "ma ho so", "ma don vi", "ma co quan", "doc_code"),
    "file_name": ("tên file", "file excel", "ten file", "file_name"),
    "kekhai_username": (
        "tên tk đơn vị",
        "tk đơn vị",
        "tk nhập liệu",
        "tài khoản nhập liệu",
        "tài khoản đơn vị",
        "ten tk don vi",
        "username",
    ),
    "kekhai_password": (
        "mk đơn vị",
        "mk nhập liệu",
        "mật khẩu đơn vị",
        "mật khẩu nhập liệu",
        "mk tạm đơn vị",
        "mk don vi",
    ),
    "pheduyet_username": (
        "tk bí thư",
        "tên tk bí thư",
        "tài khoản bí thư",
        "tk phê duyệt",
        "tk bi thu",
        "pheduyet_username",
    ),
    "pheduyet_password": (
        "mk bí thư",
        "mật khẩu bí thư",
        "mk phê duyệt",
        "mk tạm bí thư",
        "mk bi thu",
    ),
    "target_new_password": (
        "mật khẩu mới",
        "mk mới",
        "mk mục tiêu",
        "mat khau moi",
        "target_new_password",
    ),
    "bot_status": ("bot_status", "tt đổi mk đơn vị", "trạng thái đổi mk đơn vị"),
    "bot_applied_password": ("bot_applied_password", "mk đơn vị thực tế", "mk nhập liệu thực tế"),
    "bot_error_note": ("bot_error_note", "ghi chú đổi mk đơn vị"),
    "bot_timestamp": ("bot_timestamp", "thời gian đổi mk đơn vị"),
    "bt_bot_status": ("bt_bot_status", "tt đổi mk bí thư", "trạng thái đổi mk bí thư"),
    "bt_bot_applied_password": ("bt_bot_applied_password", "mk bí thư thực tế"),
    "bt_bot_error_note": ("bt_bot_error_note", "ghi chú đổi mk bí thư"),
    "bt_bot_timestamp": ("bt_bot_timestamp", "thời gian đổi mk bí thư"),
    "web_status": ("web_status", "tt web", "trạng thái web"),
    "web_note": ("web_note", "ghi chú web"),
    "web_timestamp": ("web_timestamp", "thời gian web"),
}

# Canonical compact template specification (A:U — zero empty filler columns!)
COMPACT_TEMPLATE_COLUMNS: Tuple[Tuple[str, str, int, str], ...] = (
    ("stt", "STT", 6, "input"),
    ("ward", "Xã, phường", 22, "input"),
    ("unit_name", "Đơn vị", 36, "input"),
    ("doc_code", "Mã hồ sơ", 26, "text"),
    ("file_name", "Tên file", 28, "input"),
    ("kekhai_username", "Tên tk đơn vị", 28, "text"),
    ("kekhai_password", "MK đơn vị", 22, "text"),
    ("pheduyet_username", "TK bí thư", 24, "text"),
    ("pheduyet_password", "MK bí thư", 22, "text"),
    ("target_new_password", "Mật khẩu mới", 22, "text"),
    ("bot_status", "Bot_Status", 18, "bot_dv"),
    ("bot_applied_password", "Bot_Applied_Password", 22, "bot_dv_text"),
    ("bot_error_note", "Bot_Error_Note", 34, "bot_dv"),
    ("bot_timestamp", "Bot_Timestamp", 20, "bot_dv"),
    ("bt_bot_status", "BT_Bot_Status", 18, "bot_bt"),
    ("bt_bot_applied_password", "BT_Bot_Applied_Password", 24, "bot_bt_text"),
    ("bt_bot_error_note", "BT_Bot_Error_Note", 34, "bot_bt"),
    ("bt_bot_timestamp", "BT_Bot_Timestamp", 20, "bot_bt"),
    ("web_status", "Web_Status", 18, "web"),
    ("web_note", "Web_Note", 36, "web"),
    ("web_timestamp", "Web_Timestamp", 20, "web"),
)

# Output columns auto-created if absent from a user's Excel
OUTPUT_COLUMN_DEFAULTS: Tuple[Tuple[str, str], ...] = (
    ("bot_status", "Bot_Status"),
    ("bot_applied_password", "Bot_Applied_Password"),
    ("bot_error_note", "Bot_Error_Note"),
    ("bot_timestamp", "Bot_Timestamp"),
    ("bt_bot_status", "BT_Bot_Status"),
    ("bt_bot_applied_password", "BT_Bot_Applied_Password"),
    ("bt_bot_error_note", "BT_Bot_Error_Note"),
    ("bt_bot_timestamp", "BT_Bot_Timestamp"),
    ("web_status", "Web_Status"),
    ("web_note", "Web_Note"),
    ("web_timestamp", "Web_Timestamp"),
)

# Legacy A:AA column positions for SNV_VTVL Mau_Chuan compatibility
LEGACY_AA_POSITIONS: Dict[str, int] = {
    "stt": 1,
    "ward": 2,
    "unit_name": 3,
    "doc_code": 4,
    "file_name": 5,
    "kekhai_username": 6,
    "kekhai_password": 7,
    "pheduyet_password": 8,
    "target_new_password": 9,
    "pheduyet_username": 11,
    "bot_status": 17,
    "bot_applied_password": 18,
    "bot_error_note": 19,
    "bot_timestamp": 20,
    "web_status": 21,
    "web_note": 22,
    "web_timestamp": 23,
    "bt_bot_status": 24,
    "bt_bot_applied_password": 25,
    "bt_bot_error_note": 26,
    "bt_bot_timestamp": 27,
}

TEXT_FIELD_KEYS = frozenset(
    {
        "doc_code",
        "kekhai_username",
        "kekhai_password",
        "pheduyet_username",
        "pheduyet_password",
        "target_new_password",
        "bot_applied_password",
        "bt_bot_applied_password",
    }
)

DONE_PASSWORD_STATUSES = frozenset(
    {
        AccountProcessStatus.SUCCESS.value,
        AccountProcessStatus.SKIPPED_NO_FORCE_CHANGE.value,
    }
)

RETRYABLE_PASSWORD_STATUSES = frozenset(
    {
        AccountProcessStatus.LOGIN_FAILED.value,
        AccountProcessStatus.CHANGE_FAILED.value,
        AccountProcessStatus.PASSWORD_EXHAUSTED.value,
        AccountProcessStatus.ERROR.value,
    }
)

RETRYABLE_TEMP_STATUSES = frozenset(
    {
        AccountProcessStatus.NOT_FOUND.value,
        AccountProcessStatus.AMBIGUOUS_MATCH.value,
        AccountProcessStatus.WEB_ERROR.value,
        AccountProcessStatus.EXCEL_WRITE_FAILED.value,
        AccountProcessStatus.ERROR.value,
    }
)

SKIP_TEMP_STATUSES = frozenset(
    {
        AccountProcessStatus.SKIPPED_INACTIVE.value,
        AccountProcessStatus.SKIPPED_PREFIX_MISMATCH.value,
    }
)


def _set_cell_safe(ws: Any, row: int, col: int, value: str, force_text: bool = False) -> None:
    """Write cell safely. Forces Excel text '@' + data_type='s' on password/code fields
    so passwords starting with '=', '+', '-' are NEVER turned into Excel formulas!
    """
    cell = ws.cell(row=row, column=col)
    if force_text:
        cell.number_format = "@"
    cell.value = value
    if force_text and value != "":
        cell.data_type = "s"


def create_account_template_xlsx(dest_path: str | Path, format_rows: int = 500) -> Path:
    """Create a clean, compact local Excel template (Mau_Chuan A:U + Huong_Dan).

    Zero empty filler columns, pre-formatted as text '@' on all code/username/password columns.
    """
    dest = Path(dest_path).resolve()
    dest.parent.mkdir(parents=True, exist_ok=True)

    wb = Workbook()
    ws = wb.active
    ws.title = "Mau_Chuan"

    # Row 1: Title banner
    last_col_letter = get_column_letter(len(COMPACT_TEMPLATE_COLUMNS))
    ws.merge_cells(f"A1:{last_col_letter}1")
    banner = ws["A1"]
    banner.value = (
        "VTVL AUTO TOOL v2.0 — DANH SÁCH TÀI KHOẢN & ĐỔI MẬT KHẨU "
        "(Nhập dữ liệu từ hàng 3 | Hỗ trợ cả file mẫu A:AA cũ)"
    )
    banner.font = Font(name="Calibri", size=12, bold=True, color="FFFFFF")
    banner.fill = PatternFill(start_color="1E3A8A", end_color="1E3A8A", fill_type="solid")
    banner.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[1].height = 28

    # Row 2: Styled headers
    thin_side = Side(style="thin", color="CBD5E1")
    border = Border(left=thin_side, right=thin_side, top=thin_side, bottom=thin_side)
    fills = {
        "input": PatternFill(start_color="DBEAFE", end_color="DBEAFE", fill_type="solid"),
        "text": PatternFill(start_color="FEF3C7", end_color="FEF3C7", fill_type="solid"),
        "bot_dv": PatternFill(start_color="D1FAE5", end_color="D1FAE5", fill_type="solid"),
        "bot_dv_text": PatternFill(start_color="A7F3D0", end_color="A7F3D0", fill_type="solid"),
        "bot_bt": PatternFill(start_color="EDE9FE", end_color="EDE9FE", fill_type="solid"),
        "bot_bt_text": PatternFill(start_color="DDD6FE", end_color="DDD6FE", fill_type="solid"),
        "web": PatternFill(start_color="E0F2FE", end_color="E0F2FE", fill_type="solid"),
    }
    header_font = Font(name="Calibri", size=11, bold=True, color="0F172A")
    ws.row_dimensions[2].height = 24

    text_col_indices: List[int] = []
    for col_idx, (key, title, width, style_key) in enumerate(COMPACT_TEMPLATE_COLUMNS, start=1):
        cell = ws.cell(row=2, column=col_idx, value=title)
        cell.font = header_font
        cell.fill = fills[style_key]
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = border
        ws.column_dimensions[get_column_letter(col_idx)].width = width
        if key in TEXT_FIELD_KEYS:
            text_col_indices.append(col_idx)

    # Pre-format rows 3..format_rows+2 as explicit text '@' on code/username/password columns
    for r in range(3, 3 + max(10, format_rows)):
        for c in text_col_indices:
            ws.cell(row=r, column=c).number_format = "@"

    ws.freeze_panes = "A3"
    ws.auto_filter.ref = f"A2:{last_col_letter}2"

    # Sheet 2: Vietnamese usage instructions
    ws_guide = wb.create_sheet(title="Huong_Dan")
    ws_guide.column_dimensions["A"].width = 24
    ws_guide.column_dimensions["B"].width = 86
    guide_rows = [
        ("HẠNG MỤC", "HƯỚNG DẪN SỬ DỤNG FILE EXCEL MẪU (VTVL AUTO TOOL v2.0)"),
        ("1. Nhập dữ liệu", "Nhập danh sách đơn vị từ HÀNG 3 trở xuống trên sheet 'Mau_Chuan'. KHÔNG sửa tiêu đề ở hàng 2."),
        ("2. Cột bắt buộc (đổi MK)", "Điền tối thiểu: B (Xã, phường), C (Đơn vị), D (Mã hồ sơ), F (Tên tk đơn vị), H (TK bí thư nếu dùng Web), J (Mật khẩu mới)."),
        ("3. Thiếu cột D / F / H?", "Chỉ cần điền B (Xã, phường) và C (Đơn vị), rồi bấm 'Tự dò TK (F/K)' hoặc 'Lấy Mã cơ quan (/to-chuc)' trên tool!"),
        ("4. Tự cập nhật MK thực tế", "Khi đổi MK xong (kể cả nhảy hậu tố !, &, $, # do trùng 5 MK gần nhất), tool TỰ CẬP NHẬT MK thực tế vào cả cột G (MK đơn vị) / I (MK bí thư) lẫn cột Bot_Applied_Password / BT_Bot_Applied_Password."),
        ("5. Nhiều đơn vị cùng xã", "Các đơn vị cùng 1 TK bí thư chỉ bị reset & đổi MK bí thư ĐÚNG 1 LẦN; MK bí thư mới tự lan truyền xuống tất cả các dòng cùng xã."),
        ("6. Tương thích file cũ", "Tool đọc theo TÊN CỘT nên vẫn mở và chạy bình thường với file VTVL_Sheet_Mau.xlsx (layout A:AA cũ)."),
        ("7. Lưu ý quan trọng", "ĐÓNG file Excel này trong Microsoft Excel trước khi bấm Chạy để tool ghi kết quả an toàn (tool luôn tự sao lưu 1 bản _backup trước khi sửa)."),
    ]
    for r_idx, (col_a, col_b) in enumerate(guide_rows, start=1):
        ca = ws_guide.cell(row=r_idx, column=1, value=col_a)
        cb = ws_guide.cell(row=r_idx, column=2, value=col_b)
        if r_idx == 1:
            ca.font = Font(bold=True, color="FFFFFF")
            cb.font = Font(bold=True, color="FFFFFF")
            ca.fill = PatternFill(start_color="1E3A8A", end_color="1E3A8A", fill_type="solid")
            cb.fill = PatternFill(start_color="1E3A8A", end_color="1E3A8A", fill_type="solid")
        else:
            ca.font = Font(bold=True)
            cb.alignment = Alignment(wrap_text=True)

    tmp_dest = dest.with_name(f".{dest.stem}.tmp.{os.getpid()}.xlsx")
    try:
        wb.save(tmp_dest)
        os.replace(tmp_dest, dest)
    finally:
        wb.close()
        if tmp_dest.exists():
            try:
                tmp_dest.unlink()
            except Exception:
                pass
    return dest


class AccountExcelStore:
    """Thread-safe local Excel (.xlsx) reader/writer supporting compact & legacy A:AA schemas."""

    def __init__(
        self,
        excel_path: str | Path,
        logger: Optional[logging.Logger] = None,
        create_backup: bool = True,
    ):
        self.excel_path = Path(excel_path).resolve()
        if not self.excel_path.exists():
            raise FileNotFoundError(f"Không tìm thấy file Excel tại: {self.excel_path}")
        if self.excel_path.suffix.lower() != ".xlsx":
            raise ValueError(f"Chỉ hỗ trợ file Excel định dạng .xlsx (đã chọn: {self.excel_path.name}).")
        self._logger = logger or logging.getLogger("vtvl_auto")
        self._create_backup = create_backup
        self.backup_path: Optional[Path] = None

    def list_sheet_names(self) -> List[str]:
        wb = load_workbook(self.excel_path, read_only=True, data_only=True)
        try:
            return list(wb.sheetnames)
        finally:
            wb.close()

    def resolve_sheet_name(self, requested_sheet: Optional[str] = None) -> str:
        tabs = self.list_sheet_names()
        if not tabs:
            raise ValueError(f"File Excel '{self.excel_path.name}' không có sheet nào.")
        explicit = (requested_sheet or "").strip()
        if explicit:
            if explicit not in tabs:
                raise ValueError(
                    f"Không tìm thấy sheet '{explicit}' trong '{self.excel_path.name}'. Các sheet hiện có: {tabs}"
                )
            return explicit
        if "Mau_Chuan" in tabs:
            return "Mau_Chuan"
        for t in tabs:
            if t.casefold() != "huong_dan":
                return t
        return tabs[0]

    def _ensure_backup(self) -> Optional[Path]:
        if not self._create_backup:
            return None
        if self.backup_path is not None and self.backup_path.exists():
            return self.backup_path
        ts = datetime.now().strftime("%Y%m%d_%H%M%S")
        backup = self.excel_path.with_name(f"{self.excel_path.stem}_backup_{ts}{self.excel_path.suffix}")
        shutil.copy2(self.excel_path, backup)
        self.backup_path = backup
        self._logger.info("Đã tạo bản sao lưu Excel an toàn: %s", backup.name)
        return backup

    def _save_workbook_atomic(self, wb: Any) -> None:
        tmp_path = self.excel_path.with_name(f".{self.excel_path.stem}.tmp.{os.getpid()}.xlsx")
        try:
            wb.save(tmp_path)
            os.replace(tmp_path, self.excel_path)
        except PermissionError as exc:
            if tmp_path.exists():
                try:
                    tmp_path.unlink()
                except Exception:
                    pass
            raise PermissionError(
                f"Không thể ghi file Excel '{self.excel_path.name}' vì file đang được mở trong Microsoft Excel. "
                "Hãy đóng file Excel rồi thử lại!"
            ) from exc
        except Exception:
            if tmp_path.exists():
                try:
                    tmp_path.unlink()
                except Exception:
                    pass
            raise

    @staticmethod
    def _detect_header_row_and_columns(ws: Any) -> Tuple[int, Dict[str, int], bool]:
        """Detect header row (row 2 preferred, fallback row 1) and map canonical field keys -> 1-based col index.
        Returns (header_row, col_map, is_legacy_aa).
        """
        max_col = max(ws.max_column or 0, 1)
        best_row = 2
        best_map: Dict[str, int] = {}

        for candidate_row in (2, 1):
            headers = [_norm_header(ws.cell(row=candidate_row, column=c).value) for c in range(1, max_col + 1)]
            found: Dict[str, int] = {}
            for key, aliases in HEADER_ALIASES.items():
                alias_norms = [_norm_header(a) for a in aliases]
                for idx, h in enumerate(headers, start=1):
                    if h and h in alias_norms:
                        found[key] = idx
                        break
            if len(found) > len(best_map):
                best_map = found
                best_row = candidate_row

        # Detect legacy A:AA layout: pheduyet_username at col K (11) or pheduyet_password at col H (8) & target at I (9)
        is_legacy_aa = (
            best_map.get("pheduyet_username") == 11
            or (best_map.get("pheduyet_password") == 8 and best_map.get("target_new_password") == 9)
        )

        # Fallback: if file has no recognizable headers at all, assume legacy A:AA if >= 11 cols else compact
        if not best_map:
            if max_col >= 11:
                best_map = dict(LEGACY_AA_POSITIONS)
                is_legacy_aa = True
            else:
                best_map = {k: i for i, (k, _, _, _) in enumerate(COMPACT_TEMPLATE_COLUMNS, start=1)}
                is_legacy_aa = False

        return best_row, best_map, is_legacy_aa

    def ensure_output_columns(self, sheet_name: Optional[str] = None, dry_run: bool = False) -> Tuple[str, int, Dict[str, int]]:
        """Ensure all required input & output columns exist; append missing output headers safely."""
        target_sheet = self.resolve_sheet_name(sheet_name)
        wb = load_workbook(self.excel_path, data_only=False)
        try:
            ws = wb[target_sheet]
            header_row, col_map, is_legacy_aa = self._detect_header_row_and_columns(ws)
            max_col = ws.max_column or 0
            to_add: List[Tuple[str, int, str]] = []

            next_free_col = max_col + 1
            for key, title in OUTPUT_COLUMN_DEFAULTS:
                if key in col_map:
                    continue
                if is_legacy_aa and key in LEGACY_AA_POSITIONS:
                    cand_col = LEGACY_AA_POSITIONS[key]
                    existing_h = _cell_str(ws.cell(row=header_row, column=cand_col).value)
                    if not existing_h:
                        col_map[key] = cand_col
                        to_add.append((key, cand_col, title))
                        next_free_col = max(next_free_col, cand_col + 1)
                        continue
                col_map[key] = next_free_col
                to_add.append((key, next_free_col, title))
                next_free_col += 1

            if to_add and not dry_run:
                self._ensure_backup()
                for _key, col_idx, title in to_add:
                    cell = ws.cell(row=header_row, column=col_idx, value=title)
                    cell.font = Font(bold=True)
                self._save_workbook_atomic(wb)

            return target_sheet, header_row, col_map
        finally:
            wb.close()

    def load_rows(self, sheet_name: Optional[str] = None) -> Tuple[str, List[AccountRow]]:
        """Read all non-empty data rows from the target worksheet."""
        target_sheet = self.resolve_sheet_name(sheet_name)
        wb_val = load_workbook(self.excel_path, read_only=True, data_only=True)
        wb_raw = load_workbook(self.excel_path, read_only=True, data_only=False)
        try:
            ws_val = wb_val[target_sheet]
            ws_raw = wb_raw[target_sheet]

            # Read first 2 rows to detect header row & column map
            # Note: read_only worksheet requires iter_rows for fast sequential reading
            val_rows = list(ws_val.iter_rows(values_only=True))
            raw_rows = list(ws_raw.iter_rows(values_only=True))

            # Merge cached value with non-formula raw value
            matrix: List[List[str]] = []
            max_r = max(len(val_rows), len(raw_rows))
            for r_i in range(max_r):
                v_row = val_rows[r_i] if r_i < len(val_rows) else ()
                r_row = raw_rows[r_i] if r_i < len(raw_rows) else ()
                cols = max(len(v_row), len(r_row))
                out_row: List[str] = []
                for c_i in range(cols):
                    v = v_row[c_i] if c_i < len(v_row) else None
                    if v is None and c_i < len(r_row):
                        raw = r_row[c_i]
                        if raw is not None and not (isinstance(raw, str) and raw.startswith("=")):
                            v = raw
                    out_row.append(_cell_str(v))
                matrix.append(out_row)

            # Resolve headers from row 2 or row 1
            best_header_row = 2
            best_map: Dict[str, int] = {}
            for cand_row in (2, 1):
                if len(matrix) < cand_row:
                    continue
                hdrs = [_norm_header(x) for x in matrix[cand_row - 1]]
                found: Dict[str, int] = {}
                for key, aliases in HEADER_ALIASES.items():
                    alias_norms = [_norm_header(a) for a in aliases]
                    for idx, h in enumerate(hdrs, start=1):
                        if h and h in alias_norms:
                            found[key] = idx
                            break
                if len(found) > len(best_map):
                    best_map = found
                    best_header_row = cand_row

            if not best_map:
                max_c = max((len(r) for r in matrix), default=0)
                if max_c >= 11:
                    best_map = dict(LEGACY_AA_POSITIONS)
                else:
                    best_map = {k: i for i, (k, _, _, _) in enumerate(COMPACT_TEMPLATE_COLUMNS, start=1)}

            data_start_row = best_header_row + 1
            rows: List[AccountRow] = []

            def _get(r_vals: List[str], key: str) -> str:
                col_idx = best_map.get(key)
                if not col_idx or col_idx - 1 >= len(r_vals):
                    return ""
                return r_vals[col_idx - 1]

            for r_idx in range(data_start_row, len(matrix) + 1):
                r_vals = matrix[r_idx - 1]
                ward = _get(r_vals, "ward")
                unit_name = _get(r_vals, "unit_name")
                doc_code = _get(r_vals, "doc_code")
                kekhai_u = _get(r_vals, "kekhai_username")
                pheduyet_u = _get(r_vals, "pheduyet_username")
                if not any((ward, unit_name, doc_code, kekhai_u, pheduyet_u)):
                    continue
                rows.append(
                    AccountRow(
                        row_index=r_idx,
                        sheet_name=target_sheet,
                        stt=_get(r_vals, "stt"),
                        ward=ward,
                        unit_name=unit_name,
                        doc_code=doc_code,
                        file_name=_get(r_vals, "file_name"),
                        kekhai_username=kekhai_u,
                        kekhai_password=_get(r_vals, "kekhai_password"),
                        pheduyet_username=pheduyet_u,
                        pheduyet_password=_get(r_vals, "pheduyet_password"),
                        target_new_password=_get(r_vals, "target_new_password"),
                        bot_status=_get(r_vals, "bot_status").upper(),
                        bot_applied_password=_get(r_vals, "bot_applied_password"),
                        bot_error_note=_get(r_vals, "bot_error_note"),
                        bot_timestamp=_get(r_vals, "bot_timestamp"),
                        bt_bot_status=_get(r_vals, "bt_bot_status").upper(),
                        bt_bot_applied_password=_get(r_vals, "bt_bot_applied_password"),
                        bt_bot_error_note=_get(r_vals, "bt_bot_error_note"),
                        bt_bot_timestamp=_get(r_vals, "bt_bot_timestamp"),
                        web_status=_get(r_vals, "web_status").upper(),
                        web_note=_get(r_vals, "web_note"),
                        web_timestamp=_get(r_vals, "web_timestamp"),
                    )
                )
            return target_sheet, rows
        finally:
            wb_val.close()
            wb_raw.close()

    @staticmethod
    def _ward_filter_matches(row_ward: str, filter_ward: Optional[str]) -> bool:
        fw = _norm_header(filter_ward)
        if not fw:
            return True
        return fw in _norm_header(row_ward)

    def fetch_temp_pwd_targets(
        self,
        sheet_name: Optional[str] = None,
        use_secretary: bool = True,
        retry_failed: bool = False,
        filter_ward: Optional[str] = None,
        force_reset_existing_pwd: bool = False,
    ) -> Tuple[str, List[TempPwdTarget]]:
        """Build deduplicated list of accounts that ACTUALLY need a temp password reset on /nguoi-dung.

        Fixes BOTH bugs from SNV_VTVL_Source_Handoff:
          1. Scans BOTH column F (kekhai) AND TK bí thư (pheduyet) on every row!
          2. Deduplicates pheduyet by username so each commune is reset ONLY ONCE and
             never re-resets an account that already completed password change or already has a password!
        """
        resolved_sheet, rows = self.load_rows(sheet_name)
        targets: List[TempPwdTarget] = []

        # 1. Secretary (pheduyet) accounts — deduplicated across all rows sharing the same username
        if use_secretary:
            bt_groups: Dict[str, List[AccountRow]] = {}
            for row in rows:
                if not row.pheduyet_username:
                    continue
                if not self._ward_filter_matches(row.ward, filter_ward):
                    continue
                bt_groups.setdefault(row.pheduyet_username.casefold(), []).append(row)

            for group in bt_groups.values():
                # Skip if already changed password successfully on ANY sibling row
                if any(r.bt_bot_status in DONE_PASSWORD_STATUSES for r in group):
                    continue
                # Skip if any sibling row already holds a non-empty pheduyet password (unless force)
                if not force_reset_existing_pwd and any(r.pheduyet_password for r in group):
                    continue
                if retry_failed:
                    if not any(r.web_status in RETRYABLE_TEMP_STATUSES or r.bt_bot_status in RETRYABLE_PASSWORD_STATUSES for r in group):
                        continue
                else:
                    if all(r.web_status in SKIP_TEMP_STATUSES for r in group):
                        continue
                    if all(r.web_status in RETRYABLE_TEMP_STATUSES for r in group) and any(r.web_status for r in group):
                        continue
                first = group[0]
                targets.append(
                    TempPwdTarget(
                        username=first.pheduyet_username,
                        account_type="pheduyet",
                        row_indices=[r.row_index for r in group],
                        ward=first.ward,
                        unit_name=first.unit_name,
                        sheet_name=resolved_sheet,
                    )
                )

        # 2. Data-entry (kekhai) accounts — one per row (deduped defensively if duplicate username exists)
        kk_groups: Dict[str, List[AccountRow]] = {}
        for row in rows:
            if not row.kekhai_username:
                continue
            if not self._ward_filter_matches(row.ward, filter_ward):
                continue
            kk_groups.setdefault(row.kekhai_username.casefold(), []).append(row)

        for group in kk_groups.values():
            if any(r.bot_status in DONE_PASSWORD_STATUSES for r in group):
                continue
            if not force_reset_existing_pwd and any(r.kekhai_password for r in group):
                continue
            if retry_failed:
                if not any(r.web_status in RETRYABLE_TEMP_STATUSES or r.bot_status in RETRYABLE_PASSWORD_STATUSES for r in group):
                    continue
            else:
                if all(r.web_status in SKIP_TEMP_STATUSES for r in group):
                    continue
                if all(r.web_status in RETRYABLE_TEMP_STATUSES for r in group) and any(r.web_status for r in group):
                    continue
            first = group[0]
            targets.append(
                TempPwdTarget(
                    username=first.kekhai_username,
                    account_type="kekhai",
                    row_indices=[r.row_index for r in group],
                    ward=first.ward,
                    unit_name=first.unit_name,
                    sheet_name=resolved_sheet,
                )
            )

        return resolved_sheet, targets

    def fetch_password_change_targets(
        self,
        account_type: str,
        sheet_name: Optional[str] = None,
        retry_failed: bool = False,
        filter_ward: Optional[str] = None,
    ) -> Tuple[str, List[PasswordChangeAccount]]:
        """Return accounts ready for password change ('pheduyet' deduplicated by commune; 'kekhai' per unit)."""
        acct = account_type.strip().lower()
        if acct not in ("pheduyet", "kekhai"):
            raise ValueError(f"Unsupported account_type: {account_type!r}")

        resolved_sheet, rows = self.load_rows(sheet_name)
        groups: Dict[str, List[AccountRow]] = {}
        for row in rows:
            u = row.pheduyet_username if acct == "pheduyet" else row.kekhai_username
            if not u:
                continue
            if not self._ward_filter_matches(row.ward, filter_ward):
                continue
            groups.setdefault(u.casefold(), []).append(row)

        result: List[PasswordChangeAccount] = []
        for group in groups.values():
            statuses = [r.bt_bot_status if acct == "pheduyet" else r.bot_status for r in group]
            if any(st in DONE_PASSWORD_STATUSES for st in statuses):
                continue

            if retry_failed:
                if not any(st in RETRYABLE_PASSWORD_STATUSES for st in statuses):
                    continue
            else:
                if all(st in RETRYABLE_PASSWORD_STATUSES for st in statuses) and any(statuses):
                    continue

            # Prefer sibling row with non-empty current password & target new password
            if acct == "pheduyet":
                with_pwd = [r for r in group if r.pheduyet_password]
                chosen = with_pwd[0] if with_pwd else group[0]
                cur_pwd = chosen.pheduyet_password
                cur_status = chosen.bt_bot_status
            else:
                with_pwd = [r for r in group if r.kekhai_password]
                chosen = with_pwd[0] if with_pwd else group[0]
                cur_pwd = chosen.kekhai_password
                cur_status = chosen.bot_status

            target_pwd = chosen.target_new_password or next((r.target_new_password for r in group if r.target_new_password), "")
            result.append(
                PasswordChangeAccount(
                    row_index=chosen.row_index,
                    row_indices=[r.row_index for r in group],
                    sheet_name=resolved_sheet,
                    username=chosen.pheduyet_username if acct == "pheduyet" else chosen.kekhai_username,
                    account_type=acct,
                    current_password=cur_pwd,
                    target_new_password=target_pwd,
                    ward=chosen.ward,
                    unit_name=chosen.unit_name,
                    existing_status=cur_status,
                )
            )
        return resolved_sheet, result

    def sync_existing_commune_passwords(self, sheet_name: Optional[str] = None, dry_run: bool = False) -> int:
        """Propagate already-completed commune pheduyet passwords & status down to any newly added sibling rows."""
        resolved_sheet, rows = self.load_rows(sheet_name)
        done_by_bt: Dict[str, AccountRow] = {}
        for r in rows:
            if r.pheduyet_username and r.bt_bot_status in DONE_PASSWORD_STATUSES and r.effective_pheduyet_password:
                done_by_bt.setdefault(r.pheduyet_username.casefold(), r)

        if not done_by_bt:
            return 0

        to_fill: List[Tuple[int, AccountRow]] = []
        for r in rows:
            if not r.pheduyet_username:
                continue
            src = done_by_bt.get(r.pheduyet_username.casefold())
            if src is None:
                continue
            if r.bt_bot_status not in DONE_PASSWORD_STATUSES or not r.pheduyet_password:
                to_fill.append((r.row_index, src))

        if not to_fill or dry_run:
            return len(to_fill)

        target_sheet, _header_row, col_map = self.ensure_output_columns(resolved_sheet, dry_run=False)
        self._ensure_backup()
        wb = load_workbook(self.excel_path, data_only=False)
        try:
            ws = wb[target_sheet]
            for row_idx, src in to_fill:
                pwd = src.effective_pheduyet_password
                if "pheduyet_password" in col_map and pwd:
                    _set_cell_safe(ws, row_idx, col_map["pheduyet_password"], pwd, force_text=True)
                if "bt_bot_status" in col_map:
                    _set_cell_safe(ws, row_idx, col_map["bt_bot_status"], src.bt_bot_status)
                if "bt_bot_applied_password" in col_map and pwd:
                    _set_cell_safe(ws, row_idx, col_map["bt_bot_applied_password"], pwd, force_text=True)
                if "bt_bot_error_note" in col_map:
                    _set_cell_safe(ws, row_idx, col_map["bt_bot_error_note"], "Đồng bộ MK bí thư cùng xã")
                if "bt_bot_timestamp" in col_map:
                    _set_cell_safe(ws, row_idx, col_map["bt_bot_timestamp"], src.bt_bot_timestamp or now_vn_timestamp())
            self._save_workbook_atomic(wb)
        finally:
            wb.close()
        self._logger.info("Đã đồng bộ MK bí thư cùng xã cho %d dòng mới thêm vào Excel.", len(to_fill))
        return len(to_fill)

    def write_temp_password_outcome(self, outcome: TempPwdOutcome, dry_run: bool = False) -> None:
        """Persist temp password atomically across ALL matching rows (CRITICAL: called BEFORE closing modal!)."""
        if dry_run:
            self._logger.info(
                "[DRY-RUN] Sẽ ghi MK tạm [%s] '%s' cho hàng %s: status=%s pwd=%s",
                outcome.account_type,
                outcome.username,
                outcome.row_indices,
                outcome.status.value,
                mask_password_summary(outcome.temp_password),
            )
            return

        target_sheet, _header_row, col_map = self.ensure_output_columns(outcome.sheet_name, dry_run=False)
        pwd_key = "pheduyet_password" if outcome.account_type == "pheduyet" else "kekhai_password"
        user_key = "pheduyet_username" if outcome.account_type == "pheduyet" else "kekhai_username"
        if pwd_key not in col_map:
            raise ValueError(f"Không tìm thấy cột mật khẩu '{pwd_key}' trên sheet '{target_sheet}'.")

        self._ensure_backup()
        wb = load_workbook(self.excel_path, data_only=False)
        try:
            ws = wb[target_sheet]
            # Include all rows matching username in the sheet (respecting dynamic header_row!)
            data_start = _header_row + 1
            target_rows = set(outcome.row_indices)
            if user_key in col_map and outcome.username:
                u_cf = outcome.username.strip().casefold()
                u_col = col_map[user_key]
                for r in range(data_start, (ws.max_row or 0) + 1):
                    if _cell_str(ws.cell(row=r, column=u_col).value).casefold() == u_cf:
                        target_rows.add(r)

            for r in sorted(target_rows):
                if outcome.status == AccountProcessStatus.SUCCESS and outcome.temp_password:
                    _set_cell_safe(ws, r, col_map[pwd_key], outcome.temp_password, force_text=True)
                if "web_status" in col_map:
                    existing_ws = _cell_str(ws.cell(row=r, column=col_map["web_status"]).value).upper()
                    if not (existing_ws == AccountProcessStatus.SUCCESS.value and outcome.account_type == "pheduyet"):
                        _set_cell_safe(ws, r, col_map["web_status"], outcome.status.value)
                if "web_note" in col_map and outcome.note:
                    _set_cell_safe(ws, r, col_map["web_note"], outcome.note)
                if "web_timestamp" in col_map:
                    _set_cell_safe(ws, r, col_map["web_timestamp"], outcome.timestamp or now_vn_timestamp())

            self._save_workbook_atomic(wb)
        finally:
            wb.close()

        self._logger.info(
            "Đã lưu MK tạm [%s] '%s' vào Excel '%s' (%d dòng: %s) status=%s pwd=%s",
            outcome.account_type,
            outcome.username,
            self.excel_path.name,
            len(target_rows),
            sorted(target_rows),
            outcome.status.value,
            mask_password_summary(outcome.temp_password),
        )

    def write_password_change_result(self, result: PasswordChangeResult, dry_run: bool = False) -> None:
        """Persist password change result AND apply PA1 direct password update + commune propagation.

        PA1 guarantee:
          - Always records Bot_Status/Bot_Applied_Password (or BT_Bot_Status/BT_Bot_Applied_Password).
          - When status is SUCCESS or SKIPPED_NO_FORCE_CHANGE and applied_password is non-empty,
            ALSO updates the live password column (MK đơn vị / MK bí thư) directly in Excel!
          - For pheduyet, propagates BOTH BT_Bot_* AND MK bí thư to ALL rows sharing that TK bí thư!
        """
        if dry_run:
            self._logger.info(
                "[DRY-RUN] Sẽ ghi đổi MK [%s] '%s' hàng %s: status=%s pwd=%s",
                result.account_type,
                result.username,
                result.row_indices,
                result.status.value,
                mask_password_summary(result.applied_password),
            )
            return

        target_sheet, _header_row, col_map = self.ensure_output_columns(result.sheet_name, dry_run=False)
        is_bt = result.account_type == "pheduyet"
        status_key = "bt_bot_status" if is_bt else "bot_status"
        applied_key = "bt_bot_applied_password" if is_bt else "bot_applied_password"
        note_key = "bt_bot_error_note" if is_bt else "bot_error_note"
        ts_key = "bt_bot_timestamp" if is_bt else "bot_timestamp"
        live_pwd_key = "pheduyet_password" if is_bt else "kekhai_password"
        user_key = "pheduyet_username" if is_bt else "kekhai_username"

        self._ensure_backup()
        wb = load_workbook(self.excel_path, data_only=False)
        try:
            ws = wb[target_sheet]
            data_start = _header_row + 1
            target_rows = set(result.row_indices or [result.row_index])
            if user_key in col_map and result.username:
                u_cf = result.username.strip().casefold()
                u_col = col_map[user_key]
                for r in range(data_start, (ws.max_row or 0) + 1):
                    if _cell_str(ws.cell(row=r, column=u_col).value).casefold() == u_cf:
                        target_rows.add(r)

            should_update_live = (
                result.status.value in DONE_PASSWORD_STATUSES
                and bool(result.applied_password)
                and live_pwd_key in col_map
            )
            ts = result.timestamp or now_vn_timestamp()

            for r in sorted(target_rows):
                _set_cell_safe(ws, r, col_map[status_key], result.status.value)
                _set_cell_safe(ws, r, col_map[applied_key], result.applied_password, force_text=True)
                _set_cell_safe(ws, r, col_map[note_key], result.error_note)
                _set_cell_safe(ws, r, col_map[ts_key], ts)
                if should_update_live:
                    _set_cell_safe(ws, r, col_map[live_pwd_key], result.applied_password, force_text=True)

            self._save_workbook_atomic(wb)
        finally:
            wb.close()

        self._logger.info(
            "Đã cập nhật kết quả đổi MK [%s] '%s' vào Excel '%s' (%d dòng) status=%s pwd=%s",
            result.account_type,
            result.username,
            self.excel_path.name,
            len(target_rows),
            result.status.value,
            mask_password_summary(result.applied_password),
        )

    def write_org_code(
        self,
        row_index: int,
        sheet_name: str,
        org_code: str,
        status: AccountProcessStatus,
        note: str,
        timestamp: str = "",
        overwrite: bool = False,
        dry_run: bool = False,
    ) -> None:
        if dry_run:
            return
        target_sheet, _header_row, col_map = self.ensure_output_columns(sheet_name, dry_run=False)
        self._ensure_backup()
        wb = load_workbook(self.excel_path, data_only=False)
        try:
            ws = wb[target_sheet]
            if "doc_code" in col_map and org_code:
                cur = _cell_str(ws.cell(row=row_index, column=col_map["doc_code"]).value)
                if overwrite or not cur:
                    _set_cell_safe(ws, row_index, col_map["doc_code"], org_code, force_text=True)
            if "web_status" in col_map:
                existing_ws = _cell_str(ws.cell(row=row_index, column=col_map["web_status"]).value).upper()
                if existing_ws != AccountProcessStatus.SUCCESS.value:
                    _set_cell_safe(ws, row_index, col_map["web_status"], status.value)
            if "web_note" in col_map:
                _set_cell_safe(ws, row_index, col_map["web_note"], note)
            if "web_timestamp" in col_map:
                _set_cell_safe(ws, row_index, col_map["web_timestamp"], timestamp or now_vn_timestamp())
            self._save_workbook_atomic(wb)
        finally:
            wb.close()

    def write_resolved_accounts(
        self,
        result: AccountResolveResult,
        overwrite: bool = False,
        dry_run: bool = False,
    ) -> None:
        if dry_run:
            return
        target_sheet, _header_row, col_map = self.ensure_output_columns(result.sheet_name, dry_run=False)
        self._ensure_backup()
        wb = load_workbook(self.excel_path, data_only=False)
        try:
            ws = wb[target_sheet]
            r = result.row_index
            if result.ward and "ward" in col_map and not _cell_str(ws.cell(row=r, column=col_map["ward"]).value):
                _set_cell_safe(ws, r, col_map["ward"], result.ward)
            if result.unit_name and "unit_name" in col_map and not _cell_str(ws.cell(row=r, column=col_map["unit_name"]).value):
                _set_cell_safe(ws, r, col_map["unit_name"], result.unit_name)
            if result.kekhai_username and "kekhai_username" in col_map:
                cur_f = _cell_str(ws.cell(row=r, column=col_map["kekhai_username"]).value)
                if overwrite or not cur_f:
                    _set_cell_safe(ws, r, col_map["kekhai_username"], result.kekhai_username, force_text=True)
            if result.pheduyet_username and "pheduyet_username" in col_map:
                cur_k = _cell_str(ws.cell(row=r, column=col_map["pheduyet_username"]).value)
                if overwrite or not cur_k:
                    _set_cell_safe(ws, r, col_map["pheduyet_username"], result.pheduyet_username, force_text=True)
            if "web_status" in col_map:
                existing_ws = _cell_str(ws.cell(row=r, column=col_map["web_status"]).value).upper()
                if existing_ws != AccountProcessStatus.SUCCESS.value:
                    _set_cell_safe(ws, r, col_map["web_status"], result.status.value)
            if "web_note" in col_map:
                _set_cell_safe(ws, r, col_map["web_note"], result.note)
            if "web_timestamp" in col_map:
                _set_cell_safe(ws, r, col_map["web_timestamp"], result.timestamp or now_vn_timestamp())
            self._save_workbook_atomic(wb)
        finally:
            wb.close()
