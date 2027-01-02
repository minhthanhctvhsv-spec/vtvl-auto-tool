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
from typing import Any, Dict, List, Optional, Sequence, Set, Tuple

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


# Column keys that users directly fill in when preparing templates
USER_INFO_INPUT_KEYS = frozenset({"ward", "unit_name", "doc_code"})
USER_CRED_INPUT_KEYS_ACCOUNT_SETUP = frozenset({"kekhai_username", "pheduyet_username", "target_new_password"})
USER_CRED_INPUT_KEYS_DATA_ENTRY = frozenset(
    {"kekhai_username", "kekhai_password", "pheduyet_username", "pheduyet_password"}
)
USER_OPTIONAL_INPUT_KEYS = frozenset({"stt", "file_name"})


def create_account_template_xlsx(
    dest_path: str | Path,
    format_rows: int = 500,
    template_mode: str = "ACCOUNT_SETUP",
) -> Path:
    """Create a clean, pastel-styled local Excel template (Mau_Chuan A:U + Huong_Dan) tailored per mode.

    `template_mode`:
      - "ACCOUNT_SETUP" (Chế độ 1 Lấy/Đổi MK & Chế độ 3 Toàn trình):
          * Cols B–D (Xã/phường, Đơn vị, Mã hồ sơ): soft pastel sky (#EEF6FF)
          * Cols F, H, J (TK đơn vị, TK bí thư, Mật khẩu mới): soft pastel butter-cream (#FFF8DC)
          * Cols G, I (MK đơn vị, MK bí thư): clean white (tool auto-fetches temp pwd & writes live pwd)
          * Cols K–U: clean white (auto-filled by tool)
      - "DATA_ENTRY" (Chế độ 2 Nhập liệu trực tiếp — không đổi MK):
          * Cols B–D (Xã/phường, Đơn vị, Mã hồ sơ): soft pastel sky (#EEF6FF)
          * Cols F, G, H, I (TK & MK đơn vị, TK & MK bí thư đang dùng): soft pastel mint (#ECFDF5)
          * Col J (Mật khẩu mới) & Cols K–U: clean white (không cần điền ở Chế độ 2)
    """
    mode_norm = "DATA_ENTRY" if str(template_mode or "").strip().upper() == "DATA_ENTRY" else "ACCOUNT_SETUP"
    is_data_entry = mode_norm == "DATA_ENTRY"

    dest = Path(dest_path).resolve()
    dest.parent.mkdir(parents=True, exist_ok=True)

    wb = Workbook()
    ws = wb.active
    ws.title = "Mau_Chuan"

    # Row 1: Mode-specific pastel title banner with exact color legend
    last_col_letter = get_column_letter(len(COMPACT_TEMPLATE_COLUMNS))
    ws.merge_cells(f"A1:{last_col_letter}1")
    banner = ws["A1"]
    if is_data_entry:
        banner.value = (
            "MẪU CHẾ ĐỘ 2 — NHẬP LIỆU TRỰC TIẾP (KHÔNG ĐỔI MK)  |  "
            "Điền từ hàng 3 vào các ô TÔ MÀU (Xanh dương B–D: ĐV & Mã HS • Xanh bạc hà F–I: TK & MK đang dùng)  |  "
            "Cột trắng J, K–U: Không cần điền"
        )
        banner.font = Font(name="Calibri", size=11, bold=True, color="065F46")
        banner.fill = PatternFill(start_color="D1FAE5", end_color="D1FAE5", fill_type="solid")
    else:
        banner.value = (
            "MẪU CHẾ ĐỘ 1 & 3 — LẤY/ĐỔI MK & TOÀN TRÌNH  |  "
            "Điền từ hàng 3 vào các ô TÔ MÀU (Xanh dương B–D: ĐV & Mã HS • Vàng kem F, H, J: TK ĐV, TK Bí thư, MK mới)  |  "
            "Cột trắng G, I, K–U: Tool tự lấy & tự ghi"
        )
        banner.font = Font(name="Calibri", size=11, bold=True, color="1E3A5F")
        banner.fill = PatternFill(start_color="DCE7FA", end_color="DCE7FA", fill_type="solid")
    banner.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[1].height = 28

    # Row 2: Harmonized pastel headers
    hdr_side = Side(style="thin", color="C5D5F0")
    hdr_border = Border(left=hdr_side, right=hdr_side, top=hdr_side, bottom=hdr_side)
    header_fills = {
        "user_opt": PatternFill(start_color="E8EFFA", end_color="E8EFFA", fill_type="solid"),
        "user_info": PatternFill(start_color="CFE4FF", end_color="CFE4FF", fill_type="solid"),
        "user_cred_setup": PatternFill(start_color="FDE68A", end_color="FDE68A", fill_type="solid"),
        "user_cred_entry": PatternFill(start_color="A7F3D0", end_color="A7F3D0", fill_type="solid"),
        "auto_muted": PatternFill(start_color="F1F5F9", end_color="F1F5F9", fill_type="solid"),
        "bot_dv": PatternFill(start_color="DCFCE7", end_color="DCFCE7", fill_type="solid"),
        "bot_dv_text": PatternFill(start_color="BBF7D0", end_color="BBF7D0", fill_type="solid"),
        "bot_bt": PatternFill(start_color="EDE9FE", end_color="EDE9FE", fill_type="solid"),
        "bot_bt_text": PatternFill(start_color="DDD6FE", end_color="DDD6FE", fill_type="solid"),
        "web": PatternFill(start_color="E0F2FE", end_color="E0F2FE", fill_type="solid"),
    }
    header_font_default = Font(name="Calibri", size=11, bold=True, color="1E3A5F")
    header_font_setup_cred = Font(name="Calibri", size=11, bold=True, color="78350F")
    header_font_entry_cred = Font(name="Calibri", size=11, bold=True, color="065F46")
    header_font_muted = Font(name="Calibri", size=10, bold=True, italic=True, color="64748B")
    ws.row_dimensions[2].height = 26

    active_cred_keys = USER_CRED_INPUT_KEYS_DATA_ENTRY if is_data_entry else USER_CRED_INPUT_KEYS_ACCOUNT_SETUP

    text_col_indices: List[int] = []
    info_col_indices: List[int] = []
    cred_col_indices: List[int] = []
    opt_col_indices: List[int] = []
    out_col_indices: List[int] = []

    for col_idx, (key, title, width, style_key) in enumerate(COMPACT_TEMPLATE_COLUMNS, start=1):
        cell = ws.cell(row=2, column=col_idx, value=title)
        if key in USER_INFO_INPUT_KEYS:
            cell.fill = header_fills["user_info"]
            cell.font = header_font_default
            info_col_indices.append(col_idx)
        elif key in active_cred_keys:
            cell.fill = header_fills["user_cred_entry"] if is_data_entry else header_fills["user_cred_setup"]
            cell.font = header_font_entry_cred if is_data_entry else header_font_setup_cred
            cred_col_indices.append(col_idx)
        elif key in USER_OPTIONAL_INPUT_KEYS:
            cell.fill = header_fills["user_opt"]
            cell.font = header_font_default
            opt_col_indices.append(col_idx)
        elif key in ("kekhai_password", "pheduyet_password", "target_new_password"):
            # Unused / auto-populated credential column in this template mode
            cell.fill = header_fills["auto_muted"]
            cell.font = header_font_muted
            out_col_indices.append(col_idx)
        else:
            cell.fill = header_fills[style_key]
            cell.font = header_font_default
            out_col_indices.append(col_idx)
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = hdr_border
        ws.column_dimensions[get_column_letter(col_idx)].width = width
        if key in TEXT_FIELD_KEYS:
            text_col_indices.append(col_idx)

    # Data rows 3..format_rows+2: color-fill ONLY the exact cells the user needs to enter in this mode!
    fill_info_cell = PatternFill(start_color="EEF6FF", end_color="EEF6FF", fill_type="solid")
    fill_cred_cell = (
        PatternFill(start_color="ECFDF5", end_color="ECFDF5", fill_type="solid")
        if is_data_entry
        else PatternFill(start_color="FFF8DC", end_color="FFF8DC", fill_type="solid")
    )
    fill_opt_cell = PatternFill(start_color="F8FAFC", end_color="F8FAFC", fill_type="solid")
    border_info = Border(
        left=Side(style="thin", color="D5E2F2"),
        right=Side(style="thin", color="D5E2F2"),
        top=Side(style="thin", color="D5E2F2"),
        bottom=Side(style="thin", color="D5E2F2"),
    )
    cred_border_hex = "BDE8D5" if is_data_entry else "E8DCAC"
    border_cred = Border(
        left=Side(style="thin", color=cred_border_hex),
        right=Side(style="thin", color=cred_border_hex),
        top=Side(style="thin", color=cred_border_hex),
        bottom=Side(style="thin", color=cred_border_hex),
    )
    border_light = Border(
        left=Side(style="thin", color="E5EAF2"),
        right=Side(style="thin", color="E5EAF2"),
        top=Side(style="thin", color="E5EAF2"),
        bottom=Side(style="thin", color="E5EAF2"),
    )
    text_col_set = set(text_col_indices)

    for r in range(3, 3 + max(10, format_rows)):
        for c in info_col_indices:
            cell = ws.cell(row=r, column=c)
            cell.fill = fill_info_cell
            cell.border = border_info
            if c in text_col_set:
                cell.number_format = "@"
        for c in cred_col_indices:
            cell = ws.cell(row=r, column=c)
            cell.fill = fill_cred_cell
            cell.border = border_cred
            if c in text_col_set:
                cell.number_format = "@"
        for c in opt_col_indices:
            cell = ws.cell(row=r, column=c)
            cell.fill = fill_opt_cell
            cell.border = border_light
        for c in out_col_indices:
            cell = ws.cell(row=r, column=c)
            cell.border = border_light
            if c in text_col_set:
                cell.number_format = "@"

    ws.freeze_panes = "A3"
    ws.auto_filter.ref = f"A2:{last_col_letter}2"

    # Sheet 2: Mode-specific Vietnamese usage instructions (pastel styling)
    ws_guide = wb.create_sheet(title="Huong_Dan")
    ws_guide.column_dimensions["A"].width = 26
    ws_guide.column_dimensions["B"].width = 90
    if is_data_entry:
        guide_rows = [
            ("HẠNG MỤC", "HƯỚNG DẪN MẪU CHẾ ĐỘ 2 — NHẬP LIỆU TRỰC TIẾP (VTVL AUTO TOOL)"),
            ("1. Ô cần nhập (TÔ MÀU)", "• Cột B–D (nền XANH DƯƠNG NHẠT): Xã/phường (lọc nhanh), Đơn vị, Mã hồ sơ (BẮT BUỘC để ghép file kê khai).\n• Cột F–I (nền XANH BẠC HÀ): Tên tk đơn vị, MK đơn vị đang dùng, TK bí thư, MK bí thư đang dùng."),
            ("2. Ô không cần nhập (TRẮNG)", "• Cột J (Mật khẩu mới) và các cột K–U (Bot_*, Web_*): để TRỐNG — Chế độ 2 không đổi mật khẩu."),
            ("3. Cách chạy", "Vào Chế độ 2 (Nhập liệu) → chọn nguồn 'Excel TK/MK + Thư mục file kê khai' → chọn file này và thư mục chứa các file .xlsx kê khai → bấm '① Ghép & Kiểm tra' → '② Bắt đầu / Tiếp tục'."),
            ("4. Chế độ 3 cấp (2 Bí thư)", "Không cần sửa file Excel này! Chỉ cần bật '3 cấp (2 Bí thư)' trên tool và điền thêm 1 dòng TK Bí thư Cấp trên (Tỉnh) ngay trên giao diện."),
            ("5. Lưu ý quan trọng", "Nhập dữ liệu từ HÀNG 3 trở xuống, KHÔNG sửa hàng tiêu đề (hàng 2), và ĐÓNG file trong Microsoft Excel trước khi bấm chạy."),
        ]
        guide_hdr_fill = PatternFill(start_color="D1FAE5", end_color="D1FAE5", fill_type="solid")
        guide_hdr_color = "065F46"
    else:
        guide_rows = [
            ("HẠNG MỤC", "HƯỚNG DẪN MẪU CHẾ ĐỘ 1 & 3 — LẤY/ĐỔI MK & TOÀN TRÌNH (VTVL AUTO TOOL)"),
            ("1. Ô cần nhập (TÔ MÀU)", "• Cột B–D (nền XANH DƯƠNG NHẠT): Xã/phường, Đơn vị, Mã hồ sơ.\n• Cột F, H, J (nền VÀNG KEM): Tên tk đơn vị, TK bí thư, Mật khẩu mới muốn đổi sang."),
            ("2. Ô tool tự ghi (TRẮNG)", "• Cột G (MK đơn vị) & I (MK bí thư): để TRỐNG để tool tự lấy MK tạm và tự cập nhật lại mật khẩu thực tế sau khi đổi xong.\n• Cột K–U (Bot_*, BT_Bot_*, Web_*): tool tự ghi trạng thái & thời gian."),
            ("3. Thiếu cột D / F / H?", "Chỉ cần điền B (Xã, phường) và C (Đơn vị), rồi bấm 'Tự dò TK (F/K)' hoặc 'Lấy Mã cơ quan (/to-chuc)' ngay trong Chế độ 1."),
            ("4. Tự cập nhật & lan truyền MK", "Nếu trùng 5 mật khẩu gần nhất, tool tự xoay hậu tố (!, &, $, #) và cập nhật MK thực tế vào cả cột G/I lẫn Bot_Applied_Password, đồng thời tự lan truyền MK bí thư cho tất cả đơn vị cùng xã."),
            ("5. Tương thích file cũ", "Tool đọc theo TÊN CỘT nên vẫn chạy bình thường với file VTVL_Sheet_Mau.xlsx (A:AA cũ). Nhớ ĐÓNG file trong Excel trước khi bấm chạy."),
        ]
        guide_hdr_fill = PatternFill(start_color="DCE7FA", end_color="DCE7FA", fill_type="solid")
        guide_hdr_color = "1E3A5F"

    guide_row_fill = PatternFill(start_color="F8FAFD", end_color="F8FAFD", fill_type="solid")
    for r_idx, (col_a, col_b) in enumerate(guide_rows, start=1):
        ca = ws_guide.cell(row=r_idx, column=1, value=col_a)
        cb = ws_guide.cell(row=r_idx, column=2, value=col_b)
        ca.border = border_light
        cb.border = border_light
        if r_idx == 1:
            ca.font = Font(name="Calibri", size=11, bold=True, color=guide_hdr_color)
            cb.font = Font(name="Calibri", size=11, bold=True, color=guide_hdr_color)
            ca.fill = guide_hdr_fill
            cb.fill = guide_hdr_fill
            ws_guide.row_dimensions[1].height = 26
        else:
            ca.font = Font(name="Calibri", size=10, bold=True, color="2B3E63")
            cb.font = Font(name="Calibri", size=10, color="1E293B")
            cb.alignment = Alignment(wrap_text=True, vertical="center")
            ca.alignment = Alignment(vertical="center")
            if r_idx % 2 == 0:
                ca.fill = guide_row_fill
                cb.fill = guide_row_fill
            ws_guide.row_dimensions[r_idx].height = 38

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
        selected_row_indices: Optional[Sequence[int]] = None,
        excluded_row_indices: Optional[Sequence[int]] = None,
        force_rerun_completed: bool = False,
        account_scope: str = "BOTH",
    ) -> Tuple[str, List[TempPwdTarget]]:
        """Build deduplicated list of accounts that ACTUALLY need a temp password reset on /nguoi-dung.

        Fixes BOTH bugs from SNV_VTVL_Source_Handoff:
          1. Scans BOTH column F (kekhai) AND TK bí thư (pheduyet) on every row!
          2. Deduplicates pheduyet by username so each commune is reset ONLY ONCE and
             never re-resets an account that already completed password change or already has a password!
        v2.4.0: Supports row-level selection (`selected_row_indices` / `excluded_row_indices`),
        `force_rerun_completed` (to re-run already-SUCCESS rows on demand), and `account_scope`
        ('BOTH' | 'PHEDUYET_ONLY' | 'KEKHAI_ONLY').
        """
        resolved_sheet, rows = self.load_rows(sheet_name)
        sel_set: Optional[Set[int]] = set(selected_row_indices) if selected_row_indices is not None else None
        excl_set: Set[int] = set(excluded_row_indices or ())
        if sel_set is not None:
            rows = [r for r in rows if r.row_index in sel_set and r.row_index not in excl_set]
        elif excl_set:
            rows = [r for r in rows if r.row_index not in excl_set]

        scope = (account_scope or "BOTH").strip().upper()
        include_bt = use_secretary and scope in ("BOTH", "PHEDUYET_ONLY")
        include_kk = scope in ("BOTH", "KEKHAI_ONLY")
        targets: List[TempPwdTarget] = []

        def _web_status_applies_to(row: AccountRow, acct_type: str) -> bool:
            """Check whether a shared Web_Status failure/skip specifically belongs to `acct_type`.
            Prevents an earlier /to-chuc lookup or a pheduyet-only error from silently blocking
            kekhai temp-password retrieval (and vice versa).
            """
            st = (row.web_status or "").upper()
            if not st:
                return False
            if st.startswith("ORG_CODE_") or st.startswith("ACCOUNT_"):
                return False
            note_low = (row.web_note or "").lower()
            other_tag = "[pheduyet]" if acct_type == "kekhai" else "[kekhai]"
            my_tag = f"[{acct_type}]"
            if other_tag in note_low and my_tag not in note_low:
                return False
            other_u = (row.pheduyet_username if acct_type == "kekhai" else row.kekhai_username).strip().casefold()
            my_u = (row.kekhai_username if acct_type == "kekhai" else row.pheduyet_username).strip().casefold()
            if other_u and other_u in note_low and (not my_u or my_u not in note_low):
                return False
            if acct_type == "kekhai" and my_tag not in note_low and (not my_u or my_u not in note_low):
                if row.pheduyet_username and not row.pheduyet_password and row.bt_bot_status not in DONE_PASSWORD_STATUSES:
                    return False
            return True

        # 1. Secretary (pheduyet) accounts — deduplicated across all rows sharing the same username
        if include_bt:
            bt_groups: Dict[str, List[AccountRow]] = {}
            for row in rows:
                if not row.pheduyet_username:
                    continue
                if sel_set is None and not self._ward_filter_matches(row.ward, filter_ward):
                    continue
                bt_groups.setdefault(row.pheduyet_username.casefold(), []).append(row)

            for group in bt_groups.values():
                if not force_rerun_completed:
                    if any(r.bt_bot_status in DONE_PASSWORD_STATUSES for r in group):
                        continue
                    if not force_reset_existing_pwd and any(r.pheduyet_password for r in group):
                        continue
                    if retry_failed:
                        if not any(
                            (_web_status_applies_to(r, "pheduyet") and r.web_status in RETRYABLE_TEMP_STATUSES)
                            or r.bt_bot_status in RETRYABLE_PASSWORD_STATUSES
                            for r in group
                        ):
                            continue
                    else:
                        if all(_web_status_applies_to(r, "pheduyet") and r.web_status in SKIP_TEMP_STATUSES for r in group):
                            continue
                        if all(_web_status_applies_to(r, "pheduyet") and r.web_status in RETRYABLE_TEMP_STATUSES for r in group):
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
        if include_kk:
            kk_groups: Dict[str, List[AccountRow]] = {}
            for row in rows:
                if not row.kekhai_username:
                    continue
                if sel_set is None and not self._ward_filter_matches(row.ward, filter_ward):
                    continue
                kk_groups.setdefault(row.kekhai_username.casefold(), []).append(row)

            for group in kk_groups.values():
                if not force_rerun_completed:
                    if any(r.bot_status in DONE_PASSWORD_STATUSES for r in group):
                        continue
                    if not force_reset_existing_pwd and any(r.kekhai_password for r in group):
                        continue
                    if retry_failed:
                        if not any(
                            (_web_status_applies_to(r, "kekhai") and r.web_status in RETRYABLE_TEMP_STATUSES)
                            or r.bot_status in RETRYABLE_PASSWORD_STATUSES
                            for r in group
                        ):
                            continue
                    else:
                        if all(_web_status_applies_to(r, "kekhai") and r.web_status in SKIP_TEMP_STATUSES for r in group):
                            continue
                        if all(_web_status_applies_to(r, "kekhai") and r.web_status in RETRYABLE_TEMP_STATUSES for r in group):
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
        selected_row_indices: Optional[Sequence[int]] = None,
        excluded_row_indices: Optional[Sequence[int]] = None,
        force_rerun_completed: bool = False,
    ) -> Tuple[str, List[PasswordChangeAccount]]:
        """Return accounts ready for password change ('pheduyet' deduplicated by commune; 'kekhai' per unit)."""
        acct = account_type.strip().lower()
        if acct not in ("pheduyet", "kekhai"):
            raise ValueError(f"Unsupported account_type: {account_type!r}")

        resolved_sheet, rows = self.load_rows(sheet_name)
        sel_set: Optional[Set[int]] = set(selected_row_indices) if selected_row_indices is not None else None
        excl_set: Set[int] = set(excluded_row_indices or ())
        if sel_set is not None:
            rows = [r for r in rows if r.row_index in sel_set and r.row_index not in excl_set]
        elif excl_set:
            rows = [r for r in rows if r.row_index not in excl_set]

        groups: Dict[str, List[AccountRow]] = {}
        for row in rows:
            u = row.pheduyet_username if acct == "pheduyet" else row.kekhai_username
            if not u:
                continue
            if sel_set is None and not self._ward_filter_matches(row.ward, filter_ward):
                continue
            groups.setdefault(u.casefold(), []).append(row)

        result: List[PasswordChangeAccount] = []
        for group in groups.values():
            statuses = [r.bt_bot_status if acct == "pheduyet" else r.bot_status for r in group]
            if not force_rerun_completed:
                if any(st in DONE_PASSWORD_STATUSES for st in statuses):
                    continue

                if retry_failed:
                    if not any(st in RETRYABLE_PASSWORD_STATUSES for st in statuses):
                        continue
                else:
                    if all(st in RETRYABLE_PASSWORD_STATUSES for st in statuses) and any(statuses):
                        continue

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

    def reset_rows_for_rerun(
        self,
        row_indices: Sequence[int],
        scope: str = "BOTH",
        clear_temp_pwd: bool = True,
        sheet_name: Optional[str] = None,
        dry_run: bool = False,
    ) -> int:
        """Clear old status (and optionally old temp password) on ONLY selected Excel rows so they can be re-run cleanly."""
        rows_clean = sorted({int(r) for r in row_indices if int(r) >= 2})
        if not rows_clean or dry_run:
            return len(rows_clean)

        sc = (scope or "BOTH").strip().upper()
        reset_bt = sc in ("BOTH", "PHEDUYET_ONLY")
        reset_kk = sc in ("BOTH", "KEKHAI_ONLY")

        target_sheet, _header_row, col_map = self.ensure_output_columns(sheet_name, dry_run=False)
        self._ensure_backup()
        wb = load_workbook(self.excel_path, data_only=False)
        try:
            ws = wb[target_sheet]
            for r in rows_clean:
                if reset_kk:
                    for key in ("bot_status", "bot_applied_password", "bot_error_note", "bot_timestamp"):
                        if key in col_map:
                            _set_cell_safe(ws, r, col_map[key], "")
                    if clear_temp_pwd and "kekhai_password" in col_map:
                        _set_cell_safe(ws, r, col_map["kekhai_password"], "", force_text=True)
                if reset_bt:
                    for key in ("bt_bot_status", "bt_bot_applied_password", "bt_bot_error_note", "bt_bot_timestamp"):
                        if key in col_map:
                            _set_cell_safe(ws, r, col_map[key], "")
                    if clear_temp_pwd and "pheduyet_password" in col_map:
                        _set_cell_safe(ws, r, col_map["pheduyet_password"], "", force_text=True)
                if clear_temp_pwd:
                    for key in ("web_status", "web_note", "web_timestamp"):
                        if key in col_map:
                            _set_cell_safe(ws, r, col_map[key], "")
            self._save_workbook_atomic(wb)
        finally:
            wb.close()

        self._logger.info(
            "Đã đặt lại trạng thái cho %d dòng chọn (%s | phạm vi=%s | xóa MK cũ=%s).",
            len(rows_clean),
            rows_clean[:10],
            sc,
            clear_temp_pwd,
        )
        return len(rows_clean)

    def update_credentials_by_doc_code(
        self,
        doc_code: str,
        pheduyet_username: str = "",
        pheduyet_password: str = "",
        kekhai_username: str = "",
        kekhai_password: str = "",
        sheet_name: Optional[str] = None,
    ) -> int:
        """Reverse-sync manually entered credentials back into Account Excel for matching `doc_code`.

        If `pheduyet_username` & `pheduyet_password` are given, also updates sibling rows sharing that
        same commune secretary username so the whole commune stays consistent.
        Returns total number of updated rows (0 if `doc_code` is not found in the workbook).
        """
        code_cf = (doc_code or "").strip().casefold()
        if not code_cf:
            return 0

        target_sheet, header_row, col_map = self.ensure_output_columns(sheet_name, dry_run=False)
        if "doc_code" not in col_map:
            return 0

        wb = load_workbook(self.excel_path, data_only=False)
        updated_rows: Set[int] = set()
        try:
            ws = wb[target_sheet]
            data_start = header_row + 1
            code_col = col_map["doc_code"]
            matched_rows = [
                r for r in range(data_start, (ws.max_row or 0) + 1)
                if _cell_str(ws.cell(row=r, column=code_col).value).casefold() == code_cf
            ]
            if not matched_rows:
                return 0

            self._ensure_backup()
            for r in matched_rows:
                if kekhai_username and "kekhai_username" in col_map:
                    _set_cell_safe(ws, r, col_map["kekhai_username"], kekhai_username.strip(), force_text=True)
                if kekhai_password and "kekhai_password" in col_map:
                    _set_cell_safe(ws, r, col_map["kekhai_password"], kekhai_password.strip(), force_text=True)
                    if "bot_applied_password" in col_map and _cell_str(ws.cell(row=r, column=col_map["bot_applied_password"]).value):
                        _set_cell_safe(ws, r, col_map["bot_applied_password"], kekhai_password.strip(), force_text=True)
                if pheduyet_username and "pheduyet_username" in col_map:
                    _set_cell_safe(ws, r, col_map["pheduyet_username"], pheduyet_username.strip(), force_text=True)
                if pheduyet_password and "pheduyet_password" in col_map:
                    _set_cell_safe(ws, r, col_map["pheduyet_password"], pheduyet_password.strip(), force_text=True)
                    if "bt_bot_applied_password" in col_map and _cell_str(ws.cell(row=r, column=col_map["bt_bot_applied_password"]).value):
                        _set_cell_safe(ws, r, col_map["bt_bot_applied_password"], pheduyet_password.strip(), force_text=True)
                updated_rows.add(r)

            # Propagate updated commune secretary password to sibling rows sharing the same pheduyet_username
            if pheduyet_username and pheduyet_password and "pheduyet_username" in col_map and "pheduyet_password" in col_map:
                bt_u_cf = pheduyet_username.strip().casefold()
                bt_col = col_map["pheduyet_username"]
                for r in range(data_start, (ws.max_row or 0) + 1):
                    if _cell_str(ws.cell(row=r, column=bt_col).value).casefold() == bt_u_cf:
                        _set_cell_safe(ws, r, col_map["pheduyet_password"], pheduyet_password.strip(), force_text=True)
                        if "bt_bot_applied_password" in col_map and _cell_str(ws.cell(row=r, column=col_map["bt_bot_applied_password"]).value):
                            _set_cell_safe(ws, r, col_map["bt_bot_applied_password"], pheduyet_password.strip(), force_text=True)
                        updated_rows.add(r)

            self._save_workbook_atomic(wb)
        finally:
            wb.close()

        self._logger.info(
            "Đã đồng bộ ngược TK/MK cho mã '%s' vào '%s' (%d dòng).",
            doc_code,
            self.excel_path.name,
            len(updated_rows),
        )
        return len(updated_rows)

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
