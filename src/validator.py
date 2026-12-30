"""Strict pre-flight and Step 1 input/Excel validator (read-only, never modifies Excel)."""
import re
import unicodedata
from pathlib import Path
from typing import Dict, List, Optional, Tuple

import openpyxl

from .constants import (
    FILE_MA_DON_VI,
    FILE_TKMK_BI_THU,
    FILE_TKMK_NHAP_LIEU,
    REQUIRED_EXCEL_SHEETS,
)
from .models import Credentials, ExcelMetadata, UnitInput, ValidationIssue

# Pattern matching standard VTVL unit codes like CP-T01X09952.00.U003, D-T01X09952.00.U001, etc.
# Uses negative lookbehind/lookahead so underscore prefixes like HoSo_CP-... still match!
UNIT_CODE_REGEX = re.compile(
    r"(?<![A-ZĐ0-9-])[A-ZĐ]{1,4}-[A-Z0-9]+(?:\.[A-Z0-9]+)+(?![A-ZĐ0-9-])",
    re.IGNORECASE,
)
PERIOD_DATE_RANGE_REGEX = re.compile(r"(\d{1,2})/(\d{1,2})/(\d{4})\s*[-–—]\s*(\d{1,2})/(\d{1,2})/(\d{4})")


def normalize_text(value: str) -> str:
    """Normalize Unicode, dashes, and repeated whitespace for strict semantic comparison."""
    if not value:
        return ""
    text = unicodedata.normalize("NFC", str(value)).strip()
    text = re.sub(r"[–—−]", "-", text)
    text = re.sub(r"\s+", " ", text)
    return text


_TONE_PLACEMENT_RULES = (
    (re.compile(r"oá(?!\w)"), "óa"), (re.compile(r"oà(?!\w)"), "òa"),
    (re.compile(r"oả(?!\w)"), "ỏa"), (re.compile(r"oã(?!\w)"), "õa"),
    (re.compile(r"oạ(?!\w)"), "ọa"),
    (re.compile(r"uý(?!\w)"), "úy"), (re.compile(r"uỳ(?!\w)"), "ùy"),
    (re.compile(r"uỷ(?!\w)"), "ủy"), (re.compile(r"uỹ(?!\w)"), "ũy"),
    (re.compile(r"uỵ(?!\w)"), "ụy"),
    (re.compile(r"oé(?!\w)"), "óe"), (re.compile(r"oè(?!\w)"), "òe"),
    (re.compile(r"oẻ(?!\w)"), "ỏe"), (re.compile(r"oẽ(?!\w)"), "õe"),
    (re.compile(r"oẹ(?!\w)"), "ọe"),
)

_UNIT_ABBREV_RULES = (
    (re.compile(r"\btrường\s+th\b", re.IGNORECASE), "trường tiểu học"),
    (re.compile(r"\bmn\b", re.IGNORECASE), "mầm non"),
    (re.compile(r"\bthcs\b", re.IGNORECASE), "trung học cơ sở"),
    (re.compile(r"\bthpt\b", re.IGNORECASE), "trung học phổ thông"),
    (re.compile(r"\btyt\b", re.IGNORECASE), "trạm y tế"),
    (re.compile(r"\bubnd\b", re.IGNORECASE), "ủy ban nhân dân"),
    (re.compile(r"\bh[đd]nd\b", re.IGNORECASE), "hội đồng nhân dân"),
    (re.compile(r"\bmttq\b", re.IGNORECASE), "mặt trận tổ quốc"),
    (re.compile(r"\bttdvth\b", re.IGNORECASE), "trung tâm dịch vụ tổng hợp"),
    (re.compile(r"\bttvh\b", re.IGNORECASE), "trung tâm văn hóa"),
)

_TRAILING_LOCALITY_REGEX = re.compile(
    r"(?:\s*[-–—]\s*.+$|\s*\([^)]*\)\s*$|\s+\b(?:xã|phường|thị\s+trấn)\b\s+.+$)",
    re.IGNORECASE,
)


def strip_vietnamese_accents(value: str) -> str:
    """Remove Vietnamese diacritics (preserving đ/Đ -> d) for fallback ASCII-vs-Unicode matching."""
    text = unicodedata.normalize("NFD", value)
    text = "".join(ch for ch in text if unicodedata.category(ch) != "Mn")
    return text.replace("đ", "d").replace("Đ", "D")


def normalize_vn_tone_and_abbrevs(value: str) -> str:
    """Normalize old/new Vietnamese tone placement on open syllables only (never 'hoàng'->'hòang')
    and common unit abbreviations (MN, THCS, TYT...).
    """
    text = normalize_text(value).casefold()
    for pat, repl in _TONE_PLACEMENT_RULES:
        text = pat.sub(repl, text)
    for pattern, repl in _UNIT_ABBREV_RULES:
        text = pattern.sub(repl, text)
    return text


def extract_core_unit_name(value: str) -> str:
    """Strip optional trailing sub-department ('- Ban Giám đốc') or locality ('phường Phú Lương', 'xã ...')
    BEFORE stripping accents so 'Đan Phượng' is never confused with 'phường'.
    """
    text = normalize_vn_tone_and_abbrevs(value)
    prev = None
    cur = text
    while cur != prev:
        prev = cur
        candidate = _TRAILING_LOCALITY_REGEX.sub("", cur).strip(" ,.-–—()")
        if len(candidate.split()) >= 2:
            cur = candidate
    return cur


def _canonical_ascii_tokens(value: str) -> str:
    """Canonical lowercase ASCII-folded space-separated string for robust Vietnamese name comparison."""
    text = strip_vietnamese_accents(normalize_vn_tone_and_abbrevs(value))
    text = re.sub(r"[^a-z0-9]+", " ", text).strip()
    return text


def extract_unit_name_from_filename(xlsx_path: Path) -> str:
    """Extract fallback unit name from standard filename like 'Ha_Noi_CP-T01X09784.00.U006_Trung_tam_Dich_vu_Tong_hop.xlsx'."""
    stem = xlsx_path.stem
    m = UNIT_CODE_REGEX.search(stem)
    if not m:
        return ""
    tail = stem[m.end():].strip(" _-")
    tail = re.sub(r"\s*\(\d+\)\s*$", "", tail).strip(" _-")
    tail = re.sub(r"[_]+", " ", tail)
    tail = re.sub(r"\s+", " ", tail).strip()
    return tail if len(tail.split()) >= 2 else ""


def normalize_unit_name(value: str) -> str:
    """Normalize Vietnamese unit names for comparison (case-insensitive, tone- & abbreviation-normalized)."""
    return normalize_vn_tone_and_abbrevs(value)


def extract_period_range(value: str) -> str:
    """Extract normalized DD/MM/YYYY-DD/MM/YYYY date range (handles 30/9/2026 vs 30/09/2026)."""
    norm = normalize_text(value)
    match = PERIOD_DATE_RANGE_REGEX.search(norm)
    if not match:
        return norm
    d1, m1, y1, d2, m2, y2 = match.groups()
    return f"{int(d1):02d}/{int(m1):02d}/{y1}-{int(d2):02d}/{int(m2):02d}/{y2}"


def periods_match(excel_period: str, configured_period: str) -> bool:
    """Compare Excel period (e.g. '01/10/2025–30/09/2026') with configured period label."""
    if not configured_period or not configured_period.strip():
        return True
    e_range = extract_period_range(excel_period)
    c_range = extract_period_range(configured_period)
    if not e_range:
        return False
    return e_range == c_range or e_range in normalize_text(configured_period)


def unit_names_match(name_a: str, name_b: str) -> bool:
    """Check whether two unit names refer to the exact same unit.

    Handles:
    - Old vs new Vietnamese tone placement ('Văn hoá' == 'Văn hóa')
    - Common administrative/school abbreviations ('MN' == 'Mầm non', 'THCS' == 'Trung học cơ sở', 'TYT' == 'Trạm Y tế')
    - ASCII filename fallback vs Vietnamese UI ('Trung tam Dich vu Tong hop' == 'Trung tâm Dịch vụ Tổng hợp')
    - Optional locality/sub-department suffixes ('Trạm Y tế phường Tây Mỗ - Ban Giám đốc' vs 'Trạm Y tế')
    """
    a_full = _canonical_ascii_tokens(name_a)
    b_full = _canonical_ascii_tokens(name_b)
    if not a_full or not b_full:
        return False
    if a_full == b_full or a_full in b_full or b_full in a_full:
        return True

    # Compare stripped core (without trailing '- Ban Giám đốc' / 'phường ...' / 'xã ...')
    a_core = _canonical_ascii_tokens(extract_core_unit_name(name_a))
    b_core = _canonical_ascii_tokens(extract_core_unit_name(name_b))
    if a_core and len(a_core.split()) >= 2 and (a_core == b_full or a_core in b_full):
        return True
    if b_core and len(b_core.split()) >= 2 and (b_core == a_full or b_core in a_full):
        return True
    if a_core and b_core and len(a_core.split()) >= 2 and len(b_core.split()) >= 2:
        if a_core == b_core:
            return True
    return False


def _parse_credentials_line(line: str, source_label: str) -> Credentials:
    """Parse 'TK | MK' strictly from a single line."""
    if "|" not in line:
        raise ValueError(
            f"{source_label} sai định dạng: thiếu dấu '|' phân tách 'TK | MK'."
        )
    parts = [p.strip() for p in line.split("|")]
    if len(parts) != 2 or not parts[0] or not parts[1]:
        raise ValueError(
            f"{source_label} sai định dạng 'TK | MK': tài khoản hoặc mật khẩu bị trống hoặc dư dấu '|'."
        )
    return Credentials(username=parts[0], password=parts[1])


def _parse_unit_code_line(line: str, source_label: str) -> str:
    """Parse single unit code from a single line (no whitespace, no '|')."""
    code = line.strip()
    if not code or "|" in code or any(ch.isspace() for ch in code):
        raise ValueError(
            f"{source_label} không phải mã đơn vị hợp lệ (chứa khoảng trắng hoặc '|'): '{code}'"
        )
    return code


def parse_credentials_file(file_path: Path, label: str) -> Credentials:
    """Parse 'TK | MK' strictly from a single-line text file."""
    if not file_path.exists() or not file_path.is_file():
        raise ValueError(f"Thiếu tệp bắt buộc: {file_path.name} ({label})")

    try:
        raw = file_path.read_text(encoding="utf-8-sig")
    except UnicodeDecodeError:
        try:
            raw = file_path.read_text(encoding="utf-8")
        except Exception as exc:
            raise ValueError(f"Không đọc được tệp {file_path.name}: {exc}") from exc

    lines = [line.strip() for line in raw.splitlines() if line.strip()]
    if len(lines) != 1:
        raise ValueError(
            f"Tệp {file_path.name} phải chứa đúng 1 dòng theo định dạng 'TK | MK' "
            f"(hiện có {len(lines)} dòng có nội dung)."
        )
    return _parse_credentials_line(lines[0], f"Tệp {file_path.name}")


def parse_unit_code_file(file_path: Path) -> str:
    """Parse single unit code from a single-line text file."""
    if not file_path.exists() or not file_path.is_file():
        raise ValueError(f"Thiếu tệp bắt buộc: {file_path.name}")

    try:
        raw = file_path.read_text(encoding="utf-8-sig")
    except Exception as exc:
        raise ValueError(f"Không đọc được tệp {file_path.name}: {exc}") from exc

    lines = [line.strip() for line in raw.splitlines() if line.strip()]
    if len(lines) != 1:
        raise ValueError(
            f"Tệp {file_path.name} phải chứa duy nhất 1 dòng mã đơn vị (hiện có {len(lines)} dòng)."
        )
    return _parse_unit_code_line(lines[0], f"Mã đơn vị trong {file_path.name}")


def parse_merged_info_file(
    file_path: Path,
    require_secretary: bool = True,
) -> Tuple[Optional[Credentials], Credentials, str]:
    """Parse single merged .txt file:
    - When require_secretary=True (default, Web + App): EXACTLY 3 non-empty lines:
        Line 1: TK_bi_thu | MK_bi_thu
        Line 2: TK_nhap_lieu | MK_nhap_lieu
        Line 3: ma_don_vi
    - When require_secretary=False (Desktop App only, no Web): EXACTLY 2 non-empty lines:
        Line 1: TK_nhap_lieu | MK_nhap_lieu
        Line 2: ma_don_vi
    """
    if not file_path.exists() or not file_path.is_file():
        raise ValueError(f"Thiếu tệp thông tin đơn vị (.txt): {file_path.name}")

    try:
        raw = file_path.read_text(encoding="utf-8-sig")
    except UnicodeDecodeError:
        try:
            raw = file_path.read_text(encoding="utf-8")
        except Exception as exc:
            raise ValueError(f"Không đọc được tệp {file_path.name}: {exc}") from exc

    lines = [line.strip() for line in raw.splitlines() if line.strip()]
    if require_secretary:
        if len(lines) != 3:
            raise ValueError(
                f"Tệp {file_path.name} phải chứa ĐÚNG 3 dòng khi bật 'Dùng TK Bí thư' "
                f"(Dòng 1: TK|MK Bí thư, Dòng 2: TK|MK đơn vị, Dòng 3: Mã đơn vị), hiện có {len(lines)} dòng."
            )
        sec_creds = _parse_credentials_line(lines[0], f"Dòng 1 (Bí thư) trong {file_path.name}")
        unit_creds = _parse_credentials_line(lines[1], f"Dòng 2 (Nhập liệu đơn vị) trong {file_path.name}")
        unit_code = _parse_unit_code_line(lines[2], f"Dòng 3 (Mã đơn vị) trong {file_path.name}")
        return sec_creds, unit_creds, unit_code

    if len(lines) != 2:
        raise ValueError(
            f"Tệp {file_path.name} phải chứa ĐÚNG 2 dòng khi tắt 'Dùng TK Bí thư' "
            f"(Dòng 1: TK|MK nhập liệu đơn vị, Dòng 2: Mã đơn vị), hiện có {len(lines)} dòng."
        )
    unit_creds = _parse_credentials_line(lines[0], f"Dòng 1 (Nhập liệu đơn vị) trong {file_path.name}")
    unit_code = _parse_unit_code_line(lines[1], f"Dòng 2 (Mã đơn vị) trong {file_path.name}")
    return None, unit_creds, unit_code


def inspect_excel_file(xlsx_path: Path) -> ExcelMetadata:
    """Read-only inspection of workbook sheets, unit name (A1!C3+), and period (A1!E3+)."""
    wb = None
    try:
        wb = openpyxl.load_workbook(xlsx_path, read_only=True, data_only=True)
        sheet_names = list(wb.sheetnames)

        missing = [s for s in REQUIRED_EXCEL_SHEETS if s not in sheet_names]
        if missing:
            raise ValueError(
                f"File Excel '{xlsx_path.name}' thiếu {len(missing)} sheet bắt buộc: {', '.join(missing)}"
            )

        ws_a1 = wb["1. A1_NhiemVu"]
        unit_names_found: List[str] = []
        periods_found: List[str] = []
        a1_rows = 0

        for row_idx, row in enumerate(ws_a1.iter_rows(min_row=3, max_col=7, values_only=True), start=3):
            col_a = str(row[0]).strip() if row and len(row) > 0 and row[0] is not None else ""
            col_c = str(row[2]).strip() if row and len(row) > 2 and row[2] is not None else ""
            col_e = str(row[4]).strip() if row and len(row) > 4 and row[4] is not None else ""

            if not col_a and not col_c and not col_e:
                continue

            a1_rows += 1
            if col_c:
                unit_names_found.append(col_c)
            if col_e:
                periods_found.append(col_e)

        if a1_rows == 0:
            raise ValueError(f"Sheet '1. A1_NhiemVu' trong '{xlsx_path.name}' không có dòng dữ liệu nào (từ hàng 3).")

        if not unit_names_found:
            fallback_name = extract_unit_name_from_filename(xlsx_path)
            if not fallback_name:
                raise ValueError(
                    f"Không tìm thấy tên đơn vị ở cột C (từ C3) trong sheet '1. A1_NhiemVu' "
                    f"và không đọc được tên đơn vị từ tên file '{xlsx_path.name}'."
                )
            primary_unit_name = fallback_name
        else:
            # Ensure all column-C values belong to the SAME unit (allowing tone/abbrev/sub-unit suffixes
            # like 'Trạm Y tế phường Tây Mỗ' vs 'Trạm Y tế phường Tây Mỗ - Ban Giám đốc').
            unique_raw = list(dict.fromkeys(unit_names_found))
            anchor = min(unique_raw, key=lambda s: len(_canonical_ascii_tokens(s)))
            mismatched = [n for n in unique_raw if not unit_names_match(anchor, n)]
            if mismatched:
                raise ValueError(
                    f"Sheet '1. A1_NhiemVu' cột C có nhiều tên đơn vị khác nhau: {', '.join(unique_raw[:3])}"
                )
            # Pick the shortest clean variant as primary display/matching name
            primary_unit_name = anchor

        primary_period = periods_found[0] if periods_found else ""
        if not primary_period:
            raise ValueError(
                f"Không tìm thấy Kỳ kê khai ở cột E (từ E3) trong sheet '1. A1_NhiemVu' của '{xlsx_path.name}'."
            )

        distinct_periods = {extract_period_range(p) for p in periods_found}
        if len(distinct_periods) > 1:
            unique_p = list(dict.fromkeys(periods_found))[:3]
            raise ValueError(
                f"Sheet '1. A1_NhiemVu' cột E có nhiều Kỳ kê khai khác nhau: {', '.join(unique_p)}"
            )

        ws_d2 = wb["10. D2_PhuongAn"]
        d2_rows = 0
        for row in ws_d2.iter_rows(min_row=3, max_col=2, values_only=True):
            if row and any(cell is not None and str(cell).strip() != "" for cell in row):
                d2_rows += 1

        if d2_rows == 0:
            raise ValueError(f"Sheet '10. D2_PhuongAn' trong '{xlsx_path.name}' không có dòng dữ liệu nào (từ hàng 3).")

        return ExcelMetadata(
            file_path=str(xlsx_path),
            file_name=xlsx_path.name,
            sheet_names=sheet_names,
            unit_name=primary_unit_name,
            period_text=primary_period,
            a1_row_count=a1_rows,
            d2_row_count=d2_rows,
        )
    except ValueError:
        raise
    except Exception as exc:
        raise ValueError(f"Không mở/đọc được file Excel '{xlsx_path.name}': {exc}") from exc
    finally:
        if wb is not None:
            try:
                wb.close()
            except Exception:
                pass


def validate_unit_folder(
    folder_path: Path,
    expected_period: str = "",
    require_secretary: bool = True,
) -> UnitInput:
    """Validate a single unit subfolder strictly according to all rules."""
    if not folder_path.exists() or not folder_path.is_dir():
        raise ValueError(f"Thư mục không tồn tại: {folder_path}")

    # 1. Exactly ONE merged .txt file (3 lines with Secretary, or 2 lines Desktop-only)
    all_entries = list(folder_path.iterdir())
    txt_files = [
        p for p in all_entries
        if p.is_file() and p.suffix.lower() == ".txt" and not p.name.startswith("~$")
    ]
    req_desc = (
        "3 dòng: Dòng 1 TK|MK Bí thư, Dòng 2 TK|MK đơn vị, Dòng 3 Mã đơn vị"
        if require_secretary
        else "2 dòng: Dòng 1 TK|MK nhập liệu đơn vị, Dòng 2 Mã đơn vị"
    )
    if len(txt_files) == 0:
        raise ValueError(
            f"Không tìm thấy file .txt thông tin đơn vị (cần đúng 1 file .txt gồm {req_desc})."
        )
    if len(txt_files) > 1:
        names = ", ".join(p.name for p in sorted(txt_files))
        raise ValueError(
            f"Thư mục có {len(txt_files)} file .txt (yêu cầu gộp thành ĐÚNG 1 file .txt): {names}"
        )

    sec_creds, unit_creds, unit_code = parse_merged_info_file(
        txt_files[0],
        require_secretary=require_secretary,
    )

    # 2. Exactly one .xlsx file (and no temporary ~$ lock files)
    lock_files = [p for p in all_entries if p.is_file() and p.name.startswith("~$") and p.suffix.lower() == ".xlsx"]
    if lock_files:
        raise ValueError(
            f"Phát hiện tệp khóa tạm Excel ({lock_files[0].name}). Hãy đóng file Excel trước khi chạy tool."
        )

    xlsx_files = [
        p for p in all_entries
        if p.is_file() and p.suffix.lower() == ".xlsx" and not p.name.startswith("~$")
    ]
    if len(xlsx_files) == 0:
        raise ValueError("Không tìm thấy file Excel (.xlsx) nào trong thư mục đơn vị.")
    if len(xlsx_files) > 1:
        names = ", ".join(p.name for p in sorted(xlsx_files))
        raise ValueError(
            f"Thư mục có {len(xlsx_files)} file .xlsx (yêu cầu đúng 1 file): {names}"
        )

    xlsx_path = xlsx_files[0]

    # 3. Cross-check unit code vs filename stem (without .xlsx) and folder name
    code_upper = unit_code.upper()
    filename_codes = [m.group(0).upper() for m in UNIT_CODE_REGEX.finditer(xlsx_path.stem)]
    if filename_codes and code_upper not in filename_codes:
        raise ValueError(
            f"Mã đơn vị trong tên file Excel ({', '.join(filename_codes)}) "
            f"không khớp với mã đơn vị trong {txt_files[0].name} ({unit_code})."
        )

    folder_codes = [m.group(0).upper() for m in UNIT_CODE_REGEX.finditer(folder_path.name)]
    if folder_codes and code_upper not in folder_codes:
        raise ValueError(
            f"Mã đơn vị trong tên thư mục ({', '.join(folder_codes)}) "
            f"không khớp với mã đơn vị trong {txt_files[0].name} ({unit_code})."
        )

    # 4. Inspect workbook sheets, C3 unit name, E3 period
    excel_meta = inspect_excel_file(xlsx_path)

    if expected_period and not periods_match(excel_meta.period_text, expected_period):
        raise ValueError(
            f"Kỳ trong file Excel ('{excel_meta.period_text}') không khớp với Kỳ đợt cấu hình ('{expected_period}')."
        )

    return UnitInput(
        folder_path=str(folder_path),
        folder_name=folder_path.name,
        unit_code=unit_code,
        secretary_creds=sec_creds,
        unit_creds=unit_creds,
        excel_meta=excel_meta,
    )


def natural_sort_key(name: str):
    return [int(part) if part.isdigit() else part.lower() for part in re.split(r"(\d+)", name)]


def resolve_data_root(data_root_dir: str) -> Path:
    """If user selected a single-folder zip wrapper (e.g. DU_LIEU_DON_VI_001/DU_LIEU/DON_VI_001),
    automatically unwrap 1 level to the actual DU_LIEU folder containing unit folders.
    """
    root = Path(data_root_dir)
    if not root.exists() or not root.is_dir():
        return root
    subfolders = [p for p in root.iterdir() if p.is_dir() and not p.name.startswith(".")]
    direct_files = [p for p in root.iterdir() if p.is_file()]
    if len(subfolders) == 1 and not direct_files:
        only_sub = subfolders[0]
        # Only unwrap if the single child has NO unit marker files of its own, and contains subdirectories
        has_unit_files = any(
            p.is_file() and p.suffix.lower() in (".txt", ".xlsx")
            for p in only_sub.iterdir()
        )
        inner_dirs = [p for p in only_sub.iterdir() if p.is_dir() and not p.name.startswith(".")]
        if not has_unit_files and inner_dirs:
            return only_sub
    return root


def validate_all_folders(
    data_root_dir: str,
    expected_period: str = "",
    require_secretary: bool = True,
) -> Tuple[List[UnitInput], List[ValidationIssue]]:
    """Pre-flight scan and strict validation of every subfolder in DU_LIEU/."""
    root = resolve_data_root(data_root_dir)
    if not root.exists() or not root.is_dir():
        return [], [
            ValidationIssue(
                folder_name="(Thư mục gốc)",
                folder_path=str(root),
                message=f"Thư mục gốc DU_LIEU không tồn tại: {root}",
            )
        ]

    subfolders = sorted(
        [p for p in root.iterdir() if p.is_dir() and not p.name.startswith(".")],
        key=lambda p: natural_sort_key(p.name),
    )

    if not subfolders:
        return [], [
            ValidationIssue(
                folder_name="(Thư mục gốc)",
                folder_path=str(root),
                message="Không tìm thấy thư mục con đơn vị nào trong thư mục DU_LIEU.",
            )
        ]

    valid_units: List[UnitInput] = []
    issues: List[ValidationIssue] = []
    seen_codes: Dict[str, str] = {}

    for folder in subfolders:
        try:
            unit = validate_unit_folder(
                folder,
                expected_period=expected_period,
                require_secretary=require_secretary,
            )
            code_key = unit.unit_code.upper()
            if code_key in seen_codes:
                issues.append(
                    ValidationIssue(
                        folder_name=folder.name,
                        folder_path=str(folder),
                        message=(
                            f"Trùng mã đơn vị '{unit.unit_code}' với thư mục '{seen_codes[code_key]}'."
                        ),
                    )
                )
            else:
                seen_codes[code_key] = folder.name
                valid_units.append(unit)
        except Exception as exc:
            issues.append(
                ValidationIssue(
                    folder_name=folder.name,
                    folder_path=str(folder),
                    message=str(exc),
                )
            )

    return valid_units, issues
